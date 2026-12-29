#!/usr/bin/env python3
"""
Hotel Rate Shopper: competitive rate intelligence for revenue management

Fetches live hotel rates from Booking.com, appends them to a rolling history,
and produces an Excel workbook with raw data plus a computed analysis sheet
(trend, volatility, competitive position, promotional activity).

Usage:
    python bcom_hotel_shopper.py [hotel_list.xlsx] [output_prefix]

Requires:
    APIFY_TOKEN environment variable
    pip install requests openpyxl
"""

import os
import sys
import csv
import statistics
import unicodedata
from difflib import SequenceMatcher
from datetime import datetime, timedelta
from pathlib import Path

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- configuration

ACTOR = "piotrv1001~booking-com-rates-scraper"
TOKEN = os.environ.get("APIFY_TOKEN", "")

DEFAULT_INPUT = "hotel_list.xlsx"
DEFAULT_OUTPUT = "hotel_rates"
HISTORY_FILE = "hotel_rate_history.csv"

HISTORY_DAYS = 90          # rolling window kept in the history file
LEAD_DAYS = 3              # how far ahead to price by default
NIGHTS = 1
ADULTS = 2
CURRENCY = "AED"
REQUEST_TIMEOUT = 180

MATCH_THRESHOLD = 0.72     # name-similarity floor for "this is one of mine"

# thresholds for competitive positioning (% vs competitive-set median)
PREMIUM_THRESHOLD = 10.0
DISCOUNT_THRESHOLD = -10.0

DATA_HEADERS = [
    "RunDate", "HotelName", "HotelType", "CheckIn", "Nights", "Adults",
    "RoomType", "Beds", "Currency",
    "PricePerNight", "PriceBeforeDiscount", "DiscountPct",
    "TotalPrice", "TaxesCharges",
    "BreakfastIncluded", "MealPlan", "RateBasis",
    "FreeCancellation", "FreeCancellationUntil", "NoPrepayment",
    "GeniusRate", "ReviewScore", "ReviewsCount", "Stars",
    "SoldOut", "DistanceFromCentre", "HotelUrl", "ScrapedAt",
]

ANALYSIS_HEADERS = [
    "HotelName", "HotelType", "CurrentPrice", "AvgPrice7d", "AvgPrice30d",
    "Trend", "MinPrice", "MaxPrice", "PriceVolatility",
    "RateBasis", "LikeForLike", "VsCompetitiveSet", "Position", "PromoActivity",
    "RevenueOpportunity", "Recommendation",
]


# ---------------------------------------------------------------- input / fetch

def validate_token():
    if not TOKEN:
        print("ERROR: set the APIFY_TOKEN environment variable first")
        print('  Windows:   setx APIFY_TOKEN "your_token_here"   (then reopen the terminal)')
        print('  Mac/Linux: export APIFY_TOKEN="your_token_here"')
        sys.exit(1)


def load_hotel_list(filename):
    """Read hotel names and their classification (Your Hotel / Competitor)."""
    try:
        wb = load_workbook(filename)
    except FileNotFoundError:
        print(f"ERROR: {filename} not found. Copy hotel_list_template.xlsx and fill it in.")
        sys.exit(1)
    except Exception as exc:
        print(f"ERROR reading {filename}: {exc}")
        sys.exit(1)

    ws = wb.active
    hotels = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row and row[0]:
            hotels.append({
                "name": str(row[0]).strip(),
                "type": str(row[1]).strip() if len(row) > 1 and row[1] else "Competitor",
            })
    return hotels


def fetch_hotel_rates(hotels, checkin, nights=NIGHTS, adults=ADULTS, currency=CURRENCY):
    """Call the Apify actor and return the raw dataset items."""
    names = [h["name"] for h in hotels]
    print(f"\nFetching rates for {len(names)} hotel(s)")
    print(f"  check-in {checkin} | {nights} night(s) | {adults} adult(s) | {currency}")

    payload = {
        "hotels": names,
        "checkinFrom": checkin,
        "checkinTo": checkin,
        "losNights": [str(nights)],
        "occupancy": [str(adults)],
        "currency": currency,
        "includeCompetitors": False,
        "maxItems": len(names) * 4,
    }

    url = f"https://api.apify.com/v2/acts/{ACTOR}/run-sync-get-dataset-items"
    headers = {"Authorization": f"Bearer {TOKEN}"}  # keeps the token out of error messages
    try:
        resp = requests.post(url, headers=headers, json=payload, timeout=REQUEST_TIMEOUT)
    except requests.exceptions.Timeout:
        print("ERROR: request timed out. Try again, or reduce the number of hotels.")
        return []
    except Exception as exc:
        print(f"ERROR calling Apify: {exc}")
        return []

    # Apify's run-sync endpoint answers 201 (Created) on success, not 200,
    # so accept the whole 2xx range rather than a single code.
    if not 200 <= resp.status_code < 300:
        print(f"ERROR: Apify returned HTTP {resp.status_code}")
        print(f"  {resp.text[:300]}")
        return []

    try:
        items = resp.json()
    except ValueError:
        print("ERROR: could not parse the Apify response as JSON")
        return []

    # run-sync-get-dataset-items returns a bare list of items
    if isinstance(items, dict):
        items = items.get("items", [])

    print(f"  retrieved {len(items)} rate row(s)")
    return items


# ---------------------------------------------------------------- transform

def _num(value):
    """Coerce to float, or None if not numeric."""
    if value in (None, "", "None"):
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def discount_pct(price, before):
    """Percent off the pre-discount rate, or None if there is no promo."""
    price, before = _num(price), _num(before)
    if price is None or before is None or before <= 0 or before <= price:
        return None
    return round((before - price) / before * 100, 1)


def normalise(name):
    """
    Strip accents, punctuation and case so that the name Booking returns can be
    matched to the name typed in the hotel list. Booking regularly returns
    'Al Habtoor Grand Resort, Autograph Collection' for 'Habtoor Grand Resort
    Autograph Collection', or adds suffixes like '- The Leading Hotels of the
    World', so a literal comparison misses.
    """
    decomposed = unicodedata.normalize("NFKD", str(name))
    stripped = "".join(c for c in decomposed if not unicodedata.combining(c))
    cleaned = "".join(c if c.isalnum() else " " for c in stripped.lower())
    return " ".join(cleaned.split())


def classify_hotel(name, hotel_list, threshold=MATCH_THRESHOLD):
    """
    Decide whether a returned hotel is one of yours or a competitor.

    Misclassifying your own property as a competitor would silently suppress its
    recommendation, so match generously: containment either way, then a fuzzy
    ratio, keeping the best candidate above the threshold.
    """
    target = normalise(name)
    best_type, best_score = "Competitor", 0.0

    for hotel in hotel_list:
        candidate = normalise(hotel["name"])
        if not candidate:
            continue
        if candidate in target or target in candidate:
            score = 1.0
        else:
            score = SequenceMatcher(None, candidate, target).ratio()
        if score > best_score:
            best_score, best_type = score, hotel["type"]

    return best_type if best_score >= threshold else "Competitor"


def rate_basis(item):
    """
    What the rate actually includes. A half-board rate compared against a
    room-only rate is not a price comparison, so the basis has to travel with
    the number.
    """
    plan = (item.get("mealPlan") or "").lower()
    if "dinner" in plan or "half board" in plan or "all inclusive" in plan:
        return "Half board+"
    if item.get("breakfastIncluded") or "breakfast" in plan:
        return "Breakfast"
    return "Room only"


def flatten_hotel_data(run_date, items, hotel_list):
    """Turn raw actor output into flat, analysis-ready rows."""
    rows = []
    for item in items:
        name = item.get("hotelName", "Unknown")
        hotel_type = classify_hotel(name, hotel_list)

        price = _num(item.get("pricePerNight"))
        before = _num(item.get("priceBeforeDiscount"))

        rows.append({
            "RunDate": run_date,
            "HotelName": name,
            "HotelType": hotel_type,
            "CheckIn": item.get("checkin", ""),
            "Nights": item.get("nights"),
            "Adults": item.get("adults"),
            "RoomType": item.get("roomName") or "",
            "Beds": item.get("beds"),
            "Currency": item.get("currency", CURRENCY),
            "PricePerNight": price,
            "PriceBeforeDiscount": before,
            "DiscountPct": discount_pct(price, before),
            "TotalPrice": _num(item.get("totalPrice")),
            "TaxesCharges": _num(item.get("taxesAndCharges")),
            "BreakfastIncluded": item.get("breakfastIncluded", False),
            "MealPlan": item.get("mealPlan") or "",
            "RateBasis": rate_basis(item),
            "FreeCancellation": item.get("freeCancellation", False),
            "FreeCancellationUntil": item.get("freeCancellationUntil") or "",
            "NoPrepayment": item.get("noPrepayment", False),
            "GeniusRate": item.get("geniusRateAvailable", False),
            "ReviewScore": _num(item.get("reviewScore")),
            "ReviewsCount": item.get("reviewsCount"),
            "Stars": item.get("stars"),
            "SoldOut": item.get("soldOut", False),
            "DistanceFromCentre": item.get("distanceFromCentre") or "",
            "HotelUrl": item.get("hotelUrl") or "",
            "ScrapedAt": item.get("scrapedAt") or "",
        })
    return rows


# ---------------------------------------------------------------- history

def load_history():
    if not Path(HISTORY_FILE).exists():
        return []
    try:
        with open(HISTORY_FILE, "r", newline="", encoding="utf-8") as fh:
            return list(csv.DictReader(fh))
    except Exception as exc:
        print(f"Warning: could not read {HISTORY_FILE}: {exc}")
        return []


def save_history(new_rows):
    """Append this run to history, trimming anything older than HISTORY_DAYS."""
    cutoff = (datetime.now() - timedelta(days=HISTORY_DAYS)).strftime("%Y-%m-%d")
    combined = [r for r in load_history() + new_rows if str(r.get("RunDate", "")) >= cutoff]
    try:
        with open(HISTORY_FILE, "w", newline="", encoding="utf-8") as fh:
            writer = csv.DictWriter(fh, fieldnames=DATA_HEADERS, extrasaction="ignore")
            writer.writeheader()
            writer.writerows(combined)
    except Exception as exc:
        print(f"Warning: could not write {HISTORY_FILE}: {exc}")
    return combined


# ---------------------------------------------------------------- analysis

def _series_for(hotel, rows, since):
    """Chronologically ordered prices for one hotel from a given date onward."""
    points = []
    for r in rows:
        if r.get("HotelName") != hotel:
            continue
        price = _num(r.get("PricePerNight"))
        if price is None:
            continue
        run_date = str(r.get("RunDate", ""))
        if run_date >= since:
            points.append((run_date, price))
    points.sort(key=lambda p: p[0])
    return [p[1] for p in points]


def analyze_trends(hotel, all_rows):
    """Price statistics for one hotel across the retained history."""
    today = datetime.now().date()
    since_30 = (today - timedelta(days=30)).strftime("%Y-%m-%d")
    since_7 = (today - timedelta(days=7)).strftime("%Y-%m-%d")

    window_30 = _series_for(hotel, all_rows, since_30)
    window_7 = _series_for(hotel, all_rows, since_7)
    if not window_30:
        return None

    avg_30 = statistics.mean(window_30)
    avg_7 = statistics.mean(window_7) if window_7 else avg_30
    current = window_7[-1] if window_7 else window_30[-1]

    # a trend needs more than one observation to mean anything
    if len(window_30) < 2:
        trend = "New (no history)"
    elif current > avg_30 * 1.02:
        trend = "Rising"
    elif current < avg_30 * 0.98:
        trend = "Falling"
    else:
        trend = "Stable"

    return {
        "CurrentPrice": round(current, 2),
        "AvgPrice7d": round(avg_7, 2),
        "AvgPrice30d": round(avg_30, 2),
        "Trend": trend,
        "MinPrice": round(min(window_30), 2),
        "MaxPrice": round(max(window_30), 2),
        "PriceVolatility": round(statistics.stdev(window_30), 2) if len(window_30) > 1 else 0.0,
        "Observations": len(window_30),
    }


def dominant_basis(rows):
    """The rate basis most of the competitive set is quoting on."""
    bases = [r.get("RateBasis") for r in rows if _num(r.get("PricePerNight")) is not None]
    return statistics.mode(bases) if bases else "Room only"


def like_for_like(hotel, current_rows):
    """
    Whether this hotel's rate is directly comparable to the rest of the set.
    Returns (is_comparable, note).
    """
    own = [r.get("RateBasis") for r in current_rows
           if r.get("HotelName") == hotel and _num(r.get("PricePerNight")) is not None]
    if not own:
        return True, ""
    basis, majority = own[0], dominant_basis(current_rows)
    if basis == majority:
        return True, "Yes"
    return False, f"No - {basis.lower()} vs {majority.lower()} set"


def competitive_position(hotel, current_rows):
    """
    Compare this hotel's price against the median of the other hotels in the
    run. Peers are restricted to the same rate basis where at least three exist,
    so a half-board rate is not scored against room-only competitors; below that
    the whole set is used and the row is flagged as not like-for-like.
    """
    own_rows = [r for r in current_rows
                if r.get("HotelName") == hotel and _num(r.get("PricePerNight")) is not None]
    own = [_num(r.get("PricePerNight")) for r in own_rows]
    if not own:
        return None, "No comparable set"

    basis = own_rows[0].get("RateBasis")
    same_basis = [
        _num(r.get("PricePerNight")) for r in current_rows
        if r.get("HotelName") != hotel
        and r.get("RateBasis") == basis
        and _num(r.get("PricePerNight")) is not None
    ]
    others = same_basis if len(same_basis) >= 3 else [
        _num(r.get("PricePerNight")) for r in current_rows
        if r.get("HotelName") != hotel and _num(r.get("PricePerNight")) is not None
    ]
    if not others:
        return None, "No comparable set"

    own_price = statistics.mean(own)
    market = statistics.median(others)
    if market <= 0:
        return None, "No comparable set"

    delta = round((own_price - market) / market * 100, 1)
    if delta > PREMIUM_THRESHOLD:
        label = "Premium"
    elif delta < DISCOUNT_THRESHOLD:
        label = "Discount"
    else:
        label = "Market rate"
    return delta, label


def promo_activity(hotel, current_rows):
    """Whether this hotel is currently discounting off a higher rack rate."""
    discounts = [
        _num(r.get("DiscountPct")) for r in current_rows
        if r.get("HotelName") == hotel and _num(r.get("DiscountPct")) is not None
    ]
    genius = any(
        r.get("GeniusRate") in (True, "True", "TRUE")
        for r in current_rows if r.get("HotelName") == hotel
    )
    if discounts:
        avg = round(statistics.mean(discounts), 1)
        return f"Promo -{avg}%" + (" + Genius" if genius else "")
    return "Genius rate" if genius else "No promo"


def recommend(hotel_type, delta, label, trend, promo, comparable=True, basis_note=""):
    """
    Translate the numbers into an action. Advice is only given for your own
    properties; competitor rows are observations, not decisions.
    """
    if hotel_type != "Your Hotel":
        note = f"{label} vs set"
        if promo.startswith("Promo"):
            note += f"; discounting ({promo})"
        if not comparable:
            note += f"; {basis_note}"
        return "Competitor: monitor", note

    if not comparable:
        return (
            f"{label} vs set, but not like-for-like",
            f"{basis_note} - strip the meal component before acting on this gap",
        )

    if label == "No comparable set":
        return "Insufficient data", "Add competitors to the list to enable positioning"

    if label == "Discount":
        opp = f"Priced {abs(delta)}% under the set median"
        if trend == "Rising":
            return opp, "Set is firming while you sit below it: test a rate increase"
        return opp, "Room to move up; raise in steps and watch pickup"

    if label == "Premium":
        opp = f"Priced {delta}% over the set median"
        if promo.startswith("Promo"):
            return opp, "Competitors are discounting into your premium: verify pickup holds"
        return opp, "Premium position; justified only if occupancy and reviews support it"

    if trend == "Rising":
        return "At market, set is firming", "Move with the market: a rise is likely absorbed"
    if trend == "Falling":
        return "At market, set is softening", "Hold before matching; confirm the drop persists"
    return "At market", "Hold current strategy"


# ---------------------------------------------------------------- output

HEADER_FILL = PatternFill("solid", start_color="1F4E78", end_color="1F4E78")


def _style_sheet(ws):
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    for idx, column in enumerate(ws.iter_cols(min_row=1), start=1):
        widest = max((len(str(c.value)) for c in column if c.value is not None), default=10)
        ws.column_dimensions[get_column_letter(idx)].width = min(max(widest + 2, 10), 46)


def write_output(rows, history, output_prefix):
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    path = f"{output_prefix}_{stamp}.xlsx"

    wb = Workbook()

    ws_data = wb.active
    ws_data.title = "Raw Data"
    ws_data.append(DATA_HEADERS)
    for row in rows:
        ws_data.append([row.get(h) for h in DATA_HEADERS])
    _style_sheet(ws_data)

    ws_an = wb.create_sheet("Analysis")
    ws_an.append(ANALYSIS_HEADERS)

    combined = history + rows
    # your own properties first, then competitors, each alphabetically
    hotels = sorted(
        {r["HotelName"] for r in rows},
        key=lambda h: (
            next((r["HotelType"] for r in rows if r["HotelName"] == h), "Competitor") != "Your Hotel",
            h,
        ),
    )

    for hotel in hotels:
        stats = analyze_trends(hotel, combined)
        if not stats:
            continue
        hotel_type = next((r["HotelType"] for r in rows if r["HotelName"] == hotel), "Competitor")
        delta, label = competitive_position(hotel, rows)
        promo = promo_activity(hotel, rows)
        comparable, basis_note = like_for_like(hotel, rows)
        basis = next((r.get("RateBasis") for r in rows
                      if r["HotelName"] == hotel and r.get("PricePerNight") is not None), "")
        opportunity, action = recommend(
            hotel_type, delta, label, stats["Trend"], promo, comparable, basis_note)

        ws_an.append([
            hotel,
            hotel_type,
            stats["CurrentPrice"],
            stats["AvgPrice7d"],
            stats["AvgPrice30d"],
            stats["Trend"],
            stats["MinPrice"],
            stats["MaxPrice"],
            stats["PriceVolatility"],
            basis,
            basis_note,
            f"{delta:+.1f}%" if delta is not None else "n/a",
            label,
            promo,
            opportunity,
            action,
        ])
    _style_sheet(ws_an)

    wb.save(path)
    print(f"\nSaved {path}")
    return path


# ---------------------------------------------------------------- entry point

def main():
    validate_token()

    input_file = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_INPUT
    output_prefix = sys.argv[2] if len(sys.argv) > 2 else DEFAULT_OUTPUT

    hotels = load_hotel_list(input_file)
    if not hotels:
        print(f"ERROR: no hotels listed in {input_file}")
        sys.exit(1)
    own = sum(1 for h in hotels if h["type"] == "Your Hotel")
    print(f"Loaded {len(hotels)} hotel(s) from {input_file} ({own} own, {len(hotels) - own} competitor)")

    checkin = (datetime.now() + timedelta(days=LEAD_DAYS)).strftime("%Y-%m-%d")
    items = fetch_hotel_rates(hotels, checkin)
    if not items:
        print("No rates returned. Nothing written.")
        sys.exit(1)

    run_date = datetime.now().strftime("%Y-%m-%d")
    rows = flatten_hotel_data(run_date, items, hotels)
    history = load_history()
    save_history(rows)
    write_output(rows, history, output_prefix)

    priced = [r for r in rows if r["PricePerNight"] is not None]
    sold_out = [r for r in rows if r["SoldOut"]]
    print("\nSummary")
    print(f"  hotels priced      {len({r['HotelName'] for r in priced})}")
    print(f"  rate rows          {len(rows)}  ({len(sold_out)} sold out)")
    print(f"  history depth      {len(history) + len(rows)} row(s), {HISTORY_DAYS}-day window")
    print(f"  estimated cost     ~${len(rows) * 0.0015:.2f}  ({len(rows)} x $0.0015)")


if __name__ == "__main__":
    main()
