#!/usr/bin/env python3
"""
Offline test of the transform and analysis pipeline.

Runs against a captured Booking.com response (tests/sample_booking_response.json,
10 Dubai JBR hotels returned, for 30 Aug 2026) so the logic can be verified without
an Apify account or network access.

    python tests/test_pipeline.py
"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from bcom_hotel_shopper import (          # noqa: E402
    classify_hotel, competitive_position, discount_pct, flatten_hotel_data,
    like_for_like, normalise, rate_basis,
)

FIXTURE = Path(__file__).parent / "sample_booking_response.json"
HOTELS = [
    {"name": "Rixos Premium Dubai JBR", "type": "Your Hotel"},
    {"name": "Address Beach Resort", "type": "Your Hotel"},
    {"name": "Hilton Dubai Jumeirah", "type": "Competitor"},
    {"name": "Grosvenor House Dubai", "type": "Competitor"},
    {"name": "Habtoor Grand Resort Autograph Collection", "type": "Competitor"},
    {"name": "Sofitel Dubai Jumeirah Beach", "type": "Competitor"},
    {"name": "Movenpick Hotel Jumeirah Beach", "type": "Competitor"},
    {"name": "The Ritz-Carlton Dubai", "type": "Competitor"},
    {"name": "The Westin Dubai Mina Seyahi Beach Resort and Waterpark", "type": "Competitor"},
    {"name": "JA Ocean View Hotel", "type": "Competitor"},
]

passed = failed = 0


def check(label, actual, expected):
    global passed, failed
    if actual == expected:
        passed += 1
        print(f"  PASS  {label}")
    else:
        failed += 1
        print(f"  FAIL  {label}: expected {expected!r}, got {actual!r}")


def main():
    items = json.load(open(FIXTURE))
    rows = flatten_hotel_data("2026-08-27", items, HOTELS)

    print("\nName normalisation")
    check("accents stripped", normalise("Mövenpick Hotel"), "movenpick hotel")
    check("punctuation stripped", normalise("The Ritz-Carlton, Dubai"), "the ritz carlton dubai")

    print("\nOwn-property classification survives Booking's name variants")
    check("comma variant", classify_hotel("The Ritz-Carlton, Dubai", HOTELS), "Competitor")
    check("exact own property", classify_hotel("Rixos Premium Dubai JBR", HOTELS), "Your Hotel")
    check("own property, suffixed",
          classify_hotel("Address Beach Resort - JBR", HOTELS), "Your Hotel")

    print("\nDiscount detection")
    check("promo detected", discount_pct(420.75, 495), 15.0)
    check("no promo when no rack rate", discount_pct(420.75, None), None)
    check("no promo when rack <= price", discount_pct(500, 450), None)

    print("\nRate basis")
    check("room only", rate_basis({"mealPlan": None, "breakfastIncluded": False}), "Room only")
    check("breakfast", rate_basis({"mealPlan": "Breakfast included",
                                   "breakfastIncluded": True}), "Breakfast")
    check("half board", rate_basis({"mealPlan": "Breakfast & dinner included",
                                    "breakfastIncluded": True}), "Half board+")

    print("\nLike-for-like guard (the half-board trap)")
    comparable, _ = like_for_like("Address Beach Resort", rows)
    check("half-board rate flagged as not comparable", comparable, False)
    comparable, _ = like_for_like("Rixos Premium Dubai JBR", rows)
    check("room-only rate is comparable", comparable, True)

    print("\nCompetitive position uses same-basis peers")
    delta, label = competitive_position("Rixos Premium Dubai JBR", rows)
    check("Rixos reads premium vs room-only set", label, "Premium")
    check("premium is measured against room-only peers, not meal-inclusive ones",
          round(delta) == 57, True)

    print("\nSold-out handling")
    sold_out = [r for r in rows if r["SoldOut"]]
    check("sold-out row kept with no price", len(sold_out) == 1
          and sold_out[0]["PricePerNight"] is None, True)

    print(f"\n{passed} passed, {failed} failed")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
