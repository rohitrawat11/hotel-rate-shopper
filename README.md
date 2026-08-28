# Hotel Rate Shopper

Competitive rate intelligence for hotel revenue management. Pulls live rates from
Booking.com for a defined competitive set, appends them to a rolling history, and
produces an Excel workbook with the raw rates plus a computed analysis of where
each property sits in the market.

**Part 2 of a rate-shopping suite** — [Airport Rate Shopper](https://github.com/rohitrawat11/booking-airport-rate-shopper) · Hotel Rate Shopper · Flight Rate Shopper *(planned)*

## The problem

Rate shopping is usually done by hand: open Booking.com, search the compset, copy
numbers into a spreadsheet. That produces a snapshot, and snapshots hide the two
things that actually drive a pricing decision — whether a competitor's rate is
*moving*, and whether their rate is even *comparable* to yours.

The second one is the expensive mistake. A competitor showing AED 1,155 with
breakfast is not more expensive than your AED 703 room-only rate by 64%; a rate
that dropped to AED 420 from a AED 495 rack rate is running a promotion, not
repositioning. Read either wrong and you cut your own rate for no reason.

## What it does

- Prices a defined competitive set on Booking.com in one run
- Appends every run to a 90-day rolling history (CSV), so trends accumulate
- Separates **promotional** discounts from real price levels via the pre-discount rate
- Compares like-for-like only — room-only rates against room-only peers, never
  against half-board
- Scores each property against the median of its peers: Premium / Market rate / Discount
- Recommends an action for your own properties; observes, but does not advise, on competitors

## Stack

Python 3.10+ · [Apify](https://apify.com) (`piotrv1001/booking-com-rates-scraper`) · openpyxl · requests

No database. History is a CSV, output is Excel, so anyone on the revenue team can
open the results without tooling.

## Quick start

```bash
pip install -r requirements.txt
setx APIFY_TOKEN "your_token_here"      # Windows; export ... on macOS/Linux

cp hotel_list_template.xlsx hotel_list.xlsx    # then edit it
python bcom_hotel_shopper.py
```

Full instructions: [SETUP.md](docs/SETUP.md) · [USAGE.md](docs/USAGE.md)

## Defining a competitive set

`hotel_list.xlsx` takes two columns — the hotel name as Booking.com spells it, and
whether it is `Your Hotel` or a `Competitor`. Keep every hotel in one city and one
submarket; positioning is measured against the median of the others in the list, so
mixing submarkets makes the number meaningless.

Booking returns names that rarely match what you type — `Al Habtoor Grand Resort,
Autograph Collection` for `Habtoor Grand Resort Autograph Collection`, `Mövenpick`
for `Movenpick`. Names are matched on a normalised, accent- and punctuation-stripped
comparison with a similarity fallback, because misfiling one of your own properties
as a competitor would silently suppress its recommendation.

## Output

**Raw Data** — one row per rate: price, pre-discount price, discount %, taxes, rate
basis, meal plan, cancellation terms and deadline, prepayment, Genius availability,
review score and count, stars, sold-out flag, distance from centre, URL, timestamp.

**Analysis** — one row per hotel:

| Column | Meaning |
|---|---|
| CurrentPrice / AvgPrice7d / AvgPrice30d | Latest rate and rolling averages |
| Trend | Rising / Falling / Stable, or `New — no history` on a first run |
| PriceVolatility | Standard deviation over the retained window |
| RateBasis | Room only / Breakfast / Half board+ |
| LikeForLike | Whether this rate is comparable to the rest of the set |
| VsCompetitiveSet | % against the median of same-basis peers |
| Position | Premium / Market rate / Discount |
| PromoActivity | Discount off rack rate, and Genius availability |
| Recommendation | The action, for your properties only |

### Worked example — Dubai JBR, 30 Aug 2026, 1 night, 2 adults

Real output from the compset in the template. Rixos and Address are marked as
"own properties" purely to demonstrate how the recommendation logic behaves — this
is a public competitive set, not a portfolio I operate.

| Hotel | AED | Basis | vs set | Position |
|---|---:|---|---:|---|
| Mövenpick Jumeirah Beach | 330 | Room only | −38.1% | Discount |
| Hilton Dubai Jumeirah | 421 | Room only | −21.1% | Discount *(promo −15%)* |
| Al Habtoor Grand | 429 | Room only | −19.6% | Discount |
| Sofitel Jumeirah Beach | 468 | Room only | −9.1% | Market rate *(promo −15%)* |
| Grosvenor House | 600 | Room only | +33.7% | Premium |
| Westin Mina Seyahi | 686 | Room only | +53.1% | Premium *(promo −15%)* |
| **Rixos Premium JBR** | **703** | Room only | **+56.8%** | **Premium** |
| **Address Beach Resort** | **1,137** | Half board+ | — | *not like-for-like* |
| Ritz-Carlton Dubai | 1,155 | Breakfast | — | *not like-for-like* |
| JA Ocean View | — | — | — | Sold out |

Two things this surfaces that a manual check would miss. Hilton, Sofitel and Westin
are all running an identical 15% discount off rack rate — coordinated promotional
activity, not a structural price drop. And Address Beach Resort reads as a huge
premium only because its rate includes dinner; compared against the room-only median
it isn't a premium position at all, which is why the tool refuses to score it and
says so.

Cost for that run: 10 rate rows, roughly **$0.015**.

## Testing

```bash
python tests/test_pipeline.py
```

Runs the transform and analysis against a captured Booking.com response
(`tests/sample_booking_response.json` — the real Dubai run above), so the logic can
be verified with no Apify account and no network. 16 assertions covering name
normalisation, own-property classification, promo detection, rate-basis derivation,
the like-for-like guard, peer selection, and sold-out handling.

## Design notes

**Same-basis peers, with a floor.** Positioning compares against peers on the same
rate basis when at least three exist; below that it falls back to the full set and
flags the row rather than scoring against a sample of one.

**Median, not mean.** One luxury outlier in a small compset drags a mean badly. The
median holds.

**Trends need runs.** A first run honestly reports `New — no history` rather than
inventing a trend from a single observation. Meaningful trend and volatility figures
need roughly four weekly runs; seasonality needs a quarter.

**Advice only for your own properties.** Competitor rows are observations. Emitting
a recommendation for a hotel you don't control is noise.

## Limitations

- **Booking.com only.** Not direct rates, not other OTAs. Booking is a signal, not the whole market.
- **Not every hotel resolves.** In the Dubai test, 10 of 12 names returned data. Check the run summary.
- **Standard occupancy.** Fixed at 2 adults, 1 night by default. Family and long-stay rates behave differently.
- **Sold-out competitors vanish from the median.** When a competitor sells out, their absence quietly shifts the set — read alongside the sold-out count.
- **Review scores are patchy.** Booking returns `0` for some properties; treat zeroes as missing, not bad.
- **Third-party dependency.** If Booking changes its site, the Apify actor needs an update before this runs again.
- **Terms of service.** Check Booking.com's ToS and your jurisdiction before deploying.

## Roadmap

- Scheduled weekly runs to accumulate history without manual triggering
- Alerting when a competitor moves beyond a set threshold
- Multi-date and multi-occupancy pricing in one run (length-of-stay curves)
- Multi-OTA comparison for rate-parity checking

## License

MIT.

---

*Portfolio project. Built to show the join between the technical side — API
integration, data modelling, statistical analysis, tested code — and the commercial
side: knowing that a rate with dinner in it isn't a price you can compare.*
