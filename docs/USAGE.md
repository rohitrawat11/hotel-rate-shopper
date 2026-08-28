# Usage Guide - Hotel Rate Shopper

How to run and interpret results.

## Step 1: Create Your Hotel List

Copy `hotel_list_template.xlsx` → rename to `hotel_list.xlsx`

Fill with hotels to track:

| HotelName | HotelType |
|---|---|
| Your Hotel Amsterdam | Your Hotel |
| Competitor A Amsterdam | Competitor |
| Competitor B Amsterdam | Competitor |

Save and close Excel.

## Step 2: Run

```bash
python bcom_hotel_shopper.py
```

Wait 20–40 seconds. You'll see:
```
Loaded 5 hotel(s)
Fetching rates...
✓ Retrieved 15 rates
✓ Output saved: hotel_rates_20260827_1337.xlsx
```

## Step 3: Review Output

Open `hotel_rates_[date].xlsx`

**Sheet 1: Raw Data** — raw rates from Booking

**Sheet 2: Analysis** — trends, volatility, competitive positioning

Key columns:
- **Trend** — ↑ Rising, ↓ Falling, → Stable
- **PriceVolatility** — how much competitor changes prices (high = reactive)
- **Recommendation** — strategic action

## Strategic Use

Run **once per week** to build 90-day history.

**Example Decision:**
```
Your Hotel: €300
Competitor (Rising): €310
Competitor (Stable): €275

Action: Raise to €310 if you're better-positioned (location, reviews).
Watch €275 competitor; if stable 3+ days, re-evaluate.
```

---

See [SETUP.md](./SETUP.md) for environment setup.
