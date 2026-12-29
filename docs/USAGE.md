# Usage guide

## Setup (once)

1. Install Python 3.10 or later.
2. Run `pip install -r requirements.txt` in the repository folder.
3. Create a free account at [console.apify.com](https://console.apify.com) and copy your API token from **Settings > API & Integrations**.
4. Save it as an environment variable called `APIFY_TOKEN`. Never put the token in a file in this repository.

```bash
export APIFY_TOKEN="your_token"      # macOS or Linux
setx APIFY_TOKEN "your_token"        # Windows, then reopen the terminal
```

It is also sensible to set a monthly spending limit in the Apify console.

## Build your hotel list

Copy `hotel_list_template.xlsx` to `hotel_list.xlsx`. Each row has two columns:

| HotelName | HotelType |
| --- | --- |
| the hotel name as Booking.com shows it | `Your Hotel` or `Competitor` |

## Run

```bash
python bcom_hotel_shopper.py
```

By default the tool prices one night for 2 adults, 3 days ahead, in AED. Change `LEAD_DAYS`, `NIGHTS`, `ADULTS` and `CURRENCY` at the top of the script.

Each run saves `hotel_rates_YYYYMMDD_HHMM.xlsx` and adds the rows to `hotel_rate_history.csv`, which keeps 90 days.

## Read the results

The **Raw Data** sheet has one row per rate. The **Analysis** sheet has one row per hotel.

| Column | Meaning |
| --- | --- |
| Trend | `Rising` or `Falling` when the latest price is more than 2% from the 30-day average, otherwise `Stable`. `New (no history)` when there is only one observation |
| PriceVolatility | standard deviation of the price over the last 30 days |
| LikeForLike | whether the meal basis matches most of the set |
| VsCompetitiveSet | difference from the median of the other hotels |
| Position | `Premium` above +10%, `Discount` below -10%, otherwise `Market rate` |
| Recommendation | suggested action for your own hotels |

Run it at the same time each week so the trend compares like with like.
