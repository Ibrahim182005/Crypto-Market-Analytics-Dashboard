# Crypto Market Analytics Dashboard

Interactive Excel dashboard analysing the top 200 cryptocurrencies. Live market data is pulled from the CoinGecko API with Python, then analysed with Power Query, formulas, slicers, charts and VBA automation.

**Tech stack:** Excel, Power Query, VBA, Python (requests, pandas), CoinGecko API

## Dashboard preview

| Task 1: Volume leaders | Task 2: Coin comparison |
|---|---|
| ![Task 1](images/task1.png) | ![Task 2](images/task2.png) |

| Task 3: Liquidity share | Task 4: 1h price movers |
|---|---|
| ![Task 3](images/task3.png) | ![Task 4](images/task4.png) |

| Task 5: 7-day vs 24-hour price | Task 6: Lowest average downfall |
|---|---|
| ![Task 5](images/task5.png) | ![Task 6](images/task6.png) |

## What each sheet does

| Sheet | Analysis |
|---|---|
| **TASK 1** | Top 10 coins by 24h volume (names starting with a vowel, B, C or D), with a sentiment label and a bar chart. A **Refresh Dashboard** VBA button reloads the data. |
| **TASK 2** | Side-by-side comparison of any two coins (price, 24h volume, market cap, circulating supply), with colour-coded differences (▲ higher / ▼ lower). |
| **TASK 3** | Top 5 coins by 24h volume as a pie chart with an "Others" slice, filtered by a price-band slicer ($0-$50 and >$50). |
| **TASK 4** | Top 10 coins by 1-hour price change (current vs previous price), filtered by a slicer ($10 and above / up to $10). |
| **TASK 5** | For coins priced $0 to $5, the top 10 by 1h change, with 7-day and 24-hour prices derived from the percentage changes and plotted on a log scale. |
| **TASK 6** | Coin with the lowest average price downfall (average of the 1h, 24h and 7d changes) in the price range chosen on a slicer. |

## Technical highlights

- **Python** (`fetch_data.py`) pulls market data for 200 coins from the CoinGecko API into `crypto_data.csv`
- **Power Query** cleans and loads the data into the workbook
- **VBA** (`modDashboard.bas`, `ThisWorkbook.txt`) powers the refresh button and shows a notice asking users to open the workbook during working hours (9 am to 5 pm)
- **XLOOKUP, ABS and helper cells** drive the comparison and ranking logic
- **Slicers** filter the charts and tables by price band

![Working hours notice](images/task1_notice.png)

## Sample findings

Findings come from a data snapshot taken on 12 November 2026.

- Bitcoin leads 24h trading volume (about $32.2B), followed by USDC (about $14.6B) and Ethereum (about $14.2B).
- Among coins priced above $50, Bitcoin takes 59% of the top-5 volume and Ethereum 26%. Among coins priced $50 or less, Tether alone takes 66%.
- Bitcoin shows the largest 1-hour price move among coins priced $10 and above (about +$230). Among coins up to $10, INJ moves the most (about +$0.05).
- Lowest average downfall by price range: JUST ($0.05-0.5), A7A5 ($0-0.05), USTB ($5-50) and OUSG (>$50).
- The $0.5-5 range returns BUIDL with a 0% average downfall. This reflects a flat price (zero change), not strong performance. See the data notes below.

## Data notes

- Prices and rankings change with the market, so refresh the data before reading the numbers.
- In Task 5, 7-day and 24-hour prices are back-calculated from the percentage changes (7d change as an increase, 24h change as a decrease).
- In Task 6, coins with a zero or missing price change get an artificially low average, so stable-priced assets can appear as "best".

## Project files

| File | Purpose |
|---|---|
| `CryptoDashboard.xlsm` | Excel dashboard (sheets Data, TASK 1 to TASK 6) |
| `fetch_data.py` | Pulls the top 200 coins from the CoinGecko API |
| `crypto_data.csv` | Market data snapshot used by the dashboard |
| `modDashboard.bas`, `ThisWorkbook.txt` | Exported VBA code |
| `images/` | Dashboard screenshots |

## How to run

1. Install the Python libraries: `pip install requests pandas`
2. Run `python fetch_data.py` to refresh `crypto_data.csv`
3. Open `CryptoDashboard.xlsm`, click **Enable Content**, then use **Data → Refresh All** or the **Refresh Dashboard** button on TASK 1