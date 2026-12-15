# JPMorgan vs. Peers: Bank Stock Performance Dashboard

An automated Python pipeline and Tableau dashboard comparing JPMorgan's return and risk against Bank of America, Wells Fargo, Citigroup and the S&P 500.

## Results at a Glance

![Price trend chart](charts_price_trend.png)

![Total return chart](charts_total_return.png)

*Interactive Tableau dashboard coming soon.*

## Business Question

How has JPMorgan performed against its biggest competitors and the overall market over the past year, in both return and risk?

## Key Insights

*Period analyzed: one year of daily closing prices, December 2025 to December 2026.*

| Ticker | 1-Year Return | Last 5 Days | Recent Volatility (10-day, annualized) |
| --- | --- | --- | --- |
| SPY (S&P 500) | +3.2% | -4.0% | 16.5% |
| C (Citigroup) | -4.8% | -7.2% | 13.0% |
| JPM (JPMorgan Chase) | -7.2% | -6.5% | 18.5% |
| BAC (Bank of America) | -18.6% | -5.4% | 15.4% |
| WFC (Wells Fargo) | -19.4% | -7.8% | 16.8% |

- **Banks lagged the market, but JPM held up better than most peers.** All four banks fell over the past year while the S&P 500 rose 3.2%. JPM's -7.2% trailed the market by about 10 percentage points, but it outperformed Bank of America (-18.6%) and Wells Fargo (-19.4%), with only Citigroup (-4.8%) doing better. Because the whole sector declined, this points to industry-wide pressure rather than a JPMorgan-specific problem.
- **JPM has been the most volatile of the group recently.** Over the last 10 trading days, JPM's annualized volatility was 18.5%, the highest of the five and above the S&P 500's 16.5%, while Citigroup's was the lowest at 13.0%. Investors holding JPM have recently faced larger day-to-day price swings than its peers.
- **Bank stocks fell harder than the market in the most recent week.** All four banks dropped between 5.4% and 7.8% over the last five trading days, compared with 4.0% for the S&P 500. A sector-wide drop like this usually reflects shared factors such as interest rate expectations or regulatory news, which is the next area to investigate.

## Approach

1. **Data collection:** pulled one year of daily closing prices for JPM, BAC, WFC, C and SPY from Yahoo Finance using Python (`yfinance`).
2. **Analysis:** calculated daily % change, 10- and 30-day moving averages, annualized 10-day volatility, performance indexed to 100, cumulative return and drawdown using `pandas`.
3. **Reporting:** generated an Excel workbook (raw data, metrics, summary and charts) and a clean CSV for Tableau.
4. **Visualization:** created charts in Python (matplotlib) and Excel; an interactive Tableau dashboard comparing performance, return, risk and drawdowns is in progress.

## Metrics

| Metric | What it measures |
| --- | --- |
| Daily % change | How much the price moved from the previous trading day |
| Moving averages (10, 30 day) | Average price over the last 10 or 30 days, to show the trend |
| Volatility (10 day, annualized) | How much daily returns swing, scaled to a yearly figure (×√252 trading days) |
| Indexed to 100 | Each stock rebased to 100 on day one, so different price levels compare fairly |
| Cumulative return | Total % gain or loss since the start of the period |
| Drawdown | How far the price sits below its highest close so far |

## How I Built It

<!-- Edit this section in your own words. -->

- Designed the business question and chose the comparison set (JPMorgan, its three largest U.S. peers, and the S&P 500 as the market benchmark).
- Used AI tools to speed up writing the Python code, then reviewed, tested and corrected it.
- Found that the starter data was sample data rather than real prices, and replaced it with live data from Yahoo Finance.
- Fixed a data-format issue caused by newer versions of `yfinance`, and added a step that clears old files so stale data can't mix into results.
- Verified prices against Yahoo Finance before drawing conclusions.

## Project Structure

```
market_insights_dashboard/
├─ data/                                       # per-ticker price CSVs (created by the script)
├─ bi_export/bank_metrics.csv                  # clean dataset for Tableau (created by the script)
├─ Financial_Market_Insights_Dashboard.xlsx    # Excel dashboard (created by the script)
├─ market_insights_dashboard.ipynb             # notebook that generates the chart images
├─ charts_price_trend.png, charts_total_return.png
├─ fetch_and_build.py                          # fetches prices, then builds everything
├─ update_dashboard.py                         # builds the Excel dashboard and Tableau CSV
└─ requirements.txt
```

## How to Run It

Requires Python 3.10 or higher.

```bash
cd market_insights_dashboard
pip3 install -r requirements.txt
python3 fetch_and_build.py
```

This uses the default tickers (JPM, BAC, WFC, C, SPY) over one year. To change them:

```bash
python3 fetch_and_build.py --tickers JPM,BAC,WFC,C,SPY --period 2y
```

Re-running the script refreshes the data, the Excel dashboard and `bi_export/bank_metrics.csv`. Then refresh the data source in Tableau to update the dashboard.

## Limitations

- Past performance does not predict future returns.
- Price data shows *what* happened, not *why*; explaining moves requires outside context such as earnings reports and interest rate decisions.
- Volatility uses a short 10-day window, so it reflects recent conditions more than long-term risk.

## Tools

Python, pandas, yfinance, openpyxl, matplotlib, Jupyter, Excel

*Data source: Yahoo Finance via yfinance. For educational and portfolio purposes only; not investment advice.*
