#!/usr/bin/env python3
"""
Automate the entire project in one command:
- Fetch real daily closing prices for tickers using yfinance
- Save per-ticker CSVs with columns [Date, Ticker, Close] into ./data
- Rebuild the Excel dashboard by calling update_dashboard.py

Usage examples:
    python fetch_and_build.py
    python fetch_and_build.py --tickers JPM,BAC,WFC,C,SPY --period 1y --interval 1d

Requirements:
    pip install -r requirements.txt
"""
import argparse
import sys
from datetime import datetime
from pathlib import Path

try:
    import pandas as pd
except Exception:
    print("Missing pandas. Please run: pip install -r requirements.txt")
    sys.exit(1)

try:
    import yfinance as yf
except Exception:
    print("Missing yfinance. Please run: pip install -r requirements.txt")
    sys.exit(1)

# Allow importing update_dashboard.py as a module
BASE_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE_DIR))
try:
    import update_dashboard as builder
except Exception:
    print("Could not import update_dashboard.py. Make sure it exists in the same folder.")
    raise


def download_prices(ticker, period, interval):
    """Download prices and always return a DataFrame with flat (single-level) columns.

    Newer yfinance versions return two-level columns like ("Close", "JPM").
    We ask for flat columns when supported, and flatten them ourselves otherwise.
    """
    try:
        df = yf.download(ticker, period=period, interval=interval, progress=False,
                         auto_adjust=True, multi_level_index=False)
    except TypeError:
        # Older yfinance versions don't support multi_level_index
        df = yf.download(ticker, period=period, interval=interval, progress=False,
                         auto_adjust=True)
    if isinstance(df.columns, pd.MultiIndex):
        df.columns = df.columns.get_level_values(0)
    return df


def clear_old_csvs(out_dir):
    """Remove old CSVs so sample or stale data never mixes into the dashboard."""
    removed = 0
    for fp in out_dir.glob("*.csv"):
        fp.unlink()
        removed += 1
    if removed:
        print(f"  Cleared {removed} old CSV file(s) from {out_dir}")


def fetch_csvs(tickers, period="1y", interval="1d", out_dir=None):
    out = Path(out_dir or (BASE_DIR / "data"))
    out.mkdir(parents=True, exist_ok=True)
    clear_old_csvs(out)
    saved = 0
    for t in tickers:
        t = t.strip().upper()
        print(f"[{datetime.now().strftime('%H:%M:%S')}] Fetching {t} ({period}, {interval}) ...")
        df = download_prices(t, period, interval)
        if df is None or df.empty:
            print(f"  Warning: No data returned for {t}. Check the ticker symbol. Skipping.")
            continue
        df = df.reset_index()
        date_col = "Date" if "Date" in df.columns else "Datetime"
        df["Date"] = pd.to_datetime(df[date_col]).dt.date
        df["Ticker"] = t
        if "Close" not in df.columns:
            if "Adj Close" in df.columns:
                df["Close"] = df["Adj Close"]
            else:
                raise RuntimeError(f"{t}: No Close/Adj Close column found. Columns: {list(df.columns)}")
        df["Close"] = df["Close"].astype(float).round(2)
        out_fp = out / f"{t}.csv"
        df[["Date", "Ticker", "Close"]].to_csv(out_fp, index=False)
        print(f"  Saved {len(df)} rows -> {out_fp}  (first: {df['Date'].iloc[0]}, last: {df['Date'].iloc[-1]})")
        saved += 1
    if saved == 0:
        raise RuntimeError("No data was downloaded for any ticker. Check your internet connection and ticker symbols.")
    return out


def main():
    parser = argparse.ArgumentParser(description="Fetch real prices and rebuild the dashboard")
    parser.add_argument("--tickers", type=str, default="JPM,BAC,WFC,C,SPY", help="Comma-separated tickers")
    parser.add_argument("--period", type=str, default="1y", help="yfinance period (e.g., 1mo,3mo,6mo,1y,2y,max)")
    parser.add_argument("--interval", type=str, default="1d", help="yfinance interval (e.g., 1d,1wk,1mo)")
    args = parser.parse_args()

    tickers = [x for x in args.tickers.split(",") if x.strip()]
    fetch_csvs(tickers, period=args.period, interval=args.interval, out_dir=BASE_DIR / "data")

    print(f"[{datetime.now().strftime('%H:%M:%S')}] Building Excel dashboard ...")
    builder.main()
    print(f"[{datetime.now().strftime('%H:%M:%S')}] Done. Open: {BASE_DIR / 'Financial_Market_Insights_Dashboard.xlsx'}")


if __name__ == "__main__":
    main()
