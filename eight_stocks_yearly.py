"""
Fetch 1-year daily OHLCV data for 8 specific stocks plus 6/9/12-month high prices.
Output: D:/Projects/NSE-History-Data_load/8stocks_1year.xlsx

Does NOT modify any existing files (main.py, stock_data.xlsx, etc).
"""

from kiteconnect import KiteConnect
import pandas as pd
from datetime import datetime, date, timedelta
from openpyxl.styles import PatternFill, Font, Alignment
import time
import sys

sys.stdout.reconfigure(line_buffering=True)

# ============================================
# Credentials (separate from main.py)
# ============================================
API_KEY = "sc3pb8gdctko03xo"
ACCESS_TOKEN = "sBgzotEQOnlWHhv4xQb77zLgshlaLZv8"

# ============================================
# Config
# ============================================
FROM_DATE = date(2025, 4, 23)
TO_DATE = date(2026, 4, 23)

OUTPUT_FILE = "D:/Projects/NSE-History-Data_load/8stocks_1year.xlsx"

STOCKS = [
    {"symbol": "KIRLFER",    "company": "Kirloskar Ferrous Industries Ltd"},
    {"symbol": "WOCKPHARMA", "company": "Wockhardt Ltd"},
    {"symbol": "EPACK",      "company": "EPACK Prefab Technologies Limited"},
    {"symbol": "BANCOINDIA", "company": "Banco Products (India) Ltd"},
    {"symbol": "PGEL",       "company": "PG Electroplast Ltd"},
    {"symbol": "RML",        "company": "Rane (Madras) Ltd"},
    {"symbol": "ORCHPHARMA", "company": "Orchid Pharma Limited"},
    {"symbol": "ETERNAL",    "company": "Zomato Limited (now Eternal Ltd)"},
]

API_DELAY = 0.35


def get_instrument_token_map(kite, symbols):
    """Search NSE first, then BSE for each symbol."""
    token_map = {}

    # Try NSE first
    nse_instruments = kite.instruments("NSE")
    nse_lookup = {inst["tradingsymbol"]: inst for inst in nse_instruments if inst.get("instrument_type") == "EQ"}

    remaining = set(symbols)
    for sym in list(remaining):
        if sym in nse_lookup:
            token_map[sym] = {
                "token": nse_lookup[sym]["instrument_token"],
                "exchange": "NSE",
            }
            remaining.remove(sym)

    # Try BSE for any not found
    if remaining:
        bse_instruments = kite.instruments("BSE")
        bse_lookup = {inst["tradingsymbol"]: inst for inst in bse_instruments if inst.get("instrument_type") == "EQ"}
        for sym in list(remaining):
            if sym in bse_lookup:
                token_map[sym] = {
                    "token": bse_lookup[sym]["instrument_token"],
                    "exchange": "BSE",
                }
                remaining.remove(sym)

    return token_map, remaining


def fetch_historical_data(kite, instrument_token, from_date, to_date):
    """Fetch daily OHLCV data."""
    data = kite.historical_data(
        instrument_token=instrument_token,
        from_date=from_date,
        to_date=to_date,
        interval="day",
    )
    df = pd.DataFrame(data)
    if not df.empty:
        df = df[["date", "open", "high", "low", "close", "volume"]]
        df.columns = ["Date", "Open", "High", "Low", "Close", "Volume"]
        df["Date"] = pd.to_datetime(df["Date"]).dt.date
        df = df.sort_values("Date", ascending=True).reset_index(drop=True)
    return df


def period_high(df, months_back, reference_date):
    """Return the highest High price in the last N months ending at reference_date."""
    # Approximate month = 30 days
    cutoff = reference_date - timedelta(days=months_back * 30)
    filtered = df[df["Date"] >= cutoff]
    if filtered.empty:
        return None
    return round(filtered["High"].max(), 2)


def main():
    kite = KiteConnect(api_key=API_KEY)
    kite.set_access_token(ACCESS_TOKEN)

    print(f"Date range: {FROM_DATE} to {TO_DATE}")
    print(f"\nLooking up instrument tokens for {len(STOCKS)} stocks...")
    symbols = [s["symbol"] for s in STOCKS]
    token_map, missing = get_instrument_token_map(kite, symbols)

    for s in STOCKS:
        if s["symbol"] in token_map:
            print(f"  {s['symbol']:12s} -> {token_map[s['symbol']]['exchange']}")
        else:
            print(f"  {s['symbol']:12s} -> NOT FOUND")

    if missing:
        print(f"\nWARNING: {len(missing)} symbols not found: {missing}")

    # Fetch data
    print(f"\nFetching historical data...")
    stocks_data = {}
    for stock in STOCKS:
        sym = stock["symbol"]
        if sym not in token_map:
            continue
        info = token_map[sym]
        print(f"  Fetching {sym} from {info['exchange']}...")
        try:
            df = fetch_historical_data(kite, info["token"], FROM_DATE, TO_DATE)
        except Exception as e:
            print(f"    ERROR: {e}")
            time.sleep(API_DELAY)
            continue

        if df.empty:
            print(f"    No data")
            time.sleep(API_DELAY)
            continue

        stocks_data[sym] = {
            "df": df,
            "company": stock["company"],
            "exchange": info["exchange"],
        }
        print(f"    {len(df)} rows")
        time.sleep(API_DELAY)

    if not stocks_data:
        print("No data fetched. Exiting.")
        return

    # Build summary
    print("\nBuilding summary with 6/9/12-month highs...")
    summary_rows = []
    for stock in STOCKS:
        sym = stock["symbol"]
        if sym not in stocks_data:
            summary_rows.append({
                "Symbol": sym,
                "Company Name": stock["company"],
                "Exchange": "N/A",
                "6-Month High": None,
                "9-Month High": None,
                "12-Month High": None,
                "Data Points": 0,
            })
            continue

        info = stocks_data[sym]
        df = info["df"]
        ref = df["Date"].max()
        h6 = period_high(df, 6, ref)
        h9 = period_high(df, 9, ref)
        h12 = period_high(df, 12, ref)
        summary_rows.append({
            "Symbol": sym,
            "Company Name": info["company"],
            "Exchange": info["exchange"],
            "6-Month High": h6,
            "9-Month High": h9,
            "12-Month High": h12,
            "Data Points": len(df),
        })

    summary_df = pd.DataFrame(summary_rows)

    # Write Excel
    print(f"\nWriting to {OUTPUT_FILE}...")
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        # Summary sheet first
        summary_df.to_excel(writer, sheet_name="Summary", index=False)

        # One sheet per stock
        for stock in STOCKS:
            sym = stock["symbol"]
            if sym not in stocks_data:
                continue
            df = stocks_data[sym]["df"]
            df.to_excel(writer, sheet_name=sym, index=False)

        # Styling
        yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        bold_font = Font(bold=True)
        center = Alignment(horizontal="center")

        # Style Summary header
        ws = writer.sheets["Summary"]
        for cell in ws[1]:
            cell.font = bold_font
            cell.alignment = center
            header = str(cell.value or "")
            if header in ("6-Month High", "9-Month High", "12-Month High"):
                cell.fill = yellow_fill

        # Auto-width all sheets
        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            for col_cells in ws.columns:
                col_letter = col_cells[0].column_letter
                max_len = 0
                for cell in col_cells:
                    val_len = len(str(cell.value or ""))
                    if val_len > max_len:
                        max_len = val_len
                ws.column_dimensions[col_letter].width = max(max_len + 2, 12)

    print(f"\nDone! {len(stocks_data)}/{len(STOCKS)} stocks saved to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
