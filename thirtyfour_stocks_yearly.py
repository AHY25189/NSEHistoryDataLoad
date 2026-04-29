"""
Fetch 1-year daily OHLCV data + 3/6/9/12-month high prices for 35 stocks
from C:/Users/ADMIN/Downloads/34 Stocks Lists - 27 Apr 2026.xlsx

Output: D:/Projects/NSE-History-Data_load/34stocks_1year.xlsx

Does NOT modify any existing files.
"""

from kiteconnect import KiteConnect
import pandas as pd
from datetime import date, timedelta
from openpyxl.styles import PatternFill, Font, Alignment
import time
import sys

sys.stdout.reconfigure(line_buffering=True)

# ============================================
# Credentials
# ============================================
API_KEY = "sc3pb8gdctko03xo"
ACCESS_TOKEN = "Qt9UOTzEaY754fAAAnVreiH3vP04hveQ"

# ============================================
# Config
# ============================================
INPUT_FILE = "C:/Users/ADMIN/Downloads/34 Stocks Lists - 27 Apr 2026.xlsx"
OUTPUT_FILE = "D:/Projects/NSE-History-Data_load/34stocks_1year.xlsx"

FROM_DATE = date(2025, 4, 23)
TO_DATE = date(2026, 4, 27)

API_DELAY = 0.35


def load_stocks(input_file):
    df = pd.read_excel(input_file)
    return [
        {"symbol": str(row["Symbol"]).strip(), "company": str(row["Company Name"]).strip()}
        for _, row in df.iterrows()
        if pd.notna(row["Symbol"])
    ]


def get_instrument_token_map(kite, symbols):
    """Search NSE first, then BSE."""
    token_map = {}
    nse = kite.instruments("NSE")
    nse_lookup = {i["tradingsymbol"]: i for i in nse if i.get("instrument_type") == "EQ"}
    remaining = set(symbols)
    for sym in list(remaining):
        if sym in nse_lookup:
            token_map[sym] = {"token": nse_lookup[sym]["instrument_token"], "exchange": "NSE"}
            remaining.remove(sym)
    if remaining:
        bse = kite.instruments("BSE")
        bse_lookup = {i["tradingsymbol"]: i for i in bse if i.get("instrument_type") == "EQ"}
        for sym in list(remaining):
            if sym in bse_lookup:
                token_map[sym] = {"token": bse_lookup[sym]["instrument_token"], "exchange": "BSE"}
                remaining.remove(sym)
    return token_map, remaining


def fetch_historical_data(kite, instrument_token, from_date, to_date):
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
    cutoff = reference_date - timedelta(days=months_back * 30)
    filtered = df[df["Date"] >= cutoff]
    if filtered.empty:
        return None
    return round(filtered["High"].max(), 2)


def main():
    kite = KiteConnect(api_key=API_KEY)
    kite.set_access_token(ACCESS_TOKEN)

    print(f"Date range: {FROM_DATE} to {TO_DATE}")
    stocks = load_stocks(INPUT_FILE)
    print(f"Loaded {len(stocks)} stocks from {INPUT_FILE}")

    print("\nLooking up instrument tokens...")
    symbols = [s["symbol"] for s in stocks]
    token_map, missing = get_instrument_token_map(kite, symbols)

    for s in stocks:
        sym = s["symbol"]
        if sym in token_map:
            print(f"  {sym:12s} -> {token_map[sym]['exchange']}")
        else:
            print(f"  {sym:12s} -> NOT FOUND")

    print("\nFetching historical data...")
    stocks_data = {}
    for stock in stocks:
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
        stocks_data[sym] = {"df": df, "company": stock["company"], "exchange": info["exchange"]}
        print(f"    {len(df)} rows")
        time.sleep(API_DELAY)

    if not stocks_data:
        print("No data fetched. Exiting.")
        return

    print("\nBuilding summary with 3/6/9/12-month highs...")
    summary_rows = []
    for stock in stocks:
        sym = stock["symbol"]
        if sym not in stocks_data:
            summary_rows.append({
                "Symbol": sym,
                "Company Name": stock["company"],
                "Exchange": "N/A",
                "3-Month High": None,
                "6-Month High": None,
                "9-Month High": None,
                "12-Month High": None,
                "Data Points": 0,
            })
            continue
        info = stocks_data[sym]
        df = info["df"]
        ref = df["Date"].max()
        summary_rows.append({
            "Symbol": sym,
            "Company Name": info["company"],
            "Exchange": info["exchange"],
            "3-Month High": period_high(df, 3, ref),
            "6-Month High": period_high(df, 6, ref),
            "9-Month High": period_high(df, 9, ref),
            "12-Month High": period_high(df, 12, ref),
            "Data Points": len(df),
        })
    summary_df = pd.DataFrame(summary_rows)

    print(f"\nWriting to {OUTPUT_FILE}...")
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        for stock in stocks:
            sym = stock["symbol"]
            if sym not in stocks_data:
                continue
            stocks_data[sym]["df"].to_excel(writer, sheet_name=sym[:31], index=False)

        yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        bold = Font(bold=True)
        center = Alignment(horizontal="center")
        ws = writer.sheets["Summary"]
        for cell in ws[1]:
            cell.font = bold
            cell.alignment = center
            if str(cell.value or "") in ("3-Month High", "6-Month High", "9-Month High", "12-Month High"):
                cell.fill = yellow

        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            for col_cells in ws.columns:
                col_letter = col_cells[0].column_letter
                max_len = max((len(str(c.value or "")) for c in col_cells), default=0)
                ws.column_dimensions[col_letter].width = max(max_len + 2, 12)

    print(f"\nDone! {len(stocks_data)}/{len(stocks)} stocks saved to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
