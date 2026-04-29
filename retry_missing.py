from kiteconnect import KiteConnect
import pandas as pd
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import time
import sys

sys.stdout.reconfigure(line_buffering=True)

API_KEY = "meuy7mf6q0pi7ags"
ACCESS_TOKEN = "wwR56A8wOGHM5IOkzPw61560TaFbDuFB"

MISSING_FILE = "D:/Projects/NSE-History-Data_load/missing_symbols.xlsx"
REPORT_FILE = "D:/Projects/NSE-History-Data_load/stock_data.xlsx"
STILL_MISSING_FILE = "D:/Projects/NSE-History-Data_load/missing_symbols.xlsx"

API_DELAY = 0.35


def format_volume(vol):
    if vol >= 1_000_000:
        return f"{vol / 1_000_000:.1f}M"
    elif vol >= 1_000:
        return f"{vol / 1_000:.1f}K"
    return str(int(vol))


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
    return df


def find_in_all_exchanges(kite, symbols):
    """Search across all exchanges for the symbols."""
    print("Fetching full instrument list (all exchanges)...")
    all_instruments = kite.instruments()
    print(f"Total instruments across exchanges: {len(all_instruments)}")

    # Prefer NSE, then BSE, then others
    exchange_priority = {"NSE": 0, "BSE": 1, "NFO": 2, "BFO": 3, "MCX": 4, "CDS": 5}

    found = {}
    for inst in all_instruments:
        sym = inst["tradingsymbol"]
        if sym in symbols and inst.get("instrument_type") == "EQ":
            exch = inst.get("exchange", "")
            if sym not in found or exchange_priority.get(exch, 99) < exchange_priority.get(found[sym]["exchange"], 99):
                found[sym] = {
                    "instrument_token": inst["instrument_token"],
                    "exchange": exch,
                    "name": inst.get("name", ""),
                }
    return found


def build_row(symbol, df, name, sorted_dates):
    """Build a row matching the Report format."""
    df_sorted = df.sort_values("Date", ascending=True).reset_index(drop=True)

    prev_close = df_sorted.iloc[-2]["Close"] if len(df_sorted) >= 2 else None
    last_7 = df_sorted.tail(7)
    high_avg_7 = round(last_7["High"].mean(), 2)
    low_avg_7 = round(last_7["Low"].mean(), 2)
    avg_diff = round(high_avg_7 - low_avg_7, 3)
    avg_vol_7 = format_volume(last_7["Volume"].mean())

    row_values = [symbol, name, prev_close, high_avg_7, low_avg_7, avg_diff, avg_vol_7]

    date_data = df_sorted.set_index("Date")
    for dt in sorted_dates:
        if dt in date_data.index:
            d = date_data.loc[dt]
            row_values.extend([
                d["Open"], d["High"], d["Low"], d["Close"],
                round(d["High"] - d["Low"], 2), d["Volume"],
            ])
        else:
            row_values.extend([None] * 6)
    return row_values


def get_report_dates(ws, num_summary=7, num_sub=6):
    """Extract the date columns from row 1 of the Report sheet."""
    sorted_dates = []
    col = num_summary + 1
    max_col = ws.max_column
    while col <= max_col:
        cell_val = ws.cell(row=1, column=col).value
        if cell_val:
            try:
                dt = datetime.strptime(str(cell_val), "%d-%b-%Y").date()
                sorted_dates.append(dt)
            except ValueError:
                pass
        col += num_sub
    return sorted_dates


def main():
    kite = KiteConnect(api_key=API_KEY)
    kite.set_access_token(ACCESS_TOKEN)

    print(f"Reading missing symbols from {MISSING_FILE}...")
    missing_df = pd.read_excel(MISSING_FILE)
    missing_symbols = missing_df.iloc[:, 0].dropna().astype(str).str.strip().tolist()
    print(f"Missing symbols: {len(missing_symbols)}")

    found = find_in_all_exchanges(kite, set(missing_symbols))
    print(f"Found in other exchanges: {len(found)}")
    for sym, info in found.items():
        print(f"  {sym} -> {info['exchange']}")

    still_missing = [s for s in missing_symbols if s not in found]
    print(f"Still missing: {len(still_missing)}")

    if not found:
        print("No additional symbols found. Updating missing list only.")
        pd.DataFrame({"Symbol": still_missing}).to_excel(STILL_MISSING_FILE, index=False)
        return

    # Load the existing Report workbook
    print(f"\nLoading existing report: {REPORT_FILE}")
    wb = load_workbook(REPORT_FILE)
    ws = wb["Report"]
    sorted_dates = get_report_dates(ws)
    print(f"Report has {len(sorted_dates)} date columns")

    # Fetch historical data for found symbols
    to_date = datetime.today()
    from_date = to_date - timedelta(days=30)

    fetched = {}
    total = len(found)
    for idx, (symbol, info) in enumerate(found.items(), 1):
        print(f"[{idx}/{total}] Fetching {symbol} from {info['exchange']}...")
        try:
            df = fetch_historical_data(kite, info["instrument_token"], from_date, to_date)
        except Exception as e:
            print(f"  ERROR: {e}")
            time.sleep(API_DELAY)
            continue

        if df.empty:
            print(f"  No data")
            time.sleep(API_DELAY)
            continue

        fetched[symbol] = (df, info["name"])
        print(f"  {len(df)} rows")
        time.sleep(API_DELAY)

    if not fetched:
        print("No data fetched for any missing symbol.")
        return

    # Append new rows to the Report sheet
    print(f"\nAppending {len(fetched)} new rows to Report sheet...")
    next_row = ws.max_row + 1
    for symbol, (df, name) in fetched.items():
        row_values = build_row(symbol, df, name, sorted_dates)
        for col_idx, val in enumerate(row_values, 1):
            ws.cell(row=next_row, column=col_idx, value=val)
        next_row += 1

    wb.save(REPORT_FILE)
    print(f"Updated report saved to {REPORT_FILE}")

    # Update still-missing list
    truly_missing = [s for s in still_missing if s not in fetched]
    # Also add any "found" symbols that failed to fetch data
    truly_missing += [s for s in found if s not in fetched]
    pd.DataFrame({"Symbol": sorted(set(truly_missing))}).to_excel(STILL_MISSING_FILE, index=False)
    print(f"Updated missing list ({len(set(truly_missing))}) saved to {STILL_MISSING_FILE}")


if __name__ == "__main__":
    main()
