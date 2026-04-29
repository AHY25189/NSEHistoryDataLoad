from kiteconnect import KiteConnect
import pandas as pd
from datetime import datetime, timedelta
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import time
import sys

# Force unbuffered output
sys.stdout.reconfigure(line_buffering=True)

# ============================================
# UPDATE THESE VALUES BEFORE RUNNING
# ============================================
API_KEY = "sc3pb8gdctko03xo"
ACCESS_TOKEN = "sBgzotEQOnlWHhv4xQb77zLgshlaLZv8"
# ============================================

STOCK_LIST_FILE = "C:/Users/ADMIN/Downloads/stock_list.csv"

# Output file includes ISO week number (e.g. stock_data_W17_2026.xlsx)
_today = datetime.today()
_iso_year, _iso_week, _ = _today.isocalendar()
OUTPUT_FILE = f"D:/Projects/NSE-History-Data_load/stock_data_W{_iso_week:02d}_{_iso_year}.xlsx"

# Rate limit: Zerodha allows ~3 historical API requests/sec
API_DELAY = 0.35


def load_stocks_from_csv(csv_path):
    df = pd.read_csv(csv_path)
    # Use the first column regardless of its header name
    symbols = df.iloc[:, 0].dropna().astype(str).str.strip().tolist()
    # Remove any blank or numeric-only entries
    return [s for s in symbols if s and not s.isdigit()]


def get_instrument_tokens(kite, symbols):
    instruments = kite.instruments("NSE")
    token_map = {}
    name_map = {}
    for inst in instruments:
        if inst["tradingsymbol"] in symbols:
            token_map[inst["tradingsymbol"]] = inst["instrument_token"]
            name_map[inst["tradingsymbol"]] = inst["name"]
    return token_map, name_map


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


def format_volume(vol):
    if vol >= 1_000_000:
        return f"{vol / 1_000_000:.1f}M"
    elif vol >= 1_000:
        return f"{vol / 1_000:.1f}K"
    return str(int(vol))


def build_report(stocks_data, name_map):
    # Get all unique trading dates across stocks, sorted descending (latest first)
    all_dates = set()
    for df in stocks_data.values():
        all_dates.update(df["Date"].tolist())
    sorted_dates = sorted(all_dates, reverse=True)

    # Determine the most recent Friday in the dataset
    friday_dates = [d for d in sorted_dates if d.weekday() == 4]
    latest_friday = friday_dates[0] if friday_dates else None

    # Build header row 1 (merged-style: date label spanning 6 cols) and row 2 (sub-headers)
    friday_label = latest_friday.strftime("%d-%b-%Y") if latest_friday else "Friday"
    summary_cols = [
        "Symbol", "Company Name", "Previous Close",
        "High Average for last 7 days", "Low Average for last 7 days",
        "Average Difference", "Average Volume 7 Days",
        f"Intraday Range ({friday_label})",
    ]

    # Day-wise sub-columns per date
    day_sub_cols = ["Open", "High", "Low", "Close", "DIFF", "Volume"]

    # Build rows
    rows = []
    for symbol, df in stocks_data.items():
        df_sorted = df.sort_values("Date", ascending=True).reset_index(drop=True)

        # Summary calculations
        prev_close = df_sorted.iloc[-2]["Close"] if len(df_sorted) >= 2 else None
        last_7 = df_sorted.tail(7)
        high_avg_7 = round(last_7["High"].mean(), 2)
        low_avg_7 = round(last_7["Low"].mean(), 2)
        avg_diff = round(high_avg_7 - low_avg_7, 3)
        avg_vol_7 = format_volume(last_7["Volume"].mean())

        # Intraday Range = latest Friday's High - Low
        date_data = df_sorted.set_index("Date")
        if latest_friday is not None and latest_friday in date_data.index:
            fri = date_data.loc[latest_friday]
            intraday_range = round(fri["High"] - fri["Low"], 2)
        else:
            intraday_range = None

        row = {
            "Symbol": symbol,
            "Company Name": name_map.get(symbol, ""),
            "Previous Close": prev_close,
            "High Average for last 7 days": high_avg_7,
            "Low Average for last 7 days": low_avg_7,
            "Average Difference": avg_diff,
            "Average Volume 7 Days": avg_vol_7,
            f"Intraday Range ({friday_label})": intraday_range,
        }

        for dt in sorted_dates:
            date_label = dt.strftime("%#d-%b")
            if dt in date_data.index:
                d = date_data.loc[dt]
                row[f"Open|{date_label}"] = d["Open"]
                row[f"High|{date_label}"] = d["High"]
                row[f"Low|{date_label}"] = d["Low"]
                row[f"Close|{date_label}"] = d["Close"]
                row[f"DIFF|{date_label}"] = round(d["High"] - d["Low"], 2)
                row[f"Volume|{date_label}"] = d["Volume"]
            else:
                for sub in day_sub_cols:
                    row[f"{sub}|{date_label}"] = None

        rows.append(row)

    result_df = pd.DataFrame(rows)
    # Sort descending by Intraday Range (NaN values go to the bottom)
    intraday_col = f"Intraday Range ({friday_label})"
    if intraday_col in result_df.columns:
        result_df = result_df.sort_values(
            intraday_col, ascending=False, na_position="last"
        ).reset_index(drop=True)

    return result_df, sorted_dates, summary_cols, day_sub_cols


def write_report(output_file, report_data, stocks_data):
    rows_df, sorted_dates, summary_cols, day_sub_cols = report_data

    wb = None
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        # Write a dummy to create the workbook
        pd.DataFrame().to_excel(writer, sheet_name="Report", index=False)
        wb = writer.book
        ws = wb["Report"]

        yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        bold_font = Font(bold=True)
        center_align = Alignment(horizontal="center", wrap_text=True)
        header_font = Font(bold=True, size=10)

        # --- Row 1: Date headers (merged over 6 columns each) ---
        # Summary columns span rows 1-2 (merged)
        num_summary = len(summary_cols)
        for i, col_name in enumerate(summary_cols):
            col_idx = i + 1
            ws.merge_cells(start_row=1, start_column=col_idx, end_row=2, end_column=col_idx)
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.font = header_font
            cell.alignment = center_align

        # Date group headers in row 1, sub-headers in row 2
        for d_idx, dt in enumerate(sorted_dates):
            date_label = dt.strftime("%d-%b-%Y")
            start_col = num_summary + 1 + (d_idx * len(day_sub_cols))
            end_col = start_col + len(day_sub_cols) - 1

            # Merge date header across 6 columns
            ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
            date_cell = ws.cell(row=1, column=start_col, value=date_label)
            date_cell.font = header_font
            date_cell.alignment = center_align
            date_cell.fill = yellow_fill

            # Sub-headers in row 2
            for s_idx, sub in enumerate(day_sub_cols):
                sub_cell = ws.cell(row=2, column=start_col + s_idx, value=sub)
                sub_cell.font = bold_font
                sub_cell.alignment = center_align
                sub_cell.fill = yellow_fill

        # --- Data rows starting from row 3 ---
        for r_idx, (_, row) in enumerate(rows_df.iterrows()):
            data_row = r_idx + 3

            # Summary columns
            for c_idx, col_name in enumerate(summary_cols):
                ws.cell(row=data_row, column=c_idx + 1, value=row.get(col_name))

            # Day-wise columns
            for d_idx, dt in enumerate(sorted_dates):
                date_label = dt.strftime("%#d-%b")
                start_col = num_summary + 1 + (d_idx * len(day_sub_cols))
                for s_idx, sub in enumerate(day_sub_cols):
                    key = f"{sub}|{date_label}"
                    ws.cell(row=data_row, column=start_col + s_idx, value=row.get(key))

        # Auto-adjust column widths
        total_cols = num_summary + len(sorted_dates) * len(day_sub_cols)
        for col_idx in range(1, total_cols + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for row_idx in range(1, len(rows_df) + 3):
                cell = ws.cell(row=row_idx, column=col_idx)
                val_len = len(str(cell.value or ""))
                if val_len > max_len:
                    max_len = val_len
            ws.column_dimensions[col_letter].width = max(max_len + 2, 10)

    print(f"Done! Report saved to {output_file} ({len(rows_df)} stocks)")


def main():
    kite = KiteConnect(api_key=API_KEY)
    kite.set_access_token(ACCESS_TOKEN)

    to_date = datetime.today()
    from_date = to_date - timedelta(days=30)

    print(f"Loading symbols from {STOCK_LIST_FILE}...")
    stocks = load_stocks_from_csv(STOCK_LIST_FILE)
    print(f"Loaded {len(stocks)} symbols")

    print("Fetching NSE instrument list...")
    token_map, name_map = get_instrument_tokens(kite, set(stocks))
    print(f"Matched {len(token_map)} symbols to instrument tokens")

    missing = [s for s in stocks if s not in token_map]
    if missing:
        print(f"WARNING: {len(missing)} symbols not found in NSE instruments")

    stocks_data = {}
    total = len(stocks)
    for idx, symbol in enumerate(stocks, 1):
        if symbol not in token_map:
            continue

        print(f"[{idx}/{total}] Fetching {symbol}...")
        try:
            df = fetch_historical_data(kite, token_map[symbol], from_date, to_date)
        except Exception as e:
            print(f"  ERROR: {e}")
            time.sleep(API_DELAY)
            continue

        if df.empty:
            print(f"  No data")
            time.sleep(API_DELAY)
            continue

        stocks_data[symbol] = df
        print(f"  {len(df)} rows")
        time.sleep(API_DELAY)

    if not stocks_data:
        print("\nNo data fetched for any stock. Check your API credentials.")
        return

    print(f"\nBuilding report for {len(stocks_data)} stocks...")
    report_data = build_report(stocks_data, name_map)
    write_report(OUTPUT_FILE, report_data, stocks_data)


if __name__ == "__main__":
    main()
