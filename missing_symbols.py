from kiteconnect import KiteConnect
import pandas as pd

API_KEY = "meuy7mf6q0pi7ags"
ACCESS_TOKEN = "wwR56A8wOGHM5IOkzPw61560TaFbDuFB"

STOCK_LIST_FILE = "C:/Users/ADMIN/Downloads/stock_list.csv"
OUTPUT_FILE = "D:/Projects/NSE-History-Data_load/missing_symbols.xlsx"


def main():
    kite = KiteConnect(api_key=API_KEY)
    kite.set_access_token(ACCESS_TOKEN)

    print(f"Loading symbols from {STOCK_LIST_FILE}...")
    df = pd.read_csv(STOCK_LIST_FILE)
    symbols = df.iloc[:, 0].dropna().astype(str).str.strip().tolist()
    symbols = [s for s in symbols if s and not s.isdigit()]
    print(f"Loaded {len(symbols)} symbols")

    print("Fetching NSE instrument list...")
    instruments = kite.instruments("NSE")
    nse_symbols = {inst["tradingsymbol"] for inst in instruments}
    print(f"NSE has {len(nse_symbols)} instruments")

    missing = [s for s in symbols if s not in nse_symbols]
    print(f"Missing: {len(missing)} symbols")

    missing_df = pd.DataFrame({"Symbol": missing})
    missing_df.to_excel(OUTPUT_FILE, index=False)
    print(f"Saved to {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
