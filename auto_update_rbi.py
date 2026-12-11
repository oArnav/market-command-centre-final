import pandas as pd
import yfinance as yf
from datetime import timedelta

CSV_PATH = "rbi_master_table.csv"

def main():
    df = pd.read_csv(CSV_PATH)
    nsei = yf.Ticker("^NSEI").history(start="2025-01-01")["Close"]
    if nsei.empty:
        print("No Nifty data fetched.")
        return
    nsei.index = pd.to_datetime(nsei.index).tz_localize(None)
    latest_dt = nsei.index[-1]

    updated = False
    for idx, row in df.iterrows():
        if pd.isna(row["Return_3M_Pct"]) or pd.isna(row["Nifty_3M_Later"]):
            target_dt = pd.Timestamp(row["Date"]) + timedelta(days=90)
            if target_dt <= latest_dt:
                sub = nsei[nsei.index >= target_dt]
                if not sub.empty:
                    c3 = round(float(sub.iloc[0]), 2)
                    c0 = float(row["Nifty_Decision_Date"])
                    df.at[idx, "Nifty_3M_Later"] = c3
                    df.at[idx, "Return_3M_Pct"] = round((c3 - c0) / c0 * 100, 2)
                    updated = True

    if updated:
        df.to_csv(CSV_PATH, index=False)
        print("Updated rbi_master_table.csv with completed 3M Nifty returns.")
    else:
        print("No pending 3M windows completed yet.")

if __name__ == "__main__":
    main()
