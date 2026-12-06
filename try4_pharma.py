"""
Nifty 500 "Buy the 40% crash, never sell" backtest  -- PHARMA / HEALTHCARE SECTOR VERSION
-----------------------------------------------------------------------------------------
Rule:
  - Universe : Nifty 500 stocks (downloaded from NSE index site), filtered by sector
  - Data     : daily prices from yfinance, from START_DATE till today
  - Signal   : close <= (1 - DROP_PCT) * peak price (peak = highest close since START_DATE)
  - Action   : buy INVEST_PER_STOCK rupees at that day's close (once per stock), never sell
  - Capital  : unlimited (every trigger gets bought)
  - Result   : value of holdings at latest close vs. money invested

Install:  pip install yfinance pandas numpy requests openpyxl
Run    :  python nifty500_pharma_crash_buy_backtest.py
"""

import io
from datetime import date

import numpy as np
import pandas as pd
import requests
import yfinance as yf

# ----------------------------- SETTINGS -----------------------------
DROP_PCT = 0.40              # 40% fall from peak triggers a buy
INVEST_PER_STOCK = 100_000   # Rs 1 lakh per stock
START_DATE = "2015-01-01"    # data and trading both start here (runs till today)
PEAK_MODE = "running_max"    # "running_max": high = highest close since START_DATE
                             # "rolling_52w": high = last 52-week high (downloads 1 extra year)
# NSE's current label is "Healthcare" (pharma + hospitals + diagnostics).
# "Pharmaceuticals" is the older label; having both is harmless.
SECTOR_FILTER = ["Healthcare", "Pharmaceuticals"]   # set to None to use all 500 stocks
INDEX_NAME = "Nifty 500"
INDEX_URL = "https://www.niftyindices.com/IndexConstituent/ind_nifty500list.csv"
BENCHMARK_TICKERS = ["^CRSLDX", "^NSEI"]   # Nifty 500 first, Nifty 50 as fallback
LOCAL_CSV = "ind_nifty500list.csv"   # fallback: download manually and put next to script
EXCEL_FILE = "nifty500_pharma_crash_buy_trades.xlsx"
CSV_FILE = "crash_buy_trades_pharma.csv"
# --------------------------------------------------------------------


def get_index_symbols():
    headers = {"User-Agent": "Mozilla/5.0"}
    try:
        r = requests.get(INDEX_URL, headers=headers, timeout=20)
        r.raise_for_status()
        df = pd.read_csv(io.StringIO(r.text))
    except Exception as e:
        print(f"Could not download list ({e}). Trying local file {LOCAL_CSV} ...")
        df = pd.read_csv(LOCAL_CSV)

    if SECTOR_FILTER:
        wanted = [s.strip().lower() for s in SECTOR_FILTER]
        mask = df["Industry"].astype(str).str.strip().str.lower().isin(wanted)
        if not mask.any():
            print("No match for SECTOR_FILTER. Industries available in the file:")
            print(sorted(df["Industry"].dropna().unique()))
            raise SystemExit
        df = df[mask]
        print(f"Sector filter {SECTOR_FILTER}: {len(df)} stocks kept")

    return [s.strip() + ".NS" for s in df["Symbol"].dropna()]


def xirr(cashflows):
    """cashflows: list of (date, amount). Negative = invested, positive = received."""
    if not cashflows:
        return np.nan
    d0 = min(d for d, _ in cashflows)

    def npv(rate):
        return sum(a / (1 + rate) ** ((d - d0).days / 365.0) for d, a in cashflows)

    lo, hi = -0.99, 10.0
    try:
        if npv(lo) * npv(hi) > 0:
            return np.nan
        for _ in range(200):
            mid = (lo + hi) / 2
            if npv(lo) * npv(mid) <= 0:
                hi = mid
            else:
                lo = mid
        return mid
    except Exception:
        return np.nan


def _style_sheet(ws, df, date_cols=(), money_cols=(), pct_cols=(), color_cols=()):
    """Header style, widths, number formats, filters, green/red colouring."""
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    header_fill = PatternFill("solid", start_color="1F3864")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions

    n_rows = ws.max_row
    for i, col in enumerate(df.columns, start=1):
        letter = get_column_letter(i)
        ws.column_dimensions[letter].width = max(12, min(26, len(str(col)) + 4))
        fmt = None
        if col in date_cols:
            fmt = "dd-mmm-yyyy"
        elif col in money_cols:
            fmt = "#,##0.00"
        elif col in pct_cols:
            fmt = '0.00"%"'
        if fmt:
            for r in range(2, n_rows + 1):
                ws.cell(row=r, column=i).number_format = fmt
        if col in color_cols and n_rows > 1:
            rng = f"{letter}2:{letter}{n_rows}"
            ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0"], font=Font(color="006100"), fill=PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")))
            ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], font=Font(color="9C0006"), fill=PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE")))


def export_excel(df, summary_rows, by_year, last_date, path=EXCEL_FILE):
    """Writes every trade (with duration/recovery info) + summary sheets to Excel."""
    t = df.copy()
    for c in ["BuyDate", "BreakevenDate", "OldHighRecoveryDate"]:
        t[c] = pd.to_datetime(t[c])
    t["DropAtBuyPct"] = ((t["BuyPrice"] / t["PeakBeforeBuy"] - 1) * 100).round(2)
    t["Profit"] = (t["CurrentValue"] - t["Invested"]).round(2)
    t["HoldingDays"] = (last_date - t["BuyDate"]).dt.days
    t["MonthsToBreakeven"] = (t["DaysToBreakeven"] / 30.4).round(1)
    t["YearsToOldHigh"] = (t["DaysToOldHigh"] / 365).round(2)
    t["Status"] = np.where(t["DaysToBreakeven"].notna(), "Recovered to buy price", "Still below buy price")

    cols = [
        "Symbol", "BuyDate", "PeakBeforeBuy", "BuyPrice", "DropAtBuyPct", "Shares", "Invested",
        "LastPrice", "CurrentValue", "Profit", "ReturnPct", "HoldingDays", "HoldingYears",
        "Status", "BreakevenDate", "DaysToBreakeven", "MonthsToBreakeven",
        "OldHighRecoveryDate", "DaysToOldHigh", "YearsToOldHigh", "MaxFurtherFallPct",
    ]
    t = t[cols].sort_values("BuyDate")
    underwater = t[t["Status"] == "Still below buy price"].sort_values("ReturnPct")
    summary = pd.DataFrame(summary_rows, columns=["Metric", "Value"])
    by_year = by_year.reset_index()

    with pd.ExcelWriter(path, engine="openpyxl", datetime_format="dd-mmm-yyyy") as xw:
        t.to_excel(xw, sheet_name="All Trades", index=False)
        underwater.to_excel(xw, sheet_name="Still Below Buy Price", index=False)
        by_year.to_excel(xw, sheet_name="By Year", index=False)
        summary.to_excel(xw, sheet_name="Summary", index=False)

        dates = ["BuyDate", "BreakevenDate", "OldHighRecoveryDate"]
        money = ["PeakBeforeBuy", "BuyPrice", "Shares", "Invested", "LastPrice", "CurrentValue", "Profit"]
        pct = ["DropAtBuyPct", "ReturnPct", "MaxFurtherFallPct"]
        colour = ["Profit", "ReturnPct"]
        _style_sheet(xw.sheets["All Trades"], t, dates, money, pct, colour)
        _style_sheet(xw.sheets["Still Below Buy Price"], underwater, dates, money, pct, colour)
        _style_sheet(xw.sheets["By Year"], by_year)
        _style_sheet(xw.sheets["Summary"], summary)
        xw.sheets["Summary"].column_dimensions["A"].width = 38
        xw.sheets["Summary"].column_dimensions["B"].width = 26
        xw.sheets["Summary"].freeze_panes = "A2"
        xw.sheets["Summary"].auto_filter.ref = None

    print(f"Excel saved: {path}  ({len(t)} trades)")


def main():
    symbols = get_index_symbols()
    print(f"{len(symbols)} symbols loaded")

    end = pd.Timestamp(date.today())
    start = pd.Timestamp(START_DATE)
    # running_max: use all data from START_DATE, trading starts on day 1
    # rolling_52w: need one extra year before START_DATE as warm-up
    download_start = start if PEAK_MODE == "running_max" else start - pd.DateOffset(years=1)

    # download in chunks (500 tickers at once often fails / gets rate limited)
    CHUNK = 100
    frames = []
    for i in range(0, len(symbols), CHUNK):
        batch = symbols[i:i + CHUNK]
        print(f"Downloading {i + 1}-{i + len(batch)} of {len(symbols)} ...")
        try:
            part = yf.download(
                batch, start=download_start, end=end,
                auto_adjust=True, progress=False, group_by="column", threads=True,
            )["Close"]
            if isinstance(part, pd.Series):
                part = part.to_frame(batch[0])
            frames.append(part)
        except Exception as e:
            print(f"  batch failed: {e}")
    data = pd.concat(frames, axis=1)
    data = data.loc[:, ~data.columns.duplicated()].dropna(axis=1, how="all")
    print(f"Price data available for {data.shape[1]} stocks")

    # peak reference
    if PEAK_MODE == "rolling_52w":
        peak = data.rolling(252, min_periods=200).max()
    else:
        peak = data.loc[start:].cummax()

    drawdown = data / peak - 1
    window = data.loc[start:]
    dd_window = drawdown.loc[start:]

    trades = []
    last_prices = window.ffill().iloc[-1]

    for sym in window.columns:
        trig = dd_window[sym] <= -DROP_PCT
        if not trig.any():
            continue
        buy_date = trig.idxmax()               # first day trigger hit
        buy_price = window.at[buy_date, sym]
        if pd.isna(buy_price) or buy_price <= 0:
            continue
        shares = INVEST_PER_STOCK / buy_price
        last = last_prices[sym]
        value = shares * last

        # ---- recovery tracking (after the buy day) ----
        after = window[sym].loc[buy_date:].iloc[1:].dropna()
        pk = peak.at[buy_date, sym]
        be_hits = after[after >= buy_price]     # back to my buy price (break-even)
        pk_hits = after[after >= pk]            # back to the old high
        be_date = be_hits.index[0] if len(be_hits) else pd.NaT
        pk_date = pk_hits.index[0] if len(pk_hits) else pd.NaT
        days_be = (be_date - buy_date).days if pd.notna(be_date) else np.nan
        days_pk = (pk_date - buy_date).days if pd.notna(pk_date) else np.nan
        max_fall = (after.min() / buy_price - 1) * 100 if len(after) else 0.0

        trades.append({
            "Symbol": sym.replace(".NS", ""),
            "BuyDate": buy_date.date(),
            "PeakBeforeBuy": round(peak.at[buy_date, sym], 2),
            "BuyPrice": round(buy_price, 2),
            "Shares": round(shares, 2),
            "LastPrice": round(last, 2),
            "Invested": INVEST_PER_STOCK,
            "CurrentValue": round(value, 2),
            "ReturnPct": round((value / INVEST_PER_STOCK - 1) * 100, 2),
            "HoldingYears": round((window.index[-1] - buy_date).days / 365, 2),
            "BreakevenDate": be_date.date() if pd.notna(be_date) else None,
            "DaysToBreakeven": days_be,
            "OldHighRecoveryDate": pk_date.date() if pd.notna(pk_date) else None,
            "DaysToOldHigh": days_pk,
            "MaxFurtherFallPct": round(max_fall, 2),   # worst point after buying
        })

    if not trades:
        print("No stock fell by the threshold in this period.")
        return

    df = pd.DataFrame(trades).sort_values("BuyDate")
    df.to_csv(CSV_FILE, index=False)

    invested = df["Invested"].sum()
    value = df["CurrentValue"].sum()
    cashflows = [(pd.Timestamp(r.BuyDate), -r.Invested) for r in df.itertuples()]
    cashflows.append((window.index[-1], value))

    print("\n================ RESULTS ================")
    print(f"Sector filter     : {SECTOR_FILTER if SECTOR_FILTER else 'None (all stocks)'}")
    print(f"Window            : {window.index[0].date()}  ->  {window.index[-1].date()}")
    print(f"Stocks bought     : {len(df)} of {data.shape[1]}")
    print(f"Total invested    : Rs {invested:,.0f}")
    print(f"Current value     : Rs {value:,.0f}")
    print(f"Profit / Loss     : Rs {value - invested:,.0f}  ({(value / invested - 1) * 100:.2f}%)")
    print(f"XIRR (annualised) : {xirr(cashflows) * 100:.2f}%")
    print(f"Winners           : {(df.ReturnPct > 0).sum()}  |  Losers: {(df.ReturnPct <= 0).sum()}  "
          f"|  Win rate: {(df.ReturnPct > 0).mean() * 100:.1f}%")
    print(f"Avg return/stock  : {df.ReturnPct.mean():.2f}%   Median: {df.ReturnPct.median():.2f}%")

    # ---------------- RECOVERY ANALYSIS ----------------
    n = len(df)
    be = df["DaysToBreakeven"].dropna()
    pk = df["DaysToOldHigh"].dropna()
    print("\n------------- RECOVERY ANALYSIS -------------")
    print(f"Back to my buy price : {len(be)} of {n} stocks ({len(be) / n * 100:.1f}%)")
    if len(be):
        print(f"   Average {be.mean():.0f} days ({be.mean() / 30.4:.1f} months) | "
              f"Median {be.median():.0f} days ({be.median() / 30.4:.1f} months) | "
              f"Fastest {be.min():.0f} d | Slowest {be.max():.0f} d")
    print(f"Back to old high     : {len(pk)} of {n} stocks ({len(pk) / n * 100:.1f}%)")
    if len(pk):
        print(f"   Average {pk.mean():.0f} days ({pk.mean() / 365:.1f} yrs) | "
              f"Median {pk.median():.0f} days ({pk.median() / 365:.1f} yrs) | "
              f"Slowest {pk.max():.0f} d")
    print(f"Avg further fall after buying: {df.MaxFurtherFallPct.mean():.1f}%  "
          f"(worst: {df.MaxFurtherFallPct.min():.1f}%)")

    waiting = df[df["DaysToBreakeven"].isna()]
    print(f"\nStill below buy price today: {len(waiting)} stocks")
    if len(waiting):
        print(waiting.sort_values("HoldingYears", ascending=False)
              [["Symbol", "BuyDate", "BuyPrice", "LastPrice", "ReturnPct", "HoldingYears"]]
              .head(10).to_string(index=False))

    # Recovery time by buy year (shows crash periods like 2020 vs 2022 separately)
    df["BuyYear"] = pd.to_datetime(df["BuyDate"]).dt.year
    by_year = df.groupby("BuyYear").agg(
        Buys=("Symbol", "count"),
        AvgReturnPct=("ReturnPct", "mean"),
        MedianDaysToBreakeven=("DaysToBreakeven", "median"),
        PctRecovered=("DaysToBreakeven", lambda s: s.notna().mean() * 100),
    ).round(1)
    print("\nBy year of buy:\n", by_year.to_string())
    df = df.drop(columns="BuyYear")
    df.to_csv(CSV_FILE, index=False)

    # ---------------- EXCEL EXPORT ----------------
    summary_rows = [
        ("Start date", window.index[0].date()),
        ("End date", window.index[-1].date()),
        ("Sector filter", ", ".join(SECTOR_FILTER) if SECTOR_FILTER else "None (all stocks)"),
        ("Drop trigger (from high)", f"{DROP_PCT * 100:.0f}%"),
        ("Peak mode", PEAK_MODE),
        ("Invested per stock (Rs)", INVEST_PER_STOCK),
        ("Stocks in universe (with data)", data.shape[1]),
        ("Stocks bought", n),
        ("Total invested (Rs)", round(invested, 2)),
        ("Current value (Rs)", round(value, 2)),
        ("Profit / Loss (Rs)", round(value - invested, 2)),
        ("Total return %", round((value / invested - 1) * 100, 2)),
        ("XIRR %", round(xirr(cashflows) * 100, 2)),
        ("Win rate %", round((df.ReturnPct > 0).mean() * 100, 1)),
        ("Avg return per stock %", round(df.ReturnPct.mean(), 2)),
        ("Median return per stock %", round(df.ReturnPct.median(), 2)),
        ("Recovered to buy price (count)", len(be)),
        ("Recovered to buy price %", round(len(be) / n * 100, 1)),
        ("Avg days to break-even", round(be.mean(), 0) if len(be) else None),
        ("Median days to break-even", round(be.median(), 0) if len(be) else None),
        ("Max days to break-even", round(be.max(), 0) if len(be) else None),
        ("Recovered to old high (count)", len(pk)),
        ("Recovered to old high %", round(len(pk) / n * 100, 1)),
        ("Avg days to old high", round(pk.mean(), 0) if len(pk) else None),
        ("Median days to old high", round(pk.median(), 0) if len(pk) else None),
        ("Still below buy price (count)", len(waiting)),
        ("Avg further fall after buying %", round(df.MaxFurtherFallPct.mean(), 1)),
        ("Worst further fall after buying %", round(df.MaxFurtherFallPct.min(), 1)),
    ]
    export_excel(df, summary_rows, by_year, window.index[-1])
    print("\nBest 5 :\n", df.nlargest(5, "ReturnPct")[["Symbol", "BuyDate", "BuyPrice", "LastPrice", "ReturnPct"]].to_string(index=False))
    print("\nWorst 5:\n", df.nsmallest(5, "ReturnPct")[["Symbol", "BuyDate", "BuyPrice", "LastPrice", "ReturnPct"]].to_string(index=False))

    # Benchmark: same money put in the index on the same dates
    for tick in BENCHMARK_TICKERS:
        try:
            nifty = yf.download(tick, start=start, end=end, auto_adjust=True, progress=False)["Close"].squeeze().dropna()
            if len(nifty) < 100:
                continue
            units = 0.0
            for r in df.itertuples():
                px = nifty.loc[pd.Timestamp(r.BuyDate):].iloc[0]
                units += r.Invested / px
            bench_value = units * nifty.iloc[-1]
            bench_cf = [(pd.Timestamp(r.BuyDate), -r.Invested) for r in df.itertuples()]
            bench_cf.append((nifty.index[-1], bench_value))
            print(f"\nBenchmark ({tick}, same Rs on same dates): Rs {bench_value:,.0f} "
                  f"({(bench_value / invested - 1) * 100:.2f}%), XIRR {xirr(bench_cf) * 100:.2f}%")
            break
        except Exception as e:
            print(f"Benchmark {tick} skipped:", e)

    print(f"\nAll trades saved to {EXCEL_FILE} (and {CSV_FILE})")


if __name__ == "__main__":
    main()