# Nifty 500 Crash Buyer 📉➡️📈

A backtest of a simple contrarian strategy on Indian stocks:
**buy any Nifty 500 stock once it falls 40% from its peak, and never sell.**

## Strategy

| Parameter | Default |
|---|---|
| Universe | Nifty 500 constituents (from the NiftyIndices CSV) |
| Data | Daily prices from Yahoo Finance (`yfinance`), from 2015-01-01 to today |
| Signal | Close ≤ 60% of the peak close (a 40% drawdown) |
| Action | Invest ₹1,00,000 at that day's close, once per stock |
| Exit | None, holdings are valued at the latest close |
| Capital | Unlimited (every trigger gets bought) |

Results are measured as current value of holdings vs. money invested, with
XIRR calculated on the cash flows and a comparison against the Nifty 500 / Nifty 50 benchmark.

## Scripts

| File | Universe |
|---|---|
| `try1.py` | All Nifty 500 stocks |
| `try2_bank.py` | Financial Services (banks & finance) |
| `try3_auto.py` | Automobile and Auto Components |
| `try4_pharma.py` | Healthcare / Pharmaceuticals |

All four share the same logic. The sector versions only add a `SECTOR_FILTER`.

## Setup

    pip install yfinance pandas numpy requests openpyxl

## Usage

    python try1.py          # whole Nifty 500
    python try2_bank.py     # finance sector only

If the NSE list can't be downloaded, save `ind_nifty500list.csv` next to the script
and it will be used as a fallback.

## Configuration

Edit the settings block at the top of each script:

- `DROP_PCT`: drawdown that triggers a buy (default `0.40`)
- `INVEST_PER_STOCK`: amount per buy (default ₹1,00,000)
- `START_DATE`: backtest start date
- `PEAK_MODE`: `running_max` (highest close since start) or `rolling_52w`
- `SECTOR_FILTER`: list of industries to include, or `None` for all

## Output

- Excel report (`nifty500_*_crash_buy_trades.xlsx`) with trades, summary and year-wise breakdown
- CSV of all trades (`crash_buy_trades*.csv`)
- Console summary: total invested, current value, return, XIRR, benchmark comparison

## Disclaimer

For educational purposes only. This is not investment advice. Backtests use
current index constituents, so they are affected by survivorship bias, and past
performance does not guarantee future results.
