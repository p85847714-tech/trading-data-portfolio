# TradingView Pine Script & Financial Data Automation Portfolio

Sample work by Shawn L. ([@shawnlai1230](https://www.fiverr.com/shawnlai1230)). These are ready-to-customize sample deliverables for traders, investors, and finance teams: a Pine Script v6 strategy, a Python market workbook, and a Google Sheets portfolio tracker. Duplicate a folder, change the symbols, and adapt it to a client brief.

## Preview

### TradingView — EMA crossover with an RSI filter

![Candlestick chart with EMA 9, EMA 21, buy and sell markers, and an RSI panel](docs/pinescript_preview.png)

### Python — executive Excel market report

![Executive summary with return bars, trend badges, and KPI cards](docs/python_report_preview.png)

### Google Sheets — portfolio tracker

![Portfolio dashboard with allocation donut and holding values](docs/sheets_tracker_preview.png)

## Sample projects

| Project | What you get | Open |
| --- | --- | --- |
| EMA + RSI strategy | Pine Script v6 strategy: fast/slow EMA cross, RSI(14) trend filter, percent or ATR stops, optional trailing stop, on-chart status table, JSON webhook alerts | [1-tradingview-ema-rsi-strategy](./1-tradingview-ema-rsi-strategy/) |
| Stock Excel report | Python script that pulls OHLCV, computes return, moving averages, RSI, 52-week range, and volatility, then writes a dark-navy workbook with charts | [2-python-stock-report](./2-python-stock-report/) |
| Portfolio tracker | Dashboard, Transactions, and Watchlist workbook. After import, `GOOGLEFINANCE()` supplies live prices | [3-google-sheets-portfolio-tracker](./3-google-sheets-portfolio-tracker/) |

## Services

- [Python Stock & Crypto Excel Data Reports](https://www.fiverr.com/shawnlai1230/build-a-python-stock-or-crypto-excel-data-report)
- [TradingView Pine Script v6 Indicators & Strategies](https://www.fiverr.com/shawnlai1230/code-your-tradingview-pine-script-indicator-or-strategy)

## Note

All scripts and templates are provided for technical automation and backtesting education only, not financial advice.

The preview images are redrawn with `python docs/generate_previews.py` (`matplotlib`, `numpy`, `pillow`, and `openpyxl`).
