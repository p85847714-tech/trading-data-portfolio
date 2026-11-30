# Executive stock workbook

`stock_report.py` downloads daily prices, computes a short market snapshot, and writes a dark-navy Excel file with a KPI strip, color-coded trend badges, and two charts.

Default symbols: `AAPL MSFT NVDA TSLA SPY 2330.TW`.

Metrics on each symbol:

| Column | Definition |
| --- | --- |
| Last | Latest adjusted close |
| 1Y Return | Last adjusted close divided by the close about one year earlier, minus one. With `--period 1y` the header says "1Y Return". Any other window is labeled "Return" and uses the downloaded range. |
| SMA20 / SMA50 | Simple moving averages of the adjusted close |
| Trend | **Bullish** when last is above SMA50 and SMA20 is above SMA50. **Bearish** when both are below. Otherwise **Neutral**. |
| RSI(14) | Wilder RSI, the same smoothing family as TradingView's `ta.rsi` |
| 52W High / Low | Highest high and lowest low of the last 252 sessions in the download |
| 20D Vol (ann.) | Sample standard deviation of the last 20 daily returns, multiplied by sqrt(252) |

Prices use Yahoo Finance adjusted closes (`auto_adjust=True`), so splits and dividends are reflected when Yahoo provides them. A failed symbol is skipped and named in the sheet subtitle. The rest of the book still builds.

The **Executive Summary** sheet holds the KPI strip, the table, a column chart of returns, and a line chart of performance rebased to 100. **Price History** holds the closes and the rebased series the line chart reads. Rebasing is what makes a TWD price and a USD price share one chart.

## Setup

```bash
pip install -r requirements.txt
```

Python 3.10 or newer.

## CLI

From this folder:

```bash
python stock_report.py
python stock_report.py --tickers AAPL MSFT NVDA TSLA SPY 2330.TW --period 1y --output executive_summary.xlsx
python stock_report.py --tickers SPY QQQ --period 6mo --output growth.xlsx --rsi-length 14
```

`--tickers` accepts any symbol Yahoo Finance serves. `--period` is passed through (`1y`, `6mo`, `2y`, and the other ranges Yahoo accepts). The file is written in the current directory unless `--output` points somewhere else.

The console prints one line per symbol: last price, return, and trend.

## Google Colab

```python
!pip install -r requirements.txt
!python stock_report.py --tickers AAPL MSFT NVDA TSLA SPY 2330.TW --output executive_summary.xlsx

from google.colab import files
files.download("executive_summary.xlsx")
```

Upload `stock_report.py` and `requirements.txt`, or clone the repo, then run the cell. Colab needs a network path to Yahoo Finance.

## Note

All scripts and templates are provided for technical automation and backtesting education only, not financial advice. The workbook is a snapshot from the moment the script runs. It does not refresh itself.
