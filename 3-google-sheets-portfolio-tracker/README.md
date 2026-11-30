# Portfolio tracker

`build_portfolio_template.py` writes `portfolio_tracker_template.xlsx` with three tabs:

| Tab | Role |
| --- | --- |
| Dashboard | Market value, cost, unrealized P&L, weights, and allocation. Prices prefer `GOOGLEFINANCE`. |
| Transactions | The ledger. Average cost walks from the top of the sheet to the bottom. |
| Watchlist | Symbols you follow but do not hold. Same live-quote pattern, plus 52-week high and low. |

The sample book holds US equities, one Taiwan listing, and two crypto lots, including a partial sale of AAPL so the average-cost math is visible. A price cache and an FX cache keep the dashboard numeric in Excel. After the file is imported into Google Sheets, a successful `GOOGLEFINANCE` call replaces the cache.

## Rebuild the workbook

```bash
pip install openpyxl
python build_portfolio_template.py
python build_portfolio_template.py --output portfolio_tracker_template.xlsx
```

The default output sits next to the script. The copy in this folder is that file.

## Import into Google Sheets

1. Open [Google Sheets](https://sheets.google.com) and create a blank spreadsheet.
2. **File → Import → Upload**, and choose `portfolio_tracker_template.xlsx`.
3. Import location: **Replace current sheet**. Click **Import data**.
4. Give the quotes a moment. `GOOGLEFINANCE` can lag by up to 20 minutes, and the first paint sometimes still shows the cache.
5. Check a price cell, for example Dashboard `I11`. It should begin with `=IFERROR(GOOGLEFINANCE(`. If the cell is plain text, the formula was not imported and the live quote will not run.
6. Confirm **File → Settings → Calculation** is set to recalculate on change. Sheets also refreshes `GOOGLEFINANCE` on its own schedule.

No Apps Script is required.

## How a price is chosen

For each holding the Last cell tries, in order:

1. `GOOGLEFINANCE(symbol, "price")`
2. `GOOGLEFINANCE(symbol)` with no attribute, which is what currency pairs usually need
3. The fallback last in the price cache

FX to USD is `1` for USD. Anything else uses `1 / GOOGLEFINANCE("CURRENCY:USD" & currency)` (so TWD becomes `CURRENCY:USDTWD`), then the FX cache. The sample cache uses 32 TWD per USD.

Day change is `GOOGLEFINANCE(symbol, "changepct") / 100`. Google returns `1.2` for a 1.2% move, and dividing by 100 lets the cell use a percent format. Day P&L estimates today's move from market value and that percent. Both stay blank until a live quote loads. The cache does not invent a day change.

`high52` and `low52` on the Watchlist follow the same fallback rule.

## Symbol cheat sheet

| Market | Ticker on the sheet | Google Finance symbol |
| --- | --- | --- |
| US stock | AAPL | `NASDAQ:AAPL` |
| US ETF | SPY | `NYSEARCA:SPY` |
| Taiwan | 2330.TW | `TPE:2330` |
| Taiwan ETF | 0050.TW | `TPE:0050` |
| Bitcoin | BTC-USD | `CURRENCY:BTCUSD` |
| Ethereum | ETH-USD | `CURRENCY:ETHUSD` |

Google does not cover every listing. If a cell stays on the cache, the symbol is the first thing to check. Some attributes (`high52`, `changepct`) are empty for currency pairs; `IFERROR` leaves those cells blank or on the cache.

## Transactions and average cost

Header on row 1, first trade on row 2. Formulas are filled through row 200.

- Quantity is always positive. Side is `BUY` or `SELL`.
- Signed qty is positive for a buy and negative for a sell.
- Running qty is the position in that ticker after the row.
- A buy adds `quantity * price + fees` to cost.
- A sell reduces the remaining cost in the same proportion as the shares sold. Fees on a sell are not added back into the remaining basis.
- Do not sell more than you hold. The cost goes to zero and the quantity goes negative, which is a signal to fix the row.

**Keep the sheet in date order, oldest at the top.** The running cost reads the previous row for the same ticker. Appending a new trade at the bottom is the safe habit. If you paste history out of order, sort by Date ascending before you trust the basis.

Blue numbers are formulas. Type in the other columns. Data validation offers Side, asset class, and currency.

## Dashboard rows

Holdings occupy rows 11–16, with two spare formula rows under them. Totals are on row 19. To track another symbol:

1. Add the trade on Transactions.
2. Type the ticker in the next blank Dashboard cell in column A.
3. Add a fallback last price in the price cache (rows 29–40) and, if the currency is new, a USD rate in the FX cache (rows 44–48).

Allocation is a `SUMIF` of market value by the asset class column. Weights divide by the total market value.

The offline sample, using the cache, is a market value of $22,790, a cost of $18,995, and an unrealized P&L of $3,795 (19.98%). Live quotes will move those numbers.

## Note

All scripts and templates are provided for technical automation and backtesting education only, not financial advice. `GOOGLEFINANCE` quotes are delayed, incomplete for some symbols, and not a broker statement.
