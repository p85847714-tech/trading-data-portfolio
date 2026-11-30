#!/usr/bin/env python3
"""Build a Google Sheets–ready portfolio workbook.

The workbook stores trades, values them with GOOGLEFINANCE when Google Sheets
opens it, and falls back to an editable price cache everywhere else. Running
cost uses average cost and assumes rows stay in date order, oldest first.

Technical automation sample. Not financial advice.

    python build_portfolio_template.py
    python build_portfolio_template.py --output portfolio_tracker_template.xlsx
"""

from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

NAVY = "0B1220"
NAVY_CARD = "111C33"
NAVY_RAISED = "16263F"
GOLD = "D4A853"
TEXT = "F8FAFC"
MUTED = "94A3B8"
FORMULA = "BAE6FD"
GREEN = "4ADE80"
RED = "FCA5A5"
LINE = "243049"
INPUT_BG = "121C30"

HOLDING_FIRST = 11
HOLDING_LAST = 18
CACHE_FIRST = 29
CACHE_LAST = 40
FX_FIRST = 44
FX_LAST = 48
TX_LAST = 200

SAMPLE_TRANSACTIONS = [
    {
        "date": date(2026, 1, 15),
        "ticker": "AAPL",
        "name": "Apple Inc.",
        "asset_class": "US Equity",
        "currency": "USD",
        "gf": "NASDAQ:AAPL",
        "side": "BUY",
        "qty": 20,
        "price": 190.0,
        "fees": 0.0,
        "note": "Opening lot",
    },
    {
        "date": date(2026, 1, 15),
        "ticker": "MSFT",
        "name": "Microsoft Corp.",
        "asset_class": "US Equity",
        "currency": "USD",
        "gf": "NASDAQ:MSFT",
        "side": "BUY",
        "qty": 8,
        "price": 380.0,
        "fees": 0.0,
        "note": "Opening lot",
    },
    {
        "date": date(2026, 2, 3),
        "ticker": "NVDA",
        "name": "NVIDIA Corp.",
        "asset_class": "US Equity",
        "currency": "USD",
        "gf": "NASDAQ:NVDA",
        "side": "BUY",
        "qty": 15,
        "price": 120.0,
        "fees": 0.0,
        "note": "Opening lot",
    },
    {
        "date": date(2026, 2, 20),
        "ticker": "2330.TW",
        "name": "TSMC",
        "asset_class": "TW Equity",
        "currency": "TWD",
        "gf": "TPE:2330",
        "side": "BUY",
        "qty": 200,
        "price": 900.0,
        "fees": 0.0,
        "note": "Opening lot",
    },
    {
        "date": date(2026, 3, 12),
        "ticker": "BTC-USD",
        "name": "Bitcoin",
        "asset_class": "Crypto",
        "currency": "USD",
        "gf": "CURRENCY:BTCUSD",
        "side": "BUY",
        "qty": 0.05,
        "price": 65000.0,
        "fees": 0.0,
        "note": "Opening lot",
    },
    {
        "date": date(2026, 4, 8),
        "ticker": "ETH-USD",
        "name": "Ethereum",
        "asset_class": "Crypto",
        "currency": "USD",
        "gf": "CURRENCY:ETHUSD",
        "side": "BUY",
        "qty": 0.80,
        "price": 2800.0,
        "fees": 0.0,
        "note": "Opening lot",
    },
    {
        "date": date(2026, 6, 18),
        "ticker": "AAPL",
        "name": "Apple Inc.",
        "asset_class": "US Equity",
        "currency": "USD",
        "gf": "NASDAQ:AAPL",
        "side": "SELL",
        "qty": 4,
        "price": 220.0,
        "fees": 0.0,
        "note": "Partial sale",
    },
]

DASHBOARD_TICKERS = ["AAPL", "MSFT", "NVDA", "2330.TW", "BTC-USD", "ETH-USD"]

FALLBACK_PRICES = {
    "AAPL": 230.0,
    "MSFT": 450.0,
    "NVDA": 165.0,
    "2330.TW": 1100.0,
    "BTC-USD": 72000.0,
    "ETH-USD": 3200.0,
}

# USD value of 1 unit of the currency. TWD uses 1/32 so the sample is exact.
FALLBACK_FX = {
    "USD": 1.0,
    "TWD": 1 / 32,
}

WATCHLIST = [
    ("SPY", "SPDR S&P 500 ETF", "ETF", "NYSEARCA:SPY", 560.0, 580.0, 490.0, "US large-cap proxy"),
    ("QQQ", "Invesco QQQ", "ETF", "NASDAQ:QQQ", 490.0, 520.0, 410.0, "US growth proxy"),
    ("META", "Meta Platforms", "US Equity", "NASDAQ:META", 580.0, 640.0, 480.0, ""),
    ("AMD", "Advanced Micro Devices", "US Equity", "NASDAQ:AMD", 140.0, 180.0, 95.0, ""),
    ("AMZN", "Amazon.com", "US Equity", "NASDAQ:AMZN", 200.0, 230.0, 165.0, ""),
    ("0050.TW", "Yuanta Taiwan 50", "TW Equity", "TPE:0050", 180.0, 200.0, 150.0, "Priced in TWD"),
]


def snapshot() -> dict:
    """Value the sample book with the offline price and FX cache.

    Average cost matches the sheet: buys add qty * price + fees, sells reduce
    the remaining cost in proportion to the shares sold.
    """
    state: dict[str, dict] = {}
    for tx in SAMPLE_TRANSACTIONS:
        pos = state.setdefault(
            tx["ticker"],
            {
                "ticker": tx["ticker"],
                "name": tx["name"],
                "asset_class": tx["asset_class"],
                "currency": tx["currency"],
                "gf": tx["gf"],
                "qty": 0.0,
                "cost": 0.0,
            },
        )
        qty = float(tx["qty"])
        if tx["side"] == "BUY":
            pos["qty"] += qty
            pos["cost"] += qty * float(tx["price"]) + float(tx["fees"])
        elif tx["side"] == "SELL":
            if pos["qty"] <= qty:
                pos["qty"] = 0.0
                pos["cost"] = 0.0
            else:
                pos["cost"] *= (pos["qty"] - qty) / pos["qty"]
                pos["qty"] -= qty
        else:
            raise ValueError(tx["side"])

    holdings = []
    for ticker in DASHBOARD_TICKERS:
        pos = state[ticker]
        price = float(FALLBACK_PRICES[ticker])
        fx = float(FALLBACK_FX[pos["currency"]])
        market_value = pos["qty"] * price * fx
        cost_usd = pos["cost"] * fx
        pnl = market_value - cost_usd
        holdings.append(
            {
                **pos,
                "price": price,
                "fx": fx,
                "avg_cost": pos["cost"] / pos["qty"] if pos["qty"] else 0.0,
                "market_value": market_value,
                "cost_usd": cost_usd,
                "pnl": pnl,
                "pnl_pct": pnl / cost_usd if cost_usd else 0.0,
            }
        )
    market_value = sum(item["market_value"] for item in holdings)
    cost = sum(item["cost_usd"] for item in holdings)
    for item in holdings:
        item["weight"] = item["market_value"] / market_value if market_value else 0.0
    classes = []
    for name in ("US Equity", "TW Equity", "Crypto"):
        class_value = sum(item["market_value"] for item in holdings if item["asset_class"] == name)
        classes.append(
            {
                "name": name,
                "market_value": class_value,
                "weight": class_value / market_value if market_value else 0.0,
            }
        )
    pnl = market_value - cost
    return {
        "holdings": holdings,
        "market_value": market_value,
        "cost": cost,
        "pnl": pnl,
        "pnl_pct": pnl / cost if cost else 0.0,
        "positions": sum(1 for item in holdings if item["qty"] > 0),
        "allocation": classes,
    }


def _validate_snapshot(book: dict) -> None:
    aapl = next(item for item in book["holdings"] if item["ticker"] == "AAPL")
    if abs(aapl["qty"] - 16) > 1e-9 or abs(aapl["cost"] - 3040) > 1e-6:
        raise SystemExit("Sample average-cost ledger drifted from the documented AAPL lot.")
    if abs(book["market_value"] - 22790) > 0.01:
        raise SystemExit(f"Sample market value is {book['market_value']}, expected 22790.")
    if abs(book["cost"] - 18995) > 0.01:
        raise SystemExit(f"Sample cost basis is {book['cost']}, expected 18995.")
    if abs(sum(item["weight"] for item in book["holdings"]) - 1) > 1e-9:
        raise SystemExit("Holding weights do not sum to 100%.")
    if abs(sum(item["market_value"] for item in book["allocation"]) - book["market_value"]) > 0.01:
        raise SystemExit("Allocation does not match market value.")


def _font(size: int = 11, color: str = TEXT, bold: bool = False) -> Font:
    return Font(name="Calibri", size=size, color=color, bold=bold)


def _fill(cell, hex_color: str) -> None:
    cell.fill = PatternFill("solid", fgColor=hex_color)


def _thin() -> Side:
    return Side(style="thin", color=LINE)


def _paint(ws: Worksheet, rows: int, cols: int) -> None:
    ws.sheet_view.showGridLines = False
    ws.sheet_format.defaultRowHeight = 18
    for row in range(1, rows + 1):
        for col in range(1, cols + 1):
            cell = ws.cell(row, col)
            _fill(cell, NAVY)
            cell.font = _font()


def _widths(ws: Worksheet, widths: dict[int, float]) -> None:
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width


def _header_bar(ws: Worksheet, cols: int, title: str, subtitle: str, note: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=cols)
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=cols)
    ws["A1"] = title
    ws["A1"].font = _font(22, TEXT, bold=True)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 34
    ws["A2"] = subtitle
    ws["A2"].font = _font(11, MUTED)
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20
    ws["A3"] = note
    ws["A3"].font = _font(9, MUTED)
    ws["A3"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[3].height = 32
    for col in range(1, cols + 1):
        _fill(ws.cell(4, col), GOLD)
    ws.row_dimensions[4].height = 4


def _write_headers(ws: Worksheet, row: int, headers: list[str], fill: str = NAVY_RAISED) -> None:
    for col, name in enumerate(headers, start=1):
        cell = ws.cell(row, col, name)
        cell.font = _font(10, GOLD, bold=True)
        _fill(cell, fill)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=Side(style="thin", color=GOLD))
    ws.row_dimensions[row].height = 30


def _input(cell, value, fmt: str | None = None) -> None:
    cell.value = value
    _fill(cell, INPUT_BG)
    cell.font = _font(11, TEXT)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = Border(bottom=_thin())
    if fmt:
        cell.number_format = fmt


def _formula(cell, formula: str, fmt: str | None = None) -> None:
    cell.value = formula
    _fill(cell, NAVY)
    cell.font = _font(11, FORMULA)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = Border(bottom=_thin())
    if fmt:
        cell.number_format = fmt


def _tx_formulas(row: int) -> tuple[str, str, str]:
    prev_cost = (
        f'IFERROR(LOOKUP(2,1/(($B$1:B{row - 1}=B{row})*(ISNUMBER($M$1:M{row - 1}))),$M$1:M{row - 1}),0)'
    )
    prev_qty = (
        f'IFERROR(LOOKUP(2,1/(($B$1:B{row - 1}=B{row})*(ISNUMBER($L$1:L{row - 1}))),$L$1:L{row - 1}),0)'
    )
    signed = f'=IF(B{row}="","",IF(UPPER(TRIM(G{row}))="SELL",-N(H{row}),N(H{row})))'
    running_qty = f'=IF(B{row}="","",SUMIF($B$2:B{row},B{row},$K$2:K{row}))'
    buy = f"{prev_cost}+H{row}*I{row}+N(J{row})"
    sell = f"IF({prev_qty}<=N(H{row}),0,{prev_cost}*({prev_qty}-N(H{row}))/{prev_qty})"
    running_cost = f'=IF(B{row}="","",IF(UPPER(TRIM(G{row}))="BUY",{buy},{sell}))'
    return signed, running_qty, running_cost


def _lookups(row: int) -> dict[str, str]:
    """Dashboard formulas for one holdings row. Columns match _write_dashboard."""
    blank = f'A{row}=""'
    name = f'=IF({blank},"",IFERROR(INDEX(Transactions!$C$2:$C${TX_LAST},MATCH(A{row},Transactions!$B$2:$B${TX_LAST},0)),""))'
    asset = f'=IF({blank},"",IFERROR(INDEX(Transactions!$D$2:$D${TX_LAST},MATCH(A{row},Transactions!$B$2:$B${TX_LAST},0)),""))'
    currency = f'=IF({blank},"",IFERROR(INDEX(Transactions!$E$2:$E${TX_LAST},MATCH(A{row},Transactions!$B$2:$B${TX_LAST},0)),""))'
    gf = f'=IF({blank},"",IFERROR(INDEX(Transactions!$F$2:$F${TX_LAST},MATCH(A{row},Transactions!$B$2:$B${TX_LAST},0)),""))'
    qty = f'=IF({blank},"",SUMIF(Transactions!$B$2:$B${TX_LAST},A{row},Transactions!$K$2:$K${TX_LAST}))'
    cost = (
        f'=IF({blank},"",IFERROR(LOOKUP(2,1/((Transactions!$B$2:$B${TX_LAST}=A{row})*'
        f'(ISNUMBER(Transactions!$M$2:$M${TX_LAST}))),Transactions!$M$2:$M${TX_LAST}),0))'
    )
    avg = f'=IF(OR({blank},F{row}="",F{row}=0),"",H{row}/F{row})'
    last = (
        f'=IF({blank},"",IFERROR(GOOGLEFINANCE(E{row},"price"),'
        f'IFERROR(GOOGLEFINANCE(E{row}),IFERROR(VLOOKUP(A{row},$A${CACHE_FIRST}:$B${CACHE_LAST},2,FALSE),""))))'
    )
    fx = (
        f'=IF({blank},"",IF(D{row}="USD",1,IF(D{row}="","",'
        f'IFERROR(1/GOOGLEFINANCE("CURRENCY:USD"&D{row}),IFERROR(VLOOKUP(D{row},$A${FX_FIRST}:$B${FX_LAST},2,FALSE),"")))))'
    )
    market = f'=IF(OR({blank},NOT(ISNUMBER(F{row})),NOT(ISNUMBER(I{row})),NOT(ISNUMBER(J{row}))),"",F{row}*I{row}*J{row})'
    cost_usd = f'=IF(OR({blank},NOT(ISNUMBER(H{row})),NOT(ISNUMBER(J{row}))),"",H{row}*J{row})'
    pnl = f'=IF(OR(K{row}="",L{row}=""),"",K{row}-L{row})'
    pnl_pct = f'=IF(OR(M{row}="",L{row}="",L{row}=0),"",M{row}/L{row})'
    weight = f'=IF(OR({blank},K{row}="",$K$19=0),"",K{row}/$K$19)'
    day = f'=IF({blank},"",IFERROR(GOOGLEFINANCE(E{row},"changepct")/100,""))'
    day_pnl = f'=IF(OR({blank},NOT(ISNUMBER(P{row})),NOT(ISNUMBER(K{row})),P{row}<=-1),"",K{row}*P{row}/(1+P{row}))'
    return {
        "B": name,
        "C": asset,
        "D": currency,
        "E": gf,
        "F": qty,
        "G": avg,
        "H": cost,
        "I": last,
        "J": fx,
        "K": market,
        "L": cost_usd,
        "M": pnl,
        "N": pnl_pct,
        "O": weight,
        "P": day,
        "Q": day_pnl,
    }


def _write_dashboard(wb: Workbook) -> None:
    # The original sheet stays at index 0. Later sheets must not steal it:
    # create_sheet() makes the new sheet active.
    ws = wb.worksheets[0]
    ws.title = "Dashboard"
    ws.sheet_properties.tabColor = GOLD
    cols = 17
    _paint(ws, 52, cols)
    _header_bar(
        ws,
        cols,
        "Portfolio Dashboard",
        "Sample book  ·  US equities, Taiwan equity, and crypto",
        "Import this file into Google Sheets to turn the price column into live GOOGLEFINANCE quotes. Until a quote loads, the price cache at the bottom is used. Quotes can be delayed and are not advice. Add a ticker in column A (spare rows are ready) and a matching cache row.",
    )
    labels = [
        (1, "MARKET VALUE (USD)", f"=SUM(K{HOLDING_FIRST}:K{HOLDING_LAST})", '"$"#,##0.00'),
        (3, "COST BASIS (USD)", f"=SUM(L{HOLDING_FIRST}:L{HOLDING_LAST})", '"$"#,##0.00'),
        (5, "UNREALIZED P&L", f"=SUM(M{HOLDING_FIRST}:M{HOLDING_LAST})", '"$"#,##0.00;("$"#,##0.00);"—"'),
        (7, "P&L %", '=IF(C7=0,"",E7/C7)', "0.00%"),
        (9, "OPEN POSITIONS", f'=COUNTIF(F{HOLDING_FIRST}:F{HOLDING_LAST},">0")', "0"),
    ]
    for col, label, formula, fmt in labels:
        ws.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col + 1)
        ws.merge_cells(start_row=7, start_column=col, end_row=7, end_column=col + 1)
        label_cell = ws.cell(6, col, label)
        label_cell.font = _font(9, MUTED, bold=True)
        label_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        value_cell = ws.cell(7, col, formula)
        value_cell.font = _font(20, TEXT, bold=True)
        value_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        value_cell.number_format = fmt
        for row in (6, 7):
            for span in (col, col + 1):
                _fill(ws.cell(row, span), NAVY_CARD)
                ws.cell(row, span).border = Border(
                    left=_thin() if span == col else Side(style=None),
                    right=_thin() if span == col + 1 else Side(style=None),
                    top=_thin() if row == 6 else Side(style=None),
                    bottom=_thin() if row == 7 else Side(style=None),
                )
    ws.row_dimensions[6].height = 18
    ws.row_dimensions[7].height = 34
    pnl_font_up = Font(name="Calibri", size=20, color=GREEN, bold=True)
    pnl_font_dn = Font(name="Calibri", size=20, color=RED, bold=True)
    ws.conditional_formatting.add("E7", CellIsRule(operator="greaterThan", formula=["0"], font=pnl_font_up))
    ws.conditional_formatting.add("E7", CellIsRule(operator="lessThan", formula=["0"], font=pnl_font_dn))
    ws.conditional_formatting.add("G7", CellIsRule(operator="greaterThan", formula=["0"], font=pnl_font_up))
    ws.conditional_formatting.add("G7", CellIsRule(operator="lessThan", formula=["0"], font=pnl_font_dn))

    ws.merge_cells("A9:Q9")
    ws["A9"] = "Holdings"
    ws["A9"].font = _font(14, GOLD, bold=True)
    ws["A9"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    headers = [
        "Ticker",
        "Name",
        "Asset class",
        "Currency",
        "GF symbol",
        "Qty",
        "Avg cost",
        "Cost (native)",
        "Last",
        "FX to USD",
        "Market value USD",
        "Cost USD",
        "Unrealized P&L",
        "P&L %",
        "Weight",
        "Day change",
        "Day P&L USD",
    ]
    _write_headers(ws, 10, headers)
    formats = {
        "F": '#,##0.####',
        "G": '#,##0.00',
        "H": '#,##0.00',
        "I": '#,##0.00',
        "J": "0.000000",
        "K": '"$"#,##0.00',
        "L": '"$"#,##0.00',
        "M": '"$"#,##0.00;("$"#,##0.00)',
        "N": "0.00%",
        "O": "0.0%",
        "P": "0.00%",
        "Q": '"$"#,##0.00;("$"#,##0.00)',
    }
    for row, ticker in enumerate(DASHBOARD_TICKERS, start=HOLDING_FIRST):
        _input(ws.cell(row, 1), ticker)
        ws.cell(row, 1).font = _font(11, TEXT, bold=True)
        ws.cell(row, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for letter, formula in _lookups(row).items():
            col = ord(letter) - ord("A") + 1
            _formula(ws.cell(row, col), formula, formats.get(letter))
        ws.row_dimensions[row].height = 22
    for row in range(HOLDING_FIRST + len(DASHBOARD_TICKERS), HOLDING_LAST + 1):
        _input(ws.cell(row, 1), None)
        ws.cell(row, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for letter, formula in _lookups(row).items():
            col = ord(letter) - ord("A") + 1
            _formula(ws.cell(row, col), formula, formats.get(letter))
        ws.row_dimensions[row].height = 22

    total = HOLDING_LAST + 1
    ws.cell(total, 1, "Total").font = _font(11, GOLD, bold=True)
    _fill(ws.cell(total, 1), NAVY_RAISED)
    for col, formula, fmt in (
        (11, f"=SUM(K{HOLDING_FIRST}:K{HOLDING_LAST})", '"$"#,##0.00'),
        (12, f"=SUM(L{HOLDING_FIRST}:L{HOLDING_LAST})", '"$"#,##0.00'),
        (13, f"=SUM(M{HOLDING_FIRST}:M{HOLDING_LAST})", '"$"#,##0.00;("$"#,##0.00)'),
        (15, f'=IF(K{total}=0,"",SUM(O{HOLDING_FIRST}:O{HOLDING_LAST}))', "0.0%"),
        (17, f"=SUM(Q{HOLDING_FIRST}:Q{HOLDING_LAST})", '"$"#,##0.00;("$"#,##0.00)'),
    ):
        cell = ws.cell(total, col, formula)
        cell.font = _font(11, GOLD, bold=True)
        cell.number_format = fmt
        cell.alignment = Alignment(horizontal="center", vertical="center")
        _fill(cell, NAVY_RAISED)
    for col in range(1, 18):
        _fill(ws.cell(total, col), NAVY_RAISED)
        ws.cell(total, col).border = Border(top=Side(style="thin", color=GOLD))
    ws.row_dimensions[total].height = 24

    money_up = Font(name="Calibri", size=11, color=GREEN, bold=True)
    money_dn = Font(name="Calibri", size=11, color=RED, bold=True)
    for col in ("M", "N", "Q"):
        span = f"{col}{HOLDING_FIRST}:{col}{HOLDING_LAST}"
        ws.conditional_formatting.add(span, CellIsRule(operator="greaterThan", formula=["0"], font=money_up))
        ws.conditional_formatting.add(span, CellIsRule(operator="lessThan", formula=["0"], font=money_dn))

    ws.merge_cells("A21:C21")
    ws["A21"] = "Allocation"
    ws["A21"].font = _font(14, GOLD, bold=True)
    _write_headers(ws, 22, ["Asset class", "Market value USD", "Weight"])
    for offset, name in enumerate(("US Equity", "TW Equity", "Crypto")):
        row = 23 + offset
        _input(ws.cell(row, 1), name)
        ws.cell(row, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        _formula(ws.cell(row, 2), f'=SUMIF($C${HOLDING_FIRST}:$C${HOLDING_LAST},A{row},$K${HOLDING_FIRST}:$K${HOLDING_LAST})', '"$"#,##0.00')
        _formula(ws.cell(row, 3), f'=IF($K${total}=0,"",B{row}/$K${total})', "0.0%")
        ws.row_dimensions[row].height = 22

    ws.merge_cells("A27:B27")
    ws["A27"] = "Price cache  ·  used only when GOOGLEFINANCE has no quote"
    ws["A27"].font = _font(12, GOLD, bold=True)
    _write_headers(ws, 28, ["Ticker", "Fallback last"])
    cache_items = list(FALLBACK_PRICES.items())
    for offset in range(CACHE_LAST - CACHE_FIRST + 1):
        row = CACHE_FIRST + offset
        if offset < len(cache_items):
            ticker, price = cache_items[offset]
            _input(ws.cell(row, 1), ticker)
            _input(ws.cell(row, 2), price, "#,##0.00")
        else:
            _input(ws.cell(row, 1), None)
            _input(ws.cell(row, 2), None, "#,##0.00")
        ws.cell(row, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row].height = 20

    ws.merge_cells("A42:B42")
    ws["A42"] = "FX cache  ·  USD value of 1 unit of currency, fallback only"
    ws["A42"].font = _font(12, GOLD, bold=True)
    _write_headers(ws, 43, ["Currency", "USD per unit"])
    fx_items = list(FALLBACK_FX.items())
    for offset in range(FX_LAST - FX_FIRST + 1):
        row = FX_FIRST + offset
        if offset < len(fx_items):
            currency, rate = fx_items[offset]
            _input(ws.cell(row, 1), currency)
            _input(ws.cell(row, 2), rate, "0.000000")
        else:
            _input(ws.cell(row, 1), None)
            _input(ws.cell(row, 2), None, "0.000000")
        ws.row_dimensions[row].height = 20

    ws.merge_cells("A50:Q50")
    ws["A50"] = (
        "All scripts and templates are provided for technical automation and backtesting education only, not financial advice. "
        "GOOGLEFINANCE quotes are delayed and do not cover every symbol. Crypto uses a CURRENCY: pair such as CURRENCY:BTCUSD. "
        "Taiwan listings use the TPE: prefix. Day change divides changepct by 100 because Google returns 1.2 for a 1.2% move."
    )
    ws["A50"].font = _font(9, MUTED)
    ws["A50"].alignment = Alignment(wrap_text=True, vertical="center", indent=1)
    ws.row_dimensions[50].height = 36

    ws.freeze_panes = "A11"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID
    ws.page_setup.horizontalCentered = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = "A1:Q50"
    ws.page_setup.scale = 70
    ws.oddFooter.left.text = "Sample portfolio · not financial advice"
    ws.oddFooter.right.text = "Shawn L."
    ws.sheet_view.zoomScale = 100
    _widths(
        ws,
        {
            1: 16,
            2: 22,
            3: 14,
            4: 12,
            5: 22,
            6: 12,
            7: 14,
            8: 16,
            9: 14,
            10: 12,
            11: 18,
            12: 16,
            13: 18,
            14: 12,
            15: 12,
            16: 13,
            17: 16,
        },
    )
    # Silence the unused parameter if the ledger start ever moves; the formulas
    # are built against TX_LAST and the actual first data row recorded below.
    ws.oddHeader.left.text = "Portfolio Dashboard"


def _write_watchlist(wb: Workbook) -> None:
    ws = wb.create_sheet("Watchlist")
    ws.sheet_properties.tabColor = "34D399"
    cols = 13
    _paint(ws, 36, cols)
    _header_bar(
        ws,
        cols,
        "Watchlist",
        "Symbols to follow  ·  not part of the position ledger",
        "Last, day change, and 52-week fields prefer GOOGLEFINANCE. The cache columns fill in when a quote is missing, which is what you will see in Excel before the file is imported. changepct is divided by 100 so the day-change column can use a percent format.",
    )
    headers = [
        "Ticker",
        "Name",
        "Asset class",
        "GF symbol",
        "Cache last",
        "Cache 52W high",
        "Cache 52W low",
        "Last",
        "Day change",
        "52W high",
        "52W low",
        "Below 52W high",
        "Note",
    ]
    _write_headers(ws, 5, headers)
    first = 6
    last = 30
    for row in range(first, last + 1):
        offset = row - first
        if offset < len(WATCHLIST):
            ticker, name, asset, gf, last_px, high, low, note = WATCHLIST[offset]
            _input(ws.cell(row, 1), ticker)
            _input(ws.cell(row, 2), name)
            _input(ws.cell(row, 3), asset)
            _input(ws.cell(row, 4), gf)
            _input(ws.cell(row, 5), last_px, "#,##0.00")
            _input(ws.cell(row, 6), high, "#,##0.00")
            _input(ws.cell(row, 7), low, "#,##0.00")
            _input(ws.cell(row, 13), note)
        else:
            for col in (1, 2, 3, 4, 5, 6, 7, 13):
                fmt = "#,##0.00" if col in (5, 6, 7) else None
                _input(ws.cell(row, col), None, fmt)
        ws.cell(row, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.cell(row, 1).font = _font(11, TEXT, bold=True)
        ws.cell(row, 2).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.cell(row, 13).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        _formula(
            ws.cell(row, 8),
            f'=IF(A{row}="","",IFERROR(GOOGLEFINANCE(D{row},"price"),IFERROR(GOOGLEFINANCE(D{row}),IF(E{row}="","",E{row}))))',
            "#,##0.00",
        )
        _formula(
            ws.cell(row, 9),
            f'=IF(A{row}="","",IFERROR(GOOGLEFINANCE(D{row},"changepct")/100,""))',
            "0.00%",
        )
        _formula(
            ws.cell(row, 10),
            f'=IF(A{row}="","",IFERROR(GOOGLEFINANCE(D{row},"high52"),IF(F{row}="","",F{row})))',
            "#,##0.00",
        )
        _formula(
            ws.cell(row, 11),
            f'=IF(A{row}="","",IFERROR(GOOGLEFINANCE(D{row},"low52"),IF(G{row}="","",G{row})))',
            "#,##0.00",
        )
        _formula(
            ws.cell(row, 12),
            f'=IF(OR(H{row}="",J{row}="",NOT(ISNUMBER(H{row})),NOT(ISNUMBER(J{row})),J{row}=0),"",(H{row}-J{row})/J{row})',
            "0.0%",
        )
        for col in (5, 6, 7):
            _fill(ws.cell(row, col), "1A2438")
        ws.row_dimensions[row].height = 20
    ws.conditional_formatting.add(
        f"I{first}:I{last}",
        CellIsRule(operator="greaterThan", formula=["0"], font=Font(name="Calibri", size=11, color=GREEN, bold=True)),
    )
    ws.conditional_formatting.add(
        f"I{first}:I{last}",
        CellIsRule(operator="lessThan", formula=["0"], font=Font(name="Calibri", size=11, color=RED, bold=True)),
    )
    ws.freeze_panes = "A6"
    ws.auto_filter.ref = f"A5:M{last}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.left.text = "Watchlist · not financial advice"
    ws.oddFooter.right.text = "Shawn L."
    ws.sheet_view.zoomScale = 110
    _widths(ws, {1: 14, 2: 28, 3: 14, 4: 20, 5: 14, 6: 16, 7: 16, 8: 14, 9: 14, 10: 14, 11: 14, 12: 16, 13: 22})


def create(path: Path) -> Path:
    """Write Dashboard, Transactions, and Watchlist.

    Transactions is a pure table (header on row 1) so SUMIF and LOOKUP ranges
    stay obvious. Instructions live on the Dashboard and in the README.
    """
    book = snapshot()
    _validate_snapshot(book)
    wb = Workbook()
    wb.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True)
    wb.properties.title = "Portfolio Tracker"
    wb.properties.creator = "Shawn L."
    wb.properties.subject = "Google Sheets portfolio tracker template"
    wb.properties.description = (
        "Sample portfolio workbook for technical automation education. Not financial advice."
    )

    _write_transactions_table(wb)
    _write_dashboard(wb)
    _write_watchlist(wb)
    order = ["Dashboard", "Transactions", "Watchlist"]
    for index, name in enumerate(order):
        current = wb.sheetnames.index(name)
        if current != index:
            wb.move_sheet(name, offset=index - current)
    wb.active = 0
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    _audit(path)
    return path


def _write_transactions_table(wb: Workbook) -> None:
    """Ledger with the header on row 1 and data from row 2, matching the formulas."""
    ws = wb.create_sheet("Transactions")
    ws.sheet_properties.tabColor = "38BDF8"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 110
    headers = [
        "Date",
        "Ticker",
        "Name",
        "Asset class",
        "Currency",
        "GF symbol",
        "Side",
        "Quantity",
        "Price",
        "Fees",
        "Signed qty",
        "Running qty",
        "Running cost",
        "Notes",
    ]
    _paint(ws, 1, 14)
    _write_headers(ws, 1, headers)
    ws["B1"].comment = Comment(
        "Keep trades in date order, oldest at the top. Signed qty, running qty, and running cost are formulas. "
        "A BUY adds quantity times price plus fees to cost. A SELL reduces the remaining cost in proportion to the shares sold.",
        "Shawn L.",
        width=280,
        height=70,
    )
    for offset in range(TX_LAST - 1):
        row = 2 + offset
        signed, running_qty, running_cost = _tx_formulas(row)
        _formula(ws.cell(row, 11), signed, '#,##0.####;-#,##0.####')
        _formula(ws.cell(row, 12), running_qty, '#,##0.####;-#,##0.####')
        _formula(ws.cell(row, 13), running_cost, '#,##0.00')
        if offset < len(SAMPLE_TRANSACTIONS):
            tx = SAMPLE_TRANSACTIONS[offset]
            _input(ws.cell(row, 1), tx["date"], "YYYY-MM-DD")
            _input(ws.cell(row, 2), tx["ticker"])
            ws.cell(row, 2).alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ws.cell(row, 2).font = _font(11, TEXT, bold=True)
            _input(ws.cell(row, 3), tx["name"])
            ws.cell(row, 3).alignment = Alignment(horizontal="left", vertical="center", indent=1)
            _input(ws.cell(row, 4), tx["asset_class"])
            _input(ws.cell(row, 5), tx["currency"])
            _input(ws.cell(row, 6), tx["gf"])
            _input(ws.cell(row, 7), tx["side"])
            _input(ws.cell(row, 8), tx["qty"], "#,##0.####")
            _input(ws.cell(row, 9), tx["price"], "#,##0.00")
            _input(ws.cell(row, 10), tx["fees"], "#,##0.00")
            _input(ws.cell(row, 14), tx["note"])
            ws.cell(row, 14).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        else:
            for col in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 14):
                fmt = {1: "YYYY-MM-DD", 8: "#,##0.####", 9: "#,##0.00", 10: "#,##0.00"}.get(col)
                _input(ws.cell(row, col), None, fmt)
        ws.row_dimensions[row].height = 20

    last = TX_LAST
    side = DataValidation(type="list", formula1='"BUY,SELL"', allow_blank=True)
    side.error = "Enter BUY or SELL"
    side.errorTitle = "Side"
    side.prompt = "BUY adds shares. SELL reduces them. Quantity is always positive."
    side.promptTitle = "Side"
    side.add(f"G2:G{last}")
    asset = DataValidation(type="list", formula1='"US Equity,TW Equity,Crypto,ETF,Cash,Other"', allow_blank=True)
    asset.add(f"D2:D{last}")
    currency = DataValidation(type="list", formula1='"USD,TWD,EUR,JPY,HKD"', allow_blank=True)
    currency.add(f"E2:E{last}")
    ws.add_data_validation(side)
    ws.add_data_validation(asset)
    ws.add_data_validation(currency)
    ws.conditional_formatting.add(
        f"G2:G{last}",
        FormulaRule(formula=['G2="BUY"'], font=Font(name="Calibri", size=11, color=GREEN, bold=True)),
    )
    ws.conditional_formatting.add(
        f"G2:G{last}",
        FormulaRule(formula=['G2="SELL"'], font=Font(name="Calibri", size=11, color=RED, bold=True)),
    )
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:N{last}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"
    ws.oddFooter.left.text = "Average-cost ledger · not financial advice"
    ws.oddFooter.right.text = "Shawn L."
    ws.oddHeader.center.text = "Keep rows in date order, oldest first"
    _widths(
        ws,
        {1: 14, 2: 14, 3: 24, 4: 14, 5: 12, 6: 22, 7: 10, 8: 12, 9: 14, 10: 10, 11: 14, 12: 14, 13: 16, 14: 18},
    )


def _audit(path: Path) -> None:
    from openpyxl import load_workbook

    wb = load_workbook(path)
    if wb.sheetnames != ["Dashboard", "Transactions", "Watchlist"]:
        raise SystemExit(f"Unexpected sheets: {wb.sheetnames}")
    dash = wb["Dashboard"]
    tx = wb["Transactions"]
    watch = wb["Watchlist"]
    if "GOOGLEFINANCE" not in str(dash["I11"].value):
        raise SystemExit("Dashboard last-price formula is missing GOOGLEFINANCE.")
    if "LOOKUP" not in str(dash["H11"].value):
        raise SystemExit("Dashboard cost formula is missing LOOKUP.")
    if "SUMIF" not in str(dash["F11"].value):
        raise SystemExit("Dashboard quantity formula is missing SUMIF.")
    if tx["B2"].value != "AAPL" or tx["G8"].value != "SELL" or tx["B8"].value != "AAPL":
        raise SystemExit("Sample transactions were not written in the expected rows.")
    if not str(tx["M8"].value).startswith("=") or "SELL" not in str(tx["K2"].value):
        raise SystemExit("Running-cost formulas are missing.")
    if "GOOGLEFINANCE" not in str(watch["H6"].value) or "high52" not in str(watch["J6"].value):
        raise SystemExit("Watchlist quote formulas are incomplete.")
    if dash["A11"].value != "AAPL" or dash["B29"].value != 230:
        raise SystemExit("Dashboard ticker list or price cache does not match the sample.")


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Create the portfolio tracker workbook.")
    parser.add_argument(
        "--output",
        default=str(Path(__file__).resolve().parent / "portfolio_tracker_template.xlsx"),
        help="Where to write the xlsx (default: next to this script).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    path = create(Path(args.output))
    book = snapshot()
    print(f"Wrote {path}")
    print(
        f"  Offline sample  market value ${book['market_value']:,.2f}  "
        f"cost ${book['cost']:,.2f}  pnl ${book['pnl']:,.2f} ({book['pnl_pct']:.2%})"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
