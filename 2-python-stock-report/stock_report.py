#!/usr/bin/env python3
"""Build a dark-navy executive Excel report from Yahoo Finance prices.

The workbook is a finished snapshot: metrics are calculated here and written
as values, with charts bound to those cells. It is a technical automation
example, not financial advice and not a live quote terminal.

Example:
    python stock_report.py
    python stock_report.py --tickers AAPL MSFT --period 1y --output report.xlsx
"""

from __future__ import annotations

import argparse
import math
import sys
from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.marker import Marker
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

NAVY = "0B1220"
NAVY_RAISED = "13233C"
NAVY_CARD = "111C33"
GOLD = "D4A853"
TEXT = "F8FAFC"
MUTED = "94A3B8"
GREEN = "4ADE80"
GREEN_BG = "14532D"
RED = "FCA5A5"
RED_BG = "7F1D1D"
AMBER = "FDE68A"
AMBER_BG = "78350F"
LINE = "243049"
LIGHT_PANEL = "F8FAFC"
INK = "0F172A"
GRID = "E2E8F0"

LINE_COLORS = ["38BDF8", "A78BFA", "34D399", "FB7185", "FBBF24", "22D3EE"]

DEFAULT_TICKERS = ["AAPL", "MSFT", "NVDA", "TSLA", "SPY", "2330.TW"]


@dataclass
class SymbolSnapshot:
    ticker: str
    last: float
    asof: pd.Timestamp
    first: pd.Timestamp
    return_pct: float
    sma20: float | None
    sma50: float | None
    trend: str
    rsi: float | None
    high_52: float
    low_52: float
    vol20: float | None
    rows: int


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Create an executive Excel market report from Yahoo Finance daily prices."
    )
    parser.add_argument(
        "--tickers",
        nargs="+",
        default=DEFAULT_TICKERS,
        help="Symbols Yahoo Finance understands (default: %(default)s).",
    )
    parser.add_argument(
        "--period",
        default="1y",
        help="History window passed to Yahoo Finance, such as 6mo, 1y, or 2y (default: %(default)s).",
    )
    parser.add_argument(
        "--output",
        default="executive_summary.xlsx",
        help="Workbook path to write (default: %(default)s in the current directory).",
    )
    parser.add_argument("--rsi-length", type=int, default=14, help="RSI lookback (default: %(default)s).")
    return parser.parse_args(argv)


def flatten_ohlcv(df: pd.DataFrame) -> pd.DataFrame:
    """Return a single-level Open/High/Low/Close/Volume frame."""
    frame = df.copy()
    if isinstance(frame.columns, pd.MultiIndex):
        chosen = None
        for level in range(frame.columns.nlevels):
            values = [str(v).strip().lower() for v in frame.columns.get_level_values(level)]
            if "close" in values or "adj close" in values:
                chosen = level
                break
        if chosen is None:
            frame.columns = [" ".join(str(part) for part in tup if str(part) != "").strip() for tup in frame.columns]
        else:
            frame.columns = frame.columns.get_level_values(chosen)
    frame.columns = [str(col).strip().lower().replace(" ", "_") for col in frame.columns]
    if "close" not in frame.columns and "adj_close" in frame.columns:
        frame["close"] = frame["adj_close"]
    needed = ["open", "high", "low", "close"]
    missing = [col for col in needed if col not in frame.columns]
    if missing:
        raise ValueError(f"price history is missing {missing}")
    if "volume" not in frame.columns:
        frame["volume"] = np.nan
    out = frame[needed + ["volume"]].apply(pd.to_numeric, errors="coerce")
    out = out.dropna(subset=["close"])
    out.index = pd.to_datetime(out.index)
    if getattr(out.index, "tz", None) is not None:
        out.index = out.index.tz_convert("UTC").tz_localize(None)
    out = out[~out.index.duplicated(keep="last")].sort_index()
    if out.empty:
        raise ValueError("price history is empty")
    return out


def wilder_rsi(close: pd.Series, length: int) -> pd.Series:
    """Wilder RSI, the same smoothing family TradingView's ta.rsi uses."""
    delta = close.diff()
    gain = delta.clip(lower=0.0)
    loss = (-delta).clip(lower=0.0)
    avg_gain = gain.ewm(alpha=1 / length, min_periods=length, adjust=False).mean()
    avg_loss = loss.ewm(alpha=1 / length, min_periods=length, adjust=False).mean()
    rs = avg_gain / avg_loss.replace(0.0, np.nan)
    rsi = 100 - (100 / (1 + rs))
    both_flat = (avg_gain == 0) & (avg_loss == 0)
    only_gains = (avg_loss == 0) & (avg_gain > 0)
    rsi = rsi.mask(only_gains, 100.0).mask(both_flat, 50.0)
    return rsi


def _finite(value: float) -> float | None:
    if value is None or not math.isfinite(value):
        return None
    return float(value)


def summarize(ticker: str, ohlcv: pd.DataFrame, rsi_length: int) -> SymbolSnapshot:
    close = ohlcv["close"].astype(float)
    high = ohlcv["high"].astype(float)
    low = ohlcv["low"].astype(float)
    last = float(close.iloc[-1])
    end = close.index[-1]
    start_cut = end - pd.Timedelta(days=365)
    window = close.loc[close.index >= start_cut]
    if len(window) < 2:
        window = close
    return_pct = float(window.iloc[-1] / window.iloc[0] - 1.0)

    sma20 = _finite(float(close.rolling(20).mean().iloc[-1])) if len(close) >= 20 else None
    sma50 = _finite(float(close.rolling(50).mean().iloc[-1])) if len(close) >= 50 else None
    if sma20 is None or sma50 is None:
        trend = "n/a"
    elif last > sma50 and sma20 > sma50:
        trend = "Bullish"
    elif last < sma50 and sma20 < sma50:
        trend = "Bearish"
    else:
        trend = "Neutral"

    rsi_series = wilder_rsi(close, rsi_length)
    rsi_val = _finite(float(rsi_series.iloc[-1])) if len(rsi_series) else None
    rets = close.pct_change().dropna().tail(20)
    vol20 = _finite(float(rets.std(ddof=1) * math.sqrt(252))) if len(rets) >= 20 else None

    return SymbolSnapshot(
        ticker=ticker,
        last=last,
        asof=pd.Timestamp(end),
        first=pd.Timestamp(window.index[0]),
        return_pct=return_pct,
        sma20=sma20,
        sma50=sma50,
        trend=trend,
        rsi=rsi_val,
        high_52=float(high.tail(252).max()),
        low_52=float(low.tail(252).min()),
        vol20=vol20,
        rows=int(len(ohlcv)),
    )


def fetch_history(tickers: list[str], period: str) -> tuple[dict[str, pd.DataFrame], list[str]]:
    import yfinance as yf

    histories: dict[str, pd.DataFrame] = {}
    failures: list[str] = []
    for ticker in tickers:
        try:
            raw = yf.download(
                ticker,
                period=period,
                interval="1d",
                auto_adjust=True,
                progress=False,
                threads=False,
            )
            if raw is None or raw.empty:
                raise ValueError("no rows returned")
            histories[ticker] = flatten_ohlcv(raw)
        except Exception as exc:  # one bad symbol should not drop the rest
            failures.append(f"{ticker} ({exc})")
    return histories, failures


def _fill(cell, hex_color: str) -> None:
    cell.fill = PatternFill("solid", fgColor=hex_color)


def _font(size: int = 11, color: str = TEXT, bold: bool = False) -> Font:
    return Font(name="Calibri", size=size, color=color, bold=bold)


def _side() -> Side:
    return Side(style="thin", color=LINE)


def _apply_base(ws: Worksheet, rows: int, cols: int) -> None:
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 110
    ws.sheet_properties.tabColor = NAVY
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.paperSize = ws.PAPERSIZE_TABLOID
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.horizontalCentered = True
    ws.oddFooter.left.text = "Technical automation sample. Not financial advice."
    ws.oddFooter.right.text = "Shawn L."
    ws.sheet_format.defaultRowHeight = 18
    for row in range(1, rows + 1):
        for col in range(1, cols + 1):
            cell = ws.cell(row, col, None)
            _fill(cell, NAVY)
            cell.font = _font(color=TEXT)


def _card(ws: Worksheet, row_label: int, col: int, span: int, label: str, value, number_format: str | None) -> None:
    label_cell = ws.cell(row_label, col, label)
    label_cell.font = _font(10, MUTED, bold=True)
    label_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    value_cell = ws.cell(row_label + 1, col, value)
    value_cell.font = _font(20, TEXT, bold=True)
    value_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    if number_format:
        value_cell.number_format = number_format
    for col_idx in range(col, col + span):
        for row_idx in (row_label, row_label + 1):
            cell = ws.cell(row_idx, col_idx)
            _fill(cell, NAVY_CARD)
            cell.border = Border(
                left=_side() if col_idx == col else Side(style=None),
                right=_side() if col_idx == col + span - 1 else Side(style=None),
                top=_side() if row_idx == row_label else Side(style=None),
                bottom=_side() if row_idx == row_label + 1 else Side(style=None),
            )
    ws.merge_cells(start_row=row_label, start_column=col, end_row=row_label, end_column=col + span - 1)
    ws.merge_cells(start_row=row_label + 1, start_column=col, end_row=row_label + 1, end_column=col + span - 1)


def _trend_style(trend: str) -> tuple[str, str]:
    if trend == "Bullish":
        return GREEN_BG, GREEN
    if trend == "Bearish":
        return RED_BG, RED
    if trend == "Neutral":
        return AMBER_BG, AMBER
    return "1F2937", MUTED


def _style_chart_panel(chart, title: str) -> None:
    chart.title = title
    chart.style = 10
    chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=GRID))
    chart.x_axis.majorGridlines = None
    chart.graphical_properties = GraphicalProperties(solidFill=LIGHT_PANEL)
    chart.plot_area.graphicalProperties = GraphicalProperties(solidFill=LIGHT_PANEL)


def write_workbook(
    snapshots: list[SymbolSnapshot],
    histories: dict[str, pd.DataFrame],
    output: Path,
    period: str,
    failures: list[str],
) -> Path:
    wb = Workbook()
    wb.properties.title = "Executive Market Summary"
    wb.properties.creator = "Shawn L."
    wb.properties.subject = "Python market workbook"
    wb.properties.description = (
        "Adjusted-price snapshot for technical automation education. Not financial advice."
    )
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True

    ws = wb.active
    ws.title = "Executive Summary"
    last_row_budget = 56
    _apply_base(ws, last_row_budget, 12)

    headers = [
        "Ticker",
        "Last",
        "1Y Return" if period == "1y" else "Return",
        "SMA20",
        "SMA50",
        "Trend",
        "RSI(14)",
        "52W High",
        "52W Low",
        "20D Vol (ann.)",
    ]
    header_row = 10
    first_data = 11
    last_data = first_data + len(snapshots) - 1

    asof = max(item.asof for item in snapshots)
    ws.merge_cells("A1:J1")
    title = ws["A1"]
    title.value = "Executive Market Summary"
    title.font = _font(24, TEXT, bold=True)
    title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 36

    ws.merge_cells("A2:J2")
    subtitle = ws["A2"]
    skipped = f"  ·  Skipped: {', '.join(failures)}" if failures else ""
    subtitle.value = (
        f"Adjusted daily prices via Yahoo Finance  ·  window {period}  ·  "
        f"as of {asof:%Y-%m-%d}{skipped}"
    )
    subtitle.font = _font(11, MUTED)
    subtitle.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    ws.merge_cells("A3:J3")
    ws["A3"].value = (
        "1Y return uses the adjusted close about one year back. "
        "20-day volatility is the sample standard deviation of the last 20 daily returns, annualized with sqrt(252). "
        "Trend is Bullish when last > SMA50 and SMA20 > SMA50, Bearish when both are below, otherwise Neutral."
    )
    ws["A3"].font = _font(9, MUTED)
    ws["A3"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[3].height = 32

    for col in range(1, 11):
        _fill(ws.cell(4, col), GOLD)
    ws.row_dimensions[4].height = 4

    returns = [item.return_pct for item in snapshots]
    vols = [item.vol20 for item in snapshots if item.vol20 is not None]
    bullish = sum(1 for item in snapshots if item.trend == "Bullish")
    _card(ws, 6, 1, 2, "SYMBOLS", len(snapshots), "0")
    _card(ws, 6, 3, 2, "AVERAGE RETURN", sum(returns) / len(returns), "+0.0%;-0.0%;0.0%")
    _card(ws, 6, 5, 2, "BULLISH TREND", f"{bullish} / {len(snapshots)}", None)
    median_vol = float(np.median(vols)) if vols else None
    _card(ws, 6, 7, 2, "MEDIAN 20D VOL", median_vol if median_vol is not None else "—", "0.0%" if median_vol is not None else None)
    _card(ws, 6, 9, 2, "AS OF", asof.strftime("%Y-%m-%d"), None)
    ws.row_dimensions[6].height = 18
    ws.row_dimensions[7].height = 32

    ws.merge_cells("A9:J9")
    ws["A9"].value = "Market snapshot"
    ws["A9"].font = _font(14, GOLD, bold=True)
    ws["A9"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for col, name in enumerate(headers, start=1):
        cell = ws.cell(header_row, col, name)
        cell.font = _font(10, TEXT, bold=True)
        cell.fill = PatternFill("solid", fgColor=NAVY_RAISED)
        cell.alignment = Alignment(horizontal="center" if col > 1 else "left", vertical="center", indent=1 if col == 1 else 0)
        cell.border = Border(bottom=Side(style="thin", color=GOLD))
    ws.row_dimensions[header_row].height = 22
    ws.auto_filter.ref = f"A{header_row}:J{last_data}"
    ws.freeze_panes = "A11"

    for offset, item in enumerate(snapshots):
        row = first_data + offset
        stripe = NAVY if offset % 2 == 0 else NAVY_CARD
        values = [
            item.ticker,
            item.last,
            item.return_pct,
            item.sma20,
            item.sma50,
            item.trend,
            item.rsi,
            item.high_52,
            item.low_52,
            item.vol20,
        ]
        formats = [
            "@",
            "#,##0.00",
            "+0.0%;-0.0%;0.0%",
            "#,##0.00",
            "#,##0.00",
            "@",
            "0.0",
            "#,##0.00",
            "#,##0.00",
            "0.0%",
        ]
        for col, (value, fmt) in enumerate(zip(values, formats), start=1):
            cell = ws.cell(row, col, value if value is not None else "—")
            _fill(cell, stripe)
            cell.font = _font(11, TEXT, bold=(col == 1))
            cell.alignment = Alignment(
                horizontal="left" if col in (1, 6) else "center",
                vertical="center",
                indent=1 if col == 1 else 0,
            )
            if value is not None and fmt != "@":
                cell.number_format = fmt
            cell.border = Border(bottom=Side(style="thin", color="1E293B"))
        ret_cell = ws.cell(row, 3)
        if item.return_pct >= 0:
            ret_cell.font = _font(11, GREEN, bold=True)
        else:
            ret_cell.font = _font(11, RED, bold=True)
        badge_fill, badge_font = _trend_style(item.trend)
        trend_cell = ws.cell(row, 6)
        _fill(trend_cell, badge_fill)
        trend_cell.font = _font(10, badge_font, bold=True)
        trend_cell.alignment = Alignment(horizontal="center", vertical="center")
        if item.rsi is not None:
            rsi_cell = ws.cell(row, 7)
            if item.rsi >= 60:
                rsi_cell.font = _font(11, GREEN, bold=True)
            elif item.rsi <= 40:
                rsi_cell.font = _font(11, RED, bold=True)
        ws.row_dimensions[row].height = 22

    section_return = last_data + 2
    ws.merge_cells(start_row=section_return, start_column=1, end_row=section_return, end_column=10)
    ws.cell(section_return, 1, "1-year return by symbol").font = _font(14, GOLD, bold=True)
    ws.cell(section_return, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)

    bar = BarChart()
    bar.type = "col"
    bar.grouping = "clustered"
    bar.overlap = -8
    bar.y_axis.numFmt = "0%"
    bar.y_axis.scaling.orientation = "minMax"
    bar.legend = None
    data = Reference(ws, min_col=3, min_row=header_row, max_row=last_data)
    cats = Reference(ws, min_col=1, min_row=first_data, max_row=last_data)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    series = bar.series[0]
    series.graphicalProperties.solidFill = "38BDF8"
    for idx, item in enumerate(snapshots):
        point = DataPoint(idx=idx, spPr=GraphicalProperties(solidFill="16A34A" if item.return_pct >= 0 else "DC2626"))
        series.data_points.append(point)
    _style_chart_panel(bar, "1-year return")
    bar.y_axis.title = None
    bar.x_axis.title = None
    bar.width = 22
    bar.height = 7.2
    ws.add_chart(bar, f"A{section_return + 1}")

    section_line = section_return + 16
    ws.merge_cells(start_row=section_line, start_column=1, end_row=section_line, end_column=10)
    ws.cell(section_line, 1, "Adjusted performance, rebased to 100").font = _font(14, GOLD, bold=True)
    ws.cell(section_line, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)

    history = _write_history(wb, histories)
    line = LineChart()
    line.y_axis.title = None
    line.x_axis.title = None
    line.y_axis.numFmt = "0"
    line.legend.position = "b"
    line.width = 22
    line.height = 7.6
    reb_header = 1
    reb_start_col = 2 + len(snapshots)
    data_ref = Reference(
        history,
        min_col=reb_start_col,
        max_col=reb_start_col + len(snapshots) - 1,
        min_row=reb_header,
        max_row=history.max_row,
    )
    cats_ref = Reference(history, min_col=1, min_row=2, max_row=history.max_row)
    line.add_data(data_ref, titles_from_data=True)
    line.set_categories(cats_ref)
    line.display_blanks = "gap"
    for idx, series in enumerate(line.series):
        color = LINE_COLORS[idx % len(LINE_COLORS)]
        series.graphicalProperties.line.solidFill = color
        series.graphicalProperties.line.width = 18000
        series.marker = Marker(symbol=None)
        series.smooth = False
    _style_chart_panel(line, "Rebased to 100")
    ws.add_chart(line, f"A{section_line + 1}")

    note_row = section_line + 17
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=10)
    note = ws.cell(
        note_row,
        1,
        "All scripts and templates are provided for technical automation and backtesting education only, not financial advice. "
        "Prices are split- and dividend-adjusted when Yahoo Finance provides an adjusted close. "
        "A 52-week high or low is the extreme of the last 252 sessions in the download, not a guarantee of the calendar year.",
    )
    note.font = _font(9, MUTED)
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[note_row].height = 36

    widths = {
        "A": 16,
        "B": 14,
        "C": 14,
        "D": 14,
        "E": 14,
        "F": 14,
        "G": 12,
        "H": 14,
        "I": 14,
        "J": 18,
        "K": 14,
        "L": 14,
    }
    for letter, width in widths.items():
        ws.column_dimensions[letter].width = width
    ws.page_setup.printTitleRows = "1:4"
    ws.print_title_rows = "1:4"
    ws.sheet_view.view = "normal"
    ws.oddHeader.left.text = "Executive Market Summary"

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    return output


def _write_history(wb: Workbook, histories: dict[str, pd.DataFrame]) -> Worksheet:
    ws = wb.create_sheet("Price History")
    ws.sheet_properties.tabColor = "38BDF8"
    ws.sheet_view.showGridLines = False
    closes = pd.concat(
        {ticker: frame["close"].astype(float) for ticker, frame in histories.items()},
        axis=1,
        sort=True,
    ).sort_index()
    first_valid = closes.apply(lambda col: col.dropna().iloc[0] if col.dropna().size else np.nan)
    rebased = closes.divide(first_valid) * 100.0

    tickers = list(closes.columns)
    ws["A1"] = "Date"
    for idx, ticker in enumerate(tickers):
        ws.cell(1, 2 + idx, f"{ticker} Close")
        ws.cell(1, 2 + len(tickers) + idx, f"{ticker} Rebased")
    for col in range(1, 2 + 2 * len(tickers)):
        cell = ws.cell(1, col)
        cell.font = Font(name="Calibri", size=10, color=TEXT, bold=True)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="center")

    for row_idx, (stamp, close_row) in enumerate(closes.iterrows(), start=2):
        ws.cell(row_idx, 1, pd.Timestamp(stamp).to_pydatetime())
        ws.cell(row_idx, 1).number_format = "YYYY-MM-DD"
        for col_idx, ticker in enumerate(tickers):
            close_val = close_row[ticker]
            rebase_val = rebased.iloc[row_idx - 2][ticker]
            close_cell = ws.cell(row_idx, 2 + col_idx, None if pd.isna(close_val) else float(close_val))
            rebase_cell = ws.cell(row_idx, 2 + len(tickers) + col_idx, None if pd.isna(rebase_val) else float(rebase_val))
            close_cell.number_format = "#,##0.00"
            rebase_cell.number_format = "0.00"
            stripe = "F8FAFC" if row_idx % 2 == 0 else "FFFFFF"
            for cell in (ws.cell(row_idx, 1), close_cell, rebase_cell):
                cell.font = Font(name="Calibri", size=10, color=INK)
                cell.fill = PatternFill("solid", fgColor=stripe)
    ws.freeze_panes = "B2"
    ws.column_dimensions["A"].width = 14
    for col in range(2, 2 + 2 * len(tickers)):
        ws.column_dimensions[get_column_letter(col)].width = 16
    ws.auto_filter.ref = f"A1:{get_column_letter(1 + 2 * len(tickers))}{ws.max_row}"
    return ws


def build_report(
    histories: dict[str, pd.DataFrame],
    output: Path,
    period: str,
    rsi_length: int = 14,
    failures: list[str] | None = None,
) -> Path:
    if not histories:
        raise SystemExit("No price history to report. Check the ticker symbols and the network connection.")
    snapshots = [summarize(ticker, frame, rsi_length) for ticker, frame in histories.items()]
    return write_workbook(snapshots, histories, output, period, failures or [])


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    if args.rsi_length < 2:
        print("RSI length must be at least 2.", file=sys.stderr)
        return 2
    tickers = list(dict.fromkeys(args.tickers))
    histories, failures = fetch_history(tickers, args.period)
    for failure in failures:
        print(f"Skipped {failure}", file=sys.stderr)
    if not histories:
        print("No symbols returned data. Nothing was written.", file=sys.stderr)
        return 1
    output = Path(args.output)
    build_report(histories, output, args.period, args.rsi_length, failures)
    print(f"Wrote {output.resolve()}")
    for ticker, frame in histories.items():
        snap = summarize(ticker, frame, args.rsi_length)
        print(
            f"  {snap.ticker:<10} last {snap.last:12,.2f}  "
            f"return {snap.return_pct:+7.1%}  {snap.trend}"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
