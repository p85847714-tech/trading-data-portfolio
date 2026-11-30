#!/usr/bin/env python3
"""Draw the three homepage previews at 1280×769.

    pip install matplotlib numpy pillow openpyxl
    python docs/generate_previews.py

The portfolio image uses the same offline sample as the Google Sheets template.
The market-summary image is an illustration, not a live quote. The candle chart
is a constructed example of the EMA / RSI rules.
"""

from __future__ import annotations

import importlib.util
from pathlib import Path

import matplotlib

matplotlib.use("Agg")

import matplotlib.pyplot as plt
import numpy as np
from matplotlib import font_manager
from matplotlib.lines import Line2D
from matplotlib.patches import FancyBboxPatch, Rectangle
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = Path(__file__).resolve().parent
DPI = 100
WIDTH = 1280
HEIGHT = 769

BG = "#0B1220"
CARD = "#111C33"
GRID = "#243049"
TEXT = "#F8FAFC"
MUTED = "#94A3B8"
GOLD = "#D4A853"
BLUE = "#38BDF8"
GREEN = "#34D399"
RED = "#F87171"
AMBER = "#FBBF24"
VIOLET = "#A78BFA"

FONT_DIR = Path("/usr/share/fonts/truetype/macos")
REG = font_manager.FontProperties(fname=str(FONT_DIR / "Inter-Regular.ttf"))
MED = font_manager.FontProperties(fname=str(FONT_DIR / "Inter-Medium.ttf"))
SEMI = font_manager.FontProperties(fname=str(FONT_DIR / "Inter-SemiBold.ttf"))
BOLD = font_manager.FontProperties(fname=str(FONT_DIR / "Inter-Bold.ttf"))


def _figure() -> plt.Figure:
    fig = plt.figure(figsize=(WIDTH / DPI, HEIGHT / DPI), dpi=DPI)
    fig.patch.set_facecolor(BG)
    return fig


def _header(fig: plt.Figure, title: str, subtitle: str, kicker: str) -> None:
    fig.text(0.046, 0.962, title, color=TEXT, fontsize=22, fontproperties=BOLD, ha="left", va="top")
    fig.text(0.954, 0.962, kicker, color=GOLD, fontsize=10, fontproperties=SEMI, ha="right", va="top")
    fig.text(0.046, 0.908, subtitle, color=MUTED, fontsize=11, fontproperties=REG, ha="left", va="top")
    fig.add_artist(Line2D([0.046, 0.954], [0.878, 0.878], transform=fig.transFigure, color=GOLD, lw=1.15))


def _footer(fig: plt.Figure, text: str) -> None:
    fig.text(0.046, 0.032, text, color="#64748B", fontsize=9, fontproperties=REG, ha="left", va="center")


def _save(fig: plt.Figure, path: Path) -> None:
    problems = _text_overlaps(fig)
    if problems:
        for item in problems:
            print(f"OVERLAP {path.name}: {item}")
        raise SystemExit(f"{path.name} has overlapping text")
    fig.savefig(path, dpi=DPI, facecolor=fig.get_facecolor())
    plt.close(fig)


def _ema(values: np.ndarray, length: int) -> np.ndarray:
    out = np.empty_like(values, dtype=float)
    alpha = 2 / (length + 1)
    out[0] = values[0]
    for i in range(1, len(values)):
        out[i] = alpha * values[i] + (1 - alpha) * out[i - 1]
    return out


def _rsi(close: np.ndarray, length: int = 14) -> np.ndarray:
    """Wilder RSI seeded with the first `length` average gains and losses."""
    delta = np.diff(close)
    gain = np.clip(delta, 0, None)
    loss = np.clip(-delta, 0, None)
    rsi = np.full(len(close), np.nan)
    if len(delta) <= length:
        return rsi
    avg_gain = float(gain[:length].mean())
    avg_loss = float(loss[:length].mean())

    def _value(avg_up: float, avg_down: float) -> float:
        if avg_down == 0 and avg_up == 0:
            return 50.0
        if avg_down == 0:
            return 100.0
        return 100 - (100 / (1 + avg_up / avg_down))

    rsi[length] = _value(avg_gain, avg_loss)
    for i in range(length, len(delta)):
        avg_gain = (avg_gain * (length - 1) + gain[i]) / length
        avg_loss = (avg_loss * (length - 1) + loss[i]) / length
        rsi[i + 1] = _value(avg_gain, avg_loss)
    return rsi


def _market_path(n: int = 126) -> tuple[np.ndarray, np.ndarray, np.ndarray, np.ndarray]:
    """Smooth regime path so EMA crosses land in open space."""
    x = np.arange(n, dtype=float)
    # Opening chop has both up and down days, so RSI seeds near the midline.
    # A later dip, rally, pullback, and rally produce the crosses.
    trend = np.piecewise(
        x,
        [x < 16, (x >= 16) & (x < 34), (x >= 34) & (x < 70), (x >= 70) & (x < 100), x >= 100],
        [
            lambda t: 128 + 1.1 * np.sin(t / 1.7),
            lambda t: 128 - 0.55 * (t - 16),
            lambda t: 118.1 + 1.05 * (t - 34),
            lambda t: 155.9 - 0.9 * (t - 70),
            lambda t: 128.9 + 0.72 * (t - 100),
        ],
    )
    rng = np.random.default_rng(8)
    noise = np.convolve(rng.normal(0, 0.22, n), np.ones(3) / 3, mode="same")
    close = trend + noise
    # Bodies are independent of the close, so the EMA crosses stay put
    # while the candles stay readable at this scale.
    candle = np.random.default_rng(4)
    direction = np.sign(np.diff(close, prepend=close[0]))
    direction[direction == 0] = 1
    body = np.abs(candle.normal(1.35, 0.28, n))
    open_ = close - direction * body
    high = np.maximum(open_, close) + np.abs(candle.normal(0.55, 0.12, n))
    low = np.minimum(open_, close) - np.abs(candle.normal(0.48, 0.12, n))
    return open_, high, low, close


def _signals(fast: np.ndarray, slow: np.ndarray, rsi: np.ndarray) -> tuple[np.ndarray, np.ndarray]:
    buy = np.zeros(len(fast), dtype=bool)
    sell = np.zeros(len(fast), dtype=bool)
    buy[1:] = (fast[1:] > slow[1:]) & (fast[:-1] <= slow[:-1]) & (rsi[1:] >= 50)
    sell[1:] = (fast[1:] < slow[1:]) & (fast[:-1] >= slow[:-1]) & (rsi[1:] <= 50)
    # The first slow-EMA length is warmup: both averages start on the same price.
    buy[:21] = False
    sell[:21] = False
    return buy, sell


def draw_pinescript(path: Path) -> None:
    open_, high, low, close = _market_path()
    n = len(close)
    x = np.arange(n)
    fast = _ema(close, 9)
    slow = _ema(close, 21)
    rsi = _rsi(close, 14)
    buy, sell = _signals(fast, slow, rsi)
    dates = np.arange(np.datetime64("2026-06-01"), np.datetime64("2026-06-01") + np.timedelta64(n, "D"))

    fig = _figure()
    _header(
        fig,
        "EMA Crossover + RSI Filter",
        "Fast and slow EMA  ·  RSI (14) trend filter  ·  entries on a confirmed bar",
        "PINE SCRIPT v6",
    )
    _footer(fig, "Constructed example of the strategy rules. Not a live signal and not financial advice.")

    # Compact legend, drawn in figure space so it cannot sit on a candle.
    legend_y = 0.838
    items = [
        (0.05, BLUE, "EMA 9"),
        (0.24, GOLD, "EMA 21"),
        (0.43, GREEN, "BUY"),
        (0.58, RED, "SELL"),
    ]
    for x0, color, label in items:
        if label in ("BUY", "SELL"):
            fig.add_artist(
                Line2D(
                    [x0 + 0.008],
                    [legend_y],
                    transform=fig.transFigure,
                    marker="^" if label == "BUY" else "v",
                    color=color,
                    markersize=8,
                    linestyle="None",
                )
            )
            fig.text(x0 + 0.024, legend_y, label, color=TEXT, fontsize=10, fontproperties=MED, ha="left", va="center")
        else:
            fig.add_artist(Line2D([x0, x0 + 0.028], [legend_y, legend_y], transform=fig.transFigure, color=color, lw=2.2))
            fig.text(x0 + 0.036, legend_y, label, color=TEXT, fontsize=10, fontproperties=MED, ha="left", va="center")

    price = fig.add_axes([0.072, 0.335, 0.89, 0.455])
    rsi_ax = fig.add_axes([0.072, 0.095, 0.89, 0.175])
    for ax in (price, rsi_ax):
        ax.set_facecolor(BG)
        ax.tick_params(colors=MUTED, labelsize=10, length=0, pad=6)
        for spine in ax.spines.values():
            spine.set_color("#334155")
            spine.set_linewidth(0.6)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.grid(axis="y", color=GRID, lw=0.6)
        ax.set_axisbelow(True)

    for i in range(n):
        up = close[i] >= open_[i]
        color = GREEN if up else RED
        price.vlines(i, low[i], high[i], color=color, linewidth=0.8, zorder=2)
        body_low = min(open_[i], close[i])
        body_h = abs(close[i] - open_[i])
        if body_h < 0.12:
            body_h = 0.12
            body_low = (open_[i] + close[i]) / 2 - 0.06
        price.add_patch(
            Rectangle((i - 0.32, body_low), 0.64, body_h, facecolor=color, edgecolor=color, linewidth=0, zorder=3)
        )

    price.plot(x, fast, color=BLUE, lw=1.6, zorder=4)
    price.plot(x, slow, color=GOLD, lw=1.6, zorder=4)

    span = float(np.nanmax(high) - np.nanmin(low))
    pad = span * 0.045
    buy_y = low[buy] - pad
    sell_y = high[sell] + pad
    price.scatter(x[buy], buy_y, marker="^", s=54, color=GREEN, zorder=5, clip_on=False)
    price.scatter(x[sell], sell_y, marker="v", s=54, color=RED, zorder=5, clip_on=False)
    for i in x[buy]:
        price.annotate(
            "BUY",
            xy=(i, low[i] - pad),
            xytext=(0, -11),
            textcoords="offset points",
            ha="center",
            va="top",
            color=GREEN,
            fontsize=8.5,
            fontproperties=SEMI,
            clip_on=False,
        )
    for i in x[sell]:
        price.annotate(
            "SELL",
            xy=(i, high[i] + pad),
            xytext=(0, 11),
            textcoords="offset points",
            ha="center",
            va="bottom",
            color=RED,
            fontsize=8.5,
            fontproperties=SEMI,
            clip_on=False,
        )

    y_min = min(float(np.min(low)), float(np.min(buy_y)) if buy.any() else float(np.min(low))) - span * 0.08
    y_max = max(float(np.max(high)), float(np.max(sell_y)) if sell.any() else float(np.max(high))) + span * 0.08
    price.set_xlim(-1.2, n - 0.4)
    price.set_ylim(y_min, y_max)
    price.set_xticks([])
    step = 10
    first = np.ceil((y_min + span * 0.02) / step) * step
    last = np.floor((y_max - span * 0.04) / step) * step
    price.set_yticks(np.arange(first, last + step * 0.5, step))
    price.yaxis.set_major_formatter(plt.FuncFormatter(lambda v, _p: f"{v:,.0f}"))

    rsi_plot = rsi.copy()
    rsi_plot[:14] = np.nan
    rsi_ax.plot(x, rsi_plot, color=VIOLET, lw=1.35)
    rsi_ax.axhline(50, color="#64748B", lw=0.7, ls=(0, (3, 3)))
    rsi_ax.axhline(70, color=GREEN, lw=0.6, alpha=0.7)
    rsi_ax.axhline(30, color=RED, lw=0.6, alpha=0.7)
    warmed = np.arange(n) >= 14
    rsi_ax.fill_between(x, rsi_plot, 50, where=warmed & (rsi >= 50), color=GREEN, alpha=0.12, interpolate=True)
    rsi_ax.fill_between(x, rsi_plot, 50, where=warmed & (rsi < 50), color=RED, alpha=0.10, interpolate=True)
    rsi_ax.set_ylim(0, 100)
    rsi_ax.set_xlim(-1.2, n - 0.4)
    rsi_ax.set_yticks([30, 50, 70])
    tick_idx = [8, 32, 58, 84, 110]
    rsi_ax.set_xticks(tick_idx)
    labels = []
    for i in tick_idx:
        stamp = dates[i].astype("datetime64[D]").item()
        labels.append(f"{stamp.strftime('%b')} {stamp.day}")
    rsi_ax.set_xticklabels(labels)
    for label in rsi_ax.get_xticklabels() + rsi_ax.get_yticklabels() + price.get_yticklabels():
        label.set_fontproperties(REG)
    fig.text(0.072, 0.292, "RSI (14)", color=MUTED, fontsize=10, fontproperties=MED, ha="left", va="bottom")

    _save(fig, path)
    print(f"pine signals  buy={list(x[buy])}  sell={list(x[sell])}")


def _load_snapshot():
    source = ROOT / "3-google-sheets-portfolio-tracker" / "build_portfolio_template.py"
    spec = importlib.util.spec_from_file_location("portfolio_template", source)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module.snapshot()


def _cards(fig: plt.Figure, cards: list[tuple[str, str]], bottom: float, height: float) -> None:
    ax = fig.add_axes([0.046, bottom, 0.908, height])
    ax.set_xlim(0, len(cards))
    ax.set_ylim(0, 1)
    ax.axis("off")
    ax.set_facecolor(BG)
    for index, (label, value) in enumerate(cards):
        ax.add_patch(
            FancyBboxPatch(
                (index + 0.07, 0.08),
                0.86,
                0.84,
                boxstyle="round,pad=0.012,rounding_size=0.08",
                facecolor=CARD,
                edgecolor="#243049",
                linewidth=1.0,
                mutation_aspect=0.6,
            )
        )
        ax.text(index + 0.5, 0.66, label, ha="center", va="center", color=MUTED, fontsize=10, fontproperties=MED)
        ax.text(index + 0.5, 0.34, value, ha="center", va="center", color=TEXT, fontsize=18, fontproperties=BOLD)


def draw_python_report(path: Path) -> None:
    rows = [
        ("AAPL", 0.184, 61.2, "Bullish"),
        ("MSFT", 0.121, 57.4, "Bullish"),
        ("NVDA", 0.426, 68.0, "Bullish"),
        ("TSLA", -0.085, 44.1, "Bearish"),
        ("SPY", 0.142, 58.9, "Bullish"),
        ("2330.TW", 0.210, 55.3, "Bullish"),
    ]
    vols = [0.18, 0.16, 0.38, 0.48, 0.12, 0.24]
    avg = sum(item[1] for item in rows) / len(rows)
    bullish = sum(1 for item in rows if item[3] == "Bullish")
    ordered = sorted(vols)
    median_vol = (ordered[2] + ordered[3]) / 2

    fig = _figure()
    _header(
        fig,
        "Executive Market Summary",
        "Illustrative sample  ·  1-year return, trend, and RSI (14)  ·  not live prices",
        "PYTHON  ·  EXCEL",
    )
    _footer(fig, "Illustration only. Run stock_report.py to build the workbook from Yahoo Finance. Not financial advice.")
    _cards(
        fig,
        [
            ("SYMBOLS", str(len(rows))),
            ("AVG 1Y RETURN", f"{avg:+.1%}"),
            ("BULLISH TREND", f"{bullish} / {len(rows)}"),
            ("MEDIAN 20D VOL", f"{median_vol:.0%}"),
        ],
        bottom=0.705,
        height=0.145,
    )

    fig.text(0.06, 0.675, "1-year return", color=GOLD, fontsize=12, fontproperties=SEMI, ha="left", va="center")
    fig.text(0.70, 0.675, "Trend board", color=GOLD, fontsize=12, fontproperties=SEMI, ha="left", va="center")

    ax = fig.add_axes([0.062, 0.12, 0.52, 0.52])
    ax.set_facecolor(BG)
    values = [item[1] * 100 for item in rows]
    colors = [GREEN if value >= 0 else RED for value in values]
    xpos = np.arange(len(rows))
    ax.bar(xpos, values, color=colors, width=0.62, zorder=3)
    ax.axhline(0, color="#334155", lw=0.8)
    ax.set_xticks(xpos)
    ax.set_xticklabels([item[0] for item in rows])
    ax.set_ylim(-16, 56)
    ax.set_xlim(-0.6, len(rows) - 0.4)
    ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda v, _p: f"{v:.0f}%"))
    ax.tick_params(colors=MUTED, length=0, pad=4, labelsize=10)
    for label in ax.get_xticklabels() + ax.get_yticklabels():
        label.set_fontproperties(REG)
    ax.grid(axis="y", color=GRID, lw=0.6, zorder=0)
    ax.set_axisbelow(True)
    for spine in ax.spines.values():
        spine.set_visible(False)
    for x, value in zip(xpos, values):
        ax.text(
            x,
            value + (1.8 if value >= 0 else -1.8),
            f"{value:+.1f}%",
            ha="center",
            va="bottom" if value >= 0 else "top",
            color=TEXT,
            fontsize=9,
            fontproperties=MED,
        )

    board = fig.add_axes([0.66, 0.12, 0.30, 0.52])
    board.set_xlim(0, 1)
    board.set_ylim(0, len(rows))
    board.axis("off")
    board.set_facecolor(BG)
    for index, (ticker, _ret, rsi_value, trend) in enumerate(reversed(rows)):
        y = index + 0.5
        board.add_patch(
            FancyBboxPatch(
                (0.02, index + 0.12),
                0.96,
                0.76,
                boxstyle="round,pad=0.008,rounding_size=0.05",
                facecolor=CARD,
                edgecolor="#243049",
                linewidth=0.8,
            )
        )
        board.text(0.07, y, ticker, ha="left", va="center", color=TEXT, fontsize=11, fontproperties=SEMI)
        board.text(0.46, y, f"RSI {rsi_value:.0f}", ha="left", va="center", color=MUTED, fontsize=10, fontproperties=REG)
        badge = GREEN if trend == "Bullish" else RED
        board.text(0.93, y, trend.upper(), ha="right", va="center", color=badge, fontsize=10, fontproperties=SEMI)
    _save(fig, path)


def draw_sheets(path: Path) -> None:
    book = _load_snapshot()
    holdings = book["holdings"]
    fig = _figure()
    _header(
        fig,
        "Portfolio Dashboard",
        "Offline sample from the template price cache  ·  live quotes after Google Sheets import",
        "GOOGLE SHEETS",
    )
    _footer(fig, "Sample holdings only. Prices are the workbook cache, not a live quote. Not financial advice.")
    _cards(
        fig,
        [
            ("MARKET VALUE", f"${book['market_value']:,.0f}"),
            ("COST BASIS", f"${book['cost']:,.0f}"),
            ("UNREALIZED P&L", f"+${book['pnl']:,.0f}"),
            ("RETURN", f"{book['pnl_pct']:+.2%}"),
        ],
        bottom=0.705,
        height=0.145,
    )

    fig.text(0.07, 0.675, "Allocation", color=GOLD, fontsize=12, fontproperties=SEMI, ha="left", va="center")
    fig.text(0.60, 0.675, "Market value by holding", color=GOLD, fontsize=12, fontproperties=SEMI, ha="left", va="center")

    pie_ax = fig.add_axes([0.04, 0.11, 0.34, 0.52])
    pie_ax.set_facecolor(BG)
    sizes = [item["market_value"] for item in book["allocation"]]
    colors = [BLUE, GOLD, VIOLET]
    pie_ax.pie(
        sizes,
        startangle=90,
        colors=colors,
        wedgeprops={"width": 0.40, "edgecolor": BG, "linewidth": 3},
    )
    pie_ax.text(0, 0.08, f"${book['market_value']:,.0f}", ha="center", va="center", color=TEXT, fontsize=16, fontproperties=BOLD)
    pie_ax.text(0, -0.16, "USD", ha="center", va="center", color=MUTED, fontsize=10, fontproperties=REG)

    # Legend sits in the gap between the donut and the bars, one row per class.
    legend = fig.add_axes([0.355, 0.18, 0.20, 0.40])
    legend.set_xlim(0, 1)
    legend.set_ylim(0, 3)
    legend.axis("off")
    legend.set_facecolor(BG)
    for index, item in enumerate(reversed(book["allocation"])):
        color = list(reversed(colors))[index]
        legend.add_patch(Rectangle((0.02, index + 0.32), 0.10, 0.36, facecolor=color, edgecolor="none"))
        legend.text(0.18, index + 0.62, item["name"], ha="left", va="center", color=TEXT, fontsize=11, fontproperties=SEMI)
        legend.text(
            0.18,
            index + 0.28,
            f"{item['weight']:.1%}   ${item['market_value']:,.0f}",
            ha="left",
            va="center",
            color=MUTED,
            fontsize=10,
            fontproperties=REG,
        )

    bars = fig.add_axes([0.64, 0.12, 0.32, 0.52])
    bars.set_facecolor(BG)
    names = [item["ticker"] for item in holdings]
    mv = [item["market_value"] for item in holdings]
    classes = [item["asset_class"] for item in holdings]
    order = np.argsort(mv)
    names = [names[i] for i in order]
    mv = [mv[i] for i in order]
    class_color = {"US Equity": BLUE, "TW Equity": GOLD, "Crypto": VIOLET}
    bar_colors = [class_color[classes[i]] for i in order]
    ypos = np.arange(len(names))
    bars.barh(ypos, mv, color=bar_colors, height=0.62, zorder=3)
    bars.set_yticks(ypos)
    bars.set_yticklabels(names)
    bars.set_xlim(0, max(mv) * 1.38)
    bars.tick_params(colors=MUTED, length=0, pad=4, labelsize=10)
    bars.xaxis.set_major_formatter(plt.FuncFormatter(lambda v, _p: f"${v/1000:.0f}k" if v else "$0"))
    for label in bars.get_xticklabels() + bars.get_yticklabels():
        label.set_fontproperties(REG)
    bars.grid(axis="x", color=GRID, lw=0.6, zorder=0)
    bars.set_axisbelow(True)
    for spine in bars.spines.values():
        spine.set_visible(False)
    gap = max(mv) * 0.03
    for y, value in zip(ypos, mv):
        bars.text(value + gap, y, f"${value:,.0f}", ha="left", va="center", color=TEXT, fontsize=9, fontproperties=MED)
    _save(fig, path)


def assert_preview(path: Path) -> None:
    with Image.open(path) as image:
        if image.size != (WIDTH, HEIGHT):
            raise SystemExit(f"{path.name} is {image.size}, expected {(WIDTH, HEIGHT)}")
        arr = np.asarray(image.convert("RGB"))
    if float(arr.std()) < 12:
        raise SystemExit(f"{path.name} looks blank")
    print(f"{path.name}: {WIDTH}x{HEIGHT}  std={arr.std():.1f}")


def _text_overlaps(fig: plt.Figure) -> list[str]:
    fig.canvas.draw()
    renderer = fig.canvas.get_renderer()
    texts = []
    for artist in fig.findobj(match=lambda obj: isinstance(obj, matplotlib.text.Text)):
        value = artist.get_text().strip()
        if not value or not artist.get_visible():
            continue
        box = artist.get_window_extent(renderer=renderer)
        if box.width < 1 or box.height < 1:
            continue
        texts.append((value.replace("\n", " "), box))
    problems = []
    for i, (left, box_a) in enumerate(texts):
        for right, box_b in texts[i + 1 :]:
            x0 = max(box_a.x0, box_b.x0)
            y0 = max(box_a.y0, box_b.y0)
            x1 = min(box_a.x1, box_b.x1)
            y1 = min(box_a.y1, box_b.y1)
            if x1 - x0 < 2 or y1 - y0 < 2:
                continue
            area = (x1 - x0) * (y1 - y0)
            if area >= 12:
                problems.append(f"{left!r} ∩ {right!r} ({area:.0f}px)")
    return problems


def main() -> int:
    draw_pinescript(OUT_DIR / "pinescript_preview.png")
    draw_python_report(OUT_DIR / "python_report_preview.png")
    draw_sheets(OUT_DIR / "sheets_tracker_preview.png")
    for name in ("pinescript_preview.png", "python_report_preview.png", "sheets_tracker_preview.png"):
        assert_preview(OUT_DIR / name)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
