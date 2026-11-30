# EMA Cross + RSI Filter

Pine Script v6 strategy. A fast EMA crossing a slow EMA is the entry. RSI(14) has to agree with the direction. Stops and targets are either a percent of price or a multiple of ATR, with an optional trailing stop that only tightens. A status table sits on the chart, and each fill can emit a JSON webhook message.

`ema_rsi_strategy.pine` is meant to be pasted into the TradingView Pine Editor and tuned. It is a backtesting and automation template, not a recommendation to trade.

## Features

- Fast / slow EMA crossover, default 9 and 21, on any source.
- RSI trend filter. Longs need RSI at or above a level (default 50). Shorts need RSI at or below a level (default 50). The filter can be turned off.
- Long-only mode by turning off short entries.
- Stop-loss and take-profit in **Percent** or **ATR** mode.
- Position size as a percent of equity, or sized so the stop distance risks a chosen percent of equity.
- Optional trailing stop. On each closed bar the stop ratchets toward price and never loosens. The script does **not** use TradingView's `trail_points` / `trail_offset`, because that path is simulated inside the bar and can repaint.
- EMA cloud, BUY / SELL markers, and plotted stop and target levels.
- On-chart status table: bias, position, both EMAs, RSI, stop, target, trail on/off.
- JSON `alert()` payloads for a webhook. Entries, exits, and reversals each have their own `action`.

## Non-repainting behavior

The `strategy()` declaration keeps TradingView's recommended settings:

- Calculate once per bar, not on every tick.
- Do not recalculate on order fills.
- Fill market orders on the **next bar's open**, not on the signal close.

Signals also require `barstate.isconfirmed`. A marker that prints on a closed bar stays there. Use a standard candlestick chart. Heikin Ashi, Renko, and range bars change the averages and the backtest. If a later bar trades through both the stop and the target, the tester has to assume which one was hit first.

The protective orders are attached to the entry as soon as the signal bar closes, so they are working when the next bar opens.

## Input parameters

| Input | Default | Role |
| --- | --- | --- |
| Fast EMA length | 9 | Must be shorter than the slow length |
| Slow EMA length | 21 | Trend average |
| EMA source | close | |
| RSI length | 14 | |
| Long RSI minimum | 50 | Long cross allowed at or above this |
| Short RSI maximum | 50 | Short cross allowed at or below this |
| Use RSI trend filter | on | |
| Allow short entries | on | Turn off for long-only tests |
| Stop / target mode | ATR | `Percent` or `ATR` |
| Stop-loss % | 2 | Used in Percent mode |
| Take-profit % | 4 | Used in Percent mode |
| ATR length | 14 | |
| Stop-loss ATR multiple | 1.5 | |
| Take-profit ATR multiple | 3 | |
| Position sizing | Percent of equity | Or `Fixed risk %` |
| Equity % per trade | 25 | |
| Risk % of equity | 1 | Used in Fixed risk mode. Quantity is in symbol units, not exchange lots |
| Enable trailing stop | off | Ratchets on closed bars |
| Trail mode | ATR | `Percent` or `ATR` |
| Trail % | 1.5 | |
| Trail ATR multiple | 2 | |
| Plot EMAs / markers / levels / table | on | |
| Send JSON webhook alerts | on | |
| Alert on entries / exits | on | |
| Strategy name in the payload | EMA-RSI | |
| Webhook secret | empty | Quotes are stripped so the JSON stays valid |

Strategy properties shipped with the script: initial capital 100,000 USD, 0.05% commission, 1 tick of slippage, no pyramiding, 100% margin (no leverage). Change those in the Properties tab if the test should match a different account.

## TradingView setup

1. Open a **standard** candlestick chart. Pick the symbol and timeframe you want to test.
2. Open the Pine Editor, paste `ema_rsi_strategy.pine`, and choose **Add to chart**.
3. Open the strategy settings and set the inputs. Leave execution on the defaults: once per bar, off for "on order fill", and market orders filled on the next open.
4. If the chart shows both the script's BUY / SELL marks and TradingView's trade arrows, hide one of them in the Style tab.
5. Create an alert:
   - Condition: **EMA Cross + RSI Filter**
   - The alert must fire on **alert() function calls**, not on "order fills only". Order-fill alerts use TradingView's own message and will not send this JSON.
   - Webhook URL: the bot endpoint.
   - The message box can stay empty. The script passes the JSON to `alert()`.
6. Keep the alert on once per bar close.

A Discord incoming webhook can receive the JSON body directly. A 3Commas custom signal, or a Telegram relay, should map the fields below. Telegram has no public "paste this JSON and it trades" format; the bot on the other end has to read `action`, `symbol`, and `price`.

## Example JSON webhook alert

Entry alerts use the signal bar's close as `price`. The backtest fills the market order on the next bar's open. Stop and target alerts use the simulated fill price as `price`. A trailed exit is reported as `stop_or_trail` because the trail replaces the stop. A flip from long to short sends `exit_long` with reason `reverse`, then `enter_short`.

```json
{
  "secret": "YOUR_SECRET",
  "strategy": "EMA-RSI",
  "action": "enter_long",
  "side": "buy",
  "symbol": "NASDAQ:AAPL",
  "exchange": "NASDAQ",
  "currency": "USD",
  "timeframe": "D",
  "price": 230.15,
  "stop_loss": 223.4,
  "take_profit": 243.65,
  "rsi": 58.42,
  "fast_ema": 228.1,
  "slow_ema": 224.55,
  "reason": "ema_cross_up",
  "time": "2026-11-28T16:00:00-0500"
}
```

`action` is one of `enter_long`, `enter_short`, `exit_long`, `exit_short`.

`reason` is one of `ema_cross_up`, `ema_cross_down`, `take_profit`, `stop_loss`, `stop_or_trail`, `reverse`.

## Note

All scripts and templates are provided for technical automation and backtesting education only, not financial advice.
