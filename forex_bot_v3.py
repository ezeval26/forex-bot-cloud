"""
Forex Trading Bot v3 — Fibonacci + RSI + EMA 200 + Session Filter
Pairs: EUR/USD, GBP/USD, USD/JPY, USD/CHF
Timeframe: M15 (15 minutes)
Broker: MetaTrader 5
Timezone: WAT (West Africa Time, GMT+1)

NEW IN V3:
  ✅ Session-based trading — right pairs at the right time
  ✅ Sleeps automatically during dead market hours
  ✅ Telegram alerts when sessions open and close
  ✅ All v2 features retained

Session Schedule (WAT):
  Tokyo   01:00 – 10:00  →  USDJPY, USDCHF
  London  09:00 – 18:00  →  EURUSD, GBPUSD
  Overlap 14:00 – 18:00  →  ALL pairs (best time!)
  Sleep   23:00 – 01:00  →  Bot rests

Requirements:
    pip install MetaTrader5 pandas numpy ta openpyxl requests
"""

import time
import MetaTrader5 as mt5
import pandas as pd
import numpy as np
from ta.momentum import RSIIndicator
from ta.trend import EMAIndicator
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
import os
import requests

# ─────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────
MT5_LOGIN    = 5920787          # Your MT5 demo account number
MT5_PASSWORD = "@66448010Bd."          # Your MT5 password
MT5_SERVER   = "Deriv-Demo"          # Your broker server name

TELEGRAM_TOKEN   = "8818649139:AAHHbwlCZNq2IAQr6Pcf0v4CZrqnFAknojM"
TELEGRAM_CHAT_ID = "7746700386"

PAIRS        = ["EURUSD", "GBPUSD", "USDJPY", "USDCHF"]
TIMEFRAME    = mt5.TIMEFRAME_M15
CANDLES      = 250         # Need more candles for EMA 200
SWING_WINDOW = 20

RSI_PERIOD   = 14
RSI_BUY      = 40
RSI_SELL     = 60
EMA_PERIOD   = 200

LOT_SIZE     = 0.01
RISK_PIPS    = 20
REWARD_RATIO = 2.0
CHECK_EVERY  = 60

FIB_LEVELS   = [0.236, 0.382, 0.500, 0.618]
FIB_TOLERANCE = 0.0010

JOURNAL_FILE = "trade_journal.xlsx"

# ─────────────────────────────────────────────
# SESSION SCHEDULE (WAT = GMT+1)
# ─────────────────────────────────────────────
SESSIONS = {
    "Tokyo":   {"start": 1,  "end": 10, "pairs": ["USDJPY", "USDCHF"]},
    "London":  {"start": 9,  "end": 18, "pairs": ["EURUSD", "GBPUSD"]},
    "Overlap": {"start": 14, "end": 18, "pairs": ["EURUSD", "GBPUSD", "USDJPY", "USDCHF"]},
}

# Track session announcements to avoid repeating every minute
_announced_sessions = set()


# ─────────────────────────────────────────────
# TELEGRAM NOTIFICATIONS
# ─────────────────────────────────────────────
def send_telegram(message):
    """Send a message to Telegram."""
    try:
        url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage"
        payload = {
            "chat_id": TELEGRAM_CHAT_ID,
            "text": message,
            "parse_mode": "HTML"
        }
        response = requests.post(url, data=payload, timeout=10)
        if response.status_code == 200:
            print("  📱 Telegram notification sent!")
        else:
            print(f"  ⚠️  Telegram error: {response.text}")
    except Exception as e:
        print(f"  ⚠️  Telegram failed: {e}")


# ─────────────────────────────────────────────
# EXCEL TRADE JOURNAL
# ─────────────────────────────────────────────
def setup_journal():
    """Create the Excel journal if it doesn't exist."""
    if os.path.exists(JOURNAL_FILE):
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "Trade Journal"

    # Headers
    headers = [
        "Date", "Time", "Pair", "Direction", "Entry Price",
        "Stop Loss", "Take Profit", "Lot Size",
        "RSI", "EMA 200", "Fib Level", "Status"
    ]

    header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions[cell.column_letter].width = 15

    wb.save(JOURNAL_FILE)
    print(f"  📊 Trade journal created: {JOURNAL_FILE}")


def log_trade(pair, direction, entry, sl, tp, rsi, ema, fib_level):
    """Log a trade to the Excel journal."""
    try:
        wb = load_workbook(JOURNAL_FILE)
        ws = wb["Trade Journal"]

        now = datetime.now()
        next_row = ws.max_row + 1

        # Row colors
        if direction == "BUY":
            fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
        else:
            fill = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")

        values = [
            now.strftime("%Y-%m-%d"),
            now.strftime("%H:%M:%S"),
            pair, direction,
            round(entry, 5), round(sl, 5), round(tp, 5),
            LOT_SIZE, round(rsi, 1), round(ema, 5),
            f"{fib_level*100:.1f}%", "OPEN"
        ]

        for col, value in enumerate(values, 1):
            cell = ws.cell(row=next_row, column=col, value=value)
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center")

        wb.save(JOURNAL_FILE)
        print(f"  📊 Trade logged to {JOURNAL_FILE}")

    except Exception as e:
        print(f"  ⚠️  Journal error: {e}")


# ─────────────────────────────────────────────
# SESSION DETECTION
# ─────────────────────────────────────────────
def get_active_session():
    """Return the current active session name and pairs to trade (WAT time)."""
    hour = datetime.now().hour  # Local WAT time

    # Dead hours — bot sleeps
    if hour >= 23 or hour < 1:
        return "Sleep", []

    # Overlap is most important — check first
    if 14 <= hour < 18:
        return "Overlap", SESSIONS["Overlap"]["pairs"]

    # London session
    if 9 <= hour < 18:
        return "London", SESSIONS["London"]["pairs"]

    # Tokyo session
    if 1 <= hour < 10:
        return "Tokyo", SESSIONS["Tokyo"]["pairs"]

    return "None", []


def announce_session(session_name, pairs):
    """Send a Telegram message when a new session starts."""
    global _announced_sessions

    # Reset announcements at midnight
    if datetime.now().hour == 0:
        _announced_sessions.clear()

    if session_name in _announced_sessions:
        return

    _announced_sessions.add(session_name)

    if session_name == "Sleep":
        msg = (
            f"😴 <b>Market Sleeping</b>\n"
            f"━━━━━━━━━━━━━━━━━━\n"
            f"🌙 Dead hours — bot is resting\n"
            f"⏰ Next session: Tokyo at 1:00 AM WAT\n"
            f"💤 No trades will be placed until then"
        )
    elif session_name == "Overlap":
        msg = (
            f"⚡ <b>OVERLAP SESSION OPEN!</b>\n"
            f"━━━━━━━━━━━━━━━━━━\n"
            f"🔥 Best trading time of the day!\n"
            f"📊 Trading ALL pairs:\n"
            f"   {', '.join(pairs)}\n"
            f"⏰ Active: 2:00 PM – 6:00 PM WAT"
        )
    else:
        session_times = {
            "Tokyo":  "1:00 AM – 10:00 AM WAT",
            "London": "9:00 AM – 6:00 PM WAT",
        }
        msg = (
            f"🟡 <b>{session_name} Session Open</b>\n"
            f"━━━━━━━━━━━━━━━━━━\n"
            f"📊 Trading: {', '.join(pairs)}\n"
            f"⏰ Active: {session_times.get(session_name, '')}"
        )

    print(f"  📢 {session_name} session announced")
    send_telegram(msg)


# ─────────────────────────────────────────────
# CONNECT TO METATRADER 5
# ─────────────────────────────────────────────
def connect():
    if not mt5.initialize():
        print("❌ MT5 failed to initialise. Is MetaTrader 5 open and logged in?")
        return False

    if MT5_LOGIN:
        authorized = mt5.login(MT5_LOGIN, password=MT5_PASSWORD, server=MT5_SERVER)
        if not authorized:
            print(f"❌ Login failed: {mt5.last_error()}")
            return False

    info = mt5.account_info()
    msg = (
        f"🤖 <b>Forex Bot v3 Started!</b>\n"
        f"━━━━━━━━━━━━━━━━━━\n"
        f"👤 Account: {info.login}\n"
        f"💰 Balance: ${info.balance:,.2f} {info.currency}\n"
        f"📊 Pairs: {', '.join(PAIRS)}\n"
        f"⏱ Timeframe: M15\n"
        f"✅ Strategy: Fib + RSI + EMA 200"
    )
    print(f"✅ Connected | Account: {info.login} | Balance: {info.balance} {info.currency}")
    send_telegram(msg)
    return True


# ─────────────────────────────────────────────
# FETCH CANDLE DATA
# ─────────────────────────────────────────────
def get_candles(pair, count=CANDLES):
    rates = mt5.copy_rates_from_pos(pair, TIMEFRAME, 0, count)
    if rates is None or len(rates) == 0:
        print(f"⚠️  No data for {pair}")
        return None
    df = pd.DataFrame(rates)
    df["time"] = pd.to_datetime(df["time"], unit="s")
    return df


# ─────────────────────────────────────────────
# INDICATORS
# ─────────────────────────────────────────────
def get_rsi(df):
    return RSIIndicator(close=df["close"], window=RSI_PERIOD).rsi().iloc[-1]


def get_ema200(df):
    return EMAIndicator(close=df["close"], window=EMA_PERIOD).ema_indicator().iloc[-1]


def get_swing_points(df, window=SWING_WINDOW):
    recent = df.tail(window)
    return recent["high"].max(), recent["low"].min()


def get_fib_levels(swing_high, swing_low):
    diff = swing_high - swing_low
    levels = {}
    for fib in FIB_LEVELS:
        levels[f"buy_{fib}"]  = swing_high - diff * fib
        levels[f"sell_{fib}"] = swing_low  + diff * fib
    return levels


def near_fib(price, fib_price, tolerance=FIB_TOLERANCE):
    return abs(price - fib_price) <= tolerance


# ─────────────────────────────────────────────
# PLACE TRADE
# ─────────────────────────────────────────────
def place_trade(pair, direction, rsi, ema, fib_level):
    tick = mt5.symbol_info_tick(pair)
    info = mt5.symbol_info(pair)

    if tick is None or info is None:
        print(f"⚠️  Could not get tick for {pair}")
        return

    pip = info.point * 10

    if direction == "BUY":
        price      = tick.ask
        sl         = price - RISK_PIPS * pip
        tp         = price + RISK_PIPS * pip * REWARD_RATIO
        order_type = mt5.ORDER_TYPE_BUY
        emoji      = "🟢"
    else:
        price      = tick.bid
        sl         = price + RISK_PIPS * pip
        tp         = price - RISK_PIPS * pip * REWARD_RATIO
        order_type = mt5.ORDER_TYPE_SELL
        emoji      = "🔴"

    request = {
        "action":       mt5.TRADE_ACTION_DEAL,
        "symbol":       pair,
        "volume":       LOT_SIZE,
        "type":         order_type,
        "price":        price,
        "sl":           round(sl, info.digits),
        "tp":           round(tp, info.digits),
        "deviation":    10,
        "magic":        20240101,
        "comment":      "FibRSI v2",
        "type_time":    mt5.ORDER_TIME_GTC,
        "type_filling": mt5.ORDER_FILLING_IOC,
    }

    result = mt5.order_send(request)

    if result.retcode == mt5.TRADE_RETCODE_DONE:
        print(f"  ✅ {direction} {pair} | Price: {price:.5f} | SL: {sl:.5f} | TP: {tp:.5f}")

        # Log to Excel
        log_trade(pair, direction, price, sl, tp, rsi, ema, fib_level)

        # Telegram notification
        msg = (
            f"{emoji} <b>TRADE OPENED</b>\n"
            f"━━━━━━━━━━━━━━━━━━\n"
            f"📌 Pair: <b>{pair}</b>\n"
            f"📈 Direction: <b>{direction}</b>\n"
            f"💵 Entry: {price:.5f}\n"
            f"🛑 Stop Loss: {round(sl, info.digits):.5f}\n"
            f"🎯 Take Profit: {round(tp, info.digits):.5f}\n"
            f"📊 RSI: {rsi:.1f}\n"
            f"📉 EMA 200: {ema:.5f}\n"
            f"🔢 Fib Level: {fib_level*100:.1f}%\n"
            f"🕐 Time: {datetime.now().strftime('%H:%M:%S')}"
        )
        send_telegram(msg)

    else:
        print(f"  ❌ Order failed for {pair}: {result.comment} (code {result.retcode})")
        send_telegram(f"❌ Order failed for {pair}: {result.comment}")


# ─────────────────────────────────────────────
# CHECK EXISTING TRADES
# ─────────────────────────────────────────────
def already_in_trade(pair):
    positions = mt5.positions_get(symbol=pair)
    return positions is not None and len(positions) > 0


# ─────────────────────────────────────────────
# ANALYSE ONE PAIR
# ─────────────────────────────────────────────
def analyse_pair(pair):
    df = get_candles(pair)
    if df is None:
        return

    current_price        = df["close"].iloc[-1]
    rsi_value            = get_rsi(df)
    ema200               = get_ema200(df)
    swing_high, swing_low = get_swing_points(df)
    fib_levels           = get_fib_levels(swing_high, swing_low)

    # Trend direction based on EMA 200
    trend = "UP" if current_price > ema200 else "DOWN"

    print(f"  {pair} | Price: {current_price:.5f} | RSI: {rsi_value:.1f} | "
          f"EMA200: {ema200:.5f} | Trend: {trend}")

    if already_in_trade(pair):
        print(f"  ⏭️  Already in trade on {pair}, skipping.")
        return

    # ── BUY: price above EMA200 (uptrend) + near fib + RSI not overbought
    if trend == "UP":
        for fib in FIB_LEVELS:
            fib_price = fib_levels[f"buy_{fib}"]
            if near_fib(current_price, fib_price) and rsi_value < RSI_BUY:
                print(f"  🟢 BUY signal | Fib {fib*100:.1f}% | RSI {rsi_value:.1f} | Trend: UP ✅")
                place_trade(pair, "BUY", rsi_value, ema200, fib)
                return

    # ── SELL: price below EMA200 (downtrend) + near fib + RSI not oversold
    if trend == "DOWN":
        for fib in FIB_LEVELS:
            fib_price = fib_levels[f"sell_{fib}"]
            if near_fib(current_price, fib_price) and rsi_value > RSI_SELL:
                print(f"  🔴 SELL signal | Fib {fib*100:.1f}% | RSI {rsi_value:.1f} | Trend: DOWN ✅")
                place_trade(pair, "SELL", rsi_value, ema200, fib)
                return

    print(f"  ⬜ No signal for {pair}")


# ─────────────────────────────────────────────
# MAIN LOOP
# ─────────────────────────────────────────────
def run():
    print("\n🤖 Forex Bot v3 — Fibonacci + RSI + EMA 200 + Sessions")
    print("=" * 55)
    print("⚠️  Make sure you are on a DEMO account!")
    print("🕐 Timezone: WAT (West Africa Time)")
    print("=" * 55)

    setup_journal()

    if not connect():
        return

    scan_count = 0

    while True:
        scan_count += 1
        now = datetime.now()
        now_str = now.strftime("%Y-%m-%d %H:%M:%S")

        # Get active session and pairs
        session_name, active_pairs = get_active_session()

        print(f"\n🕐 Scan #{scan_count} at {now_str}")
        print(f"📍 Session: {session_name} | Pairs: {active_pairs if active_pairs else 'None (sleeping)'}")
        print("-" * 55)

        # Announce session change via Telegram
        announce_session(session_name, active_pairs)

        # Sleep during dead hours
        if session_name == "Sleep" or not active_pairs:
            print("  😴 Dead hours — sleeping. Next check in 5 minutes.")
            time.sleep(300)
            continue

        # Scan only the session's active pairs
        for pair in active_pairs:
            try:
                analyse_pair(pair)
            except Exception as e:
                print(f"  ⚠️  Error on {pair}: {e}")

        # Hourly summary to Telegram
        if scan_count % 60 == 0:
            info = mt5.account_info()
            positions = mt5.positions_get()
            open_trades = len(positions) if positions else 0
            msg = (
                f"📊 <b>Hourly Summary</b>\n"
                f"━━━━━━━━━━━━━━━━━━\n"
                f"📍 Session: {session_name}\n"
                f"💰 Balance: ${info.balance:,.2f}\n"
                f"📈 Equity: ${info.equity:,.2f}\n"
                f"🔄 Open Trades: {open_trades}\n"
                f"🕐 Time: {now_str}"
            )
            send_telegram(msg)

        print(f"\n⏳ Next scan in {CHECK_EVERY} seconds...\n")
        time.sleep(CHECK_EVERY)


if __name__ == "__main__":
    run()
