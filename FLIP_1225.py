import os, time, datetime, logging, traceback, warnings
import pandas as pd, pytz, random, talib as ta, xlwings as xw
from   typing import Callable, Dict, List, Optional, Tuple
from   Dhan_Tradehull_V2 import Tradehull

dhan        = Tradehull("1100478465", xw.Book("C:/A4/dhan_at.xlsx").sheets[0]["A1"].value)
LOGPATH     = r"C:\A1\dhan_log.log"
os.makedirs(os.path.dirname(LOGPATH), exist_ok=True)
logging.basicConfig(filename=LOGPATH, level=logging.INFO, format="%(message)s", force=True)
warnings.filterwarnings("ignore")

INDIA_IST   = pytz.timezone("Asia/Kolkata")
ALGO_START  = datetime.time(9,20)
SQOFF_TIME  = datetime.time(15,15)
EXCHANGE, WATCHLIST = "NSE", ["FACT", "KALYANKJIL", "MRPL", "NLCINDIA", "PAYTM", "RVNL"]
# EXCHANGE, WATCHLIST = "NFO", ["NIFTY 16 DEC 25700 CALL", "NIFTY 16 DEC 25700 PUT"]
# EXCHANGE, WATCHLIST = "MCX", ["CRUDEOILM JAN FUT", "NATURALGASM JAN FUT", "SILVERMIC FEB FUT"] ##

CAPITAL     = 2000
MAX_FLIPS   = 5
QTY_MULT    = 1.3
MIN_ORB     = 0.002     # 0.2 %

API_CALL    = 0.0
API_FAIL    = 0
API_GAP     = 1.3

TIME_FRAME  = "5"
TICK_SIZE   = 1.0 if EXCHANGE == "MCX" else 0.1
ORD_PRODUCT = "MARGIN" if EXCHANGE == "MCX" else "MIS"

orderbook   = []
orb_dict    = {}
orb_break   = {s: False for s in WATCHLIST}
positions   = {s: {"qty": 0} for s in WATCHLIST}
flip_state  = {s: {"flips": 0, "side": None, "base_qty": None} for s in WATCHLIST}

def log(msg):
    full = f"flip__{datetime.datetime.now():%H:%M} | {msg}"
    logging.info(full); print(full)

def tick(price: float) -> float:
    return float(round(price / TICK_SIZE) * TICK_SIZE)

def api(func: Callable, *args, tries: int = 3, interval: float = 2.0, **kwargs):
    global API_CALL, API_FAIL
    for attempt in range(tries):
        now = time.monotonic()
        delay = API_GAP + (API_FAIL * 2)
        elapsed = now - API_CALL
        if elapsed < delay: time.sleep(delay - elapsed)
        try:
            result = func(*args, **kwargs)
            API_CALL = time.monotonic()
            API_FAIL = 0
            return result
        except Exception:
            API_FAIL = min(API_FAIL + 1, 5)
            backoff = min(interval * (2 ** attempt), 10)
            time.sleep(backoff + random.uniform(0, 0.3))
    return None

def get_ltp(symbols):
    res = api(dhan.get_ltp_data, symbols)
    return res if isinstance(res, dict) else {}

def get_atr(df, period=14):
    try:
        high, low, close = df["high"], df["low"], df["close"]
        value = ta.ATR(high, low, close, timeperiod=period).iloc[-1]
        return float(value) if pd.notna(value) else None
    except: return None

def get_pdhl(data, symbol):
    if data is None or data.empty:
        log(f"HISTORICAL_DATA_FAILED {symbol}")
        return None, None

    hiloc = data.iloc[-1]
    pd_high = tick(hiloc["high"])
    pd_low  = tick(hiloc["low"])
    return pd_high, pd_low

def entry_order(symbol: str, direction: str, quantity: int, pd_high: float, pd_low: float):
    try:
        if quantity <= 0: log(f"{symbol} | ENTRY_SKIPPED | qty<=0"); return None
        if direction not in ("BUY", "SELL"): log(f"{symbol} | INVALID_DIRECTION | {direction}"); return None

        current_qty = positions[symbol].get("qty", 0)
        target_qty = abs(quantity) if direction == "BUY" else -abs(quantity)
        if current_qty == target_qty: return None

        net_qty = target_qty - current_qty
        order_direction = "BUY" if net_qty > 0 else "SELL"
        order_qty = abs(net_qty)

        if order_direction == "BUY": limit_price = tick(pd_high * 1.01)
        else: limit_price = tick(pd_low * 0.99)
        order_id = api(dhan.order_placement, symbol, EXCHANGE, order_qty, limit_price, 0, "LIMIT", order_direction, ORD_PRODUCT)
        if not order_id: log(f"{symbol} | ORDER_FAIL | {order_direction} | qty {order_qty}"); return None

        positions[symbol]["qty"] = target_qty
        orderbook.append(order_id)
        log(f"{symbol} | {order_direction} | {order_qty} | pos={target_qty} | oid={order_id}")
        return order_id
    except Exception: log(f"{symbol} | ORDER_ERR | {traceback.format_exc()}"); return None

def square_off(symbol: str):
    try:
        current_qty = positions[symbol].get("qty", 0)
        if current_qty == 0: return
        direction = "SELL" if current_qty > 0 else "BUY"
        qty = abs(current_qty)
        log(f"{symbol} | SQ_OFF | qty={qty}")

        order_id = api(dhan.order_placement, symbol, EXCHANGE, qty, 0, 0, "MARKET", direction, ORD_PRODUCT)
        if not order_id: log(f"{symbol} | SQ_OFF_FAIL"); return

        positions[symbol]["qty"] = 0
        orb_break[symbol] = False
        log(f"{symbol} | SQ_OFF_OK | pos=0")
    except Exception: log(f"{symbol} | SQ_OFF_ERR | {traceback.format_exc()}")

def flip_position(symbol, ltp, pd_high, pd_low, base_qty):
    state = flip_state[symbol]
    if ltp > pd_high: desired  = "BUY"
    elif ltp < pd_low: desired = "SELL"
    else: return

    if desired == state["side"]: return
    if state["flips"] >= MAX_FLIPS: square_off(symbol); return
    if state["base_qty"] is None: state["base_qty"] = base_qty

    new_flip = state["flips"] + 1
    new_qty  = int(state["base_qty"] * (QTY_MULT ** new_flip))
    order_id = entry_order(symbol, desired, new_qty, pd_high, pd_low)
    if not order_id: return

    state["flips"]  = new_flip
    state["side"]   = desired
    log(f"{symbol} | FLIP | qty {new_qty}")

def market_analysis():
    now_ist = datetime.datetime.now(INDIA_IST).time()
    if now_ist < ALGO_START: return
    ltp_map = get_ltp(WATCHLIST)
    if not ltp_map: log("LTP_FAIL | bulk fetch"); return

    for symbol in WATCHLIST:
        try:
            if symbol not in orb_dict:
                try: chart = api(dhan.get_historical_data, tradingsymbol=symbol, exchange=EXCHANGE, timeframe=TIME_FRAME)
                except Exception as e: log(f"{symbol} | ORB_DATA_ERR | {e}"); continue

                pd_high, pd_low = get_pdhl(chart, symbol)
                if pd_high is None or pd_low is None: continue
                orb_dict[symbol] = (pd_high, pd_low)
                log(f"{symbol} | {int(pd_high - pd_low)} | {int(pd_low)}-{int(pd_high)}")

            pd_high, pd_low = orb_dict[symbol]
            raw_ltp = ltp_map.get(symbol)
            if raw_ltp is None: log(f"{symbol} | LTP_MISSING"); continue

            try: ltp = tick(raw_ltp)
            except Exception: log(f"{symbol} | LTP_ERR | raw={raw_ltp}"); continue
            if ltp <= 0: continue

            qty = max(1, int(CAPITAL / ltp))
            if not orb_break[symbol]:
                if ltp > pd_high:
                    order_id = entry_order(symbol, "BUY", qty, pd_high, pd_low)
                    if not order_id: continue
                    orb_break[symbol] = True
                    flip_state[symbol] = {"flips": 0, "side": "BUY", "base_qty": qty}
                    continue

                if ltp < pd_low:
                    order_id = entry_order(symbol, "SELL", qty, pd_high, pd_low)
                    if not order_id: continue
                    orb_break[symbol] = True
                    flip_state[symbol] = {"flips": 0, "side": "SELL", "base_qty": qty}
                    continue
            else: flip_position(symbol, ltp, pd_high, pd_low, flip_state[symbol]["base_qty"])
        except Exception: log(f"{symbol} | ANALYSIS_ERR | {traceback.format_exc()}")

if __name__ == "__main__":
    log(f"FLIP | {datetime.datetime.now():%Y_%m_%d} | {ALGO_START} hrs")
    while True:
        now = datetime.datetime.now(INDIA_IST).time()
        if now < ALGO_START: time.sleep(600); continue
        if now > SQOFF_TIME:
            for s in WATCHLIST: square_off(s)
            break

        start = time.monotonic()
        market_analysis()
        elapsed = time.monotonic() - start
        time.sleep(max(0.0, len(WATCHLIST) - elapsed))
