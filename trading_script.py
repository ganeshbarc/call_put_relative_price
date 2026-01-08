import os, time, datetime, logging, traceback, warnings
import pytz, random, xlwings as xw
from   typing import Callable, Dict, List, Optional, Tuple
from   Dhan_Tradehull_V2 import Tradehull

dhan        = Tradehull("1100478465", xw.Book("C:/A4/dhan_at.xlsx").sheets[0]["A2"].value)
LOGPATH     = r"C:\A2\dhan_log.log"
os.makedirs(os.path.dirname(LOGPATH), exist_ok=True)
logging.basicConfig(filename=LOGPATH, level=logging.INFO, format="%(message)s", force=True)
warnings.filterwarnings("ignore")

INDIA_IST   = pytz.timezone("Asia/Kolkata")
ALGO_START  = datetime.time(9,15)
SQOFF_TIME  = datetime.time(22,15)

# EXCHANGE, WATCHLIST = "NSE", ["FACT", "KALYANKJIL", "MRPL", "NLCINDIA", "RVNL"]
EXCHANGE, WATCHLIST = "MCX", ["CRUDEOILM JAN FUT"]

MANUAL_PDHL = {
    "CRUDEOILM JAN FUT"     : (5040,    5151),
    "NATURALGASM JAN FUT"   : (309,     324),
    "SILVERMIC FEB FUT"     : (248328,  261444)}

TRENDMODE   = "NORMAL"      ## REVERSE
CAPITAL     = 2000
MAX_FLIP    = 5
QTY_MULT    = 1.3

API_CALL    = 0.0
API_FAIL    = 0
API_GAP     = 1.3

TICKSIZE    = 1.0 if EXCHANGE == "MCX" else 0.1
PRODUCT     = "MARGIN" if EXCHANGE == "MCX" else "MIS"

orderbook   = []
pd_dict     = {}
pd_break    = {s: False for s in WATCHLIST}
positions   = {s: {"qty": 0, "entry_price": 0, "sl_price": 0, "tgt_price": 0, "tsl_price": 0} for s in WATCHLIST}
flip_state  = {s: {"flips": 0, "side": None, "base_qty": None} for s in WATCHLIST}

def log(msg):
    full = f"pdf__{datetime.datetime.now():%H:%M} | {msg}"
    logging.info(full); print(full)

def tick(price: float) -> float:
    return float(round(price / TICKSIZE) * TICKSIZE)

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

def get_pdhl():
    for symbol in WATCHLIST:
        if symbol in pd_dict: continue

        if symbol in MANUAL_PDHL:
            pd_low, pd_high = MANUAL_PDHL[symbol]
            pd_dict[symbol] = (tick(pd_high), tick(pd_low))
            log(f"{symbol} | {pd_low}-{pd_high}")
            continue

        data = dhan.get_historical_data(symbol, EXCHANGE, "DAY")
        if data is None or data.empty: log(f"HIST_DATA_FAILED {symbol}"); continue

        hiloc = data.iloc[-1]
        pd_high = tick(hiloc["high"])
        pd_low  = tick(hiloc["low"])

        pd_dict[symbol] = (pd_high, pd_low)
        log(f"{symbol} | {pd_low}-{pd_high}")

def entry_order(symbol: str, direction: str, quantity: int, pd_high: float, pd_low: float, entry_price_approx: float):
    try:
        if quantity <= 0: log(f"{symbol} | ENTRY_SKIPPED | qty<=0"); return None
        if direction not in ("BUY", "SELL"): log(f"{symbol} | INVALID_DIRECTION | {direction}"); return None

        current_qty = positions[symbol].get("qty", 0)
        target_qty = abs(quantity) if direction == "BUY" else -abs(quantity)
        if current_qty == target_qty: return None

        net_qty = target_qty - current_qty
        trans_type = "BUY" if net_qty > 0 else "SELL"
        order_qty = abs(net_qty)

        if trans_type == "BUY": limit_price = tick(pd_high * 1.01)
        else: limit_price = tick(pd_low * 0.99)
        order_id = api(dhan.order_placement, symbol, EXCHANGE, order_qty, limit_price, 0, "LIMIT", trans_type, PRODUCT)
        if not order_id: log(f"{symbol} | ORDER_FAIL | {trans_type} | qty {order_qty}"); return None

        if direction == "BUY":
            sl_price = tick(entry_price_approx * 0.99)
            tgt_price = tick(entry_price_approx * 1.02)
            tsl_price = tick(entry_price_approx * (1 - 0.005))
        else:
            sl_price = tick(entry_price_approx * 1.01)
            tgt_price = tick(entry_price_approx * 0.98)
            tsl_price = tick(entry_price_approx * (1 + 0.005))

        positions[symbol].update({
            "qty": target_qty,
            "entry_price": entry_price_approx,
            "sl_price": sl_price,
            "tgt_price": tgt_price,
            "tsl_price": tsl_price
        })
        orderbook.append(order_id)
        log(f"{symbol} | {trans_type} | {order_qty} | pos={target_qty} | oid={order_id}")
        log(f"{symbol} | ENTRY {entry_price_approx} | SL {sl_price} | TGT {tgt_price}")
        return order_id
    except Exception: log(f"{symbol} | ORDER_ERR | {traceback.format_exc()}"); return None

def square_off(symbol: str):
    try:
        current_qty = positions[symbol].get("qty", 0)
        if current_qty == 0: return
        direction = "SELL" if current_qty > 0 else "BUY"
        qty = abs(current_qty)
        log(f"{symbol} | SQ_OFF | qty={qty}")

        order_id = api(dhan.order_placement, symbol, EXCHANGE, qty, 0, 0, "MARKET", direction, PRODUCT)
        if not order_id: log(f"{symbol} | SQ_OFF_FAIL"); return

        positions[symbol] = {"qty": 0, "entry_price": 0, "sl_price": 0, "tgt_price": 0, "tsl_price": 0}
        pd_break[symbol] = False
        log(f"{symbol} | SQOFF_OK | pos=0")
    except Exception: log(f"{symbol} | SQOFF_ERR | {traceback.format_exc()}")

def flip_position(symbol, ltp, pd_high, pd_low, base_qty):
    state = flip_state[symbol]
    if ltp > pd_high: desired  = "SELL"
    elif ltp < pd_low: desired = "BUY"
    else: return

    if desired == state["side"]: return
    if state["flips"] >= MAX_FLIP: square_off(symbol); return
    if state["base_qty"] is None: state["base_qty"] = base_qty

    new_flip = state["flips"] + 1
    new_qty  = int(state["base_qty"] * (QTY_MULT ** new_flip))
    order_id = entry_order(symbol, desired, new_qty, pd_high, pd_low, ltp)
    if not order_id: return

    state["flips"]  = new_flip
    state["side"]   = desired
    log(f"{symbol} | FLIP | qty {new_qty}")

def manage_position(symbol: str, ltp: float):
    pos = positions[symbol]
    qty = pos["qty"]
    if qty == 0: return

    sl = pos["sl_price"]
    tgt = pos["tgt_price"]
    tsl = pos["tsl_price"]

    if qty > 0:  # Long position
        if ltp <= sl:
            log(f"{symbol} | SL_HIT | {sl}")
            square_off(symbol)
            return
        if ltp >= tgt:
            log(f"{symbol} | TGT_HIT | {tgt}")
            square_off(symbol)
            return

        new_tsl = tick(ltp * (1 - 0.005))
        if new_tsl > tsl:
            pos["tsl_price"] = new_tsl
            log(f"{symbol} | TSL_UPDATE | {new_tsl}")

        if ltp <= tsl:
            log(f"{symbol} | TSL_HIT | {tsl}")
            square_off(symbol)
            return

    elif qty < 0:  # Short position
        if ltp >= sl:
            log(f"{symbol} | SL_HIT | {sl}")
            square_off(symbol)
            return
        if ltp <= tgt:
            log(f"{symbol} | TGT_HIT | {tgt}")
            square_off(symbol)
            return

        new_tsl = tick(ltp * (1 + 0.005))
        if new_tsl < tsl:
            pos["tsl_price"] = new_tsl
            log(f"{symbol} | TSL_UPDATE | {new_tsl}")

        if ltp >= tsl:
            log(f"{symbol} | TSL_HIT | {tsl}")
            square_off(symbol)
            return

def market_analysis():
    if datetime.datetime.now(INDIA_IST).time() < ALGO_START: return

    get_pdhl()
    ltp_map = get_ltp(WATCHLIST)
    if not ltp_map: log("LTP_FAIL"); return

    for symbol in WATCHLIST:
        try:
            if symbol not in pd_dict: continue
            pd_high, pd_low = pd_dict[symbol]

            ltp = tick(ltp_map.get(symbol, 0))
            if ltp <= 0: continue
            qty = max(1, int(CAPITAL / ltp))

            if positions[symbol]["qty"] != 0:
                flip_position(symbol, ltp, pd_high, pd_low, flip_state[symbol]["base_qty"])
                manage_position(symbol, ltp)

            elif not pd_break[symbol]:
                if ltp > pd_high:
                    direction = "SELL" if TRENDMODE == "NORMAL" else "BUY"
                    order_id = entry_order(symbol, direction, qty, pd_high, pd_low, ltp)
                    if not order_id: continue
                    pd_break[symbol] = True
                    flip_state[symbol] = {"flips": 0, "side": "BUY" if direction == "SELL" else "SELL", "base_qty": qty}
                    continue

                if ltp < pd_low:
                    direction = "BUY" if TRENDMODE == "NORMAL" else "SELL"
                    order_id = entry_order(symbol, direction, qty, pd_high, pd_low, ltp)
                    if not order_id: continue
                    pd_break[symbol] = True
                    flip_state[symbol] = {"flips": 0, "side": "SELL" if direction == "BUY" else "BUY", "base_qty": qty}
                    continue
        except Exception: log(f"{symbol} | ANALYSIS_ERR | {traceback.format_exc()}")

if __name__ == "__main__":
    log(f"{datetime.datetime.now():%Y_%m_%d} | {ALGO_START} hrs")
    while True:
        now = datetime.datetime.now(INDIA_IST).time()
        if now < ALGO_START: time.sleep(600); continue
        if now > SQOFF_TIME:
            for s in WATCHLIST: square_off(s)
            break

        market_analysis()
        time.sleep(len(WATCHLIST))