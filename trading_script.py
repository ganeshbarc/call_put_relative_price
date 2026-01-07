import time, datetime, logging, os, traceback, warnings
import pandas as pd, pytz, random, xlwings as xw
from   typing import Callable
from   Dhan_Tradehull_V2 import Tradehull

dhan    = Tradehull("1100478465", xw.Book("C:/A4/dhan_at.xlsx").sheets[0]["A2"].value)
LOGPATH = r"C:\A2\dhan_log.log"
os.makedirs(os.path.dirname(LOGPATH), exist_ok=True)
logging.basicConfig(filename=LOGPATH, level=logging.INFO, format="%(message)s", force=True)
warnings.filterwarnings("ignore")

INDIA_IST   = pytz.timezone("Asia/Kolkata")
ALGO_START  = datetime.time(9,15)
SQUARE_OFF  = datetime.time(15,15)
# EXCHANGE, WATCHLIST = "NSE", ["FACT", "KALYANKJIL", "MRPL", "NLCINDIA", "PAYTM", "RVNL"]
EXCHANGE, WATCHLIST = "MCX", ["CRUDEOILM JAN FUT"]

MANUAL_PDL = {
    "CRUDEOILM JAN FUT"     : (5206,    5315),
    "NATURALGASM JAN FUT"   : (302,     318),
    "SILVERMIC FEB FUT"     : (248890,  261061)}

CAPITAL     = 2000
MAX_FLIPS   = 5
QTY_MULT    = 1.3
API_CALL    = 0.0
API_FAIL    = 0
API_GAP     = 1.3
TICK_SIZE   = 1.0 if EXCHANGE == "MCX" else 0.1
ORD_PRODUCT = "MARGIN" if EXCHANGE == "MCX" else "MIS"

orderbook   = []
pdl_dict    = {}
pdl_break   = {s: False for s in WATCHLIST}
positions   = {s: {"qty": 0, "entry_price": 0, "sl_price": 0, "tgt_price": 0, "trail_activated": False} for s in WATCHLIST}
flip_state  = {s: {"flips": 0, "side": None, "base_qty": None} for s in WATCHLIST}


def log(msg):
    full = f"pdf__{datetime.datetime.now():%H:%M} | {msg}"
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
    ltp_map = {}
    if isinstance(res, dict):
        for s in symbols:
            v = res.get(s)
            if isinstance(v, dict): ltp_map[s] = v.get("ltp", 0)
            elif isinstance(v, (int, float)): ltp_map[s] = float(v)
            else: ltp_map[s] = 0
    elif isinstance(res, (int, float)) and len(symbols) == 1: ltp_map[symbols[0]] = float(res)
    return ltp_map


def get_pdl():
    for symbol in WATCHLIST:
        if symbol in pdl_dict: continue
## manual PDHL --------------------------------------
        if symbol in MANUAL_PDL:
            pd_low, pd_high = MANUAL_PDL[symbol]
            pdl_dict[symbol] = (tick(pd_high), tick(pd_low))
            log(f"{symbol} | MANUAL_PDHL {pd_low}-{pd_high}")
            continue
## manual PDHL --------------------------------------
        data = api(dhan.get_historical_data, symbol, EXCHANGE, "DAY")
        if data is None or data.empty: log(f"HIST_DATA_FAILED {symbol}"); continue

        hiloc = data.iloc[-1]
        pd_high = tick(hiloc["high"])
        pd_low  = tick(hiloc["low"])

        pdl_dict[symbol] = (pd_high, pd_low)
        log(f"{symbol} | AUTO_PDHL {pd_low}-{pd_high}")


def set_trade_params(symbol, entry_price):
    pos = positions[symbol]
    direction = "BUY" if pos["qty"] > 0 else "SELL"
    if direction == "BUY":
        pos["sl_price"] = tick(entry_price * 0.99)
        pos["tgt_price"] = tick(entry_price * 1.02)
    else:  # SELL
        pos["sl_price"] = tick(entry_price * 1.01)
        pos["tgt_price"] = tick(entry_price * 0.98)
    pos["entry_price"] = entry_price
    log(f"{symbol} | PARAMS | entry={entry_price} sl={pos['sl_price']} tgt={pos['tgt_price']}")


def manage_active_trade(symbol, ltp):
    pos = positions[symbol]
    if pos["qty"] == 0: return

    direction = "BUY" if pos["qty"] > 0 else "SELL"

    # Check for SL hit
    if (direction == "BUY" and ltp <= pos["sl_price"]) or \
       (direction == "SELL" and ltp >= pos["sl_price"]):
        log(f"{symbol} | SL_HIT | ltp={ltp} sl={pos['sl_price']}")
        square_off(symbol)
        return

    # Check for TGT hit and activate trailing
    if not pos["trail_activated"]:
        if (direction == "BUY" and ltp >= pos["tgt_price"]) or \
           (direction == "SELL" and ltp <= pos["tgt_price"]):
            pos["trail_activated"] = True
            log(f"{symbol} | TGT_HIT | TRAIL_ON | ltp={ltp} tgt={pos['tgt_price']}")

    # Manage trailing SL
    if pos["trail_activated"]:
        if direction == "BUY":
            new_sl = tick(ltp * (1 - 0.005))  # 0.5% trailing
            if new_sl > pos["sl_price"]:
                pos["sl_price"] = new_sl
                log(f"{symbol} | TRAIL_SL | new_sl={new_sl}")
        else:  # SELL
            new_sl = tick(ltp * (1 + 0.005))  # 0.5% trailing
            if new_sl < pos["sl_price"]:
                pos["sl_price"] = new_sl
                log(f"{symbol} | TRAIL_SL | new_sl={new_sl}")


def entry_order(symbol: str, direction: str, quantity: int, pd_high: float, pd_low: float, entry_price: float):
    try:
        if quantity <= 0: log(f"{symbol} | ENTRY_SKIPPED | qty<=0"); return None
        if direction not in ("BUY", "SELL"): log(f"{symbol} | INVALID_DIRECTION | {direction}"); return None

        current_qty = positions[symbol].get("qty", 0)
        target_qty = abs(quantity) if direction == "BUY" else -abs(quantity)
        if current_qty == target_qty: return None

        net_qty = target_qty - current_qty
        order_direction = "BUY" if net_qty > 0 else "SELL"
        order_qty = abs(net_qty)

        # if order_direction == "BUY": limit_price = tick(pd_high * 1.01)
        # else: limit_price = tick(pd_low * 0.99)
        limit_price = tick(pd_high * 1.01) if order_direction == "BUY" else tick(pd_low * 0.99)
        order_id = api(dhan.order_placement, symbol, EXCHANGE, order_qty, limit_price, 0, "LIMIT", order_direction, ORD_PRODUCT)
        if not order_id: log(f"{symbol} | ORDER_FAIL | {order_direction} | qty {order_qty}"); return None

        positions[symbol]["qty"] = target_qty
        set_trade_params(symbol, entry_price)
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

        positions[symbol] = {"qty": 0, "entry_price": 0, "sl_price": 0, "tgt_price": 0, "trail_activated": False}
        pdl_break[symbol] = False
        flip_state[symbol] = {"flips": 0, "side": None, "base_qty": None}
        log(f"{symbol} | SQ_OFF_OK | pos=0")
    except Exception: log(f"{symbol} | SQ_OFF_ERR | {traceback.format_exc()}")


def flip_position(symbol, ltp, pd_high, pd_low, base_qty):
    state = flip_state[symbol]
    if ltp > pd_high: desired  = "SELL"
    elif ltp < pd_low: desired = "BUY"
    else: return

    if desired == state["side"]: return
    if state["flips"] >= MAX_FLIPS:
        square_off(symbol)
        return

    if state["base_qty"] is None: state["base_qty"] = base_qty
    new_flip = state["flips"] + 1
    # new_qty  = int(state["base_qty"] * (QTY_MULT ** new_flip))            ## Instant martingale
    new_qty  = int(state["base_qty"] * (QTY_MULT ** (new_flip - 1)))        ## Delayed martingale

    order_id = entry_order(symbol, desired, new_qty, pd_high, pd_low, ltp)
    if not order_id: return

    state["flips"]  = new_flip
    state["side"]   = desired
    log(f"{symbol} | FLIP | qty {new_qty}")


def market_analysis():
    if datetime.datetime.now(INDIA_IST).time() < ALGO_START: return
    get_pdl()
    ltp_map = get_ltp(WATCHLIST)
    if not ltp_map: log("LTP_FAIL"); return

    for symbol in WATCHLIST:
        try:
            if symbol not in pdl_dict: continue
            pd_high, pd_low = pdl_dict[symbol]

            ltp = tick(ltp_map.get(symbol, 0))
            if ltp <= 0: continue

            if positions[symbol]["qty"] != 0:
                manage_active_trade(symbol, ltp)
                if positions[symbol]["qty"] == 0: continue # Position might have been squared off

            qty = max(1, int(CAPITAL / ltp))

            if not pdl_break[symbol]:
                if ltp > pd_high:
                    order_id = entry_order(symbol, "SELL", qty, pd_high, pd_low, ltp)
                    if not order_id: continue
                    pdl_break[symbol] = True
                    flip_state[symbol] = {"flips": 0, "side": "BUY", "base_qty": qty}
                    continue

                if ltp < pd_low:
                    order_id = entry_order(symbol, "BUY", qty, pd_high, pd_low, ltp)
                    if not order_id: continue
                    pdl_break[symbol] = True
                    flip_state[symbol] = {"flips": 0, "side": "SELL", "base_qty": qty}
                    continue
            else: flip_position(symbol, ltp, pd_high, pd_low, flip_state[symbol]["base_qty"])
        except Exception: log(f"{symbol} | ANALYSIS_ERR | {traceback.format_exc()}")

if __name__ == "__main__":
    log(f"FLIP | {datetime.datetime.now():%Y_%m_%d} | {ALGO_START} hrs")
    while True:
        now = datetime.datetime.now(INDIA_IST).time()
        if now < ALGO_START: time.sleep(60); continue
        if now > SQUARE_OFF:
            for s in WATCHLIST: square_off(s)
            break

        start = time.monotonic()
        market_analysis()
        elapsed = time.monotonic() - start
        time.sleep(max(0.0, len(WATCHLIST) - elapsed))
