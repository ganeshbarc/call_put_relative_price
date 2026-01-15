from Dhan_Tradehull_V2 import Tradehull
from dataclasses import dataclass
from typing import Callable
import time, datetime, logging, os, pytz, random, xlwings as xw, warnings

dhan    = Tradehull('1100478465', xw.Book('C:/A4/dhan_at.xlsx').sheets[0]['A2'].value)

LOGPATH = r"C:\A2\dhan_log.log"
os.makedirs(os.path.dirname(LOGPATH), exist_ok=True)
logging.basicConfig(filename=LOGPATH, level=logging.INFO, format='%(message)s', force=True)
warnings.filterwarnings('ignore')

EXCHANGE, WATCHLIST = 'NSE', ["HINDPETRO", "HINDZINC", "IGL", "IREDA", "IRFC"]#, "JSWENERGY", "JSWINFRA", "KPITTECH", "LTF", "MAXHEALTH", "MOTHERSON"]
# EXCHANGE, WATCHLIST = "MCX", ["CRUDEOILM FEB FUT"]
MANUAL_PDHL = {#            pd_high, pd_low
    "CRUDEOILM FEB FUT"   : (5555,   5400),
    "NATURALGASM JAN FUT" : (315,    300),
    "SILVERMIC FEB FUT"   : (281181, 267800)}

TREND_MODE     = "mean_reversal"  # "trend_following" | "mean_reversal"

TREND_FOLLOW = 0.01
MEAN_REVERSE = 0.03

PARAMS = {
    "trend_following": {
        "QTY": [9, 3, 2, 1],
        "BUY": {1:1, 2:1.03, 3:1.055, 4:1.115},
        "SEL": {1:1, 2:0.97, 3:0.945, 4:0.885}},

    "mean_reversal": {
        "QTY": [1, 2, 3, 9],
        "BUY": {1:1, 2:0.97, 3:0.945, 4:0.885},
        "SEL": {1:1, 2:1.03, 3:1.055, 4:1.115}}}

API_CALL, API_FAIL, API_GAP = 0.0, 0, 1.3
CAPITAL, STOPLOSS_PCT = 1000, 0.011
TRIGGER_PCT, TRAIL_PCT = 0.01, 0.01

TICKSIZE    = 1.0 if EXCHANGE == "MCX" else 0.1
PRODUCT     = "MARGIN" if EXCHANGE == "MCX" else "MIS"

INDIA_IST   = pytz.timezone("Asia/Kolkata")
START_TIME  = datetime.time(9,15)
SQOFF_TIME  = datetime.time(23,15) if EXCHANGE == "MCX" else datetime.time(15,15)

symbol_strategy = {}
entry_level = {}
live_trades = {symbol: [] for symbol in WATCHLIST}
order_count = {symbol: {'buy': [0] * 4, 'sell': [0] * 4} for symbol in WATCHLIST}
traded_lvls = {symbol: {'buy': [False] * 4, 'sell': [False] * 4} for symbol in WATCHLIST}
pending_entry = {symbol: {'buy': [False]*4, 'sell': [False] * 4} for symbol in WATCHLIST}

@dataclass
class Order:
    symbol          : str
    entry_type      : str
    qty             : int
    entry_price     : float = 0.0
    stoploss_price  : float = 0.0
    trigger_price   : float = 0.0
    sl_orderid      : int   = None
    level_idx       : int   = 0
    position_new    : bool  = True
    position_closed : bool  = False
    trail_start     : bool  = False

def ist() -> datetime.datetime:
    return datetime.datetime.now(tz=INDIA_IST)

def log(msg):
    print(log := f"pda__{(ts := ist()):%H:%M}  {msg}")
    logging.info(log)

def tick(price):
    return max(round(round(price / TICKSIZE) * TICKSIZE, 2), TICKSIZE)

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

def strategy_selection(pdhl_pct):
    if TREND_MODE in ("trend_following", "mean_reversal"): return TREND_MODE, True
    if pdhl_pct is None or pdhl_pct < TREND_FOLLOW: return "trend_following", True
    if pdhl_pct <= MEAN_REVERSE: return "no_trading", False
    return "mean_reversal", True

def get_pdhl():
    for symbol in WATCHLIST:
        if symbol in entry_level: continue
        # ---------- MANUAL PDHL ----------
        if symbol in MANUAL_PDHL:
            pd_high, pd_low = MANUAL_PDHL[symbol]
            pdhl_pct = (pd_high - pd_low) / pd_low

            strategy, tradable = strategy_selection(pdhl_pct)
            symbol_strategy[symbol] = strategy
            if not tradable: log(f"{symbol} | NO_TRADING"); continue

            params = PARAMS[strategy]
            if strategy == "trend_following":
                entry_level[symbol] = {
                    **{f"buy_{i}":  tick(pd_high * params["BUY"][i]) for i in range(1, 5)},
                    **{f"sell_{i}": tick(pd_low  * params["SEL"][i]) for i in range(1, 5)}}
            elif strategy == "mean_reversal":
                entry_level[symbol] = {
                    **{f"sell_{i}": tick(pd_high * params["SEL"][i]) for i in range(1, 5)},
                    **{f"buy_{i}":  tick(pd_low  * params["BUY"][i]) for i in range(1, 5)}}

            log(f"{symbol} | PDHL_PCT={pdhl_pct:.4f} | {strategy}")
            continue
        # ---------- AUTO PDHL ----------
        data = api(dhan.get_historical_data, symbol, EXCHANGE, 'DAY')
        if data is None or data.empty: log(f"HIST_DATA_FAILED {symbol}"); continue

        hiloc = data.iloc[-1]

        pd_high  = hiloc['high']
        pd_low   = hiloc['low']
        pdhl_pct = (pd_high - pd_low) / pd_low

        strategy, tradable = strategy_selection(pdhl_pct)
        symbol_strategy[symbol] = strategy
        if not tradable: log(f"{symbol} | NO_TRADING"); continue


        params = PARAMS[strategy]
        if strategy == "trend_following":
            entry_level[symbol] = {
                **{f"buy_{i}":  tick(pd_high * params["BUY"][i]) for i in range(1, 5)},
                **{f"sell_{i}": tick(pd_low  * params["SEL"][i]) for i in range(1, 5)}}

        elif strategy == "mean_reversal":
            entry_level[symbol] = {
                **{f"sell_{i}": tick(pd_high * params["SEL"][i]) for i in range(1, 5)},
                **{f"buy_{i}":  tick(pd_low  * params["BUY"][i]) for i in range(1, 5)}}

        log(f"{symbol} | PDHL_PCT={pdhl_pct:.4f} | {strategy}")

def order_size(symbol, ltp):
    qty = max(1, int(CAPITAL / ltp))
    for i in reversed(range(4)):
        level = i + 1

        strategy = symbol_strategy.get(symbol)
        if strategy not in ("trend_following", "mean_reversal"): return None, 0, None

        if strategy == "trend_following":
            if ltp >= entry_level[symbol].get(f"buy_{level}", 1e18):
                if not traded_lvls[symbol]['buy'][i] and order_count[symbol]['buy'][i] == 0:
                    return 'BUY', qty * PARAMS[strategy]["QTY"][i], level

            if ltp <= entry_level[symbol].get(f"sell_{level}", 0):
                if not traded_lvls[symbol]['sell'][i] and order_count[symbol]['sell'][i] == 0:
                    return 'SELL', qty * PARAMS[strategy]["QTY"][i], level

        elif strategy == "mean_reversal":
            if ltp <= entry_level[symbol].get(f"buy_{level}", 0):
                if not traded_lvls[symbol]['buy'][i] and order_count[symbol]['buy'][i] == 0:
                    return 'BUY', qty * PARAMS[strategy]["QTY"][i], level

            if ltp >= entry_level[symbol].get(f"sell_{level}", 1e18):
                if not traded_lvls[symbol]['sell'][i] and order_count[symbol]['sell'][i] == 0:
                    return 'SELL', qty * PARAMS[strategy]["QTY"][i], level
    return None, 0, None

def entry_order(symbol, entry_type, qty, limit_price):
    try:
        order_id = api(dhan.order_placement, symbol, EXCHANGE, qty, limit_price, 0, 'LIMIT', entry_type, PRODUCT)
        log(f"{symbol}  |  {entry_type} OrderID {order_id}"); time.sleep(3)
        return order_id
    except Exception as e: log(f"ENTRY_ORDER_FAILED  |  {e}"); return None

def stop_order(symbol, entry_type, qty, stop_price):
    try:
        exit_side = 'SELL' if entry_type == 'BUY' else 'BUY'
        sl_orderid = api(dhan.order_placement, symbol, EXCHANGE, qty, 0, stop_price, 'STOPMARKET', exit_side, PRODUCT)
        return sl_orderid
    except Exception as e: log(f"STOPLOSS_ORDER_FAILED  |  {e}"); return None

def stop_trailing(order, ltp):
    if not order.trail_start:
        if (order.entry_type == 'BUY' and ltp >= order.trigger_price) or (order.entry_type == 'SELL' and ltp <= order.trigger_price):
            order.trail_start = True
            log(f"TRAIL_ACTIVATED  |  {order.symbol} Level_{order.level_idx} at {ltp}")

    if order.trail_start:
        new_sl = tick(ltp * (1 - TRAIL_PCT if order.entry_type == 'BUY' else 1 + TRAIL_PCT))
        if (order.entry_type == 'BUY' and new_sl > order.stoploss_price) or (order.entry_type == 'SELL' and new_sl < order.stoploss_price):
            order.stoploss_price = new_sl
            return True
    return False

def position_control(symbol: str, ltp: float):
    if symbol not in live_trades: return
    for order in live_trades[symbol][:]:
        if not order.position_new: continue

        if stop_trailing(order, ltp):
            api(dhan.cancel_order, order.sl_orderid); time.sleep(5)
            order.sl_orderid = stop_order(order.symbol, order.entry_type, order.qty, order.stoploss_price)

        if ((order.entry_type == 'BUY' and ltp <= order.stoploss_price) or
            (order.entry_type == 'SELL' and ltp >= order.stoploss_price)):
            log(f"STOPLOSS_TRIGGERED  |  {order.symbol}  Level_{order.level_idx} {order.qty} at {order.entry_price}")

            if api(dhan.get_order_status, order.sl_orderid) not in ['TRADED']:
                api(dhan.cancel_order, order.sl_orderid)
                exit_side = 'SELL' if order.entry_type == 'BUY' else 'BUY'
                api(dhan.order_placement, order.symbol, EXCHANGE, order.qty, 0, 0, 'MARKET', exit_side, PRODUCT)

            order.position_new = False
            order.position_closed = True
            level_index = order.level_idx - 1
            direction = 'buy' if order.entry_type == 'BUY' else 'sell'
            order_count[order.symbol][direction][level_index] = 1
            live_trades[symbol].remove(order)

def order_status(order_id, max_attempts=10, wait_interval=3):
    for attempt in range(max_attempts):
        try:
            status = api(dhan.get_order_status, order_id)
            executed_price = api(dhan.get_executed_price, order_id) or 0.0
            if status == 'TRADED' and executed_price > 0: return True, executed_price
            elif status in ['CANCELLED', 'REJECTED', 'EXPIRED']: return False, 0.0
        except Exception as e: log(f"ORDER_CHECK_FAILED: {e}")
        time.sleep(wait_interval)
    return False, 0.0

def main():
    log(f"PD_AUTO | {ist():%Y_%m_%d} | {START_TIME} hrs")
    get_pdhl()

    while True:
        try:
            now = ist().time()
            if now < START_TIME: time.sleep(180); continue
            if now > SQOFF_TIME: api(dhan.cancel_all_orders()); log("ALGO_STOPPED"); break

            time.sleep(API_GAP)
            all_ltp = get_ltp(WATCHLIST)

            for symbol in WATCHLIST:
                if symbol not in entry_level: continue

                ltp = all_ltp.get(symbol)
                if not ltp: log(f"LTP_DATA_FAILED {symbol}"); continue

                if symbol in live_trades and live_trades[symbol]:
                    position_control(symbol, ltp)

                entry_type, trade_qty, level_idx = order_size(symbol, ltp)
                if entry_type is None or level_idx is None: continue

                dir_key = 'buy' if entry_type == 'BUY' else 'sell'
                lvl_idx = level_idx - 1
                if pending_entry[symbol][dir_key][lvl_idx]: continue

                limit_price = entry_level[symbol][f"buy_{level_idx}" if entry_type == "BUY" else f"sell_{level_idx}"]

                entry_orderid = entry_order(symbol, entry_type, trade_qty, limit_price)
                if not entry_orderid: continue
                pending_entry[symbol][dir_key][lvl_idx] = True

                filled, entry_price = order_status(entry_orderid)
                if not filled or entry_price <= 0:
                    pending_entry[symbol][dir_key][lvl_idx] = False
                    log(f"ENTRY_FAILED  |  {symbol}  |  OrderID {entry_orderid}")
                    time.sleep(5)
                    continue

                traded_lvls[symbol][dir_key][lvl_idx] = True
                stoploss_price = tick(entry_price * (1 - STOPLOSS_PCT) if entry_type == 'BUY' else entry_price * (1 + STOPLOSS_PCT))
                trigger_price  = tick(entry_price * (1 + TRIGGER_PCT)  if entry_type == 'BUY' else entry_price * (1 - TRIGGER_PCT))

                sl_orderid = stop_order(symbol, entry_type, trade_qty, stoploss_price)
                if not sl_orderid:
                    log(f"STOPLOSS_ORDER_FAILED | {symbol} | Level_{level_idx} - EXITING POSITION")
                    exit_side = 'SELL' if entry_type == 'BUY' else 'BUY'
                    api(dhan.order_placement, symbol, EXCHANGE, trade_qty, 0, 0, 'MARKET', exit_side, PRODUCT)
                    pending_entry[symbol][dir_key][lvl_idx] = False
                    continue

                new_order = Order(
                    symbol          =symbol,
                    entry_type      =entry_type,
                    qty             =trade_qty,
                    entry_price     =entry_price,
                    stoploss_price  =stoploss_price,
                    trigger_price   =trigger_price,
                    sl_orderid      =sl_orderid,
                    level_idx       =level_idx,
                    position_new    =True,
                    position_closed =False,
                    trail_start     =False)

                live_trades[symbol].append(new_order)
                pending_entry[symbol][dir_key][lvl_idx] = False
                log(f"{symbol}  |  Level_{level_idx} {entry_type} at {entry_price}")

        except Exception as e: log(f"PROCESS_FAILED  |  {e}")
        time.sleep(10)

if __name__ == "__main__": main()