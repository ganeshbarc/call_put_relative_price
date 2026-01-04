import time, datetime, os, logging, pytz, random, warnings, xlwings as xw
from dataclasses import dataclass
from typing import Callable
from Dhan_Tradehull_V2 import Tradehull

CONF = {
    'DHAN_AT_PATH': 'C:/A4/dhan_at.xlsx',
    'LOG_PATH': r"C:\A3\dhan_log.log",
    'SETUP_TIME': datetime.time(9,35),       ##  datetime.datetime.now().time(),        datetime.time(9,35),
    'STOPS_TIME': datetime.time(14,59),
    'SQOFF_TIME': datetime.time(23,15),
    'UNDERLYING': 'NIFTY',
    'CE_PE_TYPE': 'BOTH',
    'IOTM_COUNT': 3,
    'ENTRY_LVLS': {
        1: {'PRICE': 1.05,  'QTY': 1,   'SL': 0.12, 'TGT': 0.24, 'TRAIL': 0.12},
        2: {'PRICE': 0.55,  'QTY': 1,   'SL': 0.12, 'TGT': 0.24, 'TRAIL': 0.12},
        3: {'PRICE': 0.30,  'QTY': 5,   'SL': 0.12, 'TGT': 0.24, 'TRAIL': 0.12},
        4: {'PRICE': 0.165, 'QTY': 25,  'SL': 0.12, 'TGT': 0.24, 'TRAIL': 0.12},
        5: {'PRICE': 0.11,  'QTY': 125, 'SL': 0.12, 'TGT': 0.24, 'TRAIL': 0.12}}}

dhan    = Tradehull('1100478465', xw.Book(CONF['DHAN_AT_PATH']).sheets[0]['A3'].value)
LOGPATH = CONF['LOG_PATH']
os.makedirs(os.path.dirname(LOGPATH), exist_ok=True)
logging.basicConfig(filename=LOGPATH, level=logging.INFO, format='%(message)s', force=True)
warnings.filterwarnings('ignore')

CONF.update({
    'EXCHANGE': 'BFO' if CONF['UNDERLYING'] == 'SENSEX' else 'NFO',
    'LOT_SIZE': 20 if CONF['UNDERLYING'] == 'SENSEX' else 35 if CONF['UNDERLYING'] == 'BANKNIFTY' else 75})

INDIA_IST       = pytz.timezone("Asia/Kolkata")
API_CALL        = 0.0
API_GAP         = 2.5
API_FAIL        = 0
cepe_symbol     = []
live_trades     = {}
traded_levels   = {}        # 🔒 PERMANENT LOCK ENTERED ONCE — EXIT AGNOSTIC
pending_level   = {}        # 🔴 indexed reservation lock
entry_levels    = {}        # 🔴 CHANGE: frozen entry prices per symbol per level

@dataclass
class Order:
    symbol      : str
    level       : int
    qty         : int
    entry_price : float
    sl_price    : float
    tgt_price   : float
    trail_pct   : float
    entry_id    : int
    sl_id       : int
    trail_start : bool = False
    active      : bool = True

def ist() -> datetime.datetime:
    return datetime.datetime.now(tz=INDIA_IST)

def log(msg):
    line = f"opct__{ist():%H:%M} | {msg}"
    print(line); logging.info(line)

def tick(price):
    return round(round(price / 0.05) * 0.05, 2)

def api(func: Callable, *args, tries: int = 3, interval: float = 2.0, **kwargs):
    global API_CALL, API_FAIL
    for attempt in range(tries):
        now     = time.monotonic()
        delay   = API_GAP + (API_FAIL * 2)
        elapsed = now - API_CALL
        if elapsed < delay: time.sleep(delay - elapsed)
        try:
            result   = func(*args, **kwargs)
            API_CALL = time.monotonic()
            API_FAIL = 0
            return result
        except Exception:
            API_FAIL = min(API_FAIL + 1, 5)
            backoff  = min(interval * (2 ** attempt), 10)
            time.sleep(backoff + random.uniform(0, 0.3))
    return None

def get_ltp(symbols):
    res = api(dhan.get_ltp_data, symbols)
    return res if isinstance(res, dict) else {}

def get_symbol():
    strikes = api(dhan.ITM_Strike_Selection, CONF['UNDERLYING'], 0, CONF['IOTM_COUNT'])
    if not strikes or len(strikes) < 2: return False

    call_symbol = strikes[0].strip().upper()
    put_symbol  = strikes[1].strip().upper()

    if CONF['CE_PE_TYPE'] == 'CALL': symbols = [call_symbol]
    elif CONF['CE_PE_TYPE'] == 'PUT': symbols = [put_symbol]
    else: symbols = [call_symbol, put_symbol]

    ltp_dict = get_ltp(symbols)
    if not ltp_dict: return False

    for sym in symbols:
        live_trades[sym]    = []
        traded_levels[sym]  = [False] * len(CONF['ENTRY_LVLS'])
        pending_level[sym]  = [False] * len(CONF['ENTRY_LVLS'])
        entry_levels[sym]   = {}                    # 🔴 CHANGE

        base_ltp = ltp_dict[sym]
        log(f"{sym} | {base_ltp:.2f}")

        for lvl in CONF['ENTRY_LVLS']:
            cfg = CONF['ENTRY_LVLS'][lvl]
            entry_levels[sym][lvl] = tick(base_ltp * cfg['PRICE'])   # 🔴 CHANGE
            sl  = tick(entry_levels[sym][lvl] * (1 - cfg['SL']))
            tgt = tick(entry_levels[sym][lvl] * (1 + cfg['TGT']))
            qty = cfg['QTY'] * CONF['LOT_SIZE']
            log(f"L{lvl} | {qty}\t   {entry_levels[sym][lvl]} \t sl {sl}  \ttgt {tgt}")

    cepe_symbol.extend(symbols)
    return True

def set_level(symbol, ltp):
    for lvl in sorted(CONF['ENTRY_LVLS'], reverse=True):   # reverse scanning retained
        entry = entry_levels[symbol][lvl]                  # 🔴 CHANGE
        cfg   = CONF['ENTRY_LVLS'][lvl]
        if (ltp <= entry and
            not traded_levels[symbol][lvl - 1] and
            not pending_level[symbol][lvl - 1]):
            qty = cfg['QTY'] * CONF['LOT_SIZE']
            return lvl, cfg, qty, entry
    return None, None, None, None

def entry_order(symbol, qty, price):
    oid = api(dhan.order_placement, symbol, CONF['EXCHANGE'], qty, price, 0, 'LIMIT', 'BUY', 'MIS')
    if not oid:
        log(f"ENTRY_ORDER_FAILED | {symbol} | Price {price} | No OID")
        return None

    for _ in range(5):  # 5 attempts, ~2.5s sleep total
        status = api(dhan.get_order_status, oid)
        if status == 'TRADED':
            return oid
        if status in ['CANCELLED', 'REJECTED', 'EXPIRED']:
            log(f"ENTRY_ORDER_FAILED | {symbol} | OID {oid} | Status {status}")
            return None
        time.sleep(0.5)

    try:
        api(dhan.cancel_order, oid)
        log(f"ENTRY_ORDER_TIMEOUT | {symbol} | OID {oid} | Cancelled")
    except Exception as e:
        log(f"ENTRY_ORDER_CANCEL_FAILED | {symbol} | OID {oid} | {e}")
    return None

def stop_order(symbol, qty, sl):
    return api(dhan.order_placement, symbol, CONF['EXCHANGE'], qty, 0, sl, 'STOPMARKET', 'SELL', 'MIS')

def stop_trailing(symbol, ltp):
    for order in live_trades[symbol][:]:
        if not order.active: continue

        if not order.trail_start and ltp >= order.tgt_price:
            order.trail_start = True
            log(f"TRAIL_ACTIVATED | {symbol} | L{order.level}")

        if order.trail_start:
            new_sl = tick(ltp * (1 - order.trail_pct))
            if new_sl > order.sl_price:
                new_sl_id = api(dhan.modify_order, order.sl_id, order.qty, 0, new_sl)
                if new_sl_id:
                    log(f"SL_MODIFIED | {symbol} | L{order.level} | {order.sl_price} -> {new_sl} | ID {order.sl_id} -> {new_sl_id}")
                    order.sl_price = new_sl
                    order.sl_id = new_sl_id
                else:
                    log(f"SL_MODIFY_FAILED | {symbol} | L{order.level} | ID: {order.sl_id}")

        if ltp <= order.sl_price:
            order.active = False
            live_trades[symbol].remove(order)
            log(f"EXIT | {symbol} | L{order.level}")

def main():
    log(f"OPCT | {ist():%Y_%m_%d} | {CONF['SETUP_TIME']} hrs")
    while ist().time() < CONF['SETUP_TIME']: time.sleep(180)
    if not get_symbol(): return
    while True:
        try:
            now = ist().time()
            if now > CONF['SQOFF_TIME']: api(dhan.cancel_all_orders); break

            ltp_data = get_ltp(cepe_symbol)
            if not ltp_data: time.sleep(2); continue

            for symbol in cepe_symbol:
                if symbol not in ltp_data: continue

                ltp = ltp_data.get(symbol)
                if not ltp: continue
                stop_trailing(symbol, ltp)

                if CONF['SETUP_TIME'] <= now <= CONF['STOPS_TIME']:
                    lvl, cfg, qty, entry_price = set_level(symbol, ltp)
                    if not lvl: continue

                    if traded_levels[symbol][lvl - 1]: continue
                    if pending_level[symbol][lvl - 1]: continue
                    pending_level[symbol][lvl - 1] = True

                    entry_id = entry_order(symbol, qty, entry_price)
                    if not entry_id:
                        pending_level[symbol][lvl - 1] = False
                        continue

                    traded_levels[symbol][lvl - 1] = True # 🔒 **PERMANENT LOCK SET ON SUCCESSFUL ENTRY**

                    sl  = tick(entry_price * (1 - cfg['SL']))
                    tgt = tick(entry_price * (1 + cfg['TGT']))
                    sl_id = stop_order(symbol, qty, sl)

                    if not sl_id:
                        api(dhan.order_placement, symbol, CONF['EXCHANGE'], qty, 0, 0, 'MARKET', 'SELL', 'MIS')
                        pending_level[symbol][lvl - 1] = False
                        continue
                    pending_level[symbol][lvl - 1] = False
                    live_trades[symbol].append(Order(
                            symbol      =symbol,
                            level       =lvl,
                            qty         =qty,
                            entry_price =entry_price,
                            sl_price    =sl,
                            tgt_price   =tgt,
                            trail_pct   =cfg['TRAIL'],
                            entry_id    =entry_id,
                            sl_id       =sl_id))

                    log(f"ENTRY | {symbol} | L{lvl} | {entry_price}")
            time.sleep(1)
        except Exception as e: log(f"MAIN_LOOP_ERROR | {e}"); time.sleep(2)

if __name__ == "__main__": main()
