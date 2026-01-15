import time, datetime, pytz, xlwings as xw
import os, random, logging, warnings
from   dataclasses import dataclass
from   typing import Callable, List
from   Dhan_Tradehull_V2 import Tradehull

dhan    = Tradehull('1100478465', xw.Book('C:/A4/dhan_at.xlsx').sheets[0]['A3'].value)
LOGPATH = r"C:\A3\dhan_log.log"
os.makedirs(os.path.dirname(LOGPATH), exist_ok=True)
logging.basicConfig(filename=LOGPATH, level=logging.INFO, format='%(message)s', force=True)
warnings.filterwarnings('ignore')

CONF = {
    'SETUP_TIME': datetime.time(11,11),       ##  datetime.datetime.now().time()
    'STOPS_TIME': datetime.time(14,14),
    'SQOFF_TIME': datetime.time(15,15),
    'UNDERLYING': 'BANKNIFTY',                  ##  SENSEX      NIFTY      BANKNIFTY
    'CE_PE_TYPE': 'BOTH',
    'ATMS_COUNT': 3,
    'ENTRY_LVLS': {
        1: {'PRICE': 0.86,  'QTY': 1,   'SL': 0.24, 'TGT': 0.12, 'TRAIL': 0.12},        ## Week Day     ITM_1
        2: {'PRICE': 0.62,  'QTY': 5,   'SL': 0.18, 'TGT': 0.12, 'TRAIL': 0.12},
        3: {'PRICE': 0.38,  'QTY': 25,  'SL': 0.12, 'TGT': 0.18, 'TRAIL': 0.12},
        4: {'PRICE': 0.14,  'QTY': 125, 'SL': 0.06, 'TGT': 0.18, 'TRAIL': 0.12}}}

        # 1: {'PRICE': 0.52,  'QTY': 1,   'SL': 0.24, 'TGT': 0.12, 'TRAIL': 0.12},        ## Expiry Day     OTM_2
        # 2: {'PRICE': 0.26,  'QTY': 5,   'SL': 0.18, 'TGT': 0.12, 'TRAIL': 0.12},
        # 3: {'PRICE': 0.16,  'QTY': 25,  'SL': 0.12, 'TGT': 0.18, 'TRAIL': 0.12},
        # 4: {'PRICE': 0.10,  'QTY': 125, 'SL': 0.06, 'TGT': 0.18, 'TRAIL': 0.12}}}

CONF.update({
    'EXCHANGE'  : 'BFO' if CONF['UNDERLYING'] == 'SENSEX' else 'NFO',
    'LOT_SIZE'  : 20    if CONF['UNDERLYING'] == 'SENSEX' else 30 if CONF['UNDERLYING'] == 'BANKNIFTY' else 65,
    'FREEZE_QTY': 1800  if CONF['UNDERLYING'] == 'NIFTY'  else 900})

INDIA_IST = pytz.timezone("Asia/Kolkata")
API_CALL, API_GAP, API_FAIL = 0.0, 1.5, 0

cepe_symbol     = []
live_trades     = {}
# CORE LOGIC: `traded_levels` serves as a permanent, exit-agnostic lock.
# Once a level is successfully traded, it is locked for the remainder of the day
# to prevent any re-entry, regardless of whether the initial position is exited.
traded_levels   = {}        # 🔒 PERMANENT LOCK — EXIT AGNOSTIC 🔴
pending_level   = {}        # 🔴 indexed reservation lock
entry_levels    = {}        # 🔴 frozen entry prices

@dataclass
class Order     :
    symbol      : str
    level       : int
    qty         : int
    entry_price : float
    sl_price    : float
    tgt_price   : float
    trail_pct   : float
    entry_ids   : List[int]
    sl_ids      : List[int]
    trail_start : bool = False
    active      : bool = True

def ist() -> datetime.datetime:
    return datetime.datetime.now(tz=INDIA_IST)

def log(msg):
    line = f"opct__{ist():%H:%M} | {msg}"
    print(line); logging.info(line)

def tick(price):
    return round(round(price / 0.05) * 0.05, 2)

def api(func: Callable, *args, tries=3, interval=2.0, **kwargs):
    global API_CALL, API_FAIL
    for attempt in range(tries):
        delay   = API_GAP + (API_FAIL * 2)
        elapsed = time.monotonic() - API_CALL
        if elapsed < delay: time.sleep(delay - elapsed)
        try:
            res = func(*args, **kwargs)
            API_CALL = time.monotonic()
            API_FAIL = 0
            return res
        except Exception:
            API_FAIL = min(API_FAIL + 1, 5)
            time.sleep(min(interval * (2 ** attempt), 10) + random.uniform(0, 0.3))
    return None

def get_ltp(symbols):
    res = api(dhan.get_ltp_data, symbols)
    return res if isinstance(res, dict) else {}

def get_symbol():
    strikes = api(dhan.ITM_Strike_Selection, CONF['UNDERLYING'], 0, CONF['ATMS_COUNT'])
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
        entry_levels[sym]   = {}

        base_ltp = ltp_dict[sym]
        log(f"{sym} | {base_ltp:.2f}")

        for lvl in CONF['ENTRY_LVLS']:
            cfg = CONF['ENTRY_LVLS'][lvl]
            entry_levels[sym][lvl] = tick(base_ltp * cfg['PRICE'])
            sl  = tick(entry_levels[sym][lvl] * (1 - cfg['SL']))
            tgt = tick(entry_levels[sym][lvl] * (1 + cfg['TGT']))
            qty = cfg['QTY'] * CONF['LOT_SIZE']
            log(f"L{lvl} | {qty}\t{entry_levels[sym][lvl]} \tsl {sl} \ttgt {tgt}")

    cepe_symbol.extend(symbols)
    return True

def set_level(symbol, ltp):
    for lvl in sorted(CONF['ENTRY_LVLS'], reverse=True):
        entry = entry_levels[symbol][lvl]
        cfg   = CONF['ENTRY_LVLS'][lvl]
        if (ltp <= entry and
            not traded_levels[symbol][lvl - 1] and
            not pending_level[symbol][lvl - 1]):
            qty = cfg['QTY'] * CONF['LOT_SIZE']
            return lvl, cfg, qty, entry
    return None, None, None, None

# def entry_order(symbol, qty, price):
#     oid = api(dhan.order_placement, symbol, CONF['EXCHANGE'], qty, price, 0, 'LIMIT', 'BUY', 'MIS')
#     if not oid: return None

#     status = api(dhan.get_order_status, oid)
#     if status != 'TRADED':
#         try: api(dhan.cancel_order, oid)
#         except Exception: pass
#         return None
#     return oid

def entry_order(symbol, qty, price):
    rem, oids = qty, []
    while rem > 0:
        ch = min(rem, CONF['FREEZE_QTY'])
        oid = api(dhan.order_placement, symbol, CONF['EXCHANGE'], int(ch), price, 0, 'LIMIT', 'BUY', 'MIS')
        if not oid: return None
        if api(dhan.get_order_status, oid) != 'TRADED':
            try: api(dhan.cancel_order, oid)
            except Exception: pass
            # Attempt to cancel any other orders that may have been created
            for other_oid in oids:
                try: api(dhan.cancel_order, other_oid)
                except Exception: pass
            return None
        oids.append(oid); rem -= ch
    return oids

# def stop_order(symbol, qty, sl):
#     return api(dhan.order_placement, symbol, CONF['EXCHANGE'], qty, tick(sl * 0.91), sl, 'STOPLIMIT', 'SELL', 'MIS')

def stop_order(symbol, qty, sl):
    rem, oids = qty, []
    while rem > 0:
        ch = min(rem, CONF['FREEZE_QTY'])
        oid = api(dhan.order_placement, symbol, CONF['EXCHANGE'], int(ch), tick(sl * 0.91), sl, 'STOPLIMIT', 'SELL', 'MIS')
        if not oid:
            # Attempt to cancel any other orders that may have been created
            for other_oid in oids:
                try: api(dhan.cancel_order, other_oid)
                except Exception: pass
            return None
        oids.append(oid); rem -= ch
    return oids

def stop_trailing(symbol, ltp):
    for order in live_trades[symbol][:]:
        if not order.active: continue

        if not order.trail_start and ltp >= order.tgt_price:
            order.trail_start = True

        if order.trail_start:
            new_sl = tick(ltp * (1 - order.trail_pct))
            if new_sl > order.sl_price:
                for sl_id in order.sl_ids:
                    api(dhan.cancel_order, sl_id)
                order.sl_price = new_sl
                order.sl_ids = stop_order(symbol, order.qty, new_sl)

        if ltp <= order.sl_price:
            order.active = False
            live_trades[symbol].remove(order)
            log(f"EXIT | {symbol} | L{order.level}")

def main():
    log(f"OPCT | {ist():%Y_%m_%d} | {CONF['SETUP_TIME']} hrs")
    while ist().time() < CONF['SETUP_TIME']: time.sleep(180)
    symbol_ready = False
    while not symbol_ready:
        symbol_ready = get_symbol()
        if not symbol_ready: log("SYMBOL_INIT_FAILED | RETRYING"); time.sleep(30)
    while True:
        try:
            now = ist().time()
            if now > CONF['SQOFF_TIME']:
                api(dhan.cancel_all_orders)
                log(f"ALGO STOP {datetime.datetime.now():%H:%M} hrs\n")
                break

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

                    # LOGIC: Using [lvl - 1] to correctly map the 1-based levels from the
                    # CONF dictionary (e.g., 1, 2, 3) to the 0-based list indices.
                    if traded_levels[symbol][lvl - 1]: continue
                    if pending_level[symbol][lvl - 1]: continue
                    pending_level[symbol][lvl - 1] = True

                    entry_ids = entry_order(symbol, qty, entry_price)
                    if not entry_ids:
                        pending_level[symbol][lvl - 1] = False
                        continue

                    # CORE LOGIC: The permanent lock for this level is engaged here. This action is irreversible for the day.
                    traded_levels[symbol][lvl - 1] = True       # 🔒 **PERMANENT LOCK SET ON SUCCESSFUL ENTRY** 🔴
                    sl  = tick(entry_price * (1 - cfg['SL']))
                    tgt = tick(entry_price * (1 + cfg['TGT']))
                    sl_ids = stop_order(symbol, qty, sl)

                    if not sl_ids:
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
                            entry_ids   =entry_ids,
                            sl_ids      =sl_ids))

                    log(f"ENTRY | {symbol} | L{lvl} | {entry_price}")
            time.sleep(1)
        except Exception as e: log(f"MAIN_LOOP_ERROR | {e}"); time.sleep(2)

if __name__ == "__main__": main()
