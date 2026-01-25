import time, datetime, pytz, xlwings as xw
import os, random, logging, warnings
from   dataclasses import dataclass
from   typing import Callable
from   Dhan_Tradehull_V2 import Tradehull

dhan = Tradehull('1100478465', xw.Book('C:/A4_UD/dhan_at.xlsx').sheets[0]['A3'].value)

LOGPATH = r"C:\A3_OP\dhan_log.log"
os.makedirs(os.path.dirname(LOGPATH), exist_ok=True)
logging.basicConfig(filename=LOGPATH, level=logging.INFO, format='%(message)s', force=True)
warnings.filterwarnings('ignore')
INDIA_IST = pytz.timezone("Asia/Kolkata")

CONF = {
    'SETUP_TIME': datetime.time(9, 35),         ##  datetime.datetime.now().time(),
    'ENTRY_STOP': datetime.time(14, 40),
    'SQOFF_TIME': datetime.time(15, 15),
    'UNDERLYING': 'BANKNIFTY',                     ##  SENSEX      NIFTY      BANKNIFTY
    'CAL_OR_PUT': 'BOTH',
    'BUY_OR_SEL': 'BUY',                        ##  BUY         SELL
    'ATM_OFFSET': 2,
    'EXIT_MODE' : 'SLTRAIL',                    #  'SLTRAIL' | 'NONE' = no exits
    'ENTRY_LVLS': {
        1: {'PRICE': 0.52,  'QTY': 1,   'SL': 0.24, 'TGT': 0.12, 'TRAIL': 0.12},        ## Week_Day  TGT=17 %
        2: {'PRICE': 0.26,  'QTY': 2,   'SL': 0.18, 'TGT': 0.12, 'TRAIL': 0.12},
        3: {'PRICE': 0.16,  'QTY': 3,   'SL': 0.12, 'TGT': 0.18, 'TRAIL': 0.12},
        4: {'PRICE': 0.10,  'QTY': 9,   'SL': 0.06, 'TGT': 0.18, 'TRAIL': 0.12}}}

        # 1: {'PRICE': 0.38,  'QTY': 1,   'SL': 0.24, 'TGT': 0.12, 'TRAIL': 0.12},      ## Expiry_Day TGT=13 %
        # 2: {'PRICE': 0.20,  'QTY': 5,   'SL': 0.18, 'TGT': 0.12, 'TRAIL': 0.12},
        # 3: {'PRICE': 0.15,  'QTY': 25,  'SL': 0.12, 'TGT': 0.18, 'TRAIL': 0.12},
        # 4: {'PRICE': 0.10,  'QTY': 125, 'SL': 0.06, 'TGT': 0.18, 'TRAIL': 0.12}}}

CONF.update({
    'EXCHANGE'  : 'BFO' if CONF['UNDERLYING'] == 'SENSEX' else 'NFO',
    'LOT_SIZE'  : 20    if CONF['UNDERLYING'] == 'SENSEX' else 30 if CONF['UNDERLYING'] == 'BANKNIFTY' else 65,
    'FREEZE_QTY': 1800  if CONF['UNDERLYING'] == 'NIFTY'  else 900})

CONF['USE_EXIT'] = (CONF.get('EXIT_MODE') == 'SLTRAIL')
API_CALL, API_GAP, API_FAIL = 0.0, 1.5, 0

cepe_symbol     = []
live_trades     = {}
traded_levels   = {}        # 🔴 exit agnostic LOCK     🔒
pending_level   = {}        # 🔴 indexed LOCK           🔒
entry_levels    = {}        # 🔴 frozen ENTRY PRICES    🔒

@dataclass
class Order     :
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

def ist():
    return datetime.datetime.now(tz=INDIA_IST)

def log(msg):
    line = f"opt__{ist():%H:%M} | {msg}"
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
    now = ist().time()
    cepe_symbol.clear()

    strikes = api(dhan.OTM_Strike_Selection, CONF['UNDERLYING'], 0, CONF['ATM_OFFSET'])
    if not strikes or len(strikes) < 2: return False

    call_symbol = strikes[0].strip().upper()
    put_symbol  = strikes[1].strip().upper()

    if CONF['CAL_OR_PUT'] == 'CALL': symbols = [call_symbol]
    elif CONF['CAL_OR_PUT'] == 'PUT': symbols = [put_symbol]
    else: symbols = [call_symbol, put_symbol]

    ltp_dict = get_ltp(symbols)
    if not ltp_dict: return False

    for sym in symbols:
        live_trades.setdefault(sym, [])
        levels = sorted(CONF['ENTRY_LVLS'].keys())

        if sym not in traded_levels: traded_levels[sym] = {lvl: False for lvl in levels}
        if sym not in pending_level: pending_level[sym] = {lvl: False for lvl in levels}

        if sym not in entry_levels:
            if now < CONF['SETUP_TIME']: return False
            entry_levels[sym] = {}
            base_ltp = ltp_dict[sym]
            log(f"{sym} \tltp {base_ltp:.2f}")

            for lvl in levels:
                cfg = CONF['ENTRY_LVLS'][lvl]

                if CONF['BUY_OR_SEL'] == 'BUY':
                    raw_entry = tick(base_ltp * cfg['PRICE'])
                    entry_levels[sym][lvl] = min(raw_entry, tick(base_ltp))
                else:  # SELL
                    raw_entry = tick(base_ltp / cfg['PRICE'])
                    entry_levels[sym][lvl] = max(raw_entry, tick(base_ltp))

                if CONF['BUY_OR_SEL'] == 'BUY':
                    sl  = tick(entry_levels[sym][lvl] * (1 - cfg['SL']))
                    tgt = tick(entry_levels[sym][lvl] * (1 + cfg['TGT']))
                else:  # SELL
                    sl  = tick(entry_levels[sym][lvl] * (1 + cfg['SL']))
                    tgt = tick(entry_levels[sym][lvl] * (1 - cfg['TGT']))

                qty = cfg['QTY'] * CONF['LOT_SIZE']
                log(f"L{lvl} | qty {qty}\tentry {entry_levels[sym][lvl]} \tsl {sl} \ttgt {tgt}")

    cepe_symbol.extend(symbols)
    return True

def set_level(symbol, ltp):

    ## FIXED: Loop corrected to check levels in ascending order (1, 2, 3, 4)
    ## This ensures entries are triggered sequentially as price crosses each level.
    for lvl in sorted(CONF['ENTRY_LVLS']):
        entry = entry_levels[symbol][lvl]
        cfg   = CONF['ENTRY_LVLS'][lvl]

        trigger = (ltp <= entry if CONF['BUY_OR_SEL'] == 'BUY' else ltp >= entry)
        if (trigger and not traded_levels[symbol][lvl] and not pending_level[symbol][lvl]):

            qty = cfg['QTY'] * CONF['LOT_SIZE']
            return lvl, cfg, qty, entry
    return None, None, None, None

def entry_order(symbol, qty, price):
    rem, oids = qty, []
    side = 'BUY' if CONF['BUY_OR_SEL'] == 'BUY' else 'SELL'
    while rem > 0:
        chd = min(rem, CONF['FREEZE_QTY'])
        oid = api(dhan.order_placement, symbol, CONF['EXCHANGE'], int(chd), price, 0, 'LIMIT', side, 'MIS')
        if not oid: return None
        if api(dhan.get_order_status, oid) != 'TRADED':
            try: api(dhan.cancel_order, oid)
            except Exception: pass
            return None
        oids.append(oid); rem -= chd
    return oids[0]

def stop_order(symbol, qty, sl):
    rem, oids = qty, []
    side = 'SELL' if CONF['BUY_OR_SEL'] == 'BUY' else 'BUY'
    while rem > 0:
        chd = min(rem, CONF['FREEZE_QTY'])
        oid = api(dhan.order_placement, symbol, CONF['EXCHANGE'], int(chd), tick(sl * 0.91), sl, 'STOPLIMIT', side, 'MIS')
        if not oid: return None
        oids.append(oid); rem -= chd
    return oids[0]

## FIXED: The entire stop_trailing function has been revised for logical correctness.
## 1. It now checks the actual broker order status to confirm SL execution, removing the unreliable "virtual exit".
## 2. The logic flow is cleaned up for clarity.
def stop_trailing(symbol, ltp):
    for order in live_trades[symbol][:]:
        if not order.active or not CONF['USE_EXIT']:
            continue

        # Check if the SL order has been executed by the broker
        if order.sl_id and api(dhan.get_order_status, order.sl_id) == 'TRADED':
            order.active = False
            live_trades[symbol].remove(order)
            log(f"EXIT | {symbol} | L{order.level} | SL order confirmed TRADED")
            continue  # Position is closed, process next live trade in the list

        # Start trailing if target is hit
        if not order.trail_start:
            if (CONF['BUY_OR_SEL'] == 'BUY' and ltp >= order.tgt_price) or \
               (CONF['BUY_OR_SEL'] == 'SELL' and ltp <= order.tgt_price):
                order.trail_start = True

        # If trailing is active, execute trailing logic
        if order.trail_start:
            if CONF['BUY_OR_SEL'] == 'BUY':
                new_sl = tick(ltp * (1 - order.trail_pct))
                better = new_sl > order.sl_price
            else:  # SELL
                new_sl = tick(ltp * (1 + order.trail_pct))
                better = new_sl < order.sl_price

            if better:
                # Standard cancel-replace logic for trailing the stop-loss
                api(dhan.cancel_order, order.sl_id)
                order.sl_price = new_sl
                order.sl_id = stop_order(symbol, order.qty, new_sl)

def main():
    log(f"___ | OPT | {ist():%Y_%m_%d} | {CONF['SETUP_TIME']} hrs\n")
    now_dt = ist()
    if now_dt.time() < CONF['SETUP_TIME']:
        wait_sec = (datetime.datetime.combine(now_dt.date(), CONF['SETUP_TIME'], tzinfo=INDIA_IST) - now_dt).total_seconds()
        time.sleep(max(1, int(wait_sec)))

    symbol_ready = False

    while not symbol_ready:
        symbol_ready = get_symbol()
        if not symbol_ready: log("SYMBOL_INIT_FAILED | RETRYING"); time.sleep(30)

    while True:
        try:
            now = ist().time()
            if now > CONF['SQOFF_TIME']:
                api(dhan.cancel_all_orders)
                log(f"___ | SQUAREOFF {CONF['SQOFF_TIME']} hrs\n")
                break

            ltp_data = get_ltp(cepe_symbol)
            if not ltp_data: time.sleep(2); continue

            for symbol in cepe_symbol:
                if symbol not in ltp_data: continue

                ltp = ltp_data.get(symbol)
                if not ltp: continue
                stop_trailing(symbol, ltp)

                if CONF['SETUP_TIME'] <= now <= CONF['ENTRY_STOP']:
                    lvl, cfg, qty, entry_price = set_level(symbol, ltp)
                    if not lvl: continue
                    if traded_levels[symbol][lvl]: continue
                    if pending_level[symbol][lvl]: continue
                    pending_level[symbol][lvl] = True

                    entry_id = entry_order(symbol, qty, entry_price)
                    if not entry_id:
                        pending_level[symbol][lvl] = False
                        continue

                    traded_levels[symbol][lvl] = True

                    if CONF['BUY_OR_SEL'] == 'BUY':
                        sl  = tick(entry_price * (1 - cfg['SL']))
                        tgt = tick(entry_price * (1 + cfg['TGT']))
                    else:  # SELL
                        sl  = tick(entry_price * (1 + cfg['SL']))
                        tgt = tick(entry_price * (1 - cfg['TGT']))

                    sl_id = None
                    if CONF['USE_EXIT']:
                        sl_id = stop_order(symbol, qty, sl)
                        if not sl_id:
                            api(dhan.order_placement, symbol, CONF['EXCHANGE'], qty, 0, 0, 'MARKET', 'SELL' if CONF['BUY_OR_SEL'] == 'BUY' else 'BUY', 'MIS')
                            traded_levels[symbol][lvl] = True
                            pending_level[symbol][lvl] = False
                            continue

                    pending_level[symbol][lvl] = False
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