from Dhan_Tradehull_V2 import Tradehull
from dataclasses import dataclass
import time, datetime, logging, warnings, os, xlwings as xw

# --- STRATEGY SELECTION ---
DIRECT_BIAS = "trend_following"  # "trend_following" | "mean_reversal"

dhan = Tradehull('1100478465', xw.Book('C:/A4/dhan_at.xlsx').sheets[0]['A3'].value)

LOGPATH = r"C:A3dhan_log.log"; os.makedirs(os.path.dirname(LOGPATH), exist_ok=True)
logging.basicConfig(filename=LOGPATH, level=logging.INFO, format='%(message)s', force=True)
warnings.filterwarnings('ignore')

# --- CONFIGURATION BASED ON STRATEGY ---
if DIRECT_BIAS == "trend_following":
    START_TIME, STOPP_TIME = datetime.time(9, 35), datetime.time(14, 59)
    STOPLS_PCT, TRIGER_PCT, TRAILL_PCT = 0.011, 0.01, 0.005
    TIME_FRAME, TICKS_SIZE, EXCHANGE = 'DAY', 0.10, 'NSE'
    QTY_FACTOR, TRADE_SIZE = [10, 5, 2, 1], 1000
    BUY_FACTOR = {1: 1.001, 2: 1.03, 3: 1.055, 4: 1.115}
    SEL_FACTOR = {1: 0.999, 2: 0.97, 3: 0.945, 4: 0.885}
    WATCH_LIST = ["DELHIVERY", "ETERNAL", "FACT"]
    LOG_PREFIX = "pld"
elif DIRECT_BIAS == "mean_reversal":
    START_TIME, STOPP_TIME = datetime.time(9, 15), datetime.time(23, 59)
    STOPLS_PCT, TRIGER_PCT, TRAILL_PCT = 0.011, 0.01, 0.005
    TIME_FRAME, TICKS_SIZE, EXCHANGE = 'DAY', 0.10, 'NSE'
    QTY_FACTOR, TRADE_SIZE = [1, 2, 5, 10], 500
    SEL_FACTOR = {1: 0.999, 2: 1.03, 3: 1.055, 4: 1.115}
    BUY_FACTOR = {1: 1.001, 2: 0.97, 3: 0.945, 4: 0.885}
    WATCH_LIST = ["HINDPETRO", "HINDZINC", "IGL", "IREDA", "IRFC", "JSWENERGY", "JSWINFRA", "KPITTECH", "LTF", "MAXHEALTH", "MOTHERSON"]
    LOG_PREFIX = "plr"

entry_level = {}
live_trades = {symbol: [] for symbol in WATCH_LIST}
order_count = {symbol: {'buy': [0] * 4, 'sell': [0] * 4} for symbol in WATCH_LIST}
traded_lvls = {symbol: {'buy': [False] * 4, 'sell': [False] * 4} for symbol in WATCH_LIST}

@dataclass
class Order:
    symbol: str
    entry_type: str
    qty: int
    entry_price: float = 0.0
    stoploss_price: float = 0.0
    trigger_price: float = 0.0
    sl_orderid: int = None
    level_idx: int = 0
    position_new: bool = True
    position_closed: bool = False
    trail_start: bool = False

def log_event(msg):
    print(log := f"\n{LOG_PREFIX}___{(ts := datetime.datetime.now()):%Y_%m_%d__%H:%M:%S}  |  {msg}")
    logging.info(log)

def ticker(price):
    return max(round(round(price / TICKS_SIZE) * TICKS_SIZE, 2), TICKS_SIZE)

def safe_ltp(symbols, maxtries=3, cooldown=5, interval=2):
    time.sleep(max(0, cooldown - (time.time() - safe_ltp.last_time)))
    for attempt in range(maxtries):
        try:
            result = dhan.get_ltp_data(symbols)
            safe_ltp.last_time = time.time()
            return result
        except Exception:
            if attempt == maxtries - 1: raise
            time.sleep(min(interval * 2 ** attempt, 10))
safe_ltp.last_time = 0

def price_levels():
    for symbol in WATCH_LIST:
        data = dhan.get_historical_data(symbol, EXCHANGE, TIME_FRAME)
        if data is None or data.empty:
            log_event(f"HISTORICAL_DATA_FAILED {symbol}")
            continue

        hiloc = data.iloc[-1]

        if DIRECT_BIAS == "trend_following":
            entry_level[symbol] = {
                **{f'buy_{i}': ticker(hiloc['high'] * BUY_FACTOR[i]) for i in range(1, 5)},
                **{f'sell_{i}': ticker(hiloc['low'] * SEL_FACTOR[i]) for i in range(1, 5)}}
        elif DIRECT_BIAS == "mean_reversal":
            entry_level[symbol] = {
                **{f'sell_{i}': ticker(hiloc['high'] * SEL_FACTOR[i]) for i in range(1, 5)},
                **{f'buy_{i}': ticker(hiloc['low'] * BUY_FACTOR[i]) for i in range(1, 5)}}
        log_event(f"{symbol} \n{entry_level[symbol]}")

def order_size(symbol, ltp):
    qty = max(1, int(TRADE_SIZE / ltp))

    for i in reversed(range(4)):
        level_idx = i + 1

        if DIRECT_BIAS == "trend_following":
            if f'buy_{level_idx}' in entry_level[symbol] and ltp >= entry_level[symbol][f'buy_{level_idx}']:
                if not traded_lvls[symbol]['buy'][i]:
                    traded_lvls[symbol]['buy'][i] = True
                    return 'BUY', qty * QTY_FACTOR[i], level_idx
            if f'sell_{level_idx}' in entry_level[symbol] and ltp <= entry_level[symbol][f'sell_{level_idx}']:
                if not traded_lvls[symbol]['sell'][i]:
                    traded_lvls[symbol]['sell'][i] = True
                    return 'SELL', qty * QTY_FACTOR[i], level_idx
        elif DIRECT_BIAS == "mean_reversal":
            if f'buy_{level_idx}' in entry_level[symbol] and ltp <= entry_level[symbol][f'buy_{level_idx}']:
                if not traded_lvls[symbol]['buy'][i]:
                    traded_lvls[symbol]['buy'][i] = True
                    return 'BUY', qty * QTY_FACTOR[i], level_idx
            if f'sell_{level_idx}' in entry_level[symbol] and ltp >= entry_level[symbol][f'sell_{level_idx}']:
                if not traded_lvls[symbol]['sell'][i]:
                    traded_lvls[symbol]['sell'][i] = True
                    return 'SELL', qty * QTY_FACTOR[i], level_idx
    return None, 0, None

def entry_order(symbol, entry_type, qty, limit_price):
    try:
        order_id = dhan.order_placement(symbol, EXCHANGE, qty, limit_price, 0, 'LIMIT', entry_type, 'MIS')
        log_event(f"{symbol}  |  {entry_type} OrderID {order_id}"); time.sleep(3)
        return order_id
    except Exception as e:
        log_event(f"ENTRY_ORDER_FAILED  |  {e}")
        return None

def stop_order(symbol, entry_type, qty, stop_price):
    try:
        sl_orderid = dhan.order_placement(symbol, EXCHANGE, qty, 0, stop_price, 'STOPMARKET', 'SELL' if entry_type == 'BUY' else 'BUY', 'MIS')
        return sl_orderid
    except Exception as e:
        log_event(f"STOPLOSS_ORDER_FAILED  |  {e}")
        return None

def stop_trailing(order, ltp):
    if not order.trail_start:
        if (order.entry_type == 'BUY' and ltp >= order.trigger_price) or            (order.entry_type == 'SELL' and ltp <= order.trigger_price):
            order.trail_start = True
            log_event(f"TRAIL_ACTIVATED  |  {order.symbol} Level_{order.level_idx} at {ltp}")

    if order.trail_start:
        new_sl = ticker(ltp * (1 - TRAILL_PCT if order.entry_type == 'BUY' else 1 + TRAILL_PCT))

        if (order.entry_type == 'BUY' and new_sl > order.stoploss_price) or            (order.entry_type == 'SELL' and new_sl < order.stoploss_price):
            order.stoploss_price = new_sl
            return True
    return False

def position_control(symbol: str, ltp: float):
    if symbol not in live_trades: return

    for order in live_trades[symbol][:]:
        if not order.position_new: continue

        if stop_trailing(order, ltp):
            dhan.cancel_order(order.sl_orderid); time.sleep(5)
            order.sl_orderid = stop_order(order.symbol, order.entry_type, order.qty, order.stoploss_price)

        if ((order.entry_type == 'BUY' and ltp <= order.stoploss_price) or
            (order.entry_type == 'SELL' and ltp >= order.stoploss_price)):
            log_event(f"STOPLOSS_TRIGGERED  |  {order.symbol}  Level_{order.level_idx} {order.qty} at {order.entry_price}")

            if dhan.get_order_status(order.sl_orderid) not in ['TRADED']:
                dhan.cancel_order(order.sl_orderid)

            order.position_new = False
            order.position_closed = True
            level_index = order.level_idx - 1
            direction = 'buy' if order.entry_type == 'BUY' else 'sell'
            order_count[order.symbol][direction][level_index] = 1
            live_trades[symbol].remove(order)

def order_status(order_id, max_attempts=10, wait_interval=3):
    for attempt in range(max_attempts):
        try:
            status = dhan.get_order_status(order_id)
            executed_price = dhan.get_executed_price(order_id)
            if status == 'TRADED' and executed_price > 0:
                return True, executed_price
            elif status in ['CANCELLED', 'REJECTED', 'EXPIRED']:
                return False, 0.0
        except Exception as e:
            log_event(f"ORDER_CHECK_FAILED: {e}")
        time.sleep(wait_interval)
    return False, 0.0

def main():
    log_event("ALGO_STARTED")
    price_levels()
    while True:
        try:
            current_time = datetime.datetime.now().time()
            if current_time < START_TIME:
                time.sleep(15)
                continue
            if current_time > STOPP_TIME:
                log_event("ALGO_STOPPED")
                break

            all_ltp = dhan.get_ltp_data(WATCH_LIST)

            for symbol in WATCH_LIST:
                ltp = all_ltp.get(symbol)
                if not ltp:
                    log_event(f"LTP_DATA_FAILED {symbol}")
                    continue

                if symbol in live_trades and live_trades[symbol]:
                    position_control(symbol, ltp)

                entry_type, trade_qty, level_idx = order_size(symbol, ltp)
                if entry_type is None or level_idx is None:
                    continue

                limit_price = entry_level[symbol][f"buy_{level_idx}" if entry_type == "BUY" else f"sell_{level_idx}"]

                entry_orderid = entry_order(symbol, entry_type, trade_qty, limit_price)
                if not entry_orderid:
                    continue

                filled, entry_price = order_status(entry_orderid)

                if not filled or entry_price <= 0:
                    log_event(f"ENTRY_ORDER_FAILED  |  {symbol}  |  OrderID  {entry_orderid}  |  Price  {entry_price}")
                    time.sleep(5)
                    continue

                stoploss_price = ticker(entry_price * (1 - STOPLS_PCT) if entry_type == 'BUY' else entry_price * (1 + STOPLS_PCT))
                trigger_price = ticker(entry_price * (1 + TRIGER_PCT) if entry_type == 'BUY' else entry_price * (1 - TRIGER_PCT))

                sl_orderid = stop_order(symbol, entry_type, trade_qty, stoploss_price)
                if not sl_orderid:
                    dhan.cancel_order(entry_orderid)
                    continue

                new_order = Order(
                    symbol=symbol,
                    entry_type=entry_type,
                    qty=trade_qty,
                    entry_price=entry_price,
                    stoploss_price=stoploss_price,
                    trigger_price=trigger_price,
                    sl_orderid=sl_orderid,
                    level_idx=level_idx,
                    position_new=True,
                    position_closed=False,
                    trail_start=False
                )

                live_trades[symbol].append(new_order)

                log_event(f"{symbol}  |  Level_{level_idx} {entry_type} @ {entry_price}")
        except Exception as e:
            log_event(f"PROCESSING_FAILED  |  {e}")
            time.sleep(10)

if __name__ == "__main__":
    main()
