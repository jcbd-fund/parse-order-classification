#!/usr/bin/env python3
"""
从 algotrading 日志中提取已成/部成已撤的委托回报，按程序下单/人工下单分类。
同时提取策略触发价格(trigger_price)和下单价格(order_price)，与成交价格关联。

文本模式 (单文件) 保留原有的 classification 报告。
XLSX 模式输出 round-trip 表格：每行 = (账户=ProductID, 进仓 entry)；列：
  账户 | 股票代码 | 股票名称 | 股票标签 | 策略类别 |
  进仓触发时间 | 进仓触发价格 | 进仓委托时间 | 进仓委托价格 | 进仓成交时间 | 进仓成交价格 |
  出仓触发时间 | 出仓触发价格 | 出仓成交时间 | 出仓成交价格 |
  盈亏金额 | 盈亏幅度 | 进仓滑点 | 出仓滑点

用法:
  python3 parse_order_classification.py LOG
  python3 parse_order_classification.py --xlsx OUT.xlsx LOG1 [LOG2 ...]
"""

import argparse
import html
import json
import os
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from datetime import datetime, timezone, timedelta


SHANGHAI_TZ = timezone(timedelta(hours=8))

HOT_STRATEGIES = {'HotHenggouStrategy', 'HotBreakoutStrategy', 'BreakoutPriceVolumeStrategy'}
EXCLUDED_STRATEGIES = {'EODLiquidator'}
MANUAL_EXIT_STRATEGIES = {'HotBreakoutStrategy', 'HotHenggouStrategy'}
JIEDAO_STRATEGIES = {'JiedaoStrategy', 'LianbanjiedaoStrategy'}
DEFAULT_ACCOUNT_DIRS = ('99998', '99999', 'ccyf1', 'qgyf1')

def normalize_stock_code(code):
    code = (code or '').strip()
    if len(code) > 6 and code[:2].isalpha():
        code = code[2:]
    return code.zfill(6) if code else ''


def load_stock_names(path):
    """读 stock_names.xlsx -> {6位代码: 名称}. 找不到文件返回空 dict."""
    if not path or not os.path.exists(path):
        return {}
    try:
        from openpyxl import load_workbook
    except ModuleNotFoundError:
        return load_stock_names_xlsx_without_openpyxl(path)

    ws = load_workbook(path, read_only=True).active
    names = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        code = (row[0] or '').strip() if isinstance(row[0], str) else str(row[0] or '')
        name = (row[1] or '').strip() if isinstance(row[1], str) else str(row[1] or '')
        code = normalize_stock_code(code)
        if code and name:
            names[code] = name
    return names


def load_stock_names_xlsx_without_openpyxl(path):
    """Small XLSX reader for stock_names.xlsx when openpyxl is unavailable."""
    ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    with zipfile.ZipFile(path) as zf:
        shared_strings = []
        if 'xl/sharedStrings.xml' in zf.namelist():
            root = ET.fromstring(zf.read('xl/sharedStrings.xml'))
            t_tag = f"{{{ns['m']}}}t"
            for si in root.findall('m:si', ns):
                shared_strings.append(''.join(t.text or '' for t in si.iter(t_tag)))

        sheet_name = 'xl/worksheets/sheet1.xml'
        if sheet_name not in zf.namelist():
            sheet_name = sorted(name for name in zf.namelist() if name.startswith('xl/worksheets/sheet'))[0]
        root = ET.fromstring(zf.read(sheet_name))

    def cell_text(cell):
        cell_type = cell.attrib.get('t')
        if cell_type == 's':
            v = cell.find('m:v', ns)
            if v is not None and v.text is not None:
                idx = int(v.text)
                return shared_strings[idx] if 0 <= idx < len(shared_strings) else ''
            return ''
        if cell_type == 'inlineStr':
            return ''.join(t.text or '' for t in cell.findall('.//m:t', ns))
        v = cell.find('m:v', ns)
        return v.text if v is not None and v.text is not None else ''

    names = {}
    sheet_data = root.find('m:sheetData', ns)
    if sheet_data is None:
        return names
    for row in sheet_data.findall('m:row', ns):
        if row.attrib.get('r') == '1':
            continue
        values = {}
        for cell in row.findall('m:c', ns):
            ref = cell.attrib.get('r', '')
            col = ''.join(ch for ch in ref if ch.isalpha())
            if col in {'A', 'B'}:
                values[col] = cell_text(cell)
        code = normalize_stock_code(values.get('A', ''))
        name = (values.get('B', '') or '').strip()
        if code and name:
            names[code] = name
    return names


STRATEGY_LABEL_CN = {
    'HotBreakoutStrategy': '人工添加突破',
    'HotHenggouStrategy': '人工添加横沟',
    'SharpRiseBreakoutStrategy': '急涨新高',
    'OpeningRangeBreakoutStrategy': '弱转强',
    'PercentageGainBreakoutStrategy': '46新高',
    'HenggouStrategy': '横沟',
    'JiedaoStrategy': '接刀',
    'LianbanjiedaoStrategy': '连板接刀',
}


def format_ts_ms(ms):
    if ms is None:
        return ''
    dt = datetime.fromtimestamp(ms / 1000, tz=SHANGHAI_TZ)
    return dt.strftime('%H:%M:%S.') + f'{dt.microsecond // 1000:03d}'


def parse_ts_ns(line):
    m = re.match(r'^\d{4}-\d{2}-\d{2} (\d{2}):(\d{2}):(\d{2})\.(\d{1,9})', line)
    if not m:
        return None
    h, mn, s = int(m.group(1)), int(m.group(2)), int(m.group(3))
    frac = m.group(4).ljust(9, '0')[:9]
    return ((h * 3600 + mn * 60 + s) * 1_000_000_000) + int(frac)


def parse_log_ts_ms(line):
    m = re.match(
        r'^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2}):(\d{2})\.(\d{1,9})', line
    )
    if not m:
        return None
    Y, Mo, D, h, mi, s = (int(m.group(i)) for i in range(1, 7))
    frac = m.group(7).ljust(9, '0')[:9]
    ms_part = int(frac) // 1_000_000
    dt_utc = datetime(Y, Mo, D, h, mi, s, ms_part * 1000, tzinfo=timezone.utc)
    return int(dt_utc.timestamp() * 1000) - 8 * 3600 * 1000


def to_float_or_none(s):
    if s is None or s == '':
        return None
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def parse_signal_fields(rest):
    """解析 SIGNAL 行 ' | ' 之后的内容. 支持 Key:Value 和 key=value, 以及裸 symbol."""
    fields = {}
    for i, chunk in enumerate(rest.split('|')):
        chunk = chunk.strip()
        if not chunk:
            continue
        if ':' in chunk and (
            '=' not in chunk or chunk.index(':') < chunk.index('=')
        ):
            k, _, v = chunk.partition(':')
            fields[k.strip()] = v.strip()
        elif '=' in chunk:
            k, _, v = chunk.partition('=')
            fields[k.strip()] = v.strip()
        elif i == 0:
            fields['symbol'] = chunk
    return fields


def derive_date(log_file):
    m = re.search(r'algotrading_(\d{4})(\d{2})(\d{2})\.log', os.path.basename(log_file))
    return f"{m.group(1)}-{m.group(2)}-{m.group(3)}" if m else ''


def derive_account(log_file):
    return os.path.basename(os.path.dirname(os.path.abspath(log_file)))


# =========================================================================
# 策略触发价规则
# =========================================================================

def extract_entry_trigger_price(strategy, signal_fields, order_price, hot_target=None):
    """按策略提取进仓触发价格."""
    # 华泰下单回退: 委托价 = 触发价 × 1.014, 触发价 = price / 1.014
    huatai_price = to_float_or_none(signal_fields.get('_huatai_price'))
    if huatai_price is not None and strategy in HUATAI_DIV_STRATEGIES:
        return round(huatai_price / 1.014, 4)

    if strategy in JIEDAO_STRATEGIES:
        return round(order_price * 0.99, 4) if order_price else None
    if strategy == 'OpeningRangeBreakoutStrategy':
        reason = signal_fields.get('Reason', '')
        if '接刀' in reason:
            # 弱转强接刀: order_price = prev_close × (1+amplitude), 触发价 = ×0.99
            return round(order_price * 0.99, 4) if order_price else None
        # 弱转强高开新高 / 弱转强绿开翻红: Price 字段 (highest_price 或 prev_close)
        return to_float_or_none(signal_fields.get('Price'))
    if strategy == 'SharpRiseBreakoutStrategy':
        return to_float_or_none(signal_fields.get('LockedP'))
    if strategy == 'HotHenggouStrategy':
        return to_float_or_none(signal_fields.get('consolidation_high'))
    if strategy == 'HotBreakoutStrategy':
        # 优先 SIGNAL 里的 target_price extra, 否则用 "Added stock" 记录的 target
        tp = to_float_or_none(signal_fields.get('target_price'))
        return tp if tp is not None else hot_target
    # HenggouStrategy / PercentageGainBreakoutStrategy: Price 字段就是 highest_price
    return to_float_or_none(signal_fields.get('Price'))


def extract_exit_trigger_price(strategy, signal_fields):
    """按策略提取出仓触发价格 (用 LocalMin/stoploss)."""
    if strategy in MANUAL_EXIT_STRATEGIES:
        return None
    if strategy in JIEDAO_STRATEGIES:
        return to_float_or_none(signal_fields.get('stoploss'))
    if strategy == 'OpeningRangeBreakoutStrategy':
        if 'stoploss' in signal_fields:
            return to_float_or_none(signal_fields['stoploss'])
        return to_float_or_none(signal_fields.get('LocalMin'))
    return to_float_or_none(signal_fields.get('LocalMin'))


# =========================================================================
# 日志解析（用于 XLSX round-trip）
# =========================================================================

RE_BUY_SIGNAL_STD = re.compile(
    r'\[(?P<strategy>\w+Strategy)\] BUY SIGNAL \| (?P<rest>.+)$'
)
RE_BUY_SIGNAL_STEP2 = re.compile(
    r'\[(?P<strategy>\w+Strategy)\] (?:\w+ )?Step2 BUY SIGNAL \| (?P<rest>.+)$'
)
RE_SELL_SIGNAL = re.compile(
    r'\[(?P<strategy>\w+Strategy)\] (?:Jiedao )?SELL SIGNAL \| (?P<rest>.+)$'
)
RE_ORDER_SUBMITTED = re.compile(
    r'\[(?P<strategy>\w+(?:Strategy|Liquidator))\] '
    r'(?P<side>Buy|Sell) order submitted: '
    r'(?P<symbol>\S+) (?P<qty>\d+) @ (?P<price>[\d.]+) '
    r'\(order_id: (?P<oid>\S+?)\)'
)
RE_CLOSE_BY_ENTRY = re.compile(
    r'closeByEntryOrderId submitted \| entry_order_id=(?P<entry>\S+) \| close_order_id=(?P<close>\S+)'
)
RE_FILL = re.compile(
    r'OrderID:(?P<oid>\S*) \| ProductID:(?P<pid>\S+) \| Symbol:(?P<symbol>\S+) \| '
    r'Side:(?P<side>\S+) \| Status:(?P<status>[^ ]+) \| Price:(?P<order_price>[\d.]+) \| '
    r'Qty:(?P<qty>\d+) \| FilledPrice:(?P<fill_price>[\d.]+) \| FilledQty:(?P<fill_qty>\d+)'
)
# 华泰手动下单(走 ZMQ-ROUTER), 不发 BUY SIGNAL. 用 price 字段做触发价回退.
# 对 Henggou/PG/ORB 类策略, 委托价 = 触发价 × 1.014, 所以触发价 = price / 1.014
RE_ZMQ_HUATAI = re.compile(
    r'\[ZMQ-ROUTER\] 收到华泰下单请求: '
    r'symbol=(?P<symbol>\S+) price=(?P<price>[\d.]+) side=(?P<side>\S+) '
    r'strategy=(?P<strategy>\w+(?:Strategy|Liquidator))'
)
HUATAI_DIV_STRATEGIES = {
    'HenggouStrategy',
    'PercentageGainBreakoutStrategy',
    'OpeningRangeBreakoutStrategy',
}


SIGNAL_MATCH_WINDOW_MS = 2000  # SIGNAL 与 submission 时间窗口
FILL_MATCH_TOLERANCE_MS = 5000  # 集合竞价中 SELL 可能比 BUY 早到, 允许向前匹配
PREMARKET_EXIT_CUTOFF_SECONDS = 9 * 3600 + 30 * 60


def local_seconds_from_ts_ms(ts_ms):
    if ts_ms is None:
        return None
    return ((int(ts_ms) // 1000) + 8 * 3600) % 86400


def is_premarket_exit_ts(ts_ms):
    seconds = local_seconds_from_ts_ms(ts_ms)
    return seconds is not None and seconds < PREMARKET_EXIT_CUTOFF_SECONDS


def local_day_from_ts_ms(ts_ms):
    if ts_ms is None:
        return None
    return (int(ts_ms) + 8 * 3600 * 1000) // (24 * 3600 * 1000)


def is_later_local_day(first_ts_ms, second_ts_ms):
    first_day = local_day_from_ts_ms(first_ts_ms)
    second_day = local_day_from_ts_ms(second_ts_ms)
    return first_day is not None and second_day is not None and second_day > first_day


def parse_log_for_xlsx(log_file):
    """单次扫描日志, 返回 (entries, closes, close_to_entry, sell_fills_by_key, hot_targets).

    支持 SIGNAL ↔ submission 双向匹配 (SIGNAL 可能在 submission 之前或之后).
    """
    # SIGNAL 等待 submission 的缓冲: (strategy, symbol) -> {ts_ms, fields}
    pending_buy_signal = {}
    pending_sell_signal = {}
    # submission 等待 SIGNAL 的缓冲: (strategy, symbol) -> oid (最近的, 等待 1 个 SIGNAL)
    pending_buy_sub_for_signal = {}
    pending_sell_sub_for_signal = {}

    entries = {}              # entry oid -> rec
    closes = {}               # close oid -> rec
    close_to_entry = {}
    sell_fills_by_key = defaultdict(list)
    hot_targets = defaultdict(list)  # symbol -> [(ts_ms, target_price)]
    eod_sell_oids = set()     # EODLiquidator 下的 SELL OrderID

    re_hot_add = re.compile(
        r'\[HotBreakoutStrategy\] Added stock: (?P<symbol>\S+) with target price: (?P<price>[\d.]+)'
    )

    # 华泰下单缓冲: (strategy, symbol) -> {ts_ms, fields}
    # 仅当 BUY SIGNAL 缺失时作为触发价回退使用
    pending_huatai = {}

    def attach_signal_to_rec(rec, sig):
        rec['signal_ts_ms'] = sig['ts_ms']
        rec['signal_fields'] = sig['fields']

    with open(log_file) as f:
        for line in f:
            ts_ms = parse_log_ts_ms(line)

            # HotBreakout target price 记录
            m = re_hot_add.search(line)
            if m:
                hot_targets[m.group('symbol')].append(
                    (ts_ms, to_float_or_none(m.group('price')))
                )
                continue

            # 华泰下单请求 (BUY SIGNAL 的回退源)
            m = RE_ZMQ_HUATAI.search(line)
            if m and m.group('side').lower() == 'buy':
                strategy = m.group('strategy')
                symbol = m.group('symbol')
                pending_huatai[(strategy, symbol)] = {
                    'ts_ms': ts_ms,
                    'price': to_float_or_none(m.group('price')),
                }
                continue

            # 接刀类 Step2 BUY SIGNAL
            m = RE_BUY_SIGNAL_STEP2.search(line)
            if m:
                strategy = m.group('strategy')
                fields = parse_signal_fields(m.group('rest'))
                symbol = fields.get('symbol') or fields.get('Symbol')
                if symbol:
                    key = (strategy, symbol)
                    sig = {'ts_ms': ts_ms, 'fields': fields}
                    pending_oid = pending_buy_sub_for_signal.pop(key, None)
                    if pending_oid and pending_oid in entries:
                        sub_ts = entries[pending_oid]['submit_ts_ms']
                        if sub_ts and ts_ms and abs(ts_ms - sub_ts) <= SIGNAL_MATCH_WINDOW_MS:
                            attach_signal_to_rec(entries[pending_oid], sig)
                            continue
                    pending_buy_signal[key] = sig
                continue

            # 标准 BUY SIGNAL
            m = RE_BUY_SIGNAL_STD.search(line)
            if m and 'Step2' not in line:
                strategy = m.group('strategy')
                fields = parse_signal_fields(m.group('rest'))
                symbol = fields.get('Symbol') or fields.get('symbol')
                if symbol:
                    key = (strategy, symbol)
                    sig = {'ts_ms': ts_ms, 'fields': fields}
                    pending_oid = pending_buy_sub_for_signal.pop(key, None)
                    if pending_oid and pending_oid in entries:
                        sub_ts = entries[pending_oid]['submit_ts_ms']
                        if sub_ts and ts_ms and abs(ts_ms - sub_ts) <= SIGNAL_MATCH_WINDOW_MS:
                            attach_signal_to_rec(entries[pending_oid], sig)
                            continue
                    pending_buy_signal[key] = sig
                continue

            # SELL SIGNAL
            m = RE_SELL_SIGNAL.search(line)
            if m:
                strategy = m.group('strategy')
                fields = parse_signal_fields(m.group('rest'))
                symbol = fields.get('Symbol') or fields.get('symbol')
                if symbol:
                    key = (strategy, symbol)
                    sig = {'ts_ms': ts_ms, 'fields': fields}
                    pending_oid = pending_sell_sub_for_signal.pop(key, None)
                    if pending_oid and pending_oid in closes:
                        sub_ts = closes[pending_oid]['submit_ts_ms']
                        if sub_ts and ts_ms and abs(ts_ms - sub_ts) <= SIGNAL_MATCH_WINDOW_MS:
                            attach_signal_to_rec(closes[pending_oid], sig)
                            continue
                    pending_sell_signal[key] = sig
                continue

            # Buy/Sell order submitted
            m = RE_ORDER_SUBMITTED.search(line)
            if m:
                strategy = m.group('strategy')
                if strategy in EXCLUDED_STRATEGIES:
                    # EODLiquidator 的 SELL 单仅记录 oid, 用于出仓类型判定
                    if strategy == 'EODLiquidator' and m.group('side').upper() == 'SELL':
                        eod_sell_oids.add(m.group('oid').rstrip(')'))
                    continue
                oid = m.group('oid').rstrip(')')
                symbol = m.group('symbol')
                side = m.group('side').upper()
                key = (strategy, symbol)

                if side == 'BUY':
                    sig = pending_buy_signal.pop(key, None)
                else:
                    sig = pending_sell_signal.pop(key, None)
                if sig and ts_ms and sig['ts_ms'] and abs(ts_ms - sig['ts_ms']) > SIGNAL_MATCH_WINDOW_MS:
                    sig = None

                # 没有 BUY SIGNAL 时, 用华泰下单做回退触发源
                signal_ts = sig['ts_ms'] if sig else None
                signal_fields = sig['fields'] if sig else {}
                if side == 'BUY' and not sig:
                    huatai = pending_huatai.pop(key, None)
                    if huatai and ts_ms and huatai['ts_ms'] and abs(ts_ms - huatai['ts_ms']) <= SIGNAL_MATCH_WINDOW_MS:
                        signal_ts = huatai['ts_ms']
                        signal_fields = {'_huatai_price': huatai['price']}

                rec = {
                    'strategy': strategy,
                    'symbol': symbol,
                    'side': side,
                    'submit_ts_ms': ts_ms,
                    'order_price': to_float_or_none(m.group('price')),
                    'signal_ts_ms': signal_ts,
                    'signal_fields': signal_fields,
                    'fills': {},
                }
                if side == 'BUY':
                    entries[oid] = rec
                    if sig is None:
                        pending_buy_sub_for_signal[key] = oid
                else:
                    closes[oid] = rec
                    if sig is None:
                        pending_sell_sub_for_signal[key] = oid
                continue

            # closeByEntryOrderId: 非 Hot 策略的出仓走这里, 没有 "Sell order submitted"
            m = RE_CLOSE_BY_ENTRY.search(line)
            if m:
                entry_oid = m.group('entry')
                close_oid = m.group('close')
                close_to_entry[close_oid] = entry_oid
                # 推断策略 + 符号
                entry_rec = entries.get(entry_oid)
                if entry_rec and close_oid not in closes:
                    strategy = entry_rec['strategy']
                    symbol = entry_rec['symbol']
                    key = (strategy, symbol)
                    sig = pending_sell_signal.pop(key, None)
                    if sig and ts_ms and sig['ts_ms'] and abs(ts_ms - sig['ts_ms']) > SIGNAL_MATCH_WINDOW_MS:
                        sig = None
                    rec = {
                        'strategy': strategy,
                        'symbol': symbol,
                        'side': 'SELL',
                        'submit_ts_ms': ts_ms,
                        'order_price': None,
                        'signal_ts_ms': sig['ts_ms'] if sig else None,
                        'signal_fields': sig['fields'] if sig else {},
                        'fills': {},
                    }
                    closes[close_oid] = rec
                    if sig is None:
                        pending_sell_sub_for_signal[key] = close_oid
                continue

            # 成交 (已成 or 部成已撤)
            if 'Status:已成' in line or 'Status:部成已撤' in line:
                m = RE_FILL.search(line)
                if not m:
                    continue
                oid = m.group('oid')
                pid = m.group('pid')
                symbol = m.group('symbol')
                side = m.group('side').upper()
                fill_ts_ms = ts_ms
                fill_price = to_float_or_none(m.group('fill_price'))
                fill_qty = int(m.group('fill_qty'))
                # 部分人工/经纪商成交 OrderID 为空, 合成一个唯一 oid 用于回退去重
                if not oid:
                    oid = f'manual:{fill_ts_ms}:{pid}:{symbol}'

                target = entries.get(oid) or closes.get(oid)
                if target is not None:
                    # OrderExecutor 收盘后会复发 已成 回报 (日志里紧跟 "Conflicting
                    # terminal report ignored"), 系统已丢弃, 解析时也忽略
                    if pid not in target['fills']:
                        target['fills'][pid] = {
                            'fill_ts_ms': fill_ts_ms,
                            'fill_price': fill_price,
                            'fill_qty': fill_qty,
                        }
                if side == 'SELL':
                    if not any(s['oid'] == oid for s in sell_fills_by_key[(pid, symbol)]):
                        sell_fills_by_key[(pid, symbol)].append({
                            'fill_ts_ms': fill_ts_ms,
                            'fill_price': fill_price,
                            'fill_qty': fill_qty,
                            'oid': oid,
                        })

    for k in sell_fills_by_key:
        sell_fills_by_key[k].sort(key=lambda x: x['fill_ts_ms'] or 0)

    return entries, closes, close_to_entry, sell_fills_by_key, hot_targets, eod_sell_oids


def lookup_hot_target(hot_targets, symbol, ref_ts_ms):
    """返回 (ts_ms, price) 元组, 找不到返回 (None, None)."""
    candidates = hot_targets.get(symbol, [])
    best = (None, None)
    for ts, price in candidates:
        if ts is None or ref_ts_ms is None:
            best = (ts, price)
            continue
        if ts <= ref_ts_ms:
            best = (ts, price)
    return best


COLUMNS = [
    '账户', '股票代码', '股票名称', '股票标签', '策略类别',
    '进仓触发时间', '进仓触发价格', '进仓委托时间', '进仓委托价格',
    '进仓成交时间', '进仓成交价格', '进仓数量',
    '出仓触发时间', '出仓触发价格', '出仓成交时间', '出仓成交价格', '出仓数量',
    '盈亏金额', '盈亏幅度', '进仓滑点', '出仓滑点',
    '出仓类型',
]


def build_rows(
    entries,
    closes,
    close_to_entry,
    sell_fills_by_key,
    hot_targets,
    eod_sell_oids,
    stock_names=None,
    include_unmatched_premarket_exits=False,
    premarket_exit_sells_by_key=None,
):
    """为每个 entry 的每个 ProductID 组装一行."""
    entry_to_close = {}
    for cid, eid in close_to_entry.items():
        entry_to_close.setdefault(eid, cid)

    # 已被回退匹配占用的 (pid, oid) — 同一 OrderID 在不同 ProductID 上是独立的 fill
    used_pid_oids = set()

    rows = []
    for entry_oid, entry in entries.items():
        if entry['strategy'] in EXCLUDED_STRATEGIES:
            continue
        if not entry['fills']:
            continue

        close_oid = entry_to_close.get(entry_oid)
        close = closes.get(close_oid) if close_oid else None

        hot_target = None
        hot_target_ts = None
        if entry['strategy'] == 'HotBreakoutStrategy':
            hot_target_ts, hot_target = lookup_hot_target(
                hot_targets, entry['symbol'], entry['submit_ts_ms'])
            # 若 entry 没有 BUY SIGNAL 时间, 用 "Added stock" 时间填触发时间
            if entry['signal_ts_ms'] is None and hot_target_ts is not None:
                entry['signal_ts_ms'] = hot_target_ts

        for pid, ef in entry['fills'].items():
            close_fill = None
            close_for_row = close
            exit_type = None
            if close and pid in close['fills']:
                close_fill = close['fills'][pid]
                if is_later_local_day(ef.get('fill_ts_ms'), close_fill.get('fill_ts_ms')):
                    exit_type = '隔夜仓出仓'
                else:
                    exit_type = '止损'
                if close_oid:
                    used_pid_oids.add((pid, close_oid))
            else:
                # 回退: 任何策略找不到对应出仓时, 关联同 (账户, 股票) 的 SELL 成交
                fb = _find_manual_sell_after(
                    sell_fills_by_key, pid, entry['symbol'], ef['fill_ts_ms'], used_pid_oids
                )
                if fb:
                    close_fill = {
                        'fill_ts_ms': fb['fill_ts_ms'],
                        'fill_price': fb['fill_price'],
                        'fill_qty': fb['fill_qty'],
                    }
                    used_pid_oids.add((pid, fb['oid']))
                    close_for_row = None
                    if fb['oid'] in eod_sell_oids:
                        exit_type = '收盘卖出'
                    elif is_later_local_day(ef.get('fill_ts_ms'), fb.get('fill_ts_ms')):
                        exit_type = '隔夜仓出仓'
                    else:
                        exit_type = '人工卖出'

            rows.append(_build_row(entry, ef, close_for_row, close_fill, pid, hot_target, exit_type, stock_names))

    # XLSX rows are entry-driven above. Premarket exits (before 09:30) can be
    # overnight-position liquidations, so they may have no same-day entry and
    # would otherwise disappear from the export.
    if include_unmatched_premarket_exits:
        if premarket_exit_sells_by_key is None:
            premarket_exit_sells_by_key = sell_fills_by_key
        for (pid, symbol), sell_fills in sorted(premarket_exit_sells_by_key.items()):
            for sf in sell_fills:
                if (pid, sf['oid']) in used_pid_oids:
                    continue
                if not is_premarket_exit_ts(sf.get('fill_ts_ms')):
                    continue
                close = closes.get(sf['oid'])
                close_fill = {
                    'fill_ts_ms': sf.get('fill_ts_ms'),
                    'fill_price': sf.get('fill_price'),
                    'fill_qty': sf.get('fill_qty'),
                }
                exit_type = '收盘卖出' if sf['oid'] in eod_sell_oids else '9:30前出仓'
                rows.append(_build_exit_only_row(pid, symbol, close, close_fill, exit_type, stock_names))
                used_pid_oids.add((pid, sf['oid']))

    return rows


def _find_manual_sell_after(sell_fills_by_key, pid, symbol, entry_fill_ts, used_pid_oids):
    candidates = sell_fills_by_key.get((pid, symbol), [])
    for sf in candidates:
        if (pid, sf['oid']) in used_pid_oids:
            continue
        if entry_fill_ts is None or (sf['fill_ts_ms'] or 0) >= entry_fill_ts - FILL_MATCH_TOLERANCE_MS:
            return sf
    return None


def _build_row(entry, entry_fill, close, close_fill, productId, hot_target=None, exit_type=None, stock_names=None):
    strategy = entry['strategy']
    entry_trigger_price = extract_entry_trigger_price(
        strategy, entry['signal_fields'], entry['order_price'], hot_target)

    exit_trigger_price = None
    exit_trigger_ts_ms = None
    if close:
        exit_trigger_price = extract_exit_trigger_price(strategy, close['signal_fields'])
        exit_trigger_ts_ms = close['signal_ts_ms']

    entry_fill_price = entry_fill.get('fill_price')
    entry_qty = entry_fill.get('fill_qty')
    exit_fill_price = close_fill.get('fill_price') if close_fill else None
    exit_fill_ts_ms = close_fill.get('fill_ts_ms') if close_fill else None
    exit_qty = close_fill.get('fill_qty') if close_fill else None
    exit_qty = close_fill.get('fill_qty') if close_fill else None

    entry_slip = None
    if entry_fill_price is not None and entry_trigger_price:
        entry_slip = round((entry_fill_price - entry_trigger_price) / entry_trigger_price * 100, 4)
    exit_slip = None
    if exit_fill_price is not None and exit_trigger_price:
        exit_slip = round((exit_fill_price - exit_trigger_price) / exit_trigger_price * 100, 4)

    pnl_amount = None
    pnl_pct = None
    if entry_fill_price is not None and exit_fill_price is not None and entry_qty:
        pnl_amount = round((exit_fill_price - entry_fill_price) * entry_qty, 2)
        if entry_fill_price > 0:
            pnl_pct = round((exit_fill_price - entry_fill_price) / entry_fill_price * 100, 4)

    return {
        '账户': productId,
        '股票代码': entry['symbol'],
        '股票名称': (stock_names or {}).get(str(entry['symbol']).zfill(6), ''),
        '股票标签': '',
        '策略类别': STRATEGY_LABEL_CN.get(strategy, strategy),
        '进仓触发时间': format_ts_ms(entry['signal_ts_ms']),
        '进仓触发价格': entry_trigger_price,
        '进仓委托时间': format_ts_ms(entry['submit_ts_ms']),
        '进仓委托价格': entry['order_price'],
        '进仓成交时间': format_ts_ms(entry_fill.get('fill_ts_ms')),
        '进仓成交价格': entry_fill_price,
        '进仓数量': entry_qty,
        '出仓触发时间': format_ts_ms(exit_trigger_ts_ms),
        '出仓触发价格': exit_trigger_price,
        '出仓成交时间': format_ts_ms(exit_fill_ts_ms),
        '出仓成交价格': exit_fill_price,
        '出仓数量': exit_qty,
        '盈亏金额': pnl_amount,
        '盈亏幅度': pnl_pct,
        '进仓滑点': entry_slip,
        '出仓滑点': exit_slip,
        '出仓类型': exit_type or '',
    }


def _build_exit_only_row(productId, symbol, close, close_fill, exit_type=None, stock_names=None):
    strategy = close['strategy'] if close else ''
    exit_trigger_price = None
    exit_trigger_ts_ms = None
    if close:
        exit_trigger_price = extract_exit_trigger_price(strategy, close['signal_fields'])
        exit_trigger_ts_ms = close['signal_ts_ms']

    exit_fill_price = close_fill.get('fill_price') if close_fill else None
    exit_fill_ts_ms = close_fill.get('fill_ts_ms') if close_fill else None

    exit_slip = None
    if exit_fill_price is not None and exit_trigger_price:
        exit_slip = round((exit_fill_price - exit_trigger_price) / exit_trigger_price * 100, 4)

    return {
        '账户': productId,
        '股票代码': symbol,
        '股票名称': (stock_names or {}).get(str(symbol).zfill(6), ''),
        '股票标签': '',
        '策略类别': STRATEGY_LABEL_CN.get(strategy, strategy) if strategy else '',
        '进仓触发时间': '',
        '进仓触发价格': '',
        '进仓委托时间': '',
        '进仓委托价格': '',
        '进仓成交时间': '',
        '进仓成交价格': '',
        '进仓数量': '',
        '出仓触发时间': format_ts_ms(exit_trigger_ts_ms),
        '出仓触发价格': exit_trigger_price,
        '出仓成交时间': format_ts_ms(exit_fill_ts_ms),
        '出仓成交价格': exit_fill_price,
        '出仓数量': exit_qty,
        '盈亏金额': '',
        '盈亏幅度': '',
        '进仓滑点': '',
        '出仓滑点': exit_slip,
        '出仓类型': exit_type or '',
    }


def _xlsx_col_name(index):
    name = ''
    while index:
        index, rem = divmod(index - 1, 26)
        name = chr(65 + rem) + name
    return name


def _xlsx_display_width(value):
    width = 0
    for ch in str(value or ''):
        width += 2 if unicodedata.east_asian_width(ch) in {'F', 'W'} else 1
    return width


def _xlsx_cell(ref, value, style=0):
    if value is None or value == '':
        return f'<c r="{ref}"' + (f' s="{style}"' if style else '') + '/>'
    text = html.escape(str(value), quote=False)
    style_attr = f' s="{style}"' if style else ''
    return f'<c r="{ref}" t="inlineStr"{style_attr}><is><t>{text}</t></is></c>'


def _xlsx_sheet_xml(rows):
    all_rows = [dict(zip(COLUMNS, COLUMNS))] + rows
    widths = []
    for col in COLUMNS:
        max_width = max(_xlsx_display_width(row.get(col, '')) for row in all_rows)
        widths.append(min(max(max_width + 2, 10), 30))

    cols_xml = ''.join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(widths, start=1)
    )
    row_xml = []
    for r_idx, row in enumerate(all_rows, start=1):
        cells = []
        for c_idx, col in enumerate(COLUMNS, start=1):
            cells.append(_xlsx_cell(f'{_xlsx_col_name(c_idx)}{r_idx}', row.get(col, ''), 1 if r_idx == 1 else 0))
        row_xml.append(f'<row r="{r_idx}">{"".join(cells)}</row>')

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" '
        'activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
        f'<cols>{cols_xml}</cols>'
        f'<sheetData>{"".join(row_xml)}</sheetData>'
        f'<autoFilter ref="A1:{_xlsx_col_name(len(COLUMNS))}{max(len(all_rows), 1)}"/>'
        '</worksheet>'
    )


def write_xlsx_without_openpyxl(rows, out_path):
    files = {
        '[Content_Types].xml': (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            '</Types>'
        ),
        '_rels/.rels': (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/>'
            '</Relationships>'
        ),
        'xl/workbook.xml': (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="策略订单" sheetId="1" r:id="rId1"/></sheets>'
            '</workbook>'
        ),
        'xl/_rels/workbook.xml.rels': (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            'Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
            'Target="styles.xml"/>'
            '</Relationships>'
        ),
        'xl/styles.xml': (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
            '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
            '<fills count="3"><fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FFE2F0D9"/><bgColor indexed="64"/></patternFill></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            '</styleSheet>'
        ),
        'xl/worksheets/sheet1.xml': _xlsx_sheet_xml(rows),
    }
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    with zipfile.ZipFile(out_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
        for name, content in files.items():
            zf.writestr(name, content)


LOG_FILE_DATE_RE = re.compile(r'algotrading_(?P<date>\d{8})\.log$')


def find_next_log_file(log_file):
    """Find the next later algotrading_YYYYMMDD.log in the same account folder."""
    directory = os.path.dirname(os.path.abspath(log_file))
    current = LOG_FILE_DATE_RE.search(os.path.basename(log_file))
    if not current:
        return None
    current_date = current.group('date')
    candidates = []
    try:
        names = os.listdir(directory)
    except OSError:
        return None
    for name in names:
        m = LOG_FILE_DATE_RE.search(name)
        if not m:
            continue
        date = m.group('date')
        if date > current_date:
            candidates.append((date, os.path.join(directory, name)))
    if not candidates:
        return None
    return sorted(candidates)[0][1]


def find_log_file_for_date(log_file, date):
    """Find algotrading_YYYYMMDD.log for the same account folder."""
    directory = os.path.dirname(os.path.abspath(log_file))
    path = os.path.join(directory, f'algotrading_{date}.log')
    return path if os.path.exists(path) else None


def merge_sell_fills(*sell_maps):
    merged = defaultdict(list)
    for sell_map in sell_maps:
        for key, fills in sell_map.items():
            merged[key].extend(fills)
    for key in merged:
        merged[key].sort(key=lambda x: x['fill_ts_ms'] or 0)
    return merged


def is_date_arg(value):
    return bool(re.fullmatch(r'\d{8}', str(value or '')))


def default_output_for_date(date):
    return os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        f'parse_order_classification_{date}.xlsx',
    )


def expand_date_to_log_files(date, base_dir=None, accounts=DEFAULT_ACCOUNT_DIRS):
    if base_dir is None:
        base_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'logs')
    files = []
    missing = []
    for account in accounts:
        path = os.path.join(base_dir, account, f'algotrading_{date}.log')
        if os.path.exists(path):
            files.append(path)
        else:
            missing.append(path)
    if missing:
        raise FileNotFoundError(
            '找不到以下默认账户日志文件:\n' + '\n'.join(missing)
        )
    return files


def write_xlsx(log_files, out_path, stock_names_path=None, next_exit_date=None):
    try:
        from openpyxl import Workbook
    except ModuleNotFoundError:
        Workbook = None

    wb = None
    ws = None
    if Workbook is not None:
        wb = Workbook()
        ws = wb.active
        ws.title = "策略订单"
        ws.append(COLUMNS)

    # 默认在脚本同目录找 stock_names.xlsx
    if stock_names_path is None:
        default = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'stock_names.xlsx')
        stock_names_path = default if os.path.exists(default) else None
    stock_names = load_stock_names(stock_names_path)

    all_rows = []
    parsed_cache = {}

    def parse_cached(path):
        abspath = os.path.abspath(path)
        if abspath not in parsed_cache:
            parsed_cache[abspath] = parse_log_for_xlsx(path)
        return parsed_cache[abspath]

    for log_file in log_files:
        entries, closes, c2e, sells, hot_targets, eod_oids = parse_cached(log_file)
        combined_closes = dict(closes)
        combined_c2e = dict(c2e)
        combined_sells = sells
        combined_eod_oids = set(eod_oids)

        if next_exit_date:
            next_log = find_log_file_for_date(log_file, next_exit_date)
            if next_log:
                _, next_closes, next_c2e, next_sells, _, next_eod_oids = parse_cached(next_log)
                combined_closes.update(next_closes)
                combined_c2e.update(next_c2e)
                combined_sells = merge_sell_fills(sells, next_sells)
                combined_eod_oids.update(next_eod_oids)
            else:
                print(
                    f"提示: 未找到 {os.path.basename(os.path.dirname(os.path.abspath(log_file)))} "
                    f"账户的次日日志 algotrading_{next_exit_date}.log，跳过隔夜仓补全",
                    file=sys.stderr,
                )

        all_rows.extend(build_rows(
            entries,
            combined_closes,
            combined_c2e,
            combined_sells,
            hot_targets,
            combined_eod_oids,
            stock_names,
        ))

    all_rows.sort(key=lambda r: (
        r['股票代码'],
        r['进仓委托时间'] or r['进仓成交时间'] or '',
        str(r['账户']),
    ))
    if Workbook is None:
        write_xlsx_without_openpyxl(all_rows, out_path)
    else:
        for r in all_rows:
            ws.append([r[c] for c in COLUMNS])
        wb.save(out_path)
    print(f"已写入 {out_path} ({len(all_rows)} 行)")


# =========================================================================
# 文本模式 classification 报告 (保留原有)
# =========================================================================

def analyze_log(log_file):
    """解析单个 algotrading 日志, 返回 {filled_orders, cat1, cat2, cat3}."""
    order_strategy = {}
    order_submit_price = {}
    order_submit_ts = {}
    order_submit_symbol = {}
    order_submit_ms = {}
    close_to_entry = {}
    json_state = {}
    hot_breakout_targets = defaultdict(list)

    re_submit = re.compile(
        r'\[(?P<strategy>\w+(?:Strategy|Liquidator))\] '
        r'(?P<side>Buy|Sell) order submitted: '
        r'(?P<symbol>\S+) (?P<qty>\d+) @ (?P<price>[\d.]+) '
        r'\(order_id: (?P<oid>\S+?)\)'
    )
    re_close = re.compile(
        r'closeByEntryOrderId submitted \| '
        r'entry_order_id=(?P<entry>\S+) \| '
        r'close_order_id=(?P<close>\S+)'
    )
    re_zmq_orders = re.compile(r'\[ZMQ\] Sent response: (\{.*"orders":\[.*\}\s*)$')
    re_hot_breakout_add = re.compile(
        r'\[HotBreakoutStrategy\] Added stock: (?P<symbol>\S+) with target price: (?P<price>[\d.]+)'
    )

    with open(log_file) as f:
        for line in f:
            ts_ns = parse_ts_ns(line)

            m = re_submit.search(line)
            if m:
                oid = m.group('oid').rstrip(')')
                order_strategy[oid] = m.group('strategy')
                order_submit_price[oid] = m.group('price')
                order_submit_ts[oid] = ts_ns
                order_submit_symbol[oid] = m.group('symbol')
                order_submit_ms[oid] = parse_log_ts_ms(line)
                continue

            m = re_close.search(line)
            if m:
                cid = m.group('close')
                close_to_entry[cid] = m.group('entry')
                order_submit_ms[cid] = parse_log_ts_ms(line)
                continue

            m = re_hot_breakout_add.search(line)
            if m:
                hot_breakout_targets[m.group('symbol')].append(
                    (ts_ns, m.group('price'))
                )
                continue

            m = re_zmq_orders.search(line)
            if m:
                try:
                    payload = json.loads(m.group(1))
                except json.JSONDecodeError:
                    continue
                for od in payload.get('orders', []):
                    rid = od.get('row_id')
                    if rid:
                        json_state[rid] = od

    for rid, od in json_state.items():
        if rid not in order_strategy and od.get('strategy_name'):
            order_strategy[rid] = od['strategy_name']
    for close_id, entry_id in close_to_entry.items():
        if close_id not in order_strategy and entry_id in order_strategy:
            order_strategy[close_id] = order_strategy[entry_id]

    def get_hot_breakout_target(symbol, ref_ts_ns):
        adds = hot_breakout_targets.get(symbol, [])
        best = None
        for ts, price in adds:
            if ts is None or ref_ts_ns is None:
                best = price
                continue
            if ts <= ref_ts_ns:
                best = price
        return best or ''

    def lookup_trigger_and_order_px(order_id, side):
        od = json_state.get(order_id)
        if od is None:
            entry_id = close_to_entry.get(order_id)
            if entry_id:
                od = json_state.get(entry_id)

        trigger = ''
        order_px = ''
        if od is not None:
            if side == 'BUY':
                trigger = od.get('buy_trigger_price')
                order_px = od.get('buy_order_price')
            else:
                trigger = od.get('sell_trigger_price')
                order_px = od.get('sell_order_price')
            trigger = '' if trigger is None else str(trigger)
            order_px = '' if order_px is None else str(order_px)

        if not order_px:
            order_px = order_submit_price.get(order_id, '')

        strategy = order_strategy.get(order_id, '')
        if strategy == 'HotBreakoutStrategy':
            ref_ts = order_submit_ts.get(order_id)
            if ref_ts is None:
                entry_id = close_to_entry.get(order_id)
                ref_ts = order_submit_ts.get(entry_id) if entry_id else None
            symbol = ''
            if od is not None:
                symbol = od.get('symbol', '') or ''
            if not symbol:
                symbol = order_submit_symbol.get(order_id, '') or ''
            user_target = get_hot_breakout_target(symbol, ref_ts) if symbol else ''
            if user_target:
                trigger = user_target

        return trigger, order_px

    filled_orders = {}
    with open(log_file) as f:
        for line in f:
            if 'Status:已成' not in line and 'Status:部成已撤' not in line:
                continue
            m = re.search(
                r'OrderID:(\S+) \| ProductID:(\S+) \| Symbol:(\S+) \| Side:(\S+) \| Status:(\S+)',
                line,
            )
            if not m:
                continue
            order_id = m.group(1)
            symbol = m.group(3)
            side = m.group(4)
            status = m.group(5)

            filled_qty_m = re.search(r'FilledQty:(\d+)', line)
            filled_price_m = re.search(r'FilledPrice:([\d.]+)', line)
            qty_m = re.search(r' Qty:(\d+)', line)
            time_m = re.search(r'^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})', line)
            ts_full_m = re.match(
                r'^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2}):(\d{2})\.(\d{1,9})', line
            )
            time_ms = None
            if ts_full_m:
                Y, Mo, D, h, mi, s = (int(ts_full_m.group(i)) for i in range(1, 7))
                frac = ts_full_m.group(7).ljust(9, '0')[:9]
                ms = int(frac) // 1_000_000
                dt_utc = datetime(Y, Mo, D, h, mi, s, ms * 1000, tzinfo=timezone.utc)
                time_ms = int(dt_utc.timestamp() * 1000) - 8 * 3600 * 1000

            key = (order_id, symbol, side)
            if key not in filled_orders:
                filled_orders[key] = {
                    'order_id': order_id,
                    'symbol': symbol,
                    'side': side,
                    'status': status,
                    'filled_price': filled_price_m.group(1) if filled_price_m else '',
                    'qty': qty_m.group(1) if qty_m else '',
                    'filled_qty': filled_qty_m.group(1) if filled_qty_m else '',
                    'time': time_m.group(1) if time_m else '',
                    'time_ms': time_ms,
                }

    def is_program_order(order_id):
        if not order_id.isdigit():
            return False
        return order_strategy.get(order_id, '') not in HOT_STRATEGIES

    symbol_orders = defaultdict(lambda: {'BUY': [], 'SELL': []})
    for (order_id, symbol, side), info in filled_orders.items():
        info['is_program'] = is_program_order(order_id)
        info['strategy'] = order_strategy.get(order_id, '(人工)')
        trigger, order_px = lookup_trigger_and_order_px(order_id, side)
        info['trigger_price'] = trigger
        info['order_price'] = order_px
        info['submit_ms'] = order_submit_ms.get(order_id)
        symbol_orders[symbol][side].append(info)

    cat1, cat2, cat3 = [], [], []
    for symbol, sides in sorted(symbol_orders.items()):
        buys, sells = sides['BUY'], sides['SELL']
        if not buys and not sells:
            continue
        entry = {'symbol': symbol, 'buys': buys, 'sells': sells}
        has_program = any(o['is_program'] for o in buys + sells)
        has_manual = any(not o['is_program'] for o in buys + sells)
        if has_program and not has_manual:
            cat1.append(entry)
        elif has_manual and not has_program:
            cat2.append(entry)
        else:
            cat3.append(entry)

    return {
        'filled_orders': filled_orders,
        'cat1': cat1,
        'cat2': cat2,
        'cat3': cat3,
    }


def print_text_report(result):
    cat1, cat2, cat3 = result['cat1'], result['cat2'], result['cat3']
    filled_orders = result['filled_orders']

    def print_orders(orders, label):
        for o in orders:
            prog_label = "程序" if o['is_program'] else "人工"
            trigger_str = f"Trigger:{o['trigger_price']}" if o['trigger_price'] else "Trigger:-"
            order_px_str = f"OrderPx:{o['order_price']}" if o['order_price'] else "OrderPx:-"
            print(
                f"    {label} | {o['time']} | {o['order_id'][:20]}... | {o['strategy']} | "
                f"{trigger_str} | {order_px_str} | Filled:{o['filled_price']} | "
                f"Qty:{o['filled_qty']} | {o['status']} | [{prog_label}]"
            )

    sections = [
        ("分类1: 买卖都是程序下单", cat1),
        ("分类2: 买卖都是人工下单", cat2),
        ("分类3: 买卖既有程序也有人工", cat3),
    ]
    for i, (title, items) in enumerate(sections):
        if i > 0:
            print()
        print("=" * 110)
        print(f"{title} ({len(items)} 只股票)")
        print("=" * 110)
        for e in items:
            print(f"\n  [{e['symbol']}]")
            for o in e['buys']:
                print_orders([o], 'BUY ')
            for o in e['sells']:
                print_orders([o], 'SELL')

    program_orders_with_trigger = sum(
        1 for info in filled_orders.values()
        if info['is_program'] and info['trigger_price']
    )
    program_orders_total = sum(1 for info in filled_orders.values() if info['is_program'])

    print(f"\n=== 汇总 ===")
    print(f"总股票数: {len(cat1) + len(cat2) + len(cat3)}")
    print(f"  分类1 (程序买+程序卖): {len(cat1)}")
    print(f"  分类2 (人工买+人工卖): {len(cat2)}")
    print(f"  分类3 (混合): {len(cat3)}")
    print(f"程序订单触发价匹配: {program_orders_with_trigger}/{program_orders_total}")


def main():
    parser = argparse.ArgumentParser(
        formatter_class=argparse.RawDescriptionHelpFormatter,
        description=__doc__,
    )
    parser.add_argument(
        'logs',
        nargs='+',
        help='日期(如 20260408) 或 algotrading 日志文件路径(可多个)',
    )
    parser.add_argument('--xlsx', metavar='OUT', help='输出 XLSX 路径(日期模式下可省略)')
    parser.add_argument('--stock-names', metavar='PATH', default=None,
                        help='stock_names.xlsx 路径(默认: 脚本同目录的 stock_names.xlsx)')
    parser.add_argument('--next-date', metavar='YYYYMMDD', default=None,
                        help='可选: 指定用于补隔夜仓出仓的次日日志日期')
    parser.add_argument('--no-next-day-exits', action='store_true',
                        help='兼容旧参数: 不补隔夜仓出仓')
    parser.add_argument('--log-root', metavar='DIR', default=None,
                        help='日期模式下的日志根目录(默认: 脚本同目录/logs)')
    args = parser.parse_args()
    if args.next_date and not is_date_arg(args.next_date):
        sys.exit('--next-date 必须是 YYYYMMDD，例如 20260409')

    date_mode = len(args.logs) == 1 and is_date_arg(args.logs[0])
    if date_mode:
        date = args.logs[0]
        try:
            log_files = expand_date_to_log_files(date, args.log_root)
        except FileNotFoundError as exc:
            sys.exit(str(exc))
        out_path = args.xlsx or default_output_for_date(date)
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        write_xlsx(
            log_files,
            out_path,
            args.stock_names,
            next_exit_date=None if args.no_next_day_exits else args.next_date,
        )
    elif args.xlsx:
        write_xlsx(
            args.logs,
            args.xlsx,
            args.stock_names,
            next_exit_date=None if args.no_next_day_exits else args.next_date,
        )
    else:
        if len(args.logs) != 1:
            sys.exit('文本模式只接受单个日志文件; 多文件请加 --xlsx')
        result = analyze_log(args.logs[0])
        print_text_report(result)


if __name__ == '__main__':
    main()
