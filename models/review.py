"""明細の見直し候補、CSV差分、月締め前の集計。いずれも読み取りのみ。"""
from collections import defaultdict
import calendar
import datetime as dt
import hashlib
import json
from statistics import median

from config import parse_amount
from models.master_data import name_key
from models.transactions import RECEIPT_PREFIX, cash_amount, is_pending, normalize, validate


def duplicate_signature(date, row):
    # 取込時は同一レシートの別分類が同額でも重複扱いにしない。
    return date, name_key(row[0]), parse_amount(row[1])


def duplicate_positions(manager, imported, include_existing):
    """CSV内での順番を保ち、同じ内容の行も個別に選べるよう位置で返す。"""
    seen = set()
    # 同日以外の明細は比較対象にならない。全期間の行の正規化・署名の保持を避ける。
    dates = {parsed[:3] for key in imported if (parsed := manager._parse_key(key))} if include_existing else set()
    for existing, data in ((True, manager.data), (False, imported)):
        if existing and not dates:
            continue
        for key, rows in data.items():
            parsed = manager._parse_key(key)
            if not parsed or (existing and parsed[:3] not in dates):
                continue
            for index, raw in enumerate(rows):
                row = normalize(raw)
                signature = duplicate_signature(parsed[:3], row)
                if row[6].startswith(RECEIPT_PREFIX):
                    signature += (row[6], parsed[3])
                if signature in seen and not existing:
                    yield key, index
                seen.add(signature)


def import_monthly_totals(manager, imported, start, end, mode):
    """既存かCSVに明細のある月ごとに、取込前後の (明細数, 確定支出, 確定収入) を返す。"""
    def totals(data):
        monthly = defaultdict(lambda: [0, 0, 0])
        for key, rows in data.items():
            parsed = manager._parse_key(key)
            if not rows or not parsed or not start <= parsed[:2] <= end:
                continue
            month = monthly[parsed[:2]]
            month[0] += len(rows)
            month[1 if parsed[2] else 2] += sum(map(cash_amount, rows))
        return monthly
    before, new = totals(manager.data), totals(imported)
    result = {}
    for month in sorted(before.keys() | new.keys()):
        old, incoming = tuple(before[month]), tuple(new[month])
        after = tuple(a + b for a, b in zip(old, incoming)) if mode == 'append' else incoming
        result[month] = old, after
    return result


def import_totals(manager, imported, start, end, mode):
    """対象期間の (明細数, 確定支出, 確定収入) を取込前・後で返す。"""
    monthly = import_monthly_totals(manager, imported, start, end, mode)
    return sum_monthly_totals(monthly)


def sum_monthly_totals(monthly):
    return tuple(tuple(sum(pair[side][i] for pair in monthly.values()) for i in range(3))
                 for side in (0, 1))


def review_id(key, index, row, reasons):
    """内容や理由が変わった明細は、改めて確認の対象にする。"""
    payload = json.dumps([key, index, row, reasons], ensure_ascii=False)
    return hashlib.sha256(payload.encode()).hexdigest()


def review_entries(manager, today=None):
    """全期間の (日付, キー, 行番号, 明細, 理由一覧)。候補は自動修正しない。"""
    today = today or dt.date.today()
    entries = []
    repeats = defaultdict(list)
    reasons = defaultdict(list)
    for year, month, day, column, rows in manager.iter_cells():
        key = f'{year}-{month}-{day}-{column}'
        for index, raw in enumerate(rows):
            row = normalize(raw)
            ref = (key, index)
            try:
                date = dt.date(year, month, day or int(row[7] or 1))
            except ValueError:
                date = dt.date(year, month, 1)
                reasons[ref].append('日付が不正')
            entries.append((date, key, index, row))
            try:
                validate(row)
            except ValueError as error:
                reasons[ref].append(str(error))
            if is_pending(row) and (today - date).days >= 30:
                reasons[ref].append('30日以上未確定')
            if day:
                if not row[4].strip() and cash_amount(row, include_pending=True):
                    reasons[ref].append('支払方法なし')
                repeats[duplicate_signature(date, row)].append((ref, row[6]))
    for group in repeats.values():
        if len(group) < 2:
            continue
        ids = {identity for _, identity in group}
        if len(ids) == 1 and next(iter(ids)).startswith(RECEIPT_PREFIX):
            continue
        recurring = '' in ids and any(i and not i.startswith(RECEIPT_PREFIX) for i in ids)
        for ref, _ in group:
            reasons[ref].append('定期支払いと手入力の重複候補' if recurring else '重複候補')
    # 直近12件の確定済み利用前金額と比較。値引きや少額の揺れは候補にしない。
    history = defaultdict(list)
    results = []
    for date, key, index, row in sorted(entries):
        ref = key, index
        if manager._parse_key(key)[2] and row[0].strip():
            values = history[name_key(row[0])]
            gross = parse_amount(row[1])
            if len(values) >= 3:
                usual = int(median(values[-12:]))
                if gross >= max(3 * usual, usual + 1000):
                    reasons[ref].append(f'高額（通常 {usual:,}円）')
            if not is_pending(row) and gross > 0:
                values.append(gross)
        if reasons[ref]:
            results.append((date, key, index, row, reasons[ref]))
    return results[::-1]


def closing_summary(manager, year, month):
    """支払い月ベースで照合。請求だけが記録された日も、差額として提示する。"""
    first = dt.date(year, month, 1)
    last = dt.date(year, month, calendar.monthrange(year, month)[1])
    pending = sum(is_pending(row) for *_, rows in manager.iter_cells(year, month) for row in rows)
    return pending, manager.billing_totals(first, last)
