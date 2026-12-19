"""カード・決済サービスの利用明細（CSV・メール）の読み取りと、家計の明細との照合。

利用明細の1行 = {'date': date, 'description': 利用先, 'amount': 金額(int), 'source': 取得元}
"""
import csv
import datetime
import io
import re
import unicodedata
from collections import defaultdict
from itertools import islice

from models.master_data import clean_name as clean
from models.receipts import group_receipt_entries

# 汎用CSVのひな形。列は見出し名（1行目などにある列名）か、1から数えた列番号で指定する。
PRESET_PROFILES = {
    'PayPay': {'date': ['取引日', '取引日時'], 'description': ['取引先', '取引内容'],
               'amount': ['出金金額（円）', '出金金額(円)', '出金金額']},
}

_DATE = re.compile(r'(\d{2,4})\s*[/\-.年]\s*(\d{1,2})\s*[/\-.月]\s*(\d{1,2})')


def read_text(path):
    """UTF-8（BOM付き含む）かShift_JISのテキストを読む。"""
    with open(path, 'rb') as stream:
        raw = stream.read()
    for encoding in ('utf-8-sig', 'cp932'):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode('cp932', errors='replace')


def parse_date(text):
    match = _DATE.search(unicodedata.normalize('NFKC', str(text or '')))
    if not match:
        return None
    year, month, day = (int(value) for value in match.groups())
    if year < 100:
        year += 2000
    try:
        return datetime.date(year, month, day)
    except ValueError:
        return None


def parse_money(text):
    """'1,234' '¥1,234' '1234円' '-500' → 整数。数字が無ければNone。"""
    value = unicodedata.normalize('NFKC', str(text or '')).strip()
    value = value.replace(',', '').replace('¥', '').replace('円', '').replace(' ', '')
    if value.startswith('(') and value.endswith(')'):
        value = '-' + value[1:-1]
    return int(value) if re.fullmatch(r'-?\d+', value) else None


def parse_csv_rows(text):
    return [row for row in csv.reader(io.StringIO(text)) if any(cell.strip() for cell in row)]


def parse_smbc_csv(text, source='三井住友カード'):
    """三井住友カード（Vpass）の利用明細CSV。

    1行目のカード名義・末尾の合計行など、日付で始まらない行は読み飛ばす。
    列の並びは版によって違うため、日付の後の最初の文字列を利用先、
    その後の最初の金額を利用金額として読む。
    """
    rows = []
    for cells in parse_csv_rows(text):
        date = next(((i, value) for i, cell in enumerate(cells)
                     if len(cell.strip()) <= 20 and (value := parse_date(cell))), None)
        if date is None:
            continue
        date_index, purchase = date
        description_index = next((i for i in range(date_index + 1, len(cells))
                                  if cells[i].strip() and parse_money(cells[i]) is None), None)
        if description_index is None:
            continue
        amount = next((value for cell in cells[description_index + 1:]
                       if (value := parse_money(cell)) is not None), None)
        if amount is None or amount == 0:
            continue
        rows.append({'date': purchase, 'description': clean(cells[description_index]),
                     'amount': amount, 'source': source})
    return rows


def find_header(table, names):
    """見出し行を探し、{指定名: 列番号(0始まり)} を返す。"""
    for row_index, row in enumerate(table[:15]):
        normalized = [unicodedata.normalize('NFKC', cell).strip() for cell in row]
        found = {}
        for key, candidates in names.items():
            for candidate in candidates:
                candidate = unicodedata.normalize('NFKC', candidate)
                if candidate in normalized:
                    found[key] = normalized.index(candidate)
                    break
        if len(found) == len(names):
            return row_index, found
    return None, None


def parse_profile_csv(text, profile, source):
    return list(iter_profile_rows(parse_csv_rows(text), profile, source))


def iter_profile_rows(table, profile, source):
    """列の対応（profile）を使ってCSVを読む。

    profile の各値は 見出し名のリスト（PRESET_PROFILES）か、1から数えた列番号。
    """
    keys = ('date', 'description', 'amount')
    if all(isinstance(profile[key], int) for key in keys):
        start, columns = 0, {key: profile[key] - 1 for key in keys}
    else:
        header, columns = find_header(table, {key: profile[key] for key in keys})
        if header is None:
            raise ValueError('CSVの見出し（日付・利用先・金額の列名）が見つかりません。'
                             '「その他のCSV」で列を指定してください。')
        start = header + 1
    last_column = max(columns.values())
    for cells in islice(table, start, None):
        if last_column >= len(cells):
            continue
        date = parse_date(cells[columns['date']])
        amount = parse_money(cells[columns['amount']])
        if date is None or amount is None or amount == 0:
            continue  # 見出し・入金・合計などの行
        yield {'date': date, 'description': clean(cells[columns['description']]),
               'amount': amount, 'source': source}


def _match_amount(rows, candidates, tolerance_days):
    """同額の2つの時系列から、利用明細と家計の行番号の組を返す。

    日付順が交差する2組は、相手を交換しても許容日数を超えず、日差の合計も増えない。
    このため両方を日付順に並べ、各行を使うか見送るかを順に比較できる。
    """
    # 各列に、そこまでの最良の (一致件数, 方法一致件数, -日差合計) と対応履歴を持つ。
    previous = [((0, 0, 0), None)] * (len(candidates) + 1)
    for row_index, row in rows:
        current = [previous[0]]
        for column, (entry_index, entry) in enumerate(candidates, 1):
            best, path = previous[column]  # この利用明細を見送る場合
            if current[-1][0] > best:
                best, path = current[-1]  # この家計の明細を見送る場合
            days = abs((entry['date'] - row['date']).days)
            if days <= tolerance_days:
                (count, methods, proximity), prefix = previous[column - 1]
                score = (count + 1, methods + bool(entry['method']), proximity - days)
                if score > best:
                    best = score
                    path = (row_index, entry_index, prefix)
            current.append((best, path))
        previous = current

    path = previous[-1][1]
    while path:
        row_index, entry_index, path = path
        yield row_index, entry_index


def _match_windows(rows, entries, tolerance, candidates):
    """同額でも日付の候補範囲が重ならない取引は、別々の小さな照合問題として扱う。"""
    entries.sort(key=lambda pair: (pair[1]['date'], not pair[1]['method']))
    days = [entry['date'].toordinal() for _, entry in entries]
    left = right = start = end = 0
    group = []
    for item in rows:
        row = item[1]
        day = row['date'].toordinal()
        while left < len(days) and days[left] < day - tolerance:
            left += 1
        right = max(right, left)
        while right < len(days) and days[right] <= day + tolerance:
            right += 1
        if candidates is not None:
            candidates[id(row)] = [entry for _, entry in entries[left:right]]
        if left == right:
            continue
        if group and left >= end:
            yield from _match_amount(group, entries[start:end], tolerance)
            group = []
        if not group:
            start = left
        group.append(item)
        end = right
    if group:
        yield from _match_amount(group, entries[start:end], tolerance)


def reconcile(statement, entries, tolerance_days=3, *, candidates=None):
    """利用明細と家計の明細を、金額が同じで日付が近いもの同士で対応づける。

    entries: [{'date', 'amount', 'method', ...}]（照合する支払方法の明細と、支払方法が空欄の明細）
    candidates: 指定時は、利用明細の id(row) ごとに同額・許容日内の候補を格納する。
        日付・利用先・金額が完全に同じ取引も、別々の利用明細として扱う。
    一致件数を最大にし、同数なら支払方法の一致が多く、日付のずれが小さい組を優先する。

    Returns:
        matched: [(明細の行, 家計の明細)]
        missing: 家計に無い利用明細（入力漏れの候補）
        extra: 利用明細に無い家計の明細（支払方法が一致するものだけ）
    """
    if candidates is not None:
        candidates.clear()
    ordered = sorted(statement, key=lambda item: (item['date'], item['amount']))
    if not ordered:
        return [], [], []
    entries = group_receipt_entries(entries)
    rows_by_amount = defaultdict(list)
    entries_by_amount = defaultdict(list)
    for index, row in enumerate(ordered):
        rows_by_amount[row['amount']].append((index, row))
    for index, entry in enumerate(entries):
        if entry['amount'] in rows_by_amount:
            entries_by_amount[entry['amount']].append((index, entry))

    assignments = {}
    for amount, rows in rows_by_amount.items():
        if amount in entries_by_amount:
            assignments.update(_match_windows(rows, entries_by_amount[amount], tolerance_days, candidates))

    matched = [(row, entries[assignments[i]]) for i, row in enumerate(ordered) if i in assignments]
    missing = [row for i, row in enumerate(ordered) if i not in assignments]
    used = set(assignments.values())
    first, last = ordered[0]['date'], ordered[-1]['date']
    extra = [entry for i, entry in enumerate(entries)
             if i not in used and entry['method'] and first <= entry['date'] <= last]
    return matched, missing, sorted(extra, key=lambda entry: entry['date'])
