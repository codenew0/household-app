"""カード・決済サービスの利用明細（CSV・メール）の読み取りと、家計の明細との照合。

利用明細の1行 = {'date': date, 'description': 利用先, 'amount': 金額(int), 'source': 取得元}
"""
import csv
import datetime
import io
import re
import unicodedata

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
        date_index = next((i for i, cell in enumerate(cells) if parse_date(cell) and len(cell.strip()) <= 20), None)
        if date_index is None:
            continue
        description_index = next((i for i in range(date_index + 1, len(cells))
                                  if cells[i].strip() and parse_money(cells[i]) is None), None)
        if description_index is None:
            continue
        amount = next((parse_money(cell) for cell in cells[description_index + 1:]
                       if parse_money(cell) is not None), None)
        if amount is None or amount == 0:
            continue
        rows.append({'date': parse_date(cells[date_index]), 'description': clean(cells[description_index]),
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
    """列の対応（profile）を使ってCSVを読む。

    profile の各値は 見出し名のリスト（PRESET_PROFILES）か、1から数えた列番号。
    """
    table = parse_csv_rows(text)
    keys = ('date', 'description', 'amount')
    if all(isinstance(profile[key], int) for key in keys):
        start, columns = 0, {key: profile[key] - 1 for key in keys}
    else:
        header, columns = find_header(table, {key: profile[key] for key in keys})
        if header is None:
            raise ValueError('CSVの見出し（日付・利用先・金額の列名）が見つかりません。'
                             '「その他のCSV」で列を指定してください。')
        start = header + 1
    rows = []
    for cells in table[start:]:
        if max(columns.values()) >= len(cells):
            continue
        date = parse_date(cells[columns['date']])
        amount = parse_money(cells[columns['amount']])
        if date is None or amount is None or amount == 0:
            continue  # 見出し・入金・合計などの行
        rows.append({'date': date, 'description': clean(cells[columns['description']]),
                     'amount': amount, 'source': source})
    return rows


def clean(text):
    return ' '.join(unicodedata.normalize('NFKC', str(text or '')).split())


def reconcile(statement, entries, tolerance_days=3):
    """利用明細と家計の明細を、金額が同じで日付が近いもの同士で対応づける。

    entries: [{'date', 'amount', 'method', ...}]（照合する支払方法の明細と、支払方法が空欄の明細）
    method が空欄の明細は、同じ支払方法の明細で対応が無い時だけ使う。

    Returns:
        matched: [(明細の行, 家計の明細)]
        missing: 家計に無い利用明細（入力漏れの候補）
        extra: 利用明細に無い家計の明細（支払方法が一致するものだけ）
    """
    used, matched, missing = set(), [], []
    for row in sorted(statement, key=lambda item: (item['date'], item['amount'])):
        def candidates(blank_method):
            return [(abs((entry['date'] - row['date']).days), index) for index, entry in enumerate(entries)
                    if index not in used and entry['amount'] == row['amount']
                    and (not entry['method']) == blank_method
                    and abs((entry['date'] - row['date']).days) <= tolerance_days]
        found = candidates(False) or candidates(True)
        if found:
            _, index = min(found)
            used.add(index)
            matched.append((row, entries[index]))
        else:
            missing.append(row)
    if statement:
        first, last = min(row['date'] for row in statement), max(row['date'] for row in statement)
        extra = [entry for index, entry in enumerate(entries)
                 if index not in used and entry['method'] and first <= entry['date'] <= last]
    else:
        extra = []
    return matched, missing, sorted(extra, key=lambda entry: entry['date'])
