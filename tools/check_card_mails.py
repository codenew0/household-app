"""export_card_mails.py で書き出したカード利用メールと家計の明細を照合する（分析のみ・保存しない）。

使い方:
    python tools/check_card_mails.py household_json/mail_import/card_mails_YYYYMMDD.csv

出力（同じフォルダ）: check_result.json（照合結果。apply_card_mail_fixes.py が使う）
"""
import collections
import csv
import datetime
import itertools
import json
import os
import re
import sys
import unicodedata

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from models.data_manager import DataManager  # noqa: E402
from models.master_data import name_key  # noqa: E402

TOLERANCE_DAYS = 3
# 前払い・残高へのチャージ（チャージ先での個別の支払いを家計に入れていれば、追加すると二重になる）
CHARGE = re.compile(r'スイカ|SUICA|ﾓﾊﾞｲﾙｽｲｶ|モバイルスイカ|パスモ|PASMO|チャージ|PAYPAY|ペイペイ|KYASH|キャッシュ|'
                    r'ICOCA|イコカ|ナナコ|NANACO|ワオン|WAON|エディ|EDY|ギフトカ-ド|ギフトカード|LINE ?PAY', re.I)


# 支払先の系統（メールの表記と家計の表記の両方に出る語）
FAMILIES = {
    'amazon': ('AMAZON', 'アマゾン'),
    'apple': ('APPLE', 'アップル', 'アツプル', 'ICLOUD', 'APPSTORE', 'ITUNES'),
    'nintendo': ('NINTENDO', '任天堂', 'ニンテンド'),
    'energy': ('シン・エナジ', 'シンエナジ', 'エナジ-', 'エナジー', '電気'),
    'water': ('水道',),
    'docomo': ('ドコモ', 'DOCOMO'),
    'google': ('GOOGLE', 'グーグル'),
    'steam': ('STEAM', 'スチ-ム', 'スチーム'),
    'mercari': ('メルカリ', 'MERCARI'),
    'okstore': ('オ-ケ-', 'オーケー', 'オーケ―', 'OKストア'),
}


def norm(text):
    return unicodedata.normalize('NFKC', text or '').upper().replace('－', '-')


def load_mail_rows(path):
    with open(path, encoding='utf-8-sig', newline='') as stream:
        rows = []
        for row in csv.DictReader(stream):
            rows.append({'date': datetime.date.fromisoformat(row['利用日']), 'description': row['利用先'],
                         'amount': int(row['金額']), 'card': row['カード'], 'subject': row['件名']})
    return rows


def main(path):
    mails = load_mail_rows(path)
    manager = DataManager(json_dir=JSON_DIR)
    manager.load_settings()
    manager.load_data()
    entries = []
    for year, month, day, column, rows in manager.iter_cells():
        if day == 0:
            continue
        date = datetime.date(year, month, day)
        key = f'{year}-{month}-{day}-{column}'
        for index, row in enumerate(rows):
            entries.append({'date': date, 'key': key, 'index': index, 'row': row,
                            'amount': manager.charged_amount(row), 'gross': int(row[1] or 0) if row[1].lstrip('-').isdigit() else 0,
                            'category': manager.category_of_key(key) or ''})
    first_ledger = min(entry['date'] for entry in entries)

    # 1) 金額が同じ・日付が近いもの同士を対応づける（同じ方法の明細を優先、近い日付を優先）
    used, matched, missing = set(), [], []
    date_shifted, split = [], []
    by_amount = collections.defaultdict(list)
    for index, entry in enumerate(entries):
        by_amount[entry['amount']].append(index)
        if entry['gross'] != entry['amount']:
            by_amount[entry['gross']].append(index)  # ポイント利用前の金額でカード決済している場合
    for mail in sorted(mails, key=lambda m: (m['date'], m['amount'])):
        candidates = [(abs((entries[i]['date'] - mail['date']).days), 0 if entries[i]['row'][4] == 'JCB' else 1, i)
                      for i in by_amount.get(mail['amount'], []) if i not in used
                      and abs((entries[i]['date'] - mail['date']).days) <= TOLERANCE_DAYS]
        if candidates:
            _, _, index = min(candidates)
            used.add(index)
            matched.append((mail, entries[index]))
        else:
            missing.append(mail)

    # 1b) 支払先の系統が同じなら、日付が大きくずれていても（検針日・発送日など）対応づける
    #     - 金額が同じで ±35日以内
    #     - 1回の決済を品目ごとに分けて記録している場合: 2〜4件の合計が一致（±5日）
    def family(text):
        text = norm(text).replace(' ', '')
        return next((name for name, words in FAMILIES.items() if any(word in text for word in words)), None)

    still_missing = []
    for mail in missing:
        group = family(mail['description'])
        if not group:
            still_missing.append(mail)
            continue
        pool = [i for i, entry in enumerate(entries) if i not in used and family(entry['row'][0]) == group]
        same = [(abs((entries[i]['date'] - mail['date']).days), i) for i in pool
                if entries[i]['amount'] == mail['amount'] and abs((entries[i]['date'] - mail['date']).days) <= 35]
        if same:
            _, index = min(same)
            used.add(index)
            matched.append((mail, entries[index]))
            date_shifted.append((mail, [entries[index]]))
            continue
        near = [i for i in pool if abs((entries[i]['date'] - mail['date']).days) <= 5][:12]
        combo = next((c for size in (2, 3, 4) for c in itertools.combinations(near, size)
                      if sum(entries[i]['amount'] for i in c) == mail['amount']), None)
        if combo:
            used.update(combo)
            for i in combo:
                matched.append((mail, entries[i]))
            split.append((mail, [entries[i] for i in combo]))
            continue
        still_missing.append(mail)
    missing = still_missing

    # 2) 一致した組から「メールの利用先名 → 家計の支払先・分類」を学ぶ
    learned = collections.defaultdict(collections.Counter)
    for mail, entry in matched:
        learned[name_key(mail['description'])][(entry['row'][0], entry['category'])] += 1

    def guess(mail):
        counter = learned.get(name_key(mail['description']))
        if counter:
            (partner, category), _ = counter.most_common(1)[0]
            return partner, category, '一致した過去の明細から'
        return mail['description'], '', ''

    # 3) 入力漏れ候補の分類
    def ledger_info(entry):
        return {'key': entry['key'], 'index': entry['index'], 'partner': entry['row'][0],
                'amount': entry['amount'], 'date': entry['date'].isoformat(), 'category': entry['category'],
                'method': entry['row'][4]}

    result = {'before_ledger': [], 'charges': [], 'amount_fix': [], 'review': [], 'missing': []}
    for mail in sorted(missing, key=lambda m: (m['date'], m['amount'])):
        partner, category, basis = guess(mail)
        item = {'date': mail['date'].isoformat(), 'description': mail['description'], 'amount': mail['amount'],
                'card': mail['card'], 'subject': mail['subject'], 'partner': partner, 'category': category,
                'basis': basis}
        if mail['date'] < first_ledger:
            result['before_ledger'].append(item)
            continue
        if CHARGE.search(norm(mail['description'])):
            result['charges'].append(item)
            continue
        if mail['amount'] <= 1:
            result['review'].append({**item, 'reason': '1円の確認決済'})
            continue
        # 家計に名前違い・少しの金額違いで記録済み（品目名で記録・ポイントや送料の差など）
        group = family(mail['description'])
        candidates = []
        for i, entry in enumerate(entries):
            if i in used:
                continue
            days = abs((entry['date'] - mail['date']).days)
            diff = abs(entry['amount'] - mail['amount'])
            same_shop = group and family(entry['row'][0]) == group or name_key(entry['row'][0]) == name_key(partner)
            # 名前を問わないのは高額だけ（少額は偶然同じくらいの金額の別の支払いが多い）
            if (mail['amount'] >= 10000 and days <= 3 and diff <= mail['amount'] * 0.015) or                     (same_shop and days <= 7 and diff <= mail['amount'] * 0.05):
                candidates.append((diff, days, i))
        if candidates:
            _, _, index = min(candidates)
            used.add(index)
            result['amount_fix'].append({**item, 'ledger': ledger_info(entries[index])})
            continue
        # 高額で、近い日付に金額の近い大きな明細がある → 別名で記録済みの可能性があるので追加しない
        if mail['amount'] >= 10000:
            big = [entries[i] for i in range(len(entries)) if i not in used
                   and abs((entries[i]['date'] - mail['date']).days) <= 10
                   and mail['amount'] * 0.4 <= entries[i]['amount'] <= mail['amount'] * 1.1]
            if big:
                entry = max(big, key=lambda e: e['amount'])
                result['review'].append({**item, 'reason': '近い日付に金額の近い明細あり（別名で記録済みの可能性）',
                                         'ledger': ledger_info(entry)})
                continue
        result['missing'].append(item)
    result['date_shifted'] = [{'date': m['date'].isoformat(), 'description': m['description'], 'amount': m['amount'],
                               'ledger': [(e['date'].isoformat(), e['row'][0], e['amount']) for e in es]}
                              for m, es in date_shifted]
    result['split'] = [{'date': m['date'].isoformat(), 'description': m['description'], 'amount': m['amount'],
                        'ledger': [(e['date'].isoformat(), e['row'][0], e['amount']) for e in es]} for m, es in split]
    result['matched_set_method'] = [
        {'key': entry['key'], 'index': entry['index'], 'date': entry['date'].isoformat(),
         'partner': entry['row'][0], 'amount': entry['amount'], 'card': mail['card']}
        for mail, entry in matched if not entry['row'][4]]
    result['summary'] = {
        'mail_rows': len(mails), 'matched': len(matched), 'ledger_rows': len(entries),
        'first_ledger': first_ledger.isoformat(),
        'mail_period': [min(m['date'] for m in mails).isoformat(), max(m['date'] for m in mails).isoformat()],
        **{key: len(value) for key, value in result.items() if isinstance(value, list)}}
    output = os.path.join(os.path.dirname(os.path.abspath(path)), 'check_result.json')
    with open(output, 'w', encoding='utf-8') as stream:
        json.dump(result, stream, ensure_ascii=False, indent=1)
    print(json.dumps(result['summary'], ensure_ascii=False, indent=1))
    print('cards:', collections.Counter(m['card'] for m in mails).most_common())
    print('結果:', output)


if __name__ == '__main__':
    main(sys.argv[1])
