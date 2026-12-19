"""購入・支払いメール（extract_purchase_mails.py の purchases.csv）と家計の明細を照合する（保存しない）。

使い方: python tools/check_purchase_mails.py
出力:   household_json/mail_import/purchase_check.json

照合のしかた（JCBメールの照合と同じ考え方）:
  1. 金額が同じで日付が近い（±5日）明細
  2. 同じ店の系統なら ±35日（検針日・発送日などのずれ）・品目ごとに分けた記録（2〜4件の合計）
  3. 同じ店で金額の差が5%以内（±7日）、または1万円以上で差が1.5%以内（±3日）→ 記録済み
  4. 1万円以上で、近い日付に金額の近い大きな明細がある → 要確認（追加しない）
  別々の差出人が同じ支払いを通知している場合（Amazon Pay と加盟店など）は、同じ金額・±2日で1件にまとめる。
"""
import collections
import csv
import datetime
import itertools
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from models.data_manager import DataManager  # noqa: E402
from models.master_data import name_key  # noqa: E402
from tools.check_card_mails import FAMILIES, norm  # noqa: E402

FAMILIES = {**FAMILIES,
            'dmm': ('DMM', 'ＤＭＭ'), 'uq': ('UQ',), 'squareenix': ('スクウェア', 'SQUARE', 'FF14', 'FFXIV'),
            'meta': ('FACEBOOK', 'OCULUS', 'META'), 'sony': ('ソニー', 'PLAYSTATION', 'PSN')}
IMPORT = os.path.join(JSON_DIR, 'mail_import')
CARD_CHECKED = ('JCB', 'みずほJCBデビット', 'みずほWallet')  # カードのメールで照合済みの明細
MONTHLY_BILLS = {'uq', 'energy', 'water', 'docomo'}  # 毎月の請求（家計で金額の付け方が違うことがある）


def family(text):
    text = norm(text).replace(' ', '')
    return next((name for name, words in FAMILIES.items() if any(word in text for word in words)), None)


def main():
    with open(os.path.join(IMPORT, 'purchases.csv'), encoding='utf-8-sig', newline='') as stream:
        purchases = [{**row, 'date': datetime.date.fromisoformat(row['date']), 'amount': int(row['amount']),
                      'points': int(row.get('points') or 0)} for row in csv.DictReader(stream)]
    purchases = [p for p in purchases if p['amount'] > 0]

    # 別の差出人が同じ支払いを通知 → 1件に（加盟店のメールを残す）
    merged, dropped = [], []
    for item in sorted(purchases, key=lambda p: (p['date'], 'Amazon Pay' in p['partner'], 'PayPal' in p['partner'])):
        twin = next((m for m in merged if m['amount'] == item['amount'] and m['source'] != item['source']
                     and abs((m['date'] - item['date']).days) <= 2), None)
        if twin:
            dropped.append((item, twin))
        else:
            merged.append(item)

    manager = DataManager(json_dir=JSON_DIR)
    manager.load_settings()
    manager.load_data()
    entries = []
    for year, month, day, column, rows in manager.iter_cells():
        if day == 0:
            continue
        key = f'{year}-{month}-{day}-{column}'
        for index, row in enumerate(rows):
            gross = int(row[1]) if row[1].lstrip('-').isdigit() else 0
            entries.append({'date': datetime.date(year, month, day), 'key': key, 'index': index, 'row': row,
                            'amount': manager.charged_amount(row), 'gross': gross,
                            'category': manager.category_of_key(key) or '', 'family': family(row[0] + ' ' + row[2]),
                            'pfamily': family(row[0])})
    first_ledger = min(e['date'] for e in entries)
    used = set()
    result = collections.defaultdict(list)

    def info(entry):
        return {'date': entry['date'].isoformat(), 'partner': entry['row'][0], 'amount': entry['amount'],
                'key': entry['key'], 'index': entry['index'], 'method': entry['row'][4]}

    def take(predicate, prefer_family):
        found = [(abs((e['date'] - item['date']).days), 0 if e['family'] == prefer_family else 1, i)
                 for i, e in enumerate(entries) if i not in used and predicate(e)]
        if not found:
            return None
        _, _, index = min(found)
        used.add(index)
        return entries[index]

    for item in sorted(merged, key=lambda p: (p['date'], p['amount'])):
        group = family(item['partner'])
        days = lambda e, limit: abs((e['date'] - item['date']).days) <= limit
        out = {'date': item['date'].isoformat(), 'partner': item['partner'], 'category': item['category'],
               'amount': item['amount'], 'points': item['points'], 'method': item['method'], 'source': item['source'], 'subject': item['subject']}
        if item['date'] < first_ledger:
            result['before_ledger'].append(out)
            continue
        amounts = {item['amount'], item['amount'] - item['points']}
        if item['amount'] - item['points'] <= 0:
            result['points_only'].append(out)  # 全額ポイント払い（お金は動いていない）
            continue
        entry = take(lambda e: amounts & {e['amount'], e['gross']} and days(e, 5), group)
        if entry:
            result['matched'].append({**out, 'ledger': info(entry)})
            continue
        if group:
            entry = take(lambda e: e['family'] == group and amounts & {e['amount'], e['gross']}
                         and days(e, 35), group)
            if entry:
                result['matched'].append({**out, 'ledger': info(entry), 'note': '日付のずれ'})
                continue
            near = [i for i, e in enumerate(entries) if i not in used and e['family'] == group and days(e, 5)][:12]
            combo = next((c for size in (2, 3, 4) for c in itertools.combinations(near, size)
                          if sum(entries[i]['amount'] for i in c) == item['amount']), None)
            if combo:
                used.update(combo)
                result['matched'].append({**out, 'ledger': info(entries[combo[0]]), 'note': f'{len(combo)}件に分けて記録'})
                continue
            # 金額を直すのは、支払先名で同じ店と分かり、カードのメールでまだ照合していない明細だけ
            entry = take(lambda e: e['pfamily'] == group and days(e, 7) and e['row'][4] not in CARD_CHECKED
                         and abs(e['amount'] - item['amount']) <= item['amount'] * 0.05, group)
            if entry:
                result['amount_fix'].append({**out, 'ledger': info(entry)})
                continue
        if group in MONTHLY_BILLS:
            near_bill = [e for i, e in enumerate(entries) if i not in used and e['family'] == group and days(e, 20)]
            if near_bill:
                result['review'].append({**out, 'ledger': info(near_bill[0]),
                                         'reason': '同じ月の請求が家計にあり金額が違う（請求額と家計の付け方を確認）'})
                continue
        if item['amount'] >= 10000:
            entry = take(lambda e: days(e, 3) and e['row'][4] not in CARD_CHECKED
                         and abs(e['amount'] - item['amount']) <= item['amount'] * 0.015, group)
            if entry:
                result['amount_fix'].append({**out, 'ledger': info(entry)})
                continue
            big = [e for i, e in enumerate(entries) if i not in used and days(e, 10)
                   and item['amount'] * 0.4 <= e['amount'] <= item['amount'] * 1.1]
            if big:
                result['review'].append({**out, 'ledger': info(max(big, key=lambda e: e['amount'])),
                                         'reason': '近い日付に金額の近い明細あり（別名で記録済みの可能性）'})
                continue
        if item['amount'] >= 50000:
            result['review'].append({**out, 'reason': '高額のため追加せず確認（分割払い・別の支払いとの重複の可能性）'})
            continue
        result['missing'].append(out)

    # 複数のチャージ（同じ店・ほぼ同じ日）を家計では1件にまとめて記録している場合
    still = []
    pool = sorted(result['missing'], key=lambda m: m['date'])
    consumed = set()
    for position, item in enumerate(pool):
        if position in consumed:
            continue
        group = family(item['partner'])
        if not group:
            still.append(item)
            continue
        date = datetime.date.fromisoformat(item['date'])
        siblings = [j for j, other in enumerate(pool) if j != position and j not in consumed
                    and family(other['partner']) == group
                    and abs((datetime.date.fromisoformat(other['date']) - date).days) <= 1][:6]
        found = None
        for size in (1, 2, 3):
            for combo in itertools.combinations(siblings, size):
                total = item['amount'] + sum(pool[j]['amount'] for j in combo)
                target = next((i for i, e in enumerate(entries) if i not in used and e['family'] == group
                               and e['amount'] == total and abs((e['date'] - date).days) <= 3), None)
                if target is not None:
                    found = (combo, target)
                    break
            if found:
                break
        if found:
            combo, target = found
            used.add(target)
            consumed.update(combo)
            for member in (item, *[pool[j] for j in combo]):
                result['matched'].append({**member, 'ledger': info(entries[target]),
                                          'note': f'{len(combo) + 1}回分を家計では1件で記録'})
        else:
            still.append(item)
    result['missing'] = [m for j, m in enumerate(pool) if j not in consumed and m in still]

    result['merged_duplicates'] = [{'dropped': f"{a['date']} {a['partner']} {a['amount']}",
                                    'kept': f"{b['date']} {b['partner']} {b['amount']}"} for a, b in dropped]
    summary = {key: len(value) for key, value in result.items()}
    summary['purchases'] = len(purchases)
    result['summary'] = summary
    with open(os.path.join(IMPORT, 'purchase_check.json'), 'w', encoding='utf-8') as stream:
        json.dump(result, stream, ensure_ascii=False, indent=1, default=str)
    print(json.dumps(summary, ensure_ascii=False))
    missing = result['missing']
    print('missing by partner:', collections.Counter(m['partner'] for m in missing).most_common(15))
    print('missing total:', sum(m['amount'] for m in missing))


if __name__ == '__main__':
    main()
