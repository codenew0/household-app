"""商品名不明のまま残った Amazon の明細を、発送・到着予定・注文確認メールで調べてメモを書き換える。

使い方: python tools/apply_amazon_items.py [--dry-run]

  - 対象: 支払先 Amazon・メモ「商品名不明（メール照合で追加：…）」
  - メモに注文番号がある（1通に複数の注文があったメール）→ そのメールで注文合計が金額と同じ注文を探す
  - それ以外 → 発送メールのカード支払額（または合計）が金額と同じ発送を、利用日の前後7日で探す
  - 商品名は 伝票番号→到着予定メール、注文番号→注文確認・配達メール の順に探す
  - 商品名が見つからなくても注文番号が分かれば「Amazon 注文 XXX」と書く（注文履歴で探せる）
  - 状態・金額・支払方法は変えない
"""
import csv
import datetime
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from models.data_manager import DataManager  # noqa: E402
from models.transactions import PENDING, normalize  # noqa: E402
from tools.amazon_shipments import ORDER, best_names, read_all  # noqa: E402
from tools.extract_item_names import clean_lines, join, load  # noqa: E402

IMPORT = os.path.join(JSON_DIR, 'mail_import')
UNKNOWN = '商品名不明（メール照合で追加'
TAG = 'メール照合で追加'
JUNK = re.compile(r'注文情報を見る|^\[?【?Amazon限定ブランド[】\]]?$|:$')
# 発送メールが無い、金額と時期で中身が分かる Amazon の請求（推定）
GUESSES = [
    (4900, 12, 'Amazonプライム年会費（推定：毎年12月・4,900円）'),
    (250, None, 'Prime Student 月会費（推定：250円）'),
]


def order_totals(uid):
    """注文確認メールの注文ごとの (注文番号, 注文合計, カード支払額)。"""
    lines = clean_lines(load(uid))
    result, current = [], None
    seen_header = set()
    for line in lines:
        match = re.match(r'^注文番号\s*:?\s*(' + ORDER.pattern + ')', line)
        if match:
            order = match.group(1)
            if order not in seen_header:
                seen_header.add(order)  # 冒頭の注文番号の一覧
                continue
            current = [order, 0, 0]
            result.append(current)
        elif current and line.startswith('注文合計'):
            number = re.search(r'([\d,]+)', line)
            current[1] = int(number.group(1).replace(',', '')) if number else 0
        elif current and line.startswith('クレジットカード'):
            number = re.search(r'¥\s*([\d,]+)', line)
            current[2] = int(number.group(1).replace(',', '')) if number else 0
    return result


def names_for(shipment, order, by_tracking, by_order):
    names = by_tracking.get(shipment['tracking'], []) if shipment and shipment['tracking'] else []
    names = names or by_order.get(order, [])
    return [n for n in best_names(names) if len(n) >= 4 and not JUNK.search(n)]


def main(dry_run=False):
    shipments, by_tracking, by_order = read_all()
    with open(os.path.join(IMPORT, 'purchases.csv'), encoding='utf-8-sig', newline='') as stream:
        uid_of = {row['id']: row['uid'] for row in csv.DictReader(stream) if row['id']}

    manager = DataManager(json_dir=JSON_DIR)
    manager.load_settings()
    manager.load_data()
    changes, report, used = {}, [], set()
    for key, rows in sorted(manager.data.items()):
        for index, raw in enumerate(rows):
            row = normalize(raw)
            if row[0] != 'Amazon' or UNKNOWN not in row[2]:
                continue
            year, month, day, _ = map(int, key.split('-'))
            date = datetime.date(year, month, day)
            total, charged = int(row[1] or 0), int(row[1] or 0) - int(row[3] or 0)
            order, shipment, how = '', None, ''
            in_memo = ORDER.search(row[2])
            if in_memo and in_memo.group(0) in uid_of:
                # 1通に複数の注文: 注文合計が金額と同じ注文
                for number, order_total, card in order_totals(uid_of[in_memo.group(0)]):
                    if total in (order_total, card) or charged in (order_total, card):
                        order, how = number, '注文確認の注文合計'
                        break
            if not order:
                hits = sorted((abs((date - s['date']).days), not (charged == s['card']), i)
                              for i, s in enumerate(shipments)
                              if i not in used and s['date'] and -7 <= (date - s['date']).days <= 7
                              and (charged in (s['card'], s['total']) or total in (s['card'], s['total'])))
                if hits and (len(hits) == 1 or hits[0][:2] < hits[1][:2]):
                    used.add(hits[0][2])
                    shipment = shipments[hits[0][2]]
                    order = shipment['orders'][0] if shipment['orders'] else ''
                    how = '発送メールの請求額'
            names = names_for(shipment, order, by_tracking, by_order) if order else []
            if names:
                body = f'{join(names)}（{TAG}）'
            elif order:
                body = f'商品名不明（{TAG}：Amazon 注文 {order}）'
            else:
                guess = next((text for amount, guess_month, text in GUESSES
                              if total == amount and (guess_month is None or guess_month == month)), '')
                body = f'{guess}（{TAG}）' if guess else ''
                how = '金額と時期から推定' if guess else ''
            if not body:
                continue
            start = row[2].index(UNKNOWN)
            end = row[2].find('）', start)
            memo = (row[2][:start] + body + (row[2][end + 1:] if end >= 0 else '')).strip()
            if memo == row[2]:
                continue
            changes.setdefault(key, [normalize(r) for r in manager.get_transaction_data(key)])[index][2] = memo
            report.append((date, total, row[2], memo, how, '未確定' if row[5] == PENDING else ''))

    write_report(report, dry_run)
    if not dry_run and changes:
        manager.snapshot('Amazonの商品名不明を発送メールで調べて書き換える直前')
        manager.apply_transaction_changes(changes)
        print('保存しました')


def write_report(report, dry_run):
    lines = [f'# Amazon の商品名不明を発送・配達メールで調べた結果（{datetime.date.today()}）', '',
             f'- 書き換え: {len(report)}件（状態・金額・支払方法は変えていません）', '',
             '| 日付 | 金額 | 新しいメモ | 元のメモ | 手がかり | 状態 |', '|---|---:|---|---|---|---|']
    lines += [f'| {d} | {a:,} | {new} | {old} | {how} | {s} |' for d, a, old, new, how, s in report]
    output = os.path.join(IMPORT, f'amazon_items_{datetime.date.today():%Y%m%d}{"_dryrun" if dry_run else ""}.md')
    with open(output, 'w', encoding='utf-8') as stream:
        stream.write('\n'.join(lines) + '\n')
    for d, a, old, new, how, s in report:
        print(d, f'{a:>6,}', new[:70], '|', how)
    print(f'書き換え {len(report)}件 一覧: {output}')


if __name__ == '__main__':
    main(dry_run='--dry-run' in sys.argv)
