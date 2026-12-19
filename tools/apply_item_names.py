"""メール照合で追加した明細（メモに「メール照合で追加」）のメモを、何を買ったかが分かる内容に書き換える。

使い方: python tools/apply_item_names.py [--dry-run]

  - 購入・支払いメール（purchases.csv の元メール）と、日付・金額・支払先で結び付ける
  - メモ「メール照合で追加（件名や利用先）」→「商品名（メール照合で追加）」
  - 結び付くメールが無い明細（JCBの利用通知だけの店など）は「利用先名（メール照合で追加・商品名不明）」
  - 状態（未確定など）・金額・支払方法は変えない。書き換え一覧を mail_import に書き出す
"""
import collections
import copy
import csv
import datetime
import email.utils
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from models.data_manager import DataManager  # noqa: E402
from models.transactions import PENDING, normalize  # noqa: E402
from tools.extract_item_names import (CACHE, ITEM_MAILS, amazon_old_orders, amazon_order_count,  # noqa: E402
                                      describe, load)
from tools.extract_item_names import join as join_names  # noqa: E402

JST = datetime.timezone(datetime.timedelta(hours=9))
from tools.unify_partner_names import unify  # noqa: E402

IMPORT = os.path.join(JSON_DIR, 'mail_import')
TAG = 'メール照合で追加'
MEMO = re.compile(TAG + r'(?:（(.*)）)?')
NO_NAME = '記載なし'
TOPUP = 'ニンテンドーeショップ残高の追加'
# 商品のメールが無くても、支払先で中身が分かるもの
KINDS = {'水道料': '水道料金', 'シン・エナジー': '電気料金', '縛りなしWiFi': 'ポケットWiFi 月額料金',
         'DiDi': 'タクシー代（DiDi）', 'エアトリ新幹線': '新幹線のきっぷ'}

# 家計の支払先 → 対応するメールの差出人（JCBの利用通知で追加した明細用）
FAMILIES = {
    'Amazon': ('auto-confirm@amazon', 'digital-no-reply@amazon'),
    'Apple': ('email.apple.com',),
    'Apple Store': ('orders.apple.com', 'paidy'),
    '任天堂': ('nintendo',),
    'メルカリ': ('mercari',),
    'ZOZOTOWN': ('zozo',),
    'ポケモンセンター': ('pokemoncenter',),
    'ビックカメラ': ('biccamera',),
    'ジョーシン': ('joshin',),
    'Joshin': ('joshin',),
    '楽天市場': ('rakuten',),
    'Uber Eats': ('uber',),
    'ヨドバシ': ('yodobashi',),
}


def key_date(key):
    year, month, day, _ = key.split('-')
    return datetime.date(int(year), int(month), int(day))


def load_purchases():
    with open(os.path.join(IMPORT, 'purchases.csv'), encoding='utf-8-sig', newline='') as stream:
        rows = list(csv.DictReader(stream))
    for row in rows:
        row['date'] = datetime.date.fromisoformat(row['date'])
        row['amount'] = int(row['amount'])
        row['points'] = int(row['points'] or 0)
        row['name'] = unify(row['partner'])[0] or row['partner']
        message = load(row['uid'])
        row['item'] = describe(row['source'], message, row['subject'])
        if 'auto-confirm@amazon' in row['source']:
            # 1通に複数の注文があると、件名・タイトルの商品は最初の注文のもの。別の注文なら使わない
            count, totals = amazon_order_count(message)
            if count >= 2 and not (totals and row['amount'] == totals[0]):
                row['item'] = ''
    return rows + old_amazon_orders({row['uid'] for row in rows}) + item_mails()


def item_mails():
    """purchases.csv に無い、商品名の分かるメール（Steam・任天堂の購入明細など）を足す。"""
    with open(os.path.join(CACHE, 'index.csv'), encoding='utf-8-sig', newline='') as stream:
        index = list(csv.DictReader(stream))
    found = []
    for row in index:
        spec = next((s for s in ITEM_MAILS if s[0] in row['from'] and s[1] in row['subject']), None)
        if not spec:
            continue
        try:
            date = email.utils.parsedate_to_datetime(row['date']).astimezone(JST).date()
        except (TypeError, ValueError):
            continue
        amount, item = spec[3](load(row['uid']))
        if item:
            found.append({'date': date, 'source': spec[0], 'partner': spec[2], 'name': spec[2], 'amount': amount,
                          'points': 0, 'item': item, 'uid': row['uid'], 'subject': row['subject']})
    return found


def old_amazon_orders(known_uids):
    """purchases.csv に入っていない古い形式の Amazon 注文確認（2018〜2019年ごろ）を注文ごとに足す。"""
    with open(os.path.join(CACHE, 'index.csv'), encoding='utf-8-sig', newline='') as stream:
        index = [r for r in csv.DictReader(stream)
                 if 'auto-confirm@amazon' in r['from'] and 'ご注文の確認' in r['subject'] and r['uid'] not in known_uids]
    found, seen = [], set()
    for row in index:
        for order in amazon_old_orders(load(row['uid'])):
            if order['id'] in seen or order['date'] is None:
                continue
            seen.add(order['id'])
            card = order['card'] or order['amount']
            found.append({'date': order['date'], 'source': 'auto-confirm@amazon.co.jp', 'partner': 'Amazon',
                          'name': 'Amazon', 'amount': order['amount'], 'points': order['amount'] - card,
                          'item': order['item'], 'uid': row['uid'], 'subject': row['subject']})
    return found


def same_amount(row, mail):
    total, charged = int(row[1] or 0), int(row[1] or 0) - int(row[3] or 0)
    return charged in (mail['amount'], mail['amount'] - mail['points']) or total == mail['amount']


def candidates(key, row, pending, mails, used):
    date = key_date(key)
    found = []
    for index, mail in enumerate(mails):
        if index in used or not same_amount(row, mail):
            continue
        gap = (date - mail['date']).days  # 利用日（家計）− 注文日（メール）
        if pending:
            # 購入メールから追加した明細: 日付はメールの日付そのもの
            if abs(gap) <= 1 and (mail['name'] == row[0] or row[0] in mail['partner']):
                found.append((abs(gap), index))
        else:
            # JCBの利用通知から追加した明細: 発送・請求が注文より後になることがある
            sources = FAMILIES.get(row[0])
            if sources is None and '海外' not in row[0]:
                sources = ()
            ok_source = sources is None or any(s in mail['source'] for s in sources)
            if ok_source and -3 <= gap <= (3 if sources is None else 14):
                found.append((abs(gap), index))
    return sorted(found)


def new_memo(memo, item, partner, found):
    match = MEMO.search(memo)
    before, after_text = memo[:match.start()].strip(), memo[match.end():].strip()
    original = (match.group(1) or '').strip()
    if found and item:
        body = f'{item}（{TAG}）'
    elif partner in KINDS:
        body = f'{KINDS[partner]}（{TAG}）'  # 公共料金など、支払先で中身が決まるもの
    else:
        # 結び付くメールが無い: 元の利用先名（JCB）を残し、商品名不明と書く
        body = f'商品名不明（{TAG}：{original or partner}）'
    return ' '.join(part for part in (before, body, after_text) if part)


def main(dry_run=False):
    mails = load_purchases()
    manager = DataManager(json_dir=JSON_DIR)
    manager.load_settings()
    manager.load_data()

    targets = []
    for key, rows in manager.data.items():
        for index, row in enumerate(rows):
            row = normalize(row)
            # 元の形（「メール照合で追加」「メール照合で追加（…）」）だけ。書き換え済み（「…（メール照合で追加」）は除く
            if TAG in row[2] and f'（{TAG}' not in row[2]:
                targets.append((key, index, row, row[5] == PENDING))
    # 購入メールから追加した明細を先に結び付ける（同じメールを二重に使わない）
    targets.sort(key=lambda t: (not t[3], t[0]))

    used, changes, report = set(), {}, []
    for key, index, row, pending in targets:
        found = candidates(key, row, pending, mails, used)
        mail = None
        best = [i for gap, i in found if gap == found[0][0]] if found else []
        if len(best) > 1 and len({mails[i]['name'] for i in best}) == 1:
            # 同じ店の同じ支払いの通知が2通（例: 任天堂の残高追加＋商品購入）→ 商品名の分かる方を使う
            best.sort(key=lambda i: (mails[i]['item'] in ('', TOPUP) or NO_NAME in mails[i]['item']))
            found = [(found[0][0], best[0])]
        if found and (pending or len(found) == 1 or found[0][0] < found[1][0]):
            mail = mails[found[0][1]]
            used.add(found[0][1])
        item = mail['item'] if mail else ''
        if mail and (NO_NAME in item or item.endswith('での支払い（Amazon Pay）')):
            # 支払いの領収書（PayPal・Amazon Pay）に商品名が無いとき、同じ支払いの店側のメールから商品名を取る
            better = sorted((abs((m['date'] - mail['date']).days), m['item']) for m in mails
                            if m is not mail and m['item'] and NO_NAME not in m['item']
                            and not m['item'].endswith('（Amazon Pay）') and same_amount(row, m)
                            and abs((m['date'] - mail['date']).days) <= 2)
            if better:
                item = better[0][1]
        if mail and item == TOPUP:
            # eショップ残高の追加: 同じ日に残高で買ったソフトを添える
            bought = [m['item'] for m in mails if m['source'] == 'accounts.nintendo.com'
                      and m['date'] == mail['date']]
            if bought:
                item = f'{TOPUP}（同じ日の購入: {join_names(bought)}）'
        memo = new_memo(row[2], item, row[0], mail is not None)
        if memo == row[2]:
            continue
        rows = changes.setdefault(key, [normalize(r) for r in copy.deepcopy(manager.get_transaction_data(key))])
        rows[index][2] = memo
        report.append((key_date(key), row[0], int(row[1] or 0), row[2], memo, '未確定' if pending else '',
                       mail['source'] if mail else ''))

    write_report(report, dry_run)
    if not dry_run:
        manager.snapshot('メール照合分のメモを商品名に書き換える直前')
        manager.apply_transaction_changes(changes)
        print('保存しました')


def write_report(report, dry_run):
    report.sort()
    known = [r for r in report if '商品名不明' not in r[4]]
    lines = [f'# メール照合で追加した明細のメモ書き換え（{datetime.date.today()}）', '',
             f'- 書き換え: {len(report)}件（商品名が分かった {len(known)}件・メールに商品名が無い {len(report) - len(known)}件）',
             '- 状態・金額・支払方法は変えていません', '',
             '| 日付 | 支払先 | 金額 | 新しいメモ | 元のメモ | 状態 |', '|---|---|---:|---|---|---|']
    lines += [f'| {d} | {p} | {a:,} | {new} | {old} | {s} |'.replace('\n', ' ') for d, p, a, old, new, s, _ in report]
    output = os.path.join(IMPORT, f'item_names_{datetime.date.today():%Y%m%d}{"_dryrun" if dry_run else ""}.md')
    with open(output, 'w', encoding='utf-8') as stream:
        stream.write('\n'.join(lines) + '\n')
    by_partner = collections.Counter((r[1], '商品名不明' not in r[4]) for r in report)
    print(f'書き換え {len(report)}件 / 商品名あり {len(known)}件')
    print('商品名不明の内訳:', [(p, n) for (p, ok), n in by_partner.most_common() if not ok])
    print('一覧:', output)


if __name__ == '__main__':
    main(dry_run='--dry-run' in sys.argv)
