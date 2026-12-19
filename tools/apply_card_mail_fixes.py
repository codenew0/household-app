"""check_card_mails.py の照合結果をもとに household_json を修正し、変更一覧を書き出す。

使い方:
    python tools/apply_card_mail_fixes.py household_json/mail_import/check_result.json [--dry-run]

ルール:
  1. 登録漏れ（メールにあって家計に無い支払い）を追加する。メモに「メール照合で追加」と元の利用先名を入れる。
     分類・支払先は、同じ利用先・金額の過去の一致例 → 支払先の系統（Amazon→通販 など）→ 不明は「その他」。
  2. 金額違いは、同じ支払先で差が3%以内のものだけ、メールの金額に直す。それ以外は別の支払いとして1.の扱い。
  3. 一致した明細で支払方法が空欄のものに、カードの支払方法を入れる。
  4. Suicaなどへのチャージ、1円の確認決済は変更しない（チャージ先での支払いと二重になるため）。
"""
import collections
import copy
import datetime
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR, DefaultColumns  # noqa: E402
from models.data_manager import DataManager  # noqa: E402
from models.master_data import name_key  # noqa: E402
from models.transactions import validate  # noqa: E402
from tools.check_card_mails import FAMILIES, norm  # noqa: E402

MEMO = 'メール照合で追加'
CARD_METHODS = {'D みずほJCBデビット': 'みずほJCBデビット', '【OS】JCB CARD W': 'JCB', '': 'みずほWallet'}
# 系統ごとの既定（家計の過去の明細で最も多い支払先名・分類）
FAMILY_DEFAULTS = {
    'amazon': ('Amazon', '通販'), 'apple': ('apple', 'サブスク'), 'nintendo': ('nintendo', 'ゲーム関連'),
    'energy': ('シン・エナジー', '光熱・通信'), 'water': ('水道料', '光熱・通信'), 'docomo': ('docomo', '光熱・通信'),
    'google': ('google', 'ゲーム関連'), 'steam': ('steam', 'ゲーム関連'), 'mercari': ('メルカリ', '通販'),
}
SPECIAL = {  # 系統の既定と違うもの
    name_key('アツプルジヤパン'): ('Apple Store', '通販'),
    name_key('ウ-バ-イ-ツ'): ('Uber Eats', '外食'),
    name_key('ゾゾタウン'): ('ZOZOTOWN', '通販'),
    name_key('ユニクロ ジ−ユ− オンライン'): ('ユニクロ', '日用品・雑貨'),
    name_key('ビツクカメラドツトコム'): ('ビックカメラ', '通販'),
    name_key('ジヨーシン インターネツトシヨツピング'): ('ジョーシン', '通販'),
    name_key('ポケモンセンターオンライン'): ('ポケモンセンター', 'ゲーム関連'),
    name_key('ブツクオフコウシキオンラインストア'): ('ブックオフ', '通販'),
    name_key('ライズプロダクツラクテンイチバテン'): ('楽天市場', '通販'),
    name_key('エアトリシンカンセン'): ('エアトリ新幹線', '交通'),
    name_key('エクスプレスヨヤクジエイア-ルトウカイ'): ('EX予約（JR東海）', '交通'),
    name_key('デイデイ モビリテイ ジヤパン'): ('DiDi', '交通'),
    name_key('オ-ケ-ネツトス-パ-'): ('オーケー', '食料品'),
    name_key('マイクロソフト'): ('Microsoft', 'サブスク'),
    name_key('シバリナシワイフアイ'): ('縛りなしWiFi', '光熱・通信'),
    name_key('スチ−ム デツク'): ('Steam Deck', 'ゲーム関連'),
}
OVERSEAS = '海外利用分'  # 店名の代わりに「…ご利用分(海外利用分)」とだけ書かれる


def family(text):
    text = norm(text).replace(' ', '')
    return next((name for name, words in FAMILIES.items() if any(word in text for word in words)), None)


def guess(item):
    key = name_key(item['description'])
    if key in SPECIAL:
        return SPECIAL[key]
    if OVERSEAS in item['description']:
        return '海外の店（店名不明）', 'その他'
    if family(item['description']) == 'apple':
        # 家計では iCloud などの少額をサブスク、アプリ・ゲームの課金をゲーム関連にしている
        return ('apple', 'サブスク') if item['amount'] <= 500 else ('apple', 'ゲーム関連')
    if item.get('basis') and item['category'] and family(item['description']) is None:
        return item['partner'], item['category']  # 同じ利用先の過去の一致例
    group = family(item['description'])
    if group:
        return FAMILY_DEFAULTS[group]
    if item['description'].startswith(('ドコモご利用料金',)):
        return 'docomo', '光熱・通信'
    return item['description'], 'その他'


def main(path, dry_run=False):
    with open(path, encoding='utf-8') as stream:
        result = json.load(stream)
    manager = DataManager(json_dir=JSON_DIR)
    manager.load_settings()
    manager.load_data()
    columns = DefaultColumns.ITEMS + manager.custom_columns
    changes = {}
    report = collections.defaultdict(list)

    def rows_of(key):
        return changes.setdefault(key, copy.deepcopy(manager.get_transaction_data(key)))

    # 新しい支払方法
    new_methods = [m for m in CARD_METHODS.values() if m not in manager.payment_methods]

    # 2. 家計に記録済みで金額が少し違うもの → カードの請求額に合わせる
    to_add = list(result['missing'])
    for item in result['amount_fix']:
        ledger = item['ledger']
        rows = rows_of(ledger['key'])
        row = rows[ledger['index']]
        before = row[1]
        # 家計は「利用前金額−ポイント」。請求額に合うよう利用前金額を直す（ポイントはそのまま）
        row[1] = str(item['amount'] + int(row[3] or 0))
        if not row[4]:
            row[4] = CARD_METHODS.get(item['card'], 'JCB')
        report['fixed'].append((ledger['date'], ledger['partner'], before, row[1], item['description']))
    for item in result['review']:
        report['skip'].append((item['reason'] + (f"（家計: {item['ledger']['date']} {item['ledger']['partner']} "
                                                 f"{item['ledger']['amount']:,}円）" if item.get('ledger') else ''), item))

    # 1. 登録漏れの追加（同じ日・利用先・金額の重複メール（速報版など）は1件に）
    seen = set()
    for item in sorted(to_add, key=lambda x: (x['date'], x['amount'])):
        signature = (item['date'], name_key(item['description']), item['amount'])
        if item['amount'] <= 1:
            report['skip'].append(('1円の確認決済', item))
            continue
        if signature in seen:
            report['skip'].append(('同じ内容のメールが重複', item))
            continue
        seen.add(signature)
        partner, category = guess(item)
        date = datetime.date.fromisoformat(item['date'])
        key = f'{date.year}-{date.month}-{date.day}-{columns.index(category)}'
        memo = f'{MEMO}（{item["description"]}）' if name_key(partner) != name_key(item['description']) else MEMO
        if OVERSEAS in item['description']:
            memo = f'{MEMO}（海外の店・メールに店名なし）'
        row = validate([partner, str(item['amount']), memo, '0', CARD_METHODS.get(item['card'], 'JCB')])
        rows_of(key).append(row)
        report['added'].append((item['date'], category, partner, item['amount'], row[4], item['description']))

    # 3. 支払方法の設定
    for item in result['matched_set_method']:
        rows = rows_of(item['key'])
        if item['index'] < len(rows) and not rows[item['index']][4]:
            rows[item['index']][4] = CARD_METHODS.get(item['card'], 'JCB')
            report['method'].append((item['date'], item['partner'], item['amount'], rows[item['index']][4]))

    # 4. チャージ
    for item in result['charges']:
        report['charges'].append((item['date'], item['description'], item['amount']))

    if not dry_run:
        for method in new_methods:
            manager.add_payment_method(method)
        manager.apply_transaction_changes(changes)
    write_report(path, report, new_methods, result, dry_run)


def write_report(path, report, new_methods, result, dry_run):
    lines = [f'# メール照合による家計の変更一覧（{datetime.date.today()}）', '']
    s = result['summary']
    lines += [f'- 利用通知メールの利用明細: {s["mail_rows"]}件（{s["mail_period"][0]}〜{s["mail_period"][1]}）',
              f'- 家計と一致: {s["matched"]}件（うち日付がずれていたもの {len(result["date_shifted"])}件・'
              f'品目ごとに分けて記録 {len(result["split"])}件）',
              f'- 追加した支払方法: {"、".join(new_methods) or "なし"}', '']
    added = report['added']
    total = sum(item[3] for item in added)
    lines += [f'## 1. 登録漏れとして追加（{len(added)}件・合計 {total:,}円）', '',
              '| 日付 | 分類 | 支払先 | 金額 | 支払方法 | メールの利用先 |', '|---|---|---|---:|---|---|']
    lines += [f'| {d} | {c} | {p} | {a:,} | {m} | {desc} |' for d, c, p, a, m, desc in added]
    lines += ['', f'## 2. 家計に記録済み・金額をカードの請求額に修正（{len(report["fixed"])}件）', '',
              '| 日付 | 支払先 | 修正前 | 修正後 | メールの利用先 |', '|---|---|---:|---:|---|']
    lines += [f'| {d} | {p} | {b} | {a} | {desc} |' for d, p, b, a, desc in report['fixed']]
    lines += ['', f'## 3. 支払方法を設定（{len(report["method"])}件）', '']
    by_method = collections.Counter(item[3] for item in report['method'])
    lines += [f'- {method}: {count}件' for method, count in by_method.items()]
    lines += ['', '<details><summary>明細</summary>', '', '| 日付 | 支払先 | 金額 | 支払方法 |', '|---|---|---:|---|']
    lines += [f'| {d} | {p} | {a:,} | {m} |' for d, p, a, m in report['method']]
    lines += ['', '</details>', '', f'## 4. 変更していないもの（要確認）', '',
              f'- Suicaへのチャージ {len(report["charges"])}件・合計 {sum(x[2] for x in report["charges"]):,}円'
              '（家計にはチャージの記録が無く、Suicaで払った運賃等を個別に記録しているため追加していません）']
    lines += [f'- {reason}: {item["date"]} {item["description"]} {item["amount"]:,}円' for reason, item in report['skip']]
    output = os.path.join(os.path.dirname(os.path.abspath(path)),
                          f'changes_{datetime.date.today():%Y%m%d}{"_dryrun" if dry_run else ""}.md')
    with open(output, 'w', encoding='utf-8') as stream:
        stream.write('\n'.join(lines) + '\n')
    print(f'added {len(added)} ({total:,}円) / fixed {len(report["fixed"])} / method {len(report["method"])} / '
          f'charges {len(report["charges"])} / skipped {len(report["skip"])}')
    print('一覧:', output)


if __name__ == '__main__':
    main(sys.argv[1], dry_run='--dry-run' in sys.argv)
