"""購入・支払いメールの照合結果（purchase_check.json）で household_json を修正し、変更一覧を書き出す。

使い方: python tools/apply_purchase_fixes.py [--dry-run]

  1. 登録漏れを追加（メモ「メール照合で追加（件名）」。Amazonのポイント利用はポイント欄へ）
  2. 家計に記録済みで金額が少し違うものを、メールの支払額に直す
  3. 要確認・全額ポイント払い・家計の記録開始前は変更しない（一覧に載せる）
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
from models.transactions import validate  # noqa: E402

IMPORT = os.path.join(JSON_DIR, 'mail_import')
MEMO = 'メール照合で追加'


def method_of(item):
    text = item['method'] or ''
    if 'JCB' in text:
        return 'JCB'
    if 'Mastercard' in text:
        return 'Amazon Mastercard'
    if 'PayPal' in item['partner'] or text == 'PayPal':
        return 'PayPal'
    if 'Amazon Pay' in item['partner'] or 'Amazon Pay' in text:
        return 'Amazon Pay'
    if 'まとめて支払' in text or 'キャリア決済' in text:
        return 'キャリア決済'
    if 'ギフト券' in text:
        return 'Amazonギフト券'
    if 'Paidy' in item['partner']:
        return 'Paidy'
    return ''


def main(dry_run=False):
    with open(os.path.join(IMPORT, 'purchase_check.json'), encoding='utf-8') as stream:
        result = json.load(stream)
    manager = DataManager(json_dir=JSON_DIR)
    manager.load_settings()
    manager.load_data()
    columns = DefaultColumns.ITEMS + manager.custom_columns
    changes, report = {}, collections.defaultdict(list)

    def rows_of(key):
        return changes.setdefault(key, copy.deepcopy(manager.get_transaction_data(key)))

    for item in result['amount_fix']:
        ledger = item['ledger']
        rows = rows_of(ledger['key'])
        row = rows[ledger['index']]
        target = item['amount'] - int(item.get('points') or 0)
        before = row[1]
        row[1] = str(target + int(row[3] or 0))
        if row[1] != before:
            report['fixed'].append((ledger['date'], ledger['partner'], before, row[1], item['partner']))

    added_methods = set()
    for item in sorted(result['missing'], key=lambda x: (x['date'], x['amount'])):
        date = datetime.date.fromisoformat(item['date'])
        category = item['category'] if item['category'] in columns else 'その他'
        method = method_of(item)
        if method and method not in manager.payment_methods:
            added_methods.add(method)
        memo = f"{MEMO}（{item['subject'].strip()[:40]}）"
        row = validate([item['partner'], str(item['amount']), memo, str(item.get('points') or 0), method])
        rows_of(f'{date.year}-{date.month}-{date.day}-{columns.index(category)}').append(row)
        report['added'].append((item['date'], category, item['partner'], item['amount'], int(item.get('points') or 0),
                                method))

    if not dry_run:
        for method in sorted(added_methods):
            manager.add_payment_method(method)
        manager.apply_transaction_changes(changes)
    write_report(result, report, sorted(added_methods), dry_run)


def write_report(result, report, added_methods, dry_run):
    s = result['summary']
    added = report['added']
    cash = sum(a - p for _, _, _, a, p, _ in added)
    lines = [f'# 購入・支払いメールの照合による家計の変更一覧（{datetime.date.today()}）', '',
             f'- 読み取った支払い: {s["purchases"]}件（重複通知をまとめた {s["merged_duplicates"]}件を除く）',
             f'- 家計と一致: {s["matched"]}件', f'- 追加した支払方法: {"、".join(added_methods) or "なし"}', '',
             f'## 1. 登録漏れとして追加（{len(added)}件・支出合計 {cash:,}円）', '',
             '| 日付 | 分類 | 支払先 | 金額 | ポイント | 支払方法 |', '|---|---|---|---:|---:|---|']
    lines += [f'| {d} | {c} | {p} | {a:,} | {pt or ""} | {m} |' for d, c, p, a, pt, m in added]
    lines += ['', f'## 2. 家計に記録済み・金額をメールの支払額に修正（{len(report["fixed"])}件）', '',
              '| 日付 | 家計の支払先 | 修正前 | 修正後 | メール |', '|---|---|---:|---:|---|']
    lines += [f'| {d} | {p} | {b} | {a} | {src} |' for d, p, b, a, src in report['fixed']]
    lines += ['', '## 3. 変更していないもの（要確認）', '']
    for item in result['review']:
        ledger = item.get('ledger')
        lines.append(f"- {item['date']} {item['partner']} {item['amount']:,}円 — {item['reason']}"
                     + (f"（家計: {ledger['date']} {ledger['partner']} {ledger['amount']:,}円）" if ledger else ''))
    lines += ['', f'- 全額ポイント払い（お金の支払いなし）: {len(result["points_only"])}件',
              f'- 家計の記録開始（2018年11月17日）より前: {len(result["before_ledger"])}件']
    output = os.path.join(IMPORT, f'changes_purchases_{datetime.date.today():%Y%m%d}{"_dryrun" if dry_run else ""}.md')
    with open(output, 'w', encoding='utf-8') as stream:
        stream.write('\n'.join(lines) + '\n')
    print(f'added {len(added)} (支出 {cash:,}円) / fixed {len(report["fixed"])} / review {len(result["review"])}')
    print('一覧:', output)


if __name__ == '__main__':
    main(dry_run='--dry-run' in sys.argv)
