"""明細の内容に合わせて settings.json を整える。

使い方: python tools/rebuild_settings.py [--dry-run]

  - 分類ごとの支払先リスト: 3回以上使った支払先を多い順（分類ごとに最大20件）。
    その支払先で7割以上使っている支払方法を「既定の支払方法」にする
  - 支払方法: 使っているものを整理して並べ替え、カードの締め日・引落日を設定
  - 利用明細の名前の対応（照合で使う）: カードの利用通知メールと一致した明細から作る
  - 定期支払いの支払先も統一後の名前にする
"""
import collections
import csv
import datetime
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from models.data_manager import DataManager  # noqa: E402
from models.master_data import name_key  # noqa: E402
from tools.unify_partner_names import unify  # noqa: E402

METHOD_ORDER = ['現金', 'Suica', 'PayPay', 'JCB', 'Amazon Mastercard', 'みずほJCBデビット', 'みずほWallet',
                'Kyash Visa', 'dmmカード', 'Paidy', 'PayPal', 'Amazon Pay', 'キャリア決済', 'Amazonギフト券',
                'みずほ口座振替', 'UFJ口座振替']
# 締め日・引落日（31＝末日）。JCB：15日締め翌月10日、三井住友（Amazon Mastercard）：末日締め翌月26日、
# Paidy：末日締め翌月10日
RULES = {'JCB': (15, 10, 1), 'Amazon Mastercard': (31, 26, 1), 'Paidy': (31, 10, 1)}
MIN_USES, MAX_PER_CATEGORY, METHOD_SHARE = 3, 20, 0.7
PLACEHOLDER = '海外の店（店名不明）'


def main(dry_run=False):
    manager = DataManager(json_dir=JSON_DIR)
    manager.load_settings()
    manager.load_data()
    before = {name: json.dumps(getattr(manager, name), ensure_ascii=False, default=list, sort_keys=True)
              for name in ('partner_lists', 'payment_methods', 'payment_method_rules',
                           'statement_aliases', 'subscriptions')}
    report = []

    # 2. 支払方法（使っている・設定済みのものを、決めた順に）
    in_use = collections.Counter(row[4] for rows in manager.data.values() for row in rows if len(row) > 4 and row[4])
    methods = [m for m in METHOD_ORDER if m in in_use or m in manager.payment_methods]
    methods += [m for m in manager.payment_methods if m not in methods]
    methods += [m for m in in_use if m not in methods]
    manager.payment_methods = methods
    report.append(f'- 支払方法: {"、".join(methods)}')
    for method, (closing, payment, offset) in RULES.items():
        if method in methods:
            manager.payment_method_rules[method] = {'closing_day': closing, 'payment_day': payment,
                                                    'month_offset': offset}
    report.append('- 締め日・引落日: ' + '、'.join(
        f'{m}（{"末日" if r["closing_day"] == 31 else str(r["closing_day"]) + "日"}締め・'
        f'{"翌々月" if r["month_offset"] == 2 else "翌月"}{"末日" if r["payment_day"] == 31 else str(r["payment_day"]) + "日"}引落）'
        for m, r in manager.payment_method_rules.items()))

    # 3. 分類ごとの支払先リスト
    usage = collections.defaultdict(collections.Counter)
    method_use = collections.defaultdict(collections.Counter)
    recent = datetime.date.today() - datetime.timedelta(days=730)  # 既定の支払方法は直近2年の使い方で決める
    for key, rows in manager.data.items():
        category = manager.category_of_key(key)
        parsed = manager._parse_key(key)
        if not category or not parsed:
            continue
        for row in rows:
            name = row[0].strip()
            if name and name != PLACEHOLDER:
                usage[category][name] += 1
                if datetime.date(parsed[0], parsed[1], max(parsed[2], 1)) >= recent:
                    method_use[(category, name)][row[4] if len(row) > 4 else ''] += 1
    partner_lists = {}
    for category in manager.category_names():
        entries = []
        for name, count in usage[category].most_common():
            if count < MIN_USES or len(entries) >= MAX_PER_CATEGORY:
                break
            counter = method_use[(category, name)]
            recent_uses = sum(counter.values())
            method, uses = max(((m, c) for m, c in counter.items() if m), key=lambda x: x[1], default=('', 0))
            ok = method in methods and recent_uses and uses / recent_uses >= METHOD_SHARE
            entries.append({'name': name, 'method': method if ok else ''})
        if entries:
            partner_lists[category] = entries
    manager.partner_lists = partner_lists
    report.append('- 分類ごとの支払先リスト: ' + '、'.join(f'{c} {len(e)}件' for c, e in partner_lists.items()))
    report.append('  - 既定の支払方法つき: ' + '、'.join(
        f'{e["name"]}→{e["method"]}' for entries in partner_lists.values() for e in entries if e['method']))

    # 4. 利用明細の名前の対応（JCBの利用通知メールと一致した明細から）
    csv_path = next((os.path.join(JSON_DIR, 'mail_import', name) for name in sorted(
        os.listdir(os.path.join(JSON_DIR, 'mail_import')), reverse=True) if name.startswith('card_mails_')), None)
    aliases = collections.defaultdict(collections.Counter)
    if csv_path:
        entries = collections.defaultdict(list)
        for year, month, day, column, rows in manager.iter_cells():
            if day:
                for row in rows:
                    entries[manager.charged_amount(row)].append((datetime.date(year, month, day), row,
                                                                 manager.category_of_key(f'{year}-{month}-{day}-{column}')))
        with open(csv_path, encoding='utf-8-sig', newline='') as stream:
            for mail in csv.DictReader(stream):
                date = datetime.date.fromisoformat(mail['利用日'])
                near = [e for e in entries.get(int(mail['金額']), []) if abs((e[0] - date).days) <= 3]
                if len(near) == 1:
                    _, row, category = near[0]
                    aliases[name_key(mail['利用先'])][(row[0], category, row[4])] += 1
    manager.statement_aliases = {
        key: dict(zip(('partner', 'category', 'method'), counter.most_common(1)[0][0]))
        for key, counter in aliases.items() if '海外利用分' not in key}
    report.append(f'- 利用明細の名前の対応: {len(manager.statement_aliases)}件（例: ' + '、'.join(
        f'{k}→{v["partner"]}' for k, v in list(manager.statement_aliases.items())[:6]) + '）')

    # 5. 定期支払いの支払先
    renamed = []
    for item in manager.subscriptions:
        name, _ = unify(item.get('partner', ''))
        if name and name != item.get('partner'):
            renamed.append(f'{item["partner"]}→{name}')
            item['partner'] = name
    report.append(f'- 定期支払いの支払先: {"、".join(renamed) or "変更なし"}（{len(manager.subscriptions)}件）')

    changed = [name for name, value in before.items()
               if json.dumps(getattr(manager, name), ensure_ascii=False, default=list, sort_keys=True) != value]
    report.insert(0, f'変更した設定: {"、".join(changed)}')
    if not dry_run:
        manager.snapshot('設定の整理の直前')
        manager.save_settings()
    output = os.path.join(JSON_DIR, 'mail_import', f'settings_{datetime.date.today():%Y%m%d}'
                          f'{"_dryrun" if dry_run else ""}.md')
    with open(output, 'w', encoding='utf-8') as stream:
        stream.write(f'# settings.json の整理（{datetime.date.today()}）\n\n' + '\n'.join(report) + '\n')
    print('\n'.join(report))
    print('一覧:', output)


if __name__ == '__main__':
    main(dry_run='--dry-run' in sys.argv)
