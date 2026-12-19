"""購入・支払いメールの照合（apply_purchase_fixes.py）で追加・修正した明細を「未確定」にする。

使い方: python tools/mark_purchase_changes_pending.py [--dry-run]

照合の直前（backups/before_purchase_check_*）と直後（backups/before_name_unify_*。名前の統一の直前）の
データを比べて対象を特定し、今のデータ（その後の名前の統一・空の行の削除を反映済み）で状態を「未確定」にする。
"""
import collections
import glob
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from models.data_manager import DataManager  # noqa: E402
from models.transactions import PENDING, normalize  # noqa: E402
from tools.unify_partner_names import unify  # noqa: E402


def load(folder):
    manager = DataManager(json_dir=os.path.dirname(folder), data_root_dir=os.path.join(folder, 'data'),
                          settings_file=os.path.join(folder, 'settings.json'))
    manager.load_data()
    return {key: [normalize(row) for row in rows] for key, rows in manager.data.items()}


def main(dry_run=False):
    backups = os.path.join(JSON_DIR, 'backups')
    before = load(sorted(glob.glob(os.path.join(backups, 'before_purchase_check_*')))[-1])
    after = load(sorted(glob.glob(os.path.join(backups, 'before_name_unify_*')))[-1])

    targets = []  # (key, 照合直後の行, 種類)
    for key, rows in after.items():
        remaining = collections.Counter(tuple(row) for row in before.get(key, []))
        old_rows = before.get(key, [])
        for row in rows:
            if remaining[tuple(row)]:
                remaining[tuple(row)] -= 1
                continue
            # 同じ支払先・メモで金額だけ違う → 金額を修正した明細
            fixed = any(old[0] == row[0] and old[2] == row[2] and old[1] != row[1] for old in old_rows)
            targets.append((key, row, '金額を修正' if fixed else '追加'))

    manager = DataManager(json_dir=JSON_DIR)
    manager.load_settings()
    manager.load_data()
    changes, found, missing = {}, collections.Counter(), []
    for key, row, kind in targets:
        rows = changes.setdefault(key, [normalize(r) for r in manager.get_transaction_data(key)])
        name, _ = unify(row[0])
        partners = {row[0], name} - {None}
        match = next((current for current in rows
                      if current[1] == row[1] and current[3] == row[3] and current[0] in partners
                      and current[2].endswith(row[2]) and current[5] != PENDING), None)
        if match is None:
            missing.append((key, row))
            continue
        match[5] = PENDING
        found[kind] += 1
    changes = {key: rows for key, rows in changes.items() if any(r[5] == PENDING for r in rows)}
    total = sum(int(row[1]) - int(row[3] or 0) for key, row, _ in targets)
    print(f'対象: {len(targets)}件（追加 {sum(1 for t in targets if t[2] == "追加")}件・'
          f'金額を修正 {sum(1 for t in targets if t[2] == "金額を修正")}件）／支出 {total:,}円')
    print(f'未確定にする: {dict(found)}／見つからない: {len(missing)}件', missing[:5])
    if not dry_run and not missing:
        manager.snapshot('購入メール照合分を未確定にする直前')
        manager.apply_transaction_changes(changes)
        print('保存しました')
    elif missing:
        print('見つからない明細があるため保存しませんでした')


if __name__ == '__main__':
    main(dry_run='--dry-run' in sys.argv)
