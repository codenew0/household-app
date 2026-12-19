"""全体レビューで見つかった不具合の回帰テスト。"""
import csv
import datetime
import json
import os
import sys
import tempfile
import unittest
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from config import parse_amount, parse_integer
from models.data_manager import DataManager, DataFileError
from models.transactions import validate


class ReviewFixTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.root = self.directory.name
        self.manager = self._fresh()

    def _fresh(self):
        manager = DataManager(json_dir=self.root)
        manager.load_settings()
        manager.load_data()
        return manager

    def _corrupt_march(self):
        self.manager.apply_transaction_changes({'2026-3-5-2': [['A', '100', '']]})
        path = self.manager._get_data_file_path(2026, 3)
        with open(path, 'w', encoding='utf-8') as stream:
            stream.write('{broken')
        return path

    # --- 壊れた月ファイル ---
    def test_corrupt_month_is_protected_and_backed_up(self):
        path = self._corrupt_march()
        manager = self._fresh()
        self.assertIn((2026, 3), manager.unreadable_months)
        self.assertTrue(any('保存できません' in warning for warning in manager.load_warnings))
        self.assertTrue(any(name.startswith('2026_03.json.corrupt_')
                            for name in os.listdir(os.path.dirname(path))))
        with self.assertRaises(DataFileError):
            manager.apply_transaction_changes({'2026-3-6-2': [['B', '200', '']]})
        self.assertNotIn('2026-3-6-2', manager.data)  # 変更前に中止する
        manager.data['2026-3-7-2'] = [validate(['C', '1', ''])]
        with self.assertRaises(DataFileError):
            manager._save_complete_month(2026, 3)
        with open(path, encoding='utf-8') as stream:
            self.assertEqual(stream.read(), '{broken')

    def test_corrupted_after_load_raises_oserror_subclass(self):
        path = self._corrupt_march()
        with self.assertRaises(OSError):
            self.manager.apply_transaction_changes({'2026-3-6-2': [['B', '200', '']]})
        self.assertNotIn('2026-3-6-2', self.manager.data)  # ロールバック済み
        with open(path, encoding='utf-8') as stream:
            self.assertEqual(stream.read(), '{broken')

    def test_csv_replace_refuses_protected_month_before_changes(self):
        self._corrupt_march()
        manager = self._fresh()
        before = dict(manager.data)
        with self.assertRaises(DataFileError):
            manager.apply_csv_import({}, 0, (2026, 1), (2026, 12), 'replace')
        self.assertEqual(manager.data, before)

    def test_subscriptions_skip_protected_month(self):
        self._corrupt_march()
        manager = self._fresh()
        manager.save_subscription('S', 'P', '500', 10, '', '2026-03-01')
        self.assertEqual(manager.generate_due_subscriptions(datetime.date(2026, 3, 31)), 0)

    # --- 古い不正行 ---
    def _write_invalid_row(self):
        path = self.manager._get_data_file_path(2025, 1)
        with open(path, 'w', encoding='utf-8') as stream:
            json.dump({'data': {'3': [{'列目': '2', '支払先': 'X', '金額': 'abc', '詳細': ''}]}}, stream)

    def test_invalid_legacy_row_does_not_block_restore_or_import(self):
        self._write_invalid_row()
        manager = self._fresh()
        self.assertTrue(any('不正な明細が1件' in warning for warning in manager.load_warnings))
        point = manager.snapshot('test')
        manager.restore_snapshot(point)
        self.assertEqual(manager.data['2025-1-3-2'][0][1], 'abc')
        self.assertEqual(manager.duplicate_candidates({'2025-1-3-2': [['X', '0', '']]}),
                         [('2025-1-3-2', ['X', '0', '', '', '', '', '', ''])])

    def test_invalid_column_key_protects_month_instead_of_breaking_restore(self):
        path = self.manager._get_data_file_path(2025, 2)
        with open(path, 'w', encoding='utf-8') as stream:
            json.dump({'data': {'3': [{'列目': 'x', '支払先': 'X', '金額': '1'}]}}, stream)
        manager = self._fresh()
        self.assertIn((2025, 2), manager.unreadable_months)
        self.assertTrue(all(manager._parse_key(key) for key in manager.data))
        manager.restore_snapshot(manager.snapshot('test'))  # 例外にならない

    def test_padded_keys_are_merged(self):
        path = self.manager._get_data_file_path(2025, 3)
        with open(path, 'w', encoding='utf-8') as stream:
            json.dump({'data': {'05': [{'列目': '02', '支払先': 'A', '金額': 1},
                                       {'列目': 2, '支払先': 'B', '金額': '2'}]}}, stream)
        manager = self._fresh()
        self.assertEqual([row[:2] for row in manager.data['2025-3-5-2']], [['A', '1'], ['B', '2']])
        manager.apply_transaction_changes({'2025-3-5-2': [validate(['A', '200', ''])]})
        reloaded = self._fresh()
        self.assertEqual(reloaded.cell_total('2025-3-5-2'), 200)
        with open(path, encoding='utf-8') as stream:
            self.assertEqual(list(json.load(stream)['data']), ['5'])
        reloaded.apply_transaction_changes({'2025-3-5-2': []})
        self.assertEqual(self._fresh().data, {})

    def test_day_aliases_keep_all_other_entries(self):
        path = self.manager._get_data_file_path(2026, 4)
        data = {'05': [{'列目': '1', '金額': '10'}],
                '5': [{'列目': '1', '金額': '20'}, {'列目': '2', '金額': '30'}],
                '00': [{'列目': '3', '金額': '900'}]}
        with open(path, 'w', encoding='utf-8') as stream:
            json.dump({'data': data}, stream)
        manager = self._fresh()
        manager.apply_transaction_changes({'2026-4-5-2': [validate(['店', '40'])]})
        other = self._fresh()
        self.assertEqual(other.cell_total('2026-4-5-1'), 30)
        self.assertEqual(other.cell_total('2026-4-5-2'), 40)
        self.assertEqual(other.monthly_income(2026, 4), 900)

    def test_missing_column_keeps_month_writable_and_preserves_the_record(self):
        # 列目の無い明細が1件あっても月全体は保存禁止にしない。その明細はファイルに残し続ける。
        path = self.manager._get_data_file_path(2026, 3)
        for bad_row in ({'金額': '800'}, {'列目': '', '金額': '800'}, {'列目': None, '金額': '800'}):
            with self.subTest(row=bad_row):
                content = json.dumps({'data': {'5': [{'列目': 2, '金額': '100'}, bad_row]}})
                with open(path, 'w', encoding='utf-8') as stream:
                    stream.write(content)
                manager = self._fresh()
                self.assertNotIn((2026, 3), manager.unreadable_months)
                self.assertTrue(manager.load_warnings)
                for target in (manager, self.manager):
                    target.apply_transaction_changes({'2026-3-5-2': [['A', '200', '']]})
                    with open(path, encoding='utf-8') as stream:
                        self.assertEqual(json.load(stream)['data']['5'].count(bad_row), 1)

    def test_invalid_amount_or_points_zero_the_whole_row(self):
        rows = [['店', amount, '', points, 'カード'] for amount, points in
                [('100', '200'), ('100', '-1'), ('100', 'abc'), ('abc', '20')]]
        key = '2026-3-5-1'
        self.manager.apply_transaction_changes({key: rows})
        manager = self._fresh()
        self.assertIn('不正な明細が4件', manager.load_warnings[0])
        self.assertEqual(manager.monthly_spending(2026, 3)[1], 0)
        self.assertEqual([item['amount'] for item in manager.search_transactions('店')], ['0'] * 4)
        self.assertEqual([manager.charged_amount(row) for row in manager.data[key]], [0] * 4)
        self.assertEqual(manager.data[key][0][3], '200')
        manager.apply_transaction_changes({key: [validate(['店', '100', '', '20'])]})
        self.assertEqual(self._fresh().cell_total(key), 80)

    def test_restore_can_overwrite_backed_up_corrupt_month(self):
        point = self.manager.snapshot('before')  # 3月のデータがまだ無い状態
        path = self._corrupt_march()
        manager = self._fresh()
        self.assertIn((2026, 3), manager.corrupt_backups)
        manager.data['2026-3-9-2'] = [validate(['復元前', '1', ''])]
        manager.restore_snapshot(point)
        self.assertNotIn((2026, 3), manager.unreadable_months)
        with open(path, encoding='utf-8') as stream:
            self.assertEqual(json.load(stream)['data'], {})

    def test_restore_point_listing_reads_header(self):
        self.manager.data = {'2026-1-1-2': [validate(['A', '1', '']), validate(['B', '2', ''])]}
        path = self.manager.snapshot('ヘッダー')
        point = next(p for p in self.manager.restore_points() if p[0] == path)
        self.assertEqual(point[2:], ('ヘッダー', 2))

    # --- バックアップ ---
    def test_exit_backup_is_restorable_and_has_settings(self):
        self.manager.custom_columns = ['趣味']
        self.manager.save_settings()
        self.manager.apply_transaction_changes({'2026-4-1-12': [['店', '300', '']]})
        self.manager.save_backup()
        point = next(p for p in self.manager.restore_points() if p[2] == 'アプリ終了時のバックアップ')
        self.manager.custom_columns = []
        self.manager.data = {}
        self.manager.restore_snapshot(point[0])
        self.assertEqual(self.manager.custom_columns, ['趣味'])
        self.assertIn('2026-4-1-12', self.manager.data)

    # --- CSV ---
    def test_csv_formula_cells_are_escaped_and_round_trip(self):
        formula = '=HYPERLINK("http://x")'
        self.manager.data = {'2026-4-1-2': [validate([formula, '-50', '+memo'])]}
        path = os.path.join(self.root, 'out.csv')
        self.manager.export_csv(path, (2026, 4), (2026, 4), ['日付', '交通', '外食'])
        with open(path, encoding='utf-8-sig', newline='') as stream:
            row = list(csv.reader(stream))[1]
        self.assertEqual(row[5], "'" + formula)
        self.assertEqual(row[6], '-50')  # 金額は数値のまま
        imported, _ = self.manager.preview_csv(path, (2026, 4), (2026, 4), 3)
        self.assertEqual(imported['2026-4-1-2'][0][:3], [formula, '-50', '+memo'])

    # --- 収入の受取日 ---
    def test_income_received_day_round_trip(self):
        key = '2026-6-0-3'
        self.manager.apply_transaction_changes({key: [validate(['会社', '300000', '給与', '', '', '', '', '２５日'])]})
        self.assertEqual(self.manager.data[key][0][7], '25')
        manager = self._fresh()
        self.assertEqual(manager.data[key][0][7], '25')
        path = os.path.join(self.root, 'income.csv')
        manager.export_csv(path, (2026, 6), (2026, 6), ['日付'] * 12)
        imported, _ = manager.preview_csv(path, (2026, 6), (2026, 6), 12)
        self.assertEqual(imported[key][0][7], '25')
        with self.assertRaises(ValueError):
            validate(['会社', '1', '', '', '', '', '', '32'])
        # 支出の明細には受取日を書き出さない
        manager.apply_transaction_changes({'2026-6-1-2': [['店', '100', '']]})
        with open(manager._get_data_file_path(2026, 6), encoding='utf-8') as stream:
            self.assertNotIn('受取日', json.dumps(json.load(stream)['data']['1'], ensure_ascii=False))

    # --- 金額 ---
    def test_fullwidth_amounts(self):
        self.assertEqual(parse_integer('￥１，２００'), 1200)
        self.assertEqual(parse_amount('abc'), 0)
        self.assertEqual(validate(['店', '１２０', ''])[1], '120')

    # --- Undo ---
    def test_undo_does_not_overwrite_later_changes(self):
        from ui.main_window import MainWindow
        key = '2026-5-1-2'
        app = SimpleNamespace(data_manager=self.manager, undo_stack=[], max_undo_count=50,
                              current_year=2026, current_month=5, root=None,
                              _update_month_buttons=lambda: None, _show_month=lambda month: None)
        previous = self.manager.apply_transaction_changes({key: [['A', '100', '']]})
        MainWindow._save_undo_state(app, 'paste', previous)
        # 自動登録などで同じセルが後から変わる
        self.manager.apply_transaction_changes({key: [['A', '100', ''], ['自動', '500', '']]})
        with patch('ui.main_window.messagebox') as box:
            MainWindow._undo(app)
        box.showwarning.assert_called_once()
        self.assertEqual(len(self.manager.data[key]), 2)
        self.assertEqual(app.undo_stack, [])

    def test_undo_restores_when_unchanged(self):
        from ui.main_window import MainWindow
        key = '2026-5-2-2'
        app = SimpleNamespace(data_manager=self.manager, undo_stack=[], max_undo_count=50,
                              current_year=2026, current_month=5, root=None,
                              _update_month_buttons=lambda: None, _show_month=lambda month: None)
        previous = self.manager.apply_transaction_changes({key: [['A', '100', '']]})
        MainWindow._save_undo_state(app, 'paste', previous)
        MainWindow._undo(app)
        self.assertNotIn(key, self.manager.data)


if __name__ == '__main__':
    unittest.main()
