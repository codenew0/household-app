import copy
import datetime
import os
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import config
from models.data_manager import DataManager
from models.transactions import cash_amount, normalize


class ProductivityTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.paths = patch.multiple(
            config,
            JSON_DIR=self.directory.name,
            SETTINGS_FILE=os.path.join(self.directory.name, 'settings.json'),
            DATA_ROOT_DIR=os.path.join(self.directory.name, 'data'),
        )
        self.paths.start(); self.addCleanup(self.paths.stop)
        self.manager = DataManager()
        self.key = '2026-9-1-3'
        self.row = ['店', '1000', '牛乳', '200', 'カード', '未確定', 'run']
        self.manager.data = {self.key: [self.row[:] ]}
        self.manager.save_transactions([self.key])

    def test_confirm_excludes_points_and_can_restore(self):
        self.manager.edit_entries([(self.key, 0, self.row[:])], 'confirm')
        self.assertEqual(cash_amount(self.manager.data[self.key][0]), 800)
        point = next(p for p in self.manager.restore_points() if p[2] == '明細の一括確定直前')
        self.manager.restore_snapshot(point[0])
        self.assertEqual(self.manager.data[self.key][0][5], '未確定')
        other = DataManager(); other.load_data()
        self.assertEqual(other.data[self.key][0][5], '未確定')

    def test_delete_multiple_indices(self):
        self.manager.data[self.key] = [self.row[:], ['別', '200', '', '0', '', '', '']]
        refs = [(self.key, i, copy.deepcopy(row)) for i, row in enumerate(self.manager.data[self.key])]
        self.manager.edit_entries(refs, 'delete')
        self.assertEqual(self.manager.get_transaction_data(self.key), [])

    def test_reject_stale_selection(self):
        original = copy.deepcopy(self.manager.data)
        with self.assertRaises(ValueError):
            self.manager.edit_entries([(self.key, 0, ['changed'])], 'delete')
        self.assertEqual(self.manager.data, original)

    def test_suggestion_ignores_pending(self):
        self.assertIsNone(self.manager.partner_suggestion('店'))
        self.manager.data['2026-9-2-2'] = [['店', '100', '', '', '現金', '', '']]
        self.assertEqual(self.manager.partner_suggestion('店'), (2, '現金'))

    def test_budget_and_monthly_totals(self):
        self.manager.data['2026-9-2-3'] = [['店', '500', '', '100', '', '', '']]
        self.manager.data['2026-9-0-3'] = [['給与', '50000', '', '', '', '', '']]
        self.manager.budgets = {'2026-09': {'0': 30000, '3': 10000}}
        self.manager.save_settings()
        self.assertEqual(self.manager.monthly_spending(2026, 9)[3], 400)
        other = DataManager(); other.load_settings()
        self.assertEqual(other.budgets, self.manager.budgets)

    def test_duplicate_preview_is_non_mutating(self):
        path = os.path.join(self.directory.name, 'data.csv')
        self.manager.export_csv(path, (2026, 9), (2026, 9), config.DefaultColumns.ITEMS)
        before = copy.deepcopy(self.manager.data)
        preview = self.manager.import_csv(path, (2026, 9), (2026, 9), 'append', 12, preview_only=True)
        self.assertEqual(self.manager.data, before)
        self.assertEqual(len(self.manager.duplicate_candidates(preview)), 1)
        self.assertEqual(self.manager.duplicate_candidates(preview, include_existing=False), [])
        preview[self.key].append(self.row[:])
        self.assertEqual(len(self.manager.duplicate_candidates(preview, include_existing=False)), 1)

    def test_csv_replace_has_restore_point(self):
        path = os.path.join(self.directory.name, 'data.csv')
        # 対象月0件なら消さずに中止するため、別の明細で置き換えて復元する。
        with open(path, 'w', encoding='utf-8') as stream:
            stream.write('年,月,日,列番号,支払先,金額,メモ\n2026,9,2,3,別の店,200,パン\n')
        self.manager.import_csv(path, (2026, 9), (2026, 9), 'replace', 12)
        self.assertEqual(self.manager.cell_total('2026-9-2-3'), 200)
        self.assertNotIn(self.key, self.manager.data)
        point = next(p for p in self.manager.restore_points() if p[2] == 'CSV取り込みの直前')
        self.manager.restore_snapshot(point[0])
        self.assertEqual(self.manager.data[self.key][0], normalize(self.row))

    def test_next_payment_clamps_and_future_start(self):
        self.manager.save_subscription('動画', '店', '1000', 31, 'カード', '2026-02-01')
        result = self.manager.subscription_forecast(datetime.date(2026, 2, 5))
        self.assertEqual(result[0][1], datetime.date(2026, 2, 28))

    def test_recurring_forecast_respects_interval_and_count(self):
        self.manager.save_subscription(
            '保険', '保険会社', '12000', 5, '口座振替', '2026-01-01',
            kind='サブスクリプション', interval_months=6, payment_count=2)
        result = self.manager.subscription_forecast(datetime.date(2026, 2, 1))
        self.assertEqual(result[0][1], datetime.date(2026, 7, 5))
        self.assertEqual(self.manager.recurring_payment_year_total(datetime.date(2026, 1, 1)), 24000)
        self.assertEqual(self.manager.subscription_forecast(datetime.date(2026, 8, 1)), [])

    def test_next_registration_excludes_today_closed_month_and_imports(self):
        manager = self.manager
        item = manager.save_subscription('動画', '店', '1000', 31, 'カード', '2026-01-01')
        today = datetime.date(2026, 1, 31)
        manager.generate_due_subscriptions(today)
        manager.set_month_closed(2026, 2, True)
        manager.data['2026-3-31-1'] = [normalize(['店', '1000', '動画', 0, 'カード', '', item['id'] + ':2026-03'])]
        self.assertEqual(manager.subscription_forecast(today)[0][1], datetime.date(2026, 4, 30))
        self.assertEqual(manager.recurring_payment_year_total(today), 9000)

    def test_disk_snapshot_before_edit(self):
        self.manager._last_routine_snapshot = None
        self.manager.data[self.key] = []
        self.manager.save_transaction(self.key)
        point = next(p for p in self.manager.restore_points() if p[2] == '明細変更の直前' and p[3] == 1)
        self.manager.restore_snapshot(point[0])
        self.assertEqual(self.manager.data[self.key][0], normalize(self.row))

    def test_routine_snapshots_are_throttled(self):
        self.manager._last_routine_snapshot = None
        self.assertIsNotNone(self.manager.snapshot('明細変更の直前'))
        self.assertIsNone(self.manager.snapshot('明細変更の直前'))
        self.assertIsNotNone(self.manager.snapshot('CSV取り込みの直前'))

    def test_restore_points_are_limited(self):
        self.manager.MAX_RESTORE_POINTS = 3
        for index in range(6):
            self.manager.snapshot(f'test {index}')
        self.assertEqual(len(self.manager.restore_points()), 3)


if __name__ == '__main__':
    unittest.main()
