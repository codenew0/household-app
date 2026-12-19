import copy
import datetime
import json
import subprocess
import os
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import config
from models.data_manager import DataManager
from models.clipboard import decode_clipboard, decode_detail_rows, PLAIN_AMOUNT, DETAIL_ROWS, CELL_BLOCK
from utils.instance_lock import acquire_lock, release_lock
from utils.receipt_ocr import recognize_layout
from models.transactions import cash_amount, normalize, PENDING, validate


class FeatureTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.root_dir = self.directory.name
        self.patch = patch.multiple(
            config,
            JSON_DIR=self.root_dir,
            SETTINGS_FILE=os.path.join(self.root_dir, 'settings.json'),
            DATA_ROOT_DIR=os.path.join(self.root_dir, 'data'),
        )
        self.patch.start()
        self.addCleanup(self.patch.stop)
        self.manager = DataManager()

    def subscription(self, day=31, start='2026-01-01'):
        return self.manager.save_subscription('動画', '配信会社', '1000', day, 'カード', start)

    def test_detail_clipboard_rejects_malformed_rows_and_ignores_empty_list(self):
        self.assertEqual(decode_detail_rows('[]'), [])
        self.assertEqual(decode_detail_rows('店\t100\tメモ')[0][:3], ['店', '100', 'メモ'])
        for text in ('[["店"]]', '[null]', '[{"day":1,"col_idx":1,"data":[123]}]'):
            with self.subTest(text=text), self.assertRaises(ValueError):
                decode_detail_rows(text)

    def test_clipboard_rejects_duplicate_and_boolean_positions(self):
        cell = {'day': 1, 'col_idx': 1, 'data': []}
        with self.assertRaises(ValueError):
            decode_clipboard(json.dumps([cell, cell]))
        cell['day'] = True
        with self.assertRaises(ValueError):
            decode_clipboard(json.dumps([cell]))

    def test_transaction_save_failure_restores_disk_and_memory(self):
        key = '2026-7-1-1'
        before = [normalize(['旧店舗', '100', ''])]
        self.manager.data[key] = before
        self.manager.save_transaction(key)
        with patch.object(self.manager, 'save_transactions', side_effect=[OSError('disk full'), None]):
            with self.assertRaises(OSError):
                self.manager.apply_transaction_changes({key: [normalize(['新店舗', '200', ''])]})
        self.assertEqual(self.manager.data[key], before)
        self.assertNotIn('新店舗', self.manager.get_transaction_partners_list())
        other = DataManager(json_dir=self.root_dir)
        other.load_data()
        self.assertEqual(other.data[key], before)

    def test_batch_save_writes_each_month_only_once(self):
        changes = {f'2026-7-{day}-1': [normalize(['店', '100', ''])] for day in range(1, 10)}
        self.manager.data.update(changes)
        with patch.object(self.manager, '_save_month_data', wraps=self.manager._save_month_data) as save:
            self.manager.save_transactions(changes, create_snapshot=False)
        self.assertEqual(save.call_count, 1)
        other = DataManager(json_dir=self.root_dir)
        other.load_data()
        self.assertEqual(other.data, changes)

    def test_batch_save_converts_only_affected_days_in_one_scan(self):
        manager = self.manager
        manager.data = {f'2026-{month}-{day}-{column}': [validate(['店', '100'])]
                        for month in range(1, 13) for day in range(1, 29) for column in (1, 2)}
        with patch.object(manager, 'iter_cells', wraps=manager.iter_cells) as scan, \
                patch.object(manager, '_to_new_format_transaction', wraps=manager._to_new_format_transaction) as convert:
            manager.save_transactions(['2026-1-2-1', '2026-12-3-2'], create_snapshot=False)
            scan.assert_called_once()
            self.assertEqual(convert.call_count, 4)
        other = DataManager(json_dir=self.root_dir)
        other.load_data()
        self.assertEqual(set(other.data), {'2026-1-2-1', '2026-1-2-2', '2026-12-3-1', '2026-12-3-2'})

    def test_recurring_since_keeps_original_number_and_month_end(self):
        manager = self.manager
        item = manager.save_subscription('分割', '店', '100', 31, '現金', '2020-02-01',
                                         kind='分割払い', interval_months=6, payment_count=10)
        schedule = manager.iter_recurring_payment_dates(item, since=datetime.date(2023, 9, 1))
        self.assertEqual(list(schedule), [(9, datetime.date(2024, 2, 29)), (10, datetime.date(2024, 8, 31))])

    def test_second_month_failure_restores_only_written_month(self):
        before = {f'2026-{month}-1-1': [validate(['店', '100'])] for month in (6, 7, 8)}
        self.manager.apply_transaction_changes(before)
        save_month = self.manager._save_month_data
        attempts = []

        def fail_in_july(year, month, days):
            attempts.append(month)
            if month == 7:
                raise OSError('July unavailable')
            save_month(year, month, days)

        with patch.object(self.manager, '_save_month_data', side_effect=fail_in_july):
            with self.assertRaisesRegex(OSError, 'July unavailable'):
                self.manager.apply_transaction_changes({key: [] for key in before})
        self.assertEqual(attempts, [6, 7, 6])
        self.assertEqual(self.manager.data, before)
        other = DataManager(json_dir=self.root_dir)
        other.load_data()
        self.assertEqual(other.data, before)

    def test_snapshot_reads_explicit_storage_paths(self):
        other = DataManager(json_dir=os.path.join(self.root_dir, 'separate'))
        other.data = {'2026-7-1-1': [normalize(['別保存先', '123', ''])]}
        other.save_transaction('2026-7-1-1')
        path = other.snapshot('test', from_disk=True)
        with open(path, encoding='utf-8') as stream:
            state = json.load(stream)
        self.assertEqual(state['data'], other.data)

    def test_final_installment_at_maximum_year(self):
        item = {'start': '9999-12-01', 'day': 31, 'interval_months': 1, 'payment_count': 1}
        self.assertEqual(list(self.manager.iter_recurring_payment_dates(item)),
                         [(1, datetime.date(9999, 12, 31))])

    def test_bulk_edit_rejects_duplicate_and_negative_references(self):
        key = '2026-7-1-1'
        row = normalize(['shop', '100', ''])
        self.manager.data[key] = [row]
        for references in ([(key, -1, row)], [(key, 0, row), (key, 0, row)]):
            with self.subTest(references=references), patch.object(self.manager, 'snapshot') as snapshot:
                with self.assertRaises(ValueError):
                    self.manager.edit_entries(references, 'delete')
                snapshot.assert_not_called()
                self.assertEqual(self.manager.data[key], [row])

    @unittest.skipUnless(os.name == 'nt', 'Windows OCR')
    def test_ocr_timeout_is_reported_as_recognition_failure(self):
        with patch('utils.receipt_ocr.subprocess.run', side_effect=subprocess.TimeoutExpired('OCR', 90)):
            with self.assertRaisesRegex(RuntimeError, '時間内'):
                recognize_layout('receipt.jpg')

    def test_instance_lock_contention_and_reopen(self):
        path = os.path.join(self.root_dir, 'app.lock')
        with open(path, 'w', encoding='utf-8') as stream:
            stream.write('stale process')
        first = acquire_lock(path)
        self.assertIsNotNone(first)
        try:
            second = acquire_lock(path)
            try:
                self.assertIsNone(second)
            finally:
                release_lock(second)
        finally:
            release_lock(first)
        again = acquire_lock(path)
        try:
            self.assertIsNotNone(again)
        finally:
            release_lock(again)

    def test_month_end_catchup_pending_and_restart_idempotency(self):
        self.subscription()
        self.assertEqual(self.manager.generate_due_subscriptions(datetime.date(2026, 3, 1)), 2)
        self.assertIn('2026-2-28-7', self.manager.data)
        self.assertEqual(sum(cash_amount(row) for rows in self.manager.data.values() for row in rows), 0)
        other = DataManager()
        other.load_settings()
        other.load_data()
        self.assertEqual(other.generate_due_subscriptions(datetime.date(2026, 3, 1)), 0)
        self.assertEqual(len(other.data), 2)

    def test_deleted_occurrence_stays_deleted(self):
        self.subscription()
        self.manager.generate_due_subscriptions(datetime.date(2026, 1, 31))
        self.manager.set_transaction_data("2026-1-31-7", [])
        self.manager.save_transaction('2026-1-31-7')
        other = DataManager()
        other.load_settings()
        other.load_data()
        self.assertEqual(other.generate_due_subscriptions(datetime.date(2026, 1, 31)), 0)
        self.assertEqual(other.data, {})

    def test_start_date_disabled_and_leap_year(self):
        s = self.subscription(start='2024-02-01')
        self.assertEqual(self.manager.generate_due_subscriptions(datetime.date(2024, 2, 28)), 0)
        self.assertEqual(self.manager.generate_due_subscriptions(datetime.date(2024, 2, 29)), 1)
        self.manager.subscriptions[0]['enabled'] = False
        self.assertEqual(self.manager.generate_due_subscriptions(datetime.date(2024, 5, 31)), 0)

    def test_reenabled_subscription_does_not_backfill_disabled_months(self):
        item = self.manager.save_subscription('動画', '店', '100', 1, '', '2026-01-01')
        self.manager.generate_due_subscriptions(datetime.date(2026, 1, 1))
        item['enabled'] = False
        self.manager.generate_due_subscriptions(datetime.date(2026, 3, 1))
        item['enabled'] = True
        self.assertEqual(self.manager.generate_due_subscriptions(datetime.date(2026, 4, 1)), 1)
        self.assertNotIn('2026-2-1-7', self.manager.data)
        self.assertNotIn('2026-3-1-7', self.manager.data)

    def test_points_pending_json_csv_roundtrip(self):
        rows = [['店', '1000', '商品', '200', 'カード', '', ''],
                ['動画', '1000', '契約', '0', 'カード', PENDING, 'id:2026-07']]
        self.manager.data = {'2026-7-1-7': rows}
        self.manager.save_data()
        self.manager.load_data()
        self.assertEqual(self.manager.data['2026-7-1-7'], [normalize(row) for row in rows])
        self.assertEqual(sum(map(cash_amount, rows)), 800)
        path = os.path.join(self.root_dir, 'roundtrip.csv')
        self.manager.export_csv(path, (2026, 7), (2026, 7), config.DefaultColumns.ITEMS)
        self.manager.import_csv(path, (2026, 7), (2026, 7), 'replace', 12)
        self.assertEqual(self.manager.data['2026-7-1-7'], [normalize(row) for row in rows])
        self.assertEqual(sum(int(item['amount']) for item in self.manager.search_transactions('')), 800)
        results = self.manager.search_transactions('カード')
        self.assertEqual(results[0]['gross_amount'], '1000')
        self.assertEqual(results[0]['points'], '200')
        self.assertEqual(results[0]['payment_method'], 'カード')
        self.assertEqual(results[0]['memo'], '商品')
        self.assertEqual(results[1]['status'], PENDING)

    def test_save_failure_does_not_mark_occurrence_generated(self):
        self.subscription()
        with patch.object(self.manager, 'save_transactions', side_effect=OSError('disk full')):
            with self.assertRaises(OSError):
                self.manager.generate_due_subscriptions(datetime.date(2026, 1, 31))
        self.assertEqual(self.manager.data, {})
        self.assertEqual(self.manager.subscription_runs, set())
        self.assertEqual(self.manager.generate_due_subscriptions(datetime.date(2026, 1, 31)), 1)

    def test_idle_subscription_check_skips_history_and_saves(self):
        self.subscription()
        today = datetime.date(2026, 1, 31)
        self.assertEqual(self.manager.generate_due_subscriptions(today), 1)
        with patch.object(self.manager, 'data') as data, \
                patch.object(self.manager, 'save_settings') as settings, \
                patch.object(self.manager, 'save_transactions') as transactions, \
                patch('models.data_manager.copy.deepcopy') as copied:
            self.assertEqual(self.manager.generate_due_subscriptions(today), 0)
            data.values.assert_not_called()
            copied.assert_not_called()
            settings.assert_not_called()
            transactions.assert_not_called()

    def test_subscription_settings_error_rolls_back_and_retry_keeps_one_of_each(self):
        key = '2026-1-31-7'
        today = datetime.date(2026, 1, 31)
        self.subscription()
        self.manager.save_subscription('音楽', '音楽会社', '500', 31, 'カード', '2026-01-01')
        self.manager.apply_transaction_changes({key: [validate(['既存', '200'])]})
        with patch.object(self.manager, 'save_settings', side_effect=OSError('disk')):
            with self.assertRaises(OSError):
                self.manager.generate_due_subscriptions(today)
        self.assertFalse(self.manager.subscription_runs)
        self.assertEqual(len(self.manager.data[key]), 1)
        other = DataManager(json_dir=self.root_dir)
        other.load_data()
        self.assertEqual(other.data, self.manager.data)
        self.assertEqual(self.manager.generate_due_subscriptions(today), 2)
        other.load_data()
        other.load_settings()
        self.assertEqual(other.generate_due_subscriptions(today), 0)
        self.assertEqual([row[0] for row in other.data[key]], ['既存', '配信会社', '音楽会社'])
        self.assertEqual(other.cell_total(key), 200)

    def test_interrupted_registration_recovers_id_even_if_cell_changed(self):
        item = self.subscription()
        occurrence = item['id'] + ':2026-01'
        self.manager.apply_transaction_changes({
            '2026-1-30-2': [validate(['移動済み', '1000', '', '0', '', PENDING, occurrence])]})
        self.assertEqual(self.manager.generate_due_subscriptions(datetime.date(2026, 1, 31)), 0)
        other = DataManager(json_dir=self.root_dir)
        other.load_settings()
        other.load_data()
        self.assertEqual(other.subscription_runs, {occurrence})
        self.assertEqual(list(other.data), ['2026-1-30-2'])

    def test_recurring_payment_interval_category_and_start_anchor(self):
        self.manager.save_subscription(
            '水道', '水道局', '3000', 10, '口座振替', '2026-01-20',
            kind='公共料金', category='光熱・通信', interval_months=3)
        self.assertEqual(self.manager.generate_due_subscriptions(datetime.date(2026, 7, 31)), 2)
        self.assertIn('2026-4-10-9', self.manager.data)
        self.assertIn('2026-7-10-9', self.manager.data)
        self.assertNotIn('2026-1-10-9', self.manager.data)

    def test_installment_stops_at_count_and_records_progress(self):
        self.manager.save_subscription(
            'パソコン', '家電店', '10000', 15, 'カード', '2026-01-01',
            kind='分割払い', category='通販', interval_months=1, payment_count=3)
        self.assertEqual(self.manager.generate_due_subscriptions(datetime.date(2026, 12, 31)), 3)
        memos = [row[2] for rows in self.manager.data.values() for row in rows]
        self.assertEqual(memos, ['パソコン (1/3回)', 'パソコン (2/3回)', 'パソコン (3/3回)'])

    def test_installment_requires_count_and_legacy_subscription_defaults(self):
        with self.assertRaises(ValueError):
            self.manager.save_subscription(
                '端末', '店', '1000', 1, 'カード', '2026-01-01', kind='分割払い')
        legacy = {'id': 'old', 'name': '動画', 'partner': '店', 'amount': '500',
                  'day': 1, 'method': 'カード', 'start': '2026-01-01', 'enabled': True}
        values = self.manager.recurring_payment_values(legacy)
        self.assertEqual((values['kind'], values['category'], values['interval_months']),
                         ('サブスクリプション', 'サブスク', 1))

    def test_old_three_field_rows_still_count_cash(self):
        self.assertEqual(cash_amount(['店', '1200', 'メモ']), 1200)
        self.assertEqual(normalize(['店', '1200', 'メモ'])[3:], ['', '', '', '', ''])

    def test_payment_methods_persist_and_delete_keeps_history(self):
        self.manager.add_payment_method('テストカード')
        self.manager.data = {'2026-7-1-1': [['店', '100', '', '0', 'テストカード']]}
        other = DataManager()
        other.load_settings()
        self.assertIn('テストカード', other.payment_methods)
        self.manager.remove_payment_method('テストカード')
        other.load_settings()
        self.assertNotIn('テストカード', other.payment_methods)
        self.assertEqual(self.manager.data['2026-7-1-1'][0][4], 'テストカード')
        with self.assertRaises(ValueError):
            self.manager.add_payment_method('  ')

    def test_points_are_deducted_and_full_points_payment_is_zero(self):
        self.assertEqual(cash_amount(validate(['店', '1,000', '商品', '200'])), 800)
        self.assertEqual(cash_amount(validate(['店', '1000', '商品', '1000'])), 0)
        self.assertEqual(cash_amount(validate(['店', '-100', '返金', '0'])), -100)
        with self.assertRaises(ValueError):
            validate(['店', '1000', '商品', '1001'])
        with self.assertRaises(ValueError):
            validate(['店', '1000', '商品', '-1'])

    def test_clipboard_formats_are_validated(self):
        kind, rows = decode_clipboard('1,200')
        self.assertEqual((kind, rows[0][1]), (PLAIN_AMOUNT, '1200'))
        kind, rows = decode_clipboard('[["店", "500", "メモ"]]')
        self.assertEqual((kind, rows[0][:3]), (DETAIL_ROWS, ['店', '500', 'メモ']))
        kind, cells = decode_clipboard(
            '[{"day": 1, "col_idx": 2, "data": [["店", "300", ""]]}]')
        self.assertEqual((kind, cells[0]['data'][0][1]), (CELL_BLOCK, '300'))
        with self.assertRaises(ValueError):
            decode_clipboard('[{"day": "1", "col_idx": 2, "data": []}]')


if __name__ == '__main__':
    unittest.main()
