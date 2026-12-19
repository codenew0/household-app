"""月締め・見直しと、CSV上書きの保護。実データの代わりに一時ディレクトリを使う。"""
import datetime as dt
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from models.data_manager import DataManager
from models.receipts import check_receipt_edit
from models.review import closing_summary, duplicate_positions, import_totals, review_entries
from models.transactions import PENDING, validate


class ReviewTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.manager = DataManager(json_dir=directory.name)
        self.key = '2026-2-3-1'
        self.row = validate(['店', '100', '小物', '10', '現金'])
        self.manager.apply_transaction_changes({self.key: [self.row]})

    def test_close_protects_edits_and_import_including_mixed_months(self):
        self.manager.set_month_closed(2026, 2, True)
        manager = DataManager(json_dir=self.manager.JSON_DIR)
        manager.load_settings()
        manager.load_data()
        self.assertTrue(manager.is_closed(2026, 2))
        with self.assertRaisesRegex(OSError, '締め済み'):
            manager.apply_transaction_changes({'2026-1-4-1': [self.row], self.key: []})
        with self.assertRaises(OSError):
            manager.apply_csv_import({'2026-1-1-1': [self.row]}, 1, (2026, 1), (2026, 2), 'replace')
        with self.assertRaises(OSError):
            manager.edit_entries([(self.key, 0, self.row)], 'delete')
        self.assertEqual(manager.data, {self.key: [self.row]})
        manager.set_month_closed(2026, 2, False)
        manager.apply_transaction_changes({self.key: []})
        self.assertNotIn(self.key, manager.data)

    def test_close_skips_recurring_and_restores_locks_from_snapshot(self):
        manager = self.manager
        manager.save_subscription('動画', '動画店', '100', 1, '', '2026-02-01')
        manager.set_month_closed(2026, 2, True)
        self.assertEqual(manager.generate_due_subscriptions(dt.date(2026, 3, 1)), 1)
        point = manager.snapshot('締めた状態')
        with self.assertRaises(OSError):
            manager.restore_snapshot(point)
        manager.set_month_closed(2026, 2, False)
        self.assertEqual(manager.generate_due_subscriptions(dt.date(2026, 3, 1)), 1)
        manager.restore_snapshot(point)
        self.assertTrue(manager.is_closed(2026, 2))
        self.assertEqual(manager.get_transaction_data(self.key), [self.row])
        self.assertEqual(manager.generate_due_subscriptions(dt.date(2026, 3, 1)), 0)

    def test_close_failure_leaves_month_open(self):
        with patch.object(self.manager, 'save_settings', side_effect=OSError('disk')):
            with self.assertRaises(OSError):
                self.manager.set_month_closed(2026, 2, True)
        self.assertFalse(self.manager.is_closed(2026, 2))

    def test_closing_uses_card_due_date_and_includes_invoice_only(self):
        m = self.manager
        m.set_payment_rule('現金', 31, 10, 1)
        m.set_billing_actual('現金', dt.date(2026, 3, 10), 100)
        m.set_billing_actual('別カード', dt.date(2026, 3, 27), 800)
        m.data['2026-3-1-1'] = [['店', '400', '', '', '現金', PENDING]]
        pending, bills = closing_summary(m, 2026, 3)
        self.assertEqual(pending, 1)
        self.assertEqual(bills['現金', dt.date(2026, 3, 10)], (90, 100))
        self.assertEqual(bills['別カード', dt.date(2026, 3, 27)], (0, 800))

    def test_review_reasons_and_no_automatic_changes(self):
        m = self.manager
        m.data.update({'2026-2-4-1': [self.row], '2026-2-5-1': [self.row],
                       '2026-2-6-1': [['店', '5000', '', '', '', PENDING, 'sub:2026-02'],
                                      ['店', '5000'], ['店', '500', '', '800']]})
        found = review_entries(m, dt.date(2026, 3, 15))
        self.assertEqual(len(found), 3)
        labels = ' '.join(next(item[-1] for item in found if item[2] == 0))
        for part in ('高額', '定期支払い', '30日', '支払方法なし'):
            self.assertIn(part, labels)
        self.assertIn('ポイント', ' '.join(found[0][-1]))
        self.assertEqual(m.cell_total('2026-2-6-1'), 5000)

    def test_duplicates_identify_specific_row_and_preview_uses_net(self):
        m = self.manager
        data = {self.key: [self.row, validate(['別', '50', '', '', '', PENDING]), self.row],
                '2026-2-0-3': [validate(['収入', '3000'])]}
        self.assertEqual(list(duplicate_positions(m, data, False)), [(self.key, 2)])
        self.assertEqual(list(duplicate_positions(m, data, True)), [(self.key, 0), (self.key, 2)])
        self.assertEqual(import_totals(m, data, (2026, 2), (2026, 2), 'append'),
                         ((1, 90, 0), (5, 270, 3000)))
        self.assertEqual(import_totals(m, data, (2026, 2), (2026, 2), 'replace')[1], (4, 180, 3000))

    def test_reimported_receipt_gets_one_distinct_id(self):
        row = validate(['店', '350', '', '', '現金', '', 'receipt:abc'])
        data = {self.key: [row], '2026-2-3-4': [row[:]]}
        m = self.manager
        self.assertFalse(list(duplicate_positions(m, data, False)))
        m.apply_transaction_changes(data)
        m.apply_csv_import(data, 2, (2026, 2), (2026, 2), 'append')
        self.assertNotEqual(m.data[self.key][1][6], row[6])
        self.assertEqual(m.data[self.key][1][6], m.data['2026-2-3-4'][1][6])

    def test_one_part_cannot_change_shared_payment_method(self):
        before = validate(['店', '350', '', '', '現金', '', 'receipt:abc'])
        self.manager.data = {self.key: [before], '2026-2-3-4': [before[:]]}
        after = before[:]
        after[4] = 'カード'
        with self.assertRaisesRegex(ValueError, '一括編集'):
            check_receipt_edit(self.manager, self.key, [before], [after])
        after[4] = '現金'
        after[1] = '550'
        check_receipt_edit(self.manager, self.key, [before], [after])

    def test_malformed_or_empty_csv_cannot_replace(self):
        path = Path(self.manager.JSON_DIR, 'empty.csv')
        for line in ('', '2026,2,3,1,店,1,000,品', '2026,2,3,1,店,', '2026,2,3,1,店,,品'):
            with self.subTest(line=line):
                path.write_text('年,月,日,列番号,支払先,金額,メモ\n' + line, encoding='utf-8')
                with self.assertRaises(ValueError):
                    self.manager.import_csv(path, (2026, 2), (2026, 2), 'replace', 12)
                self.assertEqual(self.manager.data[self.key], [self.row])
