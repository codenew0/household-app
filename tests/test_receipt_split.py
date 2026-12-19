"""レシート分割の按分、保存、照合、画面での訂正。"""
import datetime
import os
import sys
import tempfile
import tkinter as tk
import unittest
from types import SimpleNamespace
from unittest.mock import Mock, patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from config import DefaultColumns
from models.data_manager import DataManager
from models.master_data import name_key
from models.receipts import item_categories, receipt_rows, split_receipt
from models.statements import reconcile
from models.transactions import PENDING, cash_amount
from ui.receipt_dialog import ReceiptDialog
from ui.reconcile_dialog import ReconcileDialog


FOOD, GOODS = DefaultColumns.ITEMS[3:5]


def item(name, amount, category='', use=True):
    return dict(name=name, raw=name, amount=amount, category=category, use=use)


def field(value):
    return SimpleNamespace(get=lambda: value)


class ReceiptSplitTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.manager = DataManager(json_dir=directory.name)
        self.items = [item('パン', 200), item('牛乳', 150), item('石鹸', 500, GOODS),
                      item('ティッシュ', 300, GOODS), item('小計', 1150, use=False)]
        self.day = datetime.date(2026, 6, 3)

    def test_preserves_gross_points_and_net(self):
        groups = receipt_rows(['お店', '1150', '特売', '200', 'カード'], FOOD, items=self.items)
        self.assertEqual(list(groups), [FOOD, GOODS])
        self.assertEqual(groups[FOOD][1:4], ['350', 'パン、牛乳 / 特売', '61'])
        self.assertEqual(groups[GOODS][1:4], ['800', '石鹸、ティッシュ / 特売', '139'])
        self.assertEqual(sum(map(cash_amount, groups.values())), 950)
        self.assertEqual(groups[FOOD][6], groups[GOODS][6])
        self.assertTrue(groups[FOOD][6].startswith('receipt:'))
        self.assertEqual(receipt_rows(['お店', '1150', '普通'], FOOD)[FOOD][6], '')

    def test_differences_require_explicit_approval(self):
        with self.assertRaisesRegex(ValueError, '按分'):
            split_receipt(self.items, FOOD, 1201, 0)
        for amount in [0, 1, 1102, 1201]:
            parts = split_receipt(self.items, FOOD, amount, amount, adjust=True)
            self.assertEqual(sum(part.amount for part in parts), amount)
            self.assertTrue(all(part.points == part.amount for part in parts))
        self.items[0]['amount'] = None
        with self.assertRaisesRegex(ValueError, 'パン'):
            split_receipt(self.items, FOOD, 1150, 200, adjust=True)

    def test_discount_line_applies_to_selected_category(self):
        self.items.append(item('値引', -100, GOODS))
        parts = split_receipt(self.items, FOOD, 1050, 0)
        self.assertEqual([part.amount for part in parts], [350, 700])
        self.items[-1]['amount'] = -850
        with self.assertRaisesRegex(ValueError, '値引き'):
            split_receipt(self.items, FOOD, 300, 0)

    def test_history_does_not_learn_pending_income_or_ambiguous_items(self):
        self.manager.data = {
            '2026-6-2-3': [['店', '100', 'パン、牛乳 / 特売'], ['店', '100', '石鹸', '0', '', PENDING]],
            '2026-6-2-4': [['店', '100', '石鹸、パン ほか5点']],
            '2026-6-0-3': [['店', '100', '牛乳、入金']]}
        self.assertEqual(item_categories(self.manager), {name_key('牛乳'): FOOD, name_key('石鹸'): GOODS})

    def test_split_save_reload_reconcile_and_set_method(self):
        values = dict(date=self.day.isoformat(), partner='店', amount='1,150', points='200',
                      method='', category=FOOD)
        dialog = SimpleNamespace(fields={key: field(value) for key, value in values.items()},
                                 memo=field(''), split=field(True), adjust=field(False), items=self.items,
                                 columns=DefaultColumns.ITEMS, manager=self.manager, app=Mock(),
                                 destroy=Mock(), learned=False)
        ReceiptDialog.save(dialog)
        dialog.app._save_undo_state.assert_called_once()
        self.assertEqual(len(dialog.app._save_undo_state.call_args.args[1]), 2)
        self.manager.load_data()
        entries = self.manager.reconcile_entries('カード', self.day, self.day)
        result, missing, extra = reconcile([dict(date=self.day, amount=950)], entries)
        self.assertFalse(missing or extra)
        self.assertEqual(len(result), 1)
        self.assertEqual(len(result[0][1]['members']), 2)
        dialog.results = {'blank': result}
        dialog.tabs = Mock()
        dialog.tabs.index.return_value = 0
        dialog.pages = {'blank': None}
        dialog.trees = {'blank': SimpleNamespace(selection=lambda: ('0',))}
        dialog.method = field('カード')
        dialog.run = Mock()
        with patch('tkinter.messagebox.askyesno', return_value=True):
            ReconcileDialog.set_method(dialog)
        self.manager.load_data()
        self.assertEqual(len(list(self.manager.iter_method_entries('カード'))), 2)

    def test_different_receipts_are_not_combined(self):
        entries = []
        for _ in range(2):
            groups = receipt_rows(['お店', '1150', '', 0, 'カード'], FOOD, items=self.items)
            entries.extend(dict(date=self.day, method='カード', amount=cash_amount(row), row=row)
                           for row in groups.values())
        matches, _, extra = reconcile([dict(date=self.day, amount=1150)], entries)
        self.assertEqual(len(matches), 1)
        self.assertEqual(len(extra), 1)
        self.assertEqual(extra[0]['amount'], 1150)
        self.assertTrue(all('members' not in entry for entry in entries))

    def test_dialog_updates_preview_and_switches_modes(self):
        try:
            root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(str(error))
        self.addCleanup(root.destroy)
        self.addCleanup(root.update_idletasks)
        root.withdraw()
        with patch.object(ReceiptDialog, 'show_ready'):
            dialog = ReceiptDialog(root, SimpleNamespace(data_manager=self.manager))
        dialog.apply_result(dict(raw=['店舗名', '合計 1150円'], items=self.items[:4]))
        self.assertIn('牛乳', dialog.memo.get())
        dialog.split.set(True)
        dialog._switch_mode()
        dialog.item_tree.selection_set(('2', '3'))
        dialog.item_category.set(GOODS)
        dialog._assign_category(None)
        dialog.points_var.set('100')
        self.assertIn('1,050円', dialog.total_note.cget('text'))
        self.assertIn('800円', dialog.preview.cget('text'))
        tree = dialog.item_tree
        with patch.object(tree, 'identify_row', return_value='0'), \
                patch.object(tree, 'identify_column', return_value='#3'), \
                patch.object(tree, 'bbox', return_value=(0, 0, 80, 20)):
            dialog._edit_item(SimpleNamespace(x=4, y=4))
        editor = tree.winfo_children()[-1]
        editor.delete(0, 'end')
        editor.insert(0, '２５０')
        dialog.item_editor(True)
        self.assertEqual(dialog.items[0]['amount'], 250)
        self.assertIn('差額 -50円', dialog.total_note.cget('text'))
        dialog.split.set(False)
        dialog._switch_mode()
        self.assertIn('牛乳', dialog.memo.get())
        self.assertEqual(dialog.preview.cget('text'), '')


if __name__ == '__main__':
    unittest.main()
