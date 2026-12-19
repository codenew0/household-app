"""レシートと家計CSVの入力支援・取込前確認を一時データだけで検証する。"""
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
from models.review import duplicate_positions, import_monthly_totals
from models.transactions import PENDING, normalize, validate
from ui.base_dialog import BaseDialog
from ui.csv_dialog import CsvDialog, ImportReviewDialog
from ui.receipt_dialog import ReceiptDialog
from utils.receipt_text import detect_date, detect_store, detect_total


class ReceiptCsvTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.manager = DataManager(json_dir=folder.name)
        self.file = os.path.join(folder.name, 'import.csv')
        self.app = Mock(data_manager=self.manager, current_year=2026, current_month=2)
        self.app.get_all_columns.return_value = DefaultColumns.ITEMS

    def dialog(self, kind=ReceiptDialog, *args, **kwargs):
        try:
            root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(str(error))
        root.withdraw()
        self.addCleanup(root.destroy)
        self.addCleanup(root.update_idletasks)
        with patch.object(BaseDialog, 'show_ready'):
            return kind(root, *(args or (self.app,)), **kwargs)

    def test_date_does_not_reject_an_old_receipt_or_confuse_expiration(self):
        lines = ['有効期限 2026/10/01', '2020年 4月24日(金) 19:10']
        self.assertEqual(detect_date(lines, datetime.date(2026, 12, 4)), datetime.date(2020, 4, 24))
        self.assertEqual(detect_store(lines[1:] + ['合計 1,187円']), '')

    def test_total_is_not_tax_deposit_or_points(self):
        self.assertEqual(detect_total(['小 計 1,100', '合 計', '￥１，１８７', 'お預り合計 2,000']), 1187)
        self.assertEqual(detect_total(['お支払い金額 1,100円', '合 計 ￥1, 187']), 1187)
        self.assertIsNone(detect_total(['小 計 1,100', '消費税合計 ¥93', 'お預り合計 2,000', 'ポイント合計 50']))

    def test_image_can_be_hidden_and_restored(self):
        dlg = self.dialog()
        panes = dlg.image_panel.master
        initial = panes.panes()
        dlg._toggle_image()
        self.assertNotEqual(initial, panes.panes())
        dlg._toggle_image()
        self.assertEqual(initial, panes.panes())

    def test_unread_date_and_incomplete_items_do_not_silently_register(self):
        dlg = self.dialog()
        dlg.apply_result({'raw': ['店舗名'], 'items': [dict(raw='パン', name='パン', amount=None)]})
        self.assertEqual(dlg.fields['date'].get(), '')
        self.assertEqual(dlg.amount_var.get(), '')
        with patch('tkinter.messagebox.showwarning') as warning:
            dlg.save()
            self.assertIn('購入日', warning.call_args.args[1])
            dlg._use_item_total()
            self.assertEqual(warning.call_count, 2)
        self.assertFalse(self.manager.data)

    def test_estimate_requires_confirmation_and_next_starts_clean(self):
        dlg = self.dialog()
        dlg.apply_result({'raw': ['店舗名', '2020/04/24'], 'items': [dict(raw='パン', name='パン', amount=200)]})
        dlg.points_var.set('50')
        with patch('tkinter.messagebox.askyesno', return_value=False) as confirm:
            dlg.save()
            self.assertIn('仮入力', confirm.call_args.args[1])
            self.assertIn('2020-04-24', confirm.call_args.args[1])
            self.assertFalse(self.manager.data)
        dlg._use_item_total()
        self.assertIsNone(dlg.estimated_amount)
        with patch('tkinter.messagebox.askyesno', return_value=True), patch.object(dlg, 'load_image') as load:
            dlg.save(next_receipt=True)
            load.assert_called_once()
        self.assertEqual(len(self.manager.data), 1)
        self.assertEqual(self.manager.cell_total(next(iter(self.manager.data))), 150)
        self.assertFalse(dlg.items)
        self.assertEqual(dlg.amount_var.get(), '')
        self.assertEqual(dlg.points_var.get(), '0')
        self.assertTrue(dlg._unchanged())

    def test_failed_ocr_keeps_unsaved_corrections(self):
        dlg = self.dialog()
        dlg._set('partner', '訂正した店名')
        with patch('ui.receipt_dialog.Image.open'), patch('ui.receipt_dialog.ImageOps.exif_transpose'), \
                patch('ui.receipt_dialog.threading.Thread'), patch('tkinter.messagebox.showerror'):
            dlg.load_image('receipt.jpg')
            self.assertTrue(dlg.next_button.instate(['disabled']))
            dlg.results.put((False, 'OCR failed'))
            dlg.poll()
        self.assertEqual(dlg.fields['partner'].get(), '訂正した店名')
        self.assertFalse(dlg.next_button.instate(['disabled']))

    def test_ambiguous_item_is_identified_and_not_used_as_estimate(self):
        dlg = self.dialog()
        dlg.apply_result({'raw': ['店舗名', '2020/04/24'],
                          'items': [dict(raw='パン', name='パン', amount=120, note='金額候補 120 / 170：要確認')]})
        self.assertEqual(dlg.amount_var.get(), '')
        self.assertIn('120 / 170', dlg.item_tree.set('0', 'raw'))
        self.assertTrue(dlg.item_tree.tag_has('check', '0'))

    def test_split_category_and_checkbox_apply_to_clicked_item(self):
        dlg = self.dialog()
        dlg.apply_result({'raw': ['店舗名', '合計 300円'],
                          'items': [dict(raw=name, name=name, amount=150) for name in ('石鹸', '牛乳')]})
        dlg.split.set(True)
        dlg._switch_mode()
        tree = dlg.item_tree
        event = SimpleNamespace(x=3, y=4)
        with patch.object(tree, 'identify_row', return_value='0'), \
                patch.object(tree, 'identify_column', return_value='#4'), \
                patch.object(tree, 'bbox', return_value=(0, 0, 80, 20)), \
                patch('tkinter.ttk.Combobox.event_generate'):
            dlg._edit_item(event)
            tree.winfo_children()[-1].current(4)
            dlg.item_editor(True)
        self.assertEqual(dlg.items[0]['category'], DefaultColumns.ITEMS[4])
        with patch.object(tree, 'identify_row', return_value='1'), patch.object(tree, 'identify_column', return_value='#1'):
            dlg._click_item(event)
        self.assertFalse(dlg.items[1]['use'])
        self.assertTrue(dlg.items[0]['use'])

    def test_csv_mode_uses_displayed_month_and_checks_category(self):
        dlg = self.dialog(CsvDialog, mode='export')
        self.assertEqual(dlg.tabs.index('current'), 1)
        self.assertEqual(dlg._period(), ((2026, 2), (2026, 2)))
        dlg.end_picker.choose(2026, 4)
        self.assertEqual(dlg._period(), ((2026, 2), (2026, 4)))
        self.manager.data = {'2026-2-4-1': [['店', '150', 'パン']]}
        self.manager.export_csv(self.file, *dlg._period(), ['日付', '古い分類'])
        with patch('tkinter.filedialog.askopenfilename', return_value=self.file), \
                patch('tkinter.messagebox.showerror') as error, patch('ui.csv_dialog.ImportReviewDialog') as preview:
            dlg._import()
        self.assertIn('一致しません', error.call_args.args[1])
        preview.assert_not_called()
        self.assertEqual(len(self.manager.data), 1)

    def test_csv_replace_marks_cleared_month_and_counts_only_confirmed_cash(self):
        self.manager.data = {'2026-2-4-1': [validate(['店', '150', 'パン', 50]),
                                            validate(['店', '900', '予約', 0, '', PENDING])]}
        incoming = {'2026-3-5-1': [['店', '500', '食品']]}
        args = (self.manager, incoming, (2026, 2), (2026, 3), 'replace')
        months = import_monthly_totals(*args)
        self.assertEqual(months[2026, 2], ((2, 100, 0), (0, 0, 0)))
        self.assertEqual(months[2026, 3], ((0, 0, 0), (1, 500, 0)))
        dlg = self.dialog(ImportReviewDialog, *args)
        self.assertIn('2026-02', dlg.clear_text)
        self.assertEqual(dlg.months.set('2026-02', 'action'), '全件削除')
        with patch('tkinter.messagebox.askyesno', return_value=False) as confirm:
            dlg.accept()
        self.assertIn('全件削除', confirm.call_args.args[1])
        self.assertIsNone(dlg.result)

    def test_csv_toggle_only_updates_changed_month_without_rereading_history(self):
        key, income = '2026-2-4-1', '2026-3-0-0'
        row = validate(['店', '1200', '', 200])
        pending = validate(['店', '1200', '', 200, '', PENDING])
        pay = validate(['会社', '3000', ''])
        self.manager.data = {key: [row], income: [pay]}
        incoming = {key: [row, pending], income: [pay]}
        dlg = self.dialog(ImportReviewDialog, self.manager, incoming, (2026, 2), (2026, 3), 'append')
        dlg.months.selection_set('2026-03')
        with patch('ui.csv_dialog.import_monthly_totals', side_effect=AssertionError('再集計')), \
                patch.object(dlg.months, 'item', wraps=dlg.months.item) as update:
            dlg.tree.selection_set('0')
            dlg.toggle()
            self.assertEqual(update.call_count, 1)
            self.assertEqual(dlg.months.selection(), ('2026-03',))
            self.assertEqual(dlg.monthly[2026, 2][1], (2, 1000, 0))
            dlg.exclude_all()
            self.assertEqual(dlg.monthly[2026, 3][1], (1, 0, 3000))
            self.assertTrue(dlg.accept_button.instate(['disabled']))
            dlg.tree.selection_set('2')
            dlg.toggle()
            self.assertEqual(dlg.monthly[2026, 3][1], (2, 0, 6000))
            self.assertEqual(dlg.filtered, {income: [pay]})

    def test_duplicate_check_skips_nonmatching_days_only(self):
        key, row = '2026-2-4-1', validate(['店', '1200', '', 200])
        self.manager.data = {'2026-2-1-1': [row] * 100, '2026-2-4-5': [row]}
        with patch('models.review.normalize', wraps=normalize) as normalize_row:
            self.assertEqual(list(duplicate_positions(self.manager, {key: [row]}, True)), [(key, 0)])
            self.assertEqual(normalize_row.call_count, 2)

    def test_receipt_reuses_candidates_and_row_widgets(self):
        dlg = self.dialog()
        with patch.object(self.manager, 'get_transaction_partners_list', return_value=['商店']) as history:
            self.assertIn('商店', list(dlg._partner_candidates()))
            self.assertIn('商店', list(dlg._partner_candidates()))
            history.assert_called_once()
        with patch.object(dlg, '_check_total', wraps=dlg._check_total) as check:
            dlg.apply_result({'raw': ['店舗名', '合計 300円'],
                              'items': [dict(raw=name, name=name, amount=150) for name in ('石鹸', '牛乳')]})
            check.assert_called_once()
        dlg.item_tree.selection_set('0')
        dlg.item_tree.focus('0')
        with patch.object(dlg.item_tree, 'delete', side_effect=AssertionError('全行再作成')), \
                patch.object(dlg.item_tree, 'item', wraps=dlg.item_tree.item) as update:
            dlg._toggle_items()
            self.assertEqual(update.call_count, 1)
        self.assertEqual(dlg.item_tree.focus(), '0')
        self.assertEqual(dlg.item_tree.selection(), ('0',))
        self.assertEqual(dlg.memo.get(), '牛乳')


if __name__ == '__main__':
    unittest.main()
