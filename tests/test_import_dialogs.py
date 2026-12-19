"""レシート・利用明細の登録と再読み込みの回帰テスト。"""
import datetime
import os
import queue
import sys
import tempfile
import unittest
from types import SimpleNamespace
from unittest.mock import Mock, patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from config import DefaultColumns
from models.data_manager import DataManager
from ui.receipt_dialog import DEFAULT_CATEGORY, ReceiptDialog
from ui.reconcile_dialog import AddFromStatementDialog, CsvMappingDialog, ReconcileDialog


def field(value):
    return SimpleNamespace(get=lambda: value)


class ImportDialogTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.manager = DataManager(json_dir=self.directory.name)
        self.dialog = SimpleNamespace(
            manager=self.manager, app=Mock(), destroy=Mock(),
            fields={'date': field('2026-12-01'), 'category': field(DefaultColumns.ITEMS[1]),
                    'partner': field('店舗'), 'memo': field(''), 'amount': field('700'),
                    'points': field('0'), 'method': field('カード')},
            columns=DefaultColumns.ITEMS, memo=field('パン'), learned=True,
            position=0, rows=[{'description': 'お店', 'amount': 700}], method='カード',
            remember=field(True), added=0, next=Mock())
        messages = patch('tkinter.messagebox.showwarning')
        errors = patch('tkinter.messagebox.showerror')
        self.box = messages.start()
        self.error = errors.start()
        self.addCleanup(messages.stop)
        self.addCleanup(errors.stop)

    def assert_registered_once(self):
        manager = DataManager(json_dir=self.directory.name)
        manager.load_data()
        self.assertEqual(len(manager.data['2026-12-1-1']), 1)
        self.assertEqual(manager.cell_total('2026-12-1-1'), 700)
        self.dialog.app._save_undo_state.assert_called_once()
        self.dialog.app._show_month.assert_called_once()
        self.error.assert_not_called()
        self.box.assert_called_once()
        self.assertIn('登録済み', self.box.call_args.args[1])

    def test_receipt_closes_after_settings_only_failure(self):
        with patch.object(self.manager, 'save_settings', side_effect=OSError('disk')):
            ReceiptDialog.save(self.dialog)
        self.assert_registered_once()
        self.dialog.destroy.assert_called_once()

    def test_statement_advances_after_settings_only_failure(self):
        with patch.object(self.manager, 'save_settings', side_effect=OSError('disk')):
            AddFromStatementDialog.add(self.dialog)
        self.assert_registered_once()
        self.assertEqual(self.dialog.added, 1)
        self.dialog.next.assert_called_once()

    def test_failed_transaction_save_keeps_input_open(self):
        with patch.object(self.manager, 'apply_transaction_changes', side_effect=OSError('disk')):
            ReceiptDialog.save(self.dialog)
            AddFromStatementDialog.add(self.dialog)
        self.assertEqual(self.error.call_count, 2)
        self.dialog.app._save_undo_state.assert_not_called()
        self.dialog.destroy.assert_not_called()
        self.dialog.next.assert_not_called()
        self.assertEqual(self.dialog.added, 0)

    def test_empty_statement_clears_previous_candidates(self):
        tree = Mock()
        tree.get_children.return_value = ('0',)
        pending = queue.Queue()
        pending.put(('done', (self.dialog.rows, 1, [])))
        dialog = SimpleNamespace(trees={'missing': tree}, pages={'missing': ('page', '入力漏れの候補')},
                                 status=Mock(), tabs=Mock(), results={'missing': self.dialog.rows},
                                 mail_queue=pending)
        dialog.run = lambda: ReconcileDialog.run(dialog)
        ReconcileDialog._set_statement(dialog, [], 'CSV')
        ReconcileDialog._poll_mail(dialog, pending)
        self.assertEqual(dialog.statement, [])
        self.assertIsNone(dialog.results)
        dialog.tabs.tab.assert_called_once_with('page', text='入力漏れの候補（0）')
        self.assertIn('見つかりません', dialog.status.configure.call_args.kwargs['text'])
        with patch('ui.reconcile_dialog.AddFromStatementDialog') as add:
            ReconcileDialog.add_missing(dialog)
            add.assert_not_called()

    def test_empty_mapped_csv_clears_candidates_when_dialog_closes(self):
        mapping = SimpleNamespace(manager=self.manager, profile=field('（列を指定）'),
                                  name=field('カード'), table=[['日付', '店', '金額']],
                                  columns={'date': field('1'), 'description': field('2'), 'amount': field('3')},
                                  result=None)
        parent = Mock(manager=self.manager)
        parent.wait_window.side_effect = CsvMappingDialog.load
        with patch('ui.reconcile_dialog.filedialog.askopenfilename', return_value='empty.csv'), \
             patch('ui.reconcile_dialog.read_text', return_value='日付,店,金額\n'), \
                patch('ui.reconcile_dialog.CsvMappingDialog', return_value=mapping):
            ReconcileDialog.load_other_csv(parent)
        parent._set_statement.assert_called_once_with([], 'カード')

    def test_replacing_receipt_clears_old_fields_before_processing(self):
        dialog = Mock(source_image=object(), columns=DefaultColumns.ITEMS)
        dialog.item_tree.get_children.return_value = ('0',)
        dialog._reset_fields.side_effect = lambda: ReceiptDialog._reset_fields(dialog)
        with patch('ui.receipt_dialog.filedialog.askopenfilename', return_value='two.jpg'), \
             patch('ui.receipt_dialog.Image.open'), patch('ui.receipt_dialog.ImageOps.exif_transpose'), \
             patch('ui.receipt_dialog.threading.Thread'):
            ReceiptDialog.load_image(dialog)
        for key, value in [('date', datetime.date.today().isoformat()), ('partner', ''), ('method', ''),
                           ('points', '0'), ('amount', ''), ('category', DEFAULT_CATEGORY)]:
            dialog._set.assert_any_call(key, value)
        dialog.memo.delete.assert_called_once_with(0, 'end')
        dialog.save_button.configure.assert_called_once_with(state='disabled')


if __name__ == '__main__':
    unittest.main()
