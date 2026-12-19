"""詳細のOKによる定期支払いの確定を、月ファイルの再読み込みまで確認する。"""
import datetime
import os
import sys
import tempfile
import tkinter as tk
import unittest
from unittest.mock import Mock, patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from models.data_manager import DataManager
from models.transactions import PENDING, is_pending, validate
from ui.transaction_dialog import AMOUNT, METHOD, PARTNER, POINTS, STATUS_LABEL, TransactionDialog


class TransactionConfirmationTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.manager = DataManager(json_dir=directory.name)
        self.manager.save_subscription('動画', '配信会社', '1000', 10, 'カード', '2026-01-01')
        self.manager.generate_due_subscriptions(datetime.date(2026, 1, 10))
        self.key, = self.manager.data
        automatic, = self.manager.data[self.key]
        manual = validate(['別店舗', '300', '', '0', 'カード', PENDING])
        self.before = [automatic, manual]
        self.manager.apply_transaction_changes({self.key: self.before})
        self.app = Mock(data_manager=self.manager, current_month=1)
        root = tk.Tk()
        root.withdraw()
        self.addCleanup(root.destroy)
        self.addCleanup(root.update_idletasks)
        with patch.object(TransactionDialog, 'show_ready'):
            self.dialog = TransactionDialog(root, self.app, self.key, 'サブスク')

    def reload(self):
        self.manager.load_data()
        return self.manager.get_transaction_data(self.key)

    def test_ok_confirms_recurring_only_and_preserves_undo(self):
        self.assertEqual(self.manager.cell_total(self.key), 0)
        self.dialog._on_ok()
        automatic, manual = self.reload()
        self.assertFalse(is_pending(automatic))
        self.assertTrue(is_pending(manual))
        self.assertEqual(self.manager.cell_total(self.key), 1000)
        self.app._save_undo_state.assert_called_once_with('edit_detail', [(self.key, self.before)])

    def test_ledger_focused_row_does_not_confirm_other_recurring_charges(self):
        other = validate(['他社', '550', '', '50', 'カード', PENDING, 'second:2026-01'])
        self.manager.apply_transaction_changes({self.key: [*self.before, other]})
        with patch.object(TransactionDialog, 'show_ready'):
            dialog = TransactionDialog(self.dialog.master, self.app, self.key, '定期支払い', focus_index=2)
        first, manual, selected, blank = dialog.tree.get_children()
        self.assertEqual(dialog.tree.focus(), selected)
        self.assertEqual(dialog.tree.set(first, f'f{STATUS_LABEL}'), PENDING)
        self.assertEqual(dialog.tree.set(manual, f'f{STATUS_LABEL}'), PENDING)
        self.assertEqual(dialog.tree.set(selected, f'f{STATUS_LABEL}'), 'OKで確定')
        self.assertEqual(dialog.tree.set(blank, f'f{STATUS_LABEL}'), '')
        self.assertIn('2026年1月10日（土）', dialog.title())
        self.assertIn('実支払額 500円', dialog.totals.cget('text'))
        self.assertIn('未確定 1,300円', dialog.totals.cget('text'))
        dialog._on_ok()
        self.assertEqual([is_pending(row) for row in self.reload()], [True, True, False])

    def test_tab_keeps_typed_partner_and_total_tracks_editor(self):
        dialog = self.dialog
        item = dialog.tree.get_children()[-1]
        with patch.object(dialog.tree, 'bbox', return_value=(1, 1, 70, 28)), \
                patch.object(dialog, '_candidate_source', return_value=['スーパーA']):
            dialog._start_edit(item, PARTNER, initial='スー')
            self.assertTrue(dialog.autocomplete.visible)
            dialog._finish_edit(move=1)
            self.assertEqual(dialog._row_values(item)[PARTNER], 'スー')
            self.assertEqual(dialog._editing_cell, (item, AMOUNT))
            dialog.entry_editor.insert(0, '800')
            self.assertIn('実支払額 1,800円', dialog.totals.cget('text'))
            dialog._finish_edit(move=1)
            self.assertEqual(dialog._editing_cell, (item, POINTS))
            dialog.entry_editor.insert(0, '900')
            dialog._finish_edit()
            with self.assertRaisesRegex(ValueError, '3行目'):
                dialog._collect_rows(for_save=True)
            self.assertEqual(dialog.tree.focus(), item)
            self.assertEqual(dialog.current_field, POINTS)

    def test_preview_only_reads_the_edited_row_and_cancel_restores_totals(self):
        dialog = self.dialog
        automatic, manual, _ = dialog.tree.get_children()
        original = dialog.totals.cget('text')
        with patch.object(dialog.tree, 'bbox', return_value=(1, 1, 70, 28)):
            dialog._start_edit(automatic, AMOUNT)
            with patch.object(dialog, '_row_values', wraps=dialog._row_values) as read:
                dialog.entry_editor.delete(0, 'end')
                dialog.entry_editor.insert(0, 'abc')
                self.assertIn('要確認 1件', dialog.totals.cget('text'))
                dialog.entry_editor.delete(0, 'end')
                dialog.entry_editor.insert(0, '22')
                self.assertIn('実支払額 22円', dialog.totals.cget('text'))
                self.assertTrue(all(c.args[0] == automatic for c in read.call_args_list))
            dialog._cancel_edit()
            self.assertEqual(dialog.tree.set(automatic, f'f{STATUS_LABEL}'), 'OKで確定')
            self.assertEqual(dialog.totals.cget('text'), original)
            dialog._start_edit(manual, POINTS, initial='200')
            self.assertIn('未確定 100円', dialog.totals.cget('text'))
            dialog._finish_edit()
            dialog._undo()
            self.assertEqual(dialog.totals.cget('text'), original)

    def test_partner_history_reused_until_management_dialog_closes(self):
        dialog = self.dialog
        with patch.object(self.manager, 'partner_history', return_value=[('旧候補', 2)]) as history, \
                patch.object(self.manager, 'get_transaction_partners_list', return_value=['追加候補']) as names:
            self.assertEqual(dialog._partner_choices(), ['旧候補'])
            for _ in range(3):
                self.assertEqual(dialog._candidate_source(PARTNER), ['旧候補', '追加候補'])
            history.assert_called_once()
            names.assert_called_once()
            history.return_value = [('新候補', 1)]
            with patch('ui.partner_dialog.PartnerListDialog'), patch.object(dialog, 'wait_window'), \
                    patch.object(dialog, 'grab_set'):
                dialog._manage_partners()
            self.assertEqual(dialog._candidate_source(PARTNER), ['新候補', '追加候補'])

    def test_unchanged_ok_does_not_redraw_month(self):
        self.dialog._set_status(PENDING)
        self.dialog._on_ok()
        self.assertFalse(self.dialog.saved)
        self.app._show_month.assert_not_called()
        self.app._save_undo_state.assert_not_called()

    def test_manage_dropdown_never_persists_command(self):
        dialog = self.dialog
        item = dialog.tree.get_children()[0]
        with patch.object(dialog.tree, 'bbox', return_value=(1, 1, 70, 28)), \
                patch.object(dialog, '_manage_choices') as manage:
            dialog._start_edit(item, METHOD)
            editor = dialog.entry_editor
            editor.current(len(editor.cget('values')) - 1)
            editor.event_generate('<<ComboboxSelected>>')
            dialog.update_idletasks()
            manage.assert_called_once_with(item, METHOD)
        self.assertEqual(dialog._collect_rows(for_save=False), self.before)

    def test_delete_never_removes_last_input_row(self):
        dialog = self.dialog
        blank = dialog.tree.get_children()[-1]
        dialog.tree.selection_set(blank)
        dialog._delete_row()
        self.assertTrue(dialog.tree.exists(blank))
        dialog.tree.selection_set(dialog.tree.get_children())
        dialog._delete_row()
        self.assertEqual(dialog.tree.get_children(), (blank,))
        dialog._undo()
        self.assertEqual(dialog._collect_rows(for_save=False), self.before)

    def test_explicit_pending_overrides_automatic_confirmation(self):
        self.dialog._set_status(PENDING)
        self.dialog._on_ok()
        self.assertEqual(self.reload(), self.before)
        self.app._save_undo_state.assert_not_called()

    def test_undo_restores_automatic_confirmation(self):
        self.dialog._set_status(PENDING)
        self.dialog._undo()
        self.dialog._on_ok()
        self.assertFalse(is_pending(self.reload()[0]))

    def test_cancel_leaves_automatic_rows_untouched(self):
        with patch('ui.transaction_dialog.messagebox.askyesno') as confirm:
            self.dialog._on_cancel()
            confirm.assert_not_called()
        self.assertEqual(self.reload(), self.before)
        self.app._save_undo_state.assert_not_called()

    def test_failed_save_keeps_pending_rows_and_allows_retry(self):
        with patch.object(self.manager, 'apply_transaction_changes', side_effect=OSError('disk')), \
                patch('ui.transaction_dialog.messagebox.showerror') as error:
            self.dialog._on_ok()
            error.assert_called_once()
        self.assertTrue(is_pending(self.dialog._row_values(self.dialog.tree.get_children()[0])))
        self.app._save_undo_state.assert_not_called()
        self.assertEqual(self.reload(), self.before)
        self.dialog._on_ok()
        self.assertEqual(self.reload()[0][5], '')
