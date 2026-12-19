"""メイン画面とダイアログを一時データだけで組み合わせて検証する。"""
import importlib.util
import tempfile
import tkinter as tk
from tkinter import ttk
import unittest
from types import SimpleNamespace
from unittest.mock import patch

from models.data_manager import DataManager
from models.transactions import PENDING, validate
from ui.base_dialog import BaseDialog
from ui.csv_dialog import CsvDialog, ImportReviewDialog
from ui.main_window import MainWindow, open_chart
from ui.review_dialogs import ClosingDialog, ReviewDialog
from ui.productivity_dialogs import BudgetDialog, RecoveryDialog
from ui.insights_dialogs import SpendingAnalysisDialog
from ui.subscription_dialog import SubscriptionDialog
from ui.transaction_dialog import TransactionDialog, POINTS, NET


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.manager = manager = DataManager(json_dir=folder.name)
        self.root = tk.Tk()
        self.root.withdraw()
        self.addCleanup(self.close)
        self.errors = []
        self.root.report_callback_exception = lambda typ, value, tb: self.errors.append(value)
        self.key = '2026-2-3-1'
        self.rows = [validate(['店', '1200', '', '200', 'カード']),
                     validate(['別', '500', '', '100', 'カード', PENDING])]
        manager.apply_transaction_changes({self.key: self.rows})
        with patch('ui.main_window.DataManager', return_value=manager):
            self.app = MainWindow(self.root)
        self.app.current_year = 2026
        self.app.select_month(2)
        self.root.update_idletasks()

    def close(self):
        # 本番の _on_closing を経由せず破棄するため、遅延処理を次のテストに残さない。
        self.root.after_cancel(self.app._tracking_job)
        self.root.update_idletasks()
        self.root.destroy()
        self.assertFalse(self.errors, self.errors)

    def test_summary_mixed_pending_and_history(self):
        app = self.app
        self.assertEqual(app.summary_values['expense'].cget('text'), '¥1,000')
        self.assertIn('400', app.pending_total.cget('text'))
        self.assertIn('1,400', app.projection.cget('text'))
        self.assertEqual(app.tree.set(app._day_rows()[2], '#2').strip(), '1,000 ●')
        app._apply_cell_changes({self.key: []}, 'delete', '削除')
        app._undo()
        self.assertEqual(self.manager.get_transaction_data(self.key), self.rows)
        app._redo()
        self.assertEqual(self.manager.get_transaction_data(self.key), [])
        app._undo()
        app._apply_cell_changes({self.key: self.rows[:1]}, 'delete', '削除')
        self.assertFalse(app.redo_stack)
        app._set_single_cell(app._day_rows()[2], '#2')
        app._move_cursor(1, 0, extend=True)
        self.root.update_idletasks()
        self.assertIn('1,000', app.selection_stats.cget('text'))

    def test_month_refresh_keeps_selection_and_updates_only_changed_rows(self):
        app, manager = self.app, self.manager
        row = app._day_rows()[2]
        app._set_single_cell(row, '#2')
        manager.apply_transaction_changes({self.key: [validate(['店', '2300', '', '300'])]})
        with patch.object(manager, 'iter_cells', wraps=manager.iter_cells) as scan, \
                patch.object(app.tree, 'insert', wraps=app.tree.insert) as insert, \
                patch.object(app.tree, 'item', wraps=app.tree.item) as update, \
                patch.object(app.tooltip, '_show_tooltip'):
            app._show_month(2)
            app.tooltip._show_expense_tooltip(None)
            app.tooltip._show_total_tooltip(None, 1)
            scan.assert_called_once_with(2026, 2)
            insert.assert_not_called()
            self.assertEqual([c.args[0] for c in update.call_args_list if 'values' in c.kwargs], [row, 'total'])
        self.assertEqual(app.tree.selection(), (row,))
        self.assertEqual(app.tree.set(row, '#2').strip(), '2,000')
        app.select_month(3)
        self.assertEqual(len(app._day_rows()), 31)
        self.assertFalse(app.tree.selection())
        self.assertFalse(app.tree.set(row, '#2').strip())

    def test_subscription_timer_skips_today_until_month_reopens(self):
        manager = self.manager
        with patch.object(manager, 'generate_due_subscriptions', wraps=manager.generate_due_subscriptions) as run, \
                patch.object(self.root, 'after'):
            self.app._check_subscriptions()
            run.assert_not_called()
            manager.set_month_closed(2026, 2, True)
            manager.set_month_closed(2026, 2, False)
            self.app._check_subscriptions()
            self.app._check_subscriptions()
            run.assert_called_once()

    def test_ctrl_toggle_never_extends_one_cell_to_a_range(self):
        app = self.app
        row = app._day_rows()[2]
        app._set_single_cell(row, '#2')
        with patch.object(app.tree, 'identify_region', return_value='cell'), \
                patch.object(app.tree, 'identify_column', return_value='#4'), \
                patch.object(app.tree, 'identify_row', return_value=row):
            event = SimpleNamespace(x=0, y=0, state=4)
            app._on_single_click(event)
            self.assertEqual([c[1] for c in app._get_selected_cells()], ['#2', '#4'])
            app._on_single_click(event)
            self.assertEqual([c[1] for c in app._get_selected_cells()], ['#2'])
            self.assertEqual(app.selected_column_id, '#2')

    @patch.object(BaseDialog, 'deiconify')
    def test_budget_defaults_copy_and_selection(self, _):
        self.manager.budgets = {'2026-01': {'1': 3000, '0': 9999}, '2026-02': {'0': 9200}}
        dialog = BudgetDialog(self.root, self.app)
        self.assertTrue(dialog.submit.instate(['disabled']))
        dialog.tree.selection_set('1')
        dialog.scope.current(1)
        dialog.select()
        dialog.amount.insert(0, '２，５００')
        with patch.object(self.manager, 'monthly_spending', wraps=self.manager.monthly_spending) as aggregate, \
                patch.object(self.manager, 'save_settings', wraps=self.manager.save_settings) as save:
            dialog.save()
            dialog.save()
            aggregate.assert_not_called()
            save.assert_called_once()
        self.assertEqual(dialog.tree.set('1', 'remaining'), '1,500')
        with patch('tkinter.messagebox.askyesno', return_value=True):
            dialog.copy_previous()
        self.assertEqual(self.manager.budgets['2026-02'], {'0': 9200, '1': 3000})
        self.assertEqual(dialog.tree.selection(), ('1',))
        dialog.scope.current(0)
        dialog.pick_month(2026, 3)
        self.assertEqual(dialog.amount.get(), '')
        self.assertEqual(dialog.tree.set('1', 'budget'), '2,500')
        dialog.destroy()

    @patch.object(BaseDialog, 'deiconify')
    def test_subscription_backfill_cancel_then_register(self, _):
        dialog = SubscriptionDialog(self.root, self.app)
        for key, value in dict(name='家賃', partner='管理会社', amount='60,000', day=31, kind='分割払い').items():
            dialog._set(dialog.fields[key], value)
        dialog._kind_changed()
        self.assertTrue(dialog.finite.get())
        dialog.count.set(2)
        dialog.start.set(2024, 1)
        dialog.start_day.set(1)
        with patch('tkinter.messagebox.askyesno', return_value=False) as ask:
            dialog.save()
        self.assertIn('120,000円', ask.call_args.args[1])
        self.assertFalse(self.manager.subscriptions)
        with patch('tkinter.messagebox.askyesno', return_value=True):
            dialog.save()
        self.assertEqual(len(self.manager.subscription_runs), 2)
        self.assertEqual(dialog.tree.set(dialog.selected_id, 'status'), '確認待ち')
        self.assertEqual(self.manager.subscription_forecast(), [])
        dialog.destroy()

    @patch.object(BaseDialog, 'deiconify')
    def test_review_acknowledgement_and_recheck(self, _):
        self.manager.apply_transaction_changes({self.key: [validate(['店', '900', ''])]})
        dialog = ReviewDialog(self.root, self.app)
        dialog.tree.selection_set(dialog.tree.get_children()[0])
        with patch('ui.review_dialogs.review_entries') as check:
            dialog.toggle()
            dialog.render()
            check.assert_not_called()
        self.assertFalse(dialog.tree.get_children())
        dialog.done.set(True)
        dialog.refresh()
        self.assertEqual(len(dialog.tree.get_children()), 1)
        dialog.tree.selection_set(dialog.tree.get_children()[0])
        dialog.toggle()
        self.assertFalse(self.manager.reviewed_entries)
        dialog.done.set(False)
        dialog.refresh()
        dialog.tree.selection_set(dialog.tree.get_children()[0])
        dialog.toggle()
        self.manager.apply_transaction_changes({self.key: [validate(['店', '901', ''])]})
        dialog.refresh()
        self.assertEqual(len(dialog.tree.get_children()), 1)
        dialog.destroy()

    @patch.object(BaseDialog, 'deiconify')
    def test_cost_override_only_changes_reporting(self, _):
        dialog = SpendingAnalysisDialog(self.root, self.app)
        dialog.dimension.set('固定費・変動費')
        dialog.render()
        self.assertEqual(dialog.current.costs['変動費'], 1000)
        dialog.cost.set('固定費')
        dialog.save_cost()
        self.assertEqual(dialog.current.costs['固定費'], 1000)
        self.assertEqual(self.manager.data[self.key], self.rows)
        dialog.destroy()

    @patch.object(BaseDialog, 'deiconify')
    def test_locked_restore_requires_separate_consent(self, _):
        manager = self.manager
        path = manager.snapshot('復元対象')
        manager.apply_transaction_changes({self.key: []})
        manager.set_month_closed(2026, 2, True)
        dialog = RecoveryDialog(self.root, self.app)
        position = next(i for i, p in enumerate(dialog.points) if p[0] == path)
        dialog.tree.selection_set(str(position))
        with patch('tkinter.messagebox.askyesno', side_effect=[True, False, True, True]):
            dialog.restore()
            self.assertTrue(manager.is_closed(2026, 2))
            self.assertNotIn(self.key, manager.data)
            dialog.restore()
        self.assertFalse(manager.is_closed(2026, 2))
        self.assertEqual(manager.data[self.key], self.rows)

    @patch.object(BaseDialog, 'deiconify')
    def test_month_close_links_are_scoped_to_displayed_period(self, _):
        import datetime
        due = datetime.date(2026, 2, 15)
        self.manager.billing_actuals[self.manager.billing_key('カード', due)] = 1100
        dialog = ClosingDialog(self.root, self.app)
        with patch.object(dialog, '_open'), patch('ui.review_dialogs.LedgerListDialog') as ledger, \
                patch('ui.review_dialogs.BillingDialog') as billing:
            dialog.open_pending()
            ledger.assert_called_once_with(dialog, self.app, pending=True, year=2026, month=2)
            dialog.open_bill()
            billing.assert_called_once_with(dialog, self.app, method='カード', due=due)
        self.manager.apply_transaction_changes({self.key: self.rows[:1]})
        dialog.refresh()
        self.assertTrue(dialog.pending_link.instate(['disabled']))
        dialog.destroy()

    def test_details_net_preview_undo_redo_cancel(self):
        with patch.object(BaseDialog, 'deiconify'):
            dialog = TransactionDialog(self.root, self.app, self.key, '交通')
        tree = dialog.tree
        iid = tree.get_children()[0]
        self.assertEqual(tree.set(iid, f'f{NET}'), '1,000')
        with patch.object(tree, 'bbox', return_value=(1, 1, 70, 28)):
            dialog._start_edit(iid, POINTS, initial='300')
            self.assertEqual(tree.set(iid, f'f{NET}'), '900')
            dialog._save_edit(iid, POINTS)
            dialog._undo()
            self.assertEqual(tree.set(iid, f'f{NET}'), '1,000')
            dialog._redo()
            dialog._start_edit(iid, POINTS, initial='2000')
            self.assertEqual(tree.set(iid, f'f{NET}'), '要確認')
            dialog._cancel_edit()
            self.assertEqual(tree.set(iid, f'f{NET}'), '900')
        dialog._on_ok()
        self.assertEqual(self.manager.cell_total(self.key), 900)
        self.assertEqual(len(self.manager.data[self.key][0]), 8)

    def test_csv_buttons_keep_their_own_month_and_route_the_selected_action(self):
        dialog = CsvDialog(self.root, self.app)
        self.root.update()
        dialog.start_picker.choose(2025, 11)
        self.assertEqual(dialog._period(), ((2025, 11), (2026, 2)))
        dialog.end_picker.choose(2025, 10)
        with self.assertRaisesRegex(ValueError, '開始年月'):
            dialog._period()
        dialog.end_picker.choose(2026, 1)
        self.assertEqual(dialog.import_mode.get(), 'append')
        page = dialog.nametowidget(dialog.tabs.select())
        replace = next(child for child in page.winfo_children()
                       if isinstance(child, ttk.Radiobutton) and child['value'] == 'replace')
        replace.invoke()
        self.assertIn('消えます', dialog.hint.cget('text'))
        self.assertEqual(dialog.import_mode.get(), 'replace')
        with patch.object(dialog, '_import') as load, patch.object(dialog, '_export') as save:
            dialog.action.invoke()
            dialog.tabs.select(1)
            self.root.update()
            self.assertIn('保存', dialog.action.cget('text'))
            dialog.action.invoke()
            load.assert_called_once()
            save.assert_called_once()
        self.assertEqual(dialog._period(), ((2025, 11), (2026, 1)))

    def test_csv_toggle_targets_only_selected_position(self):
        incoming = {self.key: [self.rows[0], self.rows[0]]}
        with patch.object(BaseDialog, 'show_ready'):
            preview = ImportReviewDialog(self.root, self.manager, incoming, (2026, 2), (2026, 2), 'append')
        preview.tree.selection_set('1')
        preview.toggle()
        self.assertEqual(preview.excluded, {(self.key, 1)})
        self.assertEqual(len(preview.filtered[self.key]), 1)
        preview.exclude_all()
        preview.accept()
        self.assertIsNone(preview.result)
        preview.destroy()

    def test_month_close_read_only_and_view_settings(self):
        with patch.object(BaseDialog, 'deiconify'), patch('tkinter.messagebox.askyesno', return_value=True):
            review = ReviewDialog(self.root, self.app)
            review.tree.column('partner', width=255)
            review.destroy()
            review = ReviewDialog(self.root, self.app)
            self.assertEqual(review.tree.column('partner', 'width'), 255)
            review.destroy()
            closing = ClosingDialog(self.root, self.app)
            closing.apply()
            dialog = TransactionDialog(self.root, self.app, self.key, '交通')
            self.assertTrue(dialog.read_only)
            dialog._delete_row()
            self.assertEqual(dialog._collect_rows(for_save=False), self.rows)
            dialog._on_ok()

    def test_paste_conflicts_and_bounds(self):
        app = self.app
        with patch.object(BaseDialog, 'show_ready'), patch.object(self.root, 'wait_window',
                side_effect=lambda w: setattr(w, 'result', 'append')):
            app._replace_cell_transactions(3, 1, [self.rows[0]])
            self.assertEqual(len(self.manager.data[self.key]), 3)
        app._undo()
        self.assertEqual(self.manager.data[self.key], self.rows)
        with patch('tkinter.messagebox.showwarning') as warning:
            app._paste_cell_block(28, 1, [{'day': day, 'col_idx': 1, 'data': self.rows} for day in (1, 2)])
            warning.assert_called_once()
        self.assertEqual(self.manager.data, {self.key: self.rows})

    @unittest.skipUnless(importlib.util.find_spec('matplotlib'), '図表モジュールなし')
    def test_chart_uses_optional_library(self):
        with patch.object(BaseDialog, 'show_ready'):
            chart = open_chart(self.root, self.app)
            self.assertTrue(chart.figure.axes)
            chart.destroy()
