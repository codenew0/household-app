"""明細の絞り込み・一括変更と、検索入口からの画面連携。"""
import copy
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
from models.ledger import LedgerFilter, ledger_totals
from models.transactions import PENDING, normalize
from ui.ledger_dialog import ALL_PERIODS, CUSTOM, BatchEditDialog, LedgerListDialog
from ui.search_dialog import SearchDialog


class LedgerFixture(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.manager = DataManager(json_dir=temp.name)
        self.first = '2026-1-30-3'
        self.second = '2026-2-2-2'
        self.income = '2026-2-0-3'
        self.original = {
            self.first: [normalize(['店A', '1200', 'パン', '300', '現金', PENDING, 'run:2026-01']),
                         normalize(['店B', '300', '牛乳', '0', '現金'])],
            self.second: [normalize(['店C', '400', '', '200', '現金']),
                          normalize(['店D', '100', '', '0', ''])],
            self.income: [normalize(['給与', '1000', '', '0', '', '', '', '13'])],
        }
        self.manager.apply_transaction_changes(self.original)

    def ref(self, key, index=0):
        return key, index, self.original[key][index][:]


class LedgerEditTests(LedgerFixture):
    def test_pending_net_range_and_totals(self):
        rows = list(LedgerFilter(start=(2026, 1), end=(2026, 1), query='店a', category='食料品',
                                 minimum=900, maximum=900, pending=True, method='現金').rows(self.manager))
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0][-1][5], '900')
        all_rows = list(LedgerFilter().rows(self.manager))
        self.assertEqual(all_rows[-1][-1][0], '2026-02-13')
        text = ledger_totals(self.manager, [row[:3] for row in all_rows])
        self.assertIn('支出 600円', text)
        self.assertIn('収入 1,000円', text)
        self.assertIn('支出平均 200円', text)
        self.assertIn('支出予定 900円', text)
        self.assertEqual(len(list(LedgerFilter(expenses_only=True, method='').rows(self.manager))), 1)
        self.assertEqual(len(list(LedgerFilter(query='１，２００').rows(self.manager))), 1)

    def test_filter_validation(self):
        self.assertEqual(LedgerFilter.amount_bound('￥１,２００'), 1200)
        self.assertIsNone(LedgerFilter.amount_bound(''))
        with self.assertRaises(ValueError):
            LedgerFilter.amount_bound('??')
        with self.assertRaises(ValueError):
            LedgerFilter(start=(2026, 2), end=(2026, 1))
        with self.assertRaises(ValueError):
            LedgerFilter(minimum=1, maximum=0)

    def test_existing_target_selected_alongside_move_and_undo(self):
        references = [self.ref(self.first), self.ref(self.second)]
        previous, selected = self.manager.edit_entries(
            references, 'edit', date=datetime.date(2026, 2, 2), category='外食',
            partner='店E', method='PayPay', status='')
        self.assertEqual(selected, {(self.second, 0), (self.second, 2)})
        self.manager.load_data()
        self.assertEqual(self.manager.data[self.first], self.original[self.first][1:])
        self.assertEqual(self.manager.data[self.second][1], self.original[self.second][1])
        self.assertEqual(self.manager.data[self.second][2],
                         normalize(['店E', '1200', 'パン', '300', 'PayPay', '', 'run:2026-01']))
        self.assertEqual(self.manager.cell_total(self.second), 1200)
        self.manager.apply_transaction_changes(dict(previous))
        self.manager.load_data()
        self.assertEqual(self.manager.data, self.original)

    def test_income_date_is_received_day(self):
        with self.assertRaises(ValueError):
            self.manager.edit_entries([self.ref(self.income)], 'edit', category='外食')
        self.manager.edit_entries([self.ref(self.income)], 'edit', date=datetime.date(2026, 3, 16))
        self.manager.load_data()
        self.assertEqual(self.manager.data['2026-3-0-3'][0][7], '16')
        self.assertEqual(self.manager.monthly_income(2026, 3), 1000)

    def test_closed_target_rejects_entire_move(self):
        self.manager.closed_months['2026-02'] = '2026-03-01'
        with self.assertRaises(OSError):
            self.manager.edit_entries([self.ref(self.first)], 'edit', date=datetime.date(2026, 2, 3))
        self.assertEqual(self.manager.data, self.original)

    def test_failure_restores_disk_and_memory(self):
        real_save = self.manager._save_month_data

        def fail_february(year, month, *args, **kwargs):
            if month == 2:
                raise OSError('no disk')
            real_save(year, month, *args, **kwargs)

        with patch.object(self.manager, '_save_month_data', side_effect=fail_february):
            with self.assertRaises(OSError):
                self.manager.edit_entries([self.ref(self.first)], 'edit', date=datetime.date(2026, 2, 3))
        self.assertEqual(self.manager.data, self.original)
        self.manager.load_data()
        self.assertEqual(self.manager.data, self.original)

    def test_receipt_method_requires_whole_group(self):
        rows = self.manager.data[self.first]
        for row in rows:
            row[6] = 'receipt:test'
        original = copy.deepcopy(self.manager.data)
        refs = [(self.first, index, row[:]) for index, row in enumerate(rows)]
        with self.assertRaisesRegex(ValueError, 'レシート'):
            self.manager.edit_entries(refs[:1], 'edit', method='PayPay')
        self.assertEqual(self.manager.data, original)
        self.manager.edit_entries(refs, 'edit', method='PayPay')
        self.assertTrue(all(row[4] == 'PayPay' and row[6] == 'receipt:test'
                            for row in self.manager.data[self.first]))


class LedgerDialogTests(LedgerFixture):
    def setUp(self):
        super().setUp()
        self.root = tk.Tk()
        self.root.withdraw()
        self.root.dialog_views = {}
        self.addCleanup(self.root.destroy)
        self.addCleanup(self.root.update_idletasks)
        show = patch('ui.base_dialog.BaseDialog.show_ready')
        show.start()
        self.addCleanup(show.stop)
        self.app = SimpleNamespace(data_manager=self.manager, current_month=2, current_year=2026,
                                   root=self.root, undo_stack=[], redo_stack=[],
                                   get_all_columns=lambda: DefaultColumns.ITEMS,
                                   _save_undo_state=Mock(), _show_month=Mock())

    def test_search_and_ledger_share_sort_and_period_filters(self):
        search = SearchDialog(self.root, self.app)
        self.assertEqual(len(search.references), 5)
        search.sort_by('cash')
        search.destroy()
        ledger = LedgerListDialog(self.root, self.app, expenses_only=True)
        self.assertEqual(len(ledger.references), 2)
        self.assertEqual(ledger.sort_column, 'cash')
        self.assertEqual(ledger.tree.set(ledger.tree.get_children()[0], 'cash'), '100')
        ledger.query.insert(0, '店C')
        ledger.refresh()
        self.assertEqual(len(ledger.references), 1)
        ledger.select_all()
        with patch('tkinter.messagebox.askyesno', return_value=True):
            ledger.mutate('edit', {'method': 'PayPay'})
        self.assertEqual(ledger.chosen()[0][2][4], 'PayPay')
        self.app._save_undo_state.assert_called_once()
        self.assertEqual(ledger.query.get(), '店C')

    def test_duplicate_highlight_keeps_pending_tag_and_sort_preserves_selection(self):
        self.manager.data[self.first].append(self.original[self.first][0][:])
        ledger = SearchDialog(self.root, self.app)
        tree = ledger.tree
        matches = [iid for iid in tree.get_children() if tree.set(iid, 'partner') == '店A']
        self.assertEqual(len(matches), 2)
        for iid in tree.get_children():
            self.assertEqual(tree.item(iid, 'tags') or (), ('pending', 'duplicate') if iid in matches else ())
        tree.selection_set(matches)
        tree.focus(matches[0])
        ledger.sort_by('cash')
        self.assertEqual(set(tree.selection()), set(matches))
        self.assertEqual(tree.focus(), matches[0])
        self.assertEqual(tree.set(tree.get_children()[0], 'cash'), '100')

    def test_selection_totals_reuse_cash_and_reset_on_refresh(self):
        ledger = SearchDialog(self.root, self.app)
        tree = ledger.tree
        with patch('models.ledger.cash_amount', side_effect=AssertionError('金額を再計算')):
            ledger.select_all()
            self.assertIn('支出 600円', ledger.summary.cget('text'))
            self.assertIn('収入 1,000円', ledger.summary.cget('text'))
            tree.selection_set(tree.get_children()[0])
            ledger.total()
            self.assertIn('支出予定 900円', ledger.summary.cget('text'))
        ledger.query.insert(0, '店B')
        ledger.refresh()
        self.assertIn('支出 300円', ledger.summary.cget('text'))
        self.assertIn('収入 0円', ledger.summary.cget('text'))

    def test_unchanged_details_do_not_rebuild_results(self):
        ledger = SearchDialog(self.root, self.app)
        tree = ledger.tree
        tree.selection_set(tree.get_children()[0])
        with patch('ui.transaction_dialog.TransactionDialog') as dialog, \
                patch.object(ledger, 'wait_window'), patch.object(ledger, 'grab_set'), \
                patch.object(ledger, 'refresh') as refresh:
            dialog.return_value.saved = False
            ledger.edit()
            refresh.assert_not_called()
            dialog.return_value.saved = True
            ledger.edit()
            refresh.assert_called_once_with(keep=True)

    def test_pending_month_window_and_batch_form(self):
        ledger = LedgerListDialog(self.root, self.app, pending=True, year=2026, month=1)
        self.assertEqual(len(ledger.references), 1)
        ledger.select_all()
        edit = BatchEditDialog(ledger, ledger.chosen())
        self.assertFalse(edit.move_date.get())
        edit.pick_month(2026, 2)
        edit.status.set('確定')
        edit.category.set('外食')
        edit.submit()
        self.assertEqual(edit.updates, {'date': datetime.date(2026, 2, 28), 'category': '外食', 'status': ''})

    def test_right_click_keeps_multiple_rows(self):
        ledger = LedgerListDialog(self.root, self.app, expenses_only=True)
        ledger.select_all()
        event = SimpleNamespace(x=1, y=1, x_root=0, y_root=0)
        with patch.object(ledger.tree, 'identify_region', return_value='cell'), \
                patch.object(ledger.tree, 'identify_row', return_value='0'), patch('tkinter.Menu.tk_popup'):
            ledger.context_menu(event)
        self.assertEqual(len(ledger.chosen()), 2)

    def test_period_presets_confirmed_and_live_filters(self):
        ledger = LedgerListDialog(self.root, self.app, expenses_only=True, confirmed_only=True,
                                  all_periods=True)
        self.assertEqual(len(ledger.references), 3)
        self.assertEqual(ledger.period.get(), ALL_PERIODS)
        ledger.period.set('表示月')
        ledger.set_period()
        self.assertEqual(len(ledger.references), 2)
        ledger._choose_month(ledger.start, 2026, 1)
        self.assertEqual(ledger.period.get(), CUSTOM)
        self.assertEqual(ledger.end.get(), '2026-02')
        self.assertTrue(ledger.start.instate(('readonly',)))
        ledger.select_all()
        ledger.query.insert(0, '店B')
        self.assertFalse(ledger.chosen())
        self.assertTrue(ledger.actions[ledger.delete].instate(('disabled',)))
        self.assertIsNotNone(ledger._refresh_job)
        ledger.refresh()
        self.assertEqual(len(ledger.references), 1)
        self.assertIsNone(ledger._refresh_job)
        ledger.clear()
        self.assertEqual(len(ledger.references), 5)
        ledger.toggle_details()
        self.assertFalse(ledger.details.winfo_manager())
        ledger.toggle_details()
        self.assertEqual(ledger.details.winfo_manager(), 'pack')

    def test_mixed_closed_selection_excludes_locked_rows(self):
        self.manager.closed_months['2026-01'] = '2026-02-01'
        ledger = SearchDialog(self.root, self.app)
        ledger.select_all()
        self.assertEqual(len(ledger.locked), 2)
        self.assertTrue(ledger.actions[ledger.batch_edit].instate(('disabled',)))
        with patch('tkinter.messagebox.showwarning') as warning:
            ledger.delete()
            warning.assert_called_once()
        ledger.select_writable()
        self.assertEqual(len(ledger.chosen()), 3)
        self.assertTrue(ledger.actions[ledger.batch_edit].instate(('!disabled',)))
        self.assertTrue(ledger.actions[ledger.confirm].instate(('disabled',)))

    def test_batch_edit_keeps_form_when_target_closed_or_cancelled(self):
        self.manager.closed_months['2026-01'] = '2026-02-01'
        ledger = LedgerListDialog(self.root, self.app, expenses_only=True)
        ledger.select_all()
        form = BatchEditDialog(ledger, ledger.chosen(), on_apply=ledger.mutate)
        form.pick_month(2026, 1)
        with patch('tkinter.messagebox.showerror') as error, patch('tkinter.messagebox.askyesno') as ask:
            form.submit()
            error.assert_called_once()
            ask.assert_not_called()
        form.pick_month(2026, 3)
        with patch('tkinter.messagebox.askyesno', return_value=False) as ask:
            form.submit()
            self.assertIn('支出 300円', ask.call_args.args[1])
        self.assertTrue(form.winfo_exists())
        self.assertEqual(form.month.get(), '2026-03')
        self.assertEqual(self.manager.data, self.original)

    def test_hidden_undo_requires_confirmation(self):
        self.app._undo = Mock()
        self.app.history_text = Mock(return_value='2026/01/30 食料品')
        self.app.undo_stack.append({'cells': [(self.first, [])], 'after': {self.first: self.original[self.first]}})
        ledger = LedgerListDialog(self.root, self.app)
        with patch('tkinter.messagebox.askyesno', return_value=False) as ask:
            ledger.history(self.app._undo)
            ask.assert_called_once()
        self.app._undo.assert_not_called()
