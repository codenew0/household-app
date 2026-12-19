"""引落日別の照合、利用停止、明細の選択操作の回帰テスト。"""
import datetime as dt
import os
import sys
import tempfile
import tkinter as tk
import unittest
from types import SimpleNamespace
from unittest.mock import Mock, patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from models.data_manager import DataManager
from models.master_data import billing_difference
from models.statements import reconcile
from models.transactions import validate
from ui.base_dialog import BaseDialog
from ui.billing_dialog import BillingDialog, billing_period
from ui.partner_dialog import PartnerListDialog
from ui.payment_methods_dialog import PaymentMethodsDialog
from ui.reconcile_dialog import (ReconcileDialog, AddFromStatementDialog, CandidateDialog,
                                 CsvMappingDialog, MailSettingsDialog)

CARD = 'クレジットカード'
DUE = dt.date(2026, 5, 27)
KEY = '2026-4-11-3'


class IsolatedData(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = directory.name
        self.manager = DataManager(json_dir=self.directory)
        self.manager.set_payment_rule(CARD, 31, 27, 1)
        self.manager.apply_transaction_changes({KEY: [validate(['店', '150', 'メモ', '50', CARD])]})


class BillingTests(IsolatedData):
    def test_unchanged_settings_do_not_write_and_failed_update_reverts(self):
        m = self.manager
        m.set_billing_actual(CARD, DUE, 0)
        m.set_partner_entries('食料品', [{'name': '店'}])
        with patch.object(m, 'save_settings', side_effect=OSError('disk')) as save:
            m.set_payment_rule(CARD, 31, 27, 1)
            m.set_billing_actual(CARD, DUE, '0')
            m.set_partner_entries('食料品', [{'name': '店'}])
            save.assert_not_called()
            with self.assertRaises(OSError):
                m.set_billing_actual(CARD, DUE, None)
            with self.assertRaises(OSError):
                m.set_payment_rule(CARD, 15, 10, 2)
            with self.assertRaises(OSError):
                m.set_partner_entries('外食', [{'name': '店'}])
        self.assertEqual(m.billing_actuals[m.billing_key(CARD, DUE)], 0)
        self.assertEqual(m.payment_method_rules[CARD]['payment_day'], 27)
        self.assertNotIn('外食', m.partner_lists)

    def test_billing_totals_one_scan_for_all_cards_and_charge_once_per_date(self):
        m = self.manager
        m.set_payment_rule('PayPay', 15, 31, 2)
        m.data['2026-2-16-1'] = [validate(['取引', '300', '', '80', 'PayPay', '未確定'])] * 2
        m.data['2025-2-16-1'] = [validate(['前年', '250', '', '', CARD])]
        m.set_billing_actual('別カード', DUE, 500)
        with patch.object(m, 'iter_cells', wraps=m.iter_cells) as scan, \
                patch.object(m, 'payment_date', wraps=m.payment_date) as due:
            totals = m.billing_totals(dt.date(2026, 5, 1), dt.date(2026, 5, 31))
        self.assertEqual(totals, {(CARD, DUE): (100, None), ('PayPay', dt.date(2026, 5, 31)): (440, None),
                                  ('別カード', DUE): (0, 500)})
        self.assertEqual(scan.call_count, 1)
        self.assertEqual(due.call_count, 2)

    def test_period_contains_anchor_and_has_exact_span(self):
        self.assertEqual(billing_period(2026, 1, '前後6か月'), (dt.date(2025, 7, 1), dt.date(2026, 7, 31)))
        self.assertEqual(billing_period(2024, 2, '過去12か月'), (dt.date(2023, 3, 1), dt.date(2024, 2, 29)))
        self.assertEqual(billing_period(9999, 12, '前後6か月')[1], dt.date.max)
        self.assertIsNone(self.manager.payment_date(CARD, dt.date.max))

    def test_actual_survives_purchase_deletion_and_rule_change(self):
        self.manager.set_billing_actual(CARD, DUE, 105)
        group, = self.manager.billing_summary(CARD, DUE, DUE)
        self.assertEqual(billing_difference(group['total'], group['actual']), '請求が5円多い')
        self.assertEqual(billing_difference(1500, 500), '請求が1,000円少ない')
        self.manager.apply_transaction_changes({KEY: []})
        self.manager.set_payment_rule(CARD, None, None, None)
        group, = self.manager.billing_summary(CARD, DUE, DUE)
        self.assertEqual((group['total'], group['actual'], group['entries']), (0, 105, []))

    def test_archive_only_changes_future_defaults(self):
        m = self.manager
        m.subscriptions = [{'method': CARD}]
        m.set_partner_entries('食料品', [{'name': '店', 'method': CARD}])
        m.learn_statement_alias('店', '店', '食料品', CARD)
        m.mail_settings = {'method': CARD}
        m.set_billing_actual(CARD, DUE, 110)
        with self.assertRaises(ValueError):
            m.archive_payment_method(CARD)
        with patch.object(m, 'save_settings', side_effect=OSError('disk')), self.assertRaises(OSError):
            m.archive_payment_method(CARD, '現金')
        self.assertIn(CARD, m.payment_methods)
        self.assertEqual(len(m.payment_method_links(CARD)), 4)
        m.archive_payment_method(CARD, '現金')
        fresh = DataManager(json_dir=self.directory)
        fresh.load_settings()
        fresh.load_data()
        self.assertNotIn(CARD, fresh.payment_methods)
        self.assertIn(CARD, fresh.archived_payment_methods)
        self.assertFalse(fresh.payment_method_links(CARD))
        self.assertEqual(len(fresh.payment_method_links('現金')), 4)
        group, = fresh.billing_summary(CARD, DUE, DUE)
        self.assertEqual((group['total'], group['actual']), (100, 110))
        with self.assertRaises(ValueError):
            fresh.add_payment_method(CARD)
        fresh.reactivate_payment_method(CARD)
        self.assertIn(CARD, fresh.payment_methods)
        self.assertNotIn(CARD, fresh.archived_payment_methods)

    def test_candidates_distinguish_identical_statement_rows(self):
        rows = [dict(date=DUE, amount=50) for _ in range(2)]
        entries = [dict(date=DUE, amount=50, method=CARD), dict(date=DUE, amount=50, method='')]
        options = {}
        matched, missing, extra = reconcile(rows, entries, candidates=options)
        self.assertFalse(missing or extra)
        self.assertEqual(len(matched), 2)
        self.assertEqual([options[id(row)] for row in rows], [entries, entries])


class CardDialogTests(IsolatedData):
    def setUp(self):
        super().setUp()
        try:
            self.root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(str(error))
        self.root.withdraw()
        self.addCleanup(self.root.destroy)
        self.addCleanup(self.root.update_idletasks)
        hidden = patch.object(BaseDialog, 'show_ready')
        hidden.start()
        self.addCleanup(hidden.stop)
        self.app = SimpleNamespace(data_manager=self.manager, current_year=2026, current_month=4,
                                   _save_undo_state=Mock(), _show_month=Mock())

    def test_dismiss_unsaved_and_clear_last_orphan(self):
        m = self.manager
        m.set_billing_actual(CARD, DUE, 125)
        m.archive_payment_method(CARD)
        m.apply_transaction_changes({KEY: []})
        dialog = BillingDialog(self.root, self.app, CARD, DUE)
        self.assertEqual(dialog.summary.item('0', 'values')[-2], '+125')
        self.assertEqual(dialog.actual.get(), '125')
        dialog.actual.insert('end', '9')
        with patch('tkinter.messagebox.askyesno', return_value=False):
            dialog.picker.choose(2025, 1)
        self.assertEqual((dialog.picker.year, dialog.picker.month), (2026, 5))
        self.assertEqual(dialog.actual.get(), '1259')
        with patch('tkinter.messagebox.askyesno', return_value=True):
            dialog.clear_actual()
        self.assertFalse(m.billing_actuals)
        self.assertIsNone(dialog.current)
        self.assertTrue(dialog.actual.instate(['disabled']))

    def test_saving_actual_retains_entries_without_rescan(self):
        m = self.manager
        dialog = BillingDialog(self.root, self.app, CARD, DUE)
        dialog.entries.selection_set('0')
        with patch.object(m, 'billing_summary', wraps=m.billing_summary) as summary:
            dialog.actual.insert(0, '99')
            dialog.save_actual()
            self.assertEqual(dialog.summary.item('0', 'values')[-2], '-1')
            self.assertEqual(dialog.entries.selection(), ('0',))
            dialog.save_actual(clear=True)
            self.assertEqual(dialog.summary.item('0', 'values')[-2], '')
        summary.assert_not_called()

    def test_partner_usage_aggregated_once_for_bulk_add(self):
        m = self.manager
        m.data[KEY] += [validate(['別の店', '120', '', '', 'PayPay']), validate(['別の店', '130'])]
        with patch.object(m, 'iter_cells', wraps=m.iter_cells) as scan:
            dialog = PartnerListDialog(self.root, self.app, '食料品')
            dialog.history.selection_set(dialog.history.get_children())
            dialog._add_from_history()
            dialog.categories.selection_set('外食')
            dialog._show_category()
        self.assertEqual(m.default_method('店', '食料品'), CARD)
        self.assertEqual(m.default_method('別の店', '食料品'), 'PayPay')
        self.assertEqual(scan.call_count, 1)

    def test_missing_guesses_use_one_history_scan_and_prefer_aliases(self):
        m = self.manager
        m.data[KEY] += [validate(['別の店', '120', '', '', 'PayPay'])]
        m.learn_statement_alias('A', '別名', '外食', CARD)
        m.set_partner_entries('外食', [{'name': 'B'}])
        dialog = ReconcileDialog(self.root, self.app)
        with patch.object(m, 'iter_cells', wraps=m.iter_cells) as scan:
            result = dialog._suggest_missing([{'description': d} for d in ('店', '店', '別の店', 'A', 'B', 'C')])
        self.assertEqual(result, {'店': ('食料品', '店'), '別の店': ('食料品', '別の店'), 'A': ('外食', '別名'),
                                  'B': ('外食', 'B'), 'C': ('', 'C')})
        self.assertEqual(scan.call_count, 1)

    def test_partner_add_is_never_implicit_update(self):
        dialog = PartnerListDialog(self.root, self.app, '食料品')
        dialog.name.insert(0, '店')
        dialog.method.set(CARD)
        dialog._submit()
        dialog.name.insert(0, '店')
        dialog.method.set('現金')
        with patch('tkinter.messagebox.showerror') as error:
            dialog._submit()
        error.assert_called_once()
        self.assertEqual(self.manager.default_method('店', '食料品'), CARD)
        with patch('tkinter.messagebox.askyesno', return_value=False):
            dialog.categories.selection_set('外食')
            dialog._show_category()
        self.assertEqual(dialog.category, '食料品')
        self.assertEqual(dialog.name.get(), '店')

    def test_rules_and_archived_method_selection(self):
        self.manager.archive_payment_method(CARD)
        dialog = PaymentMethodsDialog(self.root, self.manager, CARD)
        self.assertEqual(dialog.selected_method, CARD)
        self.assertTrue(dialog.save.instate(['disabled']))
        dialog.change_status()
        self.assertFalse(dialog.save.instate(['disabled']))
        self.assertEqual(dialog.payment.get(), '27')
        dialog.payment.set('15')
        with patch('tkinter.messagebox.askyesno', return_value=False):
            dialog.close()
        self.assertTrue(dialog.winfo_exists())

    def test_statement_requires_selection_and_reports_ambiguity(self):
        m = self.manager
        m.apply_transaction_changes({KEY: [validate(['店', '150', '', '50', '']), validate(['店2', '100', ''])]})
        dialog = ReconcileDialog(self.root, self.app)
        row = dict(date=dt.date(2026, 4, 11), amount=100, description='店')
        dialog._set_statement([row, dict(row, amount=300)], '利用明細')
        self.assertIn('候補2件', dialog.trees['blank'].item('0', 'values')[-1])
        with patch('ui.reconcile_dialog.AddFromStatementDialog') as add:
            dialog.add_missing()
            add.assert_not_called()
        dialog.tabs.select(dialog.pages['blank'][0])
        with patch('tkinter.messagebox.askyesno') as confirm:
            dialog.set_method()
            confirm.assert_not_called()
            dialog.trees['blank'].selection_set('0')
            dialog.set_method()
            confirm.assert_called_once()
        self.assertEqual(sum(r[4] == CARD for r in m.data[KEY]), 1)
        compare = CandidateDialog(self.root, row, dialog.candidates[id(row)], dialog.results['matched'][0][1])
        self.assertEqual(len(compare.tree.get_children()), 2)
        add = AddFromStatementDialog(self.root, self.app, [row], CARD, dialog._guess)
        self.assertEqual(add.fields['partner'].get(), '店')

    def test_csv_profile_reset_and_mail_dirty_guard(self):
        m = self.manager
        m.import_profiles['店'] = {'date': 1, 'description': 2, 'amount': 3}
        dialog = CsvMappingDialog(self.root, m, '2026/01/01,店,123')
        self.assertEqual(dialog.columns['date'].get(), '1')
        dialog.profile.set('（列を指定）')
        dialog._apply_profile()
        self.assertFalse(any(field.get() for field in dialog.columns.values()))
        with patch('ui.reconcile_dialog.mail_fetch.can_store_password', return_value=False):
            mail = MailSettingsDialog(self.root, m)
        mail.fields['user'].insert(0, 'user')
        with patch('tkinter.messagebox.askyesno', return_value=False):
            mail.close()
        self.assertTrue(mail.winfo_exists())
