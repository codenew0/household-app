"""購入と引落を二重計上せず、収支・分析も同じ確定額を使う。"""
import os
import sys
import tempfile
import tkinter as tk
import unittest
from datetime import date
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from models.data_manager import DataManager
from models.insights import monthly_forecast, payment_calendar, spending_analysis
from models.transactions import PENDING
from ui.base_dialog import BaseDialog
from ui.insights_dialogs import PaymentCalendarDialog, SpendingAnalysisDialog


class InsightsTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.manager = DataManager(json_dir=folder.name)
        self.today = date(2026, 1, 12)

    def test_forecast_uses_purchase_month_not_card_due_date(self):
        manager = self.manager
        manager.set_payment_rule('クレジットカード', 31, 27, 1)
        manager.data = {
            '2026-1-0-3': [['給与', '50000'], ['未入金', '3000', '', '', '', PENDING]],
            '2026-1-4-4': [['店', '1250', '', '250'], ['店', '500', '', '200', '', PENDING]],
            '2025-12-7-1': [['店', '8800', '', '100', 'クレジットカード']],
        }
        manager.save_subscription('動画', '動画社', '1000', 31, 'クレジットカード', '2026-01-01')
        result = monthly_forecast(manager, 2026, 1, today=self.today)
        self.assertEqual((result.income, result.confirmed), (50000, 1000))
        self.assertEqual((result.pending_count, result.pending, result.upcoming), (1, 300, 1000))
        self.assertEqual((result.projected_expense, result.projected_balance), (2300, 47700))
        january, = payment_calendar(manager, 2026, 1, today=self.today)
        february, = payment_calendar(manager, 2026, 2, today=self.today)
        self.assertEqual((january.day, january.amount), (date(2026, 1, 27), 8700))
        self.assertEqual((february.day, february.amount), (date(2026, 2, 27), 1000))

    def test_calendar_reuses_due_date_and_keeps_invoice_only_payment(self):
        manager = self.manager
        method = 'クレジットカード'
        manager.set_payment_rule(method, 31, 27, 1)
        manager.data = {
            '2025-12-7-1': [['店', '120', '', '20', method], ['店', '200', '', '', method]],
            '2025-12-7-2': [['店', '300', '', '50', method, PENDING]],
        }
        manager.billing_actuals['旧カード|2026-01-10'] = 0
        with patch.object(manager, 'payment_date', wraps=manager.payment_date) as due:
            payments = payment_calendar(manager, 2026, 1, today=self.today)
            due.assert_called_once_with(method, date(2025, 12, 7))
        self.assertEqual([(p.method, p.amount) for p in payments], [('旧カード', 0), (method, 550)])

    def test_generated_deleted_or_imported_not_duplicated(self):
        manager = self.manager
        manager.save_subscription('水道', '市', '2400', 12, '口座振替', '2026-01-01')
        manager.generate_due_subscriptions(self.today)
        entry, = payment_calendar(manager, 2026, 1, today=self.today)
        self.assertEqual((entry.amount, entry.state), (2400, PENDING))
        key, = manager.data
        original = manager.data.pop(key)
        self.assertEqual(payment_calendar(manager, 2026, 1, today=self.today), [])
        manager.subscription_runs.clear()
        manager.data['2026-1-8-5'] = original
        forecast = monthly_forecast(manager, 2026, 1, today=self.today)
        self.assertEqual((forecast.pending, forecast.upcoming), (2400, 0))
        original[0][5] = ''
        paid, = payment_calendar(manager, 2026, 1, today=self.today)
        self.assertEqual((paid.day, paid.state), (date(2026, 1, 8), '支払済'))

    def test_interval_last_day_count_and_closed_month(self):
        manager = self.manager
        manager.save_subscription('分割', '店', '3000', 31, '口座振替', '2026-02-01',
                                  interval_months=2, payment_count=2, kind='分割払い')
        february, = payment_calendar(manager, 2026, 2, today=self.today)
        self.assertEqual(february.day, date(2026, 2, 28))
        for month in (3, 6):
            self.assertEqual(monthly_forecast(manager, 2026, month, today=self.today).upcoming, 0)
        manager.set_month_closed(2026, 4, True)
        self.assertEqual(monthly_forecast(manager, 2026, 4, today=self.today).upcoming, 0)
        self.assertFalse(payment_calendar(manager, 2026, 4, today=self.today))
        manager.subscriptions[0]['enabled'] = False
        self.assertFalse(payment_calendar(manager, 2026, 2, today=self.today))

    def test_card_combines_future_recurring_and_pending_actual_overrides_even_zero(self):
        manager = self.manager
        method = 'クレジットカード'
        manager.set_payment_rule(method, 15, 31, 2)
        # 1月16日～2月15日の購入は4月30日の引落。定期支払いは3か月前まで遡る。
        manager.data = {
            '2026-1-15-4': [['対象外', '300', '', '', method]],
            '2026-1-16-4': [['店', '600', '', '100', method, PENDING]],
            '2026-2-15-4': [['店', '500', '', '50', method]],
            '2026-2-16-4': [['対象外', '300', '', '', method]],
        }
        manager.save_subscription('動画', '店', '1200', 16, method, '2026-01-01')
        invoice, = payment_calendar(manager, 2026, 4, today=self.today)
        self.assertEqual((invoice.day, invoice.amount), (date(2026, 4, 30), 2150))
        manager.set_billing_actual(method, invoice.day, 0)
        actual, = payment_calendar(manager, 2026, 4, today=self.today)
        self.assertEqual(actual.amount, 0)
        self.assertIn('請求額', actual.state)

    def test_analysis_rollover_split_receipt_refund_points_and_year_bound(self):
        manager = self.manager
        manager.data = {
            '2026-1-0-3': [['給与', '3000']],
            '2026-1-1-3': [['店', '500', '', '100', 'カード', '', 'receipt:abc']],
            '2026-1-1-4': [['店', '1000', '', '200', 'カード', '', 'receipt:abc']],
            '2026-1-1-7': [['動画', '300', '', '', '', '', 'net:2026-01']],
            '2026-1-2-3': [['返金', '-100'], ['予定', '400', '', '200', '', PENDING],
                           ['不正', '100', '', '250']],
            '2025-12-31-3': [['店', '200', '', '50']],
            '2025-1-31-3': [['店', '1500', '', '400']],
            '2026-4-25-3': [['全額ポイント', '300', '', '300']],
        }
        current, previous, annual, points = spending_analysis(manager, 2026, 1)
        self.assertEqual((current.total, previous.total, annual.total, points), (1400, 150, 1100, 600))
        self.assertEqual(current.partners['店'], 1200)
        self.assertEqual(current.breakdown['食料品', '店'], 400)
        self.assertEqual(current.methods['カード'], 1200)
        self.assertEqual(current.costs, {'固定費': 300, '変動費': 1100})
        self.assertEqual(current.total, sum(manager.monthly_spending(2026, 1).values()))
        payment, = payment_calendar(manager, 2026, 1, today=self.today)
        self.assertEqual(payment.name, '動画')

    def test_read_only_dialogs_can_switch_month_dimension_and_sort(self):
        root = tk.Tk()
        root.withdraw()
        self.addCleanup(root.destroy)
        self.addCleanup(root.update_idletasks)
        app = SimpleNamespace(data_manager=self.manager, current_year=2026, current_month=1)
        self.manager.data = {'2026-1-1-1': [['店', '200']], '2026-1-1-2': [['店2', '1200']]}
        root.dialog_views = {'SpendingAnalysisDialog': {'sort:categories': [200, None]}}
        with patch.object(BaseDialog, 'show_ready'):
            report = SpendingAnalysisDialog(root, app)
            self.assertEqual(report.table.set(report.table.get_children()[0], 'current'), '1,200')
            report.sort(1)
            self.assertEqual(report.table.set(report.table.get_children()[0], 'current'), '200')
            for mode in report.dimensions:
                report.dimension.set(mode)
                report.render()
            report.picker.choose(2027, 1)
            report.destroy()
            calendar = PaymentCalendarDialog(root, app)
            calendar.picker.choose(9999, 12)
            calendar.destroy()
