"""実支払の月別推移：未入力と0円、確定と未確定を区別する。"""
import importlib.util
import tkinter as tk
import unittest
from types import SimpleNamespace
from unittest.mock import Mock, patch

from config import DefaultColumns
from models.transactions import PENDING


@unittest.skipUnless(importlib.util.find_spec('matplotlib'), '図表モジュールなし')
class ChartTests(unittest.TestCase):
    def test_missing_months_pending_and_real_zero(self):
        from ui.chart_dialog import ChartDialog, INCOME
        manager = Mock()
        manager.iter_cells.return_value = [
            (2026, 1, 2, 1, [['店A', '500', '', '200'], ['店B', '300', '', '', '', PENDING]]),
            (2026, 1, 3, 2, [['店C', '100']]),
            (2026, 2, 1, 1, [['店A', '300', '', '', '', PENDING]]),
            (2026, 3, 1, 1, [['店A', '100', '', '100']]),
            (2026, 4, 2, 1, [['店A', 'invalid']]),
            (2026, 5, 0, DefaultColumns.INCOME_COLUMN_INDEX, [['給与', '5500']]),
            (2025, 12, 1, 2, [['店C', '300']]),
            (2024, 6, 1, 2, [['店C', '-200']]),
            (2023, 8, 1, 2, [['店C', '200', '', '200']]),
        ]
        root = tk.Tk()
        root.withdraw()
        self.addCleanup(root.destroy)
        self.addCleanup(root.update_idletasks)
        app = SimpleNamespace(current_year=2026, data_manager=manager, get_all_columns=lambda: ['日付', '交通', '外食'])
        with patch.object(ChartDialog, 'show_ready'):
            chart = ChartDialog(root, app)
        def amounts():
            return chart.figure.axes[0].lines[0].get_ydata()
        ax = chart.figure.axes[0]
        self.assertEqual(list(amounts()), [400] + [0] * 11)
        self.assertEqual(ax.get_ylim()[0], 0)
        self.assertFalse(ax.lines[0].get_clip_on())
        self.assertEqual([text.get_text() for text in ax.texts], ['¥400', '¥0'])
        chart._select_tab(INCOME)
        self.assertEqual(list(amounts()), [0] * 4 + [5500] + [0] * 7)
        chart._select_tab(1)
        self.assertEqual(amounts()[0], 300)
        chart.year_combo.set(2025)
        chart._update_chart()
        self.assertFalse(chart.figure.axes[0].lines)
        chart._select_tab(2)
        self.assertEqual(amounts()[-1], 300)
        chart.year_combo.set(2024)
        chart._update_chart()
        self.assertEqual(amounts()[5], -200)
        self.assertLess(chart.figure.axes[0].get_ylim()[0], -200)
        chart.year_combo.set(2023)
        chart._update_chart()
        self.assertEqual(list(amounts()), [0] * 12)
        self.assertEqual(chart.figure.axes[0].get_ylim(), (0, 1))
        manager.iter_cells.assert_called_once_with()
