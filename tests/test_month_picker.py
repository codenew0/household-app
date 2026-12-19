import os
import sys
import unittest
from types import SimpleNamespace

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ui.month_picker import MonthPicker, year_label


class MonthPickerTests(unittest.TestCase):
    def test_year_crossing(self):
        chosen = []
        picker = SimpleNamespace(year=2026, month=1, choose=lambda y, m: chosen.append((y, m)))
        MonthPicker.move(picker, -1)
        self.assertEqual(chosen, [(2025, 12)])
        picker.month = 12
        MonthPicker.move(picker, 1)
        self.assertEqual(chosen[-1], (2027, 1))

    def test_limits(self):
        chosen = []
        picker = SimpleNamespace(year=1900, month=1, choose=lambda y, m: chosen.append((y, m)))
        MonthPicker.move(picker, -1)
        picker.year, picker.month = 9999, 12
        MonthPicker.move(picker, 1)
        self.assertEqual(chosen, [])

    def test_japanese_year(self):
        self.assertEqual(year_label(2020), '2020年（令和2年）')
        self.assertEqual(year_label(2019), '2019年（令和元年）')
