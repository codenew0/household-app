"""ウィンドウサイズの保存・復元と、テストデータ生成の確認。"""
import datetime
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from models.data_manager import DataManager
from models.transactions import validate
from utils import window_state

SCREEN = (0, 0, 1920, 1032)  # 1920×1080 からタスクバーを除いた作業領域


class WindowStateTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.path = os.path.join(self.directory.name, window_state.FILE_NAME)

    def test_save_and_load(self):
        window_state.save(self.path, 1100, 700, 120, 80, True)
        self.assertEqual(window_state.load(self.path),
                         {'width': 1100, 'height': 700, 'x': 120, 'y': 80, 'zoomed': True})

    def test_missing_or_broken_file_is_ignored(self):
        self.assertIsNone(window_state.load(self.path))
        with open(self.path, 'w', encoding='utf-8') as stream:
            stream.write('{broken')
        self.assertIsNone(window_state.load(self.path))
        with open(self.path, 'w', encoding='utf-8') as stream:
            stream.write('{"width": 0, "height": 10, "x": 0, "y": 0}')
        self.assertIsNone(window_state.load(self.path))

    def test_saved_size_kept_when_it_fits(self):
        self.assertEqual(window_state.fit(1100, 700, 200, 100, SCREEN, (900, 600)), (1100, 700, 200, 100))

    def test_too_large_or_off_screen_is_pulled_back(self):
        # 以前の大きいモニターで保存した値でも、今の画面に収める
        width, height, x, y = window_state.fit(2560, 1440, 2600, 1500, SCREEN, (900, 600))
        self.assertLessEqual(width, 1920)
        self.assertLessEqual(y + height + window_state.TITLE_MARGIN, 1032)
        self.assertGreaterEqual(x, 0)
        self.assertLessEqual(x + width, 1920)

    def test_second_monitor_position_is_kept(self):
        # 左側の別モニター（負の座標）の位置はそのまま
        left_monitor = (-1920, 0, 0, 1040)
        self.assertEqual(window_state.fit(1000, 700, -1500, 100, left_monitor), (1000, 700, -1500, 100))

    def test_default_fits_full_hd(self):
        width, height, x, y = window_state.default_geometry(SCREEN, (1400, 1020))
        self.assertEqual((width, height), (1400, 892))
        self.assertLessEqual(y + height + window_state.TITLE_MARGIN, 1032)

    def test_work_area_of_primary_monitor(self):
        import tkinter as tk
        root = tk.Tk()
        root.withdraw()
        try:
            left, top, right, bottom = window_state.work_area(root)
        finally:
            root.destroy()
        self.assertLess(left, right)
        self.assertLess(top, bottom)

    def test_parse_geometry_with_negative_position(self):
        self.assertEqual(window_state.parse_geometry('1200x800+-1500+20'), (1200, 800, -1500, 20))
        with self.assertRaises(ValueError):
            window_state.parse_geometry('bad')


class SampleDataTests(unittest.TestCase):
    def test_generated_data_loads_cleanly(self):
        from tools.make_sample_data import main
        with tempfile.TemporaryDirectory() as directory:
            output = os.path.join(directory, 'sample')
            main(['--output', output, '--months', '3'])
            manager = DataManager(json_dir=output)
            manager.load_settings()
            manager.load_data()
            self.assertEqual(manager.load_warnings, [])
            self.assertEqual(manager.custom_columns, ['ペット'])
            self.assertEqual(len(manager.subscriptions), 7)
            for rows in manager.data.values():
                for row in rows:
                    validate(row)
            today = datetime.date.today()
            self.assertGreater(sum(manager.monthly_spending(today.year, today.month).values()), 0)
            pending = [row for rows in manager.data.values() for row in rows if row[5] == '未確定']
            self.assertTrue(pending)
            self.assertTrue(all(manager._parse_key(key)[:2] == (today.year, today.month)
                                for key, rows in manager.data.items()
                                for row in rows if row[5] == '未確定'))
            # 2回目は --force が無いと上書きしない
            with self.assertRaises(SystemExit):
                main(['--output', output])


if __name__ == '__main__':
    unittest.main()
