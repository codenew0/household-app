"""レシートの品名整形・合計・日付・店名の読み取りのテスト。"""
import datetime
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from utils.receipt_text import (clean_item_name, detect_date, detect_store, detect_total, is_discount_line,
                                item_key, memo_from_items)

LINES = ['オーケー 川崎店', 'TEL 044-123-4567', '2026年11月28日(土) 18:32', 'ﾌﾞﾀﾆｸ 450g  111',
         '小計 ¥2,340', '(内消費税等 ¥173)', '合計 ¥2,340', 'お預り ¥3,000', 'お釣 ¥660']


class ReceiptTextTests(unittest.TestCase):
    def test_clean_item_names(self):
        for raw, expected in (('ﾌﾞﾀﾆｸ 450g 111ｴﾝ', '豚肉'), ('*ｷﾞｭｳﾆｭｳ 1000ml 198', '牛乳'),
                              ('4901234567890 ﾀﾏｺﾞ 10ｺ入 238軽', '卵'), ('ｶｯﾌﾟﾇｰﾄﾞﾙ x2 @158', 'カップヌードル'),
                              ('ｷｬﾍﾞﾂ 1玉 ¥198', 'キャベツ'), ('軽 ﾅｯﾄｳ 3P 98', '納豆'), ('ﾄﾘﾑﾈ 2ﾊﾟｯｸ', '鶏むね肉')):
            self.assertEqual(clean_item_name(raw), expected, raw)

    def test_learned_alias_applies_regardless_of_weight_and_price(self):
        aliases = {item_key('ﾌﾞﾀﾆｸ 450g 111ｴﾝ'): '豚こま切れ'}
        self.assertEqual(clean_item_name('ﾌﾞﾀﾆｸ 300g 99ｴﾝ', aliases), '豚こま切れ')
        self.assertEqual(clean_item_name('ﾄﾘﾆｸ 300g', aliases), '鶏肉')

    def test_detect_total_date_store(self):
        self.assertEqual(detect_total(LINES), 2340)
        self.assertIsNone(detect_total(['小計 ¥2,340', '内消費税 ¥173']))
        self.assertEqual(detect_date(LINES, datetime.date(2026, 11, 29)), datetime.date(2026, 11, 28))
        self.assertIsNone(detect_date(['2030/01/01'], datetime.date(2026, 11, 29)))  # 未来の日付は無視
        self.assertEqual(detect_date(['26/11/03 10:00'], datetime.date(2026, 11, 29)), datetime.date(2026, 11, 3))
        self.assertEqual(detect_store(LINES), 'オーケー 川崎店')
        self.assertEqual(detect_store(LINES, ['オーケー', 'ライフ']), 'オーケー')
        self.assertEqual(detect_store(['TEL 03-1234-5678', 'ありがとうございました']), '')

    def test_discount_and_memo(self):
        self.assertTrue(is_discount_line('値引 -50'))
        self.assertFalse(is_discount_line('ﾌﾞﾀﾆｸ'))
        self.assertEqual(memo_from_items(['豚肉', '牛乳', '卵']), '豚肉、牛乳、卵')
        self.assertEqual(memo_from_items(['あいうえお'] * 20, limit=17), 'あいうえお、あいうえお、あいうえお ほか17点')


if __name__ == '__main__':
    unittest.main()


class AddressIsNotDateTests(unittest.TestCase):
    def test_two_digit_address_block_is_not_an_old_purchase_date(self):
        lines = ['横浜市西区北幸12-5-3', '2026/12/18 10:21']
        self.assertEqual(detect_date(lines, datetime.date(2026, 12, 19)), datetime.date(2026, 12, 18))
        self.assertEqual(detect_date(['26-12-18'], datetime.date(2026, 12, 19)), datetime.date(2026, 12, 18))


class TotalFromCashTests(unittest.TestCase):
    def test_total_comes_from_paid_minus_change_when_total_label_is_unread(self):
        lines = ['牛乳 238', '¥1, 274', 'お預り ¥2, 000', 'お釣り ¥726']
        self.assertEqual(detect_total(lines), 1274)

    def test_paid_and_change_on_the_next_line(self):
        self.assertEqual(detect_total(['お預り', '¥5,000', 'お釣', '¥1,200']), 3800)

    def test_total_label_still_wins_and_missing_change_gives_none(self):
        self.assertEqual(detect_total(['合計 ¥2,340', 'お預り ¥3,000', 'お釣 ¥600']), 2340)
        self.assertIsNone(detect_total(['お預り ¥3,000']))
