import os
import sys
import unittest
from unittest.mock import patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from utils.receipt_parser import amount, choose_name, parse_layout, recognize_products


def line(text, x, y, width=100):
    return {'text': text, 'words': [dict(text=text, x=x, y=y, width=width, height=30)]}


class ReceiptParserTests(unittest.TestCase):
    @patch('utils.receipt_parser._refine_preprocessed')
    @patch('utils.receipt_ocr.recognize_layout')
    def test_price_only_ocr_requests_missing_prices_only(self, recognize, contrast):
        layout = {'width': 1000, 'height': 800, 'lines': [
            line('トマト', 50, 100), line('198軽', 780, 100),
            line('菜箸33cm', 50, 140, 260)]}
        recognize.side_effect = [layout, {'regions': []}, {'regions': [{'lines': [line('330', 780, 140)]}]}]
        items = recognize_products('test.jpg')['items']
        self.assertEqual([item['amount'] for item in items], [198, 330])
        crops = recognize.call_args_list[2].args[1]
        self.assertEqual(len(crops), 1)
        self.assertEqual(crops[0]['y'], items[1]['bounds']['y'])
        self.assertEqual(crops[0]['language'], 'en')
        contrast.assert_called_once()

    @patch('utils.receipt_parser._refine_preprocessed')
    @patch('utils.receipt_ocr.recognize_layout')
    def test_skip_price_ocr_when_already_recognized_but_keep_conflicting_candidates(self, recognize, contrast):
        layout = {'width': 1000, 'height': 800, 'lines': [line('トマト', 50, 100), line('198軽', 780, 100)]}
        recognize.side_effect = [layout, {'regions': [{'lines': [line('トマト', 50, 100), line('199', 780, 100)]}]}]
        product = recognize_products('test.jpg')['items'][0]
        self.assertEqual(recognize.call_count, 2)
        self.assertIn('198 / 199', product['note'])
        contrast.assert_called_once()

    def test_product_containing_kei_does_not_end_product_list(self):
        products = [('パン', 120), ('体温計', 880), ('計量スプーン', 110), ('牛乳', 200)]
        for summary in ('合 計', '合 言 十', '計', '小計'):
            with self.subTest(summary=summary):
                rows = products + [(summary, 1310), ('カード', 1310)]
                layout = {'width': 1000, 'height': 800, 'lines': []}
                for index, (name, price) in enumerate(rows):
                    y = 50 + index * 45
                    layout['lines'].extend([line(name, 50, y), line(str(price), 780, y)])
                parsed = parse_layout(layout)
                self.assertEqual([(row['name'], row['amount']) for row in parsed['items']], products)

    def test_separate_columns_and_scrambled_order(self):
        layout = {'width': 1000, 'height': 800, 'lines': [
            line('119軽', 780, 143), line('108軽', 780, 100),
            line('牛乳400ml', 50, 100, 200), line('アイス', 50, 140),
            line('合計', 50, 200), line('227', 780, 203),
            line('ポイント残高', 50, 240), line('171P', 780, 244)]}
        result = parse_layout(layout)
        self.assertEqual([(i['name'], i['amount']) for i in result['items']],
                         [('牛乳400ml', 108), ('アイス', 119)])

    def test_missing_price_not_confused_with_product_size(self):
        layout = {'width': 1000, 'height': 800, 'lines': [
            line('トマト', 50, 100), line('198軽', 780, 100),
            line('菜箸33cm', 50, 140, 260)]}
        result = parse_layout(layout)
        self.assertEqual(result['items'][1]['name'], '菜箸33cm')
        self.assertIsNone(result['items'][1]['amount'])

    def test_amount_suffixes_and_ocr_digit_spacing(self):
        self.assertEqual(amount('1 1 9 軽'), 119)
        self.assertEqual(amount('￥ 1,187'), 1187)
        self.assertIsNone(amount('171P'))
        self.assertIsNone(amount('400ml'))

    def test_no_guessed_price_when_only_header(self):
        result = parse_layout({'width': 1000, 'height': 800, 'lines': [line('2020年4月24日', 100, 10)]})
        self.assertEqual(result['items'], [])


class StretchedNameChoiceTests(unittest.TestCase):
    def test_agreeing_clear_reads_are_not_replaced_by_a_broken_stretched_read(self):
        item = {'name': '牛乳', 'first_name': '牛乳'}
        self.assertEqual(choose_name(item, '牛 し'), ('牛乳', '牛 し'))
        self.assertEqual(choose_name({'name': '鶏むね肉', 'first_name': '鶏むね肉'}, '鳥む、オ2肉')[0], '鶏むね肉')

    def test_stretched_read_is_used_when_it_is_cleaner(self):
        # 感熱紙の細い文字: 元の読み取りが崩れていれば引き伸ばした方を採用する
        self.assertEqual(choose_name({'name': 'ﾌﾞ・ﾀ、ﾆｸ', 'first_name': 'ﾌﾞ・ﾀ、ﾆｸ'}, 'ﾌﾞﾀﾆｸ')[0], 'ﾌﾞﾀﾆｸ')
        # 2回の読み取りが食い違うときは、同程度なら引き伸ばした方
        self.assertEqual(choose_name({'name': 'ﾄﾘﾑﾈ', 'first_name': 'ﾄﾘﾈ'}, 'ﾄﾘﾓﾓ')[0], 'ﾄﾘﾓﾓ')


if __name__ == '__main__':
    unittest.main()
