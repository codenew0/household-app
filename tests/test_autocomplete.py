"""入力候補の並び順と、表記ゆれを無視した照合のテスト。"""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from ui.autocomplete import match_key, rank_candidates

SOURCE = ['オーケー', 'イオン', 'セブンイレブン', '業務スーパー', 'ライフ', 'Amazon', 'イオンモール']


class AutocompleteTests(unittest.TestCase):
    def test_match_key_ignores_kana_width_and_case(self):
        self.assertEqual(match_key('おーけー'), match_key('オーケー'))
        self.assertEqual(match_key('ｵｰｹｰ'), match_key('オーケー'))
        self.assertEqual(match_key('AMAZON'), match_key('amazon'))
        self.assertEqual(match_key('イオン モール'), match_key('イオンモール'))

    def test_prefix_first_then_contains_in_source_order(self):
        self.assertEqual(rank_candidates('い', SOURCE), ['イオン', 'イオンモール', 'セブンイレブン', 'ライフ'])
        self.assertEqual(rank_candidates('すーぱ', SOURCE), ['業務スーパー'])
        self.assertEqual(rank_candidates('ama', SOURCE), ['Amazon'])
        self.assertEqual(rank_candidates('', SOURCE), [])
        self.assertEqual(rank_candidates('x', SOURCE), [])

    def test_duplicates_and_limit(self):
        self.assertEqual(rank_candidates('お', ['オーケー', 'ｵｰｹｰ', 'おーけー']), ['オーケー'])
        self.assertEqual(len(rank_candidates('a', [f'a{i}' for i in range(30)], limit=10)), 10)

    def test_no_more_work_after_prefix_limit(self):
        def candidates():
            yield from ('ba', 'ca', 'a1', 'Ａ１', 'a2')
            self.fail('上限到達後に余分な候補を読みました')
        self.assertEqual(rank_candidates('a', candidates(), limit=2), ['a1', 'a2'])


if __name__ == '__main__':
    unittest.main()
