"""支払先リスト・締め日・利用明細の読み取りと照合のテスト。"""
import datetime
import os
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from models.data_manager import DataManager
from models.statements import (parse_smbc_csv, parse_profile_csv, PRESET_PROFILES, reconcile,
                               parse_date, parse_money)
from models.transactions import validate

D = datetime.date


class MasterDataTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.manager = self._fresh()

    def _fresh(self):
        manager = DataManager(json_dir=self.directory.name)
        manager.load_settings()
        manager.load_data()
        return manager

    def test_partner_list_per_category_with_default_method(self):
        self.manager.set_partner_entries('食料品', [{'name': 'オーケー', 'method': 'PayPay'},
                                                 {'name': 'ライフ', 'method': ''}])
        manager = self._fresh()
        self.assertEqual(manager.partner_choices('食料品'), ['オーケー', 'ライフ'])
        self.assertEqual(manager.partner_choices('外食'), [])
        self.assertEqual(manager.default_method('オーケー', '食料品'), 'PayPay')
        self.assertEqual(manager.default_method('ｵｰｹｰ'), 'PayPay')  # 半角でも同じ支払先
        self.assertEqual(manager.default_method('ライフ'), '')
        with self.assertRaises(ValueError):
            manager.set_partner_entries('食料品', [{'name': 'A'}, {'name': 'Ａ'}])
        with self.assertRaises(ValueError):
            manager.set_partner_entries('食料品', [{'name': 'A', 'method': '未登録の方法'}])

    def test_partner_history_excludes_registered(self):
        self.manager.apply_transaction_changes({
            '2026-5-1-3': [validate(['オーケー', '100', '']), validate(['ライフ', '200', ''])],
            '2026-5-2-3': [validate(['オーケー', '300', ''])]})
        self.assertEqual(self.manager.partner_history('食料品'), [('オーケー', 2), ('ライフ', 1)])
        self.manager.set_partner_entries('食料品', [{'name': 'オーケー', 'method': ''}])
        self.assertEqual(self.manager.partner_history('食料品'), [('ライフ', 1)])

    def test_category_rename_and_removal_keep_lists_consistent(self):
        self.manager.add_custom_column('趣味')
        self.manager.set_partner_entries('趣味', [{'name': '画材店', 'method': ''}])
        self.manager.edit_custom_column('趣味', 'ホビー')
        self.assertEqual(self.manager.partner_choices('ホビー'), ['画材店'])
        self.manager.remove_custom_column('ホビー')
        self.assertNotIn('ホビー', self.manager.partner_lists)

    def test_removing_payment_method_clears_links(self):
        self.manager.set_partner_entries('食料品', [{'name': 'オーケー', 'method': 'PayPay'}])
        self.manager.set_payment_rule('PayPay', 31, 27, 1)
        self.manager.remove_payment_method('PayPay')
        self.assertEqual(self.manager.default_method('オーケー'), '')
        self.assertNotIn('PayPay', self.manager.payment_method_rules)

    def test_payment_date_rules(self):
        self.manager.set_payment_rule('クレジットカード', 15, 10, 1)   # 15日締め翌月10日
        self.assertEqual(self.manager.payment_date('クレジットカード', D(2026, 4, 15)), D(2026, 5, 10))
        self.assertEqual(self.manager.payment_date('クレジットカード', D(2026, 4, 16)), D(2026, 6, 10))
        self.manager.set_payment_rule('クレジットカード', 31, 31, 1)   # 末日締め翌月末日
        self.assertEqual(self.manager.payment_date('クレジットカード', D(2026, 1, 31)), D(2026, 2, 28))
        self.manager.set_payment_rule('クレジットカード', 31, 4, 2)    # 末日締め翌々月4日
        self.assertEqual(self.manager.payment_date('クレジットカード', D(2026, 12, 20)), D(2027, 2, 4))
        self.assertIsNone(self.manager.payment_date('現金', D(2026, 4, 1)))
        with self.assertRaises(ValueError):
            self.manager.set_payment_rule('クレジットカード', 0, 10, 1)

    def test_billing_summary_groups_by_payment_date(self):
        self.manager.set_payment_rule('クレジットカード', 15, 10, 1)
        self.manager.apply_transaction_changes({
            '2026-4-10-2': [validate(['駅', '1000', '', '', 'クレジットカード'])],
            '2026-4-15-3': [validate(['店', '2000', '', '500', 'クレジットカード', '未確定'])],
            '2026-4-20-3': [validate(['店', '3000', '', '', 'クレジットカード']),
                            validate(['店', '999', '', '', '現金'])]})
        groups = self.manager.billing_summary('クレジットカード', D(2026, 5, 1), D(2026, 6, 30))
        self.assertEqual([(g['date'], g['total'], g['pending']) for g in groups],
                         [(D(2026, 5, 10), 2500, 1), (D(2026, 6, 10), 3000, 0)])
        self.manager.set_billing_actual('クレジットカード', D(2026, 5, 10), 2600)
        self.assertEqual(self._fresh().billing_summary('クレジットカード', D(2026, 5, 1), D(2026, 5, 31))[0]['actual'], 2600)

    def test_old_restore_point_without_new_settings_still_restores(self):
        self.manager.set_partner_entries('食料品', [{'name': 'オーケー', 'method': ''}])
        point = self.manager.snapshot('test')
        import json
        with open(point, encoding='utf-8') as stream:
            state = json.load(stream)
        for name in self.manager.OPTIONAL_SETTINGS:
            state['settings'].pop(name)
        with open(point, 'w', encoding='utf-8') as stream:
            json.dump(state, stream)
        self.manager.restore_snapshot(point)
        self.assertEqual(self.manager.partner_lists, {})

    def test_learned_aliases_persist(self):
        self.assertTrue(self.manager.learn_item_alias('ブタニク', '豚肉'))
        self.assertTrue(self.manager.learn_statement_alias('ＯＫストア', 'オーケー', '食料品', 'PayPay'))
        self.manager.save_settings()
        manager = self._fresh()
        self.assertEqual(manager.item_aliases['ブタニク'], '豚肉')
        self.assertEqual(manager.statement_alias('OKストア')['partner'], 'オーケー')


SMBC_CSV = """山田 太郎　様,4980-00**-****-****,三井住友カード
2026/04/03,ＡＭＡＺＯＮ．ＣＯ．ＪＰ,1980,１,１,1980,
2026/04/05,ＯＫストア　川崎店,3245,１,１,3245,
2026/04/07,ＮＥＴＦＬＩＸ．ＣＯＭ,1490,１,１,1490,
,,,,,6715,
"""

PAYPAY_CSV = """取引日,出金金額（円）,入金金額（円）,海外出金金額,通貨,変換レート,利用国,取引内容,取引先,取引方法,支払い区分,利用者,取引番号
2026/04/05 12:30:01,"1,234",-,-,-,-,-,支払い,オーケー,PayPay残高,-,本人,1
2026/04/06 09:00:00,-,"5,000",-,-,-,-,チャージ,銀行,-,-,本人,2
"""


class StatementTests(unittest.TestCase):
    def test_parse_helpers(self):
        self.assertEqual(parse_date('2026年4月5日'), D(2026, 4, 5))
        self.assertEqual(parse_date('26/04/05'), D(2026, 4, 5))
        self.assertIsNone(parse_date('4980-00**-****'))
        self.assertEqual(parse_money('¥1,234円'), 1234)
        self.assertEqual(parse_money('（500）'), -500)
        self.assertIsNone(parse_money('-'))

    def test_smbc_csv(self):
        rows = parse_smbc_csv(SMBC_CSV)
        self.assertEqual([(r['date'], r['description'], r['amount']) for r in rows], [
            (D(2026, 4, 3), 'AMAZON.CO.JP', 1980), (D(2026, 4, 5), 'OKストア 川崎店', 3245),
            (D(2026, 4, 7), 'NETFLIX.COM', 1490)])

    def test_paypay_preset_and_numbered_profile(self):
        rows = parse_profile_csv(PAYPAY_CSV, PRESET_PROFILES['PayPay'], 'PayPay')
        self.assertEqual([(r['date'], r['description'], r['amount']) for r in rows],
                         [(D(2026, 4, 5), 'オーケー', 1234)])  # チャージ（入金）は対象外
        rows = parse_profile_csv('日付,店,金額\n2026-04-01,パン屋,450\n', {'date': 1, 'description': 2, 'amount': 3}, 'X')
        self.assertEqual(rows[0]['amount'], 450)
        with self.assertRaises(ValueError):
            parse_profile_csv('a,b\n1,2\n', PRESET_PROFILES['PayPay'], 'PayPay')

    def test_reconcile(self):
        statement = parse_smbc_csv(SMBC_CSV)
        entries = [
            {'date': D(2026, 4, 2), 'amount': 1980, 'method': 'クレジットカード', 'id': 'amazon'},   # 1日ずれ
            {'date': D(2026, 4, 5), 'amount': 3245, 'method': '', 'id': 'ok-blank'},             # 支払方法が空欄
            {'date': D(2026, 4, 20), 'amount': 500, 'method': 'クレジットカード', 'id': 'extra-out'},  # 期間外
            {'date': D(2026, 4, 6), 'amount': 800, 'method': 'クレジットカード', 'id': 'extra'},
            {'date': D(2026, 4, 1), 'amount': 1490, 'method': 'クレジットカード', 'id': 'far'},     # 6日ずれ
        ]
        matched, missing, extra = reconcile(statement, entries, tolerance_days=3)
        self.assertEqual({(m[0]['description'], m[1]['id']) for m in matched},
                         {('AMAZON.CO.JP', 'amazon'), ('OKストア 川崎店', 'ok-blank')})
        self.assertEqual([row['description'] for row in missing], ['NETFLIX.COM'])
        # 4/1 の明細は利用明細の期間（4/3〜4/7）より前なので、前回分として扱い一覧に出さない
        self.assertEqual([entry['id'] for entry in extra], ['extra'])

    def test_reconcile_prefers_same_method_and_nearest_date(self):
        statement = [{'date': D(2026, 4, 5), 'description': 'A', 'amount': 100, 'source': 's'}]
        entries = [{'date': D(2026, 4, 5), 'amount': 100, 'method': '', 'id': 'blank'},
                   {'date': D(2026, 4, 7), 'amount': 100, 'method': 'card', 'id': 'far-card'},
                   {'date': D(2026, 4, 6), 'amount': 100, 'method': 'card', 'id': 'near-card'}]
        matched, _, _ = reconcile(statement, entries)
        self.assertEqual(matched[0][1]['id'], 'near-card')

    def test_reconcile_keeps_later_match_available(self):
        statement = [{'date': D(2026, 12, day), 'amount': 100} for day in (6, 4)]
        entries = [{'date': D(2026, 12, day), 'amount': 100, 'method': 'card'} for day in (5, 2)]
        for method in ('card', ''):
            with self.subTest(method=method):
                entries[1]['method'] = method
                matched, missing, extra = reconcile(statement, entries, tolerance_days=2)
                self.assertEqual([(row['date'].day, entry['date'].day) for row, entry in matched],
                                 [(4, 2), (6, 5)])
                self.assertEqual((missing, extra), ([], []))

    def test_reconcile_prefers_exact_date_when_only_one_entry_is_available(self):
        statement = [{'date': D(2026, 12, day), 'amount': 100} for day in (4, 6)]
        entry = {'date': D(2026, 12, 6), 'amount': 100, 'method': 'card'}
        self.assertEqual(reconcile(statement, [entry], tolerance_days=2),
                         ([(statement[1], entry)], [statement[0]], []))

    def test_reconcile_identical_rows_keep_distinct_entries(self):
        statement = [{'date': D(2026, 12, 4), 'amount': 100} for _ in range(2)]
        entries = [dict(row, method='card') for row in statement]
        matched, missing, extra = reconcile(statement, entries, tolerance_days=0)
        self.assertEqual((missing, extra), ([], []))
        self.assertEqual(len(matched), 2)
        for i, (row, entry) in enumerate(matched):
            self.assertIs(row, statement[i])
            self.assertIs(entry, entries[i])

    def test_recurring_amount_compares_only_overlapping_windows(self):
        from models.statements import _match_amount
        rows = [dict(date=D(2026, month, 1), amount=100) for month in range(1, 13)]
        entries = [dict(row, method='カード') for row in rows]
        candidates = {}
        with patch('models.statements._match_amount', wraps=_match_amount) as match:
            matched, missing, extra = reconcile(rows, entries, candidates=candidates)
        self.assertEqual((missing, extra), ([], []))
        self.assertEqual(len(matched), len(rows))
        self.assertEqual(sum(len(r) * len(e) for (r, e, _), _kw in match.call_args_list), len(rows))
        self.assertEqual([candidates[id(row)] for row in rows], [[entry] for entry in entries])


if __name__ == '__main__':
    unittest.main()
