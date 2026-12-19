"""利用通知メールの読み取りテスト（実際のJCBメールと同じ書式。氏名は伏せている）。"""
import datetime
import email
import email.policy
import os
import sys
import unittest
from email.message import EmailMessage
from unittest.mock import patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from utils import mail_fetch
from utils.mail_fetch import MAIL_PRESETS, message_text, parse_usage_text

D = datetime.date

JCB_AT_USE = """ＴＥＳＴ　ＵＳＥＲ 様
カード名称　：　【ＯＳ】ＪＣＢ　ＣＡＲＤ　Ｗ

いつも【ＯＳ】ＪＣＢ　ＣＡＲＤ　Ｗをご利用いただきありがとうございます。
JCBカードのご利用がありましたのでご連絡します。

【ご利用日時(日本時間)】　2026/11/20 20:00
【ご利用金額】　5,000円
【ご利用先】　スイカ　ケイタイケツサイ

▼【ご利用先】について
　・国内の加盟店の場合、すべてカタカナ表示となります。（例：一休→イツキユウ）
　・加盟店から売上到着前の情報のため、利用明細に表示される利用先名称と異なる場合があります。

▼その他
　・Amazon（アマゾン）のご利用内容はカード会社では確認できません。
　　例）Amazonプライム年会費　5,900円　　→　アマゾン　5,900円
"""

JCB_POSTED = """ＴＥＳＴ　ＵＳＥＲ 様
カード名称　：　【ＯＳ】ＪＣＢ　ＣＡＲＤ　Ｗ

　◆ご利用１
　　【ご利用日】　2026/11/12
　　【ご利用金額】　 9,275円
　　【ご利用先】　シン・エナジ－

　◆ご利用２
　　【ご利用日】　2026/11/13
　　【ご利用金額】　 1,320円
　　【ご利用先】　アマゾン

　※本通知は、カードご利用時に通知していないものが対象です。
"""

SMBC_MONTHLY = """ＴＥＳＴ　ＵＳＥＲ 様
Ａｍａｚｏｎマスターをご利用いただきありがとうございます。
次回のお支払い金額のお知らせです。
Vpassアプリ・LINE・Webのいずれかで、ご利用明細をご確認ください。
"""


def rows(text):
    return [(r['date'], r['description'], r['amount'])
            for r in parse_usage_text(text, MAIL_PRESETS['JCBカード'], 'JCB')]


class MailParseTests(unittest.TestCase):
    def test_jcb_mail_at_use(self):
        self.assertEqual(rows(JCB_AT_USE), [(D(2026, 11, 20), 'スイカ ケイタイケツサイ', 5000)])

    def test_jcb_posted_mail_with_several_uses(self):
        self.assertEqual(rows(JCB_POSTED), [(D(2026, 11, 12), 'シン・エナジ-', 9275),
                                            (D(2026, 11, 13), 'アマゾン', 1320)])

    def test_mail_without_usage_reads_nothing(self):
        self.assertEqual(rows(SMBC_MONTHLY), [])

    def test_colon_style_still_supported(self):
        text = 'ご利用日時：2026/04/05 12:34\nご利用先：ＯＫストア\nご利用金額：3,245円'
        self.assertEqual(rows(text), [(D(2026, 4, 5), 'OKストア', 3245)])

    def test_fetch_through_imap_reads_jcb_mails(self):
        messages = []
        for subject, body in (('JCBカード／ショッピングご利用のお知らせ', JCB_AT_USE),
                              ('（売上到着分）JCBカード/ショッピングご利用のお知らせ', JCB_POSTED),
                              ('キャンペーンのお知らせ', 'ご案内です')):
            message = EmailMessage()
            message['Subject'] = subject
            message.set_content(body, charset='utf-8')
            messages.append(message.as_bytes())

        class FakeIMAP:
            def __init__(self, *args, **kwargs):
                pass

            def login(self, user, password):
                pass

            def select(self, *args, **kwargs):
                return 'OK', [b'3']

            def search(self, charset, *criteria):
                FakeIMAP.criteria = criteria
                return 'OK', [b'1 2 3']

            def fetch(self, message_id, parts):
                return 'OK', [(b'', messages[int(message_id) - 1])]

            def logout(self):
                pass

        settings = {**mail_fetch.DEFAULT_SETTINGS, 'user': 'test@example.com'}
        with patch.object(mail_fetch.imaplib, 'IMAP4_SSL', FakeIMAP):
            found, checked, unreadable = mail_fetch.fetch_usage(settings, 'pw', D(2026, 11, 1))
        self.assertEqual(checked, 3)
        self.assertEqual([(r['date'], r['amount']) for r in found],
                         [(D(2026, 11, 20), 5000), (D(2026, 11, 12), 9275), (D(2026, 11, 13), 1320)])
        self.assertEqual(unreadable, ['キャンペーンのお知らせ'])
        self.assertIn('"mail@qa.jcb.co.jp"', FakeIMAP.criteria)
        self.assertIn('01-Nov-2026', FakeIMAP.criteria)


if __name__ == '__main__':
    unittest.main()
