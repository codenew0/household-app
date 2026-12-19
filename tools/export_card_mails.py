"""カードの利用通知メールをIMAPでまとめて読み、利用明細をCSVに書き出す（照合用）。

使い方（パスワードは画面に表示されない入力欄に、ご自身で入力します）:
    python tools/export_card_mails.py --user あなた@gmail.com --since 2018-04-01

- Gmailは「アプリパスワード」が必要です（Googleアカウントの2段階認証→アプリパスワード）。
- 対象: JCBカード・JCBデビットの「ご利用のお知らせ」「（売上到着分）…」（mail@qa.jcb.co.jp）
- メールは読み取り専用で開くため、既読にはなりません。
- 出力: household_json/mail_import/card_mails_YYYYMMDD.csv（日付・利用先・金額・カード名・件名・受信日時）
"""
import argparse
import csv
import datetime
import email
import email.policy
import getpass
import imaplib
import os
import re
import sys
import unicodedata

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from utils.mail_fetch import MAIL_PRESETS, message_text, parse_usage_text  # noqa: E402

SENDER = 'mail@qa.jcb.co.jp'
_MONTHS = ('Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec')


def all_mail_folder(client):
    """Gmailの「すべてのメール」（言語により名前が違う）を \All 属性で探す。"""
    status, folders = client.list()
    for line in folders or []:
        text = line.decode('utf-8', errors='replace')
        if '\All' in text:
            return text.rsplit(' "/" ', 1)[-1].strip()
    return 'INBOX'


def card_name(text):
    match = re.search(r'カード名称\s*[:：]\s*(.+)', unicodedata.normalize('NFKC', text))
    return ' '.join(match.group(1).split()) if match else ''


def main(argv=None):
    parser = argparse.ArgumentParser(description='カードの利用通知メールをCSVに書き出す')
    parser.add_argument('--user', required=True, help='Gmailのメールアドレス')
    parser.add_argument('--since', default='2018-04-01', help='この日以降のメール（YYYY-MM-DD）')
    parser.add_argument('--host', default='imap.gmail.com')
    parser.add_argument('--folder', default=None,
                        help='検索するフォルダ（既定: Gmailの「すべてのメール」。アーカイブ済みも含む）')
    parser.add_argument('--output', default=None)
    args = parser.parse_args(argv)
    since = datetime.date.fromisoformat(args.since)
    output = args.output or os.path.join(JSON_DIR, 'mail_import',
                                         f'card_mails_{datetime.date.today():%Y%m%d}.csv')
    os.makedirs(os.path.dirname(output), exist_ok=True)

    password = getpass.getpass('アプリパスワード（入力は表示されません）: ')
    client = imaplib.IMAP4_SSL(args.host, 993, timeout=60)
    try:
        client.login(args.user, password)
    except imaplib.IMAP4.error:
        print('ログインできませんでした。メールアドレスとアプリパスワードを確認してください。')
        return 1
    finally:
        password = None
    try:
        folder = f'"{args.folder}"' if args.folder else all_mail_folder(client)
        status, _ = client.select(folder, readonly=True)
        if status != 'OK':
            folder = 'INBOX'
            client.select(folder, readonly=True)
        print(f'フォルダ: {folder}')
        criteria = ['SINCE', f'{since.day:02d}-{_MONTHS[since.month - 1]}-{since.year}', 'FROM', f'"{SENDER}"']
        status, found = client.search(None, *criteria)
        ids = found[0].split() if status == 'OK' else []
        print(f'{len(ids)}通のメールを読みます…')
        labels = MAIL_PRESETS['JCBカード']
        rows, skipped = [], []
        for number, message_id in enumerate(ids, 1):
            status, data = client.fetch(message_id, '(BODY.PEEK[])')
            if status != 'OK' or not data or not isinstance(data[0], tuple):
                continue
            message = email.message_from_bytes(data[0][1], policy=email.policy.default)
            subject = str(message.get('subject', ''))
            received = message.get('date', '')
            text = message_text(message)
            usage = parse_usage_text(text, labels, 'JCB') if 'ご利用のお知らせ' in subject else []
            if not usage:
                skipped.append(subject)
            for row in usage:
                rows.append([row['date'].isoformat(), row['description'], row['amount'],
                             card_name(text), subject, received])
            if number % 50 == 0:
                print(f'  {number}/{len(ids)}通')
    finally:
        try:
            client.logout()
        except (OSError, imaplib.IMAP4.error):
            pass
    with open(output, 'w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.writer(stream)
        writer.writerow(['利用日', '利用先', '金額', 'カード', '件名', '受信日時'])
        writer.writerows(sorted(rows))
    print(f'利用明細 {len(rows)}件を書き出しました: {output}')
    print(f'利用明細が無いメール（お知らせ等）: {len(skipped)}通')
    return 0


if __name__ == '__main__':
    sys.exit(main())
