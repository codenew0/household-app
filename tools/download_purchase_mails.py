"""購入・支払い関係のメールを、照合用にこのPCへ保存する（読み取り専用・既読にしない）。

使い方（パスワードはご自身で入力。画面に表示されません）:
    python tools/download_purchase_mails.py --user あなた@gmail.com --since 2018-04-01

- 保存先: household_json/mail_import/cache/<UID>.eml と index.csv（受信日時・差出人・件名）
- 途中で止まっても、もう一度実行すれば保存済みのメールは飛ばして続きから保存します。
- 対象: 件名・本文に「注文」「領収」「決済」「お支払い」「購入」「請求」などを含むメール
  （プロモーション・ソーシャルのタブ、JCBの利用通知（取得済み）は除く）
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

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from tools.export_card_mails import all_mail_folder  # noqa: E402

BATCH = 40
HEADER_BATCH = 200
MAX_SIZE = 3 * 1024 * 1024  # 添付ファイル付きの大きいメールは取得しない
# 購入と関係ない大量のメール（差出人の一部・件名の一部）
SKIP_SENDERS = ('rakuten-sec.co.jp', 'jaist', 'trip.com', 'linkedin', 'note.com', 'qiita', 'connpass')
SKIP_SUBJECTS = ('価格アラート', 'セール', 'キャンペーン', 'ニュースレター', 'メールマガジン', 'メルマガ', '市況')
KEYWORDS = ('注文', '領収', '決済', 'お支払', '支払い完了', 'ご購入', '購入', '請求', 'ご利用金額', 'ご利用明細',
            'receipt', 'order', 'invoice', 'payment')


def filter_by_header(client, uids):
    """差出人・件名・サイズだけを先に取得し、購入と関係ないメールを除く。"""
    keep = []
    for start in range(0, len(uids), HEADER_BATCH):
        chunk = uids[start:start + HEADER_BATCH]
        status, data = client.uid('FETCH', ','.join(chunk), '(UID RFC822.SIZE BODY.PEEK[HEADER.FIELDS (FROM SUBJECT)])')
        if status != 'OK':
            continue
        for part in data:
            if not isinstance(part, tuple):
                continue
            uid = re.search(rb'UID (\d+)', part[0])
            size = re.search(rb'RFC822.SIZE (\d+)', part[0])
            if not uid:
                continue
            header = email.message_from_bytes(part[1], policy=email.policy.default)
            sender = str(header.get('from', '')).lower()
            subject = str(header.get('subject', ''))
            if size and int(size.group(1)) > MAX_SIZE:
                continue
            if any(word in sender for word in SKIP_SENDERS) or any(word in subject for word in SKIP_SUBJECTS):
                continue
            keep.append(uid.group(1).decode())
        print(f'  件名の確認 {min(start + HEADER_BATCH, len(uids))}/{len(uids)}通')
    return keep


def main(argv=None):
    parser = argparse.ArgumentParser(description='購入・支払い関係のメールを保存する')
    parser.add_argument('--user', required=True)
    parser.add_argument('--since', default='2018-04-01')
    parser.add_argument('--output', default=os.path.join(JSON_DIR, 'mail_import', 'cache'))
    args = parser.parse_args(argv)
    since = datetime.date.fromisoformat(args.since)
    os.makedirs(args.output, exist_ok=True)
    query = (f'after:{since:%Y/%m/%d} -from:mail@qa.jcb.co.jp -from:jaist.ac.jp -from:me '
             '-category:promotions -category:social '
             '(' + ' OR '.join(KEYWORDS) + ')')

    password = getpass.getpass('アプリパスワード（入力は表示されません）: ')
    client = imaplib.IMAP4_SSL('imap.gmail.com', 993, timeout=120)
    try:
        client.login(args.user, password)
    except imaplib.IMAP4.error:
        print('ログインできませんでした。メールアドレスとアプリパスワードを確認してください。')
        return 1
    finally:
        password = None
    index_path = os.path.join(args.output, 'index.csv')
    known = set()
    if os.path.exists(index_path):
        with open(index_path, encoding='utf-8-sig', newline='') as stream:
            known = {row['uid'] for row in csv.DictReader(stream)}
    try:
        folder = all_mail_folder(client)
        client.select(folder, readonly=True)
        client.literal = query.encode('utf-8')  # Gmailの検索式（日本語を含む）
        status, found = client.uid('SEARCH', 'CHARSET', 'UTF-8', 'X-GM-RAW')
        uids = [uid.decode() for uid in found[0].split()] if status == 'OK' else []
        todo = [uid for uid in uids if uid not in known]
        print(f'対象 {len(uids)}通（保存済み {len(uids) - len(todo)}通・未保存 {len(todo)}通）')
        todo = filter_by_header(client, todo)
        print(f'差出人・件名・サイズで絞り込み → 本文を取得するのは {len(todo)}通')
        new_file = not os.path.exists(index_path)
        with open(index_path, 'a', encoding='utf-8-sig' if new_file else 'utf-8', newline='') as stream:
            writer = csv.writer(stream)
            if new_file:
                writer.writerow(['uid', 'date', 'from', 'subject'])
            # 1通ずつだと通信の往復で遅いため、まとめて取得する
            done = 0
            for start in range(0, len(todo), BATCH):
                chunk = todo[start:start + BATCH]
                status, data = client.uid('FETCH', ','.join(chunk), '(UID BODY.PEEK[])')
                if status != 'OK':
                    continue
                for part in data:
                    if not isinstance(part, tuple):
                        continue
                    match = re.search(rb'UID (\d+)', part[0])
                    if not match:
                        continue
                    uid, raw = match.group(1).decode(), part[1]
                    with open(os.path.join(args.output, f'{uid}.eml'), 'wb') as mail_file:
                        mail_file.write(raw)
                    message = email.message_from_bytes(raw, policy=email.policy.default)
                    writer.writerow([uid, str(message.get('date', '')), str(message.get('from', '')),
                                     str(message.get('subject', ''))])
                    done += 1
                stream.flush()
                print(f'  {done}/{len(todo)}通')
    finally:
        try:
            client.logout()
        except (OSError, imaplib.IMAP4.error):
            pass
    print(f'保存しました: {args.output}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
