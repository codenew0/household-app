"""保存したメールの本文から、金額・日付を含む行だけを短く表示する（書式の確認用）。

使い方: python tools/peek_mails.py <差出人の一部> <件名の一部> [件数]
"""
import csv
import email
import email.policy
import os
import re
import sys
import unicodedata

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from utils.mail_fetch import message_text  # noqa: E402

CACHE = os.path.join(JSON_DIR, 'mail_import', 'cache')
INTEREST = re.compile(r'[¥￥]|円|合計|請求|支払|金額|注文日|ご注文日|お支払い方法|決済|total|amount|日時|利用日', re.I)


def main(sender, subject, count=2):
    with open(os.path.join(CACHE, 'index.csv'), encoding='utf-8-sig', newline='') as stream:
        rows = [row for row in csv.DictReader(stream)
                if sender in row['from'].lower() and subject in row['subject']]
    print(f'{len(rows)}通')
    for row in rows[:int(count)]:
        with open(os.path.join(CACHE, f"{row['uid']}.eml"), 'rb') as stream:
            message = email.message_from_bytes(stream.read(), policy=email.policy.default)
        print('----', row['date'], row['subject'][:50])
        lines = [' '.join(unicodedata.normalize('NFKC', line).split()) for line in message_text(message).splitlines()]
        shown = 0
        for line in lines:
            if line and INTEREST.search(line) and len(line) < 120:
                print('  ', line)
                shown += 1
                if shown >= 14:
                    break


if __name__ == '__main__':
    main(*sys.argv[1:])
