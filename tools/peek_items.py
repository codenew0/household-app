"""保存したメールの本文の先頭部分（空行を除く）を短く表示する（商品名の位置の確認用）。

使い方: python tools/peek_items.py <差出人の一部> <件名の一部> [件数] [行数]
"""
import csv
import email
import email.policy
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from tools.extract_purchase_mails import lines_of  # noqa: E402

CACHE = os.path.join(JSON_DIR, 'mail_import', 'cache')


def main(sender, subject, count=1, limit=40):
    with open(os.path.join(CACHE, 'index.csv'), encoding='utf-8-sig', newline='') as stream:
        rows = [r for r in csv.DictReader(stream) if sender in r['from'].lower() and subject in r['subject']]
    for row in rows[:int(count)]:
        with open(os.path.join(CACHE, f"{row['uid']}.eml"), 'rb') as stream:
            message = email.message_from_bytes(stream.read(), policy=email.policy.default)
        lines = [line[:70] for line in lines_of(message) if line and not line.startswith('http')]
        print(f"==== {row['subject'][:40]}")
        print(' | '.join(lines[:int(limit)]))


if __name__ == '__main__':
    main(*sys.argv[1:])
