"""Amazon の発送・配達メールから、発送ごとの請求額と商品名を読み取る。

Amazon は発送ごとにカードへ請求するため、注文確認メールの注文合計とカードの利用額が合わないことがある。
  - 発送メール（「ご注文の発送」「発送されました」）: 注文番号・伝票番号・その発送の合計とカード支払額
  - 到着予定・配達・発送済みメール: 伝票番号や注文番号ごとの商品名（注文確認より長い名前のことが多い）
"""
import collections
import csv
import datetime
import email.utils
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from tools.extract_item_names import (CACHE, amazon_old_orders, amazon_order, clean_lines,  # noqa: E402
                                      html_lines, load)

JST = datetime.timezone(datetime.timedelta(hours=9))
ORDER = re.compile(r'(?<![\d-])(?:D0\d|\d{3})-\d{7}-\d{7}(?!\d)')  # 「ご注文250-…」のように文字に続く
TRACKING = re.compile(r'伝票番号\s*(?:は|:)?\s*\|?\s*(\d{10,14})')
CARD = re.compile(r'(?:クレジットカード|Amazon Mastercard|JCB|VISA|Visa|MasterCard)[^|¥]{0,40}?\s*:?\s*\|?\s*¥\s*([\d,]+)')
TOTAL = re.compile(r'(?:^|\| )(?:注文)?合計\s*:?\s*\|?\s*¥\s*([\d,]+)')
QUOTED = re.compile(r'「(.+?)」')
STOP = re.compile(r'^(この|配送|注文番号|お問い合わせ|Amazon|ご注文|お届け|直接|置き配|注文|配達|ご不明|\d+$|¥|数量|返品|商品の)')


def received(row):
    try:
        return email.utils.parsedate_to_datetime(row['date']).astimezone(JST).date()
    except (TypeError, ValueError):
        return None


def amount(pattern, text):
    match = pattern.search(text)
    return int(match.group(1).replace(',', '')) if match else 0


def items_after_order(lines):
    """「注文番号 X」の後に並ぶ商品名を {注文番号: [商品名]} で返す（到着予定・配達メール）。"""
    found = collections.defaultdict(list)
    for index, line in enumerate(lines):
        match = re.match(r'^注文番号\s*#?\s*:?\s*(' + ORDER.pattern + ')', line)
        if not match:
            continue
        for text in lines[index + 1:index + 12]:
            if STOP.search(text) or len(text) < 6 or ORDER.search(text) or text.endswith('様'):
                break
            found[match.group(1)].append(text)
    return found


def read_all():
    """返り値: (発送の一覧, 伝票番号→商品名, 注文番号→商品名)"""
    with open(os.path.join(CACHE, 'index.csv'), encoding='utf-8-sig', newline='') as stream:
        index = [r for r in csv.DictReader(stream) if '@amazon.co.jp' in r['from']]
    shipments, by_tracking, by_order = [], collections.defaultdict(list), collections.defaultdict(list)
    for row in index:
        sender, subject = row['from'], row['subject']
        if not any(s in sender for s in ('shipment-tracking', 'order-update', 'auto-confirm')):
            continue
        path = os.path.join(CACHE, f"{row['uid']}.eml")
        if not os.path.exists(path):
            continue
        message = load(row['uid'])
        lines = clean_lines(message)
        if len(lines) < 8:
            lines = html_lines(message)
        text = ' | '.join(lines)
        orders = list(dict.fromkeys(ORDER.findall(subject + ' ' + text)))
        tracking = TRACKING.search(text)
        quoted = [q for q in QUOTED.findall(subject) if len(q) > 3]
        if 'shipment-tracking' in sender and ('の発送' in text[:80] or '発送されました' in subject
                                              or '発送しました' in text or '発送確認' in text):
            total, card = amount(TOTAL, text), amount(CARD, text)
            if total or card:
                shipments.append({'date': received(row), 'orders': orders, 'tracking': tracking.group(1) if tracking else '',
                                  'total': total, 'card': card or total, 'uid': row['uid'], 'subject': subject})
        for order, names in items_after_order(lines).items():
            by_order[order] += names
            if tracking:
                by_tracking[tracking.group(1)] += names
        if 'auto-confirm' in sender and orders:
            # 注文確認: 古い形式は注文ごとの商品、新しい形式はタイトルの商品（最初の注文のもの）
            old = amazon_old_orders(message)
            for order in old:
                by_order[order['id']] += order['item'].split('、')
            if not old:
                title = amazon_order(message, subject)
                if title:
                    by_order[orders[0]].append(re.sub(r' 他\d+点$', '', title))
        elif quoted and len(orders) == 1:
            by_order[orders[0]] += quoted
            if tracking:
                by_tracking[tracking.group(1)] += quoted
    return shipments, by_tracking, by_order


def best_names(names):
    """同じ商品の短い名前（「…」で切れたもの）より長い名前を残す。"""
    names = [re.sub(r'\s*(\.\.\.|…)$', '', n).strip() for n in names if n.strip()]
    names = sorted(dict.fromkeys(names), key=len, reverse=True)
    kept = []
    for name in names:
        if not any(other.startswith(name[:12]) for other in kept):
            kept.append(name)
    return kept
