"""保存した購入・支払いメール（download_purchase_mails.py）から、支払い1件ごとの明細を読み取る。

使い方: python tools/extract_purchase_mails.py
出力:   household_json/mail_import/purchases.csv
        （日付・差出人の種類・支払先・分類・金額・支払方法・注文番号・件名・UID）

方針:
- 実際にお金が動いた通知だけを使う（残高・ポイント・ウォレットで払った購入は、チャージ時の通知で数える）
- Amazonは注文番号で1件にまとめ、キャンセルされた注文は除く
"""
import csv
import datetime
import email
import email.policy
import email.utils
import os
import re
import sys
import unicodedata

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from models.statements import parse_date  # noqa: E402
from utils.mail_fetch import message_text  # noqa: E402

CACHE = os.path.join(JSON_DIR, 'mail_import', 'cache')
OUTPUT = os.path.join(JSON_DIR, 'mail_import', 'purchases.csv')
YEN = re.compile(r'[¥￥\\]\s*(-?[\d,]+)|(-?[\d,]+)\s*\(?円')  # 「1,845(円)」「\5,050」も読む
AMAZON_ID = re.compile(r'D?\d{2,3}-\d{7}-\d{7}')


def lines_of(message):
    return [' '.join(unicodedata.normalize('NFKC', line).split()) for line in message_text(message).splitlines()]


def yen(text):
    match = YEN.search(text or '')
    if not match:
        return None
    value = (match.group(1) or match.group(2)).replace(',', '')
    try:
        return int(value)
    except ValueError:
        return None


def amount_after(lines, labels, last=False):
    """ラベルを含む行の金額（同じ行に無ければ次の空でない行）。"""
    found = None
    for index, line in enumerate(lines):
        if not any(label in line for label in labels):
            continue
        tail = line.split(next(label for label in labels if label in line), 1)[1]
        value = yen(tail)
        if value is None:
            following = next((l for l in lines[index + 1:index + 4] if l), '')
            value = yen(following)
        if value is not None:
            if not last:
                return value
            found = value
    return found


def value_after(lines, label):
    for index, line in enumerate(lines):
        if label in line:
            tail = line.split(label, 1)[1].strip(' :：')
            return tail or next((l for l in lines[index + 1:index + 3] if l), '')
    return ''


def date_from(lines, labels, fallback):
    for line in lines:
        if any(label in line for label in labels):
            date = parse_date(line)
            if date:
                return date
    return fallback


# (差出人の一部, 件名の一部, 種類) → 読み取り関数。上から順に最初に合ったものを使う。
def amazon_order(lines, subject, received):
    """支払い方法の各行（ポイント・ギフト券・カード）を読み、ポイント利用額と実際の支払方法を分ける。"""
    payments = {}
    for index, line in enumerate(lines):
        if line == '支払い方法' or line.startswith('支払い方法'):
            for following in lines[index + 1:index + 8]:
                if ':' not in following or yen(following) is None:
                    break
                name, value = following.rsplit(':', 1)
                payments[name.strip()] = payments.get(name.strip(), 0) + (yen(value) or 0)
            break
    points = sum(v for k, v in payments.items() if 'ポイント' in k)
    money = [k for k in payments if 'ポイント' not in k]
    return dict(partner='Amazon', category='通販', amount=amount_after(lines, ['注文合計'], last=True), points=points,
                date=date_from(lines, ['注文日'], received), method='・'.join(money) or '・'.join(payments),
                id=(AMAZON_ID.search(subject) or AMAZON_ID.search(' '.join(lines)) or [''])[0])


def amazon_digital(lines, subject, received):
    return dict(partner='Amazon（デジタル）', category='通販', amount=amount_after(lines, ['注文合計'], last=True),
                date=received, method='', id=(AMAZON_ID.search(subject) or AMAZON_ID.search(' '.join(lines)) or [''])[0])


def apple(lines, subject, received):
    amount = amount_after(lines, ['合計'])
    category = 'サブスク' if amount is not None and amount <= 500 else 'ゲーム関連'
    if '渋谷' in subject or 'Store' in subject:
        category = '通販'
    return dict(partner='apple', category=category, amount=amount, date=received)


def nintendo_card(lines, subject, received):
    return dict(partner='nintendo', category='ゲーム関連', amount=amount_after(lines, ['追加した金額']),
                date=date_from(lines, ['ご利用日時'], received), method='クレジットカード/PayPal')


def paypal(lines, subject, received):
    joined = ' '.join(lines)
    match = re.search(r'に対して[¥￥]\s*([\d,]+)\s*JPYの支払い', joined)
    amount = int(match.group(1).replace(',', '')) if match else amount_after(lines, ['合計'])
    payee = re.split(r'様への|へのお支払い', subject)[0].strip()
    category = 'ゲーム関連' if re.search(r'steam|facebook|oculus|エヌ・シー|google|nintendo', payee, re.I) else 'その他'
    return dict(partner=f'{payee}（PayPal）', category=category, amount=amount, date=received, method='PayPal')


def mercari(lines, subject, received):
    return dict(partner='メルカリ', category='通販', amount=amount_after(lines, ['支払い金額']), date=received,
                method=value_after(lines, '支払い方法'))


def uq(lines, subject, received):
    return dict(partner='UQ', category='光熱・通信', amount=amount_after(lines, ['請求金額']), date=received)


def square_enix(lines, subject, received):
    return dict(partner='スクウェア・エニックス', category='ゲーム関連', amount=amount_after(lines, ['合計料金']),
                date=date_from(lines, ['ご利用日'], received), method=value_after(lines, 'お支払い方法'))


def amazon_pay(lines, subject, received):
    payee = subject.split(':')[0].split('：')[0].strip()
    category = 'ゲーム関連' if 'スクウェア' in payee else 'その他'
    return dict(partner=f'{payee}（Amazon Pay）', category=category, amount=amount_after(lines, ['ご請求金額']),
                date=received, method='Amazon Pay')


def dmm(lines, subject, received):
    return dict(partner='DMM', category='ゲーム関連', amount=amount_after(lines, ['お支払金額']), date=received,
                method=value_after(lines, 'お支払方法'))


GENERIC_LABELS = ['今回のお買い物合計金額', '領収額', 'ご請求金額', 'お支払い金額', 'お支払金額', '支払い金額',
                  'お支払い合計', '合計お支払い金額', 'ご注文合計', '注文合計', 'ご購入金額', '合計金額', '総合計',
                  '決済金額', 'ご利用金額', '合計']


def generic(partner, category):
    """よく使われる項目名を優先順に探して金額を読む。"""
    def read(lines, subject, received):
        amount = next((value for label in GENERIC_LABELS
                       if (value := amount_after(lines, [label])) is not None and value > 0), None)
        return dict(partner=partner, category=category, amount=amount, date=received)
    return read


def first_yen(partner, category):
    def read(lines, subject, received):
        return dict(partner=partner, category=category, date=received,
                    amount=next((yen(line) for line in lines if yen(line)), None))
    return read


RULES = [
    ('auto-confirm@amazon.co.jp', 'でのご注文', amazon_order),
    ('digital-no-reply@amazon.co.jp', 'ご注文', amazon_digital),
    ('email.apple.com', '領収書', apple),
    ('accounts.nintendo.com', 'クレジットカードまたは', nintendo_card),
    ('paypal.com', '支払いの領収書', paypal),
    ('paypal.com', 'へのお支払い', paypal),
    ('mercari.jp', 'ご購入ありがとう', mercari),
    ('uqmobile.jp', 'ご利用金額', uq),
    ('square-enix.com', '決済手続き完了', square_enix),
    ('no-reply@amazon.com', 'ご請求内容', amazon_pay),
    ('mail.dmm.com', 'ポイントチャージ', dmm),
]
CANCEL = ('order-update@amazon.co.jp', 'キャンセル')


def main():
    with open(os.path.join(CACHE, 'index.csv'), encoding='utf-8-sig', newline='') as stream:
        index = list(csv.DictReader(stream))
    extra = load_extra_rules()
    purchases, cancelled, unread = [], set(), []
    for row in index:
        sender = email.utils.parseaddr(row['from'])[1].lower()
        subject = row['subject']
        if CANCEL[0] in sender and CANCEL[1] in subject:
            cancelled.update(AMAZON_ID.findall(subject))
            continue
        rule = next((read for part, words, read in RULES + extra if part in sender and words in subject), None)
        if not rule:
            continue
        path = os.path.join(CACHE, f"{row['uid']}.eml")
        if not os.path.exists(path):
            continue
        with open(path, 'rb') as stream:
            message = email.message_from_bytes(stream.read(), policy=email.policy.default)
        try:
            received = email.utils.parsedate_to_datetime(row['date']).astimezone(
                datetime.timezone(datetime.timedelta(hours=9))).date()
        except (TypeError, ValueError):
            continue
        lines = lines_of(message)
        if 'キャンセル' in subject:
            continue
        item = rule(lines, subject, received)
        if not item.get('amount'):
            unread.append((sender, subject))
            continue
        purchases.append({'date': item['date'], 'source': sender, 'partner': item['partner'],
                          'category': item['category'], 'amount': item['amount'], 'points': item.get('points', 0),
                          'method': item.get('method', ''),
                          'id': item.get('id', ''), 'subject': subject, 'uid': row['uid']})
    # Amazon: 注文番号ごとに1件、キャンセル分は除く
    seen, result = set(), []
    for item in sorted(purchases, key=lambda p: (p['date'], p['uid'])):
        if item['id']:
            if item['id'] in seen or item['id'] in cancelled:
                continue
            seen.add(item['id'])
        result.append(item)
    with open(OUTPUT, 'w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.DictWriter(stream, fieldnames=list(result[0]))
        writer.writeheader()
        writer.writerows(result)
    import collections
    print(f'{len(result)}件を読み取りました（Amazonのキャンセル {len(cancelled)}件を除外）: {OUTPUT}')
    for source, count in collections.Counter(p['partner'] for p in result).most_common(25):
        print(f'  {count:4d} {source}')
    print('金額を読めなかったメール:', collections.Counter(unread).most_common(10))


def load_extra_rules():
    """その他の通販サイト（ダウンロード完了後に件名を確認して追加）。"""
    return [(sender, words, (reader or generic)(partner, category))
            for sender, words, partner, category, *rest in EXTRA for reader in [rest[0] if rest else None]]


# (差出人の一部, 件名の一部, 支払先, 分類[, 読み取り方])
EXTRA = [
    ('square-enix.com', 'ご利用料金の決済完了', 'スクエニ（FF14月額）', 'サブスク'),
    ('playstation.com', 'お買い上げ', 'PlayStation Store', 'ゲーム関連'),
    ('playstation.com', 'ご購入いただき', 'PlayStation Store', 'ゲーム関連'),
    ('ccg.nintendo.com', '商品のご購入', 'マイニンテンドーストア', 'ゲーム関連'),
    ('orders.apple.com', 'ご注文ありがとう', 'Apple Store', '通販'),
    ('paidy.com', 'ご利用確定', 'Paidy', '通販', first_yen),
    ('ml.store.uniqlo.com', 'ご注文を承りました', 'ユニクロ', '日用品・雑貨'),
    ('info.iherb.com', 'ご注文を承りました', 'iHerb', '食料品'),
    ('mail.yahoo.co.jp', 'ご注文の確認', 'Yahoo!ショッピング', '通販'),
    ('joshin.co.jp', 'ご注文承りました', 'Joshin', '通販'),
    ('mail.oculus.com', '領収書', 'Oculus', 'ゲーム関連'),
    ('order@rakuten.co.jp', '注文内容ご確認', '楽天市場', '通販'),
    ('pokemoncenter-online.com', 'ご注文が完了', 'ポケモンセンター', 'ゲーム関連'),
    ('hc-kohnan.co.jp', 'ご注文受付', 'コーナン', '日用品・雑貨'),
    ('uber.com', 'Uber', 'Uber Eats', '外食'),
    ('ok-netsuper.com', 'ご注文ありがとう', 'オーケー', '食料品'),
    ('biccamera.com', 'ご注文ありがとう', 'ビックカメラ', '通販'),
    ('kuronekoyamato.co.jp', 'ご注文完了', 'クロネコマーケット', '通販'),
    ('yodobashi.com', 'ご注文ありがとう', 'ヨドバシ', '通販'),
    ('fantia.jp', 'ご購入ありがとう', 'Fantia', 'その他'),
    ('ado-dokidokihimitsukichi', '決済完了', 'Adoのドキドキ秘密基地', 'イベント'),
    ('d-rise.jp', 'ご注文確定', 'ディーライズ', 'ゲーム関連'),
    ('contact.zozo.jp', 'ご注文ありがとう', 'ZOZOTOWN', '通販'),
    ('kaguragames.com', '注文が完了', 'Kagura Games', 'ゲーム関連'),
    ('takarakuji-official.jp', '購入完了', '宝くじ', 'その他'),
    ('kousokubus.net', '決済等受付確認', '高速バスネット', '交通'),
    ('willer.co.jp', '予約受付確認書', 'WILLER', '交通'),
    ('jamjamliner.jp', '決済完了', 'JAMJAMライナー', '交通'),
    ('expy.jp', '新幹線予約内容', 'スマートEX', '交通'),
    ('agoda.com', '予約確認書', 'Agoda', '家賃・宿泊'),
]

if __name__ == '__main__':
    main()
