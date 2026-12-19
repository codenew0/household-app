"""保存した購入・支払いメールから「何を買ったか」（商品名・内容）を読み取る。

describe(source, message, subject) が短い説明（例: 「卓上IH調理器 National KZ-PH3-w」）を返す。
商品名がメールに無い差出人（Steam・DMMのポイント購入・UQの月額など）は、内容が分かる説明を返す。
"""
import email
import email.policy
import html
import os
import re
import sys
import unicodedata

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from tools.extract_purchase_mails import lines_of  # noqa: E402

CACHE = os.path.join(JSON_DIR, 'mail_import', 'cache')
RULE = set('-=_.━ ̄─*‐―・•┏┓┗┛┃ ')
MAX = 40


def load(uid):
    with open(os.path.join(CACHE, f'{uid}.eml'), 'rb') as stream:
        return email.message_from_bytes(stream.read(), policy=email.policy.default)


def clean_lines(message):
    return [line for line in lines_of(message) if line and not line.startswith(('http', '<http', '(http'))
            and not set(line) <= RULE]


def html_lines(message):
    """HTML版の本文を行ごとに返す（テキスト版に商品名が無いメール用）。"""
    texts = []
    for part in message.walk():
        if part.get_content_type() == 'text/html':
            try:
                texts.append(part.get_content())
            except (LookupError, UnicodeDecodeError):
                texts.append((part.get_payload(decode=True) or b'').decode('utf-8', errors='replace'))
    text = re.sub(r'(?is)<(script|style).*?</\1>', '', '\n'.join(texts))
    text = re.sub(r'(?i)<br\s*/?>|</p>|</tr>|</div>|</td>', '\n', text)
    text = html.unescape(re.sub(r'<[^>]+>', ' ', text))
    return [' '.join(unicodedata.normalize('NFKC', line).split()) for line in text.splitlines()
            if line.strip() and not set(line.strip()) <= RULE]


def value(lines, *labels):
    """「ラベル:値」の値（値が次の行にあればその行）を返す。"""
    for index, line in enumerate(lines):
        for label in labels:
            match = re.match(r'[・■●○【\[]?\s*' + re.escape(label) + r'\s*[】\]]?\s*[:：]?\s*(.*)$', line)
            if match:
                text = match.group(1).strip()
                if not text and index + 1 < len(lines):
                    text = lines[index + 1].strip()
                if text:
                    return text
    return ''


def after(lines, header, count=1, skip=()):
    """見出し行の後の行（skip に当てはまる行は飛ばす）を count 行返す。"""
    for index, line in enumerate(lines):
        if re.search(header, line):
            found = [text for text in lines[index + 1:index + 15] if not any(re.search(s, text) for s in skip)]
            return found[:count]
    return []


def join(names, limit=MAX):
    names = [re.sub(r'\s+', ' ', n).strip(' |') for n in names if n and n.strip()]
    unique = list(dict.fromkeys(names))
    if not unique:
        return ''
    text = unique[0] if len(unique) == 1 else f'{unique[0]} 他{len(unique) - 1}点'
    if len(unique) > 1 and len(unique[0]) < 25:
        text = '、'.join(unique[:3]) + (f' 他{len(unique) - 3}点' if len(unique) > 3 else '')
    return text if len(text) <= limit else text[:limit - 1] + '…'


# ---- 差出人ごとの読み取り -------------------------------------------------

def amazon_order(message, subject):
    title = ''
    for line in html_lines(message)[:5]:
        match = re.search(r'「(.+?)」', line)
        if match:
            title = match.group(1)
            break
    if not title:
        match = re.search(r'「(.+?)」', subject)
        title = match.group(1) if match else ''
    count = re.search(r'[（(]\s*(\d+)\s*点', subject)
    title = re.sub(r'\.{3}$|…$', '…', title.strip())
    if title and count and int(count.group(1)) > 1:
        title += f' 他{int(count.group(1)) - 1}点'
    return title


def amazon_old_orders(message):
    """2018〜2019年ごろの Amazon 注文確認（テキスト版に注文ごとの商品と注文合計がある）を注文ごとに読む。

    返り値: [{'id', 'date'(datetime.date or None), 'amount', 'card', 'item'}]
    """
    import datetime
    lines = clean_lines(message)
    orders, current, items = [], None, []
    started = False
    for index, line in enumerate(lines):
        if line == '注文内容':
            started = True
            continue
        if not started:
            continue
        match = re.match(r'^注文番号\s*:\s*([\dD-]+)', line)
        if match:
            current = {'id': match.group(1), 'date': None, 'amount': 0, 'card': 0, 'item': ''}
            orders.append(current)
            items = []
            continue
        if current is None:
            continue
        date = re.match(r'^注文日\s*:\s*(\d{4})/(\d{1,2})/(\d{1,2})', line)
        if date:
            current['date'] = datetime.date(*map(int, date.groups()))
        elif re.match(r'^¥\s*[\d,]+$', line) and not current['amount']:
            name = lines[index - 1]
            if ',' in name and len(name) < 30 and index >= 2 and not lines[index - 2].startswith('¥'):
                name = lines[index - 2]  # 本の著者の行を飛ばす
            items.append(name)
        elif line.startswith('注文合計'):
            amount = re.search(r'([\d,]+)', line)
            current['amount'] = int(amount.group(1).replace(',', '')) if amount else 0
            current['item'] = join(items)
        elif re.match(r'^クレジットカード', line) and current['amount']:
            amount = re.search(r'¥\s*([\d,]+)', line)
            current['card'] = int(amount.group(1).replace(',', '')) if amount else 0
    return [order for order in orders if order['amount'] and order['item']]


AMAZON_ID = re.compile(r'\b\d{3}-\d{7}-\d{7}\b')


def amazon_order_count(message):
    """1通の注文確認に含まれる注文番号の数と、注文ごとの注文合計（順番どおり）。"""
    lines = clean_lines(message)
    ids = set(AMAZON_ID.findall(' '.join(lines)))
    totals = [int(m.group(1).replace(',', '')) for line in lines
              for m in [re.match(r'^注文合計\s*:?\s*¥\s*([\d,]+)', line)] if m]
    return len(ids), totals


def yen_value(text):
    match = re.match(r'^¥?\s*([\d,]+)\s*円?(\s|$|\()', text or '')
    return int(match.group(1).replace(',', '')) if match else 0


def steam_receipt(message):
    """Steam の購入メール（HTML版にゲーム名と合計がある）→ (合計の円, ゲーム名)。円以外の通貨は 0。"""
    lines = html_lines(message)
    begin = next((i for i, line in enumerate(lines) if 'ライブラリに追加されました' in line), None)
    end = next((i for i, line in enumerate(lines) if line.startswith('アカウント名')), None)
    if begin is None or end is None:
        return 0, ''
    names = [line for line in lines[begin + 1:end]
             if not re.match(r'^(¥|\d+$|Steam|ポイントショップ|-?\d|購入した|小計|消費税|合計|お支払い)', line)
             and 'ここ から' not in line
             and '初めて' not in line and '獲得しました' not in line]
    total = value(lines, '合計')
    amount = 0 if re.search(r'\d\.\d', total) else yen_value(total)
    return amount, join(names)


def sootang_order(message):
    lines = clean_lines(message)
    names = [re.sub(r'\s*×\s*\d+$', '', line) for line in after(lines, r'^ご注文内容$', 6) if re.search(r'×\s*\d+$', line)]
    return yen_value(value(lines, '合計')), join(names)


def nintendo_purchase(message):
    lines = clean_lines(message)
    return yen_value(value(lines, '○お支払い合計金額', 'お支払い合計金額')), value(lines, '○ご購入商品', 'ご購入商品')


# 照合用の一覧（purchases.csv）に入っていない、商品名の分かるメール: (差出人, 件名, 支払先, 読み取り方)
ITEM_MAILS = [
    ('steampowered.com', 'Steam でのご購', 'Steam', steam_receipt),
    ('sootang.jp', 'ご注文を受け付け', '株式会社SOOTANG HOBBY', sootang_order),
    ('accounts.nintendo.com', '商品のご購入', '任天堂', nintendo_purchase),
]


def amazon_digital(message, subject):
    lines = clean_lines(message)
    totals = [i for i, line in enumerate(lines) if line.startswith('注文合計')]
    names = []
    if totals:
        names = [n for n in lines[totals[-1] + 1:totals[-1] + 4]
                 if not re.match(r'^¥|^注文|(Mac|PC|Windows)\s*Download|^ダウンロード', n)]
    return join([n.split('|')[0] for n in names[:1]]) or amazon_order(message, subject)


STORES = r'^(App Store|Apple Music|Apple Arcade|Apple TV\+?|Apple One|iCloud\+?|ブック|Apple Books)$'
KINDS = r'^(App内課金|アプリ内課金|サブスクリプション|更新|月額|年額|¥|合計|小計|JCT|.*を含む)'


def apple_receipt(message, subject):
    """書類番号の後の「店名・アプリ名・課金内容・App内課金・端末名・問題を報告する」を読む。"""
    lines = html_lines(message)
    names, start, ended = [], None, -9
    for index, line in enumerate(lines):
        price = re.match(r'^¥[\d,]+$', line)
        if line == '書類番号':
            start = index + 2
        elif price and start is None and index - ended <= 2:
            start = index + 1  # 同じ領収書の2つ目以降の品目
        elif start is not None and (line in ('問題を報告する', '報告する', 'レビューを書く') or price):
            ended = index
            if index - start > 7:  # 品目の行ではない（見出しや請求先を含む）
                start = None
                continue
            block, kind_seen = [], False
            for text in lines[start:index]:
                if re.match(KINDS, text):
                    kind_seen = True
                    break
                if not re.match(STORES, text):
                    block.append(text)
            if not kind_seen and len(block) > 1:
                block = block[:-1]  # 課金の種類が無いときも最後の行は端末名
            if block:
                names.append(' '.join(block[:2]))
            start = None
    return join(names)


def apple_store(message, subject):
    lines = clean_lines(message)
    if 'お届け製品' not in lines:
        return ''
    begin = lines.index('お届け製品')
    end = next((i for i in range(begin, len(lines)) if lines[i].startswith('お届け先')), begin + 20)
    pieces = re.split(r'[\d,]+円\d*', ' | '.join(lines[begin + 1:end]))
    names = [piece.strip(' |').split(' | ')[-1].strip() for piece in pieces]
    return join([n for n in names if n and not re.search(r'お届け予定|出荷日|^:|在庫', n)])


def mercari(message, subject):
    return value(clean_lines(message), '商品名')


def yahoo(message, subject):
    names = [re.sub(r'^\(\d+\)', '', line) for line in clean_lines(message) if re.match(r'^\(\d+\)\S', line)]
    return join(names)


def rakuten(message, subject):
    lines = clean_lines(message)
    names = [lines[i + 1] for i, line in enumerate(lines[:-1]) if line == '[商品]']
    return join(names)


def labeled(*labels):
    def reader(message, subject):
        lines = clean_lines(message)
        names = []
        for line in lines:
            for label in labels:
                match = re.match(r'[・■●○]?\s*' + re.escape(label) + r'\s*[:：]\s*(.+)$', line)
                if match:
                    names.append(match.group(1))
        return join(names)
    return reader


def biccamera(message, subject):
    found = after(clean_lines(message), r'^ご注文商品', 5, skip=(r'^金額', r'^数量', r'^単価'))[:1]
    return join([re.sub(r'\s*[\d,]+円$', '', n) for n in found])


def pokemon(message, subject):
    found = after(clean_lines(message), r'ご注文商品', 3, skip=(r'^※', r'円\(税込\)'))
    return join([''.join(found[:2])] if found else [])


def zozo(message, subject):
    for index, line in enumerate(clean_lines(message)):
        if line.startswith('ショップ名 /'):
            items = []
            for text in clean_lines(message)[index + 1:index + 8]:
                if text.startswith('小計'):
                    break
                parts = [p.strip() for p in text.split(' / ')]
                if len(parts) >= 2:
                    items.append(parts[1].split(',')[0])
            return join(items)
    return ''


def yodobashi(message, subject):
    names = []
    for line in clean_lines(message):
        match = re.match(r'・「(.+?)」', line)
        if match:
            names.append(match.group(1))
    return join(names)


def oculus(message, subject):
    found = after(clean_lines(message) or html_lines(message), r'^アイテム\s*価格', 1)
    return join(found)


def playstation(message, subject):
    lines = clean_lines(message)
    found = after(lines, r'^詳細(\s*価格)?$', 5, skip=(r'^¥', r'^定額サービスの加入料', r'^価格$'))
    names = []
    for text in found:
        if text.startswith(('小計', '消費税', '合計')):
            break
        names.append(re.sub(r'\s*¥[\d,]+$', '', text))
    return join(names)


def nintendo(message, subject):
    lines = clean_lines(message)
    name = value(lines, '商品名', '○商品名', 'ご購入商品')
    if name:
        return name
    if value(lines, '○追加した金額', '追加した金額'):
        return 'ニンテンドーeショップ残高の追加'
    return ''


def square_enix(message, subject):
    lines = clean_lines(message)
    course = value(lines, 'サービスコース')
    service = value(lines, 'サービスアカウント名')
    if course:
        cycle = value(lines, '契約周期')
        return f'{service or "FF14"} 利用料金（{course}{"・" + cycle if cycle else ""}）'
    item = value(lines, '購入アイテム', 'アイテム名', '商品名', 'ご購入内容')
    if item:
        return item
    match = re.search(r'\](.+?)(のお知らせ|$)', subject)
    return match.group(1).strip() if match else ''


def uq(message, subject):
    lines = clean_lines(message)
    month = value(lines, 'ご利用月', '請求月', 'ご請求月')
    return f'UQ mobile 月額料金{"（" + month + "）" if month else ""}'


def dmm(message, subject):
    lines = clean_lines(message)
    if 'ポイントチャージ' in subject:
        match = re.search(r'ポイント\s*:\s*([\d,]+)\s*ポイント', ' '.join(lines))
        return f'DMMポイント購入{"（" + match.group(1) + "pt）" if match else ""}'
    found = after(lines, r'^購入商品', 3)
    return join([re.sub(r'^\d+\s*', '', re.sub(r'\s*[\d,]+円$', '', n)) for n in found[:1]]) or 'DMMデジタル配信商品'


def paypal(message, subject):
    lines = clean_lines(message) or html_lines(message)
    merchant = value(lines, 'マーチャント') or re.sub(r'様への支払いの領収書.*', '', subject).strip()
    items = []
    for index, line in enumerate(lines):
        if line == '説明':
            for text in lines[index + 1:index + 10]:
                if text in ('単価', '数量', '金額'):
                    continue
                if re.match(r'^(¥|小計|合計|\d+$)', text):
                    break
                items.append(text)
            break
    if 'steampowered' in merchant.lower():
        merchant = 'Steam'
    if 'ソニー' in merchant or 'PLAYSTATION' in ' '.join(lines):
        merchant = 'PlayStation Store'
    return join(items) or f'{merchant}での支払い（商品名はメールに記載なし）'


def amazon_pay(message, subject):
    lines = clean_lines(message)
    for line in lines:
        match = re.match(r'(.+?)\s*にて\s*¥?\s*[\d,]+\s*のお支払いが完了', line)
        if match and '設定されたお支払い方法' not in match.group(1):
            return f'{match.group(1)}での支払い（Amazon Pay）'
    shop = after(lines, r'^販売事業者お問い合わせ先$', 1)
    return f'{shop[0]}での支払い（Amazon Pay）' if shop else ''


def uber(message, subject):
    for line in clean_lines(message) + html_lines(message):
        match = re.search(r'(.+?)の領収書をお受け取りください', line)
        if match:
            return f'Uber Eats（{match.group(1).strip()}）'
    return 'Uber Eats'


def paidy(message, subject):
    lines = clean_lines(message)
    for index, line in enumerate(lines[:-1]):
        if re.match(r'^[\d,]+円$', line):
            return f'Paidy払い（{lines[index + 1]}）'
    return ''


def expy(message, subject):
    lines = clean_lines(message)
    route = next((line for line in lines if '→' in line), '')
    day = value(lines, '乗車日') or next((line[3:].strip() for line in lines if line.startswith('乗車日')), '')
    return f'新幹線 {route}（{day}）'.replace('（）', '') if route else '新幹線'


def willer(message, subject):
    lines = clean_lines(message)
    route = value(lines, '【便名】', '便名')
    day = value(lines, '【乗車日】', '乗車日')
    return f'高速バス {route.split("/")[0]}（{day}）' if route else '高速バス'


def kousokubus(message, subject):
    lines = clean_lines(message)
    route = value(lines, '■ご乗車区間', '乗車区間', '■路線名', '路線名', '■便名')
    return f'高速バス乗車券{"（" + route + "）" if route else ""}'


def agoda(message, subject):
    lines = clean_lines(message)
    names = after(lines, r'^予約確認$', 2, skip=(r'^予約確認$',))
    names = [n for n in names if not re.search(r'\d.*日本', n)]
    hotel = value(lines, 'ホテル名', '宿泊施設名', '施設名') or (names[-1] if names else '')
    room = value(lines, 'ルームタイプ')
    return f'宿泊 {hotel or ""}{"（" + room + "）" if room else ""}'.strip()


def kohnan(message, subject):
    lines = clean_lines(message)
    begin = next((i for i, line in enumerate(lines) if line.startswith('【ご注文明細】')), None)
    if begin is None:
        return ''
    return join([re.sub(r'^\d+\.', '', line) for line in lines[begin:begin + 40] if re.match(r'^\d+\.\S', line)])


def okstore(message, subject):
    return 'オーケーネットスーパーの注文（商品明細はメールに記載なし）'


def kuroneko(message, subject):
    return labeled('商品名')(message, subject)


def generic(message, subject):
    lines = clean_lines(message)
    name = value(lines, '商品名', '品名', '商品')
    if name:
        return name
    found = after(lines, r'ご注文明細|ご注文商品|購入商品|注文商品', 1, skip=(r'^※', r'^<', r'注文番号'))
    return join(found)


READERS = [
    ('auto-confirm@amazon', amazon_order),
    ('digital-no-reply@amazon', amazon_digital),
    ('email.apple.com', apple_receipt),
    ('orders.apple.com', apple_store),
    ('mercari', mercari),
    ('yahoo.co.jp', yahoo),
    ('rakuten', rakuten),
    ('joshin', labeled('商品名')),
    ('biccamera', biccamera),
    ('kuronekoyamato', kuroneko),
    ('pokemoncenter', pokemon),
    ('zozo', zozo),
    ('yodobashi', yodobashi),
    ('oculus', oculus),
    ('playstation', playstation),
    ('nintendo', nintendo),
    ('square-enix', square_enix),
    ('uqmobile', uq),
    ('dmm', dmm),
    ('paypal', paypal),
    ('no-reply@amazon.com', amazon_pay),
    ('uber', uber),
    ('paidy', paidy),
    ('expy', expy),
    ('willer', willer),
    ('kousokubus', kousokubus),
    ('agoda', agoda),
    ('ok-netsuper', okstore),
    ('hc-kohnan', kohnan),
    ('d-rise', labeled('商品名')),
]


def describe(source, message, subject=''):
    for key, reader in READERS:
        if key in source:
            try:
                text = reader(message, subject)
            except Exception:  # 1通の読み取り失敗で全体を止めない
                text = ''
            if text:
                return text
            break
    try:
        return generic(message, subject)
    except Exception:
        return ''


if __name__ == '__main__':
    import csv
    with open(os.path.join(JSON_DIR, 'mail_import', 'purchases.csv'), encoding='utf-8-sig', newline='') as stream:
        rows = list(csv.DictReader(stream))
    empty = 0
    for row in rows:
        text = describe(row['source'], load(row['uid']), row['subject'])
        empty += not text
        if '--all' in sys.argv or not text:
            print(f"{row['date']} {row['source'][:28]:28} {row['amount']:>7} | {text or '（読めず）'}")
    print(f'{len(rows)}通中 読めない {empty}通')
