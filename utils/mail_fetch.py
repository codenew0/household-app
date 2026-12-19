"""カードの利用通知メールをIMAPで取得し、利用明細（日付・利用先・金額）を読み取る。

パスワード（Gmailなどのアプリパスワード）はWindowsのデータ保護（DPAPI）で暗号化して
保存する。暗号化した値は同じWindowsユーザーでしか復号できない。
"""
import base64
import datetime
import email
import email.policy
import html
import imaplib
import re
import sys
import unicodedata

from models.statements import parse_date, parse_money, clean

# メールの書式のひな形。項目名（「ご利用日時：」の「ご利用日時」など）で値を探す。
# JCB: 「ショッピングご利用のお知らせ」（利用時）と「（売上到着分）…」（利用時に通知されなかった分、
#      1通に複数件）の2種類。項目は【ご利用日時(日本時間)】【ご利用日】【ご利用金額】【ご利用先】。
# 三井住友カード: 毎月の「お支払い金額のお知らせ」には利用明細が無いため、利用明細CSVで照合する。
#      利用ごとの通知（ご利用通知サービス）を設定している場合だけ、このひな形で読める。
MAIL_PRESETS = {
    'JCBカード': {'sender': 'mail@qa.jcb.co.jp',
               'date': ['ご利用日時', 'ご利用日'], 'description': ['ご利用先'], 'amount': ['ご利用金額']},
    '三井住友カード（ご利用通知）': {'sender': 'vpass.ne.jp',
                       'date': ['ご利用日時', 'ご利用日'], 'description': ['ご利用先'], 'amount': ['ご利用金額']},
    'その他（項目名を指定）': {'sender': '', 'date': ['利用日'], 'description': ['利用先'], 'amount': ['利用金額']},
}
DEFAULT_SETTINGS = {'host': 'imap.gmail.com', 'port': 993, 'user': '', 'folder': 'INBOX',
                    'preset': 'JCBカード', 'sender': MAIL_PRESETS['JCBカード']['sender'],
                    'labels': MAIL_PRESETS['JCBカード'], 'days': 45, 'method': '', 'password': ''}

_MONTHS = ('Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec')


# ---------- パスワードの暗号化（Windows DPAPI） ----------
def can_store_password():
    return sys.platform == 'win32'


def _dpapi(data, protect):
    import ctypes
    from ctypes import wintypes

    class Blob(ctypes.Structure):
        _fields_ = [('cbData', wintypes.DWORD), ('pbData', ctypes.POINTER(ctypes.c_char))]

    buffer = ctypes.create_string_buffer(data, len(data))
    source = Blob(len(data), ctypes.cast(buffer, ctypes.POINTER(ctypes.c_char)))
    result = Blob()
    crypt32 = ctypes.windll.crypt32
    if protect:
        ok = crypt32.CryptProtectData(ctypes.byref(source), 'household', None, None, None, 0, ctypes.byref(result))
    else:
        ok = crypt32.CryptUnprotectData(ctypes.byref(source), None, None, None, None, 0, ctypes.byref(result))
    if not ok:
        raise OSError('パスワードの暗号化・復号に失敗しました。')
    try:
        return ctypes.string_at(result.pbData, result.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(result.pbData)


def protect_password(password):
    if not can_store_password():
        raise OSError('この環境ではパスワードを保存できません。')
    return base64.b64encode(_dpapi(password.encode('utf-8'), True)).decode('ascii')


def unprotect_password(token):
    return _dpapi(base64.b64decode(token), False).decode('utf-8')


# ---------- 本文の読み取り ----------
def message_text(message):
    """メールの本文をテキストで返す（テキスト版が無ければHTMLからタグを除く）。"""
    plain, rich = [], []
    for part in message.walk() if message.is_multipart() else [message]:
        if part.get_content_maintype() != 'text' or part.get_filename():
            continue
        try:
            content = part.get_content()
        except (LookupError, UnicodeDecodeError):
            payload = part.get_payload(decode=True) or b''
            content = payload.decode(part.get_content_charset() or 'iso-2022-jp', errors='replace')
        (plain if part.get_content_subtype() == 'plain' else rich).append(content)
    if plain:
        return '\n'.join(plain)
    text = '\n'.join(rich)
    text = re.sub(r'(?is)<(script|style).*?</\1>', '', text)
    text = re.sub(r'(?i)<br\s*/?>|</p>|</tr>|</div>', '\n', text)
    return html.unescape(re.sub(r'<[^>]+>', ' ', text))


def parse_usage_text(text, labels, source):
    """本文から 項目名：値 を読み、利用1件ごとの明細にする（1通に複数件あってもよい）。"""
    def pattern(names):
        # 「ご利用金額：1,234円」「【ご利用金額】 1,234円」「【ご利用日時(日本時間)】 2026/11/20 20:00」の形
        return re.compile(r'[【\[]?\s*(?:' + '|'.join(re.escape(unicodedata.normalize('NFKC', n)) for n in names)
                          + r')\s*(?:\([^)]*\))?\s*[】\]]?\s*[:：]?\s*(.+)')
    finders = {key: pattern(labels[key]) for key in ('date', 'description', 'amount')}
    rows, current = [], {}
    for line in unicodedata.normalize('NFKC', text).splitlines():
        line = line.strip().lstrip('◇◆■□・●○*＊')
        for key in ('date', 'description', 'amount'):
            match = finders[key].match(line.strip())
            if not match:
                continue
            value = match.group(1).strip()
            if key == 'date':
                if parse_date(value) is None:
                    continue
                current = {'date': parse_date(value)}
            elif key == 'amount':
                amount = parse_money(re.sub(r'円.*$', '', value))
                if amount is not None and current.get('date'):
                    current['amount'] = amount
            elif current.get('date'):
                current['description'] = clean(value)
            break
        if all(key in current for key in ('date', 'description', 'amount')):
            rows.append({**current, 'source': source})
            current = {}
    return rows


# ---------- IMAP ----------
def fetch_usage(settings, password, since, progress=None):
    """IMAPで差出人・期間を絞ってメールを取得し、利用明細のリストを返す。

    Returns: (rows, checked_count, unreadable_subjects)
    """
    labels = settings.get('labels') or MAIL_PRESETS['JCBカード']
    source = settings.get('preset') or 'メール'
    criteria = ['SINCE', f'{since.day:02d}-{_MONTHS[since.month - 1]}-{since.year}']
    if settings.get('sender'):
        criteria += ['FROM', f'"{settings["sender"]}"']
    try:
        client = imaplib.IMAP4_SSL(settings['host'], int(settings.get('port') or 993), timeout=30)
    except (OSError, imaplib.IMAP4.error) as error:
        raise OSError(f'メールサーバーに接続できません: {error}') from error
    try:
        try:
            client.login(settings['user'], password)
        except imaplib.IMAP4.error as error:
            raise OSError('ログインできません。メールアドレスとアプリパスワードを確認してください。') from error
        status, _ = client.select(f'"{settings.get("folder") or "INBOX"}"', readonly=True)
        if status != 'OK':
            raise OSError('メールのフォルダを開けません。フォルダ名を確認してください。')
        status, found = client.search(None, *criteria)
        if status != 'OK':
            raise OSError('メールを検索できません。')
        ids = found[0].split()
        rows, unreadable = [], []
        for number, message_id in enumerate(ids, 1):
            if progress:
                progress(number, len(ids))
            status, data = client.fetch(message_id, '(RFC822)')
            if status != 'OK' or not data or not isinstance(data[0], tuple):
                continue
            message = email.message_from_bytes(data[0][1], policy=email.policy.default)
            found_rows = parse_usage_text(message_text(message), labels, source)
            if found_rows:
                rows.extend(found_rows)
            else:
                unreadable.append(str(message.get('subject', '(件名なし)')))
        return rows, len(ids), unreadable
    finally:
        try:
            client.logout()
        except (OSError, imaplib.IMAP4.error):
            pass


def since_date(days):
    return datetime.date.today() - datetime.timedelta(days=int(days))
