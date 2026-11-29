"""レシートの文字を、家計の明細として読める形に整える。

- 品名: 「ﾌﾞﾀﾆｸ 450g 111ｴﾝ」→「豚肉」（全角化・重さや価格の除去・よく出る品名の漢字化）
- 利用者が直した品名は学習辞書（item_aliases）に覚え、次回から自動で置き換える
- 合計金額・日付・店名を、認識した行から推測する
"""
import datetime
import re
import unicodedata

from models.master_data import clean_name, name_key

# よく出る食品などの品名（レシートのカタカナ表記 → 読みやすい表記）。長いものから置き換える。
COMMON_ITEMS = {
    'ブタコマ': '豚こま', 'ブタバラ': '豚バラ', 'ブタロース': '豚ロース', 'ブタヒキ': '豚ひき肉', 'ブタニク': '豚肉',
    'トリムネ': '鶏むね肉', 'トリモモ': '鶏もも肉', 'トリヒキ': '鶏ひき肉', 'トリニク': '鶏肉', 'テバモト': '手羽元',
    'テバサキ': '手羽先', 'ギュウコマ': '牛こま', 'ギュウニク': '牛肉', 'アイビキ': '合いびき肉',
    'ギュウニュウ': '牛乳', 'タマゴ': '卵', 'トウフ': '豆腐', 'ナットウ': '納豆', 'アブラアゲ': '油揚げ',
    'ハクサイ': '白菜', 'ダイコン': '大根', 'タマネギ': '玉ねぎ', 'ニンジン': 'にんじん', 'ジャガイモ': 'じゃがいも',
    'ナガネギ': '長ねぎ', 'コマツナ': '小松菜', 'ホウレンソウ': 'ほうれん草', 'モヤシ': 'もやし', 'キュウリ': 'きゅうり',
    'ピーマン': 'ピーマン', 'ナス': 'なす', 'リンゴ': 'りんご', 'ミカン': 'みかん', 'ブドウ': 'ぶどう',
    'サケ': '鮭', 'マグロ': 'まぐろ', 'サバ': 'さば', 'サシミ': '刺身', 'ベントウ': '弁当', 'オニギリ': 'おにぎり',
    'ショクパン': '食パン', 'コメ': '米', 'ギュウドン': '牛丼', 'サラダ': 'サラダ', 'ミソ': 'みそ', 'ショウユ': 'しょうゆ',
    'サトウ': '砂糖', 'シオ': '塩', 'コムギコ': '小麦粉', 'カタクリコ': '片栗粉', 'ムギチャ': '麦茶', 'オチャ': 'お茶',
    'ミズ': '水', 'トイレットペーパー': 'トイレットペーパー', 'ティッシュ': 'ティッシュ',
}
_ITEM_WORDS = sorted(COMMON_ITEMS, key=len, reverse=True)

_QUANTITY = re.compile(
    r'\d+(?:\.\d+)?\s*(?:kg|g|mg|ml|l|cc|個|本|枚|切|尾|束|玉|袋|缶|株|コ|パック|P|L)(?:入り?)?', re.I)
_PRICE = re.compile(r'[¥\\]?\s*\d[\d,]*\s*(?:円|エン)|[¥\\]\s*\d[\d,]*')
_MULTIPLY = re.compile(r'(?:[x×*]\s*\d+|@\s*\d[\d,]*|\d+\s*(?:点|コ)\s*[x×*])', re.I)
_MARKERS = re.compile(r'[※＊*◎●○◆◇■□★☆]|(?<=[\d\s])[軽外内非](?=\s|$)|^[軽外内非]\s')
_CODE = re.compile(r'\b\d{4,}\b')  # JANコード・品番
_DISCOUNT = re.compile(r'値引|割引|クーポン|%\s*OFF|ポイント|小計|合計|釣|預', re.I)


def is_discount_line(text):
    return bool(_DISCOUNT.search(unicodedata.normalize('NFKC', text or '')))


def clean_item_name(raw, aliases=None):
    """レシートの品名を整える。aliases は {name_key(整形前の品名): 直した名前}。"""
    text = unicodedata.normalize('NFKC', raw or '')
    if aliases:
        learned = aliases.get(name_key(text)) or aliases.get(name_key(_strip(text)))
        if learned:
            return learned
    text = _strip(text)
    if aliases and aliases.get(name_key(text)):
        return aliases[name_key(text)]
    for word in _ITEM_WORDS:
        if word in text:
            text = text.replace(word, COMMON_ITEMS[word])
    return clean_name(text)


def _strip(text):
    text = _MULTIPLY.sub(' ', text)
    text = _PRICE.sub(' ', text)
    text = _QUANTITY.sub(' ', text)
    text = _CODE.sub(' ', text)
    text = _MARKERS.sub(' ', text)
    text = re.sub(r'\s*[-−]\s*\d[\d,]*\s*$', ' ', text)  # 末尾の値引額
    text = re.sub(r'\s+\d[\d,]*\s*$', ' ', text)          # 末尾に残った数字（価格）
    return clean_name(text).strip(' .・-')


def item_key(raw):
    """学習辞書のキー（重さ・価格などを除いた品名）。"""
    return name_key(_strip(unicodedata.normalize('NFKC', raw or '')))


_TOTAL = re.compile(r'(?<!小)合\s*計|お\s*買\s*上|お支払(?:い)?\s*(?:金額|合計)|ご請求額')
_NUMBER = re.compile(r'[¥\\]?\s*(\d{1,3}(?:,\d{3})+|\d+)')


def detect_total(lines):
    """「合計」の行から支払額を読む（小計・税額の行は除く）。見つからなければNone。"""
    candidates = []
    for line in lines:
        text = unicodedata.normalize('NFKC', line)
        if _TOTAL.search(text) and not re.search(r'点数|対象|内税|消費税|税額|税\s*\d', text):
            numbers = [int(match.replace(',', '')) for match in _NUMBER.findall(text.split('計')[-1] if '計' in text else text)]
            numbers = [number for number in numbers if number > 0]
            if numbers:
                candidates.append(numbers[-1])
    return candidates[0] if candidates else None


_DATES = (
    re.compile(r'(20\d{2})\s*[年/.\-]\s*(\d{1,2})\s*[月/.\-]\s*(\d{1,2})'),
    re.compile(r'(?<!\d)(\d{2})\s*[/.\-]\s*(\d{1,2})\s*[/.\-]\s*(\d{1,2})(?!\d)'),
)


def detect_date(lines, today=None):
    """レシートの日付（無い・未来・1年以上前なら None）。"""
    today = today or datetime.date.today()
    for line in lines:
        text = unicodedata.normalize('NFKC', line)
        for pattern in _DATES:
            match = pattern.search(text)
            if not match:
                continue
            year, month, day = (int(value) for value in match.groups())
            if year < 100:
                year += 2000
            try:
                date = datetime.date(year, month, day)
            except ValueError:
                continue
            if today - datetime.timedelta(days=400) <= date <= today:
                return date
    return None


_NOT_STORE = re.compile(r'TEL|電話|領収|レシート|No\.?|〒|住所|市|区|町|登録番号|ありがとう|いらっしゃい|\d{2,}[-‐]\d', re.I)


def detect_store(lines, known_partners=()):
    """店名を推測する。登録済みの支払先が先頭付近にあればそれを優先する。"""
    head = [unicodedata.normalize('NFKC', line) for line in lines[:10]]
    known = sorted(known_partners, key=len, reverse=True)
    for line in head:
        for name in known:
            if name_key(name) and name_key(name) in name_key(line):
                return name
    for line in head:
        text = clean_name(line)
        if len(re.sub(r'[\W\d_]', '', text)) >= 2 and not _NOT_STORE.search(text):
            return text
    return ''


def memo_from_items(names, limit=60):
    """品目一覧をメモ用の1行にする（長すぎる場合は「ほかN点」）。"""
    names = [name for name in names if name]
    text, used = '', 0
    for name in names:
        candidate = f'{text}、{name}' if text else name
        if len(candidate) > limit:
            break
        text, used = candidate, used + 1
    rest = len(names) - used
    return f'{text} ほか{rest}点' if rest > 0 else text
