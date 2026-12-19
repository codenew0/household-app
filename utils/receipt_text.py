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


_TOTAL = re.compile(r'(?<!小)合計|お買上(?:げ)?(?:金額)?|お支払(?:い)?(?:金額|合計)|ご請求額')
_AMOUNT = re.compile(r'[:：]?[¥\\]?\s*(\d{1,3}(?:,\d{3})+|\d+)(?:円)?(?:税込)?$')
_NOT_TOTAL = re.compile(r'点数|対象|内税|消費税|税額|税\d|預[りか]|お釣|ポイント|割引|値引|還元|クーポン')


def detect_total(lines):
    """印字の空きや金額が独立した行にも対応し、税・ポイント・預り額は採用しない。"""
    compact = [re.sub(r'\s+', '', unicodedata.normalize('NFKC', line)) for line in lines]
    fallback = None
    for i, text in enumerate(compact):
        match = _TOTAL.search(text)
        if not match or _NOT_TOTAL.search(text):
            continue
        value = text[match.end():].replace('(税込)', '').replace('税込', '')
        if not value and i + 1 < len(compact):
            value = compact[i + 1]
        amount = _AMOUNT.fullmatch(value)
        if amount and (number := int(amount.group(1).replace(',', ''))) > 0:
            if match.group() == '合計':
                return number
            if fallback is None:
                fallback = number
    if fallback is None:
        # 「合計」の文字を読めなくても、お預り − お釣り で合計が分かる（現金払いのレシート）
        paid, change = _labelled_amount(compact, _PAID), _labelled_amount(compact, _CHANGE)
        if paid is not None and change is not None and paid > change:
            return paid - change
    return fallback


_PAID = re.compile(r'お?預[りか]り?(?:金額)?')
_CHANGE = re.compile(r'お?釣り?(?:銭)?')


def _labelled_amount(compact, label):
    """「お預り ¥2,000」のように、見出しの後（同じ行か次の行）にある金額。"""
    for i, text in enumerate(compact):
        match = label.match(text)
        if not match:
            continue
        value = text[match.end():] or (compact[i + 1] if i + 1 < len(compact) else '')
        amount = _AMOUNT.fullmatch(value)
        if amount:
            return int(amount.group(1).replace(',', ''))
    return None


_DATES = (
    re.compile(r'(?<!\d)((?:19|20)\d{2})\s*[年/.\-]\s*(\d{1,2})\s*[月/.\-]\s*(\d{1,2})(?!\d)'),
    re.compile(r'(?<!\d)(\d{2})\s*[/.\-]\s*(\d{1,2})\s*[/.\-]\s*(\d{1,2})(?!\d)'),
)


def detect_date(lines, today=None):
    """購入日を返す。過去のレシートも対象。未来や期限の行は候補にしない。"""
    today = today or datetime.date.today()
    for line in lines:
        text = unicodedata.normalize('NFKC', line)
        if re.search(r'期限|有効期間|締切|発行日から', text):
            continue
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
            # 西暦4桁は古いレシートも採用。2桁年（「12-5-3」）は住所の番地と同じ形なので最近の日付だけ。
            if date <= today and (pattern is _DATES[0] or today - datetime.timedelta(days=400) <= date):
                return date
    return None


_NOT_STORE = re.compile(r'TEL|電話|領収|レシート|No\.?|〒|住所|市|区|町|登録番号|ありがとう|いらっしゃい|レジ|担当|'
                        r'期限|小計|点数|税額|お預|税率|[¥\\]\s*\d|\d{2,}[-‐]\d|\d{2,}\s*[軽円]?\s*$', re.I)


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
        if any(pattern.search(text) for pattern in _DATES):
            break  # 購入日時から先は商品名や担当者を店名にしない
        if (len(re.sub(r'[\W\d_]', '', text)) >= 2 and not _NOT_STORE.search(text)
                and not _TOTAL.search(re.sub(r'\s+', '', text))):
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
