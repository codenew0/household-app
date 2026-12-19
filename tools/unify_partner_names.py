"""同じ支払先の表記ゆれを1つの名前にそろえる。店名に続けて書いた品目はメモの先頭へ移す。

使い方: python tools/unify_partner_names.py [--dry-run]
例: Amazon / amazon / アマゾン / アマゾン肉 → 支払先「Amazon」（「アマゾン肉」のメモには「肉」を追加）
"""
import collections
import copy
import datetime
import os
import re
import sys
import unicodedata

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import JSON_DIR  # noqa: E402
from models.data_manager import DataManager  # noqa: E402

# (店名の表記（正規表現・全角半角と大文字小文字は無視）, 統一後の名前)。上から順に最初に合ったものを使う。
# 表記の後ろに続く文字（品目など）はメモへ移す。
RULES = [
    (r'アマゾン ?prime|amazon ?prime|アマゾンプライム', 'Amazonプライム'),
    (r'amazon\(デジタル\)|amazonn|amazon|アマゾン', 'Amazon'),
    (r'apple store', 'Apple Store'),
    (r'apple cloud|icloud', 'iCloud'),
    (r'apple', 'Apple'),
    (r'www\.steampowered\.com\(paypal\)|steam', 'Steam'),
    (r'facebook technologies ireland limited\(paypal\)|meta platforms technologies ireland limited\(paypal\)|oculus',
     'Meta（Oculus）'),
    (r'株式会社ソニー・インタラクティブエンタテイメント\(paypal\)|playstation store', 'PlayStation Store'),
    (r'スクウェア・エニックス アカウント\(amazon pay\)|スクエニ\(ff14月額\)|スクウェア・エニックス|スクエニ|ff14',
     'スクウェア・エニックス'),
    (r'dmm', 'DMM'),
    (r'オーケ[ー―]', 'オーケー'),
    (r'nintendo|任天堂', '任天堂'),
    (r'google', 'Google'),
    (r'youtube', 'YouTube'),
    (r'やまきし|ヤマキシ', 'ヤマキシ'),
    (r'uber ?eats', 'Uber Eats'),
    (r'縛りなしwi-?fi', '縛りなしWiFi'),
    (r'[ハバ]ックドラッ[グク]', 'ハックドラッグ'),
    (r'ウエルシア(?:薬局)?', 'ウエルシア'),
    (r'クリエイト(?:エス)?', 'クリエイトエス・ディー'),
    (r'相鉄ローゼン|ローゼン', '相鉄ローゼン'),
    (r'fit place(?: ?24)?', 'Fit Place 24'),
    (r'ケン[ダタ]ッキー', 'ケンタッキー'),
    (r'ipad分割(?:払い)?', 'iPad分割払い'),
    (r'アズレン', 'アズレン'),
    (r'chatgpt plus|openai', 'OpenAI'),
    (r'yahoo!ショッピング|yahoo|ヤフー', 'Yahoo!ショッピング'),
    (r'メルカリ', 'メルカリ'),
    (r'ビックカメラ', 'ビックカメラ'),
    (r'joshin', 'Joshin'),
    (r'楽天市場|楽天', '楽天市場'),
    (r'イオン', 'イオン'),
    (r'円ショップ|百円ショップ|百円', '100円ショップ'),
    (r'オリンピック', 'オリンピック'),
    (r'電気代|電気料', '電気料'),
    (r'ガス代|ガス料|ガス(?=\d+月|$)', 'ガス料'),
    (r'横浜水道|水道料|水道', '水道料'),
    (r'マック$', 'マクドナルド'),
    (r'711$', 'セブン-イレブン'),
]
COMPILED = [(re.compile(pattern), name) for pattern, name in RULES]
SUFFIX = re.compile(r'\((?:paypal|amazon pay)\)$', re.I)  # メール照合で付けた「（PayPal）」などは支払方法欄にある


def norm(text):
    return unicodedata.normalize('NFKC', text or '').casefold().strip()


def unify(partner):
    """(統一後の名前, メモへ移す文字) を返す。対象外なら (None, '')。"""
    key = norm(partner)
    for pattern, name in COMPILED:
        match = pattern.match(key)
        if match:
            rest = partner.strip()[match.end():] if len(partner.strip()) == len(key) else key[match.end():]
            rest = rest.strip(' 　-_・:：()（）')
            if name == 'Amazon' and 'デジタル' in key:
                rest = 'デジタル'
            if key.startswith(('ff14', 'chatgpt', 'steam deck')):
                rest = unicodedata.normalize('NFKC', partner).strip()  # 品目名そのものなのでメモに残す
            return name, rest
    if SUFFIX.search(key):
        return SUFFIX.sub('', unicodedata.normalize('NFKC', partner).strip()).strip(), ''
    return None, ''


def main(dry_run=False):
    manager = DataManager(json_dir=JSON_DIR)
    manager.load_settings()
    manager.load_data()
    changes, report = {}, collections.Counter()
    for key, rows in manager.data.items():
        new_rows = copy.deepcopy(rows)
        changed = False
        for row in new_rows:
            name, rest = unify(row[0])
            if name is None or (name == row[0] and not rest):
                continue
            report[(row[0], name, rest)] += 1
            row[0] = name
            if rest and rest not in row[2]:
                row[2] = f'{rest} {row[2]}'.strip() if row[2] else rest
            changed = True
        if changed:
            changes[key] = new_rows
    by_target = collections.defaultdict(list)
    for (old, new, rest), count in report.items():
        by_target[new].append((old, count, rest))
    lines = [f'# 支払先名の統一（{datetime.date.today()}）', '',
             f'- 変更した明細: {sum(report.values())}件・統一後の支払先 {len(by_target)}種類', '',
             '| 統一後 | 元の表記（件数） |', '|---|---|']
    for new in sorted(by_target, key=lambda n: -sum(c for _, c, _ in by_target[n])):
        olds = collections.Counter()
        for old, count, _ in by_target[new]:
            olds[old] += count
        lines.append(f'| {new} | ' + '、'.join(f'{o}（{c}）' for o, c in olds.most_common()) + ' |')
    output = os.path.join(JSON_DIR, 'mail_import', f'unify_names_{datetime.date.today():%Y%m%d}'
                          f'{"_dryrun" if dry_run else ""}.md')
    with open(output, 'w', encoding='utf-8') as stream:
        stream.write('\n'.join(lines) + '\n')
    if not dry_run:
        manager.apply_transaction_changes(changes)
    print(f'明細 {sum(report.values())}件 / 支払先 {len(by_target)}種類にそろえる → {output}')
    return report


if __name__ == '__main__':
    main(dry_run='--dry-run' in sys.argv)
