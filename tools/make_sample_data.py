"""動作確認用のテストデータを作る。本番の household_json には書き込まない。

使い方:
    python tools/make_sample_data.py                 # sample_data/ に今月まで6か月分を作成
    python tools/make_sample_data.py --months 12     # 12か月分
    python tools/make_sample_data.py --force         # 既存の sample_data/ を作り直す
    python main.py --data-dir sample_data            # テストデータでアプリを起動

含まれるもの:
    - 日々の支出（全分類・複数明細のセル・ポイント利用・支払方法・メモ）
    - 月の収入（給与・副収入・賞与、受取日つき）
    - 定期支払い（家賃・サブスク・携帯・分割払い・停止中）と、その自動登録明細
      （今月分は未確定のまま＝確認画面の確認用）
    - 追加した分類「ペット」、予算、重複候補の明細
    - 分類ごとの支払先リスト（既定の支払方法つき。例: オーケー → PayPay）
    - カードの締め日・引落日（三井住友カード: 15日締め翌月10日／楽天カード: 末日締め翌月27日）
    - 照合を試すための利用明細CSV（statements/ フォルダ）
        三井住友カード_先月.csv … 家計に無い利用2件・金額違い1件を含む（Shift_JIS）
        PayPay_先月.csv       … PayPayの取引履歴の形式
"""
import argparse
import calendar
import csv
import unicodedata
import datetime
import os
import random
import shutil
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from config import DefaultColumns, DEFAULT_JSON_DIR  # noqa: E402
from models.data_manager import DataManager  # noqa: E402
from models.transactions import validate  # noqa: E402

DEFAULT_OUTPUT = os.path.join(ROOT, 'sample_data')
COLUMNS = DefaultColumns.ITEMS + ['ペット']
METHODS = ['現金', '三井住友カード', '楽天カード', 'デビットカード', 'PayPay', '電子マネー', '口座振替']
CARD_RULES = {'三井住友カード': (15, 10, 1), '楽天カード': (31, 27, 1)}

# 分類ごとの (支払先, 最小額, 最大額, 1日あたりの発生率, よく使う支払方法)
SHOPS = {
    '交通': ([('JR東日本', 160, 1200), ('東京メトロ', 180, 330), ('タクシー', 900, 3800)], 0.55, 'PayPay'),
    '外食': ([('スターバックス', 450, 900), ('松屋', 480, 980), ('サイゼリヤ', 700, 2400),
             ('居酒屋 鳥貴族', 2500, 5200)], 0.45, '三井住友カード'),
    '食料品': ([('オーケー', 1200, 6800), ('イオン', 1200, 6800), ('セブンイレブン', 180, 1200),
              ('業務スーパー', 900, 4500), ('ライフ', 800, 5200)], 0.75, '三井住友カード'),
    '日用品・雑貨': ([('ダイソー', 110, 1650), ('マツモトキヨシ', 400, 3800), ('無印良品', 600, 4800)], 0.18, 'PayPay'),
    '通販': ([('Amazon', 980, 12800), ('楽天市場', 1500, 9800), ('ヨドバシ.com', 2200, 24800)], 0.12, '楽天カード'),
    'ゲーム関連': ([('Steam', 980, 7800), ('ニンテンドーeショップ', 1500, 7678)], 0.05, '三井住友カード'),
    '医療・美容': ([('〇〇クリニック', 1200, 4800), ('ヘアサロン', 4400, 8800), ('ドラッグストア', 600, 2800)], 0.06, '現金'),
    'イベント': ([('映画館', 1900, 3800), ('ライブチケット', 6800, 12000), ('旅行（宿泊）', 9800, 32000)], 0.04, '三井住友カード'),
    'ペット': ([('ペットショップ', 1800, 6800), ('動物病院', 3500, 12000)], 0.05, '三井住友カード'),
}
MEMOS = {'食料品': ['牛乳・卵', '野菜', '週末のまとめ買い', 'お弁当', ''],
         '外食': ['ランチ', '同僚と', '朝食', ''],
         '日用品・雑貨': ['洗剤', 'ティッシュ', '収納用品', ''],
         '通販': ['本', 'ケーブル類', '日用品の定期便', ''],
         'ペット': ['フード', 'ワクチン', '']}


def month_range(today, months):
    first = datetime.date(today.year, today.month, 1)
    for offset in range(months - 1, -1, -1):
        index = first.year * 12 + first.month - 1 - offset
        yield index // 12, index % 12 + 1


def add(data, key, row):
    data.setdefault(key, []).append(validate(row))


# 支払先ごとの既定の支払方法（無いものは分類の既定）
PARTNER_METHODS = {'オーケー': 'PayPay', 'セブンイレブン': 'PayPay', 'JR東日本': '電子マネー',
                   '東京メトロ': '電子マネー', 'タクシー': '現金', 'Amazon': '楽天カード', '楽天市場': '楽天カード'}


def method_for(category, partner):
    return PARTNER_METHODS.get(partner, SHOPS[category][2])


def build(manager, today, months, rng):
    manager.custom_columns = ['ペット']
    manager.payment_methods = METHODS[:]
    for method, rule in CARD_RULES.items():
        manager.payment_method_rules[method] = dict(zip(('closing_day', 'payment_day', 'month_offset'), rule))
    for category, (shops, _, _) in SHOPS.items():
        manager.partner_lists[category] = [{'name': partner, 'method': method_for(category, partner)}
                                           for partner, _, _ in shops]
    # 品名の学習辞書の例（レシートOCRで「ﾌﾞﾀｺﾏ」を「豚こま切れ」と直した状態）
    manager.item_aliases = {'ブタコマ': '豚こま切れ'}
    data = manager.data
    for year, month in month_range(today, months):
        last_day = calendar.monthrange(year, month)[1]
        days = min(last_day, today.day) if (year, month) == (today.year, today.month) else last_day
        for day in range(1, days + 1):
            for category, (shops, rate, method) in SHOPS.items():
                count = sum(rng.random() < rate for _ in range(2 if category == '食料品' else 1))
                for _ in range(count):
                    partner, low, high = rng.choice(shops)
                    amount = rng.randrange(low, high + 1, 10)
                    points = 0
                    if rng.random() < 0.12:  # ポイント利用（たまに全額ポイント）
                        points = amount if rng.random() < 0.15 else rng.randrange(10, max(20, amount // 3), 10)
                    pay = method_for(category, partner) if rng.random() < 0.85 else rng.choice(METHODS[:5])
                    if rng.random() < 0.04:
                        pay = ''  # 支払方法の入れ忘れ（照合で「支払方法が未設定」に出る）
                    memo = rng.choice(MEMOS.get(category, ['']))
                    add(data, f'{year}-{month}-{day}-{COLUMNS.index(category)}',
                        [partner, str(amount), memo, str(points), pay])
        # 収入（月単位・受取日つき）。今月は受取日を過ぎた分だけ
        income = []
        if (year, month) != (today.year, today.month) or today.day >= 25:
            income.append(['株式会社サンプル', str(rng.randrange(282000, 296000, 100)), '給与', '', '口座振替', '', '', '25'])
        if month in (6, 12) and ((year, month) != (today.year, today.month) or today.day >= 10):
            income.append(['株式会社サンプル', '420000', '賞与', '', '口座振替', '', '', '10'])
        if rng.random() < 0.5:
            income.append(['フリマアプリ', str(rng.randrange(800, 9800, 100)), '不用品の売上', '', 'PayPay', '', '',
                           str(rng.randint(1, days))])
        for row in income:
            add(data, f'{year}-{month}-0-{DefaultColumns.INCOME_COLUMN_INDEX}', row)

    # 明細一覧の「重複候補」表示の確認用（同じ日・支払先・金額の明細）
    year, month = today.year, today.month
    duplicate_day = max(1, min(3, today.day))
    key = f'{year}-{month}-{duplicate_day}-{COLUMNS.index("食料品")}'
    for _ in range(2):
        add(data, key, ['イオン', '2980', 'まとめ買い（重複の確認用）', '0', '三井住友カード'])

    # 予算（今月と先月）
    previous = datetime.date(year, month, 1) - datetime.timedelta(days=1)
    for y, m in ((year, month), (previous.year, previous.month)):
        manager.budgets[f'{y}-{m:02d}'] = {
            '0': 250000, str(COLUMNS.index('食料品')): 45000, str(COLUMNS.index('外食')): 18000,
            str(COLUMNS.index('交通')): 12000}

    # 定期支払い（開始日は作成期間の初月）
    first_year, first_month = next(month_range(today, months))
    start = datetime.date(first_year, first_month, 1).isoformat()
    manager.save_settings()
    for values in (
            dict(name='家賃', partner='〇〇不動産', amount='85000', day=27, method='口座振替',
                 kind='家賃', category='家賃・宿泊'),
            dict(name='動画配信', partner='Netflix', amount='1490', day=15, method='三井住友カード',
                 kind='サブスクリプション', category='サブスク'),
            dict(name='音楽配信', partner='Spotify', amount='980', day=3, method='楽天カード',
                 kind='サブスクリプション', category='サブスク'),
            dict(name='携帯電話', partner='ドコモ', amount='4800', day=20, method='口座振替',
                 kind='公共料金', category='光熱・通信'),
            dict(name='電気', partner='東京電力', amount='7200', day=8, method='口座振替',
                 kind='公共料金', category='光熱・通信'),
            dict(name='ノートPC', partner='Amazon', amount='9800', day=10, method='楽天カード',
                 kind='分割払い', category='通販', payment_count=12)):
        manager.save_subscription(start_date=start, **values)
    manager.save_subscription('ジム（休会中）', 'エニタイムフィットネス', '7678', 5, '三井住友カード',
                              start, enabled=False, kind='サブスクリプション', category='医療・美容')
    manager.generate_due_subscriptions(today)

    # 先月までの自動登録は確認済み（確定）、今月分は未確定のまま残す
    for key, rows in data.items():
        parsed = manager._parse_key(key)
        if parsed and parsed[:2] != (today.year, today.month):
            for row in rows:
                row[5] = ''
    # 公共料金は実際の額に修正した想定で少し変動させる
    for key, rows in data.items():
        for row in rows:
            if row[6] and row[0] in ('東京電力', 'ドコモ') and not row[5]:
                row[1] = str(int(row[1]) + rng.randrange(-900, 1500, 10))
    manager.transaction_partners = {row[0] for rows in data.values() for row in rows if row[0]}


def to_card_name(text):
    """カード明細風の表記（全角英数・カタカナ）にする。"""
    half = unicodedata.normalize('NFKC', text).upper()
    return ''.join(chr(ord(c) + 0xFEE0) if '!' <= c <= '~' else c for c in half)


def write_statements(manager, output, today, rng):
    """先月分の利用明細CSV（照合の確認用）を statements/ に作る。"""
    folder = os.path.join(output, 'statements')
    os.makedirs(folder, exist_ok=True)
    first = (datetime.date(today.year, today.month, 1) - datetime.timedelta(days=1)).replace(day=1)
    last = datetime.date(today.year, today.month, 1) - datetime.timedelta(days=1)
    in_range = lambda method: sorted((entry for entry in manager.reconcile_entries(method, first, last, 0)
                                      if entry['method'] == method and first <= entry['date'] <= last),
                                     key=lambda entry: entry['date'])
    # 三井住友カード: 家計の明細＋家計に無い利用2件、1件は金額違い
    rows = [[entry['date'].strftime('%Y/%m/%d'), to_card_name(entry['row'][0]), entry['amount']]
            for entry in in_range('三井住友カード')]
    if rows:
        rows[len(rows) // 2][2] += 120  # 金額違い（家計の入力ミス）
    rows.append([(first + datetime.timedelta(days=11)).strftime('%Y/%m/%d'), to_card_name('マクドナルド'), 690])
    rows.append([(first + datetime.timedelta(days=19)).strftime('%Y/%m/%d'), to_card_name('AMAZON PRIME'), 600])
    rows.sort()
    with open(os.path.join(folder, '三井住友カード_先月.csv'), 'w', encoding='cp932', newline='') as stream:
        writer = csv.writer(stream)
        writer.writerow(['テスト 太郎　様', '4980-00**-****-****', '三井住友カード'])
        for date, name, amount in rows:
            writer.writerow([date, name, amount, '１', '１', amount, ''])
        writer.writerow(['', '', '', '', '', sum(row[2] for row in rows), ''])
    # PayPay: 取引履歴の形式（チャージは対象外の行として含める）
    with open(os.path.join(folder, 'PayPay_先月.csv'), 'w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.writer(stream)
        writer.writerow(['取引日', '出金金額（円）', '入金金額（円）', '海外出金金額', '通貨', '変換レート', '利用国',
                         '取引内容', '取引先', '取引方法', '支払い区分', '利用者', '取引番号'])
        writer.writerow([f'{first:%Y/%m/%d} 08:00:00', '-', '10,000', '-', '-', '-', '-', 'チャージ', '銀行口座',
                         '-', '-', '本人', 'C0001'])
        for number, entry in enumerate(in_range('PayPay'), 1):
            writer.writerow([f"{entry['date']:%Y/%m/%d} 12:{number % 60:02d}:00", f"{entry['amount']:,}", '-', '-',
                             '-', '-', '-', '支払い', entry['row'][0], 'PayPay残高', '-', '本人', f'P{number:04d}'])
        writer.writerow([f'{last:%Y/%m/%d} 19:00:00', '880', '-', '-', '-', '-', '-', '支払い', 'ドトールコーヒー',
                         'PayPay残高', '-', '本人', 'P9999'])


def main(argv=None):
    parser = argparse.ArgumentParser(description='家計アプリのテストデータを作る')
    parser.add_argument('--output', default=DEFAULT_OUTPUT, help='作成先フォルダ（既定: sample_data）')
    parser.add_argument('--months', type=int, default=6, help='今月を含む月数（既定: 6）')
    parser.add_argument('--seed', type=int, default=2026, help='乱数の種（同じ値なら同じ内容）')
    parser.add_argument('--force', action='store_true', help='作成先が既にあれば削除して作り直す')
    args = parser.parse_args(argv)

    output = os.path.abspath(args.output)
    if os.path.normcase(output) == os.path.normcase(os.path.abspath(DEFAULT_JSON_DIR)):
        parser.error('本番のデータフォルダ（household_json）には作成できません。')
    if not 1 <= args.months <= 60:
        parser.error('--months は1〜60で指定してください。')
    if os.path.exists(output) and os.listdir(output):
        if not args.force:
            parser.error(f'{output} は空ではありません。作り直す場合は --force を付けてください。')
        shutil.rmtree(output)

    manager = DataManager(json_dir=output)
    manager.ROUTINE_SNAPSHOT_INTERVAL = 10 ** 9  # 作成中に復元ポイントを増やさない
    build(manager, datetime.date.today(), args.months, random.Random(args.seed))
    manager.save_data()
    manager.save_settings()
    write_statements(manager, output, datetime.date.today(), random.Random(args.seed + 1))
    shutil.rmtree(os.path.join(output, 'restore_points'), ignore_errors=True)

    count = sum(len(rows) for rows in manager.data.values())
    pending = sum(row[5] == '未確定' for rows in manager.data.values() for row in rows)
    print(f'テストデータを作成しました: {output}')
    print(f'  明細 {count}件（うち未確定 {pending}件）／{args.months}か月分／定期支払い {len(manager.subscriptions)}件')
    print(f'  照合用の利用明細CSV: {os.path.join(output, "statements")}')
    print(f'  起動: python main.py --data-dir "{output}"')


if __name__ == '__main__':
    main()
