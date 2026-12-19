"""支払先リスト・支払方法の締め日／引落日・学習した名前の対応表。

設定ファイル（settings.json）に保存する。分類は列番号ではなく分類名で持つので、
分類を追加・削除して列番号がずれても対応が崩れない。
"""
import calendar
import copy
import datetime
import unicodedata
from collections import Counter, defaultdict

from config import DefaultColumns
from models.transactions import cash_amount, is_pending

INCOME_CATEGORY = '収入'
END_OF_MONTH = 31  # 締め日・引落日の「末日」


def clean_name(text):
    """全角半角・前後の空白をそろえた名前（照合用ではなく表示用）。"""
    return ' '.join(unicodedata.normalize('NFKC', str(text or '')).split())


def name_key(text):
    """照合用のキー（全角半角・大文字小文字・空白の違いを無視）。"""
    return clean_name(text).replace(' ', '').casefold()


def add_months(year, month, months):
    index = year * 12 + month - 1 + months
    return index // 12, index % 12 + 1


def billing_difference(total, actual):
    """請求額が家計の合計に対して多いか少ないかを、月締めと同じ言葉で表示する。"""
    if actual is None:
        return '未入力'
    diff = actual - total
    if diff == 0:
        return '一致'
    return f'請求が{abs(diff):,}円{"多い" if diff > 0 else "少ない"}'


class MasterDataMixin:
    # 復元ポイントにも含める設定（旧形式の復元ポイントに無い場合は空として扱う）
    OPTIONAL_SETTINGS = ('partner_lists', 'payment_method_rules', 'item_aliases',
                         'statement_aliases', 'billing_actuals', 'import_profiles', 'closed_months',
                         'archived_payment_methods', 'reviewed_entries', 'category_costs')
    # PCごとの設定（メールの接続先など）。復元ポイントには含めない
    LOCAL_SETTINGS = ('mail_settings',)

    def _init_master_data(self):
        for name in self.OPTIONAL_SETTINGS + self.LOCAL_SETTINGS:
            setattr(self, name, {})

    def _load_master_data(self, settings):
        for name in self.OPTIONAL_SETTINGS + self.LOCAL_SETTINGS:
            value = settings.get(name)
            setattr(self, name, value if isinstance(value, dict) else {})

    def _master_data_settings(self):
        return {name: getattr(self, name) for name in self.OPTIONAL_SETTINGS + self.LOCAL_SETTINGS}

    def _save_master_item(self, mapping, key, value):
        """1項目だけ更新。変更がなければ書き込まず、失敗時はその項目だけ戻す。"""
        previous = mapping.get(key)
        if previous == value:
            return
        if value is None:
            mapping.pop(key)
        else:
            mapping[key] = value
        try:
            self.save_settings()
        except OSError:
            if previous is None:
                mapping.pop(key)
            else:
                mapping[key] = previous
            raise

    def _payment_links(self, name):
        for kind, values in (
            ('定期支払い', self.subscriptions),
            ('支払先', (entry for group in self.partner_lists.values() for entry in group)),
            ('利用先の学習', self.statement_aliases.values()),
            ('メール設定', [self.mail_settings]),
        ):
            for item in values:
                if item.get('method') == name:
                    yield kind, item

    def payment_method_links(self, name):
        counts = {}
        for kind, _ in self._payment_links(name):
            counts[kind] = counts.get(kind, 0) + 1
        return counts

    def archive_payment_method(self, name, replacement=''):
        """新規入力の候補から外す。過去の購入と請求の紐付けはそのまま残す。"""
        if name not in self.payment_methods:
            raise ValueError('支払方法が見つかりません。')
        if replacement and (replacement == name or replacement not in self.payment_methods):
            raise ValueError('変更先の支払方法を選択してください。')
        if not replacement and '定期支払い' in self.payment_method_links(name):
            raise ValueError('定期支払いで使用中のため、変更先を指定してください。')
        previous = {key: copy.deepcopy(getattr(self, key)) for key in (
            'archived_payment_methods', 'payment_methods', 'subscriptions', 'partner_lists',
            'statement_aliases', 'mail_settings')}
        self.archived_payment_methods[name] = self.payment_methods.index(name)
        self.payment_methods.remove(name)
        for _, item in self._payment_links(name):
            item['method'] = replacement
        try:
            self.save_settings()
        except OSError:
            for key, value in previous.items():
                setattr(self, key, value)
            raise

    def reactivate_payment_method(self, name):
        if name not in self.archived_payment_methods or name in self.payment_methods:
            raise ValueError('利用停止中の支払方法を選択してください。')
        index = self.archived_payment_methods.pop(name)
        self.payment_methods.insert(index, name)
        try:
            self.save_settings()
        except OSError:
            self.payment_methods.remove(name)
            self.archived_payment_methods[name] = index
            raise

    # ---------- 分類ごとの支払先リスト ----------
    def category_names(self):
        """支払先リストを持てる分類（日付列を除く全分類と「収入」）。"""
        return [INCOME_CATEGORY] + (DefaultColumns.ITEMS + self.custom_columns)[1:]

    def category_of_key(self, dict_key):
        parsed = self._parse_key(dict_key)
        if not parsed:
            return None
        if parsed[2] == 0:
            return INCOME_CATEGORY
        columns = DefaultColumns.ITEMS + self.custom_columns
        return columns[parsed[3]] if 0 < parsed[3] < len(columns) else None

    def partner_entries(self, category):
        return [dict(entry) for entry in self.partner_lists.get(category, [])]

    def partner_choices(self, category):
        return [entry['name'] for entry in self.partner_lists.get(category, [])]

    def set_partner_entries(self, category, entries):
        """分類の支払先リストを置き換えて保存する。entries は [{'name', 'method'}]。"""
        if category not in self.category_names():
            raise ValueError('分類が見つかりません。')
        cleaned, seen = [], set()
        for entry in entries:
            name = clean_name(entry.get('name', ''))
            if not name:
                raise ValueError('支払先の名前を入力してください。')
            key = name_key(name)
            if key in seen:
                raise ValueError(f'「{name}」が重複しています。')
            method = entry.get('method', '') or ''
            if method and method not in self.payment_methods:
                raise ValueError(f'支払方法「{method}」が登録されていません。')
            seen.add(key)
            cleaned.append({'name': name, 'method': method})
        self._save_master_item(self.partner_lists, category, cleaned or None)

    def default_method(self, partner, category=None):
        """支払先に紐づけた既定の支払方法。分類の指定があればその分類を優先する。"""
        key = name_key(partner)
        if not key:
            return ''
        categories = ([category] if category else []) + [
            name for name in self.partner_lists if name != category]
        for name in categories:
            for entry in self.partner_lists.get(name, []):
                if name_key(entry['name']) == key and entry.get('method'):
                    return entry['method']
        return ''

    def category_for_partner(self, partner):
        """支払先リストに登録されている分類（最初に見つかったもの）。"""
        key = name_key(partner)
        for category, entries in self.partner_lists.items():
            if any(name_key(entry['name']) == key for entry in entries):
                return category
        return None

    def partner_usage(self, category=None):
        """支払先管理を開いた時点の履歴。分類変更や複数追加のたびに全期間を読み直さない。"""
        names = self.category_names()
        methods = set(self.payment_methods)
        usage = defaultdict(dict)
        for _, _, day, column, rows in self.iter_cells():
            if day and not 0 < column < len(names):
                continue
            name = names[column if day else 0]
            if category is not None and name != category:
                continue
            counts = usage[name]
            for row in rows:
                partner = clean_name(row[0] if row else '')
                if not partner:
                    continue
                if partner not in counts:
                    counts[partner] = Counter()
                method = row[4] if len(row) > 4 and row[4] in methods else ''
                counts[partner][method] += 1
        return usage

    def partner_history(self, category, usage=None):
        """分類で使われた支払先と回数（リストへの追加候補）。多い順。"""
        if usage is None:
            usage = self.partner_usage(category)
        registered = {name_key(name) for name in self.partner_choices(category)}
        return sorted(((name, sum(counts.values())) for name, counts in usage.get(category, {}).items()
                       if name_key(name) not in registered), key=lambda item: (-item[1], item[0]))

    def _rename_category_in_master(self, old, new):
        if old in self.category_costs:
            self.category_costs[new] = self.category_costs.pop(old)
        if old in self.partner_lists:
            self.partner_lists[new] = self.partner_lists.pop(old)
        for alias in self.statement_aliases.values():
            if alias.get('category') == old:
                alias['category'] = new

    def _remove_category_from_master(self, name):
        self.category_costs.pop(name, None)
        self.partner_lists.pop(name, None)
        for alias in self.statement_aliases.values():
            if alias.get('category') == name:
                alias['category'] = ''

    def _remove_method_from_master(self, method):
        for entries in self.partner_lists.values():
            for entry in entries:
                if entry.get('method') == method:
                    entry['method'] = ''
        self.payment_method_rules.pop(method, None)
        for alias in self.statement_aliases.values():
            if alias.get('method') == method:
                alias['method'] = ''

    # ---------- 締め日・引落日 ----------
    def set_payment_rule(self, method, closing_day, payment_day, month_offset):
        """支払方法の締め日・引落日を設定する。closing_day=None で解除（即時払い）。"""
        if method not in self.payment_methods:
            raise ValueError('支払方法が見つかりません。')
        rule = None
        if closing_day is not None:
            closing_day, payment_day, month_offset = int(closing_day), int(payment_day), int(month_offset)
            if not 1 <= closing_day <= 31 or not 1 <= payment_day <= 31:
                raise ValueError('締め日・引落日は1〜31（31＝末日）で指定してください。')
            if month_offset not in (1, 2):
                raise ValueError('引落月は「翌月」か「翌々月」を選んでください。')
            rule = {'closing_day': closing_day, 'payment_day': payment_day, 'month_offset': month_offset}
        self._save_master_item(self.payment_method_rules, method, rule)

    def payment_date(self, method, purchase_date):
        """購入日から引落日を求める。締め日の設定が無い支払方法（現金など）はNone。"""
        rule = self.payment_method_rules.get(method)
        if not rule:
            return None
        year, month = purchase_date.year, purchase_date.month
        closing = min(rule['closing_day'], calendar.monthrange(year, month)[1])
        if purchase_date.day > closing:
            year, month = add_months(year, month, 1)
        year, month = add_months(year, month, rule['month_offset'])
        if year > datetime.MAXYEAR:
            return None
        day = min(rule['payment_day'], calendar.monthrange(year, month)[1])
        return datetime.date(year, month, day)

    @staticmethod
    def charged_amount(row):
        """カード等で実際に請求される額（利用前金額−ポイント。未確定も含む）。"""
        return cash_amount(row, include_pending=True)

    def _purchase_cells(self, first_month=None, last_month=None):
        """対象月を絞ってから収入以外のセルを列挙する。"""
        for year, month, day, column, rows in self.iter_cells():
            if (not day or first_month and (year, month) < first_month
                    or last_month and (year, month) > last_month):
                continue
            try:
                purchase = datetime.date(year, month, day)
            except ValueError:
                continue
            yield purchase, f'{year}-{month}-{day}-{column}', column, rows

    def _purchases(self, methods, first_month=None, last_month=None):
        for purchase, key, _, rows in self._purchase_cells(first_month, last_month):
            for index, row in enumerate(rows):
                if len(row) > 4 and row[4] in methods:
                    yield purchase, key, index, row

    def iter_method_entries(self, method):
        """(購入日, キー, 行番号, 行) を列挙する（収入は除く）。"""
        yield from self._purchases({method})

    def _billing_rows(self, first, last, method=None):
        rules = self.payment_method_rules
        if not rules or (method is not None and method not in rules):
            return
        methods = rules if method is None else {method}
        # 翌月・翌々月の引落。締め日を過ぎた購入は最大3か月前の分まで遡る。
        start = add_months(first.year, first.month, -3)
        end = add_months(last.year, last.month, -1)
        dates = {}
        for entry in self._purchases(methods, start, end):
            purchase, _, _, row = entry
            key = row[4], purchase
            if key not in dates:
                dates[key] = self.payment_date(*key)
            due = dates[key]
            if due is not None and first <= due <= last:
                yield row[4], due, entry

    def iter_invoices(self, first, last, method=None):
        for key, actual in self.billing_actuals.items():
            name, _, iso = key.rpartition('|')
            if not name or (method is not None and method != name):
                continue
            try:
                due = datetime.date.fromisoformat(iso)
            except ValueError:
                continue
            if first <= due <= last:
                yield name, due, actual

    def billing_totals(self, first, last):
        """月締め用に全カードを一度に集計。明細の保持や並べ替えは不要。"""
        totals = Counter()
        for method, due, entry in self._billing_rows(first, last):
            totals[method, due] += self.charged_amount(entry[3])
        bills = {key: (total, None) for key, total in totals.items()}
        for name, due, actual in self.iter_invoices(first, last):
            bills[name, due] = totals[name, due], actual
        return bills

    def billing_summary(self, method, first_payment, last_payment):
        """引落日ごとの {'date', 'entries', 'total', 'pending', 'actual'} を引落日順に返す。"""
        groups = defaultdict(lambda: {'entries': [], 'total': 0, 'pending': 0, 'actual': None})
        for _, due, actual in self.iter_invoices(first_payment, last_payment, method):
            groups[due]['actual'] = actual
        for _, due, entry in self._billing_rows(first_payment, last_payment, method):
            group = groups[due]
            row = entry[3]
            group['entries'].append(entry)
            group['total'] += self.charged_amount(row)
            group['pending'] += is_pending(row)
        for due, group in groups.items():
            group['date'] = due
            group['entries'].sort(key=lambda entry: (entry[0], entry[1]))
        return [groups[due] for due in sorted(groups)]

    @staticmethod
    def billing_key(method, due):
        return f'{method}|{due.isoformat()}'

    def set_billing_actual(self, method, due, amount):
        """カード会社の請求額（確認用）を記録する。amount=None で削除。"""
        self._save_master_item(self.billing_actuals, self.billing_key(method, due),
                               None if amount is None else int(amount))

    def reconcile_entries(self, method, first, last, margin_days=7):
        """照合に使う家計の明細: 指定の支払方法か支払方法が空欄の支出（期間の前後に余裕を持たせる）。"""
        start = datetime.date.fromordinal(max(1, first.toordinal() - margin_days))
        end = datetime.date.fromordinal(min(datetime.date.max.toordinal(), last.toordinal() + margin_days))
        entries = []
        columns = self.category_names()
        for date, key, column, rows in self._purchase_cells((start.year, start.month), (end.year, end.month)):
            if not start <= date <= end:
                continue
            category = columns[column] if 0 < column < len(columns) else ''
            for index, row in enumerate(rows):
                row_method = row[4] if len(row) > 4 else ''
                if row_method in (method, ''):
                    entries.append({'date': date, 'amount': self.charged_amount(row), 'method': row_method,
                                    'key': key, 'index': index, 'row': row, 'category': category})
        return entries

    # ---------- 学習した名前 ----------
    def learn_item_alias(self, raw, preferred):
        """レシートの品名（整形後）→ 利用者が直した名前、を覚える。"""
        key, preferred = name_key(raw), clean_name(preferred)
        if not key or not preferred or name_key(preferred) == key:
            return False
        if self.item_aliases.get(key) == preferred:
            return False
        self.item_aliases[key] = preferred
        return True

    def learn_statement_alias(self, description, partner, category, method):
        """明細の利用先名 → 家計の支払先・分類・支払方法、を覚える。"""
        key = name_key(description)
        if not key:
            return False
        value = {'partner': clean_name(partner), 'category': category or '', 'method': method or ''}
        if self.statement_aliases.get(key) == value:
            return False
        self.statement_aliases[key] = value
        return True

    def statement_alias(self, description):
        return dict(self.statement_aliases.get(name_key(description), {}))
