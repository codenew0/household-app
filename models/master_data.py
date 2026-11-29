"""支払先リスト・支払方法の締め日／引落日・学習した名前の対応表。

設定ファイル（settings.json）に保存する。分類は列番号ではなく分類名で持つので、
分類を追加・削除して列番号がずれても対応が崩れない。
"""
import calendar
import copy
import datetime
import unicodedata

from config import DefaultColumns, parse_amount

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


class MasterDataMixin:
    # 復元ポイントにも含める設定（旧形式の復元ポイントに無い場合は空として扱う）
    OPTIONAL_SETTINGS = ('partner_lists', 'payment_method_rules', 'item_aliases',
                         'statement_aliases', 'billing_actuals', 'import_profiles')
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

    def _save_settings_or_restore(self, names):
        """設定を保存し、失敗したら指定した属性を元に戻す。"""
        previous = {name: copy.deepcopy(getattr(self, name)) for name in names}
        try:
            self.save_settings()
        except OSError:
            for name, value in previous.items():
                setattr(self, name, value)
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
            if name_key(name) in seen:
                raise ValueError(f'「{name}」が重複しています。')
            method = entry.get('method', '') or ''
            if method and method not in self.payment_methods:
                raise ValueError(f'支払方法「{method}」が登録されていません。')
            seen.add(name_key(name))
            cleaned.append({'name': name, 'method': method})
        previous = copy.deepcopy(self.partner_lists)
        if cleaned:
            self.partner_lists[category] = cleaned
        else:
            self.partner_lists.pop(category, None)
        try:
            self.save_settings()
        except OSError:
            self.partner_lists = previous
            raise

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

    def partner_history(self, category):
        """分類で使われた支払先と回数（リストへの追加候補）。多い順。"""
        counts = {}
        for key, rows in self.data.items():
            if self.category_of_key(key) != category:
                continue
            for row in rows:
                name = clean_name(row[0] if row else '')
                if name:
                    counts[name] = counts.get(name, 0) + 1
        registered = {name_key(name) for name in self.partner_choices(category)}
        return sorted(((name, count) for name, count in counts.items()
                       if name_key(name) not in registered), key=lambda item: (-item[1], item[0]))

    def _rename_category_in_master(self, old, new):
        if old in self.partner_lists:
            self.partner_lists[new] = self.partner_lists.pop(old)
        for alias in self.statement_aliases.values():
            if alias.get('category') == old:
                alias['category'] = new

    def _remove_category_from_master(self, name):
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
        previous = copy.deepcopy(self.payment_method_rules)
        if closing_day is None:
            self.payment_method_rules.pop(method, None)
        else:
            closing_day, payment_day, month_offset = int(closing_day), int(payment_day), int(month_offset)
            if not 1 <= closing_day <= 31 or not 1 <= payment_day <= 31:
                raise ValueError('締め日・引落日は1〜31（31＝末日）で指定してください。')
            if month_offset not in (1, 2):
                raise ValueError('引落月は「翌月」か「翌々月」を選んでください。')
            self.payment_method_rules[method] = {
                'closing_day': closing_day, 'payment_day': payment_day, 'month_offset': month_offset}
        try:
            self.save_settings()
        except OSError:
            self.payment_method_rules = previous
            raise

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
        day = min(rule['payment_day'], calendar.monthrange(year, month)[1])
        return datetime.date(year, month, day)

    @staticmethod
    def charged_amount(row):
        """カード等で実際に請求される額（利用前金額−ポイント。未確定も含む）。"""
        return parse_amount(row[1]) - parse_amount(row[3] if len(row) > 3 else 0)

    def iter_method_entries(self, method):
        """(購入日, キー, 行番号, 行) を列挙する（収入は除く）。"""
        for year, month, day, column, rows in self.iter_cells():
            if day == 0:
                continue
            try:
                purchase = datetime.date(year, month, day)
            except ValueError:
                continue
            for index, row in enumerate(rows):
                if len(row) > 4 and row[4] == method:
                    yield purchase, f'{year}-{month}-{day}-{column}', index, row

    def billing_summary(self, method, first_payment, last_payment):
        """引落日ごとの {'date', 'entries', 'total', 'pending', 'actual'} を引落日順に返す。"""
        groups = {}
        for purchase, key, index, row in self.iter_method_entries(method):
            due = self.payment_date(method, purchase)
            if due is None or not first_payment <= due <= last_payment:
                continue
            group = groups.setdefault(due, {'date': due, 'entries': [], 'total': 0, 'pending': 0})
            group['entries'].append((purchase, key, index, row))
            group['total'] += self.charged_amount(row)
            group['pending'] += len(row) > 5 and row[5] == '未確定'
        for due, group in groups.items():
            group['entries'].sort(key=lambda entry: (entry[0], entry[1]))
            group['actual'] = self.billing_actuals.get(self.billing_key(method, due))
        return [groups[due] for due in sorted(groups)]

    @staticmethod
    def billing_key(method, due):
        return f'{method}|{due.isoformat()}'

    def set_billing_actual(self, method, due, amount):
        """カード会社の請求額（確認用）を記録する。amount=None で削除。"""
        previous = copy.deepcopy(self.billing_actuals)
        if amount is None:
            self.billing_actuals.pop(self.billing_key(method, due), None)
        else:
            self.billing_actuals[self.billing_key(method, due)] = int(amount)
        try:
            self.save_settings()
        except OSError:
            self.billing_actuals = previous
            raise

    def reconcile_entries(self, method, first, last, margin_days=7):
        """照合に使う家計の明細: 指定の支払方法か支払方法が空欄の支出（期間の前後に余裕を持たせる）。"""
        start = first - datetime.timedelta(days=margin_days)
        end = last + datetime.timedelta(days=margin_days)
        entries = []
        for year, month, day, column, rows in self.iter_cells():
            if day == 0:
                continue
            try:
                date = datetime.date(year, month, day)
            except ValueError:
                continue
            if not start <= date <= end:
                continue
            key = f'{year}-{month}-{day}-{column}'
            for index, row in enumerate(rows):
                row_method = row[4] if len(row) > 4 else ''
                if row_method in (method, ''):
                    entries.append({'date': date, 'amount': self.charged_amount(row), 'method': row_method,
                                    'key': key, 'index': index, 'row': row,
                                    'category': self.category_of_key(key) or ''})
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
