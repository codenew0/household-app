"""入力支援、予算、未確定処理、復元用スナップショット。"""
import calendar
import copy
import datetime
import json
import os
import re
import time
import uuid
from collections import Counter
from config import DefaultColumns, parse_amount
from models.transactions import normalize, cash_amount, is_pending


_JSON_STRING = r'("(?:[^"\\]|\\.)*")'
RESTORE_HEADER = {
    'version': re.compile(r'^\s*"version":\s*(\d+)', re.M),
    'label': re.compile(r'^\s*"label":\s*' + _JSON_STRING, re.M),
    'created': re.compile(r'^\s*"created":\s*' + _JSON_STRING, re.M),
    'count': re.compile(r'^\s*"count":\s*(\d+)', re.M),
}


class ProductivityMixin:
    MAX_RESTORE_POINTS = 50
    REQUIRED_SETTINGS = ('custom_columns', 'transaction_partners', 'subscriptions',
                       'payment_methods', 'subscription_runs', 'budgets')

    @property
    def SETTINGS_FIELDS(self):
        # 必須の設定と、後から追加した設定（支払先リスト・締め日など。master_data）
        return self.REQUIRED_SETTINGS + getattr(self, 'OPTIONAL_SETTINGS', ())

    # 通常のセル編集は数分に1回だけ復元ポイントを作る（毎回全データを書き出すと重い）。
    ROUTINE_SNAPSHOT_LABEL = '明細変更の直前'
    ROUTINE_SNAPSHOT_INTERVAL = 300

    def _restore_state(self, label, source=None):
        source = source or self
        # 一覧表示は先頭だけ読むので、件数はdataより前に置く。
        return {'version': 1, 'label': label, 'created': datetime.datetime.now().isoformat(),
                'count': sum(map(len, source.data.values())),
                'data': source.data,
                'settings': {name: sorted(getattr(source, name))
                             if isinstance(getattr(source, name), set) else getattr(source, name)
                             for name in self.SETTINGS_FIELDS}}

    def snapshot(self, label, from_disk=False):
        """復元ポイントを保存してパスを返す。間引いた場合はNone。"""
        now = time.monotonic()
        if label == self.ROUTINE_SNAPSHOT_LABEL:
            last = getattr(self, '_last_routine_snapshot', None)
            if last is not None and now - last < self.ROUTINE_SNAPSHOT_INTERVAL:
                return None
        source = self
        if from_disk:
            # 呼び出し側がメモリを先に変更している場合でも、保存済みの状態を残す。
            source = type(self)(json_dir=self.JSON_DIR,
                                settings_file=self.SETTINGS_FILE,
                                data_root_dir=self.DATA_ROOT_DIR)
            source.load_settings()
            source.load_data()
        path = os.path.join(self.JSON_DIR, 'restore_points',
                            datetime.datetime.now().strftime('%Y%m%d_%H%M%S_%f') + '_' + uuid.uuid4().hex[:6] + '.json')
        self._write_json(path, self._restore_state(label, source))
        if label == self.ROUTINE_SNAPSHOT_LABEL:
            self._last_routine_snapshot = now
        self._prune_restore_points()
        return path

    def _prune_restore_points(self):
        """復元ポイントが増え続けないよう、古いものから削除する。"""
        folder = os.path.join(self.JSON_DIR, 'restore_points')
        if not os.path.isdir(folder):
            return
        names = sorted(name for name in os.listdir(folder) if name.endswith('.json'))
        for name in names[:-self.MAX_RESTORE_POINTS]:
            try:
                os.remove(os.path.join(folder, name))
            except OSError:
                pass

    def _restore_files(self):
        folder = os.path.join(self.JSON_DIR, 'restore_points')
        if os.path.isdir(folder):
            yield from (os.path.join(folder, name) for name in os.listdir(folder))
        # 終了時バックアップも同じ形式なので一覧に含める。
        for directory, _, names in os.walk(os.path.join(self.JSON_DIR, 'backups')):
            yield from (os.path.join(directory, name) for name in names)

    def restore_points(self):
        """(パス, 作成日時, 操作名, 明細数) を新しい順に返す。"""
        result = []
        for path in self._restore_files():
            if not path.endswith('.json'):
                continue
            try:
                with open(path, encoding='utf-8') as stream:
                    head = stream.read(2048)
                    fields = {name: RESTORE_HEADER[name].search(head) for name in RESTORE_HEADER}
                    if all(fields.values()):
                        if int(fields['version'].group(1)) != 1:
                            continue
                        result.append((path, json.loads(fields['created'].group(1)),
                                       json.loads(fields['label'].group(1)), int(fields['count'].group(1))))
                        continue
                    stream.seek(0)
                    value = json.load(stream)  # 件数を持たない旧形式
                if value.get('version') != 1:
                    continue
                result.append((path, value['created'], value['label'], sum(map(len, value['data'].values()))))
            except (OSError, ValueError, KeyError, TypeError, AttributeError):
                continue
        return sorted(result, key=lambda point: point[1], reverse=True)

    def restore_snapshot(self, path):
        with open(path, encoding='utf-8') as stream:
            state = json.load(stream)
        if state.get('version') != 1 or not isinstance(state.get('data'), dict):
            raise ValueError('復元データの形式が不正です。')
        for key, rows in state['data'].items():
            if not self._parse_key(key):
                raise ValueError('復元データの日付キーが不正です。')
            # 金額の厳密な検証はしない。古い不正行が1件あっても復元できるようにする。
            if not isinstance(rows, list) or not all(isinstance(row, (list, tuple)) for row in rows):
                raise ValueError('復元データの明細が不正です。')
        settings = state.get('settings')
        if not isinstance(settings, dict) or any(name not in settings for name in self.REQUIRED_SETTINGS):
            raise ValueError('復元データの設定が不足しています。')
        months = {parsed[:2] for key in set(self.data) | set(state['data'])
                  if (parsed := self._parse_key(key))}
        # 読めない月でも、元ファイルを .corrupt_* に退避済みなら復元で上書きしてよい。
        self.ensure_writable({m for m in months if m not in self.corrupt_backups})
        self.snapshot('復元操作の直前')
        previous_data = copy.deepcopy(self.data)
        previous_settings = {name: copy.deepcopy(getattr(self, name)) for name in self.SETTINGS_FIELDS}
        released = {m: self.unreadable_months.pop(m) for m in months if m in self.unreadable_months}
        try:
            self.data = {key: [normalize(row) for row in rows] for key, rows in state['data'].items()}
            for name in self.SETTINGS_FIELDS:
                # 旧形式の復元ポイントに無い設定（支払先リストなど）は空にする
                value = settings.get(name, type(previous_settings[name])())
                setattr(self, name, set(value) if isinstance(previous_settings[name], set) else value)
            for year, month in months:
                self._save_complete_month(year, month)
            self.save_settings()
        except Exception as error:
            self.data = previous_data
            for name, value in previous_settings.items():
                setattr(self, name, value)
            self.unreadable_months.update(released)
            try:
                for year, month in months - set(self.unreadable_months):
                    self._save_complete_month(year, month)
                self.save_settings()
            except Exception as restore_error:
                raise OSError('復元に失敗し、元の状態の書き戻しにも失敗しました。\n'
                              '「復元操作の直前」の復元ポイントから戻してください。\n'
                              f'{error}\n{restore_error}') from error
            raise

    def edit_entries(self, references, action):
        """一覧の参照は(key, index, 元の行)。古い画面からの更新を拒否する。"""
        if action not in ('confirm', 'delete'):
            raise ValueError('操作が不正です。')
        references = list(references)
        if not references:
            return
        seen = set()
        for key, index, row in references:
            if (type(index) is not int or index < 0
                    or index >= len(self.data.get(key, []))
                    or self.data[key][index] != row or (key, index) in seen):
                raise ValueError('明細が更新されています。一覧を再表示してください。')
            seen.add((key, index))
        previous = copy.deepcopy(self.data)
        self.snapshot('明細の' + ('一括確定' if action == 'confirm' else '削除') + '直前')
        try:
            for key, index, row in sorted(references, key=lambda value: (value[0], -value[1])):
                if action == 'confirm':
                    value = normalize(row)
                    value[5] = ''
                    self.data[key][index] = value
                elif action == 'delete':
                    del self.data[key][index]
                else:
                    raise ValueError('操作が不正です。')
            self.save_transactions({key for key, _, _ in references}, create_snapshot=False)
        except Exception:
            self.data = previous
            try:
                self.save_transactions({key for key, _, _ in references}, create_snapshot=False)
            except OSError:
                pass  # 元の例外を優先して通知する。直前の復元ポイントは保存済み。
            raise

    def partner_suggestion(self, partner):
        choices = []
        for key, rows in self.data.items():
            parsed = self._parse_key(key)
            if not parsed or parsed[2] == 0:
                continue
            for row in rows:
                value = normalize(row)
                if value[0] == partner and not is_pending(value):
                    choices.append((parsed[3], value[4]))
        return Counter(choices).most_common(1)[0][0] if choices else None

    def iter_cells(self, year=None, month=None):
        """(年, 月, 日, 列, 明細リスト) を列挙する。不正なキーは飛ばす。"""
        for key, rows in self.data.items():
            parsed = self._parse_key(key)
            if not parsed:
                continue
            if (year is not None and parsed[0] != year) or (month is not None and parsed[1] != month):
                continue
            yield (*parsed, rows)

    def cell_total(self, key):
        """1セルの確定済み支払額。"""
        return sum(cash_amount(row) for row in self.data.get(key, []))

    def daily_spending(self, year, month):
        """{(日, 列): 確定済み支払額}。日=0（収入）は含めない。"""
        totals = Counter()
        for _, _, day, column, rows in self.iter_cells(year, month):
            if day > 0:
                totals[(day, column)] += sum(cash_amount(row) for row in rows)
        return totals

    def monthly_spending(self, year, month):
        """{列: 確定済み支払額}。"""
        totals = Counter()
        for (_, column), amount in self.daily_spending(year, month).items():
            totals[column] += amount
        return totals

    def monthly_income(self, year, month):
        return self.cell_total(f'{year}-{month}-0-{DefaultColumns.INCOME_COLUMN_INDEX}')

    def subscription_forecast(self, today=None):
        """有効な定期支払いと、今日以降の次回支払日を返す。"""
        today = today or datetime.date.today()
        result = []
        for item in self.subscriptions:
            values = self.recurring_payment_values(item)
            if not values['enabled']:
                continue
            skip_through = datetime.date.fromisoformat(values['skip_through']) if values.get('skip_through') else None
            for _, due in self.iter_recurring_payment_dates(values):
                if skip_through and due <= skip_through:
                    continue
                if due >= today:
                    result.append((values, due))
                    break
        return result

    def recurring_payment_year_total(self, today=None):
        """今日から12か月間に予定されている定期支払いの合計。"""
        today = today or datetime.date.today()
        through_month = self._add_months(datetime.date(today.year, today.month, 1), 12)
        through = datetime.date(
            through_month.year, through_month.month,
            min(today.day, calendar.monthrange(through_month.year, through_month.month)[1]))
        total = 0
        for raw in self.subscriptions:
            item = self.recurring_payment_values(raw)
            if not item['enabled']:
                continue
            skip_through = datetime.date.fromisoformat(item['skip_through']) if item.get('skip_through') else None
            total += sum(int(item['amount']) for _, due in self.iter_recurring_payment_dates(item, through)
                         if today <= due < through and (not skip_through or due > skip_through))
        return total

    def duplicate_candidates(self, imported, include_existing=True):
        seen = set()
        for year, month, day, _, rows in (self.iter_cells() if include_existing else []):
            for row in rows:
                value = normalize(row)
                seen.add(((year, month, day), value[0], parse_amount(value[1])))
        matches = []
        for key, rows in imported.items():
            date = self._parse_key(key)[:3]
            for row in rows:
                value = normalize(row)
                signature = (date, value[0], parse_amount(value[1]))
                if signature in seen:
                    matches.append((key, value))
                seen.add(signature)
        return matches
