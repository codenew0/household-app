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
from config import DefaultColumns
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
    # 支払先の履歴（旧 transaction_partners）は明細から作るので設定に含めない
    REQUIRED_SETTINGS = ('custom_columns', 'subscriptions',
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

    def restore_snapshot(self, path, *, include_closed=False):
        with open(path, encoding='utf-8') as stream:
            state = json.load(stream)
        if not isinstance(state, dict) or state.get('version') != 1 or not isinstance(state.get('data'), dict):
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
        for name in self.SETTINGS_FIELDS:
            expected = list if name == 'subscription_runs' else type(getattr(self, name))
            if name in settings and not isinstance(settings[name], expected):
                raise ValueError(f'復元データの設定形式が不正です（{name}）。')
        months = {parsed[:2] for key in set(self.data) | set(state['data'])
                  if (parsed := self._parse_key(key))}
        if self.closed_months and not include_closed:
            raise OSError('締め済みの月があります。全体を復元する前に月締めを解除してください。')
        # 読めない月でも、元ファイルを .corrupt_* に退避済みなら復元で上書きしてよい。
        self.ensure_writable({m for m in months if m not in self.corrupt_backups}, include_closed=include_closed)
        self.snapshot('復元操作の直前')
        # 復元時は明細辞書を丸ごと差し替えるため、元の辞書はそのまま保持できる。
        previous_data = self.data
        previous_settings = {name: copy.deepcopy(getattr(self, name)) for name in self.SETTINGS_FIELDS}
        released = {m: self.unreadable_months.pop(m) for m in months if m in self.unreadable_months}
        try:
            self.data = {key: [normalize(row) for row in rows] for key, rows in state['data'].items()}
            for name in self.SETTINGS_FIELDS:
                # 旧形式の復元ポイントに無い設定（支払先リストなど）は空にする
                value = settings.get(name, type(previous_settings[name])())
                setattr(self, name, set(value) if isinstance(previous_settings[name], set) else value)
            # 復元される締め状態は、月ファイルを書き終えてから適用する。
            restored_locks = self.closed_months
            self.closed_months = {}
            self._save_complete_months(months)
            self.closed_months = restored_locks
            self.save_settings()
            self.corrupt_backups.difference_update(released)
            self.last_subscription_check = None
        except Exception as error:
            self.data = previous_data
            for name, value in previous_settings.items():
                setattr(self, name, value)
            self.unreadable_months.update(released)
            try:
                locks, self.closed_months = self.closed_months, {}
                try:
                    self._save_complete_months(months - set(self.unreadable_months))
                finally:
                    self.closed_months = locks
                self.save_settings()
            except Exception as restore_error:
                raise OSError('復元に失敗し、元の状態の書き戻しにも失敗しました。\n'
                              '「復元操作の直前」の復元ポイントから戻してください。\n'
                              f'{error}\n{restore_error}') from error
            raise

    def edit_entries(self, references, action, **updates):
        """一括変更を1回で保存し、Undo用の元データと変更後の選択位置を返す。"""
        from models.ledger import plan_edits
        changes, selected = plan_edits(self, references, action, **updates)
        if not changes:
            return [], selected
        labels = {'confirm': '一括確定', 'delete': '削除', 'edit': '一括変更'}
        previous = self.apply_transaction_changes(
            changes, snapshot_label=f'明細の{labels[action]}直前')
        return previous, selected

    def partner_suggestion(self, partner):
        return self.partner_suggestions([partner]).get(partner)

    def partner_suggestions(self, partners):
        """支払先ごとの最頻 (分類, 支払方法) を1回の走査で求める。"""
        counts = {partner: Counter() for partner in partners}
        if not counts:
            return {}
        for _, _, day, column, rows in self.iter_cells():
            if not day:
                continue
            for row in rows:
                partner = row[0] if row else ''
                if partner in counts and not is_pending(row):
                    counts[partner][column, row[4] if len(row) > 4 else ''] += 1
        return {partner: max(choices, key=choices.get)
                for partner, choices in counts.items() if choices}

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
        for _, _, day, column, rows in self.iter_cells(year, month):
            if day > 0:
                totals[column] += sum(map(cash_amount, rows))
        return totals

    def monthly_income(self, year, month):
        return self.cell_total(f'{year}-{month}-0-{DefaultColumns.INCOME_COLUMN_INDEX}')

    def automatic_ids(self):
        return {row[6] for rows in self.data.values() for row in rows if len(row) > 6 and row[6]}

    def pending_schedule(self, item, start, through=None, *, existing=None):
        """新たに登録できる回だけを返す。既存明細の走査は候補があるときだけ。"""
        if not item['enabled']:
            return
        for number, due in self.iter_recurring_payment_dates(item, through, since=start):
            if (due.isoformat() <= item['skip_through']
                    or (due.year, due.month) in self.unreadable_months
                    or self.is_closed(due.year, due.month)):
                continue
            occurrence = f"{item['id']}:{due.year}-{due.month:02d}"
            if occurrence in self.subscription_runs or (existing is not None and occurrence in existing):
                continue
            yield number, due, occurrence

    def subscription_forecast(self, today=None, *, existing=None):
        """次に自動登録される日。すでに登録した当日分は含めない。"""
        today = today or datetime.date.today()
        result = []
        if existing is None and self.subscriptions:
            existing = self.automatic_ids()
        for raw in self.subscriptions:
            item = self.recurring_payment_values(raw)
            upcoming = next(self.pending_schedule(item, today, existing=existing), None)
            if upcoming:
                result.append((item, upcoming[1]))
        return result

    def recurring_payment_year_total(self, today=None, *, existing=None):
        """今日から12か月間の未登録の予定額。"""
        today = today or datetime.date.today()
        if today.year == 9999:
            end = datetime.date.max
        else:
            last_day = calendar.monthrange(today.year + 1, today.month)[1]
            end = today.replace(year=today.year + 1, day=min(today.day, last_day)) - datetime.timedelta(days=1)
        if existing is None and self.subscriptions:
            existing = self.automatic_ids()
        items = map(self.recurring_payment_values, self.subscriptions)
        return sum(int(item['amount']) for item in items
                   for _ in self.pending_schedule(item, today, end, existing=existing))

    def duplicate_candidates(self, imported, include_existing=True):
        from models.review import duplicate_positions
        return [(key, normalize(imported[key][index]))
                for key, index in duplicate_positions(self, imported, include_existing)]
