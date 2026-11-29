"""明細の取り込み・照合: カード会社のCSVや利用通知メールを読み、家計の明細と突き合わせる。

- 入力漏れの候補: カードの明細にあるが家計に無いもの → その場で家計に追加できる
- 支払方法が未設定: 金額・日付が一致したが、家計の明細の支払方法が空欄のもの
- 家計のみ: 家計にあるがカードの明細に無いもの（支払方法の間違い・二重入力など）
"""
import copy
import datetime
import queue
import threading
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from config import DefaultColumns
from models.master_data import INCOME_CATEGORY, clean_name
from models.statements import (PRESET_PROFILES, parse_csv_rows, parse_profile_csv, parse_smbc_csv,
                               read_text, reconcile)
from models.transactions import validate
from ui.base_dialog import BaseDialog
from ui.form_widgets import setup_form_styles
from utils import mail_fetch


def _tree(parent, columns, height=12):
    tree = ttk.Treeview(parent, columns=[key for key, _, _ in columns], show='headings',
                        selectmode='extended', height=height)
    for key, title, width in columns:
        tree.heading(key, text=title)
        tree.column(key, width=width, anchor='w' if key in ('description', 'partner', 'memo') else 'center')
    scrollbar = ttk.Scrollbar(parent, orient='vertical', command=tree.yview)
    tree.configure(yscrollcommand=scrollbar.set)
    tree.grid(row=0, column=0, sticky='nsew')
    scrollbar.grid(row=0, column=1, sticky='ns')
    parent.rowconfigure(0, weight=1)
    parent.columnconfigure(0, weight=1)
    return tree


class ReconcileDialog(BaseDialog):
    def __init__(self, parent, app):
        super().__init__(parent, '明細の取り込み・照合（入力漏れの確認）', 1100, 720)
        self.app = app
        self.manager = app.data_manager
        self.statement = []
        self.results = None
        self.mail_queue = queue.Queue()
        setup_form_styles(self)
        self.configure(bg='#f5f7fb')
        self.columnconfigure(0, weight=1)
        self.rowconfigure(3, weight=1)

        bar = ttk.Frame(self, style='Form.TFrame')
        bar.grid(row=0, column=0, sticky='ew', padx=14, pady=(12, 4))
        ttk.Label(bar, text='照合する支払方法', style='Form.TLabel').pack(side='left')
        self.method = ttk.Combobox(bar, state='readonly', width=18, values=self.manager.payment_methods)
        self.method.pack(side='left', padx=(6, 14))
        self.method.bind('<<ComboboxSelected>>', lambda e: self.run())
        ttk.Label(bar, text='日付のずれ（±日）', style='Form.TLabel').pack(side='left')
        self.tolerance = ttk.Spinbox(bar, from_=0, to=10, width=4, command=self.run)
        self.tolerance.set(3)
        self.tolerance.pack(side='left', padx=6)
        self.tolerance.bind('<Return>', lambda e: self.run())

        load = ttk.Frame(self, style='Form.TFrame')
        load.grid(row=1, column=0, sticky='ew', padx=14, pady=4)
        for text, command, style in (('三井住友カードのCSVを読み込む…', self.load_smbc, 'Primary'),
                                     ('その他のCSV（PayPayなど）…', self.load_other_csv, 'Secondary'),
                                     ('利用通知メールから取得', self.fetch_mail, 'Primary'),
                                     ('メールの設定…', self.mail_settings, 'Secondary')):
            ttk.Button(load, text=text, command=command, style=f'{style}.Form.TButton').pack(side='left', padx=(0, 6))

        self.status = ttk.Label(self, text='カード会社のサイトから利用明細のCSVをダウンロードして読み込むか、'
                                           '利用通知メールを取得してください。', style='Form.TLabel', foreground='#475569')
        self.status.grid(row=2, column=0, sticky='w', padx=14, pady=(4, 6))

        self.tabs = ttk.Notebook(self)
        self.tabs.grid(row=3, column=0, sticky='nsew', padx=14)
        self.pages = {}
        specs = {
            'missing': ('入力漏れの候補', [('date', '利用日', 100), ('description', '利用先（明細）', 260),
                                       ('amount', '金額', 100), ('guess', '追加先の候補', 260)]),
            'blank': ('支払方法が未設定', [('date', '家計の日付', 100), ('partner', '支払先', 200),
                                      ('amount', '金額', 100), ('description', '明細の利用先', 260)]),
            'extra': ('家計のみ（明細に無い）', [('date', '家計の日付', 100), ('category', '分類', 120),
                                          ('partner', '支払先', 220), ('amount', '請求額', 100), ('memo', 'メモ', 260)]),
            'matched': ('一致', [('date', '利用日', 100), ('description', '利用先（明細）', 260),
                               ('amount', '金額', 100), ('partner', '家計の支払先', 220)]),
        }
        self.trees = {}
        for key, (title, columns) in specs.items():
            page = ttk.Frame(self.tabs, style='Form.TFrame', padding=6)
            self.tabs.add(page, text=title)
            self.pages[key] = (page, title)
            self.trees[key] = _tree(page, columns)
        self.trees['missing'].bind('<Double-1>', lambda e: self.add_missing())
        self.trees['extra'].bind('<Double-1>', lambda e: self.navigate('extra'))
        self.trees['blank'].bind('<Double-1>', lambda e: self.navigate('blank'))

        actions = ttk.Frame(self, style='Form.TFrame')
        actions.grid(row=4, column=0, sticky='ew', padx=14, pady=10)
        ttk.Button(actions, text='入力漏れを家計に追加…', style='Primary.Form.TButton',
                   command=self.add_missing).pack(side='left')
        ttk.Button(actions, text='選択した明細の支払方法を設定', style='Secondary.Form.TButton',
                   command=self.set_method).pack(side='left', padx=6)
        ttk.Label(actions, text='一覧をダブルクリック: 入力漏れ→追加／その他→メイン表へ移動',
                  style='Form.TLabel', foreground='#64748b').pack(side='left', padx=8)
        ttk.Button(actions, text='閉じる', style='Secondary.Form.TButton', command=self.destroy).pack(side='right')
        self.bind('<Escape>', lambda e: self.destroy())

        mail_method = self.manager.mail_settings.get('method')
        card_methods = [name for name in self.manager.payment_methods if name in self.manager.payment_method_rules]
        initial = mail_method if mail_method in self.manager.payment_methods else (
            card_methods[0] if card_methods else 'クレジットカード')
        if initial in self.manager.payment_methods:
            self.method.set(initial)
        self.show_ready()

    # ---------- 読み込み ----------
    def _need_method(self):
        if not self.method.get():
            messagebox.showinfo('照合', '先に「照合する支払方法」（例: 三井住友カードで払った明細の支払方法）を選んでください。',
                                parent=self)
            return False
        return True

    def _set_statement(self, rows, source):
        self.statement = rows
        if rows:
            first, last = min(r['date'] for r in rows), max(r['date'] for r in rows)
            self.source_text = f'{source}: {len(rows)}件（{first:%Y/%m/%d}〜{last:%Y/%m/%d}）'
        else:
            self.source_text = f'{source}: 利用明細が見つかりませんでした。'
        self.run()

    def load_smbc(self):
        if not self._need_method():
            return
        path = filedialog.askopenfilename(parent=self, title='三井住友カードの利用明細CSV',
                                          filetypes=[('CSVファイル', '*.csv'), ('すべて', '*.*')])
        if not path:
            return
        try:
            rows = parse_smbc_csv(read_text(path))
        except (OSError, ValueError) as error:
            messagebox.showerror('読み込みエラー', str(error), parent=self)
            return
        self._set_statement(rows, '三井住友カードCSV')

    def load_other_csv(self):
        if not self._need_method():
            return
        path = filedialog.askopenfilename(parent=self, title='利用明細のCSV',
                                          filetypes=[('CSVファイル', '*.csv'), ('すべて', '*.*')])
        if not path:
            return
        try:
            text = read_text(path)
        except OSError as error:
            messagebox.showerror('読み込みエラー', str(error), parent=self)
            return
        dialog = CsvMappingDialog(self, self.manager, text)
        self.wait_window(dialog)
        if self.winfo_exists():
            self.grab_set()
        if dialog.result:
            self._set_statement(*dialog.result)

    # ---------- メール ----------
    def mail_settings(self):
        dialog = MailSettingsDialog(self, self.manager)
        self.wait_window(dialog)
        if self.winfo_exists():
            self.grab_set()
            if self.manager.mail_settings.get('method') in self.manager.payment_methods:
                self.method.set(self.manager.mail_settings['method'])

    def fetch_mail(self):
        settings = {**mail_fetch.DEFAULT_SETTINGS, **self.manager.mail_settings}
        if not settings.get('user'):
            self.mail_settings()
            settings = {**mail_fetch.DEFAULT_SETTINGS, **self.manager.mail_settings}
            if not settings.get('user'):
                return
        if settings.get('method') in self.manager.payment_methods:
            self.method.set(settings['method'])
        if not self._need_method():
            return
        password = ''
        if settings.get('password'):
            try:
                password = mail_fetch.unprotect_password(settings['password'])
            except (OSError, ValueError):
                password = ''
        if not password:
            password = PasswordPrompt.ask(self, settings['user'])
            if not password:
                return
        self.status.configure(text='メールを取得しています…（件数が多いと時間がかかります）')
        since = mail_fetch.since_date(settings.get('days') or 45)

        def work():
            try:
                result = mail_fetch.fetch_usage(
                    settings, password, since,
                    progress=lambda done, total: self.mail_queue.put(('progress', done, total)))
                self.mail_queue.put(('done', result))
            except OSError as error:
                self.mail_queue.put(('error', str(error)))
        threading.Thread(target=work, daemon=True).start()
        self.after(200, self._poll_mail)

    def _poll_mail(self):
        if not self.winfo_exists():
            return
        try:
            while True:
                message = self.mail_queue.get_nowait()
                if message[0] == 'progress':
                    self.status.configure(text=f'メールを読んでいます… {message[1]}/{message[2]}通')
                elif message[0] == 'error':
                    self.status.configure(text='メールの取得に失敗しました。')
                    messagebox.showerror('メールの取得', message[1], parent=self)
                    return
                else:
                    rows, checked, unreadable = message[1]
                    self._set_statement(rows, f'メール{checked}通')
                    if unreadable:
                        messagebox.showinfo(
                            'メールの取得', f'{len(unreadable)}通は利用明細を読み取れませんでした（お知らせ等）。\n'
                            + '\n'.join(unreadable[:8]) + ('\n…' if len(unreadable) > 8 else ''), parent=self)
                    return
        except queue.Empty:
            pass
        self.after(200, self._poll_mail)

    # ---------- 照合 ----------
    def run(self):
        for tree in self.trees.values():
            tree.delete(*tree.get_children())
        if not self.statement or not self.method.get():
            return
        try:
            tolerance = max(0, min(10, int(self.tolerance.get())))
        except ValueError:
            tolerance = 3
        first = min(row['date'] for row in self.statement)
        last = max(row['date'] for row in self.statement)
        entries = self.manager.reconcile_entries(self.method.get(), first, last, margin_days=tolerance)
        matched, missing, extra = reconcile(self.statement, entries, tolerance)
        blank = [(row, entry) for row, entry in matched if not entry['method']]
        self.results = {'missing': missing, 'blank': blank, 'extra': extra,
                        'matched': [(row, entry) for row, entry in matched if entry['method']]}
        for index, row in enumerate(missing):
            self.trees['missing'].insert('', 'end', iid=str(index), values=(
                row['date'].isoformat(), row['description'], f"{row['amount']:,}", self._guess_text(row)))
        for index, (row, entry) in enumerate(blank):
            self.trees['blank'].insert('', 'end', iid=str(index), values=(
                entry['date'].isoformat(), entry['row'][0], f"{entry['amount']:,}", row['description']))
        for index, entry in enumerate(extra):
            self.trees['extra'].insert('', 'end', iid=str(index), values=(
                entry['date'].isoformat(), entry['category'], entry['row'][0], f"{entry['amount']:,}", entry['row'][2]))
        for index, (row, entry) in enumerate(self.results['matched']):
            self.trees['matched'].insert('', 'end', iid=str(index), values=(
                row['date'].isoformat(), row['description'], f"{row['amount']:,}", entry['row'][0]))
        counts = {key: len(value) for key, value in self.results.items()}
        for key, (page, title) in self.pages.items():
            self.tabs.tab(page, text=f'{title}（{counts[key]}）')
        self.status.configure(text=f'{getattr(self, "source_text", "")}　→ 一致 {counts["matched"] + counts["blank"]}件・'
                                   f'入力漏れの候補 {counts["missing"]}件・家計のみ {counts["extra"]}件')
        self.tabs.select(self.pages['missing' if missing else 'blank' if blank else 'extra' if extra else 'matched'][0])

    def _guess(self, row):
        """利用先名から、追加先の (分類, 支払先) を推測する。"""
        alias = self.manager.statement_alias(row['description'])
        if alias.get('partner'):
            return alias.get('category', ''), alias['partner']
        category = self.manager.category_for_partner(row['description'])
        if category:
            return category, clean_name(row['description'])
        suggestion = self.manager.partner_suggestion(row['description'])
        columns = DefaultColumns.ITEMS + self.manager.custom_columns
        if suggestion and 0 < suggestion[0] < len(columns):
            return columns[suggestion[0]], clean_name(row['description'])
        return '', clean_name(row['description'])

    def _guess_text(self, row):
        category, partner = self._guess(row)
        return f'{category or "（分類を選択）"} / {partner}'

    # ---------- 操作 ----------
    def add_missing(self):
        if not self.results:
            return
        selected = [self.results['missing'][int(iid)] for iid in self.trees['missing'].selection()]
        if not selected:
            selected = self.results['missing']
        if not selected:
            return
        dialog = AddFromStatementDialog(self, self.app, selected, self.method.get(), self._guess)
        self.wait_window(dialog)
        if self.winfo_exists():
            self.grab_set()
            self.run()

    def set_method(self):
        if not self.results:
            return
        tab = self.tabs.index(self.tabs.select())
        key = list(self.pages)[tab]
        if key not in ('blank', 'extra'):
            messagebox.showinfo('支払方法', '「支払方法が未設定」の一覧で明細を選んでください。', parent=self)
            return
        items = self.trees[key].selection() or (self.trees[key].get_children() if key == 'blank' else ())
        entries = [self.results[key][int(iid)][1] if key == 'blank' else self.results[key][int(iid)] for iid in items]
        if not entries:
            return
        method = self.method.get()
        if not messagebox.askyesno('支払方法', f'{len(entries)}件の明細の支払方法を「{method}」にしますか？', parent=self):
            return
        changes = {}
        for entry in entries:
            rows = changes.setdefault(entry['key'], copy.deepcopy(self.manager.get_transaction_data(entry['key'])))
            if entry['index'] < len(rows):
                rows[entry['index']][4] = method
        try:
            previous = self.manager.apply_transaction_changes(changes)
        except OSError as error:
            messagebox.showerror('保存エラー', str(error), parent=self)
            return
        self.app._save_undo_state('paste', previous)
        self.app._show_month(self.app.current_month)
        self.run()

    def navigate(self, key):
        selected = self.trees[key].selection()
        if not self.results or len(selected) != 1:
            return
        item = self.results[key][int(selected[0])]
        entry = item[1] if key == 'blank' else item
        year, month, day, column = self.manager._parse_key(entry['key'])
        self.app.go_to(year, month, day, column)
        self.destroy()


class AddFromStatementDialog(BaseDialog):
    """入力漏れの候補を1件ずつ確認し、分類・支払先を決めて家計に追加する。"""

    def __init__(self, parent, app, rows, method, guess):
        super().__init__(parent, '入力漏れを家計に追加', 560, 360)
        self.app, self.manager, self.rows, self.method, self.guess = app, app.data_manager, rows, method, guess
        self.position = 0
        self.added = 0
        setup_form_styles(self)
        self.configure(bg='#f5f7fb')
        body = ttk.Frame(self, style='Form.TFrame', padding=16)
        body.pack(fill='both', expand=True)
        body.columnconfigure(1, weight=1)
        self.counter = ttk.Label(body, text='', style='Form.TLabel', foreground='#64748b')
        self.counter.grid(row=0, column=0, columnspan=2, sticky='w')
        self.info = ttk.Label(body, text='', style='Form.TLabel', font=('Yu Gothic UI', 12, 'bold'))
        self.info.grid(row=1, column=0, columnspan=2, sticky='w', pady=(4, 12))
        columns = (DefaultColumns.ITEMS + self.manager.custom_columns)[1:]
        self.fields = {}
        for row, (key, label) in enumerate((('date', '日付（購入日）'), ('category', '分類'),
                                            ('partner', '支払先'), ('memo', 'メモ')), 2):
            ttk.Label(body, text=label, style='Form.TLabel').grid(row=row, column=0, sticky='w', pady=4)
            if key == 'category':
                widget = ttk.Combobox(body, state='readonly', values=columns)
                widget.bind('<<ComboboxSelected>>', lambda e: self._update_partners())
            elif key == 'partner':
                widget = ttk.Combobox(body)
            else:
                widget = ttk.Entry(body)
            widget.grid(row=row, column=1, sticky='ew', pady=4)
            self.fields[key] = widget
        self.remember = tk.BooleanVar(value=True)
        ttk.Checkbutton(body, text='この利用先名と支払先・分類の対応を覚える（次回から自動で候補に出す）',
                        variable=self.remember, style='Form.TCheckbutton').grid(row=6, column=0, columnspan=2, sticky='w', pady=(8, 0))
        buttons = ttk.Frame(self, style='Form.TFrame', padding=(16, 0, 16, 14))
        buttons.pack(fill='x')
        ttk.Button(buttons, text='追加して次へ', style='Primary.Form.TButton', command=self.add).pack(side='left')
        ttk.Button(buttons, text='スキップ', style='Secondary.Form.TButton', command=self.next).pack(side='left', padx=6)
        ttk.Button(buttons, text='終了', style='Secondary.Form.TButton', command=self.destroy).pack(side='right')
        self.bind('<Return>', lambda e: self.add())
        self.bind('<Escape>', lambda e: self.destroy())
        self.show_row()
        self.show_ready(self.fields['category'])

    def _set(self, key, value):
        widget = self.fields[key]
        if isinstance(widget, ttk.Combobox):
            widget.set(value)
        else:
            widget.delete(0, 'end')
            widget.insert(0, value)

    def _update_partners(self):
        self.fields['partner']['values'] = self.manager.partner_choices(self.fields['category'].get())

    def show_row(self):
        if self.position >= len(self.rows):
            if self.added:
                messagebox.showinfo('入力漏れを家計に追加', f'{self.added}件を追加しました。', parent=self)
            self.destroy()
            return
        row = self.rows[self.position]
        self.counter.configure(text=f'{self.position + 1} / {len(self.rows)}件目')
        self.info.configure(text=f'{row["date"]:%Y/%m/%d}　{row["description"]}　{row["amount"]:,}円（{self.method}）')
        category, partner = self.guess(row)
        self._set('date', row['date'].isoformat())
        self._set('category', category if category != INCOME_CATEGORY else '')
        self._update_partners()
        self._set('partner', partner)
        self._set('memo', '')

    def next(self):
        self.position += 1
        self.show_row()

    def add(self):
        row = self.rows[self.position]
        category = self.fields['category'].get()
        partner = self.fields['partner'].get().strip()
        try:
            date = datetime.date.fromisoformat(self.fields['date'].get().strip())
            if not category:
                raise ValueError('分類を選んでください。')
            if not partner:
                raise ValueError('支払先を入力してください。')
            entry = validate([partner, str(row['amount']), self.fields['memo'].get().strip(), '0', self.method])
        except ValueError as error:
            messagebox.showwarning('入力エラー', str(error), parent=self)
            return
        column = (DefaultColumns.ITEMS + self.manager.custom_columns).index(category)
        key = f'{date.year}-{date.month}-{date.day}-{column}'
        try:
            previous = self.manager.apply_transaction_changes(
                {key: copy.deepcopy(self.manager.get_transaction_data(key)) + [entry]}, remember_partners=True)
            if self.remember.get() and self.manager.learn_statement_alias(row['description'], partner, category, self.method):
                self.manager.save_settings()
        except OSError as error:
            messagebox.showerror('保存エラー', str(error), parent=self)
            return
        self.app._save_undo_state('paste', previous)
        self.app._show_month(self.app.current_month)
        self.added += 1
        self.next()


class CsvMappingDialog(BaseDialog):
    """PayPayなどのCSVで、日付・利用先・金額の列を指定する。指定は名前を付けて保存できる。"""

    def __init__(self, parent, manager, text):
        super().__init__(parent, 'CSVの列を指定', 900, 520)
        self.manager, self.text, self.result = manager, text, None
        self.table = parse_csv_rows(text)
        setup_form_styles(self)
        self.configure(bg='#f5f7fb')
        body = ttk.Frame(self, style='Form.TFrame', padding=14)
        body.pack(fill='both', expand=True)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(1, weight=1)

        top = ttk.Frame(body, style='Form.TFrame')
        top.grid(row=0, column=0, sticky='ew')
        ttk.Label(top, text='ひな形', style='Form.TLabel').pack(side='left')
        names = list(PRESET_PROFILES) + [name for name in manager.import_profiles if name not in PRESET_PROFILES]
        self.profile = ttk.Combobox(top, state='readonly', values=['（列を指定）'] + names, width=18)
        self.profile.set('（列を指定）')
        self.profile.pack(side='left', padx=6)
        self.profile.bind('<<ComboboxSelected>>', lambda e: self._apply_profile())

        width = max((len(row) for row in self.table[:30]), default=0)
        preview = ttk.Frame(body, style='Form.TFrame')
        preview.grid(row=1, column=0, sticky='nsew', pady=8)
        columns = [(f'c{i}', f'{i + 1}列目', 110) for i in range(width)]
        self.preview = _tree(preview, columns, height=10)
        self.preview.configure(show='headings')
        for row in self.table[:30]:
            self.preview.insert('', 'end', values=row + [''] * (width - len(row)))

        choose = ttk.Frame(body, style='Form.TFrame')
        choose.grid(row=2, column=0, sticky='ew')
        numbers = [str(i) for i in range(1, width + 1)]
        self.columns = {}
        for index, (key, label) in enumerate((('date', '日付の列'), ('description', '利用先の列'), ('amount', '金額の列'))):
            ttk.Label(choose, text=label, style='Form.TLabel').grid(row=0, column=index * 2, sticky='w', padx=(0, 4))
            combo = ttk.Combobox(choose, state='readonly', values=numbers, width=5)
            combo.grid(row=0, column=index * 2 + 1, sticky='w', padx=(0, 14))
            self.columns[key] = combo
        ttk.Label(choose, text='取り込み元の名前（保存）', style='Form.TLabel').grid(row=1, column=0, columnspan=2, sticky='w', pady=(8, 0))
        self.name = ttk.Entry(choose, width=20)
        self.name.grid(row=1, column=2, columnspan=3, sticky='w', pady=(8, 0))

        buttons = ttk.Frame(body, style='Form.TFrame')
        buttons.grid(row=3, column=0, sticky='ew', pady=(12, 0))
        ttk.Button(buttons, text='読み込む', style='Primary.Form.TButton', command=self.load).pack(side='left')
        ttk.Button(buttons, text='キャンセル', style='Secondary.Form.TButton', command=self.destroy).pack(side='right')
        self.bind('<Escape>', lambda e: self.destroy())
        # 見出しからひな形を自動で選ぶ（PayPayなど）
        for name in names:
            profile = PRESET_PROFILES.get(name) or manager.import_profiles.get(name)
            try:
                if parse_profile_csv(text, profile, name):
                    self.profile.set(name)
                    self._apply_profile()
                    break
            except (ValueError, KeyError, TypeError):
                continue
        self.show_ready()

    def _apply_profile(self):
        name = self.profile.get()
        profile = PRESET_PROFILES.get(name) or self.manager.import_profiles.get(name)
        self.name.delete(0, 'end')
        if not profile:
            return
        self.name.insert(0, name)
        if all(isinstance(profile[key], int) for key in self.columns):
            for key, combo in self.columns.items():
                combo.set(str(profile[key]))

    def load(self):
        name = self.profile.get()
        preset = PRESET_PROFILES.get(name) or self.manager.import_profiles.get(name)
        chosen = {key: combo.get() for key, combo in self.columns.items()}
        try:
            if all(chosen.values()):
                profile = {key: int(value) for key, value in chosen.items()}
            elif preset:
                profile = preset
            else:
                raise ValueError('日付・利用先・金額の列を選んでください。')
            source = self.name.get().strip() or (name if name != '（列を指定）' else 'CSV')
            rows = parse_profile_csv(self.text, profile, source)
        except ValueError as error:
            messagebox.showwarning('CSVの列', str(error), parent=self)
            return
        if not rows:
            messagebox.showwarning('CSVの列', '指定した列から利用明細を読み取れませんでした。列を確認してください。', parent=self)
            return
        if all(chosen.values()) and self.name.get().strip():
            self.manager.import_profiles[self.name.get().strip()] = profile
            try:
                self.manager.save_settings()
            except OSError:
                pass  # 列の指定を保存できなくても読み込みは続ける
        self.result = (rows, source)
        self.destroy()


class MailSettingsDialog(BaseDialog):
    """利用通知メールの取得設定（IMAP）。"""

    def __init__(self, parent, manager):
        super().__init__(parent, '利用通知メールの設定', 640, 560)
        self.manager = manager
        settings = {**mail_fetch.DEFAULT_SETTINGS, **manager.mail_settings}
        setup_form_styles(self)
        self.configure(bg='#f5f7fb')
        body = ttk.Frame(self, style='Form.TFrame', padding=16)
        body.pack(fill='both', expand=True)
        body.columnconfigure(1, weight=1)
        ttk.Label(body, text='Gmailの場合: Googleアカウントで2段階認証を有効にし、「アプリパスワード」を作って入力します。\n'
                             '通常のログインパスワードは使えません。パスワードはWindowsの暗号化機能でこのPCにだけ保存します。',
                  style='Form.TLabel', foreground='#475569').grid(row=0, column=0, columnspan=2, sticky='w', pady=(0, 10))
        self.fields = {}
        rows = (('preset', 'メールの種類'), ('method', '家計の支払方法'), ('host', 'IMAPサーバー'), ('port', 'ポート'),
                ('user', 'メールアドレス'), ('password', 'アプリパスワード'), ('folder', 'フォルダ'),
                ('sender', '差出人（絞り込み）'), ('days', '取得する日数'),
                ('date', '項目名: 日付'), ('description', '項目名: 利用先'), ('amount', '項目名: 金額'))
        for row, (key, label) in enumerate(rows, 1):
            ttk.Label(body, text=label, style='Form.TLabel').grid(row=row, column=0, sticky='w', pady=3)
            if key == 'preset':
                widget = ttk.Combobox(body, state='readonly', values=list(mail_fetch.MAIL_PRESETS))
                widget.bind('<<ComboboxSelected>>', lambda e: self._apply_preset())
            elif key == 'method':
                widget = ttk.Combobox(body, state='readonly', values=manager.payment_methods)
            else:
                widget = ttk.Entry(body, show='●' if key == 'password' else '')
            widget.grid(row=row, column=1, sticky='ew', pady=3)
            self.fields[key] = widget
        labels = settings.get('labels') or mail_fetch.MAIL_PRESETS['三井住友カード']
        values = {**settings, 'password': '', 'date': '、'.join(labels['date']),
                  'description': '、'.join(labels['description']), 'amount': '、'.join(labels['amount'])}
        for key, widget in self.fields.items():
            if isinstance(widget, ttk.Combobox):
                widget.set(values.get(key) or '')
            else:
                widget.insert(0, str(values.get(key, '')))
        self.saved_password = bool(settings.get('password'))
        self.keep = tk.BooleanVar(value=mail_fetch.can_store_password())
        text = ('パスワードを保存する（保存済みの場合は空欄のままで変更しません）' if self.saved_password
                else 'パスワードを保存する')
        ttk.Checkbutton(body, text=text, variable=self.keep, style='Form.TCheckbutton').grid(
            row=len(rows) + 1, column=0, columnspan=2, sticky='w', pady=(6, 0))
        buttons = ttk.Frame(self, style='Form.TFrame', padding=(16, 0, 16, 14))
        buttons.pack(fill='x')
        ttk.Button(buttons, text='保存', style='Primary.Form.TButton', command=self.save).pack(side='left')
        ttk.Button(buttons, text='保存したパスワードを削除', style='Danger.Form.TButton',
                   command=self.forget_password).pack(side='left', padx=6)
        ttk.Button(buttons, text='キャンセル', style='Secondary.Form.TButton', command=self.destroy).pack(side='right')
        self.bind('<Escape>', lambda e: self.destroy())
        self.show_ready(self.fields['user'])

    def _apply_preset(self):
        preset = mail_fetch.MAIL_PRESETS[self.fields['preset'].get()]
        self.fields['sender'].delete(0, 'end')
        self.fields['sender'].insert(0, preset['sender'])
        for key in ('date', 'description', 'amount'):
            self.fields[key].delete(0, 'end')
            self.fields[key].insert(0, '、'.join(preset[key]))

    def save(self):
        values = {key: widget.get().strip() for key, widget in self.fields.items()}
        try:
            port, days = int(values['port']), int(values['days'])
        except ValueError:
            messagebox.showwarning('メールの設定', 'ポート・取得する日数は数字で入力してください。', parent=self)
            return
        problem = ('IMAPサーバーとメールアドレスを入力してください。' if not values['host'] or not values['user']
                   else '取得する日数は1〜400で入力してください。' if not 1 <= days <= 400 else '')
        if problem:
            messagebox.showwarning('メールの設定', problem, parent=self)
            return
        split = lambda text: [part.strip() for part in text.replace(',', '、').split('、') if part.strip()]
        settings = {'preset': values['preset'], 'method': values['method'], 'host': values['host'], 'port': port,
                    'user': values['user'], 'folder': values['folder'] or 'INBOX', 'sender': values['sender'],
                    'days': days, 'labels': {key: split(values[key]) for key in ('date', 'description', 'amount')},
                    'password': self.manager.mail_settings.get('password', '')}
        if values['password']:
            settings['password'] = ''
            if self.keep.get():
                try:
                    settings['password'] = mail_fetch.protect_password(values['password'])
                except OSError as error:
                    messagebox.showwarning('メールの設定', str(error), parent=self)
        elif not self.keep.get():
            settings['password'] = ''
        previous = copy.deepcopy(self.manager.mail_settings)
        self.manager.mail_settings = settings
        try:
            self.manager.save_settings()
        except OSError as error:
            self.manager.mail_settings = previous
            messagebox.showerror('保存エラー', str(error), parent=self)
            return
        self.destroy()

    def forget_password(self):
        if self.manager.mail_settings.get('password'):
            self.manager.mail_settings['password'] = ''
            try:
                self.manager.save_settings()
            except OSError as error:
                messagebox.showerror('保存エラー', str(error), parent=self)
                return
            messagebox.showinfo('メールの設定', '保存したパスワードを削除しました。', parent=self)


class PasswordPrompt(BaseDialog):
    """保存していない場合に、取得のたびにアプリパスワードを入力する。"""

    @classmethod
    def ask(cls, parent, user):
        dialog = cls(parent, user)
        parent.wait_window(dialog)
        if parent.winfo_exists():
            parent.grab_set()
        return dialog.value

    def __init__(self, parent, user):
        super().__init__(parent, 'アプリパスワード', 420, 160)
        self.value = None
        setup_form_styles(self)
        self.configure(bg='#f5f7fb')
        ttk.Label(self, text=f'{user} のアプリパスワード', style='Form.TLabel').pack(anchor='w', padx=16, pady=(16, 6))
        self.entry = ttk.Entry(self, show='●')
        self.entry.pack(fill='x', padx=16)
        self.entry.bind('<Return>', lambda e: self.ok())
        buttons = ttk.Frame(self, style='Form.TFrame')
        buttons.pack(fill='x', padx=16, pady=12)
        ttk.Button(buttons, text='取得', style='Primary.Form.TButton', command=self.ok).pack(side='left')
        ttk.Button(buttons, text='キャンセル', style='Secondary.Form.TButton', command=self.destroy).pack(side='right')
        self.bind('<Escape>', lambda e: self.destroy())
        self.show_ready(self.entry)

    def ok(self):
        self.value = self.entry.get()
        self.destroy()
