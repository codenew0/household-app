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
from models.master_data import clean_name
from models.statements import (PRESET_PROFILES, parse_csv_rows, iter_profile_rows, parse_smbc_csv,
                               read_text, reconcile)
from models.transactions import validate
from ui.autocomplete import Autocomplete
from ui.base_dialog import BaseDialog
from ui.form_widgets import scrollable_form
from utils import mail_fetch


def _tree(parent, columns, height=12):
    tree = ttk.Treeview(parent, columns=[key for key, _, _ in columns], show='headings',
                        selectmode='extended', height=height)
    for key, title, width in columns:
        tree.heading(key, text=title)
        tree.column(key, width=width, anchor='w' if key in ('description', 'partner', 'memo') else 'center')
    scrollbar = ttk.Scrollbar(parent, orient='vertical', command=tree.yview)
    horizontal = ttk.Scrollbar(parent, orient='horizontal', command=tree.xview)
    tree.configure(yscrollcommand=scrollbar.set, xscrollcommand=horizontal.set)
    tree.grid(row=0, column=0, sticky='nsew')
    scrollbar.grid(row=0, column=1, sticky='ns')
    horizontal.grid(row=1, column=0, sticky='ew')
    parent.rowconfigure(0, weight=1)
    parent.columnconfigure(0, weight=1)
    return tree


class ReconcileDialog(BaseDialog):
    def __init__(self, parent, app):
        super().__init__(parent, '利用明細の取り込み・照合', 1100, 720)
        self.app = app
        self.manager = app.data_manager
        self.statement = []
        self.results = None
        self.candidates = {}
        self.mail_queue = None
        self.source_text = ''
        self.columnconfigure(0, weight=1)
        self.rowconfigure(3, weight=1)

        bar = ttk.Frame(self, style='Form.TFrame')
        bar.grid(row=0, column=0, sticky='ew', padx=14, pady=(12, 4))
        ttk.Label(bar, text='照合する支払方法', style='Form.TLabel').pack(side='left')
        self.method = ttk.Combobox(bar, state='readonly', width=18, values=self.manager.payment_methods)
        self.method.pack(side='left', padx=(6, 14))
        self.method.bind('<<ComboboxSelected>>', lambda e: self.run())
        ttk.Label(bar, text='日付のずれ（±日）', style='Form.TLabel').pack(side='left')
        self.tolerance = ttk.Spinbox(bar, from_=0, to=10, width=4, command=self.run, state='readonly')
        self.tolerance.set(3)
        self.tolerance.pack(side='left', padx=6)
        self.tolerance.bind('<Return>', lambda e: self.run())

        load = ttk.Frame(self, style='Form.TFrame')
        load.grid(row=1, column=0, sticky='ew', padx=14, pady=4)
        for text, command, style in (('三井住友カードCSV…', self.load_smbc, 'Primary'),
                                     ('その他のCSV…', self.load_other_csv, 'Secondary'),
                                     ('利用通知メールを取得', self.fetch_mail, 'Secondary'),
                                     ('メールの設定…', self.mail_settings, 'Secondary')):
            ttk.Button(load, text=text, command=command, style=f'{style}.Form.TButton').pack(side='left', padx=(0, 6))

        self.status = ttk.Label(self, text='支払方法を選んでCSVやメールを読み込んでください。照合するだけでは家計は変わりません。',
                                style='Form.TLabel', foreground='#475569', wraplength=780)
        self.status.grid(row=2, column=0, sticky='w', padx=14, pady=(4, 6))

        self.tabs = ttk.Notebook(self)
        self.tabs.grid(row=3, column=0, sticky='nsew', padx=14)
        self.pages = {}
        specs = {
            'missing': ('入力漏れの候補', [('date', '利用日', 100), ('description', '利用先（明細）', 260),
                                       ('amount', '金額', 90), ('guess', '追加先の候補', 230),
                                       ('check', '要確認', 170)]),
            'blank': ('支払方法が未設定', [('date', '家計の日付', 100), ('partner', '支払先', 200),
                                      ('amount', '金額', 90), ('statement', '利用日', 100),
                                      ('description', '明細の利用先', 210), ('check', '照合の根拠', 200)]),
            'extra': ('家計のみ（明細に無い）', [('date', '家計の日付', 100), ('category', '分類', 120),
                                          ('partner', '支払先', 220), ('amount', '請求額', 100), ('memo', 'メモ', 260)]),
            'matched': ('一致候補', [('date', '利用日', 100), ('description', '利用先（明細）', 210),
                               ('amount', '金額', 90), ('purchase', '家計の日付', 100),
                               ('partner', '家計の支払先', 200), ('check', '照合の根拠', 200)]),
        }
        self.trees = {}
        for key, (title, columns) in specs.items():
            page = ttk.Frame(self.tabs, style='Form.TFrame', padding=6)
            self.tabs.add(page, text=title)
            self.pages[key] = (page, title)
            self.trees[key] = _tree(page, columns)
            tree = self.trees[key]
            tree.bind('<<TreeviewSelect>>', self.update_actions)
            tree.bind('<Double-1>', lambda e: self.activate() if e.widget.identify_row(e.y) else None)
            tree.bind('<Return>', lambda e: self.activate() or 'break')
            tree.bind('<Control-a>', lambda e: self.select_all() or 'break')
        self.tabs.bind('<<NotebookTabChanged>>', self.update_actions)

        actions = ttk.Frame(self, style='Form.TFrame')
        actions.grid(row=4, column=0, sticky='ew', padx=14, pady=10)
        self.count = ttk.Label(actions, style='Form.TLabel')
        self.count.pack(side='left', padx=(0, 6))
        ttk.Button(actions, text='全選択', style='Small.Form.TButton', command=self.select_all).pack(side='left')
        self.action = ttk.Button(actions, style='Primary.Form.TButton', command=self.activate)
        self.action.pack(side='left', padx=6)
        self.set_button = ttk.Button(actions, text='選択行に支払方法を設定', style='Secondary.Form.TButton',
                                     command=self.set_method)
        self.compare = ttk.Button(actions, text='候補を比較…', style='Secondary.Form.TButton', command=self.compare_rows)
        ttk.Button(actions, text='閉じる', style='Secondary.Form.TButton', command=self.destroy).pack(side='right')
        self.bind('<Escape>', lambda e: self.destroy())

        mail_method = self.manager.mail_settings.get('method')
        card_methods = [name for name in self.manager.payment_methods if name in self.manager.payment_method_rules]
        initial = mail_method if mail_method in self.manager.payment_methods else (
            card_methods[0] if card_methods else 'クレジットカード')
        if initial in self.manager.payment_methods:
            self.method.set(initial)
        self.update_actions()
        self.show_ready()

    # ---------- 読み込み ----------
    def _need_method(self):
        if not self.method.get():
            messagebox.showinfo('照合', '先に「照合する支払方法」（例: 三井住友カードで払った明細の支払方法）を選んでください。',
                                parent=self)
            return False
        return True

    def _set_statement(self, rows, source):
        # CSVを開き直した後に、先に開始したメール取得の結果で上書きしない。
        self.mail_queue = None
        self.statement = rows
        if rows:
            first, last = min(r['date'] for r in rows), max(r['date'] for r in rows)
            self.statement_period = first, last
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
                self.run()

    def fetch_mail(self):
        settings = {**mail_fetch.DEFAULT_SETTINGS, **self.manager.mail_settings}
        if not settings.get('user'):
            self.mail_settings()
            settings = {**mail_fetch.DEFAULT_SETTINGS, **self.manager.mail_settings}
            if not settings.get('user'):
                return
        method = settings.get('method')
        if method not in self.manager.payment_methods and not self._need_method():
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
        if method in self.manager.payment_methods:
            self.method.set(method)
        self.source_text = ''
        self.statement = []
        self.run()
        self.status.configure(text='メールを取得しています…（件数が多いと時間がかかります）')
        since = mail_fetch.since_date(settings.get('days') or 45)
        messages = queue.Queue()
        self.mail_queue = messages

        def work():
            try:
                result = mail_fetch.fetch_usage(
                    settings, password, since,
                    progress=lambda done, total: messages.put(('progress', done, total)))
                messages.put(('done', result))
            except OSError as error:
                messages.put(('error', str(error)))
        threading.Thread(target=work, daemon=True).start()
        self.schedule(200, self._poll_mail, messages)

    def _poll_mail(self, messages):
        if messages is not self.mail_queue or not self.winfo_exists():
            return
        try:
            while True:
                message = messages.get_nowait()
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
        self.schedule(200, self._poll_mail, messages)

    # ---------- 照合 ----------
    def run(self):
        self.results = None
        for tree in self.trees.values():
            tree.delete(*tree.get_children())
        if not self.statement or not self.method.get():
            for page, title in self.pages.values():
                self.tabs.tab(page, text=f'{title}（0）')
            if self.source_text:
                self.status.configure(text=self.source_text)
            return
        try:
            tolerance = max(0, min(10, int(self.tolerance.get())))
        except ValueError:
            tolerance = 3
        first, last = self.statement_period
        entries = self.manager.reconcile_entries(self.method.get(), first, last, margin_days=tolerance)
        matched, missing, extra = reconcile(self.statement, entries, tolerance, candidates=self.candidates)
        blank = [(row, entry) for row, entry in matched if not entry['method']]
        self.results = {'missing': missing, 'blank': blank, 'extra': extra,
                        'matched': [(row, entry) for row, entry in matched if entry['method']]}
        guesses = self._suggest_missing(missing)
        for index, row in enumerate(missing):
            category, partner = guesses[row['description']]
            self.trees['missing'].insert('', 'end', iid=str(index), values=(
                row['date'].isoformat(), row['description'], f"{row['amount']:,}", f'{category or "（分類を選択）"} / {partner}',
                '別の利用明細と一致' if self.candidates.get(id(row)) else ''))
        for index, (row, entry) in enumerate(blank):
            self.trees['blank'].insert('', 'end', iid=str(index), values=(
                entry['date'].isoformat(), entry['row'][0], f"{entry['amount']:,}", row['date'].isoformat(),
                row['description'], self.match_text(row, entry)))
        for index, entry in enumerate(extra):
            memo = ' / '.join(part['row'][2] for part in entry.get('members', [entry]) if part['row'][2])
            self.trees['extra'].insert('', 'end', iid=str(index), values=(
                entry['date'].isoformat(), entry['category'], entry['row'][0], f"{entry['amount']:,}", memo))
        for index, (row, entry) in enumerate(self.results['matched']):
            self.trees['matched'].insert('', 'end', iid=str(index), values=(
                row['date'].isoformat(), row['description'], f"{row['amount']:,}", entry['date'].isoformat(),
                entry['row'][0], self.match_text(row, entry)))
        counts = {key: len(value) for key, value in self.results.items()}
        for key, (page, title) in self.pages.items():
            self.tabs.tab(page, text=f'{title}（{counts[key]}）')
        self.status.configure(text=f'{self.source_text}　同額・日付差±{tolerance}日以内で照合（利用先名は比較しません）')
        self.tabs.select(self.pages['missing' if missing else 'blank' if blank else 'extra' if extra else 'matched'][0])
        self.update_actions()

    def match_text(self, row, entry):
        days = (entry['date'] - row['date']).days
        date = f'{days:+}日' if days else '同日'
        count = len(self.candidates.get(id(row), ()))
        return f'同額・{date}' + (f'／候補{count}件' if count > 1 else '')

    def _suggest_missing(self, rows):
        """学習済みと登録済みを優先し、それ以外の利用先だけ履歴をまとめて調べる。"""
        guesses = {}
        unknown = []
        for name in dict.fromkeys(row['description'] for row in rows):
            alias = self.manager.statement_alias(name)
            if alias.get('partner'):
                guesses[name] = alias.get('category', ''), alias['partner']
            elif category := self.manager.category_for_partner(name):
                guesses[name] = category, clean_name(name)
            else:
                unknown.append(name)
        suggestions = self.manager.partner_suggestions(unknown)
        columns = DefaultColumns.ITEMS + self.manager.custom_columns
        for name in unknown:
            suggestion = suggestions.get(name)
            category = columns[suggestion[0]] if suggestion and 0 < suggestion[0] < len(columns) else ''
            guesses[name] = category, clean_name(name)
        return guesses

    def _guess(self, row):
        # 連続登録時には直前の追加で更新された学習内容を反映する。
        return self._suggest_missing([row])[row['description']]

    # ---------- 操作 ----------
    def active_tab(self):
        return list(self.pages)[self.tabs.index('current')]

    def select_all(self):
        tree = self.trees[self.active_tab()]
        tree.selection_set(tree.get_children())

    def update_actions(self, _=None):
        key = self.active_tab()
        selected = self.trees[key].selection()
        count = len(selected)
        self.count.configure(text=f'{count}件選択中')
        can_apply = count > 0 if key == 'missing' else count == 1
        self.action.configure(text='選択行を確認して追加…' if key == 'missing' else '明細を編集…',
                              state='normal' if can_apply else 'disabled')
        self.set_button.pack_forget()
        self.compare.pack_forget()
        if key == 'blank':
            self.set_button.configure(state='normal' if count else 'disabled')
            self.set_button.pack(side='left', padx=(0, 6))
        if key != 'extra':
            available = False
            if count == 1 and self.results:
                item = self.results[key][int(selected[0])]
                row = item if key == 'missing' else item[0]
                available = bool(self.candidates.get(id(row)))
            self.compare.configure(state='normal' if available else 'disabled')
            self.compare.pack(side='left')

    def activate(self):
        key = self.active_tab()
        if key == 'missing':
            self.add_missing()
        else:
            self.navigate(key)

    def add_missing(self):
        if not self.results:
            return
        selected = [self.results['missing'][int(iid)] for iid in self.trees['missing'].selection()]
        if not selected:
            return
        duplicate = sum(bool(self.candidates.get(id(row))) for row in selected)
        if duplicate and not messagebox.askyesno(
                '重複の確認', f'{duplicate}件は別の利用明細と照合済みの候補があります。\n'
                '重複していないことを確認して追加しますか？', parent=self, default='no'):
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
        if key != 'blank':
            return
        selected = [self.results[key][int(iid)] for iid in self.trees[key].selection()]
        if not selected:
            return
        entries = [entry for _, entry in selected]
        method = self.method.get()
        ambiguous = sum(len(getattr(self, 'candidates', {}).get(id(row), ())) > 1 for row, _ in selected)
        note = f'{ambiguous}件に複数の候補があります。一覧に表示された行だけを変更します。\n' if ambiguous else ''
        lines = sum(len(entry.get('members', [entry])) for entry in entries)
        if not messagebox.askyesno('支払方法', f'{note}選択した{len(entries)}件（家計の明細{lines}行）を'
                                   f'「{method}」にしますか？', parent=self, default='no'):
            return
        changes = {}
        for purchase in entries:
            for entry in purchase.get('members', [purchase]):
                if entry['key'] not in changes:
                    changes[entry['key']] = copy.deepcopy(self.manager.get_transaction_data(entry['key']))
                rows = changes[entry['key']]
                if entry['index'] >= len(rows) or rows[entry['index']] != entry['row']:
                    messagebox.showwarning('支払方法', '明細が変更されました。再度選択してください。', parent=self)
                    self.run()
                    return
                row = rows[entry['index']]
                row.extend([''] * (5 - len(row)))
                row[4] = method
        try:
            previous = self.manager.apply_transaction_changes(changes)
        except (ValueError, OSError) as error:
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
        entry = item if key == 'extra' else item[1]
        self.edit_entry(entry, key, int(selected[0]))

    def compare_rows(self):
        key = self.active_tab()
        selected = self.trees[key].selection()
        if not self.results or key == 'extra' or len(selected) != 1:
            return
        item = self.results[key][int(selected[0])]
        row, current = (item, None) if key == 'missing' else item
        options = self.candidates.get(id(row))
        if not options:
            return
        dialog = CandidateDialog(self, row, options, current)
        self.wait_window(dialog)
        if self.winfo_exists():
            self.grab_set()
            if dialog.choice:
                self.edit_entry(dialog.choice, key, int(selected[0]))

    def edit_entry(self, entry, key, index):
        from ui.transaction_dialog import TransactionDialog
        dialog = TransactionDialog(self, self.app, entry['key'], self.manager.category_of_key(entry['key']) or '明細',
                                   focus_index=entry['index'])
        self.wait_window(dialog)
        if not self.winfo_exists():
            return
        self.grab_set()
        self.run()
        tree = self.trees[key]
        if tree.get_children():
            self.tabs.select(self.pages[key][0])
            tree.see(str(min(index, len(tree.get_children()) - 1)))


class CandidateDialog(BaseDialog):
    """照合結果を家計の候補と見比べ、必要な明細を開く。"""
    def __init__(self, parent, row, candidates, current):
        super().__init__(parent, '家計の候補を比較', 900, 420)
        self.choice = None
        self.options = []
        frame = ttk.Frame(self, style='Form.TFrame', padding=12)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, text=f"{row['date']}　{row['description']}　{row['amount']:,}円　"
                  "（分けて登録したレシートは明細ごとに表示）", style='Form.TLabel',
                  wraplength=640).pack(anchor='w', pady=(0, 8))
        buttons = ttk.Frame(frame, style='Form.TFrame')
        buttons.pack(side='bottom', fill='x', pady=(8, 0))
        ttk.Button(buttons, text='選択した明細を編集…', command=self.edit,
                   style='Primary.Form.TButton').pack(side='left')
        ttk.Button(buttons, text='戻る', command=self.destroy, style='Secondary.Form.TButton').pack(side='right')
        table = ttk.Frame(frame)
        table.pack(fill='both', expand=True)
        self.tree = _tree(table, [('match', '候補', 70), ('date', '購入日', 95), ('category', '分類', 105),
                                  ('partner', '支払先', 160), ('amount', '金額', 95),
                                  ('method', '支払方法', 120), ('memo', 'メモ', 180)])
        self.tree.configure(selectmode='browse')
        for i, candidate in enumerate(candidates, 1):
            for entry in candidate.get('members', [candidate]):
                key = str(len(self.options))
                self.options.append(entry)
                self.tree.insert('', 'end', iid=key, values=(
                    '照合中' if candidate is current else f'候補{i}', entry['date'], entry['category'],
                    entry['row'][0], f"{entry['amount']:,}", entry['method'] or '未設定', entry['row'][2]))
        self.tree.bind('<Double-1>', lambda e: self.edit() if self.tree.identify_row(e.y) else None)
        self.tree.bind('<Return>', lambda e: self.edit() or 'break')
        self.show_ready(self.tree)

    def edit(self):
        if self.tree.selection():
            self.choice = self.options[int(self.tree.selection()[0])]
            self.destroy()


class AddFromStatementDialog(BaseDialog):
    """入力漏れの候補を1件ずつ確認し、分類・支払先を決めて家計に追加する。"""

    def __init__(self, parent, app, rows, method, guess):
        super().__init__(parent, '入力漏れを家計に追加', 600, 420)
        self.minsize(510, 380)
        self.app, self.manager, self.rows, self.method, self.guess = app, app.data_manager, rows, method, guess
        self.position = 0
        self.added = 0
        body = ttk.Frame(self, style='Form.TFrame', padding=16)
        body.pack(fill='both', expand=True)
        body.columnconfigure(1, weight=1)
        self.counter = ttk.Label(body, text='', style='Form.TLabel', foreground='#64748b')
        self.counter.grid(row=0, column=0, columnspan=2, sticky='w')
        self.info = ttk.Label(body, text='', style='Form.TLabel', font=('Yu Gothic UI', 12, 'bold'), wraplength=460)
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
        self.partner_autocomplete = Autocomplete(
            self.fields['partner'], lambda: list(dict.fromkeys(
                list(self.fields['partner']['values']) + self.manager.get_transaction_partners_list())),
            bind_keys=True)
        self.remember = tk.BooleanVar(value=True)
        ttk.Checkbutton(body, text='この利用先の支払先・分類を次回から候補に出す',
                        variable=self.remember, style='Form.TCheckbutton').grid(row=6, column=0, columnspan=2, sticky='w', pady=(8, 0))
        buttons = ttk.Frame(self, style='Form.TFrame', padding=(16, 0, 16, 14))
        buttons.pack(side='bottom', before=body, fill='x')
        self.add_button = ttk.Button(buttons, text='追加して次へ', style='Primary.Form.TButton', command=self.add)
        self.add_button.pack(side='left')
        ttk.Button(buttons, text='スキップ', style='Secondary.Form.TButton', command=self.skip).pack(side='left', padx=6)
        ttk.Button(buttons, text='終了', style='Secondary.Form.TButton', command=self.close).pack(side='right')
        self.bind('<Control-Return>', lambda e: self.add())
        self.protocol('WM_DELETE_WINDOW', self.close)
        self.bind('<Escape>', lambda e: self.close() or 'break')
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
        self.counter.configure(text=f'{self.position + 1} / {len(self.rows)}件目　追加済み {self.added}件')
        if self.position == len(self.rows) - 1:
            self.add_button.configure(text='家計に追加')
        self.info.configure(text=f'{row["date"]:%Y/%m/%d}　{row["description"]}　{row["amount"]:,}円（{self.method}）')
        category, partner = self.guess(row)
        self._set('date', row['date'].isoformat())
        self._set('category', category if category in self.fields['category']['values'] else '')
        self._update_partners()
        self._set('partner', partner)
        self._set('memo', '')
        self.initial = self.values()

    def values(self):
        return tuple(field.get() for field in self.fields.values())

    def discard(self):
        return self.values() == self.initial or messagebox.askyesno(
            '入力中の明細', 'この行の入力を破棄しますか？\nすでに追加した明細は残ります。', parent=self, default='no')

    def close(self):
        if self.discard():
            self.destroy()

    def skip(self):
        if self.discard():
            self.next()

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
                {key: copy.deepcopy(self.manager.get_transaction_data(key)) + [entry]})
        except (ValueError, OSError) as error:
            messagebox.showerror('保存エラー', str(error), parent=self)
            return
        self.app._save_undo_state('paste', previous)
        self.app._show_month(self.app.current_month)
        self.added += 1
        aliases = self.manager.statement_aliases.copy()
        if self.remember.get() and self.manager.learn_statement_alias(row['description'], partner, category, self.method):
            try:
                self.manager.save_settings()
            except OSError as error:
                self.manager.statement_aliases = aliases
                messagebox.showwarning('利用先名の保存エラー',
                                       f'明細は登録済みです。利用先名と支払先・分類の対応を保存できませんでした。\n{error}',
                                       parent=self)
        self.next()


class CsvMappingDialog(BaseDialog):
    """PayPayなどのCSVで、日付・利用先・金額の列を指定する。指定は名前を付けて保存できる。"""

    def __init__(self, parent, manager, text):
        super().__init__(parent, 'CSVの列を指定', 900, 520)
        self.minsize(650, 380)
        self.manager, self.result = manager, None
        self.table = parse_csv_rows(text)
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
        ttk.Label(choose, text='ひな形名（任意）', style='Form.TLabel').grid(row=1, column=0, columnspan=2, sticky='w', pady=(8, 0))
        self.name = ttk.Entry(choose, width=20)
        self.name.grid(row=1, column=2, columnspan=3, sticky='w', pady=(8, 0))
        ttk.Label(choose, text='名前を付けると列の指定を保存します。', style='Form.TLabel',
                  foreground='#64748b').grid(row=1, column=5, sticky='w', pady=(8, 0))

        buttons = ttk.Frame(body, style='Form.TFrame')
        buttons.grid(row=3, column=0, sticky='ew', pady=(12, 0))
        ttk.Button(buttons, text='読み込む', style='Primary.Form.TButton', command=self.load).pack(side='left')
        self.bind('<Control-Return>', lambda e: self.load())
        ttk.Button(buttons, text='キャンセル', style='Secondary.Form.TButton', command=self.close).pack(side='right')
        self.protocol('WM_DELETE_WINDOW', self.close)
        self.bind('<Escape>', lambda e: self.close() or 'break')
        # 見出しからひな形を自動で選ぶ（PayPayなど）
        self.initial = self.values()
        self.original = self.profile.get()
        for name in names:
            profile = PRESET_PROFILES.get(name) or manager.import_profiles.get(name)
            try:
                if next(iter_profile_rows(self.table, profile, name), None):
                    self.profile.set(name)
                    self._apply_profile()
                    break
            except (ValueError, KeyError, TypeError):
                continue
        self.show_ready()

    def values(self):
        return self.name.get(), *(field.get() for field in self.columns.values())

    def discard(self):
        return self.values() == self.initial or messagebox.askyesno(
            'CSVの列', '入力中の列の指定を破棄しますか？', parent=self, default='no')

    def close(self):
        if self.discard():
            self.destroy()

    def _apply_profile(self):
        if not self.discard():
            self.profile.set(self.original)
            return
        name = self.profile.get()
        profile = PRESET_PROFILES.get(name) or self.manager.import_profiles.get(name)
        self.name.delete(0, 'end')
        for combo in self.columns.values():
            combo.set('')
        if profile and all(isinstance(profile[key], int) for key in self.columns):
            self.name.insert(0, name)
            for key, combo in self.columns.items():
                combo.set(str(profile[key]))
        self.original = name
        self.initial = self.values()

    def load(self):
        name = self.profile.get()
        preset = PRESET_PROFILES.get(name) or self.manager.import_profiles.get(name)
        chosen = {key: combo.get() for key, combo in self.columns.items()}
        try:
            if all(chosen.values()):
                profile = {key: int(value) for key, value in chosen.items()}
                if len(set(profile.values())) != len(profile):
                    raise ValueError('日付・利用先・金額は異なる列を選んでください。')
            elif preset and not any(chosen.values()):
                profile = preset
            else:
                raise ValueError('日付・利用先・金額の列を選んでください。')
            source = self.name.get().strip() or (name if name != '（列を指定）' else 'CSV')
            rows = list(iter_profile_rows(self.table, profile, source))
        except ValueError as error:
            messagebox.showwarning('CSVの列', str(error), parent=self)
            return
        if not rows:
            self.result = ([], source)
            messagebox.showwarning('CSVの列', '指定した列から利用明細を読み取れませんでした。列を確認してください。', parent=self)
            return
        if (all(chosen.values()) and self.name.get().strip()
                and self.manager.import_profiles.get(source) != profile):
            saved = self.manager.import_profiles.copy()
            if source in PRESET_PROFILES:
                messagebox.showwarning('CSVの列', '標準のひな形とは違う名前にしてください。', parent=self)
                return
            if source in saved and not messagebox.askyesno(
                    'ひな形の上書き', f'ひな形「{source}」の指定を上書きしますか？', parent=self, default='no'):
                return
            self.manager.import_profiles[source] = profile
            try:
                self.manager.save_settings()
            except OSError as error:
                self.manager.import_profiles = saved
                messagebox.showwarning('CSVの列', f'CSVは読み込みましたが、ひな形の保存に失敗しました。\n{error}', parent=self)
        self.result = (rows, source)
        self.destroy()


class MailSettingsDialog(BaseDialog):
    """利用通知メールの取得設定（IMAP）。"""

    def __init__(self, parent, manager):
        super().__init__(parent, '利用通知メールの設定', 680, 610)
        self.minsize(560, 360)
        self.manager = manager
        settings = {**mail_fetch.DEFAULT_SETTINGS, **manager.mail_settings}
        body, buttons = scrollable_form(self)
        body.columnconfigure(1, weight=1)
        ttk.Label(body, text='Gmailの場合はアプリパスワードを使用します。\n'
                             'パスワードを保存する場合は、このPCにのみ保存します。',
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
        labels = settings.get('labels') or mail_fetch.MAIL_PRESETS['JCBカード']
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
        ttk.Button(buttons, text='保存', style='Primary.Form.TButton', command=self.save).pack(side='left')
        self.bind('<Control-Return>', lambda e: self.save())
        self.forget = ttk.Button(buttons, text='保存したパスワードを削除', style='Danger.Form.TButton',
                                 command=self.forget_password, state='normal' if self.saved_password else 'disabled')
        self.forget.pack(side='left', padx=6)
        ttk.Button(buttons, text='キャンセル', style='Secondary.Form.TButton', command=self.close).pack(side='right')
        self.protocol('WM_DELETE_WINDOW', self.close)
        self.bind('<Escape>', lambda e: self.close() or 'break')
        self.initial = self.values()
        self.show_ready(self.fields['user'])

    def values(self):
        return self.keep.get(), *(field.get() for field in self.fields.values())

    def close(self):
        if self.values() == self.initial or messagebox.askyesno(
                'メールの設定', '未保存の入力を破棄しますか？', parent=self, default='no'):
            self.destroy()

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
        saved = self.manager.mail_settings.get('password')
        if saved and messagebox.askyesno('メールの設定', '保存したパスワードを削除しますか？', parent=self, default='no'):
            self.manager.mail_settings['password'] = ''
            try:
                self.manager.save_settings()
            except OSError as error:
                self.manager.mail_settings['password'] = saved
                messagebox.showerror('保存エラー', str(error), parent=self)
                return
            self.forget.configure(state='disabled')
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
