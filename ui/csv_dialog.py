"""CSVのインポート・エクスポート画面。"""
import csv
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from ui.base_dialog import BaseDialog
from ui.month_picker import MonthPicker
from models.review import duplicate_positions, import_monthly_totals, sum_monthly_totals
from models.transactions import cash_amount


class CsvDialog(BaseDialog):
    """指定期間のCSV入出力を行う。"""

    def __init__(self, parent, parent_app, mode='import'):
        self.parent_app = parent_app
        super().__init__(parent, '家計データ CSV', 590, 360)
        self._create_widgets(mode)
        self.update_idletasks()
        self.minsize(max(475, self.winfo_reqwidth()), max(315, self.winfo_reqheight()))
        self.show_ready(self.start_picker.label)

    def _create_widgets(self, mode):
        year, month = self.parent_app.current_year, self.parent_app.current_month
        footer = ttk.Frame(self, padding=(18, 14))
        footer.pack(side='bottom', fill='x')
        ttk.Button(footer, text='閉じる', style='Secondary.Form.TButton',
                   command=self.destroy).pack(side='right')
        self.action = ttk.Button(footer, style='Primary.Form.TButton', command=self._run)
        self.action.pack(side='right', padx=8)
        self.bind('<Control-Return>', lambda event: self._run() or 'break')
        self.status = ttk.Label(footer, style='Form.TLabel', foreground='#166534', wraplength=185)
        self.status.pack(side='left', fill='x', expand=True)
        period = ttk.Frame(self, padding=(18, 16))
        period.pack(fill='x')
        period.columnconfigure((1, 3), weight=1, uniform='period')

        def period_field(title, column):
            ttk.Label(period, text=title, style='Heading.Form.TLabel').grid(
                row=0, column=column, padx=(16 if column else 0, 8))
            button = ttk.Button(period, style='Period.Form.TButton', cursor='hand2')
            button.grid(row=0, column=column + 1, sticky='ew')

            def display(y, m):
                button.configure(text=f'{y}年 {m:02d}月　▾')
                self.status.configure(text='')

            picker = MonthPicker(period, year, month, display, anchor=button)
            button.configure(command=picker.open)
            button.bind('<Return>', lambda event: picker.open() or 'break')
            button.bind('<Control-Return>', lambda event: self._run() or 'break')
            display(year, month)
            return picker

        self.start_picker = period_field('開始年月', 0)
        self.end_picker = period_field('終了年月', 2)
        self.tabs = ttk.Notebook(self, style='Form.TNotebook')
        self.tabs.pack(fill='both', expand=True, padx=18)
        load = ttk.Frame(self.tabs, padding=(0, 14, 0, 0))
        save = ttk.Frame(self.tabs, padding=(0, 14, 0, 0))
        self.tabs.add(load, text='インポート')
        self.tabs.add(save, text='エクスポート')
        self.import_mode = tk.StringVar(self, 'append')
        ttk.Label(load, text='取り込み方法', style='Heading.Form.TLabel').pack(anchor='w')
        for value, label, style in (
                ('append', '追加　　　既存の明細を残して追加する', 'Form.TRadiobutton'),
                ('replace', '上書き　　指定期間の明細をすべて置き換える', 'Warning.Form.TRadiobutton')):
            ttk.Radiobutton(load, text=label, variable=self.import_mode, value=value,
                            style=style, cursor='hand2', command=self._update_hint).pack(fill='x', pady=(6, 0))
        self.hint = ttk.Label(load, style='Muted.Form.TLabel', justify='left')
        self.hint.pack(anchor='w', pady=(10, 2))
        ttk.Label(load, text='カードのCSVは「利用明細の取り込み・照合」を使ってください。',
                  style='Muted.Form.TLabel').pack(anchor='w')
        ttk.Label(save, text='保存する内容', style='Heading.Form.TLabel').pack(anchor='w')
        ttk.Label(save, text='指定期間の明細をCSVファイルに保存します。\n'
                             'ポイント・支払方法・未確定の明細も含みます。',
                  style='Muted.Form.TLabel', justify='left').pack(anchor='w', pady=(8, 0))
        self.tabs.select(1 if mode == 'export' else 0)
        self.tabs.bind('<<NotebookTabChanged>>', self._tab_changed)
        self._tab_changed()

    def _update_hint(self):
        overwrite = self.import_mode.get() == 'replace'
        self.hint.configure(
            text=('期間内でCSVに明細のない月は、既存の明細が消えます。' if overwrite else
                  'このアプリで出力したCSVを選び、取り込み前に内容を確認します。'),
            foreground='#b91c1c' if overwrite else '#475569')
        self.status.configure(text='')

    def _tab_changed(self, event=None):
        self.action.configure(text='CSVを保存…' if self.tabs.index('current') else 'CSVを選んで確認…')
        self._update_hint()

    def _run(self):
        self.status.configure(text='')
        if self.tabs.index('current'):
            self._export()
        else:
            self._import()

    def _period(self):
        start = self.start_picker.year, self.start_picker.month
        end = self.end_picker.year, self.end_picker.month
        if start > end:
            raise ValueError("開始年月は終了年月以前にしてください。")
        return start, end

    def _export(self):
        try:
            start, end = self._period()
        except ValueError as error:
            messagebox.showwarning("入力エラー", str(error), parent=self)
            return
        path = filedialog.asksaveasfilename(
            parent=self, title="CSVの保存先", defaultextension=".csv",
            filetypes=[("CSVファイル", "*.csv")],
            initialfile=f"household_{start[0]}{start[1]:02d}_{end[0]}{end[1]:02d}.csv")
        if not path:
            return
        try:
            count = self.parent_app.data_manager.export_csv(
                path, start, end, self.parent_app.get_all_columns())
            self.status.configure(text=f'{count:,}件をエクスポートしました。')
        except (OSError, UnicodeError, csv.Error) as error:
            messagebox.showerror("エクスポートエラー", str(error), parent=self)

    def _import(self):
        try:
            start, end = self._period()
        except ValueError as error:
            messagebox.showwarning("入力エラー", str(error), parent=self)
            return
        path = filedialog.askopenfilename(
            parent=self, title="CSVを選択", filetypes=[("CSVファイル", "*.csv")])
        if not path:
            return
        mode = self.import_mode.get()
        try:
            manager = self.parent_app.data_manager
            columns = self.parent_app.get_all_columns()
            imported, row_count = manager.preview_csv(path, start, end, len(columns), columns=columns)
            if not row_count:
                messagebox.showwarning('取り込み中止', '対象期間の明細がありません。', parent=self)
                return
            affected = (manager._iter_months(start, end) if mode == 'replace'
                        else {manager._parse_key(key)[:2] for key in imported})
            manager.ensure_writable(affected)
            review = ImportReviewDialog(self, manager, imported, start, end, mode)
            self.wait_window(review)
            self.grab_set()
            if review.result is None:
                return
            imported = review.result
            row_count = sum(map(len, imported.values()))
            count = manager.apply_csv_import(imported, row_count, start, end, mode)
            # CSV変更はメイン画面の既存Undo履歴では安全に巻き戻せない。
            self.parent_app.undo_stack.clear()
            self.parent_app.redo_stack.clear()
            self.parent_app._show_month(self.parent_app.current_month)
            self.status.configure(text=f'{count:,}件をインポートしました。')
        except (OSError, UnicodeError, csv.Error, ValueError) as error:
            messagebox.showerror("インポートエラー", str(error), parent=self)


class ImportReviewDialog(BaseDialog):
    def __init__(self, parent, manager, imported, start, end, mode):
        super().__init__(parent, 'CSVの取り込み確認', 900, 580)
        self.minsize(620, 405)
        self.manager, self.imported = manager, imported
        self.mode = mode
        self.monthly = import_monthly_totals(manager, imported, start, end, mode)
        self.row_count = sum(map(len, imported.values()))
        self.result = None
        self.excluded = set()
        self.positions = list(duplicate_positions(manager, imported, mode == 'append'))
        bar = ttk.Frame(self, padding=12)
        bar.pack(side='bottom', fill='x')
        ttk.Button(bar, text='キャンセル', style='Secondary.Form.TButton', command=self.destroy).pack(side='right')
        self.accept_button = ttk.Button(bar, text='取り込む', style='Primary.Form.TButton', command=self.accept)
        self.accept_button.pack(side='right', padx=8)
        title = '追加' if mode == 'append' else '上書き（既存明細をすべて置換）'
        ttk.Label(self, text=f'{start[0]}年{start[1]}月〜{end[0]}年{end[1]}月　{title}',
                  font=('Yu Gothic UI', 12, 'bold')).pack(anchor='w', padx=14, pady=10)
        self.summary = ttk.Label(self, justify='left')
        self.summary.pack(anchor='w', padx=14)
        self.warning = ttk.Label(self, foreground='#b91c1c', wraplength=570)
        self.warning.pack(anchor='w', padx=14, pady=(4, 8))
        self.tabs = ttk.Notebook(self)
        self.tabs.pack(fill='both', expand=True, padx=14)
        periods = ttk.Frame(self.tabs, padding=8)
        candidates = ttk.Frame(self.tabs, padding=8)
        self.tabs.add(periods, text='月ごとの変更')
        self.tabs.add(candidates, text=f'重複候補 {len(self.positions)}件',
                      state='normal' if self.positions else 'disabled')
        self.months = ttk.Treeview(periods, columns=('month', 'count', 'expense', 'income', 'action'),
                                   show='headings')
        for key, label, width in zip(self.months['columns'],
                                     ('対象月', '件数', '確定支出（円）', '確定収入（円）', '処理'),
                                     (90, 110, 210, 210, 110)):
            self.months.heading(key, text=label)
            self.months.column(key, width=width, minwidth=min(85, width), anchor='center')
        self.months.tag_configure('clear', foreground='#b91c1c')
        self._pack_table(periods, self.months)
        if self.positions:
            tools = ttk.Frame(candidates)
            tools.pack(fill='x', pady=(0, 8))
            ttk.Button(tools, text='選択行の除外／戻す', command=self.toggle).pack(side='left')
            ttk.Button(tools, text='候補をすべて除外', command=self.exclude_all).pack(side='left', padx=8)
            ttk.Label(candidates, text='日付・支払先・利用前金額が同じ明細です。除外は月ごとの変更にも反映します。').pack(anchor='w')
            if mode == 'append':
                self.tabs.select(candidates)
        frame = ttk.Frame(candidates)
        frame.pack(fill='both', expand=True)
        self.tree = tree = ttk.Treeview(frame, columns=('state', 'date', 'category', 'partner', 'amount', 'memo'), show='headings')
        for key, label, width in zip(tree['columns'], ('処理', '日付', '分類', '支払先', '金額', 'メモ'),
                                     (65, 110, 110, 140, 85, 200)):
            tree.heading(key, text=label)
            tree.column(key, width=width)
        self._pack_table(frame, tree)
        for i, (key, index) in enumerate(self.positions):
            y, m, d, _ = manager._parse_key(key)
            row = imported[key][index]
            date = f'{y}/{m:02}/{d:02}' if d else f'{y}/{m:02}'
            tree.insert('', 'end', iid=str(i), values=('取込', date, manager.category_of_key(key), row[0], row[1], row[2]))
        tree.tag_configure('skip', foreground='#888888')
        tree.bind('<Double-1>', lambda e: self.toggle() if tree.identify_row(e.y) else None)
        tree.bind('<space>', lambda e: self.toggle() or 'break')
        self.bind('<Control-Return>', self.accept)
        self.refresh()
        self.show_ready(tree if self.tabs.index('current') else self.months)

    @staticmethod
    def _pack_table(frame, tree):
        v = ttk.Scrollbar(frame, command=tree.yview)
        h = ttk.Scrollbar(frame, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=v.set, xscrollcommand=h.set)
        v.pack(side='right', fill='y')
        h.pack(side='bottom', fill='x')
        tree.pack(fill='both', expand=True)

    def toggle(self):
        self._toggle_rows(map(int, self.tree.selection()))

    def exclude_all(self):
        self._toggle_rows(i for i, position in enumerate(self.positions) if position not in self.excluded)

    def _toggle_rows(self, indices):
        # プレビュー中は元のCSVと既存明細が固定。状態が変わる行だけを月計に加減する。
        changed = set()
        for i in indices:
            position = self.positions[i]
            key, index = position
            year, month, day, _ = self.manager._parse_key(key)
            period = year, month
            skip = position not in self.excluded
            if skip:
                self.excluded.add(position)
            else:
                self.excluded.remove(position)
            sign = -1 if skip else 1
            old, new = self.monthly[period]
            new = list(new)
            new[0] += sign
            new[1 if day else 2] += sign * cash_amount(self.imported[key][index])
            self.monthly[period] = old, tuple(new)
            changed.add(period)
            self.tree.set(str(i), 'state', '除外' if skip else '取込')
            self.tree.item(str(i), tags=('skip',) if skip else ())
        if changed:
            self.refresh(changed)

    @property
    def filtered(self):
        # 実際の取込内容は確定時に一度だけ構築する。
        if not self.excluded:
            return self.imported
        result = {}
        for key, rows in self.imported.items():
            included = [row for i, row in enumerate(rows) if (key, i) not in self.excluded]
            if included:
                result[key] = included
        return result

    def refresh(self, changed=None):
        before, after = sum_monthly_totals(self.monthly)
        self.summary.configure(text='　　'.join(
            f'{label} {a:,} → {b:,}{unit}（{b-a:+,}）'
            for label, unit, a, b in zip(('明細', '確定支出', '確定収入'), ('件', '円', '円'), before, after)),
            wraplength=575)
        self.cleared = []
        for (year, month), (old, new) in self.monthly.items():
            label = f'{year}-{month:02d}'
            clear = not new[0] and old[0] > 0
            if clear:
                self.cleared.append((label, old[0]))
            if changed is not None and (year, month) not in changed:
                continue
            action = ('全件削除' if clear else '置換' if old[0] and self.mode == 'replace'
                      else '変更なし' if old[0] == new[0] else '追加')
            changes = [f'{a:,} → {b:,}' for a, b in zip(old, new)]
            options = {'values': (label, *changes, action), 'tags': ('clear',) if clear else ()}
            if changed is None and not self.months.exists(label):
                self.months.insert('', 'end', iid=label, **options)
            else:
                self.months.item(label, **options)
        self.clear_text = ''
        if self.cleared:
            labels = '、'.join(f'{month}（{count}件）' for month, count in self.cleared[:3])
            if len(self.cleared) > 3:
                labels += f' ほか{len(self.cleared)-3}か月'
            self.clear_text = f'取込対象がないため、{labels} の明細は全件削除されます。'
            self.months.see(self.cleared[0][0])
        count = self.row_count - len(self.excluded)
        self.warning.configure(text=self.clear_text if count else '取込対象が0件のため実行できません。')
        self.accept_button.configure(text=f'{count}件を取り込む', state='normal' if count else 'disabled')

    def accept(self, event=None):
        if self.row_count == len(self.excluded):
            return
        if self.mode == 'replace':
            self.tabs.select(0)
            warning = self.clear_text + '\n' if self.clear_text else ''
            if not messagebox.askyesno('上書き確認', warning + '指定期間の全明細を取り込み内容で置き換えますか？',
                                       default='no', parent=self):
                return
        self.result = self.filtered
        self.destroy()
