"""カード請求の確認: 購入日で入力した明細を、締め日・引落日から引落日ごとに集計する。

カード会社の請求額を入力すると差額を表示する。差額があれば下の一覧から
入力漏れ・金額違いを探せる（明細CSVの照合は「明細の取り込み・照合」）。
"""
import calendar
import datetime
from tkinter import ttk, messagebox

from config import parse_integer
from models.master_data import add_months, billing_difference
from ui.base_dialog import BaseDialog
from ui.month_picker import MonthPicker

PERIODS = {'指定月のみ': (0, 0), '前後6か月': (6, 6), '過去12か月': (11, 0), '過去24か月': (23, 0)}


def billing_period(year, month, period):
    back, ahead = PERIODS[period]
    start = max((1, 1), add_months(year, month, -back))
    end = min((9999, 12), add_months(year, month, ahead))
    return datetime.date(*start, 1), datetime.date(*end, calendar.monthrange(*end)[1])


class BillingDialog(BaseDialog):
    def __init__(self, parent, app, method=None, due=None):
        super().__init__(parent, 'カード請求の確認', 1000, 680)
        self.app = app
        self.manager = app.data_manager
        self.groups = []
        self.current = None
        self.minsize(820, 450)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)
        self.rowconfigure(4, weight=1)

        bar = ttk.Frame(self, style='Form.TFrame')
        bar.grid(row=0, column=0, sticky='ew', padx=14, pady=(12, 6))
        ttk.Label(bar, text='支払方法', style='Form.TLabel').pack(side='left')
        self.method = ttk.Combobox(bar, state='readonly', width=18)
        self.method.pack(side='left', padx=(6, 14))
        self.method.set(method or '')
        self.method.bind('<<ComboboxSelected>>', self.change_filter)
        ttk.Label(bar, text='引落月', style='Form.TLabel').pack(side='left')
        year, month = (due.year, due.month) if due else (app.current_year, app.current_month)
        self.picker = MonthPicker(bar, year, month, self.change_filter)
        self.picker.label.configure(style='Small.Form.TButton')
        self.picker.pack(side='left', padx=6)
        self.period = ttk.Combobox(bar, state='readonly', width=12, values=list(PERIODS))
        self.period.set('前後6か月')
        self.period.pack(side='left', padx=(6, 14))
        self.period.bind('<<ComboboxSelected>>', self.change_filter)
        ttk.Button(bar, text='締め日・引落日を設定', style='Secondary.Form.TButton',
                   command=self.open_settings).pack(side='right')

        self.notice = ttk.Label(self, text='', style='Form.TLabel', foreground='#64748b')
        self.notice.grid(row=1, column=0, sticky='w', padx=14)

        self.summary = ttk.Treeview(self, columns=('date', 'count', 'total', 'pending', 'actual', 'diff', 'state'),
                                    show='headings', selectmode='browse', height=8)
        for key, title, width in (('date', '引落日', 110), ('count', '件数', 60), ('total', '家計の合計', 120),
                                  ('pending', '未確定', 70), ('actual', 'カード会社の請求額', 140),
                                  ('diff', '請求 − 家計', 100), ('state', '確認', 170)):
            self.summary.heading(key, text=title)
            self.summary.column(key, width=width, anchor='center')
        self.summary.tag_configure('diff', foreground='#b91c1c')
        self.summary.tag_configure('ok', foreground='#15803d')
        self.place_table(self.summary, 2)
        self.summary.bind('<<TreeviewSelect>>', lambda e: self.show_entries())

        actual = ttk.Frame(self, style='Form.TFrame')
        actual.grid(row=3, column=0, sticky='ew', padx=14, pady=8)
        self.actual_label = ttk.Label(actual, style='Form.TLabel')
        self.actual_label.pack(side='left')
        self.actual = ttk.Entry(actual, width=14)
        self.actual.pack(side='left', padx=6)
        self.actual.bind('<Return>', lambda e: self.save_actual())
        self.save_button = ttk.Button(actual, text='請求額を保存', style='Primary.Form.TButton', command=self.save_actual)
        self.save_button.pack(side='left')
        self.clear_button = ttk.Button(actual, text='請求額を削除', style='Secondary.Form.TButton', command=self.clear_actual)
        self.clear_button.pack(side='left', padx=6)

        self.entries = ttk.Treeview(self, columns=('purchase', 'category', 'partner', 'amount', 'memo', 'status'),
                                    show='headings', selectmode='browse')
        for key, title, width in (('purchase', '購入日', 100), ('category', '分類', 110), ('partner', '支払先', 200),
                                  ('amount', '請求額', 100), ('memo', 'メモ', 260), ('status', '状態', 70)):
            self.entries.heading(key, text=title)
            self.entries.column(key, width=width, anchor='w' if key in ('partner', 'memo') else 'center')
        self.entries.tag_configure('pending', foreground='red')
        self.place_table(self.entries, 4)
        self.entries.bind('<Double-1>', self.navigate)
        self.entries.bind('<Return>', lambda e: self.navigate() or 'break')

        footer = ttk.Frame(self, style='Form.TFrame')
        footer.grid(row=5, column=0, sticky='ew', padx=14, pady=10)
        ttk.Label(footer, text='明細をダブルクリックで編集できます。', style='Form.TLabel',
                  foreground='#64748b').pack(side='left')
        ttk.Button(footer, text='閉じる', style='Secondary.Form.TButton', command=self.close).pack(side='right')
        self.protocol('WM_DELETE_WINDOW', self.close)
        self.bind('<Escape>', lambda e: self.close() or 'break')
        self.bind('<Control-Return>', lambda e: self.save_actual())
        self.actual.bind('<Control-Return>', lambda e: self.save_actual() or 'break')

        self.load_methods(due)
        self.show_ready()

    def place_table(self, tree, row):
        tree.grid(row=row, column=0, sticky='nsew', padx=(14, 0))
        scroll = ttk.Scrollbar(self, command=tree.yview)
        scroll.grid(row=row, column=1, sticky='ns', padx=(0, 14))
        tree.configure(yscrollcommand=scroll.set)

    def load_methods(self, due=None):
        rules = self.manager.payment_method_rules
        methods = dict.fromkeys(name for name in self.manager.payment_methods if name in rules)
        methods.update(dict.fromkeys(rules))
        for key in self.manager.billing_actuals:
            name, _, _ = key.rpartition('|')
            if name:
                methods[name] = None
        self.method['values'] = tuple(methods)
        if self.method.get() not in methods:
            self.method.set(next(iter(methods), ''))
        self.refresh(due)

    def confirm_discard(self):
        if not self.current or self.actual.get().strip() == self.initial_actual:
            return True
        return messagebox.askyesno('請求額が未保存です', '入力中の請求額を破棄しますか？',
                                   parent=self, default='no')

    def close(self):
        if self.confirm_discard():
            self.destroy()

    def open_settings(self):
        from ui.payment_methods_dialog import PaymentMethodsDialog
        if not self.confirm_discard():
            return
        dialog = PaymentMethodsDialog(self, self.manager, self.method.get())
        self.wait_window(dialog)
        if self.winfo_exists():
            self.grab_set()
            self.load_methods(self.current['date'] if self.current else None)

    def change_filter(self, *_):
        if not self.confirm_discard():
            method, period, year, month = self.filters
            self.method.set(method)
            self.period.set(period)
            self.picker.set(year, month)
            return
        self.refresh()

    def refresh(self, due=None):
        method, period = self.method.get(), self.period.get()
        year, month = self.picker.year, self.picker.month
        self.filters = method, period, year, month
        self.summary.delete(*self.summary.get_children())
        self.groups = []
        self.display_group(None)
        if not method:
            self.notice.configure(text='「締め日・引落日を設定」でカードの支払方法と締め日を登録してください。')
            return
        rule = self.manager.payment_method_rules.get(method)
        first, last = billing_period(year, month, period)
        span = f'{first:%Y年%m月} ～ {last:%Y年%m月}'
        if rule:
            def unit(day):
                return '末日' if day == 31 else f'{day}日'
            offset = '翌々月' if rule['month_offset'] == 2 else '翌月'
            timing = f'{unit(rule["closing_day"])}締め・{offset}{unit(rule["payment_day"])}引落'
        else:
            timing = '締め日未設定のため保存済みの請求額のみ'
        self.groups = self.manager.billing_summary(method, first, last)
        hint = '家計の合計はポイント差引後。未確定の明細も含みます。' if self.groups else '対象の請求はありません。'
        self.notice.configure(text=f'{span}　{timing}　{hint}')
        today = datetime.date.today()
        target = due or datetime.date(year, month, min(today.day, calendar.monthrange(year, month)[1]))
        selected = '0'
        for index, group in enumerate(self.groups):
            self.summary.insert('', 'end', iid=str(index), **self._summary_row(group, today))
            if group['date'] <= target:
                selected = str(index)
        if self.groups:
            if not due:
                selected = next((str(i) for i, g in enumerate(self.groups)
                                 if (g['date'].year, g['date'].month) == (year, month)), selected)
            self.summary.selection_set(selected)
            self.summary.focus(selected)
            self.summary.see(selected)
            self.show_entries()

    @staticmethod
    def _summary_row(group, today):
        actual = group['actual']
        state = billing_difference(group['total'], actual)
        if actual is None:
            diff, tag = '', ()
            if group['date'] > today:
                state = '引落前'
        else:
            difference = actual - group['total']
            diff = f'{difference:+,}' if difference else '0'
            tag = ('diff',) if difference else ('ok',)
        return dict(tags=tag, values=(
            group['date'].isoformat(), len(group['entries']), f"{group['total']:,}",
            group['pending'] or '', f'{actual:,}' if actual is not None else '', diff, state))

    def show_entries(self):
        selected = self.summary.selection()
        group = self.groups[int(selected[0])] if selected else None
        if self.current is group:
            return
        if not self.confirm_discard():
            item = str(self.groups.index(self.current))
            self.summary.selection_set(item)
            self.summary.focus(item)
            self.summary.see(item)
            return
        self.display_group(group)

    def _display_actual(self, group):
        self.actual.configure(state='normal')
        self.actual.delete(0, 'end')
        recorded = group and group['actual'] is not None
        self.initial_actual = str(group['actual']) if recorded else ''
        self.actual.insert(0, self.initial_actual)
        self.actual_label.configure(text=f"{group['date']} の請求額（円）" if group else '請求額（円）')
        self.clear_button.configure(state='normal' if recorded else 'disabled')
        self.save_button.configure(state='normal' if group else 'disabled')
        if not group:
            self.actual.configure(state='disabled')

    def display_group(self, group):
        self.current = group
        self.entries.delete(*self.entries.get_children())
        self._display_actual(group)
        if not group:
            return
        for index, (purchase, key, _, row) in enumerate(group['entries']):
            pending = len(row) > 5 and row[5] == '未確定'
            self.entries.insert('', 'end', iid=str(index), tags=('pending',) if pending else (), values=(
                purchase.isoformat(), self.manager.category_of_key(key) or '', row[0],
                f'{self.manager.charged_amount(row):,}', row[2], '未確定' if pending else ''))

    def clear_actual(self):
        if self.current and self.current['actual'] is not None and messagebox.askyesno(
                '請求額を削除', f"{self.current['date']} の請求額を削除しますか？\n購入明細は残ります。",
                parent=self, default='no'):
            self.save_actual(clear=True)

    def save_actual(self, clear=False):
        if not self.current:
            return
        due = self.current['date']
        try:
            if not clear and not any(char.isdecimal() for char in self.actual.get()):
                raise ValueError
            amount = None if clear else parse_integer(self.actual.get().strip())
            self.manager.set_billing_actual(self.method.get(), due, amount)
        except (ValueError, OSError) as error:
            messagebox.showerror('請求額', '金額は整数で入力してください。' if isinstance(error, ValueError) else str(error),
                                 parent=self)
            return
        if clear and not self.current['entries']:
            self.load_methods(due)  # 購入明細のない最後の請求を消すと支払方法の候補も変わり得る。
            return
        self.current['actual'] = amount
        index = self.groups.index(self.current)
        self.summary.item(str(index), **self._summary_row(self.current, datetime.date.today()))
        self._display_actual(self.current)

    def navigate(self, event=None):
        from ui.transaction_dialog import TransactionDialog
        selected = self.entries.selection()
        if event and not self.entries.identify_row(event.y):
            return
        if not self.current or not selected or not self.confirm_discard():
            return
        _, key, index, _ = self.current['entries'][int(selected[0])]
        dialog = TransactionDialog(self, self.app, key, self.manager.category_of_key(key) or '明細',
                                   focus_index=index)
        self.wait_window(dialog)
        if self.winfo_exists():
            self.grab_set()
            self.refresh(self.current['date'])
