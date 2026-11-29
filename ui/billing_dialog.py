"""カード請求の確認: 購入日で入力した明細を、締め日・引落日から引落日ごとに集計する。

カード会社の請求額を入力すると差額を表示する。差額があれば下の一覧から
入力漏れ・金額違いを探せる（明細CSVの照合は「明細の取り込み・照合」）。
"""
import datetime
from tkinter import ttk, messagebox

from config import parse_integer
from models.master_data import add_months
from ui.base_dialog import BaseDialog
from ui.form_widgets import setup_form_styles

PERIODS = {'前後6か月': (6, 2), '過去12か月': (12, 2), '過去24か月': (24, 2)}


class BillingDialog(BaseDialog):
    def __init__(self, parent, app):
        super().__init__(parent, 'カード請求の確認', 1000, 680)
        self.app = app
        self.manager = app.data_manager
        self.groups = []
        setup_form_styles(self)
        self.configure(bg='#f5f7fb')
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)
        self.rowconfigure(4, weight=1)

        bar = ttk.Frame(self, style='Form.TFrame')
        bar.grid(row=0, column=0, sticky='ew', padx=14, pady=(12, 6))
        ttk.Label(bar, text='支払方法', style='Form.TLabel').pack(side='left')
        self.method = ttk.Combobox(bar, state='readonly', width=18)
        self.method.pack(side='left', padx=(6, 14))
        self.method.bind('<<ComboboxSelected>>', lambda e: self.refresh())
        ttk.Label(bar, text='期間', style='Form.TLabel').pack(side='left')
        self.period = ttk.Combobox(bar, state='readonly', width=12, values=list(PERIODS))
        self.period.set('前後6か月')
        self.period.pack(side='left', padx=(6, 14))
        self.period.bind('<<ComboboxSelected>>', lambda e: self.refresh())
        ttk.Button(bar, text='締め日・引落日の設定…', style='Secondary.Form.TButton',
                   command=self.open_settings).pack(side='right')

        self.notice = ttk.Label(self, text='', style='Form.TLabel', foreground='#64748b')
        self.notice.grid(row=1, column=0, sticky='w', padx=14)

        self.summary = ttk.Treeview(self, columns=('date', 'count', 'total', 'pending', 'actual', 'diff', 'state'),
                                    show='headings', selectmode='browse', height=8)
        for key, title, width in (('date', '引落日', 110), ('count', '件数', 60), ('total', '家計の合計', 120),
                                  ('pending', '未確定', 70), ('actual', 'カード会社の請求額', 140),
                                  ('diff', '差額', 100), ('state', '確認', 120)):
            self.summary.heading(key, text=title)
            self.summary.column(key, width=width, anchor='center')
        self.summary.tag_configure('diff', foreground='#b91c1c')
        self.summary.tag_configure('ok', foreground='#15803d')
        self.summary.grid(row=2, column=0, sticky='nsew', padx=14)
        self.summary.bind('<<TreeviewSelect>>', lambda e: self.show_entries())

        actual = ttk.Frame(self, style='Form.TFrame')
        actual.grid(row=3, column=0, sticky='ew', padx=14, pady=8)
        ttk.Label(actual, text='選んだ引落日の請求額（カード会社の明細・アプリの金額）', style='Form.TLabel').pack(side='left')
        self.actual = ttk.Entry(actual, width=14)
        self.actual.pack(side='left', padx=6)
        self.actual.bind('<Return>', lambda e: self.save_actual())
        ttk.Button(actual, text='記録', style='Primary.Form.TButton', command=self.save_actual).pack(side='left')
        ttk.Label(actual, text='空欄で記録を消去', style='Form.TLabel', foreground='#64748b').pack(side='left', padx=8)

        self.entries = ttk.Treeview(self, columns=('purchase', 'category', 'partner', 'amount', 'memo', 'status'),
                                    show='headings', selectmode='browse')
        for key, title, width in (('purchase', '購入日', 100), ('category', '分類', 110), ('partner', '支払先', 200),
                                  ('amount', '請求額', 100), ('memo', 'メモ', 260), ('status', '状態', 70)):
            self.entries.heading(key, text=title)
            self.entries.column(key, width=width, anchor='w' if key in ('partner', 'memo') else 'center')
        self.entries.tag_configure('pending', foreground='red')
        self.entries.grid(row=4, column=0, sticky='nsew', padx=14)
        self.entries.bind('<Double-1>', lambda e: self.navigate())

        footer = ttk.Frame(self, style='Form.TFrame')
        footer.grid(row=5, column=0, sticky='ew', padx=14, pady=10)
        ttk.Label(footer, text='下の明細をダブルクリックするとメイン表の購入日へ移動します。', style='Form.TLabel',
                  foreground='#64748b').pack(side='left')
        ttk.Button(footer, text='閉じる', style='Secondary.Form.TButton', command=self.destroy).pack(side='right')
        self.bind('<Escape>', lambda e: self.destroy())

        self.load_methods()
        self.show_ready()

    def load_methods(self):
        methods = [name for name in self.manager.payment_methods if name in self.manager.payment_method_rules]
        self.method['values'] = methods
        if self.method.get() not in methods:
            self.method.set(methods[0] if methods else '')
        if not methods:
            self.notice.configure(text='締め日・引落日を設定した支払方法がありません。右上の「締め日・引落日の設定」から設定してください。')
        self.refresh()

    def open_settings(self):
        from ui.payment_methods_dialog import PaymentMethodsDialog
        dialog = PaymentMethodsDialog(self, self.manager)
        self.wait_window(dialog)
        if self.winfo_exists():
            self.grab_set()
            self.load_methods()

    def refresh(self):
        method = self.method.get()
        self.summary.delete(*self.summary.get_children())
        self.entries.delete(*self.entries.get_children())
        self.groups = []
        if not method:
            return
        rule = self.manager.payment_method_rules[method]
        unit = lambda day: '末日' if day == 31 else f'{day}日'
        self.notice.configure(text=f'{method}: {unit(rule["closing_day"])}締め・'
                                   f'{"翌々月" if rule["month_offset"] == 2 else "翌月"}{unit(rule["payment_day"])}引落。'
                                   '家計の合計は「利用前金額−ポイント」で、未確定の明細も含みます。')
        today = datetime.date.today()
        back, ahead = PERIODS[self.period.get()]
        first = datetime.date(*add_months(today.year, today.month, -back), 1)
        last_year, last_month = add_months(today.year, today.month, ahead + 1)
        last = datetime.date(last_year, last_month, 1) - datetime.timedelta(days=1)
        self.groups = self.manager.billing_summary(method, first, last)
        for index, group in enumerate(self.groups):
            actual = group['actual']
            if actual is None:
                diff, state, tag = '', '請求額 未入力' if group['date'] <= today else '引落前', ()
            else:
                difference = group['total'] - actual
                diff = f'{difference:+,}' if difference else '0'
                state, tag = ('一致', ('ok',)) if not difference else ('差額あり', ('diff',))
            self.summary.insert('', 'end', iid=str(index), tags=tag, values=(
                group['date'].isoformat(), len(group['entries']), f"{group['total']:,}",
                group['pending'] or '', f'{actual:,}' if actual is not None else '', diff, state))
        if self.groups:
            # 直近の引落（今日以前で最新、無ければ最初）を選ぶ
            past = [i for i, group in enumerate(self.groups) if group['date'] <= today]
            target = str(past[-1] if past else 0)
            self.summary.selection_set(target)
            self.summary.see(target)

    def selected_group(self):
        selected = self.summary.selection()
        return self.groups[int(selected[0])] if selected else None

    def show_entries(self):
        group = self.selected_group()
        self.entries.delete(*self.entries.get_children())
        self.actual.delete(0, 'end')
        if not group:
            return
        if group['actual'] is not None:
            self.actual.insert(0, str(group['actual']))
        for index, (purchase, key, _, row) in enumerate(group['entries']):
            pending = len(row) > 5 and row[5] == '未確定'
            self.entries.insert('', 'end', iid=str(index), tags=('pending',) if pending else (), values=(
                purchase.isoformat(), self.manager.category_of_key(key) or '', row[0],
                f'{self.manager.charged_amount(row):,}', row[2], '未確定' if pending else ''))

    def save_actual(self):
        group = self.selected_group()
        if not group:
            return
        text = self.actual.get().strip()
        try:
            amount = parse_integer(text) if text else None
            self.manager.set_billing_actual(self.method.get(), group['date'], amount)
        except (ValueError, OSError) as error:
            messagebox.showerror('請求額', '金額は整数で入力してください。' if isinstance(error, ValueError) else str(error),
                                 parent=self)
            return
        selected = self.summary.selection()[0]
        self.refresh()
        self.summary.selection_set(selected)

    def navigate(self):
        group, selected = self.selected_group(), self.entries.selection()
        if not group or not selected:
            return
        purchase, key, _, _ = group['entries'][int(selected[0])]
        parsed = self.manager._parse_key(key)
        self.app.go_to(parsed[0], parsed[1], parsed[2], parsed[3])
        self.destroy()
