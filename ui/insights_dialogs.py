"""支払い予定カレンダーと確定支出の比較。"""
from datetime import date
from tkinter import messagebox, ttk

from models.insights import monthly_forecast, payment_calendar, spending_analysis
from ui.base_dialog import BaseDialog
from ui.month_picker import MonthPicker


class _MonthlyReport(BaseDialog):
    def __init__(self, parent, app, title):
        super().__init__(parent, title, 940, 610)
        self.manager = app.data_manager
        footer = ttk.Frame(self, style='Form.TFrame', padding=(14, 10))
        footer.pack(side='bottom', fill='x')
        ttk.Button(footer, text='閉じる', command=self.destroy,
                   style='Secondary.Form.TButton').pack(side='right')
        self.note = ttk.Label(footer, style='Form.TLabel', foreground='#475569', wraplength=550)
        self.note.pack(side='left')
        self.bar = ttk.Frame(self, style='Form.TFrame', padding=(14, 12))
        self.bar.pack(fill='x')
        self.picker = MonthPicker(self.bar, app.current_year, app.current_month, self.refresh)
        self.picker.label.configure(style='Secondary.Form.TButton')
        ttk.Button(self.bar, text='◀', width=3, style='Small.Form.TButton',
                   command=lambda: self.picker.move(-1)).pack(side='left')
        self.picker.pack(side='left', padx=5)
        ttk.Button(self.bar, text='▶', width=3, style='Small.Form.TButton',
                   command=lambda: self.picker.move(1)).pack(side='left')
        self.summary = ttk.Label(self, style='Form.TLabel', font=('Yu Gothic UI', 11, 'bold'),
                                 wraplength=635, justify='left')
        self.summary.pack(fill='x', padx=16, pady=(2, 10))
        panel = ttk.Frame(self, style='Form.TFrame')
        panel.pack(fill='both', expand=True, padx=14)
        panel.rowconfigure(0, weight=1)
        panel.columnconfigure(0, weight=1)
        self.table = ttk.Treeview(panel, columns=[item[0] for item in self.columns],
                                  show='headings', selectmode='browse')
        for key, title, width, anchor in self.columns:
            self.table.column(key, width=width, minwidth=width // 2, anchor=anchor)
            self.table.heading(key, text=title)
        self.table.grid(row=0, column=0, sticky='nsew')
        vertical = ttk.Scrollbar(panel, orient='vertical', command=self.table.yview)
        horizontal = ttk.Scrollbar(panel, orient='horizontal', command=self.table.xview)
        vertical.grid(row=0, column=1, sticky='ns')
        horizontal.grid(row=1, column=0, sticky='ew')
        self.table.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.table.tag_configure('attention', foreground='#b91c1c')
        self.table.tag_configure('positive', foreground='#15803d')


class PaymentCalendarDialog(_MonthlyReport):
    columns = (
        ('day', '日付', 105, 'center'), ('name', '内容', 260, 'w'),
        ('method', '支払方法', 145, 'w'), ('amount', '金額（円）', 130, 'e'),
        ('state', '状態', 165, 'center'),
    )

    def __init__(self, parent, app):
        super().__init__(parent, app, '支払い予定カレンダー')
        self.remaining = ttk.Label(self.bar, style='Form.TLabel', font=('Yu Gothic UI', 11, 'bold'))
        self.remaining.pack(side='right')
        self.note.configure(text='下の一覧は定期支払いとカード引落のみ。カード払いの定期分は引落日にまとめます。'
                            '引落額は請求額を優先し、未入力なら未確定を含む見込み額です。')
        self.refresh(app.current_year, app.current_month)
        self.show_ready()

    def refresh(self, year, month):
        today = date.today()
        forecast = monthly_forecast(self.manager, year, month, today=today)
        self.summary.configure(text=(
            f'購入日基準　確定支出 {forecast.confirmed:,}円　未確定 {forecast.pending:,}円'
            f'（{forecast.pending_count}件）　今後の定期分 {forecast.upcoming:,}円\n'
            f'登録分の支出見込み {forecast.projected_expense:,}円　収支見込み {forecast.projected_balance:,}円'))
        self.table.delete(*self.table.get_children())
        remaining = 0
        for payment in payment_calendar(self.manager, year, month, today=today):
            if payment.day >= today and payment.state != '支払済':
                remaining += payment.amount
            weekday = '月火水木金土日'[payment.day.weekday()]
            self.table.insert('', 'end', tags=('attention',) if payment.state == '未確定' else (),
                              values=(f'{payment.day:%m/%d}（{weekday}）', payment.name,
                                      payment.method or '未設定', f'{payment.amount:,}', payment.state))
        if not self.table.get_children():
            self.table.insert('', 'end', values=('', 'この月の支払い予定はありません'))
        self.remaining.configure(text=f'定期・引落の残り（本日以降） {remaining:,}円')


class SpendingAnalysisDialog(_MonthlyReport):
    columns = (
        ('key', '項目', 235, 'w'), ('current', '当月（円）', 112, 'e'),
        ('share', '構成比', 80, 'e'), ('previous', '前月', 110, 'e'),
        ('delta', '前月差', 110, 'e'), ('last_year', '前年同月', 110, 'e'),
        ('annual_delta', '前年同月差', 110, 'e'),
    )
    dimensions = {'分類別': 'categories', '支払先別': 'partners', '支払方法別': 'methods',
                  '固定費・変動費': 'costs', '増減の内訳（分類／支払先）': 'breakdown'}

    def __init__(self, parent, app):
        super().__init__(parent, app, '支出分析')
        self.dimension = ttk.Combobox(self.bar, values=list(self.dimensions), state='readonly', width=28)
        self.dimension.current(0)
        self.dimension.pack(side='left', padx=15)
        self.dimension.bind('<<ComboboxSelected>>', lambda event: self.render())
        self.cost_bar = ttk.Frame(self, style='Form.TFrame', padding=(14, 2))
        self.category = ttk.Combobox(self.cost_bar, state='readonly', values=self.manager.category_names()[1:], width=15)
        self.category.current(0)
        self.category.bind('<<ComboboxSelected>>', self.show_cost)
        self.category.pack(side='left')
        self.cost = ttk.Combobox(self.cost_bar, state='readonly', values=('自動判定', '固定費', '変動費'), width=10)
        self.cost.pack(side='left', padx=6)
        self.show_cost()
        ttk.Button(self.cost_bar, text='全期間に適用', command=self.save_cost,
                   style='Small.Form.TButton').pack(side='left')
        for index, (key, *_) in enumerate(self.columns):
            self.table.heading(key, command=lambda i=index: self.sort(i))
        self.refresh(app.current_year, app.current_month)
        self.show_ready()

    def refresh(self, year, month):
        self.current, self.previous, self.last_year, points = spending_analysis(self.manager, year, month)
        total = self.current.total
        self.summary.configure(text=(
            f'確定支出 {total:,}円　前月差 {total - self.previous.total:+,}円　'
            f'前年同月差 {total - self.last_year.total:+,}円\n'
            f'{year}年の利用ポイント　{points:,} pt'))
        self.render()

    def show_cost(self, event=None):
        self.cost.set(self.manager.category_costs.get(self.category.get(), '自動判定'))

    def save_cost(self):
        previous = self.manager.category_costs.copy()
        if self.cost.current() == 0:
            self.manager.category_costs.pop(self.category.get(), None)
        else:
            self.manager.category_costs[self.category.get()] = self.cost.get()
        if previous == self.manager.category_costs:
            return
        try:
            self.manager.save_settings()
        except OSError as error:
            self.manager.category_costs = previous
            messagebox.showerror('集計設定', str(error), parent=self)
            return
        self.refresh(self.picker.year, self.picker.month)

    def _order(self):
        dimension = self.dimensions[self.dimension.get()]
        default = [4 if dimension == 'breakdown' else 1, True]
        order = self.view_state.get('sort:' + dimension)
        if (isinstance(order, list) and len(order) == 2 and type(order[0]) is int
                and 0 <= order[0] < len(self.columns) and type(order[1]) is bool):
            return order
        return default

    def sort(self, index):
        previous, reverse = self._order()
        dimension = self.dimensions[self.dimension.get()]
        self.view_state['sort:' + dimension] = [index, not reverse if previous == index else index != 0]
        self.render()

    def render(self):
        dimension = self.dimensions[self.dimension.get()]
        if dimension == 'costs':
            self.cost_bar.pack(fill='x', before=self.summary)
        else:
            self.cost_bar.pack_forget()
        index, reverse = self._order()
        for i, (key, title, *_) in enumerate(self.columns):
            arrow = (' ▼' if reverse else ' ▲') if index == i else ''
            self.table.heading(key, text=title + arrow)
        self.note.configure(text={
            'costs': '自動判定は定期支払いを固定費、ほかを変動費とします。分類ごとに集計方法を変更できます。',
            'breakdown': '同じ分類・支払先の前月との差です。赤は支出増、緑は支出減です。',
        }.get(dimension, 'ポイントを差し引いた確定支出を比較します。見出しのクリックで並べ替えできます。'))
        self.table.delete(*self.table.get_children())
        current, previous, last_year = (getattr(period, dimension)
                                       for period in (self.current, self.previous, self.last_year))
        rows = []
        total = self.current.total
        for key in sorted(set(current) | set(previous) | set(last_year)):
            amount = current[key]
            share = amount / total if total > 0 else 0
            name = ' ／ '.join(key) if dimension == 'breakdown' else key
            rows.append((name, amount, share, previous[key], amount - previous[key],
                         last_year[key], amount - last_year[key]))
        for name, amount, share, last, delta, annual, annual_delta in sorted(
                rows, key=lambda values: values[index], reverse=reverse):
            tag = ()
            if dimension == 'breakdown' and delta:
                tag = ('attention' if delta > 0 else 'positive',)
            self.table.insert('', 'end', tags=tag, values=(
                name, f'{amount:,}', f'{share:.1%}' if total > 0 else '—', f'{last:,}',
                f'{delta:+,}', f'{annual:,}', f'{annual_delta:+,}'))
        if not rows:
            self.table.insert('', 'end', values=('比較対象の明細はありません',))
