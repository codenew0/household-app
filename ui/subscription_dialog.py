"""サブスク、家賃、公共料金、分割払いなどの定期支払い登録。"""
import calendar
import datetime
import tkinter as tk
from tkinter import ttk, messagebox

from config import DefaultColumns
from ui.base_dialog import BaseDialog
from ui.month_picker import MonthPicker
from models.transactions import is_pending
from ui.form_widgets import scrollable_form, PaymentMethodPicker


class SubscriptionDialog(BaseDialog):
    cycles = {1: '毎月', 2: '2か月ごと', 3: '3か月ごと', 6: '半年ごと', 12: '毎年'}

    def __init__(self, parent, app):
        super().__init__(parent, '定期支払い', 1000, 680)
        self.app = app
        self.body, self.footer = scrollable_form(self)
        self.selected_id = None

        table = ttk.Frame(self.body)
        table.pack(fill='both', expand=True, padx=12, pady=12)
        columns = ('name', 'amount', 'cycle', 'method', 'next', 'status')
        self.tree = ttk.Treeview(table, columns=columns, show='headings', selectmode='browse', height=7)
        titles = ('名前', '1回の金額', '支払間隔・日', '支払方法', '次回登録日', '状態')
        for key, title, width in zip(columns, titles, (190, 100, 150, 125, 125, 100)):
            self.tree.heading(key, text=title)
            self.tree.column(key, width=width, minwidth=85, anchor='center')
        self.tree.column('name', anchor='w')
        self.tree.column('amount', anchor='e')
        yscroll = ttk.Scrollbar(table, command=self.tree.yview)
        xscroll = ttk.Scrollbar(table, orient='horizontal', command=self.tree.xview)
        self.tree.configure(xscrollcommand=xscroll.set, yscrollcommand=yscroll.set)
        yscroll.pack(side='right', fill='y')
        xscroll.pack(side='bottom', fill='x')
        self.tree.pack(fill='both', expand=True)
        self.tree.bind('<<TreeviewSelect>>', self.select)

        self.forecast = ttk.Label(self.body)
        self.forecast.pack(fill='x', padx=12, pady=(0, 10))

        self.heading = ttk.Label(self.body, font=('Yu Gothic UI', 11, 'bold'))
        self.heading.pack(anchor='w', padx=17, pady=(2, 4))
        form = ttk.Frame(self.body, padding=8)
        form.pack(fill='x', padx=12)
        for column in range(3):
            form.columnconfigure(column, weight=1, uniform='fields')

        def area(title, index):
            row, column = divmod(index, 3)
            ttk.Label(form, text=title).grid(row=row * 2, column=column, sticky='w', padx=5)
            frame = ttk.Frame(form)
            frame.grid(row=row * 2 + 1, column=column, padx=5, pady=(3, 9), sticky='ew')
            return frame

        manager = app.data_manager
        self.fields = {
            'kind': ttk.Combobox(area('種類', 0), state='readonly', values=manager.RECURRING_PAYMENT_TYPES),
            'name': ttk.Entry(area('名前（メモに登録）', 1)),
            'partner': ttk.Entry(area('支払先', 2)),
            'category': ttk.Combobox(area('分類', 3), state='readonly', values=self._categories()),
            'amount': ttk.Entry(area('1回の金額（円）', 4)),
            'method': PaymentMethodPicker(area('支払方法', 5), manager),
            'day': ttk.Combobox(area('支払日（毎回）', 8), state='readonly', values=list(range(1, 32))),
        }
        for field in self.fields.values():
            field.pack(fill='x')
        self.fields['kind'].bind('<<ComboboxSelected>>', self._kind_changed)
        start = area('自動登録の開始日', 6)
        today = datetime.date.today()
        self.start = MonthPicker(start, today.year, today.month, self._start_changed)
        self.start.label.configure(style='Period.Form.TButton')
        self.start.pack(side='left')
        self.start_day = ttk.Combobox(start, state='readonly', width=3)
        self.start_day.pack(side='left', padx=4)
        ttk.Label(start, text='日').pack(side='left')
        interval = area('支払間隔', 7)
        self.interval = ttk.Combobox(interval, values=[*self.cycles.values(), 'その他（月数）'],
                                     state='readonly', width=12)
        self.interval.pack(side='left', fill='x', expand=True)
        self.interval.bind('<<ComboboxSelected>>', self._show_cycle_fields)
        self.months = ttk.Spinbox(interval, from_=1, to=120, width=5)
        self.finite = tk.BooleanVar(self)
        self.limit = ttk.Checkbutton(form, text='支払回数を指定', variable=self.finite, command=self._show_cycle_fields)
        self.limit.grid(row=8, column=0, sticky='w', padx=5)
        self.count = ttk.Spinbox(form, from_=1, to=1200, width=7)
        self.count.grid(row=8, column=1, sticky='w', padx=5)

        self.enabled = tk.BooleanVar(value=True)
        ttk.Checkbutton(form, text='自動登録を有効にする', variable=self.enabled).grid(
            row=8, column=2, sticky='w', padx=5)
        ttk.Label(
            self.body,
            text='開始日以降の支払日に未確定で登録します。該当日がない月は月末になります。', wraplength=630,
        ).pack(anchor='w', padx=17, pady=10)

        ttk.Button(self.footer, text='新規', command=self.new).pack(side='left', padx=6)
        self.remove = ttk.Button(self.footer, text='削除', command=self.delete, style='Danger.Form.TButton')
        self.remove.pack(side='left')
        ttk.Button(self.footer, text='閉じる', command=self.close).pack(side='right', padx=6)
        self.submit = ttk.Button(self.footer, text='保存', command=self.save, style='Primary.Form.TButton')
        self.submit.pack(side='right')
        self.protocol('WM_DELETE_WINDOW', self.close)
        self.bind('<Escape>', lambda e: self.close() or 'break')
        self.bind('<Control-Return>', lambda e: self.save() or 'break')
        self.refresh()
        self.new()
        self.show_ready(self.fields['name'])

    def _categories(self):
        return [name for name in DefaultColumns.ITEMS + self.app.data_manager.custom_columns
                if name != '日付']

    @staticmethod
    def _set(entry, value):
        if isinstance(entry, ttk.Combobox):
            entry.set(value)
        else:
            entry.delete(0, 'end')
            entry.insert(0, value)

    def _kind_changed(self, event=None):
        kind = self.fields['kind'].get()
        self.fields['category'].set(self.app.data_manager.RECURRING_DEFAULT_CATEGORIES[kind])
        self._show_cycle_fields()

    def _start_changed(self, year, month):
        last = calendar.monthrange(year, month)[1]
        self.start_day.configure(values=list(range(1, last + 1)))
        self.start_day.set(min(int(self.start_day.get() or 1), last))

    def _show_cycle_fields(self, event=None):
        if self.interval.get() in self.cycles.values():
            self.months.pack_forget()
        else:
            self.months.pack(side='left', padx=4)
        installment = self.fields['kind'].get() == '分割払い'
        self.limit.configure(state='disabled' if installment else 'normal')
        if installment:
            self.finite.set(True)
        if self.finite.get():
            self.count.grid()
        else:
            self.count.grid_remove()

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        manager = self.app.data_manager
        existing, waiting = set(), set()
        if manager.subscriptions:
            for rows in manager.data.values():
                for row in rows:
                    if len(row) > 6 and row[6]:
                        existing.add(row[6])
                        if is_pending(row):
                            waiting.add(row[6].partition(':')[0])
        dates = {item['id']: date.isoformat() for item, date in manager.subscription_forecast(existing=existing)}
        year_total = manager.recurring_payment_year_total(existing=existing)
        self.forecast.configure(
            text=f'次回登録あり {len(dates)}件　｜　今後12か月の新規登録予定 {year_total:,}円（登録済みを除く）')
        for raw in manager.subscriptions:
            item = manager.recurring_payment_values(raw)
            status = '有効'
            if not item['enabled']:
                status = '停止中'
            elif item['id'] not in dates:
                status = '確認待ち' if item['id'] in waiting else '予定終了'
            n = item['interval_months']
            cycle = self.cycles.get(n, f'{n}か月ごと')
            self.tree.insert('', 'end', iid=item['id'], values=(
                item['name'], f"{int(item['amount']):,}円", f"{cycle}・{item['day']}日",
                item['method'], dates.get(item['id'], '—'), status))

    def _values(self):
        start = datetime.date(self.start.year, self.start.month, int(self.start_day.get()))
        interval = next((k for k, v in self.cycles.items() if v == self.interval.get()), self.months.get())
        return dict({key: entry.get().strip() for key, entry in self.fields.items()},
                    interval_months=interval, payment_count=self.count.get().strip() if self.finite.get() else '',
                    start_date=start.isoformat(), subscription_id=self.selected_id, enabled=self.enabled.get())

    def _discard(self):
        return (not hasattr(self, 'original') or self._values() == self.original or messagebox.askyesno(
            '未保存の変更', '入力中の変更を破棄しますか？', parent=self, default='no'))

    def close(self):
        if self._discard():
            self.destroy()

    def new(self):
        if self._discard():
            self.tree.selection_remove(*self.tree.selection())
            self._load()
            self.fields['name'].focus_set()

    def _load(self, item=None):
        if item is None:
            today = datetime.date.today()
            item = dict(kind='サブスクリプション', name='', partner='', amount='', day=today.day,
                        method='', start=today.isoformat(), interval_months=1, category='サブスク',
                        payment_count=0, enabled=True)
        self.selected_id = item.get('id')
        self.heading.configure(text=f"編集中：{item['name']}" if self.selected_id else '新しい定期支払い')
        self.submit.configure(text='変更を保存' if self.selected_id else '新規登録')
        self.remove.configure(state='normal' if self.selected_id else 'disabled')
        for key, entry in self.fields.items():
            self._set(entry, item[key])
        start = datetime.date.fromisoformat(item['start'])
        self.start.set(start.year, start.month)
        self.start_day.set(start.day)
        self._start_changed(start.year, start.month)
        months = item['interval_months']
        self.interval.set(self.cycles.get(months, 'その他（月数）'))
        self.months.set(months)
        self.finite.set(bool(item['payment_count']))
        self.count.set(item['payment_count'] or '')
        self.enabled.set(item['enabled'])
        self._show_cycle_fields()
        self.original = self._values()

    def select(self, event=None):
        selection = self.tree.selection()
        if not selection or self.selected_id == selection[0]:
            return
        if not self._discard():
            if self.selected_id:
                self.tree.selection_set(self.selected_id)
            else:
                self.tree.selection_remove(*selection)
            return
        manager = self.app.data_manager
        raw = next((s for s in manager.subscriptions if s.get('id') == selection[0]), None)
        if raw:
            self._load(manager.recurring_payment_values(raw))

    def save(self):
        manager = self.app.data_manager
        today = datetime.date.today()
        try:
            values = self._values()
            if self.finite.get() and (not values['payment_count'].isdecimal() or not int(values['payment_count'])):
                raise ValueError('支払回数を1〜1200回で入力してください。')
            record = manager.prepare_subscription(**values)
            dates = [due for _, due, _ in manager.pending_schedule(
                record, datetime.date.min, today, existing=manager.automatic_ids())]
            if dates and dates[0] < today:
                total = len(dates) * int(record['amount'])
                if not messagebox.askyesno('過去の支払いも登録',
                        f"{record['name']}：{dates[0]} 〜 {dates[-1]}\n"
                        f"未確定の明細を {len(dates)}件、合計 {total:,}円 登録します。\n"
                        '過去分が不要な場合は「いいえ」を選び、開始日を変更してください。',
                        parent=self, default='no'):
                    return
            record = manager.save_subscription(**values)
            self.selected_id = record['id']
            self.original = self._values()
        except (ValueError, OSError) as error:
            messagebox.showerror('登録エラー', str(error), parent=self)
            return
        try:
            manager.generate_due_subscriptions(today)
        except OSError as error:
            messagebox.showerror('設定は保存済みです', f'明細の登録に失敗しました。再度保存してください。\n{error}', parent=self)
        self.app._show_month(self.app.current_month)
        self.refresh()
        self.tree.selection_set(self.selected_id)
        self.tree.see(self.selected_id)
        self._load(record)

    def delete(self):
        if self.selected_id and messagebox.askyesno(
                '削除', f'「{self.original["name"]}」の定期支払い設定を削除しますか？登録済みの明細は残ります。',
                default='no', parent=self):
            previous = self.app.data_manager.subscriptions[:]
            try:
                self.app.data_manager.subscriptions = [
                    item for item in previous if item.get('id') != self.selected_id]
                self.app.data_manager.save_settings()
            except OSError as error:
                self.app.data_manager.subscriptions = previous
                messagebox.showerror('削除エラー', str(error), parent=self)
                return
            self.app._show_month(self.app.current_month)
            self.refresh()
            self._load()
