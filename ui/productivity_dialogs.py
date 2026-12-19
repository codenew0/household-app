"""明細一覧・入力支援・予算・復元の画面。"""
import datetime
from tkinter import ttk, messagebox
from ui.base_dialog import BaseDialog
from config import parse_integer
from ui.review_dialogs import table
from ui.ledger_dialog import LedgerListDialog
from ui.month_picker import MonthPicker


def refreshed(app):
    app._show_month(app.current_month)


class BudgetDialog(BaseDialog):
    def __init__(self, parent, app):
        super().__init__(parent, '予算・残額・前月比較', 920, 620)
        self.app = app
        self.manager = app.data_manager
        self._spending = {}
        bar = ttk.Frame(self, padding=12)
        bar.pack(fill='x')
        self.month_picker = MonthPicker(bar, app.current_year, app.current_month, self.pick_month)
        self.month_picker.label.configure(style='Period.Form.TButton')
        self.month_picker.pack(side='left')
        self.copy_button = ttk.Button(bar, text='前月の予算を引き継ぐ', command=self.copy_previous)
        self.copy_button.pack(side='right')
        footer = ttk.Frame(self, padding=12)
        footer.pack(side='bottom', fill='x')
        self.hint = ttk.Label(footer, wraplength=620)
        self.hint.pack(anchor='w', pady=(0, 8))
        self.scope = ttk.Combobox(footer, state='readonly', width=13, values=('この月だけ', '毎月の基本額'))
        self.scope.current(0)
        self.scope.bind('<<ComboboxSelected>>', self.select)
        self.scope.pack(side='left')
        self.amount = ttk.Entry(footer, width=13)
        self.amount.pack(side='left', padx=(10, 4))
        ttk.Label(footer, text='円').pack(side='left')
        self.submit = ttk.Button(footer, text='予算を保存', command=self.save, style='Primary.Form.TButton')
        self.submit.pack(side='left', padx=10)
        ttk.Button(footer, text='閉じる', command=self.destroy).pack(side='right')
        self.tree = table(self, [('name', '分類', 135), ('budget', '予算', 112), ('source', '適用', 76),
                                 ('spent', '確定支出', 105), ('remaining', '残額', 106),
                                 ('previous', '前月支出', 106), ('change', '前月との差', 110)])
        for column in ('budget', 'spent', 'remaining', 'previous', 'change'):
            self.tree.column(column, anchor='e')
        self.tree.tag_configure('over', foreground='#ba2020')
        self.tree.bind('<<TreeviewSelect>>', self.select)
        self.tree.bind('<Double-1>', lambda e: self.amount.focus_set())
        self.amount.bind('<Return>', self.save)
        self.bind('<Control-Return>', self.save)
        self.refresh()
        self.show_ready(self.tree)

    def pick_month(self, year, month):
        self.month_picker.set(year, month)
        self.refresh()

    def refresh(self):
        selected = self.tree.selection()
        date = datetime.date(self.month_picker.year, self.month_picker.month, 1)
        self.period = date.isoformat()[:7]
        previous = date - datetime.timedelta(days=1) if date > datetime.date.min else None
        # 予算画面を開いている間は明細は変わらない。月移動で前月になった集計も再利用。
        for month in (date, previous):
            if month and month not in self._spending:
                self._spending[month] = self.manager.monthly_spending(month.year, month.month)
        now = self._spending[date]
        before = self._spending.get(previous, {})
        budgets = self.manager.budgets.get(self.period, {})
        defaults = self.manager.budgets.get('default', {})
        last_month = self.manager.budgets.get(previous.isoformat()[:7], {}) if previous else {}
        self.to_copy = {key: value for key, value in last_month.items() if key not in budgets}
        self.copy_button.configure(state='normal' if self.to_copy else 'disabled')
        self.tree.delete(*self.tree.get_children())
        for column, name in enumerate(['月全体'] + self.app.get_all_columns()[1:]):
            key = str(column)
            spent = now.get(column, 0) if column else sum(now.values())
            last = before.get(column, 0) if column else sum(before.values())
            budget = budgets.get(key, defaults.get(key))
            source = 'この月' if key in budgets else '基本額' if key in defaults else '—'
            values = (name, f'{budget:,}' if budget is not None else '未設定', source,
                      f'{spent:,}', f'{budget - spent:,}' if budget is not None else '—',
                      f'{last:,}', f'{spent-last:+,}')
            self.tree.insert('', 'end', iid=key, values=values,
                             tags=('over',) if budget is not None and spent > budget else ())
        if selected and self.tree.exists(selected[0]):
            self.tree.selection_set(selected)
            self.tree.see(selected[0])
        self.select()

    def select(self, event=None):
        selected = self.tree.selection()
        self.amount.configure(state='normal')
        self.amount.delete(0, 'end')
        self.submit.configure(state='normal' if selected else 'disabled')
        if not selected:
            self.amount.configure(state='disabled')
            self.hint.configure(text='予算を設定する行を選んでください。月全体と分類別の予算は別々に設定できます。')
            return
        key = selected[0]
        scope = self.period if self.scope.current() == 0 else 'default'
        value = self.manager.budgets.get(scope, {}).get(key)
        if value is not None:
            self.amount.insert(0, f'{value:,}')
        help_text = ('空欄で保存すると基本額に戻ります。' if scope == self.period else
                     '月別に設定した予算が優先されます。空欄で基本額を解除します。')
        self.hint.configure(text=f"{self.tree.set(key, 'name')} の予算　｜　{help_text}")

    def _save_budget(self, scope, values):
        previous = self.manager.budgets
        if previous.get(scope, {}) == values:
            return
        self.manager.budgets = {**previous, scope: values}
        try:
            self.manager.save_settings()
        except OSError as error:
            self.manager.budgets = previous
            messagebox.showerror('予算の保存エラー', str(error), parent=self)
            return
        self.refresh()

    def copy_previous(self):
        if self.to_copy and messagebox.askyesno(
                '予算を引き継ぐ', f'前月に個別設定した予算を {self.period} の {len(self.to_copy)} 行にコピーします。'
                'この月に設定済みの金額は変更しません。', parent=self):
            self._save_budget(self.period, {**self.manager.budgets.get(self.period, {}), **self.to_copy})

    def save(self, event=None):
        if not self.tree.selection():
            return
        scope = self.period if self.scope.current() == 0 else 'default'
        budgets = self.manager.budgets.get(scope, {}).copy()
        key = self.tree.selection()[0]
        value = self.amount.get().strip()
        if value:
            try:
                amount = parse_integer(value)
                if amount < 0 or not any(c.isdecimal() for c in value):
                    raise ValueError
            except ValueError:
                messagebox.showwarning('予算', '予算は0以上の整数で入力してください。', parent=self)
                self.amount.focus_set()
                return
            budgets[key] = amount
        else:
            budgets.pop(key, None)
        self._save_budget(scope, budgets)
        return 'break'


class RecoveryDialog(BaseDialog):
    def __init__(self, parent, app):
        super().__init__(parent, 'バックアップから復元', 900, 560)
        self.app = app
        self.points = app.data_manager.restore_points()
        footer = ttk.Frame(self, padding=12)
        footer.pack(side='bottom', fill='x')
        self.restore_button = ttk.Button(footer, text='選択した時点へ復元', command=self.restore,
                                         state='disabled', style='Primary.Form.TButton')
        self.restore_button.pack(side='left')
        ttk.Button(footer, text='閉じる', command=self.destroy).pack(side='right')
        text = ('全期間の明細と設定が対象です。復元直前の状態も保存します。' if self.points
                else '復元できるバックアップはまだありません。')
        ttk.Label(self, text=text, wraplength=570).pack(anchor='w', padx=14, pady=10)
        self.tree = table(self, [('time', '保存日時', 180), ('label', '操作', 290), ('count', '明細数', 95)])
        for index, (_, created, label, count) in enumerate(self.points):
            self.tree.insert('', 'end', iid=str(index), values=(created[:19].replace('T', ' '), label, count))
        self.tree.bind('<<TreeviewSelect>>', lambda e: self.restore_button.configure(
            state='normal' if self.tree.selection() else 'disabled'))
        self.show_ready(self.tree)

    def restore(self):
        if not self.tree.selection():
            return
        point = self.points[int(self.tree.selection()[0])]
        manager = self.app.data_manager
        if not messagebox.askyesno('全体を復元',
                f'{point[1][:19].replace("T", " ")} の状態（明細 {point[3]}件）に戻します。\n'
                'その後の変更も戻ります。よろしいですか？', default='no', parent=self):
            return
        locks = sorted(manager.closed_months)
        if locks and not messagebox.askyesno(
                '締め済みの月も復元しますか？',
                f'締め済み {len(locks)}か月：{"、".join(locks[:8])}{" ほか" if len(locks) > 8 else ""}\n'
                'これらの明細と月締めの状態もバックアップの内容に戻ります。',
                default='no', parent=self):
            return
        try:
            manager.restore_snapshot(point[0], include_closed=bool(locks))
            self.app._recreate_treeview(); refreshed(self.app)
            self.app.undo_stack.clear()
            self.app.redo_stack.clear()
            self.destroy()
        except (OSError, ValueError, KeyError) as error:
            messagebox.showerror('復元エラー', str(error), parent=self)
