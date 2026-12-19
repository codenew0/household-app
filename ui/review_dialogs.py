"""見直し候補と月締め。警告を表示するだけで、自動では明細を書き換えない。"""
import tkinter as tk
from tkinter import messagebox, ttk

from models.review import closing_summary, review_entries, review_id
from models.master_data import billing_difference
from ui.billing_dialog import BillingDialog
from ui.ledger_dialog import LedgerListDialog
from ui.base_dialog import BaseDialog
from ui.transaction_dialog import TransactionDialog


def table(parent, headings):
    frame = ttk.Frame(parent)
    frame.pack(fill='both', expand=True, padx=14, pady=8)
    tree = ttk.Treeview(frame, columns=[key for key, _, _ in headings], show='headings', selectmode='browse')
    for key, label, width in headings:
        tree.heading(key, text=label)
        tree.column(key, width=width, minwidth=50)
    y = ttk.Scrollbar(frame, command=tree.yview)
    x = ttk.Scrollbar(frame, orient='horizontal', command=tree.xview)
    tree.configure(yscrollcommand=y.set, xscrollcommand=x.set)
    y.pack(side='right', fill='y')
    x.pack(side='bottom', fill='x')
    tree.pack(fill='both', expand=True)
    return tree


class ReviewDialog(BaseDialog):
    def __init__(self, parent, app):
        super().__init__(parent, '要確認一覧', 980, 580)
        self.app = app
        bar = ttk.Frame(self, padding=12)
        bar.pack(fill='x')
        self.title_label = ttk.Label(bar)
        self.title_label.pack(side='left')
        filters = ttk.Frame(self, padding=(12, 0))
        filters.pack(fill='x')
        self.filter = ttk.Combobox(filters, state='readonly', width=18, values=(
            'すべての理由', '重複候補', '高額', '支払方法なし', '30日以上未確定', '入力エラー'))
        self.filter.current(0)
        self.filter.bind('<<ComboboxSelected>>', lambda e: self.render())
        self.filter.pack(side='left')
        self.done = tk.BooleanVar(self)
        ttk.Checkbutton(filters, text='確認済みだけを表示', variable=self.done,
                        command=self.render).pack(side='left', padx=10)
        self.current = tk.BooleanVar(self)
        ttk.Checkbutton(bar, text=f'{app.current_year}年{app.current_month}月のみ',
                        variable=self.current, command=self.render).pack(side='right')
        footer = ttk.Frame(self, padding=12)
        footer.pack(side='bottom', fill='x')
        ttk.Button(footer, text='閉じる', command=self.destroy).pack(side='right')
        self.open_button = ttk.Button(footer, text='明細を開く', style='Primary.Form.TButton', command=self.edit)
        self.open_button.pack(side='right', padx=10)
        self.mark = ttk.Button(footer, command=self.toggle, style='Secondary.Form.TButton')
        self.mark.pack(side='left')
        self.tree = table(self, [('date', '日付', 95), ('category', '分類', 85), ('partner', '支払先', 132),
                                 ('amount', 'ポイント利用前', 110), ('memo', 'メモ', 140), ('reason', '確認内容', 325)])
        self.tree.bind('<<TreeviewSelect>>', self.buttons)
        self.tree.bind('<Double-1>', lambda e: self.edit() if self.tree.identify_row(e.y) else None)
        self.tree.bind('<Return>', self.edit)
        self.refresh()
        self.show_ready(self.tree)

    def buttons(self, event=None):
        state = 'normal' if self.tree.selection() else 'disabled'
        self.mark.configure(state=state, text='要確認に戻す' if self.done.get() else '確認済みにする')
        self.open_button.configure(state=state)

    def refresh(self):
        manager = self.app.data_manager
        self.candidates = []
        known = self.filter['values'][1:-1]
        for date, key, index, row, reasons in review_entries(manager):
            categories = {next((k for k in known if k in r), '入力エラー') for r in reasons}
            identity = review_id(key, index, row, reasons)
            values = date.isoformat(), manager.category_of_key(key), row[0], row[1], row[2], ' / '.join(reasons)
            self.candidates.append(((date.year, date.month), categories, (key, index, identity), values))
        self.render()

    def render(self):
        self.tree.delete(*self.tree.get_children())
        self.refs = {}
        period = (self.app.current_year, self.app.current_month) if self.current.get() else None
        reason = self.filter.get() if self.filter.current() else None
        reviewed = self.app.data_manager.reviewed_entries
        done = self.done.get()
        for month, categories, ref, values in self.candidates:
            if (period and month != period) or (reason and reason not in categories):
                continue
            if done != (ref[2] in reviewed):
                continue
            self.refs[self.tree.insert('', 'end', values=values)] = ref
        self._update_count()

    def _update_count(self):
        state = '確認済み' if self.done.get() else '要確認'
        self.title_label.configure(text=f'{state} {len(self.refs)}件　確認済みにしても金額や確定状態は変わりません。')
        self.buttons()

    def toggle(self):
        if not self.tree.selection():
            return
        iid = self.tree.selection()[0]
        identity = self.refs[iid][2]
        manager = self.app.data_manager
        previous = manager.reviewed_entries.copy()
        if self.done.get():
            manager.reviewed_entries.pop(identity, None)
        else:
            manager.reviewed_entries[identity] = True
        try:
            manager.save_settings()
        except OSError as error:
            manager.reviewed_entries = previous
            messagebox.showerror('確認状態の保存', str(error), parent=self)
            return
        pos = self.tree.index(iid)
        self.tree.delete(iid)
        del self.refs[iid]
        self._update_count()
        self._return_to(pos)

    def edit(self, event=None):
        if not self.tree.selection():
            return
        iid = self.tree.selection()[0]
        key, index, _ = self.refs[iid]
        pos = self.tree.index(iid)
        dialog = TransactionDialog(self, self.app, key, self.app.data_manager.category_of_key(key) or '不明',
                                   focus_index=index)
        self.wait_window(dialog)
        self.grab_set()
        if dialog.saved:
            self.refresh()
        self._return_to(pos)

    def _return_to(self, pos):
        items = self.tree.get_children()
        if items:
            target = items[min(pos, len(items) - 1)]
            self.tree.selection_set(target)
            self.tree.see(target)
        self.tree.focus_set()


class ClosingDialog(BaseDialog):
    def __init__(self, parent, app):
        self.period = app.current_year, app.current_month
        self.manager = app.data_manager
        self.app = app
        self.closed = self.manager.is_closed(*self.period)
        action = '締めを解除' if self.closed else 'この月を締める'
        super().__init__(parent, '月締め・解除', 815, 480)
        self.period_label = f'{app.current_year}年{app.current_month}月'
        self.summary = ttk.Label(self, font=('Yu Gothic UI', 12, 'bold'), wraplength=585)
        self.summary.pack(anchor='w', padx=16, pady=12)
        ttk.Label(self, text='締めると明細の変更と定期支払いの自動登録を停止します。'
                  '下表はこの月に引き落とされる請求です。', wraplength=530).pack(anchor='w', padx=16)
        footer = ttk.Frame(self, padding=12)
        footer.pack(side='bottom', fill='x')
        ttk.Button(footer, text='キャンセル', command=self.destroy).pack(side='right')
        ttk.Button(footer, text=action, style='Primary.Form.TButton', command=self.apply).pack(side='right', padx=8)
        bar = ttk.Frame(self, padding=(12, 8))
        bar.pack(fill='x')
        self.pending_link = ttk.Button(bar, command=self.open_pending, style='Secondary.Form.TButton')
        self.pending_link.pack(side='left')
        self.bill_link = ttk.Button(bar, text='選択した請求を開く', command=self.open_bill,
                                    style='Secondary.Form.TButton')
        self.bill_link.pack(side='left', padx=8)
        self.tree = table(self, [('date', '引落日', 110), ('method', '支払方法', 145), ('expected', '家計の合計', 110),
                                 ('actual', '請求額', 110), ('state', '照合結果', 185)])
        self.tree.bind('<Double-1>', lambda e: self.open_bill() if self.tree.identify_row(e.y) else None)
        self.tree.bind('<Return>', self.open_bill)
        self.bind('<Control-Return>', self.apply)
        self.refresh()
        self.show_ready()

    def refresh(self):
        self.pending, bills = closing_summary(self.manager, *self.period)
        self.unchecked = sum(actual != expected for expected, actual in bills.values())
        self.summary.configure(text=f'{self.period_label}　{"締め済み" if self.closed else "未締め"}'
                                    f'　｜　未確定 {self.pending}件　｜　請求未入力・差額あり {self.unchecked}件')
        self.pending_link.configure(text=f'未確定 {self.pending}件を開く', state='normal' if self.pending else 'disabled')
        self.bill_link.configure(state='normal' if bills else 'disabled')
        self.tree.delete(*self.tree.get_children())
        self.bills = {}
        focus = None
        for (method, due), (total, actual) in sorted(bills.items(), key=lambda p: p[0][1]):
            iid = self.tree.insert('', 'end', values=(
                due.isoformat(), method, f'{total:,}', '—' if actual is None else f'{actual:,}',
                billing_difference(total, actual)))
            self.bills[iid] = method, due
            if focus is None and total != actual:
                focus = iid
        if bills:
            focus = focus or next(iter(self.bills))
            self.tree.selection_set(focus)
            self.tree.focus(focus)
            self.tree.see(focus)
        else:
            self.tree.insert('', 'end', values=('', '対象の請求なし'))

    def _open(self, dialog):
        self.wait_window(dialog)
        self.grab_set()
        self.refresh()

    def open_pending(self):
        self._open(LedgerListDialog(self, self.app, pending=True, year=self.period[0], month=self.period[1]))

    def open_bill(self, event=None):
        if event and event.state & 0x4:
            return  # Ctrl+Enter は月締めの確認に使う
        if self.tree.selection() and self.tree.selection()[0] in self.bills:
            method, due = self.bills[self.tree.selection()[0]]
            self._open(BillingDialog(self, self.app, method=method, due=due))

    def apply(self, event=None):
        message = f'{self.period_label}の締めを解除しますか？' if self.closed else f'{self.period_label}を締めますか？'
        if not self.closed and (self.pending or self.unchecked):
            message = f'未確定 {self.pending}件、請求未入力・差額あり {self.unchecked}件が残っています。\n' + message
        if not messagebox.askyesno('月締め・解除', message, default='no', parent=self):
            return
        try:
            self.manager.set_month_closed(*self.period, not self.closed)
        except OSError as error:
            messagebox.showerror('月締め・解除', str(error), parent=self)
            return
        self.app._show_month(self.app.current_month)
        self.destroy()
