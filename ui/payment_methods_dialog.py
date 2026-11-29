"""支払方法の登録と、カードの締め日・引落日の設定画面。"""
import tkinter as tk
from tkinter import ttk, messagebox

from ui.base_dialog import BaseDialog

DAY_CHOICES = [str(day) for day in range(1, 31)] + ['末日']


def day_text(day):
    return '末日' if day == 31 else str(day)


def day_value(text):
    return 31 if text == '末日' else int(text)


class PaymentMethodsDialog(BaseDialog):
    """左で支払方法を登録・選択し、右で締め日・引落日（後払いの場合）を設定する。"""

    def __init__(self, parent, manager):
        from ui.form_widgets import setup_form_styles
        super().__init__(parent, '支払方法の管理', 680, 470)
        setup_form_styles(self)
        self.manager = manager
        self.configure(bg='#f5f7fb')
        self.columnconfigure(0, weight=1)
        self.columnconfigure(1, weight=1)
        self.rowconfigure(2, weight=1)

        ttk.Label(self, text='支払方法を登録', style='Form.TLabel').grid(
            row=0, column=0, sticky='w', padx=18, pady=(18, 6))
        entry_row = ttk.Frame(self, style='Form.TFrame')
        entry_row.grid(row=1, column=0, sticky='ew', padx=18)
        entry_row.columnconfigure(0, weight=1)
        self.name = ttk.Entry(entry_row)
        self.name.grid(row=0, column=0, sticky='ew')
        self.name.bind('<Return>', lambda e: self.add())
        ttk.Button(entry_row, text='追加', style='Primary.Form.TButton',
                   command=self.add).grid(row=0, column=1, padx=(6, 0))
        self.listbox = tk.Listbox(self, bd=0, highlightthickness=1, highlightbackground='#cbd5e1',
                                  exportselection=False, font=('Yu Gothic UI', 11),
                                  selectbackground='#dbeafe', selectforeground='#1e3a8a')
        self.listbox.grid(row=2, column=0, sticky='nsew', padx=18, pady=12)
        self.listbox.bind('<<ListboxSelect>>', lambda e: self.show_rule())

        rule = ttk.Frame(self, style='Form.TFrame')
        rule.grid(row=0, column=1, rowspan=3, sticky='nsew', padx=(0, 18), pady=(18, 12))
        self.rule_title = ttk.Label(rule, text='', style='Form.TLabel', font=('Yu Gothic UI', 11, 'bold'))
        self.rule_title.grid(row=0, column=0, columnspan=2, sticky='w')
        ttk.Label(rule, text='カードなど後払いの支払方法に設定すると、「カード請求の確認」で\n'
                             '引落日ごとの合計をカード会社の請求額と比べられます。\n'
                             '明細は購入日のまま入力してください。',
                  style='Form.TLabel', foreground='#64748b').grid(row=1, column=0, columnspan=2, sticky='w', pady=(2, 10))
        self.has_rule = tk.BooleanVar(value=False)
        ttk.Checkbutton(rule, text='後払い（締め日・引落日あり）', variable=self.has_rule,
                        style='Form.TCheckbutton', command=self._toggle_rule).grid(row=2, column=0, columnspan=2, sticky='w')
        self.closing = self._day_field(rule, 3, '締め日')
        ttk.Label(rule, text='引落月', style='Form.TLabel').grid(row=4, column=0, sticky='w', pady=(6, 0))
        self.offset = ttk.Combobox(rule, state='readonly', values=['翌月', '翌々月'], width=8)
        self.offset.grid(row=4, column=1, sticky='w', pady=(6, 0))
        self.offset.bind('<<ComboboxSelected>>', lambda e: self._update_example())
        self.payment = self._day_field(rule, 5, '引落日')
        self.example = ttk.Label(rule, text='', style='Form.TLabel', foreground='#1d4ed8')
        self.example.grid(row=6, column=0, columnspan=2, sticky='w', pady=(10, 0))
        ttk.Button(rule, text='締め日・引落日を保存', style='Primary.Form.TButton',
                   command=self.save_rule).grid(row=7, column=0, columnspan=2, sticky='w', pady=(12, 0))

        buttons = ttk.Frame(self, style='Form.TFrame')
        buttons.grid(row=3, column=0, columnspan=2, sticky='ew', padx=18, pady=(0, 14))
        ttk.Button(buttons, text='選択を削除', style='Danger.Form.TButton', command=self.remove).pack(side='left')
        ttk.Button(buttons, text='閉じる', style='Secondary.Form.TButton', command=self.destroy).pack(side='right')
        self.bind('<Escape>', lambda e: self.destroy())
        self.refresh()
        self.show_ready(self.name)

    def _day_field(self, parent, row, label):
        ttk.Label(parent, text=label, style='Form.TLabel').grid(row=row, column=0, sticky='w', pady=(6, 0))
        field = ttk.Combobox(parent, state='readonly', values=DAY_CHOICES, width=8)
        field.grid(row=row, column=1, sticky='w', pady=(6, 0))
        field.bind('<<ComboboxSelected>>', lambda e: self._update_example())
        return field

    @property
    def selected_method(self):
        selected = self.listbox.curselection()
        return self.listbox.get(selected[0]) if selected else None

    def refresh(self, select=None):
        self.listbox.delete(0, 'end')
        for name in self.manager.payment_methods:
            self.listbox.insert('end', name)
            if name in self.manager.payment_method_rules:
                self.listbox.itemconfigure('end', foreground='#1d4ed8')  # 後払い
            if name == select:
                self.listbox.selection_set('end')
        self.show_rule()

    def show_rule(self):
        method = self.selected_method
        rule = self.manager.payment_method_rules.get(method) if method else None
        self.rule_title.configure(text=f'「{method}」の締め日・引落日' if method
                                  else '締め日・引落日（左で支払方法を選択）')
        self.has_rule.set(bool(rule))
        for field, value in ((self.closing, day_text(rule['closing_day']) if rule else '末日'),
                             (self.offset, '翌々月' if rule and rule['month_offset'] == 2 else '翌月'),
                             (self.payment, day_text(rule['payment_day']) if rule else '27')):
            field.configure(state='readonly')
            field.set(value)
        self._toggle_rule()

    def _toggle_rule(self):
        state = 'readonly' if self.has_rule.get() and self.selected_method else 'disabled'
        for field in (self.closing, self.offset, self.payment):
            field.configure(state=state)
        self._update_example()

    def _update_example(self):
        if not (self.has_rule.get() and self.selected_method):
            self.example.configure(text='即時払い（現金・電子マネーなど）は設定不要です。')
            return
        unit = lambda text: text if text == '末日' else f'{text}日'
        self.example.configure(text=f'{unit(self.closing.get())}締め → '
                                    f'{self.offset.get()}{unit(self.payment.get())}引落')

    def save_rule(self):
        method = self.selected_method
        if not method:
            messagebox.showinfo('支払方法の管理', '左で支払方法を選んでください。', parent=self)
            return
        try:
            if self.has_rule.get():
                self.manager.set_payment_rule(method, day_value(self.closing.get()), day_value(self.payment.get()),
                                              2 if self.offset.get() == '翌々月' else 1)
            else:
                self.manager.set_payment_rule(method, None, None, None)
        except (ValueError, OSError) as error:
            messagebox.showerror('保存エラー', str(error), parent=self)
            return
        self.refresh(select=method)

    def add(self):
        name = self.name.get().strip()
        try:
            self.manager.add_payment_method(name)
        except (ValueError, OSError) as error:
            messagebox.showerror('登録エラー', str(error), parent=self)
            return
        self.name.delete(0, 'end')
        self.refresh(select=name)

    def remove(self):
        method = self.selected_method
        if method and messagebox.askyesno(
                '削除', f'「{method}」を削除しますか？\n登録済みの明細の支払方法はそのまま残ります。', parent=self):
            try:
                self.manager.remove_payment_method(method)
            except OSError as error:
                messagebox.showerror('保存エラー', str(error), parent=self)
                return
            self.refresh()
