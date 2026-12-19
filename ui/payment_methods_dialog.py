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

    def __init__(self, parent, manager, method=None):
        super().__init__(parent, '支払方法・締め日の管理', 760, 500)
        self.minsize(660, 450)
        self.manager = manager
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
        self.listbox.grid(row=2, column=0, sticky='nsew', padx=(18, 36), pady=12)
        scroll = ttk.Scrollbar(self, command=self.listbox.yview)
        scroll.grid(row=2, column=0, sticky='nse', padx=(0, 18), pady=12)
        self.listbox.configure(yscrollcommand=scroll.set)
        self.listbox.bind('<<ListboxSelect>>', self._select)

        rule = ttk.Frame(self, style='Form.TFrame')
        rule.grid(row=0, column=1, rowspan=3, sticky='nsew', padx=(0, 18), pady=(18, 12))
        self.rule_title = ttk.Label(rule, text='', style='Form.TLabel', font=('Yu Gothic UI', 11, 'bold'))
        self.rule_title.grid(row=0, column=0, columnspan=2, sticky='w')
        ttk.Label(rule, text='締め日を設定すると「カード請求の確認」で\n'
                             '購入日の明細を引落日ごとに集計できます。',
                  style='Form.TLabel', foreground='#64748b').grid(row=1, column=0, columnspan=2, sticky='w', pady=(2, 10))
        self.has_rule = tk.BooleanVar(value=False)
        self.toggle = ttk.Checkbutton(rule, text='後払い（締め日・引落日あり）', variable=self.has_rule,
                                     style='Form.TCheckbutton', command=self._toggle_rule)
        self.toggle.grid(row=2, column=0, columnspan=2, sticky='w')
        self.closing = self._day_field(rule, 3, '締め日')
        ttk.Label(rule, text='引落月', style='Form.TLabel').grid(row=4, column=0, sticky='w', pady=(6, 0))
        self.offset = ttk.Combobox(rule, state='readonly', values=['翌月', '翌々月'], width=8)
        self.offset.grid(row=4, column=1, sticky='w', pady=(6, 0))
        self.offset.bind('<<ComboboxSelected>>', lambda e: self._update_example())
        self.payment = self._day_field(rule, 5, '引落日')
        self.example = ttk.Label(rule, text='', style='Form.TLabel', foreground='#1d4ed8')
        self.example.grid(row=6, column=0, columnspan=2, sticky='w', pady=(10, 0))
        self.save = ttk.Button(rule, text='締め日・引落日を保存', style='Primary.Form.TButton', command=self.save_rule)
        self.save.grid(row=7, column=0, columnspan=2, sticky='w', pady=(12, 0))

        buttons = ttk.Frame(self, style='Form.TFrame')
        buttons.grid(row=3, column=0, columnspan=2, sticky='ew', padx=18, pady=(0, 14))
        self.archive = ttk.Button(buttons, style='Secondary.Form.TButton', command=self.change_status)
        self.archive.pack(side='left', padx=(0, 6))
        self.delete = ttk.Button(buttons, text='削除', style='Danger.Form.TButton', command=self.remove)
        self.delete.pack(side='left')
        ttk.Label(buttons, text='利用停止なら過去の明細・請求を残せます。', style='Form.TLabel',
                  foreground='#64748b').pack(side='left', padx=6)
        ttk.Button(buttons, text='閉じる', style='Secondary.Form.TButton', command=self.close).pack(side='right')
        self.protocol('WM_DELETE_WINDOW', self.close)
        self.bind('<Escape>', lambda e: self.close() or 'break')
        self.bind('<Control-Return>', lambda e: self.save_rule())
        self.name.bind('<Control-Return>', lambda e: self.add() or 'break')
        self.refresh(method)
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
        return self.methods[selected[0]] if selected else None

    def _values(self):
        if not self.has_rule.get():
            return None
        return self.closing.get(), self.offset.get(), self.payment.get()

    def _discard(self, closing=False):
        if self.initial == self._values() and (not closing or not self.name.get().strip()):
            return True
        return messagebox.askyesno('支払方法の管理', '未保存の入力を破棄しますか？', parent=self, default='no')

    def close(self):
        if self._discard(closing=True):
            self.destroy()

    def _select(self, _):
        if self.selected_method == self.current:
            return
        if self._discard():
            self.show_rule()
        else:
            self.listbox.selection_clear(0, 'end')
            if self.current:
                index = self.methods.index(self.current)
                self.listbox.selection_set(index)
                self.listbox.activate(index)
                self.listbox.see(index)

    def refresh(self, select=None):
        self.listbox.delete(0, 'end')
        self.methods = [*self.manager.payment_methods, *self.manager.archived_payment_methods]
        if select not in self.methods and self.methods:
            select = self.methods[0]
        for name in self.methods:
            stopped = name in self.manager.archived_payment_methods
            self.listbox.insert('end', f'停止中｜{name}' if stopped else name)
            if stopped:
                self.listbox.itemconfigure('end', foreground='#64748b')
            elif name in self.manager.payment_method_rules:
                self.listbox.itemconfigure('end', foreground='#1d4ed8')  # 後払い
            if name == select:
                self.listbox.selection_set('end')
                self.listbox.activate('end')
                self.listbox.see('end')
        self.show_rule()

    def show_rule(self):
        method = self.current = self.selected_method
        stopped = method in self.manager.archived_payment_methods
        self.archive.configure(text='利用再開' if stopped else '利用停止…', state='normal' if method else 'disabled')
        for button in self.toggle, self.save, self.delete:
            button.configure(state='normal' if method and not stopped else 'disabled')
        rule = self.manager.payment_method_rules.get(method) if method else None
        self.rule_title.configure(wraplength=335, text=f'「{method}」の締め日・引落日' if method
                                  else '締め日・引落日（左で支払方法を選択）')
        self.has_rule.set(bool(rule))
        for field, value in ((self.closing, day_text(rule['closing_day']) if rule else '末日'),
                             (self.offset, '翌々月' if rule and rule['month_offset'] == 2 else '翌月'),
                             (self.payment, day_text(rule['payment_day']) if rule else '27')):
            field.configure(state='readonly')
            field.set(value)
        self._toggle_rule()
        self.initial = self._values()

    def _toggle_rule(self):
        state = 'readonly' if self.has_rule.get() and self.selected_method in self.manager.payment_methods else 'disabled'
        for field in (self.closing, self.offset, self.payment):
            field.configure(state=state)
        self._update_example()

    def _update_example(self):
        if not (self.has_rule.get() and self.selected_method):
            self.example.configure(text='現金などの即時払いは設定不要です。')
            return
        unit = lambda text: text if text == '末日' else f'{text}日'
        self.example.configure(text=f'{unit(self.closing.get())}締め → '
                                    f'{self.offset.get()}{unit(self.payment.get())}引落')

    def save_rule(self):
        method = self.selected_method
        if method not in self.manager.payment_methods:
            return
        if (self.initial is not None and self.initial != self._values() and
                not messagebox.askyesno('締め日・引落日を変更', '過去の明細の集計にも反映されます。\n'
                                       '保存済みの請求額は元の引落日に残ります。変更しますか？', parent=self)):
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
        if not self._discard():
            return
        try:
            self.manager.add_payment_method(name)
        except (ValueError, OSError) as error:
            messagebox.showerror('登録エラー', str(error), parent=self)
            return
        self.name.delete(0, 'end')
        self.refresh(select=name)

    def change_status(self):
        method = self.selected_method
        if not method or not self._discard():
            return
        if method in self.manager.archived_payment_methods:
            try:
                self.manager.reactivate_payment_method(method)
            except (ValueError, OSError) as error:
                messagebox.showerror('利用再開', str(error), parent=self)
                return
        else:
            dialog = ArchiveMethodDialog(self, self.manager, method)
            self.wait_window(dialog)
            if not self.winfo_exists():
                return
            self.grab_set()
            if method in self.manager.payment_methods:
                return
        self.refresh(select=method)

    def remove(self):
        method = self.selected_method
        if method not in self.manager.payment_methods:
            return
        if (self.manager.payment_method_links(method) or
                any(key.rpartition('|')[0] == method for key in self.manager.billing_actuals) or
                any(len(row) > 4 and row[4] == method for rows in self.manager.data.values() for row in rows)):
            messagebox.showinfo('支払方法の管理', '明細や設定で使用中のため削除できません。\n'
                                '「利用停止」で新規入力の候補から外せます。', parent=self)
            return
        if not self._discard() or not messagebox.askyesno(
                '削除', f'「{method}」と締め日の設定を削除しますか？', parent=self, default='no'):
            return
        try:
            self.manager.remove_payment_method(method)
        except (ValueError, OSError) as error:
            messagebox.showerror('保存エラー', str(error), parent=self)
            return
        self.refresh()


class ArchiveMethodDialog(BaseDialog):
    def __init__(self, parent, manager, method):
        super().__init__(parent, '支払方法の利用停止', 480, 290)
        self.minsize(435, 260)
        self.method, self.manager = method, manager
        frame = ttk.Frame(self, style='Form.TFrame', padding=16)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, text=f'「{method}」を新規入力の候補から外します。\n'
                              '過去の明細・締め日・請求額は変わりません。',
                  style='Form.TLabel', wraplength=400).pack(anchor='w')
        links = manager.payment_method_links(method)
        self.replacement = ttk.Combobox(frame, state='readonly')
        if links:
            counts = '、'.join(f'{kind} {count}件' for kind, count in links.items())
            ttk.Label(frame, text=f'変更先：{counts}', style='Form.TLabel',
                      wraplength=400).pack(anchor='w', pady=(10, 5))
            choices = [name for name in manager.payment_methods if name != method]
            self.replacement['values'] = [''] + choices
            self.replacement.pack(fill='x')
            hint = ('定期支払いの変更先が必要です。' if '定期支払い' in links else
                    '空欄にすると既定の支払方法を解除します。')
            if not choices and '定期支払い' in links:
                hint = '先に別の支払方法を登録してください。'
            ttk.Label(frame, text=hint, style='Form.TLabel', foreground='#64748b').pack(anchor='w')
        buttons = ttk.Frame(frame, style='Form.TFrame')
        buttons.pack(side='bottom', fill='x')
        ttk.Button(buttons, text='利用停止', style='Primary.Form.TButton', command=self.save).pack(side='right')
        ttk.Button(buttons, text='キャンセル', style='Secondary.Form.TButton', command=self.destroy).pack(side='right', padx=6)
        self.show_ready()

    def save(self):
        try:
            self.manager.archive_payment_method(self.method, self.replacement.get())
        except (ValueError, OSError) as error:
            messagebox.showerror('利用停止', str(error), parent=self)
            return
        self.destroy()
