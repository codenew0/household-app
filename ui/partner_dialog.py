"""分類ごとの支払先リストと、支払先ごとの既定の支払方法を管理する画面。"""
from tkinter import ttk, messagebox

from models.master_data import clean_name
from ui.base_dialog import BaseDialog


class PartnerListDialog(BaseDialog):
    """左で分類を選び、右でその分類の支払先（プルダウンに出る候補）を編集する。"""

    def __init__(self, parent, app, category=None):
        super().__init__(parent, '支払先の管理', 1000, 600)
        self.minsize(900, 450)
        self.current_category = None
        self.current_selection = ()
        self.saved = ('', '')
        self.app = app
        self.manager = app.data_manager
        self.usage = self.manager.partner_usage()
        self.columnconfigure(1, weight=1)
        self.rowconfigure(1, weight=1)

        ttk.Label(self, text='分類ごとに、明細入力のプルダウンに出す支払先を登録します。'
                             '支払方法を設定すると、その支払先を選んだ時に自動で入ります。',
                  style='Form.TLabel').grid(row=0, column=0, columnspan=3, sticky='w', padx=14, pady=(12, 6))

        # 分類
        self.categories = ttk.Treeview(self, columns=('name', 'count'), show='headings',
                                       selectmode='browse', height=18)
        self.categories.heading('name', text='分類')
        self.categories.heading('count', text='登録数')
        self.categories.column('name', width=130)
        self.categories.column('count', width=60, anchor='center')
        self.categories.grid(row=1, column=0, sticky='ns', padx=(14, 24), pady=6)
        scroll = ttk.Scrollbar(self, command=self.categories.yview)
        scroll.grid(row=1, column=0, sticky='nse', padx=(0, 6), pady=6)
        self.categories.configure(yscrollcommand=scroll.set)
        self.categories.bind('<<TreeviewSelect>>', lambda e: self._show_category())

        # 登録済みの支払先
        right = ttk.Frame(self, style='Form.TFrame')
        right.grid(row=1, column=1, sticky='nsew', pady=6)
        right.rowconfigure(1, weight=1)
        right.columnconfigure(0, weight=1)
        self.title_label = ttk.Label(right, text='', style='Form.TLabel', font=('Yu Gothic UI', 11, 'bold'))
        self.title_label.grid(row=0, column=0, sticky='w')
        self.partners = ttk.Treeview(right, columns=('name', 'method'), show='headings', selectmode='extended')
        self.partners.heading('name', text='支払先（プルダウンの表示順）')
        self.partners.heading('method', text='既定の支払方法')
        self.partners.column('name', width=240)
        self.partners.column('method', width=140, anchor='center')
        self.partners.grid(row=1, column=0, sticky='nsew')
        scroll = ttk.Scrollbar(right, command=self.partners.yview)
        scroll.grid(row=1, column=1, sticky='ns')
        self.partners.configure(yscrollcommand=scroll.set)
        self.partners.bind('<<TreeviewSelect>>', lambda e: self._load_selected())
        self.partners.bind('<Delete>', lambda e: self._remove())

        form = ttk.Frame(right, style='Form.TFrame')
        form.grid(row=2, column=0, sticky='ew', pady=(8, 0))
        ttk.Label(form, text='支払先', style='Form.TLabel').grid(row=0, column=0, sticky='w')
        ttk.Label(form, text='既定の支払方法', style='Form.TLabel').grid(row=0, column=1, sticky='w', padx=(8, 0))
        form.columnconfigure(0, weight=1)
        self.name = ttk.Entry(form, width=20)
        self.name.grid(row=1, column=0, sticky='ew')
        self.method = ttk.Combobox(form, state='readonly', width=16)
        self.method.grid(row=1, column=1, sticky='w', padx=(8, 0))
        self.name.bind('<Return>', lambda e: self._submit() or 'break')
        buttons = ttk.Frame(form, style='Form.TFrame')
        buttons.grid(row=2, column=0, columnspan=2, sticky='w', pady=(8, 0))
        self.submit = ttk.Button(buttons, command=self._submit, style='Primary.Form.TButton')
        self.submit.pack(side='left', padx=(0, 6))
        ttk.Button(buttons, text='新規', command=self._new, style='Secondary.Form.TButton').pack(side='left', padx=(0, 6))
        self.remove = ttk.Button(buttons, text='削除', command=self._remove, style='Danger.Form.TButton')
        self.remove.pack(side='left', padx=(0, 6))
        for text, step in (('▲ 上へ', -1), ('▼ 下へ', 1)):
            ttk.Button(buttons, text=text, width=5, command=lambda step=step: self._move(step),
                       style='Small.Form.TButton').pack(side='left', padx=(0, 4))

        # 履歴からの追加候補
        history = ttk.Frame(self, style='Form.TFrame')
        history.grid(row=1, column=2, sticky='ns', padx=(6, 14), pady=6)
        history.rowconfigure(1, weight=1)
        ttk.Label(history, text='この分類で使った支払先（未登録）', style='Form.TLabel').grid(row=0, column=0, sticky='w')
        self.history = ttk.Treeview(history, columns=('name', 'count'), show='headings', selectmode='extended')
        self.history.heading('name', text='支払先')
        self.history.heading('count', text='回数')
        self.history.column('name', width=170)
        self.history.column('count', width=50, anchor='center')
        self.history.grid(row=1, column=0, sticky='ns')
        scroll = ttk.Scrollbar(history, command=self.history.yview)
        scroll.grid(row=1, column=1, sticky='ns')
        self.history.configure(yscrollcommand=scroll.set)
        self.history.bind('<Double-1>', lambda e: self._add_from_history() if self.history.identify_row(e.y) else None)
        ttk.Button(history, text='← 選択を追加', style='Secondary.Form.TButton',
                   command=self._add_from_history).grid(row=2, column=0, sticky='ew', pady=(8, 0))

        ttk.Button(self, text='閉じる', style='Secondary.Form.TButton',
                   command=self._close).grid(row=2, column=2, sticky='e', padx=14, pady=(4, 12))
        self.protocol('WM_DELETE_WINDOW', self._close)
        self.bind('<Escape>', lambda e: self._close() or 'break')
        self.bind('<Control-Return>', lambda e: self._submit() or 'break')

        self._refresh_categories()
        names = self.manager.category_names()
        initial = category if category in names else names[1] if len(names) > 1 else names[0]
        self.categories.selection_set(initial)
        self.categories.see(initial)
        self._show_category()
        self.show_ready(self.name)

    # ---------- 表示 ----------
    def _refresh_categories(self):
        selected = self.categories.selection()
        self.categories.delete(*self.categories.get_children())
        for name in self.manager.category_names():
            count = len(self.manager.partner_choices(name))
            self.categories.insert('', 'end', iid=name, values=(name, count or ''))
        if selected and self.categories.exists(selected[0]):
            self.categories.selection_set(selected[0])

    @property
    def category(self):
        selected = self.categories.selection()
        return selected[0] if selected else None

    def _discard(self):
        if (self.name.get(), self.method.get()) == self.saved:
            return True
        return messagebox.askyesno('支払先の管理', '未保存の入力を破棄しますか？', parent=self, default='no')

    def _close(self):
        if self._discard():
            self.destroy()

    def _show_category(self, reload=False):
        category = self.category
        if not reload and self.current_category == category:
            return
        if not category or (not reload and not self._discard()):
            self.categories.selection_set(self.current_category)
            self.categories.focus(self.current_category)
            return
        self.current_category = category
        self.title_label.configure(text=f'「{category}」の支払先')
        self.partners.delete(*self.partners.get_children())
        for index, entry in enumerate(self.manager.partner_entries(category)):
            self.partners.insert('', 'end', iid=str(index), values=(entry['name'], entry.get('method', '')))
        self.history.delete(*self.history.get_children())
        for name, count in self.manager.partner_history(category, self.usage)[:200]:
            self.history.insert('', 'end', values=(name, count))
        self.method['values'] = [''] + self.manager.payment_methods
        self._load_selected(reset=True)

    def _load_selected(self, reset=False):
        selected = self.partners.selection()
        if not reset and selected == self.current_selection:
            return
        if not reset and not self._discard():
            self.partners.selection_set(self.current_selection)
            if self.current_selection:
                self.partners.focus(self.current_selection[0])
            return
        self.current_selection = selected
        multiple = len(selected) > 1
        self.submit.configure(text='更新' if len(selected) == 1 else '登録',
                              state='disabled' if multiple else 'normal')
        self.remove.configure(state='normal' if selected else 'disabled')
        self.saved = self.partners.item(selected[0], 'values') if len(selected) == 1 else ('', '')
        self.name.configure(state='normal')
        self.name.delete(0, 'end')
        self.name.insert(0, self.saved[0])
        self.method.set(self.saved[1])
        self.name.configure(state='disabled' if multiple else 'normal')
        self.method.configure(state='disabled' if multiple else 'readonly')

    def _entries(self):
        return self.manager.partner_entries(self.category)

    def _save(self, entries, select=None):
        try:
            self.manager.set_partner_entries(self.category, entries)
        except (ValueError, OSError) as error:
            messagebox.showerror('支払先の管理', str(error), parent=self)
            return False
        self.categories.set(self.category, 'count', len(entries) or '')
        self._show_category(reload=True)
        if select is not None:
            names = self.manager.partner_choices(self.category)
            for index, name in enumerate(names):
                if name in select:
                    self.partners.selection_add(str(index))
                    self.partners.see(str(index))
            self._load_selected(reset=True)
        return True

    # ---------- 編集 ----------
    def _new(self):
        if self._discard():
            self.partners.selection_set(())
            self._load_selected(reset=True)
            self.name.focus_set()

    def _submit(self):
        selected = self.partners.selection()
        if len(selected) > 1:
            return
        name = clean_name(self.name.get())
        entries = self._entries()
        entry = {'name': name, 'method': self.method.get()}
        if selected:
            entries[int(selected[0])] = entry
            self._save(entries, select={name})
        else:
            entries.append(entry)
            if self._save(entries):
                self.name.focus_set()

    def _remove(self):
        selected = set(self.partners.selection())
        if not selected or not self._discard():
            return
        if not messagebox.askyesno('支払先を削除', f'「{self.category}」から選択した{len(selected)}件を削除しますか？\n'
                                   '登録済みの明細は変わりません。', parent=self, default='no'):
            return
        entries = [entry for iid, entry in zip(self.partners.get_children(), self._entries()) if iid not in selected]
        self._save(entries)

    def _move(self, step):
        selected = self.partners.selection()
        if len(selected) != 1:
            return
        entries = self._entries()
        index = int(selected[0])
        target = index + step
        if not 0 <= target < len(entries) or not self._discard():
            return
        entries[index], entries[target] = entries[target], entries[index]
        self._save(entries, select={entries[target]['name']})

    def _add_from_history(self):
        names = [self.history.item(iid, 'values')[0] for iid in self.history.selection()]
        if not names or not self._discard():
            return
        entries = self._entries()
        for name in names:
            # 過去によく使った支払方法を既定にする
            counts = self.usage[self.category][name]
            method = max((m for m in counts if m), key=counts.get, default='')
            entries.append({'name': name, 'method': method})
        self._save(entries, select=set(names))
