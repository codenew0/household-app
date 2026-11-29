"""分類ごとの支払先リストと、支払先ごとの既定の支払方法を管理する画面。"""
from tkinter import ttk, messagebox

from ui.base_dialog import BaseDialog
from ui.form_widgets import setup_form_styles


class PartnerListDialog(BaseDialog):
    """左で分類を選び、右でその分類の支払先（プルダウンに出る候補）を編集する。"""

    def __init__(self, parent, app, category=None):
        super().__init__(parent, '支払先の管理', 960, 600)
        self.app = app
        self.manager = app.data_manager
        setup_form_styles(self)
        self.configure(bg='#f5f7fb')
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
        self.categories.grid(row=1, column=0, sticky='ns', padx=(14, 6), pady=6)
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
        self.partners.bind('<<TreeviewSelect>>', lambda e: self._load_selected())
        self.partners.bind('<Delete>', lambda e: self._remove())

        form = ttk.Frame(right, style='Form.TFrame')
        form.grid(row=2, column=0, sticky='ew', pady=(8, 0))
        ttk.Label(form, text='支払先', style='Form.TLabel').grid(row=0, column=0, sticky='w')
        ttk.Label(form, text='既定の支払方法', style='Form.TLabel').grid(row=0, column=1, sticky='w', padx=(8, 0))
        self.name = ttk.Entry(form, width=28)
        self.name.grid(row=1, column=0, sticky='ew')
        self.method = ttk.Combobox(form, state='readonly', width=16)
        self.method.grid(row=1, column=1, sticky='w', padx=(8, 0))
        self.name.bind('<Return>', lambda e: self._add())
        buttons = ttk.Frame(form, style='Form.TFrame')
        buttons.grid(row=2, column=0, columnspan=2, sticky='w', pady=(8, 0))
        for text, command, style in (('追加', self._add, 'Primary'),
                                     ('選択行を更新', self._update_selected, 'Secondary'),
                                     ('削除', self._remove, 'Danger')):
            ttk.Button(buttons, text=text, command=command,
                       style=f'{style}.Form.TButton').pack(side='left', padx=(0, 6))
        for text, step in (('▲ 上へ', -1), ('▼ 下へ', 1)):
            ttk.Button(buttons, text=text, command=lambda step=step: self._move(step),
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
        self.history.bind('<Double-1>', lambda e: self._add_from_history())
        ttk.Button(history, text='← 選択を追加', style='Secondary.Form.TButton',
                   command=self._add_from_history).grid(row=2, column=0, sticky='ew', pady=(8, 0))

        ttk.Button(self, text='閉じる', style='Secondary.Form.TButton',
                   command=self.destroy).grid(row=2, column=2, sticky='e', padx=14, pady=(4, 12))
        self.bind('<Escape>', lambda e: self.destroy())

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

    def _show_category(self):
        category = self.category
        if not category:
            return
        self.title_label.configure(text=f'「{category}」の支払先')
        self.partners.delete(*self.partners.get_children())
        for index, entry in enumerate(self.manager.partner_entries(category)):
            self.partners.insert('', 'end', iid=str(index), values=(entry['name'], entry.get('method', '')))
        self.history.delete(*self.history.get_children())
        for name, count in self.manager.partner_history(category)[:200]:
            self.history.insert('', 'end', values=(name, count))
        self.method['values'] = [''] + self.manager.payment_methods
        self.name.delete(0, 'end')
        self.method.set('')

    def _load_selected(self):
        selected = self.partners.selection()
        if len(selected) == 1:
            name, method = self.partners.item(selected[0], 'values')
            self.name.delete(0, 'end')
            self.name.insert(0, name)
            self.method.set(method)

    def _entries(self):
        return [{'name': name, 'method': method}
                for name, method in (self.partners.item(iid, 'values') for iid in self.partners.get_children())]

    def _save(self, entries, select=None):
        try:
            self.manager.set_partner_entries(self.category, entries)
        except (ValueError, OSError) as error:
            messagebox.showerror('支払先の管理', str(error), parent=self)
            return False
        self._show_category()
        self._refresh_categories()
        if select is not None:
            names = [entry['name'] for entry in self.manager.partner_entries(self.category)]
            for index, name in enumerate(names):
                if name in select:
                    self.partners.selection_add(str(index))
                    self.partners.see(str(index))
        return True

    # ---------- 編集 ----------
    def _add(self):
        """入力した支払先を追加する（同じ名前があれば支払方法だけ更新）。"""
        name = self.name.get().strip()
        if not name:
            return
        entries = self._entries()
        existing = next((entry for entry in entries if entry['name'] == name), None)
        if existing:
            existing['method'] = self.method.get()
        else:
            entries.append({'name': name, 'method': self.method.get()})
        if self._save(entries, select={name}):
            self.name.delete(0, 'end')
            self.name.focus_set()

    def _update_selected(self):
        """選択中の1行の名前・支払方法を、入力欄の内容に変える。"""
        selected = self.partners.selection()
        name = self.name.get().strip()
        if len(selected) != 1 or not name:
            messagebox.showinfo('支払先の管理', '変更する支払先を1つ選んでください。', parent=self)
            return
        entries = self._entries()
        entries[int(selected[0])] = {'name': name, 'method': self.method.get()}
        self._save(entries, select={name})

    def _remove(self):
        selected = set(self.partners.selection())
        if not selected:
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
        if not 0 <= target < len(entries):
            return
        entries[index], entries[target] = entries[target], entries[index]
        self._save(entries, select={entries[target]['name']})

    def _add_from_history(self):
        names = [self.history.item(iid, 'values')[0] for iid in self.history.selection()]
        if not names:
            return
        entries = self._entries()
        for name in names:
            # 過去によく使った支払方法を既定にする
            method = self._most_used_method(name)
            entries.append({'name': name, 'method': method})
        self._save(entries, select=set(names))

    def _most_used_method(self, partner):
        counts = {}
        for key, rows in self.manager.data.items():
            if self.manager.category_of_key(key) != self.category:
                continue
            for row in rows:
                if row[0] == partner and len(row) > 4 and row[4] in self.manager.payment_methods:
                    counts[row[4]] = counts.get(row[4], 0) + 1
        return max(counts, key=counts.get) if counts else ''
