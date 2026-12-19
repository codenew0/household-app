"""明細一覧・全期間検索・未確定の確認に共通の一覧画面。"""
import calendar
import datetime
import tkinter as tk
from collections import Counter
from tkinter import messagebox, ttk

from config import parse_amount, parse_integer
from models.ledger import LedgerFilter, ledger_totals, totals_text
from models.master_data import INCOME_CATEGORY, add_months
from models.transactions import PENDING, is_pending
from ui.base_dialog import BaseDialog
from ui.month_picker import MonthPicker


COLUMNS = {
    'date': ('日付', 110), 'category': ('分類', 110), 'partner': ('支払先', 150),
    'amount': ('金額（ポイント前）', 135), 'points': ('ポイント', 82), 'cash': ('実支払額', 100),
    'method': ('支払方法', 110), 'memo': ('メモ', 148), 'status': ('状態', 110),
}
ALL = 'すべて'
EXPENSES = '支出のみ'
UNSET = '（未設定）'
UNCHANGED = '（変更しない）'
ALL_PERIODS = '全期間'
CUSTOM = '期間指定'


def sort_value(column, value):
    return parse_amount(value) if column in ('amount', 'points', 'cash') else value.casefold()


def update_headings(tree, titles, column, descending):
    arrow = ' ▼' if descending else ' ▲'
    for name, title in titles.items():
        tree.heading(name, text=title + arrow if name == column else title)


def set_month(field, year, month):
    field.configure(state='normal')
    field.delete(0, 'end')
    field.insert(0, f'{year:04d}-{month:02d}')
    field.configure(state='readonly')


class LedgerListDialog(BaseDialog):
    def __init__(self, parent, app, pending=False, *, category=None, all_periods=False,
                 expenses_only=False, confirmed_only=False, method=None, year=None, month=None):
        super().__init__(parent, '明細一覧・検索', 1120, 680)
        self.app = app
        self.manager = app.data_manager
        self.references = {}
        self.amounts = {}
        self.result_total = None
        self.locked = set()
        self._refresh_job = None
        self.initial_period = year or app.current_year, month or app.current_month
        self.initial_all = all_periods or (pending and year is None)
        if isinstance(category, int):
            category = app.get_all_columns()[category]
        self.sort_column, self.sort_reverse = 'date', False
        sort = self.view_state.get('sort')
        if (isinstance(sort, list) and len(sort) == 2 and isinstance(sort[0], str)
                and sort[0] in COLUMNS and type(sort[1]) is bool):
            self.sort_column, self.sort_reverse = sort

        self.configure(padx=12, pady=12)
        self.minsize(840, 460)
        self._create_filters(*self.initial_period,
                             category or (EXPENSES if expenses_only else ALL), method,
                             PENDING if pending else '確定' if confirmed_only else ALL)
        footer = ttk.Frame(self)
        footer.pack(side='bottom', fill='x')
        self.actions = {}
        for title, command in (('選択を確定', self.confirm), ('選択を一括編集', self.batch_edit),
                               ('選択を削除', self.delete)):
            style = 'Danger.Form.TButton' if command == self.delete else 'Secondary.Form.TButton'
            button = ttk.Button(footer, text=title, command=command, style=style)
            button.pack(side='left', padx=(0, 5))
            self.actions[command] = button
        self.exclude_closed = ttk.Button(footer, text='締め済みを選択から外す', command=self.select_writable)
        ttk.Button(footer, text='閉じる', command=self.destroy).pack(side='right')
        self.summary = ttk.Label(self, justify='left')
        self.summary.pack(side='bottom', fill='x', pady=8)
        self._create_table()
        self.bind('<Control-f>', self.focus_query)
        self.refresh()
        self.show_ready(self.query)

    def _live_entry(self, parent, width):
        var = tk.StringVar(self)
        field = ttk.Entry(parent, textvariable=var, width=width)
        field.variable = var
        var.trace_add('write', self._queue_refresh)
        field.bind('<Return>', self.refresh)
        return field

    def _queue_refresh(self, *_):
        # 入力中に古い検索結果へ削除・確定がかからないようにする。
        self._cancel_refresh()
        if self.references:
            self._clear_results()
        self.filter_error = '検索中…'
        self.total()
        self._refresh_job = self.after(220, self.refresh)

    def _cancel_refresh(self):
        if self._refresh_job is not None:
            self.after_cancel(self._refresh_job)
            self._refresh_job = None

    def destroy(self):
        self._cancel_refresh()
        super().destroy()

    def _create_filters(self, year, month, category, method, status):
        top = ttk.Frame(self)
        top.pack(fill='x', pady=(0, 7))
        ttk.Label(top, text='キーワード').pack(side='left')
        self.query = self._live_entry(top, 20)
        self.query.pack(side='left', fill='x', expand=True, padx=6)
        self.search_button = ttk.Button(top, text='検索', command=self.refresh, style='Primary.Form.TButton')
        self.search_button.pack(side='left')
        ttk.Button(top, text='条件をクリア', command=self.clear).pack(side='left', padx=(5, 0))

        period = ttk.Frame(self)
        period.pack(fill='x', pady=(0, 8))
        ttk.Label(period, text='期間').pack(side='left')
        self.period = ttk.Combobox(period, width=12, state='readonly',
                                   values=['表示月', '今月', '先月', '直近3か月', '今年', ALL_PERIODS, CUSTOM])
        self.period.pack(side='left', padx=(5, 14))
        self.period.bind('<<ComboboxSelected>>', self.set_period)
        self.period.set(ALL_PERIODS if self.initial_all else '表示月')
        self.start = ttk.Entry(period, width=10, cursor='hand2')
        self.end = ttk.Entry(period, width=10, cursor='hand2')
        for label, field in (('開始年月', self.start), ('終了年月', self.end)):
            set_month(field, year, month)
            ttk.Label(period, text=label).pack(side='left')
            field.pack(side='left', padx=(4, 10))
            picker = MonthPicker(period, year, month, lambda y, m, f=field: self._choose_month(f, y, m),
                                 anchor=field)
            field.bind('<Button-1>', lambda e, f=field, p=picker: self.open_period(f, p))
            field.bind('<Return>', lambda e, f=field, p=picker: self.open_period(f, p))
        self.details_button = ttk.Button(period, command=self.toggle_details)
        self.details_button.pack(side='right')
        self._period_state()
        self.details = ttk.Frame(self)
        self.details.pack(fill='x')
        filters = ttk.Frame(self.details)
        filters.pack(fill='x', pady=(0, 7))
        amounts = ttk.Frame(self.details)
        amounts.pack(fill='x', pady=(0, 8))
        ttk.Label(amounts, text='実支払額').pack(side='left')
        self.minimum = self._live_entry(amounts, 10)
        self.maximum = self._live_entry(amounts, 10)
        self.minimum.pack(side='left', padx=4)
        ttk.Label(amounts, text='〜').pack(side='left')
        self.maximum.pack(side='left', padx=4)
        ttk.Label(amounts, text='円').pack(side='left')

        def combo(title, values, initial, width):
            ttk.Label(filters, text=title).pack(side='left')
            field = ttk.Combobox(filters, width=width, values=values, state='readonly')
            field.set(initial)
            field.pack(side='left', padx=(4, 12))
            field.bind('<<ComboboxSelected>>', self.refresh)
            return field

        self.category = combo('分類', [ALL, EXPENSES, *self.manager.category_names()], category, 17)
        self.method = combo('支払方法', [ALL, UNSET, *self.manager.payment_methods],
                            ALL if method is None else method or UNSET, 17)
        self.method.configure(postcommand=self.refresh_methods)
        self.status = combo('状態', [ALL, '確定', PENDING], status, 10)
        if not self._active_filters():
            self.details.pack_forget()

    def _active_filters(self):
        return (sum(field.get() != ALL for field in (self.category, self.method, self.status))
                + bool(self.minimum.get().strip() or self.maximum.get().strip()))

    def _details_caption(self):
        count = self._active_filters()
        arrow = '▲' if self.details.winfo_manager() else '▼'
        self.details_button.configure(text='詳細条件' + (f' ({count})' if count else '') + ' ' + arrow)

    def toggle_details(self):
        if self.details.winfo_manager():
            self.details.pack_forget()
        else:
            self.details.pack(fill='x', before=self.tree.master)
        self._details_caption()

    def refresh_methods(self):
        methods = dict.fromkeys(self.manager.payment_methods)
        for rows in self.manager.data.values():
            for row in rows:
                if len(row) > 4 and row[4]:
                    methods.setdefault(row[4])
        self.method.configure(values=[ALL, UNSET, *methods])

    def _create_table(self):
        table = ttk.Frame(self)
        table.pack(fill='both', expand=True)
        table.rowconfigure(0, weight=1)
        table.columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(table, columns=tuple(COLUMNS), show='headings', selectmode='extended')
        self.column_titles = {}
        for name, (title, width) in COLUMNS.items():
            self.column_titles[name] = title
            self.tree.heading(name, text=title, command=lambda column=name: self.sort_by(column))
            self.tree.column(name, width=width, minwidth=65, stretch=True,
                             anchor='e' if name in ('amount', 'cash', 'points') else 'w')
        self.tree.tag_configure('pending', foreground='#bd1717')
        self.tree.tag_configure('duplicate', background='#ffdddd')
        self.tree.grid(row=0, column=0, sticky='nsew')
        vertical = ttk.Scrollbar(table, orient='vertical', command=self.tree.yview)
        vertical.grid(row=0, column=1, sticky='ns')
        horizontal = ttk.Scrollbar(table, orient='horizontal', command=self.tree.xview)
        horizontal.grid(row=1, column=0, sticky='ew')
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.tree.bind('<<TreeviewSelect>>', self.total)
        self.tree.bind('<Control-a>', self.select_all)
        self.tree.bind('<Double-1>', self.double_click)
        self.tree.bind('<Return>', lambda e: self.edit() or 'break')
        self.tree.bind('<Control-Return>', lambda e: self.confirm() or 'break')
        self.tree.bind('<Delete>', lambda e: self.delete() or 'break')
        self.tree.bind('<Button-3>', self.context_menu)
        self.tree.bind('<Control-z>', lambda e: self.history(self.app._undo))
        self.tree.bind('<Control-y>', lambda e: self.history(self.app._redo))

    def focus_query(self, event=None):
        self.query.focus_set()
        self.query.select_range(0, 'end')
        return 'break'

    def clear(self):
        for field in (self.query, self.minimum, self.maximum):
            field.delete(0, 'end')
        for field in (self.category, self.method, self.status):
            field.set(ALL)
        for field in (self.start, self.end):
            set_month(field, *self.initial_period)
        self.period.set(ALL_PERIODS if self.initial_all else '表示月')
        self._period_state()
        self.refresh()
        self.focus_query()

    def _period_state(self):
        for field in (self.start, self.end):
            field.configure(state='disabled' if self.period.get() == ALL_PERIODS else 'readonly')

    def set_period(self, event=None):
        today = datetime.date.today()
        current = today.year, today.month
        last = add_months(*current, -1)
        periods = {'表示月': (self.initial_period, self.initial_period),
                   '今月': (current, current), '先月': (last, last),
                   '直近3か月': (add_months(*current, -2), current),
                   '今年': ((today.year, 1), (today.year, 12))}
        if self.period.get() in periods:
            start, end = periods[self.period.get()]
            set_month(self.start, *start)
            set_month(self.end, *end)
        self._period_state()
        self.refresh()

    def open_period(self, field, picker):
        if self.period.get() != ALL_PERIODS:
            picker.set(*self._period(field))
            picker.open()
        return 'break'

    def _choose_month(self, field, year, month):
        self.period.set(CUSTOM)
        self.pick_period(field, year, month)
        self.after_idle(self.query.focus_set)

    def pick_period(self, field, year, month):
        set_month(field, year, month)
        self.refresh()

    @staticmethod
    def _period(field):
        return tuple(map(int, field.get().split('-')))

    def _filters(self):
        all_periods = self.period.get() == ALL_PERIODS
        return LedgerFilter(
            start=None if all_periods else self._period(self.start),
            end=None if all_periods else self._period(self.end),
            category=None if self.category.get() in (ALL, EXPENSES) else self.category.get(),
            expenses_only=self.category.get() == EXPENSES,
            method={ALL: None, UNSET: ''}.get(self.method.get(), self.method.get()),
            pending={ALL: None, PENDING: True, '確定': False}[self.status.get()],
            minimum=LedgerFilter.amount_bound(self.minimum.get()),
            maximum=LedgerFilter.amount_bound(self.maximum.get()),
            query=self.query.get())

    def _clear_results(self):
        if self.references:
            self.tree.delete(*self.tree.get_children())
        self.references.clear()
        self.amounts.clear()
        self.result_total = None
        self.locked.clear()

    def refresh(self, event=None, *, keep=False, selected=None):
        self._cancel_refresh()
        self._details_caption()
        if keep:
            x, y = self.tree.xview()[0], self.tree.yview()[0]
            if selected is None:
                selected = {(key, index) for key, index, _ in self.chosen()}
        self._clear_results()
        self.filter_error = ''
        try:
            filters = self._filters()
        except ValueError as error:
            self.filter_error = str(error)
            self.total()
            return
        restore = []
        # 全期間でもTk側で1件ずつ並べ替えずに済むよう、先に表示順・重複を決める。
        sort_index = tuple(COLUMNS).index(self.sort_column)
        rows = sorted(filters.rows(self.manager),
                      key=lambda item: sort_value(self.sort_column, item[3][sort_index]),
                      reverse=self.sort_reverse)
        counts = Counter(fields for _, _, _, fields in rows)
        for key, index, row, fields in rows:
            iid = str(len(self.references))
            self.references[iid] = (key, index, row[:])
            # 表示中は元明細を再解析せず、この検索時点の差引額で選択範囲を集計する。
            pending = is_pending(row)
            self.amounts[iid] = (fields[1] == INCOME_CATEGORY, pending, int(fields[5]))
            display = list(fields)
            for i in (3, 4, 5):
                if fields[i]:
                    try:
                        display[i] = f'{parse_integer(fields[i]):,}'
                    except ValueError:
                        display[i] = '要確認'
            if fields[0][:7] in self.manager.closed_months:
                self.locked.add(iid)
                display[-1] += '・締め済'
            tags = ('pending',) if pending else ()
            if counts[fields] > 1:
                tags += ('duplicate',)
            self.tree.insert('', 'end', iid=iid, values=display, tags=tags)
            if selected and (key, index) in selected:
                restore.append(iid)
        update_headings(self.tree, self.column_titles, self.sort_column, self.sort_reverse)
        if keep:
            self.tree.xview_moveto(x)
            self.tree.yview_moveto(y)
            if restore:
                self.tree.selection_set(restore)
                self.tree.focus(restore[0])
                self.tree.see(restore[0])
            self.tree.focus_set()
        self.total()

    def sort_by(self, column):
        self.sort_reverse = not self.sort_reverse if self.sort_column == column else False
        self.sort_column = column
        self.view_state['sort'] = [column, self.sort_reverse]
        self.apply_sort()

    def apply_sort(self):
        column = self.sort_column

        def key(iid):
            return sort_value(column, self.tree.set(iid, column))

        order = sorted(self.tree.get_children(), key=key, reverse=self.sort_reverse)
        self.tree.set_children('', *order)
        update_headings(self.tree, self.column_titles, column, self.sort_reverse)

    def double_click(self, event):
        if self.tree.identify_region(event.x, event.y) == 'cell':
            self.edit()
            return 'break'

    def reset_widths(self):
        for name, (_, width) in COLUMNS.items():
            self.tree.column(name, width=width)

    def context_menu(self, event):
        old_menu = getattr(self, '_context_menu', None)
        if old_menu is not None:
            old_menu.destroy()
        menu = self._context_menu = tk.Menu(self, tearoff=False)
        if self.tree.identify_region(event.x, event.y) == 'heading':
            menu.add_command(label='列幅を初期値に戻す', command=self.reset_widths)
        else:
            iid = self.tree.identify_row(event.y)
            if not iid:
                return
            if iid not in self.tree.selection():
                self.tree.selection_set(iid)
            self.tree.focus(iid)
            self.tree.focus_set()
            selected = self.chosen()
            writable = not self.locked.intersection(self.tree.selection())
            if len(selected) == 1:
                menu.add_command(label='詳細を編集' if writable else '詳細を表示',
                                 command=lambda: self.after_idle(self.edit))
                menu.add_command(label='メイン表の該当セルへ移動',
                                 command=lambda: self.after_idle(self.navigate))
                menu.add_separator()
            if writable and all(self.manager._parse_key(key)[2] for key, _, _ in selected):
                categories = tk.Menu(menu, tearoff=False)
                for category in self.manager.category_names()[1:]:
                    categories.add_command(label=category, command=lambda c=category:
                                           self.after_idle(self.mutate, 'edit', {'category': c}))
                menu.add_cascade(label='分類を変更', menu=categories)
            if not writable and set(self.tree.selection()) - self.locked:
                menu.add_command(label='締め済みを選択から外す', command=self.select_writable)
            for title, command, enabled in (
                    ('選択を一括編集…', self.batch_edit, writable),
                    ('選択を確定', self.confirm, writable and any(is_pending(r[2]) for r in selected)),
                    ('未確定に戻す', self.mark_pending, writable and any(not is_pending(r[2]) for r in selected)),
                    ('選択した行の合計を計算', self.show_total, True),
                    ('選択を削除', self.delete, writable)):
                menu.add_command(label=title, command=lambda fn=command: self.after_idle(fn),
                                 state='normal' if enabled else 'disabled')
            menu.add_separator()
            menu.add_command(label='元に戻す (Ctrl+Z)', state='normal' if self.app.undo_stack else 'disabled',
                             command=lambda: self.after_idle(self.history, self.app._undo))
            menu.add_command(label='やり直し (Ctrl+Y)', state='normal' if self.app.redo_stack else 'disabled',
                             command=lambda: self.after_idle(self.history, self.app._redo))
        menu.bind('<Unmap>', lambda e: self.app.root.after_idle(self.restore_menu_grab))
        menu.tk_popup(event.x_root, event.y_root)

    def restore_menu_grab(self):
        if self.winfo_exists():
            grab = self.grab_current()
            if grab is None or grab is self._context_menu:
                self.grab_set()

    def history(self, command):
        undo = command == self.app._undo
        stack = self.app.undo_stack if undo else self.app.redo_stack
        if not stack:
            return 'break'
        entry = stack[-1]
        visible = {}
        for key, _, _ in self.references.values():
            visible[key] = visible.get(key, 0) + 1
        if any(key not in visible or visible[key] < max(len(rows or []), len(entry['after'][key]))
               for key, rows in entry['cells']):
            title = '元に戻す' if undo else 'やり直す'
            if not messagebox.askyesno(title, f'{self.app.history_text(entry)}\n'
                                       '一覧に表示されていない明細も対象です。続けますか？',
                                       parent=self, default='no'):
                return 'break'
        command()
        self.refresh(keep=True, selected=set())
        return 'break'

    def navigate(self):
        chosen = self.chosen()
        if len(chosen) != 1:
            return
        year, month, day, column = self.manager._parse_key(chosen[0][0])
        self.app.go_to(year, month, day, column)
        self.destroy()

    def chosen(self):
        return [self.references[iid] for iid in self.tree.selection()]

    def select_all(self, event=None):
        self.tree.selection_set(self.tree.get_children())
        self.total()
        return 'break'

    def select_writable(self):
        self.tree.selection_remove(*self.locked)
        self.total()

    def _summary(self, selection):
        if not selection or len(selection) == len(self.amounts):
            if self.result_total is None:
                self.result_total = totals_text(self.amounts.values())
            return self.result_total
        return totals_text(self.amounts[iid] for iid in selection)

    def total(self, event=None):
        selection = self.tree.selection()
        closed = len(self.locked.intersection(selection))
        for command, button in self.actions.items():
            enabled = selection and not closed
            if command == self.confirm:
                enabled = enabled and any(self.amounts[iid][1] for iid in selection)
            button.configure(state='normal' if enabled else 'disabled')
        if 0 < closed < len(selection):
            self.exclude_closed.pack(side='left')
        else:
            self.exclude_closed.pack_forget()
        title = '選択' if selection else '検索結果'
        if closed:
            title += f'（締め済み {closed}件は閲覧のみ）'
        if self.filter_error:
            text = self.filter_error
        elif not self.references:
            text = '該当する明細はありません。期間を広げるか、条件をクリアしてください。'
        else:
            text = title + '　' + self._summary(selection)
        self.summary.configure(text=text)

    def show_total(self):
        selection = self.tree.selection()
        if selection:
            messagebox.showinfo('選択行の合計', self._summary(selection), parent=self)

    def _writable_selection(self):
        if self.locked.intersection(self.tree.selection()):
            messagebox.showwarning('明細一覧', '締め済みの月は変更できません。締め済みの行を選択から外してください。',
                                   parent=self)
            return False
        return True

    def mutate(self, action, updates=None, *, parent=None):
        if not self._writable_selection():
            return False
        parent = parent or self
        updates = updates or {}
        references = self.chosen()
        if action == 'confirm':
            references = [r for r in references if is_pending(r[2])]
        elif updates == {'status': PENDING}:
            references = [r for r in references if not is_pending(r[2])]
        if not references:
            messagebox.showinfo('明細一覧', '対象の明細を選択してください。', parent=parent)
            return False
        if 'date' in updates:
            date = updates['date']
            try:
                self.manager.ensure_writable([(date.year, date.month)])
            except OSError as error:
                messagebox.showerror('日付を変更できません', str(error), parent=parent)
                return False
        verb = {'confirm': '確定', 'delete': '削除', 'edit': '変更'}[action]
        labels = {'category': '分類', 'method': '支払方法', 'date': '日付',
                  'partner': '支払先', 'status': '状態'}
        def display_date(key, row):
            y, m, d, _ = self.manager._parse_key(key)
            if not d and len(row) > 7:
                d = parse_amount(row[7])
            return f'{y}/{m:02d}' + (f'/{d:02d}' if d else '')

        dates = {display_date(key, row) for key, _, row in references}
        period = min(dates)
        if len(dates) > 1:
            period += ' 〜 ' + max(dates)
        partners = list(dict.fromkeys(row[0] for _, _, row in references if row[0]))
        lines = [f'{len(references)}件を{verb}しますか？', '', period]
        if partners:
            lines.append('、'.join(partners[:2]) + (' ほか' if len(partners) > 2 else ''))
        lines.extend([ledger_totals(self.manager, references), ''])
        for name, value in updates.items():
            display = value or ('確定' if name == 'status' else UNSET)
            lines.append(f'{labels[name]} → {display}')
        lines.append('変更前の復元ポイントを保存します。')
        if not messagebox.askyesno(verb, '\n'.join(lines), parent=parent,
                                   default='no' if action == 'delete' else 'yes'):
            return False
        try:
            previous, selected = self.manager.edit_entries(references, action, **updates)
        except (ValueError, OSError) as error:
            messagebox.showerror('操作エラー', str(error), parent=parent)
            return False
        if previous:
            self.app._save_undo_state('ledger_' + action, previous)
            self.app._show_month(self.app.current_month)
        self.refresh(keep=True, selected=selected)
        return True

    def confirm(self):
        self.mutate('confirm')

    def mark_pending(self):
        self.mutate('edit', {'status': PENDING})

    def delete(self):
        self.mutate('delete')

    def batch_edit(self):
        if not self._writable_selection():
            return
        references = self.chosen()
        if not references:
            messagebox.showinfo('一括編集', '対象の明細を選択してください。', parent=self)
            return
        dialog = BatchEditDialog(self, references, on_apply=self.mutate)
        self.wait_window(dialog)
        self.grab_set()
        self.tree.focus_set()

    def edit(self):
        chosen = self.chosen()
        if len(chosen) != 1:
            return
        from ui.transaction_dialog import TransactionDialog
        key, index, row = chosen[0]
        rows = self.manager.get_transaction_data(key)
        if index >= len(rows) or rows[index] != row:
            messagebox.showwarning('明細一覧', '明細が更新されたため一覧を再表示します。', parent=self)
            self.refresh()
            return
        title = self.manager.category_of_key(key) or '明細'
        dialog = TransactionDialog(self, self.app, key, title, focus_index=index)
        self.wait_window(dialog)
        self.grab_set()
        if dialog.saved:
            self.refresh(keep=True)
        else:
            self.tree.focus_set()


class BatchEditDialog(BaseDialog):
    """変更する項目だけ指定する。空欄は既存の値を保つ。"""
    def __init__(self, parent, references, on_apply=None):
        super().__init__(parent, '明細の一括編集', 460, 365)
        self.configure(padx=16, pady=12)
        self.minsize(410, 330)
        self.updates = {}
        self.on_apply = on_apply
        manager = parent.manager
        self.columnconfigure(1, weight=1)
        ttk.Label(self, text=f'{len(references)}件を編集します。支払先は空欄のままなら変更しません。').grid(
            row=0, column=0, columnspan=2, sticky='w', pady=(0, 10))
        for number, label in enumerate(('分類', '支払先', '支払方法', '状態', '日付'), 1):
            ttk.Label(self, text=label).grid(row=number, column=0, padx=(0, 16), sticky='w')
        self.category = ttk.Combobox(self, state='readonly', values=[UNCHANGED, *manager.category_names()[1:]])
        if any(manager._parse_key(key)[2] == 0 for key, _, _ in references):
            self.category.set('収入を含むため変更不可')
            self.category.configure(state='disabled')
        self.partner = ttk.Combobox(self, values=manager.get_transaction_partners_list())
        self.method = ttk.Combobox(self, state='readonly', values=[UNCHANGED, UNSET, *manager.payment_methods])
        self.status = ttk.Combobox(self, state='readonly', values=[UNCHANGED, '確定', PENDING])
        for field in (self.category, self.method, self.status):
            if field.instate(('!disabled',)):
                field.current(0)
        for number, field in enumerate((self.category, self.partner, self.method, self.status), 1):
            field.grid(row=number, column=1, sticky='ew', pady=6)
        date_bar = ttk.Frame(self)
        date_bar.grid(row=5, column=1, sticky='ew', pady=6)
        self.move_date = tk.BooleanVar(self, value=False)
        ttk.Checkbutton(date_bar, text='変更', variable=self.move_date).pack(side='left')
        self.month = ttk.Entry(date_bar, width=10, cursor='hand2')
        self.month.pack(side='left', padx=6)
        self.day = ttk.Combobox(date_bar, width=4, state='readonly')
        self.day.pack(side='left')
        self.day.bind('<<ComboboxSelected>>', lambda e: self.move_date.set(True))
        ttk.Label(date_bar, text='日').pack(side='left')
        key, _, row = references[0]
        year, month, day, _ = manager._parse_key(key)
        self.day.set(str(day or (parse_amount(row[7]) if len(row) > 7 else 0) or 1))
        self.pick_month(year, month)
        self.move_date.set(False)
        picker = MonthPicker(date_bar, year, month, self.pick_month, anchor=self.month)
        self.month.bind('<Button-1>', lambda e: picker.open() or 'break')
        self.month.bind('<Return>', lambda e: picker.open() or 'break')
        buttons = ttk.Frame(self)
        buttons.grid(row=6, column=0, columnspan=2, sticky='e', pady=(16, 0))
        ttk.Button(buttons, text='キャンセル', command=self.destroy).pack(side='left', padx=6)
        confirm = ttk.Button(buttons, text='変更を確認', command=self.submit, style='Primary.Form.TButton')
        confirm.pack(side='left')
        self.bind('<Control-Return>', lambda e: self.submit() or 'break')
        self.show_ready(self.partner)

    def pick_month(self, year, month):
        set_month(self.month, year, month)
        last = calendar.monthrange(year, month)[1]
        self.day.configure(values=list(range(1, last + 1)))
        self.day.set(str(max(1, min(int(self.day.get()), last))))
        self.move_date.set(True)

    def submit(self):
        updates = {}
        if self.category.instate(('!disabled',)) and self.category.get() not in ('', UNCHANGED):
            updates['category'] = self.category.get()
        if self.partner.get().strip():
            updates['partner'] = self.partner.get().strip()
        if self.method.get() not in ('', UNCHANGED):
            updates['method'] = '' if self.method.get() == UNSET else self.method.get()
        if self.status.get() not in ('', UNCHANGED):
            updates['status'] = '' if self.status.get() == '確定' else PENDING
        if self.move_date.get():
            updates['date'] = datetime.date.fromisoformat(f'{self.month.get()}-{int(self.day.get()):02d}')
        if not updates:
            messagebox.showwarning('一括編集', '変更する項目を指定してください。', parent=self)
            return
        if self.on_apply and not self.on_apply('edit', updates, parent=self):
            return
        self.updates = updates
        self.destroy()
