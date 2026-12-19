# ui/transaction_dialog.py
"""
取引詳細を入力・編集するダイアログ
"""
import calendar
import copy
import json
import tkinter as tk
from tkinter import ttk, messagebox

from config import DialogConfig
from models.clipboard import copied_rows, decode_detail_rows
from models.transactions import FIELD_COUNT, PENDING, RECEIVED_DAY, is_pending, is_recurring, normalize, validate
from models.receipts import check_receipt_edit
from ui.base_dialog import BaseDialog
from ui.autocomplete import Autocomplete
from ui.cell_cursor import CellCursor
from ui.form_widgets import manage_payment_methods

# 明細の各項目（データ上の並び順）
PARTNER, AMOUNT, MEMO, POINTS, METHOD, STATUS, AUTO_ID = range(7)
NET = FIELD_COUNT  # 表示専用。保存データには含めない
STATUS_LABEL = NET + 1
EDITABLE_FIELDS = {PARTNER, AMOUNT, MEMO, POINTS, METHOD, RECEIVED_DAY}
COLUMN_WIDTHS = {PARTNER: 160, AMOUNT: 140, MEMO: 205, POINTS: 85, METHOD: 115,
                 STATUS: 0, AUTO_ID: 0, RECEIVED_DAY: 70, NET: 110, STATUS_LABEL: 92}

KEY_HINT = '空行に入力すると行を追加　Enter: 編集　Tab: 次の項目　↓: 候補選択　Ctrl+Enter: 保存'


class TransactionDialog(BaseDialog):
    """
    取引詳細を入力・編集するダイアログ。

    特定の日付・項目（または月の収入）の明細を表形式で入力・編集する。
    開いた時点で未確定の定期支払いは、OKで確定する。
    """

    def __init__(self, parent, parent_app, dict_key, col_name, *, focus_index=None):
        """
        Args:
            parent: 親ウィンドウ
            parent_app: メインアプリケーションのインスタンス
            dict_key: データのキー(年-月-日-列インデックス)。日=0は月の収入
            col_name: 項目名(表示用)
            focus_index: 一覧から開いた行。他の行はOKだけでは確定しない。
        """
        self.parent_app = parent_app
        self.saved = False
        self.dict_key = dict_key
        self.focus_index = focus_index
        parsed = parent_app.data_manager._parse_key(dict_key)
        self.year, self.month = parsed[:2] if parsed else (None, None)
        self.is_income = bool(parsed) and parsed[2] == 0
        self.read_only = bool(parsed) and parent_app.data_manager.is_closed(*parsed[:2])
        self.category = parent_app.data_manager.category_of_key(dict_key)
        self.entry_editor = None
        self._editing_cell = None
        self.current_field = RECEIVED_DAY if self.is_income else PARTNER
        self._original_data = [normalize(row) for row in
                               parent_app.data_manager.get_transaction_data(dict_key)]

        self.autocomplete = None  # 編集中の入力欄の候補表示（支払先・メモ）
        self._memo_candidates_cache = None
        self._partner_choices_cache = None
        self._partner_candidates_cache = None

        # ダイアログ内の元に戻す
        self.undo_stack = []
        self.redo_stack = []
        self.max_undo_count = 50

        self.caption = col_name
        if self.is_income:
            self.caption = f'{self.year}年{self.month}月の収入'
        elif parsed:
            day = parsed[2]
            weekday = '月火水木金土日'[calendar.weekday(self.year, self.month, day)]
            self.caption = f'{self.year}年{self.month}月{day}日（{weekday}）　{col_name}'
        super().__init__(parent, f"明細 - {self.caption}",
                         DialogConfig.TRANSACTION_WIDTH,
                         DialogConfig.TRANSACTION_HEIGHT)
        self._create_widgets()
        self.show_ready(self.tree)
        self._focus_first_row()

    # ---------- 画面構築 ----------
    def _create_widgets(self):
        self.grid_rowconfigure(2, weight=1)
        self.grid_columnconfigure(0, weight=1)

        ttk.Label(self, text=self.caption, font=('Yu Gothic UI', 15, 'bold')).grid(
            row=0, column=0, padx=12, pady=(10, 4), sticky='w')
        self.pending_notice = ttk.Label(self, foreground='#b91c1c')
        self.pending_notice.grid(row=1, column=0, padx=12, sticky='w')

        tree_container = ttk.Frame(self)
        tree_container.grid(row=2, column=0, sticky="nsew", padx=10, pady=(4, 10))
        tree_container.grid_rowconfigure(0, weight=1)
        tree_container.grid_columnconfigure(0, weight=1)

        headings = ["支払先", "金額（ポイント前）", "メモ", "ポイント", "支払方法", "保存状態", "自動登録ID",
                    "受取日", "実支払額", "状態"]
        if self.is_income:
            headings[PARTNER], headings[AMOUNT], headings[METHOD] = "収入元", "金額(円)", "受取方法"
            self.display_fields = [RECEIVED_DAY, PARTNER, AMOUNT, POINTS, METHOD, MEMO, STATUS_LABEL]
        else:
            self.display_fields = [PARTNER, AMOUNT, POINTS, NET, METHOD, MEMO, STATUS_LABEL]
        columns = [f"f{index}" for index in range(len(headings))]
        self.tree = ttk.Treeview(tree_container, columns=columns,
                                 displaycolumns=[columns[i] for i in self.display_fields],
                                 show="headings", selectmode='extended')
        for index, column in enumerate(columns):
            self.tree.heading(column, text=headings[index])
            anchor = 'e' if index in (AMOUNT, POINTS, NET) else 'center' if index in (RECEIVED_DAY, STATUS_LABEL) else 'w'
            self.tree.column(column, anchor=anchor, width=COLUMN_WIDTHS[index], minwidth=65)
        self.tree.tag_configure('pending', foreground='red')
        self.tree.tag_configure('confirmed', foreground='black')
        self.tree.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(tree_container, orient=tk.VERTICAL, command=self.tree.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        horizontal = ttk.Scrollbar(tree_container, orient='horizontal', command=self.tree.xview)
        horizontal.grid(row=1, column=0, sticky='ew')
        self.tree.configure(yscrollcommand=lambda *a: (scrollbar.set(*a), self._refresh_cursor()),
                            xscrollcommand=lambda *a: (horizontal.set(*a), self._refresh_cursor()))
        self.cell_cursor = CellCursor(self.tree, self._cursor_rects)

        # マウス
        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<MouseWheel>", self._on_mousewheel)
        self.tree.bind("<<TreeviewSelect>>", self._selection_changed)

        # キーボード（編集していない時）
        self.tree.bind("<Control-c>", lambda e: self._copy_rows())
        self.tree.bind("<Control-x>", lambda e: self._cut_rows())
        self.tree.bind("<Control-v>", lambda e: self._paste_rows())
        self.tree.bind("<Control-z>", lambda e: self._undo())
        self.tree.bind("<Delete>", lambda e: self._delete_row())
        self.tree.bind("<Control-y>", lambda e: self._redo() or 'break')
        for key in ("<Return>", "<KP_Enter>", "<F2>", "<space>"):
            self.tree.bind(key, lambda e: self._edit_current() or 'break')
        self.tree.bind("<Control-Return>", lambda e: self._on_ok() or 'break')
        self.tree.bind("<Left>", lambda e: self._move_field(-1))
        self.tree.bind("<Right>", lambda e: self._move_field(1))
        self.tree.bind("<Tab>", lambda e: self._move_field(1, wrap=True))
        self.tree.bind("<Shift-Tab>", lambda e: self._move_field(-1, wrap=True))
        self.tree.bind("<Key>", self._on_type_to_edit)
        self.bind("<Control-Return>", lambda e: self._on_ok() or 'break')
        self.bind("<Escape>", lambda e: self._on_cancel())
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)

        # ボタン
        self.totals = ttk.Label(self, font=('Yu Gothic UI', 11, 'bold'), foreground='#1e3a8a')
        self.totals.grid(row=3, column=0, sticky='w', padx=12)
        button_frame = ttk.Frame(self)
        button_frame.grid(row=4, column=0, sticky="ew", pady=(6, 6), padx=10)
        self.confirm_button = ttk.Button(button_frame, text="選択行を確定", style='Secondary.Form.TButton',
                                         command=lambda: self._set_status(''))
        self.confirm_button.pack(side=tk.LEFT, padx=(0, 6))
        self.hold_button = ttk.Button(button_frame, text="選択行を未確定に", style='Secondary.Form.TButton',
                                      command=lambda: self._set_status(PENDING))
        self.hold_button.pack(side=tk.LEFT)
        ttk.Button(button_frame, text="キャンセル", style='Secondary.Form.TButton',
                   command=self._on_cancel).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(button_frame, text="OK（保存）", style='Primary.Form.TButton',
                   command=self._on_ok).pack(side=tk.RIGHT)

        self.context_menu = tk.Menu(self, tearoff=0)
        self.context_menu.add_command(label="確定にする", command=lambda: self._set_status(''))
        self.context_menu.add_command(label="未確定に戻す", command=lambda: self._set_status(PENDING))
        self.context_menu.add_separator()
        self.context_menu.add_command(label="コピー (Ctrl+C)", command=self._copy_rows)
        self.context_menu.add_command(label="切り取り (Ctrl+X)", command=self._cut_rows)
        self.context_menu.add_command(label="貼り付け (Ctrl+V)", command=self._paste_rows)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="元に戻す (Ctrl+Z)", command=self._undo)
        self.context_menu.add_command(label="やり直す (Ctrl+Y)", command=self._redo)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="行を削除 (Delete)", command=self._delete_row)

        if not self.read_only:
            hint = KEY_HINT + ('　受取日は任意' if self.is_income else '　1pt＝1円')
            ttk.Label(self, text=hint, font=('Yu Gothic UI', 9), style='Muted.Form.TLabel',
                      justify='left').grid(row=5, column=0, pady=(0, 10), padx=12, sticky='w')

        self._load_data()
        if self.read_only:
            for button in button_frame.winfo_children():
                if button.cget('text') == 'キャンセル':
                    button.configure(text='閉じる')
                else:
                    button.pack_forget()
            self.context_menu.delete(0, 'end')
            self.context_menu.add_command(label="コピー (Ctrl+C)", command=self._copy_rows)

    def _load_data(self):
        """既存の明細と、新規入力用の空行を表示する。"""
        self.tree.delete(*self.tree.get_children())
        self._confirm_on_ok = set()
        for index, row in enumerate(self._original_data):
            item = self._insert_row('end', row)
            if (not self.read_only and not self.is_income and is_recurring(row) and is_pending(row)
                    and self.focus_index in (None, index)):
                self._confirm_on_ok.add(item)
        if not self.read_only:
            self._insert_row('end', [""] * FIELD_COUNT)
        self._update_pending_notice()

    def _insert_row(self, index, values, iid=None):
        values = normalize(values)
        values.append(self._net_label(values))
        tags = ('pending' if is_pending(values) else 'confirmed',)
        if iid is None:
            return self.tree.insert('', index, values=values, tags=tags)
        return self.tree.insert('', index, iid=iid, values=values, tags=tags)

    def _row_values(self, item):
        return normalize(self.tree.item(item, 'values'))

    def _set_row_values(self, item, values):
        values = normalize(values)
        values.append(self._net_label(values))
        self.tree.item(item, values=values,
                       tags=('pending' if is_pending(values) else 'confirmed',))

    @staticmethod
    def _net_label(values):
        if not values[AMOUNT] and not values[POINTS]:
            return ''
        try:
            row = validate(values)
            return f'{int(row[AMOUNT]) - int(row[POINTS]):,}'
        except ValueError:
            return '要確認'

    def _preview_net(self, item, field):
        if self.entry_editor and self.tree.exists(item):
            values = self._row_values(item)
            values[field] = self._preview_var.get()
            self.tree.set(item, f'f{NET}', self._net_label(values))
            self._update_totals(item, values)

    def _row_totals(self, item, row):
        """保存時の（確定金額、利用ポイント、未確定支払額、要確認件数）。"""
        if not any(row[:5]) and not row[RECEIVED_DAY]:
            return 0, 0, 0, 0
        try:
            values = validate(row)
        except ValueError:
            return 0, 0, 0, 1
        amount, used = int(values[AMOUNT]), int(values[POINTS])
        if is_pending(values) and item not in self._confirm_on_ok:
            return 0, 0, amount - used, 0
        return amount, used, 0, 0

    def _update_totals(self, editing=None, preview=None):
        totals = self._saved_totals
        if editing is not None:
            # 金額の入力中は未編集の全行を Tk から読み直さず、編集中の1行だけ差し替える。
            new = self._row_totals(editing, preview)
            totals = [total - old + value for total, old, value in zip(totals, self._editing_totals, new)]
        gross, points, pending, invalid = totals
        title = '収入' if self.is_income else '実支払額'
        text = '' if self.read_only else '保存後　'
        text += f'金額 {gross:,}円 − ポイント {points:,}pt ＝ {title} {gross - points:,}円'
        if pending:
            text += f'　未確定 {pending:,}円（別枠）'
        if invalid:
            text += f'　要確認 {invalid}件'
        self.totals.configure(text=text)

    def _selection_changed(self, event=None):
        self._refresh_cursor()
        states = {self.tree.set(item, f'f{STATUS_LABEL}') for item in self.tree.selection()}
        self.confirm_button.configure(state='normal' if PENDING in states else 'disabled')
        self.hold_button.configure(state='normal' if {'確定', 'OKで確定'} & states else 'disabled')

    def _update_pending_notice(self):
        automatic = manual = 0
        self._saved_totals = [0] * 4
        for item in self.tree.get_children():
            values = self._row_values(item)
            for index, value in enumerate(self._row_totals(item, values)):
                self._saved_totals[index] += value
            status = '確定' if any(values[:5]) else ''
            if is_pending(values):
                if item in self._confirm_on_ok:
                    automatic += 1
                    status = 'OKで確定'
                else:
                    manual += 1
                    status = PENDING
            self.tree.set(item, f'f{STATUS_LABEL}', status)
        messages = []
        if self.read_only:
            messages.append('締め済みのため閲覧のみです。')
        if automatic:
            messages.append(f'「OKで確定」の定期支払い {automatic}件を確定します。')
        if manual and not self.read_only:
            messages.append(f'{manual}件は未確定のまま保存します。')
        self.pending_notice.configure(text='　'.join(messages))
        if messages:
            self.pending_notice.grid()
        else:
            self.pending_notice.grid_remove()
        self._update_totals()
        self._selection_changed()

    def _add_row(self):
        item_id = self._insert_row('end', [""] * FIELD_COUNT)
        self._select_cell(item_id, self.display_fields[0] if self.is_income else PARTNER)
        return item_id

    # ---------- セル位置 ----------
    def _field_of_column(self, col_id):
        try:
            return self.display_fields[int(col_id[1:]) - 1]
        except (TypeError, ValueError, IndexError):
            return None

    def _column_of_field(self, field):
        return f"#{self.display_fields.index(field) + 1}"

    def _editable_display_fields(self):
        return [field for field in self.display_fields if field in EDITABLE_FIELDS]

    def _focus_first_row(self):
        items = self.tree.get_children()
        if items:
            index = self.focus_index or 0
            self._select_cell(items[index] if 0 <= index < len(items) else items[0], self.current_field)
            self._selection_changed()
        self.tree.focus_set()

    def _select_cell(self, item, field):
        self.current_field = field
        self.tree.selection_set(item)
        self.tree.focus(item)
        self.tree.see(item)
        self._refresh_cursor()

    def _refresh_cursor(self):
        cursor = getattr(self, 'cell_cursor', None)
        if cursor is not None:
            cursor.schedule()

    def _cursor_rects(self):
        item = self.tree.focus()
        if not item or self.entry_editor or not self.tree.exists(item):
            return []
        box = self.tree.bbox(item, self._column_of_field(self.current_field))
        if not box:
            return []
        x, y, w, h = box
        return [(x, y, x + w, y + h)]

    def _move_field(self, step, wrap=False):
        """左右・Tabで編集対象の項目を移動する。Tabは行の端で次の行へ進む。"""
        fields = self._editable_display_fields()
        items = self.tree.get_children()
        item = self.tree.focus() or (items[0] if items else None)
        if item is None:
            return 'break'
        position = fields.index(self.current_field) if self.current_field in fields else 0
        position += step
        if wrap and not 0 <= position < len(fields):
            row = items.index(item) + (1 if position >= len(fields) else -1)
            if 0 <= row < len(items):
                item = items[row]
                position %= len(fields)
            else:
                position = min(max(position, 0), len(fields) - 1)
        position = min(max(position, 0), len(fields) - 1)
        self._select_cell(item, fields[position])
        return 'break'

    def _on_click(self, event):
        if self.entry_editor:
            self._save_edit(*self._editing_cell)
        item = self.tree.identify_row(event.y)
        field = self._field_of_column(self.tree.identify_column(event.x))
        if item and field is not None:
            self.current_field = field
            self._refresh_cursor()

    # ---------- 編集 ----------
    def _on_double_click(self, event):
        item = self.tree.identify_row(event.y)
        field = self._field_of_column(self.tree.identify_column(event.x))
        if item and field is not None:
            self._start_edit(item, field)

    def _edit_current(self):
        if self.read_only:
            return
        item = self.tree.focus()
        if not item:
            items = self.tree.get_children()
            item = items[0] if items else self._add_row()
        self._start_edit(item, self.current_field)

    def _on_type_to_edit(self, event):
        """編集していない時に文字を打つと、その文字から編集を始める。"""
        if event.state & 0x4 or not event.char or not event.char.isprintable():
            return None
        if self.entry_editor:
            # 編集開始直後に表へ届いた文字（IMEの確定文字列など）も取りこぼさない
            if isinstance(self.entry_editor, tk.Entry) or str(self.entry_editor.cget('state')) != 'readonly':
                self.entry_editor.insert(tk.END, event.char)
            return 'break'
        if event.char == ' ' or self.current_field == METHOD:
            return None
        item = self.tree.focus()
        if not item:
            return None
        self._start_edit(item, self.current_field, initial=event.char)
        return 'break'

    def _start_edit(self, item_id, field, initial=None):
        if self.read_only:
            return
        if self.entry_editor:
            self._save_edit(*self._editing_cell)
        if field not in EDITABLE_FIELDS or not self.tree.exists(item_id):
            return
        self._select_cell(item_id, field)
        self.tree.update_idletasks()
        bbox = self.tree.bbox(item_id, self._column_of_field(field))
        if not bbox:
            return
        self._editing_cell = (item_id, field)
        row = self._row_values(item_id)
        value = row[field]
        manager = self.parent_app.data_manager
        if field == METHOD:
            editor = ttk.Combobox(self.tree, font=('Yu Gothic UI', 11), state='readonly',
                                  values=list(dict.fromkeys([''] + manager.payment_methods + [value])))
            editor.set(value)
        elif field == PARTNER:
            editor = ttk.Combobox(self.tree, font=('Yu Gothic UI', 11),
                                  values=self._partner_choices(), height=15)
            editor.set(value)
        elif field in (AMOUNT, POINTS):
            self._editing_totals = self._row_totals(item_id, row)
            self._preview_var = tk.StringVar(self.tree, value=value)
            editor = tk.Entry(self.tree, textvariable=self._preview_var, font=('Yu Gothic UI', 11))
            self._preview_var.trace_add('write', lambda *_: self._preview_net(item_id, field))
        else:
            editor = tk.Entry(self.tree, font=('Yu Gothic UI', 11))
            editor.insert(0, value)
        self.entry_editor = editor
        if field in (PARTNER, METHOD):
            self._add_manage_option(editor, item_id, field)
        x, y, w, h = bbox
        editor.place(x=x, y=y, width=w, height=h)
        editor.focus_set()
        if initial is not None and field != METHOD:
            editor.delete(0, tk.END)
            editor.insert(0, initial)
            editor.icursor(tk.END)
        else:
            editor.select_range(0, tk.END)
        self._refresh_cursor()

        editor.bind("<Return>", lambda e: self._finish_edit())
        editor.bind("<KP_Enter>", lambda e: self._finish_edit())
        editor.bind("<Tab>", lambda e: self._finish_edit(move=1))
        editor.bind("<Shift-Tab>", lambda e: self._finish_edit(move=-1))
        editor.bind("<Control-Return>", lambda e: (self._save_edit(*self._editing_cell), self._on_ok(), 'break')[-1])
        editor.bind("<Escape>", lambda e: self._on_editor_escape())
        editor.bind("<FocusOut>", lambda e: self.after_idle(self._save_edit_if_left))
        # 支払先・メモは入力中に候補を表示する（IMEで確定した文字にも反応）
        self.autocomplete = None
        if field in (PARTNER, MEMO):
            self.autocomplete = Autocomplete(editor, lambda: self._candidate_source(field))
            if initial is not None:
                self.autocomplete.refresh()

    def _add_manage_option(self, editor, item, field):
        """管理項目は表示専用。編集途中のテキストを保ったまま一覧を開き直す。"""
        options = list(editor.cget('values'))
        label = '＋ 支払先を管理…' if field == PARTNER else '＋ 支払方法を管理…'
        while label in options:
            label += '…'
        previous = editor.get()

        def before_open():
            nonlocal previous
            previous = editor.get()
            if self.autocomplete:
                self.autocomplete.hide()

        def selected(event):
            if editor.current() != len(options):
                return
            editor.set(previous)
            self._save_edit(item, field)
            self.after_idle(self._manage_choices, item, field)

        editor.configure(values=[*options, label], postcommand=before_open)
        editor.bind('<<ComboboxSelected>>', selected)

    def _manage_choices(self, item, field):
        if field == PARTNER:
            self._manage_partners()
        else:
            manage_payment_methods(self, self.parent_app.data_manager)
        if self.winfo_exists() and self.tree.exists(item):
            self._start_edit(item, field)

    def _on_editor_escape(self):
        """Escは、候補が出ていれば候補だけ閉じ、出ていなければ編集を取り消す。"""
        if not (self.autocomplete and self.autocomplete.hide()):
            self._cancel_edit()
        return 'break'

    def _finish_edit(self, move=0):
        """Enterは編集を確定、Tab／Shift+Tabは確定して前後の項目の編集へ進む。"""
        if not self.entry_editor:
            return 'break'
        if self.autocomplete and self.autocomplete.visible:
            self.autocomplete.accept()
        self._save_edit(*self._editing_cell)
        self.tree.focus_set()
        if move:
            self._move_field(move, wrap=True)
            self._edit_current()
        return 'break'

    def _save_edit_if_left(self):
        """フォーカスがエディタ（Comboboxの候補一覧を含む）外へ移った時だけ確定する。"""
        if not self.entry_editor:
            return
        # 候補一覧(popdown)はtkinterの管理外なので、Tclのパス名で判定する。
        focus = str(self.tk.call('focus'))
        if focus and focus.startswith(str(self.entry_editor)):
            return
        self._save_edit(*self._editing_cell)

    def _save_edit(self, item_id, field):
        """エディターの内容を表に反映する（保存はOK時）。"""
        if not self.entry_editor:
            return
        editor, self.entry_editor = self.entry_editor, None
        try:
            new_value = editor.get()
            editor.destroy()
            self.autocomplete = None
            values = self._row_values(item_id)
            changed = values[field] != new_value
            if changed:
                self._push_undo({'type': 'rows', 'rows': [(item_id, values[:])]})
                values[field] = new_value
                # 支払先に紐づけた支払方法を、空欄の時だけ自動で入れる
                if field == PARTNER and not values[METHOD]:
                    values[METHOD] = self.parent_app.data_manager.default_method(new_value, self.category)
                self._set_row_values(item_id, values)
            # 最終行に入力があったら新しい空行を追加
            if changed and item_id == self.tree.get_children()[-1] and (any(values[:5]) or values[RECEIVED_DAY]):
                self._insert_row('end', [""] * FIELD_COUNT)
            if changed:
                self._update_pending_notice()
        except tk.TclError:
            # 行が削除された後などで編集先が無い場合は、編集内容を破棄する。
            pass
        self._refresh_cursor()

    def _cancel_edit(self):
        if self.entry_editor:
            item, field = self._editing_cell
            if field in (AMOUNT, POINTS):
                self.tree.set(item, f'f{NET}', self._net_label(self._row_values(item)))
            try:
                self.entry_editor.destroy()
            except tk.TclError:
                pass
            self.entry_editor = None
        self.autocomplete = None
        self.tree.focus_set()
        self._update_totals()
        self._refresh_cursor()

    # ---------- 入力候補 ----------
    def _candidate_source(self, field):
        """候補の元: 支払先はこの分類のリストを先に、その他の支払先の履歴を後に。メモは過去のメモ。"""
        if field == PARTNER:
            if self._partner_candidates_cache is None:
                manager = self.parent_app.data_manager
                self._partner_candidates_cache = list(dict.fromkeys(
                    self._partner_choices() + manager.get_transaction_partners_list()))
            return self._partner_candidates_cache
        return self._get_memo_candidates()

    def _partner_choices(self):
        """プルダウンの候補: 分類に登録した支払先。未登録の分類はこの分類でよく使う支払先。"""
        if self._partner_choices_cache is None:
            manager = self.parent_app.data_manager
            self._partner_choices_cache = (manager.partner_choices(self.category)
                                           or [name for name, _ in manager.partner_history(self.category)[:30]])
        return self._partner_choices_cache

    def _manage_partners(self):
        from ui.partner_dialog import PartnerListDialog
        if self.entry_editor:
            self._save_edit(*self._editing_cell)
        dialog = PartnerListDialog(self, self.parent_app, self.category)
        self.wait_window(dialog)
        self._partner_choices_cache = self._partner_candidates_cache = None
        if self.winfo_exists():
            self.grab_set()
            self.tree.focus_set()

    def _get_memo_candidates(self):
        if self._memo_candidates_cache is None:
            self._memo_candidates_cache = sorted({
                str(row[2]).strip() for rows in self.parent_app.data_manager.data.values()
                for row in rows if len(row) >= 3 and str(row[2]).strip()})
        return self._memo_candidates_cache

    # ---------- 状態・行操作 ----------
    def _set_status(self, status):
        """選択行を確定（空欄）または未確定にする。保存はOK時。"""
        if self.read_only:
            return
        if self.entry_editor:
            self._save_edit(*self._editing_cell)
        changes = []
        selected = self.tree.selection()
        automatic = self._confirm_on_ok.intersection(selected)
        for item in selected:
            values = self._row_values(item)
            if not any(values[:5]) or (values[STATUS] == status and item not in automatic):
                continue
            changes.append((item, values[:]))
            values[STATUS] = status
            self._set_row_values(item, values)
        if changes:
            # 既に赤字の行でも「未確定に戻す」を選べば、今回のOKでの確定を保留する。
            self._confirm_on_ok.difference_update(automatic)
            self._push_undo({'type': 'rows', 'rows': changes, 'automatic': automatic})
            self._update_pending_notice()

    def _on_right_click(self, event):
        item_id = self.tree.identify_row(event.y)
        if item_id:
            if item_id not in self.tree.selection():
                self.tree.selection_set(item_id)
                self.tree.focus(item_id)
            self.context_menu.post(event.x_root, event.y_root)

    def _on_mousewheel(self, event):
        self.tree.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _remove_selected(self, action):
        if self.read_only:
            return
        items = self.tree.get_children()
        # 最終行は追加入力専用。全選択からの削除・切り取りでも残す。
        selected = [item for item in self.tree.selection() if item != items[-1]]
        if not selected:
            return
        removed = [(self.tree.index(item), self._row_values(item), item) for item in selected]
        self._push_undo({'type': action, 'rows': removed})
        next_index = min(index for index, _, _ in removed)
        self.tree.delete(*selected)
        remaining = self.tree.get_children()
        self._select_cell(remaining[min(next_index, len(remaining) - 1)], self.current_field)
        self._update_pending_notice()

    def _delete_row(self):
        """選択された行を削除する（Ctrl+Zで戻せる）"""
        self._remove_selected('delete')

    def _cut_rows(self):
        if self.tree.selection() and not self.read_only:
            try:
                for item in self.tree.selection():
                    validate(self._row_values(item))
            except ValueError as error:
                messagebox.showwarning('切り取りエラー', str(error), parent=self)
                return
            self._copy_rows()
            self._remove_selected('cut')

    def _copy_rows(self):
        rows = [self._row_values(item) for item in self.tree.selection()]
        rows = [row for row in rows if any(row)]
        if rows:
            self.clipboard_clear()
            self.clipboard_append(json.dumps(rows, ensure_ascii=False))

    def _paste_rows(self):
        """クリップボードから行を貼り付ける（メインウィンドウからの貼り付けもサポート）"""
        if self.read_only:
            return
        try:
            clipboard_text = self.clipboard_get()
        except tk.TclError:
            return
        try:
            new_data = copied_rows(decode_detail_rows(clipboard_text))
        except ValueError as error:
            messagebox.showwarning('貼り付けエラー', str(error), parent=self)
            return
        if not new_data:
            return
        if self.entry_editor:
            self._save_edit(*self._editing_cell)
        items = self.tree.get_children()
        insert_index = len(items)
        if items and not any(self._row_values(items[-1])):
            insert_index -= 1
        inserted = [self._insert_row(insert_index + offset, row) for offset, row in enumerate(new_data)]
        self._push_undo({'type': 'paste', 'items': inserted})
        self.tree.selection_set(inserted)
        self.tree.focus(inserted[0])
        self.tree.see(inserted[0])
        self._update_pending_notice()

    def _push_undo(self, entry):
        self.redo_stack.clear()
        self.undo_stack.append(entry)
        if len(self.undo_stack) > self.max_undo_count:
            self.undo_stack.pop(0)

    def _undo(self):
        self._replay(self.undo_stack, self.redo_stack)

    def _redo(self):
        self._replay(self.redo_stack, self.undo_stack)

    def _replay(self, source, target):
        """変更前後の値と、OK時に自動確定する行の状態を対で保存する。"""
        if not source:
            return
        entry = source.pop()
        if entry['type'] in ('delete', 'cut'):
            for index, values, item_id in sorted(entry['rows'], key=lambda row: row[0]):
                self._insert_row(index, values, iid=item_id)
            target.append({'type': 'paste', 'items': [item for _, _, item in entry['rows']]})
        elif entry['type'] == 'paste':
            rows = [(self.tree.index(item), self._row_values(item), item) for item in entry['items']
                    if self.tree.exists(item)]
            target.append({'type': 'delete', 'rows': rows})
            self.tree.delete(*(item for _, _, item in rows))
        elif entry['type'] == 'rows':
            rows = [(item, self._row_values(item)) for item, _ in entry['rows'] if self.tree.exists(item)]
            inverse = {'type': 'rows', 'rows': rows}
            if 'automatic' in entry:
                affected = {item for item, _ in rows}
                inverse['automatic'] = self._confirm_on_ok.intersection(affected)
                self._confirm_on_ok.difference_update(affected)
                self._confirm_on_ok.update(entry['automatic'])
            target.append(inverse)
            for item, values in entry['rows']:
                if self.tree.exists(item):
                    self._set_row_values(item, values)
        self._update_pending_notice()
        self._refresh_cursor()

    # ---------- OK / キャンセル ----------
    def _collect_rows(self, *, for_save):
        rows = []
        for item in self.tree.get_children():
            row = self._row_values(item)
            if not any(row[:5]) and not row[RECEIVED_DAY]:
                continue
            if for_save:
                try:
                    row = validate(row)
                    if self.is_income and row[RECEIVED_DAY]:
                        last = calendar.monthrange(self.year, self.month)[1]
                        if int(row[RECEIVED_DAY]) > last:
                            raise ValueError(f"{self.month}月は{last}日までです。受取日を確認してください。")
                except ValueError as error:
                    field = RECEIVED_DAY if self.is_income and '受取日' in str(error) else (
                        POINTS if 'ポイント' in str(error) else AMOUNT)
                    self._select_cell(item, field)
                    self.tree.focus_set()
                    raise ValueError(f'{self.tree.index(item) + 1}行目：{error}') from None
                if item in self._confirm_on_ok:
                    row[STATUS] = ''
            rows.append(row)
        return rows

    def _on_ok(self):
        """定期支払いの確定と明細の編集内容をまとめて保存する。"""
        if self.read_only:
            self.destroy()
            return
        if self.entry_editor:
            self._save_edit(*self._editing_cell)
        try:
            rows = self._collect_rows(for_save=True)
            check_receipt_edit(self.parent_app.data_manager, self.dict_key, self._original_data, rows)
        except ValueError as error:
            messagebox.showwarning('入力エラー', str(error), parent=self)
            return
        manager = self.parent_app.data_manager
        if self._original_data != rows:
            if [normalize(row) for row in manager.get_transaction_data(self.dict_key)] != self._original_data:
                messagebox.showwarning('保存できません', '別の操作で明細が変更されています。開き直してください。', parent=self)
                return
            try:
                manager.apply_transaction_changes({self.dict_key: rows})
            except OSError as error:
                messagebox.showerror('保存エラー', str(error), parent=self)
                return
            self.parent_app._save_undo_state(
                'edit_detail', [(self.dict_key, copy.deepcopy(self._original_data) or None)])
            self.saved = True
            self.parent_app._show_month(self.parent_app.current_month)
        self.destroy()

    def _on_cancel(self):
        """未保存の変更があれば確認してから閉じる。"""
        if self.entry_editor:
            self._save_edit(*self._editing_cell)
        if self._collect_rows(for_save=False) != self._original_data and not messagebox.askyesno(
                '変更を破棄', '保存していない変更があります。破棄して閉じますか？',
                icon='warning', parent=self, default='no'):
            self.tree.focus_set()
            return 'break'
        self.destroy()
        return 'break'
