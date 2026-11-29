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
from models.clipboard import decode_detail_rows
from models.transactions import FIELD_COUNT, PENDING, RECEIVED_DAY, is_pending, normalize, validate
from ui.base_dialog import BaseDialog
from ui.cell_cursor import CellCursor
from ui.form_widgets import setup_form_styles, manage_payment_methods

# 明細の各項目（データ上の並び順）
PARTNER, AMOUNT, MEMO, POINTS, METHOD, STATUS, AUTO_ID = range(7)
EDITABLE_FIELDS = {PARTNER, AMOUNT, MEMO, POINTS, METHOD, RECEIVED_DAY}
COLUMN_WIDTHS = {PARTNER: 160, AMOUNT: 110, MEMO: 220, POINTS: 80, METHOD: 110,
                 STATUS: 70, AUTO_ID: 0, RECEIVED_DAY: 70}

KEY_HINT = ("Enter／F2／文字入力: 編集　Tab: 次の項目　Ctrl+Space: 入力候補　"
            "Ctrl+Enter: OK　Esc: 閉じる")
HINT = (KEY_HINT + "\n支出＝ポイント利用前の金額 − 利用ポイント（1pt＝1円）。赤字は未確定で集計対象外です。"
        "内容を確認したら「選択行を確定」を押してください。")
INCOME_HINT = (KEY_HINT + "\n受取日は任意（1〜31）。この月の収入合計は、"
               "メイン画面下の「今月の収入」に表示されます。")


class TransactionDialog(BaseDialog):
    """
    取引詳細を入力・編集するダイアログ。

    特定の日付・項目（または月の収入）の明細を表形式で入力・編集する。
    OKは入力内容を保存するだけで、未確定の状態は変えない。
    """

    def __init__(self, parent, parent_app, dict_key, col_name):
        """
        Args:
            parent: 親ウィンドウ
            parent_app: メインアプリケーションのインスタンス
            dict_key: データのキー(年-月-日-列インデックス)。日=0は月の収入
            col_name: 項目名(表示用)
        """
        self.parent_app = parent_app
        self.dict_key = dict_key
        self.col_name = col_name
        parsed = parent_app.data_manager._parse_key(dict_key)
        self.year, self.month = parsed[:2] if parsed else (None, None)
        self.is_income = bool(parsed) and parsed[2] == 0
        self.category = parent_app.data_manager.category_of_key(dict_key)
        self.entry_editor = None
        self._editing_cell = None
        self.current_field = RECEIVED_DAY if self.is_income else PARTNER
        self._original_data = [normalize(row) for row in
                               parent_app.data_manager.get_transaction_data(dict_key)]

        # 入力候補（Ctrl+Space）の状態
        self.autocomplete_candidates = []
        self.autocomplete_index = -1
        self.autocomplete_original_text = ""
        self._memo_candidates_cache = None

        # ダイアログ内の元に戻す
        self.undo_stack = []
        self.max_undo_count = 50

        super().__init__(parent, f"明細 - {col_name}",
                         DialogConfig.TRANSACTION_WIDTH,
                         DialogConfig.TRANSACTION_HEIGHT)
        self._create_widgets()
        self.show_ready(self.tree)
        self._focus_first_row()

    # ---------- 画面構築 ----------
    def _create_widgets(self):
        self.grid_rowconfigure(2, weight=1)
        self.grid_columnconfigure(0, weight=1)

        title = f"{self.col_name}" if self.is_income else f"{self.col_name} の明細"
        tk.Label(self, text=title, font=('Yu Gothic UI', 15, 'bold'),
                 bg='#f0f0f0').grid(row=0, column=0, pady=(10, 4), sticky="ew")
        self.pending_notice = tk.Label(self, text='', font=('Yu Gothic UI', 10),
                                       fg='#b91c1c', bg='#f0f0f0')
        self.pending_notice.grid(row=1, column=0, sticky='ew')

        tree_container = tk.Frame(self, bg='#f0f0f0')
        tree_container.grid(row=2, column=0, sticky="nsew", padx=10, pady=(4, 10))
        tree_container.grid_rowconfigure(0, weight=1)
        tree_container.grid_columnconfigure(0, weight=1)

        headings = ["支払先", "利用前金額(円)", "メモ", "ポイント", "支払方法", "状態", "自動登録ID", "受取日"]
        if self.is_income:
            headings[PARTNER], headings[AMOUNT], headings[METHOD] = "収入元", "金額(円)", "受取方法"
            self.display_fields = [RECEIVED_DAY, PARTNER, AMOUNT, MEMO, POINTS, METHOD, STATUS]
        else:
            self.display_fields = [PARTNER, AMOUNT, MEMO, POINTS, METHOD, STATUS]
        columns = [f"f{index}" for index in range(FIELD_COUNT)]
        self.tree = ttk.Treeview(tree_container, columns=columns,
                                 displaycolumns=[columns[i] for i in self.display_fields],
                                 show="headings", selectmode='extended')
        for index, column in enumerate(columns):
            self.tree.heading(column, text=headings[index])
            self.tree.column(column, anchor="center", width=COLUMN_WIDTHS[index], minwidth=50)
        self.tree.tag_configure('pending', foreground='red')
        self.tree.tag_configure('confirmed', foreground='black')
        self.tree.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(tree_container, orient=tk.VERTICAL, command=self.tree.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=lambda *a: (scrollbar.set(*a), self._refresh_cursor()))
        self.cell_cursor = CellCursor(self.tree, self._cursor_rects)

        # マウス
        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<MouseWheel>", self._on_mousewheel)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._refresh_cursor())

        # キーボード（編集していない時）
        self.tree.bind("<Control-c>", lambda e: self._copy_rows())
        self.tree.bind("<Control-x>", lambda e: self._cut_rows())
        self.tree.bind("<Control-v>", lambda e: self._paste_rows())
        self.tree.bind("<Control-z>", lambda e: self._undo())
        self.tree.bind("<Delete>", lambda e: self._delete_row())
        for key in ("<Return>", "<KP_Enter>", "<F2>", "<space>"):
            self.tree.bind(key, lambda e: self._edit_current() or 'break')
        self.tree.bind("<Left>", lambda e: self._move_field(-1))
        self.tree.bind("<Right>", lambda e: self._move_field(1))
        self.tree.bind("<Tab>", lambda e: self._move_field(1, wrap=True))
        self.tree.bind("<Shift-Tab>", lambda e: self._move_field(-1, wrap=True))
        self.tree.bind("<Key>", self._on_type_to_edit)
        self.bind("<Control-Return>", lambda e: self._on_ok() or 'break')
        self.bind("<Escape>", lambda e: self._on_cancel())
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)

        # ボタン
        setup_form_styles(self)
        button_frame = tk.Frame(self, bg='#f0f0f0')
        button_frame.grid(row=3, column=0, sticky="ew", pady=(6, 6), padx=10)
        ttk.Button(button_frame, text="行を追加", style='Secondary.Form.TButton',
                   command=self._add_row).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(button_frame, text="選択行を確定", style='Primary.Form.TButton',
                   command=lambda: self._set_status('')).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(button_frame, text='支払先の管理', style='Secondary.Form.TButton',
                   command=self._manage_partners).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(button_frame, text='支払方法の管理', style='Secondary.Form.TButton',
                   command=lambda: manage_payment_methods(self, self.parent_app.data_manager)).pack(side=tk.LEFT)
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
        self.context_menu.add_separator()
        self.context_menu.add_command(label="行を削除 (Delete)", command=self._delete_row)

        tk.Label(self, text=INCOME_HINT if self.is_income else HINT, font=('Yu Gothic UI', 9), fg='#555555', bg='#f0f0f0',
                 justify='left').grid(row=4, column=0, pady=(0, 10), padx=12, sticky='w')

        self._load_data()

    def _load_data(self):
        """既存の明細と、新規入力用の空行を表示する。"""
        self.tree.delete(*self.tree.get_children())
        for row in self._original_data:
            self._insert_row('end', row)
        self._insert_row('end', [""] * FIELD_COUNT)
        self._update_pending_notice()

    def _insert_row(self, index, values, iid=None):
        values = normalize(values)
        tags = ('pending' if is_pending(values) else 'confirmed',)
        if iid is None:
            return self.tree.insert('', index, values=values, tags=tags)
        return self.tree.insert('', index, iid=iid, values=values, tags=tags)

    def _row_values(self, item):
        return normalize(list(self.tree.item(item, 'values')))

    def _set_row_values(self, item, values):
        values = normalize(values)
        self.tree.item(item, values=values,
                       tags=('pending' if is_pending(values) else 'confirmed',))

    def _update_pending_notice(self):
        count = sum(is_pending(self._row_values(item)) for item in self.tree.get_children())
        self.pending_notice.configure(
            text=f'未確定の明細が{count}件あります（赤字・集計対象外）。確認後に行を選んで「選択行を確定」を押してください。'
            if count else '')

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
            self._select_cell(items[0], self.current_field)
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
        value = self._row_values(item_id)[field]
        self._reset_autocomplete()

        manager = self.parent_app.data_manager
        if field == METHOD:
            editor = ttk.Combobox(self.tree, font=('Yu Gothic UI', 11), state='readonly',
                                  values=list(dict.fromkeys([''] + manager.payment_methods + [value])))
            editor.set(value)
        elif field == PARTNER:
            editor = ttk.Combobox(self.tree, font=('Yu Gothic UI', 11),
                                  values=self._partner_choices(), height=15)
            editor.set(value)
        else:
            editor = tk.Entry(self.tree, font=('Yu Gothic UI', 11))
            editor.insert(0, value)
        self.entry_editor = editor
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
        editor.bind("<Control-space>", lambda e: self._handle_autocomplete(field))
        editor.bind("<Control-Return>", lambda e: (self._save_edit(*self._editing_cell), self._on_ok(), 'break')[-1])
        editor.bind("<Escape>", lambda e: (self._cancel_edit(), 'break')[-1])
        editor.bind("<FocusOut>", lambda e: self.after_idle(self._save_edit_if_left))
        editor.bind("<KeyRelease>", self._on_text_change)

    def _finish_edit(self, move=0):
        """Enterは編集を確定、Tab／Shift+Tabは確定して前後の項目の編集へ進む。"""
        if not self.entry_editor:
            return 'break'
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
            self._reset_autocomplete()
            values = self._row_values(item_id)
            if values[field] != new_value:
                self._push_undo({'type': 'rows', 'rows': [(item_id, values[:])]})
                values[field] = new_value
                # 支払先に紐づけた支払方法を、空欄の時だけ自動で入れる
                if field == PARTNER and not values[METHOD]:
                    values[METHOD] = self.parent_app.data_manager.default_method(new_value, self.category)
                self._set_row_values(item_id, values)
            # 最終行に入力があったら新しい空行を追加
            if item_id == self.tree.get_children()[-1] and any(values[:5]) or \
                    item_id == self.tree.get_children()[-1] and values[RECEIVED_DAY]:
                self._insert_row('end', [""] * FIELD_COUNT)
        except tk.TclError:
            # 行が削除された後などで編集先が無い場合は、編集内容を破棄する。
            pass
        self._refresh_cursor()

    def _cancel_edit(self):
        if self.entry_editor:
            try:
                self.entry_editor.destroy()
            except tk.TclError:
                pass
            self.entry_editor = None
        self._reset_autocomplete()
        self.tree.focus_set()
        self._refresh_cursor()

    # ---------- 入力候補（Ctrl+Space） ----------
    def _get_autocomplete_candidates(self, text, field):
        if not text:
            return []
        text_lower = text.lower()
        if field == PARTNER:
            manager = self.parent_app.data_manager
            source = list(dict.fromkeys(self._partner_choices() + manager.get_transaction_partners_list()))
        elif field == MEMO:
            source = self._get_memo_candidates()
        else:
            return []
        # 登録済みの支払先（リストの順）を先に、その他の履歴は後に出す
        return [value for value in source if value.lower().startswith(text_lower)]

    def _partner_choices(self):
        """プルダウンの候補: 分類に登録した支払先。未登録の分類はこの分類でよく使う支払先。"""
        manager = self.parent_app.data_manager
        choices = manager.partner_choices(self.category)
        if choices:
            return choices
        return [name for name, _ in manager.partner_history(self.category)[:30]]

    def _manage_partners(self):
        from ui.partner_dialog import PartnerListDialog
        if self.entry_editor:
            self._save_edit(*self._editing_cell)
        dialog = PartnerListDialog(self, self.parent_app, self.category)
        self.wait_window(dialog)
        if self.winfo_exists():
            self.grab_set()
            self.tree.focus_set()

    def _get_memo_candidates(self):
        if self._memo_candidates_cache is None:
            self._memo_candidates_cache = sorted({
                str(row[2]).strip() for rows in self.parent_app.data_manager.data.values()
                for row in rows if len(row) >= 3 and str(row[2]).strip()})
        return self._memo_candidates_cache

    def _handle_autocomplete(self, field):
        """入力中の文字で始まる過去の支払先・メモを順に表示する。"""
        if not self.entry_editor:
            return 'break'
        current_text = self.entry_editor.get()
        if self.autocomplete_index == -1 or current_text not in self.autocomplete_candidates:
            self.autocomplete_candidates = self._get_autocomplete_candidates(current_text, field)
            self.autocomplete_original_text = current_text
            self.autocomplete_index = -1
        if self.autocomplete_candidates:
            self.autocomplete_index = (self.autocomplete_index + 1) % len(self.autocomplete_candidates)
            self.entry_editor.delete(0, tk.END)
            self.entry_editor.insert(0, self.autocomplete_candidates[self.autocomplete_index])
        return 'break'

    def _reset_autocomplete(self):
        self.autocomplete_candidates = []
        self.autocomplete_index = -1
        self.autocomplete_original_text = ""

    def _on_text_change(self, event):
        if event.keysym not in ('space', 'Control_L', 'Control_R', 'Tab', 'Shift_L', 'Shift_R'):
            self._reset_autocomplete()

    # ---------- 状態・行操作 ----------
    def _set_status(self, status):
        """選択行を確定（空欄）または未確定にする。保存はOK時。"""
        if self.entry_editor:
            self._save_edit(*self._editing_cell)
        changes = []
        for item in self.tree.selection():
            values = self._row_values(item)
            if not any(values[:5]) or values[STATUS] == status:
                continue
            changes.append((item, values[:]))
            values[STATUS] = status
            self._set_row_values(item, values)
        if changes:
            self._push_undo({'type': 'rows', 'rows': changes})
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
        selected = self.tree.selection()
        if not selected:
            return
        items = self.tree.get_children()
        removed = [(self.tree.index(item), self._row_values(item), item) for item in selected]
        self._push_undo({'type': action, 'rows': removed})
        next_index = min(index for index, _, _ in removed)
        self.tree.delete(*selected)
        remaining = self.tree.get_children()
        if not remaining:
            self._insert_row('end', [""] * FIELD_COUNT)
            remaining = self.tree.get_children()
        self._select_cell(remaining[min(next_index, len(remaining) - 1)], self.current_field)
        self._update_pending_notice()

    def _delete_row(self):
        """選択された行を削除する（Ctrl+Zで戻せる）"""
        self._remove_selected('delete')

    def _cut_rows(self):
        if self.tree.selection():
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
        try:
            clipboard_text = self.clipboard_get()
        except tk.TclError:
            return
        try:
            new_data = decode_detail_rows(clipboard_text)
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
        self._update_pending_notice()

    def _push_undo(self, entry):
        self.undo_stack.append(entry)
        if len(self.undo_stack) > self.max_undo_count:
            self.undo_stack.pop(0)

    def _undo(self):
        """ダイアログ内の最後の操作を元に戻す (Ctrl+Z)"""
        if not self.undo_stack:
            return
        entry = self.undo_stack.pop()
        if entry['type'] in ('delete', 'cut'):
            for index, values, item_id in sorted(entry['rows'], key=lambda row: row[0]):
                self._insert_row(index, values, iid=item_id)
        elif entry['type'] == 'paste':
            for item in entry['items']:
                if self.tree.exists(item):
                    self.tree.delete(item)
        elif entry['type'] == 'rows':
            for item, values in entry['rows']:
                if self.tree.exists(item):
                    self._set_row_values(item, values)
        self._update_pending_notice()
        self._refresh_cursor()

    # ---------- OK / キャンセル ----------
    def _collect_rows(self, strict):
        rows = []
        for item in self.tree.get_children():
            row = self._row_values(item)
            if not any(row[:5]) and not row[RECEIVED_DAY]:
                continue
            rows.append(validate(row) if strict else row)
        return rows

    def _validate_received_days(self, rows):
        if not self.is_income or self.year is None:
            return
        days = calendar.monthrange(self.year, self.month)[1]
        for row in rows:
            if row[RECEIVED_DAY] and int(row[RECEIVED_DAY]) > days:
                raise ValueError(f"{self.month}月は{days}日までです。受取日を確認してください。")

    def _on_ok(self):
        """入力内容を保存する。未確定・確定の状態はそのまま保つ。"""
        if self.entry_editor:
            self._save_edit(*self._editing_cell)
        try:
            rows = self._collect_rows(strict=True)
            self._validate_received_days(rows)
        except ValueError as error:
            messagebox.showwarning('入力エラー', str(error), parent=self)
            return
        manager = self.parent_app.data_manager
        if self._original_data != rows:
            try:
                manager.apply_transaction_changes({self.dict_key: rows}, remember_partners=True)
            except OSError as error:
                messagebox.showerror('保存エラー', str(error), parent=self)
                return
            self.parent_app._save_undo_state(
                'edit_detail', [(self.dict_key, copy.deepcopy(self._original_data) or None)])
        self.parent_app._show_month(self.parent_app.current_month)
        self.destroy()

    def _on_cancel(self):
        """未保存の変更があれば確認してから閉じる。"""
        if self.entry_editor:
            self._save_edit(*self._editing_cell)
        if self._collect_rows(strict=False) != self._original_data and not messagebox.askyesno(
                '変更を破棄', '保存していない変更があります。破棄して閉じますか？',
                icon='warning', parent=self):
            self.tree.focus_set()
            return 'break'
        self.destroy()
        return 'break'
