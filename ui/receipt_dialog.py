"""レシートOCR: レシート1枚を1件の明細（店名・合計金額）として登録し、品目はメモに入れる。

品名はレシートの表記（ﾌﾞﾀﾆｸ 450g 111ｴﾝ など）を整えて表示する。品名を直すと
学習辞書に覚え、次回から同じ品名は自動で置き換わる。
"""
import copy
import datetime
import queue
import threading
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from PIL import Image, ImageOps, ImageTk

from config import DefaultColumns, parse_integer
from models.transactions import validate
from ui.base_dialog import BaseDialog
from ui.form_widgets import scrollable_form, polish_form, PaymentMethodPicker
from utils.receipt_parser import recognize_products
from utils.receipt_text import (clean_item_name, detect_date, detect_store, detect_total, is_discount_line,
                                item_key, memo_from_items)

DEFAULT_CATEGORY = '食料品'


class ReceiptDialog(BaseDialog):
    def __init__(self, parent, app):
        super().__init__(parent, 'レシートOCR', 980, 720)
        self.app = app
        self.manager = app.data_manager
        self.body, self.footer = scrollable_form(self, split_image=True)
        self.geometry(f'{min(1400, self.winfo_screenwidth() - 80)}x{min(850, self.winfo_screenheight() - 100)}')
        self.results = queue.Queue()
        self.items = []          # [{'raw', 'name', 'amount', 'use', 'bounds'}]
        self.source_image = None
        self.ocr_result = None
        self.memo_edited = False
        self.columns = DefaultColumns.ITEMS + self.manager.custom_columns

        # 左: 元画像
        ttk.Label(self.image_panel, text='元画像（品目を選ぶと該当行を囲みます）').pack(anchor='w', padx=8, pady=8)
        self.image_canvas = tk.Canvas(self.image_panel, highlightthickness=0, bg='#e2e8f0')
        image_scroll = ttk.Scrollbar(self.image_panel, orient='vertical', command=self.image_canvas.yview)
        image_scroll.pack(side='right', fill='y')
        self.image_canvas.pack(fill='both', expand=True, padx=4)
        self.image_canvas.configure(yscrollcommand=image_scroll.set)
        self.image_canvas.bind('<Configure>', lambda event: self.render_image())

        # 右: 読み込み
        bar = ttk.Frame(self.body)
        bar.pack(fill='x', padx=12, pady=10)
        self.load_button = ttk.Button(bar, text='レシート画像を読み込む', command=self.load_image)
        self.load_button.pack(side='left')
        self.status = ttk.Label(bar, text='レシート1枚を1件の明細（店・合計）として登録します。品目はメモに入ります。',
                                wraplength=520)
        self.status.pack(side='left', padx=12)

        # 登録する明細
        form = ttk.LabelFrame(self.body, text='登録する明細', padding=10)
        form.pack(fill='x', padx=12)
        for column in range(4):
            form.columnconfigure(column, weight=1, uniform='fields')
        self.fields = {}
        layout = (('date', '日付（購入日）', 0, 0), ('partner', '支払先（店）', 0, 1), ('category', '分類', 0, 2),
                  ('method', '支払方法', 0, 3), ('amount', '合計金額（円）', 2, 0), ('points', '利用ポイント', 2, 1))
        for key, title, row, column in layout:
            ttk.Label(form, text=title).grid(row=row, column=column, sticky='w', padx=4)
            if key == 'method':
                widget = PaymentMethodPicker(form, self.manager)
            elif key == 'category':
                widget = ttk.Combobox(form, state='readonly', values=self.columns[1:])
                widget.bind('<<ComboboxSelected>>', lambda e: self._category_changed())
            elif key == 'partner':
                widget = ttk.Combobox(form)
                widget.bind('<<ComboboxSelected>>', lambda e: self._partner_changed())
                widget.bind('<FocusOut>', lambda e: self._partner_changed(only_if_empty=True))
            else:
                widget = ttk.Entry(form)
            widget.grid(row=row + 1, column=column, sticky='ew', padx=4, pady=(2, 8))
            self.fields[key] = widget
        self.total_note = ttk.Label(form, text='', foreground='#b45309')
        self.total_note.grid(row=3, column=2, columnspan=2, sticky='w', padx=4)
        ttk.Label(form, text='メモ（品目）').grid(row=4, column=0, sticky='w', padx=4)
        self.memo = ttk.Entry(form)
        self.memo.grid(row=5, column=0, columnspan=4, sticky='ew', padx=4, pady=(2, 4))
        self.memo.bind('<Key>', lambda e: setattr(self, 'memo_edited', True))
        self.fields['amount'].bind('<KeyRelease>', lambda e: self._check_total())
        self.learned = False
        self._set('date', datetime.date.today().isoformat())
        self._set('points', '0')
        self.fields['category'].set(DEFAULT_CATEGORY if DEFAULT_CATEGORY in self.columns else self.columns[1])
        self._category_changed()

        # 品目
        items = ttk.LabelFrame(self.body, text='品目（ダブルクリックで品名を修正・次回から自動で置き換え／'
                                                'Spaceでメモに入れる・外すを切替）', padding=6)
        items.pack(fill='both', expand=True, padx=12, pady=10)
        items.columnconfigure(0, weight=1)
        items.rowconfigure(0, weight=1)
        self.item_tree = ttk.Treeview(items, columns=('use', 'name', 'amount', 'raw'), show='headings',
                                      height=10, selectmode='extended')
        for key, title, width in (('use', 'メモ', 50), ('name', '品名', 220), ('amount', '金額', 80),
                                  ('raw', 'レシートの表記', 260)):
            self.item_tree.heading(key, text=title)
            self.item_tree.column(key, width=width, anchor='center' if key in ('use', 'amount') else 'w')
        self.item_tree.tag_configure('off', foreground='#94a3b8')
        self.item_tree.grid(row=0, column=0, sticky='nsew')
        scroll = ttk.Scrollbar(items, orient='vertical', command=self.item_tree.yview)
        scroll.grid(row=0, column=1, sticky='ns')
        self.item_tree.configure(yscrollcommand=scroll.set)
        self.item_tree.bind('<Double-1>', self._edit_item_name)
        self.item_tree.bind('<space>', lambda e: self._toggle_items() or 'break')
        self.item_tree.bind('<<TreeviewSelect>>', lambda e: self._show_selected_item())
        tools = ttk.Frame(items)
        tools.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(6, 0))
        ttk.Button(tools, text='メモに入れる・外す', command=self._toggle_items).pack(side='left')
        ttk.Button(tools, text='品目からメモを作り直す', command=lambda: self._update_memo(force=True)).pack(side='left', padx=6)
        ttk.Button(tools, text='認識した全文を表示', command=self.show_raw).pack(side='right')

        ttk.Button(self.footer, text='キャンセル', command=self.destroy).pack(side='right', padx=6)
        self.save_button = ttk.Button(self.footer, text='明細を登録', command=self.save)
        self.save_button.pack(side='right', padx=6)
        polish_form(self)
        self.show_ready()

    # ---------- 入力欄 ----------
    def _set(self, key, value):
        widget = self.fields[key]
        if isinstance(widget, (ttk.Combobox, PaymentMethodPicker)):
            widget.set(value)
        else:
            widget.delete(0, 'end')
            widget.insert(0, value)

    def _category_changed(self):
        category = self.fields['category'].get()
        self.fields['partner']['values'] = self.manager.partner_choices(category) or [
            name for name, _ in self.manager.partner_history(category)[:30]]

    def _partner_changed(self, only_if_empty=False):
        """支払先に紐づけた分類・支払方法を入れる。"""
        partner = self.fields['partner'].get().strip()
        if not partner:
            return
        category = self.manager.category_for_partner(partner)
        if category and category in self.columns and not only_if_empty:
            self.fields['category'].set(category)
            self._category_changed()
        method = self.manager.default_method(partner, self.fields['category'].get())
        if method and (not only_if_empty or not self.fields['method'].get()):
            self.fields['method'].set(method)

    # ---------- OCR ----------
    def load_image(self):
        path = filedialog.askopenfilename(parent=self, filetypes=[('画像', '*.png *.jpg *.jpeg *.bmp *.tif *.tiff')])
        if not path:
            return
        try:
            with Image.open(path) as image:
                self.source_image = ImageOps.exif_transpose(image).copy()
            self.render_image()
        except (OSError, Image.DecompressionBombError) as error:
            messagebox.showerror('画像エラー', str(error), parent=self)
            return
        self.load_button.configure(state='disabled')
        self.item_tree.delete(*self.item_tree.get_children())
        self.items, self.ocr_result = [], None
        self.status.configure(text='文字認識中…（数十秒かかることがあります）')

        def work():
            try:
                self.results.put((True, recognize_products(path)))
            except Exception as error:
                self.results.put((False, str(error)))
        threading.Thread(target=work, daemon=True).start()
        self.after(100, self.poll)

    def poll(self):
        if not self.winfo_exists():
            return
        try:
            success, result = self.results.get_nowait()
        except queue.Empty:
            self.after(100, self.poll)
            return
        self.load_button.configure(state='normal')
        if not success:
            self.status.configure(text='文字認識に失敗しました。')
            messagebox.showerror('OCRエラー', result, parent=self)
            return
        self.apply_result(result)

    def apply_result(self, result):
        """OCR結果から品目・合計・日付・店名を入れる。"""
        self.ocr_result = result
        aliases = self.manager.item_aliases
        self.items = [{'raw': item['raw'] or item['name'], 'name': clean_item_name(item['name'], aliases),
                       'amount': item['amount'], 'use': not is_discount_line(item['name']),
                       'bounds': item.get('bounds')}
                      for item in result['items']]
        lines = result.get('raw', []) + result.get('other', [])
        known = [name for names in self.manager.partner_lists.values() for name in (e['name'] for e in names)]
        store = detect_store(result.get('raw', []), known)
        if store:
            self._set('partner', store)
            self._partner_changed()
        date = detect_date(lines)
        if date:
            self._set('date', date.isoformat())
        total = detect_total(lines)
        item_sum = sum(item['amount'] or 0 for item in self.items if item['use'])
        self._set('amount', str(total if total is not None else item_sum))
        self.memo_edited = False
        self._refresh_items()
        found = '・'.join(label for label, value in (('店名', store), ('日付', date), ('合計', total)) if value)
        self.status.configure(text=f'品目{len(self.items)}件を読み取りました。'
                                   + (f'{found}を自動で入れました。' if found else '')
                                   + '内容を確認して「明細を登録」を押してください。')

    # ---------- 品目 ----------
    def _refresh_items(self):
        self.item_tree.delete(*self.item_tree.get_children())
        for index, item in enumerate(self.items):
            self.item_tree.insert('', 'end', iid=str(index), tags=() if item['use'] else ('off',), values=(
                '✓' if item['use'] else '', item['name'],
                '' if item['amount'] is None else f"{item['amount']:,}", item['raw']))
        self._update_memo()
        self._check_total()

    def _update_memo(self, force=False):
        if self.memo_edited and not force:
            return
        self.memo.delete(0, 'end')
        self.memo.insert(0, memo_from_items([item['name'] for item in self.items if item['use']]))
        self.memo_edited = False

    def _check_total(self):
        try:
            total = parse_integer(self.fields['amount'].get())
        except ValueError:
            total = None
        item_sum = sum(item['amount'] or 0 for item in self.items if item['use'])
        if self.items and total is not None and item_sum != total:
            self.total_note.configure(text=f'品目の合計 {item_sum:,}円（割引・税・読み取り違いの可能性）')
        else:
            self.total_note.configure(text='')

    def _toggle_items(self):
        for iid in self.item_tree.selection():
            self.items[int(iid)]['use'] = not self.items[int(iid)]['use']
        selected = self.item_tree.selection()
        self._refresh_items()
        self.item_tree.selection_set(selected)

    def _edit_item_name(self, event):
        iid = self.item_tree.identify_row(event.y)
        if not iid:
            return
        item = self.items[int(iid)]
        bbox = self.item_tree.bbox(iid, 'name')
        if not bbox:
            return
        editor = ttk.Entry(self.item_tree)
        editor.insert(0, item['name'])
        editor.select_range(0, 'end')
        x, y, width, height = bbox
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        def finish(save):
            if not editor.winfo_exists():
                return
            value = editor.get().strip()
            editor.destroy()
            if save and value and value != item['name']:
                # 同じ表記の品目すべてに反映し、次回のために覚える
                key = item_key(item['raw'])
                for other in self.items:
                    if item_key(other['raw']) == key:
                        other['name'] = value
                self.manager.learn_item_alias(item['raw'], value)
                self.learned = True
                self._refresh_items()
        editor.bind('<Return>', lambda e: finish(True))
        editor.bind('<FocusOut>', lambda e: finish(True))
        editor.bind('<Escape>', lambda e: (finish(False), 'break')[-1])

    def _show_selected_item(self):
        selected = self.item_tree.selection()
        if len(selected) == 1:
            self.render_image(self.items[int(selected[0])])

    # ---------- 画像 ----------
    def render_image(self, selected=None):
        if self.source_image is None:
            return
        width = max(180, self.image_canvas.winfo_width() - 10)
        scale = width / self.source_image.width
        image = self.source_image.resize((width, max(1, round(self.source_image.height * scale))))
        self.full_preview_image = ImageTk.PhotoImage(image)
        self.image_canvas.delete('all')
        self.image_canvas.create_image(0, 0, anchor='nw', image=self.full_preview_image)
        self.image_canvas.configure(scrollregion=(0, 0, image.width, image.height))
        if selected and selected.get('bounds') and self.ocr_result:
            bounds = selected['bounds']
            ratio = self.source_image.height / self.ocr_result['height'] * scale
            top, height = bounds['y'] * ratio, bounds['height'] * ratio
            self.image_canvas.create_rectangle(1, top, width - 1, top + height, outline='#2563eb', width=3)
            self.image_canvas.yview_moveto(max(0, (top - 50) / image.height))

    def show_raw(self):
        if not self.ocr_result:
            return
        window = BaseDialog(self, '認識全文（商品以外の行を含む）', 900, 500)
        text = tk.Text(window, width=90, height=25)
        text.pack(fill='both', expand=True)
        text.insert('end', '\n'.join(self.ocr_result['raw']) + '\n\nその他の行:\n' + '\n'.join(self.ocr_result['other']))
        text.configure(state='disabled')
        window.show_ready(modal=False)

    # ---------- 登録 ----------
    def save(self):
        values = {key: widget.get().strip() for key, widget in self.fields.items()}
        try:
            day = datetime.date.fromisoformat(values['date'])
            if not values['partner']:
                raise ValueError('支払先（店名）を入力してください。')
            if not values['amount']:
                raise ValueError('合計金額を入力してください。')
            if not values['category']:
                raise ValueError('分類を選んでください。')
            row = validate([values['partner'], values['amount'], self.memo.get().strip(),
                            values['points'] or '0', values['method']])
        except ValueError as error:
            messagebox.showwarning('入力エラー', str(error), parent=self)
            return
        column = self.columns.index(values['category'])
        key = f'{day.year}-{day.month}-{day.day}-{column}'
        try:
            previous = self.manager.apply_transaction_changes(
                {key: copy.deepcopy(self.manager.get_transaction_data(key)) + [row]}, remember_partners=True)
            if self.learned:
                self.manager.save_settings()  # 直した品名（学習辞書）
        except OSError as error:
            messagebox.showerror('保存エラー', f'保存できませんでした。\n{error}', parent=self)
            return
        self.app._save_undo_state('paste', previous)
        self.app._show_month(self.app.current_month)
        self.destroy()
