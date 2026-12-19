"""レシートOCR: 店名・合計で一括登録するか、品目を分類別に分けて登録する。

品名はレシートの表記（ﾌﾞﾀﾆｸ 450g 111ｴﾝ など）を整えて表示する。品名を直すと
学習辞書に覚え、次回から同じ品名は自動で置き換わる。
"""
import datetime
import queue
import threading
import tkinter as tk
from itertools import chain
from tkinter import ttk, messagebox, filedialog

from PIL import Image, ImageOps, ImageTk

from config import DefaultColumns, parse_integer
from models.master_data import name_key
from models.receipts import item_categories, receipt_rows, split_receipt
from ui.autocomplete import Autocomplete
from ui.base_dialog import BaseDialog
from ui.form_widgets import scrollable_form, PaymentMethodPicker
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
        self.minsize(min(620, self.winfo_screenwidth() - 60), min(460, self.winfo_screenheight() - 100))
        self.results = queue.Queue()
        self.items = []
        self.split = tk.BooleanVar(self)
        self.adjust = tk.BooleanVar(self)
        self.item_history = None
        self._partner_history = {}
        self._all_partners = None
        self._filling = False
        self.item_editor = None
        self.source_image = None
        self.loading_image = None
        self._rendered_image = None
        self.ocr_result = None
        self.columns = DefaultColumns.ITEMS + self.manager.custom_columns

        # 左: 元画像
        ttk.Label(self.image_panel, text='元画像　品目を選ぶと該当行を表示').pack(anchor='w', padx=8, pady=8)
        self.image_canvas = tk.Canvas(self.image_panel, highlightthickness=0, bg='#e2e8f0')
        image_scroll = ttk.Scrollbar(self.image_panel, orient='vertical', command=self.image_canvas.yview)
        image_scroll.pack(side='right', fill='y')
        self.image_canvas.pack(fill='both', expand=True, padx=4)
        self.image_canvas.configure(yscrollcommand=image_scroll.set)
        self.image_canvas.bind('<Configure>', lambda event: self.render_image())
        self.image_canvas.bind('<MouseWheel>', self._scroll_image)
        self.drop_enabled = self._enable_drop()
        self.image_button = ttk.Button(self.footer, text='画像を隠す', command=self._toggle_image,
                                       style='Small.Form.TButton')
        self.image_button.pack(side='left')
        if self.winfo_screenwidth() < 1000:
            self._toggle_image()

        # 右: 読み込み
        bar = ttk.Frame(self.body)
        bar.pack(fill='x', padx=12, pady=10)
        self.load_button = ttk.Button(bar, text='画像を読み込む…', command=self.load_image,
                                      style='Primary.Form.TButton')
        self.load_button.pack(side='left')
        hint = '画像欄へのドロップもできます。' if self.drop_enabled else 'レシートの写真を選んでください。'
        self.status = ttk.Label(bar, text=hint, wraplength=280)
        self.status.pack(side='left', fill='x', expand=True, padx=12)
        self.status.bind('<Configure>', lambda e: self.status.configure(wraplength=max(100, e.width - 5)))

        # 登録する明細
        form = ttk.LabelFrame(self.body, text='登録する明細', padding=10)
        form.pack(fill='x', padx=12)
        for column in range(2):
            form.columnconfigure(column, weight=1, uniform='fields')
        self.fields = {}
        self.labels = {}
        layout = (('date', '購入日（YYYY-MM-DD）', 0, 0), ('partner', '支払先（店）', 0, 1),
                  ('category', '分類', 2, 0), ('method', '支払方法', 2, 1),
                  ('amount', '合計金額（ポイント利用前）', 4, 0), ('points', '利用ポイント', 4, 1))
        for key, title, row, column in layout:
            self.labels[key] = ttk.Label(form, text=title)
            self.labels[key].grid(row=row, column=column, sticky='w', padx=4)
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
        self.total_note = ttk.Label(form, text='', wraplength=350)
        self.total_note.grid(row=6, column=0, columnspan=2, sticky='ew', padx=4, pady=(0, 6))
        self.memo_label = ttk.Label(form, text='メモ（品目）')
        self.memo_label.grid(row=7, column=0, columnspan=2, sticky='w', padx=4)
        self.memo = ttk.Entry(form)
        self.memo.grid(row=8, column=0, columnspan=2, sticky='ew', padx=4, pady=(2, 4))
        self.memo.bind('<KeyRelease>', self._memo_updated)
        for sequence in ('<<Paste>>', '<<Cut>>'):
            self.memo.bind(sequence, lambda event: self.after_idle(self._memo_updated))
        self.amount_var = tk.StringVar(self)
        self.points_var = tk.StringVar(self)
        for key, variable in (('amount', self.amount_var), ('points', self.points_var)):
            self.fields[key].configure(textvariable=variable)
            variable.trace_add('write', lambda *_: self._check_total() if not self._filling else None)
        self.partner_autocomplete = Autocomplete(
            self.fields['partner'], self._partner_candidates,
            bind_keys=True, on_accept=lambda value: self._partner_changed())
        # 品目
        items = ttk.LabelFrame(self.body, text='品目　ダブルクリックで品名・金額・分類を修正', padding=6)
        items.pack(fill='both', expand=True, padx=12, pady=10)
        items.columnconfigure(0, weight=1)
        items.rowconfigure(1, weight=1)
        options = ttk.Frame(items)
        options.grid(row=0, column=0, columnspan=2, sticky='ew', pady=(0, 5))
        ttk.Checkbutton(options, text='品目別に分割', variable=self.split, command=self._switch_mode).pack(side='left')
        self.split_options = ttk.Frame(options)
        ttk.Label(self.split_options, text='選択行の分類').grid(row=0, column=0, sticky='w', padx=(8, 4))
        self.item_category = ttk.Combobox(self.split_options, width=14, state='disabled',
                                          values=['（上の分類）'] + self.columns[1:])
        self.item_category.grid(row=0, column=1, sticky='w')
        self.item_category.bind('<<ComboboxSelected>>', self._assign_category)
        ttk.Checkbutton(self.split_options, text='差額（税・値引き等）を按分', variable=self.adjust,
                        command=self._check_total).grid(row=1, column=0, columnspan=2, sticky='w', padx=8)
        self.item_tree = ttk.Treeview(items, columns=('use', 'name', 'amount', 'category', 'raw'), show='headings',
                                      height=10, selectmode='extended')
        for key, title, width in (('use', 'メモ', 50), ('name', '品名', 185), ('amount', '金額', 86),
                                  ('category', '分類', 120), ('raw', 'レシートの表記', 200)):
            self.item_tree.heading(key, text=title)
            self.item_tree.column(key, width=width, minwidth=min(width, 100), stretch=key not in ('use', 'amount'),
                                  anchor='center' if key in ('use', 'amount') else 'w')
        self.item_tree.configure(displaycolumns=('use', 'name', 'amount', 'raw'))
        self.item_tree.tag_configure('off', foreground='#94a3b8')
        self.item_tree.tag_configure('check', foreground='#92400e', background='#fef3c7')
        self.item_tree.grid(row=1, column=0, sticky='nsew')
        scroll = ttk.Scrollbar(items, orient='vertical', command=self.item_tree.yview)
        scroll.grid(row=1, column=1, sticky='ns')
        horizontal = ttk.Scrollbar(items, orient='horizontal', command=self.item_tree.xview)
        horizontal.grid(row=2, column=0, sticky='ew')
        self.item_tree.configure(yscrollcommand=scroll.set, xscrollcommand=horizontal.set)
        self.item_tree.bind('<Button-1>', self._click_item)
        self.item_tree.bind('<Double-1>', self._edit_item)
        self.item_tree.bind('<space>', lambda e: self._toggle_items() or 'break')
        self.item_tree.bind('<<TreeviewSelect>>', lambda e: self._show_selected_item())
        tools = ttk.Frame(items)
        tools.grid(row=3, column=0, columnspan=2, sticky='ew', pady=(6, 0))
        ttk.Button(tools, text='品目計を反映', style='Small.Form.TButton', command=self._use_item_total).pack(side='left')
        self.rebuild_memo = ttk.Button(tools, text='メモ再作成', style='Small.Form.TButton',
                                       command=lambda: self._update_memo(force=True))
        self.rebuild_memo.pack(side='left', padx=6)
        ttk.Button(tools, text='認識全文', style='Small.Form.TButton', command=self.show_raw).pack(side='right')
        self.preview = ttk.Label(items, wraplength=380, justify='left')
        self.preview.grid(row=4, column=0, columnspan=2, sticky='ew', pady=(4, 0))
        self.preview.bind('<Configure>', lambda e: self.preview.configure(wraplength=max(100, e.width - 6)))
        self._reset_fields()

        ttk.Button(self.footer, text='キャンセル', command=self.cancel).pack(side='right', padx=6)
        self.next_button = ttk.Button(self.footer, text='登録して次へ', command=lambda: self.save(next_receipt=True))
        self.next_button.pack(side='right', padx=6)
        self.save_button = ttk.Button(self.footer, text='明細を登録', command=self.save,
                                      style='Primary.Form.TButton')
        self.save_button.pack(side='right', padx=6)
        self.bind('<Control-Return>', lambda e: self.save_button.invoke())
        self.bind('<Escape>', lambda e: self.cancel() or 'break')
        self.protocol('WM_DELETE_WINDOW', self.cancel)
        self.show_ready(self.load_button)

    # ---------- 入力欄 ----------
    def _reset_fields(self):
        self.learned = False
        self.pending_aliases = {}
        self.estimated_amount = None
        self.adjust.set(False)
        self.manual_memo = None
        self.split_memo = None
        self._filling = True
        try:
            self._set('date', datetime.date.today().isoformat())
            self._set('points', '0')
            self._set('partner', '')
            self._set('method', '')
            self._set('amount', '')
            self._set('category', DEFAULT_CATEGORY if DEFAULT_CATEGORY in self.columns else self.columns[1])
            self._category_changed()
        finally:
            self._filling = False
        self.memo.delete(0, 'end')
        self.memo_edited = False
        self.total_note.configure(text='')
        self.preview.configure(text='')
        self._highlight_missing()
        self.baseline = self._fingerprint()

    def _highlight_missing(self, missing=()):
        for key in ('date', 'partner', 'amount'):
            self.labels[key].configure(foreground='#b45309' if key in missing else '#334155')

    def _fingerprint(self):
        return (tuple(field.get() for field in self.fields.values()), self.memo.get(),
                self.split.get(), self.adjust.get(),
                tuple((i['name'], i['amount'], i['use'], i.get('category'), i.get('check')) for i in self.items))

    def _unchanged(self):
        return self._fingerprint() == self.baseline

    def _confirm_discard(self):
        return (self._unchanged() or
                messagebox.askyesno('未登録の変更', '編集中の内容を破棄しますか？', parent=self, default='no'))

    def cancel(self):
        if self.item_editor and not self.item_editor(True):
            return
        if self._confirm_discard():
            self.destroy()

    def _set(self, key, value):
        widget = self.fields[key]
        if key in ('amount', 'points'):
            variable = self.amount_var if key == 'amount' else self.points_var
            variable.set(value)
        elif isinstance(widget, (ttk.Combobox, PaymentMethodPicker)):
            widget.set(value)
        else:
            widget.delete(0, 'end')
            widget.insert(0, value)

    def _partner_candidates(self):
        # 登録が完了するまでは明細が変わらないため、入力のたびに全期間を調べない。
        if self._all_partners is None:
            self._all_partners = self.manager.get_transaction_partners_list()
        return chain(self.fields['partner']['values'], self._all_partners)

    def _category_changed(self):
        category = self.fields['category'].get()
        choices = self.manager.partner_choices(category)
        if not choices:
            if category not in self._partner_history:
                self._partner_history[category] = [name for name, _ in self.manager.partner_history(category)[:30]]
            choices = self._partner_history[category]
        self.fields['partner']['values'] = choices
        if not self._filling and self.split.get() and self.items:
            for index, item in enumerate(self.items):
                if not item.get('category'):
                    self.item_tree.set(str(index), 'category', category)
            self._check_total()

    def _partner_changed(self, only_if_empty=False):
        """支払先に紐づけた分類・支払方法を入れる。"""
        partner = self.fields['partner'].get().strip()
        if not partner or (only_if_empty and self.fields['method'].get()):
            return
        category = self.manager.category_for_partner(partner) if not only_if_empty else None
        if category in self.columns[1:] and category != self.fields['category'].get():
            self.fields['category'].set(category)
            self._category_changed()
        method = self.manager.default_method(partner, self.fields['category'].get())
        if method:
            self.fields['method'].set(method)

    # ---------- OCR ----------
    def _toggle_image(self):
        panes = self.image_panel.master
        if str(self.image_panel) in panes.panes():
            panes.forget(self.image_panel)
            self.image_button.configure(text='画像を表示')
        else:
            panes.insert(0, self.image_panel, weight=1)
            self.image_button.configure(text='画像を隠す')

    def _scroll_image(self, event):
        self.image_canvas.yview_scroll(-int(event.delta / 120), 'units')
        return 'break'

    def _enable_drop(self):
        """TkDNDが使用できる環境では画像欄にファイルをドロップできる。"""
        try:
            from tkinterdnd2 import DND_FILES, TkinterDnD
            TkinterDnD._require(self)
            self.image_canvas.drop_target_register(DND_FILES)
            self.image_canvas.dnd_bind('<<Drop>>', self._drop_file)
        except (ImportError, RuntimeError, AttributeError, OSError, tk.TclError):
            return False
        return True

    def _drop_file(self, event):
        paths = self.tk.splitlist(event.data)
        if self.loading_image is not None:
            return 'refuse_drop'
        if len(paths) != 1 or not paths[0].lower().endswith(('.png', '.jpg', '.jpeg', '.bmp', '.tif', '.tiff')):
            self.status.configure(text='画像ファイルを1枚ずつドロップしてください。')
            return 'refuse_drop'
        self.schedule(0, self.load_image, paths[0])
        return 'copy'

    def load_image(self, path=None):
        if str(self.load_button.cget('state')) == 'disabled':
            return
        if self.item_editor and not self.item_editor(True):
            return
        if not path:
            path = filedialog.askopenfilename(parent=self, filetypes=[('画像', '*.png *.jpg *.jpeg *.bmp *.tif *.tiff')])
            if not path:
                return
        try:
            with Image.open(path) as image:
                self.loading_image = ImageOps.exif_transpose(image)
        except (OSError, Image.DecompressionBombError) as error:
            messagebox.showerror('画像エラー', str(error), parent=self)
            return
        # 編集中は認識が成功するまで元画像と入力内容を維持する。
        if self._unchanged():
            self.items, self.ocr_result = [], None
            self.item_tree.delete(*self.item_tree.get_children())
            self._reset_fields()
            self.source_image = self.loading_image
            self.image_canvas.yview_moveto(0)
            self.render_image()
        self.load_button.configure(state='disabled')
        self.save_button.configure(state='disabled')
        self.next_button.configure(state='disabled')
        self.status.configure(text='文字認識中…（数十秒かかることがあります）')

        def work():
            try:
                self.results.put((True, recognize_products(path)))
            except Exception as error:
                self.results.put((False, str(error)))
        threading.Thread(target=work, daemon=True).start()
        self.schedule(100, self.poll)

    def poll(self):
        if not self.winfo_exists():
            return
        try:
            success, result = self.results.get_nowait()
        except queue.Empty:
            self.schedule(100, self.poll)
            return
        self.load_button.configure(state='normal')
        self.save_button.configure(state='normal')
        self.next_button.configure(state='normal')
        image, self.loading_image = self.loading_image, None
        if not success:
            self.status.configure(text='文字認識に失敗しました。')
            messagebox.showerror('OCRエラー', result, parent=self)
            return
        if self.item_editor and not self.item_editor(True):
            self.status.configure(text='画像の切り替えを中止しました。')
            return
        if self.source_image is not image or not self._unchanged():
            if not self._confirm_discard():
                self.status.configure(text='画像の切り替えを中止しました。')
                return
            self.items = []
            self._reset_fields()
            self.source_image = image
            self.image_canvas.yview_moveto(0)
            self.render_image()
        self.form_canvas.yview_moveto(0)
        self.apply_result(result)

    def apply_result(self, result):
        """OCR結果から品目・合計・日付・店名を入れる。"""
        self.ocr_result = result
        aliases = self.manager.item_aliases
        self.items = [{'raw': item['raw'] or item['name'], 'name': clean_item_name(item['name'], aliases),
                       'amount': item['amount'], 'use': not is_discount_line(item['name']),
                       'check': item.get('note', '') if item.get('note', '').startswith('金額候補') else '',
                       'bounds': item.get('bounds')}
                      for item in result['items']]
        if self.split.get():
            self._suggest_categories()
        lines = result.get('raw', []) + result.get('other', [])
        known = [name for names in self.manager.partner_lists.values() for name in (e['name'] for e in names)]
        store = detect_store(result.get('raw', []), known)
        date = detect_date(lines)
        total = detect_total(lines)
        uncertain = any(item['check'] and item['use'] for item in self.items)
        self.estimated_amount = self._item_total() if total is None and not uncertain else None
        amount = total if total is not None else self.estimated_amount
        # 店名の補完や金額のセット中に品目全体を描画・按分しない。
        self._filling = True
        try:
            if store:
                self._set('partner', store)
                self._partner_changed()
            self._set('date', date.isoformat() if date else '')
            self._set('amount', str(amount) if amount is not None else '')
        finally:
            self._filling = False
        self.memo_edited = False
        self._refresh_items(reset=True)
        self.baseline = self._fingerprint()
        missing = [('date', '購入日', date), ('partner', '支払先', store), ('amount', '合計金額', total)]
        missing = [(key, label) for key, label, value in missing if not value]
        self._highlight_missing({key for key, _ in missing})
        prompt = '自動入力を確認してください。'
        if missing:
            prompt = '・'.join(label for _, label in missing) + 'を読み取れませんでした。確認してください。'
            self.fields[missing[0][0]].focus_set()
        if uncertain:
            prompt += ' 黄色の行は金額候補が複数あります。'
        self.status.configure(text=f'品目 {len(self.items)}件。{prompt}',
                              foreground='#b45309' if missing or uncertain else '#334155')

    def _item_total(self):
        amounts = [item['amount'] for item in self.items if item['use']]
        if not amounts or None in amounts:
            return None
        return sum(amounts)

    def _use_item_total(self):
        if self.item_editor and not self.item_editor(True):
            return
        amount = self._item_total()
        if amount is None or amount <= 0:
            messagebox.showwarning('品目計', '対象の品目を選び、金額とその合計を確認してください。', parent=self)
            return
        self.estimated_amount = None
        self.amount_var.set(str(amount))
        self.labels['amount'].configure(foreground='#334155')

    # ---------- 品目 ----------
    def _suggest_categories(self):
        if not self.items:
            return
        if self.item_history is None:
            self.item_history = item_categories(self.manager)
        for item in self.items:
            if not item.get('manual_category'):
                item['category'] = self.item_history.get(name_key(item['name']), '')

    def _switch_mode(self):
        if self.item_editor and not self.item_editor(True):
            self.split.set(not self.split.get())
            return
        if self.split.get():
            self.manual_memo = self.memo.get() if self.memo_edited else None
            self.memo_label.configure(text='共通メモ（各分類の品名に追記）')
            self.memo.delete(0, 'end')
            self.memo.insert(0, (self.manual_memo or '') if self.split_memo is None else self.split_memo)
            self._suggest_categories()
            self.split_options.pack(side='left', fill='x', expand=True)
            self.item_tree.configure(displaycolumns='#all')
            self.item_tree.heading('use', text='対象')
            self.rebuild_memo.configure(state='disabled')
        else:
            self.split_memo = self.memo.get()
            self.memo_label.configure(text='メモ（品目）')
            self.memo.delete(0, 'end')
            self.memo.insert(0, self.manual_memo or '')
            self.memo_edited = self.manual_memo is not None
            self.split_options.pack_forget()
            self.item_tree.configure(displaycolumns=('use', 'name', 'amount', 'raw'))
            self.item_tree.heading('use', text='メモ')
            self.rebuild_memo.configure(state='normal')
        self._refresh_items()

    def _assign_category(self, event):
        selected = self.item_tree.selection()
        category = self.item_category.get() if self.item_category.current() > 0 else ''
        for iid in selected:
            item = self.items[int(iid)]
            item['category'] = category
            item['manual_category'] = True
        self._refresh_items(selected)

    def _memo_updated(self, event=None):
        if not self.split.get():
            self.memo_edited = self.memo.get() != memo_from_items(
                [item['name'] for item in self.items if item['use']])

    def _refresh_items(self, indices=None, *, reset=False):
        # OCR結果の入れ替え以外では行を作り直さず、選択位置とスクロールを保つ。
        if reset:
            self.item_tree.delete(*self.item_tree.get_children())
        if indices is None:
            indices = range(len(self.items))
        default_category = self.fields['category'].get()
        for index in indices:
            item = self.items[int(index)]
            tags = ('off',) if not item['use'] else ('check',) if item.get('check') or item['amount'] is None else ()
            raw = f"{item['check']}　{item['raw']}" if item.get('check') else item['raw']
            values = ('☑' if item['use'] else '☐', item['name'],
                      '' if item['amount'] is None else f"{item['amount']:,}",
                      item.get('category') or default_category, raw)
            if reset:
                self.item_tree.insert('', 'end', iid=str(index), tags=tags, values=values)
            else:
                self.item_tree.item(str(index), tags=tags, values=values)
        if self.split.get():
            self._show_selected_item(highlight=False)
        self._update_memo()
        self._check_total()

    def _update_memo(self, force=False):
        if self.split.get() or (self.memo_edited and not force):
            return
        self.memo.delete(0, 'end')
        self.memo.insert(0, memo_from_items([item['name'] for item in self.items if item['use']]))
        self.memo_edited = False

    def _check_total(self):
        self.preview.configure(text='')
        try:
            # trace_add は入力欄の表示更新より先に走るので変数から読む。
            total = parse_integer(self.amount_var.get())
            points = parse_integer(self.points_var.get())
        except ValueError:
            self.total_note.configure(text='金額・ポイントは整数で入力してください。', foreground='#b45309')
            return
        if not self.amount_var.get().strip() or total <= 0:
            self.total_note.configure(text='合計金額（ポイント利用前）を入力してください。', foreground='#b45309')
            return
        if not 0 <= points <= total:
            self.total_note.configure(text='ポイントを確認してください。', foreground='#b45309')
            return
        item_sum = self._item_total()
        note = f'実支払額 {total - points:,}円'
        estimated = self.estimated_amount == total
        if estimated:
            note += '（品目計からの仮入力）'
        if item_sum is not None:
            diff = total - item_sum
            delta = f'{diff:+,}' if diff else '0'
            note += f'\n品目計 {item_sum:,}円　差額 {delta}円'
        elif self.items:
            note += '\n品目計なし：対象・品目の金額を確認してください。'
        warn = estimated or self.items and total != item_sum
        self.total_note.configure(text=note, foreground='#b45309' if warn else '#334155')
        if not self.split.get() or not self.items:
            return
        try:
            parts = split_receipt(self.items, self.fields['category'].get(), total, points, adjust=self.adjust.get())
        except ValueError as error:
            self.preview.configure(text=str(error), foreground='#b45309')
            return
        lines = [f'{part.category} {part.amount:,}円 − {part.points:,}pt ＝ {part.amount - part.points:,}円'
                 for part in parts]
        self.preview.configure(text='　／　'.join(lines), foreground='#334155')

    def _toggle_items(self):
        selected = self.item_tree.selection()
        if not selected:
            return
        for iid in selected:
            self.items[int(iid)]['use'] = not self.items[int(iid)]['use']
        self._refresh_items(selected)

    def _click_item(self, event):
        if self.item_editor and not self.item_editor(True):
            return 'break'
        iid = self.item_tree.identify_row(event.y)
        if iid and self.item_tree.identify_column(event.x) == '#1':
            self.item_tree.selection_set(iid)
            self._toggle_items()
            self.item_tree.focus_set()
            return 'break'

    def _edit_item(self, event):
        iid = self.item_tree.identify_row(event.y)
        if not iid:
            return
        column = self.item_tree.identify_column(event.x)
        if not column:
            return
        field = self.item_tree.column(column, 'id')
        if field == 'use':
            return 'break'
        if field not in ('name', 'amount', 'category'):
            return
        item = self.items[int(iid)]
        bbox = self.item_tree.bbox(iid, field)
        if not bbox:
            return
        if field == 'category':
            editor = ttk.Combobox(self.item_tree, values=self.item_category['values'], state='readonly')
            editor.set(item.get('category') or '（上の分類）')
        else:
            editor = ttk.Entry(self.item_tree)
            editor.insert(0, item[field] if item[field] is not None else '')
            editor.select_range(0, 'end')
        x, y, width, height = bbox
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        def finish(save):
            if not editor.winfo_exists():
                return True
            value = editor.get().strip()
            if save and field == 'amount':
                try:
                    amount = parse_integer(value) if value else None
                except ValueError:
                    editor.unbind('<FocusOut>')
                    messagebox.showwarning('品目の金額', '金額は整数で入力してください。', parent=self)
                    editor.focus_set()
                    editor.bind('<FocusOut>', lambda e: finish(True))
                    return False
                item['amount'] = amount
                item['check'] = ''
            if save and field == 'category':
                item['category'] = value if editor.current() > 0 else ''
                item['manual_category'] = True
            self.item_editor = None
            editor.unbind('<FocusOut>')
            editor.destroy()
            changed = [iid]
            if save and field == 'name' and value and value != item['name']:
                # 同じ表記の品目すべてに反映し、次回のために覚える
                key = item_key(item['raw'])
                changed = []
                for index, other in enumerate(self.items):
                    if other is item or (key and item_key(other['raw']) == key):
                        other['name'] = value
                        changed.append(index)
                if self.split.get():
                    self._suggest_categories()
                self.pending_aliases[key or item['raw']] = value
            if save:
                self._refresh_items(changed)
            return True
        self.item_editor = finish
        editor.bind('<Return>', lambda e: finish(True) and 'break')
        editor.bind('<Control-Return>', lambda e: (self.save_button.invoke(), 'break')[-1])
        if field == 'category':
            def finish_outside():
                # プルダウンのポップアップに移っただけなら閉じない。
                if editor.winfo_exists() and not str(self.tk.call('focus')).startswith(str(editor)):
                    finish(True)
            editor.bind('<FocusOut>', lambda e: self.schedule(30, finish_outside))
            editor.bind('<<ComboboxSelected>>', lambda e: finish(True))
            editor.event_generate('<Down>')
        else:
            editor.bind('<FocusOut>', lambda e: finish(True))
        editor.bind('<Escape>', lambda e: finish(False) and 'break')
        return 'break'

    def _show_selected_item(self, *, highlight=True):
        selected = self.item_tree.selection()
        self.item_category.configure(state='readonly' if selected else 'disabled')
        categories = {self.items[int(iid)].get('category', '') for iid in selected}
        self.item_category.set((categories.pop() or '（上の分類）') if len(categories) == 1 else '')
        if highlight:
            self.render_image(self.items[int(selected[0])] if len(selected) == 1 else None)

    # ---------- 画像 ----------
    def render_image(self, selected=None):
        if self.source_image is None or str(self.image_panel) not in self.image_panel.master.panes():
            return
        width = max(180, self.image_canvas.winfo_width() - 10)
        scale = width / self.source_image.width
        # 行を切り替えるだけなら画像の再縮小・再転送は行わず、枠のみ差し替える。
        if self._rendered_image != (id(self.source_image), width):
            image = self.source_image.resize((width, max(1, round(self.source_image.height * scale))))
            self.full_preview_image = ImageTk.PhotoImage(image)
            self.image_canvas.delete('all')
            self.image_canvas.create_image(0, 0, anchor='nw', image=self.full_preview_image)
            self.image_canvas.configure(scrollregion=(0, 0, image.width, image.height))
            self._rendered_image = id(self.source_image), width
        self.image_canvas.delete('selected')
        if selected and selected.get('bounds') and self.ocr_result:
            bounds = selected['bounds']
            ratio = self.source_image.height / self.ocr_result['height'] * scale
            top, height = bounds['y'] * ratio, bounds['height'] * ratio
            self.image_canvas.create_rectangle(1, top, width - 1, top + height, outline='#2563eb', width=3,
                                                tags=('selected',))
            self.image_canvas.yview_moveto(max(0, (top - 50) / self.full_preview_image.height()))

    def show_raw(self):
        if not self.ocr_result:
            return
        window = BaseDialog(self, '認識全文（商品以外の行を含む）', 900, 500)
        text = tk.Text(window, width=90, height=25)
        text.pack(fill='both', expand=True)
        text.insert('end', '\n'.join(self.ocr_result.get('raw', [])) +
                    '\n\nその他の行:\n' + '\n'.join(self.ocr_result.get('other', [])))
        text.configure(state='disabled')
        window.show_ready(modal=False)

    # ---------- 登録 ----------
    def save(self, next_receipt=False):
        if getattr(self, 'loading_image', None) is not None:
            return
        if getattr(self, 'item_editor', None) and not self.item_editor(True):
            return
        split = hasattr(self, 'split') and self.split.get()
        values = {key: widget.get().strip() for key, widget in self.fields.items()}
        try:
            try:
                day = datetime.datetime.strptime(values['date'].replace('/', '-'), '%Y-%m-%d').date()
            except ValueError:
                raise ValueError('購入日を YYYY-MM-DD の形式で入力してください。') from None
            if not values['partner']:
                raise ValueError('支払先（店名）を入力してください。')
            try:
                total = parse_integer(values['amount'])
            except ValueError:
                raise ValueError('合計金額は整数で入力してください。') from None
            if total <= 0:
                raise ValueError('合計金額はポイント利用前の金額を1円以上で入力してください。')
            if values['category'] not in self.columns[1:]:
                raise ValueError('分類を選んでください。')
            row = [values['partner'], values['amount'], self.memo.get().strip(),
                   values['points'] or '0', values['method']]
            groups = receipt_rows(row, values['category'], items=self.items if split else None,
                                  adjust=split and self.adjust.get())
            changes = {}
            for category, entry in groups.items():
                if category not in self.columns[1:]:
                    raise ValueError('品目の分類を選んでください。')
                column = self.columns.index(category)
                key = f'{day.year}-{day.month}-{day.day}-{column}'
                changes[key] = [*self.manager.get_transaction_data(key), entry]
        except ValueError as error:
            messagebox.showwarning('入力エラー', str(error), parent=self)
            return
        if getattr(self, 'ocr_result', None):
            warnings = []
            if not 0 <= (datetime.date.today() - day).days <= 400:
                warnings.append(f'購入日は {day.isoformat()} です。')
            if self.estimated_amount == total:
                warnings.append(f'合計金額は未読取のため、品目計に基づく仮入力（{total:,}円）です。')
            uncertain = sum(1 for item in self.items if item['use'] and item.get('check'))
            if uncertain:
                warnings.append(f'金額の読み取り候補が複数ある品目が {uncertain} 件あります。')
            subtotal = self._item_total()
            if not split and subtotal is not None and subtotal != total:
                warnings.append(f'品目計 {subtotal:,}円 と合計金額 {total:,}円 が一致しません。')
            if warnings and not messagebox.askyesno('登録内容の確認', '\n'.join(warnings + ['この内容で登録しますか？']),
                                                   parent=self, default='no'):
                return
        try:
            previous = self.manager.apply_transaction_changes(changes)
        except OSError as error:
            messagebox.showerror('保存エラー', f'保存できませんでした。\n{error}', parent=self)
            return
        self.app._save_undo_state('paste', previous)
        self.app._show_month(self.app.current_month)
        for raw, value in getattr(self, 'pending_aliases', {}).items():
            if self.manager.learn_item_alias(raw, value):
                self.learned = True
        if self.learned:
            try:
                self.manager.save_settings()
            except OSError as error:
                messagebox.showwarning('学習辞書の保存エラー',
                                       f'明細は登録済みです。修正した品名を学習辞書に保存できませんでした。\n{error}',
                                       parent=self)
        if next_receipt:
            self.source_image = self.ocr_result = self.item_history = None
            self._partner_history.clear()
            self._all_partners = None
            self.image_canvas.delete('all')
            self.full_preview_image = None
            self._rendered_image = None
            self.items = []
            self.item_tree.delete(*self.item_tree.get_children())
            self._reset_fields()
            self.form_canvas.yview_moveto(0)
            self.status.configure(text=f'{day.isoformat()} の明細を登録しました。次の画像を選んでください。',
                                  foreground='#166534')
            self.load_image()
        else:
            self.destroy()
