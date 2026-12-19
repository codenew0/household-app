# ui/main_window.py
"""
メインウィンドウの実装
家計管理アプリケーションのメインUI
"""
import tkinter as tk
from models.transactions import cash_amount, is_pending
from models.clipboard import (
    copied_rows, decode_clipboard, PLAIN_AMOUNT, DETAIL_ROWS, CELL_BLOCK,
)
import json
from tkinter import ttk, messagebox
import tkinter.font as tkfont
from config import (
    WindowConfig, ColorTheme, TreeviewConfig, DefaultColumns,
    FontConfig, DialogConfig, APP_TITLE,
    get_current_year, get_current_month
)
from models.data_manager import DataManager
from ui.tooltip import TreeviewTooltip
from ui.transaction_dialog import TransactionDialog
from ui.search_dialog import SearchDialog
from ui.csv_dialog import CsvDialog
from ui.subscription_dialog import SubscriptionDialog
from ui.receipt_dialog import ReceiptDialog
from ui.base_dialog import BaseDialog, column_widths, restore_widths
from ui.review_dialogs import ReviewDialog, ClosingDialog
from ui.insights_dialogs import PaymentCalendarDialog, SpendingAnalysisDialog
from models.insights import monthly_forecast, summarize_month
from ui.productivity_dialogs import LedgerListDialog, BudgetDialog, RecoveryDialog
from ui.month_picker import MonthPicker
from ui.partner_dialog import PartnerListDialog
from ui.payment_methods_dialog import PaymentMethodsDialog
from ui.billing_dialog import BillingDialog
from ui.reconcile_dialog import ReconcileDialog
from ui.cell_cursor import CellCursor
from utils.date_utils import get_days_in_month
from utils.app_logging import logger
from utils import window_state
import config
import os
import copy
import datetime


def open_chart(parent, app):
    """図表専用の依存ライブラリは、利用時にだけ読み込む。"""
    try:
        from ui.chart_dialog import ChartDialog
    except ImportError as error:
        messagebox.showerror('図表を開けません', f'図表には matplotlib が必要です。\n{error}', parent=parent)
        return
    return ChartDialog(parent, app)


class MainWindow:
    """
    家計管理アプリケーションのメインウィンドウクラス。

    年間の家計データを月別に管理し、項目ごとの支出・収入を
    記録・集計・分析する機能を提供する。
    """

    def __init__(self, root):
        """
        メインウィンドウを初期化する。

        Args:
            root: Tkinterのルートウィンドウ
        """
        self.root = root
        self.data_manager = DataManager()
        self.tree = None
        self.tooltip = None
        self.current_year = get_current_year()
        self.current_month = get_current_month()
        self.colors = self._get_color_theme()

        # コピペ用：選択された列のIDを保持
        self.selected_column_id = None

        # 範囲選択用
        self.selection_start_row = None  # 範囲選択の開始行
        self.selection_start_col = None  # 範囲選択の開始列

        # Ctrl選択用：個別に選択されたセル [(row_id, col_id), ...]
        self.ctrl_selected_cells = []

        # 元に戻す機能用
        self.undo_stack = []  # 操作履歴 [(action_type, data), ...]
        self.redo_stack = []
        self.max_undo_count = 50  # 最大保持数

        self._shown_period = None
        self._subscription_error = None
        self._suppress_click = False

        # 初期化
        self._setup_window()
        self._load_data()
        self._create_ui()
        self._check_subscriptions()
        self._show_month(self.current_month)
        self._select_initial_cell()
        self._tracking_job = self.root.after(500, self._start_window_tracking)

        # ウィンドウクローズ時の処理を設定
        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)

        # グローバルキーボードショートカット
        self.root.bind('<Control-f>', lambda e: SearchDialog(self.root, self))

        # コピー＆ペーストのショートカット
        self.root.bind('<Control-c>', self._copy_cells)
        self.root.bind('<Control-x>', self._cut_cells)
        self.root.bind('<Control-v>', self._paste_cells)
        self.root.bind('<Delete>', self._delete_cells)
        self.root.bind('<Control-z>', self._undo)
        self.root.bind('<Control-y>', self._redo)

    def _get_color_theme(self):
        """カラーテーマを取得"""
        return {
            'bg_primary': ColorTheme.BG_PRIMARY,
            'bg_secondary': ColorTheme.BG_SECONDARY,
            'bg_tertiary': ColorTheme.BG_TERTIARY,
            'accent': ColorTheme.ACCENT,
            'accent_green': ColorTheme.ACCENT_GREEN,
            'accent_red': ColorTheme.ACCENT_RED,
            'text_primary': ColorTheme.TEXT_PRIMARY,
            'text_secondary': ColorTheme.TEXT_SECONDARY,
            'border': ColorTheme.BORDER,
            'hover': ColorTheme.HOVER
        }

    def _check_subscriptions(self):
        try:
            # 編集中のダイアログと自動生成が同じセルを更新しないようにする。
            # 支払日は日単位。当日分の確認済みなら、日付が変わるか設定が変わるまで待つ。
            today = datetime.date.today()
            if self.data_manager.last_subscription_check != today and self.root.grab_current() is None:
                if self.data_manager.generate_due_subscriptions(today) and self._shown_period is not None:
                    self._show_month(self.current_month)
                self._subscription_error = None
        except (OSError, ValueError, KeyError, TypeError) as error:
            # 60秒ごとに同じエラーを出し続けないよう、内容が変わった時だけ通知する。
            message = str(error)
            if message != self._subscription_error:
                self._subscription_error = message
                logger.error('定期支払いの自動登録エラー: %s', message)
                messagebox.showerror('定期支払いの自動登録エラー', message, parent=self.root)
        finally:
            self.root.after(60000, self._check_subscriptions)

    def _setup_window(self):
        """メインウィンドウの基本設定を行う。手動で変えたサイズがあればそれで開く。"""
        title = APP_TITLE
        if config.USING_OTHER_DATA_DIR:
            # テストデータを開いていることを常に分かるようにする
            title += f"　［別データ: {self.data_manager.JSON_DIR}］"
        self.root.title(title)
        try:
            # default= で、後から開くダイアログにも同じアイコンを使う
            self.root.iconbitmap(default=config.ICON_FILE)
        except tk.TclError:
            pass  # .ico を使えない環境（Windows以外など）では既定のアイコンのまま
        self.window_state_path = os.path.join(self.data_manager.JSON_DIR, window_state.FILE_NAME)
        self.view_path = os.path.join(self.data_manager.JSON_DIR, 'views.json')
        try:
            with open(self.view_path, encoding='utf-8') as stream:
                views = json.load(stream)
            self.root.dialog_views = {k: v for k, v in views.items() if isinstance(v, dict)}
        except (ValueError, OSError, AttributeError):
            self.root.dialog_views = {}
        self._window_tracking = False
        self._window_changed = False
        self._restore_zoomed = False

        min_size = (WindowConfig.MIN_WIDTH, WindowConfig.MIN_HEIGHT)
        saved = window_state.load(self.window_state_path)
        if saved:
            # 保存時と同じモニター（無ければ最も近いモニター）の作業領域に収める
            rect = (saved['x'], saved['y'], saved['x'] + saved['width'], saved['y'] + saved['height'])
            width, height, x, y = window_state.fit(
                saved['width'], saved['height'], saved['x'], saved['y'],
                window_state.work_area(self.root, rect), min_size)
            self._restore_zoomed = saved['zoomed']
        else:
            width, height, x, y = window_state.default_geometry(
                window_state.work_area(self.root), (WindowConfig.WIDTH, WindowConfig.HEIGHT))
        self._normal_geometry = (width, height, x, y)

        self.root.geometry(f"{width}x{height}+{x}+{y}")
        self.root.minsize(min(WindowConfig.MIN_WIDTH, width), min(WindowConfig.MIN_HEIGHT, height))
        self.root.resizable(*WindowConfig.RESIZABLE)
        self.root.bind('<Configure>', self._on_window_configure, add=True)

        self.root.configure(bg=self.colors['bg_primary'])
        self._setup_styles()

    def _start_window_tracking(self):
        """起動直後の自動調整が終わってから、手動でのサイズ変更を記録し始める。"""
        if self._window_tracking:
            return
        if self._restore_zoomed:
            try:
                self.root.state('zoomed')
            except tk.TclError:
                pass
        self.root.update_idletasks()
        self._baseline_size = (self.root.winfo_width(), self.root.winfo_height())
        self._window_tracking = True

    def _on_window_configure(self, event):
        if event.widget is not self.root or not self._window_tracking:
            return
        try:
            state = self.root.state()
        except tk.TclError:
            return
        if state == 'zoomed':
            self._window_changed = True
        elif state == 'normal':
            try:
                self._normal_geometry = window_state.parse_geometry(self.root.geometry())
            except ValueError:
                return
            if self._normal_geometry[:2] != self._baseline_size:
                self._window_changed = True

    def _save_window_state(self):
        """手動でサイズ・最大化を変えた場合（または保存済みの場合）だけ記録する。"""
        if not (self._window_changed or os.path.exists(self.window_state_path)):
            return
        try:
            zoomed = self.root.state() == 'zoomed'
            width, height, x, y = self._normal_geometry
            window_state.save(self.window_state_path, width, height, x, y, zoomed)
        except (OSError, tk.TclError) as error:
            logger.error('ウィンドウサイズの保存に失敗: %s', error)

    def reset_window_size(self):
        """保存したサイズを削除し、既定のサイズ・位置に戻す。"""
        try:
            if os.path.exists(self.window_state_path):
                os.remove(self.window_state_path)
            self.root.dialog_views.clear()
            self._reset_all_column_widths()
        except OSError as error:
            messagebox.showerror('ウィンドウサイズ', str(error), parent=self.root)
            return
        self._window_tracking = False
        self._restore_zoomed = False  # 起動時の「最大化で開く」を再適用しない
        self.root.after_cancel(self._tracking_job)
        if self.root.state() == 'zoomed':
            self.root.state('normal')
        width, height, x, y = window_state.default_geometry(
            window_state.work_area(self.root), (WindowConfig.WIDTH, WindowConfig.HEIGHT))
        self.root.geometry(f"{width}x{height}+{x}+{y}")
        self._normal_geometry = (width, height, x, y)
        self._window_changed = False
        self._tracking_job = self.root.after(300, self._start_window_tracking)

    def _setup_styles(self):
        """ttkウィジェットのカスタムスタイルを定義する"""
        style = ttk.Style()
        style.theme_use('clam')

        # 通常のボタンスタイル
        style.configure('Modern.TButton',
                        background=self.colors['bg_secondary'],
                        foreground=self.colors['text_primary'],
                        borderwidth=0,
                        focuscolor='none',
                        font=FontConfig.BUTTON,
                        relief='flat')

        style.map('Modern.TButton',
                  background=[('active', self.colors['hover']),
                              ('pressed', self.colors['accent'])],
                  foreground=[('active', '#ffffff')])

        # アクセントボタンスタイル
        style.configure('Accent.TButton',
                        background=self.colors['accent'],
                        foreground='#ffffff',
                        borderwidth=0,
                        focuscolor='none',
                        font=('Segoe UI', 10, 'bold'),
                        relief='flat')

        style.map('Accent.TButton',
                  background=[('active', self.colors['hover']),
                              ('pressed', '#4dabf7')])

        # 月表示ボタンスタイル
        style.configure('Month.TButton',
                        background=self.colors['accent'],
                        foreground='#ffffff',
                        borderwidth=0,
                        focuscolor='none',
                        font=FontConfig.BUTTON_LARGE,
                        relief='flat')

        style.map('Month.TButton',
                  background=[('active', self.colors['hover']),
                              ('pressed', '#4dabf7')])

        # 選択された月ボタンスタイル
        style.configure('Selected.TButton',
                        background=self.colors['accent'],
                        foreground='#ffffff',
                        borderwidth=0,
                        focuscolor='none',
                        font=('Segoe UI', 9, 'bold'),
                        relief='flat')

        # ナビゲーションボタンスタイル
        style.configure('Nav.TButton',
                        background=self.colors['bg_tertiary'],
                        foreground=self.colors['text_primary'],
                        borderwidth=0,
                        focuscolor='none',
                        font=FontConfig.BUTTON_LARGE,
                        relief='flat')

        style.map('Nav.TButton',
                  background=[('active', self.colors['accent']),
                              ('pressed', self.colors['hover'])])

    def _load_data(self):
        """データと設定を読み込む"""
        self.data_manager.load_settings()
        self.data_manager.load_data()
        if self.data_manager.load_warnings:
            messagebox.showwarning(
                'データ読み込みの警告', '\n\n'.join(self.data_manager.load_warnings),
                parent=self.root)

    def _on_closing(self):
        """ウィンドウが閉じられる時の処理。

        明細・設定は操作のたびに保存済みなので、ここでは保存し直さない。
        （開いている間に別の方法で更新されたデータを、起動時の古い内容で上書きしないため）
        終了時のバックアップとウィンドウサイズだけを保存する。
        """
        self.data_manager.save_backup()
        try:
            self.root.dialog_views['main'] = column_widths(self.tree)
            self.data_manager._write_json(self.view_path, self.root.dialog_views)
        except (OSError, tk.TclError) as error:
            logger.error('表示設定の保存に失敗: %s', error)
        self._save_window_state()
        self.root.after_cancel(self._tracking_job)
        self.root.destroy()

    def _create_ui(self):
        """メインウィンドウのUI要素を作成する"""
        self._create_menu()
        # メインコンテナ
        main_container = tk.Frame(self.root, bg=self.colors['bg_primary'])
        main_container.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        # ヘッダーセクション
        header = tk.Frame(main_container, bg=self.colors['bg_secondary'])
        header.pack(fill=tk.X, pady=(0, 8))

        header_inner = tk.Frame(header, bg=self.colors['bg_secondary'])
        header_inner.pack(fill=tk.X, padx=15, pady=8)
        header_inner.grid_columnconfigure(1, weight=1)

        # 左: 年月の移動と月ボタン / 右: 明細検索・図表・CSV
        # 幅が足りない時は右側のボタンを2段目へ回す（_layout_header）
        self.header_left = tk.Frame(header_inner, bg=self.colors['bg_secondary'])
        self.header_actions = tk.Frame(header_inner, bg=self.colors['bg_secondary'])
        self._create_year_controls(self.header_left)
        self._create_month_buttons(self.header_left)
        self.month_picker = MonthPicker(self.header_left, self.current_year, self.current_month, self._select_year_month, anchor=self.year_label, theme='main')
        self._create_search_button(self.header_actions)
        self._create_chart_button(self.header_actions)
        self._create_csv_button(self.header_actions)
        self._header_wrapped = None
        self.header_left.grid(row=0, column=0, sticky='w')
        header_inner.bind('<Configure>', lambda event: self._layout_header(event.width))

        # 収入・支出・収支の集計バー（表の下）
        self._create_summary_bar(main_container)

        # メインテーブルセクション
        self.tree_section = tk.Frame(main_container, bg=self.colors['bg_secondary'])
        self.tree_section.pack(fill=tk.BOTH, expand=True)

        self._create_treeview(self.tree_section)
        self._update_month_buttons()

    def _layout_header(self, width):
        """ヘッダーの幅に合わせて、右側のボタン群を1段目右端か2段目に置く。"""
        needed = self.header_left.winfo_reqwidth() + self.header_actions.winfo_reqwidth() + 20
        wrapped = width < needed
        if wrapped == self._header_wrapped:
            return
        self._header_wrapped = wrapped
        self.header_actions.grid_forget()
        if wrapped:
            self.header_actions.grid(row=1, column=0, columnspan=2, sticky='w', pady=(8, 0))
        else:
            self.header_actions.grid(row=0, column=1, sticky='e')

    def _create_summary_bar(self, parent):
        """月の収入・支出・収支を、ラベル付きで表の下に表示する。"""
        bg, box_bg = self.colors['bg_secondary'], self.colors['bg_tertiary']
        bar = tk.Frame(parent, bg=bg)
        bar.pack(side=tk.BOTTOM, fill=tk.X, pady=(8, 0))
        inner = tk.Frame(bar, bg=bg)
        inner.pack(fill=tk.X, padx=15, pady=8)
        self.summary_boxes = {}
        self.summary_values = {}
        tooltips = {'income': '_show_income_tooltip', 'expense': '_show_expense_tooltip'}
        for key, title in (('income', '収入'), ('expense', '確定支出'), ('balance', '確定収支')):
            box = tk.Frame(inner, bg=box_bg, padx=14, pady=6)
            box.pack(side=tk.LEFT, padx=(0, 10))
            caption = tk.Label(box, text=title, font=('Yu Gothic UI', 10), bg=box_bg,
                               fg=self.colors['text_secondary'])
            caption.pack(side=tk.LEFT)
            value = tk.Label(box, text='¥0', font=('Yu Gothic UI', 15, 'bold'), bg=box_bg,
                             fg=self.colors['text_primary'])
            value.pack(side=tk.LEFT, padx=(10, 0))
            self.summary_boxes[key] = (box, caption, value)
            self.summary_values[key] = value
            if key in tooltips:
                for widget in (box, caption, value):
                    widget.bind('<Enter>', lambda e, name=tooltips[key]: getattr(self.tooltip, name)(e))
                    widget.bind('<Leave>', lambda e: self.tooltip._hide_tooltip())
        for widget in self.summary_boxes['income']:
            widget.configure(cursor='hand2')
            widget.bind('<Button-1>', lambda e: self.open_income_dialog())
        for widget in self.summary_boxes['expense']:
            widget.configure(cursor='hand2')
            widget.bind('<Button-1>', lambda e: self._open_spending())
        ttk.Button(inner, text='💴 収入を入力', style='Accent.TButton',
                   command=self.open_income_dialog).pack(side=tk.LEFT, padx=(4, 0))
        self.key_hint = tk.Label(inner, text='矢印キーでセル移動・Shift+矢印で範囲選択・Enterで明細入力',
                                 font=('Yu Gothic UI', 9), bg=bg, fg=self.colors['text_secondary'])
        self.key_hint.pack(side=tk.RIGHT)

        def fit_hint(event):
            # 収入・支出・収支とボタンを優先し、入りきらない時はヒントを隠す
            others = sum(child.winfo_reqwidth() + 10 for child in inner.winfo_children()
                         if child is not self.key_hint)
            if event.width < others + self.key_hint.winfo_reqwidth():
                self.key_hint.pack_forget()
            elif not self.key_hint.winfo_ismapped():
                self.key_hint.pack(side=tk.RIGHT)
        inner.bind('<Configure>', fit_hint)

        info = tk.Frame(bar, bg=bg)
        info.pack(fill='x', padx=15, pady=(0, 6))
        self.period_status = tk.Label(info, bg=bg, fg=self.colors['text_secondary'], cursor='hand2')
        self.period_status.pack(side='left')
        self.period_status.bind('<Button-1>', lambda e: ClosingDialog(self.root, self))
        self.pending_total = tk.Label(info, bg=bg, fg=self.colors['accent_red'], cursor='hand2')
        self.pending_total.pack(side='left', padx=10)
        self.pending_total.bind('<Button-1>', lambda e: LedgerListDialog(
            self.root, self, pending=True, expenses_only=True, year=self.current_year, month=self.current_month))
        self.projection = tk.Label(info, bg=bg, fg=self.colors['text_primary'], cursor='hand2', anchor='w')
        self.projection.pack(side='left', fill='x', expand=True)
        self.projection.bind('<Button-1>', lambda e: PaymentCalendarDialog(self.root, self))
        self.selection_stats = tk.Label(bar, bg=bg, fg=self.colors['text_primary'], anchor='e')
        for group in (self.summary_boxes['expense'], self.summary_boxes['income'],
                      (self.period_status,), (self.pending_total,), (self.projection,)):
            base = group[0].cget('bg')
            for widget in group:
                widget.bind('<Enter>', lambda e, widgets=group: self._highlight(widgets, self.colors['hover']), add=True)
                widget.bind('<Leave>', lambda e, widgets=group, color=base: self._highlight(widgets, color), add=True)

    @staticmethod
    def _highlight(widgets, color):
        for widget in widgets:
            widget.configure(bg=color)

    def _open_spending(self, category=None):
        self.tooltip._hide_tooltip()
        LedgerListDialog(self.root, self, category=category, expenses_only=True, confirmed_only=True)

    def income_key(self):
        return f"{self.current_year}-{self.current_month}-0-{DefaultColumns.INCOME_COLUMN_INDEX}"

    def open_income_dialog(self):
        """表示中の月の収入明細を開く。"""
        dialog = TransactionDialog(self.root, self, self.income_key(), f'{self.current_month}月の収入')
        self.root.wait_window(dialog)
        if self.tree:
            self.tree.focus_set()

    def _flash_income(self):
        """検索などから収入へ移動した時、集計バーの収入欄を一時的に強調する。"""
        widgets = self.summary_boxes['income']
        for widget in widgets:
            widget.configure(bg=self.colors['accent'])
        self.root.after(900, lambda: [w.configure(bg=self.colors['bg_tertiary'])
                                      for w in widgets if w.winfo_exists()])

    def _create_menu(self):
        """機能を用途別にまとめたメニューバーを作成する。"""
        self.menu_bar = tk.Menu(self.root)
        sections = (
            ('ファイル', (
                ('家計CSVを取り込む…', lambda p, app: CsvDialog(p, app, mode='import'), ''),
                ('家計CSVを書き出す…', lambda p, app: CsvDialog(p, app, mode='export'), ''),
                ('バックアップから復元…', RecoveryDialog, ''),
                ('終了', lambda p, app: app._on_closing(), ''),
            )),
            ('入力', (
                ('この月の収入…', lambda parent, app: app.open_income_dialog(), ''),
                ('レシートOCR…', ReceiptDialog, ''),
                ('定期支払い…', SubscriptionDialog, ''),
                ('未確定の一括確認…', lambda parent, app: LedgerListDialog(parent, app, pending=True), ''),
            )),
            ('明細・検索', (
                ('明細検索（全期間）…', SearchDialog, 'Ctrl+F'),
                ('要確認一覧…', ReviewDialog, ''),
            )),
            ('カード・支払い', (
                ('利用明細の取り込み・照合…', ReconcileDialog, ''),
                ('カード請求の確認…', BillingDialog, ''),
                ('支払い予定カレンダー…', PaymentCalendarDialog, ''),
            )),
            ('集計・分析', (
                ('予算・残額…', BudgetDialog, ''),
                ('支出分析…', SpendingAnalysisDialog, ''),
                ('月間推移グラフ…', open_chart, ''),
                ('月締め・解除…', ClosingDialog, ''),
            )),
            ('設定', (
                ('支払先の管理…', PartnerListDialog, ''),
                ('支払方法・締め日の管理…', lambda p, app: PaymentMethodsDialog(p, app.data_manager), ''),
                ('表示設定をリセット', lambda p, app: app.reset_window_size(), ''),
            )),
        )
        for label, entries in sections:
            menu = tk.Menu(self.menu_bar, tearoff=False)
            for title, dialog, accelerator in entries:
                menu.add_command(
                    label=title, accelerator=accelerator,
                    command=lambda dialog=dialog: dialog(self.root, self),
                )
            self.menu_bar.add_cascade(label=label, menu=menu)
        self.root.configure(menu=self.menu_bar)

    def _create_year_controls(self, parent):
        """年選択コントロールを作成"""
        year_container = tk.Frame(parent, bg=self.colors['bg_secondary'])
        year_container.pack(side=tk.LEFT)

        year_nav = tk.Frame(year_container, bg=self.colors['bg_secondary'])
        year_nav.pack()

        # 前月ボタン
        ttk.Button(year_nav, text="◀", width=3, style='Nav.TButton',
                command=self._prev_month).pack(side=tk.LEFT, padx=(0, 4))

        # 年月表示（クリックで年月の選択を表示）
        year_display = tk.Frame(year_nav, bg=self.colors['bg_tertiary'],
                                cursor='hand2')
        year_display.pack(side=tk.LEFT, padx=4)

        self.year_label = tk.Label(year_display, text=self._year_month_text(),
                                font=FontConfig.TITLE,
                                bg=self.colors['bg_tertiary'],
                                fg=self.colors['text_primary'],
                                padx=12, pady=4,
                                cursor='hand2')
        self.year_label.pack()

        # クリックでダイアログを表示
        self.year_label.bind('<Button-1>', self._open_year_input_dialog)
        year_display.bind('<Button-1>', self._open_year_input_dialog)

        # 翌月ボタン
        ttk.Button(year_nav, text="▶", width=3, style='Nav.TButton',
                command=self._next_month).pack(side=tk.LEFT, padx=(4, 0))

    def _create_month_buttons(self, parent):
        """月選択ボタンを作成"""
        month_container = tk.Frame(parent, bg=self.colors['bg_secondary'])
        month_container.pack(side=tk.LEFT, padx=(20, 0))

        self.month_buttons = []
        for m in range(1, 13):
            btn = ttk.Button(month_container, text=f"{m:02d}", width=4, style='Modern.TButton',
                             command=lambda mo=m: self.select_month(mo))
            btn.pack(side=tk.LEFT, padx=1)
            self.month_buttons.append(btn)

    def _year_month_text(self):
        return f"{self.current_year}年 {self.current_month:02d}月"

    def _open_year_input_dialog(self, event=None):
        self.month_picker.set(self.current_year, self.current_month)
        self.month_picker.open()

    def _prev_month(self):
        self.month_picker.move(-1)

    def _next_month(self):
        self.month_picker.move(1)

    def _create_search_button(self, parent):
        """検索ボタンを作成"""
        search_container = tk.Frame(parent, bg=self.colors['bg_secondary'])
        search_container.pack(side=tk.LEFT, padx=(0, 0))

        ttk.Button(search_container, text="🔍 明細検索", width=13, style='Accent.TButton',
                   command=self._open_monthly_data).pack()

    def _create_chart_button(self, parent):
        """図表ボタンを作成"""
        chart_container = tk.Frame(parent, bg=self.colors['bg_secondary'])
        chart_container.pack(side=tk.LEFT, padx=(10, 0))

        ttk.Button(chart_container, text="📊 図表", width=10, style='Accent.TButton',
                   command=lambda: open_chart(self.root, self)).pack()

    def _create_csv_button(self, parent):
        """CSVインポート・エクスポートボタンを作成する。"""
        csv_container = tk.Frame(parent, bg=self.colors['bg_secondary'])
        csv_container.pack(side=tk.LEFT, padx=(10, 0))
        ttk.Button(csv_container, text="CSV", width=7, style='Accent.TButton',
                   command=lambda: CsvDialog(self.root, self)).pack()

    def _create_treeview(self, parent):
        """メインのTreeviewウィジェットを作成する"""
        if self.tree:
            return

        # 既存のウィジェットをクリア
        for widget in parent.winfo_children():
            widget.destroy()

        # 列の定義
        all_columns = self.get_all_columns()
        columns_with_button = all_columns + ["+"]

        # Treeviewを格納するフレーム
        tree_frame = tk.Frame(parent, bg='white', relief='solid', bd=1)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)

        # Treeviewの作成
        self.tree = ttk.Treeview(tree_frame, columns=columns_with_button, show="headings", height=25)
        self.tree.grid(row=0, column=0, sticky="nsew")

        # ヘッダーフォントの計測用オブジェクトを作成
        # FontConfig.HEADING の設定 ('Arial', 10, 'bold') を使用
        heading_font = tkfont.Font(root=self.root, font=FontConfig.HEADING)

        # 各列の設定
        self.default_column_widths = {}
        for i, col in enumerate(columns_with_button):
            self.tree.heading(col, text=col)

            # 幅の計算ロジックを変更
            if i == 0:  # 日付列
                width = TreeviewConfig.COL_WIDTH_DATE
                min_w = 50
                stretch_opt = True
            elif col == "+":  # 追加ボタン列
                width = TreeviewConfig.COL_WIDTH_BUTTON
                min_w = 40
                stretch_opt = False
            else:  # データ列
                # タイトルの文字幅を計測し、左右にパディング(+20px)を追加
                title_width = heading_font.measure(col) + 20
                # デフォルト幅(80px)とタイトル幅の大きい方を採用
                width = max(TreeviewConfig.COL_WIDTH_DATA, title_width)
                min_w = 60
                stretch_opt = True

            # 列設定を適用
            self.tree.column(col, anchor="center", width=width, minwidth=min_w, stretch=stretch_opt)
            self.default_column_widths[col] = width

        restore_widths(self.tree, self.root.dialog_views.get('main'))

        # スクロールバー(縦)
        v_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        v_scrollbar.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=lambda *args: (v_scrollbar.set(*args), self._refresh_cell_cursor()))

        # スクロールバー(横)
        h_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        h_scrollbar.grid(row=1, column=0, sticky="ew")
        self.tree.configure(xscrollcommand=lambda *args: (h_scrollbar.set(*args), self._refresh_cell_cursor()))

        # Treeviewのスタイル設定
        self._configure_treeview_style()

        # 行のタグ設定
        self.tree.tag_configure(TreeviewConfig.TAG_TOTAL,
                                background=TreeviewConfig.BG_TOTAL,
                                font=FontConfig.HEADING)
        self.tree.tag_configure(TreeviewConfig.TAG_NORMAL,
                                background=TreeviewConfig.BG_NORMAL)
        self.tree.tag_configure(TreeviewConfig.TAG_ODD,
                                background=TreeviewConfig.BG_ODD)
        self.tree.tag_configure(TreeviewConfig.TAG_SAT,
                                background=TreeviewConfig.BG_SAT)
        self.tree.tag_configure(TreeviewConfig.TAG_SUN,
                                background=TreeviewConfig.BG_SUN)

        # イベントバインド
        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Button-1>", self._on_single_click)
        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<MouseWheel>", self._on_mousewheel)
        self.tree.bind("<Shift-MouseWheel>",
                       lambda e: self.tree.xview_scroll(int(-1 * (e.delta / 120)), "units"))
        self.tree.bind("<space>", self._on_space_key)
        self.tree.bind("<Return>", self._on_space_key)
        self.tree.bind("<F2>", self._on_space_key)
        for key, delta in (('Up', (-1, 0)), ('Down', (1, 0)), ('Left', (0, -1)), ('Right', (0, 1))):
            self.tree.bind(f"<{key}>", lambda e, d=delta: self._move_cursor(*d))
            self.tree.bind(f"<Shift-{key}>", lambda e, d=delta: self._move_cursor(*d, extend=True))
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._refresh_cell_cursor())
        self.cell_cursor = CellCursor(self.tree, self._selection_rects)

        # 右クリックメニュー(カスタム列用)
        self.column_context_menu = tk.Menu(self.root, tearoff=0)

        # ツールチップを初期化
        self.tooltip = TreeviewTooltip(self.tree, self)

    def _configure_treeview_style(self):
        """Treeviewのスタイルを設定"""
        style = ttk.Style()
        style.configure("Treeview",
                        fieldbackground="white",
                        background="white",
                        rowheight=TreeviewConfig.ROW_HEIGHT,
                        font=FontConfig.DEFAULT,
                        borderwidth=1,
                        relief="solid")

        style.configure("Treeview.Heading",
                        background="#e8e8e8",
                        font=FontConfig.HEADING,
                        relief="raised",
                        borderwidth=1)

        style.map("Treeview",
                  background=[('selected', '#0078d4')],
                  foreground=[('selected', 'yellow')])

    def update_year_display(self):
        """年表示を更新"""
        self.month_picker.set(self.current_year, self.current_month)
        self.year_label.configure(text=self._year_month_text())

    def _select_year_month(self, year, month):
        self.current_year = year
        self.select_month(month)

    def select_month(self, month):
        """指定された月を選択する"""
        self.current_month = month
        self._update_month_buttons()
        self._show_month(month)

    def navigate_to_cell(self, day, col_index):
        """
        指定された日・列のセルに移動して選択状態にする。
        検索ダイアログや月間データダイアログから呼び出す用。

        Args:
            day: 移動先の日（0=月の収入。集計バーの収入欄を強調する）
            col_index: 移動先の列インデックス
        """
        if not self.tree:
            return

        if day == 0:
            self._flash_income()
        elif 1 <= day <= len(self._day_rows()):
            # 行IDは日付。表示文字列を読み取らずに直接選択できる。
            self._suppress_click = True
            self._set_single_cell(str(day), f"#{col_index + 1}")
            self._see_column(col_index)
            self.root.after(100, self._release_click)

    def _release_click(self):
        self._suppress_click = False

    def go_to(self, year, month, day, col_index):
        """検索・明細一覧から、指定年月の指定セルへ移動する。"""
        if (year, month) != (self.current_year, self.current_month):
            self.current_year = year
            self.select_month(month)
        self.navigate_to_cell(day, col_index)

    def _update_month_buttons(self):
        """年月選択の表示を更新する。"""
        self.update_year_display()
        for month, button in enumerate(self.month_buttons, 1):
            button.configure(style="Selected.TButton" if month == self.current_month else "Modern.TButton")

    def _open_monthly_data(self):
        """選択中の月に絞った統合明細一覧を開く。"""
        LedgerListDialog(self.root, self)

    def get_all_columns(self):
        """全ての列(デフォルト + カスタム)を取得"""
        return DefaultColumns.ITEMS + self.data_manager.custom_columns

    def get_days_in_month(self):
        """現在の月の日数を取得"""
        return get_days_in_month(self.current_year, self.current_month)

    def _show_month(self, month):
        """指定された月のデータを表示する"""
        if not self.tree:
            return

        period = self.current_year, month
        self.tooltip._hide_tooltip()
        if self._shown_period != period:
            self.tree.delete(*self.tree.get_children())
            self._shown_period = period
            self._display_rows = {}
            self.ctrl_selected_cells.clear()
            self.selection_start_row = self.selection_start_col = self.selected_column_id = None

        columns = len(self.get_all_columns())
        summary = self.month_summary = summarize_month(self.data_manager, self.current_year, self.current_month)
        for day in range(1, self.get_days_in_month() + 1):
            weekday = datetime.date(self.current_year, self.current_month, day).weekday()
            values = [f" {day}({'月火水木金土日'[weekday]}) "]
            for column in range(1, columns):
                cell = day, column
                if cell not in summary.daily:
                    values.append('  ')
                elif not summary.confirmed_counts[cell]:
                    values.append(' 未確定 ')
                else:
                    marker = ' ●' if cell in summary.pending_cells else ''
                    values.append(f' {summary.daily[cell]:,}{marker} ')
            if weekday == 5:
                tag = TreeviewConfig.TAG_SAT
            elif weekday == 6:
                tag = TreeviewConfig.TAG_SUN
            else:
                tag = TreeviewConfig.TAG_ODD if day % 2 == 1 else TreeviewConfig.TAG_NORMAL
            self._display_row(str(day), [*values, ''], tag)

        totals = [summary.categories[column] for column in range(1, columns)]
        row = [' 合計 ', *(f' {amount:,} ' if amount else '  ' for amount in totals), '']
        self._display_row('total', row, TreeviewConfig.TAG_TOTAL)
        self._update_totals(sum(totals))
        self._refresh_cell_cursor()

    def _display_row(self, iid, values, tag):
        """同月の再表示では変更行だけを更新し、選択範囲・スクロール位置は維持する。"""
        previous = self._display_rows.get(iid)
        if previous == values:
            return
        if previous is None:
            self.tree.insert('', 'end', iid=iid, values=values, tags=(tag,))
        else:
            self.tree.item(iid, values=values)
        self._display_rows[iid] = values

    def _update_totals(self, expense):
        """表示中の表と同じ集計結果で集計バーを更新する。"""
        income = self.data_manager.monthly_income(self.current_year, self.current_month)
        balance = income - expense
        self.summary_values['income'].configure(text=f"¥{income:,}")
        self.summary_values['expense'].configure(text=f"¥{expense:,}")
        self.summary_values['balance'].configure(
            text=f"{'+' if balance > 0 else ''}¥{balance:,}".replace('¥-', '-¥'),
            fg=self.colors['accent_green'] if balance >= 0 else self.colors['accent_red'])
        forecast = monthly_forecast(self.data_manager, self.current_year, self.current_month,
                                    summary=self.month_summary, confirmed=expense, income=income)
        closed = self.data_manager.is_closed(self.current_year, self.current_month)
        self.period_status.configure(text='締め済み' if closed else '未締め')
        self.pending_total.configure(text=f'● 未確定 {forecast.pending_count}件  ¥{forecast.pending:,}',
                                     fg=self.colors['accent_red' if forecast.pending_count else 'text_secondary'])
        self.projection.configure(text=f'定期予定 ¥{forecast.upcoming:,}　｜　登録分の見込み　支出 ¥{forecast.projected_expense:,}'
                                       f'　収支 ¥{forecast.projected_balance:,}')

    # ---------- セル選択とキーボード操作 ----------
    def _day_rows(self):
        """日付行（合計行を除く）。"""
        return self.tree.get_children()[:-1]

    def _select_initial_cell(self):
        """起動直後から矢印キーで操作できるよう、今日（なければ1日）の最初の分類を選ぶ。"""
        rows = self._day_rows()
        if not rows:
            return
        today = datetime.date.today()
        day = today.day if (today.year, today.month) == (self.current_year, self.current_month) else 1
        self._set_single_cell(rows[min(day, len(rows)) - 1], "#2")
        self.tree.focus_set()

    def _set_single_cell(self, row_id, col_id):
        self.tree.selection_set(row_id)
        self.tree.focus(row_id)
        self.tree.see(row_id)
        self.selected_column_id = col_id
        self.selection_start_row = row_id
        self.selection_start_col = col_id
        self.ctrl_selected_cells = [(row_id, col_id)]
        self._refresh_cell_cursor()

    def _move_cursor(self, row_delta, column_delta, extend=False):
        """矢印キーでセル単位に移動する。Shift付きなら開始セルからの範囲を広げる。"""
        rows = self._day_rows()
        if not rows:
            return 'break'
        columns = len(self.get_all_columns())
        focus = self.tree.focus()
        row = rows.index(focus) if focus in rows else 0
        column = self._column_index(self.selected_column_id) or 1
        row = min(max(row + row_delta, 0), len(rows) - 1)
        column = min(max(column + column_delta, 1), columns - 1)
        row_id, col_id = rows[row], f"#{column + 1}"
        if extend and self.selection_start_row in rows and self.selection_start_col:
            self._select_range(self.selection_start_row, self.selection_start_col, row_id, col_id)
            self.ctrl_selected_cells = []
            self.selected_column_id = col_id
            self.tree.focus(row_id)
            self.tree.see(row_id)
        else:
            self._set_single_cell(row_id, col_id)
        self._see_column(column)
        self._refresh_cell_cursor()
        return 'break'

    def _see_column(self, column):
        """横スクロールして指定列を表示範囲に入れる。"""
        widths = [int(self.tree.column(f"#{i + 1}", 'width'))
                  for i in range(len(self.get_all_columns()) + 1)]
        total = sum(widths)
        if not total or not 0 <= column < len(widths):
            return
        left = sum(widths[:column])
        right = left + widths[column]
        first, last = self.tree.xview()
        view_left, view_right = first * total, last * total
        if left < view_left:
            self.tree.xview_moveto(left / total)
        elif right > view_right:
            self.tree.xview_moveto((right - (view_right - view_left)) / total)

    def _refresh_cell_cursor(self):
        cursor = getattr(self, 'cell_cursor', None)
        if cursor is not None and self.tree is not None:
            cursor.schedule()

    def _ctrl_mode(self, selected_items):
        return bool(self.ctrl_selected_cells) and {row for row, _ in self.ctrl_selected_cells} == set(selected_items)

    def _selection_rects(self):
        """選択セルを囲む枠。Ctrl選択はセルごと、それ以外は範囲全体を1つの枠にする。"""
        if self.tree is None:
            return []
        cells = self._get_selected_cells()
        self._update_selection_stats(cells)
        boxes = [box for row_id, col_id, _, _ in cells
                 if (box := self.tree.bbox(row_id, col_id))]
        if not boxes:
            return []
        rects = [(x, y, x + w, y + h) for x, y, w, h in boxes]
        if self._ctrl_mode(self.tree.selection()):
            return rects
        return [(min(r[0] for r in rects), min(r[1] for r in rects),
                 max(r[2] for r in rects), max(r[3] for r in rects))]

    def _update_selection_stats(self, cells):
        if len(cells) < 2:
            self.selection_stats.pack_forget()
            return
        summary = self.month_summary
        selected = [(day, column) for _, _, day, column in cells if summary.confirmed_counts[day, column]]
        values = [summary.daily[cell] for cell in selected]
        count = sum(summary.confirmed_counts[cell] for cell in selected)
        total = sum(values)
        average = total / len(values) if values else 0
        self.selection_stats.configure(text=f'選択 {len(cells)}セル　確定 {len(values)}セル・{count}件　合計 ¥{total:,}'
                                            f'　1セル平均 ¥{average:,.0f}')
        if not self.selection_stats.winfo_manager():
            self.selection_stats.pack(fill='x', padx=15, pady=(0, 5))


    def _on_single_click(self, event):
        """シングルクリックイベントを処理する"""
        if self._suppress_click:
            return
        region = self.tree.identify_region(event.x, event.y)

        col_id = self.tree.identify_column(event.x)
        row_id = self.tree.identify_row(event.y)

        if region == "heading":
            # 見出しのクリックでは選択セルを変えない（+列だけ列追加）
            if self._column_index(col_id) == len(self.get_all_columns()):
                self._add_column()
            return

        if not row_id or not col_id:
            return
        # クリックされた列を記録（コピー＆ペースト・キー操作用）
        self.selected_column_id = col_id
        self._refresh_cell_cursor()

        # Shift+クリックの場合は範囲選択
        if event.state & 0x1 and row_id and col_id:  # Shiftキー
            if self.selection_start_row and self.selection_start_col:
                # 範囲選択を実行
                self._select_range(self.selection_start_row, self.selection_start_col, row_id, col_id)
                # Ctrl選択リストをクリア
                self.ctrl_selected_cells = []
                self.tree.focus(row_id)
                # Treeview標準のShift+クリック（フォーカス行からの範囲）で上書きさせない
                return 'break'

        # Ctrl+クリックの場合は個別選択モード
        if event.state & 0x4 and row_id and col_id:  # Ctrlキー
            # このセルをCtrl選択リストに追加（重複チェック）
            cell_tuple = (row_id, col_id)
            if cell_tuple in self.ctrl_selected_cells:
                # 既に選択されている場合は削除（トグル）
                self.ctrl_selected_cells.remove(cell_tuple)
            else:
                # 新規追加
                self.ctrl_selected_cells.append(cell_tuple)
            # 行の選択表示をセル選択と一致させ、Treeview標準の行トグルは止める。
            # （同じ行の別セルをCtrl+クリックした時に行が選択解除されるのを防ぐ）
            rows = list(dict.fromkeys(row for row, _ in self.ctrl_selected_cells))
            self.tree.selection_set(rows)
            if self.ctrl_selected_cells:
                row_id, self.selected_column_id = self.ctrl_selected_cells[-1]
                self.selection_start_row, self.selection_start_col = self.ctrl_selected_cells[0]
            else:
                self.selection_start_row = self.selection_start_col = self.selected_column_id = None
            self.tree.focus(row_id)
            return 'break'

        # 通常のクリック（Shift/Ctrl押下なし）の場合
        if row_id and col_id:
            # 範囲選択の開始点を記録
            self.selection_start_row = row_id
            self.selection_start_col = col_id
            # Ctrl選択リストをクリア
            self.ctrl_selected_cells = [(row_id, col_id)]

    def _select_range(self, start_row_id, start_col_id, end_row_id, end_col_id):
        """
        開始セルと終了セルの間の矩形範囲を選択する

        Args:
            start_row_id: 開始行ID
            start_col_id: 開始列ID（"#1", "#2"など）
            end_row_id: 終了行ID
            end_col_id: 終了列ID
        """
        items = self.tree.get_children()

        # 行のインデックスを取得
        try:
            start_row_idx = items.index(start_row_id)
            end_row_idx = items.index(end_row_id)
        except ValueError:
            return

        # 列のインデックスを取得
        start_col_idx = int(start_col_id[1:]) - 1
        end_col_idx = int(end_col_id[1:]) - 1

        # 開始と終了を正規化（小さい方が先）
        if start_row_idx > end_row_idx:
            start_row_idx, end_row_idx = end_row_idx, start_row_idx
        if start_col_idx > end_col_idx:
            start_col_idx, end_col_idx = end_col_idx, start_col_idx

        # 範囲内のすべての行を選択
        selected_rows = []
        for i in range(start_row_idx, end_row_idx + 1):
            if i < len(items):
                selected_rows.append(items[i])

        # Treeviewの選択を更新
        self.tree.selection_set(selected_rows)

    def _on_double_click(self, event):
        """ダブルクリックイベントを処理する"""
        col_id = self.tree.identify_column(event.x)
        region = self.tree.identify_region(event.x, event.y)
        if region == "heading":
            col_index = self._column_index(col_id)
            if col_index is None:
                return
            all_columns = self.get_all_columns()
            if col_index == len(all_columns):  # +ボタン
                self._add_column()
            elif col_index >= len(DefaultColumns.ITEMS):  # カスタム列
                self._edit_column_name(col_index)
            return

        row_id = self.tree.identify_row(event.y)
        if row_id == 'total':
            column = self._column_index(col_id)
            if column and 0 < column < len(self.get_all_columns()):
                self._open_spending(column)
            return 'break'
        self._open_transaction_dialog(row_id, col_id, wait=True)

    def _transaction_target(self, row_id, col_id):
        """編集可能なセルから（データキー、表示分類名）を取得する。"""
        if not row_id or not col_id:
            return None
        if row_id not in self._day_rows():
            return None  # 合計行
        column = self._column_index(col_id)
        if column is None or not 0 < column < len(self.get_all_columns()):
            return None
        day = self._row_day(row_id)
        if day is None:
            return None
        column_name = self.tree.heading(col_id, "text")
        key = f"{self.current_year}-{self.current_month}-{day}-{column}"
        return key, column_name

    def _open_transaction_dialog(self, row_id, col_id, wait=False):
        target = self._transaction_target(row_id, col_id)
        if target is None:
            return
        dialog = TransactionDialog(self.root, self, *target)
        if wait:
            self.root.wait_window(dialog)
            if self.tree:
                self.tree.focus_set()
                self._refresh_cell_cursor()

    def _on_right_click(self, event):
        """右クリックイベントを処理する"""
        region = self.tree.identify_region(event.x, event.y)

        # ヘッダー以外（セル）での右クリックの場合、コピペメニューを表示
        if region != "heading":
            # クリック位置の行と列を選択状態にする
            row_id = self.tree.identify_row(event.y)
            col_id = self.tree.identify_column(event.x)

            if row_id and col_id:
                # 選択範囲外を右クリックした場合だけ、そのセルを選び直す。
                # （古いCtrl選択が残って別セルを削除するのを防ぐ）
                selected = {(cell[0], cell[1]) for cell in self._get_selected_cells()}
                if (row_id, col_id) not in selected:
                    self.tree.selection_set(row_id)
                    self.tree.focus(row_id)
                    self.selected_column_id = col_id
                    self.selection_start_row = row_id
                    self.selection_start_col = col_id
                    self.ctrl_selected_cells = [(row_id, col_id)]

                # コンテキストメニュー作成
                cell_menu = tk.Menu(self.root, tearoff=0)
                for title, stack, shortcut, command in (
                        ('元に戻す', self.undo_stack, 'Ctrl+Z', self._undo),
                        ('やり直す', self.redo_stack, 'Ctrl+Y', self._redo)):
                    target = self.history_text(stack[-1]) if stack else ''
                    cell_menu.add_command(label=f'{title}　{target}', accelerator=shortcut, command=command,
                                          state='normal' if stack else 'disabled')
                cell_menu.add_separator()
                cell_menu.add_command(label="切り取り (Ctrl+X)", command=self._cut_cells)
                cell_menu.add_command(label="コピー (Ctrl+C)", command=self._copy_cells)
                cell_menu.add_command(label="貼り付け (Ctrl+V)", command=self._paste_cells)
                cell_menu.add_separator()
                cell_menu.add_command(label="削除 (Delete)", command=self._delete_cells)
                cell_menu.post(event.x_root, event.y_root)
            return

        col_id = self.tree.identify_column(event.x)
        if not col_id:
            return

        col_index = int(col_id[1:]) - 1
        all_columns = self.get_all_columns()

        # 右クリックメニューを再作成
        self.column_context_menu = tk.Menu(self.root, tearoff=0)

        # カスタム列の場合は編集・削除オプションを追加
        if len(all_columns) > col_index >= len(DefaultColumns.ITEMS):
            self.selected_column_index = col_index
            self.column_context_menu.add_command(label="列名を編集", command=self._edit_column_name)
            self.column_context_menu.add_separator()
            self.column_context_menu.add_command(label="列を削除", command=self._delete_column)
            self.column_context_menu.add_separator()

        # すべての列で列幅リセットを利用可能
        self.column_context_menu.add_command(label="全ての列幅をリセット",
                                             command=self._reset_all_column_widths)

        self.column_context_menu.post(event.x_root, event.y_root)

    def _on_mousewheel(self, event):
        """マウスホイールイベントを処理する"""
        if event.state & 0x4:  # Ctrlキーが押されている
            self.tree.xview_scroll(int(-1 * (event.delta / 120)), "units")
        else:
            self.tree.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _on_space_key(self, event):
        """選択中のセルの明細をSpace・Enter・F2で開く。"""
        row_id = self.tree.focus()
        if row_id and row_id in self.tree.selection():
            self._open_transaction_dialog(row_id, self.selected_column_id, wait=True)
        return 'break'

    def _reset_all_column_widths(self):
        """指定された列の幅をデフォルトにリセットする"""
        all_columns = self.get_all_columns() + ["+"]
        for i, col_name in enumerate(all_columns):
            col_id = f"#{i + 1}"
            if col_name in self.default_column_widths:
                self.tree.column(col_id, width=self.default_column_widths[col_name])

    def _add_column(self):
        """新しい列を追加する"""
        self._show_column_dialog()

    def _recreate_treeview(self):
        """Treeviewを再作成する"""
        if self.tree:
            self.root.dialog_views['main'] = column_widths(self.tree)
            self.tree = None
            self._shown_period = None
            self._create_treeview(self.tree_section)

    def _edit_column_name(self, col_index=None):
        """カスタム列の名前を編集する"""
        if col_index is None:
            col_index = getattr(self, 'selected_column_index', None)

        if col_index is None or col_index < len(DefaultColumns.ITEMS):
            return

        custom_index = col_index - len(DefaultColumns.ITEMS)
        if custom_index >= len(self.data_manager.custom_columns):
            return

        self._show_column_dialog(self.data_manager.custom_columns[custom_index])

    def _show_column_dialog(self, old_name=None):
        """新規列の追加と既存列の名前変更に同じ入力欄を使う。"""
        editing = old_name is not None
        title = '列名の編集' if editing else '列の追加'
        dialog = BaseDialog(self.root, title, DialogConfig.COLUMN_EDIT_WIDTH, DialogConfig.COLUMN_EDIT_HEIGHT)
        dialog.resizable(False, False)
        body = ttk.Frame(dialog, style='Form.TFrame', padding=16)
        body.pack(fill='both', expand=True)
        ttk.Label(body, text='新しい列名', style='Form.TLabel').pack(anchor='w')
        entry = ttk.Entry(body, font=('Yu Gothic UI', 11), width=28)
        entry.pack(fill='x', pady=(6, 16))
        if editing:
            entry.insert(0, old_name)
            entry.select_range(0, tk.END)

        def on_ok():
            new_name = entry.get().strip()
            if editing and (not new_name or new_name == old_name):
                dialog.destroy()
                return
            if not new_name:
                messagebox.showwarning('警告', '列名を入力してください。', parent=dialog)
                return
            if new_name in self.get_all_columns() or new_name in ('+', '収入', 'すべて', '支出のみ'):
                messagebox.showwarning('警告', 'その列名は既に存在します。', parent=dialog)
                return
            try:
                if editing:
                    self.data_manager.edit_custom_column(old_name, new_name)
                else:
                    self.data_manager.add_custom_column(new_name)
            except OSError as error:
                messagebox.showerror('列名の保存エラー' if editing else '列の追加エラー', str(error), parent=dialog)
                return
            dialog.destroy()
            self._recreate_treeview()
            self._show_month(self.current_month)

        buttons = ttk.Frame(body, style='Form.TFrame')
        buttons.pack(side='bottom', anchor='e')
        ttk.Button(buttons, text='保存' if editing else '追加', style='Primary.Form.TButton',
                   command=on_ok).pack(side='left', padx=(0, 8))
        ttk.Button(buttons, text='キャンセル', style='Secondary.Form.TButton', command=dialog.destroy).pack(side='left')
        entry.bind('<Return>', lambda e: on_ok())
        dialog.show_ready(entry)

    def _delete_column(self):
        """カスタム列を削除する"""
        col_index = getattr(self, 'selected_column_index', None)
        if col_index is None or col_index < len(DefaultColumns.ITEMS):
            return

        custom_index = col_index - len(DefaultColumns.ITEMS)
        if custom_index >= len(self.data_manager.custom_columns):
            return

        col_name = self.data_manager.custom_columns[custom_index]

        # 削除確認ダイアログ
        if messagebox.askyesno("確認", f"列 '{col_name}' を削除しますか?\n※この列のデータもすべて削除されます。"):
            try:
                self.data_manager.remove_custom_column(col_name)
            except OSError as error:
                messagebox.showerror('分類の削除エラー', str(error), parent=self.root)
                return
            # 列番号を保持したUndoやセル選択は削除後には安全に適用できない。
            self.undo_stack.clear()
            self.redo_stack.clear()
            self.ctrl_selected_cells.clear()
            self.selection_start_row = self.selection_start_col = None
            self.selected_column_id = None

            # Treeviewを再作成して変更を反映
            self._recreate_treeview()
            self._show_month(self.current_month)


    def _get_selected_cells(self):
        """現在の単一・矩形・Ctrl選択を共通のセル情報 (行ID, 列ID, 日, 列) へ変換する。"""
        selected_items = self.tree.selection()
        if not selected_items:
            return []
        column_count = len(self.get_all_columns())

        if self._ctrl_mode(selected_items):
            candidates = list(self.ctrl_selected_cells)
        elif (self.selection_start_col and self.selected_column_id
              and self.selection_start_row in selected_items):
            # 開始セルから現在セルまでの矩形（1行で複数列の場合も含む）
            start = self._column_index(self.selection_start_col)
            end = self._column_index(self.selected_column_id)
            if start is None or end is None:
                return []
            candidates = [
                (row_id, f"#{column + 1}")
                for row_id in selected_items
                for column in range(min(start, end), max(start, end) + 1)
            ]
        else:
            if not self.selected_column_id:
                return []
            candidates = [(row_id, self.selected_column_id) for row_id in selected_items]

        cells = []
        for row_id, col_id in candidates:
            column = self._column_index(col_id)
            if column is None or not 0 < column < column_count:
                continue
            day = self._row_day(row_id)
            if day is not None:
                cells.append((row_id, col_id, day, column))
        return cells

    @staticmethod
    def _column_index(column_id):
        """Treeviewの列ID（#1など）を0始まりの列番号へ変換する。"""
        try:
            return int(column_id[1:]) - 1
        except (TypeError, ValueError, IndexError):
            return None

    @staticmethod
    def _row_day(row_id):
        return int(row_id) if row_id and row_id.isdecimal() else None

    def _copy_cells(self, event=None):
        """
        選択されたセルをコピー（確認なし）
        """
        cells = self._get_selected_cells()
        if not cells:
            return

        # データを収集
        copy_data = []
        for _, _, day, col_idx in cells:
            dict_key = f"{self.current_year}-{self.current_month}-{day}-{col_idx}"
            data_list = self.data_manager.get_transaction_data(dict_key)

            # セルの位置情報と合わせて保存
            copy_data.append({
                'day': day,
                'col_idx': col_idx,
                'data': data_list if data_list else [],
            })

        # JSON形式でクリップボードに保存
        self.root.clipboard_clear()
        if copy_data:
            json_str = json.dumps(copy_data, ensure_ascii=False)
            self.root.clipboard_append(json_str)

    def _cut_cells(self, event=None):
        """選択セルをコピーし、保存できた場合だけ切り取り履歴を追加する。"""
        cells = self._get_selected_cells()
        if cells:
            try:
                self.data_manager.ensure_writable([(self.current_year, self.current_month)])
                for _, _, day, column in cells:
                    key = f'{self.current_year}-{self.current_month}-{day}-{column}'
                    copied_rows(self.data_manager.get_transaction_data(key))
            except (ValueError, OSError) as error:
                messagebox.showwarning('切り取りエラー', str(error), parent=self.root)
                return
            self._copy_cells()
            self._clear_cells(cells, 'cut', '切り取りエラー')

    def _clear_cells(self, cells, action, error_title):
        changes = {
            f"{self.current_year}-{self.current_month}-{day}-{column}": []
            for _, _, day, column in cells
        }
        changes = {key: [] for key in changes if self.data_manager.get_transaction_data(key)}
        if action == 'delete' and changes:
            rows = [row for key in changes for row in self.data_manager.get_transaction_data(key)]
            if len(rows) > 1 and not messagebox.askyesno(
                    '明細を削除', f'{self.current_year}年{self.current_month}月の{len(changes)}セル・'
                    f'{len(rows)}件を削除しますか？\n確定支出 {sum(map(cash_amount, rows)):,}円　'
                    f'未確定 {sum(map(is_pending, rows))}件', default='no', parent=self.root):
                return
        self._apply_cell_changes(changes, action, error_title)

    def _apply_cell_changes(self, changes, action, error_title):
        """保存・Undo記録・表示更新の順序を全セル操作で統一する。"""
        if not changes:
            return False
        try:
            previous = self.data_manager.apply_transaction_changes(changes)
        except OSError as error:
            messagebox.showerror(error_title, str(error), parent=self.root)
            return False
        self._save_undo_state(action, previous)
        self._show_month(self.current_month)
        return True

    def _replace_cell_transactions(self, day, column, rows):
        """1セルの明細を貼り付ける。"""
        key = f"{self.current_year}-{self.current_month}-{day}-{column}"
        return self._paste_changes({key: rows})

    def _paste_changes(self, changes):
        if not changes:
            return False
        try:
            self.data_manager.ensure_writable([(self.current_year, self.current_month)])
        except OSError as error:
            messagebox.showwarning('貼り付けエラー', str(error), parent=self.root)
            return False
        existing = {key: self.data_manager.get_transaction_data(key) for key in changes}
        conflicts = sum(bool(rows) for rows in existing.values())
        mode = 'replace'
        if conflicts:
            prompt = BaseDialog(self.root, '貼り付け方法', 440, 145)
            prompt.resizable(False, False)
            prompt.result = None
            body = ttk.Frame(prompt, style='Form.TFrame', padding=16)
            body.pack(fill='both', expand=True)
            ttk.Label(body, text=f'貼り付け先の{conflicts}セルに明細があります。',
                      style='Form.TLabel', font=('Yu Gothic UI', 11, 'bold')).pack(anchor='w')
            ttk.Label(body, text='上書きすると、そのセルの既存明細はすべて置き換わります。',
                      style='Form.TLabel', wraplength=420).pack(anchor='w', pady=(6, 16))
            buttons = ttk.Frame(body, style='Form.TFrame')
            buttons.pack(side='bottom', anchor='e')

            def choose(value):
                prompt.result = value
                prompt.destroy()

            ttk.Button(buttons, text='追加', style='Primary.Form.TButton',
                       command=lambda: choose('append')).pack(side='left')
            ttk.Button(buttons, text='上書き', style='Danger.Form.TButton',
                       command=lambda: choose('replace')).pack(side='left', padx=8)
            ttk.Button(buttons, text='キャンセル', style='Secondary.Form.TButton',
                       command=prompt.destroy).pack(side='left')
            prompt.bind('<Control-Return>', lambda e: choose('append'))
            prompt.show_ready()
            self.root.wait_window(prompt)
            mode = prompt.result
            if not mode:
                return False
        ids = {}
        changes = {key: (existing[key] if mode == 'append' else []) + copied_rows(rows, ids)
                   for key, rows in changes.items()}
        return self._apply_cell_changes({key: rows for key, rows in changes.items() if rows != existing[key]},
                                        'paste', '貼り付けエラー')

    def _paste_cell_block(self, base_day, base_column, cells):
        """コピー元の相対位置を保って複数セルを貼り付ける。"""
        if not cells:
            return
        first_day = min(cell['day'] for cell in cells)
        first_column = min(cell['col_idx'] for cell in cells)
        column_count = len(self.get_all_columns())
        days_in_month = self.get_days_in_month()
        changes = {}
        for cell in cells:
            day = base_day + cell['day'] - first_day
            column = base_column + cell['col_idx'] - first_column
            # 収入（日=0）は詳細画面の行コピーで扱う
            if not 1 <= day <= days_in_month or not 0 < column < column_count:
                messagebox.showwarning('貼り付け中止', '貼り付け範囲が表からはみ出します。開始セルを変更してください。'
                                       '\n直前の切り取りは Ctrl+Z で取り消せます。', parent=self.root)
                return
            key = f"{self.current_year}-{self.current_month}-{day}-{column}"
            changes[key] = cell['data']
        self._paste_changes(changes)

    def _paste_cells(self, event=None):
        """
        クリップボードの内容をセルに貼り付け
        相対位置を保持したまま貼り付け

        貼り付け先：選択されたセルのうち、最も左上（行最小、列最小）のセルを基準とする
        """
        try:
            clipboard_text = self.root.clipboard_get()
        except tk.TclError:
            return

        selected_cells = self._get_selected_cells()
        if not selected_cells:
            if self._column_index(self.selected_column_id) == 0:
                messagebox.showwarning(
                    '貼り付けエラー', '日付列には金額を貼り付けできません。',
                    parent=self.root,
                )
            return
        item_order = {item: index for index, item in enumerate(self.tree.get_children())}
        _, _, base_day, base_col_idx = min(
            selected_cells,
            key=lambda cell: (item_order.get(cell[0], len(item_order)), cell[3]),
        )

        try:
            paste_kind, paste_data = decode_clipboard(clipboard_text)
        except (TypeError, ValueError) as error:
            messagebox.showwarning('貼り付けエラー', str(error), parent=self.root)
            return
        if paste_kind in (PLAIN_AMOUNT, DETAIL_ROWS):
            self._replace_cell_transactions(base_day, base_col_idx, paste_data)
        elif paste_kind == CELL_BLOCK:
            self._paste_cell_block(base_day, base_col_idx, paste_data)

    def _delete_cells(self, event=None):
        """選択されたセルを削除する。"""
        cells = self._get_selected_cells()
        if cells:
            self._clear_cells(cells, 'delete', '削除エラー')

    def history_text(self, entry):
        cells = entry['cells']
        if not cells:
            return ''
        key = cells[0][0]
        year, month, day, _ = self.data_manager._parse_key(key)
        date = f'{year}/{month:02}' + (f'/{day:02}' if day else '')
        category = self.data_manager.category_of_key(key) or ''
        return f'{date} {category}' + (f' ほか{len(cells) - 1}セル' if len(cells) > 1 else '')

    def _save_undo_state(self, action_type, cells_data):
        """
        操作前の状態をundo stackに保存

        Args:
            action_type: 'cut', 'paste', 'delete'のいずれか
            cells_data: [(dict_key, old_data), ...] の形式
        """
        undo_entry = {
            'action': action_type,
            'cells': cells_data,
            # 操作直後のセル内容。Undo時に一致しなければ後から変更されている。
            'after': {key: copy.deepcopy(self.data_manager.get_transaction_data(key))
                      for key, _ in cells_data},
            'year': self.current_year,
            'month': self.current_month
        }

        self.redo_stack = []
        self.undo_stack.append(undo_entry)

        # 最大保持数を超えたら古いものから削除
        if len(self.undo_stack) > self.max_undo_count:
            self.undo_stack.pop(0)

    def _undo(self, event=None):
        return MainWindow._replay(self, redo=False)

    def _redo(self, event=None):
        return MainWindow._replay(self, redo=True)

    def _replay(self, redo):
        source, target = (self.redo_stack, self.undo_stack) if redo else (self.undo_stack, self.redo_stack)
        if not source:
            return
        entry = source[-1]
        if isinstance(self, MainWindow) and self.root.grab_current() is None:
            periods = {self.data_manager._parse_key(key)[:2] for key, _ in entry['cells']}
            if periods - {(self.current_year, self.current_month)}:
                if not messagebox.askyesno('別の月の操作', f'{self.history_text(entry)}\n表示月以外の明細も変更しますか？',
                                           parent=self.root, default='no'):
                    return
        before = {key: rows or [] for key, rows in entry['cells']}
        expected, changes = (before, entry['after']) if redo else (entry['after'], before)
        title = 'やり直し' if redo else '元に戻す'
        if any(self.data_manager.get_transaction_data(key) != rows for key, rows in expected.items()):
            source.pop()
            messagebox.showwarning(title, '同じセルに別の変更があります。後の変更を保護するため中止しました。',
                                   parent=self.root)
            return
        try:
            self.data_manager.apply_transaction_changes(changes)
        except OSError as error:
            messagebox.showerror(title, str(error), parent=self.root)
            return
        target.append(source.pop())
        self.current_year = entry['year']
        self.current_month = entry['month']
        self._update_month_buttons()
        self._show_month(self.current_month)
