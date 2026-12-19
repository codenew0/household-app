# ui/base_dialog.py
"""
ダイアログの基底クラス
すべてのダイアログで共通の機能を提供
"""
import tkinter as tk
from tkinter import ttk
from config import DialogConfig
from ui.form_widgets import FORM_BG, apply_form_style, setup_form_styles
from utils import window_state


def restore_widths(tree, widths):
    if isinstance(widths, dict):
        for key in tree['columns']:
            width = widths.get(key)
            if type(width) is int and 25 <= width <= 3000:
                tree.column(key, width=width)


def column_widths(tree):
    return {key: tree.column(key, 'width') for key in tree['columns']}


class BaseDialog(tk.Toplevel):
    """
    すべてのダイアログの基底クラス。
    
    共通の初期化処理(中央配置、モーダル設定など)を提供し、
    各ダイアログクラスはこのクラスを継承することで、
    一貫したUIと動作を実現する。
    """
    
    def __init__(self, parent, title, width=None, height=None):
        """
        ダイアログの基本設定を行う。
        
        Args:
            parent: 親ウィンドウ
            title: ダイアログのタイトル
            width: ダイアログの幅(デフォルト: DialogConfig.DEFAULT_WIDTH)
            height: ダイアログの高さ(デフォルト: DialogConfig.DEFAULT_HEIGHT)
        """
        parent = parent.winfo_toplevel()
        super().__init__(parent)
        # 子クラスによる部品生成・サイズ変更が終わるまで表示しない。
        self.withdraw()
        self.title(title)
        setup_form_styles(self)
        self.configure(bg=FORM_BG)
        
        # デフォルトサイズの設定
        if width is None:
            width = DialogConfig.DEFAULT_WIDTH
        if height is None:
            height = DialogConfig.DEFAULT_HEIGHT
        
        # 位置は部品生成後に最終サイズで決める。
        self.geometry(f"{width}x{height}")
        self.minsize(int(width * DialogConfig.MIN_SIZE_RATIO), int(height * 0.67))
        
        # モーダルダイアログとして設定
        self.transient(parent)
        self.resizable(True, True)
        self.bind('<Escape>', lambda event: self.destroy() or 'break')
        views = getattr(self._root(), 'dialog_views', {})
        self.view_state = views.setdefault(type(self).__name__, {})
        self._view_tables = {}
        self._remember_view = False
        self._jobs = set()

    def schedule(self, milliseconds, callback, *args):
        """OCR・メールなど、画面を閉じた後には実行しないコールバック。"""
        def run():
            self._jobs.discard(job)
            callback(*args)
        job = self.after(milliseconds, run)
        self._jobs.add(job)

    def _prepare_widgets(self, parent):
        for widget in parent.winfo_children():
            if isinstance(widget, tk.Toplevel) or getattr(widget, 'preserve_styles', False):
                continue
            apply_form_style(widget)
            if self._remember_view and isinstance(widget, ttk.Treeview):
                key = 'columns:' + str(len(self._view_tables))
                self._view_tables[key] = widget
                restore_widths(widget, self.view_state.get(key))
            else:
                self._prepare_widgets(widget)

    def destroy(self):
        for job in self._jobs:
            self.after_cancel(job)
        self._jobs.clear()
        if self._remember_view and self.winfo_exists():
            if self.state() == 'normal' and self.winfo_width() > 1:
                self.view_state['size'] = [self.winfo_width(), self.winfo_height()]
            for key, tree in self._view_tables.items():
                if tree.winfo_exists():
                    self.view_state[key] = column_widths(tree)
        super().destroy()

    def show_ready(self, initial_focus=None, modal=True):
        """各ダイアログの初期化末尾で呼び、完成した画面だけを表示する。"""
        # after_idleだと構築途中のupdate_idletasksでも発火するため、
        # 表示タイミングは子クラスが明示する（図表の初期描画など）。
        self._remember_view = any(self.resizable())
        self._prepare_widgets(self)
        self.update_idletasks()
        size = self.view_state.get('size') if self._remember_view else None
        if not (isinstance(size, list) and len(size) == 2 and all(type(n) is int and n > 0 for n in size)):
            size = (self.winfo_width(), self.winfo_height())
            if min(size) <= 1:
                size = [int(n) for n in self.geometry().split('+')[0].split('x')]
        # 固定ダイアログは拡大表示でも操作ボタンまで収まる大きさにする。
        if not self._remember_view:
            size = max(size[0], self.winfo_reqwidth()), max(size[1], self.winfo_reqheight())
        self._center_on_parent(*size)
        self.update_idletasks()
        self.deiconify()
        if modal:
            self.grab_set()
        self.lift()
        (initial_focus if initial_focus is not None else self).focus_set()
    
    def _center_on_parent(self, width, height):
        """
        ダイアログを親ウィンドウの中央に配置する。
        
        画面中央ではなく、直接の親ウィンドウの中央を基準にする。
        """
        # 親ウィンドウの位置とサイズを取得
        parent_x = self.master.winfo_x()
        parent_y = self.master.winfo_y()
        parent_w = self.master.winfo_width()
        parent_h = self.master.winfo_height()
        
        # 中央配置の計算
        x = parent_x + (parent_w - width) // 2
        y = parent_y + (parent_h - height) // 2
        
        # ダイアログの位置とサイズを設定
        area = window_state.work_area(self, (parent_x, parent_y, parent_x + parent_w, parent_y + parent_h))
        minimum = self.minsize()
        width, height, x, y = window_state.fit(width, height, x, y, area, minimum)
        self.minsize(min(width, minimum[0]), min(height, minimum[1]))
        self.geometry(f"{width}x{height}+{x}+{y}")
