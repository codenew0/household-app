"""共通の配色、固定フッター、支払方法の選択部品。"""
import tkinter as tk
from tkinter import ttk
from ui.payment_methods_dialog import PaymentMethodsDialog  # 締め日・引落日の設定を含む


def setup_form_styles(widget):
    style = ttk.Style(widget)
    style.configure('Form.TFrame', background='#f5f7fb')
    style.configure('Form.TLabel', background='#f5f7fb', foreground='#334155', font=('Yu Gothic UI', 10))
    style.configure('Form.TCheckbutton', background='#f5f7fb', foreground='#334155', font=('Yu Gothic UI', 10))
    for name, bg, fg, hover in (
            ('Primary', '#2563eb', '#ffffff', '#1d4ed8'),
            ('Secondary', '#e2e8f0', '#1e293b', '#cbd5e1'),
            ('Danger', '#fee2e2', '#b91c1c', '#fecaca'),
            ('Toolbar', '#334155', '#f8fafc', '#475569')):
        key = name + '.Form.TButton'
        style.configure(key, background=bg, foreground=fg, padding=(16, 9),
                        font=('Yu Gothic UI', 10, 'bold'), borderwidth=0, relief='flat')
        style.map(key, background=[('disabled', '#e2e8f0'), ('active', hover)],
                  foreground=[('disabled', '#94a3b8'), ('active', fg)])
    # 狭い場所に置く小さいボタン（余白が大きいと文字が隠れるため）
    style.configure('Small.Form.TButton', background='#e2e8f0', foreground='#1e293b', padding=(8, 3),
                    font=('Yu Gothic UI', 9), borderwidth=0, relief='flat')
    style.map('Small.Form.TButton', background=[('active', '#cbd5e1')])


def scrollable_form(dialog, split_image=False):
    """フッター領域を先に確保し、長いフォームだけをスクロールさせる。"""
    setup_form_styles(dialog)
    dialog.configure(bg='#f5f7fb')
    width = min(1000, dialog.winfo_screenwidth() - 60)
    height = min(800, dialog.winfo_screenheight() - 100)
    dialog.geometry(f'{width}x{height}')
    dialog.minsize(min(720, width), min(460, height))
    footer = ttk.Frame(dialog, style='Form.TFrame', padding=(16, 12))
    footer.pack(side='bottom', fill='x')
    ttk.Separator(dialog).pack(side='bottom', fill='x')
    viewport = ttk.Frame(dialog, style='Form.TFrame')
    viewport.pack(fill='both', expand=True)
    if split_image:
        panes = ttk.Panedwindow(viewport, orient='horizontal')
        panes.pack(fill='both', expand=True)
        dialog.image_panel = ttk.Frame(panes, style='Form.TFrame', width=320)
        right = ttk.Frame(panes, style='Form.TFrame', width=650)
        panes.add(dialog.image_panel, weight=1)
        panes.add(right, weight=2)
        viewport = right
    canvas = tk.Canvas(viewport, bg='#f5f7fb', highlightthickness=0)
    scrollbar = ttk.Scrollbar(viewport, orient='vertical', command=canvas.yview)
    scrollbar.pack(side='right', fill='y')
    canvas.pack(side='left', fill='both', expand=True)
    canvas.configure(yscrollcommand=scrollbar.set)
    body = ttk.Frame(canvas, style='Form.TFrame', padding=(4, 8))
    window = canvas.create_window((0, 0), window=body, anchor='nw')
    body.bind('<Configure>', lambda event: canvas.configure(scrollregion=canvas.bbox('all')))
    canvas.bind('<Configure>', lambda event: canvas.itemconfigure(window, width=event.width))
    def wheel(event):
        if isinstance(event.widget, (ttk.Treeview, ttk.Combobox)):
            return
        canvas.yview_scroll(-int(event.delta / 120), 'units')
    dialog.bind('<MouseWheel>', wheel, add=True)
    dialog.form_canvas = canvas
    return body, footer


def polish_form(widget):
    for child in widget.winfo_children():
        if getattr(child, 'preserve_styles', False):
            continue
        if isinstance(child, ttk.Button):
            text = child.cget('text')
            kind = 'Danger' if '削除' in text else 'Primary' if any(w in text for w in ('保存', '登録', '追加', '読み込む')) else 'Secondary'
            child.configure(style=kind + '.Form.TButton')
        elif isinstance(child, ttk.Frame):
            child.configure(style='Form.TFrame')
        elif isinstance(child, ttk.Label):
            child.configure(style='Form.TLabel')
        elif isinstance(child, ttk.Checkbutton):
            child.configure(style='Form.TCheckbutton')
        polish_form(child)


def manage_payment_methods(parent, manager):
    dialog = PaymentMethodsDialog(parent, manager)
    parent.wait_window(dialog)
    if parent.winfo_exists():
        parent.grab_set()


class PaymentMethodPicker(ttk.Frame):
    def __init__(self, parent, manager):
        super().__init__(parent, style='Form.TFrame')
        self.preserve_styles = True  # polish_form で大きいボタンに変えない
        self.manager = manager
        setup_form_styles(self)
        self.combo = ttk.Combobox(self, state='readonly', width=14, postcommand=self.refresh)
        self.combo.pack(side='left', fill='x', expand=True)
        ttk.Button(self, text='管理', style='Small.Form.TButton',
                   command=self.manage).pack(side='left', padx=(4, 0))
        self.refresh()

    def refresh(self):
        self.combo['values'] = list(dict.fromkeys([''] + self.manager.payment_methods + [self.get()]))

    def manage(self):
        manage_payment_methods(self.winfo_toplevel(), self.manager)
        self.refresh()

    def get(self):
        return self.combo.get()

    def set(self, value):
        self.combo.set(value)
        self.refresh()

    def delete(self, first, last=None):
        self.set('')

    def insert(self, index, value):
        self.set(value)
