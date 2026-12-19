"""共通の配色、固定フッター、支払方法の選択部品。"""
import tkinter as tk
from tkinter import ttk


FORM_BG = '#f5f7fb'
FORM_FONT = ('Yu Gothic UI', 10)


def setup_form_styles(widget):
    """同じTkテーマを使うダイアログ間でスタイルを共有する。"""
    style = ttk.Style(widget)
    if style.configure('Form.TFrame', 'background') == FORM_BG:
        return
    style.configure('Form.TFrame', background=FORM_BG)
    style.configure('Form.TLabel', background=FORM_BG, foreground='#334155', font=FORM_FONT)
    style.configure('Heading.Form.TLabel', foreground='#0f172a', font=(*FORM_FONT, 'bold'))
    style.configure('Muted.Form.TLabel', foreground='#475569')
    style.configure('Form.TLabelframe', background=FORM_BG, bordercolor='#cbd5e1',
                    lightcolor=FORM_BG, darkcolor=FORM_BG, relief='solid', borderwidth=1)
    style.configure('Form.TLabelframe.Label', background=FORM_BG, foreground='#1e293b',
                    font=(*FORM_FONT, 'bold'))
    style.configure('Form.TCheckbutton', background=FORM_BG, foreground='#334155', font=FORM_FONT)
    style.map('Form.TCheckbutton', background=[('active', '#e2e8f0')],
              foreground=[('disabled', '#64748b')])
    for kind in ('TEntry', 'TCombobox', 'TSpinbox'):
        key = 'Form.' + kind
        style.configure(key, foreground='#1e293b', fieldbackground='white', background='white',
                        bordercolor='#cbd5e1', lightcolor='white', darkcolor='white',
                        arrowcolor='#475569', padding=(5, 4))
        style.map(key, fieldbackground=[('disabled', '#e2e8f0'), ('readonly', 'white')],
                  foreground=[('disabled', '#64748b')], bordercolor=[('focus', '#2563eb')],
                  background=[('active', '#eff6ff'), ('readonly', 'white')])
    # タブ自体はNotebookのままにし、キーボード移動・無効状態を維持する。
    style.configure('Form.TNotebook', background=FORM_BG, borderwidth=0, tabmargins=0,
                    lightcolor=FORM_BG, darkcolor=FORM_BG, bordercolor=FORM_BG)
    style.configure('Form.TNotebook.Tab', padding=(13, 8), font=(*FORM_FONT, 'bold'),
                    background='#e2e8f0', foreground='#334155')
    style.map('Form.TNotebook.Tab',
              background=[('disabled', FORM_BG), ('selected', '#2563eb'), ('active', '#dbeafe')],
              foreground=[('disabled', '#64748b'), ('selected', 'white')],
              padding=[('selected', (13, 8))], expand=[('selected', 0)])
    # clamの立体枠の代わりに、同じ高さのフラットなタブを描く。
    style.layout('Form.TNotebook.Tab', [
        ('Notebook.fill', {'sticky': 'nswe', 'children': [
            ('Notebook.padding', {'sticky': 'nswe', 'children': [
                ('Notebook.focus', {'sticky': 'nswe', 'children': [
                    ('Notebook.label', {'sticky': 'nswe'})]})]})]})])
    for direction in ('Horizontal', 'Vertical'):
        key = f'Form.{direction}.TScrollbar'
        style.configure(key, background='#cbd5e1', troughcolor='#f1f5f9', arrowcolor='#475569',
                        bordercolor='#f1f5f9', lightcolor='#cbd5e1', darkcolor='#cbd5e1', gripcount=0)
        style.map(key, background=[('pressed', '#64748b'), ('active', '#94a3b8')])
    style.configure('Form.Treeview.Heading', background='#e2e8f0', foreground='#334155',
                    font=(*FORM_FONT, 'bold'), relief='flat', padding=(4, 6),
                    bordercolor='#cbd5e1', lightcolor='#e2e8f0', darkcolor='#e2e8f0')
    style.map('Form.Treeview.Heading', background=[('active', '#cbd5e1')])
    style.configure('Form.Treeview', fieldbackground='white', background='white',
                    bordercolor='#cbd5e1', lightcolor='white', darkcolor='white')
    style.map('Form.Treeview', background=[('selected', '#dbeafe')],
              foreground=[('selected', '#1e3a8a')])
    style.configure('Form.TRadiobutton', background='white', foreground='#334155',
                    font=FORM_FONT, padding=(12, 9), indicatormargin=(0, 0, 8, 0))
    style.map('Form.TRadiobutton', background=[('selected', '#dbeafe'), ('active', '#eff6ff')],
              foreground=[('selected', '#1e40af')], indicatorbackground=[('selected', '#2563eb')])
    style.map('Warning.Form.TRadiobutton', background=[('selected', '#fee2e2'), ('active', '#fff1f2')],
              foreground=[('selected', '#991b1b')], indicatorbackground=[('selected', '#dc2626')])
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
    style.configure('Period.Form.TButton', background='white', foreground='#1e293b',
                    font=(*FORM_FONT, 'bold'), padding=(12, 8), borderwidth=0, relief='flat')
    style.map('Period.Form.TButton', background=[('active', '#dbeafe'), ('focus', '#e0ecff')],
              foreground=[('active', '#1d4ed8')])


def scrollable_form(dialog, split_image=False):
    """フッター領域を先に確保し、長いフォームだけをスクロールさせる。"""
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
    canvas = tk.Canvas(viewport, bg=FORM_BG, highlightthickness=0)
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


def apply_form_style(widget):
    """個別に指定されたスタイルはそのままにして、未指定の部品だけを統一する。"""
    if not isinstance(widget, ttk.Widget) or widget.cget('style'):
        return
    kind = widget.winfo_class()
    if kind == 'TButton':
        widget.configure(style='Secondary.Form.TButton')
    elif kind == 'TScrollbar':
        widget.configure(style=f"Form.{str(widget['orient']).title()}.TScrollbar")
    elif kind in ('TFrame', 'TLabel', 'TCheckbutton', 'TRadiobutton', 'TLabelframe',
                  'TNotebook', 'TEntry', 'TCombobox', 'TSpinbox', 'Treeview'):
        widget.configure(style='Form.' + kind)


def manage_payment_methods(parent, manager):
    from ui.payment_methods_dialog import PaymentMethodsDialog
    dialog = PaymentMethodsDialog(parent, manager)
    parent.wait_window(dialog)
    if parent.winfo_exists():
        parent.grab_set()


class PaymentMethodPicker(ttk.Frame):
    def __init__(self, parent, manager):
        super().__init__(parent, style='Form.TFrame')
        self.manager = manager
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
