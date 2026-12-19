"""入力欄の下に候補を出す自動補完。

- 文字を入力すると、前方一致→部分一致の順に候補を表示する（ひらがな・カタカナ、
  全角・半角、大文字・小文字の違いは無視）。IMEで確定した文字にも反応する。
- ↓↑ で候補を選び、Enter・Tab・クリックで確定、Esc で候補だけ閉じる。
- 候補を選ばないまま次の欄に進んだ時は、入力した文字列をそのまま保つ。
"""
import tkinter as tk
import unicodedata

POLL_MS = 150


def match_key(text):
    """照合用: 全角半角・大文字小文字・ひらがなカタカナ・空白の違いを無視する。"""
    text = unicodedata.normalize('NFKC', str(text or '')).casefold()
    text = ''.join(chr(ord(char) + 0x60) if 'ぁ' <= char <= 'ゖ' else char for char in text)
    return ''.join(text.split())


def rank_candidates(text, source, limit=10):
    """入力に合う候補（前方一致を先、次に部分一致。元の並び順を保つ）。"""
    key = match_key(text)
    if not key or limit <= 0:
        return []
    seen, prefix, contains = set(), [], []
    for value in source:
        value_key = match_key(value)
        if not value or value_key in seen:
            continue
        seen.add(value_key)
        if value_key.startswith(key):
            prefix.append(value)
            if len(prefix) == limit:
                return prefix
        elif len(contains) < limit and key in value_key:
            contains.append(value)
    return (prefix + contains)[:limit]


class Autocomplete:
    def __init__(self, entry, source, bind_keys=False, limit=10, on_accept=None):
        """source(): 候補のリストを返す関数。

        bind_keys=True なら Enter・Tab・Esc もこの部品が処理する（専用の処理が無い入力欄向け）。
        False の場合、呼び出し側が accept()・hide() を使う。
        """
        self.entry = entry
        self.source = source
        self.on_accept = on_accept  # 候補で確定した時に呼ぶ（支払方法の自動入力など）
        self.limit = limit
        self.popup = None
        self.listbox = None
        self.items = []
        self.chosen = False       # ↓↑ やクリックで候補を選んだか
        self.last_text = entry.get()
        entry.bind('<KeyRelease>', self._on_key_release, add=True)
        entry.bind('<Down>', lambda e: self._move(1), add=True)
        entry.bind('<Up>', lambda e: self._move(-1), add=True)
        self._hide_job = None
        self._poll_job = None
        entry.bind('<FocusOut>', self._schedule_hide, add=True)
        entry.bind('<Destroy>', self._dispose, add=True)
        if bind_keys:
            entry.bind('<Return>', lambda e: 'break' if self.accept() else None, add=True)
            entry.bind('<Tab>', lambda e: self.accept(), add=True)
            entry.bind('<Escape>', lambda e: 'break' if self.hide() else None, add=True)
        entry.bind('<FocusIn>', self._poll, add=True)
        self._poll()

    # ---------- 表示 ----------
    @property
    def visible(self):
        return self.popup is not None

    def _poll(self, event=None):
        """IMEで確定した文字は KeyRelease が来ないことがあるため、内容の変化も見る。"""
        if event is not None:
            if self._poll_job is not None:
                return
            self.last_text = self.entry.get()
        self._poll_job = None
        if not self.entry.winfo_exists() or str(self.entry.tk.call('focus')) != str(self.entry):
            return
        if self.entry.get() != self.last_text:
            self.refresh()
        self._poll_job = self.entry.after(POLL_MS, self._poll)

    def _schedule_hide(self, event):
        if self._hide_job:
            self.entry.after_cancel(self._hide_job)
        self._hide_job = self.entry.after(100, self._hide_if_unfocused)

    def _dispose(self, event):
        for job in (self._poll_job, self._hide_job):
            if job:
                self.entry.after_cancel(job)
        self.hide()

    def _on_key_release(self, event):
        if event.keysym in ('Up', 'Down', 'Return', 'KP_Enter', 'Tab', 'Escape', 'Shift_L', 'Shift_R',
                            'Control_L', 'Control_R', 'ISO_Left_Tab'):
            return
        if self.entry.get() != self.last_text:
            self.refresh()

    def refresh(self):
        text = self.entry.get()
        self.last_text = text
        self.items = rank_candidates(text, self.source(), self.limit) if text.strip() else []
        # 入力がそのまま唯一の候補なら出さない
        if not self.items or (len(self.items) == 1 and match_key(self.items[0]) == match_key(text)):
            self.hide()
            return
        self._show()

    def _show(self):
        # 別ウィンドウにするとWindowsがそちらへフォーカスを移し、入力欄の編集が終わってしまう。
        # 入力欄と同じウィンドウの中に重ねて表示する。
        window = self.entry.winfo_toplevel()
        if self.listbox is None:
            self.listbox = tk.Listbox(window, takefocus=0, activestyle='none', exportselection=False,
                                      font=('Yu Gothic UI', 10), bd=1, relief='solid',
                                      selectbackground='#dbeafe', selectforeground='#1e3a8a')
            self.listbox.bind('<ButtonRelease-1>', self._on_click)
            self.popup = self.listbox
        self.listbox.delete(0, 'end')
        self.listbox.insert('end', *self.items)
        self.listbox.configure(height=min(len(self.items), 8))
        self.chosen = False
        self.entry.update_idletasks()
        x = self.entry.winfo_rootx() - window.winfo_rootx()
        y = self.entry.winfo_rooty() - window.winfo_rooty() + self.entry.winfo_height()
        width = max(self.entry.winfo_width(), 180)
        height = self.listbox.winfo_reqheight()
        if y + height > window.winfo_height():  # 下に入らなければ入力欄の上に出す
            y = max(0, y - self.entry.winfo_height() - height)
        x = max(0, min(x, window.winfo_width() - width))
        self.listbox.place(x=x, y=y, width=width, height=height)
        self.listbox.lift()

    def hide(self):
        """候補を閉じる。閉じた場合 True。"""
        if self.listbox is None:
            return False
        try:
            self.listbox.destroy()
        except tk.TclError:
            pass
        self.popup = self.listbox = None
        self.chosen = False
        return True

    def _hide_if_unfocused(self):
        try:
            focus = str(self.entry.tk.call('focus'))
        except tk.TclError:
            return
        if not focus.startswith(str(self.entry)) and focus != str(self.listbox):
            self.hide()

    # ---------- 操作 ----------
    def _move(self, step):
        if not self.visible:
            return None  # 候補が無い時は通常の動作（Comboboxなら一覧を開く）
        current = self.listbox.curselection()
        index = (current[0] + step) if current else (0 if step > 0 else len(self.items) - 1)
        index = max(0, min(index, len(self.items) - 1))
        self.listbox.selection_clear(0, 'end')
        self.listbox.selection_set(index)
        self.listbox.see(index)
        self.chosen = True
        return 'break'

    def _on_click(self, event):
        index = self.listbox.nearest(event.y)
        self.listbox.selection_clear(0, 'end')
        self.listbox.selection_set(index)
        self.chosen = True
        self.accept()
        self.entry.focus_set()

    def accept(self):
        """矢印キーかクリックで明示的に選んだ候補だけを入力欄へ反映する。"""
        if not self.visible or not self.items:
            return False
        current = self.listbox.curselection()
        if not current or not self.chosen or self.entry.get() != self.last_text:
            self.hide()
            return False
        value = self.items[current[0]]
        self.entry.delete(0, 'end')
        self.entry.insert(0, value)
        self.entry.icursor('end')
        self.last_text = value
        self.hide()
        if self.on_accept:
            self.on_accept(value)
        return True
