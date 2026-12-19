"""Treeviewのセル単位の選択枠。

ttk.Treeviewは行単位でしか選択を表示できないため、どのセルが操作対象かを
細い枠線で重ねて表示する。
"""
import tkinter as tk


class CellCursor:
    MAX_BOXES = 60  # Ctrl選択で個別に枠を描く上限

    def __init__(self, tree, rects, color='#ff8c00', width=2):
        """rects() は枠を描く (x0, y0, x1, y1) のリストを返す関数。"""
        self.tree = tree
        self.rects = rects
        self.color = color
        self.width = width
        self.frames = []
        self._placed = []
        self._pending = None
        tree.bind('<Destroy>', self._cancel_refresh, add=True)
        tree.bind('<Configure>', lambda event: self.schedule(), add=True)
        tree.bind('<ButtonRelease-1>', lambda event: self.schedule(), add=True)  # 列幅の変更

    def schedule(self):
        """同じアイドル時間内の複数回の更新要求を1回にまとめる。"""
        if self._pending is None and self.tree.winfo_exists():
            self._pending = self.tree.after_idle(self.refresh)

    def _cancel_refresh(self, event):
        if self._pending is not None:
            self.tree.after_cancel(self._pending)
            self._pending = None

    def refresh(self):
        self._pending = None
        if not self.tree.winfo_exists():
            return
        rects = self.rects()[:self.MAX_BOXES]
        if rects == self._placed:
            return
        while len(self.frames) < len(rects) * 4:
            frame = tk.Frame(self.tree, bg=self.color)
            # 枠線の上のクリックも、その下のセルへのクリックとして扱う。
            for sequence in ('<ButtonPress-1>', '<ButtonRelease-1>', '<ButtonPress-3>'):
                frame.bind(sequence, lambda event, s=sequence: self._forward(event, s))
            self.frames.append(frame)
        w = self.width
        for index, (x0, y0, x1, y1) in enumerate(rects):
            top, bottom, left, right = self.frames[index * 4:index * 4 + 4]
            top.place(x=x0, y=y0, width=x1 - x0, height=w)
            bottom.place(x=x0, y=y1 - w, width=x1 - x0, height=w)
            left.place(x=x0, y=y0, width=w, height=y1 - y0)
            right.place(x=x1 - w, y=y0, width=w, height=y1 - y0)
        for frame in self.frames[len(rects) * 4:len(self._placed) * 4]:
            frame.place_forget()
        self._placed = rects

    def _forward(self, event, sequence):
        x = event.x_root - self.tree.winfo_rootx()
        y = event.y_root - self.tree.winfo_rooty()
        state = event.state if isinstance(event.state, int) else 0
        self.tree.event_generate(sequence, x=x, y=y, state=state)
