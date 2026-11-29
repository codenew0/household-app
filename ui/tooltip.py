# ui/tooltip.py
"""
Treeview用のツールチップ機能
"""
import re
import tkinter as tk
from models.transactions import cash_amount, describe


class TreeviewTooltip:
    """
    Treeviewのセルにマウスオーバーした時に詳細情報を表示するツールチップ機能。

    各セルの金額の内訳(支払先、金額、詳細)を表示し、
    合計行では日別の内訳、まとめ行では収入・支出の詳細を表示する。
    """

    def __init__(self, treeview, parent_app):
        """
        ツールチップの初期化。

        Args:
            treeview: ツールチップを適用するTreeviewウィジェット
            parent_app: メインアプリケーションのインスタンス(データアクセス用)
        """
        self.treeview = treeview
        self.parent_app = parent_app
        self.tooltip_window = None
        self.current_item = None
        self.current_column = None

        # マウスイベントをバインド
        self.treeview.bind('<Motion>', self._on_mouse_motion)
        self.treeview.bind('<Leave>', self._on_mouse_leave)

    def _on_mouse_motion(self, event):
        """マウスがTreeview上で移動した時の処理"""
        item = self.treeview.identify_row(event.y)
        column = self.treeview.identify_column(event.x)

        if not item or not column:
            self._hide_tooltip()
            return

        if item == self.current_item and column == self.current_column:
            return

        col_index = int(column[1:]) - 1
        all_columns = self.parent_app.get_all_columns()

        if col_index == 0 or col_index >= len(all_columns):
            self._hide_tooltip()
            return

        row_values = self.treeview.item(item, 'values')
        if not row_values:
            self._hide_tooltip()
            return

        cell_value = str(row_values[col_index]).strip() if col_index < len(row_values) else ""
        if not cell_value or cell_value == "0":
            self._hide_tooltip()
            return

        items = self.treeview.get_children()
        if not items:
            self._hide_tooltip()
            return

        if item == items[-1]:  # 合計行
            self._show_total_tooltip(event, col_index)
        else:
            m = re.search(r'\d+', str(row_values[0]))
            if m:
                self._show_detail_tooltip(event, int(m.group()), col_index)
            else:
                self._hide_tooltip()
        if self.tooltip_window is not None:
            self.current_item = item
            self.current_column = column

    def _show_detail_tooltip(self, event, day, col_index):
        """通常セルの詳細情報をツールチップで表示"""
        dict_key = f"{self.parent_app.current_year}-{self.parent_app.current_month}-{day}-{col_index}"
        data_list = self.parent_app.data_manager.get_transaction_data(dict_key)

        if not data_list:
            self._hide_tooltip()
            return

        lines = []
        total = 0

        for row in data_list:
            if len(row) >= 3:
                partner = str(row[0]).strip() if row[0] else "(未入力)"
                detail = describe(row)
                amount = cash_amount(row)
                total += amount

                line = f"• {partner}: ¥{amount:,}"
                if detail:
                    line += f" ({detail})"
                lines.append(line)

        if len(data_list) > 1:
            lines.append("─" * 30)
            lines.append(f"合計: ¥{total:,}")

        self._show_tooltip(event, "\n".join(lines))

    def _show_total_tooltip(self, event, col_index):
        """合計行のツールチップを表示"""
        all_columns = self.parent_app.get_all_columns()
        column_name = all_columns[col_index] if col_index < len(all_columns) else "不明"
        daily = self.parent_app.data_manager.daily_spending(
            self.parent_app.current_year, self.parent_app.current_month)
        days = sorted((day, amount) for (day, column), amount in daily.items()
                      if column == col_index and amount != 0)
        if not days:
            self._hide_tooltip()
            return
        lines = [f"【{column_name}の内訳】"]
        lines.extend(f"{day}日: ¥{amount:,}" for day, amount in days[:10])
        if len(days) > 10:
            lines.append(f"... 他{len(days) - 10}日分")
        lines.append("─" * 30)
        lines.append(f"合計: ¥{sum(amount for _, amount in days):,}")
        self._show_tooltip(event, "\n".join(lines))

    def _show_income_tooltip(self, event):
        """収入セルのツールチップを表示"""
        data_list = self.parent_app.data_manager.get_transaction_data(self.parent_app.income_key())

        if not data_list:
            self._show_tooltip(event, "収入はまだありません。クリックで入力できます。")
            return

        lines = ["【収入の内訳】"]
        total = 0

        for row in data_list:
            if len(row) >= 3:
                source = str(row[0]).strip() if row[0] else "(未入力)"
                amount = cash_amount(row)
                detail = describe(row)

                total += amount
                received = f"{row[7]}日 " if len(row) > 7 and row[7] else ""
                line = f"• {received}{source}: ¥{amount:,}"
                if detail:
                    line += f" ({detail})"
                lines.append(line)

        if len(data_list) > 1:
            lines.append("─" * 30)
            lines.append(f"合計: ¥{total:,}")

        self._show_tooltip(event, "\n".join(lines))

    def _show_expense_tooltip(self, event):
        """支出合計のツールチップを表示"""
        all_columns = self.parent_app.get_all_columns()
        spending = self.parent_app.data_manager.monthly_spending(
            self.parent_app.current_year, self.parent_app.current_month)
        lines = ["【支出の内訳】"]
        grand_total = 0
        for col_index in range(1, len(all_columns)):
            amount = spending.get(col_index, 0)
            if amount != 0:
                lines.append(f"• {all_columns[col_index]}: ¥{amount:,}")
                grand_total += amount
        lines.append("─" * 30)
        lines.append(f"合計: ¥{grand_total:,}")
        self._show_tooltip(event, "\n".join(lines))

    def _show_tooltip(self, event, text):
        """ツールチップウィンドウを表示する"""
        self._hide_tooltip()

        self.tooltip_window = tk.Toplevel(self.treeview)
        self.tooltip_window.wm_overrideredirect(True)
        self.tooltip_window.wm_geometry(f"+{event.x_root + 10}+{event.y_root + 10}")

        label = tk.Label(self.tooltip_window,
                         text=text,
                         justify=tk.LEFT,
                         background="#ffffcc",
                         relief=tk.SOLID,
                         borderwidth=1,
                         font=("Arial", 9))
        label.pack()
        # 画面の下端・右端からはみ出す場合はポインタの上・左に出す（集計バー用）
        window = self.tooltip_window
        window.update_idletasks()
        width, height = window.winfo_reqwidth(), window.winfo_reqheight()
        x, y = event.x_root + 10, event.y_root + 10
        if y + height > window.winfo_screenheight() - 40:
            y = max(0, event.y_root - height - 10)
        if x + width > window.winfo_screenwidth():
            x = max(0, event.x_root - width - 10)
        window.wm_geometry(f"+{x}+{y}")

    def _hide_tooltip(self):
        """ツールチップを非表示にする"""
        if self.tooltip_window:
            self.tooltip_window.destroy()
            self.tooltip_window = None
        self.current_item = None
        self.current_column = None

    def _on_mouse_leave(self, event):
        """マウスがTreeviewから離れた時の処理"""
        self._hide_tooltip()
