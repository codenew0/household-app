"""確定した明細だけを月別に集計し、記録のない月も0円で結ぶ。"""
from collections import Counter, defaultdict
from tkinter import ttk

from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
from matplotlib.ticker import FuncFormatter, MaxNLocator

from config import DefaultColumns, DialogConfig
from models.transactions import is_pending, validate
from ui.base_dialog import BaseDialog
from utils.font_utils import setup_japanese_font


EXPENSE = -1
INCOME = -2


def monthly_totals(manager):
    """年 → 総支出・総収入・分類 → 月別金額。0円の記録と未入力の月を区別する。"""
    by_year = defaultdict(lambda: defaultdict(Counter))
    for year, month, day, column, rows in manager.iter_cells():
        totals = by_year[year]
        if not day and column != DefaultColumns.INCOME_COLUMN_INDEX:
            continue
        for row in rows:
            if is_pending(row):
                continue
            try:
                values = validate(row)
            except ValueError:
                continue
            amount = int(values[1]) - int(values[3])
            if day:
                totals[EXPENSE][month] += amount
                totals[column][month] += amount
            else:
                totals[INCOME][month] += amount
    return by_year


class ChartDialog(BaseDialog):
    """年・分類の切り替えには、開いたときの集計結果を使う。"""

    def __init__(self, parent, parent_app):
        super().__init__(parent, '月間推移グラフ', DialogConfig.CHART_WIDTH, DialogConfig.CHART_HEIGHT)
        self.totals = monthly_totals(parent_app.data_manager)
        self.current_column_index = EXPENSE
        self.categories = parent_app.get_all_columns()[1:]
        self.configure(padx=12, pady=12)

        controls = ttk.Frame(self, style='Form.TFrame')
        controls.pack(fill='x', pady=(0, 10))
        ttk.Label(controls, text='対象年', style='Form.TLabel').pack(side='left')
        years = sorted({parent_app.current_year, *self.totals}, reverse=True)
        self.year_combo = ttk.Combobox(controls, values=years, width=6, state='readonly')
        self.year_combo.set(parent_app.current_year)
        self.year_combo.pack(side='left', padx=(6, 14))
        self.year_combo.bind('<<ComboboxSelected>>', self._update_chart)
        self.buttons = {}
        for index, name in ((EXPENSE, '総支出'), (INCOME, '総収入')):
            button = ttk.Button(controls, text=name, width=6, command=lambda i=index: self._select_tab(i))
            button.pack(side='left', padx=(0, 5))
            self.buttons[index] = button
        self.category = ttk.Combobox(controls, values=self.categories, width=16, state='readonly')
        self.category.pack(side='left', padx=(8, 0), fill='x', expand=True)
        self.category.bind('<<ComboboxSelected>>', lambda e: self._select_tab(self.category.current() + 1))

        footer = ttk.Frame(self, style='Form.TFrame')
        footer.pack(side='bottom', fill='x', pady=(10, 0))
        ttk.Button(footer, text='閉じる', style='Secondary.Form.TButton',
                   command=self.destroy).pack(side='right')
        ttk.Label(footer, text='確定明細のみ集計し、明細のない月は0円で表示します。',
                  style='Form.TLabel').pack(side='left')
        setup_japanese_font()
        self.figure = Figure(figsize=(10, 5), dpi=80)
        self.canvas = FigureCanvasTkAgg(self.figure, self)
        self.canvas.get_tk_widget().pack(fill='both', expand=True)
        self._select_tab(EXPENSE)
        self.show_ready(self.year_combo)

    def _select_tab(self, index):
        self.current_column_index = index
        for key, button in self.buttons.items():
            button.configure(style=('Primary' if key == index else 'Secondary') + '.Form.TButton')
        if index in self.buttons:
            self.category.set('支出を分類別に表示')
        self._update_chart()

    def _update_chart(self, event=None):
        year = int(self.year_combo.get())
        index = self.current_column_index
        if index == EXPENSE:
            name, color = '総支出', '#dc2626'
        elif index == INCOME:
            name, color = '総収入', '#15803d'
        else:
            name, color = self.categories[index - 1], '#2563eb'

        self.figure.clear()
        ax = self.figure.add_subplot(111)
        ax.set_title(f'{year}年　{name}の月間推移', fontsize=14, fontweight='bold')
        totals = self.totals[year][index]
        if not totals:
            ax.set_axis_off()
            ax.text(0.5, 0.5, 'この年に確定した明細はありません。', ha='center', va='center',
                    transform=ax.transAxes, fontsize=13)
        else:
            months = range(1, 13)
            amounts = [totals.get(m, 0) for m in months]
            # 0円の点と線が下端の枠線に隠れないようにする。
            ax.plot(months, amounts, marker='o', linewidth=2, markersize=7, color=color,
                    clip_on=False, zorder=3)
            # 0円の確定明細と未入力の月は金額ラベルの有無で区別する。
            for month, amount in totals.items():
                ax.annotate(f'¥{amount:,}', xy=(month, amount), xytext=(0, 9),
                            textcoords='offset points', ha='center', va='bottom', fontsize=9)
            ax.set_xticks(list(months), [f'{m}月' for m in months])
            ax.set_xlim(0.3, 12.7)
            ax.set_ylabel('金額（円）')
            ax.yaxis.set_major_formatter(FuncFormatter(lambda value, _: f'{value:,.0f}'))
            ax.yaxis.set_major_locator(MaxNLocator(integer=True))
            ax.grid(axis='y', alpha=0.3)
            # 通常は0円始まり。返金などで月計が負になる場合のみ下限を広げる。
            low, high = min(0, *amounts), max(0, *amounts)
            margin = (high - low) * 0.2
            ax.set_ylim(low - margin if low < 0 else 0, max(1, high + margin))
        self.figure.tight_layout()
        self.canvas.draw()
