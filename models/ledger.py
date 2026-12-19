"""明細一覧の絞り込み・集計と、保存前に検証する一括変更。"""
import datetime
import unicodedata
from collections import defaultdict
from dataclasses import dataclass

from config import DefaultColumns, parse_integer
from models.receipts import RECEIPT_PREFIX
from models.transactions import PENDING, RECEIVED_DAY, cash_amount, is_pending, normalize, validate


@dataclass(frozen=True)
class LedgerFilter:
    start: tuple | None = None
    end: tuple | None = None
    category: str | None = None
    method: str | None = None  # 空文字は支払方法の未設定のみ
    pending: bool | None = None
    minimum: int | None = None
    maximum: int | None = None
    query: str = ''
    expenses_only: bool = False

    def __post_init__(self):
        if self.start and self.end and self.start > self.end:
            raise ValueError('終了年月は開始年月以降を選択してください。')
        if self.minimum is not None and self.maximum is not None and self.minimum > self.maximum:
            raise ValueError('上限額は下限額以上にしてください。')

    @staticmethod
    def amount_bound(text):
        try:
            return parse_integer(text) if text.strip() else None
        except ValueError:
            raise ValueError('金額の範囲は整数で入力してください。') from None

    def rows(self, manager):
        """(セルキー、行番号、元データ、表示する9項目) を返す。"""
        query = unicodedata.normalize('NFKC', self.query).strip().casefold()
        # 画面に表示した桁区切り金額をそのまま検索できるようにする。
        amount_query = query.replace(',', '') if ',' in query else ''
        categories = manager.category_names()
        for key, rows in manager.data.items():
            parsed = manager._parse_key(key)
            if not parsed:
                continue
            year, month, day, column = parsed
            if (self.start and parsed[:2] < self.start) or (self.end and parsed[:2] > self.end):
                continue
            if self.expenses_only and not day:
                continue
            category = categories[0] if not day else (
                categories[column] if 0 < column < len(categories) else f'列{column}')
            if self.category is not None and category != self.category:
                continue
            period = f'{year:04d}-{month:02d}'
            expense_date = f'{period}-{day:02d}' if day else None
            for index, row in enumerate(rows):
                value = normalize(row)
                if self.method is not None and self.method != value[4]:
                    continue
                if self.pending is not None and self.pending != is_pending(value):
                    continue
                net = cash_amount(value, include_pending=True)
                if self.minimum is not None and net < self.minimum:
                    continue
                if self.maximum is not None and net > self.maximum:
                    continue
                received = value[RECEIVED_DAY]
                date = expense_date or (f'{period}-{int(received):02d}' if received.isdecimal() else period + '（月）')
                fields = (date, category, value[0], value[1], value[3], str(net),
                          value[4], value[2], value[5] or '確定')
                if (not query or query in unicodedata.normalize('NFKC', ' '.join(fields)).casefold()
                        or (amount_query and any(amount_query in field.replace(',', '') for field in fields[3:6]))):
                    yield key, index, row, fields


def ledger_totals(manager, references):
    """選択・検索結果の集計では、予定金額と確定額、収入と支出を混ぜない。"""
    return totals_text((manager._parse_key(key)[2] == 0, is_pending(row),
                        cash_amount(row, include_pending=True)) for key, _, row in references)


def totals_text(entries):
    """表示用に計算済みの (収入か, 未確定か, 実支払額) をそのまま集計する。"""
    expense = income = expense_count = 0
    planned_expense = planned_income = pending_count = count = 0
    for is_income, pending, amount in entries:
        count += 1
        if pending:
            pending_count += 1
            if is_income:
                planned_income += amount
            else:
                planned_expense += amount
        elif is_income:
            income += amount
        else:
            expense += amount
            expense_count += 1
    average = expense / expense_count if expense_count else 0
    text = (f'{count}件　支出 {expense:,}円　収入 {income:,}円'
            f'　支出平均 {average:,.0f}円')
    if pending_count:
        text += f'\n未確定 {pending_count}件　支出予定 {planned_expense:,}円　収入予定 {planned_income:,}円'
    return text


def plan_edits(manager, references, action, *, category=None, date=None,
               method=None, partner=None, status=None):
    """元データを変更せずに、変更セルと保存後の選択位置をまとめて作る。"""
    if action not in ('confirm', 'delete', 'edit'):
        raise ValueError('操作が不正です。')
    if action == 'confirm':
        status = ''
    categories = manager.category_names()
    if category is not None and category not in categories[1:]:
        raise ValueError('変更先の分類を選択してください。')
    target_column = categories.index(category, 1) if category is not None else None
    if method is not None and method and method not in manager.payment_methods:
        raise ValueError('登録済みの支払方法を選択してください。')
    if date is not None and not isinstance(date, datetime.date):
        raise ValueError('変更先の日付を選択してください。')
    if partner is not None and not partner.strip():
        raise ValueError('支払先を入力してください。')
    if status not in (None, '', PENDING):
        raise ValueError('状態を選択してください。')

    # 行を移動する前に全参照を検証する。移動先にも選択行があることに注意。
    edits = defaultdict(dict)
    destinations = defaultdict(list)
    receipt_ids = set()
    for key, index, row in references:
        parsed = manager._parse_key(key)
        if (not parsed or type(index) is not int or index < 0
                or index >= len(manager.get_transaction_data(key))
                or manager.data[key][index] != row or index in edits[key]):
            raise ValueError('明細が更新されています。一覧を再表示してください。')
        if action == 'delete':
            edits[key][index] = None
            continue
        year, month, day, column = parsed
        original = normalize(row)
        value = original.copy()
        if target_column is not None:
            if day == 0:
                raise ValueError('収入は支出の分類に移動できません。')
            column = target_column
        if date is not None:
            year, month = date.year, date.month
            if day:
                day = date.day
            else:
                column = DefaultColumns.INCOME_COLUMN_INDEX
                value[RECEIVED_DAY] = str(date.day)
        for field, new in ((0, partner), (4, method), (5, status)):
            if new is not None:
                value[field] = new.strip()
        if value[6].startswith(RECEIPT_PREFIX) and (
                parsed[:3] != (year, month, day) or value[0] != row[0] or value[4] != row[4]):
            receipt_ids.add(value[6])
        validate(value)
        target = f'{year}-{month}-{day}-{column}'
        if target == key:
            edits[key][index] = value if value != original else row
        else:
            edits[key][index] = None
            destinations[target].append(value)

    if receipt_ids:
        for key, rows in manager.data.items():
            for index, row in enumerate(rows):
                if len(row) > 6 and row[6] in receipt_ids and index not in edits.get(key, {}):
                    raise ValueError('分割レシートの日付・支払先・支払方法を変更するには、'
                                     '同じレシートの全明細を選択してください。')
    changes = {}
    selected = set()
    for key in dict.fromkeys([*edits, *destinations]):
        old = manager.get_transaction_data(key)
        new = []
        for index, row in enumerate(old):
            if index in edits[key]:
                row = edits[key][index]
                if row is None:
                    continue
                selected.add((key, len(new)))
            new.append(row)
        for row in destinations[key]:
            selected.add((key, len(new)))
            new.append(row)
        if new != old:
            changes[key] = new
    return changes, selected
