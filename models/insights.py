"""購入日ベースの支出・分析と、口座からの引落日ベースの予定を分けて集計する。"""
import calendar
from collections import Counter
from dataclasses import dataclass, field
from datetime import date

from models.master_data import add_months
from models.transactions import cash_amount, is_pending, is_recurring, validate


@dataclass(frozen=True)
class Forecast:
    income: int
    confirmed: int
    pending_count: int
    pending: int
    upcoming: int

    @property
    def projected_expense(self):
        return self.confirmed + self.pending + self.upcoming

    @property
    def projected_balance(self):
        return self.income - self.projected_expense


@dataclass
class MonthSummary:
    """表示1回分の集計結果。明細を更新したら新しく作り直す。"""
    daily: Counter = field(default_factory=Counter)
    categories: Counter = field(default_factory=Counter)
    confirmed_counts: Counter = field(default_factory=Counter)
    pending_cells: set = field(default_factory=set)
    pending_count: int = 0
    pending: int = 0


def summarize_month(manager, year, month):
    result = MonthSummary()
    for _, _, day, column, rows in manager.iter_cells(year, month):
        if not day or not rows:
            continue
        cell = day, column
        total = count = 0
        for row in rows:
            if is_pending(row):
                result.pending_cells.add(cell)
                result.pending_count += 1
                result.pending += cash_amount(row, include_pending=True)
            else:
                count += 1
                total += cash_amount(row, include_pending=True)
        result.daily[cell] += total
        result.categories[column] += total
        result.confirmed_counts[cell] += count
    return result


@dataclass(frozen=True)
class Payment:
    day: date
    name: str
    method: str
    amount: int
    state: str


def _end_of_month(year, month):
    return date(year, month, calendar.monthrange(year, month)[1])


def _scheduled(manager, start, end):
    """自動登録と同じ発生 ID で既存明細・削除済みの支払いとの重複を避ける。"""
    if start > end:
        return
    plans = {}
    for raw in manager.subscriptions:
        try:
            item = manager.recurring_payment_values(raw)
            for _, due, occurrence in manager.pending_schedule(item, start, end):
                plans[occurrence] = Payment(due, item['name'], item['method'], int(item['amount']), '予定')
        except (TypeError, KeyError, ValueError, AttributeError):
            # 不正な定期設定があってもメイン画面の集計を妨げない。
            continue
    if plans:
        # CSVで取り込んだ明細、別の日へ移した明細には実行履歴がない場合がある。
        for occurrence in manager.automatic_ids():
            plans.pop(occurrence, None)
    yield from plans.values()


def monthly_forecast(manager, year, month, *, summary=None, confirmed=None, income=None, today=None):
    """指定月の確定済み収支と、未確定・今後発生する定期支払いを含む見込み。"""
    today = today or date.today()
    start = max(today, date(year, month, 1))
    upcoming = sum(p.amount for p in _scheduled(manager, start, _end_of_month(year, month)))
    if summary is None:
        summary = summarize_month(manager, year, month)
    if confirmed is None:
        confirmed = sum(summary.categories.values())
    if income is None:
        income = manager.monthly_income(year, month)
    return Forecast(income, confirmed, summary.pending_count, summary.pending, upcoming)


def payment_calendar(manager, year, month, *, today=None):
    """定期支払い・カード引落の予定。カードで払う定期分は引落にだけ合算する。"""
    today = today or date.today()
    first, last = date(year, month, 1), _end_of_month(year, month)
    payments = []
    cards = Counter()
    # 翌々月払いで締め日を越えた場合、購入月は引落の最大3か月前。
    earliest = date(*add_months(year, month, -3), 1)
    dates = {}

    def add_card(method, purchase, amount):
        key = method, purchase
        if key not in dates:
            try:
                dates[key] = manager.payment_date(method, purchase)
            except (KeyError, TypeError, ValueError):
                dates[key] = None
        due = dates[key]
        if due and first <= due <= last:
            cards[due, method] += amount

    for y, m, day, _, rows in manager.iter_cells():
        if not day or not (earliest.year, earliest.month) <= (y, m) <= (year, month):
            continue
        try:
            purchase = date(y, m, day)
        except ValueError:
            continue
        for row in rows:
            method = row[4] if len(row) > 4 else ''
            if method in manager.payment_method_rules:
                if purchase < first:  # 引落は翌月以降
                    add_card(method, purchase, manager.charged_amount(row))
            elif purchase >= first and is_recurring(row):
                state = '未確定' if is_pending(row) else '支払済' if purchase <= today else '予定'
                name = row[2] or row[0] or '支払先未設定'
                payments.append(Payment(purchase, name, method, manager.charged_amount(row), state))

    for plan in _scheduled(manager, max(today, earliest), last):
        if plan.method in manager.payment_method_rules:
            if plan.day < first:
                add_card(plan.method, plan.day, plan.amount)
        elif plan.day >= first:
            payments.append(plan)

    # 入力済みの請求額は見込みより優先。明細がなくても0円の請求を残す。
    actuals = {(due, method): actual for method, due, actual in manager.iter_invoices(first, last)}
    for due, method in cards.keys() | actuals.keys():
        actual = actuals.get((due, method))
        basis = '見込み' if actual is None else '請求額'
        state = '予定' if due >= today else '期日経過'
        amount = cards[due, method] if actual is None else actual
        payments.append(Payment(due, f'{method} 引落', method, amount, f'{state}（{basis}）'))
    return sorted(payments, key=lambda payment: (payment.day, payment.name))


@dataclass
class Spending:
    partners: Counter = field(default_factory=Counter)
    methods: Counter = field(default_factory=Counter)
    categories: Counter = field(default_factory=Counter)
    breakdown: Counter = field(default_factory=Counter)
    costs: Counter = field(default_factory=Counter)

    @property
    def total(self):
        return sum(self.categories.values())

    def record(self, row, category, cost=None):
        amount = int(row[1]) - int(row[3])
        partner = row[0] or '未設定'
        self.partners[partner] += amount
        self.methods[row[4] or '未設定'] += amount
        self.categories[category] += amount
        self.breakdown[category, partner] += amount
        if cost not in ('固定費', '変動費'):
            cost = '固定費' if is_recurring(row) else '変動費'
        self.costs[cost] += amount


def spending_analysis(manager, year, month):
    """当月・前月・前年同月の内訳と、対象年の利用ポイント。未確定と収入は含めない。"""
    periods = (year, month), add_months(year, month, -1), (year - 1, month)
    results = {period: Spending() for period in periods}
    categories = manager.category_names()
    points = 0
    for y, m, day, column, rows in manager.iter_cells():
        if not day or (y != year and (y, m) not in results):
            continue
        category = categories[column] if 0 < column < len(categories) else '分類不明'
        for raw in rows:
            if is_pending(raw):
                continue
            try:
                row = validate(raw)
            except ValueError:
                continue  # 読み込み時に警告済みの不正明細はポイントを含めて集計しない。
            if y == year:
                points += int(row[3])
            if (y, m) in results:
                results[y, m].record(row, category, manager.category_costs.get(category))
    return (*results.values(), points)
