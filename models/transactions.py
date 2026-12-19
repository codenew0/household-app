"""明細の共通形式。先頭3項目は既存データと互換。

[支払先, 金額, メモ, ポイント, 支払方法, 状態, 自動登録ID, 受取日]
受取日は収入の明細だけで使う任意の日（1〜31）。
"""
import unicodedata

from config import parse_amount, parse_integer

PENDING = "未確定"
FIELD_COUNT = 8
RECEIVED_DAY = 7
RECEIPT_PREFIX = 'receipt:'


def is_recurring(row):
    """自動登録IDは分割レシートのグループIDにも使う。"""
    return len(row) > 6 and bool(row[6]) and not str(row[6]).startswith(RECEIPT_PREFIX)


def normalize(row):
    if not isinstance(row, (list, tuple)):
        raise ValueError("明細は項目の配列で指定してください。")
    values = [str(value) if value is not None else "" for value in row[:FIELD_COUNT]]
    return values + [""] * (FIELD_COUNT - len(values))


def is_pending(row):
    return len(row) > 5 and row[5] == PENDING


def cash_amount(row, *, include_pending=False):
    """ポイント控除後の支払額。請求・照合では未確定分も含める。"""
    if not include_pending and is_pending(row):
        return 0
    try:
        amount, points, _ = _validated_fields(row)
    except ValueError:
        # 読み込み時に警告した行は、修正されるまで行全体を集計対象外にする。
        return 0
    return amount - points


def describe(row):
    values = normalize(row)
    details = [values[2]]
    if values[3] and parse_amount(values[3]):
        details.append(f"ポイント利用前: {values[1]}円")
        details.append(f"ポイント利用: {values[3]} pt")
        details.append(f"実支払額: {cash_amount(values, include_pending=True)}円")
    if values[4]:
        details.append(f"支払方法: {values[4]}")
    if is_pending(values):
        details.append(f"未確定 {cash_amount(values, include_pending=True)}円（合計対象外）")
    return " / ".join(part for part in details if part)


def _validated_fields(row):
    """入力時と集計時で同じ検証を行い、金額・ポイント・受取日を返す。"""
    if not isinstance(row, (list, tuple)) or len(row) < 2:
        raise ValueError("明細には支払先と金額の項目が必要です。")
    try:
        amount = parse_integer(row[1])
    except ValueError:
        raise ValueError("金額は整数で入力してください。") from None
    try:
        points = parse_integer(row[3]) if len(row) > 3 else 0
    except ValueError:
        raise ValueError("ポイントは整数で入力してください。") from None
    if points < 0:
        raise ValueError("ポイントは0以上で入力してください。")
    if points > max(0, amount):
        raise ValueError("利用ポイントはポイント利用前の金額以下で入力してください。")
    if len(row) > 5 and row[5] not in ("", None, PENDING):
        raise ValueError("明細の状態は空欄または未確定で指定してください。")
    day = row[RECEIVED_DAY] if len(row) > RECEIVED_DAY else None
    if day is None or day == '':
        return amount, points, ''
    day = unicodedata.normalize('NFKC', str(day)).strip().removesuffix('日').strip()
    if day:
        if not day.isdigit() or not 1 <= int(day) <= 31:
            raise ValueError("受取日は1〜31の日にちで入力してください。")
        day = str(int(day))
    return amount, points, day


def validate(row):
    amount, points, day = _validated_fields(row)
    values = normalize(row)
    values[1] = str(amount)
    values[3] = str(points)
    values[RECEIVED_DAY] = day
    return values
