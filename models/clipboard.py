"""メイン表で扱うクリップボード形式の解析。"""
import json
import uuid

from models.transactions import RECEIPT_PREFIX, validate


PLAIN_AMOUNT = "plain_amount"
DETAIL_ROWS = "detail_rows"
CELL_BLOCK = "cell_block"
EMPTY = "empty"


def copied_rows(rows, receipt_ids=None):
    """複製した明細は元の定期支払いやカード照合グループから切り離す。"""
    if receipt_ids is None:
        receipt_ids = {}
    result = []
    for raw in rows:
        row = validate(raw)
        identity = row[6]
        if identity.startswith(RECEIPT_PREFIX):
            row[6] = receipt_ids.setdefault(identity, RECEIPT_PREFIX + uuid.uuid4().hex)
        else:
            row[6] = ''
        result.append(row)
    return result


def decode_clipboard(text):
    """文字列を、単一金額・詳細行・メイン表セルのいずれかに変換する。"""
    if not text.strip():
        return EMPTY, []
    try:
        value = json.loads(text)
    except json.JSONDecodeError:
        return PLAIN_AMOUNT, [validate(["貼付入力", text, ""])]

    if not isinstance(value, list):
        return PLAIN_AMOUNT, [validate(["貼付入力", text, ""])]
    if not value:
        return EMPTY, []
    if all(isinstance(row, (list, tuple)) for row in value):
        if any(len(row) < 2 for row in value):
            raise ValueError("詳細明細には支払先と金額が必要です。")
        return DETAIL_ROWS, [validate(row) for row in value]
    if not all(isinstance(cell, dict) for cell in value):
        raise ValueError("クリップボードの形式が不正です。")

    cells = []
    positions = set()
    for cell in value:
        day = cell.get("day")
        column = cell.get("col_idx")
        rows = cell.get("data", [])
        if (type(day) is not int or type(column) is not int
                or not 0 <= day <= 31 or column < 1
                or not isinstance(rows, list)):
            raise ValueError("クリップボードのセル情報が不正です。")
        if (day, column) in positions:
            raise ValueError("クリップボードに同じセルが複数あります。")
        positions.add((day, column))
        cells.append({"day": day, "col_idx": column,
                      "data": [validate(row) for row in rows]})
    return CELL_BLOCK, cells


def decode_detail_rows(text):
    """明細行・セルのJSON、または支払先/金額/メモ等のタブ区切りを読む。"""
    if not text.strip():
        return []
    try:
        json.loads(text)
    except json.JSONDecodeError:
        rows = [line.split('\t')[:5] for line in text.splitlines() if line.strip()]
        return [validate(row) for row in rows]
    kind, values = decode_clipboard(text)
    if kind == CELL_BLOCK:
        return [row for cell in values for row in cell['data']]
    return values
