"""レシートの分類提案、金額・ポイントの按分、カード照合用の集約。"""
from collections import Counter, defaultdict
from dataclasses import dataclass
import re
import uuid

from models.master_data import name_key
from models.transactions import RECEIPT_PREFIX, is_pending, validate
from utils.receipt_text import memo_from_items

def check_receipt_edit(manager, key, before, after):
    """一部の行だけ支払先・方法を変えて1回の買い物が別々に照合されるのを防ぐ。"""
    original = {row[6]: (row[0], row[4]) for row in before if row[6].startswith(RECEIPT_PREFIX)}
    changed = {row[6]: (row[0], row[4]) for row in after
               if row[6] in original and (row[0], row[4]) != original[row[6]]}
    if not changed:
        return
    for cell, rows in manager.data.items():
        for row in (after if cell == key else rows):
            if len(row) > 6 and row[6] in changed and (row[0], row[4]) != changed[row[6]]:
                raise ValueError('分割レシートの支払先・支払方法は、明細一覧で同じ買い物の行をすべて選び、'
                                 '「選択を一括編集」から変更してください。')


def item_categories(manager):
    """確定した支出の品名別に、同率でない最頻分類だけを提案する。"""
    counts = defaultdict(Counter)
    categories = manager.category_names()
    for _, _, day, column, rows in manager.iter_cells():
        if not day or not 0 < column < len(categories):
            continue
        category = categories[column]
        for row in rows:
            if len(row) < 3 or is_pending(row) or not row[2]:
                continue
            # メモの「ほかN点」と、分割時に追記した共通メモは品名ではない。
            memo = re.sub(r' ほか\d+点$', '', row[2].partition(' / ')[0])
            for name in memo.split('、'):
                if token := name_key(name):
                    counts[token][category] += 1
    suggestions = {}
    for token, votes in counts.items():
        top = votes.most_common(2)
        if len(top) == 1 or top[0][1] > top[1][1]:
            suggestions[token] = top[0][0]
    return suggestions


def _allocate(total, weights):
    """最大剰余法で1円（1pt）単位に按分。同率ならレシートの先頭を優先。"""
    if not total:
        return [0] * len(weights)
    denominator = sum(weights)
    if denominator <= 0:
        raise ValueError('品目の合計が0円のため按分できません。')
    parts, remainders = zip(*(divmod(total * weight, denominator) for weight in weights))
    parts = list(parts)
    order = sorted(range(len(parts)), key=remainders.__getitem__, reverse=True)
    for index in order[:total - sum(parts)]:
        parts[index] += 1
    return parts


@dataclass(frozen=True)
class ReceiptPart:
    category: str
    amount: int
    points: int
    memo: str


def split_receipt(items, category, total, points, *, adjust=False):
    """チェックした品目を分類ごとにまとめる。税・値引き等の差額調整は明示指定時のみ。"""
    if total < 0 or not 0 <= points <= total:
        raise ValueError('合計金額とポイントを確認してください。')
    groups = defaultdict(list)
    for item in items:
        if not item['use']:
            continue
        if item['amount'] is None:
            raise ValueError(f'「{item["name"]}」の金額を入力してください。')
        groups[item.get('category') or category].append(item)
    if not groups:
        raise ValueError('分割する品目を選んでください。')
    amounts = [sum(item['amount'] for item in group) for group in groups.values()]
    if min(amounts) < 0:
        raise ValueError('値引きは対象商品と同じ分類にしてください。')
    if sum(amounts) != total:
        if not adjust:
            raise ValueError('合計金額と品目の合計を合わせるか、差額の按分を選んでください。')
        amounts = _allocate(total, amounts)
    return [ReceiptPart(name, amount, point, memo_from_items([item['name'] for item in group]))
            for (name, group), amount, point in zip(groups.items(), amounts, _allocate(points, amounts))]


def receipt_rows(row, category, *, items=None, adjust=False):
    """通常は1件。分割時のみ、同じ買い物を識別するIDを各分類の明細に持たせる。"""
    row = validate(row)
    if items is None:
        return {category: row}
    parts = split_receipt(items, category, int(row[1]), int(row[3]), adjust=adjust)
    group_id = RECEIPT_PREFIX + uuid.uuid4().hex if len(parts) > 1 else ''
    result = {}
    for part in parts:
        memo = ' / '.join(filter(None, (part.memo, row[2])))
        result[part.category] = validate([row[0], part.amount, memo, part.points, row[4], '', group_id])
    return result


def group_receipt_entries(entries):
    """同じレシートで購入日・店・支払方法が一致する明細だけを、照合時に1件として扱う。"""
    result, groups = [], {}
    for entry in entries:
        row = entry.get('row', ())
        if len(row) <= 6 or not str(row[6]).startswith(RECEIPT_PREFIX):
            result.append(entry)
            continue
        key = (row[6], entry['date'], row[0], entry['method'])
        if key not in groups:
            groups[key] = dict(entry, amount=0, members=[])
            result.append(groups[key])
        group = groups[key]
        group['amount'] += entry['amount']
        group['members'].append(entry)
    for group in groups.values():
        group['category'] = '、'.join(dict.fromkeys(item.get('category', '') for item in group['members']))
    return result
