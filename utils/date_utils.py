# utils/date_utils.py
"""
日付関連のユーティリティ関数
"""
import calendar


def get_days_in_month(year, month):
    """指定された年月の日数を返す（うるう年対応）。"""
    if not 1 <= month <= 12:
        raise ValueError("月は1～12で指定してください。")
    return calendar.monthrange(year, month)[1]
