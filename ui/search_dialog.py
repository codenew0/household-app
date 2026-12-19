"""全期間検索（メニュー・Ctrl+F）と表示月の明細検索で共通の一覧を使う。"""
from ui.ledger_dialog import LedgerListDialog


def SearchDialog(parent, parent_app):
    return LedgerListDialog(parent, parent_app, all_periods=True)
