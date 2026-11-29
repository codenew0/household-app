"""家計管理アプリケーションのエントリーポイント。

使い方:
    python main.py                       # 通常のデータ（household_json）
    python main.py --data-dir sample_data  # 別フォルダのデータ（テストデータなど）
"""
import argparse
import hashlib
import os
import sys
import tempfile
import tkinter as tk
from tkinter import messagebox
import traceback


def apply_data_dir_argument(argv):
    """--data-dir を、configを読み込む前に環境変数へ反映する。"""
    parser = argparse.ArgumentParser(description='家計管理アプリ')
    parser.add_argument('--data-dir', help='データを保存するフォルダ（テストデータ用など）')
    args, _ = parser.parse_known_args(argv)
    if args.data_dir:
        os.environ['HOUSEHOLD_DATA_DIR'] = os.path.abspath(args.data_dir)


if __name__ == '__main__':
    apply_data_dir_argument(sys.argv[1:])

from config import JSON_DIR  # noqa: E402  （--data-dir の反映後に読み込む）
from ui.main_window import MainWindow  # noqa: E402
from utils.app_logging import logger, setup_logging  # noqa: E402
from utils.font_utils import setup_japanese_font  # noqa: E402
from utils.instance_lock import acquire_lock, release_lock  # noqa: E402

# 多重起動の防止はデータフォルダごと（テストデータと本番データは同時に開ける）
_DATA_ID = hashlib.sha1(os.path.normcase(JSON_DIR).encode('utf-8')).hexdigest()[:10]
LOCK_FILE = os.path.join(tempfile.gettempdir(), f"kakeibo_app_{_DATA_ID}.lock")


def report_callback_exception(root):
    """画面操作中の想定外の例外を記録し、黙って失敗しないよう利用者に知らせる。"""
    def handler(exc_type, exc_value, exc_traceback):
        logger.error('画面操作中のエラー:\n%s',
                     ''.join(traceback.format_exception(exc_type, exc_value, exc_traceback)))
        try:
            messagebox.showerror(
                'エラー',
                f'操作中にエラーが発生しました。変更が保存されていない可能性があります。\n'
                f'{exc_value}\n\n詳細: {os.path.join(JSON_DIR, "app.log")}',
                parent=root)
        except tk.TclError:
            pass
    return handler


def main():
    """多重起動を防ぎ、終了時には必ず起動ロックを解放する。"""
    setup_logging(JSON_DIR)
    try:
        instance_lock = acquire_lock(LOCK_FILE)
    except OSError as error:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror('起動エラー', f'起動ロックを取得できません。\n{error}', parent=root)
        root.destroy()
        return
    if instance_lock is None:
        root = tk.Tk()
        root.withdraw()
        messagebox.showwarning("警告", "アプリケーションは既に起動しています。", parent=root)
        root.destroy()
        return

    root = None
    try:
        setup_japanese_font()
        root = tk.Tk()
        root.report_callback_exception = report_callback_exception(root)
        MainWindow(root)
        root.mainloop()
    except Exception as error:
        logger.exception('起動エラー')
        if root is not None:
            messagebox.showerror('起動エラー', str(error), parent=root)
    finally:
        try:
            if root is not None and root.winfo_exists():
                root.destroy()
        except tk.TclError:
            pass
        release_lock(instance_lock)


if __name__ == "__main__":
    main()
