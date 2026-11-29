"""家計管理アプリケーションのエントリーポイント。"""
import os
import tempfile
import tkinter as tk
from tkinter import messagebox
import traceback

from config import JSON_DIR
from ui.main_window import MainWindow
from utils.app_logging import logger, setup_logging
from utils.font_utils import setup_japanese_font
from utils.instance_lock import acquire_lock, release_lock

LOCK_FILE = os.path.join(tempfile.gettempdir(), "kakeibo_app.lock")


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
