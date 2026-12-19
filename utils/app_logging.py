"""アプリのログ設定。EXE（console=False）でもエラーを後から確認できるようにする。"""
import logging
import os
from logging.handlers import RotatingFileHandler

logger = logging.getLogger('household')


def setup_logging(directory):
    """household_json/app.log へローテーション付きで記録する。"""
    if logger.handlers:
        return
    logger.setLevel(logging.INFO)
    try:
        os.makedirs(directory, exist_ok=True)
        handler = RotatingFileHandler(os.path.join(directory, 'app.log'),
                                      maxBytes=1_000_000, backupCount=3, encoding='utf-8')
    except OSError:
        handler = logging.StreamHandler()
    handler.setFormatter(logging.Formatter('%(asctime)s %(levelname)s %(message)s'))
    logger.addHandler(handler)
