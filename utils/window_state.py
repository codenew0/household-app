"""メインウィンドウのサイズ・位置・最大化状態の保存と復元。

手動でサイズを変えた場合だけ window.json に保存し、次回起動時はその大きさで開く。
モニター構成や解像度が変わっていても、画面からはみ出さないよう補正する。
"""
import json
import os
import re
import sys
import tempfile

FILE_NAME = 'window.json'
TASKBAR_MARGIN = 48   # 作業領域が取れない環境で、画面下端のタスクバー分として空ける
TITLE_MARGIN = 40     # タイトルバー・メニュー分（ウィンドウの高さには含まれない）


def work_area(root, rect=None):
    """rect（左, 上, 右, 下）に最も近いモニターの作業領域（タスクバーを除く）。

    rectを省略すると主モニター。Windows以外では画面全体からタスクバー分を除く。
    """
    if sys.platform == 'win32':
        try:
            import ctypes
            from ctypes import wintypes

            class MonitorInfo(ctypes.Structure):
                _fields_ = [('cbSize', wintypes.DWORD), ('rcMonitor', wintypes.RECT),
                            ('rcWork', wintypes.RECT), ('dwFlags', wintypes.DWORD)]

            user32 = ctypes.windll.user32
            user32.MonitorFromRect.restype = ctypes.c_void_p
            user32.MonitorFromRect.argtypes = [ctypes.POINTER(wintypes.RECT), wintypes.DWORD]
            user32.GetMonitorInfoW.argtypes = [ctypes.c_void_p, ctypes.POINTER(MonitorInfo)]
            area = wintypes.RECT(*(rect or (0, 0, 1, 1)))
            monitor = user32.MonitorFromRect(ctypes.byref(area), 2)  # 最も近いモニター
            info = MonitorInfo()
            info.cbSize = ctypes.sizeof(MonitorInfo)
            if monitor and user32.GetMonitorInfoW(monitor, ctypes.byref(info)):
                work = info.rcWork
                return work.left, work.top, work.right, work.bottom
        except (AttributeError, OSError, TypeError):
            pass
    return 0, 0, root.winfo_screenwidth(), root.winfo_screenheight() - TASKBAR_MARGIN


def load(path):
    """保存済みの {'width', 'height', 'x', 'y', 'zoomed'}。無い・壊れている場合はNone。"""
    try:
        with open(path, encoding='utf-8') as stream:
            data = json.load(stream)
        result = {key: int(data[key]) for key in ('width', 'height', 'x', 'y')}
        result['zoomed'] = bool(data.get('zoomed', False))
    except (OSError, ValueError, KeyError, TypeError):
        return None
    if result['width'] <= 0 or result['height'] <= 0:
        return None
    return result


def save(path, width, height, x, y, zoomed):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    fd, temporary = tempfile.mkstemp(dir=os.path.dirname(path), suffix='.tmp')
    try:
        with os.fdopen(fd, 'w', encoding='utf-8') as stream:
            json.dump({'width': width, 'height': height, 'x': x, 'y': y, 'zoomed': zoomed}, stream)
        os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


def fit(width, height, x, y, area, min_size=(1, 1)):
    """作業領域 area（左, 上, 右, 下）に収まる (幅, 高さ, x, y) に補正する。"""
    left, top, right, bottom = area
    max_width = right - left
    max_height = bottom - top - TITLE_MARGIN
    width = max(min(width, max_width), min(min_size[0], max_width))
    height = max(min(height, max_height), min(min_size[1], max_height))
    x = max(min(x, right - width), left)
    y = max(min(y, bottom - TITLE_MARGIN - height), top)
    return width, height, x, y


def default_geometry(area, size):
    """既定サイズを作業領域に収め、中央に置いた (幅, 高さ, x, y)。"""
    left, top, right, bottom = area
    # 初回は余裕を持たせ、下端の集計バーが隠れないようにする
    width = min(size[0], right - left - 40)
    height = min(size[1], bottom - top - TITLE_MARGIN - 100)
    x = left + max(0, (right - left - width) // 2)
    y = top + max(0, (bottom - top - TITLE_MARGIN - height) // 2)
    return width, height, x, y


def parse_geometry(text):
    """Tkの 'WxH+X+Y'（負の座標は '+-10'）を (幅, 高さ, x, y) にする。"""
    match = re.fullmatch(r'(\d+)x(\d+)\+(-?\d+)\+(-?\d+)', text.strip())
    if not match:
        raise ValueError(f'ウィンドウ位置の形式が不正です: {text}')
    return tuple(int(value) for value in match.groups())
