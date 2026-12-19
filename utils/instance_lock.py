"""OSがプロセス終了時に解放する、多重起動防止用のファイルロック。"""
import errno
import os


def acquire_lock(path):
    """ロック済みならNone、取得できれば開いたファイルを返す。"""
    stream = open(path, 'a+b')
    try:
        if stream.tell() == 0:
            stream.write(b'0')
            stream.flush()
        stream.seek(0)
        if os.name == 'nt':
            import msvcrt
            msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError as error:
        stream.close()
        if error.errno in (errno.EACCES, errno.EAGAIN, errno.EDEADLK):
            return None
        raise
    return stream


def release_lock(stream):
    # パスを削除すると、別のプロセスが別ファイルをロックできてしまう。
    # ファイルは残し、ハンドルを閉じることでOSのロックだけを解除する。
    if stream is not None:
        stream.close()
