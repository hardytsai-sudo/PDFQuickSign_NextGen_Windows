"""Cooperative process locks for plugin lifecycle maintenance.

These locks cannot constrain old hosts or programs that bypass this module.
"""
import ctypes
import hashlib
import os
from pathlib import Path
import re
import tempfile
import threading


class PluginLockBusy(RuntimeError):
    pass


class _Overlapped(ctypes.Structure):
    _fields_ = [('Internal', ctypes.c_size_t), ('InternalHigh', ctypes.c_size_t),
                ('Offset', ctypes.c_ulong), ('OffsetHigh', ctypes.c_ulong),
                ('hEvent', ctypes.c_void_p)]


class PluginLifecycleLock:
    """A shared runtime or exclusive maintenance lock, held until close."""
    def __init__(self, root, plugin_id, exclusive=False):
        if not isinstance(plugin_id, str) or not re.fullmatch(r'[a-z][a-z0-9_-]{0,47}', plugin_id):
            raise ValueError('無效的外掛識別碼')
        directory = Path(os.environ.get('LOCALAPPDATA') or tempfile.gettempdir()) / 'PDFQuickSign' / 'plugin_locks'
        directory.mkdir(parents=True, exist_ok=True)
        identity = os.path.normcase(str(Path(root).resolve())) + '\0' + plugin_id
        name = hashlib.sha256(identity.encode('utf-8')).hexdigest() + '.lock'
        self._stream = open(directory / name, 'a+b')
        self._overlapped = _Overlapped()
        try:
            if os.name == 'nt':
                import msvcrt
                kernel = ctypes.WinDLL('kernel32', use_last_error=True)
                self._unlock = kernel.UnlockFileEx
                self._unlock.argtypes = [ctypes.c_void_p, ctypes.c_ulong, ctypes.c_ulong,
                                         ctypes.c_ulong, ctypes.POINTER(_Overlapped)]
                self._unlock.restype = ctypes.c_int
                lock = kernel.LockFileEx
                lock.argtypes = [ctypes.c_void_p, ctypes.c_ulong, ctypes.c_ulong,
                                 ctypes.c_ulong, ctypes.c_ulong, ctypes.POINTER(_Overlapped)]
                lock.restype = ctypes.c_int
                self._handle = msvcrt.get_osfhandle(self._stream.fileno())
                flags = 1 | (2 if exclusive else 0)  # fail immediately; optional exclusive
                if not lock(self._handle, flags, 0, 1, 0, ctypes.byref(self._overlapped)):
                    error = ctypes.get_last_error()
                    if error in (33, 158):
                        raise PluginLockBusy('外掛正在被其他程序使用或維護。')
                    raise ctypes.WinError(error)
            else:
                import fcntl
                try:
                    fcntl.flock(self._stream.fileno(),
                                (fcntl.LOCK_EX if exclusive else fcntl.LOCK_SH) | fcntl.LOCK_NB)
                except BlockingIOError as exc:
                    raise PluginLockBusy('外掛正在被其他程序使用或維護。') from exc
        except BaseException:
            self._stream.close()
            raise

    def close(self):
        if self._stream is None:
            return
        stream, self._stream = self._stream, None
        try:
            if os.name == 'nt':
                if not self._unlock(self._handle, 0, 1, 0, ctypes.byref(self._overlapped)):
                    raise ctypes.WinError(ctypes.get_last_error())
            else:
                import fcntl
                fcntl.flock(stream.fileno(), fcntl.LOCK_UN)
        finally:
            stream.close()

    def __enter__(self): return self
    def __exit__(self, *args): self.close()


_runtime_locks = {}
_guard = threading.Lock()


def retain_runtime_lock(root, plugin_id):
    """Retain the lock to process exit: imported plugin modules can stay cached."""
    key = (os.path.normcase(str(Path(root).resolve())), plugin_id)
    with _guard:
        if key not in _runtime_locks:
            _runtime_locks[key] = PluginLifecycleLock(root, plugin_id)
