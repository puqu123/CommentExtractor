"""Briefly retry ordinary file operations when another process holds a lock."""
import os
import time
from pathlib import Path


def retry_access(operation, *args):
    for delay in (0.2, 0.5, 1.0, 1.5, 2.0):
        try:
            return operation(*args)
        except PermissionError as exc:
            if delay > 1.0 and getattr(exc, "winerror", None) not in (32, 33):
                raise
            time.sleep(delay)
    return operation(*args)


def _open_shared(path, _flags):
    import _winapi
    import ctypes
    from ctypes import wintypes
    import msvcrt

    # Ask only for read access. Allow another process to rename/replace the
    # file while our handle still points at the original Office package.
    create = ctypes.WinDLL("kernel32", use_last_error=True).CreateFileW
    create.argtypes = (wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                       wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE)
    create.restype = wintypes.HANDLE
    handle = create(path, _winapi.GENERIC_READ, 1 | 2 | 4, None, _winapi.OPEN_EXISTING, 0, None)
    if handle == wintypes.HANDLE(-1).value:
        exc = ctypes.WinError(ctypes.get_last_error())
        exc.filename = path
        raise exc
    try:
        return msvcrt.open_osfhandle(handle, os.O_RDONLY | os.O_BINARY)
    except Exception:
        _winapi.CloseHandle(handle)
        raise


def open_source(path):
    try:
        return open(path, "rb")
    except PermissionError:
        if os.name != "nt":
            raise
        return open(path, "rb", opener=_open_shared)


def access_hint(exc, source):
    name = exc.filename2 or exc.filename
    if not name:
        return "请检查文件或临时目录的访问权限。"
    path = Path(name)
    code = getattr(exc, "winerror", None)
    if code in (32, 33):
        target = "原文件" if path == source else "临时文件"
        return f"{target}被其他进程占用（Windows {code}）。请关闭占用程序后重试。"
    if path == source:
        return "原文件访问被拒绝。请关闭占用文件的程序后重试，若仍失败请核对读取权限。"
    if any(part.startswith("CommentExtractor-") for part in path.parts):
        return "临时副本访问被拒绝。请检查临时目录权限或文件占用情况。"
    return "请检查相关文件的访问权限。"
