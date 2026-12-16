"""Briefly retry ordinary file operations when another process holds a lock."""
import time
from pathlib import Path


def retry_access(operation, *args):
    for delay in (0.2, 0.5, 1.0):
        try:
            return operation(*args)
        except PermissionError:
            time.sleep(delay)
    return operation(*args)


def access_hint(exc, source):
    name = exc.filename2 or exc.filename
    if not name:
        return "请检查文件或临时目录的访问权限。"
    path = Path(name)
    if path == source:
        return "原文件访问被拒绝。请关闭占用文件的程序后重试，若仍失败请核对读取权限。"
    if any(part.startswith("CommentExtractor-") for part in path.parts):
        return "临时副本访问被拒绝。请检查临时目录权限或文件占用情况。"
    return "请检查相关文件的访问权限。"
