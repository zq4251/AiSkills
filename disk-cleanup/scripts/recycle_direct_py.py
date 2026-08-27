# -*- coding: utf-8 -*-
"""整目录删除版：对每个目录直接 SHFileOperationW 一次删除（无锁定文件时很快）。
若失败（被占用），再用逐文件清空兜底。"""
import sys, os, ctypes, time
from ctypes import wintypes
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

class SHFILEOPSTRUCTW(ctypes.Structure):
    _fields_ = [('hwnd', wintypes.HWND), ('wFunc', wintypes.UINT),
                ('pFrom', wintypes.LPCWSTR), ('pTo', wintypes.LPCWSTR),
                ('fFlags', ctypes.c_ushort), ('fAnyOperationsAborted', wintypes.BOOL),
                ('hNameMappings', wintypes.LPVOID), ('lpszProgressTitle', wintypes.LPCWSTR)]

shell32 = ctypes.windll.shell32
shell32.SHFileOperationW.restype = ctypes.c_int
shell32.SHFileOperationW.argtypes = [ctypes.POINTER(SHFILEOPSTRUCTW)]
FOF_ALLOWUNDO = 0x40; FOF_NOCONFIRMATION = 0x10; FOF_SILENT = 0x4; FOF_NOERRORUI = 0x400
FLAGS = FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_SILENT | FOF_NOERRORUI

def recycle_dir_once(path):
    """整目录一次性移入回收站。返回 True 表示目录已不存在。"""
    if not os.path.exists(path):
        return True
    op = SHFILEOPSTRUCTW()
    op.hwnd = 0; op.wFunc = 3
    op.pFrom = path + '\x00\x00'
    op.pTo = None; op.fFlags = FLAGS
    op.fAnyOperationsAborted = False; op.hNameMappings = None; op.lpszProgressTitle = None
    r = shell32.SHFileOperationW(ctypes.byref(op))
    for _ in range(10):
        if not os.path.exists(path):
            return True
        time.sleep(0.2)
    return False

def dir_size(path):
    try:
        return sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(path) for f in fs)
    except OSError:
        return -1

def clear_files_fallback(path):
    """兜底：逐文件清空（仅当整目录删除失败时）。"""
    items = []
    for root, dirs, files in os.walk(path, topdown=False):
        for f in files: items.append(os.path.join(root, f))
        for d in dirs: items.append(os.path.join(root, d))
    ok = fail = 0
    for item in items:
        if not os.path.exists(item):
            ok += 1; continue
        op = SHFILEOPSTRUCTW()
        op.hwnd = 0; op.wFunc = 3
        op.pFrom = item + '\x00\x00'
        op.pTo = None; op.fFlags = FLAGS
        op.fAnyOperationsAborted = False; op.hNameMappings = None; op.lpszProgressTitle = None
        r = shell32.SHFileOperationW(ctypes.byref(op))
        for _ in range(3):
            if not os.path.exists(item): break
            time.sleep(0.1)
        if os.path.exists(item):
            fail += 1
        else:
            ok += 1
    return ok, fail

for path in sys.argv[1:]:
    if not os.path.exists(path):
        print(f"[SKIP] {path} (不存在)")
        continue
    before = dir_size(path)
    print(f"处理: {path} ({before/1024/1024:.1f} MB)", flush=True)
    if recycle_dir_once(path):
        print(f"  [OK] 整目录删除成功")
        continue
    # 整目录失败 -> 兜底逐文件
    print(f"  [部分] 整目录失败（有文件被占用），兜底逐文件...", flush=True)
    ok, fail = clear_files_fallback(path)
    after = dir_size(path)
    try:
        os.rmdir(path)
        print(f"  [OK] 兜底清空 {ok}项，失败 {fail}项，目录已删除")
    except OSError:
        print(f"  [部分] 兜底清空 {ok}项，失败 {fail}项，剩余 {after/1024/1024:.1f} MB")
