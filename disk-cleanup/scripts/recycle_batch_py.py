# -*- coding: utf-8 -*-
"""批量送回收站：SHFileOperationW 支持多路径（双null分隔），一次删除一批。"""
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

def batch_recycle(paths):
    """一次删除一批路径。返回成功数。"""
    if not paths:
        return 0
    multi = '\x00'.join(paths) + '\x00\x00'
    op = SHFILEOPSTRUCTW()
    op.hwnd = 0; op.wFunc = 3
    op.pFrom = multi
    op.pTo = None; op.fFlags = FLAGS
    op.fAnyOperationsAborted = False; op.hNameMappings = None; op.lpszProgressTitle = None
    r = shell32.SHFileOperationW(ctypes.byref(op))
    time.sleep(0.5)
    # 统计成功数
    ok = 0
    for p in paths:
        try:
            if not os.path.exists(p) and not os.path.islink(p):
                ok += 1
        except OSError:
            ok += 1
    return ok

def collect(path):
    """收集所有条目，跳过断链。"""
    items = []
    def walk(p):
        try:
            entries = list(os.scandir(p))
        except OSError:
            return
        for e in entries:
            full = e.path
            try:
                if e.is_dir(follow_symlinks=False):
                    walk(full)
                    items.append(full)
                else:
                    items.append(full)
            except OSError:
                items.append(full)
    walk(path)
    return items

for path in sys.argv[1:]:
    if not os.path.exists(path) and not os.path.islink(path):
        print(f"[SKIP] {path} (不存在)")
        continue
    print(f"收集: {path} ...", flush=True)
    items = collect(path)
    items.reverse()  # 先深后浅
    items.append(path)
    print(f"  共 {len(items)} 项，分批删除...", flush=True)
    BATCH = 300
    total_ok = 0
    for i in range(0, len(items), BATCH):
        batch = items[i:i+BATCH]
        total_ok += batch_recycle(batch)
    exists = os.path.exists(path) or os.path.islink(path)
    print(f"  -> {'已删除' if not exists else '仍有残留'}  ok={total_ok}/{len(items)}")
