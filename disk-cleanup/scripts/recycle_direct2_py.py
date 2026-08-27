# -*- coding: utf-8 -*-
"""整目录删除（每目录一次调用），处理剩余目录。"""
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

def recycle_dir(path):
    if not os.path.exists(path):
        return 'GONE'
    op = SHFILEOPSTRUCTW()
    op.hwnd = 0; op.wFunc = 3
    op.pFrom = path + '\x00\x00'
    op.pTo = None; op.fFlags = FLAGS
    op.fAnyOperationsAborted = False; op.hNameMappings = None; op.lpszProgressTitle = None
    r = shell32.SHFileOperationW(ctypes.byref(op))
    time.sleep(1.0)
    if not os.path.exists(path):
        return 'OK'
    return f'FAIL(0x{r:x}, aborted={op.fAnyOperationsAborted})'

def dir_size(path):
    try:
        return sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(path) for f in fs)
    except OSError:
        return -1

for path in sys.argv[1:]:
    if not os.path.exists(path):
        print(f"[SKIP] {path} (不存在)")
        continue
    sz = dir_size(path)
    print(f"处理: {path} ({sz/1024/1024:.1f} MB)", flush=True)
    result = recycle_dir(path)
    print(f"  -> {result}")
