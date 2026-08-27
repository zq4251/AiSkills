# -*- coding: utf-8 -*-
"""最小化测试 SHFileOperationW 单文件删除。"""
import sys, os, ctypes, tempfile
from ctypes import wintypes
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

class SHFILEOPSTRUCTW(ctypes.Structure):
    _fields_ = [('hwnd', wintypes.HWND), ('wFunc', wintypes.UINT),
                ('pFrom', wintypes.LPCWSTR), ('pTo', wintypes.LPCWSTR),
                ('fFlags', ctypes.c_ushort), ('fAnyOperationsAborted', wintypes.BOOL),
                ('hNameMappings', wintypes.LPVOID), ('lpszProgressTitle', wintypes.LPCWSTR)]

# 创建测试文件
test_dir = os.path.join(tempfile.gettempdir(), 'recycle_test')
os.makedirs(test_dir, exist_ok=True)
test_file = os.path.join(test_dir, 'test_delete_me.txt')
with open(test_file, 'w') as f:
    f.write('test')

shell32 = ctypes.windll.shell32
shell32.SHFileOperationW.restype = ctypes.c_int
shell32.SHFileOperationW.argtypes = [ctypes.POINTER(SHFILEOPSTRUCTW)]

def try_delete(path, flags):
    op = SHFILEOPSTRUCTW()
    op.hwnd = 0
    op.wFunc = 3  # FO_DELETE
    op.pFrom = path + '\x00\x00'
    op.pTo = None
    op.fFlags = flags
    op.fAnyOperationsAborted = False
    op.hNameMappings = None
    op.lpszProgressTitle = None
    ctypes.windll.kernel32.SetLastError(0)
    r = shell32.SHFileOperationW(ctypes.byref(op))
    gle = ctypes.windll.kernel32.GetLastError()
    exists = os.path.exists(path)
    return r, gle, op.fAnyOperationsAborted, exists

FOF_ALLOWUNDO = 0x40; FOF_NOCONFIRMATION = 0x10; FOF_SILENT = 0x4; FOF_NOERRORUI = 0x400

print(f"测试文件: {test_file}")
combos = [
    ('A: ALLOWUNDO+NOCONF+SILENT', FOF_ALLOWUNDO|FOF_NOCONFIRMATION|FOF_SILENT),
    ('B: ALLOWUNDO only', FOF_ALLOWUNDO),
    ('C: no flags', 0),
]
for name, flags in combos:
    # 每次重新创建
    if not os.path.exists(test_file):
        with open(test_file, 'w') as f:
            f.write('test')
    r, gle, aborted, exists = try_delete(test_file, flags)
    print(f"{name}: ret={r} (0x{r:x})  GetLastError={gle} (0x{gle:x})  aborted={aborted}  still_exists={exists}")
