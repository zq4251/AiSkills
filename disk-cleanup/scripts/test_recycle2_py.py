# -*- coding: utf-8 -*-
"""目录级测试：SHFileOperationW 删除目录到回收站。"""
import sys, os, ctypes, tempfile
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

def try_delete_dir(path, flags):
    op = SHFILEOPSTRUCTW()
    op.hwnd = 0
    op.wFunc = 3  # FO_DELETE
    op.pFrom = path + '\x00\x00'
    op.pTo = None
    op.fFlags = flags
    op.fAnyOperationsAborted = False
    op.hNameMappings = None
    op.lpszProgressTitle = None
    r = shell32.SHFileOperationW(ctypes.byref(op))
    return r, op.fAnyOperationsAborted, os.path.exists(path)

FOF_ALLOWUNDO = 0x40; FOF_NOCONFIRMATION = 0x10; FOF_SILENT = 0x4; FOF_NOERRORUI = 0x400

# 创建测试目录（含子文件）
test_dir = os.path.join(tempfile.gettempdir(), 'recycle_dir_test')
try:
    import shutil; shutil.rmtree(test_dir, ignore_errors=True)
except: pass
os.makedirs(os.path.join(test_dir, 'sub'))
with open(os.path.join(test_dir, 'sub', 'a.txt'), 'w') as f: f.write('x')
with open(os.path.join(test_dir, 'b.txt'), 'w') as f: f.write('y')

print(f"测试目录: {test_dir}")
combos = [
    ('A: ALLOWUNDO+NOCONF+SILENT+NOERRORUI', FOF_ALLOWUNDO|FOF_NOCONFIRMATION|FOF_SILENT|FOF_NOERRORUI),
    ('B: ALLOWUNDO+NOCONF+SILENT', FOF_ALLOWUNDO|FOF_NOCONFIRMATION|FOF_SILENT),
]
for name, flags in combos:
    try:
        import shutil; shutil.rmtree(test_dir, ignore_errors=True)
    except: pass
    os.makedirs(os.path.join(test_dir, 'sub'))
    with open(os.path.join(test_dir, 'sub', 'a.txt'), 'w') as f: f.write('x')
    with open(os.path.join(test_dir, 'b.txt'), 'w') as f: f.write('y')
    r, aborted, exists = try_delete_dir(test_dir, flags)
    print(f"{name}: ret={r} (0x{r:x})  aborted={aborted}  still_exists={exists}")
