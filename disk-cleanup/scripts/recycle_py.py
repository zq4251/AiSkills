# -*- coding: utf-8 -*-
"""送回收站脚本（Python 版）：SHFileOperationW 带 FOF_ALLOWUNDO，可还原。
用法: python recycle_py.py "path1" "path2" ...
No-Go Zones 直接拒绝。每项独立处理并汇报 [OK]/[SKIP]/[FAIL]。"""
import sys, os, ctypes
from ctypes import wintypes
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

# No-Go Zones（永不触碰）
NOGO = [
    r'C:/Windows', r'C:/Program Files', r'C:/Program Files (x86)', r'C:/ProgramData',
    r'C:/System Volume Information', r'C:/Recovery', r'C:/Users/张谦/Desktop',
    r'C:/Users/张谦/Downloads', r'C:/Users/张谦/Documents',
    r'C:/Users/张谦/.workbuddy',
    r'C:/pagefile.sys', r'C:/hiberfil.sys', r'C:/swapfile.sys',
]

def is_nogo(path):
    p = os.path.normpath(path).lower()
    for n in NOGO:
        if p == os.path.normpath(n).lower() or p.startswith(os.path.normpath(n).lower() + os.sep):
            return True
    return False

def recycle(path):
    if is_nogo(path):
        return 'SKIP', 'No-Go Zone'
    if not os.path.exists(path):
        return 'SKIP', '路径不存在'
    # SHFileOperationW 结构
    class SHFILEOPSTRUCTW(ctypes.Structure):
        _fields_ = [('hwnd', wintypes.HWND), ('wFunc', wintypes.UINT),
                    ('pFrom', wintypes.LPCWSTR), ('pTo', wintypes.LPCWSTR),
                    ('fFlags', ctypes.c_ushort), ('fAnyOperationsAborted', wintypes.BOOL),
                    ('hNameMappings', wintypes.LPVOID), ('lpszProgressTitle', wintypes.LPCWSTR)]
    FO_DELETE = 3
    FOF_ALLOWUNDO = 0x40
    FOF_NOCONFIRMATION = 0x10
    FOF_SILENT = 0x4
    FOF_NOERRORUI = 0x400
    flags = FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_SILENT | FOF_NOERRORUI
    op = SHFILEOPSTRUCTW()
    op.hwnd = 0
    op.wFunc = FO_DELETE
    op.pFrom = path + '\x00\x00'  # 双 null 结尾
    op.pTo = None
    op.fFlags = flags
    op.fAnyOperationsAborted = False
    op.hNameMappings = None
    op.lpszProgressTitle = None
    shell32 = ctypes.windll.shell32
    shell32.SHFileOperationW.restype = ctypes.c_int
    shell32.SHFileOperationW.argtypes = [ctypes.POINTER(SHFILEOPSTRUCTW)]
    result = shell32.SHFileOperationW(ctypes.byref(op))
    if result == 0 and not op.fAnyOperationsAborted:
        return 'OK', ''
    if result == 0 and op.fAnyOperationsAborted:
        return 'FAIL', f'部分文件被占用，操作中止 (0x{result:x})'
    return 'FAIL', f'错误码 0x{result:x}'

def main():
    paths = sys.argv[1:]
    if not paths:
        print('用法: python recycle_py.py "path1" "path2" ...')
        return
    print(f"计划处理 {len(paths)} 项（移入回收站，可还原）")
    print("="*80)
    ok = skip = fail = 0
    for p in paths:
        status, note = recycle(p)
        if status == 'OK':
            ok += 1
            print(f"[OK]   {p}")
        elif status == 'SKIP':
            skip += 1
            print(f"[SKIP] {p}  ({note})")
        else:
            fail += 1
            print(f"[FAIL] {p}  ({note})")
    print("="*80)
    print(f"汇总: OK={ok}  SKIP={skip}  FAIL={fail}")

if __name__ == '__main__':
    main()
