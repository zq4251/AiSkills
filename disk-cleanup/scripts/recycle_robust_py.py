# -*- coding: utf-8 -*-
"""健壮版送回收站：逐项处理目录内容，跳过被锁定文件。可还原。
用法: python recycle_robust_py.py MODE "path1" "path2" ...
MODE=clear   清空目录内容（保留目录本身，用于Temp）
MODE=delete  删除整个目录（用于缓存目录）
"""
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

NOGO = [
    r'C:/Windows', r'C:/Program Files', r'C:/Program Files (x86)', r'C:/ProgramData',
    r'C:/System Volume Information', r'C:/Recovery', r'C:/Users/张谦/Desktop',
    r'C:/Users/张谦/Downloads', r'C:/Users/张谦/Documents',
    r'C:/Users/张谦/.workbuddy', r'C:/pagefile.sys', r'C:/hiberfil.sys', r'C:/swapfile.sys',
]

def is_nogo(path):
    p = os.path.normpath(path).lower()
    for n in NOGO:
        np = os.path.normpath(n).lower()
        if p == np or p.startswith(np + os.sep):
            return True
    return False

def recycle_one(path):
    """尝试把单个文件/目录移入回收站。返回 True=成功，False=失败。"""
    if not os.path.exists(path):
        return True  # 已不存在视为成功
    if is_nogo(path):
        return False
    op = SHFILEOPSTRUCTW()
    op.hwnd = 0
    op.wFunc = 3
    op.pFrom = path + '\x00\x00'
    op.pTo = None
    op.fFlags = FLAGS
    op.fAnyOperationsAborted = False
    op.hNameMappings = None
    op.lpszProgressTitle = None
    r = shell32.SHFileOperationW(ctypes.byref(op))
    # 返回值不可靠，以存在性为准（稍等片刻让操作完成）
    for _ in range(5):
        if not os.path.exists(path):
            return True
        time.sleep(0.3)
    return False

def clear_dir(path):
    """清空目录内容（保留目录本身），跳过锁定项。返回(成功数, 跳过数, 失败数)。"""
    if not os.path.isdir(path):
        return 0, 0, 0
    ok = skip = fail = 0
    # 自底向上处理：先处理最深层的
    items = []
    for root, dirs, files in os.walk(path, topdown=False):
        for f in files:
            items.append(os.path.join(root, f))
        for d in dirs:
            items.append(os.path.join(root, d))
    items.append(path)  # 最后删目录本身
    # 处理所有项（路径从深到浅）
    for item in items:
        if os.path.isdir(item):
            # 目录：先尝试删除（若内部有锁定会失败）
            if recycle_one(item):
                ok += 1
            else:
                # 检查是否还残留内容
                try:
                    remaining = any(os.scandir(item))
                except OSError:
                    remaining = True
                if remaining:
                    fail += 1
                    # 打印但继续
        else:
            if recycle_one(item):
                ok += 1
            else:
                fail += 1
    return ok, skip, fail

def main():
    if len(sys.argv) < 3:
        print('用法: python recycle_robust_py.py MODE "path1" ...')
        return
    mode = sys.argv[1]
    paths = sys.argv[2:]
    print(f"模式: {mode}  目标数: {len(paths)}（全部进回收站，可还原）")
    print("="*80)
    total_ok = total_skip = total_fail = 0
    for p in paths:
        if not os.path.exists(p):
            print(f"[SKIP] {p}  (路径不存在)")
            total_skip += 1
            continue
        if is_nogo(p):
            print(f"[SKIP] {p}  (No-Go Zone)")
            total_skip += 1
            continue
        print(f"处理中: {p} ...", flush=True)
        if mode == 'clear':
            # 清空内容，保留目录本身（Temp 等系统需要）
            items = []
            for root, dirs, files in os.walk(p, topdown=False):
                for f in files:
                    items.append(os.path.join(root, f))
                for d in dirs:
                    items.append(os.path.join(root, d))
            ok = fail = 0
            for item in items:
                if recycle_one(item):
                    ok += 1
                else:
                    fail += 1
            total_ok += ok
            total_fail += fail
            try:
                sz = sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(p) for f in fs)
                print(f"  [完成] 清空 {p}  剩余 {sz/1024/1024:.1f} MB（被占用文件保留）")
            except OSError:
                print(f"  [完成] 清空 {p}")
        else:
            ok, skip, fail = clear_dir(p)
            total_ok += ok
            total_fail += fail
            if os.path.exists(p):
                try:
                    os.rmdir(p)
                    total_ok += 1
                    print(f"  [OK] 目录已删除 {p}")
                except OSError:
                    try:
                        sz = sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(p) for f in fs)
                        print(f"  [部分] {p} 剩余 {sz/1024/1024:.1f} MB（有文件被占用）")
                    except OSError:
                        print(f"  [部分] {p} 剩余内容（有文件被占用）")
            else:
                print(f"  [OK] 已删除 {p}")
    print("="*80)
    print(f"汇总: 成功处理项(含跳过)=~{total_ok}  失败(被锁定)=~{total_fail}")

if __name__ == '__main__':
    main()
