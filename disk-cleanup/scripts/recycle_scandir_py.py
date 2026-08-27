# -*- coding: utf-8 -*-
"""scandir 逐层删除（容错断链），送回收站。"""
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

def recycle_one(path):
    if not os.path.exists(path) and not os.path.islink(path):
        return True
    op = SHFILEOPSTRUCTW()
    op.hwnd = 0; op.wFunc = 3
    op.pFrom = path + '\x00\x00'
    op.pTo = None; op.fFlags = FLAGS
    op.fAnyOperationsAborted = False; op.hNameMappings = None; op.lpszProgressTitle = None
    r = shell32.SHFileOperationW(ctypes.byref(op))
    for _ in range(5):
        try:
            if not os.path.exists(path) and not os.path.islink(path):
                return True
        except OSError:
            return True
        time.sleep(0.2)
    return False

def collect(path, max_items=200000):
    """scandir 收集所有条目（跳过断链），返回从深到浅。"""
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
                elif e.is_symlink():
                    items.append(full)  # 断链/符号链接单独处理
                else:
                    items.append(full)
            except OSError:
                items.append(full)  # 无法 stat，直接尝试删
        if len(items) > max_items:
            return
    walk(path)
    return items

def main():
    ok = fail = 0
    for path in sys.argv[1:]:
        if not (os.path.exists(path) or os.path.islink(path)):
            print(f"[SKIP] {path} (不存在)")
            continue
        print(f"收集条目: {path} ...", flush=True)
        items = collect(path)
        items = items + [path]  # 最后删根
        print(f"  共 {len(items)} 项", flush=True)
        for item in items:
            if recycle_one(item):
                ok += 1
            else:
                fail += 1
                if fail <= 5:
                    print(f"  [锁] {item}")
        exists = os.path.exists(path) or os.path.islink(path)
        print(f"  -> {'已删除' if not exists else '仍有残留'}  ok={ok}  locked={fail}")
    print(f"总计: ok={ok}  locked={fail}")

if __name__ == '__main__':
    main()
