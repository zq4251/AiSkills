# -*- coding: utf-8 -*-
"""C盘只读扫描：磁盘总览 + 顶层目录 + 已知缓存/临时目录。只读，不修改任何文件。"""
import os, sys, ctypes, time
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

def disk_usage(path):
    free = ctypes.c_ulonglong(0); total = ctypes.c_ulonglong(0)
    ctypes.windll.kernel32.GetDiskFreeSpaceExW(ctypes.c_wchar_p(path), None, ctypes.pointer(total), ctypes.pointer(free))
    return total.value, free.value

def dir_size(path, fast=True):
    """只读统计目录体积。fast=True 时对部分已知大目录仍全量遍历。"""
    total = 0
    try:
        for root, dirs, files in os.walk(path):
            # 跳过系统重解析点/无权限目录，避免挂起
            try:
                for f in files:
                    try:
                        total += os.path.getsize(os.path.join(root, f))
                    except OSError:
                        pass
            except OSError:
                pass
    except OSError:
        pass
    return total

def human(n):
    for u in ['B','KB','MB','GB','TB']:
        if n < 1024: return f"{n:.1f} {u}"
        n /= 1024
    return f"{n:.1f} PB"

print("="*60)
print("C盘磁盘总览")
print("="*60)
total, free = disk_usage("C://")
used = total - free
print(f"总容量: {human(total)}")
print(f"已使用: {human(used)}  ({used/total*100:.1f}%)")
print(f"可用:   {human(free)}")

print()
print("="*60)
print("C盘顶层目录体积（只读遍历，可能需要几分钟）")
print("="*60)
root = "C://"
try:
    entries = [(e.name, e.path, e.is_dir(follow_symlinks=False)) for e in os.scandir(root)]
except OSError as e:
    print(f"无法读取C盘根目录: {e}")
    entries = []

results = []
for name, path, isdir in entries:
    if not isdir:
        continue
    if name.lower() in ('windows', 'program files', 'program files (x86)', 'programdata', 'system volume information', '$recycle.bin', 'recovery'):
        # 系统关键目录：粗略跳过或快速统计
        print(f"  [系统目录，跳过深度遍历] {name}")
        continue
    print(f"  正在统计: {name} ...", flush=True)
    sz = dir_size(path)
    results.append((sz, name, path))
    print(f"    -> {human(sz)}")

results.sort(reverse=True)
print()
print("-"*60)
print("顶层目录排序（不含系统关键目录）:")
for sz, name, path in results:
    print(f"  {human(sz):>12}  {name}  {path}")
print("="*60)
