# -*- coding: utf-8 -*-
"""补充：用户目录 AppData 深度检查 + WeChat/QQ 数据 + 顶层大文件。只读。"""
import os, sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

def dir_size(path):
    total = 0
    try:
        for root, dirs, files in os.walk(path):
            for f in files:
                try:
                    total += os.path.getsize(os.path.join(root, f))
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

user = r'C:/Users/张谦'
print("AppData\\Local 一级子目录体积排序（>100MB）:")
local = os.path.join(user, 'AppData', 'Local')
rows = []
try:
    for e in os.scandir(local):
        if e.is_dir(follow_symlinks=False):
            print(f"  统计 {e.name} ...", flush=True)
            sz = dir_size(e.path)
            if sz > 100*1024*1024:
                rows.append((sz, e.name))
except OSError as ex:
    print(f"  读取失败: {ex}")
rows.sort(reverse=True)
for sz, name in rows:
    print(f"{human(sz):>12}  {name}")
print()
print("AppData\\Roaming 一级子目录体积排序（>100MB）:")
roam = os.path.join(user, 'AppData', 'Roaming')
rows2 = []
try:
    for e in os.scandir(roam):
        if e.is_dir(follow_symlinks=False):
            print(f"  统计 {e.name} ...", flush=True)
            sz = dir_size(e.path)
            if sz > 100*1024*1024:
                rows2.append((sz, e.name))
except OSError as ex:
    print(f"  读取失败: {ex}")
rows2.sort(reverse=True)
for sz, name in rows2:
    print(f"{human(sz):>12}  {name}")
print()
print("C盘根目录大文件（>500MB）:")
for e in os.scandir(r'C://'):
    try:
        if e.is_file():
            sz = os.path.getsize(e.path)
            if sz > 500*1024*1024:
                print(f"{human(sz):>12}  {e.name}")
    except OSError:
        pass
