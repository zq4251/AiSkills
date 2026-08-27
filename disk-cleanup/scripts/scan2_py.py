# -*- coding: utf-8 -*-
"""快速统计：跳过 junction/reparse point，统计 Users 顶层、Documents/Downloads 细分。只读。"""
import os, sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

def dir_size(path):
    total = 0
    try:
        for root, dirs, files in os.walk(path, followlinks=False):
            # 过滤掉 junction/reparse point 目录
            dirs[:] = [d for d in dirs if not is_reparse(os.path.join(root, d))]
            for f in files:
                try:
                    total += os.path.getsize(os.path.join(root, f))
                except OSError:
                    pass
    except OSError:
        pass
    return total

def is_reparse(path):
    try:
        attrs = os.lstat(path)
        return bool(attrs.st_reparse_tag) if hasattr(attrs, 'st_reparse_tag') else False
    except OSError:
        return False

def human(n):
    for u in ['B','KB','MB','GB','TB']:
        if n < 1024: return f"{n:.1f} {u}"
        n /= 1024
    return f"{n:.1f} PB"

user = r'C:/Users/张谦'
print("Users\\张谦 顶层目录（跳过junction）:")
rows = []
for e in os.scandir(user):
    if e.is_dir(follow_symlinks=False) and not is_reparse(e.path):
        print(f"  统计 {e.name} ...", flush=True)
        sz = dir_size(e.path)
        rows.append((sz, e.name))
    elif is_reparse(e.path):
        print(f"  [junction跳过] {e.name}")
rows.sort(reverse=True)
for sz, name in rows:
    print(f"{human(sz):>12}  {name}")

print()
print("Documents 一级子目录（>200MB）:")
docs = os.path.join(user, 'Documents')
rows2 = []
for e in os.scandir(docs):
    if e.is_dir(follow_symlinks=False) and not is_reparse(e.path):
        print(f"  统计 {e.name} ...", flush=True)
        sz = dir_size(e.path)
        if sz > 200*1024*1024:
            rows2.append((sz, e.name))
rows2.sort(reverse=True)
for sz, name in rows2:
    print(f"{human(sz):>12}  {name}")

print()
print("Downloads 一级子目录/文件（>100MB）:")
dl = os.path.join(user, 'Downloads')
rows3 = []
for e in os.scandir(dl):
    try:
        if e.is_dir(follow_symlinks=False) and not is_reparse(e.path):
            sz = dir_size(e.path)
        else:
            sz = os.path.getsize(e.path)
        if sz > 100*1024*1024:
            rows3.append((sz, e.name))
    except OSError:
        pass
rows3.sort(reverse=True)
for sz, name in rows3:
    print(f"{human(sz):>12}  {name}")
