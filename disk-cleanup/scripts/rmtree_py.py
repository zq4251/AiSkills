# -*- coding: utf-8 -*-
"""直接删除纯缓存目录（npm-cache/pnpm-cache等，可自动重建）。容错断链。"""
import os, sys, shutil
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

def onerror(func, path, exc_info):
    # 跳过无法删除的项（被占用/权限）
    print(f"  [跳过] {path}: {exc_info[1]}")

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

for path in sys.argv[1:]:
    if not os.path.exists(path):
        print(f"[SKIP] {path} (不存在)")
        continue
    sz = dir_size(path)
    print(f"删除: {path} ({sz/1024/1024:.1f} MB)", flush=True)
    try:
        shutil.rmtree(path, onerror=onerror)
    except Exception as e:
        print(f"  [异常] {e}")
    if os.path.exists(path):
        remaining = dir_size(path)
        print(f"  [部分] 剩余 {remaining/1024/1024:.1f} MB（被占用项保留）")
    else:
        print(f"  [OK] 已删除")
