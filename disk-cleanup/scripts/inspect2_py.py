# -*- coding: utf-8 -*-
"""检查npm-cache等目录当前状态。只读。"""
import os, sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

def dir_size(path):
    total = 0
    count = 0
    try:
        for root, dirs, files in os.walk(path):
            for f in files:
                try:
                    total += os.path.getsize(os.path.join(root, f))
                    count += 1
                except OSError:
                    pass
    except OSError as e:
        return -1, -1, str(e)
    return total, count, None

targets = [
    r'C:/Users/张谦/AppData/Local/npm-cache',
    r'C:/Users/张谦/AppData/Local/pnpm-cache',
    r'C:/Users/张谦/AppData/Local/@genieworkbuddy-desktop-updater',
    r'C:/Users/张谦/AppData/Local/@codebufffreebuff-desktop-updater',
    r'C:/Users/张谦/AppData/Local/vxe-drive-updater',
    r'C:/Users/张谦/AppData/Local/Doubao',
    r'C:/Users/张谦/AppData/Local/Steam',
    r'C:/Users/张谦/AppData/Local/NVIDIA/DXCache',
]
for p in targets:
    if not os.path.exists(p):
        print(f"[不存在] {p}")
        continue
    sz, cnt, err = dir_size(p)
    if err:
        print(f"[异常] {p}: {err}")
    else:
        print(f"[存在] {p}: {sz/1024/1024:.1f} MB, {cnt} 个文件")
