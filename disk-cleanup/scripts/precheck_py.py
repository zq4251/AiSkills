# -*- coding: utf-8 -*-
"""删除前检查：查看目标目录内容性质，判断可删性。只读。"""
import os, sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

def human(n):
    for u in ['B','KB','MB','GB','TB']:
        if n < 1024: return f"{n:.1f} {u}"
        n /= 1024
    return f"{n:.1f} PB"

def top_items(path, n=8):
    """列出目录内最大子项"""
    items = []
    try:
        for e in os.scandir(path):
            try:
                if e.is_dir(follow_symlinks=False):
                    sz = sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(e.path) for f in fs if True) or 0
                else:
                    sz = os.path.getsize(e.path)
                items.append((sz, e.name))
            except OSError:
                pass
    except OSError as ex:
        return [f"读取失败: {ex}"]
    items.sort(reverse=True)
    return items[:n]

def dir_size_fast(path):
    try:
        return sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(path) for f in fs)
    except OSError:
        return 0

targets = [
    (r'C:/Users/张谦/AppData/Local/@genieworkbuddy-desktop-updater', 'WorkBuddy更新器'),
    (r'C:/Users/张谦/AppData/Local/@codebufffreebuff-desktop-updater', 'CodeBuff更新器'),
    (r'C:/Users/张谦/AppData/Local/vxe-drive-updater', '微盘更新器'),
    (r'C:/Users/张谦/AppData/Local/ima.copilot', 'ima.copilot'),
    (r'C:/Users/张谦/AppData/Local/Doubao', '豆包'),
    (r'C:/Users/张谦/AppData/Local/Steam', 'Steam客户端'),
    (r'C:/Users/张谦/AppData/Local/Packages', 'Packages'),
    (r'C:/Users/张谦/AppData/Local/NVIDIA/DXCache', 'NVIDIA DXCache'),
]
for path, label in targets:
    if not os.path.exists(path):
        print(f"[不存在] {label}: {path}")
        continue
    sz = dir_size_fast(path)
    print(f"\n===== {label} ({human(sz)}) =====")
    print(f"路径: {path}")
    for sz2, name in top_items(path):
        print(f"  {human(sz2):>12}  {name}")
