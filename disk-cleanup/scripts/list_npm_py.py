# -*- coding: utf-8 -*-
"""列出 npm-cache / pnpm-cache 顶层条目（不递归）。只读。"""
import os, sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

def safe_size(path):
    total = 0
    try:
        for root, dirs, files in os.walk(path):
            # 跳过断链目录
            dirs[:] = [d for d in dirs if not os.path.islink(os.path.join(root, d))]
            for f in files:
                try:
                    total += os.path.getsize(os.path.join(root, f))
                except OSError:
                    pass
    except OSError:
        pass
    return total

for base, label in [(r'C:/Users/张谦/AppData/Local/npm-cache', 'npm-cache'),
                    (r'C:/Users/张谦/AppData/Local/pnpm-cache', 'pnpm-cache')]:
    print(f"===== {label} 顶层条目 =====")
    try:
        for e in os.scandir(base):
            try:
                if e.is_dir(follow_symlinks=False):
                    sz = safe_size(e.path)
                    print(f"  [dir ] {e.name}: {sz/1024/1024:.1f} MB")
                elif e.is_symlink():
                    print(f"  [link] {e.name} -> {os.readlink(e.path)}")
                else:
                    print(f"  [file] {e.name}: {os.path.getsize(e.path)/1024:.0f} KB")
            except OSError as ex:
                print(f"  [err ] {e.name}: {ex}")
    except OSError as ex:
        print(f"  读取失败: {ex}")
    print()
