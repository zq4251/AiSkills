# -*- coding: utf-8 -*-
"""检查目标路径当前是否存在。只读。"""
import os, sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

targets = [
    (r'C:/Users/张谦/AppData/Local/Temp', '用户TEMP'),
    (r'C:/Users/张谦/AppData/Local/CrashDumps', 'CrashDumps'),
    (r'C:/Users/张谦/AppData/Local/NVIDIA/DXCache', 'NVIDIA DXCache'),
    (r'C:/Users/张谦/AppData/Local/Google/Chrome/User Data\Default\Cache', 'Chrome缓存'),
    (r'C:/Users/张谦/AppData/Local/npm-cache', 'npm-cache'),
    (r'C:/Users/张谦/AppData/Local/pnpm-cache', 'pnpm-cache'),
]
for path, label in targets:
    if os.path.exists(path):
        # 统计剩余大小
        try:
            sz = sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(path) for f in fs)
        except OSError:
            sz = -1
        print(f"[仍存在] {label}: {path}  剩余 {sz/1024/1024:.1f} MB")
    else:
        print(f"[已删除] {label}: {path}")

# 检查回收站大小
rec = r'C:/$RECYCLE.BIN'
try:
    sz = sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(rec) for f in fs)
    print(f"\n回收站当前占用: {sz/1024/1024:.1f} MB")
except OSError as e:
    print(f"\n回收站读取失败: {e}")
