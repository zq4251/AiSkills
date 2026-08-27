# -*- coding: utf-8 -*-
"""检查Steam进程与目录状态。"""
import os, sys, subprocess
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

try:
    out = subprocess.run(['tasklist', '/FO', 'CSV'], capture_output=True, timeout=30)
    text = out.stdout.decode('gbk', errors='replace')
    for line in text.splitlines():
        if 'steam' in line.lower():
            print(f"进程: {line.strip()}")
except Exception as e:
    print(f"tasklist失败: {e}")

path = r'C:/Users/张谦/AppData/Local/Steam'
if os.path.exists(path):
    try:
        sz = sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(path) for f in fs)
        print(f"Steam目录存在: {sz/1024/1024:.1f} MB")
    except OSError as e:
        print(f"Steam目录读取异常: {e}")
else:
    print("Steam目录不存在")
