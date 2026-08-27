# -*- coding: utf-8 -*-
"""列出可能相关的运行进程 + 检查目录内是否有文件被锁。只读。"""
import os, sys, subprocess
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

# 用 tasklist 查进程
try:
    out = subprocess.run(['tasklist', '/FO', 'CSV'], capture_output=True, text=True, timeout=30).stdout
    for line in out.splitlines():
        low = line.lower()
        for kw in ['chrome', 'node', 'npm', 'code', 'wechat', 'workbuddy', 'doubao', 'steam', 'pnpm', 'battle', 'nvidia']:
            if kw in low:
                print(line.strip())
                break
except Exception as e:
    print(f"tasklist失败: {e}")

print()
print("="*60)
# 检查 Temp 目录内文件能否打开（抽样）
temp = r'C:/Users/张谦/AppData/Local/Temp'
try:
    files = [os.path.join(temp, f) for f in os.listdir(temp) if os.path.isfile(os.path.join(temp, f))]
    print(f"Temp 文件数: {len(files)}")
    locked = 0
    for f in files[:200]:
        try:
            with open(f, 'rb'):
                pass
        except (OSError, PermissionError):
            locked += 1
    print(f"抽样200个文件中被锁定: {locked}")
except Exception as e:
    print(f"Temp检查失败: {e}")
