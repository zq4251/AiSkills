# -*- coding: utf-8 -*-
"""分析 npm-cache / pnpm-cache 锁定原因。只读。"""
import os, sys, subprocess
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

# 1. 查 node 相关进程（用 wmic/tasklist 编码兼容）
try:
    out = subprocess.run(['tasklist', '/FO', 'CSV'], capture_output=True, timeout=30)
    text = out.stdout.decode('gbk', errors='replace')
    for line in text.splitlines():
        low = line.lower()
        if any(k in low for k in ['node', 'npm', 'pnpm', 'bun', 'deno', 'code', 'chrome', 'workbuddy', 'doubao']):
            print(f"进程: {line.strip()}")
except Exception as e:
    print(f"tasklist失败: {e}")

print()
# 2. npm-cache 结构
npm = r'C:/Users/张谦/AppData/Local/npm-cache'
print("npm-cache 顶层结构:")
for e in os.scandir(npm):
    try:
        if e.is_dir(follow_symlinks=False):
            sz = sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(e.path) for f in fs)
            print(f"  [dir] {e.name}: {sz/1024/1024:.1f} MB")
        else:
            print(f"  [file] {e.name}: {os.path.getsize(e.path)/1024/1024:.1f} MB")
    except OSError as ex:
        print(f"  [err] {e.name}: {ex}")

# 3. pnpm-cache 结构
print()
pnpm = r'C:/Users/张谦/AppData/Local/pnpm-cache'
print("pnpm-cache 顶层结构:")
for e in os.scandir(pnpm):
    try:
        if e.is_dir(follow_symlinks=False):
            sz = sum(os.path.getsize(os.path.join(r,f)) for r,_,fs in os.walk(e.path) for f in fs)
            print(f"  [dir] {e.name}: {sz/1024/1024:.1f} MB")
        else:
            print(f"  [file] {e.name}: {os.path.getsize(e.path)/1024/1024:.1f} MB")
    except OSError as ex:
        print(f"  [err] {e.name}: {ex}")
