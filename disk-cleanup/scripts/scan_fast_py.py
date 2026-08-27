# -*- coding: utf-8 -*-
"""快速扫描已知缓存/临时目录体积。只读。"""
import os, sys, ctypes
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

def file_size(path):
    try:
        return os.path.getsize(path)
    except OSError:
        return 0

def human(n):
    for u in ['B','KB','MB','GB','TB']:
        if n < 1024: return f"{n:.1f} {u}"
        n /= 1024
    return f"{n:.1f} PB"

targets = [
    ("P0 临时文件 - 用户TEMP", os.environ.get('TEMP', r'C:/Users/张谦/AppData/Local/Temp')),
    ("P0 临时文件 - Windows Temp", r'C:/Windows/Temp'),
    ("P0 崩溃转储 - CrashDumps", os.path.join(os.environ.get('LOCALAPPDATA', r'C:/Users/张谦/AppData/Local'), 'CrashDumps')),
    ("P0 回收站 - $RECYCLE.BIN", r'C:/$RECYCLE.BIN'),
    ("P1 NVIDIA DXCache", os.path.join(os.environ.get('LOCALAPPDATA', r'C:/Users/张谦/AppData/Local'), 'NVIDIA', 'DXCache')),
    ("P1 NVIDIA GLCache", os.path.join(os.environ.get('LOCALAPPDATA', r'C:/Users/张谦/AppData/Local'), 'NVIDIA', 'GLCache')),
    ("P1 Chrome缓存", os.path.join(os.environ.get('LOCALAPPDATA', r'C:/Users/张谦/AppData/Local'), 'Google', 'Chrome', 'User Data', 'Default', 'Cache')),
    ("P1 Edge缓存", os.path.join(os.environ.get('LOCALAPPDATA', r'C:/Users/张谦/AppData/Local'), 'Microsoft', 'Edge', 'User Data', 'Default', 'Cache')),
    ("P0 Windows更新缓存", r'C:/Windows/SoftwareDistribution/Download'),
    ("P1 缩略图缓存", os.path.join(os.environ.get('LOCALAPPDATA', r'C:/Users/张谦/AppData/Local'), 'Microsoft', 'Windows', 'Explorer')),
]

print("快速扫描：已知临时/缓存目录（只读）")
print("="*70)
for label, path in targets:
    sz = dir_size(path)
    print(f"{human(sz):>12}  {label:<28} {path}")

# 大文件：pagefile/hiberfil
print()
print("系统大文件:")
for f in [r'C:/pagefile.sys', r'C:/hiberfil.sys', r'C:/swapfile.sys']:
    sz = file_size(f)
    print(f"{human(sz):>12}  {os.path.basename(f)}  {f}")

# 用户目录下的大文件夹（AppData 之外的常见大头）
print()
print("用户目录常见大头（只读）:")
user = r'C:/Users/张谦'
subdirs = ['Downloads', 'Desktop', 'Documents', 'AppData\\Local\\WeChat', 'AppData\\Local\\Tencent', 'AppData\\Roaming\\WeChat', 'AppData\\Roaming\\Tencent', 'AppData\\Local\\微信', 'AppData\\Local\\Pip', 'AppData\\Local\\pip', 'AppData\\Local\\npm-cache', 'AppData\\Local\\yarn', 'AppData\\Local\\Docker', 'AppData\\Local\\Packages']
for sd in subdirs:
    p = os.path.join(user, sd)
    if os.path.exists(p):
        sz = dir_size(p)
        print(f"{human(sz):>12}  {sd}  {p}")
print("="*70)
