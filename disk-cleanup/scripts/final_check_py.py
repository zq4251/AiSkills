# -*- coding: utf-8 -*-
"""最终复核：C盘空间 + 各目标最终状态。只读。"""
import ctypes, os, sys
sys.stdout.reconfigure(encoding='utf-8', errors='replace')

def human(n):
    for u in ['B','KB','MB','GB']:
        if n < 1024: return f"{n:.1f} {u}"
        n /= 1024
    return f"{n:.1f} GB"

free = ctypes.c_ulonglong(0); total = ctypes.c_ulonglong(0)
ctypes.windll.kernel32.GetDiskFreeSpaceExW(ctypes.c_wchar_p('C://'), None, ctypes.pointer(total), ctypes.pointer(free))
print(f"C盘: 总{human(total.value)} 已用{human(total.value-free.value)} 可用{human(free.value)}")

targets = [
    (r'C:/Users/张谦/AppData/Local/Temp', '用户TEMP(清空)'),
    (r'C:/Users/张谦/AppData/Local/CrashDumps', 'CrashDumps'),
    (r'C:/Users/张谦/AppData/Local/NVIDIA/DXCache', 'NVIDIA DXCache'),
    (r'C:/Users/张谦/AppData/Local/Google/Chrome/User Data\Default\Cache', 'Chrome缓存'),
    (r'C:/Users/张谦/AppData/Local/@genieworkbuddy-desktop-updater', 'WorkBuddy更新器'),
    (r'C:/Users/张谦/AppData/Local/@codebufffreebuff-desktop-updater', 'CodeBuff更新器'),
    (r'C:/Users/张谦/AppData/Local/vxe-drive-updater', '微盘更新器'),
    (r'C:/Users/张谦/AppData/Local/Steam', 'Steam缓存'),
    (r'C:/Users/张谦/AppData/Local/npm-cache', 'npm-cache'),
    (r'C:/Users/张谦/AppData/Local/pnpm-cache', 'pnpm-cache'),
    (r'C:/Users/张谦/AppData/Local/Doubao', '豆包(进程占用待清)'),
]
print()
print("目标状态复核:")
for p, label in targets:
    if not os.path.exists(p):
        print(f"  [已删除] {label}")
        continue
    sz = 0
    try:
        for r,_,fs in os.walk(p):
            for f in fs:
                try: sz += os.path.getsize(os.path.join(r,f))
                except OSError: pass
    except OSError:
        pass
    print(f"  [残留] {label}: {human(sz)}")
