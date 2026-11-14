#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
wiztree_analyze.py -- WizTree CSV 全量解析器（只读）

用途：把 WizTree 导出的 CSV（通常 100MB+ / 数十万行）转成可直接决策的分层报告，
      精度远高于目录遍历，且能一次性拿到全盘快照。

用法：
    python wiztree_analyze.py <csv> [--out 报告.txt] [--depth 3] [--top 40]
                              [--drill "C:\\Users\\xxx\\AppData\\Local"] ...

已内建的三个坑（勿改）：
  1. 目录行路径**带尾反斜杠**；比较子项前必须 rstrip(SEP)，否则一级子项全被过滤掉。
  2. 目录判定不能用"文件夹数列"，用"下一行路径以 当前路径+SEP 开头"（CSV 为深度优先序）。
  3. CSV 字段可能含逗号，必须用 csv 模块，且 csv.field_size_limit 要放大。
"""
import argparse
import collections
import csv
import os
import sys

SEP = chr(92)  # 反斜杠，避免转义地狱
csv.field_size_limit(10 ** 9)

# 清理类别归集规则：(名称, 判断函数)
CATEGORIES = [
    ("休眠文件 hiberfil.sys", lambda p: p.lower().endswith(SEP + "hiberfil.sys")),
    ("分页/交换 pagefile+swapfile", lambda p: p.lower() in ("c:" + SEP + "pagefile.sys", "c:" + SEP + "swapfile.sys")),
    ("Windows.old 旧系统", lambda p: p.lower().startswith("c:" + SEP + "windows.old")),
    ("WinSxS 组件存储", lambda p: p.lower().startswith("c:" + SEP + "windows" + SEP + "winsxs")),
    ("DriverStore 驱动库", lambda p: (SEP + "driverstore" + SEP) in p.lower()),
    ("Windows 更新缓存", lambda p: (SEP + "softwaredistribution") in p.lower()),
    ("Windows\\Temp", lambda p: p.lower().startswith("c:" + SEP + "windows" + SEP + "temp")),
    ("用户 Temp", lambda p: (SEP + "appdata" + SEP + "local" + SEP + "temp" + SEP) in p.lower()),
    ("回收站 $Recycle.Bin", lambda p: (SEP + "$recycle.bin" + SEP) in p.lower()),
    ("传递优化 DeliveryOptimization", lambda p: (SEP + "deliveryoptimization") in p.lower()),
    ("错误报告 / 转储", lambda p: ("crashdumps" in p.lower()) or p.lower().endswith(".dmp")),
    ("Prefetch", lambda p: (SEP + "prefetch" + SEP) in p.lower()),
    ("Windows Installer MSI 缓存", lambda p: p.lower().startswith("c:" + SEP + "windows" + SEP + "installer")),
    ("商店应用 WindowsApps", lambda p: (SEP + "program files" + SEP + "windowsapps" + SEP) in p.lower()),
    ("应用缓存 Cache 类", lambda p: (SEP + "cache" + SEP) in p.lower() or "\\code cache\\" in p.lower() or "\\gpucache\\" in p.lower()),
    ("npm 缓存", lambda p: (SEP + "npm-cache" + SEP) in p.lower() or (SEP + "_cacache" + SEP) in p.lower()),
    ("pip 缓存", lambda p: (SEP + "pip" + SEP + "cache" + SEP) in p.lower()),
    ("node_modules", lambda p: (SEP + "node_modules" + SEP) in p.lower()),
    (".git 仓库", lambda p: (SEP + ".git" + SEP) in p.lower()),
    ("Python site-packages", lambda p: (SEP + "site-packages" + SEP) in p.lower()),
    ("暴雪 Battle.net Overlay", lambda p: (SEP + "battle.net" + SEP + "overlay" + SEP) in p.lower()),
    ("NVIDIA 驱动包缓存 ota-artifacts", lambda p: "ota-artifacts" in p.lower()),
    ("微信 xwechat", lambda p: "xwechat" in p.lower()),
    ("微信读书 weread", lambda p: "weread" in p.lower()),
    ("Logs 日志目录", lambda p: (SEP + "log" + SEP) in p.lower() or (SEP + "logs" + SEP) in p.lower()),
]

CLEAN_KEYWORDS = ["temp", "tmp", "cache", "caches", "log", "logs", "crash", "dump",
                  "backup", "bak", "old", "installer", "download", "package",
                  "shadercache", "gpu_cache", "cache2", "artifacts"]


def gb(n):
    return n / 1024 ** 3


def mb(n):
    return n / 1024 ** 2


def load(path):
    """解析 CSV。

    坑（2026-11-08 实测）：WizTree 不同版本的列顺序会变——
      旧版: ...LASTACCESSDATE,CREATEDDATE,DRIVECAPACITY,FREESPACE,USEDSPACE
      新版: ...LASTACCESSDATE,CREATEDDATE,FOLDERSIZE,FOLDERALLOCATED,DRIVECAPACITY,...
    因此**必须按表头名定位**盘级字段，不能写死下标。
    """
    rows = []
    meta = {}
    header = []
    with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
        reader = csv.reader(f)
        next(reader, None)  # 首行是 WizTree 版权声明
        header = next(reader, None) or []
        idx = {}
        for key in ("DRIVECAPACITY", "FREESPACE", "USEDSPACE"):
            try:
                idx[key] = [h.strip().upper() for h in header].index(key)
            except ValueError:
                pass
        for line in reader:
            if len(line) < 7:
                continue
            try:
                size = int(line[1])
            except (ValueError, IndexError):
                continue
            rows.append((line[0], size, line[3], line[5], line[6]))
            if not meta and idx:
                try:
                    meta = {k: int(line[i]) for k, i in idx.items() if i < len(line)}
                except (ValueError, IndexError):
                    pass
    return rows, meta, header


def build_dirset(rows):
    dirs = set()
    for i in range(len(rows) - 1):
        cur = rows[i][0]
        nxt = rows[i + 1][0]
        if nxt.startswith(cur.rstrip(SEP) + SEP):
            dirs.add(cur.rstrip(SEP))
    return dirs


def children(rows, dirset, prefix, depth=1, limit=30, min_mb=30):
    """列出 prefix 下第 depth 层的直接子项（含目录与文件）。"""
    base = prefix.rstrip(SEP)
    out = collections.OrderedDict()
    for p, s, m, _fl, _fd in rows:
        if not p.startswith(base + SEP):
            continue
        segs = p[len(base) + 1:].rstrip(SEP).split(SEP)
        if len(segs) != depth:
            continue
        if not [s for s in segs if s]:  # 跳过 prefix 目录自身（空段）
            continue
        key = SEP.join(segs)
        if key in out:
            continue
        is_dir = (base + SEP + key) in dirset
        out[key] = (s, m, is_dir)
    result = [(k, v[0], v[1], v[2]) for k, v in out.items() if v[0] >= min_mb * 1024 ** 2]
    result.sort(key=lambda x: -x[1])
    return result[:limit]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("csv")
    ap.add_argument("--out", default=None)
    ap.add_argument("--depth", type=int, default=3, help="显示到第几层目录（相对盘根）")
    ap.add_argument("--top", type=int, default=40)
    ap.add_argument("--drill", action="append", default=[], help="指定目录做单层拆解，可重复")
    ap.add_argument("--min-mb", type=int, default=30)
    args = ap.parse_args()

    if not os.path.exists(args.csv):
        sys.exit("找不到 CSV: " + args.csv)

    rows, meta, _header = load(args.csv)
    dirset = build_dirset(rows)
    lines = []

    def w(s=""):
        lines.append(s)

    w("=" * 78)
    w("【0】磁盘总量")
    w("=" * 78)
    if meta and "DRIVECAPACITY" in meta:
        cap = meta.get("DRIVECAPACITY", 0)
        free = meta.get("FREESPACE", 0)
        used = meta.get("USEDSPACE", 0)
        w("总容量   : {:,} 字节 = {:.2f} GB".format(cap, gb(cap)))
        w("可用     : {:,} 字节 = {:.2f} GB".format(free, gb(free)))
        w("已用     : {:,} 字节 = {:.2f} GB".format(used, gb(used)))
        if cap:
            w("使用率   : {:.1f}%".format(used / cap * 100))
        if free < 1024 ** 3:
            w("!! 可用低于 1 GB，Windows 更新/虚拟内存可能失败，属系统级告急。")
        elif free < 10 * 1024 ** 3:
            w("!! 可用低于 10 GB，接近告急线。")
    else:
        w("（CSV 未包含盘级元数据列，或表头名不匹配）")
    w("解析行数 : {:,}    识别目录 : {:,}".format(len(rows), len(dirset)))
    w()

    # 一级目录
    w("=" * 78)
    w("【1】盘根一级目录")
    w("=" * 78)
    root = rows[0][0].rstrip(SEP) if rows else "C:"
    lvl1 = [r for r in rows if r[0].rstrip(SEP) in dirset
            and r[0].rstrip(SEP)[len(root) + 1:].count(SEP) == 0
            and r[0].rstrip(SEP) != root]
    lvl1.sort(key=lambda x: -x[1])
    for p, s, m, _f, _d in lvl1:
        w("  %-52s %9.2f GB   %s" % (p, gb(s), m))
    w()

    # 分层 TOP
    for d in range(2, args.depth + 1):
        w("=" * 78)
        w("【2】第 %d 层目录 TOP %d" % (d, args.top))
        w("=" * 78)
        cand = [r for r in rows if r[0].rstrip(SEP) in dirset
                and r[0].rstrip(SEP)[len(root) + 1:].count(SEP) == d - 1]
        cand.sort(key=lambda x: -x[1])
        for p, s, m, _f, _d in cand[:args.top]:
            w("  %-62s %9.2f GB   %s" % (p, gb(s), m))
        w()

    # 大文件
    files = [r for r in rows if r[0].rstrip(SEP) not in dirset]
    files.sort(key=lambda x: -x[1])
    w("=" * 78)
    w("【3】单个文件 TOP %d" % min(args.top, 60))
    w("=" * 78)
    for p, s, m, _f, _d in files[:min(args.top, 60)]:
        w("  %-70s %9.2f GB  %s" % (p, gb(s), m))
    w()

    # 类别归集
    w("=" * 78)
    w("【4】清理类别归集（仅统计文件行，无目录重复计数）")
    w("=" * 78)
    cat = []
    for name, pred in CATEGORIES:
        tot = 0
        cnt = 0
        for p, s, _m, _f, _d in files:
            try:
                if pred(p):
                    tot += s
                    cnt += 1
            except Exception:
                pass
        if tot > 0:
            cat.append((name, tot, cnt))
    cat.sort(key=lambda x: -x[1])
    for name, tot, cnt in cat:
        w("  %-40s %9.2f GB  (%d 个文件)" % (name, gb(tot), cnt))
    w()

    # 清理关键词命中目录
    w("=" * 78)
    w("【5】名称命中清理关键词且 >= %d MB 的目录（第 1-5 层）" % args.min_mb)
    w("=" * 78)
    hits = []
    for p, s, m, _f, _d in rows:
        if p.rstrip(SEP) not in dirset:
            continue
        low = p.lower().rstrip(SEP)
        base = low.split(SEP)[-1]
        if any(base == k or base.startswith(k) for k in CLEAN_KEYWORDS) and s >= args.min_mb * 1024 ** 2:
            hits.append((p, s, m))
    hits.sort(key=lambda x: -x[1])
    for p, s, m in hits[:args.top]:
        w("  %-72s %8.2f GB  %s" % (p, gb(s), m))
    w()

    # 定向拆解
    for target in args.drill:
        # 兼容正斜杠输入（Git Bash / 复制路径时常见）
        target = target.replace("/", SEP).rstrip(SEP)
        w("=" * 78)
        w("【6】单层拆解：%s" % target)
        w("=" * 78)
        sub = children(rows, dirset, target, depth=1, limit=args.top, min_mb=args.min_mb)
        if not sub:
            w("  （无 >= %d MB 的子项，或路径不在快照内）" % args.min_mb)
        for k, s, m, is_dir in sub:
            w("  %-56s %8.2f GB  %s%s" % (k[:56], gb(s), m, "" if is_dir else "  [文件]"))
        w()

    text = "\n".join(lines)
    print(text)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
        print("\n[OK] 报告已写出: " + args.out)


if __name__ == "__main__":
    main()
