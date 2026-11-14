#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
recycle_audit.py -- 清空回收站前的强制安全核查（只读）

背景：WizTree 等扫描器对 $Recycle.Bin 往往统计为 0（无读取权限），
      而本机实测该目录可藏 7 GB+。清空前**必须**先知道里面原始是什么。

原理：回收站每项由一组文件组成——
        $I<id>  元数据（原始路径、原始大小、删除时间）
        $R<id>  实际数据
      解析 $I 即可还原"当初删的是什么、从哪删的、什么时候删的"。

用法：
    python recycle_audit.py [--drive C] [--json 输出.json]

判定规则：
    - 命中 DOC_EXT 的条目 → ⚠️ 需人工确认（可能是用户文档）
    - 其余（AppData 下的缓存/临时/共享内存）→ 可安全清空
"""
import argparse
import collections
import datetime
import glob
import json
import os
import struct
import sys

SEP = chr(92)

DOC_EXT = (".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".pdf",
           ".dwg", ".dxf", ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff",
           ".zip", ".rar", ".7z", ".txt", ".md", ".csv", ".mp4", ".mov",
           ".psd", ".ai", ".cdr", ".wps", ".et", ".dps")

# 明确可安全清空的来源目录特征（缓存/临时/共享内存）
SAFE_HINTS = ("\\appdata\\local\\temp", "\\appdata\\roaming\\battle.net\\overlay",
              "\\crashdumps", "\\$recycle.bin", "\\appdata\\local\\microsoft\\windows\\inetcache",
              "\\cache", "\\caches", "\\log", "\\logs")


def gb(n):
    return n / 1024 ** 3


def mb(n):
    return n / 1024 ** 2


def parse_i(path):
    """解析单个 $I 元数据文件（支持 v1/v2 格式）。"""
    try:
        with open(path, "rb") as f:
            data = f.read()
        if len(data) < 24:
            return None
        ver, size, ts = struct.unpack("<QQQ", data[0:24])
        if ver == 2:
            plen = struct.unpack("<I", data[24:28])[0]
            raw = data[28:28 + plen * 2]
        else:  # v1：路径为固定 MAX_PATH 宽字符
            raw = data[24:]
        name = raw.decode("utf-16-le", errors="replace").split("\x00")[0]
        name = name.rstrip("\x00")
        try:
            dt = (datetime.datetime(1601, 1, 1) +
                  datetime.timedelta(microseconds=ts // 10)) if ts else None
        except (ValueError, OverflowError):
            dt = None
        if not name:
            return None
        return name, size, dt
    except Exception:
        return None


def bucket(name):
    """按原始路径前 4 段归集，例如 C:\\Users\\x\\AppData\\Local\\ """
    low = name.lower()
    parts = low.split(SEP)
    if len(parts) >= 4:
        return SEP.join(parts[:4]) + SEP
    return SEP.join(parts[:-1]) + SEP if len(parts) > 1 else low


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--drive", default="C")
    ap.add_argument("--json", default=None)
    args = ap.parse_args()

    root = os.path.join(args.drive + ":" + SEP, "$Recycle.Bin")
    if not os.path.isdir(root):
        sys.exit("回收站目录不存在: " + root)

    items = []
    sid_dirs = [d for d in glob.glob(os.path.join(root, "S-1-5-*")) if os.path.isdir(d)]
    for sd in sid_dirs:
        for p in glob.glob(os.path.join(sd, "$I*")):
            r = parse_i(p)
            if r:
                items.append(r + (os.path.basename(sd),))

    if not items:
        print("回收站为空或无可解析的 $I 元数据。")
        print("（若确有内容，可能是权限不足：需以该用户身份或管理员运行）")
        return

    total = sum(s for _, s, _, _ in items)
    print("=" * 78)
    print("回收站核查报告  --  盘符 %s:" % args.drive)
    print("=" * 78)
    print("可解析条目 : %d" % len(items))
    print("原始总大小 : %.2f GB" % gb(total))
    print()

    agg = collections.defaultdict(lambda: [0, 0])
    for name, size, _dt, _sid in items:
        agg[bucket(name)][0] += size
        agg[bucket(name)][1] += 1

    print("--- 按原始目录归集（TOP 20）---")
    for b, (s, c) in sorted(agg.items(), key=lambda x: -x[1][0])[:20]:
        print("  %-58s %9.2f GB  (%d 项)" % (b[:58], gb(s), c))
    print()

    print("--- 单项 TOP 12 ---")
    for name, size, dt, _sid in sorted(items, key=lambda x: -x[1])[:12]:
        d = dt.strftime("%Y-%m-%d %H:%M") if dt else "?"
        print("  %8.1f MB  %s  %s" % (mb(size), d, name[:92]))
    print()

    docs = [x for x in items if x[0].lower().endswith(DOC_EXT)]
    print("=" * 78)
    print("!! 安全闸门：疑似用户文档（扩展名命中）")
    print("=" * 78)
    if not docs:
        print("  未发现文档类文件 → 可判定为纯缓存，清空风险低。")
    else:
        print("  条目数 %d，合计 %.2f GB —— 清空前必须逐条确认：" % (len(docs), gb(sum(s for _, s, _, _ in docs))))
        for name, size, dt, _sid in sorted(docs, key=lambda x: -x[1])[:30]:
            d = dt.strftime("%Y-%m-%d") if dt else "?"
            print("    %8.2f MB  %s  %s" % (mb(size), d, name[:92]))
    print()

    non_cache = [x for x in items
                 if not any(h in x[0].lower() for h in SAFE_HINTS)
                 and not x[0].lower().endswith(DOC_EXT)]
    print("--- 非缓存特征条目（建议人工扫一眼，TOP 10）---")
    for name, size, dt, _sid in sorted(non_cache, key=lambda x: -x[1])[:10]:
        d = dt.strftime("%Y-%m-%d") if dt else "?"
        print("  %8.1f MB  %s  %s" % (mb(size), d, name[:92]))
    print()

    if args.json:
        payload = {
            "drive": args.drive,
            "count": len(items),
            "total_bytes": total,
            "doc_hits": len(docs),
            "by_bucket": {k: {"bytes": v[0], "count": v[1]} for k, v in agg.items()},
            "items": [
                {"path": n, "bytes": s, "deleted": d.isoformat() if d else None}
                for n, s, d, _ in items
            ],
        }
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        print("[OK] JSON 明细已写出: " + args.json)


if __name__ == "__main__":
    main()
