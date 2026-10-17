#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""扫描当日目录隐患图片候选，输出候选清单 JSON 供 AI 生成待填条目。

约定（用户 2026-08-10 拍板，V8 改造点 C；2026-10-09 去读图修订）:
  - 非水印图：文件名改为隐患描述，如「3号楼五层电缆拖地.jpg」→ 文件名即隐患描述
  - 无描述图（微信系统名/纯楼栋楼层）：**标【待填】供人工补描述，不读图**
    （禁读图唯一真源 = 监理日志日常流水线/§0启动契约.md 判例表 C-23；原 OCR/多模态路径已删除）
  - 整改后照片：文件名带 _闭合 / _闭环 后缀 → 与隐患图配对，不生成新条目

本脚本只做确定性的文件扫描与文件名解析；语义生成（三段式条目）由 AI 按文件名文本完成。

用法:
  import_images.py <当日目录> [--out candidates.json] [--recursive]

退出码:
  0  无候选图片（正常结束，目录不存在也按 0 处理并提示）
  1  有候选图片（candidates 非空）
"""

import argparse
import json
import os
import re
import sys

IMAGE_EXTS = (".jpg", ".jpeg", ".png", ".bmp", ".webp")
AFTER_SUFFIX_RE = re.compile(r"[_＿\-－]?(后|整改后|after|done)\s*$", re.IGNORECASE)

# 楼栋关键词 → 归一化名称（与清单实际表格对齐，2026-08-09 实测 8 表：
# 3号楼/5号楼/8-1~8-4号楼/运动场/地下室；8-5、6号体育馆 留作备选关键词）
BLDG_PATTERNS = [
    (re.compile(r"3号[楼栋]|3#楼|三号楼|3JXL"), "3号楼"),
    (re.compile(r"5号[楼栋]|5#楼|五号楼|5ZHL"), "5号楼"),
    (re.compile(r"8[--－—\-]?1号[楼栋]|8-1号楼|8-1"), "8-1号楼"),
    (re.compile(r"8[--－—\-]?2号[楼栋]|8-2号楼|8-2"), "8-2号楼"),
    (re.compile(r"8[--－—\-]?3号[楼栋]|8-3号楼|8-3"), "8-3号楼"),
    (re.compile(r"8[--－—\-]?4号[楼栋]|8-4号楼|8-4"), "8-4号楼"),
    (re.compile(r"8[--－—\-]?5号[楼栋]|8-5号楼|8-5"), "8-5号楼"),
    (re.compile(r"6号[楼栋]|体育馆|6TYG"), "6号体育馆"),
    (re.compile(r"运动场|操场|YD"), "运动场"),
    (re.compile(r"9号[楼栋]|地下室|DXS"), "地下室"),
]

# 楼层关键词 → 归一化中文
FLOOR_MAP = [
    (re.compile(r"地下室"), "地下室"),
    (re.compile(r"夹层"), "夹层"),
    (re.compile(r"顶层|屋面|屋面层"), "屋面"),
    (re.compile(r"一层|1层|1F|F1"), "一层"),
    (re.compile(r"二层|2层|2F|F2"), "二层"),
    (re.compile(r"三层|3层|3F|F3"), "三层"),
    (re.compile(r"四层|4层|4F|F4"), "四层"),
    (re.compile(r"五层|5层|5F|F5"), "五层"),
    (re.compile(r"六层|6层|6F|F6"), "六层"),
    (re.compile(r"七层|7层|7F|F7"), "七层"),
    (re.compile(r"八层|8层|8F|F8"), "八层"),
    (re.compile(r"九层|9层|9F|F9"), "九层"),
    (re.compile(r"十层|10层|10F|F10"), "十层"),
]

# 文件名中的占位系统词（识别为无描述 → 水印图/普通照片）
SYSTEM_TOKEN_RE = re.compile(r"微信图片|mmexport|IMG_|DSC|PXL_|screenshot|Screenshot|图片|image|photo|拍摄|Camera|\d{10,}")


def parse_stem(stem: str):
    """解析文件名主干，返回 dict(building, floor, description, note)。"""
    building = None
    floor = None
    desc = stem
    notes = []

    for pat, name in BLDG_PATTERNS:
        m = pat.search(desc)
        if m:
            building = name
            desc = desc.replace(m.group(0), " ")
            break
    if not building:
        notes.append("文件名未识别楼栋，需人工指定（禁读图）")

    for pat, name in FLOOR_MAP:
        m = pat.search(desc)
        if m:
            floor = name
            desc = desc.replace(m.group(0), " ")
            break
    if not floor:
        notes.append("文件名未识别楼层")

    desc = re.sub(r"\s+", "", desc)
    if not desc or SYSTEM_TOKEN_RE.search(desc):
        notes.append("无有效描述，标【待填】供人工补（禁读图）")
        return {
            "building": building,
            "floor": floor,
            "description": "",
            "is_watermark": True,
            "note": "；".join(notes) if notes else "",
        }
    return {
        "building": building,
        "floor": floor,
        "description": desc,
        "is_watermark": False,
        "note": "；".join(notes) if notes else "",
    }


def scan_images(directory: str, recursive: bool):
    candidates = []
    if not os.path.isdir(directory):
        return candidates
    if recursive:
        for root, _dirs, files in os.walk(directory):
            for fn in sorted(files):
                candidates.extend(_handle(fn, root))
    else:
        for fn in sorted(os.listdir(directory)):
            full = os.path.join(directory, fn)
            if os.path.isfile(full):
                candidates.extend(_handle(fn, directory))
    return candidates


def _handle(fn: str, base: str):
    full = os.path.join(base, fn)
    low = fn.lower()
    if not low.endswith(IMAGE_EXTS):
        return []
    if fn.startswith("~$"):
        return []
    stem = os.path.splitext(fn)[0]
    if AFTER_SUFFIX_RE.search(stem):
        return []  # 整改后照片，配对图不生成条目
    parsed = parse_stem(stem)
    parsed.update({
        "path": os.path.abspath(full),
        "filename": fn,
        "stem": stem,
    })
    return [parsed]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("directory", help="当日目录（或当日目录/隐患图片/）")
    ap.add_argument("--out", default=None, help="候选 JSON 输出路径（默认 stdout 同目录 candidates.json）")
    ap.add_argument("--recursive", action="store_true", help="递归扫描子目录")
    args = ap.parse_args()

    candidates = scan_images(args.directory, args.recursive)
    out = args.out or os.path.join(os.path.abspath(args.directory), "candidates.json")
    payload = {
        "dir": os.path.abspath(args.directory),
        "scanned": len(candidates),
        "candidates": candidates,
    }
    with open(out, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    print(f"[import] 扫描 {os.path.abspath(args.directory)} → {len(candidates)} 张候选隐患图")
    print(f"[import] 输出: {out}")
    for c in candidates:
        tag = "待填" if c["is_watermark"] else "文件名即描述"
        print(f"  [{tag}] {c['filename']} -> 楼栋={c['building'] or '?'} 楼层={c['floor'] or '?'} 描述={c['description'] or '(空)'}")
    if candidates:
        print("[import] 候选清单已生成，等待 AI 按【文件名文本】生成三段式条目；无描述项标【待填】（禁读图）")
    sys.exit(1 if candidates else 0)


if __name__ == "__main__":
    main()
