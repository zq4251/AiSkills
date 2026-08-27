#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
fix_header_dates.py — 安全隐患排版修改 skill · 子能力 9
将销项清单中每个楼栋表头行的「日期：YYYY年M月D日」统一改为目标日期（默认=当前日期）。

设计要点：
- 只动含「日期：」的表头小标题段落（格式：楼栋：X号楼　　　日期：YYYY年M月D日　　　第 N 页 / 共 M 页）。
- 采用 run 级改写：定位日期在 run 序列中的跨度，仅重写首个覆盖 run 为「左串+目标日期+右串」，
  其余落在日期跨度内的 run 清空。字体/字号等格式由首个 run 继承，不被破坏。
- 绝不触碰点号格式的「完成时限：2026.08.03前」等日期（正则只匹配「YYYY年M月D日」中文格式）。
- 目标日期默认取系统当前日期；可用 --date YYYY年M月D日 强制指定。
- 输出：省略时默认 <原名>_日期修正.docx，绝不覆盖原文件；原文件被锁时同样落新文件。

用法：
"$PY" fix_header_dates.py <docx> [输出路径] [--date 2026年8月2日]
"""
import re
import sys
import os
import datetime
from docx import Document

PY = "C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"

# 中文日期格式：2026年8月2日（年/月/日均可 1~2 位）
CN_DATE = re.compile(r"(\d{4}年\d{1,2}月\d{1,2}日)")
# 表头行判定：必须同时含「楼栋：」与「日期：」
HEADER_LINE = re.compile(r"楼栋：.*日期：")

TODAY = datetime.date.today().strftime("%Y年%-m月%-d日") if os.name != "nt" else \
    datetime.date.today().strftime("%Y年%#m月%#d日")  # Windows 用 #m #d 去前导零


def set_date_in_paragraph(p, new_date):
    """run 级将段落内的中文日期改为 new_date，保留首个 run 的格式。返回是否改动及旧值。"""
    full = "".join(r.text for r in p.runs)
    m = CN_DATE.search(full)
    if not m:
        return False, None
    old = m.group(1)
    if old == new_date:
        return False, old  # 已正确，无需改
    start, end = m.start(1), m.end(1)
    pos = 0
    first = None
    for r in p.runs:
        rstart, rend = pos, pos + len(r.text)
        if rend <= start:
            pos = rend
            continue
        if rstart >= end:
            break
        if first is None:
            first = r
            left = r.text[: start - rstart]
            right = r.text[end - rstart:] if rend > end else ""
            r.text = left + new_date + right
        else:
            r.text = ""
        pos = rend
    return True, old


def main():
    args = sys.argv[1:]
    if not args:
        print("用法: fix_header_dates.py <docx> [输出路径] [--date YYYY年M月D日]")
        sys.exit(1)

    src = args[0]
    out = None
    target_date = TODAY
    rest = args[1:]
    i = 0
    while i < len(rest):
        a = rest[i]
        if a == "--date":
            target_date = rest[i + 1]
            i += 2
        elif a.startswith("--date="):
            target_date = a.split("=", 1)[1]
            i += 1
        else:
            if out is None:
                out = a
            i += 1

    if not os.path.exists(src):
        print(f"源文件不存在: {src}")
        sys.exit(1)

    if out is None:
        base, ext = os.path.splitext(src)
        out = base + "_日期修正" + ext

    doc = Document(src)
    changed = []
    for idx, p in enumerate(doc.paragraphs):
        txt = p.text or ""
        if HEADER_LINE.search(txt) and CN_DATE.search(txt):
            did, old = set_date_in_paragraph(p, target_date)
            if did:
                changed.append((idx, old, target_date))

    try:
        doc.save(out)
    except PermissionError:
        base, ext = os.path.splitext(src)
        out2 = base + "_日期修正_锁定" + ext
        doc.save(out2)
        out = out2
        print(f"[警告] 原文件被占用，已输出新文件: {out2}")

    print(f"目标日期: {target_date}")
    print(f"输出文件: {out}")
    print(f"改动表头行数: {len(changed)}")
    for idx, old, new in changed:
        print(f"  [P{idx}] {old} -> {new}")
    if not changed:
        print("（无改动：所有表头日期已等于目标日期，或无可识别表头行）")


if __name__ == "__main__":
    main()
