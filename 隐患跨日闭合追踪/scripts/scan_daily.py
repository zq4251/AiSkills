#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""扫描多日《安全隐患巡查整改销项清单》docx，输出逐条原始记录 JSON。

用法：
    python scan_daily.py <目录> --from 8 --to 18 [--basename "安全隐患巡查整改销项清单09.{d:02d}.docx"] [--out scan.json]

输出每条：{day, table, row, seq, part, content, fix_req, hazard_img, fix_img}
  - hazard_img = 「隐患图片」列(w:drawing 计数)
  - fix_img    = 「整改后照片」列(w:drawing 计数)，>0 表示该行当日已销项
依赖：python-docx
"""
import argparse
import json
import os
import re
import sys

try:
    from docx import Document
    from docx.oxml.ns import qn
except ImportError:
    sys.exit("缺少 python-docx，请先安装：pip install python-docx")

DEFAULT_BASENAME = "安全隐患巡查整改销项清单09.{d:02d}.docx"


def clean(t):
    t = re.sub(r"\s+", "", t or "")
    return re.sub(r"^(问题|隐患内容)[:：]", "", t)


def scan_file(path, day):
    doc = Document(path)
    recs = []
    for ti, t in enumerate(doc.tables):
        if ti == 0:
            continue  # table[0] = 表头信息表
        if "隐患部位" not in "".join(c.text for c in t.rows[0].cells):
            continue
        for ri, row in enumerate(t.rows):
            if ri == 0:
                continue
            cells = row.cells

            def cell(i):
                return cells[i] if i < len(cells) else None

            def imgs(i):
                c = cell(i)
                return len(c._tc.findall(".//" + qn("w:drawing"))) if c is not None else 0

            part = re.sub(r"\s+", "", cell(1).text if cell(1) else "")
            content = clean(cell(2).text if cell(2) else "")
            if not content and not part:
                continue
            recs.append(dict(day=day, table=ti, row=ri,
                             seq=(cell(0).text or "").strip() if cell(0) else "",
                             part=part, content=content,
                             fix_req=re.sub(r"\s+", "", cell(4).text if cell(4) else ""),
                             hazard_img=imgs(3), fix_img=imgs(5)))
    return recs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("dir")
    ap.add_argument("--from", dest="d_from", type=int, required=True)
    ap.add_argument("--to", dest="d_to", type=int, required=True)
    ap.add_argument("--basename", default=DEFAULT_BASENAME)
    ap.add_argument("--out", default=None)
    a = ap.parse_args()

    recs, found = [], []
    for d in range(a.d_from, a.d_to + 1):
        p = os.path.join(a.dir, a.basename.format(d=d))
        if not os.path.exists(p):
            print(f"  [跳过] 09.{d:02d} 无文件: {os.path.basename(p)}")
            continue
        got = scan_file(p, d)
        recs.extend(got)
        found.append((d, len(got)))
        print(f"  09.{d:02d}: {len(got)} 条")
    if not recs:
        sys.exit("未扫描到任何明细行，请检查 --basename 与日期区间")

    out = a.out or os.path.join(os.path.dirname(os.path.abspath(a.dir)), "scan_销项清单.json")
    json.dump(recs, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"\n共 {len(recs)} 条（{len(found)} 日）-> {out}")


if __name__ == "__main__":
    main()
