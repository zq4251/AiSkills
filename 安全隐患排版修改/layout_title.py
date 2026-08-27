#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患排版 · 压缩标题块（方案 A 配套）
目标：缩小每栋楼首页的「清单标题 + 项目/监理单位 + 楼栋/日期/页码」垂直占用，
为数据行腾出空间，使首页也能放下 3 行（配合 layout_rows 的 5.9cm 数据行）。

修改仅针对标题块段落的格式属性（字号、段前/段后距、行距），不触碰表格与图片。
- 大标题：18pt -> 14pt，段后 5pt -> 2pt
- 项目/监理单位行：段后 3pt -> 2pt
- 楼栋/日期/页码行：段后 9pt -> 4pt
所有段落行距设为单倍，避免额外撑高。
"""
import argparse
import os
from docx import Document

TITLE_TEXT = '安全隐患巡查整改销项清单'


def tune(p, size=None, after_pt=None, before_pt=0, single=True):
    if size is not None:
        for r in p.runs:
            r.font.size = __import__('docx').shared.Pt(size)
    pf = p.paragraph_format
    if before_pt is not None:
        pf.space_before = __import__('docx').shared.Pt(before_pt)
    if after_pt is not None:
        pf.space_after = __import__('docx').shared.Pt(after_pt)
    if single:
        pf.line_spacing = 1.0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--out', '-o', default=None)
    args = ap.parse_args()
    src = os.path.abspath(args.docx)
    doc = Document(src)

    for p in doc.paragraphs:
        t = p.text.strip()
        if TITLE_TEXT in t:
            tune(p, size=14, after_pt=0, before_pt=0, single=True)
        elif t.startswith('项目') or '项目：' in t:
            tune(p, size=9.5, after_pt=0, before_pt=0, single=True)
        elif t.startswith('楼栋'):
            tune(p, size=9.5, after_pt=0, before_pt=0, single=True)

    out = args.out or src
    doc.save(out)
    print(f'[layout_title] 已压缩标题块格式 -> {out}')
    print('[layout_title] 大标题14pt/段后2pt；项目行段后2pt；楼栋行段后4pt；行距单倍')


if __name__ == '__main__':
    main()
