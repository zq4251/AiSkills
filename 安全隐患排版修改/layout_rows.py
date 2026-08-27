#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患排版 · 固定行高（实现「一页三项」）
对每张表：表头行固定 0.7cm（宋体/小三/居中，由 layout_header.py 设置）；数据行固定 5.2cm（exact）。
配合 6x5cm 图片 + 横向A4(可用高19.83cm) + 压缩后标题块(~1.3cm, 段后距归零)：
   标题(1.3) + 表头(0.7) + 3×5.2 ≈ 17.6cm < 19.83 → 严格3数据行/页（含每栋楼首页，余量≈2.2cm，抗撑开）。
第4行因超界自动换页，确保不出现4行挤一页。
仅设置 trHeight 属性，不触碰图片列与文本，对内容零侵入。
"""
import argparse
import os
import re
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

DATA_H = 5.2 * 567   # cm -> twips
HDR_H = 0.7 * 567


def set_tr_height(row, h_twips, rule='exact'):
    trPr = row._tr.get_or_add_trPr()
    trH = trPr.find(qn('w:trH'))
    if trH is None:
        trH = OxmlElement('w:trH')
        trPr.append(trH)
    trH.set(qn('w:val'), str(int(h_twips)))
    trH.set(qn('w:hRule'), rule)


def set_keep_next(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    if pPr.find(qn('w:keepNext')) is None:
        pPr.append(OxmlElement('w:keepNext'))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--out', '-o', default=None)
    args = ap.parse_args()
    src = os.path.abspath(args.docx)
    doc = Document(src)

    # 所有表均为隐患表，统一处理
    for tbl in doc.tables:
        if len(tbl.rows) == 0:
            continue
        set_tr_height(tbl.rows[0], HDR_H, 'exact')
        for ri in range(1, len(tbl.rows)):
            set_tr_height(tbl.rows[ri], DATA_H, 'exact')

    # 楼栋标题段落 keepNext，与所属表同页
    for p in doc.paragraphs:
        if p.text.strip().startswith('楼栋'):
            set_keep_next(p)

    out = args.out or src
    doc.save(out)
    print(f'[layout_rows] 已设置固定行高：表头0.7cm / 数据行5.2cm -> {out}')
    print('[layout_rows] 理论每页数据行数≈3（横向A4可用高19.83cm，第4行自动换页）')


if __name__ == '__main__':
    main()
