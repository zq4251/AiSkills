#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患排版 · 表头格式固化（2026-08-01 新增）
对每张表的表头行（row0）：
  - 字体：宋体（ascii + eastAsia 均设）
  - 字号：小三 = 15pt
  - 单元格对齐：水平居中 + 垂直居中
  - 行高固定 0.7cm（exact，容纳 15pt 字不被裁切）
仅改表头行，不碰数据行与图片列。配合 layout_rows（数据行5.2cm）使用。
"""
import argparse
import os
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL

HDR_H = 0.7 * 567   # cm -> twips
FONT = '宋体'
SIZE = 15           # 小三


def set_run_font(run):
    run.font.name = FONT
    run.font.size = Pt(SIZE)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:ascii'), FONT)
    rFonts.set(qn('w:hAnsi'), FONT)
    rFonts.set(qn('w:eastAsia'), FONT)


def set_tr_height(row, h_twips, rule='exact'):
    trPr = row._tr.get_or_add_trPr()
    trH = trPr.find(qn('w:trH'))
    if trH is None:
        trH = OxmlElement('w:trH')
        trPr.append(trH)
    trH.set(qn('w:val'), str(int(h_twips)))
    trH.set(qn('w:hRule'), rule)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--out', '-o', default=None)
    args = ap.parse_args()
    src = os.path.abspath(args.docx)
    doc = Document(src)

    for tbl in doc.tables:
        if len(tbl.rows) == 0:
            continue
        hdr = tbl.rows[0]
        # 行高
        set_tr_height(hdr, HDR_H, 'exact')
        # 垂直居中
        hdr.height = None  # 由 trH 控制
        for cell in hdr.cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if not p.runs:
                    p.add_run('')
                for r in p.runs:
                    set_run_font(r)

    out = args.out or src
    doc.save(out)
    print(f'[layout_header] 已设置表头：宋体/小三(15pt)/水平垂直居中/行高0.7cm -> {out}')


if __name__ == '__main__':
    main()
