#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""销项清单列宽排版（写操作）。
按权重分配六列宽 + 表宽=合计 + 固定布局(tblLayout=fixed)，
配合 unify_images(6x5cm) 使每行高≈5cm，一页横向 A4 可容纳约 3 个隐患行。

列顺序：序号 / 隐患部位（楼层/作业面） / 隐患内容（问题描述+整改时限）
        / 隐患图片 / 整改要求 / 整改后照片
用法：python layout_cols.py <docx> [输出路径]
改列宽编辑顶部 WEIGHTS_CM。
⚠ 只改表格宽度/列宽属性，绝不触碰单元格内图片与文本。
"""
import sys
import os
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

path = sys.argv[1]
out = sys.argv[2] if len(sys.argv) > 2 else path

# 列宽权重（cm）：序号/部位/内容/隐患图片/整改要求/整改后照片
WEIGHTS_CM = [1.5, 3.0, 5.5, 6.0, 5.5, 6.0]
W = [int(round(c * 567)) for c in WEIGHTS_CM]   # twips (1cm=567)
TOTAL = sum(W)


def set_tcw(cell, w):
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = tcPr.find(qn('w:tcW'))
    if tcW is None:
        tcW = OxmlElement('w:tcW')
        tcPr.append(tcW)
    tcW.set(qn('w:w'), str(w))
    tcW.set(qn('w:type'), 'dxa')


def set_tbl_layout(tbl):
    tblPr = tbl._tbl.tblPr
    layout = tblPr.find(qn('w:tblLayout'))
    if layout is None:
        layout = OxmlElement('w:tblLayout')
        tblPr.append(layout)
    layout.set(qn('w:type'), 'fixed')


def set_tblw(tbl):
    tblPr = tbl._tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.append(tblW)
    tblW.set(qn('w:w'), str(TOTAL))
    tblW.set(qn('w:type'), 'dxa')


def ensure_landscape(doc):
    # 仅置 orient 属性，不交换 w/h，避免 python-docx 方向切换把尺寸弄反
    for sect in doc.sections:
        pgSz = sect._sectPr.find(qn('w:pgSz'))
        if pgSz is None:
            continue
        pgSz.set(qn('w:orient'), 'landscape')


doc = Document(path)
for tbl in doc.tables:
    grid = tbl._tbl.find(qn('w:tblGrid'))
    if grid is None:
        continue
    cols = grid.findall(qn('w:gridCol'))
    for i, c in enumerate(cols):
        if i < len(W):
            c.set(qn('w:w'), str(W[i]))
    for row in tbl.rows:
        for i, cell in enumerate(row.cells):
            if i < len(W):
                set_tcw(cell, W[i])
    set_tbl_layout(tbl)
    set_tblw(tbl)
ensure_landscape(doc)

try:
    doc.save(out)
    saved = out
except PermissionError:
    base, ext = os.path.splitext(out)
    saved = base + "_排版后" + ext
    doc.save(saved)

# 回读验证
doc2 = Document(saved)
ok = True
for ti, tbl in enumerate(doc2.tables):
    grid = tbl._tbl.find(qn('w:tblGrid'))
    cols = grid.findall(qn('w:gridCol'))
    widths = [int(c.get(qn('w:w'))) for c in cols[:len(W)]]
    if widths != W:
        ok = False
        print(f"表{ti} 列宽不符: {[round(w/567,2) for w in widths]}")
    layout = tbl._tbl.tblPr.find(qn('w:tblLayout'))
    if layout is None or layout.get(qn('w:type')) != 'fixed':
        ok = False
        print(f"表{ti} 未启用 fixed 布局")
print(f"处理表数: {len(doc2.tables)}; 输出: {saved}")
print(f"列宽(cm): {[round(w/567,2) for w in W]}  合计={round(TOTAL/567,2)}cm")
print("验证:", "通过" if ok else "存在偏差")
