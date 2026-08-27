#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""表格拉宽 + 整篇转横向。底层写 w:pgSz / w:tblW（twips, 1cm=567）。
用法：python unify_tables.py <docx> landscape|portrait [输出路径]
表格目标宽 = 页面可用宽 × 80%（type=dxa）。
"""
import sys
import os
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

path = sys.argv[1]
mode = sys.argv[2] if len(sys.argv) > 2 else "portrait"
out = sys.argv[3] if len(sys.argv) > 3 else path


def save(doc, out):
    try:
        doc.save(out)
        return out, None
    except PermissionError:
        base, ext = os.path.splitext(out)
        alt = base + "_排版后" + ext
        doc.save(alt)
        return alt, "原文件被占用，已输出新文件"


doc = Document(path)

# ---- 页面方向（底层 twips）----
if mode == "landscape":
    for sec in doc.sections:
        sectPr = sec._sectPr
        pgSz = sectPr.find(qn('w:pgSz'))
        if pgSz is None:
            pgSz = OxmlElement('w:pgSz'); sectPr.append(pgSz)
        w = int(pgSz.get(qn('w:w')) or 0)
        h = int(pgSz.get(qn('w:h')) or 0)
        if w and h and w < h:
            pgSz.set(qn('w:w'), str(h))
            pgSz.set(qn('w:h'), str(w))
        pgSz.set(qn('w:orient'), 'landscape')

# ---- 计算可用宽度（twips）----
sec0 = doc.sections[0]
sectPr = sec0._sectPr
pgSz = sectPr.find(qn('w:pgSz'))
W = int(pgSz.get(qn('w:w')) or 0)
pgMar = sectPr.find(qn('w:pgMar'))
ml = int(pgMar.get(qn('w:left')) or 0) if pgMar is not None else 0
mr = int(pgMar.get(qn('w:right')) or 0) if pgMar is not None else 0
usable = W - ml - mr
target = int(usable * 0.8)   # twips == dxa

# ---- 设置表格宽度（底层 tblW, dxa）----
n = 0
for t in doc.tables:
    tbl = t._tbl
    tblPr = tbl.tblPr
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW'); tblPr.append(tblW)
    tblW.set(qn('w:w'), str(target))
    tblW.set(qn('w:type'), 'dxa')
    n += 1

saved, warn = save(doc, out)
if warn:
    print("⚠", warn)

print(f"mode={mode} page_width={W/567:.2f}cm margins_L+R={(ml+mr)/567:.2f}cm usable={usable/567:.2f}cm -> target80%={target/567:.2f}cm ({target} twips)")

# ---- 验证（底层读取）----
doc2 = Document(saved)
sp = doc2.sections[0]._sectPr
p2 = sp.find(qn('w:pgSz'))
W2 = int(p2.get(qn('w:w')) or 0)
pm = sp.find(qn('w:pgMar'))
ml2 = int(pm.get(qn('w:left')) or 0) if pm is not None else 0
mr2 = int(pm.get(qn('w:right')) or 0) if pm is not None else 0
u2 = W2 - ml2 - mr2
tg = int(u2 * 0.8)
ok = True
for i, t in enumerate(doc2.tables):
    tw = t._tbl.tblPr.find(qn('w:tblW'))
    wv = int(tw.get(qn('w:w'))) if (tw is not None and tw.get(qn('w:w'))) else None
    tp = tw.get(qn('w:type')) if tw is not None else None
    if wv is None or abs(wv - tg) > 5 or tp != 'dxa':
        ok = False
    print(f"  table#{i}: {wv/567:.2f}cm type={tp}")
print(f"tables set: {n}; verify all=80% usable({tg/567:.2f}cm) dxa: {ok}")
