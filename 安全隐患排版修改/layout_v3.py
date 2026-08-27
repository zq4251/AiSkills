# -*- coding: utf-8 -*-
"""layout_v3.py — 排版方案A：一页3个隐患 + 图片完整 + 真页码（单遍排版）。

在现有 8.15 清单 docx 上就地排版（封面表不碰）：
1. 正文字号 12pt -> 10.5pt(五号)，行距统一单倍（文字不再撑行，88字≈3.2cm < 图高4.7cm）
2. 图片 6.0x5.0cm -> 5.7x4.7cm（列宽6.0cm-内边距0.036cm=5.96cm 内容区，留 0.26cm 不贴边）
3. 数据行行高固定 5.2cm exact、表头 0.7cm exact（文字撑不动行）
4. 数据行 w:cantSplit（禁跨页拆分，图片行永不被劈开）；表头行 w:tblHeader（跨页自动重复表头）
5. 每页第1个数据行（第4/7/10...行）加 pageBreakBefore -> 每页恰好 3 行
6. 删除楼栋段写死的「第 X 页 / 共 X 页」假页码
7. 页脚插入 PAGE/NUMPAGES 真域「第 X 页 / 共 Y 页」；封面页(首页)不显示页码(titlePg)

用法：
  python layout_v3.py <清单.docx> [--out 输出路径]
  --out 省略时覆盖原文件。
"""
import os
import re
import sys
import argparse
from docx import Document
from docx.shared import Cm, Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL

# ---- 方案A 常量 ----
IMG_W, IMG_H = 5.7, 4.7                 # 图片统一尺寸 cm（列宽6.0-内边距，留余量）
DATA_H_CM, HDR_H_CM = 5.2, 0.7          # 数据行/表头行高 cm
DATA_H, HDR_H = int(DATA_H_CM * 567), int(HDR_H_CM * 567)
BODY_PT = 10.5                           # 正文字号（五号）
WEIGHTS_CM = [1.5, 3.0, 5.5, 6.0, 5.5, 6.0]
W = [int(round(c * 567)) for c in WEIGHTS_CM]
TOTAL = sum(W)
FAKE_PAGE = re.compile(r"第\s*\d+\s*页\s*/\s*共\s*\d+\s*页")
PAGE_PER = 3                             # 每页隐患行数


def is_coversheet(table):
    first = "".join(c.text.strip() for c in table.rows[0].cells)
    return any(k in first for k in ('项目名称', '巡查日期', '当日隐患'))


def body_tables(doc):
    if doc.tables and is_coversheet(doc.tables[0]):
        return doc.tables[1:]
    return doc.tables


def set_tr_prop(row, tag, **attrs):
    trPr = row._tr.get_or_add_trPr()
    el = trPr.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        trPr.append(el)
    for k, v in attrs.items():
        el.set(k, str(v))
    return el


def set_tr_height(row, h_twips):
    set_tr_prop(row, 'w:trH', val=int(h_twips), hRule='exact')


def set_cant_split(row):
    set_tr_prop(row, 'w:cantSplit')


def set_header_repeat(row):
    set_tr_prop(row, 'w:tblHeader')


def set_page_break_before(cell):
    """在该单元格首个段落的 pPr 加 w:pageBreakBefore —— 表格行分页的正规做法。"""
    for p in cell.paragraphs:
        pPr = p._p.get_or_add_pPr()
        if pPr.find(qn('w:pageBreakBefore')) is None:
            pPr.append(OxmlElement('w:pageBreakBefore'))
        break


def tune_cell_text(cell, size_pt):
    """单元格所有段落：字号统一 + 单倍行距 + 段前后0。"""
    for p in cell.paragraphs:
        for r in p.runs:
            r.font.size = Pt(size_pt)
        pf = p.paragraph_format
        pf.line_spacing = 1.0
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)


def resize_images(doc):
    n = 0
    for sh in doc.inline_shapes:
        sh.width = Cm(IMG_W)
        sh.height = Cm(IMG_H)
        n += 1
    return n


def add_footer_page_numbers(doc):
    """页脚：第 [PAGE] 页 / 共 [NUMPAGES] 页（真域）；首页(封面)不显示。"""
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True
    sec.footer.is_linked_to_previous = False
    p = sec.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in list(p.runs):
        r._r.getparent().remove(r._r)

    def add_field(instr):
        fld = OxmlElement('w:fldSimple')
        fld.set(qn('w:instr'), instr)
        r = OxmlElement('w:r')
        t = OxmlElement('w:t')
        t.text = '1'
        r.append(t)
        fld.append(r)
        p._p.append(fld)

    def add_text(txt):
        r = p.add_run(txt)
        r.font.size = Pt(9)
        return r

    add_text('第 ')
    add_field(' PAGE ')
    add_text(' 页 / 共 ')
    add_field(' NUMPAGES ')
    add_text(' 页')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--out', '-o', default=None)
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    out = os.path.abspath(args.out) if args.out else src

    doc = Document(src)
    tables = body_tables(doc)

    # 1) 图片统一 5.7x4.7
    img_n = resize_images(doc)

    # 2) 列宽/表宽/fixed（幂等重申，保证与实测一致）
    for tbl in tables:
        grid = tbl._tbl.find(qn('w:tblGrid'))
        if grid is not None:
            cols = grid.findall(qn('w:gridCol'))
            for i, c in enumerate(cols):
                if i < len(W):
                    c.set(qn('w:w'), str(W[i]))
        for row in tbl.rows:
            for i, cell in enumerate(row.cells):
                if i < len(W):
                    tcPr = cell._tc.get_or_add_tcPr()
                    tcW = tcPr.find(qn('w:tcW'))
                    if tcW is None:
                        tcW = OxmlElement('w:tcW')
                        tcPr.append(tcW)
                    tcW.set(qn('w:w'), str(W[i]))
                    tcW.set(qn('w:type'), 'dxa')
        tblPr = tbl._tbl.tblPr
        layout = tblPr.find(qn('w:tblLayout'))
        if layout is None:
            layout = OxmlElement('w:tblLayout')
            tblPr.append(layout)
        layout.set(qn('w:type'), 'fixed')
        tblW = tblPr.find(qn('w:tblW'))
        if tblW is None:
            tblW = OxmlElement('w:tblW')
            tblPr.append(tblW)
        tblW.set(qn('w:w'), str(TOTAL))
        tblW.set(qn('w:type'), 'dxa')

    # 3) 行高/禁拆行/表头重复 + 每3行分页 + 正文文字 10.5pt 单倍
    data_rows_total = 0
    page_break_rows = 0
    for tbl in tables:
        if len(tbl.rows) == 0:
            continue
        set_tr_height(tbl.rows[0], HDR_H)
        set_header_repeat(tbl.rows[0])
        for ci in range(len(W)):
            cell = tbl.rows[0].cells[ci]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        for ri in range(1, len(tbl.rows)):
            row = tbl.rows[ri]
            set_tr_height(row, DATA_H)
            set_cant_split(row)
            if ri > 1 and (ri - 1) % PAGE_PER == 0:
                set_page_break_before(row.cells[0])
                page_break_rows += 1
            for ci in (1, 2, 4):          # 部位/内容/整改要求 -> 10.5pt 单倍
                tune_cell_text(row.cells[ci], BODY_PT)
            data_rows_total += 1

    # 4) 删除楼栋段假页码
    fake_removed = 0
    for p in doc.paragraphs:
        txt = p.text or ''
        if not txt.strip().startswith('楼栋'):
            continue
        for r in p.runs:
            if FAKE_PAGE.search(r.text or ''):
                r.text = FAKE_PAGE.sub('', r.text)
                fake_removed += 1

    # 5) 页脚真页码
    add_footer_page_numbers(doc)

    doc.save(out)
    print(f"[layout_v3] 图片={img_n} 数据行={data_rows_total} 分页行={page_break_rows} 假页码删除={fake_removed}")
    print(f"[layout_v3] 行高={DATA_H_CM}cm exact / 表头={HDR_H_CM}cm exact / 字号={BODY_PT}pt / 图片={IMG_W}x{IMG_H}cm / 每页{PAGE_PER}行")
    print(f"[layout_v3] 输出: {out}")
    print("DONE")


if __name__ == "__main__":
    main()
