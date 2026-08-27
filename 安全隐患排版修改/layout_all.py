# -*- coding: utf-8 -*-
"""layout_all.py — 单遍排版（合并原 8 子步骤）。

在同一 Document 对象内存中连续执行全部属性修改，只 save 一次、只校验一次。
等价于 layout_chain 串联 8 个子脚本（unify_tables / fix_header_dates / unify_images /
layout_cols / layout_rows / layout_header / layout_title / renumber_align），
但消除 8 次「全量打开含图 docx + 全量重压存盘」的开销，排版环节预计提速 5–8 倍。

用法：
  python layout_all.py <清单.docx> [--out 输出路径] [--date YYYY年M月D日]
  --out 省略时覆盖原文件；--date 省略时取系统当前日期（中文格式，去前导零）。
"""
import os
import sys
import re
import argparse
import datetime
from docx import Document
from docx.shared import Cm, Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ALIGN_VERTICAL

# ---- 常量（与原子脚本一致）----
IMG_W, IMG_H = 6, 5                       # 图片统一尺寸 cm
WEIGHTS_CM = [1.5, 3.0, 5.5, 6.0, 5.5, 6.0]
W = [int(round(c * 567)) for c in WEIGHTS_CM]   # twips (1cm=567)
TOTAL = sum(W)
DATA_H = 5.2 * 567                        # 数据行固定高 cm->twips
HDR_H = 0.7 * 567                         # 表头固定高 cm->twips
CN_DATE = re.compile(r"(\d{4}年\d{1,2}月\d{1,2}日)")
HEADER_LINE = re.compile(r"楼栋：.*日期：")
TITLE_TEXT = '安全隐患巡查整改销项清单'


def is_coversheet(table):
    """封面表特征：首行含 项目名称/巡查日期/当日隐患 字样（封面「安全巡查日报表」）。"""
    if not table.rows:
        return False
    first = "".join(c.text.strip() for c in table.rows[0].cells)
    return ('项目名称' in first) or ('巡查日期' in first) or ('当日隐患' in first)


def body_tables(doc):
    """正文楼栋表列表：表0 为封面时跳过（封面表排版属性一律不碰）。"""
    if doc.tables and is_coversheet(doc.tables[0]):
        return doc.tables[1:]
    return doc.tables


def today_cn():
    if os.name == "nt":
        return datetime.date.today().strftime("%Y年%#m月%#d日")
    return datetime.date.today().strftime("%Y年%-m月%-d日")


# ---- 步骤 1：转横向 + 表格拉宽 80% ----
def step_unify_tables(doc):
    for sec in doc.sections:
        sectPr = sec._sectPr
        pgSz = sectPr.find(qn('w:pgSz'))
        if pgSz is None:
            pgSz = OxmlElement('w:pgSz')
            sectPr.append(pgSz)
        w = int(pgSz.get(qn('w:w')) or 0)
        h = int(pgSz.get(qn('w:h')) or 0)
        if w and h and w < h:
            pgSz.set(qn('w:w'), str(h))
            pgSz.set(qn('w:h'), str(w))
        pgSz.set(qn('w:orient'), 'landscape')
    sec0 = doc.sections[0]
    sectPr = sec0._sectPr
    pgSz = sectPr.find(qn('w:pgSz'))
    W_pg = int(pgSz.get(qn('w:w')) or 0)
    pgMar = sectPr.find(qn('w:pgMar'))
    ml = int(pgMar.get(qn('w:left')) or 0) if pgMar is not None else 0
    mr = int(pgMar.get(qn('w:right')) or 0) if pgMar is not None else 0
    usable = W_pg - ml - mr
    target = int(usable * 0.8)
    n = 0
    for t in body_tables(doc):
        tbl = t._tbl
        tblPr = tbl.tblPr
        tblW = tblPr.find(qn('w:tblW'))
        if tblW is None:
            tblW = OxmlElement('w:tblW')
            tblPr.append(tblW)
        tblW.set(qn('w:w'), str(target))
        tblW.set(qn('w:type'), 'dxa')
        n += 1
    return n, target, usable


# ---- 步骤 2：表头日期统一 ----
def step_fix_header_dates(doc, target_date):
    changed = []
    for idx, p in enumerate(doc.paragraphs):
        txt = p.text or ""
        if HEADER_LINE.search(txt) and CN_DATE.search(txt):
            full = "".join(r.text for r in p.runs)
            m = CN_DATE.search(full)
            old = m.group(1)
            if old == target_date:
                continue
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
                    r.text = left + target_date + right
                else:
                    r.text = ""
                pos = rend
            changed.append((idx, old, target_date))
    return changed


# ---- 步骤 3：图片统一 6x5 ----
def step_unify_images(doc):
    cnt = len(doc.inline_shapes)
    for sh in doc.inline_shapes:
        sh.width = Cm(IMG_W)
        sh.height = Cm(IMG_H)
    return cnt


# ---- 步骤 4：列宽 + fixed 布局 ----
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
    for sec in doc.sections:
        pgSz = sec._sectPr.find(qn('w:pgSz'))
        if pgSz is None:
            continue
        pgSz.set(qn('w:orient'), 'landscape')


def step_layout_cols(doc):
    for tbl in body_tables(doc):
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


# ---- 步骤 5：固定行高 ----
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


def step_layout_rows(doc):
    for tbl in body_tables(doc):
        if len(tbl.rows) == 0:
            continue
        set_tr_height(tbl.rows[0], HDR_H, 'exact')
        for ri in range(1, len(tbl.rows)):
            set_tr_height(tbl.rows[ri], DATA_H, 'exact')
    for p in doc.paragraphs:
        if p.text.strip().startswith('楼栋'):
            set_keep_next(p)


# ---- 步骤 6：表头固化 宋体/小三/居中/0.7cm ----
def set_run_font(run):
    run.font.name = '宋体'
    run.font.size = Pt(15)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:ascii'), '宋体')
    rFonts.set(qn('w:hAnsi'), '宋体')
    rFonts.set(qn('w:eastAsia'), '宋体')


def step_layout_header(doc):
    for tbl in body_tables(doc):
        if len(tbl.rows) == 0:
            continue
        hdr = tbl.rows[0]
        set_tr_height(hdr, HDR_H, 'exact')
        for cell in hdr.cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if not p.runs:
                    p.add_run('')
                for r in p.runs:
                    set_run_font(r)


# ---- 步骤 7：压缩标题块 ----
def tune(p, size=None, after_pt=None, before_pt=0, single=True):
    if size is not None:
        for r in p.runs:
            r.font.size = Pt(size)
    pf = p.paragraph_format
    if before_pt is not None:
        pf.space_before = Pt(before_pt)
    if after_pt is not None:
        pf.space_after = Pt(after_pt)
    if single:
        pf.line_spacing = 1.0


def step_layout_title(doc):
    for p in doc.paragraphs:
        t = p.text.strip()
        if TITLE_TEXT in t:
            tune(p, size=14, after_pt=0, before_pt=0, single=True)
        elif t.startswith('项目') or '项目：' in t:
            tune(p, size=9.5, after_pt=0, before_pt=0, single=True)
        elif t.startswith('楼栋'):
            tune(p, size=9.5, after_pt=0, before_pt=0, single=True)


# ---- 步骤 8：序号重排 + 单元格居中 ----
def step_renumber_align(doc):
    body = doc.element.body
    current_building = ""
    count = 0
    for child in body.iterchildren():
        if child.tag == qn('w:p'):
            p = Paragraph(child, doc)
            if "楼栋" in (p.text or ""):
                current_building = (p.text or "").strip()
        elif child.tag == qn('w:tbl'):
            t = Table(child, doc)
            if not current_building:      # 封面表在首个「楼栋」段之前，跳过
                continue
            n = len(t.rows) - 1
            if n <= 0:
                continue
            for i, row in enumerate(t.rows):
                if i == 0:
                    continue
                c0 = row.cells[0]
                c0.text = str(i)
                c0.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                for pp in c0.paragraphs:
                    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                c1 = row.cells[1]
                c1.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                for pp in c1.paragraphs:
                    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            count += 1
    return count


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--out', '-o', default=None)
    ap.add_argument('--date', default=None, help='表头目标日期，默认系统当前日期')
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    if not os.path.exists(src):
        print("源文件不存在:", src)
        sys.exit(1)
    out = os.path.abspath(args.out) if args.out else src
    target_date = args.date or today_cn()

    doc = Document(src)                 # 仅 1 次开档

    n_tbl, target, usable = step_unify_tables(doc)
    changed = step_fix_header_dates(doc, target_date)
    img_cnt = step_unify_images(doc)
    step_layout_cols(doc)
    step_layout_rows(doc)
    step_layout_header(doc)
    step_layout_title(doc)
    renumber_count = step_renumber_align(doc)

    try:                                 # 仅 1 次存盘
        doc.save(out)
        saved = out
        warn = None
    except PermissionError:
        base, ext = os.path.splitext(out)
        saved = base + "_排版后" + ext
        doc.save(saved)
        warn = "原文件被占用，已输出新文件"

    # 仅 1 次回读校验
    d = Document(saved)
    img_nodes = 0
    for t in d.tables:
        for rr in t.rows:
            for c in rr.cells:
                for el in c._tc.iter():
                    if el.tag in (qn("wp:inline"), qn("wp:anchor")):
                        img_nodes += 1
    ok_w = True
    body = body_tables(d)
    if body:
        grid = body[0]._tbl.find(qn('w:tblGrid'))
        if grid is not None:
            widths = [int(c.get(qn('w:w'))) for c in grid.findall(qn('w:gridCol'))[:len(W)]]
            if widths != W:
                ok_w = False

    print(f"[layout_all] 表数={len(d.tables)} 图片节点={img_nodes} 列宽校验={'通过' if ok_w else '偏差'}")
    print(f"[layout_all] 表格拉宽={n_tbl}(目标{target/567:.2f}cm) 日期改动={len(changed)} 图片={img_cnt} 重排表={renumber_count}")
    if changed:
        for idx, old, new in changed:
            print(f"   [P{idx}] {old} -> {new}")
    if warn:
        print("⚠", warn)
    print("DONE")


if __name__ == "__main__":
    main()
