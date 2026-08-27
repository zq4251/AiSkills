# -*- coding: utf-8 -*-
"""fix_page_numbering_v2.py — 封面不计入页码（不分节，零结构风险）。

原理：单节 + titlePg（封面页不显示页码，layout_v3 已设）。
- body sectPr 加 w:pgNumType w:start="0"：封面=第0页（不显示）、3#=第1页、…末页=第10页
- 页脚重写：「第 [PAGE] 页 / 共 [= NUMPAGES - 1] 页」（公式域：总页数不含封面）

用法：python fix_page_numbering_v2.py <清单.docx> [--out 输出]
"""
import os, sys, argparse
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--out', '-o', default=None)
    args = ap.parse_args()
    src = os.path.abspath(args.docx)
    out = os.path.abspath(args.out) if args.out else src

    doc = Document(src)
    body = doc.element.body
    body_sectPr = body.find(qn('w:sectPr'))
    if body_sectPr is None:
        print("无 body sectPr"); sys.exit(1)

    # 1) 页码从 0 开始（封面=第0页不显示，正文第1页显示 1）
    pgnum = body_sectPr.find(qn('w:pgNumType'))
    if pgnum is None:
        pgnum = OxmlElement('w:pgNumType')
        cols = body_sectPr.find(qn('w:cols'))
        if cols is not None:
            cols.addnext(pgnum)
        else:
            body_sectPr.append(pgnum)
    pgnum.set(qn('w:start'), '0')

    # 2) 页脚重写：第 [PAGE] 页 / 共 [= NUMPAGES - 1] 页
    sec = doc.sections[0]
    sec.footer.is_linked_to_previous = False
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for child in list(fp._p):
        fp._p.remove(child)

    def add_text(t):
        r = fp.add_run(t)
        r.font.size = Pt(9)
        return r

    def add_field(instr):
        fld = OxmlElement('w:fldSimple')
        fld.set(qn('w:instr'), instr)
        r = OxmlElement('w:r')
        t = OxmlElement('w:t')
        t.text = '1'
        r.append(t)
        fld.append(r)
        fp._p.append(fld)

    def add_formula(expr, cache):
        fld = OxmlElement('w:fld')
        b = OxmlElement('w:fldChar'); b.set(qn('w:fldCharType'), 'begin')
        it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = expr
        s = OxmlElement('w:fldChar'); s.set(qn('w:fldCharType'), 'separate')
        r = OxmlElement('w:r'); t = OxmlElement('w:t'); t.text = cache; r.append(t)
        e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), 'end')
        for el in (b, it, s, r, e):
            fp._p.append(el)

    add_text('第 ')
    add_field(' PAGE ')
    add_text(' 页 / 共 ')
    add_formula(' = { NUMPAGES } - 1 ', '10')
    add_text(' 页')

    doc.save(out)
    print("[fix_page_numbering_v2] pgNumType start=0 页脚=PAGE / (=NUMPAGES-1)")
    print(f"[fix_page_numbering_v2] 输出: {out}")
    print("DONE")


if __name__ == "__main__":
    main()
