# -*- coding: utf-8 -*-
"""fix_page_numbering_v3.py — 页码修复（WPS 兼容版，2026-08-16）

问题：v2 用 w:fld 公式域「= { NUMPAGES } - 1」写总页数，WPS 不识别公式域，
     永远显示脚本写死的缓存值（如 '10'），且 PAGE 域正常重算，导致
     「第 8 页 / 共 10 页」这类错位。

方案（v3）：
  - PAGE 动态域：fldSimple 'PAGE'（WPS/Word 均正常）
  - 总页数「共 N 页」：静态文本，N = 物理总页数 - 1（封面不计页）
    N 由调用方传入（--total），或通过 WPS COM 自动计算（--auto）。
  - 保留 pgNumType start=0：封面=第0页不显示，正文第1页显示 1。

用法：
  python fix_page_numbering_v3.py <清单.docx> [--total N] [--auto] [--out 输出]
"""
import os, sys, argparse
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH


def rewrite_footer(doc, total_pages):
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

    def add_fld(instr, cache):
        fld = OxmlElement('w:fldSimple')
        fld.set(qn('w:instr'), instr)
        r = OxmlElement('w:r')
        t = OxmlElement('w:t')
        t.text = str(cache)
        r.append(t)
        fld.append(r)
        fp._p.append(fld)

    add_text('第 ')
    add_fld(' PAGE ', '1')
    add_text(' 页 / 共 ')
    add_text(str(total_pages))  # 静态正确值，WPS 兼容
    add_text(' 页')


def count_pages_wps(docx_path):
    """用 WPS COM 统计物理页数。"""
    import win32com.client
    app = win32com.client.Dispatch('KWps.Application')
    app.Visible = False
    try:
        doc = app.Documents.Open(os.path.abspath(docx_path), ReadOnly=True)
        n = doc.ComputeStatistics(2)  # wdStatisticPages
        doc.Close(False)
        return n
    finally:
        app.Quit()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--total', type=int, default=None, help='正文总页数（不含封面）；缺省用物理页数-1')
    ap.add_argument('--auto', action='store_true', help='用 WPS 自动统计物理页数')
    ap.add_argument('--out', '-o', default=None)
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    out = os.path.abspath(args.out) if args.out else src

    doc = Document(src)
    body = doc.element.body
    body_sectPr = body.find(qn('w:sectPr'))
    if body_sectPr is None:
        print('无 body sectPr')
        sys.exit(1)

    # 1) pgNumType start=0（封面=第0页不显示）
    pgnum = body_sectPr.find(qn('w:pgNumType'))
    if pgnum is None:
        pgnum = OxmlElement('w:pgNumType')
        cols = body_sectPr.find(qn('w:cols'))
        if cols is not None:
            cols.addnext(pgnum)
        else:
            body_sectPr.append(pgnum)
    pgnum.set(qn('w:start'), '0')

    # 2) 总页数
    if args.total is not None:
        total = args.total
    else:
        if args.auto:
            phys = count_pages_wps(src)
            total = phys - 1
            print('[v3] WPS 物理页数 = %d → 正文总页数 = %d' % (phys, total))
        else:
            print('[v3] 未指定 --total/--auto，先保存临时件统计')
            # 先写 pgNumType 再统计
            doc.save(out)
            phys = count_pages_wps(out)
            total = phys - 1
            print('[v3] 物理页数 = %d → 正文总页数 = %d' % (phys, total))
            doc = Document(out)

    # 3) 重写页脚
    rewrite_footer(doc, total)
    doc.save(out)
    print('[v3] 页脚 = 第 [PAGE] 页 / 共 %d 页（静态，WPS 兼容）' % total)
    print('[v3] 输出: %s' % out)
    print('DONE')


if __name__ == '__main__':
    main()
