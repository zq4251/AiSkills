# -*- coding: utf-8 -*-
"""生成可编辑的 Word 电子横幅页（主件 16:3 超宽 + 备选 16:9）。

设计要点：
- 页面尺寸即横幅比例：16:3 -> 40.64cm x 7.62cm（对应 3840x720px @96dpi 缩尺）
- 深红页面底纹 + 金色双线边框；主标题金色、副标题白金色
- 全部为普通文本框可编辑内容，用户可随意改字/改字号
- 落盘同目录，文件名带版式标识
"""
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT_DIR = r"D:\资料\WorkBuddy\2026-09-22-20-14-15"

TITLE = "热烈欢迎公司董事长莅临检查指导工作"
SUBTITLE = "黄石二中新校区（一期）建设项目"

# 页面规格：(名称, 宽cm, 高cm, 主标题pt, 副标题pt, 边距cm)
SPECS = [
    ("电子横幅_超宽16比3_可编辑", 40.64, 7.62, 34, 20, 0.55),
    ("电子横幅_16比9_可编辑", 33.87, 19.05, 30, 18, 1.2),
]

GOLD = RGBColor(0xC9, 0xA2, 0x27)
GOLD_LIGHT = RGBColor(0xF0, 0xE0, 0xA8)
DEEP_RED = "5C0409"


def set_run(run, name, size, bold, color):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = rPr.makeelement(qn('w:rFonts'), {})
        rPr.append(rFonts)
    for a in ('w:eastAsia', 'w:ascii', 'w:hAnsi'):
        rFonts.set(qn(a), name)


def shade(element_pr, fill):
    """给段落 pPr 或单元格 tcPr 加底纹。"""
    sh = OxmlElement('w:shd')
    sh.set(qn('w:val'), 'clear')
    sh.set(qn('w:color'), 'auto')
    sh.set(qn('w:fill'), fill)
    element_pr.append(sh)


def para_borders(p, sz=12, color="C9A227", space=6):
    """给段落加四周边框（模拟横幅金边）。"""
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    for edge in ('top', 'left', 'bottom', 'right'):
        e = OxmlElement('w:' + edge)
        e.set(qn('w:val'), 'single')
        e.set(qn('w:sz'), str(sz))
        e.set(qn('w:space'), str(space))
        e.set(qn('w:color'), color)
        pbdr.append(e)
    pPr.append(pbdr)


def build(name, w_cm, h_cm, t_size, s_size, margin):
    doc = Document()

    # --- 页面：横幅比例、极窄边距 ---
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE if w_cm > h_cm else WD_ORIENT.PORTRAIT
    sec.page_width = Cm(w_cm)
    sec.page_height = Cm(h_cm)
    for attr in ('top_margin', 'bottom_margin', 'left_margin', 'right_margin'):
        setattr(sec, attr, Cm(margin))
    sec.header_distance = Cm(0)
    sec.footer_distance = Cm(0)

    # --- 整页深红底纹（通过一个满幅单格表格实现，最稳）---
    tbl = doc.add_table(rows=1, cols=1)
    tbl.autofit = False
    cell = tbl.rows[0].cells[0]
    cell.width = Cm(w_cm - margin * 2)
    shade(cell._tc.get_or_add_tcPr(), DEEP_RED)
    # 单元格垂直居中
    tcPr = cell._tc.get_or_add_tcPr()
    va = OxmlElement('w:vAlign')
    va.set(qn('w:val'), 'center')
    tcPr.append(va)

    # 清掉默认空段
    cell.text = ''
    p0 = cell.paragraphs[0]

    # --- 主标题 ---
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p0.paragraph_format
    pf.space_before = Pt(t_size * 0.28)
    pf.space_after = Pt(t_size * 0.18)
    set_run(p0.add_run(TITLE), '宋体', t_size, True, GOLD)

    # --- 分隔线（金色短横 用字符模拟，保持可编辑）---
    p1 = cell.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(s_size * 0.42)
    set_run(p1.add_run('◆'), '宋体', max(int(s_size * 0.5), 9), False, GOLD)

    # --- 副标题 ---
    p2 = cell.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(t_size * 0.3)
    set_run(p2.add_run(SUBTITLE), '宋体', s_size, True, GOLD_LIGHT)

    out = os.path.join(OUT_DIR, name + '.docx')
    doc.save(out)
    print("SAVED ->", out, "| 页面 %.2fcm x %.2fcm" % (w_cm, h_cm))
    return out


if __name__ == '__main__':
    for spec in SPECS:
        build(*spec)
