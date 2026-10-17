# -*- coding: utf-8 -*-
"""质量问题汇总表 docx 生成器。

输入 JSON（结构见 SKILL.md），输出 A4 纵向 6 列表格 docx：
序号 | 日期 | 涉及区域/楼栋 | 质量问题描述 | 处理情况/状态 | 照片编号（留空）

用法：
  python gen_doc.py --json rows.json --out "C:\\Users\\<用户>\\Desktop\\汇总.docx"
"""
import os, json, argparse
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

HEAD = ["序号", "日期", "涉及区域/楼栋", "质量问题描述", "处理情况/状态", "照片编号"]
WIDTHS = [Cm(1.0), Cm(1.8), Cm(3.0), Cm(5.2), Cm(3.6), Cm(2.0)]


def set_font(run, name="宋体", size=10.5, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)


def add_body(doc, text, size=10.5, indent=0, name="宋体", bold=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    if indent:
        p.paragraph_format.left_indent = Pt(indent)
    set_font(p.add_run(text), name, size, bold)
    return p


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--json", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()

    cfg = json.load(open(a.json, encoding="utf-8"))
    rows = cfg["rows"]

    if os.path.exists(a.out):
        base, ext = os.path.splitext(a.out)
        i = 1
        while os.path.exists(f"{base}_V{i}{ext}"):
            i += 1
        a.out = f"{base}_V{i}{ext}"
        print(f"[提示] 目标已存在，改存：{a.out}")

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin = sec.bottom_margin = Cm(2.0)

    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(6)
    set_font(p.add_run(cfg.get("title", "质量问题汇总表")), "黑体", 16, True)

    for key in ("source", "scope", "usage"):
        if cfg.get(key):
            add_body(doc, cfg[key])

    doc.add_paragraph()

    tbl = doc.add_table(rows=1, cols=6)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(HEAD):
        cell = tbl.rows[0].cells[i]
        cell.text = ""
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_font(cell.paragraphs[0].add_run(h), "黑体", 10.5, True)

    for idx, r in enumerate(rows, 1):
        vals = [str(idx), r.get("date", ""), r.get("area", ""),
                r.get("desc", ""), r.get("action", ""), r.get("photo", "")]
        cells = tbl.add_row().cells
        for i, v in enumerate(vals):
            cells[i].text = ""
            para = cells[i].paragraphs[0]
            para.paragraph_format.space_after = Pt(1)
            if i in (0, 1, 5):
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_font(para.add_run(v), "宋体", 10)

    for row in tbl.rows:
        for i, c in enumerate(row.cells):
            c.width = WIDTHS[i]

    for key in ("totals", "conclusion"):
        if cfg.get(key):
            doc.add_paragraph()
            add_body(doc, cfg[key])

    if cfg.get("todos"):
        doc.add_paragraph()
        add_body(doc, "待补全清单：", 11, 0, "黑体", True)
        for t in cfg["todos"]:
            add_body(doc, t, 10, 12)

    doc.save(a.out)
    print("已生成：", a.out)
    print("表格数据行数：", len(tbl.rows) - 1)


if __name__ == "__main__":
    main()
