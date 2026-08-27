# -*- coding: utf-8 -*-
"""安全隐患排版修改 · 子能力4：序号重排 + 单元格居中
针对《安全隐患巡查整改销项清单》类文档：
  - 每个楼栋（每张表）序号独立重排为 1,2,3...
  - 序号列(col0) 与 隐患部位列(col1) 设为水平+垂直居中
只改 col0(序号) 文本 与 col0/col1 对齐，绝不触碰图片所在列(col3 隐患图片 / col5 整改后照片)，图片安全保留。
依赖：python-docx。受管 Python 运行。
用法：
  renumber_align.py <docx> [输出路径]
  输出路径省略时，默认在原名后加 "_修正.docx"
"""
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.table import Table


def main():
    if len(sys.argv) < 2:
        print("用法: renumber_align.py <docx> [输出路径]")
        sys.exit(1)
    src = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else src.replace(".docx", "_修正.docx")

    doc = Document(src)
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
            n = len(t.rows) - 1  # 去掉表头
            if n <= 0:
                continue
            for i, row in enumerate(t.rows):
                if i == 0:
                    continue
                # 序号列(col0)
                c0 = row.cells[0]
                c0.text = str(i)  # 跳过表头后第1数据行=1
                c0.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                for pp in c0.paragraphs:
                    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                # 隐患部位列(col1) 仅设居中，不改文本
                c1 = row.cells[1]
                c1.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                for pp in c1.paragraphs:
                    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            count += 1
            print(f"  楼栋={current_building[:12]} 序号 1..{n}; 序号列&隐患部位列居中")
    doc.save(out)
    print(f"[完成] 已保存到: {out} （改写 {count} 张表）")


if __name__ == "__main__":
    main()
