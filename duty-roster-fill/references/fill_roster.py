#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
值班表回填脚本（duty-roster-fill 参考实现）
用法：
  1) 修改下方 MAPPING 为用户本次提供的排班（键用"星期一".."星期日"，值与用户原文逐字一致）
  2) 修改 SRC 为目标 docx 路径
  3) 运行：<受管python> fill_roster.py
脚本会：备份原文件 → 仅更新"值班人员"列（保留首 run 格式）→ 逐行重复写入重复行 → 二次复核并打印结果
"""
import shutil
import datetime
from docx import Document

# ===== 用户需修改区 =====
SRC = r"C:\Users\张谦\Desktop\每日值班表.docx"
MAPPING = {
    "星期一": "胡建刚",
    "星期二": "单民亮",
    "星期三": "聂春强",
    "星期四": "张谦",
    "星期五": "曾君啸",
    "星期六": "王道顺",
    "星期日": "王国志",
}
# ========================

def set_cell_text_preserve(cell, new_text):
    paras = cell.paragraphs
    if not paras:
        return
    p = paras[0]
    if not p.runs:
        p.add_run(new_text)
        return
    first_run = p.runs[0]
    first_run.text = new_text
    for r in p.runs[1:]:
        r._element.getparent().remove(r._element)

def main():
    stamp = datetime.date.today().strftime("%Y%m%d")
    backup = SRC[:-5] + f"_备份_{stamp}.docx"
    shutil.copy2(SRC, backup)
    print("backup ->", backup)

    doc = Document(SRC)
    if not doc.tables:
        raise SystemExit("错误：文档中未发现表格")
    table = doc.tables[0]
    for row in table.rows:
        day = row.cells[0].text.strip()
        if day in MAPPING:
            set_cell_text_preserve(row.cells[1], MAPPING[day])
    doc.save(SRC)
    print("saved  ->", SRC)

    # 二次复核
    doc2 = Document(SRC)
    mismatch = []
    for ri, row in enumerate(doc2.tables[0].rows):
        day = row.cells[0].text.strip()
        val = row.cells[1].text.strip()
        if day in MAPPING and val != MAPPING[day]:
            mismatch.append((ri, day, MAPPING[day], val))
    print("\n=== 复核 ===")
    print("结果:", "全部一致" if not mismatch else f"发现 {len(mismatch)} 处差异: {mismatch}")

if __name__ == "__main__":
    main()
