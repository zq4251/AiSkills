# -*- coding: utf-8 -*-
"""PDF 文本层提取 + 关键词定位。用法: python read_pdf.py <pdf路径> [关键词1 关键词2 ...]"""
import sys, os, fitz

os.dup2(os.open(os.devnull, os.O_WRONLY), 2)   # MuPDF 报错在 C 层 stderr，必须 fd 级抑制

p = sys.argv[1]
kws = sys.argv[2:] or ["优秀总监理工程师", "示范工地", "优质工程", "荣誉证书", "获奖情况表"]
d = fitz.open(p)
print(f"{os.path.basename(p)}  页数={d.page_count}")
for i, pg in enumerate(d):
    t = pg.get_text().replace("\n", "")
    hit = [k for k in kws if k in t]
    if hit:
        print(f"p{i+1}\t{','.join(hit)}")
