# -*- coding: utf-8 -*-
"""扫描件高倍局部裁切读图。用法: python render_pages.py <pdf> <页码(1基,逗号分隔)> [输出目录]
读取后需用 Read 工具查看 png 提取证书要素（证书编号/发证机关/发证日期）。"""
import sys, os, fitz

os.dup2(os.open(os.devnull, os.O_WRONLY), 2)

p = sys.argv[1]
pages = [int(x) for x in sys.argv[2].split(",")]
outdir = sys.argv[3] if len(sys.argv) > 3 else "png"
os.makedirs(outdir, exist_ok=True)
d = fitz.open(p)
for n in pages:
    pg = d[n-1]
    # 整页概览
    pg.get_pixmap(matrix=fitz.Matrix(1.8, 1.8)).save(f"{outdir}/p{n:02d}_full.png")
    # 落款区（右下半部）高倍——证书发证机关与日期通常在此
    r = pg.rect
    pg.get_pixmap(matrix=fitz.Matrix(5, 5),
                  clip=fitz.Rect(r.width*0.35, r.height*0.10, r.width*0.95, r.height*0.45)
                  ).save(f"{outdir}/p{n:02d}_zeal.png")
    print(f"p{n}: {outdir}/p{n:02d}_full.png , {outdir}/p{n:02d}_zeal.png")
