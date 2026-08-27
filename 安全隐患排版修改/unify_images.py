#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""图片统一固定尺寸（硬性拉伸）。默认 宽6×高5 cm（横向矩形，适配横拍照片）。
用法：python unify_images.py <docx> [输出路径]
改尺寸编辑顶部 W,H。宽高都固定会变形；仅锁宽请改用按比例逻辑。
"""
import sys
import os
from docx import Document
from docx.shared import Cm

path = sys.argv[1]
out = sys.argv[2] if len(sys.argv) > 2 else path
W, H = 6, 5  # 目标宽×高 cm（硬性拉伸，已固化为销项清单标准尺寸）


def save(doc, out):
    try:
        doc.save(out)
        return out, None
    except PermissionError:
        base, ext = os.path.splitext(out)
        alt = base + "_排版后" + ext
        doc.save(alt)
        return alt, "原文件被占用，已输出新文件"


doc = Document(path)
cnt = len(doc.inline_shapes)
for sh in doc.inline_shapes:
    sh.width = Cm(W)
    sh.height = Cm(H)
saved, warn = save(doc, out)
if warn:
    print("⚠", warn)

doc2 = Document(saved)
shapes = list(doc2.inline_shapes)
ok = all(abs(sh.width / 360000.0 - W) < 0.01 and abs(sh.height / 360000.0 - H) < 0.01 for sh in shapes)
print(f"处理图片数: {cnt}; 输出: {saved}")
verdict = f"全部一致=宽{W}cm×高{H}cm" if ok else "存在不一致，需复查!"
print(f"验证结果: {verdict}")
for i in range(min(3, len(shapes))):
    sh = shapes[i]
    print(f"  样张#{i}: {sh.width/360000:.3f}cm x {sh.height/360000:.3f}cm")
