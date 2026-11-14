# -*- coding: utf-8 -*-
"""A034 内容段措辞修订：合并「专家现场检查发现」与「监理近日巡查发现」两类来源。
仅在现有 docx 上做段落级文字替换，不改动图片表与用户已调好的图片位置。
"""
import shutil, os
from docx import Document

P = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全\监理工程师通知单034.docx"
BAK = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全\监理工程师通知单034_备份_改内容前_20261023.docx"

NEW_INTRO = ("我方于2026年10月23日配合安全生产专家对施工现场进行检查，并结合监理人员近日日常巡查情况，"
             "检查范围包括室外场地、5#综合楼、7号楼与8-1#楼之间管网区域及8-4#宿舍楼。经汇总，"
             "专家现场检查发现及监理近日巡查发现的安全隐患如下：")

shutil.copyfile(P, BAK)

d = Document(P)
cell = d.tables[0].rows[0].cells[0]

target = None
for p in cell.paragraphs:
    if p.text.strip().startswith("我方于"):
        target = p
        break
assert target is not None, "未定位到引言段"

old = target.text
runs = target.runs
assert runs, "引言段无 run"
runs[0].text = NEW_INTRO          # 首个 run 承载全部新文字，天然继承宋体14pt/行距/首行缩进
for r in runs[1:]:
    r._element.getparent().remove(r._element)

print("OLD:", old)
print("NEW:", NEW_INTRO)

out = P
try:
    d.save(out)
except PermissionError:
    out = P.replace(".docx", "_V2.docx")
    d.save(out)
    print("!! 原文件被占用，已另存:", out)

print("saved:", out)

# 回读校验
d2 = Document(out)
c2 = d2.tables[0].rows[0].cells[0]
for p in c2.paragraphs:
    if p.text.strip().startswith("我方于"):
        print("READBACK:", p.text)
        break
blip = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
print("tables:", len(d2.tables),
      "imgs:", sum(len(cc._element.findall('.//' + blip)) for t in d2.tables[1:] for r in t.rows for cc in r.cells))
print("row-structure:", [len(t.rows) for t in d2.tables[1:]])
