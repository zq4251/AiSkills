# -*- coding: utf-8 -*-
"""A034 事由按选项 A 修订：并入「监理日常巡查」。
仅替换事由段第 2 个 run 的文字，其余零改动。
"""
import shutil
from docx import Document

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全"
V2 = BASE + r"\监理工程师通知单034_V2.docx"
MAIN = BASE + r"\监理工程师通知单034.docx"
BAK = BASE + r"\监理工程师通知单034_备份_改事由前_20261023.docx"

NEW = "关于2026年10月23日安全生产专家现场检查及监理日常巡查发现安全隐患的整改通知"

shutil.copyfile(V2, BAK)

d = Document(V2)
c = d.tables[0].rows[0].cells[0]
tgt = None
for p in c.paragraphs:
    if p.text.strip().startswith("事由"):
        tgt = p
        break
assert tgt and len(tgt.runs) >= 2, "事由段结构异常"

print("OLD:", tgt.runs[1].text)
tgt.runs[1].text = NEW
print("NEW:", NEW)

out = V2
try:
    d.save(out)
except PermissionError:
    out = BASE + r"\监理工程师通知单034_V3.docx"
    d.save(out)
    print("!! V2 被占用，另存:", out)
print("saved:", out)

# 回读
d2 = Document(out)
for p in d2.tables[0].rows[0].cells[0].paragraphs:
    if p.text.strip().startswith("事由"):
        print("READBACK:", p.text)
        break
blip = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
print("tables:", len(d2.tables), "imgs:",
      sum(len(cc._element.findall('.//' + blip)) for t in d2.tables[1:] for r in t.rows for cc in r.cells),
      "row-structure:", [len(t.rows) for t in d2.tables[1:]])

# 尝试回填原名
try:
    shutil.copyfile(out, MAIN)
    print("回填原名成功: 034.docx")
except PermissionError:
    print("原名 034.docx 仍被占用，未回填")
