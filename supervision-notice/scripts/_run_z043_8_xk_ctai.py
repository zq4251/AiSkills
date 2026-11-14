# -*- coding: utf-8 -*-
"""生成 质量类 监理工程师通知单 Z043（无图单）
事由：8-3#/8-4#/8-5#宿舍楼卫生间改主下水管道破坏主体结构基础承台
母本：质量\监理工程师通知单Z041.docx（质量类无图黄金母本，1 页，固定行距 22pt）
编号：扫描 质量\ 实际最大号 Z042（_未发布）→ 接续 Z043
体例：完全沿 Z041（数字序号指令 + 独立闭环段 + 落款 3 段无空行）
"""
import os, shutil
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量"
TPL = os.path.join(BASE, "监理工程师通知单Z041.docx")
OUT = os.path.join(BASE, "监理工程师通知单Z043.docx")

FONT = "宋体"
PT14 = Pt(14)
LS22 = Pt(22)
AL = {"L": WD_ALIGN_PARAGRAPH.LEFT, "R": WD_ALIGN_PARAGRAPH.RIGHT, "C": WD_ALIGN_PARAGRAPH.CENTER}

SUBJECT = "关于8-3#、8-4#、8-5#宿舍楼卫生间改主下水管道破坏基础承台的质量问题"
INTRO = "我方现场巡视检查时发现，8-3#、8-4#、8-5#宿舍楼卫生间主下水管道改道施工存在以下问题："
PROBLEMS = [
    "1、管道走向与设计图纸不符，无设计变更文件，属擅自修改工程设计；",
    "2、直接剔凿基础承台（承台梁）穿越管道，改变承台截面与配筋；",
    "3、损伤部位未做结构补强及防水封堵，未报原设计单位验算。",
]
SPEC = ("上述行为违反《建设工程质量管理条例》第二十八条“不得擅自修改工程设计”的规定，亦不符合【待填】"
        "《【待填】》关于受力构件不得擅自开孔剔凿、承台受损须经原设计单位验算并出具补强方案的规定。")
ORDERS = [
    "立即停止8-3#、8-4#、8-5#宿舍楼卫生间管道改道及承台开孔、剔凿作业，已开凿孔洞保持原状、围护并挂牌，严禁回填覆盖；",
    "3日内提交书面说明（改动轴线、孔洞数量尺寸、钢筋有无切断、影像）及变更申请，经原设计单位验算、项目监理机构审查通过后方可复工；",
    "按设计认可的补强方案处理损伤承台，孔洞内疏松混凝土清理至密实，留存隐蔽验收影像；",
]
CLOSE = "整改完成后组织自检并形成书面回复，报项目监理机构复查验收。"
ISSUE_DATE = "2026年10月22日"

shutil.copyfile(TPL, OUT)
doc = Document(OUT)


def set_font(run, size=PT14, bold=False):
    run.font.name = FONT
    run.font.size = size
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rF = rPr.find(qn('w:rFonts'))
    if rF is None:
        rF = OxmlElement('w:rFonts')
        rPr.append(rF)
    rF.set(qn('w:eastAsia'), FONT)
    rF.set(qn('w:ascii'), FONT)
    rF.set(qn('w:hAnsi'), FONT)


# 改编号 Z041 -> Z043
changed = False
for p in doc.paragraphs:
    if "Q/WHB" in p.text and "Z041" in p.text:
        align = p.alignment
        new_text = p.text.replace("Z041", "Z043")
        for r in p.runs:
            r.text = ""
        run = p.runs[0] if p.runs else p.add_run()
        run.text = new_text
        set_font(run, size=Pt(10.5))
        p.alignment = align
        changed = True
        break
assert changed, "未找到编号段"

# 主表行高维持 11000 atLeast
tr = doc.tables[0].rows[0]._tr
trPr = tr.get_or_add_trPr()
for th in trPr.findall(qn('w:trHeight')):
    trPr.remove(th)
th = OxmlElement('w:trHeight')
th.set(qn('w:val'), '11000')
th.set(qn('w:hRule'), 'atLeast')
trPr.insert(0, th)

# 重建主表正文
cell = doc.tables[0].rows[0].cells[0]
for p in list(cell.paragraphs):
    p._p.getparent().remove(p._p)


def addp(segs, align=None, indent=0, right=None, right_chars=None):
    p = cell.add_paragraph()
    p.paragraph_format.line_spacing = LS22          # 固定 22 磅（母本契约）
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    if align is not None:
        p.alignment = AL[align]
    if indent or right is not None:
        ind = p._p.get_or_add_pPr().get_or_add_ind()
        if indent:
            ind.set(qn('w:firstLineChars'), str(indent * 100))
            ind.set(qn('w:firstLine'), str(indent * 280))
        if right is not None:
            ind.set(qn('w:right'), str(int(right)))
            if right_chars is not None:
                ind.set(qn('w:rightChars'), str(right_chars))
    for text, bold in segs:
        set_font(p.add_run(text), bold=bold)
    return p


addp([(" 致：", False), ("中交第三公路工程局有限公司", False)])
addp([("事由：", True), (SUBJECT, False)], "L")
addp([("内容：", False)], "L")
addp([(INTRO, False)], "L", indent=2)
for pr in PROBLEMS:
    addp([(pr, False)], "L")
addp([(SPEC, False)], "L", indent=2)
addp([("现就以上问题指令整改：", False)], "L")
for i, od in enumerate(ORDERS, 1):
    addp([(f"{i}、{od}", False)], "L")
addp([(CLOSE, False)], "L")
addp([("项目监理机构（盖章）", False)], "R", right=880, right_chars=419)
addp([("总／专业监理工程师（签字）", False)], "R", right=2140, right_chars=1019)
addp([(ISSUE_DATE, False)], "R", right=880, right_chars=419)

doc.save(OUT)

# 回读校验
d2 = Document(OUT)
print("OUT:", OUT)
print("tables:", len(d2.tables))
hdr = [p.text.strip() for p in d2.paragraphs if p.text.strip()]
print("HDR:", hdr[:3])
cell2 = d2.tables[0].rows[0].cells[0]
print("正文段数:", len([x for x in cell2.paragraphs if x.text.strip()]))
for x in cell2.paragraphs:
    print("  |", x.text)
