# -*- coding: utf-8 -*-
"""生成 质量类 监理工程师通知单 Z042（含图版）
事由：8-4#宿舍楼卫生间给水管道安装质量问题
母本：监理工程师通知单模板（质量类）.docx（= Z037 字节副本，含图 2 页范式）
编号：扫 质量\ 实际最大号 Z041 → 接续 Z042
"""
import sys, os, shutil, copy
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gen_notice import set_font
from docx import Document
from docx.shared import Pt, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单"
TPL = os.path.join(BASE, "监理工程师通知单模板（质量类）.docx")
OUT = os.path.join(BASE, "质量", "监理工程师通知单Z042.docx")

PT14 = Pt(14)

# ---------- 源图归档 ----------
ARCH = os.path.join(BASE, "质量", "Z042_附图")
os.makedirs(ARCH, exist_ok=True)
SRC = [
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-10-23T08-37-21-931Z-386c0530.jpg",
     "Z042-附图1_8-4#宿舍楼卫生间给水配管交叉叠置未避让.jpg"),
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-10-23T08-37-21-923Z-70acfe18.jpg",
     "Z042-附图2_8-4#宿舍楼给水管保温层脱落接口未刷胶.jpg"),
]
IMGS = []
for s, name in SRC:
    d = os.path.join(ARCH, name)
    shutil.copyfile(s, d)
    IMGS.append(d)
    print("源图归档:", d)

# ---------- 正文 ----------
SUBJECT = "关于8-4#宿舍楼卫生间给水管道安装质量问题的通知"
INTRO = "我方于2026年10月23日现场巡视检查发现，8-4#宿舍楼卫生间给水管道安装存在以下质量问题："
PROBLEMS = [
    "1、卫生间给水配管交叉处未作避让处理，出现管道叠置、直接承压接触，后期易造成管道变形、渗漏；",
    "2、给水管保温层局部脱落，两端接口处未涂刷保温胶粘接，保温层不连续、接头脱开；",
    "3、给水管立管未进行压力试验即行封板，隐蔽前未完成水压试验及隐蔽验收。",
]
SPEC = ("上述情形不符合《建筑给水排水及采暖工程施工质量验收规范》GB 50242-2002 关于管道交叉避让、"
        "保温层施工及水压试验（隐蔽前验收）的规定（条文号【待填】）。管道直接承压叠置易造成变形渗漏，"
        "保温接口脱开将产生结露及热损失，未经压力试验即封板将使渗漏隐患无法在隐蔽前暴露，影响使用功能。")

ORDERS = [
    "立即暂停8-4#宿舍楼卫生间给水管部位封板及后续装饰施工，对已封板部位登记造册、核实范围；",
    "给水配管交叉处按分层避让、合理排布原则调整管线走向，交叉部位设置过桥弯或保证足够净距，严禁管道直接叠压承压接触；",
    "保温层脱落部位重新补做，两端接口处涂刷专用保温胶粘接密实，确保保温层连续、无脱开、无空鼓；",
    "给水管立管按规范补做水压试验，试验压力及稳压时间按设计要求执行，试验合格并经项目监理机构验收后方可封板隐蔽；",
]
ISSUE_DATE = "2026年10月23日"

# ---------- 克隆母本 ----------
shutil.copyfile(TPL, OUT)
doc = Document(OUT)

# 改编号 Z037 -> Z042
changed = False
for p in doc.paragraphs:
    if "Q/WHB" in p.text and "Z037" in p.text:
        align = p.alignment
        new_text = p.text.replace("Z037", "Z042")
        for r in p.runs:
            r.text = ""
        run = p.runs[0] if p.runs else p.add_run()
        run.text = new_text
        set_font(run, size=Pt(10.5))
        p.alignment = align
        changed = True
        break
assert changed, "未找到编号段"

# 删母本自带图片表（循环删至只剩主表）
while len(doc.tables) > 1:
    t = doc.tables[-1]._tbl
    t.getparent().remove(t)

# 清注文段之后所有兄弟元素
body = doc.element.body
note_p = None
for el in body:
    if el.tag == qn('w:p') and '注：本表一式三份' in ''.join(el.itertext()):
        note_p = el
        break
assert note_p is not None, "未找到注文段"
for el in list(note_p.itersiblings()):
    if el.tag == qn('w:sectPr'):
        break
    el.getparent().remove(el)

# 删顶部空段
els = list(body)
for i in (1, 2, 3):
    if i < len(els) and els[i].tag == qn('w:p') and len(''.join(els[i].itertext()).strip()) == 0:
        els[i].getparent().remove(els[i])
        break

# ---------- 重建主表正文 ----------
cell = doc.tables[0].rows[0].cells[0]
for p in list(cell.paragraphs):
    p._p.getparent().remove(p._p)

tr = doc.tables[0].rows[0]._tr
trPr = tr.get_or_add_trPr()
for th in trPr.findall(qn('w:trHeight')):
    trPr.remove(th)
th = OxmlElement('w:trHeight')
th.set(qn('w:val'), '11000')
th.set(qn('w:hRule'), 'atLeast')
trPr.insert(0, th)

AL = {"L": WD_ALIGN_PARAGRAPH.LEFT, "R": WD_ALIGN_PARAGRAPH.RIGHT, "C": WD_ALIGN_PARAGRAPH.CENTER}

def addp(segs, align=None, indent_chars=0, right=None, right_chars=None):
    p = cell.add_paragraph()
    p.paragraph_format.line_spacing = 1.0   # 单倍行距（2026-10-17 用户裁定）
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    pPr = p._p.get_or_add_pPr()
    sng = OxmlElement('w:snapToGrid')
    sng.set(qn('w:val'), '0')
    pPr.append(sng)
    if align is not None:
        p.alignment = AL[align]
    if indent_chars or right is not None:
        ind = p._p.get_or_add_pPr().get_or_add_ind()
        if indent_chars:
            ind.set(qn('w:firstLineChars'), str(indent_chars * 100))
            ind.set(qn('w:firstLine'), str(indent_chars * 280))
        if right is not None:
            ind.set(qn('w:right'), str(int(right)))
            if right_chars is not None:
                ind.set(qn('w:rightChars'), str(right_chars))
    for text, bold in segs:
        set_font(p.add_run(text), size=PT14, bold=bold)
    return p

addp([(" 致：", False), ("中交第三公路工程局有限公司", False)])
addp([("事由：", True), (SUBJECT, False)], "L")
addp([("内容：", False)], "L")
addp([(INTRO, False)], "L", indent_chars=2)
for pr in PROBLEMS:
    addp([(pr, False)], "L")
addp([(SPEC, False)], "L", indent_chars=2)
addp([("现就以上问题指令整改：", False)], "L")
for i, od in enumerate(ORDERS):
    addp([(f"{i+1}、{od}", False)], "L")
addp([("整改完成后组织自检并形成书面回复，报项目监理机构复查验收。", False)], "L")
addp([("", False)], "R")
addp([("项目监理机构（盖章）", False)], "R", right=880, right_chars=419)
addp([("总／专业监理工程师（签字）", False)], "R", right=2140, right_chars=1019)
addp([(ISSUE_DATE, False)], "R", right=880, right_chars=419)

# ---------- 提示行 + 分页符 + 图片表 ----------
from docx.text.paragraph import Paragraph
tip_el = copy.deepcopy(note_p)
for _r in tip_el.findall(qn('w:r')):
    tip_el.remove(_r)
note_p.addnext(tip_el)
set_font(Paragraph(tip_el, doc._body).add_run("下页附质量问题图片"), size=Pt(10.5))
p_el = OxmlElement('w:p')
r = OxmlElement('w:r'); br = OxmlElement('w:br')
br.set(qn('w:type'), 'page'); r.append(br); p_el.append(r)
tip_el.addnext(p_el)

n = len(IMGS); ncols = 2; nrows = (n + 1) // 2
tbl = doc.add_table(rows=nrows, cols=ncols)
tbl.style = 'Table Grid'
for k, img in enumerate(IMGS):
    rr, cc = k // 2, k % 2
    c = tbl.rows[rr].cells[cc]
    for pp in list(c.paragraphs):
        pp._p.getparent().remove(pp._p)
    c.width = Cm(8)
    pl = c.add_paragraph(); pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(pl.add_run(f"图{k+1}"), size=Pt(10.5), bold=True)
    pi = c.add_paragraph(); pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pi.add_run().add_picture(img, width=Inches(2.7))

doc.save(OUT)

# ---------- 回读校验 ----------
d2 = Document(OUT)
blip = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
imgs = sum(len(c._element.findall('.//' + blip)) for t in d2.tables for row in t.rows for c in row.cells)
print("OUT:", OUT)
print("tables:", len(d2.tables), "images:", imgs)
for p in d2.paragraphs[:6]:
    if p.text.strip():
        print("HDR:", p.text.strip())
print("正文段落数(主表内):", len([x for x in d2.tables[0].rows[0].cells[0].paragraphs if x.text.strip()]))
