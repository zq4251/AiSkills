# -*- coding: utf-8 -*-
"""生成 质量类 监理工程师通知单 Z044（含图版）
事由：室外工程8-2#宿舍楼南侧停车场人行道碎石（级配碎石）基础铺设厚薄不一、松软未压实
母本：监理工程师通知单模板（质量类）.docx（= Z037 字节副本，含图 2 页范式）
体例：沿 Z043（2026-10-28 实例：单倍行距 + snapToGrid=0 + 独立闭环段 + 落款 4 段 + 竖版图高约束）
编号：扫 质量\ 实际最大号 Z043 → 接续 Z044
"""
import sys, os, shutil, copy
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gen_notice import set_font
from docx import Document
from docx.shared import Pt, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from PIL import Image

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单"
TPL = os.path.join(BASE, "监理工程师通知单模板（质量类）.docx")
OUT = os.path.join(BASE, "质量", "监理工程师通知单Z044.docx")
PT14 = Pt(14)

# ---------- 源图归档 ----------
ARCH = os.path.join(BASE, "质量", "Z044_附图")
os.makedirs(ARCH, exist_ok=True)
SRC = [
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-10-28T11-20-05-215Z-b7810c5c.jpg",
     "Z044-附图1_8-2#宿舍楼南侧停车场人行道碎石基础厚薄不一松软.jpg"),
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-10-28T11-20-05-220Z-bad4f2dc.jpg",
     "Z044-附图2_8-2#宿舍楼南侧停车场人行道碎石基础松软未压实.jpg"),
]
IMGS = []
for s, name in SRC:
    d = os.path.join(ARCH, name)
    shutil.copyfile(s, d)
    IMGS.append(d)
    print("源图归档:", d)

# ---------- 正文 ----------
SUBJECT = "关于室外工程8-2#宿舍楼南侧停车场人行道碎石基础铺设质量问题的通知"
INTRO = ("我方于2026年10月28日现场巡视检查发现，室外工程8-2#宿舍楼南侧停车场人行道碎石（级配碎石）"
         "基础垫层正在铺设，存在以下质量问题：")
PROBLEMS = [
    "1、碎石基础铺设厚薄不一，同一断面内厚度差异明显，局部厚度不足设计值，未按设计厚度均匀摊铺、找平；",
    "2、碎石层松软，摊铺后未碾压（夯实）密实，压实质量不达标，人员踩踏即出现明显沉陷；",
    "3、表面高低起伏，标高及横坡未按设计要求控制，未见碾压轮迹，未提供分层摊铺厚度及压实检测记录。",
]
SPEC = ("上述问题不符合【待填】关于碎石（级配碎石）垫层铺筑厚度、压实度及标高允许偏差的规定（条文号【待填】）。"
        "碎石基础厚度不足、压实度不达标，将导致上部人行道铺装沉陷、开裂、错台，使用功能无法保证；"
        "若直接进入下道工序，返工范围及返工成本将进一步扩大。")

ORDERS = [
    "立即停止该区域人行道碎石基础摊铺及后续工序施工，对已铺设范围内厚薄不一、松软未压实的部位全部挖除清运，返工重做；",
    "返工前补报碎石材料进场报验，随附级配、压碎值、含泥量等检测报告，经项目监理机构进场验收合格后方可使用；",
    "按设计厚度分层摊铺、分层碾压（夯实），控制虚铺厚度与碾压遍数，铺设完成后检测压实度、标高及横坡，检测合格并报项目监理机构验收后方可进入下道工序；",
]
ISSUE_DATE = "2026年10月28日"

# ---------- 克隆母本 ----------
shutil.copyfile(TPL, OUT)
doc = Document(OUT)

changed = False
for p in doc.paragraphs:
    if "Q/WHB" in p.text and "Z037" in p.text:
        align = p.alignment
        new_text = p.text.replace("Z037", "Z044")
        for r in p.runs:
            r.text = ""
        run = p.runs[0] if p.runs else p.add_run()
        run.text = new_text
        set_font(run, size=Pt(10.5))
        p.alignment = align
        changed = True
        break
assert changed, "未找到编号段"

while len(doc.tables) > 1:
    t = doc.tables[-1]._tbl
    t.getparent().remove(t)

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
    p.paragraph_format.line_spacing = 1.0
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
    w_px, h_px = Image.open(img).size
    run = pi.add_run()
    if h_px > w_px * 1.15:
        run.add_picture(img, height=Inches(3.0))
    else:
        run.add_picture(img, width=Inches(2.7))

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
