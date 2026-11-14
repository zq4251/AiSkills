# -*- coding: utf-8 -*-
"""生成 质量类 监理工程师通知单 Z043（含图版）
事由：室外工程绿化柳树苗木未进场报验、未选样确认
母本：监理工程师通知单模板（质量类）.docx（= Z037 字节副本，含图 2 页范式）
体例：沿 Z042（2026-10-17 用户裁定 单倍行距 + snapToGrid=0 + 独立闭环段 + 落款 4 段）
编号：扫 质量\ 实际最大号 Z042 → 接续 Z043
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

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单"
TPL = os.path.join(BASE, "监理工程师通知单模板（质量类）.docx")
OUT = os.path.join(BASE, "质量", "监理工程师通知单Z043.docx")
PT14 = Pt(14)

# ---------- 源图归档 ----------
ARCH = os.path.join(BASE, "质量", "Z043_附图")
os.makedirs(ARCH, exist_ok=True)
SRC = [
    (r"C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-10\d4a45bf71f9c88c9fffcd8797ce219ca.jpg",
     "Z043-附图1_室外工程绿化柳树苗木已栽植未经报验未选样.jpg"),
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-10-28T03-19-39-989Z-63e45432.jpg",
     "Z043-附图2_室外工程绿化三角枫已栽植未经报验未选样.jpg"),
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-10-28T03-19-39-994Z-183f37b7.jpg",
     "Z043-附图3_室外工程绿化三角枫树池内已栽植未经报验未选样.jpg"),
]
IMGS = []
for s, name in SRC:
    d = os.path.join(ARCH, name)
    shutil.copyfile(s, d)
    IMGS.append(d)
    print("源图归档:", d)

# ---------- 正文 ----------
SUBJECT = "关于室外工程绿化柳树、三角枫未报验、未选样质量问题的通知"
INTRO = "我方于2026年10月28日现场巡视检查发现，室外工程绿化种植区域已栽植柳树、三角枫，存在以下质量问题："
PROBLEMS = [
    "1、已栽植柳树、三角枫未向项目监理机构报验，未经进场验收即行栽植；",
    "2、柳树、三角枫未按设计图纸及施工合同约定进行选样确认、封样，品种、胸径、冠幅、树形与设计的符合性未经确认；",
    "3、未见柳树、三角枫进场验收及选样记录，无质量证明文件支撑。",
]
SPEC = ("上述情形不符合设计图纸及施工合同对绿化苗木品种、规格的要求，亦不符合【待填】关于苗木进场报验、"
        "选样确认及种植前检查的规定（条文号【待填】）。苗木未经选样确认即行栽植，规格与设计的符合性无法确认，"
        "成活率及景观效果难以保证；一旦规格不符将面临起苗返工，造成工期与成本损失。")

ORDERS = [
    "立即停止室外工程绿化区域后续苗木栽植作业，对已栽植苗木逐株登记（位置、数量、胸径、冠幅、树形），报项目监理机构核查；",
    "将未报验柳树、三角枫纳入苗木进场报验程序，补报苗木进场报验单，随附苗木来源证明、植物检疫证明及规格清单，经项目监理机构进场验收合格后方可继续栽植；",
    "由建设、监理、施工三方按设计图纸及合同约定共同现场选样并封样留存，形成书面选样记录；经核查规格不符或未经选样确认的已栽植苗木，按选样结果予以更换或调整；",
]
ISSUE_DATE = "2026年10月28日"

# ---------- 克隆母本 ----------
shutil.copyfile(TPL, OUT)
doc = Document(OUT)

changed = False
for p in doc.paragraphs:
    if "Q/WHB" in p.text and "Z037" in p.text:
        align = p.alignment
        new_text = p.text.replace("Z037", "Z043")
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
from PIL import Image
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
        # 竖版照片: 按高度约束, 避免撑高整行导致同排横图大面积留白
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
