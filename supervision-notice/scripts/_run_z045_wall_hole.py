# -*- coding: utf-8 -*-
"""生成 质量类 监理工程师通知单 Z045（含图版，3 图）
事由：宿舍楼外墙前期预留孔洞、脚手架连墙件洞口封堵质量问题
母本：监理工程师通知单模板（质量类）.docx（= Z037 字节副本，含图 2 页范式）
体例：沿 Z044（单倍行距 + snapToGrid=0 + 落款 4 段 + 竖版图高约束）
编号：扫 质量\ 实际最大号 Z044 → 接续 Z045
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
OUT = os.path.join(BASE, "质量", "监理工程师通知单Z045.docx")
PT14 = Pt(14)

# ---------- 源图归档 ----------
ARCH = os.path.join(BASE, "质量", "Z045_附图")
os.makedirs(ARCH, exist_ok=True)
SRC = [
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-11-01T09-04-09-760Z-f28a2a2d.jpg",
     "Z045-附图1_宿舍楼外墙预留孔洞及连墙件洞口封堵立面现状.jpg"),
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-11-01T09-04-09-768Z-edb0bdd9.jpg",
     "Z045-附图2_洞口封堵面层开裂表面不平整.jpg"),
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-11-01T09-04-09-771Z-ba7e36ef.jpg",
     "Z045-附图3_洞口封堵填充不密实成型观感差.jpg"),
]
IMGS = []
for s, name in SRC:
    d = os.path.join(ARCH, name)
    shutil.copyfile(s, d)
    IMGS.append(d)
    print("源图归档:", d)

# ---------- 正文 ----------
SUBJECT = "关于宿舍楼外墙预留孔洞及脚手架连墙件洞口封堵质量问题的通知"
INTRO = ("我方于2026年11月1日现场巡查发现，宿舍楼外墙前期预留孔洞、脚手架连墙件洞口封堵施工"
         "存在以下质量问题：")
PROBLEMS = [
    "1、外墙孔洞封堵后表面不平整，封堵面层存在明显开裂现象；",
    "2、洞口封堵填充不密实，封堵工艺不符合外墙防渗漏相关规范要求，后期极易产生外墙渗水隐患；",
    "3、封堵成型观感差，未按外墙修补专项工艺进行分层封堵、养护处理。",
]
SPEC = ("上述问题违反《建筑外墙防水工程技术规程》JGJ/T 235-2011、《混凝土结构工程施工质量验收规范》"
        "GB 50204-2015 关于外墙防水构造及混凝土结构外观质量的规定（条文号【待填】）。"
        "外墙孔洞封堵不密实、面层开裂将直接形成渗水通道，导致外墙抹灰、涂饰层空鼓、泛碱、脱落，"
        "若进入下道工序，渗漏返工范围及损失将进一步扩大。")

ORDERS = [
    "立即对现场所有外墙预留孔洞、连墙件洞口逐一排查统计，建立问题台账；",
    "对不合格封堵部位全部凿除返工，严格按“清理洞口→浇水湿润→支模→微膨胀抗渗混凝土分层填塞密实"
    "→养护→外墙防水加强处理”工艺施工，保证封堵密实、无裂缝、平整顺直，满足外墙防渗要求；",
    "返工完成后先行自检，自检合格后报项目监理机构复查验收，未验收合格不得进入外墙抹灰、涂饰工序；",
    "加强班组技术交底，同类洞口封堵必须样板先行，杜绝同类问题重复发生。",
]
CONSEQ = "若未按期整改到位，由此造成外墙渗漏、返工等一切质量后果及费用，由你单位承担。"
ISSUE_DATE = "2026年11月1日"

# ---------- 克隆母本 ----------
shutil.copyfile(TPL, OUT)
doc = Document(OUT)

changed = False
for p in doc.paragraphs:
    if "Q/WHB" in p.text and "Z037" in p.text:
        align = p.alignment
        new_text = p.text.replace("Z037", "Z045")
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
for th_ in trPr.findall(qn('w:trHeight')):
    trPr.remove(th_)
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
addp([(CONSEQ, False)], "L", indent_chars=2)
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
