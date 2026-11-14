# -*- coding: utf-8 -*-
"""生成 质量类 监理工程师通知单 Z042（含图版）
事由：8-5#宿舍楼进场设备未经验收擅自开箱
母本：监理工程师通知单模板（质量类）.docx（= Z037 字节副本，含图 2 页范式）
编号：扫描 质量\ 实际最大号 Z041 → 接续 Z042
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
LS22 = Pt(22)

# ---------- 源图归档 ----------
ARCH = os.path.join(BASE, "质量", "Z042_附图")
os.makedirs(ARCH, exist_ok=True)
SRC = [
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-10-17T14-35-39-664Z-d1bec17f.jpg",
     "Z042-附图1_8-5#宿舍楼设备木箱到货未报验.jpg"),
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-10-17T14-35-39-657Z-5377b8de.jpg",
     "Z042-附图2_8-5#宿舍楼设备擅自开箱拆包散放.jpg"),
]
IMGS = []
for s, name in SRC:
    d = os.path.join(ARCH, name)
    shutil.copyfile(s, d)
    IMGS.append(d)
    print("源图归档:", d)

# ---------- 正文 ----------
SUBJECT = "关于8-5#宿舍楼设备未经验收擅自开箱的质量问题"
INTRO = "我方现场巡视检查时发现，8-5#宿舍楼进场设备（木箱包装）未办理进场报验及开箱验收手续即被擅自拆包，存在以下问题："
PROBLEMS = [
    "1、该批设备到货后未提交《材料/构配件/设备进场报验单》及出厂合格证、装箱单等质量证明资料，未办理进场报验手续即行卸车堆放；",
    "2、木箱（箱体标识为“7CK”）未在监理人员见证下开箱，包装已被擅自拆开，箱内设备部件及随机文件未经清点核验；",
    "3、开箱无各参与方共同在场，未形成进场验收记录及影像资料，设备名称、规格型号、数量及外观质量均无法追溯；",
    "4、拆包后的设备部件直接置于楼层水泥地面，未垫木架空、未覆盖防潮，与塑料布、纸箱等包装杂物混放，存在锈蚀、变形、划伤及部件缺失风险。",
]
SPEC = ("上述情形不符合《黄石二中新校区（一期）建设项目材料、设备进场管理办法》第三条“先检后用”原则、"
        "第十五条、第十八条的规定，亦不符合《建设工程质量管理条例》第二十九条未经检验不得使用的规定。")

ORDERS = [
    "立即停止该批设备的开箱、拆包及安装作业，已拆包部件保持原状就地隔离存放，悬挂“待检”标识，未经项目监理机构查验前严禁安装使用；",
    "3日内补报《材料/构配件/设备进场报验单》，随附出厂合格证、装箱单、产品说明书、型式检验报告及《品牌确认单》等资料，报项目监理机构审核；",
    "由施工单位组织，建设、代建、监理、跟踪审计及供货方共同逐箱开箱验收，核对名称、规格型号、数量、外观质量与随机文件，形成验收记录并留存影像，合格前不得转入安装工序；",
    "拆包散放部件移至干燥平整的室内库房，垫木架空、覆盖防潮，按部位分类码放并设置标识牌；整改完成后组织自检并形成书面回复，报项目监理机构复查验收。",
]
ISSUE_DATE = "2026年10月18日"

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

# 清注文段之后所有兄弟元素（含残留提示行/空段/分页符），再重排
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

# 删顶部空段（标题与工程名称之间）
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
    p.paragraph_format.line_spacing = 1.0   # 单倍行距（2026-10-17 用户裁定，替代原固定 22 磅）
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    # 关键：文档启用中文网格(docGrid)，不关闭 snapToGrid 则单倍行距会被吸附到 31.2pt 网格行高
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
cn = "一二三四五六七八九十"
for i, od in enumerate(ORDERS):
    addp([(f"{cn[i]}、{od}", False)], "L")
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
for p in d2.paragraphs[:4]:
    if p.text.strip():
        print("HDR:", p.text.strip())
print("正文段落数(主表内):", len([x for x in d2.tables[0].rows[0].cells[0].paragraphs if x.text.strip()]))
