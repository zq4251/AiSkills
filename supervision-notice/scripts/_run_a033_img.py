# -*- coding: utf-8 -*-
"""A033 安全类监理通知单（含图第二版）— 12 张图，每页 4 图（2×2），每图带隐患描述"""
import sys, os, shutil, copy
sys.path.insert(0, r"C:\Users\张谦\AISkills\supervision-notice\scripts")
from gen_notice import build_notice
from docx import Document
from docx.shared import Pt, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from PIL import Image

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全"
SRC = os.path.join(BASE, "监理工程师通知单028.docx")
OUT = os.path.join(BASE, "监理工程师通知单033.docx")
BAK = os.path.join(BASE, "A033_备份_无图_20261021.docx")
TMP = os.path.join(BASE, "_tmp_A033.docx")
IMGDIR = os.path.join(BASE, "A033_附图")

# 备份无图版（第一版）
if os.path.isfile(OUT) and not os.path.isfile(BAK):
    shutil.copyfile(OUT, BAK)
    print("backup ->", BAK)

intro = ("我方于2026年10月20日联合代建单位、施工单位开展质量安全周检查，"
         "检查范围包括施工现场、宿舍区及室外工程，现场发现下列安全隐患：")
problem = ("上述问题违反《建筑施工高处作业安全技术规范》（JGJ 80-2016）、"
           "《施工现场临时用电安全技术规范》（JGJ 46-2005）、"
           "《扣件式钢管脚手架安全技术规范》（JGJ 130-2011）、"
           "《建设工程施工现场消防安全技术规范》（GB 50720-2011）相关规定，"
           "存在高处坠落、触电、火灾及坠物打击风险。")
hazards = [
    "一、3#教学楼五层临边未设置防护栏杆；",
    "二、5#综合楼北侧一层地面积水；",
    "三、5#综合楼东侧外脚手架密目式安全立网未封闭；",
    "四、8-2#宿舍楼二层二级配电箱连续5天未巡查；",
    "五、8-3#宿舍楼二层二级配电箱连续2天未巡查；",
    "六、8-3#宿舍楼二层二级配电箱存在一闸多机；",
    "七、8-4#宿舍楼一层楼梯动火作业，焊渣坠落区电线拖地未挂起；",
    "八、8-4#宿舍楼二层配电箱违规放置；",
    "九、室外工程绿化单位临时架空电缆高度不足；",
    "十、室外工程绿化单位电缆线拖地；",
    "十一、外墙密目式安全立网两侧未封闭；",
    "十二、水平安全绳（生命绳）主绳系挂于同一吊环。",
]
orders = [
    "立即停止隐患部位作业，3#教学楼五层补设临边防护栏杆，外墙及5#综合楼东侧密目式安全立网全封闭，水平安全绳主绳分设独立可靠挂点，经项目监理机构验收合格后方可作业；",
    "临时用电全面整改，配电箱落实一机一闸一漏一箱、专人负责并加锁，巡查记录按日填写，线缆一律架空或穿管保护，严禁拖地及置于积水区域，5#综合楼北侧一层积水即时排除；",
    "动火作业执行审批与专人监护制度，焊渣坠落区清除可燃物并与电线隔离，配足灭火器材；配电箱按规范位置设置，不得违规放置；",
    "定人定责，重大安全隐患立即整改，其余问题2日内整改完成，整改完成后组织自检并书面回复，报请项目监理机构复查验收。",
]

build_notice(SRC, TMP, "A033", "A028",
             "中交第三公路工程局有限公司",
             "关于2026年10月20日质量安全周检查发现安全隐患的整改通知",
             intro, problem, orders, "2026年10月21日", images=None)

# 插入隐患条目段（位于规范段之前）
d = Document(TMP)
cell = d.tables[0].rows[0].cells[0]
tgt = None
for p in cell.paragraphs:
    if p.text.strip().startswith("上述问题违反"):
        tgt = p; break

def set_font(run, size=Pt(14), bold=False):
    run.font.name = "宋体"; run.font.size = size; run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rF = rPr.find(qn('w:rFonts'))
    if rF is None:
        rF = OxmlElement('w:rFonts'); rPr.append(rF)
    rF.set(qn('w:eastAsia'), "宋体"); rF.set(qn('w:ascii'), "宋体"); rF.set(qn('w:hAnsi'), "宋体")

for h in hazards:
    new_p = OxmlElement('w:p')
    tgt._p.addprevious(new_p)
    p = Paragraph(new_p, cell)
    p.paragraph_format.line_spacing = Pt(22)
    set_font(p.add_run(h))

# ---- 注文段后：提示行 + 分页 + 3×图片表（每页 2×2=4 图）----
body = d.element.body
note_p = None
for el in body:
    if el.tag == qn('w:p') and '注：本表一式三份' in ''.join(el.itertext()):
        note_p = el; break
for el in list(note_p.itersiblings()):
    if el.tag == qn('w:sectPr'):
        break
    el.getparent().remove(el)

tip_el = copy.deepcopy(note_p)
for _r in tip_el.findall(qn('w:r')):
    tip_el.remove(_r)
note_p.addnext(tip_el)
tip_p = Paragraph(tip_el, d._body)
set_font(tip_p.add_run("下页附安全隐患现场照片"), size=Pt(10.5))

def pagebreak_after(anchor_el):
    p_el = OxmlElement('w:p')
    r = OxmlElement('w:r'); br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page'); r.append(br); p_el.append(r)
    anchor_el.addnext(p_el)
    return p_el

pagebreak_after(tip_el)

CAP = [
    "3#教学楼五层无临边防护栏",
    "5#综合楼北侧一层地面积水",
    "5#综合楼东侧外架未封闭",
    "8-2#宿舍楼二层二级配电箱5天未巡查",
    "8-3#宿舍楼二层二级配电箱2天未巡查",
    "8-3#宿舍楼二层二级配电箱存在一闸多机",
    "8-4#宿舍楼一层中间楼梯动火作业焊渣坠落区距电线过近、电线未挂起拖地",
    "8-4#宿舍楼二层配电箱违规放置",
    "室外工程绿化单位临时架空电缆线高度不达标",
    "室外工程绿化单位电缆线拖地",
    "外墙密目式安全立网两侧未做封闭",
    "安全绳主绳设置在同一个吊环",
]
IMGS = [os.path.join(IMGDIR, "035-图%02d.jpeg" % i) for i in range(1, 13)]
for f in IMGS:
    assert os.path.isfile(f), f

COLW = Cm(7.32)
IMGW_MAX = 6.6  # cm

def add_pic_table(anchor_el, idxs):
    tbl = d.add_table(rows=2, cols=2)
    tbl.style = 'Table Grid'
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for k, i in enumerate(idxs):
        r, c = k // 2, k % 2
        cc = tbl.rows[r].cells[c]
        cc.width = COLW
        for pp in list(cc.paragraphs):
            pp._p.getparent().remove(pp._p)
        # 图注段
        pl = cc.add_paragraph(); pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pl.paragraph_format.space_after = Pt(2)
        set_font(pl.add_run("图%d " % (i + 1)), size=Pt(10.5), bold=True)
        set_font(pl.add_run(CAP[i]), size=Pt(10.5))
        # 图片段
        pi = cc.add_paragraph(); pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pi.paragraph_format.space_after = Pt(2)
        im = Image.open(IMGS[i]); ratio = im.size[0] / im.size[1]
        w = min(IMGW_MAX, 10.4 * ratio)
        pi.add_run().add_picture(IMGS[i], width=Cm(w))
    # 表格插到锚点之后
    anchor_el.addnext(tbl._tbl)
    return tbl._tbl

# 表格必须插在分页符之后（body 顺序：提示行 → 分页段 → 表1 → 分页段 → 表2 → 分页段 → 表3）
anchor = tip_el
# 取提示行后的分页段
pb1 = anchor.getnext()
t1 = add_pic_table(pb1, [0, 1, 2, 3])
pb2 = pagebreak_after(t1)
t2 = add_pic_table(pb2, [4, 5, 6, 7])
pb3 = pagebreak_after(t2)
t3 = add_pic_table(pb3, [8, 9, 10, 11])

OUT_ALT = os.path.join(BASE, "监理工程师通知单033_含图.docx")
try:
    d.save(OUT)
    out_final = OUT
except PermissionError:
    d.save(OUT_ALT)
    out_final = OUT_ALT
print("saved", out_final)
if os.path.isfile(TMP):
    os.remove(TMP)
OUT = out_final

# 校验
dd = Document(OUT)
blip = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
imgs = len(dd.element.body.findall('.//' + blip))
print("tables:", len(dd.tables), "images:", imgs)
