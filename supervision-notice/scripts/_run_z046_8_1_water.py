# -*- coding: utf-8 -*-
"""生成 质量类 监理工程师通知单 Z046（含图版，3 图）—— V2 补齐管根渗水范围后重拟
事由：宿舍楼楼地面闭水试验渗漏及管根渗水问题
母本：监理工程师通知单模板（质量类）.docx（= Z037 字节副本，含图 2 页范式）
体例：沿 Z045/Z044（单倍行距 + snapToGrid=0 + 落款 4 段 + 竖版图高约束）
编号：扫 质量 目录实际最大号 Z045 → 接续 Z046（未签发、未登记台账，原稿备份后覆盖）
附图：3 张（8-1#四层楼地面、8-3#四层管根、8-4#六层管根）
规范：仅引《建筑与市政工程防水通用规范》GB 55030-2022（清单=现行/已核验）；条文号【待填】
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
OUT = os.path.join(BASE, "质量", "监理工程师通知单Z046.docx")
BAK = os.path.join(BASE, "质量", "监理工程师通知单Z046_备份_20261105_补图前.docx")
PT14 = Pt(14)
NEW_NO, OLD_NO = "Z046", "Z037"

if os.path.isfile(OUT) and not os.path.isfile(BAK):
    shutil.copyfile(OUT, BAK)
    print("原稿备份:", BAK)

# ---------- 源图归档 ----------
ARCH = os.path.join(BASE, "质量", "Z046_附图")
os.makedirs(ARCH, exist_ok=True)
SRC = [
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-11-05T01-20-28-749Z-09f151f8.jpg",
     "Z046-附图1_8-1宿舍楼四层楼地面渗漏.jpg",
     "图1　8-1#宿舍楼四层楼地面渗漏"),
    (r"C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-11\5906122c01e3b41f55b9fec8ba9463b2.jpg",
     "Z046-附图2_8-3宿舍楼四层管根渗水.jpg",
     "图2　8-3#宿舍楼四层管根渗水"),
    (r"C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-11\74e574647b670f1807c8ca6cffbd96d0\eee44b39eae3d4e2d5a4ca174672a22a.jpg",
     "Z046-附图3_8-4宿舍楼六层管根渗水.jpg",
     "图3　8-4#宿舍楼六层管根渗水"),
]
IMGS, LABELS = [], []
for s, name, lab in SRC:
    d = os.path.join(ARCH, name)
    shutil.copyfile(s, d)
    IMGS.append(d)
    LABELS.append(lab)
    print("源图归档:", d)

# ---------- 正文 ----------
SUBJECT = "关于宿舍楼楼地面防水闭水试验渗漏及管根渗水问题的整改通知"
INTRO = ("我方于近期对宿舍区楼地面防水闭水试验跟踪检查，结合历次试验结果及各栋渗漏报验情况，"
         "发现以下质量问题：")
PROBLEMS = [
    "1、宿舍区历次闭水试验均发现较多房间渗漏，问题重复发生，前期整改未从根本上消除隐患；",
    "2、本次8-1#宿舍楼五层楼地面闭水试验，共15间房间渗漏，具体部位以逐间复核记录为准；",
    "3、8-3#宿舍楼四层、8-4#宿舍楼六层均发现管道穿楼板管根渗水，集中于管根节点，"
    "封堵及防水附加层处理不到位。",
]
SPEC = ("上述问题违反《建筑与市政工程防水通用规范》GB 55030-2022 关于防渗漏性能及细部构造的规定"
        "（条文号【待填】）。历次试验反复渗漏，表明防水层施工及细部构造处理存在系统性缺陷，"
        "原因尚未查清。")

ORDERS = [
    "立即对上述8-1#楼15间渗漏房间及8-3#、8-4#管根渗水部位逐间逐处复核，查明点位、范围及"
    "下层顶板洇水情况，形成渗漏清单及平面示意图，于【待填】日内报项目监理机构；",
    "全面查找渗漏原因：自基层处理、防水层厚度与搭接、管根及地漏等节点封堵与附加层、阴阳角附加层、"
    "闭水试验水位与蓄水时长等逐项排查，形成书面原因分析报告，"
    "不得以“个别现象”“施工误差”笼统结论；",
    "原因查清后编制专项整改方案报审：管根凿除至结构层，清理浮浆并密封处理后按规范增设防水附加层；"
    "楼地面防水层铲除至基层重做，严禁局部点补；其余楼栋历次渗漏房间一并排查，建台账逐间销项；",
    "整改完成后重新闭水试验，合格并经项目监理机构复查验收后方可进入下道工序；擅自覆盖的一律返工。",
]
CONSEQ = ("若未按期整改到位，由此造成返工、工期延误等一切质量后果及费用，由你单位承担。")
ISSUE_DATE = "2026年11月5日"

# ---------- 克隆母本 ----------
shutil.copyfile(TPL, OUT)
doc = Document(OUT)

changed = False
for p in doc.paragraphs:
    if "Q/WHB" in p.text and OLD_NO in p.text:
        align = p.alignment
        new_text = p.text.replace(OLD_NO, NEW_NO)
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
p_sign = addp([("项目监理机构（盖章）", False)], "R", right=880, right_chars=419)
p_sign.paragraph_format.space_before = Pt(10)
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
    pl.paragraph_format.space_before = Pt(2)
    set_font(pl.add_run(LABELS[k]), size=Pt(10.5), bold=True)
    pi = c.add_paragraph(); pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
    w_px, h_px = Image.open(img).size
    run = pi.add_run()
    if h_px > w_px * 1.15:
        run.add_picture(img, height=Inches(2.95))
    else:
        run.add_picture(img, width=Inches(2.7))

for row in tbl.rows:
    trPr2 = row._tr.get_or_add_trPr()
    cs = OxmlElement('w:cantSplit')
    trPr2.append(cs)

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
