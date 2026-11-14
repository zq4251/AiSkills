# -*- coding: utf-8 -*-
"""A042 8#-1/8#-2 风雨连廊满堂架安全立网封闭不到位 —— 安全类含图单（正文 1 页 + 附图 1 页 = 2 页）
母本：安全\监理工程师通知单029.docx（含图黄金母本）
规范依据：仅引 GB 55023-2022 第4.4.4条第1款、第5款，并明确不符合 GB 55034-2022
"""
import sys, os, shutil, copy
sys.path.insert(0, r"C:\Users\张谦\AISkills\supervision-notice\scripts")
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from gen_notice import build_notice

ROOT = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全"
TPL = os.path.join(ROOT, "监理工程师通知单029.docx")
OUT = os.path.join(ROOT, "监理工程师通知单042.docx")
try:
    with open(OUT, "ab"):
        pass
except PermissionError:
    OUT = os.path.join(ROOT, "监理工程师通知单042_V2.docx")
    print("[WARN] 原名被占用，改存 _V2")

img_dir = os.path.join(ROOT, "A042_附图")
os.makedirs(img_dir, exist_ok=True)
IMG = os.path.join(img_dir, "A042-附图1_8-1风雨连廊满堂架安全立网未封闭到底_20261107.jpg")
IMG2 = os.path.join(img_dir, "A042-附图2_8-2风雨连廊满堂架安全立网未铺满_20261107.jpg")
for src, dst in [
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-11-07T08-27-38-978Z-207f869f.jpg", IMG),
    (r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-11-07T08-40-38-165Z-8c6a8219.jpg", IMG2),
]:
    if not os.path.isfile(dst):
        shutil.copyfile(src, dst)

RECIPIENT = "中交第三公路工程局有限公司"
SUBJECT = "关于8#-1、8#-2风雨连廊满堂架安全立网封闭不到位的整改通知"
INTRO = "2026年11月7日巡查，你部8#-1、8#-2风雨连廊满堂架存在："
PROBLEM = (
    "8#-1架体安全立网未封闭到底，8#-2架体立网布设不连续、未铺满，"
    "下部临空侧均存在贯通缺口，人员可随意进出，存在高处坠落、物体打击风险。"
)
SPEC = (
    "上述问题违反《施工脚手架通用规范》（GB 55023-2022）第4.4.4条第1款关于满堂支撑脚手架作业层"
    "应满铺脚手板、作业层边缘距结构外表面大于150mm时应采取防护措施的规定，及第5款关于作业脚手架"
    "底层脚手板应采取封闭措施的规定；此种做法亦不符合《建筑与市政施工现场安全卫生与职业健康通用规范》"
    "（GB 55034-2022）关于高处作业临空侧安全防护的要求。现责令你部立即整改。"
)
ORDERS = [
    "立即对8#-1、8#-2风雨连廊满堂架安全立网全面检查，未封闭到底、未铺满处逐跨补挂绷紧至底部通长连续封闭；补挂网片须为阻燃型合格产品并经核验，作业由持证架子工承担、人员系挂安全带；",
    "举一反三排查场内其余满堂架、外脚手架立网，整改后自检，于2026年11月8日17:00前报整改回复单（附整改前后照片）复查，未经复查合格不得进入下道工序。",
]
TAIL = (
    "你部为本通知单所列问题整改责任单位。我方于2026年11月8日复查，合格后方可销项。"
    "逾期未整改或整改不合格的，按合同约定及《施工管理违约处罚实施细则》处理并上报，责任由你部承担。"
)

build_notice(
    src_template=TPL, out_path=OUT, new_no="A042", old_no="A029",
    recipient=RECIPIENT, subject=SUBJECT, intro=INTRO,
    problem=PROBLEM + SPEC, orders=ORDERS,
    issue_date="2026年11月7日", images=[IMG, IMG2],
)

doc = Document(OUT)

# 后处理 1：提示行改安全类体例「附安全隐患图片」
for p in doc.paragraphs:
    if p.text.strip() == "下页附质量问题图片":
        for r in p.runs:
            r.text = ""
        r0 = p.runs[0] if p.runs else p.add_run()
        r0.text = "附安全隐患图片"
        r0.font.name = "宋体"; r0.font.size = Pt(10.5)
        rPr = r0._element.get_or_add_rPr()
        rF = rPr.find(qn('w:rFonts'))
        if rF is None:
            rF = OxmlElement('w:rFonts'); rPr.append(rF)
        rF.set(qn('w:eastAsia'), "宋体")
        p.paragraph_format.line_spacing = Pt(13)   # 提示行压缩行距，确保与注文同页

# 后处理 2：落款前插入整改责任尾段（克隆末条指令段，继承 22pt/宋体14pt/无缩进）
cell = doc.tables[0].rows[0].cells[0]
paras = cell.paragraphs
idx_sign = next(i for i, p in enumerate(paras) if "项目监理机构（盖章）" in p.text)
src_p = next(p for p in paras if p.text.startswith("二、"))
new_p = copy.deepcopy(src_p._p)
paras[idx_sign - 1]._p.addprevious(new_p)
tp = Paragraph(new_p, cell)
for r in tp.runs[1:]:
    r._element.getparent().remove(r._element)
tp.runs[0].text = TAIL

# 后处理 2b：删除落款前空段（单页正文所需）
cell0 = doc.tables[0].rows[0].cells[0]
ps0 = cell0.paragraphs
i_sign = next(i for i, q in enumerate(ps0) if "项目监理机构（盖章）" in q.text)
if i_sign > 0 and not ps0[i_sign - 1].text.strip():
    ps0[i_sign - 1]._p.getparent().remove(ps0[i_sign - 1]._p)
    print("已删落款前空段")

# 后处理 3：问题描述段与规范依据段拆分（母本 029 体例：两段各自缩进）
cell2 = doc.tables[0].rows[0].cells[0]
MARK = "上述问题违反"
for para in list(cell2.paragraphs):
    if MARK in para.text and para.text.strip().startswith("8#-1"):
        desc, spec = para.text.split(MARK, 1)
        for r in para.runs[1:]:
            r._element.getparent().remove(r._element)
        para.runs[0].text = desc.strip()
        new_p2 = copy.deepcopy(para._p)
        para._p.addnext(new_p2)
        p2 = Paragraph(new_p2, cell2)
        for r in p2.runs[1:]:
            r._element.getparent().remove(r._element)
        p2.runs[0].text = MARK + spec
        break

# 后处理 4：把「附安全隐患图片」提示行移到分页符之后（作为附图页页首标注），
# 使正文页仅含正文+注文，附图页含提示行+图片表，全篇 2 页
tip_p = next((q for q in doc.paragraphs if q.text.strip() == "附安全隐患图片"), None)
brk_p = None
for q in doc.paragraphs:
    if q._p.findall('.//' + qn('w:br')):
        for br in q._p.findall('.//' + qn('w:br')):
            if br.get(qn('w:type')) == 'page':
                brk_p = q; break
    if brk_p is not None: break
if tip_p is not None and brk_p is not None:
    brk_p._p.addnext(tip_p._p)
    print("提示行已移至分页符后")

doc.save(OUT)

if OUT.endswith("_V2.docx"):
    target = os.path.join(ROOT, "监理工程师通知单042.docx")
    try:
        shutil.copyfile(OUT, target)
        print("回填原名成功")
    except PermissionError:
        print("[WARN] 原名仍被占用，保留 _V2")
print("OK ->", OUT)
