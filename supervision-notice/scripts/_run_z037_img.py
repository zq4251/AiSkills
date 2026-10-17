# -*- coding: utf-8 -*-
"""生成 质量类 监理工程师通知单 Z037 附图版：
水泥搅拌桩区域土方回填未按设计要求每30cm分层回填压实（附图1张页）
锚点：Z036（正文版式）；提示行/图片表范式：Z035（含图单）
"""
import sys, os, copy, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gen_notice import build_notice, verify, set_font, FONT
from docx import Document
from docx.shared import Pt, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量"
TPL = os.path.join(BASE, "监理工程师通知单Z036.docx")
OUT = os.path.join(BASE, "监理工程师通知单Z037.docx")

IMG1 = r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-09-13T08-11-29-898Z-40e9dd1b.jpg"
IMG2 = r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-09-13T08-11-29-904Z-b7a81ae0.jpg"

# 源图归档（剪贴板目录会被轮换清理，归档一份备查）
ARCH = os.path.join(BASE, "Z037_附图")
os.makedirs(ARCH, exist_ok=True)
A1 = os.path.join(ARCH, "Z037-附图1_水泥搅拌桩区域土方回填.jpg")
A2 = os.path.join(ARCH, "Z037-附图2_水泥搅拌桩区域回填土堆置.jpg")
shutil.copyfile(IMG1, A1)
shutil.copyfile(IMG2, A2)

result = build_notice(
    src_template=TPL,
    out_path=OUT,
    new_no="Z037",
    old_no="Z036",
    recipient="中交第三公路工程局有限公司",
    subject="关于水泥搅拌桩区域土方回填未按设计要求分层回填压实的质量问题",
    intro="我方在现场巡视检查时发现，水泥搅拌桩区域土方回填施工存在以下质量问题：",
    problem=(
        "水泥搅拌桩区域土方回填施工中，未按设计要求每30cm分层回填、分层压实，"
        "存在分层厚度过大、压实不到位即行上层回填的情形。上述做法不符合"
        "《建筑地基基础工程施工质量验收标准》GB 50202-2018 中土方回填分层厚度"
        "及压实系数应符合设计要求的施工与验收规定；若任其发展，易造成回填区域沉降，"
        "引发地坪开裂及地面沉陷等质量隐患。"
    ),
    orders=[
        "立即停止水泥搅拌桩区域土方回填施工作业，整改并报项目监理机构复查验收合格后方可恢复施工。",
        "已回填未按每30cm分层压实的部位全部挖除返工，严格按设计要求分层回填、分层压实，压实系数须满足设计要求。",
        "后续每层回填压实完成后必须报项目监理机构分层验收，未经签认不得进行上层回填；压实度按规范频次取样检测，不合格不得进入下道工序。",
        "组织作业班组开展回填施工技术交底，明确分层厚度、夯实机具、压实遍数及压实度检测要求。",
        "整改完成后组织自检并报请项目监理机构复查验收，同步补报分层压实记录及压实度检测资料。",
    ],
    issue_date="2026年09月13日",
    images=[A1, A2],
)

# ---- 补提示行：注文段下接「下页附质量问题图片」（范式见 Z035，宋体10.5pt）----
d = Document(result)
body = d.element.body
note_p = None
for p in d.paragraphs:
    if "注：本表一式三份" in p.text:
        note_p = p
        break
assert note_p is not None, "未找到注文段"
new_p = copy.deepcopy(note_p._p)
# 清掉克隆段内所有 run（避免残留无字号的空 run 与 Z035 范式不一致）
for r in new_p.findall(qn('w:r')):
    new_p.remove(r)
note_p._p.addnext(new_p)
# 用 python-docx 包装写文字，保证字体显式 10.5pt
from docx.text.paragraph import Paragraph
wrap = Paragraph(new_p, note_p._parent)
set_font(wrap.add_run("下页附质量问题图片"), size=Pt(10.5))
d.save(result)

print("OUT:", result)
verify(result)

# ---- 回读校验 ----
d2 = Document(result)
print("tables:", len(d2.tables))
for i, p in enumerate(d2.paragraphs):
    if p.text.strip():
        r = p.runs[0] if p.runs else None
        print("  P%d %r size=%s" % (i, p.text[:40], (r.font.size.pt if r and r.font.size else None)))
t1 = d2.tables[1]
print("图片表 rows=%d cols=%d" % (len(t1.rows), len(t1.columns)))
for row in t1.rows:
    for ci, c in enumerate(row.cells):
        exts = c._element.findall('.//' + qn('wp:extent'))
        print("   c%d txt=%s imgs=%d w_in=%s" % (
            ci, [x.text for x in c.paragraphs if x.text.strip()],
            len(c._element.findall('.//' + qn('w:drawing'))),
            [round(int(e.get('cx')) / 914400, 2) for e in exts]))
