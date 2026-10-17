# -*- coding: utf-8 -*-
"""生成 质量类 监理工程师通知单 Z037（附图版）：
关于5#综合楼一层梁板柱混凝土外观质量缺陷的质量问题
锚点：Z036（正文版式，最大有效号）；提示行/图片表范式：Z035/Z037原单范式
注意：原 Z037（水泥搅拌桩区域土方回填）已于 2026-09-14 撤销（文件入回收站+台账删行），
      最大有效号回落 Z036，本单按「实际最大号+1」复用 Z037。
"""
import sys, os, copy, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gen_notice import build_notice, verify, set_font
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量"
TPL = os.path.join(BASE, "监理工程师通知单Z036.docx")
OUT = os.path.join(BASE, "监理工程师通知单Z037.docx")

SRC_IMG = r"C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-09\480ace9d16555c4644cb3a59d6dc4367.jpg"

# 源图归档（微信 RWTemp 会被轮换清理）
ARCH = os.path.join(BASE, "Z037_附图")
os.makedirs(ARCH, exist_ok=True)
A1 = os.path.join(ARCH, "Z037-附图1_5#综合楼一层梁板柱混凝土外观.jpg")
shutil.copyfile(SRC_IMG, A1)
print("源图已归档:", A1)

SUBJECT = "关于5#综合楼一层梁板柱混凝土外观质量缺陷的质量问题"

INTRO = "我方现场巡视发现，5#综合楼一层梁板柱混凝土拆模后外观质量存在以下缺陷："

PROBLEM = (
    "梁底、板底及梁侧存在骨料外露、蜂窝麻面，表面不密实；"
    "梁板交接处遗留未清除的泡沫密封条形成夹渣；"
    "模板拼缝处漏浆、错台、色差明显，局部伴有裂缝。"
    "上述情形不符合《混凝土结构工程施工质量验收规范》GB 50204-2015 "
    "第 8.1.1 条、第 8.2.1 条关于现浇结构外观质量缺陷的规定，存在质量隐患。"
)

ORDERS = [
    "立即对5#综合楼一层梁板柱混凝土外观质量缺陷全面排查，"
    "形成书面清单及经审批的处理方案报项目监理机构；",
    "对蜂窝、麻面、骨料外露部位按 GB 50666-2011 规定凿除至密实基底，"
    "清理湿润后用高一级强度等级细石混凝土或聚合物砂浆分层压实抹平并养护；",
    "梁板交接处遗留的泡沫密封条等夹渣物全部清除，查明其对构件截面尺寸"
    "及钢筋保护层的影响，必要时会同设计单位确定处理方案；",
    "后续施工加强模板拼缝封堵与振捣控制，杜绝漏振、漏浆、错台；"
    "整改完成后组织自检并形成书面回复，报项目监理机构复查验收。",
]

ISSUE_DATE = "2026年09月15日"

result = build_notice(
    src_template=TPL,
    out_path=OUT,
    new_no="Z037",
    old_no="Z036",
    recipient="中交第三公路工程局有限公司",
    subject=SUBJECT,
    intro=INTRO,
    problem=PROBLEM,
    orders=ORDERS,
    issue_date=ISSUE_DATE,
    images=[A1],
)

# ---- 补提示行：注文段下接「下页附质量问题图片」（范式见 Z035，宋体10.5pt）----
d = Document(result)
note_p = None
for p in d.paragraphs:
    if "注：本表一式三份" in p.text:
        note_p = p
        break
assert note_p is not None, "未找到注文段"
new_p = copy.deepcopy(note_p._p)
for r in new_p.findall(qn('w:r')):
    new_p.remove(r)
note_p._p.addnext(new_p)
from docx.text.paragraph import Paragraph
wrap = Paragraph(new_p, note_p._parent)
set_font(wrap.add_run("下页附质量问题图片"), size=Pt(10.5))
d.save(result)

print("OUT:", result)
verify(result)

# ---- 回读校验 ----
d2 = Document(result)
print("tables:", len(d2.tables))
no = ""
for p in d2.paragraphs:
    if "Q/WHB" in p.text:
        no = p.text.strip()
print("编号:", no)
cell = d2.tables[0].rows[0].cells[0]
print("正文段落数:", len(cell.paragraphs))
for p in cell.paragraphs:
    print("   >", p.text[:60])
t1 = d2.tables[1]
print("图片表 rows=%d cols=%d" % (len(t1.rows), len(t1.columns)))
for row in t1.rows:
    for ci, c in enumerate(row.cells):
        print("   c%d txt=%s imgs=%d" % (
            ci, [x.text for x in c.paragraphs if x.text.strip()],
            len(c._element.findall('.//' + qn('w:drawing')))))
