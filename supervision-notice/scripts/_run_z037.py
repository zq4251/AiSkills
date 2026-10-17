# -*- coding: utf-8 -*-
"""生成 质量类 监理工程师通知单 Z037：
水泥搅拌桩区域土方回填未按设计要求每30cm分层回填压实
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gen_notice import build_notice, verify
from docx import Document

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量"
TPL = os.path.join(BASE, "监理工程师通知单Z036.docx")   # 最新同类单 = 版式锚点
OUT = os.path.join(BASE, "监理工程师通知单Z037.docx")

year = "2026年09月13日"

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
    issue_date=year,
    images=None,
)

print("OUT:", result)
verify(result)

# 回读校验
d = Document(result)
for p in d.paragraphs:
    if p.text.strip():
        print("P:", repr(p.text))
print("tables:", len(d.tables))
for pp in d.tables[0].rows[0].cells[0].paragraphs:
    if pp.text.strip():
        print("  C:", repr(pp.text))
