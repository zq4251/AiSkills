# -*- coding: utf-8 -*-
"""A033 安全类监理通知单（第一版）— 取自周检查记录表035 安全类12条"""
import sys, os
sys.path.insert(0, r"C:\Users\张谦\AISkills\supervision-notice\scripts")
from gen_notice import build_notice, verify
from docx import Document
from docx.oxml.ns import qn

SRC = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全\监理工程师通知单028.docx"
OUT = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全\监理工程师通知单033.docx"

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

build_notice(SRC, OUT, "A033", "A028",
             "中交第三公路工程局有限公司",
             "关于2026年10月20日质量安全周检查发现安全隐患的整改通知",
             intro, problem, orders, "2026年10月21日", images=None)

# 隐患条目单独插入（build_notice 只支持单段 problem，这里按条目段重建）
d = Document(OUT)
cell = d.tables[0].rows[0].cells[0]
paras = cell.paragraphs
# 定位 problem 段（以"上述问题违反"开头），在其前插入隐患条目
tgt = None
for p in paras:
    if p.text.strip().startswith("上述问题违反"):
        tgt = p; break
from docx.shared import Pt
from docx.oxml import OxmlElement
def set_font(run, size=Pt(14)):
    run.font.name = "宋体"; run.font.size = size
    rPr = run._element.get_or_add_rPr()
    rF = rPr.find(qn('w:rFonts'))
    if rF is None:
        rF = OxmlElement('w:rFonts'); rPr.append(rF)
    rF.set(qn('w:eastAsia'), "宋体"); rF.set(qn('w:ascii'), "宋体"); rF.set(qn('w:hAnsi'), "宋体")

for h in hazards:
    new_p = OxmlElement('w:p')
    tgt._p.addprevious(new_p)
    from docx.text.paragraph import Paragraph
    p = Paragraph(new_p, cell)
    p.paragraph_format.line_spacing = Pt(22)
    set_font(p.add_run(h))

d.save(OUT)
print("saved", OUT)
verify(OUT)
