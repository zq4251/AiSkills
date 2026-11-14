# -*- coding: utf-8 -*-
"""A034 安全类监理通知单 — 2026 年 10 月 23 日安全生产专家现场检查（12 项隐患 / 含图 4 张）
母本：监理工程师通知单033.docx（最新安全类，规范表述已按 GB 55034/55023、JGJ/T 46-2024 更新）
"""
import sys
sys.path.insert(0, r"C:\Users\张谦\AISkills\supervision-notice\scripts")
from gen_notice import build_notice, verify
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全"
SRC = BASE + r"\监理工程师通知单033.docx"
OUT = BASE + r"\监理工程师通知单034.docx"
IMGDIR = BASE + r"\A034_附图"

intro = ("我方于2026年10月23日配合安全生产专家对施工现场进行检查，检查范围包括室外场地、"
         "5#综合楼、7号楼与8-1#楼之间管网区域及8-4#宿舍楼，现场发现下列安全隐患：")

problem = ("上述问题违反《建筑与市政施工现场安全卫生与职业健康通用规范》（GB 55034-2022）、"
           "《施工脚手架通用规范》（GB 55023-2022）、《建筑与市政工程施工现场临时用电安全技术标准》"
           "（JGJ/T 46-2024）、《建筑施工高处作业安全技术规范》（JGJ 80-2016）、"
           "《建设工程施工现场消防安全技术标准》（GB/T 50720-2011）及项目文明施工管理相关规定，"
           "存在高处坠落、触电、火灾、车辆伤害及扬尘污染风险。")

hazards = [
    "一、施工现场三级配电箱雨天无防护，电线地面堆放未架高；",
    "二、施工现场大面积裸土未覆盖；",
    "三、施工现场建筑材料堆放零乱，生活垃圾及杂物未清理；",
    "四、5#综合楼门前道路车辆带泥上路，无专人及时清理；",
    "五、5#综合楼五层高处作业人员系挂安全带未扣紧安全扣；",
    "六、5#综合楼六层脚手架作业平台踏板未满铺；",
    "七、5#综合楼临时电线搭接不符规范，未架高、未设支撑；",
    "八、5#综合楼五层窗边外墙作业通道无防护，脚手架不牢、两侧无扶手；",
    "九、7号楼与8-1#楼之间排水管直接向路面排水，未设排水沟；",
    "十、8-4#宿舍楼五层三级配电箱电线被大量易燃塑料膜覆盖；",
    "十一、8-4#宿舍楼电梯井道高处作业脚手架未满铺；",
    "十二、8-4#宿舍楼各层楼梯休息平台落地窗无任何防护措施。",
    "十三、8-4#宿舍楼六层电梯井作业人员安全帽未正确佩戴、安全带单钩，操作平台未满铺；",
]

orders = [
    "立即停止8-4#宿舍楼楼梯休息平台落地窗部位作业，按专家意见停工整改：各层平台落地窗洞口设置不低于1.2m双道防护栏杆及180mm挡脚板或予封闭，验收合格后方可复工；其余临边、洞口及临时通道同步补设防护、加设扶手；",
    "脚手架与高处作业：5#综合楼六层、8-4#宿舍楼电梯井道作业层补齐脚手板，满铺铺稳、绑扎牢固、消除探头板，外侧密目式安全立网封闭；安全帽须系紧下颏带，安全带一律双钩高挂低用并扣紧安全扣，严禁使用单钩，设专人监护；",
    "临时用电：三级配电箱入箱加锁并设防雨防砸棚，落实一机一闸一漏一箱；线缆架空或绝缘挂钩固定，过路加硬质套管，严禁拖地及未架高搭接；8-4#宿舍楼五层配电箱周边易燃塑料膜立即清除，箱体2m内禁堆可燃物，配足灭火器材；",
    "文明施工：裸土密目网全覆盖或绿化固化，道路出入口专人冲洗保洁，排水管接长接入排水沟，材料分区码放并挂标识牌，垃圾杂物当日清运；以上问题定人定责，重大隐患立即停工整改，其余3日内完成，自检后书面回复，报请项目监理机构复查验收。",
]

import glob
# 附图按「序号NN」字典序排序，图N 编号自动生成；后续新增照片只需放入该目录
images = sorted(glob.glob(IMGDIR + r"\A034-序号*.jpg"))
assert images, "附图目录为空"
print("附图数:", len(images))
for _im in images:
    print("  ", _im.rsplit("\\", 1)[-1])

build_notice(SRC, OUT, "A034", "A033",
             "中交第三公路工程局有限公司",
             "关于2026年10月23日安全生产专家现场检查发现安全隐患的整改通知",
             intro, problem, orders, "2026年10月23日", images=images)

# 隐患条目段插入（无首行缩进，接在引言段之后、规范段之前）
d = Document(OUT)
cell = d.tables[0].rows[0].cells[0]
tgt = None
for p in cell.paragraphs:
    if p.text.strip().startswith("上述问题违反"):
        tgt = p
        break
assert tgt is not None, "未定位到规范段"

for h in hazards:
    new_p = OxmlElement('w:p')
    tgt._p.addprevious(new_p)
    p = Paragraph(new_p, cell)
    p.paragraph_format.line_spacing = Pt(22)
    run = p.add_run(h)
    run.font.name = "宋体"
    run.font.size = Pt(14)
    rPr = run._element.get_or_add_rPr()
    rF = rPr.find(qn('w:rFonts'))
    if rF is None:
        rF = OxmlElement('w:rFonts')
        rPr.append(rF)
    for a in ('w:eastAsia', 'w:ascii', 'w:hAnsi'):
        rF.set(qn(a), "宋体")

d.save(OUT)

# 跨页单行高校准：正文 2 页时，atLeast 11000 会把第 2 页表格拉成整页大空框，
# 改为按内容自适应（hRule=auto），使第 2 页续页表格紧随内容、落款紧跟，不产生空白框
d3 = Document(OUT)
tr = d3.tables[0].rows[0]._tr
trPr = tr.get_or_add_trPr()
for th in trPr.findall(qn('w:trHeight')):
    trPr.remove(th)
th = OxmlElement('w:trHeight')
th.set(qn('w:val'), '0')
th.set(qn('w:hRule'), 'auto')
trPr.insert(0, th)

# 落款日期后补 1 个 22pt 空段：hRule=auto 时表格底边紧贴日期，需留出 22pt 余量（不贴框线）
cell3 = d3.tables[0].rows[0].cells[0]
tail = cell3.add_paragraph()
tail.paragraph_format.line_spacing = Pt(22)
trun = tail.add_run("")
trun.font.name = "宋体"
trun.font.size = Pt(14)

d3.save(OUT)

# 附图分页均衡：图片表默认单表连续排版，竖图会占满整行，导致「末页只剩 1 张图」。
# 按每 2 行（4 图）拆表并显式插入分页符，使每页图数均衡（7 图 → 4+3）。
if len(images) > 4:
    import copy as _cp
    d4 = Document(OUT)
    _tbl = d4.tables[1]._tbl
    _trs = _tbl.findall(qn('w:tr'))
    GROUP = 2
    _groups = [_trs[i:i + GROUP] for i in range(0, len(_trs), GROUP)]
    if len(_groups) > 1:
        _anchor = _tbl
        for gi, g in enumerate(_groups):
            clone = _cp.deepcopy(_tbl)
            for tr in clone.findall(qn('w:tr')):
                clone.remove(tr)
            for tr in g:
                clone.append(_cp.deepcopy(tr))
            if gi > 0:
                pg = OxmlElement('w:p')
                rr = OxmlElement('w:r')
                bb = OxmlElement('w:br')
                bb.set(qn('w:type'), 'page')
                rr.append(bb)
                pg.append(rr)
                _anchor.addprevious(pg)
            _anchor.addprevious(clone)
        _tbl.getparent().remove(_tbl)
        d4.save(OUT)
        print("图片表已拆为", len(_groups), "段分页")

print("saved", OUT)
verify(OUT)

# 缩进复核：应缩进的段 = 以「我方于」「上述问题违反」开头
d2 = Document(OUT)
bad = []
for p in d2.tables[0].rows[0].cells[0].paragraphs:
    t = p.text.strip()
    if not t:
        continue
    has_ind = p._p.find(qn('w:pPr')) is not None and p._p.find(qn('w:pPr')).find(qn('w:ind')) is not None
    should = t.startswith("我方于") or t.startswith("上述问题违反")
    if bool(has_ind) != should:
        bad.append((t[:20], has_ind, should))
print("缩进异常段数:", len(bad))
for b in bad:
    print("  ", b)
