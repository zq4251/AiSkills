# -*- coding: utf-8 -*-
"""A036 安全类监理通知单 — 关于施工现场临时用电专项安全检查（14 项 / 附图 12 张）
母本：监理工程师通知单035.docx（安全类最新，1.6MB 含图 2 页版式）
遵循：正文文字全部来自用户提供文本（verbatim，不增删改写）
"""
import os, shutil, hashlib, copy
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全"
SRC = BASE + r"\监理工程师通知单035.docx"
OUT = BASE + r"\监理工程师通知单036.docx"
IMGSRC = r"C:\Users\张谦\Desktop\事由：关于施工现场临时用电专项安全检查相关事宜"
IMGDIR = BASE + r"\A036_附图"

NEW_NO, OLD_NO = "A036", "A035"
ISSUE_DATE = "2026年10月28日"
SUBJECT = "关于施工现场临时用电专项安全检查相关事宜"

BODY = [
    ("intro", "我方于2026年10月28日对本项目施工现场临时用电开展专项安全检查，经现场核查，发现施工现场临时用电存在多项安全隐患，不符合《施工现场临时用电安全技术规范》（JGJ46-2024）及项目临时用电专项方案要求，具体问题汇总如下："),
    ("h", "一、箱变设备安全隐患"),
    ("p", "1、箱变防护栏杆设置规范高度应不低于1.7m，现场防护栏杆封闭不完整、存在空缺缺口，且箱变周边违规堆放施工材料，占用安全防护区域，存在设备碰撞、人员误入风险。"),
    ("p", "2、箱变接地扁钢焊接接头位置未涂刷防腐防锈涂层，长期外露易发生锈蚀，会降低接地系统稳定性，存在用电安全隐患。"),
    ("p", "3、箱变外围防护围栏未悬挂任何高压警示、安全警示标识，无安全警示提示，无法起到安全警示防护作用。"),
    ("h", "二、一级配电箱安全隐患"),
    ("p", "1、8-4#楼西北角一级配电箱：设备巡检记录仅更新至2026年10月23日，巡检工作滞后5天，未落实每日巡检制度；部分PE保护零线未规范缠绕黄绿双色专用绝缘胶带，接线标识不规范；配电箱内部接线端隔片松动，存在线路短路、漏电隐患。"),
    ("p", "2、8-4#楼至8-5#楼北侧一级配电箱：外围防护栏杆破损损坏，防护功能失效；设备巡检记录滞后5天（截止10月23日）；部分PE线无黄绿双色绝缘标识，接线端隔片松动，不符合临时用电规范要求。"),
    ("p", "3、8-2#楼一级配电箱：未设置防护栏杆，设备无安全防护措施；配电箱未做固定处理，摆放不稳定；设备未做接地保护，接地系统缺失；巡检记录滞后5天，部分PE线未设置黄绿双色绝缘胶带，用电安全隐患突出。"),
    ("p", "4、5#楼西侧一级配电箱：外围防护栏杆破损失效；设备巡检记录仅更新至2026年8月23日，巡检滞后长达2个月，长期未开展安全巡检；部分PE线未规范设置黄绿双色绝缘标识。"),
    ("h", "三、现场临时用电整体隐患"),
    ("p", "1、8-5#楼施工电梯西侧二级、三级配电箱：箱内线路敷设杂乱、接线不规范；配电箱专用线路图缺失；日常巡检记录表缺失；箱体标识牌字迹模糊、内容缺失，无法识别设备信息；箱内接线隔板缺失，线路无分区隔离防护，极易引发电气事故。"),
    ("p", "2、各楼栋施工现场临时线缆敷设不规范：线缆未做完整绝缘防护处理；违规采用铁丝固定线缆，线缆沿钢管直接敷设；三级配电箱普遍存在巡检滞后问题；大量电线直接拖地敷设，易造成线缆破损、漏电、受潮，存在重大临时用电安全隐患。"),
    ("h", "四、整改要求"),
    ("p", "1、针对本次排查出的所有临时用电安全隐患，贵单位须立即组织专项整改，安排专业电工对箱变、各级配电箱、现场线缆进行全面排查整改，严格按照临时用电规范完成防护修复、接地防腐、标识张贴、线路规整、设备固定等工作。"),
    ("p", "2、立即完善所有配电箱PE线绝缘标识，紧固接线端配件，补齐缺失的线路图、巡检表、标识牌，修复或更换破损防护栏杆。"),
    ("p", "3、规范现场临时线缆敷设方式，取缔铁丝固定、拖地敷设、沿钢管裸敷等违规做法，做好线缆绝缘防护，严格落实各级配电箱日常巡检制度，做到巡检记录真实、及时、完整。"),
    ("p", "4、建立施工现场临时用电常态化排查机制，安排专人每日巡查，杜绝同类隐患重复出现。"),
    ("h", "五、整改时限及复查要求"),
    ("p", "请贵单位于2026年10月31日前完成所有问题整改，整理完整整改资料（含整改前后对比照片、巡检记录、整改闭环资料）报送我方。我方将对整改情况进行专项复查，逾期未完成整改或整改不到位的，我方将依据合同及相关规范，采取停工整改、上报建设单位及主管部门等处置措施，由此产生的一切损失由贵单位自行承担。"),
]

FONT = "宋体"


def set_run(run, size_pt, bold=False):
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.name = FONT
    rPr = run._element.get_or_add_rPr()
    rF = rPr.find(qn('w:rFonts'))
    if rF is None:
        rF = OxmlElement('w:rFonts')
        rPr.insert(0, rF)
    for a in ('w:eastAsia', 'w:ascii', 'w:hAnsi'):
        rF.set(qn(a), FONT)


def set_spacing(p, line=None, rule=None):
    pPr = p._p.get_or_add_pPr()
    sp = pPr.find(qn('w:spacing'))
    if sp is None:
        sp = OxmlElement('w:spacing')
        pPr.insert(0, sp)
    if line is not None:
        sp.set(qn('w:line'), str(line))
        sp.set(qn('w:lineRule'), rule)
    return pPr


def set_ind(p, first_chars=None, right=None, right_chars=None):
    pPr = p._p.get_or_add_pPr()
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = OxmlElement('w:ind')
        pPr.append(ind)
    if first_chars:
        ind.set(qn('w:firstLine'), str(int(first_chars * 240)))
        ind.set(qn('w:firstLineChars'), str(first_chars * 100))
    if right is not None:
        ind.set(qn('w:right'), str(int(right)))
        if right_chars is not None:
            ind.set(qn('w:rightChars'), str(right_chars))
    return ind


# ---------- 0. 附图归档（去重：8-5 二三级箱3/5 字节相同，保留前一张） ----------
os.makedirs(IMGDIR, exist_ok=True)
seen, imgs = {}, []
for f in sorted(os.listdir(IMGSRC)):
    p = os.path.join(IMGSRC, f)
    if not os.path.isfile(p) or not f.lower().endswith(('.jpg', '.jpeg', '.png')):
        continue
    h = hashlib.md5(open(p, 'rb').read()).hexdigest()
    if h in seen:
        print("[去重跳过]", f, "= ", seen[h])
        continue
    seen[h] = f
    imgs.append(p)
print("去重后附图:", len(imgs))
for i, p in enumerate(imgs, 1):
    print("  图%-2d %s" % (i, os.path.basename(p)))

archive = []
for i, p in enumerate(imgs, 1):
    ext = os.path.splitext(p)[1].lower()
    dst = os.path.join(IMGDIR, "A036-序号%02d%s" % (i, ext))
    shutil.copyfile(p, dst)
    archive.append(dst)

# ---------- 1. 克隆母本 ----------
shutil.copyfile(SRC, OUT)
doc = Document(OUT)

# ---------- 2. 改编号 ----------
hit = False
for p in doc.paragraphs:
    if "Q/WHB" in p.text and OLD_NO in p.text:
        for r in p.runs:
            if OLD_NO in r.text:
                r.text = r.text.replace(OLD_NO, NEW_NO)
                hit = True
        if not hit:
            txt = p.text.replace(OLD_NO, NEW_NO)
            for r in p.runs:
                r.text = ""
            p.runs[0].text = txt
            for r in p.runs[1:]:
                r.text = ""
        break
print("编号替换:", hit)

# ---------- 3. 重建主表格正文 ----------
cell = doc.tables[0].rows[0].cells[0]
for p in list(cell.paragraphs):
    p._p.getparent().remove(p._p)


def addp(text, size=12, bold=False, line=(240, 'auto'), jc='left',
         first_chars=None, right=None, right_chars=None):
    p = cell.add_paragraph()
    set_spacing(p, line[0], line[1])
    if jc:
        p.alignment = {'left': WD_ALIGN_PARAGRAPH.LEFT,
                       'center': WD_ALIGN_PARAGRAPH.CENTER,
                       'right': WD_ALIGN_PARAGRAPH.RIGHT}[jc]
    if first_chars or right is not None:
        set_ind(p, first_chars, right, right_chars)
    set_run(p.add_run(text), size, bold)
    return p


# 与母本 A035 逐项对齐：致/事由 14pt+22磅固定；内容及其后 12pt+单倍行距
addp(" 致：中交第三公路工程局有限公司", size=14, line=(440, 'exact'), jc=None)
p = cell.add_paragraph()
set_spacing(p, 440, 'exact'); p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_run(p.add_run("事由："), 14, True)
set_run(p.add_run(SUBJECT), 14, False)
addp("内容：", size=12, line=(240, 'auto'))
for kind, txt in BODY:
    addp(txt, size=12, line=(240, 'auto'),
         first_chars=2 if kind == 'intro' else None)

# 落款（母本为「空段×3 + 盖章 + 签字 + 日期」，均 14pt）
for _ in range(3):
    addp("", size=12, line=(240, 'auto'))
addp("项目监理机构（盖章）", size=14, line=(440, 'exact'), jc='right', right=880, right_chars=419)
addp("总／专业监理工程师（签字）", size=14, line=(440, 'exact'), jc='right', right=2140, right_chars=1019)
addp(ISSUE_DATE, size=14, line=(440, 'exact'), jc='right', right=880, right_chars=419)

# 主表行高沿用母本 atLeast 5528
tr = doc.tables[0].rows[0]._tr
trPr = tr.get_or_add_trPr()
for th in trPr.findall(qn('w:trHeight')):
    trPr.remove(th)
th = OxmlElement('w:trHeight')
th.set(qn('w:val'), '5528')
th.set(qn('w:hRule'), 'atLeast')
trPr.insert(0, th)

# ---------- 4. 重建附图区 ----------
body = doc.element.body
tip_p = None
for el in body:
    if el.tag == qn('w:p') and '附安全隐患图片' in ''.join(el.itertext()):
        tip_p = el
        break
assert tip_p is not None, "未定位到「附安全隐患图片」提示段"
for el in list(tip_p.itersiblings()):
    if el.tag == qn('w:sectPr'):
        break
    el.getparent().remove(el)

# 分页符段
pg = OxmlElement('w:p')
r = OxmlElement('w:r'); br = OxmlElement('w:br'); br.set(qn('w:type'), 'page')
r.append(br); pg.append(r)
tip_p.addnext(pg)

# 图片表：2 列，每页 3 行（6 图），页间显式分页
ROWS_PER_PAGE = 3
n = len(archive)
rows_total = (n + 1) // 2
groups = [list(range(i, min(i + ROWS_PER_PAGE, rows_total)))
          for i in range(0, rows_total, ROWS_PER_PAGE)]

k = 0
for gi, g in enumerate(groups):
    if gi > 0:
        pb = doc.add_paragraph()
        rr = OxmlElement('w:r'); bb = OxmlElement('w:br'); bb.set(qn('w:type'), 'page')
        rr.append(bb); pb._p.append(rr)
        pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tbl = doc.add_table(rows=len(g), cols=2)
    tbl.style = 'Table Grid'
    tbl.autofit = True
    for ri_local, _ in enumerate(g):
        for ci in (0, 1):
            if k >= n:
                break
            cc = tbl.rows[ri_local].cells[ci]
            cc.width = Cm(8)
            for pp in list(cc.paragraphs):
                pp._p.getparent().remove(pp._p)
            pl = cc.add_paragraph(); pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_run(pl.add_run("图%d" % (k + 1)), 10.5, True)
            pi = cc.add_paragraph(); pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
            # 以高度约束（2.0 英寸），横竖图视觉高度一致
            pi.add_run().add_picture(archive[k], height=Inches(2.0))
            k += 1

doc.save(OUT)
print("saved:", OUT, "| 附图数:", n, "| 图片表分组:", [len(g) for g in groups])
