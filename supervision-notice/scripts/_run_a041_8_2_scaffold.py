# -*- coding: utf-8 -*-
"""A041 8-2#宿舍楼外脚手架拆除作业（高处抛掷物料 / 违规吸烟）
母本: 安全\监理工程师通知单040.docx（2026-11-02 含图/正文2页+图1页）
做法: 整份克隆 -> 改编号 -> 主表正文逐段克隆母本 pPr -> 图片表裁为 1 图
"""
import shutil, copy, os
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全"
SRC = os.path.join(BASE, "监理工程师通知单040.docx")
DST = os.path.join(BASE, "监理工程师通知单041.docx")
OLD_NO, NEW_NO = "A040", "A041"

SRC_IMG = r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-11-06T01-49-21-352Z-de6a6e6b.jpg"
IMG_DIR = os.path.join(BASE, "A041_附图")
IMG1 = os.path.join(IMG_DIR, "A041-附图1_8-2栋外架拆除作业人员吸烟.jpg")

RECIPIENT = "中交第三公路工程局有限公司"
SUBJECT = "关于8-2#宿舍楼外脚手架拆除高处抛掷物料、违规吸烟的整改通知"
INTRO = "我方于2026年11月6日安全巡查发现，你部8-2#宿舍楼外脚手架拆除作业存在以下安全隐患："
ITEMS = [
    "一、拆除作业人员自架体高处直接向下抛掷钢管、扣件、脚手板等构件，未用绳索溜放或垂直运输传递，架体下方未设警戒隔离区及专人监护，存在物体打击风险；",
    "二、拆除作业人员在架体作业面及拆除区域吸烟，明火管理失控；拆除产生的密目式安全立网、木脚手板等可燃物未及时清运，存在火灾隐患。",
]
SPEC = ("上述问题违反《建筑与市政施工现场安全卫生与职业健康通用规范》（GB 55034-2022）、"
        "《施工脚手架通用规范》（GB 55023-2022）及《建筑防火通用规范》（GB 55037-2022）"
        "关于高处作业严禁抛掷物料、架体拆除应设警戒隔离、施工现场明火及可燃物管理的规定。现责令你部立即整改。")
ORDERS = [
    "一、立即停止8-2#宿舍楼外脚手架拆除作业，对全体拆除作业人员重新进行安全技术交底，明确严禁自高处向下抛掷任何构件及物料；",
    "二、拆除物料一律采用绳索溜放或垂直运输设备传递，架体下方划定警戒隔离区并设置警示标识、安排专人监护，严禁上下交叉作业；",
    "三、立即清除拆除区域密目式安全立网、木脚手板等可燃杂物，拆除作业期间严禁吸烟及明火作业，确需动火的须办理动火审批、配备灭火器材并设专人看火；",
    "四、整改完成后组织自检，自检合格后书面报项目监理机构复查验收，未经复查合格不得恢复拆除作业。",
]
TAIL = ("你部为本通知单所列问题的整改责任单位。请于2026年11月7日17:00前完成上述整改，"
        "并将整改回复单（附整改前后对比照片、安全技术交底记录）报送项目监理机构；我方于收到报验后"
        "2个工作日内复查，合格后方可销项。逾期未整改或整改不合格的，我方将按合同约定及"
        "《施工管理违约处罚实施细则》相关条款处理，并视情况上报建设单位及建设行政主管部门，"
        "由此产生的一切安全责任及经济损失由你部承担。")
ISSUE_DATE = "2026年11月6日"


def main():
    if not os.path.isfile(SRC_IMG):
        raise FileNotFoundError(f"图片缺失: {SRC_IMG}")
    os.makedirs(IMG_DIR, exist_ok=True)
    shutil.copyfile(SRC_IMG, IMG1)

    shutil.copyfile(SRC, DST)
    doc = Document(DST)

    # ---------- 1. 改编号 ----------
    hit = False
    for p in doc.paragraphs:
        if "Q/WHB" in p.text and OLD_NO in p.text:
            t = p.text.replace(OLD_NO, NEW_NO)
            for r in p.runs:
                r.text = ""
            p.runs[0].text = t
            hit = True
            break
    assert hit, "编号段未命中"

    # ---------- 2. 主表正文重建（pPr 全继承母本）----------
    cell = doc.tables[0].rows[0].cells[0]
    paras = cell.paragraphs
    TPL = {
        "致":   copy.deepcopy(paras[0]._p),
        "事由": copy.deepcopy(paras[1]._p),
        "内容": copy.deepcopy(paras[2]._p),
        "缩进": copy.deepcopy(paras[3]._p),
        "不缩": copy.deepcopy(paras[7]._p),
        "空":   copy.deepcopy(paras[12]._p),
        "盖章": copy.deepcopy(paras[15]._p),
        "签字": copy.deepcopy(paras[17]._p),
        "日期": copy.deepcopy(paras[18]._p),
    }
    for p in list(cell.paragraphs):
        p._p.getparent().remove(p._p)

    def put(key, text, bold_prefix=None):
        el = copy.deepcopy(TPL[key])
        p = Paragraph(el, cell)
        runs = p.runs
        if bold_prefix is not None:
            assert len(runs) >= 2, f"{key} 段 run 数不足: {len(runs)}"
            runs[0].text = bold_prefix
            runs[1].text = text
            for r in runs[2:]:
                r._element.getparent().remove(r._element)
        else:
            if not runs:
                p.add_run(text)
            else:
                runs[0].text = text
                for r in runs[1:]:
                    r._element.getparent().remove(r._element)
        cell._tc.append(el)
        return p

    put("致", f" 致：{RECIPIENT}")
    put("事由", SUBJECT, bold_prefix="事由：")
    put("内容", "内容：")
    put("缩进", INTRO)
    for it in ITEMS:
        put("不缩", it)
    put("缩进", SPEC)
    put("不缩", "现就以上问题指令整改：")
    for od in ORDERS:
        put("不缩", od)
    put("缩进", TAIL)
    put("空", "")
    put("空", "")
    put("空", "")
    put("盖章", "项目监理机构（盖章）")
    put("签字", "总／专业监理工程师（签字）")
    put("日期", ISSUE_DATE)

    # ---------- 3. 图片表：裁为 1 图（1行2列，第2格空）----------
    t1 = doc.tables[1]
    while len(t1.rows) > 1:
        tr = t1.rows[-1]._tr
        tr.getparent().remove(tr)
    # 清除图片表前"带 pageBreakBefore 的空段"：正文已占满第1页时，该段会把图片表推到第3页，
    # 造成"第2页仅有提示行、第3页仅1图"的伪空白页（2026-11-06 A041 实测）。
    tbl_el = t1._tbl
    prev = tbl_el.getprevious()
    if prev is not None and prev.tag == qn('w:p'):
        ppr = prev.find(qn('w:pPr'))
        if ppr is not None and ppr.find(qn('w:pageBreakBefore')) is not None:
            prev.getparent().remove(prev)
    # 行级 cantSplit，避免图片行跨页断行
    trPr = t1.rows[0]._tr.get_or_add_trPr()
    for csplit in trPr.findall(qn('w:cantSplit')):
        trPr.remove(csplit)
    trPr.append(OxmlElement('w:cantSplit'))
    for idx in (0, 1):
        c = t1.rows[0].cells[idx]
        for pp in list(c.paragraphs):
            pp._p.getparent().remove(pp._p)
        if idx == 0:
            pl = c.add_paragraph()
            pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = pl.add_run("图1")
            r.font.size = Pt(10.5)
            r.font.bold = True
            r.font.name = "宋体"
            rF = r._element.get_or_add_rPr().find(qn('w:rFonts'))
            if rF is None:
                rF = OxmlElement('w:rFonts')
                r._element.rPr.append(rF)
            for a in ('w:eastAsia', 'w:ascii', 'w:hAnsi'):
                rF.set(qn(a), "宋体")
            pi = c.add_paragraph()
            pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pi.add_run().add_picture(IMG1, width=Inches(2.7))
        else:
            c.add_paragraph("")

    doc.save(DST)

    # ---------- 4. 回读校验 ----------
    d2 = Document(DST)
    blip = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
    nimg = sum(len(c._element.findall('.//' + blip))
               for t in d2.tables for row in t.rows for c in row.cells)
    txt = "\n".join(p.text for p in d2.tables[0].rows[0].cells[0].paragraphs)
    print("导出:", DST)
    print("tables:", len(d2.tables), "images:", nimg)
    print("编号命中:", NEW_NO in d2.paragraphs[2].text, "| 残留旧号:", OLD_NO in d2.paragraphs[2].text)
    print("主表段数:", len(d2.tables[0].rows[0].cells[0].paragraphs))
    for kw in ["8-2#", "抛掷", "吸烟", "GB 55023-2022", "GB 55037-2022", "11月7日17:00", ISSUE_DATE]:
        print(f"  关键字 {kw}: {kw in txt}")


if __name__ == "__main__":
    main()
