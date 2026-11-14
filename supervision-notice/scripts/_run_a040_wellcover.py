# -*- coding: utf-8 -*-
"""A040 室外雨污水检查井井盖未安装就位、井口无可靠防护 —— 安全类含图通知单
母本: 安全\监理工程师通知单039.docx（2026-11-02，含图/2页，2图）
做法: 整份克隆母本 -> 仅改编号 + 主表正文（逐段克隆母本段落，pPr 100% 继承）+ 图片表扩为2行2列
"""
import shutil, copy, os
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全"
SRC = os.path.join(BASE, "监理工程师通知单039.docx")
DST = os.path.join(BASE, "监理工程师通知单040.docx")
OLD_NO, NEW_NO = "A039", "A040"

CLIP = r"C:\Users\张谦\.workbuddy\clipboard-images"
IMGS_RAW = [
    os.path.join(CLIP, "clipboard-2026-11-02T07-38-34-092Z-a2182034.jpg"),
    os.path.join(CLIP, "clipboard-2026-11-02T07-38-34-100Z-13b70430.jpg"),
    os.path.join(CLIP, "clipboard-2026-11-02T07-38-34-105Z-710b332a.jpg"),
    os.path.join(CLIP, "clipboard-2026-11-02T07-38-34-109Z-efa702e1.jpg"),
]
IMGS_NAME = [
    "A040-附图1_室外雨污水检查井井盖未安装就位、井口以旧模板覆盖.jpg",
    "A040-附图2_井口覆盖板与井圈搭接不足、未固定.jpg",
    "A040-附图3_检查井井口敞开、无防护栏杆及警示标识.jpg",
    "A040-附图4_室外检查井群区域现状全貌.jpg",
]
ARCH = os.path.join(BASE, "A040_附图")

RECIPIENT = "中交第三公路工程局有限公司"
SUBJECT = "关于室外雨污水检查井井盖未安装、井口防护失效的安全问题整改通知"
INTRO = ("我方于2026年11月2日对本项目施工现场进行安全巡查，发现你部室外雨污水检查井"
         "存在以下安全隐患：")
# 隐患事实（用户原文，一字未改）
HAZARD = ("现场多处室外雨污水井未按要求安装正式井盖，仅用简易模板遮盖，遮盖不牢固、封闭不严；"
          "雨水灌入井内，泥沙大量进入井腔，易造成管道淤堵，井口防护失效，存在人员坠落重大安全隐患。")
SPEC = ("上述问题违反《建筑与市政施工现场安全卫生与职业健康通用规范》（GB 55034-2022）、"
        "《建筑施工高处作业安全技术规范》（JGJ 80-2016）关于孔洞（洞口）防护的规定，"
        "以及《建设工程安全生产管理条例》（国务院令第393号）关于施工现场危险部位应设置"
        "安全防护设施的规定。现责令你部立即整改。")
# 整改要求（用户原文四项，仅补序号与句末标点）
ORDERS = [
    "立即撤除简易木板临时遮盖，并对所有未封闭雨污水井口采取可靠临时防护；",
    "及时抽排井内积水，并清理淤积泥沙；",
    "尽快完成正式井盖安装，做到封闭牢固、平整到位；",
    "全面排查场区其余各类检查井，杜绝同类隐患。",
]
TAIL = ("你部为本通知单所列问题的整改责任单位。请于2026年11月6日17:00前完成上述整改，"
        "并将整改回复单（附整改前后对比照片）报送项目监理机构；我方于收到报验后2个工作日内组织复查，"
        "经复查合格后方可销项。逾期未整改或整改不合格的，我方将按合同约定及《施工管理违约处罚实施细则》"
        "相关条款处理，并视情况上报建设单位及建设行政主管部门，由此产生的一切安全责任及经济损失由你部承担。")
ISSUE_DATE = "2026年11月2日"


def archive_images():
    os.makedirs(ARCH, exist_ok=True)
    out = []
    for raw, name in zip(IMGS_RAW, IMGS_NAME):
        if not os.path.isfile(raw):
            raise FileNotFoundError(f"图片缺失: {raw}")
        dst = os.path.join(ARCH, name)
        shutil.copyfile(raw, dst)
        out.append(dst)
    return out


def set_font(run, size=Pt(10.5), bold=False):
    run.font.name = "宋体"; run.font.size = size; run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rF = rPr.find(qn('w:rFonts'))
    if rF is None:
        rF = OxmlElement('w:rFonts'); rPr.append(rF)
    for a in ('w:eastAsia', 'w:ascii', 'w:hAnsi'):
        rF.set(qn(a), "宋体")


def main():
    imgs = archive_images()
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

    # ---------- 2. 主表正文重建（按文本特征取母本段落模板，pPr 全继承）----------
    cell = doc.tables[0].rows[0].cells[0]
    paras = cell.paragraphs
    TPL = {
        "致":   copy.deepcopy(paras[0]._p),
        "事由": copy.deepcopy(paras[1]._p),
        "内容": copy.deepcopy(paras[2]._p),
        "缩进": copy.deepcopy(paras[3]._p),
        "条目": copy.deepcopy(paras[4]._p),
        "现就": copy.deepcopy(paras[8]._p),
        "尾":   copy.deepcopy(paras[14]._p),
        "空":   copy.deepcopy(paras[16]._p),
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
    put("缩进", HAZARD)
    put("缩进", SPEC)
    put("现就", "现就以上问题指令整改：")
    cn = "一二三四五六七八九十"
    for i, od in enumerate(ORDERS):
        put("条目", f"{cn[i]}、{od}")
    put("尾", TAIL)
    put("盖章", "项目监理机构（盖章）")
    put("空", "")
    put("签字", "总／专业监理工程师（签字）")
    put("日期", ISSUE_DATE)

    # ---------- 3. 图片表：2图1行 -> 4图2行2列 ----------
    t1 = doc.tables[1]
    base_tr = t1.rows[0]._tr
    while len(t1.rows) > 1:
        tr = t1.rows[-1]._tr
        tr.getparent().remove(tr)
    t1._tbl.append(copy.deepcopy(base_tr))   # 扩为2行

    # 母本 039 靠正文撑满第1页实现图片表另起页；本单正文占2页，须显式分页，
    # 否则2行图片表跨页断成「第2页3图 + 第3页1图」，产生近乎空白页
    prev = t1._tbl.getprevious()
    if prev is not None and prev.tag == qn('w:p'):
        pPr = prev.find(qn('w:pPr'))
        if pPr is None:
            pPr = OxmlElement('w:pPr'); prev.insert(0, pPr)
        if pPr.find(qn('w:pageBreakBefore')) is None:
            pPr.append(OxmlElement('w:pageBreakBefore'))
    # 图片表每行禁止跨页断开
    for row in t1.rows:
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn('w:cantSplit')) is None:
            trPr.append(OxmlElement('w:cantSplit'))

    for idx, img in enumerate(imgs):
        r, c = idx // 2, idx % 2
        cc = t1.rows[r].cells[c]
        for pp in list(cc.paragraphs):
            pp._p.getparent().remove(pp._p)
        pl = cc.add_paragraph(); pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_font(pl.add_run(f"图{idx + 1}"), bold=True)
        pi = cc.add_paragraph(); pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pi.add_run().add_picture(img, width=Inches(2.25))

    doc.save(DST)

    # ---------- 4. 回读校验 ----------
    d2 = Document(DST)
    blip = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
    nimg = sum(len(c._element.findall('.//' + blip))
               for t in d2.tables for row in t.rows for c in row.cells)
    txt = "\n".join(p.text for p in d2.tables[0].rows[0].cells[0].paragraphs)
    print("导出:", DST)
    print("tables:", len(d2.tables), "imgs:", nimg, "imgtable:", (len(d2.tables[1].rows), len(d2.tables[1].columns)))
    print("编号命中:", NEW_NO in d2.paragraphs[2].text, "| 残留旧号:", OLD_NO in d2.paragraphs[2].text)
    print("主表段数:", len(d2.tables[0].rows[0].cells[0].paragraphs))
    for kw in ["雨污水井未按要求安装正式井盖", "遮盖不牢固、封闭不严", "管道淤堵", "人员坠落重大安全隐患",
               "撤除简易木板临时遮盖", "清理淤积泥沙", "封闭牢固、平整到位", "杜绝同类隐患",
               "GB 55034-2022", "JGJ 80-2016", "国务院令第393号", ISSUE_DATE]:
        print(f"  关键字 {kw}: {kw in txt}")


if __name__ == "__main__":
    main()
