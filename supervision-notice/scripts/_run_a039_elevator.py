# -*- coding: utf-8 -*-
"""A039 5#综合楼电梯井道安全防护缺失 —— 安全类含图通知单
母本: 安全\监理工程师通知单037.docx（2026-10-29，含图/2页）
做法: 整份克隆母本 -> 仅改编号 + 主表正文（逐段克隆母本段落，pPr 100% 继承）+ 替换图片
"""
import shutil, copy, os
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\安全"
SRC = os.path.join(BASE, "监理工程师通知单037.docx")
DST = os.path.join(BASE, "监理工程师通知单039.docx")
OLD_NO, NEW_NO = "A037", "A039"

IMG1 = r"C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-11\7011b7f16544753dd4ec9d70271a9c8d.jpg"
IMG2 = r"C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-11\0a27112308a7b2faf608569a4e4d282f.jpg"

RECIPIENT = "中交第三公路工程局有限公司"
SUBJECT = "关于5#综合楼电梯井道安全防护缺失的安全问题整改通知"
INTRO = ("我方于2026年11月2日对本项目施工现场进行安全巡查，发现你部5#综合楼电梯井道"
         "存在以下安全隐患：")
ITEMS = [
    "一、电梯井内水平安全防护缺失，井道竖向贯通至底，未按规范要求每隔2层且不大于10m设置水平安全平网或硬质隔离防护；",
    "二、井道内部杂物未清理，无可靠防坠落措施，人员误入存在高处坠落重大风险；",
    "三、电梯井口防护管控不到位，井道内部无任何防护，不符合《建筑施工高处作业安全技术规范》（JGJ 80-2016）及《房屋市政工程生产安全重大事故隐患判定标准（2024版）》的相关要求。",
]
SPEC = ("上述问题违反《建筑与市政施工现场安全卫生与职业健康通用规范》（GB 55034-2022）第【待填】条、"
        "《建筑施工高处作业安全技术规范》（JGJ 80-2016）第【待填】条及"
        "《房屋市政工程生产安全重大事故隐患判定标准（2024版）》第【待填】条之规定，"
        "该隐患已构成重大事故隐患。现责令你部立即整改。")
ORDERS = [
    "一、立即停止5#综合楼电梯井周边一切施工作业，撤出危险区域内全部作业人员，在井口四周设置警戒线与警示标识，未经项目监理机构复查同意不得恢复作业；",
    "二、对5#综合楼全部电梯井洞口、井道逐层全面排查，每层电梯井口恢复定型化防护门，防护门高度不低于1.5m，设置挡脚板并具备可锁闭功能；井道内按规范每隔2层且不大于10m补设一道水平安全平网，作业层增设硬质防护；",
    "三、清理井道内积存垃圾杂物，水平防护及井口防护设施搭设完成后由你部组织验收，验收合格并悬挂验收合格牌后方可投入使用；",
    "四、完善电梯井防护管理安全技术交底，严禁班组私自拆除防护设施，建立电梯井防护巡查台账，明确专人每日巡查并如实记录；",
    "五、整改完成后组织自检，自检合格后书面报项目监理机构复查验收，未经验收合格不得复工。",
]
TAIL = ("请你部高度重视，于2026年11月4日17:00前将整改回复单（附整改前后对比照片、防护设施验收记录）"
        "报送项目监理机构。该隐患属重大事故隐患，逾期未整改、拒不停工或整改不合格的，我方将按规定上报"
        "建设单位及建设行政主管部门，由此产生的一切安全责任及经济损失由你部自行承担。")
ISSUE_DATE = "2026年11月2日"


def main():
    for f in (IMG1, IMG2):
        if not os.path.isfile(f):
            raise FileNotFoundError(f"图片缺失: {f}")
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
    assert hit, "编号段未命中的"

    # ---------- 2. 主表正文重建（逐段克隆母本段落，pPr 全继承）----------
    cell = doc.tables[0].rows[0].cells[0]
    paras = cell.paragraphs
    TPL = {
        "致":   copy.deepcopy(paras[0]._p),
        "事由": copy.deepcopy(paras[1]._p),
        "内容": copy.deepcopy(paras[2]._p),
        "缩进": copy.deepcopy(paras[3]._p),   # 12pt + firstLine 2字符
        "条目": copy.deepcopy(paras[4]._p),   # 12pt 无缩进
        "现就": copy.deepcopy(paras[9]._p),   # 12pt 无缩进
        "空":   copy.deepcopy(paras[16]._p),
        "盖章": copy.deepcopy(paras[19]._p),
        "签字": copy.deepcopy(paras[20]._p),
        "日期": copy.deepcopy(paras[21]._p),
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
        put("条目", it)
    put("缩进", SPEC)
    put("现就", "现就以上问题指令整改：")
    for od in ORDERS:
        put("条目", od)
    put("缩进", TAIL)
    put("空", "")
    put("空", "")
    put("空", "")
    put("盖章", "项目监理机构（盖章）")
    put("签字", "总／专业监理工程师（签字）")
    put("日期", ISSUE_DATE)

    # ---------- 3. 图片表：2图 -> 1行2列 ----------
    t1 = doc.tables[1]
    while len(t1.rows) > 1:
        tr = t1.rows[-1]._tr
        tr.getparent().remove(tr)
    imgs = [IMG1, IMG2]
    for idx, img in enumerate(imgs):
        c = t1.rows[0].cells[idx]
        for pp in list(c.paragraphs):
            pp._p.getparent().remove(pp._p)
        pl = c.add_paragraph()
        pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = pl.add_run(f"图{idx + 1}")
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.name = "宋体"
        r._element.get_or_add_rPr()
        rF = r._element.rPr.find(qn('w:rFonts'))
        if rF is None:
            rF = OxmlElement('w:rFonts')
            r._element.rPr.append(rF)
        rF.set(qn('w:eastAsia'), "宋体")
        rF.set(qn('w:ascii'), "宋体")
        rF.set(qn('w:hAnsi'), "宋体")
        pi = c.add_paragraph()
        pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pi.add_run().add_picture(img, width=Inches(2.25))

    doc.save(DST)

    # ---------- 4. 回读校验 ----------
    d2 = Document(DST)
    blip = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
    nimg = sum(len(c._element.findall('.//' + blip))
               for t in d2.tables for row in t.rows for c in row.cells)
    txt = "\n".join(p.text for p in d2.tables[0].rows[0].cells[0].paragraphs)
    print("导出:", DST)
    print("tables:", len(d2.tables), "imgs:", nimg)
    print("编号命中:", NEW_NO in d2.paragraphs[2].text, "| 残留旧号:", OLD_NO in d2.paragraphs[2].text)
    print("主表段数:", len(d2.tables[0].rows[0].cells[0].paragraphs))
    for kw in ["电梯井", "1.5m", "不大于10m", "重大事故隐患", ISSUE_DATE, "挡脚板"]:
        print(f"  关键字 {kw}: {kw in txt}")


if __name__ == "__main__":
    main()
