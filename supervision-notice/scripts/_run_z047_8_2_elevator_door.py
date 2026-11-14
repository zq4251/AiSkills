# -*- coding: utf-8 -*-
"""Z047 8-2#宿舍楼电梯防护门固定不牢、锚固不合规 —— 质量类含图通知单
母本: 质量\监理工程师通知单Z046.docx（2026-11-05，含图/2页，质量类现行体例）
做法: 整份克隆母本 -> 改编号 + 主表正文逐段克隆母本 pPr + 替换图片（2图/1行2列）
"""
import shutil, copy, os, sys
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量"
SRC = os.path.join(BASE, "监理工程师通知单Z046.docx")
DST = os.path.join(BASE, "监理工程师通知单Z047.docx")
OLD_NO, NEW_NO = "Z046", "Z047"

IMG_SRC = [
    r"C:\Users\张谦\.workbuddy\clipboard-images\clipboard-2026-11-07T02-27-49-861Z-61a2b95e.jpg",
    r"C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-11\05a36e147ca6e9efd79dda69ef81f7a3\cef4f00f4badd2880986db934473c02e.jpg",
]
ATTACH_DIR = os.path.join(BASE, "Z047_附图")
IMG_NAMES = ["Z047-附图1_8-2#宿舍楼电梯防护门角码单点固定于加气块墙体.jpg",
             "Z047-附图2_8-2#宿舍楼电梯防护门上下固定点均单点锚固.jpg"]

RECIPIENT = "中交第三公路工程局有限公司"
SUBJECT = "关于宿舍区电梯防护门固定不牢、锚固方式不符合要求的质量问题"
INTRO = "我方于2026年11月7日巡查宿舍区，发现8-2#及8-4#一层电梯防护门安装固定存在以下质量问题："
ITEMS = [
    "1、8-2#、8-4#一层防护门连接角码单侧仅设1处固定螺栓，固定点不足，门体受力晃动、可松脱；",
    "2、上述两处螺栓均锚固于蒸压加气混凝土砌块墙体，未设构造柱、圈梁、预埋件或后置埋板，握裹力不足，受荷极易拔出失效；",
    "3、门框与墙体缝隙未填塞密实，无锚固件抗拉拔检验及隐蔽验收资料；",
]
SPEC = ("上述问题违反《建筑与市政施工现场安全卫生与职业健康通用规范》GB 55034-2022 第【待填】条关于洞口防护设施应固定牢固、"
        "具备足够强度与稳定性的规定，亦不符合设计文件及安装技术文件要求。该门承受倚靠、碰撞及启闭冲击荷载，"
        "锚固不足将致门体脱落，人员坠落井道、夹伤剪切，电梯启用后隐患不易察觉。")
ORDERS = [
    "1、对宿舍区全部楼栋（8-1#~8-5#）电梯井口防护门及相关部位逐樘排查，登记固定点数量、锚固基层及松动部位，建立台账；",
    "2、锚固于加气砌块的防护门一律拆除重装，基层改为混凝土构造柱、圈梁或预埋钢板，或采用穿墙对拉、后置埋板加强，严禁单点锚固；",
    "3、门框两侧对称设固定点，每侧不少于2处、间距不大于600mm，用符合设计的膨胀螺栓或化学锚栓并防松；缝隙用干硬性砂浆填塞密实，安装后无晃动；",
    "4、上述各栋同类部位一体整改，整改后按批次做抗拉拔检验，自检合格后报项目监理机构复查，未验收合格不得交付调试及启用。",
]
TAIL = "逾期未整改，由此造成的安全事故及返工、工期费用，由你单位承担。"
ISSUE_DATE = "2026年11月7日"


def main():
    # 0. 归档附图
    os.makedirs(ATTACH_DIR, exist_ok=True)
    imgs = []
    for src, name in zip(IMG_SRC, IMG_NAMES):
        if not os.path.isfile(src):
            raise FileNotFoundError(f"图片缺失: {src}")
        d = os.path.join(ATTACH_DIR, name)
        if not os.path.isfile(d):
            shutil.copyfile(src, d)
        imgs.append(d)

    if os.path.exists(DST):
        bak = DST.replace(".docx", "_备份_重生成前_20261107.docx")
        if not os.path.exists(bak):
            shutil.copyfile(DST, bak)
    shutil.copyfile(SRC, DST)
    doc = Document(DST)

    # 1. 改编号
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

    # 2. 主表正文重建
    cell = doc.tables[0].rows[0].cells[0]
    paras = cell.paragraphs
    TPL = {
        "致":   copy.deepcopy(paras[0]._p),
        "事由": copy.deepcopy(paras[1]._p),
        "内容": copy.deepcopy(paras[2]._p),
        "缩进": copy.deepcopy(paras[3]._p),
        "条目": copy.deepcopy(paras[4]._p),
        "规范": copy.deepcopy(paras[7]._p),
        "现就": copy.deepcopy(paras[8]._p),
        "结尾": copy.deepcopy(paras[12]._p),
        "空":   copy.deepcopy(paras[13]._p),
        "盖章": copy.deepcopy(paras[15]._p),
        "空签": copy.deepcopy(paras[16]._p),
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
            assert len(runs) >= 2, f"{key} run 数不足"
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
    put("规范", SPEC)
    put("现就", "现就以上问题指令整改：")
    for od in ORDERS:
        put("条目", od)
    put("结尾", TAIL)
    put("空", "")
    put("盖章", "项目监理机构（盖章）")
    for _p in cell.paragraphs:
        if _p.text.strip() == "项目监理机构（盖章）":
            _pf = _p._p.pPr.find(qn('w:spacing'))
            if _pf is not None:
                _pf.set(qn('w:before'), "0")
    put("签字", "总／专业监理工程师（签字）")
    put("日期", ISSUE_DATE)

    # 3. 图片表: 2图 -> 1行2列
    t1 = doc.tables[1]
    while len(t1.rows) > 1:
        tr = t1.rows[-1]._tr
        tr.getparent().remove(tr)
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
        pi.add_run().add_picture(img, width=Inches(2.6))

    # 4. 图片页显式分页（正文超1页时不致图片表跨页断行）
    for p in doc.paragraphs:
        if p.text.strip() == "" and p._p.getprevious() is not None \
                and "下页附质量问题图片" in (p._p.getprevious().xpath('string(.)') or ""):
            p.paragraph_format.page_break_before = True
            break

    doc.save(DST)

    # 5. 回读校验
    d2 = Document(DST)
    blip = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
    nimg = sum(len(c._element.findall('.//' + blip))
               for t in d2.tables for row in t.rows for c in row.cells)
    txt = "\n".join(p.text for p in d2.tables[0].rows[0].cells[0].paragraphs)
    print("导出:", DST)
    print("tables:", len(d2.tables), "imgs:", nimg)
    print("编号:", d2.paragraphs[2].text.strip()[-20:], "| 残留Z046:", "Z046" in d2.paragraphs[2].text)
    print("主表段数:", len(d2.tables[0].rows[0].cells[0].paragraphs))
    for kw in ["8-2#", "加气", "单点", "GB 55034-2022", "抗拉拔", "2026年11月7日", "坠落"]:
        print(f"  关键字 {kw}: {kw in txt}")


if __name__ == "__main__":
    main()
