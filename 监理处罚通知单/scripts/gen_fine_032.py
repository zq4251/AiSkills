# -*- coding: utf-8 -*-
r"""
监理处罚通知单（032）质量单生成 —— 擅自开凿梁/墙体破坏主体结构
母本：处罚通知单（006）（质量）3.9.docx（前十日版式权威）
"""
import shutil, os
from docx import Document
from docx.shared import Pt, Cm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

# ===================== 配置 =====================
ROOT = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\3、处罚单"
SRC  = os.path.join(ROOT, "处罚通知单（006）（质量）3.9.docx")
DST  = os.path.join(ROOT, "处罚通知单（032）（质量）8.15.docx")
IMG1 = r"C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-08\05a36e147ca6e9efd79dda69ef81f7a3\85dbf15f2d267a285f70f13390d80082.jpg"
IMG2 = r"C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-08\90de73e2b9808f31b74153ca9d4b6d17.jpg"
IMG1_DST = os.path.join(ROOT, "032_img1.jpg")
IMG2_DST = os.path.join(ROOT, "032_img2.jpg")
OLD_NO = "006"
NEW_NO = "032"
DATE   = "2026年08月15日"
# ================================================

ZHUSONG   = "主送：中交第三公路工程局有限公司黄石二中新校区工程总承包项目经理部"
CHAOSONG  = "抄送：黄石市东楚投资集团有限公司；建经投资咨询有限公司湖北分公司"
SHIYOU    = "事由：你项目部在黄石二中新校区一期工程施工过程中，监理单位于2026年8月14日现场检查发现："
PARA_V1   = ("【待填：楼栋】【待填：楼层房间】部位墙顶梁圈梁及过梁混凝土被大面积擅自凿除，钢筋外露，"
             "结构受力体系严重受损，同时现场存在作业人员在砌体墙体上违规凿洞作业情形，详见所附现场照片。"
             "项目监理机构已当场责令立即停止破坏行为并禁止擅自修复补强，你项目部未严格执行监理指令，"
             "仍继续违规施工。")
PARA_V2   = ("上述行为违反了《建设工程质量管理条例》及《黄石二中新校区建设项目施工管理违约处罚实施细则》"
             "质量安全管理 第182条\u201c各项隐蔽工程未经验收、擅自隐蔽的每次处罚2000元，"
             "并无条件进行剥离检查，如剥离检查后发现存在偷工减料情况，每次处罚5000元\u201d之规定。")
PARA_V3   = ("现依据《建设工程施工合同》及《黄石二中新校区建设项目施工管理综合实施细则》有关规定，"
             "对你项目部处以罚款人民币贰仟元整（￥2000.00）【需人工复核】。"
             "责令你项目部立即停止一切破坏主体结构的行为；对已凿除部位采取临时支撑等安全防护措施，防止结构损伤扩大；"
             "委托有资质单位对受损结构进行评估检测；编制专项修复加固方案报项目监理机构审批，经同意后组织实施；"
             "修复完成经验收合格后方可进入下道工序施工。贵部须引以为戒，严禁擅自开凿、拆除主体结构构件，"
             "杜绝此类行为再次发生。")

def set_run_font(run, name="宋体", size=12, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), name)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)

def clear_cell(cell):
    for p in list(cell.paragraphs):
        p._p.getparent().remove(p._p)

def main():
    # 1. 复制母本
    shutil.copyfile(SRC, DST)
    # 2. 复制图片到归档目录（源图若已被清理，则用已归档副本）
    for src, dst in [(IMG1, IMG1_DST), (IMG2, IMG2_DST)]:
        if os.path.exists(src):
            shutil.copyfile(src, dst)
        elif not os.path.exists(dst):
            raise FileNotFoundError(f"图片源与归档副本均不存在: {src}")

    doc = Document(DST)

    # 3. 改编号（整段重写）
    for p in doc.paragraphs:
        if f"HSEZ-FKTZ[{OLD_NO}]" in p.text:
            new_text = p.text.replace(f"HSEZ-FKTZ[{OLD_NO}]", f"HSEZ-FKTZ[{NEW_NO}]")
            for run in list(p.runs):
                run._element.getparent().remove(run._element)
            nr = p.add_run(new_text)
            set_run_font(nr, name="仿宋_GB2312", size=10.5)
            break

    # 4. 清残留：删"下页附"提示行 + 多余表
    for p in doc.paragraphs:
        if "下页附" in p.text and "照片" in p.text:
            p._p.getparent().remove(p._p)
            break
    while len(doc.tables) > 1:
        doc.tables[1]._tbl.getparent().remove(doc.tables[1]._tbl)

    # 5. 重建主表正文
    cell = doc.tables[0].cell(0, 0)
    clear_cell(cell)
    rows = [
        (ZHUSONG, True, None),
        (CHAOSONG, True, None),
        ("", False, None),
        (SHIYOU, False, None),
        (PARA_V1, False, None),
        (PARA_V2, False, None),
        (PARA_V3, False, None),
        ("特此通知", False, None),
        ("签发单位（章）：", False, None),
        ("签发人：", False, WD_ALIGN_PARAGRAPH.CENTER),
        (f"日期：{DATE}", False, WD_ALIGN_PARAGRAPH.JUSTIFY),
    ]
    for text, bold, align in rows:
        pp = cell.add_paragraph()
        set_run_font(pp.add_run(text), name="宋体", size=12, bold=bold)
        if align is not None:
            pp.alignment = align

    # 6. 添加图片附件表（2列×1行，Table Grid）
    img_tbl = doc.add_table(rows=1, cols=2)
    img_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    # 母本无 Table Grid 样式，直接给表格加边框
    tbl_pr = img_tbl._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tbl_pr.append(borders)
    for i, (label, imgpath) in enumerate([
        ("图1 墙顶梁混凝土被大面积凿除露筋 2026年8月14日10时12分现场取证", IMG1_DST),
        ("图2 作业人员违规凿洞作业 2026年8月14日9时58分现场取证", IMG2_DST),
    ]):
        c = img_tbl.cell(0, i)
        c.paragraphs[0].text = ""
        p_label = c.paragraphs[0]
        set_run_font(p_label.add_run(label), name="宋体", size=10.5, bold=False)
        p_img = c.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p_img.add_run()
        run.add_picture(imgpath, width=Cm(7.2))

    doc.save(DST)
    print("处罚单已生成:", DST)

if __name__ == "__main__":
    main()
