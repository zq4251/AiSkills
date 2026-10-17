# -*- coding: utf-8 -*-
"""
监理工程师通知单生成脚本（参数化）
用法示例见文件底部 build_notice() 调用。
关键：复制模板 -> 改编号 -> 清空主表格重建正文 -> (可选)嵌图 -> 保存 -> 校验
Windows venv: C:\\Users\\张谦\\.workbuddy\\binaries\\python\\envs\\default\\Scripts\\python.exe
"""
import shutil, os, copy
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT = "宋体"
PT14 = Pt(14)  # 四号
LS22 = Pt(22)  # 固定行距 22 磅
AL = {"L": WD_ALIGN_PARAGRAPH.LEFT, "R": WD_ALIGN_PARAGRAPH.RIGHT,
      "C": WD_ALIGN_PARAGRAPH.CENTER, "J": WD_ALIGN_PARAGRAPH.JUSTIFY, None: None}

def set_font(run, font=FONT, size=PT14, bold=False):
    run.font.name = font; run.font.size = size; run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rF = rPr.find(qn('w:rFonts'))
    if rF is None:
        rF = OxmlElement('w:rFonts'); rPr.append(rF)
    rF.set(qn('w:eastAsia'), font); rF.set(qn('w:ascii'), font); rF.set(qn('w:hAnsi'), font)

def build_notice(src_template, out_path, new_no, old_no,
                 recipient, subject, intro, problem, orders,
                 issue_date, images=None):
    """
    src_template: 参考模板docx路径(最新同类通知单)
    out_path: 输出docx路径; 若被Word锁定请改 xxx_修正.docx
    new_no/old_no: 如 'Z021'/'Z020' (脚本把模板编号 old->new)
    recipient: 致: 单位, 通常 '中交第三公路工程局有限公司'
    subject: 事由(不含'关于'?建议含) 如 '关于...的质量安全问题'
    intro: 引言, 如 '我方在现场巡查时发现，...存在以下质量安全问题：'
    problem: 问题描述段(用户口述verbatim + 后果 + 规范)
    orders: list[str] 整改指令(不带序号前缀,脚本自动加 一/二/三/四)
    issue_date: 如 '2026年07月20日'
    images: list[str] 图片路径, 可None
    """
    if images:
        for p in images:
            if not os.path.isfile(p):
                raise FileNotFoundError(f"图片缺失: {p}")
    shutil.copyfile(src_template, out_path)
    doc = Document(out_path)

    # 改编号: 模板标题段常被拆成多个 run, 段落级重建最稳
    for p in doc.paragraphs:
        if "Q/WHB" in p.text and old_no in p.text:
            align = p.alignment
            new_text = p.text.replace(old_no, new_no)
            for r in p.runs:
                r.text = ""
            run = p.runs[0] if p.runs else p.add_run()
            run.text = new_text
            set_font(run, size=Pt(10.5))
            p.alignment = align
            break

    # 处理"下页附质量问题图片"提示 & 模板自带图片表
    for p in doc.paragraphs:
        if "下页附质量问题图片" in p.text:
            if not images:
                for r in p.runs:
                    if "下页附质量问题图片" in r.text or r.text == "\n": r.text = ""
            break
    if len(doc.tables) > 1:  # 删模板自带图片表(可能不止一个, 从末尾循环删至只剩主表)
        while len(doc.tables) > 1:
            t1 = doc.tables[-1]._tbl; t1.getparent().remove(t1)

    # 清理注文段(含"注：本表一式三份")之后的多余空段/表格:
    # 模板Z027注文后遗留5~7个空段会把图片表挤出空白页; 照样板Z028只保留1个分页符空段(有图时)
    body = doc.element.body
    note_p = None
    for el in body:
        if el.tag == qn('w:p') and '注：本表一式三份' in ''.join(el.itertext()):
            note_p = el; break
    if note_p is not None:
        for el in list(note_p.itersiblings()):
            if el.tag == qn('w:sectPr'): break
            el.getparent().remove(el)
        if images:
            # 2026-09-15 内联固化: 含图时脚本自动补「下页附质量问题图片」提示行(宋体10.5pt)
            # 此前脚本会把该行随注文段后的兄弟元素一并删掉, 需在调用方手工补插(SKILL.md 旧坑点),
            # 现统一由脚本保证, 元素顺序: 主表格 → 注文段 → 提示行 → 分页符空段 → 图片表
            tip_el = copy.deepcopy(note_p)
            for _r in tip_el.findall(qn('w:r')):
                tip_el.remove(_r)
            note_p.addnext(tip_el)
            tip_p = Paragraph(tip_el, doc._body)
            set_font(tip_p.add_run("下页附质量问题图片"), size=Pt(10.5))
            p_el = OxmlElement('w:p')
            r = OxmlElement('w:r'); br = OxmlElement('w:br')
            br.set(qn('w:type'), 'page'); r.append(br); p_el.append(r)
            tip_el.addnext(p_el)

    # 清理顶部空段(标题"监 理 通 知 单"与"工程名称"之间的空段, 安全类模板027遗留):
    # 该空段占一行1.5倍行距, 长正文时会把注文挤出第一页 (实测A027删除后2页变回)
    body = doc.element.body
    els = list(body)
    for i in (1, 2, 3):
        if i < len(els) and els[i].tag == qn('w:p') and len(''.join(els[i].itertext()).strip()) == 0:
            els[i].getparent().remove(els[i]); break

    # 重建主表格正文
    cell = doc.tables[0].rows[0].cells[0]
    for p in list(cell.paragraphs):     # 先清空单元格原有段落
        p._p.getparent().remove(p._p)

    # 主表格行高: atLeast 11000twips(19.4cm), 撑满页面使落款贴底、注文贴页面底部
    # 2026-08-07 14:09 修正: 11604twips 时顶部三段+表格+注文两行总高超内容区711pt,
    # Word 渲染恰好放下但 WPS/预览面板行高略大即溢出到第二页; 减为11000留30pt余量
    tr = doc.tables[0].rows[0]._tr
    trPr = tr.get_or_add_trPr()
    for th in trPr.findall(qn('w:trHeight')):
        trPr.remove(th)
    th = OxmlElement('w:trHeight')
    th.set(qn('w:val'), '11000')
    th.set(qn('w:hRule'), 'atLeast')
    trPr.insert(0, th)

    def addp(segs, align=None, size=PT14, indent_chars=0,
             right=None, right_chars=None, spacing=True):
        p = cell.add_paragraph()
        if spacing:
            p.paragraph_format.line_spacing = LS22   # 固定 22 磅
        if align is not None: p.alignment = AL[align]
        if indent_chars or right is not None:
            ind = p._p.get_or_add_pPr().get_or_add_ind()
            if indent_chars:
                ind.set(qn('w:firstLineChars'), str(indent_chars * 100))
                ind.set(qn('w:firstLine'), str(indent_chars * 280))  # 每字符14pt=280twips
            if right is not None:
                ind.set(qn('w:right'), str(int(right)))
                if right_chars is not None:
                    ind.set(qn('w:rightChars'), str(right_chars))
        for text, bold in segs:
            set_font(p.add_run(text), size=size, bold=bold)
        return p

    addp([(" 致：", False), (recipient, False)], None)
    addp([("事由：", True), (subject, False)], "L")
    addp([("内容：", False)], "L")
    addp([(intro, False)], "L", indent_chars=2)
    addp([(problem, False)], "L", indent_chars=2)
    addp([("现就以上问题指令整改：", False)], "L")
    cn = "一二三四五六七八九十"
    for i, od in enumerate(orders):
        addp([(f"{cn[i]}、{od}", False)], "L")
    # 落款: 空段R×1 + 盖章(右对齐,右缩880) + 签字(右对齐,右缩2140)
    # V2(2026-08-07 用户确认): 以盖章行为基准, 日期行右对齐+右缩880, 日期末端与盖章行末端对齐
    # 落款段显式22pt行距: 模板默认继承行距实测31.3pt/段, 长正文(A027共23行)时会把注文挤出第一页;
    # 空段从2个减为1个同样为此 (实测A027: 顶部空段删除+落款压缩后 3页→2页)
    addp([("", False)], "R")
    addp([("项目监理机构（盖章）", False)], "R", right=880, right_chars=419)
    addp([("总／专业监理工程师（签字）", False)], "R", right=2140, right_chars=1019)
    addp([(issue_date, False)], "R", right=880, right_chars=419)

    # 嵌图: 2列 x N行, 每格清空后 标签段+图片段
    if images:
        # 恢复"下页附质量问题图片"提示(若被删)
        n = len(images); ncols = 2; nrows = (n + 1) // 2
        tbl = doc.add_table(rows=nrows, cols=ncols); tbl.style = 'Table Grid'
        for k, img in enumerate(images):
            r, c = k // 2, k % 2
            cc = tbl.rows[r].cells[c]
            for pp in list(cc.paragraphs):   # 关键: 先清空
                pp._p.getparent().remove(pp._p)
            cc.width = Cm(8)
            pl = cc.add_paragraph(); pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_font(pl.add_run(f"图{k+1}"), size=Pt(10.5), bold=True)
            pi = cc.add_paragraph(); pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pi.add_run().add_picture(img, width=Inches(2.7))

    doc.save(out_path)
    return out_path

def verify(path):
    d = Document(path)
    blip = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
    imgs = sum(len(c._element.findall('.//' + blip))
               for t in d.tables for row in t.rows for c in row.cells)
    print("tables:", len(d.tables), "images:", imgs)
    return imgs

if __name__ == "__main__":
    print("请在调用方 import build_notice 并传参; 见 SKILL.md 示例。")
