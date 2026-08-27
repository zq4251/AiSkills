---
name: gov-doc-format
description: 将 Word(.docx) 文档按 GB/T 9704-2012 党政机关公文格式规范化排版（页面边距、标题、正文、标题层级、落款），并可选插入现场照片作为文末附件。触发词：公文格式 / 按公文排版 / 党政机关公文格式 / GB/T 9704 / 规范化 docx / 用公文格式修改 / 用公文格式排版这份文档。
agent_created: true
---

# 公文格式排版（gov-doc-format）

## 适用场景
- 用户要把一份 docx（情况说明、报告、请示、纪要、通知等）按党政机关公文格式排版。
- 用户说「用公文格式排版/修改这份文档」「按公文格式规范化」。
- 可选：在文末插入执行措施后的现场照片作为「附件」佐证。

## 公文规范参数（权威标准，照此套用）
| 要素 | 规范 |
|---|---|
| 页面 | A4（21×29.7cm），上 3.7 / 下 3.5 / 左 2.8 / 右 2.6 cm，装订线 0 |
| 标题 | 方正小标宋简体 二号(22pt) 居中；标题下空一行 |
| 正文 | 仿宋_GB2312 三号(16pt)，固定行距 28 磅，段首缩进 2 字符（=32pt@16pt）|
| 一级标题（一、二、…）| 黑体 三号，顶格（无缩进）|
| 二级标题（（一）（二））| 楷体_GB2312 三号 |
| 落款（机关署名 / 签字 / 日期）| 右对齐，仿宋三号 |
| 禁忌 | 项目符号「·」、聊天残片（AI 反问等）、合并一段的「标题+正文」|

## 执行 SOP
1. 用 python-docx 读取原文，提取全部段落文本与结构。
   - **清理**：删除明显不属于公文的聊天残片（如「为了让这份说明更完整，请问…」类 AI 反问段落）。
   - **拆分**：原文中「一级标题 + 正文」挤在同一段的，拆成独立标题段 + 正文段。
   - **转化**：把「· 」项目符号误用的子项还原为规范缩进正文；「特此说明。」归正为段首缩进正文。
2. 新建 Document，套用上方规范参数重建（见下方代码模板）。
3. 输出为 `<原名>_公文格式.docx`，**绝不覆盖原稿**。
4. （可选）用户要求插照片时：照片作**文末附件**集中排版，自动居中、统一宽度 ~15cm、加图注（图1 / 图2 …），落款前插入「附件：…共 X 张」。
5. 校验页面 / 字体 / 缩进 / 对齐后交付。
6. **输出「待补全信息清单」**（关键，用户会据此补全）：扫描成品，把所有我缺/未确定的信息显式列给用户，包括：
   - 文档内 `XXXX` 等占位符；
   - 缺失的事实数据（如日期、人数、地点、文号、主送机关、台风/预警名称等原文未给且无据可查的）；
   - 结构性待定项（如是否需要附件、主送机关写谁、是否要红头/发文字号）；
   - 提示字体若本机缺失需安装（方正小标宋简体 / 仿宋_GB2312）。
   切勿替用户编造事实；凡原文没有、又无法核实的内容，一律进清单，不擅自写入正文。

## python-docx 代码模板（可直接套用）
```python
# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn

TITLE_FONT = '方正小标宋简体'
HEI = '黑体'
FANG = '仿宋_GB2312'

def set_run_font(run, eastasia, size, bold=False, ascii_font=None):
    run.font.name = ascii_font or eastasia
    run.font.size = Pt(size)
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = rPr.makeelement(qn('w:rFonts'), {})
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), eastasia)
    if ascii_font:
        rFonts.set(qn('w:ascii'), ascii_font)
        rFonts.set(qn('w:hAnsi'), ascii_font)

def title_para(doc, text):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format; pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(33); pf.first_line_indent = Pt(0)
    set_run_font(p.add_run(text), TITLE_FONT, 22, ascii_font=TITLE_FONT)

def body_para(doc, text, bold_label=None):
    p = doc.add_paragraph(); pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY; pf.line_spacing = Pt(28)
    pf.first_line_indent = Pt(32)   # 段首缩进 2 字符 @16pt
    if bold_label:
        set_run_font(p.add_run(bold_label), FANG, 16, bold=True)
        set_run_font(p.add_run(text), FANG, 16)
    else:
        set_run_font(p.add_run(text), FANG, 16)

def h1_para(doc, text):
    p = doc.add_paragraph(); pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY; pf.line_spacing = Pt(28)
    pf.first_line_indent = Pt(0)
    set_run_font(p.add_run(text), HEI, 16)

def sign_para(doc, text):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pf = p.paragraph_format; pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(28); pf.first_line_indent = Pt(0)
    set_run_font(p.add_run(text), FANG, 16)

def build(src, out, title, body_blocks, sign_block):
    """body_blocks: list of (kind, text)  kind∈{'body','h1','body_bold'}
       body_bold 的 text 形如 ('办公及生活区：', '已对…')"""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
    sec.top_margin = Cm(3.7); sec.bottom_margin = Cm(3.5)
    sec.left_margin = Cm(2.8); sec.right_margin = Cm(2.6)
    normal = doc.styles['Normal']
    normal.font.name = FANG; normal.font.size = Pt(16)
    normal.element.rPr.rFonts.set(qn('w:eastAsia'), FANG)

    title_para(doc, title)
    sp = doc.add_paragraph(); sp.paragraph_format.line_spacing = Pt(28)
    for kind, val in body_blocks:
        if kind == 'body':
            body_para(doc, val)
        elif kind == 'h1':
            h1_para(doc, val)
        elif kind == 'body_bold':
            body_para(doc, val[1], bold_label=val[0])
    for s in sign_block:
        sign_para(doc, s)
    doc.save(out)

# 插入现场照片（文末附件）：add_photos(doc, [paths], after_para)
def add_photos(doc, image_paths, width_cm=15.0):
    n = 0
    for path in image_paths:
        n += 1
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(path, width=Cm(width_cm))
        cap = doc.add_paragraph(); cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(cap.add_run(f"图{n}"), FANG, 12)
    return n
```

## 注意事项
- 字体若本机未装会回退（建议安装 方正小标宋简体 / 仿宋_GB2312；缺失时 Word 自动替换，不影响版式结构）。
- 保留 `XXXX` 等占位符待用户填；**不擅自补事实数据**（如撤离总人数、避险地点、台风名称）。
- **每次交付必须附「待补全信息清单」**：把缺失/不确定的信息逐条列清，用户照单补全即可；绝不臆造事实。这是本 skill 的硬性要求，跨不同材料（报告/请示/纪要/通知…）一律适用。
- 长标题会自动换行，居中即可，无需手动断行。
- 多页文档 (>50 页) 可分章节处理，便于用户逐段 review。
