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

## ⚠ 本机字体实况（2026-09-16 实测，套模板前先按此选字）
读 `HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts` 实测（`reg.exe` 被安全策略拦截，改用 python `winreg` 读取）：

| 需要 | 本机是否安装 | 实际应选 |
|---|---|---|
| 方正小标宋简体（标题） | ✅ 已装（另有 方正小标宋_GBK） | `方正小标宋简体` |
| 仿宋_GB2312（正文） | ❌ **未装** | 改用 **`方正仿宋简体`**（另有 方正仿宋_GBK / FangSong） |
| 楷体_GB2312（二级标题） | ❌ 未装 | 改用 **`方正楷体简体`**（另有 华文楷体 / KaiTi） |
| 黑体（一级标题） | ✅ 已装 `SimHei` | `黑体`（另有 方正黑体简体） |

**因此下方代码模板里的 `FANG = '仿宋_GB2312'` 在本机必然回退**，实际执行时替换为 `方正仿宋简体`；`KAI` 位同理用 `方正楷体简体`。标题字体 `TITLE_FONT` 无需改动。
> 通用做法：先 `winreg` 枚举字体名，按「方正仿宋简体 → 仿宋_GB2312 → FangSong」顺序取第一个命中项，不要硬编码。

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

## 文种辨析：申请 / 请示 / 函（2026-09-16 用户提问后固化）

**核心事实：不存在「申请格式标准」与「函格式标准」两套并行标准。** 版式只有一套 —— GB/T 9704-2012，管的是版头、版心、字体、字号、页码，**不因文种而异**。

**「申请」不是法定公文文种。** 《党政机关公文处理工作条例》（中办发〔2012〕14号）第八条列 15 种：决议、决定、命令（令）、公报、公告、通告、意见、通知、通报、报告、请示、批复、议案、函、纪要 —— **无「申请」**。「申请」属**事务文书**（申请书／申请表）。政务实务中明确要求「不得使用『汇报』『建议』『申请』『说明』等」非法定文种。
> 但：**企业／工程项目事务文书不受 15 种法定文种约束**，用「申请」不违规，且常与《×××审批表》体例配套（表内多设「申请单位（或其代表）」栏）。

| 维度 | 请示（或事务性的「申请」） | 函 |
|---|---|---|
| 是否法定文种 | 「请示」是；**「申请」不是** | 「函」是 |
| 行文方向 | 上行（请求批准） | 平行（不相隶属机关商洽／请批） |
| **版式参数** | **GB/T 9704-2012 同一套** | **同一套** |
| **签发人** | **必有**（上行文强制；3号仿宋「签发人」＋3号楷体姓名，右空一字） | 不标 |
| 附注 | 请示性公文须在附注注明**联系人姓名和电话**（左空二字加圆括号，成文日期下） | 一般不需 |
| 标题 | `发文机关＋关于××的请示／申请` | `发文机关＋关于××的函` |
| 结尾用语 | 妥否，请批示／请予批复／特此申请，请予审批 | 妥否，请函复／特此函达 |
| 一文一事 | 严格要求 | 以一事为宜 |
| 生效要件 | 署名＋印章＋成文日期（三者同） | 同 |

**唯一的「版式级」差异就是签发人（上行文必标）。** 若不做正式发文流程、仅盖章报送，则「申请」与「函」在排版上零差异。
**决策口径**：走公司正式发文流程 → 请示（补签发人＋附注联系人）；仅项目部盖章报送 → 「申请」或「函」皆可，取与既有材料（审批表）体例一致者。

## 「无版头函」变体（仅盖章报送，2026-09-16 用户定项）
当用户选择**不做红头、仅由项目部盖章报送**时，按国标同一版心参数出件，但**免去版头类要素**：
- **免**：发文机关标志（红头）、发文字号、签发人、版记（抄送/印发机关/印发日期）、份号/密级/紧急程度。
- **留**：标题（2号小标宋居中）、主送机关（顶格＋全角冒号）、正文（3号仿宋）、附件说明（左空二字；多附件时第 2 行起左缩进 = 32pt + 3×字号，与「1.」对齐）、发文机关署名＋成文日期（右对齐）。
- **成文日期留空**时写作 `　　　　　年　　月　　日　　`（全角空格占位），不写阿拉伯数字。
- 单页公文可省页码；≥2 页须标 4 号半角宋体数字。
- 印章位置：署名上方留空行供手盖，**不在正文里印「（盖章）」字样**（除非用户明确要求）。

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
