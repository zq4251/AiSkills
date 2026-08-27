# -*- coding: utf-8 -*-
import json, datetime
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

DATA = "D:/WorkBuddy-space/2026-07-28-08-51-23/ledger_data.json"
OUT = "D:/项目/黄石二中/16.【十六】监理通知及回复单、工作联系单、备忘录/监理工程师通知单台账（序号-时间-内容-地点）.docx"
FONT = "宋体"
HEI = "微软雅黑"

with open(DATA, encoding="utf-8") as f:
    rows = json.load(f)

quality = [r for r in rows if r["cat"] == "质量"]
safety  = [r for r in rows if r["cat"] == "安全"]

doc = Document()
# 页面: A4 横向更宽? 用纵向A4, 缩边距
sec = doc.sections[0]
sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
sec.left_margin = Cm(1.8); sec.right_margin = Cm(1.8)
sec.top_margin = Cm(2.0); sec.bottom_margin = Cm(2.0)

def set_run(r, size=10.5, bold=False, font=FONT, color=None):
    r.font.name = font; r.font.size = Pt(size); r.font.bold = bold
    if color: r.font.color.rgb = RGBColor(*color)
    rPr = r._element.get_or_add_rPr()
    rF = rPr.find(qn('w:rFonts'))
    if rF is None:
        rF = OxmlElement('w:rFonts'); rPr.append(rF)
    rF.set(qn('w:eastAsia'), font); rF.set(qn('w:ascii'), font); rF.set(qn('w:hAnsi'), font)

def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement('w:shd')
    sh.set(qn('w:val'), 'clear'); sh.set(qn('w:color'), 'auto'); sh.set(qn('w:fill'), hexcolor)
    tcPr.append(sh)

def set_cell(cell, text, size=10.5, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, color=None, fill=None):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]; p.alignment = align
    p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(1)
    r = p.add_run(text); set_run(r, size=size, bold=bold, color=color)
    if fill: shade(cell, fill)

# ---- 标题 ----
t = doc.add_paragraph(); t.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = t.add_run("黄石二中新校区（一期）建设项目"); set_run(r, size=16, bold=True, font=HEI)
t2 = doc.add_paragraph(); t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = t2.add_run("监理工程师通知单台账"); set_run(r, size=18, bold=True, font=HEI)
# 说明行
info = doc.add_paragraph(); info.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = info.add_run(f"编号段：Q/WHB/R26-A3-JL0265　　统计范围：全部（质量类 {len(quality)} 份 + 安全类 {len(safety)} 份，共 {len(rows)} 份）　　制表日期：{datetime.date.today().strftime('%Y年%m月%d日')}")
set_run(r, size=9, font=FONT, color=(0x60,0x60,0x60))
doc.add_paragraph()

HEADER = ["序号", "通知单编号", "时间点", "相关内容", "发生的地点", "闭合状态"]
WIDTHS = [Cm(1.1), Cm(3.3), Cm(2.1), Cm(6.9), Cm(2.2), Cm(1.8)]
HEAD_FILL = "1F3A5F"   # 深蓝
ALT_FILL  = "EEF3F9"   # 浅蓝交替

# 闭合状态（手工确认口径，每次更新台账时按最新实际调整阈值）
STATUS_COLOR = {"未回复": (0xC0, 0x00, 0x00), "待确认": (0xBF, 0x8F, 0x00)}
def closure_status(no):
    if no.startswith("Z"):
        n = int(no[1:])
        if n <= 20:
            return "已闭合"
        if n == 23:
            return "待确认"
        return "未回复"
    if no.startswith("A"):
        n = int(no[1:])
        if n == 27:
            return "未回复"
        return "已闭合"
    return "已闭合"

def build_section(title, data, prefix_no):
    # 小标题
    st = doc.add_paragraph()
    r = st.add_run(title); set_run(r, size=13, bold=True, font=HEI, color=(0x1F,0x3A,0x5F))
    st.paragraph_format.space_before = Pt(6); st.paragraph_format.space_after = Pt(3)

    tbl = doc.add_table(rows=1, cols=len(HEADER))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"
    # 表头（跨页重复：tblHeader，2026-08-07 用户要求）
    for i, h in enumerate(HEADER):
        set_cell(tbl.rows[0].cells[i], h, size=10.5, bold=True, color=(0xFF,0xFF,0xFF), fill=HEAD_FILL)
        tbl.rows[0].cells[i].width = WIDTHS[i]
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement('w:tblHeader'); th.set(qn('w:val'), 'true'); trPr.append(th)
    # 数据行
    for idx, item in enumerate(data, 1):
        cells = tbl.add_row().cells
        stt = closure_status(item["no"])
        vals = [str(idx), item["full_no"] or item["no"], item["date"], item["subject"], item["loc"], stt]
        aligns = [WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER,
                  WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER]
        fill = ALT_FILL if idx % 2 == 0 else None
        for i, v in enumerate(vals):
            set_cell(cells[i], v, size=10, align=aligns[i], fill=fill,
                     color=STATUS_COLOR.get(v) if i == 5 else None)
            cells[i].width = WIDTHS[i]
    doc.add_paragraph()

build_section(f"一、质量类（共 {len(quality)} 份）", quality, "Z")
build_section(f"二、安全类（共 {len(safety)} 份）", safety, "A")

# 备注
def missing(prefix, items):
    nums = sorted(int(r["no"][len(prefix):]) for r in items
                  if r["no"].startswith(prefix) and r["no"][len(prefix):].isdigit())
    if not nums:
        return []
    return [f"{prefix}{n:03d}" for n in range(nums[0], nums[-1] + 1) if n not in nums]

mis_q = missing("Z", quality)
mis_s = missing("A", safety)
latest_q = max((r["no"] for r in quality), default="")
latest_s = max((r["no"] for r in safety), default="")

note = doc.add_paragraph()
r = note.add_run("备注：")
set_run(r, size=9, bold=True, color=(0x99,0x33,0x33))
if mis_q or mis_s:
    miss_txt = "① 质量类编号缺 " + (", ".join(mis_q) if mis_q else "无") + \
               "；安全类编号缺 " + (", ".join(mis_s) if mis_s else "无") + \
               "，系原始归档文件即缺号，本台账如实反映；"
else:
    miss_txt = "① 质量类与安全类编号均连续无缺号；"
r = note.add_run(miss_txt +
                 "② “相关内容”取自各通知单“事由”栏；“发生的地点”依据事由及正文涉及部位归纳，"
                 "个别泛指“施工现场”者为原文未明确具体楼栋；"
                 f"③ 最新签发：质量类 {latest_q}、安全类 {latest_s}；"
                 "④ 闭合状态为人工确认口径（截至2026-08-07）：安全类除A027外全部闭合；"
                 "质量类Z020及之前全部闭合，Z020之后仅Z023待确认，其余未回复。")
set_run(r, size=9, color=(0x66,0x66,0x66))

doc.save(OUT)
print("LEDGER SAVED:", OUT)
print("质量", len(quality), "安全", len(safety), "共", len(rows))
