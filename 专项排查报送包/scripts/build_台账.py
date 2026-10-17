# -*- coding: utf-8 -*-
"""生成《火灾风险隐患排查整治台账》工作簿。"""
try:
    import openpyxl
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", "openpyxl>=3.1.0"])
    import openpyxl

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter


def xl_color(css_hex: str) -> str:
    value = css_hex.removeprefix("#").upper()
    if len(value) != 6:
        raise ValueError(f"Expected #RRGGBB, got: {css_hex}")
    return "FF" + value


XL_HEADER_BG = xl_color("#4472C4")
XL_HEADER_FG = xl_color("#FFFFFF")
XL_INPUT_BG = xl_color("#D9E2F3")
XL_SUM_BG = xl_color("#2F5597")
XL_BORDER = xl_color("#BFBFBF")
XL_GREEN_BG = xl_color("#C6EFCE")
XL_GREEN_FG = xl_color("#006100")
XL_RED_BG = xl_color("#FFC7CE")
XL_RED_FG = xl_color("#9C0006")
XL_YELLOW_BG = xl_color("#FFEB9C")
XL_YELLOW_FG = xl_color("#9C6500")

THIN = Side(style="thin", color=XL_BORDER)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

F_HEADER = Font(name="微软雅黑", size=10, bold=True, color=XL_HEADER_FG)
F_BODY = Font(name="宋体", size=10)
F_SUM = Font(name="微软雅黑", size=10, bold=True, color=XL_HEADER_FG)
F_TITLE = Font(name="微软雅黑", size=13, bold=True)
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_L = Alignment(horizontal="left", vertical="center", wrap_text=True)

# 锚点：表头=第1行，数据区=第2~21行（预留 20 行录入），无合计行
HDR_ROW = 1
DATA_START = 2
DATA_END = 21
ROWS = DATA_END - DATA_START + 1

SCOPE = ["EPC及施工项目现场", "办公区及实验室", "其他场所及专项作业"]
CATS = ["消防安全管理与制度", "临时用电及充电", "易燃可燃材料管理", "动火作业", "消防设施器材",
        "消防通道与疏散", "重点部位（宿舍食堂库房）", "危险品与化学品", "改造施工与防火分隔",
        "有限空间作业", "教育培训与应急演练", "其他"]
LEVELS = ["高", "中", "低"]
DONE = ["已完成", "整改中", "未整改"]

wb = Workbook()
wb.properties.title = "火灾风险隐患排查整治台账"

# ============ Sheet 1: 排查整治台账 ============
ws = wb.active
ws.title = "排查整治台账"
ws.sheet_properties.tabColor = "4472C4"

COLS = [
    ("序号", 6, "序号", AL_C),
    ("排查日期", 12, "日期", AL_C),
    ("排查范围", 20, "枚举", AL_C),
    ("排查部位", 18, "文本", AL_L),
    ("隐患描述", 34, "文本", AL_L),
    ("隐患类别", 16, "枚举", AL_C),
    ("风险等级", 9, "枚举", AL_C),
    ("整改措施", 34, "文本", AL_L),
    ("整改责任人", 11, "文本", AL_C),
    ("资金落实", 12, "文本", AL_C),
    ("整改时限", 12, "日期", AL_C),
    ("应急预案", 18, "文本", AL_L),
    ("整改完成情况", 13, "枚举", AL_C),
    ("整改状态", 11, "计算列", AL_C),
    ("验收人", 10, "文本", AL_C),
    ("验收日期", 12, "日期", AL_C),
    ("影像资料编号", 14, "文本", AL_C),
    ("备注", 26, "文本", AL_L),
]
for i, (name, width, _t, _al) in enumerate(COLS, start=1):
    c = ws.cell(row=HDR_ROW, column=i, value=name)
    c.font = F_HEADER
    c.fill = PatternFill("solid", start_color=XL_HEADER_BG)
    c.alignment = AL_C
    c.border = BORDER
    ws.column_dimensions[get_column_letter(i)].width = width
ws.row_dimensions[HDR_ROW].height = 28

for r in range(DATA_START, DATA_END + 1):
    for i, (_name, _w, ftype, al) in enumerate(COLS, start=1):
        c = ws.cell(row=r, column=i)
        c.font = F_BODY
        c.alignment = al
        c.border = BORDER
        if ftype == "日期":
            c.number_format = "YYYY-MM-DD"
        c.fill = PatternFill("solid", start_color=XL_INPUT_BG)
    ws.row_dimensions[r].height = 30

# 计算列：序号 / 整改状态（关键输入为空时返回空白）
for r in range(DATA_START, DATA_END + 1):
    ws.cell(row=r, column=1, value=f'=IF(COUNTA($B{r}:$E{r})=0,"",ROW()-{HDR_ROW})')
    ws.cell(row=r, column=14, value=(
        f'=IF(OR($K{r}="",$M{r}=""),"",IF($M{r}="已完成","已闭环",'
        f'IF($K{r}<TODAY(),"已逾期","未到期")))'
    ))
for r in range(DATA_START, DATA_END + 1):
    for col in (1, 14):
        cc = ws.cell(row=r, column=col)
        cc.fill = PatternFill("solid", start_color=XL_INPUT_BG)

# 数据验证
dvs = [
    ("C", SCOPE), ("F", CATS), ("G", LEVELS), ("M", DONE),
]
for col, opts in dvs:
    dv = DataValidation(type="list", formula1='"' + ",".join(opts) + '"', allow_blank=True, showDropDown=False)
    dv.errorTitle = "取值不在范围内"
    dv.error = "请从下拉列表中选择。"
    ws.add_data_validation(dv)
    dv.add(f"{col}{DATA_START}:{col}{DATA_END}")

# 条件格式
rng_m = f"M{DATA_START}:M{DATA_END}"
rng_n = f"N{DATA_START}:N{DATA_END}"
rng_g = f"G{DATA_START}:G{DATA_END}"
ws.conditional_formatting.add(rng_m, CellIsRule(
    operator="equal", formula=['"已完成"'],
    fill=PatternFill("solid", start_color=XL_GREEN_BG), font=Font(name="宋体", size=10, color=XL_GREEN_FG)))
ws.conditional_formatting.add(rng_m, CellIsRule(
    operator="equal", formula=['"整改中"'],
    fill=PatternFill("solid", start_color=XL_YELLOW_BG), font=Font(name="宋体", size=10, color=XL_YELLOW_FG)))
ws.conditional_formatting.add(rng_m, CellIsRule(
    operator="equal", formula=['"未整改"'],
    fill=PatternFill("solid", start_color=XL_RED_BG), font=Font(name="宋体", size=10, color=XL_RED_FG)))
ws.conditional_formatting.add(rng_n, CellIsRule(
    operator="equal", formula=['"已逾期"'],
    fill=PatternFill("solid", start_color=XL_RED_BG), font=Font(name="宋体", size=10, color=XL_RED_FG)))
ws.conditional_formatting.add(rng_g, CellIsRule(
    operator="equal", formula=['"高"'],
    font=Font(name="宋体", size=10, bold=True, color=XL_RED_FG)))

ws.freeze_panes = "B2"
ws.auto_filter.ref = f"A{HDR_ROW}:R{DATA_END}"
ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.print_title_rows = f"{HDR_ROW}:{HDR_ROW}"

# ============ Sheet 2: 统计汇总 ============
st = wb.create_sheet("统计汇总")
st.column_dimensions["A"].width = 26
st.column_dimensions["B"].width = 12
st.column_dimensions["C"].width = 46

T = "排查整治台账"


def header_row(row, labels, widths_cols):
    for col, lab in widths_cols:
        c = st[f"{col}{row}"]
        c.value = lab
        c.font = F_HEADER
        c.fill = PatternFill("solid", start_color=XL_HEADER_BG)
        c.alignment = AL_C
        c.border = BORDER


st.merge_cells("A1:C1")
c = st["A1"]
c.value = "火灾风险隐患排查整治统计汇总"
c.font = F_TITLE
c.alignment = AL_C
st.row_dimensions[1].height = 26

header_row(2, None, [("A", "统计指标"), ("B", "数值"), ("C", "统计口径")])
KPIS = [
    ("排查隐患条目总数", f'=COUNTA({T}!$E${DATA_START}:$E${DATA_END})', "台账“隐患描述”列已填写的条数"),
    ("已完成整改（项）", f'=COUNTIF({T}!$M${DATA_START}:$M${DATA_END},"已完成")', "台账“整改完成情况”＝已完成"),
    ("整改中（项）", f'=COUNTIF({T}!$M${DATA_START}:$M${DATA_END},"整改中")', "台账“整改完成情况”＝整改中"),
    ("未整改（项）", f'=COUNTIF({T}!$M${DATA_START}:$M${DATA_END},"未整改")', "台账“整改完成情况”＝未整改"),
    ("整改完成率", '=IF(OR($B$3="",$B$3=0),"",$B$4/$B$3)', "已完成整改 ÷ 条目总数（分母空或 0 时留空）"),
    ("已逾期未闭环（项）", f'=COUNTIF({T}!$N${DATA_START}:$N${DATA_END},"已逾期")', "整改时限已过且未标记完成"),
    ("高风险条目（项）", f'=COUNTIF({T}!$G${DATA_START}:$G${DATA_END},"高")', "台账“风险等级”＝高，用于高风险点清单"),
]
r = 3
for name, formula, note in KPIS:
    st.cell(row=r, column=1, value=name).font = F_BODY
    st.cell(row=r, column=2, value=formula).font = F_BODY
    st.cell(row=r, column=3, value=note).font = F_BODY
    for cc in ("A", "B", "C"):
        cell = st[f"{cc}{r}"]
        cell.border = BORDER
        cell.alignment = AL_C if cc == "B" else AL_L
        if cc == "B":
            cell.fill = PatternFill("solid", start_color=XL_INPUT_BG)
    r += 1
st["B7"].number_format = "0.00%"
st["A3"].font = F_BODY

st.conditional_formatting.add("B7", CellIsRule(
    operator="greaterThanOrEqual", formula=["1"],
    fill=PatternFill("solid", start_color=XL_GREEN_BG), font=Font(name="宋体", size=10, color=XL_GREEN_FG)))
st.conditional_formatting.add("B7", CellIsRule(
    operator="lessThan", formula=["1"],
    fill=PatternFill("solid", start_color=XL_YELLOW_BG), font=Font(name="宋体", size=10, color=XL_YELLOW_FG)))

# 按排查范围统计（第 12~16 行）
st.merge_cells("A11:C11")
st["A11"] = "按排查范围统计"
st["A11"].font = Font(name="微软雅黑", size=11, bold=True)
st["A11"].alignment = AL_L
header_row(12, None, [("A", "排查范围"), ("B", "条目数"), ("C", "已完成整改")])
for i, s in enumerate(SCOPE):
    rr = 13 + i
    st.cell(row=rr, column=1, value=s).font = F_BODY
    st.cell(row=rr, column=2, value=f'=COUNTIF({T}!$C${DATA_START}:$C${DATA_END},$A{rr})').font = F_BODY
    st.cell(row=rr, column=3,
            value=f'=COUNTIFS({T}!$C${DATA_START}:$C${DATA_END},$A{rr},{T}!$M${DATA_START}:$M${DATA_END},"已完成")').font = F_BODY
    for cc in ("A", "B", "C"):
        cell = st[f"{cc}{rr}"]
        cell.border = BORDER
        cell.alignment = AL_C if cc != "A" else AL_L
st["A16"] = "合计"
st["B16"] = "=SUM(B13:B15)"
st["C16"] = "=SUM(C13:C15)"
for cc in ("A", "B", "C"):
    cell = st[f"{cc}16"]
    cell.font = F_SUM
    cell.fill = PatternFill("solid", start_color=XL_SUM_BG)
    cell.border = BORDER
    cell.alignment = AL_C

# 按风险等级统计（第 19~23 行）
st.merge_cells("A18:C18")
st["A18"] = "按风险等级统计"
st["A18"].font = Font(name="微软雅黑", size=11, bold=True)
st["A18"].alignment = AL_L
header_row(19, None, [("A", "风险等级"), ("B", "条目数"), ("C", "占比")])
for i, lv in enumerate(LEVELS):
    rr = 20 + i
    st.cell(row=rr, column=1, value=lv).font = F_BODY
    st.cell(row=rr, column=2, value=f'=COUNTIF({T}!$G${DATA_START}:$G${DATA_END},$A{rr})').font = F_BODY
    st.cell(row=rr, column=3,
            value=f'=IF(OR($B$3="",$B$3=0),"",$B{rr}/$B$3)').font = F_BODY
    st[f"C{rr}"].number_format = "0.00%"
    for cc in ("A", "B", "C"):
        cell = st[f"{cc}{rr}"]
        cell.border = BORDER
        cell.alignment = AL_C if cc != "A" else AL_L
st["A23"] = "合计"
st["B23"] = "=SUM(B20:B22)"
st["C23"] = '=IF(OR($B$3="",$B$3=0),"",$B23/$B$3)'
st["C23"].number_format = "0.00%"
for cc in ("A", "B", "C"):
    cell = st[f"{cc}23"]
    cell.font = F_SUM
    cell.fill = PatternFill("solid", start_color=XL_SUM_BG)
    cell.border = BORDER
    cell.alignment = AL_C

st.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
st.page_setup.orientation = "portrait"
st.page_setup.fitToWidth = 1
st.page_setup.fitToHeight = 0

# ============ Sheet 3: 填表说明 ============
nt = wb.create_sheet("填表说明")
nt.column_dimensions["A"].width = 22
nt.column_dimensions["B"].width = 96
NOTES = [
    ("制表依据", "公司《关于开展火灾风险隐患排查整治的通知》（转发集团公司煤科通知〔2026〕56号，发文字号见原件），"
                 "要求“对排查发现的火灾隐患要建立台账、闭环整改，做到责任、措施、资金、时限、预案‘五落实’”。"),
    ("排查范围", "三选一，与通知排查范围一一对应：EPC及施工项目现场／办公区及实验室／其他场所及专项作业。"),
    ("五落实对应列", "责任→整改责任人；措施→整改措施；资金→资金落实；时限→整改时限；预案→应急预案。五列均须填写，不得留空。"),
    ("整改完成情况", "三选一：已完成／整改中／未整改。填“已完成”须同时填写验收人与验收日期。"),
    ("整改状态", "计算列，公式自动判定：完成情况为“已完成”显示“已闭环”；整改时限早于当日显示“已逾期”；其余“未到期”。请勿手工覆盖。"),
    ("风险等级", "高／中／低。“高”用于汇总高风险点清单，须落实专人盯防。"),
    ("影像资料编号", "填写对应照片文件名或顺序号，须与所附影像资料一致，实现“隐患原状—整改结果”一一对应。"),
    ("统计汇总", "全部由公式引用本台账自动计算，请勿手填。"),
    ("排查时间", "2026年9月【待填：接到通知之日】至2026年9月19日。"),
    ("报送要求", "按公司通知要求，2026年9月20日前将排查整治情况报送公司安全监管部（工程管理部）；本项目按电子版独立报送。"),
    ("预留行数", f"台账已预留 {ROWS} 行录入区（第 {DATA_START}~{DATA_END} 行），不足可整行复制继续录入，公式与验证会自动继承。"),
]
nt.merge_cells("A1:B1")
nt["A1"] = "填表说明"
nt["A1"].font = F_TITLE
nt["A1"].alignment = AL_C
nt.row_dimensions[1].height = 26
for i, (k, v) in enumerate(NOTES):
    rr = 2 + i
    a = nt.cell(row=rr, column=1, value=k)
    b = nt.cell(row=rr, column=2, value=v)
    a.font = F_HEADER
    a.fill = PatternFill("solid", start_color=XL_HEADER_BG)
    a.alignment = AL_C
    b.font = F_BODY
    b.alignment = AL_L
    a.border = BORDER
    b.border = BORDER
    nt.row_dimensions[rr].height = 34

OUT = r"D:\资料\WorkBuddy\2026-09-15-10-41-58\火灾风险隐患排查整治\火灾风险隐患排查整治台账.xlsx"
wb.save(OUT)
print("SAVED", OUT)
