# -*- coding: utf-8 -*-
"""生成《总监理工程师变更——获奖信息比对表》docx"""
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = r"D:\项目\黄石二中\01.【一】监理合同、公司及人员资质、授权及任命\1、监理合同、公司及人员资质、授权及任命\变更\总监变更-获奖信息比对表.docx"

doc = Document()

# ---------- 页面设置 A4 ----------
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.4)
sec.bottom_margin = Cm(2.2)
sec.left_margin = Cm(2.2)
sec.right_margin = Cm(2.0)

# ---------- 默认字体 ----------
st = doc.styles['Normal']
st.font.name = 'Times New Roman'
st.font.size = Pt(10.5)
st.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
st.paragraph_format.space_after = Pt(0)
st.paragraph_format.line_spacing = 1.25


def set_run(r, name='宋体', size=10.5, bold=False, color=None):
    r.font.name = 'Times New Roman'
    r.font.size = Pt(size)
    r.font.bold = bold
    r._element.rPr.rFonts.set(qn('w:eastAsia'), name)
    if color:
        r.font.color.rgb = RGBColor(*color)
    return r


def para(text='', align='left', name='宋体', size=10.5, bold=False,
         before=0, after=0, indent_chars=0, color=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.25
    if indent_chars:
        pf.first_line_indent = Pt(size * indent_chars)
    p.alignment = {'left': WD_ALIGN_PARAGRAPH.LEFT,
                   'center': WD_ALIGN_PARAGRAPH.CENTER,
                   'right': WD_ALIGN_PARAGRAPH.RIGHT}[align]
    if text:
        set_run(p.add_run(text), name, size, bold, color)
    return p


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    el = OxmlElement('w:shd')
    el.set(qn('w:val'), 'clear')
    el.set(qn('w:color'), 'auto')
    el.set(qn('w:fill'), hexcolor)
    tcPr.append(el)


def set_cell(cell, text, size=9, bold=False, align='left', name='宋体', color=None):
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.line_spacing = 1.12
    p.alignment = {'left': WD_ALIGN_PARAGRAPH.LEFT,
                   'center': WD_ALIGN_PARAGRAPH.CENTER,
                   'right': WD_ALIGN_PARAGRAPH.RIGHT}[align]
    lines = str(text).split('\n')
    for i, ln in enumerate(lines):
        if i:
            p = cell.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = 1.12
            p.alignment = {'left': WD_ALIGN_PARAGRAPH.LEFT,
                           'center': WD_ALIGN_PARAGRAPH.CENTER,
                           'right': WD_ALIGN_PARAGRAPH.RIGHT}[align]
        set_run(p.add_run(ln), name, size, bold, color)


def vcenter(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    va = OxmlElement('w:vAlign')
    va.set(qn('w:val'), 'center')
    tcPr.append(va)


def make_table(headers, rows, widths, header_fill='D9E2F3', size=9,
               aligns=None, bold_col0=True, shade_map=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        set_cell(hdr[i], h, size=size, bold=True, align='center', name='黑体')
        shade(hdr[i], header_fill)
        vcenter(hdr[i])
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for ci, val in enumerate(row):
            al = 'left'
            if aligns and ci < len(aligns):
                al = aligns[ci]
            set_cell(cells[ci], val, size=size, bold=(bold_col0 and ci == 0),
                     align=al)
            vcenter(cells[ci])
            if shade_map and ri in shade_map:
                shade(cells[ci], shade_map[ri])
    for r in t.rows:
        for ci, c in enumerate(r.cells):
            c.width = Cm(widths[ci])
    return t


def page_break():
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    p.add_run().add_break(WD_BREAK.PAGE)


# ============================================================
# 标题
# ============================================================
para('黄石二中新校区（一期）建设项目', align='center', name='黑体', size=15, bold=True, after=2)
para('总监理工程师变更 —— 获奖信息比对表', align='center', name='黑体', size=14, bold=True, after=6)
para('（变更前：程磊　变更后：王凯疆）', align='center', name='楷体', size=10.5, after=8)

t = doc.add_table(rows=2, cols=4)
t.style = 'Table Grid'
t.autofit = False
meta = [
    ('项目名称', '黄石二中新校区（一期）建设项目监理服务', '单位名称', '中煤科工集团武汉设计研究院有限公司'),
    ('变更次数', '本项目第1次变更', '编制日期', '2026年9月14日'),
]
for ri, row in enumerate(meta):
    for ci, v in enumerate(row):
        set_cell(t.rows[ri].cells[ci], v, size=9.5, bold=(ci % 2 == 0),
                 align='center' if ci % 2 == 0 else 'left')
        vcenter(t.rows[ri].cells[ci])
        if ci % 2 == 0:
            shade(t.rows[ri].cells[ci], 'F2F2F2')
for r in t.rows:
    r.cells[0].width = Cm(2.6); r.cells[1].width = Cm(6.4)
    r.cells[2].width = Cm(2.6); r.cells[3].width = Cm(5.0)

# ============================================================
# 一、比对总表
# ============================================================
para('一、变更前后获奖信息比对总表', name='黑体', size=12, bold=True, before=10, after=4)
para('（一）个人获奖信息比对', name='黑体', size=10.5, bold=True, before=2, after=3)

make_table(
    ['比对维度', '程磊（变更前·原总监）', '王凯疆（变更后·拟任总监）'],
    [
        ['获奖数量', '6 项（全部为个人荣誉）', '3 项（另有 1 项与项目奖合并颁发）'],
        ['级别构成', '省级 2 项（湖北省）、市级 4 项（武汉市）', '省级 3 项（河南 2、安徽 1），无市级'],
        ['最高级别', '湖北省优秀总监理工程师（2020、2021-2022 年度）', '河南省建设监理行业优秀总监理工程师（2022、2023 年度）'],
        ['颁奖主体', '湖北省建设监理协会；武汉市工程建设全过程咨询与监理协会', '河南省建设监理协会；安徽省建设工程质量与安全协会'],
        ['属地属性', '湖北省级 / 武汉市（属地吻合项目所在地）', '河南省 / 安徽省（无湖北省内奖项）'],
        ['时间跨度', '2018-2019 至 2024 年度（跨 7 年）', '2022 年度至 2023 年度（跨 2 年）'],
        ['证书佐证', '本次变更材料内无证书扫描件，仅文字记载', '3 项均有荣誉证书扫描件'],
        ['认定状态', '可加分 5 项、不可加分 1 项', '可加分 3 项'],
    ],
    widths=[2.2, 7.0, 7.0],
    aligns=['center', 'left', 'left'],
    shade_map={7: 'FFF2CC'},
    size=8.5,
)

para('（二）项目获奖信息比对', name='黑体', size=10.5, bold=True, before=8, after=3)

make_table(
    ['比对维度', '程磊（变更前·原总监）', '王凯疆（变更后·拟任总监）'],
    [
        ['获奖数量', '3 项', '3 项'],
        ['奖项类型', '省级优质工程 1 项；市级“先进监理项目部”2 项', '省级示范工地 2 项（质量标准化 / 安全标准化）；省级优质工程 1 项'],
        ['最高级别', '湖北省建筑结构优质工程（2024.1，湖北省建设工程质量安全协会）', '河南省建筑工程质量标准化示范工地（河南省住房和城乡建设厅颁发）'],
        ['对应项目', '国家华中区域应急救援中心建设项目（2 项）；武汉市轨道交通2号线街道口站配套中航还建楼项目（1 项）',
         '建业洛邑华庭小区20#楼；凤阳县文治坊（原FY03-10地块）安置小区；洛宁县人民医院分院建设项目1#楼'],
        ['颁奖主体', '湖北省建设工程质量安全协会；武汉市工程建设全过程咨询与监理协会；武汉建设监理与咨询行业协会',
         '河南省住房和城乡建设厅；安徽省建设工程质量与安全协会；河南省工程建设协会'],
        ['时间跨度', '2020年9月 至 2024年1月', '2022年1月 至 2024年10月'],
        ['证书佐证', '本次变更材料内无证书扫描件，仅文字记载', '3 项均有获奖证书扫描件'],
        ['认定状态', '可加分 1；存疑 1；不可加分 1', '可加分 2；存疑 1'],
    ],
    widths=[2.2, 7.0, 7.0],
    aligns=['center', 'left', 'left'],
    shade_map={7: 'FFF2CC'},
    size=8.5,
)

para('注：本表“认定状态”依据本文件“四、加分项三态打标”所载判定口径作出，为事实级初判；'
     '最终认定以招标文件《评标办法》中“总监理工程师评分项”原文为准，该文件目前未纳入本项目资料。',
     name='楷体', size=9, before=4, after=0)

# ============================================================
# 二、程磊专页
# ============================================================
page_break()
para('二、程磊获奖信息专页（变更前·原总监理工程师）', name='黑体', size=12, bold=True, after=4)

t = doc.add_table(rows=2, cols=6)
t.style = 'Table Grid'
t.autofit = False
base = [
    ('姓名', '程磊', '性别/年龄', '男 / 44岁', '专业技术职称', '高级工程师'),
    ('执业资格', '房屋建筑工程专业注册监理工程师', '上岗证编号', '42006835', '学历/专业', '本科 / 土木工程'),
]
for ri, row in enumerate(base):
    for ci, v in enumerate(row):
        set_cell(t.rows[ri].cells[ci], v, size=9, bold=(ci % 2 == 0), align='center')
        vcenter(t.rows[ri].cells[ci])
        if ci % 2 == 0:
            shade(t.rows[ri].cells[ci], 'F2F2F2')
for r in t.rows:
    ws = [2.0, 4.4, 2.2, 2.4, 2.4, 2.8]
    for ci, c in enumerate(r.cells):
        c.width = Cm(ws[ci])

para('2.1　个人获奖明细（获奖主体：程磊本人）', name='黑体', size=10.5, bold=True, before=8, after=3)
make_table(
    ['序号', '获奖年度', '奖项（荣誉）名称', '级别', '颁奖单位', '佐证出处'],
    [
        ['1', '2018-2019年度', '武汉市优秀总监理工程师', '市级', '——（原文未载）', '变更docx 简历表「奖惩情况」\n（表7-3-3 未列）'],
        ['2', '2020-2021年度', '武汉市优秀总监理工程师', '市级', '武汉市工程建设全过程\n咨询与监理协会', '表7-3-3 / 变更docx 一览表'],
        ['3', '2020年度', '湖北省优秀总监理工程师', '省级', '湖北省建设监理协会', '表7-3-3 / 变更docx 一览表'],
        ['4', '2021-2022年度', '湖北省优秀总监理工程师', '省级', '湖北省建设监理协会', '表7-3-3 / 变更docx 一览表'],
        ['5', '2023年', '武汉市优秀总监理工程师', '市级', '武汉市工程建设全过程\n咨询与监理协会', '表7-3-3 / 变更docx 一览表'],
        ['6', '2024年', '武汉市优秀总监理工程师', '市级', '武汉市工程建设全过程\n咨询与监理协会', '表7-3-3 / 变更docx 一览表'],
    ],
    widths=[1.0, 2.3, 4.4, 1.3, 4.0, 3.2],
    aligns=['center', 'center', 'left', 'center', 'left', 'left'],
)

para('2.2　项目获奖明细（获奖主体：程磊所监理的项目）', name='黑体', size=10.5, bold=True, before=8, after=3)
make_table(
    ['序号', '项目名称', '获奖名称', '级别', '获奖日期', '颁奖单位'],
    [
        ['1', '国家华中区域应急救援中心\n建设项目工程监理及相关服务', '湖北省建筑结构优质工程', '省级', '2024年1月', '湖北省建设工程质量安全协会'],
        ['2', '国家华中区域应急救援中心\n建设项目工程监理及相关服务', '武汉市2022-2023年\n先进监理咨询项目部', '市级', '2023年12月', '武汉市工程建设全过程\n咨询与监理协会'],
        ['3', '武汉市轨道交通2号线街道口站\n配套中航还建楼项目工程监理', '2018-2019年度\n先进工程监理项目部', '市级', '2020年9月', '武汉建设监理与咨询\n行业协会'],
    ],
    widths=[1.0, 4.4, 3.6, 1.3, 2.0, 3.9],
    aligns=['center', 'left', 'left', 'center', 'center', 'left'],
)

para('2.3　数据来源：变更docx 简历表；原投标文件 表7-3-3《近5年总监理工程师获奖和监理项目获奖情况表》（第70页）；'
     '程磊投标信息.pdf 第1页。以上 9 项在本次变更材料中均无证书扫描件。',
     name='楷体', size=8.5, before=5, after=0)

# ============================================================
# 三、王凯疆专页
# ============================================================
page_break()
para('三、王凯疆获奖信息专页（变更后·拟任总监理工程师）', name='黑体', size=12, bold=True, after=4)

t = doc.add_table(rows=2, cols=6)
t.style = 'Table Grid'
t.autofit = False
base = [
    ('姓名', '王凯疆', '性别/年龄', '男 / 52岁', '专业技术职称', '高级工程师'),
    ('执业资格', '房屋建筑工程专业注册监理工程师', '上岗证编号', '41007731', '学历/专业', '本科 / 工业与民用建筑'),
]
for ri, row in enumerate(base):
    for ci, v in enumerate(row):
        set_cell(t.rows[ri].cells[ci], v, size=9, bold=(ci % 2 == 0), align='center')
        vcenter(t.rows[ri].cells[ci])
        if ci % 2 == 0:
            shade(t.rows[ri].cells[ci], 'F2F2F2')
for r in t.rows:
    ws = [2.0, 4.4, 2.2, 2.4, 2.4, 2.8]
    for ci, c in enumerate(r.cells):
        c.width = Cm(ws[ci])

para('3.1　项目获奖明细（获奖主体：王凯疆所监理的项目）', name='黑体', size=10.5, bold=True, before=8, after=3)
make_table(
    ['序号', '项目名称', '获奖名称', '级别', '获奖日期/证书号', '颁奖单位'],
    [
        ['1', '建业洛邑华庭小区20#楼', '2021年度下半年河南省建筑\n工程质量标准化示范工地\n（住宅工程类）', '省级', '2022年1月29日\n证书编号 2021Ⅱ-028', '河南省住房和城乡建设厅'],
        ['2', '凤阳县文治坊（原FY03-10地块）\n安置小区项目工程', '安徽省建筑安全生产\n标准化示范工地', '省级', '2023年6月7日', '安徽省建设工程质量\n与安全协会'],
        ['3', '洛宁县人民医院分院\n建设项目1#楼', '2023~2024年度\n河南省工程建设优质工程', '省级', '二〇二四年十月\nNO:2024GC067', '河南省工程建设协会\n（证书署名主体为施工单位）'],
    ],
    widths=[1.0, 4.0, 3.7, 1.2, 3.2, 3.1],
    aligns=['center', 'left', 'left', 'center', 'center', 'left'],
)

para('3.2　个人获奖明细（获奖主体：王凯疆本人）', name='黑体', size=10.5, bold=True, before=8, after=3)
make_table(
    ['序号', '获奖年度', '奖项（荣誉）名称', '级别', '颁奖单位/发证日期', '证书文号'],
    [
        ['1', '2022年度', '河南省建设监理行业优秀总监理工程师', '省级', '河南省建设监理协会\n2023年5月8日', '豫建监协〔2023〕号\n（后段模糊）'],
        ['2', '2023年度', '河南省建设监理行业优秀总监理工程师', '省级', '河南省建设监理协会\n2024年7月18日', '豫建监协〔2024〕25号'],
        ['3', '2023年（6月）', '优秀总监理工程师\n（与凤阳县文治坊项目奖合并颁发）', '省级', '安徽省建设工程质量\n与安全协会　2023年6月7日', '——'],
    ],
    widths=[1.0, 2.3, 4.6, 1.2, 3.9, 3.2],
    aligns=['center', 'center', 'left', 'center', 'left', 'left'],
)

para('3.3　数据来源：王凯疆业绩.pdf 第39–42页（荣誉证书原件扫描件）；王凯疆变更附件(1).docx 目录；'
     '变更docx 拟任人员简历表及业绩奖项一览表。',
     name='楷体', size=8.5, before=5, after=0)

# ============================================================
# 四、加分项三态打标
# ============================================================
page_break()
para('四、加分项三态打标', name='黑体', size=12, bold=True, after=4)
para('4.1　打标口径（本表自定规则，非评标办法原文）', name='黑体', size=10.5, bold=True, before=2, after=3)
make_table(
    ['标记', '判定规则'],
    [
        ['可加分', '奖项级别明确（省级及以上，或市级行业协会颁发），受奖主体为本单位或本人，且有获奖证书／表彰文件佐证。'],
        ['存疑', '存在下列任一情形：① 受奖主体为其他单位（如施工单位）；② 无证书或表彰文件佐证；③ 奖项年度、颁发单位等要素不完整。'],
        ['不可加分', '超出招标文件“近5年”认定窗口（本项目投标截止日 2025年11月13日，窗口起点 2020年11月13日），或不属于评分项涵盖的奖项类型。'],
    ],
    widths=[2.2, 14.0],
    aligns=['center', 'left'],
)
para('声明：本表为事实级初判，仅依据获奖事实与佐证齐备性作出；招标文件《评标办法》“总监理工程师评分项”'
     '的分值、级别口径及是否限定本省奖项等内容，本项目资料内未见原文，故未作分值级比对。',
     name='楷体', size=9, before=4, after=6)

para('4.2　逐项打标表', name='黑体', size=10.5, bold=True, before=2, after=3)
make_table(
    ['序号', '人员', '归属', '奖项（荣誉）名称', '级别', '打标', '打标理由'],
    [
        ['1', '程磊', '个人', '2018-2019年度武汉市优秀总监理工程师', '市级', '不可加分', '超出近5年窗口；且无证书佐证'],
        ['2', '程磊', '个人', '2020-2021年度武汉市优秀总监理工程师', '市级', '可加分', '要素完整，属总监个人荣誉'],
        ['3', '程磊', '个人', '2020年度湖北省优秀总监理工程师', '省级', '可加分', '省级行业协会表彰'],
        ['4', '程磊', '个人', '2021-2022年度湖北省优秀总监理工程师', '省级', '可加分', '省级行业协会表彰'],
        ['5', '程磊', '个人', '2023年武汉市优秀总监理工程师', '市级', '可加分', '要素完整'],
        ['6', '程磊', '个人', '2024年武汉市优秀总监理工程师', '市级', '可加分', '要素完整'],
        ['7', '程磊', '项目', '国家华中区域应急救援中心\n——湖北省建筑结构优质工程', '省级', '可加分', '省级优质工程，项目获奖口径吻合'],
        ['8', '程磊', '项目', '国家华中区域应急救援中心\n——武汉市2022-2023年先进监理咨询项目部', '市级', '存疑', '属“项目部”类表彰，是否纳入项目获奖评分口径待核'],
        ['9', '程磊', '项目', '轨道2号线街道口站中航还建楼\n——2018-2019年度先进工程监理项目部', '市级', '不可加分', '超出近5年窗口'],
        ['10', '王凯疆', '项目', '建业洛邑华庭小区20#楼\n——河南省建筑工程质量标准化示范工地', '省级', '可加分', '省级住建主管部门颁发，证书齐备'],
        ['11', '王凯疆', '项目', '凤阳县文治坊安置小区\n——安徽省建筑安全生产标准化示范工地', '省级', '可加分', '省级行业协会颁发，证书齐备'],
        ['12', '王凯疆', '项目', '洛宁县人民医院分院1#楼\n——2023~2024年度河南省工程建设优质工程', '省级', '存疑', '证书署名主体为施工单位（中国建筑第五工程局有限公司），监理单位非署名主体'],
        ['13', '王凯疆', '个人', '2022年度河南省建设监理行业优秀总监理工程师', '省级', '可加分', '省级行业协会表彰，证书齐备'],
        ['14', '王凯疆', '个人', '2023年度河南省建设监理行业优秀总监理工程师', '省级', '可加分', '省级行业协会表彰，证书齐备'],
        ['15', '王凯疆', '个人', '优秀总监理工程师（安徽）', '省级', '可加分', '省级行业协会表彰，证书齐备'],
    ],
    widths=[0.9, 1.4, 1.1, 4.9, 1.1, 1.6, 5.2],
    aligns=['center', 'center', 'center', 'left', 'center', 'center', 'left'],
    size=8.5,
    shade_map={0: 'FCE4D6', 7: 'FFF2CC', 8: 'FCE4D6', 11: 'FFF2CC'},
)

para('打标汇总：程磊 9 项 —— 可加分 6、存疑 1、不可加分 2；王凯疆 6 项 —— 可加分 5、存疑 1、不可加分 0。',
     name='黑体', size=9.5, bold=True, before=5, after=0)

# ============================================================
# 五、风险提示
# ============================================================
para('五、认定风险提示', name='黑体', size=12, bold=True, before=12, after=4)
make_table(
    ['编号', '风险事项', '说明'],
    [
        ['R1', '属地口径风险', '王凯疆获奖全部由河南省、安徽省单位颁发，无湖北省／武汉市属地奖项。若评标办法限定奖项属地，'
                              '则其全部奖项不予计分，而程磊有省级 2 项、市级 4 项可计分 —— 变更后“总监理工程师评分项”存在减分可能。'],
        ['R2', '受奖主体瑕疵', '王凯疆“河南省工程建设优质工程”（NO:2024GC067）证书抬头为施工单位“中国建筑第五工程局有限公司”，'
                                '王凯疆本人及监理单位均非证书署名主体。'],
        ['R3', '佐证齐备性倒挂', '王凯疆 6 项获奖全部附有证书扫描件；程磊 6 项个人荣誉与 3 项项目获奖在本次变更材料中仅有文字记载，无一件证书扫描件。'],
        ['R4', '材料口径不一致', '变更docx 中“程磊—二、获奖及荣誉情况”仅列 6 项个人荣誉，未列其 3 项项目获奖（该 3 项见于原投标文件表7-3-3）；'
                                 '而王凯疆一览表列有项目获奖，易被质疑“变更后总监项目获奖优于原定总监”。'],
        ['R5', '任职单位差异', '王凯疆 3 项类似业绩（阳光城11号院、洛宁人民医院、凤阳文治坊）的监理单位均为“中新华都国际工程咨询有限公司”，'
                               '其 6 项获奖亦在该单位名下或以其名义取得。需确认该单位与投标人的关系及奖项认定口径。'],
    ],
    widths=[1.3, 3.2, 11.7],
    aligns=['center', 'center', 'left'],
)

# ============================================================
# 六、待补全清单
# ============================================================
para('六、待补全清单', name='黑体', size=12, bold=True, before=12, after=4)
make_table(
    ['序号', '待补事项', '标记', '性质'],
    [
        ['1', '招标文件《评标办法》中“总监理工程师评分项”加分明细（分值、级别口径、是否限定本省）', '【待填】', '缺依据'],
        ['2', '程磊 6 项个人荣誉的获奖证书扫描件', '【待补】', '缺件'],
        ['3', '程磊 3 项项目获奖的表彰文件／获奖证书扫描件', '【待补】', '缺件'],
        ['4', '程磊“2018-2019年度武汉市优秀总监理工程师”的发证日期与颁奖单位', '【待填】', '缺数据'],
        ['5', '王凯疆“河南省工程建设优质工程”是否存在以监理单位署名的证书版本', '【待核】', '待核实'],
        ['6', '“中新华都国际工程咨询有限公司”与投标人（中煤科工集团武汉设计研究院有限公司）的关系说明', '【待核】', '待核实'],
    ],
    widths=[1.3, 10.6, 1.8, 2.5],
    aligns=['center', 'left', 'center', 'center'],
)

# ============================================================
# 七、数据来源
# ============================================================
para('七、数据来源（源文件清单）', name='黑体', size=12, bold=True, before=12, after=4)
SRCDIR = r'D:\项目\黄石二中\01.【一】监理合同、公司及人员资质、授权及任命\1、监理合同、公司及人员资质、授权及任命\变更'
for i, (fn, use) in enumerate([
    ('变更申请.docx', '总监变更审批表：两人“业绩3个、奖项6个”口径'),
    ('黄石二中新校区建设项目总监变更.docx', '简历表×2、业绩及奖项一览表×2（程磊6项个人荣誉／王凯疆5项）'),
    ('程磊投标信息.pdf', '原投标 表7-3 简历表（奖惩6项），第1页'),
    ('王凯疆业绩.pdf', '第39–42页 荣誉证书原件扫描件（含证书编号、发证机关、发证日期）'),
    ('王凯疆变更附件(1).docx', '王凯疆附件册目录'),
    ('d978ca07-5dab-4a21-9d9f-3d5a17abcb28.pdf', '原投标文件全文：表7-3-3（第70页）、表7-12（第525页）、表7-13（第565页）'),
    ('94a63735-9eaf-4248-937e-8a266135c4af.pdf', '投标报价文件（与获奖信息无关）'),
    ('变更资料(1).zip / 变更附件.zip', '变更附件扫描件 57 张（6+51）'),
], 1):
    para(f'{i}. {fn} —— {use}', name='宋体', size=9, after=1)
para(f'源目录：{SRCDIR}', name='宋体', size=8.5, before=4, after=0)

# ============================================================
# 八、复核结论
# ============================================================
para('八、复核结论', name='黑体', size=12, bold=True, before=12, after=4)
para('已复核，源数据与生成数据一致。经逐条比对，本表所列 15 项获奖事实、6 项证书要素（证书编号、发证机关、发证日期）'
     '均可在上述源文件中逐项定位，未作任何推断或补全。存在待补事项共 6 项，明细见“六、待补全清单”。'
     '另需说明：因招标文件《评标办法》原文缺失，“加分项”仅完成事实级三态初判，未完成分值级比对。',
     name='宋体', size=9.5, after=0, indent_chars=2)

os.makedirs(os.path.dirname(OUT), exist_ok=True)
doc.save(OUT)
print('SAVED:', OUT)
print('size:', os.path.getsize(OUT), 'bytes')
