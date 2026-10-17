# -*- coding: utf-8 -*-
"""按 GB/T 9704-2012 重建《关于开展火灾风险隐患排查整治工作情况的报告》."""
try:
    import docx  # noqa
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", "python-docx>=1.1.0"])

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn

TITLE_FONT = "方正小标宋简体"
HEI = "黑体"
KAI = "楷体_GB2312"
FANG = "仿宋_GB2312"


def set_run_font(run, eastasia, size, bold=False, ascii_font=None):
    run.font.name = ascii_font or eastasia
    run.font.size = Pt(size)
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = rPr.makeelement(qn("w:rFonts"), {})
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), eastasia)
    rFonts.set(qn("w:ascii"), ascii_font or eastasia)
    rFonts.set(qn("w:hAnsi"), ascii_font or eastasia)


def title_para(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(33)
    pf.first_line_indent = Pt(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    set_run_font(p.add_run(text), TITLE_FONT, 22, ascii_font=TITLE_FONT)


def make_para(doc, text, font, size=16, indent=Pt(0), align=None, bold=False):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(28)
    pf.first_line_indent = indent
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    set_run_font(p.add_run(text), font, size, bold=bold)
    return p


def build(out):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(3.7)
    sec.bottom_margin = Cm(3.5)
    sec.left_margin = Cm(2.8)
    sec.right_margin = Cm(2.6)

    normal = doc.styles["Normal"]
    normal.font.name = FANG
    normal.font.size = Pt(16)
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = rPr.makeelement(qn("w:rFonts"), {})
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), FANG)
    rFonts.set(qn("w:ascii"), FANG)
    rFonts.set(qn("w:hAnsi"), FANG)

    BODY = dict(font=FANG, indent=Pt(32))
    H1 = dict(font=HEI, indent=Pt(0))
    H2 = dict(font=KAI, indent=Pt(32))
    FLAT = dict(font=FANG, indent=Pt(0))
    SIGN = dict(font=FANG, indent=Pt(0), align=WD_ALIGN_PARAGRAPH.RIGHT)

    title_para(doc, "关于开展火灾风险隐患排查整治工作情况的报告")
    make_para(doc, "", **dict(font=FANG, indent=Pt(0)))

    make_para(doc, "公司安全监管部（工程管理部）：", **FLAT)

    blocks = [
        ("b", "按照集团公司《关于开展火灾风险隐患排查整治的通知》（煤科通知〔2026〕56号）和公司"
              "《关于开展火灾风险隐患排查整治的通知》的部署要求，结合青岛北海造船厂火灾事故教训，"
              "我部自2026年9月【待填】日至9月19日，在监理部驻地及所辖施工现场范围内组织开展了"
              "火灾风险隐患排查整治工作。现将有关情况报告如下："),

        ("h1", "一、组织部署情况"),
        ("b", "【待填：专题部署会议时间、主持人、参加人员；排查整治工作小组组成及分工；"
              "排查方式与检查安排。】"),

        ("h1", "二、排查范围与内容"),
        ("b", "本次排查覆盖通知列明的三个方面，逐项对表检查。"),
        ("h2", "（一）EPC及施工项目现场"),
        ("b", "重点检查临时用电线路敷设是否规范、是否存在私拉乱接与线路老化及超负荷用电，"
              "配电箱、开关箱是否按要求设置并保持完好；易燃可燃材料是否分类规范存放、"
              "是否远离火源电源和动火作业区、是否采取防火隔离措施，保温材料与装饰装修材料"
              "是否满足阻燃要求；电焊、气焊等明火作业是否办理审批手续、是否落实现场监护人、"
              "是否清除动火区域及周边易燃可燃物、是否配备足够有效的消防器材；灭火器、消防水源、"
              "消防砂箱等是否按规范配备齐全、完好有效，消防通道是否畅通、消防标识是否清晰；"
              "项目办公区、生活区、员工宿舍、仓库、材料堆场、加工棚、配电房、食堂等重点部位"
              "是否存在违规用火用电、违规存放易燃易爆物品、电动车违规充电、占堵疏散通道等"
              "突出问题；分包单位消防安全责任是否明确，交叉作业区域是否落实统一协调管理，"
              "是否存在管理盲区。"),
        ("h2", "（二）办公区及实验室"),
        ("b", "重点检查驻地办公区、资料档案室、食堂、机房、仓库等场所易燃可燃装饰装修和"
              "保温材料是否符合防火要求，疏散通道与安全出口是否保持畅通；电气线路是否存在老化、"
              "私拉乱接、超负荷运行等问题，电动车是否存在违规停放、违规充电行为，"
              "是否规范设置集中充电区域；易燃易爆物品与试验试剂、化学药品是否按规定分类存放；"
              "食堂用火、实验室动火、零星维修动火是否遵守安全管理规定，明火作业是否履行审批手续、"
              "落实现场监护；灭火器、火灾报警系统、消火栓等消防设施器材是否配备齐全、完好有效，"
              "消防标识是否清晰完整；改造施工区域与使用区域是否采取防火分隔措施，"
              "是否及时清除动火区域易燃可燃物并安排专人监护。"),
        ("h2", "（三）其他场所及专项作业"),
        ("b", "结合监理实际开展拉网式消防检查，确保不留死角、不留盲区。重点核查消防安全责任制"
              "是否落实，消防设施器材是否完好有效，疏散通道和安全出口是否畅通，用火用电用气"
              "是否规范，易燃易爆物品存放是否合规，员工消防培训和应急演练是否到位；"
              "有限空间作业重点检查审批、通风、检测、监护和消防器材配备是否到位，"
              "严禁违规动火和盲目施救。"),

        ("h1", "三、排查发现的问题及整改情况"),
        ("b", "本次共排查发现火灾风险隐患【待填】项，详见附件1《火灾风险隐患排查整治台账》。"
              "其中：已完成整改【待填】项，整改中【待填】项，未整改【待填】项，"
              "整改完成率【待填】%。"),
        ("b", "按排查范围统计：EPC及施工项目现场【待填】项，办公区及实验室【待填】项，"
              "其他场所及专项作业【待填】项。"),
        ("b", "按风险等级统计：高风险【待填】项，中风险【待填】项，低风险【待填】项。"),
        ("b", "对排查发现的每一项隐患，均逐项明确整改责任人、整改措施、资金落实、整改时限和"
              "应急预案，做到责任、措施、资金、时限、预案“五落实”；并按附件2影像资料实现"
              "“隐患原状—整改结果”一一对应、闭环管理。"),
        ("b", "【待填：典型隐患及整改情况举例（部位、问题描述、整改措施、整改结果、验收情况）。】"),

        ("h1", "四、有关工作要求落实情况"),
        ("h2", "（一）严格落实消防安全责任"),
        ("b", "【待填：监理部消防安全责任人及职责分工；“一岗双责”落实情况；"
              "双重预防工作机制运行情况；本次全系统火灾风险辨识评估结论及高风险点清单；"
              "消防安全管理制度与作业规程修编情况。】"),
        ("h2", "（二）抓实消防安全教育培训"),
        ("b", "本期组织消防安全培训【待填】次，参加【待填】人次，内容涵盖消防安全常识、"
              "应急避险、自救互救技能，并对一线作业人员开展实操训练，杜绝“纸上培训”；"
              "组织火灾事故案例警示教育【待填】次。"),
        ("h2", "（三）确保隐患排查整治实效"),
        ("b", "已建立火灾风险隐患排查整治台账，实行登记、整改、复查、销项闭环管理。"
              "对反复性、顽固性隐患【待填：是否发现及靶向治理情况】。"),
        ("h2", "（四）提升应急处置实战能力"),
        ("b", "本期组织灭火和应急疏散演练【待填】次，参加【待填】人次；针对动火作业、"
              "人员密集场所等场景优化应急处置流程；配齐作业现场消防灭火器材和应急逃生防护装备；"
              "已落实中秋、国庆假期值班值守安排，加密重点时段、重点场所防火巡查频次。"),

        ("h1", "五、下一步工作措施"),
        ("b", "【待填：下一步工作措施，建议按 1．…… 2．…… 3．…… 逐条列写。】"),
    ]

    for kind, text in blocks:
        if kind == "b":
            make_para(doc, text, **BODY)
        elif kind == "h1":
            make_para(doc, text, **H1)
        elif kind == "h2":
            make_para(doc, text, **H2)

    make_para(doc, "", **FLAT)
    make_para(doc, "附件：1.火灾风险隐患排查整治台账；2.火灾风险隐患整改影像资料；"
                   "3.消防安全教育培训及应急演练记录。", **FLAT)
    make_para(doc, "", **FLAT)
    make_para(doc, "【待填：报送单位全称】", **SIGN)
    make_para(doc, "2026年9月19日", **SIGN)

    doc.save(out)
    print("SAVED", out)


if __name__ == "__main__":
    build(r"D:\资料\WorkBuddy\2026-09-15-10-41-58\火灾风险隐患排查整治\关于开展火灾风险隐患排查整治工作情况的报告.docx")
