# -*- coding: utf-8 -*-
r"""
监理处罚通知单（罚款单）生成器 —— 命令行参数版
母本：处罚通知单（模板）8.27.docx（自带占位符 + 正确缩进/字体）
用法：
  python gen_fine.py --type 安全 --date 8.28 --summary "3#教学楼高处作业未系安全带" \
    --facts "3#教学楼五层东侧脚手架上两名作业人员未系安全带进行高处作业" \
    --clause 47 --amount 1000
受管 venv: C:\Users\张谦\.workbuddy\binaries\python\envs\default\Scripts\python.exe
"""
import argparse
import os
import re
import shutil
import sys
from datetime import datetime
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ===================== 常量 =====================
PENALTY_DIR = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\3、处罚单"
DEFAULT_TEMPLATE = os.path.join(PENALTY_DIR, "处罚通知单（模板）8.27.docx")

# 内置常用条款速查（条款号 → 条款内容摘要）
CLAUSES = {
    "3":   "进场材料未分类码放整齐的，处罚500元",
    "26":  "未正确使用个人防护用品的，处罚200元/人",
    "47":  "高处作业未系安全带的，处罚500元/处",
    "58":  "搭设脚手架不符合安全要求的，处罚1000元/处",
    "69":  "脚手架作业层外围未设防护栏杆的，处罚1000元/处",
    "92":  "进场材料未报验直接使用的，处罚300元/批次",
    "160": "安全隐患未按要求整改的，处罚1000元/项",
    "171": "材料/设备未经初验合格擅自进场的，处罚1000元/次",
    "173": "未经报验即进行下道工序施工的，处罚5000元/次",
    "182": "隐蔽工程未经验收擅自隐蔽的，处罚2000元/次",
    "185": "对发现问题整改回复不及时的，每延误一天处罚1000元",
}

# 中文大写数字
_CN_DIGITS = "零壹贰叁肆伍陆柒捌玖"
_CN_UNITS = ["", "拾", "佰", "仟"]
_CN_BIG_UNITS = ["", "万", "亿"]


def amount_to_chinese(num):
    """将阿拉伯数字金额转为中文大写（如 2500 → 贰仟伍佰元整）"""
    if num == 0:
        return "零元整"
    integer_part = int(num)
    decimal = round(num - integer_part, 2)

    result = ""
    if integer_part > 0:
        # 按4位一组分组
        groups = []
        n = integer_part
        while n > 0:
            groups.append(n % 10000)
            n //= 10000
        for gi in range(len(groups) - 1, -1, -1):
            g = groups[gi]
            if g == 0:
                if result and not result.endswith("零"):
                    result += "零"
                continue
            gs = ""
            zero_flag = False
            for ui in range(3, -1, -1):
                d = (g // (10 ** ui)) % 10
                if d == 0:
                    zero_flag = True
                else:
                    if zero_flag and gs:
                        gs += "零"
                    gs += _CN_DIGITS[d] + _CN_UNITS[ui]
                    zero_flag = False
            result += gs + _CN_BIG_UNITS[gi]
        result += "元"
    if decimal > 0:
        jiao = int(decimal * 10) % 10
        fen = int(decimal * 100) % 10
        if jiao:
            result += _CN_DIGITS[jiao] + "角"
        if fen:
            result += _CN_DIGITS[fen] + "分"
    # 注：不加"整"——模板中金额占位符后已自带"整"字
    return result


def scan_next_number():
    """扫描处罚单目录，返回下一个编号（3位字符串）"""
    max_no = 0
    if not os.path.isdir(PENALTY_DIR):
        return "001"
    for fn in os.listdir(PENALTY_DIR):
        m = re.match(r"处罚通知单（(\d{3})）", fn)
        if m:
            max_no = max(max_no, int(m.group(1)))
    return f"{max_no + 1:03d}"


def replace_paragraph_text(paragraph, old, new):
    """在段落中替换文本，跨 run 安全：拼接全文→替换→写回首个 run 保留格式"""
    full = paragraph.text
    if old not in full:
        return False
    new_text = full.replace(old, new)
    runs = paragraph.runs
    if not runs:
        return False
    # 保留首个 run 的格式，清空其余 run
    runs[0].text = new_text
    for r in runs[1:]:
        r.text = ""
    return True


def set_run_font(run, name="宋体", size=12, bold=False):
    """设置 run 字体（含东亚字体）"""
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


def build_facts_paragraph(args):
    """构建正文首段：监理单位于X日现场检查发现...。（详见监理工程师通知单ZXXX）"""
    text = f"监理单位于{args.inspect_date}现场检查发现{args.facts}。"
    if args.related_notice:
        text += f"详见监理工程师通知单{args.related_notice}。"
    return text


def build_clause_paragraph(clause_num, clause_text):
    """构建条款段"""
    return (f"上述行为违反了《黄石二中新校区建设项目-施工管理违约处罚实施细则》"
            f"质量安全管理 第{clause_num}条{clause_text}之规定。")


def build_penalty_paragraph(args, amount_cn):
    """构建处罚段"""
    amount_str = f"{args.amount:.2f}"
    if args.penalty_text:
        # 用户自定义处罚正文（替换"对你项目部..."到"【需人工复核】"之间的内容）
        body = args.penalty_text
    else:
        rectify = args.rectify or "立即整改，整改完成后报监理单位复查验收"
        body = (f"对你项目部处以罚款人民币{amount_cn}（￥{amount_str}）【需人工复核】。"
                f"责令你项目部{rectify}。"
                f"贵部须引以为戒，杜绝此类行为再次发生。")
    return (f"现依据《建设工程施工合同》及《黄石二中新校区建设项目施工管理综合实施细则》"
            f"有关规定，{body}")


def verify(doc, expected_no):
    """读回校验"""
    errors = []
    # 编号
    all_text = "\n".join(p.text for p in doc.paragraphs)
    if f"HSEZ-FKTZ[{expected_no}]号" not in all_text:
        errors.append("编号缺失或错误")
    # 主表内容
    cell = doc.tables[0].cell(0, 0)
    cell_text = cell.text
    if "【待填" in cell_text:
        errors.append("存在未替换的占位符")
    if "【需人工复核】" not in cell_text:
        errors.append("【需人工复核】标记缺失")
    # 落款缩进
    for p in cell.paragraphs:
        t = p.text.strip()
        if t.startswith(("签发单位", "签发人", "日期：")):
            pPr = p._p.find(qn("w:pPr"))
            ind = pPr.find(qn("w:ind")) if pPr is not None else None
            if ind is not None:
                fcl = ind.get(qn("w:firstLineChars"))
                if fcl != "1700":
                    errors.append(f"落款缩进异常: {t[:10]}")
    # 无残留图片
    blip = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
    imgs = sum(len(c._element.findall(".//" + blip))
               for t in doc.tables for row in t.rows for c in row.cells)
    if imgs > 0:
        errors.append(f"残留 {imgs} 张图片")
    return errors


def main():
    parser = argparse.ArgumentParser(description="监理处罚通知单生成器")
    parser.add_argument("--type", required=True, choices=["安全", "质量"], help="处罚类型")
    parser.add_argument("--date", required=True, help="签发日期 M.D（如 8.28）")
    parser.add_argument("--summary", required=True, help="事由概述（楼栋+违规现象简述）")
    parser.add_argument("--facts", required=True, help="违规事实详情（正文首段）")
    parser.add_argument("--clause", required=True, help="条款号（如 47）")
    parser.add_argument("--amount", required=True, type=float, help="罚款金额（元）")
    parser.add_argument("--inspect-date", help="检查日期（如 2026年08月28日），默认同签发日期")
    parser.add_argument("--clause-text", help="条款内容，不填则查内置表")
    parser.add_argument("--rectify", help="整改要求，不填用通用文本")
    parser.add_argument("--related-notice", help="关联监理工程师通知单编号（如 Z033）")
    parser.add_argument("--penalty-text", help="自定义处罚正文（多部位/多金额时使用）")
    parser.add_argument("--no", help="指定编号（如 034），不填则自动扫描")
    parser.add_argument("--template", help="母本路径，默认用8.27模板")
    parser.add_argument("--dry-run", action="store_true", help="只打印不保存")
    args = parser.parse_args()

    # 编号
    new_no = args.no if args.no else scan_next_number()

    # 日期处理
    month, day = args.date.split(".")
    year = datetime.now().year
    date_cn = f"{year}年{int(month):02d}月{int(day):02d}日"
    if not args.inspect_date:
        args.inspect_date = date_cn

    # 条款
    clause_num = args.clause.lstrip("第").rstrip("条")
    clause_text = args.clause_text
    if not clause_text:
        clause_text = CLAUSES.get(clause_num, "")
        if not clause_text:
            print(f"⚠ 内置条款表无第{clause_num}条，请用 --clause-text 提供条款内容", file=sys.stderr)
            sys.exit(1)

    # 金额大写
    amount_cn = amount_to_chinese(args.amount)

    # 母本与输出
    template = args.template if args.template else DEFAULT_TEMPLATE
    if not os.path.isfile(template):
        print(f"✗ 母本不存在: {template}", file=sys.stderr)
        sys.exit(1)
    out_name = f"处罚通知单（{new_no}）（{args.type}）{args.date}.docx"
    out_path = os.path.join(PENALTY_DIR, out_name)

    if os.path.exists(out_path):
        print(f"✗ 目标文件已存在: {out_name}", file=sys.stderr)
        sys.exit(1)

    # 构建各段文本
    shiyou = f"事由：{args.summary}"
    facts_para = build_facts_paragraph(args)
    clause_para = build_clause_paragraph(clause_num, clause_text)
    penalty_para = build_penalty_paragraph(args, amount_cn)

    print(f"编号: HSEZ-FKTZ[{new_no}]号")
    print(f"类型: {args.type}")
    print(f"日期: {date_cn}")
    print(f"母本: {os.path.basename(template)}")
    print(f"输出: {out_name}")
    print(f"条款: 第{clause_num}条 {clause_text}")
    print(f"金额: {amount_cn}（￥{args.amount:.2f}）")
    print("---")
    print(shiyou)
    print(facts_para)
    print(clause_para)
    print(penalty_para)
    print("---")

    if args.dry_run:
        print("（dry-run，未保存）")
        return

    # 复制母本
    shutil.copyfile(template, out_path)
    doc = Document(out_path)

    # 1. 改编号（整段重写，规避跨 run）
    for p in doc.paragraphs:
        if "HSEZ-FKTZ[XXX]号" in p.text or "HSEZ-FKTZ[" in p.text:
            new_text = re.sub(r"HSEZ-FKTZ\[.*?\]号", f"HSEZ-FKTZ[{new_no}]号", p.text)
            for run in list(p.runs):
                run._element.getparent().remove(run._element)
            nr = p.add_run(new_text)
            set_run_font(nr, name="仿宋_GB2312", size=10.5)
            break

    # 2. 填主表占位符
    cell = doc.tables[0].cell(0, 0)
    for p in cell.paragraphs:
        full = p.text
        # 事由（母本占位符实际为：事由：【待填：楼栋及违规现象概括性描述10字以内】\n内容：，
        # 占位符常跨 run 拆分，须正则整段替换）
        m = re.search(r"【待填：楼栋及违规现象[^】]*】", full)
        if m:
            full = full.replace(m.group(0), args.summary)
        # 检查日期
        if "【待填：检查日期】" in full:
            full = full.replace("【待填：检查日期】", args.inspect_date)
        # 违规事实（母本占位符实际为：...现场检查发现【待填：违规事实详情，如XX楼...】。）
        if "现场检查发现【待填：违规事实" in full:
            facts = args.facts
            if args.related_notice:
                # 兼容用户已在 facts 中自带关联引用（详见…/（详见…））的情况，去重后统一由脚本追加
                facts = re.sub(r"[（(]?详见\s*《?\s*监理工程师通知单[^）)]*[）)]?", "", facts).strip("，。")
            full = re.sub(r"【待填：违规事实[^】]*】", facts, full)
            if args.related_notice and "详见监理工程师通知单" not in full:
                full = full.rstrip("。") + "。详见监理工程师通知单" + args.related_notice + "。"
        if full != p.text:
            runs = p.runs
            if runs:
                runs[0].text = full
                for r in runs[1:]:
                    r.text = ""
        # 条款
        replace_paragraph_text(p, "【待填：条款】", clause_num)
        replace_paragraph_text(p, "【待填：条款内容】", clause_text)
        # 金额
        replace_paragraph_text(p, "【待填：大写金额】", amount_cn)
        replace_paragraph_text(p, "【待填：金额】", f"{args.amount:.2f}")
        # 整改要求
        replace_paragraph_text(p, "【待填：整改要求】",
                               args.rectify or "立即整改，整改完成后报监理单位复查验收")
        # 签发日期
        replace_paragraph_text(p, "【待填：签发日期】", date_cn)

    # 3. 如果用户提供了自定义处罚正文，重写整个处罚段
    if args.penalty_text:
        for p in cell.paragraphs:
            if p.text.startswith("现依据"):
                for run in list(p.runs):
                    run._element.getparent().remove(run._element)
                nr = p.add_run(penalty_para)
                set_run_font(nr, name="宋体", size=12)
                break

    # 4. 保存
    doc.save(out_path)

    # 5. 读回校验
    errors = verify(Document(out_path), new_no)
    if errors:
        print("⚠ 校验发现问题:")
        for e in errors:
            print(f"  - {e}")
    else:
        print("✓ 校验通过：编号/占位符/金额标记/落款缩进/图片 全部OK")
    print(f"已生成: {out_path}")


if __name__ == "__main__":
    main()
