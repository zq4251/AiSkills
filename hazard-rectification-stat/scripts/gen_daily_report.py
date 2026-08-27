#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全日报巡查汇报 生成器 —— 严格参照「安全日报巡查汇报模版.md」输出。

从 hazard_stat.py 的统计 JSON 直接生成符合模板的日报：
  一、总体情况
  二、各区域整改情况表（区域 × 遗留/新增/未整改/已整改/合计）
  三、详细说明（区域级，不列具体隐患）

输出：
  * 默认同时产出 docx（工作目录根，即清单文件所在当天日目录）与 txt（.process/）
  * --docx-only  只出 docx，不出 txt
  * --txt-only   只出 txt，不出 docx
  * --out <路径> 指定 txt 输出路径（此时不产出 docx）

用法:
  python gen_daily_report.py <stat.json>
  python gen_daily_report.py <stat.json> --txt-only --out <输出.txt>
"""
import argparse, json, os, sys

from docx import Document
from docx.shared import Pt, Cm
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

# 与 hazard_stat.py 保持一致的 src 语义
SRC_LEGACY = "前期遗留"
SRC_NEW = "本日新发现"
SRC_MISS = "待补全"


def load_stat(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def per_building_src_counts(S):
    """按区域统计 遗留/新增/待补全（仅未整改项）。返回 {区域: {legacy,new,miss}}。"""
    res = {}
    byb_unrec = S.get("by_building_unrectified", {})
    for b, items in byb_unrec.items():
        d = res.setdefault(b, {"legacy": 0, "new": 0, "miss": 0})
        for it in items:
            s = it.get("src", "")
            if s == SRC_LEGACY:
                d["legacy"] += 1
            elif s == SRC_NEW:
                d["new"] += 1
            elif s == SRC_MISS:
                d["miss"] += 1
    return res


def top5_str(S):
    """未整改楼栋 TOP5，按未整改数降序，'8-2号楼 9项、8-1号楼 5项'。"""
    byb = S.get("by_building", {})
    lst = sorted(((b, d.get("undone", 0)) for b, d in byb.items() if d.get("undone", 0) > 0),
                 key=lambda x: -x[1])
    return "、".join("%s %d项" % (b, n) for b, n in lst[:5])


def section1(S):
    total, done, undone = S["total"], S["done"], S["undone"]
    pct = S.get("done_pct", round(done / total * 100, 1) if total else 0)
    risk = S.get("risk_types_display", "") or "其他安全隐患"
    top = top5_str(S)
    return "本期共排查安全隐患 %d 项；已整改闭环 %d 项，占比 %s%%；未整改 %d 项。" \
           "风险集中于%s等类型。未整改隐患主要集中在 %s 等区域。" % (total, done, pct, undone, risk, top)


def section2(S, src_counts):
    """各区域整改情况表。返回 (表头行, 数据行列表, 合计行)。"""
    headers = ["区域", "遗留", "新增", "未整改", "已整改", "合计"]
    byb = S.get("by_building", {})
    order = list(byb.keys())
    rows = []
    sums = {"legacy": 0, "new": 0, "undone": 0, "done": 0, "total": 0}
    for b in order:
        d = byb[b]
        sc = src_counts.get(b, {})
        legacy, new, miss = sc.get("legacy", 0), sc.get("new", 0), sc.get("miss", 0)
        undone, done = d.get("undone", 0), d.get("done", 0)
        total = d.get("total", 0)
        rows.append([b, legacy, new, undone, done, total])
        sums["legacy"] += legacy; sums["new"] += new
        sums["undone"] += undone; sums["done"] += done; sums["total"] += total
    return headers, rows, sums


def section3(S, src_counts):
    """区域级详细说明，不列具体隐患条目。"""
    byb = S.get("by_building", {})
    paras = []
    for b, d in byb.items():
        total, done, undone = d.get("total", 0), d.get("done", 0), d.get("undone", 0)
        sc = src_counts.get(b, {})
        legacy, new, miss = sc.get("legacy", 0), sc.get("new", 0), sc.get("miss", 0)
        if undone == 0:
            paras.append("### %s\n\n本区域共排查隐患 %d 项，已全部闭环。" % (b, total))
            continue
        head = "### %s\n\n本区域共排查隐患 %d 项，已整改闭环 %d 项，未整改 %d 项" % (b, total, done, undone)
        if done == 0 and total > 0:
            head += "，本栋零整改、须重点督办"
        head += "。"
        detail = "其中前期遗留 %d 项、本日新发现 %d 项" % (legacy, new)
        if miss:
            detail += "、待补全 %d 项" % miss
        detail += "。隐患集中于临边防护及高处坠落、临时用电及触电、文明施工及消防等类型，存在坠落、触电及物体打击等风险，已要求限期整改并报送整改照片复查。"
        paras.append(head + detail)
    return paras


def render(S):
    src_counts = per_building_src_counts(S)
    today = S.get("today", "")
    # 标题：2026年8月6日安全巡查汇报
    try:
        y, m, d = today.split("-")
        title = "%s年%s月%s日安全巡查汇报" % (y, int(m), int(d))
    except Exception:
        title = "安全巡查汇报"

    lines = [title, "", "一、总体情况", "", section1(S), ""]
    # 表格
    lines.append("二、各区域整改情况表")
    lines.append("")
    headers, rows, sums = section2(S, src_counts)
    lines.append("| " + " | ".join(headers) + " |")
    lines.append("| " + " | ".join(":---:" for _ in headers) + " |")
    for r in rows:
        lines.append("| " + " | ".join(str(x) for x in r) + " |")
    lines.append("| " + " | ".join(["**合计**", str(sums["legacy"]), str(sums["new"]),
                                    str(sums["undone"]), str(sums["done"]), str(sums["total"])]) + " |")
    miss_total = S.get("miss", 0)
    lines.append("")
    lines.append("注：未整改 = 遗留 + 新增 + 待补全；待补全 %d 项不单列。" % miss_total)
    lines.append("")
    # 详细说明
    lines.append("三、详细说明")
    lines.append("")
    for p in section3(S, src_counts):
        lines.append(p)
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


# ---------- docx 渲染 ----------
def _set_font(run, name='宋体', size=11, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = rPr.makeelement(qn('w:rFonts'), {})
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), name)
    rFonts.set(qn('w:ascii'), name)
    rFonts.set(qn('w:hAnsi'), name)


def _add_para(doc, text, size=11, bold=False, align=None, indent=False, space_after=6):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    if indent:
        p.paragraph_format.left_indent = Cm(0.75)
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(text)
    _set_font(r, '宋体', size, bold)
    return p


def _add_table(doc, headers, rows, total_row=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ''
        _set_font(hdr[i].paragraphs[0].add_run(h), '黑体', 10.5, bold=True)
        hdr[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ''
            _set_font(cells[i].paragraphs[0].add_run(str(val)), '宋体', 10.5)
            cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    if total_row is not None:
        cells = t.add_row().cells
        for i, val in enumerate(total_row):
            cells[i].text = ''
            _set_font(cells[i].paragraphs[0].add_run(str(val)), '宋体', 10.5, bold=(i == 0))
            cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    return t


def render_docx(S, out_path):
    src_counts = per_building_src_counts(S)
    today = S.get("today", "")
    try:
        y, m, d = today.split("-")
        title = "%s年%s月%s日安全巡查汇报" % (y, int(m), int(d))
    except Exception:
        title = "安全巡查汇报"

    doc = Document()
    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(11)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    # 标题（居中，黑体 16pt）
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_font(tp.add_run(title), '黑体', 16, bold=True)
    sp = doc.add_paragraph()
    sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _set_font(sp.add_run('统计基准日：%s' % today), '宋体', 11)
    sp.paragraph_format.space_after = Pt(12)

    # 一、总体情况
    _add_para(doc, '一、总体情况', 14, bold=True, space_after=6)
    _add_para(doc, section1(S), 11, indent=True)

    # 二、各区域整改情况表
    _add_para(doc, '二、各区域整改情况表', 14, bold=True, space_after=6)
    headers, rows, sums = section2(S, src_counts)
    _add_table(doc, headers, rows,
               total_row=["合计", sums["legacy"], sums["new"], sums["undone"], sums["done"], sums["total"]])
    _add_para(doc, '注：未整改 = 遗留 + 新增 + 待补全；待补全 %d 项不单列。' % S.get("miss", 0),
              9, indent=True, space_after=10)

    # 三、详细说明
    _add_para(doc, '三、详细说明', 14, bold=True, space_after=6)
    for p in section3(S, src_counts):
        if p.startswith('### '):
            _add_para(doc, p[4:].split('\n')[0], 11, bold=True, space_after=2)
            body = p.split('\n\n', 1)[1] if '\n\n' in p else ''
            if body:
                _add_para(doc, body, 11, indent=True, space_after=8)
        else:
            _add_para(doc, p, 11, indent=True, space_after=8)

    doc.save(out_path)
    return out_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("stat", help="hazard_stat 输出的 JSON 路径")
    ap.add_argument("--out", default=None, help="txt 输出路径；指定时只出 txt（不产 docx）")
    ap.add_argument("--docx-only", action="store_true", help="只出 docx（工作目录根），不出 txt")
    ap.add_argument("--txt-only", action="store_true", help="只出 txt，不出 docx")
    args = ap.parse_args()

    S = load_stat(args.stat)
    text = render(S)
    today = S.get("today", "unknown")

    stat_dir = os.path.dirname(os.path.abspath(args.stat))
    # 工作目录根 = stat.json 的父目录（.process）的父目录，即清单文件所在当天日目录
    work_root = os.path.dirname(stat_dir)
    docx_path = os.path.join(work_root, "安全日报_%s.docx" % today)
    txt_path = os.path.join(stat_dir, "安全日报_%s.txt" % today)

    if args.out:
        # 显式 --out：仅 txt 到指定路径
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
        print("SAVED ->", args.out)
        print(text)
        return

    if not args.txt_only:
        render_docx(S, docx_path)
        print("SAVED ->", docx_path)
    if not args.docx_only:
        with open(txt_path, "w", encoding="utf-8") as f:
            f.write(text)
        print("SAVED ->", txt_path)
    print(text)


if __name__ == "__main__":
    main()
