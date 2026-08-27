#!/usr/bin/env python3
"""
verify_summary.py — 发票核验 + 汇总

扫描源目录下所有发票 PDF，提取每张发票的：
  发票号码 / 开票日期 / 价税合计金额 / 所属类别（按子目录）
做三件事：
  1. 核验：按发票号查重，标记缺金额/缺发票号的发票
  2. 汇总：金额自动合计，按类别分组统计
  3. 输出：
       - invoice_data.json       （供 bind_package.py 装订使用）
       - 报销汇总表.md           （含「待补全信息清单」，半成品填空）
       - 报销汇总表.xlsx         （金额自动合计，可直接打印/贴报销单）

用法：
  python verify_summary.py --src "C:/Users/张谦/Desktop/报销/黄石二中" [--exclude 电费] [--project 黄石二中]
"""

import os
import re
import sys
import json
import argparse
from datetime import datetime

from _pdf_text import extract_text, parse_invoice, text_quality

# 输出文件名中需排除的关键词（避免把历史产物再次纳入）
SKIP_KEYWORDS = ('打印', '报销册', '汇总', 'invoice_data')


def collect_files(src, exclude):
    out = []
    for root, _, files in os.walk(src):
        for f in sorted(files):
            if not f.lower().endswith('.pdf'):
                continue
            if any(kw in f for kw in SKIP_KEYWORDS):
                continue
            if any(kw in f for kw in exclude):
                continue
            out.append(os.path.join(root, f))
    return out


def category_of(fp, src):
    rel = os.path.relpath(os.path.dirname(fp), src)
    return rel if rel and rel != '.' else '未分类'


def build_rows(files, src):
    rows = []
    seen = {}
    warnings = []
    for fp in files:
        fn = os.path.basename(fp)
        text = extract_text(fp)
        no, amt, dt = parse_invoice(text)
        has_text = text_quality(text)

        if no and no in seen:
            warnings.append(f"⚠ 重复发票号 {no}：{fn} 与 {os.path.basename(seen[no])}（请人工确认是否同一张）")
        if no:
            seen[no] = fp

        if not has_text:
            warnings.append(f"⚠ 文本为空：{fn}（疑似扫描件/图片PDF，建议 OCR 后核对）")
        if amt is None:
            warnings.append(f"⚠ 未提取到金额：{fn}（请人工填入金额）")
        if no is None and has_text:
            warnings.append(f"⚠ 未提取到发票号：{fn}（请人工核对）")

        rows.append({
            'file': fn,
            'invoice_no': no or '',
            'date': dt or '',
            'amount': amt,
            'category': category_of(fp, src),
            'has_text': has_text,
        })
    return rows, warnings


def summarize(rows):
    by_cat = {}
    for r in rows:
        c = r['category']
        by_cat.setdefault(c, {'count': 0, 'amount': 0.0})
        by_cat[c]['count'] += 1
        if r['amount'] is not None:
            by_cat[c]['amount'] += r['amount']
    for c in by_cat:
        by_cat[c]['amount'] = round(by_cat[c]['amount'], 2)
    return by_cat


def write_json(path, project, rows, total, count, warnings):
    data = {
        'project': project,
        'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M'),
        'count': count,
        'total': round(total, 2),
        'rows': rows,
        'warnings': warnings,
    }
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def write_markdown(path, project, rows, total, count, by_cat, warnings):
    lines = []
    lines.append(f"# 报销汇总表 · {project or '未命名项目'}")
    lines.append("")
    lines.append(f"> 自动生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M')}　|　共 {count} 张发票　|　合计 ¥{total:,.2f}")
    lines.append("")
    lines.append("## 发票明细")
    lines.append("")
    lines.append("| 序号 | 发票号码 | 开票日期 | 金额(元) | 类别 | 文件 |")
    lines.append("|------|----------|----------|---------:|------|------|")
    for i, r in enumerate(rows, 1):
        amt = f"{r['amount']:,.2f}" if r['amount'] is not None else "（待填）"
        lines.append(f"| {i} | {r['invoice_no'] or '（待填）'} | {r['date'] or '—'} | {amt} | {r['category']} | {r['file']} |")
    lines.append("")
    lines.append(f"**合计：{count} 张，¥{total:,.2f}**")
    lines.append("")
    lines.append("## 分类统计")
    lines.append("")
    lines.append("| 类别 | 张数 | 金额(元) |")
    lines.append("|------|-----:|----------:|")
    for c, v in by_cat.items():
        lines.append(f"| {c} | {v['count']} | {v['amount']:,.2f} |")
    lines.append("")
    if warnings:
        lines.append("## 核验提示（需人工处理）")
        lines.append("")
        for w in warnings:
            lines.append(f"- {w}")
        lines.append("")
    with open(path, 'w', encoding='utf-8') as f:
        f.write("\n".join(lines))


def write_xlsx(path, project, rows, total, count, by_cat, warnings):
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    # ---- Sheet1: 汇总表 ----
    ws = wb.active
    ws.title = "报销汇总"
    title_font = Font(bold=True, size=14)
    hdr_font = Font(bold=True)
    thin = Side(style='thin', color='BBBBBB')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws['A1'] = f"报销汇总表 · {project or '未命名项目'}"
    ws['A1'].font = title_font
    ws['A2'] = f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M')}    共 {count} 张    合计 ¥{total:,.2f}"
    # 明细表头
    hdr_row = 4
    headers = ["序号", "发票号码", "开票日期", "金额(元)", "类别", "文件"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(hdr_row, c, h)
        cell.font = hdr_font
        cell.border = border
    for i, row in enumerate(rows, 1):
        rr = hdr_row + i
        amt = row['amount'] if row['amount'] is not None else 0.0
        vals = [i, row['invoice_no'] or '（待填）', row['date'] or '', amt,
                row['category'], row['file']]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(rr, c, v)
            cell.border = border
            if c == 4:
                cell.number_format = '#,##0.00'
    total_row = hdr_row + len(rows) + 1
    ws.cell(total_row, 3, "合计").font = hdr_font
    tc = ws.cell(total_row, 4, total)
    tc.font = hdr_font
    tc.number_format = '#,##0.00'

    widths = [6, 20, 14, 14, 16, 40]
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w

    # ---- Sheet2: 分类统计 ----
    ws2 = wb.create_sheet("分类统计")
    ws2.append(["类别", "张数", "金额(元)"])
    for c in range(1, 4):
        ws2.cell(1, c).font = hdr_font
    for cat, v in by_cat.items():
        ws2.append([cat, v['count'], v['amount']])
        ws2.cell(ws2.max_row, 3).number_format = '#,##0.00'
    ws2.append(["合计", count, total])
    ws2.cell(ws2.max_row, 3).number_format = '#,##0.00'
    ws2.column_dimensions['A'].width = 20
    ws2.column_dimensions['B'].width = 8
    ws2.column_dimensions['C'].width = 16

    # ---- Sheet3: 核验提示 ----
    if warnings:
        ws3 = wb.create_sheet("核验提示")
        ws3.append(["需人工处理的提示"])
        ws3.cell(1, 1).font = hdr_font
        for w in warnings:
            ws3.append([w])
        ws3.column_dimensions['A'].width = 80

    wb.save(path)


def main():
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding='utf-8')
        except Exception:
            pass

    ap = argparse.ArgumentParser(description='发票核验 + 汇总')
    ap.add_argument('--src', required=True, help='包含发票PDF的源目录')
    ap.add_argument('--exclude', action='append', default=[], help='排除关键词（可多次）')
    ap.add_argument('--project', default='', help='项目名称（用于标题/分类）')
    args = ap.parse_args()

    src = os.path.abspath(args.src)
    if not os.path.isdir(src):
        print(f"源目录不存在：{src}")
        sys.exit(1)

    print('=' * 60)
    print(f'源目录：{src}')
    print(f'项目：{args.project or "（未指定）"}')
    print('=' * 60)

    files = collect_files(src, args.exclude or [])
    print(f'扫描到 {len(files)} 张发票PDF')
    if not files:
        print('无符合条件的PDF，退出。')
        return

    rows, warnings = build_rows(files, src)
    total = sum(r['amount'] for r in rows if r['amount'] is not None)
    total = round(total, 2)
    by_cat = summarize(rows)

    json_path = os.path.join(src, 'invoice_data.json')
    md_path = os.path.join(src, '报销汇总表.md')
    xlsx_path = os.path.join(src, '报销汇总表.xlsx')

    write_json(json_path, args.project, rows, total, len(rows), warnings)
    write_markdown(md_path, args.project, rows, total, len(rows), by_cat, warnings)
    write_xlsx(xlsx_path, args.project, rows, total, len(rows), by_cat, warnings)

    print(f'\n✓ 发票张数：{len(rows)}')
    print(f'✓ 金额合计：¥{total:,.2f}')
    print('✓ 分类统计：')
    for c, v in by_cat.items():
        print(f'    {c}：{v["count"]} 张，¥{v["amount"]:,.2f}')
    if warnings:
        print(f'\n⚠ 核验提示 {len(warnings)} 条（详见 报销汇总表.md / xlsx「核验提示」页）：')
        for w in warnings:
            print(f'    {w}')
    print('\n输出文件：')
    print(f'  - {json_path}')
    print(f'  - {md_path}')
    print(f'  - {xlsx_path}')
    print('\n下一步：运行 bind_package.py 装订成册，生成报销册 PDF。')


if __name__ == '__main__':
    main()
