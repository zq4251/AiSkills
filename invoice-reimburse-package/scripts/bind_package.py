#!/usr/bin/env python3
"""
bind_package.py — 发票装订成册

读取 verify_summary.py 生成的 invoice_data.json，产出可直接提交财务的「报销册」PDF：
  1. 封面汇总页（中文）：项目名称 + 待补全字段占位 + 发票明细表 + 金额合计
  2. 发票排版页：A4 每页 2 张，页眉标注项目/日期，页脚标注「第 X 页 / 共 Y 页」
  3. 分类分隔页（可选）：每个类别前插入一页类别标题，物理装订时一目了然
  4. 合并为 报销册_<project>.pdf

用法：
  python bind_package.py --data "C:/.../invoice_data.json" \
      [--project 黄石二中] [--payee 张三] [--project-code XXX] \
      [--approver 李四] [--account 6222xxxx] [--separators] [--out 报销册.pdf]
"""

import os
import sys
import json
import argparse
from datetime import datetime
from io import BytesIO

from pypdf import PdfReader, PdfWriter, PageObject

# ---------- reportlab（中文） ----------
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle, Paragraph,
                                Spacer, HRFlowable)
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont

pdfmetrics.registerFont(UnicodeCIDFont('STSong-Light'))
FONT = 'STSong-Light'

A4_W, A4_H = A4
MARGIN = 5 * mm


# ---------- 文本/页绘制 ----------
def make_decoration(project, date_str, page_label):
    """生成带页眉页脚的 A4 装饰页（空白，供贴发票用）。"""
    buf = BytesIO()
    c = canvas_create(buf)
    # 页眉
    c.setFont(FONT, 9)
    c.setFillColor(colors.HexColor('#333333'))
    c.drawString(MARGIN, A4_H - 16 * mm, f"报销册 · {project or '未命名项目'}")
    c.drawRightString(A4_W - MARGIN, A4_H - 16 * mm, date_str)
    c.setStrokeColor(colors.HexColor('#999999'))
    c.setLineWidth(0.5)
    c.line(MARGIN, A4_H - 18 * mm, A4_W - MARGIN, A4_H - 18 * mm)
    # 页脚
    c.drawCentredString(A4_W / 2, 12 * mm, page_label)
    c.showPage()
    c.save()
    buf.seek(0)
    return PdfReader(buf).pages[0]


def make_separator(category, count, page_label):
    """生成类别分隔页。"""
    buf = BytesIO()
    c = canvas_create(buf)
    c.setFillColor(colors.HexColor('#1F3864'))
    c.setFont(FONT, 22)
    c.drawCentredString(A4_W / 2, A4_H / 2 + 8 * mm, f"类别：{category}")
    c.setFont(FONT, 12)
    c.setFillColor(colors.HexColor('#555555'))
    c.drawCentredString(A4_W / 2, A4_H / 2 - 4 * mm, f"本类共 {count} 张发票")
    c.setFont(FONT, 9)
    c.setFillColor(colors.HexColor('#999999'))
    c.drawCentredString(A4_W / 2, 12 * mm, page_label)
    c.showPage()
    c.save()
    buf.seek(0)
    return PdfReader(buf).pages[0]


def canvas_create(buf):
    from reportlab.pdfgen import canvas
    return canvas.Canvas(buf, pagesize=A4)


def place_invoice(page, fp, x0, y0, max_w, max_h):
    """将单张发票缩放到 (max_w,max_h) 区域，居中贴到 page 的 (x0,y0) 位置。"""
    src = PdfReader(fp).pages[0]
    sw = float(src.mediabox.width)
    sh = float(src.mediabox.height)
    sc = min(max_w / sw, max_h / sh) * 0.97
    tw, th = sw * sc, sh * sc
    tx = x0 + (max_w - tw) / 2
    ty = y0 + (max_h - th) / 2
    page.merge_transformed_page(src, (sc, 0, 0, sc, tx, ty))


# ---------- 封面页 ----------
def make_cover(data):
    buf = BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            leftMargin=18 * mm, rightMargin=18 * mm,
                            topMargin=18 * mm, bottomMargin=18 * mm,
                            title=f"报销汇总表 · {data.get('project','')}")
    ss = getSampleStyleSheet()
    h1 = ParagraphStyle('h1', parent=ss['Title'], fontName=FONT, fontSize=18,
                        textColor=colors.HexColor('#1F3864'), spaceAfter=4)
    sub = ParagraphStyle('sub', parent=ss['Normal'], fontName=FONT, fontSize=9,
                         textColor=colors.HexColor('#666666'))
    label = ParagraphStyle('label', parent=ss['Normal'], fontName=FONT, fontSize=10,
                           textColor=colors.HexColor('#1F3864'))
    cell = ParagraphStyle('cell', parent=ss['Normal'], fontName=FONT, fontSize=9)
    cellr = ParagraphStyle('cellr', parent=cell, alignment=2)

    elems = []
    elems.append(Paragraph(f"报销汇总表 · {data.get('project') or '未命名项目'}", h1))
    elems.append(Paragraph(
        f"生成时间：{data.get('generated_at','')}　|　发票 {data.get('count',0)} 张　|　"
        f"合计 <b>¥{data.get('total',0):,.2f}</b>", sub))
    elems.append(Spacer(1, 6 * mm))

    # 发票明细
    elems.append(Paragraph("一、发票明细", label))
    elems.append(Spacer(1, 2 * mm))
    head = ['序号', '发票号码', '开票日期', '金额(元)', '类别']
    table_data = [[Paragraph(f"<b>{h}</b>", cell) for h in head]]
    for i, r in enumerate(data.get('rows', []), 1):
        amt = r.get('amount')
        amt_s = f"{amt:,.2f}" if isinstance(amt, (int, float)) else "（待填）"
        no_s = r.get('invoice_no') or '（待填）'
        table_data.append([
            Paragraph(str(i), cell),
            Paragraph(no_s, cell),
            Paragraph(r.get('date') or '—', cell),
            Paragraph(amt_s, cellr),
            Paragraph(r.get('category') or '', cell),
        ])
    # 合计行
    table_data.append([
        Paragraph('', cell), Paragraph('', cell), Paragraph('合计', cell),
        Paragraph(f"{data.get('total',0):,.2f}", cellr), Paragraph('', cell)
    ])
    dt = Table(table_data, colWidths=[14 * mm, 36 * mm, 28 * mm, 32 * mm, 50 * mm], repeatRows=1)
    dt.setStyle(TableStyle([
        ('FONT', (0, 0), (-1, -1), FONT, 9),
        ('BOX', (0, 0), (-1, -1), 0.5, colors.HexColor('#BBBBBB')),
        ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#DDDDDD')),
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1F3864')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#F2F5FA')),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
    ]))
    elems.append(dt)

    if data.get('warnings'):
        elems.append(Spacer(1, 5 * mm))
        elems.append(Paragraph("二、核验提示（需人工处理）", label))
        for w in data['warnings']:
            elems.append(Paragraph(f"• {w}", cell))

    elems.append(Spacer(1, 4 * mm))
    elems.append(HRFlowable(width='100%', color=colors.HexColor('#CCCCCC')))
    elems.append(Paragraph(
        "本表由 invoice-reimburse-package 自动生成，金额已自动合计；"
        "发票号/金额识别结果请人工核对无误后提交。", sub))

    doc.build(elems)
    buf.seek(0)
    return PdfReader(buf).pages[0]


# ---------- 主流程 ----------
def group_by_category(rows):
    groups = []
    seen = set()
    for r in rows:
        c = r.get('category') or '未分类'
        if c not in seen:
            seen.add(c)
            groups.append((c, []))
        groups[-1][1].append(r)
    return groups


def main():
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding='utf-8')
        except Exception:
            pass

    ap = argparse.ArgumentParser(description='发票装订成册')
    ap.add_argument('--data', required=True, help='invoice_data.json 路径')
    ap.add_argument('--project', default='', help='项目名称（覆盖json）')
    ap.add_argument('--separators', action='store_true', help='每个类别前插入分隔页')
    ap.add_argument('--out', default='', help='输出PDF路径')
    args = ap.parse_args()

    with open(args.data, 'r', encoding='utf-8') as f:
        data = json.load(f)
    if args.project:
        data['project'] = args.project

    src_dir = os.path.dirname(os.path.abspath(args.data))
    date_str = datetime.now().strftime('%Y-%m-%d')

    # 收集所有发票 PDF 实际路径
    for r in data.get('rows', []):
        r['_fp'] = os.path.join(src_dir, r['file']) if not os.path.isabs(r['file']) else r['file']

    groups = group_by_category(data.get('rows', []))

    # 计算总页数（用于页脚编号）
    total_sheets = 1  # 封面
    for c, rs in groups:
        if args.separators:
            total_sheets += 1
        total_sheets += (len(rs) + 1) // 2

    writer = PdfWriter()
    page_no = 1

    # 封面
    cover = make_cover(data)
    writer.add_page(cover)
    page_no += 1

    half_h = (A4_H - 2 * MARGIN) / 2
    max_w = A4_W - 2 * MARGIN

    for c, rs in groups:
        if args.separators:
            lab = f"第 {page_no} 页 / 共 {total_sheets} 页"
            writer.add_page(make_separator(c, len(rs), lab))
            page_no += 1

        # 2-up 排版
        for i in range(0, len(rs), 2):
            lab = f"第 {page_no} 页 / 共 {total_sheets} 页"
            deco = make_decoration(data.get('project', ''), date_str, lab)
            # 上半页
            r0 = rs[i]
            if os.path.exists(r0['_fp']):
                place_invoice(deco, r0['_fp'], MARGIN, A4_H / 2 + MARGIN, max_w, half_h)
            # 下半页
            if i + 1 < len(rs):
                r1 = rs[i + 1]
                if os.path.exists(r1['_fp']):
                    place_invoice(deco, r1['_fp'], MARGIN, MARGIN, max_w, half_h)
            writer.add_page(deco)
            page_no += 1

    out_name = args.out or os.path.join(src_dir, f"报销册_{data.get('project') or '全部'}.pdf")
    tmp = out_name + '.tmp'
    with open(tmp, 'wb') as f:
        writer.write(f)
    os.replace(tmp, out_name)

    print('=' * 60)
    print(f"✓ 报销册已生成：{out_name}")
    print(f"  共 {total_sheets} 页A4（封面1 + 发票排版 {total_sheets-1} 页）")
    print(f"  发票 {data.get('count',0)} 张，合计 ¥{data.get('total',0):,.2f}")
    print('=' * 60)


if __name__ == '__main__':
    main()
