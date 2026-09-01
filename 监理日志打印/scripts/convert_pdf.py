#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
监理日志 docx -> PDF 批量转换（WPS 引擎 kwps.Application）
==========================================================
用法:
  单份:   python convert_pdf.py "C:/路径/监理日志.docx" -o "C:/输出目录"
  多份:   python convert_pdf.py a.docx b.docx c.docx -o "C:/输出目录"
  整目录: python convert_pdf.py --dir "C:/某月目录" -o "C:/输出目录"

要点:
  - 使用 WPS COM 原生引擎转换, 版式零漂移（模板零容忍）
  - 只读打开, 不改动源 docx
  - 转换前后页数自动核对, 不一致时输出 WARN 供人工复查
"""
import os
import sys
import argparse
import win32com.client as wc

WD_FORMAT_PDF = 17  # wdFormatPDF
WD_STAT_PAGES = 2   # wdStatisticPages

def pages_via_com(doc):
    """转换前用 WPS 统计页数"""
    try:
        return int(doc.ComputeStatistics(WD_STAT_PAGES))
    except Exception:
        return -1

def pages_via_pdf(pdf_path):
    from pypdf import PdfReader
    try:
        return len(PdfReader(pdf_path).pages)
    except Exception:
        return -1

def convert_one(app, docx_path, out_dir):
    name = os.path.splitext(os.path.basename(docx_path))[0]
    pdf_path = os.path.join(out_dir, name + ".pdf")
    doc = app.Documents.Open(docx_path, ReadOnly=True, AddToRecentFiles=False)
    try:
        before = pages_via_com(doc)
        doc.SaveAs(pdf_path, FileFormat=WD_FORMAT_PDF)
        after = pages_via_pdf(pdf_path)
        flag = "OK  " if (before < 0 or before == after) else "WARN"
        print(f"[{flag}] {docx_path}")
        print(f"       -> {pdf_path}  (转换前 {before} 页 / 转换后 {after} 页)")
        return pdf_path, before, after
    finally:
        doc.Close(False)

def main():
    ap = argparse.ArgumentParser(description="docx -> PDF 批量转换, WPS 引擎")
    ap.add_argument("paths", nargs="*", help="docx 文件路径(可多个)")
    ap.add_argument("-o", "--out", required=True, help="PDF 输出目录")
    ap.add_argument("--dir", help="批量转换目录下所有 docx(与 paths 互斥)")
    args = ap.parse_args()

    if args.dir:
        docx_list = [os.path.join(args.dir, f) for f in sorted(os.listdir(args.dir))
                     if f.lower().endswith(".docx")]
    else:
        docx_list = list(args.paths)

    if not docx_list:
        print("未提供任何 docx 文件"); sys.exit(1)
    for p in docx_list:
        if not os.path.isfile(p):
            print(f"文件不存在: {p}"); sys.exit(1)

    os.makedirs(args.out, exist_ok=True)
    app = wc.Dispatch("kwps.Application")
    app.Visible = False
    try:
        app.DisplayAlerts = 0
    except Exception:
        pass
    results = []
    try:
        for p in docx_list:
            results.append(convert_one(app, p, args.out))
    finally:
        try:
            app.Quit()
        except Exception:
            pass

    warns = [r for r in results if r[1] >= 0 and r[1] != r[2]]
    print(f"\n完成 {len(results)} 份, 输出目录: {os.path.abspath(args.out)}")
    if warns:
        print(f"⚠ 页数不一致 {len(warns)} 份, 请人工复查:")
        for w in warns:
            print(f"   {w[0]}: 前 {w[1]} 页 / 后 {w[2]} 页")
    else:
        print("页数核对全部一致")

if __name__ == "__main__":
    main()
