#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
监理日志 docx 直接打印（双面长边翻转）—— WPS COM 引擎
==========================================================
用法:
  单份:   python print_docx.py "C:/路径/监理日志.docx"
  多份:   python print_docx.py a.docx b.docx c.docx
  指定打印机: python print_docx.py a.docx --printer "HP LaserJet ..."

为什么不用 PDF 打印(2026-09-01 实测):
  - 注册表 KWPS.PDF.9 的 print verb 指向旧版 wps.exe
    (C:/Users/张谦/AppData/Local/Kingsoft/WPS Office/12.1.0.19302/office6)
    该路径已不存在(实际安装在 D:/ruanj/WPS Office/12.8.2.18205/office6)
  - 即使改用真实路径执行 wps.exe /prometheus /pdf /n /p, 以及
    wpspdf.exe /p, 打印队列均无任务, 静默失效
  - 可靠链路 = WPS COM 打开源 docx + doc.PrintOut()
    走打印机默认 DEVMODE(本机已是 双面-长边翻转 A4 纵向), 实测入队并完成

PDF 用途保留: 转换脚本 convert_pdf.py 输出的 PDF 用于预览/归档/月报附档。
"""
import os
import sys
import argparse
import win32com.client as wc
import win32print

DMDUP_VERTICAL = 2  # 长边翻转

def get_duplex(printer_name):
    h = win32print.OpenPrinter(printer_name)
    try:
        dm = win32print.GetPrinter(h, 2)["pDevMode"]
        return int(dm.Duplex)
    finally:
        win32print.ClosePrinter(h)

def main():
    ap = argparse.ArgumentParser(description="docx 双面长边翻转打印, WPS 引擎")
    ap.add_argument("docxs", nargs="+", help="docx 文件路径(可多个)")
    ap.add_argument("--printer", help="指定打印机名, 默认用系统默认打印机")
    ap.add_argument("--no-duplex-check", action="store_true",
                    help="跳过双面检测, 直接用当前打印机设置打印")
    args = ap.parse_args()

    printer = args.printer or win32print.GetDefaultPrinter()
    print("打印机:", printer)

    for p in args.docxs:
        if not os.path.isfile(p):
            print(f"文件不存在: {p}")
            sys.exit(1)

    if not args.no_duplex_check:
        cur = get_duplex(printer)
        if cur == DMDUP_VERTICAL:
            print("双面检测: 双面-长边翻转, 符合需求")
        else:
            print(f"⚠ 当前打印机双面设置: {cur} (1=单面 2=长边 3=短边)")
            print("  打印将按当前设置输出; 如需双面长边请手动设置打印机")

    app = wc.Dispatch("kwps.Application")
    app.Visible = False
    try:
        app.DisplayAlerts = 0
    except Exception:
        pass
    try:
        for p in args.docxs:
            doc = app.Documents.Open(p, ReadOnly=True)
            try:
                pages = int(doc.ComputeStatistics(2))
                doc.PrintOut()
                print(f"已送打印: {os.path.abspath(p)} ({pages} 页)")
            finally:
                doc.Close(False)
    finally:
        app.Quit()

    print("完成")

if __name__ == "__main__":
    main()
