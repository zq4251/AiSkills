#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
监理日志 PDF 双面打印（长边翻转）—— 直接送默认打印机
==========================================================
用法:
  单份:   python print_pdf.py "C:/路径/监理日志.pdf"
  多份:   python print_pdf.py a.pdf b.pdf c.pdf
  指定打印机: python print_pdf.py a.pdf --printer "HP LaserJet ..."

策略（经验证 2026-09-01）:
  1. 读取打印机当前 DEVMODE 的 Duplex 值
  2. 已是 2(长边翻转) -> 直接送打印, 输出即为双面长边
  3. 是 1(单面)或3(短边) -> 尝试 SetPrinter 改为 2;
     若权限不足(修改打印机默认设置需管理员) -> 明确警告并提示
     手动在打印对话框选"双面-长边翻转", 但脚本仍照常送打
  4. --no-duplex-set 跳过全部检测直接送打

本机默认打印机 HP LaserJet MFP M232-M237 PCLm-S: 默认已为双面长边, 无需提权。
"""
import os
import sys
import argparse
import win32print
import win32api

DMDUP_SIMPLEX = 1
DMDUP_VERTICAL = 2     # 长边翻转(左侧装订), 本项目使用
DMDUP_HORIZONTAL = 3   # 短边翻转(顶部装订)

DUPLEX_NAMES = {1: "单面", 2: "双面-长边翻转", 3: "双面-短边翻转", 0: "未知"}

def get_duplex(printer_name):
    h = win32print.OpenPrinter(printer_name)
    try:
        dm = win32print.GetPrinter(h, 2)["pDevMode"]
        return int(dm.Duplex)
    finally:
        win32print.ClosePrinter(h)

def try_set_duplex(printer_name, duplex=DMDUP_VERTICAL):
    """尝试修改打印机默认设置; 权限不足时返回 False"""
    h = win32print.OpenPrinter(printer_name)
    try:
        info = win32print.GetPrinter(h, 2)
        dm = info["pDevMode"]
        dm.Duplex = duplex
        win32print.SetPrinter(h, 2, info, 0)
        return True
    except Exception:
        return False
    finally:
        win32print.ClosePrinter(h)

def main():
    ap = argparse.ArgumentParser(description="PDF 双面长边翻转打印")
    ap.add_argument("pdfs", nargs="+", help="PDF 文件路径(可多个)")
    ap.add_argument("--printer", help="指定打印机名, 默认用系统默认打印机")
    ap.add_argument("--no-duplex-set", action="store_true",
                    help="跳过双面检测/设置, 用当前打印机设置直接打")
    args = ap.parse_args()

    printer = args.printer or win32print.GetDefaultPrinter()
    print("打印机:", printer)

    for p in args.pdfs:
        if not os.path.isfile(p):
            print(f"文件不存在: {p}"); sys.exit(1)

    if not args.no_duplex_set:
        cur = get_duplex(printer)
        print(f"当前打印机双面设置: {DUPLEX_NAMES.get(cur, cur)}")
        if cur == DMDUP_VERTICAL:
            print("符合需求(双面-长边翻转), 直接送打印")
        elif try_set_duplex(printer, DMDUP_VERTICAL):
            print("已改为双面-长边翻转")
        else:
            print("⚠ 无法自动修改打印机双面设置(修改需管理员权限)")
            print("  当前为", DUPLEX_NAMES.get(cur, cur), "- 送打后将输出该模式")
            print("  若需双面长边: 请在打印对话框手动选择, 或让管理员执行本脚本")

    for p in args.pdfs:
        abs_p = os.path.abspath(p)
        rc = win32api.ShellExecute(0, "print", abs_p, None, os.path.dirname(abs_p), 0)
        print(f"已送打印: {abs_p} (rc={rc})")

    print("完成")

if __name__ == "__main__":
    main()
