#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
文档真实页数统计 + 打印折算（WPS 引擎，双证法）
==============================================
用途：给台账「页码 / 页数」列回填时，必须知道每个文件的**真实页数**。
      Word 文件（doc/docx/wps）的页数无法从文件结构里读出来，必须由排版引擎渲染得出。

核心机制（双证法，防单点失败）：
  1. WPS COM  ComputeStatistics(wdStatisticPages=2)  -> pages_com
  2. 同文件另存 PDF 后用 pypdf 数页                     -> pages_pdf
  两者必须相等；不等或报错即输出 WARN，需人工复查，不许静默通过。

用法：
  # 只数页数
  python page_count.py a.docx b.doc c.wps --out page_count.json
  python page_count.py --dir "某目录" --out page_count.json

  # 数页数 + 按打印方式折算并打印页码
  python page_count.py --dir "某目录" --fold yb                  # 月报：封面单面 + 其余双面
  python page_count.py --dir "某目录" --fold jy                  # 纪要：全部双面
  python page_count.py --dir "某目录" --fold jy --mode single    # 只出单值页数（不累计）
  python page_count.py --dir "某目录" --fold jy --mode range     # 累计起止页码（默认）

折算公式（1 张纸 = 1 个页码）：
  jy（全双面）             张数 = ceil(N / 2)
  yb（封面单面+其余双面）   张数 = 1 + ceil((N-1) / 2)
  其中 N = 实测页数

输出模式（--mode）——决定回填台账「页码/页数」列的形态：
  range   累计起止页码，如 `2-3`；按案卷顺序首尾相接，用于「卷内目录」
  single  单值页数，如 `2`；每个文档独立计算，不累计（不是 1-2 这种区间）

硬规则：
  - 只读打开，源文件零改动（ReadOnly=True, AddToRecentFiles=False）
  - 必须用受管 venv 的 python（含 pywin32 + pypdf），Windows 双 Python 隐患：
    C:\\Users\\张谦\\.workbuddy\\binaries\\python\\envs\\default\\Scripts\\python.exe
"""
import os
import sys
import math
import json
import glob
import argparse

import win32com.client as wc

WD_FORMAT_PDF = 17   # wdFormatPDF
WD_STAT_PAGES = 2    # wdStatisticPages
EXTS = ('.doc', '.docx', '.wps', '.wpt', '.dot', '.rtf')


def collect(paths, dirs):
    out = []
    for p in paths or []:
        if os.path.isfile(p):
            out.append(os.path.abspath(p))
        else:
            print(f'!! 文件不存在: {p}')
    for d in dirs or []:
        for f in sorted(os.listdir(d)):
            full = os.path.join(d, f)
            if os.path.isfile(full) and f.lower().endswith(EXTS) and '_备份_' not in f:
                out.append(os.path.abspath(full))
    # 去重保序
    seen, res = set(), []
    for p in out:
        if p not in seen:
            seen.add(p)
            res.append(p)
    return res


def count_one(app, path, pdf_dir):
    rec = {'name': os.path.basename(path), 'path': path}
    doc = None
    try:
        doc = app.Documents.Open(path, ReadOnly=True, AddToRecentFiles=False)
        try:
            doc.Repaginate()
        except Exception:
            pass
        try:
            rec['pages_com'] = int(doc.ComputeStatistics(WD_STAT_PAGES))
        except Exception as e:
            rec['pages_com'] = None
            rec['err_com'] = str(e)[:70]
        pdf = os.path.join(pdf_dir, os.path.splitext(rec['name'])[0] + '.pdf')
        try:
            doc.SaveAs(pdf, FileFormat=WD_FORMAT_PDF)
            from pypdf import PdfReader
            rec['pages_pdf'] = len(PdfReader(pdf).pages)
        except Exception as e:
            rec['pages_pdf'] = None
            rec['err_pdf'] = str(e)[:70]
    except Exception as e:
        rec['err_open'] = str(e)[:90]
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
    rec['pages'] = rec.get('pages_com') if rec.get('pages_com') == rec.get('pages_pdf') else None
    rec['match'] = (rec.get('pages_com') is not None
                    and rec.get('pages_com') == rec.get('pages_pdf'))
    return rec


def fold(n, mode):
    """实测页数 -> 折算页码张数"""
    if mode == 'jy':                 # 全部双面：2 页折 1 页
        return math.ceil(n / 2)
    if mode == 'yb':                 # 封面单面 1 张 + 其余双面
        return 1 + math.ceil((n - 1) / 2)
    raise ValueError(f'未知折算模式: {mode}')


def main():
    ap = argparse.ArgumentParser(description='Word/WPS 文档真实页数统计 + 打印折算（WPS 引擎双证法）')
    ap.add_argument('paths', nargs='*', help='文件路径（可多个）')
    ap.add_argument('--dir', action='append', help='目录（可多次，取目录下 doc/docx/wps）')
    ap.add_argument('--out', default='page_count.json', help='结果 JSON 输出路径')
    ap.add_argument('--pdf-dir', default='_pdf_tmp', help='中间 PDF 输出目录')
    ap.add_argument('--fold', choices=['jy', 'yb'], help='按打印方式折算并打印页码')
    ap.add_argument('--mode', choices=['range', 'single'], default='range',
                    help='range=累计起止页码(默认,如 2-3)；single=单值页数(如 2，不累计)')
    args = ap.parse_args()

    files = collect(args.paths, args.dir)
    if not files:
        print('未找到任何文档'); sys.exit(1)
    os.makedirs(args.pdf_dir, exist_ok=True)
    print(f'待测文档: {len(files)} 份', flush=True)

    app = wc.Dispatch('kwps.Application')      # 坑位：必须 kwps.Application，wps.Application 无效
    try:
        app.Visible = False
    except Exception:
        pass
    try:
        app.DisplayAlerts = 0
    except Exception:
        pass

    res = []
    try:
        for i, p in enumerate(files, 1):
            rec = count_one(app, p, args.pdf_dir)
            res.append(rec)
            flag = 'OK  ' if rec['match'] else 'WARN'
            print(f'[{i:>3}/{len(files)}][{flag}] {rec["name"]}  COM={rec.get("pages_com")} PDF={rec.get("pages_pdf")}'
                  f' {rec.get("err_open","")}{rec.get("err_com","")}{rec.get("err_pdf","")}', flush=True)
    finally:
        try:
            app.Quit()
        except Exception:
            pass

    with open(args.out, 'w', encoding='utf-8') as f:
        json.dump(res, f, ensure_ascii=False, indent=1)
    bad = [r for r in res if not r['match']]
    print(f'\n已写出: {os.path.abspath(args.out)}')
    print(f'页数不一致/失败: {len(bad)} 份' + ('  <- 必须人工复查，不得直接采用' if bad else ''))

    if args.fold:
        print()
        print('=' * 78)
        if args.mode == 'single':
            print(f'按折算模式 [{args.fold}] 计算单值页数（每份独立，不累计）')
        else:
            print(f'按折算模式 [{args.fold}] 计算累计页码（1 张纸 = 1 个页码）')
        print('=' * 78)
        start = 1
        total = 0
        for i, r in enumerate(res, 1):
            n = r['pages']
            if n is None:
                print(f'  {i:>3} | {r["name"][:40]:40s} | 页数未定，跳过'); continue
            s = fold(n, args.fold)
            total += s
            if args.mode == 'single':
                label = str(s)
                print(f'  {i:>3} | {r["name"][:40]:40s} | 实测 {n:>3} 页 -> {s:>2} 页')
            else:
                end = start + s - 1
                label = f'{start}-{end}' if s > 1 else str(start)
                print(f'  {i:>3} | {r["name"][:40]:40s} | 实测 {n:>3} 页 -> {s:>2} 页 | 页码 {label}')
                start = end + 1
        if args.mode == 'single':
            print(f'  —— 合计折算 {total} 页（各份独立，未累计）')
        else:
            print(f'  —— 合计折算 {start - 1} 页')


if __name__ == '__main__':
    main()
