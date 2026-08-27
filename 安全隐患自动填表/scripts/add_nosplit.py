#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患自动填表 · 仅加防跨页属性（不改文本/图片）
遍历所有表格：每行加 w:cantSplit（禁止行跨页断行），首行加 w:tblHeader（标题行重复）。
对内容零侵入，仅改行属性。自动备份；文件被占用则另存不覆盖。
"""
import argparse
import datetime
import os
import shutil
import sys
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def add_no_split(doc):
    """返回处理的行数。"""
    n = 0
    for table in doc.tables:
        for ri, row in enumerate(table.rows):
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn('w:cantSplit')) is None:
                trPr.append(OxmlElement('w:cantSplit'))
            if ri == 0 and trPr.find(qn('w:tblHeader')) is None:
                hdr = OxmlElement('w:tblHeader')
                hdr.set(qn('w:val'), 'true')
                trPr.append(hdr)
            n += 1
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--out', '-o', default=None, help='输出 docx 路径（默认覆盖原文件）')
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    doc = Document(src)
    n = add_no_split(doc)

    now_str = datetime.datetime.now().strftime('%Y%m%d-%H%M')
    backup_path = src.replace('.docx', f'_备份_{now_str}.docx')
    try:
        shutil.copy2(src, backup_path)
        print(f'[nosplit] 已备份: {backup_path}')
    except Exception as e:
        print(f'[nosplit] 备份失败: {e}')

    out = args.out
    if not out:
        try:
            doc.save(src)
            out = src
            print(f'[nosplit] 已保存: {out}')
        except PermissionError:
            out = src.replace('.docx', '_已加防跨页.docx')
            doc.save(out)
            print(f'[nosplit] 原文件被占用，已另存为: {out}')
    else:
        doc.save(out)
        print(f'[nosplit] 已保存: {out}')

    print(f'[nosplit] 已对 {n} 行设置 cantSplit + 首行 tblHeader')
    print(f'[nosplit] OUTPUT_DOCX={out}')


if __name__ == '__main__':
    main()
