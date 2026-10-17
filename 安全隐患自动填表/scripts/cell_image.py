#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患自动填表 · 表格图片提取工具（**不含 OCR / 不读图**）

只做一件事：把指定 docx 表格行的 col3 隐患图片 blob 取出来存成文件，
供**人工**查看后补写隐患描述。

⚠ 2026-10-09：原 `ocr_image.py` 的腾讯云 OCR 分支已删除。
禁读图唯一真源 = `监理日志日常流水线/§0启动契约.md` 判例表 C-23。
本模块只碰图片**字节**，不解析图片**内容**。

用法：
    python cell_image.py DOCX --table T --row R [--out-dir DIR]

输出 JSON：
{"img_path": ".../hazard_xxxx.jpg", "content_type": "image/jpeg"}
"""
import argparse
import json
import os
import sys
import tempfile
from docx import Document
from docx.oxml.ns import qn


def extract_cell_image(doc, table_or_idx, row_idx, col_idx=3):
    """返回 (image_blob, content_type) 或 None。

    支持传 Table 对象（推荐，避免封面表占位导致索引错位）或表索引 int。
    """
    if isinstance(table_or_idx, int):
        if table_or_idx >= len(doc.tables):
            return None
        table = doc.tables[table_or_idx]
    else:
        table = table_or_idx
    if table is None or row_idx >= len(table.rows):
        return None
    cell = table.rows[row_idx].cells[col_idx]
    drawings = cell._tc.findall('.//' + qn('w:drawing'))
    if not drawings:
        return None
    blips = cell._tc.findall('.//' + qn('a:blip'))
    for blip in blips:
        embed = blip.get(qn('r:embed'))
        if embed and embed in doc.part.rels:
            img_part = doc.part.rels[embed].target_part
            return img_part.blob, img_part.content_type
    return None


def save_image(blob, content_type, out_dir=None):
    """保存图片并返回绝对路径。"""
    ext_map = {
        'image/jpeg': 'jpg',
        'image/jpg': 'jpg',
        'image/png': 'png',
        'image/gif': 'gif',
        'image/bmp': 'bmp',
        'image/webp': 'webp',
        'image/tiff': 'tiff',
    }
    ext = ext_map.get(content_type, 'bin')
    if out_dir is None:
        out_dir = tempfile.gettempdir()
    os.makedirs(out_dir, exist_ok=True)
    name = f"hazard_{os.urandom(4).hex()}.{ext}"
    path = os.path.join(out_dir, name)
    with open(path, 'wb') as f:
        f.write(blob)
    return os.path.abspath(path)


def main():
    ap = argparse.ArgumentParser(description='提取 docx 表格行隐患图片（不含 OCR）')
    ap.add_argument('docx', help='源 docx 路径')
    ap.add_argument('--table', '-t', type=int, required=True, help='表格索引（从0开始）')
    ap.add_argument('--row', '-r', type=int, required=True, help='数据行索引（从0开始，表头为0）')
    ap.add_argument('--col', '-c', type=int, default=3, help='图片所在列，默认3=隐患图片')
    ap.add_argument('--out-dir', default=None, help='图片保存目录，默认系统临时目录')
    args = ap.parse_args()

    doc = Document(args.docx)
    res = extract_cell_image(doc, args.table, args.row, args.col)
    if res is None:
        print(json.dumps({'img_path': '', 'content_type': '',
                          'error': 'col3 无隐患图片或无法提取'}, ensure_ascii=False, indent=2))
        sys.exit(1)

    blob, content_type = res
    img_path = save_image(blob, content_type, args.out_dir)
    print(json.dumps({'img_path': img_path, 'content_type': content_type},
                     ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
