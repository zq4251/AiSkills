#!/usr/bin/env python3
"""
invoice_print_layout.py — 发票A4打印排版脚本
将指定目录下的发票PDF排版为A4打印版（每页2张），支持按子目录拆分。

用法：
  python invoice_print_layout.py --src <源目录> [--exclude 关键词] [--no-split] [--out-suffix 后缀]

参数：
  --src          源目录路径（必填）
  --exclude      排除关键词，可多次指定（如 --exclude 电费 --exclude 测试）
  --no-split     不按子目录拆分，全部合并成一个PDF
  --out-suffix   输出文件名后缀，默认"发票打印版"
"""

import os
import re
import sys
import argparse
from datetime import datetime
from pypdf import PdfReader, PdfWriter, PageObject


def parse_args():
    parser = argparse.ArgumentParser(description='发票A4打印排版')
    parser.add_argument('--src', required=True, help='源目录路径')
    parser.add_argument('--exclude', action='append', default=[], help='排除关键词（可多次指定）')
    parser.add_argument('--no-split', action='store_true', help='不按子目录拆分')
    parser.add_argument('--out-suffix', default='发票打印版', help='输出文件名后缀')
    parser.add_argument('--out-dir', default=None, help='输出目录（默认写入源目录）')
    parser.add_argument('--sort-by-time', action='store_true', help='按发票时间排序（PDF创建时间）')
    return parser.parse_args()


def extract_pdf_time(fp):
    """
    从PDF元数据中提取创建时间，返回 naive datetime 对象（统一不带时区）。
    优先级：PDF CreationDate > 文件修改时间。
    解析失败或无法提取时返回文件修改时间作为保底。
    """
    # 1. 尝试从PDF元数据提取 CreationDate
    try:
        reader = PdfReader(fp)
        if reader.metadata and reader.metadata.creation_date:
            cd = reader.metadata.creation_date
            # pypdf 返回的 creation_date 可能是 datetime 或 str
            if isinstance(cd, datetime):
                # 去掉时区信息，统一为 naive datetime，避免比较时报错
                if cd.tzinfo is not None:
                    cd = cd.replace(tzinfo=None)
                return cd
            # 尝试解析字符串格式 D:20240123123456+08'00'
            if isinstance(cd, str):
                m = re.match(
                    r"D:(\d{4})(\d{2})(\d{2})(\d{2})?(\d{2})?(\d{2})?",
                    cd
                )
                if m:
                    yr, mo, dy = int(m.group(1)), int(m.group(2)), int(m.group(3))
                    hh = int(m.group(4) or '0')
                    mm = int(m.group(5) or '0')
                    ss = int(m.group(6) or '0')
                    return datetime(yr, mo, dy, hh, mm, ss)
    except Exception:
        pass

    # 2. 保底：用文件修改时间（naive datetime）
    try:
        return datetime.fromtimestamp(os.path.getmtime(fp))
    except Exception:
        # 最保底：返回一个很早的时间，让它在排序中靠前
        return datetime(1970, 1, 1)


def collect_files(src_dir, exclude_keywords):
    """扫描源目录，收集所有PDF文件，排除关键词匹配的文件和已生成的打印版"""
    all_files = []
    for root, _, files in os.walk(src_dir):
        for f in sorted(files):
            if not f.lower().endswith('.pdf'):
                continue
            # 排除已生成的打印版输出（文件名以"发票打印版"或含"打印版_"为准，避免误伤含"打印纸"等品名的发票）
            if f.startswith('发票打印版') or '打印版' in f:
                continue
            # 排除含关键词的文件
            if any(kw in f for kw in exclude_keywords):
                continue
            all_files.append(os.path.join(root, f))
    return all_files


def group_by_subdir(files, src_dir):
    """按PDF所在的最内层子目录（叶子目录）分组，返回 {相对目录路径: [文件路径列表]}"""
    groups = {}
    for fp in files:
        rel = os.path.relpath(fp, src_dir)
        parent = os.path.dirname(rel)  # 文件所在的直接父目录
        key = parent if parent else ''
        if key not in groups:
            groups[key] = []
        groups[key].append(fp)
    return groups


def layout_invoices(file_list, output_path):
    """将发票PDF列表排版为A4打印版（每页2张），保存到output_path"""
    if not file_list:
        print(f'  ⚠ 无文件，跳过：{os.path.basename(output_path)}')
        return

    A4_W = 595.2
    A4_H = 841.8
    MARGIN = 5 * 72.0 / 25.4  # 5mm in points
    half_h = (A4_H - 2 * MARGIN) / 2

    writer = PdfWriter()
    total_pg = (len(file_list) + 1) // 2

    for pg in range(total_pg):
        page = PageObject.create_blank_page(width=A4_W, height=A4_H)

        # 上半页
        idx = pg * 2
        if idx < len(file_list):
            _place_invoice(page, file_list[idx], MARGIN, A4_H/2 + MARGIN, A4_W - 2*MARGIN, half_h)

        # 下半页
        idx = pg * 2 + 1
        if idx < len(file_list):
            _place_invoice(page, file_list[idx], MARGIN, MARGIN, A4_W - 2*MARGIN, half_h)

        writer.add_page(page)

    # 用临时文件写入，然后替换，避免文件占用
    tmp = output_path + '.tmp'
    with open(tmp, 'wb') as f:
        writer.write(f)
    os.replace(tmp, output_path)
    print(f'  ✓ {os.path.basename(output_path)}  ({total_pg} 页A4，{len(file_list)} 张发票，节省 {len(file_list)-total_pg} 张)')


def _place_invoice(page, fp, x0, y0, max_w, max_h):
    """将单张发票缩放到(max_w, max_h)区域内，居中贴到page的(x0, y0)位置"""
    src = PdfReader(fp).pages[0]
    sw = float(src.mediabox.width)
    sh = float(src.mediabox.height)
    sc = min(max_w / sw, max_h / sh) * 0.97
    tw = sw * sc
    th = sh * sc
    tx = x0 + (max_w - tw) / 2
    ty = y0 + (max_h - th) / 2
    ctm = (sc, 0, 0, sc, tx, ty)
    page.merge_transformed_page(src, ctm)


def main():
    # 修复 Windows GBK 控制台下的 Unicode 编码错误
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8')
        except Exception:
            pass

    args = parse_args()
    src_dir = os.path.abspath(args.src)
    exclude = args.exclude or []

    print('=' * 60)
    print(f'源目录：{src_dir}')
    if exclude:
        print(f'排除关键词：{", ".join(exclude)}')
    if args.sort_by_time:
        print('排序方式：按发票时间（PDF创建时间）')
    else:
        print('排序方式：按文件名（默认）')
    print('=' * 60)

    # 收集文件
    all_files = collect_files(src_dir, exclude)
    print(f'共扫描到 {len(all_files)} 张发票PDF')

    if not all_files:
        print('无符合条件的PDF文件，退出。')
        return

    # 分组
    if args.no_split:
        groups = {'': all_files}
        print('拆分方式：全部合并成一个PDF')
        # 不拆分时，直接对全量文件按时间排序
        if args.sort_by_time:
            print('  按时间排序（PDF创建时间）...')
            groups[''] = sorted(groups[''], key=lambda fp: extract_pdf_time(fp))
    else:
        groups = group_by_subdir(all_files, src_dir)
        print(f'拆分方式：按子目录拆分（共 {len(groups)} 组）')
        # 按子目录拆分时，对每个子目录内的文件分别按时间排序
        if args.sort_by_time:
            for key in groups:
                print(f'  排序：{key or "根目录"}')
                groups[key] = sorted(groups[key], key=lambda fp: extract_pdf_time(fp))

    # 逐组排版输出
    out_base = os.path.abspath(args.out_dir) if args.out_dir else src_dir
    if args.out_dir:
        os.makedirs(out_base, exist_ok=True)
    for key, files in groups.items():
        if args.no_split:
            out_name = f'{args.out_suffix}_全部.pdf'
            out_path = os.path.join(out_base, out_name)
        else:
            if key:
                # 用叶子目录名命名，输出到叶子目录下
                leaf = os.path.basename(key)
                out_name = f'{args.out_suffix}_{leaf}.pdf'
                out_path = os.path.join(out_base, key, out_name) if args.out_dir else os.path.join(src_dir, key, out_name)
            else:
                # 根目录文件：用源目录名命名
                parent = os.path.basename(src_dir)
                out_name = f'{args.out_suffix}_{parent}.pdf'
                out_path = os.path.join(out_base, out_name)
        label = key if key else '根目录'
        print(f'\n▶ {label}：{len(files)} 张')
        layout_invoices(files, out_path)

    print('\n' + '=' * 60)
    print('完成！请使用Adobe/浏览器打开PDF预览，打印时选「实际大小」。')
    print('=' * 60)


if __name__ == '__main__':
    main()
