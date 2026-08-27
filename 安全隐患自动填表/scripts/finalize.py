#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患自动填表 · 收口脚本（v1.2.1 命名约定）

把中转目录（.process/<时间戳>/）内的最终 docx 收口回源目录：
  - 交付件按版本号递增命名：源文件名_V1.docx / _V2.docx / _V3.docx ...
    每次执行自动扫描源目录已有 _V{n} 取最大 n+1，保证 V1/V2/V3… 不重号；
  - 备份落源文件同级 `.process/`，命名 源文件名_备份_收口前.docx（覆盖式），
    内容为本次执行前源档输入状态（含用户手动编辑），作还原锚点；
    （与"过程文件一律进 .process/"总纪律一致，根目录不再残留备份）
  - --clean 收口成功后清空中转目录（仅中间产物），源档不在此目录内，删除安全。

用法：
  python finalize.py --src 源.docx --workdir 源目录/.process/<时间戳> [--clean]
"""

import argparse
import glob
import os
import re
import shutil
import sys


def find_final_docx(workdir):
    """取 workdir 内最新且非备份的 docx 作为最终交付源。"""
    cands = []
    for p in glob.glob(os.path.join(workdir, '*.docx')):
        base = os.path.basename(p)
        if '_备份' in base:
            continue
        cands.append(p)
    if not cands:
        return None
    return max(cands, key=os.path.getmtime)


def next_version(src, srcdir):
    """扫描源目录已有 源文件名_V{n}.docx，返回下一个版本号（最小 1）。"""
    base = re.sub(r'\.docx$', '', os.path.basename(src))
    maxv = 0
    pat = re.compile(re.escape(base) + r'_V(\d+)\.docx$')
    for f in glob.glob(os.path.join(srcdir, f'{base}_V*.docx')):
        m = pat.search(f)
        if m:
            maxv = max(maxv, int(m.group(1)))
    return maxv + 1


def main():
    ap = argparse.ArgumentParser(description='收口：.process 最终 docx → 源目录 _V{n} + .process 内 _备份_收口前')
    ap.add_argument('--src', required=True, help='源 docx 路径（用于基名/版本扫描/备份源）')
    ap.add_argument('--workdir', required=True, help='中转目录 .process/<时间戳>/')
    ap.add_argument('--clean', action='store_true',
                    help='收口成功后清空中转目录（仅中间产物，源档不在此）')
    ap.add_argument('--suffix', default=None,
                    help='交付件后缀（如 处理后），输出 源文件名_<后缀>.docx，替代默认 _V{n} 版本号命名')
    args = ap.parse_args()

    src = os.path.abspath(args.src)
    workdir = os.path.abspath(args.workdir)

    if not os.path.isfile(src):
        print(f'[finalize] 源档不存在: {src}')
        sys.exit(1)
    if not os.path.isdir(workdir):
        print(f'[finalize] 中转目录不存在: {workdir}')
        sys.exit(1)

    # 1. 确定最终 docx
    final = find_final_docx(workdir)
    if not final:
        print(f'[finalize] 中转目录内无可收口的 docx（排除备份），退出')
        sys.exit(1)

    # 2. 命名：版本号递增 或 自定义后缀
    base = re.sub(r'\.docx$', '', os.path.basename(src))   # 安全隐患巡查整改销项清单08.03
    srcdir = os.path.dirname(src)
    if args.suffix:
        dst = os.path.join(srcdir, f'{base}_{args.suffix}.docx')
    else:
        v = next_version(src, srcdir)
        dst = os.path.join(srcdir, f'{base}_V{v}.docx')

    # 3. 单份备份（本次执行前源档输入状态），落 .process/，覆盖式
    process_dir = os.path.join(srcdir, '.process')
    os.makedirs(process_dir, exist_ok=True)
    bak = os.path.join(process_dir, f'{base}_备份_收口前.docx')
    shutil.copy2(src, bak)
    print(f'[finalize] 已备份源档输入态(进 .process): {bak}')

    # 4. 收口交付件
    shutil.copy2(final, dst)
    ver_tag = f'版本 V{v}' if not args.suffix else f'后缀 {args.suffix}'
    print(f'[finalize] 已收口: {dst}  ({ver_tag})')
    print(f'[finalize]   来源: {final}')

    # 5. 可选清空中转
    if args.clean:
        shutil.rmtree(workdir, ignore_errors=True)
        print(f'[finalize] 已清空中转目录: {workdir}')

    sys.exit(0)


if __name__ == '__main__':
    main()
