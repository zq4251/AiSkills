#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
kb_add_aliases.py —— 隐患知识库「触发关键词（别名）」增量补录
=============================================================

版本：1.0.0（2026-10-17 建立，v2.0 分支）
归属：`_lib/`（治理工具，非 skill）
治理依据：手册 v2.1 §14 遗留未知 第 2 项；模型职责 2「知识库维护：归并同义条目、补别名」

为什么要有这个工具
------------------
手工改 CSV 有三个坑：① BOM（utf-8-sig）写丢导致 Excel 乱码；② 逗号在引号内的转义；
③ 重复补词无人发现。本工具统一处理这三件事，并强制**写前备份 + 写后回读校验**。

用法
----
    python kb_add_aliases.py --seq 20 --add "插排,多孔插排" --seq 22 --add "光线不足"
    python kb_add_aliases.py --seq 20 --add "插排" --dry-run     # 只看不写

写后校验：回读该行关键词集合，必须等于「旧集合 ∪ 新增集合」，否则报错退出（2）。
退出码：0 = 成功（或 dry-run）/ 2 = 参数或校验失败
"""

import argparse
import csv
import datetime
import os
import shutil
import sys

__version__ = '1.0.0'
KB_DEFAULT = r"D:\项目\黄石二中\监理日志\隐患库\隐患知识库_v3.0.csv"

COL_SEQ = '序号'
COL_KW = '触发关键词'


def load_rows(path):
    with open(path, encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        fields = reader.fieldnames
        rows = list(reader)
    if not fields or COL_KW not in fields or COL_SEQ not in fields:
        raise SystemExit(f'[kb] 表头不合预期：{fields}（需含「{COL_SEQ}」「{COL_KW}」）')
    return fields, rows


def split_kw(s):
    return [k.strip() for k in (s or '').split(',') if k.strip()]


def main():
    ap = argparse.ArgumentParser(description='知识库别名增量补录（写前备份 + 写后回读校验）')
    ap.add_argument('--kb', default=KB_DEFAULT)
    ap.add_argument('--seq', type=int, action='append', default=[], help='目标行序号（可多次）')
    ap.add_argument('--add', action='append', default=[], help='新增关键词，逗号分隔（与 --seq 依序配对）')
    ap.add_argument('--dry-run', action='store_true')
    a = ap.parse_args()

    if not a.seq or len(a.seq) != len(a.add):
        print('[kb] --seq 与 --add 必须成对且数量一致', file=sys.stderr)
        return 2
    if not os.path.exists(a.kb):
        print(f'[kb] 知识库不存在：{a.kb}', file=sys.stderr)
        return 2

    fields, rows = load_rows(a.kb)
    idx = {r[COL_SEQ].strip(): r for r in rows}

    changes = []
    for seq, adds in zip(a.seq, a.add):
        row = idx.get(str(seq))
        if row is None:
            print(f'[kb] 找不到序号 {seq}', file=sys.stderr)
            return 2
        old = split_kw(row[COL_KW])
        new = [k.strip() for k in adds.split(',') if k.strip()]
        bad = [k for k in new if len(k) < 2]
        if bad:
            print(f'[kb] 序号 {seq}：关键词 <2 字被拒 {bad}（load_kb 会过滤，补了也无效）', file=sys.stderr)
            return 2
        merged = old + [k for k in new if k not in old]
        dup = [k for k in new if k in old]
        changes.append({'seq': int(seq), 'row': row, 'old': old, 'new': new,
                        'merged': merged, 'dup': dup,
                        'cat': row.get('隐患大类', '')})

    print(f'[kb] 知识库：{os.path.basename(a.kb)}（{len(rows)} 行）')
    for c in changes:
        print(f'  序号 {c["seq"]}（{c["cat"]}）：{len(c["old"])} → {len(c["merged"])} 个关键词'
              + (f'；已存在跳过 {c["dup"]}' if c['dup'] else ''))
        print(f'      新增：{[k for k in c["new"] if k not in c["old"]]}')

    if a.dry_run:
        print('[kb] dry-run，未写盘')
        return 0

    # 备份
    stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    bak = a.kb.replace('.csv', f'_备份_{stamp}.csv')
    shutil.copy2(a.kb, bak)
    print(f'[kb] 已备份：{os.path.basename(bak)}')

    for c in changes:
        c['row'][COL_KW] = ','.join(c['merged'])

    tmp = a.kb + '.tmp'
    with open(tmp, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)
    os.replace(tmp, a.kb)

    # 写后回读校验
    _, rows2 = load_rows(a.kb)
    idx2 = {r[COL_SEQ].strip(): r for r in rows2}
    for c in changes:
        got = set(split_kw(idx2[str(c['seq'])][COL_KW]))
        want = set(c['merged'])
        if got != want:
            print(f'[kb] 写后校验失败：序号 {c["seq"]} 缺失 {want - got}', file=sys.stderr)
            print(f'[kb] 备份在 {bak}，可用 backup 还原', file=sys.stderr)
            return 2

    total = sum(len(split_kw(r[COL_KW])) for r in rows2)
    print(f'[kb] 写入完成，回读校验通过；全库关键词 {total} 个')
    return 0


if __name__ == '__main__':
    sys.exit(main())
