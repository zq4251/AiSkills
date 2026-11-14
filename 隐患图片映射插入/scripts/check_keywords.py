#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
隐患图片映射插入 · 词表二次核对脚本

检查四张词表（penalty / quality_strong / quality_weak / safety）：
  1. 表内无重复词
  2. 跨表无完全重复词
  3. 跨表无「子串包含」混杂（如 safety 的"堆放" 与 quality 的"堆放不齐"）
     —— 防 kw 同时命中多表导致判定冲突
  4. 强拦截 ∩ safety = 空；penalty ∩ safety = 空；penalty ∩ 强拦截 = 空
     （penalty 为最高优先级：一旦与放行表重叠，安全帽/安全带会被静默放回清单）
  5. 空词 / 空白词剔除
输出核对报告；发现混杂词直接报错（exit 1）。

用法：
    python check_keywords.py [--dir keywords目录]
"""
import argparse
import os
import sys

KEYWORD_FILES = ['penalty.txt', 'quality_strong.txt', 'quality_weak.txt', 'safety.txt']


def load_words(path):
    words = []
    with open(path, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith('#'):
                continue
            words.append(line)
    return words


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dir', default=None, help='词表目录（默认 skill 的 keywords/）')
    args = ap.parse_args()

    kw_dir = args.dir or os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'keywords')
    kw_dir = os.path.abspath(kw_dir)

    tables = {}
    for fn in KEYWORD_FILES:
        path = os.path.join(kw_dir, fn)
        if not os.path.exists(path):
            print(f'[check_keywords] ❌ 缺少词表文件: {fn}')
            sys.exit(1)
        tables[fn] = load_words(path)

    problems = []

    # 1. 表内重复
    for fn, words in tables.items():
        seen = {}
        for w in words:
            seen[w] = seen.get(w, 0) + 1
        dup = [w for w, c in seen.items() if c > 1]
        if dup:
            problems.append(f'[{fn}] 表内重复词: {dup}')

    # 2. 跨表完全重复
    all_pairs = [(fn, w) for fn in KEYWORD_FILES for w in tables[fn]]
    for i in range(len(all_pairs)):
        for j in range(i + 1, len(all_pairs)):
            fn1, w1 = all_pairs[i]
            fn2, w2 = all_pairs[j]
            if w1 == w2:
                problems.append(f'跨表重复: {w1} 同时出现在 {fn1} 和 {fn2}')

    # 3. 跨表子串包含（方向敏感：短词是长词的子串才算混杂）
    def sub_contains(a, b):
        return a in b and a != b

    for i in range(len(all_pairs)):
        for j in range(i + 1, len(all_pairs)):
            fn1, w1 = all_pairs[i]
            fn2, w2 = all_pairs[j]
            if fn1 == fn2:
                continue
            if sub_contains(w1, w2):
                problems.append(f'跨表子串混杂: {fn1} 的 "{w1}" 是 {fn2} 的 "{w2}" 的子串')
            elif sub_contains(w2, w1):
                problems.append(f'跨表子串混杂: {fn2} 的 "{w2}" 是 {fn1} 的 "{w1}" 的子串')

    # 4. 强拦截 ∩ safety = 空；penalty 与放行/拦截表均须无交集
    strong = set(tables['quality_strong.txt'])
    safety = set(tables['safety.txt'])
    penalty = set(tables['penalty.txt'])
    overlap = strong & safety
    if overlap:
        problems.append(f'强拦截 ∩ 安全表 非空: {sorted(overlap)}')
    ov_pen_safe = penalty & safety
    if ov_pen_safe:
        problems.append(f'直接处罚表 ∩ 安全表 非空（会静默放回清单）: {sorted(ov_pen_safe)}')
    ov_pen_strong = penalty & strong
    if ov_pen_strong:
        problems.append(f'直接处罚表 ∩ 强拦截表 非空（判定冲突）: {sorted(ov_pen_strong)}')
    if not penalty:
        problems.append('penalty.txt 未读到任何词（直接处罚拦截将完全失效）')

    # 5. 空/空白词
    for fn, words in tables.items():
        for w in words:
            if not w.strip():
                problems.append(f'[{fn}] 空白词: {w!r}')

    # 报告
    print('=== 词表核对报告 ===')
    for fn in KEYWORD_FILES:
        print(f'  {fn}: {len(tables[fn])} 词')
    print()
    if problems:
        print(f'❌ 发现 {len(problems)} 处问题：')
        for p in problems:
            print(f'  - {p}')
        sys.exit(1)
    else:
        print('✅ 全部通过：无重复、无跨表混杂、直接处罚表与放行/拦截表均无交集')
        # 打印各表内容供人工复核
        for fn in KEYWORD_FILES:
            print(f'\n[{fn}]')
            for w in tables[fn]:
                print(f'  {w}')
        sys.exit(0)


if __name__ == '__main__':
    main()
