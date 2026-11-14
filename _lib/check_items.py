#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
check_items.py —— items.json 契约校验（原手册 CK-015 / 缺口①）
================================================================

版本：1.0.0（2026-10-17 建立）
归属：`AISkills/_lib/`（基础设施，非 skill）
治理依据：2026-10-17 用户裁定「执行」手册 v2.0 缺口① / §15 第 1 项 / §8 hook ③ before_render

定位
----
**关口前置**：在 `fill.py`/`fill_content.py` 写入 docx **之前**校验模型产出的 `items.json`。
原系统的致命结构缺陷是「模型写 items.json → fill 已写入 → verify 才发现」；
本脚本把校验搬到写入之前，不通过即**拒绝写入**，令模型重来。

四项判据（任一不过 → FAIL → 拒绝写入）
--------------------------------------
1. **结构**：`items` 为非空数组；每条含 `table` / `row` / `seq` / `content` / `measure`。
2. **时限**：`status=正常` 时，`content` 必须含「完成时限：{基准日+2}前」。
   基准日**由程序从 docx 表头读**（`base_date.py`），**不接受模型传参**（防同源造假）。
3. **字数**：`content` ≤ 90 字、`measure` ≤ 85 字（去空白计）。
4. **动作词**：`measure` 必须含隐患本体分类的具体动作词，禁「整改消除」类空泛套话
   （复用 `fill_content.check_measure_valid`；无 `kw` 字段时退化为「并集动作词至少命中一个」）。

用法
----
    python check_items.py --items items.json --docx 清单.docx [--date 2026-10-16] [--status 正常]
    # 退出码：0=PASS 可写入 / 1=FAIL 拒绝写入 / 2=用法错误
"""

import argparse
import json
import os
import re
import sys

__version__ = '1.0.0'

# 字数上限（用户 2026-08 口径）
MAX_CONTENT = 90
MAX_MEASURE = 85

_PROJ = os.environ.get('AISKILLS_ROOT') or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _load_base_date():
    try:
        import base_date as _b
        return _b
    except ImportError:
        _lib = os.path.join(_PROJ, '_lib')
        if _lib not in sys.path:
            sys.path.insert(0, _lib)
        import base_date as _b
        return _b


def _load_fill_content():
    """复用 fill_content 的分类表与 check_measure_valid（单一真源）。"""
    p = os.path.join(_PROJ, '隐患图片映射插入', 'scripts')
    if p not in sys.path:
        sys.path.insert(0, p)
    try:
        import fill_content as fc
        return fc
    except Exception:
        return None


_bd = _load_base_date()


def _nchars(s):
    """计字：去除所有空白后的字符数。"""
    return len(re.sub(r'\s+', '', s or ''))


def _all_action_words(fc):
    words = []
    if fc is None:
        return words
    for kws, _txt in getattr(fc, 'MEASURES', []):
        words.extend(kws)
    for spec in getattr(fc, 'SPECIFIC_MAP', []):
        words.extend(spec.get('kws', ()))
    return words


def validate(items_path, docx_path, explicit_date=None, status='正常'):
    """核心校验。返回 (ok, errors, warnings, base_date)。

    :raises BaseDateError: 基准日无法确定（由调用方决定是否 loud fail）
    """
    errors, warnings = [], []

    # ── 基准日：程序自己从 docx 表头读，绝不采信 items.json 里的日期 ──
    doc = None
    if docx_path and os.path.exists(docx_path):
        try:
            from docx import Document
            doc = Document(docx_path)
        except Exception:
            doc = None
    base = _bd.resolve_base_date(docx_path, doc=doc, explicit=explicit_date)
    want_dl = _bd.deadline_str(base)
    want_dl_cn = _bd.deadline(base).strftime('%Y年%-m月%-d日') if os.name != 'nt' \
        else f'{_bd.deadline(base).year}年{_bd.deadline(base).month}月{_bd.deadline(base).day}日'

    # ── 读取 items ──
    if not os.path.exists(items_path):
        return False, [f'items.json 不存在：{items_path}'], [], base
    with open(items_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    items = data.get('items', [])
    if not items:
        return False, ['items 为空数组（无可写入内容）'], [], base

    fc = _load_fill_content()
    all_actions = _all_action_words(fc)
    REQUIRED = ('table', 'row', 'seq', 'content', 'measure')

    for i, it in enumerate(items, 1):
        tag = it.get('id') or f'#{i}'
        # 1) 结构
        miss = [k for k in REQUIRED if k not in it]
        if miss:
            errors.append(f'[{tag}] 缺必填字段 {miss}')
            continue
        content = it.get('content') or ''
        measure = it.get('measure') or ''

        # 2) 时限（程序推算，不采信 items 内日期）
        if status == '正常':
            ok_dl, got = _bd.is_deadline_of(content, base)
            if not ok_dl:
                if '完成时限' not in content:
                    errors.append(f'[{tag}] content 缺「完成时限：{want_dl}前」')
                else:
                    errors.append(
                        f'[{tag}] 完成时限不符：实际 {got}，应为 基准日{base.isoformat()}+2 = {want_dl}')
            elif want_dl_cn in content and want_dl not in content:
                warnings.append(f'[{tag}] 时限用中文日期写法（{want_dl_cn}），建议统一 {want_dl}')
        else:
            if '立即整改' not in content:
                errors.append(f'[{tag}] status=停工 → content 应含「立即整改」')

        # 3) 字数
        n_c, n_m = _nchars(content), _nchars(measure)
        if n_c > MAX_CONTENT:
            errors.append(f'[{tag}] content {n_c} 字 > {MAX_CONTENT} 上限（宜拆两条而非堆格）')
        if n_m > MAX_MEASURE:
            errors.append(f'[{tag}] measure {n_m} 字 > {MAX_MEASURE} 上限')

        # 4) 动作词
        kw = it.get('kw') or it.get('subject') or ''
        if kw and fc is not None:
            ok_m, msg = fc.check_measure_valid(kw, measure)
            if not ok_m:
                errors.append(f'[{tag}] measure 不合格：{msg}')
        else:
            # 无 kw：退化为「并集动作词至少命中一个」
            if all_actions and not any(w in measure for w in all_actions):
                errors.append(
                    f'[{tag}] measure 未含任何具体动作词（疑为「整改消除」类套话）；'
                    f'示例动作词 {all_actions[:5]}')

    return (len(errors) == 0), errors, warnings, base


def main():
    ap = argparse.ArgumentParser(description='items.json 契约校验（CK-015）')
    ap.add_argument('--items', '-i', required=True, help='items.json 路径')
    ap.add_argument('--docx', '-d', required=True, help='清单 docx 路径（读表头基准日）')
    ap.add_argument('--date', default=None, help='显式基准日（一般不传，交由 docx 表头）')
    ap.add_argument('--status', default='正常', choices=['正常', '停工'])
    ap.add_argument('--json', action='store_true', help='输出 JSON 结果')
    a = ap.parse_args()

    try:
        ok, errors, warns, base = validate(a.items, a.docx, a.date, a.status)
    except _bd.BaseDateError as e:
        print(f'[check_items] FAIL: {e}', file=sys.stderr)
        return 2

    if a.json:
        print(json.dumps({'ok': ok, 'base_date': base.isoformat(),
                          'errors': errors, 'warnings': warns},
                         ensure_ascii=False, indent=2))
    else:
        print(f'[check_items] 基准日={base.isoformat()} 期望时限={_bd.deadline_str(base)}前 '
              f'status={a.status}')
        for w in warns:
            print(f'  [WARN] {w}')
        for e in errors:
            print(f'  [FAIL] {e}')
        print(f'[check_items] 结论：{"PASS 允许写入" if ok else "FAIL 拒绝写入（令模型重来）"}'
              f'（FAIL={len(errors)} WARN={len(warns)}）')
    return 0 if ok else 1


if __name__ == '__main__':
    sys.exit(main())
