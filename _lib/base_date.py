#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
base_date.py —— 「基准日（巡检日）」的唯一权威实现
=================================================

版本：1.0.0（2026-10-17 建立）
归属：`AISkills/_lib/`（基础设施库，非 skill，勿当 skill 调用）
治理依据：2026-10-17 用户裁定「执行」手册 v2.0 缺口② / 手册 §17.5 第 1 项
唯一真源声明：本文件是「基准日」概念的**唯一权威实现**；
             其余模块内联的基准日解析一律视为**已废弃**（见 INDEX.yaml > concepts.基准日）。

规则（唯一口径，不得增删）
--------------------------
    显式参数(--date) > 文档表头日期 > 文件名日期 > 报错退出

- 「文档表头日期」= docx 正文任意段落中的 `YYYY年M月D日`，或块标题 `日期：YYYY年M月D日`
  （与 `sync_cover.py` 的历史口径一致）。
- 「文件名日期」= 文件名中的 `MM.DD` 或 `YYYY年M月D日`；`MM.DD` 按 `PROJECT_YEAR` 补年，
  并做「未来日期判定」（月日 > 今天 则取上一年），避免跨年错年。
- **禁止静默回退今天**：三级都取不到 → 抛 `BaseDateError`，由调用方 loud fail。
  如确需「回退今天」的旧行为，调用方必须显式传 `allow_today=True`（会打印告警）。
- 「完成时限」= 基准日 + 2 天（`deadline()`），永不跳节假日（用户 2026-08 口径）。

用法
----
    from base_date import resolve_base_date, deadline, BaseDateError
    d = resolve_base_date(docx_path, doc=doc, explicit=args.date)   # 取不到即抛
    dl = deadline(d)                                                 # 基准日 + 2
"""

import datetime
import os
import re
import sys

__version__ = "1.0.0"

# 项目年份兜底（黄石二中新校区一期，全部文件均属 2026 年；
# 仅用于 `MM.DD` 无年份时的补年，不参与其他判断）
PROJECT_YEAR = 2026

# 完成时限偏移（天）。用户口径：巡检日 + 2，永不跳节假日。
DEADLINE_DAYS = 2

# 表头日期：`2026年8月6日`
_HEADER_RE = re.compile(r'(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日')
# 通用日期：YYYY-MM-DD / YYYY.M.D / YYYY年M月D日 / YYYY/M/D
_ANY_RE = re.compile(r'(\d{4})\s*[年.\-/]\s*(\d{1,2})\s*[月.\-/]?\s*(\d{1,2})')
# 短日期：MM.DD / M月D日
_SHORT_RE = re.compile(r'(\d{1,2})\s*[.月]\s*(\d{1,2})')


class BaseDateError(RuntimeError):
    """基准日无法确定：三级来源全部落空（禁止静默回退今天）。"""


def _mkdate(y, m, d):
    try:
        return datetime.date(int(y), int(m), int(d))
    except (ValueError, TypeError):
        return None


def parse_any(s):
    """解析任意写法日期 → date；失败返回 None。
    支持：2026-08-16 / 2026.08.16 / 2026年8月16日 / 2026/8/16 / 08.16(补年)。
    """
    s = (s or '').strip()
    if not s:
        return None
    m = _ANY_RE.search(s)
    if m:
        return _mkdate(m.group(1), m.group(2), m.group(3))
    m = _SHORT_RE.search(s)
    if m:
        mon, day = int(m.group(1)), int(m.group(2))
        if not (1 <= mon <= 12 and 1 <= day <= 31):
            return None
        year = PROJECT_YEAR
        today = datetime.date.today()
        # 未来日期判定：月日晚于今天 → 视作上一年（跨年场景）
        if (mon, day) > (today.month, today.day) and year == today.year:
            year -= 1
        return _mkdate(year, mon, day)
    return None


def date_from_document(doc):
    """从文档正文段落取表头/块标题日期；取不到返回 None。"""
    if doc is None:
        return None
    try:
        paragraphs = doc.paragraphs
    except Exception:
        return None
    for p in paragraphs:
        m = _HEADER_RE.search(getattr(p, 'text', '') or '')
        if m:
            d = _mkdate(m.group(1), m.group(2), m.group(3))
            if d:
                return d
    return None


def date_from_filename(path):
    """从文件名取日期（优先带年，其次 MM.DD 补年）；取不到返回 None。"""
    if not path:
        return None
    return parse_any(os.path.basename(path))


def resolve_base_date(docx_path=None, doc=None, explicit=None,
                      allow_today=False, on_missing='raise'):
    """基准日唯一入口。

    优先级：explicit(--date) > 文档表头日期 > 文件名日期 > 报错退出。

    :param docx_path: 清单 docx 路径（用于文件名回退）
    :param doc: python-docx `Document` 对象（用于表头回退；可为 None）
    :param explicit: CLI `--date` 原始字符串（可为 None）
    :param allow_today: 显式允许回退今天（会打告警；默认 False = 禁止静默回退）
    :param on_missing: 'raise'（默认抛 BaseDateError）| 'today'（等价 allow_today=True）
    :raises BaseDateError: 三级来源全部落空且未显式允许回退
    """
    # 1) 显式参数（CLI --date）—— 唯一合法的外部覆盖
    if explicit:
        d = parse_any(explicit)
        if d:
            return d
        # 显式传了但解析失败 → 视为错误，不回退（避免"传错了却静默取别的日期"）
        raise BaseDateError(f'--date 无法解析为日期：{explicit!r}')

    # 2) 文档表头 / 块标题日期
    d = date_from_document(doc)
    if d:
        return d

    # 3) 文件名日期
    d = date_from_filename(docx_path)
    if d:
        return d

    # 4) 兜底：默认报错；仅当显式允许时才回退今天（并告警）
    if allow_today or on_missing == 'today':
        today = datetime.date.today()
        print(f'[base_date] ⚠ 基准日三源皆缺（表头/文件名均无日期），'
              f'按显式授权回退今天 {today.isoformat()}（非静默降级）', file=sys.stderr)
        return today

    raise BaseDateError(
        '基准日无法确定（禁止静默回退今天）。三级来源均为空：'
        f'--date 未传；文档表头无「YYYY年M月D日」；文件名无日期。'
        f' 当前文件：{docx_path!r}。'
        ' 处置：① 确认清单文件名含 MM.DD；或 ② 显式传 --date；'
        ' 或 ③ 确认底稿表头日期已写入。')


def deadline(base_date, days=DEADLINE_DAYS):
    """完成时限 = 基准日 + days（默认 +2）。永不跳节假日。"""
    return base_date + datetime.timedelta(days=days)


def deadline_str(base_date, days=DEADLINE_DAYS, fmt='%Y.%m.%d'):
    """完成时限文本（默认 `YYYY.MM.DD`，与清单正文写法一致）。"""
    return deadline(base_date, days).strftime(fmt)


def is_deadline_of(content, base_date, days=DEADLINE_DAYS):
    """判断 content 中的完成时限是否等于 基准日+days。返回 (bool, 实际日期文本|None)。"""
    if not content:
        return False, None
    m = re.search(r'完成时限[:：]?\s*(\d{4}\s*[.\-/]\s*\d{1,2}\s*[.\-/]\s*\d{1,2})', content)
    if not m:
        return False, None
    got = re.sub(r'\s+', '', m.group(1)).replace('-', '.').replace('/', '.')
    want = deadline_str(base_date, days)
    return got == want, got


if __name__ == '__main__':
    # 自检 / 演示：python base_date.py [docx] [--date X]
    import argparse
    ap = argparse.ArgumentParser(description='基准日唯一实现 · 自检')
    ap.add_argument('docx', nargs='?', help='清单 docx（可选）')
    ap.add_argument('--date', default=None, help='显式基准日')
    a = ap.parse_args()

    doc = None
    if a.docx and os.path.exists(a.docx):
        from docx import Document
        doc = Document(a.docx)
    try:
        d = resolve_base_date(a.docx, doc=doc, explicit=a.date)
        print(f'[base_date] 基准日 = {d.isoformat()}   完成时限 = {deadline_str(d)} 前')
    except BaseDateError as e:
        print(f'[base_date] FAIL: {e}', file=sys.stderr)
        sys.exit(1)
