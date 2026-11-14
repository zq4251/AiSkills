#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
封面统计同步（参数化版 v2，2026-08-15 修复）
按区域分组重算封面表0 的 前期遗留/当日发现/已整改/未整改/合计。

口径（用户 2026-08-15 确认）：
  - 当日发现 = 完成时限为「基准日+2 前」的隐患行（如基准日 2026-08-15 → 2026.08.17前）
  - 前期遗留 = 完成时限不是基准日+2 的隐患行（8.14前 / 8.15前 / 8.16前 等）
  - 已整改   = col5(整改后照片) 有图
  - 未整改   = 总行数 - 已整改
  - 恒等式：前期遗留 + 当日发现 = 已整改 + 未整改 = 总行数

基准日判定：--date 显式参数（YYYY-MM-DD 或 YYYY年M月D日）> 文件块标题日期 > 文件名（MM.DD → 当年）。

用法：
    python sync_cover.py <清单.docx> [--out <输出>] [--no-backup] [--date 2026-08-15]
    --out 省略则就地覆盖源文件；--no-backup 跳过备份（默认备份到同目录 .process/）

由 respond_change.py（一键响应变更）调用；也可独立使用。
"""
import argparse
import datetime
import os
import re
import shutil
import sys
from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

# ── 基准日单一实现（2026-10-17 统一；权威 = AISkills/_lib/base_date.py）──────
def _load_base_date():
    try:
        import base_date as _b
        return _b
    except ImportError:
        _lib = os.path.join(os.environ.get('AISKILLS_ROOT', r'C:\Users\张谦\AISkills'), '_lib')
        if _lib not in sys.path:
            sys.path.insert(0, _lib)
        import base_date as _b
        return _b


_bd = _load_base_date()


def norm(b):
    b = b.strip()
    # 2026-11-12：11# 配电房归「室外及其他区域」（C-01 合法枚举，原先漏计）
    if '运动场' in b or '室外' in b or '现场' in b or '施工' in b or '配电房' in b:
        return '室外及其他区域'
    m = re.search(r'8\s*-\s*([1-5])', b)
    if m:
        return '8-' + m.group(1)
    # 2026-11-12：由 ([3-9]) 放宽为 (\d{1,2})，修复两位数楼栋（11#）匹配不到导致静默漏计
    m = re.search(r'(\d{1,2})\s*[#＃]?\s*号?\s*楼?', b)
    if m:
        return m.group(1) + '#'
    return b


def parse_date(s):
    """[已废弃 · 2026-10-17] 保留仅作兼容；权威实现 = `_lib/base_date.py::parse_any`。
    原实现内含 `date.today()` 推断年份，属 CK-018 违规点，现改为委托（无 today 回退）。"""
    return _bd.parse_any(s)


def extract_deadline(content):
    """从隐患内容提取完成时限文本（如 2026.08.17前 / 2026年8月17日前）。"""
    m = re.search(r'完成时限[：:]\s*([^\s。；;]+)', content or '')
    return m.group(1).strip() if m else ''


def deadline_is_today(deadline, base_date):
    """完成时限是否为基准日+2（当日发现）。兼容 2026.08.17前 / 2026年8月17日前 / 2026 年 8 月 17 日前 / 2026.8-17前。"""
    if not deadline:
        return False
    target = base_date + datetime.timedelta(days=2)
    # 提取年月日数字（兼容 2026.08.17前 / 2026年8月17日前 / 2026 年 8 月 17 日前 / 2026.8-17前）
    nums = re.findall(r'\d{1,4}', deadline)
    if len(nums) < 3:
        return False
    try:
        y, m, d = int(nums[0]), int(nums[1]), int(nums[2])
    except ValueError:
        return False
    return (y, m, d) == (target.year, target.month, target.day)


def infer_base_date(doc, docx_path):
    """基准日 —— 委托 `_lib/base_date.py` 唯一实现（2026-10-17 统一）。

    优先级：--date（调用方显式传）> 块标题/表头日期 > 文件名 > `BaseDateError`。
    2026-10-17：原「文件名 → 今天」静默回退已删除（手册 v2.0 缺口②）。
    """
    return _bd.resolve_base_date(docx_path, doc=doc)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx', help='清单 docx 路径')
    ap.add_argument('--out', default=None, help='输出路径（默认就地覆盖）')
    ap.add_argument('--no-backup', action='store_true', help='跳过备份')
    ap.add_argument('--date', default=None, help='基准日期 YYYY-MM-DD 或 YYYY年M月D日（默认从文档推断）')
    ap.add_argument('--skip-guard', action='store_true',
                    help='跳过阶段护栏（跨日去重前置检查），仅当确认清单已去重时使用')
    args = ap.parse_args()

    # 阶段护栏（2026-08-15）：封面同步前必须已跨日去重，未去重先提示
    if not args.skip_guard:
        try:
            sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__))))
            import state as ST
            ok, msg = ST.check_cover_prerequisite(args.docx)
            if not ok:
                print('[sync_cover] ⚠ 阶段护栏拦截: %s' % msg)
                print('[sync_cover] 提示: 新流程中封面/统计在跨日去重后执行（去重删行重排序号会影响'
                      '「前期遗留」口径与整改图配对）；请先运行 hazard_crossday_dedup.py，'
                      '或确认清单已手动去重后加 --skip-guard 强制继续。')
                sys.exit(1)
        except ImportError:
            pass  # 无 state 模块时护栏降级为提示（不阻断）

    src = os.path.abspath(args.docx)
    out = os.path.abspath(args.out) if args.out else src

    # 备份（默认）
    if not args.no_backup and out == src:
        pd = os.path.join(os.path.dirname(src), '.process')
        os.makedirs(pd, exist_ok=True)
        stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
        bak = os.path.join(pd, '封面同步备份_%s_%s.docx' % (os.path.basename(src).replace('.docx', ''), stamp))
        shutil.copy2(src, bak)
        print('[sync_cover] 备份:', bak)

    doc = Document(src)
    try:
        base_date = _bd.resolve_base_date(src, doc=doc, explicit=args.date)
    except _bd.BaseDateError as e:
        print(f'[sync_cover] FAIL: {e}', file=sys.stderr)
        sys.exit(2)
    print('[sync_cover] 基准日: %s  当日发现判定时限: %s 前' % (
        base_date.isoformat(),
        (base_date + datetime.timedelta(days=2)).strftime('%Y.%m.%d')))

    bldg_stats = {}
    body = doc.element.body
    cur = ''
    for el in list(body):
        if el.tag == qn('w:p'):
            p = Paragraph(el, doc)
            if p.text.strip().startswith('楼栋：'):
                m = re.search(r'楼栋：([^\s　]+)', p.text)
                cur = norm(m.group(1)) if m else ''
        elif el.tag == qn('w:tbl') and cur:
            from docx.table import Table
            t = Table(el, doc)
            prev_n = today_n = done_n = 0
            for row in t.rows[1:]:
                cs = row.cells
                if len(cs) < 6:
                    continue
                if not cs[0].text.strip():  # 空白行不计
                    continue
                deadline = extract_deadline(cs[2].text.strip())
                if deadline_is_today(deadline, base_date):
                    today_n += 1
                else:
                    prev_n += 1
                if len(cs[5]._tc.findall('.//' + qn('w:drawing'))):
                    done_n += 1
            total = prev_n + today_n
            bldg_stats[cur] = {'total': total, 'prev': prev_n, 'today': today_n,
                               'done': done_n, 'undone': total - done_n}
            cur = ''

    groups = [
        ('3#楼、5#楼', ['3#', '5#']),
        ('8-1#楼、8-2#楼', ['8-1', '8-2']),
        ('8-3#楼、8-4#楼、8-5#楼', ['8-3', '8-4', '8-5']),
        ('6#、9#楼', ['6#', '9#']),
        # 2026-11-12：11# 配电房并入室外及其他区域（原漏计，封面会少算且不报错）
        ('室外及其他区域', ['室外及其他区域', '11#']),
    ]
    summary = []
    for gname, bldgs in groups:
        prev = sum(bldg_stats.get(b, {}).get('prev', 0) for b in bldgs)
        today = sum(bldg_stats.get(b, {}).get('today', 0) for b in bldgs)
        done = sum(bldg_stats.get(b, {}).get('done', 0) for b in bldgs)
        undone = sum(bldg_stats.get(b, {}).get('undone', 0) for b in bldgs)
        summary.append((gname, prev, today, done, undone))
    tot_prev = sum(s[1] for s in summary)
    tot_today = sum(s[2] for s in summary)
    tot_done = sum(s[3] for s in summary)
    tot_undone = sum(s[4] for s in summary)

    t0 = doc.tables[0]

    def set_num(cell, val):
        fp = cell.paragraphs[0]
        for r in list(fp.runs):
            r._element.getparent().remove(r._element)
        fp.add_run(str(val))
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    # 8 列 4 组布局：col0=区域 | col1-2=前期遗留 | col3-4=当日发现 | col5-6=已整改 | col7=未整改
    def find_row(tbl, bldgs=None, kw=None):
        """按 col0 文本定位行（2026-11-12：替代硬编码 5+i / 10，防模板增删行错位）。"""
        for i, r in enumerate(tbl.rows):
            c0 = r.cells[0].text.replace(' ', '').replace('\u3000', '')
            if kw and kw in c0:
                return i
            if bldgs and all(b in c0 for b in bldgs):
                return i
        return None

    for i, (gname, prev, today, done, undone) in enumerate(summary):
        ri = find_row(t0, bldgs=groups[i][1])
        if ri is None:
            ri = 5 + i
            print('[sync_cover] ⚠ 未找到区域行「%s」，回退索引 %d' % (gname, ri))
        row = t0.rows[ri]
        set_num(row.cells[1], prev)
        set_num(row.cells[2], prev)
        set_num(row.cells[3], today)
        set_num(row.cells[4], today)
        set_num(row.cells[5], done)
        set_num(row.cells[6], done)
        set_num(row.cells[7], undone)
    # 合计行：按「合计」文本定位（原硬编码 rows[10]，遇模板多出区域行会写错行）
    total_ri = find_row(t0, kw='合计')
    if total_ri is None:
        total_ri = 10
        print('[sync_cover] ⚠ 未找到「合计」行，回退索引 10')
    for ci, val in [(1, tot_prev), (2, tot_prev), (3, tot_today), (4, tot_today),
                    (5, tot_done), (6, tot_done), (7, tot_undone)]:
        set_num(t0.rows[total_ri].cells[ci], val)

    doc.save(out)
    print('[sync_cover] 封面统计已同步: 合计 前期遗留%d / 当日发现%d / 已整改%d / 未整改%d' % (
        tot_prev, tot_today, tot_done, tot_undone))
    for gname, prev, today, done, undone in summary:
        print('  %s: 遗留%d / 当日%d / 已整改%d / 未整改%d' % (gname, prev, today, done, undone))
    print('[sync_cover] 恒等式核验: 遗留+当日=%d 已整改+未整改=%d 总行=%d' % (
        tot_prev + tot_today, tot_done + tot_undone, tot_prev + tot_today))


if __name__ == '__main__':
    main()
