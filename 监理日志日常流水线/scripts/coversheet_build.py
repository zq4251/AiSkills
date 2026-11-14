#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
coversheet_build.py — 隐患清单封面「安全巡查日报表」(表0) 数字回写与校验
========================================================================
封面 = 文档第 1 页（表 0），正文楼栋明细 = 第 2 页起（表 1~N）。本脚本只碰表0。

两种模式：
  --verify （默认，只读）核对封面数字 vs 正文统计，输出待确认清单 txt，不修改文件。
           适用于「封面保持不动」的当天收口（如 8月11日 手工版）。
  --write  回写封面数字（当日发现/已整改/未整改/合计）+ 报表编号（单 Q 格式）。
           按封面现有行结构逐行回写，不增删行；改前自动备份进 .process/。
           （未来新封面按「每栋楼一行」粒度构建，行结构由 fill_coversheet 管理）

区域行粒度（用户 2026-08-11 确认）：
  8#宿舍楼内部每栋楼一行（8-1#楼~8-5#楼）；3#5#合并、6#9#一行、室外一行。
  行标签 -> 正文楼栋名 解析见 cover_row_buildings。

用法：
  python coversheet_build.py <当日清单.docx> [--yesterday 昨日.docx]
        [--date YYYY-MM-DD] [--write] [--process-dir <目录>]
"""
import argparse
import math
import os
import re
import shutil
from docx import Document

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
AFTER_COL = 5     # 整改后照片列
CONTENT_COL = 2   # 隐患内容列
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
NO_RE = re.compile(r'^Q\s*/?\s*Q?/WHB/R13-34-265-(\d{8})$')


# ---------- 基础工具 ----------
def img_count(cell):
    return len(cell._tc.findall('.//' + W + 'drawing')) + \
           len(cell._tc.findall('.//' + W + 'pict'))


def tc_text(tc):
    """物理单元格文本（合并单元格不重复）。"""
    return ''.join(t.text or '' for t in tc.findall('.//' + W + 't')).strip()


def set_tc_text(tc, text):
    ts = tc.findall('.//' + W + 't')
    if ts:
        ts[0].text = text
        ts[0].set(XML_SPACE, 'preserve')
        for t in ts[1:]:
            par = t.getparent()
            if par is not None:
                par.remove(t)
    else:
        p = tc.makeelement(W + 'p', {})
        r = tc.makeelement(W + 'r', {})
        t = tc.makeelement(W + 't', {})
        t.text = text
        t.set(XML_SPACE, 'preserve')
        r.append(t)
        p.append(r)
        tc.append(p)


def is_coversheet(table):
    if not table.rows:
        return False
    first = "".join(c.text.strip() for c in table.rows[0].cells)
    return ('项目名称' in first) or ('巡查日期' in first) or ('当日隐患' in first)


def get_blocks(doc):
    """[(楼栋名, table)]，正文楼栋块，表0 为封面时跳过。"""
    blocks = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if '安全隐患巡查整改销项清单' in t or t.startswith('楼栋'):
            m = re.search(r'楼栋[:：]\s*([^\u3000 ]+)', t)
            if m:
                blocks.append({'b': m.group(1).strip(), 't': None})
    _t0 = doc.tables[0] if doc.tables else None
    _h0 = "".join(c.text.strip() for c in _t0.rows[0].cells) if (_t0 and _t0.rows) else ""
    start_idx = 1 if (_h0 and ('项目名称' in _h0 or '巡查日期' in _h0 or '当日隐患' in _h0)) else 0
    bi = 0
    for table in doc.tables[start_idx:]:
        while bi < len(blocks) and blocks[bi]['t'] is not None:
            bi += 1
        if bi < len(blocks):
            blocks[bi]['t'] = table
        else:
            blocks.append({'b': '?', 't': table})
    return [(b['b'], b['t']) for b in blocks if b['t'] is not None]


def norm_content(text):
    t = text.strip()
    t = re.sub(r'完成时限[:：][^\n]*', '', t)
    t = re.sub(r'\s+', '', t)
    return t


def parse_rows(table):
    """楼栋表数据行（跳过表头）。"""
    rows = []
    for idx, r in enumerate(table.rows):
        cells = r.cells
        if len(cells) < 6:
            continue
        if idx == 0:
            continue
        seq = cells[0].text.strip()
        if not (re.match(r'^\d+$', seq) or seq in ('', '—', '-')):
            continue
        rows.append({
            'seq': seq,
            'content': cells[CONTENT_COL].text.strip(),
            'after': img_count(cells[AFTER_COL]),
            'sig': norm_content(cells[CONTENT_COL].text),
        })
    return rows


def cover_row_buildings(label, blk_names):
    """封面行标签 -> 正文楼栋名列表。示例：'8-1#楼、8-2#楼' -> ['8-1号楼','8-2号楼']。

    blk_names: 正文实际楼栋名集合（如 ['3号楼','5#','8-1号楼',...]），
    按数字前缀精确匹配，避免 '5#楼' 被错误生成 '5号楼' 而漏统计正文 '5#'。
    """
    out = []
    for token in re.split(r'[、，,/\s]+', label):
        token = token.strip()
        if not token:
            continue
        if '连廊' in token:
            # 2026-11-02 新增「连廊」独立区域：封面行标签「连廊」直映射正文同名块，
            # 不参与楼栋数字前缀匹配（否则恒落空 → 该组统计 0）。
            hit = next((bn for bn in blk_names if '连廊' in bn), None)
            out.append(hit or '连廊')
            continue
        if '室外' in token or '运动场' in token or '其他' in token:
            # 2026-10-13 修复：原实现无条件映射为 8 月遗留块名「运动场」，
            # 正文块名若已是「室外及其他区域」→ stat.get('运动场') 恒 0 → 封面该组
            # 与合计行各漏计。改为先按正文实际块名匹配，再回退「运动场」。
            hit = next((bn for bn in blk_names
                        if ('室外' in bn or '运动场' in bn or '其他' in bn)), None)
            out.append(hit or '运动场')
            continue
        m = re.match(r'(\d+(?:-\d+)?)', token)
        if m:
            num = m.group(1)
            matched = False
            for bn in blk_names:
                bm = re.match(r'(\d+(?:-\d+)?)', bn)
                if bm and bm.group(1) == num:
                    out.append(bn)
                    matched = True
                    break
            if not matched:
                out.append('%s号楼' % num)  # 正文无此楼时兜底，stat.get 返回 0
    return out


# ---------- 统计 ----------
def stat_building(table):
    total = done = undone = 0
    for r in parse_rows(table):
        total += 1
        if r['after'] > 0:
            done += 1
        else:
            undone += 1
    return total, done, undone


def new_signatures(blocks_y):
    """昨日正文全部隐患 sig 集合。"""
    s = set()
    for bname, table in blocks_y:
        for r in parse_rows(table):
            if r['sig']:
                s.add(r['sig'])
    return s


# ---------- 封面读取 ----------
def cover_col_mode(t0):
    """封面数字列模式：R4 表头含『前期遗留』→ 4 列（前期遗留/当日发现/已整改/未整改）；否则 3 列（当日发现/已整改/未整改）。"""
    hdr = "".join(tc_text(tc) for tc in t0.rows[4]._tr.findall(W + 'tc'))
    return 4 if '前期遗留' in hdr else 3


def cover_row_nums(t0, ri, mode=4):
    """封面区域行数字（物理 tc 级）。
    mode=4: [前期遗留, 当日发现, 已整改, 未整改]；mode=3: [当日发现, 已整改, 未整改]。"""
    tcs = t0.rows[ri]._tr.findall(W + 'tc')
    need = 5 if mode == 4 else 4
    if len(tcs) < need:
        return None
    return [tc_text(tcs[i]) for i in range(1, need)]


def find_no_tc(t0):
    """R1 中含 WHB 的物理单元格。"""
    for tc in t0.rows[1]._tr.findall(W + 'tc'):
        if 'WHB' in tc_text(tc):
            return tc
    return None


def find_total_row(t0, default=10):
    """定位「合计」行索引（2026-11-02：新增「连廊」区域后行号不再是固定 10）。"""
    for ri in range(1, len(t0.rows)):
        try:
            if tc_text(t0.rows[ri]._tr.findall(W + 'tc')[0]).strip().startswith('合计'):
                return ri
        except Exception:
            continue
    return default


def cover_region_rows(t0, total_row_idx=None):
    """封面区域行索引范围（合计行之前），R5 起。"""
    if total_row_idx is None:
        total_row_idx = find_total_row(t0)
    return list(range(5, total_row_idx))


# ---------- 主流程 ----------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--yesterday', default=None, help='昨日清单 docx（推导当日发现）')
    ap.add_argument('--date', default=None, help='YYYY-MM-DD，默认从文件名/表头解析')
    ap.add_argument('--write', action='store_true', help='回写模式（默认只读 verify）')
    ap.add_argument('--process-dir', default=None)
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    process_dir = args.process_dir or os.path.join(os.path.dirname(src), '.process')
    os.makedirs(process_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(src))[0]

    doc = Document(src)
    if not doc.tables or not is_coversheet(doc.tables[0]):
        print('⚠ 表0 不是封面（无 项目名称/巡查日期/当日隐患 特征），脚本终止')
        return 2
    t0 = doc.tables[0]

    # 正文统计
    blocks = get_blocks(doc)
    stat = {}
    for bname, table in blocks:
        stat[bname] = stat_building(table)

    # 当日发现：昨日 sig 集合
    ysig = set()
    if args.yesterday and os.path.exists(args.yesterday):
        docy = Document(args.yesterday)
        ysig = new_signatures(get_blocks(docy))
    blk_map = dict(blocks)
    blk_names = [b for b, _ in blocks]

    def group_find(bn):
        """该组楼栋中今日新增行数（sig 不在昨日集合）。"""
        f = 0
        if ysig:
            for b in bn:
                tbl = blk_map.get(b)
                if tbl is None:
                    continue
                for r in parse_rows(tbl):
                    if r['sig'] and r['sig'] not in ysig:
                        f += 1
        return f

    report = []
    issues = []
    region_total = {'prev': 0, 'find': 0, 'done': 0, 'undone': 0}
    cmode = cover_col_mode(t0)
    print(f'===== 封面区域行 vs 正文（列模式 {cmode} 列）=====')

    for ri in cover_region_rows(t0):
        tcs = t0.rows[ri]._tr.findall(W + 'tc')
        label = tc_text(tcs[0])
        nums = cover_row_nums(t0, ri, cmode)
        bn = cover_row_buildings(label, blk_names)
        d = sum(stat.get(b, (0, 0, 0))[1] for b in bn)   # 已整改
        u = sum(stat.get(b, (0, 0, 0))[2] for b in bn)   # 未整改
        t_ = sum(stat.get(b, (0, 0, 0))[0] for b in bn)  # 总
        # 当日发现（正文该组内 sig 不在昨日集合的行数）
        f = group_find(bn)
        prev = t_ - f   # 前期遗留 = 总 - 当日发现
        region_total['prev'] += prev
        region_total['find'] += f
        region_total['done'] += d
        region_total['undone'] += u
        line = f'R{ri} {label}: 正文 总{t_} 前期遗留{prev} 当日发现{f} 已整改{d} 未整改{u}'
        if nums:
            if cmode == 4:
                nprev, nfind, ndone, nundone = (int(x) if x.isdigit() else x for x in nums)
                match = (nprev == prev and nfind == f and ndone == d and nundone == u)
            else:
                nfind, ndone, nundone = (int(x) if x.isdigit() else x for x in nums)
                match = (ndone == d and nundone == u)
                if isinstance(nfind, int) and ysig and nfind != f:
                    match = False
            line += f' | 封面 {nums} {"✓" if match else "✗ 不一致!"}'
            if not match:
                if cmode == 4:
                    issues.append(f'R{ri} {label}: 封面 {nums} vs 正文 前期遗留{prev}/当日发现{f}/已整改{d}/未整改{u}')
                else:
                    issues.append(f'R{ri} {label}: 封面 {nums} vs 正文 已整改{d}/未整改{u}' +
                                  (f'/当日发现{f}' if ysig else ''))
        report.append(line)
        print('  ' + line)

    # 合计行
    r10 = t0.rows[find_total_row(t0)]._tr.findall(W + "tc")
    tot = [tc_text(r10[i]) for i in range(1, len(r10))]
    line = f'R10 合计: 正文 前期遗留{region_total["prev"]} 当日发现{region_total["find"]} 已整改{region_total["done"]} 未整改{region_total["undone"]}'
    if tot:
        if cmode == 4:
            expect = [str(region_total['prev']), str(region_total['find']),
                      str(region_total['done']), str(region_total['undone'])]
        else:
            expect = [str(region_total['find']), str(region_total['done']), str(region_total['undone'])]
        ok10 = (tot[:len(expect)] == expect)
        line += f' | 封面 {tot} {"✓" if ok10 else "✗ 不一致!"}'
        if not ok10:
            issues.append(f'合计行: 封面 {tot} vs 正文 ' + '/'.join(expect))
    report.append(line)
    print('  ' + line)

    # 编号检查
    no_tc = find_no_tc(t0)
    no_txt = tc_text(no_tc) if no_tc is not None else '(无编号)'
    m = NO_RE.match(no_txt.replace(' ', ''))
    if m is None:
        issues.append(f'报表编号格式异常: {no_txt!r}（应为 Q/WHB/R13-34-265-YYYYMMDD 单Q）')
    report.append(f'编号: {no_txt}')
    print('  编号: ' + no_txt)

    # 待确认清单
    rep_path = os.path.join(process_dir, base + '_封面核对.txt')
    with open(rep_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(report))
        f.write('\n\n===== 待确认/待补全清单 =====\n')
        if issues:
            f.write('\n'.join('⚠ ' + x for x in issues))
        else:
            f.write('（无）封面数字与正文统计一致，编号格式正常。\n')
        f.write('\n说明：当日发现依赖 --yesterday 推导；未提供 --yesterday 时该列仅显示封面原值。\n')
    print('\n待确认清单 -> ' + rep_path)

    if not args.write:
        print('\n[VERIFY] 只读核对完成，未修改文件')
        return 0 if not issues else 1

    # ================= write 模式 =================
    print('\n===== WRITE 模式：回写封面（%d 列）=====' % cmode)
    bak = os.path.join(process_dir, base + '_封面回写前备份.docx')
    shutil.copy2(src, bak)
    print('备份 ->', bak)

    # 重置合计累加器：verify 阶段已累加过一次，此处必须清零再累加，否则合计翻倍
    region_total = {'prev': 0, 'find': 0, 'done': 0, 'undone': 0}
    for ri in cover_region_rows(t0):
        tcs = t0.rows[ri]._tr.findall(W + 'tc')
        label = tc_text(tcs[0])
        bn = cover_row_buildings(label, blk_names)
        d = sum(stat.get(b, (0, 0, 0))[1] for b in bn)
        u = sum(stat.get(b, (0, 0, 0))[2] for b in bn)
        f = group_find(bn)
        prev = (d + u) - f   # 前期遗留 = 总 - 当日发现
        if cmode == 4:
            set_tc_text(tcs[1], str(prev))
            set_tc_text(tcs[2], str(f))
            set_tc_text(tcs[3], str(d))
            set_tc_text(tcs[4], str(u))
        else:
            set_tc_text(tcs[1], str(f))
            set_tc_text(tcs[2], str(d))
            set_tc_text(tcs[3], str(u))
        region_total = {'prev': region_total.get('prev', 0) + prev,
                        'find': region_total.get('find', 0) + f,
                        'done': region_total.get('done', 0) + d,
                        'undone': region_total.get('undone', 0) + u}
    r10 = t0.rows[find_total_row(t0)]._tr.findall(W + "tc")
    if cmode == 4:
        set_tc_text(r10[1], str(region_total['prev']))
        set_tc_text(r10[2], str(region_total['find']))
        set_tc_text(r10[3], str(region_total['done']))
        set_tc_text(r10[4], str(region_total['undone']))
    else:
        set_tc_text(r10[1], str(region_total['find']))
        set_tc_text(r10[2], str(region_total['done']))
        set_tc_text(r10[3], str(region_total['undone']))

    if no_tc is not None and m is None:
        # 编号修正：取日期（--date 或文件名），回写单 Q 格式
        if args.date:
            d8 = re.sub(r'\D', '', args.date)[:8]
        else:
            mm = re.search(r'(\d{8})', base)
            d8 = mm.group(1) if mm else 'YYYYMMDD'
        set_tc_text(no_tc, 'Q/WHB/R13-34-265-' + d8)
        print(f'编号回写: {no_txt!r} -> Q/WHB/R13-34-265-{d8}')

    doc.save(src)
    print('已保存:', src)

    # 复核
    d2 = Document(src)
    t0b = d2.tables[0]
    cmode2 = cover_col_mode(t0b)
    ok = True
    for ri in cover_region_rows(t0b):
        tcs = t0b.rows[ri]._tr.findall(W + 'tc')
        label = tc_text(tcs[0])
        bn = cover_row_buildings(label, blk_names)
        d = sum(stat.get(b, (0, 0, 0))[1] for b in bn)
        u = sum(stat.get(b, (0, 0, 0))[2] for b in bn)
        f = group_find(bn)
        prev = (d + u) - f
        if cmode2 == 4:
            want = [str(prev), str(f), str(d), str(u)]
        else:
            want = [str(f), str(d), str(u)]
        got = [tc_text(tcs[i]) for i in range(1, len(want) + 1)]
        if got != want:
            ok = False
            print(f'  ✗ R{ri} {label}: 封面{got} vs 期望{want}')
    print('复核：' + ('通过 ✔' if ok else '存在不一致 ✗'))
    return 0 if ok else 1


if __name__ == '__main__':
    raise SystemExit(main())
