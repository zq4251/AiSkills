#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患巡查整改销项清单 提取与聚合（只读，不改源文件）。
输出 JSON 供报告组装，不向用户展示计算过程。

用法:
  python extract.py <清单.docx> [--date YYYY-MM-DD]
  --date 省略时从文件名解析（如 7.28 -> 2026-07-28）。
"""
import argparse, re, json, sys, datetime
from docx import Document
from docx.oxml.ns import qn

# ── 基准日单一实现（2026-10-17 统一；权威 = AISkills/_lib/base_date.py）──────
def _load_base_date():
    """导入 `_lib/base_date.py`。**本仓优先**（2026-10-17 v2.0 隔离改造）。"""
    try:
        import base_date as _b
        return _b
    except ImportError:
        import os as _os
        _root, _p = None, _os.path.dirname(_os.path.abspath(__file__))
        for _ in range(4):
            if _os.path.isdir(_os.path.join(_p, '_lib')):
                _root = _p
                break
            _p = _os.path.dirname(_p)
        _lib = _os.path.join(_root or _os.environ.get('AISKILLS_ROOT') or r'C:\Users\张谦\AISkills', '_lib')
        if _lib not in sys.path:
            sys.path.insert(0, _lib)
        import base_date as _b
        return _b


_bd = _load_base_date()

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
}

def cell_text(c):
    return c.text.strip()

def cell_has_image(c):
    # 统计 drawing 图形节点
    return len(c._tc.findall('.//' + qn('w:drawing'))) > 0

def parse_date_from_filename(name):
    """[已废弃 · 2026-10-17] 保留仅作兼容；权威实现 = `_lib/base_date.py`。
    注意：本函数**无 doc 上下文**，只能走「文件名」分支。"""
    return _bd.resolve_base_date(name, doc=None)

def parse_deadline(text):
    t = re.sub(r'\s+', '', text)
    # 兼容：完成时限 / 整改时限 / 要求完成时间 / 完成时间 + 可选冒号 +
    # 年月日（支持 2026.8.14、20260814、2026年8月14日、2026年8月14日前 等写法）
    m = re.search(r'(?:完成时限|整改时限|要求完成时间|完成时间)[:：]?(\d{4})[年.\-]?(\d{1,2})[月.\-]?(\d{1,2})?[日]?', t)
    if not m:
        return None
    y, mo, d = int(m.group(1)), int(m.group(2)), (int(m.group(3)) if m.group(3) else 1)
    try:
        return datetime.date(y, mo, d)
    except ValueError:
        return None

def get_blocks(doc):
    """返回 [(楼栋名, table)] 列表，按文档顺序对齐。"""
    blocks = []
    cur = None
    for p in doc.paragraphs:
        t = p.text.strip()
        if '安全隐患巡查整改销项清单' in t or t.startswith('楼栋'):
            m = re.search(r'楼栋[:：]\s*([^\u3000 ]+)', t)
            if m:
                cur = m.group(1).strip()
                blocks.append({'b': cur, 't': None})
    # 把表格按顺序挂到最近的楼栋块（表0 为封面时跳过）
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
    return [b for b in blocks if b['t'] is not None]

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--date', default=None, help='今日 YYYY-MM-DD，默认从文件名解析')
    args = ap.parse_args()

    doc = Document(args.docx)
    try:
        today = _bd.resolve_base_date(args.docx, doc=doc, explicit=args.date)
    except _bd.BaseDateError as e:
        print(f'[extract] FAIL: {e}', file=sys.stderr)
        sys.exit(2)
    blocks = get_blocks(doc)

    rows = []
    for b in blocks:
        bname = b['b']
        table = b['t']
        # 表头动态检测：第0行首格为表头关键字才跳过，否则第0行即数据行(兼容无表头楼栋表)
        start = 0
        if table.rows:
            h0 = cell_text(table.rows[0].cells[0]).strip() if len(table.rows[0].cells) >= 1 else ''
            if h0 == '序号' or '序号' in h0 or '隐患部位' in h0:
                start = 1
        for ri in range(start, len(table.rows)):
            cs = table.rows[ri].cells
            if len(cs) < 6:
                continue
            seq = cell_text(cs[0])
            if not (re.match(r'^\d+$', seq) or seq in ('', '—', '-')):
                continue
            content = cell_text(cs[2])
            part = cell_text(cs[1])
            status = '已整改' if cell_has_image(cs[5]) else '未整改'
            dl = parse_deadline(content)
            if status == '已整改':
                src = '已整改'
            elif dl is None:
                src = '待补全'
            elif dl == today + datetime.timedelta(days=2):
                src = '本日新发现'
            elif dl <= today + datetime.timedelta(days=1):
                src = '前期遗留'
            else:
                src = '其他'
            due = None
            if status == '未整改' and dl is not None:
                due = '已逾期' if dl < today else '未到期'
            rows.append({
                'building': bname, 'seq': seq or '—', 'part': part,
                'content': content, 'status': status,
                'deadline': dl.isoformat() if dl else None,
                'src': src, 'due': due,
            })

    total = len(rows)
    done = sum(1 for r in rows if r['status'] == '已整改')
    undone = total - done
    by_building = {}
    for r in rows:
        b = by_building.setdefault(r['building'], {'total': 0, 'done': 0, 'undone': 0})
        b['total'] += 1
        if r['status'] == '已整改':
            b['done'] += 1
        else:
            b['undone'] += 1
    un = [r for r in rows if r['status'] == '未整改']
    overdue = sum(1 for r in un if r['due'] == '已逾期')
    notdue = sum(1 for r in un if r['due'] == '未到期')
    miss = sum(1 for r in rows if r['src'] == '待补全')

    # 按楼栋分组未整改明细（供「逐栋楼隐患情况」段落生成）
    building_unrec = {}
    for r in un:
        building_unrec.setdefault(r['building'], []).append({
            'seq': r['seq'], 'part': r['part'], 'content': r['content'],
            'due': r['due'], 'deadline': r['deadline'], 'src': r['src'],
        })

    out = {
        'today': today.isoformat(),
        'total': total, 'done': done, 'undone': undone,
        'done_pct': round(done / total * 100, 1) if total else 0,
        'by_building': by_building,
        'undone_overdue': overdue, 'undone_notdue': notdue,
        'miss': miss,
        'unrectified': [
            {'building': r['building'], 'seq': r['seq'], 'part': r['part'],
             'content': r['content'], 'due': r['due'], 'deadline': r['deadline']}
            for r in un
        ],
        'by_building_unrectified': building_unrec,
    }
    print(json.dumps(out, ensure_ascii=False, indent=2))

if __name__ == '__main__':
    main()
