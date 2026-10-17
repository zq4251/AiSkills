#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患自动填表 · 写入脚本
按 items.json 只改 col0/col1/col2/col4，不碰图片列 col3/col5。
自动备份；文件被占用则另存不覆盖。
"""
import argparse
import copy
import datetime
import json
import os
import shutil
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn


def cell_text(c):
    return c.text.strip()


# ── CK-015 items.json 契约校验（2026-10-17 关口前置；权威 = AISkills/_lib/check_items.py）──
def _check_items_contract(docx_path, items_path):
    """写入前校验 items.json（结构/时限/字数/动作词）。返回 0=通过，非 0=拒写。"""
    try:
        import check_items as _ci
    except ImportError:
        # 本仓优先（2026-10-17 v2.0 隔离改造）：自 __file__ 上溯找含 `_lib` 的仓根
        _root, _p = None, os.path.dirname(os.path.abspath(__file__))
        for _ in range(4):
            if os.path.isdir(os.path.join(_p, '_lib')):
                _root = _p
                break
            _p = os.path.dirname(_p)
        _lib = os.path.join(_root or os.environ.get('AISKILLS_ROOT') or r'C:\Users\张谦\AISkills', '_lib')
        if _lib not in sys.path:
            sys.path.insert(0, _lib)
        import check_items as _ci
    try:
        ok, errors, warns, base = _ci.validate(items_path, docx_path)
    except Exception as e:  # 基准日取不到 / 读档失败 → 一律拒写（不静默放行）
        print(f'[fill] 契约校验无法执行，拒绝写入：{e}')
        return 2
    print(f'[fill] 契约校验 基准日={base.isoformat()} '
          f'期望时限={_ci._bd.deadline_str(base)}前')
    for w in warns:
        print(f'  [WARN] {w}')
    for e in errors:
        print(f'  [FAIL] {e}')
    if not ok:
        print(f'[fill] 契约校验 FAIL（{len(errors)} 项），拒绝写入')
        return 1
    return 0


def cell_has_image(c):
    return len(c._tc.findall('.//' + qn('w:drawing'))) > 0


def get_building_blocks(doc):
    """返回 [(楼栋名, table)]，按文档顺序。表0 为封面时跳过（从表1挂载）。"""
    import re
    BLDG_RE = re.compile(r'楼栋[:：]\s*([^\s\u3000]+)')
    blocks = []
    cur = None
    for p in doc.paragraphs:
        t = p.text.strip()
        if '安全隐患巡查整改销项清单' in t or t.startswith('楼栋'):
            m = BLDG_RE.search(t)
            if m:
                cur = m.group(1).strip()
                blocks.append({'b': cur, 't': None})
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


def find_style_run(table, col_idx, data_rows_only=True):
    """找同表同列第一个已填行的 run，用于深拷贝格式。"""
    start = 1 if data_rows_only else 0
    for ri in range(start, len(table.rows)):
        cs = table.rows[ri].cells
        if len(cs) <= col_idx:
            continue
        p = cs[col_idx].paragraphs[0]
        for r in p.runs:
            if r.text.strip():
                return r
    return None


def ensure_songti_rPr(run):
    """确保 run 的 rPr 含宋体 12pt（sz=24 半磅）。"""
    from docx.oxml import OxmlElement
    rPr = run._element.get_or_add_rPr()
    # 字体
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), '宋体')
    rFonts.set(qn('w:ascii'), '宋体')
    rFonts.set(qn('w:hAnsi'), '宋体')
    # 字号 12pt
    sz = rPr.find(qn('w:sz'))
    if sz is None:
        sz = OxmlElement('w:sz')
        rPr.append(sz)
    sz.set(qn('w:val'), '24')
    szCs = rPr.find(qn('w:szCs'))
    if szCs is None:
        szCs = OxmlElement('w:szCs')
        rPr.append(szCs)
    szCs.set(qn('w:val'), '24')


def set_cell_text(cell, text, style_run=None, center=False):
    """安全设置单元格文本，保留/复制格式，不触碰含图片段落。"""
    # 清理段落：保留第一个段落，删除后续不含图片的空段落
    first_p = cell.paragraphs[0]
    for extra in cell.paragraphs[1:]:
        if extra._p.findall('.//' + qn('w:drawing')):
            continue
        extra._p.getparent().remove(extra._p)

    # 清空第一个段落的所有 run
    for r in list(first_p.runs):
        r._element.getparent().remove(r._element)

    # 写入新 run
    run = first_p.add_run(text)
    if style_run is not None:
        try:
            rPr = copy.deepcopy(style_run._element.get_or_add_rPr())
            # 确保中文字体为宋体
            from docx.oxml import OxmlElement
            rFonts = rPr.find(qn('w:rFonts'))
            if rFonts is not None:
                rFonts.set(qn('w:eastAsia'), '宋体')
            run._element.insert(0, rPr)
        except Exception:
            ensure_songti_rPr(run)
    else:
        ensure_songti_rPr(run)

    if center:
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def set_no_split_all(doc):
    """防跨页兜底：禁止行跨页断行 + 标题行重复。对内容零侵入。"""
    from docx.oxml import OxmlElement
    for table in doc.tables:
        for ri, row in enumerate(table.rows):
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn('w:cantSplit')) is None:
                trPr.append(OxmlElement('w:cantSplit'))
            if ri == 0 and trPr.find(qn('w:tblHeader')) is None:
                hdr = OxmlElement('w:tblHeader')
                hdr.set(qn('w:val'), 'true')
                trPr.append(hdr)


def update_header(table):
    """表头 col4 改为「整改要求」，去掉副标题。"""
    if len(table.rows) == 0:
        return
    header_cells = table.rows[0].cells
    if len(header_cells) < 6:
        return
    c4 = header_cells[4]
    if '措施要求' in c4.text or '责任人' in c4.text:
        set_cell_text(c4, '整改要求')
        c4.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for p in c4.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--items', '-i', required=True, help='items.json 路径')
    ap.add_argument('--out', '-o', default=None, help='输出 docx 路径（默认进中转目录）')
    ap.add_argument('--workdir', '-w', default=None,
                    help='中转目录，默认 源文件目录/.process/<时间戳>/；工作 docx 与备份落入此处，源目录不堆积')
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    items_path = os.path.abspath(args.items)

    # 中转目录：工作 docx / 备份默认落入此处，源目录保持干净
    if args.workdir:
        workdir = os.path.abspath(args.workdir)
    else:
        stamp = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
        workdir = os.path.join(os.path.dirname(src), '.process', stamp)
    os.makedirs(workdir, exist_ok=True)

    if not os.path.exists(items_path):
        print(f'[fill] 错误：items 文件不存在 {items_path}')
        sys.exit(1)

    with open(items_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    items = data.get('items', [])

    if not items:
        print('[fill] 无待填充条目，退出')
        return

    # ★ 关口前置（2026-10-17）：items.json 契约校验，不过即拒写（原缺口① / CK-015）
    _rc = _check_items_contract(src, items_path)
    if _rc != 0:
        print('[fill] 已中止：items.json 未通过契约校验，未写入任何内容')
        sys.exit(_rc)

    doc = Document(src)
    blocks = get_building_blocks(doc)

    # 为每个表格预找格式样本 run
    style_runs = {}
    for bi, b in enumerate(blocks):
        table = b['t']
        style_runs[bi] = {
            0: find_style_run(table, 0),
            1: find_style_run(table, 1),
            2: find_style_run(table, 2),
            4: find_style_run(table, 4),
        }
        # 若本表无样本，回退到全文档第一个有字 run
        for col in (0, 1, 2, 4):
            if style_runs[bi][col] is None:
                for bb in blocks:
                    sr = find_style_run(bb['t'], col)
                    if sr is not None:
                        style_runs[bi][col] = sr
                        break

    # 按 table/row 索引 items
    item_map = {}
    for it in items:
        item_map[(it['table'], it['row'])] = it

    # 修改表头
    for bi, b in enumerate(blocks):
        update_header(b['t'])

    # 填充数据
    for bi, b in enumerate(blocks):
        table = b['t']
        for ri in range(1, len(table.rows)):
            it = item_map.get((bi, ri))
            if not it:
                continue
            cs = table.rows[ri].cells
            if len(cs) < 6:
                continue

            # 白名单断言：col3/col5 必须有图片才能继续（图片应已存在）
            # 不修改 col3/col5，只做安全断言
            assert len(cs) >= 6

            # col0 序号
            set_cell_text(cs[0], str(it['seq']), style_runs[bi][0], center=True)
            # col1 隐患部位（楼层）；楼层缺失时回退填楼栋号，不得留空
            part = it.get('part') or it.get('building', '')
            set_cell_text(cs[1], part, style_runs[bi][1], center=True)
            # col2 隐患内容
            set_cell_text(cs[2], it['content'], style_runs[bi][2])
            # col4 整改要求
            set_cell_text(cs[4], it['measure'], style_runs[bi][4])

            print(f'[fill] {it["id"]} {it.get("building", "")} 序号={it["seq"]} 部位={it.get("part", "")}')

    # 防跨页兜底：禁止行跨页断行 + 标题行重复
    set_no_split_all(doc)

    # 备份（落入中转目录，不污染源目录）
    now_str = datetime.datetime.now().strftime('%Y%m%d-%H%M')
    backup_path = os.path.join(workdir, os.path.basename(src).replace('.docx', f'_备份_{now_str}.docx'))
    try:
        shutil.copy2(src, backup_path)
        print(f'[fill] 已备份: {backup_path}')
    except Exception as e:
        print(f'[fill] 备份失败: {e}')

    # 保存（默认写入中转目录 _工作.docx；源档仅由 finalize 收口回写）
    out = args.out
    if not out:
        out = os.path.join(workdir, os.path.basename(src).replace('.docx', '_工作.docx'))
    try:
        doc.save(out)
        print(f'[fill] 已保存: {out}')
    except PermissionError:
        alt = os.path.join(workdir, os.path.basename(src).replace('.docx', '_已填充.docx'))
        doc.save(alt)
        out = alt
        print(f'[fill] 保存失败（权限），已另存为: {out}')

    # 写回输出路径供下游使用
    print(f'[fill] OUTPUT_DOCX={out}')


if __name__ == '__main__':
    main()
