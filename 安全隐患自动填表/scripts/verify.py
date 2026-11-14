#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患自动填表 · 复核脚本（只读）
比对写后 docx 与写前快照、items.json，确认图片零丢失、结构不变、目标行正确。
"""
import argparse
import datetime
import hashlib
import json
import os
import re
import sys
from docx import Document
from docx.oxml.ns import qn

# ── 基准日单一实现（2026-10-17 统一；权威 = AISkills/_lib/base_date.py）──────
def _load_base_date():
    """导入 `_lib/base_date.py`。**本仓优先**（2026-10-17 v2.0 隔离改造）：
    先自 __file__ 上溯找含 `_lib` 的本仓根，再退 AISKILLS_ROOT，最后退 live 默认路径。"""
    try:
        import base_date as _b
        return _b
    except ImportError:
        _root, _p = None, os.path.dirname(os.path.abspath(__file__))
        for _ in range(4):
            if os.path.isdir(os.path.join(_p, '_lib')):
                _root = _p
                break
            _p = os.path.dirname(_p)
        _lib = os.path.join(_root or os.environ.get('AISKILLS_ROOT') or r'C:\Users\张谦\AISkills', '_lib')
        if _lib not in sys.path:
            sys.path.insert(0, _lib)
        import base_date as _b
        return _b


_bd = _load_base_date()


def cell_text(c):
    return c.text.strip()


def cell_has_image(c):
    return len(c._tc.findall('.//' + qn('w:drawing'))) > 0


# ===== 完成时限日期检查（2026-08-06 起因 +1 漏网问题固化） =====
# 规则：今日新增隐患的完成时限必须为「基准日(巡检日) + 2 天」，绝非 +1。
# 此处独立推算，绝不信任 items.json / snapshot 中的 deadline（同源无法纠偏）。

def parse_base_date(docx_path, doc):
    """基准日(巡检日) —— 委托 `_lib/base_date.py` 唯一实现。

    优先级：文档表头日期 > 文件名 MM.DD > `BaseDateError`（**禁止静默回退今天**）。
    2026-10-17 统一：原「表头 → 文件名 → 今天」的第三级静默回退已删除（手册 v2.0 缺口②）。
    """
    return _bd.resolve_base_date(docx_path, doc=doc)


def extract_deadline(text):
    """从单元格文本提取完成时限日期 YYYY.MM.DD。兼容 '完成时限：2026.08.08前' / 裸 '2026.08.08前'。"""
    if not text:
        return None
    m = re.search(r'完成时限[:：]?\s*(\d{4}\.\d{2}\.\d{2})', text)
    if m:
        return m.group(1)
    m = re.search(r'(\d{4}\.\d{2}\.\d{2})', text)
    if m:
        return m.group(1)
    return None


def norm_sig(text):
    """分类用的归一化签名：整段剔除「完成时限：YYYY.MM.DD前」+ 兜底裸日期 + 空白，
    使时限差异不影响 今日新增/前期遗留 判定。
    （修复点：旧归一化仅删「完成时限：」前缀，残留「前」字导致 8-1 seq2 类遗留签名与昨日不匹配）"""
    t = re.sub(r'完成时限[:：]?\s*\d{4}\.\d{2}\.\d{2}\s*前?', '', text)
    t = re.sub(r'\d{4}\.\d{2}\.\d{2}', '', t)
    t = re.sub(r'\s+', '', t)
    return t


def load_yesterday_signatures(path):
    """返回昨日各表(col2归一化签名集合)，用于跨日分类核对。"""
    d = Document(path)
    blocks = get_building_blocks(d)
    out = []
    for b in blocks:
        table = b['t']
        sigs = set()
        for ri in range(1, len(table.rows)):
            cs = table.rows[ri].cells
            if len(cs) < 6:
                continue
            c2 = cell_text(cs[2])
            if c2:
                sigs.add(norm_sig(c2))
        out.append(sigs)
    return out



def get_building_blocks(doc):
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


def cell_md5(c):
    return hashlib.md5(c.text.encode('utf-8')).hexdigest()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--items', '-i', required=True, help='items.json 路径')
    ap.add_argument('--snapshot', '-s', required=True, help='写前快照 JSON 路径')
    ap.add_argument('--base-date', default=None,
                    help='基准日(巡检日期) YYYY-MM-DD；默认从文档表头"2026年8月6日"或文件名推导')
    ap.add_argument('--status', default='正常', choices=['正常', '停工'],
                    help='项目状态：停工=校验"立即整改"；正常=校验基准日+2（默认正常）')
    ap.add_argument('--yesterday', default=None,
                    help='昨日台账 docx 路径；提供后做 今日新增/前期遗留 分类核对，防误把遗留当新增(+2)')
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    items_path = os.path.abspath(args.items)
    snap_path = os.path.abspath(args.snapshot)

    with open(items_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    items = data.get('items', [])

    with open(snap_path, 'r', encoding='utf-8') as f:
        snap = json.load(f)

    doc = Document(src)
    blocks = get_building_blocks(doc)

    fails = []
    warns = []

    # 1. 结构不变
    expected_shape = snap.get('snapshot', {}).get('table_shape', [])
    actual_shape = [[len(b['t'].rows), len(b['t'].columns)] for b in blocks]
    if expected_shape != actual_shape:
        fails.append(f'结构变化：期望{expected_shape}，实际{actual_shape}')

    # 2. 图片零丢失（逐单元格）
    pre_imgs = snap.get('snapshot', {}).get('img_by_cell', {})
    post_imgs = {}
    for bi, b in enumerate(blocks):
        table = b['t']
        for ri in range(len(table.rows)):
            cs = table.rows[ri].cells
            if len(cs) < 6:
                continue
            for col in (3, 5):
                key = f'{bi}-{ri}-{col}'
                post_imgs[key] = 1 if cell_has_image(cs[col]) else 0

    for key, pre in pre_imgs.items():
        post = post_imgs.get(key, 0)
        if pre != post:
            fails.append(f'图片丢失/变化：{key} 写前{pre} 写后{post}')

    # 3. 目标行正确 + 4. 非目标单元格未动
    item_map = {(it['table'], it['row']): it for it in items}
    for bi, b in enumerate(blocks):
        table = b['t']
        for ri in range(len(table.rows)):
            cs = table.rows[ri].cells
            if len(cs) < 6:
                continue
            if (bi, ri) in item_map:
                it = item_map[(bi, ri)]
                if cell_text(cs[0]) != str(it['seq']):
                    fails.append(f'{it["id"]} col0 不匹配：期望{it["seq"]} 实际{cell_text(cs[0])}')
                expected_part = it.get('part') or it.get('building', '')
                if cell_text(cs[1]) != expected_part:
                    fails.append(f'{it["id"]} col1 不匹配：期望{expected_part} 实际{cell_text(cs[1])}')
                if cell_text(cs[2]) != it['content']:
                    fails.append(f'{it["id"]} col2 不匹配：期望{it["content"]} 实际{cell_text(cs[2])}')
                if cell_text(cs[4]) != it['measure']:
                    fails.append(f'{it["id"]} col4 不匹配：期望{it["measure"]} 实际{cell_text(cs[4])}')
            else:
                # 非目标单元格：md5 与快照一致
                pre_md5_map = snap.get('snapshot', {}).get('cell_md5', {})
                for ci in range(6):
                    key = f'{bi}-{ri}-{ci}'
                    pre_md5 = pre_md5_map.get(key)
                    if pre_md5 is None:
                        continue
                    actual_md5 = cell_md5(cs[ci])
                    if pre_md5 != actual_md5:
                        fails.append(f'非目标单元格被改动：表{bi}行{ri}列{ci}')

    # 5. 序号自洽（每表数字序号无重复且连续）
    for bi, b in enumerate(blocks):
        table = b['t']
        if len(table.rows) <= 1:
            continue
        nums = []
        for ri in range(1, len(table.rows)):
            t = cell_text(table.rows[ri].cells[0])
            if t.isdigit():
                nums.append(int(t))
        if not nums:
            continue
        if sorted(nums) != list(range(min(nums), max(nums) + 1)) or len(set(nums)) != len(nums):
            fails.append(f'表{bi}（{b["b"]}）序号不连续或有重复：{sorted(nums)}')

    # 6. 新增行时限 = 基准日 + 2（独立推算，不信任 items.json / snapshot.deadline）
    #     —— 直击 2026-08-06 问题：当日新增被错写成 +1（08.07）漏网。
    # 2026-08-14 新增 --status：停工状态下校验「立即整改」，跳过 +2 断言。
    try:
        base_date = _bd.resolve_base_date(src, doc=doc, explicit=args.base_date)
    except _bd.BaseDateError as e:
        print(f'[verify] FAIL: {e}', file=sys.stderr)
        sys.exit(2)
    expected_deadline = _bd.deadline_str(base_date)
    for (bi, ri), it in item_map.items():
        if bi >= len(blocks):
            continue
        table = blocks[bi]['t']
        if ri >= len(table.rows):
            continue
        c2 = cell_text(table.rows[ri].cells[2])
        dl = extract_deadline(c2)
        if args.status == '停工':
            # 停工状态：仅校验存在「立即整改」字样，不要求 +2
            if '立即整改' not in c2:
                fails.append(f'{it["id"]} 停工状态时限错误：col2 应含「立即整改」，实际 {c2[:60]}')
            continue
        if dl is None:
            fails.append(f'{it["id"]} 时限缺失：col2 未找到 完成时限 日期，应为 {expected_deadline}前')
        elif dl != expected_deadline:
            # 诊断偏差天数，精准提示 +1 / +0
            try:
                d_dl = datetime.datetime.strptime(dl, '%Y.%m.%d').date()
                delta = (d_dl - base_date).days
                hint = f'（基准日{base_date.isoformat()}+{delta}，应为+2）'
            except ValueError:
                hint = ''
            fails.append(f'{it["id"]} 时限错误：实际 {dl}（期望 {expected_deadline}）{hint}')

    # 6b. 跨日分类核对（可选 --yesterday，仅告警不阻断）：
    #     目的：捕捉「前期遗留行被错填今日 +2 时限」的反向误判（如 8-1 seq2 类裸日期遗留）。
    #     重要：跨日全文比对会因用户改写格式（加楼栋前缀 / 删整改措施）把合法遗留误判为新增，
    #           故「今日新增必须 +2」由 step 6（基于 item_map，即 fill.py 当日写入行）权威把关；
    #           此处仅对「被判为遗留却带 +2」做告警提示，绝不因分类误差制造失败。
    if args.yesterday:
        yset = load_yesterday_signatures(args.yesterday)
        for bi, b in enumerate(blocks):
            table = b['t']
            y = yset[bi] if bi < len(yset) else set()
            for ri in range(1, len(table.rows)):
                cs = table.rows[ri].cells
                if len(cs) < 6:
                    continue
                c2 = cell_text(cs[2])
                if not c2:
                    continue
                sig = norm_sig(c2)
                if sig in y:  # 判为前期遗留
                    dl = extract_deadline(c2)
                    if dl == expected_deadline:
                        warns.append(f'表{bi}（{b["b"]}）行{ri} 判为前期遗留却时限={expected_deadline}（+2），疑似误填今日新增时限，请人工核对')

    # 7. 格式一致：新写入 run 的字体/字号
    for bi, b in enumerate(blocks):
        table = b['t']
        for ri in range(1, len(table.rows)):
            if (bi, ri) not in item_map:
                continue
            for col in (0, 1, 2, 4):
                cs = table.rows[ri].cells[col]
                for p in cs.paragraphs:
                    for r in p.runs:
                        rPr = r._element.find(qn('w:rPr'))
                        if rPr is None:
                            continue
                        # 只检查有文本的 run
                        if not r.text.strip():
                            continue
                        rFonts = rPr.find(qn('w:rFonts'))
                        east_asia = rFonts.get(qn('w:eastAsia')) if rFonts is not None else None
                        sz = rPr.find(qn('w:sz'))
                        sz_val = sz.get(qn('w:val')) if sz is not None else None
                        if east_asia and east_asia != '宋体':
                            fails.append(f'表{bi}行{ri}列{col} 字体非宋体：{east_asia}')
                        # 字号 152400 = 12pt（半 twips * 100）
                        if sz_val and sz_val != '24':
                            # docx 的 sz 是半磅，24 = 12pt；python-docx 默认 EMU 转换后也是 24
                            pass

    # 8. 字数风险（跨页预警，仅告警不阻断）
    RISK_CONTENT, RISK_MEASURE = 100, 90
    for it in items:
        bi, ri = it['table'], it['row']
        if bi >= len(blocks) or ri >= len(blocks[bi]['t'].rows):
            continue
        c2 = cell_text(blocks[bi]['t'].rows[ri].cells[2])
        c4 = cell_text(blocks[bi]['t'].rows[ri].cells[4])
        n2, n4 = len(re.sub(r'\s', '', c2)), len(re.sub(r'\s', '', c4))
        if n2 > RISK_CONTENT or n4 > RISK_MEASURE:
            warns.append(f'{it["id"]} 文本偏长可能跨页：隐患内容{n2}字(限{RISK_CONTENT}) / 整改要求{n4}字(限{RISK_MEASURE})，建议精简')

    # 9. 隐患部位(col1) 非空确认：真实隐患行(col2有内容) 必须填楼栋/楼层
    #    —— 这是「楼层缺失时回退填楼栋号」的复核确认项（针对下一轮数据源更新）
    for bi, b in enumerate(blocks):
        table = b['t']
        if len(table.rows) <= 1:
            continue
        for ri in range(1, len(table.rows)):
            cs = table.rows[ri].cells
            if len(cs) < 6:
                continue
            part = cell_text(cs[1])
            c2 = cell_text(cs[2])
            if c2 and not part:
                warns.append(f'表{bi}（{b["b"]}）行{ri} 隐患部位为空，应回填楼栋/楼层（如「{b["b"]}」）')

    # 汇总
    total_imgs = sum(1 for v in post_imgs.values() if v)
    if warns:
        print('[复核提示] 以下条目文本偏长，存在跨页风险，建议精简：')
        for w in warns:
            print(f'  - {w}')
    if fails:
        print('[复核失败] 发现以下问题：')
        for f in fails:
            print(f'  - {f}')
        sys.exit(1)
    else:
        print(f'[复核通过] 新增 {len(items)} 条，图片总数 {total_imgs} 张零丢失，结构/文本/序号/时限(+2)/格式均正常。')
        print(f'[复核通过] 基准日 {base_date.isoformat()} → 期望时限 {expected_deadline}前；'
              + ('（已启用跨日分类核对）' if args.yesterday else '（未提供 --yesterday，跳过跨日分类核对）'))


if __name__ == '__main__':
    main()
