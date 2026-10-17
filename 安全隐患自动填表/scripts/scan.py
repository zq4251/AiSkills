#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患自动填表 · 扫描脚本（只读）
识别 docx 中两类待填行：
  A. 隐患内容列有文字，但序号/整改要求列为空（常规）。
  B. 隐患内容列为空，但 col3 隐患图片存在 → **只提取图片字节供人工查看，
     隐患描述一律标【待填】**。
输出 JSON 供主 Agent 生成三段式内容。

⚠ 2026-10-09 禁读图（唯一真源 = `监理日志日常流水线/§0启动契约.md` 判例表 C-23）：
   场景 B **不再 OCR、不再多模态读图**。原 `ocr_image.py`（腾讯云 OCR）已删除，
   图片提取能力由 `cell_image.py` 承接（只碰字节、不解析内容）。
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
import cell_image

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

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
}

# 楼栋以表格上方段落为权威
BLDG_RE = re.compile(r'楼栋[:：]\s*([^\s\u3000]+)')
# 先剥离楼栋 token，避免“8-2”被误当楼层
BLDG_TOKEN_RE = re.compile(r'\d+(?:-\d+)?\s*#?\s*号?楼?')
# 楼层匹配：支持中文/阿拉伯数字 + 层/F/楼层，支持“负/地下”
FLOOR_RE = re.compile(r'(负|地下)?([一二三四五六七八九十百千万]{1,5}|\d{1,2})\s*(层|F|楼层)')
# 特殊位置（无楼层概念）
SPECIAL_PART = {
    '地下室': '地下室',
    '屋面': '屋面',
    '屋顶': '屋面',
    '基坑': '基坑',
    '外架': '外架作业面',
}

CN_NUM = {
    '0': '零', '1': '一', '2': '二', '3': '三', '4': '四',
    '5': '五', '6': '六', '7': '七', '8': '八', '9': '九',
    '10': '十',
}


def arabic_to_chinese(num_str: str) -> str:
    """简单阿拉伯数字（1-99）转中文。"""
    n = int(num_str)
    if n <= 10:
        return CN_NUM[str(n)]
    if n < 20:
        return '十' + (CN_NUM[str(n % 10)] if n % 10 else '')
    tens, ones = divmod(n, 10)
    return CN_NUM[str(tens)] + '十' + (CN_NUM[str(ones)] if ones else '')


def parse_date_from_filename(name: str, doc=None) -> datetime.date:
    """基准日（委托 `_lib/base_date.py` 唯一实现）。

    优先级：文档表头日期 > 文件名 MM.DD > `BaseDateError`（**禁止静默回退今天**）。
    2026-10-17 统一：原实现「文件名 → 今天」已废弃（手册 v2.0 缺口②）。
    """
    try:
        return _bd.resolve_base_date(name, doc=doc)
    except _bd.BaseDateError as e:
        print(f'[scan] FAIL: {e}', file=sys.stderr)
        sys.exit(2)


def cell_text(c):
    return c.text.strip()


def cell_md5(c):
    return hashlib.md5(c.text.encode('utf-8')).hexdigest()


def cell_has_image(c):
    return len(c._tc.findall('.//' + qn('w:drawing'))) > 0


def get_building_blocks(doc):
    """返回 [(楼栋名, table)]，按文档顺序。表0 为封面时跳过（从表1挂载）。"""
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


def extract_floor(raw: str, building: str) -> tuple:
    """
    从原始描述提取楼层/作业面。
    返回 (part_value, source)
    source: regex / special / none
    """
    # 1. 特殊位置
    for key, value in SPECIAL_PART.items():
        if key in raw:
            return value, 'special'

    # 2. 剥离楼栋 token 后再匹配楼层
    text_no_bldg = BLDG_TOKEN_RE.sub('', raw)
    m = FLOOR_RE.search(text_no_bldg)
    if m:
        prefix = m.group(1) or ''
        num = m.group(2)
        if num.isdigit():
            cn = arabic_to_chinese(num)
        else:
            cn = num
        return prefix + cn + '层', 'regex'

    # 3. 未识别
    return '', 'none'


def classify(raw: str) -> str:
    """粗略分类，用于提示和校验。"""
    r = raw.lower()
    if any(k in r for k in ['电缆', '电线', '线缆', '绝缘', '电箱', '拖']):
        return '用电类'
    if any(k in r for k in ['垃圾', '杂物', '材料', '积水', '截水', '防汛', '沙袋']):
        if any(k in r for k in ['积水', '截水', '防汛', '沙袋', '淹水']):
            return '积水防汛类'
        return '杂物垃圾类'
    if any(k in r for k in ['防护', '围挡', '临边', '洞口', '电梯井', '脚手架', '架体']):
        return '防护类'
    return '其他'


def is_locked(docx_path: str) -> bool:
    base = os.path.basename(docx_path)
    lock_file = os.path.join(os.path.dirname(docx_path), '~$' + base)
    return os.path.exists(lock_file)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--out', '-o', default=None, help='输出 JSON 路径（默认进中转目录）')
    ap.add_argument('--workdir', '-w', default=None,
                    help='中转目录，默认 源文件目录/.process/<时间戳>/；所有中间产物落入此处，源目录不堆积')
    ap.add_argument('--deadline', default=None, help='完成时限，如 2026.08.02')
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    # 中转目录：所有中间产物（pending.json / 场景B图片字节）默认落入此处，源目录保持干净
    if args.workdir:
        workdir = os.path.abspath(args.workdir)
    else:
        stamp = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
        workdir = os.path.join(os.path.dirname(src), '.process', stamp)
    os.makedirs(workdir, exist_ok=True)
    out = args.out or os.path.join(workdir, os.path.basename(src) + '.pending.json')

    doc = Document(src)
    file_date = parse_date_from_filename(src, doc=doc)
    if args.deadline:
        deadline = args.deadline
    else:
        deadline = _bd.deadline_str(file_date)   # 基准日 + 2（唯一实现）

    blocks = get_building_blocks(doc)

    tables_info = []
    pending = []
    warnings = []
    img_by_cell = {}
    cell_md5_map = {}
    table_shape = []

    seen_raw = {}  # building -> {raw -> first_id}

    for bi, b in enumerate(blocks):
        building = b['b']
        table = b['t']
        rows = len(table.rows)
        cols = len(table.columns)
        table_shape.append([rows, cols])

        # 记录该表已有序号的最大值
        seqs = []
        for ri in range(1, rows):
            cs = table.rows[ri].cells
            if len(cs) < 6:
                continue
            s = cell_text(cs[0])
            if s.isdigit():
                seqs.append(int(s))
        max_seq = max(seqs) if seqs else 0

        tables_info.append({
            'idx': bi,
            'building': building,
            'rows': rows,
            'max_seq': max_seq,
        })

        next_seq = max_seq
        pending_in_table = []

        for ri in range(1, rows):
            cs = table.rows[ri].cells
            if len(cs) < 6:
                continue
            c0 = cell_text(cs[0])
            c1 = cell_text(cs[1])
            c2 = cell_text(cs[2])
            c4 = cell_text(cs[4])
            img_h = 1 if cell_has_image(cs[3]) else 0
            img_a = 1 if cell_has_image(cs[5]) else 0
            img_by_cell[f'{bi}-{ri}-3'] = img_h
            img_by_cell[f'{bi}-{ri}-5'] = img_a
            # 记录每个单元格文本 md5，用于写后复核非目标单元格未动
            for ci in range(6):
                cell_md5_map[f'{bi}-{ri}-{ci}'] = cell_md5(cs[ci])

            # 判定待填行：col2 有字，col0 空，col4 空
            if c2 and not c0 and not c4:
                next_seq += 1
                floor, floor_source = extract_floor(c2, building)
                cat = classify(c2)
                item_id = f'T{bi}R{ri}'

                # 重复检测（同楼栋内）
                dup_of = None
                if c2 in seen_raw.setdefault(building, {}):
                    dup_of = seen_raw[building][c2]
                    warnings.append(f'{item_id} 与 {dup_of} 描述完全重复，请据图片区分具体部位/楼层')
                else:
                    seen_raw[building][c2] = item_id

                if floor_source == 'none':
                    warnings.append(f'{item_id}（{building}）未识别楼层，隐患部位已留空待人工核对')

                if not img_h:
                    warnings.append(f'{item_id}（{building}）隐患图片列无图，需补拍')

                # 楼栋冲突校验
                bldg_in_text = BLDG_TOKEN_RE.search(c2)
                if bldg_in_text:
                    txt_bldg = bldg_in_text.group(0)
                    # 简单判断：如果文本里出现“X号楼”且与表头楼栋明显不同
                    if '号楼' in txt_bldg and txt_bldg.replace('号楼', '') not in building and building not in txt_bldg:
                        warnings.append(f'{item_id} 描述中的楼栋“{txt_bldg}”与表头“{building}”不一致，未改归属请人工核对')

                item = {
                    'id': item_id,
                    'table': bi,
                    'row': ri,
                    'building': building,
                    'raw': c2,
                    'floor': floor,
                    'floor_source': floor_source,
                    'next_seq': next_seq,
                    'category': cat,
                    'img_hazard': img_h,
                    'img_after': img_a,
                    'dup_of': dup_of,
                }
                pending.append(item)
                pending_in_table.append(item)

            # 判定待填行 B：col2 空，但 col3 隐患图片存在
            # ⚠ 2026-10-09 禁读图（§0启动契约.md C-23）：只提取图片字节供人工查看，
            #   不再 OCR / 不再多模态读图，隐患描述一律标【待填】。
            elif not c2 and img_h:
                next_seq += 1
                item_id = f'T{bi}R{ri}'

                # 仅提取图片（不解析内容）
                img_path = ''
                res = cell_image.extract_cell_image(doc, b['t'], ri, 3)
                if res:
                    blob, ctype = res
                    img_path = cell_image.save_image(blob, ctype, workdir)

                warnings.append(
                    f'{item_id}（{building}）col2 为空但含隐患图片；'
                    f'已提取图片至 {img_path or "(无)"}，'
                    f'隐患描述标【待填】供人工补（禁读图，见 §0 C-23）'
                )

                item = {
                    'id': item_id,
                    'table': bi,
                    'row': ri,
                    'building': building,
                    'raw': '',
                    'img_path': img_path,
                    'floor': '',
                    'floor_source': 'none',
                    'next_seq': next_seq,
                    'seq': next_seq,
                    'category': '待定',
                    'img_hazard': img_h,
                    'img_after': img_a,
                    '待填': ['隐患描述', '隐患部位', '整改要求'],
                }
                pending.append(item)
                pending_in_table.append(item)

        # 如果该表有待填行，确保序号连续（理论上 next_seq 已正确）
        if pending_in_table:
            expected = list(range(max_seq + 1, max_seq + 1 + len(pending_in_table)))
            actual = [it['next_seq'] for it in pending_in_table]
            if expected != actual:
                warnings.append(f'表{bi}（{building}）序号计算异常：期望{expected}，实际{actual}')

    result = {
        'src': src,
        'file_date': file_date.isoformat(),
        'deadline': deadline,
        'locked_by_word': is_locked(src),
        'tables': tables_info,
        'pending': pending,
        'warnings': warnings,
        'snapshot': {
            'img_by_cell': img_by_cell,
            'cell_md5': cell_md5_map,
            'table_shape': table_shape,
        },
    }

    os.makedirs(os.path.dirname(out) if os.path.dirname(out) else '.', exist_ok=True)
    with open(out, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f'[scan] 发现 {len(pending)} 条待填行，{len(warnings)} 条告警')
    print(f'[scan] 输出: {out}')
    print(f'[scan] 中转目录: {workdir}')
    if is_locked(src):
        print('[scan] ⚠ Word 可能正占用该文件，写入前请先关闭 Word。')


if __name__ == '__main__':
    main()
