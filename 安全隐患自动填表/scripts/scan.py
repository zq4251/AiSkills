#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患自动填表 · 扫描脚本（只读）
识别 docx 中两类待填行：
  A. 隐患内容列有文字，但序号/整改要求列为空（常规）。
  B. 隐患内容列为空，但 col3 隐患图片存在（水印图片，需 OCR/人工读取）。
输出 JSON 供主 Agent 生成三段式内容。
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
import ocr_image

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


def parse_date_from_filename(name: str) -> datetime.date:
    m = re.search(r'(\d{1,2})\.(\d{1,2})', os.path.basename(name))
    if m:
        return datetime.date(2026, int(m.group(1)), int(m.group(2)))
    return datetime.date.today()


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
    # 中转目录：所有中间产物（pending.json / 提取的水印图）默认落入此处，源目录保持干净
    if args.workdir:
        workdir = os.path.abspath(args.workdir)
    else:
        stamp = datetime.datetime.now().strftime('%Y%m%d-%H%M%S')
        workdir = os.path.join(os.path.dirname(src), '.process', stamp)
    os.makedirs(workdir, exist_ok=True)
    out = args.out or os.path.join(workdir, os.path.basename(src) + '.pending.json')

    file_date = parse_date_from_filename(src)
    if args.deadline:
        deadline = args.deadline
    else:
        deadline_dt = file_date + datetime.timedelta(days=2)
        deadline = deadline_dt.strftime('%Y.%m.%d')

    doc = Document(src)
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

            # 判定待填行 B：col2 空，但 col3 隐患图片存在 → 尝试 OCR 水印
            elif not c2 and img_h:
                next_seq += 1
                item_id = f'T{bi}R{ri}'

                # 提取图片并尝试 OCR
                raw_ocr = ''
                img_path = ''
                is_wm = False
                extracted = ''
                ocr_avail = False
                ocr_err = ''
                res = ocr_image.extract_cell_image(doc, b['t'], ri, 3)
                if res:
                    blob, ctype = res
                    img_path = ocr_image.save_image(blob, ctype, workdir)
                    raw_ocr, ocr_avail, ocr_err = ocr_image.try_tencentcloud_ocr(img_path)
                    is_wm = ocr_image.is_watermark(raw_ocr)
                    extracted = ocr_image.extract_hazard_line(raw_ocr)

                raw_text = extracted or raw_ocr
                floor, floor_source = extract_floor(raw_text, building)
                cat = classify(raw_text)

                # 水印楼栋与表头楼栋冲突校验
                if raw_text:
                    bldg_in_text = BLDG_TOKEN_RE.search(raw_text)
                    if bldg_in_text:
                        txt_bldg = bldg_in_text.group(0)
                        if '号楼' in txt_bldg and txt_bldg.replace('号楼', '') not in building and building not in txt_bldg:
                            warnings.append(f'{item_id} 水印/图片文字中的楼栋“{txt_bldg}”与表头“{building}”不一致，未改归属请人工核对')

                if not ocr_avail:
                    warnings.append(f'{item_id}（{building}）col2为空且含隐患图片，但 tencentcloud-ocr 未配置（{ocr_err}），已提取图片至 {img_path or "(无)"}，需 Agent/人工读取水印后生成内容')
                elif not is_wm:
                    warnings.append(f'{item_id}（{building}）col2为空且含隐患图片，OCR 未识别到有效水印隐患文本，需人工填写')
                elif not extracted:
                    warnings.append(f'{item_id}（{building}）识别到水印但未能提取“施工内容/隐患/问题”字段，需人工核对')
                else:
                    warnings.append(f'{item_id}（{building}）已从水印提取隐患描述：{extracted}')

                if floor_source == 'none' and raw_text:
                    warnings.append(f'{item_id}（{building}）未识别楼层，隐患部位已留空待人工核对')

                item = {
                    'id': item_id,
                    'table': bi,
                    'row': ri,
                    'building': building,
                    'raw': raw_text,
                    'ocr_text': raw_ocr,
                    'img_path': img_path,
                    'is_watermark': is_wm,
                    'extracted_hazard': extracted,
                    'ocr_available': ocr_avail,
                    'ocr_error': ocr_err,
                    'floor': floor,
                    'floor_source': floor_source,
                    'next_seq': next_seq,
                    'seq': next_seq,
                    'category': cat,
                    'img_hazard': img_h,
                    'img_after': img_a,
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
