#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
隐患图片映射插入 · 审查角色（收口前质检闸门）

在 insert_pics.py 之后、finalize.py 之前执行，独立审查：
  1. 插入完整性：_match.json 声明的每张图是否真实存在于目标格 col3
  2. 内容完整性：有图行的 隐患内容(col2)/整改要求(col4) 是否为空（重点：新增行通常未填）
  3. 楼栋归属复核：图片所在表 vs 图片解析楼栋 是否一致（L1 复核）
  4. 待补全项：_待补全.json 汇总（未处理项必须人工处理后才能收口）
  5. 跨页保护复核：所有明细行是否已有 cantSplit

输出：
  <workdir>/_审查报告.md  （人类可读，交给用户/总监审阅）
  <workdir>/_审查结果.json （机器可读）

用法：
    python review_pics.py --docx <workdir>/_工作.docx \
        --scan <workdir>/_scan.json --match <workdir>/_match.json \
        --pending <workdir>/_待补全.json [--workdir DIR] [--out-md PATH]

结论约定：
  verdict = PASS  → 可收口
  verdict = REVIEW → 存在「隐患内容/整改要求未填」等需人工/填表流程补全，处理后重审
  verdict = FAIL  → 存在插入失败/楼栋错配等硬伤，禁止收口
"""
import argparse
import json
import os
import re
import sys

from docx import Document
from docx.oxml.ns import qn


def load_json(p):
    with open(p, 'r', encoding='utf-8') as f:
        return json.load(f)


def block_bldg_of_table(doc, tbl):
    """从表前的「楼栋：X」段落反查块归属楼栋。"""
    body_children = list(doc.element.body)
    idx = body_children.index(tbl._tbl)
    for j in range(idx - 1, max(-1, idx - 6), -1):
        if body_children[j].tag == qn('w:p'):
            from docx.text.paragraph import Paragraph
            txt = Paragraph(body_children[j], doc).text.strip()
            if txt.startswith('楼栋：'):
                m = re.search(r'楼栋：([^\s　]+)', txt)
                return m.group(1) if m else ''
    return ''


def normalize_bldg_name(name: str) -> str:
    n = name.strip()
    if n == '运动场' or '室外' in n:
        return '室外及其他区域'
    m = re.search(r'8\s*-\s*([1-5])', n)
    if m:
        return f'8-{m.group(1)}'
    m = re.search(r'([3-9])\s*[#＃]?\s*号?\s*楼?', n)
    if m:
        return f'{m.group(1)}#'
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--docx', required=True, help='insert 产出的 _工作.docx 路径')
    ap.add_argument('--scan', required=True, help='_scan.json')
    ap.add_argument('--match', required=True, help='_match.json')
    ap.add_argument('--pending', required=True, help='_待补全.json')
    ap.add_argument('--workdir', '-w', default=None)
    ap.add_argument('--pics-dir', default=None, help='隐患图片目录（完整性对账用；缺省从 scan.json 推断）')
    ap.add_argument('--seen', default=None, help='pic_seen.json 路径（完整性对账用；缺省 workdir/pic_seen.json）')
    ap.add_argument('--out-md', default=None, help='审查报告输出路径')
    ap.add_argument('--out-json', default=None, help='审查结果输出路径')
    args = ap.parse_args()

    docx_path = os.path.abspath(args.docx)
    workdir = args.workdir or os.path.dirname(docx_path)
    os.makedirs(workdir, exist_ok=True)
    out_md = args.out_md or os.path.join(workdir, '_审查报告.md')
    out_json = args.out_json or os.path.join(workdir, '_审查结果.json')

    doc = Document(docx_path)
    scan = load_json(args.scan)
    match = load_json(args.match).get('items', [])
    # 待补全全集：原始 _待补全.json（含 L0 拦截）与 _待补全_剩余.json 合并，用于对账识别被拦截图
    pending_full = []
    try:
        pending_full += load_json(args.pending)
    except Exception:
        pass
    # 剩余待补全：insert 已输出的新快照优先；无则回退 match 阶段旧快照
    rem_path = os.path.join(os.path.dirname(os.path.abspath(args.pending)), '_待补全_剩余.json')
    if os.path.exists(rem_path):
        pending = load_json(rem_path)
        pending_src = '_待补全_剩余.json'
    else:
        pending = load_json(args.pending)
        pending_src = os.path.basename(args.pending)

    issues = []      # 每条 issue: {level: FAIL/REVIEW, type, table, row, msg}
    ok_count = 0

    # 表归属映射：表索引 → 块楼栋
    table_bldg = {}
    for ti in range(1, len(doc.tables)):
        table_bldg[ti] = normalize_bldg_name(block_bldg_of_table(doc, doc.tables[ti]))

    # ---- 0. 插入总量对账：docx col3 图片数 vs 模板原始图数 + 应插数 ----
    # 模板原始 col3 图数 = 原始 docx 的图（从 scan 中不可得，这里改为：比对 scan 中所有图片
    # 的 MD5 是否在 docx 中出现——用文件字节哈希不可行，改为计数对账：
    # docx col3 图数 ≥ 模板块数（表1~5 至少各 1）+ 已插入数 由下方逐项校验兜底。
    docx_img_total = 0
    for ti in range(1, len(doc.tables)):
        for row in doc.tables[ti].rows:
            if len(row.cells) > 3:
                docx_img_total += len(row.cells[3]._tc.findall('.//' + qn('w:drawing')))
    scan_pic_count = len(scan.get('pics', {}).get('pics', [])) if isinstance(scan.get('pics'), dict) else 0

    # ---- 1. 插入完整性 ----
    # 1a. match 声明项
    for item in match:
        pic = item['pic']
        bi, ri = item['block_idx'], item['row_idx']
        ti = bi + 1
        if ti >= len(doc.tables):
            issues.append({'level': 'FAIL', 'type': 'missing_table', 'table': ti, 'row': ri,
                           'msg': f'匹配声明表{ti} 不存在（图片 {pic["filename"]}）'})
            continue
        tbl = doc.tables[ti]
        if ri >= len(tbl.rows):
            issues.append({'level': 'FAIL', 'type': 'missing_row', 'table': ti, 'row': ri,
                           'msg': f'匹配声明行{ri} 不存在（图片 {pic["filename"]}）'})
            continue
        cell = tbl.rows[ri].cells[3]
        has_img = len(cell._tc.findall('.//' + qn('w:drawing'))) > 0
        if not has_img:
            issues.append({'level': 'FAIL', 'type': 'img_not_inserted', 'table': ti, 'row': ri,
                           'msg': f'图片 {pic["filename"]} 声明已插但 col3 无图'})
        else:
            ok_count += 1

    # 1b. 待补全已处理项的落格对账：_match.json 可能为空（全部经待补全路径），
    #     用「有图且内容为空的新增行」计数反推是否漏插 —— 由下方内容完整性统一覆盖。

    # ---- 2. 内容完整性（有图行，隐患内容/整改要求为空）----
    for ti in range(1, len(doc.tables)):
        tbl = doc.tables[ti]
        for ri in range(1, len(tbl.rows)):
            cs = tbl.rows[ri].cells
            if len(cs) < 6:
                continue
            has3 = len(cs[3]._tc.findall('.//' + qn('w:drawing'))) > 0
            if not has3:
                continue
            c2 = cs[2].text.strip()
            c4 = cs[4].text.strip()
            part = cs[1].text.strip()
            bldg = table_bldg.get(ti, '?')
            if not c2:
                issues.append({'level': 'REVIEW', 'type': 'content_empty', 'table': ti, 'row': ri,
                               'msg': f'[{bldg}] 行{ri}（部位 {part or "?"}）有图但隐患内容(col2)为空'})
            if not c4:
                issues.append({'level': 'REVIEW', 'type': 'measure_empty', 'table': ti, 'row': ri,
                               'msg': f'[{bldg}] 行{ri}（部位 {part or "?"}）有图但整改要求(col4)为空'})

    # ---- 3. 楼栋归属复核（L1）----
    for item in match:
        pic = item['pic']
        bi, ri = item['block_idx'], item['row_idx']
        ti = bi + 1
        expect_bldg = pic.get('bldg') or ''
        actual_bldg = table_bldg.get(ti, '')
        if expect_bldg and actual_bldg and expect_bldg != actual_bldg:
            issues.append({'level': 'FAIL', 'type': 'bldg_mismatch', 'table': ti, 'row': ri,
                           'msg': f'图片楼栋 {expect_bldg} ≠ 所在表楼栋 {actual_bldg}（{pic["filename"]}）'})

    # ---- 3.5 内容正确性检查（跳出条件-1：序号/楼层/隐患内容/图片/图片格式/整改要求）----
    # 目标日期：从文件名解析清单日期（兼容 08.12 / 8月12日 / 2026年8月12日）
    fn_date = None
    import datetime as _dt
    base_name = os.path.basename(docx_path)
    m_date2 = re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})日', base_name)
    if m_date2:
        fn_date = f'{int(m_date2.group(1))}年{int(m_date2.group(2))}月{int(m_date2.group(3))}日'
    else:
        m_date3 = re.search(r'(\d{1,2})[.月](\d{1,2})', base_name)
        if m_date3:
            now = _dt.date.today()
            mon, day = int(m_date3.group(1)), int(m_date3.group(2))
            year = now.year
            if (mon, day) > (now.month, now.day):
                year -= 1
            fn_date = f'{year}年{mon}月{day}日'

    # 序号连续性检查：每个楼栋块内序号应从 1 开始且连续
    for ti in range(1, len(doc.tables)):
        tbl = doc.tables[ti]
        bldg = table_bldg.get(ti, '?')
        seqs = []
        for ri in range(1, len(tbl.rows)):
            txt = tbl.rows[ri].cells[0].text.strip()
            mm = re.search(r'\d+', txt)
            seqs.append((ri, int(mm.group()) if mm else None))
        data_seq = [s for r, s in seqs if s is not None]
        if data_seq:
            expect = list(range(1, len(data_seq) + 1))
            if data_seq != expect:
                issues.append({'level': 'REVIEW', 'type': 'seq_not_continuous', 'table': ti, 'row': None,
                               'msg': f'[{bldg}] 序号应为 {expect} 实际 {data_seq}'})
        # 序号缺失（无数字）
        for ri, s in seqs:
            if s is None:
                issues.append({'level': 'REVIEW', 'type': 'seq_missing', 'table': ti, 'row': ri,
                               'msg': f'[{bldg}] 行{ri} 序号为空'})

    # 楼层检查：数据行部位(col1)不应为空
    for ti in range(1, len(doc.tables)):
        tbl = doc.tables[ti]
        bldg = table_bldg.get(ti, '?')
        for ri in range(1, len(tbl.rows)):
            cs = tbl.rows[ri].cells
            if len(cs) < 6:
                continue
            part = cs[1].text.strip()
            if not part:
                issues.append({'level': 'REVIEW', 'type': 'part_empty', 'table': ti, 'row': ri,
                               'msg': f'[{bldg}] 行{ri} 隐患部位(col1)为空'})

    # 图片格式检查：col3 图片应为 6×5cm（横向），居中对齐
    for ti in range(1, len(doc.tables)):
        tbl = doc.tables[ti]
        for ri in range(1, len(tbl.rows)):
            cs = tbl.rows[ri].cells
            if len(cs) < 6:
                continue
            cell = cs[3]
            drawings = cell._tc.findall('.//' + qn('w:drawing'))
            if not drawings:
                continue
            for d in drawings:
                for ext in d.findall('.//' + qn('wp:extent')):
                    cx = int(ext.get('cx')) / 914400 * 2.54
                    cy = int(ext.get('cy')) / 914400 * 2.54
                    if abs(cx - 6.0) > 0.05 or abs(cy - 5.0) > 0.05:
                        issues.append({'level': 'REVIEW', 'type': 'img_size_bad', 'table': ti, 'row': ri,
                                       'msg': f'[{table_bldg.get(ti,"?")}] 行{ri} 图片尺寸 {cx:.2f}x{cy:.2f}cm ≠ 6×5cm'})

    # ---- 3.6 格式正确性检查（跳出条件-2：对照 layout_all.py 规范）----
    # 规范：A4 横向 / 表宽≈可用×80% / 列宽权重[1.5,3.0,5.5,6.0,5.5,6.0]cm / 序号列+部位列居中
    # 2a. 页面横向
    for sec in doc.sections:
        pgSz = sec._sectPr.find(qn('w:pgSz'))
        if pgSz is not None:
            orient = pgSz.get(qn('w:orient'))
            w = int(pgSz.get(qn('w:w')) or 0)
            h = int(pgSz.get(qn('w:h')) or 0)
            if orient != 'landscape' and w <= h:
                issues.append({'level': 'REVIEW', 'type': 'not_landscape', 'table': None, 'row': None,
                               'msg': f'页面未转横向（orient={orient} w={w} h={h}）'})
    # 2b. 列宽检查（明细表）
    WEIGHTS_CM = [1.5, 3.0, 5.5, 6.0, 5.5, 6.0]
    for ti in range(1, len(doc.tables)):
        tbl = doc.tables[ti]
        grid = tbl._tbl.find(qn('w:tblGrid'))
        if grid is None:
            continue
        cols = grid.findall(qn('w:gridCol'))
        for i, c in enumerate(cols):
            if i >= len(WEIGHTS_CM):
                break
            wv = int(c.get(qn('w:w')) or 0) / 567  # twips→cm
            if abs(wv - WEIGHTS_CM[i]) > 0.3:
                issues.append({'level': 'REVIEW', 'type': 'col_width_bad', 'table': ti, 'row': None,
                               'msg': f'表{ti} col{i} 宽 {wv:.2f}cm ≠ 规范 {WEIGHTS_CM[i]}cm'})
                break
    # 2c. 序号列/部位列居中
    for ti in range(1, len(doc.tables)):
        tbl = doc.tables[ti]
        for ri in range(1, len(tbl.rows)):
            cs = tbl.rows[ri].cells
            if len(cs) < 2:
                continue
            for ci in (0, 1):
                cell = cs[ci]
                # 段落水平居中
                center_ok = False
                for p in cell.paragraphs:
                    if p.alignment is not None and 'CENTER' in str(p.alignment):
                        center_ok = True
                if not center_ok:
                    issues.append({'level': 'REVIEW', 'type': 'not_center', 'table': ti, 'row': ri,
                                   'msg': f'表{ti} 行{ri} col{ci} 未水平居中'})
                    break
            else:
                continue
            break

    # ---- 3.7 日期正确性检查（跳出条件-3）----
    if fn_date:
        # 3a. 明细块标题日期 = 清单日期
        for p in doc.paragraphs:
            t = p.text.strip()
            if t.startswith('楼栋：'):
                dm = re.search(r'日期：([^\s　]+)', t)
                if dm and dm.group(1) != fn_date:
                    issues.append({'level': 'REVIEW', 'type': 'date_block_wrong', 'table': None, 'row': None,
                                   'msg': f'块标题日期 {dm.group(1)} ≠ 清单日期 {fn_date}'})
        # 3b. 封面巡查日期 = 清单日期
        t0 = doc.tables[0]
        row1 = t0.rows[1].cells[1].text.strip()
        if row1 and row1 != fn_date:
            issues.append({'level': 'REVIEW', 'type': 'date_cover_wrong', 'table': 0, 'row': 1,
                           'msg': f'封面巡查日期 {row1} ≠ 清单日期 {fn_date}'})
        # 3c. 封面汇总标题日期 = 清单日期
        for ri in range(len(t0.rows)):
            txt = t0.rows[ri].cells[0].text.strip()
            cm = re.search(r'（(\d{4}年\d{1,2}月\d{1,2}日)）', txt)
            if cm and cm.group(1) != fn_date:
                issues.append({'level': 'REVIEW', 'type': 'date_summary_wrong', 'table': 0, 'row': ri,
                               'msg': f'封面汇总标题日期 {cm.group(1)} ≠ 清单日期 {fn_date}'})
        # 3d. 报表编号日期 = 清单日期（YYYYMMDD）
        fn_compact = ''
        try:
            d_obj = _dt.datetime.strptime(fn_date.replace('年', '-').replace('月', '-').replace('日', ''), '%Y-%m-%d')
            fn_compact = d_obj.strftime('%Y%m%d')
        except Exception:
            pass
        for ri in range(len(t0.rows)):
            txt = t0.rows[ri].cells[0].text.strip()
            bm = re.search(r'(\d{8})', txt)
            if bm and fn_compact and bm.group(1) != fn_compact:
                issues.append({'level': 'REVIEW', 'type': 'date_no_wrong', 'table': 0, 'row': ri,
                               'msg': f'报表编号日期 {bm.group(1)} ≠ 清单日期 {fn_compact}'})
    else:
        issues.append({'level': 'REVIEW', 'type': 'date_unknown', 'table': None, 'row': None,
                       'msg': '无法从文件名解析清单日期，跳过日期检查'})

    # ---- 3.8 分页完整性检查（问题1：每个楼栋块末尾应有换页段 br type=page）----
    # 模板实际结构：换页段位置不固定（8-1/8-2 紧邻表后，8-3/8-5 隔 1~3 空段）；
    # 文档末尾块（后接 sectPr）无需换页。
    body_children = list(doc.element.body)
    for i, el in enumerate(body_children):
        if el.tag == qn('w:p'):
            from docx.text.paragraph import Paragraph as PP3
            p3 = PP3(el, doc)
            t3 = p3.text.strip()
            if t3.startswith('楼栋：'):
                # 向后找该块的表
                tbl_idx = None
                for j in range(i + 1, min(i + 4, len(body_children))):
                    if body_children[j].tag == qn('w:tbl'):
                        tbl_idx = j
                        break
                if tbl_idx is None:
                    continue
                # 表后 4 个元素内找换页段
                found_pb = False
                is_last_block = False
                for k in range(tbl_idx + 1, min(tbl_idx + 5, len(body_children))):
                    nxt = body_children[k]
                    if nxt.tag == qn('w:tbl'):
                        break  # 遇到下一块表，本块无换页
                    if nxt.tag == qn('w:sectPr'):
                        is_last_block = True  # 文档末尾分节符
                        break
                    if nxt.tag == qn('w:p'):
                        has_pb = any(b.get(qn('w:type')) == 'page' for b in nxt.findall('.//' + qn('w:br')))
                        if has_pb:
                            found_pb = True
                            break
                if not found_pb and not is_last_block:
                    issues.append({'level': 'REVIEW', 'type': 'no_pagebreak', 'table': None, 'row': None,
                                   'msg': f'块「{t3[:20]}」表后无换页段（可能与其后区域同页）'})

    # ---- 3.9 字体风格检查（2026-08-12 张谦确认：正文统一 宋体 小四 12pt）----
    # 检查明细行 col1(部位)/col2(内容)/col4(整改要求) 的 run 字体：
    #   中文字体 eastAsia=宋体、西文 ascii/hAnsi=宋体、字号 12pt（小四）
    FONT_NAME_EXPECT = '宋体'
    FONT_SIZE_EXPECT_PT = 12  # 小四
    for ti in range(1, len(doc.tables)):
        tbl = doc.tables[ti]
        bldg = table_bldg.get(ti, '?')
        for ri in range(1, len(tbl.rows)):
            cs = tbl.rows[ri].cells
            if len(cs) < 6:
                continue
            # 仅检查有内容的正文列（col1/col2/col4）
            for ci in (1, 2, 4):
                cell = cs[ci]
                if not cell.text.strip():
                    continue  # 空单元格跳过（如整改要求尚未填）
                bad = []
                for p in cell.paragraphs:
                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        rPr = r._element.find(qn('w:rPr'))
                        rFonts = rPr.find(qn('w:rFonts')) if rPr is not None else None
                        ea = rFonts.get(qn('w:eastAsia')) if rFonts is not None else None
                        sz = rPr.find(qn('w:sz')) if rPr is not None else None
                        sz_val = sz.get(qn('w:val')) if sz is not None else None
                        size_ok = sz_val is not None and int(sz_val) == FONT_SIZE_EXPECT_PT * 2  # sz 是半磅
                        font_ok = ea == FONT_NAME_EXPECT
                        if not font_ok or not size_ok:
                            bad.append((r.text[:6], ea, sz_val))
                if bad:
                    issues.append({'level': 'REVIEW', 'type': 'font_style_bad', 'table': ti, 'row': ri,
                                   'msg': f'[{bldg}] 行{ri} col{ci} 字体不符规范（期望 宋体 小四12pt）：'
                                          f'{len(bad)} 个 run，如 {bad[0]}'})

    # ---- 3.10 图片-清单完整性对账（2026-08-13 张谦确认：防漏加）----
    # 统计当天图片数、已入库数、被拦截图、真漏加图（seen 有记录但清单落点无图）
    recon = {'dir_total': 0, 'in_seen': 0, 'blocked': 0, 'pending_unprocessed': 0,
             'legacy_unverifiable': 0, 'landing_lost': [], 'recon_ok': True}
    pics_dir = args.pics_dir
    if not pics_dir:
        # 从 scan.json 推断（pics 数组含 path 字段）
        sp = scan.get('pics', {}).get('pics', [])
        if sp and sp[0].get('path'):
            pics_dir = os.path.dirname(sp[0]['path'])
    seen_path = args.seen or os.path.join(workdir, 'pic_seen.json')
    seen = {}
    if os.path.exists(seen_path):
        try:
            seen = load_json(seen_path)
        except Exception:
            seen = {}

    if pics_dir and os.path.isdir(pics_dir):
        # 扫描目录全部图片
        dir_pics = []
        for root, _dirs, files in os.walk(pics_dir):
            for fn in files:
                if fn.lower().endswith(('.jpg', '.jpeg', '.png')):
                    dir_pics.append(os.path.join(root, fn))
        recon['dir_total'] = len(dir_pics)
        # 待补全 md5 集合（原始待补全全集，含 L0 拦截）
        pending_md5s = set()
        for p in pending_full:
            m5 = p.get('pic', {}).get('md5')
            if m5:
                pending_md5s.add(m5)
        # seen 库中各图 → 验证落点（声称的 docx + block + row 的 col3 是否有图）
        for fp in dir_pics:
            import hashlib
            h = hashlib.md5()
            try:
                with open(fp, 'rb') as f:
                    for chunk in iter(lambda: f.read(65536), b''):
                        h.update(chunk)
                m5 = h.hexdigest()
            except Exception:
                continue
            fn = os.path.basename(fp)
            if m5 in seen:
                ent = seen[m5]
                if isinstance(ent, str):
                    ent = {'filename': ent, 'legacy': True}
                recon['in_seen'] += 1
                # 落点验证：仅对含落点信息的新格式条目
                claimed_docx = ent.get('docx')
                claimed_block = ent.get('block')
                claimed_row = ent.get('row')
                if ent.get('legacy') or not claimed_docx or claimed_row is None:
                    # 旧记录无落点信息，无法验证（提示 REVIEW，不算 FAIL）
                    recon['legacy_unverifiable'] += 1
                    continue
                if not os.path.exists(claimed_docx):
                    recon['landing_lost'].append(fn)
                    recon['recon_ok'] = False
                    continue
                try:
                    vdoc = Document(claimed_docx)
                    # 对声称 docx 现场解析 表索引→归一化楼栋（不能用当前审查 docx 的映射）
                    v_bldg = {}
                    vti = 0
                    for vt in vdoc.tables[1:]:
                        vti += 1
                        v_bldg[vti] = normalize_bldg_name(block_bldg_of_table(vdoc, vt))
                    # 落点列：col3=隐患图，col5=整改后图（2026-08-13）
                    claimed_col = ent.get('col', 3)
                    found = False
                    for vti, vb in v_bldg.items():
                        if claimed_block and normalize_bldg_name(claimed_block) not in vb:
                            continue
                        if claimed_row < len(vdoc.tables[vti].rows):
                            cs = vdoc.tables[vti].rows[claimed_row].cells
                            if claimed_col < len(cs) and cs[claimed_col]._tc.findall('.//' + qn('w:drawing')):
                                found = True
                                break
                    if not found:
                        recon['landing_lost'].append(fn)
                        recon['recon_ok'] = False
                except Exception:
                    recon['landing_lost'].append(fn)
                    recon['recon_ok'] = False
            elif m5 in pending_md5s:
                recon['blocked'] += 1
            else:
                # 目录有图、未入库、不在待补全 → 可能是刚拍的待处理，或真漏加
                recon['pending_unprocessed'] += 1
        # 真漏加 → FAIL；旧记录无法验证 → REVIEW 提示
        for fn in recon['landing_lost']:
            issues.append({'level': 'FAIL', 'type': 'landing_lost', 'table': None, 'row': None,
                           'msg': f'漏加: {fn} seen 有记录但清单落点无图（中间产物与最终文件脱节）'})
        if recon['landing_lost']:
            recon['recon_ok'] = False
        if recon['legacy_unverifiable'] > 0:
            issues.append({'level': 'REVIEW', 'type': 'legacy_seen', 'table': None, 'row': None,
                           'msg': f'{recon["legacy_unverifiable"]} 张图为旧记录（无落点信息），无法验证是否在清单中，'
                                  f'建议重跑 insert 重建落点'})

    # ---- 3.11 整改后图（_闭合）核对提醒 ----
    # 读 _match_after.json，序号配对（pair_type=seq）逐条发 REVIEW 提醒人工核对
    n_after_seq = 0
    after_manual_list = []
    match_after_path = os.path.join(workdir, '_match_after.json')
    if os.path.exists(match_after_path):
        try:
            after_data = load_json(match_after_path)
        except Exception:
            after_data = {'items': []}
        for item in after_data.get('items', []):
            if item.get('need_manual_verify'):
                n_after_seq += 1
                after_manual_list.append(item)
                issues.append({
                    'level': 'REVIEW', 'type': 'after_seq_manual', 'table': None, 'row': None,
                    'msg': f'整改图序号配对需人工核对: {item["pic"]["filename"]} → '
                           f'{(item.get("block_name") or "?")} 行{item.get("row_idx")} col5（请目检确认图插对行）',
                })

    # ---- 4. 待补全项 ----
    for p in pending:
        issues.append({'level': 'REVIEW', 'type': 'pending_' + p['reason'], 'table': None, 'row': None,
                       'msg': f'待补全: {p["pic"]["filename"]} [{p["reason"]}] {p["msg"]}'})

    # ---- 5. 跨页保护复核 ----
    no_cant = []
    for ti in range(1, len(doc.tables)):
        tbl = doc.tables[ti]
        for ri in range(1, len(tbl.rows)):
            trPr = tbl.rows[ri]._tr.find(qn('w:trPr'))
            if trPr is None or trPr.find(qn('w:cantSplit')) is None:
                no_cant.append(f'表{ti} 行{ri}')
    if no_cant:
        issues.append({'level': 'REVIEW', 'type': 'no_cant_split', 'table': None, 'row': None,
                       'msg': f'{len(no_cant)} 行缺 cantSplit: {no_cant[:5]}'})

    # ---- 汇总 ----
    n_fail = sum(1 for i in issues if i['level'] == 'FAIL')
    n_review = sum(1 for i in issues if i['level'] == 'REVIEW')
    n_content_empty = sum(1 for i in issues if i['type'] in ('content_empty', 'measure_empty'))
    n_font_bad = sum(1 for i in issues if i['type'] == 'font_style_bad')
    n_landing_lost = len(recon.get('landing_lost', []))
    # 按检查组统计
    grp_content = sum(1 for i in issues if i['type'] in
                      ('content_empty', 'measure_empty', 'seq_not_continuous', 'seq_missing',
                       'part_empty', 'img_size_bad'))
    grp_format = sum(1 for i in issues if i['type'] in
                     ('not_landscape', 'col_width_bad', 'not_center', 'no_pagebreak', 'no_cant_split',
                      'font_style_bad'))
    grp_date = sum(1 for i in issues if i['type'].startswith('date_'))
    # 跳出条件：FAIL=0 且 三个检查组全部为 0 且无剩余待补全 且对账通过
    exit_ok = (n_fail == 0 and grp_content == 0 and grp_format == 0 and grp_date == 0
               and len(pending) == 0 and recon.get('recon_ok', True))
    if exit_ok:
        verdict = 'PASS'
    elif n_fail > 0:
        verdict = 'FAIL'
    else:
        verdict = 'REVIEW'

    # ---- 写报告 ----
    lines = []
    lines.append('# 隐患图片映射插入 · 审查报告')
    lines.append('')
    lines.append(f'- 审查对象：`{os.path.basename(docx_path)}`')
    lines.append(f'- 结论：**{verdict}**（FAIL={n_fail} REVIEW={n_review}）')
    lines.append(f'- 跳出条件：FAIL=0 且 内容({grp_content})/格式({grp_format})/日期({grp_date}) 三查全 0 且无剩余待补全')
    lines.append(f'- 插入完整性：{ok_count}/{len(match)} 张（match 声明项）已确认落格；'
                 f'docx col3 图片总数 = {docx_img_total}，目录扫描图片 = {scan_pic_count}')
    lines.append(f'- 待补全来源：{pending_src}（剩余 {len(pending)} 项）')
    lines.append(f'- 内容待填：隐患内容空 {sum(1 for i in issues if i["type"]=="content_empty")} 行，'
                 f'整改要求空 {sum(1 for i in issues if i["type"]=="measure_empty")} 行')
    lines.append(f'- 字体风格：{n_font_bad} 处不符（规范：正文 宋体 小四12pt；涉及 col1/col2/col4）')
    lines.append(f'- 图片-清单对账：目录 {recon.get("dir_total", 0)} 张 → 已入库 {recon.get("in_seen", 0)} 张 '
                 f'→ L0拦截/待补全 {recon.get("blocked", 0)} 张 → 待处理 {recon.get("pending_unprocessed", 0)} 张 '
                 f'→ 旧记录待验 {recon.get("legacy_unverifiable", 0)} 张 → 真漏加 {n_landing_lost} 张'
                 + (' ⚠️' if not recon.get('recon_ok', True) else ' ✓'))
    lines.append(f'- 检查组统计：内容 {grp_content} / 格式 {grp_format} / 日期 {grp_date}')
    lines.append(f'- 整改后图核对：序号配对 {n_after_seq} 张需人工核对（见下方清单）' if n_after_seq
                 else '- 整改后图核对：无序号配对待核对')
    lines.append('')
    if after_manual_list:
        lines.append('## 序号配对需人工核对（整改后图 col5）')
        for it in after_manual_list:
            lines.append(f'- {it["pic"]["filename"]} → {(it.get("block_name") or "?")} 行{it.get("row_idx")} col5')
        lines.append('')
    lines.append('## 待处理项')
    if issues:
        for i, it in enumerate(issues, 1):
            loc = f'表{it["table"]} 行{it["row"]} ' if it['table'] is not None else ''
            lines.append(f'{i}. **[{it["level"]}]** {loc}{it["msg"]}')
    else:
        lines.append('无。')
    lines.append('')
    lines.append('## 处置建议')
    if verdict == 'PASS':
        lines.append('跳出条件全部满足，可执行收口 finalize.py。')
    else:
        lines.append('- 内容待填：调用「安全隐患自动填表」skill 生成三段式隐患内容与整改要求，或人工补填。')
        lines.append('- 待补全图片：人工确认归属后重跑 match_verify / insert_pics，或人工拖图。')
        lines.append('- 格式问题：重跑 insert（含 layout_all 排版）或手工修正。')
        lines.append('- 日期问题：重跑 insert 时传 --date 清单日期，或人工改写封面/块标题日期。')
        lines.append('- FAIL 项：必须修复后才能收口。')

    with open(out_md, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))

    result = {
        'verdict': verdict,
        'exit_ok': exit_ok,
        'n_fail': n_fail,
        'n_review': n_review,
        'grp_content': grp_content,
        'grp_format': grp_format,
        'grp_date': grp_date,
        'insert_ok': ok_count,
        'insert_total': len(match),
        'content_empty_rows': n_content_empty,
        'recon': recon,
        'n_after_seq_manual': n_after_seq,
        'issues': issues,
    }
    with open(out_json, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print(f'[review_pics] 结论: {verdict} (FAIL={n_fail} REVIEW={n_review} 内容={grp_content} 格式={grp_format} 日期={grp_date})')
    print(f'[review_pics] 跳出条件: {"满足，可收口" if exit_ok else "未满足"}')
    print(f'[review_pics] 插入确认: {ok_count}/{len(match)}')
    print(f'[review_pics] 图片对账: 目录{recon.get("dir_total",0)} 已入库{recon.get("in_seen",0)} '
          f'拦截{recon.get("blocked",0)} 待处理{recon.get("pending_unprocessed",0)} 真漏加{n_landing_lost} '
          + ('✓' if recon.get('recon_ok', True) else '⚠️'))
    for it in issues:
        print(f'  [{it["level"]}] {it["msg"]}')
    print(f'[review_pics] 报告: {out_md}')
    print(f'[review_pics] 结果: {out_json}')


if __name__ == '__main__':
    main()
