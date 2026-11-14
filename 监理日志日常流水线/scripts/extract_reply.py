#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""施工单位回复件吸收

两种模式：
  A. 落图模式（默认）：把「施工单位回复*.docx」的整改后照片(col5)提取为
     `{楼栋}-{序号}-闭合.jpg` 落到 `隐患图片\\`，供 A4→A7 后续处理。
  B. 直插模式（--target + --insert）：按 **C-29 隐患描述文本** 在目标清单同一
     楼栋块内匹配落位，直接写入 col5。**必须在 dedup 之后执行**——去重删行使
     序号整体上移，序号式落位会张冠李戴（2026-11-12 实测：5#-1 的图落到已变成
     5#-2 的行1）。文本匹配失败不插，进待补全。

约束：
· 不改清单结构 / 不做统计 / 不改封面 / 不取号；A 模式只落图，B 模式只写 col5。
· 禁读图（§0 C-23）：只取字节，不做任何图像识别/OCR。
· 幂等：源文件 md5 标记 + 目标图 md5 双重去重；目标格已有图则跳过（非破坏式）。
· 声明口径：文件由用户主动投放并改名为「施工单位回复」，本脚本不扫描微信目录。

用法：
  python extract_reply.py --day-dir "<当日目录>"
  python extract_reply.py --day-dir "<当日目录>" --target "<清单.docx>" --insert
退出码：0=正常（含"无回复件"）/ 1=结构不符中止 / 2=用法错误
"""
import argparse
import datetime
import glob
import hashlib
import json
import os
import re
import sys
from difflib import SequenceMatcher

from docx import Document
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.table import Table

NS_BLIP = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
NS_EMBED = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'

HEADER_SEM = {
    '序号': 'seq', '隐患部位': 'pos', '部位': 'pos',
    '隐患内容': 'content', '存在问题': 'content', '隐患描述': 'content',
    '隐患图片': 'before', '整改前': 'before', '现场照片': 'before',
    '整改要求': 'measure', '整改措施': 'measure', '回复': 'measure', '整改情况': 'measure',
    '整改后照片': 'after', '整改后': 'after', '整改照片': 'after', '复查照片': 'after',
}

MATCH_MIN = 0.72      # C-29 落位阈值
MATCH_GAP = 0.05      # 与次高分最小差


def row_col_map(tr):
    m, g = {}, 0
    for tc in tr.findall(qn('w:tc')):
        tcPr = tc.find(qn('w:tcPr'))
        span = 1
        if tcPr is not None:
            gs = tcPr.find(qn('w:gridSpan'))
            if gs is not None:
                span = int(gs.get(qn('w:val')) or 1)
        m[g] = tc
        g += span
    return m


def tc_text(tc, limit=400):
    s = ''.join(t.text or '' for t in tc.findall('.//' + qn('w:t')))
    return re.sub(r'\s+', ' ', s).strip()[:limit]


def collect_tables(doc):
    out, last = [], ''
    for ch in doc.element.body.iterchildren():
        if ch.tag == qn('w:p'):
            last = ''.join(t.text or '' for t in ch.findall('.//' + qn('w:t')))
        elif ch.tag == qn('w:tbl'):
            out.append((last, ch, Table(ch, doc)))
    return out


def map_header(hdr_cells):
    m = {}
    for idx, t in enumerate(hdr_cells):
        key = re.sub(r'[\s\u3000]', '', t)
        for kw, sem in HEADER_SEM.items():
            if kw in key:
                m.setdefault(sem, idx)
                break
    return m


def first_blob(doc, tc):
    for bl in tc.findall('.//' + NS_BLIP):
        rid = bl.get(NS_EMBED)
        if rid and rid in doc.part.rels:
            return doc.part.rels[rid].target_part.blob
    return None


def has_img(tc):
    return bool(tc.findall('.//' + qn('w:drawing')))


def norm_text(t):
    """C-29 文本归一：去「问题：」前缀、去完成时限、去标点与空白。"""
    t = re.sub(r'^问题[：:]\s*', '', t or '')
    t = re.sub(r'完成时限[：:][^\n。；]*', '', t)
    t = re.sub(r'[\s\u3000，。；、,;．.：:（）()【】\[\]“”"\'\-—_/]', '', t)
    return t


def clean_desc(text):
    t = re.sub(r'^问题[：:]\s*', '', text or '')
    t = re.sub(r'完成时限[：:][^\n。；]*', '', t)
    t = re.sub(r'[，。；、,;．\s\u3000]', '', t)
    t = re.sub(r'[\\/:*?"<>|]', '', t)
    return t[:30]


def norm_bldg(b):
    return (b or '').replace('#', '').strip()


# ---------- 模式 B：按文本插入 ----------
def insert_by_text(target_path, items, archive_dir, dry_run=False):
    doc = Document(target_path)
    tabs = collect_tables(doc)
    idx = {}
    for ti, (para, el, tbl) in enumerate(tabs):
        trs = el.findall(qn('w:tr'))
        if not trs:
            continue
        hdr = [tc_text(tc, 20) for _, tc in sorted(row_col_map(trs[0]).items())]
        sem = map_header(hdr)
        if 'content' not in sem or 'after' not in sem:
            continue
        m = re.search(r'楼栋[：:]\s*([^\s\u3000]+)', para or '')
        b = m.group(1) if m else ''
        rows = []
        for ri in range(1, len(trs)):
            cm = row_col_map(trs[ri])
            con, aft = cm.get(sem['content']), cm.get(sem['after'])
            if con is None or aft is None:
                continue
            rows.append({'ti': ti, 'ri': ri, 'con': tc_text(con), 'aft': aft,
                         'nt': norm_text(tc_text(con)), 'has_img': has_img(aft),
                         'tbl': tbl})
        idx[norm_bldg(b)] = rows

    os.makedirs(archive_dir, exist_ok=True) if not dry_run else None
    res = {'inserted': [], 'kept_existing': [], 'no_match': [], 'low_conf': []}
    for it in items:
        b = norm_bldg(it['bldg'])
        cands = idx.get(b, [])
        if not cands:
            res['no_match'].append({'item': it, 'why': 'target 无此楼栋块'})
            continue
        scored = []
        for r in cands:
            if not r['nt']:
                continue
            sc = SequenceMatcher(None, it['nt'], r['nt']).ratio()
            scored.append((sc, r))
        if not scored:
            res['no_match'].append({'item': it, 'why': '目标块无可比对行'})
            continue
        scored.sort(key=lambda x: -x[0])
        best, row = scored[0]
        second = scored[1][0] if len(scored) > 1 else 0.0
        if best < MATCH_MIN or (best - second) < MATCH_GAP:
            res['low_conf'].append({'item': it, 'best': round(best, 3),
                                    'second': round(second, 3),
                                    'row': row['con'][:30]})
            continue
        if row['has_img']:
            res['kept_existing'].append({'item': it, 'score': round(best, 3),
                                         'row': row['con'][:30]})
            continue
        if not dry_run:
            cell = row['tbl'].rows[row['ri']].cells[5]
            for p in cell.paragraphs:
                for r_ in list(p.runs):
                    r_._element.getparent().remove(r_._element)
            p = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            import io
            p.add_run().add_picture(io.BytesIO(it['blob']), width=Cm(6.0), height=Cm(5.0))
        res['inserted'].append({'item': it, 'score': round(best, 3),
                                'second': round(second, 3),
                                'row': row['con'][:30]})
    if not dry_run:
        doc.save(target_path)
    return res


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--day-dir', required=True)
    ap.add_argument('--target', default=None, help='清单 docx（配合 --insert）')
    ap.add_argument('--insert', action='store_true', help='按文本匹配直接插 col5')
    ap.add_argument('--dry-run', action='store_true')
    ap.add_argument('--max-desc', type=int, default=30)
    args = ap.parse_args()

    day = os.path.abspath(args.day_dir)
    if not os.path.isdir(day):
        print(json.dumps({'ok': False, 'error': '当日目录不存在: %s' % day}, ensure_ascii=False))
        return 2

    pics_dir = os.path.join(day, '隐患图片')
    proc_dir = os.path.join(day, '.process')
    arch_dir = os.path.join(proc_dir, '施工单位回复_图')
    report = {'day_dir': day, 'source': None, 'ok': True, 'extracted': [],
              'skipped': [], 'error': None, 'dry_run': args.dry_run,
              'mode': 'insert' if (args.insert and args.target) else 'drop'}

    cands = [p for p in glob.glob(os.path.join(day, '施工单位回复*.docx'))
             if not os.path.basename(p).startswith('~$')]
    if not cands:
        report['status'] = 'no_reply_file'
        print(json.dumps(report, ensure_ascii=False, indent=1))
        return 0

    cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    src = cands[0]
    report['source'] = src
    if len(cands) > 1:
        report['ignored'] = [os.path.basename(p) for p in cands[1:]]

    src_md5 = hashlib.md5(open(src, 'rb').read()).hexdigest()
    report['source_md5'] = src_md5

    doc = Document(src)
    tabs = collect_tables(doc)
    if not tabs:
        report['ok'] = False
        report['error'] = '文档无表格'
        print(json.dumps(report, ensure_ascii=False, indent=1))
        return 1

    if not args.dry_run:
        os.makedirs(pics_dir, exist_ok=True)
        os.makedirs(arch_dir, exist_ok=True)

    existing_md5 = {}
    if os.path.isdir(pics_dir):
        for fn in os.listdir(pics_dir):
            fp = os.path.join(pics_dir, fn)
            if os.path.isfile(fp) and fn.lower().endswith(('.jpg', '.jpeg', '.png')):
                existing_md5[hashlib.md5(open(fp, 'rb').read()).hexdigest()] = fn

    seen_names = set(os.listdir(pics_dir)) if os.path.isdir(pics_dir) else set()
    n_tables = 0
    items = []
    for ti, (para, tbl_el, _tbl) in enumerate(tabs):
        trs = tbl_el.findall(qn('w:tr'))
        if not trs:
            continue
        hdr = [tc_text(tc, 20) for _, tc in sorted(row_col_map(trs[0]).items())]
        sem = map_header(hdr)
        if 'after' not in sem or 'content' not in sem:
            continue
        n_tables += 1
        m = re.search(r'楼栋[：:]\s*([^\s\u3000]+)', para or '')
        bldg = m.group(1) if m else ''

        for ri in range(1, len(trs)):
            cm = row_col_map(trs[ri])
            aft, con = cm.get(sem['after']), cm.get(sem['content'])
            if aft is None or con is None:
                continue
            blob = first_blob(doc, aft)
            if not blob:
                continue
            full = tc_text(con)
            desc = clean_desc(full)[:args.max_desc]
            seq = re.sub(r'\D', '', tc_text(cm.get(sem['seq']), 10)) if 'seq' in sem else ''
            if not desc:
                report['skipped'].append({'table': ti, 'row': ri, 'bldg': bldg,
                                          'reason': 'no_description'})
                continue
            md5 = hashlib.md5(blob).hexdigest()
            items.append({'table': ti, 'row': ri, 'bldg': bldg, 'seq': seq,
                          'desc': desc, 'nt': norm_text(full), 'blob': blob,
                          'md5': md5, 'kb': round(len(blob) / 1024, 1)})

    if n_tables == 0:
        report['ok'] = False
        report['error'] = '未找到含「整改后照片」列的明细表（结构不符，勿强行提取）'
        print(json.dumps(report, ensure_ascii=False, indent=1))
        return 1

    if report['mode'] == 'insert':
        res = insert_by_text(args.target, items, arch_dir, args.dry_run)
        for k, v in res.items():
            report[k + '_count'] = len(v)
        report['detail'] = {k: [{'bldg': x['item']['bldg'], 'desc': x['item']['desc'],
                                 'score': x.get('score'), 'second': x.get('second'),
                                 'row': x.get('row'), 'why': x.get('why')}
                                for x in v] for k, v in res.items()}
        # 回复件原图全部归档留证（不进 隐患图片，避免被 pics 重复处理）
        if not args.dry_run:
            for it in items:
                fp = os.path.join(arch_dir, '%s-%s-施工方回传.jpg' %
                                  (it['bldg'], it['seq'] or it['md5'][:6]))
                if not os.path.exists(fp):
                    with open(fp, 'wb') as f:
                        f.write(it['blob'])
    else:
        bn_map = {}
        for it in items:
            if it['md5'] in existing_md5:
                report['skipped'].append({'table': it['table'], 'row': it['row'],
                                          'bldg': it['bldg'], 'reason': 'dup_md5',
                                          'exists_as': existing_md5[it['md5']]})
                continue
            bn = it['bldg'] if it['bldg'].endswith('#') else (
                it['bldg'] + '#' if it['bldg'] else '')
            name_base = '%s-%s' % (bn, it['seq']) if (bn and it['seq']) else (bn + it['desc'])
            name = '%s-闭合.jpg' % name_base
            base, k = name[:-5], 1
            while name in seen_names:
                k += 1
                name = '%s_%d-闭合.jpg' % (base, k)
            seen_names.add(name)
            if not args.dry_run:
                with open(os.path.join(pics_dir, name), 'wb') as f:
                    f.write(it['blob'])
            existing_md5[it['md5']] = name
            report['extracted'].append({'table': it['table'], 'row': it['row'],
                                        'bldg': it['bldg'], 'seq': it['seq'],
                                        'file': name, 'md5': it['md5'][:8], 'kb': it['kb']})

    report['status'] = 'dry_run' if args.dry_run else 'done'
    report['items_count'] = len(items)

    if not args.dry_run:
        os.makedirs(proc_dir, exist_ok=True)
        with open(os.path.join(proc_dir, '施工单位回复_处理记录.json'), 'w', encoding='utf-8') as f:
            json.dump({'source': src, 'source_md5': src_md5, 'ok': True,
                       'mode': report['mode'], 'items_count': len(items),
                       'time': datetime.datetime.now().isoformat(timespec='seconds')},
                      f, ensure_ascii=False, indent=1)
        rp = os.path.join(proc_dir, '施工单位回复_提取报告_%s.json' %
                          datetime.datetime.now().strftime('%Y%m%d_%H%M%S'))
        with open(rp, 'w', encoding='utf-8') as f:
            json.dump(report, f, ensure_ascii=False, indent=1)
        report['report_path'] = rp

    print(json.dumps(report, ensure_ascii=False, indent=1))
    return 0


if __name__ == '__main__':
    sys.exit(main())
