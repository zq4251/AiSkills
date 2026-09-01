#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
隐患图片映射插入 · Step1 扫描（只读）

职责：
  1. 扫描模板 docx 的楼栋块清单（块名 / 归一化楼栋 / 表号 / 明细行信息）
  2. 扫描隐患图片目录（自动探测 模式1 平铺 / 模式2 楼栋子目录）
  3. 每张图片解析 楼栋/楼层/问题关键字，计算 MD5
  4. 输出 _scan.json 供 match_verify.py 使用

用法：
    python scan_pics.py DOCX --pics-dir DIR [--workdir DIR] [--date 2026年8月12日]
输出：
    <workdir>/_scan.json

依赖：python-docx, PIL
"""
import argparse
import datetime
import hashlib
import json
import os
import re

from docx import Document
from docx.oxml.ns import qn

# ---------------------------------------------------------------------------
# 楼栋归一化
# ---------------------------------------------------------------------------
# 固定顺序（与封面表0 行序一致，用户 2026-08-12 确认）
BUILDING_ORDER = [
    '3#', '5#',
    '8-1', '8-2', '8-3', '8-4', '8-5',
    '6#', '9#',
    '室外及其他区域',
]

# 别名 → 归一化楼栋
BLDG_ALIAS = {
    '3#楼': '3#', '3号楼': '3#', '3#': '3#', '3': '3#',
    '5#楼': '5#', '5号楼': '5#', '5#': '5#', '5': '5#',
    '8-1号楼': '8-1', '8-1#楼': '8-1', '8-1#': '8-1', '8-1': '8-1',
    '8-2号楼': '8-2', '8-2#楼': '8-2', '8-2#': '8-2', '8-2': '8-2',
    '8-3号楼': '8-3', '8-3#楼': '8-3', '8-3#': '8-3', '8-3': '8-3',
    '8-4号楼': '8-4', '8-4#楼': '8-4', '8-4#': '8-4', '8-4': '8-4',
    '8-5号楼': '8-5', '8-5#楼': '8-5', '8-5#': '8-5', '8-5': '8-5',
    '6#楼': '6#', '6号楼': '6#', '6#': '6#', '6': '6#',
    '9#楼': '9#', '9号楼': '9#', '9#': '9#', '9': '9#',
    '运动场': '室外及其他区域', '室外': '室外及其他区域',
    '室外及其他区域': '室外及其他区域', '其他': '室外及其他区域',
    '室外区域': '室外及其他区域',
}

# 楼栋 token 正则（用于从文件名/文本中识别楼栋）
# 要求楼栋核心后必须紧跟 # / 号楼 / 号 / 楼 / 栋 之一（或 8-x 的 - 分隔），避免"六层"的"六"被误判
# 覆盖：阿拉伯数字（3/5/6/9、8-1~8-5）与中文数字（五/六/九、八-一 等）
CN_DIGIT = '一二三四五六七八九'
BLDG_TOKEN_RE = re.compile(
    rf'8\s*[-－]\s*[{CN_DIGIT}1-5]\s*(?:[#＃]|号楼|号|楼|栋)?|'
    rf'[{CN_DIGIT}3-9]\s*(?:[#＃]|号楼|号|楼|栋)|'
    r'运动场|室外'
)

# 中文数字楼栋别名补充（"五号楼"→5#、"八-二"→8-2）
CN_TO_ARABIC = {'一': '1', '二': '2', '三': '3', '四': '4', '五': '5',
                '六': '6', '七': '7', '八': '8', '九': '9'}

# 楼层匹配：支持中文/阿拉伯数字 + 层/F/楼层，支持负/地下
FLOOR_RE = re.compile(r'(负|地下|地下一)?([一二三四五六七八九十百千万]{1,5}|\d{1,2})\s*(层|F|楼层)')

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
    n = int(num_str)
    if n <= 10:
        return CN_NUM[str(n)]
    if n < 20:
        return '十' + (CN_NUM[str(n % 10)] if n % 10 else '')
    tens, ones = divmod(n, 10)
    return CN_NUM[str(tens)] + '十' + (CN_NUM[str(ones)] if ones else '')


def normalize_building(raw: str) -> str:
    """别名 → 归一化楼栋；失败返回 ''。支持中文数字（五号楼→5#）。"""
    if not raw:
        return ''
    key = raw.strip()
    # 中文数字转阿拉伯（仅当 key 中无阿拉伯数字时，避免 8-1 被误转）
    if not re.search(r'\d', key):
        converted = key
        for cn, ar in CN_TO_ARABIC.items():
            converted = converted.replace(cn, ar)
        if converted != key:
            key = converted
    # 直接命中
    if key in BLDG_ALIAS:
        return BLDG_ALIAS[key]
    # 尝试规范化：去空格/去"号楼"/"#楼"等后缀再查
    candidates = [key]
    for c in list(candidates):
        for suf in ['号楼', '#楼', '#', '号', '楼', '栋', ' ']:
            if c.endswith(suf) and c[:-len(suf)]:
                candidates.append(c[:-len(suf)])
    for c in candidates:
        if c in BLDG_ALIAS:
            return BLDG_ALIAS[c]
    return ''


def extract_building_from_text(text: str) -> str:
    """从文本中提取所有楼栋 token 并归一化，返回 (首个归一化楼栋, token列表)。"""
    tokens = BLDG_TOKEN_RE.findall(text)
    if not tokens:
        return '', []
    normalized = []
    for tok in tokens:
        n = normalize_building(tok)
        if n:
            normalized.append(n)
    # 去重保序
    seen = []
    for n in normalized:
        if n not in seen:
            seen.append(n)
    return (seen[0] if seen else ''), seen


def extract_floor(raw: str) -> str:
    """从文本提取楼层，返回 'X层' / '地下室' / '屋面' 等；未识别返回 ''。
    优先级：显式楼层 > 特殊位置（外架/屋面/地下室等仅作无楼层时兜底）。"""
    m = FLOOR_RE.search(raw)
    if m:
        prefix = m.group(1) or ''
        num = m.group(2)
        cn = arabic_to_chinese(num) if num.isdigit() else num
        return prefix + cn + '层'
    for key, value in SPECIAL_PART.items():
        if key in raw:
            return value
    return ''


def extract_kw(raw: str) -> str:
    """提取问题关键字（取原始文本去掉楼栋/楼层后的第一段有效描述，最长 20 字）。"""
    text = raw
    # 先删完整楼栋表达式（含后缀），再删楼层，最后清杂质
    text = BLDG_TOKEN_RE.sub(' ', text)
    text = FLOOR_RE.sub(' ', text)
    # 删 SPECIAL_PART 词（外架/屋面等若已作为楼层输出，也清掉，避免混入 kw）
    for k in SPECIAL_PART:
        text = text.replace(k, ' ')
    # 去掉常见分隔符与后缀
    text = re.sub(r'[._\-（）()\[\]【】\s#＃、，。]+', '', text)
    # 去掉图片扩展名
    text = re.sub(r'\.(jpe?g|png|webp|bmp|gif)$', '', text, flags=re.I)
    return text[:20] if text else ''


def md5_of_file(path: str) -> str:
    h = hashlib.md5()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(65536), b''):
            h.update(chunk)
    return h.hexdigest()


# ---------------------------------------------------------------------------
# 模板扫描
# ---------------------------------------------------------------------------
def scan_template(docx_path: str):
    """返回 {blocks: [...], cover_buildings: [...], date_str, file_date}。"""
    doc = Document(docx_path)
    blocks = []
    cur = None
    # 块名：从"楼栋：X"段落提取（含日期行）
    block_meta = []  # (block_name, date_line)
    for p in doc.paragraphs:
        t = p.text.strip()
        if t.startswith('楼栋：'):
            # 例：楼栋：8-1号楼　　　日期：2026年8月11日　　　第　1　页 / 共　1　页
            name_m = re.search(r'楼栋：([^\s　]+)', t)
            date_m = re.search(r'日期：([^\s　]+)', t)
            block_meta.append((name_m.group(1) if name_m else '', date_m.group(1) if date_m else ''))
    # 表格归属（表0 封面跳过）
    _t0 = doc.tables[0] if doc.tables else None
    _h0 = "".join(c.text.strip() for c in _t0.rows[0].cells) if (_t0 and _t0.rows) else ""
    start_idx = 1 if (_h0 and ('项目名称' in _h0 or '巡查日期' in _h0 or '当日隐患' in _h0)) else 0

    for ti, table in enumerate(doc.tables[start_idx:], start=start_idx):
        block_name = block_meta[ti - start_idx][0] if (ti - start_idx) < len(block_meta) else ''
        bldg = normalize_building(block_name)
        rows_info = []
        for ri in range(1, len(table.rows)):
            cs = table.rows[ri].cells
            if len(cs) < 6:
                continue
            has_img3 = len(cs[3]._tc.findall('.//' + qn('w:drawing'))) > 0
            rows_info.append({
                'row': ri,
                'seq': cs[0].text.strip(),
                'part': cs[1].text.strip(),
                'content': cs[2].text.strip(),
                'measure': cs[4].text.strip(),
                'col3_has_img': has_img3,
            })
        blocks.append({
            'table_idx': ti,
            'block_name': block_name,
            'bldg': bldg,
            'rows': rows_info,
        })

    # 封面楼栋行序（表0 行4~9）
    cover_buildings = []
    if _t0 is not None:
        for ri in range(4, min(10, len(_t0.rows))):
            txt = _t0.rows[ri].cells[0].text.strip()
            if txt and txt not in ('楼栋/区域', '合计'):
                cover_buildings.append(txt)

    # 文件日期
    date_str = ''
    m = re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})日', os.path.basename(docx_path))
    if m:
        date_str = f'{m.group(1)}年{m.group(2)}月{m.group(3)}日'
        file_date = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    else:
        file_date = datetime.date.today()
        date_str = file_date.strftime('%Y年%m月%d日')

    return {'blocks': blocks, 'cover_buildings': cover_buildings,
            'date_str': date_str, 'file_date': file_date.isoformat()}


# ---------------------------------------------------------------------------
# 图片目录扫描
# ---------------------------------------------------------------------------
IMG_EXTS = {'.jpg', '.jpeg', '.png', '.webp', '.bmp', '.gif'}


def detect_mode(pics_dir: str) -> tuple:
    """探测目录模式。返回 (mode, subdirs)。mode: 'flat' | 'subdir' | 'mixed' | 'empty'"""
    if not os.path.isdir(pics_dir):
        return 'empty', []
    entries = os.listdir(pics_dir)
    subdirs = [e for e in entries if os.path.isdir(os.path.join(pics_dir, e))]
    files = [e for e in entries if os.path.isfile(os.path.join(pics_dir, e))
             and os.path.splitext(e)[1].lower() in IMG_EXTS]
    if subdirs and files:
        return 'mixed', subdirs
    if subdirs:
        return 'subdir', subdirs
    if files:
        return 'flat', []
    return 'empty', []


def scan_pics(pics_dir: str):
    """扫描图片目录。返回 {mode, pics: [...]}。"""
    mode, subdirs = detect_mode(pics_dir)
    pics = []
    if mode in ('subdir', 'mixed'):
        for sd in subdirs:
            bldg = normalize_building(sd)
            sub_path = os.path.join(pics_dir, sd)
            for fn in sorted(os.listdir(sub_path)):
                ext = os.path.splitext(fn)[1].lower()
                if ext not in IMG_EXTS:
                    continue
                full = os.path.join(sub_path, fn)
                pics.append(_analyze_pic(full, fn, bldg_from_dir=bldg))
    if mode in ('flat', 'mixed'):
        root_files = [e for e in os.listdir(pics_dir)
                      if os.path.isfile(os.path.join(pics_dir, e))
                      and os.path.splitext(e)[1].lower() in IMG_EXTS]
        for fn in sorted(root_files):
            full = os.path.join(pics_dir, fn)
            pics.append(_analyze_pic(full, fn, bldg_from_dir=''))
    return {'mode': mode, 'pics': pics}


def _analyze_pic(full_path: str, filename: str, bldg_from_dir: str = ''):
    """分析单张图片：楼栋/楼层/关键字/MD5/尺寸/整改标记。
    2026-08-13 新增：剥离 整改后后缀 标记（is_after/stem_key/seq_num），供整改后照片配对。
    2026-08-14 修正：后缀以 _闭环 为当前真值，兼容历史 _闭合。"""
    stem0 = os.path.splitext(filename)[0]  # 去扩展名（兼容 .png/.jpg）
    # 剥离 闭环 标记（须在 extract_kw 前，防 _ 被删成"闭环/回复"污染 kw）
    # 2026-08-19 新增规则（用户确认）：文件后缀为「回复」的视同闭环（整改后照片），
    # 文件名规范 = 楼栋-序号[-回复/闭环/闭合]；下划线可选（如 5号楼问题1回复 / 8-2_1回复 / 3号楼1_闭环）
    m = re.search(r'[_\uFF3F]?(回复|闭环|闭合)$', stem0)
    is_after = bool(m)
    stem_key = stem0[:m.start()] if m else stem0
    seq_num = None
    if is_after:
        # 兼容「8-4#-2-闭合」「5#楼-7-闭合」这类尾带分隔符(-/_)的命名：
        # 去 _闭合 后去掉尾部残留分隔符，再取末尾数字作为序号。
        key_tail = re.sub(r'[-_＃#\u3000\s]+$', '', stem_key)
        sm = re.search(r'(\d+)$', key_tail)
        seq_num = int(sm.group(1)) if sm else None
    # 后续解析全部基于 stem_key（如 8-5-1 自然解析出 bldg=8-5）
    stem = stem_key
    bldg = bldg_from_dir
    bldg_tokens = []
    if not bldg:
        # 平铺文件：文件名解析（可能含多个楼栋 token）
        bldg, bldg_tokens = extract_building_from_text(stem)
    else:
        # 子目录模式：文件夹名即楼栋（文件名仍可附带 token 供校验）
        _, bldg_tokens = extract_building_from_text(stem)
    floor = extract_floor(stem)
    kw = extract_kw(stem)
    md5 = md5_of_file(full_path)
    size = None
    try:
        from PIL import Image
        with Image.open(full_path) as im:
            size = list(im.size)  # [w, h]
    except Exception:
        pass
    return {
        'path': os.path.abspath(full_path),
        'filename': filename,
        'bldg': bldg,          # 归一化楼栋，''=未识别
        'bldg_tokens': bldg_tokens,  # 文件名中所有楼栋 token（去重）
        'multi_bldg': len(bldg_tokens) > 1,  # 文件名含多个楼栋 → 歧义，匹配阶段需人工
        'floor': floor,        # '五层' / '地下室' / ''
        'kw': kw,              # 问题关键字（整改图已剥离 _闭合）
        'md5': md5,
        'size': size,
        'bldg_from_dir': bldg_from_dir,
        # 2026-08-13 整改后照片标记
        'is_after': is_after,          # 是否整改后图（_闭合 后缀）
        'stem_key': stem_key,          # 配对键（去 _闭合 后的文件名主干）
        'seq_num': seq_num,            # 序号配对：楼栋-序号（如 8-5-1 → 1）
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx', help='模板 docx 路径')
    ap.add_argument('--pics-dir', required=True, help='隐患图片目录（模式1平铺 或 模式2楼栋子目录）')
    ap.add_argument('--workdir', '-w', default=None, help='中转目录（默认 源文件目录/.process/run）')
    ap.add_argument('--out', '-o', default=None, help='输出 JSON 路径')
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    workdir = os.path.abspath(args.workdir) if args.workdir else \
        os.path.join(os.path.dirname(src), '.process', 'run')
    os.makedirs(workdir, exist_ok=True)
    out = args.out or os.path.join(workdir, '_scan.json')

    template = scan_template(src)
    pics = scan_pics(os.path.abspath(args.pics_dir))

    result = {
        'docx': src,
        'pics_dir': os.path.abspath(args.pics_dir),
        'template': template,
        'pics': pics,
        'warnings': [],
    }

    # 简单告警
    if pics['mode'] == 'empty':
        result['warnings'].append('图片目录为空或不存在，无图可插')
    no_bldg = [p['filename'] for p in pics['pics'] if not p['bldg']]
    if no_bldg:
        result['warnings'].append(f'{len(no_bldg)} 张图片未识别楼栋: {no_bldg[:5]}')

    with open(out, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f'[scan_pics] 模板块数={len(template["blocks"])}, 图片={len(pics["pics"])}, 模式={pics["mode"]}')
    for p in pics['pics']:
        print(f'  {p["filename"]}: bldg={p["bldg"] or "?"} floor={p["floor"] or "?"} kw={p["kw"] or "?"}')
    print(f'[scan_pics] 输出: {out}')


if __name__ == '__main__':
    main()
