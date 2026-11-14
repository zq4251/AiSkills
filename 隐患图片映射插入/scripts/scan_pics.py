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
import sys

from docx import Document
from docx.oxml.ns import qn

# 兄弟模块导入必须显式注入脚本目录：
# 本脚本历史上以 `python -P` 调用（-P 会剥离脚本目录 → 兄弟模块不可见）。
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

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

# ---------------------------------------------------------------------------
# 楼栋归一化 —— **单一真源：bldg_normalize.py**（2026-10-09 D1）
# ---------------------------------------------------------------------------
# 旧版此处内联了 BLDG_ALIAS / BLDG_TOKEN_RE / normalize_building /
# extract_building_from_text 一份，与上游 `微信隐患图片清洗` 的口径不一致
# （上游产出 `八-一号楼` / `8－1` 等形态时下游读不出楼栋 → 图片白等人工）。
# 现统一从 bldg_normalize 导入；本文件**不再保留任何归一化实现**。
# 禁读图（唯一真源 = `监理日志日常流水线/§0启动契约.md` 判例 C-23）：纯文字归一。
from bldg_normalize import (  # noqa: E402
    BLDG_ALIAS, normalize_building, strip_building_tokens,
    extract_building, hint_for_filename, is_region_only,
    LEGAL_ENUM, COVER_ORDER, EXTERNAL_MAP, REGION_ONLY,
)


def extract_building_from_text(text: str):
    """向后兼容包装（旧签名返回 2 元组；notes 见 `bldg_normalize.extract_building`）。"""
    first, tokens, _notes = extract_building(text)
    return first, tokens


# 封面行序（旧名保留，供外部引用）
BUILDING_ORDER = COVER_ORDER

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
    # `strip_building_tokens` = bldg_normalize 的单一真源清洗（旧内联 BLDG_TOKEN_RE 已删）
    text = strip_building_tokens(text)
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

    # 文件日期（2026-10-17 统一 → _lib/base_date.py）
    #   原实现只认文件名 `YYYY年M月D日`，而真实文件名为 `…清单10.16.docx`（MM.DD）
    #   → 恒落 today() 兜底（潜伏 bug）。现按「表头 > 文件名 MM.DD > 报错」取。
    try:
        file_date = _bd.resolve_base_date(docx_path, doc=doc)
    except _bd.BaseDateError as e:
        print(f'[scan_pics] FAIL: {e}', file=sys.stderr)
        sys.exit(2)
    date_str = f'{file_date.year}年{file_date.month}月{file_date.day}日'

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
    notes = []
    if not bldg:
        # 平铺文件：文件名解析（可能含多个楼栋 token）
        bldg, bldg_tokens, notes = extract_building(stem)
        if not bldg and not notes:
            notes = [hint_for_filename(stem)]
    else:
        # 子目录模式：文件夹名即楼栋（文件名仍可附带 token 供校验）
        _, bldg_tokens, notes = extract_building(stem)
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
        'bldg_notes': notes,   # 2026-10-09 D1：归一化可操作提示（外部编号/歧义8#/区域名）
        'is_region_only': is_region_only(stem),  # 区域名（地下室/屋面等）→ 须人工定向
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

    # 简单告警（2026-10-09 D1：未识别楼栋给出**可操作提示**，不再只说"未识别"）
    if pics['mode'] == 'empty':
        result['warnings'].append('图片目录为空或不存在，无图可插')
    no_bldg = [p for p in pics['pics'] if not p['bldg']]
    if no_bldg:
        result['warnings'].append(
            f'{len(no_bldg)} 张图片未识别楼栋（须人工定向，禁读图）: '
            f'{[p["filename"] for p in no_bldg[:5]]}')
        for p in no_bldg:
            for n in (p.get('bldg_notes') or []):
                result['warnings'].append(f'  · {p["filename"]}: {n}')
    multi = [p['filename'] for p in pics['pics'] if p.get('multi_bldg')]
    if multi:
        result['warnings'].append(
            f'{len(multi)} 张图片含多个楼栋 token → 匹配阶段需人工: {multi[:5]}')
    region = [p['filename'] for p in pics['pics'] if p.get('is_region_only')]
    if region:
        result['warnings'].append(
            f'{len(region)} 张图片以「区域名」命名（地下室/屋面等不在楼栋枚举内）'
            f'→ 须按区域归属手工定向: {region[:5]}')

    with open(out, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f'[scan_pics] 模板块数={len(template["blocks"])}, 图片={len(pics["pics"])}, 模式={pics["mode"]}')
    for p in pics['pics']:
        print(f'  {p["filename"]}: bldg={p["bldg"] or "?"} floor={p["floor"] or "?"} kw={p["kw"] or "?"}')
    print(f'[scan_pics] 输出: {out}')


if __name__ == '__main__':
    main()
