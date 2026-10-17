#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit_manual_gaps.py —— 手册痛点 / 遗留点 体检器
================================================

版本：1.0.0（2026-10-17，v2.0 分支）
归属：`_lib/`（治理工具，非 skill）
依据：手册 v2.1 §0.1 三个烦恼 / §3.2 五个缺口 / §11 落地顺序 / §14 遗留未知 / §17 索引层

设计原则：**只报可验证的事实**。每条检查给出 判据 → 实测 → 结论（PASS/FAIL/待定）。
不臆测"应该没问题"；读不到就是 FAIL/待定，并写明原因。

用法
----
    python audit_manual_gaps.py            # 打印体检表
    python audit_manual_gaps.py --json     # 机器可读
"""

import argparse
import glob
import json
import os
import re
import sys

__version__ = '1.0.0'
ROOT = os.environ.get('AISKILLS_ROOT') or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

CHAIN = ['安全隐患清单流水线-10月版', '隐患图片映射插入', '安全隐患自动填表',
         '安全隐患排版修改', '安全隐患汇报生成', '隐患知识库补全',
         'hazard-crossday-dedup', 'hazard-rectification-stat']


def rd(p):
    try:
        with open(p, encoding='utf-8') as f:
            return f.read()
    except Exception:
        return ''


def py_files(skill):
    out = []
    for p in glob.glob(os.path.join(ROOT, skill, '**', '*.py'), recursive=True):
        if '__pycache__' in p or '.bak' in p:
            continue
        out.append(p)
    return out


def md_files(skill):
    return [p for p in glob.glob(os.path.join(ROOT, skill, '**', '*.md'), recursive=True)]


# ──────────────────────────────────────────────────────────────
# 检查项：(编号, 名称, 判据, 函数)
# ──────────────────────────────────────────────────────────────
def c_g1():
    """缺口① 关口前置"""
    ci = os.path.join(ROOT, '_lib', 'check_items.py')
    fill = rd(os.path.join(ROOT, '安全隐患自动填表', 'scripts', 'fill.py'))
    ok_file = os.path.exists(ci)
    wired = '_check_items_contract(' in fill and 'sys.exit(_rc)' in fill
    detail = f"check_items.py={'在' if ok_file else '缺失'}；fill.py 写入前调用={'有' if wired else '无'}"
    return ('PASS' if (ok_file and wired) else 'FAIL'), detail


def code_lines(src):
    """粗剥 docstring 与行注释，返回 [(行号, 代码)]。

    2026-10-17 修：首版只排除了 `#` 开头的行，把 docstring 里提到的
    `date.today()` 也算成代码命中 → 误报。此处按三引号开关跳过整段。
    """
    out, in_doc = [], False
    for i, line in enumerate(src.splitlines(), 1):
        s = line.strip()
        dq, sq = s.count('"""'), s.count("'''")
        if (dq or sq) and (dq + sq) % 2 == 1:
            in_doc = not in_doc
            continue
        if in_doc or s.startswith('#') or (dq and dq % 2 == 0) or (sq and sq % 2 == 0):
            continue
        out.append((i, line))
    return out


def c_g2():
    """缺口② 基准日单源"""
    files = ['安全隐患自动填表/scripts/scan.py', '安全隐患自动填表/scripts/verify.py',
             '隐患图片映射插入/scripts/fill_content.py', '隐患图片映射插入/scripts/sync_cover.py',
             '隐患图片映射插入/scripts/scan_pics.py', 'hazard-rectification-stat/scripts/extract.py']
    hits, delegated = [], 0
    for rel in files:
        src = rd(os.path.join(ROOT, rel))
        for i, line in code_lines(src):
            if 'date.today()' in line:
                hits.append(f'{rel}:{i}')
        if '_bd.resolve_base_date' in src:
            delegated += 1
    ok = (not hits) and delegated == len(files)
    return ('PASS' if ok else 'FAIL'), \
        f'date.today() 代码命中 {len(hits)} 处；委托 base_date 的消费方 {delegated}/{len(files)}' + \
        (f'；残留 {hits[:3]}' if hits else '')


def c_g3():
    """缺口③ 文档与代码矛盾（四项子检查）"""
    parts, ok = [], True
    # 3a 知识库版本
    kbi = rd(os.path.join(ROOT, '隐患知识库补全', 'SKILL.md'))
    mf = rd(os.path.join(ROOT, '隐患知识库补全', 'scripts', 'match_fill.py'))
    v_doc = 'v3.0' in kbi
    v_code = 'v3.0' in mf
    ok &= (v_doc and v_code)
    parts.append(f'知识库版本文档/代码一致={v_doc and v_code}')
    # 3b DoubaoWork 路径（跳过表格行：变更记录里的历史路径不算残留）
    dw = []
    for s in CHAIN:
        for p in md_files(s):
            for i, line in enumerate(rd(p).splitlines(), 1):
                if 'DoubaoWork' in line and not line.strip().startswith('|'):
                    dw.append(f'{os.path.relpath(p, ROOT)}:{i}')
    ok &= not dw
    parts.append(f'DoubaoWork 实路径残留={len(dw)}')
    # 3c 硬编码项目路径（允许「env 可覆盖的默认值」：同语句或上溯 2 行含 environ.get 即视为可配置）
    hard = []
    for s in CHAIN:
        for p in py_files(s):
            lines = code_lines(rd(p))
            for idx, (ln, line) in enumerate(lines):
                if not re.search(r'D:[\\/]项目', line):
                    continue
                window = ' '.join(t for _, t in lines[max(0, idx - 2):idx + 1])
                if 'environ.get' not in window:
                    hard.append(f'{os.path.relpath(p, ROOT)}:{ln}')
    ok &= not hard
    parts.append(f'不可覆盖的硬编码={len(hard)}' + (f'：{hard[:2]}' if hard else ''))
    # 3d version 行
    missing = []
    for s in CHAIN:
        p = os.path.join(ROOT, s, 'SKILL.md')
        if not re.search(r'^version:\s*\S', rd(p), re.M):
            missing.append(s)
    ok &= not missing
    parts.append(f'缺 version 行={missing or "无"}')
    return ('PASS' if ok else 'FAIL'), '；'.join(parts)


def c_g4():
    """缺口④ 检查点缺失败动作"""
    x = os.path.join(ROOT, '检查点清单.xlsx')
    if not os.path.exists(x):
        return 'FAIL', '检查点清单.xlsx 不存在'
    try:
        from openpyxl import load_workbook
        wb = load_workbook(x)
        ws = wb['检查点清单'] if '检查点清单' in wb.sheetnames else wb.active
        rows = list(ws.iter_rows(min_row=2, values_only=True))
    except Exception as e:
        return 'FAIL', f'读取失败：{e}'
    n = len(rows)
    no_action = [r[0] for r in rows if not (r[5] or '').strip()]
    layers = {}
    for r in rows:
        layers[r[2]] = layers.get(r[2], 0) + 1
    absorb = 0
    if '已吸收（模板层）' in wb.sheetnames:
        absorb = sum(1 for r in wb['已吸收（模板层）'].iter_rows(min_row=2, values_only=True)
                     if r[0] and re.match(r'^[A-Z]{2,3}-', str(r[0])))
    ok = n > 0 and not no_action and '模板' not in layers
    return ('PASS' if ok else 'FAIL'), \
        f'主表 {n} 条；层位 {layers}；缺失败动作 {len(no_action)}；附页(模板层) {absorb} 条'


def c_g5():
    """缺口⑤ 缺陷以 WARN 潜伏（文档里的"待修/待建"）"""
    hits = []
    for s in CHAIN:
        for p in md_files(s):
            for i, line in enumerate(rd(p).splitlines(), 1):
                if re.search(r'待修|待复刻|待建|待 DSH|待根治', line):
                    hits.append(f'{os.path.relpath(p, ROOT)}:{i}')
    return ('PASS' if not hits else 'FAIL'), \
        (f'仍潜伏 {len(hits)} 处：{hits[:4]}' if hits else '无「待修/待复刻/待建」类潜伏缺陷')


def c_r():
    """状态机 R1/R2/R3"""
    src = rd(os.path.join(ROOT, '安全隐患清单流水线-10月版', 'scripts', 'run_hazard.py'))
    r1 = all(k in src for k in ('rounds', 'last_good', 'begin_round', 'end_round'))
    r2 = 'out[out.index' not in src.replace('#', '\n#') or 'raw_decode' in src
    r2 = ('raw_path(d, "preflight")' in src) and ('raw_decode' in src)
    r3 = all(k in src for k in ('_r{_round()}', 'archive_legacy', 'prune_old'))
    ok = r1 and r2 and r3
    return ('PASS' if ok else 'FAIL'), f'R1 轮次/last_good={r1}；R2 读产物+兜底={r2}；R3 命名/归档/裁剪={r3}'


def c_dedupguard():
    """S1 发现的两套状态机不通"""
    src = rd(os.path.join(ROOT, '安全隐患清单流水线-10月版', 'scripts', 'run_hazard.py'))
    ok = 'def dedup_ok(' in src and src.count('--skip-guard') >= 2
    return ('PASS' if ok else 'FAIL'), f"dedup_ok 存在={'dedup_ok(' in src}；透传 --skip-guard 次数={src.count('--skip-guard')}"


def c_steps_doc():
    """工序单一来源：SKILL.md 步数 vs STEPS"""
    src = rd(os.path.join(ROOT, '安全隐患清单流水线-10月版', 'scripts', 'run_hazard.py'))
    m = re.search(r'STEPS\s*=\s*\[(.*?)\]', src, re.S)
    ids = re.findall(r'\(\s*"([a-z_]+)"', m.group(1)) if m else []
    doc = rd(os.path.join(ROOT, '安全隐患清单流水线-10月版', 'SKILL.md'))
    doc_ids = re.findall(r'`?(preflight|locate|needs_dedup|dedup|pics|layout|sectpr|stat|pagemark|cover|report|gate)`?', doc)
    doc_has_chain = 'preflight → locate → needs_dedup → dedup → pics → layout → sectpr' in doc
    ok = len(ids) == 12 and doc_has_chain
    return ('PASS' if ok else 'FAIL'), f'STEPS {len(ids)} 步；SKILL.md 12 步链={doc_has_chain}'


def c_pics_drift():
    """pics 步文档 vs 代码"""
    src = rd(os.path.join(ROOT, '安全隐患清单流水线-10月版', 'scripts', 'run_hazard.py'))
    m = re.search(r'def do_pics\(.*?\n(?=def )', src, re.S)
    body = m.group(0) if m else ''
    calls = [k for k in ('scan_pics', 'match_verify', 'insert_pics', 'fill_content') if k in body]
    doc = rd(os.path.join(ROOT, '安全隐患清单流水线-10月版', 'SKILL.md'))
    # 判据（2026-10-17 修正）：不再按"是否出现四个脚本名"判（文档说明缺口时也会出现），
    # 改为：① 文档是否明确声明"不在链内" ② 是否仍宣称"pics 步调用其四者"
    claims = re.search(r'pics`?\s*步调用其', doc) is not None
    documented = '不在链内' in doc
    ok = documented and not claims
    return ('PASS' if ok else 'FAIL'), \
        f'代码实调 {calls}；文档声明不在链内={documented}；仍称"步调用其"={claims}'


def c_index():
    """索引层：INDEX.yaml 的权威实现是否真的存在"""
    p = os.path.join(ROOT, 'INDEX.yaml')
    if not os.path.exists(p):
        return 'FAIL', 'INDEX.yaml 不存在'
    try:
        import yaml
        d = yaml.safe_load(rd(p))
    except Exception as e:
        return 'FAIL', f'解析失败：{e}'
    miss = []
    for k, v in d.get('concepts', {}).items():
        a = str(v.get('authoritative', ''))
        f = a.split('::')[0].strip()
        if f and not f.startswith('(') and '/' in f and not os.path.exists(os.path.join(ROOT, f)):
            miss.append(f'{k}→{f}')
    ok = not miss
    return ('PASS' if ok else 'FAIL'), \
        f'{len(d.get("concepts", {}))} 概念 / {len(d.get("stages", []))} stage；失效指针 {len(miss)}' + \
        (f'：{miss[:3]}' if miss else '')


def c_checklist_count():
    """检查点配平（生效主表基线 54，模板层已移附页）"""
    x = os.path.join(ROOT, '检查点清单.xlsx')
    if not os.path.exists(x):
        return 'FAIL', '清单不存在'
    try:
        from openpyxl import load_workbook
        wb = load_workbook(x)
        ws = wb['检查点清单'] if '检查点清单' in wb.sheetnames else wb.active
        n = ws.max_row - 1
        absorb = sum(1 for r in wb['已吸收（模板层）'].iter_rows(min_row=2, values_only=True)
                     if r[0] and re.match(r'^[A-Z]{2,3}-', str(r[0]))
                     ) if '已吸收（模板层）' in wb.sheetnames else 0
    except Exception as e:
        return 'FAIL', f'读取失败：{e}'
    return ('PASS' if n <= 54 else 'FAIL'), \
        f'生效 {n} 条（基线 54）+ 已吸收 {absorb} 条；新增必须删旧'


CHECKS = [
    ('G1 关口前置', 'check_items 存在且 fill 写入前调用', c_g1),
    ('G2 基准日单源', '六消费方无 date.today 回退且全部委托', c_g2),
    ('G3 文档代码一致', '知识库版本/路径/硬编码/version 行', c_g3),
    ('G4 检查点失败动作', '每条都有失败动作，层位四档', c_g4),
    ('G5 潜伏缺陷', 'SKILL.md 无「待修/待复刻」类', c_g5),
    ('G6 状态机 R1-R3', '轮次/last_good/读产物/命名归档', c_r),
    ('G7 两套状态机', 'dedup_ok 透传 --skip-guard', c_dedupguard),
    ('G8 工序单一来源', 'STEPS 12 步 = SKILL.md', c_steps_doc),
    ('G9 pics 漂移', '文档不再宣称四脚本', c_pics_drift),
    ('G10 索引有效', 'INDEX.yaml 权威指针均存在', c_index),
    ('G11 检查点配平', '≤ 59 条', c_checklist_count),
]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--json', action='store_true')
    a = ap.parse_args()

    rows = []
    for name, judge, fn in CHECKS:
        try:
            status, detail = fn()
        except Exception as e:
            status, detail = 'ERROR', str(e)[:120]
        rows.append({'check': name, 'judge': judge, 'status': status, 'detail': detail})

    if a.json:
        print(json.dumps(rows, ensure_ascii=False, indent=2))
        return 0

    print('=' * 104)
    print(f'手册痛点 / 遗留点 体检 · 仓库根 {ROOT}')
    print('=' * 104)
    for r in rows:
        mark = {'PASS': '[PASS]', 'FAIL': '[FAIL]', 'ERROR': '[ERR ]'}.get(r['status'], '[ ?  ]')
        print(f'{mark} {r["check"]:<18} {r["detail"]}')
    n_pass = sum(1 for r in rows if r['status'] == 'PASS')
    print('-' * 104)
    print(f'结论：{n_pass}/{len(rows)} 项 PASS'
          f'{"，全部通过" if n_pass == len(rows) else "，仍有未闭环项（见上）"}')
    print('=' * 104)
    return 0


if __name__ == '__main__':
    sys.exit(main())
