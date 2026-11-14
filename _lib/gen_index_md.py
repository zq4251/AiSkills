#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
gen_index_md.py —— 由 INDEX.yaml 生成 INDEX.md（人读版）
========================================================

版本：1.0.0（2026-10-17）
依据：手册 v2.0 §17.4 文件二「INDEX.md 人读，只讲卡住时去哪；从 INDEX.yaml 生成，不手写」

用法：python gen_index_md.py [--in INDEX.yaml] [--out INDEX.md]
"""

import argparse
import datetime
import os
import sys

ROOT = os.environ.get('AISKILLS_ROOT') or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--in', dest='inp', default=os.path.join(ROOT, 'INDEX.yaml'))
    ap.add_argument('--out', dest='out', default=os.path.join(ROOT, 'INDEX.md'))
    a = ap.parse_args()

    import yaml
    d = yaml.safe_load(open(a.inp, encoding='utf-8'))
    m = d.get('meta', {})

    L = []
    L.append('# INDEX.md — 卡住时去哪（人读版）')
    L.append('')
    L.append(f'> **本文件由 `_lib/gen_index_md.py` 从 `INDEX.yaml` 生成，请勿手改。**  '
             f'版本 {m.get("version")} ｜ 生成于 {datetime.date.today().isoformat()}')
    L.append(f'> 唯一主入口：`{m.get("entry")}` ｜ 仓库根：`{m.get("repo_root")}`')
    L.append('')
    L.append('---')
    L.append('')

    # 一、现象 → 权威实现 → 命令
    L.append('## 一、现象 → 权威实现 → 命令')
    L.append('')
    L.append('| 现象 / 我要找的 | 权威实现（唯一） | 命令 |')
    L.append('|---|---|---|')
    cmd_hint = {
        '基准日': 'python _lib/base_date.py <清单.docx>',
        '完成时限': '同 基准日（+2 由其 deadline 给出）',
        '闭环判定': 'scan_pics.py <docx> --pics-dir <dir> --workdir <wk>',
        '整改状态': 'review_pics.py <docx> --match <_match.json>',
        '质量安全分流': 'check_keywords.py（周检）',
        '楼栋顺序': 'grep BUILDING_ORDER insert_pics.py',
        '格式规范': 'unify_pics.py <docx> / layout_v3.py <docx>',
        '页数': 'page_mark.py <清单.docx> --verify',
        '交付闸门': 'gate_deliver.py <清单.docx> --before <排版前快照>',
        '检查点': 'python _lib/gen_checklist.py',
        '隐患知识库': 'match_fill.py <docx> / audit_kb_coverage.py --dir <月目录> --limit 20',
        'items契约': 'python _lib/check_items.py --items <items.json> --docx <docx>',
    }
    for k, v in d.get('concepts', {}).items():
        L.append(f'| **{k}** —— {v.get("meaning", "")} | `{v.get("authoritative", "")}` '
                 f'| `{cmd_hint.get(k, "—")}` |')
        if v.get('rule'):
            L.append(f'| 　└ 规则 | {v["rule"]} | |')
    L.append('')

    # 二、流程卡住 → 阶段 → 命令 → 失败动作
    L.append('## 二、流程卡住 → 阶段 → 脚本 → 闸门 / 失败动作')
    L.append('')
    L.append('| 阶段 id | 名称 | 脚本 | 闸门 / 失败动作 | 破坏性 |')
    L.append('|---|---|---|---|---|')
    for s in d.get('stages', []):
        if s.get('in_chain') is False:
            continue
        gate = s.get('gate') or '—'
        on_fail = s.get('on_fail')
        if on_fail:
            gate = f'{gate} → **{on_fail}**'
        if s.get('drift'):
            gate += ' ⚠见漂移'
        L.append(f'| `{s["id"]}` | {s.get("name", "")} | `{s.get("script", "")}` | {gate} '
                 f'| {"是" if s.get("destructive") else "否"} |')
    L.append('')

    # 三、链外专项
    out = [s for s in d.get('stages', []) if s.get('in_chain') is False]
    if out:
        L.append('## 三、链外专项（按需调用，不进工序）')
        L.append('')
        L.append('| 专项 | 脚本 | 说明 |')
        L.append('|---|---|---|')
        for s in out:
            L.append(f'| {s.get("name", s["id"])} | `{s.get("script", "")}` | {s.get("note", "—")} |')
        L.append('')

    # 四、漂移与自检
    drifts = [(s['id'], s['drift']) for s in d.get('stages', []) if s.get('drift')]
    if drifts:
        L.append('## 四、已知漂移（文档 ↔ 代码）')
        L.append('')
        for sid, txt in drifts:
            L.append(f'### stage `{sid}`')
            L.append('')
            L.append(txt.strip())
            L.append('')

    sc = d.get('self_checks') or []
    if sc:
        L.append('## 五、索引一致性自检')
        L.append('')
        L.append('| 编号 | 名称 | 时机 | 判据 | 失败动作 | 状态 |')
        L.append('|---|---|---|---|---|---|')
        for c in sc:
            L.append(f'| {c.get("id")} | {c.get("name")} | {c.get("when")} | {c.get("judge")} '
                     f'| {c.get("on_fail")} | {c.get("status", "—")} |')
        L.append('')

    txt = '\n'.join(L).rstrip() + '\n'
    with open(a.out, 'w', encoding='utf-8') as f:
        f.write(txt)
    print(f'[gen_index_md] 已写 {a.out}（{len(txt)} 字符）')
    return 0


if __name__ == '__main__':
    sys.exit(main())
