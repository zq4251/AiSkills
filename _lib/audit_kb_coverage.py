#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit_kb_coverage.py —— 隐患知识库「触发关键词（别名）」覆盖率审计
==================================================================

版本：1.0.0（2026-10-17 建立，v2.0 分支）
归属：`_lib/`（治理工具，非 skill）
治理依据：手册 v2.1 §14 遗留未知 第 2 项「隐患知识库 CSV 的别名字段覆盖多少？先测 20 条看命中率」

关键设计
--------
1. **不自己造匹配判据**：直接 `import` 生产脚本
   `隐患知识库补全/scripts/match_fill.py` 的 `load_kb()` / `match()` / `suggest_keyword()`。
   审计口径 == 生产口径，否则命中率无意义。
2. **样本取自真实清单 col2**（`cell_text(cells[2])`），与 `fill_doc()` 完全一致。
3. 跨日重复按归一化签名去重（剔除「完成时限：…」与空白），避免同一隐患重复计入把命中率抬高。

用法
----
    python audit_kb_coverage.py --docx <清单.docx> [--docx ...] [--limit 20] [--json]
    python audit_kb_coverage.py --dir "D:/项目/黄石二中/监理日志/2026年10月" --limit 20

退出码：0 = 已输出报告（不论命中率高低）；2 = 用法/读档错误
"""

import argparse
import json
import os
import re
import sys

__version__ = '1.0.0'

_REPROOT = os.environ.get('AISKILLS_ROOT') or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_MF_DIR = os.path.join(_REPROOT, '隐患知识库补全', 'scripts')

# 「兜底套话」签名：fill_content 在无可用 kw 时生成的通用句
# （见 隐患图片映射插入/SKILL.md 已知坑位 2）。这类文本不是隐患描述，
# 计入命中率会污染分母，应单列为「上游缺 kw」缺陷。
FALLBACK_SIG = '现场安全隐患'


def _load_matcher():
    """加载生产匹配器（单一真源）。"""
    if _MF_DIR not in sys.path:
        sys.path.insert(0, _MF_DIR)
    import match_fill as mf
    return mf


def norm_sig(text):
    """归一化签名：剔除「完成时限：…前」、日期残留与首尾标点、全部空白，用于跨日去重。"""
    t = re.sub(r'完成时限[:：]?\s*\d{4}[.\-/]\d{1,2}[.\-/]\d{1,2}\s*前?', '', text or '')
    t = re.sub(r'\d{4}[.\-/]\d{1,2}[.\-/]\d{1,2}', '', t)
    t = re.sub(r'\s+', '', t)
    t = re.sub(r'[。；;，,、\s]+$', '', t)
    return t


def collect_samples(paths, docx_mod):
    """从清单 docx 收集 (content, 来源) 并按归一化签名去重。

    **只取数据行**：序号列为纯数字 + 部位列非空 + 内容列非空
    —— 排除封面统计表、签认栏（审核确认/提交时间/____年__月__日）等非隐患单元格。
    """
    samples, seen = [], set()
    for p in paths:
        try:
            doc = docx_mod.Document(p)
        except Exception as e:
            print(f'[audit_kb] 跳过（读取失败）：{os.path.basename(p)} — {e}', file=sys.stderr)
            continue
        for t in doc.tables:
            if len(t.columns) < 6:
                continue
            for row in t.rows[1:]:
                cells = row.cells
                if len(cells) < 6:
                    continue
                seq = cells[0].text.strip()
                part = cells[1].text.strip()
                content = cells[2].text.strip()
                if not (seq.isdigit() and part and content):
                    continue          # 非数据行（封面/签认/表头残留）
                sig = norm_sig(content)
                if not sig or sig in seen:
                    continue
                seen.add(sig)
                samples.append((content, os.path.basename(p)))
    return samples


def iter_docx(targets):
    """把 --docx/--dir 展开为清单 docx 路径列表（排除锁文件/工作件/版本件/弃用件）。"""
    BAD = ('~$', '_工作', '备份', '_V')
    out = []
    for t in targets:
        if os.path.isdir(t):
            for root, _dirs, files in os.walk(t):
                for f in files:
                    if '销项清单' not in f or not f.lower().endswith('.docx'):
                        continue
                    if any(b in f for b in BAD) or re.search(r'_V\d+', f):
                        continue
                    if '勿用' in f or '降采样' in f:      # 已知弃用件（WPS 降采样）
                        continue
                    if '已填内容' in f or '改写前' in f:   # 中间工作件，非当日正式清单
                        continue
                    out.append(os.path.join(root, f))
        elif os.path.isfile(t):
            out.append(t)
    return sorted(set(out))


def main():
    ap = argparse.ArgumentParser(description='隐患知识库触发关键词（别名）覆盖率审计')
    ap.add_argument('--docx', action='append', default=[], help='清单 docx 路径（可多次）')
    ap.add_argument('--dir', action='append', default=[], help='清单目录（递归找 *销项清单*.docx）')
    ap.add_argument('--kb', default=None, help='知识库 CSV（默认取 match_fill.DEFAULT_KB）')
    ap.add_argument('--limit', type=int, default=20, help='样本上限（默认 20，按清单顺序取前 N）')
    ap.add_argument('--skip', type=int, default=0,
                    help='跳过前 N 条唯一样本（用于留出集：--skip 20 --limit 20 即 21–40 条）')
    ap.add_argument('--json', action='store_true', help='输出 JSON')
    a = ap.parse_args()

    mf = _load_matcher()
    kb_path = a.kb or mf.DEFAULT_KB
    if not os.path.exists(kb_path):
        print(f'[audit_kb] 知识库不存在：{kb_path}', file=sys.stderr)
        return 2
    kb = mf.load_kb(kb_path)

    targets = list(a.docx) + list(a.dir)
    if not targets:
        print('[audit_kb] 需至少给一个 --docx 或 --dir', file=sys.stderr)
        return 2
    docs = iter_docx(targets)
    if not docs:
        print('[audit_kb] 未找到清单 docx', file=sys.stderr)
        return 2

    import docx  # 延迟导入，便于 --help 在无依赖环境也能跑
    samples = collect_samples(docs, docx)
    if not samples:
        print('[audit_kb] 清单内无 col2 文本', file=sys.stderr)
        return 2

    # 兜底套话单列（不进命中率分母）
    fallback = [s for s in samples if FALLBACK_SIG in s[0]]
    normal = [s for s in samples if FALLBACK_SIG not in s[0]]

    taken = normal[a.skip:a.skip + a.limit]
    rows = []
    for content, src in taken:
        m = mf.match(content, kb)
        if m:
            kb_row, level = m
            rows.append({'hit': True, 'level': level, 'kb_row': kb_row['row'],
                         'cat': kb_row['cat'], 'content': content, 'src': src})
        else:
            rows.append({'hit': False, 'level': None, 'kb_row': None, 'cat': None,
                         'content': content, 'src': src,
                         'suggest': mf.suggest_keyword(content)})

    n = len(rows)
    hits = [r for r in rows if r['hit']]
    miss = [r for r in rows if not r['hit']]
    by_level = {lv: sum(1 for r in hits if r['level'] == lv) for lv in (1, 2, 3)}

    kw_total = sum(len(r['kws']) for r in kb)
    summary = {
        'kb_path': kb_path,
        'kb_rows': len(kb),
        'kb_keywords': kw_total,
        'docs': [os.path.basename(d) for d in docs],
        'samples_total': len(samples),
        'samples_used': n,
        'fallback_excluded': len(fallback),
        'hit': len(hits),
        'miss': len(miss),
        'hit_rate': round(100.0 * len(hits) / n, 1) if n else 0.0,
        'by_level': by_level,
        'misses': miss,
    }

    if a.json:
        print(json.dumps(summary, ensure_ascii=False, indent=2))
        return 0

    print(f'[audit_kb] 知识库：{os.path.basename(kb_path)}  {len(kb)} 行 / {kw_total} 个关键词')
    print(f'[audit_kb] 样本：{n} 条（清单 {len(docs)} 份，去重后共 {len(samples)} 条）')
    if fallback:
        print(f'[audit_kb] ⚠ 兜底套话 {len(fallback)} 条已排除（含「{FALLBACK_SIG}」→ '
              f'上游无可用 kw，属图片命名缺陷，不是知识库问题）')
    print(f'[audit_kb] 命中：{len(hits)}/{n} = {summary["hit_rate"]}%'
          f'（L1={by_level[1]} L2={by_level[2]} L3={by_level[3]}）')
    if miss:
        print(f'[audit_kb] 未命中 {len(miss)} 条：')
        for i, r in enumerate(miss, 1):
            print(f'  {i:>2}. {r["content"][:64]}')
            print(f'      建议词={r["suggest"]}  来源={r["src"]}')
    else:
        print('[audit_kb] 无未命中')
    return 0


if __name__ == '__main__':
    sys.exit(main())
