#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
analyze_match_levels.py —— 三级匹配「层级可达性」诊断
=====================================================

版本：1.0.0（2026-10-17，v2.0 分支）
归属：`_lib/`（诊断工具，非 skill）
背景：审计发现 L2（同行双词 AND）在 60 条样本中命中恒为 0，需回答三个问题：
  ① L2 的精确定义与**可达条件**是什么？
  ② 真实清单里有没有满足 L2 条件的句子？有没有"需要 L2"的句子？
  ③ 我们的库+清单，适合哪一级策略？

判据（关键，逐字对应 match_fill.match）
----------------------------------------
match() 的执行顺序是 **L1 全库扫描优先**：
  1) 先做 L3 预检（全库任一 kw 命中，否则直接 None）
  2) L1：**按序号升序遍历全库**，任一 ≥4 字 kw 被包含 → 立即返回 (该行, 1)
  3) L2：仅当 L1 全军覆没时才会执行 → 需要「同一行内 ≥2 个 kw 命中且首尾跨度 ≤15 字」
  4) L3：返回预检时第一个命中的行
⇒ **L2 的可达条件 = 全库没有任何 ≥4 字关键词被包含**。
   只要句子里出现一个 4 字以上的关键词，L2 就永远轮不到。

本脚本度量
----------
- level_reach：L1 / L3 实际命中数；L2 独占（L1 全灭且 L2 满足）数
- l2_satisfied：**满足 L2 条件的行**（不论 L1 是否已抢答）→ 回答"有没有这样的句子"
- l2_would_change：若让 L2 优先于 L1，胜出行是否改变 → 回答"需不需要 L2"
- l1_multi：命中 ≥2 行（歧义样本）→ 其中 winner 是否"最长关键词所在行"（特异性代理）
- kw_len_dist：库内关键词长度分布（≥4 / 3 / 2）

用法
----
    python analyze_match_levels.py --dir "…/2026年10月" [--dir "…/2026年9月"] [--verbose]
"""

import argparse
import os
import re
import sys
from collections import Counter

__version__ = '1.0.0'
_REPROOT = os.environ.get('AISKILLS_ROOT') or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _load():
    sys.path.insert(0, os.path.join(_REPROOT, '隐患知识库补全', 'scripts'))
    import match_fill as mf
    return mf


FALLBACK_SIG = '现场安全隐患'


def body_of(content):
    """剥离「套话尾巴」，只留隐患本体。

    生产文本结构：`问题：{部位}{本体}，存在……风险。完成时限：…`
    —— 「，存在…」之后是 fill_content 的风险模板句（高处坠落/人员伤亡等），
    这些词在知识库里也是关键词，会让匹配撞到**风险句**而不是**隐患本体**。
    """
    t = content or ''
    if '问题：' in t:
        t = t.split('问题：', 1)[1]
    t = re.split(r'[，,]\s*存在|。\s*完成时限|完成时限', t)[0]
    return t.strip()


def match_variant(text, kb, longest_first=False):
    """按指定策略匹配。longest_first=True 时以「命中关键词最长」优先，行号仅作 tiebreak。"""
    row_hits = []
    for row in kb:
        hits = [k for k in row['kws'] if k in text]
        if hits:
            row_hits.append((row['row'], hits))
    if not row_hits:
        return None

    if longest_first:
        # 单条统一规则：命中词最长 > 行号最小
        scored = [(max(len(k) for k in hits), -r, r) for r, hits in row_hits]
        scored.sort(reverse=True)
        return (scored[0][2], 'longest')

    # 现行三级
    for r, hits in row_hits:
        if any(len(k) >= 4 for k in hits):
            return (r, 1)
    for r, hits in row_hits:
        if len(hits) >= 2:
            idxs = sorted(text.find(h) for h in hits)
            if idxs[-1] - idxs[0] <= 15:
                return (r, 2)
    return (row_hits[0][0], 3)


def sim(normal, kb):
    """策略模拟：V0 现状 / V1 剥套话 / V2 剥套话+最长优先。"""
    from collections import Counter
    res = {}
    for name in ('V0', 'V1', 'V2'):
        res[name] = {'stat': Counter(), 'win': []}
    changes_1, changes_2 = [], []
    for content, src in normal:
        body = body_of(content)
        w0 = match_variant(content, kb)
        w1 = match_variant(body, kb)
        w2 = match_variant(body, kb, longest_first=True)
        for tag, w in (('V0', w0), ('V1', w1), ('V2', w2)):
            key = 'MISS' if w is None else (f'L{w[1]}' if isinstance(w[1], int) else 'LONGEST')
            res[tag]['stat'][key] += 1
            res[tag]['win'].append(w)
        if w1 and (w0 is None or w1[0] != w0[0]):
            changes_1.append((content, w0, w1))
        if w2 and (w0 is None or w2[0] != w0[0]):
            changes_2.append((content, w0, w2))
    return res, changes_1, changes_2


def norm_sig(text):
    t = re.sub(r'完成时限[:：]?\s*\d{4}[.\-/]\d{1,2}[.\-/]\d{1,2}\s*前?', '', text or '')
    t = re.sub(r'\d{4}[.\-/]\d{1,2}[.\-/]\d{1,2}', '', t)
    t = re.sub(r'\s+', '', t)
    return re.sub(r'[。；;，,、\s]+$', '', t)


def collect(dir_or_files):
    import docx
    BAD = ('~$', '_工作', '备份', '_V', '勿用', '降采样', '已填内容', '改写前')
    paths = []
    for t in dir_or_files:
        if os.path.isdir(t):
            for root, _d, files in os.walk(t):
                for f in files:
                    if '销项清单' in f and f.lower().endswith('.docx'):
                        if any(b in f for b in BAD) or re.search(r'_V\d+', f):
                            continue
                        paths.append(os.path.join(root, f))
        elif os.path.isfile(t):
            paths.append(t)
    paths = sorted(set(paths))
    samples, seen = [], set()
    for p in paths:
        try:
            doc = docx.Document(p)
        except Exception:
            continue
        for tb in doc.tables:
            if len(tb.columns) < 6:
                continue
            for row in tb.rows[1:]:
                cs = row.cells
                if len(cs) < 6:
                    continue
                seq, part, content = cs[0].text.strip(), cs[1].text.strip(), cs[2].text.strip()
                if not (seq.isdigit() and part and content):
                    continue
                sig = norm_sig(content)
                if not sig or sig in seen:
                    continue
                seen.add(sig)
                samples.append((content, os.path.basename(p)))
    return samples, len(paths)


def diag(content, kb):
    """返回单样本的三级诊断。"""
    # 全库命中明细
    row_hits = []          # [(row_seq, [hit_kws])]
    for row in kb:
        hits = [k for k in row['kws'] if k in content]
        if hits:
            row_hits.append((row['row'], hits))

    l1_rows = []           # 满足 L1 的行（任一 ≥4 字 kw 命中）
    l2_rows = []           # 满足 L2 的行（同行 ≥2 kw 且跨度 ≤15）
    for r, hits in row_hits:
        long_hits = [k for k in hits if len(k) >= 4]
        if long_hits:
            l1_rows.append((r, long_hits))
        if len(hits) >= 2:
            idxs = sorted(content.find(h) for h in hits)
            span = idxs[-1] - idxs[0]
            if span <= 15:
                l2_rows.append((r, hits, span))

    # 实际结果（复刻 match 的返回）
    actual = None
    for r, _long in l1_rows:                 # L1 按序号升序，首个即胜
        actual = (r, 1)
        break
    if actual is None and l2_rows:           # L2 仅当 L1 全灭
        actual = (l2_rows[0][0], 2)
    if actual is None and row_hits:          # L3
        actual = (row_hits[0][0], 3)

    # 若 L2 优先
    l2_first = l2_rows[0][0] if l2_rows else None
    would_change = (l2_first is not None and actual is not None
                    and l2_first != actual[0])

    # 歧义：命中 ≥2 行
    multi = len({r for r, _ in row_hits}) >= 2
    # 特异性代理：命中关键词最长的那一行
    best_len_row, best_len = None, 0
    for r, hits in row_hits:
        mx = max(len(k) for k in hits)
        if mx > best_len:
            best_len, best_len_row = mx, r
    winner_is_most_specific = (actual is not None and actual[0] == best_len_row)

    return {
        'row_hits': row_hits, 'l1_rows': l1_rows, 'l2_rows': l2_rows,
        'actual': actual, 'l2_first': l2_first, 'would_change': would_change,
        'multi': multi, 'best_len_row': best_len_row, 'best_len': best_len,
        'winner_is_most_specific': winner_is_most_specific,
    }


def main():
    ap = argparse.ArgumentParser(description='三级匹配层级可达性诊断')
    ap.add_argument('--dir', action='append', default=[])
    ap.add_argument('--docx', action='append', default=[])
    ap.add_argument('--verbose', action='store_true')
    ap.add_argument('--sim', action='store_true', help='策略模拟：V0 现状 / V1 剥套话 / V2 剥套话+最长优先')
    a = ap.parse_args()

    mf = _load()
    kb = mf.load_kb(mf.DEFAULT_KB)
    samples, ndoc = collect(list(a.dir) + list(a.docx))
    normal = [(c, s) for c, s in samples if FALLBACK_SIG not in c]
    fb = len(samples) - len(normal)

    # 关键词长度分布
    lens = Counter(min(len(k), 6) for r in kb for k in r['kws'])
    total_kw = sum(lens.values())

    stat = Counter()
    multi_cases, l2_cases = [], []
    for content, src in normal:
        d = diag(content, kb)
        if d['actual'] and d['actual'][1] == 1:
            stat['L1'] += 1
        elif d['actual'] and d['actual'][1] == 2:
            stat['L2'] += 1
        elif d['actual'] and d['actual'][1] == 3:
            stat['L3'] += 1
        else:
            stat['MISS'] += 1
        if d['l2_rows']:
            stat['l2_satisfied'] += 1
            l2_cases.append((content, src, d))
        if d['would_change']:
            stat['l2_would_change'] += 1
        if d['multi']:
            stat['multi'] += 1
            if not d['winner_is_most_specific']:
                stat['multi_winner_not_specific'] += 1
                multi_cases.append((content, src, d))

    n = len(normal)
    print('=' * 78)
    print(f'样本 {n} 条（{ndoc} 份清单；兜底套话 {fb} 条已排除）；知识库 {len(kb)} 行 / {total_kw} 个关键词')
    print('=' * 78)
    print('【关键词长度分布】（L1 只认 ≥4 字）')
    for L in sorted(lens, reverse=True):
        tag = '≥4（L1 可用）' if L >= 4 else ('3 字（仅 L3）' if L == 3 else '2 字（仅 L3）')
        print(f'  {"6+" if L >= 6 else L} 字：{lens[L]:>5} 个（{100.0*lens[L]/total_kw:5.1f}%）  {tag}')
    print()
    print('【实际命中级别】')
    for k in ('L1', 'L2', 'L3', 'MISS'):
        print(f'  {k}: {stat.get(k, 0):>4} 条（{100.0*stat.get(k,0)/max(n,1):5.1f}%）')
    print()
    print('【L2 相关】')
    print(f'  满足 L2 条件（同行≥2词且跨度≤15）的样本：{stat.get("l2_satisfied", 0)} 条')
    print(f'  若 L2 优先于 L1 会改判的样本：        {stat.get("l2_would_change", 0)} 条')
    print(f'  L2 独占救回（L1 全灭且 L2 命中）：    {stat.get("L2", 0)} 条')
    print()
    print('【歧义（命中≥2行）】')
    print(f'  多行命中的样本：{stat.get("multi", 0)} 条（{100.0*stat.get("multi",0)/max(n,1):.1f}%）')
    print(f'  其中 winner 不是"最长关键词行"（疑似抢答）：'
          f'{stat.get("multi_winner_not_specific", 0)} 条')

    if a.sim:
        res, c1, c2 = sim(normal, kb)
        print('=' * 78)
        print('【策略模拟】（同一批样本）')
        for tag, label in (('V0', '现状 L1>L2>L3'), ('V1', '剥套话尾巴'), ('V2', '剥套话 + 最长优先')):
            st = res[tag]['stat']
            parts = '  '.join(f'{k}={st[k]}' for k in ('L1', 'L2', 'L3', 'LONGEST', 'MISS') if st.get(k))
            print(f'  {tag} {label:<18} {parts}  命中 {n - st.get("MISS", 0)}/{n}')
        print(f'\n  V0→V1 改判 {len(c1)} 条（{100.0*len(c1)/max(n,1):.1f}%）'
              f'  ｜ V0→V2 改判 {len(c2)} 条（{100.0*len(c2)/max(n,1):.1f}%）')
        if c1:
            print('\n【V1 改判明细（剥套话，前 8）】')
            for content, w0, w1 in c1[:8]:
                print(f'  · {content[:50]}')
                print(f'    V0行={w0[0] if w0 else "-"}  →  V1行={w1[0]}')
        if c2:
            print('\n【V2 改判明细（剥套话+最长优先，前 8）】')
            for content, w0, w2 in c2[:8]:
                print(f'  · {content[:50]}')
                print(f'    V0行={w0[0] if w0 else "-"}  →  V2行={w2[0]}')
        print('=' * 78)
        return 0

    if a.verbose and l2_cases:
        print()
        print('【满足 L2 条件的样本明细】')
        for content, src, d in l2_cases[:12]:
            print(f'  · {content[:58]}')
            print(f'    L1={[r for r,_ in d["l1_rows"]][:4]}  '
                  f'L2={[(r,len(h),sp) for r,h,sp in d["l2_rows"]][:3]}  '
                  f'actual={d["actual"]}  L2优先则={d["l2_first"]}')
    if a.verbose and multi_cases:
        print()
        print('【疑似抢答样本（前 10）】')
        for content, src, d in multi_cases[:10]:
            print(f'  · {content[:56]}')
            print(f'    actual={d["actual"]}（行 {d["actual"][0] if d["actual"] else "-"}）'
                  f'  最长词行={d["best_len_row"]}({d["best_len"]}字)  命中行={[r for r,_ in d["row_hits"]][:6]}')
    print('=' * 78)
    return 0


if __name__ == '__main__':
    sys.exit(main())
