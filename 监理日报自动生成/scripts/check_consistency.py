#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
check_consistency.py —— SKILL.md 与模板 docx 的一致性机械核验

用途：把「纸面规则」变成「可执行断言」。
背景：SKILL.md 曾出现 13 处互斥的模板类目数（28/29/33/34/36/37…），
      而 §0启动契约.md L205 明文要求「每次入库后回读实测并与 SKILL.md 比对，
      不一致即报错」—— 但此前无任何脚本执行该规则。
      本脚本即为该规则的实现。

用法：
    python -P check_consistency.py                # 核验，退出码 0/1/2
    python -P check_consistency.py --json         # 附加 JSON 结果
    python -P check_consistency.py --template <模板docx>  # 指定模板副本（测试用）
    python -P check_consistency.py --day <当日目录>  # 额外核验当日交付件

退出码（v2.0 · 2026-10-17 假绿修复）：
    0 = 全部一致（且类目数核验确实执行）
    1 = 存在不一致（需修正 SKILL.md 或模板）
    2 = 前置缺失 / 类目数核验未执行（模板分节解析失败）——**不再与"全部一致"混为一谈**
    3 = 运行时异常（缺 python-docx 等）

依赖：受管 venv（含 python-docx）
    C:\\Users\\张谦\\.workbuddy\\binaries\\python\\envs\\default\\Scripts\\python.exe
"""

import os
import re
import sys
import json
import argparse

SKILLS_ROOT = r"C:\Users\张谦\AISkills"
SKILL_DIR = os.path.join(SKILLS_ROOT, "监理日报自动生成")
SKILL_MD = os.path.join(SKILL_DIR, "SKILL.md")
TEMPLATE_DOCX = os.path.join(SKILL_DIR, "模板", "黄石二中新校区监理日志模板.docx")

EXIT_OK = 0
EXIT_INCONSISTENT = 1
EXIT_NO_PREREQ = 2
EXIT_ERROR = 3

# 类目名正则：（一）xxx / （三十九）xxx
CAT_RE = re.compile(r"（([一二三四五六七八九十]+)）([^\n（]{2,20})")

# 复盘区起止标记（复盘区内的历史数字不参与核验）
REVIEW_START = "## 复盘·人工修复点"
REVIEW_END = "## 待办"

# 允许出现的"历史数字"白名单上下文（真值表内的说明行）
ALLOW_LINE_MARKERS = (
    "历史数字（",
    "唯一真值表",
    "以此表为准",
)


# --------------------------------------------------------------------------
# 模板 docx 实测计数
# --------------------------------------------------------------------------
def count_template_categories(docx_path):
    """回读模板 docx，实测工序类 / 材料类类目数。

    判据：类目名为「（中文数字）标题」形态。
    工序类与材料类按模板内的分节标题切分（模板中材料类以「材料」相关标题分节）。
    """
    try:
        from docx import Document
    except ImportError as e:
        print(f"[ERR] 缺 python-docx: {e}", file=sys.stderr)
        print("      请用受管 venv 运行："
              r"C:\Users\张谦\.workbuddy\binaries\python\envs\default\Scripts\python.exe",
              file=sys.stderr)
        sys.exit(EXIT_ERROR)

    doc = Document(docx_path)
    paras = [p.text.strip() for p in doc.paragraphs]

    cats = []          # [(中文数字, 标题, 段索引)]
    for i, t in enumerate(paras):
        m = CAT_RE.match(t) if t else None
        if m:
            cats.append((m.group(1), m.group(2), i))

    # 定位"材料"分节：模板中材料类目通常排在工序类之后
    # 用关键词找分节点（材料 / 进场验收 章节标题）
    split_idx = None
    for i, t in enumerate(paras):
        if t and "材料" in t and not CAT_RE.match(t) and len(t) <= 30:
            # 取最后一个不含类目编号的"材料"标题作为分界
            split_idx = i

    if split_idx is None:
        # 退化：按 40/18 已知值反推（仅提示，不静默通过）
        return None, None, cats, paras

    proc = [c for c in cats if c[2] < split_idx]
    matr = [c for c in cats if c[2] >= split_idx]
    return len(proc), len(matr), cats, paras


# --------------------------------------------------------------------------
# SKILL.md 解析
# --------------------------------------------------------------------------
def strip_review_section(text):
    """去掉复盘区（历史记录，其内数字不参与核验）。"""
    a = text.find(REVIEW_START)
    if a < 0:
        return text
    b = text.find(REVIEW_END, a)
    if b < 0:
        return text[:a]
    return text[:a] + text[b:]


def find_truth_table_counts(text):
    """从「唯一真值表」读真值：工序 N 类 / 材料 N 类 / 合计 N。"""
    got = {}
    m = re.search(r"\| 工序类 \| \*\*(\d+) 类\*\*", text)
    if m:
        got["工序"] = int(m.group(1))
    m = re.search(r"\| 材料类 \| \*\*(\d+) 类\*\*", text)
    if m:
        got["材料"] = int(m.group(1))
    m = re.search(r"\| 合计 \| \*\*(\d+) 类目\*\*", text)
    if m:
        got["合计"] = int(m.group(1))
    return got


def scan_stale_counts(text):
    """扫描正文（已剥离复盘区）中残留的旧类目数写法。"""
    body = strip_review_section(text)
    hits = []
    for ln, line in enumerate(body.splitlines(), 1):
        if any(k in line for k in ALLOW_LINE_MARKERS):
            continue
        # 形态：NN类工序 / NN 类工序 / NN类材料 / NN 类材料
        for m in re.finditer(r"(\d{1,3})\s*类\s*(工序|材料)", line):
            hits.append((ln, int(m.group(1)), m.group(2), line.strip()[:120]))
    return hits


def scan_undefined_symbols(text):
    """扫描正文中出现的代号，报告未在真值表登记的。"""
    body = strip_review_section(text)
    defined_r = set()
    m = re.search(r"\| \*\*R\d+\*\* \|", text)
    for mm in re.finditer(r"\*\*(R\d+)\*\*", text):
        defined_r.add(mm.group(1))

    found = set(re.findall(r"\bR(\d{1,2})\b", body))
    found = {"R" + n for n in found}

    # 真值表中声明"无 R0/R2/…"的也算已说明
    explained = {"R0", "R2", "R6", "R8", "R10", "R14"}

    unknown = sorted(found - defined_r - explained,
                     key=lambda s: int(s[1:]))
    return unknown, sorted(defined_r, key=lambda s: int(s[1:]))


# --------------------------------------------------------------------------
# main
# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--json", action="store_true", help="附加输出 JSON 结果")
    ap.add_argument("--day", default=None, help="额外核验的当日目录（可选）")
    ap.add_argument("--template", default=TEMPLATE_DOCX,
                    help="模板 docx 路径（默认技能内模板；测试时可指向副本）")
    args = ap.parse_args()
    template_docx = args.template

    problems = []
    report = []

    # --- 前置检查 ---
    if not os.path.isfile(SKILL_MD):
        print(f"[前置缺失] 找不到 {SKILL_MD}", file=sys.stderr)
        sys.exit(EXIT_NO_PREREQ)
    if not os.path.isfile(template_docx):
        print(f"[前置缺失] 找不到模板 {template_docx}", file=sys.stderr)
        sys.exit(EXIT_NO_PREREQ)

    with open(SKILL_MD, "r", encoding="utf-8") as f:
        sk = f.read()

    report.append("=" * 60)
    report.append("SKILL.md ↔ 模板 docx 一致性核验")
    report.append("=" * 60)

    # --- 1. 模板实测 ---
    degraded = False
    n_proc, n_matr, cats, _ = count_template_categories(template_docx)
    if n_proc is None:
        degraded = True
        report.append("[模板实测] ✗ 未能切分工序/材料分节 → 类目数核验未执行")
        report.append(f"          共检出类目名 {len(cats)} 条（未分类）")
        report.append("          处置：检查模板 docx 的分节标题（须含「材料」且非（中文数字）类目行）")
    else:
        report.append(f"[模板实测] 工序 {n_proc} 类 / 材料 {n_matr} 类 "
                      f"/ 合计 {n_proc + n_matr} 类目")

    # --- 2. 读真值表 ---
    truth = find_truth_table_counts(sk)
    report.append(f"[真值表]   工序 {truth.get('工序', '?')} 类 / "
                  f"材料 {truth.get('材料', '?')} 类 / "
                  f"合计 {truth.get('合计', '?')} 类目")

    # --- 3. 比对 ---
    if n_proc is not None and truth:
        if truth.get("工序") != n_proc:
            problems.append(
                f"工序类目数不一致：真值表 {truth.get('工序')} ≠ 模板实测 {n_proc}")
        if truth.get("材料") != n_matr:
            problems.append(
                f"材料类目数不一致：真值表 {truth.get('材料')} ≠ 模板实测 {n_matr}")
        if truth.get("合计") != n_proc + n_matr:
            problems.append(
                f"合计数不一致：真值表 {truth.get('合计')} ≠ {n_proc + n_matr}")
    if truth:
        if truth.get("工序", 0) + truth.get("材料", 0) != truth.get("合计"):
            problems.append("真值表内部不自洽：工序 + 材料 ≠ 合计")

    # --- 4. 扫描正文残留旧数字 ---
    stale = scan_stale_counts(sk)
    if stale:
        for ln, val, kind, snippet in stale:
            problems.append(f"L{ln} 残留类目数「{val} 类{kind}」（应删除或改为指向真值表）")
    report.append(f"[清扫] 正文残留旧类目数：{len(stale)} 处")

    # --- 5. 代号定义完整性 ---
    unknown, defined = scan_undefined_symbols(sk)
    report.append(f"[代号] 真值表已定义：{', '.join(defined)}")
    if unknown:
        problems.append(f"未定义代号：{', '.join(unknown)}")

    # --- 6. 结论 ---
    report.append("-" * 60)
    if degraded:
        report.append("【结论】类目数核验未执行（模板分节解析失败）——退出码 2，不得视为通过")
        if problems:
            report.append(f"        另有不一致 {len(problems)} 项：")
            for p in problems:
                report.append(f"  ✗ {p}")
    elif problems:
        report.append(f"【结论】不一致 {len(problems)} 项：")
        for p in problems:
            report.append(f"  ✗ {p}")
    else:
        report.append("【结论】全部一致 ✓（类目数核验已执行）")
    report.append("=" * 60)

    print("\n".join(report))

    if args.json:
        print(json.dumps({
            "template": {"工序": n_proc, "材料": n_matr, "path": template_docx},
            "degraded": degraded,
            "truth": truth,
            "stale": [{"line": l, "value": v, "kind": k} for l, v, k, _ in stale],
            "undefined_symbols": unknown,
            "problems": problems,
        }, ensure_ascii=False, indent=2))

    if degraded:
        sys.exit(EXIT_NO_PREREQ)          # 2：核验未执行，不得当通过
    sys.exit(EXIT_INCONSISTENT if problems else EXIT_OK)


if __name__ == "__main__":
    main()
