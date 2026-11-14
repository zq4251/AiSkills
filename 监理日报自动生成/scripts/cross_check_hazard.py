# -*- coding: utf-8 -*-
"""cross_check_hazard.py —— 日报隐患数字机器对账（v2.0 · 2026-10-17）

背景：C-26 要求 R9 安全巡查数字与落地《安全隐患汇报》/hazard_stat/清单封面**四方一致**；
      C-20 要求 R11 数字 ↔ hazard_stat 一致。此前全靠模型读四份文件人肉比对。
      本脚本把这三处（R9 / R11 / R12）与 hazard_stat 机器对账，堵"数字漂移"。

对账项（hazard_stat 为唯一真值源）：
  排查总数 / 前期遗留(=total-new_found) / 当日发现 / 已整改 / 未整改 / 超期 / 限期未到期

用法：
  python -P cross_check_hazard.py <当日目录> [--date 2026-10-14] [--docx <路径>] [--json <输出>]

退出码：
  0 = 全部一致
  1 = 存在不一致（列出差异项）
  2 = 前置缺失（当日目录 / 成品 docx / hazard_stat 不存在，无法核对）
"""
import argparse
import glob
import json
import os
import re
import sys

from docx import Document


def cell_text(doc, ri):
    return "\n".join(p.text for p in doc.tables[0].rows[ri].cells[0].paragraphs if p.text.strip())


def num(pat, text, default=None):
    m = re.search(pat, text)
    return int(m.group(1)) if m else default


def parse_overdue(text):
    m = re.search(r"超期(\d+)项", text)
    if m:
        return int(m.group(1))
    if "暂未超期" in text or "未超期" in text:
        return 0
    # R11 体例：「未整改N项按整改时限分列：限期…前N项——…」——只列限期即无超期项
    if "按整改时限分列" in text and "限期" in text:
        return 0
    return None


def parse_notdue_list(text):
    """R11「限期YYYY年M月D日前N项」逐条计数，返回 (合计, 条数)。"""
    pairs = re.findall(r"限期(\d{4})年(\d{1,2})月(\d{1,2})日前(\d+)项", text)
    if not pairs:
        return None, 0
    return sum(int(p[3]) for p in pairs), len(pairs)


def parse_r9(text):
    return {
        "total": num(r"共排查安全隐患(\d+)项", text),
        "legacy": num(r"前期遗留(\d+)项", text),
        "new": num(r"当日发现(\d+)项", text),
        "done": num(r"已整改(\d+)项", text),
        "undone": num(r"未整改(\d+)项", text),
        "overdue": parse_overdue(text),
    }


def parse_r11(text):
    d = {
        "total": num(r"共排查安全隐患(\d+)项", text),
        "legacy": num(r"前期遗留(\d+)项", text),
        "new": num(r"当日发现(\d+)项", text),
        "done": num(r"已整改(\d+)项", text),
        "undone": num(r"未整改(\d+)项", text),
        "overdue": parse_overdue(text),
    }
    nd, n_items = parse_notdue_list(text)
    d["notdue_list_sum"] = nd
    d["notdue_items"] = n_items
    return d


def parse_r12(text):
    return {"closed": num(r"本日闭环(?:隐患)?(\d+)项", text)}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("day_dir")
    ap.add_argument("--date", default=None)
    ap.add_argument("--docx", default=None)
    ap.add_argument("--json", default=None, help="附加 JSON 结果输出路径")
    args = ap.parse_args()

    day_dir = args.day_dir
    if not os.path.isdir(day_dir):
        print(f"[前置缺失] 当日目录不存在: {day_dir}", file=sys.stderr)
        return 2

    # 成品 docx
    docx = args.docx
    if not docx:
        cands = sorted(p for p in glob.glob(os.path.join(day_dir, "*监理日报*.docx"))
                       if not os.path.basename(p).startswith("~$"))
        docx = cands[-1] if cands else None
    if not docx or not os.path.isfile(docx):
        print(f"[前置缺失] 未找到监理日报 docx: {day_dir}", file=sys.stderr)
        return 2

    # 基准日
    iso = args.date
    if not iso:
        doc = Document(docx)
        m = re.search(r"(\d{4})年(\d{1,2})月(\d{1,2})日", doc.tables[0].rows[1].cells[3].text)
        if not m:
            print("[前置缺失] 无法从成品表头解析基准日（用 --date 指定）", file=sys.stderr)
            return 2
        iso = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"

    stat_path = os.path.join(day_dir, ".process", f"hazard_stat_{iso}.json")
    if not os.path.isfile(stat_path):
        print(f"[前置缺失] 未找到 {stat_path}（隐患链未跑或日期不符），无法对账", file=sys.stderr)
        return 2
    stat = json.load(open(stat_path, encoding="utf-8"))

    doc = Document(docx)
    r9, r11, r12 = parse_r9(cell_text(doc, 9)), parse_r11(cell_text(doc, 11)), parse_r12(cell_text(doc, 12))

    truth = {
        "total": stat.get("total"),
        "legacy": max(0, (stat.get("total") or 0) - (stat.get("new_found") or 0)),
        "new": stat.get("new_found"),
        "done": stat.get("done"),
        "undone": stat.get("undone"),
        "overdue": stat.get("undone_overdue"),
        "notdue": stat.get("undone_notdue"),
    }

    checks = []   # (项, 位置, 文中值, 真值, ok)

    def add(name, where, got, exp):
        ok = (got is not None and exp is not None and got == exp)
        checks.append((name, where, got, exp, ok))

    for where, parsed in (("R9 安全巡查", r9), ("R11 存在问题", r11)):
        add("排查总数", where, parsed["total"], truth["total"])
        add("前期遗留", where, parsed["legacy"], truth["legacy"])
        add("当日发现", where, parsed["new"], truth["new"])
        add("已整改", where, parsed["done"], truth["done"])
        add("未整改", where, parsed["undone"], truth["undone"])
        add("超期", where, parsed["overdue"], truth["overdue"])

    add("本日闭环", "R12 整改情况", r12["closed"], truth["done"])
    # R11 限期分列合计 ↔ 未到期数
    if r11.get("notdue_list_sum") is not None:
        add("限期分列合计", "R11 存在问题", r11["notdue_list_sum"], truth["notdue"])
    # 内部勾稽：已整改 + 未整改 = 总数
    for where, parsed in (("R9", r9), ("R11", r11)):
        if parsed["done"] is not None and parsed["undone"] is not None and parsed["total"] is not None:
            add("已整改+未整改=总数", where, parsed["done"] + parsed["undone"], parsed["total"])

    fails = [c for c in checks if not c[4]]
    print("=" * 58)
    print(f"隐患数字对账 · {os.path.basename(docx)} ｜ 基准日 {iso}")
    print("=" * 58)
    print(f"真值（hazard_stat）：总数{truth['total']} = 前期遗留{truth['legacy']} + 当日发现{truth['new']}"
          f"；已整改{truth['done']}；未整改{truth['undone']}（超期{truth['overdue']}/限期{truth['notdue']}）")
    for name, where, got, exp, ok in checks:
        print(f"  {'✓' if ok else '✗'} {name:<12} {where:<10} 文中={got} 真值={exp}")
    print("-" * 58)
    if fails:
        print(f"【结论】不一致 {len(fails)} 项：")
        for name, where, got, exp, _ in fails:
            print(f"  ✗ {name}（{where}）文中={got} ≠ 真值={exp}")
    else:
        print(f"【结论】R9/R11/R12 与 hazard_stat 全部一致 ✓（{len(checks)} 项）")
    print("=" * 58)

    if args.json:
        json.dump({"date": iso, "truth": truth,
                   "parsed": {"R9": r9, "R11": r11, "R12": r12},
                   "checks": [{"项": n, "位置": w, "文中": g, "真值": e, "ok": ok}
                              for n, w, g, e, ok in checks]},
                  open(args.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
