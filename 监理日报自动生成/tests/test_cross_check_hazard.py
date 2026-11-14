# -*- coding: utf-8 -*-
"""#3 隐患数字对账 cross_check_hazard.py · 4 用例测试

判据：
  T1 10/14 干净样本   → exit 0，16 项全 ✓
  T2 10/13 干净样本   → exit 0
  T3 注入错数（R9 总数 8→9）→ exit 1，且点名称谓「排查总数」
  T4 缺 hazard_stat    → exit 2（不假绿）

用法：python tests/test_cross_check_hazard.py
"""
import json
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
SCRIPT = os.path.join(SKILL, "scripts", "cross_check_hazard.py")
SBX = r"D:/_daily_v2_sandbox"
TMP = os.path.join(HERE, "_tmp")
PY = sys.executable
results = []


def check(name, ok, detail):
    results.append((name, ok, detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: {detail}")


def run(day, extra=None):
    p = subprocess.run([PY, "-P", SCRIPT, day] + (extra or []), capture_output=True,
                       text=True, encoding="utf-8", errors="replace")
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def main():
    os.makedirs(TMP, exist_ok=True)

    code, out = run(os.path.join(SBX, "10月14日"))
    ok = code == 0 and "全部一致" in out and "16 项" in out
    check("T1 10/14 干净样本", ok, f"exit={code}")

    code, out = run(os.path.join(SBX, "10月13日"))
    check("T2 10/13 干净样本", code == 0 and "全部一致" in out, f"exit={code}")

    # T3 注入错数
    case = os.path.join(TMP, "xcheck_case")
    if os.path.isdir(case):
        shutil.rmtree(case)
    os.makedirs(os.path.join(case, ".process"))
    src = os.path.join(SBX, "10月14日")
    docx = os.path.join(src, "2026年10月14日监理日报.docx")
    from docx import Document
    from docx.oxml.ns import qn
    d = Document(docx)
    hit = False
    for p in d.tables[0].rows[9].cells[0].paragraphs:
        for t in p._p.iter(qn('w:t')):
            if t.text and "共排查安全隐患8项" in t.text:
                t.text = t.text.replace("共排查安全隐患8项", "共排查安全隐患9项")
                hit = True
    assert hit, "注入失败：R9 未找到「共排查安全隐患8项」"
    d.save(os.path.join(case, "2026年10月14日监理日报.docx"))
    shutil.copy2(os.path.join(src, ".process", "hazard_stat_2026-10-14.json"),
                 os.path.join(case, ".process", "hazard_stat_2026-10-14.json"))
    code, out = run(case)
    ok = code == 1 and "排查总数" in out and "R9" in out
    check("T3 注入错数必抓", ok, f"exit={code}，命中「排查总数/R9」={ok}")

    # T4 缺 hazard_stat
    code, out = run(case, extra=["--date", "2099-01-01"])
    check("T4 缺 hazard_stat 不假绿", code == 2, f"exit={code}")

    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n结果 {passed}/{len(results)} 通过")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
