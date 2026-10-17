# -*- coding: utf-8 -*-
"""#2 check_consistency 假绿修复 · 3 用例测试

判据：
  T1 真实模板            → 退出码 0，报告含「全部一致」「类目数核验已执行」
  T2 分节标题去掉"材料"   → 退出码 2，报告含「核验未执行」（修复前会静默退 0）
  T3 删掉一个类目         → 退出码 1

模板副本写到 tests/_tmp/，真实模板只读。

用法：python tests/test_consistency_exit.py
"""
import os
import re
import shutil
import subprocess
import sys

from docx import Document

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
SCRIPT = os.path.join(SKILL, "scripts", "check_consistency.py")
TPL = os.path.join(SKILL, "模板", "黄石二中新校区监理日志模板.docx")
TMP = os.path.join(HERE, "_tmp")

CAT_RE = re.compile(r"（([一二三四五六七八九十]+)）([^\n（]{2,20})")
PY = sys.executable
results = []


def run(tpl_path):
    p = subprocess.run([PY, "-P", SCRIPT, "--template", tpl_path],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def check(name, ok, detail):
    results.append((name, ok, detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: {detail}")


def main():
    if not os.path.isfile(TPL):
        print(f"模板缺失: {TPL}")
        return 2

    # T1 真实模板
    code, out = run(TPL)
    check("T1 真实模板", code == 0 and "类目数核验已执行" in out, f"exit={code}")

    os.makedirs(TMP, exist_ok=True)

    # T2 分节标题去掉「材料」→ 解析退化
    t2 = os.path.join(TMP, "tpl_no_material.docx")
    shutil.copy2(TPL, t2)
    d = Document(t2)
    n_mut = 0
    for p in d.paragraphs:
        t = p.text.strip()
        if t and "材料" in t and not CAT_RE.match(t) and len(t) <= 30:
            new = t.replace("材料", "物资")
            if p.runs:
                p.runs[0].text = new
                for r in p.runs[1:]:
                    r.text = ""
            n_mut += 1
    d.save(t2)
    code, out = run(t2)
    check("T2 分节标题去掉材料字样", code == 2 and "核验未执行" in out,
          f"exit={code} 改动段={n_mut}")

    # T3 删掉一个类目 → 数量不一致
    t3 = os.path.join(TMP, "tpl_drop_cat.docx")
    shutil.copy2(TPL, t3)
    d = Document(t3)
    removed = None
    for p in d.paragraphs:
        t = p.text.strip()
        if t and CAT_RE.match(t):
            removed = t
            p._p.getparent().remove(p._p)
            break
    d.save(t3)
    code, out = run(t3)
    check("T3 删一个类目", code == 1 and "不一致" in out,
          f"exit={code} 删除={removed}")

    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n结果 {passed}/{len(results)} 通过")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
