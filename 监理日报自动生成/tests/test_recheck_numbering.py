# -*- coding: utf-8 -*-
"""F1 编号假绿 · 注入式 A/B 测试（样本 10/14：改造前复查 exit 0 的干净样本）

做法：把 10/14 生成的 R9 第二条编号由「2、」改为「5、」造成跳号 →
      改造前脚本应仍判「全部通过」(exit 0，假绿)；改造后应 exit 1。

判据：
  T1 改造前（基线脚本）→ exit 0（假绿复现）
  T2 改造后（当前脚本）→ exit 1，且输出含「✗ 异常」
  T3 恢复原 JSON 重渲染 → 改造后 exit 0（不误伤干净样本）

用法：python tests/test_recheck_numbering.py
"""
import json
import os
import re
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
SBX = os.path.join(r"D:/_daily_v2_sandbox", "10月14日").replace("\\", "/")
PROC = os.path.join(SBX, ".process")
RENDER = os.path.join(SKILL, "scripts", "渲染日报.py")
RECHECK = os.path.join(SKILL, "scripts", "复查日报.py")
BASE = os.path.join(PROC, "基底_20261014_渲染前.docx")
TMP = os.path.join(HERE, "_tmp")
PY = sys.executable
results = []


def check(name, ok, detail):
    results.append((name, ok, detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: {detail}")


def run(script, args):
    p = subprocess.run([PY, "-P", script] + args, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def main():
    json_path = os.path.join(PROC, "生成内容.json")
    if not os.path.isfile(json_path):
        print(f"夹具缺失: {json_path}")
        return 2
    os.makedirs(TMP, exist_ok=True)

    # 取改造前脚本（F1 修复前的提交 9394c83）
    baseline = os.path.join(TMP, "recheck_baseline.py")
    p = subprocess.run(["git", "-C", os.path.dirname(SKILL), "show",
                        "9394c83:监理日报自动生成/scripts/复查日报.py"],
                       capture_output=True, text=True, encoding="utf-8")
    if p.returncode != 0:
        print(f"取基线脚本失败: {p.stderr}")
        return 2
    open(baseline, "w", encoding="utf-8").write(p.stdout)

    keep = json_path + ".f1bak"
    shutil.copy2(json_path, keep)
    try:
        # 注入跳号
        data = json.load(open(json_path, encoding="utf-8"))
        r9 = data["监理工作情况"]
        n_before = r9
        r9_new = re.sub(r"(?m)^2、", "5、", r9, count=1)
        if r9_new == n_before:
            print("注入失败：未找到行首「2、」")
            return 2
        data["监理工作情况"] = r9_new
        json.dump(data, open(json_path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

        code_r, _ = run(RENDER, [SBX, BASE])
        code_old, out_old = run(baseline, [SBX])
        code_new, out_new = run(RECHECK, [SBX])

        check("T1 改造前假绿复现", code_old == 0,
              f"render={code_r} baseline_exit={code_old}")
        check("T2 改造后拦截", code_new == 1 and "✗ 异常" in out_new,
              f"new_exit={code_new} 含'✗ 异常'={'✗ 异常' in out_new}")
    finally:
        shutil.copy2(keep, json_path)
        os.remove(keep)

    # T3 干净样本不误伤
    run(RENDER, [SBX, BASE])
    code_clean, out_clean = run(RECHECK, [SBX])
    check("T3 干净样本仍通过", code_clean == 0, f"exit={code_clean}")

    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n结果 {passed}/{len(results)} 通过")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
