# -*- coding: utf-8 -*-
"""#1 渲染日报退出码语义 · 4 用例测试

判据（全部通过才算达标）：
  T4 缺参数          → 退出码 2，且不渲染
  T2 无 生成内容.json → 退出码 2
  T3 JSON 缺硬字段    → 退出码 1，成品仍写盘（保持既有行为）
  T1 正常渲染        → 退出码 0，且指纹与改前基线一致（产物零差异）

用法：python tests/test_render_exit.py
"""
import json
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
SCRIPT = os.path.join(SKILL, "scripts", "渲染日报.py")
SBX = r"D:/_daily_v2_sandbox/10月13日"
JSON = os.path.join(SBX, ".process", "生成内容.json")
BASE = os.path.join(SBX, ".process", "基底_20261013_渲染前.docx")
OUT = os.path.join(SBX, "2026年10月13日监理日报.docx")

sys.path.insert(0, HERE)
from _fingerprint import fingerprint, diff  # noqa: E402

PY = sys.executable
results = []


def run(args):
    p = subprocess.run([PY, "-P", SCRIPT] + args, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def check(name, ok, detail):
    results.append((name, ok, detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: {detail}")


def main():
    if not os.path.isdir(SBX):
        print(f"夹具缺失: {SBX}，先跑 tests/_fixture.py")
        return 2

    # 备份真实输入，测试后还原
    bak = JSON + ".testbak"
    shutil.copy2(JSON, bak)
    try:
        # T4 缺参数
        code, out = run([SBX])
        check("T4 缺基底参数", code == 2, f"exit={code}")

        # T2 无生成内容.json
        os.remove(JSON)
        code, out = run([SBX, BASE])
        check("T2 无 生成内容.json", code == 2, f"exit={code}")
        shutil.copy2(bak, JSON)

        # T3 缺硬字段
        data = json.load(open(JSON, encoding="utf-8"))
        saved = data.pop("监理工作情况")
        json.dump(data, open(JSON, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        code, out = run([SBX, BASE])
        wrote = os.path.exists(OUT)
        check("T3 缺硬字段", code == 1 and wrote, f"exit={code} 成品写盘={wrote}")
        data["监理工作情况"] = saved
        json.dump(data, open(JSON, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

        # T1 正常渲染 + 指纹
        if os.path.exists(OUT):
            os.remove(OUT)
        code, out = run([SBX, BASE])
        base = json.load(open(os.path.join(HERE, "_baseline_1013.json"), encoding="utf-8"))["fingerprint"]
        got = fingerprint(OUT) if os.path.exists(OUT) else {}
        d = diff(base, got)
        check("T1 正常渲染", code == 0 and not d,
              f"exit={code} 指纹差异={d if d else '无'}")
    finally:
        shutil.copy2(bak, JSON)
        os.remove(bak)

    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n结果 {passed}/{len(results)} 通过")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
