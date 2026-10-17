# -*- coding: utf-8 -*-
"""fix-bare-symbols.py —— 修复 DSH 核心包「裸 Symbol + 多副本」双实例故障。

原理
----
`Symbol("x")` 每次求值都是**新的**、模块私有的符号；`Symbol.for("x")` 走全局符号注册表，
同一字符串在任何副本中都是**同一个**符号。把跨包使用的身份符号改为 `Symbol.for`，
即可让多物理副本共享同一身份键——对"再次出现副本"免疫。

用法
----
    python fix-bare-symbols.py            # 只扫描报告（默认）
    python fix-bare-symbols.py --apply    # 备份并改写

已知需修（本机实测）
----
    dsh-scope : kScope / carrierKeys / scopeParents     （scope 身份）
    dsh-tools : TOOL_RUNTIME_SCHEDULER                  （工具运行时注册表键）
映射见 RULES；新增症状时按同样思路补规则。
⚠ 升级会覆盖这些文件，**每次升级后都要重跑本脚本**。
"""
import glob
import os
import shutil
import sys
import time

ROOT = os.environ.get("DSH_TOOLS_ROOT", r"C:\Users\张谦\.dsh\tools\dsh\node_modules\@deepseek-ai")

# 包名 -> [(旧文本, 新文本), ...]
RULES = {
    "dsh-scope": [
        ('const kScope = Symbol("dsh.scope");',
         'const kScope = Symbol.for("dsh.scope");'),
        ('const carrierKeys = /* @__PURE__ */ new WeakMap();',
         'const carrierKeys = globalThis[Symbol.for("dsh.scope.carrierKeys")] ??= /* @__PURE__ */ new WeakMap();'),
        ('const scopeParents = /* @__PURE__ */ new WeakMap();',
         'const scopeParents = globalThis[Symbol.for("dsh.scope.scopeParents")] ??= /* @__PURE__ */ new WeakMap();'),
    ],
    "dsh-tools": [
        ('const TOOL_RUNTIME_SCHEDULER = Symbol("@deepseek-ai/dsh-tools.scheduler");',
         'const TOOL_RUNTIME_SCHEDULER = Symbol.for("@deepseek-ai/dsh-tools.scheduler");'),
    ],
}


def main():
    apply = "--apply" in sys.argv
    stamp = time.strftime("%Y%m%d-%H%M%S")
    print("模式:", "APPLY（备份并改写）" if apply else "扫描（默认，不改动）")
    total = 0
    for pkg, rules in RULES.items():
        files = sorted(set(glob.glob(os.path.join(ROOT, "*", "node_modules", "@deepseek-ai", pkg, "lib", "index.js")) +
                         glob.glob(os.path.join(ROOT, "dsh", "node_modules", "@deepseek-ai", pkg, "lib", "index.js"))))
        print("\n[%s] 副本数 %d" % (pkg, len(files)))
        for f in files:
            try:
                txt = open(f, encoding="utf-8").read()
            except Exception as e:
                print("   读失败 %s: %s" % (f, e))
                continue
            todo = [(a, b) for a, b in rules if a in txt]
            done = [b for a, b in rules if a not in txt and b in txt]
            short = f.replace(ROOT + os.sep, "")
            print("   %-96s 待改=%d 已改=%d" % (short, len(todo), len(done)))
            if apply and todo:
                shutil.copy2(f, f + ".bak-symbol-" + stamp)
                for a, b in todo:
                    txt = txt.replace(a, b)
                open(f, "w", encoding="utf-8", newline="").write(txt)
                total += 1
    print(("\n已改写 %d 个文件（备份 *.bak-symbol-%s）" % (total, stamp)) if apply
          else "\n（扫描结束。加 --apply 执行改写）")


if __name__ == "__main__":
    main()
