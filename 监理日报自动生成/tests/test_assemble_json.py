# -*- coding: utf-8 -*-
"""#3 B4 机械装配 · 3 用例测试（双样本 10/13 + 10/14）

判据：
  T1 机械字段 → 12 个机械字段与历史人工 生成内容.json 逐字段完全一致（两个样本各 12/12）
  T2 待模型项 → 恰 5 个；机械 ∪ 待模型 = 17 字段，互斥无遗漏（两个样本）
  T3 端到端   → 10/14：机械 + 人工5字段合并后与人工 JSON **完全相等**；
                渲染 exit 0 且指纹 = 改前基线；复查 exit 0

样本说明：10/13 早于 2026-10-14「填入模式」规则，复查会对其历史内容报 18 处（非装配引入，
           见台账 A/B 记录），故端到端「复查 exit 0」判据取 post-rule 样本 10/14。

用法：python tests/test_assemble_json.py
"""
import json
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
ASSEMBLE = os.path.join(SKILL, "scripts", "assemble_json.py")
RENDER = os.path.join(SKILL, "scripts", "渲染日报.py")
RECHECK = os.path.join(SKILL, "scripts", "复查日报.py")
TMP = os.path.join(HERE, "_tmp")
SBX_ROOT = r"D:/_daily_v2_sandbox"

SAMPLES = [
    {"day": "10月13日", "iso": "2026-10-13", "base": "基底_20261013_渲染前.docx", "fp": "_baseline_1013.json"},
    {"day": "10月14日", "iso": "2026-10-14", "base": "基底_20261014_渲染前.docx", "fp": "_baseline_1014.json"},
]
MODEL_FIELDS = {"监理工作情况", "存在问题及处理", "整改情况", "今日进度完成情况", "明日计划分析"}
PY = sys.executable
results = []


def check(name, ok, detail):
    results.append((name, ok, detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: {detail}")


def run(args):
    p = subprocess.run([PY, "-P"] + args, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def sbx(s):
    return os.path.join(SBX_ROOT, s["day"]).replace("\\", "/")


def main():
    os.makedirs(TMP, exist_ok=True)
    all_mech, all_pend, all_cover = [], [], []

    for s in SAMPLES:
        d = sbx(s)
        proc = os.path.join(d, ".process")
        if not os.path.isdir(proc):
            print(f"夹具缺失: {proc}，先跑 tests/_fixture.py --date {s['iso']}")
            return 2
        human_path = os.path.join(TMP, f"human_{s['iso']}.json")
        if not os.path.isfile(human_path):
            shutil.copy2(os.path.join(proc, "生成内容.json"), human_path)
        human = json.load(open(human_path, encoding="utf-8"))

        code, out = run([ASSEMBLE, d])
        if code != 0:
            print(out)
            check(f"{s['day']} 装配执行", False, f"exit={code}")
            return 1
        mech = json.load(open(os.path.join(proc, "生成内容_机械.json"), encoding="utf-8"))
        pend = json.load(open(os.path.join(proc, "待模型项.json"), encoding="utf-8"))

        bad = [f"{k}" for k, v in mech.items() if human.get(k) != v]
        all_mech.append((s["day"], len(mech), bad))

        pend_keys = [x["字段"] for x in pend["待模型字段"]]
        set_ok = set(pend_keys) == MODEL_FIELDS and len(pend_keys) == 5
        union = set(mech) | set(pend_keys)
        cover_ok = union == set(human.keys()) and not (set(mech) & MODEL_FIELDS)
        all_pend.append((s["day"], set_ok, cover_ok, len(union), len(human)))
        all_cover.append(cover_ok)

    # T1
    ok1 = all(not bad for _, _, bad in all_mech)
    detail1 = "；".join(f"{day} {n} 项差异{len(bad)}" for day, n, bad in all_mech)
    if not ok1:
        detail1 += " → " + "；".join(f"{day}:{'、'.join(bad)}" for day, _, bad in all_mech if bad)
    check("T1 机械字段逐字段一致（双样本）", ok1, detail1)

    # T2
    ok2 = all(s_ok and c_ok for _, s_ok, c_ok, _, _ in all_pend)
    detail2 = "；".join(f"{day} 待模型={5 if s_ok else '异常'}/{u}∪={h}" for day, s_ok, c_ok, u, h in all_pend)
    check("T2 待模型项不多不少（双样本）", ok2,
          "；".join(f"{day} 待模型5项 并集{u}/人工{h} 互斥✓" for day, s_ok, c_ok, u, h in all_pend) if ok2 else detail2)

    # T3 —— 10/14 端到端
    s = SAMPLES[1]
    d = sbx(s)
    proc = os.path.join(d, ".process")
    human = json.load(open(os.path.join(TMP, f"human_{s['iso']}.json"), encoding="utf-8"))
    sup_path = os.path.join(TMP, "model_supplement_1014.json")
    json.dump({k: human[k] for k in MODEL_FIELDS},
              open(sup_path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

    orig = os.path.join(proc, "生成内容.json")
    keep = orig + ".testkeep"
    shutil.copy2(orig, keep)
    try:
        code_m, _ = run([ASSEMBLE, d, "--merge", sup_path])
        merged = json.load(open(orig, encoding="utf-8"))
        eq_human = merged == human

        out_docx = os.path.join(d, f"{s['iso'][:4]}年{int(s['iso'][5:7])}月{int(s['iso'][8:10])}日监理日报.docx")
        if os.path.exists(out_docx):
            os.remove(out_docx)
        code_r, out_r = run([RENDER, d, os.path.join(proc, s["base"])])
        sys.path.insert(0, HERE)
        from _fingerprint import fingerprint, diff
        base = json.load(open(os.path.join(HERE, s["fp"]), encoding="utf-8"))["fingerprint"]
        got = fingerprint(out_docx) if os.path.exists(out_docx) else {}
        d_fp = diff(base, got)
        code_c, out_c = run([RECHECK, d])
        ok3 = code_m == 0 and eq_human and code_r == 0 and not d_fp and code_c == 0
        check("T3 端到端（合并≡人工→渲染→复查）", ok3,
              f"merge={code_m} 合并≡人工={eq_human} render={code_r} 指纹差异={d_fp or '无'} recheck={code_c}")
        if not ok3:
            print("\n".join(out_c.splitlines()[-15:]))
    finally:
        shutil.copy2(keep, orig)
        os.remove(keep)

    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n结果 {passed}/{len(results)} 通过")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
