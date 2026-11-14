# -*- coding: utf-8 -*-
"""#4 状态机 run_daily.py · 6 用例测试

判据：
  T1 dry-run        只打印计划，不落 state，退出 0
  T2 机械链 --to S04  S01-S04 全 done，退出 0，state round=1，last_good 未更新
  T3 S05 断点       无 --merge → 退出 3 且 S05=waiting；有 --merge → done
  T4 全链            渲染/复查/一致性全过 → 退出 0，last_good 更新
  T5 幂等            再跑一轮 → 退出 0 且成品指纹不变
  T6 失败隔离        人为制造 S02 失败 → 退出非 0，链停在 S02，last_good 仍是上轮好值

用法：python tests/test_run_daily.py
"""
import glob
import json
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
RUN = os.path.join(SKILL, "scripts", "run_daily.py")
SBX = os.path.join(r"D:/_daily_v2_sandbox", "10月14日").replace("\\", "/")
PROC = os.path.join(SBX, ".process")
TMP = os.path.join(HERE, "_tmp")
XLSX_SRC = r"C:/Users/张谦/Documents/xwechat_files/zhang_qian_fbdd/msg/file/2026-10/黄石二中项目2026年10月14日施工情况.xlsx"
XLSX_SBX = os.path.join(TMP, "施工情况_1014.xlsx")
SUP = os.path.join(TMP, "model_supplement_1014.json")
PY = sys.executable
results = []

sys.path.insert(0, HERE)
from _fingerprint import fingerprint  # noqa: E402


def check(name, ok, detail):
    results.append((name, ok, detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: {detail}")


def run(args):
    p = subprocess.run([PY, "-P", RUN] + args, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def state_path():
    return os.path.join(PROC, "run", "state_2026-10-14.json")


def main():
    if not os.path.isdir(PROC):
        print(f"夹具缺失: {PROC}")
        return 2
    os.makedirs(TMP, exist_ok=True)
    if not os.path.isfile(XLSX_SBX):
        shutil.copy2(XLSX_SRC, XLSX_SBX)

    # 模型补充（取自人工 JSON 的 5 字段）
    human = json.load(open(os.path.join(PROC, "生成内容.json"), encoding="utf-8"))
    model_fields = ["监理工作情况", "存在问题及处理", "整改情况", "今日进度完成情况", "明日计划分析"]
    json.dump({k: human[k] for k in model_fields}, open(SUP, "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)

    # 清理旧 state
    if os.path.isfile(state_path()):
        os.remove(state_path())

    common = ["--date", "2026-10-14", "--day-dir", SBX, "--xlsx", XLSX_SBX]

    # T1 dry-run
    code, out = run(common + ["--dry-run"])
    check("T1 dry-run", code == 0 and "DRY-RUN" in out and not os.path.isfile(state_path()),
          f"exit={code} 未落state={not os.path.isfile(state_path())}")

    # T2 机械链
    code, out = run(common + ["--to", "S04"])
    st = json.load(open(state_path(), encoding="utf-8")) if os.path.isfile(state_path()) else {}
    steps = st.get("rounds", [{}])[-1].get("steps", {}) if st else {}
    t2_ok = code == 0 and all(steps.get(s, {}).get("status") == "done"
                              for s in ("S01", "S02", "S03", "S04")) and st.get("last_good") is None \
            and st["rounds"][-1]["result"] == "partial"
    check("T2 机械链 S01-S04", t2_ok,
          f"exit={code} steps={ {k: v.get('status') for k, v in steps.items()} } "
          f"result={st['rounds'][-1]['result']} last_good={st.get('last_good')}")

    # T3 S05 断点：先移走 生成内容.json（应等待），再带 merge
    jpath = os.path.join(PROC, "生成内容.json")
    stash = jpath + ".t3stash"
    shutil.copy2(jpath, stash)
    os.remove(jpath)
    code, out = run(common + ["--from", "S05"])
    st = json.load(open(state_path(), encoding="utf-8"))
    steps = st["rounds"][-1]["steps"]
    t3a = code == 3 and steps.get("S05", {}).get("status") == "waiting"
    check("T3a S05 无 JSON 等待", t3a, f"exit={code} S05={steps.get('S05', {}).get('status')}")

    code, out = run(common + ["--from", "S05", "--merge", SUP])
    st = json.load(open(state_path(), encoding="utf-8"))
    steps = st["rounds"][-1]["steps"]
    t3b = code == 0 and steps.get("S05", {}).get("status") == "done"
    check("T3b S05 merge 后 done", t3b, f"exit={code} S05={steps.get('S05', {}).get('status')}")
    if os.path.isfile(stash):
        os.remove(stash)

    # T4 全链（S06-S08）
    code, out = run(common + ["--from", "S06"])
    st = json.load(open(state_path(), encoding="utf-8"))
    steps = st["rounds"][-1]["steps"]
    t4_ok = (code == 0 and all(steps.get(s, {}).get("status") == "done" for s in ("S06", "S07", "S08"))
             and st.get("last_good") is not None)
    check("T4 全链 + last_good", t4_ok,
          f"exit={code} steps={ {k: v.get('code') for k, v in steps.items()} } "
          f"last_good=round{st.get('last_good', {}).get('round') if st.get('last_good') else None}")

    # T5 幂等
    fp1 = fingerprint(os.path.join(SBX, "2026年10月14日监理日报.docx"))
    code, out = run(common + ["--from", "S06"])
    fp2 = fingerprint(os.path.join(SBX, "2026年10月14日监理日报.docx"))
    check("T5 幂等重跑", code == 0 and fp1 == fp2,
          f"exit={code} 指纹一致={fp1 == fp2}")

    # T6 失败隔离：坏 xlsx 让 S02 失败
    lg_before = json.load(open(state_path(), encoding="utf-8")).get("last_good")
    code, out = run(common + ["--xlsx", os.path.join(TMP, "不存在的.xlsx"), "--from", "S02", "--to", "S02"])
    st = json.load(open(state_path(), encoding="utf-8"))
    t6_ok = code != 0 and st["rounds"][-1]["result"] == "fail" and st.get("last_good") == lg_before
    check("T6 失败不毁上轮", t6_ok,
          f"exit={code} result={st['rounds'][-1]['result']} last_good保持={st.get('last_good') == lg_before}")

    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n结果 {passed}/{len(results)} 通过")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
