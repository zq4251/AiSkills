# -*- coding: utf-8 -*-
"""run_daily.py —— 监理日报链状态机（v2.0 · 2026-10-17）

把日报链 8 个动作串成单一编排：断点续跑、每步落盘、每步计时、闸门不过不更新 last_good。
参照隐患链 run_hazard.py 的骨架（STEPS / rounds[] / last_good），**独立成链，不并入隐患链**。

工序（唯一定义处，改这里）：
  S01 unify_pics     图片统一（4:3 → 1600×1200）
  S02 extract_xlsx   施工情况机械提取（人数/机械/天气/区域计划）
  S03 match_template 模板预分类（命中/近似/未命中）
  S04 assemble_json  B4 机械装配 12 字段 + 待模型项清单
  S05 model_json     模型/AI 补齐 5 字段（唯一断点；缺 → 等，不算失败）
  S06 render         渲染成品（退出码 0/1/2）
  S07 recheck        复查（版式/编号/风格/数量/图片闸门）
  S08 consistency    SKILL.md ↔ 模板一致性

用法：
  python -P run_daily.py --date 2026-10-13                 # 跑全链
  python -P run_daily.py --date 2026-10-13 --dry-run       # 只打印计划与现状
  python -P run_daily.py --date 2026-10-13 --to S04        # 只跑到机械装配（不等模型）
  python -P run_daily.py --date 2026-10-13 --merge <补充.json>   # S05 用补充 JSON 合并
  python -P run_daily.py --date 2026-10-13 --from S06      # 从渲染续跑
  python -P run_daily.py --date 2026-10-13 --xlsx <路径>   # S02 显式指定施工情况 xlsx

退出码：
  0 = 全链通过（S07/S08 均 0，last_good 已更新）
  1 = 某硬性步未过（渲染缺字段 / 复查 / 一致性）
  2 = 前置缺失（当日目录、基底 docx、脚本不存在）
  3 = 停在 S05 等待模型补齐（唯一断点，非错误）
"""
import argparse
import glob
import json
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
RUN_DIR = ".process/run"
MODEL_FIELDS = ["监理工作情况", "存在问题及处理", "整改情况", "今日进度完成情况", "明日计划分析"]
FULL_KEYS = (["日期", "星期", "上午天气", "下午天气", "最高最低气温", "湿度", "风向", "风力",
              "各区域人数统计", "现场作业机械", "施工进展情况今日计划"] + MODEL_FIELDS + ["图片"])

STEPS = [
    ("S01", "unify_pics", "图片统一"),
    ("S02", "extract_xlsx", "施工情况提取"),
    ("S03", "match_template", "模板预分类"),
    ("S04", "assemble_json", "B4 机械装配"),
    ("S05", "model_json", "模型补齐（断点）"),
    ("S06", "render", "渲染成品"),
    ("S07", "recheck", "复查"),
    ("S08", "consistency", "一致性核验"),
]
STEP_IDS = [s[0] for s in STEPS]


def _log(msg):
    print(msg, flush=True)


def day_dir_for(date_iso, root=None):
    y, m, d = date_iso.split("-")
    base = root or r"D:\项目\黄石二中\监理日志"
    return os.path.join(base, f"{y}年{int(m)}月", f"{int(m)}月{int(d)}日")


def load_state(day_dir, date_iso):
    p = os.path.join(day_dir, RUN_DIR, f"state_{date_iso}.json")
    if os.path.isfile(p):
        with open(p, "r", encoding="utf-8") as f:
            return json.load(f)
    return {"date": date_iso, "round": 0, "rounds": [], "last_good": None}


def save_state(day_dir, date_iso, state):
    d = os.path.join(day_dir, RUN_DIR)
    os.makedirs(d, exist_ok=True)
    with open(os.path.join(d, f"state_{date_iso}.json"), "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=1)


def write_step(day_dir, date_iso, code, sid, rec):
    d = os.path.join(day_dir, RUN_DIR)
    os.makedirs(d, exist_ok=True)
    with open(os.path.join(d, f"step{code}_{sid}.json"), "w", encoding="utf-8") as f:
        json.dump(rec, f, ensure_ascii=False, indent=1)


def run_cmd(args, timeout=300):
    t0 = time.time()
    p = subprocess.run(args, capture_output=True, text=True, encoding="utf-8",
                       errors="replace", timeout=timeout)
    return p.returncode, (p.stdout or "") + (p.stderr or ""), round(time.time() - t0, 2)


def find_base(day_dir):
    cands = glob.glob(os.path.join(day_dir, ".process", "基底_*_渲染前.docx"))
    return cands[-1] if cands else None


def main():
    ap = argparse.ArgumentParser(description="监理日报链状态机")
    ap.add_argument("--date", required=True, help="YYYY-MM-DD")
    ap.add_argument("--day-dir", default=None, help="覆盖当日目录推导")
    ap.add_argument("--log-root", default=None, help="数据根（沙盒用）")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--from", dest="step_from", default=None)
    ap.add_argument("--to", dest="step_to", default=None)
    ap.add_argument("--merge", default=None, help="S05 模型补充 JSON")
    ap.add_argument("--xlsx", default=None, help="S02 施工情况 xlsx 路径")
    ap.add_argument("--base", default=None, help="S06 基底 docx 路径")
    args = ap.parse_args()

    date_iso = args.date.replace("/", "-")
    day_dir = args.day_dir or day_dir_for(date_iso, args.log_root)
    if not os.path.isdir(day_dir):
        _log(f"[前置缺失] 当日目录不存在: {day_dir}")
        return 2

    lo = STEP_IDS.index(args.step_from) if args.step_from else 0
    hi = STEP_IDS.index(args.step_to) if args.step_to else len(STEPS) - 1
    if args.step_from and args.step_from not in STEP_IDS:
        _log(f"[参数错误] --from 必须是 {STEP_IDS}")
        return 2
    if args.step_to and args.step_to not in STEP_IDS:
        _log(f"[参数错误] --to 必须是 {STEP_IDS}")
        return 2

    state = load_state(day_dir, date_iso)

    _log("=" * 62)
    _log(f"监理日报链 · {date_iso} ｜ 目录 {day_dir}")
    _log(f"本仓根 {SKILL} ｜ 数据根 {args.log_root or r'D:\\项目\\黄石二中\\监理日志'}")
    _log("=" * 62)
    _log(f"轮次 round={state['round'] + 1} ｜ last_good={state.get('last_good')}")
    _log(f"计划执行 {STEP_IDS[lo]} → {STEP_IDS[hi]}（共 {hi - lo + 1} 步）")

    if args.dry_run:
        _log("\n[DRY-RUN] 工序清单：")
        for i, (sid, _, name) in enumerate(STEPS):
            mark = "→" if lo <= i <= hi else " "
            _log(f"  {mark} {sid} {name}")
        if state["rounds"]:
            last = state["rounds"][-1]
            _log(f"\n上轮 round={last['round']} 结果={last.get('result')} "
                 f"耗时={last.get('total_secs')}s")
        _log("\n[DRY-RUN] 未落盘")
        return 0

    round_no = state["round"] + 1
    rec_round = {"round": round_no, "started": time.strftime("%H:%M:%S"),
                 "steps": {}, "result": None, "total_secs": None}
    t_chain = time.time()
    exit_code = 0

    for i in range(lo, hi + 1):
        sid, action, name = STEPS[i]
        code = f"{i + 1:02d}"
        proc = os.path.join(day_dir, ".process")

        # ---- S05 断点步：模型补齐 ----
        if action == "model_json":
            jpath = os.path.join(proc, "生成内容.json")
            if args.merge:
                cmd = [sys.executable, "-P", os.path.join(HERE, "assemble_json.py"),
                       day_dir, "--merge", args.merge]
                rc, out, secs = run_cmd(cmd)
                ok = rc == 0 and os.path.isfile(jpath)
                detail = f"merge 退出 {rc}"
            else:
                ok = os.path.isfile(jpath)
                detail = "生成内容.json 已存在" if ok else "等待模型补齐 5 字段"
                rc, out, secs = (0 if ok else 3), "", 0.0
            if ok:
                try:
                    data = json.load(open(jpath, encoding="utf-8"))
                    miss = [k for k in FULL_KEYS if not str(data.get(k, "")).strip()]
                    if miss:
                        ok, rc = False, 1
                        detail = f"字段缺失: {'、'.join(miss)}"
                except Exception as e:
                    ok, rc = False, 2
                    detail = f"JSON 解析失败: {e}"
            rec_round["steps"][sid] = {"status": "done" if ok else ("waiting" if rc == 3 else "fail"),
                                       "code": rc, "secs": secs, "detail": detail}
            write_step(day_dir, date_iso, code, sid, rec_round["steps"][sid])
            _log(f"[{sid}] {name}: {'✓' if ok else ('⏸ 等待' if rc == 3 else '✗')} "
                 f"{detail}（{secs}s）")
            if not ok:
                exit_code = rc
                break
            continue

        # ---- 其余步骤：子进程调用脚本 ----
        if action == "unify_pics":
            cmd = [sys.executable, "-P", os.path.join(HERE, "unify_pics.py"), day_dir]
        elif action == "extract_xlsx":
            cmd = [sys.executable, "-P", os.path.join(HERE, "extract_xlsx.py"),
                   "--date", date_iso, "--json", os.path.join(proc, "施工情况提取.json")]
            if args.xlsx:
                cmd += ["--xlsx", args.xlsx]
        elif action == "match_template":
            cmd = [sys.executable, "-P", os.path.join(HERE, "match_template.py"), day_dir]
        elif action == "assemble_json":
            cmd = [sys.executable, "-P", os.path.join(HERE, "assemble_json.py"), day_dir]
        elif action == "render":
            base = args.base or find_base(day_dir)
            if not base:
                rec_round["steps"][sid] = {"status": "fail", "code": 2, "secs": 0,
                                           "detail": "找不到基底 docx（.process/基底_*_渲染前.docx）"}
                write_step(day_dir, date_iso, code, sid, rec_round["steps"][sid])
                _log(f"[{sid}] {name}: ✗ 找不到基底 docx")
                exit_code = 2
                break
            cmd = [sys.executable, "-P", os.path.join(HERE, "渲染日报.py"), day_dir, base]
        elif action == "recheck":
            cmd = [sys.executable, "-P", os.path.join(HERE, "复查日报.py"), day_dir]
        elif action == "consistency":
            cmd = [sys.executable, "-P", os.path.join(HERE, "check_consistency.py")]
        else:
            _log(f"[内部错误] 未实现步骤 {action}")
            exit_code = 2
            break

        try:
            rc, out, secs = run_cmd(cmd)
        except subprocess.TimeoutExpired:
            rc, out, secs = 2, "超时", 300.0

        # match_template 退 1 = 有近似/未命中（提示）；assemble 退 1 = 有告警；
        # unify_pics 退 1 = 当日无图（正常，不是失败）
        soft_ok = (action == "match_template" and rc in (0, 1)) or \
                  (action == "assemble_json" and rc in (0, 1)) or \
                  (action == "unify_pics" and rc in (0, 1))
        ok = rc == 0 or soft_ok
        rec_round["steps"][sid] = {"status": "done" if ok else "fail", "code": rc,
                                   "secs": secs, "detail": out.strip().splitlines()[-1][:80] if out.strip() else ""}
        write_step(day_dir, date_iso, code, sid, rec_round["steps"][sid])
        _log(f"[{sid}] {name}: {'✓' if ok else '✗'} 退出 {rc}（{secs}s）"
             + ("" if ok else f"  {rec_round['steps'][sid]['detail']}"))
        if not ok:
            exit_code = rc if rc else 1
            break

    rec_round["total_secs"] = round(time.time() - t_chain, 2)
    rec_round["finished"] = time.strftime("%H:%M:%S")

    # 闸门：只有跑到 S08 且全 0 才更新 last_good
    done_ids = [s for s, r in rec_round["steps"].items() if r["status"] == "done"]
    gate_ok = (exit_code == 0 and hi == len(STEPS) - 1
               and rec_round["steps"].get("S07", {}).get("code") == 0
               and rec_round["steps"].get("S08", {}).get("code") == 0)
    rec_round["result"] = ("pass" if gate_ok else
                           ("waiting" if exit_code == 3 else
                            ("partial" if exit_code == 0 else "fail")))

    state["round"] = round_no
    state["rounds"].append(rec_round)
    state["rounds"] = state["rounds"][-10:]
    if gate_ok:
        state["last_good"] = {"round": round_no, "at": time.strftime("%Y-%m-%d %H:%M:%S"),
                              "steps": len(done_ids)}
    save_state(day_dir, date_iso, state)

    _log("-" * 62)
    _log(f"本轮 round={round_no} 结果={rec_round['result']} 总耗时={rec_round['total_secs']}s "
         f"完成 {len(done_ids)}/{hi - lo + 1} 步")
    if gate_ok:
        _log(f"last_good 已更新 → round {round_no}")
    elif rec_round["result"] == "waiting":
        _log("停在 S05：请模型补齐 5 字段后，用 --merge <补充.json> 或直接写入 生成内容.json 再续跑")
    _log(f"状态文件: {os.path.join(day_dir, RUN_DIR, f'state_{date_iso}.json')}")
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
