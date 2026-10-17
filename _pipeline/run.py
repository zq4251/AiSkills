# -*- coding: utf-8 -*-
"""隐患清单链 · 唯一控制流入口（12-Factor Agents · Factor 8: Own your control flow）

🧊 历史材料（2026-10-13 治理裁定 D1 冻结）——不得作为入口调用。
   本脚本是隐患链重建前的骨架草案，从未接入任何 SKILL.md。
   现行唯一主入口 = skill `安全隐患清单流水线-10月版`（scripts/run_hazard.py）。
   保留本文件仅为追溯设计意图，请勿执行。

设计目标
--------
把「工序顺序」从自然语言规范里搬进代码。AI 只负责「决定要不要跑」和
「看结果决定下一步」，不再负责「记住先跑哪步、后跑哪步」。

三条铁律
--------
1. 唯一入口：本脚本是隐患链唯一编排入口。各子脚本若被直接调用，
   应打印提示并 exit 2（由 modify_subscripts.py 统一注入守卫）。
2. 状态与 docx 解耦：状态落 <项目根>/.pipeline/<date>/state.json，
   不再挂在 docx 父目录（原 state.py 的缺陷：换目录即失联）。
3. 三色退出码：0=完成 / 3=需人工介入 / 2=前置缺失 / 1=脚本错误。

A11 跨日去重特例（2026-10-08 用户决策）
--------------------------------------
去重不设人工闸门，一口气跑完——因为用户会离开电脑，卡在半路次日补跑更糟。
改为：删前落 dry-run 清单 + 备份 → 自动执行 → 删后自动级联重跑
A12 统计 / A13 封面 / A14 汇报 → 交付时醒目打印删除行数与清单路径。
备份即后悔药。

用法
----
    run.py status   <项目根> [--date 2026-10-08]
    run.py next     <项目根> [--date ...]           # 只报下一步该跑什么
    run.py step     <项目根> <步骤名> [--date ...]  # 跑单步
    run.py run      <项目根> [--date ...]           # 连续跑到需要人工介入为止
    run.py bypass   <项目根> <步骤名> --reason "..." --i-am-sure

纯标准库，无第三方依赖。
"""
from __future__ import annotations

import argparse
import datetime
import json
import os
import shutil
import subprocess
import sys

# ---------------------------------------------------------------- 常量

PY = r"C:\Users\张谦\.workbuddy\binaries\python\envs\default\Scripts\python.exe"
SKILLS_ROOT = r"C:\Users\张谦\AISkills"

# 三色退出码
EXIT_OK = 0        # 完成
EXIT_ERROR = 1     # 脚本错误
EXIT_NO_PREREQ = 2 # 前置缺失 / 被非法直调
EXIT_HUMAN = 3     # 需要人工介入

# ---------------------------------------------------------------- 节点定义
# 每个节点：
#   script   相对 SKILLS_ROOT 的脚本路径（None = 无脚本，纯人工/纯逻辑节点）
#   argv     生成命令行参数的函数（ctx 提供 docx/pics_dir/yesterday/date 等）
#   requires 前置步骤名列表（全链校验，非单点）
#   writes   本节点会写 docx / 落产物（用于 D7 同动作多入口追溯）
#   gate     是否为人工闸门（True 则跑前 paused + exit 3）
#   note     边界说明

NODES: dict[str, dict] = {
    "a0_locate": {
        "script": "监理日志日常流水线/scripts/locate_yesterday.py",
        "argv": lambda c: ["--date", c["date"]],
        "requires": [],
        "writes": False,
        "gate": False,
        "note": "只读定位昨日清单；退出码 0/1/2/3 四种语义，由骨架统一转译为三色",
    },
    "a1_init": {
        "script": "监理日志日常流水线/scripts/init_today.py",
        "argv": lambda c: ["--date", c["date"]] + (["--yesterday", c["yesterday"]] if c.get("yesterday") else []),
        "requires": ["a0_locate"],
        "writes": True,
        "gate": False,
        "note": "建今日清单 docx，写操作",
    },
    "a2_seqcheck": {
        "script": None,
        "argv": None,
        "requires": ["a1_init"],
        "writes": False,
        "gate": False,
        "note": "两日序号一致性校验（内嵌于 run_pipeline.py::seq_check），只读",
    },
    "a3_scan": {
        "script": "隐患图片映射插入/scripts/scan_pics.py",
        "argv": lambda c: [c["docx"], "--pics-dir", c["pics_dir"], "-w", c["workdir"]],
        "requires": ["a2_seqcheck"],
        "writes": False,
        "gate": False,
        "note": "扫图 → _scan.json，只读",
    },
    "a4_match": {
        "script": "隐患图片映射插入/scripts/match_verify.py",
        "argv": lambda c: ["--scan", os.path.join(c["workdir"], "_scan.json"), "-w", c["workdir"]],
        "requires": ["a3_scan"],
        "writes": False,
        "gate": False,
        "note": "配对判定 → _match.json / _待补全.json / _match_after.json，只读",
    },
    "a5_insert": {
        "script": "隐患图片映射插入/scripts/insert_pics.py",
        "argv": lambda c: [
            c["docx"],
            "--match", os.path.join(c["workdir"], "_match.json"),
            "--pending", os.path.join(c["workdir"], "_待补全.json"),
            "--match-after", os.path.join(c["workdir"], "_match_after.json"),
            "-w", c["workdir"],
            "--date", c["date_cn"],
        ],
        "requires": ["a4_match"],
        "writes": True,
        "gate": False,
        "note": "插入图片 → _工作.docx。★ 必须单跑，禁止整条 run_pipeline 一遍过",
    },
    "a6_verify_landing": {
        "script": None,
        "argv": None,
        "requires": ["a5_insert"],
        "writes": False,
        "gate": False,
        "note": "落地校验：重读 docx 比对 _match.json 真实落点；fail_count>0 即拦截（唯一真护栏）",
    },
    "a7_fill": {
        "script": "隐患图片映射插入/scripts/fill_content.py",
        "argv": lambda c: [
            c["workdocx"], "--scan", os.path.join(c["workdir"], "_scan.json"), "--date", c["date_cn"],
        ],
        "requires": ["a6_verify_landing"],
        "writes": True,
        "gate": False,
        "note": "按图→行映射补内容，就地改工作件",
    },
    "a8_review_pics": {
        "script": "隐患图片映射插入/scripts/review_pics.py",
        "argv": lambda c: [
            "--docx", c["workdocx"],
            "--scan", os.path.join(c["workdir"], "_scan.json"),
            "--match", os.path.join(c["workdir"], "_match.json"),
            "--pending", os.path.join(c["workdir"], "_待补全.json"),
            "-w", c["workdir"],
        ],
        "requires": ["a7_fill"],
        "writes": False,
        "gate": False,
        "note": "图片审查 → _审查报告.md，只读",
    },
    "a9_respond_change": {
        "script": "隐患图片映射插入/scripts/respond_change.py",
        "argv": lambda c: [
            c["workdocx"],
            "--stat", os.path.join(c["workdir"], "_scan.json"),
            "--match", os.path.join(c["workdir"], "_match.json"),
            "--pending", os.path.join(c["workdir"], "_待补全.json"),
            "-w", c["workdir"],
        ],
        "requires": ["a7_fill"],
        "writes": False,
        "gate": False,
        "note": "内容审查；非 PASS 则 exit 1（骨架原样透传）",
    },
    "a10_layout": {
        "script": "安全隐患排版修改/layout_chain.py",
        "argv": lambda c: [c["docx"], "--date", c["date_cn"]],
        "requires": ["a8_review_pics", "a9_respond_change"],
        "writes": True,
        "gate": False,
        "note": "★ 原设计无闸门无阶段标记，收口闸门三项：页脚页码 / 图片像素下限 / 尺寸口径一致性",
    },
    "a11_dedup": {
        "script": "hazard-crossday-dedup/scripts/hazard_crossday_dedup.py",
        "argv": lambda c: ["--yesterday", c["yesterday"], "--today", c["docx"]],
        "requires": ["a10_layout"],
        "writes": True,
        "gate": False,          # 用户决策：不设人工闸门，一口气跑完
        "destructive": True,    # 删行：跑前强制 dry-run + 备份
        "cascade": ["a12_stat", "a13_cover", "a14_report"],  # 删行后自动级联失效并重跑
        "note": "★ 删行破坏性。跑前落 dry-run 清单 + 备份到 .process/，跑后级联重跑统计/封面/汇报",
    },
    "a12_stat": {
        "script": "hazard-rectification-stat/scripts/hazard_stat.py",
        "argv": lambda c: [c["docx"], "--date", c["date"]],
        "requires": ["a11_dedup"],
        "writes": False,
        "gate": False,
        "note": "统计 → .process/hazard_stat_<date>.json",
    },
    "a13_cover": {
        "script": "隐患图片映射插入/scripts/sync_cover.py",
        "argv": lambda c: [c["docx"]],
        "requires": ["a12_stat"],
        "writes": True,
        "gate": False,
        "note": "封面回写（就地覆盖）",
    },
    "a14_report": {
        "script": "安全隐患汇报生成/scripts/gen_report.py",
        "argv": lambda c: [c["docx"], "--stat", c["stat_json"], "--date", c["date"]],
        "requires": ["a13_cover"],
        "writes": True,
        "gate": False,
        "note": "汇报生成 → 汇报 md",
    },
}

ORDER = list(NODES.keys())


# ---------------------------------------------------------------- 状态

def state_dir(project_root: str, date: str) -> str:
    return os.path.join(project_root, ".pipeline", date)


def state_path(project_root: str, date: str) -> str:
    return os.path.join(state_dir(project_root, date), "state.json")


def read_state(project_root: str, date: str) -> dict:
    p = state_path(project_root, date)
    if not os.path.exists(p):
        return {"date": date, "steps": {}, "guard_bypassed": []}
    with open(p, "r", encoding="utf-8") as f:
        return json.load(f)


def write_state(project_root: str, date: str, data: dict) -> None:
    os.makedirs(state_dir(project_root, date), exist_ok=True)
    p = state_path(project_root, date)
    tmp = p + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, p)


def mark(project_root: str, date: str, step: str, status: str,
         exit_code: int | None = None, artifact: str | None = None,
         **extra) -> dict:
    data = read_state(project_root, date)
    rec = data["steps"].get(step, {})
    rec.update({
        "status": status,
        "ts": datetime.datetime.now().isoformat(timespec="seconds"),
    })
    if exit_code is not None:
        rec["exit"] = exit_code
    if artifact:
        rec["artifact"] = artifact
    rec.update(extra)
    data["steps"][step] = rec
    write_state(project_root, date, data)
    return data


def invalidate(project_root: str, date: str, steps: list[str]) -> None:
    """把某些步骤标记为 stale（前置变更后失效，必须重跑）。"""
    data = read_state(project_root, date)
    for s in steps:
        if s in data["steps"]:
            data["steps"][s]["status"] = "stale"
    write_state(project_root, date, data)


def check_requires(project_root: str, date: str, step: str) -> tuple[bool, list[str]]:
    data = read_state(project_root, date)
    missing = []
    for req in NODES[step]["requires"]:
        rec = data["steps"].get(req)
        if not rec or rec.get("status") != "done":
            missing.append(req)
    return (len(missing) == 0), missing


def next_step(project_root: str, date: str) -> str | None:
    data = read_state(project_root, date)
    for s in ORDER:
        rec = data["steps"].get(s)
        if not rec or rec.get("status") not in ("done", "skipped"):
            return s
    return None


# ---------------------------------------------------------------- 执行

def build_ctx(project_root: str, date: str, docx: str | None,
              pics_dir: str | None, yesterday: str | None) -> dict:
    d = datetime.date.fromisoformat(date)
    workdir = os.path.join(project_root, ".pipeline", date, "run")
    os.makedirs(workdir, exist_ok=True)
    return {
        "date": date,
        "date_cn": "%d年%d月%d日" % (d.year, d.month, d.day),
        "project_root": project_root,
        "docx": docx,
        "workdocx": docx,
        "pics_dir": pics_dir,
        "yesterday": yesterday,
        "workdir": workdir,
        "stat_json": os.path.join(project_root, ".process", "hazard_stat_%s.json" % date),
    }


def run_script(ctx: dict, step: str) -> int:
    node = NODES[step]
    script = node["script"]
    if script is None:
        print("[%s] 逻辑节点（无独立脚本）：%s" % (step, node["note"]))
        return EXIT_OK
    path = os.path.join(SKILLS_ROOT, script)
    if not os.path.exists(path):
        print("[%s] ✗ 脚本不存在: %s" % (step, path))
        return EXIT_ERROR
    cmd = [PY, path] + node["argv"](ctx)
    print("[%s] $ %s" % (step, " ".join(os.path.basename(x) if x.startswith(SKILLS_ROOT) else x for x in cmd[1:])))
    r = subprocess.run(cmd, capture_output=False, text=True,
                       encoding="utf-8", errors="replace")
    return r.returncode


def do_step(project_root: str, date: str, step: str, ctx: dict,
            auto: bool = False) -> int:
    node = NODES[step]

    ok, missing = check_requires(project_root, date, step)
    if not ok:
        print("[%s] ✗ 前置缺失：%s" % (step, ", ".join(missing)))
        print("      必须先完成：%s" % " → ".join(missing))
        mark(project_root, date, step, "blocked", exit_code=EXIT_NO_PREREQ, missing=missing)
        return EXIT_NO_PREREQ

    if node.get("gate"):
        print("[%s] ⏸ 人工闸门：%s" % (step, node["note"]))
        mark(project_root, date, step, "paused")
        return EXIT_HUMAN

    # ★ 破坏性节点：跑前 dry-run + 备份
    if node.get("destructive"):
        print("[%s] ⚠ 破坏性节点（删行），先落 dry-run 清单与备份" % step)
        dedup_script = os.path.join(SKILLS_ROOT, node["script"])
        dry_cmd = [PY, dedup_script, "--yesterday", ctx["yesterday"],
                   "--today", ctx["docx"], "--dry-run"]
        rd = subprocess.run(dry_cmd, capture_output=True, text=True,
                            encoding="utf-8", errors="replace")
        dry_dir = os.path.join(project_root, ".pipeline", date)
        os.makedirs(dry_dir, exist_ok=True)
        dry_file = os.path.join(dry_dir, "dedup_dryrun.txt")
        with open(dry_file, "w", encoding="utf-8") as f:
            f.write(rd.stdout or "")
            if rd.stderr:
                f.write("\n--stderr--\n" + rd.stderr)
        bak_dir = os.path.join(project_root, ".process", "dedup_备份")
        os.makedirs(bak_dir, exist_ok=True)
        bak = os.path.join(bak_dir, os.path.basename(ctx["docx"]).replace(".docx", "_去重前.docx"))
        shutil.copy2(ctx["docx"], bak)
        print("      dry-run 清单：%s" % dry_file)
        print("      去重前备份：%s" % bak)

    rc = run_script(ctx, step)
    if rc == EXIT_OK:
        mark(project_root, date, step, "done", exit_code=0)
        print("[%s] ✓ done" % step)
        # 级联失效
        for s in node.get("cascade", []):
            invalidate(project_root, date, [s])
            print("      [级联] %s 已标记 stale，需重跑" % s)
        return EXIT_OK

    # 把子脚本的退出码转译成三色
    tri = EXIT_NO_PREREQ if rc == 2 else (EXIT_HUMAN if rc == 3 else EXIT_ERROR)
    mark(project_root, date, step, "failed", exit_code=rc)
    print("[%s] ✗ 退出码 %d → 三色 %d" % (step, rc, tri))
    return tri


def print_status(project_root: str, date: str) -> None:
    data = read_state(project_root, date)
    print("\n=== 隐患链状态  %s ===" % date)
    print("%-18s %-10s %-8s %s" % ("步骤", "状态", "退出码", "备注"))
    print("-" * 72)
    for s in ORDER:
        rec = data["steps"].get(s, {})
        st = rec.get("status", "—")
        code = rec.get("exit", "")
        nm = NODES[s]["note"][:32]
        icon = {"done": "✓", "failed": "✗", "blocked": "⊘",
                "paused": "⏸", "stale": "↻"}.get(st, " ")
        print("%-18s %s%-9s %-8s %s" % (s, icon, st, code, nm))
    bp = data.get("guard_bypassed", [])
    if bp:
        print("\n⚠ 已绕过的护栏（%d 条）：" % len(bp))
        for b in bp:
            print("   • %s @ %s  原因：%s" % (b.get("step"), b.get("ts"), b.get("reason")))
    nx = next_step(project_root, date)
    print("\n下一步：%s" % (nx or "全部完成"))
    print()


# ---------------------------------------------------------------- 入口

def main() -> int:
    ap = argparse.ArgumentParser(
        description="隐患清单链唯一控制流入口",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    ap.add_argument("action", choices=["status", "next", "step", "run", "bypass"])
    ap.add_argument("project_root", help="项目根目录（如 D:/项目/黄石二中/监理日志）")
    ap.add_argument("step_name", nargs="?", help="step/bypass 时的步骤名")
    ap.add_argument("--date", default=datetime.date.today().isoformat())
    ap.add_argument("--docx", default=None, help="今日清单 docx 绝对路径")
    ap.add_argument("--pics-dir", default=None, help="隐患图片目录")
    ap.add_argument("--yesterday", default=None, help="昨日清单 docx")
    ap.add_argument("--reason", default=None, help="bypass 原因（必填）")
    ap.add_argument("--i-am-sure", action="store_true", help="bypass 二次确认")
    args = ap.parse_args()

    date = args.date

    if args.action == "status":
        print_status(args.project_root, date)
        return EXIT_OK

    if args.action == "next":
        nx = next_step(args.project_root, date)
        print(nx or "")
        return EXIT_OK

    if args.action == "bypass":
        if not args.step_name or not args.reason or not args.i_am_sure:
            print("bypass 需同时提供 <步骤名> --reason \"...\" --i-am-sure")
            return EXIT_ERROR
        if args.step_name not in NODES:
            print("未知步骤：%s" % args.step_name)
            return EXIT_ERROR
        data = read_state(args.project_root, date)
        data.setdefault("guard_bypassed", []).append({
            "step": args.step_name,
            "ts": datetime.datetime.now().isoformat(timespec="seconds"),
            "reason": args.reason,
        })
        write_state(args.project_root, date, data)
        print("⚠ 已登记绕过：%s（原因：%s）" % (args.step_name, args.reason))
        print("   此记录将在每次 run.py status 与交付时打印。")
        return EXIT_OK

    ctx = build_ctx(args.project_root, date, args.docx, args.pics_dir, args.yesterday)

    if args.action == "step":
        if not args.step_name or args.step_name not in NODES:
            print("未知步骤：%s" % args.step_name)
            print("可用：%s" % ", ".join(ORDER))
            return EXIT_ERROR
        return do_step(args.project_root, date, args.step_name, ctx)

    # action == run：连续跑到需要人工介入 / 前置缺失 / 出错
    while True:
        nxt = next_step(args.project_root, date)
        if nxt is None:
            print("\n全部步骤完成。")
            print_status(args.project_root, date)
            return EXIT_OK
        node = NODES[nxt]
        if node["script"] is None:
            # 逻辑节点（无脚本）：直接标 done 并继续
            mark(args.project_root, date, nxt, "done", exit_code=0)
            print("[%s] ✓ done（逻辑节点）" % nxt)
            continue
        rc = do_step(args.project_root, date, nxt, ctx, auto=True)
        if rc != EXIT_OK:
            print_status(args.project_root, date)
            return rc


if __name__ == "__main__":
    sys.exit(main())
