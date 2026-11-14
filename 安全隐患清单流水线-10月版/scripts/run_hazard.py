# -*- coding: utf-8 -*-
"""
run_hazard.py —— 安全隐患清单流水线 · 单一入口编排（2026-10 重构版）

设计原则（对应 12-factor Factor 8: Own your control flow）:
  · 工序顺序只在**本文件**定义一处 —— 消掉原三份矛盾清单
  · 每步落 .process/stepNN_*.json（产物即证据），下一步先查上一步产物
  · 判定下沉：needs_dedup() 由代码算，判不出 → 抛异常停下
  · 跳过必须留 evidence，禁止静默跳过
  · 模型不再"记住工序"，只被调用处理判定与断点

工序（固定顺序，代码写死）:
  P0 preflight     开工前置检查
  P1 locate        昨日清单定位
  P2 needs_dedup   去重判定（下沉）
  P3 dedup         跨日去重
  P3b reply        施工单位回复吸收（2026-11-12 新增；必须在 dedup 之后，C-29 文本匹配落 col5）
  P4 pics          图片映射插入（分阶段）
  P5 layout        排版规范化
  P6 sectpr        清除段内 sectPr（根治空白页）
  P7 stat          统计 JSON
  P8 pagemark      两个页数回写
  P9 cover         封面核对/回写
  P10 report       三版汇报
  P11 gate         交付闸门

用法:
  python run_hazard.py --date 2026-10-08              # 全流程
  python run_hazard.py --date 2026-10-08 --step dedup --force   # 单步重跑
  python run_hazard.py --date 2026-10-08 --dry-run    # 只打印计划
"""
import sys
import os
import io
import json
import math
import glob
import re
import shutil
import argparse
import datetime
import subprocess

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

# ── 环境常量（2026-10-17 v2.0：本仓自推导 + 环境变量覆盖）────────────
# 目的：把 v2 放到任意目录（含独立 worktree）时，**只调用本仓脚本、只写指定数据根**，
#       杜绝「在 v2 里跑 live 代码 / 写 live 数据」的隔离失效。
PY = os.environ.get("HAZARD_PY") or r"C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"


def _repo_root():
    """本仓根 = 自 __file__ 上溯找到的、含 `_lib` 的最近祖先目录；找不到返回 None。"""
    p = os.path.dirname(os.path.abspath(__file__))
    for _ in range(5):
        if os.path.isdir(os.path.join(p, "_lib")):
            return p
        parent = os.path.dirname(p)
        if parent == p:
            break
        p = parent
    return None


SK_ROOT = os.environ.get("AISKILLS_ROOT") or _repo_root() or r"C:/Users/张谦/AISkills"
# 关键：让所有子进程（scan_pics / match_verify / insert_pics / fill_content / gate_deliver …）
# 继承本仓根，使其 `_lib` 引导不再落回 live 目录。
os.environ.setdefault("AISKILLS_ROOT", SK_ROOT)

SK_SELF = os.path.join(SK_ROOT, "安全隐患清单流水线-10月版")
SK_DEDUP = os.path.join(SK_ROOT, "hazard-crossday-dedup")
SK_PICS = os.path.join(SK_ROOT, "隐患图片映射插入")
SK_LAYOUT = os.path.join(SK_ROOT, "安全隐患排版修改")
SK_STAT = os.path.join(SK_ROOT, "hazard-rectification-stat")
SK_REPORT = os.path.join(SK_ROOT, "安全隐患汇报生成")
SK_FILL = os.path.join(SK_ROOT, "安全隐患自动填表")
SK_FLOW = os.path.join(SK_ROOT, "监理日志日常流水线")

# 数据根：默认仍是真实目录（保证 live 行为零变化），可用 --log-root / HAZARD_LOG_ROOT 覆盖为沙盒
LOG_ROOT = os.environ.get("HAZARD_LOG_ROOT") or r"D:\项目\黄石二中\监理日志"

# 工序定义：(id, 名称, 是否破坏性)
STEPS = [
    ("preflight", "开工前置检查", False),
    ("locate",    "昨日清单定位", False),
    ("needs_dedup", "去重判定", False),
    ("dedup",     "跨日去重", True),
    ("reply",     "施工单位回复吸收", True),
    ("pics",      "图片映射插入", True),
    ("layout",    "排版规范化", True),
    ("sectpr",    "清除段内sectPr", True),
    ("stat",      "统计 JSON", False),
    ("pagemark",  "两个页数回写", True),
    ("cover",     "封面核对/回写", True),
    ("report",    "三版汇报", False),
    ("gate",      "交付闸门", False),
]
STEP_IDS = [s[0] for s in STEPS]


def cn(d):
    return f"{d.year}年{d.month}月{d.day}日"


def day_dir(d):
    return os.path.join(LOG_ROOT, f"{d.year}年{d.month}月", f"{d.month}月{d.day}日")


def process_dir(d):
    return os.path.join(day_dir(d), ".process")


def find_list(d):
    root = day_dir(d)
    for pat in ("安全隐患巡查整改销项清单%m.%d.docx",
                "安全隐患巡查整改销项清单%m%d.docx"):
        p = os.path.join(root, d.strftime(pat))
        if os.path.exists(p):
            return p
    hits = [x for x in glob.glob(os.path.join(root, "*销项清单*.docx"))
            if not os.path.basename(x).startswith("~$")]
    return hits[0] if hits else None


# ── 状态文件（短期记忆）──────────────────────────────────────────
def state_path(d):
    return os.path.join(process_dir(d), f"state_{d.isoformat()}.json")


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


# ── 2026-10-17 R3：产物命名统一 ────────────────────────────────────
#   step{NN}_{id}_r{n}.json  = 步记录（mark_step 唯一写者）
#   raw_{tool}_{date}_r{n}.json = 工具原始证据（preflight / gate 等）
# 一个前缀一个写者，杜绝同名互盖。
CURRENT_ROUND = 0
REC_KEEP_ROUNDS = 3          # 每步/每工具保留最近 3 轮产物


def _round():
    return int(CURRENT_ROUND or 0)


def step_record_path(d, sid):
    return os.path.join(process_dir(d),
                        f"step{STEP_IDS.index(sid):02d}_{sid}_r{_round()}.json")


def raw_path(d, tool):
    return os.path.join(process_dir(d), f"raw_{tool}_{d.isoformat()}_r{_round()}.json")


def prune_old(proc, stem, cur_round, keep=REC_KEEP_ROUNDS, ext='.json'):
    """删除同一 stem 下 `_r{k}` 且 k < cur_round-keep+1 的旧产物（保留最近 keep 轮）。"""
    if not os.path.isdir(proc):
        return []
    pat = re.compile(re.escape(stem) + r'_r(\d+)' + re.escape(ext) + r'$')
    floor = max(1, cur_round - keep + 1)
    removed = []
    for fn in sorted(os.listdir(proc)):
        m = pat.match(fn)
        if m and int(m.group(1)) < floor:
            try:
                os.remove(os.path.join(proc, fn))
                removed.append(fn)
            except OSError:
                pass
    return removed


def archive_legacy(proc):
    """把旧命名产物**移入** `.process/_legacy/`（非破坏，不删证据）。

    旧命名三套（2026-10-17 R3 清理对象）：
      · stepNN_{id}.json              （无轮次）     ← 旧 mark_step
      · step00_preflight_YYYY-MM-DD.json（带日期）   ← preflight.py 旧默认
      · step80_gate.json              （旧序号 80）  ← gate_deliver.py 旧名
    """
    if not os.path.isdir(proc):
        return []
    dest = os.path.join(proc, "_legacy")
    moved = []
    for fn in sorted(os.listdir(proc)):
        if not fn.endswith('.json'):
            continue
        legacy = (fn == 'step80_gate.json'
                  or re.fullmatch(r'step\d{2}_[a-z_]+\.json', fn)
                  or re.fullmatch(r'step\d{2}_preflight_\d{4}-\d{2}-\d{2}\.json', fn))
        if not legacy:
            continue
        os.makedirs(dest, exist_ok=True)
        try:
            shutil.move(os.path.join(proc, fn), os.path.join(dest, fn))
            moved.append(fn)
        except OSError:
            pass
    return moved


def latest_snapshot(d, stem):
    """找同一 stem 下轮次最大的快照（`{stem}_r{n}.docx`）；无则 None。"""
    proc = process_dir(d)
    if not os.path.isdir(proc):
        return None
    best = None
    for fn in os.listdir(proc):
        m = re.fullmatch(re.escape(stem) + r'_r(\d+)\.docx', fn)
        if m:
            r = int(m.group(1))
            if best is None or r > best[0]:
                best = (r, os.path.join(proc, fn))
    return best[1] if best else None


def load_state(d):
    p = state_path(d)
    if os.path.exists(p):
        st = json.load(open(p, encoding='utf-8'))
    else:
        st = {"date": d.isoformat(), "steps": {}}
    # ── 2026-10-17 R1：补齐轮次结构（向后兼容旧 state；不改 steps 语义）──
    st.setdefault("date", d.isoformat())
    st.setdefault("steps", {})
    st.setdefault("round", 0)
    st.setdefault("rounds", [])
    return st


def begin_round(st):
    """开启新一轮**审计记录**。

    只记审计信息，**不动 `steps`** —— 保持既有「幂等 / 断点续跑」语义
    （已完成步仍跳过，除非 --force）。若发现上一轮仍是 running，判为中断并补齐。
    """
    rounds = st.setdefault("rounds", [])
    if rounds and rounds[-1].get("result") == "running":
        rounds[-1]["finished_at"] = _now()
        rounds[-1]["result"] = "interrupted"
    st["round"] = int(st.get("round", 0)) + 1
    rec = {
        "round": st["round"],
        "started_at": _now(),
        "finished_at": None,
        "result": "running",
        "steps_before": {k: v.get("status") for k, v in st.get("steps", {}).items()},
    }
    rounds.append(rec)
    return rec


def end_round(st, result, error=None):
    """收口本轮：回填结束时间/结果/步状态快照；**只有 gate 通过才更新 last_good**。"""
    rounds = st.get("rounds") or []
    if not rounds:
        return
    rec = rounds[-1]
    if rec.get("finished_at"):
        return                      # 已收口，重复调用不覆盖
    rec["finished_at"] = _now()
    rec["result"] = result
    if error:
        rec["error"] = str(error)[:500]
    rec["steps_after"] = {k: v.get("status") for k, v in st.get("steps", {}).items()}
    if result == "ok" and st.get("steps", {}).get("gate", {}).get("status") == "done":
        st["last_good"] = {
            "round": rec["round"],
            "at": rec["finished_at"],
            "steps": json.loads(json.dumps(st.get("steps", {}))),   # 深拷贝
        }


def save_state(d, st):
    os.makedirs(process_dir(d), exist_ok=True)
    json.dump(st, open(state_path(d), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)


def mark_step(d, st, sid, status, evidence=""):
    st["steps"][sid] = {
        "status": status,              # done / skipped_with_evidence / failed
        "evidence": evidence,
        "at": datetime.datetime.now().isoformat(timespec='seconds'),
    }
    save_state(d, st)
    # 同时落产物文件（产物即证据）—— 2026-10-17 R3：命名带轮次，保留最近 3 轮
    proc = process_dir(d)
    os.makedirs(proc, exist_ok=True)
    fn = os.path.basename(step_record_path(d, sid))
    json.dump(st["steps"][sid], open(os.path.join(proc, fn), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)
    prune_old(proc, f"step{STEP_IDS.index(sid):02d}_{sid}", _round())


def run(cmd, desc):
    """执行子命令；退出码非 0 → 抛异常（失败即停止）。"""
    print(f"    $ {' '.join(str(c) for c in cmd)}")
    r = subprocess.run([str(c) for c in cmd], capture_output=True)
    out = (r.stdout or b'').decode('utf-8', errors='replace')
    err = (r.stderr or b'').decode('utf-8', errors='replace')
    if out.strip():
        for line in out.strip().splitlines():
            print("      " + line)
    if r.returncode != 0:
        if err.strip():
            print("      [stderr] " + err.strip()[:800])
        raise RuntimeError(f"{desc} 退出码 {r.returncode}")
    return out


# ── 判定下沉：要不要去重（代码算，不留模型裁量）──────────────────
def needs_dedup(d):
    """读昨日/今日 docx，判断是否存在「昨日已闭环但今日仍留」的行或空白行。

    返回 (bool, evidence)。判不出来 → 抛异常（不许猜、不许滑过去）。
    """
    from docx import Document
    from docx.oxml.ns import qn

    y = d - datetime.timedelta(days=1)
    yp, tp = find_list(y), find_list(d)
    if not tp:
        raise RuntimeError("今日清单不存在，无法判定去重")
    if not yp:
        return False, f"昨日（{cn(y)}）无清单 → 无需去重（首日/断档）"

    def rows(path):
        doc = Document(path)
        out = []
        for ti, t in enumerate(doc.tables):
            trs = t._tbl.findall(qn('w:tr'))
            if not trs or len(trs[0].findall(qn('w:tc'))) != 6:
                continue
            for tr in trs[1:]:
                tcs = tr.findall(qn('w:tc'))
                txt = ''.join(x.text or '' for x in tr.iter(qn('w:t'))).strip()
                has5 = len(tcs) >= 6 and len(tcs[5].findall('.//' + qn('w:drawing'))) > 0
                out.append((txt, has5))
        return out

    y_rows = rows(yp)
    t_rows = rows(tp)
    if not t_rows:
        raise RuntimeError("今日清单无 6 列明细行，无法判定")

    # 昨日已闭环（col5 有图）的条目文本
    closed = [t for t, h in y_rows if h]
    # 今日仍以同样文本存在的（前缀匹配，忽略细节差异）
    leftover = []
    for txt, h in t_rows:
        if not h:      # col5 无图 = 未闭环
            for c in closed:
                key = c[:24]
                if key and key in txt:
                    leftover.append(txt[:40])
                    break
    blank = sum(1 for txt, h in t_rows if not txt)
    need = bool(leftover) or blank > 0
    ev = (f"昨日已闭环 {len(closed)} 条；今日遗留 {len(leftover)} 条；"
          f"今日空白行 {blank} 行")
    return need, ev


# ── 各步实现 ──────────────────────────────────────────────────────
def do_preflight(d, args):
    """开工前置检查。

    2026-10-17 R2 修复：**不再解析子进程 stdout**。
    原实现 `json.loads(out[out.index('{'):])` 会把 JSON 之后的「[产物] …」一行也喂给
    json.loads → `Extra data: line 48 column 1`，并被上层记成「preflight 步骤失败」。
    10/16 实证：preflight 结果文件 6 项全 OK，state 却写成 failed。

    现按「产物即证据」：读 `raw_preflight_<date>_r{n}.json`（R3 起带轮次；
    旧名 `step00_preflight_<date>.json` 会被 archive_legacy 归档），
    并把「结果文件缺失 / 解析失败 / 检查未通过 / 退出码异常」四种情况**分别归因**。
    """
    fp = raw_path(d, "preflight")
    cmd = [PY, os.path.join(SK_SELF, "scripts", "preflight.py"),
           "--date", d.isoformat(), "--dir", day_dir(d), "--json", "--out", fp]
    print(f"    $ {' '.join(str(c) for c in cmd)}")
    r = subprocess.run([str(c) for c in cmd], capture_output=True)
    out = (r.stdout or b"").decode("utf-8", errors="replace")
    err = (r.stderr or b"").decode("utf-8", errors="replace")
    if out.strip():
        for line in out.strip().splitlines():
            print("      " + line)
    if err.strip():
        print("      [stderr] " + err.strip()[:800])

    fp = raw_path(d, "preflight")
    data = None
    if os.path.exists(fp):
        try:
            with open(fp, encoding="utf-8") as f:
                data = json.load(f)
        except json.JSONDecodeError as e:
            raise RuntimeError(f"前置检查结果解析失败（≠检查未通过）：{fp} —— {e}")
    else:
        # 兜底：当日目录不存在时 preflight 会提前返回、不落盘 → 退回 stdout 取第一段 JSON。
        # 用 raw_decode 只解析第一个 JSON 对象，天然忽略其后的「[产物] …」尾随文本
        # —— 这正是原 `json.loads(out[out.index('{'):])` 报 Extra data 的根因。
        i = out.find('{')
        if i >= 0:
            try:
                data, _ = json.JSONDecoder().raw_decode(out[i:])
            except json.JSONDecodeError:
                data = None
    if data is None:
        raise RuntimeError(
            f"前置检查无结果可读（退出码 {r.returncode}；结果文件缺失且 stdout 无有效 JSON）：{fp}")

    items = data.get("items", [])
    blocks = [i for i in items if i.get("level") == "BLOCK"]
    if blocks:
        for b in blocks:
            print(f"    [BLOCK] {b['name']}: {b['detail']}")
        raise RuntimeError(f"前置检查未通过（{len(blocks)} 项阻断）")
    if r.returncode != 0:
        raise RuntimeError(
            f"前置检查退出码 {r.returncode} 但结果无 BLOCK 项 —— 归因不明，需人工核查：{fp}")
    prune_old(process_dir(d), f"raw_preflight_{d.isoformat()}", _round())
    return f"通过（{len(items)} 项）"


def do_locate(d, args):
    y = d - datetime.timedelta(days=1)
    yp = find_list(y)
    if not yp:
        return f"skip: 昨日（{cn(y)}）无清单"
    return f"昨日 = {os.path.basename(yp)}"


def do_needs_dedup(d, args):
    need, ev = needs_dedup(d)
    return ("need=true; " if need else "need=false; ") + ev, need


def do_dedup(d, args):
    y = d - datetime.timedelta(days=1)
    yp, tp = find_list(y), find_list(d)
    script = os.path.join(SK_DEDUP, "scripts", "hazard_crossday_dedup.py")
    if not os.path.exists(script):
        raise RuntimeError(f"去重脚本缺失: {script}")
    out = run([PY, script, "--yesterday", yp, "--today", tp],
              "跨日去重")
    return "去重完成（自动备份 + 页码回写）"


def pics_dir(d):
    """定位当日隐患图片目录（隐患图片 / 隐患问题），都没有则返回 None。"""
    root = day_dir(d)
    for sub in ("隐患图片", "隐患问题"):
        p = os.path.join(root, sub)
        if os.path.isdir(p) and any(os.path.splitext(x)[1].lower() in
                                    ('.jpg', '.jpeg', '.png')
                                    for x in os.listdir(p)):
            return p
    return None


def do_reply(d, args):
    """施工单位回复吸收（dedup 之后 / pics 之前，2026-11-12 新增）。

    ⚠ 顺序不可挪到 dedup 之前：去重删行使序号整体上移，序号式落位会张冠李戴
    （2026-11-12 实测：5#-1 的闭合图落到已变成 5#-2 的行1）。本步走 C-29
    隐患描述文本匹配，同一楼栋块内最高分 ≥0.72 且与次高差 ≥0.05 才落位；
    匹配不到不插，进 `.process/施工单位回复_提取报告_*.json`。
    """
    root = day_dir(d)
    cands = [p for p in glob.glob(os.path.join(root, "施工单位回复*.docx"))
             if not os.path.basename(p).startswith("~$")]
    if not cands:
        return "skipped_with_evidence: 当日无「施工单位回复*.docx」"
    cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    if len(cands) > 1:
        print(f"  ⚠ 发现 {len(cands)} 个回复件，取最新修改者：{os.path.basename(cands[0])}"
              f"（忽略 {', '.join(os.path.basename(p) for p in cands[1:])}）")
    script = os.path.join(SK_FLOW, "scripts", "extract_reply.py")
    if not os.path.exists(script):
        return "skipped_with_evidence: extract_reply.py 缺失"
    doc = find_list(d)
    if not doc:
        return "skipped_with_evidence: 当日清单不存在"

    out = run([PY, "-P", script, "--day-dir", root, "--target", doc, "--insert"],
              "施工单位回复吸收")
    ins = keep = lose = 0
    for ln in (out or "").splitlines():
        s = ln.strip()
        if s.startswith('"inserted_count"'):
            ins = int(re.sub(r"\D", "", s) or 0)
        elif s.startswith('"kept_existing_count"'):
            keep = int(re.sub(r"\D", "", s) or 0)
        elif s.startswith('"low_conf_count"'):
            lose += int(re.sub(r"\D", "", s) or 0)
        elif s.startswith('"no_match_count"'):
            lose += int(re.sub(r"\D", "", s) or 0)
    return (f"施工单位回复：插入 col5 {ins} 张 / 已有人工图保留 {keep} 张 / "
            f"未落位 {lose} 张（见 .process/施工单位回复_提取报告_*.json）")


def do_pics(d, args):
    root = day_dir(d)
    pics = pics_dir(d)
    if not pics:
        return "skipped_with_evidence: 无隐患图片目录或目录为空"
    wk = os.path.join(process_dir(d), "run")
    doc = find_list(d)
    script = os.path.join(SK_PICS, "scripts")
    run([PY, os.path.join(script, "scan_pics.py"), doc,
         "--pics-dir", pics, "--workdir", wk], "scan_pics")
    run([PY, os.path.join(script, "match_verify.py"),
         "--scan", os.path.join(wk, "_scan.json"), "--workdir", wk], "match_verify")
    return f"scan/match 完成（图片源 {pics}）"


def do_layout(d, args):
    """排版规范化：核心动作 = 图片尺寸统一 6.0×5.0 cm。

    优先使用本 skill 自包含的 unify_pics.py（无外部依赖）；
    旧链路 layout_chain.py 仅在 unify_pics 缺失时降级调用。

    2026-10-17 R3 残余修复：**排版前先落快照** `before_layout_<date>_r{n}.docx`，
    供闸门 A 项（图片零丢失）比对。此前 do_gate 不传 --before，
    gate_deliver 的 A 项走"无快照即通过"分支 → **A 项恒假绿**。
    """
    doc = find_list(d)
    proc = process_dir(d)
    os.makedirs(proc, exist_ok=True)
    snap = os.path.join(proc, f"before_layout_{d.isoformat()}_r{_round()}.docx")
    if not os.path.exists(snap):
        shutil.copy2(doc, snap)
        print(f"    快照: {os.path.basename(snap)}（供闸门 A 项比对）")
        prune_old(proc, f"before_layout_{d.isoformat()}", _round(), ext='.docx')

    uni = os.path.join(SK_SELF, "scripts", "unify_pics.py")
    if os.path.exists(uni):
        run([PY, uni, doc, "--write"], "图片尺寸统一")
        # 复核：仍不符则报错，不静默通过
        r = subprocess.run([PY, uni, doc], capture_output=True,
                           text=True, encoding='utf-8')
        if r.returncode != 0:
            raise RuntimeError("图片尺寸统一后复核未通过:\n" + r.stdout)
        return "排版完成（图片统一 6.0×5.0 cm）"
    script = os.path.join(SK_LAYOUT, "layout_chain.py")
    if not os.path.exists(script):
        raise RuntimeError("unify_pics.py 与 layout_chain.py 均缺失")
    run([PY, script, doc, "--date", cn(d)], "排版")
    return "排版完成（降级链路 layout_chain）"


def do_sectpr(d, args):
    """清除段内 sectPr：根治空白页（2026-10-08 实测根因）。

    段内 sectPr 是段落级分节符，即使 type=continuous 也会断节，
    与紧随其后的 w:br type="page" 叠加即渲染空白页。
    正确形态 = 文档内无任何段内 sectPr，只用分页符段（sections 恒为 1）。
    """
    doc = find_list(d)
    script = os.path.join(SK_SELF, "scripts", "clean_sectpr.py")
    if not os.path.exists(script):
        raise RuntimeError(f"clean_sectpr.py 缺失: {script}")
    out = run([PY, script, doc, "--write"], "清除段内sectPr")
    # 回读复核：仍有余量即报错，不静默通过
    r = subprocess.run([PY, script, doc], capture_output=True,
                       text=True, encoding='utf-8')
    if r.returncode != 0:
        raise RuntimeError("段内 sectPr 清除后复核未通过:\n" + (r.stdout or ""))
    return "段内 sectPr 已清零（空白页根治）"


def dedup_ok(d):
    """dedup 是否可视为已完成（含"判定无需去重"的证据跳过）。

    2026-10-17 S1 发现：`needs_dedup=False` 时主入口把 dedup 标为
    `skipped_with_evidence`，但下游 hazard_stat / gen_report 各自有独立护栏
    （要求 dedup_done 物理标记），**两套状态机不通** → 统计步必被拦。
    主入口是唯一知道"判定结论 + 证据"的地方，因此由它把结论透传给下游。
    """
    st = load_state(d)
    return st.get("steps", {}).get("dedup", {}).get("status") in ("done", "skipped_with_evidence")


def do_stat(d, args):
    doc = find_list(d)
    script = os.path.join(SK_STAT, "scripts", "hazard_stat.py")
    cmd = [PY, script, doc, "--date", d.isoformat()]
    if dedup_ok(d):
        cmd += ["--skip-guard"]
        print("    （dedup=done/skipped_with_evidence → 透传 --skip-guard）")
    run(cmd, "统计")
    p = os.path.join(process_dir(d), f"hazard_stat_{d.isoformat()}.json")
    return f"统计落 {os.path.basename(p)}"


def do_pagemark(d, args):
    doc = find_list(d)
    script = os.path.join(SK_SELF, "scripts", "page_mark.py")
    run([PY, script, doc, "--date", cn(d), "--write"], "页数回写")
    return "两个页数已回写（①标题段 ②页脚）"


def do_cover(d, args):
    y = d - datetime.timedelta(days=1)
    doc, yp = find_list(d), find_list(y)
    script = os.path.join(SK_FLOW, "scripts", "coversheet_build.py")
    if not os.path.exists(script):
        return "skipped_with_evidence: coversheet_build.py 缺失"
    cmd = [PY, script, doc, "--write"]
    if yp:
        cmd += ["--yesterday", yp]
    run(cmd, "封面回写")
    return "封面数字已核对/回写"


def do_report(d, args):
    doc = find_list(d)
    script = os.path.join(SK_REPORT, "scripts", "gen_report.py")
    cmd = [PY, script, doc, "--date", d.isoformat()]
    if dedup_ok(d):
        cmd += ["--skip-guard"]
    run(cmd, "汇报生成")
    return f"汇报落 安全隐患汇报_{d.strftime('%Y%m%d')}.docx"


def do_gate(d, args):
    """交付闸门。A 项（图片零丢失）**必须**有排版前快照，否则拒绝（不假绿）。"""
    doc = find_list(d)
    script = os.path.join(SK_SELF, "scripts", "gate_deliver.py")
    before = latest_snapshot(d, f"before_layout_{d.isoformat()}")
    if not before:
        raise RuntimeError(
            "闸门 A 项需要「排版前快照」before_layout_*.docx，但 .process 内没有；"
            "请先执行 layout 步（不得跳过 A 项比对）")
    cmd = [PY, script, doc, "--out", raw_path(d, "gate"), "--before", before]
    pd = pics_dir(d)
    if pd:
        cmd += ["--pics-dir", pd]
    run(cmd, "交付闸门")
    prune_old(process_dir(d), f"raw_gate_{d.isoformat()}", _round())
    return "闸门全绿，允许交付"


IMPL = {
    "preflight": do_preflight, "locate": do_locate,
    "needs_dedup": do_needs_dedup, "dedup": do_dedup,
    "reply": do_reply,
    "pics": do_pics, "layout": do_layout, "sectpr": do_sectpr,
    "stat": do_stat, "pagemark": do_pagemark, "cover": do_cover,
    "report": do_report, "gate": do_gate,
}


def main():
    ap = argparse.ArgumentParser(description="安全隐患清单流水线 · 单一入口")
    ap.add_argument("--date", required=True, help="YYYY-MM-DD")
    ap.add_argument("--step", help="只跑指定步（可逗号分隔）")
    ap.add_argument("--force", action="store_true", help="忽略已完成状态强制重跑")
    ap.add_argument("--dry-run", action="store_true", help="只打印计划")
    ap.add_argument("--log-root", default=None,
                    help="清单根目录（数据隔离用；默认真实目录 D:\\项目\\黄石二中\\监理日志）")
    args = ap.parse_args()

    # 数据根覆盖（v2.0 数据隔离闸）：必须在任何 day_dir() 之前生效
    global LOG_ROOT
    if args.log_root:
        LOG_ROOT = args.log_root
        # 传给子进程：preflight.py 等有自己的 LOG_ROOT 常量，需靠环境变量对齐（2026-10-17 R2）
        os.environ["HAZARD_LOG_ROOT"] = LOG_ROOT

    try:
        d = datetime.date.fromisoformat(args.date)
    except ValueError:
        print(f"[ERROR] --date 应为 YYYY-MM-DD，收到 {args.date}")
        return 2

    print("=" * 72)
    print(f"安全隐患清单流水线 · 单一入口 · {cn(d)}")
    print("=" * 72)
    print(f"本仓根: {SK_ROOT}")
    print(f"数据根: {LOG_ROOT}")
    print(f"目录: {day_dir(d)}")
    print("-" * 72)
    for i, (sid, name, danger) in enumerate(STEPS):
        flag = " [破坏性]" if danger else ""
        print(f"  P{i:<2} {sid:<12} {name}{flag}")
    print("-" * 72)

    if args.dry_run:
        print("（dry-run，未执行）")
        return 0

    st = load_state(d)
    targets = [s.strip() for s in args.step.split(',')] if args.step else None
    if targets:
        bad = [t for t in targets if t not in STEP_IDS]
        if bad:
            print(f"[ERROR] 未知步骤: {bad}；可选: {STEP_IDS}")
            return 2

    # ── R1：开轮（先落盘 —— 进程中途崩溃也留痕，下次识别为 interrupted）──
    global CURRENT_ROUND
    begin_round(st)
    CURRENT_ROUND = st["round"]
    save_state(d, st)
    print(f"轮次: 第 {st['round']} 轮（今日累计）")

    # ── R3：旧命名产物归档（非破坏，移入 .process/_legacy/）──
    moved = archive_legacy(process_dir(d))
    if moved:
        print(f"归档: 旧命名产物 {len(moved)} 个 → .process/_legacy/"
              f"（{'、'.join(moved[:3])}{' …' if len(moved) > 3 else ''}）")

    failed = False
    err_msg = None
    for sid, name, danger in STEPS:
        if targets and sid not in targets:
            continue
        # 已完成且非强制 → 跳过（幂等）
        prev = st["steps"].get(sid, {})
        if prev.get("status") in ("done", "skipped_with_evidence") and not args.force:
            print(f"\n[{sid}] {name} —— 已完成，跳过（--force 可重跑）")
            continue

        print(f"\n[{sid}] {name}")
        print("-" * 72)
        try:
            res = IMPL[sid](d, args)
        except Exception as e:
            mark_step(d, st, sid, "failed", str(e))
            print(f"  [FAIL] {e}")
            failed = True
            err_msg = str(e)
            break

        need_flag = None
        evidence = res
        if isinstance(res, tuple):
            evidence, need_flag = res

        if evidence.startswith("skipped_with_evidence"):
            mark_step(d, st, sid, "skipped_with_evidence", evidence)
            print(f"  [SKIP] {evidence}")
        else:
            mark_step(d, st, sid, "done", evidence)
            print(f"  [DONE] {evidence}")
            # 去重判定为 false → 标记 dedup 为 skip（留证据）
            if sid == "needs_dedup" and need_flag is False:
                mark_step(d, st, "dedup", "skipped_with_evidence",
                          "needs_dedup=false: " + evidence)
                print("  → dedup 标记为 skipped_with_evidence（无遗留可清理）")

    print("\n" + "=" * 72)
    if failed:
        end_round(st, "failed", err_msg)
        save_state(d, st)
        print("结论: 流程中断（见上方 FAIL）。修复后可 --step <步骤> --force 续跑。")
        print(f"状态: {state_path(d)}（第 {st['round']} 轮，已记录）")
        return 1
    end_round(st, "ok")
    save_state(d, st)
    lg = st.get("last_good")
    print("结论: 全部完成。")
    if lg:
        print(f"状态: {state_path(d)}（第 {st['round']} 轮；last_good = 第 {lg['round']} 轮）")
    else:
        print(f"状态: {state_path(d)}（第 {st['round']} 轮；本轮未过 gate，last_good 未更新）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
