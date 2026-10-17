#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
对账.py — 微信转发清洗结果对账（档1 · 只读）

用途
    把主 Agent 写的 .process/清洗结果.json 拿来做机械核查。它没有上下文，
    所以不会被"每句话都很通顺"骗过去。这是防补全的第二视角。

用法
    python -P 对账.py <清洗结果.json> --day-dir "<当日目录>" [--white <白名单.json>]

检查四类
    无源    值为非 null 但来源为空                                  → 阻断
            值为 null 且无候选、又未记 `待补` 缘由                 → 阻断
            值为 null 且候选仅 1 个                                → 阻断
            值为 null 但记了 `待补` 缘由（信息源本身没有）         → 提示（须进待核对清单）
    冲突    字段出现 >= 2 个候选（各来源不一致）                  → 阻断
    串源    字段的来源图不在本条目「图」集合内（值从别处抓来的）  → 阻断
            字段的 `文` 来源形态非法（须 `文件名#L行号` 或 `文件名:xxx`）→ 阻断
    越界    楼栋不在白名单                                        → 阻断
            单位 / 材料不在白名单（子串匹配）                      → 提示
    跨文件  同数值标识的材料，条目楼栋与 input.md 已有记载对不上  → 阻断
            （白名单『楼栋组』可比对群称与其成员；成员之间仍算对不上）
    另附    条目所引图片在源目录不存在 / 隐患条目缺目标文件名      → 阻断

    ⚠ 2026-10-09「禁读图」修订（唯一真源 = 监理日志日常流水线/§0启动契约.md 判例表 C-23）：
      本 skill 不再读图。字段的「来源」改为承载**文字凭证**——
        `文`: `聊天记录.txt#L12`（群消息第 12 行）或 `文件名:xxx.jpg`（文件名本身）
        `图`: 仅当「值」本身就是图片归档文件名时用（须 ∈ 本条目 `图` 集合）
      同一字段可同时挂 文 + 图。**信息源本身没有的，写 `值为 null` + `待补: "<缺什么>"`**，
      不再视为"既没读到也没留痕"（该情形由提示项 + 待核对清单承接）。

    跨文件检查是今天两类真实错误的防线：① 磅单手写「8-4 8-5」被写成 8-3#；
    ② 第 48 行没写厂家，厂家是从第 46 行抓来的。这两类在条目内部全都对得上，
    只有跟 input.md 的既有记载一比才露馅。

退出码
    0 = 全过（对账报告.md 内无阻断项）
    1 = 需人工
"""

import argparse
import json
import re
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")

BLOCK, WARN = "阻断", "提示"

# 文字来源形态：`文件名#L行号`（群消息行）或 `文件名:xxx.jpg`（文件名本身）
TEXT_SRC_RE = re.compile(r"(#L\d+)|(^文件名:)")


# ---------- 基础工具 ----------

def load_json(p: Path):
    with open(p, "r", encoding="utf-8") as f:
        return json.load(f)


def load_white(explicit: str | None) -> dict:
    cands = []
    if explicit:
        cands.append(Path(explicit))
    here = Path(__file__).resolve().parent
    cands += [here.parent / "白名单.json", here / "白名单.json",
              Path.cwd() / "白名单.json"]
    for c in cands:
        if c.is_file():
            d = load_json(c)
            # 忽略 _ 开头的注释键（_说明 / _待补充），它们只是给人看的
            return {k: v for k, v in d.items() if not str(k).startswith("_")}
    return {}


def normalize_bldg(raw: str, bldg_map: dict) -> str | None:
    """把 8-1号楼 / 8-1 / 8-1# 归一成白名单里的规范名。命中不了返回 None。"""
    if not raw:
        return None
    s = str(raw).strip().replace("＃", "#").replace(" ", "")
    for canon, aliases in bldg_map.items():
        for a in sorted(aliases, key=len, reverse=True):
            if s == a or s.startswith(a):
                return canon
    return None


def is_blank(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def field_values(fv: dict) -> list:
    """取出字段里所有出现过的值（单值形态取 值，冲突形态取 候选值）。"""
    out = []
    if not isinstance(fv, dict):
        return out
    if not is_blank(fv.get("值")):
        out.append(str(fv["值"]).strip())
    for c in fv.get("候选") or []:
        if isinstance(c, dict) and not is_blank(c.get("值")):
            out.append(str(c["值"]).strip())
    return out


# ---------- 单条目核查 ----------

def check_entry(idx: int, e: dict, src_dir: Path | None, white: dict) -> list:
    """返回 [(级别, 类型, 字段, 说明), ...]"""
    issues = []
    tag = f"#{idx} {e.get('类别', '?')}｜{e.get('内容行') or e.get('目标文件名') or '(无标题)'}"
    imgs = set(e.get("图") or [])

    # 0. 条目级：类别合法性 & 图片存在性
    if e.get("类别") not in ("工作验收", "材料入场", "隐患图片"):
        issues.append((BLOCK, "越界", "类别",
                       f"{tag}：类别『{e.get('类别')}』不在 工作验收/材料入场/隐患图片 三选一"))

    if not imgs:
        issues.append((BLOCK, "无源", "图",
                       f"{tag}：条目没挂任何来源图，内容无法回溯"))

    if src_dir is not None:
        for g in imgs:
            if not (src_dir / g).is_file():
                issues.append((BLOCK, "无源", "图",
                               f"{tag}：引用的图片 `{g}` 在源目录中不存在"))

    # 1. 隐患条目必须给目标文件名
    if e.get("类别") == "隐患图片" and is_blank(e.get("目标文件名")):
        issues.append((BLOCK, "无源", "目标文件名",
                       f"{tag}：隐患条目缺 `目标文件名`，下游无法命名落盘"))

    fields = e.get("字段") or {}

    # 2. 楼栋越界（条目级预检，字段级细查）
    bldg_map = white.get("楼栋") or {}
    if bldg_map:
        for fn, fv in fields.items():
            if "楼栋" not in fn and fn not in ("部位楼栋",):
                continue
            for v in field_values(fv):
                if not bldgs_in(v, bldg_map) and normalize_bldg(v, bldg_map) is None:
                    issues.append((BLOCK, "越界", fn,
                                   f"{tag}：楼栋『{v}』不在白名单，需确认是错别字还是新单体"))

    # 3. 逐字段：无源 / 冲突 / 串源 / 单位材料越界
    for fn, fv in fields.items():
        if not isinstance(fv, dict):
            issues.append((BLOCK, "无源", fn, f"{tag}：字段结构不是对象，无法对账"))
            continue

        srcs = [s for s in (fv.get("来源") or []) if isinstance(s, dict)]
        cands = [c for c in (fv.get("候选") or []) if isinstance(c, dict)]
        live_cands = [c for c in cands if not is_blank(c.get("值"))]

        # 无源
        if not is_blank(fv.get("值")):
            if not srcs:
                issues.append((BLOCK, "无源", fn,
                               f"{tag}：值『{fv['值']}』没有任何来源标注（疑似补全）"))
        elif not live_cands:
            if not is_blank(fv.get("待补")):
                issues.append((WARN, "待补", fn,
                               f"{tag}：值为空，已记待补缘由『{str(fv['待补'])[:50]}』"
                               f"→ 须进待核对清单（信息源本身未提供，非补全）"))
            else:
                issues.append((BLOCK, "无源", fn,
                               f"{tag}：值为空且未给候选、未记 `待补` 缘由，等于既没读到也没留痕"))
        elif len(live_cands) < 2:
            issues.append((BLOCK, "无源", fn,
                           f"{tag}：值为空但只有 {len(live_cands)} 个候选，"
                           f"要么补足候选、要么确认为空"))

        # 冲突
        if len(live_cands) >= 2:
            vals = " ／ ".join(str(c.get("值")) for c in live_cands)
            issues.append((BLOCK, "冲突", fn,
                           f"{tag}：{len(live_cands)} 个来源不一致 → {vals}"))

        # 串源（图来源须在条目图集内；文来源须形态合法）
        def _src_check(s, label):
            g = s.get("图")
            if g and g not in imgs:
                issues.append((BLOCK, "串源", fn,
                               f"{tag}：{label}来源图 `{g}` 不在本条目图集内，"
                               f"值疑似从别的条目抓来（原文：{str(s.get('原文'))[:40]}）"))
            w = s.get("文")
            if w is not None and str(w).strip() and not TEXT_SRC_RE.search(str(w)):
                issues.append((BLOCK, "串源", fn,
                               f"{tag}：{label}文字来源 `{w}` 形态非法，"
                               f"应写 `文件名#L行号`（如 `聊天记录.txt#L12`）或 `文件名:xxx.jpg`"))

        for s in srcs:
            _src_check(s, "")
        for c in live_cands:
            for s in (c.get("来源") or []):
                if isinstance(s, dict):
                    _src_check(s, f"候选『{c.get('值')}』")

        # 单位 / 材料 越界（只提示）
        units, mats = white.get("单位") or [], white.get("材料") or []
        if any(k in fn for k in ("厂家", "单位", "供应商", "供货")):
            for v in field_values(fv):
                if units and not any(u in v or v in u for u in units):
                    issues.append((WARN, "越界", fn,
                                   f"{tag}：单位『{v}』不在白名单，确认全称是否写对"))
        if any(k in fn for k in ("材料", "品名", "货物", "名称")) and "单位" not in fn:
            for v in field_values(fv):
                if mats and not any(m in v or v in m for m in mats):
                    issues.append((WARN, "越界", fn,
                                   f"{tag}：材料『{v}』不在白名单，确认是否新品类"))

    return issues


# ---------- 跨文件核对（vs input.md 既有记载） ----------

SKIP_FIELD = ("楼栋", "部位", "结论", "目标", "存疑", "日期")


def nums_in(text: str) -> set:
    """抽出文本里所有数字串（含单位前后不着处理），用于跨文件同批料识别。

    注意：**不能先去掉空格**。`DPGM15 44.84吨` 去空格会粘成 `DPGM1544.84`，
    数字就认不出来了。单位写成 t / 吨 / 吨位 都无所谓——只比数字。
    """
    return set(re.findall(r"\d+(?:\.\d+)?", str(text)))


def pick_anchors(e: dict) -> list:
    """从条目字段里挑出可作"同一批料"标识的数值。

    判据：长度 >= 4 的数字（如 44.84），排除年份、排除楼栋/部位类字段。
    单位无关——图上写 44.84t、input.md 写 44.84吨 都能对上。
    """
    toks = set()
    for fn, fv in (e.get("字段") or {}).items():
        if any(k in fn for k in SKIP_FIELD):
            continue
        for v in field_values(fv):
            for t in nums_in(v):
                if len(t) < 4 or re.fullmatch(r"(19|20)\d{2}", t):
                    continue
                toks.add(t)
    return sorted(toks)


def bldgs_in(text: str, bldg_map: dict) -> set:
    """从文本里扫出所有楼栋（可多个）。

    用负向断言挡住子串噪音：`8-3#` 里不能把 `3#` 当成 3 号楼，
    因为 `3#` 前面是 `-`。命中不到的再退回 normalize_bldg 精确比对。
    """
    got = set()
    s = str(text).replace(" ", "")
    for canon, aliases in bldg_map.items():
        for a in sorted(aliases, key=len, reverse=True):
            if re.search(r"(?<![\d\-])" + re.escape(a), s):
                got.add(canon)
                break
    return got


def bldg_compat(a: str, b: str, groups: dict) -> bool:
    """两个归一化楼栋是否相容。

    规则（2026-09-11 工作机按用户决定新增）：
      · 同名 → 相容
      · 群称与组内成员 → 相容（如『8#宿舍楼群』vs『8-3#』）
      · 成员之间 → **不相容**（8-3# vs 8-4# 必须阻断，
        否则 2026-09-10『8-4 被记成 8-3』那类真错会被放过）
    """
    if a == b:
        return True
    for gname, members in (groups or {}).items():
        pool = set(members)
        if a in pool and b in pool and (a == gname or b == gname):
            return True
    return False


def check_cross(entries: list, input_lines: list, white: dict) -> tuple:
    """条目 vs input.md。返回 (阻断项, 已对上项)。"""
    bldg_map = white.get("楼栋") or {}
    if not bldg_map:
        return [], []
    groups = white.get("楼栋组") or {}
    blocks, oks = [], []
    for idx, e in enumerate(entries, 1):
        if e.get("类别") != "材料入场":
            continue
        anchors = pick_anchors(e)
        if not anchors:
            continue
        # 条目声明的楼栋（「楼栋」「用途楼栋」都算，一个字段可能含多栋）
        want = set()
        for fn, fv in (e.get("字段") or {}).items():
            if "楼栋" not in fn:
                continue
            for v in field_values(fv):
                got = bldgs_in(v, bldg_map)
                if got:
                    want |= got
                else:
                    c = normalize_bldg(v, bldg_map)
                    if c:
                        want.add(c)
        tag = f"#{idx} {e.get('类别')}｜{e.get('内容行') or '(无标题)'}"
        if not want:
            for ln in input_lines:
                if anchors[0] in nums_in(ln):
                    oks.append(f"{tag} ↔ input.md 命中同数值（{'、'.join(anchors[:3])}），条目未声明楼栋，未比对")
                    break
            continue
        hit = False
        for ln in input_lines:
            if not (set(anchors) & nums_in(ln)):
                continue
            hit = True
            have = bldgs_in(ln, bldg_map)
            if have and not any(bldg_compat(w, h, groups) for w in want for h in have):
                blocks.append((BLOCK, "跨文件", "楼栋",
                               f"{tag}：条目记 {'、'.join(sorted(want))}，"
                               f"但 input.md 同数值记载为 {'、'.join(sorted(have))}"
                               f"（原文：{ln.strip()[:60]}）"))
            elif have:
                oks.append(f"{tag} ↔ input.md 楼栋一致（{'、'.join(sorted(have))}）")
        if not hit:
            oks.append(f"{tag} ↔ input.md 无同数值记载（新增条目）")
    return blocks, oks


# ---------- 报告 ----------

def render(meta: dict, blocks: list, warns: list, oks: list, ok_cnt: int, entry_cnt: int) -> str:
    L = [f"# 对账报告 · {meta.get('日期', '(未填日期)')}", ""]
    L.append(f"- 来源：`{meta.get('来源包', '(未填)')}`")
    L.append(f"- 条目数：{entry_cnt}　通过：{ok_cnt}　阻断：{len(blocks)}　提示：{len(warns)}")
    L.append("")

    if not blocks:
        L.append("## 结论：✅ 全过，可落盘")
    else:
        L.append(f"## 结论：❌ 需人工处理 {len(blocks)} 项，**报告清空前不许落盘**")
    L.append("")

    if blocks:
        L.append("## 一、阻断项（必须处理）")
        L.append("")
        L.append("| # | 类型 | 字段 | 说明 |")
        L.append("|---|---|---|---|")
        for i, (_, typ, fn, msg) in enumerate(blocks, 1):
            L.append(f"| {i} | **{typ}** | `{fn}` | {msg} |")
        L.append("")

    if warns:
        L.append("## 二、提示项（不阻断）")
        L.append("")
        L.append("| # | 类型 | 字段 | 说明 |")
        L.append("|---|---|---|---|")
        for i, (_, typ, fn, msg) in enumerate(warns, 1):
            L.append(f"| {i} | {typ} | `{fn}` | {msg} |")
        L.append("")

    if oks:
        L.append("## 三、跨文件已对上的（供放心）")
        L.append("")
        for o in oks:
            L.append(f"- {o}")
        L.append("")

    if not blocks and not warns:
        L.append("无异常。")
        L.append("")

    L.append("---")
    L.append("")
    L.append("> 处理完阻断项后，修正 `清洗结果.json` 并重跑本脚本（幂等）。")
    L.append("> 冲突项若确认由现场定度，就把定的值写成单值形态并保留 来源，再重跑。")
    return "\n".join(L)


def main():
    ap = argparse.ArgumentParser(description="微信转发清洗结果对账")
    ap.add_argument("json_file", help="清洗结果.json 路径")
    ap.add_argument("--day-dir", default=".", help="当日工作目录")
    ap.add_argument("--white", default=None, help="白名单.json 路径（默认取脚本上级目录）")
    ap.add_argument("--input-md", default=None, help="input.md 路径（默认 <day-dir>/input.md）用于跨文件核对")
    ap.add_argument("--no-cross", action="store_true", help="跳过与 input.md 的跨文件核对")
    ap.add_argument("--out", default=None, help="报告输出路径（默认 <day-dir>/.process/对账报告.md）")
    args = ap.parse_args()

    jf = Path(args.json_file)
    if not jf.is_file():
        print(f"[X] 找不到 {jf}", file=sys.stderr)
        return 1
    data = load_json(jf)
    white = load_white(args.white)

    day_dir = Path(args.day_dir).resolve()
    src = data.get("源目录")
    src_dir = Path(src) if src and Path(src).is_dir() else None

    blocks, warns, ok = [], [], 0
    entries = data.get("条目") or []
    for i, e in enumerate(entries, 1):
        iss = check_entry(i, e, src_dir, white)
        if not iss:
            ok += 1
        for it in iss:
            (blocks if it[0] == BLOCK else warns).append(it)

    # 跨文件核对（对照 input.md 既有记载）
    oks, cross_note = [], ""
    if args.no_cross:
        cross_note = "（--no-cross：未做跨文件核对）"
    else:
        imp = Path(args.input_md) if args.input_md else day_dir / "input.md"
        if imp.is_file():
            cblocks, oks = check_cross(entries, imp.read_text(encoding="utf-8").splitlines(), white)
            blocks += cblocks
            cross_note = f"（跨文件核对对象：{imp.name}）"
        else:
            cross_note = f"（未找到 {imp}，跨文件核对跳过）"

    report = render(data, blocks, warns, oks, ok, len(entries))
    if cross_note:
        report = report.replace("\n---\n", f"\n> {cross_note}\n\n---\n", 1)
    out = Path(args.out) if args.out else day_dir / ".process" / "对账报告.md"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(report, encoding="utf-8")

    print(report)
    print()
    print(f"[报告] {out}")
    if src_dir is None:
        print("[!] 源目录不可用，图片存在性未校验")
    print(f"[结论] 阻断 {len(blocks)} / 提示 {len(warns)} / 通过 {ok} of {len(entries)}")
    return 1 if blocks else 0


if __name__ == "__main__":
    sys.exit(main())
