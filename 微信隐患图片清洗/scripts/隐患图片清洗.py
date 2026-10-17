#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
隐患图片清洗.py — 微信转发包 → 隐患图片改名归档（纯脚本 · 零读图）

职责（只此一条）
    把微信「转发到 WorkBuddy」聊天记录包里的图片，
    按群消息文字重命名，复制到 <当日目录>/隐患图片/。

明确不做（交下游 `隐患图片映射插入`）
    不读图 / 不产 JSON / 不跑对账 / 不碰材料单据与验收牌 /
    不生成 -闭合 后缀 / 不反查销项清单 / 不拆单图多问题 / 不写 input.md

用法
    python -P 隐患图片清洗.py --day-dir "<当日目录>" [选项]

选项
    --date YYYY-MM-DD   只处理该日期的消息（默认从 --day-dir 目录名推断）
    --src <目录>        微信转发包根目录（默认受管 tmp 路径）
    --rule <json>       归一表（默认脚本上级目录 / 归一表.json）
    --window <秒>       簇内合并窗口，默认 180
    --dry-run           只报告不复制
    --list-only         只输出清单，不复制（同 --dry-run）

配对算法（三步，对 2026-09-11 五个真包全部验证通过）
    1. 解析 聊天记录.txt → 有序事件流（每行文本 = 一个文本事件，每张图 = 一个图片事件）
    2. 按时间聚类：相邻事件间隔 ≤ window 秒归为同一簇
    3. 簇内「文本行 ↔ 图片」按出现顺序 1:1 配对
       · 文本行数 == 图片数 → 全部配对
       · 文本行数 < 图片数 → 前 N 张配对，其余记「待命名」
       · 文本行数 > 图片数 → 前 N 行配对，其余记「未使用」
"""

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
from datetime import datetime, date
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")

# ---------------------------------------------------------------------------
# 解析用的正则
# ---------------------------------------------------------------------------
MSG_HEAD_RE = re.compile(r'^·(.+)$')
TIME_RE = re.compile(r'^(\d{4})年(\d{1,2})月(\d{1,2})日\s+(\d{1,2}):(\d{2})\s*$')
PIC_RE = re.compile(r'^\[图片\]\s*(.+?)\s*$')

# 楼栋归一
A2H = {'１': '1', '２': '2', '３': '3', '４': '4', '５': '5'}
CN2H = {'一': '1', '二': '2', '三': '3', '四': '4', '五': '5',
        '六': '6', '七': '7', '八': '8', '九': '9'}

# 图片扩展名
PIC_EXT = {'.jpg', '.jpeg', '.png', '.webp', '.bmp', '.gif', '.heic'}

# 中文序数前缀「第」（后接楼层数字时）
ORDINAL_RE = re.compile(r'第(?=[一二三四五六七八九十\d]+\s*[层Ff])')

# 楼栋与阿拉伯楼层粘连（例：8-3宿舍2层 → 去「宿舍」后成 8-32层）
# 下游 scan_pics.FLOOR_RE 会把「32层」当楼层，导致 L2 楼层校验必挂 → 粘连时楼层转中文数字
BLDG_FLOOR_GLUE_RE = re.compile(r'(8-[1-5]|(?<![\d-])[3569]#|11#)(\d{1,2})(?=楼层|层|[Ff])')
CN_FLOOR = {1: '一', 2: '二', 3: '三', 4: '四', 5: '五', 6: '六', 7: '七',
            8: '八', 9: '九', 10: '十', 11: '十一', 12: '十二', 13: '十三',
            14: '十四', 15: '十五', 16: '十六', 17: '十七', 18: '十八',
            19: '十九', 20: '二十', 21: '二十一', 22: '二十二', 23: '二十三',
            24: '二十四', 25: '二十五', 26: '二十六', 27: '二十七',
            28: '二十八', 29: '二十九', 30: '三十'}


def cn_floor(digits: str) -> str:
    """阿拉伯楼层数字 → 中文数字（1~30）；超出范围原样返回，不猜。"""
    return CN_FLOOR.get(int(digits), digits)

# 尾部标点
TAIL_PUNCT = ' \t。．.，,、;；:：!！?？~～-—_'

# 中文标点（文件名内一律删除；、保留供楼栋并列场景，已在 4.3 步处理）
CN_PUNCT_RE = re.compile(r'[，。！？；：“”‘’《》（）【】「」]')

# 合法楼栋前缀（与下游 scan_pics.py 的 BLDG_ALIAS 对齐）
BLDG_HEAD_RE = re.compile(r'^(3#|5#|6#|9#|8-[1-5]|11#|室外|运动场)')

# 序号引用（如「问题3」「第4张」）——描述不在群里，需下游反查销项清单（2026-09-12 扩充「第N张」形态）
SEQ_REF_RE = re.compile(r'(?:问题\s*[一二三四五六七八九十\d]*|第\s*[一二三四五六七八九十\d]+\s*张)\s*$')


def load_json(p: Path):
    with open(p, "r", encoding="utf-8") as f:
        return json.load(f)


def load_rules(explicit):
    cands = []
    if explicit:
        cands.append(Path(explicit))
    here = Path(__file__).resolve().parent
    cands += [here.parent / "归一表.json", Path.cwd() / "归一表.json"]
    for c in cands:
        if c.is_file():
            d = load_json(c)
            return {k: v for k, v in d.items() if not str(k).startswith("_")}
    return {}


def md5_of(p: Path) -> str:
    h = hashlib.md5()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


# ---------------------------------------------------------------------------
# 1. 解析聊天记录.txt
# ---------------------------------------------------------------------------
def parse_chat(txt: Path):
    """返回有序事件流 [{'kind':'pic'|'text', 'time':datetime, 'file'|'text':..., 'sender':...}]"""
    try:
        content = txt.read_text(encoding="utf-8", errors="replace")
    except OSError:
        return []
    lines = content.splitlines()
    events = []
    i, n = 0, len(lines)
    while i < n:
        head = lines[i].strip()
        m = MSG_HEAD_RE.match(head)
        if not m:
            i += 1
            continue
        sender = m.group(1)
        # 下一行必须是时间行
        if i + 1 >= n:
            break
        tm = TIME_RE.match(lines[i + 1].strip())
        if not tm:
            i += 1
            continue
        when = datetime(int(tm.group(1)), int(tm.group(2)), int(tm.group(3)),
                        int(tm.group(4)), int(tm.group(5)))
        i += 2
        # 收集内容行，直到下一个「·」开头的行
        while i < n and not MSG_HEAD_RE.match(lines[i].strip()):
            body = lines[i].strip()
            if body:
                pm = PIC_RE.match(body)
                if pm:
                    events.append({"kind": "pic", "time": when,
                                   "file": pm.group(1), "sender": sender})
                else:
                    events.append({"kind": "text", "time": when,
                                   "text": body, "sender": sender})
            i += 1
    return events


# ---------------------------------------------------------------------------
# 2. 按时间聚类
# ---------------------------------------------------------------------------
def cluster(events, window_sec):
    clusters, cur = [], []
    for e in events:
        if cur and (e["time"] - cur[-1]["time"]).total_seconds() > window_sec:
            clusters.append(cur)
            cur = []
        cur.append(e)
    if cur:
        clusters.append(cur)
    return clusters


# ---------------------------------------------------------------------------
# 3. 簇内配对
# ---------------------------------------------------------------------------
def pair_in_cluster(cl):
    """返回 (pairs, orphan_pics, unused_texts)
    pairs = [(pic_event, text_event), ...]"""
    pics = [e for e in cl if e["kind"] == "pic"]
    texts = [e for e in cl if e["kind"] == "text"]
    k = min(len(pics), len(texts))
    pairs = [(pics[j], texts[j]) for j in range(k)]
    return pairs, pics[k:], texts[k:]


# ---------------------------------------------------------------------------
# 4. 归一：群文字 → 文件名主干
# ---------------------------------------------------------------------------
def normalize(text, rules, max_len=30):
    s = text.strip()

    # 4.0 去 @@提及 前缀
    s = re.sub(r'^@@[^\s　]+[\s　]*', '', s)

    # 4.2 楼栋归一（顺序重要：先 8-N 家族，再单楼栋，最后中文数字）
    #     楼栋后缀「楼」加负向断言：8-4楼道 → 不得吃成 8-4道（2026-09-12 修）
    s = re.sub(r'8\s*[-－]\s*([1-5１-５])\s*(?:[#＃]|号楼|号(?![楼层])|楼(?![道梯层])|栋)?',
               lambda m: '8-' + A2H.get(m.group(1), m.group(1)), s)
    s = re.sub(r'(?<![\d-])([3569])\s*(?:号楼|[#＃]|号(?![楼层])|楼(?![层])|栋)',
               lambda m: m.group(1) + '#', s)
    s = re.sub(r'([一二三四五六七八九])\s*号楼',
               lambda m: CN2H[m.group(1)] + '#', s)

    # 4.3 多楼栋并列取首个：8-3、4、5宿舍 → 8-3宿舍 / 3#、5# → 3#
    s = re.sub(r'(8-\d)[、,]\s*\d+(?:\s*[、,]\s*\d+)*', r'\1', s)
    s = re.sub(r'([3569]#)[、,]\s*\d+(?:\s*[、,]\s*\d+)*', r'\1', s)

    # 4.4 去中文序数「第」（后接楼层）：第五层 → 五层
    s = ORDINAL_RE.sub('', s)

    # 4.5 替换表
    rep = rules.get("替换") or {}
    for a, b in rep.items():
        if a and isinstance(b, str):
            s = s.replace(a, b)

    # 4.6 去除表
    for w in (rules.get("去除") or []):
        if w:
            s = s.replace(w, "")

    # 4.7 清尾部标点与空白
    s = s.strip(TAIL_PUNCT)

    # 4.8 清中文标点（保留 、 与 -）
    s = CN_PUNCT_RE.sub('', s)

    # 4.9 清非法字符与空白
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', '', s)
    s = re.sub(r'[　\s]+', '', s)

    # 4.9a 楼栋与阿拉伯楼层粘连 → 楼层转中文数字
    #      例：8-3宿舍2层… → 去「宿舍」后成 8-32层…（下游会读成「32层」）
    #      转成 8-3二层… 与 2026-09-11 已落盘风格一致（8-3二层建筑垃圾未清理）
    s = BLDG_FLOOR_GLUE_RE.sub(lambda m: m.group(1) + cn_floor(m.group(2)), s)

    # 4.10 长度上限（超出截断，调用方负责记提示）
    if max_len and len(s) > max_len:
        s = s[:max_len]

    return s.strip(TAIL_PUNCT)


# ---------------------------------------------------------------------------
# 5. 落盘
# ---------------------------------------------------------------------------
def resolve_day_date(day_dir: Path, explicit):
    if explicit:
        return date.fromisoformat(explicit)
    # 从 .../2026年9月/9月11日 推断
    m = re.match(r'^(\d{1,2})月(\d{1,2})日$', day_dir.name)
    if m:
        ym = re.search(r'(\d{4})年(\d{1,2})月', day_dir.parent.name)
        if ym:
            return date(int(ym.group(1)), int(m.group(1)), int(m.group(2)))
    return date.today()


def main():
    ap = argparse.ArgumentParser(description="微信转发隐患图片清洗（纯脚本 · 零读图）")
    ap.add_argument("--day-dir", required=True, help="当日目录，例：D:\\项目\\黄石二中\\监理日志\\2026年9月\\9月11日")
    ap.add_argument("--date", help="只处理该日期的消息（YYYY-MM-DD），默认从 --day-dir 推断")
    ap.add_argument("--src", help="微信转发包根目录，默认受管 tmp 路径")
    ap.add_argument("--rule", help="归一表 json 路径")
    ap.add_argument("--window", type=int, default=180, help="簇内合并窗口（秒），默认 180")
    ap.add_argument("--max-len", type=int, default=30, help="文件名主干长度上限，默认 30")
    ap.add_argument("--dry-run", action="store_true", help="只报告不复制")
    args = ap.parse_args()

    day_dir = Path(args.day_dir).resolve()
    if not day_dir.is_dir():
        print(f"[X] 当日目录不存在：{day_dir}")
        return 2
    target_date = resolve_day_date(day_dir, args.date)
    rules = load_rules(args.rule)

    src_root = Path(args.src) if args.src else (Path.home() / ".workbuddy" / "app" / "tmp" / "wechat-chat-history")
    if not src_root.is_dir():
        print(f"[X] 微信转发包目录不存在：{src_root}")
        print("    微信「转发到 WorkBuddy」后才有数据，日常为空。")
        return 2

    out_dir = day_dir / "隐患图片"
    proc_dir = day_dir / ".process"

    # ---- 收集所有包 ----
    pkgs = sorted([d for d in src_root.iterdir() if d.is_dir() and (d / "聊天记录.txt").is_file()])
    if not pkgs:
        print(f"[X] 未找到任何含 聊天记录.txt 的转发包：{src_root}")
        return 2

    archived, orphan_pics, unused_texts, missing_files = [], [], [], []
    pkg_stat = []

    for pkg in pkgs:
        events = parse_chat(pkg / "聊天记录.txt")
        day_events = [e for e in events if e["time"].date() == target_date]
        if not day_events:
            pkg_stat.append((pkg.name, 0, 0))
            continue
        pic_cnt = sum(1 for e in day_events if e["kind"] == "pic")
        pkg_stat.append((pkg.name, len(day_events), pic_cnt))

        pic_dir = pkg / "聊天记录内的图片、视频和文件"
        for cl in cluster(day_events, args.window):
            pairs, orphans, unused = pair_in_cluster(cl)
            for p_ev, t_ev in pairs:
                stem = normalize(t_ev["text"], rules, args.max_len)
                if not stem:
                    unused_texts.append((pkg.name, t_ev["time"], t_ev["text"], "归一后为空"))
                    orphans.append(p_ev)
                    continue
                src_file = pic_dir / p_ev["file"]
                if not src_file.is_file():
                    missing_files.append((pkg.name, p_ev["file"]))
                    continue
                ext = src_file.suffix.lower()
                # 质量标记：缺楼栋 / 序号引用 / 已截断
                flags = []
                if not BLDG_HEAD_RE.match(stem):
                    flags.append("[缺楼栋]")
                if SEQ_REF_RE.search(stem):
                    flags.append("[序号引用]")
                if len(stem) >= args.max_len:
                    flags.append("[已截断]")
                archived.append({
                    "pkg": pkg.name,
                    "src": src_file,
                    "new": stem + ext,
                    "text": t_ev["text"],
                    "time": p_ev["time"],
                    "sender": p_ev["sender"],
                    "flags": flags,
                })
            for p_ev in orphans:
                orphan_pics.append((pkg.name, p_ev["file"], p_ev["time"], p_ev["sender"]))
            for t_ev in unused:
                unused_texts.append((pkg.name, t_ev["time"], t_ev["text"], "无对应图片"))

    # ---- 同批内重名去重（保留首条，其余记提示） ----
    seen_names = {}
    deduped, dup_name_hits = [], []
    for a in archived:
        key = a["new"]
        if key in seen_names:
            dup_name_hits.append((key, a["src"].name, seen_names[key]))
            continue
        seen_names[key] = a["src"].name
        deduped.append(a)
    archived = deduped

    # ---- 写盘 ----
    copied, skipped_md5, conflicted = [], [], []
    if not args.dry_run and archived:
        out_dir.mkdir(parents=True, exist_ok=True)
        exist_md5 = {}
        for f in out_dir.iterdir():
            if f.is_file() and f.suffix.lower() in PIC_EXT:
                exist_md5.setdefault(md5_of(f), f.name)
        for a in archived:
            dst = out_dir / a["new"]
            src_md5 = md5_of(a["src"])
            if src_md5 in exist_md5:
                a["落点"] = exist_md5[src_md5]
                skipped_md5.append(a)
                continue
            if dst.exists():
                # 同名不同内容 → 另存
                for k in range(1, 100):
                    cand = dst.with_name(f"{dst.stem}.dup{k}{dst.suffix}")
                    if not cand.exists():
                        dst = cand
                        break
                conflicted.append((a["new"], dst.name))
            shutil.copy2(a["src"], dst)
            exist_md5[src_md5] = dst.name
            a["落点"] = dst.name
            copied.append(a)

    # ---- 清单 ----
    proc_dir.mkdir(parents=True, exist_ok=True)
    md = []
    md.append(f"# 隐患图片清洗清单 · {target_date.isoformat()}")
    md.append("")
    md.append(f"- 源包根目录：`{src_root}`")
    md.append(f"- 命中当日消息的包：{sum(1 for _, n, _ in pkg_stat if n)} / {len(pkg_stat)}")
    md.append(f"- 配对成功：{len(archived)} 条")
    md.append(f"- 复制：{len(copied)} 张" + ("（dry-run 未写盘）" if args.dry_run else ""))
    md.append(f"- MD5 已在库跳过：{len(skipped_md5)} 张")
    md.append(f"- 同文件名不同内容另存：{len(conflicted)} 张")
    md.append(f"- 待命名（无群文字）：{len(orphan_pics)} 张")
    md.append(f"- 源文件缺失：{len(missing_files)} 张")
    md.append("")
    md.append("## 一、已归档（原文件名 → 新文件名）")
    md.append("")
    if archived:
        md.append("| # | 新文件名 | 标记 | 来源群文字 | 时间 | 发送人 | 原文件名 |")
        md.append("|---|---|---|---|---|---|---|")
        for i, a in enumerate(archived, 1):
            fl = " ".join(a.get("flags") or []) or "—"
            md.append(f"| {i} | `{a['new']}` | {fl} | {a['text']} | {a['time']:%m-%d %H:%M} | {a['sender']} | `{a['src'].name}` |")
    else:
        md.append("_（无）_")
    md.append("")
    md.append("## 一之二、需人工关注（标记含义）")
    md.append("")
    md.append("| 标记 | 含义 | 处理方 |")
    md.append("|---|---|---|")
    md.append("| `[缺楼栋]` | 群文字本身未写楼栋，脚本不推断（防补全铁律） | 人工补，或交下游按上下文定 |")
    md.append("| `[序号引用]` | 「问题3」「第4张」类引用，描述不在群里 | 下游 `隐患图片映射插入` 反查销项清单 |")
    md.append("| `[已截断]` | 超过 `--max-len` 上限 | 人工核，必要时改归一表 |")
    md.append("")
    md.append("## 二、待命名（群内无文字说明，本层不归档）")
    md.append("")
    if orphan_pics:
        md.append("| # | 原文件名 | 时间 | 发送人 | 包 |")
        md.append("|---|---|---|---|---|")
        for i, (pk, fn, tm, sd) in enumerate(orphan_pics, 1):
            md.append(f"| {i} | `{fn}` | {tm:%m-%d %H:%M} | {sd} | {pk} |")
    else:
        md.append("_（无）_")
    md.append("")
    md.append("## 三、提示项（重名 / 缺失 / 文字未用）")
    md.append("")
    rows = []
    for k, srcname, keep in dup_name_hits:
        rows.append(("同批重名", f"`{k}`", f"保留 `{keep}`，丢弃 `{srcname}`"))
    for pk, fn in missing_files:
        rows.append(("源文件缺失", f"`{fn}`", f"包 {pk}"))
    for pk, tm, tx, why in unused_texts:
        rows.append(("文字未用", f"{tm:%m-%d %H:%M}", f"{tx}（{why}）"))
    for a in skipped_md5:
        rows.append(("MD5 已在库", f"`{a['new']}`", f"→ 已有 `{a['落点']}`"))
    if rows:
        md.append("| 类型 | 对象 | 说明 |")
        md.append("|---|---|---|")
        for t, o, d in rows:
            md.append(f"| {t} | {o} | {d} |")
    else:
        md.append("_（无）_")
    md.append("")

    report = proc_dir / "隐患图片清洗清单.md"
    report.write_text("\n".join(md), encoding="utf-8")

    # ---- 控制台摘要 ----
    print(f"[日期] {target_date.isoformat()}")
    print(f"[源包] {len(pkgs)} 个，其中 {sum(1 for _, n, _ in pkg_stat if n)} 个含当日消息")
    for name, n, pc in pkg_stat:
        if n:
            print(f"        - {name}: {n} 条事件 / {pc} 张图")
    print(f"[配对] {len(archived)} 条")
    print(f"[复制] {len(copied)} 张" + ("（dry-run 未写盘）" if args.dry_run else ""))
    print(f"[跳过] MD5 已在库 {len(skipped_md5)} 张 / 同批重名 {len(dup_name_hits)} 条")
    print(f"[待命名] {len(orphan_pics)} 张（无群文字，本层不归档）")
    if missing_files:
        print(f"[缺失] {len(missing_files)} 张源文件不存在")
    print(f"[清单] {report}")
    print()
    print("[已归档]")
    for a in archived:
        fl = "".join(a.get("flags") or [])
        fl = ("  " + fl) if fl else ""
        print(f"  {a['new']}{fl}")
        print(f"    ← {a['text']}  ({a['time']:%H:%M} {a['sender']})")
    n_flag = sum(1 for a in archived if a.get("flags"))
    if n_flag:
        print()
        print(f"[需关注] {n_flag} 条带标记，详见清单「一之二」")
    if orphan_pics:
        print()
        print("[待命名]")
        for pk, fn, tm, sd in orphan_pics:
            print(f"  {fn}  ({tm:%H:%M} {sd})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
