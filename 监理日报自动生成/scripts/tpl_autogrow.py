# -*- coding: utf-8 -*-
"""
tpl_autogrow.py —— 模板类目「真自增」执行器（2026-11-01 建立）
================================================================
解决什么
--------
§0 的 C-08 / 0.7 SOP 要求「缺口首次出现即代拟并**提请→人确认→当次入库**」，
但「确认后入库」这一步靠人盯：10/14–11/01 期间 3 条真缺口全部停在「已提请、未入库」，
模板 18 天没长，缺口被迫反复代拟、借历史 verbatim 兜，句式逐日漂移。

本脚本把**除「句子内容」外的所有机械动作自动化**：
  解析当日《模板未命中清单》 → 过滤已存在 → 中文编号续接 → 克隆样式入库
  → 回读实测计数 → 同步 SKILL.md 真值表 + §0启动契约 → 跑 check_consistency
  → 写《模板自增日志》（含回滚所需信息）

安全阀
------
1. **默认 --dry-run**：只打印将要入库的条目，不写盘。
2. `--write` 才落盘；落盘前**自动备份**模板到 `_bak/模板_自增前_<时间戳>.docx`。
3. 单次上限 `--max 5`：超过则全部拒绝（防解析异常批量污染模板）。
4. **幂等**：类目名已存在则跳过。
5. 句子内容取自当日已用于成品、经你审过的代拟句（清单原文），脚本不改写措辞。

用法
----
  python tpl_autogrow.py --list "D:\\...\\.process\\模板未命中清单_20261101.md"            # 预演
  python tpl_autogrow.py --list ... --write                                              # 落盘
  python tpl_autogrow.py --list ... --write --tpl <另一个模板.docx> --no-sync            # 只改模板
"""
import os
import re
import sys
import io
import copy
import shutil
import argparse
import datetime
import subprocess

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)                      # …\监理日报自动生成
TPL = os.path.join(SKILL, "模板", "黄石二中新校区监理日志模板.docx")
SKILL_MD = os.path.join(SKILL, "SKILL.md")
CONTRACT = os.path.join(os.path.dirname(SKILL), "监理日志日常流水线", "§0启动契约.md")
LOG = os.path.join(SKILL, "模板自增日志.md")
BAK_DIR = os.path.join(SKILL, "_bak")

CN = "零一二三四五六七八九"


def cn2int(s):
    """中文数字 → 整数（支持 一~九十九）"""
    s = s.strip()
    if not s:
        return 0
    if s == "十":
        return 10
    if "十" in s:
        a, _, b = s.partition("十")
        return (int(cn2int(a) or 1) if a else 1) * 10 + (cn2int(b) if b else 0)
    if len(s) == 1 and s in CN:
        return CN.index(s)
    return 0


def int2cn(n):
    """整数 → 中文数字（1~99）"""
    if n < 10:
        return CN[n]
    if n < 20:
        return "十" + (CN[n % 10] if n % 10 else "")
    t, u = divmod(n, 10)
    return CN[t] + "十" + (CN[u] if u else "")


HEAD_RE = re.compile(r'^（([一二三四五六七八九十]+)）\s*(.+)$')


def read_cats(doc):
    """返回 [(类别'工序'|'材料', 编号int, 名称, 标题段索引, 正文段索引)]"""
    from docx import Document
    ps = doc.paragraphs
    out = []
    section = "工序"
    for i, p in enumerate(ps):
        t = p.text.strip()
        if t.startswith("二、材料进场验收"):
            section = "材料"
            continue
        m = HEAD_RE.match(t)
        if not m:
            continue
        out.append((section, cn2int(m.group(1)), m.group(2).strip(), i,
                    i + 1 if i + 1 < len(ps) else None))
    return out


def norm(s):
    """名称归一化：去空白、全角括号转半角（'PE 电熔' 与 'PE电熔' 视为同一类目）"""
    return re.sub(r'\s+', '', s or '').replace('（', '(').replace('）', ')')


def parse_list(md_path):
    """解析《模板未命中清单》里的真缺口：
        ### （工序）名称 —— 建议接（四十二）之后
        > 正文……
    只取「真缺口」小节之后的内容；标题含「未计入缺口」的条目跳过（口径：近似采信不入库）。
    """
    txt = io.open(md_path, encoding='utf-8', errors='replace').read()
    idx = txt.find("真缺口")
    seg = txt[idx:] if idx >= 0 else txt
    out = []
    for m in re.finditer(
            r'^###\s*[（(](工序|材料)[）)]\s*(.+?)(?:\s*——.*)?$', seg, re.M):
        kind, name = m.group(1), m.group(2).strip()
        if "未计入缺口" in m.group(0) or "近似采信" in m.group(0):
            continue
        # 取该标题后第一行以 > 开头的正文
        tail = seg[m.end():]
        body = ""
        for ln in tail.splitlines():
            ln = ln.strip()
            if not ln:
                continue
            if ln.startswith(">"):
                body = ln.lstrip("> ").strip()
                break
            if ln.startswith("#"):
                break
        if body and len(body) > 20:
            out.append((kind, name, body))
    return out


def clone_para(src_p, text):
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    new = copy.deepcopy(src_p)
    runs = new.findall(qn('w:r'))
    if not runs:
        return new
    first = runs[0]
    for r in runs[1:]:
        new.remove(r)
    for t in first.findall(qn('w:t')):
        first.remove(t)
    t = OxmlElement('w:t')
    t.set(qn('xml:space'), 'preserve')
    t.text = text
    first.append(t)
    return new


def sync_counts(doc, write=True):
    """回读模板实测计数，同步 SKILL.md 真值表与 §0启动契约"""
    cats = read_cats(doc)
    proc = sum(1 for c in cats if c[0] == "工序")
    mat = sum(1 for c in cats if c[0] == "材料")
    total = proc + mat
    msg = f"实测 工序 {proc} / 材料 {mat} / 合计 {total}"
    if not write:
        return msg, (proc, mat, total)

    # SKILL.md 真值表三行
    t = io.open(SKILL_MD, encoding='utf-8', newline='').read()
    t = re.sub(r'\| 工序类 \| \*\*\d+ 类\*\*', f'| 工序类 | **{proc} 类**', t)
    t = re.sub(r'\| 材料类 \| \*\*\d+ 类\*\*', f'| 材料类 | **{mat} 类**', t)
    t = re.sub(r'\| 合计 \| \*\*\d+ 类目\*\*', f'| 合计 | **{total} 类目**', t)
    io.open(SKILL_MD, 'w', encoding='utf-8', newline='').write(t)

    # §0启动契约里的 "N 工序 + M 材料 = K 类目"
    if os.path.exists(CONTRACT):
        c = io.open(CONTRACT, encoding='utf-8', newline='').read()
        c = re.sub(r'\d+ 工序 \+ \d+ 材料 = \d+ 类目',
                   f'{proc} 工序 + {mat} 材料 = {total} 类目', c)
        io.open(CONTRACT, 'w', encoding='utf-8', newline='').write(c)
    return msg, (proc, mat, total)


def main():
    ap = argparse.ArgumentParser(description="模板类目真自增执行器")
    ap.add_argument("--list", required=True, help="当日《模板未命中清单_*.md》")
    ap.add_argument("--tpl", default=TPL, help="模板 docx（默认生产模板）")
    ap.add_argument("--write", action="store_true", help="落盘（默认只预演）")
    ap.add_argument("--max", type=int, default=5, help="单次入库上限，超出全部拒绝")
    ap.add_argument("--no-sync", action="store_true", help="不改 SKILL.md / 契约")
    args = ap.parse_args()

    from docx import Document

    if not os.path.exists(args.list):
        print(f"[ABORT] 清单不存在：{args.list}")
        return 2
    if not os.path.exists(args.tpl):
        print(f"[ABORT] 模板不存在：{args.tpl}")
        return 2

    doc = Document(args.tpl)
    cats = read_cats(doc)
    exist = {c[2] for c in cats}
    proc_max = max([c[1] for c in cats if c[0] == "工序"] or [0])
    mat_max = max([c[1] for c in cats if c[0] == "材料"] or [0])

    print("=" * 74)
    print("模板真自增 · " + ("写入模式" if args.write else "预演模式（--write 才落盘）"))
    print("=" * 74)
    print(f"模板   : {args.tpl}")
    print(f"现状   : 工序 {proc_max} 类 / 材料 {mat_max} 类 / 合计 {len(cats)} 类目")
    print(f"清单   : {os.path.basename(args.list)}")

    cands = parse_list(args.list)
    print(f"解析   : 真缺口 {len(cands)} 条")
    if not cands:
        print("  未解析到条目（清单格式不符），本次无需自增。")
        return 0

    todo, skip = [], []
    exist_n = {norm(c[2]) for c in cats}
    for kind, name, body in cands:
        n = norm(name)
        if n in exist_n or any(n in e or e in n for e in exist_n):
            skip.append((kind, name, "已存在"))
        else:
            todo.append((kind, name, body))

    for kind, name, why in skip:
        print(f"  [跳过] （{kind}）{name} —— {why}")
    for kind, name, body in todo:
        print(f"  [新增] （{kind}）{name}")

    if not todo:
        print("\n结论：无需自增（全部已入库）。")
        return 0
    if len(todo) > args.max:
        print(f"\n[拒绝] 待入库 {len(todo)} 条 > 上限 {args.max}，疑似解析异常，未写盘。")
        return 3
    if not args.write:
        print(f"\n预演结束：将入库 {len(todo)} 条。加 --write 落盘。")
        return 0

    # ── 备份 ──────────────────────────────────────────────
    os.makedirs(BAK_DIR, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    bak = os.path.join(BAK_DIR, f"模板_自增前_{stamp}.docx")
    shutil.copy2(args.tpl, bak)
    print(f"\n[备份] {bak}")

    # ── 插入 ──────────────────────────────────────────────
    proc_cats = [c for c in cats if c[0] == "工序"]
    mat_cats = [c for c in cats if c[0] == "材料"]
    anchor_proc = doc.paragraphs[proc_cats[-1][4]]._p      # 最后一个工序正文段
    anchor_mat = doc.paragraphs[mat_cats[-1][4]]._p        # 最后一个材料正文段
    added = []
    for kind, name, body in todo:
        if kind == "工序":
            proc_max += 1
            src_t, src_b, anchor = (doc.paragraphs[proc_cats[-1][3]]._p, anchor_proc, anchor_proc)
            title = f"（{int2cn(proc_max)}）{name}"
        else:
            mat_max += 1
            src_t, src_b, anchor = (doc.paragraphs[mat_cats[-1][3]]._p, anchor_mat, anchor_mat)
            title = f"（{int2cn(mat_max)}）{name}"
        nt, nb = clone_para(src_t, title), clone_para(src_b, body)
        anchor.addnext(nt)
        nt.addnext(nb)
        if kind == "工序":
            anchor_proc = nb
        else:
            anchor_mat = nb
        added.append((kind, title, name))
        print(f"  + {title}")

    doc.save(args.tpl)
    print(f"[保存] {args.tpl}")

    # ── 回读 + 同步 + 核验 ────────────────────────────────
    doc2 = Document(args.tpl)
    msg, (p, m, tot) = sync_counts(doc2, write=not args.no_sync)
    print(f"[回读] {msg}" + ("　（已同步 SKILL.md 真值表 + §0启动契约）" if not args.no_sync else ""))

    if not args.no_sync and os.path.exists(os.path.join(HERE, "check_consistency.py")):
        r = subprocess.run([sys.executable, os.path.join(HERE, "check_consistency.py")],
                           capture_output=True, text=True, encoding='utf-8', errors='replace')
        tail = [l for l in (r.stdout or "").splitlines() if l.strip()][-2:]
        print("[核验] " + " | ".join(tail) + f"　退出码={r.returncode}")

    # ── 留痕 ──────────────────────────────────────────────
    head = ("# 模板自增日志\n\n"
            "> 由 `scripts/tpl_autogrow.py` 自动追加。每行 = 一次入库，可据此回滚。\n\n"
            "| 时刻 | 来源清单 | 类别 | 编号 · 名称 | 入库前备份 |\n|---|---|---|---|---|\n")
    if not os.path.exists(LOG):
        io.open(LOG, 'w', encoding='utf-8').write(head)
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with io.open(LOG, 'a', encoding='utf-8') as f:
        for kind, title, name in added:
            f.write(f"| {now} | `{os.path.basename(args.list)}` | {kind} | {title} | "
                    f"`_bak/{os.path.basename(bak)}` |\n")
    print(f"[留痕] {LOG}")
    print(f"\n完成：入库 {len(added)} 条 → 工序 {p} / 材料 {m} / 合计 {tot} 类目")
    return 0


if __name__ == "__main__":
    sys.exit(main())
