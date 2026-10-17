#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
落盘.py — 微信转发清洗结果落盘（档1 · 幂等）

用途
    把已通过对账的 清洗结果.json 变成两份真产物：
        1) <当日目录>/监理日志条目.md   工作验收 + 材料入场，一行一条
        2) <当日目录>/隐患图片/         文件名 = 隐患清单条目

用法
    python -P 落盘.py <清洗结果.json> --day-dir "<当日目录>" [选项]

选项
    --dry-run           只报告不写盘
    --append-input      额外把条目行并入 <当日目录>/input.md 的对应节（按行去重）
    --force             对账有阻断项时仍落盘（默认拒绝，防幻觉流进日报）
    --white <路径>      白名单.json（默认脚本上级目录）

幂等保证
    · 图片按 MD5 去重：目标目录已有同 MD5 → 跳过
    · 已有同名但内容不同 → 报冲突，另存 `名字.dup1.jpg`
    · 生成的 .md 整份重写（不用追加，避免重复）
    · --append-input 按行文本去重，已有行跳过

> 微信转发是**部分**不是全天，所以只做增量并入，绝不整份覆盖 input.md。
"""

import argparse
import hashlib
import json
import re
import shutil
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")

# 目标名 → .md 里的小节标题
SECTION_ORDER = ["现场巡视与验收", "材料进场"]
# input.md 里小节的匹配关键词（标题含其一即认为命中）
SECTION_HINT = {
    "现场巡视与验收": ("巡视", "验收"),
    "材料进场": ("材料", "进场", "入场"),
}


def load_json(p: Path):
    with open(p, "r", encoding="utf-8") as f:
        return json.load(f)


def load_white(explicit):
    cands = []
    if explicit:
        cands.append(Path(explicit))
    here = Path(__file__).resolve().parent
    cands += [here.parent / "白名单.json", Path.cwd() / "白名单.json"]
    for c in cands:
        if c.is_file():
            d = load_json(c)
            # 忽略 _ 开头的注释键（_说明 / _待补充），它们只是给人看的
            return {k: v for k, v in d.items() if not str(k).startswith("_")}
    return {}


def md5_of(p: Path) -> str:
    h = hashlib.md5()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def sanitize(name: str) -> str:
    """文件名里的非法字符替换掉。"""
    name = str(name).strip()
    name = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", name)
    return name.strip(" .")


def is_blank(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def build_md(meta: dict, entries: list) -> str:
    """生成 监理日志条目.md（两节，一行一条）。"""
    buckets = {}
    for e in entries:
        if e.get("类别") == "隐患图片":
            continue
        line = (e.get("内容行") or "").strip()
        if not line:
            continue
        if line.startswith("- "):
            line = line[2:].strip()
        tgt = (e.get("目标") or "现场巡视与验收").strip()
        buckets.setdefault(tgt, [])
        if line not in buckets[tgt]:
            buckets[tgt].append(line)

    order = [s for s in SECTION_ORDER if s in buckets]
    order += [s for s in buckets if s not in order]

    L = [f"# 监理日志条目 · {meta.get('日期', '(未填日期)')}", ""]
    L.append(f"> 来源：{meta.get('来源包', '(未填)')}")
    L.append("> 用途：并入 input.md，每行一条；未读到的字段不补、不推断")
    L.append("")
    for s in order:
        L.append(f"## {s}")
        L.append("")
        for line in buckets[s]:
            L.append(f"- {line}")
        L.append("")
    if not order:
        L.append("_(无 工作验收 / 材料入场 条目)_")
        L.append("")
    return "\n".join(L)


def append_to_input(input_md: Path, new_lines: dict, dry: bool) -> list:
    """把 {小节: [行]} 并入 input.md，按行去重。返回日志条目列表。"""
    log = []
    if not input_md.is_file():
        return [f"[!] 未找到 {input_md}，跳过 --append-input"]

    lines = input_md.read_text(encoding="utf-8").splitlines()
    # 定位节：标题行 -> (起, 止)
    heads = [(i, l.strip()) for i, l in enumerate(lines) if l.lstrip().startswith("#")]
    inserts = []  # (位置, 文本行)

    for sec, items in new_lines.items():
        hints = SECTION_HINT.get(sec, (sec,))
        hit = None
        for k, (i, l) in enumerate(heads):
            if any(h in l for h in hints):
                hit = k
                break
        if hit is None:
            log.append(f"[!] input.md 里找不到『{sec}』节，该组 {len(items)} 行未并入")
            continue
        start = heads[hit][0]
        end = heads[hit + 1][0] if hit + 1 < len(heads) else len(lines)
        body = lines[start + 1:end]
        exist = {re.sub(r"^[\s\-\*•]+", "", b).strip() for b in body}
        add = [it for it in items if re.sub(r"^[\s\-\*•]+", "", it).strip() not in exist]
        if not add:
            log.append(f"[=] 『{sec}』{len(items)} 行已全部存在，无需追加")
            continue
        # 插到该节正文最后一行之后（跳过尾部空行）
        pos = end
        while pos - 1 > start and not lines[pos - 1].strip():
            pos -= 1
        inserts.append((pos, [f"- {a}" for a in add]))
        log.append(f"[+] 『{sec}』追加 {len(add)} 行（已存在 {len(items) - len(add)} 行）")

    if not dry:
        for pos, block in sorted(inserts, key=lambda x: -x[0]):
            lines[pos:pos] = block
        input_md.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return log


def main():
    ap = argparse.ArgumentParser(description="微信转发清洗结果落盘")
    ap.add_argument("json_file", help="清洗结果.json 路径")
    ap.add_argument("--day-dir", required=True, help="当日工作目录")
    ap.add_argument("--dry-run", action="store_true", help="只报告不写盘")
    ap.add_argument("--append-input", action="store_true", help="并入 input.md（按行去重）")
    ap.add_argument("--force", action="store_true", help="有阻断项也落盘")
    ap.add_argument("--white", default=None, help="白名单.json 路径")
    args = ap.parse_args()

    jf = Path(args.json_file)
    if not jf.is_file():
        print(f"[X] 找不到 {jf}", file=sys.stderr)
        return 1
    data = load_json(jf)
    entries = data.get("条目") or []
    day_dir = Path(args.day_dir).resolve()
    dry = args.dry_run

    # ---- 落盘前自检：复用对账.py，有阻断就停 ----
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import importlib
        ledger = importlib.import_module("对账")
        white = load_white(args.white)
        src = data.get("源目录")
        src_dir = Path(src) if src and Path(src).is_dir() else None
        blocks = []
        for i, e in enumerate(entries, 1):
            blocks += [x for x in ledger.check_entry(i, e, src_dir, white) if x[0] == ledger.BLOCK]
        # 跨文件核对（input.md 存在时才做）
        imp = day_dir / "input.md"
        if imp.is_file():
            cb, _ = ledger.check_cross(entries, imp.read_text(encoding="utf-8").splitlines(), white)
            blocks += cb
    except Exception as ex:  # 对账不可用时降级为告警，不阻断
        print(f"[!] 前置对账不可用（{ex}），请确认已单独跑过 对账.py")
        blocks = []

    if blocks and not args.force:
        print(f"[X] 对账仍有 {len(blocks)} 项阻断，拒绝落盘（防幻觉流进日报）。")
        for _, typ, fn, msg in blocks[:10]:
            print(f"    - [{typ}] {fn}：{msg}")
        print("    先跑 对账.py 看完整报告；确需强行落盘加 --force。")
        return 1

    print(f"=== 落盘 {'(dry-run) ' if dry else ''}· {data.get('日期', '(未填日期)')} ===")
    print(f"当日目录：{day_dir}")
    if not day_dir.is_dir():
        if dry:
            print(f"[!] 当日目录不存在：{day_dir}")
        else:
            day_dir.mkdir(parents=True, exist_ok=True)
            print(f"[+] 新建当日目录：{day_dir}")

    # ---- 1) 隐患图片 ----
    pic_dir = day_dir / "隐患图片"
    src_base = Path(data["源目录"]) if data.get("源目录") else None
    existing = {}   # md5 -> 文件名
    if pic_dir.is_dir():
        for f in pic_dir.iterdir():
            if f.is_file():
                existing.setdefault(md5_of(f), f.name)

    stats = {"复制": 0, "跳过重复": 0, "冲突另存": 0, "缺源": 0, "缺名": 0}
    for e in entries:
        if e.get("类别") != "隐患图片":
            continue
        tgt = sanitize(e.get("目标文件名") or "")
        if not tgt:
            stats["缺名"] += 1
            print(f"[!] 隐患条目缺 目标文件名，跳过：{e.get('内容行') or e.get('图')}")
            continue
        if not Path(tgt).suffix:
            tgt += ".jpg"
        for g in (e.get("图") or []):
            sp = (src_base / g) if src_base else None
            if not sp or not sp.is_file():
                stats["缺源"] += 1
                print(f"[!] 源图不存在：{g}")
                continue
            h = md5_of(sp)
            if h in existing:
                stats["跳过重复"] += 1
                print(f"[=] {g} 已在库（{existing[h]}），跳过")
                continue
            dst = pic_dir / tgt
            if dst.exists():
                stem, suf = dst.stem, dst.suffix
                n = 1
                while dst.exists():
                    dst = pic_dir / f"{stem}.dup{n}{suf}"
                    n += 1
                stats["冲突另存"] += 1
                print(f"[±] 同名不同内容，另存为 {dst.name}")
            else:
                stats["复制"] += 1
                print(f"[+] {g} → 隐患图片/{dst.name}")
            if not dry:
                pic_dir.mkdir(parents=True, exist_ok=True)
                shutil.copy2(sp, dst)
            existing[h] = dst.name

    # ---- 2) 监理日志条目.md ----
    md_path = day_dir / "监理日志条目.md"
    md_text = build_md(data, entries)
    if not dry:
        md_path.write_text(md_text, encoding="utf-8")
    print(f"[{'~' if dry else '+'}] 生成 {md_path.name}"
          f"（{sum(1 for l in md_text.splitlines() if l.startswith('- '))} 行）")

    # ---- 3) 可选并入 input.md ----
    if args.append_input:
        new_lines = {}
        for e in entries:
            if e.get("类别") == "隐患图片":
                continue
            line = (e.get("内容行") or "").strip()
            if not line:
                continue
            new_lines.setdefault((e.get("目标") or "现场巡视与验收").strip(), [])
            if line not in new_lines[(e.get("目标") or "现场巡视与验收").strip()]:
                new_lines[(e.get("目标") or "现场巡视与验收").strip()].append(line)
        for msg in append_to_input(day_dir / "input.md", new_lines, dry):
            print(msg)

    print()
    print("统计：" + "　".join(f"{k} {v}" for k, v in stats.items() if v))
    print(f"产物：{md_path.name}　隐患图片/（{len(list(pic_dir.glob('*'))) if pic_dir.is_dir() else 0} 张）")
    if dry:
        print("（dry-run：未写入任何文件）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
