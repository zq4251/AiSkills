#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""由 scan_daily.py 的扫描结果，判定每条目标隐患的闭合状态与销项日。

判据（《销项清单》为「未闭合滚动表」，销项即删行）：
    末现日 == max(有整改后照片的日)  ->  已整改闭合，销项日 = 末现日
    末现日 >  max(有整改后照片的日)  ->  有销项影像但仍在列（异常，需人工复核）
    全期无销项影像                   ->  未销项
    完全无匹配记录                   ->  非本链条来源（如施工单位自行排查移送件）

用法：
    # A. 目标为 xlsx 台账（自动读「隐患部位」「隐患描述」两列）
    python track_closure.py scan.json --ledger 台账.xlsx [--sheet 隐患明细台账]
    # B. 目标为 JSON 列表 [{"seq":1,"part":"8-1","desc":"..."}, ...]
    python track_closure.py scan.json --items items.json
    # 可选 --out verdict.json
"""
import argparse
import json
import os
import re
import sys

TAIL = re.compile(r"[，,]?存在.*?风险。?$")


def norm(s):
    s = re.sub(r"\s+", "", s or "")
    s = re.sub(r"^(问题|隐患内容)[:：]", "", s)
    s = s.replace("建设垃圾", "建筑垃圾")
    s = re.sub(r"\d+[，,]?存在", "，存在", s)
    return s


def core(s):
    return TAIL.sub("", norm(s)).strip()


def load_targets_ledger(path, sheet, part_col, desc_col):
    try:
        import openpyxl
    except ImportError:
        sys.exit("读取 xlsx 需要 openpyxl：pip install openpyxl")
    ws = openpyxl.load_workbook(path, data_only=True)[sheet]
    hdr = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
    for name in (part_col, desc_col):
        if name not in hdr:
            sys.exit(f"台账中找不到列「{name}」，现有列：{list(hdr)}")
    out = []
    for r in range(2, ws.max_row + 1):
        desc = ws.cell(r, hdr[desc_col]).value
        if not desc:
            continue
        out.append(dict(seq=r - 1, part=str(ws.cell(r, hdr[part_col]).value or ""), desc=str(desc)))
    return out


def match(target, scan, strict_prefix=8):
    """内容双向包含，或核心串前 8 字命中；再退化为去掉部位前缀后的片段命中。"""
    c = core(target["desc"])
    hits = []
    for rec in scan:
        rc = core(rec["content"])
        if not rc:
            continue
        if c and (c in rc or rc in c):
            hits.append(rec)
        elif len(c) >= strict_prefix and c[:strict_prefix] in rc:
            hits.append(rec)
    if not hits:
        frag = re.sub(r"^(8-[1-5]|[3569]#|地下室顶板|地下室|屋面|一层|二层|三层|四层|五层|六层|外架作业面)", "", c)[:8]
        if len(frag) >= 4:
            hits = [r for r in scan if frag in core(r["content"])]
    return sorted(hits, key=lambda x: (x["day"], x["row"]))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("scan")
    ap.add_argument("--ledger")
    ap.add_argument("--sheet", default="隐患明细台账")
    ap.add_argument("--part-col", default="隐患部位")
    ap.add_argument("--desc-col", default="隐患描述")
    ap.add_argument("--items")
    ap.add_argument("--out", default=None)
    a = ap.parse_args()

    scan = json.load(open(a.scan, encoding="utf-8"))
    if a.items:
        targets = json.load(open(a.items, encoding="utf-8"))
    elif a.ledger:
        targets = load_targets_ledger(a.ledger, a.sheet, a.part_col, a.desc_col)
    else:
        sys.exit("必须提供 --ledger 或 --items 之一")

    out = []
    print(f"{'序':>3} | {'部位':<18} | {'出现日':<28} | {'销项影像日':<12} | 判定")
    for t in targets:
        hits = match(t, scan)
        days = sorted({h["day"] for h in hits})
        fix = sorted({h["day"] for h in hits if h["fix_img"] > 0})
        last = max(days) if days else None
        if not hits:
            verdict, fixd = "无销项记录（非本链条来源，需另找证据）", None
        elif fix and max(fix) == last:
            verdict, fixd = f"已整改闭合（销项09.{last:02d}）", last
        elif fix:
            verdict, fixd = f"有销项影像(09.{max(fix):02d})但末现09.{last:02d}仍在列，需复核", max(fix)
        else:
            verdict, fixd = f"未销项（末现09.{last:02d}）", None
        out.append(dict(seq=t["seq"], part=t["part"], desc=t["desc"], days=days, fix=fix,
                        last=last, fix_day=fixd, verdict=verdict))
        d = ",".join(f"{x:02d}" for x in days)
        f = ",".join(f"{x:02d}" for x in fix) or "-"
        print(f"{t['seq']:>3} | {str(t['part'])[:18]:<18} | {d[:28]:<28} | {f:<12} | {verdict}")

    done = sum(1 for o in out if o["fix_day"] and "闭合" in o["verdict"])
    print(f"\n合计 {len(out)} 条：已整改闭合 {done}，其他 {len(out) - done}")
    if a.out:
        json.dump(out, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        print("已写出 ->", a.out)


if __name__ == "__main__":
    main()
