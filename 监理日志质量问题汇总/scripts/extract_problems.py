# -*- coding: utf-8 -*-
"""监理日志「存在问题」栏提取器（只读）。

从月目录下各日《监理日报》/《监理日志》docx 中，提取“存在问题及处理情况”栏全文
（含安全方面、质量方面），按日输出为一个 txt，供后续整理质量问题清单。

用法：
  python extract_problems.py --month-dir "D:\\项目\\黄石二中\\监理日志\\2026年9月" \
      --start 1 --end 20 --out _q_only.txt
"""
import os, re, argparse
from docx import Document

DAY_RE = re.compile(r"^(\d+)月(\d+)日$")


def pick_finished(daydir, day_num):
    """甄别完成版：排除锁文件、_V2 副本、上午零填充小体积占位稿；取体积最大者。"""
    cands = []
    for f in os.listdir(daydir):
        if not f.endswith(".docx") or f.startswith("~$"):
            continue
        if "监理日报" not in f and "监理日志" not in f:
            continue
        if f.endswith("_V2.docx"):
            continue
        p = os.path.join(daydir, f)
        sz = os.path.getsize(p)
        if re.match(r"^2026年0\d月", f) and sz < 60000:
            continue  # 上午占位稿（月零填充 + 体积小）
        cands.append((sz, f, p))
    if not cands:
        return None
    cands.sort(reverse=True)
    return cands[0]


def problem_cell(path):
    """取“存在问题”栏：优先含“质量方面/安全方面”的单元格，退回最长者。"""
    doc = Document(path)
    cells, seen = [], set()
    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                txt = c.text.strip()
                if txt and txt not in seen:
                    seen.add(txt)
                    cells.append(txt)
    cands = [c for c in cells if "存在问题" in c]
    if not cands:
        return None
    hit = [c for c in cands if ("质量方面" in c or "安全方面" in c)]
    return max(hit or cands, key=len)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--month-dir", required=True)
    ap.add_argument("--start", type=int, default=1)
    ap.add_argument("--end", type=int, default=31)
    ap.add_argument("--out", default="_q_only.txt")
    a = ap.parse_args()

    days = []
    for d in os.listdir(a.month_dir):
        m = DAY_RE.match(d)
        if m and os.path.isdir(os.path.join(a.month_dir, d)):
            days.append((int(m.group(2)), d))
    days.sort()

    res, skipped = [], []
    for n, d in days:
        if not (a.start <= n <= a.end):
            continue
        pick = pick_finished(os.path.join(a.month_dir, d), n)
        if not pick:
            skipped.append(f"{d}（无完成版）")
            continue
        sz, fn, p = pick
        txt = problem_cell(p)
        if txt is None:
            skipped.append(f"{d}（未定位“存在问题”栏）")
            continue
        res.append(f"@@@@ {d} @@@@  源文件：{fn}\n{txt}")

    open(a.out, "w", encoding="utf-8").write("\n\n".join(res))
    print(f"已提取 {len(res)} 天 → {a.out}")
    if skipped:
        print("跳过：" + "；".join(skipped))


if __name__ == "__main__":
    main()
