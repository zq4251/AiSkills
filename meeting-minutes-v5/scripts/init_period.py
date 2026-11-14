# -*- coding: utf-8 -*-
"""新一期初始化：探测基准结构 + 生成内容源骨架

遵守 SKILL.md 不变量第 0 条：**只输出结构索引，不打印任何正文**。
正文一律不进入上下文，避免跨期措辞迁移。

用法：
  python init_period.py --period 037 --date 2026-11-17
  python init_period.py --period 037 --date 2026-11-17 --base "D:\\...\\纪要036-20261110.docx" --out-dir "D:\\...\\_work"
不指定 --base 时自动取归档目录最新一期。
"""
import argparse, glob, os, re, shutil, sys
from docx import Document
from docx.oxml.ns import qn

ARCHIVE = r"D:\项目\黄石二中\15.【十五】例会纪要、第一次工地会议纪要、专题会议纪要\1、例会纪要、第一次工地会议纪要"
SKILL = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def latest_base():
    fs = glob.glob(os.path.join(ARCHIVE, "黄石二中工程例会纪要*.docx"))
    fs = [f for f in fs if "备份" not in f and "模板" not in f and "~$" not in f]
    if not fs:
        sys.exit(f"归档目录未找到往期纪要：{ARCHIVE}")
    return max(fs, key=os.path.getmtime)


def classify(t):
    if not t:
        return "blank"
    if t.startswith("施工总承包单位"):
        return "unit.施工"
    if t.startswith("监理单位"):
        return "unit.监理"
    if t.startswith("跟审单位"):
        return "unit.跟审"
    if t.startswith("代建单位"):
        return "unit.代建"
    if re.match(r'^\d、(设计进度|下周计划|需协调事项)：', t):
        return "dsub"
    if re.match(r'^[一二三四五]、', t):
        return "h1"
    if re.match(r'^\d、', t):
        return "h2"
    if re.match(r'^（\d+）', t) or re.match(r'^\d+[.、]', t):
        return "num"
    if t.endswith("提出以下要求：") or t.endswith("要求："):
        return "nsub"
    if "盖章" in t or "签字" in t or re.match(r'^\d{4}年\d{1,2}月', t):
        return "sign"
    return "plain"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--period", required=True, help="期号，如 037")
    ap.add_argument("--date", required=True, help="会议日期，如 2026-11-17")
    ap.add_argument("--base", default="")
    ap.add_argument("--out-dir", default="")
    a = ap.parse_args()

    base = a.base or latest_base()
    out_dir = a.out_dir or os.getcwd()
    print(f"基准：{os.path.basename(base)}")
    print(f"期号：{a.period}　日期：{a.date}\n")

    d = Document(base)
    ps = d.tables[0].rows[7].cells[0].paragraphs
    # 只取类型与格式属性，不取正文
    kinds, attrs = [], []
    for p in ps:
        pPr = p._p.pPr
        num = pPr is not None and pPr.find(qn('w:numPr')) is not None
        ind = pPr.find(qn('w:ind')) if pPr is not None else None
        kinds.append(classify(p.text.strip()))
        attrs.append((num, ind is not None))
    print(f"总段 {len(ps)}　|　含 numPr 段 {sum(1 for n, _ in attrs if n)}")

    first = {}
    for i, k in enumerate(kinds):
        first.setdefault(k, i)
    print("\n=== 原型索引（首个出现位置）===")
    order = ["unit.施工", "unit.监理", "unit.跟审", "unit.代建",
             "h1", "h2", "dsub", "num", "plain", "nsub", "sign", "blank"]
    for k in order:
        if k in first:
            print(f"  {k:12s} {first[k]:3d}")
    n_num = sum(1 for k in kinds if k == "num")
    print(f"\n编号段总数：{n_num}")

    # 生成内容源骨架
    tpl = os.path.join(SKILL, "assets", "content_template.py")
    if not os.path.exists(tpl):
        sys.exit(f"缺少模板：{tpl}")
    s = open(tpl, encoding="utf-8").read()
    y, m, dd = a.date.split("-")
    cn_date = f"{int(y)}年{int(m)}月{int(dd)}日"
    s = s.replace('DOC_NO = "XXX"', f'DOC_NO = "{a.period}"')
    s = s.replace("2026年X月X日", cn_date)
    out = os.path.join(out_dir, f"content_{a.period}.py")
    if os.path.exists(out):
        print(f"\n内容源已存在，未覆盖：{out}")
    else:
        open(out, "w", encoding="utf-8").write(s)
        print(f"\n已生成内容源骨架：{out}")

    print("\n=== 下一步 ===")
    print(f"1. 填写 content_{a.period}.py（15 条结构已预置，逐条必须标注本期出处）")
    print(f'2. python scripts/gen_minutes.py --content "{out}" --out "_work/纪要{a.period}.docx" '
          f'--sign-img <签到表.jpg> --photo-img <照片.jpg>')
    print(f'3. python scripts/verify_minutes.py --target "_work/纪要{a.period}.docx" --counts "X=A+B+C"')
    print(f'4. python scripts/verify_trace.py --target "_work/纪要{a.period}.docx" --baseline "{base}"')
    print(f'5. python scripts/check_pdf.py --target "_work/纪要{a.period}.docx"')
    print("\n⚠ 若基准段落索引与本表不符，需更新 gen_minutes.py 的 PROTO 常量。")


if __name__ == "__main__":
    main()
