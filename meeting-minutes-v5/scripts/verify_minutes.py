# -*- coding: utf-8 -*-
"""九项硬约束核验。退出码 0=通过 / 1=存在异常

用法：python verify_minutes.py --target "纪要036.docx" [--baseline 035.docx] [--counts "135=28+29+17+33+28"]
"""
import argparse, re, sys, zipfile
from docx import Document
from docx.oxml.ns import qn

BLACKLIST = [(r'(?<![0-9\-－])1#', '1#'), (r'(?<![0-9\-－])2#', '2#'),
             (r'(?<![0-9\-－])4#', '4#'), (r'(?<![0-9\-－])7#', '7#'),
             (r'(?<![0-9\-－])10#', '10#'), (r'看台', '看台'),
             (r'南大门', '南大门'), (r'南门', '南门'), (r'门卫室', '门卫室'),
             (r'科技楼', '科技楼'), (r'实验楼', '实验楼'), (r'第二食堂', '第二食堂')]

BANNED = ['那个', '然后', '就是说', '反正', '其实', '基本上', '我觉得', '我认为',
          '是不是可以', '要不', '干脆', '尽快', '马上', '抓紧', '这两天', '回头',
          '弄一下', '搞一下', '看一下', '处理下', '胡搞', '太差', '不像话',
          '好几个', '差不多', '大概', '咱们']

VAGUE_PERSON = ['有关方面', '相关人员', '有些单位', '有的人']


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--target", required=True)
    ap.add_argument("--baseline")
    ap.add_argument("--counts", default="")
    a = ap.parse_args()

    d = Document(a.target)
    paras = d.tables[0].rows[7].cells[0].paragraphs
    texts = [p.text.strip() for p in paras]
    full = "\n".join(texts)
    fail = []

    npr = sum(1 for p in paras if p._p.pPr is not None and p._p.pPr.find(qn('w:numPr')) is not None)
    print(f"[1] numPr 残留：{npr}")
    if npr: fail.append("numPr残留")

    cur, prev, bad = 0, False, []
    for t in texts:
        m = re.match(r'^（(\d+)）', t)
        if m:
            cur = int(m.group(1)) if not prev else cur + 1
            if int(m.group(1)) != cur:
                bad.append((cur, t[:26]))
            prev = True
        elif t:
            prev = False
    print(f"[2] 编号连续性异常：{len(bad)}")
    for b in bad[:5]: print("     ", b)
    if bad: fail.append("编号跳号")

    hits = [(n, i, t[:36]) for pat, n in BLACKLIST for i, t in enumerate(texts) if re.search(pat, t)]
    print(f"[3] 黑名单命中：{len(hits)}")
    for h in hits[:8]: print("     ", h)
    if hits: fail.append("黑名单")

    b1 = [w for w in BANNED if w in full]
    b2 = [w for w in VAGUE_PERSON if w in full]
    print(f"[4] 禁用词：{b1 + b2}")
    if b1 or b2: fail.append("禁用词")

    cnt_ok, cnt_bad = 0, []
    for expr in [x for x in a.counts.split(",") if x.strip()]:
        lhs, rhs = expr.split("=")
        s = sum(int(n) for n in rhs.split("+"))
        if int(lhs) == s: cnt_ok += 1
        else: cnt_bad.append((expr, s))
    print(f"[5] 数量自洽：通过 {cnt_ok}，不符 {cnt_bad if cnt_bad else 0}")
    if cnt_bad: fail.append("数量不符")

    n_num = sum(1 for t in texts if re.match(r'^（\d+）', t))
    n_blank = sum(1 for t in texts if not t)
    hd = d.tables[0].rows[0].cells[1].text.strip()
    no = [p.text for p in d.paragraphs if "JL0265-" in p.text]
    print(f"[6] 结构：总段 {len(texts)} / 编号段 {n_num} / 空段 {n_blank}")
    print(f"[7] 表头日期：{hd}　编号：{no[0].strip()[-3:] if no else '缺失'}")
    if n_blank > 2: fail.append("空段过多")

    z = zipfile.ZipFile(a.target)
    if "word/numbering.xml" in z.namelist():
        print("[8] numbering.xml 仍在包内（静态编号下不影响渲染，可保留）")
    ft = [n for n in z.namelist() if "footer" in n]
    has_page = any(b"PAGE" in z.read(n) for n in ft)
    print(f"[9] 页脚文件 {len(ft)} 个 / 含 PAGE 域：{has_page}")
    if not has_page: fail.append("缺页码")

    if a.baseline:
        bd = Document(a.baseline)
        bps = bd.tables[0].rows[7].cells[0].paragraphs
        print(f"[附] 基准段落 {len(bps)} / 本文件段落 {len(texts)}")

    print("\n=== 结论：", "全部通过" if not fail else f"存在异常 → {fail}", "===")
    sys.exit(0 if not fail else 1)


if __name__ == "__main__":
    main()
