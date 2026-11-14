# -*- coding: utf-8 -*-
"""溯源提示工具（**辅助，不是判据**）

设计取舍（2026-11-11 实测后收敛）：
  1. 只比对「要求类」条目（含 须/应/不得/严禁/必须），数据类条目不查——
     材料累计量与上期句式天然一致，属合法重合，查了只会淹没真信号。
  2. 砍掉「关键词在本期素材中是否存在」的正向检测。实测误报率极高：
     「8-2#宿舍楼」被切出「2#宿舍楼」、长句被切成「其中围挡防护」等伪术语。
     中文无分词边界，此法不可用。
  3. 阈值默认 20 字。命中不等于错误——跨期延续的同一管理要求是合理的，
     真正要拦的是「无本期素材支撑的具体事项」。

用法：
  python verify_trace.py --target 纪要036.docx --baseline 纪要035.docx [--minlen 20]
退出码恒为 0（提示性工具，不阻断流程）
"""
import argparse, difflib, re, sys
from docx import Document

SKIP = re.compile(r'^（\d+）')
REQ = ('须', '应', '不得', '严禁', '必须')
# 通用管理要求，跨期沿用属正常，不报
BOILER = ['须按计划完成并及时报验', '经现场巡查', '本周累计排查', '按类型统计', '整改完成情况',
          '主体验收', '举牌验收及隐蔽工程照片收集', '材料进场复试报告及检验报告须提前安排']


def load(path):
    d = Document(path)
    return [p.text.strip() for p in d.tables[0].rows[7].cells[0].paragraphs if p.text.strip()]


def is_data(text):
    return len(re.findall(r'\d+(?:\.\d+)?', text)) >= 3


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--target", required=True)
    ap.add_argument("--baseline", required=True)
    ap.add_argument("--minlen", type=int, default=20)
    a = ap.parse_args()

    cur, base = load(a.target), load(a.baseline)
    hits = []
    for line in cur:
        if not SKIP.match(line):
            continue
        body = re.sub(r'^[^：]{2,12}：', '', SKIP.sub("", line))
        if not any(k in body for k in REQ) or is_data(body):
            continue
        best, seg = 0, ""
        for bp in base:
            m = difflib.SequenceMatcher(None, body, bp).find_longest_match(0, len(body), 0, len(bp))
            if m.size > best:
                best, seg = m.size, body[m.a:m.a + m.size]
        if best >= a.minlen and not any(b in seg for b in BOILER):
            hits.append((best, seg, body[:34]))

    print(f"=== 跨期重合提示（要求类条目，阈值 {a.minlen} 字）===")
    if not hits:
        print("  无提示项")
    else:
        for size, seg, head in sorted(hits, reverse=True):
            print(f"  · {size}字   「{seg}」")
            print(f"      本条：{head}…")
        print(f"\n  共 {len(hits)} 条。请逐条自问：这是本期录音/周报里确实提出的要求，")
        print("  还是从上一期顺手搬来的？前者保留，后者删除。")
    print("\n（本工具仅提示，不判定；跨期延续的同一管理要求属正常）")
    sys.exit(0)


if __name__ == "__main__":
    main()
