# -*- coding: utf-8 -*-
"""模板匹配器 v1（监理日报快车道组件，2026-09-03）

用途：把 D2.5"验收条目逐条与模板比对"的人工断点改为脚本预分类。
读 模板docx（29类工序+12类材料，动态解析、模板更新无需改本脚本）与 input.md
的「现场巡视与验收」「材料进场」条目，输出 命中/近似/未命中 三档分类 +
参考句式，Agent 只对 近似/未命中 做人工确认（规则0 铁律不变：未命中绝不自创句式）。

用法：
  python -P match_template.py <当日目录> [--模板 <模板docx>] [--json <输出.json>]
默认模板：<skill>/模板/黄石二中新校区监理日志模板.docx
默认输出：<当日目录>/.process/模板匹配.json

退出码：0 全部命中 / 1 存在近似或未命中（需人工确认，非错误）
"""
import sys, os, re, json, argparse
from difflib import SequenceMatcher
from docx import Document

GENERIC = {"验收", "现场", "施工", "今日", "开展", "对指", "定指", "进行", "核对", "符合"}
TITLE_RE = re.compile(r"^（[一二三四五六七八九十百]+）")
SECTION2_RE = re.compile(r"^二、材料进场验收")


def norm(s):
    return re.sub(r"[\s，。、；：（）()【】\[\]《》/\\\-—_％%]", "", s)


def bigrams(s):
    return {s[i:i + 2] for i in range(len(s) - 1)} if len(s) > 1 else {s}


def load_template(path):
    """返回 (工序条目列表, 材料条目列表)；条目={标题, 正文}。标题行（N）后正文段落直到下一个标题。"""
    doc = Document(path)
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    entries, cur = [], None
    section = 1
    for t in paras:
        if SECTION2_RE.match(t):
            if cur:
                entries.append(cur)
            section = 2
            cur = None
            continue
        if t.startswith(("一、", "三、", "说明：")) or t.startswith("黄石二中"):
            cur = None
            continue
        if TITLE_RE.match(t):
            if cur:
                entries.append(cur)
            cur = {"标题": t, "正文": "", "节": section}
        elif cur is not None:
            cur["正文"] = (cur["正文"] + "\n" + t).strip()
    if cur:
        entries.append(cur)
    gongxu = [e for e in entries if e["节"] == 1 and e["正文"]]
    cailiao = [e for e in entries if e["节"] == 2 and e["正文"]]
    return gongxu, cailiao


def parse_input(input_md):
    """提取 input.md 的 现场巡视与验收 / 材料进场 条目原文（- 行，跳过 {{图:}}）。"""
    sections, cur = {"验收": [], "材料": []}, None
    with open(input_md, "r", encoding="utf-8") as f:
        for line in f:
            s = line.strip()
            if s.startswith("### 现场巡视与验收"):
                cur = "验收"
                continue
            if s.startswith("### 材料进场"):
                cur = "材料"
                continue
            if s.startswith(("#", ">")) or not s:
                if s.startswith(("##", "###")):
                    cur = None
                continue
            if cur and (s.startswith("-") or s.startswith("•")):
                item = s.lstrip("-• ").strip()
                if item and not item.startswith("{{图"):
                    sections[cur].append(item)
    return sections


def score_entry(entry, title, body):
    """score = 0.45*正文相似 + 0.55*标题双字覆盖。正文相似取 序列比/双字Jaccard 较大者。"""
    e, t, b = norm(entry), norm(re.sub(r"^（[一二三四五六七八九十百]+）", "", title)), norm(body)
    if not e:
        return 0.0, 0.0, 0.0
    eb, tb, bb = bigrams(e), bigrams(t), bigrams(b)
    t_ov = len(tb & eb) / max(1, len(tb))
    # 重叠系数：短条目对长正文的包含度（Jaccard 分母受正文长度拖累，短验收条目会漏判）
    overlap = len(eb & bb) / max(1, min(len(eb), len(bb)))
    body_sim = max(SequenceMatcher(None, e, b).ratio(), overlap * 0.92)
    return 0.45 * body_sim + 0.55 * t_ov, body_sim, t_ov


def classify(entry, pool):
    """返回 (分类, 最佳条目, 分数, 前3候选)。命中≥0.50 / 近似≥0.28 / 其余未命中。"""
    ranked = []
    for e in pool:
        s, bs, to = score_entry(entry, e["标题"], e["正文"])
        ranked.append((s, bs, to, e))
    ranked.sort(key=lambda x: -x[0])
    top = ranked[0] if ranked else (0.0, 0.0, 0.0, None)
    s = top[0]
    if s >= 0.50:
        cat = "命中"
    elif s >= 0.28:
        cat = "近似"
    else:
        cat = "未命中"
    alts = [{"类目": e["标题"], "分数": round(x, 3)} for x, _, _, e in ranked[:3]]
    return cat, top[3], round(s, 3), alts


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("day_dir", help="当日目录（内含 input.md）")
    ap.add_argument("--input", help="显式 input.md 路径（默认 当日目录/input.md）")
    ap.add_argument("--模板", dest="tpl", help="模板 docx 路径")
    ap.add_argument("--json", dest="out", help="输出 JSON 路径")
    args = ap.parse_args()

    input_md = args.input or os.path.join(args.day_dir, "input.md")
    if not os.path.exists(input_md):
        print(f"未找到 {input_md}", file=sys.stderr)
        sys.exit(2)
    tpl = args.tpl or os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "模板",
                                   "黄石二中新校区监理日志模板.docx")
    tpl = os.path.abspath(tpl)
    if not os.path.exists(tpl):
        print(f"未找到模板: {tpl}", file=sys.stderr)
        sys.exit(2)

    gx, cl = load_template(tpl)
    sections = parse_input(input_md)

    results, n_hit, n_near, n_miss = [], 0, 0, 0
    for item in sections["验收"]:
        cat, best, s, alts = classify(item, gx)
        n_hit += cat == "命中"
        n_near += cat == "近似"
        n_miss += cat == "未命中"
        results.append({"板块": "现场巡视与验收", "原文": item, "分类": cat, "分数": s,
                        "最佳类目": best["标题"] if best else "",
                        "参考句式": best["正文"] if best else "", "候选": alts})
    for item in sections["材料"]:
        cat, best, s, alts = classify(item, cl)
        n_hit += cat == "命中"
        n_near += cat == "近似"
        n_miss += cat == "未命中"
        results.append({"板块": "材料进场", "原文": item, "分类": cat, "分数": s,
                        "最佳类目": best["标题"] if best else "",
                        "参考句式": best["正文"] if best else "", "候选": alts})

    summary = {
        "模板": tpl,
        "模板类目数": {"工序类": len(gx), "材料类": len(cl)},
        "统计": {"条目": len(results), "命中": n_hit, "近似": n_near, "未命中": n_miss},
        "条目": results,
    }
    js = json.dumps(summary, ensure_ascii=False, indent=2)
    out = args.out or os.path.join(args.day_dir, ".process", "模板匹配.json")
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    with open(out, "w", encoding="utf-8") as f:
        f.write(js)

    print(f"模板类目: 工序{len(gx)}类 + 材料{len(cl)}类 | 条目 {len(results)} 条: "
          f"命中{n_hit} 近似{n_near} 未命中{n_miss}")
    for r in results:
        mark = {"命中": "✓", "近似": "≈", "未命中": "✗"}[r["分类"]]
        print(f" {mark} [{r['分类']}{r['分数']:.2f}] {r['原文'][:42]}"
              + (f"  ← {r['最佳类目']}" if r["分类"] != "未命中" else ""))
    print(f"已写入: {out}")
    sys.exit(0 if n_near + n_miss == 0 else 1)


if __name__ == "__main__":
    main()
