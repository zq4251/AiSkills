# -*- coding: utf-8 -*-
"""gen_format_sig.py —— 黄金基底格式签名 v3 生成器（v2.0 · 2026-10-17）

v3 相比 v2 新增的断言面（对应格式漂移隐患 N3/N4）：
  1. col_widths      每表各列宽（tcW）——v2 不查，列宽漂移过去完全不可见
  2. tblPr_hash      表格属性（边框/底纹/样式）归一化哈希——v2 不查
  3. body_paragraphs 表外段落（文本 + 首 run 字体）——v2 生成了但检查器从未用
  4. 逐格 state      run / empty 显式标注，空续接格不再"缺字段"而是"本来就空"
  5. content_default_rpr 空单元格写入时的兜底字体（宋体 sz24，去粗），供渲染脚本对齐

用法：
  python -P gen_format_sig.py                      # 默认读黄金基底，写技能内 v3 签名
  python -P gen_format_sig.py --gold <docx> --out <json>
  python -P gen_format_sig.py --gold <docx> --stdout

退出码：0 成功 / 2 前置缺失 / 3 异常
"""
import argparse
import hashlib
import json
import os
import sys

from docx import Document
from docx.oxml.ns import qn

DEFAULT_GOLD = r"D:\项目\黄石二中\监理日志\黄金基底\黄石二中新校区监理日报_黄金基底.docx"
DEFAULT_OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                           "黄金基底签名_v3.json")
LABEL_ROWS = {6, 8, 10, 14, 16}


def _rpr_of(run):
    rpr = run._r.find(qn('w:rPr'))
    if rpr is None:
        return None
    rf = rpr.find(qn('w:rFonts'))
    return {
        "ascii": rf.get(qn('w:ascii')) if rf is not None else None,
        "eastAsia": rf.get(qn('w:eastAsia')) if rf is not None else None,
        "hAnsi": rf.get(qn('w:hAnsi')) if rf is not None else None,
        "sz": rpr.find(qn('w:sz')).get(qn('w:val')) if rpr.find(qn('w:sz')) is not None else None,
        "szCs": rpr.find(qn('w:szCs')).get(qn('w:val')) if rpr.find(qn('w:szCs')) is not None else None,
        "b": rpr.find(qn('w:b')) is not None,
        "bCs": rpr.find(qn('w:bCs')) is not None,
    }


def _tblpr_hash(tbl):
    """表格属性归一化哈希：剥离命名空间声明后序列化，同结构同哈希。"""
    from xml.etree import ElementTree as ET
    pr = tbl._tbl.tblPr
    if pr is None:
        return None
    xml = ET.tostring(pr, encoding="unicode")
    # 去掉所有 xmlns 声明，避免命名空间顺序差异造成假差异
    import re
    xml = re.sub(r'\s+xmlns(:\w+)?="[^"]*"', "", xml)
    return hashlib.sha1(xml.encode("utf-8")).hexdigest()


def build(gold_path):
    doc = Document(gold_path)
    sec = doc.sections[0]
    page = {
        "page_width": int(sec.page_width), "page_height": int(sec.page_height),
        "left_margin": int(sec.left_margin), "right_margin": int(sec.right_margin),
        "top_margin": int(sec.top_margin), "bottom_margin": int(sec.bottom_margin),
        "orientation": "PORTRAIT (0)" if sec.orientation == 0 else str(sec.orientation),
    }

    tables = []
    for ti, tbl in enumerate(doc.tables):
        rows = tbl.rows
        ncol = len(tbl.columns)   # 逻辑列数（与复查脚本 len(tb.columns) 同口径）
        col_widths = []
        for ci in range(len(tbl.columns)):
            try:
                col_widths.append(int(tbl.columns[ci].width) if tbl.columns[ci].width else None)
            except Exception:
                col_widths.append(None)
        rows_cells = []
        for row in rows:
            tcs = row._tr.findall(qn('w:tc'))
            cell_list = []
            for tc in tcs:
                pr = tc.find(qn('w:tcPr'))
                gs = pr.find(qn('w:gridSpan')) if pr is not None else None
                vm = pr.find(qn('w:vMerge')) if pr is not None else None
                span = int(gs.get(qn('w:val'))) if gs is not None else 1
                vmerge = vm.get(qn('w:val')) if (vm is not None and vm.get(qn('w:val'))) else \
                         ("continue" if vm is not None else None)
                # 取该 tc 内第一段第一个 run
                first_rpr = None
                state = "empty"
                for p in tc.findall(qn('w:p')):
                    for r in p.findall(qn('w:r')):
                        rpr = r.find(qn('w:rPr'))
                        if rpr is not None:
                            rf = rpr.find(qn('w:rFonts'))
                            first_rpr = {
                                "ascii": rf.get(qn('w:ascii')) if rf is not None else None,
                                "eastAsia": rf.get(qn('w:eastAsia')) if rf is not None else None,
                                "sz": rpr.find(qn('w:sz')).get(qn('w:val')) if rpr.find(qn('w:sz')) is not None else None,
                                "szCs": rpr.find(qn('w:szCs')).get(qn('w:val')) if rpr.find(qn('w:szCs')) is not None else None,
                                "b": rpr.find(qn('w:b')) is not None,
                                "bCs": rpr.find(qn('w:bCs')) is not None,
                            }
                            state = "run"
                        break
                    if first_rpr is not None:
                        break
                cell_list.append({"gridSpan": span, "vMerge": vmerge, "state": state,
                                  "run_fmt": first_rpr})
            rows_cells.append(cell_list)
        tables.append({"index": ti, "rows": len(rows), "cols": ncol,
                       "tblPr_hash": _tblpr_hash(tbl), "col_widths": col_widths,
                       "rows_cells": rows_cells})

    # 表外段落
    body = []
    body_el = doc.element.body
    for child in body_el.iterchildren():
        if child.tag == qn('w:p'):
            texts = [t.text or "" for t in child.iter(qn('w:t'))]
            txt = "".join(texts).strip()
            rpr = None
            for r in child.iter(qn('w:r')):
                rpr_el = r.find(qn('w:rPr'))
                if rpr_el is not None:
                    rf = rpr_el.find(qn('w:rFonts'))
                    rpr = {"ascii": rf.get(qn('w:ascii')) if rf is not None else None,
                           "eastAsia": rf.get(qn('w:eastAsia')) if rf is not None else None,
                           "sz": rpr_el.find(qn('w:sz')).get(qn('w:val')) if rpr_el.find(qn('w:sz')) is not None else None,
                           "b": rpr_el.find(qn('w:b')) is not None}
                break
            body.append({"text": txt, "rpr": rpr})

    # 标签行（表0）
    labels = {}
    if tables:
        t0 = doc.tables[0]
        for ri in sorted(LABEL_ROWS):
            if ri < len(t0.rows):
                labels[str(ri)] = t0.rows[ri].cells[0].text.strip()

    # 内容格兜底字体：R7 首段（小节标题，粗）去掉粗属性 → 正文默认
    default_rpr = None
    t0 = doc.tables[0]
    r7runs = t0.rows[7].cells[0].paragraphs[0].runs
    if r7runs:
        f = _rpr_of(r7runs[0])
        if f:
            default_rpr = {"ascii": f["ascii"], "eastAsia": f["eastAsia"], "hAnsi": f["hAnsi"],
                           "sz": f["sz"], "szCs": f["szCs"], "b": False, "bCs": False}

    return {
        "version": 3,
        "source_file": os.path.basename(gold_path),
        "page": page,
        "tables": tables,
        "body_paragraphs": body,
        "labels": labels,
        "content_default_rpr": default_rpr,
        "changelog": ["v3 2026-10-17: 增 col_widths/tblPr_hash/body_paragraphs/格 state/兜底字体；"
                      "v2 2026-09-04: 标题与记录人栏；v1 2026-08-28: 由 8/27 成品派生"],
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--gold", default=DEFAULT_GOLD)
    ap.add_argument("--out", default=DEFAULT_OUT)
    ap.add_argument("--stdout", action="store_true")
    args = ap.parse_args()

    if not os.path.isfile(args.gold):
        print(f"[前置缺失] 黄金基底不存在: {args.gold}", file=sys.stderr)
        return 2
    try:
        sig = build(args.gold)
    except Exception as e:
        print(f"[异常] {type(e).__name__}: {e}", file=sys.stderr)
        return 3

    if args.stdout:
        print(json.dumps(sig, ensure_ascii=False, indent=1))
        return 0
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(sig, f, ensure_ascii=False, indent=1)
    n_cells = sum(len(rc) for t in sig["tables"] for rc in t["rows_cells"])
    print(f"已写: {args.out}")
    print(f"签名 v3：表 {len(sig['tables'])} 个 / 逻辑格 {n_cells} / 表外段落 {len(sig['body_paragraphs'])}"
          f" / 兜底字体 {sig['content_default_rpr']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
