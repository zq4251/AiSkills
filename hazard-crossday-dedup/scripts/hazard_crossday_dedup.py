#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
安全隐患巡查整改销项清单 · 跨日闭环去重（封面适配版）
========================================
问题：昨日(如08.02)已整改闭环(有"整改后照片")的隐患行，会被原样复制到今日(08.03)台账，
      人工需逐行比对后删除。本脚本自动完成该去重。

删除判定（用户定义逻辑）：
  1) 确认昨日该行已闭环  -> 依据：昨日"整改后照片"列(col5)含图片
  2) 删除今日文件中与之相同的行
  3) 删除空白行
  保留：前期遗留未关闭 + 今日闭环(昨日无图今日有图) + 今日新增 + 今日新增并闭环

匹配主键：归一化"隐患内容"(去除"完成时限"后的问题文本) 为主；"序号"作交叉校验。
输出：备份原文件为 *_bak.docx，覆盖写入清理后今日文件；生成跨日清理报告。

封面适配（2026-08-11）：
  - 清单第1页为封面「安全巡查日报表」（表0），正文楼栋表从表1起。
  - 定位改为「楼栋：X」标题段落 + 表格顺序挂载（对齐统计 skill 的 get_blocks 模式），
    彻底摆脱 BUILDINGS 索引假设；无封面旧文档自动兼容（is_coversheet 探测）。
  - 楼栋匹配按楼栋名（跨日同名楼栋比对），不再按位置顺序，避免中间缺栋错位。

用法：
  python hazard_crossday_dedup.py --yesterday 昨日.docx --today 今日.docx [--dry-run]
"""
import argparse, re, shutil, os, math, hashlib
from docx import Document

AFTER_COL = 5          # 整改后照片 列索引
CONTENT_COL = 2        # 隐患内容 列索引
SEQ_COL = 0            # 序号 列索引
BEFORE_COL = 3         # 隐患图片 列索引（2026-11-12 新增：图证主判用）

_NS_BLIP = '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
_NS_EMBED = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'

def img_count(cell):
    return len(cell._tc.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}inline'))

def img_md5s(cell, doc):
    """取单元格内图片字节 md5 集合（字节级哈希，不解析画面，遵 §0 C-23 禁读图）。"""
    out = set()
    if doc is None or cell is None:
        return out
    for bl in cell._tc.findall('.//' + _NS_BLIP):
        rid = bl.get(_NS_EMBED)
        if rid and rid in doc.part.rels:
            try:
                out.add(hashlib.md5(doc.part.rels[rid].target_part.blob).hexdigest())
            except Exception:
                pass
    return out

def norm_content(text):
    t = text.strip()
    t = re.sub(r'完成时限[:：][^\n]*', '', t)   # 去掉完成时限，避免时限差异导致误判
    t = re.sub(r'\s+', '', t)
    return t

def is_coversheet(table):
    """封面表特征：首行含 项目名称/巡查日期/当日隐患 字样（封面「安全巡查日报表」）。"""
    if not table.rows:
        return False
    first = "".join(c.text.strip() for c in table.rows[0].cells)
    return ('项目名称' in first) or ('巡查日期' in first) or ('当日隐患' in first)

def get_blocks(doc):
    """返回 [(楼栋名, table)]，按文档顺序。表0 为封面时跳过（从表1挂载）。"""
    blocks = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if '安全隐患巡查整改销项清单' in t or t.startswith('楼栋'):
            m = re.search(r'楼栋[:：]\s*([^\u3000 ]+)', t)
            if m:
                blocks.append({'b': m.group(1).strip(), 't': None})
    start_idx = 1 if (doc.tables and is_coversheet(doc.tables[0])) else 0
    bi = 0
    for table in doc.tables[start_idx:]:
        while bi < len(blocks) and blocks[bi]['t'] is not None:
            bi += 1
        if bi < len(blocks):
            blocks[bi]['t'] = table
        else:
            blocks.append({'b': '?', 't': table})
    return [(b['b'], b['t']) for b in blocks if b['t'] is not None]

def parse_table_rows(table, skip_header=True, doc=None):
    """单张楼栋表的行解析（表头跳过）。doc 传入时额外计算 col3 图片 md5 集合。"""
    rows = []
    for idx, r in enumerate(table.rows):
        cells = r.cells
        if len(cells) < 6:
            continue
        if skip_header and idx == 0:
            continue
        seq = cells[SEQ_COL].text.strip()
        loc = cells[1].text.strip()
        content = cells[CONTENT_COL].text.strip()
        after = img_count(cells[AFTER_COL])
        all_text = "".join(c.text.strip() for c in cells)
        all_img = sum(img_count(c) for c in cells)
        blank = (all_text == "" and all_img == 0)
        rows.append({"seq": seq, "loc": loc, "content": content,
                     "after": after, "sig": norm_content(content), "blank": blank,
                     "md5_3": img_md5s(cells[BEFORE_COL], doc),
                     "row": r})
    return rows

def set_cell_text(cell, text):
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)
    para = cell.paragraphs[0]
    for run in list(para.runs):
        run._element.getparent().remove(run._element)
    para.add_run(str(text))

def remove_row(row):
    el = row._element
    el.getparent().remove(el)

# 每横页容纳数据行数（来自排版 skill 固定行高：表头0.7 + 3×5.2cm ≈ 17.6cm < 19.83cm 可用高）
ROWS_PER_PAGE = 3

def get_total_pages(para):
    """读取标题段落当前 '共 M 页' 中的 M（int），无则返回 None。"""
    if para is None:
        return None
    full = "".join(r.text for r in para.runs)
    m = re.search(r'共\s*(\d+)\s*页', full)
    return int(m.group(1)) if m else None

def set_total_pages(para, new_M):
    """run 级改写 '共 M 页' 的数字，保留其余 run 与字体格式（如 9.5pt）。"""
    full = "".join(r.text for r in para.runs)
    m = re.search(r'共\s*(\d+)\s*页', full)
    if not m:
        return False
    pos = 0
    for r in para.runs:
        seg = r.text
        s, e = pos, pos + len(seg)
        if s <= m.start(1) < e:
            r.text = seg[:m.start(1) - s] + str(new_M) + seg[m.end(1) - s:]
            return True
        pos = e
    return False

def find_title_para(doc, bname):
    """以精确前缀 '楼栋：{bname}' 匹配标题段落，规避 '3号楼'⊂'8-3号楼' 子串陷阱。"""
    key = "楼栋：" + bname
    for p in doc.paragraphs:
        if key in (p.text or ""):
            return p
    return None

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--yesterday", required=True)
    ap.add_argument("--today", required=True)
    ap.add_argument("--dry-run", action="store_true", help="只输出待删清单，不修改文件")
    ap.add_argument("--process-dir", default=None, help="过程目录（备份/报告），默认 <today父目录>/.process")
    ap.add_argument("--ledger", default=None, help="历史闭合台账 json（方案B：closure_ledger.py 生成）。提供后，"
                                                    "今日行若在前面任一日已闭合，即使昨日清单无此行也删除，防多日闭合隐患滑回")
    args = ap.parse_args()

    # ---- 方案B：加载历史闭合台账（全额跨日去重：不只比昨日，还比全部历史闭合） ----
    ledger_sigs_by_bldg = {}
    if args.ledger and os.path.exists(args.ledger):
        import json as _json
        with open(args.ledger, encoding='utf-8') as _f:
            _led = _json.load(_f)
        for _b, _items in (_led.get('by_building') or {}).items():
            ledger_sigs_by_bldg[_b] = {it['sig'] for it in _items}
        print("[dedup] 已加载历史闭合台账 %d 个楼栋，%d 条闭合签名"
              % (len(ledger_sigs_by_bldg), sum(len(v) for v in ledger_sigs_by_bldg.values())))
    elif args.ledger:
        print("[dedup] ⚠ --ledger 指定但文件不存在: %s（退回仅按昨日去重）" % args.ledger)


    # 过程目录：与「安全隐患自动填表」skill 约定一致，备份与报告均落 .process/
    process_dir = args.process_dir or os.path.join(os.path.dirname(os.path.abspath(args.today)), ".process")
    os.makedirs(process_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(args.today))[0]

    doc2 = Document(args.yesterday)
    doc3 = Document(args.today)
    blocks2 = get_blocks(doc2)
    blocks3 = get_blocks(doc3)
    t2_by = {b: parse_table_rows(t, doc=doc2) for b, t in blocks2}
    t3_by = {b: parse_table_rows(t, doc=doc3) for b, t in blocks3}

    report_lines = []
    total_del = total_blank = 0
    total_keep_open = total_closed_today = total_new = total_new_closed = 0
    mismatches = []
    manual_review = []   # 2026-11-12：无图证而无法自动定案的待人工项

    if len(blocks2) != len(blocks3):
        report_lines.append("⚠ 两日楼栋数不一致：昨日%d / 今日%d（按楼栋名匹配，缺失楼栋跳过）"
                            % (len(blocks2), len(blocks3)))

    for bname, tbl3 in blocks3:
        rows2 = t2_by.get(bname, [])   # 昨日同名楼栋行；昨日无此楼栋 -> 全部视为今日新增
        rows3 = t3_by[bname]
        closed2 = {}   # sig -> seq(昨日)
        all2 = {}
        closed2_md5 = set()   # 昨日已闭环行的 col3 图证
        open2_md5 = set()     # 昨日未闭环行的 col3 图证
        for r in rows2:
            if r["blank"]:
                continue
            if r["after"] > 0:
                closed2[r["sig"]] = r["seq"]
                closed2_md5 |= r["md5_3"]
            else:
                open2_md5 |= r["md5_3"]
            all2[r["sig"]] = r["seq"]

        report_lines.append("\n=== %s ===" % bname)
        to_delete_idx = []
        for ri, r in enumerate(rows3):
            if r["blank"]:
                to_delete_idx.append(ri)
                total_blank += 1
                report_lines.append("  [删·空白行] seq=%s" % r["seq"])
                continue
            m3 = r.get("md5_3") or set()
            # ── 主判（2026-11-12 新增）：以 col3 图片字节 md5 作为隐患身份标识。
            #    同一张照片 = 同一条隐患的延续；今日新拍 = 今日新增，即使文字与昨日重复。
            #    字节哈希不解析画面，符合 §0 C-23 禁读图。
            if m3:
                if m3 & closed2_md5:
                    to_delete_idx.append(ri)
                    total_del += 1
                    report_lines.append("  [删·昨日已闭环(图证同一)] seq=%s | %s"
                                        % (r["seq"], r["content"][:22]))
                    continue
                if m3 & open2_md5:
                    if r["after"] > 0:
                        total_closed_today += 1
                        report_lines.append("  [留·今日闭环(图证同一)] seq=%s | %s" % (r["seq"], r["loc"]))
                    else:
                        total_keep_open += 1
                        report_lines.append("  [留·前期遗留未关闭(图证同一)] seq=%s | %s" % (r["seq"], r["loc"]))
                    continue
                # 图证与昨日无交集 → 今日新增（哪怕文字与昨日完全一致）
                if r["after"] > 0:
                    total_new_closed += 1
                    report_lines.append("  [留·今日新增并闭环(新图证)] seq=%s | %s" % (r["seq"], r["loc"]))
                else:
                    total_new += 1
                    dup = "·文字与昨日重复" if r["sig"] in all2 else ""
                    report_lines.append("  [留·今日新增(新图证%s)] seq=%s | %s" % (dup, r["seq"], r["loc"]))
                continue
            # ── 兜底：今日行 col3 无图 → 无法用图证定案，一律保留并报人工（宁可漏删，不可错删）
            if ledger_sigs_by_bldg and r["sig"] in ledger_sigs_by_bldg.get(bname, set()):
                total_new += 1
                manual_review.append((bname, r["seq"], r["content"][:30], "历史闭合台账命中但今日无 col3 图证"))
                report_lines.append("  [留·待人工·历史台账命中无图证] seq=%s | %s" % (r["seq"], r["content"][:22]))
                continue
            if r["sig"] in all2:
                if r["sig"] in closed2:
                    total_new += 1
                    manual_review.append((bname, r["seq"], r["content"][:30], "文字命中昨日已闭环但今日无 col3 图证"))
                    report_lines.append("  [留·待人工·文字命中昨日已闭环无图证] seq=%s | %s" % (r["seq"], r["content"][:22]))
                elif r["after"] > 0:
                    total_closed_today += 1
                    report_lines.append("  [留·今日闭环] seq=%s | %s" % (r["seq"], r["loc"]))
                else:
                    total_keep_open += 1
                    report_lines.append("  [留·前期遗留未关闭] seq=%s | %s" % (r["seq"], r["loc"]))
            else:
                if r["after"] > 0:
                    total_new_closed += 1
                    report_lines.append("  [留·今日新增并闭环] seq=%s | %s" % (r["seq"], r["loc"]))
                else:
                    total_new += 1
                    report_lines.append("  [留·今日新增] seq=%s | %s" % (r["seq"], r["loc"]))

        # 页数标记修正：共M页 = ceil(剩余数据行/3)
        remaining = len(rows3) - len(to_delete_idx)
        new_M = max(1, math.ceil(remaining / ROWS_PER_PAGE))
        title_para = find_title_para(doc3, bname)
        old_M = get_total_pages(title_para) if title_para else None
        if old_M is None:
            report_lines.append("  [页数整改] ⚠ 未找到/无法解析页码标记，跳过（剩余数据行=%d，应共%d页）" % (remaining, new_M))
        elif old_M != new_M:
            report_lines.append("  [页数整改] 共%d页 -> 共%d页" % (old_M, new_M))
        else:
            report_lines.append("  [页数整改] 共%d页（不变）" % old_M)

        # 逆序删除，保持索引有效
        for ri in sorted(to_delete_idx, reverse=True):
            remove_row(rows3[ri]["row"])

        # 重排序号 1..N（重新读取已删除元素的表格）
        data_rows = tbl3.rows[1:]   # 跳过表头
        for new_seq, dr in enumerate(data_rows, start=1):
            set_cell_text(dr.cells[SEQ_COL], new_seq)

        # 回写页码标记（仅正式执行，dry-run 不改文件）
        if not args.dry_run and title_para is not None and old_M is not None and old_M != new_M:
            set_total_pages(title_para, new_M)

    summary = (
        "\n汇总：待删(昨日已闭环·图证同一)=%d | 空白行=%d | 前期遗留未关闭=%d | 今日闭环=%d | "
        "今日新增=%d | 今日新增并闭环=%d | 待人工(无图证)=%d"
        % (total_del, total_blank, total_keep_open, total_closed_today, total_new, total_new_closed,
           len(manual_review))
    )
    report_lines.append(summary)
    if manual_review:
        report_lines.append("\n【待人工确认】以下行今日无 col3 图证，已按「宁可漏删，不可错删」保留：")
        for b, s, c, why in manual_review:
            report_lines.append("  %s seq=%s | %s | %s" % (b, s, c, why))
    report_text = "\n".join(report_lines)

    if args.dry_run:
        print("[DRY-RUN] 不修改文件\n" + report_text)
        return

    # 备份 + 覆盖（备份进 .process/）
    bak = os.path.join(process_dir, base + "_备份.docx")
    if not os.path.exists(bak):
        shutil.copy2(args.today, bak)
        report_lines.insert(0, "已备份原文件 -> %s" % bak)
    else:
        report_lines.insert(0, "备份已存在(跳过) -> %s" % bak)
    doc3.save(args.today)
    report_lines.insert(0, "已写入清理后文件 -> %s" % args.today)

    # 二次复核：重开保存文件，校验每栋 共M页 == ceil(数据行/3)
    try:
        doc_check = Document(args.today)
        report_lines.append("\n=== 二次复核（页数标记）===")
        for bname2, tbl_check in get_blocks(doc_check):
            tp = find_title_para(doc_check, bname2)
            if tp is None:
                report_lines.append("  ⚠ %s：未找到标题段落" % bname2)
                continue
            m_now = get_total_pages(tp)
            n_rows = len(tbl_check.rows) - 1
            exp = max(1, math.ceil(n_rows / ROWS_PER_PAGE))
            report_lines.append("  %s：标记共%s页 / 应共%d页 %s" % (
                bname2,
                "未标记" if m_now is None else m_now,
                exp,
                "✓" if m_now == exp else "⚠不一致"))
    except Exception as e:
        report_lines.append("  ⚠ 二次复核异常：%s" % e)

    # 写报告（进 .process/）
    rep_path = os.path.join(process_dir, base + "_跨日清理报告.txt")
    with open(rep_path, "w", encoding="utf-8") as f:
        f.write("\n".join(report_lines))
    print("\n".join(report_lines))
    print("\n报告已存 -> %s" % rep_path)

    # 阶段标记（2026-08-15 阶段护栏）：正式执行后写 dedup_done，供统计/封面/汇报前置检查
    try:
        import sys as _sys
        _sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                                         "..", "隐患图片映射插入", "scripts"))
        import state as ST
        ST.write_state(args.today, phase="dedup", verdict="PASS",
                       extra={"dedup_report": os.path.basename(rep_path)})
        print("[hazard_crossday_dedup] 阶段标记已写 dedup_done →", ST.state_path(args.today))
    except Exception as e:
        print("[hazard_crossday_dedup] 写阶段标记失败（不影响去重结果）:", e)

if __name__ == "__main__":
    main()
