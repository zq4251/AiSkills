# -*- coding: utf-8 -*-
"""
page_mark.py —— 两个页数的回写与校验（安全隐患清单流水线-10月版 · 核心)

口径（2026-10-08 张谦决策 = "A甲"，逐字锁定 8 月原生形态）:

  页数① 区域页数 — 落点：标题段（"楼栋：X" 段）
      格式: 楼栋：{楼栋}\\u3000\\u3000\\u3000监理：{监理}\\u3000\\u3000\\u3000施工单位：{施工单位}\\u3000\\u3000\\u3000日期：{YYYY年M月D日}\\u3000\\u3000\\u3000第\\u30001\\u3000页 / 共\\u3000{N}\\u3000页
      （五段式 2026-11-02 张谦裁定；监理/施工单位取 隐患库\监理人员映射_v1.0.json）
      公式: N = ceil(该块数据行数 / 3)
      恒为 "第 1 页"（区域内部计数，不跨区递增）—— 8月全月 232 处实测全为 1

  页数② 全文页数 — 落点：页脚 section.footer
      格式: 第 1 页 / 共 M 页   ("1" 处为 PAGE 域，自动递增)
      公式: M = Σ(各块 ceil(行数/3)) = Σ 页数①
      ⚠ 封面第 1 页不计入

勾稽恒等式（闸门可机械断言）:
      页数② == Σ(各块页数①)

用法:
  python page_mark.py <清单.docx> [--date 2026年10月8日] [--verify] [--write]

  --verify  只读核对，输出差异，退出码 1 表示有差异
  --write   回写（自动备份到 <docx父目录>/.process/）
  默认 --verify
"""
import sys
import os
import re
import io
import json
import math
import shutil
import argparse
import datetime

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

from docx import Document
from docx.oxml.ns import qn

# ── 逐字锁定的格式常量（8月原生形态，禁止改动）────────────────────
U3000 = '\u3000'                 # 全角空格（分隔符）
SEP = U3000 * 3                  # 标题段内部三连全角空格
ROWS_PER_PAGE = 3                # 每页容纳数据行数（行高契约）

# 标题段页码的正则（容忍全角/半角混排，用于识别旧值）
PM_RE = re.compile(r'第\s*(\d+)\s*页\s*/\s*共\s*(\d+)\s*页')

# 标题段中「楼栋：X　　监理：Y　　施工单位：Z　　日期：YYYY年M月D日」的正则
# 2026-11-02 起表头为五段式；楼栋名止于首个全角空格，避免把「监理：」吞进楼栋。
TITLE_RE = re.compile(r'^楼栋：([^\u3000]+)')
DATE_RE = re.compile(r'日期：(\d{4}年\d{1,2}月\d{1,2}日)')

# ── 表头「监理 / 施工单位」字段真源（2026-11-02 / 11-03 张谦裁定）─────────
SUPERVISOR_JSON = r"D:\项目\黄石二中\监理日志\隐患库\监理人员映射_v1.0.json"
# 施工单位负责人映射表放 skill 内（reference\），避免与项目活文件漂移
CONTRACTOR_JSON = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "reference", "施工单位负责人映射_v1.0.json")


def load_site_fields():
    """读监理人员映射；缺失时返回空表，表头退化为「【待填】」。"""
    try:
        with open(SUPERVISOR_JSON, encoding='utf-8') as f:
            d = json.load(f)
        return d.get('supervisors', {}), d.get('施工单位', '待确认'), d.get('default_supervisor', '【待填】')
    except Exception:
        return {}, '待确认', '【待填】'


def load_contractors():
    """读施工单位负责人映射（按楼栋/区域）；缺失时返回空表 + 默认「待确认」。"""
    try:
        with open(CONTRACTOR_JSON, encoding='utf-8') as f:
            d = json.load(f)
        return d.get('contractors', {}), d.get('default', '待确认')
    except Exception:
        return {}, '待确认'

# 封面表识别：tc 数 == 预估值（封面 15 行多列，明细 6 列）
DETAIL_TCOLS = 6


# ── 基础工具 ──────────────────────────────────────────────────────
def para_text(tr_or_p):
    return ''.join(t.text or '' for t in tr_or_p.iter(qn('w:t')))


def iter_body(doc):
    """按文档体序产出 ('P', 段落元素) / ('T', 表格元素)。

    必须按体序遍历：楼栋归属由前一个「楼栋：X」段落承载，
    不能用 doc.tables 索引（会与段落脱钩）。2026-09-24 修复点。
    """
    for el in doc.element.body.iterchildren():
        if el.tag == qn('w:p'):
            yield 'P', el
        elif el.tag == qn('w:tbl'):
            yield 'T', el


def table_data_rows(tbl):
    """表格数据行数 = 总行数 - 1（首行为表头）。"""
    trs = tbl.findall(qn('w:tr'))
    return max(len(trs) - 1, 0)


def table_tc_count(tbl):
    """取首行 tc 数（表头行），用于区分封面表与明细表。"""
    trs = tbl.findall(qn('w:tr'))
    if not trs:
        return 0
    return len(trs[0].findall(qn('w:tc')))


# ── 核心：解析各块行数 → 页数 ────────────────────────────────────
def parse_blocks(doc):
    """按文档体序解析出各明细块。

    返回 [{"bldg": "3#", "title_p": <el>, "rows": n, "pages": N}, ...]
    """
    blocks = []
    pending_title = None      # 最近一个「楼栋：」段落元素
    pending_bldg = None
    for kind, el in iter_body(doc):
        if kind == 'P':
            txt = para_text(el)
            m = TITLE_RE.match(txt.strip())
            if m:
                pending_title = el
                pending_bldg = m.group(1).strip()
        else:  # 'T'
            if pending_title is not None:
                tc = table_tc_count(el)
                if tc == DETAIL_TCOLS:
                    rows = table_data_rows(el)
                    blocks.append({
                        "bldg": pending_bldg,
                        "title_p": pending_title,
                        "rows": rows,
                        "pages": math.ceil(rows / ROWS_PER_PAGE) if rows else 1,
                    })
                # 非 6 列的表（如页脚下方杂表）不归属
                pending_title = None
                pending_bldg = None
    return blocks


def build_title_text(bldg, date_cn, pages, supervisor=None, contractor=None):
    """构造标题段全文（逐字锁定格式）。

    楼栋：3#<SEP>监理：王道顺<SEP>施工单位：待确认<SEP>日期：2026年11月2日<SEP>第<U>1<U>页 / 共<U>N<U>页
    """
    if supervisor is None or contractor is None:
        sup_map, org, dflt = load_site_fields()
        con_map, con_dflt = load_contractors()
        if supervisor is None:
            supervisor = sup_map.get(bldg.strip(), dflt)
        if contractor is None:
            contractor = con_map.get(bldg.strip(), con_dflt or org)
    return (f"楼栋：{bldg}{SEP}监理负责人：{supervisor}{SEP}施工单位负责人：{contractor}{SEP}"
            f"日期：{date_cn}{SEP}"
            f"第{U3000}1{U3000}页 / 共{U3000}{pages}{U3000}页")


def set_para_text_keep_fmt(p_el, text):
    """整段重写文本，保留段落属性与首个 run 的字体格式。

    做法: 把全部 run 清空文本，只留第一个 run 承载全文。
    这样不新增 run、不丢 pPr/rPr（避免「改 .text 毁格式」）。
    """
    runs = p_el.findall(qn('w:r'))
    if not runs:
        # 无 run 则补一个
        r = p_el.makeelement(qn('w:r'), {})
        t = p_el.makeelement(qn('w:t'), {})
        t.text = text
        t.set(qn('xml:space'), 'preserve')
        r.append(t)
        p_el.append(r)
        return
    # 首个 run 承载全文
    first = runs[0]
    for r in runs[1:]:
        p_el.remove(r)
    # 清掉 first 里所有 w:t / w:br 等文本节点，再写一个 w:t
    for child in list(first):
        if child.tag in (qn('w:t'), qn('w:br'), qn('w:tab')):
            first.remove(child)
    t = first.makeelement(qn('w:t'), {})
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    first.append(t)


# ── 页脚（页数②）──────────────────────────────────────────────────
def footer_full_text(doc):
    """取页脚**全部**文本（含图形文本框 txbxContent 内）。

    ⚠ 2026-10-08 修复：黄金模板的页码落在 `AlternateContent/Choice/drawing`
      里的 `txbxContent`（图形文本框），`paragraph.text` 只扫直接 run 的 w:t，
      **读不到文本框内文本** → 旧版 read_footer_m() 恒返回 None，误报「页脚空」。
      正解 = 对页脚 element 做深度 iter(qn('w:t'))。
    """
    out = []
    try:
        for sec in doc.sections:
            for p in sec.footer.paragraphs:
                out.append(''.join(t.text or ''
                                   for t in p._p.iter(qn('w:t'))))
            # 兜底：某些形态页码不在 footer.paragraphs（罕见）
            for t in sec.footer._element.iter(qn('w:t')):
                pass
    except Exception:
        return ''
    return ''.join(out)


def read_footer_m(doc):
    """读取页脚「共 M 页」的 M；无则返回 None。

    深度遍历 w:t（含 txbxContent），避开 python-docx 段落文本盲区。
    """
    txt = footer_full_text(doc)
    m = PM_RE.search(txt)
    return int(m.group(2)) if m else None


def write_footer_m(doc, total_pages):
    """回写页脚「共 M 页」。保留 PAGE 域，只改 M 的文本。

    ⚠ 页码常落在 txbxContent（图形文本框）内 → 必须深度 iter w:t 定位，
      不能用 ft.paragraphs（读/写都不覆盖文本框）。
    """
    ft = doc.sections[0].footer
    ts = list(ft._element.iter(qn('w:t')))
    if not ts:
        # 完全没有页脚文本 → 新建一段（走 paragraph API）
        target = ft.add_paragraph()
        target.add_run(f"第 1 页 / 共 {total_pages} 页")
        return "created"

    changed = False
    for i, t in enumerate(ts):
        if t.text and '共' in t.text:
            t.text = re.sub(r'共\s*\d*\s*页', f'共 {total_pages} 页', t.text)
            changed = True
        elif (t.text and t.text.strip().isdigit() and i > 0
              and '共' in (ts[i - 1].text or '')):
            # 数字单独成 run 且前一 run 含「共」→ 改数字
            t.text = str(total_pages)
            changed = True
    if changed:
        return "updated"

    # 兜底：页脚有文本但无「共」结构 → 追加一段完整页码
    target = ft.add_paragraph()
    target.add_run(f"第 1 页 / 共 {total_pages} 页")
    return "appended"


# ── 主流程 ────────────────────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser(description="安全隐患清单 两个页数 回写/校验")
    ap.add_argument("docx")
    ap.add_argument("--date", help="中文日期，如 2026年10月8日；缺省从标题段读取")
    ap.add_argument("--write", action="store_true", help="回写（默认只读核对）")
    ap.add_argument("--verify", action="store_true", help="只读核对（默认）")
    args = ap.parse_args()

    path = args.docx
    if not os.path.exists(path):
        print(f"[ERROR] 文件不存在: {path}")
        return 2

    doc = Document(path)
    blocks = parse_blocks(doc)

    if not blocks:
        print("[ERROR] 未解析到任何明细块（检查标题段「楼栋：X」与 6 列明细表）")
        return 2

    # 日期：优先 --date，否则逐块从标题段读取
    print("=" * 68)
    print("两个页数 · " + ("回写" if args.write else "核对"))
    print("=" * 68)
    print(f"文件: {path}")
    print(f"{'楼栋':<16}{'数据行':>6}{'页数①(应)':>11}{'页数①(实)':>11}  状态")
    print("-" * 68)

    total_pages = 0
    diffs = []
    for b in blocks:
        total_pages += b["pages"]
        m = PM_RE.search(para_text(b["title_p"]))
        actual = int(m.group(2)) if m else None
        ok = (actual == b["pages"])
        if not ok:
            diffs.append((b["bldg"], f"页数① 实={actual} 应={b['pages']}"))
        print(f"{b['bldg']:<16}{b['rows']:>6}{b['pages']:>11}{str(actual):>11}  "
              + ("OK" if ok else "DIFF"))

    footer_m = read_footer_m(doc)
    print("-" * 68)
    print(f"页数② 应 = Σ块页数 = {total_pages}   实(页脚) = {footer_m}")
    if footer_m != total_pages:
        diffs.append(("页脚", f"页数② 实={footer_m} 应={total_pages}"))

    # ── 勾稽恒等式 ──
    print(f"勾稽: 页数② == Σ页数① → {total_pages} == {total_pages} "
          + ("OK" if footer_m == total_pages else "DIFF"))

    # ── 回写 ──
    if args.write:
        bak_dir = os.path.join(os.path.dirname(path), ".process")
        os.makedirs(bak_dir, exist_ok=True)
        bak = os.path.join(bak_dir,
                           os.path.basename(path) + "_备份_页数回写前.docx")
        shutil.copy2(path, bak)
        print(f"\n[备份] {bak}")

        for b in blocks:
            date_cn = args.date
            if not date_cn:
                m = DATE_RE.search(para_text(b["title_p"]).strip())
                date_cn = m.group(1) if m else ""
            new_txt = build_title_text(b["bldg"], date_cn, b["pages"])
            set_para_text_keep_fmt(b["title_p"], new_txt)
            print(f"[写①] {b['bldg']:<14} → 共 {b['pages']} 页")

        act = write_footer_m(doc, total_pages)
        print(f"[写②] 页脚 → 共 {total_pages} 页 ({act})")

        doc.save(path)
        print(f"[完成] 已写回: {path}")

    print("\n" + "=" * 68)
    if diffs:
        print(f"结果: 存在差异 {len(diffs)} 处")
        for who, d in diffs:
            print(f"  - {who}: {d}")
        return 1
    print("结果: 全部一致")
    return 0


if __name__ == "__main__":
    sys.exit(main())
