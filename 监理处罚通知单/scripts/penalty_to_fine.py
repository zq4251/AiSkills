# -*- coding: utf-8 -*-
r"""
直接处罚类 → 处罚通知单草稿生成器（2026-10-30 张谦裁定）

来源：隐患图片映射插入/match_verify.py 输出的 _处罚转办.json
      （命中 keywords/penalty.txt：安全帽 / 安全带 / 多孔插板 → 不进隐患清单）

口径（用户裁定）：
  1. 这三类直接处罚，不再列为隐患整改；
  2. 处罚单只呈现「照片 + 文字描述」，不写整改要求列表（故删模板「要求：1~5」段）；
  3. 安全类不适用进度类专属段（删「本次处罚为过程节点考核处罚…」段）；
  4. 不追溯历史清单，仅对当日新归集图片生效。

母本：处罚通知单（模板）10.27.docx（现行新版式，内建 2×2 图片表）
      退化顺序 10.27 → 043（含图）→ 8.27（无图，仅文字）

输出：<当日目录>/处罚转办/处罚通知单（NNN·待核）（安全）M.D.docx
      · 不写入正式归档目录、不占用正式编号（文件名带「·待核」，不被编号扫描正则命中）
      · 金额一律按单价 ×1 起算并保留【需人工复核】；多孔插板条款/金额留【待填】

用法：
  python penalty_to_fine.py --penalty <_处罚转办.json> --date 2026-10-30 \
      [--out-dir DIR] [--template PATH] [--dry-run]
"""
import argparse
import json
import os
import re
import shutil
import sys
from datetime import datetime

from docx import Document
from docx.shared import Inches, Pt
from docx.oxml.ns import qn

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gen_fine import CLAUSES, amount_to_chinese, set_run_font  # noqa: E402

PENALTY_DIR = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\3、处罚单"
TEMPLATE_CANDIDATES = [
    "处罚通知单（模板）10.27.docx",
    "处罚通知单（043）（安全）10.9_.docx",
    "处罚通知单（模板）8.27.docx",
]

# 族 → 事由用语 / 事实用语（保持与既有成品同一措辞风格）
FAMILY_TEXT = {
    "安全帽": ("作业人员未正确佩戴安全帽", "作业人员未佩戴安全帽"),
    "安全带": ("高处作业人员未系安全带", "高处作业人员未系安全带"),
    "多孔插板": ("违规使用多孔插板", "违规使用多孔插板"),
    "未归类": ("现场存在违反安全规定的行为", "存在违反安全规定的行为"),
}
FAMILY_ORDER = ["安全帽", "安全带", "多孔插板", "未归类"]

# 楼栋 → 正文规范全称（真源 = 隐患图片映射插入/scripts/bldg_normalize.py 的 LEGAL_ENUM）
# 清单块名是短式（5# / 8-1），处罚单正文须用合法枚举全称。
BLDG_FULL = {
    "3#": "3#教学楼",
    "5#": "5#综合楼",
    "11#": "11#配电房",
    "6#": "6#及9#楼地下室",
    "9#": "6#及9#楼地下室",
    "6#、9#": "6#及9#楼地下室",
    "室外工程": "室外工程",
    "室外": "室外工程",
    "运动场": "室外工程",
}


def full_bldg(b):
    """清单块名 → 处罚单正文规范全称（无法映射则原样返回，不臆造）。"""
    b = (b or "").strip()
    if not b:
        return ""
    if b in BLDG_FULL:
        return BLDG_FULL[b]
    m = re.match(r"^8-(\d)#?$", b)
    if m:
        return f"8-{m.group(1)}#宿舍楼"
    if "楼" in b or "工程" in b:
        return b
    return b


def scan_next_number():
    """扫描正式归档目录，返回下一个编号整数（草稿不写入该目录，故不会真占号）。"""
    max_no = 0
    if os.path.isdir(PENALTY_DIR):
        for fn in os.listdir(PENALTY_DIR):
            m = re.match(r"处罚通知单（(\d{3})）", fn)
            if m:
                max_no = max(max_no, int(m.group(1)))
    return max_no + 1


def pick_template(explicit=None):
    if explicit:
        return explicit if os.path.isfile(explicit) else None
    for fn in TEMPLATE_CANDIDATES:
        p = os.path.join(PENALTY_DIR, fn)
        if os.path.isfile(p):
            return p
    return None


def rewrite_para(p, text):
    """整段重写：保留首个 run 的字体格式与段落缩进（pPr 不动）。"""
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r.text = ""
    else:
        nr = p.add_run(text)
        set_run_font(nr, name="宋体", size=12)


def drop_para(p):
    el = p._p
    el.getparent().remove(el)


def fill_cover_footer(cell_paras, date_cn):
    """落款日期：【待填】年【待填】月【待填】日 → 实际日期。"""
    for p in cell_paras:
        t = p.text
        if "【待填】年" in t and "月" in t:
            y, m, d = date_cn.replace("年", "|").replace("月", "|").replace("日", "").split("|")
            rewrite_para(p, f"{y}年{m}月{d}日")


def build_summary(fam, bldgs):
    verb = FAMILY_TEXT.get(fam, FAMILY_TEXT["未归类"])[0]
    b = "、".join(full_bldg(x) for x in bldgs) if bldgs else "施工现场"
    return f"{b}{verb}"


def build_facts(fam, items, date_cn):
    verb = FAMILY_TEXT.get(fam, FAMILY_TEXT["未归类"])[1]
    parts = []
    for i, it in enumerate(items, 1):
        d = (it.get("desc") or "").strip()
        # 描述已含族关键词时直接引用，否则补族用语（均取自文件名文本，禁读图）
        core = d if any(w in d for w in it.get("hits") or []) else f"{d}（{verb}）"
        # 楼栋短式 → 正文规范全称（5# → 5#综合楼）
        core = re.sub(r"^(\d{1,2}#|8-\d#?)", lambda m: full_bldg(m.group(1)), core)
        parts.append(f"{core}（图{i}）")
    return (f"监理单位于{date_cn}现场检查发现：" + "；".join(parts)
            + "，具体部位见下页照片。")


def fill_body_table(cell, fam, items, date_cn, clause, amount):
    """主表（1×1）内段落按特征整段替换/删除。"""
    paras = list(cell.paragraphs)
    for p in paras:
        t = p.text.strip()
        if t.startswith("事由："):
            rewrite_para(p, "事由：" + build_summary(fam, [i["bldg"] for i in items if i.get("bldg")]))
        elif "现场检查发现" in t or "按类型写事实段" in t:
            rewrite_para(p, build_facts(fam, items, date_cn))
        elif t.startswith("上述行为违反了"):
            if clause.get("num"):
                rewrite_para(
                    p,
                    "上述行为违反了《黄石二中新校区建设项目-施工管理违约处罚实施细则》"
                    f"质量安全管理 第{clause['num']}条“{clause['text']}”之规定。")
            else:
                rewrite_para(
                    p,
                    "上述行为违反了《黄石二中新校区建设项目-施工管理违约处罚实施细则》"
                    "质量安全管理 第【待填】条“【待填：条款原文】”之规定。")
        elif t.startswith("现依据"):
            if amount:
                cn = amount_to_chinese(amount)
                # amount_to_chinese 末位已带「元」，只需补「整」；带角分时不补
                cn_full = f"{cn}整" if cn.endswith("元") else cn
                body = (f"对你项目部处以罚款人民币{cn_full}（￥{amount:.2f}）【需人工复核】。")
            else:
                body = "对你项目部处以罚款人民币【待填】元整（￥【待填】.00）【需人工复核】。"
            rewrite_para(
                p,
                "现依据《建设工程施工合同》及《黄石二中新校区建设项目施工管理综合实施细则》"
                f"有关规定，{body}")
    # 删除：整改要求列表（用户裁定：只展示照片+文字描述，不再列隐患整改）
    for p in list(cell.paragraphs):
        t = p.text.strip()
        if t == "要求：" or re.match(r"^\d、\s*【待填】", t):
            drop_para(p)
    # 删除：进度类专属段（安全类不适用）
    for p in list(cell.paragraphs):
        if "本次处罚为过程节点考核处罚" in p.text:
            drop_para(p)
    fill_cover_footer(list(cell.paragraphs), date_cn)


def fill_pic_table(doc, fam, items):
    """图片表：按图数重建行，每格「图N：楼栋＋部位＋现象」+ 图片。"""
    if len(doc.tables) < 2:
        return 0, "模板无图片表，跳过嵌图"
    t = doc.tables[1]
    n = len(items)
    need_rows = (n + 1) // 2
    # 补行：克隆末行（保留边框与列宽）
    while len(t.rows) < need_rows:
        t._tbl.append(shutil_deepcopy_tr(t))
    # 删行
    while len(t.rows) > need_rows and len(t.rows) > 1:
        tr = t.rows[-1]._tr
        tr.getparent().remove(tr)

    added = 0
    idx = 0
    for ri in range(len(t.rows)):
        for ci in range(len(t.columns)):
            cell = t.cell(ri, ci)
            paras = cell.paragraphs
            if idx >= n:
                for p in paras:
                    rewrite_para(p, "")
                continue
            it = items[idx]
            cap = (f"图{idx + 1}：{full_bldg(it.get('bldg'))}{it.get('floor') or ''}"
                   f"{FAMILY_TEXT.get(fam, FAMILY_TEXT['未归类'])[1]}")
            # 首段放图注，次段放图片（沿用母本结构）
            if len(paras) >= 2:
                rewrite_para(paras[0], cap)
                pic_par = paras[1]
                for r in list(pic_par.runs):
                    r._element.getparent().remove(r._element)
            else:
                rewrite_para(paras[0], cap)
                pic_par = cell.add_paragraph()
            path = it.get("path")
            if path and os.path.isfile(path):
                try:
                    pic_par.add_run().add_picture(path, width=Inches(2.7))
                    added += 1
                except Exception as e:  # 图片损坏/格式不支持
                    print(f"  ⚠ 嵌图失败 {os.path.basename(path)}: {e}", file=sys.stderr)
            else:
                print(f"  ⚠ 图片不存在，留空位: {path}", file=sys.stderr)
            idx += 1
    return added, None


def shutil_deepcopy_tr(table):
    from copy import deepcopy
    return deepcopy(table.rows[-1]._tr)


def verify_doc(path, no, expect_pics):
    doc = Document(path)
    errs, warns = [], []
    txt = "\n".join(p.text for p in doc.paragraphs)
    if f"HSEZ-FKTZ[{no}]号" not in txt:
        errs.append("编号缺失或错误")
    cell = doc.tables[0].cell(0, 0)
    if "【需人工复核】" not in cell.text:
        errs.append("【需人工复核】标记缺失")
    for kw in ("要求：", "本次处罚为过程节点考核处罚"):
        if kw in cell.text:
            errs.append(f"应删除的段落仍在：{kw}")
    if "【待填" in cell.text:
        left = re.findall(r"【待填[^】]*】", cell.text)
        warns.append(f"草稿占位待人填 {len(left)} 处：{sorted(set(left))[:3]}")
    blip = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
    imgs = sum(len(c._element.findall(".//" + blip))
               for t in doc.tables for row in t.rows for c in row.cells)
    if imgs != expect_pics:
        errs.append(f"图片数 {imgs} ≠ 应嵌 {expect_pics}")
    return errs, warns


def main():
    ap = argparse.ArgumentParser(description="直接处罚类 → 处罚通知单草稿")
    ap.add_argument("--penalty", required=True, help="_处罚转办.json 路径")
    ap.add_argument("--date", required=True, help="签发/检查日期 YYYY-MM-DD（同清单日期）")
    ap.add_argument("--out-dir", default=None, help="输出目录（默认 <转办json所在日期目录>/处罚转办）")
    ap.add_argument("--template", default=None, help="母本路径（默认 10.27 → 043 → 8.27）")
    ap.add_argument("--dry-run", action="store_true", help="只打印不落盘")
    args = ap.parse_args()

    with open(args.penalty, "r", encoding="utf-8") as f:
        data = json.load(f)
    items = data.get("items") or []
    if not items:
        print("[penalty] 无直接处罚项，不生成处罚单")
        return 0

    d = datetime.strptime(args.date, "%Y-%m-%d")
    date_cn = f"{d.year}年{d.month:02d}月{d.day:02d}日"
    date_md = f"{d.month}.{d.day}"

    tpl = pick_template(args.template)
    if not tpl:
        print("✗ 未找到可用母本（10.27 / 043 / 8.27 均不可用）", file=sys.stderr)
        return 1

    out_dir = args.out_dir or os.path.join(
        os.path.dirname(os.path.abspath(args.penalty)), "处罚转办")
    if not args.dry_run:
        os.makedirs(out_dir, exist_ok=True)

    # 按族分组（同类合并为一张单，附该族全部照片；沿用 043 并单先例）
    groups = {}
    for it in items:
        groups.setdefault(it.get("family") or "未归类", []).append(it)

    next_no = scan_next_number()
    print(f"母本: {os.path.basename(tpl)}")
    print(f"日期: {date_cn}   转办项: {len(items)} 张 / {len(groups)} 族")
    print(f"起始编号（正式目录 max+1）: {next_no:03d}（草稿不占号）")
    print("-" * 64)

    made = []
    for fam in FAMILY_ORDER:
        if fam not in groups:
            continue
        g = groups[fam]
        no = f"{next_no:03d}"
        next_no += 1
        first = g[0]
        clause = {}
        amount = None
        if not first.get("manual_clause_required") and first.get("suggest_clause"):
            cnum = str(first["suggest_clause"])
            clause = {"num": cnum, "text": CLAUSES.get(cnum, "")}
            amount = float(first.get("suggest_amount") or 0) or None

        bldgs = sorted({i["bldg"] for i in g if i.get("bldg")})
        print(f"[{fam}] {len(g)} 张 → 编号 {no} | 楼栋 {'、'.join(bldgs) or '未识别'}")
        print(f"  事由: {build_summary(fam, bldgs)}")
        print(f"  事实: {build_facts(fam, g, date_cn)}")
        if clause.get("num"):
            unit = (first.get("amount_basis") or "").split("/")[-1] or "项"
            print(f"  条款: 第{clause['num']}条 {clause['text']} | 金额 {amount:.2f} 元"
                  f"（按 1 {unit} 起算，实计需核定）")
        else:
            print("  条款: 【待填】细则无直接对应条款，需总监援引")

        if args.dry_run:
            made.append((fam, no, None))
            continue

        out_name = f"处罚通知单（{no}·待核）（安全）{date_md}.docx"
        out_path = os.path.join(out_dir, out_name)
        if os.path.exists(out_path):
            print(f"  ✗ 目标已存在，跳过: {out_name}", file=sys.stderr)
            continue
        shutil.copyfile(tpl, out_path)
        doc = Document(out_path)

        # 编号
        for p in doc.paragraphs:
            if "HSEZ-FKTZ[" in p.text:
                rewrite_para(p, re.sub(r"HSEZ-FKTZ\[.*?\]号", f"HSEZ-FKTZ[{no}]号", p.text))
                for r in p.runs:
                    set_run_font(r, name="仿宋_GB2312", size=10.5)
                break
        # 主表
        fill_body_table(doc.tables[0].cell(0, 0), fam, g, date_cn, clause, amount)
        # 图片表
        added, note = fill_pic_table(doc, fam, g)
        doc.save(out_path)

        errs, warns = verify_doc(out_path, no, added)
        print(f"  产物: {out_name}（嵌图 {added} 张）")
        if note:
            print(f"  ⚠ {note}")
        for e in errs:
            print(f"  ✗ {e}")
        for w in warns:
            print(f"  ⚠ {w}")
        if not errs:
            print("  ✓ 结构校验通过（编号/复核标记/删段/图片数）")
        made.append((fam, no, out_path))

    print("-" * 64)
    if args.dry_run:
        print("（dry-run，未落盘）")
    else:
        print(f"已生成 {len([m for m in made if m[2]])} 份草稿 → {out_dir}")
        print("⚠ 草稿不占正式编号、不入归档目录。核定条款与金额后，按 "
              "处罚通知单（NNN）（安全）M.D.docx 规范改名并移入 3、处罚单\\")
    return 0


if __name__ == "__main__":
    sys.exit(main())
