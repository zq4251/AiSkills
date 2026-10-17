# -*- coding: utf-8 -*-
"""隐患知识库补全 - 单脚本主程序
读 docx → Step0 检查知识库 → Step1 备份 → Step2 读取 → Step3 三级匹配 → 写 col4 → 覆盖保存 → 两行输出 + sidecar JSON

用法:
  match_fill.py <docx路径> [--kb 知识库CSV] [--dry-run]
"""
import argparse
import csv
import json
import os
import re
import shutil
import sys
import datetime

from docx import Document
from docx.oxml.ns import qn

# 知识库默认路径（写死在 Skill 内，可用 --kb 覆盖）
DEFAULT_KB = (os.environ.get("HAZARD_KB")
              or r"D:\项目\黄石二中\监理日志\隐患库\隐患知识库_v3.0.csv")


# ---------- Step 0: 前置检查 ----------
def step0_check_kb(path):
    if not os.path.exists(path):
        print("未找到知识库文件，请先运行'生成隐患库'模式。")
        sys.exit(1)


# ---------- 知识库加载 ----------
def load_kb(path):
    """读 CSV（utf-8-sig 防 BOM），关键词 split(',') 去空白，过滤 <2 字；按序号升序返回。"""
    kb = []
    with open(path, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            try:
                seq = int(row["序号"])
            except (KeyError, ValueError):
                seq = len(kb) + 1
            kws = [k.strip() for k in row["触发关键词"].split(",") if k.strip() and len(k.strip()) >= 2]
            kb.append({
                "row": seq,
                "cat": row.get("隐患大类", "").strip(),
                "kws": kws,
                "measure": row.get("标准整改措施", "").strip(),
            })
    kb.sort(key=lambda x: x["row"])
    return kb


# ---------- Step 3: 三级匹配（与 validate_kb.py 已验证逻辑一致） ----------
def body_of(text):
    """剥离「套话尾巴」，只留隐患本体（D1 修复，2026-10-17）。

    生产文本结构（fill_content 生成）：
        `问题：{楼栋}{楼层}{隐原本体}，存在{风险模板}。完成时限：{基准日+2}前`
    其中「，存在…风险」是模板句，而知识库把「高处坠落」「机械伤害」等**风险词**
    也登记成了关键词（如 #54 应急预案行、#398 气瓶行）。若拿全文匹配，
    匹配命中的是**风险句**而不是**隐患本体** —— 实测后果：
    「未系挂安全带，存在高处坠落重大风险」被判到「编制应急救援预案」。

    规则（保守，只动生成件）：
    - 仅当文本以「问题：」开头（= 程序生成件）才剥离；**人工手写的行原样返回**；
    - 截断于第一个「，存在」或「。完成时限」；
    - 幂等：已是本体则原样返回。
    """
    t = (text or '').strip()
    if not t.startswith('问题：'):
        return t
    t = t[len('问题：'):]
    t = re.split(r'[，,]\s*存在', t)[0]
    t = re.split(r'。\s*完成时限', t)[0]
    return t.strip()


def match(content, kb):
    """按指令优先级：1级全等短句(>=4字) > 2级双词AND(间隔<=15字) > 3级单词(>=2字)。
    返回 (命中的kb行, 命中级别) 或 None；多行命中取行号最小。

    2026-10-17（D1）：匹配前先 `body_of()` 剥离套话尾巴 —— 只在本体上匹配。"""
    if not content:
        return None
    content = body_of(content)
    if not content:
        return None
    # 3级先行预检：是否有 >=2 字词命中，无则直接 None
    hit3 = None
    for row in kb:
        for kw in row["kws"]:
            if kw in content:
                hit3 = (row, 3)
                break
        if hit3:
            break
    if not hit3:
        return None
    # 1级：完整短语（>=4字关键词整串包含）
    for row in kb:
        for kw in row["kws"]:
            if len(kw) >= 4 and kw in content:
                return (row, 1)
    # 2级：同行至少两个词命中，且最小最大位置差 <= 15 字
    for row in kb:
        hits = [kw for kw in row["kws"] if kw in content]
        if len(hits) >= 2:
            idxs = sorted(content.find(h) for h in hits)
            if idxs[-1] - idxs[0] <= 15:
                return (row, 2)
    return hit3


# ---------- 图片判定 / 单元格写入（复用自动填表 fill.py 模式） ----------
def cell_has_image(cell):
    return len(cell._tc.findall(".//" + qn("w:drawing"))) > 0


def _ensure_songti_rPr(run):
    """兜底：设置宋体 12pt（rFonts eastAsia/ascii/hAnsi + sz=24 半磅）。"""
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = rPr.makeelement(qn("w:rFonts"), {})
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), "宋体")
    rFonts.set(qn("w:ascii"), "宋体")
    rFonts.set(qn("w:hAnsi"), "宋体")
    sz = rPr.find(qn("w:sz"))
    if sz is None:
        sz = rPr.makeelement(qn("w:sz"), {})
        rPr.append(sz)
    sz.set(qn("w:val"), "24")


def set_cell_text(cell, text, style_run=None):
    """清空单元格文本并写入新文本，跳过含图片的段落；优先复制同列样式 run 的 rPr，否则兜底宋体12pt。"""
    # 收集样式：优先复制传入的 style_run rPr
    template_rPr = None
    if style_run is not None and style_run._r.rPr is not None:
        template_rPr = style_run._r.rPr
    # 清空多余段落（跳过含 w:drawing 的段落，保护图片）
    paras = cell.paragraphs
    for p in paras[1:]:
        if p._p.findall(".//" + qn("w:drawing")):
            continue
        p._p.getparent().remove(p._p)
    first = paras[0]
    # 清空首段 run（跳过含图片的 run）
    for r in list(first.runs):
        if r._r.findall(".//" + qn("w:drawing")):
            continue
        r._r.getparent().remove(r._r)
    run = first.add_run(text)
    if template_rPr is not None:
        # 复制样式（deepcopy 后覆盖该 run 的 rPr）
        from copy import deepcopy
        run._r.get_or_add_rPr().append(deepcopy(template_rPr))
    _ensure_songti_rPr(run)


def cell_text(cell):
    return "".join(p.text for p in cell.paragraphs).strip()


# ---------- Step 1: 备份 ----------
def step1_backup(src):
    base = os.path.splitext(os.path.basename(src))[0]
    date_str = datetime.date.today().strftime("%Y%m%d")
    backup = os.path.join(os.path.dirname(src), f"{base}_backup_{date_str}.docx")
    try:
        shutil.copy2(src, backup)
    except Exception as e:
        print(f"备份失败，已终止（{e}）")
        sys.exit(1)
    return backup


# ---------- Step 2: 读取 ----------
def step2_read(src):
    try:
        return Document(src)
    except Exception:
        print("文件无法读取，请确认文件未被占用且路径正确。")
        sys.exit(1)


def has_data_row(doc):
    """是否存在至少一条数据行（非表头、非空行）。"""
    for t in doc.tables:
        if len(t.rows) > 1:
            return True
    return False


# ---------- 主填充逻辑 ----------
def fill_doc(doc, kb):
    """逐表逐行匹配，写 col4。返回 (matched, unmatched, total)。"""
    matched = []
    unmatched = []
    total = 0
    for ti, t in enumerate(doc.tables):
        # 表头行（跳过 row0）；表格 <6 列则跳过并备注
        if len(t.columns) < 6:
            continue
        style_run = None
        # 尝试从同表某行 col4 取样式参考
        for r in t.rows[1:]:
            if len(r.cells) >= 5 and cell_text(r.cells[4]):
                for run in r.cells[4].paragraphs[0].runs:
                    style_run = run
                    break
            if style_run:
                break
        for ri, row in enumerate(t.rows[1:], start=1):
            cells = row.cells
            if len(cells) < 6:
                continue
            content = cell_text(cells[2])
            if not content:
                continue
            total += 1
            seq = cell_text(cells[0])
            loc = cell_text(cells[1])
            m = match(content, kb)
            if m:
                kb_row, level = m
                measure = kb_row["measure"]
                set_cell_text(cells[4], measure, style_run)
                matched.append({
                    "table": ti, "row": ri, "building": loc, "seq": seq,
                    "category": kb_row["cat"], "kb_row": kb_row["row"],
                    "content": content[:80], "measure": measure[:80], "level": level,
                })
            else:
                placeholder = "[新库待审] 请确认是否入库"
                set_cell_text(cells[4], placeholder, style_run)
                unmatched.append({
                    "table": ti, "row": ri, "building": loc, "seq": seq,
                    "content": content[:80], "suggest_kw": suggest_keyword(content),
                })
    return matched, unmatched, total


def suggest_keyword(content):
    """未命中时从内容中截取一段可作为回流关键词的短语（取前 4-6 字，供人工补库）。"""
    # 去掉常见前缀
    import re
    c = re.sub(r"^问题[：:]", "", content)
    c = re.sub(r"完成时限.*$", "", c)
    c = re.sub(r"\s+", "", c)
    if not c:
        return ""
    # 取最长含"楼/层/号"之前的核心名词片段作为候选
    return c[:6]


# ---------- 保存（覆盖写原文件） ----------
def save(src, doc):
    try:
        doc.save(src)
    except PermissionError:
        print("文件被占用，请关闭 Word/WPS 后重试。")
        sys.exit(1)
    except Exception as e:
        print(f"保存失败（{e}）")
        sys.exit(1)


# ---------- 输出 ----------
def emit(src, backup, matched, unmatched, total, dry_run=False):
    base = os.path.splitext(os.path.basename(src))[0]
    print(f"补全完成。备份文件：{backup if backup else '(dry-run 未备份)'}")
    print(f"未匹配条目数：{len(unmatched)} 条（已标记为\"待确认\"）")
    # sidecar JSON（不打印）
    side = {
        "src": os.path.abspath(src),
        "backup": backup,
        "run_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "dry_run": dry_run,
        "matched": matched,
        "unmatched": unmatched,
        "stats": {"total_rows": total, "matched": len(matched), "unmatched": len(unmatched)},
    }
    side_path = os.path.join(os.path.dirname(src), f"{base}_补全结果.json")
    try:
        with open(side_path, "w", encoding="utf-8") as f:
            json.dump(side, f, ensure_ascii=False, indent=1)
    except Exception:
        pass  # sidecar 失败不影响主流程


# ---------- main ----------
def main():
    ap = argparse.ArgumentParser(description="隐患知识库补全")
    ap.add_argument("docx", help="隐患清单 docx 路径（必填）")
    ap.add_argument("--kb", default=DEFAULT_KB, help=f"知识库 CSV（默认: {DEFAULT_KB}）")
    ap.add_argument("--dry-run", action="store_true", help="试运行：只匹配输出，不备份不写入")
    args = ap.parse_args()

    src = args.docx
    # 约束4：路径必填（argparse 已保证非空）
    if not os.path.exists(src):
        print("文件无法读取，请确认文件未被占用且路径正确。")
        sys.exit(1)

    # Step 0
    step0_check_kb(args.kb)

    # Step 2 读取（先于备份，确认文件可读）
    doc = step2_read(src)

    # 表格无数据行
    if not has_data_row(doc):
        print("该文件表格无数据，无需补全。")
        sys.exit(0)

    # Step 1 备份（铁律：写前必备份；dry-run 不备份）
    backup = None
    if not args.dry_run:
        backup = step1_backup(src)

    kb = load_kb(args.kb)
    matched, unmatched, total = fill_doc(doc, kb)

    if not args.dry_run:
        save(src, doc)

    emit(src, backup, matched, unmatched, total, dry_run=args.dry_run)


if __name__ == "__main__":
    main()
