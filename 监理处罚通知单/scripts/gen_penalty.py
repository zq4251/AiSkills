# -*- coding: utf-8 -*-
"""监理处罚通知单生成器 v1.2（黄石二中新校区一期）

设计约束（2026-11-13 固化）：
  1. 不生成 PDF。页数校验只用 WPS/Word COM ComputeStatistics(2)，不 ExportAsFixedFormat。
  2. 取号以「台账」为准（AGENTS.md §4：台账是"号"的唯一真源），目录仅作存在性交叉核对。
  3. 金额必须与条款单价自洽：amount == unit_price x qty x multiplier，不成立则拒绝生成。
  4. 版式整份克隆黄金母本，禁止手工拼装；母本按附图数量自动选择。
  5. 正文 14 段合计字符数超阈值报警（本模板实测安全区 ≈ 800 字符）。

用法：
    python gen_penalty.py --config cfg.json [--no 069] [--dry-run] [--check-pages]

cfg.json 见 assets/config.example.json
"""
import argparse
import copy
import glob
import json
import os
import re
import shutil
import sys

import docx
from docx.shared import Cm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

CN_NUM = "零壹贰叁肆伍陆柒捌玖"
CN_UNIT = ["", "拾", "佰", "仟"]
CN_BIG = ["", "万", "亿"]


def num2cn(amount):
    """金额转中文大写（整数元）。例：1000 -> 壹仟元整"""
    n = int(round(float(amount)))
    if n == 0:
        return "零元整"
    groups = []
    while n > 0:
        groups.append(n % 10000)
        n //= 10000
    parts = []
    for gi in range(len(groups) - 1, -1, -1):
        g = groups[gi]
        if g == 0:
            continue
        s = ""
        zero = False
        for pos in range(3, -1, -1):
            d = (g // (10 ** pos)) % 10
            if d == 0:
                zero = True
            else:
                if zero and s:
                    s += "零"
                s += CN_NUM[d] + CN_UNIT[pos]
                zero = False
        parts.append(s + CN_BIG[gi])
    return "".join(parts) + "元整"


def set_text(para, text, rpr_from=None):
    """保留段落 pPr（缩进/间距）与 w:drawing run（印章/签名锚点），只重建文字 run。"""
    p = para._p
    pPr = p.find(qn("w:pPr"))
    runs = p.findall(qn("w:r"))
    keep = [r for r in runs if r.find(".//" + qn("w:drawing")) is not None]
    text_runs = [r for r in runs if r not in keep]
    rPr = None
    if text_runs:
        rPr = text_runs[0].find(qn("w:rPr"))
    if rPr is None and rpr_from is not None:
        for sr in rpr_from._p.findall(qn("w:r")):
            if sr.find(".//" + qn("w:drawing")) is None:
                cand = sr.find(qn("w:rPr"))
                if cand is not None:
                    rPr = cand
                    break
    for r in runs:
        p.remove(r)
    run = OxmlElement("w:r")
    if rPr is not None:
        run.append(copy.deepcopy(rPr))
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    run.append(t)
    if pPr is not None:
        pPr.addnext(run)
    else:
        p.insert(0, run)
    for k in keep:
        p.append(k)


def find_ledger(base):
    pat = os.path.join(base, "处罚通知单台账*.docx")
    files = [f for f in glob.glob(pat) if "_归档" not in f and "~$" not in os.path.basename(f)]
    if not files:
        return None
    return max(files, key=os.path.getmtime)


def ledger_max_no(path):
    d = docx.Document(path)
    mx = 0
    for row in d.tables[0].rows:
        t = row.cells[0].text.strip()
        if re.fullmatch(r"\d{1,3}", t):
            mx = max(mx, int(t))
    return mx


def dir_max_no(pen_dir):
    mx = 0
    for f in glob.glob(os.path.join(pen_dir, "*.docx")):
        m = re.search(r"处罚通知单（(\d{3})）", os.path.basename(f))
        if m:
            mx = max(mx, int(m.group(1)))
    return mx


def pick_template(cfg, n_img):
    """母本选择：1 图 → 单图母本；2~4 图 → 双列网格母本。逐级退化。"""
    t = cfg.get("template")
    cands = []
    if t:
        cands.append(t)
    if n_img <= 1:
        cands += cfg["candidates_1img"]
    else:
        cands += cfg["candidates_multi"]
    for c in cands:
        if os.path.exists(c):
            return c
    raise SystemExit("黄金母本全部缺失，请先用 ls 复核：\n  " + "\n  ".join(cands))


def fill_cell(cell, caption, img, width):
    set_text(cell.paragraphs[0], caption)
    pimg = cell.paragraphs[1]
    for r in pimg._p.findall(qn("w:r")):
        pimg._p.remove(r)
    pimg.add_run().add_picture(img, width=width)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--config", required=True)
    ap.add_argument("--no", default=None, help="指定编号，缺省按台账 max+1")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--check-pages", action="store_true", help="仅统计页数（不导出 PDF）")
    args = ap.parse_args()

    with open(args.config, encoding="utf-8") as f:
        cfg = json.load(f)

    base = cfg["penalty_dir"]
    if not os.path.isdir(base):
        raise SystemExit("处罚单目录不存在: " + base)

    # ---- 取号：台账优先，目录交叉核对 ----
    ledger = find_ledger(cfg["ledger_dir"])
    if ledger is None:
        raise SystemExit("未找到处罚通知单台账: " + cfg["ledger_dir"])
    no_led = ledger_max_no(ledger)
    no_dir = dir_max_no(base)
    if no_led != no_dir:
        print("[报备] 台账最大号 %03d ≠ 目录最大号 %03d（AGENTS.md §4 要求报备，不取 max）"
              % (no_led, no_dir))
    no = args.no or "%03d" % (no_led + 1)
    if not re.fullmatch(r"\d{3}", no):
        raise SystemExit("编号须为 3 位数字: " + no)

    # ---- 金额自洽（支持单条款或多条款并列）----
    items = cfg.get("pricing")
    if items:
        expect = 0.0
        detail = []
        for it in items:
            up = float(it["unit_price"])
            q = float(it.get("qty", 1))
            m = float(it.get("multiplier", 1))
            expect += up * q * m
            detail.append("%s %g×%g×%g倍" % (it.get("name", ""), up, q, m))
        detail = " + ".join(detail)
    else:
        price = float(cfg["unit_price"])
        qty = float(cfg.get("qty", 1))
        mult = float(cfg.get("multiplier", 1))
        expect = price * qty * mult
        detail = "%g × %g × %g倍" % (price, qty, mult)

    amount = float(cfg["amount"])
    if abs(expect - amount) > 0.01:
        raise SystemExit(
            "金额与条款不自洽：%s = %g，但 cfg.amount=%g\n"
            "  规则：金额必须能由条款明示单价推出；算不出的金额不得落笔。"
            % (detail, expect, amount))

    imgs = [p for p in cfg.get("images", []) if p]
    for p in imgs:
        if not os.path.exists(p):
            raise SystemExit("附图缺失: " + p)

    tmpl = pick_template(cfg, len(imgs))
    date_cn = cfg["date_cn"]
    out = os.path.join(base, "处罚通知单（%s）（%s）%s.docx" % (no, cfg["type"], cfg["date_md"]))

    print("编号      : %s   (台账 %s → max=%03d)" % (no, os.path.basename(ledger), no_led))
    print("类型/日期 : %s / %s（%s）" % (cfg["type"], cfg["date_md"], date_cn))
    print("母本      : %s" % os.path.basename(tmpl))
    print("附图      : %d 张" % len(imgs))
    print("计价      : %s = %g（与 cfg 一致）" % (detail, expect))
    print("输出      : %s" % out)

    if args.dry_run:
        print("\n[dry-run] 未写入任何文件。")
        return

    if os.path.exists(out):
        drop_dir = os.path.join(base, "_work")
        os.makedirs(drop_dir, exist_ok=True)
        drop = os.path.join(drop_dir, "试算作废_处罚通知单（%s）%s_重生成前.docx" % (no, cfg["date_md"]))
        if os.path.exists(drop):
            os.remove(drop)
        os.replace(out, drop)
        print("旧件移入  : %s" % drop)

    # ---- 附图落盘 ----
    picdir = os.path.join(base, "%s_附图" % no)
    os.makedirs(picdir, exist_ok=True)
    saved = []
    for i, src in enumerate(imgs, 1):
        desc = cfg["image_names"][i - 1]
        dst = os.path.join(picdir, "%s-附图%d_%s.jpg" % (no, i, desc))
        if not os.path.exists(dst):
            shutil.copyfile(src, dst)
        saved.append(dst)

    # ---- 克隆母本 ----
    shutil.copyfile(tmpl, out)
    d = docx.Document(out)
    set_text(d.paragraphs[1], "编号：HSEZ-FKTZ[%s]号" % no)

    cc = d.tables[0].cell(0, 0).paragraphs
    if len(cc) != 14:
        raise SystemExit("母本正文段数异常（应 14，实 %d）：%s" % (len(cc), tmpl))

    body = cfg["paras"]  # {"2": 事由, "3": 事实, ...}
    for idx_s, txt in body.items():
        i = int(idx_s)
        set_text(cc[i], txt, rpr_from=cc[8] if i == 9 else None)

    # ---- 附图表格：按图数裁剪/填充 ----
    t1 = d.tables[1]
    rows, cols = len(t1.rows), len(t1.columns)
    if len(imgs) <= 2 and rows > 1:
        for r in list(t1.rows)[1:]:
            t1._tbl.remove(r._tr)
    cap = cfg["captions"]
    width = Cm(10) if len(imgs) == 1 else Cm(7.37)
    slots = [(0, 0), (0, 1), (1, 0), (1, 1)][: max(len(imgs), 1)]
    for k, (ri, ci) in enumerate(slots):
        if k >= len(imgs):
            break
        if ri < len(t1.rows) and ci < len(t1.columns):
            fill_cell(t1.cell(ri, ci), cap[k], saved[k], width)

    d.save(out)

    # ---- 自校验 ----
    chk = docx.Document(out)
    cc2 = chk.tables[0].cell(0, 0).paragraphs
    owner = "".join(p.text for p in cc2)
    total_chars = len(re.sub(r"\s", "", owner))
    print("\n=== 自校验 ===")
    print("编号      : %s" % chk.paragraphs[1].text)
    print("段落数    : %d（应 14）" % len(cc2))
    print("内嵌图    : %d（应 %d）" % (len(chk.inline_shapes), len(imgs)))
    dims = ["%.2fx%.2fcm" % (s.width.cm, s.height.cm) for s in chk.inline_shapes]
    print("图尺寸    : %s" % ", ".join(dims))
    print("正文净字符: %d" % total_chars)
    if total_chars > 860:
        print("  [FAIL] 超出安全区（≈800），极可能溢出到第 3 页 → 压缩正文重生成")
    elif total_chars > 800:
        print("  [WARN] 接近上限，建议实跑 --check-pages 复核")

    fails = []
    for kw in cfg.get("forbidden_keywords", []):
        if kw and kw in owner:
            fails.append("残留: " + kw)
    for kw in cfg.get("required_keywords", []):
        if kw and kw not in owner and kw not in chk.paragraphs[1].text:
            fails.append("缺失: " + kw)
    print("关键词    : %s" % ("全部通过" if not fails else "; ".join(fails)))
    if fails:
        raise SystemExit("自校验未通过，请修正后重跑。")

    print("\n回执: [%s] %s处罚单 → %s | 台账:待登 | 附图:%d张 | 扫描件:待回填"
          % (no, cfg["type"], out.replace("\\", "/"), len(imgs)))

    if args.check_pages:
        try:
            import win32com.client as wc
            app = wc.Dispatch("KWPS.Application")
            app.Visible = False
            try:
                app.DisplayAlerts = 0
            except Exception:
                pass
            doc = app.Documents.Open(out, ReadOnly=True)
            pages = doc.ComputeStatistics(2)
            doc.Close(False)
            app.Quit()
            print("页数      : %d（COM 实测，未导出 PDF）" % pages)
            print("           %s" % ("合格：正文+落款 1 页、附图另起 1 页"
                                     if pages == (2 if imgs else 1) else "不合格，检查正文长度"))
        except Exception as e:
            print("页数校验跳过（COM 不可用）: %s" % e)


if __name__ == "__main__":
    main()
