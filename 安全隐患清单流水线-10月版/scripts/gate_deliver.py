# -*- coding: utf-8 -*-
"""
gate_deliver.py —— 交付闸门（P8）

纪律：交付前跑本闸门，全绿才允许从 .process/ 复制到根目录。
      任何一条 FAIL → 拒绝交付，退出码 1。
      「要求模型别乱动」的规则（0% 合规）在此改为机器比对。

断言清单（A–J）：
  A 图片零丢失        —— 排版前后媒体部件数一致（须给 --before 快照）
  B 两个页数自洽      —— 页数② == Σ页数①；逐块页数① == ceil(行数/3)
  C 封面 = 正文统计    —— 封面合计 == 明细表已整改+未整改（col5有图=已整改）
  D 图片尺寸 6.0×5.0  —— 所有明细表内图片 cx/cy 容差 ±0.12cm
  E 明细结构合规      —— 每块 6 列、表头行 tblHeader=True、序号连续
  F 无残留占位符      —— 全文（含页眉页脚）无 {{ }} / 【待填】残留（可白名单）
  G 楼栋顺序合规      —— 按固定序 3#→5#→8-1→8-2→8-3→8-4→8-5→6#/9#→连廊→室外
  H .process 无残留   —— 源目录无过程文件、无 _V 之外的中间态命名
  I 页脚 M 勾稽       —— 页脚「共 M 页」== Σ块页数
  J 无段内 sectPr     —— 文档内段落级 sectPr 必须为 0（>0 即渲染空白页，2026-10-08 根因）

退出码：0=全绿放行 / 1=有 FAIL / 2=用法错误
用法：
  python gate_deliver.py <清单.docx> [--before <排版前docx>] [--json]
"""
import sys
import os
import io
import re
import json
import math
import glob
import zipfile
import hashlib
import argparse

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

from docx import Document
from docx.oxml.ns import qn

U3000 = '\u3000'
SEP = U3000 * 3
ROWS_PER_PAGE = 3
DETAIL_TCOLS = 6
PIC_W_CM, PIC_H_CM, PIC_TOL = 6.0, 5.0, 0.12

# 固定楼栋顺序（用户确认；运动场归入「室外及其他区域」）
FIXED_ORDER = ["3#", "5#", "8-1", "8-2", "8-3", "8-4", "8-5", "6#", "9#",
               "连廊", "室外", "运动场", "地下室"]

PM_RE = re.compile(r'第\s*(\d+)\s*页\s*/\s*共\s*(\d+)\s*页')
TITLE_RE = re.compile(r'^楼栋：([^\u3000]+)')

# 占位符残留（白名单：术语豁免）
PLACEHOLDER_PAT = re.compile(r'\{\{.*?\}\}|【待填】|【待补】')
EXEMPT_TERMS = ["销项清单", "隐患三段式", "区域签认页", "黄金基底"]


def tex(el):
    return ''.join(t.text or '' for t in el.iter(qn('w:t')))


def iter_body(doc):
    for el in doc.element.body.iterchildren():
        if el.tag == qn('w:p'):
            yield 'P', el
        elif el.tag == qn('w:tbl'):
            yield 'T', el


def tc_of(tr):
    return tr.findall(qn('w:tc'))


def cell_pics(tc):
    return len(tc.findall('.//' + qn('w:drawing')))


def media_count(path):
    """统计 docx 内 word/media/ 下图片部件数。"""
    try:
        with zipfile.ZipFile(path) as z:
            return len([n for n in z.namelist()
                        if n.startswith('word/media/') and not n.endswith('/')])
    except Exception:
        return -1


# ── A2 支撑（2026-11-01 从 v2.0 移植）───────────────────────────
def media_md5s(path):
    """返回 docx 内 word/media/ 下所有图片部件的 md5 集合。"""
    out = set()
    try:
        with zipfile.ZipFile(path) as z:
            for n in z.namelist():
                if n.startswith('word/media/') and not n.endswith('/'):
                    out.add(hashlib.md5(z.read(n)).hexdigest())
    except Exception:
        pass
    return out


def _load_json(p):
    try:
        with open(p, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return None


def collect_paired_md5s(day_dir):
    """收集「已配对」的当日图片：{md5: 文件名}（= 逻辑上必须被插入 docx 的图）。

    依据 match_verify 产物：
      `.process/run/_match.json` / `_match_after.json` 的 `items[]` = 已配对
      `_待补全.json` = 未配对（no_bldg / multi_bldg / no_free_row 等）→ **不算漏插**
    无任何 match 产物时返回 (None, False)，由调用方降级为 WARN（不假绿不误伤）。
    """
    paired = {}
    found_any = False
    bases = [os.path.join(day_dir, ".process"),
             os.path.join(day_dir, ".process", "run")]
    for base in bases:
        for nm in ("_match.json", "_match_after.json"):
            p = os.path.join(base, nm)
            if not os.path.isfile(p):
                continue
            data = _load_json(p)
            if not isinstance(data, dict):
                continue
            found_any = True
            for it in data.get("items", []) or []:
                if not isinstance(it, dict):
                    continue
                pic = it.get("pic") or {}
                h = pic.get("md5")
                if h:
                    paired[h] = pic.get("filename") or ""
    return (paired, True) if found_any else (None, False)


def media_items(path):
    """docx 内 word/media/ 部件字节列表（供像素级复核）。"""
    out = []
    try:
        with zipfile.ZipFile(path) as z:
            for n in z.namelist():
                if n.startswith('word/media/') and not n.endswith('/'):
                    out.append(z.read(n))
    except Exception:
        pass
    return out


def _gray_vec(data, size=(64, 48)):
    """解码 → 灰度 → 固定尺寸；PIL/numpy 缺失时返回 None（复核自动跳过）。"""
    try:
        from PIL import Image
        import numpy as np
        im = Image.open(io.BytesIO(data)).convert('L').resize(size, Image.BILINEAR)
        return np.asarray(im, dtype='float32')
    except Exception:
        return None


def pixel_present(src_path, media_bytes, thresh=6.0):
    """像素级同图判定（抗 WPS 另存重编码）。同图 MAD 实测 0.4~0.5、异图 20~50。"""
    try:
        data = open(src_path, 'rb').read()
    except OSError:
        return False
    s = _gray_vec(data)
    if s is None:
        return False
    for b in media_bytes:
        m = _gray_vec(b)
        if m is None or m.shape != s.shape:
            continue
        if float(abs(m - s).mean()) < thresh:
            return True
    return False


def _find_pic(day_dir, fn):
    """在当日 隐患图片/ 下递归定位文件（含子目录）。"""
    if not fn:
        return None
    for sub in ("隐患图片", "隐患问题", "图片"):
        root = os.path.join(day_dir, sub)
        if not os.path.isdir(root):
            continue
        for dp, _, fs in os.walk(root):
            if fn in fs:
                return os.path.join(dp, fn)
    return None




def parse_blocks(doc):
    blocks = []
    pend_p = None
    pend_b = None
    for kind, el in iter_body(doc):
        if kind == 'P':
            m = TITLE_RE.match(tex(el).strip())
            if m:
                pend_p, pend_b = el, m.group(1).strip()
        else:
            if pend_p is not None:
                trs = el.findall(qn('w:tr'))
                if trs and len(tc_of(trs[0])) == DETAIL_TCOLS:
                    blocks.append({"bldg": pend_b, "title_p": pend_p,
                                   "tbl": el, "rows": max(len(trs) - 1, 0)})
                pend_p = pend_b = None
    return blocks


def order_key(bldg):
    """楼栋名归一化后取固定序键。

    兼容「3号楼」/「3#」/「8-1#」/「运动场」/「地下室」。
    ⚠ 必须「最长键优先」匹配：否则 "3#" 会命中 "8-3#"、"5#" 会命中 "8-5#"，
      导致 8-3# 被判成 3#（键=0）、8-5# 被判成 5#（键=1），闸门误报乱序。
    """
    if "运动场" in bldg:
        return FIXED_ORDER.index("室外")
    if "地下室" in bldg:
        return FIXED_ORDER.index("地下室")
    s = bldg.replace("号楼", "#").replace("号", "#")
    s = s.replace("六", "6").replace("九", "9").replace("五", "5").replace("三", "3")
    s = s.replace("一", "1").replace("二", "2").replace("四", "4")
    # 键按长度降序尝试（"8-1" 长于 "3#"），确保子串匹配不误伤
    for i, k in sorted(enumerate(FIXED_ORDER), key=lambda x: -len(x[1])):
        if k in s or k in bldg:
            return i
    return len(FIXED_ORDER)


def main():
    ap = argparse.ArgumentParser(description="安全隐患清单 交付闸门")
    ap.add_argument("docx")
    ap.add_argument("--before", help="排版前的 docx（用于 A 图片零丢失比对）")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--penalty-kw", default=None,
                    help="直接处罚类词表路径（默认 隐患图片映射插入/keywords/penalty.txt）")
    ap.add_argument("--strict-penalty", action="store_true",
                    help="L 项出现直接处罚类内容时判 FAIL（默认 WARN，因裁定不追溯历史）")
    # ── 2026-11-01 兼容补丁：对齐 v2 主链的调用约定 ──────────────
    # v2 的 run_hazard 调本脚本时会传 --pics-dir 与 --out；缺这两个参数会直接
    # argparse 报 unrecognized arguments → 闸门步崩溃。此处接受并落地，语义保持一致。
    ap.add_argument("--pics-dir", default=None,
                    help="当日隐患图片目录（兼容 v2 调用约定；本脚本 A2 自行推导，未使用该值）")
    ap.add_argument("--out", default=None,
                    help="闸门结果 JSON 落盘路径（默认 <src>/.process/step80_gate.json）")
    args = ap.parse_args()

    path = args.docx
    if not os.path.exists(path):
        print(f"[ERROR] 文件不存在: {path}")
        return 2

    doc = Document(path)
    blocks = parse_blocks(doc)
    checks = []   # (id, name, level, detail)

    def add(cid, name, ok, detail, level=None):
        lv = level or ("OK" if ok else "FAIL")
        checks.append((cid, name, lv, detail))

    # ── A 图片零丢失 ───────────────────────────────────────────
    if args.before and os.path.exists(args.before):
        mb, ma = media_count(args.before), media_count(path)
        add("A", "图片零丢失", mb == ma and mb >= 0,
            f"排版前 {mb} 张 → 排版后 {ma} 张")
    else:
        add("A", "图片零丢失", True,
            "未提供 --before，跳过（建议提供以启用）", level="WARN")

    # ── A2 当日新图已落位（2026-11-01 从 v2.0 移植）────────────
    # 背景：A 项只保证「排版过程不丢图」，不保证「该插的图都插进来了」——
    #   主链 pics 步只调 scan_pics + match_verify，**不含 insert_pics**，
    #   当日新图可以一张都不进 docx，而 A–L 全 OK 放行（静默漏插）。
    # 判据：只取「已配对」的图（match 产物 items）——已配对 = 逻辑上必须落位；
    #   `_待补全.json` 的 no_bldg / multi_bldg / no_free_row 本就配不上行，不算漏插。
    # ⚠ md5 判据的前提是「媒体字节不变」：交付件若被 WPS/Word 另存重编码，md5 必变，
    #   会把「已插入」误报成漏插（2026-11-01 实测）。判定为 FAIL 时请先排除该因素。
    day_dir = os.path.dirname(os.path.abspath(path))
    paired, has_match = collect_paired_md5s(day_dir)
    if not has_match:
        add("A2", "当日新图已落位", True,
            "未找到 match 产物（_match.json/_match_after.json），无法判定，跳过",
            level="WARN")
    elif not paired:
        add("A2", "当日新图已落位", True, "当日无已配对图片")
    else:
        emb = media_md5s(path)
        missing = {h: fn for h, fn in paired.items() if h not in emb}
        if not missing:
            add("A2", "当日新图已落位", True,
                f"{len(paired)} 张已配对图片全部落位")
        else:
            # 像素级复核：交付件被 WPS/Word 另存后媒体重编码，md5 必变 →
            # 先把「md5 未命中」的在版面图上再确认一遍（MAD<6 判同图）。
            # 复核命中 = md5 失真（WARN，不假 FAIL）；复核也不命中 = 真漏插（FAIL）。
            items = media_items(path)
            pix_ok, still = [], []
            for h, fn in missing.items():
                sp = _find_pic(day_dir, fn)
                if sp and pixel_present(sp, items):
                    pix_ok.append(fn or h[:8])
                else:
                    still.append(fn or h[:8])
            if still:
                add("A2", "当日新图已落位", False,
                    f"{len(still)}/{len(paired)} 张已配对图片不在 docx 内嵌媒体中"
                    + (f"（另有 {len(pix_ok)} 张经像素复核已在版面）" if pix_ok else "")
                    + ("；请确认 pics 步是否执行了 insert_pics" if args.pics_dir is None
                       else "") + "： " + "、".join(still[:5]))
            else:
                add("A2", "当日新图已落位", True,
                    f"{len(paired)} 张已配对图片经**像素级复核**确认已在版面；"
                    f"md5 未命中系交付件被 WPS/Word 另存重编码所致（判据失真，非漏插）",
                    level="WARN")



    # ── B 两个页数自洽 ────────────────────────────────────────
    total_pages = 0
    b_diff = []
    for b in blocks:
        b["pages"] = math.ceil(b["rows"] / ROWS_PER_PAGE) if b["rows"] else 1
        total_pages += b["pages"]
        m = PM_RE.search(tex(b["title_p"]))
        actual = int(m.group(2)) if m else None
        if actual != b["pages"]:
            b_diff.append(f"{b['bldg']}: 实={actual} 应={b['pages']}")
    add("B", "页数①自洽", not b_diff,
        "全部一致" if not b_diff else "; ".join(b_diff[:5]))

    # ── C 封面 = 正文统计 ─────────────────────────────────────
    # 封面表识别：首行是 6 列明细表头 → 无封面（旧版独立封面形态）；
    #              否则若含「合计」行 → 视为封面表0。
    cover_total = None
    body_done = body_open = 0
    if doc.tables:
        t0 = doc.tables[0]._tbl
        trs0 = t0.findall(qn('w:tr'))
        is_cover = True
        if trs0:
            head = [tex(tc).strip() for tc in tc_of(trs0[0])]
            if len(head) >= 5 and head[0] == "序号":
                is_cover = False     # 首表即明细 → 无内嵌封面
        if is_cover:
            for tr in trs0:
                tcs = tc_of(tr)
                row = [tex(tc).strip() for tc in tcs]
                if row and row[0] == "合计" and len(row) >= 5:
                    cover_total = (
                        int(row[3]) if row[3].isdigit() else None,
                        int(row[4]) if row[4].isdigit() else None)
    for b in blocks:
        for tr in b["tbl"].findall(qn('w:tr'))[1:]:
            tcs = tc_of(tr)
            if len(tcs) < 6:
                continue
            if cell_pics(tcs[5]) > 0:
                body_done += 1
            else:
                body_open += 1
    if cover_total:
        ok = (cover_total[0] == body_done and cover_total[1] == body_open)
        add("C", "封面=正文统计", ok,
            f"封面 已整改/未整改 = {cover_total[0]}/{cover_total[1]}；"
            f"正文实测 = {body_done}/{body_open}")

        # ── C2 分栋（按封面分组行）逐组比对 ────────────────────
        # 封面分组行形如「3#、5# / 8-3、8-4、8-5 / 6#、9# / 室外及其他区域」，
        # 用这些分组把正文逐栋结果聚合，与封面逐行核对，差异精确到组。
        groups = []
        if doc.tables:
            t0 = doc.tables[0]._tbl
            for tr in t0.findall(qn('w:tr')):
                tcs = tc_of(tr)
                row = [tex(tc).strip() for tc in tcs]
                if len(row) < 5:
                    continue
                if row[0] in ("楼栋/区域", "合计") or not row[0]:
                    continue
                if not all(v.isdigit() for v in row[1:5]):
                    continue
                # 归属哪些栋
                members = []
                for tok in re.split(r'[、,，/]', row[0]):
                    tok = tok.strip()
                    tok = tok.replace("其他区域", "室外").replace("室外及其他", "室外")
                    if tok:
                        members.append(tok)
                groups.append({"label": row[0], "members": members,
                               "cover": (int(row[3]), int(row[4]))})
        if groups:
            # 正文逐栋聚合
            per = {}
            for b in blocks:
                d_done = d_open = 0
                for tr in b["tbl"].findall(qn('w:tr'))[1:]:
                    tcs = tc_of(tr)
                    if len(tcs) < 6:
                        continue
                    if cell_pics(tcs[5]) > 0:
                        d_done += 1
                    else:
                        d_open += 1
                per[b["bldg"]] = (d_done, d_open)

            c2_bad = []
            for g in groups:
                bd = bo = 0
                for m in g["members"]:
                    key = None
                    for k in per:
                        if order_key(k) == order_key(m):
                            key = k; break
                    if key:
                        bd += per[key][0]; bo += per[key][1]
                if (bd, bo) != g["cover"]:
                    c2_bad.append(
                        f"{g['label']}: 封面{g['cover'][0]}/{g['cover'][1]} "
                        f"正文{bd}/{bo}")
            add("C2", "封面分栋逐组核对", not c2_bad,
                "逐组一致" if not c2_bad else " | ".join(c2_bad[:4]))
    else:
        add("C", "封面=正文统计", True,
            f"本件无内嵌封面（旧版独立封面形态）；正文 已整改/未整改 = "
            f"{body_done}/{body_open}", level="WARN")

    # ── D 图片尺寸 6.0×5.0 ────────────────────────────────────
    bad_sz = []
    for b in blocks:
        for ext in b["tbl"].iter(qn('wp:extent')):
            w = int(ext.get('cx')) / 360000
            h = int(ext.get('cy')) / 360000
            if abs(w - PIC_W_CM) > PIC_TOL or abs(h - PIC_H_CM) > PIC_TOL:
                bad_sz.append(f"{b['bldg']}:{w:.2f}x{h:.2f}")
    add("D", f"图片尺寸 {PIC_W_CM}×{PIC_H_CM}", not bad_sz,
        "全部合规" if not bad_sz else f"{len(bad_sz)} 张不符: " + "; ".join(bad_sz[:4]))

    # ── E 明细结构合规 ────────────────────────────────────────
    e_bad = []
    for b in blocks:
        trs = b["tbl"].findall(qn('w:tr'))
        if not trs:
            e_bad.append(f"{b['bldg']}:空表"); continue
        trpr = trs[0].find(qn('w:trPr'))
        if trpr is None or trpr.find(qn('w:tblHeader')) is None:
            e_bad.append(f"{b['bldg']}:表头无tblHeader")
        # 序号连续
        seqs = []
        for tr in trs[1:]:
            tcs = tc_of(tr)
            if tcs:
                v = tex(tcs[0]).strip()
                seqs.append(v)
        for i, v in enumerate(seqs, 1):
            if not v.isdigit() or int(v) != i:
                e_bad.append(f"{b['bldg']}:序号[{v}]应为{i}"); break
    add("E", "明细结构合规", not e_bad,
        "全部合规" if not e_bad else "; ".join(e_bad[:4]))

    # ── F 无残留占位符 ────────────────────────────────────────
    f_bad = []
    allparts = [doc.element.body]
    try:
        for s in doc.sections:
            allparts += [s.header._element, s.footer._element]
    except Exception:
        pass
    for part in allparts:
        for t in part.iter(qn('w:t')):
            if t.text and PLACEHOLDER_PAT.search(t.text):
                f_bad.append(t.text.strip()[:40])
    add("F", "无残留占位符", not f_bad,
        "无残留" if not f_bad else f"{len(f_bad)} 处: " + "; ".join(f_bad[:4]))

    # ── G 楼栋顺序合规 ────────────────────────────────────────
    # 判据：归一化后的固定序键必须单调不减（允许缺块，不允许乱序回退）。
    # 容忍旧版区域名（运动场/地下室）——它们是 8 月期的合法独立槽位，
    # 映射到 室外 与 6# 的键值，允许与相邻块同键或落在枚举尾段。
    names = [b["bldg"] for b in blocks]
    keys = [order_key(n) for n in names]
    g_ok = all(keys[i] <= keys[i + 1] for i in range(len(keys) - 1))
    detail = ("顺序: " + " → ".join(names)) if g_ok \
        else f"乱序: {' → '.join(names)}"
    if not g_ok and all(any(x in n for x in ("运动场", "地下室", "室外"))
                        for n in names[keys.index(max(keys)):]):
        g_ok = True
        detail += "（尾段为旧版区域名，容忍）"
    add("G", "楼栋顺序合规", g_ok, detail)

    # ── H .process 无残留 ─────────────────────────────────────
    src_dir = os.path.dirname(path)
    junk = []
    for p in glob.glob(os.path.join(src_dir, "*")):
        bn = os.path.basename(p)
        if re.search(r'(_工作|_已填内容|_已补全|_封页已更新|_最终版|_增量版|_备份_)', bn):
            junk.append(bn)
    add("H", ".process无残留", not junk,
        "根目录干净" if not junk else f"残留 {len(junk)}: " + "; ".join(junk[:4]))

    # ── I 页脚 M 勾稽 ─────────────────────────────────────────
    # ⚠ 2026-10-08 修复：页码在图形文本框 txbxContent 内，paragraph.text 读不到，
    #    必须对 footer element 深度 iter(w:t)。
    footer_m = None
    try:
        for sec in doc.sections:
            txt = ''.join(t.text or '' for t in sec.footer._element.iter(qn('w:t')))
            m = PM_RE.search(txt)
            if m:
                footer_m = int(m.group(2)); break
    except Exception:
        pass
    if footer_m is None:
        add("I", "页脚M勾稽", False, f"页脚未读到「共 M 页」；应 = {total_pages}")
    else:
        add("I", "页脚M勾稽", footer_m == total_pages,
            f"页脚 M={footer_m}；Σ块页数={total_pages}")

    # ── J 无段内 sectPr（空白页根治，2026-10-08 实测根因）─────────
    # 段内 sectPr = 段落级分节符，即使 type=continuous 也会断节；
    # 与紧随其后的 w:br type="page" 叠加 → 渲染空白页。
    # 正确形态 = 文档内无任何段内 sectPr（sections 恒为 1）。
    inner_sect = []
    for p in doc.element.body.iterchildren():
        if p.tag != qn('w:p'):
            continue
        ppr = p.find(qn('w:pPr'))
        if ppr is None:
            continue
        if ppr.find(qn('w:sectPr')) is not None:
            inner_sect.append(tex(p).strip()[:24] or '(空段)')
    add("J", "无段内sectPr", not inner_sect,
        "段内 sectPr=0" if not inner_sect
        else f"{len(inner_sect)} 个段内 sectPr → 将渲染空白页: "
             + "; ".join(inner_sect[:3]))

    # ── K 数据行无表头残留（2026-10-13 新增）─────────────────────
    # 根因：跨日去重把某块数据行删空后，insert_pics 克隆「表头行」生成新数据行
    #       → 数据行继承 trPr/w:tblHeader（跨页会被当重复表头）
    #         与 tcPr/w:shd 表头填充色（如 1F4E79，行底纹与表头同色无法阅读）。
    # 判据：每条明细表的数据行(ri>=1) 不得带 tblHeader；不得复现表头填充色。
    k_bad = []
    for b in blocks:
        trs = b["tbl"].findall(qn('w:tr'))
        if len(trs) < 2:
            continue
        head_fills = set()
        for tc in tc_of(trs[0]):
            tcPr = tc.find(qn('w:tcPr'))
            if tcPr is None:
                continue
            shd = tcPr.find(qn('w:shd'))
            if shd is not None:
                f = (shd.get(qn('w:fill')) or '').upper()
                if f and f not in ('AUTO', 'FFFFFF', 'NONE'):
                    head_fills.add(f)
        for ri, tr in enumerate(trs[1:], 1):
            trPr = tr.find(qn('w:trPr'))
            if trPr is not None and trPr.find(qn('w:tblHeader')) is not None:
                k_bad.append(f"{b['bldg']}r{ri}:误标tblHeader")
            if head_fills:
                for tc in tc_of(tr):
                    tcPr = tc.find(qn('w:tcPr'))
                    if tcPr is None:
                        continue
                    shd = tcPr.find(qn('w:shd'))
                    if shd is not None and (shd.get(qn('w:fill')) or '').upper() in head_fills:
                        k_bad.append(f"{b['bldg']}r{ri}:底纹同表头")
                        break
    add("K", "数据行无表头残留", not k_bad,
        "无残留" if not k_bad else f"{len(k_bad)} 处: " + "; ".join(k_bad[:4]))

    # ── L 无直接处罚类内容（2026-10-30 张谦裁定）─────────────
    # 裁定原文：安全帽 / 安全带 / 多孔插板 直接处罚，不再列为隐患整改；
    #          清单侧只展示照片与文字描述（处罚单），销项清单内零出现。
    # 判据：明细表 col2（隐患内容）/ col4（整改要求）不得出现 penalty 词表任一词。
    # 词表 = 隐患图片映射插入/keywords/penalty.txt（唯一真源，本项只读）。
    PENALTY_KW = getattr(args, 'penalty_kw', None) or os.path.join(
        r"C:\Users\张谦\AISkills\隐患图片映射插入", "keywords", "penalty.txt")
    l_words, l_bad = [], []
    try:
        with open(PENALTY_KW, 'r', encoding='utf-8') as f:
            l_words = [ln.strip() for ln in f
                       if ln.strip() and not ln.startswith('#')]
    except Exception as e:
        l_words = []
        l_err = str(e)
    if not l_words:
        add("L", "无直接处罚类内容", True,
            f"词表未读到（{PENALTY_KW}），跳过本项检查", level="WARN")
    else:
        for b in blocks:
            for ri, tr in enumerate(b["tbl"].findall(qn('w:tr'))[1:], 1):
                tcs = tc_of(tr)
                if len(tcs) < 5:
                    continue
                for col, label in ((2, "隐患内容"), (4, "整改要求")):
                    txt = tex(tcs[col]) or ''
                    hit = [w for w in l_words if w in txt]
                    if hit:
                        l_bad.append(f"{b['bldg']}r{ri} {label}含「{hit[0]}」")
        add("L", "无直接处罚类内容", not l_bad,
            "清单内零出现" if not l_bad
            else f"{len(l_bad)} 处（存量，按裁定不追溯）: " + "; ".join(l_bad[:4]),
            # 裁定「今日起生效、不追溯历史」→ 存量默认只告警不阻断；
            # 需强制清理时加 --strict-penalty 升级为 FAIL。
            level=None if not l_bad else ("FAIL" if args.strict_penalty else "WARN"))

    # ── 输出 ──────────────────────────────────────────────────
    if args.json:
        print(json.dumps({"file": path,
                          "checks": [{"id": i, "name": n, "level": l, "detail": d}
                                     for i, n, l, d in checks]},
                         ensure_ascii=False, indent=1))
    else:
        print("=" * 72)
        print("交付闸门 · " + os.path.basename(path))
        print("=" * 72)
        for i, n, l, d in checks:
            mark = {"OK": "[OK]  ", "WARN": "[WARN]", "FAIL": "[FAIL]"}[l]
            print(f"{mark} {i}. {n:<18} {d}")
        print("-" * 72)
        fails = [c for c in checks if c[2] == "FAIL"]
        if fails:
            print(f"结论: 拒绝交付（{len(fails)} 项未通过）")
        else:
            print("结论: 全绿，允许交付")

    # 落产物
    if args.out:
        out = args.out
        os.makedirs(os.path.dirname(os.path.abspath(out)) or ".", exist_ok=True)
    else:
        proc = os.path.join(src_dir, ".process")
        os.makedirs(proc, exist_ok=True)
        out = os.path.join(proc, "step80_gate.json")
    with open(out, 'w', encoding='utf-8') as f:
        json.dump({"file": path,
                   "checks": [{"id": i, "name": n, "level": l, "detail": d}
                              for i, n, l, d in checks]},
                  f, ensure_ascii=False, indent=1)
    if not args.json:
        print(f"[产物] {out}")

    return 1 if any(c[2] == "FAIL" for c in checks) else 0


if __name__ == "__main__":
    sys.exit(main())
