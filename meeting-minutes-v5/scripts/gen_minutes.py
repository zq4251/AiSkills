# -*- coding: utf-8 -*-
"""克隆基准 → 剥离自动编号 → 静态编号 → 重建正文 → 换图 → 加页码

用法：
  python gen_minutes.py --content content_036.py --out "../_work/纪要036.docx"
内容模块须导出：BLOCKS(列表 of (kind, text))、SIGN(3元素)、MEET_DATE、DOC_NO
kind 取值：unit / h1 / h2 / dsub / plain / nsub / num
"""
import argparse, copy, importlib.util, os, shutil, sys, time
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

DEFAULT_BASE = r"D:\项目\黄石二中\15.【十五】例会纪要、第一次工地会议纪要、专题会议纪要\1、例会纪要、第一次工地会议纪要\黄石二中工程例会纪要036-20261110.docx"

# 036 基准实测索引（2026-11-11 切换）。克隆 036 及以后无需 strip_num（天然静态编号）；
# 若回退克隆 035 及更早（带自动编号），strip_num 仍生效。
PROTO = {"unit": {"施工": 0, "监理": 91, "跟审": 125, "代建": 128},
         "h1": 1, "h2": 2, "dsub": 72, "plain": 94, "num": 3,
         "nsub": {"跟审": 126, "代建": 129},
         "sign": [136, 137, 138, 139]}


def load_content(path):
    spec = importlib.util.spec_from_file_location("content_mod", path)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


def set_text(p_el, text):
    rs = p_el.findall(qn('w:r'))
    rpr = None
    if rs:
        r0 = rs[0].find(qn('w:rPr'))
        if r0 is not None:
            rpr = copy.deepcopy(r0)
        for r in rs:
            p_el.remove(r)
    r = OxmlElement('w:r')
    if rpr is not None:
        r.append(rpr)
    t = OxmlElement('w:t')
    t.set(qn('xml:space'), 'preserve')
    t.text = text
    r.append(t)
    p_el.append(r)


def strip_num(p_el):
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        return
    for np in ppr.findall(qn('w:numPr')):
        ppr.remove(np)


def add_page_numbers(doc, size_half=18, total_hint="1"):
    def mk(parent, txt, instr=None):
        r = OxmlElement('w:r')
        rPr = OxmlElement('w:rPr')
        rf = OxmlElement('w:rFonts')
        for a in ('w:eastAsia', 'w:ascii', 'w:hAnsi'):
            rf.set(qn(a), '宋体')
        sz = OxmlElement('w:sz'); sz.set(qn('w:val'), str(size_half))
        rPr.append(rf); rPr.append(sz); r.append(rPr)
        t = OxmlElement('w:t'); t.set(qn('xml:space'), 'preserve'); t.text = txt
        r.append(t)
        if instr:
            fld = OxmlElement('w:fldSimple'); fld.set(qn('w:instr'), instr)
            fld.append(r); parent.append(fld)
        else:
            parent.append(r)

    for sec in doc.sections:
        f = sec.footer
        f.is_linked_to_previous = False
        p = f.paragraphs[0]
        for r in list(p._p.findall(qn('w:r'))):
            p._p.remove(r)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        mk(p._p, "第 ")
        mk(p._p, total_hint, " PAGE  \\* MERGEFORMAT ")
        mk(p._p, " 页 共 ")
        mk(p._p, total_hint, " NUMPAGES  \\* MERGEFORMAT ")
        mk(p._p, " 页")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--content", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--base", default=DEFAULT_BASE)
    ap.add_argument("--sign-img")
    ap.add_argument("--photo-img")
    a = ap.parse_args()

    cm = load_content(a.content)
    out = os.path.abspath(a.out)
    tmp = out.replace(".docx", "_tmp.docx")

    shutil.copy2(a.base, tmp)
    doc = Document(tmp)
    tc = doc.tables[0].rows[7].cells[0]
    ps = tc.paragraphs
    if len(ps) < 130:
        sys.exit(f"基准段落数异常（{len(ps)}），请用 init_period.py 重新探测段落索引")

    g = lambda i: copy.deepcopy(ps[i]._p)
    protos = {"unit": {k: g(v) for k, v in PROTO["unit"].items()}}
    protos.update({"h1": g(PROTO["h1"]), "h2": g(PROTO["h2"]),
                   "dsub": g(PROTO["dsub"]), "plain": g(PROTO["plain"]),
                   "num": g(PROTO["num"])})
    protos["nsub"] = {k: g(v) for k, v in PROTO["nsub"].items()}
    protos["sign"] = [g(i) for i in PROTO["sign"]]

    for p in list(tc._tc.findall(qn('w:p'))):
        tc._tc.remove(p)

    counter, prev_num = 0, False
    for kind, text in cm.BLOCKS:
        if kind == "num":
            counter = 1 if not prev_num else counter + 1
            p = copy.deepcopy(protos["num"]); strip_num(p)
            set_text(p, f"（{counter}）{text}"); prev_num = True
        elif kind == "unit":
            key = text.split("：")[0].replace("施工总承包单位", "施工").replace("监理单位", "监理") \
                              .replace("跟审单位", "跟审").replace("代建单位", "代建")
            p = copy.deepcopy(protos["unit"][key]); set_text(p, text); prev_num = False
        elif kind == "nsub":
            key = "跟审" if "跟审" in text else "代建"
            p = copy.deepcopy(protos["nsub"][key]); strip_num(p)
            set_text(p, text); prev_num = False
        elif kind in ("h1", "h2", "dsub"):
            p = copy.deepcopy(protos[kind]); set_text(p, text); prev_num = False
        elif kind == "plain":
            p = copy.deepcopy(protos["plain"]); strip_num(p)
            set_text(p, text); prev_num = False
        else:
            sys.exit(f"未知类型：{kind}")
        tc._tc.append(p)

    for i, pel in enumerate(protos["sign"]):
        q = copy.deepcopy(pel)
        if i == 3:
            set_text(q, cm.MEET_DATE)
        tc._tc.append(q)

    set_text(doc.tables[0].rows[0].cells[1].paragraphs[0]._p, cm.MEET_DATE)
    for para in doc.paragraphs:
        if "JL0265-" in para.text:
            import re
            set_text(para._p, re.sub(r"JL0265-\d+", f"JL0265-{cm.DOC_NO}", para.text))

    if a.sign_img:
        doc.part.related_parts['rId4']._blob = open(a.sign_img, 'rb').read()
    if a.photo_img:
        doc.part.related_parts['rId5']._blob = open(a.photo_img, 'rb').read()

    add_page_numbers(doc)
    doc.save(tmp)

    ok = False
    for _ in range(3):
        try:
            shutil.copy2(tmp, out); ok = True; break
        except PermissionError:
            time.sleep(1)
    if ok:
        print(f"已写入：{out}")
    else:
        print(f"正本被占用，产物保留：{tmp}")

    d2 = Document(out if ok else tmp)
    pars = d2.tables[0].rows[7].cells[0].paragraphs
    npr = sum(1 for p in pars if p._p.pPr is not None and p._p.pPr.find(qn('w:numPr')) is not None)
    print(f"段落 {len(pars)} / numPr 残留 {npr}")
    print("下一步：python verify_minutes.py --target <产物>")


if __name__ == "__main__":
    main()
