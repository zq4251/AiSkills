# -*- coding: utf-8 -*-
"""监理例会纪要生成器 v4 —— 模板锚定 + 分块重建编号

用法：
  python build_minutes_v4.py --tpl <上期纪要.docx> --out <本期纪要.docx> \
      --content <content_xxx.py> --sign <签到表.jpg> --photo <现场照片.jpg> \
      --date 2026年10月27日 --host 王凯疆 --code-old JL0265-034 --code-new JL0265-035

content 模块须定义 BODY / BODY2 / BODY3 / BODY4，元素为 (kind, text)：
  kind="A" 加粗小标题（无编号）
  kind="B" 带 (n) 自动编号正文（连续 B 为一块，每块从 (1) 起）
  kind="C" 无编号说明段

必须用系统 Python（已装 python-docx / PIL）：
  C:\\Users\\张谦\\AppData\\Local\\Programs\\Python\\Python312\\python.exe
"""
import argparse, copy, importlib.util, io, os, sys
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image


def load_content(path):
    spec = importlib.util.spec_from_file_location("content_mod", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def make_para(proto, text, num_id=None):
    p = copy.deepcopy(proto)
    runs = p.findall(qn('w:r'))
    for extra in runs[1:]:
        p.remove(extra)
    if runs:
        r = runs[0]
        ts = r.findall(qn('w:t'))
        for extra in ts[1:]:
            r.remove(extra)
        if ts:
            t = ts[0]
        else:
            t = OxmlElement('w:t')
            r.append(t)
        t.text = text
        t.set(qn('xml:space'), 'preserve')
    if num_id is not None:
        numPr = p.find(qn('w:pPr') + '/' + qn('w:numPr'))
        if numPr is not None:
            nid = numPr.find(qn('w:numId'))
            if nid is not None:
                nid.set(qn('w:val'), str(num_id))
    return p


def jpg_bytes(path):
    im = Image.open(path).convert("RGB")
    buf = io.BytesIO()
    im.save(buf, format="JPEG", quality=92, subsampling=0)
    return buf.getvalue()


def set_cell_text(cell, text):
    """表头单元格可能一词多 run，必须清空重建，否则出现'王凯疆磊'"""
    para = cell.paragraphs[0]
    runs = para.runs
    if not runs:
        para.add_run(text)
        return
    proto = copy.deepcopy(runs[0]._r)
    for r in runs:
        r._r.getparent().remove(r._r)
    para._p.append(proto)
    para.runs[0].text = text


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--tpl", required=True, help="上期纪要 docx")
    ap.add_argument("--out", required=True, help="本期输出 docx")
    ap.add_argument("--content", required=True, help="内容模块 py")
    ap.add_argument("--sign", help="签到表图片")
    ap.add_argument("--photo", help="现场照片")
    ap.add_argument("--date", required=True, help="如 2026年10月27日")
    ap.add_argument("--host", required=True, help="主持人")
    ap.add_argument("--code-old", required=True)
    ap.add_argument("--code-new", required=True)
    ap.add_argument("--proto-a", type=int, default=1)
    ap.add_argument("--proto-b", type=int, default=3)
    ap.add_argument("--proto-c", type=int, default=88)
    args = ap.parse_args()

    mod = load_content(args.content)
    doc = Document(args.tpl)
    tbl = doc.tables[0]

    # 表头
    set_cell_text(tbl.rows[0].cells[1], args.date)
    set_cell_text(tbl.rows[6].cells[2], args.host)

    # 编号
    for r in doc.paragraphs[1].runs:
        if args.code_old in r.text:
            r.text = r.text.replace(args.code_old, args.code_new)

    cell = tbl.rows[7].cells[0]
    paras = cell.paragraphs
    proto_A = paras[args.proto_a]._p
    proto_B = paras[args.proto_b]._p
    proto_C = paras[args.proto_c]._p
    tail = [p._p for p in paras[-4:]]
    protos = {"A": proto_A, "B": proto_B, "C": proto_C}

    # numbering 基础
    numbering = doc.part.numbering_part.element
    numPr0 = proto_B.find(qn('w:pPr') + '/' + qn('w:numPr'))
    if numPr0 is None:
        raise RuntimeError("原型 B 段无 numPr，无法分块编号；请确认模板段落角色")
    base_numId = int(numPr0.find(qn('w:numId')).get(qn('w:val')))
    base_num = next((n for n in numbering.findall(qn('w:num'))
                     if int(n.get(qn('w:numId'))) == base_numId), None)
    if base_num is None:
        raise RuntimeError("numbering 中找不到 numId=%d" % base_numId)
    abstractId = base_num.find(qn('w:abstractNumId')).get(qn('w:val'))
    state = {"next": max(int(n.get(qn('w:numId'))) for n in numbering.findall(qn('w:num'))) + 1}

    def new_num_id():
        nid = state["next"]
        state["next"] += 1
        num = OxmlElement('w:num')
        num.set(qn('w:numId'), str(nid))
        a = OxmlElement('w:abstractNumId')
        a.set(qn('w:val'), abstractId)
        num.append(a)
        lo = OxmlElement('w:lvlOverride')
        lo.set(qn('w:ilvl'), '0')
        so = OxmlElement('w:startOverride')
        so.set(qn('w:val'), '1')
        lo.append(so)
        num.append(lo)
        numbering.append(num)
        return nid

    for p in list(paras):
        p._p.getparent().remove(p._p)

    tc = cell._tc
    cur, prev_kind, blocks = None, None, 0
    for kind, text in mod.BODY + mod.BODY2 + mod.BODY3 + mod.BODY4:
        nid = None
        if kind == "B":
            if prev_kind != "B":
                cur = new_num_id()
                blocks += 1
            nid = cur
        tc.append(make_para(protos[kind], text, nid))
        prev_kind = kind

    for p in tail:
        tc.append(p)
    # 落款日期
    for r in tail[3].findall(qn('w:r')):
        for t in r.findall(qn('w:t')):
            if t.text and "年" in t.text and "月" in t.text:
                import re
                t.text = re.sub(r"\d{4}年\d{1,2}月\d{1,2}日", args.date, t.text)

    # 图片（按 content_type 重编码）
    imgs = [x for x in (args.sign, args.photo) if x]
    if imgs:
        blips = list(doc.element.body.iter(qn('a:blip')))
        for blip, src in zip(blips, imgs):
            part = doc.part.related_parts[blip.get(qn('r:embed'))]
            blob = jpg_bytes(src)
            if part.content_type != "image/jpeg":
                print("WARN: part content_type=%s，已按 JPEG 写入，请核对" % part.content_type)
            part._blob = blob

    doc.save(args.out)
    print("SAVED:", args.out, "| 编号块数:", blocks)


if __name__ == "__main__":
    main()
