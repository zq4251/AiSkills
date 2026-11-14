# -*- coding: utf-8 -*-
"""监理工作联系单 —— 附图页生成器（v1，2026-10-25 约定固化）

约定（用户 2026-10-25 裁定，勿擅改）：
  1. 附图置于「表格」内：每格 **第一段 = 图片描述，第二段 = 图片**（描述在图之上）；
  2. 一行 2 张，**一页最多 3 行 = 3×2 = 6 张**，超过 6 张自动另起一页续表；
  3. 图片统一格式：**宽 7.30cm × 长 6.25cm**（定比居中裁剪，不拉伸变形）；
  4. 表格无边框、整体居中；描述宋体 9pt 居中；附注行宋体 12pt 加粗。

用法：
  python add_appendix_pics.py --docx 工作联系单024.docx --json pics.json

pics.json：
  {
    "附注": "附：8-4#宿舍楼室外留存设备、材料及场地影像资料（2026年10月25日）",
    "图片": [
      {"文件": "D:\\...\\照片1.jpg", "描述": "照片1：室外留存的包装箱等材料"},
      ...
    ]
  }
若省略 "附注"，自动生成「附：现场影像资料」。
"""
import argparse
import copy
import json
import os
import sys
import tempfile

from PIL import Image
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

IMG_W, IMG_H = 7.30, 6.25      # cm，统一格式（宽 × 长）
PER_ROW, ROWS_PER_PAGE = 2, 3  # 一行两张、一页最多三行
GRID_TWIPS = 4153              # 单列宽 7.33cm（> 7.30，容纳图宽）
CAP_PT = 9


# ---------------- XML 工具 ----------------
def _el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn(k), str(v))
    return e


def _mk_p(text=None, align='center', size_pt=CAP_PT, bold=None):
    p = OxmlElement('w:p')
    pPr = _el('w:pPr')
    pPr.append(_el('w:jc', **{'w:val': align}))
    sp = _el('w:spacing', **{'w:before': 0, 'w:after': 0, 'w:line': 240, 'w:lineRule': 'auto'})
    pPr.append(sp)
    rPr = _el('w:rPr')
    rPr.append(_el('w:rFonts', **{'w:ascii': '宋体', 'w:hAnsi': '宋体', 'w:eastAsia': '宋体'}))
    rPr.append(_el('w:sz', **{'w:val': int(size_pt * 2)}))
    rPr.append(_el('w:szCs', **{'w:val': int(size_pt * 2)}))
    if bold:
        rPr.append(_el('w:b'))
    pPr.append(copy.deepcopy(rPr))
    p.append(pPr)
    if text:
        r = OxmlElement('w:r')
        r.append(copy.deepcopy(rPr))
        t = OxmlElement('w:t')
        t.text = text
        t.set(qn('xml:space'), 'preserve')
        r.append(t)
        p.append(r)
    return p


def _new_table():
    tbl = OxmlElement('w:tbl')
    tblPr = _el('w:tblPr')
    tblPr.append(_el('w:tblW', **{'w:w': 0, 'w:type': 'auto'}))
    tblPr.append(_el('w:jc', **{'w:val': 'center'}))
    borders = _el('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        borders.append(_el('w:' + side, **{'w:val': 'none', 'w:sz': 0, 'w:space': 0,
                                          'w:color': 'auto'}))
    tblPr.append(borders)
    tblPr.append(_el('w:tblLayout', **{'w:type': 'fixed'}))
    mar = _el('w:tblCellMar')
    for side in ('top', 'left', 'bottom', 'right'):
        mar.append(_el('w:' + side, **{'w:w': 0, 'w:type': 'dxa'}))
    tblPr.append(mar)
    tbl.append(tblPr)
    grid = OxmlElement('w:tblGrid')
    for _ in range(PER_ROW):
        grid.append(_el('w:gridCol', **{'w:w': GRID_TWIPS}))
    tbl.append(grid)
    return tbl


def _mk_cell():
    tc = OxmlElement('w:tc')
    tcPr = _el('w:tcPr')
    tcPr.append(_el('w:tcW', **{'w:w': GRID_TWIPS, 'w:type': 'dxa'}))
    tcPr.append(_el('w:vAlign', **{'w:val': 'top'}))
    tc.append(tcPr)
    return tc


def _crop_to_box(path, box_w_cm=IMG_W, box_h_cm=IMG_H, tmpdir=None):
    """定比居中裁剪到 box_w:box_h，返回临时 jpg 路径（不拉伸、不变形）。"""
    target = box_w_cm / box_h_cm
    im = Image.open(path)
    if im.mode not in ('RGB', 'L'):
        im = im.convert('RGB')
    w, h = im.size
    ratio = w / h
    if abs(ratio - target) < 1e-3:
        return path
    if ratio > target:                      # 过宽 → 裁两侧
        nw = int(round(h * target))
        left = (w - nw) // 2
        im = im.crop((left, 0, left + nw, h))
    else:                                   # 过高 → 裁上下
        nh = int(round(w / target))
        top = (h - nh) // 2
        im = im.crop((0, top, w, top + nh))
    tmpdir = tmpdir or tempfile.gettempdir()
    out = os.path.join(tmpdir, '_crop_%d_%s' % (
        abs(hash((path, box_w_cm, box_h_cm))) % 10 ** 8,
        os.path.splitext(os.path.basename(path))[0][:24] + '.jpg'))
    im.save(out, 'JPEG', quality=92)
    return out


def build(docx_path, items, label, out_path=None):
    doc = Document(docx_path)
    body = doc.element.body
    sectPr = body.find(qn('w:sectPr'))

    # 1) 分页 + 附注行
    brk = OxmlElement('w:p')
    r = OxmlElement('w:r')
    b = OxmlElement('w:br')
    b.set(qn('w:type'), 'page')
    r.append(b)
    brk.append(r)
    sectPr.addprevious(brk)
    sectPr.addprevious(_mk_p(label, align='left', size_pt=12, bold=True))

    tmpdir = tempfile.mkdtemp(prefix='cs_app_')
    n_pic = 0
    chunks = [items[i:i + PER_ROW * ROWS_PER_PAGE]
              for i in range(0, len(items), PER_ROW * ROWS_PER_PAGE)]
    for ci, chunk in enumerate(chunks):
        if ci > 0:                                   # 续页
            pb = OxmlElement('w:p')
            rr = OxmlElement('w:r')
            bb = OxmlElement('w:br')
            bb.set(qn('w:type'), 'page')
            rr.append(bb)
            pb.append(rr)
            sectPr.addprevious(pb)
        tbl = _new_table()
        rows = [chunk[i:i + PER_ROW] for i in range(0, len(chunk), PER_ROW)]
        for row_items in rows:
            tr = OxmlElement('w:tr')
            for k in range(PER_ROW):
                tc = _mk_cell()
                if k < len(row_items):
                    it = row_items[k]
                    tc.append(_mk_p(it['描述'], align='center', size_pt=CAP_PT))
                    pi = OxmlElement('w:p')
                    pPr = _el('w:pPr')
                    pPr.append(_el('w:jc', **{'w:val': 'center'}))
                    pPr.append(_el('w:spacing', **{'w:before': 0, 'w:after': 0,
                                                   'w:line': 240, 'w:lineRule': 'auto'}))
                    pi.append(pPr)
                    tc.append(pi)
                    from docx.text.paragraph import Paragraph
                    para = Paragraph(pi, doc._body)
                    img = _crop_to_box(it['文件'], tmpdir=tmpdir)
                    para.add_run().add_picture(img, width=Cm(IMG_W), height=Cm(IMG_H))
                    n_pic += 1
                else:
                    tc.append(_mk_p('', align='center', size_pt=CAP_PT))
                tr.append(tc)
            tbl.append(tr)
        sectPr.addprevious(tbl)

    target = out_path or docx_path
    doc.save(target)
    return target, n_pic


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--docx', required=True, help='已生成的正文 docx（原地追加）')
    ap.add_argument('--json', required=True, dest='json_path', help='图片清单 JSON')
    ap.add_argument('--out', help='另存路径（默认原地保存）')
    args = ap.parse_args()

    with open(args.json_path, 'r', encoding='utf-8') as f:
        cfg = json.load(f)
    items = cfg.get('图片') or cfg.get('images') or []
    if not items:
        print('ERROR: JSON 无图片列表', file=sys.stderr)
        sys.exit(2)
    label = cfg.get('附注') or '附：现场影像资料'
    for it in items:
        it.setdefault('描述', '')
        if not os.path.exists(it['文件']):
            print('ERROR: 图片不存在 %s' % it['文件'], file=sys.stderr)
            sys.exit(2)

    target, n = build(args.docx, items, label, args.out)
    print('APPENDIX SAVED:', target)
    print('IMAGES: %d 张，%d 行/页上限 %d，共 %d 页附表'
          % (n, PER_ROW * ROWS_PER_PAGE, PER_ROW * ROWS_PER_PAGE,
             (len(items) + PER_ROW * ROWS_PER_PAGE - 1) // (PER_ROW * ROWS_PER_PAGE)))

    d = Document(target)
    for i, p in enumerate(d.paragraphs):
        if p.text.strip().startswith('附'):
            print('  LABEL:', p.text)
    print('  tables:', len(d.tables))
    for ti, t in enumerate(d.tables[1:], 1):
        print('  附表%d: rows=%d cols=%d' % (ti, len(t.rows), len(t.columns)))
        for ri, row in enumerate(t.rows):
            for ci, c in enumerate(row.cells):
                exts = c._element.findall('.//' + qn('wp:extent'))
                sizes = [(round(int(e.get('cx')) / 360000, 2),
                          round(int(e.get('cy')) / 360000, 2)) for e in exts]
                print('    r%dc%d 图=%d %s | %s' % (
                    ri, ci, len(sizes), sizes, c.text.strip()[:34]))


if __name__ == '__main__':
    main()
