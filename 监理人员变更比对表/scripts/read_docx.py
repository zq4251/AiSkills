import sys, os, glob
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

SRC = r"D:/项目/黄石二中/01.【一】监理合同、公司及人员资质、授权及任命/1、监理合同、公司及人员资质、授权及任命/变更"

def iter_block_items(parent):
    from docx.oxml.ns import qn
    body = parent.element.body
    for child in body.iterchildren():
        if child.tag == qn('w:p'):
            yield Paragraph(child, parent)
        elif child.tag == qn('w:tbl'):
            yield Table(child, parent)

for f in glob.glob(os.path.join(SRC, "*.docx")):
    name = os.path.basename(f)
    out = os.path.join(os.getcwd(), name.replace('.docx', '.txt'))
    lines = []
    try:
        d = Document(f)
    except Exception as e:
        print(name, "ERR", e); continue
    for blk in iter_block_items(d):
        if isinstance(blk, Paragraph):
            t = blk.text.strip()
            if t: lines.append(t)
        else:
            lines.append("[表格]")
            for r in blk.rows:
                cells = [c.text.strip().replace('\n',' / ') for c in r.cells]
                lines.append(" | ".join(cells))
            lines.append("[/表格]")
    with open(out, 'w', encoding='utf-8') as fh:
        fh.write("\n".join(lines))
    print(f"{name}\t段落/行数={len(lines)}\t-> {out}")
