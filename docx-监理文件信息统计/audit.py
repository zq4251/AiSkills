#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""docx 文件信息统计（只读，不改文件）。
统计：页面方向/尺寸、边距、表格数/各表宽度/布局、图片数/尺寸分布、段落/字数。
用法：python audit.py <file.docx>
"""
import sys
import os
import datetime
from docx import Document
from docx.oxml.ns import qn

EMU_PER_CM = 360000.0
TWIPS_PER_CM = 567.0


def emu_to_cm(v):
    if v is None:
        return None
    return round(v / EMU_PER_CM, 2)


def main(path):
    if not os.path.exists(path):
        print("FILE NOT FOUND:", path)
        return 1
    doc = Document(path)
    print("=" * 64)
    print("DOCX 文件信息统计报告（只读）")
    print("=" * 64)
    print(f"文件路径 : {path}")
    sz = os.path.getsize(path)
    print(f"文件大小 : {sz/1024:.1f} KB ({sz} bytes)")
    mt = os.path.getmtime(path)
    print(f"修改时间 : {datetime.datetime.fromtimestamp(mt).strftime('%Y-%m-%d %H:%M:%S')}")

    # ---- 页面 ----
    sec = doc.sections[0]
    pw = emu_to_cm(sec.page_width)
    ph = emu_to_cm(sec.page_height)
    orient = "横向 Landscape" if pw > ph else "纵向 Portrait"
    short, long = (pw, ph) if pw < ph else (ph, pw)
    ml = emu_to_cm(sec.left_margin)
    mr = emu_to_cm(sec.right_margin)
    mt2 = emu_to_cm(sec.top_margin)
    mb = emu_to_cm(sec.bottom_margin)
    usable = pw - ml - mr  # 文字可用宽始终=页宽-左右边距，与方向无关
    print(f"\n[页面] 方向: {orient}")
    print(f"  页面尺寸: 宽 {pw} cm × 高 {ph} cm（短边 {short} / 长边 {long}）")
    print(f"  边距 L{ml} R{mr} T{mt2} B{mb} cm；可用宽 ≈ {round(usable, 2)} cm")

    # ---- 表格 ----
    tables = doc.tables
    print(f"\n[表格] 数量: {len(tables)}")
    widths = set()
    for i, t in enumerate(tables):
        tblPr = t._tbl.tblPr
        tw = tblPr.find(qn('w:tblW'))
        wval = wtype = None
        if tw is not None:
            wtype = tw.get(qn('w:type'))
            wval = tw.get(qn('w:w'))
        wcm = None
        if wval is not None:
            try:
                wcm = round(int(wval) / TWIPS_PER_CM, 2)
            except ValueError:
                pass
        layout = tblPr.find(qn('w:tblLayout'))
        ltype = layout.get(qn('w:type')) if layout is not None else None
        rows = len(t.rows)
        cols = len(t.columns) if t.columns else 0
        print(f"  #{i}: 宽={wcm} cm (type={wtype}) 布局={ltype} 行={rows} 列={cols}")
        if wcm is not None:
            widths.add(round(wcm, 2))
    print(f"  表格宽度集合: {sorted(widths)} -> 一致={'是' if len(widths) <= 1 else '否'}")

    # ---- 图片 ----
    inline = 0
    dims = []
    for shape in doc.inline_shapes:
        inline += 1
        w = emu_to_cm(shape.width)
        h = emu_to_cm(shape.height)
        dims.append((w, h))
    body = doc.element.body
    floating = len(body.findall('.//' + qn('wp:anchor')))
    total = inline + floating
    print(f"\n[图片] 嵌入型(inline): {inline}；浮动型(floating): {floating}；合计: {total}")
    if dims:
        ws = [d[0] for d in dims]
        hs = [d[1] for d in dims]
        print(f"  宽度范围: {min(ws)} ~ {max(ws)} cm")
        print(f"  高度范围: {min(hs)} ~ {max(hs)} cm")
        print(f"  首张尺寸: 宽{dims[0][0]} × 高{dims[0][1]} cm")
        uniq = set((round(w, 2), round(h, 2)) for w, h in dims)
        print(f"  不同尺寸种类: {len(uniq)}")
        for u in sorted(uniq):
            cnt = sum(1 for d in dims if round(d[0], 2) == u[0] and round(d[1], 2) == u[1])
            print(f"    {u[0]} × {u[1]} cm  × {cnt} 张")

    # ---- 文本 ----
    paras = doc.paragraphs
    print(f"\n[文本] 段落数: {len(paras)}")
    full = "\n".join(p.text for p in paras)
    print(f"  字符数(含空白): {len(full)}")
    cjk = sum(1 for c in full if '一' <= c <= '鿿')
    print(f"  中文字符数: {cjk}")

    print("\n" + "=" * 64)
    print("报告结束")
    return 0


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python audit.py <file.docx>")
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
