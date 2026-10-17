# -*- coding: utf-8 -*-
"""用 WPS COM 对比两版文档的版式属性（页面设置 / 表格 / 列宽 / 边框）"""
import sys, json, win32com.client as win32

def info(path):
    app = win32.Dispatch("Kwps.Application")
    app.Visible = False
    try: app.DisplayAlerts = 0
    except Exception: pass
    doc = app.Documents.Open(path, ReadOnly=True, AddToRecentFiles=False)
    out = {}
    try:
        ps = doc.Sections(1).PageSetup
        out['page'] = dict(w=round(ps.PageWidth,1), h=round(ps.PageHeight,1), orient=ps.Orientation,
                           lm=round(ps.LeftMargin,1), rm=round(ps.RightMargin,1),
                           tm=round(ps.TopMargin,1), bm=round(ps.BottomMargin,1))
    except Exception as e:
        out['page'] = 'ERR %s' % e
    out['sections'] = doc.Sections.Count
    out['tables'] = doc.Tables.Count
    ti = []
    for i in range(1, doc.Tables.Count + 1):
        t = doc.Tables(i)
        rec = dict(rows=t.Rows.Count, cols=t.Columns.Count)
        try:
            rec['prefW'] = round(t.PreferredWidth, 1)
        except Exception: pass
        try:
            rec['colW'] = [round(t.Columns(j).Width, 1) for j in range(1, t.Columns.Count + 1)]
        except Exception as e:
            rec['colW'] = 'ERR'
        try:
            rec['border'] = t.Borders(1).LineStyle  # wdBorderLeft
        except Exception: pass
        try:
            rec['rowH1'] = round(t.Rows(1).Height, 1)
        except Exception: pass
        ti.append(rec)
    out['tinfo'] = ti
    doc.Close(False)
    try: app.Quit()
    except Exception: pass
    return out

A, B = sys.argv[1], sys.argv[2]
a, b = info(A), info(B)
print("=== 原文件 ==="); print(json.dumps(a, ensure_ascii=False, indent=1))
print("=== 新文件 ==="); print(json.dumps(b, ensure_ascii=False, indent=1))
print("=== 差异 ===")
if a.get('page') != b.get('page'): print("页面设置不同:", a.get('page'), '->', b.get('page'))
if a['tables'] != b['tables']: print("表格数不同:", a['tables'], b['tables'])
for i in range(min(len(a['tinfo']), len(b['tinfo']))):
    x, y = a['tinfo'][i], b['tinfo'][i]
    if x.get('colW') != y.get('colW'): print("表%d 列宽不同:\n  原 %s\n  新 %s" % (i+1, x.get('colW'), y.get('colW')))
    if x.get('prefW') != y.get('prefW'): print("表%d 首选宽度不同: %s -> %s" % (i+1, x.get('prefW'), y.get('prefW')))
    if x.get('border') != y.get('border'): print("表%d 左边框线型不同: %s -> %s" % (i+1, x.get('border'), y.get('border')))
    if x.get('rowH1') != y.get('rowH1'): print("表%d 首行行高不同: %s -> %s" % (i+1, x.get('rowH1'), y.get('rowH1')))
print("(以上无输出即一致)")
