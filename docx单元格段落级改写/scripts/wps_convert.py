# -*- coding: utf-8 -*-
"""WPS COM 格式转换 / 另存：python com_conv.py <src> <dst> <doc|docx>"""
import sys, os
import win32com.client as win32

src, dst, kind = sys.argv[1], sys.argv[2], sys.argv[3]
fmt = 16 if kind == 'docx' else 0   # 16=wdFormatDocumentDefault(.docx)  0=wdFormatDocument(.doc)

app = win32.Dispatch("Kwps.Application")
app.Visible = False
try: app.DisplayAlerts = 0
except Exception: pass
doc = app.Documents.Open(src, ReadOnly=False, AddToRecentFiles=False)
try:
    doc.SaveAs(dst, FileFormat=fmt)
    print("saved:", dst, os.path.getsize(dst))
finally:
    doc.Close(False)
    try: app.Quit()
    except Exception: pass
