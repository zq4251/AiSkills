# -*- coding: utf-8 -*-
"""用 WPS COM 将 docx 导出 PDF，实证物理页序"""
import sys, os, time
import win32com.client

def convert(docx_path, pdf_path):
    wps = None
    try:
        wps = win32com.client.Dispatch("KWPS.Application")
        wps.Visible = False
        # 打开文档（只读）
        doc = wps.Documents.Open(docx_path, False, True)
        # ExportAsFixedFormat: OutputFileName, ExportFormat=17(PDF)
        doc.ExportAsFixedFormat(pdf_path, 17)
        doc.Close(False)
        return True
    except Exception as e:
        return 'ERR: %s' % e
    finally:
        if wps is not None:
            try:
                wps.Quit()
            except Exception:
                pass

if __name__ == '__main__':
    docx_path = sys.argv[1]
    pdf_path = sys.argv[2]
    r = convert(docx_path, pdf_path)
    print('转换结果:', r)
    if r is True and os.path.exists(pdf_path):
        print('PDF 生成:', pdf_path, os.path.getsize(pdf_path), 'bytes')
