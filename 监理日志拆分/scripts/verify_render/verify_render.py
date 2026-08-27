# -*- coding: utf-8 -*-
"""渲染实证：docx → PDF（WPS COM）→ 页序分析（区域首页奇偶 + 纸张划分）。
用法: python verify_render.py <docx_path>
依赖: pywin32 (pip install pywin32), pypdf
说明: 正反打印不混纸的判定标准 = 每个区域首页必须落在奇数页（纸正面）。
"""
import os, sys
import win32com.client
from pypdf import PdfReader


def convert(docx_path, pdf_path):
    wps = None
    try:
        wps = win32com.client.Dispatch("KWPS.Application")
        wps.Visible = False
        doc = wps.Documents.Open(docx_path, False, True)
        doc.ExportAsFixedFormat(pdf_path, 17)  # 17 = wdExportFormatPDF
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


def analyze(pdf_path):
    reader = PdfReader(pdf_path)
    n = len(reader.pages)
    print('总页数: %d' % n)
    print()
    print('=== 物理页序 ===')
    homes = []  # (页码, 区域)
    for i, page in enumerate(reader.pages):
        text = (page.extract_text() or '').strip()
        lines = [l.strip() for l in text.split('\n') if l.strip()]
        head = lines[0][:26] if lines else '(空)'
        pno = i + 1
        # 区域首页判定：页首含「监理日报」标题
        if '监理日报' in head:
            # 签名行定位：全文找含「监理工程师」的行（标题第二行是气象，不是签名）
            sig = ''
            for ln in lines:
                if '监理工程师' in ln:
                    sig = ln
                    break
            if '8-3' in sig or '8-4' in sig or '8-5' in sig:
                reg = '区域3'
            elif '8-1' in sig or '8-2' in sig:
                reg = '区域2'
            else:
                reg = '区域1'
            homes.append((pno, reg))
            print('页%d[%s] 区域首页=%s | %s / %s' % (pno, '奇' if pno % 2 == 1 else '偶', reg, head, sig[:30]))
        else:
            print('页%d[%s] 延续/空白: %s' % (pno, '奇' if pno % 2 == 1 else '偶', head))
    print()
    print('=== 判定 ===')
    bad = []
    for pno, reg in homes:
        if pno % 2 == 0:
            bad.append('%s 首页在偶数页(第%d页)→会打到纸背面' % (reg, pno))
    if not homes:
        print('未识别到任何区域首页（标题非"监理日报"？）')
        return False
    print('区域首页页码: %s' % ', '.join('%s@%d' % (r, p) for p, r in homes))
    if bad:
        print('** 混纸风险 **')
        for b in bad:
            print('  -', b)
        return False
    print('全部区域首页位于奇数页（纸正面）→ 双面打印不混纸 ✓')
    return True


if __name__ == '__main__':
    docx_path = sys.argv[1]
    pdf_path = docx_path.rsplit('.', 1)[0] + '_render.pdf'
    print('转换:', docx_path)
    r = convert(docx_path, pdf_path)
    if r is not True:
        print('转换失败:', r)
        sys.exit(1)
    print('PDF:', pdf_path)
    ok = analyze(pdf_path)
    sys.exit(0 if ok else 2)
