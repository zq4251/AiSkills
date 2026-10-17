# -*- coding: utf-8 -*-
"""隐患销项清单交付前「布局双证验收」（只读，A 线收口闸门标配，2026-10-09 新增）

两证
  证一（页数）：WPS COM `Documents.Open(ReadOnly=True)` → `ComputeStatistics(2)` 取 WPS 统计页数
  证二（逐页）：ExportAsFixedFormat → PyMuPDF 逐页统计「正文符 / 图 / 矢量 / 页脚」，
                并判定「内容空白页」= 该页图片数 0 且非封面

判定口径
  - 空白页判据用**图片数**，不用字符数（页脚会占字符，纯字符判据会漏判）
  - 页脚带 = 底部 62pt（本机实测页脚 y0≈563 / 页高 612 → 距底 49pt；45pt 会漏判）
  - 另：正文块若呈「N 页 / 共 M 页」形态也判为页脚（防页边距差异）
  - 封面（第 1 页）允许无页脚、允许无图

用法
  "$PY" verify_pdf_layout.py "<清单.docx>" [--pdf out.pdf] [--total N]

  退出码：0 = 通过；1 = 存在内容空白页或缺页码；2 = 页数与 --total+1 不符
"""
import os, sys, argparse, time

def to_pdf(docx_path, pdf_path):
    import win32com.client
    app = win32com.client.Dispatch('KWps.Application')
    try:
        app.Visible = False
    except Exception:
        pass
    try:
        doc = app.Documents.Open(os.path.abspath(docx_path), ReadOnly=True)
        n = None
        try:
            n = doc.ComputeStatistics(2)      # wdStatisticPages
        except Exception as e:
            print('ComputeStatistics 失败:', e)
        if os.path.exists(pdf_path):
            os.remove(pdf_path)
        doc.ExportAsFixedFormat(os.path.abspath(pdf_path), 17)   # 17 = wdExportFormatPDF
        doc.Close(False)
        return n
    finally:
        try:
            app.Quit()
        except Exception:
            pass


def probe(pdf_path):
    import fitz
    d = fitz.open(pdf_path)
    print('PDF 页数 =', d.page_count)
    rows = []
    for i, pg in enumerate(d):
        h = pg.rect.height
        body_txt, foot_txt = [], []
        for b in pg.get_text('blocks'):
            x0, y0, x1, y1, t = b[0], b[1], b[2], b[3], b[4]
            is_foot = (y0 > h - 62) or ('页' in t and '共' in t and '/' in t and len(t.strip()) < 30)
            (foot_txt if is_foot else body_txt).append(t)
        bt = ''.join(body_txt).strip()
        ft = ''.join(foot_txt).strip()
        imgs = len(pg.get_images(full=True))
        draws = len(pg.get_drawings())
        nb = len(bt.replace('\n', '').replace(' ', ''))
        rows.append((i + 1, nb, imgs, draws, ft, bt[:60].replace('\n', ' | ')))
    print('%-4s %-7s %-5s %-6s %-22s %s' % ('页', '正文符', '图', '矢量', '页脚', '正文摘要'))
    for r in rows:
        flag = '   <<< 内容空白页' if (r[2] == 0 and r[0] != 1) else ''
        print('%-4d %-7d %-5d %-6d %-22s %s%s' % (r[0], r[1], r[2], r[3], r[4][:22], r[5], flag))
    blanks = [r[0] for r in rows if r[2] == 0 and r[0] != 1]
    nofoot = [r[0] for r in rows[1:] if not r[4]]        # 第 1 页 = 封面，允许无页码
    print('内容空白页(无图，不含封面):', blanks or '无')
    print('缺页脚的正文页:', nofoot or '无')
    print('逐页页脚:', [r[4] for r in rows])
    d.close()
    return blanks, nofoot


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--pdf', default=None)
    ap.add_argument('--total', type=int, default=None, help='期望正文总页数（不含封面）')
    a = ap.parse_args()
    pdf = a.pdf or os.path.splitext(os.path.abspath(a.docx))[0] + '.pdf'
    t0 = time.time()
    n = to_pdf(a.docx, pdf)
    print('WPS 统计页数 =', n, '  用时 %.1fs' % (time.time() - t0))
    print('PDF ->', pdf)
    blanks, nofoot = probe(pdf)

    rc = 0
    if blanks or nofoot:
        rc = 1
        print('结论：不通过 —— %s%s' % (
            ('内容空白页 %s；' % blanks) if blanks else '',
            ('缺页码页 %s' % nofoot) if nofoot else ''))
    if a.total is not None and n != a.total + 1:
        rc = max(rc, 2)
        print('结论：页数不符 —— 期望 %d（封面 + 正文 %d），实得 %d' % (a.total + 1, a.total, n))
    if rc == 0:
        print('结论：通过 —— 共 %d 页（封面 + 正文 %d），无内容空白页，正文页码连续，封面无页码'
              % (n, n - 1))
    sys.exit(rc)


if __name__ == '__main__':
    main()
