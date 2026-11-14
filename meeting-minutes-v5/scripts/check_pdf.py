# -*- coding: utf-8 -*-
"""空白页与页码核验（生成临时 PDF，核验后自动删除，不留产物）

设计说明：例会纪要交付物**只有 docx**，不产出 PDF。
但空白页与页码只能渲染后逐页判断，故内部生成临时 PDF 于系统临时目录，
核验结束即删除。确需保留时加 --keep。

用法：
  python check_pdf.py --target "纪要037.docx"
  python check_pdf.py --target "纪要037.docx" --keep
退出码 0=通过 / 1=有空白页或缺页码
"""
import argparse, os, shutil, sys, tempfile, time


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--target", required=True)
    ap.add_argument("--keep", action="store_true", help="保留临时 PDF（默认核验后删除）")
    a = ap.parse_args()

    doc_path = os.path.abspath(a.target)
    tmpdir = tempfile.mkdtemp(prefix="mmchk_")
    pdf = os.path.join(tmpdir, "check.pdf")

    try:
        import win32com.client as wc
        app = wc.Dispatch("Kwps.Application")
        app.Visible = False
        try:
            app.DisplayAlerts = 0
        except Exception:
            pass
        d = app.Documents.Open(doc_path, ReadOnly=True)
        try:
            d.Fields.Update()
        except Exception:
            pass
        d.ExportAsFixedFormat(pdf, 17)
        try:
            wps_pages = d.ComputeStatistics(2)
        except Exception:
            wps_pages = -1
        d.Close(False)
        app.Quit()
        time.sleep(1)
    except Exception as e:
        shutil.rmtree(tmpdir, ignore_errors=True)
        print("WPS 导出失败：", e)
        sys.exit(1)

    try:
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz

        doc = fitz.open(pdf)
        blank, nopage = [], []
        for i, pg in enumerate(doc):
            r = pg.rect
            foot = pg.get_text("text", clip=fitz.Rect(0, r.y1 - 62, r.x1, r.y1)).strip()
            txt = pg.get_text().strip()
            imgs = len(pg.get_images())
            if len(txt) < 20 and imgs == 0 and i > 0:
                blank.append(i + 1)
            if not foot:
                nopage.append(i + 1)
            print(f"  P{i+1}: 图{imgs} 页脚[{foot}]")
        n_pdf = doc.page_count
        doc.close()
    finally:
        if a.keep:
            keep_to = os.path.join(os.path.dirname(doc_path), "_check.pdf")
            shutil.copy2(pdf, keep_to)
            print(f"\n临时 PDF 已保留：{keep_to}")
        shutil.rmtree(tmpdir, ignore_errors=True)

    print(f"\nWPS 统计页数 {wps_pages} / PDF 页数 {n_pdf}")
    print(f"空白页：{blank or '无'}")
    print(f"缺页码：{nopage or '无'}")
    ok = not blank and not nopage and wps_pages == n_pdf
    print("=== 结论：", "通过" if ok else "不通过", "===")
    if not a.keep:
        print("（临时 PDF 已删除；交付物仅 docx）")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
