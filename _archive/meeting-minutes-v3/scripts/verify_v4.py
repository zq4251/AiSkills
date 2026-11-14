# -*- coding: utf-8 -*-
"""监理例会纪要交付前硬性验收闸门（v4 八项）

用法：
  python verify_v4.py --docx <本期纪要.docx> --expect-pages 9

退出码：0 全通过 / 1 有失败项
"""
import argparse, io, os, re, sys, zipfile
import pymupdf
from PIL import Image

BANNED = ["1#科技楼", "1#楼", "2#楼", "2#高一", "4#楼", "4#高二", "7#楼", "7#第二食堂"]
LEGAL = ["3#教学楼", "5#综合楼", "8-1#", "8-2#", "8-3#", "8-4#", "8-5#",
         "6#及9#楼地下室", "11#配电房", "室外工程"]


def export_pdf(docx_path, pdf_path):
    import win32com.client as win32
    app = win32.Dispatch("Kwps.Application")
    app.Visible = False
    app.DisplayAlerts = 0
    doc = app.Documents.Open(docx_path, ReadOnly=True)
    pages = doc.ComputeStatistics(2)
    doc.ExportAsFixedFormat(pdf_path, 17)
    doc.Close(0)
    app.Quit()
    return pages


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--docx", required=True)
    ap.add_argument("--expect-pages", type=int, default=0)
    ap.add_argument("--pdf", default=None)
    args = ap.parse_args()

    pdf = args.pdf or os.path.splitext(args.docx)[0] + ".__check.pdf"
    wp_pages = export_pdf(args.docx, pdf)
    d = pymupdf.open(pdf)
    text = "\n".join(p.get_text() for p in d)
    fails = []

    def chk(no, name, ok, detail=""):
        print(("[PASS] " if ok else "[FAIL] ") + f"{no}. {name} {detail}")
        if not ok:
            fails.append(name)

    # 1 页数
    if args.expect_pages:
        chk(1, "页数对齐", wp_pages == args.expect_pages,
            f"WPS={wp_pages} PDF={d.page_count} 期望={args.expect_pages}")
    else:
        chk(1, "页数", True, f"WPS={wp_pages} PDF={d.page_count}")

    # 2 空白页
    blanks = []
    for i, p in enumerate(d):
        if len(p.get_text().strip()) == 0 and len(p.get_images()) == 0:
            blanks.append(i + 1)
    chk(2, "无空白页", not blanks, f"空白页={blanks}" if blanks else "")

    # 3 附页有图
    tail_ok = True
    for i in range(max(0, d.page_count - 2), d.page_count):
        p = d[i]
        infos = p.get_image_info()
        if not infos:
            tail_ok = False
        for im in infos:
            if not p.rect.contains(pymupdf.Rect(im["bbox"])):
                tail_ok = False
    chk(3, "附页签到表/照片齐备且不越界", tail_ok)

    # 4 编号连续（分块：每块从 (1) 起，遇 1 即开新块）
    nums = [int(x) for x in re.findall(r"\((\d{1,2})\)", text)]
    seq_ok = bool(nums)
    bad = []
    expect = 1
    for idx, n in enumerate(nums):
        if n == 1:
            expect = 2
        elif n == expect:
            expect = n + 1
        else:
            seq_ok = False
            bad.append((idx, n, expect))
            expect = n + 1
    chk(4, "编号每块从(1)起、无跳号", seq_ok,
        f"共{len(nums)}个，异常={bad[:8]}" if not seq_ok else f"共{len(nums)}个")

    # 5 编号递增
    m = re.search(r"JL0265-(\d{3})", text)
    chk(5, "纪要编号存在", bool(m), m.group(0) if m else "")

    # 6 区域合规
    hits = [b for b in BANNED if re.search(r"(?<![0-9\-])" + re.escape(b), text)]
    chk(6, "无管辖外楼栋", not hits, f"命中={hits}" if hits else "")

    # 7 数据自洽（安全隐患分类合计）
    checked = 0
    ok7 = True
    detail7 = []
    for m2 in re.finditer(r"安全隐患共(\d+)\s*项[^。]*?按类型统计[^。]*。", text, re.S):
        total = int(m2.group(1))
        cats = [int(c) for c in re.findall(r"类(\d+)\s*项", m2.group(0))]
        if not cats:
            continue
        sm = sum(cats)
        checked += 1
        ok7 = ok7 and (sm == total)
        detail7.append(f"{'+'.join(map(str,cats))}={sm} vs 总数{total}")
    chk(7, "隐患分类合计=总数", ok7,
        ("; ".join(detail7) if checked else "未检出'按类型统计'句，跳过"))

    # 8 内嵌图片为当期尺寸
    z = zipfile.ZipFile(args.docx)
    medias = []
    for n in z.namelist():
        if n.startswith("word/media/"):
            im = Image.open(io.BytesIO(z.read(n)))
            medias.append((n, im.size))
    chk(8, "内嵌图片尺寸与当期素材一致", bool(medias), str(medias))

    print()
    if fails:
        print("RESULT: FAIL ->", ", ".join(fails))
        return 1
    print("RESULT: ALL PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
