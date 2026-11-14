# -*- coding: utf-8 -*-
"""扫描件彩色自检闸门（skill: 扫描件合并 · G4 的手工复核版）

判据
----
  颜色空间 DeviceGray          → 真灰度（PDF24 / Ghostscript 转灰的典型症状）→ 失败
  RGB 容器但 maxdiff = 0       → 该页本身无彩色内容（无印章、纯黑字），不算失败
  maxdiff > 60                 → 彩色

用法
----
  python check_pdf_color.py <文件或目录> [...]
退出码：0 = 全部通过；1 = 存在真灰度页；2 = 参数缺失
"""
import glob
import os
import sys

import numpy as np
import pymupdf


def page_score(page, dpi=72):
    pix = page.get_pixmap(dpi=dpi)
    a = np.frombuffer(pix.samples, dtype="uint8").reshape(pix.height, pix.width, pix.n)
    a = a[:, :, :3].astype("int16")
    dif = a.max(axis=2) - a.min(axis=2)
    return int(dif.max()), float((dif > 40).mean() * 100)


def check(path):
    doc = pymupdf.open(path)
    print("=" * 70)
    print("%s | 页数 %d | %.0f KB" % (os.path.basename(path), doc.page_count,
                                      os.path.getsize(path) / 1024))
    bad = 0
    for i, page in enumerate(doc):
        cs = []
        for im in page.get_images(full=True):
            pi = pymupdf.Pixmap(doc, im[0])
            cs.append(pi.colorspace.name if pi.colorspace else "?")
        md, ratio = page_score(page)
        is_rgb = any("RGB" in c for c in cs)
        if not cs:
            tag = "无位图"          # 纯文字/矢量页，不参与彩色判定
        elif md > 60:
            tag = "彩色"
        elif is_rgb:
            tag = "RGB无彩色"
        else:
            tag = "真灰度"
            bad += 1
        print("  p%-2d %-9s maxdiff=%-4d 彩色像素=%5.2f%%  颜色空间=%s"
              % (i + 1, tag, md, ratio, ",".join(sorted(set(cs))) or "无图"))
    doc.close()
    return bad


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    files = []
    for a in sys.argv[1:]:
        if os.path.isdir(a):
            files += sorted(glob.glob(os.path.join(a, "*.pdf")))
        else:
            files.append(a)
    bad = sum(check(f) for f in files if f.lower().endswith(".pdf"))
    print("=" * 70)
    print("结论：" + ("全部通过（无真灰度页）" if bad == 0
                    else "存在 %d 页真灰度 —— 查扫描仪色彩模式与 PDF24「格式选项→颜色模式」" % bad))
    return 0 if bad == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
