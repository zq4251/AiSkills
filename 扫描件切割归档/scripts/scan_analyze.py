#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""扫描件批量分析：空白页判定 + 页面指纹 + 缩略图 + 联系表 + 编号区裁切。

只做机械计算，不识别任何内容。判编号请读 编号区/*.png。

用法：
    python -P scan_analyze.py <源PDF> --workdir <工作目录> [选项]

输出（全部落在 --workdir）：
    pages.json        每页尺寸/ink%/std/md5/blank
    thumbs/P01.png…   110dpi 缩略图
    联系表_N.png      非空白页总览（供人目视）
    编号区/P01_top.png 顶部 0–28% 裁切 +1.6 倍（供读编号）
"""
import argparse
import hashlib
import io
import json
import os
import sys

try:
    import fitz  # PyMuPDF
    import numpy as np
    from PIL import Image, ImageDraw, ImageFont
except ImportError as e:
    sys.exit("缺少依赖：%s\n请先安装 PyMuPDF / Pillow / numpy" % e)


def to_bits(hexstr):
    return bin(int(hexstr, 16))[2:].zfill(len(hexstr) * 4)


def hamming(h1, h2):
    return sum(a != b for a, b in zip(to_bits(h1), to_bits(h2)))


def ahash(img, s=16):
    g = img.convert("L").resize((s, s), Image.LANCZOS)
    a = np.asarray(g, dtype=np.float32)
    return "".join("%x" % v for v in np.packbits((a > a.mean()).flatten()))


def dhash(img, s=16):
    g = img.convert("L").resize((s + 1, s), Image.LANCZOS)
    a = np.asarray(g, dtype=np.float32)
    return "".join("%x" % v for v in np.packbits((a[:, 1:] > a[:, :-1]).flatten()))


def font(size):
    for p in ("C:/Windows/Fonts/msyhbd.ttc", "C:/Windows/Fonts/msyh.ttc",
              "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"):
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size)
            except OSError:
                continue
    return ImageFont.load_default()


def main():
    ap = argparse.ArgumentParser(description="扫描件批量分析")
    ap.add_argument("source", help="源 PDF 绝对路径")
    ap.add_argument("--workdir", required=True, help="分析产物目录")
    ap.add_argument("--thumb-dpi", type=int, default=110, help="缩略图 dpi，默认 110")
    ap.add_argument("--ink-dpi", type=int, default=100, help="空白判定渲染 dpi，默认 100")
    ap.add_argument("--ink-threshold", type=float, default=0.05,
                    help="空白判定阈值(百分比)，默认 0.05 表示非白像素占比 0.05%%")
    ap.add_argument("--hash-threshold", type=int, default=20,
                    help="aHash/dHash 汉明距离初筛阈值(满分 256)，默认 20")
    ap.add_argument("--sheet-cols", type=int, default=6, help="联系表列数，默认 6")
    ap.add_argument("--sheet-per", type=int, default=24, help="每张联系表页数，默认 24")
    ap.add_argument("--top-ratio", type=float, default=0.28, help="编号区裁切高度比例，默认 0.28")
    ap.add_argument("--top-zoom", type=float, default=1.6, help="编号区放大倍数，默认 1.6")
    args = ap.parse_args()

    if not os.path.exists(args.source):
        sys.exit("源文件不存在：%s" % args.source)

    work = args.workdir
    tdir = os.path.join(work, "thumbs")
    ndir = os.path.join(work, "编号区")
    for d in (work, tdir, ndir):
        os.makedirs(d, exist_ok=True)

    doc = fitz.open(args.source)
    meta = doc.metadata or {}
    rows = []
    for i, pg in enumerate(doc):
        n = i + 1
        imgs = pg.get_images(full=True)
        if imgs:
            raw = doc.extract_image(imgs[0][0])
            im = Image.open(io.BytesIO(raw["image"]))
            w, h = im.size
            md5 = hashlib.md5(raw["image"]).hexdigest()
            kb = round(len(raw["image"]) / 1024.0, 1)
            ah, dh = ahash(im), dhash(im)
        else:
            w, h, md5, ah, dh, kb = 0, 0, "", "", "", 0.0
        pm = pg.get_pixmap(dpi=args.ink_dpi, colorspace=fitz.csGRAY)
        arr = np.frombuffer(pm.samples, dtype=np.uint8).reshape(pm.height, pm.width)
        ink = float((arr < 200).mean()) * 100.0
        rows.append(dict(page=n, w=w, h=h, kb=kb, ink=round(ink, 3),
                         std=round(float(arr.std()), 1), md5=md5[:12],
                         ah=ah, dh=dh, blank=ink < args.ink_threshold))

        th = pg.get_pixmap(dpi=args.thumb_dpi)
        timg = Image.frombytes("RGB", (th.width, th.height), th.samples)
        timg.save(os.path.join(tdir, "P%02d.png" % n))
        c = timg.crop((0, 0, timg.width, max(1, int(timg.height * args.top_ratio))))
        c = c.resize((int(c.width * args.top_zoom), int(c.height * args.top_zoom)), Image.LANCZOS)
        c.save(os.path.join(ndir, "P%02d_top.png" % n))
    doc.close()

    blanks = [r["page"] for r in rows if r["blank"]]
    kept = [r for r in rows if not r["blank"]]

    # 重复候选（仅初筛，绝不能据此删页）
    dups = []
    for a in range(len(kept)):
        for b in range(a + 1, len(kept)):
            x, y = kept[a], kept[b]
            if not x["ah"] or not y["ah"]:
                continue
            da, dd = hamming(x["ah"], y["ah"]), hamming(x["dh"], y["dh"])
            if da <= args.hash_threshold or dd <= args.hash_threshold:
                dups.append(dict(a=x["page"], b=y["page"], ahash_dist=da, dhash_dist=dd))
    dups.sort(key=lambda d: min(d["ahash_dist"], d["dhash_dist"]))

    report = dict(source=os.path.abspath(args.source),
                  producer=meta.get("producer"), creator=meta.get("creator"),
                  page_count=len(rows),
                  ink_threshold_pct=args.ink_threshold,
                  blank_pages=blanks,
                  pages=[{k: r[k] for k in ("page", "w", "h", "ink", "std", "md5", "blank")}
                         for r in rows],
                  dup_candidates=dups)
    with open(os.path.join(work, "pages.json"), "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)

    # 联系人目视用总览
    fnt = font(30)
    TW = 370
    for idx in range(0, len(kept), args.sheet_per):
        chunk = kept[idx: idx + args.sheet_per]
        ims = []
        for r in chunk:
            im = Image.open(os.path.join(tdir, "P%02d.png" % r["page"]))
            ims.append(("P%02d" % r["page"], im.resize((TW, int(TW * im.height / im.width)), Image.LANCZOS)))
        if not ims:
            continue
        th, lbl, pad = ims[0][1].height, 46, 12
        cols = args.sheet_cols
        nrow = (len(ims) + cols - 1) // cols
        sheet = Image.new("RGB", (cols * (TW + pad) + pad, nrow * (th + lbl + pad) + pad), "white")
        dr = ImageDraw.Draw(sheet)
        for k, (nm, im) in enumerate(ims):
            r_, c_ = divmod(k, cols)
            x, y = pad + c_ * (TW + pad), pad + r_ * (th + lbl + pad)
            sheet.paste(im, (x, y + lbl))
            dr.rectangle([x - 1, y + lbl - 1, x + TW, y + lbl + th], outline=(180, 180, 180))
            dr.text((x + 4, y + 6), nm, font=fnt, fill=(200, 0, 0))
        sheet.save(os.path.join(work, "联系表_%d.png" % (idx // args.sheet_per + 1)))

    # 控制台
    print("源：%s" % os.path.basename(args.source))
    print("设备：%s / %s" % (meta.get("producer"), meta.get("creator")))
    print("总页数 %d   尺寸 %s" % (len(rows), "%dx%d" % (rows[0]["w"], rows[0]["h"]) if rows else "-"))
    print("\n%-4s %8s %8s %6s %-8s %s" % ("页", "KB", "ink%", "std", "md5", "判定"))
    for r in rows:
        print("%-4d %8.1f %8.3f %6.1f %-8s %s" % (r["page"], r["kb"], r["ink"], r["std"], r["md5"],
                                                "空白" if r["blank"] else ""))
    print("\n空白页 %d 张：%s" % (len(blanks), blanks if blanks else "无"))
    print("有效页 %d 张" % len(kept))
    if dups:
        print("\n近似重复候选（仅初筛，须靠编号文字确认，勿直接删）：")
        for d in dups[:15]:
            print("  P%02d vs P%02d  aHash=%d  dHash=%d" % (d["a"], d["b"], d["ahash_dist"], d["dhash_dist"]))
        if len(dups) > 15:
            print("  …共 %d 组" % len(dups))
    else:
        print("\n近似重复候选：无")
    print("\n产物：%s" % os.path.abspath(work))


if __name__ == "__main__":
    main()
