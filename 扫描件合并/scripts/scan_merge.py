# -*- coding: utf-8 -*-
"""扫描页 + 电子页 合并引擎（skill: 扫描件合并）

设计原则
--------
1. 扫描页一律 contain-fit 到 A4（不裁切、不拉伸）；电子页原样搬运。
2. 绝不从「灰度 PDF」取扫描页 —— 若来源页内嵌图为 DeviceGray，G4 闸门硬失败。
3. 不覆盖既有成品：默认另存 _v2/_v3；--force 时先备份再覆盖。
4. 全流程机器断言（G1–G6），任一失败退出码 1，不做"看起来没问题"的交付。

用法
----
  python scan_merge.py --job job.json [--dry-run] [--force] [--report 报告.md]
  python scan_merge.py --probe 文件.pdf          # 只探查：页数 / 颜色空间 / 饱和度

job.json
--------
{
  "output_dir": "C:/.../2026年10月24日扫描件",
  "a4": true,
  "jobs": [
    {
      "name": "处罚单054.pdf",
      "expect_pages": 2,
      "segments": [
        {"type": "image", "path": "C:/.../盖章页.jpg", "label": "HSEZ-FKTZ[054] p1"},
        {"type": "pdf",   "path": "C:/.../CF054.pdf", "from": 2, "to": 2}
      ]
    }
  ]
}

segments 按书写顺序决定页序；type 取值：
  image —— 图片文件（JPG/PNG），铺 A4
  scan  —— 扫描 PDF 的指定页（1 基），铺 A4
  pdf   —— 电子 PDF 的页区间（1 基，闭区间），原尺寸搬运
"""
import argparse
import json
import os
import shutil
import sys
import time

import pymupdf

A4_W, A4_H = 595.0, 842.0
TOL = 1.0  # 页尺寸容差 pt


# ---------------------------------------------------------------- 基础工具
def fit_rect(w, h, W=A4_W, H=A4_H):
    """等比装进 W×H 并居中（contain-fit，绝不裁切）。"""
    s = min(W / w, H / h)
    nw, nh = w * s, h * s
    return pymupdf.Rect((W - nw) / 2, (H - nh) / 2, (W + nw) / 2, (H + nh) / 2)


def image_size(path):
    from PIL import Image
    with Image.open(path) as im:
        return im.size


def page_maxdiff(page, dpi=72):
    """页面渲染后 RGB 通道最大差：>60 视为彩色；0 = 画面无任何彩色。"""
    import numpy as np
    pix = page.get_pixmap(dpi=dpi)
    a = np.frombuffer(pix.samples, dtype="uint8").reshape(pix.height, pix.width, pix.n)
    a = a[:, :, :3].astype("int16")
    dif = a.max(axis=2) - a.min(axis=2)
    return int(dif.max())


def page_colorspaces(doc, page):
    out = []
    for im in page.get_images(full=True):
        pi = pymupdf.Pixmap(doc, im[0])
        out.append(pi.colorspace.name if pi.colorspace else "?")
    return out


# ---------------------------------------------------------------- 合并
def build(job, out_dir, a4=True, dry_run=False):
    name = job["name"]
    segs = job.get("segments", [])
    report = {"name": name, "segments": [], "gates": {}, "out": None, "pages": []}

    if dry_run:
        for i, s in enumerate(segs, 1):
            t = s["type"]
            if t == "image":
                w, h = image_size(s["path"])
                report["segments"].append("p%-2d image %dx%d %s" % (i, w, h, s.get("label", os.path.basename(s["path"]))))
            elif t == "scan":
                report["segments"].append("p%-2d scan  %s 第%d页" % (i, s["path"], s["page"]))
            else:
                report["segments"].append("p%-2d pdf   %s 第%d–%d页" % (i, s["path"], s["from"], s["to"]))
        doc = None
    else:
        doc = pymupdf.open()
        for s in segs:
            t = s["type"]
            if t == "image":
                w, h = image_size(s["path"])
                pg = doc.new_page(width=A4_W, height=A4_H)
                pg.insert_image(fit_rect(w, h), filename=s["path"], keep_proportion=True)
            elif t == "scan":
                src = pymupdf.open(s["path"])
                pno = s["page"] - 1
                sp = src[pno]
                pg = doc.new_page(width=A4_W, height=A4_H)
                pg.show_pdf_page(fit_rect(sp.rect.width, sp.rect.height), src, pno)
                src.close()
            elif t == "pdf":
                src = pymupdf.open(s["path"])
                doc.insert_pdf(src, from_page=s["from"] - 1, to_page=s["to"] - 1)
                src.close()
            else:
                raise SystemExit("未知 segment type: %s" % t)

    # ---------------- 闸门
    expect = job.get("expect_pages")
    if doc is not None:
        npages = doc.page_count
        report["gates"]["G1_页数"] = (npages == expect) if expect else True
        blanks, nonA4, gray = [], [], []
        for i, pg in enumerate(doc):
            w, h = pg.rect.width, pg.rect.height
            if a4 and (abs(w - A4_W) > TOL or abs(h - A4_H) > TOL):
                nonA4.append(i + 1)
            has_img = bool(pg.get_images())
            if not has_img and not pg.get_text().strip():
                blanks.append(i + 1)
            cs = page_colorspaces(doc, pg)
            md = page_maxdiff(pg)
            is_rgb = any("RGB" in c for c in cs)
            if cs and not is_rgb:
                gray.append(i + 1)
            report["pages"].append({"page": i + 1, "maxdiff": md,
                                    "colorspace": ",".join(sorted(set(cs))) or "无图",
                                    "size": [round(w), round(h)]})
        report["gates"]["G2_无空白页"] = not blanks
        report["gates"]["G2_空白页"] = blanks
        report["gates"]["G3_全A4"] = (not nonA4) if a4 else True
        report["gates"]["G3_非A4页"] = nonA4
        report["gates"]["G4_无灰度图"] = not gray
        report["gates"]["G4_灰度页"] = gray

    if dry_run:
        return report

    # ---------------- 落盘（不覆盖）
    os.makedirs(out_dir, exist_ok=True)
    dst = os.path.join(out_dir, name)
    if os.path.exists(dst) and job.get("_force"):
        # --force：先备份再覆盖（备份不进成品目录表层，放 _backup 子目录）
        bdir = os.path.join(out_dir, "_backup")
        os.makedirs(bdir, exist_ok=True)
        stamp = time.strftime("%Y%m%d-%H%M%S")
        stem, ext = os.path.splitext(name)
        bak = os.path.join(bdir, "%s_%s%s" % (stem, stamp, ext))
        shutil.copyfile(dst, bak)
        report["backup"] = bak
    if os.path.exists(dst) and not job.get("_force"):
        stem, ext = os.path.splitext(name)
        k = 2
        while os.path.exists(os.path.join(out_dir, "%s_v%d%s" % (stem, k, ext))):
            k += 1
        dst = os.path.join(out_dir, "%s_v%d%s" % (stem, k, ext))
        report["renamed"] = True
    tmpdir = os.path.join(out_dir, ".scan_merge_tmp")
    os.makedirs(tmpdir, exist_ok=True)
    tmp = os.path.join(tmpdir, name)
    doc.set_metadata({"title": os.path.splitext(name)[0], "producer": "scan-merge skill"})
    doc.save(tmp, garbage=3, deflate=True)
    npages = doc.page_count
    doc.close()

    ok = False
    for _ in range(3):
        try:
            if os.path.exists(dst):
                shutil.copyfile(tmp, dst)
            else:
                os.replace(tmp, dst)
            ok = True
            break
        except OSError:          # 跨盘 / 预览占用
            time.sleep(2)
    if not ok:
        shutil.copyfile(tmp, dst)
        ok = True
    report["gates"]["G6_已落盘"] = ok
    report["out"] = dst

    # G5 重开校验
    try:
        d2 = pymupdf.open(dst)
        report["gates"]["G5_可重开"] = d2.page_count == npages
        d2.close()
    except Exception:
        report["gates"]["G5_可重开"] = False

    try:
        os.remove(tmp)
        os.rmdir(tmpdir)
    except OSError:
        pass
    return report


def probe(path):
    doc = pymupdf.open(path)
    print("%s | 页数 %d | %.0f KB" % (os.path.basename(path), doc.page_count,
                                      os.path.getsize(path) / 1024))
    for i, pg in enumerate(doc):
        cs = page_colorspaces(doc, pg)
        md = page_maxdiff(pg)
        if not cs:
            verdict = "无位图"          # 纯文字/矢量页，不参与彩色判定
        elif md > 60:
            verdict = "彩色"
        elif any("RGB" in c for c in cs):
            verdict = "RGB无彩色"
        else:
            verdict = "真灰度"
        print("  p%-2d %-9s maxdiff=%-4d %sx%s  颜色空间=%s"
              % (i + 1, verdict, md, round(pg.rect.width), round(pg.rect.height),
                 ",".join(sorted(set(cs))) or "无图"))
    doc.close()


def main():
    ap = argparse.ArgumentParser(description="扫描页 + 电子页 合并引擎")
    ap.add_argument("--job", help="任务 JSON")
    ap.add_argument("--probe", help="只探查某 PDF 的页数与颜色空间")
    ap.add_argument("--dry-run", action="store_true", help="只打印计划，不落盘")
    ap.add_argument("--force", action="store_true", help="成品已存在时先备份再覆盖")
    ap.add_argument("--report", help="把合并报告写成 Markdown")
    args = ap.parse_args()

    if args.probe:
        probe(args.probe)
        return 0
    if not args.job:
        ap.print_help()
        return 2

    with open(args.job, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    out_dir = cfg["output_dir"]
    a4 = cfg.get("a4", True)

    reports = []
    for job in cfg["jobs"]:
        job["_force"] = args.force
        r = build(job, out_dir, a4=a4, dry_run=args.dry_run)
        reports.append(r)
        if args.dry_run:
            print("== %s（计划 %s 页）" % (r["name"], job.get("expect_pages", "?")))
            for line in r["segments"]:
                print("   " + line)
            continue
        print("== %s → %s（%d 页）" % (r["name"], os.path.basename(r["out"]), len(r["pages"])))
        for p in r["pages"]:
            print("   p%-2d maxdiff=%-4d %-8s 颜色空间=%s" %
                  (p["page"], p["maxdiff"], "彩色" if p["maxdiff"] > 60 else "无彩色", p["colorspace"]))
        for k, v in r["gates"].items():
            if k in ("G2_空白页", "G3_非A4页", "G4_灰度页"):
                continue
            print("   [%s] %s" % ("PASS" if v else "FAIL", k))
        for k in ("G2_空白页", "G3_非A4页", "G4_灰度页"):
            if r["gates"].get(k):
                print("   !! %s: %s" % (k, r["gates"][k]))

    fails = [r["name"] for r in reports
             if any(v is False for v in r["gates"].values())]
    print("-" * 60)
    print("结论：" + ("全部通过" if not fails and not args.dry_run
                    else ("计划完成" if args.dry_run else "未通过 → " + ", ".join(fails))))

    if args.report and not args.dry_run:
        with open(args.report, "w", encoding="utf-8") as f:
            f.write("# 扫描件合并报告\n\n")
            for r in reports:
                f.write("## %s\n\n" % os.path.basename(r["out"] or r["name"]))
                f.write("| 页 | 尺寸 | maxdiff | 颜色空间 |\n|---|---|---|---|\n")
                for p in r["pages"]:
                    f.write("| %d | %sx%s | %d | %s |\n" % (p["page"], p["size"][0], p["size"][1],
                                                            p["maxdiff"], p["colorspace"]))
                f.write("\n闸门：" + "；".join("%s=%s" % (k, v) for k, v in r["gates"].items()) + "\n\n")
    return 0 if (not fails or args.dry_run) else 1


if __name__ == "__main__":
    sys.exit(main())
