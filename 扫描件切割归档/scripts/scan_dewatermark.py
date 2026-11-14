#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""去水印检查（触发式）—— 扫描 App 角标水印的检查与无损去除。

触发条件（由调用方按提示词判定，脚本本身不判）：
    提示词中明确强调「水印／去水印／角标」时才调用本脚本；
    未强调水印 → 默认跳过，不跑本脚本、不做任何水印检查。

用法：
    python -P scan_dewatermark.py <源PDF> --check              # 只检查，不落盘
    python -P scan_dewatermark.py <源PDF> <输出PDF>            # 去水印 + 归 A4
    python -P scan_dewatermark.py <源PDF> <输出PDF> --keep-size # 去水印，不动页面尺寸
    python -P scan_dewatermark.py <源PDF> <输出PDF> --json      # 附机器可读结论

退出码：0=无水印/处理完成  2=检查到水印（仅 --check）  3=疑似烘焙进像素，需人工
"""
import argparse
import json
import os
import re
import sys

import pymupdf

# 判定阈值（判例 C-11：351x108 PNG、右下角、多页共用同一 xref）
SMALL_PX = 450          # 角标类水印的像素上限
AREA_RATIO = 0.03       # 面积占页面比例上限
SCORE_HIT = 3           # 得分达 3 判为水印
EDGE_X, EDGE_Y = 0.55, 0.65  # 中心点落在右／下区域（左上原点坐标）


def resource_names(doc, page):
    """{xref: name} —— 从页面 Resources/XObject 解析图片资源名"""
    kind, val = doc.xref_get_key(page.xref, "Resources/XObject")
    if kind == "xref":
        val = doc.xref_object(int(val.split()[0]))
    pairs = re.findall(r"/(\S+)\s+(\d+) 0 R", val or "")
    return {int(x): n for n, x in pairs}


def strip_draw(stream: bytes, name: str):
    """删除形如 `q ... /name Do ... Q` 的最小块（起点取该 Do 之前最近的 q）"""
    token = ("/" + name + " Do").encode()
    removed = 0
    while True:
        i = stream.find(token)
        if i < 0:
            break
        j = stream.rfind(b"q", 0, i)
        while j > 0 and stream[j - 1 : j] not in (b"\n", b"\r", b" ", b"\t"):
            j = stream.rfind(b"q", 0, j)
        if j < 0:
            break
        k = stream.find(b"Q", i + len(token))
        if k < 0:
            break
        stream = stream[:j] + stream[k + 1 :]
        removed += 1
    return stream, removed


def placements(doc):
    """[(pno, xref, w, h, rect)] —— 逐页列出所有图片放置（1 基页码）"""
    out = []
    for pno, page in enumerate(doc, 1):
        for im in page.get_images(full=True):
            for r in page.get_image_rects(im[0]):
                out.append((pno, im[0], im[2], im[3], r))
    return out


def find_watermarks(doc):
    """返回 {pno: [ {xref,w,h,rect,score,why} ]}，仅收得分达标的项"""
    pls = placements(doc)
    reuse = {}
    for pno, xref, w, h, _ in pls:
        reuse.setdefault((xref, w, h), set()).add(pno)

    found = {}
    for pno, xref, w, h, r in pls:
        page = doc[pno - 1]
        pw, ph = page.rect.width, page.rect.height
        score, why = 0, []
        if w <= SMALL_PX and h <= SMALL_PX:
            score += 1
            why.append("尺寸 %dx%d≤%d" % (w, h, SMALL_PX))
        if pw and ph and (r.width * r.height) / (pw * ph) < AREA_RATIO:
            score += 1
            why.append("面积占比 %.2f%%<%.0f%%" % ((r.width * r.height) / (pw * ph) * 100, AREA_RATIO * 100))
        cx, cy = (r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2
        if pw and ph and cx > pw * EDGE_X and cy > ph * EDGE_Y:
            score += 1
            why.append("位于右下角 (%.0f,%.0f)" % (cx, cy))
        if len(reuse.get((xref, w, h), ())) >= 2:
            score += 1
            why.append("跨 %d 页共用 xref %d" % (len(reuse[(xref, w, h)]), xref))
        if score >= SCORE_HIT:
            found.setdefault(pno, []).append(
                dict(xref=xref, w=w, h=h, rect=tuple(round(v, 1) for v in r),
                     score=score, why=why))
    return found


def main():
    ap = argparse.ArgumentParser(description="去水印检查与无损去除")
    ap.add_argument("src")
    ap.add_argument("dst", nargs="?", help="输出 PDF；不给则等同 --check")
    ap.add_argument("--check", action="store_true", help="只检查，不落盘")
    ap.add_argument("--keep-size", action="store_true", help="不把页面归一为 A4")
    ap.add_argument("--json", action="store_true", help="输出 JSON 结论")
    args = ap.parse_args()

    check_only = args.check or not args.dst
    if not os.path.exists(args.src):
        sys.exit("源文件不存在：%s" % args.src)

    doc = pymupdf.open(args.src)
    total = doc.page_count
    found = find_watermarks(doc)
    n_pages = len(found)

    # ---- 检查结论 ----
    if n_pages:
        kinds = {k: sum(1 for v in found.values() for x in v if x["xref"] == k) for k in
                 {x["xref"] for v in found.values() for x in v}}
        shape = "；".join(
            "xref %d（%s，%d 页）" % (k, next("%dx%d" % (x["w"], x["h"])
                                          for v in found.values() for x in v if x["xref"] == k), c)
            for k, c in kinds.items())
        verdict = "发现角标水印：%d/%d 页，%s，均位于右下角 → 独立图像对象，可无损去除" % (n_pages, total, shape)
        code = 2 if check_only else 0
    else:
        verdict = ("未检出独立水印对象（%d 页）；若确有水印，属烘焙进扫描像素，"
                   "需人工图像修复，本脚本不处理" % total)
        code = 3 if check_only else 0

    result = dict(src=os.path.abspath(args.src), pages=total, watermark_pages=sorted(found),
                  detail=found, check_only=check_only)

    if check_only:
        print("[去水印检查] %s" % verdict)
        if args.json:
            print(json.dumps(result, ensure_ascii=False, indent=1))
        doc.close()
        sys.exit(code)

    # ---- 去水印 + 页面规整 ----
    out = pymupdf.open()
    rows = []
    for pno in range(total):
        page = doc[pno]
        wm = {x["xref"] for x in found.get(pno + 1, [])}
        names = resource_names(doc, page)

        # 主体内容矩形 = 非水印图片中面积最大者；无图片则取整页
        best, content = 0.0, page.rect
        for im in page.get_images(full=True):
            if im[0] in wm:
                continue
            for r in page.get_image_rects(im[0]):
                if r.get_area() > best:
                    best, content = r.get_area(), r

        # 1) 删水印绘制块 + 摘资源引用
        xrefs = page.get_contents()
        stream = b"".join(doc.xref_stream(x) for x in xrefs)
        removed = 0
        for wx in wm:
            nm = names.get(wx)
            if not nm:
                continue
            stream, n = strip_draw(stream, nm)
            removed += n
            doc.xref_set_key(page.xref, "Resources/XObject/%s" % nm, "null")
        if removed:
            doc.update_stream(xrefs[0], stream)
            for x in xrefs[1:]:
                doc.update_stream(x, b"")

        # 2) 目标页面与左上对齐缩放
        w, h = content.width, content.height
        if args.keep_size:
            W, H = page.rect.width, page.rect.height
        else:
            W, H = (842, 595) if w > h else (595, 842)
        s = min(W / w, H / h) if w and h else 1.0
        target = pymupdf.Rect(0, 0, w * s, h * s)
        np = out.new_page(width=W, height=H)
        np.show_pdf_page(target, doc, pno, clip=content, keep_proportion=True)
        rows.append((pno + 1, round(w, 1), round(h, 1), round(W), round(H), removed,
                     round(s, 4), bool(wm)))

    out.save(args.dst, garbage=4, deflate=True)
    out.close()
    doc.close()

    print("[去水印检查] %s" % verdict)
    print("%-4s %-16s %-12s %-6s %-4s %s" % ("页", "内容区尺寸", "成品页面", "缩放", "水印", "删绘制块"))
    for r in rows:
        print("%-4d %-16s %-12s %-6s %-4s %d" % (r[0], "%sx%s" % (r[1], r[2]),
                                                "%dx%d" % (r[3], r[4]), r[6],
                                                "去" if r[7] else "-", r[5]))
    result.update(dst=os.path.abspath(args.dst), keep_size=args.keep_size,
                  bytes=os.path.getsize(args.dst))
    print("[去水印检查] 输出=%s（%d 页，%.1f MB）"
          % (os.path.basename(args.dst), total, os.path.getsize(args.dst) / 1048576))
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=1))
    sys.exit(0)


if __name__ == "__main__":
    main()
