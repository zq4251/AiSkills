# -*- coding: utf-8 -*-
"""unify_pics.py —— 图片尺寸统一（layout 步的核心动作）

铁律：所有内联图片统一 6.0 × 5.0 cm（硬性拉伸），容差 ±0.12。
      已在容差内的图片不动（避免无谓重写导致文件体积暴涨）。

用法：
  python unify_pics.py <docx> [--write] [--json]
默认只读核对；--write 才回写（自动备份到 .process/）。
"""
import sys, os, io, json, shutil, argparse, datetime, zipfile

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

from docx import Document
from docx.shared import Cm

PIC_W_CM, PIC_H_CM, PIC_TOL = 6.0, 5.0, 0.12


def scan(doc):
    bad = []
    for i, sh in enumerate(doc.inline_shapes):
        w, h = sh.width.cm, sh.height.cm
        if abs(w - PIC_W_CM) > PIC_TOL or abs(h - PIC_H_CM) > PIC_TOL:
            bad.append((i, round(w, 3), round(h, 3)))
    return bad


def main():
    ap = argparse.ArgumentParser(description="图片尺寸统一 6.0×5.0 cm")
    ap.add_argument("docx")
    ap.add_argument("--write", action="store_true")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    path = args.docx
    if not os.path.exists(path):
        print(f"[ERROR] 文件不存在: {path}")
        return 2

    doc = Document(path)
    total = len(doc.inline_shapes)
    bad_before = scan(doc)

    result = {"file": path, "total": total,
              "bad_before": len(bad_before), "fixed": 0,
              "bad_after": len(bad_before)}

    if not args.write:
        if not args.json:
            print(f"图片尺寸核对 · {os.path.basename(path)}")
            print(f"  总图数 {total}；不符 {len(bad_before)} 张")
            for i, w, h in bad_before[:12]:
                print(f"    #{i}: {w} x {h} cm")
            print(f"  目标 {PIC_W_CM}×{PIC_H_CM} cm（容差 ±{PIC_TOL}）")
        else:
            print(json.dumps(result, ensure_ascii=False))
        return 0 if not bad_before else 1

    # ── 回写 ──
    if bad_before:
        proc = os.path.join(os.path.dirname(path), ".process")
        os.makedirs(proc, exist_ok=True)
        bak = os.path.join(proc,
                           os.path.basename(path) + "_备份_尺寸统一前.docx")
        shutil.copy2(path, bak)
        for sh in doc.inline_shapes:
            sh.width = Cm(PIC_W_CM)
            sh.height = Cm(PIC_H_CM)
        try:
            doc.save(path)
        except PermissionError:
            base, ext = os.path.splitext(path)
            alt = base + "_排版后" + ext
            doc.save(alt)
            path = alt
            print(f"[WARN] 原文件被占用，已另存: {alt}")
        doc2 = Document(path)
        result["bad_after"] = len(scan(doc2))
        result["fixed"] = len(bad_before) - result["bad_after"]
        result["backup"] = bak

    if not args.json:
        print(f"图片尺寸统一 · {os.path.basename(path)}")
        print(f"  总图数 {total}；原不符 {len(bad_before)} 张 → 修后不符 {result['bad_after']} 张")
        print(f"  统一为 {PIC_W_CM}×{PIC_H_CM} cm")
        if bad_before:
            print(f"  [备份] {result.get('backup','')}")
    else:
        print(json.dumps(result, ensure_ascii=False))
    return 0 if result["bad_after"] == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
