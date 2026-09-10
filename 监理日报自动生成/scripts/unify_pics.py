# -*- coding: utf-8 -*-
"""监理日报 · 图片统一：PIL 中心裁剪 4:3 → resize 1600x1200 → jpg 到 .process/图片统一/
规格依据：监理日报自动生成 SKILL.md「图片统一」条（不覆盖原图）。
用法：python unify_pics.py <当日目录>
"""
import os
import sys

from PIL import Image, ImageOps

TARGET_W, TARGET_H = 1600, 1200


def center_crop_4_3(im):
    w, h = im.size
    target_ratio = 4 / 3
    cur = w / h
    if cur > target_ratio:          # 过宽 → 裁两侧
        new_w = int(h * target_ratio)
        left = (w - new_w) // 2
        return im.crop((left, 0, left + new_w, h))
    if cur < target_ratio:          # 过高 → 裁上下
        new_h = int(w / target_ratio)
        top = (h - new_h) // 2
        return im.crop((0, top, w, top + new_h))
    return im


def main(day_dir):
    src = os.path.join(day_dir, "图片")
    dst = os.path.join(day_dir, ".process", "图片统一")
    os.makedirs(dst, exist_ok=True)
    if not os.path.isdir(src):
        print(f"[unify] 源目录不存在: {src}")
        return 1
    names = sorted(
        n for n in os.listdir(src)
        if os.path.splitext(n)[1].lower() in (".jpg", ".jpeg", ".png", ".bmp", ".webp")
    )
    if not names:
        print("[unify] 图片目录为空，未处理")
        return 0
    done = []
    for n in names:
        p = os.path.join(src, n)
        try:
            with Image.open(p) as im:
                im = ImageOps.exif_transpose(im).convert("RGB")
                im = center_crop_4_3(im)
                im = im.resize((TARGET_W, TARGET_H), Image.LANCZOS)
                out = os.path.join(dst, os.path.splitext(n)[0] + ".jpg")
                im.save(out, "JPEG", quality=88)
            done.append(os.path.basename(out))
            print(f"[unify] {n} -> {os.path.basename(out)}  {os.path.getsize(out)}B")
        except Exception as e:                      # noqa: BLE001
            print(f"[unify] 跳过 {n}: {e}")
    print(f"[unify] 完成 {len(done)}/{len(names)} -> {dst}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
