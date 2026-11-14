# -*- coding: utf-8 -*-
"""回归夹具：从真实日目录只读复制最小产物集到沙盒，幂等。

用法：python _fixture.py [--date 2026-10-13]
沙盒：D:/_daily_v2_sandbox/<M月D日>/
真实目录只读，不做任何写入。
"""
import argparse
import glob
import os
import shutil
import sys

SRC_ROOT = r"D:/项目/黄石二中/监理日志/2026年10月"
SBX_ROOT = r"D:/_daily_v2_sandbox"

NEED_FILES = [
    "input.md",
    ".process/生成内容.json",
    ".process/施工情况提取.json",
    ".process/模板匹配.json",
]


def build(date_tag="2026-10-13"):
    y, m, d = date_tag.split("-")
    day_name = f"{int(m)}月{int(d)}日"
    src = os.path.join(SRC_ROOT, day_name)
    dst = os.path.join(SBX_ROOT, day_name)
    if not os.path.isdir(src):
        print(f"[fixture] 源目录不存在: {src}", file=sys.stderr)
        return None
    os.makedirs(os.path.join(dst, ".process"), exist_ok=True)
    os.makedirs(os.path.join(dst, "图片"), exist_ok=True)   # 生产目录结构（init_day 会建）
    copied = []
    for rel in NEED_FILES:
        s = os.path.join(src, rel.replace("/", os.sep))
        if not os.path.isfile(s):
            print(f"[fixture] 跳过（源缺失）: {rel}")
            continue
        t = os.path.join(dst, rel.replace("/", os.sep))
        shutil.copy2(s, t)
        copied.append(rel)
    # 基底 docx（按日命名：基底_YYYYMMDD_渲染前.docx）
    for s in glob.glob(os.path.join(src, ".process", "基底_*_渲染前.docx")):
        shutil.copy2(s, os.path.join(dst, ".process", os.path.basename(s)))
        copied.append(os.path.basename(s))
    # 隐患统计
    hs = os.path.join(src, ".process", f"hazard_stat_{date_tag}.json")
    if os.path.isfile(hs):
        shutil.copy2(hs, os.path.join(dst, ".process", os.path.basename(hs)))
        copied.append(os.path.basename(hs))
    # 图片统一
    src_pics = os.path.join(src, ".process", "图片统一")
    dst_pics = os.path.join(dst, ".process", "图片统一")
    if os.path.isdir(src_pics):
        os.makedirs(dst_pics, exist_ok=True)
        for n in sorted(os.listdir(src_pics)):
            if n.lower().endswith((".jpg", ".jpeg", ".png")):
                shutil.copy2(os.path.join(src_pics, n), os.path.join(dst_pics, n))
                copied.append(f".process/图片统一/{n}")
    print(f"[fixture] 沙盒就绪: {dst}（{len(copied)} 个文件）")
    return dst


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", default="2026-10-13")
    a = ap.parse_args()
    sys.exit(0 if build(a.date) else 2)
