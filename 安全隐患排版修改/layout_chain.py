# -*- coding: utf-8 -*-
"""安全隐患清单 · 排版官方串联入口（写操作，单遍版）。

流程：备份活文件 -> 单遍 layout_all.py 处理（.process/排版_链/p_final.docx）-> 收口覆盖活文件 ->（默认）清理中转 -> 复核。
所有过程文件（备份、中间 docx）均落 <docx父目录>/.process/，根目录只留成品，符合「过程文件进 .process」治理约定。

单遍：layout_all.py 在同一 Document 内连续完成原 8 步（unify_tables / fix_header_dates /
unify_images / layout_cols / layout_rows / layout_header / layout_title / renumber_align），
只 save 一次，消除 8 次全量存盘开销（原 8 个子进程各开档+存盘一遍）。

用法:
  python layout_chain.py <清单.docx> [--date YYYY年M月D日] [--keep-chain]
  --date        表头目标日期，默认系统当前日期
  --keep-chain  保留 .process/排版_链/ 中转不清理（便于调试）
"""
import os, shutil, subprocess, sys, argparse
from docx import Document
from docx.oxml.ns import qn

PY    = r"C:\Users\张谦\.workbuddy\binaries\python\envs\default\Scripts\python.exe"
SKILL = os.path.dirname(os.path.abspath(__file__))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--date", default=None, help="表头目标日期，默认系统当前日期")
    ap.add_argument("--keep-chain", action="store_true", help="保留 .process/排版_链/ 中转不清理")
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    if not os.path.exists(src):
        print("源文件不存在:", src)
        sys.exit(1)

    parent = os.path.dirname(src)
    proc   = os.path.join(parent, ".process")
    chain  = os.path.join(proc, "排版_链")
    bak    = os.path.join(proc, os.path.splitext(os.path.basename(src))[0] + "_备份.docx")
    os.makedirs(chain, exist_ok=True)

    # 0) 备份执行前态（进 .process/）
    shutil.copy2(src, bak)
    print("[backup] %s" % bak)

    # 单遍排版：只开档一次、只存盘一次
    pfinal = os.path.join(chain, "p_final.docx")
    cmd = [PY, os.path.join(SKILL, "layout_all.py"), src, "--out", pfinal]
    if args.date:
        cmd += ["--date", args.date]
    print("[layout_all] 单遍排版（8 步合一，1 开档/1 存盘）")
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0:
        print("!! FAIL layout_all")
        print(r.stdout)
        print(r.stderr)
        sys.exit(1)
    if r.stdout.strip():
        print("   " + r.stdout.strip().replace("\n", "\n   "))

    # 9) 收口覆盖活文件
    shutil.copy2(pfinal, src)
    print("[finalize] 覆盖活文件 %s" % src)

    # 10) 清理中转（默认）
    if not args.keep_chain:
        shutil.rmtree(chain, ignore_errors=True)
        print("[clean] 清空 .process/排版_链/")
    else:
        print("[keep] 保留 .process/排版_链/ 中转")

    # 11) 复核（图片零丢失）—— 1 次开档
    d = Document(src)
    cnt = 0
    for t in d.tables:
        for rr in t.rows:
            for c in rr.cells:
                for el in c._tc.iter():
                    if el.tag in (qn("wp:inline"), qn("wp:anchor")):
                        cnt += 1
    print("[verify] 表格数=%d 图片节点=%d" % (len(d.tables), cnt))
    print("DONE")


if __name__ == "__main__":
    main()
