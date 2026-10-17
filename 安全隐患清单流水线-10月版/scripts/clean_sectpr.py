# -*- coding: utf-8 -*-
"""
clean_sectpr.py —— 清除「段内 sectPr」，根治空白页（安全隐患清单流水线-10月版）

背景（2026-10-08 实测根因）:
  段内 sectPr（即 w:p/w:pPr/w:sectPr）**本身就是段落级分节符** ——
  只要它存在于某个段落的 pPr 里，Word 就在该处断节。
  即使 w:type = continuous，"表格结束 + 带 sectPr 的空段 + 分页符空段"
  这个组合在 Word 中**仍会渲染出一张空白页**。

  正确形态（10/7 已修版实测）: 文档内**完全没有段内 sectPr**，
  只有纯 `w:br w:type="page"` 分页符段 → sections 恒为 1，永不出空白页。

口径:
  · 删除**所有**段内 sectPr（保留 body 末尾的最终 sectPr，它是文档节属性，不是段内）
  · 不改动任何 w:br type="page" 分页符段
  · 自动备份到 <docx父目录>/.process/

用法:
  python clean_sectpr.py <清单.docx> [--verify] [--write]
  --verify  只读核对（默认），有段内 sectPr 时退出码 1
  --write   清除并写回（自动备份）
"""
import sys
import os
import io
import shutil
import argparse

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

from docx import Document
from docx.oxml.ns import qn


def scan_sectpr(doc):
    """返回 [(段索引, 段文本, sectPr的w:type值)]；仅统计**段内** sectPr。"""
    hits = []
    for i, p in enumerate(doc.element.body.iterchildren()):
        if p.tag != qn('w:p'):
            continue
        ppr = p.find(qn('w:pPr'))
        if ppr is None:
            continue
        sp = ppr.find(qn('w:sectPr'))
        if sp is None:
            continue
        t = sp.find(qn('w:type'))
        val = t.get(qn('w:val')) if t is not None else '(缺失=NEW_PAGE)'
        txt = ''.join(x.text or '' for x in p.iter(qn('w:t'))).strip()
        hits.append((i, txt[:30], val))
    return hits


def count_page_breaks(doc):
    n = 0
    for p in doc.element.body.iter(qn('w:p')):
        for b in p.iter(qn('w:br')):
            if b.get(qn('w:type')) == 'page':
                n += 1
    return n


def main():
    ap = argparse.ArgumentParser(description="清除段内 sectPr（根治空白页）")
    ap.add_argument("docx")
    ap.add_argument("--write", action="store_true", help="清除并写回（默认只读核对）")
    ap.add_argument("--verify", action="store_true", help="只读核对（默认）")
    args = ap.parse_args()

    path = args.docx
    if not os.path.exists(path):
        print(f"[ERROR] 文件不存在: {path}")
        return 2

    doc = Document(path)
    hits = scan_sectpr(doc)
    nbrk = count_page_breaks(doc)

    print("=" * 68)
    print("段内 sectPr 清理 · " + ("回写" if args.write else "核对"))
    print("=" * 68)
    print(f"文件: {path}")
    print(f"段内 sectPr = {len(hits)} 个（应 0）")
    for i, txt, val in hits:
        print(f"  · 第{i}个body子元素  {txt!r}  type={val}")
    print(f"分页符段 (w:br type=page) = {nbrk} 个")

    if not hits:
        print("结果: 干净，无需处理")
        return 0

    if not args.write:
        print(f"结果: 存在 {len(hits)} 个段内 sectPr → **高危，将渲染空白页**")
        return 1

    # ── 写回 ──
    bak_dir = os.path.join(os.path.dirname(path), ".process")
    os.makedirs(bak_dir, exist_ok=True)
    bak = os.path.join(bak_dir, os.path.basename(path) + "_备份_清除sectPr前.docx")
    shutil.copy2(path, bak)
    print(f"\n[备份] {bak}")

    removed = 0
    for p in list(doc.element.body.iterchildren()):
        if p.tag != qn('w:p'):
            continue
        ppr = p.find(qn('w:pPr'))
        if ppr is None:
            continue
        sp = ppr.find(qn('w:sectPr'))
        if sp is not None:
            ppr.remove(sp)
            removed += 1
    print(f"[清除] 删除段内 sectPr {removed} 个")

    doc.save(path)
    # 回读校验
    doc2 = Document(path)
    left = scan_sectpr(doc2)
    print(f"[复核] 段内 sectPr = {len(left)} 个（应 0）  "
          + ("OK" if not left else "FAIL"))
    print(f"[完成] 已写回: {path}")
    return 0 if not left else 1


if __name__ == "__main__":
    sys.exit(main())
