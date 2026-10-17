# -*- coding: utf-8 -*-
"""
PDF 水印诊断 + 剪除（XObject strip 思路）
==========================================
诊断阶段（只读）：
  1. 列每页 /Resources/XObject，看是否有独立的小尺寸对象（水印常见特征：
     尺寸在各页完全一致、体积远小于主体图、位置固定在页脚/页中对角）
  2. 把可疑对象导出为 PNG 目视确认
  3. 解析内容流，找到绘制该对象的语句（形如 `q a 0 0 d e f cm /NAME Do Q`）

剪除阶段：
  A. 删 Resources/XObject 里的引用
  B. 删内容流里的绘制语句
  → 主体图字节不动，画质零损失

⚠ 核心坑位（v1 失败教训）：
  pypdf 的 `page.get_contents()` 返回的是**构造出的 ContentStream 副本**，
  在其上调 `set_data()` **不会写回**页面真正引用的流对象——文件写盘后内容流逐字未变，
  但脚本内的断言全部通过（因为断言看的是局部变量），造成"假成功"。
  正确做法：定位 `page['/Contents']` 的**真身对象**（可能是流或流的数组），
  在真身上 set_data()，并在写盘后**重新打开文件读回验证**。

用法:
  # 诊断（只读）
  python strip_watermark.py diag  input.pdf --dump-dir wm_probe
  # 剪除
  python strip_watermark.py strip input.pdf output.pdf --name /QuarkX2
"""
import os
import re
import sys
import zlib
import argparse

from pypdf import PdfReader, PdfWriter
from pypdf.generic import NameObject


# ───────────────────────── 诊断 ─────────────────────────
def diag(src, dump_dir):
    os.makedirs(dump_dir, exist_ok=True)
    r = PdfReader(src)
    print(f'页数: {len(r.pages)}')
    print(f'元数据: {dict(r.metadata) if r.metadata else None}')
    print()
    # 统计各 XObject 名在各页的尺寸/体积，找"各页完全一致"的可疑对象
    stat = {}
    for i, p in enumerate(r.pages):
        res = p.get('/Resources')
        if res is None:
            continue
        xo = res.get_object().get('/XObject')
        if xo is None:
            continue
        for k, v in xo.get_object().items():
            o = v.get_object()
            key = k
            stat.setdefault(key, []).append(
                (int(o.get('/Width', 0)), int(o.get('/Height', 0)), len(o.get_data())))
    print('=' * 74)
    print('【各页 XObject 概况】(尺寸在各页一致 + 体积小 + 固定位置 ⇒ 高度疑似水印)')
    print('=' * 74)
    for k, lst in sorted(stat.items()):
        sizes = {(w, h) for w, h, _ in lst}
        vols = [v for _, _, v in lst]
        same = len(sizes) == 1
        print(f'  {k:14s} 出现 {len(lst):>3} 页 | 尺寸{"恒定" if same else "多变"} {sorted(sizes)[:3]}'
              f' | 体积 {min(vols)}–{max(vols)} B | {"★ 疑似水印" if same and max(vols) < 200000 else ""}')
    print()
    # 导出第一页各对象
    p0 = r.pages[0]
    xo0 = p0['/Resources']['/XObject']
    for k, v in xo0.items():
        o = v.get_object()
        raw = o.get_data()
        flt = str(o.get('/Filter'))
        if flt == '/DCTDecode':
            fn = os.path.join(dump_dir, f'p1{k.lstrip("/")}.jpg')
            open(fn, 'wb').write(raw)
        elif flt == '/FlateDecode':
            # ⚠ o.get_data() 已自动解压；再 zlib.decompress 会报
            #   "Error -3 unknown compression method" —— 直接用 get_data() 的结果
            try:
                dec = raw
                w, h = int(o['/Width']), int(o['/Height'])
                ch = len(dec) // (w * h) if w and h and len(dec) % (w * h) == 0 else None
                if ch in (1, 3, 4):
                    from PIL import Image
                    import numpy as np
                    arr = np.frombuffer(dec, dtype=np.uint8).reshape(h, w, ch)
                    im = Image.fromarray(arr[:, :, :3] if ch >= 3 else
                                         np.stack([arr[:, :, 0]] * 3, axis=2))
                    fn = os.path.join(dump_dir, f'p1{k.lstrip("/")}.png')
                    im.resize((w * 3, h * 3), Image.NEAREST).save(fn)
                else:
                    fn = os.path.join(dump_dir, f'p1{k.lstrip("/")}.bin')
                    open(fn, 'wb').write(raw)
            except Exception as e:
                fn = f'(解码失败 {e})'
        else:
            fn = os.path.join(dump_dir, f'p1{k.lstrip("/")}.bin')
            open(fn, 'wb').write(raw)
        print(f'  已导出 {k}: {fn}')
        print(f'      原对象中已用的绘制位置见内容流')
    print()
    print('=' * 74)
    print('【页1 内容流原文】(找 `cm /NAME Do` 语句)')
    print('=' * 74)
    print(p0.get_contents().get_data().decode('latin-1'))


# ───────────────────────── 剪除 ─────────────────────────
def real_content_streams(page):
    """页面 /Contents 真正引用的流对象（单个流或流的数组）"""
    c = page.get('/Contents')
    if c is None:
        return []
    obj = c.get_object()
    if isinstance(obj, list):
        return [x.get_object() for x in obj]
    return [obj]


def strip(src, dst, wm_name):
    assert wm_name.startswith('/'), '水印对象名需带前导斜杠，如 /QuarkX2'
    draw_re = re.compile(
        rb'q\s+[\d\.\-\s]+cm\s+' + wm_name.encode() + rb'\s+Do\s+Q\s*')

    reader = PdfReader(src)
    writer = PdfWriter()
    writer.clone_document_from_reader(reader)

    for i, page in enumerate(writer.pages, 1):
        # 1. 摘除 XObject 表引用
        res = page.get('/Resources')
        if res is not None:
            res = res.get_object()
            xo = res.get('/XObject')
            if xo is not None:
                xo = xo.get_object()
                if NameObject(wm_name) in xo:
                    del xo[NameObject(wm_name)]

        # 2. 在真身流对象上删绘制语句
        streams = real_content_streams(page)
        assert streams, f'页{i}: 找不到内容流'
        for st in streams:
            data = st.get_data()
            n = len(draw_re.findall(data))
            if n == 0:
                continue
            assert n == 1, f'页{i}: 水印语句命中 {n} 处（预期 1），中止'
            st.set_data(draw_re.sub(b'', data))
            assert st.get_data() != data, f'页{i}: 写回未生效'

    writer.add_metadata({'/Creator': 'WorkBuddy',
                         '/Producer': 'WorkBuddy watermark removal (XObject strip)'})
    with open(dst, 'wb') as f:
        writer.write(f)

    # ── 关键：写盘后重新打开验证（防"假成功"）──
    print('=' * 72)
    print('【写盘后读回验证】')
    print('=' * 72)
    chk = PdfReader(dst)
    ok = True
    for i, p in enumerate(chk.pages, 1):
        c = p.get_contents().get_data()
        has = wm_name.encode() in c
        ref = wm_name in p['/Resources']['/XObject']
        good = not has and not ref
        ok &= good
        print(f'  页{i:>3}: 流中残留={has}  XObject表残留={ref}  {"OK" if good else "!!"}')
    print()
    print(f'  判定: {"OK 已彻底清除" if ok else "!! 仍有残留，需排查"}')
    print(f'  输出: {dst}  ({os.path.getsize(dst)/1024/1024:.2f} MB)')


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description='PDF 水印诊断与剪除')
    ap.add_argument('mode', choices=['diag', 'strip'])
    ap.add_argument('src')
    ap.add_argument('dst', nargs='?', help='strip 模式的输出路径')
    ap.add_argument('--name', default='/QuarkX2', help='水印 XObject 名，如 /QuarkX2')
    ap.add_argument('--dump-dir', default='wm_probe')
    a = ap.parse_args()
    if a.mode == 'diag':
        diag(a.src, a.dump_dir)
    else:
        assert a.dst, 'strip 模式需要输出路径'
        strip(a.src, a.dst, a.name)
