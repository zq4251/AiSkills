# -*- coding: utf-8 -*-
"""监理工作联系单生成：锚定上一份定稿，段落 XML 级替换文字，版式零漂移。

用法:
  python gen_contact_sheet.py --src <定稿docx> --out <新docx> --json <content.json> [--fit-one-page]

说明:
  --fit-one-page 需系统 Python（含 pywin32）+ WPS：调用 KWPS.Application 统计真实页数，
  若超过 1 页，则保留末尾 2 个空段、删除其余空段，压回单页；缺环境时自动跳过并提示。
"""
import argparse
import copy
import json
import os
import sys

from docx import Document
from docx.oxml.ns import qn


def set_text(p_el, text):
    """把段落文字换成 text，保留首个 run 的字体/字号，删除其余 run。"""
    runs = p_el.findall(qn('w:r'))
    if not runs:
        return
    for r in runs[1:]:
        p_el.remove(r)
    ts = runs[0].findall(qn('w:t'))
    for t in ts[1:]:
        runs[0].remove(t)
    if ts:
        ts[0].text = text
        ts[0].set(qn('xml:space'), 'preserve')


def locate(ps):
    """定位固定结构段：致 / 事由 / 内容 / 发文单位。"""
    idx = {}
    for i, p in enumerate(ps):
        t = p.text.strip()
        if t.startswith('致：') and 'zhi' not in idx:
            idx['zhi'] = i
        elif t.startswith('事由：') and 'shiyou' not in idx:
            idx['shiyou'] = i
        elif t.startswith('内容：') and 'neirong' not in idx:
            idx['neirong'] = i
        elif t.startswith('发文单位') and 'fawen' not in idx:
            idx['fawen'] = i
    missing = [k for k in ('zhi', 'shiyou', 'neirong', 'fawen') if k not in idx]
    if missing:
        print('ERROR: 源文件缺少结构段 %s' % missing, file=sys.stderr)
        sys.exit(2)
    return idx


def count_pages(path):
    """用 WPS 引擎取真实页数；环境不可用时返回 None。"""
    try:
        import win32com.client
    except ImportError:
        return None
    try:
        app = win32com.client.Dispatch('KWPS.Application')
        app.Visible = False
        app.DisplayAlerts = False
        doc = app.Documents.Open(path, ReadOnly=True)
        n = doc.ComputeStatistics(2)   # wdStatisticPages
        doc.Close(False)
        app.Quit()
        return n
    except Exception as e:
        print('WARN: 页数检测不可用: %s' % e, file=sys.stderr)
        return None


def fit_one_page(path, keep_blank=2):
    """保留末尾 keep_blank 个空段，删除其余空段，使内容压回单页。"""
    n = count_pages(path)
    if n is None or n <= 1:
        return n
    d = Document(path)
    ps = d.tables[0].cell(0, 0).paragraphs
    blanks = [i for i, p in enumerate(ps) if not p.text.strip()]
    deletable = blanks[:-keep_blank] if len(blanks) > keep_blank else []
    for i in reversed(deletable):
        el = ps[i]._p
        el.getparent().remove(el)
    d.save(path)
    return count_pages(path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', required=True, help='上一份定稿 docx（只读）')
    ap.add_argument('--out', required=True, help='输出 docx')
    ap.add_argument('--json', required=True, dest='json_path', help='内容 JSON')
    ap.add_argument('--keep-seq', action='store_true',
                    help='保留源文件编号（默认置空，供人工核对填入）')
    ap.add_argument('--fit-one-page', action='store_true',
                    help='生成后统计页数，超过 1 页则删除多余空段压回单页')
    args = ap.parse_args()

    with open(args.json_path, 'r', encoding='utf-8') as f:
        cfg = json.load(f)

    d = Document(args.src)

    # --- 标题行编号：默认置空 ---
    # 兼容两种 run 形态：① 编号为独立 run（如 '009'）；② 编号与冒号同 run（如 ':013  '）
    if not args.keep_seq:
        import re as _re
        for par in d.paragraphs:
            if '编号' in par.text:
                done = False
                for r in par.runs:
                    if r.text.strip().isdigit():
                        r.text = ''
                        done = True
                        break
                if not done:
                    for r in par.runs:
                        if _re.search(r'[:：]\s*\d+', r.text):
                            r.text = _re.sub(r'([:：])\s*\d+', r'\1', r.text)
                            done = True
                            break
                break

    cell = d.tables[0].cell(0, 0)
    ps = cell.paragraphs
    idx = locate(ps)

    # 正文块：说明(body_start) / 引导(body_start+1) / 条目… / 收尾(body_end)
    body_start = idx['neirong'] + 1
    body_end = idx['fawen'] - 1
    while body_end > body_start and not ps[body_end].text.strip():
        body_end -= 1

    if body_end < body_start + 2:
        print('ERROR: 正文块结构异常，无法取到条目模板', file=sys.stderr)
        sys.exit(2)

    # 模板：条目段取非加粗那条，收尾段取末段
    tpl_item = copy.deepcopy(ps[body_start + 2]._p)
    tpl_close = copy.deepcopy(ps[body_end]._p)

    set_text(ps[idx['shiyou']]._p, '事由：' + cfg['事由'])
    set_text(ps[body_start]._p, cfg['说明'])
    set_text(ps[body_start + 1]._p, cfg['引导'])
    anchor = ps[body_start + 1]._p

    # 只删除原条目段 + 收尾段，保留说明段与引导句
    for i in range(body_start + 2, body_end + 1):
        el = ps[i]._p
        el.getparent().remove(el)

    for txt in list(cfg.get('条目', [])) + [cfg['结尾']]:
        new = copy.deepcopy(tpl_close if txt == cfg['结尾'] else tpl_item)
        set_text(new, txt)
        anchor.addnext(new)
        anchor = new

    # --- 日期 ---
    if cfg.get('日期'):
        for par in cell.paragraphs:
            if par.text.strip().startswith('日'):
                set_text(par._p, '日  期      %s      ' % cfg['日期'])
                break

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    d.save(args.out)
    print('SAVED:', args.out)

    if args.fit_one_page:
        n = fit_one_page(args.out)
        if n is None:
            print('PAGES: 未能检测（缺 WPS/pywin32），请人工核对页数')
        else:
            print('PAGES:', n)


if __name__ == '__main__':
    main()
