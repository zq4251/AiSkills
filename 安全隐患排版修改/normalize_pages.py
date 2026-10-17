# -*- coding: utf-8 -*-
"""隐患销项清单「结构归一 + 页码」一次性收口（写操作，A 线收口闸门标配）

功能
  ⓪ 结构归一：清旧分页符 → 段内分节符属性迁入 body sectPr 并删除全部段内分节符
              → 每张明细表标题前插 1 个分页符（消空白页）
  ① 页码标记重写：「第 1 页 / 共 M 页」，M = ceil(该栋数据行 / --rows-per-page)
  ② 页脚重写：纯段落 + w:fldSimple PAGE + 静态总页数（封面靠 titlePg 不显示）

背景（2026-10-09 实证，10/9 清单第 8 页空白页 + 全篇无页码）
  - 原文存在 4 个段内「连续分节符」与分页符段并存 → WPS 下多产生 1 页纯内容空白页
  - 变体实验（base / E1 删分节符 / E2 删分页符 / E3 删两者 / E4 全分节迁 body）：
      仅 E4 与 E2 得 10 页、无空白页；E4 结构最简（单节）故取 E4
  - 5 个分节 + body 的 pgBorders 签名完全相同（035fd31636）→ 合并为单节无副作用
  - 10/8 已验收件同样带此空白页（第 9 页）→ 属模板级历史缺陷，已被本脚本根治
  - 页脚口径 = 排版 SKILL「页码 v3」：静态总页数 + fldSimple PAGE（禁用 WPS 文本框、
    禁用 = NUMPAGES - 1 公式域）
  - ⚠ 总页数静态写入：内容增删页数变化后必须重跑本脚本刷新

用法
  "$PY" normalize_pages.py "<清单.docx>" [--total N] [--rows-per-page 3] [--out 输出]

  默认原地覆盖；建议先手动备份或用 --out 落 .process/ 后核对再替换。
  收口后必须用 verify_pdf_layout.py 做双证验收（无空白页 + 页码连续）。
"""
import os, sys, re, math, io, argparse
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH

TITLE = '安全隐患巡查整改销项清单'      # 明细表标题头段文本（分页符插在它之前）
BLDG_PREFIX = '楼栋：'                  # 楼栋/日期/页码行的前缀
DEFAULT_ROWS_PER_PAGE = 3

LOG = io.StringIO()
def L(*a): print(*a, file=LOG); print(*a)
def pt(p): return ''.join(t.text or '' for t in p.iter(qn('w:t')))

# w:sectPr 子元素 schema 顺序（插入时必须保持，否则 WPS 可能不认）
SECT_ORDER = ['headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type',
              'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols',
              'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi',
              'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange']

def lname(el):
    t = el.tag
    return t.split('}')[-1] if '}' in t else t

def insert_ordered(sectPr, el):
    """按 OOXML schema 顺序把 el 插入 sectPr。"""
    if lname(el) not in SECT_ORDER:
        sectPr.append(el); return
    rank = SECT_ORDER.index(lname(el))
    for child in sectPr:
        ln = lname(child)
        if ln in SECT_ORDER and SECT_ORDER.index(ln) > rank:
            child.addprevious(el); return
    sectPr.append(el)


def normalize(docx, out=None, total=None, rpp=DEFAULT_ROWS_PER_PAGE):
    src = os.path.abspath(docx)
    out = os.path.abspath(out) if out else src
    doc = Document(src)
    body = doc.element.body

    # ============ ⓪ 结构归一（单节方案） ============
    L("=" * 78); L("⓪ 结构归一：清旧分页符 → 段内分节符属性迁入 body → 删段内分节符 → 补分页符"); L("=" * 78)
    rm = 0
    for ch in list(body.iterchildren()):
        if ch.tag != qn('w:p'):
            continue
        brs = [b for b in ch.iter(qn('w:br')) if b.get(qn('w:type')) == 'page']
        if not brs:
            continue
        if not pt(ch).strip() and ch.find('.//' + qn('w:sectPr')) is None:
            body.remove(ch); rm += 1                     # 纯分页空段 → 整段删
        else:
            for b in brs:                                # 混排段 → 只删 br
                b.getparent().remove(b); rm += 1
    L("   清除旧分页符元素 = %d" % rm)

    body_sp = body.find(qn('w:sectPr'))
    if body_sp is None:
        body_sp = OxmlElement('w:sectPr'); body.append(body_sp)
    ref = hdr = None; titlepg = False; start = None; borders = None
    nfold = 0
    for ch in list(body.iterchildren()):
        if ch.tag != qn('w:p'):
            continue
        pPr = ch.find(qn('w:pPr'))
        if pPr is None:
            continue
        sp = pPr.find(qn('w:sectPr'))
        if sp is None:
            continue
        fr = sp.find(qn('w:footerReference'))
        if fr is not None and ref is None:
            ref = fr
        hr = sp.find(qn('w:headerReference'))
        if hr is not None and hdr is None:
            hdr = hr
        if sp.find(qn('w:titlePg')) is not None:
            titlepg = True
        pn = sp.find(qn('w:pgNumType'))
        if pn is not None and pn.get(qn('w:start')) is not None:
            start = pn.get(qn('w:start'))
        pb = sp.find(qn('w:pgBorders'))
        if pb is not None and borders is None:
            borders = pb
        body.remove(ch); nfold += 1
    L("   删除段内分节符段 = %d" % nfold)

    if hdr is not None and body_sp.find(qn('w:headerReference')) is None:
        insert_ordered(body_sp, hdr); L("   headerReference 已迁入 body sectPr")
    if ref is not None and body_sp.find(qn('w:footerReference')) is None:
        insert_ordered(body_sp, ref); L("   footerReference 已迁入 body sectPr")
    if borders is not None and body_sp.find(qn('w:pgBorders')) is None:
        insert_ordered(body_sp, borders); L("   pgBorders 已迁入 body sectPr")
    if titlepg and body_sp.find(qn('w:titlePg')) is None:
        insert_ordered(body_sp, OxmlElement('w:titlePg')); L("   titlePg 已补入 body sectPr")
    pn = body_sp.find(qn('w:pgNumType'))
    if pn is None:
        pn = OxmlElement('w:pgNumType'); insert_ordered(body_sp, pn)
    v = start if start is not None else '0'
    pn.set(qn('w:start'), v)
    L("   pgNumType start=%s 已就位（封面 = 第 0 页，靠 titlePg 不显示页脚）" % v)

    ins = 0; idx = 0
    for ch in list(body.iterchildren()):
        if ch.tag != qn('w:tbl'):
            continue
        idx += 1
        if idx == 1:                                     # 封面表前不加
            continue
        prev = ch.getprevious(); head_p = None
        while prev is not None:
            if prev.tag == qn('w:p') and pt(prev).strip() == TITLE:
                head_p = prev; break
            prev = prev.getprevious()
        if head_p is None:
            L("   ! 未找到明细表标题头段（表#%d）" % idx); continue
        np_ = OxmlElement('w:p')
        pPr = OxmlElement('w:pPr')
        spx = OxmlElement('w:spacing')
        spx.set(qn('w:after'), '0'); spx.set(qn('w:line'), '240'); spx.set(qn('w:lineRule'), 'auto')
        pPr.append(spx); np_.append(pPr)
        r = OxmlElement('w:r'); br = OxmlElement('w:br'); br.set(qn('w:type'), 'page')
        r.append(br); np_.append(r)
        head_p.addprevious(np_)
        ins += 1
    L("   插入分页符 = %d（明细表 %d 张）" % (ins, idx - 1))

    # ============ ① 页码标记重写 ============
    L(""); L("=" * 78); L("① 「第 1 页 / 共 M 页」标记重写（M = ceil(该栋数据行/%d)）" % rpp); L("=" * 78)
    marks = 0
    for ch in list(body.iterchildren()):
        if ch.tag != qn('w:p'):
            continue
        tx = pt(ch).strip()
        if not tx.startswith(BLDG_PREFIX):
            continue
        nxt = ch.getnext()
        while nxt is not None and nxt.tag != qn('w:tbl'):
            nxt = nxt.getnext()
        rowcnt = 0
        if nxt is not None:
            for ti in range(len(doc.tables)):
                if doc.tables[ti]._tbl is nxt:
                    rowcnt = len(doc.tables[ti].rows) - 1
                    break
        pg = math.ceil(rowcnt / rpp) if rowcnt else 1
        base = re.sub(r'[\s　]*第[\s　]*\d+[\s　]*页[\s　]*/[\s　]*共[\s　]*\d+[\s　]*页[\s　]*$', '', tx).rstrip()
        new = "%s　　　第　1　页 / 共　%d　页" % (base, pg)
        runs = ch.findall(qn('w:r'))
        if runs:
            first = runs[0]
            for r in runs[1:]:
                ch.remove(r)
            for t_ in list(first.findall(qn('w:t'))):
                first.remove(t_)
            t_ = OxmlElement('w:t'); t_.set(qn('xml:space'), 'preserve'); t_.text = new
            first.append(t_)
        marks += 1
        L("   rows=%-3d pages=%d | %s" % (rowcnt, pg, new))
    L("   共重写 %d 处" % marks)

    # ============ ② 页脚重写 ============
    L(""); L("=" * 78); L("② 页脚重写（纯段落 + w:fldSimple PAGE + 静态总页数；封面靠 titlePg 不显示）"); L("=" * 78)
    if total is None:
        total = 0
        for p_ in body.iterchildren():
            if p_.tag != qn('w:p'):
                continue
            m = re.search(r'共[\s　]*(\d+)[\s　]*页[\s　]*$', pt(p_).strip())
            if m:
                total += int(m.group(1))
        total = total or 1
    sec = doc.sections[0]
    L("   分节数 = %d（应为 1）；页脚引用 = %s" % (
        len(doc.sections),
        [r.get(qn('w:type')) + ':' + r.get(qn('r:id')) for r in body_sp.findall(qn('w:footerReference'))] or '无'))
    sec.footer.is_linked_to_previous = False
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for child in list(fp._p):
        fp._p.remove(child)
    def add_text(t, sz=9):
        r = fp.add_run(t); r.font.size = Pt(sz); return r
    def add_fld(instr, cache):
        fld = OxmlElement('w:fldSimple'); fld.set(qn('w:instr'), instr)
        r = OxmlElement('w:r'); t = OxmlElement('w:t'); t.text = str(cache)
        r.append(t); fld.append(r); fp._p.append(fld)
    add_text('第 '); add_fld(' PAGE ', '1')
    add_text(' 页 / 共 %d 页' % total)
    L("   页脚 = 「第 [PAGE] 页 / 共 %d 页」（静态总页数 = 正文页数）" % total)

    doc.save(out)
    L(""); L("   -> 已保存 %s" % out)
    d2 = Document(out)
    nb = sum(1 for b in d2.element.body.iter(qn('w:br')) if b.get(qn('w:type')) == 'page')
    L("   复核：分节数 = %d，分页符 br 数 = %d（应 = 明细表数 %d）"
      % (len(d2.sections), nb, len(d2.tables) - 1))
    return out, total


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--total', type=int, default=None,
                    help='正文总页数（不含封面）；缺省按各栋「共 M 页」求和')
    ap.add_argument('--rows-per-page', type=int, default=DEFAULT_ROWS_PER_PAGE, dest='rpp')
    ap.add_argument('--out', '-o', default=None)
    args = ap.parse_args()
    out, total = normalize(args.docx, args.out, args.total, args.rpp)
    with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'normalize_pages_out.txt'),
              'w', encoding='utf-8', newline='\n') as f:
        f.write(LOG.getvalue())
    print('\n>>> 下一步验收（必跑）: verify_pdf_layout.py "%s" --total %d' % (out, total))


if __name__ == '__main__':
    main()
