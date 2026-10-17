# -*- coding: utf-8 -*-
"""
监理例会纪要 · 自动编号核查器（配合 add_auto_numbering.py）

用法：
    python verify_numbering.py --target "xxx.docx"
    python verify_numbering.py --target xxx.docx --baseline "030.docx"      # pPr 形态同构比对
    python verify_numbering.py --target xxx.docx --vs "xxx_备份_20260919.docx"  # 正文前后比对
    python verify_numbering.py --target xxx.docx --vs bak.docx --strict     # 非去前缀改动即判不通过

退出码：0 = 通过；1 = 存在异常。
"""
import argparse, difflib, re, sys, zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
def q(t): return f'{{{W}}}{t}'
DEFAULT_BASELINE = (r'D:\项目\黄石二中\15.【十五】例会纪要、第一次工地会议纪要、专题会议纪要'
                    r'\1、例会纪要、第一次工地会议纪要\黄石二中工程例会纪要030-20260915.docx')
SPEC_IND = {'left': '635', 'leftChars': '0', 'hanging': '425', 'firstLineChars': '0'}
ORDER = ['pStyle','keepNext','keepLines','pageBreakBefore','framePr','widowControl',
         'numPr','suppressLineNumbers','pBdr','shd','tabs','suppressAutoHyphens',
         'kinsoku','wordWrap','overflowPunct','topLinePunct','autoSpaceDE','autoSpaceDN',
         'bidi','adjustRightInd','snapToGrid','spacing','ind','contextualSpacing',
         'mirrorIndents','suppressOverlap','jc','textDirection','textAlignment',
         'textboxTightWrap','outlineLvl','divId','cnfStyle','rPr','sectPr','pPrChange']
HDR_RE = [
    re.compile(r'^(施工总承包单位|监理单位|代建单位|跟审单位|设计单位|勘察单位|建设单位)[：:]'),
    re.compile(r'^[一二三四五六七八九十]+、'), re.compile(r'^\d+、'), re.compile(r'^注[：:]'),
    re.compile(r'^(项目监理机构|总监理工程师)'), re.compile(r'^20\d{2}年\d{1,2}月\d{1,2}日'),
    re.compile(r'^.{2,8}领导对近期工作提出以下要求[：:]$'),
    re.compile(r'^(设计进度|下周计划|需协调事项)[：:]$'),
]
STRIP_RE = re.compile(r'^\s*(?:\d{1,2}[\.、]\s+|[（(]\d{1,2}[）)]\s*)')

def qn(el): return etree.QName(el).localname
def run_text(p): return ''.join(t.text or '' for t in p.iter(q('t')))

def is_bold(p):
    """必须判 w:val：正文段普遍带 <w:b w:val="0"/> 显式取消加粗"""
    for r in p.findall(q('r')):
        rPr = r.find(q('rPr'))
        if rPr is None: continue
        b = rPr.find(q('b'))
        if b is not None:
            v = b.get(q('val'))
            if v is None or str(v).lower() not in ('0', 'false', 'off'):
                return True
    return False

def tc_paras(path):
    root = etree.fromstring(zipfile.ZipFile(path).read('word/document.xml'))
    tbl = root.find('.//' + q('tbl'))
    return tbl.findall(q('tr'))[7].findall(q('tc'))[0].findall(q('p'))

def classify(p):
    """⚠️ 不要用「以『：』结尾」泛化判定标题 —— 正文首条常为
    `经现场巡查，截至9月8日，各区域进度核查如下：`（030 定稿中该段带编号）。
    真实标题由「加粗 / 右对齐 / HDR_RE 显式模式」覆盖（2026-09-19 踩坑）。"""
    txt = run_text(p)
    if not txt.strip(): return 'empty'
    pPr = p.find(q('pPr'))
    jc = pPr.find(q('jc')) if pPr is not None else None
    if jc is not None and jc.get(q('val')) == 'right': return 'header'
    if is_bold(p): return 'header'
    if any(rx.match(txt) for rx in HDR_RE): return 'header'
    return 'body'

def norm_pPr(p):
    pPr = p.find(q('pPr'))
    if pPr is None: return None
    x = etree.tostring(pPr).decode()
    x = re.sub(r' xmlns:[a-zA-Z0-9]+="[^"]*"', '', x)
    return re.sub(r'(<w:numId w:val=")\d+(")', r'\1N\2', x)

def blocks_of(paras):
    kinds = [classify(p) for p in paras]
    blocks, cur = [], []
    for i, k in enumerate(kinds):
        if k == 'body': cur.append(i)
        elif k == 'header':
            if cur: blocks.append(cur)
            cur = []
    if cur: blocks.append(cur)
    return kinds, blocks

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--target', required=True)
    ap.add_argument('--baseline', default=DEFAULT_BASELINE)
    ap.add_argument('--vs', default=None, help='改动前文件，做正文文本比对')
    ap.add_argument('--strict', action='store_true', help='--vs 的非去前缀改动也判为不通过')
    a = ap.parse_args()

    fails, warns = [], []
    z = zipfile.ZipFile(a.target)

    print('=== 1. 包结构 ===')
    has_num = 'word/numbering.xml' in z.namelist()
    ct = z.read('[Content_Types].xml').decode()
    rels = z.read('word/_rels/document.xml.rels').decode()
    ok_pkg = has_num and 'relationships/numbering' in rels and '/word/numbering.xml' in ct
    print('  numbering.xml:', has_num, '| rel:', 'relationships/numbering' in rels,
          '| content-type:', '/word/numbering.xml' in ct)
    if not ok_pkg: fails.append('包结构缺件：numbering.xml / rel / content-type 未全部到位')

    print('=== 2. 编号定义 ===')
    if has_num:
        nr = etree.fromstring(z.read('word/numbering.xml'))
        nums = {n.get(q('numId')): n.find(q('abstractNumId')).get(q('val')) for n in nr.findall(q('num'))}
        absmap = {x.get(q('abstractNumId')): x for x in nr.findall(q('abstractNum'))}
        bad_fmt = []
        for nid, aid in nums.items():
            lv = absmap[aid].find(q('lvl'))
            triple = (lv.find(q('numFmt')).get(q('val')), lv.find(q('lvlText')).get(q('val')),
                      lv.find(q('start')).get(q('val')))
            if triple != ('decimal', '(%1)', '1'): bad_fmt.append((nid,) + triple)
        print(f'  号池 {len(nums)} 组；非 decimal/(%1)/1 的定义：{bad_fmt or "无"}')
        if bad_fmt: fails.append(f'编号定义异常 {len(bad_fmt)} 组')
        if len(set(nums.values())) != len(nums):
            warns.append('多个 numId 共用同一 abstractNum —— 可能导致编号不重起')
    else:
        nums = {}

    print('=== 3. 逐段编号 ===')
    paras = tc_paras(a.target)
    kinds, blocks = blocks_of(paras)
    expect = sum(len(b) for b in blocks)
    print(f'  段落 {len(paras)}　板块 {len(blocks)}　应编号 {expect} 段')
    for bi, b in enumerate(blocks, 1):
        print(f'   板块{bi:>2} {len(b):>2}条 p[{b[0]}]–p[{b[-1]}]  {run_text(paras[b[0]])[:30]}')

    n_ok, seen_ids = 0, set()
    for bi, b in enumerate(blocks, 1):
        seen = set()
        for i in b:
            p = paras[i]
            pPr = p.find(q('pPr'))
            n = pPr.find(q('numPr')) if pPr is not None else None
            if n is None:
                fails.append(f'p[{i}] 缺 numPr'); continue
            nid = n.find(q('numId')).get(q('val'))
            ilvl = n.find(q('ilvl')).get(q('val'))
            seen.add(nid); seen_ids.add(nid)
            if nid != str(bi): fails.append(f'p[{i}] numId={nid} 期望 {bi}')
            if ilvl != '0': fails.append(f'p[{i}] ilvl={ilvl} 期望 0')
            ind = pPr.find(q('ind'))
            got = {k.split('}')[-1]: v for k, v in ind.attrib.items()} if ind is not None else None
            if got != SPEC_IND: fails.append(f'p[{i}] ind={got} 期望 {SPEC_IND}')
            order = [qn(c) for c in pPr if qn(c) in ORDER]
            if order != sorted(order, key=lambda x: ORDER.index(x)):
                fails.append(f'p[{i}] pPr 子元素顺序非法：{order}')
            n_ok += 1
        if len(seen) != 1: fails.append(f'板块{bi} 内出现多个 numId：{seen}')
    print(f'  编号合规 {n_ok} / {expect} 段')
    if expect and n_ok == 0:
        warns.append('未识别到任何编号段 —— 请人工复核「明细条目段」判定规则')

    print('=== 4. 标题段误带编号 / 手工前缀残留 ===')
    bad_hdr = [i for i, k in enumerate(kinds) if k == 'header'
               and paras[i].find(q('pPr')) is not None
               and paras[i].find(q('pPr')).find(q('numPr')) is not None]
    print('  标题段误带编号:', bad_hdr or '无')
    if bad_hdr: fails.append(f'{len(bad_hdr)} 个标题段误带编号')
    stray = [(i, run_text(paras[i])[:26]) for i, k in enumerate(kinds)
             if k == 'body' and STRIP_RE.match(run_text(paras[i]) or '')]
    print('  正文手工前缀残留:', stray or '无')
    if stray: fails.append(f'{len(stray)} 段正文仍有手工序号前缀')

    print('=== 5. 与基准 pPr 形态同构 ===')
    if a.baseline:
        bset = {norm_pPr(p) for p in tc_paras(a.baseline)
                if classify(p) == 'body' and p.find(q('pPr')) is not None}
        tset = {norm_pPr(p) for p in paras
                if classify(p) == 'body' and p.find(q('pPr')) is not None}
        extra = tset - bset
        print(f'  基准 {len(bset)} 种形态；本文件 {len(tset)} 种；超出基准 {len(extra)} 种')
        for e in list(extra)[:5]: print('   ', e[:140])
        if extra: fails.append(f'{len(extra)} 种 pPr 形态与基准不一致')

    print('=== 6. 正文文本前后比对 ===')
    if a.vs:
        old = [run_text(p) for p in tc_paras(a.vs)]
        new = [run_text(p) for p in paras]
        print(f'  段落数 old/new = {len(old)}/{len(new)}')
        if len(old) != len(new):
            warns.append(f'段落数由 {len(old)} 变为 {len(new)}（{len(old)-len(new):+d}）'
                         '—— 用户在 Word 中保存时会清理尾部空段，属正常；如非预期需人工确认')
        sm = difflib.SequenceMatcher(None, old, new, autojunk=False)
        prefix_diff, other_diff, structural = [], [], []
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == 'equal': continue
            pairs = list(zip(range(i1, i2), range(j1, j2)))
            if tag != 'replace' or (i2 - i1) != (j2 - j1):
                structural.append((tag, i1, i2, j1, j2))
                continue
            for oi, nj in pairs:
                if STRIP_RE.match(old[oi] or ''):
                    prefix_diff.append(oi)
                else:
                    other_diff.append((oi, old[oi], new[nj]))
        print(f'  去手工前缀改动 {len(prefix_diff)} 段：{prefix_diff}')
        print(f'  其他改动 {len(other_diff)} 段')
        for i, x, y in other_diff:
            print(f'   p[{i}] 旧: {x[:46]}')
            print(f'        新: {y[:46]}')
        if structural:
            print(f'  结构性增删 {len(structural)} 处（非逐段替换）')
            for tag, i1, i2, j1, j2 in structural[:8]:
                print(f'   {tag}: old[{i1}:{i2}] -> new[{j1}:{j2}]')
        if other_diff or structural:
            if a.strict:
                fails.append(f'--vs 检出非去前缀改动：其他 {len(other_diff)} 段 / 结构 {len(structural)} 处')
            else:
                warns.append(f'--vs 检出非去前缀改动：其他 {len(other_diff)} 段 / 结构 {len(structural)} 处（人工确认，或加 --strict 判为不通过）')

    print('=== 7. 文件可读性 & 尾部空段 ===')
    try:
        from docx import Document
        d = Document(a.target)
        print(f'  python-docx 打开成功，表格 {len(d.tables)}，首表 {len(d.tables[0].rows)} 行')
    except Exception as e:
        fails.append(f'python-docx 打开失败：{e}')
    tail = 0
    for p in reversed(paras):
        if run_text(p).strip(): break
        tail += 1
    print(f'  尾部空段 {tail} 段')

    print('\n=== 核查结论 ===')
    for w in warns: print('  ⚠️', w)
    if fails:
        for f in fails: print('  ✗', f)
        print(f'  未通过，异常 {len(fails)} 项')
        sys.exit(1)
    print('  ✓ 通过：编号格式与基准一致' + ('，正文无越界改动' if a.vs and not warns else ''))
    sys.exit(0)


if __name__ == '__main__':
    main()
