# -*- coding: utf-8 -*-
"""
监理例会纪要 · 自动段落编号加装器
格式基准 = 030 定稿（2026-09-15）：「（1）（2）（3）」Word 自动编号，每板块独立从（1）起算。

用法：
    python add_auto_numbering.py --target "黄石二中工程例会纪要031-20260922.docx"
    python add_auto_numbering.py --target xxx.docx --dry-run        # 只看识别结果，不落盘
    python add_auto_numbering.py --target xxx.docx --source 基准.docx --no-backup

机制：
  1) 备份 target 为 ..._备份_YYYYMMDD.docx；被占用则另存 ..._编号版.docx（不覆盖）
  2) 从 source（默认 030 基准）搬运 word/numbering.xml，并补齐 rel 与 [Content_Types]
     —— 纪要 ≤029 期包内**根本没有 numbering.xml**，只加 w:numPr 不会生效
     —— 板块数 > 源文件号池时，按模板自动续造 abstractNum/num
  3) 自动识别板块：连续「明细条目段」= 一个板块 → 分配独立 numId，各自从（1）起算
  4) 注入 w:numPr(ilvl=0) + w:ind left=635 hanging=425，并删除原有 firstLine 缩进
  5) 去手工序号前缀（跨 run；`1. ` / `1、` / `(1)` / `（1）`）

「明细条目段」判定（不编号的对象）：加粗段 / 右对齐段 / 单位抬头 / 「一、」「1、」式标题 /
「XXX：」短句 / 签章段 / 日期段。空段忽略（既不加编号，也不切断板块）。
"""
import argparse, datetime, os, re, shutil, sys, zipfile
from copy import deepcopy
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
def q(t): return f'{{{W}}}{t}'

DEFAULT_SOURCE = (r'D:\项目\黄石二中\15.【十五】例会纪要、第一次工地会议纪要、专题会议纪要'
                  r'\1、例会纪要、第一次工地会议纪要\黄石二中工程例会纪要030-20260915.docx')

# CT_PPr 子元素法定顺序（numPr 必须在 spacing 前、ind 在 jc 前，否则 Word 报错）
ORDER = ['pStyle','keepNext','keepLines','pageBreakBefore','framePr','widowControl',
         'numPr','suppressLineNumbers','pBdr','shd','tabs','suppressAutoHyphens',
         'kinsoku','wordWrap','overflowPunct','topLinePunct','autoSpaceDE','autoSpaceDN',
         'bidi','adjustRightInd','snapToGrid','spacing','ind','contextualSpacing',
         'mirrorIndents','suppressOverlap','jc','textDirection','textAlignment',
         'textboxTightWrap','outlineLvl','divId','cnfStyle','rPr','sectPr','pPrChange']

HDR_RE = [
    re.compile(r'^(施工总承包单位|监理单位|代建单位|跟审单位|设计单位|勘察单位|建设单位)[：:]'),
    re.compile(r'^[一二三四五六七八九十]+、'),
    re.compile(r'^\d+、'),
    re.compile(r'^注[：:]'),
    re.compile(r'^(项目监理机构|总监理工程师)'),
    re.compile(r'^20\d{2}年\d{1,2}月\d{1,2}日'),
    re.compile(r'^.{2,8}领导对近期工作提出以下要求[：:]$'),
    re.compile(r'^(设计进度|下周计划|需协调事项)[：:]$'),
]
# 手工序号前缀：必须带空格，避免误伤 "1.5米" 之类
STRIP_RE = re.compile(r'^\s*(?:\d{1,2}[\.、]\s+|[（(]\d{1,2}[）)]\s*)')
NUM_SPEC_IND = [('left', '635'), ('leftChars', '0'), ('hanging', '425'), ('firstLineChars', '0')]


def insert_ordered(pPr, el):
    idx = ORDER.index(etree.QName(el).localname)
    pos = len(pPr)
    for i, child in enumerate(pPr):
        cn = etree.QName(child).localname
        if cn in ORDER and ORDER.index(cn) > idx:
            pos = i
            break
    pPr.insert(pos, el)


def run_text(p):
    return ''.join(t.text or '' for t in p.iter(q('t')))


def is_bold(p):
    """⚠️ 必须判 w:val —— 纪要正文段普遍带 <w:b w:val="0"/>（显式关闭加粗），
    若只判「b 元素是否存在」会把全部正文误判为标题（2026-09-19 踩坑）。"""
    for r in p.findall(q('r')):
        rPr = r.find(q('rPr'))
        if rPr is None:
            continue
        b = rPr.find(q('b'))
        if b is not None:
            v = b.get(q('val'))
            if v is None or str(v).lower() not in ('0', 'false', 'off'):
                return True
    return False


def get_jc(p):
    pPr = p.find(q('pPr'))
    if pPr is not None:
        jc = pPr.find(q('jc'))
        if jc is not None:
            return jc.get(q('val'))
    return None


def classify(p):
    """return 'empty' | 'header' | 'body'

    ⚠️ 不要用「以『：』结尾」泛化判定标题 —— 正文首条常为
    `经现场巡查，截至9月8日，各区域进度核查如下：`（030 定稿中该段 numId=13，是带编号条目）。
    真实标题已由「加粗 / 右对齐 / HDR_RE 显式模式」全覆盖（2026-09-19 踩坑）。
    """
    txt = run_text(p)
    if not txt.strip():
        return 'empty'
    if get_jc(p) == 'right':
        return 'header'
    if is_bold(p):
        return 'header'
    if any(rx.match(txt) for rx in HDR_RE):
        return 'header'
    return 'body'


def strip_prefix(p):
    ts = [t for t in p.iter(q('t'))]
    joined = ''.join(t.text or '' for t in ts)
    m = STRIP_RE.match(joined)
    if not m:
        return None
    remain = m.end()
    for t in ts:
        s = t.text or ''
        if remain <= 0:
            break
        take = min(remain, len(s))
        t.text = s[take:] if take < len(s) else ''
        remain -= take
    return m.group(0)


def build_numbering(source_path, need):
    """取源 numbering.xml；号池不足时按模板续造。返回 (xml_bytes, [numId...])"""
    root = etree.fromstring(zipfile.ZipFile(source_path).read('word/numbering.xml'))
    nums = root.findall(q('num'))
    abs_list = root.findall(q('abstractNum'))
    if not nums or not abs_list:
        raise SystemExit('源文件 numbering.xml 无可用编号定义')
    while len(nums) < need:
        first_num_idx = list(root).index(root.find(q('num')))
        new_abs = deepcopy(abs_list[0])
        max_abs = max(int(a.get(q('abstractNumId'))) for a in abs_list) + 1
        new_abs.set(q('abstractNumId'), str(max_abs))
        for tag in ('nsid', 'tmpl'):
            e = new_abs.find(q(tag))
            if e is not None:
                e.set(q('val'), '%08X' % (0x90000000 + max_abs))
        root.insert(first_num_idx, new_abs)
        abs_list.append(new_abs)
        new_num = etree.Element(q('num'))
        new_num.set(q('numId'), str(max(int(n.get(q('numId'))) for n in nums) + 1))
        aid = etree.SubElement(new_num, q('abstractNumId'))
        aid.set(q('val'), str(max_abs))
        root.append(new_num)
        nums = root.findall(q('num'))
    ids = sorted(int(n.get(q('numId'))) for n in nums)
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True), ids[:need]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--target', required=True)
    ap.add_argument('--source', default=DEFAULT_SOURCE, help='编号定义来源（默认 030 基准）')
    ap.add_argument('--dry-run', action='store_true')
    ap.add_argument('--no-backup', action='store_true')
    ap.add_argument('--keep-prefix', action='store_true', help='保留正文中的手工序号前缀（默认删除）')
    a = ap.parse_args()

    if not os.path.exists(a.target):
        sys.exit(f'目标文件不存在：{a.target}')
    if not os.path.exists(a.source):
        sys.exit(f'基准文件不存在：{a.source}')

    zin = zipfile.ZipFile(a.target)
    doc = etree.fromstring(zin.read('word/document.xml'))
    tbl = doc.find('.//' + q('tbl'))
    if tbl is None:
        sys.exit('未找到会议内容表')
    tc = tbl.findall(q('tr'))[7].findall(q('tc'))[0]
    paras = tc.findall(q('p'))

    kinds = [classify(p) for p in paras]

    # 连续 body 段 = 一个板块
    blocks, cur = [], []
    for i, k in enumerate(kinds):
        if k == 'body':
            cur.append(i)
        elif k == 'header':
            if cur:
                blocks.append(cur)
            cur = []
        # empty：忽略，不切断
    if cur:
        blocks.append(cur)

    print(f'段落总数 {len(paras)}　识别板块 {len(blocks)} 个　应编号 {sum(len(b) for b in blocks)} 段')
    for bi, b in enumerate(blocks, 1):
        print(f'  板块{bi:>2} numId={bi:<2} {len(b):>2}条　p[{b[0]}]–p[{b[-1]}]　{run_text(paras[b[0]])[:34]}')

    unnumbered = [i for i, k in enumerate(kinds) if k == 'body']
    if not unnumbered:
        print('⚠️ 未识别到任何明细条目段，请人工复核判定规则')
    # 前缀残留预警
    stray = [(i, run_text(paras[i])[:30]) for i in unnumbered
             if re.match(r'^\s*\d{1,2}[\.、]', run_text(paras[i]) or '')]
    if stray:
        print(f'提示：{len(stray)} 段正文以数字+点号开头，逐条判定是否需去前缀：')
        for i, s in stray:
            print(f'   p[{i}] {s}')

    if a.dry_run:
        print('[dry-run] 未落盘')
        return

    if not a.no_backup:
        stamp = datetime.date.today().strftime('%Y%m%d')
        bak = a.target[:-5] + f'_备份_{stamp}.docx'
        if os.path.exists(bak):
            print('[备份] 已存在，跳过:', os.path.basename(bak))
        else:
            shutil.copy2(a.target, bak)
            print('[备份] ->', os.path.basename(bak))

    for bi, b in enumerate(blocks, 1):
        for i in b:
            p = paras[i]
            pPr = p.find(q('pPr'))
            if pPr is None:
                pPr = etree.Element(q('pPr'))
                p.insert(0, pPr)
            for tag in ('numPr', 'ind'):
                for old in pPr.findall(q(tag)):
                    pPr.remove(old)
            numPr = etree.Element(q('numPr'))
            ilvl = etree.SubElement(numPr, q('ilvl')); ilvl.set(q('val'), '0')
            nid = etree.SubElement(numPr, q('numId')); nid.set(q('val'), str(bi))
            insert_ordered(pPr, numPr)
            ind = etree.Element(q('ind'))
            for k, v in NUM_SPEC_IND:
                ind.set(q(k), v)
            insert_ordered(pPr, ind)

    stripped = 0
    if not a.keep_prefix:
        for b in blocks:
            for i in b:
                if strip_prefix(paras[i]):
                    stripped += 1
        print(f'[去前缀] 共 {stripped} 段')

    num_xml, ids = build_numbering(a.source, len(blocks))
    print(f'[编号定义] 需要 {len(blocks)} 组，numId 实配 {ids}')

    ct = zin.read('[Content_Types].xml').decode('utf-8')
    if '/word/numbering.xml' not in ct:
        ct = ct.replace('</Types>',
                        '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>')
    rels = zin.read('word/_rels/document.xml.rels').decode('utf-8')
    if 'relationships/numbering' not in rels:
        used = set(re.findall(r'Id="(rId\d+)"', rels))
        rid = next(f'rId{n}' for n in range(1, 100) if f'rId{n}' not in used)
        rels = rels.replace('</Relationships>',
                            f'<Relationship Id="{rid}" Type="{R}/numbering" Target="numbering.xml"/></Relationships>')
        print(f'[关系] {rid} -> numbering.xml')

    tmp = a.target[:-5] + '.__num_tmp.docx'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
        for it in zin.infolist():
            if it.filename == 'word/numbering.xml':
                continue
            data = zin.read(it.filename)
            if it.filename == 'word/document.xml':
                data = etree.tostring(doc, xml_declaration=True, encoding='UTF-8', standalone=True)
            elif it.filename == '[Content_Types].xml':
                data = ct.encode('utf-8')
            elif it.filename == 'word/_rels/document.xml.rels':
                data = rels.encode('utf-8')
            zo.writestr(it, data)
        zo.writestr('word/numbering.xml', num_xml)
    zin.close()

    try:
        os.replace(tmp, a.target)
        print('[落盘] 已覆盖:', a.target)
    except PermissionError:
        alt = a.target[:-5] + '_编号版.docx'
        shutil.copy2(tmp, alt)
        os.remove(tmp)
        print('[占用] 原文件被占用，另存为:', alt)
    print('→ 下一步：python verify_numbering.py --target "<上一步输出>"')


if __name__ == '__main__':
    main()
