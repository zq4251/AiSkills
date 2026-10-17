# -*- coding: utf-8 -*-
"""在 WPS 原生转换的 docx 基底上做「文字级填充」：
   - 仅替换目标段落的文字
   - 段落属性 pPr、表格/单元格属性一律不动
   - 段内格式按原有 run 模板重建：ASCII 段用原 ASCII 模板，中文段用原中文模板，加粗前缀保持加粗
"""
import ast, copy, io, re, sys, zipfile
from xml.etree import ElementTree as ET

TMP = r"D:/资料/WorkBuddy/2026-10-07-09-09-53/.workbuddy/tmp/月报对比"
BASE = TMP + "/_base.docx"
OUT = TMP + "/_fixed.docx"
WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = '{%s}' % WNS

# ---- 取 redo_edits.py 里的 NEW 字典，避免二次录入 ----
tree = ast.parse(open(TMP + "/redo_edits.py", encoding="utf-8").read())
NEW = None
for n in tree.body:
    if isinstance(n, ast.Assign) and getattr(n.targets[0], 'id', None) == 'NEW':
        NEW = ast.literal_eval(n.value)
assert NEW, "未取到 NEW"

BOLD_PREFIX = {
 (5,1,2,0): "1、进度管控：", (5,1,2,1): "2、质量控制：", (5,1,2,2): "3、材料管理：",
 (5,1,2,3): "4、安全生产：", (5,1,2,4): "5、文明施工：", (5,1,2,5): "6、监理管理：",
 (5,1,2,6): "7、造价与合同管理：", (5,1,2,7): "8、技术管理：",
}
COVER_OLD = "2025 年 2 月 26 日至  2026  年 3 月 25 日"
COVER_NEW = "2026 年 2 月 26 日至  2026  年 3 月 25 日【待核实】"

def norm(s):
    return re.sub(r'\s+', '', s or '')

# ---- 命名空间 ----
z = zipfile.ZipFile(BASE)
doc_xml = z.read('word/document.xml')
for pre, uri in re.findall(rb'xmlns:(\w+)="([^"]+)"', doc_xml[:4000]):
    ET.register_namespace(pre.decode(), uri.decode())
root = ET.fromstring(doc_xml)

# ---- 定位目标段落（原文本 -> (新文本, 加粗前缀)） ----
ti = -1
targets = {}
for el in root.find(W + 'body'):
    if el.tag == W + 'tbl':
        ti += 1
        for ri, tr in enumerate(el.findall(W + 'tr'), 1):
            for ci, tc in enumerate(tr.findall(W + 'tc'), 1):
                for pi, p in enumerate(tc.findall(W + 'p')):
                    key = (ti, ri, ci, pi)
                    if key not in NEW:
                        continue
                    old = ''.join(t.text or '' for t in p.iter(W + 't'))
                    targets[norm(old)] = (NEW[key], BOLD_PREFIX.get(key))
targets[norm(COVER_OLD)] = (COVER_NEW, None)

def txt_of(p):
    return ''.join(t.text or '' for t in p.iter(W + 't'))

def runs_of(p):
    return [r for r in p.findall(W + 'r')]

def rpr_of(r):
    return r.find(W + 'rPr')

def is_bold(rp):
    if rp is None: return False
    b = rp.find(W + 'b')
    if b is not None and b.get(W + 'val') not in ('0', 'false'): return True
    bc = rp.find(W + 'bCs')
    if bc is not None and bc.get(W + 'val') not in ('0', 'false'): return True
    return False

def make_run(template_rpr, text):
    r = ET.Element(W + 'r')
    if template_rpr is not None:
        r.append(copy.deepcopy(template_rpr))
    t = ET.SubElement(r, W + 't')
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t.text = text
    return r

def segments(text):
    """按 ASCII(<128) / 非 ASCII 切段"""
    out, buf, cur = [], '', None
    for ch in text:
        k = (ord(ch) < 128)
        if cur is None or k == cur:
            buf += ch; cur = k
        else:
            out.append((buf, cur)); buf = ch; cur = k
    if buf: out.append((buf, cur))
    return out

changed = 0
warn = []
for p in list(root.iter(W + 'p')):
    t = txt_of(p)
    if not t.strip():
        continue
    item = targets.get(norm(t))
    if item is None:
        continue
    new_text, bold_prefix = item
    rs = runs_of(p)
    if not rs:
        warn.append(('无run', t[:20])); continue
    extras = [c for c in p if c.tag not in (W + 'pPr',) and c.tag != W + 'r']
    if extras:
        warn.append(('额外子元素', t[:20], [c.tag.split('}')[-1] for c in extras]))
    plain = [r for r in rs if not is_bold(rpr_of(r))]
    pool = plain or rs
    # 中文模板：非加粗 run 中 CJK 字符最多者
    cjk_tpl = max(pool, key=lambda r: sum(1 for c in txt_of(r) if ord(c) >= 128))
    cjk_rpr = rpr_of(cjk_tpl)
    # ASCII 模板：非加粗 run 中首个含 ASCII 者
    ascii_rpr = None
    for r in pool:
        if any(ord(c) < 128 for c in txt_of(r)):
            ascii_rpr = rpr_of(r); break
    if ascii_rpr is None:
        ascii_rpr = cjk_rpr
    bold_rpr = None
    for r in rs:
        if is_bold(rpr_of(r)):
            bold_rpr = rpr_of(r); break

    new_children = []
    pPr = p.find(W + 'pPr')
    if pPr is not None:
        new_children.append(pPr)
    rest = new_text
    if bold_prefix and new_text.startswith(bold_prefix) and bold_rpr is not None:
        new_children.append(make_run(bold_rpr, bold_prefix))
        rest = new_text[len(bold_prefix):]
    for seg, is_ascii in segments(rest):
        new_children.append(make_run(ascii_rpr if is_ascii else cjk_rpr, seg))
    for c in extras:
        new_children.append(c)
    p[:] = new_children
    changed += 1

print("已重建段落数:", changed, "/ 目标文本条目:", len(targets))
if warn:
    print("警告:")
    for w_ in warn: print("   ", w_)
if changed != len(targets):
    missing = [k for k in targets if True]
    print("!! 命中数不等于目标数，终止")
    sys.exit(1)

# ---- 重新打包 ----
zin = zipfile.ZipFile(BASE)
zout = zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED)
for item in zin.infolist():
    data = zin.read(item.filename)
    if item.filename == 'word/document.xml':
        buf = io.BytesIO()
        ET.ElementTree(root).write(buf, encoding='utf-8', xml_declaration=True)
        data = buf.getvalue()
    zout.writestr(item, data)
zout.close()
print("wrote", OUT)
