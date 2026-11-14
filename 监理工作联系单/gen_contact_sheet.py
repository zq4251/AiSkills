# -*- coding: utf-8 -*-
"""监理工作联系单（C1）生成器 v2 —— 模板填充 + 单页压缩引擎。

两种模式：
  1) 模板模式（推荐）：--tpl "工作联系单-模板.docx"
     替换占位符 [编号] / [事由] / [内容]，正文拆为独立段（首行缩进 2 字符）。
  2) 定稿延续模式（兼容旧用法）：--src "上一份定稿.docx"
     段落 XML 级替换，版式零漂移。

压缩引擎 --fit-one-page 为**分级阶梯**，逐档应用并逐档实测真实页数，命中即停：
  L1 关闭文档网格 w:docGrid（前提：不关网格，行距设置会被网格吸收而失效）
  L2 删表格内多余空段
  L3 正文行距 固定 18pt（12pt 字号的 1.5 倍等值）
  L4 正文行距 固定 17pt
  L5 正文行距 固定 16pt
  L6 左右页边距 3.18→1.5cm，表格同步加宽至版心（17.15→18.0cm）
  L7 正文行距 固定 15pt
  L8 字号 12→11pt（**默认禁止**，需显式 --allow-font-shrink）
  L9 仍超 1 页 → 不硬压，输出真实页数 + 精简建议

用法：
  python gen_contact_sheet.py --tpl <模板.docx> --out <新docx> --json <content.json> --fit-one-page
"""
import argparse
import copy
import json
import os
import re
import sys

from docx import Document
from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

# ---------------- 常量 ----------------
SIGN_KEYS = ('发文单位', '签发人', '日')
# 单页容量经验上限（12pt 字号、A4 纵向、不加宽；2026-10-21 实测标定）
CAP_CHARS = 930
CAP_PARAS = 19

# 编号自增：从「工作联系单NNN*」中取已占用最大号（兼容 -打印 / (1) / 带空格 等变体）；
# 「_备份 / _测试 / 模板」等旁支文件不参与取号（2026-10-25 约定）
SEQ_RE = re.compile(r'^工作联系单\s*(\d{3})', re.I)


def next_seq(dirpath, start=1):
    """扫描目录内已占用编号，返回最大号 +1。目录不存在或无正名文件时返回 start。"""
    if not dirpath or not os.path.isdir(dirpath):
        return start
    mx = 0
    for fn in os.listdir(dirpath):
        if '备份' in fn or '测试' in fn or '模板' in fn:
            continue
        m = SEQ_RE.match(fn)
        if m:
            mx = max(mx, int(m.group(1)))
    return (mx + 1) if mx else start



# ---------------- 基础 XML 工具 ----------------
def set_text(p_el, text):
    """段落文字换成 text，保留首个 run 的字体/字号，删除其余 run。"""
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


def clone_para(p_el, text):
    """以 p_el 为格式模板克隆一段并写入 text。"""
    new = copy.deepcopy(p_el)
    for br in new.findall('.//' + qn('w:br')):
        br.getparent().remove(br)
    runs = new.findall(qn('w:r'))
    if not runs:
        return new
    for r in runs[1:]:
        new.remove(r)
    ts = runs[0].findall(qn('w:t'))
    for t in ts[1:]:
        runs[0].remove(t)
    if ts:
        ts[0].text = text
        ts[0].set(qn('xml:space'), 'preserve')
    else:
        t = OxmlElement('w:t')
        t.text = text
        t.set(qn('xml:space'), 'preserve')
        runs[0].append(t)
    return new


def get_or_add(parent, tag):
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        parent.append(el)
    return el


def set_bold(p_el, bold=False):
    """关/开段落内所有 run 的粗体。只改已存在的 w:b / w:bCs 的 val，
    不新增元素——避免破坏 rPr 的 schema 子元素顺序。"""
    val = '1' if bold else '0'
    for r in p_el.findall(qn('w:r')):
        rPr = r.find(qn('w:rPr'))
        if rPr is None:
            continue
        for tag in ('w:b', 'w:bCs'):
            el = rPr.find(qn(tag))
            if el is not None:
                el.set(qn('w:val'), val)


def set_ind(p_el, first_chars=200, left=0):
    """改写段落缩进：首行缩进 N/100 字符，左缩进 0，清掉悬挂。"""
    pPr = get_or_add(p_el, 'w:pPr')
    ind = get_or_add(pPr, 'w:ind')
    for k in ('w:hanging', 'w:hangingChars', 'w:firstLine', 'w:firstLineChars',
              'w:left', 'w:leftChars', 'w:right', 'w:rightChars'):
        if ind.get(qn(k)) is not None:
            del ind.attrib[qn(k)]
    ind.set(qn('w:left'), str(left))
    ind.set(qn('w:leftChars'), '0')
    if first_chars:
        ind.set(qn('w:firstLine'), str(int(first_chars * 2.1)))   # 200 → 420 twips
        ind.set(qn('w:firstLineChars'), str(first_chars))


def find_paras(paras, pred):
    return [i for i, p in enumerate(paras) if pred(p.text.strip())]


# ---------------- 填充：模板模式 ----------------
def fill_template(d, cfg):
    """在占位符模板上填内容。返回 (正文段数, 正文字数)。"""
    # 1) 编号：body 级「工程名称…编号：[编号]」行（默认自增填写，--keep-seq 保留源编号）
    seq_txt = '' if (cfg.get('_keep_seq') or not cfg.get('_seq')) else str(cfg['_seq'])
    for par in d.paragraphs:
        if '编号' in par.text:
            for r in par.runs:
                if re.search(r'\[\s*编号\s*\]', r.text):
                    r.text = re.sub(r'\[\s*编号\s*\]', seq_txt, r.text)
                elif re.fullmatch(r'\d+', r.text.strip()):
                    r.text = ''

    cell = d.tables[0].cell(0, 0)
    ps = cell.paragraphs

    # 2) 事由
    i_shiyou = None
    i_content = None
    for i, p in enumerate(ps):
        t = p.text.strip()
        if t.startswith('事由：') and i_shiyou is None:
            i_shiyou = i
        elif t.startswith('内容：') and i_content is None:
            i_content = i
    if i_shiyou is None or i_content is None:
        print('ERROR: 模板缺少「事由：」或「内容：」占位段', file=sys.stderr)
        sys.exit(2)

    if cfg.get('事由'):
        set_text(ps[i_shiyou]._p, '事由：' + cfg['事由'])

    # 3) 内容：清掉软换行与 [内容]，只留「内容：」
    p_content = ps[i_content]._p
    for r in list(p_content.findall(qn('w:r'))):
        for br in r.findall(qn('w:br')):
            r.remove(br)
        for t in r.findall(qn('w:t')):
            if t.text and '[' in t.text:
                t.text = ''

    body = cfg.get('正文') or []
    if not body:
        body = ([cfg['说明']] if cfg.get('说明') else []) + \
               ([cfg['引导']] if cfg.get('引导') else []) + \
               list(cfg.get('条目') or []) + \
               ([cfg['结尾']] if cfg.get('结尾') else [])

    anchor = p_content
    n_chars = 0
    for txt in body:
        new = clone_para(p_content, txt)
        set_ind(new, first_chars=200, left=0)      # 正文：首行缩进 2 字符
        set_bold(new, False)                       # 正文不得继承「内容：」的粗体
        anchor.addnext(new)
        anchor = new
        n_chars += len(txt)

    # 4) 日期
    if cfg.get('日期'):
        for p in cell.paragraphs:
            if p.text.strip().startswith('日'):
                set_text(p._p, '日  期 %s     ' % cfg['日期'])
                break

    return len(body), n_chars


# ---------------- 填充：定稿延续模式 ----------------
def fill_from_draft(d, cfg):
    cell = d.tables[0].cell(0, 0)
    ps = cell.paragraphs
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

    body_start = idx['neirong'] + 1
    body_end = idx['fawen'] - 1
    while body_end > body_start and not ps[body_end].text.strip():
        body_end -= 1
    if body_end < body_start + 2:
        print('ERROR: 正文块结构异常', file=sys.stderr)
        sys.exit(2)

    tpl_item = copy.deepcopy(ps[body_start + 2]._p)
    tpl_close = copy.deepcopy(ps[body_end]._p)

    set_text(ps[idx['shiyou']]._p, '事由：' + cfg['事由'])
    set_text(ps[body_start]._p, cfg['说明'])
    set_text(ps[body_start + 1]._p, cfg['引导'])
    anchor = ps[body_start + 1]._p

    for i in range(body_start + 2, body_end + 1):
        el = ps[i]._p
        el.getparent().remove(el)

    n_chars = len(cfg['说明']) + len(cfg['引导'])
    for txt in list(cfg.get('条目', [])) + [cfg['结尾']]:
        new = copy.deepcopy(tpl_close if txt == cfg['结尾'] else tpl_item)
        set_text(new, txt)
        anchor.addnext(new)
        anchor = new
        n_chars += len(txt)

    if cfg.get('日期'):
        for par in cell.paragraphs:
            if par.text.strip().startswith('日'):
                set_text(par._p, '日  期      %s      ' % cfg['日期'])
                break
    return len(cfg.get('条目', [])) + 3, n_chars


# ---------------- 页数检测 ----------------
class PageCounter:
    """复用一个 WPS 实例，避免反复启动。"""

    def __init__(self):
        self.app = None
        self.ok = False
        try:
            import win32com.client
            self.app = win32com.client.Dispatch('KWPS.Application')
            self.app.Visible = False
            self.app.DisplayAlerts = False
            self.ok = True
        except Exception as e:
            print('WARN: 页数检测不可用（缺 pywin32/WPS）: %s' % e, file=sys.stderr)

    def pages(self, path):
        if not self.ok:
            return None
        try:
            doc = self.app.Documents.Open(os.path.abspath(path), ReadOnly=True)
            n = doc.ComputeStatistics(2)
            doc.Close(False)
            return n
        except Exception as e:
            print('WARN: 页数检测失败: %s' % e, file=sys.stderr)
            return None

    def quit(self):
        if self.ok:
            try:
                self.app.Quit()
            except Exception:
                pass


# ---------------- 压缩档位 ----------------
def z_grid_off(d):
    for s in d.sections:
        dg = get_or_add(s._sectPr, 'w:docGrid')
        dg.set(qn('w:type'), 'none')


def z_trim_blanks(d):
    """删表格内空段：落款「发文单位」前保留 1 个空行（公文落款留白），其余全删。

    落款后的空段必须删——表格底边要包住它们，会白白撑高整表。
    """
    cell = d.tables[0].cell(0, 0)
    ps = cell.paragraphs
    i_fawen = None
    for i, p in enumerate(ps):
        if p.text.strip().startswith('发文单位'):
            i_fawen = i
            break
    keep_el = None
    if i_fawen is not None and i_fawen > 0 and not ps[i_fawen - 1].text.strip():
        keep_el = ps[i_fawen - 1]._p
    removed = 0
    for p in ps:
        if p.text.strip():
            continue
        el = p._p
        if el is keep_el:
            continue
        el.getparent().remove(el)
        removed += 1
    return removed


def z_body_line(d, pt):
    cell = d.tables[0].cell(0, 0)
    touched = 0
    for p in cell.paragraphs:
        t = p.text.strip()
        if not t or t.startswith(SIGN_KEYS):
            continue
        pf = p.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(pt)
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        touched += 1
    return touched


def z_widen(d, tbl_cm=18.5):
    """拉宽正文载体：把承载正文的表格加宽到 tbl_cm，并使其相对**纸张**水平居中。

    只改表格与落款缩进，**不动页边距**——页边距一改，标题区带负左缩进的段落
    （C1 / 标题 / 工程名称行）会随之左移溢出纸外。
    """
    t = d.tables[0]
    tbl = t._tbl
    s = d.sections[0]
    page_w_cm = s.page_width / 360000.0
    left_m_cm = s.left_margin / 360000.0

    grid = tbl.find(qn('w:tblGrid'))
    old_tbl_w = int(grid.findall(qn('w:gridCol'))[0].get(qn('w:w')) or 0) if grid is not None else 0
    twips = int(tbl_cm / 2.54 * 1440)
    delta_tw = twips - old_tbl_w

    w = tbl.tblPr.find(qn('w:tblW'))
    if w is not None:
        w.set(qn('w:type'), 'dxa')
        w.set(qn('w:w'), str(twips))
    if grid is not None:
        for c in grid.findall(qn('w:gridCol')):
            c.set(qn('w:w'), str(twips))
    for row in t.rows:
        for c in row.cells:
            tcPr = c._tc.get_or_add_tcPr()
            cw = tcPr.find(qn('w:tcW'))
            if cw is not None:
                cw.set(qn('w:type'), 'dxa')
                cw.set(qn('w:w'), str(twips))

    # 表格缩进：使表格在纸张上左右留白相等
    ti = get_or_add(tbl.tblPr, 'w:tblInd')
    gap_cm = (page_w_cm - tbl_cm) / 2.0
    ti.set(qn('w:type'), 'dxa')
    ti.set(qn('w:w'), str(int((gap_cm - left_m_cm) / 2.54 * 1440)))

    # 落款缩进按表格加宽量平移，保持右侧留白
    if delta_tw:
        for p in t.cell(0, 0).paragraphs:
            if not p.text.strip().startswith(SIGN_KEYS):
                continue
            pPr = p._p.find(qn('w:pPr'))
            ind = pPr.find(qn('w:ind')) if pPr is not None else None
            if ind is None:
                continue
            fl = ind.get(qn('w:firstLine'))
            if fl:
                ind.set(qn('w:firstLine'), str(max(0, int(fl) + delta_tw)))


def z_font(d, pt):
    cell = d.tables[0].cell(0, 0)
    for p in cell.paragraphs:
        t = p.text.strip()
        if not t or t.startswith(SIGN_KEYS):
            continue
        for r in p.runs:
            r.font.size = Pt(pt)


# 档位表：(名称, 函数, 授权, 说明)
# 顺序 = 视觉影响由小到大；2026-10-21 实测：行距是主杠杆（18→15pt 省约 17% 高度），
# 表格加宽只省约 2 行（5%），缩字号收益不如压行距，故排在最后。
LADDER = [
    ('L1 关闭文档网格', lambda d: z_grid_off(d), True,
     '前置条件：不关网格，行距设置会被网格吸附而失效'),
    ('L2 删表格内空段', lambda d: z_trim_blanks(d), True,
     '纯空白段，落款前保留 1 行，无可视文字改动'),
    ('L3 正文行距18pt', lambda d: z_body_line(d, 18), True, '= 原 1.5 倍行距等值'),
    ('L4 正文行距17pt', lambda d: z_body_line(d, 17), True, '≈1.42 倍'),
    ('L5 正文行距16pt', lambda d: z_body_line(d, 16), True, '≈1.33 倍'),
    ('L6 正文行距15pt', lambda d: z_body_line(d, 15), True, '≈1.25 倍，主力档'),
    ('L7 表格加宽18.5cm', lambda d: z_widen(d, 18.5), 'widen',
     '正文载体加宽、相对纸张居中，只省约 2 行'),
    ('L8 正文字号11pt', lambda d: z_font(d, 11), 'font',
     '改字号，视觉差异明显'),
    ('L9 正文行距14pt', lambda d: z_body_line(d, 14), True, '≈1.17 倍，极限档'),
]


def run_ladder(path, counter, allow_widen, allow_font, verbose=True):
    """逐档应用并实测页数，命中 1 页即停。返回 (页数, 命中档位列表, 是否单页)。"""
    applied = []
    n = counter.pages(path)
    if n is None:
        return None, applied, None
    if n <= 1:
        return n, applied, True

    for name, fn, auth, note in LADDER:
        if auth == 'widen' and not allow_widen:
            if verbose:
                print('SKIP %s (需 --allow-widen)' % name)
            continue
        if auth == 'font' and not allow_font:
            if verbose:
                print('SKIP %s (需 --allow-font-shrink)' % name)
            continue
        d = Document(path)
        fn(d)
        d.save(path)
        n = counter.pages(path)
        applied.append(name)
        if verbose:
            print('APPLY %s → pages=%s  (%s)' % (name, n, note))
        if n is not None and n <= 1:
            return n, applied, True
    return n, applied, (n is not None and n <= 1)


# ---------------- 主流程 ----------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', help='上一份定稿 docx（定稿延续模式）')
    ap.add_argument('--tpl', help='占位符模板 docx（模板模式，推荐）')
    ap.add_argument('--out', help='输出 docx（省略时按编号自动命名为 工作联系单NNN.docx）')
    ap.add_argument('--json', required=True, dest='json_path', help='内容 JSON')
    ap.add_argument('--seq', default='auto',
                    help='编号：auto（默认，扫描目录最大号+1）或三位数字如 024')
    ap.add_argument('--keep-seq', action='store_true', help='保留源文件编号（不填不覆盖）')
    ap.add_argument('--fit-one-page', action='store_true', help='启用单页压缩引擎')
    ap.add_argument('--allow-widen', action='store_true',
                    help='允许把正文表格加宽到 18.5cm 并相对纸张居中（L7 档）')
    ap.add_argument('--allow-font-shrink', action='store_true',
                    help='允许正文字号降到 11pt（L8 档）')
    ap.add_argument('--no-compress-visual', action='store_true',
                    help='只关网格+删空段，不改行距/表格宽度（最保守）')
    args = ap.parse_args()

    if not (args.src or args.tpl):
        print('ERROR: 需指定 --tpl 或 --src 之一', file=sys.stderr)
        sys.exit(2)

    with open(args.json_path, 'r', encoding='utf-8') as f:
        cfg = json.load(f)

    # ---- 编号解析：auto = 扫描输出目录最大号 +1；也可用 --seq 024 指定 ----
    base_dir = os.path.dirname(os.path.abspath(args.out)) if args.out \
        else os.path.dirname(os.path.abspath(args.tpl or args.src))
    if str(args.seq).lower() == 'auto':
        seq = next_seq(base_dir)
        seq_src = 'auto'
    else:
        seq = int(re.sub(r'\D', '', str(args.seq)) or 0)
        seq_src = 'fixed'
    if not args.out:
        args.out = os.path.join(base_dir, '工作联系单%03d.docx' % seq)
    if not args.keep_seq:
        cfg['_seq'] = '%03d' % int(seq)
    cfg['_keep_seq'] = args.keep_seq
    print('SEQ: %03d (%s) → %s' % (seq, seq_src, os.path.basename(args.out)))

    src = args.tpl or args.src
    d = Document(src)

    if args.tpl:
        n_para, n_chars = fill_template(d, cfg)
        mode = 'TPL'
    else:
        n_para, n_chars = fill_from_draft(d, cfg)
        mode = 'DRAFT'

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    d.save(args.out)
    print('MODE:', mode)
    print('SAVED:', args.out)

    if args.fit_one_page:
        counter = PageCounter()
        if not counter.ok:
            print('=' * 62)
            print('WARNING: 未检测到 WPS/pywin32 —— 单页压缩【无法验证】，')
            print('         成品可能仍是 2 页。请改用系统 Python 重跑：')
            print(r'         C:\Users\张谦\AppData\Local\Programs\Python\Python312\python.exe')
            print('=' * 62)
        n0 = counter.pages(args.out)
        print('BODY: %d 段 / %d 字' % (n_para, n_chars))
        print('PAGES(raw):', n0)

        if args.no_compress_visual:
            dd = Document(args.out)
            z_grid_off(dd)
            z_trim_blanks(dd)
            dd.save(args.out)
            n1 = counter.pages(args.out)
            print('APPLY L1+L2 (conservative) → pages=%s' % n1)
            if n1 is not None and n1 > 1 and n0 is not None:
                print('NOTE: 保守档不足，需压行距（去掉 --no-compress-visual）或精简字数')
            counter.quit()
            return

        n, applied, ok = run_ladder(args.out, counter, args.allow_widen,
                                    args.allow_font_shrink)
        print('LADDER:', ' → '.join(applied) if applied else '(无需压缩)')
        print('PAGES:', n if n is not None else '未能检测（缺 WPS/pywin32），请人工核对')
        if ok is False:
            print('WARN: 全部档位用尽仍为 %d 页，未强行压缩（再压会切字/伤可读性）。' % (n or 0))
            if n_chars > CAP_CHARS:
                print('      正文字数超限：当前 %d 字，单页上限约 %d 字 → 需精简约 %d 字。'
                      % (n_chars, CAP_CHARS, n_chars - CAP_CHARS))
            if n_para > CAP_PARAS:
                print('      正文段数超限：当前 %d 段，单页上限约 %d 段 → 需合并/删减约 %d 段。'
                      % (n_para, CAP_PARAS, n_para - CAP_PARAS))
            print('      提示：每行约 39 字，删 1 行 ≈ 省 39 字；每合并 1 段 ≈ 省半行。')
        counter.quit()


if __name__ == '__main__':
    main()
