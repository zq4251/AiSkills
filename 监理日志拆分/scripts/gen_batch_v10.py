# -*- coding: utf-8 -*-
r"""
监理日报 -> 区域拆分 批量生成器（V1.0 定版）
从 daily_json/daily_YYYYMMDD.json 读取每日提取数据，按 V1.0 版式生成 3 张独立签认页。
输出到 <JL_OUT_BASE 或默认 8 月拆分日志> 下。
用法：python gen_batch_v10.py [日期1 日期2 ...]（不传则跑全部 DAYS）
"""
import os, sys, json, re, shutil
from copy import deepcopy
from docx import Document
from docx.table import Table
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

WORK = r'D:\WorkBuddy-space\2026-08-19-17-05-54'
# 固化模板（2026-09-05）：skill 内去数据化标准模板，与项目目录解耦；
# 环境变量 JL_TEMPLATE 可覆盖。模板由 make_template.py 从 8/16 定版派生，气象值已清空。
TEMPLATE_V1 = os.environ.get(
    'JL_TEMPLATE',
    os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                 'templates', '区域签认页模板_V1.0.docx'))
# 输出目录：默认 2026年8月\拆分日志；跨月（如9月）时用环境变量 JL_OUT_BASE 覆盖
OUT_BASE = os.environ.get('JL_OUT_BASE', r'D:\项目\黄石二中\监理日志\2026年8月\拆分日志')
JSON_DIR = os.path.join(WORK, 'daily_json')

DAYS = [
    ('20260812', '8月12日'), ('20260813', '8月13日'), ('20260814', '8月14日'),
    ('20260815', '8月15日'), ('20260816', '8月16日'), ('20260817', '8月17日'),
    ('20260818', '8月18日'), ('20260819', '8月19日'), ('20260820', '8月20日'),
    ('20260821', '8月21日'), ('20260822', '8月22日'), ('20260823', '8月23日'),
    ('20260824', '8月24日'), ('20260825', '8月25日'),
    ('20260826', '8月26日'), ('20260827', '8月27日'), ('20260828', '8月28日'),
    ('20260829', '8月29日'), ('20260830', '8月30日'), ('20260831', '8月31日'),
    ('20260901', '9月1日'), ('20260902', '9月2日'), ('20260903', '9月3日'),
    ('20260904', '9月4日'),
]


def make_pagebreak_par():
    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    rPr = OxmlElement('w:rPr')
    sz = OxmlElement('w:sz'); sz.set(qn('w:val'), '2')
    szCs = OxmlElement('w:szCs'); szCs.set(qn('w:val'), '2')
    rPr.append(sz); rPr.append(szCs)
    pPr.append(rPr)
    p.append(pPr)
    r = OxmlElement('w:r')
    br = OxmlElement('w:br'); br.set(qn('w:type'), 'page')
    r.append(br)
    p.append(r)
    return p


def make_blank_page_par():
    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    rPr = OxmlElement('w:rPr')
    sz = OxmlElement('w:sz'); sz.set(qn('w:val'), '2')
    szCs = OxmlElement('w:szCs'); szCs.set(qn('w:val'), '2')
    rPr.append(sz); rPr.append(szCs)
    pPr.append(rPr)
    p.append(pPr)
    r = OxmlElement('w:r')
    rPr2 = OxmlElement('w:rPr')
    sz2 = OxmlElement('w:sz'); sz2.set(qn('w:val'), '2')
    szCs2 = OxmlElement('w:szCs'); szCs2.set(qn('w:val'), '2')
    rPr2.append(sz2); rPr2.append(szCs2)
    r.append(rPr2)
    t = OxmlElement('w:t'); t.text = ''
    r.append(t)
    p.append(r)
    return p


def make_section_par(template_sectPr, start_type):
    """构造分节符段落（1pt 空段 + pPr 内嵌 sectPr）。
    OOXML 语义：段落 pPr 内嵌的 sectPr 定义【该段落之前】的内容所在 section，
    该段落之后开始新 section。start_type: 'nextPage' | 'oddPage'。
    oddPage = 本节从下一个奇数页开始，Word 引擎自动补空白页，
    从而保证每个区域从新纸正面开始、背面不混入他区域内容（无需估算页数）。"""
    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    rPr = OxmlElement('w:rPr')
    sz = OxmlElement('w:sz'); sz.set(qn('w:val'), '2')
    szCs = OxmlElement('w:szCs'); szCs.set(qn('w:val'), '2')
    rPr.append(sz); rPr.append(szCs)
    pPr.append(rPr)
    # 内嵌 sectPr：克隆模板页面设置，替换/插入 type
    sPr = deepcopy(template_sectPr)
    old_type = sPr.find(qn('w:type'))
    if old_type is not None:
        sPr.remove(old_type)
    t = OxmlElement('w:type')
    t.set(qn('w:val'), start_type)
    pgSz = sPr.find(qn('w:pgSz'))
    if pgSz is not None:
        pgSz.addprevious(t)  # w:type 须在 pgSz 之前（schema 顺序）
    else:
        sPr.insert(0, t)
    pPr.append(sPr)
    p.append(pPr)
    return p


def _set_sect_type(sectPr, val):
    """设置 sectPr 的 w:type（val: nextPage|oddPage|evenPage），插到 pgSz 前。"""
    old = sectPr.find(qn('w:type'))
    if old is not None:
        old.set(qn('w:val'), val)
        return
    t = OxmlElement('w:type')
    t.set(qn('w:val'), val)
    pgSz = sectPr.find(qn('w:pgSz'))
    if pgSz is not None:
        pgSz.addprevious(t)
    else:
        sectPr.insert(0, t)


def set_par_format(par, size_pt, bold, indent_chars=0):
    if indent_chars:
        pPr = par._p.get_or_add_pPr()
        ind = pPr.find(qn('w:ind'))
        if ind is None:
            ind = OxmlElement('w:ind')
            pPr.append(ind)
        ind.set(qn('w:left'), str(int(indent_chars * 240)))
        ind.set(qn('w:leftChars'), str(int(indent_chars * 100)))
    for run in par.runs:
        run.font.name = '宋体'
        rPr = run.element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:ascii'), '宋体')
        rFonts.set(qn('w:eastAsia'), '宋体')
        run.font.size = Pt(size_pt)
        run.font.bold = bold


def set_cell_text(cell, text, size_pt=14, bold=False, indent_chars=0):
    cell.text = text
    for par in cell.paragraphs:
        set_par_format(par, size_pt, bold, indent_chars)


def set_cell_value(cell, value):
    """保留段落格式写值：替换首 run 文本、清空其余 run（不重建段落，保留 12pt 等格式）。
    用于气象行等继承自模板、仅需换值的单元格。"""
    par = cell.paragraphs[0]
    if par.runs:
        par.runs[0].text = value
        for r in par.runs[1:]:
            r.text = ''
    else:
        cell.text = value


def rebuild_supervision(cell, reg):
    cell.text = ''
    p0 = cell.paragraphs[0]
    p0.text = '二、监理工作情况：'
    set_par_format(p0, 14, True, 0)
    p = cell.add_paragraph()
    p.text = '1.验收情况'
    set_par_format(p, 14, False, 2)
    for i, a in enumerate(reg['acc'], 1):
        p = cell.add_paragraph()
        p.text = '（%d）%s' % (i, a)
        set_par_format(p, 14, False, 4)
    p = cell.add_paragraph()
    p.text = '2.材料入场情况'
    set_par_format(p, 14, False, 2)
    for i, m in enumerate(reg['mat'], 1):
        p = cell.add_paragraph()
        p.text = '（%d）%s' % (i, m)
        set_par_format(p, 14, False, 4)


def rebuild_problem(cell, reg):
    cell.text = ''
    p0 = cell.paragraphs[0]
    p0.text = '三、存在问题及处理情况：'
    set_par_format(p0, 14, True, 0)
    p = cell.add_paragraph()
    p.text = '1.安全方面：'
    set_par_format(p, 14, False, 2)
    for i, seg in enumerate([s for s in reg['safety'].split('\n') if s.strip()], 1):
        p = cell.add_paragraph()
        p.text = '（%d）%s' % (i, seg)
        set_par_format(p, 14, False, 4)
    p = cell.add_paragraph()
    p.text = '2.质量方面：'
    set_par_format(p, 14, False, 2)
    for i, seg in enumerate([s for s in reg['quality'].split('\n') if s.strip()], 1):
        p = cell.add_paragraph()
        p.text = '（%d）%s' % (i, seg)
        set_par_format(p, 14, False, 4)
    # 3.处理情况：本页安全有实质隐患 或 质量有实质问题（任一非标准句）→ 追加（用户 2026-08-24 确认）
    S_STD = ['遗留安全隐患已销项', '本日无安全隐患', '今日安全巡查中']
    Q_STD = ['当日日报未记录本区域质量类问题', '今日本区域未排查出质量隐患及质量问题']
    s_std = any(k in reg['safety'] for k in S_STD)
    q_std = (not reg['quality'].strip()) or any(k in reg['quality'] for k in Q_STD)
    if not (s_std and q_std):
        p = cell.add_paragraph()
        p.text = '3.处理情况：'
        set_par_format(p, 14, False, 2)
        p = cell.add_paragraph()
        p.text = '（1）上述问题已督促相关责任单位及责任人落实处置。'
        set_par_format(p, 14, False, 4)


def rebuild_progress(cell, reg):
    import re as _re
    cell.text = ''
    p0 = cell.paragraphs[0]
    p0.text = '四、今日进度完成情况'
    set_par_format(p0, 14, True, 0)
    for i, seg in enumerate([s for s in reg['prog_today'].split('\n') if s.strip()], 1):
        seg = _re.sub(r'^\d+、', '', seg.strip())
        p = cell.add_paragraph()
        p.text = '%d.%s' % (i, seg)
        set_par_format(p, 14, False, 2)


def estimate_pages(ct):
    import math
    page_h = int(27.19 * 567)
    total = 0
    for row in ct.rows:
        trPr = row._tr.find(qn('w:trPr'))
        min_h = 400
        if trPr is not None:
            he = trPr.find(qn('w:trHeight'))
            if he is not None:
                min_h = int(he.get(qn('w:val')))
        text = row.cells[0].text
        lines = 0
        for seg in text.split('\n'):
            lines += max(1, (len(seg) + 35) // 36)
        total += max(min_h, lines * 360)
    return max(1, math.ceil(total / page_h))


def build_day(date_str, month_dir):
    jpath = os.path.join(JSON_DIR, 'daily_%s.json' % date_str)
    if not os.path.exists(jpath):
        print('  [跳过] 无提取数据', jpath)
        return None
    data = json.load(open(jpath, encoding='utf-8'))
    if 'error' in data:
        print('  [跳过]', data['error'])
        return None

    src = Document(TEMPLATE_V1)
    t1 = src.tables[1]  # 页二整表（11 行完整区域页）作模板
    skeleton = deepcopy(t1._tbl)
    for tr in skeleton.findall(qn('w:tr')):
        skeleton.remove(tr)
    tmpl_trs = [deepcopy(t1.rows[ri]._tr) for ri in range(11)]

    doc = Document(TEMPLATE_V1)
    body = doc.element.body
    sectPr = body.find(qn('w:sectPr'))
    for child in list(body):
        if child is not sectPr:
            body.remove(child)

    for i, reg in enumerate(data['regions']):
        tbl_el = deepcopy(skeleton)
        for tr in tmpl_trs:
            tbl_el.append(deepcopy(tr))
        sectPr.addprevious(tbl_el)
        ct = Table(tbl_el, doc)

        p0_el = ct.rows[0].cells[0].paragraphs[0]._p
        pPr0 = p0_el.find(qn('w:pPr'))
        pbb_el = pPr0.find(qn('w:pageBreakBefore')) if pPr0 is not None else None
        if pbb_el is not None:
            pPr0.remove(pbb_el)
        # 气象行（R1 日期/星期，R3 上午/下午/温度/湿度/风向/风力）——按当天源文件填充，非模板继承
        w = data.get('weather', {})
        def fill_w(cell, key):
            v = w.get(key, '')
            if v:
                set_cell_value(cell, v)
        fill_w(ct.rows[1].cells[3], 'date_display')   # 日期值（gridSpan 跨 3 列，写 cells[3] 即整段）
        fill_w(ct.rows[1].cells[6], 'weekday')
        fill_w(ct.rows[3].cells[0], 'am')
        fill_w(ct.rows[3].cells[1], 'pm')
        fill_w(ct.rows[3].cells[3], 'temp')
        fill_w(ct.rows[3].cells[4], 'humidity')
        fill_w(ct.rows[3].cells[5], 'wind_dir')
        fill_w(ct.rows[3].cells[6], 'wind_level')
        set_cell_value(ct.rows[0].cells[0], '监理日记')  # 标题：拆分时改为监理日记（用户 2026-09-05 定，模板保持监理日报原文）
        set_cell_text(ct.rows[4].cells[0], '%s  监理工程师：' % reg['label'], 14, False)
        set_cell_text(ct.rows[5].cells[0], reg['head'], 14, False)
        set_cell_text(ct.rows[7].cells[0], reg['prog'], 14, False)
        rebuild_supervision(ct.rows[8].cells[0], reg)
        rebuild_problem(ct.rows[9].cells[0], reg)
        rebuild_progress(ct.rows[10].cells[0], reg)

        tblPr = tbl_el.find(qn('w:tblPr'))
        tblW = tblPr.find(qn('w:tblW')) if tblPr is not None else None
        if tblW is None and tblPr is not None:
            tblW = OxmlElement('w:tblW')
            tblPr.append(tblW)
        if tblW is not None:
            tblW.set(qn('w:type'), 'auto')
            tblW.set(qn('w:w'), '0')

        # 区域间分节符段落（定义当前 section 属性）：
        #   i=0 → Section1 type=nextPage（文档首页，天然奇数）
        #   i=1 → Section2 type=oddPage（区域二从奇数页=新纸正面开始）
        if i < 2:
            sectPr.addprevious(make_section_par(sectPr, 'nextPage' if i == 0 else 'oddPage'))

    # 最后一个 section（区域三）type=oddPage：区域三也从新纸正面开始
    _set_sect_type(sectPr, 'oddPage')

    # 输出
    os.makedirs(OUT_BASE, exist_ok=True)
    docx_path = os.path.join(OUT_BASE, '监理日报_区域签认页_V1.0_%s.docx' % date_str)
    txt_path = os.path.join(OUT_BASE, '复核对照表_V1.0_%s.txt' % date_str)
    try:
        doc.save(docx_path)
    except PermissionError:
        print('  [占用跳过] %s 被占用（Word/预览打开），未覆盖。关闭后补跑该日。' % docx_path)
        return 'LOCKED'

    # 复核对照表
    lines = []
    lines.append('监理日报区域拆分 V1.0 · 内容完整性复核对照表')
    lines.append('基准日：%s' % month_dir)
    lines.append('=' * 70)
    lines.append('【一】打印分页策略（奇数页分节，Word 引擎保证不混纸）')
    lines.append('-' * 70)
    lines.append('  每区域独立分节；区域二/三以「分节符（奇数页）」开始，Word 自动将各区域')
    lines.append('  排到新纸正面，背面不会混入他区域内容。无需估算页数，任意内容量均安全。')
    lines.append('  打印前请在 Word 中确认：页二、页三应从奇数页（纸正面）开始。')
    lines.append('')
    lines.append('【二】待确认清单（自动提取无法可靠归属，需人工核对）')
    lines.append('-' * 70)
    pend_cnt = 0
    for reg in data['regions']:
        for fld in ['head', 'prog', 'prog_today', 'safety', 'quality']:
            v = reg[fld]
            if '【待确认' in v:
                lines.append('  [%s %s] %s' % (reg['page'], fld, v[:60]))
                pend_cnt += 1
        for fld in ['acc', 'mat']:
            for item in reg[fld]:
                if '【待确认' in item:
                    lines.append('  [%s %s] %s' % (reg['page'], fld, item[:60]))
                    pend_cnt += 1
    if pend_cnt == 0:
        lines.append('  无待确认项，自动提取全部可靠。')
    lines.append('')
    lines.append('【三】数据自洽性')
    lines.append('-' * 70)
    lines.append('  源文件：%s\\*监理日报*.docx' % os.path.join(os.path.dirname(OUT_BASE), month_dir))
    w = data.get('weather', {})
    if w.get('date_display'):
        lines.append('  当日气象（按当天源文件填充）：%s %s 上午%s/下午%s %s℃ 湿度%s%% %s%s' % (
            w.get('date_display', ''), w.get('weekday', ''), w.get('am', ''), w.get('pm', ''),
            w.get('temp', ''), w.get('humidity', ''), w.get('wind_dir', ''), w.get('wind_level', '')))
    else:
        lines.append('  ⚠ 气象未提取到（模板值为空，docx 中该栏空白），需人工补全。')
    lines.append('  注：人数/施工/进度/气象为自动提取（A级可靠）；验收/材料/安全/质量为自动归属，待确认项见上。')
    with open(txt_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    return docx_path


def main():
    targets = sys.argv[1:] if len(sys.argv) > 1 else [d for d, _ in DAYS]
    ok = 0
    locked = []
    for date_str, month_dir in DAYS:
        if date_str not in targets:
            continue
        print('== 生成 %s (%s) ==' % (date_str, month_dir))
        p = build_day(date_str, month_dir)
        if p == 'LOCKED':
            locked.append(date_str)
        elif p:
            print('  ->', os.path.basename(p))
            ok += 1
    print('完成 %d 天' % ok)
    if locked:
        print('⚠ 被占用未生成 %d 天：%s（关闭 Word/预览后补跑：python gen_batch_v10.py %s）' % (
            len(locked), '、'.join(locked), ' '.join(locked)))


if __name__ == '__main__':
    main()
