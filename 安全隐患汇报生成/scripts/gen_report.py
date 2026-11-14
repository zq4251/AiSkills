# -*- coding: utf-8 -*-
"""依据 hazard_stat 产出的 JSON，生成三类安全隐患汇报 docx。

三类受众（单文件三节）：
  一、监理日志登记用（存在问题及处理情况）
  二、领导汇报版（总体 + 楼栋分布表 + 逐区域隐患 + 到期二分 + 重点风险 + 复核）
  三、同事信息同步版（各栋楼问题数表 + 本日新增分布）

输出风格：平白直述，不使用任何括号补充内容（统计 skill 已落实去括号，此处再兜底清洗）。
所有过程文件落 <docx父目录>/.process/；成品 docx 落工作目录根。

用法：
  python gen_report.py <清单.docx> [--stat <stat.json>] [--date YYYY-MM-DD]
  --stat  指定统计 JSON；省略则自动取 <docx父目录>/.process/hazard_stat_<date>.json（或最新一份）
  --date  指定统计日期（ISO），用于定位 stat json；省略则从文件名解析
"""
import os, re, sys, glob, argparse, json
from datetime import date, timedelta
from docx import Document
from docx.shared import Pt, Cm
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

HERE = os.path.dirname(os.path.abspath(__file__))

# 模板目录候选（2026-09-15 加固）：DSH 技能目录随部署漂移
# （原 `C:\Users\张谦\.dsh\skills\` 已不存在，实际位于 `D:\DSHHome\skills\skills\`）。
# 逐个探测，取首个命中；两个模板文件各自独立解析（允许分处不同目录）。
_TPL_DIRS = [
    r'C:\Users\张谦\.dsh\skills\07-situation-report\模板',
    r'D:\DSHHome\skills\skills\07-situation-report\模板',
    r'D:\DSHWorkSpaces\DSH工具\skills\07-situation-report\模板',
]


def _resolve_tpl(fname):
    for d in _TPL_DIRS:
        p = os.path.join(d, fname)
        if os.path.exists(p):
            return p
    return os.path.join(_TPL_DIRS[0], fname)


# 每日汇报模板（2026-08-25 用户确认：改模板即改此处指向的文件）
TEMPLATE_PATH = _resolve_tpl('每日汇报模板_v1.md')
# 汇报 docx 底稿模板（2026-09-01 用户确认：以 9/1 手工排版版为准，含两张表样式/列宽/对齐）
REPORT_TEMPLATE_DOCX = _resolve_tpl('安全隐患汇报模板_v1.docx')

# 兜底内嵌模板（模板文件缺失/损坏时使用，保证脚本不中断）
FALLBACK_TEMPLATE = """{date}安全巡查汇报：
今日共排查安全隐患 {total} 项，已整改闭环 {done} 项，占比 {pct}%，未整改 {undone} 项；风险集中于{risk_sentence}。"""


def load_template(path=None):
    """读取每日汇报模板：返回 [标题行, 正文行]。跳过 # 注释行与空行。"""
    p = path or TEMPLATE_PATH
    try:
        with open(p, encoding='utf-8') as f:
            lines = [ln.strip() for ln in f
                     if ln.strip() and not ln.strip().startswith('#')]
        if len(lines) >= 2:
            return lines[0], lines[1]
    except OSError as e:
        print('[gen_report] ⚠ 模板文件读取失败(%s)，使用内嵌兜底模板' % e)
    lines = [ln.strip() for ln in FALLBACK_TEMPLATE.splitlines() if ln.strip()]
    return lines[0], lines[1]


def derive_iso_from_filename(docx):
    m = re.search(r'(\d{1,2})\.(\d{1,2})', os.path.basename(docx))
    if not m:
        return None
    y = date.today().year
    return "%d-%02d-%02d" % (y, int(m.group(1)), int(m.group(2)))


def locate_stat(docx, stat_arg, date_arg):
    if stat_arg:
        return stat_arg
    parent = os.path.dirname(os.path.abspath(docx))
    pd = os.path.join(parent, ".process")
    iso = date_arg or derive_iso_from_filename(docx)
    if iso:
        cand = os.path.join(pd, "hazard_stat_%s.json" % iso)
        if os.path.exists(cand):
            return cand
    cands = glob.glob(os.path.join(pd, "hazard_stat_*.json"))
    if not cands:
        return None
    return max(cands, key=os.path.getmtime)


def set_font(run, name='宋体', size=11, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = rPr.makeelement(qn('w:rFonts'), {})
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), name)
    rFonts.set(qn('w:ascii'), name)
    rFonts.set(qn('w:hAnsi'), name)


def set_cell_text(cell, text, align='center'):
    """写文本到单元格首段（清空其余）。
    align: 'center' 水平居中 / 'left' 左对齐（表1 隐患内容列用左对齐）。"""
    first = cell.paragraphs[0]
    for r in list(first.runs):
        r._element.getparent().remove(r._element)
    for extra in cell.paragraphs[1:]:
        if extra._p.findall('.//' + qn('w:drawing')):
            continue
        extra._p.getparent().remove(extra._p)
    run = first.add_run(text)
    if align == 'left':
        first.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        first.alignment = WD_ALIGN_PARAGRAPH.CENTER


def add_heading(doc, text, size=14):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    set_font(r, '黑体', size, bold=True)
    p.paragraph_format.space_after = Pt(4)
    return p


def add_para(doc, text, size=11, bold=False, indent=False):
    p = doc.add_paragraph()
    if indent:
        p.paragraph_format.left_indent = Cm(0.75)
    r = p.add_run(text)
    set_font(r, '宋体', size, bold)
    return p


def add_table(doc, headers, rows):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ''
        set_font(hdr[i].paragraphs[0].add_run(h), '黑体', 10.5, bold=True)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ''
            set_font(cells[i].paragraphs[0].add_run(str(val)), '宋体', 10.5)
    return t


def _find_penalty_json(docx_path, explicit=None):
    """定位处罚明细 JSON（由 隐患图片映射插入/scripts/penalty_archive.py 产出）。

    查找顺序：
      1) --penalty-json 显式指定
      2) <docx父目录>/处罚单/处罚单明细.json（2026-10-30 起的主口径）
      3) <docx父目录>/处罚转办/处罚转办明细.json 及 <docx父目录>/处罚转办/<tag>/处罚转办明细.json（旧口径兼容）
      4) 上述 glob 中最新一份
    返回 (path, payload) 或 (None, None)。
    """
    if explicit:
        if not os.path.exists(explicit):
            print('[gen_report] ⚠ --penalty-json 指定的文件不存在: %s' % explicit)
            return None, None
        with open(explicit, encoding='utf-8') as f:
            return explicit, json.load(f)

    base = os.path.dirname(os.path.abspath(docx_path))
    direct = os.path.join(base, '处罚单', '处罚单明细.json')
    if os.path.exists(direct):
        with open(direct, encoding='utf-8') as f:
            return direct, json.load(f)

    m = re.search(r'(\d{4})[年\-]?(\d{1,2})[月\-]?(\d{1,2})', os.path.basename(docx_path))
    if m:
        tag = '%s%s%s' % (m.group(1), m.group(2).zfill(2), m.group(3).zfill(2))
        p = os.path.join(base, '处罚转办', tag, '处罚转办明细.json')
        if os.path.exists(p):
            with open(p, encoding='utf-8') as f:
                return p, json.load(f)

    cands = sorted(glob.glob(os.path.join(base, '处罚转办', '**', '处罚转办明细.json'), recursive=True),
                   key=os.path.getmtime)
    if not cands:
        return None, None
    with open(cands[-1], encoding='utf-8') as f:
        return cands[-1], json.load(f)


def append_penalty_annex(doc, P):
    """在汇报末尾追加「附：拟处罚事项明细」表。

    依据：2026-10-30 张谦裁定 —— 安全帽 / 安全带 / 违规插座 属直接处罚类，
    不进隐患销项清单；此处单列明细供开具处罚通知单。
    返回写入行数（0 = 未追加）。
    """
    items = (P or {}).get('items') or []
    if not items:
        return 0
    groups = P.get('groups') or []
    total = P.get('total_amount') or 0
    locked = bool(P.get('amount_locked'))

    add_para(doc, '')
    add_heading(doc, '附：拟处罚事项明细（安全帽／安全带／违规用电）', size=14)
    add_para(doc,
             '下列事项按《黄石二中新校区建设项目施工管理违约处罚实施细则》直接处罚口径单列，'
             '不计入上表隐患销项台账；描述取自现场照片文件名与检查记录原文。',
             size=11)

    rows = []
    for i, it in enumerate(items, 1):
        loc = (it.get('bldg') or '【待填】') + ((' ' + it['floor']) if it.get('floor') else '')
        clause = ('第 %s 条' % it['clause']) if it.get('clause') not in (None, '', '【待填】') else '【待填】'
        basis = it.get('basis') or ''
        if it.get('unit_price') is None:
            price = '【待填】'
            sub = '【待填】'
        else:
            price = '%.0f 元/%s' % (it['unit_price'], basis.replace('元/', '') or '项')
            sub = '%.0f 元' % (it['unit_price'] * int(it.get('count') or 1))
        photo = it.get('filename') or ''
        if not photo and it.get('dst'):
            photo = os.path.basename(it['dst'])
        if not photo:
            photo = '【待填】'
        desc = (it.get('desc') or '【待填】')
        if it.get('note'):
            desc = '%s（%s）' % (desc, it['note'])
        rows.append([str(i), loc, desc, clause, price, sub, photo])
    add_table(doc, ['序号', '楼栋／部位', '违规事实', '建议条款', '计罚口径', '建议金额', '照片'],
              rows)

    parts = []
    for g in groups:
        if g.get('amount') is None:
            parts.append('%s %d 项（条款待援引，金额【待填】）' % (g['family'], g['count']))
        else:
            parts.append('%s 第%s条 %s %d 项，计 %.0f 元' % (
                g['family'], g.get('clause') or '【待填】', g.get('basis') or '', g['count'], g['amount']))
    tail = '；'.join(parts)
    if locked and total == 0:
        tail += '。金额合计【待填】，待总监援引条款后核定'
    elif locked:
        tail += '。可确定金额合计 %.0f 元，【待填】项待总监核定后并入' % total
    else:
        tail += '。合计 %.0f 元' % total
    add_para(doc, '汇总：%s。照片已归集至「处罚单」文件夹，文件名与上表一致。' % tail, size=11)
    return len(rows)


def clean_building_report(br):
    """兜底清洗：去 markdown # 前缀、去冗余『问题：』标签、去任何残留括号。"""
    br = re.sub(r'^#\s*', '', br, flags=re.M)
    br = re.sub(r'：问题：', '：', br)
    br = re.sub(r'[（）()]', '', br)
    return br


def read_detail_rows(list_docx):
    """从清单 docx 读取全部隐患明细行，按固定楼栋顺序排。
    返回 [(楼栋, 隐患内容, 闭合), ...]；闭合=是否已有整改后照片(col5有图)。
    每条一行，不按楼栋合并。"""
    if not list_docx or not os.path.exists(list_docx):
        return []
    order = ['3#', '5#', '8-1', '8-2', '8-3', '8-4', '8-5', '6#、9#（地下室区域）',
             '室外及其他区域']
    def bldg_of(d, t):
        body = list(d.element.body)
        try:
            idx = body.index(t._tbl)
        except ValueError:
            return ''
        for j in range(idx - 1, max(-1, idx - 6), -1):
            if body[j].tag == qn('w:p'):
                from docx.text.paragraph import Paragraph
                txt = Paragraph(body[j], d).text.strip()
                if txt.startswith('楼栋：'):
                    m = re.search(r'楼栋：([^\s　]+)', txt)
                    return m.group(1) if m else ''
        return ''
    try:
        ld = Document(list_docx)
    except Exception:
        return []
    rows = []
    for i, t in enumerate(ld.tables):
        if i == 0:
            continue
        b = bldg_of(ld, t)
        for r in t.rows[1:]:
            if len(r.cells) < 6:
                continue
            content = r.cells[2].text.strip()
            content = content.replace('问题：', '').replace('问题:', '')
            # 2026-09-10 修复：源清单存在「…。\n完成时限：…」换行变体，原 split('。完成时限') 会漏匹配
            content = re.split(r'(?:完成时限|整改时限|要求完成时间|完成时间)', content)[0]
            content = re.sub(r'\s+', ' ', content).strip(' 。、，；,')
            # 闭合：col5 是否有图
            closed = len(r.cells[5]._tc.findall('.//' + qn('w:drawing'))) > 0
            if content:
                rows.append((b, content, closed))
    rank = {b: i for i, b in enumerate(order)}
    rows.sort(key=lambda x: rank.get(x[0], 99))
    return rows


def fill_text_placeholders(doc, repl):
    """替换全文段落中的 {占位符}。"""
    for p in doc.paragraphs:
        for r in p.runs:
            if r.text and any(k in r.text for k in repl):
                for k, v in repl.items():
                    r.text = r.text.replace(k, v)
    # 表内文本占位（表0 楼栋列一般不含；安全起见也替换）
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for r in c.paragraphs:
                    for run in r.runs:
                        if run.text and any(k in run.text for k in repl):
                            for k, v in repl.items():
                                run.text = run.text.replace(k, v)


def strip_template_notes(doc, marker='【模板使用说明'):
    """删除模板末尾的使用说明段落（marker 起直到文档末尾的非表格元素）。
    仅删段落，不动表格。"""
    body = doc.element.body
    to_del = []
    started = False
    for el in list(body):
        if el.tag == qn('w:p'):
            from docx.text.paragraph import Paragraph
            p = Paragraph(el, doc)
            if marker in p.text:
                started = True
            if started:
                to_del.append(el)
    for el in to_del:
        el.getparent().remove(el)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--stat', default=None)
    ap.add_argument('--date', default=None, help='统计日期 ISO，用于定位 stat json')
    ap.add_argument('--skip-guard', action='store_true',
                    help='跳过阶段护栏（跨日去重前置检查），仅当确认清单已去重时使用')
    ap.add_argument('--template', default=None, help='每日汇报模板路径（默认 07-situation-report/模板/每日汇报模板_v1.md）')
    ap.add_argument('--template-docx', default=None,
                    help='汇报 docx 底稿模板路径（默认 07-situation-report/模板/安全隐患汇报模板_v1.docx）')
    ap.add_argument('--penalty-json', default=None,
                    help='处罚转办明细 JSON（默认自动探测 <docx父目录>/处罚转办/<日期>/处罚转办明细.json）')
    ap.add_argument('--no-penalty', action='store_true',
                    help='不追加「附：拟处罚事项明细」段（默认有条目即追加）')
    args = ap.parse_args()

    # 阶段护栏（2026-08-15）：汇报前必须已跨日去重（双保险：统计 JSON 生成时已拦过一次）
    if not args.skip_guard:
        try:
            sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                                            '..', '隐患图片映射插入', 'scripts'))
            import state as ST
            ok, msg = ST.check_cover_prerequisite(args.docx)
            if not ok:
                print('[gen_report] ⚠ 阶段护栏拦截: %s' % msg)
                print('[gen_report] 提示: 请先运行 hazard_crossday_dedup.py 完成跨日去重，'
                      '或确认清单已手动去重后加 --skip-guard 强制继续。')
                sys.exit(1)
        except ImportError:
            pass  # 无 state 模块时护栏降级为提示（不阻断）

    stat_path = locate_stat(args.docx, args.stat, args.date)
    if not stat_path or not os.path.exists(stat_path):
        print("未找到统计 JSON，请先运行 hazard-rectification-stat skill 生成 .process/hazard_stat_<date>.json")
        sys.exit(1)
    with open(stat_path, encoding='utf-8') as f:
        S = json.load(f)

    total = S['total']; done = S['done']; undone = S['undone']; pct = S['done_pct']
    byb = S['by_building']
    overdue = S['undone_overdue']; notdue = S['undone_notdue']
    miss = S.get('miss', 0)
    today = date.fromisoformat(S['today'])
    deadline = (today + timedelta(days=2)).strftime('%Y年%m月%d日')
    docx_name = os.path.basename(args.docx)

    # 派生：零整改楼栋、未整改 TOP、本日新增
    zero = [b for b, d in byb.items() if d['done'] == 0 and d['total'] > 0]
    und = [(b, d['undone']) for b, d in byb.items() if d['undone'] > 0]
    und.sort(key=lambda x: -x[1])
    top_str = '、'.join('%s %d项' % (b, n) for b, n in und[:5])
    zero_str = '、'.join(zero) if zero else '无'
    new = S.get('new_found')
    if new is None:
        # 兼容旧统计 JSON：仅统计未整改中本日新发现（会漏算当日闭环项）
        new = sum(1 for items in S['by_building_unrectified'].values()
                  for it in items if it.get('src') == '本日新发现')
    new_byb = S.get('new_by_building') or {}
    if not new_byb:
        for b, items in S['by_building_unrectified'].items():
            c = sum(1 for it in items if it.get('src') == '本日新发现')
            if c:
                new_byb[b] = c
    closed = [b for b, d in byb.items() if d['undone'] == 0]

    # ---- 每日汇报模板渲染（2026-08-25 用户确认：一句话 + 楼栋汇总表，其余信息不生成）----
    title_line, body_line = load_template(args.template)
    # 风险类型句（2026-09-01 用户确认：带条数 + 按条数降序排，最可信）。
    # · 显式按 count 降序排序（不依赖统计 JSON 已有序；打乱也能保证排名正确）。
    # · 每类格式「{cat}类{count}条」；所有非'其他'分类都列出并带条数。
    # · '其他'为诊断项不入句；若存在未归类的'其他'行（count 之和不等于 total），
    #   句尾补「等」，兜底表示还有零星未单列项。
    rts = [r for r in S.get('risk_types', []) if r['cat'] != '其他']
    rts.sort(key=lambda r: r.get('count', 0), reverse=True)  # 按条数从高到低
    listed_sum = sum(r.get('count', 0) for r in rts)
    others_missing = (listed_sum < S.get('total', 0))
    if rts:
        risk_sentence = '、'.join('%s类%d条' % (r['cat'], r.get('count', 0)) for r in rts)
        # 所有分类均已带条数列出；仅当存在未归类的'其他'行（count 覆盖不全）时补「等」
        if others_missing:
            risk_sentence += '等'
    else:
        risk_sentence = '其他类'
    date_cn = '%d年%d月%d日' % (today.year, today.month, today.day)
    repl = {
        '{date}': date_cn,
        '{total}': str(total),
        '{done}': str(done),
        '{pct}': '%.1f' % pct,
        '{undone}': str(undone),
        '{risk_sentence}': risk_sentence,
    }

    def fill(t):
        for k, v in repl.items():
            t = t.replace(k, v)
        return t

    title_text = fill(title_line).rstrip('：')
    body_text = fill(body_line)

    # ===== 模板驱动生成（2026-09-01 用户确认：以模板 docx 为底稿）=====
    template_docx = args.template_docx or REPORT_TEMPLATE_DOCX
    if not os.path.exists(template_docx):
        print('[gen_report] ⚠ 模板缺失 %s，无法生成（请确认模板已就位）' % template_docx)
        sys.exit(1)
    doc = Document(template_docx)

    repl = {
        '{date}': date_cn,
        '{total}': str(total),
        '{done}': str(done),
        '{pct}': '%.1f' % pct,
        '{undone}': str(undone),
        '{risk_sentence}': risk_sentence,
    }

    # 1. 删除模板末尾使用说明段落
    strip_template_notes(doc)

    # 2. 替换正文/表格中的文本占位符
    fill_text_placeholders(doc, repl)

    # 3. 表0：楼栋汇总（8 固定楼栋 + 合计）
    t0 = doc.tables[0]

    # 2026-10-11 修复（缺陷 4b 治本）：原实现把「清单块名 / 汇总行标签」直接拿去查
    # by_building，而两侧命名不一致导致多行恒为 0（与下方明细表自相矛盾）：
    #   · 汇总行标签「8-1」  vs by_building 键「8-1#」      （缺 '#'）
    #   · 汇总行标签「6#、9#（地下室区域）」 vs 键「6#、9#」（多修饰后缀）
    # 原 2026-09-12 的补丁把「6#、9#（地下室区域）」拆成 ['6#','9#'] 去查，
    # 但 by_building 用的是合并键「6#、9#」，两个单栋键均落空 → 该行仍恒为 0。
    # 治本方案：一律按「归一化键」索引 —— 去 '#'、去「（地下室区域）」修饰后比对，
    # 任一命名变体均可对齐；归一化后仍不同者视为不同楼栋，保持独立。
    def _nk(s):
        return (s or '').replace('#', '').replace('（地下室区域）', '').strip()

    byb_norm = {}
    for _k, _v in byb.items():
        _n = _nk(_k)
        if _n not in byb_norm:
            byb_norm[_n] = {'total': 0, 'done': 0, 'undone': 0}
        for _kk in byb_norm[_n]:
            byb_norm[_n][_kk] += _v.get(_kk, 0)

    for ri in range(1, len(t0.rows)):
        cells = t0.rows[ri].cells
        bname = cells[0].text.strip()
        if (not bname) or bname.startswith('合计'):  # 合计行
            set_cell_text(cells[1], str(total))
            set_cell_text(cells[2], str(done))
            set_cell_text(cells[3], str(undone))
            continue
        bdata = byb_norm.get(_nk(bname), {'total': 0, 'done': 0, 'undone': 0})
        set_cell_text(cells[1], str(bdata['total']))
        set_cell_text(cells[2], str(bdata['done']))
        set_cell_text(cells[3], str(bdata['undone']))

    # 4. 表1：隐患明细（按当天清单重建数据行，占位行为空则删除、多则增行）
    detail = read_detail_rows(args.docx)
    t1 = doc.tables[1]
    # 模板表1 只有表头 + 1 个占位行；以占位行(row1)为格式模板
    if len(t1.rows) >= 2:
        tpl_row = t1.rows[1]
        # 删除所有数据行
        while len(t1.rows) > 1:
            t1._tbl.remove(t1.rows[-1]._tr)
        for (bldg, content, closed) in detail:
            from docx import oxml
            import copy as _copy
            new_tr = _copy.deepcopy(tpl_row._tr)
            t1._tbl.append(new_tr)
            row = t1.rows[len(t1.rows) - 1]
            set_cell_text(row.cells[0], bldg, align='center')
            set_cell_text(row.cells[1], content, align='left')
            set_cell_text(row.cells[2], '是' if closed else '否', align='center')
            # 恢复对齐：楼栋居中、内容左对齐、闭合居中（模板占位行已含此格式，deepcopy 保留）

    out = os.path.join(os.path.dirname(os.path.abspath(args.docx)),
                       '安全隐患汇报_%s.docx' % today.strftime('%Y%m%d'))

    # 附：拟处罚事项明细（2026-10-30 张谦要求；无条目则不追加）
    if not args.no_penalty:
        ppath, P = _find_penalty_json(args.docx, args.penalty_json)
        n_pen = append_penalty_annex(doc, P)
        if n_pen:
            print("[gen_report] 处罚明细附录: %d 行 <- %s" % (n_pen, ppath))
        else:
            print("[gen_report] 处罚明细附录: 无（未找到明细或条目为 0）")

    doc.save(out)
    print("SAVED ->", out)
    print("total=%d done=%d undone=%d new=%d zero=%s" % (total, done, undone, new, zero))


if __name__ == '__main__':
    main()
