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

# 每日汇报模板（2026-08-25 用户确认：固定本地路径，改模板即改此处文件）
TEMPLATE_PATH = r'C:\Users\张谦\.dsh\skills\07-situation-report\模板\每日汇报模板_v1.md'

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


def clean_building_report(br):
    """兜底清洗：去 markdown # 前缀、去冗余『问题：』标签、去任何残留括号。"""
    br = re.sub(r'^#\s*', '', br, flags=re.M)
    br = re.sub(r'：问题：', '：', br)
    br = re.sub(r'[（）()]', '', br)
    return br


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--stat', default=None)
    ap.add_argument('--date', default=None, help='统计日期 ISO，用于定位 stat json')
    ap.add_argument('--skip-guard', action='store_true',
                    help='跳过阶段护栏（跨日去重前置检查），仅当确认清单已去重时使用')
    ap.add_argument('--template', default=None, help='每日汇报模板路径（默认 07-situation-report/模板/每日汇报模板_v1.md）')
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
    # 风险类型句：1 类不带「等」，多类带「等」；'其他' 为诊断项不进入汇报句式
    rts = [r for r in S.get('risk_types', []) if r['cat'] != '其他']
    if len(rts) == 1:
        risk_sentence = rts[0]['cat'] + '类型'
    elif len(rts) > 1:
        risk_sentence = '、'.join(r['cat'] for r in rts) + '等类型'
    else:
        risk_sentence = '其他类型'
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

    doc = Document()
    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(11)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    # 标题（黑体 16 居中）
    tp = doc.add_paragraph(); tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(tp.add_run(title_text), '黑体', 16, bold=True)
    sp = doc.add_paragraph(); sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(sp.add_run('统计基准日：%s' % date_cn), '宋体', 11)

    # 正文一句话（复制即用）
    add_para(doc, body_text)

    # 楼栋汇总表（保留，其他信息不生成）
    add_para(doc, '各楼栋隐患情况一览：')
    add_table(doc, ['楼栋', '隐患总数', '已闭环', '未整改'],
              [[b, byb[b]['total'], byb[b]['done'], byb[b]['undone']] for b in byb]
              + [['合计', total, done, undone]])

    out = os.path.join(os.path.dirname(os.path.abspath(args.docx)),
                       '安全隐患汇报_%s.docx' % today.strftime('%Y%m%d'))
    doc.save(out)
    print("SAVED ->", out)
    print("total=%d done=%d undone=%d new=%d zero=%s" % (total, done, undone, new, zero))


if __name__ == '__main__':
    main()
