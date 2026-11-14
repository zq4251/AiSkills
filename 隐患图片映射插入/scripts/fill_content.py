#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
隐患图片映射插入 · 内容补全（半成品填空）
按「图片文件名=隐患描述」为有图但内容空的行的 col2(隐患内容)/col4(整改要求) 生成三段式文本。
同时处理剩余待补全中可自动定位的图片（新增行）。

用法：
    python fill_content.py DOCX_WORK --scan _scan.json [--date 2026年8月12日] [--out 输出]
"""
import argparse
import datetime
import json
import os
import re
import sys
from docx import Document
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT

# ── 基准日单一实现（2026-10-17 统一；权威 = AISkills/_lib/base_date.py）──────
def _load_base_date():
    """导入 `_lib/base_date.py`。**本仓优先**（2026-10-17 v2.0 隔离改造）：
    先自 __file__ 上溯找含 `_lib` 的本仓根，再退 AISKILLS_ROOT，最后退 live 默认路径。"""
    try:
        import base_date as _b
        return _b
    except ImportError:
        _root, _p = None, os.path.dirname(os.path.abspath(__file__))
        for _ in range(4):
            if os.path.isdir(os.path.join(_p, '_lib')):
                _root = _p
                break
            _p = os.path.dirname(_p)
        _lib = os.path.join(_root or os.environ.get('AISKILLS_ROOT') or r'C:\Users\张谦\AISkills', '_lib')
        if _lib not in sys.path:
            sys.path.insert(0, _lib)
        import base_date as _b
        return _b


_bd = _load_base_date()


def load_json(p):
    with open(p, 'r', encoding='utf-8') as f:
        return json.load(f)


def set_cell_text_simple(cell, text, center=False):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.shared import Pt
    first_p = cell.paragraphs[0]
    for r in list(first_p.runs):
        r._element.getparent().remove(r._element)
    for extra in cell.paragraphs[1:]:
        if extra._p.findall('.//' + qn('w:drawing')):
            continue
        extra._p.getparent().remove(extra._p)
    run = first_p.add_run(text)
    # 统一字体：宋体 小四12pt（2026-08-12 张谦确认：正文统一 宋体 小四）
    run.font.name = '宋体'
    run.font.size = Pt(12)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), '宋体')
    rFonts.set(qn('w:hAnsi'), '宋体')
    rFonts.set(qn('w:eastAsia'), '宋体')
    sz = rPr.find(qn('w:sz'))
    if sz is None:
        sz = OxmlElement('w:sz')
        rPr.append(sz)
    sz.set(qn('w:val'), '24')  # 12pt 半磅=24
    if center:
        first_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


# ============================================================
# 方案一：措施动词库差异化 + 风险等级分层（2026-08-14 实施）
# 原则：措施必须含"来自隐患本体的具体动作"，通用套话判不合格。
# ============================================================

# 8 分类风险等级（张谦总监视角确认口径）
#   重大（高处坠落）：临边0/洞口1/高处2/脚手架5/模板支撑6
#   较大（触电火灾）：线路3/配电4/积水7
#   一般（绊倒受阻）：杂物8
# 风险由分类直接决定，不再用关键词二次匹配（2026-08-14 简化，防漏判）
RISK_MAJOR_IDX = (0, 1, 2, 5, 6)
RISK_MEDIUM_IDX = (3, 4, 7)

# 8 分类措施模板：每类含 具体动作 + 排查同类 + 长效管控 三段，
# 动作词必须来自隐患本体，禁止"整改消除"空泛套话。
MEASURES = [
    # 1 临边防护
    (('临边', '防护栏杆', '围挡', '护栏', '踢脚板', '楼梯间'),
     '整改措施：现场立即恢复临边标准化防护栏杆并固定牢靠，封闭全部敞口，确保防护连续牢固无缺口；'
     '检查同区域同类防护设施，缺失处同步补齐；安排专人每日巡检，防护被拆除或移位后第一时间复原。'),
    # 2 洞口防护（含 密闭网/安全网/兜网）
    (('洞口', '电梯井', '采光井', '兜网', '安全网', '密闭网', '密目网'),
     '整改措施：现场立即加装防护盖板或安全兜网并固定牢靠，封闭洞口防止人员坠落；'
     '恢复张拉密闭网并加密固定点，确保覆盖完整连续；安排专人定期检查固定状态及破损情况，破损处及时更换补强。'),
    # 3 高处作业
    (('未系安全带', '未佩戴安全帽', '安全带', '安全帽', '登高', '梯子'),
     '整改措施：现场立即责令停止违章作业，规范佩戴并系挂安全带后方可复工；'
     '作业前完成安全交底并落实可靠挂点，安排专人现场监护；监理将高处作业个人防护列为必查项，违章即停工整改。'),
    # 4 临时用电-线路类
    (('电线', '电缆', '拖地', '接地', '绝缘', '插座', '照明', '排插'),
     '整改措施：现场立即将线缆架空布设并加装绝缘挂钩，过路线缆加装硬质防护套管，严禁拖地敷设；'
     '检查整条线路绝缘完好情况，破损处更换处理；落实电工每日巡查线路并如实记录。'),
    # 5 临时用电-配电箱类
    (('配电箱', '电箱', '配电'),
     '整改措施：现场立即规整配电箱内私拉乱接线路，按规范接驳并挂锁管理；'
     '修复更换损坏插座，将箱体移至规范位置固定牢靠；落实电工每日检查配电箱运行状态并如实填写巡查记录。'),
    # 6 脚手架
    (('脚手架', '架体', '踏板', '斜撑', '外架'),
     '整改措施：现场立即按规范整改架体，补齐防护栏杆、踢脚板及密目网，调平底座；'
     '检查架体连接件稳固情况，松动处重新加固；安排专人每日检查脚手架防护完好性，验收合格后方可投入使用。'),
    # 7 模板支撑
    (('模板支撑', '扫地杆', '剪刀撑', '立杆'),
     '整改措施：现场立即按专项方案补齐扫地杆、剪刀撑，校正立杆间距与垂直度；'
     '全面排查同区域支撑体系，松动缺失处同步处理；未经复核验收不得进入下道工序，加强过程巡检与技术交底。'),
    # 8 积水截水
    (('积水', '浸泡', '渗漏', '防汛'),
     '整改措施：现场即刻抽排积水，封堵渗漏水源；将浸泡电缆抬高架空布设，排查线缆绝缘完好情况；'
     '安排专人巡检积水状况，恢复防汛设施，落实常态管控。'),
    # 9 杂物垃圾（含 堆载/材料堆放）
    (('垃圾', '杂物', '堆放', '堆载', '堵塞'),
     '整改措施：现场立即清运堆放材料与垃圾杂物，恢复通道畅通；落实工完场清，保持作业面整洁；'
     '安排专人定时清扫检查，杜绝再次堆放。'),
    # 10 设备及安全装置（大类：物的不安全状态；小类：设备、安全装置损坏、维护保养不良）2026-08-25 用户确认
    (('压力表', '油污', '施工电梯', '安全装置', '防护装置', '设备', '维护', '保养', '失效', '故障'),
     '整改措施：现场立即检修损坏的设备或安全装置，清理油污并更换损坏部件，恢复其安全功能与良好状态；'
     '对同类设备设施全面排查，失效损坏件一并处理；安排专人定期维护保养并如实记录，杜绝带病运行。'),
]

# 未命中兜底：保留三段式骨架但不再空泛（含"查明成因"具体指令）
FALLBACK_MEASURE = ('整改措施：现场立即整改该处隐患并查明成因；'
                    '检查同区域同类问题一并处理；安排专人巡检，落实常态化管控。')

# ============================================================
# 定点映射表（2026-08-28 张谦新增）：关键词命中优先于分类模板，
# 用于「分类词库覆盖不到但需定制措辞」的隐患（如 三级临电箱悬空）。
# subject=隐患描述主体（不含位置，位置由 bldg+floor 拼接）；risk=风险后果句；
# measure=整改要求（含"整改措施："前缀，三段式）。
# ============================================================
SPECIFIC_MAP = [
    {
        'kws': ('三级箱悬空', '第三级箱悬空', '三级电箱', '电箱悬空', '三级临电箱'),
        'subject': '三级临电箱悬空固定不牢',
        'risk': '易坠落伤人、扯线漏电引发触电火灾风险',
        'measure': '整改措施：立即停机规范固定电箱、规整线路，完善防护并验收合格；'
                   '全面排查同类隐患，安排专人巡检，落实常态化管控。',
    },
]


def find_specific(kw):
    """定点映射命中检查：kw 含任一触发词 → 返回定制条目，否则 None。"""
    kw = kw or ''
    for spec in SPECIFIC_MAP:
        if any(k in kw for k in spec['kws']):
            return spec
    return None


def classify_kw(kw):
    """按关键词返回分类索引；未命中返回 -1。顺序优先：模板支撑>脚手架>高处>洞口>临边>配电>线路>积水>杂物。"""
    kw = kw or ''
    order = [
        (6, ('模板支撑', '扫地杆', '剪刀撑', '立杆')),
        (5, ('脚手架', '架体', '踏板', '斜撑', '外架')),
        (2, ('未系安全带', '未佩戴安全帽', '安全带', '安全帽', '登高', '梯子')),
        (1, ('洞口', '电梯井', '采光井', '兜网', '安全网', '密闭网', '密目网')),
        (0, ('临边', '防护栏杆', '围挡', '护栏', '踢脚板', '楼梯间')),
        (4, ('配电箱', '电箱', '配电')),
        (3, ('电线', '电缆', '拖地', '接地', '绝缘', '插座', '照明', '排插')),
        (7, ('积水', '浸泡', '渗漏', '防汛')),
        (8, ('垃圾', '杂物', '堆放', '堆载', '堵塞')),
        (9, ('压力表', '油污', '施工电梯', '安全装置', '防护装置', '设备', '维护', '保养', '失效', '故障')),
    ]
    for idx, kws in order:
        if any(k in kw for k in kws):
            return idx
    return -1


def gen_content(kw, bldg, floor, status='正常', base_date=None):
    """按文件名 kw 生成隐患内容，风险句按分类等级分层。kw 即隐患描述。
    2026-08-14 修复：无楼层图片的部位列回填了楼栋号，此处避免楼栋重复拼接（如 3#3#）。
    2026-08-14 新增：完成时限状态参数——status='停工' 输出「立即整改」；status='正常' 输出「基准日+2 前」。
    2026-08-28 新增：定点映射优先——命中 SPECIFIC_MAP 用定制描述主体与风险句，不落分类兜底。"""
    kw = kw or ''
    spec = find_specific(kw)
    if spec:
        subject = spec['subject']
        risk = spec['risk']
    else:
        subject = kw
        idx = classify_kw(kw)
        if idx == -1:
            risk = '存在人员伤亡和次生安全风险'
        elif idx in RISK_MAJOR_IDX:
            risk = '存在高处坠落重大风险，易造成人员伤亡'
        elif idx in RISK_MEDIUM_IDX:
            risk = '存在触电和电气火灾双重风险'
        elif idx == 9:
            # 设备及安全装置（大类：物的不安全状态）：一般风险
            risk = '存在设备故障引发次生安全风险'
        else:
            risk = '存在人员绊倒摔伤和通道受阻风险'
    # 位置拼接去重：floor 已含楼栋号（无楼层回填场景）则不重复拼 bldg
    if floor and bldg and bldg in floor:
        loc = floor
    elif floor:
        loc = f'{bldg}{floor}'
    else:
        loc = bldg or ''
    # 完成时限：停工 → 立即整改；正常 → 基准日+2
    if status == '停工':
        deadline_txt = '立即整改'
    else:
        if base_date is None:
            # 2026-10-17：删除静默回退今天（手册 v2.0 缺口②）；基准日必须由 main 显式传入
            raise _bd.BaseDateError('gen_content 未收到基准日（禁止静默回退今天）')
        dl = _bd.deadline_str(base_date)
        deadline_txt = f'{dl}前'
    return f'问题：{loc}{subject}，{risk}。完成时限：{deadline_txt}'


def gen_measure(kw):
    """按分类返回措施文本；定点映射优先，未命中走分类模板，再兜底。"""
    kw = kw or ''
    spec = find_specific(kw)
    if spec:
        return spec['measure']
    idx = classify_kw(kw)
    if idx == -1:
        return FALLBACK_MEASURE
    return MEASURES[idx][1]


def check_measure_valid(kw, measure):
    """硬验收：措施必须含至少一个分类动作词，空泛套话判不合格。
    定点映射条目视为已验证（定制文本来自人工确认），直接通过。"""
    kw = kw or ''
    if find_specific(kw):
        return True, ''
    idx = classify_kw(kw)
    if idx == -1:
        # 兜底措施只要非空即过（含"查明成因"指令）
        return True, ''
    action_words = MEASURES[idx][0]
    hit = [a for a in action_words if a in measure]
    if not hit:
        return False, f'措施未含分类动作词 {action_words[:3]}'
    return True, ''


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx', help='_工作.docx 路径（就地修改）')
    ap.add_argument('--scan', required=True, help='_scan.json（用于图→行映射）')
    ap.add_argument('--date', default=None, help='清单日期（完成时限基准，默认文件名推断，格式 2026-08-14 或 2026年8月14日）')
    ap.add_argument('--status', default='正常', choices=['正常', '停工'],
                    help='项目状态：停工=立即整改；正常=基准日+2（默认正常）')
    ap.add_argument('--match', default=None, help='_match.json 可选（含块/行映射）')
    ap.add_argument('--out', default=None, help='输出路径（默认覆盖输入）')
    args = ap.parse_args()

    doc = Document(args.docx)
    out = args.out or args.docx
    scan = load_json(args.scan)

    # 基准日推算（2026-10-17 统一 → _lib/base_date.py）：
    #   --date 显式 > 文档表头日期 > 文件名 MM.DD > BaseDateError（禁止静默回退今天）
    try:
        base_date = _bd.resolve_base_date(args.docx, doc=doc, explicit=args.date)
    except _bd.BaseDateError as e:
        print(f'[fill_content] FAIL: {e}', file=sys.stderr)
        sys.exit(2)
    print(f'[fill_content] 状态={args.status} 基准日={base_date.isoformat()} '
          f'期望时限={_bd.deadline_str(base_date)} 前' if args.status != '停工'
          else f'[fill_content] 状态=停工 完成时限=立即整改')

    # 行定位辅助：表索引 → 块楼栋
    def block_of_table(ti):
        body_children = list(doc.element.body)
        idx = body_children.index(doc.tables[ti]._tbl)
        for j in range(idx - 1, max(-1, idx - 6), -1):
            if body_children[j].tag == qn('w:p'):
                from docx.text.paragraph import Paragraph
                txt = Paragraph(body_children[j], doc).text.strip()
                if txt.startswith('楼栋：'):
                    m = re.search(r'楼栋：([^\s　]+)', txt)
                    return m.group(1) if m else ''
        return ''

    # 建立「有图但内容空」的行清单
    targets = []  # (ti, ri, bldg, floor, kw)
    for ti in range(1, len(doc.tables)):
        tbl = doc.tables[ti]
        bldg = block_of_table(ti)
        for ri in range(1, len(tbl.rows)):
            cs = tbl.rows[ri].cells
            if len(cs) < 6:
                continue
            has3 = len(cs[3]._tc.findall('.//' + qn('w:drawing'))) > 0
            c2 = cs[2].text.strip()
            if has3 and not c2:
                floor = cs[1].text.strip()
                targets.append((ti, ri, bldg, floor, ''))

    # 从 scan 匹配 kw：该表楼栋下的图片 → kw
    # 2026-08-14 修复：楼栋归一化复用 scan_pics.BLDG_ALIAS（原残缺映射导致"3号楼"≠"3#" 匹配为空，kw 全兜底"现场安全隐患"）
    try:
        from scan_pics import BLDG_ALIAS
    except Exception:
        BLDG_ALIAS = {'3号楼': '3#', '5号楼': '5#', '3#楼': '3#', '5#楼': '5#',
                      '8-1号楼': '8-1', '8-2号楼': '8-2', '8-3号楼': '8-3', '8-5号楼': '8-5'}
    pics_by_bldg = {}
    for p in scan.get('pics', {}).get('pics', []):
        if p.get('bldg'):
            pics_by_bldg.setdefault(p['bldg'], []).append(p)

    # ============================================================
    # 2026-08-19 新增判断（用户确认）：补全前先检查今日是否有「新增隐患」。
    # 判定口径：① 扫描中有新原图（非整改后图，is_after=false）
    #          ② 存在「有 col3 图但 col2 内容空」的行（targets）。
    # 两者均为 0 → 今日无新增隐患（如当日仅收到整改后回复图），
    # 直接跳过内容补全，绝不臆造内容；输出文件复制输入，保持阶段链完整。
    # ============================================================
    new_orig_pics = [p for p in scan.get('pics', {}).get('pics', [])
                     if not p.get('is_after')]
    if not targets and not new_orig_pics:
        print('[fill_content] 判断：今日无新增隐患'
              f'（新原图 {len(new_orig_pics)} 张、有图无内容行 {len(targets)} 行）'
              '，跳过内容补全，不生成任何内容 ✓')
        if out != args.docx:
            import shutil
            shutil.copy2(args.docx, out)
            print(f'[fill_content] 输出文件复制为 {out}（内容未改动）')
        return
    print(f'[fill_content] 判断：今日有新增隐患'
          f'（新原图 {len(new_orig_pics)} 张、有图无内容行 {len(targets)} 行），执行补全')

    filled = []
    used_md5 = set()
    for ti, ri, bldg, floor, _ in targets:
        # 该楼栋未使用图片中取第一张（按顺序，用完即从池中移除）
        bldg_key = BLDG_ALIAS.get(bldg, bldg)
        # 2026-08-14 修复：仅用原图填内容，过滤 _闭环 整改图（防整改图被当原图生成内容）
        pool = [p for p in pics_by_bldg.get(bldg_key, [])
                if p['md5'] not in used_md5 and not p.get('is_after')]
        kw = ''
        if pool:
            # 优先楼层完全匹配
            for p in pool:
                if p.get('floor') and floor and p['floor'] == floor:
                    kw = p.get('kw', '')
                    used_md5.add(p['md5'])
                    break
            if not kw:
                kw = pool[0].get('kw', '')
                used_md5.add(pool[0]['md5'])
        if not kw:
            kw = '现场安全隐患'
        content = gen_content(kw, bldg_key, floor, status=args.status, base_date=base_date)
        measure = gen_measure(kw)
        # 硬验收：措施必须含分类动作词（方案一，2026-08-14）
        ok, msg = check_measure_valid(kw, measure)
        if not ok:
            print(f'  ⚠ [fill_content] 表{ti} 行{ri} 措施验收失败: {msg}')
        cs = doc.tables[ti].rows[ri].cells
        set_cell_text_simple(cs[2], content)
        set_cell_text_simple(cs[4], measure)
        filled.append((ti, ri, kw, ok))
        print(f'[fill_content] 表{ti} 行{ri} [{bldg}] kw={kw} 措施验收={"✓" if ok else "✗"}')

    doc.save(out)
    print(f'[fill_content] 完成 {len(filled)} 行 → {out}')


if __name__ == '__main__':
    main()
