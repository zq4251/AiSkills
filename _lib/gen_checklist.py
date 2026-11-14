#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
gen_checklist.py —— 「检查点清单」生成器（从代码提取，不手写）
================================================================

版本：1.0.0（2026-10-17 建立）
治理依据：2026-10-17 用户裁定「执行」手册 v2.0 第 6 章 / §5.4 归类四步 / §15 第 3 项
输出：`AISkills/检查点清单.xlsx`（列：编号 | 检查点原文 | 层位 | 触发时机 | 判据 | 失败动作 | 来源）

原则（手册 §17.7）
-----------------
- **标识符从代码提取**（gate_deliver 的 `add()`、review_pics 的 `(level,type)`、
  match_verify 的 `reason`、preflight 的检查名）——避免"文档与代码分叉"。
- **语义（层位/判据/失败动作）人工给定**——这类判断无法从代码自动读出；
  未在语义表中登记的标识符一律标 `层位=待定`，提示补登。

用法
----
    python gen_checklist.py                 # 生成 xlsx
    python gen_checklist.py --dry-run       # 只打印统计，不写盘
"""

import argparse
import os
import re
import sys

ROOT = os.environ.get('AISKILLS_ROOT') or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SK_CHAIN = os.path.join(ROOT, '安全隐患清单流水线-10月版')
SK_PICS = os.path.join(ROOT, '隐患图片映射插入')
SK_AUTO = os.path.join(ROOT, '安全隐患自动填表')
OUT_XLSX = os.path.join(ROOT, '检查点清单.xlsx')

__version__ = '1.0.0'


# ──────────────────────────────────────────────────────────────
# 1. 从代码提取标识符（不写死）
# ──────────────────────────────────────────────────────────────
def _read(p):
    with open(p, 'r', encoding='utf-8') as f:
        return f.read()


def extract_gate_checks():
    """gate_deliver.py 的 add(\"X\", \"名称\", ...) → [(id, name), ...]"""
    src = _read(os.path.join(SK_CHAIN, 'scripts', 'gate_deliver.py'))
    out, seen = [], set()
    for m in re.finditer(r'add\(\s*"([A-Z][0-9]?)"\s*,\s*f?"([^"]+)"', src):
        cid, name = m.group(1), m.group(2)
        if (cid, name) in seen:
            continue
        seen.add((cid, name))
        out.append((cid, name))
    return out


def extract_review_types():
    """review_pics.py 的 issues.append({'level': 'X', 'type': 'y'}) → [(level, type)]"""
    src = _read(os.path.join(SK_PICS, 'scripts', 'review_pics.py'))
    out, seen = [], set()
    for m in re.finditer(r"issues\.append\(\{\s*'level':\s*'([A-Z]+)'[^}]*?'type':\s*'([a-zA-Z_]+)'", src):
        lv, tp = m.group(1), m.group(2)
        if (lv, tp) in seen:
            continue
        seen.add((lv, tp))
        out.append((lv, tp))
    return out


def extract_pending_reasons():
    """match_verify.py 的 'reason': 'xxx' → [reason, ...]"""
    src = _read(os.path.join(SK_PICS, 'scripts', 'match_verify.py'))
    return sorted(set(re.findall(r"'reason':\s*'([a-z0-9_]+)'", src)))


def extract_preflight_items():
    """preflight.py 的检查项（正则取 `[FAIL]`/`[OK]` 邻近的中文说明或函数名）。"""
    path = os.path.join(SK_CHAIN, 'scripts', 'preflight.py')
    if not os.path.exists(path):
        return []
    src = _read(path)
    items = []
    # 优先取形如 ("名称", ...) 或 check("名称") 的字符串
    for m in re.finditer(r'(?:check|add|item)\(\s*[fr]?"([^"]{2,30})"', src):
        s = m.group(1)
        if s not in items:
            items.append(s)
    return items


def count_warning_sites():
    """warnings.append / warning 输出点计数（含 scan.py 与 scan_pics.py）。"""
    n = 0
    for p in (os.path.join(SK_AUTO, 'scripts', 'scan.py'),
              os.path.join(SK_PICS, 'scripts', 'scan_pics.py')):
        if os.path.exists(p):
            n += len(re.findall(r'warnings?\.append\(|\bwarnings\b', _read(p)))
    return n


# ──────────────────────────────────────────────────────────────
# 2. 语义表（层位 / 触发时机 / 判据 / 失败动作）
#    层位 ∈ {模板, 校验, 语义, 人工, 待定}
# ──────────────────────────────────────────────────────────────
LAYER_TEMPLATE, LAYER_CHECK, LAYER_SEMANTIC, LAYER_HUMAN, LAYER_TBD = \
    '模板', '校验', '语义', '人工', '待定'

GATE_SEM = {
    'A':  (LAYER_CHECK, 'before_publish', '媒体部件数：排版前快照 == 交付件（须传 --before）', 'FAIL 阻断交付'),
    'A2': (LAYER_CHECK, 'before_publish',
           '已配对(col3/col5)的当日图片 md5 全部出现在 docx 内嵌媒体中；'
           '判据只取 match 产物 items，_待补全.json 的 no_bldg/multi_bldg 不算漏插',
           'FAIL 阻断交付（静默漏插，2026-10-24 实测）'),
    'B':  (LAYER_CHECK, 'before_publish', '逐块标题格式正确且「第 1 页」；页数① == ceil(行数/3)', 'FAIL 阻断交付'),
    'C':  (LAYER_CHECK, 'before_publish', '封面各统计数 == 正文实际条数（兼容两种封面形态）', 'FAIL 阻断交付'),
    'C2': (LAYER_CHECK, 'before_publish', '封面分栋逐组（3#、5# / 6#、9# …）逐组相等', 'FAIL 阻断交付'),
    'D':  (LAYER_CHECK, 'before_publish', '全部图片尺寸落在 6.0×5.0 ±0.12 cm', 'FAIL 阻断交付'),
    'E':  (LAYER_CHECK, 'before_publish', '列数 == 6 且表头六字段逐字一致', 'FAIL 阻断交付'),
    'F':  (LAYER_CHECK, 'before_publish', '不得含【待填】/【待确认】等残留占位符', 'FAIL 阻断交付'),
    'G':  (LAYER_CHECK, 'before_publish', '楼栋键位单调不减（order_key 最长键优先）', 'FAIL 阻断交付'),
    'H':  (LAYER_CHECK, 'before_publish', '工作目录根无 .process 过程文件残留', 'FAIL 阻断交付'),
    'I':  (LAYER_CHECK, 'before_publish', '页脚「共 M 页」 == Σ 各块页数①', 'FAIL 阻断交付'),
    'J':  (LAYER_CHECK, 'before_publish', '段内 sectPr 数 == 0（仅分页符段）', 'FAIL 阻断交付'),
    'K':  (LAYER_CHECK, 'before_publish', '数据行无 trPr/tblHeader、无表头填充色 1F4E79', 'FAIL 阻断交付'),
}

REVIEW_SEM = {
    # FAIL 级
    'missing_table': (LAYER_CHECK, 'after_render', '明细块存在（当场解析 docx）', 'FAIL 阻断收口'),
    'missing_row': (LAYER_CHECK, 'after_render', '图片落点行存在', 'FAIL 阻断收口'),
    # img_not_inserted 已由闸门 A2 在主链覆盖（2026-10-24）：
    #   判据 = 已配对图片 md5 全部落位于 docx 内嵌媒体。
    #   review_pics.py 不在主链，其同名检查降为模板层（已吸收），不占主表。
    'img_not_inserted': (LAYER_TEMPLATE, 'after_render', 'col3/col5 图片节点存在（已由闸门 A2 覆盖）', '已由 A2 覆盖，降层不占主表'),
    'bldg_mismatch': (LAYER_CHECK, 'after_render', '块楼栋 == 图片楼栋', 'FAIL 阻断收口'),
    'landing_lost': (LAYER_CHECK, 'after_render', 'seen 有落点记录 ⇒ 落点必有图', 'FAIL landing_lost 阻断收口'),
    # REVIEW 级
    'not_landscape': (LAYER_TEMPLATE, 'after_render', '页面 A4 横向', '改模板（应被 layout 吸收，不需检查）'),
    'col_width_bad': (LAYER_TEMPLATE, 'after_render', '列宽权重 [1.5,3.0,5.5,6.0,5.5,6.0] cm', '改模板（应被 layout 吸收）'),
    'not_center': (LAYER_TEMPLATE, 'after_render', '序号列 / 部位列居中', '改模板（应被 layout 吸收）'),
    'no_cant_split': (LAYER_TEMPLATE, 'after_render', '数据行 w:cantSplit', '改模板（应被 layout 吸收）'),
    'no_pagebreak': (LAYER_TEMPLATE, 'after_render', '块尾存在换页段 w:br type=page', '改模板（应被 layout 吸收）'),
    'font_style_bad': (LAYER_CHECK, 'after_render', 'col1/col2/col4 每 run eastAsia=宋体 且 sz=24', 'REVIEW 人工修正'),
    'img_size_bad': (LAYER_CHECK, 'after_render', '图片尺寸 6.0×5.0 ±0.12 cm', 'REVIEW 人工修正'),
    'content_empty': (LAYER_CHECK, 'after_render', 'col2 隐患内容非空', 'REVIEW 补写'),
    'part_empty': (LAYER_CHECK, 'after_render', 'col1 隐患部位非空', 'REVIEW 补写'),
    'measure_empty': (LAYER_CHECK, 'after_render', 'col4 整改要求非空', 'REVIEW 补写'),
    'seq_missing': (LAYER_CHECK, 'after_render', 'col0 序号存在', 'REVIEW 修正'),
    'seq_not_continuous': (LAYER_CHECK, 'after_render', '1..N 连续且无重复', 'REVIEW 修正（应阻断）'),
    'date_no_wrong': (LAYER_CHECK, 'after_render', '标题段「第 1 页 / 共 N 页」格式与数值', 'REVIEW 修正'),
    'date_block_wrong': (LAYER_CHECK, 'after_render', '块标题日期 == 基准日', 'REVIEW 修正'),
    'date_cover_wrong': (LAYER_CHECK, 'after_render', '封面巡查日期 == 基准日', 'REVIEW 修正'),
    'date_summary_wrong': (LAYER_CHECK, 'after_render', '封面统计数 == 正文实测', 'REVIEW 修正（见 gate C）'),
    'date_unknown': (LAYER_CHECK, 'after_render', '基准日可确定（三源至少命中一）', 'REVIEW 转人工确认'),
    'after_seq_manual': (LAYER_HUMAN, 'after_render', '整改图（_闭环）序号配对正确（C-14：N=昨日底稿项序）', '输出清单，用户目检确认'),
    'pending_': (LAYER_HUMAN, 'on_unmatched', '_待补全.json 剩余项', '写清单，不阻塞'),
    'legacy_seen': (LAYER_HUMAN, 'after_render', '旧 seen 记录无落点信息', '提示人工核对（不阻断）'),
}

PENDING_SEM = {
    'l0_quality_strong': ('禁止插入（质量问题，非安全问题）', 'L0 强词表拦截 → 禁插'),
    'l0_quality_weak':   ('命中 L0 弱词表', '降级为待人工确认'),
    'no_bldg':           ('文件名可解析出楼栋', '进 _待补全.json'),
    'no_block':          ('目标楼栋块存在', '进 _待补全.json'),
    'no_free_row':       ('块内存在空行可插', '转新增行分支 / 进 _待补全.json'),
    'multi_bldg':        ('文件名楼栋唯一', '进 _待补全.json（歧义）'),
    'verify_fail':       ('L1/L2/L3 三级校验通过', '进 _待补全.json'),
    'after_no_bldg':     ('整改图（_闭环）可解析楼栋', '进 _待补全.json'),
    'after_origin_missing': ('整改图能配到原图', '进 _待补全.json，人工核对'),
    'after_seq_oob':     ('整改图序号在原清单范围内', '人工核对配对'),
}

# 结构性检查点（非代码标识符，来自治理裁定与本次重构）
STRUCT_SEM = [
    ('PF-1',  '当日目录存在',                 LAYER_CHECK, 'preflight', '目录存在', '非 0 退出，不开工'),
    ('PF-2',  '今日清单底稿存在',             LAYER_CHECK, 'preflight', '底稿文件存在', '非 0 退出，不开工'),
    ('PF-3',  '昨日清单可定位',               LAYER_CHECK, 'preflight', '昨日同名录存在', '非 0 退出，不开工'),
    ('PF-4',  '隐患图片目录存在（可空但报数）', LAYER_CHECK, 'preflight', '目录存在', '非 0 退出，不开工'),
    ('PF-5',  '模板签名未变',                 LAYER_CHECK, 'preflight', 'base_docx + sha1 未变', '[FAIL] 基底已变！阻断'),
    ('PF-6',  '无 ~$ 锁文件',                 LAYER_CHECK, 'preflight', '无 WPS/Word 占用锁', '非 0 退出，不开工'),
    ('CH-1',  '必需步骤集 6 项全部 done/skipped_with_evidence', LAYER_CHECK, 'before_publish', 'state 三态（dedup/pics/layout/stat/cover/gate）', 'gate 不放行，不得交付'),
    ('CH-2',  'dedup 是否需要跑由代码判定',   LAYER_CHECK, 'dedup前', 'needs_dedup() 返回 (bool,evidence)', '判不出 → 抛异常停链'),
    ('CH-3',  'process 产物即证据（收尾数文件）', LAYER_CHECK, 'before_publish', 'step{NN}_{id}.json 齐备', '缺产物即视为未完成'),
    ('BD-1',  '基准日唯一实现（无静默回退今天）', LAYER_CHECK, 'preflight', '全库 grep：base_date.py 之外无内联基准日/date.today 回退（CK-018）', 'FAIL，列违规文件与行号'),
    ('CI-1',  'items.json 契约（时限/字数/动作词）', LAYER_CHECK, 'before_fill', 'content 含 完成时限={基准日+2}前；content≤90、measure≤85；measure 含分类动作词', '拒绝进入 fill，令重来'),
]


# ──────────────────────────────────────────────────────────────
# 3. 组装与写盘
# ──────────────────────────────────────────────────────────────
def build_rows():
    rows = []

    def push(cid, text, layer, when, judge, action, src):
        rows.append([cid, text, layer, when, judge, action, src])

    # 前置 / 结构性
    for cid, text, layer, when, judge, action in STRUCT_SEM:
        push(cid, text, layer, when, judge, action, '治理裁定 + 本手册 §6/§8')

    # 闸门 A–K
    for cid, name in extract_gate_checks():
        layer, when, judge, action = GATE_SEM.get(
            cid, (LAYER_TBD, 'before_publish', '（未登记）', '（未登记）'))
        push(f'GD-{cid}', f'[闸门] {name}', layer, when, judge, action, 'gate_deliver.py')
        if cid == 'A':
            pass

    # 匹配拦截
    for r in extract_pending_reasons():
        judge, action = PENDING_SEM.get(r, ('（未登记）', '（未登记）'))
        push(f'MK-{r}', f'[匹配拦截] {r}', LAYER_CHECK, 'after_match', judge, action, 'match_verify.py')

    # 审查（FAIL + REVIEW）
    for lv, tp in extract_review_types():
        layer, when, judge, action = REVIEW_SEM.get(
            tp, (LAYER_TBD, 'after_render', '（未登记）', '（未登记）'))
        push(f'RV-{tp}', f'[{lv}] {tp}', layer, when, judge, action, 'review_pics.py')

    # 扫描告警（合并为一组）
    push('SC-1', f'[扫描告警] scan.py/scan_pics.py 告警点（实测 {count_warning_sites()} 处）',
         LAYER_CHECK, 'scan', '描述重复/未识别楼层/无图/楼栋不一致/序号异常',
         'WARN 不阻断；需人工核对（转 _待补全.json）', 'scan.py, scan_pics.py')

    return rows


def write_xlsx(rows, path):
    """写两个 sheet：
    · 「检查点清单」= 生效检查点（**不含模板层**，兑现「被模板吸收即删」）
    · 「已吸收（模板层）」= 已由 layout 钉死、不再需要检查的条目（保留可追溯，不占主表）
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

    headers = ['编号', '检查点原文', '层位', '触发时机', '判据', '失败动作', '来源']
    active = [r for r in rows if r[2] != LAYER_TEMPLATE]
    absorbed = [r for r in rows if r[2] == LAYER_TEMPLATE]

    wb = Workbook()
    ws = wb.active
    ws.title = '检查点清单'
    head_fill = PatternFill('solid', fgColor='1F4E79')
    head_font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
    thin = Side(style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    layer_fill = {
        LAYER_TEMPLATE: PatternFill('solid', fgColor='E2EFDA'),
        LAYER_CHECK:    PatternFill('solid', fgColor='FFF2CC'),
        LAYER_SEMANTIC: PatternFill('solid', fgColor='DEEBF7'),
        LAYER_HUMAN:    PatternFill('solid', fgColor='FCE4D6'),
        LAYER_TBD:      PatternFill('solid', fgColor='F2F2F2'),
    }

    def _fill_sheet(sheet, data):
        sheet.append(headers)
        for c in sheet[1]:
            c.fill, c.font, c.border = head_fill, head_font, border
            c.alignment = Alignment(horizontal='center', vertical='center')
        for r in data:
            sheet.append(r)
        for i in range(2, len(data) + 2):
            for j, c in enumerate(sheet[i], start=1):
                c.border = border
                c.font = Font(name='宋体', size=10)
                c.alignment = Alignment(vertical='center', wrap_text=(j in (2, 5, 6)))
            sheet.cell(i, 3).fill = layer_fill.get(sheet.cell(i, 3).value, layer_fill[LAYER_TBD])
            sheet.cell(i, 3).alignment = Alignment(horizontal='center', vertical='center')
        for j, w in enumerate([10, 34, 8, 14, 46, 26, 22], start=1):
            sheet.column_dimensions[chr(64 + j)].width = w
        sheet.freeze_panes = 'A2'
        sheet.auto_filter.ref = f'A1:G{len(data) + 1}'

    _fill_sheet(ws, active)

    ws2 = wb.create_sheet('已吸收（模板层）')
    _fill_sheet(ws2, absorbed)
    note_row = len(absorbed) + 3
    ws2.cell(note_row, 1,
             '说明：这些条目已由 layout 钉死（固定行高/列宽/居中/cantSplit/块尾换页），'
             '按手册铁律 6「模板能钉死的不做检查点」，不再占用主表；保留此处仅供追溯。')
    ws2.cell(note_row, 1).font = Font(name='宋体', size=9, italic=True, color='808080')

    wb.save(path)
    return len(active), len(absorbed)


def main():
    ap = argparse.ArgumentParser(description='检查点清单生成器')
    ap.add_argument('--dry-run', action='store_true', help='只打印统计')
    ap.add_argument('--out', default=OUT_XLSX)
    a = ap.parse_args()

    rows = build_rows()
    from collections import Counter
    layers = Counter(r[2] for r in rows)
    print(f'[gen_checklist] 共 {len(rows)} 条（生效 {len(rows) - layers.get(LAYER_TEMPLATE, 0)}'
          f' + 已吸收模板层 {layers.get(LAYER_TEMPLATE, 0)}）')
    for k, v in layers.most_common():
        print(f'    {k}: {v}')
    if layers.get(LAYER_TBD):
        print(f'    ⚠ 未登记语义（层位=待定）{layers[LAYER_TBD]} 条，请补 SEM 表')
    if a.dry_run:
        return 0
    n_active, n_absorbed = write_xlsx(rows, a.out)
    print(f'[gen_checklist] 已写 {a.out}（主表 {n_active} 条 + 附页 {n_absorbed} 条）')
    return 0


if __name__ == '__main__':
    sys.exit(main())
