# -*- coding: utf-8 -*-
"""
监理日报 -> 区域拆分 每日数据提取器 v2（高精度版）
可靠性分级：
  A级（自动、准确）：人数 head / 施工进展 prog / 今日进度 prog_today / 气象
  B级（自动、按楼栋关键词归属，需人工核对）：验收 acc / 材料 mat
  C级（自动、格式依赖，需人工核对）：安全 safety（销项清单）/ 质量 quality
无法可靠归属的标【待确认】，绝不臆造。
输出：每日 JSON（供生成器使用）
"""
import os, re, glob, json
from docx import Document

# 月份基准目录：默认 2026年8月；跨月（如9月）时用环境变量 JL_MONTH_BASE 覆盖
BASE = os.environ.get('JL_MONTH_BASE', r'D:\项目\黄石二中\监理日志\2026年8月')

# 楼栋 -> 区域归属（页一 0 / 页二 1 / 页三 2）
# 楼栋 -> 区域归属（页一 0 / 页二 1 / 页三 2）
# 用正则 + 负向前瞻 (?<![0-9\-])，避免 "8-3#楼" 误匹配 "3#楼"、"8-25#楼" 误匹配 "5#楼"
REGION_PAT = [
    (0, [r'(?<![0-9\-‑])3#(?![0-9])', r'(?<![0-9\-‑])5#(?![0-9])',
         r'3号教学楼', r'5号综合楼',
         r'(?<![0-9\-‑])3号楼', r'(?<![0-9\-‑])5号楼']),
    # 页二含 9# 楼独立模式（2026-09-04 修复）：源文件以"9#楼"单称（如 R11"今日对9#楼现场钢筋绑扎…"、
    # mat"用于5#楼、9#楼"）时归页二 6#、9# 楼区域；此前仅识别"6#、9#楼"连写导致 9# 单称误落页一
    (1, [r'6#、9#\s*楼地下室', r'6#、9#\s*楼', r'6#及9#\s*楼地下室', r'6#9#地下室', r'6#及9#地下室', r'地下室',
         r'(?<![0-9\-‑])9#(?![0-9])', r'(?<![0-9\-‑])9号楼',
         r'(?<![0-9\-‑])8[‑\-]1(?![0-9])', r'(?<![0-9\-‑])8[‑\-]2(?![0-9])',
         r'女生宿舍', r'8#[-‑]1', r'8#[-‑]2']),
    (2, [r'(?<![0-9\-‑])8[‑\-]3(?![0-9])', r'(?<![0-9\-‑])8[‑\-]4(?![0-9])',
         r'(?<![0-9\-‑])8[‑\-]5(?![0-9])',
         r'8#[-‑]3', r'8#[-‑]4', r'8#[-‑]5', r'男生宿舍']),
]
OUTDOOR_KW = ['室外工程', '室外区域', '运动场', '雨水管', '水泥管', '北门', '室外', '绿化工程']
# 验收/材料 工序关键词（用于从叙述中识别条目）
ACC_KW = ['验收', '隐蔽', '见证', '交底', '抽检', '取样', '检测', '巡查', '考察', '商讨', '收方', '复查']
# 2026-09-04 加 '复查'：R9 整改复查类条目（如 9/3"3#教学楼二层构造柱整改复查：…整改完成，报验合格"）
# 此前不含任何 ACC_KW 被整条跳过，导致该区域当日误成"今日未进行验收"
MAT_KW = ['入场验收', '进场', '材料']


def get_cell_text(table, ri):
    seen = []
    for c in table.rows[ri].cells:
        x = c.text.strip()
        if x and x not in seen:
            seen.append(x)
    return '\n'.join(seen)


def which_region(text):
    """按楼栋正则判断归属：先区域（页一/页二/页三），命中即返回；否则检查室外关键词；均未命中返回 None。"""
    for ridx, pats in REGION_PAT:
        for p in pats:
            if re.search(p, text):
                return ridx
    for kw in OUTDOOR_KW:
        if kw in text:
            return -1
    return None


def which_regions_multi(text):
    """返回文本命中的所有区域（0/1/2 集合），用于跨区域材料的多页归属。
    例：桥架「拟用于 3#、5#、8# 楼施工」→ {0,1,2}（三页均列，用户 8/22 确认）。"""
    rs = set()
    for ridx, pats in REGION_PAT:
        for p in pats:
            if re.search(p, text):
                rs.add(ridx)
    return rs


def split_sentences(text):
    """按句号/分号/换行切分，过滤过短片段。
    注意：材料/验收条目内部常含多个句号，整句切碎会导致楼栋关键词丢失。
    改为：优先按换行/分号切，句号仅作为兜底。"""
    out = []
    for s in re.split(r'[\n；]', text):
        s = s.strip().lstrip('·◆ ')
        if len(s) >= 8:
            out.append(s)
        elif len(s) >= 3:
            out.append(s)
    return out


def split_r11(text):
    """R11 问题行专用切分：按句号/分号/换行切（区别于 split_sentences 不切句号）。
    R11 中安全句与质量句常以「。；」分隔（如 8/19"…整改完成率85.7%…方面。质量方面发现…"），
    若不切句号，整段含"质量"会误入质量栏（用户 2026-08-24 反馈的描述错位）。"""
    out = []
    for s in re.split(r'[。；\n]', text):
        s = s.strip().lstrip('·◆ ')
        if len(s) >= 4:
            out.append(s)
    return out


def split_quality_by_building(sent):
    """质量句按楼栋拆分子句（用户 2026-08-24 确认：质量问题需拆分到对应区域页）。
    例："8-1 宿舍楼五、六层消防箱过梁…问题，5# 综合楼二层墙体拉结筋布设缺失。"
    → ["8-1 宿舍楼五、六层消防箱过梁…问题", "5# 综合楼二层墙体拉结筋布设缺失"]。
    过短子句（<8 字）并入下一子句（如"8-1、8-2"列表前缀）。
    同区域相邻指称不设分割点（2026-09-04 修复）：如 8/30"9#楼包括地下室结构梁底筋普遍漏绑"——
    9#楼 与 地下室 同属页二，若各设分割点会把同一质量问题劈成"9#楼包括"+"地下室结构梁底筋…"两个残缺子句。"""
    hits = []  # (位置, 区域) 有序列表
    for ridx, pats in REGION_PAT:
        for p in pats:
            for m in re.finditer(p, sent):
                hits.append((m.start(), ridx))
    hits.sort()
    positions, prev_ridx = [], None
    for pos, ridx in hits:
        if positions and ridx == prev_ridx:
            continue  # 同区域连续指称：不新增分割点
        positions.append(pos)
        prev_ridx = ridx
    if len(positions) <= 1:
        return [sent]
    parts = []
    for i, pos in enumerate(positions):
        end = positions[i + 1] if i + 1 < len(positions) else len(sent)
        seg = sent[pos:end].strip('，,。；; ')
        if seg:
            parts.append(seg)
    merged = []
    for seg in parts:
        if merged and len(seg) < 8:
            merged[-1] += '，' + seg
        else:
            merged.append(seg)
    return merged


def extract_day(month_dir, date_str):
    day_path = os.path.join(BASE, month_dir)
    report = [f for f in glob.glob(os.path.join(day_path, '*监理日报*.docx'))
              if not os.path.basename(f).startswith('~$')]
    # 2026-09-04 修复：Word/WPS 打开中的 ~$ 锁文件亦匹配"*监理日报*.docx"且 glob 不保证排序，
    # 可能被当作 report[0] 导致 PackageNotFoundError 或读到半成品；先过滤 ~$ 前缀，再按文件名日期匹配优先
    report = sorted(report, key=lambda f: (date_str not in os.path.basename(f), os.path.basename(f)))
    if not report:
        return {'error': '无监理日报'}
    doc = Document(report[0])
    t = doc.tables[0]

    # ===== A级：气象（R1 日期/星期，R3 上午/下午/温度/湿度/风向/风力，按当天源文件原样提取） =====
    def _cell_val(ri, ci):
        try:
            return t.rows[ri].cells[ci].text.strip()
        except Exception:
            return ''
    weather = {
        'date_display': _cell_val(1, 3),   # 日期显示值（原样，含空格差异如"2026 年 8 月 12 日"）
        'weekday':      _cell_val(1, 6),   # 星期（"星期 三"/"星期日"随源文件）
        'am':           _cell_val(3, 0),   # 上午天气
        'pm':           _cell_val(3, 1),   # 下午天气
        'temp':         _cell_val(3, 3),   # 最高/最低
        'humidity':     _cell_val(3, 4),   # 湿度
        'wind_dir':     _cell_val(3, 5),   # 风向
        'wind_level':   _cell_val(3, 6),   # 风力
    }

    # ===== A级：人数 =====
    r4 = get_cell_text(t, 4)
    head_parts = {0: [], 1: [], 2: []}
    pats = [
        (0, r'3#\s*教学楼\s*(\d+)\s*人', '3# 教学楼 %s 人'),
        (0, r'5#\s*综合楼\s*(\d+)\s*人', '5# 综合楼 %s 人'),
        (1, r'6#、9#\s*楼地下室\s*(\d+)\s*人', '6#、9# 楼地下室 %s 人'),
        (1, r'8-1#、8-2#\s*宿舍楼\s*(\d+)\s*人', '8-1#、8-2# 宿舍楼 %s 人'),
        (2, r'8-3#、8-4#、8-5#\s*宿舍楼\s*(\d+)\s*人', '8-3#、8-4#、8-5# 宿舍楼 %s 人'),
    ]
    for ridx, pat, fmt in pats:
        m = re.search(pat, r4)
        head_parts[ridx].append(fmt % m.group(1) if m else '【待确认：人数】')
    m_out = re.search(r'室外工程\s*(\d+)\s*人', r4)

    # ===== A级：施工进展（R7 按楼栋标签切分） =====
    r7 = get_cell_text(t, 7)
    prog = {0: [], 1: [], 2: []}
    # 2026-09-04 修复：先整体剔除室外/绿化工程段，再做楼栋切分。
    # 原单次切分时，室外段内含"3#楼""8-5#楼"等再切分关键词（如 9/3 室外段
    # "围墙班组完成1#楼西侧围墙…3#楼西侧围墙墙体砌筑、8-5#楼东侧…桩机班组…"），
    # 会沿该关键词把剔除段劈成两块、第二块以楼栋开头泄漏进区域页。
    r7_seg = re.split(r'(?=(?:室外工程|绿化工程))', r7)
    r7_parts = []
    for seg in r7_seg:
        s = seg.strip()
        if not s:
            continue
        if s.startswith(('室外工程', '绿化工程')):
            continue
        # 清洗被剔除段残留的前置序号（"…完成。5、室外工程：…"中的"5、"留在前段末尾）
        s = re.sub(r'[\n\r]\d+、\s*$', '', s).strip()
        r7_parts.append(s)
    r7 = '\n'.join(r7_parts)
    blocks = re.split(
        r'(?=(?:3#?\s*(?:教学楼|楼)|5#?\s*(?:综合楼|楼)|'
        r'6#、9#\s*楼(?:地下室)?|6#\s*及\s*9#\s*楼(?:地下室)?|'
        r'8-1#、8-2#\s*(?:楼|宿舍楼)|8#[-‑]1、8#[-‑]2|'
        r'8-3#、8-4#\s*楼、8-5#楼|8-3#、8-4#、8-5#\s*(?:楼|宿舍楼)|8#[-‑]3、8#[-‑]4、8#[-‑]5|'
        r'8#\s*宿舍楼))', r7)
    for blk in blocks:
        blk = blk.strip()
        if not blk or '施工进展' in blk or '今日计划' in blk:
            continue
        # 剥离块首/块尾残留序号（源文件"1、3#教学楼：...。2、5#综合楼：..."写法，
        # 序号"2、"会残留在前一块块尾，需清洗避免"3#教学楼：...\n2、"进页）
        blk = re.sub(r'^\d+、\s*', '', blk)
        blk = re.sub(r'[\n\r]\d+、\s*$', '', blk)
        blk = blk.strip()
        # 室外工程/绿化工程块（无论是否含楼栋词）整体剔除，按「不含则不计入」规则
        if blk.startswith(('室外工程', '绿化工程')):
            continue
        # 8#宿舍楼块（2026-08-26 起源文件写法：块头"8#宿舍楼："+8-1~8-5 平铺，
        # 不再分"8-3#、8-4#、8-5#宿舍楼"独立块）→ 块内按 8-1/8-2(页二)、8-3/8-4/8-5(页三) 细分归属
        if '8#宿舍楼' in blk or '8# 宿舍楼' in blk:
            subs = re.split(r'(?=(?:8[‑\-][1-5])(?:#|楼)?)', blk)
            for sb in subs:
                sb = sb.strip(' ：:；;。')
                if not sb or '8#宿舍楼' == sb or len(sb) < 5:
                    continue
                r = which_region(sb)
                if r == 1:
                    prog[1].append(sb)
                elif r == 2:
                    prog[2].append(sb)
                # 无楼栋细分子句（块头说明等）→ 丢弃，不臆造
            continue
        r = which_region(blk)
        if r is not None and r >= 0:
            prog[r].append(blk)

    # ===== A级：今日进度（R13） =====
    r13 = get_cell_text(t, 13)
    prog_today = {0: [], 1: [], 2: []}
    for line in r13.split('\n'):
        line = line.strip()
        if not line or '今日进度' in line or re.match(r'^[四4]、?\s*今日', line):
            continue
        stripped = re.sub(r'^\d+、', '', line).strip()
        if not stripped:
            continue
        # 8#宿舍楼泛称（源文件不细分宿舍楼栋）优先处理：避免 "8-2#" 等具体楼栋子串
        # 命中 which_region 导致单归页二、页三缺失（2026-08-31 进度缺失 bug）
        if '8#宿舍楼' in stripped or '8# 宿舍楼' in stripped or '8#宿舍' in stripped:
            # 2026-09-04 修复：源文件写法有"按施工计划完成"（9/2）与"按计划完成"（8 月）两种，
            # '按计划' in '按施工计划完成' 不成立（"按施工计划"无连续"按计划"子串）导致直述分支漏判
            if ('按计划' in stripped or '按施工计划' in stripped) and '完成' in stripped and '未' not in stripped:
                # 区域直述规则（8/16 定版）：纯按计划完成类 → 各区域直述，去掉「8#宿舍楼：」前缀
                prog_today[1].append('8-1、8-2按计划进度完成。')
                prog_today[2].append('8-3、8-4、8-5按计划进度完成。')
            elif '其余按施工计划完成' in stripped:
                # 部分未完成（如"8-2#屋面防水因雨未施工，其余按施工计划完成"）：页二保留原文，
                # 页三按其完成直述（"其余"涵盖 8-3/8-4/8-5）
                prog_today[1].append(stripped)
                prog_today[2].append('8-3、8-4、8-5按施工计划完成。')
            else:
                prog_today[1].append(stripped)
                prog_today[2].append(stripped)
            continue
        r = which_region(stripped)
        if r is not None and r >= 0:
            prog_today[r].append(stripped)
        elif r == -1:
            pass
        else:
            # 全局说明行（台风/全场/各区域 等）→ 归页一，不带待确认
            if any(k in stripped for k in ['全场', '各区域', '台风', '全部暂停', '整体']):
                prog_today[0].append(stripped)
            else:
                prog_today[0].append(stripped + '【待确认：归属楼栋未识别】')

    # ===== B级：验收/材料（R9） =====
    r9 = get_cell_text(t, 9)
    # 材料段 = "材料进场"之后；验收段 = 之前
    acc_section = r9.split('材料进场', 1)[0] if '材料进场' in r9 else r9
    mat_section = r9.split('材料进场', 1)[1] if '材料进场' in r9 else ''
    acc = {0: [], 1: [], 2: []}
    mat = {0: [], 1: [], 2: []}

    for sent in split_sentences(acc_section):
        # 排除全域叙述（早班会/巡视/巡查/安全交底/考察/商讨等），只保留明确验收工序
        # 注意：不包含「抽检」——"3#楼ALC板安装质量抽检""抽检墙体垂直度"是验收工序，须保留；
        # 但含「巡视」（现场巡视/全数巡视等全域巡检变体）须过滤
        # 2026-09-04 补 '质量巡检/现场督促/整改成效'：巡视段内"发现质量问题N项：…三是X#楼…未植筋封模，
        # 均已现场督促施工负责人整改，监理跟踪复查整改成效"类问题分句按分号切出后逃过「巡视」过滤，
        # 又因含「复查」被误收为验收（9/2 误入实例）；真验收句（"整改完成，报验合格"）不受影响
        if any(k in sent for k in ['早班会', '班前', '安全交底', '巡视', '巡查', '考察', '商讨', '质量巡检', '现场督促', '整改成效']):
            continue
        if not any(k in sent for k in ACC_KW):
            continue
        r = which_region(sent)
        if r is not None and r >= 0:
            acc[r].append(sent)
        elif r == -1:
            pass  # 室外剔除
        else:
            # 无楼栋关键词的验收：仅「地下室/宿舍/搅拌桩/桩基」类兜底归 8-1/8-2 页二（用户 8/22 确认），
            # 其余无楼栋分句跳过不标（避免验收条目的后续分句被误收为独立待确认项）
            if '地下室' in sent or '宿舍' in sent or '搅拌桩' in sent or '桩基' in sent:
                acc[1].append(sent)
    # 材料条目：定位"入场验收"或"本次由"（8/20 等日第二条材料无"入场验收"字样），向前回溯到最近的句号/换行/行首作为条目起点（保留物料名）
    mat_items = []
    if mat_section:
        starts = []
        for m in re.finditer(r'入场验收|本次由', mat_section):
            pos = m.start()
            prev = max(mat_section.rfind('。', 0, pos), mat_section.rfind('\n', 0, pos),
                       mat_section.rfind('；', 0, pos))
            starts.append(prev + 1)
        starts.append(len(mat_section))
        for k in range(len(starts) - 1):
            p = mat_section[starts[k]:starts[k + 1]].strip().lstrip('·◆ ')
            # 条目截断：① 先按章节边界截断（吞入「三、安全巡查」等后续段落时）；
            # ② 再截断到第一个句号（保留句号）；无句号则以「同意进场投入使用」为尾
            for cut_kw in ['\n三、', '\n安全巡查', '\n现场巡视', '\n存在问题', '\n四、', '\n整改']:
                if cut_kw in p:
                    p = p.split(cut_kw, 1)[0]
                    break
            # 2026-09-04 修复：源文件写法"验收描述句。本批次…用于5#楼/用于室外雨水管道…，供货单位为…"
            # （9/3 起出现）——用途/供货信息在首句号之后，若一律截断到第一个句号会丢失楼栋归属，
            # 全部材料误落页一（含室外材料、8-3# 材料）。故当尾段以用途/批次/供货表述开头时回收至尾段句号。
            if '。' in p:
                head, tail = p.split('。', 1)
                head += '。'
                if re.match(r'^\s*(?:本批|本批次|用于|拟用于|均用于|供货单位|主要|其中|规格)', tail):
                    p = head + (tail.split('。', 1)[0] if '。' in tail else tail.strip()) + '。'
                else:
                    p = head
            elif '同意进场投入使用' in p:
                p = p.split('同意进场投入使用', 1)[0] + '同意进场投入使用。'
            if len(p) >= 8:
                mat_items.append(p)
    for sent in mat_items:
        # 材料拟用于围墙/室外类 → 剔除（如 8/14 DMM10「拟用于围墙施工」、8/16 水泥管「主要用于室外工程」）
        if '围墙' in sent and ('拟用于' in sent or '用于' in sent):
            continue
        rs = which_regions_multi(sent)
        # 「8#」宿舍泛称（如桥架「拟用于 3#、5#、8# 楼施工」）→ 页二+页三均列（用户 8/22 确认）
        if '8#' in sent and ('宿舍' in sent or '楼' in sent or '施工' in sent):
            rs |= {1, 2}
        if not rs and any(k in sent for k in OUTDOOR_KW):
            continue  # 无楼栋归属且含室外词 → 剔除
        if rs:
            for r in sorted(rs):
                mat[r].append(sent)
        else:
            # 材料无明确楼栋归属：不硬塞（2026-09-02 起不再追加【用途未注明，待补】标记，用户要求全部去除）
            mat[0].append(sent)

    # ===== C级：安全（R11 安全句，仅监理日报——用户 2026-08-24 确认：所有信息只从监理日志提取） =====
    # 监理日报 R11 安全描述为全域汇总（如"安全隐患方面：…累计排查安全隐患13项，完成闭环整改5项，剩余8项未整改到位…"），
    # 无楼栋细分 → 三页均放同一安全汇总；R11 无安全句 → 空兜底标准句
    r11 = get_cell_text(t, 11)
    safety = {0: [], 1: [], 2: []}
    for sent in split_r11(r11):
        if not ('安全' in sent or '隐患' in sent):
            continue
        if '质量' in sent:
            continue  # 排除质量句（质量单独提取）
        if '详见' in sent:
            continue  # 过滤"详见今日安全巡查隐患清单"引导句
        for r in range(3):
            safety[r].append(sent)

    # ===== C级：质量（R11，r11 已在安全段定义；质量句按楼栋拆分子句归属对应区域页） =====
    quality = {0: [], 1: [], 2: []}
    last_r = None  # 最近一个有楼栋归属的质量子句所在区域（供无楼栋续句跟随合并）
    in_qseg = False  # 是否处于质量叙述段内（"质量方面"起至下一个"X方面"止）
    Q_KW = ('质量', '不合格', '缺陷', '渗水', '漏设')
    for sent in split_r11(r11):
        # 段边界：含"方面"句切换语境（"质量方面…"段开始；"安全方面…"等其余方面段退出）
        if '方面' in sent:
            in_qseg = '质量' in sent
        kw_hit = any(k in sent for k in Q_KW)
        if not kw_hit and not in_qseg:
            continue  # 质量段外且无关（安全句等）
        # 质量句内按楼栋拆分子句（如"8-1 宿舍楼…问题，5# 综合楼…缺失"→ 8-1 归页二、5# 归页一）
        for sub in split_quality_by_building(sent):
            r = which_region(sub)
            if r is not None and r >= 0:
                quality[r].append(sub)
                last_r = r
            elif r == -1:
                pass
            else:
                # 无楼栋子句：若为紧前已归属质量问题的描述延续（以 部分/同时/且/该/上述 等
                # 延续词开头，或处于质量段内的无关键词续句——如 9/3 质量长句被句号切碎后的
                # "部分钢筋间距偏差…"中段不含任何 Q_KW 但属同一问题描述），并入该区域上一条；
                # 否则维持页一+待确认兜底
                if last_r is not None and (in_qseg or sub.startswith(('部分', '同时', '且', '此外', '该', '此', '上述', '其中', '整体', '经复'))):
                    quality[last_r][-1] += '。' + sub
                else:
                    quality[0].append(sub + '【待确认：质量归属楼栋未识别】')

    # ===== 组装 =====
    # 清洗：剥离条目行首序号前缀（源文件 R9/R11 可能自带 "2、" "3." "4．" 编号，
    # 对齐 8/16 人工核对干净版——由生成器统一重编号）
    def _strip_num_prefix(text):
        t = text.strip()
        m = re.match(r'^\d+[、.．]\s*', t)
        return t[m.end():] if m else t

    labels = ['3#楼、5#楼', '6#、9#楼、8-1#楼（女生宿舍）、8-2#楼（女生宿舍）', '8-3#楼（男生宿舍）、8-4#楼（男生宿舍）、8-5#楼（男生宿舍）']
    regions = []
    for i in range(3):
        h = '、'.join(head_parts[i])
        head_str = '各区域人数统计：' + h
        # 室外工程按「不含则不计入」剔除，人数不进区域页（对齐 8/16 人工核对惯例）
        head_str += '。'
        regions.append({
            'page': '页%d' % (i + 1),
            'label': labels[i],
            'head': head_str,
            'prog': '\n'.join(prog[i]) if prog[i] else '【待确认：施工进展未提取到】',
            'prog_today': '\n'.join(prog_today[i]) if prog_today[i] else '【待确认：进度未提取到】',
            'acc': [_strip_num_prefix(a) for a in acc[i]] if acc[i] else ['今日未进行验收'],
            'mat': [_strip_num_prefix(m) for m in mat[i]] if mat[i] else ['今日无材料进场'],
            'safety': '\n'.join(_strip_num_prefix(s) for s in safety[i]) if safety[i] else '遗留安全隐患已销项，强化现场施工安全管控，落实全员安全履职，常态化开展隐患排查，确保施工全过程安全可控。',
            'quality': '\n'.join(_strip_num_prefix(q) for q in quality[i]) if quality[i] else '今日本区域未排查出质量隐患及质量问题。',
        })
    return {'date': date_str, 'month_dir': month_dir, 'weather': weather, 'regions': regions}


def main():
    import sys
    days = [
        ('8月16日', '20260816'),
    ]
    if len(sys.argv) > 1:
        days = [(sys.argv[1], sys.argv[2])]
    out_dir = os.path.join(os.environ.get('JL_WORK', r'D:\WorkBuddy-space\2026-08-19-17-05-54'), 'daily_json')
    os.makedirs(out_dir, exist_ok=True)
    for md, ds in days:
        r = extract_day(md, ds)
        out = os.path.join(out_dir, 'daily_%s.json' % ds)
        with open(out, 'w', encoding='utf-8') as f:
            json.dump(r, f, ensure_ascii=False, indent=2)
        print('提取 ->', out)
        for reg in r['regions']:
            print('--- %s %s ---' % (reg['page'], reg['label'][:15]))
            print(' head:', reg['head'][:60])
            print(' prog_today:', reg['prog_today'][:60])
            print(' acc(%d):' % len(reg['acc']), reg['acc'][0][:40] if reg['acc'] else '')
            print(' mat(%d):' % len(reg['mat']), reg['mat'][0][:40] if reg['mat'] else '')
            print(' safety:', reg['safety'][:60])
            print(' quality:', reg['quality'][:60])


if __name__ == '__main__':
    main()
