# -*- coding: utf-8 -*-
"""复查监理日报 v7 扩展版：加粗规则/编号连续/附件表结构/文件名引用/残留/数量核验。
用法：python -P 复查日报.py 当日目录
对象：当日目录/最新生成的 监理日报*.docx
"""
import sys, os, glob, re, json
from docx import Document
from docx.oxml.ns import qn

GOLD_DIR = r"D:\项目\黄石二中\监理日志\黄金基底"
GOLD_SIG = os.path.join(GOLD_DIR, "format_signature.json")

SECTION_ROW = {
    "人员机械": (4, 5),
    "施工进展情况今日计划": (7,),
    "监理工作情况": (9,),
    "存在问题及处理": (11, 12),
    "今日进度完成情况": (13,),
    "明日计划分析": (15,),
}

def parse_input(path):
    sec_counts = {}
    pics = []
    cur = None
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.rstrip("\n")
            m = re.match(r"^#{2,3}\s+(.+)$", line)
            if m:
                cur = m.group(1).strip()
                sec_counts[cur] = 0
                continue
            if line.startswith(">") or line.strip() == "":
                continue
            pm = re.search(r"\{\{图:([^}]+)\}\}", line)
            if pm:
                pics.extend(re.findall(r"[^，,、\s]+", pm.group(1)))
                sec_counts[cur] = sec_counts.get(cur, 0) + 1
                continue
            if line.startswith("-"):
                sec_counts[cur] = sec_counts.get(cur, 0) + 1
    return sec_counts, pics

def cell_paras(cell):
    return [p.text.strip() for p in cell.paragraphs if p.text.strip()]

def count_pics(doc):
    return sum(len(p._p.findall('.//' + qn('a:blip')))
               for t in doc.tables for row in t.rows for c in row.cells for p in c.paragraphs)

# ---- 黄金基底格式比对（v2 新增） ----
LABELS = {
    6: "一、施工进展情况（今日计划）：", 8: "二、监理工作情况",
    10: "三、存在问题及处理情况：", 14: "五、施工单位明日施工计划是否满足工期要求",
    # v2（2026-09-04）：R16 增"记录人："栏（48 空格分隔），标题 R0"监理日报"→"监理日志"
    16: "六、总监理工程师签阅意见：" + " " * 48 + "记录人：",
}
FILL_CELLS = [(1, 3), (1, 6), (3, 0), (4, 0), (5, 0), (7, 0), (9, 0), (11, 0), (12, 0), (13, 0), (15, 0)]

def _a(el, attr):
    return el.get(qn('w:' + attr)) if el is not None else None

def run_fmt_of(run_xml):
    rpr = run_xml.find(qn('w:rPr'))
    if rpr is None:
        return None
    rf = rpr.find(qn('w:rFonts'))
    return {
        "ascii": _a(rf, 'ascii') if rf is not None else None,
        "eastAsia": _a(rf, 'eastAsia') if rf is not None else None,
        "sz": _a(rpr.find(qn('w:sz')), 'val'),
        "szCs": _a(rpr.find(qn('w:szCs')), 'val'),
    }

def tc_at(row_sig, row_xml, ci):
    """按逻辑列索引 ci 定位对应 tc（考虑 gridSpan 合并），返回 (c_sig, tc_xml)"""
    col = 0
    for c_sig, tc in zip(row_sig, row_xml.findall(qn('w:tc'))):
        span = c_sig["gridSpan"]
        if col <= ci < col + span:
            return c_sig, tc
        col += span
    return None, None

def verify_gold(doc):
    """与黄金基底签名逐项比对，返回 issues 列表（空=一致）"""
    with open(GOLD_SIG, "r", encoding="utf-8") as f:
        sig = json.load(f)
    issues = []
    # 1 行列数（表0 严格；表1 附件表行数=ceil(图片数/2) 动态生成，仅校验列数）
    for tb_sig, tb in zip(sig["tables"], doc.tables):
        if tb_sig["index"] == 0:
            if (len(tb.rows), len(tb.columns)) != (tb_sig["rows"], tb_sig["cols"]):
                issues.append(f"表{tb_sig['index']} {len(tb.rows)}x{len(tb.columns)} ≠ 黄金版 {tb_sig['rows']}x{tb_sig['cols']}")
        else:
            if len(tb.columns) != tb_sig["cols"]:
                issues.append(f"表{tb_sig['index']} 列数 {len(tb.columns)} ≠ 黄金版 {tb_sig['cols']}")
    t0, t0_sig = doc.tables[0], sig["tables"][0]
    # 2 合并跨度
    for ri, (row_sig, row) in enumerate(zip(t0_sig["rows_cells"], t0.rows)):
        for ci, (c_sig, tc) in enumerate(zip(row_sig, row._tr.findall(qn('w:tc')))):
            pr = tc.find(qn('w:tcPr'))
            gs = pr.find(qn('w:gridSpan')) if pr is not None else None
            span = int(gs.get(qn('w:val'))) if gs is not None else 1
            if span != c_sig["gridSpan"]:
                issues.append(f"R{ri}C{ci} 合并跨度 {span} ≠ 黄金版 {c_sig['gridSpan']}")
    # 3 标签行文本
    for ri, exp in LABELS.items():
        got = t0.rows[ri].cells[0].text.strip()
        if got != exp:
            issues.append(f"标签行 R{ri} 被改动: {got!r} ≠ {exp!r}")
    # 4 填充格字体属性
    for (ri, ci) in FILL_CELLS:
        c_sig, tc = tc_at(t0_sig["rows_cells"][ri], t0.rows[ri]._tr, ci)
        if tc is None:
            continue
        ps = tc.findall(qn('w:p'))
        runs = ps[0].findall(qn('w:r')) if ps else []
        if not runs:
            issues.append(f"R{ri}C{ci} 无 run（格式属性丢失）")
            continue
        exp = (c_sig or {}).get("run_fmt")
        if not exp:
            continue
        exp_cmp = {k: exp.get(k) for k in ("ascii", "eastAsia", "sz", "szCs")}
        got = run_fmt_of(runs[0])
        if got != exp_cmp:
            issues.append(f"R{ri}C{ci} 字体不符: {got} ≠ 黄金版 {exp_cmp}")
    # 5 页面设置
    sec, ps = doc.sections[0], sig.get("page", {})
    for k, got in (("page_width", sec.page_width), ("page_height", sec.page_height),
                   ("left_margin", sec.left_margin), ("top_margin", sec.top_margin)):
        if ps.get(k) is not None and got != ps[k]:
            issues.append(f"页面 {k} {got} ≠ 黄金版 {ps[k]}")
    return issues

def style_report(t):
    """6.5 整体排版风格检查：子标题/进度句式/验收结论/句号/空格/天气/人数。"""
    st = []
    SUB_TITLES = {
        7: "施工进展情况（今日计划）",
        9: "现场巡视与验收",
        11: "存在问题",
        12: "整改情况：",
        13: "四、今日进度完成情况",
    }
    # 6.5.1 子标题完整性：R7/R9/R11/R12/R13 首段必须为对应子标题
    for ri, exp_sub in SUB_TITLES.items():
        paras = t.rows[ri].cells[0].paragraphs
        first = paras[0].text.strip() if paras else ""
        if first != exp_sub:
            st.append(f"R{ri} 首段子标题缺失/不符: {first!r} ≠ {exp_sub!r}")
    # 6.5.2 R13 进度句式（用户规则 2026-08-29：完成=按施工计划完成；未完成=提取工序+其余按施工计划完成）
    r13_paras = [p.text.strip() for p in t.rows[13].cells[0].paragraphs if p.text.strip()]
    for line in r13_paras[1:]:
        if not re.match(r"^\d+、", line):
            continue
        if "按施工计划完成" not in line:
            st.append(f"R13 {line[:22]}... 缺'按施工计划完成'表述")
        body = re.sub(r"^\d+、.+?[：:]", "", line)
        if "未完成" not in body and re.search(r"\d+(\.\d+)?%", body):
            st.append(f"R13 {line[:22]}... 全完成条目不应展开百分比明细")
    # 6.5.3 验收/检测/材料条目结论句式（R9，双段式铁律）
    r9_paras = [p.text.strip() for p in t.rows[9].cells[0].paragraphs if p.text.strip()]
    section = None
    accept_terms = ("验收合格", "检测结果合格", "验收通过", "同意进入下道工序",
                    "结果合格", "构件固定牢靠", "确认无误", "符合设计及规范要求")
    material_terms = ("验收结论合格", "准予进场投入使用", "同意进场投入使用", "验收合格")
    for line in r9_paras:
        if line == "现场巡视与验收":
            section = "accept"
            continue
        if line == "二、材料进场":
            section = "material"
            continue
        if line == "三、安全巡查":
            section = "safe"
            continue
        if not re.match(r"^\d+、", line):
            continue
        # 结论检查仅针对标题含"验收/检测/试验/拉拔/闭水/蓄水"等验收检测类条目；
        # 工作配合类（安全生产教育培训/监理例会/迎接检查/审查报审方案等）按"只述工作不提结果"风格，不要求结论句式（2026-09-02 修正误报）
        acc_head = ""
        _m = re.match(r"^\d+、(.+?)[:：]", line)
        if _m:
            acc_head = _m.group(1)
        is_check_item = bool(re.search(r"(验收|检测|试验|拉拔|闭水|蓄水|回弹)", acc_head))
        if section == "accept" and not line.startswith("1、现场巡视") and is_check_item and not any(k in line for k in accept_terms):
            st.append(f"R9 验收/检测条目缺结论: {line[:24]}...")
        elif section == "material" and not any(k in line for k in material_terms):
            st.append(f"R9 材料条目缺结论: {line[:24]}...")
    # 6.5.4 正文编号条目句末句号
    for ri in (7, 9, 11, 12, 13):
        for pp in t.rows[ri].cells[0].paragraphs:
            txt = pp.text.strip()
            if not txt or txt in SUB_TITLES.values() or txt.startswith(("一、", "二、", "三、", "四、", "五、", "六、")):
                continue
            if re.match(r"^\d+、", txt) and not txt.endswith(("。", "；")):
                st.append(f"R{ri} 编号条目句末缺句号: {txt[-22:]}")
    # 6.5.5 无多余 ASCII 空格（规则8：不用空格分隔，工序间分号/并列顿号）
    all_body = "\n".join(p.text for ri in (7, 9, 13) for p in t.rows[ri].cells[0].paragraphs)
    if re.search(r"[\u4e00-\u9fff] [\u4e00-\u9fff]", all_body):
        st.append("正文存在中文字符间 ASCII 空格（规则8）")
    # 6.5.6 天气格式（上午：/下午：前缀）
    if not t.rows[3].cells[0].text.strip().startswith("上午："):
        st.append(f"R3 上午天气缺'上午：'前缀: {t.rows[3].cells[0].text.strip()!r}")
    if not t.rows[3].cells[1].text.strip().startswith("下午："):
        st.append(f"R3 下午天气缺'下午：'前缀: {t.rows[3].cells[1].text.strip()!r}")
    # 6.5.7 人数汇总格式（限定区域施工总人数N人）
    if "限定区域施工总人数" not in t.rows[4].cells[0].text:
        st.append("R4 人数缺'限定区域施工总人数N人'汇总表述")
    return st

def numbering_report(t):
    """7 编号连续检查：子标题重置；无编号条目跳过。返回报告行。"""
    rep = ["【编号】"]
    for ri, label in [(7, "施工进展"), (9, "监理工作")]:
        paras = cell_paras(t.rows[ri].cells[0])
        nums = []
        expected = 1
        ok = True
        for txt in paras[1:]:
            # v9（2026-10-14）：R9 小节标题也是编号重置点
            # ——「材料进场」独立从 1 起编（生成规则 #7），「安全巡查」无编号。
            if txt.startswith(("一、", "二、", "三、", "四、", "五、", "六、")) or \
               txt in ("现场巡视与验收", "材料进场", "安全巡查"):
                expected = 1
                continue
            m = re.match(r"^(\d+)、", txt)
            if m:
                n = int(m.group(1))
                if n != expected:
                    ok = False
                nums.append(n)
                expected = n + 1
        rep.append(f"  {label} 编号 {'连续 ✓' if ok else '异常: ' + str(nums)}")
    return rep

REGION_RANK = {"3#教学楼": 1, "5#综合楼": 2, "6#及9#楼地下室": 3,
               "8#宿舍楼": 4, "室外工程": 5}
REGION_TAIL = ("材料及试块取样送检", "检查及会议配合", "其他",
               "11#配电房",           # C-01 合法楼栋枚举（9/12 实例）
               "室外及其他区域")      # 旧别名，建议统一为「室外工程」


def region_report(t, in_n=0):
    """11 R9 区域聚合体例检查（SKILL.md 规则 #7.1，2026-10-27）。
    判据：①段头「N、区域名：」全角冒号 ②N 从 1 连续 ③楼栋段序 3#→5#→6#及9#→8#→室外
         ④段内 (n) 从 1 连续 ⑤段内条目合计 >= input 行数（覆盖率）⑥「其他」为末段。
    返回 (报告行列表, 失败项列表)。
    """
    rep = ["【区域聚合】R9 现场巡视与验收（规则 #7.1）"]
    fail = []
    txts = cell_paras(t.rows[9].cells[0])
    try:
        i0 = next(i for i, x in enumerate(txts) if x.strip() == "现场巡视与验收")
    except StopIteration:
        rep.append("  ○ 未找到「现场巡视与验收」子标题，跳过")
        return rep, []
    seg = []
    for x in txts[i0 + 1:]:
        s = x.strip()
        if s.startswith("二、") or s == "材料进场":
            break
        if s:
            seg.append(s)
    if not seg:
        rep.append("  ○ 该小节为空，跳过")
        return rep, []

    heads, total_items = [], 0
    for s in seg:
        m = re.match(r"^(\d+)、([^：:]{2,16})([：:])", s)
        if not m:
            fail.append(f"段头不合规（应「N、区域名：」）: {s[:24]}")
            continue
        num, name, colon = int(m.group(1)), m.group(2), m.group(3)
        heads.append((num, name))
        if colon != "：":
            fail.append(f"段头冒号非全角: {name}")
        subs = [int(x) for x in re.findall(r"[（(](\d+)[)）]", s)]
        if not subs:
            fail.append(f"缺子序号 (1): {name}")
        elif subs != list(range(1, len(subs) + 1)):
            fail.append(f"段内 (n) 未从 1 连续: {name} → {subs}")
        total_items += len(subs)

    nums = [h[0] for h in heads]
    if nums != list(range(1, len(nums) + 1)):
        fail.append(f"段号不连续: {nums}")

    ranks = []
    for num, name in heads:
        if name in REGION_RANK:
            ranks.append((REGION_RANK[name], name))
        elif re.match(r"^8-[1-5]#", name) or name.startswith("8-1#、") or name.startswith("8-3#、"):
            fail.append(f"8# 区段名应合并为「8#宿舍楼」，实际: {name}")
        elif name not in REGION_TAIL:
            fail.append(f"段名不在真源枚举: {name}")
    rv = [r[0] for r in ranks]
    if rv != sorted(rv):
        fail.append("楼栋段序错（应 3#→5#→6#及9#→8#→室外）: " + "→".join(r[1] for r in ranks))

    if any(h[1] == "其他" for h in heads) and heads[-1][1] != "其他":
        fail.append("「其他」段应为末段")

    # 覆盖率不计入硬性：1 行可拆多条目、多行可合并为 1 条（会议类），
    # 无法机器 1:1 对账 → 按复盘 #53② 降为提示，由 Agent/人工逐行复核。
    cov_note = ""
    if in_n and total_items < in_n:
        cov_note = (f"  ○ 段内 (n) 合计 {total_items} < 输入 {in_n} 行"
                    "（多行合并/单行拆分均属正常，须人工复核覆盖率）")

    rep.append(f"  段数 {len(heads)}｜段内 (n) 合计 {total_items}｜输入 {in_n} 行")
    rep.append("  " + " / ".join(f"{n}、{nm}" for n, nm in heads))
    if fail:
        rep.append(f"  ✗ 共 {len(fail)} 项：")
        for x in fail[:10]:
            rep.append("   - " + x)
    else:
        rep.append("  段头/段序/子序号 全部合规 ✓")
    if cov_note:
        rep.append(cov_note)
    return rep, fail


def filename_report(t):
    """8 文件名引用检查：对外不暴露内部名。返回报告行。"""
    r12 = t.rows[12].cells[0].text
    if "_V" in r12 or ".docx" in r12.replace("《安全隐患巡查整改销项清单08.25》", ""):
        return ["【文件名】⚠️ 存在内部文件名泄漏(_V/.docx)"]
    return ["【文件名】引用规范 ✓"]


STOPWORDS = {"存在", "问题", "不符合", "要求", "规范", "上述", "监理", "施工", "单位", "现场",
             "整改", "到位", "复查", "合格", "方可", "下道", "工序", "已经", "已要求", "已现场",
             "设计", "图纸", "检测", "过后", "进行", "完成", "发现", "指出", "楼", "宿舍"}

# v8（2026-09-22）：套话正则拦截。判据只看命中数≥2 时，两日 R11 质量段共用的固定套话
# （「质量方面」「今日现场质量巡查发现1项」「按规范要求」「经现场核查」等）会各算 1 命中，
# 使「昨日问题今日完全未提及」被误判为「已延续闭环」。实测 9/22：内容实体词 4 个全部未命中，
# 却靠 4 个套话凑够 hits≥2 → 假 ✓。故套话一律剔除，再判命中。
BOILER_PATTERNS = [
    r"质量方面", r"安全方面",
    r"今日现场质量巡查发现\d*项", r"今日.*巡查发现\d*项",
    r"按规范要求", r"经现场核查", r"现场核查",
    r"不符合上述要求", r"符合上述要求", r"上述要求",
    r"已要求施工单位", r"报监理复查确认",
]


def _is_boiler(tok):
    """token 是否为纯套话（整词被某一套话模式覆盖）。"""
    return any(re.fullmatch(p, tok) for p in BOILER_PATTERNS)


def _prev_log_path(t, day_dir):
    """由报表日期推昨日日报路径（跨月回退上月目录）。"""
    m = re.search(r"(\d{4})年(\d{1,2})月(\d{1,2})日", t.rows[1].cells[3].text)
    if not m:
        return None, None
    y, mo, d = map(int, m.groups())
    import datetime
    yd = datetime.date(y, mo, d) - datetime.timedelta(days=1)
    # day_dir = …/2026年9月/9月7日 → 月份根 = 上两级；跨月（如 9月1日→8月31日）自动切目录
    month_root = os.path.dirname(os.path.abspath(day_dir))
    base_dir = os.path.dirname(month_root)
    ydir = os.path.join(base_dir, f"{yd.year}年{yd.month}月", f"{yd.month}月{yd.day}日")
    if not os.path.isdir(ydir):
        return yd, None
    # 兼容两种成品命名（v2 黄金版后正式名渐改用"监理日志"）
    cands = glob.glob(os.path.join(ydir, "*监理日志*.docx")) or \
            glob.glob(os.path.join(ydir, "*监理日报*.docx"))
    if not cands:
        return yd, None
    # 排除空白基底克隆件：取最大体积（成品含图/文本必大于克隆件）
    return yd, max(cands, key=os.path.getsize)


def quality_carryover_report(t, day_dir):
    """10 质量问题闭环延续检查（2026-09-07 张谦新增，软检查不阻断）：
    读昨日监理日报 R11 存在问题及处理 的"质量方面"逐项，
    检查今日处理情况（R11/R12）是否对其形成闭环/延续描写（关键词命中）。"""
    rep = ["【质量闭环】"]
    yd, prev_path = _prev_log_path(t, day_dir)
    if yd is None:
        rep.append("  跳过（报表日期解析失败）")
        return rep
    if not prev_path:
        rep.append(f"  跳过（未找到 {yd.month}月{yd.day}日 监理日报）")
        return rep
    try:
        prev = Document(prev_path)
        prev_r11 = prev.tables[0].rows[11].cells[0].text
    except Exception as e:
        rep.append(f"  跳过（昨日日报解析失败: {type(e).__name__}）")
        return rep
    i = prev_r11.find("质量方面")
    if i < 0 or "未提出新增质量问题" in prev_r11[i:i+60]:
        rep.append(f"  昨日({yd.month}月{yd.day}日)无质量问题待延续 ✓")
        return rep
    seg = prev_r11[i:]
    items = re.split(r"[（(]\d[)）]", seg)[1:] or [seg]
    today = "\n".join(c.text for r in t.rows for c in r.cells)
    rep.append(f"  昨日质量问题 {len(items)} 项，逐项核对今日处理情况：")
    for n, item in enumerate(items, 1):
        fact = item.split("。")[0].strip()
        if not fact:
            continue
        toks = [w for w in re.findall(r"[0-9A-Za-z#\-\u4e00-\u9fa5]{2,}", fact)
                if w not in STOPWORDS and len(w) >= 2 and not _is_boiler(w)]
        toks.sort(key=len, reverse=True)
        hits = sum(1 for w in toks[:6] if w in today)
        brief = fact[:34] + ("…" if len(fact) > 34 else "")
        if not toks:
            rep.append(f"  ({n}) ⚠ 无法比对（该段无实体词）：{brief}")
        elif hits >= 2:
            rep.append(f"  ({n}) 已延续闭环 ✓ {brief}")
        else:
            rep.append(f"  ({n}) ✗ 未检出延续表述（启发式检查，须人工核对昨日 R11 质量段）：{brief}")
    return rep

def main(day_dir):
    input_path = os.path.join(day_dir, "input.md")
    if not os.path.isfile(input_path):
        print(f"[前置缺失] 当日目录无 input.md：{input_path}")
        print("           复查依赖 input.md 做条目/图片对账；该目录可能为节假日简化流程或尚未初始化。")
        print("           退出码 2 = 前置缺失（区别于 1 = 硬性项未过）。")
        return 2
    sec_counts, in_pics = parse_input(input_path)
    # v8（2026-09-20）：排除 Office/WPS 锁文件（~$ 前缀）与临时文件，避免被当成最新日报。
    cands = sorted(
        [p for p in glob.glob(os.path.join(day_dir, "*监理日报*.docx"))
         if not os.path.basename(p).startswith("~$")],
        key=os.path.getmtime)
    if not cands:
        print("未找到监理日报 docx")
        return 2
    doc_path = cands[-1]
    doc = Document(doc_path)
    t = doc.tables[0]
    rep = []
    rep.append("=" * 46)
    rep.append(f"监理日报复查报告  {os.path.basename(doc_path)}")
    rep.append("=" * 46)

    # 1 输入
    rep.append(f"【输入】节条目：{ {k: v for k, v in sec_counts.items() if v} }")
    rep.append(f"【输入】图片占位：{len(in_pics)}")

    # 2 数量
    rep.append("【数量】")
    merged = {}
    for sec, v in sec_counts.items():
        if sec in ("现场巡视与验收", "材料进场", "安全巡查"):
            merged["监理工作情况"] = merged.get("监理工作情况", 0) + v
        elif sec in ("安全隐患", "质量问题", "整改要求"):
            merged["存在问题及处理"] = merged.get("存在问题及处理", 0) + v
        elif sec == "施工情况简述":
            continue
        else:
            merged[sec] = v
    count_fail = []
    for sec, rows in SECTION_ROW.items():
        in_n = merged.get(sec, 0)
        if in_n == 0:
            continue
        out_n = sum(len(cell_paras(t.rows[ri].cells[0])) for ri in rows)
        # v11（2026-10-27）：R9 改「区域行 +(n) 条目」叙述排版后，同一区域多条验收
        # 合并进 1 段，段数天然 < input 条数（10/27 实证 25 条 → 20 段）。
        # 判据改为「(n) 条目数 + 材料条目行数」，与原段数取大。
        if sec == "监理工作情况":
            r9txt = "".join(t.rows[ri].cells[0].text for ri in rows)
            n_paren = len(re.findall(r"[（(]\d+[)）]", r9txt))
            n_mat = len(re.findall(r"^\d+、.{2,20}?入场验收：", r9txt, re.M))
            out_n = max(out_n, n_paren + n_mat)
        ok = out_n >= in_n
        if not ok:
            count_fail.append(sec)
        rep.append(f"  {sec}: 输入{in_n}条 → 输出{out_n}段 {'✓' if ok else '✗'}")

    # 3 图片
    real = count_pics(doc)
    pic_ok = False
    if in_pics:
        pic_ok = real == len(in_pics)
        rep.append(f"【图片】占位{len(in_pics)} → 实插{real} {'✓' if pic_ok else '✗'}")
    else:
        uni = os.path.join(day_dir, ".process", "图片统一")
        dir_pics = [f for f in os.listdir(uni) if f.lower().endswith((".jpg", ".jpeg", ".png"))] if os.path.isdir(uni) else []
        pic_ok = real == len(dir_pics)
        rep.append(f"【图片】占位空，扫描统一目录{len(dir_pics)} → 实插{real} {'✓' if pic_ok else '✗'}")
    # 附件表结构
    attach_fail = []
    if len(doc.tables) > 1:
        t1 = doc.tables[1]
        if real == 0:
            # 2026-09-12 对齐渲染脚本：0 图时 rebuild_attach_table 走 `if n == 0: return 0`
            # 保护，刻意不动基底的模板行，故此处不做行数断言（仅陈述）。
            rep.append(f"【附件表】0 图，基底模板行保留 {len(t1.rows)} 行（渲染脚本 n==0 保护，行数不校验）○")
        else:
            expect_rows = (real + 1) // 2
            ok = len(t1.rows) == expect_rows
            if not ok:
                attach_fail.append(f"附件表行数 {len(t1.rows)}≠应{expect_rows}")
            rep.append(f"【附件表】行数 {len(t1.rows)}（应 {expect_rows}）{'✓' if ok else '✗'}")
        dirty = 0
        for row in t1.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    if p.text.strip() and not p._p.findall('.//' + qn('a:blip')):
                        dirty += 1
        if dirty:
            attach_fail.append(f"附件表格内非图文本 {dirty} 处")
        rep.append(f"【附件表】格内非图文本 {dirty} 处 {'✓' if dirty == 0 else '✗'}")

    # 4 残留
    # 【2026-10-08 补丁】原判据只查 "{{"（旧模板花括号占位），不查 "【待填】"。
    # 但 SKILL.md 规则 0 铁律（L165）与 v10 唯一断点（L160）均规定：未命中条目
    # 一律标【待填】、用户确认前不出正式件。实测 10/7 正式件正文含 3 处【待填】
    # （R9 供货单位 / R11 质量方面 / R12 质量问题整改），旧脚本报「占位符 无 ✓」→ 漏检。
    # 现同时扫描两种占位形态，并按 XML 级遍历避免合并单元格重复计数。
    all_text = "\n".join(p.text for tbl in doc.tables for row in tbl.rows for c in row.cells for p in c.paragraphs)
    has_ph = "{{" in all_text
    ph_items = []
    for tbl in doc.tables:
        for pnode in tbl._tbl.iter(qn('w:p')):
            txt = "".join(n.text or "" for n in pnode.iter(qn('w:t')))
            if "【待填】" in txt:
                ph_items.append(txt.strip())
    if has_ph or ph_items:
        detail = f"，其中【待填】{len(ph_items)} 处" if ph_items else ""
        rep.append(f"【残留】占位符 有 ✗{detail}")
        for it in ph_items[:8]:
            rep.append("   - " + it[:60])
        if len(ph_items) > 8:
            rep.append(f"   ... 其余 {len(ph_items) - 8} 处省略")
    else:
        rep.append("【残留】占位符 无 ✓")

    # 5 表头
    r1 = t.rows[1]
    rep.append(f"【表头】日期[{r1.cells[3].text.strip()}] 星期[{r1.cells[6].text.strip()}]")

    # 5.5 黄金基底格式比对（v2 新增：格式漂移拦截）
    gold_ok = True
    if os.path.exists(GOLD_SIG):
        g_issues = verify_gold(doc)
        if g_issues:
            gold_ok = False
            rep.append(f"【黄金版比对】✗ 与黄金基底不一致 {len(g_issues)} 处：")
            for gi in g_issues[:12]:
                rep.append("   - " + gi)
            rep.append("   处置：用 init_day.py 从黄金基底重建当日基底后重跑渲染")
        else:
            rep.append("【黄金版比对】行列/合并/标签行/字体/页面设置 与黄金版一致 ✓")
    else:
        rep.append("【黄金版比对】跳过（未找到 format_signature.json）")

    # 6 加粗规则：子标题加粗、正文不加粗
    rep.append("【加粗】")
    bold_fail = []
    for ri, label in [(7, "施工进展"), (9, "监理工作"), (11, "存在问题"), (12, "整改"), (13, "进度")]:
        paras = cell_paras(t.rows[ri].cells[0])
        for pp in t.rows[ri].cells[0].paragraphs:
            txt = pp.text.strip()
            if not txt:
                continue
            bold = any(r.bold for r in pp.runs if r.text.strip())
            # v9（2026-10-14 用户裁定 · 问题1）：R9「二、监理工作情况」格内小节标题
            # 「现场巡视与验收 / 材料进场 / 安全巡查」三者格式必须完全一致（含加粗）。
            is_sub = txt.startswith(("一、", "二、", "三、", "四、", "五、", "六、")) or \
                     txt in ("施工进展情况（今日计划）", "现场巡视与验收", "材料进场", "安全巡查",
                             "存在问题", "整改情况：")
            ok = (bold == is_sub)
            if not ok:
                bold_fail.append(f"R{ri} {'应粗未粗' if is_sub else '不应粗却粗'}: {txt[:25]}")
                rep.append(f"  ✗ R{ri} {'应粗未粗' if is_sub else '不应粗却粗'}: {txt[:25]}")
    rep.append("  加粗规则检查完成" if not bold_fail else f"  ✗ 加粗违规 {len(bold_fail)} 处")

    # 6.4 填入模式检查（2026-10-14 新增 · 用户口令「把填入模式加入到 skill 内」）
    #     口径见 SKILL.md《填入模式（Fill-in Mode）》§5 判据：
    #       ① R9「材料进场」每条必须以「…入场验收：」标签起句（旧自造简化句无此标签）
    #       ② 每条须含本类目专属检验点关键词（查验产品合格证/核对…），不得压成笼统一句
    #       ③ 条目首字为「N、」，编号连续（由 numbering_report 另查）
    rep.append("【填入模式】材料进场条目（SKILL 填入模式 §5）")
    fm = cell_paras(t.rows[9].cells[0])
    if "材料进场" in fm and "安全巡查" in fm:
        i0, i1 = fm.index("材料进场"), fm.index("安全巡查")
        items = [x for x in fm[i0 + 1:i1] if x.strip()]
        fm_fail = []
        for it in items:
            if "入场验收：" not in it:
                fm_fail.append(f"缺「入场验收：」标签: {it[:30]}")
            if not any(k in it for k in ("查验产品合格证", "核对物资规格型号", "核对材料批次",
                                         "核对管材资质", "核对设备规格型号", "现场核对材料规格")):
                fm_fail.append(f"缺专属检验点（疑似自造简化句）: {it[:30]}")
        if fm_fail:
            rep.append(f"  ✗ 共 {len(fm_fail)} 项：")
            for x in fm_fail[:10]:
                rep.append("   - " + x)
        else:
            rep.append(f"  {len(items)} 条：均含「入场验收：」标签 ＋ 专属检验点 ✓")
    else:
        rep.append("  （未找到材料进场区段，跳过）")
        fm_fail = []

    # 6.5 整体排版风格检查（v3 新增：表述风格 + 版式风格）
    rep.append("【风格】整体排版风格检查")
    st = style_report(t)
    if st:
        rep.append(f"  ✗ {len(st)} 项：")
        for s in st[:15]:
            rep.append("   - " + s)
        if len(st) > 15:
            rep.append(f"   ... 其余 {len(st) - 15} 项省略")
    else:
        rep.append("  子标题/进度句式/验收结论/材料结论/句号/空格/天气/人数 全部符合 ✓")

    # 7 编号连续（分段检查：子标题重置；无编号条目如安全巡查跳过）
    num_rep = numbering_report(t)
    rep.extend(num_rep)
    num_fail = [x for x in num_rep if "✗" in x]

    # 7.1 R9 区域聚合体例（SKILL.md 规则 #7.1，2026-10-27 固化）
    region_rep, region_fail = region_report(t, sec_counts.get("现场巡视与验收", 0))
    rep.extend(region_rep)

    # 8 文件名引用（对外不暴露内部名）
    fn_rep = filename_report(t)
    rep.extend(fn_rep)
    fn_fail = [x for x in fn_rep if "✗" in x]

    # 10 质量问题闭环延续检查（软检查：启发式，不阻断——昨日问题今日无进展属正常）
    rep.extend(quality_carryover_report(t, day_dir))

    # 9 结论 —— 硬性项汇总
    # 【2026-10-08 修复】原逻辑 hard 只收 3 项（占位符/图片数/黄金版），
    # 风格、数量、附件表、加粗、编号、文件名报 ✗ 却不入 hard，导致
    # 「报 8 项错仍打『全部通过可交付』」的漏检（遗漏控制根因）。
    # 现全部纳入 hard，并补 sys.exit 以向上游编排暴露失败。
    hard = []
    if has_ph: hard.append("花括号占位符残留")
    if ph_items: hard.append(f"【待填】占位 {len(ph_items)} 处")
    if not pic_ok: hard.append("图片数量不符")
    if not gold_ok: hard.append("格式与黄金版不一致")
    if count_fail: hard.append(f"内容数量不足({len(count_fail)}节)")
    if attach_fail: hard.append(f"附件表异常({len(attach_fail)}项)")
    if bold_fail: hard.append(f"加粗违规({len(bold_fail)}处)")
    if st: hard.append(f"风格不符({len(st)}项)")
    if num_fail: hard.append(f"编号异常({len(num_fail)}处)")
    if region_fail: hard.append(f"区域聚合违规({len(region_fail)}处)")
    if fn_fail: hard.append(f"文件名引用异常({len(fn_fail)}处)")
    if fm_fail: hard.append(f"填入模式违规({len(fm_fail)}处)")
    rep.append("=" * 46)
    rep.append(f"【结论】{'全部通过，可交付' if not hard else '✗ 硬性项未过：' + '、'.join(hard)}")
    rep.append("=" * 46)
    print("\n".join(rep))
    return 1 if hard else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
