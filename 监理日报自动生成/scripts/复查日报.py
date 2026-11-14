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
SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SIG_V3 = os.path.join(SKILL_DIR, "黄金基底签名_v3.json")


def _sig_path():
    """签名解析优先级：环境变量 DAILY_SIG > 技能内 v3 > 项目内 v2。"""
    env = os.environ.get("DAILY_SIG")
    if env and os.path.isfile(env):
        return env
    if os.path.isfile(SIG_V3):
        return SIG_V3
    return GOLD_SIG

SECTION_ROW = {
    "人员机械": (4, 5),
    "施工进展情况今日计划": (7,),
    "监理工作情况": (9,),
    "存在问题及处理": (11, 12),
    "今日进度完成情况": (13,),
    "明日计划分析": (15,),
}

# R9 区域聚合体例校验（规则 #7.1）的**生效日** —— 早于该日的历史样本豁免。
# 依据：规则 #7 写于 2026-09-07，但 V1 实测近 8 日（10/20–10/27）8 天里 7 天
# 退化为「一条一段」；首个真聚合样本为 2026-10-27。故以该日为界，之前样本不追溯。
REGION_RULE_EFFECTIVE = "2026-10-27"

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

def _tblpr_hash(tbl):
    """与 gen_format_sig.py 同算法：剥离 xmlns 后序列化取 sha1。"""
    import hashlib
    import re as _re
    from xml.etree import ElementTree as ET
    pr = tbl._tbl.tblPr
    if pr is None:
        return None
    xml = ET.tostring(pr, encoding="unicode")
    xml = _re.sub(r'\s+xmlns(:\w+)?="[^"]*"', "", xml)
    return hashlib.sha1(xml.encode("utf-8")).hexdigest()


def _body_paras(doc):
    """表外段落（body 直接子级 w:p）→ [(text, rpr摘要)]，仅取非空段。"""
    out = []
    for child in doc.element.body.iterchildren():
        if child.tag != qn('w:p'):
            continue
        txt = "".join(t.text or "" for t in child.iter(qn('w:t'))).strip()
        if not txt:
            continue
        rpr = None
        for r in child.iter(qn('w:r')):
            rpr_el = r.find(qn('w:rPr'))
            if rpr_el is not None:
                rf = rpr_el.find(qn('w:rFonts'))
                sz = rpr_el.find(qn('w:sz'))
                rpr = (rf.get(qn('w:eastAsia')) if rf is not None else None,
                       sz.get(qn('w:val')) if sz is not None else None,
                       rpr_el.find(qn('w:b')) is not None)
            break
        out.append((txt, rpr))
    return out


def verify_gold(doc):
    """与黄金基底签名逐项比对，返回 issues 列表（空=一致）。

    v3 签名（技能内 黄金基底签名_v3.json）新增断言：
      列宽 / 表格属性哈希 / 表外段落 / 逐格 state（run|empty）/ 标签行取自签名。
    v2 签名仅断言行列/合并/标签行/填充格字体/页面设置（原逻辑保留）。
    """
    sig_path = _sig_path()
    if not os.path.exists(sig_path):
        return [f"签名文件不存在: {sig_path}（无法执行格式比对）"]
    with open(sig_path, "r", encoding="utf-8") as f:
        sig = json.load(f)
    v = int(sig.get("version", 2))
    issues = []

    # 1 行列数（表0 严格；附件表行数动态，仅校验列数）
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
                issues.append(f"R{ri}C{ci} 合并跨度 {span} ≠ {c_sig['gridSpan']}")

    # 3 逐格字体（v3 按 state 全覆盖；v2 走 FILL_CELLS）
    if v >= 3:
        # 按 tc 逐一比对（合并格在签名中也是按 tc 记录，避免 tc_at 逻辑列映射错位）
        for ri, row_sig in enumerate(t0_sig["rows_cells"]):
            for ci, (c_sig, tc) in enumerate(zip(row_sig, t0.rows[ri]._tr.findall(qn('w:tc')))):
                if c_sig.get("state") != "run":
                    continue
                ps = tc.findall(qn('w:p'))
                runs = ps[0].findall(qn('w:r')) if ps else []
                if not runs:
                    issues.append(f"R{ri}C{ci} 黄金版有字体 run，现无 run（格式属性丢失）")
                    continue
                exp = c_sig.get("run_fmt")
                if not exp:
                    continue
                exp_cmp = {k: exp.get(k) for k in ("ascii", "eastAsia", "sz", "szCs")}
                got = run_fmt_of(runs[0])
                if got != exp_cmp:
                    issues.append(f"R{ri}C{ci} 字体不符: {got} ≠ 黄金版 {exp_cmp}")
    else:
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

    # 4 标签行文本（v3 取签名 labels；v2 用内置 LABELS）
    if v >= 3:
        label_map = sig.get("labels") or {}
    else:
        label_map = {str(k): val for k, val in LABELS.items()}
    for ri_s, exp in label_map.items():
        ri = int(ri_s)
        if ri >= len(t0.rows):
            continue
        got = t0.rows[ri].cells[0].text.strip()
        if got != exp:
            issues.append(f"标签行 R{ri} 被改动: {got!r} ≠ {exp!r}")

    # 5 页面设置
    sec, ps = doc.sections[0], sig.get("page", {})
    for k, got in (("page_width", sec.page_width), ("page_height", sec.page_height),
                   ("left_margin", sec.left_margin), ("top_margin", sec.top_margin)):
        if ps.get(k) is not None and got != ps[k]:
            issues.append(f"页面 {k} {got} ≠ 黄金版 {ps[k]}")

    # 6 v3 新增：列宽
    if v >= 3:
        for tb_sig, tb in zip(sig["tables"], doc.tables):
            exp_w = tb_sig.get("col_widths") or []
            got_w = []
            for ci in range(len(tb.columns)):
                w = tb.columns[ci].width
                got_w.append(int(w) if w else None)
            if len(got_w) != len(exp_w):
                issues.append(f"表{tb_sig['index']} 列数 {len(got_w)} ≠ 黄金版 {len(exp_w)}")
            else:
                for ci, (g, e) in enumerate(zip(got_w, exp_w)):
                    if e is not None and g != e:
                        issues.append(f"表{tb_sig['index']} 列{ci} 列宽 {g} ≠ 黄金版 {e}")

        # 7 v3 新增：表格属性哈希
        for tb_sig, tb in zip(sig["tables"], doc.tables):
            exp_h = tb_sig.get("tblPr_hash")
            if exp_h and _tblpr_hash(tb) != exp_h:
                issues.append(f"表{tb_sig['index']} 表格属性（边框/底纹/样式）与黄金版不一致")

        # 8 v3 新增：表外段落
        exp_body = [(p["text"], (p.get("rpr") or {}).get("eastAsia"),
                     (p.get("rpr") or {}).get("sz"), (p.get("rpr") or {}).get("b"))
                    for p in sig.get("body_paragraphs", []) if p.get("text")]
        got_body = [(t, (r or (None, None, None))[0], (r or (None, None, None))[1],
                     (r or (None, None, None))[2]) for t, r in _body_paras(doc)]
        if got_body != exp_body:
            issues.append(f"表外段落与黄金版不一致: 黄金版 {len(exp_body)} 段 / 现件 {len(got_body)} 段")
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
        rep.append(f"  {label} 编号 {'连续 ✓' if ok else '✗ 异常: ' + str(nums)}")
    return rep

def _item_covered(item, body):
    """骨架条目是否已在该段正文中落笔（关键词命中法 · 复盘 #52⑤ 口径）。

    做法：取条目中的**实词片段**（中文连续 ≥2 字 + 数字规格），逐个在正文里找。
    命中**任一**实词片段即视为已落笔 —— 因模型会改写句式（「8#-1 一层挤塑板钢丝网片验收」
    → 正文「对8-1#女生宿舍一层挤塑板及钢丝网片开展验收，…」），逐字比对必然失败。

    ⚠ 不读图、纯文本比对（禁读图 C-23）。
    """
    if not item or not body:
        return False
    # 去掉楼栋 token 与常见虚词，只留实词片段
    t = re.sub(r"[0-9#＃\-－—–、，,。；;：:（）()\[\]【】\s/／]+", " ", item)
    frags = [f for f in t.split(" ") if len(f) >= 2]
    if not frags:
        return False
    body_norm = re.sub(r"[0-9#＃\-－—–、，,。；;：:（）()\[\]【】\s/／]+", "", body)
    for f in frags:
        if f in body_norm:
            return True
    # 再试 2 字滑窗（实词被改写时仍能命中）
    for f in frags:
        for i in range(len(f) - 1):
            if len(f[i:i + 2]) >= 2 and f[i:i + 2] in body_norm:
                return True
    return False


def _day_iso(day_dir):
    """当日目录 → ISO 日期；失败返回 ''。

    兼容两种目录形态：
      ① 生产形态  …\\2026年10月\\10月27日   （上级含「YYYY年M月」）
      ② 沙盒/夹具 …\\10月13日               （上级无年月，取**当年 10 月**）
    ② 的年份取法：优先自「YYYY年M月」形式的祖先目录找；找不到则用**文件 mtime 的年**，
    再退 `datetime.date.today().year`。夹具目录名含「M月D日」→ 月日可靠，年份按 mtime。
    """
    import re
    base = os.path.basename(os.path.normpath(day_dir))
    m = re.fullmatch(r"(\d{1,2})月(\d{1,2})日", base)
    if not m:
        return ""
    mo, dy = int(m.group(1)), int(m.group(2))
    parent = os.path.basename(os.path.dirname(os.path.normpath(day_dir)))
    my = re.fullmatch(r"(\d{4})年(\d{1,2})月", parent)
    if my:
        return "%04d-%02d-%02d" % (int(my.group(1)), mo, dy)
    # 形态②：向上找「YYYY年M月」祖先；找不到则用目录 mtime 的年 + 当年
    p = os.path.dirname(os.path.normpath(day_dir))
    for _ in range(3):
        nm = os.path.basename(p)
        mm = re.fullmatch(r"(\d{4})年(\d{1,2})月", nm)
        if mm:
            return "%04d-%02d-%02d" % (int(mm.group(1)), mo, dy)
        p = os.path.dirname(p)
    try:
        import datetime
        y = datetime.date.fromtimestamp(os.stat(day_dir).st_mtime).year
    except Exception:
        y = datetime.date.today().year
    return "%04d-%02d-%02d" % (y, mo, dy)


def region_group_report(t, day_dir):
    """11 R9 区域聚合体例校验（2026-10-27 新增 · 规则 #7.1）

    背景：规则 #7（2026-09-07）与复盘 #52③ 早已写明「区域聚合 + (1)(2)(3) 子序号」，
    但**只写在文档里 → 执行退化**：V1 实测近 8 日（10/20–10/27）生产日报的 R9
    现场巡视段 8 天里 7 天退化为「一条一段 + 楼栋作前缀」，同楼栋连出多段不合并。
    故此处补**机器校验**（4 项）：

      ① 段头格式      `^\\d+、<区域名>：`（区域名 2–14 字）
      ② 段内子序号    (1)…(n) 连续、无跳号/重号
      ③ 每组独立起算  每段子序号须从 (1) 开始（复盘 #52③）
      ④ 覆盖率        段内条目数 == 预分组骨架该段的条目数（复盘 #53②
                       「以覆盖率复核为准」；素材 = `region_group.py` 预分组）

    ④ 的素材来自 `region_group.py` 的**同一套**归段逻辑 → 校验与生成同源，
    不会出现「生成用 A 口径、校验用 B 口径」的假阳性。

    **生效日期**：2026-10-27（含）。此前产出的日报**豁免**本校验 —— 那些样本
    本就未聚合，若一并拦下会把「新增校验」变成「历史返工」，且 10/13、10/14
    两个回归夹具（本就未聚合）会恒红。故早于生效日的样本只作陈述、不阻断。

    返回 (报告行 list, 失败项 list)。失败项非空 → 交付闸门不通过。
    """
    rep = ["【区域聚合】R9 现场巡视段体例校验"]
    fails = []

    iso = _day_iso(day_dir)
    if iso and iso < REGION_RULE_EFFECTIVE:
        rep.append(f"  ○ 本样本 {iso} 早于规则 #7.1 生效日 {REGION_RULE_EFFECTIVE}"
                   " → 豁免（历史样本未聚合属既成事实，不阻断）")
        return rep, fails

    # ── 取 R9 现场巡视段的段列表 ──
    paras = [p.text.strip() for p in t.rows[9].cells[0].paragraphs if p.text.strip()]
    sec, segs = None, []
    for txt in paras:
        if txt == "现场巡视与验收":
            sec = "accept"
            continue
        if txt in ("二、材料进场", "三、安全巡查"):
            sec = None
            continue
        if sec != "accept":
            continue
        m = re.match(r"^(\d+)、([^：:]{2,16})([：:])", txt)
        if m:
            segs.append({"序号": int(m.group(1)), "段名": m.group(2),
                          "正文": txt[m.end():], "全文": txt,
                          "冒号": m.group(3)})
            if m.group(3) != "：":
                fails.append(f"段「{m.group(2)}」段头冒号非全角「：」")
    if not segs:
        rep.append("  （R9 现场巡视段无编号段，跳过）")
        return rep, fails

    # ── ① 段头格式 + ② 子序号连续 + ③ 每组从 (1) 起算 ──
    for s in segs:
        subs = [int(x) for x in re.findall(r"\((\d+)\)", s["正文"])]
        if not subs:
            fails.append(f"段「{s['段名']}」无 (n) 子序号（规则 #7.1⑤：单项亦加 (1)）")
            s["子序号"] = []
            continue
        s["子序号"] = subs
        if subs[0] != 1:
            fails.append(f"段「{s['段名']}」子序号未从 (1) 起算（复盘 #52③）: {subs}")
        if subs != list(range(1, len(subs) + 1)):
            fails.append(f"段「{s['段名']}」子序号不连续: {subs}")
    # 段序号连续（1,2,3…）
    seg_nums = [s["序号"] for s in segs]
    if seg_nums != list(range(1, len(seg_nums) + 1)):
        fails.append(f"区域段序号不连续: {seg_nums}")

    # ── ①b 段名在枚举内 + 段序正确（规则 #7.1①⑥）──
    try:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import region_group as _rg
        _ORDER = [n for n, _ in _rg.R9_REGION_ORDER]
        _RANK = {n: i for i, n in enumerate(_ORDER)}
    except Exception:
        _ORDER, _RANK = [], {}
    if _RANK:
        ranks = []
        for s in segs:
            name = s["段名"]
            if name in _RANK:
                ranks.append((_RANK[name], name))
            elif re.match(r"^8-[1-5]#", name) or name.startswith(("8-1#、", "8-3#、")):
                fails.append(f"8# 区段名应合并为「8#宿舍楼」，实际: {name}")
            else:
                fails.append(f"段名不在真源枚举: {name}")
        rv = [r[0] for r in ranks]
        if rv != sorted(rv):
            fails.append("楼栋段序错（应 3#→5#→6#及9#→8#→室外→取样送检→检查会议→其他）: "
                         + "→".join(r[1] for r in ranks))
        # 「其他」恒为末段
        if any(s["段名"] == "其他" for s in segs) and segs[-1]["段名"] != "其他":
            fails.append("「其他」段应为末段")

    # ── ④ 覆盖率：**软提示 ○（不阻断）**，与 V1 口径一致 ──
    # ⚠ 覆盖率**无法机器 1:1 对账**：① 一行 input 可拆成多个 (n) 子项
    # （10/27 实况：3#教学楼 骨架 2 行 → 正文 3 子项，因一行含两项验收）；
    # ② 多行可合并为 1 条（会议类，9/22「其他」段实况）；
    # ③ 模型改写句式后关键词可能不命中 → **不得作硬性阻断**（V1 结论，复盘 #53②
    # 「以覆盖率复核为准」＝人工复核）。故本项只出 ○ 提示，由 Agent/人工逐行复核。
    # 本方增量：用 `region_group.py` 的**预分组骨架**做逐条关键词命中（复盘 #52⑤ 口径），
    # 比「计数对比」更能指出**具体漏哪条**，但仍**不阻断**。
    cov_notes = []
    try:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import region_group as _rg
        sk = _rg.build_skeleton(day_dir)
        skeleton = sk["区域预分组"]
    except Exception as e:
        rep.append(f"  ○ 覆盖率跳过（预分组不可用: {type(e).__name__}）")
        skeleton = None

    if skeleton is not None:
        body_by_seg = {s["段名"]: s["全文"] for s in segs}
        for name, items in skeleton.items():
            body = body_by_seg.get(name)
            if body is None:
                cov_notes.append(f"预分组段「{name}」在正文中未见（{len(items)} 条待人工确认是否落笔）")
                continue
            for it in items:
                if not _item_covered(it, body):
                    cov_notes.append(f"段「{name}」未命中骨架条目: {it[:26]}")
        for s in segs:
            if s["段名"] not in skeleton:
                cov_notes.append(f"正文段「{s['段名']}」不在预分组骨架内（段名或归属需人工复核）")
        if cov_notes:
            rep.append("  ○ 覆盖率提示 %d 项（不阻断，须人工复核）：" % len(cov_notes))
            for c in cov_notes[:8]:
                rep.append("     - " + c)
            if len(cov_notes) > 8:
                rep.append("     ... 其余 %d 项省略" % (len(cov_notes) - 8))
        else:
            rep.append("  ○ 覆盖率：骨架条目全部在对应段命中 ✓（仅供参考，不阻断）")

    # ── 报告 ──
    for s in segs:
        subs = s.get("子序号")
        rep.append("  %d、%s：%s" % (
            s["序号"], s["段名"],
            ("子序号 " + "、".join("(%d)" % x for x in subs)) if subs else "✗ 无子序号"))
    if not fails:
        rep.append("  段头格式/全角冒号/段号连续/段名枚举/段序/子序号连续/每组从(1)起算 全部符合 ✓")
    else:
        rep.append("  ✗ %d 项：" % len(fails))
        for f in fails[:12]:
            rep.append("   - " + f)
        if len(fails) > 12:
            rep.append("   ... 其余 %d 项省略" % (len(fails) - 12))
    return rep, fails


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
        # 【2026-10-27 修复 · 复盘 #53② + V1 对齐】R9 改「区域行 +(n) 条目」叙述排版后，
        # 同一区域多条验收合并进 1 段，**段数天然 < input 条数**（10/27 实证 25 条 → 20 段），
        # 原判据 `out_n >= in_n` 会**恒报 ✗** —— 与复盘 #53②「该 ✗ 不阻断，以覆盖率
        # 复核为准」冲突，且文档说不阻断、脚本却 exit 1（文档与脚本打架）。
        # → 判据改为「(n) 条目数 + 材料条目行数」，与原段数取大（V1 同口径）。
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

    # 5.5 黄金基底格式比对（v2 新增：格式漂移拦截；v2.0 起走 v3 签名）
    gold_ok = True
    sig_path = _sig_path()
    sig_ver = None
    if os.path.exists(sig_path):
        try:
            with open(sig_path, "r", encoding="utf-8") as _f:
                sig_ver = int(json.load(_f).get("version", 2))
        except Exception:
            sig_ver = None
        g_issues = verify_gold(doc)
        if g_issues:
            gold_ok = False
            rep.append(f"【黄金版比对】✗ 与黄金基底不一致 {len(g_issues)} 处：")
            for gi in g_issues[:12]:
                rep.append("   - " + gi)
            rep.append("   处置：用 init_day.py 从黄金基底重建当日基底后重跑渲染")
        else:
            rep.append(f"【黄金版比对】签名 v{sig_ver}：行列/合并/标签行/字体/页面设置"
                       + ("/列宽/表格属性/表外段落" if sig_ver and sig_ver >= 3 else "")
                       + " 与黄金版一致 ✓")
    else:
        rep.append("【黄金版比对】跳过（未找到签名文件）")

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

    # 8 文件名引用（对外不暴露内部名）
    fn_rep = filename_report(t)
    rep.extend(fn_rep)
    fn_fail = [x for x in fn_rep if "✗" in x]

    # 11 R9 区域聚合体例（2026-10-27 新增 · 规则 #7.1）
    rg_rep, rg_fail = region_group_report(t, day_dir)
    rep.extend(rg_rep)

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
    if fn_fail: hard.append(f"文件名引用异常({len(fn_fail)}处)")
    if fm_fail: hard.append(f"填入模式违规({len(fm_fail)}处)")
    if rg_fail: hard.append(f"区域聚合体例不符({len(rg_fail)}处)")
    rep.append("=" * 46)
    rep.append(f"【结论】{'全部通过，可交付' if not hard else '✗ 硬性项未过：' + '、'.join(hard)}")
    rep.append("=" * 46)
    print("\n".join(rep))
    return 1 if hard else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
