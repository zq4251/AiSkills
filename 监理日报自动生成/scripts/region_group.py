# -*- coding: utf-8 -*-
"""R9 区域预分组器 —— **「监理工作情况」现场巡视段按区域聚合**（v2.0 新增 · 2026-10-27）

为什么存在（V1 实测取证）
--------------------------
规则 #7（2026-09-07 张谦确认）早已写明「区域聚合条目内多项验收/工作用 (1)(2)(3)
子序号衔接」，复盘 #52③ 也给了体例（`1、3#教学楼：(1)…(2)…；2、6#及9#楼地下室：…`）。
**但规则只写在文档里、没有落到代码 → 执行退化**：实测近 8 日（10/20–10/27）生产
`生成内容.json` 的 R9 现场巡视段：

    10/20 6段(0,0,0,0,0,0)  10/21 9段(全0)   10/22 9段(全0)  10/23 4段(全0)
    10/24 4段(0,0,0,**3**)  10/25 9段(全0)   10/26 9段(全0)
    10/27 5段(3,1,2,6,4) ← 首个真聚合（当轮才生成，尚未写入 skill）

即 8 天里 7 天退化为「一条一段 + 楼栋作前缀」，同楼栋连出多段不合并。
**结论**：只靠 prompt 约束不可靠 → 必须由脚本预分组，把「哪些条目属于同一区域」
变成机器给定的事实，模型只负责在段内写句式。

本模块做什么
------------
读当日 `input.md` 的「### 现场巡视与验收」条目 → 按**楼栋 token**（纯文本，禁读图）
归入 R9 区域段，输出**预分组骨架** `{区域名: [条目原文, ...]}`，供
`assemble_json.py` 放进「监理工作情况」的「已备素材」。

**本模块不写正文**。句式仍由模型按模板 64 类目填（规则 #0 铁律不变）；
材料 22 类模板句式、安全巡查四方勾稽数字、质量问题三段式三个分支一律不动。

禁读图（唯一真源 = `监理日志日常流水线/§0启动契约.md` 判例 C-23）
--------------------------------------------------------------
本模块**只做文字归一**，不读图、不 OCR、不调多模态。楼栋归一化复用
`隐患图片映射插入/scripts/bldg_normalize.py`（**单一真源**，2026-10-09 D1 确立），
本模块**不再抄一份**实现。

区域段名与位序（唯一真源 = 本模块 `R9_REGION_ORDER`）
--------------------------------------------------
R9 **历来按当日实际出现的区域建段**（近 8 日实测 4–9 段浮动），不是固定 6 段。
位序取复盘 #52⑥ 的六区域推荐序，末段为无楼栋条目的归属位：

    3#教学楼 → 5#综合楼 → 6#及9#楼地下室 → 8#宿舍楼 → 室外工程 → 检查及会议配合

段名写法取历史最高频且唯一固化的口径：R7 口径 `6#及9#楼地下室`（历史 11 次）
优于 `6#、9#楼地下室`（9 次）；`8#` 家族**合并为一段 `8#宿舍楼`**（R9 历来如此，
与 R7 拆 8-1/8-2、8-3/8-4/8-5 不同 —— 故 R9 与 R7 **解耦**，不共用 REGION_ORDER）。

无楼栋条目（早班会 / 例会 / 宣贯会 / 检查配合）
------------------------------------------------
三种历史处置并存（首段 12 次 / 末段「其他」6 次 / 末段「检查及会议配合」1 次），
无既有判据。**本模块采用末段 `检查及会议配合`**（语义最准：早班会/宣贯会/例会/
检查配合四类同质），并把该选择显式写进 SKILL.md #7.1 与本模块常量，
不留给模型临时决定。

用法
----
    # 预览（人用）
    python region_group.py <当日目录> [--json]
    # 回归自检（CI 用；全绿退出码 0）
    python region_group.py --selftest
    # 代码用
    from region_group import group_by_region, parse_input_items
"""
import argparse
import json
import os
import re
import sys

# 兄弟/跨 skill 模块导入须显式注入路径（-P 会剥离脚本目录）
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

# ---------------------------------------------------------------------------
# 跨 skill 导入：楼栋归一化单一真源 = 隐患图片映射插入/scripts/bldg_normalize.py
# ---------------------------------------------------------------------------
def _load_bldg_normalize():
    """导入 bldg_normalize。**本仓优先**，再退 AISKILLS_ROOT，最后退 live 路径。"""
    try:
        import bldg_normalize as _b
        return _b
    except ImportError:
        _root, _p = None, os.path.dirname(os.path.abspath(__file__))
        for _ in range(4):
            if os.path.isdir(os.path.join(_p, '_lib')):
                _root = _p
                break
            _p = os.path.dirname(_p)
        _base = _root or os.environ.get('AISKILLS_ROOT') or r'C:\Users\张谦\AISkills'
        _p = os.path.join(_base, '隐患图片映射插入', 'scripts')
        if _p not in sys.path:
            sys.path.insert(0, _p)
        import bldg_normalize as _b
        return _b


_bn = _load_bldg_normalize()

# ---------------------------------------------------------------------------
# R9 区域段枚举与位序（唯一真源 = 本常量；SKILL.md 唯一真值表 ⑤ 引用本处）
# ---------------------------------------------------------------------------
# **真源依据**：2026-09-07～09-22 连续 12 天交付件（该区间为唯一稳定执行聚合的
# 区间；10/08–10/26 退化为「一条一段、同楼栋重复出段不合并」，10/27 恢复）
# ＋ 9 月/10 月全量 `生成内容.json` 扫描（9 月 22 天 + 10 月 22 天）。
#
# 段序（缺段跳过、不占号、编号顺延 —— 复盘 #52⑥「按位序插入整段」）：
#
#     3#教学楼 → 5#综合楼 → 6#及9#楼地下室 → 8#宿舍楼 → 室外工程
#              → 材料及试块取样送检 → 检查及会议配合 → 其他
#
# 段名统一（**历史实证取舍**，非杜撰）：
#   · `6#及9#楼地下室`（9 月 7 次 + 10 月 11 次）**不用** `6#、9#楼地下室`
#     （9 月 2 次 + 10 月 9 次 = 旧写法）
#   · `8#宿舍楼`（8-1～8-5 合并为一段，9 月 14 次 + 10 月 5 次）**不拆**
#     `8-1#、8-2#宿舍楼`（9/21 拆法为个例）
#   · `室外工程`（9 月 12 次 + 10 月 32 次）**不用**旧别名 `室外及其他区域`
#   · `检查及会议配合` = 真源写法（9/20、9/22、10/27 三份实证）
#     —— 10/27 曾误写「会议与检查配合」，为独立证据：**段名靠记忆必错**。
#   · `其他` **恒为末段**、无内容即不出现（9 月 6 次实证）
#   · `材料及试块取样送检` 允许独立成段（9/4、9/14、9/17、9/18 四次先例），
#     亦可并入 `其他`（9/7、9/8 即如此）→ 本模块按**独立成段**处理（先例更多）。
#   · `11#配电房` = C-01 合法楼栋枚举但无对应区域段 → 按实际位序插入（9/12 实例），
#     故本模块列入枚举。
R9_REGION_ORDER = [
    ("3#教学楼",           ["3#"]),
    ("5#综合楼",           ["5#"]),
    ("6#及9#楼地下室",     ["6#", "9#"]),
    ("8#宿舍楼",           ["8-1", "8-2", "8-3", "8-4", "8-5"]),
    ("室外工程",           ["室外及其他区域"]),
    ("材料及试块取样送检", []),        # 取样送检类（无楼栋，9/4、9/14、9/17、9/18 先例）
    ("检查及会议配合",     []),        # 会议/检查/交底/考察类
    ("其他",               []),        # 其余无楼栋事务类（恒为末段）
    ("11#配电房",          ["11#"]),   # 例外：C-01 合法楼栋，按实际位序插入
]

# 楼栋 token → 段名（反向索引）
_TOKEN2REGION = {}
for _name, _toks in R9_REGION_ORDER:
    for _t in _toks:
        _TOKEN2REGION[_t] = _name

# 区域名 → 段名（楼栋 token 之外的归属线索）。
# 「体育馆」「地下室」属 6#/9# 地下室的子区域 —— **历史实证**（9 月 + 10/12、10/14、
# 10/25、10/9 四份日报的体育馆/地下室板条目均落「6#及9#楼地下室」段），
# 故归该段而非室外工程。
# ⚠ 承建商 7#楼（第二食堂）→ 6#及9#楼地下室（体育馆区域），见语料库 §0 映射表。
_AREA2REGION = {
    "体育馆": "6#及9#楼地下室",
    "地下室": "6#及9#楼地下室",
    "运动场": "室外工程",
    "室外": "室外工程",
    "屋面": "室外工程",
    "屋顶": "室外工程",
    "基坑": "室外工程",
    "外架": "室外工程",
}

# 取样送检类 → 「材料及试块取样送检」段（9/4、9/14、9/17、9/18 四次先例）
_SAMPLE_KEYWORDS = (
    "取样送检", "见证取样", "扫码取样", "见证送检", "试块取样",
)

# 「事务类」特征词 → 归末段「其他」（9 月 6 次实证：配合比抽查/样品确认/安全交底/
# 取样送检/专项巡视检查等**无楼栋事务**）。裸工序名（钢筋隐蔽验收等）**不含**下列词
# → 不入「其他」，落待人工确认（避免把工序条目错塞进事务段）。
_TRANSACTION_KEYWORDS = (
    "抽查", "确认", "办理", "手续", "选样", "封样", "配合比", "商混站",
    "见证", "取样", "送检", "样品", "记录归档",
)


def _looks_like_transaction(raw):
    """是否「无楼栋事务类」条目（→ 末段「其他」）；裸工序名返回 False。"""
    return any(k in raw for k in _TRANSACTION_KEYWORDS)


# 无楼栋条目的识别关键词 —— 分三类归属（9 月/10 月实证）：
#   ① 会议/检查/交底/考察类 → 「检查及会议配合」
#      （9/20、9/22、10/27 三份实证；10/27 曾误写「会议与检查配合」）
#   ② 取样送检类          → 「材料及试块取样送检」（9/4、9/14、9/17、9/18 四次先例）
#   ③ 其余无楼栋事务类     → 「其他」（9 月 6 次实证，恒为末段）
_MEETING_KEYWORDS = (
    "早班会", "班会", "例会", "宣贯", "交底会", "安全教育", "培训",
    "会议", "碰头会", "确认会", "检查配合", "配合检查", "迎接检查",
    "配合政府部门", "配合城市", "厂家考察", "考察", "专项检查",
    "安全技术交底", "安全生产教育",
)


def _no_bldg_segment(raw):
    """无楼栋条目 → 段名（会议类 / 取样送检类 / 其他）；判不出返回 ''。

    归类顺序即段序：取样送检类先判（其语义更具体），再会议类，最后兜底「其他」。
    """
    if any(k in raw for k in _SAMPLE_KEYWORDS):
        return "材料及试块取样送检", "无楼栋取样送检类条目，归「材料及试块取样送检」段"
    if any(k in raw for k in _MEETING_KEYWORDS):
        return "检查及会议配合", "无楼栋会议/检查/交底类条目，归「检查及会议配合」段"
    return "", ""


# ---------------------------------------------------------------------------
# 文本形态预归一（**只在 R9 input.md 正文语境生效**，不改共享单一真源）
# ---------------------------------------------------------------------------
# input.md 正文里 8# 家族存在「井号在前」的写法：`8#-1` / `8#-4`（实测 10/18、10/26、
# 10/27 共 5 处）。`bldg_normalize` 的 token 正则要求「数字在前」，故该形态被判为
# 歧义「8#」→ 返回未识别。
#
# ⚠ **为何不直接改 `bldg_normalize`**：它是隐患链的**共享单一真源**（2026-10-09 D1）。
# 一旦让它认得 `8#-N`，隐患图片 `8#-4宿舍楼屋面预留管道周边渗漏风险.jpg` 会从
# `_待补全.json`（no_bldg）**翻转为可匹配** → 危害链插图行为改变 → 灰度期基线漂移。
# 故此处只在 R9 正文语境做**形态预归一**（`8#-N` → `8-N#`），语义判定仍全部交由
# 共享模块做（`extract_building`）——不复制任何归一化实现。
_DORM_HASH_FIRST = re.compile(r'8\s*[#＃]\s*[-－—–−]\s*([1-5])')


def _preshape(text):
    """R9 正文形态预归一：`8#-N` → `8-N#`（仅形态，语义仍由共享模块判）。"""
    if not text:
        return text
    return _DORM_HASH_FIRST.sub(lambda m: '8-%s#' % m.group(1), text)



def parse_input_items(input_md):
    """提取 input.md 的「### 现场巡视与验收」条目原文（`-` 行，跳过 {{图:}}）。

    与 `match_template.parse_input` 同口径（同一份 input.md 结构），
    但此处只取「验收」段 —— 材料段另有 22 类模板句式与独立编号规则（规则 #7），
    不参与 R9 区域聚合。
    """
    items, cur = [], None
    with open(input_md, "r", encoding="utf-8") as f:
        for line in f:
            s = line.strip()
            if s.startswith("### 现场巡视与验收"):
                cur = "accept"
                continue
            if s.startswith("### "):
                cur = None
                continue
            if s.startswith("##") or s.startswith(">") or not s:
                if s.startswith("##"):
                    cur = None
                continue
            if cur == "accept" and (s.startswith("-") or s.startswith("•")):
                item = s.lstrip("-• ").strip()
                if item and not item.startswith("{{图"):
                    items.append(item)
    return items


def classify_item(text):
    """判定单条 → (段名 或 '', 处置说明)。

    返回段名 = '' 表示**未识别**，调用方应落「待人工确认」而非硬塞某段
    （SOUL「缺失不推断」）。处置说明随附，供日报正文/交付回复引用。
    """
    seg, note = _classify_single(text)
    return seg, note


def _classify_single(text):
    """单段判定（不拆条）。返回 (段名 或 '', 说明)。"""
    raw = text or ""
    # ① 无楼栋条目 → 会议类 / 取样送检类 / 其他（三分类，见 _no_bldg_segment）
    seg, note = _no_bldg_segment(raw)
    if seg:
        return seg, note

    first, tokens, notes = _bn.extract_building(_preshape(raw))
    # ② 多楼栋 → 若**全部归同一区域**（如 8-3#/8-2# 同属 8#宿舍楼）→ 该段一条，
    #    由模型在段内拆 (1)(2)；若分属不同区域 → 交 `_split_multi_region` 判定，
    #    仍不可判 → 不猜（复盘 #52⑧ 的人工分支）。
    if len(tokens) > 1:
        segs = {_TOKEN2REGION[t] for t in tokens if t in _TOKEN2REGION}
        if len(segs) == 1:
            return segs.pop(), "条目含多个楼栋 %s（同属一段），归该段并由模型在段内拆 (1)(2)" % (tokens,)
        return "", "条目含多个楼栋 token %s，分属不同区域，须人工裁定（复盘 #52⑧）" % (tokens,)
    if first:
        seg = _TOKEN2REGION.get(first)
        if seg:
            return seg, ""
        # 合法枚举但无对应区域段（如 11# 配电房）→ 不硬塞
        return "", "楼栋 %s 无对应 R9 区域段，须人工裁定" % first

    # ③ 未识别楼栋 → 可能含区域名（体育馆/地下室/运动场…）或纯区域描述
    for area, seg in _AREA2REGION.items():
        if area in raw:
            return seg, "未识别具体楼栋，按区域名「%s」归「%s」" % (area, seg)
    # ④ 既无楼栋也无区域名 → 归「其他」段（9 月 6 次实证：无楼栋事务类恒在末段）。
    #    ⚠ 但**裸工序名**（如「钢筋隐蔽工程验收」）无法判断归属 → 落待人工确认，
    #    不硬塞「其他」——「其他」只装**事务类**（取样确认/单据办理/配合抽查等）。
    if _looks_like_transaction(raw):
        return "其他", "无楼栋事务类条目，归末段「其他」"
    if notes:
        return "", "；".join(notes)
    return "", "未识别楼栋与区域名，须人工指定（禁读图）"


# 多楼栋同行的拆分分隔符（按优先级）。`；`/`;` 亦列。
_SPLIT_SEPS = ("/", "／", "，", "、", ";", "；")


def _split_multi_region(text):
    """一行含多个楼栋且分属不同区域 → 拆成 [(段名, 该段文字), ...]。

    拆分的**充分条件**（全满足才拆，避免误切）：
      · 某个分隔符能把该行切成若干份；
      · **每一份都各自含至少一个楼栋 token**（否则说明分隔符切错了位置，
        如「3#教学楼1、2、4区…」按 `、` 切出的「2」「4区…」无楼栋）；
      · 各份归到的**段名不全相同**（同区域则无需拆 —— 由模型在段内拆 (1)(2)）。

    返回 [] 表示「不可拆」→ 调用方按整行判定（多楼栋 → 待人工确认）。
    """
    raw = text or ""
    for sep in _SPLIT_SEPS:
        if sep not in raw:
            continue
        parts = [p.strip() for p in raw.split(sep) if p.strip()]
        if len(parts) < 2:
            continue
        # 每份都必须各自含楼栋 token
        per = []
        for p in parts:
            _, toks, _ = _bn.extract_building(_preshape(p))
            if not toks:
                per = []
                break
            per.append((p, toks))
        if not per:
            continue
        segs = []
        for p, toks in per:
            s, _ = _classify_single(p)
            if not s:
                segs = []
                break
            segs.append((s, p))
        if not segs:
            continue
        if len({s for s, _ in segs}) > 1:      # 分属不同区域 → 拆
            return segs
    return []


def split_item(text):
    """条目 → [(段名, 文字), ...] 或 []（表示整条归一段 / 待人工确认）。

    拆分行时**每份文字**进各自区域段；不拆时整行进单段。
    """
    segs = _split_multi_region(text)
    if segs:
        return segs
    seg, note = _classify_single(text)
    if not seg:
        return []
    return [(seg, text)]



def group_by_region(items):
    """条目列表 → (预分组骨架, 待人工确认清单)。

    预分组骨架 = `{段名: [条目文字, ...]}`，**按 R9_REGION_ORDER 位序**排列，
    只含实际出现的段；段内条目**保持 input.md 原序**（模型据此排 (1)(2)(3)）。
    待人工确认清单 = `[{'原文':…, '原因':…}, ...]`（未识别条目，不得静默丢弃）。

    一行含多个楼栋且**分属不同区域**时按 `_split_multi_region` 拆开，
    各份进各自区域段（与 10/27 实况一致：「3号楼4区外架拆除/8#-2外架拆除」
    → 3#教学楼 段 + 8#宿舍楼 段，各出一条）。
    """
    buckets, pending = {}, []
    for it in items:
        parts = split_item(it)
        if not parts:
            # 未识别 → 落待人工确认（宁可挂人工，不可硬塞）
            _, note = _classify_single(it)
            pending.append({"原文": it, "原因": note})
            continue
        for seg, text in parts:
            buckets.setdefault(seg, []).append(text)
    order = {name: i for i, (name, _) in enumerate(R9_REGION_ORDER)}
    skeleton = {name: buckets[name] for name, _ in R9_REGION_ORDER if name in buckets}
    # 出现于 R9_REGION_ORDER 之外的段名（理论上不会有）→ 并入待人工确认，防静默丢失
    for name in buckets:
        if name not in order:
            for it in buckets[name]:
                pending.append({"原文": it, "原因": "段名 %s 不在 R9 枚举内" % name})
    return skeleton, pending


def build_skeleton(day_dir):
    """当日目录 → 预分组骨架 dict（供 assemble_json.py 直接消费）。"""
    input_md = os.path.join(day_dir, "input.md")
    if not os.path.isfile(input_md):
        return {"区域预分组": {}, "待人工确认": [{"原文": "", "原因": "input.md 不存在"}],
                "条目总数": 0, "已归段": 0}
    items = parse_input_items(input_md)
    skeleton, pending = group_by_region(items)
    return {
        "区域预分组": skeleton,
        "待人工确认": pending,
        "条目总数": len(items),
        "已归段": sum(len(v) for v in skeleton.values()),
    }


# ---------------------------------------------------------------------------
# 自检
# ---------------------------------------------------------------------------
_SELFTEST_CASES = [
    # (条目, 期望段名)  —— 期望 '' = 未识别（须落待人工确认，不得硬塞）
    ("3#教学楼1、2、4区顶层保温板及钢筋网片验收", "3#教学楼"),
    ("5号楼综合楼15.5米造型墙板混凝土浇筑 旁站", "5#综合楼"),
    ("6#食堂二层柱钢筋隐蔽验收", "6#及9#楼地下室"),
    ("9#楼外墙做法少一层XPS板验收", "6#及9#楼地下室"),
    ("8-1#女生宿舍一层挤塑板及钢丝网片验收", "8#宿舍楼"),
    ("8-4#男生宿舍六层防水层蓄水试验验收", "8#宿舍楼"),
    ("8#-1 一层挤塑板钢丝网片验收", "8#宿舍楼"),      # 井号在前形态（实测 10/18、10/26、10/27）
    ("8#-4四五层闭水试验验收", "8#宿舍楼"),
    ("8#-2外架拆除开始 旁站", "8#宿舍楼"),
    ("地下室板 4 无临边防护，北侧 XPS 被土覆盖", "6#及9#楼地下室"),
    ("体育馆 二层反坎验收", "6#及9#楼地下室"),
    ("运动场排水沟砌筑检查", "室外工程"),
    ("监理例会", "检查及会议配合"),
    ("早班会", "检查及会议配合"),
    ("安全宣贯会 落实中央安全生产考核巡查", "检查及会议配合"),
    ("配合城市发展部门检查", "检查及会议配合"),
    # 取样送检类 → 「材料及试块取样送检」（9/4、9/14、9/17、9/18 四次先例）
    ("对所用主要材料及试块进行现场见证取样送检", "材料及试块取样送检"),
    ("对当日施工所用聚合物防水涂料开展现场见证取样送检", "材料及试块取样送检"),
    # 样品**确认**类 → 「其他」（9/22 实况：橡塑保温棉选样归「其他」段）
    ("橡塑保温棉选样 核对规格型号与外观质量", "其他"),
    ("配合施工单位对临港商混站配合比开展抽查", "其他"),
    # 未识别 → 必须返回 ''（宁可挂人工，不可硬塞）
    ("钢筋隐蔽工程验收", ""),
    ("给水管道水压试验验收", ""),
]


def _selftest():
    bad = 0
    print("%-46s %-16s %-16s %s" % ("条目", "期望", "实得", "备注"))
    print("-" * 92)
    for src, want in _SELFTEST_CASES:
        got, note = classify_item(src)
        ok = (got == want)
        if not ok:
            bad += 1
        print("%-46s %-16s %-16s %s%s" % (
            src[:44], want or "(未识别)", got or "(未识别)", note[:20],
            "" if ok else "   <<< FAIL"))
    # 位序回归：同楼栋跨条目须合到一段
    sk, pend = group_by_region([
        "8-1#一层挤塑板验收",
        "8-2#二层给水管道打压试验",
        "8-4#六层防水层蓄水试验",
    ])
    ok8 = (len(sk.get("8#宿舍楼", [])) == 3 and "8#宿舍楼" in sk
           and list(sk.keys()) == ["8#宿舍楼"])
    if not ok8:
        bad += 1
    print("\n[位序/合并回归] 8# 家族三条 → 期望合为 1 段 3 条：%s" % ("✓" if ok8 else "<<< FAIL"))
    # 未识别条目不得静默丢弃
    sk2, pend2 = group_by_region(["钢筋隐蔽工程验收", "3#教学楼保温板验收"])
    okp = (len(pend2) == 1 and sum(len(v) for v in sk2.values()) == 1)
    if not okp:
        bad += 1
    print("[不丢弃回归] 1 条未识别 → 期望落待人工确认且不计入段：%s" % ("✓" if okp else "<<< FAIL"))

    # 跨区域拆行回归（10/27 实况：「3号楼4区外架拆除/8#-2外架拆除」分属两区）
    sk3, pend3 = group_by_region(["3号楼4区外架拆除/8#-2外架拆除开始 旁站"])
    okt = (list(sk3.keys()) == ["3#教学楼", "8#宿舍楼"]
           and len(sk3.get("3#教学楼", [])) == 1 and len(sk3.get("8#宿舍楼", [])) == 1
           and not pend3)
    if not okt:
        bad += 1
    print("[跨区域拆行回归] 一行两区 → 期望拆成 2 段各 1 条：%s（%s）" % (
        "✓" if okt else "<<< FAIL", sk3))
    # 同区域不拆（由模型在段内拆 (1)(2)）
    sk4, _ = group_by_region(["8-3# 三楼给水管道打压试验、8-2#六楼给水管道打压试验"])
    oks = (list(sk4.keys()) == ["8#宿舍楼"] and len(sk4["8#宿舍楼"]) == 1)
    if not oks:
        bad += 1
    print("[同区域不拆回归] 两栋同属一段 → 期望合为 1 段 1 条：%s" % ("✓" if oks else "<<< FAIL"))
    # 不可误切：「3#教学楼1、2、4区…」按「、」切出的碎片无楼栋 → 不得拆
    sk5, _ = group_by_region(["3#教学楼1、2、4区顶层保温板及钢筋网片验收"])
    okn = (list(sk5.keys()) == ["3#教学楼"] and len(sk5["3#教学楼"]) == 1)
    if not okn:
        bad += 1
    print("[防误切回归] 「1、2、4区」不得被切开：%s" % ("✓" if okn else "<<< FAIL"))

    print("\n自检：%s（%d 项失败）" % ("全绿" if not bad else "有失败", bad))
    return 1 if bad else 0


def main():
    ap = argparse.ArgumentParser(description="R9 区域预分组器（监理日报 · 现场巡视段）")
    ap.add_argument("day_dir", nargs="?", help="当日目录（含 input.md）")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    ap.add_argument("--selftest", action="store_true", help="回归自检（全绿退出码 0）")
    args = ap.parse_args()

    if args.selftest:
        return _selftest()
    if not args.day_dir:
        ap.print_help()
        return 2
    res = build_skeleton(args.day_dir)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=1))
        return 0
    print("条目总数 %d → 已归段 %d，待人工确认 %d" % (
        res["条目总数"], res["已归段"], len(res["待人工确认"])))
    print("-" * 60)
    for name, items in res["区域预分组"].items():
        print("%s（%d 条）" % (name, len(items)))
        for it in items:
            print("    · " + it)
    if res["待人工确认"]:
        print("-" * 60)
        print("待人工确认（不得静默丢弃）：")
        for p in res["待人工确认"]:
            print("    ? %s  ← %s" % (p["原文"], p["原因"]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
