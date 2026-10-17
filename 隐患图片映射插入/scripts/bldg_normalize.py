# -*- coding: utf-8 -*-
"""
隐患图片映射插入 · 楼栋名归一化 —— **单一真源**

为什么存在（2026-10-09 D1 建立）
--------------------------------
「楼栋名归一化」原先在 3 处各写一份、口径互不一致：
  ① `隐患图片映射插入/scripts/scan_pics.py`   —— 下游匹配用（图片名 → 楼栋）
  ② `微信隐患图片清洗/scripts/隐患图片清洗.py` —— 上游产出文件名时归一
  ③ `安全隐患清单流水线-10月版/scripts/gate_deliver.py::order_key` —— 块标题排序键（语义不同，**保持不动**）
① ② 口径差异导致：上游产出的文件名下游读不出楼栋 → 图片落「_待补全.json」白等人工。
本模块 = ① 的**唯一实现**。其他文件一律 `from bldg_normalize import ...`，不得再抄一份。

禁读图（唯一真源 = `监理日志日常流水线/§0启动契约.md` 判例 C-23）
--------------------------------------------------------------
本模块**只做文字归一**，不读图、不 OCR、不调多模态。

2026-10-09 相对旧内联实现的**已修缺口**（实测取证）
--------------------------------------------------
  1. 中文「八」+ 8-家族：`八-1号楼` / `八-一号楼` → `8-1`
     （旧版 token 正则第一分支写死字面 `8` → 全军覆没）
  2. 破折号变体：`8－1`(全角 U+FF0D) / `8—1`(em U+2014) / `8–1`(en U+2013) /
     `8−1`(minus U+2212) / `8-1`(ASCII) → 统一 `8-1`
     （旧版 token 正则**能**抓全角 `－`，但 `BLDG_ALIAS` 只登记了 ASCII `-`
       → 同一文件内自相矛盾：抓得到、归一化不了）
  3. `其他` → `室外及其他区域`
     （旧版 `BLDG_ALIAS` 有该别名，但 token 正则抓不到 → **死别名**）
  4. `8-2三楼临边` 不再误判为「多楼栋歧义」
     （旧版把楼层「三楼」也认成 `3#` 楼 → `multi_bldg=True` → 白送人工）
  5. 承包商外部编号 `1#/2#/4#/7#` 与歧义 `8#` → 给出**可操作提示**，不自动改归属

用法
----
    # 查表（人用）
    python bldg_normalize.py "五号楼西侧下水井未盖.jpg"
    python bldg_normalize.py --list
    # 回归自检（CI 用；全绿退出码 0）
    python bldg_normalize.py --selftest

    # 代码用
    from bldg_normalize import normalize_building, extract_building
    bldg = normalize_building('五号楼')          # '5#'
    first, tokens, notes = extract_building('8-2三楼临边.jpg')   # ('8-2', ['8-2'], [])
"""
import argparse
import json
import re
import sys
import unicodedata

# ---------------------------------------------------------------------------
# 合法枚举（与 `§0启动契约.md` C-01 一致）
# ---------------------------------------------------------------------------
# 清单明细块实际存在的楼栋（封面行序，用户 2026-08-12 确认）
COVER_ORDER = ['3#', '5#', '8-1', '8-2', '8-3', '8-4', '8-5',
               '6#', '9#', '室外及其他区域']
# 识别层合法枚举 = 封面行序 + 11#（§0 枚举含 11#配电房，但清单无独立块 → 需人工定向）
LEGAL_ENUM = COVER_ORDER + ['11#']
# 清单无独立块、须人工定向的区域名（`地下室-1-闭合.jpg` 类）
REGION_ONLY = ['地下室', '屋面', '屋顶', '基坑', '外架']

# 承包商内部编号 → 监理清单楼栋（用户 2026-09-08 确认的映射表）
EXTERNAL_MAP = {
    '1': '5#（1#楼＝实验楼 → 5#综合楼）',
    '2': '3#（2#楼＝高一教学楼 → 3#教学楼）',
    '4': '3#（4#楼＝高二教学楼 → 3#教学楼）',
    '7': '6#/9#（7#楼＝第二食堂 → 6#及9#楼地下室）',
}

# 向后兼容：`fill_content.py` 仍 `from scan_pics import BLDG_ALIAS`
# （2026-08-14 起用于楼栋归一；此处保留同名导出，值扩充至新形态）
BLDG_ALIAS = {
    # —— 单楼栋（阿拉伯 + 中文）——
    '3#楼': '3#', '3号楼': '3#', '3#': '3#', '3号': '3#', '3栋': '3#',
    '5#楼': '5#', '5号楼': '5#', '5#': '5#', '5号': '5#', '5栋': '5#',
    '6#楼': '6#', '6号楼': '6#', '6#': '6#', '6号': '6#', '6栋': '6#',
    '9#楼': '9#', '9号楼': '9#', '9#': '9#', '9号': '9#', '9栋': '9#',
    '11#楼': '11#', '11#': '11#', '11号': '11#', '11号楼': '11#',
    # —— 8-家族（阿拉伯 + 中文）——
    **{f'8-{d}号楼': f'8-{d}' for d in '12345'},
    **{f'8-{d}#楼': f'8-{d}' for d in '12345'},
    **{f'8-{d}#': f'8-{d}' for d in '12345'},
    **{f'8-{d}': f'8-{d}' for d in '12345'},
    **{f'8-{c}号楼': f'8-{d}' for c, d in zip('一二三四五', '12345')},
    **{f'8-{c}': f'8-{d}' for c, d in zip('一二三四五', '12345')},
    # —— 区域 ——
    '运动场': '室外及其他区域', '室外': '室外及其他区域',
    '室外区域': '室外及其他区域', '室外工程': '室外及其他区域',
    '室外及其他区域': '室外及其他区域', '其他': '室外及其他区域',
}

CN2AR = {'一': '1', '二': '2', '三': '3', '四': '4', '五': '5',
         '六': '6', '七': '7', '八': '8', '九': '9'}
CN_DIGIT = '一二三四五六七八九'
# 折半角后仍未统一的破折号（NFKC 不管这些）
_DASH_TAIL = {
    '\u2010': '-', '\u2011': '-', '\u2012': '-', '\u2013': '-',
    '\u2014': '-', '\u2015': '-', '\u2212': '-', '\u30fc': '-',
}

# 识别正则：直接兼容**中文数字与阿拉伯数字**（不做全局 CN→AR 预转换，
# 以免污染 kw / 描述文本的语义）。
#   p11    : 11# 配电房（须排在 ext 之前，否则 "11#" 会被 ext 当成 "1#"）
#   dorm   : 8-1 ~ 8-5（首字符兼容「8」与「八」；可带后缀）
#   strong : 3#/5#/6#/9# 及「N号楼/N号/N栋」（明确是楼栋，非楼层）
#   weak   : 裸「N楼」——可能是楼层（三楼），仅在没有其他楼栋时采纳
#   ext    : 外部编号形态「N号楼/N#」（N ∈ 1,2,4,7）→ 只给提示
#   area   : 区域名
#
# ⚠ 两套实例（同一构造器）：
#   `BLDG_RE`    —— 供 fold() 之后的串使用（全角已半角，故只认 `#` 与 `-`）
#   `_STRIP_RE`  —— 供**原文**直接清洗用（须容忍全角 `＃` 与各类破折号），
#                   且**绝不做 NFKC 折叠**：kw 是拿去和清单描述做文本对齐的，
#                   折叠会把全角「，」变成 ASCII「,」，污染 kw（2026-10-09 实测）。
_B = rf'[{CN_DIGIT}1-5]'
_S = rf'[{CN_DIGIT}3569]'
_E = rf'[{CN_DIGIT}1247]'


def _build_bldg_re(marker: str, dash: str) -> re.Pattern:
    return re.compile(
        rf'(?P<p11>11(?:{marker}|号楼|号|楼|栋)?)'
        rf'|(?P<dorm>[8八]{dash}?{_B}(?:{marker}|号楼|号|楼|栋)?)'
        rf'|(?P<strong>{_S}(?:{marker}|号楼|号|栋))'
        rf'|(?P<weak>{_S}楼)'
        rf'|(?P<ext>{_E}(?:{marker}|号楼))'
        rf'|(?P<area>运动场|室外|其他)'
    )


BLDG_RE = _build_bldg_re('#', '-')
_STRIP_RE = _build_bldg_re('[#＃]', r'[-\uff0d\u2010-\u2015\u2212]')


# ---------------------------------------------------------------------------
# 基础归一
# ---------------------------------------------------------------------------
def fold(s: str) -> str:
    """全角→半角（NFKC）+ 各类破折号统一为 '-' + 去空白。"""
    if not s:
        return ''
    s = unicodedata.normalize('NFKC', s)
    for a, b in _DASH_TAIL.items():
        if a in s:
            s = s.replace(a, b)
    return re.sub(r'[　\s]+', '', s)


def normalize_building(raw: str) -> str:
    """单个楼栋 token（或整段文字）→ 合法枚举；失败返回 ''（**不猜**）。"""
    if not raw:
        return ''
    k = fold(raw)
    if '运动场' in k or '室外' in k or k.startswith('其他'):
        return '室外及其他区域'
    k = ''.join(CN2AR.get(c, c) for c in k)
    m = re.match(r'^8-?([1-5])', k)
    if m:
        return '8-' + m.group(1)
    m = re.match(r'^(11)(?:#|号楼|号|楼|栋)?', k)
    if m:
        return '11#'
    m = re.match(r'^([3569])(?:#|号楼|号|楼|栋)?', k)
    if m:
        return m.group(1) + '#'
    return ''


def is_region_only(raw: str) -> bool:
    """是否「区域名」而非楼栋（地下室/屋面/基坑/外架）→ 须人工定向。"""
    k = fold(raw)
    return any(r in k for r in REGION_ONLY)


# ---------------------------------------------------------------------------
# 文本 → 楼栋（主入口）
# ---------------------------------------------------------------------------
def extract_building(text: str):
    """从文件名/群文字提取楼栋。

    返回 `(首个归一化楼栋, 全部归一化楼栋去重保序, notes)`
      · 首个 = '' 表示未识别 → 调用方应落【待填】/ 待补全（**禁读图兜底**）
      · notes = 可操作提示（外部编号、歧义 8#、区域名、裸「N楼」歧义）

    规则要点：
      · 「强形态」（含 # / 号楼 / 号 / 栋，或 8-N）优先；
        一旦有强形态，**裸「N楼」一律视为楼层丢弃**（修 8-2三楼 → 误判多楼栋）。
      · 只有全文找不到强形态时，才把裸「N楼」当楼栋（保旧行为 五楼→5#）。
    """
    if not text:
        return '', [], []
    t = fold(text)
    strong, weak, ext_seen, area_seen = [], [], [], []
    for m in BLDG_RE.finditer(t):
        raw = m.group(0)
        if m.group('weak'):
            weak.append(raw)
        elif m.group('ext'):
            ext_seen.append(raw)
        elif m.group('area'):
            area_seen.append(raw)
        else:
            strong.append(raw)

    tokens = []
    for raw in strong:
        n = normalize_building(raw)
        if n and n not in tokens:
            tokens.append(n)
    for raw in area_seen:
        n = normalize_building(raw)
        if n and n not in tokens:
            tokens.append(n)
    used_weak = False
    if not tokens:
        for raw in weak:
            n = normalize_building(raw)
            if n and n not in tokens:
                tokens.append(n)
                used_weak = True

    # ---- notes：只给「有动作可做」的提示 ----
    notes = []
    for raw in ext_seen:
        d = re.match(r'^([1247])', ''.join(CN2AR.get(c, c) for c in raw))
        if d and d.group(1) in EXTERNAL_MAP and not tokens:
            notes.append(f'外部编号「{raw}」：承包商 {raw} → {EXTERNAL_MAP[d.group(1)]}，请人工确认后改名')
    if not tokens:
        k = ''.join(CN2AR.get(c, c) for c in t)
        if re.search(r'^8(?:#|号楼|号|楼|栋)', k):
            notes.append('「8#」在清单中拆分为 8-1~8-5，需人工指定具体栋')
        if is_region_only(t):
            notes.append(f'「区域名」不在楼栋枚举内：{t} → 须按区域归属手工定向')
    if used_weak:
        notes.append('按楼栋解释裸「N楼」；若实为楼层，请把文件名改写成「N层」以免歧义')
    return (tokens[0] if tokens else ''), tokens, notes


# 向后兼容别名（旧函数名，返回 2 元组）
def extract_building_from_text(text: str):
    first, tokens, _notes = extract_building(text)
    return first, tokens


def strip_building_tokens(text: str) -> str:
    """删除文本中的楼栋表达式（含中文数字/全角形态），返回剩余文本。

    供 `extract_kw` 清洗关键字用 —— 语义等价于旧的 `BLDG_TOKEN_RE.sub(' ', ...)`，
    并额外覆盖「八-一号楼」「11#」等旧正则漏掉的形态。

    ⚠ **不做 NFKC / 不折叠标点**：kw 之后要与清单描述做文本对齐，
       折叠会把全角「，」变成 ASCII「,」，污染 kw。
    """
    if not text:
        return ''
    return _STRIP_RE.sub(' ', text)


def hint_for_filename(filename: str):
    """给 scan/match 阶段用：未识别楼栋时的可操作提示文本（禁读图）。"""
    first, tokens, notes = extract_building(filename)
    if first:
        return ''
    if notes:
        return '；'.join(notes)
    return '文件名未识别楼栋，需人工指定（禁读图）'


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
_GAP_CASES = [
    # (输入, 期望归一化)   —— 2026-10-09 D1 修复项
    ('八-1号楼', '8-1'),
    ('八-一号楼', '8-1'),
    ('八-2三层', '8-2'),
    ('8\uff0d1', '8-1'),      # 全角 －
    ('8\u20141', '8-1'),      # em dash
    ('8\u20131', '8-1'),      # en dash
    ('8\u22121', '8-1'),      # minus sign
    ('其他', '室外及其他区域'),
    ('运动场', '室外及其他区域'),
    ('五号楼西侧下水井未盖', '5#'),
    ('五楼', '5#'),           # 旧行为保留
    ('11#配电房', '11#'),
    ('8-2三楼临边', '8-2'),   # 不得误判多楼栋
    ('8#', ''),               # 歧义 → 不猜
    ('7号楼', ''),            # 外部编号 → 不猜
]


def _selftest() -> int:
    bad = 0
    print('%-22s %-16s %-16s %s' % ('输入', '期望', '实得', 'tokens'))
    print('-' * 74)
    for src, want in _GAP_CASES:
        got, toks, notes = extract_building(src)
        ok = (got == want)
        if not ok:
            bad += 1
        print('%-22s %-16s %-16s %s%s' % (src, want or '(空)', got or '(空)', toks,
                                          '' if ok else '   <<< FAIL'))
    # 多楼栋歧义回归
    multi = extract_building('8-2三楼临边')[1]
    if len(multi) != 1:
        print('FAIL 多楼栋误判: 8-2三楼临边 → %s' % multi)
        bad += 1
    # 区域名提示回归
    if not extract_building('地下室-1-闭合.jpg')[2]:
        print('FAIL 区域名未给提示: 地下室-1-闭合.jpg')
        bad += 1
    print()
    print('自检：%s（%d 项失败）' % ('全绿' if bad == 0 else '有失败', bad))
    return 1 if bad else 0


def main():
    ap = argparse.ArgumentParser(description='楼栋名归一化 · 单一真源')
    ap.add_argument('text', nargs='?', help='文件名或文字，如「五号楼西侧下水井未盖.jpg」')
    ap.add_argument('--list', action='store_true', help='打印合法枚举与外部编号映射表')
    ap.add_argument('--selftest', action='store_true', help='回归自检（全绿退出码 0）')
    ap.add_argument('--json', action='store_true', help='JSON 输出')
    args = ap.parse_args()

    if args.selftest:
        return _selftest()
    if args.list:
        out = {'合法枚举': LEGAL_ENUM, '区域名(须人工定向)': REGION_ONLY,
               '外部编号映射': EXTERNAL_MAP}
        print(json.dumps(out, ensure_ascii=False, indent=2))
        return 0
    if not args.text:
        ap.print_help()
        return 2
    first, tokens, notes = extract_building(args.text)
    res = {'input': args.text, 'bldg': first, 'tokens': tokens, 'notes': notes}
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(f'归一化楼栋: {first or "(未识别 → 落待补全/【待填】)"}')
        print(f'全部 token : {tokens}')
        if notes:
            print('提示       :')
            for n in notes:
                print(f'  · {n}')
    return 0 if first else 1


if __name__ == '__main__':
    sys.exit(main())
