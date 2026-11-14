#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
隐患图片映射插入 · Step3 写入（写副本，不动源档）

职责：
  1. 复制源档 → .process/run/_工作.docx
  2. 跨天 MD5 去重（pic_seen.json 累计库）
  3. 把 _match.json 的图片插入对应 (块,行) 的 col3
  4. _待补全.json 中可自动处理的：
       no_free_row → 该块末尾新增行并插图（接续序号）
       no_block    → 按固定楼栋顺序新增整表（克隆块 3 段+表头+1 空行）并插图
  5. 删除空块：模板有块但该楼栋当日无图片且块内无有效内容（旧图保留不删）
  6. 跨页保护 cantSplit + 表头 tblHeader
  7. 调用 layout_all.py 统一格式（图片 6×5cm + 列宽 + 居中 + 序号重排）
  8. 输出 _工作.docx（收口由 finalize.py 完成）

用法：
    python insert_pics.py DOCX --match <workdir>/_match.json --pending <workdir>/_待补全.json \
        [--pics-dir DIR] [--workdir DIR] [--seen pic_seen.json]
输出：
    <workdir>/_工作.docx
"""
import argparse
import copy
import json
import os
import re
import shutil
import sys

from docx import Document
from docx.shared import Cm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# 与 layout_all.py 一致：图片统一 6×5cm
IMG_W, IMG_H = 6.0, 5.0

# 固定楼栋顺序（与封面表0 行序一致）
BUILDING_ORDER = ['3#', '5#', '8-1', '8-2', '8-3', '8-4', '8-5', '6#', '9#', '室外及其他区域']

# 排版脚本位于同级 skill（动态推导，避免路径漂移；勿硬编码机器路径）
SKILL_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LAYOUT_ALL = os.path.join(os.path.dirname(SKILL_ROOT), '安全隐患排版修改', 'layout_all.py')


def load_json(p):
    with open(p, 'r', encoding='utf-8') as f:
        return json.load(f)


def save_json(obj, p):
    with open(p, 'w', encoding='utf-8') as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def load_seen(path):
    if path and os.path.exists(path):
        try:
            data = load_json(path)
            # 兼容旧格式：{md5: filename} → 升级为 {md5: {filename, ...}}
            migrated = False
            for k, v in list(data.items()):
                if isinstance(v, str):
                    data[k] = {'filename': v, 'docx': None, 'block': None,
                               'row': None, 'date': None, 'legacy': True}
                    migrated = True
            if migrated:
                save_json(data, path)
            return data
        except Exception:
            return {}
    return {}


def seen_mark(seen, pic, docx_path, block_name=None, row_idx=None, col=None):
    """写 seen 落点：{md5: {filename, docx, block, row, col, date}}（2026-08-13 落点追踪升级）。
    记录插入的目标文件与位置，供完整性对账验证「有记录但清单无图」的漏加。
    col: 插入列（3=隐患图片，5=整改后照片）"""
    import datetime
    seen[pic['md5']] = {
        'filename': pic['filename'],
        'docx': os.path.abspath(docx_path) if docx_path else None,
        'block': block_name,
        'row': row_idx,
        'col': col,
        'date': datetime.date.today().isoformat(),
        'legacy': False,
    }


# ---------------------------------------------------------------------------
# 图片插入
# ---------------------------------------------------------------------------
def insert_image_into_cell(cell, img_path):
    """非破坏式插图（2026-08-15）：单元格已有图则跳过，保留手工/既有图，不再覆盖。

    返回 True=已插入，False=已有图跳过。统一 6×5cm。
    目的：手动 Ctrl+V 贴进 Word 的整改图不再被 pipeline 清空重插刷掉。"""
    if cell._tc.findall('.//' + qn('w:drawing')):
        return False
    # 清空段落文本 run（保留第一个段落）——此时无 drawing，可安全清文本
    first_p = cell.paragraphs[0]
    for r in list(first_p.runs):
        r._element.getparent().remove(r._element)
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    # 插入新图
    run = first_p.add_run()
    run.add_picture(img_path, width=Cm(IMG_W), height=Cm(IMG_H))
    # 居中
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    first_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    return True


# ---------------------------------------------------------------------------
# 行操作
# ---------------------------------------------------------------------------
def clear_cell_content(cell):
    """清空单元格文本与图片，保留段落骨架。"""
    for d in cell._tc.findall('.//' + qn('w:drawing')):
        d.getparent().remove(d)
    first_p = cell.paragraphs[0]
    for r in list(first_p.runs):
        r._element.getparent().remove(r._element)
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def _is_header_row(tr):
    """该行是否带表头标记 w:tblHeader。"""
    trPr = tr.find(qn('w:trPr'))
    return trPr is not None and trPr.find(qn('w:tblHeader')) is not None


def header_fills(table):
    """表头行(ri=0)的填充色集合，排除白/auto/none（用于识别表头底纹色）。"""
    fills = set()
    for tc in table.rows[0]._tr.findall(qn('w:tc')):
        tcPr = tc.find(qn('w:tcPr'))
        if tcPr is None:
            continue
        shd = tcPr.find(qn('w:shd'))
        if shd is not None:
            f = (shd.get(qn('w:fill')) or '').upper()
            if f and f not in ('AUTO', 'FFFFFF', 'NONE'):
                fills.add(f)
    return fills


def strip_header_artifacts(tr, head_fills=None):
    """清除数据行上误继承的表头残留（2026-10-13 新增）。

    根因：跨日去重把某块数据行删空后，该块只剩表头行 → clone_data_row 克隆到
    表头 → 新数据行整行继承 ① tcPr/w:shd 表头填充色(如 1F4E79) ② trPr/w:tblHeader
    重复表头标记 → 行底纹与表头同色无法阅读、跨页时该行被当作重复表头。

    head_fills=None → 删除行内全部 shd（确认克隆自表头行时用）；
    head_fills=集合 → 仅删除 fill ∈ 集合 的 shd（保守，保留自定义白底）。
    无论何种模式，均移除 trPr/w:tblHeader。
    返回 (删除的 shd 数, 是否移除 tblHeader)。
    """
    n = 0
    for tc in tr.findall(qn('w:tc')):
        tcPr = tc.find(qn('w:tcPr'))
        if tcPr is None:
            continue
        shd = tcPr.find(qn('w:shd'))
        if shd is not None:
            f = (shd.get(qn('w:fill')) or '').upper()
            if head_fills is None or f in head_fills:
                tcPr.remove(shd)
                n += 1
    h = 0
    trPr = tr.find(qn('w:trPr'))
    if trPr is not None:
        th = trPr.find(qn('w:tblHeader'))
        if th is not None:
            trPr.remove(th)
            h = 1
    return n, h


def clone_data_row(table, src_row_idx):
    """深拷贝指定数据行，插入到表格末尾。返回新行 tr 元素。

    若克隆源为「表头行」（该块已无数据行、只能克隆表头）→ 立即剥离新行
    的表头残留（底纹 + tblHeader），避免数据行与表头同底色 / 被当重复表头。
    """
    src_tr = table.rows[src_row_idx]._tr
    new_tr = copy.deepcopy(src_tr)
    if _is_header_row(src_tr):
        strip_header_artifacts(new_tr, head_fills=None)
    table._tbl.append(new_tr)
    return new_tr


def max_seq_in_table(table):
    """该块表格现有最大序号（int）。"""
    seqs = []
    for ri in range(1, len(table.rows)):
        txt = table.rows[ri].cells[0].text.strip()
        m = re.search(r'\d+', txt)
        if m:
            seqs.append(int(m.group()))
    return max(seqs) if seqs else 0


def set_cell_text_simple(cell, text, center=False):
    """写文本到单元格（不清图片——仅用于 col0/col1/col2/col4）。"""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    first_p = cell.paragraphs[0]
    for r in list(first_p.runs):
        r._element.getparent().remove(r._element)
    for extra in cell.paragraphs[1:]:
        if extra._p.findall('.//' + qn('w:drawing')):
            continue
        extra._p.getparent().remove(extra._p)
    run = first_p.add_run(text)
    # 2026-10-17 G5 修复（v2.0 分支，2026-11-14 回灌）：此前只建 run 不设字体
    # → 新增行 col0/col1 无显式字体，review_pics 报 font_style_bad。
    # 现与正文口径统一：宋体 小四 12pt（sz=24 半磅）。
    from docx.oxml import OxmlElement
    from docx.shared import Pt
    run.font.name = '宋体'
    run.font.size = Pt(12)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    for _attr in ('w:ascii', 'w:hAnsi', 'w:eastAsia'):
        rFonts.set(qn(_attr), '宋体')
    _sz = rPr.find(qn('w:sz'))
    if _sz is None:
        _sz = OxmlElement('w:sz')
        rPr.append(_sz)
    _sz.set(qn('w:val'), '24')
    if center:
        first_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


# ---------------------------------------------------------------------------
# 块操作（3 段标题 + 1 表）
# ---------------------------------------------------------------------------
def find_block_elements(doc, block_name):
    """
    定位楼栋块：从"楼栋：X"段落开始，含后续 2 段 + 1 表。
    返回 (start_p_el, [p1, p2, p3], tbl_el) 或 None。
    """
    body = doc.element.body
    children = list(body)
    for i, el in enumerate(children):
        if el.tag != qn('w:p'):
            continue
        from docx.text.paragraph import Paragraph
        p = Paragraph(el, doc)
        t = p.text.strip()
        if t.startswith('楼栋：'):
            # 2026-09-07 修复：必须比对楼栋名（曾因不比对导致删块/定位命中第一个块，
            # 目标块非首个时误删他块——8.7 实证 5# 块被误删）。不匹配则继续扫描。
            m_name = re.search(r'楼栋：([^\s　]+)', t)
            if m_name and normalize_bldg_name(m_name.group(1)) != normalize_bldg_name(block_name):
                continue
            # 块起点：该段落之前的"安全隐患巡查整改销项清单"标题段 + 项目段
            # 完整块 = [标题段, 项目段, 楼栋段, 表]
            title_el = None
            proj_el = None
            # 向前找标题段（最多 3 段）
            j = i - 1
            while j >= 0 and j >= i - 3:
                prev = children[j]
                if prev.tag == qn('w:p'):
                    from docx.text.paragraph import Paragraph as PP
                    pt = PP(prev, doc).text.strip()
                    if pt == '安全隐患巡查整改销项清单' and title_el is None:
                        title_el = prev
                    elif pt.startswith('项目：') and proj_el is None:
                        proj_el = prev
                    if title_el is not None and proj_el is not None:
                        break
                j -= 1
            # 向后找表（最多 3 个元素）
            tbl_el = None
            j = i + 1
            while j < len(children) and j <= i + 3:
                nxt = children[j]
                if nxt.tag == qn('w:tbl'):
                    tbl_el = nxt
                    break
                j += 1
            if tbl_el is not None:
                return (title_el if title_el else children[i - 1], [title_el or children[i - 1], proj_el, el], tbl_el)
    return None


def block_order_index(bldg):
    """归一化楼栋 → 固定顺序下标；未知 → 放最后。"""
    if bldg in BUILDING_ORDER:
        return BUILDING_ORDER.index(bldg)
    return len(BUILDING_ORDER)


def find_block_start(lead_el, doc):
    """
    从楼栋段（lead_el）往前找块首（标题段/项目段中最靠前的一个）。
    块结构固定为：标题段 + 项目段 + 楼栋段 + 表。
    """
    body = doc.element.body
    children = list(body)
    idx = children.index(lead_el)
    start = idx
    for j in range(idx - 1, max(-1, idx - 4), -1):
        el = children[j]
        if el.tag != qn('w:p'):
            break
        from docx.text.paragraph import Paragraph
        t = Paragraph(el, doc).text.strip()
        if t == '安全隐患巡查整改销项清单' or t.startswith('项目：'):
            start = j
        else:
            break
    return children[start]


def insert_new_block(doc, anchor_bldg, new_bldg, date_str):
    """
    克隆现有块（优先克隆 anchor_bldg 所在块）生成 new_bldg 的完整块，
    插入到固定顺序正确位置（new_bldg 的顺序槽位）。
    返回新块表格对象。
    """
    # 1. 找克隆源：优先 anchor_bldg 的块；若该块已被跨日去重删空（仅剩表头行），
    #    改选「当前仍含数据行的最近块」（2026-10-14 修复：原硬编码 '8-1' 在 8-1 被删空时
    #    克隆出只有表头的新表 → 下游 t.rows[1] 抛 IndexError）。
    # 旧代码先做了两轮绕路遍历（一空循环 + 一次 break），此处合并为单次收集。
    body = doc.element.body
    children = list(body)

    def _tbl_after(idx):
        for j in range(idx + 1, min(idx + 4, len(children))):
            if children[j].tag == qn('w:tbl'):
                return children[j]
        return None

    from docx.table import Table as _Tbl
    blocks = []          # [(norm_name, para_el, tbl_el, n_rows)]
    for i, el in enumerate(children):
        if el.tag != qn('w:p'):
            continue
        from docx.text.paragraph import Paragraph
        t = Paragraph(el, doc).text.strip()
        if t.startswith('楼栋：'):
            nm = re.search(r'楼栋：([^\s　]+)', t)
            if not nm:
                continue
            tb = _tbl_after(i)
            if tb is None:
                continue
            try:
                n_rows = len(_Tbl(tb, doc).rows)
            except Exception:
                n_rows = 0
            blocks.append((normalize_bldg_name(nm.group(1)), el, tb, n_rows))

    anchor_el = None
    anchor_tbl = None
    # ① 目标锚块且含数据行
    for nm, pel, tbl, n in blocks:
        if nm == anchor_bldg and n >= 2:
            anchor_el, anchor_tbl = pel, tbl
            break
    # ② 任一含数据行的块（就近取首个）
    if anchor_tbl is None:
        for nm, pel, tbl, n in blocks:
            if n >= 2:
                anchor_el, anchor_tbl = pel, tbl
                print(f'[insert_new_block] 锚块 {anchor_bldg} 无数据行 → 改选含数据行的块 {nm}')
                break
    # ③ 全部被删空：仍用目标锚块（第 5 步会强制补齐 1 个干净数据行）
    if anchor_tbl is None:
        for nm, pel, tbl, n in blocks:
            if nm == anchor_bldg:
                anchor_el, anchor_tbl = pel, tbl
                break
    if anchor_tbl is None and blocks:
        anchor_el, anchor_tbl = blocks[0][1], blocks[0][2]
    if anchor_tbl is None:
        # 兜底：取第一个明细表
        anchor_tbl = doc.tables[1]._tbl

    # 2. 找到该块边界：锚块表向前收集 3 段（标题段/项目段/楼栋段）
    body_children = list(body)
    idx_tbl = body_children.index(anchor_tbl)
    # 向前收集 3 段
    paras = []
    j = idx_tbl - 1
    while j >= 0 and len(paras) < 3:
        if body_children[j].tag == qn('w:p'):
            paras.append(body_children[j])
        j -= 1
    paras.reverse()
    if len(paras) < 3:
        # 防呆：用表前所有段落
        paras = [e for e in body_children[:idx_tbl] if e.tag == qn('w:p')][-3:]
    block_paras = paras

    # 3. 深拷贝整块（3 段 + 表 + 块尾换页段）
    new_paras = [copy.deepcopy(p) for p in block_paras]
    new_tbl = copy.deepcopy(anchor_tbl)
    # 块尾换页段：锚块表后的空段（含 br type=page），保证新块独立一页（问题1修复）
    new_pagebreak_p = None
    j = idx_tbl + 1
    if j < len(body_children) and body_children[j].tag == qn('w:p'):
        from docx.text.paragraph import Paragraph as PP2
        pgb = PP2(body_children[j], doc)
        has_page_br = any(b.get(qn('w:type')) == 'page' for b in body_children[j].findall('.//' + qn('w:br')))
        if has_page_br and not pgb.text.strip():
            new_pagebreak_p = copy.deepcopy(body_children[j])

    # 4. 改楼栋名（楼栋段）+ 日期
    for np in new_paras:
        from docx.text.paragraph import Paragraph
        p = Paragraph(np, doc)
        txt = p.text
        if txt.startswith('楼栋：'):
            new_txt = re.sub(r'楼栋：[^\s　]+', f'楼栋：{new_bldg}', txt)
            if date_str:
                new_txt = re.sub(r'日期：[^\s　]+', f'日期：{date_str}', new_txt)
            # 清空重写
            for r in list(p.runs):
                r._element.getparent().remove(r._element)
            p.add_run(new_txt)

    # 5. 清空新表数据行（保留表头 + 1 个空数据行）
    from docx.table import Table
    t = Table(new_tbl, doc)
    # 删除多余数据行，只留表头 + 第 1 个数据行
    while len(t.rows) > 2:
        t._tbl.remove(t.rows[-1]._tr)
    # ★ 2026-10-14 修复：锚块数据行被跨日去重删空时，克隆源可能「仅剩表头行」→
    #   必须强制补齐 1 个干净数据行，否则下游 t.rows[1] 抛 list index out of range。
    if len(t.rows) < 2:
        t._tbl.append(copy.deepcopy(t.rows[0]._tr))
        print('[insert_new_block] 锚块仅剩表头行 → 已强制补齐 1 个干净数据行')
    if len(t.rows) >= 2:
        # 表头残留清理：数据行不得继承表头底纹色 / tblHeader 重复表头标记（2026-10-13）
        strip_header_artifacts(t.rows[1]._tr, head_fills=header_fills(t))
        for ci in range(6):
            if ci in (0,):
                set_cell_text_simple(t.rows[1].cells[ci], '', center=True)
            elif ci in (1, 2, 4):
                clear_cell_content(t.rows[1].cells[ci])
            elif ci in (3, 5):
                clear_cell_content(t.rows[1].cells[ci])

    # 6. 插入到固定顺序位置：找 new_bldg 顺序槽位，插到该槽位首个块之前
    new_order = block_order_index(new_bldg)
    insert_before = None
    for i, el in enumerate(list(body)):
        if el.tag == qn('w:p'):
            from docx.text.paragraph import Paragraph
            p_el = Paragraph(el, doc)
            p_text = p_el.text.strip()
            if p_text.startswith('楼栋：'):
                name_m = re.search(r'楼栋：([^\s　]+)', p_text)
                if name_m:
                    exist_bldg = normalize_bldg_name(name_m.group(1))
                    if block_order_index(exist_bldg) > new_order:
                        insert_before = find_block_start(el, doc)  # 插到目标块块首前
                        break
    # 插入顺序：标题段 → 项目段 → 楼栋段 → 表 → 块尾换页段
    # addprevious 保持调用顺序（实测确认），故段落正序遍历，表最后插
    if insert_before is not None:
        for np in new_paras:
            insert_before.addprevious(np)
        insert_before.addprevious(new_tbl)
        if new_pagebreak_p is not None:
            insert_before.addprevious(new_pagebreak_p)
    else:
        # 追加到 body 末尾
        for np in new_paras:
            body.append(np)
        body.append(new_tbl)
        if new_pagebreak_p is not None:
            body.append(new_pagebreak_p)
    return t


def normalize_bldg_name(name: str) -> str:
    """块名（如 8-1号楼/运动场）→ 归一化楼栋。"""
    n = name.strip()
    if n == '运动场' or '室外' in n:
        return '室外及其他区域'
    m = re.search(r'8\s*-\s*([1-5])', n)
    if m:
        return f'8-{m.group(1)}'
    m = re.search(r'([3-9])\s*[#＃]?\s*号?\s*楼?', n)
    if m:
        return f'{m.group(1)}#'
    return n


def _infer_date_from_path(src: str) -> str:
    """从文件名解析清单日期：兼容 08.12 / 8月12日 / 2026年8月12日 格式。
    返回 '2026年8月12日' 或 ''。"""
    import datetime as _dt
    base = os.path.basename(src)
    m = re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})日', base)
    if m:
        return f'{int(m.group(1))}年{int(m.group(2))}月{int(m.group(3))}日'
    m = re.search(r'(\d{1,2})[.月](\d{1,2})', base)
    if m:
        # 清单文件名如 08.12 → 当年（若月份>当前月则视为去年）
        now = _dt.date.today()
        mon, day = int(m.group(1)), int(m.group(2))
        year = now.year
        if (mon, day) > (now.month, now.day):
            year -= 1
        return f'{year}年{mon}月{day}日'
    return ''


def _replace_text_in_cell(cell, old_sub, new_sub):
    """单元格内文本替换（old_sub→new_sub），保留格式。"""
    for p in cell.paragraphs:
        for r in p.runs:
            if old_sub and old_sub in r.text:
                r.text = r.text.replace(old_sub, new_sub)
            elif not old_sub:
                # 无旧值：按日期正则替换（巡查日期等场景）
                m = re.search(r'(\d{4}年\d{1,2}月\d{1,2}日)', r.text)
                if m:
                    r.text = r.text.replace(m.group(1), new_sub)
    # 处理文本分散在多个 run 的情况：合并重写
    full = ''.join(r.text for p in cell.paragraphs for r in p.runs)
    if old_sub and old_sub in full:
        # run 级替换未覆盖（跨 run），逐 run 清空后重写第一段
        first_p = cell.paragraphs[0]
        for p in cell.paragraphs:
            for r in p.runs:
                r.text = ''
        if first_p.runs:
            first_p.runs[0].text = full.replace(old_sub, new_sub)


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx', help='源模板 docx（只读，不覆盖）；--append 时为已含 col3 的工作件')
    ap.add_argument('--match', required=True, help='_match.json 路径')
    ap.add_argument('--pending', required=True, help='_待补全.json 路径')
    ap.add_argument('--match-after', default=None, help='_match_after.json 路径（整改后图配对 col5；提供则插 col5）')
    ap.add_argument('--append', action='store_true',
                    help='追加模式：不复制源档，直接打开传入 docx 插 col5（after 阶段用，幂等不覆盖 col3）')
    ap.add_argument('--pics-dir', default=None, help='图片根目录（用于 no_block 待补全项重扫描；默认从 pic.path 直读）')
    ap.add_argument('--workdir', '-w', default=None, help='中转目录（默认 源目录/.process/run）')
    ap.add_argument('--seen', default=None, help='pic_seen.json 路径（跨天 MD5 累计库，默认 workdir/pic_seen.json）')
    ap.add_argument('--date', default=None, help='清单日期（中文格式，如 2026年8月12日）；默认从文件名推断')
    ap.add_argument('--with-layout', action='store_true',
                    help='插图后立即调 layout_all 排版（默认不排版，排版统一由 respond_change/收口前执行）')
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    workdir = os.path.abspath(args.workdir) if args.workdir else \
        os.path.join(os.path.dirname(src), '.process', 'run')
    os.makedirs(workdir, exist_ok=True)
    seen_path = args.seen or os.path.join(workdir, 'pic_seen.json')
    seen = load_seen(seen_path)
    # 2026-08-21 用户确认：跨日重复照插（今日收到=今日证据），seen 库仅记录历史与对账；
    # 仅同一运行内同 MD5 只插一张（session_seen）。
    session_seen = set()

    # 1. 复制源档 → _工作.docx（append 模式跳过复制，直接用传入工作件）
    if args.append:
        work_docx = src
    else:
        work_docx = os.path.join(workdir, os.path.basename(src).replace('.docx', '_工作.docx'))
        try:
            shutil.copy2(src, work_docx)
        except PermissionError:
            print('[insert_pics] 错误：源文件被占用，请关闭 Word/WPS/预览窗格后重试')
            sys.exit(1)

    matched = load_json(args.match).get('items', [])
    pending = load_json(args.pending)

    doc = Document(work_docx)
    inserted = []
    skipped = []

    # 2. 插入已匹配图片
    for item in matched:
        pic = item['pic']
        if pic['md5'] in session_seen:
            skipped.append({'pic': pic, 'reason': 'same_session_dup', 'msg': 'MD5 已在本次运行中插入，仅插一张'})
            continue
        bi, ri = item['block_idx'], item['row_idx']
        if bi + 1 >= len(doc.tables):
            skipped.append({'pic': pic, 'reason': 'no_table', 'msg': f'块索引越界 {bi}'})
            continue
        table = doc.tables[bi + 1]  # 表0 封面，块从表1 开始
        if ri >= len(table.rows):
            skipped.append({'pic': pic, 'reason': 'no_row', 'msg': f'行索引越界 {ri}'})
            continue
        try:
            if insert_image_into_cell(table.rows[ri].cells[3], pic['path']):
                blk_name = item.get('block_name')
                seen_mark(seen, pic, work_docx, block_name=blk_name, row_idx=ri, col=3)
                session_seen.add(pic['md5'])
                inserted.append(item)
                print(f'[insert_pics] ✓ 插入 {pic["filename"]} → 表{bi+1} 行{ri} col3')
            else:
                blk_name = item.get('block_name')
                seen_mark(seen, pic, work_docx, block_name=blk_name, row_idx=ri, col=3)
                session_seen.add(pic['md5'])
                skipped.append({'pic': pic, 'reason': 'cell_has_img',
                                'msg': f'单元格已有图，跳过（保留既有图，表{bi+1} 行{ri} col3）'})
        except Exception as e:
            skipped.append({'pic': pic, 'reason': 'insert_err', 'msg': str(e)})

    # 3. 处理待补全中可自动项：no_free_row → 新增行；no_block → 新增整表
    # 按楼栋聚合
    pending_by_reason = {}
    for p in pending:
        pending_by_reason.setdefault(p['reason'], []).append(p)

    # 3.1 no_free_row：该块新增行
    for p in pending_by_reason.get('no_free_row', []):
        pic = p['pic']
        if pic['md5'] in session_seen:
            skipped.append({'pic': pic, 'reason': 'same_session_dup', 'msg': 'MD5 已在本次运行中插入，仅插一张'})
            continue
        bldg = pic['bldg']
        # 找该楼栋的表
        target_tbl = None
        for ti in range(1, len(doc.tables)):
            t = doc.tables[ti]
            # 通过表前"楼栋：X"段落判定
            tbl_bldg = ''
            body_children = list(doc.element.body)
            idx = body_children.index(t._tbl)
            for j in range(idx - 1, max(-1, idx - 6), -1):
                if body_children[j].tag == qn('w:p'):
                    from docx.text.paragraph import Paragraph
                    txt = Paragraph(body_children[j], doc).text.strip()
                    if txt.startswith('楼栋：'):
                        nm = re.search(r'楼栋：([^\s　]+)', txt)
                        if nm:
                            tbl_bldg = normalize_bldg_name(nm.group(1))
                        break
            if tbl_bldg == bldg:
                target_tbl = t
                break
        if target_tbl is None:
            skipped.append({'pic': pic, 'reason': 'no_block_found', 'msg': f'楼栋 {bldg} 无表'})
            continue
        try:
            # 克隆最后一行；若该块已被跨日去重删空、仅剩表头行，clone_data_row 会自动剥离表头残留
            last_ri = len(target_tbl.rows) - 1
            clone_data_row(target_tbl, last_ri)
            new_ri = len(target_tbl.rows) - 1
            new_row = target_tbl.rows[new_ri]
            # 清空 col0/2/3/5，col1 填部位（楼栋级），col4 留空
            set_cell_text_simple(new_row.cells[0], str(max_seq_in_table(target_tbl) + 1), center=True)
            clear_cell_content(new_row.cells[2])
            clear_cell_content(new_row.cells[3])
            clear_cell_content(new_row.cells[5])
            # col1 回填楼栋或楼层
            set_cell_text_simple(new_row.cells[1], pic.get('floor') or bldg, center=True)
            # 插入图片
            insert_image_into_cell(new_row.cells[3], pic['path'])
            seen_mark(seen, pic, work_docx, block_name=bldg, row_idx=new_ri, col=3)
            session_seen.add(pic['md5'])
            inserted.append({'pic': pic, 'block_idx': ti - 1, 'row_idx': new_ri, 'block_name': bldg,
                             'checks': {'note': '新增行'}})
            print(f'[insert_pics] ✓ 新增行 {pic["filename"]} → {bldg} 表{ti} 行{new_ri}')
        except Exception as e:
            skipped.append({'pic': pic, 'reason': 'addrow_err', 'msg': str(e)})

    # 3.2 no_block：新增整表（克隆锚块）
    no_block_pics = pending_by_reason.get('no_block', [])
    if no_block_pics:
        # 按楼栋分组
        by_bldg = {}
        for p in no_block_pics:
            by_bldg.setdefault(p['pic']['bldg'], []).append(p)
        for bldg, plist in by_bldg.items():
            if not bldg:
                continue
            # 防御：该楼栋块已存在（重复运行/手动建表）→ 不重复建表，转入新增行路径
            existing_block = False
            for para in doc.paragraphs:
                t_ = para.text.strip()
                if t_.startswith('楼栋：'):
                    m_ = re.search(r'楼栋：([^\s　]+)', t_)
                    if m_ and normalize_bldg_name(m_.group(1)) == bldg:
                        existing_block = True
                        break
            if existing_block:
                for p in plist:
                    if p['pic']['md5'] not in session_seen:
                        skipped.append({'pic': p['pic'], 'reason': 'block_exists',
                                        'msg': f'楼栋 {bldg} 块已存在，未建新表，图 {p["pic"]["filename"]} 需新增行处理'})
                continue
            date_str = ''
            # 从模板日期行取
            for para in doc.paragraphs:
                if para.text.strip().startswith('楼栋：'):
                    m = re.search(r'日期：([^\s　]+)', para.text)
                    if m:
                        date_str = m.group(1)
                        break
            try:
                # anchor_bldg 仅作「优先克隆源」提示；若该块数据行被跨日去重删空，
                # insert_new_block 会自动改选含数据行的块（2026-10-14 修复）
                t = insert_new_block(doc, '8-1', bldg, date_str)
                # 插入图片到第一个空数据行
                row0 = t.rows[1]
                # 只取「第一张未入库」的图插到新表（增量场景：该楼栋已入库的图跳过，用未入库的建表）
                fresh = [p['pic'] for p in plist if p['pic']['md5'] not in session_seen]
                if not fresh:
                    # 该楼栋所有图均已在本次运行中插入：仍建表但无图可插，直接标记跳过
                    skipped.append({'pic': plist[0]['pic'], 'reason': 'same_session_dup',
                                    'msg': f'楼栋 {bldg} 的图均已在本次运行中插入，建表但未插图'})
                else:
                    first_pic = fresh[0]
                    set_cell_text_simple(row0.cells[0], '1', center=True)
                    set_cell_text_simple(row0.cells[1], first_pic.get('floor') or bldg, center=True)
                    insert_image_into_cell(row0.cells[3], first_pic['path'])
                    seen_mark(seen, first_pic, work_docx, block_name=bldg, row_idx=1, col=3)
                    session_seen.add(first_pic['md5'])
                    inserted.append({'pic': first_pic, 'block_name': bldg, 'row_idx': 1, 'checks': {'note': '新增整表'}})
                    print(f'[insert_pics] ✓ 新增整表 {bldg}，插入 {first_pic["filename"]}')
                # 其余未入库图片 → 待人工（记录但不插）
                for extra in plist:
                    pic = extra['pic']
                    if pic['md5'] not in session_seen and pic['md5'] != (fresh[0]['md5'] if fresh else ''):
                        skipped.append({'pic': pic, 'reason': 'new_table_extra',
                                        'msg': f'新增表 {bldg} 后仍有同楼栋图待人工处理'})
            except Exception as e:
                skipped.append({'pic': plist[0]['pic'], 'reason': 'newblock_err', 'msg': str(e)})

    # 3.3 整改后图（_闭合）→ 插 col5（2026-08-13 新增）
    #     读 _match_after.json，定位到原图行，把整改图插入 cells[5]；seen 落点含 col=5
    inserted_after = []
    if args.match_after and os.path.exists(args.match_after):
        try:
            after_data = load_json(args.match_after)
        except Exception:
            after_data = {'items': []}
        for item in after_data.get('items', []):
            pic = item['pic']
            if pic['md5'] in session_seen:
                skipped.append({'pic': pic, 'reason': 'same_session_dup', 'msg': f'MD5 已在本次运行中插入（整改图 {pic["filename"]}），仅插一张'})
                continue
            bi, ri = item['block_idx'], item['row_idx']
            if bi + 1 >= len(doc.tables):
                skipped.append({'pic': pic, 'reason': 'no_table_after', 'msg': f'整改图块索引越界 {bi}'})
                continue
            table = doc.tables[bi + 1]
            if ri >= len(table.rows):
                skipped.append({'pic': pic, 'reason': 'no_row_after', 'msg': f'整改图行索引越界 {ri}'})
                continue
            try:
                # 插 col5（整改后照片）；非破坏式：已有图（含手工贴图）则跳过
                if insert_image_into_cell(table.rows[ri].cells[5], pic['path']):
                    blk_name = item.get('block_name')
                    seen_mark(seen, pic, work_docx, block_name=blk_name, row_idx=ri, col=5)
                    session_seen.add(pic['md5'])
                    inserted_after.append({'pic': pic, 'block_idx': bi, 'row_idx': ri,
                                           'block_name': blk_name, 'col': 5,
                                           'pair_type': item.get('pair_type'),
                                           'need_manual_verify': item.get('need_manual_verify', False)})
                    tag = '（序号配对，需人工核对）' if item.get('need_manual_verify') else ''
                    print(f'[insert_pics] ✓ 整改图 {pic["filename"]} → 表{bi+1} 行{ri} col5{tag}')
                else:
                    seen_mark(seen, pic, work_docx, block_name=item.get('block_name'), row_idx=ri, col=5)
                    session_seen.add(pic['md5'])
                    skipped.append({'pic': pic, 'reason': 'cell_has_img',
                                    'msg': f'整改图单元格已有图，跳过（保留既有图，表{bi+1} 行{ri} col5）'})
            except Exception as e:
                skipped.append({'pic': pic, 'reason': 'insert_after_err', 'msg': str(e)})

    # 4. 删除空块：模板有块但该楼栋当日无图片（无图片目录文件命中）且块内无有效内容
    # 规则：块的所有数据行 col3 无图 且 col2 内容为空 → 删除整块（3 段 + 表）
    # 若块内有旧图 → 保留（旧图逻辑由跨日去重处理）
    removed_blocks = []
    # 收集今日有图片的楼栋集合
    today_bldgs = set()
    for m in matched:
        today_bldgs.add(m['pic']['bldg'])
    for p in pending:
        if p['pic'].get('bldg'):
            today_bldgs.add(p['pic']['bldg'])
    # 遍历块
    body_children = list(doc.element.body)
    i = 0
    while i < len(body_children):
        el = body_children[i]
        if el.tag == qn('w:p'):
            from docx.text.paragraph import Paragraph
            p = Paragraph(el, doc)
            t = p.text.strip()
            if t.startswith('楼栋：'):
                nm = re.search(r'楼栋：([^\s　]+)', t)
                bldg = normalize_bldg_name(nm.group(1)) if nm else ''
                # 找表
                tbl_el = None
                for j in range(i + 1, min(i + 4, len(body_children))):
                    if body_children[j].tag == qn('w:tbl'):
                        tbl_el = body_children[j]
                        break
                if tbl_el is not None:
                    from docx.table import Table
                    tbl = Table(tbl_el, doc)
                    has_old_img = any(
                        len(row.cells[3]._tc.findall('.//' + qn('w:drawing'))) > 0
                        or (len(row.cells) > 5 and len(row.cells[5]._tc.findall('.//' + qn('w:drawing'))) > 0)
                        for row in tbl.rows[1:]
                        if len(row.cells) > 3
                    )
                    has_content = any(
                        row.cells[2].text.strip() or row.cells[1].text.strip()
                        for row in tbl.rows[1:]
                        if len(row.cells) > 2
                    )
                    if not has_old_img and not has_content and bldg not in today_bldgs:
                        # 删除块：向前找 标题段/项目段 + 楼栋段 + 表
                        removed_blocks.append(bldg)
                        # 收集块内元素
                        start = i
                        # 向前最多 2 段（标题/项目）
                        for k in range(i - 1, max(-1, i - 3), -1):
                            if body_children[k].tag == qn('w:p'):
                                from docx.text.paragraph import Paragraph as PP
                                ptxt = PP(body_children[k], doc).text.strip()
                                if ptxt in ('安全隐患巡查整改销项清单',) or ptxt.startswith('项目：'):
                                    start = k
                                else:
                                    break
                            else:
                                break
                        # 删除 [start..tbl] 范围内段落 + 表
                        for el2 in body_children[start:i + 1]:
                            el2.getparent().remove(el2)
                        if tbl_el is not None:
                            tbl_el.getparent().remove(tbl_el)
                        print(f'[insert_pics] 删除空块: {bldg}')
                        body_children = list(doc.element.body)
                        i = 0
                        continue
        i += 1

    # 5. 跨页保护：cantSplit + 表头 tblHeader
    for table in doc.tables:
        for ri, row in enumerate(table.rows):
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn('w:cantSplit')) is None:
                trPr.append(OxmlElement('w:cantSplit'))
            if ri == 0 and trPr.find(qn('w:tblHeader')) is None:
                hdr = OxmlElement('w:tblHeader')
                hdr.set(qn('w:val'), 'true')
                trPr.append(hdr)

    # 5.5 显式强制统一 col3/col5 图片尺寸为 6×5cm（兜底，防模板遗留异尺寸图；col5 为整改后照片）
    for table in doc.tables:
        for row in table.rows:
            if len(row.cells) <= 5:
                continue
            for ci in (3, 5):
                cell = row.cells[ci]
                for drawing in cell._tc.findall('.//' + qn('w:drawing')):
                    for ext in drawing.findall('.//' + qn('wp:extent')):
                        ext.set('cx', str(int(Cm(IMG_W).emu)))
                        ext.set('cy', str(int(Cm(IMG_H).emu)))

    # 6. 保存 _工作.docx
    try:
        doc.save(work_docx)
    except PermissionError:
        alt = work_docx.replace('_工作.docx', '_工作2.docx')
        doc.save(alt)
        work_docx = alt
        print(f'[insert_pics] 保存权限失败，另存: {alt}')

    # 7. 排版统一（layout_all.py）：默认不排版（FDE 优化 2026-08-12：排版由 respond_change 统一执行）
    #    仅在显式 --with-layout 时立即排版；subprocess 调用并透传 --date
    if args.with_layout:
        layout = LAYOUT_ALL
        if os.path.exists(layout):
            import subprocess
            date_arg = args.date or _infer_date_from_path(src)
            cmd = [sys.executable, '-P', layout, work_docx, '--out', work_docx]
            if date_arg:
                cmd += ['--date', date_arg]
            try:
                r = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
                if r.returncode == 0:
                    print('[insert_pics] 已调用 layout_all.py 统一格式')
                    # 打印关键行（重排/日期/图片）
                    for ln in r.stdout.splitlines():
                        if any(k in ln for k in ('重排', '日期改动', '图片=', 'DONE', '错误', 'Error', 'Traceback')):
                            print(f'  [layout] {ln.strip()}')
                else:
                    print(f'[insert_pics] ⚠ layout_all 返回码 {r.returncode}')
                    print(r.stderr[-800:] if r.stderr else '')
            except Exception as e:
                print(f'[insert_pics] ⚠ layout_all 调用失败: {e}')

    # 7.5 封面日期同步：无论是否排版均执行（layout_all 只改段落日期，封面表0 内日期需单独处理）
    #     巡查日期 / 汇总标题 / 报表编号 → 清单日期
    date_arg = args.date or _infer_date_from_path(src)
    if date_arg:
        try:
            doc2 = Document(work_docx)
            t0 = doc2.tables[0]
            cn_old = None
            # 先探测当前巡查日期值
            for c in t0.rows[1].cells[:4]:
                m = re.search(r'(\d{4}年\d{1,2}月\d{1,2}日)', c.text)
                if m:
                    cn_old = m.group(1)
                    break
            compact = ''
            try:
                import datetime as _dt2
                d_obj = _dt2.datetime.strptime(date_arg.replace('年', '-').replace('月', '-').replace('日', ''), '%Y-%m-%d')
                compact = d_obj.strftime('%Y%m%d')
            except Exception:
                compact = re.sub(r'\D', '', date_arg)
            if cn_old:
                # 巡查日期（行1 各列）
                for c in t0.rows[1].cells[:4]:
                    _replace_text_in_cell(c, cn_old, date_arg)
            # 汇总标题（行3 各列）
            for c in t0.rows[3].cells:
                if '当日隐患整改情况汇总' in c.text:
                    _replace_text_in_cell(c, cn_old or '', date_arg)
            # 报表编号（行1 含 Q/WHB 的列）：编号内是紧凑 YYYYMMDD，单独替换
            compact_old = ''
            for c in t0.rows[1].cells:
                m = re.search(r'(\d{8})', c.text)
                if m:
                    compact_old = m.group(1)
                    break
            for c in t0.rows[1].cells:
                if 'Q/WHB' in c.text:
                    _replace_text_in_cell(c, compact_old, compact)
            doc2.save(work_docx)
            print(f'[insert_pics] 封面日期已同步为 {date_arg}')
        except Exception as e:
            print(f'[insert_pics] ⚠ 封面日期同步失败: {e}')

    # 8. 回写 pic_seen.json
    save_json(seen, seen_path)

    # 8.5 输出「剩余待补全」快照（供审查角色引用真实未处理项，避免引用 match 阶段旧快照误报）
    # 判定：MD5 已在跨天 seen 库（含本次新插 + 历史已插）→ 已处理，不计入剩余
    remaining = [p for p in pending if p['pic']['md5'] not in session_seen]
    remaining_path = os.path.join(workdir, '_待补全_剩余.json')
    save_json(remaining, remaining_path)
    if remaining:
        print(f'[insert_pics] 剩余待补全 {len(remaining)} 项 → {remaining_path}')
        for r in remaining:
            print(f'  ! {r["pic"]["filename"]} [{r["reason"]}]')
    else:
        print('[insert_pics] 剩余待补全 0 项')

    print(f'[insert_pics] 完成：插入 {len(inserted)} 张（col3）+ {len(inserted_after)} 张（col5整改图），'
          f'跳过 {len(skipped)} 张，删除空块 {len(removed_blocks)} 个')
    for s in skipped:
        print(f'  ! {s["pic"]["filename"]} [{s["reason"]}] {s["msg"]}')
    print(f'[insert_pics] 输出: {work_docx}')


if __name__ == '__main__':
    main()
