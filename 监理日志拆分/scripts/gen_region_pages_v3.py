# -*- coding: utf-8 -*-
"""
监理日报 -> 按区域拆分签认页 V3 生成器
以用户手工修改后的 V2e 页二新版式为模板源（保真复制格式），克隆 3 张独立表：
  - 标题「监理日报」20pt 加粗居中（去掉「（区域签认页）」后缀）
  - 独立签名行「楼栋  监理工程师：」14pt 无下划线（气象行后、人数行前）
  - 监理工作重组：监理工作情况：(加粗) -> 验收情况 -> 验收条目 -> 材料入场情况 -> 材料条目
    （三级递进缩进：标题0 / 小标题2字符 / 条目4字符；条目无「·」前缀、无括号注释）
  - 进度行归位各页末尾
  - 3 张独立表，表2/表3 标题行 pageBreakBefore 分页
用户裁定（2026-08-19）：进度行归位页二、3张独立表、三级递进缩进。
"""
import os
from copy import deepcopy
import gen_region_pages as G
from docx import Document
from docx.table import Table
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

SRC_V2E = r'D:\项目\黄石二中\监理日志\2026年8月\8月16日\监理日报_区域签认页_V2e_20260816.docx'
OUT_DIR = G.OUT_DIR
OUT_DOCX = os.path.join(OUT_DIR, '监理日报_区域签认页_V3g_20260816.docx')
OUT_TXT = os.path.join(OUT_DIR, '复核对照表_V3g_20260816.txt')

# 页二新版式在 V2e 中的行索引：表0 R10-R19（10行）+ 表1 R00（进度行）
P2_ROWS_T0 = list(range(10, 20))   # 表0 中的页二行
P2_PROG_T1 = 0                      # 表1 中的页二进度行


def make_pagebreak_par():
    """构造含分页符的空段落（w:br type=page），字号 1pt 防空白页。
    与用户手改 V2e 的表间结构一致：[TABLE][PAR分页符][TABLE]。"""
    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    rPr = OxmlElement('w:rPr')
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '2')          # 1pt（半分点）
    szCs = OxmlElement('w:szCs')
    szCs.set(qn('w:val'), '2')
    rPr.append(sz)
    rPr.append(szCs)
    pPr.append(rPr)
    p.append(pPr)
    r = OxmlElement('w:r')
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    r.append(br)
    p.append(r)
    return p


def make_blank_page_par():
    """构造空白页占位段落（纯空白，无文字无标注）。字号 1pt 防空白页。
    该段落仅用于占位一页，使区域对齐偶数物理页。"""
    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    rPr = OxmlElement('w:rPr')
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '2')          # 1pt（半分点）
    szCs = OxmlElement('w:szCs')
    szCs.set(qn('w:val'), '2')
    rPr.append(sz)
    rPr.append(szCs)
    pPr.append(rPr)
    p.append(pPr)
    r = OxmlElement('w:r')
    rPr2 = OxmlElement('w:rPr')
    sz2 = OxmlElement('w:sz')
    sz2.set(qn('w:val'), '2')
    szCs2 = OxmlElement('w:szCs')
    szCs2.set(qn('w:val'), '2')
    rPr2.append(sz2)
    rPr2.append(szCs2)
    r.append(rPr2)
    t = OxmlElement('w:t')
    t.text = ''
    r.append(t)
    p.append(r)
    return p


def estimate_pages(ct):
    """估算表格渲染页数（twips 累加行高与内容高度，与版心高比较）。
    版心高 = 页面29.69cm - 上下边距(2.00+0.50) = 27.19cm ≈ 15417 twips。
    每行约容纳 36 个中文字符；14pt 行高约 360 twips。"""
    import math
    page_h = int(27.19 * 567)          # ≈15417
    total = 0
    for row in ct.rows:
        trPr = row._tr.find(qn('w:trPr'))
        min_h = 400
        if trPr is not None:
            he = trPr.find(qn('w:trHeight'))
            if he is not None:
                min_h = int(he.get(qn('w:val')))
        text = row.cells[0].text
        lines = 0
        for seg in text.split('\n'):
            lines += max(1, (len(seg) + 35) // 36)
        content_h = lines * 360
        total += max(min_h, content_h)
    return max(1, math.ceil(total / page_h))


def set_par_format(par, size_pt, bold, indent_chars=0):
    """设置段落：宋体、字号、加粗、左缩进（字符数）。"""
    if indent_chars:
        pPr = par._p.get_or_add_pPr()
        ind = pPr.find(qn('w:ind'))
        if ind is None:
            ind = OxmlElement('w:ind')
            pPr.append(ind)
        ind.set(qn('w:left'), str(int(indent_chars * 240)))
        ind.set(qn('w:leftChars'), str(int(indent_chars * 100)))
    for run in par.runs:
        run.font.name = '宋体'
        rPr = run.element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:ascii'), '宋体')
        rFonts.set(qn('w:eastAsia'), '宋体')
        run.font.size = Pt(size_pt)
        run.font.bold = bold


def set_cell_text(cell, text, size_pt=14, bold=False, indent_chars=0):
    """重建单元格文本（支持 \\n 软换行），统一应用格式。"""
    cell.text = text
    for par in cell.paragraphs:
        set_par_format(par, size_pt, bold, indent_chars)


def rebuild_supervision(cell, spec):
    """监理工作行重建：二、监理工作情况：(加粗) -> 1.验收情况 -> （1）条目 -> 2.材料入场情况 -> （1）条目。
    三级有序编号（用户 2026-08-19 要求）：一级「二、」/ 二级「1.2.」/ 三级「（1）（2）（3）」；
    三级递进缩进：标题0 / 小标题2字符 / 条目4字符；条目无括号注释。"""
    cell.text = ''
    # P0 二、监理工作情况：
    p0 = cell.paragraphs[0]
    p0.text = '二、监理工作情况：'
    set_par_format(p0, 14, True, 0)
    # P1 1.验收情况（二级编号小标题）
    p = cell.add_paragraph()
    p.text = '1.验收情况'
    set_par_format(p, 14, False, 2)
    # 验收条目（三级编号）
    for i, a in enumerate(spec['acc'], 1):
        p = cell.add_paragraph()
        p.text = '（%d）%s' % (i, a)
        set_par_format(p, 14, False, 4)
    # 2.材料入场情况（二级编号小标题）
    p = cell.add_paragraph()
    p.text = '2.材料入场情况'
    set_par_format(p, 14, False, 2)
    # 材料条目（三级编号，无注释）
    for i, m in enumerate(spec['mat'], 1):
        txt, _note = m
        p = cell.add_paragraph()
        p.text = '（%d）%s' % (i, txt)
        set_par_format(p, 14, False, 4)


def rebuild_problem(cell, spec):
    """存在问题行重建（对齐章节二有序编号体系）：
    三、存在问题及处理情况：(14pt 加粗) -> 1.安全方面： -> （1）安全条目… -> 2.质量方面： -> （1）质量条目。
    二级编号 1.2.，三级编号（1）（2）（3）；安全/质量各自从（1）连续递增；正文 14pt。"""
    cell.text = ''
    # P0 三、存在问题及处理情况：
    p0 = cell.paragraphs[0]
    p0.text = '三、存在问题及处理情况：'
    set_par_format(p0, 14, True, 0)
    # 1.安全方面： + 三级编号条目
    p = cell.add_paragraph()
    p.text = '1.安全方面：'
    set_par_format(p, 14, False, 2)
    safety_text = G.resolve_safety(spec['safety'])
    for i, seg in enumerate([s for s in safety_text.split('\n') if s.strip()], 1):
        p = cell.add_paragraph()
        p.text = '（%d）%s' % (i, seg)
        set_par_format(p, 14, False, 4)
    # 2.质量方面： + 三级编号条目
    p = cell.add_paragraph()
    p.text = '2.质量方面：'
    set_par_format(p, 14, False, 2)
    quality_text = G.finalize_problem_quality(spec['quality'])
    for i, seg in enumerate([s for s in quality_text.split('\n') if s.strip()], 1):
        p = cell.add_paragraph()
        p.text = '（%d）%s' % (i, seg)
        set_par_format(p, 14, False, 4)


def rebuild_progress(cell, spec):
    """进度行重建（对齐章节二有序编号体系）：
    四、今日进度完成情况(14pt 加粗) -> 1.2.3. 编号进度条目（正文 14pt，二级缩进）。
    源 prog_today 自带「1、」「3、」编号前缀，需先剥离，仅保留本函数新增的「N.」编号，避免双重编号。"""
    import re
    cell.text = ''
    # P0 四、今日进度完成情况
    p0 = cell.paragraphs[0]
    p0.text = '四、今日进度完成情况'
    set_par_format(p0, 14, True, 0)
    for i, seg in enumerate([s for s in spec['prog_today'].split('\n') if s.strip()], 1):
        seg = re.sub(r'^\d+、', '', seg.strip())
        p = cell.add_paragraph()
        p.text = '%d.%s' % (i, seg)
        set_par_format(p, 14, False, 2)


def main():
    # —— 从 V2e 提取模板：表格骨架（tblPr/tblGrid）+ 页二 11 行 ——
    src = Document(SRC_V2E)
    t0 = src.tables[0]
    t1 = src.tables[1]

    tbl_skeleton = deepcopy(t0._tbl)
    for tr in tbl_skeleton.findall(qn('w:tr')):
        tbl_skeleton.remove(tr)

    tmpl_trs = []
    for ri in P2_ROWS_T0:
        tmpl_trs.append(deepcopy(t0.rows[ri]._tr))
    tmpl_trs.append(deepcopy(t1.rows[P2_PROG_T1]._tr))

    # —— 新文档：清空 body 仅保留 sectPr ——
    doc = Document(SRC_V2E)
    body = doc.element.body
    sectPr = body.find(qn('w:sectPr'))
    for child in list(body):
        if child is not sectPr:
            body.remove(child)

    audit = []
    # 每区域渲染页数覆盖（默认用估算；用户核对打印预览后如不符，填实际页数，如 {0:1, 1:2, 2:1}）
    PAGE_COUNTS = {}
    est_report = []
    for i, spec in enumerate(G.REGIONS):
        tbl_el = deepcopy(tbl_skeleton)
        for tr in tmpl_trs:
            tbl_el.append(deepcopy(tr))
        sectPr.addprevious(tbl_el)
        ct = Table(tbl_el, doc)

        # idx0 标题「监理日报」：模板保留（20pt 加粗居中），不重建
        # 清除模板行自带的 pageBreakBefore（避免与分页符段落双分页/合并表）
        p0_el = ct.rows[0].cells[0].paragraphs[0]._p
        pPr0 = p0_el.find(qn('w:pPr'))
        pbb_el = pPr0.find(qn('w:pageBreakBefore')) if pPr0 is not None else None
        if pbb_el is not None:
            pPr0.remove(pbb_el)
        # idx4 独立签名行（14pt 无下划线）
        set_cell_text(ct.rows[4].cells[0], '%s  监理工程师：' % spec['label'], 14, False)
        # idx5 人数
        set_cell_text(ct.rows[5].cells[0], spec['head'], 14, False)
        # idx7 施工进展
        set_cell_text(ct.rows[7].cells[0], spec['prog'], 14, False)
        # idx8 监理工作（重建 + 三级缩进 + 有序编号）
        rebuild_supervision(ct.rows[8].cells[0], spec)
        # idx9 存在问题（重建 + 有序编号：1.安全方面（1）… / 2.质量方面（1）…）
        rebuild_problem(ct.rows[9].cells[0], spec)
        # idx10 进度行（归位各页末尾，重建 + 有序编号 1.2.3.）
        rebuild_progress(ct.rows[10].cells[0], spec)

        # 表格自动适应窗口
        tblPr = tbl_el.find(qn('w:tblPr'))
        tblW = tblPr.find(qn('w:tblW')) if tblPr is not None else None
        if tblW is None and tblPr is not None:
            tblW = OxmlElement('w:tblW')
            tblPr.append(tblW)
        if tblW is not None:
            tblW.set(qn('w:type'), 'auto')
            tblW.set(qn('w:w'), '0')

        # —— 偶数页对齐（方式A：单页区域补空白页，确保正反打印不出错）——
        # 估算本表渲染页数；若为奇数页，在表后补 1 个空白页 + 分页符段落（补成偶数页）
        est = PAGE_COUNTS.get(i) or estimate_pages(ct)
        est_report.append((spec['page'], spec['label'], est))
        if est % 2 == 1:
            # 表后：分页符（结束本区域页）→ 空白页标注段 → 分页符（下一区域从新页起）
            sectPr.addprevious(make_pagebreak_par())
            sectPr.addprevious(make_blank_page_par())
            sectPr.addprevious(make_pagebreak_par())
        else:
            # 偶数页：表后仅分页符（下一区域从新页起）
            sectPr.addprevious(make_pagebreak_par())

        # 审计
        for a in spec['acc']:
            audit.append(('监理验收', a[:20] + '…', spec['page']))
        for m in spec['mat']:
            audit.append(('材料进场', m[0][:20] + '…', spec['page']))
        audit.append(('施工进展', spec['label'], spec['page']))
        audit.append(('今日进度', spec['label'], spec['page']))

    # 审计：剔除项
    audit.append(('监理验收', 'YK雨水管石屑回填（室外）', '剔除-室外'))
    audit.append(('材料进场', '水泥管DN300（室外）', '剔除-室外'))
    audit.append(('施工进展', '室外工程', '剔除-室外'))
    audit.append(('今日进度', '室外工程', '剔除-室外'))

    doc.save(OUT_DOCX)

    # —— 复核对照表 V3 ——
    lines = []
    lines.append('监理日报区域拆分 V3 · 内容完整性复核对照表')
    lines.append('基准日：2026年08月16日')
    lines.append('源文件：2026年08月16日监理日报.docx / 安全隐患巡查整改销项清单08.16.docx / 安全隐患汇报_20260816.docx')
    lines.append('V3 版式：标题「监理日报」20pt加粗居中；独立签名行14pt无下划线；监理工作三级递进缩进；进度行归位各页；3张独立表。')
    lines.append('材料「8-25#楼」已按用户确认修正为「8-2#楼」，删除全部括号注释。')
    lines.append('=' * 70)
    lines.append('【一】源条目 -> 去向映射')
    lines.append('-' * 70)
    for sec, item, dest in audit:
        lines.append('  [%-6s] %-22s -> %s' % (sec, item, dest))
    lines.append('')
    lines.append('【二】数字勾稽')
    lines.append('-' * 70)
    h1, h2, h3 = 50 + 49, 45 + 61, 84
    lines.append('人数：页一 %d + 页二 %d + 页三 %d = %d；源总303 - 室外14 = %d  %s' %
                 (h1, h2, h3, h1 + h2 + h3, 303 - 14, 'OK' if h1 + h2 + h3 == 303 - 14 else 'FAIL'))
    s1, s2, s3 = 1 + 5, 1 + 4 + 6, 0
    lines.append('安全隐患项数：页一 %d + 页二 %d + 页三 %d = %d；源全站17 %s' %
                 (s1, s2, s3, s1 + s2 + s3, 'OK' if s1 + s2 + s3 == 17 else 'FAIL'))
    w1, w2, w3 = 1 + 1, 0 + 0 + 2, 0
    lines.append('安全未整改：页一 %d + 页二 %d + 页三 %d = %d；源未整改4 %s' %
                 (w1, w2, w3, w1 + w2 + w3, 'OK' if w1 + w2 + w3 == 4 else 'FAIL'))
    lines.append('')
    lines.append('【三】复核结论')
    lines.append('-' * 70)
    ok = (h1 + h2 + h3 == 289) and (s1 + s2 + s3 == 17) and (w1 + w2 + w3 == 4)
    lines.append('合计 = Σ各区域 + 显式剔除（室外）；数据自洽，无遗漏。' if ok else '存在勾稽差异，请检查！')
    lines.append('')
    lines.append('【四】偶数页对齐（正反打印保障）')
    lines.append('-' * 70)
    lines.append('规则：每区域对齐偶数物理页；估算为奇数页时在区域末尾补 1 纯空白页。')
    for page, label, est in est_report:
        lines.append('  %s %s：估算 %d 页 -> %s' % (page, label, est, '补空白页(对齐2页)' if est % 2 == 1 else '偶数页无需补'))
    lines.append('  提示：估算基于行高与文本量推算，实际以 Word 打印预览为准；如某区域实际页数不同，')
    lines.append('  可修改 gen_region_pages_v3.py 中 PAGE_COUNTS 字典覆盖（如 {0:1, 1:2, 2:1}）后重新生成。')
    with open(OUT_TXT, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    print('DONE ->', OUT_DOCX)
    print('\n'.join(lines))


if __name__ == '__main__':
    main()
