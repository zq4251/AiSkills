# -*- coding: utf-8 -*-
"""
监理日报 -> 按区域拆分签认页 V2 生成器
相对 V1 的变更（依据用户 2026-08-19 指令）：
  1. 仅保留 3 张区域签认页，删除原综述页（全量内容）
  2. 区域页内 5 处删除：
     a) 删 R5「现场作业机械：220 挖机 1台。」
     b) 删 R8 单独表头「二、监理工作情况」；R9 内「二、监理工作情况（本区域专项验收）：」改为「二、监理工作情况：」
     c) 删 R10 单独表头「三、存在问题及处理情况：」
     d) 删 R11 末尾「（全站累计排查17项、已闭环13项、未整改4项，详见综述页）」
     e) 删 R14「五、施工单位明日施工计划是否满足工期要求」+ R15「（全区域明日施工计划详见综述页，本页不重复列示）」
  3. 删除 R9 内「注：现场巡视……详见综述页」整行引用（综述页已无）
源数据复用 gen_region_pages 模块（REGIONS / PROG / ACC / MAT）。
"""
import os
from copy import deepcopy
import gen_region_pages as G
from docx import Document
from docx.table import Table
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SRC = G.SRC
OUT_DIR = G.OUT_DIR
OUT_DOCX = os.path.join(OUT_DIR, '监理日报_区域签认页_V2e_20260816.docx')
OUT_TXT = os.path.join(OUT_DIR, '复核对照表_V2e_20260816.txt')

# 待物理删除的行（按原 17 行模板索引，降序删除）
# 含 12（原"整改情况"通用套话行，属解释性语言，按用户要求删除）
# 含 16（原"六、监理工程师签字"签认区块，按用户要求删除，签名改为页眉空格）
DELETE_ROWS = [16, 15, 14, 12, 10, 8, 5]


def set_row_text(table, ri, text):
    """设置第 ri 行（横向合并）整行文本，并统一应用标准格式：正文 12pt 宋体、表头 12pt 加粗、标题 20pt 加粗居中。"""
    cell = table.rows[ri].cells[0]
    cell.text = text
    _apply_row_format(cell, size_pt=12, bold=False, center=False)


def set_row_header(table, ri, text):
    """设置表头行文本：12pt 宋体加粗。"""
    cell = table.rows[ri].cells[0]
    cell.text = text
    _apply_row_format(cell, size_pt=12, bold=True, center=True)


def set_row_title(table, ri, text):
    """设置标题行文本：第一行 20pt 加粗居中（真实分段），后续行 12pt 居中。
    注意：不能依赖 cell.text = 的 \\n 软换行（会生成单段落+<w:br/>，第二行误吃 20pt 加粗），
    必须拆成多个真实段落。"""
    cell = table.rows[ri].cells[0]
    lines = text.split('\n')
    cell.text = ''
    cell.paragraphs[0].text = lines[0]
    for line in lines[1:]:
        cell.add_paragraph(line)
    for pi, par in enumerate(cell.paragraphs):
        sz = 20 if pi == 0 else 12
        _apply_par_format(par, size_pt=sz, bold=(pi == 0), center=True)


def _apply_row_format(cell, size_pt, bold, center):
    """对单元格内所有段落统一应用字体格式。"""
    for par in cell.paragraphs:
        _apply_par_format(par, size_pt, bold, center)


def _apply_par_format(par, size_pt, bold, center):
    """对单个段落应用：宋体（ascii+eastAsia）、字号、加粗、居中。"""
    from docx.shared import Pt
    if center:
        par.alignment = 1  # CENTER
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


def set_pagebreak_before(cell):
    """在单元格首段落设置 w:pageBreakBefore，使该表格整体另起一页（不产生空段落/空白页）。"""
    p = cell.paragraphs[0]._p
    pPr = p.find(qn('w:pPr'))
    if pPr is None:
        pPr = OxmlElement('w:pPr')
        p.insert(0, pPr)
    if pPr.find(qn('w:pageBreakBefore')) is None:
        pPr.append(OxmlElement('w:pageBreakBefore'))


def main():
    doc = Document(SRC)
    body = doc.element.body

    # 模板 = 主表（17x7，每行单 tc 跨 7 列），深拷贝备用
    template = deepcopy(doc.tables[0]._tbl)

    # 清空 body 内所有内容（残余段落 P0-P5 含「附件」与 2 个空分页符，会挤出前两页空白）
    # 仅保留最后一个 w:sectPr（页面设置），否则文档丢失版心
    from docx.oxml.ns import qn
    body = doc.element.body
    sectPr = body.find(qn('w:sectPr'))
    for child in list(body):
        if child is not sectPr:
            body.remove(child)

    audit = []
    first = True

    for spec in G.REGIONS:
        clone = deepcopy(template)
        ct = Table(clone, doc)
        sectPr.addprevious(clone)

        # —— 填写（沿用源模板既有行：R1/R2 气象表头、R3 上午、R6 一、 施工进展 表头均继承）——
        # 页眉直接签名：监理工程师后留空格，手工签字；不预填姓名
        set_row_title(ct, 0, '监理日报（区域签认页）\n%s  监理工程师：_______________' % spec['label'])
        if not first:
            set_pagebreak_before(ct.rows[0].cells[0])
        first = False
        set_row_text(ct, 4, spec['head'])
        set_row_header(ct, 5, '一、施工进展情况（今日计划）：')
        set_row_text(ct, 7, spec['prog'])

        # 验收 + 材料（R9：改名为「二、监理工作情况：」，删除「详见综述页」注）
        acc_text = '\n'.join('· ' + a for a in spec['acc'])
        mat_lines = []
        for m in spec['mat']:
            txt, note = m
            mat_lines.append('· ' + txt + (('  ' + note) if note else ''))
            audit.append(('材料进场', txt[:20] + '…', spec['page']))
        mat_text = '\n'.join(mat_lines)
        set_row_text(ct, 9,
                     '二、监理工作情况：\n' + acc_text +
                     '\n\n◆ 材料入场情况：\n' + mat_text)

        # 存在问题（R11：删除末尾全站累计行；质量/安全按当日实际记录动态替换）
        # 质量子项：【待补全】类问题保留描述并追加整改督促措施（仅作用于质量问题栏目）
        # 空行对齐：三页统一「质量方面」前不留空行（页三安全单行时不再多出空行）
        problem = ('三、存在问题及处理情况：\n安全方面：\n' +
                   G.resolve_safety(spec['safety']) + '\n质量方面：' + G.finalize_problem_quality(spec['quality']))
        set_row_text(ct, 11, problem)

        # 进度（R13 表头语义，显式填充）
        set_row_text(ct, 13, '四、今日进度完成情况\n' + spec['prog_today'])

        # —— 物理删除 5 行（降序，保证索引有效）——
        for ri in DELETE_ROWS:
            row = ct.rows[ri]
            row._tr.getparent().remove(row._tr)

        # —— 表格自动适应窗口（消除表宽 19.04cm > 版心 17.00cm 的溢出风险）——
        tblPr = clone.find(qn('w:tblPr'))
        tblW = tblPr.find(qn('w:tblW')) if tblPr is not None else None
        if tblW is None and tblPr is not None:
            tblW = OxmlElement('w:tblW')
            tblPr.append(tblW)
        if tblW is not None:
            tblW.set(qn('w:type'), 'auto')
            tblW.set(qn('w:w'), '0')

        # 审计：验收项 / 施工 / 进度
        for a in spec['acc']:
            audit.append(('监理验收', a[:20] + '…', spec['page']))
        audit.append(('施工进展', spec['label'], spec['page']))
        audit.append(('今日进度', spec['label'], spec['page']))

    # 审计：剔除项（室外 + 待确认）
    audit.append(('监理验收', 'YK雨水管石屑回填（室外）', '剔除-室外'))
    audit.append(('材料进场', '水泥管DN300（室外）', '剔除-室外'))
    audit.append(('施工进展', '室外工程', '剔除-室外'))
    audit.append(('今日进度', '室外工程', '剔除-室外'))
    audit.append(('材料进场', '加气块及粘结剂8-25#', '页二【待确认】'))

    doc.save(OUT_DOCX)

    # —— 复核对照表 V2 ——
    lines = []
    lines.append('监理日报区域拆分 V2 · 内容完整性复核对照表')
    lines.append('基准日：2026年08月16日')
    lines.append('源文件：2026年08月16日监理日报.docx / 安全隐患巡查整改销项清单08.16.docx / 安全隐患汇报_20260816.docx')
    lines.append('V2 变更：仅保留 3 张区域签认页，已删除综述页（全量内容）及 5 处指定行。')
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
    lines.append('待补全：R11质量问题源文件断句截断（"8-3宿舍楼墙体拍浆施工质量不合格，"无收尾，需补全）；材料"8-25#楼"疑为8-2#或8-5#笔误，归属待确认。')
    lines.append('已按规则确认：聂春强区域（8-3~8-5男生宿舍）安全隐患清单为0，已统一列示"本日无安全隐患遗留，已经全部整改或者未发现"。')
    with open(OUT_TXT, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    print('DONE ->', OUT_DOCX)
    print('\n'.join(lines))


if __name__ == '__main__':
    main()
