# -*- coding: utf-8 -*-
"""增量追加 Z035 到监理工程师通知单台账（严禁全量重建）"""
import shutil, sys
import docx
from docx.oxml.ns import qn

LEDGER = r'D:/项目/黄石二中/16.【十六】监理通知及回复单、工作联系单、备忘录/监理工程师通知单台账0818.docx'
BACKUP = LEDGER.replace('.docx', '_备份_20260907.docx')

# 1. 备份
shutil.copyfile(LEDGER, BACKUP)
print('已备份 ->', BACKUP)

d = docx.Document(LEDGER)

# 2. 定位质量类表（表0）
tbl = d.tables[0]
assert '质量类' in d.paragraphs[4].text
anchor = tbl.rows[34]  # Z034 数据行（数据行第34行）
assert 'Z034' in anchor.cells[1].text, anchor.cells[1].text

new_tr = __import__('copy').deepcopy(anchor._tr)
tbl._tbl.append(new_tr)
row = tbl.rows[35]

def set_cell(cell, text):
    for p in cell.paragraphs[1:]:
        p._p.getparent().remove(p._p)
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run(text)

# 3. 填字段（数据行第35行=奇数 → 无底色）
set_cell(row.cells[0], '35')
set_cell(row.cells[1], 'Q/WHB/R26-A3-JL0265-Z035')
set_cell(row.cells[2], '2026.08.31')
set_cell(row.cells[3], '关于3#教学楼二层、三层ALC隔墙板未按设计要求设置固定角钢的通知')
set_cell(row.cells[4], '3#教学楼')
set_cell(row.cells[5], '待确认')
for cell in row.cells:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is not None:
        tcPr.remove(shd)

# 4. 同步统计行 / 分表小标题 / 制表日期
def set_para(p, text):
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run(text)

set_para(d.paragraphs[2], '编号段：Q/WHB/R26-A3-JL0265\u3000\u3000统计范围：全部（质量类 35 份 + 安全类 29 份，共 64 份）')
set_para(d.paragraphs[3], '制表日期：2026年09月07日')
set_para(d.paragraphs[4], '一、质量类（共 35 份）')

# 5. 保存（文件锁则另存 _V2）
try:
    d.save(LEDGER)
    out = LEDGER
except PermissionError:
    out = LEDGER.replace('.docx', '_V2.docx')
    d.save(out)
    print('⚠ 原文件被占用，另存 ->', out)

# 6. 回读校验
d2 = docx.Document(out)
q, s = d2.tables[0], d2.tables[1]
nq, ns = len(q.rows) - 1, len(s.rows) - 1
print('回读：质量类数据行 =', nq, ' 安全类数据行 =', ns)
print('统计行：', d2.paragraphs[2].text)
print('小标题：', d2.paragraphs[4].text, '/', d2.paragraphs[6].text)
last = q.rows[-1]
print('末行：', ' | '.join(c.text.strip()[:30] for c in last.cells))
ok = ('质量类 %d 份' % nq) in d2.paragraphs[2].text and ('共 %d 份' % (nq + ns)) in d2.paragraphs[2].text
print('校验结论：', '一致' if ok else '不一致，需修正')
