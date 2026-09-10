# -*- coding: utf-8 -*-
"""make_template.py —— 从 8/16 定版产物派生去数据化标准模板（一次性脚本，模板固化用）。

输入：D:\\项目\\黄石二中\\监理日志\\2026年8月\\8月16日\\监理日报_区域签认页_V1.0_20260816.docx
输出：<skill>/templates/区域签认页模板_V1.0.docx

处理原则：
- 保留：3 表 × 11 行骨架、标题行、签名行、气象标签单元格、全部版式与页面设置
  （生成器运行时依赖的部分，一字不动）
- 清空：气象 8 个值单元格（R1 日期值/星期，R3 上午/下午/温度/湿度/风向/风力）
  ——消除"提取失败静默继承 8/16 值"风险；清空后提取失败 = 空白 + 复核表标注
- 其余内容行（人数/施工进展/监理工作/存在问题/进度）运行时必然整体重写，
  不清空（最小改动原则）
- 结构断言：表数=3、每表 11 行、标题文本=监理日报，不满足即拒绝生成
"""
import os
import sys
from docx import Document

SRC = r'D:\项目\黄石二中\监理日志\2026年8月\8月16日\监理日报_区域签认页_V1.0_20260816.docx'
OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   'templates', '区域签认页模板_V1.0.docx')

# 气象值单元格坐标（与 gen_batch_v10.py fill_w 一致）
WEATHER_CELLS = [
    (1, 3),  # date_display（gridSpan 跨 3 列）
    (1, 6),  # weekday
    (3, 0),  # am
    (3, 1),  # pm
    (3, 3),  # temp
    (3, 4),  # humidity
    (3, 5),  # wind_dir
    (3, 6),  # wind_level
]


def blank_cell(cell):
    """清空单元格文本但保留首段落首 run 的格式（与生成器 set_cell_value 同思路）。"""
    par = cell.paragraphs[0]
    if par.runs:
        par.runs[0].text = ''
        for r in par.runs[1:]:
            r.text = ''
    else:
        cell.text = ''


def main():
    doc = Document(SRC)

    # ---- 结构断言 ----
    assert len(doc.tables) == 3, '表数=%d，期望 3（疑似拿错源文件）' % len(doc.tables)
    for ti, t in enumerate(doc.tables):
        assert len(t.rows) == 11, '表%d 行数=%d，期望 11' % (ti + 1, len(t.rows))
    title = doc.tables[0].rows[0].cells[0].text.strip()
    assert '监理日报' in title, '表1 标题异常：%r' % title[:30]

    # ---- 清空气象值单元格（3 张表都清）----
    for t in doc.tables:
        for ri, ci in WEATHER_CELLS:
            blank_cell(t.rows[ri].cells[ci])

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    doc.save(OUT)

    # ---- 自检：重新打开确认值为空、骨架仍在 ----
    chk = Document(OUT)
    assert len(chk.tables) == 3 and all(len(t.rows) == 11 for t in chk.tables)
    residues = []
    for ti, t in enumerate(chk.tables):
        for ri, ci in WEATHER_CELLS:
            v = t.rows[ri].cells[ci].text.strip()
            if v:
                residues.append('表%d R%dC%d=%r' % (ti + 1, ri, ci, v[:20]))
    assert not residues, '气象值未清空：%s' % '; '.join(residues)
    print('模板已固化 ->', OUT)
    print('自检通过：3 表 × 11 行，标题保留，气象 8 值单元格 × 3 表已全部清空')


if __name__ == '__main__':
    sys.exit(main())
