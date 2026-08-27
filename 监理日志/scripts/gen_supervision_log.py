# -*- coding: utf-8 -*-
"""
监理日报生成器 —— 模板克隆法
读 Excel 日日志 -> 克隆 gold-standard .docx 模板 -> 仅填变量 + 嵌照片 -> 直出 YYYY年MM月DD日监理日报.docx
原则：逐字转录、零 OCR、零臆造；版式/字体骨架永远不动（只换单元格文字与照片）。
"""
import os
import re
import shutil
import argparse
import datetime
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm
import openpyxl

WEEKDAYS = ["星期一", "星期二", "星期三", "星期四", "星期五", "星期六", "星期日"]

# ---- Excel 列定义（表头顺序，A..Q）----
COLS = {
    "日期": 1, "上午气象": 2, "下午气象": 3, "气温最高": 4, "气温最低": 5,
    "湿度": 6, "风向": 7, "风力": 8, "现场人力": 9, "现场作业机械": 10,
    "施工进展情况": 11, "监理工作情况": 12, "存在问题": 13, "整改情况": 14,
    "进度评估": 15, "明日施工计划": 16, "现场照片": 17,
}


def set_para_text(p, text):
    """保留首 run 格式，仅替换文字。"""
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run(text)


def set_cell_lines(cell, lines):
    """按行写入，保留原有段落格式；行数不足则清空多余段落。"""
    paras = cell.paragraphs
    n = len(lines)
    for i, line in enumerate(lines):
        if i < len(paras):
            set_para_text(paras[i], line)
        else:
            new_p = paras[0]._p.addnext if i == len(paras) else None
            # 复制首段样式追加新段落
            p = cell.add_paragraph()
            if paras:
                # 继承首段样式
                p.style = paras[0].style
            p.add_run(line)
    # 清空多余段落
    if len(paras) > n:
        for p in paras[n:]:
            p._p.getparent().remove(p._p)


def clear_cell_drawings(cell):
    """递归移除单元格内全部 w:drawing（含 run 内的孙级节点），确保原模板照片被彻底清空。"""
    for drawing in list(cell._tc.iter(qn('w:drawing'))):
        parent = drawing.getparent()
        if parent is not None:
            parent.remove(drawing)


def add_cell_image(cell, img_path, width_cm=7.2):
    cell.paragraphs[0].add_run().add_picture(img_path, width=Cm(width_cm))


def fmt_date(d):
    return f"{d.year} 年 {d.month} 月 {d.day} 日"


def parse_date(s):
    s = str(s).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    # 兼容 "2026 年 7 月 22 日"
    m = re.search(r"(\d{4})\D+(\d{1,2})\D+(\d{1,2})", s)
    if m:
        return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    raise ValueError(f"无法解析日期: {s}")


def fill_table0(tbl, data):
    """按行号定位填充 Table 0（17 行 × 7 列）。"""
    rows = tbl.rows

    def row_cells(r):
        return [rows[r].cells[c] for c in range(7)]

    # r1: 日期 + 星期
    def set_r1():
        d = parse_date(data["日期"])
        date_str = fmt_date(d)
        wd = WEEKDAYS[d.weekday()]
        for c in (3, 4, 5):
            set_cell_lines(rows[1].cells[c], [date_str])
        set_cell_lines(rows[1].cells[6], [wd])
    set_r1()

    # r3: 气象/气温/湿度/风向/风力（c0,c1,c3,c4,c5,c6；c2 为标签不动）
    wc = row_cells(3)
    set_cell_lines(wc[0], [f"上午：{data['上午气象']}"])
    set_cell_lines(wc[1], [f"下午：{data['下午气象']}"])
    set_cell_lines(wc[3], [f"{data['气温最高']}/ {data['气温最低']}"])
    set_cell_lines(wc[4], [str(data['湿度'])])
    set_cell_lines(wc[5], [str(data['风向'])])
    set_cell_lines(wc[6], [f"{data['风力']}"])

    # r4 人力 / r5 机械（整行合并，7 列同写）
    set_cell_lines(rows[4].cells[0], [data["现场人力"]])
    set_cell_lines(rows[5].cells[0], [data["现场作业机械"]])

    # 内容板块（整行合并）：r7,r9,r11,r12,r13,r15 —— 逐字转录
    set_cell_lines(rows[7].cells[0], data["施工进展情况"].split("\n"))
    set_cell_lines(rows[9].cells[0], data["监理工作情况"].split("\n"))
    set_cell_lines(rows[11].cells[0], data["存在问题"].split("\n"))
    set_cell_lines(rows[12].cells[0], data["整改情况"].split("\n"))
    set_cell_lines(rows[13].cells[0], data["进度评估"].split("\n"))
    set_cell_lines(rows[15].cells[0], data["明日施工计划"].split("\n"))
    # r16 总监签阅意见：留空（手写），不动


def fill_photos(tbl1, photo_names, photos_dir):
    """清空 Table1 全部格子，按序嵌入精选照片。"""
    if not photo_names:
        return 0
    names = [n.strip() for n in re.split(r"[，,、;；\s]+", photo_names) if n.strip()]
    cells = []
    for r in range(len(tbl1.rows)):
        for c in range(len(tbl1.columns)):
            cells.append(tbl1.cell(r, c))
    placed = 0
    for cell in cells:
        clear_cell_drawings(cell)
    for cell in cells:
        if placed >= len(names):
            break
        fname = names[placed]
        fpath = find_photo(fname, photos_dir)
        if not fpath:
            print(f"  [警告] 找不到照片: {fname}")
            placed += 1
            continue
        try:
            add_cell_image(cell, fpath)
            placed += 1
        except Exception as e:
            print(f"  [警告] 嵌入失败 {fname}: {e}")
            placed += 1
    return placed


def find_photo(fname, photos_dir):
    if photos_dir and os.path.isdir(photos_dir):
        p = os.path.join(photos_dir, fname)
        if os.path.exists(p):
            return p
        # 模糊匹配（忽略大小写/前缀）
        for f in os.listdir(photos_dir):
            if f.lower() == fname.lower() or fname in f:
                return os.path.join(photos_dir, f)
    return None


def generate(template, excel, out_dir, photos_dir, row_idx=None):
    wb = openpyxl.load_workbook(excel, data_only=True)
    ws = wb.active
    # 读表头（模糊匹配 COLS 键，兼容“现场照片(文件名逗号分隔)”等别名）
    header = {}
    for ci in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=ci).value
        if not v:
            continue
        v = str(v).strip()
        for k in COLS:
            if v == k or k in v or v in k:
                header[k] = ci
                break
    # 校验必备列
    missing = [k for k in COLS if k not in header]
    if missing:
        raise SystemExit(f"Excel 缺少列: {missing}\n现有列: {list(header.keys())}")

    rows_to_do = [row_idx] if row_idx else range(2, ws.max_row + 1)
    os.makedirs(out_dir, exist_ok=True)
    results = []
    for ri in rows_to_do:
        date_val = ws.cell(row=ri, column=header["日期"]).value
        if not date_val:
            continue
        data = {}
        for col in COLS:
            v = ws.cell(row=ri, column=header[col]).value
            data[col] = "" if v is None else str(v)
        d = parse_date(data["日期"])
        out_name = f"{d.year}年{d.month:02d}月{d.day:02d}日监理日报.docx"
        out_path = os.path.join(out_dir, out_name)
        # 克隆模板
        shutil.copyfile(template, out_path)
        doc = Document(out_path)
        fill_table0(doc.tables[0], data)
        if doc.tables and len(doc.tables) > 1:
            placed = fill_photos(doc.tables[1], data["现场照片"], photos_dir)
        else:
            placed = 0
        doc.save(out_path)
        results.append((out_path, placed))
        print(f"  生成: {out_name} (照片 {placed} 张)")
    return results


def count_cell_drawings(cell):
    return len(list(cell._tc.iter(qn('w:drawing'))))


def verify(out_path, data):
    """一致性复核：确认生成稿变量与源数据一致。"""
    doc = Document(out_path)
    t0 = doc.tables[0]
    checks = []
    d = parse_date(data["日期"])
    date_str = fmt_date(d)
    checks.append(("日期", date_str in t0.cell(1, 3).text))
    checks.append(("星期", WEEKDAYS[d.weekday()] in t0.cell(1, 6).text))
    checks.append(("上午气象", f"上午：{data['上午气象']}" in t0.cell(3, 0).text))
    checks.append(("现场人力", data["现场人力"][:10] in t0.cell(4, 0).text))
    checks.append(("施工进展", data["施工进展情况"][:10] in t0.cell(7, 0).text))
    checks.append(("监理工作", data["监理工作情况"][:10] in t0.cell(9, 0).text))
    # 照片数复核（递归统计 Table1 全部格内 drawing）
    if len(doc.tables) > 1:
        photo_names = [n.strip() for n in re.split(r"[，,、;；\s]+", data.get("现场照片", "")) if n.strip()]
        embedded = sum(count_cell_drawings(c) for row in doc.tables[1].rows for c in row.cells)
        checks.append(("照片数", embedded == len(photo_names)))
    ok = all(p for _, p in checks)
    print("\n[一致性复核]")
    for name, p in checks:
        print(f"  {'✓' if p else '✗'} {name}")
    print(f"  结论: {'全部一致' if ok else '存在不一致，需核查'}")
    return ok


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=os.path.join(os.path.dirname(__file__), "..", "template", "监理日报模板.docx"))
    ap.add_argument("--excel", required=True)
    ap.add_argument("--out", default=".")
    ap.add_argument("--photos-dir", default="")
    ap.add_argument("--row", type=int, default=None, help="仅生成指定数据行(从2计)")
    args = ap.parse_args()
    print(f"模板: {args.template}\nExcel: {args.excel}\n输出: {args.out}")
    res = generate(args.template, args.excel, args.out, args.photos_dir, args.row)
    # 对最后一个做复核示例（若有 row 则针对该行数据）
    if res:
        wb = openpyxl.load_workbook(args.excel, data_only=True)
        ws = wb.active
        header = {}
        for ci in range(1, ws.max_column + 1):
            v = ws.cell(row=1, column=ci).value
            if not v:
                continue
            v = str(v).strip()
            for k in COLS:
                if v == k or k in v or v in k:
                    header[k] = ci
                    break
        target = args.row if args.row else 2
        data = {col: ("" if ws.cell(row=target, column=header[col]).value is None else str(ws.cell(row=target, column=header[col]).value)) for col in COLS}
        verify(res[-1][0], data)


if __name__ == "__main__":
    main()
