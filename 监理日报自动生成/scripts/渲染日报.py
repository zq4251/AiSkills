# -*- coding: utf-8 -*-
"""渲染监理日报 v7 通用版：读 当日目录/生成内容.json → 填基底 docx → 附件表 rebuild → 输出。
用法：python -P 渲染日报.py 当日目录 基底docx [输出路径]
基底 = 黄金基底克隆件（init_day.py 产出，日期已是次日、格式锁定在黄金版）。
输出：当日目录/YYYY年MM月DD日监理日报.docx

退出码（v2.0 · 2026-10-17 退出码语义改造）：
  0 = 渲染成功，17 字段齐全
  1 = 已渲染但存在缺失字段（成品已写盘，供复查/补填；不可直接转正）
  2 = 前置缺失（生成内容.json 或基底 docx 不存在 / 参数不足），未渲染
"""
import sys, os, json, copy
from datetime import datetime
from docx import Document
from docx.shared import Cm
from docx.oxml.ns import qn

# 生成内容.json 字段 → 表0 行列（合并表取首格）
PH_LOC = {
    "日期": (1, 3), "星期": (1, 6),
    "上午天气": (3, 0), "下午天气": (3, 1), "最高最低气温": (3, 3),
    "湿度": (3, 4), "风向": (3, 5), "风力": (3, 6),
    "各区域人数统计": (4, 0), "现场作业机械": (5, 0),
    "施工进展情况今日计划": (7, 0), "监理工作情况": (9, 0),
    "存在问题及处理": (11, 0), "整改情况": (12, 0),
    "今日进度完成情况": (13, 0), "明日计划分析": (15, 0),
}

def weekday_cn(dt):
    return "一二三四五六日"[dt.weekday()]

# v9（2026-10-14 用户裁定 · 问题1）：小节标题白名单。
# 「二、监理工作情况」格内三个小节标题必须与首段「现场巡视与验收」格式完全一致（含加粗）。
# 此前仅「一、～六、」开头的行保留加粗，而「材料进场」「安全巡查」不带序号 → 被去粗规则误伤，
# 呈非加粗，与「现场巡视与验收」不一致（2026-10-14 用户手工在 WPS 加粗后报出）。
SUBHEAD = ('现场巡视与验收', '材料进场', '安全巡查')

def _ensure_bold(rpr):
    """在 rPr 中确保 w:b / w:bCs 存在（按 schema 顺序插在 w:rFonts 之后）。
    v9：小节标题必须与首段「现场巡视与验收」同为加粗，不依赖原型段是否恰好带粗。"""
    if rpr is None:
        return
    anchor = rpr.find(qn('w:rFonts'))
    for tag in ('w:b', 'w:bCs'):
        if rpr.find(qn(tag)) is None:
            el = rpr.makeelement(qn(tag), {})
            if anchor is not None:
                anchor.addnext(el)
            else:
                rpr.insert(0, el)

# v2.0（2026-10-17）：空单元格写入时的兜底字体。黄金基底中所有内容格均有带字体 run，
# 但合并续接格（如 R2C0）无 run；一旦向无 run 的格写文本，默认字体会与全篇宋体 sz24 不一致
# （版式漂移通道 N3）。兜底值 = gen_format_sig.py 的 content_default_rpr（宋体 sz24 去粗）。
CONTENT_RPR_FONT = {"w:ascii": "宋体", "w:eastAsia": "宋体", "w:hAnsi": "宋体"}
CONTENT_RPR_SZ = "24"


def _apply_default_rpr(run_el):
    """给无 rPr 的 run 补内容格兜底字体（宋体 sz24，不加粗）。"""
    from docx.oxml import OxmlElement
    rpr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts')
    for k, v in CONTENT_RPR_FONT.items():
        rf.set(qn(k), v)
    rpr.append(rf)
    for tag in ('w:sz', 'w:szCs'):
        el = OxmlElement(tag)
        el.set(qn('w:val'), CONTENT_RPR_SZ)
        rpr.append(el)
    run_el.insert(0, rpr)


def set_cell_multiline(cell, text):
    """多段写入：首段保留原格式；后续段复制 rPr 但移除加粗。
    例外（保留加粗）：① 一级标题行（一、二、…六、）；② 小节标题白名单 SUBHEAD。"""
    lines = [l.rstrip() for l in text.split("\n")]
    lines = [l for l in lines if l.strip()] or [""]
    paras = cell.paragraphs
    for p in paras[1:]:
        p._p.getparent().remove(p._p)
    p0 = paras[0]
    proto_run = p0.runs[0] if p0.runs else None
    rpr = None
    if proto_run is not None:
        rpr = proto_run._r.find(qn('w:rPr'))
        proto_run.text = lines[0]
        for r in p0.runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        run = p0.add_run(lines[0])
        _apply_default_rpr(run._r)
    # v9：首段若本身是小节标题，强制加粗（锚定基准段格式）
    if lines[0].strip() in SUBHEAD:
        _ensure_bold(rpr)
    for line in lines[1:]:
        p = cell.add_paragraph()
        run = p.add_run(line)
        if rpr is not None:
            new_rpr = copy.deepcopy(rpr)
            # v9：小节标题直接用首段 rPr（保证与「现场巡视与验收」逐字节同格式）
            keep_bold = (line.startswith(('一、', '二、', '三、', '四、', '五、', '六、'))
                         or line.strip() in SUBHEAD)
            if not keep_bold:
                for tag in ('w:b', 'w:bCs'):
                    for b in new_rpr.findall(qn(tag)):
                        new_rpr.remove(b)
            else:
                _ensure_bold(new_rpr)
            old = run._r.find(qn('w:rPr'))
            if old is not None:
                run._r.remove(old)
            run._r.insert(0, new_rpr)

def clean_cell_keep_images(cell):
    """删除单元格内不含图片的段落，只保留图片段，消除多余空格。"""
    for p in list(cell.paragraphs):
        if not p._p.findall('.//' + qn('a:blip')):
            p._p.getparent().remove(p._p)

def add_pic_to_cell(cell, img_path, max_w_cm=8.0):
    cell_w = cell.width
    w_cm = max_w_cm
    if cell_w is not None:
        w_cm = min(w_cm, cell_w.cm - 0.5)
    p = cell.add_paragraph()
    p.alignment = 1
    run = p.add_run()
    run.add_picture(img_path, width=Cm(max(1.0, w_cm)))

def rebuild_attach_table(img_t, pics, img_dir):
    """附件表重建：行数=ceil(n/2) 2列；删全部行→克隆模板行重建→插图→清理空格。"""
    n = len(pics)
    if n == 0:
        return 0  # 无图时不动表：防止删光模板行导致后续补图永远 return 0（2026-09-11 实战缺陷）
    need_rows = (n + 1) // 2
    template_tr = img_t.rows[0]._tr if len(img_t.rows) > 0 else None
    for row in list(img_t.rows):
        img_t._tbl.remove(row._tr)
    if template_tr is None:
        return 0
    for _ in range(need_rows):
        new_tr = copy.deepcopy(template_tr)
        for tc in new_tr.findall(qn('w:tc')):
            ps = tc.findall(qn('w:p'))
            for p in ps[1:]:
                tc.remove(p)
            if ps:
                p0 = ps[0]
                for r in p0.findall(qn('w:r')):
                    p0.remove(r)
                for d in p0.findall('.//' + qn('w:drawing')):
                    d.getparent().remove(d)
        img_t._tbl.append(new_tr)
    cells = [c for row in img_t.rows for c in row.cells]
    inserted = 0
    for i, name in enumerate(pics):
        path = os.path.join(img_dir, name)
        if os.path.exists(path):
            add_pic_to_cell(cells[i], path)
            inserted += 1
    for c in cells:
        clean_cell_keep_images(c)
    return inserted

def main(day_dir, base_docx, out_override=None):
    json_path = os.path.join(day_dir, ".process", "生成内容.json")
    if not os.path.exists(json_path):
        print(f"未找到 {json_path}，请先确认 Agent 已生成内容并写入 .process/")
        return 2
    if not os.path.exists(base_docx):
        print(f"未找到基底 docx: {base_docx}")
        return 2
    with open(json_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    # 输出文件名
    date_str = data.get("日期", "")
    day = "".join(ch for ch in date_str if ch.isdigit())
    if len(day) >= 8:
        out_name = f"{day[:4]}年{int(day[4:6])}月{int(day[6:8])}日监理日报.docx"
    else:
        out_name = f"{date_str}监理日报.docx"
    out_path = os.path.join(day_dir, out_name)
    # v8（2026-09-20）：可选第 3 参指定输出路径（成品被 WPS 占用时另存不覆盖）。
    if out_override:
        out_path = out_override

    # 星期兜底
    if not data.get("星期"):
        try:
            y, m, d = int(day[:4]), int(day[4:6]), int(day[6:8])
            data["星期"] = "星期" + weekday_cn(datetime(y, m, d))
        except Exception:
            pass

    doc = Document(base_docx)
    t = doc.tables[0]
    missing = []
    for key, (ri, ci) in PH_LOC.items():
        val = data.get(key, "").strip()
        if not val:
            missing.append(key)
            continue
        # 天气行上午/下午加前缀（与成品格式一致）
        if key == "上午天气":
            val = "上午：" + val
        elif key == "下午天气":
            val = "下午：" + val
        set_cell_multiline(t.rows[ri].cells[ci], val)

    # 附件表
    pics = data.get("图片", []) or []
    if len(doc.tables) > 1:
        inserted = rebuild_attach_table(doc.tables[1], pics, os.path.join(day_dir, ".process", "图片统一"))
    else:
        inserted = 0

    try:
        doc.save(out_path)
    except PermissionError:
        print(f"[错误] 成品被占用，无法写入: {out_path}")
        print("       处置：关闭 WPS/Word，或用第 3 参另存后再回写正式名（复盘 #54③）")
        return 2
    os.chmod(out_path, 0o666)
    print(f"输出: {out_path}")
    print(f"缺失字段: {missing if missing else '无'}")
    print(f"插图: {inserted}/{len(pics)}")
    if missing:
        print(f"[退出码 1] 缺失 {len(missing)} 个字段，成品已写盘但不可直接转正")
        return 1
    elif inserted != len(pics):
        print(f"[退出码 1] 图片插入 {inserted}/{len(pics)}，有 {len(pics) - inserted} 张未找到文件")
        return 1
    return 0


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("用法：python -P 渲染日报.py 当日目录 基底docx [输出路径]")
        sys.exit(2)
    sys.exit(main(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None))
