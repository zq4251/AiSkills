# -*- coding: utf-8 -*-
"""复查监理日报 v7 扩展版：加粗规则/编号连续/附件表结构/文件名引用/残留/数量核验。
用法：python -P 复查日报.py 当日目录
对象：当日目录/最新生成的 监理日报*.docx
"""
import sys, os, glob, re
from docx import Document
from docx.oxml.ns import qn

SECTION_ROW = {
    "人员机械": (4, 5),
    "施工进展情况今日计划": (7,),
    "监理工作情况": (9,),
    "存在问题及处理": (11, 12),
    "今日进度完成情况": (13,),
    "明日计划分析": (15,),
}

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

def main(day_dir):
    input_path = os.path.join(day_dir, "input.md")
    sec_counts, in_pics = parse_input(input_path)
    cands = sorted(glob.glob(os.path.join(day_dir, "*监理日报*.docx")), key=os.path.getmtime)
    if not cands:
        print("未找到监理日报 docx")
        return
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
    for sec, rows in SECTION_ROW.items():
        in_n = merged.get(sec, 0)
        if in_n == 0:
            continue
        out_n = sum(len(cell_paras(t.rows[ri].cells[0])) for ri in rows)
        rep.append(f"  {sec}: 输入{in_n}条 → 输出{out_n}段 {'✓' if out_n >= in_n else '✗'}")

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
    if len(doc.tables) > 1:
        t1 = doc.tables[1]
        expect_rows = (real + 1) // 2
        rep.append(f"【附件表】行数 {len(t1.rows)}（应 {expect_rows}）{'✓' if len(t1.rows) == expect_rows else '✗'}")
        dirty = 0
        for row in t1.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    if p.text.strip() and not p._p.findall('.//' + qn('a:blip')):
                        dirty += 1
        rep.append(f"【附件表】格内非图文本 {dirty} 处 {'✓' if dirty == 0 else '✗'}")

    # 4 残留
    all_text = "\n".join(p.text for tbl in doc.tables for row in tbl.rows for c in row.cells for p in c.paragraphs)
    has_ph = "{{" in all_text
    rep.append(f"【残留】占位符 {'有 ✗' if has_ph else '无 ✓'}")

    # 5 表头
    r1 = t.rows[1]
    rep.append(f"【表头】日期[{r1.cells[3].text.strip()}] 星期[{r1.cells[6].text.strip()}]")

    # 6 加粗规则：子标题加粗、正文不加粗
    rep.append("【加粗】")
    for ri, label in [(7, "施工进展"), (9, "监理工作"), (11, "存在问题"), (12, "整改"), (13, "进度")]:
        paras = cell_paras(t.rows[ri].cells[0])
        for pp in t.rows[ri].cells[0].paragraphs:
            txt = pp.text.strip()
            if not txt:
                continue
            bold = any(r.bold for r in pp.runs if r.text.strip())
            is_sub = txt.startswith(("一、", "二、", "三、", "四、", "五、", "六、")) or \
                     txt in ("施工进展情况（今日计划）", "现场巡视与验收", "存在问题", "整改情况：")
            ok = (bold == is_sub)
            if not ok:
                rep.append(f"  ✗ R{ri} {'应粗未粗' if is_sub else '不应粗却粗'}: {txt[:25]}")
    rep.append("  加粗规则检查完成")

    # 7 编号连续（分段检查：子标题重置；无编号条目如安全巡查跳过）
    rep.append("【编号】")
    for ri, label in [(7, "施工进展"), (9, "监理工作")]:
        paras = cell_paras(t.rows[ri].cells[0])
        nums = []
        expected = 1
        ok = True
        for txt in paras[1:]:
            if txt.startswith(("一、", "二、", "三、", "四、", "五、", "六、")):
                expected = 1
                continue
            m = re.match(r"^(\d+)、", txt)
            if m:
                n = int(m.group(1))
                if n != expected:
                    ok = False
                nums.append(n)
                expected = n + 1
        rep.append(f"  {label} 编号 {'连续 ✓' if ok else '异常: ' + str(nums)}")

    # 8 文件名引用（对外不暴露内部名）
    r12 = t.rows[12].cells[0].text
    if "_V" in r12 or ".docx" in r12.replace("《安全隐患巡查整改销项清单08.25》", ""):
        rep.append("【文件名】⚠️ 存在内部文件名泄漏(_V/.docx)")
    else:
        rep.append("【文件名】引用规范 ✓")

    # 9 结论
    hard = []
    if has_ph: hard.append("占位符残留")
    if not pic_ok: hard.append("图片数量不符")
    rep.append("=" * 46)
    rep.append(f"【结论】{'全部通过，可交付' if not hard else '硬性项未过：' + '、'.join(hard)}")
    rep.append("=" * 46)
    print("\n".join(rep))

if __name__ == "__main__":
    main(sys.argv[1])
