# -*- coding: utf-8 -*-
r"""初始化次日监理日志目录 v1 —— 黄金基底克隆版

与旧流程的区别：
  旧：复制昨日完工日报 → 作为今日基底（格式随成品滚动继承，存在漂移风险）
  新：克隆黄金基底 → 写入日期/星期 → 结构自检 → 作为今日基底（格式锁定在黄金版）

用法：
  python -P init_day.py 2026-08-29                 # 标准用法
  python -P init_day.py 2026-08-29 --dry-run       # 只预览不落盘
  python -P init_day.py 2026-08-29 --no-hazard     # 不复制隐患清单底稿

产出（当日目录）：
  2026年08月29日监理日报.docx         ← 黄金基底克隆件（已写日期+星期，内容区空白）
  安全隐患巡查整改销项清单08.29.docx  ← 昨日终态隐患清单副本（底稿）
  input.md                            ← 输入模板副本（日期占位已替换）
  图片\  隐患图片\  .process\          ← 空目录
"""
import sys, os, json, shutil, argparse
from datetime import datetime, timedelta
from docx import Document
from docx.oxml.ns import qn

if hasattr(sys.stdout, 'buffer'):
    import io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# ---- 固定路径 ----
LOG_ROOT = r"D:\项目\黄石二中\监理日志"
GOLD_DIR = os.path.join(LOG_ROOT, "黄金基底")
GOLD_DOCX = os.path.join(GOLD_DIR, "黄石二中新校区监理日报_黄金基底.docx")
GOLD_SIG = os.path.join(GOLD_DIR, "format_signature.json")
INPUT_TPL = r"C:\Users\张谦\.workbuddy\skills\监理日报自动生成\模板\输入模板.md"

WEEK_CN = ["一", "二", "三", "四", "五", "六", "日"]

# 内容格坐标（与渲染脚本 PH_LOC 一致，用于写入日期/星期与清空校验）
PH_LOC = {
    "日期": (1, 3), "星期": (1, 6),
    "上午天气": (3, 0), "下午天气": (3, 1), "最高最低气温": (3, 3),
    "湿度": (3, 4), "风向": (3, 5), "风力": (3, 6),
    "各区域人数统计": (4, 0), "现场作业机械": (5, 0),
    "施工进展情况今日计划": (7, 0), "监理工作情况": (9, 0),
    "存在问题及处理": (11, 0), "整改情况": (12, 0),
    "今日进度完成情况": (13, 0), "明日计划分析": (15, 0),
}
LABELS = {
    6: "一、施工进展情况（今日计划）：", 8: "二、监理工作情况",
    10: "三、存在问题及处理情况：", 14: "五、施工单位明日施工计划是否满足工期要求",
    # v2（2026-09-04）：R16 增"记录人："栏（48 空格分隔），标题 R0"监理日报"→"监理日志"
    16: "六、总监理工程师签阅意见：" + " " * 48 + "记录人：",
}


def set_cell_text(cell, text):
    """保留首段首 run 的 rPr，写入文本（与渲染脚本 set_cell_multiline 同策略）。"""
    paras = cell.paragraphs
    for p in paras[1:]:
        p._p.getparent().remove(p._p)
    p0 = paras[0]
    runs = p0.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p0.add_run(text)


def verify_against_signature(doc, sig, verbose=True):
    """克隆后结构自检：与黄金版签名比对，返回 (ok, issues)"""
    issues = []
    for tb_sig, tb in zip(sig["tables"], doc.tables):
        if (len(tb.rows), len(tb.columns)) != (tb_sig["rows"], tb_sig["cols"]):
            issues.append(f"表{tb_sig['index']} 行列数 {len(tb.rows)}x{len(tb.columns)} ≠ 黄金版 {tb_sig['rows']}x{tb_sig['cols']}")
            continue
        for ri, (row_sig, row) in enumerate(zip(tb_sig["rows_cells"], tb.rows)):
            tcs = row._tr.findall(qn('w:tc'))
            if len(tcs) != len(row_sig):
                issues.append(f"表{tb_sig['index']} R{ri} 单元格数 {len(tcs)} ≠ {len(row_sig)}")
                continue
            for ci, (c_sig, tc) in enumerate(zip(row_sig, tcs)):
                pr = tc.find(qn('w:tcPr'))
                gs = pr.find(qn('w:gridSpan')) if pr is not None else None
                span = int(gs.get(qn('w:val'))) if gs is not None else 1
                if span != c_sig["gridSpan"]:
                    issues.append(f"表{tb_sig['index']} R{ri}C{ci} 合并跨度 {span} ≠ {c_sig['gridSpan']}")
    # 标签行文本
    t0 = doc.tables[0]
    for ri, exp in LABELS.items():
        got = t0.rows[ri].cells[0].text.strip()
        if got != exp:
            issues.append(f"标签行 R{ri} 文本不符：{got!r} ≠ {exp!r}")
    # 字体属性（仅校验日期/星期格，其余内容格由渲染脚本继承）
    for key in ("日期", "星期"):
        ri, ci = PH_LOC[key]
        cell = t0.rows[ri].cells[ci]
        run = cell.paragraphs[0].runs[0] if cell.paragraphs[0].runs else None
        if run is None:
            issues.append(f"{key} 格无 run（格式属性丢失）")
    return (len(issues) == 0), issues


def find_prev_hazard_list(date_obj):
    """在昨日目录中查找隐患清单终态件（优先 08.XX 命名，排除 _V、备份、豆包版）。"""
    prev = date_obj - timedelta(days=1)
    prev_dir = os.path.join(LOG_ROOT, f"{prev.year}年{prev.month}月", f"{prev.month}月{prev.day}日")
    if not os.path.isdir(prev_dir):
        return None
    cands = [f for f in os.listdir(prev_dir)
             if f.startswith("安全隐患巡查整改销项清单") and f.endswith(".docx")
             and "_V" not in f and "备份" not in f and "豆包" not in f]
    if not cands:
        return None
    cands.sort(key=lambda f: os.path.getmtime(os.path.join(prev_dir, f)), reverse=True)
    return os.path.join(prev_dir, cands[0])


def main():
    ap = argparse.ArgumentParser(description="初始化次日监理日志目录（黄金基底克隆版）")
    ap.add_argument("date", help="目标日期，如 2026-08-29")
    ap.add_argument("--day-dir", help="自定义当日目录（默认按日期推导）")
    ap.add_argument("--no-hazard", action="store_true", help="不复制隐患清单底稿")
    ap.add_argument("--dry-run", action="store_true", help="只预览不落盘")
    args = ap.parse_args()

    date_str = args.date.replace("/", "-")
    try:
        d = datetime.strptime(date_str, "%Y-%m-%d")
    except ValueError:
        print("日期格式错误，应为 YYYY-MM-DD，如 2026-08-29")
        return 2

    month_dir = os.path.join(LOG_ROOT, f"{d.year}年{d.month}月")
    day_dir = args.day_dir or os.path.join(month_dir, f"{d.month}月{d.day}日")

    print("=" * 60)
    print(f"初始化次日目录 · {date_str}（星期{WEEK_CN[d.weekday()]}）")
    print("=" * 60)
    print(f"黄金基底: {GOLD_DOCX}")
    print(f"目标目录: {day_dir}")
    print(f"模式: {'DRY-RUN 预览' if args.dry_run else '实际执行'}")

    for p in (GOLD_DOCX, GOLD_SIG, INPUT_TPL):
        if not os.path.exists(p):
            print(f"✗ 缺少必要文件: {p}")
            return 2

    with open(GOLD_SIG, "r", encoding="utf-8") as f:
        sig = json.load(f)

    if args.dry_run:
        print("\n[预览] 将执行：")
        print(f"  1. 创建目录 {day_dir} 及 图片/ 隐患图片/ .process/")
        print(f"  2. 克隆黄金基底 → {d.year}年{d.month:02d}月{d.day:02d}日监理日报.docx")
        print(f"  3. 写入日期 {d.year}年{d.month}月{d.day}日 / 星期{WEEK_CN[d.weekday()]}")
        print(f"  4. 复制隐患清单底稿 → 安全隐患巡查整改销项清单{d.month:02d}.{d.day:02d}.docx")
        print(f"  5. 复制输入模板 → input.md（日期占位替换）")
        prev = find_prev_hazard_list(d)
        print(f"  隐患底稿源: {prev or '未找到（将跳过）'}")
        print("\n[DRY-RUN] 未落盘")
        return 0

    # 1. 目录结构
    os.makedirs(day_dir, exist_ok=True)
    for sub in ("图片", "隐患图片", ".process"):
        os.makedirs(os.path.join(day_dir, sub), exist_ok=True)
    print("\n✓ 目录结构已创建")

    # 2. 克隆黄金基底
    out_docx = os.path.join(day_dir, f"{d.year}年{d.month:02d}月{d.day:02d}日监理日报.docx")
    if os.path.exists(out_docx):
        bak = os.path.join(day_dir, ".process", f"备份_{os.path.basename(out_docx)}")
        shutil.copy2(out_docx, bak)
        print(f"! 目标文件已存在，已备份至 {bak}")
    shutil.copy2(GOLD_DOCX, out_docx)
    os.chmod(out_docx, 0o666)

    doc = Document(out_docx)
    t0 = doc.tables[0]
    set_cell_text(t0.rows[1].cells[3], f"{d.year}年{d.month}月{d.day}日")
    set_cell_text(t0.rows[1].cells[6], f"星期{WEEK_CN[d.weekday()]}")
    doc.save(out_docx)
    print(f"✓ 基底已克隆并写入日期: {os.path.basename(out_docx)}")

    # 3. 结构自检
    doc = Document(out_docx)
    ok, issues = verify_against_signature(doc, sig)
    if ok:
        print("✓ 结构自检通过（行列/合并/标签行/字体属性 与黄金版一致）")
    else:
        print("✗ 结构自检未通过：")
        for i in issues:
            print("   -", i)
        print("  建议：检查黄金基底是否被修改，必要时从认证成品重建黄金版")
        return 1

    # 4. 隐患清单底稿
    if not args.no_hazard:
        src = find_prev_hazard_list(d)
        if src:
            dst_name = f"安全隐患巡查整改销项清单{d.month:02d}.{d.day:02d}.docx"
            dst = os.path.join(day_dir, dst_name)
            shutil.copy2(src, dst)
            print(f"✓ 隐患清单底稿已复制: {dst_name}")
            print(f"  来源: {src}")
        else:
            print("! 未找到昨日隐患清单终态件，跳过（需手动放置底稿）")

    # 5. input.md
    with open(INPUT_TPL, "r", encoding="utf-8") as f:
        tpl = f.read()
    tpl = tpl.replace("2026年8月X日", f"{d.year}年{d.month}月{d.day}日")
    tpl = tpl.replace("2026-08-X", date_str)
    tpl = tpl.replace("08.X.docx", f"{d.month:02d}.{d.day:02d}.docx")
    with open(os.path.join(day_dir, "input.md"), "w", encoding="utf-8") as f:
        f.write(tpl)
    print("✓ input.md 已生成（日期占位已替换）")

    print("\n" + "=" * 60)
    print("初始化完成。下一步：白天收集照片到 图片\\，原文粘贴进 input.md")
    print("=" * 60)
    return 0


if __name__ == "__main__":
    sys.exit(main())
