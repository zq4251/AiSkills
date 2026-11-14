# -*- coding: utf-8 -*-
"""assemble_json.py —— B4 机械装配器（v2.0 · 2026-10-17 · 旁路，不接主流程）

定位：把「已知、可确定」的字段从脚本一次装配好，模型只写「未识别/需判断」的 5 个字段。
      与 match_template.py「预分类、模型只确认近似/未命中」同一模式。

用法：
  python -P assemble_json.py <当日目录>                  # 装配并写 .process/
  python -P assemble_json.py <当日目录> --stats          # 只打印装配统计，不写盘
  python -P assemble_json.py <当日目录> --merge <补充.json>  # 机械 + 模型字段 → 生成内容.json
  python -P assemble_json.py <当日目录> --date 2026-10-13

输入：
  .process/施工情况提取.json（extract_xlsx.py 产出）
  .process/图片统一/（unify_pics.py 产出）
  .process/hazard_stat_YYYY-MM-DD.json（可选，隐患链产出；只取数字，不写文案）

产出：
  .process/生成内容_机械.json   12 个机械字段（可直接渲染）
  .process/待模型项.json        5 个待模型字段 + 已备素材（模型只填这 5 项）
  [--merge] .process/生成内容.json（覆盖前自动备份为 生成内容_备份_merge前.json）

退出码：
  0 = 装配成功
  1 = 装配完成但存在告警（区域缺失 / 图片目录为空 / 隐患统计缺失）
  2 = 前置缺失（当日目录、施工情况提取.json）
  3 = 解析异常（JSON 结构不符）
"""
import argparse
import json
import os
import shutil
import sys
from datetime import datetime

# 兄弟模块导入必须显式注入脚本目录（本脚本以 `python -P` 调用，-P 会剥离脚本目录）
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import region_group as _rg

WEEK_CN = ["一", "二", "三", "四", "五", "六", "日"]

# 区域顺序与合并规则（C-01 映射：两个宿舍 key 合并为「8#宿舍楼」）
REGION_ORDER = [
    ("3#教学楼", ["3#教学楼"]),
    ("5#综合楼", ["5#综合楼"]),
    ("6#、9#楼地下室", ["6#、9#楼地下室"]),
    ("8#宿舍楼", ["8-1#、8-2#宿舍楼", "8-3#、8-4#、8-5#宿舍楼"]),
    ("室外工程", ["室外工程"]),
]

# 机械字段 → 提取源（值路径）
WEATHER_MAP = {
    "上午天气": ("天气", "上午"),
    "下午天气": ("天气", "下午"),
    "最高最低气温": ("天气", "最高最低气温"),
    "湿度": ("天气", "湿度"),
    "风向": ("天气", "风向"),
    "风力": ("天气", "风力"),
}

MODEL_FIELDS = ["监理工作情况", "存在问题及处理", "整改情况", "今日进度完成情况", "明日计划分析"]


def load_json(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def cn_date(iso):
    y, m, d = iso.split("-")
    return f"{y}年{int(m)}月{int(d)}日"


def weekday_cn(iso):
    y, m, d = [int(x) for x in iso.split("-")]
    return "星期" + WEEK_CN[datetime(y, m, d).weekday()]


def date_from_dir(day_dir):
    """从 …\\2026年10月\\10月13日 反推 ISO 日期；失败返回 None。"""
    base = os.path.basename(os.path.normpath(day_dir))
    parent = os.path.basename(os.path.dirname(os.path.normpath(day_dir)))
    try:
        import re
        m = re.fullmatch(r"(\d{1,2})月(\d{1,2})日", base)
        my = re.fullmatch(r"(\d{4})年(\d{1,2})月", parent)
        if m and my:
            return f"{int(my.group(1)):04d}-{int(m.group(1)):02d}-{int(m.group(2)):02d}"
    except Exception:
        pass
    return None


def build_region_text(extract, src_key, title):
    """按 REGION_ORDER 装配「标题 + N、区域：条目；条目。」多行文本。"""
    warnings = []
    regions = extract.get("区域", {})
    blocks = [title]
    for i, (name, subs) in enumerate(REGION_ORDER, 1):
        lines = []
        for sub in subs:
            seg = regions.get(sub, {}).get(src_key, "")
            if not seg.strip():
                warnings.append(f"{src_key} 缺失: {sub}")
                continue
            lines += [x.strip() for x in seg.splitlines() if x.strip()]
        if not lines:
            continue
        blocks.append(f"{i}、{name}：" + "；".join(lines) + "。")
    return "\n".join(blocks), warnings


def sum_region_people(extract, key):
    """限定区域人数合计（不含全场口径，见 C-19）。"""
    total = 0
    for _, subs in REGION_ORDER:
        for sub in subs:
            total += int(extract.get("区域", {}).get(sub, {}).get(key, {}).get("总数", 0) or 0)
    return total


def build_mechanical(day_dir, extract, iso):
    mech = {"日期": cn_date(iso), "星期": weekday_cn(iso)}
    warn = []
    weather = extract.get("天气", {})
    for field, (grp, key) in WEATHER_MAP.items():
        v = str(weather.get(key, "") or "").strip()
        if v:
            mech[field] = v
        else:
            warn.append(f"天气缺失: {key}")

    people = str(extract.get("人数汇总", {}).get("今日写入R4", "") or "").strip()
    machine = str(extract.get("机械", {}).get("今日写入R5", "") or "").strip()
    if people:
        mech["各区域人数统计"] = people
    else:
        warn.append("人数汇总.今日写入R4 缺失")
    if machine:
        mech["现场作业机械"] = machine
    else:
        warn.append("机械.今日写入R5 缺失")

    pics_dir = os.path.join(day_dir, ".process", "图片统一")
    pics = []
    if os.path.isdir(pics_dir):
        pics = sorted(n for n in os.listdir(pics_dir)
                      if os.path.splitext(n)[1].lower() in (".jpg", ".jpeg", ".png"))
    if not pics:
        warn.append("图片统一目录为空")
    mech["图片"] = pics

    r7, w7 = build_region_text(extract, "今日计划", "施工进展情况（今日计划）")
    mech["施工进展情况今日计划"] = r7
    warn += w7
    return mech, warn


def build_pending(day_dir, extract, hazard, r15_skeleton):
    regions = extract.get("区域", {})
    progress = {}
    for name, subs in REGION_ORDER:
        item = {}
        for sub in subs:
            seg = regions.get(sub, {})
            if seg.get("今日计划") or seg.get("完成情况"):
                item[sub] = {"今日计划": seg.get("今日计划", ""), "完成情况": seg.get("完成情况", "")}
        if item:
            progress[name] = item

    # R9 现场巡视段区域预分组（2026-10-27 新增 · 规则 #7.1）
    # 机器给定「哪些条目属于同一区域」→ 模型只负责段内写句式，
    # 杜绝「一条一段 + 同楼栋连出多段」的退化（V1 实测近 8 日 7 天退化）。
    rg = _rg.build_skeleton(day_dir)

    people_today = sum_region_people(extract, "人数今日")
    people_tmw = sum_region_people(extract, "人数明日")

    hazard_facts = {}
    if hazard:
        total = hazard.get("total", 0) or 0
        new_found = hazard.get("new_found", 0) or 0
        hazard_facts = {
            "排查总数": total,
            "前期遗留": max(0, total - new_found),
            "当日发现": new_found,
            "已整改": hazard.get("done", 0),
            "未整改": hazard.get("undone", 0),
            "超期": hazard.get("undone_overdue", 0),
            "未到期": hazard.get("undone_notdue", 0),
            "口径提示": "数字唯一取本块；R11/R12 文案由模型按生成规则 #14 分工撰写",
        }

    return {
        "基准日": None,  # 由 main 填
        "待模型字段": [
            {
                "字段": "监理工作情况",
                "层位": "语义",
                "写什么": (
                    "三小节：现场巡视与验收 / 二、材料进场 / 三、安全巡查（规则 #7/#9）。"
                    "**现场巡视与验收必须按区域聚合：每个区域一段** —— "
                    "段头 `N、区域名：`，段内各条用 (1)(2)(3) 子序号衔接（每组独立从 (1) 起算），"
                    "同一区域的条目**不得拆成多段**（规则 #7.1）。"
                    "区域名与位序见下方「区域预分组」的段名，**不得自行另起段名**。"
                ),
                "已备素材": {
                    "区域预分组_用法": (
                        "**已由脚本按楼栋 token 预分组**（`region_group.py`，禁读图）："
                        "区域名 → 该区域条目清单，位序已定。"
                        "**须按此骨架落笔** —— 每段一个区域，段内条目保持清单原序 → 依次编 (1)(2)(3)。"
                        "一行含多个楼栋且分属不同区域时已自动拆分。"
                    ),
                    "区域预分组": rg["区域预分组"] if rg["区域预分组"] else
                                  "（input.md 无现场巡视条目或全部未识别 → 见「待人工确认」）",
                    "区域段名与位序": [name for name, _ in _rg.R9_REGION_ORDER],
                    "待人工确认": rg["待人工确认"] if rg["待人工确认"] else "无",
                    "模板匹配": ".process/模板匹配.json（命中→套用参考句式，近似/未命中→按 C-07 回模板清单）",
                    "input.md": "当日目录/input.md 的 ### 现场巡视与验收 / ### 材料进场 条目",
                },
                "禁用": "未命中条目禁止自创句式；缺【待填】不放行；禁止同一区域拆成多段",
            },
            {
                "字段": "存在问题及处理",
                "层位": "语义",
                "写什么": "R11 现状画像：总数/遗留/当日/已整改/未整改/时限分组/风险类型（规则 #14）",
                "已备素材": {"隐患统计": hazard_facts} if hazard_facts else {"隐患统计": "缺失（hazard_stat 未找到）"},
                "禁用": "不含处置动作与单据号",
            },
            {
                "字段": "整改情况",
                "层位": "语义",
                "写什么": "R12 处置留痕四件套：呼应句/处置动作/本日闭环点名/附件指引（规则 #14）",
                "已备素材": {"隐患统计": hazard_facts} if hazard_facts else {"隐患统计": "缺失"},
                "禁用": "禁止复述 R11 数字；两栏相似度须 <30%",
            },
            {
                "字段": "今日进度完成情况",
                "层位": "语义",
                "写什么": "逐区域：完成→「按施工计划完成。」；未完成→点名工序 + 「其余按施工计划完成。」（规则 #10）",
                "已备素材": {"区域计划与完成情况": progress},
                "禁用": "空 ≠ 无未完成（C-17），须逐区比对",
            },
            {
                "字段": "明日计划分析",
                "层位": "语义（仅尾段）",
                "写什么": "在计划骨架后补：人力对比句（数字已备）+ 重点关注 ≤5 条 + 工期满足结论",
                "已备素材": {
                    "计划骨架": r15_skeleton,
                    "人力": {"明日": people_tmw, "今日": people_today, "差": people_tmw - people_today,
                             "口径": "限定区域合计（C-19），仅陈述数字，禁用「人力充足」类表述"},
                },
                "禁用": "禁止改写计划骨架；禁止正面评价人力充足",
            },
        ],
    }


def do_merge(mech, pending, supplement):
    """机械 12 字段 + 模型补充 5 字段 → 完整 生成内容.json。缺项即报错。"""
    out = dict(mech)
    missing = []
    for k in MODEL_FIELDS:
        v = supplement.get(k, "")
        if not str(v).strip():
            missing.append(k)
        else:
            out[k] = v
    # 字段顺序对齐渲染脚本
    order = ["日期", "星期", "上午天气", "下午天气", "最高最低气温", "湿度", "风向", "风力",
             "各区域人数统计", "现场作业机械", "施工进展情况今日计划", "监理工作情况",
             "存在问题及处理", "整改情况", "今日进度完成情况", "明日计划分析", "图片"]
    ordered = {k: out[k] for k in order if k in out}
    return ordered, missing


def main():
    ap = argparse.ArgumentParser(description="B4 机械装配器（旁路）")
    ap.add_argument("day_dir")
    ap.add_argument("--date", default=None, help="基准日 YYYY-MM-DD（默认取提取 JSON / 目录名）")
    ap.add_argument("--stats", action="store_true", help="只打印统计，不写盘")
    ap.add_argument("--merge", default=None, help="模型补充 JSON，合并为 生成内容.json")
    args = ap.parse_args()

    day_dir = args.day_dir
    if not os.path.isdir(day_dir):
        print(f"[前置缺失] 当日目录不存在: {day_dir}")
        return 2
    ext_path = os.path.join(day_dir, ".process", "施工情况提取.json")
    if not os.path.isfile(ext_path):
        print(f"[前置缺失] 找不到 {ext_path}（先跑 extract_xlsx.py）")
        return 2
    try:
        extract = load_json(ext_path)
    except Exception as e:
        print(f"[解析异常] {ext_path}: {e}")
        return 3

    iso = args.date or extract.get("日期") or date_from_dir(day_dir)
    if not iso:
        print("[解析异常] 无法确定基准日（请用 --date）")
        return 3

    hazard_path = os.path.join(day_dir, ".process", f"hazard_stat_{iso}.json")
    hazard = load_json(hazard_path) if os.path.isfile(hazard_path) else None

    mech, warn = build_mechanical(day_dir, extract, iso)
    r15_skeleton, w15 = build_region_text(extract, "明日计划", "明日计划分析")
    warn += w15
    pending = build_pending(day_dir, extract, hazard, r15_skeleton)
    pending["基准日"] = iso

    print("=" * 56)
    print(f"B4 机械装配 · {iso}")
    print("=" * 56)
    print(f"机械字段 {len(mech)} / 待模型字段 {len(MODEL_FIELDS)}")
    for k, v in mech.items():
        s = ("、".join(v) if isinstance(v, list) else str(v)).replace("\n", "|")
        print(f"  [机械] {k}: {s[:64]}")
    print(f"  [待模型] {'、'.join(MODEL_FIELDS)}")
    print(f"  隐患统计: {'已接入（总数 %s）' % hazard.get('total') if hazard else '缺失'}")
    if warn:
        print(f"  告警 {len(warn)} 项: {'；'.join(warn)}")

    if args.stats:
        print("\n[--stats] 未写盘")
        return 1 if warn else 0

    out_mech = os.path.join(day_dir, ".process", "生成内容_机械.json")
    out_pend = os.path.join(day_dir, ".process", "待模型项.json")
    with open(out_mech, "w", encoding="utf-8") as f:
        json.dump(mech, f, ensure_ascii=False, indent=1)
    with open(out_pend, "w", encoding="utf-8") as f:
        json.dump(pending, f, ensure_ascii=False, indent=1)
    print(f"\n已写: {out_mech}\n已写: {out_pend}")

    if args.merge:
        if not os.path.isfile(args.merge):
            print(f"[前置缺失] 补充 JSON 不存在: {args.merge}")
            return 2
        try:
            supplement = load_json(args.merge)
        except Exception as e:
            print(f"[解析异常] {args.merge}: {e}")
            return 3
        merged, missing = do_merge(mech, pending, supplement)
        if missing:
            print(f"[合并失败] 模型字段缺失: {'、'.join(missing)}")
            return 1
        target = os.path.join(day_dir, ".process", "生成内容.json")
        if os.path.isfile(target):
            bak = os.path.join(day_dir, ".process", "生成内容_备份_merge前.json")
            shutil.copy2(target, bak)
            print(f"已备份原 生成内容.json → {bak}")
        with open(target, "w", encoding="utf-8") as f:
            json.dump(merged, f, ensure_ascii=False, indent=1)
        print(f"已合并并写: {target}（17 字段）")
    return 1 if warn else 0


if __name__ == "__main__":
    sys.exit(main())
