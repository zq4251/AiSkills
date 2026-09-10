# -*- coding: utf-8 -*-
"""施工情况 xlsx 机械提取器 v1（监理日报快车道组件，2026-09-03）

用途：20:00 拿到施工情况 xlsx 后，把纯机械的提取工作（区域映射、人数口径、机械、
天气、未完成候选）固化为本脚本，Agent 不再烧 token 读 xlsx，只做文本组装。

用法：
  python extract_xlsx.py --date 2026-09-03                    # 自动搜索微信落盘目录
  python extract_xlsx.py --xlsx <路径>                        # 显式指定 xlsx
  python extract_xlsx.py --date 2026-09-03 --json <输出.json>  # 指定输出（默认 stdout 只打印，--json 落盘）
  python extract_xlsx.py --date 2026-09-03 --no-weather       # 跳过天气接口

验收基准（2026-09-01 真实成品）：
  3#教学楼46人 5#综合楼39人 6#、9#楼地下室55人 8-1#/8-2# 79人 8-3#/8-4#/8-5# 82人 室外17人 总318人
  机械：挖机3台、桩机1台、压路机2台、推土机1台

退出码：0 成功 / 2 未找到 xlsx / 3 解析异常
"""
import sys, os, re, json, glob, argparse, urllib.request

WECHAT_FILE_BASE = r"C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\msg\file"
LAT, LON = 30.20, 115.04  # 黄石

# 区域规则：顺序敏感（8-1/8-3 必须在 3#/5# 之前，防止 '8-3#' 里的 '3#' 误命中）
REGIONS = [
    {"key": "8-1#、8-2#宿舍楼",      "match": "8-1",  "markers": ["8-1", "8-2"]},
    {"key": "8-3#、8-4#、8-5#宿舍楼", "match": "8-3",  "markers": ["8-3"]},
    {"key": "3#教学楼",              "match": "3#",   "markers": ["3#教学楼"]},
    {"key": "5#综合楼",              "match": "5#楼", "markers": []},
    {"key": "6#、9#楼地下室",        "match": "6#",   "markers": ["地下室区域人员配置", "地下室人员计划", "地下室人员"]},
    {"key": "室外工程",              "match": "室外", "markers": []},
]
DROP_PATTERNS = ["1#", "2#", "4#", "7#", "绿化", "机电", "消防"]
MACHINE_ORDER = ["挖机", "桩机", "压路机", "推土机", "吊车", "旋挖机", "强夯机", "汽车吊"]
MACHINE_RE = re.compile(r"([\u4e00-\u9fa5]{0,4}?(?:挖机|桩机|压路机|推土机|吊车|旋挖机|强夯机|汽车吊))\s*([一两二三四五六七八九十\d]+)\s*台")
CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10, "两": 2}
WMO = {0: "晴", 1: "多云", 2: "多云", 3: "阴", 45: "雾", 48: "雾", 51: "毛毛雨", 53: "毛毛雨", 55: "毛毛雨",
       61: "小雨", 63: "中雨", 65: "大雨", 66: "冻雨", 67: "冻雨", 71: "小雪", 73: "中雪", 75: "大雪",
       80: "阵雨", 81: "阵雨", 82: "阵雨", 85: "阵雪", 86: "阵雪", 95: "雷阵雨", 96: "雷阵雨", 99: "雷阵雨"}
WIND_SECTORS = ["北", "东北", "东", "东南", "南", "西南", "西", "西北"]


def cn_date(y, m, d):
    return f"{y}年{int(m)}月{int(d)}日"


def find_xlsx(date_iso):
    y, m, d = date_iso.split("-")
    month_dir = os.path.join(WECHAT_FILE_BASE, f"{y}-{int(m):02d}")
    pat = os.path.join(month_dir, f"*{cn_date(y, m, d)}施工情况*.xlsx")
    hits = sorted(glob.glob(pat), key=os.path.getmtime)
    return hits[-1] if hits else None


def to_num(s):
    s = s.strip()
    if s.isdigit():
        return int(s)
    return CN_NUM.get(s, 0)


def parse_people(text, markers):
    """人数解析三级策略：①区域标签总人数 ②合计/配置总人数 ③逐项加总。返回(总数, 依据, 明细)。"""
    if not text or not text.strip():
        return 0, "空", []
    t = re.sub(r"\s+", "", text)
    for mk in markers:
        i = t.find(mk.replace(" ", ""))
        if i >= 0:
            m = re.search(r"[:：]?\s*(\d+)\s*人", t[i + len(mk): i + len(mk) + 14])
            if m:
                return int(m.group(1)), f"标签匹配[{mk}]", [f"{mk}{m.group(1)}人"]
    m = re.search(r"(?:合计|人员配置|人员计划|人员)[:：]?(\d+)人", t)
    if m and "#" not in t[max(0, m.start() - 8):m.end() + 2]:
        return int(m.group(1)), "配置总人数", [m.group(0)]
    parts = re.findall(r"(?:工人|管理人员|管理)?(\d+)\s*(?:人|个)", t)
    vals = [int(x) for x in parts if int(x) > 0]
    return sum(vals), "逐项加总", vals


def parse_region_row(region_cell):
    for cfg in REGIONS:
        if cfg["match"] in region_cell:
            return cfg
    for dp in DROP_PATTERNS:
        if dp in region_cell:
            return None
    return None


def parse_xlsx(path, date_iso):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    header_idx, cols = None, {}
    for i, row in enumerate(rows[:6]):
        cells = [str(c).strip() if c is not None else "" for c in row]
        if "区域" in cells:
            header_idx = i
            for name in ["今日施工计划", "完成情况", "今日资源配置", "明日计划", "明日资源配置"]:
                if name in cells:
                    cols[name] = cells.index(name)
            break
    if header_idx is None:
        raise ValueError("未找到表头行（缺'区域'列）")
    need = ["今日施工计划", "完成情况", "今日资源配置", "明日计划", "明日资源配置"]
    missing = [n for n in need if n not in cols]
    if missing:
        raise ValueError(f"表头缺列: {missing}")

    regions, totals_row, dropped = {}, None, []
    for row in rows[header_idx + 1:]:
        cells = ["" if c is None else str(c).strip() for c in row]
        rci = region_col_idx(rows, header_idx)
        if len(cells) <= rci or len(cells) <= max(cols.values()):
            continue
        rcell = cells[rci]
        if not rcell:
            continue
        if "人数合计" in rcell:
            totals_row = cells
            break
        cfg = parse_region_row(rcell)
        if cfg is None:
            if any(c.strip() for c in cells):
                dropped.append(rcell.split("\n")[0])
            continue
        key = cfg["key"]
        ent = regions.setdefault(key, {"今日计划": "", "完成情况": "", "明日计划": "",
                                       "人数今日": {}, "人数明日": {}})
        for field, ci in cols.items():
            val = cells[ci] if ci < len(cells) else ""
            if field == "今日资源配置":
                ent["人数今日"] = format_people(*parse_people(val, cfg["markers"]))
            elif field == "明日资源配置":
                ent["人数明日"] = format_people(*parse_people(val, cfg["markers"]))
            else:
                tgt = {"今日施工计划": "今日计划", "完成情况": "完成情况", "明日计划": "明日计划"}[field]
                ent[tgt] = (ent[tgt] + "\n" + val).strip() if ent[tgt] else val
    if not regions:
        raise ValueError("未解析到任何保留区域")
    return regions, totals_row, dropped, cols


def region_col_idx(rows, header_idx):
    cells = [str(c).strip() if c is not None else "" for c in rows[header_idx]]
    return cells.index("区域")


def format_people(total, method, parts):
    return {"总数": total, "依据": method, "明细": parts}


def build_machinery(totals_row, regions, cols):
    """机械：优先'人数合计'行的今日计划/明日计划单元，其次室外区域文本。合并去重，固定排序。"""
    found = {}  # name -> {"今日":n,"明日":n}

    def scan(text, slot):
        for m in MACHINE_RE.finditer(text or ""):
            name = next((k for k in MACHINE_ORDER if k in m.group(1)), m.group(1))
            n = to_num(m.group(2))
            if n:
                found.setdefault(name, {})[slot] = n

    if totals_row:
        scan(totals_row[cols["今日施工计划"]] if cols["今日施工计划"] < len(totals_row) else "", "今日")
        scan(totals_row[cols["明日计划"]] if cols["明日计划"] < len(totals_row) else "", "明日")
    scan(regions.get("室外工程", {}).get("完成情况", ""), "今日")
    scan(regions.get("室外工程", {}).get("明日计划", ""), "明日")
    ordered = sorted(found.items(), key=lambda kv: MACHINE_ORDER.index(kv[0]) if kv[0] in MACHINE_ORDER else 99)
    return ordered


def fmt_machines(ordered, slot):
    items = [f"{name}{d[slot]}台" for name, d in ordered if slot in d]
    return "现场作业机械：" + ("、".join(items) + "。" if items else "无。")


def fetch_weather(date_iso):
    """Open-Meteo 黄石。失败返回 {}（SKILL 约定：降级留空，不臆造）。"""
    try:
        url = (f"https://api.open-meteo.com/v1/forecast?latitude={LAT}&longitude={LON}"
               f"&hourly=weather_code&daily=weather_code,temperature_2m_max,temperature_2m_min,"
               f"relative_humidity_2m_mean,wind_direction_10m_dominant,wind_speed_10m_max"
               f"&start_date={date_iso}&end_date={date_iso}&timezone=Asia%2FShanghai")
        with urllib.request.urlopen(url, timeout=10) as r:
            data = json.load(r)
        hourly = data["hourly"]["weather_code"]
        times = data["hourly"]["time"]

        def mode_code(h0, h1):
            cs = [c for t, c in zip(times, hourly) if h0 <= int(t[11:13]) < h1 and c is not None]
            if not cs:
                return None
            return max(set(cs), key=cs.count)
        am, pm = mode_code(8, 12), mode_code(12, 18)
        daily = data["daily"]
        tmax = round(daily["temperature_2m_max"][0])
        tmin = round(daily["temperature_2m_min"][0])
        hum = round(daily["relative_humidity_2m_mean"][0])
        deg = daily["wind_direction_10m_dominant"][0]
        wind_dir = WIND_SECTORS[int((deg + 22.5) % 360 // 45)] + "风"
        spd = daily["wind_speed_10m_max"][0]
        bounds = [6, 12, 20, 29, 39, 50, 62, 75, 89, 103]
        level = next((i + 1 for i, b in enumerate(bounds) if spd < b), 11)
        return {
            "上午": WMO.get(am, ""), "下午": WMO.get(pm, ""),
            "最高最低气温": f"{tmax}/{tmin}", "湿度": str(hum),
            "风向": wind_dir, "风力": f"{level}级",
            "_备注": "天气由 Open-Meteo 自动获取，数值与体感不符可改",
        }
    except Exception as e:
        return {"_备注": f"天气接口失败已留空降级: {e}"}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", help="YYYY-MM-DD")
    ap.add_argument("--xlsx", help="显式指定施工情况 xlsx 路径")
    ap.add_argument("--json", help="输出 JSON 路径（默认仅打印）")
    ap.add_argument("--no-weather", action="store_true")
    args = ap.parse_args()
    if not args.xlsx and not args.date:
        print("需要 --date 或 --xlsx", file=sys.stderr)
        sys.exit(2)

    xlsx = args.xlsx or find_xlsx(args.date)
    if not xlsx or not os.path.exists(xlsx):
        print(f"[退出码2] 未找到施工情况 xlsx（date={args.date}，搜索 {WECHAT_FILE_BASE}）", file=sys.stderr)
        sys.exit(2)
    date_iso = args.date
    if not date_iso:
        m = re.search(r"(\d{4})年(\d{1,2})月(\d{1,2})日", os.path.basename(xlsx))
        date_iso = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}" if m else ""

    try:
        regions, totals_row, dropped, cols = parse_xlsx(xlsx, date_iso)
    except Exception as e:
        print(f"[退出码3] 解析异常: {e}", file=sys.stderr)
        sys.exit(3)

    # 人数汇总（含全场合计对比，全场数字仅供对比、不写进日报——复盘#4 口径）
    full_today = full_tmr = ""
    if totals_row:
        ci = cols["今日施工计划"]
        if ci < len(totals_row):
            mm = re.search(r"合计人数(\d+)人", totals_row[ci] or "")
            full_today = mm.group(0) if mm else ""
        ci = cols["明日计划"]
        if ci < len(totals_row):
            mm = re.search(r"合计人数(\d+)人", totals_row[ci] or "")
            full_tmr = mm.group(0) if mm else ""

    def people_summary(slot):
        seg, total, bad = [], 0, False
        # 成品惯例顺序：3#→5#→6#9#→8-1/8-2→8-3/4/5→室外
        display = [REGIONS[2], REGIONS[3], REGIONS[4], REGIONS[0], REGIONS[1], REGIONS[5]]
        for cfg in display:
            ent = regions.get(cfg["key"])
            if not ent:
                continue
            ppl = ent["人数今日" if slot == "今日" else "人数明日"]
            if not ppl or ppl.get("总数") in (None, 0) and ppl.get("依据") != "空":
                seg.append(f"{cfg['key']}【待填】")
                bad = True
                continue
            seg.append(f"{cfg['key']}{ppl['总数']}人")
            total += ppl["总数"]
        s = "各区域人数统计：" + "，".join(seg) + "。"
        if not bad:
            s += f"限定区域施工总人数{total}人。"
        return s, total, bad

    sum_today, total_today, bad_t = people_summary("今日")
    sum_tmr, total_tmr, bad_m = people_summary("明日")
    machines = build_machinery(totals_row, regions, cols)

    # R13 未完成候选（来自保留区域完成情况；孤立"未完成"段并入前段防丢工序名）
    pending = []
    for cfg in REGIONS:
        ent = regions.get(cfg["key"])
        if not ent:
            continue
        segs = [s.strip() for s in re.split(r"[\n；;]", ent["完成情况"]) if s.strip()]
        merged = []
        for s in segs:
            if s == "未完成" and merged:
                merged[-1] += "未完成"
            else:
                merged.append(s)
        for line in merged:
            if "未完成" in line:
                pending.append({"区域": cfg["key"], "原文": line.strip()})

    # 待确认清单
    confirm = []
    if bad_t:
        confirm.append("今日有区域人数未解析出，已在汇总中留【待填】，请人工补全")
    if bad_m:
        confirm.append("明日有区域人数未解析出（明日人数用于计划分析，不进 R4）")
    if full_today:
        confirm.append(f"全场口径 {full_today}（如有明日则 {full_tmr}）仅供对比，严禁写入日报（复盘#4）")
    if dropped:
        confirm.append("已按规则丢弃区域: " + "、".join(dropped) + "（若含南大门/看台/连廊等需保留的内容请人工并入）")
    if machines and not any("今日" in d for _, d in machines):
        confirm.append("今日机械未提取到，R5 请人工核对")

    out = {
        "日期": date_iso,
        "来源xlsx": xlsx,
        "天气": {} if args.no_weather else fetch_weather(date_iso),
        "人数汇总": {"今日写入R4": sum_today, "明日用于计划分析": sum_tmr,
                     "全场今日": full_today, "全场明日": full_tmr},
        "机械": {"今日写入R5": fmt_machines(machines, "今日"),
                  "明日参考": fmt_machines(machines, "明日"), "明细": machines},
        "区域": regions,
        "未完成候选R13": pending,
        "待确认": confirm,
    }
    js = json.dumps(out, ensure_ascii=False, indent=2)
    if args.json:
        os.makedirs(os.path.dirname(os.path.abspath(args.json)), exist_ok=True)
        with open(args.json, "w", encoding="utf-8") as f:
            f.write(js)
        print(f"已写入: {args.json}")
    print(js)


if __name__ == "__main__":
    main()
