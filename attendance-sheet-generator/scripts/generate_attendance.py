# -*- coding: utf-8 -*-
"""
考勤表生成器 v4（休假频率·每月满额·自然分布）

规则（v4，按用户最新纠正）：
  - 每人每月基础休假 BASE=4 天（不含法定节假日），保证"每月都接近满4天"，
    不再出现某月为0的情况（放宽了 v3 的">30天间隔"约束）。
  - 法定节假日按当月配额【额外增加】休假天数，且分散安排（不集中在节假日当天，
    因为要保证值班）：当月每人休假 = 4 + 当月节假日配额。
      元旦1 / 春节(过年)7 / 清明1 / 劳动节3 / 端午1 / 中秋1 / 国庆7
  - 节假日也要有人值班、不能一起休息：任何一天硬保 ≥2 人在岗（单日休假≤8）。
  - 休假日在每人之间【错开、不规律】(各自随机种子)，像正常考勤表，无固定规律。
  - 每月随机 1 人额外请假 1 天 → 事假×。
  - 月长按日历（闰年2月29/30/31），多余日期列清空去边框。
  - 文件为普通 xlsx、无保护，可自由手动修改。

用法：python generate_attendance.py --year 2021 --start 5 --end 12 --out X.xlsx
"""
import os, calendar, copy, random, argparse
import openpyxl
from openpyxl.styles import Border
from openpyxl.utils import get_column_letter

TEMPLATE = r"C:/Users/张谦/Desktop/考勤表/九医院考勤.xlsx"
ON, OFF, SHI = "√", "△", "×"
BASE = 4
MIN_ON = 2                      # 任何一天至少在岗人数

# 当月法定节假日额外休假配额（每人）。合并同月多个节日。
QUOTA = {
    2021: {5:3, 6:1, 9:1, 10:7},
    2022: {1:1, 2:7, 4:1, 5:3, 6:1, 9:1, 10:7},
    2023: {1:8, 4:1, 5:3, 6:1, 9:1, 10:7},   # 元旦1 + 春节7
    2024: {1:1, 2:7, 4:1, 5:3, 6:1},         # 截止6月
}

def month_target(year, month):
    return BASE + QUOTA.get(year, {}).get(month, 0)

def generate_year(year, start_m, end_m, template, out_path):
    wb_src = openpyxl.load_workbook(template)
    ws_src = wb_src["Sheet1"]
    people = [str(ws_src.cell(row=5+i, column=1).value).strip() for i in range(10)]
    N = len(people); maxcol = ws_src.max_column
    max_off = N - MIN_ON               # 单日最多休假 = 8
    wb_out = openpyxl.Workbook(); wb_out.remove(wb_out.active)
    for m in range(start_m, end_m+1):
        days = calendar.monthrange(year, m)[1]
        target = month_target(year, m)
        ws = wb_out.create_sheet(title=f"{year}年{m}月")
        for row in ws_src.iter_rows(min_row=1, max_row=ws_src.max_row, max_col=maxcol):
            for c in row:
                cell = ws.cell(row=c.row, column=c.column)
                cell.value = copy.copy(c.value) if c.value is not None else None
                if c.has_style:
                    cell.font=copy.copy(c.font); cell.border=copy.copy(c.border)
                    cell.fill=copy.copy(c.fill); cell.alignment=copy.copy(c.alignment)
                    cell.number_format=copy.copy(c.number_format)
        ws["A1"] = f"{year}年{m}月度考勤表"
        for col in range(2, maxcol+1):
            dn = col-1
            ws.cell(row=4, column=col).value = dn if dn <= days else None

        marks = [[ON]*days for _ in range(N)]
        day_off = [0]*days             # 每天已休假人数
        # 每人随机挑 target 天休假，错开、不规律，单日≤max_off
        order_people = list(range(N))
        random.Random(f"{year}-{m}-order").shuffle(order_people)
        for i in order_people:
            rng = random.Random(f"{year}-{m}-{i}")
            all_days = list(range(1, days+1)); rng.shuffle(all_days)
            got = 0
            for d in all_days:
                if got >= target: break
                if day_off[d-1] < max_off and marks[i][d-1] == ON:
                    marks[i][d-1] = OFF; day_off[d-1]+=1; got+=1
            # 若容量不足（极端），放宽到不超过 max_off 已保证；忽略缺口
        # 每月随机1人 事假×（额外1天）
        rng = random.Random(f"{year}-{m}-shi")
        rp = rng.randint(0, N-1)
        free = [d for d in range(1, days+1) if marks[rp][d-1]==ON and day_off[d-1] < max_off]
        if free:
            d = rng.choice(free); marks[rp][d-1]=SHI; day_off[d-1]+=1

        for i in range(N):
            ws.cell(row=5+i, column=1).value = people[i]
            for dn in range(1, days+1):
                cell = ws.cell(row=5+i, column=1+dn)
                cell.value = marks[i][dn-1]
            for dn in range(days+1, maxcol):   # 清空多余日期列
                cell = ws.cell(row=5+i, column=1+dn)
                cell.value = None; cell.border = Border()
        ws.column_dimensions["A"].width = 8.69
        for col in range(2, maxcol+1):
            ws.column_dimensions[get_column_letter(col)].width = 5.0
        for r in range(1, ws_src.max_row+1):
            if r in ws_src.row_dimensions and ws_src.row_dimensions[r].height:
                ws.row_dimensions[r].height = ws_src.row_dimensions[r].height
        ws.merge_cells("A1:AF2"); ws.merge_cells("A15:AF19")
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb_out.save(out_path)
    return out_path

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=TEMPLATE)
    ap.add_argument("--year", type=int, required=True)
    ap.add_argument("--start", type=int, default=1)
    ap.add_argument("--end", type=int, default=12)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    print("已生成:", generate_year(a.year, a.start, a.end, a.template, a.out))

if __name__ == "__main__":
    main()
