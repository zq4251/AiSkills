---
name: attendance-sheet-generator
description: >-
  Generate attendance workbooks from a monthly template (Excel .xlsx with a 姓名
  column + per-day columns + 符号 legend). Implements the "休假频率·每月满额·自然
  分布" model: every employee gets a GUARANTEED base of 4 rest days/month (no
  more zero-rest months) PLUS a per-month statutory-holiday quota (元旦1 / 春节7
  / 清明1 / 劳动节3 / 端午1 / 中秋1 / 国庆7). Statutory holidays MUST keep duty —
  rest is spread across the month, never all-rest, with a hard guarantee of ≥2 on
  duty every single day. Rest days are staggered/irregular per person so it looks
  like a real sheet. One random 事假× per month. Handles leap-year /
  28-29-30-31 day month lengths and a configurable yearly scope (e.g. 2021 from
  May, 2024 to June). Files are plain unprotected xlsx (freely hand-editable).
  Use when the user asks to "生成考勤表", "排班考勤", "按模板做全年考勤".
agent_created: true
---

# Attendance Sheet Generator (考勤表生成) — v4 每月满额·自然分布

## Rules enforced (v4, current)

1. **Guaranteed 4 days/month base** per person (`BASE=4`), so every employee
   rests ~4 days in EVERY month — no zero-rest months (the v3 ">30-day gap
   block" model caused some months to be skipped; that constraint was relaxed
   per user request).
2. **Holiday quota added on top**: per-month extra rest = `QUOTA[year][month]`
   (元旦1 / 春节7 / 清明1 / 劳动节3 / 端午1 / 中秋1 / 国庆7; same-month holidays
   summed, e.g. 2023 Jan = 元旦1+春节7 = 8). Monthly per-person total = 4+quota
   (e.g. Labor month 7, Spring-Festival/National month 11).
3. **Holidays keep duty**: rest is distributed across the whole month (NOT
   clustered on the holiday dates, because ≤8 off/day is a hard cap → ≥2 always
   on duty). Verified: e.g. 国庆 10/1 has multiple people on `√`.
4. **Irregular / natural**: each (person,month) uses its own seeded RNG to pick
   rest days, and people are processed in shuffled order → staggered, non-
   mechanical, no two people identical.
5. **Random 事假**: each month, 1 random employee gets 1 extra `事假 ×` day.
6. **Month length**: leap-year Feb 29 / 30 / 31; trailing day columns cleared +
   unbordered. Files are unprotected (hand-editable).

## Key data structures
- `QUOTA` — `{year: {month: extra_rest_days}}`. Update per year from the State
  Council holiday announcement. Note the yearly scope: 2021 starts May, 2024
  ends June (Sep/Oct absent from 2024).
- `BASE=4`, `MIN_ON=2` (→ `max_off = N-2 = 8`).

## Workflow
1. Load template `Sheet1`, read 10 names (rows 5-14), capture styles/merges.
2. For each month: `target = 4 + QUOTA`; for each person (shuffled order) pick
   `target` distinct days via seeded RNG where `day_off[d] < max_off` → fill `△`.
3. Add 1 random `事假 ×` for one person that month.
4. Deep-copy template styling per sheet, set title `YYYY年M月度考勤表`, day
   headers per month length, clear+unborder trailing columns, re-merge
   `A1:AF2` & `A15:AF19`.
5. Verify: zero zero-rest months; single-day max leave ≤8; leap/short months
   correct.

## CLI
`python generate_attendance.py --year 2022 --start 1 --end 12 --out 2022年度考勤表.xlsx`

## Output
One `.xlsx` per year (`YYYY年度考勤表.xlsx`), sheets named `YYYY年M月`.
