---
name: 安全隐患汇报生成
description: 依据 hazard-rectification-stat 产出的统计 JSON，生成《安全隐患巡查整改情况汇报》docx，含三节（监理日志登记版 / 领导汇报版 / 同事信息同步版）。输出平白直述、不使用任何括号补充内容。触发词：安全隐患汇报、生成汇报、写汇报、安全隐患情况汇报、领导汇报、同事同步、各栋楼问题数。
version: 1.0.0
agent_created: true
---

# 安全隐患汇报生成

把「hazard-rectification-stat」统计 skill 的 JSON 结果，组装为一份给三类受众的汇报 docx。

## 前置

- 必须先跑 `hazard-rectification-stat` skill，生成 `<docx父目录>/.process/hazard_stat_<date>.json`。
- 受管 Python：`PY="C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"`

## 输出风格铁律（用户明确偏好）

- **平白直述，不使用任何括号 `（）()` 补充内容**。补充说明直接写进句子。
- 占比、风险子类、部位说明、状态、序号、日期一律不括注。
- 统计 skill 的 `building_report` 已默认去括号；本脚本再兜底清洗一次。

## 三节结构（单文件）

| 节 | 受众 | 内容 |
|---|---|---|
| 一、监理日志登记用｜存在问题及处理情况 | 登记入监理日志 | 存在问题（总数/已整改/未整改/集中楼栋/零整改楼栋）+ 整改情况（本日新增闭环期限 + 复查要求） |
| 二、领导汇报版｜存在问题、整改情况及逐区域隐患 | 领导 | 总体 + 楼栋分布表 + 逐区域隐患（building_report）+ 到期二分 + 重点风险 + 复核结论 |
| 三、同事信息同步版｜各栋楼问题数 | 同事 | 各栋楼问题数表（总数/已闭环/未整改）+ 本日新增分布 |

## 数据驱动（不可硬编码楼栋名）

- 集中楼栋、零整改楼栋、本日新增分布均从 JSON 实时计算，不写死「3号楼/8-2号楼」等具体楼栋。
- 风险类型总结用固定模板短语（临边防护及高处坠落、文明施工及触电），不臆造具体楼层事例。
- 具体隐患分布交给「三、各楼栋隐患情况」逐区域呈现。

## 用法

```bash
PY="C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
SK="C:/Users/张谦/DoubaoWork/skills/安全隐患汇报生成"
DOC="D:/项目/黄石二中/监理日志/2026年8月/8月3日/安全隐患巡查整改销项清单08.03.docx"

"$PY" "$SK/scripts/gen_report.py" "$DOC"
#   可选：--stat <指定json>  --date YYYY-MM-DD（定位 .process 内 stat json）
```

成品：`工作目录根/安全隐患汇报_<YYYYMMDD>.docx`（如 `安全隐患汇报_20260803.docx`）。
过程 JSON 留在 `.process/`，根目录只留成品。

## 复核

生成后回读全文，确认：(1) 无括号字符；(2) 合计 = 已整改 + 未整改；(3) 未整改 = 已逾期 + 未到期。
