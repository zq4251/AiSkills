---
name: invoice-reimburse-package
version: 1.0.0
description: 发票报销配套工具 — 核验（查重+金额提取）+ 汇总（自动合计）+ 装订（封面汇总页+A4双格排版+分类分隔，合成报销册PDF）。配合 invoice-print-layout 使用，专补其"只排版不核验不汇总"的缺口。零填写，输出即干净。
author: 小铁
agent_created: true
triggers:
  - 发票报销
  - 报销核验
  - 报销汇总
  - 装订发票
  - 报销册
  - 发票查重
  - 生成报销单
  - reimburse
---

# 发票报销配套 Skill（核验 + 汇总 + 装订）

## 解决什么问题

`invoice-print-layout` 只做"省纸排版"，但报销真正要用的三件事它没做：

1. **核验** —— 发票号查重、金额有无漏提、扫描件要不要 OCR。
2. **汇总** —— 金额自动合计、按项目/类别分组，生成可交财务的汇总表。
3. **装订** —— 把"封面汇总表 + 发票"合成一本可直接提交的报销册，带页眉页脚、分类分隔。

本 skill 专门补这三层，与 `invoice-print-layout` 形成"粗糙拼图 → 标准报销包"的升级。

## 工作流（两步）

```
Step1 核验+汇总   verify_summary.py  →  invoice_data.json + 报销汇总表.md + 报销汇总表.xlsx
Step2 装订成册   bind_package.py     →  报销册_<project>.pdf
```

本 skill **零填写**：不要求用户提供任何额外信息，跑完两步即得可直接提交的报销册。

## 脚本一：verify_summary.py（核验 + 汇总）

扫描源目录所有发票 PDF，提取每张的 发票号 / 开票日期 / 价税合计金额 / 类别（按子目录），
按发票号查重，金额自动合计，输出三件套。

```bash
python verify_summary.py \
  --src "C:/Users/张谦/Desktop/报销/黄石二中" \
  --project 黄石二中 \
  --exclude 电费
```

参数：

| 参数 | 说明 | 默认 |
|------|------|------|
| `--src` | 含发票PDF的源目录（必填） | — |
| `--project` | 项目名称，用于标题/分类 | 空 |
| `--exclude` | 排除关键词（可多次，如 `--exclude 电费 --exclude 测试`） | 无 |

输出（均在 `--src` 目录内）：

- `invoice_data.json` —— 结构化数据，供 Step2 装订
- `报销汇总表.md` —— 明细 + 分类统计 + 核验提示
- `报销汇总表.xlsx` —— 金额自动合计（含「报销汇总」「分类统计」「核验提示」三页），可直接打印贴报销单

**核验逻辑**：同发票号出现两次 → 标重复；文本为空（疑似扫描件）→ 标需 OCR；金额/发票号未提取 → 标（待填）。所有提示同时写进 md/xlsx 的「核验提示」。

## 脚本二：bind_package.py（装订成册）

读取 `invoice_data.json`，生成可直接提交财务的报销册 PDF。

```bash
python bind_package.py \
  --data "C:/Users/张谦/Desktop/报销/黄石二中/invoice_data.json" \
  --separators
```

参数：

| 参数 | 说明 | 默认 |
|------|------|------|
| `--data` | invoice_data.json 路径（必填） | — |
| `--project` | 项目名称（覆盖 json） | json 内值 |
| `--separators` | 每个类别前插入分隔页 | 关 |
| `--out` | 输出PDF路径 | 源目录/报销册_<project>.pdf |

装订产物结构：

1. **封面汇总页**（中文，reportlab 生成）：项目名 + 发票明细表（序号/发票号/日期/金额/类别）+ 合计
2. **分类分隔页**（可选 `--separators`）：每个类别前插一页标题，物理装订时一眼可分
3. **发票排版页**：A4 每页 2 张，页眉标项目+日期，页脚标「第 X 页 / 共 Y 页」

## 依赖

- Python 3 + `pypdf`、`openpyxl`、`reportlab`（CJK 字体用内置 STSong-Light）
- 安装：`python -m pip install pypdf openpyxl reportlab`

## 适用场景

- 多项目报销（如黄石二中 / 大冶综合体）需要一本清晰、可核对的报销册
- 发票多、需自动查重与金额合计，减少手工出错
- 提交财务前生成标准化材料（汇总表 + 发票装订）

## 注意事项

1. 金额/发票号靠 PDF 文本正则提取，**电子发票准确率高，扫描件/图片PDF 需人工核对或先 OCR**（可用 `tencentcloud-ocr` skill）。
2. 所有「核验提示」（重复发票号 / 缺金额 / 疑似扫描件）务必人工确认后再提交。
3. 打印报销册请选「实际大小 / 100%」，勿选「适应页面」。
4. `invoice-print-layout` 仍可用于"只想省纸拼图、不要封面"的轻量场景；本 skill 是其升级配套。
5. 源目录中已生成的 `报销册_*.pdf` / `报销汇总表.*` / `invoice_data.json` 会被自动跳过，不会重复纳入。
