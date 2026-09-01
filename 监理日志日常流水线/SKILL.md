---
name: 监理日志日常流水线
description: 黄石二中《安全隐患巡查整改销项清单》每日固定工序的总编排——一句话触发（V8 蓝图）：昨日清单自动定位→当日目录初始化→跨日去重→补全OCR→模板化→排版→统计→封面核对/回写→三版汇报，并内嵌治理铁律（.process/ 中转、_V{n} 命名、去括号输出、页数标记归属去重、封面页码定位、图片白名单红线）。用于一键遵循标准工序、根治重复踩坑。触发词：跑流水线、日常流水线、走一遍工序、监理日志全流程、销项清单全流程、今天的安全隐患清单怎么处理。
version: 2.2.0
agent_created: true
---

# 监理日志日常流水线（总编排）

黄石二中安全隐患销项清单的每日固定工序。把四个既有 skill 串成一条线，并把用户反复强调的治理铁律内嵌为**强制规则**，避免每次重新踩坑。

## 治理铁律（每次执行 MUST 遵守，用户反复提醒）

1. **`.process/` 中转**：所有过程文件（备份、中间 docx、提取图、统计 JSON、调试脚本）一律落 `<docx父目录>/.process/`，根目录只留成品（交付 docx / pdf、源图片文件夹、昨日参照 docx）。禁止把任何过程文件直写根目录。
2. **命名约定**：交付件用 `_V1/_V2/_V3…` 版本递增；备份固定单份 `源文件名_备份_收口前.docx`（落 `.process/`，覆盖式），由 自动填表 skill 的 finalize 统一写入 `.process/`，根目录不残留。
3. **输出风格**：所有对外文档（汇报、纪要）平白直述，**不使用任何括号 `（）()` 补充内容**。
4. **页数标记归属**：标题段落 `第 N 页 / 共 M 页` 的 `共 M 页 = ceil(该栋数据行数 / 3)`，由「跨日去重」skill 在删行后自动回写；**排版 skill 不碰页码标记**。两者无冲突。
5. **封面页码定位（表0=封面）**：封面「安全巡查日报表」= 文档**第 1 页（表 0）**，正文楼栋明细 = **第 2 页起（表 1~N）**。所有正文处理 skill（跨日去重 / 排版 / 自动填表 / 统计）**一律跳过表0**（已按「楼栋：X」段落 + 表挂载适配）。正文「第 N 页 / 共 M 页」为**楼栋内部计数**，不含封面。封面数字（前期遗留/当日发现/已整改/未整改/合计）与报表编号（单 Q `Q/WHB/R13-34-265-YYYYMMDD`）由 `coversheet_build.py` 核对/回写；**封面结构以当日手工版为准保持不动**（不删行不增行）。2026-08-14 起封面表0 为 **4 列数字**（前期遗留/当日发现/已整改/未整改），脚本按表头自动识别列模式（含「前期遗留」→4 列，否则 3 列兼容旧版）；前期遗留 = 总条数 − 当日发现，且 前期遗留+当日发现 = 已整改+未整改 = 总条数。

## 一步触发模式（V8 蓝图，2026-08-10 定稿）

用户说「跑流水线」→ 按 V8 六阶段依序执行，**断点处必须停下等用户明确指令**，未确认绝不触发下一阶段。

### 前置约定（用户拍板）
- 初始化约束：**每日初始化 4 项内容**（监理日报 / input.md / 隐患清单 / 图片+隐患图片空文件夹）与命名、不复制项，见本 skill `初始化约束.md`，执行初始化时逐项核对
- 昨日清单参照：**AI 按日期自动定位**，不再依赖手动复制
- 图片来源：**用户手动留存当日文件夹**（建议 `当日目录/隐患图片/`）；非水印图**文件名即隐患描述**；水印图走 OCR/多模态；整改后图 `_后` 后缀
- 断点：**保留关键断点**（去重确认、OCR 采信确认）

### 执行序（判定 → 触发脚本 → 查退出码）

```bash
PY="C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
SKF="C:/Users/张谦/AISkills/监理日志日常流水线"
DATE=$(date +%F)   # 或显式传 --date YYYY-MM-DD
```

> ⚠ 技能真实路径是 `C:/Users/张谦/AISkills/`，`C:/Users/张谦/.workbuddy/skills/` 是指向它的 junction，两者同一份文件，脚本路径用 AISkills 更稳。
> ⚠ **不要给调用加 `-P`**：`init_today.py` 依赖同目录 `import locate_yesterday`，`-P`（PYTHONSAFEPATH）会把脚本目录踢出 `sys.path`，直接 ModuleNotFoundError。需要隔离时改用 `PYTHONPATH="$SKF/scripts"`。

1. **初始化（无断点，4 项清单，见 `初始化约束.md`）**：`"$PY" "$SKF/scripts/init_today.py" --date $DATE` 负责 ① 当日目录 ③ 隐患清单底稿；AI 再手动补建 ① 监理日报复制改名 ② input.md 改今日信息 ④ `图片\` `隐患图片\` 空文件夹。**完成必须回读校验 4 项全到位**（缺项即遗漏，2026-08-27 曾漏监理日报本体）。退出码 0=成功 / 1=无昨日清单，提示人工新建。约束文件：`$SKF/初始化约束.md`
2. **昨日定位（无断点）**：`"$PY" "$SKF/scripts/locate_yesterday.py" --date $DATE` → stdout 昨日清单路径（退出码 0 / 1 目录缺 / 2 文件缺 / 3 歧义→请用户指定）
3. **阶段1 跨日去重**：今日含昨日已闭环遗留（有整改后照片）或空白行时执行：
   `hazard_crossday_dedup.py --yesterday <上步路径> --today <当日清单> --dry-run` → **断点1：用户「确认去重」/「跳过去重」** → 正式执行（自动备份 + 页码回写）
4. **阶段2/3 补全**：`scan.py` 扫待填行（A 内容已有 / B 水印图）；`import_images.py <当日目录> [--recursive]` 扫图片候选（文件名即描述 / 水印需读图）→ AI 读 pending + candidates 生成 items.json → **断点2：输出 OCR/文件名原文对照表，用户「确认采信」** → `fill.py` 写入
5. **阶段4 排版**：`layout_chain.py <当日清单> --date <YYYY年M月D日>`（查退出码，图片零丢失复核）
6. **阶段5 统计**：`hazard_stat.py <当日清单>` → `.process/hazard_stat_<date>.json`
7. **阶段5.5 封面核对/回写（2026-08-11 新增）**：`coversheet_build.py <当日清单> --yesterday <昨日清单>`（默认 `--verify` 只读核对封面数字 vs 正文统计 + 编号单 Q 检查，输出 `.process/<清单>_封面核对.txt` 待确认清单）；核对有差异且用户确认后 → `--write` 回写（自动备份 `.process/`）。8月11日 手工版封面保持不动，仅核对。
8. **阶段6 三版汇报**：`gen_report.py <当日清单>` → 根目录 `安全隐患汇报_<YYYYMMDD>.docx`
9. **异常处理**：任何脚本退出码非 0 → **停止当前任务流**，报告退出码并提示「脚本级安全退出，请检查本地环境」，.process 备份保留，严禁改文本掩盖或重跑

### 图片导入约定（固化，V8 改造点 C）

| 图片类型 | 用户动作 | AI 处理 |
|---|---|---|
| 非水印图 | 文件名改为隐患描述，如 `3号楼五层电缆拖地.jpg` | 文件名解析楼栋/楼层/描述 → 生成三段式条目 |
| 水印图 | 不改名（水印自带「施工内容」） | 多模态读图 / tencentcloud-ocr 提取水印 → 原文对照表 → 断点2 |
| 整改后照片 | 文件名带 `_后` 后缀 | 与隐患图配对，**不生成新条目**（跨日去重依据） |

楼栋关键词：3号楼 / 5号楼 / 8-1~8-4号楼 / 运动场 / 地下室（`import_images.py` 内置归一化，2026-08-09 实测 8 表对齐；8-5、6号体育馆留备选）。文件名未识别楼栋/楼层/描述 → 一律进待补全清单，**绝不臆造**。
⚠ 红线：只写 col0/1/2/4，col3 隐患图片 / col5 整改后照片白名单禁写；**绝不用 doc_modify_table_region 整表写回**（历史事故：图片列被清空永久丢失）。图片嵌入 docx 由用户手动操作，本流水线不自动插图。

## 标准工序（按序执行）

> 工作目录约定：`D:\项目\黄石二中\监理日志\YYYY年M月\M月D日`（按当天日期类推）。源文件 `安全隐患巡查整改销项清单MMDD.docx`。

### 步骤 1 · 自动填表（补全空行，可选）
- skill：`安全隐患自动填表`（scan → fill → finalize，全程 `.process/` 中转，`_V{n}` 收口）。
- ⚠ 含 AI 生成内容，须走「待补全清单」机制，**绝不臆造**楼层/责任人。
- 仅当源文件有未填行时执行；纯手工已填好的终版跳过本步。

### 步骤 2 · 跨日去重（仅次日清理遗留时）
- skill：`hazard-crossday-dedup`（--yesterday 昨日.docx --today 今日.docx）。
- **破坏性操作**：先用 `--dry-run` 预览待删清单（已闭环遗留 + 空白行），**经用户确认再正式执行**。
- 执行后自动回写每栋 `共 M 页` 标记、生成 `.process/` 内清理报告。
- 非次日或无需清理时跳过本步。

### 步骤 3 · 排版规范化（必做收尾）
- skill：`安全隐患排版修改`，统一用官方串联入口 `layout_chain.py`（自动备份进 `.process/` → 中转链式跑 → 收口覆盖活文件 → 默认清空中转 → 复核图片零丢失）。
  ```bash
  PY="C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
  SKF="C:/Users/张谦/AISkills/安全隐患排版修改"
  "$PY" "$SKF/layout_chain.py" "<清单.docx>" [--date YYYY年M月D日]
  ```

### 步骤 4 · 统计 + 汇报（交付三节汇报）
- 统计：`hazard-rectification-stat` → JSON 落 `.process/hazard_stat_<date>.json`（默认）。
- 汇报：`安全隐患汇报生成` → `工作目录根/安全隐患汇报_<YYYYMMDD>.docx`（三节，去括号平白直述）。
  ```bash
  SKS="C:/Users/张谦/AISkills/hazard-rectification-stat"
  SKR="C:/Users/张谦/AISkills/安全隐患汇报生成"
  "$PY" "$SKS/scripts/hazard_stat.py" "<清单.docx>"
  "$PY" "$SKR/scripts/gen_report.py" "<清单.docx>"
  ```

### 步骤 4.5 · 封面核对/回写（2026-08-11 新增，08-14 升级 4 列）
- skill：`监理日志日常流水线`（本 skill）`scripts/coversheet_build.py`
- 封面「安全巡查日报表」= 表0（第1页）；核对封面数字（前期遗留/当日发现/已整改/未整改/合计）与正文统计是否一致，检查编号单 Q 格式。
- 默认只读核对，输出待确认清单 `.process/<清单>_封面核对.txt`；有差异且人工确认后 `--write` 回写（自动备份）。
- 提供 `--yesterday` 可推导「当日发现」（今日正文中非昨日遗留的行数）。
- 列模式：脚本按封面 R4 表头自动识别（含「前期遗留」→ 4 列：前期遗留/当日发现/已整改/未整改；否则 3 列旧版兼容）。前期遗留 = 总 − 当日发现。
- ⚠ 已知坑位（2026-08-14 修复固化）：① write 模式合计行累加前必须重置 `region_total`，否则 verify 与 write 两段累加导致合计翻倍；② 楼栋名映射须按数字前缀匹配正文真实楼栋名（正文 `5#` 不能映射成 `5号楼`，否则 5# 整栋漏统计）。两处均已修复，回归时勿回退。
  ```bash
  SKF="C:/Users/张谦/AISkills/监理日志日常流水线"
  "$PY" "$SKF/scripts/coversheet_build.py" "<清单.docx>" --yesterday "昨日.docx"   # 只读
  "$PY" "$SKF/scripts/coversheet_build.py" "<清单.docx>" --yesterday "昨日.docx" --write  # 回写
  ```

## 工序顺序说明

填表 → 去重 → 排版 → 统计 → 封面核对/回写 → 汇报。去重在排版前，使排版面对的是最终行数；若当日无遗留清理可省去重。封面核对依赖正文统计与昨日清单（当日发现），故置于统计后；统计汇报永远最后，依据最终台账。

## 各 skill 接口速查

| skill | 关键入口 | 落点 |
|---|---|---|
| 监理日志日常流水线（本 skill） | init_today.py / locate_yesterday.py / import_images.py / coversheet_build.py | 当日目录初始化（4 项清单见 `初始化约束.md`）、昨日清单定位、图片候选扫描、封面核对/回写 |
| 安全隐患自动填表 | scan.py / fill.py / verify.py / finalize.py | `.process/` 中转，`_V{n}` + `_备份_收口前` 收口 |
| hazard-crossday-dedup | hazard_crossday_dedup.py --yesterday --today [--dry-run] | `.process/` 备份 + 报告 + 回写页码 |
| 安全隐患排版修改 | layout_chain.py <docx> [--date] | `.process/排版_链/` 中转，成品覆盖活文件 |
| hazard-rectification-stat | hazard_stat.py <docx> [--date] [--out] | `.process/hazard_stat_<date>.json` |
| 安全隐患汇报生成 | gen_report.py <docx> [--stat] | 根目录 `安全隐患汇报_<YYYYMMDD>.docx` |

## 复核清单（每次交付前）

- [ ] 根目录无过程文件（备份/中间 docx/调试脚本全在 `.process/`）
- [ ] 交付 docx 图片零丢失（排版前后比对）
- [ ] 汇报全文无括号字符
- [ ] 统计数字自洽：合计 = 已整改 + 未整改；未整改 = 已逾期 + 未到期
- [ ] 封面核对：封面数字（当日发现/已整改/未整改/合计）= 正文统计，编号单 Q 格式（`coversheet_build.py --verify` 通过）
- [ ] 去重（若执行）经 dry-run 确认、页码标记正确回写
