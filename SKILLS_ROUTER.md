# AISkills 调用映射（Skill Router）

> 生成时间：2026-10-13 ｜ 最近更新：2026-10-28（新增 `扫描件合并`）｜ 覆盖范围：`C:\Users\张谦\AISkills` 下 75 个用户 Skill
> **治理更新 2026-10-13**：隐患销项清单链收敛为唯一主入口 `安全隐患清单流水线-10月版`；日报链收敛为唯一主入口 `监理日报自动生成`；`监理日志日常流水线` 改为「日常工作总纲 + 两链共用真源容器」。详见各 skill 的「定位」节。
> 用途：让任意 Agent（WorkBuddy / Codex / 豆包工作台等）拿到一句话需求后，**一步定位该调用哪个 Skill**。
> 维护：新增/删除 Skill 后重跑扫描脚本刷新本表。

---

## 0. 怎么用（三步）

1. **匹配触发词** —— 在 §1 速查表里按用户原话找「触发词」列。
2. **定位目录** —— 得到 Skill 目录名（= `~/AISkills/<目录名>`）。
3. **执行** —— 读取 `~/AISkills/<目录名>/SKILL.md`，按其中流程执行。SKILL.md 是唯一执行依据，本表只做路由。

> 优先级：**总入口/流水线类 Skill 优先于单点 Skill**（见 §3、§4）。
> 命中多个时，取 §4 的优先级裁定。

---

## 1. 触发词 → Skill 速查表（核心）

### 1.1 安全隐患 / 销项清单（13 个）

| 用户意图 / 触发词 | Skill 目录 | 说明 |
|---|---|---|
| 安全隐患清单、隐患清单、销项清单、生成安全隐患清单、隐患清单流水线、今天的安全隐患清单怎么处理、跑流水线、日常流水线、走一遍工序、销项清单全流程 | `安全隐患清单流水线-10月版` | **唯一主入口流水线**（`run_hazard.py`，12 步 + 交付闸门 A–L 共 13 项）。任一环节都走它 |
| 日常工作总纲、两链契约、开工前必读、默认策略、启动契约、初始化约束；**每日两条链的适用范围／核心规则／输出格式**；开工卡、当日状态卡、需你裁定、交付闸门 | `监理日志日常流水线` | **已不是隐患链入口**；现为「日常工作统一入口 + 三段式契约 + 两链共用真源容器」（2026-10-13 D1；2026-11-04 升 v4.0.0 三段式重构） |
| 跨日去重、隐患遗留清理、闭环去重、昨日已整改遗留、清理今日台账 | `hazard-crossday-dedup` | 删除跨日遗留的已闭环隐患行 |
| 自动填表、填销项清单、补全隐患台账、隐患自动补录、生成整改措施、填隐患内容 | `安全隐患自动填表` | 扫描两类待填行并补全（禁读图） |
| 根据隐患库补全、按隐患库补全、隐患库匹配填充 | `隐患知识库补全` | 按本地 CSV 知识库写整改要求列 |
| 图片映射、插图、隐患图片插入、映射到Word、销项清单插图、图片进Word | `隐患图片映射插入` | 按「图片名=隐患描述」映射插入 col3 |
| 安全隐患排版、统一图片大小、表格拉宽、转横向、重排序号、表头日期改写 | `安全隐患排版修改` | 清单 docx 排版规范化 |
| 统计销项清单、安全隐患统计、整改统计、形成说明、汇报给领导 | `hazard-rectification-stat` | 产出统计报告（JSON 供下游） |
| 安全隐患汇报、生成汇报、领导汇报、同事同步、各栋楼问题数 | `安全隐患汇报生成` | 依据统计 JSON 生成三节汇报 docx |
| 隐患闭合追踪、销项日、整改没整改、整改完成情况回填、跨日闭合判定 | `隐患跨日闭合追踪` | 多日清单比对，判定闭合状态 |
| 隐患图片清洗、隐患图片归档、清洗隐患图片、微信隐患图片 | `微信隐患图片清洗` | 纯脚本重命名归档隐患图 |
| 微信转发、微信转发清洗、聊天记录归档、转发到WorkBuddy | `微信转发分类归档` | 清洗聊天记录包（材料入场+工作验收两支） |
| 周检查记录、周检、安全质量周检查、023记录表、隐患销项统计 | `周检查记录` | 生成《安全质量文明施工巡视周检查记录表》 |

### 1.2 监理日志 / 日报 / 月报 / 周报（10 个）

| 用户意图 / 触发词 | Skill 目录 | 说明 |
|---|---|---|
| 监理日报、生成日报、预填日报、日报模板、监理日志生成、监理日志、写监理日志、自动填监理日报 | `监理日报自动生成` | **日报唯一主入口**（v10 快车道版），20:00 后静默执行 |
| 手工 Excel 日报、日报自动化、Excel 驱动日报 | `监理日志` | **备用方案**（手工 Excel 场景），非主入口（2026-10-13 治理 D2） |
| 半成品、监理日志库、监理日志语料、给我一段监理日志、生成监理日志片段 | `监理日志半成品库` | 关键字 → 纯正文片段 |
| 监理日志打印、打印监理日志、日志转PDF、docx转PDF打印、双面打印日志 | `监理日志打印` | docx→PDF 归档 + 双面直打 |
| 监理日志拆分、拆分监理日志、区域签认页、日报分区域 | `监理日志拆分` | 拆为 3 张区域签认页 |
| 质量问题汇总、汇总质量问题、监理日志质量问题、质量照片对照表 | `监理日志质量问题汇总` | 提取「质量方面」栏 → 汇总表 |
| 监理月报、月报、生成月报、编制月报、X月月报、月度监理报告 | `监理月报生成` | 九大章节月度报告 |
| 周报、监理通知单及处罚单周报、通知单周报、处罚单周报、本周签发文件汇总 | `监理通知单处罚单周报生成` | 克隆模板生成当期周报 |
| 材料台账、材料进场、台账补录、材料入场台账 | `监理材料台账补录` | 日报→台账逐条比对去重追加 |
| 统计文件信息、文档体检、表格宽度核对、图片数量、审计 docx | `docx-监理文件信息统计` | 只读统计 docx 结构信息 |

### 1.3 监理单据 / 公文（13 个）

| 用户意图 / 触发词 | Skill 目录 | 说明 |
|---|---|---|
| 监理通知单、监理工程师通知单、生成通知单、通知单台账、已签发、签发确认 | `supervision-notice` | 通知单生成 + 台账汇总 |
| 处罚单、罚款单、处罚通知单、违约处罚 | `监理处罚通知单` | 总监视角生成罚款单 docx |
| 工作联系单、联系单、监理联系单、写份联系单、下发联系单 | `监理工作联系单` | C1 表，锚定上份定稿零漂移 |
| 例会纪要、监理例会、会议纪要、生成纪要 | `监理例会纪要` | 四源输入 → 完整纪要 docx（030 定稿基准） |
| （同上，历史版本） | `meeting-minutes-v3` / `meeting-minutes` | 旧版纪要生成，保留备用 |
| 专项排查报送、排查整治台账、情况报告报送、上级通知落地、防台防汛情况说明 | `专项排查报送包` | 情况报告（公文格式）+ 台账 xlsx |
| 内审资料改造、内审资料转换、贯标资料改造、把国博的细则改成黄石二中 | `内审资料改造` | 换项目名的成套资料改造 |
| 人员变更比对、总监变更比对、变更前后获奖比对、加分项比对 | `监理人员变更比对表` | 变更前 vs 变更后比对表 |
| 电子横幅、横幅、欢迎横幅、LED横幅、大屏欢迎页、视察横幅、做横幅 | `电子横幅生成` | docx + HTML + PNG 三形态 |
| 公文格式、按公文排版、党政机关公文格式、GB/T 9704、规范化 docx | `gov-doc-format` | GB/T 9704-2012 规范化排版 |
| 文档页数、文件多少页、页数统计、台账页码、页码回填、折算页码 | `文档页数统计折算` | WPS 引擎取真实页数 + 双面折算 |
| 文字级填充、不允许修改格式、保留原格式改写、整格替换后格式变了 | `docx单元格段落级改写` | 格式零改动改写 docx |

### 1.4 通用文档 / 文件处理（12 个）

| 用户意图 / 触发词 | Skill 目录 | 说明 |
|---|---|---|
| 合并扫描件、扫描页合并、盖章页合并、扫描件归档、扫描件转PDF、补页合并、盖章页替换 | `扫描件合并` | 盖章扫描页 + 电子续页 → A4 彩色成品 PDF（scan_merge.py + G1–G6 闸门 + 命名规则） |
| 处理 PDF、PDF 合并/拆分/转换/加密/OCR/表单/签名 | `pdfkit-py` | 仅对已存在 .pdf 操作 |
| 去水印、去除水印、删水印、PDF水印、扫描件水印、夸克扫描王水印 | `pdf水印剪除` | XObject 剪除优先，画质零损失 |
| 转 Markdown、PDF转md、提取文本、文档转markdown、音频转写 | `markitdown-skill` | Microsoft MarkItDown CLI |
| 读取 .wps、读取 .doc、提取旧版 Word 文本、wps 打开乱码 | `doc97-wps文本提取` | Word 97-2003 OLE2 离线取文 |
| recalc 失败、公式重算、公式空白、缓存值、LibreOffice 不可用 | `xlsx公式重算WPS兜底` | WPS 表格 COM 写回公式缓存值 |
| 生成考勤表、排班考勤、按模板做全年考勤 | `attendance-sheet-generator` | 全年考勤工作簿生成 |
| 值班表、排班回填、星期X：姓名 | `duty-roster-fill` | 回填 Word 值班表 |
| 发票打印、排版发票、生成打印版、打印版缺件、检查打印版 | `invoice-print-layout` | 发票 A4 双格排版 |
| 发票报销、报销核验、报销汇总、装订发票、报销册、发票查重 | `invoice-reimburse-package` | 核验+汇总+装订成册 |
| 下载图片、找视频、download media、download images、find video | `media-downloader` | 图库搜索下载 + 视频剪辑 |
| 识别图片文字、OCR、图片转文字、图片URL识别、简历识别 | `tencentcloud-ocr` | 腾讯云高精度通用 OCR |

### 1.5 学习 / 知识管理（17 个）

| 用户意图 / 触发词 | Skill 目录 | 说明 |
|---|---|---|
| 复盘、睡前复盘、每日复盘、GRAI复盘、日复盘归档、复盘评审 | `daily-review-grai` | 用用户自建框架评审+归档复盘 |
| 深度穿透、deep learn、系统化学概念、穿透矩阵、深度穿透流水线、封装入库 | `deep-learn-pipeline` | **5 节点学习流水线编排器** |
| 剥洋葱、溯源、peel、概念溯源 | `wiki-node1-peel` | 节点1：剥洋葱与溯源 |
| 机械拆解、frame、框架化、解构 | `wiki-node2-frame` | 节点2：机械拆解与框架化 |
| 极限施压、sabotage、边界测试、压力测试 | `wiki-node3-sabotage` | 节点3：极限施压与边界测试 |
| 实战拷问、exercise、出题、判卷 | `wiki-node4-exercise` | 节点4：实战拷问与闭环 |
| 知识封装、封装节点、封装入库、encapsulate、deep-learn 入库 | `wiki-node5-encapsulate` | 节点5：知识封装与 Obsidian 入库 |
| 讲题、学概念、辅导作业、/tutor、/diagnose-gap、/study-plan、备考 | `universal-diagnostic-tutor` | 诊断优先的通用 STEM 导师 |
| 读书、学习笔记、费曼讲解、主动回忆、学习计划 | `learning-practice-coevolution` | 学-教-练共演化助手 |
| ha7ch school、hatch school、带我学、上一课、学 AI native、学 FDE | `ha7ch-school` | HA7CH 学校（AI Native + FDE 两门课） |
| FDE 诊断、我适合做 FDE 吗、转型 FDE、成长处方 | `fde-diagnosis` | FDE 转型诊断 |
| 建 wiki、ingest source、query wiki、wiki 健康检查 | `karpathy-llm-wiki__skillhub` | Karpathy LLM-Wiki 原版管理 |
| compile、编译知识库、处理raw、图谱体检、修孤儿页、检查链接 | `llm-wiki-compile` | 知识库编译 + Lint |
| Obsidian、笔记库、obsidian-cli | `obsidian` | Obsidian vault 操作 |
| NotebookLM、导入来源、生成播客/视频/测验/闪卡/思维导图 | `notebooklm-studio` | NotebookLM 工件生成 |
| 微信读书、书架、划线、书评、阅读统计、推荐好书 | `weread-skills` | 微信读书助手 |
| grill-me、grill me、盘问我、拷问、打磨计划、stress-test | `grill-me` | 高强度追问打磨方案 |

### 1.6 开发 / 系统 / 元工具（10 个）

| 用户意图 / 触发词 | Skill 目录 | 说明 |
|---|---|---|
| 代码审查、review PR、建立评审标准 | `code-review` | 系统化代码评审模式 |
| 简化代码、重构代码、优化代码、改进代码质量 | `code-simplifier` | 代码简化原则与最佳实践 |
| 操作失败、用户纠错、发现更好方法、知识过时 | `self-improvement` | 经验/错误/纠正沉淀 |
| skill 安全审查、审计 skill.md | `skills-security-check` | 腾讯云鼎实验室安全审计 |
| 同步 AISkills、上传 skill 到 github、git 仓库损坏、refs 丢失 | `aiskills-git-sync` | AISkills 仓库同步与 Git 修复 |
| 清理磁盘、释放空间、分析磁盘占用、找重复文件、大文件、临时文件 | `disk-cleanup` | 只读扫描 + 分级清理（回收站） |
| dsh、DeepSeek Harness、启动 dsh、harness 装不上、dsh 401、resume failed | `dsh-安装启动排障` | dsh 安装/启动/十五坑排障 |
| 浏览器自动化、网页截图、抓取页面内容、点击元素 | `agent-browser-core` | agent-browser CLI |
| 用户长期记忆、张谦身份背景、协作偏好、文档输出规范 | `user-longterm-memory` | 用户长期记忆档案（建议先读） |
| 前端审美、反 AI 味、anti-slop、设计感前端、着陆页设计 | `taste-skill` | 反模板化前端审美 |

---

## 2. 按域分类清单（75 个）

| 域 | 数量 | Skill 目录 |
|---|---|---|
| 安全隐患/销项清单 | 13 | `安全隐患清单流水线-10月版`、`监理日志日常流水线`、`hazard-crossday-dedup`、`安全隐患自动填表`、`隐患知识库补全`、`隐患图片映射插入`、`安全隐患排版修改`、`hazard-rectification-stat`、`安全隐患汇报生成`、`隐患跨日闭合追踪`、`微信隐患图片清洗`、`微信转发分类归档`、`周检查记录` |
| 监理日志/日报/月报/周报 | 10 | `监理日志`、`监理日报自动生成`、`监理日志半成品库`、`监理日志打印`、`监理日志拆分`、`监理日志质量问题汇总`、`监理月报生成`、`监理通知单处罚单周报生成`、`监理材料台账补录`、`docx-监理文件信息统计` |
| 监理单据/公文 | 13 | `supervision-notice`、`监理处罚通知单`、`监理工作联系单`、`监理例会纪要`、`meeting-minutes-v3`、`meeting-minutes`、`专项排查报送包`、`内审资料改造`、`监理人员变更比对表`、`电子横幅生成`、`gov-doc-format`、`文档页数统计折算`、`docx单元格段落级改写` |
| 通用文档/文件处理 | 12 | `pdfkit-py`、`pdf水印剪除`、`markitdown-skill`、`doc97-wps文本提取`、`xlsx公式重算WPS兜底`、`attendance-sheet-generator`、`duty-roster-fill`、`invoice-print-layout`、`invoice-reimburse-package`、`media-downloader`、`tencentcloud-ocr`、`扫描件合并` |
| 学习/知识管理 | 17 | `daily-review-grai`、`deep-learn-pipeline`、`wiki-node1-peel`、`wiki-node2-frame`、`wiki-node3-sabotage`、`wiki-node4-exercise`、`wiki-node5-encapsulate`、`universal-diagnostic-tutor`、`learning-practice-coevolution`、`ha7ch-school`、`fde-diagnosis`、`karpathy-llm-wiki__skillhub`、`llm-wiki-compile`、`obsidian`、`notebooklm-studio`、`weread-skills`、`grill-me` |
| 开发/系统/元工具 | 10 | `code-review`、`code-simplifier`、`self-improvement`、`skills-security-check`、`aiskills-git-sync`、`disk-cleanup`、`dsh-安装启动排障`、`agent-browser-core`、`user-longterm-memory`、`taste-skill` |

> 注：§2 中「安全隐患/销项清单」与「监理日志/日报/月报/周报」共 23 个目录，去重后总数 75（上述分类已按主归属去重，个别 Skill 跨域属正常）。

---

## 3. 流水线与依赖关系

**A. 安全隐患销项清单日常流水线**
```
安全隐患清单流水线-10月版（唯一主入口 · run_hazard.py 的 STEPS = 12 步）
  ├─ hazard-crossday-dedup      跨日去重
  ├─ 隐患图片映射插入            图片 → col3
  ├─ 安全隐患排版修改            排版规范化
  ├─ （本 skill 自带）clean_sectpr / page_mark
  ├─ hazard-rectification-stat  统计（产出 JSON）
  ├─ （本 skill 自带）coversheet_build
  └─ 安全隐患汇报生成            三版汇报（消费 JSON）
      └─ gate_deliver            交付闸门 A–J（全绿才放行）
```
- **总入口 = 编排器 = `安全隐患清单流水线-10月版`**（工序只在 `run_hazard.py` 的 `STEPS` 定义一处）
- `监理日志日常流水线` **不再是编排器**，改为「日常工作总纲 + 两链共用真源容器」（2026-10-13 治理 D1）
- 依赖链：`hazard-rectification-stat`（产 JSON）→ `安全隐患汇报生成`（消费 JSON）
- 上游数据：`微信隐患图片清洗` / `微信转发分类归档` → `隐患图片映射插入`

**B. 监理文档生成链**
```
监理日志（日报）→ 监理日志打印 / 监理日志拆分
监理月报生成 ← 监理日志 + supervision-notice 台账 + 周报 + 监理例会纪要
监理通知单处罚单周报生成 ← supervision-notice + 监理处罚通知单
```

**C. 深度穿透学习流水线**
```
deep-learn-pipeline（编排）
  ├─ wiki-node1-peel → wiki-node2-frame → wiki-node3-sabotage
  ├─ wiki-node4-exercise
  └─ wiki-node5-encapsulate → Obsidian 入库
```

---

## 4. 互斥与优先级裁定

| 场景 | 裁定 |
|---|---|
| 「安全隐患清单/销项清单」泛化请求 | 走 `安全隐患清单流水线-10月版`（唯一主入口），不要直接调单点 skill |
| 「跑一遍工序/全流程/走一遍工序」 | 隐患链 → `安全隐患清单流水线-10月版`；日报链 → `监理日报自动生成`（2026-10-13 治理 D1/D2） |
| 「隐患图片清洗」 vs 「微信转发清洗」 | 只说图片 → `微信隐患图片清洗`；含材料单据/验收牌 → `微信转发分类归档` |
| 「例会纪要」 | 优先 `监理例会纪要`（030 定稿基准）；`meeting-minutes-v3`/`meeting-minutes` 仅历史备用 |
| 「监理日志/日报生成」 | **一律走 `监理日报自动生成`**（日报唯一主入口）；`监理日志`（Excel 版）仅在用户明确要求手工 Excel 流程时使用 |
| 「学一个知识点」 vs 「深度穿透并归档」 | 前者 → `universal-diagnostic-tutor`；后者 → `deep-learn-pipeline` |
| 任何监理业务/文档生成/方案决策 | **先读 `user-longterm-memory`** 了解用户习惯与规则 |

---

## 5. 无独立触发词 Skill（按描述语义路由）

以下 Skill frontmatter 未列 `triggers`，按 `description` 语义命中：

`agent-browser-core`、`attendance-sheet-generator`、`code-review`、`code-simplifier`、`disk-cleanup`、`doc97-wps文本提取`、`docx-监理文件信息统计`、`docx单元格段落级改写`、`dsh-安装启动排障`、`duty-roster-fill`、`fde-diagnosis`、`gov-doc-format`、`ha7ch-school`、`hazard-crossday-dedup`、`hazard-rectification-stat`、`karpathy-llm-wiki__skillhub`、`learning-practice-coevolution`、`markitdown-skill`、`media-downloader`、`notebooklm-studio`、`obsidian`、`pdfkit-py`、`pdf水印剪除`、`self-improvement`、`skills-security-check`、`tencentcloud-ocr`、`universal-diagnostic-tutor`、`user-longterm-memory`、`weread-skills`、`xlsx公式重算WPS兜底`、`专项排查报送包`、`内审资料改造`、`周检查记录`、`安全隐患排版修改`、`安全隐患汇报生成`、`安全隐患清单流水线-10月版`、`安全隐患自动填表`、`微信转发分类归档`、`微信隐患图片清洗`、`文档页数统计折算`、`电子横幅生成`、`监理人员变更比对表`、`监理处罚通知单`、`监理工作联系单`、`监理日志打印`、`监理日志拆分`、`监理日志日常流水线`、`监理日志质量问题汇总`、`监理日报自动生成`、`监理材料台账补录`、`隐患图片映射插入`、`隐患知识库补全`、`隐患跨日闭合追踪`

---

## 6. 附：非 Skill 目录（不纳入路由）

| 目录 | 性质 |
|---|---|
| `.system/` | Codex 内置技能（imagegen、openai-docs、review-agent、skill-creator、skill-installer），不同步、不由本表路由 |
| `_pipeline/` | **历史材料（已冻结）**：`PHASE0-工序全景.md` + `run.py`，是隐患链重建前的取证产物。**不再作为入口调用**，仅作追溯；现行入口 = `安全隐患清单流水线-10月版` |
| `模板库/` | 共享模板（监理日报正式模板等），供各 Skill 引用 |
| `config.yaml` / `README.md` / `AGENT_SETUP_PROMPT.md` / `SKILL_UPLOAD_PLAN.md` | 体系配置与运维文档 |

---

## 7. 维护方式

- 本表由 `scan_skills.py` 扫描各 `SKILL.md` frontmatter（`name` / `description` / `triggers` / `title` / `summary` / `trigger`）生成。
- 新增或修改 Skill 后，重跑扫描脚本 → 刷新本表与 `skills_index.json`。
- 机器可读索引：`skills_index.json`（同目录）。
