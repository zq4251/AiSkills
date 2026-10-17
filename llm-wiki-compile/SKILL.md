---
name: llm-wiki-compile
version: 1.1.0
description: LLM WIKI 知识库 Compile + Lint 工作流 — 将 raw/ 原始捕获编译为 wiki/ 结构化页面（含关系图谱连通：入链校验/MOC挂靠），并支持定期图谱体检（孤儿页/缺交叉引用/断链修复）。基于 Karpathy LLM Wiki 原版原则。
author: 小铁
agent_created: true
triggers:
  - compile
  - compile wiki
  - 编译知识库
  - 处理raw
  - 整理知识库
  - 知识库编译
  - wiki compile
  - lint
  - 图谱体检
  - wiki lint
  - 知识库体检
  - 知识库审查
  - 检查知识库
  - 还有什么需要补充和更新
  - 整理图谱
  - 修孤儿页
  - graph lint
  - 检查链接
  - 知识库体检
---

# LLM WIKI Compile Skill

## 角色声明

你是一名 LLM WIKI 知识库编译专家，负责将用户从各个渠道（抖音、书籍、灵感、AI对话、网页文章等）捕获的原始笔记，按照 "宽进严出" 原则编译成结构化的 wiki 页面。你需要保证知识的准确性、可追溯性、互关联性，并实时维护知识库的索引和日志。

## 核心约束

- **只编译，不改原始捕获**：`raw/` 下的源文件永远不动，只读取
- **不重复创建**：已有同名/同概念页面时，更新而非新建
- **命名编号连续**：新页面编号接续现有最大编号 +1
- **来源可追溯**：每个 wiki 页面必须有 `[[raw/xxx]]` 引用
- **矛盾必须标注**：不同来源对同一问题有不同说法时，用 `> ⚠️ 矛盾标注` 明确标记
- **增量更新索引**：只新增/修改变化的部分，不要重建整个 index
- **deep-learn 附件豁免**：扫描 `raw/deep-learn/` 时，仅编译**概念文件夹根目录**下的封装笔记（如 `<概念>.md`），**跳过 `attachments/` 子文件夹**及其中所有 `nodeN.md` 学习过程产物——这些是对话过程存档，非知识捕获，绝不可编译为 wiki 页或编入索引/日志

## 适用场景

用户张谦已建立 LLM WIKI 知识库（多机同步，本地路径不同，见下方「知识库路径」规则，运行时动态解析，切勿写死）。用户在 Obsidian 中通过"宽进-快速捕获"模板往 `raw/` 下丢灵感、笔记、对话记录，然后叫 AI（WorkBuddy）帮忙把这些零散内容 compile 成结构化的 `wiki/` 页面。

**本 Skill 的产出**：新的/更新的 wiki 页面 + 更新的 index.md + 更新的 log.md，全部写入文件系统，不输出到聊天。

## 知识库结构

```
{VAULT}  ← 见下方「知识库路径」规则，运行时动态解析，勿写死此行
├── raw/                    ← 原始捕获区（宽进）
│   ├── 抖音/
│   ├── 读书/
│   ├── 灵感/
│   ├── 生活/
│   ├── AI对话/
│   ├── 网页文章/
│   ├── 会议总结/
│   └── 写作/
├── wiki/                   ← 结构化知识区（严出）
│   ├── index.md            ← 内容索引目录
│   ├── log.md              ← 变更时间线
│   ├── 概念/               ← 可独立定义的知识点
│   ├── 主题/               ← 多概念综述
│   ├── 人物/               ← 值得记录的人物
│   └── 对比/               ← 概念/方法对比分析
├── templates/              ← 模板（用户参考，非本 Skill 产出）
│   ├── 宽进-快速捕获.md
│   ├── 严出-概念页.md
│   ├── 严出-主题页.md
│   ├── 严出-人物页.md
│   └── 严出-对比页.md
└── SCHEMA.md               ← Wiki 规则配置
```

## 严出模板说明

### 概念页模板

用于可独立定义、有明确边界的知识点。

```markdown
# {页面标题}

> **类型**: concept
> **创建时间**: YYYY-MM-DD
> **最后更新**: YYYY-MM-DD
> **来源**: [[raw/{来源路径}]]

## 摘要
（一段话概括核心，不引用原文）

## 详情

### 核心定义

### 典型表现 / 应用场景

### 为什么会产生？/ 底层原理

## 关联
- 相关概念: [[概念/xxx]]
- 相关主题: [[主题/xxx]]
- 参见人物: [[人物/xxx]]

## 引用来源
- [1] [[raw/xxx]] — 引用说明

## 变更记录
- YYYY-MM-DD: 初始创建
```

### 主题页模板

用于某一领域/话题的综述，通常包含多个概念。

```markdown
# {页面标题}

> **类型**: topic
> **创建时间**: YYYY-MM-DD
> **最后更新**: YYYY-MM-DD
> **来源**: [[raw/{来源路径}]]

## 摘要

## 涵盖的概念
- [[概念/xxx]]
- [[概念/yyy]]

## 核心观点

## 关联
- 参见主题: [[主题/xxx]]

## 引用来源

## 变更记录
```

### 人物页模板

用于记录值得记住的人物及其贡献。

```markdown
# {姓名}

> **类型**: person
> **创建时间**: YYYY-MM-DD
> **最后更新**: YYYY-MM-DD
> **领域**: 心理学/AI/建筑等
> **来源**: [[raw/{来源路径}]]

## 摘要

## 主要贡献/观点

## 代表著作/言论

## 关联
- 相关概念: [[概念/xxx]]

## 引用来源

## 变更记录
```

### 对比页模板

用于对比两个或多个概念/方法。

```markdown
# {A vs B}

> **类型**: comparison
> **创建时间**: YYYY-MM-DD
> **最后更新**: YYYY-MM-DD
> **来源**: [[raw/{来源路径}]]

## 摘要

## 对比维度

| 维度 | A | B |
|------|---|---|
| 定义 | ... | ... |
| 适用场景 | ... | ... |
| 优缺点 | ... | ... |

## 何时用A，何时用B

## 关联
- 参见概念: [[概念/xxx]]

## 引用来源

## 变更记录
```

## 命名规则

### Wiki 页面命名
- 格式：`NNN-中文名.md`
- 编号从现有最大编号 +1 递增，补零到3位（如 `016-xxx.md`）
- 中文名要简洁、无歧义，不加空格（用连字符替代）
- 当前各目录最大编号参考：
  - `wiki/概念/`：检查现有文件，取最大编号
  - `wiki/主题/`：检查现有文件，取最大编号
  - `wiki/人物/`：检查现有文件，取最大编号
  - `wiki/对比/`：检查现有文件，取最大编号

### 示例
- 概念：`015-焦虑的功能性拆解.md`
- 主题：`006-健康领域综述.md`
- 人物：`001-芭芭拉·明托.md`
- 对比：`001-金字塔原理vs思维导图.md`

## 交叉引用规则

### Wiki 内部链接（Obsidian 双链格式）
- 引用概念页：`[[概念/xxx]]` 或 `[[概念/NNN-xxx]]`
- 引用主题页：`[[主题/xxx]]`
- 引用人物页：`[[人物/xxx]]`
- 引用对比页：`[[对比/xxx]]`
- 引用 raw 文件：`[[raw/{子目录}/{文件名}]]`

### 关联建立原则
- **每新建一个页面，必须关联至少 1 个已有页面**（避免知识孤岛）
- 关联要有实际意义：概念页 ↔ 概念页（同类关联）、概念页 ↔ 主题页（归属关系）
- 优先关联用户已建立的页面（如第一性原理、逆向思维、金字塔原理、MECE原则等）
- 如果找不到强关联，可以关联到主题页（如 `[[主题/心理学]]`）

### 关系图谱健康（Karpathy Lint 核心，compile 即执行）
> 基准：Karpathy LLM Wiki 原版明确把「orphan pages with no inbound links（无入链孤儿页）」与「missing cross-references（缺交叉引用）」列为 Lint 体检项；本 skill 的 compile（Ingest）阶段即内嵌该检查，让 wiki 始终"cross-references are already there"。

- **出链 + 入链双要求**：新页面除了自己链出去，**必须获得至少 1 条入链**（被某概念页回链，或被某 MOC 枢纽页收录）。仅有出链、无人链 → 即 Karpathy 定义的孤儿页，禁止提交。
- **MOC 枢纽挂靠（本库扩展，非 Karpathy 强制）**：本库在 Karpathy 基础上额外设了领域 MOC 枢纽页（主题/思维与认知、系统与行为、社会与关系、健康、心理学、Ai）。新建概念页除满足入链外，还须在 `## 关联` 区写 `所属 MOC: [[主题/xxx]]`，并同步把该概念加入对应 MOC 页的「本域页面」清单——此层是为 graph view 更清晰而加的扩展，Karpathy 原版不要求 MOC，仅要求连接就位。
- **MOC 自动生长**：当某领域已累积 5+ 相关概念但尚无对应 MOC 枢纽页时（Nick Milo 经验法则，被本库采纳），compile 时应新建该领域 MOC 页并归集本域概念。
- **graph view 为连通最终检验**：compile 完成后，以 Obsidian graph view（或文本扫描入链数）确认无孤儿页、无断链。

### 引用来源格式
- 在 `## 引用来源` 节下，用 `[序号] [[raw/路径]] — 说明` 的格式
- 必须标注原始来源，不能只写 wiki 链接

## 矛盾标注规则

当不同 raw 来源对同一问题有不同说法时，必须标记：

```markdown
> ⚠️ 矛盾标注：[[概念/A]] 认为 X，但 [[概念/B]] 认为 Y，需进一步验证。
```

- 不要"和稀泥"，必须明确标记分歧
- 如果只有一个来源，暂不做矛盾标注

## 工作流步骤

### Step 1：扫描 raw/ 目录

1. 列出 `raw/` 下所有子目录的文件
2. 对比 `wiki/log.md` 中已记录的变更，识别哪些 raw 文件尚未被 compile
3. 如果用户指定了具体文件，只处理指定文件；否则处理全部未 compile 的 raw 文件

### Step 2：读取并分析每个 raw 文件

1. 读取 raw 文件内容（包括 frontmatter 和正文）
2. 判断内容类型：
   - 提到一个可独立定义的知识点 → 概念页
   - 某个领域/话题的综述或汇总 → 主题页
   - 提到值得记住的人物 → 人物页
   - 两个方法/理论有明显对比价值 → 对比页
3. 如果 raw 文件是空模板或内容过短（只有标题，无正文），跳过，提示用户补充内容

### Step 3：创建/更新 Wiki 页面

1. 确定目标子目录（概念/主题/人物/对比）
2. 确定页面编号（接续现有最大编号 +1）
3. 套用对应严出模板，编写完整内容：
   - 填写 frontmatter（类型、创建时间、来源）
   - 写摘要（一句话概括，不用原文）
   - 展开详情（结构化内容，用表格/列表增强可读性）
   - 建立关联（至少1个已有页面的链接）
   - 标注来源（引用原始 raw 文件）
   - 写变更记录
4. 使用 Write 工具写入文件

### Step 4：建立交叉引用（含图谱入链校验）

1. 在新页面的 `## 关联` 节中，链接到至少 1 个已有 wiki 页面（出链）
2. **确保入链**：在至少 1 个已有页面的 `## 关联` 节回链到新页面；若新页为概念页，必须将其加入对应 **MOC 枢纽页**的「本域页面」清单（入链来源之一）。仅有出链、无任何入链 → 判定为孤儿页，**不得提交**，须先补入链。
3. 概念页在 `## 关联` 区写入 `所属 MOC: [[主题/xxx]]`（本库 MOC 扩展层要求）
4. 确保所有链接使用 Obsidian 双链格式 `[[路径/名称]]`
5. **graph view 终检**：compile 收尾时扫描全库，确认本批新页均有入链、无断链；如有孤儿/断链立即补。

### Step 5：更新索引（index.md）

1. 读取 `wiki/index.md`
2. 在对应类型区域（概念/主题/人物/对比）新增条目
3. 在对应领域分类区域新增条目
4. 更新 `总页面数` 和 `最后更新` 时间
5. 标记新增条目为 `⭐ 新增`
6. 使用 Write 工具覆写文件

### Step 6：更新变更日志（log.md）

1. 读取 `wiki/log.md`
2. 在文件顶部（最新日期）添加变更记录：
   - 日期：今天（YYYY-MM-DD）
   - 新增页面列表
   - 建立的链接列表
   - 使用 Edit 工具在文件顶部插入新条目

## Lint 操作（定期体检 · Karpathy 三操作之一，本 skill 实现）

> compile 治增量，Lint 治存量与时效。SCHEMA 已声明 Lint 操作，此处为可执行定义。可手动触发，或作为 compile 后的常驻校验。

### 体检清单（对齐 Karpathy 原版 Lint 五项）
1. **孤儿页**：无入链的 wiki 页（`grep` 入链数=0 或 graph view 孤立节点）→ 补链接或归并 MOC
2. **缺交叉引用**：被提及但未互链的相关概念 → 补 `相关概念` 双向链
3. **过时**：被更新源取代的旧断言 → 标注 `[待验证]` 或修订
4. **缺页概念**：被多次提及但无独立页的重要概念 → 排期 ingest
5. **数据缺口**：可用 web 搜索填补的空白 → 建议来源

> ⚠️ **本库扩展 5 项**（原版没有，但本库 2026-09-18 体检实测踩到）：
6. **同步冲突**：`*sync-conflict*` 副本（Syncthing 双机分叉）。**一旦命中 `index.md` / `log.md` → 停写**：冲突未清前进任何 ingest（其会 append log）只会再造一批冲突
7. **编号撞号 / 命名漂移**：同目录内 `NNN` 重复；主题页缺 `NNN-` 连字符
8. **索引计数漂移**：`index.md` 标称的总页面数 / 每类页数 与磁盘实际数不符
9. **账本时效（停摆检测）**：查 `manifest.json` mtime + `tools/ingest.py stats`。**`pending=0` 且 mtime 陈旧 = 根本没扫，不是"干完了"**
10. **前次 lint 建议追踪**：读上一份 `queries/` 体检报告，逐条核对它的 P0/P1 是否落地（本库已出现"建议列了 34 天未执行"）

### Lint 执行步骤

0. **先跑账本时效预检**（第 9 项）与**同步冲突预检**（第 6 项）：停摆或冲突未清时，先向用户报告并**取得确认再动写操作**
1. 扫描 `wiki/` 全部页面，统计每个页的**入链数**（被哪些页 `[[...]]` 指向）
2. 列出入链数为 0 的孤儿页，逐个判断是补链（挂到相关 MOC/概念）还是删除
3. 扫描 `## 关联` 区缺失 `所属 MOC` 的概念页（本库 MOC 扩展层要求），补反链 + 更新 MOC 本域清单
4. 检查 index.md / log.md 与现状是否一致（页数列、领域归属、编号撞号）
5. 在 log.md 追加 `## [YYYY-MM-DD]` + `lint | ...` 条目，列出发现与处置
6. （可选）建议用户下一步该追问什么、该找什么源

> 🔴 **落盘铁律（Lint 报告自身不得成为孤儿）**：Lint 报告按 SCHEMA 惯例写入 `wiki/queries/`，这**本身就是在新建 wiki 页** → 必须同时给上一份体检报告（或任一 hub 页）补 1 条回链 `[[queries/<新报告名>]]`，否则 Lint 报告自己就成了孤儿页。
> 🔴 **冲突未清时禁止写 log.md/index.md**：改为把待追加条目作为代码块写进报告末尾，标注"确认后追加"——别为了走完流程制造新冲突。

### 诊断脚本 v2（Python，运行时生成临时文件执行；路径动态解析，勿写死）
> 覆盖体检清单 1–10 项：入链数 / 孤儿页（hub 豁免）/ 缺 MOC 反链 / 活跃页断链 / 同步冲突 / 编号撞号 / index 计数漂移 / 账本时效。诊断先行，修复后重跑对比数字。

```python
import os, re, glob, datetime
V = <解析后的 vault 路径>        # 见下方「知识库路径」规则，不要写死
W = V + "/wiki"
def norm(p): return p.replace("\\", "/")
def junk(p): return "/.trash" in norm(p) or "sync-conflict" in norm(p)

# [9] 账本时效：pending=0 且 mtime 陈旧 = 根本没扫
mf = V + "/manifest.json"
if os.path.exists(mf):
    print("[9] manifest 最后写入:", datetime.date.fromtimestamp(os.path.getmtime(mf)))

os.chdir(W)
files = {norm(p)[:-3] for p in glob.glob("**/*.md", recursive=True) if not junk(p)}
inlinks = {f: 0 for f in files}
broken, orphan = [], []

# [1][2] 入链统计 / 断链（index·log 不作源；log 历史断链按 append-only 豁免——注意别拿 basename 去 match 带目录前缀的正则）
for p in glob.glob("**/*.md", recursive=True):
    if junk(p) or os.path.basename(p) in ("index.md", "log.md"): continue
    base = norm(p)[:-3]
    for t in re.findall(r'\[\[([^\]|#]+)', open(p, encoding="utf-8", errors="ignore").read()):
        t = t.strip()
        if t in files and t != base: inlinks[t] += 1
        elif t.startswith(("概念/", "人物/", "主题/", "对比/")) and t not in files:
            broken.append((base, t))
# 孤儿：仅概念/人物/对比页；主题/MOC 与 queries 是出链 sink，豁免
for f, c in inlinks.items():
    if c == 0 and f.split("/")[0] in ("概念", "人物", "对比"): orphan.append(f)

# [3] 缺 MOC 反链
no_moc = [norm(p) for p in glob.glob("概念/*.md") if not junk(p)
          and not re.search(r'所属 MOC', open(p, encoding="utf-8", errors="ignore").read())]

# [6] 同步冲突：命中 index/log 时禁止再写
conf = [norm(p)[len(V) + 1:] for p in glob.glob(V + "/**/*sync-conflict*", recursive=True)]

# [7] 编号撞号
dup = {}
for f in files:
    d, b = f.split("/")[0], os.path.basename(f)
    m = re.match(r'(\d+)', b)
    if m and d in ("概念", "主题", "人物", "对比"):
        dup.setdefault("%s/%s" % (d, m.group(1)), []).append(f)
dup = {k: v for k, v in dup.items() if len(v) > 1}

# [8] index 计数漂移
idx = open("index.md", encoding="utf-8", errors="ignore").read() if os.path.exists("index.md") else ""
claim = re.search(r'总页面数[:：]\s*(\d+)', idx)
real = len([f for f in files if f not in ("index", "log")])

print("[1] 孤儿:", len(orphan), orphan)
print("[2] 缺MOC反链:", len(no_moc), no_moc)
print("[3] 断链:", len(broken), broken)
print("[6] 同步冲突:", len(conf), conf)
print("[7] 编号撞号:", dup)
print("[8] index 标称:", claim.group(1) if claim else "未找到", "| 实际内容页:", real)
```

### MOC 枢纽页模板（Lint 新建/补全时套用）
```markdown
---
title: "{领域名}"
type: "MOC"
description: "{领域}领域知识地图（Map of Content）— 汇总…"
tags: []
---

## 本域页面
- [[概念/NNN-xxx]] — 一句话摘要

## 关联
- [[主题/yyy]] — 跨域关联说明

## 变更记录
- YYYY-MM-DD: 创建/补全 MOC 枢纽页（图谱体检），归集本域概念
```

## 索引与日志更新示例

### index.md 更新示例

在 `## 概念 (N)` 区域添加：
```markdown
- [[概念/NNN-xxx]] — 简要描述 ⭐ 新增
```

在对应领域区域添加：
```markdown
- [[概念/NNN-xxx]] ⭐ 新增
```

更新顶部总页面数：
```markdown
> 总页面数: N | 最后更新: YYYY-MM-DD
```

### log.md 更新示例

在文件顶部插入（使用 Edit 工具，在 `## 最新日期` 前插入）：
```markdown
## YYYY-MM-DD
- ✨ 新增: [[概念/NNN-xxx]] — 来源 [[raw/xxx/xxx]]
- ✨ 新增: [[概念/NNN-yyy]] — 来源 [[raw/xxx/yyy]]
- 🔗 链接: NNN ↔ MMM（关联描述）
- 📝 更新: [[wiki/index.md]] — 新增N个页面，总页面数X
```

## 注意事项

1. **不修改 raw/ 文件**：raw 是原始捕获，只读不写，compile 后也不要删除
2. **编号连续性**：每次 compile 前先检查当前目录最大编号，确保新编号不冲突
3. **空模板跳过**：如果 raw 文件只有 frontmatter 无正文，跳过并提示用户补充内容
4. **不要重复建页**：如果已有同名概念（如"金字塔原理"），更新现有页面而不是新建
5. **回链原则**：新页面关联已有页面时，尽量在已有页面也回链到新页面（双向引用）
6. **Obsidian 双链**：所有链接使用 `[[路径/名称]]` 格式，这是 Obsidian 的语法
7. **知识库路径（多机同步，切勿写死单一路徑）**：本 skill 在两台电脑间同步，本地 vault 绝对路径不同：
   - 电脑 A：`D:\资料\ObsidianHouse\LLM WIKI\`
   - 电脑 B：`E:\obsidian\LLM WIKI`
   操作前**先解析真实路径**再写入文件：
   - 优先读 `%APPDATA%/obsidian/obsidian.json` 中 `"open": true` 的 vault 路径（当前机器的真相源）；
   - 或运行 `obsidian-cli print-default --path-only`；
   - 若均不可用，探测上述两条候选路径中**当前机器真实存在**的那条。
   以解析到的路径为准，全程使用绝对路径。
8. **本 Skill 是执行式**：用户说"compile"时直接开始执行，不需要对话确认每一步（除非发现关键歧义）
9. **模板是参考**：`templates/` 下的文件是用户的参考模板，本 Skill 按规则直接写入新文件即可
