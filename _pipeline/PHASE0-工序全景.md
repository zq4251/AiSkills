# Phase 0 · 隐患清单链 真实工序 DAG（只读取证产物）

> 🧊 **历史材料（2026-10-13 治理裁定 D1 冻结）——不得作为入口或现行规则使用。**
> 本文件是「安全隐患销项清单链」重建**之前**的只读取证产物，其价值在于记录了当时的缺陷清单（D1–D9）与工序分叉事实，供追溯。
> **现行唯一主入口 = skill `安全隐患清单流水线-10月版`（`scripts/run_hazard.py` 的 `STEPS`）**；
> 同目录 `run.py` 一并冻结，不再调用。本文件中的「拟建骨架」描述**未生效**，勿据此执行。

> 产出时间：2026-10-08
> 依据：7 个 skill 的 SKILL.md + 全部脚本 entry 点实读
> 性质：**只读取证**，未改任何既有文件
> 目的：确认「实际工序怎么流动」再决定控制流骨架怎么写

---

## 一、真实节点表（谁调谁 / 输入输出 / 退出码 / 闸门）

图例：`[R]` 只读 · `[W]` 写文件 · `[G]` 人工闸门 · `[X]` 危险动作

### A 支 · 隐患清单（图片映射 + 填表）

| # | 节点 | 脚本真身 | 入 | 出 | 退出码 | 类型 |
|---|---|---|---|---|---|---|
| A0 | 定位昨日 | `监理日志日常流水线/scripts/locate_yesterday.py` | `--date --root` | stdout 路径 | **0/1/2/3（四种语义！）** | [R] |
| A1 | 建今日清单 | `监理日志日常流水线/scripts/init_today.py` | `--date --root --yesterday` | 今日 docx | 0/1 | [W] |
| A2 | 两日序号校验 | `run_pipeline.py::seq_check()` | 昨日+今日 docx | 差异表·log | 内部 bool，无独立退出码 | [R] |
| A3 | 扫图 | `隐患图片映射插入/scripts/scan_pics.py` | docx, `--pics-dir` | `_scan.json` | 未定义（0/1） | [R] |
| A4 | 配对判定 | `.../match_verify.py` | `--scan` | `_match.json` / `_待补全.json` / `_match_after.json` | 未定义 | [R] |
| A5 | 插入图片 | `.../insert_pics.py` | docx + `--match --pending` | `_工作.docx` | 0/1 | [W] |
| A6 | 落地校验 | `run_pipeline.py::verify_landing()` | 重读 docx + match json | `_落地校验.json` | fail>0 → **exit 1** | [R] |
| A7 | 补内容 | `.../fill_content.py` | `_工作.docx --scan --date` | 就地改 / `--out` | 未定义 | [W] |
| A8 | 图片审查 | `.../review_pics.py` | `--docx --scan --match --pending` | `_审查报告.md` | 未定义 | [R] |
| A9 | 内容审查 | `.../respond_change.py` | docx + 三 json | stdout | ok&&PASS→0，否则 **1** | [R] |
| A10 | 排版 | `安全隐患排版修改/layout_chain.py` | docx `--date` | 覆盖活文件 | **仅 0/1，无闸门** | [W] |
| A11 | 跨日去重 | `hazard-crossday-dedup/scripts/hazard_crossday_dedup.py` | `--yesterday --today` | 删行（写） | **无 dry-run 强制** | [X][G] |
| A12 | 统计 | `hazard-rectification-stat/scripts/hazard_stat.py` | docx `--out` | `hazard_stat_<date>.json` | 护栏 1 + `--skip-guard` | [R] |
| A13 | 封面回写 | `隐患图片映射插入/scripts/sync_cover.py` **或** `监理日志日常流水线/scripts/coversheet_build.py --write` | docx | 就地覆盖 | 护栏 1 + `--skip-guard` | [W] |
| A14 | 汇报生成 | `安全隐患汇报生成/scripts/gen_report.py` | docx `--stat --date` | 汇报 md | 护栏 1 + `--skip-guard` | [W] |

### B 支 · 监理日志

| # | 节点 | 脚本真身 | 退出码语义 |
|---|---|---|---|
| B1 | 建当日目录 | `init_today.py` | 0 成功 / 1 昨日未找到 / 其余 1 |
| B2 | 图片统一 | `unify_pics.py` | 未查证 |
| B3 | 模板匹配 | `match_template.py` | 未查证 |
| B4 | **AI 手写 17 字段** | **无脚本** | 无退出码 → **控制流真空** |
| B5 | 键名自检 | 未查证 | — |
| B6 | xlsx 提取 | `extract_xlsx.py` | — |
| B7 | 渲染日报 | `gen_batch_v10.py` | — |
| B8 | 复查日报 | `复查` 类脚本 | — |

---

## 二、实测 DAG（真实依赖，非文档声称）

```
                    ┌─ A0 locate_yesterday ─┐
                    │   exit 0/1/2/3         │
                    ▼                        │
              A1 init_today [W]              │
                    │                        │
                    ▼                        │
        ╔═══════════════════════════════════╗│
        ║  以下 6 步必须「分阶段单跑」        ║│
        ║  （run_pipeline.py:46 明确禁止整跑）║│
        ╚═══════════════════════════════════╝│
                    │                        │
                    ▼                        │
              A3 scan_pics [R] ──► _scan.json
                    │
                    ▼
              A4 match_verify [R] ──► _match.json / _待补全.json / _match_after.json
                    │
                    ▼
              A5 insert_pics [W] ──► _工作.docx
                    │
                    ▼
              A6 verify_landing [R]  ◄── fail_count>0 ⇒ exit 1 ■阻断
                    │
                    ▼
              A7 fill_content [W]
                    │
                    ▼
       ┌────────────┴────────────┐
       ▼                         ▼
  A8 review_pics [R]        A9 respond_change [R]
       └────────────┬────────────┘
                    ▼
              A10 layout_chain [W] ◄── 无闸门、无阶段标记 ★漏洞
                    │
                    ▼
        ┌───────────┴───────────┐
        ▼                       ▼
  A11 跨日去重 [X][G] ──► 删行
        │                       │
        │  ┌────────────────────┘
        ▼  ▼
   ┌────┴──┴─────┐
   │  ⚠ 三点同挂  │  A12 stat ─┐
   │  同一前置：  │  A13 cover ├─ 都只查 dedup_done
   │  dedup_done  │  A14 report┘   且都带 --skip-guard
   └─────────────┘
```

**关键：A11 去重删行后，A12/A13/A14 必须全链重跑**——这是「收口后定向修订级联铁律」，
但代码里没有任何机制保证它，只靠 SKILL.md 自然语言嘱咐。

---

## 三、工序边界冲突表（4 套矛盾清单逐条对照）

`监理日志日常流水线/SKILL.md` 一份文件里躺着 **4 套互不相同的工序清单**：

| 出处 | 行 | 步数 | 序列 |
|---|---|---|---|
| ① frontmatter description | L3 | 9 | 初始化→昨日定位→去重→补全→排版→统计→封面核对→汇报→异常 |
| ② 执行序标题 | L23 | — | 「按 **V8 六阶段**依序执行」← 与①③④ 全不一致 |
| ③ 执行序正文 | L44–56 | 9 | 同① |
| ④ 标准工序 | L73–113 | **5** | 填表 → 去重 → 排版 → **统计+汇报** → 封面核对 |
| ⑤ 工序顺序说明 | L117 | **6** | 填表 → 去重 → 排版 → 统计 → **封面核对** → 汇报 |

### 冲突点精确到条

| 冲突 | ①③ | ④ | ⑤ | 谁对 |
|---|---|---|---|---|
| **封面 vs 汇报 顺序** | 封面→汇报 | 汇报...`统计+汇报`→封面 | 封面→汇报 | **2:1，①③⑤胜**——但同一文件里 ④ 白纸黑字反过来 |
| **统计/汇报 是否合并** | 分开 | **合并为一步** | 分开 | 2:1 |
| **去重位置** | 排第 3（排版前） | 排第 2（排版前） | 排第 2 | 一致，但**与代码矛盾** ↓ |
| 步数 | 8–9 | 5 | 6 | **无一致答案** |

### ★ 最关键矛盾：文档说去重在排版前，代码说去重在统计前

- **文档**（①③④⑤ 全套）：去重 → **然后** 排版
- **代码**（`run_pipeline.py:22` 注释原文）：
  > 「跨日去重不在本脚本执行——按新流程它**后移至「统计汇报前」单独运行**，
  > 保证映射在未去重清单上做、序号配对可靠」

→ 真实正确顺序是 **映射 → 排版 → 去重 → 统计 → 封面 → 汇报**，
而 `SKILL.md` 从头到尾写的是 **去重 → 排版**。**AI 照着 SKILL.md 走，100% 走错顺序。**

这才是「跳出控制 / 遗漏控制」的根因之一：**规范文本与代码实现已经分叉**，
而 AI 只读规范文本。

---

## 四、控制流缺陷清单（可代码化，不再靠嘱咐）

| # | 缺陷 | 实证 | 后果 |
|---|---|---|---|
| D1 | 护栏残废 | `state.py::PHASE_FLAGS` 有 8 个阶段，但 `check_cover_prerequisite()` **只查 `dedup_done` 一个** | 排版没跑也能出统计 |
| D2 | 护栏挂错地方 | `state_path()` = `<docx父目录>/.process/state.json`，状态绑在**文件位置**上 | 换目录/改名 → 状态全失联 |
| D3 | 逃生口遍地 | `hazard_stat.py:154` / `gen_report.py:254` / `sync_cover.py:118` 都带 `--skip-guard` | AI 遇阻就加 flag，护栏形同虚设 |
| D4 | 逃生口写进检查表 | `SKILL.md:159`「去重（**若执行**）…」 | 检查表本身教 AI 可以不做 |
| D5 | 教 AI 绕过 | `SKILL.md:170`：护栏「**必然拦截**」→「**用 `--skip-guard` 继续**」 | 主动培训 AI 破防 |
| D6 | 退出码语义混乱 | `locate_yesterday` 用 0/1/2/3 表达 4 种业务结果；其余脚本大量 0/1 | 编排层无法区分「该重试」和「该找人」 |
| D7 | 同一动作多入口 | `run_pipeline.py` / `layout_chain.py` / `respond_change.py` 都能改 docx | 谁最后写的无法追溯 |
| D8 | B4 无脚本 | 日报 17 字段由 AI 手写 | **控制流真空区**，无校验无退出码 |
| D9 | 前置校验靠自觉 | A12/A13/A14 三点同挂 `dedup_done`，删行后不重跑无任何拦截 | 封面数字与实际行数脱钩 |

---

## 五、拟建骨架如何对治（映射表）

| 缺陷 | 骨架机制 |
|---|---|
| D1 | 每个节点声明 `requires=['a3','a4']`，**全链**校验，非单点 |
| D2 | 状态挪到 `<项目根>/.pipeline/<date>/state.json`，与 docx 解耦 |
| D3 D4 D5 | **删除全部 `--skip-guard`**；改 `run.py bypass <step> --reason … --i-am-sure`，强制落 `guard_bypassed` 记录并**交付时自动打印** |
| D6 | 统一三色退出码：**0 完成 / 3 人工闸门 / 2 前置缺失 / 1 脚本错误** |
| D7 | 唯一入口 `run.py`；子脚本检测被直接调用 → **exit 2** |
| D8 | B4 定义为显式 `gate` 节点（paused + exit 3），AI 写完调 `resume` 才继续 |
| D9 | A11 去重后自动失效 A12/A13/A14 标记，强制重跑 |

---

## 六、脚手架边界（Phase 0 只确认，不动手）

- 骨架文件：`C:/Users/张谦/AISkills/_pipeline/run.py`（约 180 行，**纯标准库**，无第三方依赖）
- 路径钉死：`C:/Users/张谦/AISkills/`（已核实 `AiSkills` 与 `AISkills` **inode 相同、同一物理目录**，Windows 大小写不敏感；`.workbuddy/skills → /c/Users/张谦/AISkills`）
- **不动**：`§0启动契约.md` / `默认策略.md`（这两份是评测基准，0 变更）
- **第三层要瘦身**：7 个 SKILL.md 删掉各自重复的「工序」章节，改为一句「本 skill 提供以下操作，由 run.py 编排」
