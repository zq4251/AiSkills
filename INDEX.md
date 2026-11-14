# INDEX.md — 卡住时去哪（人读版）

> **本文件由 `_lib/gen_index_md.py` 从 `INDEX.yaml` 生成，请勿手改。**  版本 1.0.0 ｜ 生成于 2026-10-17
> 唯一主入口：`安全隐患清单流水线-10月版/scripts/run_hazard.py` ｜ 仓库根：`C:/Users/张谦/AISkills`

---

## 一、现象 → 权威实现 → 命令

| 现象 / 我要找的 | 权威实现（唯一） | 命令 |
|---|---|---|
| **基准日** —— 巡检日（清单所对应的那一天），一切「完成时限/页码/封面统计」的时间原点 | `_lib/base_date.py::resolve_base_date` | `python _lib/base_date.py <清单.docx>` |
| 　└ 规则 | 显式 --date > 文档表头日期 > 文件名日期 > 报错退出（**禁止静默回退今天**） | |
| **完成时限** —— 当日新增隐患的整改期限 | `_lib/base_date.py::deadline` | `同 基准日（+2 由其 deadline 给出）` |
| 　└ 规则 | 基准日 + 2 天，**永不跳节假日**（status=停工 → 正文写「立即整改」） | |
| **闭环判定** —— 某张「整改后照片」是否表明该隐患已闭环 | `隐患图片映射插入/scripts/scan_pics.py::_analyze_pic` | `scan_pics.py <docx> --pics-dir <dir> --workdir <wk>` |
| 　└ 规则 | 文件名后缀 `_闭环` 为唯一真值，兼容历史 `_闭合`，**弃用 `_后`** | |
| **整改状态** —— 某行是否已整改 | `隐患图片映射插入/scripts/review_pics.py` | `review_pics.py <docx> --match <_match.json>` |
| 　└ 规则 | col5（整改后照片）有图 = 已整改；无图 = 未整改 | |
| **质量安全分流** —— 区分「质量问题」（不属安全隐患清单）与「安全问题」 | `隐患图片映射插入/scripts/match_verify.py::l0_classify` | `check_keywords.py（周检）` ｜ 四词表，**penalty（安全帽/安全带/多孔插板）优先级最高 → 直接处罚、不进清单** |
| **楼栋顺序** —— 明细块在文档中的固定排列次序 | `隐患图片映射插入/scripts/insert_pics.py::BUILDING_ORDER` | `grep BUILDING_ORDER insert_pics.py` |
| 　└ 规则 | 3# → 5# → 8-1 → 8-2 → 8-3 → 8-4 → 8-5 → 6# → 9# → 室外及其他区域 | |
| **格式规范** —— 清单 docx 的版式硬约束 | `安全隐患排版修改/layout_v3.py` | `unify_pics.py <docx> / layout_v3.py <docx>` |
| **页数** —— ①标题段「第1页/共N页」（N=ceil(块行数/3)，第1页恒为1）；②页脚「共M页」（M=Σ页数①） | `安全隐患清单流水线-10月版/scripts/page_mark.py` | `page_mark.py <清单.docx> --verify` |
| 　└ 规则 | 页数② == Σ页数①（机器勾稽） | |
| **交付闸门** —— 交付前的机器断言集合（A–L 共 13 项），全绿才放行 | `安全隐患清单流水线-10月版/scripts/gate_deliver.py` | `gate_deliver.py <清单.docx> --before <排版前快照>` |
| **检查点** —— 「产出物该长什么样」的规范性判据集合（与「隐患知识库」严格分离） | `检查点清单.xlsx` | `python _lib/gen_checklist.py` |
| **隐患知识库** —— 「世界上有哪些隐患」的领域知识（与「检查点」不同表） | `D:/项目/黄石二中/监理日志/隐患库/隐患知识库_v3.0.csv` | `match_fill.py <docx>` |
| **items契约** —— 模型产出的 items.json 在写入 docx 之前必须满足的断言 | `_lib/check_items.py::validate` | `python _lib/check_items.py --items <items.json> --docx <docx>` |
| 　└ 规则 | 结构(table/row/seq/content/measure) + 时限(基准日+2，程序推算) + 字数(≤90/≤85) + 动作词(须含分类具体动作词) | |

## 二、流程卡住 → 阶段 → 脚本 → 闸门 / 失败动作

| 阶段 id | 名称 | 脚本 | 闸门 / 失败动作 | 破坏性 |
|---|---|---|---|---|
| `preflight` | 开工前置检查 | `安全隐患清单流水线-10月版/scripts/preflight.py` | 六项（目录/底稿/昨日/图片目录/模板签名/无 ~$ 锁） → **退出码非 0，不开工** | 否 |
| `locate` | 昨日清单定位 | `安全隐患清单流水线-10月版/scripts/run_hazard.py::do_locate` | — | 否 |
| `needs_dedup` | 去重判定 | `安全隐患清单流水线-10月版/scripts/run_hazard.py::do_needs_dedup` | needs_dedup() 返回 (bool, evidence)，**不由模型判断** → **判不出 → 抛异常，流水线停在该步** | 否 |
| `dedup` | 跨日去重 | `hazard-crossday-dedup/scripts/hazard_crossday_dedup.py` | — | 是 |
| `pics` | 图片映射插入（分阶段） | `隐患图片映射插入/scripts/scan_pics.py, match_verify.py` | L0 词表 + L1 楼栋 / L2 楼层 / L3 关键字 → **进 _待补全.json** ⚠见漂移 | 是 |
| `gen_items` | 模型生成 items.json（半成品填空场景 A） | `(模型生成；提示词 reference/prompt.md)` | _lib/check_items.py → **拒绝进入 fill（exit 1）** | 否 |
| `insert` | 隐患图片插入（col3 新行 / col5 整改图） | `隐患图片映射插入/scripts/insert_pics.py` | 非破坏式插图（已有图跳过） | 是 |
| `fill` | 内容补全（三段式） | `隐患图片映射插入/scripts/fill_content.py` | check_measure_valid（措施须含分类动作词） | 是 |
| `layout` | 排版规范化 | `安全隐患清单流水线-10月版/scripts/unify_pics.py` | — | 是 |
| `sectpr` | 清除段内 sectPr（空白页根治） | `安全隐患清单流水线-10月版/scripts/clean_sectpr.py` | 回读复核，余量必须为 0 → **抛异常，不静默通过** | 是 |
| `stat` | 统计 JSON | `hazard-rectification-stat/scripts/hazard_stat.py` | — | 否 |
| `pagemark` | 两个页数回写 | `安全隐患清单流水线-10月版/scripts/page_mark.py` | 页数② == Σ页数① | 是 |
| `cover` | 封面核对/回写 | `监理日志日常流水线/scripts/coversheet_build.py` | — | 是 |
| `report` | 三版汇报 | `安全隐患汇报生成/scripts/gen_report.py` | — | 否 |
| `gate` | 交付闸门 | `安全隐患清单流水线-10月版/scripts/gate_deliver.py` | A–K 共 12 项全绿 → **只出草稿，禁止交付（退出码 1）** | 否 |
| `seqcheck` | 序号体检（可选） | `隐患图片映射插入/scripts/run_pipeline.py --phase seqcheck` | — | 否 |

## 三、链外专项（按需调用，不进工序）

| 专项 | 脚本 | 说明 |
|---|---|---|
| 隐患跨日闭合追踪（专项，D5 支） | `隐患跨日闭合追踪/scripts/*` | — |

## 四、已知漂移（文档 ↔ 代码）

### stage `pics`

**已知漂移（2026-10-17 实测）**：SKILL.md §9 称 pics 步调用
scan_pics / match_verify / insert_pics / fill_content 四者，
但代码 do_pics() 目前**只调用 scan_pics + match_verify**，
未调用 insert_pics / fill_content。即当前链在 match 之后停住，
插图与内容补全实际由外部（人工/模型）另行调起。
→ 处置方向二选一：① 把 insert+fill 接回 do_pics；② 回改 SKILL.md §9 描述。
未定前，INDEX 以代码为准（insert/fill 不属 pics 步）。

## 五、索引一致性自检

| 编号 | 名称 | 时机 | 判据 | 失败动作 | 状态 |
|---|---|---|---|---|---|
| CK-018 | 索引声明的权威实现被绕过 | preflight | 全库 grep，base_date.py 之外不得出现 date.today() 基准日回退 / 内联 +2 计算 | FAIL，列出违规文件与行号 | ✅ 基线已建立（2026-10-17）——六个消费方（scan/verify/fill_content/sync_cover/ scan_pics/extract）已全部改为委托 base_date.py，实测其内 `date.today()` 代码清零（仅剩 1 处注释提及）；扫描器尚待固化为可执行脚本。 |
