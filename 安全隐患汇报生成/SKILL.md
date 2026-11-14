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

## 附：拟处罚事项明细（2026-10-30 张谦要求）

安全帽 / 安全带 / 违规插座属**直接处罚类**，不进隐患清单；汇报末尾自动追加一张明细表，供开具处罚通知单。

| 项 | 规则 |
|---|---|
| 数据源 | `<当日>/处罚单/处罚单明细.json`（由 `隐患图片映射插入/scripts/penalty_archive.py` 产出） |
| 触发 | 自动探测；**条目为 0 则整段不出**（不写空表、不占位） |
| 关闭 | `--no-penalty`；指定路径用 `--penalty-json <file>` |
| 标题 | `附：拟处罚事项明细（安全帽／安全带／违规用电）` |
| 表列 | 序号｜楼栋／部位｜违规事实｜建议条款｜计罚口径｜建议金额｜照片 |
| 事实来源 | 清单 `desc`（原文件名去扩展名），**禁止读图补写**（C-23） |
| 汇总句 | `汇总：<族> 第N条 <口径> <数量> 项，计 <金额> 元；…`；金额不可确定写 `金额合计【待填】，待总监援引条款后核定` |
| 条款口径 | 安全帽 200 元/人（第26条）｜安全带 500 元/处（第47条）｜多孔插板无直对应条款→【待填】 |
| 边界 | 无照片的处罚类事项**不进本表**（表内「照片」列必须可指向 `处罚单/` 内实际文件），改由正文说明段留痕 |
| 计数口径 | 数量 = **图片张数**；一图多人/多处须现场核定人数后乘单价，不得按图数直接当人数 |

## 用法

```bash
PY="C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
SK="C:/Users/张谦/AISkills/安全隐患汇报生成"
DOC="D:/项目/黄石二中/监理日志/2026年8月/8月3日/安全隐患巡查整改销项清单08.03.docx"

"$PY" "$SK/scripts/gen_report.py" "$DOC"
#   可选：--stat <指定json>  --date YYYY-MM-DD（定位 .process 内 stat json）
```

成品：`工作目录根/安全隐患汇报_<YYYYMMDD>.docx`（如 `安全隐患汇报_20260803.docx`）。
过程 JSON 留在 `.process/`，根目录只留成品。

## 异地补发 / 重建历史日期的汇报（2026-09-22 新增）

场景：把某个**已过去日期**的汇报重新生成到另一个目录（补发、异地复核、版本重建）。

两个坑，必须先知道：

1. **输出路径恒为「销项清单 docx 的同级目录」**，脚本不接受 `-o`；想让成品落目标目录 T，就得把清单复制到 T 根再跑（清单若放 `T/.process/`，成品也会落进 `.process/`）。
2. **阶段护栏的正确处置（2026-10-08 口径变更）**：护栏查的是 `dedup_done` 标记。**正常流程下应当先跑去重**，标记自然置位、护栏自然放行。
   - ⚠️ **`--skip-guard` 已作废，不得使用**。
   - 若为**历史日期清单补建汇报**（T 里天然无 `dedup_done`）：正确做法是在 T 的 `.process/` 下补建状态标记，而非绕过护栏。补建方式：
     ```bash
     # 在目标目录写 state.json，声明该清单已完成去重与相应阶段
     "$PY" -c "import sys; sys.path.insert(0, r'$SK/scripts'); import state; state.write_state(r'$T/安全隐患巡查整改销项清单09.21.docx', phase='dedup', verdict='PASS')"
     ```
   - 确因特殊原因必须跳过时，须**醒目报备**被跳过的步骤与理由，记录留档。

```bash
PY="C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
SK="C:/Users/张谦/AISkills/安全隐患汇报生成"
T="D:/资料/WorkBuddy/<会话目录>"; SRC="<源清单所在目录>"
mkdir -p "$T/.process"
cp "$SRC/安全隐患巡查整改销项清单09.21.docx" "$T/"
cp "$SRC/.process/hazard_stat_2026-09-21.json" "$T/.process/"
# 历史日期补建：先在 T/.process 写状态标记（替代已作废的 --skip-guard）
"$PY" -c "import sys; sys.path.insert(0, r'$SK/scripts'); import state; state.write_state(r'$T/安全隐患巡查整改销项清单09.21.docx', phase='dedup', verdict='PASS')"
"$PY" "$SK/scripts/gen_report.py" "$T/安全隐患巡查整改销项清单09.21.docx" --date 2026-09-21
# → SAVED -> $T/安全隐患汇报_20260921.docx
```

**重建后的零漂移验证**（剔除易变属性后比对 `word/document.xml` 的 md5）：

```python
import zipfile, hashlib, re
def sig(p):
    x = zipfile.ZipFile(p).read('word/document.xml').decode('utf-8')
    x = re.sub(r'\sw:rsid\w*="[^"]*"', '', x)
    x = re.sub(r'\sw14:(?:para|text)Id="[^"]*"', '', x)
    return hashlib.md5(x.encode('utf-8')).hexdigest()
```

2026-09-22 实测：9/21 重建件与项目原件同为 33,363 B，`document.xml` md5 均为 `97af400500a7c89135ed220576411187` → 重建零漂移。

## 复核

生成后回读全文，确认：(1) 无括号字符（表0 固定行「6#、9#（地下室区域）」为沿用版式，允许）；(2) 无「完成时限」残留、无 `2026.09.xx` 类具体日期；(3) 合计 = 已整改 + 未整改；(4) 未整改 = 已逾期 + 未到期；(5) 明细表行数 = 隐患总数。

## 模板路径（2026-09-15 加固）

`gen_report.py` 的 `_TPL_DIRS` 候选列表（逐个探测、取首个命中；`.md` 与 `.docx` 各自独立解析）：

```
C:\Users\张谦\.dsh\skills\07-situation-report\模板        ← 原固定路径，2026-09-15 起本机已不存在
D:\DSHHome\skills\skills\07-situation-report\模板          ← 2026-09-15 实测实际位置
D:\DSHWorkSpaces\DSH工具\skills\07-situation-report\模板
```

背景：2026-09-15 运转时脚本报「模板文件读取失败 + 模板缺失」直接退出——DSH 技能目录随部署漂移（`.dsh\skills` 消失），两个模板常量均为硬编码。已改为候选路径解析 + 保留原路径优先。**若再次全候选落空，脚本仍会明确报「模板缺失」而不是静默降级**（兜底内嵌模板仅用于 `.md` 文本句，docx 底稿缺失即终止）。

## 修复记录

- **2026-09-15 · 模板路径硬编码致汇报生成中断（见上「模板路径」）**：`--template` / `--template-docx` 未显式传入时按候选表解析；同日已跑通（`安全隐患汇报_20260915.docx`，33,024 B）。
- **2026-09-10 · 换行变体漏匹配（重要）**：`gen_report.py` 隐患明细单元格原用 `content.replace('问题：','').split('。完成时限')[0]`，遇源清单「…风险。\n完成时限：2026.09.11前」这种**句号换行**写法时 `split` 不命中，导致汇报表内残留具体日期，违反「未整改只说到期与否」约束。已改为：
  ```python
  content = re.split(r'(?:完成时限|整改时限|要求完成时间|完成时间)', content)[0]
  content = re.sub(r'\s+', ' ', content).strip(' 。、，；,')
  ```
  交付前必须回读确认 `完成时限` 计数为 0。
- **2026-09-12 · 表0「6#、9#（地下室区域）」行恒为 0（已修复）**：`by_building` 的键是清单正文块名（`9#`／`6#`），而表0 汇总行标签是 `6#、9#（地下室区域）`，原实现 `byb.get(bname)` 直接落空 → 该行恒 0/0/0，与下方明细表（明明列出 9# 条目）及合计自相矛盾。9/10、9/11 汇报均带此错。
  修复：新增 `label2bldgs` 合并映射，按标签聚合多个块名，未在映射内的标签行为不变。
  ```python
  label2bldgs = {'6#、9#（地下室区域）': ['6#', '9#']}
  bdata = {'total': 0, 'done': 0, 'undone': 0}
  for _bl in label2bldgs.get(bname, [bname]):
      _d = byb.get(_bl)
      if _d:
          for _k in bdata:
              bdata[_k] += _d.get(_k, 0)
  ```
  修复后复核：该行合计 = 各块之和，且「表0 各楼栋 total 之和 = 合计 total = 明细表行数」三者一致（9/12 实测 0+0+2+3+2+5+2+1=15 ✓）。备份 `scripts/gen_report.py.bak_20260912`。
