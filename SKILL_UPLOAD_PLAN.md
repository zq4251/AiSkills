# Skill 变更上传 Git 执行方案

> 生成时间：2026-09-01
> 用途：将 WorkBuddy 中优化后的全部 Skill 变更上传到 GitHub 远程仓库。
> 任何具备命令行能力的 Agent 拿到本文件即可执行，无需额外上下文。

---

## 一、背景上下文（Agent 必读）

### 1.1 体系架构

本机通过 skills-link + Git 搭建了跨 Agent 的 Skill 共享体系：

```
豆包工作台 (DoubaoWork\skills) ──┐
Codex (~/.codex/skills) ─────────┼──▶ ~/AISkills/ ◀──▶ GitHub Private
WorkBuddy (~/.workbuddy/skills) ─┘         (Junction 链接)
```

- **主仓库（唯一事实来源）**：`C:\Users\张谦\AISkills`
- **远程仓库**：`https://github.com/zq4251/AiSkills.git`（Private，分支 main）
- **同步原理**：三个 Agent 的 skills 目录均为 Windows Junction，指向同一个 AISkills 目录。在 WorkBuddy 中修改 Skill，实际写入的就是 AISkills。
- **Git 身份**：user.name=`zq4251`，凭据已存入 Windows Credential Manager，`git push` 免输入。
- **skills-link 配置**：`~/AISkills/config.yaml`，已启用 git.autoPush。

### 1.2 当前状态

- 上次提交：`adb0c66 Merge 11 WorkBuddy skills + link WorkBuddy to AISkills (54 skills total)`
- 此后在 WorkBuddy 中对多个 Skill 做了优化，产生 **19 个已跟踪文件变更** + **一批未跟踪文件**，尚未提交推送。
- 工作区存在 Python 缓存、历史备份、WorkBuddy 迁移状态文件等**不应提交的垃圾文件**，必须先排除。

### 1.3 关键约束

1. 只提交 Skill 的有效内容（SKILL.md、scripts、references、assets、正式模板）
2. **禁止提交**：`__pycache__/`、`.bak_*` 脚本备份、`*备份*.docx` 历史模板、WorkBuddy 迁移状态 JSON
3. 不删除任何本地文件，只通过 `.gitignore` 让 Git 忽略它们
4. 提交前必须 `git pull --rebase` 防止远程有新提交导致冲突
5. 提交信息要能反映本次优化内容，使用中文描述
6. 全程在 `C:\Users\张谦\AISkills` 目录下操作

---

## 二、变更清单（已核实）

### 2.1 已修改文件（19 项，git status 中为 M / D）

| Skill | 变更文件 | 类型 |
|-------|---------|------|
| dsh-安装启动排障 | SKILL.md | 修改 |
| 周检查记录 | SKILL.md | 修改 |
| 安全隐患排版修改 | fix_header_dates.py | 修改 |
| 安全隐患排版修改 | fix_page_numbering_v2.py | **删除** |
| 安全隐患排版修改 | layout_header.py | 修改 |
| 安全隐患排版修改 | layout_rows.py | 修改 |
| 安全隐患排版修改 | layout_title.py | 修改 |
| 安全隐患汇报生成 | scripts/gen_report.py | 修改（大幅扩充 +203 行） |
| 监理例会纪要 | SKILL.md | 修改 |
| 监理例会纪要 | scripts/generate_meeting_minutes.py | 修改 |
| 监理处罚通知单 | SKILL.md | 修改 |
| 监理日志日常流水线 | SKILL.md | 修改 |
| 监理日报自动生成 | SKILL.md | 修改 |
| 监理日报自动生成 | scripts/复查日报.py | 修改 |
| 监理日报自动生成 | 模板/黄石二中新校区监理日志模板.docx | 修改（当前正式模板） |
| 隐患图片映射插入 | scripts/fill_content.py | 修改 |
| 隐患图片映射插入 | scripts/respond_change.py | 修改 |
| 隐患图片映射插入 | scripts/scan_pics.py | 修改 |
| 隐患知识库补全 | scripts/match_fill.py | 修改 |

### 2.2 新增有效内容（需要提交）

| 路径 | 说明 | 文件数 |
|------|------|--------|
| `code-review/` | 新增 Skill（含 SKILL.md、README.md、_meta.json） | 3 |
| `code-simplifier/` | 新增 Skill（含 SKILL.md、references、scripts） | 6 |
| `监理日志打印/` | 新增 Skill（含 SKILL.md、3 个打印脚本） | 5 |
| `模板库/` | 共享模板目录（README.md + 监理日报正式模板 docx） | 2 |
| `supervision-notice/scripts/_run_z035.py` | 监理通知单新增脚本 | 1 |
| `监理日报自动生成/scripts/init_day.py` | 日报流水线新增初始化脚本 | 1 |

### 2.3 必须排除的垃圾文件（加入 .gitignore，不提交）

| 类别 | 具体内容 | 排除规则 |
|------|---------|---------|
| Python 缓存 | 7 个 `__pycache__/` 目录 | `__pycache__/` |
| 脚本备份 | gen_report.py.bak_0901_带数量、复查日报.py.bak_20260828、fill_content.py.bak_0828 | `*.bak_*` |
| Word 历史模板 | 5 个 `*备份*.docx`（0826、0828、0901 历史版本） | `*备份*.docx` |
| WorkBuddy 迁移状态 | .model_invocation_to_override_migration.json、.user_invocable_only_to_off_migration.json | 两个文件名 |
| Python 编译文件 | .pyc / .pyo | `*.pyc`、`*.pyo` |

---

## 三、执行步骤（Agent 按序执行）

### 步骤 1：进入主仓库并确认状态

```powershell
cd C:\Users\张谦\AISkills
git status
git branch --show-current   # 必须是 main
```

### 步骤 2：更新 .gitignore

在现有 `.gitignore` 末尾追加以下规则（保留已有内容，不要覆盖）：

```gitignore
# Python 缓存
__pycache__/
*.pyc
*.pyo

# 脚本历史备份
*.bak_*

# Word 历史模板备份
*备份*.docx

# WorkBuddy 迁移状态文件
.model_invocation_to_override_migration.json
.user_invocable_only_to_off_migration.json
```

### 步骤 3：验证垃圾文件已被忽略

```powershell
# 以下命令应该不再输出 __pycache__、.bak_、备份.docx、migration 文件
git status --short | Select-String "__pycache__|\.bak_|备份|migration"
```

若无输出，说明忽略规则生效。若仍有输出，检查 .gitignore 规则是否写错。

### 步骤 4：先拉取远程，避免冲突

```powershell
git pull --rebase origin main
```

若有冲突，停止并报告冲突文件，不要强制覆盖。

### 步骤 5：暂存全部有效变更

```powershell
git add -A
```

`.gitignore` 会自动排除垃圾文件。暂存后再次确认：

```powershell
# 查看将被提交的文件清单，人工核对没有垃圾文件混入
git status --short
# 统计文件数
git diff --cached --stat | Select-Object -Last 1
```

**核对要点**：
- 不应出现任何 `__pycache__`、`.bak_`、`备份`、`migration` 字样
- 应包含 2.1 的 19 项修改和 2.2 的新增内容
- `fix_page_numbering_v2.py` 应显示为 D（删除）

### 步骤 6：分两次提交（结构更清晰）

第一次提交：新增 Skill
```powershell
git commit -m "新增 Skill：code-review、code-simplifier、监理日志打印；新增共享模板库"
```

第二次提交：优化已有 Skill（先 reset 再选择性提交较复杂，可合并为一次）

> 若操作上难以拆分，可合并为单次提交：

```powershell
git commit -m "WorkBuddy 优化：更新监理日报/隐患排查/例会纪要等 Skill 脚本与文档，新增 code-review 等 Skill"
```

### 步骤 7：推送到 GitHub

```powershell
git push origin main
```

凭据已配置，正常情况下无需输入账号密码。若提示认证失败，报告错误，不要把 Token 写入 remote URL。

### 步骤 8：验证推送结果

```powershell
# 本地与远程应一致（ahead/behind 都为 0）
git status -sb
# 查看最新提交
git log --oneline -3
# 确认工作区干净（垃圾文件被忽略，不显示为未跟踪）
git status --short
```

---

## 四、完成标准（验证清单）

- [ ] `.gitignore` 已补充 5 类排除规则
- [ ] `git status` 中不再出现 `__pycache__/`、`.bak_*`、`*备份*.docx`、migration JSON
- [ ] 19 个已修改文件全部提交（含 1 个删除）
- [ ] 4 个新增内容（code-review、code-simplifier、监理日志打印、模板库）全部提交
- [ ] 2 个新增脚本（_run_z035.py、init_day.py）已提交
- [ ] `git push` 成功，`git status -sb` 显示 `## main...origin/main`（无 ahead）
- [ ] GitHub 网页端 https://github.com/zq4251/AiSkills 能看到最新提交
- [ ] 三个 Agent 的 Junction 未被破坏（验证命令如下）

```powershell
# 三个路径都应输出 Junction 和目标 C:\Users\张谦\AISkills
(Get-Item "$HOME\DoubaoWork\skills").LinkType
(Get-Item "$HOME\.codex\skills").LinkType
(Get-Item "$HOME\.workbuddy\skills").LinkType
```

---

## 五、异常处理

| 异常 | 处理方式 |
|------|---------|
| `git push` 认证失败 | 运行 `git config --global credential.helper manager`，再次 push 时按弹窗登录；不要在 URL 中嵌入 Token |
| pull --rebase 出现冲突 | 停止自动操作，输出 `git diff --name-only --diff-filter=U`，报告冲突文件清单等待决策 |
| 误提交了垃圾文件 | `git rm -r --cached <路径>` 移除暂存后重新提交，不要直接删除本地文件 |
| Junction 被破坏变成普通目录 | 备份该目录后删除，用 `New-Item -ItemType Junction -Path <agent skills路径> -Target C:\Users\张谦\AISkills` 重建 |
| 中文文件名在 git status 中显示为八进制转义 | 运行 `git config --global core.quotepath false` 恢复正常显示 |

---

## 六、给执行 Agent 的提示词（可直接复制）

```
请读取 C:\Users\张谦\AISkills\SKILL_UPLOAD_PLAN.md，按照其中"三、执行步骤"
将 WorkBuddy 优化后的全部 Skill 变更上传到 GitHub。严格遵守"二、变更清单"
中的分类：有效内容提交、2.3 节的垃圾文件通过 .gitignore 排除。完成后按
"四、完成标准"逐项验证并向我报告结果。任何删除/冲突操作先报告再执行。
```
