---
name: aiskills-git-sync
version: 1.0.0
description: 将本机 AISkills 仓库（三个 Agent skills 目录 Junction 的主仓库）的 Skill 变更同步到 GitHub，并在仓库 .git/refs 或 pack 文件被外部删除、git 报 "not a git repository" 时完成诊断与恢复。触发词：同步 AISkills、上传 skill 到 github、SKILL_UPLOAD_PLAN、skill 同步 git、git 仓库损坏/refs 丢失恢复。
agent_created: true
triggers:
  - 同步 AISkills
  - 上传 skill 到 github
  - SKILL_UPLOAD_PLAN
  - git 仓库损坏
  - refs 丢失
---

# AISkills → GitHub 同步与仓库修复

## 固定事实

| 项 | 值 |
|---|---|
| 主仓库（唯一事实来源） | `C:\Users\张谦\AISkills` |
| 远程 | `https://github.com/zq4251/AiSkills.git`（Private，分支 main） |
| Junction | `~/DoubaoWork/skills`、`~/.codex/skills`、`~/.workbuddy/skills` → 均指向主仓库 |
| Git 身份 | user.name=`zq4251`，凭据在 Windows Credential Manager，push 免密 |
| 已提交的运行时文件 | `AGENT_SETUP_PROMPT.md`、`README.md`、`config.yaml` |

**铁律：每次操作前先 `ls` 取当前状态，禁止写死 commit hash 或文件清单。**

## 一、环境操作要点（踩过的坑）

1. **Bash 工具的 cwd 在每次调用间重置** —— 每条命令都要重新 `cd`，不要假设上一条的目录还在。
2. **PowerShell 工具在本环境输出捕获异常**（返回空 stdout）—— 改用 Bash 调用 Python 脚本。
3. **git 传中文路径参数不可靠**（`git -C "C:/Users/张谦/AISkills"`、`--git-dir=...` 会报 not a git repository）——用 Python `subprocess.run([...], cwd=REPO)` 最稳；中文 cwd 本身没问题。
4. **中文 commit message** 用 Python `-m` 参数传递，比 Bash 命令行可靠。
5. `git pull --rebase` 遇未暂存变更会直接拒绝（`cannot pull with rebase: You have unstaged changes`）——先 `git stash push -u`，拉取后 `git stash pop`。
6. **写操作前先备份**：工作区未提交文件 + 整个 `.git`（含 reflog，是关键恢复线索）。

## 二、标准同步流程

```python
import subprocess
REPO = r"C:\Users\张谦\AISkills"
def git(*a):
    r = subprocess.run(["git", *a], cwd=REPO, capture_output=True,
                       text=True, encoding="utf-8", errors="replace")
    print("$ git", *a, "->", r.returncode)
    print(r.stdout.strip() or r.stderr.strip())
    return r
```

1. `git status --short --untracked-files=all` —— 盘点变更，人工核对
2. **确认写入已停止**：打印待提交文件的 mtime 并与当前时间比对。若数秒前仍在变化，说明有并发会话/外部进程正在写入，等其稳定后再提交，避免提交半写入内容（本仓库已多次发生）。
3. 确认 `.gitignore` 覆盖垃圾类别（见第四节）
4. `git fetch origin` → 比较 `git rev-list --count main..origin/main`；有差异才 rebase
5. 分两批提交（结构清晰）：
   - 提交 1：新增文件（`git add -- <新路径...>`）
   - 提交 2：修改文件（`git add -A`）
6. `git push origin main`
7. 验证：`git status -sb` 无 ahead、`git ls-remote origin main` 的 hash == 本地 `git rev-parse main`
8. **push 后重建 `refs/remotes/origin/main`**（必然消失，见第三节末）

## 三、故障：git 报 "not a git repository" 但 .git 存在

### 诊断（3 步定位）

```python
os.path.isdir(r"...\.git\refs")        # False → refs 被删，这是主因
os.listdir(r"...\.git\objects\pack")   # 只有 .idx 没有 .pack → 对象库同时损坏
# .git/logs/ 下的 reflog 通常完好 → 恢复依据
```

`git is_git_directory()` 校验 `.git/refs` 是否存在；缺它就直接判定非仓库，与本仓库是否真有数据无关。

### 恢复（5 步，顺序不可乱）

1. **备份**：未提交的工作区文件（只存在于本地）+ 整个 `.git`。
2. **取 SHA**：读 `.git/logs/refs/heads/main` 最后一行，格式 `<old> <new> <actor> <ts>\t<msg>`，取**第 2 个字段**（new-sha）为该分支当前值；`logs/refs/remotes/origin/main` 同理取远程跟踪值。
3. **重建 refs**：创建 `refs/{heads,remotes/origin,tags}` 目录，写入
   - `refs/heads/main` = new-sha
   - `refs/remotes/origin/main` = 远程 sha
   - `refs/remotes/origin/HEAD` = `ref: refs/remotes/origin/main`
   - 全部 UTF-8 **无 BOM**、LF 换行
4. **清孤儿索引 + 重新拉取对象**：删除 `objects/pack/multi-pack-index` 与所有 `pack-*.idx`（对应 `.pack` 已丢失，属废文件），然后 `git fetch origin --prune` 重新下载 pack。
5. **验证**：`git fsck`（仅 dangling blob 属正常）、`git rev-parse main origin/main`、`git status -sb`。

### 已观测的复发现象（可复现）

**每次 `git push` 之后，`.git/refs/remotes/origin/main` 必定消失**，`git status -sb` 显示 `## main...origin/main [gone]`。判断为外部机制在清理 `.git/refs`（与第三节的仓库损坏同源）。

- **影响面**：仅状态显示异常。push / pull / commit 功能均正常，远程数据无风险。
- **处置**：push 后用 Python 或直接写文件重建该引用：

```python
os.makedirs(os.path.join(REPO, ".git", "refs", "remotes", "origin"), exist_ok=True)
open(..., "w", encoding="utf-8", newline="\n").write("<本地 main 的 sha>\n")
# 另写入 refs/remotes/origin/HEAD = "ref: refs/remotes/origin/main\n"
```

**根因预防建议**：将 `AISkills/.git` 加入 Syncthing 忽略列表——`.git` 参与跨机同步是已知的仓库损坏诱因；同时排查 C 盘空间清理与 skills 自动同步进程是否扫描到 `.git`。

## 四、不应提交的文件（.gitignore 已覆盖）

| 类别 | 规则 |
|---|---|
| Python 缓存 | `__pycache__/`、`*.pyc`、`*.pyo` |
| 脚本历史备份 | `*.bak_*` |
| Word 历史模板 | `*备份*.docx` |
| 语料/文档备份 | `*_备份_*.md` |
| WorkBuddy 迁移状态 | `.model_invocation_to_override_migration.json` 等 |

提交前必做：`git status --short --untracked-files=all | grep -E "__pycache__|\.bak_|备份|migration|\.pyc"` 应无输出。

## 五、交付前复核

- [ ] `git status --short` 为空（工作区干净）
- [ ] `git status -sb` 显示 `## main...origin/main` 且无 ahead
- [ ] `git ls-remote origin main` == `git rev-parse main`
- [ ] 三个 Junction 仍指向主仓库（`os.readlink` 解析为 `C:\Users\张谦\AISkills`）
