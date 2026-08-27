# Skill 跨设备复用 — Agent 执行提示词

> 将本文件全部内容复制给任意具备命令行执行能力的 AI Agent（WorkBuddy、DeepSeek Harness、扣子、豆包等），
> 它会自动完成 Skill 环境的搭建/恢复。适用于 Windows / macOS / Linux。

---

## 提示词正文（从下方分隔线开始复制）

---

# 任务：搭建基于 Git 的跨设备 Skill 共享环境

## 背景

我有一套通过 skills-link + Git 管理的 Skill 库，主仓库在 GitHub 私密仓库中。
请帮我在**当前电脑**上恢复/搭建这套环境，让本机所有 AI Agent 共享同一份 Skill。

## 关键信息

- **Git 远程仓库**：`https://github.com/zq4251/AiSkills.git`（Private）
- **主仓库本地路径**：`~/AISkills`（即 `C:\Users\<用户名>\AISkills` 或 `/home/<用户名>/AISkills`）
- **同步工具**：skills-link（npm 包，Node.js 18+）
- **GitHub 账号**：zq4251
- **Git 提交身份**：user.name = `zq4251`，user.email = `915277353@qq.com`

## 环境说明

skills-link 的工作原理：将各 AI Agent 的 skills 目录通过符号链接（Windows 上为 Junction，
无需管理员权限）指向 `~/AISkills` 主目录，实现一处编辑、多 Agent 即时生效。

**已在使用的 Agent 及其 Skill 路径：**

| Agent | Skill 路径 | 说明 |
|-------|-----------|------|
| 豆包工作台 (DoubaoWork) | Windows: `C:\Users\<用户名>\DoubaoWork\skills`；macOS: `~/DoubaoWork/skills` | **非 skills-link 内置识别**，需作为自定义 app 写入 config.yaml |
| Codex (OpenAI) | `~/.codex/skills` | skills-link 内置支持；其 `.system/` 子目录是内置技能，需特殊处理 |
| 其他 Agent（Claude Code、Cursor 等） | `~/.claude/skills`、`~/.cursor/skills` 等 | skills-link 自动识别，安装后改 config 启用即可 |

**不纳入同步的内容：**
- 豆包工作台自带的 95+ 系统 Skill（位于 `.doubaowork/.../workspace/.skills`），由应用自动管理，**不要移动或链接**
- Codex 的 `.system/` 目录（内置技能），复制到 AISkills 供 Codex 使用但通过 `.gitignore` 排除

## 请按以下步骤执行

### 第 1 步：检查环境

检查以下工具是否已安装，未安装则提示我安装：
- Node.js 18+（`node --version`）
- Git（`git --version`）
- skills-link（`skills-link --version`，未安装则执行 `npm i -g skills-link`）

同时检查当前操作系统和用户名，确定主仓库路径。

### 第 2 步：配置 Git 身份（如未配置）

```bash
git config --global user.name "zq4251"
git config --global user.email "915277353@qq.com"
```

Windows 上额外配置凭据管理器：
```bash
git config --global credential.helper manager
```

macOS 上：
```bash
git config --global credential.helper osxkeychain
```

Linux 上：
```bash
git config --global credential.helper store
```

### 第 3 步：克隆或更新主仓库

**如果 `~/AISkills` 不存在**：
```bash
git clone https://github.com/zq4251/AiSkills.git ~/AISkills
```

**如果 `~/AISkills` 已存在且是 Git 仓库**：
```bash
cd ~/AISkills && git pull
```

**如果 `~/AISkills` 已存在但不是 Git 仓库**（目录非空）：
先询问我是否备份后重新克隆，不要直接删除。

### 第 4 步：适配 config.yaml 中的本机路径

克隆后检查 `~/AISkills/config.yaml`：
1. 将 `masterDir` 中的用户名替换为本机实际用户名
2. 将 `DoubaoWork` app 的 `skillsPath` 替换为本机实际路径
3. 将 `Codex` app 的 `skillsPath` 替换为本机实际路径（`~/.codex/skills`）
4. 检查其他已安装 Agent 的路径是否正确
5. 扫描本机已安装的 AI Agent（检查 `~/.claude`、`~/.cursor`、`~/.codex`、`~/DoubaoWork` 等目录是否存在），
   将已安装的 Agent 在 config.yaml 中设为 `enabled: true`，未安装的保持 `false`

**注意**：
- `DoubaoWork` 是自定义 app，不在 skills-link 内置注册表中，必须手动保留
- `Universal`（`~/.agents/skills`）建议保持 `enabled: false`，避免豆包工作台同时扫描两个指向同一目录的链接导致重复
- Windows 路径在 yaml 中用正斜杠 `/`，如 `C:/Users/用户名/AISkills`

### 第 5 步：创建符号链接

```bash
cd ~/AISkills
skills-link
```

skills-link 会自动：
- 从 GitHub 拉取最新变更
- 检测已启用 Agent 的 skills 目录
- 将已有目录备份为 `.backup`
- 创建指向 `~/AISkills` 的符号链接/Junction

如果命令因交互界面无法自动完成，直接用系统命令创建链接：

**Windows（管理员权限不需要，用 Junction）：**
```powershell
# 先备份原目录（如果存在且不是 Junction）
if (Test-Path "C:\Users\<用户名>\DoubaoWork\skills") {
    Rename-Item "C:\Users\<用户名>\DoubaoWork\skills" "skills.backup"
}
New-Item -ItemType Junction -Path "C:\Users\<用户名>\DoubaoWork\skills" -Target "C:\Users\<用户名>\AISkills"
```

**macOS / Linux：**
```bash
mv ~/.codex/skills ~/.codex/skills.backup 2>/dev/null
ln -s ~/AISkills ~/.codex/skills
```

### 第 6 步：处理 Codex 内置技能（仅 Codex 用户）

如果本机安装了 Codex（`~/.codex` 存在）：
1. 检查 `~/.codex/skills.backup/.system` 是否存在
2. 如果存在且 `~/AISkills/.system` 不存在，复制：
   ```bash
   cp -r ~/.codex/skills.backup/.system ~/AISkills/.system
   ```
3. 确认 `~/AISkills/.gitignore` 中包含 `.system/`

### 第 7 步：GitHub 认证

如果 `git push` 需要认证：
- Windows/macOS 通常会弹出浏览器登录窗口，登录 zq4251 账号即可
- 如果需要 Token：访问 https://github.com/settings/tokens/new ，勾选 `repo` 权限，生成 classic token
- 首次 push 时用户名填 `zq4251`，密码粘贴 Token

### 第 8 步：验证

执行以下验证并向我报告结果：

```bash
cd ~/AISkills
skills-link health
skills-link list
```

验证清单：
- [ ] `~/AISkills` 存在且包含 Skill 子目录（每个含 SKILL.md）
- [ ] `skills-link health` 显示已启用的 Agent 链接正常
- [ ] 通过链接路径能读取到 SKILL.md（如 `cat ~/DoubaoWork/skills/监理日志/SKILL.md`）
- [ ] `git remote -v` 显示正确的远程仓库
- [ ] `git push` 能正常工作（可创建一个测试提交验证后回退）

### 第 9 步：后续使用说明

完成后告诉我：
1. 日常编辑 Skill 只需操作 `~/AISkills` 目录
2. 推送变更：`cd ~/AISkills && skills-link sync`
3. 拉取更新：`cd ~/AISkills && skills-link`（自动 pull + 修复链接）
4. 安装新 Agent 后：编辑 config.yaml 启用对应 app，再运行 `skills-link`
5. 原始目录备份在 `.backup` 中，确认无误后可删除

## 重要约束

1. **不要删除或移动豆包工作台的系统 Skill 目录**（`.doubaowork/.../workspace/.skills`）
2. **不要把 `.system/` 目录提交到 Git**（已在 .gitignore 中排除）
3. **不要在 Agent 的原始 skills 目录中直接编辑**——那些位置现在是链接，统一在 `~/AISkills` 编辑
4. 执行任何**删除、覆盖**操作前先告知我并等待确认
5. 如果某一步失败，报告错误信息和已完成的步骤，不要跳过
6. config.yaml 中包含本机绝对路径，换设备时必须更新用户名部分

---

## 提示词正文结束

---

## 使用方式

1. 在新电脑上打开任意 AI Agent（WorkBuddy / DeepSeek Harness / 扣子 / 豆包等）
2. 确保该 Agent 有命令行/终端执行能力
3. 将上方"提示词正文"部分完整粘贴发送
4. Agent 会自动检测环境、克隆仓库、配置链接并验证
5. 首次 GitHub 认证时按提示登录即可

## 维护建议

- 本文件随仓库同步，更新后所有设备可拉取最新版
- 新增 Agent 支持时，更新本文件中的 Agent 路径表和 config.yaml
- 如果 skills-link 版本升级后原生支持豆包工作台，可移除自定义 app 配置
