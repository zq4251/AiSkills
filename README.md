# AISkills 跨设备 Skill 管理体系操作文档

## 体系概览

```
  豆包工作台 ──┐
  Codex ───────┤
  (未来可扩展) ──┼──▶  ~/AISkills/  ◀──▶  Git 远程仓库
                    ▲
               Master 主目录（唯一事实来源）
```

- **主仓库路径**：`C:\Users\张谦\AISkills`
- **远程仓库**：https://github.com/zq4251/AiSkills （Private）
- **同步工具**：skills-link v1.3.0（Windows 使用 Junction，无需管理员权限）
- **已链接 Agent**：
  - 豆包工作台：`C:\Users\张谦\DoubaoWork\skills` → `~/AISkills`
  - Codex：`C:\Users\张谦\.codex\skills` → `~/AISkills`
- **内置 Skill**：豆包工作台自带的 95 个系统 Skill 仍在原目录（`.skills`），由应用自动管理，不纳入同步
- **Codex 内置技能**：`.system/` 目录已复制到主仓库供 Codex 使用，并通过 `.gitignore` 排除同步

---

## 日常使用

### 编辑或新增 Skill

直接在 `~/AISkills` 中操作即可，所有已链接的 Agent 即时生效：

```bash
# 新建 Skill
mkdir ~/AISkills/my-new-skill
# 创建 SKILL.md ...
```

### 推送到远程仓库

```bash
cd ~/AISkills
skills-link sync
# 或使用自定义提交信息
skills-link sync -m "更新了监理日志 Skill"
```

### 从远程拉取最新版本

```bash
cd ~/AISkills
git pull
# 或直接运行（会自动拉取）
skills-link
```

### 查看状态

```bash
cd ~/AISkills
skills-link health    # 检查所有链接状态
skills-link list      # 列出所有 Skill
```

---

## 新设备环境恢复

在新电脑上执行以下步骤：

### 1. 安装前置环境

- 安装 [Node.js 18+](https://nodejs.org/)
- 安装 [Git](https://git-scm.com/)
- 安装 skills-link：

```bash
npm i -g skills-link
```

### 2. 克隆主仓库

```bash
git clone <你的远程仓库地址> ~/AISkills
```

### 3. 运行 skills-link

```bash
cd ~/AISkills
skills-link
```

工具会自动检测已安装的 Agent 并创建 Junction 链接。

> **注意**：如果新电脑用户名不同，config.yaml 中的路径需要更新。
> 运行 `skills-link setup` 可重新进入交互式配置。

### 4. Codex 用户额外步骤

如果在新电脑上使用 Codex，首次运行后需要将 Codex 内置技能目录复制到主仓库：

```bash
# skills-link 会自动备份原始目录到 .codex/skills.backup
cp -r ~/.codex/skills.backup/.system ~/AISkills/.system
```

---

## 启用新的 Agent

安装新的 AI 编程工具（如 Claude Code、Cursor 等）后：

```bash
cd ~/AISkills
skills-link app       # 交互式管理已启用的 Agent
```

或直接编辑 `~/AISkills/config.yaml`，将对应 app 的 `enabled` 改为 `true`，然后运行 `skills-link`。

### 添加豆包工作台到其他设备

豆包工作台不是 skills-link 内置识别的 Agent，已作为自定义 app 添加到 config.yaml：

```yaml
- name: DoubaoWork
  skillsPath: C:/Users/<用户名>/DoubaoWork/skills
  enabled: true
```

在新设备上需要将路径中的用户名改为实际用户名。

---

## 从 GitHub 安装第三方 Skill

```bash
cd ~/AISkills
skills-link add vercel-labs/agent-skills              # 安装整个仓库
skills-link add vercel-labs/agent-skills -s web-design  # 安装指定 Skill
```

---

## 备份与恢复

- 原始 Skill 目录已备份为：
  - 豆包工作台：`C:\Users\张谦\DoubaoWork\skills.backup`
  - Codex：`C:\Users\张谦\.codex\skills.backup`
- 确认一切正常后可自行删除备份目录
- 如需撤销所有链接：`skills-link reset`

---

## 目录结构说明

```
~/AISkills/
├── config.yaml          # skills-link 配置（Agent 路径、Git 设置）
├── .gitignore           # Git 忽略规则
├── .system/             # Codex 内置技能（不同步）
├── skill-1/             # 各 Skill 子目录
│   └── SKILL.md
├── skill-2/
│   ├── SKILL.md
│   ├── scripts/
│   └── references/
└── ...
```

---

## 常用命令速查

| 命令 | 说明 |
|------|------|
| `skills-link` | 主命令，检查状态、拉取远程、自动修复链接 |
| `skills-link sync` | 提交并推送本地更改到 Git 远程 |
| `skills-link list` | 列出本地所有 Skill |
| `skills-link health` | 检查所有 Junction 链接健康状态 |
| `skills-link app` | 管理已启用的 Agent |
| `skills-link add <repo>` | 从 GitHub 安装 Skill |
| `skills-link setup` | 重新进入交互式配置 |
| `skills-link reset` | 重置到使用前状态（删除链接，恢复备份） |
| `skills-link watch` | 启动文件监听，自动同步变更 |
