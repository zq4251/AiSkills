---
name: docx-监理文件信息统计
description: 只读统计 docx 文件信息——页面方向/尺寸、边距、表格数及各表宽度/布局、图片数及尺寸分布、段落/字数。纯读不改文件，用于监理日志等工程文档的快速体检、排版复核与前后一致性核对。触发词：统计文件信息、文件信息、文档体检、表格宽度核对、图片数量、审计 docx。
agent_created: true
---

# docx 监理文件信息统计（只读）

对指定 .docx 做无损信息统计，输出结构化报告，**绝不修改源文件**。

## 适用场景
- 排版前后核对（如表格是否统一宽度、图片是否统一尺寸）
- 快速了解文档规模（表格/图片/页数/字数）
- 监理日志等工程文档的归档前体检

## 运行方式
使用受管 Python（已预装 python-docx）：
```
PY="C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
"$PY" "<skill_dir>/audit.py" "<目标docx路径>"
```
- Windows 建议用 Git Bash 并先 `export MSYS_NO_PATHCONV=1` 防止路径被改写；或直接使用 PowerShell 调用同一 python.exe。
- 脚本只读取不 save，被 Word 占用的文件也能直接统计（只读不受写锁影响）。

## 输出字段
- **[页面]** 方向(纵/横)、页面尺寸(cm)、边距、文字可用宽(cm)
- **[表格]** 数量、每表宽度(cm)/type/布局(autofit|fixed)/行列数、宽度是否一致
- **[图片]** 嵌入型/浮动型数量、宽高范围、不同尺寸种类及每种张数
- **[文本]** 段落数、字符数、中文字符数

## 实现要点
- 图片尺寸读 `inline_shape.width/height`（EMU，÷360000 得 cm）；浮动图计数扫 `wp:anchor`。
- 表格宽度直接读底层 `w:tblW`（twips，1cm=567）；`Table.width` 高层属性不可靠。
- 页面方向由 `page_width` 与 `page_height` 比较判定；文字可用宽 = 页宽 − 左右边距（与方向无关）。

## 性能提示
- 本 skill 为只读机械统计（单脚本 audit.py 完成全部解析），可在唤起时选择 **lite / 轻量模型** 提速，不影响输出质量；高频体检建议固定用轻量模型。
