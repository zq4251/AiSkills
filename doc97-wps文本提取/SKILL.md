---
name: doc97-wps文本提取
description: 从 Word 97-2003 二进制格式（.doc / .dot / .wps，OLE2 复合文档）中离线提取纯文本。当 editor_sdk 无法读取、WPS/Word COM 被安全策略阻断、或环境缺少 olefile/antiword 等库时使用。触发词：读取 .wps、读取 .doc、提取旧版 Word 文本、wps 文件打开乱码、旧格式 doc 取文。
agent_created: true
---

# doc97 / .wps 旧格式纯文本提取

## 适用场景

- 微信/QQ 转发来的 `.wps`、`.doc`（WPS 另存为 Word 97-2003 格式）需要读正文。
- `editor_sdk`（tencent-local-office-edit）打开失败，或**把 `.wps` 误判成 `sheet`**。
- PowerShell `New-Object -ComObject KWPS.Application` 被安全策略拦截（"COM object instantiation can run arbitrary code"）。
- 环境无 `olefile` / `antiword` / `catdoc` / `libreoffice`。

## 判定文件真实类型（第一步，必做）

扩展名不可信。用 magic bytes + OLE 流名判断：

```bash
python3 - <<'PY'
p = r"<文件绝对路径>"
d = open(p,'rb').read()
print('OLE2' if d[:8]==b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1' else 'not-OLE2')
for n in ['WordDocument','Workbook','Book','1Table','0Table','PowerPoint Document']:
    print(n, d.find(n.encode('utf-16-le')))
PY
```

- 含 `WordDocument` + `0Table`/`1Table` → Word 文档类（`.doc`/`.wps`/`.dot`）
- 含 `Workbook`/`Book` → Excel 类
- 含 `PowerPoint Document` → PPT 类

> `.wps` 由 WPS Writer 另存时通常就是 **Word 97-2003 二进制格式**，不是文本、也不是 docx（zip）。
> 若同时检测到多个流，以 `WordDocument` 优先。

## 提取正文

```bash
python3 <skill_dir>/scripts/doc97txt.py "<输入文件>" "<输出txt路径>"
# 省略输出路径则直接打印到 stdout
```

脚本行为：

- 自实现 OLE2（CFB）解析：FAT / DIFAT / MiniFAT / 目录项，**小流（<4096 字节）自动走 MiniFAT**。
- 读 `WordDocument` 流的 FIB：`flags@0x0A` bit9 决定用 `0Table` 还是 `1Table`；`fcClx@0x01A2` / `lcbClx@0x01A6` 取 CLX。
- 解析 CLX → Pcdt(0x02) → PlcPcd → piece table；按 `fc & 0x40000000` 判断该片是 cp1252 压缩还是 UTF-16LE。
- 控制符归一：`\r`→换行、`\x07`→单元格符、`\x13/\x14/\x15`（域标记）删除、`\x01`→`[IMG]`。
- **只读，不写回源文件**。输出 UTF-8（无 BOM）。

## 坑位清单（实测踩过）

| # | 坑 | 现象 | 处理 |
|---|---|---|---|
| 1 | 扩展名骗人 | `.wps` 实为 Word 二进制 / Excel | 先查流名 |
| 2 | editor_sdk 误判 | `open_file` 返回 "open started (**sheet**)"，pool 里 `type: sheet` | `close_file` 后改用 `open_file` 显式传 `file_type="doc"` |
| 3 | WPS COM 被拦 | PowerShell 报 "COM object instantiation can run arbitrary code" | 不绕过，直接走本脚本 |
| 4 | 无第三方库 | `olefile` / `antiword` / `libreoffice` 均无 | 本脚本零依赖 |
| 5 | 坐标上限 | `docs` 类工具 `text_preview_length` 最大 200，长段被截断 | 用本脚本取全文，不靠预览 |
| 6 | Windows 路径 | `python3` 为 Windows 解释器时 `/tmp/x` 写不出 | 输出文件用工作区绝对路径 |
| 7 | 静默只读 | 微信目录里的文件常带 `r--r--r--` | 不 SaveAs 覆盖，只写新文件 |

## 脚本边界

- 只覆盖 `.doc`/`.wps`（Word 二进制）。`.docx` 请直接当 zip 解 `word/document.xml`，或走 `markitdown-skill`。
- 不还原表格结构（只留 `\x07` 单元格符）与图片内容（只留 `[IMG]` 占位）。需要版式保真请用 `doc_to_image` 渲染成 PNG 后视觉读取。
- 域代码（页码、目录、超链）的显示结果**部分**丢失，因 `\x13/\x14/\x15` 被清除；如需保留域结果请勿删除这三个字符。
