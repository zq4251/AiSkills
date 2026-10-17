---
name: docx单元格段落级改写
description: 在「格式零改动」前提下改写 Word/WPS 文档（尤其 .doc 老格式）的正文与表格单元格文字。禁止用 editor_sdk 保存（会丢 theme、重编码、抹平段内字体），必须走「WPS COM 原生转 docx → 解包 XML 按字符类重建 run → WPS COM 另存 → COM 版式复核」。触发词：文字级填充、不允许修改格式、保留原格式改写、月报/日报/日志正文改写、整格替换后格式变了。
agent_created: true
---

# 保留原格式的 Word 文字级填充

## 何时用

用户要求**改写内容但格式零改动**（监理月报、日报、日志、公文等），源文件多为 `.doc`（WPS 保存的 Word 97-2003 二进制）。

## 血泪结论：这些做法不要碰

| 做法 | 结果 |
|---|---|
| `doc_set_table_cells` 整格写 `text` | ❌ 单元格内多段落被压成一段（其 `text` **无法**生成段落分隔：真换行被丢、`\r`/`\u2028` 变字面字符、`\v` 被删） |
| `editor_sdk` 的 `save_file` 另存 | ❌ 丢 `word/theme/`、重编码，`.doc` 从 93KB 缩到 21KB；段内「数字 Times New Roman / 中文 宋体」的混排被抹平 |
| `doc_replace_text` 等整段替换 | ❌ 段内多 run 格式被归一为首个 run 的格式（数字字体、加粗前缀全丢） |
| `doc_to_image` 转图校验 | ❌ 本机对任何文件都返回 `file not found`，不可用 |

## 正确流程（已在黄石二中监理月报实测通过）

### 0. 环境
WPS COM 只在**系统 Python 3.12** 下可用（`C:\Users\张谦\AppData\Local\Programs\Python\Python312\python.exe`，已装 pywin32）。受管理的 3.13.12 **没有 pywin32**。

```python
app = win32com.client.Dispatch("Kwps.Application")   # 已实测可用
```

### 1. 原生转基底
```
python scripts/wps_convert.py <原.doc> <_base.docx> docx
```
不做任何改动，只做格式转换 → 这是后续唯一的编辑基底。

### 2. 解包 XML，按字符类重建 run
`scripts/rebuild_runs.py` 是模板，核心规则：
- **只改目标段落**：按「整段文本（去空白归一化）」匹配定位；命中数必须等于目标数，否则终止。
- **段落属性 `pPr` 一律保留**；表格/单元格属性完全不碰。
- **段内格式按原 run 模板重建**：
  - 中文段（`ord(c) >= 128`）→ 用「非加粗 run 中 CJK 最多者」的 `rPr`
  - ASCII 段（`ord(c) < 128`，含数字/半角符号）→ 用「非加粗 run 中首个含 ASCII 者」的 `rPr`（这样才能还原原文档里数字是用 Times New Roman 还是宋体）
  - 加粗前缀（如九章的「1、进度管控：」）→ 用原加粗 run 的 `rPr`，需显式传入
- **段落数必须与原段落数一致**（一段换一段；空段留空段；标签段如「处理情况：」不动）。
- 打包前扫描 XML 头部 `xmlns:前缀="uri"` 并 `ET.register_namespace`，避免前缀变 `ns0`。

### 3. 另存交付
```
python scripts/wps_convert.py <_fixed.docx> <交付.docx> docx
python scripts/wps_convert.py <_fixed.docx> <交付.doc>  doc     # 与原文件同格式
```
`.doc` 体积应与原件同量级（本次 93KB→101KB ✓）。若缩到 1/4，说明中间环节丢了格式。

### 4. 版式复核（必做）
```
python scripts/wps_layout_diff.py <原文件> <新文件>
```
逐项比对并打印差异：页面设置（尺寸/方向/四边距）、节数、表格数、每表行列数、**首选宽度、逐列列宽、边框线型、首行行高**。输出「(以上无输出即一致)」才算通过。
另需 XML 级比对：段落总数、每段 `pPr` 全等、单元格段落数无变化。

## 坑位

- WPS COM 打开时设 `Visible=False`、`DisplayAlerts=0`；用 `try/finally` 保证 `Close(False)`。
- `close_file` 报 `no editor open` 是正常的（进程已退出），忽略即可。
- 涉及 `￥` 金额、`%`、轴号（如 `1-8轴`）的段落，ASCII/中文分流尤其重要，否则数字会串字体。
- 交付前删掉临时 `_base.docx` / `_fixed.docx`，不要留在项目目录。
- `Win32 Dispatch` 时若前一个实例未退出，第二次 `Quit()` 会抛异常——用 `try/except` 吞掉。
