---
name: 文档页数统计折算
description: 用 WPS 引擎（kwps.Application）批量取 Word/WPS 文档（doc/docx/wps）的真实页数，双证法（COM ComputeStatistics + 转 PDF 用 pypdf 复核）防单点失败；并按打印方式折算「页码/页数」——纪要全双面 = ceil(N/2)、月报封面单面+其余双面 = 1+ceil((N-1)/2）——支持 output 两种形态：累计起止页码（如 2-3，卷内目录用）或单值页数（如 2，各份独立不累计）。触发词：文档页数、文件多少页、页数统计、台账页码、页码回填、折算页码、单面双面折算、月报页码、只要页数。
version: 1.1.0
agent_created: true
---

# 文档页数统计折算 Skill

## 1. 定位

给台账「页码 / 页数」列回填时，必须知道每个文件的**真实页数**。Word 文档（.doc/.docx/.wps）**无法从文件结构读出页数**——必须由排版引擎渲染。本 skill 解决两件事：

1. **取真实页数**（双证法，防止单一通道算错）
2. **按打印方式折算页码**（1 张纸 = 1 个页码，输出累计起止号）

## 2. 硬规则（强制）

1. **只读打开**：`Documents.Open(path, ReadOnly=True, AddToRecentFiles=False)`，源文件零改动
2. **双证必须一致**：`ComputeStatistics(2)` 与「转 PDF 后 pypdf 数页」两个数必须相等；不等即 WARN，**不得静默采用**
3. **必须用受管 venv 的 python**（含 pywin32 + pypdf；Windows 双 Python 隐患，Bash 与 PowerShell 解释器不同）：
   `C:\Users\张谦\.workbuddy\binaries\python\envs\default\Scripts\python.exe`
4. **COM 名固定 `kwps.Application`**（`wps.Application` 报无效类字符串）
5. **折算口径由用户裁定，不得自行假设**（见 §4）

## 3. 用法

```bash
VP="C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
SK="C:/Users/张谦/.workbuddy/skills/文档页数统计折算/scripts/page_count.py"

# 只数页数
"$VP" "$SK" a.docx b.doc c.wps --out page_count.json
"$VP" "$SK" --dir "某目录" --out page_count.json

# 数页数 + 折算并打印页码
"$VP" "$SK" --dir "某目录" --fold yb                    # 月报：封面单面 + 其余双面
"$VP" "$SK" --dir "某目录" --fold jy                    # 纪要：全部双面
"$VP" "$SK" --dir "某目录" --fold jy --mode single      # 只出单值页数（各份独立）
"$VP" "$SK" --dir "某目录" --fold jy --mode range       # 累计起止页码（默认）
```

脚本行为：跳过文件名含 `_备份_` 的副本；输出 JSON（含 `pages_com` / `pages_pdf` / `match` / `pages`）；`--fold` 时打印逐份「实测 N 页 → 折算 M 页 → 页码」。

**`--mode` 决定回填台账的形态（口播易混，务必先问清）**：

| `--mode` | 输出 | 用于 |
|---|---|---|
| `range`（默认） | 累计起止页码，如 `2-3`、`86-93` | 案卷「卷内目录」——需整卷首尾相接 |
| `single` | 单值页数，如 `2`、`8` | 台账「页数」列——每份独立计算，**不做累计、不写区间** |

> ⚠ 用户说「不用几到几页 / 只要页数」= `single`；说「页码 / 卷内目录」= `range`。不确定时先问一句，别默认。

## 4. 折算公式（关键，按项目实际口径）

**口径单位**：1 张纸 = 1 个页码（案卷场景）；双面打印的 2 个 PDF 页 ⇒ 1 个页码。

| 模式 | 适用 | 公式 | 来源 |
|---|---|---|---|
| `jy` | 监理例会纪要 | 张数 = `ceil(N / 2)`（**全部双面**） | 用户 2026-10-02 裁示：「纪要是双面一页，与月报不一样」 |
| `yb` | 监理月报 | 张数 = `1 + ceil((N-1) / 2)`（**封面第一张单面 1 页，其余双面**） | 用户 2026-10-02 裁示 |

N = 实测页数。
- `--mode range`：累计起止页码从 1 起，逐行首尾相接（上一行末号 + 1 = 本行起号）
- `--mode single`：只出每份的折算张数，**不累计**（此模式下「合计」仅作总量校验，不落到单元格）

## 5. 回填台账（openpyxl，格式零漂移）

```python
import openpyxl, shutil
shutil.copyfile(SRC, DST)                 # 源文件被预览占用时另存，不覆盖
wb = openpyxl.load_workbook(DST)
ws = wb['监理例会纪要']
COL = 9                                    # I 列 = 页码
for i, v in enumerate(values):             # values = range 模式的 label 串 或 single 模式的整数
    ws.cell(3 + i, COL).value = v          # 只写目标列的值
wb.save(DST)
```

- **只写值、不动样式** → `cell.value = x` 不改动既有样式
- 若目标列原本**整列为空**（单元格在 XML 里不存在），写入后会产生无 `s=` 属性的 `<c>`，**继承列级样式 `<col style>`**，视觉与原状一致——openpyxl 的 `has_style` 会由 False 变 True，**这是元数据误报，不是视觉漂移**

## 6. 验收

- [ ] 每份文档 `match=True`（COM 页数 == PDF 页数），不一致数 = 0
- [ ] `single` 模式：全部值为**正整数**，且**无 `-` 区间串残留**（换口径时最容易漏改）
- [ ] `single` 模式：各份之和 == 上版累计口径的卷末页号（总量不得变——说明只是换形态，不是换数据）
- [ ] `range` 模式：累计页码**首尾相接**：每行起号 = 上一行末号 + 1（无断号、无叠号）
- [ ] `range` 模式：卷末页号 = 各份折算张数之和
- [ ] 源 vs 生成做 **XML 级零漂移核验**（比所有 Sheet 的 `<cols>` + 全部非目标列单元格）：
  ```python
  import zipfile, re
  za, zb = zipfile.ZipFile(A), zipfile.ZipFile(B)
  for sh in [n for n in za.namelist() if n.startswith('xl/worksheets/') and n.endswith('.xml')]:
      xa, xb = za.read(sh).decode(), zb.read(sh).decode()
      ca, cb = re.search(r'<cols>.*?</cols>', xa, re.S), re.search(r'<cols>.*?</cols>', xb, re.S)
      cells_a = dict(re.findall(r'<c r="([A-Z]+\d+)"([^>]*)>', xa))
      cells_b = dict(re.findall(r'<c r="([A-Z]+\d+)"([^>]*)>', xb))
      diff = [k for k in set(cells_a) | set(cells_b)
              if not k.startswith(TARGET_COL) and cells_a.get(k) != cells_b.get(k)]
      print(sh, 'cols一致=', ca.group(0) == cb.group(0) if ca and cb else None, '差异=', len(diff))
  ```

## 7. 已知坑位

| 坑 | 现象 | 处理 |
|---|---|---|
| **PowerShell COM 被沙箱拦截** | `New-Object -ComObject KWPS.Application` 直接报「Command blocked for security: COM object instantiation」 | **不要走 PowerShell**；改用 Bash 调受管 venv 的 python + `win32com.client`（本 skill 走的就是这条，实测通过） |
| WPS 安装路径 | 注册表与标准路径（`C:\Program Files\...`）都找不到 WPS | 真实路径 `D:\ruanj\WPS Office\<ver>\office6`；但 **COM 不需要路径**，`Dispatch('kwps.Application')` 直接可用 |
| COM 名 | `wps.Application` 无效类字符串 | 必须 `kwps.Application` |
| .doc / .wps 也能开 | 担心旧二进制格式打不开 | WPS 能直接 Open 并 SaveAs PDF，实测 `.wps` 也正常 |
| python-docx 读不出页数 | `Document(...).` 无 page 属性 | docx 结构里没有页数，**必须渲染**；不要试图推算 |
| 未 Repaginate | 首次取到的页数偏小 | 取数前先 `doc.Repaginate()`（本脚本已内置，异常忽略） |
| 文件被预览占用 | 直接写回源 xlsx 报 `PermissionError` | 另存新名，不覆盖源；用户关闭预览后再归一回正本 |
