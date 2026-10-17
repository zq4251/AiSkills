---
name: pdf水印剪除
description: 去除 PDF 上的水印——优先走「XObject 剪除」（水印是独立图像对象时，删引用+删绘制语句，主体扫描图字节零改动、画质零损失）；水印已烧进像素时走「图像重绘/覆盖」兜底。含水印诊断（导出可疑对象目视、解析内容流定位绘制语句）与写盘后读回验证。触发词：去水印、去除水印、删水印、PDF水印、扫描件水印、夸克扫描王水印、水印怎么去掉。
version: 1.0.0
agent_created: true
---

# PDF 水印剪除 Skill

## 1. 定位

去除 PDF 水印。**先诊断水印类型，再选路线**——路线选错会白白损失画质。

| 水印类型 | 特征 | 路线 | 画质 |
|---|---|---|---|
| **独立 XObject**（矢量叠加） | `/Resources/XObject` 里有额外的小尺寸图像对象；内容流有 `q ... cm /NAME Do Q` | **剪除**（删引用 + 删绘制语句） | **零损失**（主体图字节不动） |
| **已烧进像素** | 只有主体图一个对象，水印是其像素的一部分 | 图像重绘 / 修补 / 覆盖 | 有损，需谨慎 |

> 「夸克扫描王」「扫描全能王」「Adobe Scan」等扫描 App 导出的 PDF，水印**通常是独立 XObject**，走剪除路线。本 skill 主力就是这条。

## 2. 硬规则（强制）

1. **先备份源文件**；源只读，输出一律另存新文件名
2. **删语句前必须断言**：目标绘制语句命中数 **== 1**；同时断言主体对象绘制语句仍在（防误删正文）
3. **⚠ 核心坑位（必须遵守）**：`page.get_contents()` 返回的是**构造出的 ContentStream 副本**，在其上调 `set_data()` **不会写回**页面真身 —— 文件写盘后内容流逐字未变，而脚本内断言全过，形成**「假成功」**。
   → 必须定位 `page['/Contents']` 的**真身对象**（可能是流，也可能是流的数组），在真身上 `set_data()`。
4. **写盘后必须读回验证**：重新 `PdfReader(输出)`，逐页确认内容流已无 `/NAME`、XObject 表已无 `/NAME`。**不读回就等于没验证。**
5. 用受管 venv 的 python（含 pypdf + PyMuPDF + Pillow）：
   `C:\Users\张谦\.workbuddy\binaries\python\envs\default\Scripts\python.exe`

## 3. 用法

```bash
VP="C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
SK="C:/Users/张谦/.workbuddy/skills/pdf水印剪除/scripts/strip_watermark.py"

# ① 诊断（只读）：列各页 XObject、标出可疑水印对象、导出 PNG 目视、打印内容流
"$VP" "$SK" diag  input.pdf --dump-dir wm_probe

# ② 剪除
"$VP" "$SK" strip input.pdf output.pdf --name /QuarkX2
```

诊断输出判读：
- 「尺寸恒定 + 体积远小于主体图」的对象 → **★ 疑似水印**（脚本会自动打标）
- 内容是品牌 logo / QR 码 / 店名标语 → 确认是水印
- 内容流里找 `q a 0 0 d e f cm /NAME Do Q`，其中 `e f` 就是水印在页面上的**坐标**

## 4. 三重验收（缺一不可）

| 层级 | 方法 | 合格判据 |
|---|---|---|
| **结构** | 重新打开输出，逐页查内容流 + XObject 表 | 水印引用 **0 残留**，主体对象仍在 |
| **字节** | 比对源与输出的主体图 `md5(get_data())` | **完全一致** ⇒ 画质零损失 |
| **像素** | PyMuPDF 渲染正文区（去掉页脚 16%）与页脚区，算最大像素差 | **正文区差 = 0**（正文零改动）；**页脚区差 > 0**（水印确实被移除） |

像素级验证代码：

```python
import fitz, numpy as np
da, db = fitz.open(SRC), fitz.open(DST)
m = fitz.Matrix(2, 2)
for i in range(len(da)):
    r = da[i].rect
    body = fitz.Rect(r.x0, r.y0, r.x1, r.y1 - r.height*0.16)   # 正文区
    foot = fitz.Rect(r.x0, r.y1 - r.height*0.16, r.x1, r.y1)   # 页脚水印区
    for box, tag in [(body, '正文'), (foot, '页脚')]:
        aa = np.frombuffer(da[i].get_pixmap(matrix=m, clip=box).samples, dtype=np.uint8)
        ab = np.frombuffer(db[i].get_pixmap(matrix=m, clip=box).samples, dtype=np.uint8)
        print(i+1, tag, np.abs(aa.astype(int)-ab.astype(int)).max())
# 期望：正文全 0；页脚全 >0（典型 255）
```

**目视验收也别省**：渲染页脚区域放大 3×，出「前 / 后」对照图，肉眼确认水印消失且印章、签字未被殃及。

## 5. 已知坑位

| 坑 | 现象 | 处理 |
|---|---|---|
| **`get_contents().set_data()` 不写回** | 脚本断言全过，写盘后内容流逐字未变（流长度不变） | 见 §2-3：改用 `page['/Contents']` 真身对象；**写盘后必须读回验证** |
| 判定逻辑写反 | 复核脚本报「水印残留=True」 | 变量名与语义对齐：`wm_gone = WM not in content`，别把 `not` 漏掉；**报告异常前先用原始字节复核一遍** |
| `/Contents` 是数组 | 有的 PDF 内容流被拆成多个流 | `real_content_streams()` 已处理流数组 |
| 直接删 XObject 表条目不够 | 只删表引用，内容流仍引 `/NAME` → 渲染器可能报错或忽略 | **两处都要删**：XObject 表 + 内容流绘制语句 |
| 水印已烧进像素 | XObject 只有主体图一个 | 走图像修补路线（本 skill 不含，需专门处理） |
| 覆盖式（redaction）思路 | 用 PyMuPDF `add_redact_annot` 涂白 | 仅适用于**烧进像素**的水印；独立对象用剪除更彻底、不触碰扫描图。**选错路线会白白损失画质** |

## 6. 复用要点

- 水印对象名**不固定**：`/QuarkX2`（夸克）、`/Im1`、`/Fm0`…… 必须**先诊断**，不要凭猜
- 同一 App 导出的多份文件，对象名与坐标往往一致（本例 11 页绘制语句完全相同）→ 可统一批量
- 若水印用 Form XObject 或矢量文字而非图像，思路相同（删绘制语句），但对象类型不同，需相应调整
