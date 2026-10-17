---
name: 电子横幅生成
description: 生成可编辑的 Word 横幅页与投屏用 HTML 大屏横幅（欢迎语／视察指导／会议主题），支持超宽条形屏（16:3）、16:9 电视投影等多种比例，含中国红烫金配色。输出 docx（可改字改字号）+ HTML（可全屏投屏）+ PNG（可直接发微信）。触发词：电子横幅、横幅、欢迎横幅、LED横幅、大屏欢迎页、视察横幅、做横幅。
version: 1.0.0
agent_created: true
---

# 电子横幅生成

产出三件套：**可编辑 docx**（给用户改字）+ **投屏 HTML**（现场全屏展示）+ **PNG**（微信直发／插入 PPT）。

## 前置

- 受管 Python：`PY="C:/Users/张谦/.workbuddy/binaries/python/envs/default/Scripts/python.exe"`
- 依赖：`python-docx`（已装）、Chrome（用于 HTML→PNG 截图）

## 步骤 0：必须澄清的边界（不可推断）

横幅是对外正式物料，**以下四项必须用户明确给出**，缺一项就停下问，不许猜：

| # | 项 | 说明 |
|---|---|---|
| 1 | 主标题逐字文字 | 如「热烈欢迎公司董事长莅临检查指导工作」——称谓／职务写法必须用户确认 |
| 2 | 副标题／项目名 | 项目全称写法 |
| 3 | 屏幕比例 | 超宽 LED 条形屏（16:3／18寸）／16:9 电视投影／其他 |
| 4 | 是否署名 | 无署名则不出落款；有则取用户逐字文本 |

## 步骤 1：生成可编辑 Word 横幅页

页面尺寸即横幅比例，这是关键——普通 A4 页面装不下横幅版式。

```python
sec.page_width  = Cm(40.64)   # 16:3 超宽；16:9 用 33.87 × 19.05
sec.page_height = Cm(7.62)
for a in ('top_margin','bottom_margin','left_margin','right_margin'):
    setattr(sec, a, Cm(0.55))
```

- 整页深红底纹通过**满幅单格表格 + `w:shd`** 实现（比段落底纹稳）。
- 单元格加 `w:vAlign=center` 实现垂直居中。
- 字形：主标题 `宋体` 加粗 `C9A227` 金；副标题 `F0E0A8` 白金；底纹 `5C0409`。
- 字号参考：16:3 → 主 34pt / 副 20pt；16:9 → 主 28pt / 副 17pt。

**字号必须先按字数反推上限，不能套模版值**（实测事故：16:9 版 12 字以上主标题用 96px 被裁掉首尾字）。
中文字宽 ≈ 1em，换算公式：

```
单行最大可用宽度 = 页面/画布宽 − 左右边距
字号上限(px) = 可用宽(px) ÷ 字符数 ÷ 1.0        # HTML
字号上限(pt) = 可用宽(cm) ÷ 字符数 ÷ 0.03528    # docx
```

实测可用宽：16:3 H5 → 3840px；16:9 H5 → 1920px；16:3 docx → 39.54cm；16:9 docx → 32.77cm。
参考值（21 字主标题）：16:3 → HTML 156px / docx 34pt 恰好；16:9 → HTML 68px / docx 28pt 恰好。
生成前先跑一遍公式，再出图目视确认。

**改稿铁律：字数一变，字号必须重算。** 删字后若沿用旧字号，横幅会明显留白空旷；
加字后沿用旧字号则溢出被裁。字号应按「填满可用宽度」反推，而非固定值。
实操取值建议为上限的 70%~80%（留边距与呼吸感），再目视微调。参考实测：

| 主标题字数 | 16:3 docx | 16:9 docx | 16:3 HTML | 16:9 HTML |
|---|---|---|---|---|
| 21 字 | 34pt | 28pt | 156px | 68px |
| 18 字 | 40pt | 33pt | 190px | 92px |

**副标题同样适用，且必须计入字距。** 副标题常用 `letter-spacing:.22em`（docx 用 `w:spacing`
= 字号 × 0.22 × 20，单位 1/20pt）拉开行气；此时宽度系数 **不是 1.0 而是约 1.22**，
按 1.0 估算会低估溢出风险。公式改为：

```
副标题宽度 ≈ 字符数 × 字号 × 系数(1.22)   # 比主标题更易溢出
```

副标题参考实测（18 字含字距）：16:3 docx 23pt / HTML 72px；16:9 docx 19pt / HTML 44px。
副标题字号宜为主标题的 55%~60%，过小会显得像脚注而非副题。

**坑（必看）**：`cell.text = ''` 会留下一个**空 run**，回读时 `paragraphs[0].runs[0]` 拿到空 run，
看起来像「格式全 None」实际格式是对的。生成后务必清理空 run：

```python
for p in cell.paragraphs:
    for r in list(p.runs):
        if r.text == '':
            r._element.getparent().remove(r._element)
```

**另一个坑**：读回校验时用 `r.font.size.pt` 得到 `34.0`（float），与 `34` 做 `==` 会误判差异，
须用 `abs(a-b) < 0.01` 比较。

## 步骤 2：生成投屏 HTML

以设计基准尺寸写死页面（如 3840×720），外层套 `scaler`，用 JS 按 `min(vw/DW, vh/DH)` 等比缩放——
**这样同一份 HTML 能自适应超宽 LED、电视、投影**，比写死媒体查询稳。

**字体栈铁律**：本机 `NotoSerifSC-VF.ttf` 是**可变字体**，Chrome 不加载 → 静默降级为无衬线。
字体栈必须**把 `"SimSun","宋体"` 放首位**：

```css
font-family:"SimSun","宋体","Noto Serif SC","Source Han Serif SC",serif;
```

本机确认可用中文字体：`simsun.ttc` / `simhei.ttf` / `msyh.ttc` / `NotoSerifSC-VF.ttf` / `SimsunExtG.ttf`。
**无**方正小标宋、思源宋体静态实例。若需「方正小标宋简体」档次，须先装字体再改栈首。

配色配方（可直接复用）：

```css
background: radial-gradient(ellipse 70% 130% at 50% 50%,
            #d81a24 0%, #b0111a 38%, #87080f 68%, #5c0409 100%);
/* 主标题烫金渐变 */
background:linear-gradient(180deg,#fffaf0 0%,#f7e6ae 30%,#e2c25c 55%,#c9a227 72%,#f6e9bb 100%);
-webkit-background-clip:text; -webkit-text-fill-color:transparent;
```

## 步骤 3：HTML → PNG（Chrome headless）

本机 Python **无 playwright**、无 ms-playwright 内核缓存，用 Chrome headless：

```bash
CHROME="C:/Program Files/Google/Chrome/Application/chrome.exe"
"$CHROME" --headless=new --disable-gpu --hide-scrollbars \
  --force-device-scale-factor=1 --window-size=3840,720 \
  --screenshot="<out.png>" "file:///<abs.html>"
```

- `--window-size` **必须等于页面 CSS 尺寸**，否则截图被缩放。
- 伴 `AppCommand` 报错属正常，有 `bytes written to file` 即成功。
- Edge（`C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe`）可作备选内核。

## 步骤 4：终审复核（交付前必做）

| 检查项 | 判据 |
|---|---|
| 横幅文字 vs 用户口径 | 逐字一致，零改动 |
| 页面尺寸 | 实测 cm 与设定值差 < 0.01 |
| 字号 | 主/副标题 pt 值正确（用容差比较） |
| 无空 run | 空 run 计数 = 0 |
| 折行 | 主标题必须**单行**（`white-space:nowrap`）；导出 PNG 后目视确认 |
| 署名 | 按用户要求，无则文档内不得出现署名 |

**必做目视检查**：PNG 导出后 `Read` 打开图片确认，不能只看代码。
实测事故记录：16:9 版主标题曾在「指导／工作」间断行；超宽版初版字号偏小、上下留白过多，
须两次放大（118→132→156px）才填满条形高度。

## 已知限制

- **无法用 office 引擎渲染预览**：本机 LibreOffice 未装；WPS 的 COM（`KWPS.Application`）被
  WorkBuddy 安全策略拦截（COM 实例化黑名单），`reg.exe` 亦在黑名单。
  因此 docx 版式校验只能靠**实读参数 + 等价 HTML 还原**，不能出 office 真实渲染图。
- docx 底色是纯色 `w:shd`，**做不出 HTML 版的径向渐变**。若要 docx 也有渐变质感，
  需改用背景图片（本流程未采用，避免用户改字时图片错位）。
