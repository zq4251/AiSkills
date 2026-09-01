---
name: 监理日志打印
description: 监理日志 docx → PDF 保真转换归档（WPS 引擎）→ 双面长边翻转直接打印（WPS COM 直打 docx）。支持单份与月度批量（按路径列表逐份给出）。转换前后页数自动核对，源文件只读零改动。触发词：监理日志打印、打印监理日志、日志转PDF、docx转PDF打印、双面打印日志、批量打印监理日志。
version: 1.0.0
agent_created: true
---

# 监理日志打印 Skill

## 1. 定位

把监理日志从 docx 变成双面纸质档案的完整链路。用户只需给出 docx 路径，本 skill 完成：保真转 PDF（归档/预览）→ 页数核对 → 双面长边翻转直打（WPS COM 打印源 docx）。**打印动作由脚本送打，用户不弹打印对话框。**

第一性原理三件事：
1. **保真转换**：用 WPS COM 原生引擎（kwps.Application），版式零漂移，满足模板零容忍；PDF 作归档预览
2. **双面正确**：本机默认打印机 HP LaserJet MFP M232-M237 PCLm-S 默认 DEVMODE 已是双面长边翻转（Duplex=2），打印前检测确认
3. **批量可复用**：按路径逐份给文件（一次 1 份或一个月 30 份均可），脚本化执行

## 2. 硬规则（强制）

1. **源文件只读**：转换以 ReadOnly=True 打开 docx，绝不改动源文件
2. **页数核对**：每次转换自动比对 WPS 统计页数 vs 生成 PDF 页数，不一致输出 WARN 并要求人工复查，不静默通过
3. **装订方向**：监理日志为纵向、左侧装订 → 一律双面**长边翻转**（DMDUP_VERTICAL=2），绝不使用短边翻转
4. **环境固定**：一律用受管 Python venv 绝对路径执行（Windows 双 Python 隐患，Bash 与 PowerShell 解释器不同，必须用绝对路径）：
   `C:\Users\张谦\.workbuddy\binaries\python\envs\default\Scripts\python.exe`
5. **权限边界**：SetPrinter 修改打印机全局默认需要管理员权限，普通权限会报"拒绝访问"——脚本已内置降级逻辑，无需提权

## 3. 执行流程

### 3.1 docx → PDF

```bash
# 单份
"<venv python>" "C:\Users\张谦\.workbuddy\skills\监理日志打印\scripts\convert_pdf.py" "路径/监理日志.docx" -o "输出目录"
# 多份（按路径逐个给）
"<venv python>" ... convert_pdf.py a.docx b.docx c.docx -o "输出目录"
# 整目录
"<venv python>" ... convert_pdf.py --dir "某月目录" -o "输出目录"
```

输出命名与源文件同名，`.pdf` 后缀。日志显示 `转换前 X 页 / 转换后 Y 页`。

### 3.2 送打印（双面长边翻转，WPS COM 直打 docx）

**注意：打印直接对源 docx 执行，不打印 PDF**（PDF 打印链路实测失效，见坑位表）。打印走打印机默认 DEVMODE，本机默认已是双面长边。

```bash
"<venv python>" "C:\Users\张谦\.workbuddy\skills\监理日志打印\scripts\print_docx.py" "路径/监理日志.docx" ["更多.docx"...]
```

脚本自动：
1. 读取打印机当前 Duplex 值，检测是否为长边翻转
2. WPS COM 只读打开 docx → PrintOut() → 关闭
3. 打印完任务入队并自动完成，无对话框

### 3.3 PDF 用途

convert_pdf.py 输出的 PDF 保留作**预览/归档/月报附档**，不用于打印送打。

## 4. 验收

- [ ] 源 docx 未被修改（只读打开）
- [ ] PDF 页数与 docx 页数一致（脚本已核对）
- [ ] 打印机双面设置显示"双面-长边翻转"
- [ ] 用户确认纸质输出为双面、长边翻页方向正确

## 5. 已知坑位（2026-09-01 实测）

| 坑 | 现象 | 处理 |
|---|---|---|
| WPS COM 名称 | `wps.Application` 无效类字符串 | 必须用 `kwps.Application`（v12.0 已测通） |
| SaveAs PDF | FileFormat=17 在 WPS 下有效 | 已实测 2页=2页 |
| SetPrinter 权限 | 普通权限报错 5 拒绝访问 | 降级提示；本机默认已是双面长边，通常无需修改 |
| **PDF 打印失效** | `ShellExecute "print"` 与 `wps.exe /prometheus /pdf /n /p`、`wpspdf.exe /p` 均**队列无任务**，rc=0 静默失败 | 根因：注册表 KWPS.PDF.9 print verb 指向旧版 wps.exe 路径 `C:\Users\张谦\AppData\Local\Kingsoft\WPS Office\12.1.0.19302\office6`，该路径已不存在（实际安装在 `D:\ruanj\WPS Office\12.8.2.18205\office6`）；WPS 静默打印参数在新版失效。**改用 print_docx.py 直打 docx** |
| **WPS 实际路径** | 注册表路径与 COM 报告不一致 | 用 `app.Path` 获取真实路径（D:\ruanj\WPS Office\12.8.2.18205\office6） |
| WPS 打开 PDF | kwps.Application 打开 pdf 返回 None | 不支持，打印 PDF 用 print_docx.py 方案 |
| 双 Python 环境 | Bash/PowerShell 解释器不同 | 一律用受管 venv 绝对路径 |
| EnumPrinters(level=2) | 返回结构非元组会 KeyError | 直接读 GetDefaultPrinter，不枚举 |
