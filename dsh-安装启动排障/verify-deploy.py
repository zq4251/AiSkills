#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify-deploy.py -- 机械校验 DSH 两处脚本的「孪生同步 + 编码约定」。

背景（2026-09-14 实测教训）
  * D:\\DSHWorkSpaces\\DSH工具\\ 与 D:\\deepseek-harness\\ 是同一套脚本的两份拷贝，
    改一处必须两处同步，且**逐字节一致**（含头部注释块）。
  * .ps1 必须 UTF-8 **with BOM**（PowerShell 5.1 中文注释 GBK 误读）。
  * .cmd 必须**纯 ASCII**，行尾为 **LF**（与两处目录内全部 .cmd 一致，长期可用）。
  * ⚠ 不要用 git-bash 的 `grep -c $'\\r'` 判断行尾：`$'\\r'` 若未展开成 CR 会变成
    空模式而匹配每一行，得出「全文 CRLF」的**假阳性**。一律用字节计数。

用法
  python verify-deploy.py            # 校验，打印报告
  python verify-deploy.py --fix      # 校验，并把 .cmd 从 CRLF 规范回 LF（仅行尾）

退出码：0 = 全部通过；1 = 存在 FAIL。
"""
import os
import sys

DIR_A = r"D:\DSHWorkSpaces\DSH工具"          # 中文命名侧
DIR_B = r"D:\deepseek-harness"               # 英文命名侧

# 两处目录内文件名的映射（左侧=DIR_A，右侧=DIR_B）
CMD_PAIRS = [
    ("启动DSH.cmd", "start-dsh.cmd"),
    ("升级DSH.cmd", "install-dsh.cmd"),
    ("停止DSH.cmd", "stop-dsh.cmd"),
    ("重启DSH.cmd", "dsh-restart.cmd"),
    ("DSH状态.cmd", "dsh-status.cmd"),
    ("DSH控制台.cmd", "dsh-control.cmd"),
]
PS1_SAME = [
    "start-dsh.ps1", "stop-dsh.ps1", "dsh-repair.ps1", "dsh-restart.ps1",
    "dsh-status.ps1", "dsh-control.ps1", "dsh-guard.ps1",
]
MD_SAME = ["一键启动说明.md"]

results = []


def chk(cond, msg):
    results.append((bool(cond), msg))


def read(p):
    with open(p, "rb") as fh:
        return fh.read()


def kind_of_eol(raw):
    """返回 'LF' / 'CRLF' / 'MIXED' / 'NONE'（以字节计数为准，绝不看 grep）"""
    lf = raw.count(b"\n")
    crlf = raw.count(b"\r\n")
    if lf == 0:
        return "NONE"
    if crlf == 0:
        return "LF"
    if crlf == lf:
        return "CRLF"
    return "MIXED"


def norm_lf(raw):
    return raw.replace(b"\r\n", b"\n")


fix = "--fix" in sys.argv

# ---- 1. 孪生一致性 ----------------------------------------------------------
pairs = [(os.path.join(DIR_A, a), os.path.join(DIR_B, b)) for a, b in CMD_PAIRS]
pairs += [(os.path.join(DIR_A, n), os.path.join(DIR_B, n)) for n in PS1_SAME]
pairs += [(os.path.join(DIR_A, n), os.path.join(DIR_B, n)) for n in MD_SAME]

for pa, pb in pairs:
    na, nb = os.path.basename(pa), os.path.basename(pb)
    if not (os.path.isfile(pa) and os.path.isfile(pb)):
        chk(False, "MISSING  %s / %s" % (na, nb))
        continue
    ra, rb = read(pa), read(pb)
    same = ra == rb
    if same:
        chk(True, "SAME     %s == %s" % (na, nb))
        continue
    # 若仅行尾不同，视为可修复项
    if norm_lf(ra) == norm_lf(rb):
        chk(False, "EOL-ONLY %s != %s (仅行尾差异)" % (na, nb))
    else:
        chk(False, "DIFF     %s != %s (内容不同，须人工比对)" % (na, nb))

# ---- 2. .cmd 编码/行尾约定 ---------------------------------------------------
for a, b in CMD_PAIRS:
    for p in (os.path.join(DIR_A, a), os.path.join(DIR_B, b)):
        if not os.path.isfile(p):
            continue
        raw = read(p)
        name = os.path.basename(p)
        chk(not raw.startswith(b"\xef\xbb\xbf"), "%s: .cmd 无 BOM" % name)
        chk(all(c < 128 for c in raw), "%s: .cmd 纯 ASCII" % name)
        eol = kind_of_eol(raw)
        if eol == "LF":
            chk(True, "%s: .cmd 行尾 LF" % name)
        elif eol == "CRLF" and fix:
            with open(p, "wb") as fh:
                fh.write(norm_lf(raw))
            chk(True, "%s: .cmd CRLF→LF 已规范" % name)
        else:
            chk(False, "%s: .cmd 行尾 %s（应为 LF）%s"
                % (name, eol, "" if not fix else ""))

# ---- 3. .ps1 BOM ------------------------------------------------------------
for n in PS1_SAME:
    for p in (os.path.join(DIR_A, n), os.path.join(DIR_B, n)):
        if not os.path.isfile(p):
            continue
        raw = read(p)
        chk(raw.startswith(b"\xef\xbb\xbf"),
            "%s: .ps1 UTF-8 with BOM" % os.path.basename(p))

# ---- 报告 -------------------------------------------------------------------
fails = 0
for ok, msg in results:
    print(("PASS  " if ok else "FAIL  ") + msg)
    if not ok:
        fails += 1
print("\n共 %d 项，FAIL %d 项 —— %s" % (len(results), fails,
      "全部通过" if fails == 0 else "存在差异，见上"))
print("\n提示：判断行尾一律用字节计数，勿用 grep -c $'\\r'（会假阳性）。")
sys.exit(1 if fails else 0)
