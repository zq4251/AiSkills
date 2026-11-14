#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
app_usage_scan.py -- 「长期未使用软件 / 卸载残留」推荐清单

为什么不用 LASTACCESSDATE 判软件常用度（2026-10-29 本机实测证伪）：
    火绒全盘扫描会把每个文件都"访问"一遍 → 按目录取 max(access) 后，
    31 个已安装程序全部显示"最后访问 = 今天"，闲置 0–7 天，完全失真。

改用两个权威信号：
    1. **UserAssist**（HKCU\\...\\Explorer\\UserAssist\\{CEBFF5CD-...}\\Count）
       —— 记录每个 exe 的真实启动次数与最后启动时间，名字为 ROT13 编码。
       Prefetch 若可读（.pf 修改时间）同样可用，但本机已被关闭。
    2. **WizTree CSV** —— 只负责算目录体积与文件数。

输出四张清单：
    A 装完从未启动（UserAssist 无记录）—— 最强卸载候选
    B 超过 --idle 天未启动
    C 仍在用（仅统计，不推荐动）
    E 卸载残留（大目录但无对应已安装程序）

用法：
    python app_usage_scan.py <wiztree.csv> [--idle 180] [--min-mb 200] [--out 报告.md]
"""
import argparse
import codecs
import collections
import csv
import datetime
import os
import sys

try:
    import winreg
except ImportError:
    winreg = None

SEP = chr(92)
csv.field_size_limit(10 ** 9)

GUID_EXE = "{CEBFF5CD-ACE2-4F4F-9178-9926F41749EA}"
GUID_LNK = "{F4E57C4B-2036-45F0-A9AB-443BCFE33D9F}"

NOGO_SUBSTR = [
    SEP + "windows" + SEP, SEP + "winsxs", SEP + "system32", SEP + "syswow64",
    SEP + "driverstore", SEP + "microsoft.net", SEP + "assembly",
    SEP + "windows defender", SEP + "common files" + SEP, SEP + "$recycle.bin",
    SEP + "system volume information", SEP + "recovery" + SEP,
]
RUNTIME_HINT = ("visual c++", "vcredist", ".net", "runtime", "redistributable",
                "directx", "driver", "驱动", "framework", "sdk", "update for",
                "hotfix", "service pack", "chipset", "helper")

# 安装/卸载/更新类 exe 的运行记录**不能**作为"软件在用"的证据
# （2026-10-29 实测：夸克/Git/PotPlayer 的"最后启动"全来自 unins000.exe，导致误判）
EXCLUDE_EXE_SUBSTR = ("unins", "uninstall", "unwise", "setup", "install", "update",
                      "updater", "upgrade", "patch", "helper", "crashpad",
                      "crashreport", "eula", "vc_redist", "dxsetup", "dxwebsetup",
                      "7zsd", "repair", "restore", "migrate", "regsvr")


def is_evidence_exe(basename):
    b = basename.lower()
    if not b.endswith(".exe"):
        return False
    return not any(x in b for x in EXCLUDE_EXE_SUBSTR)


def parse_dt(s):
    s = (s or "").strip()
    if not s:
        return None
    for fmt in ("%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M"):
        try:
            return datetime.datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def gb(n):
    return n / 1024 ** 3


def ft_to_dt(ft):
    if not ft:
        return None
    try:
        dt = datetime.datetime(1601, 1, 1) + datetime.timedelta(microseconds=ft // 10)
        return dt if 1980 < dt.year < 2100 else None
    except (ValueError, OverflowError):
        return None


CONTAINER_BLACKLIST = {
    "microsoft", "google", "tencent", "nvidia corporation", "common files",
    "windowsapps", "windows", "hp", "oem", "huorong", "intel", "realtek",
    "adobe", "apple", "battle.net", "kingsoft", "wps office", "obsidian",
    "program files", "modifiablewindowsapps", "uninstall information",
    "dotnet", "windows nt", "internet explorer", "reference assemblies",
}


def norm_key(raw):
    """把 UserAssist 的键归一成小写基名。
    关键：必须允许**无扩展名**的键（如 `Chrome`、`Firefox`），
    否则浏览器类程序会被误判为"从未启动"——2026-10-29 实测踩过。"""
    s = codecs.decode(raw, "rot13")
    s = s.replace("/", SEP)
    base = s.split(SEP)[-1].strip().lower()
    return base, s


def read_userassist():
    """返回三份数据：
       by_name  : {基名(含扩展名): (last_run, run, 原始)}
       by_stem  : {去扩展名基名: 同上}
       paths    : [(绝对路径小写, last_run)]  —— **匹配主力**

    为什么以路径匹配为主（2026-10-29 实测教训）：
      按 exe 基名匹配会污染——`C:\\Program Files\\Git\\usr\\bin\\` 下数百个通用工具
      （curl/ssh/perl/vim…）的 exe 名与 UserAssist 里无关记录撞名，
      导致把 Git 的\"最后启动\"算成别的程序的日期。UserAssist 存的是完整路径，用它最稳。
    """
    by_name, by_stem, paths = {}, {}, []
    if winreg is None:
        return by_name, by_stem, paths
    for guid in (GUID_EXE, GUID_LNK):
        path = (r"Software\Microsoft\Windows\CurrentVersion\Explorer\UserAssist"
                + SEP + guid + SEP + "Count")
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
                n = winreg.QueryInfoKey(k)[1]
                for i in range(n):
                    try:
                        name, data, _t = winreg.EnumValue(k, i)
                    except OSError:
                        continue
                    if not isinstance(data, bytes) or len(data) < 68:
                        continue
                    run = int.from_bytes(data[4:8], "little")
                    dt = ft_to_dt(int.from_bytes(data[60:68], "little"))
                    if not dt:
                        continue
                    base, full = norm_key(name)
                    if not base:
                        continue
                    rec = (dt, run, full)
                    prev = by_name.get(base)
                    if prev is None or dt > prev[0]:
                        by_name[base] = rec
                    stem = base[:-4] if base.endswith(".exe") or base.endswith(".lnk") else base
                    prev2 = by_stem.get(stem)
                    if prev2 is None or dt > prev2[0]:
                        by_stem[stem] = rec
                    if ":" + SEP in full:
                        paths.append((full.lower().rstrip(SEP), dt))
        except OSError:
            continue
    return by_name, by_stem, paths


def ua_lookup(by_name, by_stem, exe_basename):
    """在 UserAssist 里查某个 exe 的最后启动时间。"""
    e = exe_basename.strip().lower()
    if e in by_name:
        return by_name[e]
    stem = e[:-4] if e.endswith(".exe") else e
    if stem in by_stem:
        return by_stem[stem]
    return None


def norm_alnum(s):
    return "".join(ch for ch in s.lower() if ch.isalnum())


def load_csv(path):
    rows = []
    with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
        r = csv.reader(f)
        next(r, None)
        next(r, None)
        for line in r:
            if len(line) < 9:
                continue
            try:
                size = int(line[1])
            except (ValueError, IndexError):
                continue
            rows.append((line[0].rstrip(SEP), size, parse_dt(line[3]),
                         parse_dt(line[7]), parse_dt(line[8])))
    return rows


def split_files_dirs(rows):
    dirs, files = set(), []
    for i in range(len(rows) - 1):
        if rows[i + 1][0].startswith(rows[i][0] + SEP):
            dirs.add(rows[i][0])
        else:
            files.append(rows[i])
    if rows:
        files.append(rows[-1])
    return dirs, [f for f in files if f[0] not in dirs]


def infer_dir(*cands):
    """从 DisplayIcon / UninstallString 推断安装目录。"""
    for c in cands:
        if not c:
            continue
        s = str(c).strip().strip('"')
        if s.lower().endswith(".exe") or s.lower().endswith(".ico"):
            d = s.rsplit(SEP, 1)[0]
            if d[1:2] == ":":
                return d
        elif s[1:2] == ":":
            return s
    return ""


def read_installed():
    progs = []
    if winreg is None:
        return progs
    seen = set()
    targets = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
    ]
    for hive, sub in targets:
        try:
            with winreg.OpenKey(hive, sub) as root:
                n = winreg.QueryInfoKey(root)[0]
                for i in range(n):
                    try:
                        with winreg.OpenKey(root, winreg.EnumKey(root, i)) as k:
                            def q(v):
                                try:
                                    return winreg.QueryValueEx(k, v)[0]
                                except OSError:
                                    return None
                            dn = q("DisplayName")
                            if not dn or dn in seen:
                                continue
                            if q("SystemComponent") == 1 or q("ParentKeyName"):
                                continue
                            seen.add(dn)
                            loc = (q("InstallLocation") or "").strip().rstrip(SEP)
                            if not loc or loc[1:2] != ":":
                                loc = infer_dir(q("DisplayIcon"), q("UninstallString"))
                            progs.append({
                                "name": dn,
                                "version": q("DisplayVersion") or "",
                                "publisher": q("Publisher") or "",
                                "location": loc,
                                "est_kb": q("EstimatedSize") or 0,
                                "install_date": str(q("InstallDate") or ""),
                            })
                    except OSError:
                        continue
        except OSError:
            continue
    return progs


def read_startup():
    """收集开机自启项（Run 键 + 启动文件夹），用于纠正 A 清单的假阳性。
    经 Run 键/服务/启动文件夹启动的程序不产生 UserAssist 记录。"""
    entries = []
    if winreg is not None:
        targets = [
            (winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Run"),
            (winreg.HKEY_LOCAL_MACHINE, r"Software\Microsoft\Windows\CurrentVersion\Run"),
            (winreg.HKEY_LOCAL_MACHINE, r"Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Run"),
        ]
        for hive, sub in targets:
            try:
                with winreg.OpenKey(hive, sub) as k:
                    n = winreg.QueryInfoKey(k)[1]
                    for i in range(n):
                        try:
                            _nm, val, _t = winreg.EnumValue(k, i)
                        except OSError:
                            continue
                        if isinstance(val, str):
                            entries.append(val.lower())
            except OSError:
                continue
    for folder in (os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Windows",
                                "Start Menu", "Programs", "Startup"),
                   os.path.join(os.environ.get("PROGRAMDATA", ""), "Microsoft", "Windows",
                                "Start Menu", "Programs", "Startup")):
        try:
            for f in os.listdir(folder):
                entries.append(f.lower())
        except OSError:
            continue
    return entries


def is_autostart(loc, startup_entries, root_exes):
    """该程序是否出现在开机自启项里。"""
    low = loc.lower()
    for e in startup_entries:
        if low and low in e:
            return True
        for exe in root_exes:
            if exe in e:
                return True
    return False


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("csv")
    ap.add_argument("--idle", type=int, default=180)
    ap.add_argument("--min-mb", type=int, default=200)
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    rows = load_csv(args.csv)
    dirs, files = split_files_dirs(rows)
    ref = max((f[2] for f in files if f[2]), default=datetime.datetime.now())
    by_name, by_stem, ua_paths = read_userassist()
    progs = read_installed()
    startup_entries = read_startup()

    ua_dates = [v[0] for v in by_name.values()]
    ua_earliest = min(ua_dates) if ua_dates else None
    ua_span = (ref - ua_earliest).days if ua_earliest else 0

    # 开始菜单快捷方式启动记录（用于快捷方式名与程序名互相包含的匹配）
    lnk_items = [(norm_alnum(k[:-4]), v[0]) for k, v in by_name.items() if k.endswith(".lnk")]

    print("WizTree: %d 行（目录 %d / 文件 %d），基准时刻 %s"
          % (len(rows), len(dirs), len(files), ref.strftime("%Y-%m-%d %H:%M")))
    print("UserAssist: %d 条记录，最早 %s（观测窗口 %d 天）"
          % (len(by_name), ua_earliest.strftime("%Y-%m-%d") if ua_earliest else "?", ua_span))
    print("注册表程序: %d 条（含路径推断）" % len(progs))
    if ua_span < args.idle:
        print("!! 警告：观测窗口 %d 天 < 闲置阈值 %d 天 → 「长期未用」只能给下界，无法确证"
              % (ua_span, args.idle))
    print()

    # 目录内文件索引（前缀 -> 文件列表）
    exe_by_dir = collections.defaultdict(list)
    for p, s, m, a, c in files:
        if p.lower().endswith(".exe"):
            d = p.rsplit(SEP, 1)[0].lower()
            exe_by_dir[d].append((p, s))

    recs = []
    for pr in progs:
        loc = pr["location"]
        if not loc or loc[1:2] != ":" or loc[0].upper() != "C":
            continue
        low = loc.lower()
        if any(x in low for x in NOGO_SUBSTR):
            continue
        pre = low + SEP
        tot = 0
        n = 0
        exes = []
        root_exes = []
        for p, s, m, a, c in files:
            lp = p.lower()
            if lp.startswith(pre):
                tot += s
                n += 1
                if lp.endswith(".exe"):
                    bn = p.rsplit(SEP, 1)[1].lower()
                    exes.append(bn)
                    if p[len(pre):].count(SEP) <= 1:   # 根目录或一级子目录
                        root_exes.append(bn)
        if n == 0:
            continue

        # 主匹配：UserAssist 路径落在安装目录内，且不是安装/卸载/更新类程序
        best = None
        best_exe = ""
        for ua_p, ua_dt in ua_paths:
            if not ua_p.startswith(pre):
                continue
            if not is_evidence_exe(ua_p.rsplit(SEP, 1)[-1]):
                continue
            if best is None or ua_dt > best:
                best = ua_dt
                best_exe = ua_p.rsplit(SEP, 1)[-1]
        # 兜底 1：根目录/一级子目录 exe 按名匹配（同样排除安装卸载类）
        if best is None:
            for e in set(root_exes):
                if not is_evidence_exe(e):
                    continue
                hit = ua_lookup(by_name, by_stem, e)
                if hit and (best is None or hit[0] > best):
                    best = hit[0]
                    best_exe = e
        # 兜底 2：开始菜单快捷方式（快捷方式名与程序名互相包含）
        if best is None:
            pn = norm_alnum(pr["name"])
            if len(pn) >= 3:
                for stem_n, dt in lnk_items:
                    if not stem_n:
                        continue
                    if pn in stem_n or (len(stem_n) >= 3 and stem_n in pn):
                        if best is None or dt > best:
                            best = dt
                            best_exe = "快捷方式:" + stem_n
        # 兜底 3：程序名本身（UWP 包名形如 publisher.App）
        if best is None:
            hit = ua_lookup(by_name, by_stem, pr["name"].strip().lower() + ".exe")
            if hit:
                best = hit[0]
                best_exe = pr["name"]

        idle = (ref - best).days if best else None
        auto = is_autostart(loc, startup_entries, [e for e in set(root_exes)])
        name_low = (pr["name"] + " " + pr["publisher"]).lower()
        recs.append({
            "name": pr["name"], "ver": pr["version"], "pub": pr["publisher"],
            "loc": loc, "size": tot, "files": n,
            "last_run": best, "idle": idle, "exe": best_exe,
            "runtime": any(h in name_low for h in RUNTIME_HINT),
            "autostart": auto,
            "inst": pr["install_date"],
        })

    A = [r for r in recs if r["last_run"] is None and not r["runtime"]
         and not r["autostart"] and r["size"] >= args.min_mb * 1024 ** 2]
    A0 = [r for r in recs if r["last_run"] is None and not r["runtime"]
          and r["autostart"] and r["size"] >= args.min_mb * 1024 ** 2]
    A.sort(key=lambda x: -x["size"])
    A0.sort(key=lambda x: -x["size"])
    B = [r for r in recs if r["last_run"] is not None and r["idle"] >= args.idle
         and not r["runtime"] and r["size"] >= args.min_mb * 1024 ** 2]
    C = [r for r in recs if r["last_run"] is not None and r["idle"] < args.idle]
    A.sort(key=lambda x: -x["size"])
    B.sort(key=lambda x: (-x["size"], -x["idle"]))
    C.sort(key=lambda x: -x["size"])

    # E：大目录但无已安装程序对应（卸载残留候选）
    known = set()
    for r in recs:
        known.add(r["loc"].lower())
    for pr in progs:
        if pr["location"]:
            known.add(pr["location"].lower().rstrip(SEP))
    scan_roots = [
        "C:" + SEP + "Program Files", "C:" + SEP + "Program Files (x86)",
        "C:" + SEP + "Users" + SEP + os.environ.get("USERNAME", "") + SEP + "AppData" + SEP + "Local" + SEP + "Programs",
    ]
    E = []
    prog_norms = [norm_alnum(pr["name"]) for pr in progs if pr["name"]]
    for p, s, m, a, c in rows:
        if p not in dirs:
            continue
        parent = p.lower().rsplit(SEP, 1)[0]
        if parent not in [r.lower() for r in scan_roots]:
            continue
        if s < args.min_mb * 1024 ** 2:
            continue
        leaf = p.rsplit(SEP, 1)[-1]
        # 排除厂商容器目录（WindowsApps / Microsoft / Tencent / Common Files ...）
        if leaf.lower() in CONTAINER_BLACKLIST:
            continue
        if p.lower() in known:
            continue
        # 模糊排除：目录名与某个已安装程序名互相包含 → 不是残留
        leaf_n = norm_alnum(leaf)
        if leaf_n and any(leaf_n in pn or pn in leaf_n for pn in prog_norms if len(pn) >= 4):
            continue
        E.append((p, s, m))
    E.sort(key=lambda x: -x[1])

    L = []

    def w(s=""):
        L.append(s)

    w("# 长期未使用软件 / 卸载残留 推荐清单")
    w()
    w("- 数据源：`%s`（体积与文件数）+ 注册表 UserAssist（真实启动记录）" % args.csv)
    w("- 基准时刻：%s" % ref.strftime("%Y-%m-%d %H:%M"))
    w("- 判定：`%.0f MB` 以上 且 非运行库/驱动类；闲置阈值 `%d 天`" % (args.min_mb, args.idle))
    w()
    w("## 为什么不用 LASTACCESSDATE（实测证伪）")
    w()
    w("按安装目录取 `max(LASTACCESSDATE)` 后，本机 **31 个已安装程序全部显示\"最后访问=今天\"**，"
      "闲置 0–7 天。根因是火绒全盘扫描会遍历所有文件并刷新访问时间。")
    w("→ 该字段只能用于\"文件是否被任何进程碰过\"，**不能用于判断软件是否常用**。")
    w()
    w("改用的权威信号：`HKCU\\...\\Explorer\\UserAssist\\{CEBFF5CD-...}\\Count`，"
      "记录每个 exe 的真实启动次数与最后启动时间（键名 ROT13 编码）。"
      "本机 Prefetch 已被关闭，故未采用。")
    w()
    w("**观测窗口限制**：UserAssist 有效记录最早为 %s，距今仅 **%d 天**。"
      % (ua_earliest.strftime("%Y-%m-%d") if ua_earliest else "?", ua_span))
    if ua_span < args.idle:
        w("窗口短于 %d 天阈值 → 「%d 天未用」无法确证，B 清单需按窗口内下界理解。"
          % (args.idle, args.idle))
    w()
    w("## A. 无启动记录且非开机自启（最强卸载候选）")
    w()
    w("判定口径：UserAssist 无该程序记录，**且** 未出现在 Run 键/启动文件夹中。")
    w()
    w("> 仍存边界：以**服务**或**计划任务**方式常驻的程序（输入法、OEM 控制台服务）"
      "本脚本未做交叉校验，可能被误列。卸载前用 `Get-Service` / `schtasks` 复核。")
    w()
    if not A:
        w("（无）")
    else:
        w("| 程序 | 版本 | 发布者 | 占用 | 文件数 | 安装路径 |")
        w("|---|---|---|---|---|---|")
        for r in A:
            w("| %s | %s | %s | %.2f GB | %d | `%s` |"
              % (r["name"][:34], r["ver"][:12], r["pub"][:16], gb(r["size"]), r["files"], r["loc"]))
        w()
        w("**小计：%d 个，%.2f GB**" % (len(A), gb(sum(r["size"] for r in A))))
    w()

    w("## A0. 无启动记录但**在开机自启里**（不可按「未用」处理）")
    w()
    w("这些程序经 Run 键或启动文件夹自动运行，UserAssist 不记录，故不能判定为未使用。")
    w()
    if not A0:
        w("（无）")
    else:
        w("| 程序 | 发布者 | 占用 | 安装路径 |")
        w("|---|---|---|---|")
        for r in A0:
            w("| %s | %s | %.2f GB | `%s` |"
              % (r["name"][:34], r["pub"][:16], gb(r["size"]), r["loc"]))
        w()
        w("**小计：%d 个，%.2f GB**（仅登记，不建议按闲置处理）" % (len(A0), gb(sum(r["size"] for r in A0))))
    w()

    w("## B. 超过 %d 天未启动" % args.idle)
    w()
    if not B:
        w("（无）")
    else:
        w("| 程序 | 发布者 | 占用 | 最后启动 | 闲置 | 判定依据 |")
        w("|---|---|---|---|---|---|")
        for r in B:
            w("| %s | %s | %.2f GB | %s | **%d 天** | `%s` |"
              % (r["name"][:34], r["pub"][:16], gb(r["size"]),
                 r["last_run"].strftime("%Y-%m-%d"), r["idle"], (r["exe"] or "-")[:34]))
        w()
        w("**小计：%d 个，%.2f GB**" % (len(B), gb(sum(r["size"] for r in B))))
    w()

    w("## C. 仍在使用（不推荐动，仅备查 TOP 15）")
    w()
    w("| 程序 | 占用 | 最后启动 | 闲置 | 判定依据 |")
    w("|---|---|---|---|---|")
    for r in C[:15]:
        w("| %s | %.2f GB | %s | %d 天 | `%s` |"
          % (r["name"][:34], gb(r["size"]), r["last_run"].strftime("%Y-%m-%d"),
             r["idle"], (r["exe"] or "-")[:34]))
    w()

    w("## E. 卸载残留候选（≥%d MB 大目录，但注册表无对应已安装程序）" % args.min_mb)
    w()
    if not E:
        w("（无）")
    else:
        w("| 大小 | 最后修改 | 路径 |")
        w("|---|---|---|")
        for p, s, m in E[:25]:
            w("| %.2f GB | %s | `%s` |" % (gb(s), m.strftime("%Y-%m-%d") if m else "?", p))
        w()
        w("**小计：%d 个目录，%.2f GB**" % (len(E), gb(sum(x[1] for x in E))))
        w()
        w("> 注意：绿色软件、便携版、部分游戏启动器不会写注册表，可能被误判为残留。逐项核实后再删。")
    w()

    w("## 汇总")
    w()
    w("| 清单 | 项数 | 可释放 |")
    w("|---|---|---|")
    w("| A 从未启动（非自启） | %d | %.2f GB |" % (len(A), gb(sum(r["size"] for r in A))))
    w("| A0 自启类（不建议动） | %d | %.2f GB |" % (len(A0), gb(sum(r["size"] for r in A0))))
    w("| B 长期未用 | %d | %.2f GB |" % (len(B), gb(sum(r["size"] for r in B))))
    w("| E 卸载残留 | %d | %.2f GB |" % (len(E), gb(sum(x[1] for x in E))))
    w()
    w("> 本清单为**候选推荐**。卸载任何程序前请确认业务相关性；E 类需排除绿色软件误判。")

    text = "\n".join(L)
    print(text)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
        print("\n[OK] 报告已写出：" + args.out)


if __name__ == "__main__":
    main()
