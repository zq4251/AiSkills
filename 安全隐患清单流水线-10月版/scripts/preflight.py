# -*- coding: utf-8 -*-
"""
preflight.py —— 开工前置检查（P0）

纪律：20:00 一上来先做 pre-flight，缺什么直接列出来，不进入执行。
      判不出来 → 抛异常/非零退出，不许猜、不许滑过去。

检查项：
  1. 当日目录是否存在
  2. 今日清单底稿是否存在
  3. 昨日清单是否可定位
  4. 隐患图片目录是否存在（可为空，但要报数）
  5. 黄金基底/模板签名是否未变（判不出即阻断，见下）
  6. 是否有 ~$ 锁文件（WPS/Word 占用）

退出码：0=全绿可开工 / 1=有阻断项 / 2=用法错误
用法：python preflight.py --date 2026-10-08 [--dir <当日目录>]

2026-10-13 治理裁定 D4：第 5 项原为「基底路径缺失 → WARN 放行」，
与本节纪律「判不出来 → 抛异常，不许滑过去」自相矛盾，已改为全部 BLOCK：
签名文件缺失 / 缺 base_docx 字段 / 基底文件不存在 / 签名读取失败，一律阻断开工。
"""
import sys
import os
import io
import re
import json
import glob
import hashlib
import argparse
import datetime

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

# ── 项目路径常量（可由 --dir 覆盖）──────────────────────────────
LOG_ROOT = os.environ.get("HAZARD_LOG_ROOT") or r"D:\项目\黄石二中\监理日志"
LIST_NAME = "安全隐患巡查整改销项清单%m.%d.docx"      # 09.01 形态
LIST_NAME_ALT = "安全隐患巡查整改销项清单%m%d.docx"    # 09.1 形态（兼容）
SIGNATURE_FILE = "reference/template_signature.json"


def cn_date(d):
    return f"{d.year}年{d.month}月{d.day}日"


def day_dir(d):
    """当日工作目录：<LOG_ROOT>/YYYY年M月/M月D日"""
    return os.path.join(LOG_ROOT, f"{d.year}年{d.month}月", f"{d.month}月{d.day}日")


def find_list(d, root=None):
    """在当日目录找清单 docx（兼容两种命名）。"""
    root = root or day_dir(d)
    cands = [
        os.path.join(root, d.strftime(LIST_NAME)),
        os.path.join(root, d.strftime(LIST_NAME_ALT)),
    ]
    for c in cands:
        if os.path.exists(c):
            return c
    # 兜底：目录内任何「销项清单」docx
    hits = [p for p in glob.glob(os.path.join(root, "*销项清单*.docx"))
            if not os.path.basename(p).startswith("~$")]
    return hits[0] if hits else None


def sha1_of(path):
    h = hashlib.sha1()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(65536), b''):
            h.update(chunk)
    return h.hexdigest()


def check(d, root=None):
    root = root or day_dir(d)
    results = []   # (level, name, detail)  level: BLOCK / WARN / OK

    # 1. 当日目录
    if os.path.isdir(root):
        results.append(("OK", "当日目录", root))
    else:
        results.append(("BLOCK", "当日目录", f"不存在: {root}"))
        return results, root   # 目录都没有，后续检查无意义

    # 2. 今日清单底稿
    cur = find_list(d, root)
    if cur:
        results.append(("OK", "今日清单", os.path.basename(cur)))
    else:
        results.append(("BLOCK", "今日清单", "目录内无清单 docx（需先初始化）"))

    # 3. 昨日清单
    y = d - datetime.timedelta(days=1)
    ylst = find_list(y)
    if ylst:
        results.append(("OK", "昨日清单", ylst.replace(LOG_ROOT, "...")))
    else:
        results.append(("WARN", "昨日清单", f"未定位到 {cn_date(y)}（首日/断档可忽略）"))

    # 4. 图片目录
    for sub in ("隐患图片", "隐患问题", "图片"):
        p = os.path.join(root, sub)
        if os.path.isdir(p):
            n = len([x for x in os.listdir(p)
                     if os.path.splitext(x)[1].lower() in
                     ('.jpg', '.jpeg', '.png', '.bmp', '.webp')])
            lv = "OK" if n > 0 else "WARN"
            results.append((lv, f"图片目录/{sub}", f"{n} 张"))
        else:
            results.append(("WARN", f"图片目录/{sub}", "不存在"))

    # 5. 模板签名（2026-10-13 治理 D4：判不出 → 阻断，不再静默 WARN 放行）
    sig_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            "..", SIGNATURE_FILE)
    sig_path = os.path.normpath(sig_path)
    if os.path.exists(sig_path):
        try:
            sig = json.load(open(sig_path, encoding='utf-8'))
            base = sig.get("base_docx")
            if not base:
                results.append(("BLOCK", "模板签名",
                                f"签名缺 base_docx 字段：{sig_path}（无法验收基底，请修复签名）"))
            elif not os.path.exists(base):
                results.append(("BLOCK", "模板签名",
                                f"基底文件不存在：{base}（无法验收基底，请确认项目路径或重建签名）"))
            else:
                now = sha1_of(base)
                if now == sig.get("sha1"):
                    results.append(("OK", "模板签名", "基底未变"))
                else:
                    results.append(("BLOCK", "模板签名",
                                    f"基底已变！(被改动) {os.path.basename(base)}"))
        except Exception as e:
            results.append(("BLOCK", "模板签名", f"签名读取失败，无法验收：{e}"))
    else:
        results.append(("BLOCK", "模板签名",
                        f"未建立签名文件：{sig_path}（本链以签名为验收基准，缺失即阻断）"))

    # 6. 锁文件
    locks = glob.glob(os.path.join(root, "~$*"))
    if locks:
        results.append(("BLOCK", "文件占用",
                        f"发现锁文件 {len(locks)} 个（请关闭 WPS/Word）"))
    else:
        results.append(("OK", "文件占用", "无 ~$ 锁文件"))

    # 7. 过程产物命名（2026-10-17 R3）：`.process` 顶层不得残留旧命名
    #    旧命名 = step80_gate.json / stepNN_{id}.json（无轮次）/ step00_preflight_<date>.json
    #    正常路径下 run_hazard 启动时已归档；此处残留说明有人绕过主入口直调子脚本。
    proc = os.path.join(root, ".process")
    if os.path.isdir(proc):
        legacy = []
        for fn in sorted(os.listdir(proc)):
            if not fn.endswith('.json'):
                continue
            if (fn == 'step80_gate.json'
                    or re.fullmatch(r'step\d{2}_[a-z_]+\.json', fn)
                    or re.fullmatch(r'step\d{2}_preflight_\d{4}-\d{2}-\d{2}\.json', fn)):
                legacy.append(fn)
        if legacy:
            results.append(("WARN", "过程产物命名",
                            f"残留旧命名 {len(legacy)} 个（应走 run_hazard 自动归档）：{legacy[:3]}"))
        else:
            results.append(("OK", "过程产物命名", "无旧命名残留"))
    else:
        results.append(("OK", "过程产物命名", "无 .process 目录（首轮）"))

    return results, root


def main():
    ap = argparse.ArgumentParser(description="安全隐患清单 开工前置检查")
    ap.add_argument("--date", required=True, help="YYYY-MM-DD")
    ap.add_argument("--dir", help="覆盖当日目录")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    ap.add_argument("--out", help="结果 JSON 落盘路径（默认 .process/step00_preflight_<date>.json）")
    args = ap.parse_args()

    try:
        d = datetime.date.fromisoformat(args.date)
    except ValueError:
        print(f"[ERROR] --date 格式应为 YYYY-MM-DD，收到: {args.date}")
        return 2

    results, root = check(d, args.dir)

    if args.json:
        print(json.dumps({"date": args.date, "root": root,
                          "items": [{"level": l, "name": n, "detail": dt}
                                    for l, n, dt in results]},
                         ensure_ascii=False, indent=1))
    else:
        print("=" * 68)
        print(f"开工前置检查 · {cn_date(d)}")
        print("=" * 68)
        print(f"目录: {root}")
        print("-" * 68)
        for lv, name, detail in results:
            mark = {"OK": "[OK]  ", "WARN": "[WARN]", "BLOCK": "[FAIL]"}[lv]
            print(f"{mark} {name:<18} {detail}")
        print("-" * 68)
        blocks = [r for r in results if r[0] == "BLOCK"]
        warns = [r for r in results if r[0] == "WARN"]
        if blocks:
            print(f"结论: 不可开工（{len(blocks)} 项阻断）")
        elif warns:
            print(f"结论: 可开工（{len(warns)} 项提示，请留意）")
        else:
            print("结论: 全绿，可开工")

    # 落产物（产物即证据）—— 2026-10-17 R3：支持 --out 指定（run_hazard 传 raw_preflight_<date>_r{n}.json）
    out = args.out
    if not out and root and os.path.isdir(root):
        out = os.path.join(root, ".process", f"step00_preflight_{args.date}.json")
    if out:
        os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
        with open(out, 'w', encoding='utf-8') as f:
            json.dump({"date": args.date, "root": root,
                       "items": [{"level": l, "name": n, "detail": dt}
                                 for l, n, dt in results]},
                      f, ensure_ascii=False, indent=1)
        print(f"\n[产物] {out}")

    return 1 if any(r[0] == "BLOCK" for r in results) else 0


if __name__ == "__main__":
    sys.exit(main())
