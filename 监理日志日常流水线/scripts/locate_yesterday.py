#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""昨日《安全隐患巡查整改销项清单》自动定位。

按日期规则定位昨日目录中的清单 docx，供跨日去重 --yesterday 与 verify.py 跨日核对使用。
替代用户每日手动复制昨日清单（V8 蓝图 2026-08-10 改造点 A）。

用法:
  locate_yesterday.py [--date 2026-08-10] [--root D:/项目/黄石二中/监理日志]

退出码约定:
  0  成功，stdout 打印昨日清单绝对路径
  1  昨日目录缺失
  2  昨日清单文件缺失（目录内无 MMDD 匹配文件）
  3  歧义：昨日目录存在多个候选清单文件，需人工指定
"""

import argparse
import datetime
import glob
import os
import re
import sys

DEFAULT_ROOT = r"D:/项目/黄石二中/监理日志"
PREFIX = "安全隐患巡查整改销项清单"
# 规范名白名单：前缀 + MM.DD + 尾部空格容忍 + .docx；其余一律视为过程文件/副本排除
# 容忍命名差异：8月为 08.09（两位），7月为 7.31（一位）；尾部空格如 '08.07 .docx' 可解析
LISTING_RE = re.compile(rf"^{re.escape(PREFIX)}(\d{{1,2}})\.(\d{{1,2}})\s*\.docx$")


def prev_day(date: datetime.date) -> datetime.date:
    return date - datetime.timedelta(days=1)


def month_dir(root: str, d: datetime.date) -> str:
    return os.path.join(root, f"{d.year}年{d.month}月")


def day_dir(root: str, d: datetime.date) -> str:
    return os.path.join(month_dir(root, d), f"{d.month}月{d.day}日")


def find_listing(root: str, d: datetime.date):
    """在 d 日目录中匹配 MMDD 清单文件。

    返回 (matches, error)；error 非 None 表示目录本身缺失。
    容忍命名脏数据：先 strip 空格再提取 MM.DD（如 '08.07 ' 可解析）。
    """
    dd = day_dir(root, d)
    if not os.path.isdir(dd):
        return [], f"昨日目录不存在: {dd}"
    files = glob.glob(os.path.join(dd, f"{PREFIX}*.docx"))
    matches = []
    for f in files:
        name = os.path.basename(f).strip()
        if name.startswith("~$"):
            continue
        m = LISTING_RE.match(name)
        if not m:
            continue
        if int(m.group(1)) == d.month and int(m.group(2)) == d.day:
            matches.append(f)
    return matches, None


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--date", default=None, help="今日日期 YYYY-MM-DD，默认系统日期")
    ap.add_argument("--root", default=DEFAULT_ROOT, help=f"监理日志根目录，默认 {DEFAULT_ROOT}")
    args = ap.parse_args()

    today = datetime.date.fromisoformat(args.date) if args.date else datetime.date.today()
    yesterday = prev_day(today)

    matches, err = find_listing(args.root, yesterday)
    if err:
        print(f"[locate] {err}")
        sys.exit(1)
    if len(matches) == 1:
        print(matches[0])
        sys.exit(0)
    if len(matches) == 0:
        print(f"[locate] 昨日({yesterday.isoformat()})目录内未找到 MMDD 匹配的清单文件: {day_dir(args.root, yesterday)}")
        sys.exit(2)
    print(f"[locate] 歧义：昨日({yesterday.isoformat()})目录存在 {len(matches)} 个候选清单文件:")
    for m in matches:
        print(f"  {m}")
    print("[locate] 请人工指定昨日清单绝对路径（用 --yesterday 传入后续脚本）")
    sys.exit(3)


if __name__ == "__main__":
    main()
