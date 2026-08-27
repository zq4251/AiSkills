#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""当日《安全隐患巡查整改销项清单》目录初始化。

检查当日目录是否存在（不存在则创建）；当日清单是否存在（不存在则从昨日清单复制并改名
MMDD 为今日，作为当日底稿）。底稿保留昨日已闭环遗留行，供阶段1 跨日去重处理。

用法:
  init_today.py [--date 2026-08-10] [--root D:/项目/黄石二中/监理日志]
                [--yesterday <path>]   # 直接指定昨日清单，跳过自动定位

退出码:
  0  成功（目录就绪；清单已存在或已从昨日复制底稿）
  1  昨日清单定位失败且未提供 --yesterday，无法复制底稿
  2  其他异常
"""

import argparse
import datetime
import os
import re
import shutil
import sys

import locate_yesterday as ly

DEFAULT_ROOT = ly.DEFAULT_ROOT
PREFIX = ly.PREFIX


def today_listing_name(today: datetime.date) -> str:
    return f"{PREFIX}{today.month:02d}.{today.day:02d}.docx"


def rename_to_today(old_name: str, today: datetime.date) -> str:
    """昨日清单规范名 → 今日规范名；非规范名回退标准命名。"""
    return today_listing_name(today)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--date", default=None, help="今日日期 YYYY-MM-DD，默认系统日期")
    ap.add_argument("--root", default=DEFAULT_ROOT, help=f"监理日志根目录，默认 {DEFAULT_ROOT}")
    ap.add_argument("--yesterday", default=None, help="昨日清单绝对路径（跳过自动定位）")
    args = ap.parse_args()

    today = datetime.date.fromisoformat(args.date) if args.date else datetime.date.today()
    today_dir = ly.day_dir(args.root, today)

    # 1. 当日目录
    os.makedirs(today_dir, exist_ok=True)
    print(f"[init] 当日目录就绪: {today_dir}")

    # 2. 当日清单
    target = os.path.join(today_dir, today_listing_name(today))
    if os.path.exists(target):
        print(f"[init] 当日清单已存在，跳过复制底稿: {target}")
        sys.exit(0)

    # 3. 昨日清单定位
    yesterday_path = args.yesterday
    if not yesterday_path:
        matches, err = ly.find_listing(args.root, ly.prev_day(today))
        if err:
            print(f"[init] {err}")
            sys.exit(1)
        if len(matches) == 1:
            yesterday_path = matches[0]
        elif len(matches) == 0:
            print(f"[init] 昨日清单未找到，无法复制底稿。可先用 --yesterday 指定昨日清单，或人工在 Word 新建当日清单。")
            sys.exit(1)
        else:
            print(f"[init] 昨日清单存在歧义（{len(matches)} 个候选），请用 --yesterday 指定昨日清单路径。")
            for m in matches:
                print(f"  {m}")
            sys.exit(1)
    if not os.path.isfile(yesterday_path):
        print(f"[init] --yesterday 指定的文件不存在: {yesterday_path}")
        sys.exit(1)

    # 4. 复制底稿并改名
    new_name = rename_to_today(os.path.basename(yesterday_path), today)
    target = os.path.join(today_dir, new_name)
    if os.path.exists(target):
        print(f"[init] 当日清单已存在，跳过复制底稿: {target}")
        sys.exit(0)
    shutil.copy2(yesterday_path, target)
    print(f"[init] 已从昨日清单复制底稿:")
    print(f"  源: {yesterday_path}")
    print(f"  目标: {target}")
    sys.exit(0)


if __name__ == "__main__":
    main()
