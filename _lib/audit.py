#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit.py —— 审计工具单一入口（三个审计器收敛为一个命令）
========================================================

版本：1.0.0（2026-10-17 台账瘦身配套）
归属：`_lib/`（治理工具，非 skill）

为什么要有它
------------
手册的痛点是"机器比脑子大"。之前有三个审计器、三条命令要记：
    audit_manual_gaps.py / audit_kb_coverage.py / analyze_match_levels.py
现在收敛为**一个入口 + 三个子命令**，日常只需记 `audit.py`。

用法
----
    python _lib/audit.py gaps                     # 手册痛点/遗留点体检（11 项）
    python _lib/audit.py gaps --json
    python _lib/audit.py kb --dir <月目录> --limit 20     # 知识库别名覆盖率
    python _lib/audit.py kb --dir <月目录> --skip 20 --limit 20   # 留出集
    python _lib/audit.py levels --dir <月目录> --sim      # 匹配层级可达性 + 策略模拟
    python _lib/audit.py                          # 列出子命令

退出码：同各子命令（0 正常 / 1 有 FAIL / 2 用法错）
"""

import os
import sys

__version__ = '1.0.0'
HERE = os.path.dirname(os.path.abspath(__file__))

CMDS = {
    'gaps':   ('audit_manual_gaps',   '手册痛点/遗留点体检（11 项 PASS/FAIL）'),
    'kb':     ('audit_kb_coverage',   '知识库别名覆盖率（复用生产 match()）'),
    'levels': ('analyze_match_levels', '匹配层级可达性 + 策略模拟（--sim）'),
}


def usage():
    print('用法: python _lib/audit.py <子命令> [参数...]\n')
    print('子命令:')
    for k, (mod, desc) in CMDS.items():
        print(f'  {k:<8} {desc}   (实现: {mod}.py)')
    print('\n示例:')
    print('  python _lib/audit.py gaps')
    print('  python _lib/audit.py kb --dir "D:/项目/黄石二中/监理日志/2026年10月" --limit 20')
    print('  python _lib/audit.py levels --dir "D:/项目/黄石二中/监理日志/2026年10月" --sim')
    return 0


def main():
    if len(sys.argv) < 2 or sys.argv[1] in ('-h', '--help', 'help'):
        return usage()
    cmd = sys.argv[1]
    if cmd not in CMDS:
        print(f'未知子命令: {cmd}\n', file=sys.stderr)
        return usage() or 2
    if HERE not in sys.path:
        sys.path.insert(0, HERE)
    sys.argv = [sys.argv[0]] + sys.argv[2:]     # 让子模块用自己的 argparse
    mod = __import__(CMDS[cmd][0])
    return mod.main() or 0


if __name__ == '__main__':
    sys.exit(main())
