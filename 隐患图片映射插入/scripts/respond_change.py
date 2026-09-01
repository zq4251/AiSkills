#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
隐患清单 · 一键响应变更（2026-08-12 FDE 优化）

人工在 Word 中改动明细（补整改后照片/微调内容/增删行）后，一键同步三件事：
  1. 封面统计同步  sync_cover.py
  2. 排版统一      layout_all.py（A4 横向/列宽/图片6×5/居中/序号重排/日期）
  3. 审查复核      review_pics.py（内容/格式/日期三查 + 字体风格）

用法：
    python respond_change.py <清单.docx> [--stat JSON] [--date YYYY-MM-DD] [--workdir DIR]
    --stat     审查用的统计 JSON（_scan.json）
    --match    审查用的匹配 JSON（_match.json）
    --pending  审查用的待补全 JSON（_待补全.json）
    --workdir  中转目录（默认 .process/run）

输出：
    1. 源 docx 就地更新（封面+排版）
    2. .process/ 下 _审查报告.md / _审查结果.json
    3. 控制台打印变更摘要
"""
import argparse
import datetime
import json
import os
import re
import subprocess
import sys

PY = sys.executable
SK_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # skill 根
SCRIPTS = os.path.join(SK_DIR, 'scripts')
# 排版脚本位于同级 skill（动态推导，避免路径漂移；勿硬编码机器路径）
LAYOUT = os.path.join(os.path.dirname(SK_DIR), '安全隐患排版修改', 'layout_all.py')

re_date = re.compile(r'(\d{1,2})[.月](\d{1,2})')


def run(cmd, label):
    print('\n[respond_change] %s ...' % label)
    r = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
    for ln in (r.stdout or '').splitlines():
        if ln.strip():
            print('  ', ln.strip())
    if r.returncode != 0:
        print('  [ERROR]', (r.stderr or '')[-800:])
        return False
    return True


def infer_date(docx):
    """从文件名推断清单日期（08.12 → 2026年8月12日）。"""
    base = os.path.basename(docx)
    m = re_date.search(base)
    if m:
        now = datetime.date.today()
        mon, day = int(m.group(1)), int(m.group(2))
        year = now.year
        if (mon, day) > (now.month, now.day):
            year -= 1
        return '%d年%d月%d日' % (year, mon, day)
    return ''


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx', help='清单 docx 路径（源文件，就地更新）')
    ap.add_argument('--stat', default=None, help='审查用 _scan.json')
    ap.add_argument('--match', default=None, help='审查用 _match.json')
    ap.add_argument('--pending', default=None, help='审查用 _待补全.json')
    ap.add_argument('--pics-dir', default=None, help='隐患图片目录（对账用；缺省从 scan.json 推断）')
    ap.add_argument('--workdir', '-w', default=None, help='中转目录（默认 .process/run）')
    args = ap.parse_args()

    docx = os.path.abspath(args.docx)
    base_dir = os.path.dirname(docx)
    workdir = os.path.abspath(args.workdir) if args.workdir else \
        os.path.join(base_dir, '.process', 'run')
    os.makedirs(workdir, exist_ok=True)

    date_arg = infer_date(docx)

    # 默认审查 JSON 路径（workdir 下的产物）
    stat = args.stat or os.path.join(workdir, '_scan.json')
    match = args.match or os.path.join(workdir, '_match.json')
    pending = args.pending or os.path.join(workdir, '_待补全.json')

    ok = True
    # 1. 封面统计同步（幂等，重算覆盖）
    ok &= run([PY, '-P', os.path.join(SCRIPTS, 'sync_cover.py'), docx], '封面统计同步')
    # 2. 排版统一（layout_all，--date 保证日期正确）
    layout_cmd = [PY, '-P', LAYOUT, docx, '--out', docx]
    if date_arg:
        layout_cmd += ['--date', date_arg]
    ok &= run(layout_cmd, '排版统一')
    # 3. 审查复核（含图片-清单完整性对账）
    review_cmd = [PY, '-P', os.path.join(SCRIPTS, 'review_pics.py'),
                  '--docx', docx, '--scan', stat, '--match', match,
                  '--pending', pending, '--workdir', workdir]
    if args.pics_dir:
        review_cmd += ['--pics-dir', args.pics_dir]
    ok &= run(review_cmd, '审查复核（含对账）')

    # 变更摘要
    verdict = 'FAIL'
    try:
        with open(os.path.join(workdir, '_审查结果.json'), encoding='utf-8') as f:
            res = json.load(f)
        verdict = res.get('verdict', '?')
        print('\n[respond_change] 审查结论: %s' % verdict)
        print('[respond_change] 内容=%s 格式=%s 日期=%s 待补全=%s' % (
            res.get('grp_content'), res.get('grp_format'),
            res.get('grp_date'), res.get('issues', []).__len__() and '见报告'))
    except Exception as e:
        print('[respond_change] 读审查结果失败:', e)

    print('\n[respond_change] 完成。审查报告: %s' % os.path.join(workdir, '_审查报告.md'))

    # 写状态
    try:
        sys.path.insert(0, SCRIPTS)
        import state as st
        st.write_state(docx, phase='respond_change', verdict=verdict,
                       extra={'workdir': workdir})
        print('[respond_change] 状态已写 →', st.state_path(docx))
    except Exception as e:
        print('[respond_change] 写状态失败:', e)

    sys.exit(0 if ok and verdict == 'PASS' else 1)


if __name__ == '__main__':
    main()
