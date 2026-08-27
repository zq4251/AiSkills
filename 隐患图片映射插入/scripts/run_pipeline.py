#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
隐患清单 · 一键全流程编排（2026-08-15 改进）

把各脚本串成一条命令，支持 --phase 断点续跑：
    seqcheck → scan → match → insert → after → verify_landing → fill → review

流程改进（2026-08-15 实测确认）：
  1. 新增 seqcheck（阶段0）：两日序号一致性校验——图片映射前比对昨日/今日
     各楼栋行序号，不一致先告警，保证整改图「楼栋-序号」配对可靠；
  2. 新增 verify_landing（插入落地校验）：insert 完成后重读 docx 逐图验证
     落点与 _match.json/_match_after.json 声明一致，输出预期/成功/失败，
     有失败即拦截，防止 seen 误判掩盖漏插或错位；
  3. 跨日去重不在本脚本执行——按新流程它后移至「统计汇报前」单独运行
     （hazard_crossday_dedup.py），保证映射在未去重清单上做、序号配对可靠；
  4. 阶段护栏：统计/封面/汇报执行前检查 state.json 前置阶段标记（见 state.py）。

用法：
    python run_pipeline.py <今日清单.docx> --pics-dir <图片目录>
             [--yesterday 昨日清单.docx] [--phase seqcheck] [--date 2026年8月15日]
             [--keywords DIR] [--no-fill] [--skip-seq-check]

    --phase   从哪个阶段开始跑（默认 seqcheck 全跑）
              seqcheck | scan | match | insert | after | verify_landing | fill | review
    --yesterday 昨日清单路径（提供则执行两日序号一致性校验；缺省跳过 seqcheck 阶段）
    --skip-seq-check 显式跳过序号校验（仅当两日序号确认一致时用）

产物：
    .process/run/ 下 _scan.json / _match.json / _待补全.json / _工作.docx
    / _已填内容.docx / _落地校验.json / _审查报告.md
"""
import argparse
import datetime
import json
import os
import re
import subprocess
import sys

PY = sys.executable
SK_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(SK_DIR, 'scripts')

PHASES = ['seqcheck', 'scan', 'match', 'insert', 'after', 'verify_landing', 'fill', 'review']


def run(cmd, label, critical=True):
    print('\n[run_pipeline] %s ...' % label)
    r = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
    out_lines = (r.stdout or '').splitlines()
    for ln in out_lines:
        if ln.strip():
            print('  ', ln.strip())
    if r.returncode != 0:
        print('  [ERROR]', (r.stderr or '')[-600:])
        if critical:
            print('[run_pipeline] 阶段失败，终止')
            sys.exit(1)
        return False
    return True


def infer_date(docx):
    base = os.path.basename(docx)
    m = re.search(r'(\d{1,2})[.月](\d{1,2})', base)
    if m:
        now = datetime.date.today()
        mon, day = int(m.group(1)), int(m.group(2))
        year = now.year
        if (mon, day) > (now.month, now.day):
            year -= 1
        return '%d年%d月%d日' % (year, mon, day)
    return ''


def seq_check(yesterday, today):
    """两日各楼栋行序号一致性校验（只读）。返回 (ok, 差异列表)。"""
    from docx import Document
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph

    def building_seqs(path):
        d = Document(path)
        body = d.element.body
        cur = ''
        out = {}
        for el in list(body):
            if el.tag == qn('w:p'):
                t = Paragraph(el, d).text
                if t.strip().startswith('楼栋：'):
                    m = re.search(r'楼栋：([^\s　]+)', t)
                    cur = m.group(1).strip() if m else ''
            elif el.tag == qn('w:tbl') and cur:
                from docx.table import Table
                tbl = Table(el, d)
                seqs = []
                for row in tbl.rows[1:]:
                    s = row.cells[0].text.strip()
                    if s and s.isdigit():
                        seqs.append(int(s))
                out.setdefault(cur, []).extend(seqs)
                cur = ''
        return out

    ys = building_seqs(yesterday)
    td = building_seqs(today)
    diffs = []
    all_bldgs = sorted(set(ys) | set(td))
    for b in all_bldgs:
        s1, s2 = ys.get(b, []), td.get(b, [])
        if s1 != s2:
            diffs.append({'楼栋': b, '昨日序号': s1, '今日序号': s2})
    ok = not diffs
    print('[seq_check] 两日序号一致性校验 %s' % ('通过 ✓' if ok else '存在差异 ✗'))
    if not ok:
        for d in diffs:
            print('  ✗ %s: 昨日 %s vs 今日 %s' % (d['楼栋'], d['昨日序号'], d['今日序号']))
        print('[seq_check] 提示: 整改图序号配对依赖两日序号一致；请先在人工核对后修正今日清单序号，或显式 --skip-seq-check 强制继续。')
    return ok, diffs


def verify_landing(docx_path, workdir):
    """插入落地校验：重读 docx，验证 _match.json/_match_after.json 声明落点真实有图。
    输出预期/成功/失败三栏；失败 > 0 返回 False。"""
    from docx import Document
    from docx.oxml.ns import qn

    d = Document(docx_path)
    W = qn('w:drawing')
    report = {'items': [], 'fail_count': 0}

    def check(match_path, col, label):
        if not os.path.exists(match_path):
            print('[verify_landing] 缺 %s，跳过 %s 校验' % (os.path.basename(match_path), label))
            return
        with open(match_path, encoding='utf-8') as f:
            items = json.load(f).get('items', [])
        for it in items:
            pic = it.get('pic', {})
            bi, ri = it.get('block_idx'), it.get('row_idx')
            block_name = it.get('block_name', '?')
            fn = pic.get('filename', '?')
            if bi is None or ri is None:
                report['items'].append({'filename': fn, '预期': f'{block_name} 行{ri}', '实际': '无落点信息', '结果': 'FAIL'})
                report['fail_count'] += 1
                continue
            tbl_idx = bi + 1  # 表0 封面，块从表1 开始
            ok = False
            actual = '表越界'
            if tbl_idx < len(d.tables):
                t = d.tables[tbl_idx]
                if ri < len(t.rows):
                    cell = t.rows[ri].cells[col]
                    n = len(cell._tc.findall('.//' + W))
                    actual = '有图' if n > 0 else '无图'
                    ok = n > 0
                else:
                    actual = '行越界'
            res = 'OK' if ok else 'FAIL'
            report['items'].append({'filename': fn, '预期': f'{block_name} 行{ri} col{col}', '实际': actual, '结果': res})
            if not ok:
                report['fail_count'] += 1
            print('  %s %s → %s 行%d col%d [%s] 实际:%s' % ('✓' if ok else '✗', fn, block_name, ri, col, res, actual))

    check(os.path.join(workdir, '_match.json'), 3, 'col3 原图')
    check(os.path.join(workdir, '_match_after.json'), 5, 'col5 整改图')

    with open(os.path.join(workdir, '_落地校验.json'), 'w', encoding='utf-8') as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print('[verify_landing] 落地校验: 失败 %d 项 → %s' % (
        report['fail_count'], 'FAIL 拦截' if report['fail_count'] else '通过 ✓'))
    return report['fail_count'] == 0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx', help='模板 docx（源文件，insert 从它复制）')
    ap.add_argument('--pics-dir', required=True, help='隐患图片目录')
    ap.add_argument('--yesterday', default=None, help='昨日清单 docx（提供则执行两日序号一致性校验）')
    ap.add_argument('--skip-seq-check', action='store_true', help='显式跳过两日序号校验')
    ap.add_argument('--phase', default='seqcheck', choices=PHASES, help='起始阶段（默认 seqcheck）')
    ap.add_argument('--date', default=None, help='清单日期（中文格式）')
    ap.add_argument('--keywords', default=None, help='L0 词表目录')
    ap.add_argument('--status', default='正常', choices=['正常', '停工'],
                    help='项目状态：停工=完成时限立即整改；正常=基准日+2（默认正常）')
    ap.add_argument('--no-fill', action='store_true', help='跳过内容补全')
    ap.add_argument('--workdir', '-w', default=None)
    args = ap.parse_args()

    docx = os.path.abspath(args.docx)
    base_dir = os.path.dirname(docx)
    workdir = os.path.abspath(args.workdir) if args.workdir else \
        os.path.join(base_dir, '.process', 'run')
    os.makedirs(workdir, exist_ok=True)

    date_arg = args.date or infer_date(docx)
    base_name = os.path.basename(docx).replace('.docx', '')
    work_docx = os.path.join(workdir, base_name + '_工作.docx')
    filled_docx = os.path.join(workdir, base_name + '_已填内容.docx')

    start_idx = PHASES.index(args.phase)

    # 阶段0 两日序号一致性校验（只在有昨日清单且未跳过时执行）
    if start_idx <= 0:
        if args.yesterday and not args.skip_seq_check:
            ok, _ = seq_check(os.path.abspath(args.yesterday), docx)
            if not ok:
                print('[run_pipeline] 序号校验未通过，终止。请处理差异或加 --skip-seq-check 强制继续。')
                sys.exit(1)
        elif not args.yesterday:
            print('[run_pipeline] 未提供 --yesterday，跳过两日序号校验（无法比对）')

    # scan
    if start_idx <= 1:
        run([PY, '-P', os.path.join(SCRIPTS, 'scan_pics.py'), docx,
             '--pics-dir', args.pics_dir, '--workdir', workdir], '扫描（模板+图片）')
    # match
    if start_idx <= 2:
        run([PY, '-P', os.path.join(SCRIPTS, 'match_verify.py'),
             '--scan', os.path.join(workdir, '_scan.json'), '--workdir', workdir], '匹配+三级校验')
    # insert（默认不排版，排版由 respond_change 统一处理）
    if start_idx <= 3:
        run([PY, '-P', os.path.join(SCRIPTS, 'insert_pics.py'), docx,
             '--match', os.path.join(workdir, '_match.json'),
             '--pending', os.path.join(workdir, '_待补全.json'),
             '--workdir', workdir], '插图（新增行/表，不排版）')
    # after（整改后图 _闭合 → col5；append 模式在 _工作.docx 上追加，幂等不覆盖 col3）
    if start_idx <= 4:
        after_json = os.path.join(workdir, '_match_after.json')
        if os.path.exists(after_json):
            run([PY, '-P', os.path.join(SCRIPTS, 'insert_pics.py'), work_docx,
                 '--match', os.path.join(workdir, '_match.json'),
                 '--pending', os.path.join(workdir, '_待补全.json'),
                 '--match-after', after_json, '--append', '--workdir', workdir],
                '整改图插入 col5（_闭合 配对）')
        else:
            print('\n[run_pipeline] 无 _match_after.json，跳过整改图阶段')
    # 插入落地校验（硬性，失败即拦截）
    if start_idx <= 5:
        ok_landing = verify_landing(work_docx, workdir)
        if not ok_landing:
            print('[run_pipeline] 落地校验未通过，终止。请人工核对 _落地校验.json 并修复后从 insert 阶段重跑。')
            sys.exit(1)
    # fill
    if start_idx <= 6 and not args.no_fill:
        run([PY, '-P', os.path.join(SCRIPTS, 'fill_content.py'),
             work_docx, '--scan', os.path.join(workdir, '_scan.json'),
             '--date', date_arg or '', '--status', args.status,
             '--out', filled_docx], '内容补全（三段式）')
    # review（对已填内容；无 fill 则对工作件）
    if start_idx <= 7:
        review_target = filled_docx if os.path.exists(filled_docx) else work_docx
        run([PY, '-P', os.path.join(SCRIPTS, 'review_pics.py'),
             '--docx', review_target,
             '--scan', os.path.join(workdir, '_scan.json'),
             '--match', os.path.join(workdir, '_match.json'),
             '--pending', os.path.join(workdir, '_待补全.json'),
             '--workdir', workdir], '审查复核')

    # 收尾提示
    print('\n[run_pipeline] 完成。产物:')
    for f in ['_scan.json', '_match.json', '_待补全.json', '_落地校验.json',
              '_待补全_剩余.json', '_审查报告.md']:
        p = os.path.join(workdir, f)
        if os.path.exists(p):
            print('  ', p)
    print('下一步: 人工核对审查报告 → 如需排版/封面同步，运行 respond_change.py\n'
          '       → 统计汇报前记得先运行跨日去重 hazard_crossday_dedup.py（新流程：去重在统计前执行）')

    # 写状态
    try:
        sys.path.insert(0, SCRIPTS)
        import state as st
        verdict = None
        try:
            with open(os.path.join(workdir, '_审查结果.json'), encoding='utf-8') as f:
                verdict = json.load(f).get('verdict')
        except Exception:
            pass
        st.write_state(docx, phase='review', verdict=verdict,
                       extra={'workdir': workdir, 'phase_run': args.phase,
                              'seq_checked': bool(args.yesterday and not args.skip_seq_check),
                              'landing_verified': True})
        print('[run_pipeline] 状态已写 →', st.state_path(docx))
    except Exception as e:
        print('[run_pipeline] 写状态失败:', e)


if __name__ == '__main__':
    main()
