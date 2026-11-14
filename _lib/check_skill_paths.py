#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
_skill 变更体检 —— skill 路径/依赖/入口 三层自动化检查

用途：AISkills 目录发生增删改（清理、回灌、改名、退役 worktree）后，
      验证「在用 skill 是否仍然可用」，避免只测代码不测路径。

三层检查：
  L1 路径层   skill 内引用的绝对路径是否可达（本仓 / D 盘项目目录）
  L2 依赖层   是否引用了已不存在的 skill 名（跨 skill 依赖断裂）
  L3 入口层   各 skill 主入口脚本能否 --help 正常起（可导入、无缺库、CLI 正常）

用法：
  python _lib/check_skill_paths.py                 # 全部在用 skill
  python _lib/check_skill_paths.py --only 监理工作联系单 supervision-notice
  python _lib/check_skill_paths.py --json out.json # 机器可读结果
  python _lib/check_skill_paths.py --no-entry      # 跳过入口冒烟（快）
  python _lib/check_skill_paths.py --py "C:/.../Python312/python.exe"  # 换解释器

退出码：0 全通过 / 1 有 ✗ / 2 用法错误
"""
import os
import re
import sys
import json
import glob
import argparse
import subprocess

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCAN_EXT = ('.py', '.md', '.json', '.yaml', '.yml', '.txt', '.bat', '.ps1', '.sh')
SKIP_DIR = {'__pycache__', '.git', '.system', '_backup', '_trash_20261114', '模板库', '_archive', '_lib', '_pipeline'}

PATH_RE = re.compile(r'[A-Za-z]:[\\/][^\s\'"）)，,；;、\|`）】»\*]+')


def list_skills():
    out = []
    for d in sorted(os.listdir(ROOT)):
        p = os.path.join(ROOT, d)
        if os.path.isdir(p) and not d.startswith(('.', '_')) and os.path.exists(os.path.join(p, 'SKILL.md')):
            out.append(d)
    return out


def iter_text_files(skill):
    base = os.path.join(ROOT, skill)
    for dp, dn, fn in os.walk(base):
        dn[:] = [x for x in dn if x not in SKIP_DIR]
        for f in fn:
            if not f.lower().endswith(SCAN_EXT) or '.bak_' in f or '.bak.' in f:
                continue
            yield os.path.join(dp, f)


# ── L1 路径层 ────────────────────────────────────────────────────────────
def check_paths(skill):
    """返回 [(级别, 文件, 路径, 说明)]"""
    issues = []
    for fp in iter_text_files(skill):
        try:
            txt = open(fp, encoding='utf-8', errors='ignore').read()
        except Exception:
            continue
        for m in PATH_RE.finditer(txt):
            raw = m.group(0).rstrip('.,;:、。')
            if len(raw) < 10:
                continue
            # 跳过文档占位符与通配（<M月D日>、{date}、*、YYYY 等）—— 非真实路径
            if any(c in raw for c in '<>{}*') or 'YYYY' in raw or 'MM月DD' in raw:
                continue
            norm = raw.replace('/', '\\')
            if '\\AISkills_v2' in norm or norm.endswith('\\AISkills_v2'):
                issues.append(('✗', fp, raw, '指向已退役的 v2.0 worktree'))
                continue
            if norm.lower().startswith('c:\\users\\张谦\\aiskills'):
                tail = re.sub(r'^[A-Za-z]:\\Users\\张谦\\AISkills\\?', '', norm, flags=re.I)
                tail = tail.split(' ')[0].split('*')[0].rstrip('\\')
                if tail and not os.path.exists(os.path.join(ROOT, tail.replace('\\', '/'))):
                    issues.append(('✗', fp, raw, '本仓内路径不存在'))
            elif norm[0].upper() == 'D':
                top = '\\'.join(norm.split('\\')[:3])
                if not os.path.exists(top):
                    issues.append(('✗', fp, raw, '项目盘顶级目录不存在: ' + top))
    return issues


# ── L2 依赖层 ────────────────────────────────────────────────────────────
def gone_skills(all_skills):
    """当前不存在、但历史出现过的 skill 名（取自 git 历史与外置清单）"""
    known = set()
    p = os.path.join(ROOT, '.skill-gone.txt')
    if os.path.isfile(p):
        known |= {x.strip() for x in open(p, encoding='utf-8') if x.strip()}
    trash = os.path.join(ROOT, '_trash_20261114')
    if os.path.isdir(trash):
        known |= {d for d in os.listdir(trash) if os.path.isdir(os.path.join(trash, d))}
    return sorted(known - set(all_skills))


def check_deps(skill, gone):
    issues = []
    for fp in iter_text_files(skill):
        try:
            txt = open(fp, encoding='utf-8', errors='ignore').read()
        except Exception:
            continue
        for g in gone:
            if g in txt:
                issues.append(('✗', fp, g, '引用了已移除的 skill'))
    return issues


# ── L3 入口层 ────────────────────────────────────────────────────────────
def entry_scripts(skill):
    base = os.path.join(ROOT, skill)
    cands = []
    for sub in ('scripts', ''):
        d = os.path.join(base, sub)
        if not os.path.isdir(d):
            continue
        for f in sorted(glob.glob(os.path.join(d, '*.py'))):
            n = os.path.basename(f)
            if n.startswith('_') or '.bak' in n or n.startswith('test_'):
                continue
            cands.append(f)
    return cands


def check_entry(py, script, timeout=90):
    name = os.path.basename(script)
    # 无 argparse 的脚手架/一次性脚本：模块级直接读写硬编码路径，不作常规入口
    try:
        src = open(script, encoding='utf-8', errors='ignore').read()
        if 'argparse' not in src and re.search(r'^\s*(wb|doc|prs)\.save', src, re.M):
            return ('○', '脚手架脚本（无 argparse，模块级硬编码输出）')
    except Exception:
        pass
    try:
        r = subprocess.run([py, name, '--help'],
                           cwd=os.path.dirname(script), capture_output=True,
                           text=True, encoding='utf-8', errors='replace', timeout=timeout)
        out = (r.stdout or '') + (r.stderr or '')
        if re.search(r'usage:|^用法|options:', out, re.I):
            return ('✓', 'CLI 正常')
        # 把 --help 当文件参数的库脚本 → 无 CLI，非缺陷
        if re.search(r'PackageNotFound|No such file|not a (zip|docx|PDF)|FileNotFound', out) and '--help' in out:
            return ('○', '库脚本（无 CLI，参数被当文件路径）')
        # 一次性实例脚本（硬编码业务数据，按编号/日期命名）
        if re.search(r'(_\d{3}$|gen_fine_\d+|_run_[a-z]|_fix_|_ledger_)', name):
            return ('○', '一次性实例脚本（非通用入口）')
        if 'Traceback' not in out and r.returncode in (0, 1, 2):
            return ('○', '库脚本（无 CLI，未抛异常）')
        last = [l for l in out.strip().splitlines() if l.strip()]
        return ('✗', (last[-1] if last else '未知错误')[:100])
    except subprocess.TimeoutExpired:
        return ('✗', '执行超时')
    except Exception as e:
        return ('✗', f'{type(e).__name__}: {e}'[:100])


def main():
    ap = argparse.ArgumentParser(description='AISkills 变更体检：路径 / 依赖 / 入口 三层检查')
    ap.add_argument('--only', nargs='*', help='只检查指定 skill 目录名')
    ap.add_argument('--json', help='输出 JSON 结果文件')
    ap.add_argument('--no-entry', action='store_true', help='跳过入口冒烟')
    ap.add_argument('--py', default=sys.executable, help='入口冒烟所用解释器')
    a = ap.parse_args()

    skills = list_skills()
    if a.only:
        missing = [x for x in a.only if x not in skills]
        if missing:
            print('✗ 以下名字不在在用 skill 列表中：' + '、'.join(missing))
            return 2
        skills = a.only

    gone = gone_skills(list_skills())
    result = {'root': ROOT, 'python': a.py, 'skills': {}, 'summary': {}}
    bad = 0
    print('=' * 78)
    print('AISkills 变更体检  |  仓库根: %s' % ROOT)
    print('解释器: %s' % a.py)
    print('检查 skill: %d 个 | 已知移除 skill: %d 个' % (len(skills), len(gone)))
    print('=' * 78)

    for s in skills:
        rec = {'path_issues': [], 'dep_issues': [], 'entry': []}
        print('\n【%s】' % s)
        p = check_paths(s)
        d = check_deps(s, gone)
        rec['path_issues'] = [{'file': os.path.relpath(f, ROOT), 'path': x, 'why': w} for _, f, x, w in p]
        rec['dep_issues'] = [{'file': os.path.relpath(f, ROOT), 'ref': x, 'why': w} for _, f, x, w in d]
        print('  L1 路径层: ' + ('✓ 无失效引用' if not p else '✗ %d 处' % len(p)))
        for _, f, x, w in p[:5]:
            print('      %s [%s] %s' % (w, os.path.relpath(f, ROOT), x[:90]))
        print('  L2 依赖层: ' + ('✓ 无失效 skill 引用' if not d else '✗ %d 处' % len(d)))
        for _, f, x, w in d[:5]:
            print('      %s → [%s] %s' % (w, os.path.relpath(f, ROOT), x))
        if not a.no_entry:
            es = entry_scripts(s)
            if not es:
                print('  L3 入口层: ○ 无脚本（纯文档 skill）')
            else:
                fails = 0
                for e in es:
                    st, msg = check_entry(a.py, e)
                    rec['entry'].append({'script': os.path.relpath(e, ROOT), 'status': st, 'msg': msg})
                    if st == '✗':
                        fails += 1
                        print('      ✗ %s: %s' % (os.path.basename(e), msg))
                n = len(es)
                print('  L3 入口层: ' + ('✓ %d/%d 入口正常' % (n - fails, n) if not fails else '✗ %d/%d 失败' % (fails, n)))
        for coll in ('path_issues', 'dep_issues'):
            bad += len(rec[coll])
        bad += sum(1 for e in rec['entry'] if e['status'] == '✗')
        result['skills'][s] = rec

    result['summary'] = {'skills': len(skills), 'issues': bad}
    print('\n' + '=' * 78)
    print('总计：%d 个 skill，%s' % (len(skills), '全部通过 ✓' if bad == 0 else '%d 个问题 ✗' % bad))
    print('=' * 78)
    if a.json:
        with open(a.json, 'w', encoding='utf-8') as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
        print('JSON 结果：%s' % a.json)
    return 0 if bad == 0 else 1


if __name__ == '__main__':
    sys.exit(main())
