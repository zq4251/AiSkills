# -*- coding: utf-8 -*-
"""处罚单图片归档（隐患图片 → 处罚单文件夹 · 原样移动）· 2026-10-30 张谦要求

机制：
  1. 扫 <当日>/隐患图片/ **顶层**图片（不递归，避免「周检查-质量」等子目录被吸入，M-49）；
  2. 用 keywords/penalty.txt 判族（安全帽 / 安全带 / 多孔插板），文件名命中即「符合处罚条件」；
  3. **原文件名移动**到 <当日>/处罚单/ —— 不改名、不压缩、不裁剪；
  4. 产出 处罚单/处罚单明细.md + 处罚单明细.json（族聚合 / 条款 / 单价 / 金额 / 待填项）。

为什么是「移动」而不是「复制」：
  命中罚款条件的照片本就不该留在隐患图片目录里走隐患清单流程，
  移动 = 天然从清单侧剔除，且处罚单文件夹内即为唯一副本，避免两处各存一份造成版本漂移。

可选叠加：<当日>/.process/_处罚转办.json（match_verify.py 自动产出，带 bldg/floor/md5）
  仅用于补全部位信息，按 md5 匹配，不重复登记。

会话纪律：
  · 禁读图（C-23）—— 描述全部取自文件名文本，不读图判定内容。
  · 不改清单 / 不改 stat / 不改封面；仅移动与出明细。
  · 幂等：目标已存在同 md5 文件则跳过（不重复移动）。
  · 单价与条款取自 match_verify.PENALTY_FAMILIES（唯一真源），本脚本不另立口径。

用法：
  python penalty_archive.py <当日目录>
  python penalty_archive.py <当日目录> --dry-run       # 只打印，不动文件
  python penalty_archive.py <当日目录> --copy          # 复制留源（默认移动）
  python penalty_archive.py <当日目录> --src <图片目录>
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import sys
from datetime import datetime

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import match_verify as MV  # noqa: E402  词表 / 族映射 / 条款单价 唯一真源

IMG_EXT = ('.jpg', '.jpeg', '.png', '.bmp', '.webp', '.heic')
OUT_DIR_NAME = '处罚单'

FLOOR_PAT = re.compile(r'(地下[一二三]?层|[一二三四五六七八九十]+层|屋面|闷顶层|首层|机房层|屋顶层)')
BLDG_PAT = re.compile(
    r'(8\s*[-#]\s*[1-5])\s*[#号]?\s*(宿舍楼|楼)?'
    r'|(\d{1,2})\s*(?:#|号|＃)\s*(教学楼|综合楼|宿舍楼|楼)?'
    r'|(室外工程|连廊|西门|北围墙|南围墙|场内|生活区|办公区)')


def md5_of(path):
    return hashlib.md5(open(path, 'rb').read()).hexdigest()


def list_top_images(src):
    if not os.path.isdir(src):
        return []
    return [os.path.join(src, n) for n in sorted(os.listdir(src))
            if os.path.isfile(os.path.join(src, n))
            and os.path.splitext(n)[1].lower() in IMG_EXT]


def family_of(text):
    """按 penalty 词表判族，返回 (族名, 命中词)。未命中返回 (None, [])。"""
    kws = MV.load_keywords().get('penalty') or []
    hits = [w for w in kws if w in text]
    if not hits:
        return None, []
    hits.sort(key=len, reverse=True)
    fam = MV.penalty_family(hits) or {}
    return fam.get('family'), hits


def extract_bldg(text):
    m = BLDG_PAT.search(text)
    if not m:
        return ''
    if m.group(1):
        return m.group(1).replace(' ', '').replace('＃', '#')
    if m.group(3):
        return '%d#' % int(m.group(3))
    return m.group(5) or ''


def family_meta(fam):
    for name, words, clause, price, basis, manual in MV.PENALTY_FAMILIES:
        if name == fam:
            return {'clause': clause, 'unit_price': price, 'basis': basis,
                    'manual_clause_required': manual}
    return {'clause': None, 'unit_price': None, 'basis': '', 'manual_clause_required': True}


def merge_scan_meta(items, day_dir):
    """用 _处罚转办.json（match_verify 产出）按 md5 补全 bldg/floor。"""
    p = os.path.join(day_dir, '.process', '_处罚转办.json')
    if not os.path.exists(p):
        return items, False
    try:
        with open(p, encoding='utf-8') as f:
            m = json.load(f)
    except Exception:
        return items, False
    by_md5 = {it['md5']: it for it in (m.get('items') or []) if it.get('md5')}
    hit = False
    for it in items:
        src = by_md5.get(it['md5'])
        if not src:
            continue
        before = (it['bldg'], it['floor'])
        it['bldg'] = it['bldg'] or (src.get('bldg') or '')
        it['floor'] = it['floor'] or (src.get('floor') or '')
        if (it['bldg'], it['floor']) != before:
            hit = True
    return items, hit


def flag_duplicates(items):
    """同族同部位同描述 → 标 dup_of（疑似同一违规的多张证据，供人工择一）。"""
    seen = {}
    for i, it in enumerate(items, 1):
        key = (it['family'], it['bldg'], it['floor'], it['desc'])
        if key in seen:
            it['dup_of'] = seen[key]
            it['note'] = '疑似与第 %d 项同一违规（多张证据）' % seen[key]
        else:
            seen[key] = i
            it['dup_of'] = None
    return items


def aggregate(items):
    agg, order = {}, []
    for it in items:
        f = it['family']
        if f not in agg:
            agg[f] = {'family': f, 'count': 0, 'unit_price': it['unit_price'],
                      'basis': it['basis'], 'clause': it['clause'],
                      'manual_clause_required': it['manual_clause_required'],
                      'amount': None}
            order.append(f)
        agg[f]['count'] += 1
    for f in order:
        g = agg[f]
        if g['unit_price'] is not None:
            g['amount'] = round(g['unit_price'] * g['count'], 2)
    total = sum(g['amount'] for g in agg.values() if g['amount'] is not None)
    return [agg[f] for f in order], total, any(g['amount'] is None for g in agg.values())


def render_md(day, items, groups, total, locked, src_dir, action):
    L = ['# 处罚单图片明细 · %s' % day, '',
         '> 机制：自 `隐患图片/` 顶层按 `keywords/penalty.txt` 筛出符合处罚条件的图片，',
         '> **原文件名%s至 `处罚单/`**。描述取自文件名文本，未读图（C-23）。' % action, '',
         '## 一、汇总（按族）', '',
         '| 族 | 数量 | 计罚口径 | 建议条款 | 建议金额 |', '|---|---|---|---|---|']
    for g in groups:
        amt = '【待填】' if g['amount'] is None else '%.0f 元' % g['amount']
        cl = ('第 %s 条' % g['clause']) if g['clause'] not in (None, '【待填】') else '【待填】'
        L.append('| %s | %d | %s | %s | %s |' % (g['family'], g['count'], g['basis'] or '—', cl, amt))
    L.append('| **合计** | **%d** | — | — | **%.0f 元%s** |' % (
        sum(g['count'] for g in groups), total, '（另有【待填】项）' if locked else ''))
    L += ['', '## 二、逐项明细', '',
          '| # | 族 | 楼栋／部位 | 违规事实 | 文件名 | 条款 | 单价 | 建议金额 | 备注 |',
          '|---|---|---|---|---|---|---|---|---|']
    for i, it in enumerate(items, 1):
        cl = ('第 %s 条' % it['clause']) if it['clause'] not in (None, '【待填】') else '【待填】'
        pr = '【待填】' if it['unit_price'] is None else '%.0f 元/%s' % (
            it['unit_price'], (it['basis'] or '').replace('元/', '') or '项')
        amt = '【待填】' if it['unit_price'] is None else '%.0f 元' % it['unit_price']
        L.append('| %d | %s | %s %s | %s | %s | %s | %s | %s | %s |' % (
            i, it['family'], it['bldg'] or '【待填】', it['floor'], it['desc'],
            it['filename'], cl, pr, amt, it.get('note') or '—'))
    L += ['', '## 三、筛选与计数口径', '',
          '- 源目录：`%s`（仅顶层，不递归；子目录如「周检查-质量」不会被吸入）' % src_dir,
          '- 词表：`隐患图片映射插入/keywords/penalty.txt`（安全帽族 / 安全带族 / 多孔插板族）',
          '- 判定：文件名命中任一特征词即归入；**按文本判定，不读图**（C-23）',
          '- 处理：**%s**（原名不变）；未命中图片留在 `隐患图片/` 走隐患清单流程，不受影响' % action,
          '- 数量 = **图片张数**；一张图内含多人/多处的，须按现场实际人数人工核数后再乘单价',
          '- 安全帽 200 元/人（第26条）、安全带 500 元/处（第47条）；多孔插板细则无直对应条款，'
          '条款与单价由总监援引，一律【待填】', '',
          '## 四、【待填】清单', '']
    todo = []
    for g in groups:
        if g['amount'] is None:
            todo.append('%s：建议条款与单价未定（%d 项），须总监援引细则条款' % (g['family'], g['count']))
    L += (['- ' + t for t in todo] if todo else ['- 无'])
    L.append('')
    return '\n'.join(L)


def sync_transfer_json(day_dir, items):
    """移动后回写 _处罚转办.json 的 path → 新位置。

    必要性：监理处罚通知单/scripts/penalty_to_fine.py 读 _处罚转办.json 的 path 取图，
    图片移走后若不回写，出单脚本会「找不到照片」。回写前留 _处罚转办_归档前.json 备份。
    """
    p = os.path.join(day_dir, '.process', '_处罚转办.json')
    if not os.path.exists(p):
        return 0
    with open(p, encoding='utf-8') as f:
        data = json.load(f)
    by_md5 = {it['md5']: it for it in items if it.get('dst') and os.path.exists(it['dst'])}
    n = 0
    for it in (data.get('items') or []):
        new = by_md5.get(it.get('md5'))
        if not new:
            continue
        if it.get('path') != new['dst']:
            it.setdefault('path_original', it.get('path'))
            it['path'] = new['dst']
            it['archive_path'] = new['dst']
            n += 1
    if n:
        bak = os.path.join(day_dir, '.process', '_处罚转办_归档前.json')
        if not os.path.exists(bak):
            shutil.copy2(p, bak)
        data['archive_sync'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        with open(p, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('day_dir')
    ap.add_argument('--src', default=None, help='图片源目录（默认 <当日>/隐患图片）')
    ap.add_argument('--dry-run', action='store_true', help='只打印，不动文件')
    ap.add_argument('--copy', action='store_true', help='复制留源（默认移动）')
    args = ap.parse_args()

    day_dir = os.path.abspath(args.day_dir)
    if not os.path.isdir(day_dir):
        print('目录不存在: %s' % day_dir)
        return 2
    src_dir = os.path.abspath(args.src or os.path.join(day_dir, '隐患图片'))
    out_dir = os.path.join(day_dir, OUT_DIR_NAME)
    date_tag = os.path.basename(day_dir.rstrip('\\/'))
    action = '复制' if args.copy else '移动'

    pics = list_top_images(src_dir)
    print('[处罚单] 源目录图片 %d 张：%s' % (len(pics), src_dir))
    # 幂等重跑：已归档在 处罚单/ 内的图片一并纳入，仅重建明细，不再移动
    archived = list_top_images(out_dir) if os.path.isdir(out_dir) else []
    if archived:
        print('[处罚单] 已归档在 %s/ 的图片 %d 张（纳入明细，不重复移动）' % (OUT_DIR_NAME, len(archived)))
        pics = pics + [p for p in archived if p not in pics]
    if not pics:
        print('[处罚单] 源目录无图片，退出')
        return 0

    items = []
    for p in pics:
        name = os.path.basename(p)
        fam, hits = family_of(name)
        if not fam:
            continue
        stem = os.path.splitext(name)[0]
        meta = family_meta(fam)
        fm = FLOOR_PAT.search(name)
        items.append({
            'src': p, 'filename': name, 'md5': md5_of(p),
            'family': fam, 'hits': hits,
            'bldg': extract_bldg(name), 'floor': fm.group(1) if fm else '',
            'desc': stem, 'note': '',
            'clause': str(meta['clause']) if meta['clause'] else '【待填】',
            'unit_price': meta['unit_price'], 'basis': meta['basis'],
            'manual_clause_required': meta['manual_clause_required'],
        })

    if not items:
        print('[处罚单] 隐患图片中无符合处罚条件（安全帽/安全带/多孔插板）的图片')
        return 0

    items, used_match = merge_scan_meta(items, day_dir)
    items = flag_duplicates(items)

    if not os.path.isdir(out_dir) and not args.dry_run:
        os.makedirs(out_dir, exist_ok=True)

    moved = skipped = 0
    for it in items:
        dst = os.path.join(out_dir, it['filename'])
        it['dst'] = dst
        if args.dry_run:
            print('  [dry] %s  →  %s/' % (it['filename'], OUT_DIR_NAME))
            continue
        if os.path.exists(dst):
            if md5_of(dst) == it['md5']:
                # 目标已在位：按「移动」语义把源副本清掉（同一文件两处不应并存）
                if not args.copy and os.path.exists(it['src']) and os.path.abspath(it['src']) != os.path.abspath(dst):
                    os.remove(it['src'])
                skipped += 1
                continue
            base, ext = os.path.splitext(it['filename'])
            dst = os.path.join(out_dir, '%s_dup%d%s' % (base, skipped + 1, ext))
            it['dst'] = dst
        if os.path.abspath(it['src']) == os.path.abspath(dst):
            skipped += 1
            continue
        if args.copy:
            shutil.copy2(it['src'], dst)
        else:
            shutil.move(it['src'], dst)
        moved += 1

    groups, total, locked = aggregate(items)
    print('[处罚单] 命中 %d 张 ｜ %s %d ｜ 已存在跳过 %d ｜ 部位补全=%s'
          % (len(items), action, moved, skipped, '是' if used_match else '否'))
    for g in groups:
        amt = '【待填】' if g['amount'] is None else '%.0f 元' % g['amount']
        print('  %-6s %2d 张  %s  金额 %s' % (g['family'], g['count'], g['basis'] or '-', amt))
    print('  合计 %d 张 ｜ 可确定金额 %.0f 元%s'
          % (sum(g['count'] for g in groups), total, '（另有【待填】项）' if locked else ''))

    if args.dry_run:
        print('[处罚单] dry-run，未动文件')
        return 0

    payload = {
        'generated': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'day': date_tag,
        'rule': '2026-10-30 张谦裁定：安全帽/安全带/违规插座 自隐患图片筛选后原样%s至 处罚单/' % action,
        'action': 'copy' if args.copy else 'move',
        'src_dir': src_dir,
        'out_dir': out_dir,
        'count': len(items),
        'total_amount': total,
        'amount_locked': locked,
        'groups': groups,
        'items': items,
    }
    with open(os.path.join(out_dir, '处罚单明细.json'), 'w', encoding='utf-8') as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    with open(os.path.join(out_dir, '处罚单明细.md'), 'w', encoding='utf-8') as f:
        f.write(render_md(date_tag, items, groups, total, locked, src_dir, action))
    n_sync = sync_transfer_json(day_dir, items)
    if n_sync:
        print('[处罚单] 回写 _处罚转办.json 路径 %d 条（备份 _处罚转办_归档前.json）' % n_sync)
    print('[处罚单] 明细 -> %s' % os.path.join(out_dir, '处罚单明细.md'))
    return 0


if __name__ == '__main__':
    sys.exit(main())
