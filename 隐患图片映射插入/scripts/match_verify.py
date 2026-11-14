#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
隐患图片映射插入 · Step2 匹配 + 安全校验

输入：scan_pics.py 输出的 _scan.json
职责：
  1. 为每张图片锁定目标 (块, 行)：**纯文件名文本**（禁读图，见 §0启动契约.md 判例 C-23）
  2. 安全校验：L0 问题性质（直接处罚拦截 / 质量类拦截）/ L1 楼栋归属 / L2 楼层一致 / L3 关键字印证
  3. 输出 _match.json（可插入项）+ _待补全.json（冲突/无法定位项）+ _处罚转办.json（直接处罚项）

L0 词表：keywords/ 目录四文件（penalty / quality_strong / quality_weak / safety），
         本地可复用可自增，改动后跑 check_keywords.py 复核防混杂。

L0 判定优先级（2026-10-30 张谦裁定新增 penalty）：
    penalty > quality_strong > quality_weak > safety > unknown
    命中 penalty → **不进清单**（不立行、不填整改要求、不插 col5），
                    单独落 _处罚转办.json，交 监理处罚通知单 skill 出单（仅照片+文字描述）。

用法：
    python match_verify.py --scan <workdir>/_scan.json [--workdir DIR] [--keywords DIR]
输出：
    <workdir>/_match.json, <workdir>/_待补全.json, <workdir>/_处罚转办.json
"""
import argparse
import json
import os
import re
from datetime import datetime

# 隐患问题关键词（L3 关键字印证用；命中任一即认为图片与行内容相关）
HAZARD_KEYWORDS = [
    '防护', '栏杆', '围挡', '临边', '洞口', '电梯井', '脚手架', '架体',
    '电缆', '电线', '线缆', '绝缘', '电箱', '配电箱', '拖地', '接地',
    '垃圾', '杂物', '材料', '积水', '截水', '防汛', '沙袋', '淹水',
    '安全帽', '未戴', '未系', '缺失', '缺少', '破损', '破坏', '损坏',
    '堆放', '堆积', '堵塞', '占用', '未封闭', '敞开',
    '兜网', '安全网', '木梯', '模板', '方木', '楼梯间', '通道',
    '植筋', '压顶', '窗台', '砌筑', '水泥', '搅拌池', '钢筋', '弯曲机',
    '外架', '屋面', '基坑', '地下室',
]

# 直接处罚类「族」映射（2026-10-30 张谦裁定）
# 词表见 keywords/penalty.txt；条款与单价来源 = 监理处罚通知单/SKILL.md「处罚条款来源」
# manual_clause_required=True → 细则无直接对应条款，条款/金额由总监援引，一律留【待填】
PENALTY_FAMILIES = [
    # (族名, 该族命中词, 建议条款号, 建议单价(元), 计罚口径, 是否需人工援引条款)
    ('安全帽', {'安全帽', '未戴安全帽', '未佩戴安全帽', '不戴安全帽', '帽带未系', '帽带未扣'},
     '26', 200.0, '元/人', False),
    ('安全带', {'安全带', '未系安全带', '未佩戴安全带', '未挂安全带'},
     '47', 500.0, '元/处', False),
    ('多孔插板', {'多孔插板', '插排', '排插', '拖线板', '多孔插座'},
     None, None, '', True),
]

# L0 词表缓存（加载 keywords/ 目录四文件）
_L0_CACHE = None


def load_keywords(kw_dir: str = None) -> dict:
    """加载 L0 词表。返回 {penalty/strong/weak/safety: [...]}。"""
    global _L0_CACHE
    if _L0_CACHE is not None:
        return _L0_CACHE
    if kw_dir is None:
        kw_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'keywords')
    kw_dir = os.path.abspath(kw_dir)
    result = {'penalty': [], 'strong': [], 'weak': [], 'safety': []}
    mapping = {
        'penalty.txt': 'penalty',
        'quality_strong.txt': 'strong',
        'quality_weak.txt': 'weak',
        'safety.txt': 'safety',
    }
    for fn, key in mapping.items():
        path = os.path.join(kw_dir, fn)
        if not os.path.exists(path):
            continue
        with open(path, 'r', encoding='utf-8') as f:
            result[key] = [ln.strip() for ln in f
                           if ln.strip() and not ln.startswith('#')]
    _L0_CACHE = result
    return result


def penalty_family(hits) -> dict:
    """按命中词定族。长词优先定族，其余命中并入 all_hits 供人工辨识。"""
    fam = None
    for name, words, clause, price, basis, manual in PENALTY_FAMILIES:
        if set(hits) & words:
            fam = {'family': name, 'clause': clause, 'amount': price,
                   'basis': basis, 'manual_clause_required': manual}
            break
    return fam


def l0_classify(pic) -> dict:
    """
    L0 问题性质校验：判断图片描述的隐患是否属安全类。
    返回 {level: 'penalty'|'safe'|'quality_strong'|'quality_weak'|'unknown', hits: [...]}
    penalty 为最高优先级：安全帽 / 安全带 / 多孔插板 → 直接处罚，不进清单。
    """
    kw = pic.get('kw') or ''
    kws = load_keywords()
    penalty_hits = [w for w in kws['penalty'] if w in kw]
    strong_hits = [w for w in kws['strong'] if w in kw]
    weak_hits = [w for w in kws['weak'] if w in kw]
    safety_hits = [w for w in kws['safety'] if w in kw]

    # 直接处罚类最高优先级（2026-10-30 裁定：不再列入隐患整改）
    if penalty_hits:
        # 长词优先：定族用最长命中词，避免「安全带」被「安全帽」类误并
        penalty_hits.sort(key=len, reverse=True)
        return {'level': 'penalty', 'hits': penalty_hits}
    # 强拦截优先
    if strong_hits:
        return {'level': 'quality_strong', 'hits': strong_hits}
    # 弱拦截次之（与安全词共存时仍按弱拦截人工确认，防质量图混入）
    if weak_hits:
        return {'level': 'quality_weak', 'hits': weak_hits}
    if safety_hits:
        return {'level': 'safe', 'hits': safety_hits}
    return {'level': 'unknown', 'hits': []}


def load_scan(scan_path: str) -> dict:
    with open(scan_path, 'r', encoding='utf-8') as f:
        return json.load(f)


def floor_token(part: str) -> str:
    """从行部位提取楼层 token（'五层'/'地下室'/'屋面' 等），无则 ''。"""
    if not part:
        return ''
    m = re.search(r'(负|地下|地下一)?([一二三四五六七八九十百千万]{1,5}|\d{1,2})\s*(层|F|楼层)', part)
    if m:
        prefix = m.group(1) or ''
        num = m.group(2)
        return prefix + num + '层'
    for k in ['地下室', '屋面', '基坑', '外架作业面']:
        if k in part:
            return k
    return ''


def kw_hits(kw: str, content: str) -> list:
    """L3：图片关键字在行内容中命中的隐患关键词。"""
    if not kw:
        return []
    hits = []
    for k in HAZARD_KEYWORDS:
        if k in kw and k in content:
            hits.append(k)
    # 兜底：图片 kw 的任意 2 字子串出现在内容中
    if not hits and len(kw) >= 2:
        for i in range(len(kw) - 1):
            gram = kw[i:i + 2]
            if gram in content:
                hits.append(gram)
                break
    return hits


def verify_levels(pic, block, row) -> dict:
    """
    三级校验。返回 {pass: bool, L1: (bool,msg), L2: (bool,msg), L3: (bool,msg)}。
    """
    checks = {}
    # L1 楼栋归属：图片楼栋 ∈ 块归一化楼栋
    if pic['bldg'] and block['bldg']:
        ok = pic['bldg'] == block['bldg']
        checks['L1'] = (ok, f'图片楼栋={pic["bldg"]} vs 块楼栋={block["bldg"]}')
    else:
        checks['L1'] = (True, f'楼栋信息缺失，跳过 L1（图片={pic["bldg"] or "?"} 块={block["bldg"] or "?"}）')

    # L2 楼层一致
    pic_floor = pic.get('floor') or ''
    row_floor = floor_token(row.get('part') or '')
    if pic_floor and row_floor:
        ok = pic_floor == row_floor
        checks['L2'] = (ok, f'图片楼层={pic_floor} vs 行部位楼层={row_floor}')
    else:
        checks['L2'] = (True, f'楼层信息不全，跳过 L2（图片={pic_floor or "?"} 行={row_floor or "?"}）')

    # L3 关键字印证
    # 空行（无既有部位/内容）是块内可用槽位，无印证对象 → 跳过 L3。
    # 若不跳过，空行必然零命中 → 落入 verify_fail，而 insert_pics 只处理
    # no_free_row/no_block 两种待补全原因，该图会被**静默丢弃**（2026-10-06 定点修复）。
    row_blank = not (row.get('part') or '').strip() and not (row.get('content') or '').strip()
    if row_blank:
        checks['L3'] = (True, '候选行为空行槽位，跳过 L3（无既有内容可印证）')
    else:
        hits = kw_hits(pic.get('kw') or '', (row.get('content') or '') + (row.get('part') or ''))
        checks['L3'] = (len(hits) > 0, f'关键字命中={hits or "无"}（kw={pic.get("kw") or "?"}）')

    passed = all(v[0] for v in checks.values())
    return {'pass': passed, 'checks': checks}


def find_candidates(pic, blocks):
    """按匹配优先级返回候选 (block_idx, row_idx) 列表。"""
    cands = []
    bldg = pic['bldg']
    if not bldg:
        return cands
    for bi, blk in enumerate(blocks):
        if blk['bldg'] != bldg:
            continue
        for ri, row in enumerate(blk['rows']):
            # 只考虑尚未插图的行（col3 无图）
            if row.get('col3_has_img'):
                continue
            # row_idx 用「真实表行索引」（row['row']），非 enumerate 序号（0=表头）
            cands.append((bi, row['row'], row))
    # 排序：优先楼层匹配
    pic_floor = pic.get('floor') or ''
    def sort_key(c):
        _, _, row = c
        if pic_floor:
            rf = floor_token(row.get('part') or '')
            if rf == pic_floor:
                return (0,)
            if not rf:
                return (1,)
            return (2,)
        return (1,)
    cands.sort(key=sort_key)
    return [(c[0], c[1]) for c in cands]


def row_by_real_idx(blk, real_idx):
    """按「真实表行索引」反查行字典。

    find_candidates 返回的第二个元素是 row['row']（真实表行索引，表头=0），
    而 blk['rows'] 是「从表头之后开始」的列表（下标 j ↔ 表行 j+1）。
    二者不可混用，否则整体错位一行、末行必 IndexError（2026-10-06 定点修复）。
    """
    for _r in blk.get('rows', []):
        if _r.get('row') == real_idx:
            return _r
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--scan', required=True, help='_scan.json 路径')
    ap.add_argument('--workdir', '-w', default=None, help='中转目录（默认从 scan 路径推断）')
    ap.add_argument('--keywords', default=None, help='L0 词表目录（默认 skill 的 keywords/）')
    ap.add_argument('--out-match', default=None, help='输出 _match.json 路径')
    ap.add_argument('--out-pending', default=None, help='输出 _待补全.json 路径')
    ap.add_argument('--out-match-after', default=None, help='输出 _match_after.json 路径（整改后图配对）')
    ap.add_argument('--out-penalty', default=None, help='输出 _处罚转办.json 路径（直接处罚类）')
    args = ap.parse_args()

    # 指定词表目录则强制重载
    if args.keywords:
        global _L0_CACHE
        _L0_CACHE = None
        _kw_dir_override = os.path.abspath(args.keywords)
        load_keywords(_kw_dir_override)

    data = load_scan(args.scan)
    workdir = args.workdir or os.path.dirname(os.path.abspath(args.scan))
    os.makedirs(workdir, exist_ok=True)
    out_match = args.out_match or os.path.join(workdir, '_match.json')
    out_pending = args.out_pending or os.path.join(workdir, '_待补全.json')

    blocks = data['template']['blocks']
    pics = data['pics']['pics']

    matched = []
    pending = []
    penalty_items = []   # 直接处罚类（安全帽/安全带/多孔插板）→ 不进清单，转处罚转办
    used_rows = set()  # 每张图只占一行
    after_pics = []   # 整改后图（_闭合）单独收集，次轮配对
    matched_index = {}  # (bldg, stem_key) → (bi, ri) 原图落点索引（同名配对用）

    for pic in pics:
        # 整改后图（_闭合）：跳过本轮 col3 匹配，留次轮配对 col5
        if pic.get('is_after'):
            after_pics.append(pic)
            continue
        # 0. L0 问题性质校验——最高优先级
        #    0a. 直接处罚类（安全帽/安全带/多孔插板）：不进清单、不进待补全，转处罚转办
        l0 = l0_classify(pic)
        if l0['level'] == 'penalty':
            fam = penalty_family(l0['hits']) or {}
            stem = re.sub(r'\.(jpg|jpeg|png|bmp|heic)$', '',
                          pic.get('filename') or '', flags=re.I)
            stem = re.sub(r'[_\-\s]*(闭环|闭合)$', '', stem)
            penalty_items.append({
                'filename': pic.get('filename'),
                'path': pic.get('path'),
                'md5': pic.get('md5'),
                'bldg': pic.get('bldg') or '',
                'floor': pic.get('floor') or '',
                'kw': pic.get('kw') or '',
                'desc': stem,               # 文字描述 = 文件名文本（禁读图，C-23）
                'hits': l0['hits'],
                'family': fam.get('family'),
                'suggest_clause': fam.get('clause') or '【待填】',
                'suggest_amount': fam.get('amount'),
                'amount_basis': fam.get('basis') or '',
                'manual_clause_required': bool(fam.get('manual_clause_required', True)),
            })
            continue
        #    0b. 质量类拦截
        if l0['level'] == 'quality_strong':
            pending.append({
                'pic': pic,
                'reason': 'l0_quality_strong',
                'msg': '疑似质量问题（命中强拦截词 %s），不属于安全隐患，禁止插入' % l0['hits'],
            })
            continue
        if l0['level'] == 'quality_weak':
            pending.append({
                'pic': pic,
                'reason': 'l0_quality_weak',
                'msg': '疑似质量问题（命中弱拦截词 %s），需人工确认是否为安全隐患' % l0['hits'],
            })
            continue
        # 1. 多楼栋歧义 → 待补全
        if pic.get('multi_bldg'):
            pending.append({
                'pic': pic,
                'reason': 'multi_bldg',
                'msg': f'文件名含多个楼栋 {pic["bldg_tokens"]}，无法自动定位',
            })
            continue

        # 2. 无楼栋 → 直接待补全（禁读图，无 OCR 兜底；唯一真源 §0 C-23）
        if not pic['bldg']:
            pending.append({
                'pic': pic,
                'reason': 'no_bldg',
                'msg': '文件名未识别楼栋，需人工指定（禁读图）',
            })
            continue

        # 3. 找候选（同楼栋未插图行）
        cands = find_candidates(pic, blocks)
        if not cands:
            # 该楼栋无候选行：可能是「无对应块」或「块内行已全插图」
            blocks_with_bldg = [b for b in blocks if b['bldg'] == pic['bldg']]
            if not blocks_with_bldg:
                pending.append({
                    'pic': pic,
                    'reason': 'no_block',
                    'msg': f'楼栋 {pic["bldg"]} 无对应明细块，需新增整表',
                })
            else:
                pending.append({
                    'pic': pic,
                    'reason': 'no_free_row',
                    'msg': f'楼栋 {pic["bldg"]} 无未插图行，需新增行',
                })
            continue

        # 4. 逐个候选跑三级校验，取第一个通过的
        chosen = None
        tested = 0
        for bi, ri in cands:
            if (bi, ri) in used_rows:
                continue
            blk = blocks[bi]
            row = row_by_real_idx(blk, ri)
            if row is None:
                continue
            tested += 1
            v = verify_levels(pic, blk, row)
            if v['pass']:
                chosen = (bi, ri, v)
                break
        if chosen is None:
            if tested == 0:
                # 候选行全部已被本批次其它图占用 → 语义等同「无空闲行」，
                # 须归 no_free_row 交 insert 走新增行；若误报 verify_fail 会被静默丢弃。
                pending.append({
                    'pic': pic,
                    'reason': 'no_free_row',
                    'msg': f'楼栋 {pic["bldg"]} 候选行已被本批次占用，需新增行',
                })
                continue
            # 全部候选未过校验
            first_blk = blocks[cands[0][0]]
            first_row = row_by_real_idx(first_blk, cands[0][1]) or {}
            v = verify_levels(pic, first_blk, first_row)
            pending.append({
                'pic': pic,
                'reason': 'verify_fail',
                'msg': f'候选行未通过三级校验（首个候选：{first_blk["block_name"]} 行{first_row.get("part")}）',
                'checks': v['checks'],
            })
            continue

        bi, ri, v = chosen
        used_rows.add((bi, ri))
        matched.append({
            'pic': pic,
            'block_idx': bi,
            'row_idx': ri,
            'block_name': blocks[bi]['block_name'],
            'checks': v['checks'],
        })
        # 建原图落点索引（同名配对用）
        if pic.get('stem_key'):
            matched_index[(pic['bldg'], pic['stem_key'])] = (bi, ri)

    with open(out_match, 'w', encoding='utf-8') as f:
        json.dump({'items': matched}, f, ensure_ascii=False, indent=2)
    with open(out_pending, 'w', encoding='utf-8') as f:
        json.dump(pending, f, ensure_ascii=False, indent=2)

    # ---- 直接处罚类转办产物（2026-10-30 张谦裁定）----
    # 清单侧零出现；处罚侧只呈现照片 + 文字描述，不写整改要求。
    out_penalty = args.out_penalty or os.path.join(workdir, '_处罚转办.json')
    fam_count = {}
    for it in penalty_items:
        fam_count[it['family'] or '未归类'] = fam_count.get(it['family'] or '未归类', 0) + 1
    with open(out_penalty, 'w', encoding='utf-8') as f:
        json.dump({
            'generated': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'scan': os.path.abspath(args.scan),
            'rule': 'penalty_direct · 2026-10-30 张谦裁定（不追溯历史清单，仅当日生效）',
            'count': len(penalty_items),
            'families': fam_count,
            'items': penalty_items,
        }, f, ensure_ascii=False, indent=2)
    print(f'[match_verify] 直接处罚类（不进清单）: {len(penalty_items)} 张 '
          f'{fam_count if fam_count else ""}')
    for it in penalty_items:
        tag = '【条款待援引】' if it['manual_clause_required'] else \
            f"建议第{it['suggest_clause']}条 {it['suggest_amount']:.0f}{it['amount_basis']}"
        print(f'  ⚡ {it["filename"]} → {it["family"]} {tag}')

    # ---- 次轮：整改后图（_闭合）配对 col5 ----
    # 方式B 序号配对：seq_num 非空 → 该楼块内扫 col0 序号==seq
    # 方式A 同名配对：查原图落点索引 matched_index[(bldg, stem_key)]
    matched_after = []
    pending_after = []
    for pic in after_pics:
        bldg = pic['bldg']
        stem_key = pic.get('stem_key') or ''
        seq_num = pic.get('seq_num')
        blks = [b for b in blocks if b['bldg'] == bldg]
        target = None
        pair_type = None
        if not bldg or not blks:
            pending_after.append({'pic': pic, 'reason': 'after_no_bldg',
                                  'msg': f'整改图楼栋未识别或无对应块（{pic["filename"]}）'})
            continue
        # 方式B 优先：序号配对
        if seq_num is not None:
            found = None
            for b in blks:
                for row in b['rows']:
                    # row['seq'] 来自 col0 序号；row['row'] 为真实表行索引
                    try:
                        if str(int(row.get('seq') or 0)) == str(seq_num):
                            found = (b, row['row'])
                            break
                    except (ValueError, TypeError):
                        continue
                if found:
                    break
            if found:
                b, row_idx = found
                target = (blocks.index(b), row_idx)
                pair_type = 'seq'
            else:
                pending_after.append({'pic': pic, 'reason': 'after_seq_oob',
                                      'msg': f'楼栋 {bldg} 无序号 {seq_num} 的行（{pic["filename"]}），需人工核对'})
                continue
        # 方式A：同名配对
        else:
            hit = matched_index.get((bldg, stem_key))
            if hit is None:
                # 回退：该楼栋内找 col3 有图 且 内容/部位 含 stem_key 关键词 的行
                # （原图可能来自模板已有行而非本次 matched）
                fallback = None
                for b in blks:
                    for row in b['rows']:
                        if not row.get('col3_has_img'):
                            continue
                        hay = (row.get('content') or '') + (row.get('part') or '')
                        # stem_key 去尾数字后作关键词匹配（同名通常含问题描述）
                        key_kw = re.sub(r'\d+$', '', stem_key)
                        if key_kw and key_kw in hay:
                            fallback = (blocks.index(b), row['row'])
                            break
                    if fallback:
                        break
                if fallback is None:
                    pending_after.append({'pic': pic, 'reason': 'after_origin_missing',
                                          'msg': f'同名原图未找到（{stem_key}，楼栋 {bldg}），需人工确认'})
                    continue
                hit = fallback
            target = hit
            pair_type = 'same_name'
        bi, ri = target
        matched_after.append({
            'pic': pic,
            'block_idx': bi,
            'row_idx': ri,
            'block_name': blocks[bi]['block_name'],
            'col': 5,
            'pair_type': pair_type,
            'seq_num': seq_num,
            'need_manual_verify': pair_type == 'seq',
            'checks': {'note': '整改后图配对 col5'},
        })

    out_match_after = args.out_match_after or os.path.join(workdir, '_match_after.json')
    with open(out_match_after, 'w', encoding='utf-8') as f:
        json.dump({'items': matched_after, 'pending': pending_after}, f, ensure_ascii=False, indent=2)
    print(f'[match_verify] 整改后图: 配对 {len(matched_after)} 张（col5），待处理 {len(pending_after)} 张')
    for m in matched_after:
        tag = '（序号配对，需人工核对）' if m['need_manual_verify'] else ''
        print(f'  ✓ {m["pic"]["filename"]} → {m["block_name"]} 行{m["row_idx"]} col5 [{m["pair_type"]}]{tag}')
    for p in pending_after:
        print(f'  ✗ {p["pic"]["filename"]} [{p["reason"]}] {p["msg"]}')
    print(f'[match_verify] 输出: {out_match} / {out_pending} / {out_match_after} / {out_penalty}')


if __name__ == '__main__':
    main()
