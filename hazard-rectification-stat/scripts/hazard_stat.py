#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患巡查整改销项清单 一次性统计（只读，不改源文件）。

合并原 extract.py 与 build_building_report.py：单次解析 docx，输出单个 JSON，
内含原聚合结果 + 预生成的「各楼栋安全隐患情况」段落文本（building_report 字段）。
模型据此组装汇报，section 三 直接复制 building_report 字段，零方差、符合汇报约束。

用法:
  python stat.py <清单.docx> [--date YYYY-MM-DD]
  --date 省略时从文件名解析（如 8.02 -> 2026-08-02）。
"""
import argparse, re, json, sys, os, datetime
from collections import Counter
from docx import Document

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import extract as E  # 复用解析函数：Document/get_blocks/cell_text/cell_has_image/parse_deadline/parse_date_from_filename


def strip_deadline(text):
    """剔除隐患内容中的『完成时限/整改时限...』后缀，仅留隐患描述。"""
    parts = re.split(r'(?:完成时限|整改时限|要求完成时间|完成时间)[:：]?', text)
    return parts[0].strip(' 。、，；')


# 风险类型规范词汇（按优先级匹配，先命中者归类；覆盖全部隐患用于"主要风险类型"枚举）
RISK_CATS = [
    ("临边防护及高处坠落", ["临边", "洞口", "高处作业", "防坠", "坠落", "安全带", "兜网",
                          "楼梯口", "电梯井", "采光井", "阳台", "攀爬", "防护缺失", "防护不到位",
                          "防护未", "防护棚", "防护栏", "护栏", "栏杆"]),
    # 2026-10-11 修正：原词表含裸词「机械」，导致「加工设备无防护罩」（机械伤害）
    # 被误归入本类（先命中优先）。裸词「机械」已删除，只保留真正的起重/脚手架类词。
    ("起重机械及脚手架", ["脚手架", "验收", "挂牌", "起重", "塔吊", "吊篮", "卸料平台"]),
    # 2026-10-11 补充：「防护罩」显式归入本类（设备防护装置缺失 = 机械伤害）。
    ("设备及安全装置", ["压力表", "油污", "施工电梯", "安全装置", "防护装置", "防护罩",
                       "设备", "维护", "保养", "失效", "故障"]),
    ("临时用电及触电", ["用电", "电箱", "配电", "电缆", "电线", "触电", "漏电", "架空", "拖地",
                      "电气", "开关箱", "接地", "接零"]),
    # 2026-10-11 补充：「火灾／抽烟／动火」显式归入消防类（原仅靠「易燃」「消防」，
    # 导致「违规抽烟，存在火灾…风险」无词命中而落入「其他」，被汇报句尾「等」掩盖）。
    ("文明施工及消防", ["文明施工", "垃圾", "杂物", "消防", "易燃", "火灾", "抽烟", "动火", "明火",
                      "材料堆放", "扬尘", "通道", "裸土", "覆盖", "积水", "泥浆", "堆放"]),
]
RISK_DISPLAY = {
    "临边防护及高处坠落": "临边防护缺失、高处作业防坠措施不到位",
    "起重机械及脚手架": "脚手架及起重机械未规范验收投用",
    # 2026-10-11 修正：原「设备及安全装置损坏、维护保养不良」不能覆盖
    # 「加工设备无防护罩」这类防护装置缺失情形；改为涵盖「缺失 + 保养不良」。
    "设备及安全装置": "设备防护装置缺失、安全装置维护保养不良",
    "临时用电及触电": "临时用电触电风险",
    # 2026-10-11 修正：原「现场文明施工不规范」未点出消防，
    # 而本类含「违规抽烟/火灾」等消防隐患，改为涵盖文明施工与消防。
    "文明施工及消防": "现场文明施工及消防管理不到位",
    "其他": "其他安全隐患",
}


def classify_risk(text):
    """按关键字将隐患归入规范风险类别；无命中归'其他'。"""
    t = (text or '').lower()
    for cat, kws in RISK_CATS:
        for kw in kws:
            if kw in t:
                return cat
    return "其他"


def paragraph_for(building, rows_in_building):
    """生成单栋楼隐患段落（与 build_building_report.py 完全一致）。"""
    total = len(rows_in_building)
    done = sum(1 for r in rows_in_building if r['status'] == '已整改')
    undone = total - done
    unrec = [r for r in rows_in_building if r['status'] == '未整改']

    if undone == 0:
        return f"【{building}】本栋共排查隐患 {total} 项，已全部闭环。"

    lines = []
    head = f"【{building}】本栋共排查隐患 {total} 项，已闭环 {done} 项、未整改 {undone} 项"
    if done == 0:
        head += "，本栋零整改、须重点督办"
    head += "。"
    lines.append(head)

    def seq_key(r):
        s = r['seq']
        return (0, int(s)) if re.match(r'^\d+$', s) else (1, 0)
    for r in sorted(unrec, key=seq_key):
        part = re.sub(r'\s+', ' ', r['part'] or '部位未填').strip()
        desc = re.sub(r'\s+', ' ', strip_deadline(r['content']) or '隐患内容未填').strip()
        due = r['due']
        if due == '已逾期':
            tag = '已逾期、须立即督办'
        elif due == '未到期':
            tag = '未到期、限期整改'
        else:
            tag = '期限待补全、须补填时限'
        lines.append(f"　· {r['seq']} {part}：{desc}，{tag}。")
    return "\n".join(lines)


def analyze(docx, today):
    """单次解析，返回全部行（与 extract.py / build_building_report.py 判定逻辑一致）。"""
    doc = E.Document(docx)
    blocks = E.get_blocks(doc)
    rows = []
    for b in blocks:
        bname = b['b']
        table = b['t']
        # 表头动态检测：第0行首格为表头关键字(序号/隐患部位)才跳过，
        # 否则第0行即为数据行(部分楼栋表无表头)，避免漏计首条隐患。
        start = 0
        if table.rows:
            h0 = E.cell_text(table.rows[0].cells[0]).strip() if len(table.rows[0].cells) >= 1 else ''
            if h0 == '序号' or '序号' in h0 or '隐患部位' in h0:
                start = 1
        for ri in range(start, len(table.rows)):
            cs = table.rows[ri].cells
            if len(cs) < 6:
                continue
            seq = E.cell_text(cs[0])
            if not (re.match(r'^\d+$', seq) or seq in ('', '—', '-')):
                continue
            content = E.cell_text(cs[2])
            part = E.cell_text(cs[1])
            status = '已整改' if E.cell_has_image(cs[5]) else '未整改'
            dl = E.parse_deadline(content)
            # 文字时限兜底（2026-08-12 张谦确认）：模板用「待复工后立即整改/立即整改」等文字时限，
            # 统一映射为 今日+2天（即 完成时限=基准日+2，如 8.12 → 2026.08.14前）
            if dl is None and ('时限' in content or '时间' in content):
                if any(k in content for k in ('立即', '复工', '整改')):
                    dl = today + datetime.timedelta(days=2)
            if status == '已整改':
                src = '已整改'
            elif dl is None:
                src = '待补全'
            elif dl == today + datetime.timedelta(days=2):
                src = '本日新发现'
            elif dl <= today + datetime.timedelta(days=1):
                src = '前期遗留'
            else:
                src = '其他'
            due = None
            if status == '未整改' and dl is not None:
                due = '已逾期' if dl < today else '未到期'
            rows.append({
                'building': bname, 'seq': seq or '—', 'part': part,
                'content': content, 'status': status,
                'deadline': dl.isoformat() if dl else None,
                'src': src, 'due': due,
            })
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--date', default=None, help='今日 YYYY-MM-DD，默认从文件名解析')
    ap.add_argument('--out', default=None, help='JSON 输出路径；省略则默认 <docx父目录>/.process/hazard_stat_<date>.json')
    ap.add_argument('--skip-guard', action='store_true',
                    help='跳过阶段护栏（跨日去重前置检查），仅当确认清单已去重时使用')
    args = ap.parse_args()

    # 阶段护栏（2026-08-15）：统计前必须已跨日去重
    if not args.skip_guard:
        sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                                        '..', '隐患图片映射插入', 'scripts'))
        try:
            import state as ST
            ok, msg = ST.check_cover_prerequisite(args.docx)
            if not ok:
                print('[hazard_stat] ⚠ 阶段护栏拦截: %s' % msg)
                print('[hazard_stat] 提示: 新流程中跨日去重在统计汇报前执行；'
                      '请先运行 hazard_crossday_dedup.py 完成去重（写 dedup_done 标记），'
                      '或确认清单已手动去重后加 --skip-guard 强制继续。')
                sys.exit(1)
        except ImportError:
            pass  # 无 state 模块时护栏降级为提示（不阻断）

    today = (datetime.date.fromisoformat(args.date) if args.date
             else E.parse_date_from_filename(args.docx))
    rows = analyze(args.docx, today)

    total = len(rows)
    done = sum(1 for r in rows if r['status'] == '已整改')
    undone = total - done
    by_building = {}
    for r in rows:
        b = by_building.setdefault(r['building'], {'total': 0, 'done': 0, 'undone': 0})
        b['total'] += 1
        if r['status'] == '已整改':
            b['done'] += 1
        else:
            b['undone'] += 1
    un = [r for r in rows if r['status'] == '未整改']
    overdue = sum(1 for r in un if r['due'] == '已逾期')
    notdue = sum(1 for r in un if r['due'] == '未到期')
    miss = sum(1 for r in rows if r['src'] == '待补全')
    building_unrec = {}
    for r in un:
        building_unrec.setdefault(r['building'], []).append({
            'seq': r['seq'], 'part': r['part'], 'content': r['content'],
            'due': r['due'], 'deadline': r['deadline'], 'src': r['src'],
        })

    # 本日新发现（当日发现口径，含当日已闭环项，与封面「当日发现」一致）：
    # 完成时限 = 基准日+2 的全部行（2026-08-21 修复：原仅统计未整改项，漏算当日闭环新发现）
    new_found = 0
    new_by_building = {}
    new_deadline = today + datetime.timedelta(days=2)
    for r in rows:
        if r['deadline'] == new_deadline.isoformat():
            new_found += 1
            new_by_building[r['building']] = new_by_building.get(r['building'], 0) + 1

    # 楼栋顺序按文档出现顺序
    order = []
    for r in rows:
        if r['building'] not in order:
            order.append(r['building'])
    grouped = {}
    for r in rows:
        grouped.setdefault(r['building'], []).append(r)

    building_report = "# 各楼栋安全隐患情况｜统计基准日：%s" % today.isoformat()
    for b in order:
        building_report += "\n\n" + paragraph_for(b, grouped[b])  # 与旧脚本一致：标题后留空行

    # 风险类型动态分类：覆盖全部隐患，关键字匹配→规范类别→按项数降序→映射展示短语
    risk_counter = Counter()
    for r in rows:
        risk_counter[classify_risk(strip_deadline(r['content']))] += 1
    risk_types = []
    for cat, cnt in risk_counter.most_common():
        risk_types.append({'cat': cat, 'count': cnt, 'display': RISK_DISPLAY.get(cat, cat)})
    # 展示串仅枚举真实风险类别，'其他'为诊断项不进入汇报句式；尾部「等」由汇报模板统一添加
    shown = [d for d in risk_types if d['cat'] != '其他']
    risk_types_display = '、'.join(d['display'] for d in shown)

    out = {
        'today': today.isoformat(),
        'total': total, 'done': done, 'undone': undone,
        'done_pct': round(done / total * 100, 1) if total else 0,
        'by_building': by_building,
        'undone_overdue': overdue, 'undone_notdue': notdue,
        'miss': miss,
        'new_found': new_found,
        'new_by_building': new_by_building,
        'unrectified': [
            {'building': r['building'], 'seq': r['seq'], 'part': r['part'],
             'content': r['content'], 'due': r['due'], 'deadline': r['deadline']}
            for r in un
        ],
        'by_building_unrectified': building_unrec,
        # 预生成段落：模型直接贴入汇报「三、各楼栋隐患情况」节
        'building_report': building_report,
        # 风险类型动态分类（覆盖全部隐患，按项数降序，映射规范表述）
        'risk_types': risk_types,
        'risk_types_display': risk_types_display,
    }
    # 默认落 .process/（与排版/去重 skill 统一的过程目录约定）
    out_path = args.out
    if out_path is None:
        pd = os.path.join(os.path.dirname(os.path.abspath(args.docx)), ".process")
        os.makedirs(pd, exist_ok=True)
        out_path = os.path.join(pd, "hazard_stat_%s.json" % today.isoformat())
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)
    print("JSON 已存 -> %s" % out_path)
    print(json.dumps(out, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
