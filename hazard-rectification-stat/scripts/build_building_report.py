#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成「逐栋楼安全隐患情况」单独成段的汇报文本（只读，不改源文件）。

用法:
  python build_building_report.py <清单.docx> [--date YYYY-MM-DD]
  --date 省略时从文件名解析（如 8.02 -> 2026-08-02）。

输出：每个楼栋一段独立段落，遵循 hazard-rectification-stat 汇报约束
（去计算过程、逻辑隐形、不写具体日期只标 已逾期/未到期）。
可直接贴入汇报「各楼栋隐患情况」一节，或作为固化模版参考。
"""
import argparse, re, sys, os, datetime

# 复用 extract.py 的解析逻辑
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import extract as E


def strip_deadline(text):
    """剔除隐患内容中的『完成时限/整改时限...』后缀，仅留隐患描述。"""
    parts = re.split(r'(?:完成时限|整改时限|要求完成时间|完成时间)[:：]?', text)
    return parts[0].strip(' 。、，；')


def paragraph_for(building, rows_in_building):
    """rows_in_building: 该楼栋全部行的 dict 列表（含 status/due/part/content/seq）。"""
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

    # 逐条未整改（按原序号排序，序号为空排后）
    def seq_key(r):
        s = r['seq']
        return (0, int(s)) if re.match(r'^\d+$', s) else (1, 0)
    for r in sorted(unrec, key=seq_key):
        part = r['part'] or '部位未填'
        desc = strip_deadline(r['content']) or '隐患内容未填'
        due = r['due'] or '未到期'
        tag = '已逾期、须立即督办' if due == '已逾期' else '未到期、限期整改'
        lines.append(f"　· （{r['seq']}）{part}：{desc}，{tag}。")
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--date', default=None, help='今日 YYYY-MM-DD，默认从文件名解析')
    args = ap.parse_args()

    today = (datetime.date.fromisoformat(args.date) if args.date
             else E.parse_date_from_filename(args.docx))
    doc = E.Document(args.docx)
    blocks = E.get_blocks(doc)

    all_rows = []
    for b in blocks:
        bname = b['b']
        table = b['t']
        for ri in range(1, len(table.rows)):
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
            all_rows.append({
                'building': bname, 'seq': seq or '—', 'part': part,
                'content': content, 'status': status, 'due': due, 'src': src,
            })

    # 按文档楼栋顺序分组
    order = []
    grouped = {}
    for r in all_rows:
        if r['building'] not in grouped:
            grouped[r['building']] = []
            order.append(r['building'])
        grouped[r['building']].append(r)

    print(f"# 各楼栋安全隐患情况（统计基准日：{today.isoformat()}）")
    for b in order:
        print()
        print(paragraph_for(b, grouped[b]))


if __name__ == '__main__':
    main()
