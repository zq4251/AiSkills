#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
隐患图片映射插入 · 状态追踪工具（2026-08-15 增强）

各脚本执行后调用 write_state() 写入 .process/state.json，
供跨对话/跨天恢复进度与**阶段护栏**使用：统计/封面/汇报执行前
检查前置阶段标记（如 dedup_done），缺失时提示并中止。

用法（被其他脚本 import）：
    from state import write_state, read_state, require_phases
    write_state(docx_path, phase='review', verdict='REVIEW', extra={...})
    ok, missing = require_phases(docx_path, ['dedup'])
"""
import datetime
import json
import os

# 阶段标记 → 完成写入的键名（state.json 中的布尔字段）
PHASE_FLAGS = {
    'seqcheck': 'seq_checked',   # 两日序号一致性校验
    'mapping': 'mapping_done',   # 图片映射+落地校验
    'fill': 'fill_done',         # 内容补全
    'layout': 'layout_done',     # 排版
    'cover': 'cover_done',       # 封面同步
    'dedup': 'dedup_done',       # 跨日去重
    'stats': 'stats_done',       # 统计 JSON
    'report': 'report_done',     # 三节汇报
}


def state_path(docx_path):
    """state.json 落 <docx 父目录>/.process/state.json（与 .process 中转目录同层）。"""
    d = os.path.dirname(os.path.abspath(docx_path))
    return os.path.join(d, '.process', 'state.json')


def read_state(docx_path):
    p = state_path(docx_path)
    if os.path.exists(p):
        try:
            with open(p, encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def write_state(docx_path, phase=None, verdict=None, extra=None):
    """写状态。phase: 阶段名；verdict: PASS/REVIEW/FAIL；extra: 附加键值。"""
    p = state_path(docx_path)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    data = read_state(docx_path)
    data['docx'] = os.path.basename(docx_path)
    data['updated'] = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    if phase is not None:
        data['phase'] = phase
    if verdict is not None:
        data['verdict'] = verdict
    if extra:
        data.update(extra)
    # 同步阶段标记：phase 名对应的 flag 置 True
    if phase is not None and phase in PHASE_FLAGS:
        data[PHASE_FLAGS[phase]] = True
    with open(p, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return p


def require_phases(docx_path, phases, phase_names=None):
    """阶段护栏：检查指定阶段是否已完成。
    phases: ['seqcheck','mapping','fill','layout','cover','dedup','stats','report']
    phase_names: 可选，与 phases 等长的中文名，用于提示。
    返回 (ok, missing_flags)；ok=False 时调用方应提示并中止。"""
    data = read_state(docx_path)
    names = phase_names or {k: k for k in PHASE_FLAGS}
    missing = []
    for ph in phases:
        flag = PHASE_FLAGS.get(ph)
        if flag is None:
            continue
        if not data.get(flag):
            missing.append((ph, names.get(ph, ph)))
    return (len(missing) == 0), missing


def check_cover_prerequisite(docx_path):
    """封面/统计前置护栏（2026-08-15）：统计汇报前必须已跨日去重。
    返回 (ok, msg)。未去重 → 提示「尚未执行跨日去重」。"""
    data = read_state(docx_path)
    if not data.get('dedup_done'):
        return False, ('尚未执行跨日去重（dedup_done 缺失）——新流程中去重在统计汇报前执行；'
                       '请先运行 hazard_crossday_dedup.py，再重新统计/封面/汇报。')
    return True, ''


if __name__ == '__main__':
    import sys
    if len(sys.argv) >= 3:
        p = write_state(sys.argv[1], phase=sys.argv[2] if len(sys.argv) > 2 else None,
                        verdict=sys.argv[3] if len(sys.argv) > 3 else None)
        print('状态已写:', p)
    else:
        print('用法: python state.py <docx> [phase] [verdict]')
