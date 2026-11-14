# -*- coding: utf-8 -*-
"""#5 格式签名 v3 · 漂移注入测试

判据：
  T1 干净渲染件        → verify_gold 无 issue（v3 签名全量断言通过）
  T2 五类漂移注入       → 逐类必须被抓到（列宽/表格属性/表外段落/标签行/字体）
  T3 空单元格兜底字体   → 向无 run 的合并续接格写文本，run 必须带宋体 sz24

用法：python tests/test_sig_drift.py
"""
import copy
import os
import sys

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
SBX = os.path.join(r"D:/_daily_v2_sandbox", "10月14日").replace("\\", "/")
DOCX = os.path.join(SBX, "2026年10月14日监理日报.docx")
GOLD = r"D:/项目/黄石二中/监理日志/黄金基底/黄石二中新校区监理日报_黄金基底.docx"
TMP = os.path.join(HERE, "_tmp")
PY = sys.executable
results = []

sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(SKILL, "scripts"))
from _fingerprint import fingerprint  # noqa: E402
import importlib.util  # noqa: E402

spec = importlib.util.spec_from_file_location("recheck", os.path.join(SKILL, "scripts", "复查日报.py"))
rc = importlib.util.module_from_spec(spec)
spec.loader.exec_module(rc)


def check(name, ok, detail):
    results.append((name, ok, detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: {detail}")


def save_copy(src, dst):
    import shutil
    shutil.copy2(src, dst)
    return Document(dst)


def main():
    if not os.path.isfile(DOCX):
        print(f"渲染件缺失: {DOCX}（先跑 #1/#3 测试生成）")
        return 2
    os.makedirs(TMP, exist_ok=True)

    # T1 干净件
    issues = rc.verify_gold(Document(DOCX))
    check("T1 干净渲染件", not issues, f"issue {len(issues)} 项" + ("" if not issues else "：" + "；".join(issues[:3])))

    # T2 漂移注入
    cases = []

    # a 列宽漂移（改 tblGrid 的 gridCol——python-docx 的 column.width 即取此值）
    d = save_copy(DOCX, os.path.join(TMP, "drift_colw.docx"))
    grid = d.tables[0]._tbl.find(qn('w:tblGrid'))
    gc = grid.findall(qn('w:gridCol'))[0]
    gc.set(qn('w:w'), "999999")
    d.save(os.path.join(TMP, "drift_colw.docx"))
    cases.append(("列宽漂移", os.path.join(TMP, "drift_colw.docx"), "列宽"))

    # b 表格属性漂移（删 tblBorders）
    d = save_copy(DOCX, os.path.join(TMP, "drift_tblpr.docx"))
    tblpr = d.tables[0]._tbl.tblPr
    b = tblpr.find(qn('w:tblBorders'))
    if b is not None:
        tblpr.remove(b)
    d.save(os.path.join(TMP, "drift_tblpr.docx"))
    cases.append(("表格属性漂移", os.path.join(TMP, "drift_tblpr.docx"), "表格属性"))

    # c 表外段落漂移（改「附件」标题）
    d = save_copy(DOCX, os.path.join(TMP, "drift_body.docx"))
    for p in d.element.body.iterchildren():
        if p.tag == qn('w:p'):
            for t in p.iter(qn('w:t')):
                if t.text and t.text.strip() == "附件":
                    t.text = "附件图片"
                    break
    d.save(os.path.join(TMP, "drift_body.docx"))
    cases.append(("表外段落漂移", os.path.join(TMP, "drift_body.docx"), "表外段落"))

    # d 标签行漂移
    d = save_copy(DOCX, os.path.join(TMP, "drift_label.docx"))
    para = d.tables[0].rows[6].cells[0].paragraphs[0]
    if para.runs:
        para.runs[0].text = "一、施工进展情况（今日计划）：被改"
    d.save(os.path.join(TMP, "drift_label.docx"))
    cases.append(("标签行漂移", os.path.join(TMP, "drift_label.docx"), "标签行"))

    # e 字体漂移（R7 首 run sz 改 36）
    d = save_copy(DOCX, os.path.join(TMP, "drift_font.docx"))
    run = d.tables[0].rows[7].cells[0].paragraphs[0].runs[0]
    rpr = run._r.find(qn('w:rPr'))
    sz = rpr.find(qn('w:sz'))
    if sz is not None:
        sz.set(qn('w:val'), "36")
    d.save(os.path.join(TMP, "drift_font.docx"))
    cases.append(("字体漂移", os.path.join(TMP, "drift_font.docx"), "字体不符"))

    for name, path, kw in cases:
        iss = rc.verify_gold(Document(path))
        hit = any(kw in i for i in iss)
        check(f"T2-{name}", hit and len(iss) > 0,
              f"抓到={hit}，issue {len(iss)} 项" + ("" if hit else "：" + "；".join(iss[:3])))

    # T3 空单元格兜底字体
    from docx.table import _Cell
    d = Document(GOLD)
    tc = d.tables[0].rows[2]._tr.findall(qn('w:tc'))[0]
    assert not tc.findall('.//' + qn('w:r')), "R2 首个 tc 预期无 run"
    cell = _Cell(tc, d.tables[0])
    spec_r = importlib.util.spec_from_file_location("render", os.path.join(SKILL, "scripts", "渲染日报.py"))
    rd = importlib.util.module_from_spec(spec_r)
    spec_r.loader.exec_module(rd)
    rd.set_cell_multiline(cell, "测试空格写入")
    runs = [r for p in cell.paragraphs for r in p.runs]
    ok = bool(runs)
    rpr = None
    if ok:
        rpr = runs[0]._r.find(qn('w:rPr'))
        ok = rpr is not None
    if ok:
        rf = rpr.find(qn('w:rFonts'))
        sz = rpr.find(qn('w:sz'))
        ok = (rf is not None and rf.get(qn('w:eastAsia')) == "宋体"
              and sz is not None and sz.get(qn('w:val')) == "24")
    check("T3 空单元格兜底字体", ok,
          "宋体 sz24 已补" if ok else f"runs={len(runs)} rpr={rpr is not None}")

    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n结果 {passed}/{len(results)} 通过")
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
