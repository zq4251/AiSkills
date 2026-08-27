# -*- coding: utf-8 -*-
import os, re, glob, json
from docx import Document

ROOT = "D:/项目/黄石二中/16.【十六】监理通知及回复单、工作联系单、备忘录/1、监理通知及回复单"

def all_text(doc):
    parts = []
    for p in doc.paragraphs:
        parts.append(p.text)
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                parts.append(c.text)
    return "\n".join(parts)

def extract_number(text, fname):
    m = re.search(r'Q/WHB/[A-Z0-9\-]+-([ZAaz]*\d+)', text)
    if m:
        return m.group(0), m.group(1)
    m = re.search(r'通知单([A-Za-z]*\d+)', fname)
    if m:
        return "", m.group(1)
    return "", ""

def extract_date(text):
    ms = re.findall(r'(20\d{2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日', text)
    if ms:
        y,mo,d = ms[-1]
        return f"{y}.{int(mo):02d}.{int(d):02d}"
    return ""

def extract_subject(text):
    m = re.search(r'事由[:：]\s*(.+)', text)
    if m:
        s = m.group(1).strip()
        s = re.split(r'[\n\r]', s)[0].strip()
        return s.strip()
    return ""

def _scan_buildings(s):
    """从一段文本中抽取楼栋/区域标记(有序去重)"""
    bm = []
    if re.search(r'地下室', s): bm.append("地下室")
    if re.search(r'([3３][#＃]?号?教学楼)', s): bm.append("3#教学楼")
    if re.search(r'[5５][#＃]?号?综合楼', s): bm.append("5#综合楼")
    elif re.search(r'[5５][#＃]?号?楼', s): bm.append("5#楼")
    # 宿舍楼系列: 兼容 8-1#、8#-1、8-1、8#1；含"8-1至8-5"区间
    rng = re.search(r'8[#＃-]?(\d)\s*(?:至|~|-)\s*8?[#＃-]?(\d)', s)
    dorms = re.findall(r'8[#＃-]{0,2}(\d)', s)
    if rng:
        a, b = int(rng.group(1)), int(rng.group(2))
        if a <= b:
            dorms += [str(x) for x in range(a, b+1)]
    if dorms:
        uniq = sorted(set(int(d) for d in dorms))
        bm.append("、".join(f"8-{d}#" for d in uniq) + "宿舍楼")
    if re.search(r'钢筋加工棚', s): bm.append("钢筋加工棚")
    if re.search(r'钢筋笼', s) and not bm: bm.append("钢筋加工区")
    # 去重保序
    out = []
    for x in bm:
        if x not in out: out.append(x)
    return out

def extract_location(subject, text=""):
    """优先事由,不足时用正文前600字兜底"""
    bm = _scan_buildings(subject)
    if not bm:
        bm = _scan_buildings(text[:600])
    if not bm:
        if re.search(r'施工电梯', subject): return "施工电梯（多栋）"
        if re.search(r'安全网', subject): return "施工现场（安全网）"
        return "施工现场"
    return "；".join(bm)

rows = []
sources = [
    ("质量", os.path.join(ROOT, "质量")),
    ("安全", os.path.join(ROOT, "安全")),
    ("质量", ROOT),
]
seen = set()
for cat, d in sources:
    for fp in sorted(glob.glob(os.path.join(d, "*.docx"))):
        fname = os.path.basename(fp)
        if fname.startswith("~$"):
            continue
        if d == ROOT:
            if not fname.startswith("监理工程师通知单Z"):
                continue
            if "修正" not in fname:
                continue
        try:
            doc = Document(fp)
        except Exception as e:
            print("READ FAIL:", fname, e); continue
        text = all_text(doc)
        full_no, short_no = extract_number(text, fname)
        date = extract_date(text)
        subj = extract_subject(text)
        loc = extract_location(subj, text)
        key = (cat, short_no)
        if key in seen:
            continue
        seen.add(key)
        rows.append({
            "cat": cat, "no": short_no, "full_no": full_no,
            "date": date, "subject": subj, "loc": loc, "file": fname,
        })

def sortkey(r):
    return (0 if r["cat"]=="质量" else 1, r["date"] or "9999", r["no"])
rows.sort(key=sortkey)

out = "D:/WorkBuddy-space/2026-07-28-08-51-23/ledger_data.json"
with open(out, "w", encoding="utf-8") as f:
    json.dump(rows, f, ensure_ascii=False, indent=1)

for r in rows:
    print(f"{r['cat']} {r['no']:5s} {r['date']:11s} {r['loc']:20s} | {r['subject'][:40]}")
print("\n共:", len(rows), "份 ->", out)
