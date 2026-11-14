# -*- coding: utf-8 -*-
"""规范引用合规校验（通知单交付前闸门）
用法：
  python check_spec_refs.py <通知单.docx> [清单csv]
退出码：0=全部合规；1=存在不合规（须处理后才可签发）
校验口径：清单为唯一真源；清单未命中或状态非"现行" → 结论=【待填】，不得签发。
"""
import sys, os, re, csv

LEDGER = r"D:\项目\黄石二中\监理日志\隐患库\规范有效性清单_v1.0.csv"
PAT = re.compile(r"《([^》]+)》\s*[（(]\s*([A-Z]{2,4}(?:/T)?\s*\d+[-—]\d{4}[^)）]*)[)）]")

def load_ledger(path):
    rows = {}
    with open(path, newline="", encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            no = (r.get("规范编号") or "").replace(" ", "").upper()
            if no:
                rows[no] = r
    return rows

def norm(no):
    m = re.match(r"\s*([A-Z]{2,4}(?:/T)?\s*\d+[-—]\d{4})", no or "", re.I)
    if m:
        no = m.group(1)
    return re.sub(r"\s+", "", no or "").upper().replace("—", "-")

def check(docx_path, ledger_path=LEDGER):
    import docx
    d = docx.Document(docx_path)
    texts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                texts.append(c.text)
    full = "\n".join(texts)
    ledger = load_ledger(ledger_path)

    hits, seen = [], set()
    for name, no in PAT.findall(full):
        key = norm(no)
        if key in seen:
            continue
        seen.add(key)
        rec = ledger.get(key)
        if rec is None:
            hits.append((name, no, "未入清单", "—", "—", "【待填】", "清单无此编号，须标【待填】并核验"))
            continue
        status = (rec.get("现行状态") or "").strip()
        rel = (rec.get("替代/废止关系") or "").strip()
        src = (rec.get("核实来源") or "").strip()
        name_l = (rec.get("规范名称") or "").strip()
        notes = []
        verdict = "通过"
        if status != "现行":
            verdict = "【待填】"
            notes.append("状态非现行：" + status)
        if name_l and name.strip() not in name_l and name_l not in name.strip():
            verdict = "【待填】"
            notes.append("名称与清单不符，清单为：" + name_l)
        if "GB/T 50720" in key and "标准" not in name:
            verdict = "【待填】"
            notes.append("应为《建设工程施工现场消防安全技术标准》")
        if "JGJ 46-2005" == key.replace(" ", ""):
            verdict = "【待填】"
            notes.append("已废止，改引 JGJ/T 46-2024")
        hits.append((name, no, status, rel or "—", src or "—", verdict, "；".join(notes) or "—"))
    return hits

def main():
    if len(sys.argv) < 2:
        print("用法: python check_spec_refs.py <通知单.docx> [清单csv]"); sys.exit(2)
    path = sys.argv[1]
    ledger = sys.argv[2] if len(sys.argv) > 2 else LEDGER
    hits = check(path, ledger)
    print("文件：", path)
    print("清单：", ledger)
    print("-" * 100)
    print("%-34s %-16s %-8s %-6s %s" % ("引用规范", "编号", "清单状态", "结论", "说明"))
    print("-" * 100)
    bad = 0
    for name, no, status, rel, src, verdict, note in hits:
        if verdict != "通过":
            bad += 1
        print("%-34s %-16s %-8s %-6s %s" % (name[:32], no, status, verdict, note))
    print("-" * 100)
    print("共 %d 处引用，不合规 %d 处 → %s" % (len(hits), bad, "全通过，可签发" if bad == 0 else "存在【待填】，不得签发"))
    sys.exit(0 if bad == 0 else 1)

if __name__ == "__main__":
    main()
