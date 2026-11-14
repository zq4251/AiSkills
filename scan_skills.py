# -*- coding: utf-8 -*-
import os, re, json

ROOT = r"C:\Users\张谦\AISkills"
skip_dirs = {".git", ".system", "_pipeline", "模板库", ".workbuddy-ai", "_backup", "_trash_20261114"}

def strip_bom(t):
    return t.lstrip("\ufeff")

def parse_frontmatter(text):
    text = strip_bom(text)
    m = re.match(r"^---\s*\r?\n(.*?)\r?\n---", text, re.S)
    if not m:
        return None, text
    block = m.group(1)
    body = text[m.end():]
    data = {}
    lines = block.split("\n")
    i = 0
    while i < len(lines):
        ln = lines[i]
        km = re.match(r"^([A-Za-z_][\w\-]*)\s*:\s*(.*)$", ln)
        if not km:
            i += 1
            continue
        k = km.group(1)
        v = km.group(2).strip()
        if v in (">-", ">", "|-", "|"):
            buf = []
            j = i + 1
            while j < len(lines):
                nxt = lines[j]
                if nxt.strip() == "":
                    if j + 1 < len(lines) and (lines[j+1].startswith(" ") or lines[j+1].startswith("\t")):
                        buf.append("")
                        j += 1
                        continue
                    else:
                        break
                if nxt.startswith(" ") or nxt.startswith("\t"):
                    buf.append(nxt.strip())
                    j += 1
                else:
                    break
            data[k] = " ".join(x for x in buf if x)
            i = j
            continue
        elif v == "":
            items = []
            j = i + 1
            while j < len(lines) and re.match(r"^\s*-\s+", lines[j]):
                items.append(lines[j].strip()[1:].strip().strip('"').strip("'"))
                j += 1
            if items:
                data[k] = items
                i = j
                continue
            data[k] = ""
            i += 1
            continue
        else:
            data[k] = v.strip('"').strip("'")
        i += 1
    return data, body

def fallback_desc(body):
    # first heading + first non-empty paragraph
    body = strip_bom(body)
    lines = [l.strip() for l in body.split("\n")]
    title = ""
    para = ""
    for l in lines:
        if not title and re.match(r"^#{1,3}\s+", l):
            title = re.sub(r"^#{1,3}\s+", "", l)
            continue
        if title and l and not l.startswith("#") and not l.startswith(">") and not l.startswith("|") and not l.startswith("```"):
            para = l
            break
    return title, para

rows = []
for name in sorted(os.listdir(ROOT)):
    d = os.path.join(ROOT, name)
    if not os.path.isdir(d) or name in skip_dirs:
        continue
    sp = os.path.join(d, "SKILL.md")
    if not os.path.exists(sp):
        rows.append({"dir": name, "name": "", "desc": "", "triggers": [], "note": "NO_SKILL.md"})
        continue
    with open(sp, "r", encoding="utf-8", errors="replace") as f:
        txt = f.read()
    fm, body = parse_frontmatter(txt)
    if fm is None:
        fm = {}
        t, p = fallback_desc(txt)
        fm = {"name": t, "description": p, "triggers": [], "_nofm": True}
    # unify keys
    disp = fm.get("name") or fm.get("display_name") or fm.get("title") or ""
    desc = fm.get("description") or fm.get("summary") or fm.get("description_zh") or ""
    if isinstance(desc, str) and desc.strip() in (">-", ">", "|", "|-", ""):
        t, p = fallback_desc(body)
        desc = desc.strip() or p
    trig = fm.get("triggers") or fm.get("trigger") or []
    if isinstance(trig, str):
        trig = [x.strip() for x in re.split(r"[、,，/|]", trig) if x.strip()]
    rows.append({
        "dir": name,
        "name": disp,
        "desc": (desc if isinstance(desc, str) else str(desc)).replace("\n", " ").strip(),
        "triggers": trig,
    })

out = os.path.join(ROOT, "skills_index.json")
with open(out, "w", encoding="utf-8") as f:
    json.dump(rows, f, ensure_ascii=False, indent=2)

empty = [r for r in rows if not r["desc"] or not r["name"]]
print("total:", len(rows), "| still empty:", len(empty))
for r in empty:
    print("  EMPTY:", r["dir"], "| name:", r["name"], "| desc:", r["desc"][:60])
