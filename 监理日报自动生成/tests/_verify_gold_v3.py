def _tblpr_hash(tbl):
    """与 gen_format_sig.py 同算法：剥离 xmlns 后序列化取 sha1。"""
    import hashlib
    import re as _re
    from xml.etree import ElementTree as ET
    pr = tbl._tbl.tblPr
    if pr is None:
        return None
    xml = ET.tostring(pr, encoding="unicode")
    xml = _re.sub(r'\s+xmlns(:\w+)?="[^"]*"', "", xml)
    return hashlib.sha1(xml.encode("utf-8")).hexdigest()


def _body_paras(doc):
    """表外段落（body 直接子级 w:p）→ [(text, rpr摘要)]，仅取非空段。"""
    out = []
    for child in doc.element.body.iterchildren():
        if child.tag != qn('w:p'):
            continue
        txt = "".join(t.text or "" for t in child.iter(qn('w:t'))).strip()
        if not txt:
            continue
        rpr = None
        for r in child.iter(qn('w:r')):
            rpr_el = r.find(qn('w:rPr'))
            if rpr_el is not None:
                rf = rpr_el.find(qn('w:rFonts'))
                sz = rpr_el.find(qn('w:sz'))
                rpr = (rf.get(qn('w:eastAsia')) if rf is not None else None,
                       sz.get(qn('w:val')) if sz is not None else None,
                       rpr_el.find(qn('w:b')) is not None)
            break
        out.append((txt, rpr))
    return out


def verify_gold(doc):
    """与黄金基底签名逐项比对，返回 issues 列表（空=一致）。

    v3 签名（技能内 黄金基底签名_v3.json）新增断言：
      列宽 / 表格属性哈希 / 表外段落 / 逐格 state（run|empty）/ 标签行取自签名。
    v2 签名仅断言行列/合并/标签行/填充格字体/页面设置（原逻辑保留）。
    """
    sig_path = _sig_path()
    if not os.path.exists(sig_path):
        return [f"签名文件不存在: {sig_path}（无法执行格式比对）"]
    with open(sig_path, "r", encoding="utf-8") as f:
        sig = json.load(f)
    v = int(sig.get("version", 2))
    issues = []

    # 1 行列数（表0 严格；附件表行数动态，仅校验列数）
    for tb_sig, tb in zip(sig["tables"], doc.tables):
        if tb_sig["index"] == 0:
            if (len(tb.rows), len(tb.columns)) != (tb_sig["rows"], tb_sig["cols"]):
                issues.append(f"表{tb_sig['index']} {len(tb.rows)}x{len(tb.columns)} ≠ 黄金版 {tb_sig['rows']}x{tb_sig['cols']}")
        else:
            if len(tb.columns) != tb_sig["cols"]:
                issues.append(f"表{tb_sig['index']} 列数 {len(tb.columns)} ≠ 黄金版 {tb_sig['cols']}")
    t0, t0_sig = doc.tables[0], sig["tables"][0]

    # 2 合并跨度
    for ri, (row_sig, row) in enumerate(zip(t0_sig["rows_cells"], t0.rows)):
        for ci, (c_sig, tc) in enumerate(zip(row_sig, row._tr.findall(qn('w:tc')))):
            pr = tc.find(qn('w:tcPr'))
            gs = pr.find(qn('w:gridSpan')) if pr is not None else None
            span = int(gs.get(qn('w:val'))) if gs is not None else 1
            if span != c_sig["gridSpan"]:
                issues.append(f"R{ri}C{ci} 合并跨度 {span} ≠ {c_sig['gridSpan']}")

    # 3 逐格字体（v3 按 state 全覆盖；v2 走 FILL_CELLS）
    if v >= 3:
        for ri, row_sig in enumerate(t0_sig["rows_cells"]):
            for ci, c_sig in enumerate(row_sig):
                if c_sig.get("state") != "run":
                    continue
                _, tc = tc_at(row_sig, t0.rows[ri]._tr, ci)
                if tc is None:
                    continue
                ps = tc.findall(qn('w:p'))
                runs = ps[0].findall(qn('w:r')) if ps else []
                if not runs:
                    issues.append(f"R{ri}C{ci} 黄金版有字体 run，现无 run（格式属性丢失）")
                    continue
                exp = c_sig.get("run_fmt")
                if not exp:
                    continue
                exp_cmp = {k: exp.get(k) for k in ("ascii", "eastAsia", "sz", "szCs")}
                got = run_fmt_of(runs[0])
                if got != exp_cmp:
                    issues.append(f"R{ri}C{ci} 字体不符: {got} ≠ 黄金版 {exp_cmp}")
    else:
        for (ri, ci) in FILL_CELLS:
            c_sig, tc = tc_at(t0_sig["rows_cells"][ri], t0.rows[ri]._tr, ci)
            if tc is None:
                continue
            ps = tc.findall(qn('w:p'))
            runs = ps[0].findall(qn('w:r')) if ps else []
            if not runs:
                issues.append(f"R{ri}C{ci} 无 run（格式属性丢失）")
                continue
            exp = (c_sig or {}).get("run_fmt")
            if not exp:
                continue
            exp_cmp = {k: exp.get(k) for k in ("ascii", "eastAsia", "sz", "szCs")}
            got = run_fmt_of(runs[0])
            if got != exp_cmp:
                issues.append(f"R{ri}C{ci} 字体不符: {got} ≠ 黄金版 {exp_cmp}")

    # 4 标签行文本（v3 取签名 labels；v2 用内置 LABELS）
    if v >= 3:
        label_map = sig.get("labels") or {}
    else:
        label_map = {str(k): val for k, val in LABELS.items()}
    for ri_s, exp in label_map.items():
        ri = int(ri_s)
        if ri >= len(t0.rows):
            continue
        got = t0.rows[ri].cells[0].text.strip()
        if got != exp:
            issues.append(f"标签行 R{ri} 被改动: {got!r} ≠ {exp!r}")

    # 5 页面设置
    sec, ps = doc.sections[0], sig.get("page", {})
    for k, got in (("page_width", sec.page_width), ("page_height", sec.page_height),
                   ("left_margin", sec.left_margin), ("top_margin", sec.top_margin)):
        if ps.get(k) is not None and got != ps[k]:
            issues.append(f"页面 {k} {got} ≠ 黄金版 {ps[k]}")

    # 6 v3 新增：列宽
    if v >= 3:
        for tb_sig, tb in zip(sig["tables"], doc.tables):
            exp_w = tb_sig.get("col_widths") or []
            got_w = []
            for ci in range(len(tb.columns)):
                w = tb.columns[ci].width
                got_w.append(int(w) if w else None)
            if len(got_w) != len(exp_w):
                issues.append(f"表{tb_sig['index']} 列数 {len(got_w)} ≠ 黄金版 {len(exp_w)}")
            else:
                for ci, (g, e) in enumerate(zip(got_w, exp_w)):
                    if e is not None and g != e:
                        issues.append(f"表{tb_sig['index']} 列{ci} 宽 {g} ≠ 黄金版 {e}")

        # 7 v3 新增：表格属性哈希
        for tb_sig, tb in zip(sig["tables"], doc.tables):
            exp_h = tb_sig.get("tblPr_hash")
            if exp_h and _tblpr_hash(tb) != exp_h:
                issues.append(f"表{tb_sig['index']} 表格属性（边框/底纹/样式）与黄金版不一致")

        # 8 v3 新增：表外段落
        exp_body = [(p["text"], (p.get("rpr") or {}).get("eastAsia"),
                     (p.get("rpr") or {}).get("sz"), (p.get("rpr") or {}).get("b"))
                    for p in sig.get("body_paragraphs", []) if p.get("text")]
        got_body = [(t, (r or (None, None, None))[0], (r or (None, None, None))[1],
                     (r or (None, None, None))[2]) for t, r in _body_paras(doc)]
        if got_body != exp_body:
            issues.append(f"表外段落与黄金版不一致: 黄金版 {len(exp_body)} 段 / 现件 {len(got_body)} 段")
    return issues

