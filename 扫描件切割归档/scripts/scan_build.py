#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""按 spec.json 把扫描件合并成单份文档并归档。

流程：展开页区间(剔空白/重复) → 合并 → 备份目标子目录 → 复制入位 → 校验 → manifest.json

用法：
    python -P scan_build.py <spec.json> --dry-run    # 只看计划
    python -P scan_build.py <spec.json>              # 执行

spec.json 字段见 SKILL.md「输入输出格式」。
"""
import argparse
import hashlib
import json
import os
import shutil
import stat
import sys

try:
    import fitz
except ImportError:
    sys.exit("缺少依赖：PyMuPDF")


def expand(ranges):
    """[[a,b],[c,d]] -> [a..b, c..d]  (1 基闭区间)"""
    out = []
    for pair in ranges:
        if isinstance(pair, int):
            out.append(pair)
            continue
        a, b = int(pair[0]), int(pair[1])
        if a > b:
            a, b = b, a
        out.extend(range(a, b + 1))
    return out


def md5(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def ensure_writable(path):
    """去掉只读属性；返回 True 表示本来是只读。"""
    if not os.path.exists(path):
        return False
    mode = os.stat(path).st_mode
    if mode & stat.S_IWRITE:
        return False
    os.chmod(path, mode | stat.S_IWRITE)
    return True


def main():
    ap = argparse.ArgumentParser(description="扫描件合并与归档")
    ap.add_argument("spec", help="spec.json 路径")
    ap.add_argument("--dry-run", action="store_true", help="只打印计划，不落盘")
    ap.add_argument("--no-backup", action="store_true", help="跳过备份（不推荐）")
    ap.add_argument("--force", action="store_true", help="目标已存在且非本批文件也覆盖")
    args = ap.parse_args()

    with open(args.spec, encoding="utf-8") as f:
        spec = json.load(f)

    for key in ("source", "workdir", "output_root", "docs"):
        if key not in spec:
            sys.exit("spec 缺少必填字段：%s" % key)
    if not os.path.exists(spec["source"]):
        sys.exit("源文件不存在：%s" % spec["source"])

    work = spec["workdir"]
    out_dir = os.path.join(work, "out")
    blank = set(spec.get("blank_pages") or [])
    dup = set(spec.get("dup_pages") or [])
    root = spec["output_root"]
    backup_root = spec.get("backup_root")

    doc = fitz.open(spec["source"])
    total = doc.page_count

    print("源：%s（%d 页）" % (os.path.basename(spec["source"]), total))
    print("空白页 %d 张，重复页 %d 张" % (len(blank), len(dup)))
    print("归档根：%s\n" % root)

    plans = []
    for item in spec["docs"]:
        name = item["name"]
        target = item["target"]
        pages = [p for p in expand(item["pages"]) if p not in blank and p not in dup]
        if not pages:
            print("⚠ %s 展开后无有效页，跳过" % name)
            continue
        bad = [p for p in pages if p < 1 or p > total]
        if bad:
            sys.exit("%s 页号越界：%s（总页数 %d）" % (name, bad, total))
        plans.append(dict(name=name, target=target, pages=pages,
                          rotate=int(item.get("rotate") or 0), note=item.get("note", "")))

    used = sorted({p for d in plans for p in d["pages"]})
    print("%-30s %3s %3s %-38s %s" % ("文件", "页", "rot", "目标目录", "来源页"))
    for d in plans:
        rng = ",".join("P%02d" % p for p in d["pages"][:6]) + ("…" if len(d["pages"]) > 6 else "")
        print("%-30s %3d %3d %-38s %s" % (d["name"], len(d["pages"]), d["rotate"], d["target"], rng))
    print("\n合计 %d 份 / %d 页；有效页覆盖 %d 张" % (len(plans), sum(len(d["pages"]) for d in plans), len(used)))
    missing = sorted(set(range(1, total + 1)) - blank - dup - set(used))
    if missing:
        print("未归入任何文件的页：%s" % ",".join("P%02d" % p for p in missing))
    for s in spec.get("skip") or []:
        print("不入档：%s %s —— %s" % (s.get("name", ""), s.get("pages", ""), s.get("reason", "")))

    if args.dry_run:
        doc.close()
        print("\n[dry-run] 未执行任何写操作")
        return

    os.makedirs(out_dir, exist_ok=True)
    built = []
    for d in plans:
        nd = fitz.open()
        for p in d["pages"]:
            nd.insert_pdf(doc, from_page=p - 1, to_page=p - 1)
        if d["rotate"]:
            for pg in nd:
                pg.set_rotation(d["rotate"])
        path = os.path.join(out_dir, d["name"] + ".pdf")
        nd.save(path, garbage=3, deflate=True, clean=True)
        nd.close()
        built.append(dict(d, out=path, size=os.path.getsize(path)))
    doc.close()
    print("\n已合并 %d 份到 %s" % (len(built), out_dir))

    # 备份：每个涉及的目标子目录整目录复制一次
    if backup_root and not args.no_backup:
        for sub in sorted({d["target"] for d in built}):
            src_dir = os.path.join(root, sub)
            if not os.path.isdir(src_dir):
                continue
            dst_dir = os.path.join(backup_root, sub)
            if os.path.exists(dst_dir):
                print("备份已存在，跳过：%s" % dst_dir)
                continue
            shutil.copytree(src_dir, dst_dir)
            print("已备份 %s → %s（%d 项）" % (sub, dst_dir, len(os.listdir(dst_dir))))

    # 落盘 + 校验
    results = []
    for d in built:
        dst_dir = os.path.join(root, d["target"])
        os.makedirs(dst_dir, exist_ok=True)
        dst = os.path.join(dst_dir, d["name"] + ".pdf")
        action = "新增"
        if os.path.exists(dst):
            action = "覆盖"
            if ensure_writable(dst):
                print("  解除只读属性：%s" % os.path.basename(dst))
        shutil.copyfile(d["out"], dst)
        chk = fitz.open(dst)
        n = chk.page_count
        rots = sorted({pg.rotation for pg in chk})
        chk.close()
        ok = md5(dst) == md5(d["out"])
        results.append(dict(name=d["name"], target=d["target"], action=action,
                            pages=n, rotate=rots, md5_ok=ok,
                            source_pages=d["pages"], out=d["out"]))
        print("%-30s %-4s %3d 页  MD5 %s" % (d["name"], action, n, "一致" if ok else "不一致！"))

    manifest = dict(source=os.path.abspath(spec["source"]), output_root=root,
                    backup_root=backup_root, blank_pages=sorted(blank),
                    dup_pages=sorted(dup), results=results,
                    skipped=spec.get("skip") or [])
    mpath = os.path.join(work, "manifest.json")
    with open(mpath, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=1)
    bad = [r for r in results if not r["md5_ok"]]
    print("\n%s" % ("全部落位，MD5 一致" if not bad else "⚠ 有 %d 份 MD5 不一致，请复查" % len(bad)))
    print("落盘记录：%s" % mpath)


if __name__ == "__main__":
    main()
