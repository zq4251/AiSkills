# -*- coding: utf-8 -*-
"""
用 20 位发票号文本精确核对发票打印版内容（缺件/错装/混入/页数）。
用法: python verify_print_layout.py --dir <源目录> [--exclude 关键词] [--exclude 关键词2 ...]
原理: 排版后打印版保留文本层。按每个「发票打印版_XXX.pdf」文件名的 XXX 归属前缀,
      从同目录源票文件名提取归属(默认取文件名第二段, 如 0907_卫丽云_基本水费_... → 卫丽云),
      期望该打印版只含归属=XXX 的源票; 逐页提取打印版内 20 位发票号逐一比对。
"""
import argparse, re, glob, os
import pymupdf

INV = re.compile(r"\d{20}")


def parse_args():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", required=True, help="发票源目录")
    ap.add_argument("--exclude", action="append", default=[], help="排除关键词(可多次), 如夸克")
    return ap.parse_args()


def source_files(d, excludes):
    out = {}
    for fp in sorted(glob.glob(os.path.join(d, "*.pdf"))):
        name = os.path.basename(fp)
        if "打印版" in name:
            continue
        if any(kw in name for kw in excludes):
            continue
        # 提取票面第一个 20 位发票号作为该源票标识
        try:
            txt = pymupdf.open(fp)[0].get_text()
        except Exception:
            continue
        nums = INV.findall(txt)
        if not nums:
            print(f"  ⚠ 源票无发票号(扫描件?): {name} —— 用 --exclude 排除")
            continue
        # 归属前缀: 取文件名第二个下划线段(日期_归属人_品名_金额)
        parts = name.split("_")
        owner = parts[1] if len(parts) > 2 and parts[1] else "未知"
        out[fp] = (name, owner, nums[0])
    return out


def main():
    args = parse_args()
    d = args.dir
    srcs = source_files(d, args.exclude or [])
    if not srcs:
        print("未扫描到任何源票")
        return
    printouts = sorted(glob.glob(os.path.join(d, "发票打印版_*.pdf")))
    pv_owners = [os.path.basename(p)[len("发票打印版_"):-len(".pdf")] for p in printouts]

    # 归属分配：源票文件名分段中与某打印版归属名相等的段 → 归该打印版
    by_owner = {}
    unresolved = []
    for fp, (name, _, num) in srcs.items():
        parts = name.split("_")
        hit = [o for o in pv_owners if o in parts]
        if len(hit) == 1:
            owner = hit[0]
        elif len(hit) == 0 and len(pv_owners) == 1:
            owner = pv_owners[0]  # 单打印版场景(如办公费全收组)
        else:
            owner = "未归属"
        by_owner.setdefault(owner, []).append((name, num))
        print(f"  源票 [{owner}] {name} -> {num}")
        if owner == "未归属":
            unresolved.append(name)

    all_found, overall_ok = set(), True
    for pv in printouts:
        pname = os.path.basename(pv)
        person = pname[len("发票打印版_"):-len(".pdf")]
        print(f"\n=== {pname} （归属：{person}）===")
        doc = pymupdf.open(pv)
        found = set()
        for pi in range(len(doc)):
            nums = INV.findall(doc[pi].get_text())
            found.update(nums)
            print(f"  第{pi+1}页 含 {len(nums)} 个发票号: {nums}")
        exp = {num for _, num in by_owner.get(person, [])}
        missing = exp - found
        extra = found - exp
        if missing:
            overall_ok = False
            print(f"  ⚠ 缺件 {len(missing)} 张: {sorted(missing)}")
        else:
            print(f"  ✓ 应装 {len(exp)} 张全部在位")
        if extra:
            overall_ok = False
            print(f"  ✗ 混入非本人票 {len(extra)} 张: {sorted(extra)}")
        need = (len(exp) + 1) // 2
        if len(doc) < need:
            overall_ok = False
            print(f"  ✗ 页数不足: 实际 {len(doc)} < 需要 {need}")
        all_found.update(found)

    if unresolved:
        overall_ok = False
        print("\n⚠ 以下源票无法自动归属(文件名无归属段且存在多个打印版), 请人工核对或 --exclude 排除:")
        for u in unresolved:
            print("   -", u)

    expect_all = {num for _, _, num in srcs.values()}
    dup = expect_all - all_found
    print("\n" + "=" * 50)
    if dup:
        overall_ok = False
        print(f"✗ 以下票在任何打印版中均未出现: {sorted(dup)}")
    else:
        print(f"✓ 全部 {len(expect_all)} 张源票已在打印版中出现")
    print("结论:", "正常，无缺件无错装" if overall_ok else "存在问题，见上方 ⚠/✗")


if __name__ == "__main__":
    main()
