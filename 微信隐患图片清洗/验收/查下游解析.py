# -*- coding: utf-8 -*-
"""只读验证：本 skill 产出的隐患图片文件名，能否被下游 scan_pics.py 正确解析。

用法
    python -P 查下游解析.py "<当日目录>/隐患图片"

预期（2026-09-11 基线）：14 张中 12 张解出 bldg；未识别的 2 张应恰为本 skill
标记 [缺楼栋] 的那两张。若未识别数 > 2，说明归一规则或下游解析有漂移。

2026-09-12 追加：`粘连可疑` 检查——文件名里楼栋 token 紧跟阿拉伯数字 + 层/F 时
（如旧版产出的 `8-32层场地未清理电线拖地`），下游会把「32」当楼层。修后不应再出现。
"""
import importlib.util
import re
import sys
from pathlib import Path

# 楼栋 token 紧跟阿拉伯数字 + 层/F → 楼层会被下游读错（规则 12 修的就是这个）
GLUE_RE = re.compile(r'(?:8-[1-5]|(?<![\d-])[3569]#|11#)\d{1,2}(?=楼层|层|[Ff])')


def load_scan_pics():
    cands = [
        Path(r"C:\Users\张谦\.workbuddy\skills\隐患图片映射插入\scripts\scan_pics.py"),
        Path.home() / ".workbuddy" / "skills" / "隐患图片映射插入" / "scripts" / "scan_pics.py",
    ]
    for c in cands:
        if c.is_file():
            spec = importlib.util.spec_from_file_location("scan_pics", c)
            mod = importlib.util.module_from_spec(spec)
            sys.modules["scan_pics"] = mod
            spec.loader.exec_module(mod)
            return mod
    raise SystemExit("未找到下游 scan_pics.py，请检查「隐患图片映射插入」是否已安装")


def main():
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    day = Path(sys.argv[1]).resolve()
    if not day.is_dir():
        raise SystemExit(f"目录不存在：{day}")

    sp = load_scan_pics()
    files = sorted(p.name for p in day.iterdir()
                   if p.is_file() and p.suffix.lower() in {".jpg", ".jpeg", ".png", ".webp", ".bmp"})

    print(f"{'文件名':<46} {'bldg':<8} {'floor':<8} kw")
    print("-" * 100)
    warn = 0
    glue = 0
    for fn in files:
        stem = Path(fn).stem
        bldg, _toks = sp.extract_building_from_text(stem)
        floor = sp.extract_floor(stem)
        kw = sp.extract_kw(stem)
        mark = ""
        if not bldg:
            mark = "  <-- bldg 未识别"
            warn += 1
        if GLUE_RE.search(stem):
            mark += "  <-- 楼栋/楼层粘连可疑（下游楼层会读错）"
            glue += 1
        print(f"{fn:<46} {bldg or '(空)':<8} {floor or '(空)':<8} {kw}{mark}")

    print("-" * 100)
    print(f"共 {len(files)} 张；bldg 未识别 {warn} 张；楼栋/楼层粘连可疑 {glue} 张")
    print("（未识别项应与本 skill 清单里的 [缺楼栋] 标记一一对应；粘连可疑应为 0）")


if __name__ == "__main__":
    main()
