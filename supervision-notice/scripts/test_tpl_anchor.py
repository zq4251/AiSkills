# -*- coding: utf-8 -*-
"""模板锚点回归测试：以新建的《监理工程师通知单模板（质量类）.docx》（= Z037 原样）为锚点，
生成 有图版 / 无图版 各一份到临时目录，验证：
  1) 含图版：脚本自动补「下页附质量问题图片」提示行（不再需调用方手工补）
  2) 无图版：提示行与图片表均不残留，主表格独占
  3) 输出到临时目录，不污染正式目录
"""
import sys, os
sys.path.insert(0, r"C:\Users\张谦\.workbuddy\skills\supervision-notice\scripts")
from gen_notice import build_notice, verify
from docx import Document

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单"
TPL = os.path.join(BASE, "监理工程师通知单模板（质量类）.docx")
TMP = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tpl_test")
os.makedirs(TMP, exist_ok=True)

ARCH_IMG = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量\Z037_附图\Z037-附图1_5#综合楼一层梁板柱混凝土外观.jpg"

COMMON = dict(
    recipient="中交第三公路工程局有限公司",
    subject="【模板回归测试】关于测试部位混凝土外观质量缺陷的质量问题",
    intro="我方现场巡视发现，测试部位混凝土外观质量存在以下缺陷：",
    problem="模板锚点回归测试用文本，仅验证版式与元素顺序，不作为正式文件使用。",
    orders=["测试指令一；", "测试指令二；", "测试指令三；", "测试指令四，整改完成后报项目监理机构复查验收。"],
    issue_date="2026年09月15日",
)

# ---- 有图版 ----
OUT1 = os.path.join(TMP, "T_含图版.docx")
build_notice(TPL, OUT1, "Z099", "Z037", images=[ARCH_IMG], **COMMON)
print("[含图版]", OUT1, "图片数=", verify(OUT1))
d = Document(OUT1)
print("  tables:", len(d.tables))
for p in d.paragraphs:
    if p.text.strip():
        print("   P:", p.text.strip()[:45])

# ---- 无图版 ----
OUT2 = os.path.join(TMP, "T_无图版.docx")
build_notice(TPL, OUT2, "Z099", "Z037", images=None, **COMMON)
print("[无图版]", OUT2, "图片数=", verify(OUT2))
d2 = Document(OUT2)
print("  tables:", len(d2.tables))
for p in d2.paragraphs:
    if p.text.strip():
        print("   P:", p.text.strip()[:45])
