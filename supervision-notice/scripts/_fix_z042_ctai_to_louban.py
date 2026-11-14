# -*- coding: utf-8 -*-
"""Z042 内容更正：承台 -> 楼板（用户 2026-10-22 15:03 裁定）
仅做文本替换，版式/行高/落款参数一律不动。
"""
import os, shutil
from docx import Document

P = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量\_未发布\监理工程师通知单Z042.docx"
BAK = P.replace(".docx", "_备份_20261022_承台改楼板前.docx")

NEW = {
    # 段序: (run序号, 新文本)
    1: [(1, "关于8-3#、8-4#、8-5#宿舍楼卫生间改主下水管道破坏结构楼板的质量问题")],
    5: [(0, "2、直接剔凿卫生间楼板穿越管道，孔洞未经设计确认，削弱楼板截面及配筋；")],
    7: [(0, "上述行为违反《建设工程质量管理条例》第二十八条“不得擅自修改工程设计”的规定，亦不符合规范关于受力构件不得擅自开孔剔凿、楼板受损须经原设计单位验算并出具补强方案的规定。")],
    9: [(0, "1、立即停止8-3#、8-4#、8-5#宿舍楼卫生间管道改道及楼板开孔、剔凿作业，已开凿孔洞保持原状、围护并挂牌，严禁回填覆盖；")],
    11: [(0, "3、按设计认可的补强方案处理损伤楼板，孔洞周边疏松混凝土清理至密实，留存隐蔽验收影像；")],
}

shutil.copyfile(P, BAK)
print("备份:", os.path.basename(BAK))

d = Document(P)
c = d.tables[0].rows[0].cells[0]
for idx, items in NEW.items():
    for ri, txt in items:
        c.paragraphs[idx].runs[ri].text = txt

d.save(P)

# 回读
d2 = Document(P)
c2 = d2.tables[0].rows[0].cells[0]
print("--- 回读 ---")
for i, p in enumerate(c2.paragraphs):
    print(i, "|", p.text)
full = "\n".join(p.text for p in c2.paragraphs)
print("残留'承台':", "承台" in full)
