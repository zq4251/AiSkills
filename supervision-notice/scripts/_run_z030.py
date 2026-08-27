# -*- coding: utf-8 -*-
"""生成 Z030：构造柱后设/墙体拉结筋预埋不足 质量通知单"""
import sys
sys.path.insert(0, r'C:\Users\张谦\DoubaoWork\skills\supervision-notice\scripts')
from gen_notice import build_notice, verify

SRC = r'D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量\监理工程师通知单Z029.docx'
OUT = r'D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量\监理工程师通知单Z030.docx'

# 致: 单位（本项目固定）
RECIPIENT = '中交第三公路工程局有限公司'

# 事由：部位待用户补全
SUBJECT = '关于【待填：楼栋及具体部位】砌体拉结筋预埋长度不足的质量整改通知'

# 引言：巡查日期/部位待补全
INTRO = '我方于【待填：巡查日期】对【待填：楼栋及具体部位】进行日常质量巡查时发现，现场存在以下施工质量问题：'

# 问题描述：用户口述 verbatim 因果关系 + 规范条款
PROBLEM = (
    '该部位构造柱未与砌体施工同步设置，事后植入造成对应位置墙体拉结筋'
    '预埋长度不足，与设计要求及《砌体结构工程施工质量验收规范》'
    'GB 50203-2011 第 5.2.4 条关于砌体与构造柱之间拉结筋设置的相关规定不符。'
    '该问题削弱构造柱与砌体的可靠连接，影响结构整体抗震性能，存在质量隐患。'
)

# 整改指令：四条，末条闭环
ORDERS = [
    '立即停止该部位上部砌体施工，对已砌筑墙体拉结筋设置情况开展全面排查，'
    '形成问题清单并报送项目监理机构；',
    '对拉结筋长度不足、与构造柱连接不可靠的部位，按设计及规范要求采取植筋补强处理，'
    '植筋深度、数量、间距应符合设计图纸及《砌体结构工程施工质量验收规范》'
    'GB 50203-2011 第 5.2.4 条要求，并做好隐蔽工程验收记录；',
    '构造柱与砌体交接处应按设计要求设置马牙槎，先退后进、凹凸尺寸一致，'
    '构造柱钢筋及拉结筋的绑扎、连接应符合《混凝土结构工程施工质量验收规范》'
    'GB 50204-2015 相关规定，严禁事后凿洞植筋代替同步预埋；',
    '上述整改完成后，施工单位应组织自检合格并形成书面整改回复，'
    '报送项目监理机构申请复查验收。',
]

# 签发日期
ISSUE_DATE = '【待填：签发日期】'

# 现场照片：2 张
IMGS = [
    r'C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-08\05a36e147ca6e9efd79dda69ef81f7a3\47bd4bd5c526eda4af59130520911b0e.jpg',
    r'C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-08\05a36e147ca6e9efd79dda69ef81f7a3\6681c4b314dbb211ee272e545fbe53f9.jpg',
]

build_notice(
    SRC, OUT, 'Z030', 'Z029',
    RECIPIENT, SUBJECT, INTRO, PROBLEM, ORDERS,
    ISSUE_DATE, images=IMGS,
)
print('生成完成:', OUT)
print('图片数:', verify(OUT))
