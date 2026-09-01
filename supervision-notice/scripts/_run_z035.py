# -*- coding: utf-8 -*-
"""生成 Z035：5#综合楼构造柱、屋面挑檐混凝土施工质量缺陷 整改通知
模板：Z034（最新质量类无图样本）；新号 Z035；
3 张现场照片，按用户要求以 2×2 网格排在第二页（右下格留空）。"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gen_notice import build_notice, verify

SRC = r'D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量\监理工程师通知单Z034.docx'
OUT = r'D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量\监理工程师通知单Z035.docx'

RECIPIENT = '中交第三公路工程局有限公司'
SUBJECT = '关于5#综合楼构造柱、屋面挑檐混凝土施工质量缺陷的整改通知'

INTRO = '我方于【待填：巡查日期】对5#综合楼进行日常质量巡查时发现，现场存在以下施工质量问题：'

PROBLEM = (
    '该楼栋构造柱及屋面挑檐等部位混凝土施工质量缺陷普遍存在，'
    '主要表现为蜂窝、孔洞、露筋、表面裂缝及混凝土不密实等外观与内在质量缺陷，'
    '与《混凝土结构工程施工质量验收规范》GB 50204-2015 第 8.1.1 条、第 8.2.1 条'
    '关于现浇结构外观质量及主控项目的一般规定不符，'
    '削弱构件承载力与耐久性，存在质量隐患。'
)

ORDERS = [
    '立即停止5#综合楼相关部位后续混凝土施工，对构造柱、屋面挑檐等已施工部位'
    '开展全面排查并形成问题清单报送项目监理机构；',
    '对存在蜂窝、孔洞、露筋等质量缺陷的部位，按《混凝土结构工程施工规范》'
    'GB 50666-2011 第 8.4 节要求凿除缺陷至密实混凝土基底并清理湿润，'
    '采用高一级强度等级细石混凝土或聚合物砂浆分层压实抹平，做好养护及隐蔽验收记录；',
    '严格落实混凝土浇筑、振捣与养护工艺，构造柱节点处须加强振捣避免漏振，'
    '屋面挑檐等悬挑构件应按设计及规范要求设置可靠支撑，待同条件养护试块强度'
    '达到设计要求后方可拆除承重模板与支撑；',
    '上述整改完成后，施工单位应组织自检合格并形成书面整改回复，'
    '报送项目监理机构申请复查验收。',
]

ISSUE_DATE = '【待填：签发日期】'

IMGS = [
    r'C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-08\05a36e147ca6e9efd79dda69ef81f7a3\a41b647f0c63e1310f50698e284baf9f.jpg',
    r'C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-08\05a36e147ca6e9efd79dda69ef81f7a3\901dcb3b50a079061db02962e54414a7.jpg',
    r'C:\Users\张谦\Documents\xwechat_files\zhang_qian_fbdd\temp\RWTemp\2026-08\05a36e147ca6e9efd79dda69ef81f7a3\3933b9694afcba0f566f2e66f2eaf1e6.jpg',
]

build_notice(
    SRC, OUT, 'Z035', 'Z034',
    RECIPIENT, SUBJECT, INTRO, PROBLEM, ORDERS,
    ISSUE_DATE, images=IMGS,
)
print('生成完成:', OUT)
print('图片数:', verify(OUT))
