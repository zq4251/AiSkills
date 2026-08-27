#!/usr/bin/env python3
"""
_pdf_text.py — 发票 PDF 文本提取与结构化解析（共享模块）

提供：
  - extract_text(pdf_path): 提取整本 PDF 的文本内容
  - parse_invoice(text):    从文本中解析 (发票号, 金额, 开票日期)

解析基于中文增值税电子发票常见版式（发票号码 / 价税合计 / 开票日期）。
若文本为空或解析不到关键字段，调用方应标记为「需 OCR / 人工核对」。
"""

import re
from pypdf import PdfReader

# 发票号码 / 发票代码：8~20 位连续数字
INVOICE_NO_RE = re.compile(r'(?:发票号码|发票代码)\D{0,10}?(\d{8,20})')

# 价税合计（小写）：优先匹配带 ¥ 的金额
AMOUNT_RE = re.compile(r'价税合计[\s\S]{0,90}?[¥￥]\s*([\d,]+\.\d{2})')
# 兜底：合计金额 / 金额合计 附近的数字
AMOUNT_RE2 = re.compile(r'(?:价税合计|合计金额|金额合计)\D{0,24}?([\d,]+\.\d{2})')

# 开票日期：2024-01-23 / 2024年01月23日 / 2024/01/23
DATE_RE = re.compile(r'(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})')


def extract_text(pdf_path):
    """提取 PDF 全部页文本，失败返回空字符串。"""
    try:
        reader = PdfReader(pdf_path)
        parts = []
        for page in reader.pages:
            try:
                parts.append(page.extract_text() or "")
            except Exception:
                pass
        return "\n".join(parts)
    except Exception:
        return ""


def parse_invoice(text):
    """
    解析发票核心字段。
    返回 (invoice_no, amount, date)
      - invoice_no: str 或 None
      - amount:     float 或 None
      - date:       'YYYY-MM-DD' 或 None
    """
    # 发票号
    no = None
    m = INVOICE_NO_RE.search(text)
    if m:
        no = m.group(1)

    # 金额
    amt = None
    m = AMOUNT_RE.search(text) or AMOUNT_RE2.search(text)
    if m:
        try:
            amt = float(m.group(1).replace(',', ''))
        except Exception:
            amt = None

    # 日期
    dt = None
    m = DATE_RE.search(text)
    if m:
        try:
            dt = f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
        except Exception:
            dt = None

    return no, amt, dt


def text_quality(text):
    """粗略判断文本是否足够（用于提示是否需要 OCR）。"""
    return len(text.strip()) >= 20
