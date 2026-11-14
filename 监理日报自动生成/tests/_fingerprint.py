# -*- coding: utf-8 -*-
"""docx 指纹：只取与版式/内容相关的稳定量，规避 ZIP 时间戳与图片压缩差异。

指纹字段：
  text_sha1   全部 w:t 文本按文档顺序拼接后的 sha1（空白归一）
  tables      [[rows, cols], ...]
  blips       a:blip 数量（图片数）
  paras       w:p 数量
  chars       文本总字符数
"""
import hashlib
import json
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def fingerprint(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml")
    root = ET.fromstring(xml)

    texts = []
    for node in root.iter(W + "t"):
        if node.text:
            texts.append(node.text)
    full = re.sub(r"\s+", "", "".join(texts))

    tables = []
    for tbl in root.iter(W + "tbl"):
        rows = tbl.findall(W + "tr")
        ncol = len(rows[0].findall(W + "tc")) if rows else 0
        tables.append([len(rows), ncol])

    blips = len(list(root.iter(A + "blip")))
    paras = len(list(root.iter(W + "p")))

    return {
        "text_sha1": hashlib.sha1(full.encode("utf-8")).hexdigest(),
        "tables": tables,
        "blips": blips,
        "paras": paras,
        "chars": len(full),
    }


def diff(fp_a, fp_b):
    """返回差异说明列表（空 = 一致）。"""
    out = []
    for k in ("text_sha1", "tables", "blips", "paras", "chars"):
        if fp_a.get(k) != fp_b.get(k):
            out.append(f"{k}: {fp_a.get(k)} != {fp_b.get(k)}")
    return out


if __name__ == "__main__":
    fp = fingerprint(sys.argv[1])
    print(json.dumps(fp, ensure_ascii=False, indent=2))
