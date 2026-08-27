#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
安全隐患自动填表 · 水印图片 OCR 辅助脚本
提取指定 docx 表格行的 col3 隐患图片，保存为文件，并尝试调用 tencentcloud-ocr 识别水印文字。

用法：
    python ocr_image.py DOCX --table T --row R [--out-dir DIR] [--ocr auto|off]

输出 JSON：
{
  "img_path": "/tmp/hazard_xxxx.jpg",
  "content_type": "image/jpeg",
  "ocr_text": "今日水印相机\n施工内容：3号楼四层临边防护栏杆破坏\n拍摄时间：2026.08.03 09:11",
  "is_watermark": true,
  "extracted_hazard": "3号楼四层临边防护栏杆破坏",
  "ocr_available": false,
  "ocr_error": "tencentcloud SDK not installed"
}
"""
import argparse
import base64
import json
import os
import sys
import tempfile
from docx import Document
from docx.oxml.ns import qn

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
}

# 常见水印 App 标识 + 施工照片常见字段
WATERMARK_MARKERS = [
    '今日水印相机', '水印相机', '施工内容', '拍摄时间', '地点：',
    '天气：', '项目名称', '监理单位', '施工单位',
]

# 用于判断是否为隐患文本的关键词（避免普通照片误识别）
HAZARD_KEYWORDS = [
    '防护', '栏杆', '围挡', '临边', '洞口', '电梯井', '脚手架', '架体',
    '电缆', '电线', '线缆', '绝缘', '电箱', '拖',
    '垃圾', '杂物', '材料', '积水', '截水', '防汛', '沙袋', '淹水',
    '安全帽', '未戴', '未系', '缺失', '缺少', '破损', '破坏', '损坏',
    '堆放', '堆积', '堵塞', '占用', '未封闭', '敞开',
]


def extract_cell_image(doc, table_or_idx, row_idx, col_idx=3):
    """返回 (image_blob, content_type) 或 None。

    支持传 Table 对象（推荐，避免封面表占位导致索引错位）或表索引 int。
    """
    if isinstance(table_or_idx, int):
        if table_or_idx >= len(doc.tables):
            return None
        table = doc.tables[table_or_idx]
    else:
        table = table_or_idx
    if table is None or row_idx >= len(table.rows):
        return None
    cell = table.rows[row_idx].cells[col_idx]
    drawings = cell._tc.findall('.//' + qn('w:drawing'))
    if not drawings:
        return None
    blips = cell._tc.findall('.//' + qn('a:blip'))
    for blip in blips:
        embed = blip.get(qn('r:embed'))
        if embed and embed in doc.part.rels:
            img_part = doc.part.rels[embed].target_part
            return img_part.blob, img_part.content_type
    return None


def save_image(blob, content_type, out_dir=None):
    """保存图片并返回绝对路径。"""
    ext_map = {
        'image/jpeg': 'jpg',
        'image/jpg': 'jpg',
        'image/png': 'png',
        'image/gif': 'gif',
        'image/bmp': 'bmp',
        'image/webp': 'webp',
        'image/tiff': 'tiff',
    }
    ext = ext_map.get(content_type, 'bin')
    if out_dir is None:
        out_dir = tempfile.gettempdir()
    os.makedirs(out_dir, exist_ok=True)
    name = f"hazard_{os.urandom(4).hex()}.{ext}"
    path = os.path.join(out_dir, name)
    with open(path, 'wb') as f:
        f.write(blob)
    return os.path.abspath(path)


def try_tencentcloud_ocr(image_path):
    """
    尝试调用 tencentcloud-ocr 高精度版。
    返回 (text: str, available: bool, error: str)
    """
    try:
        import tencentcloud
    except ImportError:
        return "", False, "tencentcloud SDK not installed (pip install tencentcloud-sdk-python)"

    secret_id = os.environ.get('TENCENTCLOUD_SECRET_ID')
    secret_key = os.environ.get('TENCENTCLOUD_SECRET_KEY')
    if not secret_id or not secret_key:
        return "", False, "TENCENTCLOUD_SECRET_ID / TENCENTCLOUD_SECRET_KEY not set"

    try:
        from tencentcloud.common import credential
        from tencentcloud.common.profile.client_profile import ClientProfile
        from tencentcloud.common.profile.http_profile import HttpProfile
        from tencentcloud.ocr.v20181119 import ocr_client, models

        cred = credential.Credential(secret_id, secret_key)
        http_profile = HttpProfile()
        client_profile = ClientProfile()
        client_profile.httpProfile = http_profile
        client = ocr_client.OcrClient(cred, "ap-guangzhou", client_profile)

        with open(image_path, 'rb') as f:
            b64 = base64.b64encode(f.read()).decode('utf-8')

        req = models.GeneralAccurateOCRRequest()
        req.ImageBase64 = b64
        req.UserAgent = "Skills"
        resp = client.GeneralAccurateOCR(req)
        lines = [td.DetectedText for td in resp.TextDetections]
        return "\n".join(lines), True, ""
    except Exception as e:
        return "", False, f"TencentCloud OCR error: {e}"


def is_watermark(text):
    """启发式判断图片中是否包含水印式隐患描述。"""
    if not text or not text.strip():
        return False
    # 有水印 App 或施工字段即视为水印
    if any(marker in text for marker in WATERMARK_MARKERS):
        return True
    # 有足够长度且包含隐患关键词
    lowered = text.lower()
    if len(text.strip()) >= 8 and any(k in lowered for k in HAZARD_KEYWORDS):
        return True
    return False


def extract_hazard_line(text):
    """从 OCR 文本中提取隐患描述行（优先“施工内容/隐患/问题”字段）。"""
    if not text:
        return ""
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        for prefix in ['施工内容', '隐患', '问题', '内容']:
            if prefix in line:
                # 按中文冒号/英文冒号/空格分割
                for sep in ['：', ':', ' ', ' ']:
                    if sep in line:
                        parts = line.split(sep, 1)
                        if len(parts) == 2 and parts[1].strip():
                            return parts[1].strip()
    # 无明确前缀：取最长非空行
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    return max(lines, key=len) if lines else ""


def main():
    ap = argparse.ArgumentParser(description='提取 docx 表格行隐患图片并尝试 OCR 水印')
    ap.add_argument('docx', help='源 docx 路径')
    ap.add_argument('--table', '-t', type=int, required=True, help='表格索引（从0开始）')
    ap.add_argument('--row', '-r', type=int, required=True, help='数据行索引（从0开始，表头为0）')
    ap.add_argument('--col', '-c', type=int, default=3, help='图片所在列，默认3=隐患图片')
    ap.add_argument('--out-dir', default=None, help='图片保存目录，默认系统临时目录')
    ap.add_argument('--ocr', choices=['auto', 'off'], default='auto',
                    help='是否尝试 OCR，auto=有SDK和凭证时调用（默认），off=仅提取图片')
    args = ap.parse_args()

    doc = Document(args.docx)
    result = {
        'img_path': '',
        'content_type': '',
        'ocr_text': '',
        'is_watermark': False,
        'extracted_hazard': '',
        'ocr_available': False,
        'ocr_error': '',
    }

    res = extract_cell_image(doc, args.table, args.row, args.col)
    if res is None:
        result['ocr_error'] = 'col3 无隐患图片或无法提取'
        print(json.dumps(result, ensure_ascii=False, indent=2))
        sys.exit(1)

    blob, content_type = res
    img_path = save_image(blob, content_type, args.out_dir)
    result['img_path'] = img_path
    result['content_type'] = content_type

    if args.ocr == 'auto':
        text, available, err = try_tencentcloud_ocr(img_path)
        result['ocr_text'] = text
        result['ocr_available'] = available
        result['ocr_error'] = err
        result['is_watermark'] = is_watermark(text)
        result['extracted_hazard'] = extract_hazard_line(text)

    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
