# -*- coding: utf-8 -*-
"""Z043 -> Z042 改名归位（待发布），并回收站删除已作废的旧 Z042（8-5#设备开箱单）
- 用户已手动把正文编号改为 Z042
- 旧 Z042（_未发布\监理工程师通知单Z042.docx）作废，走回收站（可恢复），其 Z042_附图 目录保留
"""
import os, sys, shutil, ctypes
from ctypes import wintypes

BASE = r"D:\项目\黄石二中\16.【十六】监理通知及回复单、工作联系单、备忘录\1、监理通知及回复单\质量"
UNPUB = os.path.join(BASE, "_未发布")
SRC_Z043 = os.path.join(BASE, "监理工程师通知单Z043.docx")
OLD_Z042 = os.path.join(UNPUB, "监理工程师通知单Z042.docx")
NEW_Z042 = os.path.join(UNPUB, "监理工程师通知单Z042.docx")


def to_recycle_bin(paths):
    """SHFileOperationW + FOF_ALLOWUNDO -> 回收站"""
    FO_DELETE = 3
    FOF_SILENT = 0x0004
    FOF_NOCONFIRMATION = 0x0010
    FOF_ALLOWUNDO = 0x0040
    FOF_NOERRORUI = 0x0400

    class SHFILEOPSTRUCTW(ctypes.Structure):
        _fields_ = [("hwnd", wintypes.HWND),
                    ("wFunc", wintypes.UINT),
                    ("pFrom", wintypes.LPCWSTR),
                    ("pTo", wintypes.LPCWSTR),
                    ("fFlags", ctypes.c_uint16),
                    ("fAnyOperationsAborted", wintypes.BOOL),
                    ("hNameMappings", ctypes.c_void_p),
                    ("lpszProgressTitle", wintypes.LPCWSTR)]

    p = "\0".join(paths) + "\0\0"
    op = SHFILEOPSTRUCTW(None, FO_DELETE, p, None,
                         FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_NOERRORUI | FOF_SILENT,
                         False, None, None)
    rc = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    return rc


print("[1] 回收站删除旧 Z042：", OLD_Z042)
if os.path.exists(OLD_Z042):
    rc = to_recycle_bin([OLD_Z042])
    print("    SHFileOperation rc =", rc, "| 存在性复核 =", os.path.exists(OLD_Z042))
else:
    print("    文件不存在，跳过")

print("[2] 移动 Z043 -> _未发布\\监理工程师通知单Z042.docx")
if not os.path.exists(SRC_Z043):
    print("    !! 源文件不存在：", SRC_Z043)
    sys.exit(1)
if os.path.exists(NEW_Z042):
    print("    !! 目标已存在，为避免覆盖中止：", NEW_Z042)
    sys.exit(1)
try:
    shutil.move(SRC_Z043, NEW_Z042)
    print("    OK")
except PermissionError as e:
    print("    !! 文件被占用（可能仍在预览/Word 中打开）：", e)
    sys.exit(2)

for f in [SRC_Z043, NEW_Z042]:
    print("    exists", os.path.exists(f), "|", f)
print("    Z042_附图 保留：", os.path.isdir(os.path.join(UNPUB, "Z042_附图")))
