"""WPS COM 后端 —— 通过 COM 自动化接口操控 WPS Office。

本模块是 CLI 与 WPS Office 之间的桥梁。利用 Windows COM 接口
（KWPS.Application / KET.Application / KWPP.Application）实现：

- 文档的创建、打开和保存
- 内容编辑（文字、表格、演示文稿）
- 格式导出（PDF、DOCX、XLSX、PPTX 等）

要求：Windows 系统 + WPS Office（已安装）+ pywin32

WPS COM ProgID:
  KWPS.Application  → WPS 文字（类 Word）
  KET.Application   → WPS 表格（类 Excel）
  KWPP.Application  → WPS 演示（类 PPT）
"""

import os
import sys
import time
import subprocess
from typing import Optional, Tuple

# COM 常量 —— 与 Microsoft Office 兼容
wdFormatDocumentDefault = 16      # .docx（默认）
wdFormatPDF = 17                  # .pdf
wdFormatTemplate = 1              # .dot
wdFormatText = 2                  # .txt
wdFormatTextLineBreaks = 3        # .txt（带换行）
wdFormatDOSText = 4               # .txt（DOS）
wdFormatDOSTextLineBreaks = 5     # .txt（DOS 带换行）
wdFormatRTF = 6                   # .rtf
wdFormatHTML = 8                  # .html（Office 2000+）
wdFormatWebArchive = 9            # .mhtml
wdFormatFilteredHTML = 10         # .html（过滤后）
wdFormatXML = 11                  # .xml
wdFormatDocument97 = 0            # .doc（97-2003）
wdFormatXMLDocument = 12          # .docx（XML）
wdFormatFlatXML = 19              # .xml（Flat OPC）
wdFormatOpenDocumentText = 23     # .odt
wdFormatXPS = 18                  # .xps

# Excel 格式常量
xlOpenXMLWorkbook = 51            # .xlsx
xlWorkbookDefault = 51            # .xlsx
xlCSV = 6                         # .csv
xlCSVUTF8 = 62                    # .csv（UTF-8）
xlCSVMSDOS = 24                   # .csv（MS-DOS）
xlHtml = 44                       # .html
xlTextPrinter = 36                # .prn
xlExcel9795 = 43                  # .xls（95）
xlWorkbookNormal = -4143          # .xls（97-2003）
xlPDF = 0                         # PDF

# PPT 格式常量
ppSaveAsPresentation = 1          # .pptx
ppSaveAsPowerPoint7 = 2           # .ppt（95）
ppSaveAsPowerPoint4 = 3           # .ppt（4.0）
ppSaveAsPowerPoint3 = 4           # .ppt（3.0）
ppSaveAsPDF = 32                  # .pdf
ppSaveAsHTML = 12                 # .html
ppSaveAsOpenXMLPresentation = 1   # .pptx
ppSaveAsOpenXMLShow = 36          # .ppsx

# WPS COM ProgID 映射
PROGID_MAP = {
    "writer": "KWPS.Application",
    "wps": "KWPS.Application",
    "calc": "KET.Application",
    "et": "KET.Application",
    "impress": "KWPP.Application",
    "wpp": "KWPP.Application",
}

# Microsoft Office COM ProgID 映射（与 WPS 的 VBA 对象模型高度兼容）
MS_PROGID_MAP = {
    "writer": "Word.Application",
    "wps": "Word.Application",
    "calc": "Excel.Application",
    "et": "Excel.Application",
    "impress": "PowerPoint.Application",
    "wpp": "PowerPoint.Application",
}

# 后端选择：CLI_ANYTHING_OFFICE=ms | wps | auto（默认 ms：优先 Microsoft Office）
OFFICE_BACKEND = os.environ.get("CLI_ANYTHING_OFFICE", "ms").strip().lower()

# 记录每个文档类型实际使用的后端（"wps" 或 "ms"），供 save_as / export_pdf 分支使用
_ACTIVE_BACKEND = {}

_DOC_TYPE_ALIASES = {
    "writer": "writer", "wps": "writer", "word": "writer",
    "calc": "calc", "et": "calc", "excel": "calc",
    "impress": "impress", "wpp": "impress", "powerpoint": "impress",
}


def _canonical_type(app_type: str) -> str:
    return _DOC_TYPE_ALIASES.get((app_type or "").lower(), (app_type or "").lower())


def is_ms_backend(app_type: str = "writer") -> bool:
    """当前文档类型是否走 Microsoft Office 后端。"""
    return _ACTIVE_BACKEND.get(_canonical_type(app_type)) == "ms"


def backup_existing(path: str):
    """覆盖写文件前先备份原文件到同目录的 .cli-anything-backups/ 下。

    返回备份文件的绝对路径；若目标文件不存在则返回 None。
    """
    abs_path = os.path.abspath(path)
    if not os.path.isfile(abs_path):
        return None
    import datetime
    import shutil

    backup_dir = os.path.join(os.path.dirname(abs_path), ".cli-anything-backups")
    os.makedirs(backup_dir, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    name = os.path.basename(abs_path)
    dest = os.path.join(backup_dir, f"{name}.{ts}.bak")
    idx = 1
    while os.path.exists(dest):
        dest = os.path.join(backup_dir, f"{name}.{ts}-{idx}.bak")
        idx += 1
    shutil.copy2(abs_path, dest)
    return dest

# WPS 可执行文件搜索路径
WPS_PATHS = [
    os.path.join(os.environ.get("LOCALAPPDATA", ""),
                 r"Kingsoft\WPS Office"),
    os.path.join(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"),
                 r"Kingsoft\WPS Office"),
    os.path.join(os.environ.get("PROGRAMFILES", r"C:\Program Files"),
                 r"Kingsoft\WPS Office"),
    r"C:\Program Files (x86)\Kingsoft\WPS Office",
    r"C:\Program Files\Kingsoft\WPS Office",
]

# 格式映射表
FORMAT_SAVEAS_MAP = {
    "writer": {
        "docx": wdFormatDocumentDefault,
        "doc": wdFormatDocument97,
        "pdf": wdFormatPDF,
        "txt": wdFormatDOSTextLineBreaks,
        "html": wdFormatFilteredHTML,
        "rtf": wdFormatRTF,
        "xml": wdFormatXMLDocument,
        "odt": wdFormatOpenDocumentText,
        "xps": wdFormatXPS,
    },
    "calc": {
        "xlsx": xlOpenXMLWorkbook,
        "xls": xlWorkbookNormal,
        "csv": xlCSVUTF8,
        "html": xlHtml,
        "pdf": xlPDF,
    },
    "impress": {
        "pptx": ppSaveAsOpenXMLPresentation,
        "ppt": ppSaveAsPowerPoint7,
        "pdf": ppSaveAsPDF,
        "html": ppSaveAsHTML,
    },
}


def find_wps_executable() -> str:
    """查找 WPS 可执行文件路径。

    遍历已知安装目录，返回最新版本 wps.exe 路径。
    """
    candidates = []
    for base in WPS_PATHS:
        if not os.path.isdir(base):
            continue
        for item in os.listdir(base):
            item_path = os.path.join(base, item)
            if not os.path.isdir(item_path):
                continue
            wps_exe = os.path.join(item_path, "office6", "wps.exe")
            if os.path.isfile(wps_exe):
                candidates.append(wps_exe)

    if candidates:
        candidates.sort(reverse=True)
        return candidates[0]

    # 搜索 PATH
    for name in ("wps.exe", "wps"):
        import shutil
        path = shutil.which(name)
        if path:
            return path

    return "wps.exe"


def find_wps(app_type: str = "writer"):
    """获取 WPS COM Application 对象。

    Args:
        app_type: 应用类型 —— "writer" / "calc" / "impress"

    Returns:
        win32com COM Dispatch 对象

    Raises:
        RuntimeError: 无法创建 WPS COM 对象（WPS 未安装或版本不支持）
        ValueError: 不支持的应用类型
    """
    key = (app_type or "").lower()
    if key not in PROGID_MAP:
        raise ValueError(
            f"不支持的应用类型: {app_type}。有效值: {', '.join(sorted(set(PROGID_MAP.keys())))}"
        )

    try:
        import win32com.client
        import pythoncom
    except ImportError:
        raise RuntimeError("缺少 pywin32 库。请运行: pip install pywin32")

    pythoncom.CoInitialize()
    canon = _canonical_type(app_type)
    mode = OFFICE_BACKEND
    candidates = []
    if mode in ("wps", "auto"):
        candidates.append(("wps", PROGID_MAP[key]))
    if mode in ("ms", "office", "msoffice", "auto"):
        candidates.append(("ms", MS_PROGID_MAP[key]))

    errors = []
    for backend, progid in candidates:
        try:
            if backend == "ms":
                # DispatchEx 强制启动独立进程，避免附着到用户正在使用的 Office 窗口
                app = win32com.client.DispatchEx(progid)
                # 安全加固：编程打开文档时强制禁用宏（msoAutomationSecurityForceDisable=3），
                # 防止文档里的 AutoOpen 等宏在自动化过程中被执行；关闭弹窗提示。
                try:
                    app.AutomationSecurity = 3
                except Exception:
                    pass
                try:
                    app.DisplayAlerts = False
                except Exception:
                    pass
            else:
                app = win32com.client.Dispatch(progid)
            _ACTIVE_BACKEND[canon] = backend
            return app
        except Exception as e:
            errors.append(f"{progid}: {e}")

    raise RuntimeError(
        f"无法创建 {app_type} COM 对象。已尝试: {'; '.join(errors)}。"
        f"请确认 WPS Office 或 Microsoft Office 已正确安装"
        f"（可用环境变量 CLI_ANYTHING_OFFICE=wps|ms|auto 指定后端）。"
    )


def get_version(app=None) -> str:
    """获取 WPS 版本号。

    Args:
        app: WPS COM Application 对象（可选，如未提供则创建临时对象）

    Returns:
        版本号字符串（如 "12.0"）
    """
    if app is None:
        app = find_wps("writer")
        try:
            return app.Version
        finally:
            quit_app(app)
    return app.Version


def create_document(app, doc_type: str = "writer"):
    """在 WPS 中创建新文档。

    Args:
        app: WPS COM Application 对象
        doc_type: 文档类型 —— "writer" / "calc" / "impress"

    Returns:
        COM Document 对象
    """
    if doc_type in ("writer", "wps"):
        return app.Documents.Add()
    elif doc_type in ("calc", "et"):
        return app.Workbooks.Add()
    elif doc_type in ("impress", "wpp"):
        return app.Presentations.Add()
    else:
        raise ValueError(f"不支持的文档类型: {doc_type}")


def open_document(app, path: str):
    """打开现有文档。

    Args:
        app: WPS COM Application 对象
        path: 文件路径

    Returns:
        COM Document 对象
    """
    abs_path = os.path.abspath(path)
    if not os.path.exists(abs_path):
        raise FileNotFoundError(f"文件不存在: {abs_path}")

    ext = os.path.splitext(abs_path)[1].lower()
    if ext in (".doc", ".docx", ".wps", ".wpt", ".rtf", ".txt", ".dot", ".dotx"):
        return app.Documents.Open(abs_path)
    elif ext in (".xls", ".xlsx", ".et", ".csv", ".xlt", ".xltx"):
        return app.Workbooks.Open(abs_path)
    elif ext in (".ppt", ".pptx", ".dps", ".dpt", ".pot", ".potx"):
        return app.Presentations.Open(abs_path)
    else:
        raise ValueError(f"不支持的文件格式: {ext}")


def save_as(doc, path: str, doc_type: str = "writer", format_name: str = None):
    """另存为指定格式。

    Args:
        doc: COM Document 对象
        path: 输出路径
        doc_type: 文档类型
        format_name: 格式名称（docx/pdf/xlsx/pptx/csv 等），
                     为 None 时根据扩展名自动判断

    Returns:
        保存的绝对路径
    """
    abs_path = os.path.abspath(path)
    os.makedirs(os.path.dirname(abs_path), exist_ok=True)

    if format_name is None:
        ext = os.path.splitext(abs_path)[1].lower().lstrip(".")
        format_name = ext

    formats = FORMAT_SAVEAS_MAP.get(doc_type, {})
    fmt_const = formats.get(format_name)
    ms = is_ms_backend(doc_type)

    if fmt_const is None:
        # 格式不在映射表中，尝试直接保存
        if ms and _canonical_type(doc_type) != "writer":
            doc.SaveAs(abs_path)
        else:
            doc.SaveAs2(abs_path)
        return abs_path

    if ms:
        # MS Office: 只有 Word Document 有 SaveAs2；Excel / PowerPoint 用 SaveAs
        if _canonical_type(doc_type) == "writer":
            doc.SaveAs2(abs_path, FileFormat=fmt_const)
        else:
            if _canonical_type(doc_type) == "impress":
                # MS PowerPoint 的格式常量与 WPS 不同（pptx=24, ppsx=28, ppt 97-2003=1）
                fmt_const = {"pptx": 24, "ppsx": 28, "ppt": 1}.get(format_name, fmt_const)
            doc.SaveAs(abs_path, FileFormat=fmt_const)
    else:
        doc.SaveAs2(abs_path, FileFormat=fmt_const)
    return abs_path


def export_pdf(doc, output_path: str, doc_type: str = "writer"):
    """导出为 PDF。

    Args:
        doc: COM Document 对象
        output_path: 输出 PDF 路径
        doc_type: 文档类型

    Returns:
        输出的绝对路径
    """
    abs_path = os.path.abspath(output_path)
    os.makedirs(os.path.dirname(abs_path), exist_ok=True)
    canon = _canonical_type(doc_type)

    if is_ms_backend(doc_type):
        # MS Office 各应用的 PDF 导出签名不同
        if canon == "writer":
            doc.ExportAsFixedFormat(abs_path, 17)       # Word: (OutputFileName, ExportFormat=wdFormatPDF)
        elif canon == "calc":
            doc.ExportAsFixedFormat(0, abs_path)        # Excel: (Type=xlTypePDF, Filename)
        else:
            doc.SaveAs(abs_path, ppSaveAsPDF)           # PowerPoint: SaveAs(FileName, ppSaveAsPDF=32)
    elif canon == "impress":
        doc.SaveAs(abs_path, ppSaveAsPDF)
    else:
        doc.ExportAsFixedFormat(abs_path, 17)  # 17 = wdFormatPDF
    return abs_path


def close_document(doc, save: bool = False):
    """关闭文档。

    Args:
        doc: COM Document 对象
        save: 是否在关闭前保存
    """
    try:
        if save:
            doc.Save()
    except Exception:
        pass
    # 显式不保存，避免隐藏窗口弹出“是否保存”模态框导致进程挂起
    try:
        doc.Close(SaveChanges=False)
        return
    except Exception:
        pass
    try:
        if not save:
            doc.Saved = True
    except Exception:
        pass
    try:
        doc.Close()
    except Exception:
        pass  # 忽略已关闭的文档错误


def quit_app(app, force: bool = False):
    """退出 WPS 应用程序。

    Args:
        app: WPS COM Application 对象
        force: 是否强制退出（不提示保存）
    """
    try:
        try:
            app.DisplayAlerts = False
        except Exception:
            pass
        app.Quit()
    except Exception:
        pass  # 忽略已退出的错误


def kill_all_wps_processes():
    """终止所有 WPS 相关后台进程（用于清理残留）。"""
    wps_names = ["wps.exe", "et.exe", "wpp.exe", "wpscloudsvr.exe"]
    for name in wps_names:
        try:
            subprocess.run(
                ["taskkill", "/F", "/IM", name, "/T"],
                capture_output=True, text=True,
            )
        except Exception:
            pass


def is_wps_running() -> bool:
    """检查是否有 WPS 进程在运行。"""
    try:
        result = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq wps.exe"],
            capture_output=True, text=True,
        )
        return "wps.exe" in result.stdout.lower()
    except Exception:
        return False


def get_doc_type_from_ext(path: str) -> str:
    """根据文件扩展名判断文档类型。

    Returns:
        "writer" / "calc" / "impress"
    """
    ext = os.path.splitext(path)[1].lower()
    if ext in (".doc", ".docx", ".wps", ".rtf", ".txt", ".odt"):
        return "writer"
    elif ext in (".xls", ".xlsx", ".et", ".csv"):
        return "calc"
    elif ext in (".ppt", ".pptx", ".dps"):
        return "impress"
    return "writer"


def read_document_content(doc, doc_type: str = "writer") -> str:
    """读取文档全部文字内容。

    Args:
        doc: COM Document 对象
        doc_type: 文档类型

    Returns:
        文档的全部文字内容
    """
    if doc_type == "writer":
        return doc.Content.Text
    elif doc_type == "calc":
        # 读取所有工作表的全部已使用范围
        texts = []
        for ws in doc.Worksheets:
            try:
                used = ws.UsedRange
                texts.append(str(used.Value))
            except Exception:
                pass
        return "\n".join(texts)
    elif doc_type == "impress":
        texts = []
        for slide in doc.Slides:
            for shape in slide.Shapes:
                if hasattr(shape, "TextFrame") and shape.TextFrame.HasText:
                    texts.append(shape.TextFrame.TextRange.Text)
        return "\n".join(texts)
    return ""


def get_document_properties(doc) -> dict:
    """提取文档属性。

    Returns:
        包含文档基本属性的字典
    """
    info = {}
    try:
        info["name"] = doc.Name
    except Exception:
        pass
    try:
        info["path"] = doc.FullName
    except Exception:
        pass
    try:
        info["saved"] = doc.Saved
    except Exception:
        pass
    return info
