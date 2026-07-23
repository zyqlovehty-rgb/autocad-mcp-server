"""
AutoCAD COM 连接管理模块
负责检测、连接、启动 AutoCAD 实例
"""

import pythoncom
import win32com.client
import os
import re
from typing import Optional


# 全局缓存 AutoCAD 应用对象（每个线程需单独初始化 COM）
_acad_instance: Optional[win32com.client.CDispatch] = None
_acad_started_by_us: bool = False


def _find_autocad_executable() -> Optional[str]:
    """尝试从注册表查找 AutoCAD 可执行文件路径"""
    try:
        import winreg
        keys = [
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Autodesk\AutoCAD\R23.1\ACAD-7101:409"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Autodesk\AutoCAD\R23.1"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Autodesk\AutoCAD"),
            (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Autodesk\AutoCAD"),
        ]
        for hkey, path in keys:
            try:
                key = winreg.OpenKey(hkey, path)
                try:
                    for val_name in ["Executable", "Location", "InstallPath"]:
                        try:
                            val, _ = winreg.QueryValueEx(key, val_name)
                            if val and os.path.isfile(val):
                                return val
                            if val and os.path.isdir(val):
                                acad_exe = os.path.join(val, "acad.exe")
                                if os.path.isfile(acad_exe):
                                    return acad_exe
                        except FileNotFoundError:
                            continue
                finally:
                    winreg.CloseKey(key)
            except (FileNotFoundError, OSError):
                continue

        # 兜底搜索
        search_dirs = [
            os.environ.get("ProgramFiles", "C:\\Program Files"),
            os.environ.get("ProgramFiles(x86)", "C:\\Program Files (x86)"),
        ]
        for base in search_dirs:
            for root, dirs, files in os.walk(base):
                if "acad.exe" in files:
                    return os.path.join(root, "acad.exe")
                if root.count(os.sep) - base.count(os.sep) > 4:
                    dirs.clear()
    except Exception:
        pass
    return None


def get_acad(visible: bool = True) -> win32com.client.CDispatch:
    """
    获取 AutoCAD 应用对象。
    优先连接已运行的实例，若无则启动新实例。
    """
    global _acad_instance, _acad_started_by_us

    if _acad_instance is not None:
        try:
            _ = _acad_instance.Version
            return _acad_instance
        except Exception:
            _acad_instance = None

    pythoncom.CoInitialize()

    try:
        _acad_instance = win32com.client.GetObject("AutoCAD.Application")
        _acad_started_by_us = False
    except Exception:
        _acad_instance = win32com.client.Dispatch("AutoCAD.Application")
        try:
            _acad_instance.Visible = visible
        except Exception:
            pass
        _acad_started_by_us = True

    try:
        _acad_instance.Visible = visible
        if visible:
            try:
                _acad_instance.WindowState = 1  # acMax
            except Exception:
                pass
    except Exception:
        pass

    return _acad_instance


def get_active_document():
    """获取当前激活的文档对象"""
    acad = get_acad()
    return acad.ActiveDocument


def get_model_space():
    """获取当前文档的 ModelSpace"""
    doc = get_active_document()
    return doc.ModelSpace


def get_paper_space():
    """获取当前文档的 PaperSpace"""
    doc = get_active_document()
    return doc.PaperSpace


def ensure_document_open(dwg_path: Optional[str] = None):
    """确保有打开的文档。如果指定 dwg_path 则打开该文件，否则创建新文档。"""
    acad = get_acad()
    if dwg_path and os.path.isfile(dwg_path):
        try:
            doc = acad.Documents.Open(dwg_path)
            acad.ActiveDocument = doc
            return doc
        except Exception as e:
            raise RuntimeError(f"无法打开文件 {dwg_path}: {e}")
    else:
        try:
            doc = acad.Documents.Add()
            return doc
        except Exception as e:
            raise RuntimeError(f"无法创建新文档: {e}")


def acad_cleanup():
    """清理 COM 资源"""
    global _acad_instance, _acad_started_by_us
    _acad_instance = None
    _acad_started_by_us = False
    try:
        pythoncom.CoUninitialize()
    except Exception:
        pass


def utility():
    """获取当前文档的 Utility 对象"""
    doc = get_active_document()
    return doc.Utility


def get_preferences():
    """获取 AutoCAD 首选项"""
    acad = get_acad()
    return acad.Preferences


def get_ms_color(color_index: int):
    """将整数颜色索引转换为 COM 所需的变体"""
    return color_index
