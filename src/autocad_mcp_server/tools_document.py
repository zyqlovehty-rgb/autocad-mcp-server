"""
文档操作工具 - 新建/打开/保存/导出/打印
"""

from typing import Optional
import os
from . import cad_connection


def _point3d(x: float, y: float, z: float = 0.0):
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY, VT_R8
    import array
    return VARIANT(VT_ARRAY | VT_R8, array.array('d', [x, y, z]))


def new_drawing(template: Optional[str] = None) -> str:
    """
    新建空白图纸。

    参数:
        template: 模板文件路径（可选，不指定则使用默认模板）
    返回:
        操作结果
    """
    acad = cad_connection.get_acad()
    try:
        if template and os.path.isfile(template):
            doc = acad.Documents.Add(template)
        else:
            doc = acad.Documents.Add()
        acad.ActiveDocument = doc
        return f"新建图纸: {doc.Name}"
    except Exception as e:
        return f"新建图纸失败: {e}"


def open_drawing(filepath: str) -> str:
    """
    打开已有 DWG 文件。

    参数:
        filepath: .dwg 文件路径
    返回:
        操作结果
    """
    if not os.path.isfile(filepath):
        return f"错误: 文件不存在 - {filepath}"

    acad = cad_connection.get_acad()
    try:
        doc = acad.Documents.Open(filepath)
        acad.ActiveDocument = doc
        return f"打开文件: {filepath}"
    except Exception as e:
        return f"打开文件失败: {e}"


def save_drawing(filepath: Optional[str] = None) -> str:
    """
    保存当前图纸。

    参数:
        filepath: 保存路径（可选，不指定则保存到当前路径）
    返回:
        操作结果
    """
    doc = cad_connection.get_active_document()
    try:
        if filepath:
            # 确保目录存在
            os.makedirs(os.path.dirname(os.path.abspath(filepath)), exist_ok=True)
            doc.SaveAs(filepath)
            return f"图纸已另存为: {filepath}"
        else:
            doc.Save()
            return f"图纸已保存: {doc.FullName}"
    except Exception as e:
        return f"保存失败: {e}"


def close_drawing(save: bool = True) -> str:
    """
    关闭当前图纸。

    参数:
        save: 是否保存更改
    返回:
        操作结果
    """
    doc = cad_connection.get_active_document()
    name = doc.Name
    try:
        doc.Close(save)
        return f"图纸 '{name}' 已关闭"
    except Exception as e:
        return f"关闭图纸失败: {e}"


def close_all_drawings(save: bool = True) -> str:
    """
    关闭所有图纸。

    参数:
        save: 是否保存更改
    """
    acad = cad_connection.get_acad()
    try:
        while acad.Documents.Count > 0:
            doc = acad.Documents.Item(0)
            doc.Close(save)
        return "所有图纸已关闭"
    except Exception as e:
        return f"关闭图纸失败: {e}"


def list_open_drawings() -> str:
    """
    列出当前打开的所有图纸。
    """
    acad = cad_connection.get_acad()
    result = []
    try:
        for i in range(acad.Documents.Count):
            doc = acad.Documents.Item(i)
            is_active = ""
            try:
                if doc == acad.ActiveDocument:
                    is_active = " [当前]"
            except Exception:
                pass
            result.append(f"  {doc.Name}{is_active}")
        if not result:
            return "没有打开的图纸"
        return "已打开的图纸:\n" + "\n".join(result)
    except Exception as e:
        return f"获取图纸列表失败: {e}"


def export_to_pdf(filepath: str, plot_config_name: str = "Model") -> str:
    """
    将当前图纸导出为 PDF。

    参数:
        filepath: PDF 文件保存路径
        plot_config_name: 打印配置名称（默认 "Model"，可用 "Layout1" 等）
    返回:
        操作结果
    """
    doc = cad_connection.get_active_document()
    try:
        # 确保目录存在
        os.makedirs(os.path.dirname(os.path.abspath(filepath)), exist_ok=True)

        # 使用 Export 方法导出为 PDF
        # AutoCAD 2020 支持原生 PDF 导出
        doc.Export(filepath.replace(".pdf", ""), "PDF")
        return f"PDF 已导出: {filepath}"
    except Exception as e:
        return f"PDF 导出失败: {e}"



def export_to_dxf(filepath: str) -> str:
    """
    将当前图纸导出为 DXF 格式。

    参数:
        filepath: DXF 文件路径
    返回:
        操作结果
    """
    doc = cad_connection.get_active_document()
    try:
        os.makedirs(os.path.dirname(os.path.abspath(filepath)), exist_ok=True)
        doc.SaveAs(filepath)
        return f"DXF 已导出: {filepath}"
    except Exception as e:
        return f"DXF 导出失败: {e}"


def plot_to_pdf(filepath: str, paper_size: str = "A4", orientation: str = "landscape",
                plot_scale: float = 1.0, plot_area: str = "extents") -> str:
    """
    使用打印功能输出 PDF（支持更多打印设置）。

    参数:
        filepath: PDF 文件路径
        paper_size: 纸张大小（"A4", "A3", "A2", "A1", "A0"）
        orientation: 方向（"landscape"/"portrait"）
        plot_scale: 打印比例
        plot_area: 打印区域（"display"/"extents"/"limits"/"view"/"window"）
    返回:
        操作结果
    """
    import array
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY, VT_I2

    doc = cad_connection.get_active_document()
    try:
        os.makedirs(os.path.dirname(os.path.abspath(filepath)), exist_ok=True)

        # 创建 PlotConfiguration
        plot_cfg = doc.PlotConfigurations.Add(f"TempPlot_{hash(filepath)}")

        # 设置打印机为 DWG to PDF
        plot_cfg.ConfigName = "DWG To PDF.pc3"

        # 设置纸张大小
        paper_map = {
            "A4": "ISO_A4_(210.00_x_297.00_MM)",
            "A3": "ISO_A3_(297.00_x_420.00_MM)",
            "A2": "ISO_A2_(420.00_x_594.00_MM)",
            "A1": "ISO_A1_(594.00_x_841.00_MM)",
            "A0": "ISO_A0_(841.00_x_1189.00_MM)",
            "A4_L": "ISO_A4_(210.00_x_297.00_MM)",
            "A3_L": "ISO_A3_(297.00_x_420.00_MM)",
            "A2_L": "ISO_A2_(420.00_x_594.00_MM)",
        }
        canonical = paper_map.get(paper_size.upper(), "ISO_A4_(210.00_x_297.00_MM)")
        plot_cfg.CanonicalMediaName = canonical

        # 设置方向
        if orientation.lower() == "landscape":
            plot_cfg.PlotRotation = 0  # 0 degree
        else:
            plot_cfg.PlotRotation = 1  # 90 degrees

        # 设置打印区域
        area_map = {
            "display": 0,
            "extents": 1,
            "limits": 2,
            "view": 3,
            "window": 4,
        }
        plot_cfg.PlotType = area_map.get(plot_area.lower(), 1)

        # 设置打印比例
        plot_cfg.UseStandardScale = False
        plot_cfg.StdScale = 0  # Custom scale
        plot_cfg.ScaleFitToPaper = False
        plot_cfg.CustomScale = plot_scale

        # 居中打印
        plot_cfg.CenterPlot = True

        # 执行打印
        doc.PlotToFile(filepath, plot_cfg.Name)

        # 删除临时配置
        try:
            plot_cfg.Delete()
        except Exception:
            pass

        return f"PDF 已打印: {filepath} (纸张={paper_size}, 比例=1:{plot_scale:.2f})"
    except Exception as e:
        return f"PDF 打印失败: {e}"
