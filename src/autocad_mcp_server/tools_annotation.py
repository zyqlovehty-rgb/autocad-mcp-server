"""
标注与注释工具 - 文字、尺寸标注、引线等
"""

from typing import Optional, List, Tuple
from . import cad_connection


def _point3d(x: float, y: float, z: float = 0.0):
    """将坐标转为 AutoCAD 所需的变体数组"""
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY, VT_R8
    import array
    return VARIANT(VT_ARRAY | VT_R8, array.array('d', [x, y, z]))


# ─── 文字工具 ───

def add_text(
    text: str,
    x: float, y: float,
    height: float = 2.5,
    rotation: float = 0.0,
    layer: str = "0",
    horizontal_align: str = "left",
    style: str = "Standard"
) -> str:
    """
    在 AutoCAD 中添加单行文字。

    参数:
        text: 文字内容
        x, y: 插入点坐标
        height: 文字高度（默认 2.5）
        rotation: 旋转角度（度）
        layer: 图层名
        horizontal_align: 水平对齐方式（"left"/"center"/"right"）
        style: 文字样式
    返回:
        操作结果
    """
    ms = cad_connection.get_model_space()
    ins_pt = _point3d(x, y)

    txt = ms.AddText(text, ins_pt, height)
    txt.Layer = layer

    if rotation != 0:
        txt.Rotation = rotation * 3.14159265 / 180.0

    try:
        txt.StyleName = style
    except Exception:
        pass

    # 对齐方式
    align_map = {
        "left": 0,     # acLeft
        "center": 1,   # acCenter
        "right": 2,    # acRight
        "align": 3,    # acAlign
        "middle": 4,   # acMiddle
        "fit": 5,      # acFit
    }
    align_code = align_map.get(horizontal_align.lower(), 0)
    if align_code > 0:
        try:
            txt.Alignment = align_code
            # 某些对齐方式需要重新设置 text alignment point
            if align_code in (1, 2, 4):
                txt.TextAlignmentPoint = ins_pt
        except Exception:
            pass

    return f"Text: '{text}' at ({x},{y}), height={height}, layer={layer}"


def add_mtext(
    text: str,
    x1: float, y1: float,
    x2: float, y2: float,
    height: float = 2.5,
    layer: str = "0",
    attachment: str = "tl",
    style: str = "Standard"
) -> str:
    """
    在 AutoCAD 中添加多行文字。

    参数:
        text: 文字内容（支持 \\P 换行）
        x1, y1: 文本框左下角
        x2, y2: 文本框右上角
        height: 文字高度
        layer: 图层名
        attachment: 附着点（"tl"=左上, "tc"=中上, "tr"=右上, "ml"=左中, "mc"=正中, "mr"=右中, "bl"=左下, "bc"=中下, "br"=右下）
        style: 文字样式
    返回:
        操作结果
    """
    ms = cad_connection.get_model_space()
    corner1 = _point3d(x1, y1)
    corner2 = _point3d(x2, y2)

    mtext = ms.AddMText(corner1, corner2.width, text)
    mtext.Layer = layer
    mtext.Height = height

    try:
        mtext.StyleName = style
    except Exception:
        pass

    # 附着点映射
    attach_map = {
        "tl": 1, "tc": 2, "tr": 3,
        "ml": 4, "mc": 5, "mr": 6,
        "bl": 7, "bc": 8, "br": 9,
    }
    attach_code = attach_map.get(attachment.lower(), 5)
    try:
        mtext.AttachmentPoint = attach_code
    except Exception:
        pass

    return f"MText added, layer={layer}, height={height}"


# ─── 尺寸标注工具 ───

def add_dim_linear(
    x1: float, y1: float,
    x2: float, y2: float,
    dim_line_x: float, dim_line_y: float,
    layer: str = "0"
) -> str:
    """
    添加线性尺寸标注（水平或垂直）。

    参数:
        x1, y1: 第一条延伸线起点
        x2, y2: 第二条延伸线起点
        dim_line_x, dim_line_y: 尺寸线位置
        layer: 图层名
    返回:
        操作结果
    """
    ms = cad_connection.get_model_space()
    pt1 = _point3d(x1, y1)
    pt2 = _point3d(x2, y2)
    dim_pt = _point3d(dim_line_x, dim_line_y)

    dim = ms.AddDimLinear(pt1, pt2, dim_pt)
    dim.Layer = layer
    return f"Linear dimension: ({x1},{y1}) -> ({x2},{y2}), layer={layer}"


def add_dim_aligned(
    x1: float, y1: float,
    x2: float, y2: float,
    dim_line_x: float, dim_line_y: float,
    layer: str = "0"
) -> str:
    """
    添加对齐尺寸标注。

    参数:
        x1, y1: 第一条延伸线起点
        x2, y2: 第二条延伸线起点
        dim_line_x, dim_line_y: 尺寸线位置
        layer: 图层名
    """
    ms = cad_connection.get_model_space()
    pt1 = _point3d(x1, y1)
    pt2 = _point3d(x2, y2)
    dim_pt = _point3d(dim_line_x, dim_line_y)

    dim = ms.AddDimAligned(pt1, pt2, dim_pt)
    dim.Layer = layer
    return f"Aligned dimension: ({x1},{y1}) -> ({x2},{y2}), layer={layer}"


def add_dim_angular(
    center_x: float, center_y: float,
    x1: float, y1: float,
    x2: float, y2: float,
    text_x: float, text_y: float,
    layer: str = "0"
) -> str:
    """
    添加角度尺寸标注。

    参数:
        center_x, center_y: 顶点坐标
        x1, y1: 第一条线上一点
        x2, y2: 第二条线上一点
        text_x, text_y: 文字位置
        layer: 图层名
    """
    ms = cad_connection.get_model_space()
    center = _point3d(center_x, center_y)
    pt1 = _point3d(x1, y1)
    pt2 = _point3d(x2, y2)
    text_pt = _point3d(text_x, text_y)

    dim = ms.AddDimAngular(center, pt1, pt2, text_pt)
    dim.Layer = layer
    return f"Angular dimension, layer={layer}"


def add_dim_diameter(
    chord_x: float, chord_y: float,
    far_x: float, far_y: float,
    leader_length: float = 1.0,
    layer: str = "0"
) -> str:
    """
    添加直径尺寸标注（用于圆或弧）。

    参数:
        chord_x, chord_y: 弦上一点（圆上）
        far_x, far_y: 对侧一点
        leader_length: 引线长度
        layer: 图层名
    """
    ms = cad_connection.get_model_space()
    chord_pt = _point3d(chord_x, chord_y)
    far_pt = _point3d(far_x, far_y)

    dim = ms.AddDimDiametric(chord_pt, far_pt, leader_length)
    dim.Layer = layer
    return f"Diameter dimension, layer={layer}"


def add_dim_radius(
    chord_x: float, chord_y: float,
    leader_length: float = 1.0,
    layer: str = "0"
) -> str:
    """
    添加半径尺寸标注。

    参数:
        chord_x, chord_y: 弧或圆上一点
        leader_length: 引线长度
        layer: 图层名
    """
    ms = cad_connection.get_model_space()
    chord_pt = _point3d(chord_x, chord_y)

    dim = ms.AddDimRadial(chord_pt, leader_length)
    dim.Layer = layer
    return f"Radius dimension, layer={layer}"


# ─── 引线工具 ───

def add_leader(
    points: List[Tuple[float, float]],
    text: Optional[str] = None,
    layer: str = "0"
) -> str:
    """
    添加引线注释。

    参数:
        points: 引线顶点列表 [(x1,y1), (x2,y2), ...]
        text: 注释文字（可选）
        layer: 图层名
    返回:
        操作结果
    """
    import array
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY, VT_R8

    ms = cad_connection.get_model_space()

    # 构建顶点数组
    coords = []
    for pt in points:
        coords.extend([pt[0], pt[1], 0.0])
    coord_array = VARIANT(VT_ARRAY | VT_R8, array.array('d', coords))

    leader = ms.AddLeader(coord_array)
    leader.Layer = layer

    if text:
        try:
            leader.Annotation = ms.AddText(text, _point3d(points[-1][0], points[-1][1]), 2.5)
        except Exception:
            pass

    return f"Leader: {len(points)} points, layer={layer}"


# ─── 公差工具 ───

def add_tolerance(
    text: str,
    x: float, y: float,
    layer: str = "0"
) -> str:
    """
    添加形位公差标注。

    参数:
        text: 公差符号和数值
        x, y: 插入点
        layer: 图层名
    """
    ms = cad_connection.get_model_space()
    ins_pt = _point3d(x, y)
    tolerance = ms.AddTolerance(text, ins_pt)
    tolerance.Layer = layer
    return f"Tolerance: '{text}' at ({x},{y}), layer={layer}"
