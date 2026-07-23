"""
基础绘图工具 - 线条、圆、弧、多段线、矩形、多边形等
"""

import win32com.client
from typing import Optional, List, Tuple
from . import cad_connection


# ─── 辅助: 坐标转换 ───

def _point3d(x: float, y: float, z: float = 0.0) -> win32com.client.VARIANT:
    """将坐标转为 AutoCAD 所需的变体数组"""
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY, VT_R8
    import array
    return VARIANT(VT_ARRAY | VT_R8, array.array('d', [x, y, z]))


def _variant_vt(data, vt_type):
    """创建指定类型的变体"""
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY
    return VARIANT(VT_ARRAY | vt_type, data)


# ─── 工具函数 ───

def draw_line(
    start_x: float, start_y: float,
    end_x: float, end_y: float,
    layer: str = "0"
) -> str:
    """
    在 AutoCAD 中画一条直线。

    参数:
        start_x: 起点 X 坐标
        start_y: 起点 Y 坐标
        end_x: 终点 X 坐标
        end_y: 终点 Y 坐标
        layer: 图层名（默认 "0"）
    返回:
        创建的直线对象信息
    """
    ms = cad_connection.get_model_space()
    start_pt = _point3d(start_x, start_y)
    end_pt = _point3d(end_x, end_y)
    # 确保 AutoCAD 连接有效
    cad_connection.get_acad()
    line = ms.AddLine(start_pt, end_pt)
    line.Layer = layer
    return f"Line: ({start_x},{start_y}) -> ({end_x},{end_y}), layer={layer}"


def draw_circle(
    center_x: float, center_y: float,
    radius: float,
    layer: str = "0"
) -> str:
    """
    在 AutoCAD 中画一个圆。

    参数:
        center_x: 圆心 X 坐标
        center_y: 圆心 Y 坐标
        radius: 半径
        layer: 图层名
    返回:
        创建的圆对象信息
    """
    ms = cad_connection.get_model_space()
    center = _point3d(center_x, center_y)
    circle = ms.AddCircle(center, radius)
    circle.Layer = layer
    return f"Circle: center=({center_x},{center_y}), radius={radius}, layer={layer}"


def draw_arc(
    center_x: float, center_y: float,
    radius: float,
    start_angle: float, end_angle: float,
    layer: str = "0"
) -> str:
    """
    在 AutoCAD 中画一段弧。

    参数:
        center_x: 圆心 X
        center_y: 圆心 Y
        radius: 半径
        start_angle: 起始角度（度）
        end_angle: 终止角度（度）
        layer: 图层名
    返回:
        创建的弧对象信息
    """
    ms = cad_connection.get_model_space()
    center = _point3d(center_x, center_y)
    # AutoCAD 用弧度
    arc = ms.AddArc(center, radius, start_angle * 3.14159265 / 180.0, end_angle * 3.14159265 / 180.0)
    arc.Layer = layer
    return f"Arc: center=({center_x},{center_y}), radius={radius}, angle={start_angle}->{end_angle}, layer={layer}"


def draw_polyline(
    points: List[Tuple[float, float]],
    closed: bool = False,
    layer: str = "0"
) -> str:
    """
    在 AutoCAD 中画一条多段线。

    参数:
        points: 顶点坐标列表 [(x1,y1), (x2,y2), ...]
        closed: 是否闭合
        layer: 图层名
    返回:
        创建的多段线信息
    """
    import array
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY, VT_R8

    ms = cad_connection.get_model_space()
    # 构建一维数组: [x1, y1, z1, x2, y2, z2, ...]
    coords = []
    for pt in points:
        coords.extend([pt[0], pt[1], 0.0])
    coord_array = VARIANT(VT_ARRAY | VT_R8, array.array('d', coords))
    pline = ms.AddPolyline(coord_array)
    pline.Closed = closed
    pline.Layer = layer
    n = len(points)
    return f"Polyline: {n} vertices, closed={closed}, layer={layer}"


def draw_rectangle(
    x1: float, y1: float,
    x2: float, y2: float,
    layer: str = "0"
) -> str:
    """
    在 AutoCAD 中画一个矩形（多段线方式）。

    参数:
        x1, y1: 左下角坐标
        x2, y2: 右上角坐标
        layer: 图层名
    返回:
        创建的矩形信息
    """
    pts = [(x1, y1), (x2, y1), (x2, y2), (x1, y2)]
    return draw_polyline(pts, closed=True, layer=layer)


def draw_polygon(
    center_x: float, center_y: float,
    radius: float, sides: int,
    inscribed: bool = True,
    layer: str = "0"
) -> str:
    """
    在 AutoCAD 中画一个正多边形。

    参数:
        center_x, center_y: 中心点
        radius: 半径（外接圆或内切圆）
        sides: 边数
        inscribed: True 为外接于圆，False 为内切于圆
        layer: 图层名
    返回:
        创建的多边形信息
    """
    import math
    ms = cad_connection.get_model_space()
    center = _point3d(center_x, center_y)
    # 使用 AutoCAD 的 AddPolygon 方法 (通过 Utility)
    util = cad_connection.utility()
    # 计算顶点坐标
    pts = []
    angle_offset = -math.pi / 2  # 从顶部开始
    for i in range(sides):
        angle = angle_offset + 2 * math.pi * i / sides
        if inscribed:
            r = radius
        else:
            r = radius / math.cos(math.pi / sides)
        pts.append((center_x + r * math.cos(angle), center_y + r * math.sin(angle)))
    return draw_polyline(pts, closed=True, layer=layer)


def draw_ellipse(
    center_x: float, center_y: float,
    major_axis_x: float, major_axis_y: float,
    radius_ratio: float,
    layer: str = "0"
) -> str:
    """
    在 AutoCAD 中画一个椭圆。

    参数:
        center_x, center_y: 中心点
        major_axis_x, major_axis_y: 主轴方向向量
        radius_ratio: 短轴与长轴比例
        layer: 图层名
    返回:
        创建的椭圆信息
    """
    ms = cad_connection.get_model_space()
    center = _point3d(center_x, center_y)
    major = _point3d(major_axis_x, major_axis_y)
    ellipse = ms.AddEllipse(center, major, radius_ratio)
    ellipse.Layer = layer
    return f"Ellipse: center=({center_x},{center_y}), ratio={radius_ratio}, layer={layer}"


def draw_point(
    x: float, y: float,
    layer: str = "0"
) -> str:
    """
    在 AutoCAD 中画一个点。

    参数:
        x, y: 坐标
        layer: 图层名
    """
    ms = cad_connection.get_model_space()
    pt = _point3d(x, y)
    point = ms.AddPoint(pt)
    point.Layer = layer
    return f"Point: ({x},{y}), layer={layer}"


def draw_xline(
    point_x: float, point_y: float,
    direction_x: float, direction_y: float,
    layer: str = "0"
) -> str:
    """
    在 AutoCAD 中画一条构造线（无限长直线）。

    参数:
        point_x, point_y: 经过点
        direction_x, direction_y: 方向向量
        layer: 图层名
    """
    ms = cad_connection.get_model_space()
    pt = _point3d(point_x, point_y)
    dir_vec = _point3d(direction_x, direction_y)
    xline = ms.AddXline(pt, dir_vec)
    xline.Layer = layer
    return f"Xline: through=({point_x},{point_y}), direction=({direction_x},{direction_y}), layer={layer}"


def draw_ray(
    point_x: float, point_y: float,
    direction_x: float, direction_y: float,
    layer: str = "0"
) -> str:
    """
    在 AutoCAD 中画一条射线。

    参数:
        point_x, point_y: 起点
        direction_x, direction_y: 方向向量
        layer: 图层名
    """
    ms = cad_connection.get_model_space()
    pt = _point3d(point_x, point_y)
    dir_vec = _point3d(direction_x, direction_y)
    ray = ms.AddRay(pt, dir_vec)
    ray.Layer = layer
    return f"Ray: from=({point_x},{point_y}), direction=({direction_x},{direction_y}), layer={layer}"


def draw_spline(
    fit_points: List[Tuple[float, float]],
    degree: int = 3,
    layer: str = "0"
) -> str:
    """
    在 AutoCAD 中画一条样条曲线。

    参数:
        fit_points: 拟合点列表 [(x1,y1), (x2,y2), ...]
        degree: 样条曲线阶数
        layer: 图层名
    返回:
        创建的样条曲线信息
    """
    import array
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY, VT_R8

    ms = cad_connection.get_model_space()
    # 构建拟合点数组
    coords = []
    for pt in fit_points:
        coords.extend([pt[0], pt[1], 0.0])
    coord_array = VARIANT(VT_ARRAY | VT_R8, array.array('d', coords))
    # start/end tangents (零向量表示自然边界)
    start_tan = VARIANT(VT_ARRAY | VT_R8, array.array('d', [0.0, 0.0, 0.0]))
    end_tan = VARIANT(VT_ARRAY | VT_R8, array.array('d', [0.0, 0.0, 0.0]))
    spline = ms.AddSpline(coord_array, start_tan, end_tan)
    spline.Layer = layer
    return f"Spline: {len(fit_points)} fit points, degree={degree}, layer={layer}"
