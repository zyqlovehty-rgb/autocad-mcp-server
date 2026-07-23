"""
查询测量工具 - 距离/面积/坐标查询
"""

import math
from typing import Optional, List, Tuple
from . import cad_connection


def _point3d(x: float, y: float, z: float = 0.0):
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY, VT_R8
    import array
    return VARIANT(VT_ARRAY | VT_R8, array.array('d', [x, y, z]))


def get_distance(x1: float, y1: float, x2: float, y2: float) -> str:
    """
    计算两点之间的距离。

    参数:
        x1, y1: 第一点坐标
        x2, y2: 第二点坐标
    返回:
        距离信息
    """
    dx = x2 - x1
    dy = y2 - y1
    dist = math.sqrt(dx**2 + dy**2)
    angle = math.degrees(math.atan2(dy, dx))
    return f"距离 = {dist:.4f}, 角度 = {angle:.2f}°, ΔX = {dx:.4f}, ΔY = {dy:.4f}"


def get_area_from_points(points: str) -> str:
    """
    通过多边形顶点计算面积。

    参数:
        points: 顶点坐标 "x1,y1;x2,y2;x3,y3;..."（至少 3 个点，自动闭合）
    返回:
        面积信息
    """
    pts = []
    for seg in points.split(";"):
        seg = seg.strip()
        if not seg:
            continue
        parts = seg.split(",")
        if len(parts) >= 2:
            pts.append((float(parts[0]), float(parts[1])))

    if len(pts) < 3:
        return "错误: 至少需要 3 个点"

    # 鞋带公式计算多边形面积
    n = len(pts)
    area = 0.0
    for i in range(n):
        j = (i + 1) % n
        area += pts[i][0] * pts[j][1]
        area -= pts[j][0] * pts[i][1]
    area = abs(area) / 2.0

    # 计算周长
    perimeter = 0.0
    for i in range(n):
        j = (i + 1) % n
        dx = pts[j][0] - pts[i][0]
        dy = pts[j][1] - pts[i][1]
        perimeter += math.sqrt(dx**2 + dy**2)

    return f"面积 = {area:.4f}, 周长 = {perimeter:.4f}"


def get_entity_info(handle: Optional[str] = None) -> str:
    """
    查询实体的详细信息。

    参数:
        handle: 实体句柄（可选，不指定则查询最后一个实体）
    返回:
        实体信息
    """
    ms = cad_connection.get_model_space()

    if handle:
        doc = cad_connection.get_active_document()
        try:
            ent = doc.HandleToObject(handle)
        except Exception:
            return f"错误: 找不到句柄 '{handle}' 的实体"
    else:
        if ms.Count > 0:
            ent = ms.Item(ms.Count - 1)
        else:
            return "错误: 图纸为空"

    info = []
    try:
        info.append(f"对象类型: {ent.EntityName}")
    except Exception:
        pass

    try:
        info.append(f"句柄: {ent.Handle}")
    except Exception:
        pass

    try:
        info.append(f"图层: {ent.Layer}")
    except Exception:
        pass

    try:
        info.append(f"颜色: {ent.Color}")
    except Exception:
        pass

    try:
        info.append(f"线型: {ent.Linetype}")
    except Exception:
        pass

    try:
        info.append(f"线宽: {ent.Lineweight}")
    except Exception:
        pass

    # 获取坐标
    try:
        coords = ent.Coordinates
        if coords:
            pts_desc = []
            n = min(len(coords) // 2, 10)  # 最多显示 10 个点
            for i in range(n):
                pts_desc.append(f"({coords[i*2]:.4f},{coords[i*2+1]:.4f})")
            if len(coords) // 2 > 10:
                pts_desc.append(f"... 共 {len(coords) // 2} 个顶点")
            info.append(f"坐标: {' '.join(pts_desc)}")
    except Exception:
        pass

    # 获取长度
    try:
        length = ent.Length
        info.append(f"长度: {length:.4f}")
    except Exception:
        pass

    # 获取面积
    try:
        area = ent.Area
        info.append(f"面积: {area:.4f}")
    except Exception:
        pass

    # 获取圆心/半径
    try:
        center = ent.Center
        info.append(f"中心: ({center[0]:.4f},{center[1]:.4f})")
    except Exception:
        pass

    try:
        radius = ent.Radius
        info.append(f"半径: {radius:.4f}")
    except Exception:
        pass

    return "\n".join(info)


def list_entities(layer: Optional[str] = None, entity_type: Optional[str] = None) -> str:
    """
    列出当前图纸中的实体。

    参数:
        layer: 图层过滤器（可选）
        entity_type: 实体类型过滤器（如 "AcDbLine", "AcDbCircle"，可选）
    返回:
        实体列表
    """
    ms = cad_connection.get_model_space()
    result = []
    count_total = 0
    count_filtered = 0

    for i in range(ms.Count):
        count_total += 1
        try:
            ent = ms.Item(i)
            ent_name = ent.EntityName
            ent_layer = ent.Layer

            # 应用过滤器
            if layer and ent_layer != layer:
                continue
            if entity_type and ent_name != entity_type:
                continue

            count_filtered += 1

            # 获取句柄
            try:
                handle = ent.Handle
            except Exception:
                handle = "?"

            # 获取描述
            desc_parts = [f"#{handle}", ent_name, f"图层:{ent_layer}"]

            try:
                if hasattr(ent, 'Length'):
                    desc_parts.append(f"长度:{ent.Length:.2f}")
            except Exception:
                pass

            try:
                if hasattr(ent, 'Area'):
                    desc_parts.append(f"面积:{ent.Area:.2f}")
            except Exception:
                pass

            result.append("  " + " | ".join(desc_parts))
        except Exception:
            pass

    if not result:
        return f"没有找到匹配的实体 (总计 {count_total})"
    
    header = f"共 {count_filtered}/{count_total} 个实体"
    if layer:
        header += f", 图层={layer}"
    if entity_type:
        header += f", 类型={entity_type}"
    
    return header + ":\n" + "\n".join(result)


def undo() -> str:
    """
    撤销上一步操作。
    """
    doc = cad_connection.get_active_document()
    try:
        doc.Application.Undo()
        return "已撤销"
    except Exception as e:
        return f"撤销失败: {e}"


def redo() -> str:
    """
    重做上一步撤销的操作。
    """
    doc = cad_connection.get_active_document()
    try:
        doc.Application.Redo()
        return "已重做"
    except Exception as e:
        return f"重做失败: {e}"
