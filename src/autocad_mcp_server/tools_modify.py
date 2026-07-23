"""
修改编辑工具 - 移动/复制/旋转/缩放/镜像/修剪/延伸/偏移等
"""

from typing import List, Tuple, Optional, Any
import math
from . import cad_connection


def _point3d(x: float, y: float, z: float = 0.0):
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY, VT_R8
    import array
    return VARIANT(VT_ARRAY | VT_R8, array.array('d', [x, y, z]))


def _get_entities_by_layer(layer_name: str):
    """获取指定图层上的所有实体"""
    doc = cad_connection.get_active_document()
    ms = doc.ModelSpace
    entities = []
    for i in range(ms.Count):
        ent = ms.Item(i)
        try:
            if ent.Layer == layer_name:
                entities.append(ent)
        except Exception:
            pass
    return entities


def _get_last_entity():
    """获取最近添加的实体"""
    doc = cad_connection.get_active_document()
    ms = doc.ModelSpace
    if ms.Count > 0:
        return ms.Item(ms.Count - 1)
    return None


def _select_all() -> list:
    """获取模型空间所有实体"""
    ms = cad_connection.get_model_space()
    result = []
    for i in range(ms.Count):
        try:
            result.append(ms.Item(i))
        except Exception:
            pass
    return result


# ─── 选择与获取 ───

def get_entity_count() -> str:
    """获取当前图纸中实体总数"""
    ms = cad_connection.get_model_space()
    return f"当前图纸实体总数: {ms.Count}"


def select_by_layer(layer_name: str) -> str:
    """
    选择指定图层上的所有实体并返回数量。

    参数:
        layer_name: 图层名
    返回:
        选中实体数量
    """
    ents = _get_entities_by_layer(layer_name)
    doc = cad_connection.get_active_document()

    # 创建一个选择集
    sset = doc.SelectionSets.Add(f"_temp_{layer_name}")
    try:
        # 使用 SelectByLayer
        filter_type = [8]  # 图层过滤码
        filter_data = [layer_name]
        sset.SelectOnScreen()
        # 更可靠的：通过遍历
        for ent in ents:
            sset.AddItem(ent)
        return f"图层 '{layer_name}' 上有 {len(ents)} 个实体，选择集已创建"
    except Exception:
        return f"图层 '{layer_name}' 上有 {len(ents)} 个实体"


# ─── 变换操作 ───

def move_entity(entity_handle: Optional[str] = None,
                dx: float = 0, dy: float = 0,
                layer_name: Optional[str] = None) -> str:
    """
    移动实体。

    参数:
        entity_handle: 实体句柄（可选，不指定则移动最后一个实体）
        dx, dy: 位移向量
        layer_name: 图层名（可选，指定则移动该图层所有实体）
    返回:
        操作结果
    """
    if layer_name:
        ents = _get_entities_by_layer(layer_name)
    elif entity_handle:
        doc = cad_connection.get_active_document()
        ents = [doc.HandleToObject(entity_handle)]
    else:
        last = _get_last_entity()
        ents = [last] if last else []

    if not ents:
        return "错误: 没有找到要移动的实体"

    from_vec = _point3d(0, 0)
    to_vec = _point3d(dx, dy)

    count = 0
    for ent in ents:
        try:
            ent.Move(from_vec, to_vec)
            count += 1
        except Exception:
            pass

    return f"已移动 {count} 个实体: dx={dx}, dy={dy}"


def copy_entity(entity_handle: Optional[str] = None,
                dx: float = 0, dy: float = 0,
                layer_name: Optional[str] = None,
                count: int = 1) -> str:
    """
    复制实体。

    参数:
        entity_handle: 实体句柄（可选）
        dx, dy: 复制偏移
        layer_name: 图层名（可选）
        count: 复制份数
    返回:
        操作结果
    """
    if layer_name:
        ents = _get_entities_by_layer(layer_name)
    elif entity_handle:
        doc = cad_connection.get_active_document()
        ents = [doc.HandleToObject(entity_handle)]
    else:
        last = _get_last_entity()
        ents = [last] if last else []

    if not ents:
        return "错误: 没有找到要复制的实体"

    from_vec = _point3d(0, 0)
    to_vec = _point3d(dx, dy)

    copied = 0
    for ent in ents:
        for i in range(count):
            try:
                new_ent = ent.Copy()
                new_ent.Move(from_vec, to_vec)
                copied += 1
            except Exception:
                pass

    return f"已复制 {copied} 个实体: 偏移=({dx},{dy})"


def rotate_entity(
    center_x: float, center_y: float,
    angle: float,
    entity_handle: Optional[str] = None,
    layer_name: Optional[str] = None
) -> str:
    """
    旋转实体。

    参数:
        center_x, center_y: 旋转中心
        angle: 旋转角度（度）
        entity_handle: 实体句柄
        layer_name: 图层名
    返回:
        操作结果
    """
    if layer_name:
        ents = _get_entities_by_layer(layer_name)
    elif entity_handle:
        doc = cad_connection.get_active_document()
        ents = [doc.HandleToObject(entity_handle)]
    else:
        last = _get_last_entity()
        ents = [last] if last else []

    if not ents:
        return "错误: 没有找到要旋转的实体"

    base_pt = _point3d(center_x, center_y)
    rad = angle * math.pi / 180.0

    count = 0
    for ent in ents:
        try:
            ent.Rotate(base_pt, rad)
            count += 1
        except Exception:
            pass

    return f"已旋转 {count} 个实体: 中心=({center_x},{center_y}), 角度={angle}°"


def scale_entity(
    center_x: float, center_y: float,
    scale_factor: float,
    entity_handle: Optional[str] = None,
    layer_name: Optional[str] = None
) -> str:
    """
    缩放实体。

    参数:
        center_x, center_y: 缩放基点
        scale_factor: 缩放比例（<1 缩小，>1 放大）
        entity_handle: 实体句柄
        layer_name: 图层名
    返回:
        操作结果
    """
    if layer_name:
        ents = _get_entities_by_layer(layer_name)
    elif entity_handle:
        doc = cad_connection.get_active_document()
        ents = [doc.HandleToObject(entity_handle)]
    else:
        last = _get_last_entity()
        ents = [last] if [last] else []

    if not ents:
        return "错误: 没有找到要缩放的实体"

    base_pt = _point3d(center_x, center_y)

    count = 0
    for ent in ents:
        try:
            ent.ScaleEntity(base_pt, scale_factor)
            count += 1
        except Exception:
            pass

    return f"已缩放 {count} 个实体: 比例={scale_factor}"


def mirror_entity(
    pt1_x: float, pt1_y: float,
    pt2_x: float, pt2_y: float,
    entity_handle: Optional[str] = None,
    layer_name: Optional[str] = None,
    delete_source: bool = False
) -> str:
    """
    镜像实体。

    参数:
        pt1_x, pt1_y: 镜像线第一点
        pt2_x, pt2_y: 镜像线第二点
        entity_handle: 实体句柄
        layer_name: 图层名
        delete_source: 是否删除源对象
    返回:
        操作结果
    """
    if layer_name:
        ents = _get_entities_by_layer(layer_name)
    elif entity_handle:
        doc = cad_connection.get_active_document()
        ents = [doc.HandleToObject(entity_handle)]
    else:
        last = _get_last_entity()
        ents = [last] if last else []

    if not ents:
        return "错误: 没有找到要镜像的实体"

    pt1 = _point3d(pt1_x, pt1_y)
    pt2 = _point3d(pt2_x, pt2_y)

    count = 0
    for ent in ents:
        try:
            new_ent = ent.Mirror(pt1, pt2)
            if delete_source:
                ent.Delete()
            count += 1
        except Exception:
            pass

    return f"已镜像 {count} 个实体"


def offset_entity(distance: float, layer_name: Optional[str] = None) -> str:
    """
    偏移复制实体（仅支持直线、圆、弧、多段线）。

    参数:
        distance: 偏移距离（正数）
        layer_name: 图层名（可选，指定则偏移该图层所有实体）
    返回:
        操作结果
    """
    if layer_name:
        ents = _get_entities_by_layer(layer_name)
    else:
        last = _get_last_entity()
        ents = [last] if last else []

    if not ents:
        return "错误: 没有找到要偏移的实体"

    count = 0
    for ent in ents:
        try:
            ent.Offset(distance)
            count += 1
        except Exception:
            pass

    return f"已偏移 {count} 个实体: 距离={distance}"


def erase(entity_handle: Optional[str] = None, layer_name: Optional[str] = None) -> str:
    """
    删除实体。

    参数:
        entity_handle: 实体句柄
        layer_name: 图层名（删除整个图层上的实体）
    返回:
        操作结果
    """
    if layer_name:
        ents = _get_entities_by_layer(layer_name)
    elif entity_handle:
        doc = cad_connection.get_active_document()
        ents = [doc.HandleToObject(entity_handle)]
    else:
        last = _get_last_entity()
        ents = [last] if last else []

    if not ents:
        return "错误: 没有找到要删除的实体"

    count = 0
    for ent in ents:
        try:
            ent.Delete()
            count += 1
        except Exception:
            pass

    return f"已删除 {count} 个实体"


# ─── 属性修改 ───

def set_entity_property(
    property_name: str, value,
    entity_handle: Optional[str] = None,
    layer_name: Optional[str] = None
) -> str:
    """
    修改实体属性。

    参数:
        property_name: 属性名（如 "Layer", "Color", "Linetype", "Lineweight"）
        value: 属性值
        entity_handle: 实体句柄
        layer_name: 图层名
    返回:
        操作结果
    """
    if layer_name:
        ents = _get_entities_by_layer(layer_name)
    elif entity_handle:
        doc = cad_connection.get_active_document()
        ents = [doc.HandleToObject(entity_handle)]
    else:
        last = _get_last_entity()
        ents = [last] if last else []

    if not ents:
        return "错误: 没有找到实体"

    count = 0
    for ent in ents:
        try:
            setattr(ent, property_name, value)
            count += 1
        except Exception:
            pass

    return f"已修改 {count} 个实体的 {property_name} = {value}"


# ─── 缩放视图 ───

def zoom_extents() -> str:
    """缩放到图形范围"""
    doc = cad_connection.get_active_document()
    try:
        doc.Application.ZoomExtents()
        return "视图已缩放到图形范围"
    except Exception as e:
        return f"缩放失败: {e}"


def zoom_window(x1: float, y1: float, x2: float, y2: float) -> str:
    """
    窗口缩放。

    参数:
        x1, y1: 窗口左下角
        x2, y2: 窗口右上角
    """
    doc = cad_connection.get_active_document()
    try:
        corner1 = _point3d(x1, y1)
        corner2 = _point3d(x2, y2)
        doc.Application.ZoomWindow(corner1, corner2)
        return f"视图已缩放到窗口 ({x1},{y1})-({x2},{y2})"
    except Exception as e:
        return f"缩放失败: {e}"
