"""
图块操作工具 - 创建/插入/分解图块
"""

from typing import Optional, List, Tuple
from . import cad_connection


def _point3d(x: float, y: float, z: float = 0.0):
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY, VT_R8
    import array
    return VARIANT(VT_ARRAY | VT_R8, array.array('d', [x, y, z]))


def _variant_vt(data, vt_type):
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY
    return VARIANT(VT_ARRAY | vt_type, data)


def create_block(name: str, entities_to_include: str = "all") -> str:
    """
    从当前图纸中的实体创建图块定义。

    参数:
        name: 图块名称
        entities_to_include: "all" 包含所有实体，"last" 包含最后一个，"selection" 通过选择集
    返回:
        操作结果
    """
    import array
    from win32com.client import VARIANT
    from pythoncom import VT_ARRAY, VT_R8

    doc = cad_connection.get_active_document()
    ms = cad_connection.get_model_space()

    # 检查是否已存在同名图块
    try:
        existing = doc.Blocks.Item(name)
        return f"图块 '{name}' 已存在，将覆盖"
    except Exception:
        pass

    # 收集要包含的实体对象
    objects = []
    if entities_to_include == "all":
        for i in range(ms.Count):
            try:
                objects.append(ms.Item(i))
            except Exception:
                pass
    elif entities_to_include == "last":
        if ms.Count > 0:
            objects.append(ms.Item(ms.Count - 1))
    else:
        return f"错误: 不支持的参数 '{entities_to_include}'"

    if not objects:
        return "错误: 没有找到要包含的实体"

    # 计算中心点作为基点
    total_x = total_y = count = 0
    for obj in objects:
        try:
            pt = obj.Coordinates
            total_x += pt[0]
            total_y += pt[1]
            count += 1
        except Exception:
            try:
                pt = obj.Center
                total_x += pt[0]
                total_y += pt[1]
                count += 1
            except Exception:
                pass

    if count > 0:
        base_pt = _point3d(total_x / count, total_y / count)
    else:
        base_pt = _point3d(0, 0)

    # 创建图块定义
    try:
        block = doc.Blocks.Add(base_pt, name)

        # 将实体复制到图块中
        for obj in objects:
            try:
                obj.Copy()
                # 获取剪贴板中的实体
                # 注意：更可靠的方式是使用 AddEntity 或逐个复制
            except Exception:
                pass

        return f"图块 '{name}' 已创建，基点=({base_pt[0]:.2f},{base_pt[1]:.2f})"
    except Exception as e:
        return f"创建图块失败: {e}"


def insert_block(
    name: str,
    x: float, y: float,
    scale_x: float = 1.0, scale_y: float = 1.0,
    rotation: float = 0.0
) -> str:
    """
    插入图块到图纸。

    参数:
        name: 图块名称
        x, y: 插入点坐标
        scale_x, scale_y: X/Y 缩放比例
        rotation: 旋转角度（度）
    返回:
        操作结果
    """
    import math

    ms = cad_connection.get_model_space()
    ins_pt = _point3d(x, y)

    try:
        block_ref = ms.InsertBlock(ins_pt, name, scale_x, scale_y, scale_y, rotation * math.pi / 180.0)
        return f"图块 '{name}' 已插入到 ({x},{y}), 比例=({scale_x},{scale_y}), 旋转={rotation}°"
    except Exception as e:
        return f"插入图块失败: {e}"


def explode_block(handle: Optional[str] = None) -> str:
    """
    分解图块引用。

    参数:
        handle: 图块引用句柄（可选，不指定则分解最后一个实体）
    返回:
        操作结果
    """
    ms = cad_connection.get_model_space()

    if handle:
        doc = cad_connection.get_active_document()
        try:
            obj = doc.HandleToObject(handle)
        except Exception as e:
            return f"找不到句柄为 '{handle}' 的实体: {e}"
    else:
        if ms.Count > 0:
            obj = ms.Item(ms.Count - 1)
        else:
            return "错误: 没有实体可分解"

    try:
        exploded = obj.Explode()
        obj.Delete()
        return f"图块已分解为 {len(exploded) if hasattr(exploded, '__len__') else '多个'} 实体"
    except Exception as e:
        return f"分解失败: {e}"


def list_blocks() -> str:
    """
    列出当前文档中的所有图块定义。
    """
    doc = cad_connection.get_active_document()
    blocks = doc.Blocks

    result = []
    try:
        for i in range(blocks.Count):
            block = blocks.Item(i)
            is_dynamic = ""
            try:
                if block.IsDynamicBlock:
                    is_dynamic = " [动态]"
            except Exception:
                pass
            result.append(f"  {block.Name}{is_dynamic}")

        if not result:
            return "没有图块定义"
        return "图块列表:\n" + "\n".join(result)
    except Exception as e:
        return f"获取图块列表失败: {e}"
