"""
图层管理工具
"""

import win32com.client
from typing import Optional
from . import cad_connection


# AutoCAD 颜色常量
COLOR_BYLAYER = 256
COLOR_BYBLOCK = 0


def get_layers_collection():
    """获取当前文档的 Layers 集合"""
    doc = cad_connection.get_active_document()
    return doc.Layers


def create_layer(name: str, color: str = "white", linetype: str = "Continuous",
                 lineweight: Optional[float] = None) -> str:
    """
    创建或获取图层。

    参数:
        name: 图层名称
        color: 颜色（英文名如 "red", "blue", "yellow", "white", "green", "cyan", "magenta" 或数字索引）
        linetype: 线型（"Continuous", "Dashed", "Center", "Dot" 等）
        lineweight: 线宽（mm，如 0.3, 0.5, 0.7 等）
    返回:
        操作结果
    """
    doc = cad_connection.get_active_document()
    layers = doc.Layers

    # 颜色映射
    color_map = {
        "red": 1, "yellow": 2, "green": 3, "cyan": 4,
        "blue": 5, "magenta": 6, "white": 7, "gray": 8,
        "grey": 8, "byblock": 0, "bylayer": 256,
    }

    try:
        color_val = int(color)
    except ValueError:
        color_val = color_map.get(color.lower(), 7)

    # 线型映射
    linetype_map = {
        "continuous": "Continuous",
        "dashed": "Dashed",
        "dashed2": "Dashed2",
        "dashedx2": "Dashedx2",
        "center": "Center",
        "center2": "Center2",
        "centerx2": "Centerx2",
        "dot": "Dot",
        "dot2": "Dot2",
        "dotx2": "Dotx2",
        "dashdot": "Dashdot",
        "dashdot2": "Dashdot2",
        "dashdotx2": "Dashdotx2",
        "hidden": "Hidden",
        "hidden2": "Hidden2",
        "hiddenx2": "Hiddenx2",
        "phantom": "Phantom",
        "phantom2": "Phantom2",
        "phantomx2": "Phantomx2",
        "divide": "Divide",
        "divide2": "Divide2",
        "dividex2": "Dividex2",
        "border": "Border",
        "border2": "Border2",
        "borderx2": "Borderx2",
    }
    normalized_linetype = linetype_map.get(linetype.lower(), linetype)

    # 检查图层是否已存在
    try:
        layer = layers.Item(name)
        existed = True
    except Exception:
        layer = layers.Add(name)
        existed = False

    layer.color = color_val

    # 设置线型（先确保线型已加载）
    try:
        doc.Linetypes.Load(normalized_linetype, "acad.lin")
    except Exception:
        pass

    try:
        layer.Linetype = normalized_linetype
    except Exception:
        pass

    # 设置线宽
    if lineweight is not None:
        # AutoCAD 线宽单位为 mm，需转换为内部单位
        try:
            from win32com.client import VARIANT
            # 线宽枚举值：0=byblock, 1=bylayer, 2=default, 3+=mm*100
            layer.Lineweight = int(lineweight * 100)
        except Exception:
            pass

    status = "已存在" if existed else "已创建"
    return f"图层 '{name}': {status}, 颜色={color_val}, 线型={normalized_linetype}"


def set_current_layer(name: str) -> str:
    """
    设置当前图层。

    参数:
        name: 图层名
    返回:
        操作结果
    """
    doc = cad_connection.get_active_document()
    try:
        layer = doc.Layers.Item(name)
        doc.ActiveLayer = layer
        return f"当前图层已设为 '{name}'"
    except Exception as e:
        return f"错误: 图层 '{name}' 不存在 - {e}"


def layer_control(name: str, action: str) -> str:
    """
    控制图层状态（开关、冻结、锁定等）。

    参数:
        name: 图层名
        action: 操作类型
            - "on" / "off": 打开/关闭图层
            - "thaw" / "freeze": 解冻/冻结图层
            - "unlock" / "lock": 解锁/锁定图层
            - "print" / "noprint": 打印/不打印
    返回:
        操作结果
    """
    doc = cad_connection.get_active_document()
    try:
        layer = doc.Layers.Item(name)
    except Exception:
        return f"错误: 图层 '{name}' 不存在"

    action_lower = action.lower().strip()

    if action_lower == "off":
        layer.LayerOn = False
        return f"图层 '{name}' 已关闭"
    elif action_lower == "on":
        layer.LayerOn = True
        return f"图层 '{name}' 已打开"
    elif action_lower == "freeze":
        layer.Freeze = True
        return f"图层 '{name}' 已冻结"
    elif action_lower == "thaw":
        layer.Freeze = False
        return f"图层 '{name}' 已解冻"
    elif action_lower == "lock":
        layer.Lock = True
        return f"图层 '{name}' 已锁定"
    elif action_lower == "unlock":
        layer.Lock = False
        return f"图层 '{name}' 已解锁"
    elif action_lower == "noprint":
        layer.Plot = False
        return f"图层 '{name}' 已设为不打印"
    elif action_lower == "print":
        layer.Plot = True
        return f"图层 '{name}' 已设为可打印"
    else:
        return f"错误: 不支持的操作 '{action}'，支持: on/off, thaw/freeze, lock/unlock, print/noprint"


def list_layers() -> str:
    """
    列出当前文档中所有图层及其状态。
    """
    doc = cad_connection.get_active_document()
    layers = doc.Layers

    result = []
    try:
        for i in range(layers.Count):
            layer = layers.Item(i)
            name = layer.Name
            is_on = layer.LayerOn
            is_frozen = layer.Freeze
            is_locked = layer.Lock
            color = layer.color
            linetype = layer.Linetype
            is_plot = layer.Plot

            # 检查是否是当前图层
            try:
                is_current = (doc.ActiveLayer.Name == name)
            except Exception:
                is_current = False

            flags = []
            if not is_on: flags.append("关闭")
            if is_frozen: flags.append("冻结")
            if is_locked: flags.append("锁定")
            if not is_plot: flags.append("不打印")
            if is_current: flags.append("当前")

            status = f"  {name}: 颜色={color}, 线型={linetype}"
            if flags:
                status += f" [{', '.join(flags)}]"
            result.append(status)

        if not result:
            return "没有找到图层"
        return "图层列表:\n" + "\n".join(result)
    except Exception as e:
        return f"获取图层列表失败: {e}"
