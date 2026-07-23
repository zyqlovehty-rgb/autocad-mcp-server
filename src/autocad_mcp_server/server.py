"""
AutoCAD MCP Server — 通过 MCP 协议暴露 AutoCAD 操作工具给 AI 智能体
"""

from mcp.server.fastmcp import FastMCP

from . import cad_connection
import functools
from .tools_drawing import (
    draw_line, draw_circle, draw_arc, draw_polyline,
    draw_rectangle, draw_polygon, draw_ellipse, draw_point,
    draw_xline, draw_ray, draw_spline,
)
from .tools_layer import (
    create_layer, set_current_layer, layer_control, list_layers,
)
from .tools_annotation import (
    add_text, add_mtext, add_dim_linear, add_dim_aligned,
    add_dim_angular, add_dim_diameter, add_dim_radius,
    add_leader, add_tolerance,
)
from .tools_document import (
    new_drawing, open_drawing, save_drawing, close_drawing,
    close_all_drawings, list_open_drawings,
    export_to_pdf, export_to_dxf, plot_to_pdf,
)
from .tools_modify import (
    move_entity, copy_entity, rotate_entity, scale_entity,
    mirror_entity, offset_entity, erase, set_entity_property,
    zoom_extents, zoom_window, get_entity_count, select_by_layer,
)
from .tools_block import (
    create_block, insert_block, explode_block, list_blocks,
)
from .tools_query import (
    get_distance, get_area_from_points, get_entity_info,
    list_entities, undo, redo,
)

# ─── 创建 MCP Server ───

server = FastMCP(
    "AutoCAD MCP Server",
    instructions="""AutoCAD 绘图控制工具集。提供完整的 CAD 操作能力：
- 绘图：直线、圆、弧、多段线、矩形、多边形、椭圆、样条曲线
- 图层：创建/切换/开关/冻结/锁定图层
- 标注：文字、多行文字、线性/对齐/角度/直径/半径标注、引线
- 文档：新建/打开/保存/关闭图纸，导出 PDF/DXF
- 编辑：移动/复制/旋转/缩放/镜像/偏移/删除
- 视图缩放

所有坐标单位与 AutoCAD 一致（默认毫米）。
颜色支持英文名或颜色索引号。
角度单位为度。""",
    debug=False,
    log_level="ERROR",
)


# ─── 注册绘图工具 ───



# ─── 工具装饰器：自动连接 + 统一异常处理 ───

def autocad_tool(func):
    """确保 AutoCAD 连接并统一处理异常。"""
    @functools.wraps(func)
    def wrapper(*args, **kwargs):
        try:
            cad_connection.get_acad()
            return func(*args, **kwargs)
        except Exception as e:
            return f"AutoCAD 操作失败: {type(e).__name__}: {e}"
    return wrapper

@autocad_tool
@server.tool()
def autocad_draw_line(
    start_x: float, start_y: float,
    end_x: float, end_y: float,
    layer: str = "0"
) -> str:
    """在 AutoCAD 中画一条直线。"""
    return draw_line(start_x, start_y, end_x, end_y, layer)


@autocad_tool
@server.tool()
def autocad_draw_circle(
    center_x: float, center_y: float,
    radius: float,
    layer: str = "0"
) -> str:
    """在 AutoCAD 中画一个圆。"""
    return draw_circle(center_x, center_y, radius, layer)


@autocad_tool
@server.tool()
def autocad_draw_arc(
    center_x: float, center_y: float,
    radius: float,
    start_angle: float, end_angle: float,
    layer: str = "0"
) -> str:
    """在 AutoCAD 中画一段弧（角度单位为度）。"""
    return draw_arc(center_x, center_y, radius, start_angle, end_angle, layer)


@autocad_tool
@server.tool()
def autocad_draw_polyline(
    points: str,
    closed: bool = False,
    layer: str = "0"
) -> str:
    """在 AutoCAD 中画一条多段线。points 格式: "x1,y1;x2,y2;x3,y3;..." (分号分隔各点，逗号分隔坐标)。"""
    pts = []
    for seg in points.split(";"):
        seg = seg.strip()
        if not seg:
            continue
        parts = seg.split(",")
        if len(parts) >= 2:
            pts.append((float(parts[0]), float(parts[1])))
    if len(pts) < 2:
        return "错误: 至少需要 2 个点"
    return draw_polyline(pts, closed, layer)


@autocad_tool
@server.tool()
def autocad_draw_rectangle(
    x1: float, y1: float,
    x2: float, y2: float,
    layer: str = "0"
) -> str:
    """在 AutoCAD 中画一个矩形。"""
    return draw_rectangle(x1, y1, x2, y2, layer)


@autocad_tool
@server.tool()
def autocad_draw_polygon(
    center_x: float, center_y: float,
    radius: float,
    sides: int,
    layer: str = "0"
) -> str:
    """在 AutoCAD 中画一个正多边形。"""
    return draw_polygon(center_x, center_y, radius, sides, True, layer)


@autocad_tool
@server.tool()
def autocad_draw_ellipse(
    center_x: float, center_y: float,
    major_axis_x: float, major_axis_y: float,
    radius_ratio: float,
    layer: str = "0"
) -> str:
    """在 AutoCAD 中画一个椭圆。"""
    return draw_ellipse(center_x, center_y, major_axis_x, major_axis_y, radius_ratio, layer)


@autocad_tool
@server.tool()
def autocad_draw_spline(
    fit_points: str,
    layer: str = "0"
) -> str:
    """在 AutoCAD 中画样条曲线。fit_points 格式: "x1,y1;x2,y2;x3,y3;..." """
    pts = []
    for seg in fit_points.split(";"):
        seg = seg.strip()
        if not seg:
            continue
        parts = seg.split(",")
        if len(parts) >= 2:
            pts.append((float(parts[0]), float(parts[1])))
    if len(pts) < 3:
        return "错误: 样条曲线至少需要 3 个拟合点"
    return draw_spline(pts, 3, layer)


# ─── 注册图层工具 ───


@server.tool()
def autocad_create_layer(
    name: str,
    color: str = "white",
    linetype: str = "Continuous",
    lineweight: float = None
) -> str:
    """创建或获取 AutoCAD 图层。颜色支持英文名或数字索引。线型: Continuous, Dashed, Center, Dot 等。"""
    return create_layer(name, color, linetype, lineweight)


@server.tool()
def autocad_set_current_layer(name: str) -> str:
    """设置当前图层。"""
    return set_current_layer(name)


@server.tool()
def autocad_layer_control(name: str, action: str) -> str:
    """控制图层状态。action: on/off, thaw/freeze, lock/unlock, print/noprint"""
    return layer_control(name, action)


@server.tool()
def autocad_list_layers() -> str:
    """列出所有图层及其状态。"""
    return list_layers()


# ─── 注册标注工具 ───


@autocad_tool
@server.tool()
def autocad_add_text(
    text: str,
    x: float, y: float,
    height: float = 2.5,
    rotation: float = 0.0,
    layer: str = "0"
) -> str:
    """在 AutoCAD 中添加单行文字。"""
    return add_text(text, x, y, height, rotation, layer)


@autocad_tool
@server.tool()
def autocad_add_mtext(
    text: str,
    x1: float, y1: float,
    x2: float, y2: float,
    height: float = 2.5,
    layer: str = "0"
) -> str:
    """在 AutoCAD 中添加多行文字。使用 \\P 换行。"""
    return add_mtext(text, x1, y1, x2, y2, height, layer)


@autocad_tool
@server.tool()
def autocad_add_dim_linear(
    x1: float, y1: float,
    x2: float, y2: float,
    dim_line_x: float, dim_line_y: float,
    layer: str = "0"
) -> str:
    """添加线性尺寸标注。"""
    return add_dim_linear(x1, y1, x2, y2, dim_line_x, dim_line_y, layer)


@autocad_tool
@server.tool()
def autocad_add_dim_aligned(
    x1: float, y1: float,
    x2: float, y2: float,
    dim_line_x: float, dim_line_y: float,
    layer: str = "0"
) -> str:
    """添加对齐尺寸标注。"""
    return add_dim_aligned(x1, y1, x2, y2, dim_line_x, dim_line_y, layer)


@autocad_tool
@server.tool()
def autocad_add_dim_diameter(
    chord_x: float, chord_y: float,
    far_x: float, far_y: float,
    leader_length: float = 1.0,
    layer: str = "0"
) -> str:
    """添加直径尺寸标注。"""
    return add_dim_diameter(chord_x, chord_y, far_x, far_y, leader_length, layer)


@autocad_tool
@server.tool()
def autocad_add_dim_radius(
    chord_x: float, chord_y: float,
    leader_length: float = 1.0,
    layer: str = "0"
) -> str:
    """添加半径尺寸标注。"""
    return add_dim_radius(chord_x, chord_y, leader_length, layer)


@autocad_tool
@server.tool()
def autocad_add_leader(
    points: str,
    text: str = None,
    layer: str = "0"
) -> str:
    """添加引线。points 格式: "x1,y1;x2,y2;x3,y3;..." """
    pts = []
    for seg in points.split(";"):
        seg = seg.strip()
        if not seg:
            continue
        parts = seg.split(",")
        if len(parts) >= 2:
            pts.append((float(parts[0]), float(parts[1])))
    if len(pts) < 2:
        return "错误: 引线至少需要 2 个点"
    return add_leader(pts, text, layer)


# ─── 注册文档工具 ───


@server.tool()
def autocad_new_drawing() -> str:
    """新建空白 AutoCAD 图纸。"""
    return new_drawing()


@server.tool()
def autocad_open_drawing(filepath: str) -> str:
    """打开 DWG 文件。"""
    return open_drawing(filepath)


@server.tool()
def autocad_save_drawing(filepath: str = None) -> str:
    """保存当前图纸。filepath 可选，不指定则保存到当前路径。"""
    return save_drawing(filepath)


@server.tool()
def autocad_close_drawing(save: bool = True) -> str:
    """关闭当前图纸。"""
    return close_drawing(save)


@server.tool()
def autocad_list_open_drawings() -> str:
    """列出所有打开的图纸。"""
    return list_open_drawings()


@server.tool()
def autocad_export_to_pdf(filepath: str) -> str:
    """将当前图纸导出为 PDF。"""
    return export_to_pdf(filepath)


@server.tool()
def autocad_export_to_dxf(filepath: str) -> str:
    """将当前图纸导出为 DXF。"""
    return export_to_dxf(filepath)


@server.tool()
def autocad_plot_to_pdf(
    filepath: str,
    paper_size: str = "A4",
    orientation: str = "landscape",
    plot_area: str = "extents"
) -> str:
    """使用打印功能输出 PDF。纸张: A4/A3/A2/A1/A0。方向: landscape/portrait。区域: extents/display/limits/window。"""
    return plot_to_pdf(filepath, paper_size, orientation, 1.0, plot_area)


# ─── 注册修改编辑工具 ───


@server.tool()
def autocad_move(
    dx: float, dy: float,
    layer: str = None,
    handle: str = None
) -> str:
    """移动实体。可指定图层名或句柄，都不指定则移动最后一个实体。"""
    return move_entity(handle, dx, dy, layer)


@server.tool()
def autocad_copy(
    dx: float, dy: float,
    copies: int = 1,
    layer: str = None,
    handle: str = None
) -> str:
    """复制实体。"""
    return copy_entity(handle, dx, dy, layer, copies)


@server.tool()
def autocad_rotate(
    center_x: float, center_y: float,
    angle: float,
    layer: str = None,
    handle: str = None
) -> str:
    """旋转实体（角度单位为度）。"""
    return rotate_entity(center_x, center_y, angle, handle, layer)


@server.tool()
def autocad_scale(
    center_x: float, center_y: float,
    scale_factor: float,
    layer: str = None,
    handle: str = None
) -> str:
    """缩放实体。"""
    return scale_entity(center_x, center_y, scale_factor, handle, layer)


@server.tool()
def autocad_mirror(
    pt1_x: float, pt1_y: float,
    pt2_x: float, pt2_y: float,
    layer: str = None,
    handle: str = None,
    delete_source: bool = False
) -> str:
    """镜像实体。"""
    return mirror_entity(pt1_x, pt1_y, pt2_x, pt2_y, handle, layer, delete_source)


@server.tool()
def autocad_offset(
    distance: float,
    layer: str = None
) -> str:
    """偏移复制实体。"""
    return offset_entity(distance, layer)


@server.tool()
def autocad_erase(
    layer: str = None,
    handle: str = None
) -> str:
    """删除实体。"""
    return erase(handle, layer)


@server.tool()
def autocad_zoom_extents() -> str:
    """缩放到图形范围。"""
    return zoom_extents()


@server.tool()
def autocad_zoom_window(x1: float, y1: float, x2: float, y2: float) -> str:
    """窗口缩放。"""
    return zoom_window(x1, y1, x2, y2)


@server.tool()
def autocad_get_entity_count() -> str:
    """获取当前图纸实体数量。"""
    return get_entity_count()


# ─── 注册图块工具 ───


@server.tool()
def autocad_create_block(name: str, entities: str = "all") -> str:
    """从当前图纸中的实体创建图块定义。entities: 'all'/'last'。"""
    return create_block(name, entities)


@server.tool()
def autocad_insert_block(
    name: str,
    x: float, y: float,
    scale_x: float = 1.0, scale_y: float = 1.0,
    rotation: float = 0.0
) -> str:
    """插入图块到图纸。"""
    return insert_block(name, x, y, scale_x, scale_y, rotation)


@server.tool()
def autocad_explode_block(handle: str = None) -> str:
    """分解图块引用。"""
    return explode_block(handle)


@server.tool()
def autocad_list_blocks() -> str:
    """列出所有图块定义。"""
    return list_blocks()


# ─── 注册查询工具 ───


@server.tool()
def autocad_get_distance(x1: float, y1: float, x2: float, y2: float) -> str:
    """计算两点间距离和角度。"""
    return get_distance(x1, y1, x2, y2)


@server.tool()
def autocad_get_area(points: str) -> str:
    """通过顶点列表计算多边形面积。格式: 'x1,y1;x2,y2;x3,y3;...'"""
    return get_area_from_points(points)


@server.tool()
def autocad_get_entity_info(handle: str = None) -> str:
    """查询实体的详细信息（类型、图层、坐标、长度、面积等）。"""
    return get_entity_info(handle)


@server.tool()
def autocad_list_entities(layer: str = None, entity_type: str = None) -> str:
    """列出当前图纸中的实体。可按图层或类型过滤。"""
    return list_entities(layer, entity_type)


@server.tool()
def autocad_undo() -> str:
    """撤销上一步操作。"""
    return undo()


@server.tool()
def autocad_redo() -> str:
    """重做上一步操作。"""
    return redo()


# ─── 启动 ───

def main():
    """运行 MCP Server（stdio 模式），供命令行入口点使用。"""
    server.run(transport="stdio")


if __name__ == "__main__":
    main()
