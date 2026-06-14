"""STP 文件解析模块 — 使用 OpenCASCADE (OCP) 提取几何数据."""

from dataclasses import dataclass

from OCP.BRepBndLib import BRepBndLib
from OCP.BRepGProp import BRepGProp
from OCP.GProp import GProp_GProps
from OCP.Bnd import Bnd_Box
from OCP.STEPControl import STEPControl_Reader
from OCP.IFSelect import IFSelect_RetDone


@dataclass
class StpResult:
    """STP 解析结果."""
    file_path: str
    dim_a: float       # 包围盒最大维度 (mm)
    dim_b: float       # 包围盒次大维度 (mm)
    dim_c: float       # 包围盒最小维度 (mm)
    dims_raw: tuple    # 原始包围盒 (lx, ly, lz) 未排序
    volume: float      # 体积 (mm³)
    surface_area: float  # 表面积 (mm²)
    solid_count: int   # 实体数量


def parse_stp(file_path: str) -> StpResult:
    """解析 STP 文件，返回几何数据.

    Args:
        file_path: STP 文件的绝对路径.

    Returns:
        StpResult: 包含包围盒尺寸、体积、表面积等数据.

    Raises:
        FileNotFoundError: 文件不存在.
        ValueError: STP 文件无法解析或没有实体.
    """
    reader = STEPControl_Reader()
    status = reader.ReadFile(str(file_path))
    if status != IFSelect_RetDone:
        raise ValueError(f"无法读取 STP 文件: {file_path}")

    reader.TransferRoots()
    shape = reader.OneShape()

    # 统计实体数量
    from OCP.TopAbs import TopAbs_ShapeEnum
    from OCP.TopExp import TopExp_Explorer

    explorer = TopExp_Explorer(shape, TopAbs_ShapeEnum.TopAbs_SOLID)
    solid_count = 0
    while explorer.More():
        solid_count += 1
        explorer.Next()

    if solid_count == 0:
        raise ValueError(f"STP 文件中没有实体: {file_path}")

    # 包围盒
    bbox = Bnd_Box()
    BRepBndLib.AddOptimal_s(shape, bbox)
    xmin, ymin, zmin, xmax, ymax, zmax = bbox.Get()
    lx = xmax - xmin
    ly = ymax - ymin
    lz = zmax - zmin

    # 体积
    vol_props = GProp_GProps()
    BRepGProp.VolumeProperties_s(shape, vol_props)
    volume = vol_props.Mass()

    # 表面积
    area_props = GProp_GProps()
    BRepGProp.SurfaceProperties_s(shape, area_props)
    surface_area = area_props.Mass()

    # 三个维度从大到小排序
    sorted_dims = sorted([lx, ly, lz], reverse=True)

    return StpResult(
        file_path=file_path,
        dim_a=sorted_dims[0],
        dim_b=sorted_dims[1],
        dim_c=sorted_dims[2],
        dims_raw=(lx, ly, lz),
        volume=volume,
        surface_area=surface_area,
        solid_count=solid_count,
    )


def get_projection_options(result: StpResult) -> list[tuple[str, str, float]]:
    """返回三种投影面组合，供下拉框选择.

    Args:
        result: StpResult 对象.

    Returns:
        list of (显示标签, 组合标识, 投影面积_mm2)
        如 [("51X37", "AB", 1887), ("37X17", "BC", 629), ("51X17", "AC", 867)]
    """
    a, b, c = result.dim_a, result.dim_b, result.dim_c

    options = [
        (f"{a:.1f}X{b:.1f}", "AB", a * b),
        (f"{a:.1f}X{c:.1f}", "AC", a * c),
        (f"{b:.1f}X{c:.1f}", "BC", b * c),
    ]
    return options


def get_projection_dims(result: StpResult, combo: str) -> tuple[float, float, float]:
    """根据组合标识返回投影长边、短边和面积.

    Args:
        result: StpResult 对象.
        combo: "AB" (默认), "AC", 或 "BC".

    Returns:
        (long_side_mm, short_side_mm, area_mm2)
    """
    a, b, c = result.dim_a, result.dim_b, result.dim_c
    mapping = {
        "AB": (a, b, a * b),
        "AC": (a, c, a * c),
        "BC": (b, c, b * c),
    }
    if combo not in mapping:
        raise ValueError(f"无效的投影面组合: {combo}, 可选: AB, AC, BC")
    return mapping[combo]
