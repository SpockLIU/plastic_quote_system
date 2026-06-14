"""报价计算引擎 — 材料/机台匹配与成本计算."""

from dataclasses import dataclass
from pathlib import Path

import openpyxl


@dataclass
class Material:
    """材料信息."""
    brand: str       # 品牌
    model: str       # 型号
    grade: str       # 牌号
    density: float   # 密度 g/cm³
    price: float     # 单价 元/kg
    remark: str      # 备注

    @property
    def display_name(self) -> str:
        """显示名称."""
        parts = [p for p in [self.brand, self.model, self.grade] if p]
        return " ".join(parts) if parts else "未知材料"

    @property
    def keywords(self) -> set[str]:
        """所有可搜索关键词."""
        text = f"{self.brand} {self.model} {self.grade} {self.remark}"
        return set(text.lower().split())


@dataclass
class Machine:
    """机台信息."""
    dim_long: float   # 最大容纳长边 mm
    dim_short: float  # 最大容纳短边 mm
    tonnage: int      # 吨位 T
    rate: float       # 费率 元/小时


# ============================================================
# 表格读取
# ============================================================

def load_material_table(filepath: str | Path) -> list[Material]:
    """从 材料表.xlsx 加载材料列表."""
    wb = openpyxl.load_workbook(str(filepath), data_only=True)
    ws = wb.active
    materials = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        brand, model, grade, density, price, remark = row
        if density is None or price is None:
            continue
        materials.append(Material(
            brand=str(brand) if brand else "",
            model=str(model) if model else "",
            grade=str(grade) if grade else "",
            density=float(density),
            price=float(price),
            remark=str(remark) if remark else "",
        ))
    wb.close()
    return materials


def load_machine_table(filepath: str | Path) -> list[Machine]:
    """从 机台表.xlsx 加载机台列表，按投影面积排序."""
    wb = openpyxl.load_workbook(str(filepath), data_only=True)
    ws = wb.active
    machines = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        dim_str, tonnage, rate = row
        if dim_str is None or tonnage is None or rate is None:
            continue
        dim_str = str(dim_str).upper().replace("X", "X")
        parts = dim_str.split("X")
        if len(parts) != 2:
            continue
        try:
            d1, d2 = float(parts[0].strip()), float(parts[1].strip())
        except ValueError:
            continue
        machines.append(Machine(
            dim_long=max(d1, d2),
            dim_short=min(d1, d2),
            tonnage=int(tonnage),
            rate=float(rate),
        ))
    wb.close()
    # 按投影面积排序
    machines.sort(key=lambda m: m.dim_long * m.dim_short)
    return machines


# ============================================================
# 材料搜索
# ============================================================

def search_materials(query: str, materials: list[Material]) -> list[Material]:
    """根据用户输入搜索材料.

    对输入分词，在品牌/型号/牌号/备注中模糊匹配.
    返回按匹配度排序的材料列表.
    """
    if not query.strip():
        return materials[:10]  # 显示前10个

    tokens = query.lower().split()
    scored = []
    for mat in materials:
        score = 0
        for token in tokens:
            if token in mat.keywords:
                score += 1
            # 部分匹配加分
            for kw in mat.keywords:
                if token in kw or kw in token:
                    score += 0.3
                    break
        if score > 0:
            scored.append((score, mat))

    scored.sort(key=lambda x: x[0], reverse=True)
    return [m for _, m in scored]


# ============================================================
# 机台匹配
# ============================================================

def match_machine(projected_long: float, projected_short: float,
                  machines: list[Machine]) -> Machine | None:
    """根据投影尺寸匹配机台.

    规则: 零件长边 ≤ 机台长边 AND 零件短边 ≤ 机台短边.
    选第一个同时满足的机台(机台表已按投影面积排序).
    """
    long_side = max(projected_long, projected_short)
    short_side = min(projected_long, projected_short)

    for m in machines:
        if long_side <= m.dim_long and short_side <= m.dim_short:
            return m
    # 超过最大机台范围时返回最大机台
    return machines[-1] if machines else None


# ============================================================
# 成本计算
# ============================================================

def calc_weight(volume_mm3: float, density_g_cm3: float) -> float:
    """根据体积和密度计算产品重量 (g).

    体积 mm³, 密度 g/cm³, 1 cm³ = 1000 mm³
    """
    return volume_mm3 * density_g_cm3 / 1000.0


def calc_material_cost(
    net_weight_g: float,
    runner_weight_g: float,
    cavities: int,
    defect_rate_pct: float,
    material_price_yuan_per_kg: float,
) -> float:
    """计算原料费 (元/件).

    Args:
        net_weight_g: 产品净重 (g)
        runner_weight_g: 水口总重量 (g)
        cavities: 模穴数
        defect_rate_pct: 不良率 (%)
        material_price_yuan_per_kg: 材料单价 (元/kg)

    Returns:
        每件原料费 (元)
    """
    defect_rate = defect_rate_pct / 100.0
    # 每件消耗的原料 (g) = (净重 + 水口/模穴) × (1 + 不良率)
    material_per_part_g = (net_weight_g + runner_weight_g / cavities) * (1 + defect_rate)
    # 原料费 = 原料消耗 × 材料单价 / 1000
    return material_per_part_g * material_price_yuan_per_kg / 1000.0


def calc_molding_cost(
    machine_rate_yuan_per_hour: float,
    cycle_time_sec: float,
    cavities: int,
    defect_rate_pct: float = 0.0,
) -> float:
    """计算注塑费 (元/件).

    Args:
        machine_rate_yuan_per_hour: 机台费率 (元/小时)
        cycle_time_sec: 注塑周期 (秒)
        cavities: 模穴数
        defect_rate_pct: 不良率 (%), 不良件同样消耗机时

    Returns:
        每件注塑费 (元)
    """
    defect_rate = defect_rate_pct / 100.0
    # 成型加工费 = 费率/3600 × 周期/模穴 × (1 + 不良率)
    return machine_rate_yuan_per_hour / 3600.0 * cycle_time_sec / cavities * (1 + defect_rate)


def calc_subtotal(
    material_cost: float,
    molding_cost: float,
    post_process_cost: float = 0.0,
    packaging_cost: float = 0.0,
    transport_cost: float = 0.0,
) -> float:
    """计算成本小计 = 原料费 + 注塑费 + 后工序 + 包装费 + 运输费."""
    return material_cost + molding_cost + post_process_cost + packaging_cost + transport_cost


def calc_management_fee(subtotal: float, management_rate_pct: float) -> float:
    """计算管理费."""
    return subtotal * management_rate_pct / 100.0


def calc_profit(subtotal: float, profit_rate_pct: float) -> float:
    """计算利润 (基于成本小计)."""
    return subtotal * profit_rate_pct / 100.0


def calc_final_price(subtotal: float, management_fee: float, profit: float) -> float:
    """计算未税单价 = 成本小计 + 管理费 + 利润."""
    return subtotal + management_fee + profit
