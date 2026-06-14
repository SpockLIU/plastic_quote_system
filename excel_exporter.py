"""Excel 报价单导出 — 从模板文件克隆格式，再填入数据."""

from dataclasses import dataclass
from pathlib import Path
import copy, openpyxl


@dataclass
class QuoteData:
    part_number: str = ''
    part_name: str = ''
    material_name: str = ''
    dimensions: str = ''
    mold_type: str = '单色'
    material_price: float = 0.0
    net_weight_g: float = 0.0
    runner_weight_g: float = 0.0
    defect_rate_pct: float = 0.0
    cavities: int = 1
    machine_tonnage: int = 0
    machine_rate: float = 0.0
    cycle_time_sec: float = 0.0
    material_cost: float = 0.0
    molding_cost: float = 0.0
    post_process_cost: float = 0.0
    packaging_cost: float = 0.0
    transport_cost: float = 0.0
    subtotal: float = 0.0
    management_rate: float = 0.0
    management_fee: float = 0.0
    profit_rate: float = 0.0
    profit: float = 0.0
    final_price: float = 0.0
    remark: str = ''
    post_loss_rate: float = 0.0
    recycle_times: int = 0
    post_note: str = ''
    pkg_rate_pct: float = 3.4
    trans_rate_pct: float = 2.0


_tmpl_wb_cache = None


def _find_template() -> Path:
    """查找模板文件."""
    import sys
    candidates = []

    # 1) PyInstaller 打包内部 (_MEIPASS)
    if getattr(sys, 'frozen', False):
        candidates.append(Path(sys._MEIPASS) / 'jto-- 模具产品报价分析表 2026-6-13 v1.xlsx')
        candidates.append(Path(sys.executable).parent / 'jto-- 模具产品报价分析表 2026-6-13 v1.xlsx')

    # 2) 开发模式: 项目根目录
    candidates.append(Path(__file__).parent / 'jto-- 模具产品报价分析表 2026-6-13 v1.xlsx')

    for p in candidates:
        if p.exists():
            return p

    raise FileNotFoundError(
        '找不到模板文件 "jto-- 模具产品报价分析表 2026-6-13 v1.xlsx", '
        '请将其放到 exe 同级目录.'
    )


def export_quote_multi(data_list: list[QuoteData], output_path: str | Path) -> str:
    global _tmpl_wb_cache

    if _tmpl_wb_cache is None:
        tpl_path = _find_template()
        _tmpl_wb_cache = openpyxl.load_workbook(str(tpl_path))

    src_ws = _tmpl_wb_cache.worksheets[8]  # 产品单价 sheet

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "产品单价"

    # 1) 从模板克隆全部格式、值、合并单元格
    _copy_sheet(src_ws, ws)

    # 2) 清空 R9+ 的数据（超出数据行范围的旧值）
    #    模板 R9 起有 PP-GF30 等旧数据，清掉
    for r in range(9, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cl = ws.cell(row=r, column=c)
            if isinstance(cl, openpyxl.cell.cell.MergedCell):
                continue
            cl.value = None

    # 3) 把 R2 项目标题清空
    _top_left(ws, 2, 1).value = '产品报价单'

    # 4) 填入新数据（从 R9 开始）
    for i, d in enumerate(data_list):
        dr = 9 + i
        rr = str(dr)

        # 固定值
        _v(ws, dr, 1, i + 1)
        _v(ws, dr, 2, d.part_number)
        _v(ws, dr, 3, d.part_name)
        _v(ws, dr, 5, d.mold_type)
        _v(ws, dr, 7, d.material_name)
        _v(ws, dr, 8, d.dimensions)
        _v(ws, dr, 10, d.material_price)
        _v(ws, dr, 11, d.net_weight_g)
        _v(ws, dr, 12, d.runner_weight_g)
        _v(ws, dr, 15, d.defect_rate_pct / 100.0)
        _v(ws, dr, 17, d.machine_tonnage)
        _v(ws, dr, 18, d.machine_rate)
        _v(ws, dr, 19, d.cavities)
        _v(ws, dr, 20, d.cycle_time_sec)
        _v(ws, dr, 30, d.post_note or d.part_name)
        _v(ws, dr, 33, d.post_loss_rate)
        _v(ws, dr, 38, d.recycle_times)
        _v(ws, dr, 44, d.management_rate / 100.0)
        _v(ws, dr, 46, d.profit_rate / 100.0)
        _v(ws, dr, 50, d.remark)

        # 公式
        J, K, L, O = f'J{rr}', f'K{rr}', f'L{rr}', f'O{rr}'
        R, S, T = f'R{rr}', f'S{rr}', f'T{rr}'
        P, U, AG, AH, AI, AM, AP = f'P{rr}', f'U{rr}', f'AG{rr}', f'AH{rr}', f'AI{rr}', f'AM{rr}', f'AP{rr}'
        AQ, AR, AT, AV = f'AQ{rr}', f'AR{rr}', f'AT{rr}', f'AV{rr}'

        _v(ws, dr, 16, f'=({J}/1000)*({K}+{L}/{S})*(1+{O})')
        _v(ws, dr, 21, f'={R}/3600/{S}*{T}*(1+{O})')
        _v(ws, dr, 29, '=0.55*1.03')
        _v(ws, dr, 34, f'=(({P}+{U})*{AG})')
        _v(ws, dr, 35, f'=SUM(V{rr}:AE{rr})+{AH}')
        _v(ws, dr, 39, f'=({P}+{U}+{AI})*{d.pkg_rate_pct/100}')
        _v(ws, dr, 42, f'=({P}+{U}+{AI})*{d.trans_rate_pct/100}')
        _v(ws, dr, 43, f'={P}+{U}+{AI}+{AM}+{AP}')
        _v(ws, dr, 45, f'={AQ}*{AR}')
        _v(ws, dr, 47, f'={AQ}*{AT}')
        _v(ws, dr, 48, f'=ROUNDUP({AQ}+AS{rr}+AU{rr},3)')
        _v(ws, dr, 49, f'={AV}')
        _v(ws, dr, 51, f'=3600/{T}*{S}*(1-{O})*(1-{AG})*22')

    # 5) 汇总行
    sr = 9 + len(data_list)
    # 复制模板 R11 样式到汇总行
    for c in range(1, 53):
        src = ws.cell(row=11, column=c)
        dst = ws.cell(row=sr, column=c)
        if isinstance(dst, openpyxl.cell.cell.MergedCell):
            continue
        dst.font = copy.copy(src.font)
        dst.border = copy.copy(src.border)
        dst.fill = copy.copy(src.fill)
        dst.alignment = copy.copy(src.alignment)
        dst.number_format = src.number_format

    for c, l in {16: 'P', 21: 'U', 35: 'AI', 39: 'AM', 42: 'AP', 43: 'AQ', 48: 'AV', 49: 'AW'}.items():
        _v(ws, sr, c, f'=SUM({l}9:{l}{sr - 1})')

    ws.freeze_panes = 'A9'
    out = str(output_path)
    wb.save(out)
    return out


# -----------------------------------------------------------------
# Helpers
# -----------------------------------------------------------------

def _v(ws, r, c, value):
    """Set value on non-merged cell."""
    cl = ws.cell(row=r, column=c)
    if not isinstance(cl, openpyxl.cell.cell.MergedCell):
        cl.value = value


def _top_left(ws, r, c):
    """Return top-left cell of a merged range, or the cell itself."""
    cl = ws.cell(row=r, column=c)
    if isinstance(cl, openpyxl.cell.cell.MergedCell):
        for m in ws.merged_cells.ranges:
            if m.min_row <= r <= m.max_row and m.min_col <= c <= m.max_col:
                return ws.cell(row=m.min_row, column=m.min_col)
    return cl


def _copy_sheet(src_ws, dst_ws):
    """拷贝列宽/行高/合并单元格/隐藏列/值/样式到目标 sheet."""
    # 列宽 + 隐藏
    for cl_str in list(src_ws.column_dimensions):
        cd = src_ws.column_dimensions[cl_str]
        dst_ws.column_dimensions[cl_str].width = cd.width
        dst_ws.column_dimensions[cl_str].hidden = cd.hidden

    # 行高
    for rk in list(src_ws.row_dimensions):
        try:
            r = int(rk)
            dst_ws.row_dimensions[r].height = src_ws.row_dimensions[rk].height
        except (ValueError, TypeError):
            pass

    # 合并单元格
    for m in src_ws.merged_cells.ranges:
        try:
            dst_ws.merge_cells(str(m))
        except Exception:
            pass

    # 值 & 样式
    mxr = src_ws.max_row or 22
    mxc = src_ws.max_column or 52
    for r in range(1, mxr + 1):
        for c in range(1, mxc + 1):
            sc = src_ws.cell(row=r, column=c)
            dc = dst_ws.cell(row=r, column=c)
            if isinstance(dc, openpyxl.cell.cell.MergedCell):
                continue
            if sc.value is not None:
                dc.value = sc.value
            if sc.has_style:
                dc.font = copy.copy(sc.font)
                dc.border = copy.copy(sc.border)
                dc.fill = copy.copy(sc.fill)
                dc.alignment = copy.copy(sc.alignment)
                dc.number_format = sc.number_format
