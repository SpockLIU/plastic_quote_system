"""主窗口 — 塑胶件报价系统 GUI (多材料/多STP/可编辑行)."""

from pathlib import Path
from PySide6.QtWidgets import (
    QApplication, QComboBox, QDoubleSpinBox, QFileDialog, QFrame,
    QHBoxLayout, QLabel, QLineEdit, QMainWindow, QMessageBox,
    QPushButton, QSpinBox, QStatusBar, QTableWidget, QTableWidgetItem,
    QVBoxLayout, QWidget, QAbstractItemView, QHeaderView,
)
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor

from stp_parser import parse_stp, get_projection_options, get_projection_dims
from paths import get_data_dir, get_resource_dir
from quote_engine import (
    load_material_table, load_machine_table, search_materials,
    match_machine, calc_weight, calc_material_cost, calc_molding_cost,
    calc_subtotal, calc_management_fee, calc_profit, calc_final_price,
    Material, Machine,
)
from excel_exporter import QuoteData, export_quote_multi

C_BG = '#F0F2F5'; C_WHITE = '#FFFFFF'; C_PRIMARY = '#1E3A5F'
C_ACCENT = '#E8751A'; C_TEXT = '#1D2939'; C_SUB = '#5F6B7A'
C_BORDER = '#D0D5DD'; C_GREEN = '#107C41'; C_RED = '#D92D20'
C_EDIT_BG = '#FFF8E1'

N_COLS = 16  # 报价清单列数


def _label(text, size=13, bold=False, color=C_TEXT) -> QLabel:
    lbl = QLabel(text)
    w = 'bold' if bold else 'normal'
    lbl.setStyleSheet(f'font-size: {size}px; font-weight: {w}; color: {color}; border: none;')
    return lbl


def _card(title, icon='') -> QFrame:
    frame = QFrame()
    frame.setStyleSheet(f'QFrame {{ background: {C_WHITE}; border: 1px solid {C_BORDER}; border-radius: 6px; }}')
    layout = QVBoxLayout(frame)
    layout.setContentsMargins(10, 8, 10, 8); layout.setSpacing(6)
    hdr = QLabel(f'{icon} {title}')
    hdr.setStyleSheet(f'font-size: 13px; font-weight: bold; color: {C_PRIMARY}; border-bottom: 2px solid {C_PRIMARY}; padding-bottom: 4px;')
    layout.addWidget(hdr)
    return frame


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('深圳市捷图电器有限公司 — 塑胶件注塑报价系统')
        self.setMinimumSize(1240, 820)

        self._stp_results: dict[str, object] = {}
        self._current_stp_path = ''
        self._materials: list[Material] = []
        self._machines: list[Machine] = []
        self._quote_rows: list[dict] = []
        self._current_projection_combo = 'AB'
        self._editing_row_idx: int = -1   # -1 = 新增模式

        tpl = get_data_dir()
        self._materials = load_material_table(str(tpl / '材料表.xlsx'))
        self._machines = load_machine_table(str(tpl / '机台表.xlsx'))

        self._setup_ui()
        self._status('就绪 — 添加 STP 文件开始报价')

    # ═══════════════════════════════════════════════════════════════
    # UI
    # ═══════════════════════════════════════════════════════════════

    def _setup_ui(self):
        central = QWidget(); central.setStyleSheet(f'background-color: {C_BG};')
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(12, 8, 12, 10); root.setSpacing(8)

        root.addWidget(self._build_header())
        root.addLayout(self._build_top_bar())

        mid = QHBoxLayout(); mid.setSpacing(8)
        mid.addWidget(self._build_material_params(), 2)
        mid.addWidget(self._build_rate_params(), 1)
        root.addLayout(mid)

        root.addWidget(self._build_quote_table(), 1)
        root.addWidget(self._build_bottom_bar())

        self.status_bar = QStatusBar()
        self.status_bar.setStyleSheet(f'font-size: 11px; color: {C_SUB};')
        self.setStatusBar(self.status_bar)

    def _build_header(self) -> QFrame:
        frame = QFrame()
        frame.setStyleSheet(f'QFrame {{ background: {C_PRIMARY}; border-radius: 6px; }}')
        lay = QHBoxLayout(frame); lay.setContentsMargins(16, 6, 16, 6)
        lay.setSpacing(12)

        # Logo
        logo_path = get_resource_dir() / 'logo.png'
        if not logo_path.exists():
            logo_path = get_data_dir().parent / 'logo.png'
        if not logo_path.exists():
            logo_path = Path(__file__).parent.parent / 'logo.png'
        if logo_path.exists():
            logo = QLabel()
            from PySide6.QtGui import QPixmap
            px = QPixmap(str(logo_path)).scaledToHeight(36, Qt.TransformationMode.SmoothTransformation)
            logo.setPixmap(px)
            logo.setStyleSheet('border: none; background: transparent;')
            logo.setFixedWidth(px.width() + 4)
            lay.addWidget(logo)

        t = QLabel('塑胶件注塑报价系统')
        t.setStyleSheet('font-size: 18px; font-weight: bold; color: #FFFFFF; border: none;')
        lay.addWidget(t); lay.addStretch()
        s = QLabel('深圳市捷图电器有限公司')
        s.setStyleSheet('font-size: 12px; color: #B0C4DE; border: none;')
        lay.addWidget(s)
        return frame

    def _build_top_bar(self) -> QHBoxLayout:
        lay = QHBoxLayout(); lay.setSpacing(8)

        stp_card = _card('📁 STP 文件管理')
        stp_lay = stp_card.layout()
        btns = QHBoxLayout()
        self.stp_combo = QComboBox(); self.stp_combo.setMinimumWidth(280)
        self.stp_combo.setStyleSheet(f'font-size: 12px; color: {C_TEXT};')
        self.stp_combo.currentIndexChanged.connect(self._on_stp_changed)
        btns.addWidget(self.stp_combo, 1)

        for txt, bg, cb in [('+ 添加STP', C_PRIMARY, self._on_add_stp),
                             ('✕ 移除', C_RED, self._on_remove_stp)]:
            btn = QPushButton(txt); btn.setStyleSheet(self._btn_style(bg, True)); btn.clicked.connect(cb)
            btns.addWidget(btn)
        stp_lay.addLayout(btns)

        self.stp_info = _label('请先添加 STP 文件', 11, False, C_SUB)
        stp_lay.addWidget(self.stp_info)
        lay.addWidget(stp_card, 2)

        proj_card = _card('📐 投影面设置')
        proj_lay = proj_card.layout()
        self.proj_combo = QComboBox()
        self.proj_combo.setStyleSheet(f'font-size: 13px; font-weight: bold; color: {C_TEXT};')
        self.proj_combo.currentIndexChanged.connect(self._on_projection_changed)
        proj_lay.addWidget(self.proj_combo)
        self.proj_area_label = _label('投影面积: --', 11, False, C_SUB)
        proj_lay.addWidget(self.proj_area_label)
        lay.addWidget(proj_card, 1)
        return lay

    def _build_material_params(self) -> QFrame:
        card = _card('🧪⚙️ 材料 & 注塑成型参数')
        lay = card.layout()

        self.material_input = QLineEdit()
        self.material_input.setPlaceholderText('搜索材料: 输入品牌/型号/牌号, 如 PP-GF30')
        self.material_input.setStyleSheet(
            f'font-size: 14px; padding: 8px 12px; color: {C_TEXT}; '
            f'background: #EEF2FF; border: 2px solid {C_PRIMARY}; border-radius: 6px;'
        )
        self.material_input.textChanged.connect(self._on_material_changed)
        lay.addWidget(self.material_input)

        self.material_info = _label('匹配: --', 11, False, C_SUB)
        lay.addWidget(self.material_info)

        grid = QHBoxLayout(); grid.setSpacing(12)
        c1 = QVBoxLayout(); c1.setSpacing(4)
        c2 = QVBoxLayout(); c2.setSpacing(4)
        c3 = QVBoxLayout(); c3.setSpacing(4)

        self.net_weight_spin = self._mk_dspin(0.01, 100000, 4, 2)
        self.cavities_spin = self._mk_spin(1, 64, 4)
        self.runner_spin = self._mk_dspin(0, 10000, 16, 1)
        self.cycle_spin = self._mk_dspin(1, 999, 50, 1)
        self.defect_spin = self._mk_dspin(0, 99, 3, 1)
        self.post_process_spin = self._mk_dspin(0, 10000, 0, 4)

        for sp in [self.net_weight_spin, self.cavities_spin, self.runner_spin,
                   self.cycle_spin, self.defect_spin, self.post_process_spin]:
            sp.valueChanged.connect(self._on_param_changed)

        c1.addWidget(_label('产品净重 (g):', 11, True)); c1.addWidget(self.net_weight_spin)
        c1.addWidget(_label('水口重量 (g):', 11, True)); c1.addWidget(self.runner_spin)
        c2.addWidget(_label('模穴数:', 11, True)); c2.addWidget(self.cavities_spin)
        c2.addWidget(_label('不良率 (%):', 11, True)); c2.addWidget(self.defect_spin)
        c3.addWidget(_label('注塑周期 (秒):', 11, True)); c3.addWidget(self.cycle_spin)
        c3.addWidget(_label('后工序 (元/件):', 11, True)); c3.addWidget(self.post_process_spin)

        grid.addLayout(c1); grid.addLayout(c2); grid.addLayout(c3)
        lay.addLayout(grid)

        self.preview_label = _label(
            '当前预估: 原料费 -- | 注塑费 -- | 包装费 -- | 运输费 -- | 成本小计 -- | ◆ 未税单价 --',
            11, False, C_PRIMARY)
        lay.addWidget(self.preview_label)
        return card

    def _build_rate_params(self) -> QFrame:
        card = _card('📋 费率设置')
        lay = card.layout()

        self.mgmt_rate_spin = self._mk_dspin(0, 50, 10, 1)
        self.profit_rate_spin = self._mk_dspin(0, 50, 10, 1)
        self.pkg_rate_spin = self._mk_dspin(0, 50, 3.4, 1)   # ~3.37% of (原料+注塑+后工序)
        self.trans_rate_spin = self._mk_dspin(0, 50, 2.0, 1)   # ~2.04% of (原料+注塑+后工序)

        for sp in [self.mgmt_rate_spin, self.profit_rate_spin,
                   self.pkg_rate_spin, self.trans_rate_spin]:
            sp.valueChanged.connect(self._on_param_changed)

        for lbl_text, widget in [
            ('管理费率 (%):', self.mgmt_rate_spin),
            ('利润率 (%):', self.profit_rate_spin),
            ('包装费率 (%):', self.pkg_rate_spin),
            ('运输费率 (%):', self.trans_rate_spin),
        ]:
            row = QHBoxLayout(); row.setSpacing(6)
            lb = _label(lbl_text, 12, True); lb.setFixedWidth(120)
            lb.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            row.addWidget(lb); row.addWidget(widget); row.addStretch()
            lay.addLayout(row)

        lay.addStretch()
        lay.addWidget(_label('包装/运输费 = (原料费+注塑费+后工序) × 费率%', 10, False, C_SUB))
        return card

    def _build_quote_table(self) -> QFrame:
        card = _card('📊 报价清单  (双击行可重新编辑)')
        lay = card.layout()

        self.table = QTableWidget(0, N_COLS)
        self.table.setHorizontalHeaderLabels([
            '#', 'STP文件', '材质', '净重g', '模穴', '周期s', '不良%',
            '后工序', '原料费', '注塑费', '包装费', '运输费',
            '成本小计', '管理费', '利润', '◆未税单价',
        ])
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.setStyleSheet(
            f'QTableWidget {{ font-size: 11px; color: {C_TEXT}; gridline-color: {C_BORDER}; '
            f'selection-background-color: #D6E4F0; selection-color: {C_TEXT}; }}'
            f'QHeaderView::section {{ background: {C_PRIMARY}; color: white; font-weight: bold; '
            f'font-size: 11px; padding: 4px; border: none; }}'
            f'QTableWidget::item {{ color: {C_TEXT}; padding: 3px 6px; }}'
        )
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.verticalHeader().setVisible(False)
        self.table.cellDoubleClicked.connect(self._on_row_double_clicked)

        widths = [30, 140, 85, 50, 38, 48, 48, 60, 70, 70, 60, 60, 70, 60, 60, 80]
        for i, w in enumerate(widths):
            self.table.setColumnWidth(i, w)

        lay.addWidget(self.table)
        return card

    def _build_bottom_bar(self) -> QFrame:
        frame = QFrame()
        frame.setStyleSheet(f'QFrame {{ background: {C_WHITE}; border: 1px solid {C_BORDER}; border-radius: 6px; }}')
        lay = QHBoxLayout(frame); lay.setContentsMargins(12, 8, 12, 8); lay.setSpacing(8)

        self.add_btn = QPushButton('➕ 添加/更新到清单')
        self.add_btn.setStyleSheet(self._btn_style(C_GREEN, True))
        self.add_btn.clicked.connect(self._on_add_row)
        lay.addWidget(self.add_btn)

        del_btn = QPushButton('🗑 删除选中行')
        del_btn.setStyleSheet(self._btn_style(C_RED, False))
        del_btn.clicked.connect(self._on_delete_row)
        lay.addWidget(del_btn)

        cancel_btn = QPushButton('↩ 取消编辑')
        cancel_btn.setStyleSheet(self._btn_style(C_SUB, False))
        cancel_btn.clicked.connect(self._on_cancel_edit)
        lay.addWidget(cancel_btn)

        lay.addStretch()

        lay.addWidget(_label('产品图号:', 11, True))
        self.part_number_edit = QLineEdit()
        self.part_number_edit.setPlaceholderText('图号'); self.part_number_edit.setFixedWidth(140)
        self.part_number_edit.setStyleSheet(f'font-size: 12px; padding: 4px; color: {C_TEXT};')
        lay.addWidget(self.part_number_edit)

        lay.addWidget(_label('产品名称:', 11, True))
        self.part_name_edit = QLineEdit()
        self.part_name_edit.setPlaceholderText('名称'); self.part_name_edit.setFixedWidth(120)
        self.part_name_edit.setStyleSheet(f'font-size: 12px; padding: 4px; color: {C_TEXT};')
        lay.addWidget(self.part_name_edit)

        self.export_btn = QPushButton('📥 导出 Excel')
        self.export_btn.setStyleSheet(self._btn_style(C_ACCENT, True))
        self.export_btn.setMinimumHeight(34)
        self.export_btn.clicked.connect(self._on_export)
        self.export_btn.setEnabled(False)
        lay.addWidget(self.export_btn)
        return frame

    # ═══════════════════════════════════════════════════════════════
    # 工厂 & 样式
    # ═══════════════════════════════════════════════════════════════

    def _btn_style(self, bg, white_text):
        tc = 'white' if white_text else C_TEXT
        return (f'QPushButton {{ background: {bg}; color: {tc}; font-size: 12px; '
                f'border-radius: 4px; padding: 6px 14px; border: none; }}'
                'QPushButton:hover { opacity: 0.85; }')

    def _mk_dspin(self, mn, mx, default, decimals) -> QDoubleSpinBox:
        s = QDoubleSpinBox(); s.setRange(mn, mx); s.setValue(default)
        s.setDecimals(decimals); s.setMinimumHeight(28)
        s.setStyleSheet(f'font-size: 13px; color: {C_TEXT}; background: {C_WHITE};')
        return s

    def _mk_spin(self, mn, mx, default) -> QSpinBox:
        s = QSpinBox(); s.setRange(mn, mx); s.setValue(default)
        s.setMinimumHeight(28)
        s.setStyleSheet(f'font-size: 13px; color: {C_TEXT}; background: {C_WHITE};')
        return s

    # ═══════════════════════════════════════════════════════════════
    # 核心计算
    # ═══════════════════════════════════════════════════════════════

    def _calc_current(self) -> dict | None:
        """用当前界面参数计算报价，返回 row dict 或 None."""
        if not self._current_stp_path: return None
        r = self._stp_results.get(self._current_stp_path)
        if not r: return None

        query = self.material_input.text()
        mats = search_materials(query, self._materials)
        if not mats: return None
        mat = mats[0]

        l, s, _ = get_projection_dims(r, self._current_projection_combo)
        mach = match_machine(l, s, self._machines)
        if not mach: return None

        w = self.net_weight_spin.value()
        cav = self.cavities_spin.value()
        run = self.runner_spin.value()
        cyc = self.cycle_spin.value()
        df = self.defect_spin.value()
        post = self.post_process_spin.value()

        mat_cost = calc_material_cost(w, run, cav, df, mat.price)
        mold_cost = calc_molding_cost(mach.rate, cyc, cav, df)

        # 包装/运输费 = (原料费 + 注塑费 + 后工序) × 费率%
        fee_base = mat_cost + mold_cost + post
        pkg_cost = fee_base * self.pkg_rate_spin.value() / 100.0
        trans_cost = fee_base * self.trans_rate_spin.value() / 100.0

        sub = calc_subtotal(mat_cost, mold_cost, post, pkg_cost, trans_cost)
        mgmt = calc_management_fee(sub, self.mgmt_rate_spin.value())
        prof = calc_profit(sub, self.profit_rate_spin.value())
        final = calc_final_price(sub, mgmt, prof)

        return {
            'stp_path': self._current_stp_path,
            'stp_name': Path(self._current_stp_path).name,
            'material': mat.display_name,
            'material_price': mat.price,
            'net_weight': w, 'cavities': cav, 'runner': run,
            'cycle': cyc, 'defect': df, 'post': post,
            'machine_tonnage': mach.tonnage, 'machine_rate': mach.rate,
            'mat_cost': mat_cost, 'mold_cost': mold_cost,
            'pkg_cost': pkg_cost, 'trans_cost': trans_cost,
            'subtotal': sub,
            'mgmt_rate': self.mgmt_rate_spin.value(), 'mgmt_fee': mgmt,
            'profit_rate': self.profit_rate_spin.value(), 'profit': prof,
            'final': final,
            'pkg_rate': self.pkg_rate_spin.value(),
            'trans_rate': self.trans_rate_spin.value(),
            'dims': f'{r.dim_a:.0f}X{r.dim_b:.0f}X{r.dim_c:.0f}',
        }

    # ═══════════════════════════════════════════════════════════════
    # 事件
    # ═══════════════════════════════════════════════════════════════

    def _status(self, msg): self.status_bar.showMessage(msg)

    # ── STP ────────────────────────────────────────

    def _on_add_stp(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, '选择 STP 文件', '', 'STEP 文件 (*.stp *.step);;所有文件 (*.*)')
        for p in paths:
            if p in self._stp_results: continue
            try:
                r = parse_stp(p)
                self._stp_results[p] = r
                self.stp_combo.addItem(f'{Path(p).name}  [{r.dim_a:.0f}×{r.dim_b:.0f}×{r.dim_c:.0f} mm]', p)
                self._status(f'已加载: {Path(p).name}')
            except Exception as e:
                QMessageBox.warning(self, '解析失败', f'{Path(p).name}:\n{e}')
        if self._stp_results and not self._current_stp_path:
            self.stp_combo.setCurrentIndex(0)

    def _on_remove_stp(self):
        idx = self.stp_combo.currentIndex()
        if idx < 0: return
        p = self.stp_combo.currentData()
        if p:
            del self._stp_results[p]
            self.stp_combo.removeItem(idx)
            self._quote_rows = [r for r in self._quote_rows if r['stp_path'] != p]
            self._refresh_table()
        if self.stp_combo.count() == 0:
            self._current_stp_path = ''
            self.stp_info.setText('请先添加 STP 文件')

    def _on_stp_changed(self, idx):
        if idx < 0: return
        p = self.stp_combo.currentData()
        if p and p in self._stp_results:
            self._current_stp_path = p
            r = self._stp_results[p]
            self.stp_info.setText(
                f'包围盒: {r.dim_a:.1f}×{r.dim_b:.1f}×{r.dim_c:.1f} mm | '
                f'体积: {r.volume:.0f} mm³ | 固数: {r.solid_count}')
            self.proj_combo.blockSignals(True)
            self.proj_combo.clear()
            for label, combo, area in get_projection_options(r):
                suf = ' (默认)' if combo == 'AB' else ''
                self.proj_combo.addItem(f'{label}{suf}', combo)
            self.proj_combo.setCurrentIndex(0); self.proj_combo.blockSignals(False)
            self._current_projection_combo = 'AB'
            self._update_projection_area()
            self._cancel_edit_mode()
            self._recalc()

    def _on_projection_changed(self, idx):
        if idx < 0: return
        c = self.proj_combo.currentData()
        if c: self._current_projection_combo = c
        self._update_projection_area()
        self._recalc()

    def _update_projection_area(self):
        if not self._current_stp_path: return
        r = self._stp_results.get(self._current_stp_path)
        if not r: return
        l, s, a = get_projection_dims(r, self._current_projection_combo)
        mach = match_machine(l, s, self._machines)
        if mach:
            self.proj_area_label.setText(f'投影: {a:.0f} mm² ({l:.1f}×{s:.1f})  →  匹配机台: {mach.tonnage}T')
        else:
            self.proj_area_label.setText(f'投影: {a:.0f} mm² ({l:.1f}×{s:.1f})  →  无匹配机台')

    # ── 材料 ──────────────────────────────────────

    def _on_material_changed(self, txt):
        if not self._materials: return
        results = search_materials(txt, self._materials)
        if results:
            m = results[0]
            self.material_info.setText(f'✓ {m.display_name}  |  密度: {m.density}  |  单价: {m.price} 元/kg')
            if self._current_stp_path:
                r = self._stp_results[self._current_stp_path]
                w = calc_weight(r.volume, m.density)
                self.net_weight_spin.blockSignals(True)
                self.net_weight_spin.setValue(round(w, 2))
                self.net_weight_spin.blockSignals(False)
        else:
            self.material_info.setText('未匹配到材料')
        self._recalc()

    def _on_param_changed(self): self._recalc()

    def _recalc(self):
        row = self._calc_current()
        if not row: return
        self.preview_label.setText(
            f'当前预估: 原料费 {row["mat_cost"]:.4f} | 注塑费 {row["mold_cost"]:.4f} | '
            f'包装费 {row["pkg_cost"]:.4f} | 运输费 {row["trans_cost"]:.4f} | '
            f'成本小计 {row["subtotal"]:.4f} | ◆ 未税单价 {row["final"]:.4f} 元/件'
        )

    # ── 报价清单 ───────────────────────────────────

    def _on_add_row(self):
        row = self._calc_current()
        if not row: return

        if self._editing_row_idx >= 0:
            self._quote_rows[self._editing_row_idx] = row
            self._status(f'已更新第 {self._editing_row_idx+1} 行: {row["material"]} → {row["final"]:.4f} 元/件')
            self._cancel_edit_mode()
        else:
            self._quote_rows.append(row)
            self._status(f'已添加: {row["material"]} → {row["final"]:.4f} 元/件')

        self._refresh_table()

    def _on_row_double_clicked(self, r: int, c: int):
        """双击行 → 加载参数到编辑区."""
        if r < 0 or r >= len(self._quote_rows): return
        row = self._quote_rows[r]

        # 切换到对应的 STP
        stp_path = row['stp_path']
        for i in range(self.stp_combo.count()):
            if self.stp_combo.itemData(i) == stp_path:
                self.stp_combo.setCurrentIndex(i)
                break

        # 填充材料
        self.material_input.blockSignals(True)
        self.material_input.setText(row['material'])
        self.material_input.blockSignals(False)
        self._on_material_changed(row['material'])

        # 填充参数
        self.net_weight_spin.setValue(row['net_weight'])
        self.cavities_spin.setValue(row['cavities'])
        self.runner_spin.setValue(row['runner'])
        self.cycle_spin.setValue(row['cycle'])
        self.defect_spin.setValue(row['defect'])
        self.post_process_spin.setValue(row['post'])

        # 进入编辑模式
        self._editing_row_idx = r
        self.add_btn.setText('✏️ 更新此行')
        self.add_btn.setStyleSheet(self._btn_style(C_ACCENT, True))
        self._highlight_editing_row(r)
        self._status(f'编辑模式: 第 {r+1} 行 — 修改参数后点"更新此行"')

    def _on_cancel_edit(self):
        self._cancel_edit_mode()

    def _cancel_edit_mode(self):
        if self._editing_row_idx >= 0:
            self._clear_row_highlight(self._editing_row_idx)
        self._editing_row_idx = -1
        self.add_btn.setText('➕ 添加/更新到清单')
        self.add_btn.setStyleSheet(self._btn_style(C_GREEN, True))
        self._status('已取消编辑')

    def _on_delete_row(self):
        sel = self.table.selectionModel().selectedRows()
        if not sel: return
        for idx in sorted([s.row() for s in sel], reverse=True):
            if idx < len(self._quote_rows):
                if idx == self._editing_row_idx:
                    self._cancel_edit_mode()
                del self._quote_rows[idx]
        self._refresh_table()

    def _highlight_editing_row(self, r: int):
        for j in range(N_COLS):
            item = self.table.item(r, j)
            if item:
                item.setBackground(QColor(C_EDIT_BG))

    def _clear_row_highlight(self, r: int):
        if r >= self.table.rowCount(): return
        for j in range(N_COLS):
            item = self.table.item(r, j)
            if item:
                if (r % 2) == 0:
                    item.setBackground(QColor('#F7F9FC'))
                else:
                    item.setBackground(QColor(C_WHITE))

    def _refresh_table(self):
        self.table.setRowCount(len(self._quote_rows))
        for i, r in enumerate(self._quote_rows):
            vals = [
                str(i+1), r['stp_name'], r['material'],
                f'{r["net_weight"]:.1f}', str(r['cavities']),
                f'{r["cycle"]:.0f}', f'{r["defect"]:.1f}',
                f'{r["post"]:.4f}', f'{r["mat_cost"]:.4f}',
                f'{r["mold_cost"]:.4f}', f'{r["pkg_cost"]:.4f}',
                f'{r["trans_cost"]:.4f}', f'{r["subtotal"]:.4f}',
                f'{r["mgmt_fee"]:.4f}', f'{r["profit"]:.4f}',
                f'{r["final"]:.4f}',
            ]
            for j, v in enumerate(vals):
                item = QTableWidgetItem(v)
                item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                item.setForeground(QColor(C_TEXT))
                if j >= 15:  # 未税单价
                    item.setBackground(QColor('#FFF3E8'))
                    f = item.font(); f.setBold(True); item.setFont(f)
                self.table.setItem(i, j, item)

        self.export_btn.setEnabled(len(self._quote_rows) > 0)

    # ── 导出 ──────────────────────────────────────

    def _on_export(self):
        if not self._quote_rows:
            QMessageBox.warning(self, '提示', '报价清单为空，请先添加报价行'); return

        data_list = []
        for r in self._quote_rows:
            data_list.append(QuoteData(
                part_number=self.part_number_edit.text() or '未命名',
                part_name=self.part_name_edit.text() or Path(r['stp_path']).stem,
                material_name=r['material'],
                dimensions=r['dims'],
                mold_type='单色',
                material_price=r['material_price'],
                net_weight_g=r['net_weight'], runner_weight_g=r['runner'],
                defect_rate_pct=r['defect'], cavities=r['cavities'],
                machine_tonnage=r['machine_tonnage'], machine_rate=r['machine_rate'],
                cycle_time_sec=r['cycle'],
                material_cost=r['mat_cost'], molding_cost=r['mold_cost'],
                post_process_cost=r['post'],
                packaging_cost=r['pkg_cost'], transport_cost=r['trans_cost'],
                subtotal=r['subtotal'],
                management_rate=r['mgmt_rate'], management_fee=r['mgmt_fee'],
                profit_rate=r['profit_rate'], profit=r['profit'],
                final_price=r['final'],
            ))

        default_name = f'{self.part_number_edit.text() or "报价清单"}.xlsx'
        path, _ = QFileDialog.getSaveFileName(
            self, '保存报价单', default_name, 'Excel 文件 (*.xlsx);;所有文件 (*.*)')
        if not path: return

        try:
            out = export_quote_multi(data_list, path)
            self._status(f'已导出: {out}')
            QMessageBox.information(self, '成功', f'报价单已保存到:\n{out}')
        except Exception as e:
            import traceback
            tb = traceback.format_exc()
            QMessageBox.critical(self, '导出失败',
                f'导出出错，请检查以下信息:\n\n{str(e)}\n\n详情:\n{tb}')
