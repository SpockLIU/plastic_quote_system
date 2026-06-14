"""塑胶件报价系统 — 应用入口."""

import sys
from PySide6.QtWidgets import QApplication
from gui.main_window import MainWindow


def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')

    # 全局样式
    app.setStyleSheet("""
        QMainWindow { background-color: #F0F2F5; }
        QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox {
            color: #1D2939;
            padding: 6px 8px; border: 1px solid #D0D5DD;
            border-radius: 4px; font-size: 13px;
            background-color: #FFFFFF;
        }
        QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus {
            color: #1D2939;
            border-color: #1E3A5F;
        }
        QLabel { color: #1D2939; }
        QStatusBar { font-size: 11px; color: #5F6B7A; }
    """)

    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == '__main__':
    main()
