"""路径工具 — 处理 exe 打包后的路径."""

import sys
from pathlib import Path


def get_app_dir() -> Path:
    """返回 exe 所在目录."""
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    else:
        return Path(__file__).parent.parent


def get_resource_dir() -> Path:
    """返回打包后的资源目录 (_MEIPASS) 或开发目录."""
    if getattr(sys, 'frozen', False):
        # PyInstaller 解压临时目录
        return Path(sys._MEIPASS)
    else:
        return Path(__file__).parent.parent


def get_data_dir() -> Path:
    """返回用户可编辑的数据文件目录 (exe 同级的 templates/)."""
    app_dir = get_app_dir()
    tpl = app_dir / 'templates'
    if tpl.exists():
        return tpl
    # Fallback: 开发模式
    return Path(__file__).parent / 'templates'
