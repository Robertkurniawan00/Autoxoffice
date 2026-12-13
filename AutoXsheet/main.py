"""Entry point for AutoXsheet — Spreadsheet, Analytics & Automation Studio."""

import ctypes
import sys
from PySide6.QtCore import Qt
from PySide6.QtGui import QGuiApplication
from PySide6.QtWidgets import QApplication
from engine.portable_config import load_portable_config
from gui.excel_icons import make_app_window_icon
from gui.excel_styles import build_excel_palette
from gui.main_window import MainWindow


def main() -> int:
    if len(sys.argv) > 1:
        arg1 = sys.argv[1]
        if arg1 == "--mcp":
            from engine.mcp_server import main as mcp_main
            return mcp_main(sys.argv[2:])
        if arg1 in ("--help", "-h"):
            print("AutoXsheet v1.0.0\nUsage:\n  AutoXsheet_Portable.exe [file.xlsx|csv|json|db]\n  AutoXsheet_Portable.exe --mcp [--http [port]] [--workbook file.xlsx]")
            return 0
        if arg1 in ("--version", "-v"):
            print("AutoXsheet v1.0.0")
            return 0
    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("AutoXsheet.Desktop.Studio.2.0")
        except Exception:
            pass
    QGuiApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
    )
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    cfg = load_portable_config()
    app.setPalette(build_excel_palette(str(cfg.get("theme", "obsidian_pro"))))
    app.setApplicationName("AutoXsheet")
    app_icon = make_app_window_icon()
    app.setWindowIcon(app_icon)
    win = MainWindow()
    win.setWindowIcon(app_icon)
    if len(sys.argv) > 1 and not sys.argv[1].startswith("-"):
        win.open_any_data_file(sys.argv[1])
    win.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
