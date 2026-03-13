# app.py – SharePoint TreeSize & Report Tool
# Einstiegspunkt für direkte Ausführung und PyInstaller EXE
from __future__ import annotations

import sys
import faulthandler
import traceback
from datetime import datetime
from pathlib import Path

from PySide6.QtWidgets import QApplication
from PySide6.QtCore import qInstallMessageHandler, QtMsgType

LOG_FILE = Path.cwd() / "crashlog.txt"


def _log(line: str) -> None:
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(f"[{ts}] {line}\n")
    except Exception:
        pass


def _qt_handler(mode: QtMsgType, context, message: str) -> None:
    prefixes = {
        QtMsgType.QtDebugMsg:    "QT_DEBUG",
        QtMsgType.QtInfoMsg:     "QT_INFO",
        QtMsgType.QtWarningMsg:  "QT_WARN",
        QtMsgType.QtCriticalMsg: "QT_CRIT",
        QtMsgType.QtFatalMsg:    "QT_FATAL",
    }
    prefix = prefixes.get(mode, "QT")
    where = ""
    try:
        if context and context.file:
            where = f"{context.file}:{context.line} "
    except Exception:
        pass
    _log(f"{prefix} {where}{message}")


def main() -> int:
    faulthandler.enable()
    _log("=== APP START ===")
    _log(f"Python {sys.version} | Executable: {sys.executable}")

    app = QApplication(sys.argv)
    app.setApplicationName("SP TreeSize")
    app.setOrganizationName("SP-Tools")

    qInstallMessageHandler(_qt_handler)

    try:
        from ui.main_window import MainWindow
        win = MainWindow()
        win.show()
        return app.exec()
    except Exception as exc:
        _log(f"FATAL: {exc}\n{traceback.format_exc()}")
        from PySide6.QtWidgets import QMessageBox
        QMessageBox.critical(None, "Startfehler", str(exc))
        return 1


if __name__ == "__main__":
    sys.exit(main())
