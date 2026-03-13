# ui/main_window.py – Hauptfenster SP TreeSize
from __future__ import annotations

from PySide6.QtWidgets import (
    QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QStatusBar,
)
from PySide6.QtCore import Qt
from PySide6.QtGui import QFont

from core.config import APP_NAME, APP_VERSION
from core.auth import AuthManager
from ui.tabs.sharepoint_tab import SharePointTab


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.auth = AuthManager()
        self.setWindowTitle(f"{APP_NAME}  v{APP_VERSION}")
        self.resize(1300, 860)
        self.setMinimumSize(900, 600)

        # ── Zentrales Widget ────────────────────────────────────────────────────
        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        # ── Header ──────────────────────────────────────────────────────────────
        header = QWidget()
        header.setFixedHeight(52)
        header.setStyleSheet("background:#1F3864;")
        h_lay = QHBoxLayout(header)
        h_lay.setContentsMargins(16, 0, 16, 0)

        title_lbl = QLabel(f"📁  {APP_NAME}")
        title_lbl.setStyleSheet("color:white; font-size:18px; font-weight:bold;")
        h_lay.addWidget(title_lbl)

        h_lay.addStretch(1)

        ver_lbl = QLabel(f"v{APP_VERSION}")
        ver_lbl.setStyleSheet("color:#aac4e8; font-size:11px;")
        h_lay.addWidget(ver_lbl)

        layout.addWidget(header)

        # ── Haupt-Tab ────────────────────────────────────────────────────────────
        self.sp_tab = SharePointTab(auth=self.auth)
        layout.addWidget(self.sp_tab, 1)

        # ── Statusleiste ────────────────────────────────────────────────────────
        bar = QStatusBar()
        bar.setStyleSheet("font-size:11px; color:#555;")
        bar.showMessage("Bereit  ·  Bitte Admin-URL eingeben und anmelden.")
        self.setStatusBar(bar)
        self._status_bar = bar

    def set_status(self, msg: str) -> None:
        self._status_bar.showMessage(msg)
