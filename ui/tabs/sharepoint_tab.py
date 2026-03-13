# ui/tabs/sharepoint_tab.py – SharePoint TreeSize & Report Tab
from __future__ import annotations

import csv
from pathlib import Path
from typing import List, Optional

from PySide6.QtCore import Qt, QThread, QObject, Signal
from PySide6.QtGui import QTextCursor, QColor, QBrush, QFont
from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton,
    QTableWidget, QTableWidgetItem, QTreeWidget, QTreeWidgetItem,
    QHeaderView, QSplitter, QTextEdit, QLineEdit,
    QMessageBox, QFileDialog, QGroupBox, QComboBox,
    QAbstractItemView, QProgressBar, QFrame,
)

from core.sharepoint_treesize import SPFolder, SPFile, SPSite, TreeSizeResult, build_tree
from core.report_export import export_treesize_xlsx, export_management_report
from ui.widgets.workers import SitesWorker, TreeSizeWorker, DiagnoseWorker


# ── Login Worker (QThread – macOS-sicher) ─────────────────────────────────────

class _LoginWorker(QObject):
    """Führt den MSAL Device-Flow im QThread aus – kein UI-Aufruf aus Background-Thread."""
    progress = Signal(str)
    finished = Signal(str)   # graph_token
    failed   = Signal(str)   # error message

    def __init__(self, admin_url: str, auth):
        super().__init__()
        self._admin_url = admin_url
        self._auth      = auth

    def run(self) -> None:
        try:
            token = self._auth.login_graph(
                progress_emit=lambda p, m: self.progress.emit(m)
            )
            self.finished.emit(token)
        except Exception as e:
            self.failed.emit(str(e))


# ── Sortierbare Zahl-Items ─────────────────────────────────────────────────────

class _NumItem(QTableWidgetItem):
    def __init__(self, val: float, display: str = ""):
        super().__init__(display or str(val))
        self.setData(Qt.UserRole, float(val))
        self.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)

    def __lt__(self, other):
        try:
            return float(self.data(Qt.UserRole) or 0) < float(other.data(Qt.UserRole) or 0)
        except Exception:
            return super().__lt__(other)


# ── Haupt-Tab ──────────────────────────────────────────────────────────────────

class SharePointTab(QWidget):
    """
    SharePoint TreeSize & Management Report

    Features:
    - Alle Sites des Tenants laden (Graph API, kein SP-Admin nötig)
    - Alle Bibliotheken einer Site analysieren
    - Interaktiver Ordnerbaum mit Suche
    - Top-Dateien-Ansicht (Top 200 in UI, alle im Export)
    - Export: Rohdaten-Excel, Management-Report, CSV
    - Management-Report: Übersicht, Nach Größe, Bibliothek, Altersanalyse
    """

    def __init__(self, auth=None, parent=None):
        super().__init__(parent)
        self._auth   = auth
        self._thread: Optional[QThread] = None
        self._worker = None
        self._sites:  List[SPSite] = []
        self._result: Optional[TreeSizeResult] = None
        self._admin_url: str = ""
        self._graph_token: Optional[str] = None
        self._init_ui()

    # ── UI aufbauen ────────────────────────────────────────────────────────────

    def _init_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setSpacing(6)
        root.setContentsMargins(8, 8, 8, 8)

        # ── Info-Banner ────────────────────────────────────────────────────────
        hint = QLabel(
            "ℹ️  <b>Graph API</b> (Global Admin reicht) für Sites-Liste  ·  "
            "<b>PnP.PowerShell</b> für Ordner-Analyse  ·  "
            "Tenant-Admin-URL: <code>https://&lt;tenant&gt;-admin.sharepoint.com</code>"
        )
        hint.setWordWrap(True)
        hint.setStyleSheet(
            "padding:6px 10px; background:#e8f4fd; "
            "border:1px solid #90caf9; border-radius:4px; font-size:12px;"
        )
        root.addWidget(hint)

        # ── Zeile 1: Verbindung ────────────────────────────────────────────────
        row1 = QHBoxLayout()
        row1.addWidget(QLabel("Admin URL:"))
        self.le_admin_url = QLineEdit()
        self.le_admin_url.setPlaceholderText("https://contoso-admin.sharepoint.com")
        row1.addWidget(self.le_admin_url, 3)

        self.btn_login = QPushButton("🔑  Anmelden")
        self.btn_login.clicked.connect(self._do_login)
        self.btn_login.setStyleSheet("font-weight:bold;")
        row1.addWidget(self.btn_login)

        self.btn_load_sites = QPushButton("🔄  Sites laden")
        self.btn_load_sites.clicked.connect(self._load_sites)
        self.btn_load_sites.setEnabled(False)
        row1.addWidget(self.btn_load_sites)

        self.btn_logout = QPushButton("🚪  Abmelden")
        self.btn_logout.clicked.connect(self._do_logout)
        self.btn_logout.setEnabled(False)
        self.btn_logout.setStyleSheet("color:#666;")
        row1.addWidget(self.btn_logout)

        root.addLayout(row1)

        # ── Zeile 2: Site-Auswahl + Analyse ────────────────────────────────────
        row2 = QHBoxLayout()
        row2.addWidget(QLabel("Site:"))
        self.combo_site = QComboBox()
        self.combo_site.setMinimumWidth(420)
        self.combo_site.setEnabled(False)
        row2.addWidget(self.combo_site, 1)

        self.btn_analyze = QPushButton("🌲  Alle Bibliotheken analysieren")
        self.btn_analyze.clicked.connect(self._run_treesize)
        self.btn_analyze.setEnabled(False)
        self.btn_analyze.setStyleSheet("font-weight:bold;")
        row2.addWidget(self.btn_analyze)

        root.addLayout(row2)

        # ── Zeile 3: Export-Buttons ────────────────────────────────────────────
        row3 = QHBoxLayout()

        self.btn_mgmt_report = QPushButton("📊  Management Report…")
        self.btn_mgmt_report.clicked.connect(self._export_mgmt_report)
        self.btn_mgmt_report.setEnabled(False)
        self.btn_mgmt_report.setStyleSheet(
            "font-weight:bold; background:#1F3864; color:white; padding:4px 12px;"
        )
        self.btn_mgmt_report.setToolTip(
            "Erstellt Management-Report (Excel) mit 4 Sheets:\n"
            "  • Übersicht / KPIs\n"
            "  • Verzeichnisse nach Größe\n"
            "  • Auswertung nach Bibliothek\n"
            "  • Altersanalyse (wann zuletzt geändert)"
        )
        row3.addWidget(self.btn_mgmt_report)

        sep = QFrame()
        sep.setFrameShape(QFrame.VLine)
        sep.setStyleSheet("color:#ccc;")
        row3.addWidget(sep)

        self.btn_export_xlsx = QPushButton("📥  Rohdaten Excel…")
        self.btn_export_xlsx.clicked.connect(self._export_xlsx)
        self.btn_export_xlsx.setEnabled(False)
        row3.addWidget(self.btn_export_xlsx)

        self.btn_export_csv = QPushButton("📄  CSV…")
        self.btn_export_csv.clicked.connect(self._export_csv)
        self.btn_export_csv.setEnabled(False)
        row3.addWidget(self.btn_export_csv)

        sep2 = QFrame()
        sep2.setFrameShape(QFrame.VLine)
        sep2.setStyleSheet("color:#ccc;")
        row3.addWidget(sep2)

        self.btn_diagnose = QPushButton("🔍  Diagnose")
        self.btn_diagnose.clicked.connect(self._run_diagnose)
        self.btn_diagnose.setEnabled(False)
        self.btn_diagnose.setToolTip(
            "Zeigt alle Drives und Listen der gewählten Site –\n"
            "hilft fehlende Bibliotheken zu finden."
        )
        row3.addWidget(self.btn_diagnose)

        row3.addStretch(1)
        root.addLayout(row3)

        # ── Fortschritt + Status ────────────────────────────────────────────────
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        self.progress_bar.setMaximumHeight(14)
        self.progress_bar.setRange(0, 100)
        root.addWidget(self.progress_bar)

        self.lbl_status = QLabel("")
        self.lbl_status.setStyleSheet("color:#444; font-size:12px; padding:2px 0;")
        root.addWidget(self.lbl_status)

        # ── Log ────────────────────────────────────────────────────────────────
        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setMaximumHeight(180)
        self.log.setStyleSheet(
            "font-family:Consolas,monospace; font-size:11px; "
            "background:#1e1e1e; color:#d4d4d4; border-radius:3px;"
        )
        root.addWidget(self.log)

        # ── Splitter: Baum | Dateien ────────────────────────────────────────────
        splitter = QSplitter(Qt.Horizontal)

        # Linke Seite: Ordnerbaum
        left_box = QGroupBox("Ordnerstruktur (alle Bibliotheken)")
        left_lay = QVBoxLayout(left_box)

        search_row = QHBoxLayout()
        search_row.addWidget(QLabel("🔍"))
        self.le_search = QLineEdit()
        self.le_search.setPlaceholderText("Ordner suchen…")
        self.le_search.textChanged.connect(self._on_search)
        search_row.addWidget(self.le_search)
        left_lay.addLayout(search_row)

        self.tree = QTreeWidget()
        self.tree.setColumnCount(6)
        self.tree.setHeaderLabels(["Ordner", "Gesamt", "Direkt", "Dateien", "Bibliothek", "Ebene"])
        hdr = self.tree.header()
        hdr.setSectionResizeMode(0, QHeaderView.Stretch)
        for col in (1, 2, 3, 4, 5):
            hdr.setSectionResizeMode(col, QHeaderView.ResizeToContents)
        self.tree.setSortingEnabled(True)
        self.tree.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tree.setAlternatingRowColors(True)
        self.tree.itemExpanded.connect(self._on_item_expanded)
        left_lay.addWidget(self.tree)
        splitter.addWidget(left_box)

        # Rechte Seite: Top-Dateien
        right_box = QGroupBox("Größte Dateien (Top 200 in Ansicht – Export enthält alle)")
        right_lay = QVBoxLayout(right_box)
        self.file_table = QTableWidget(0, 6)
        self.file_table.setHorizontalHeaderLabels(
            ["Dateiname", "Bibliothek", "Größe", "MB", "Zuletzt geändert", "Pfad"]
        )
        fhdr = self.file_table.horizontalHeader()
        for i in range(5):
            fhdr.setSectionResizeMode(i, QHeaderView.ResizeToContents)
        fhdr.setSectionResizeMode(5, QHeaderView.Stretch)
        self.file_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.file_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.file_table.verticalHeader().setVisible(False)
        self.file_table.setSortingEnabled(True)
        right_lay.addWidget(self.file_table)
        splitter.addWidget(right_box)

        splitter.setSizes([640, 380])
        root.addWidget(splitter, 1)

    # ── Login / Logout ─────────────────────────────────────────────────────────

    def _do_login(self) -> None:
        admin_url = self.le_admin_url.text().strip()
        if not admin_url:
            QMessageBox.warning(self, "Hinweis",
                "Bitte zuerst die Tenant Admin URL eingeben.\n"
                "z.B.: https://contoso-admin.sharepoint.com")
            return
        self._admin_url = admin_url
        self._set_status("Anmeldung läuft – Browser öffnet sich …")
        self._set_buttons_busy(True)

        if not self._auth:
            from core.auth import AuthManager
            self._auth = AuthManager()

        self._login_thread = QThread(self)
        self._login_worker = _LoginWorker(admin_url, self._auth)
        self._login_worker.moveToThread(self._login_thread)
        self._login_thread.started.connect(self._login_worker.run)
        self._login_worker.progress.connect(self._set_status, Qt.QueuedConnection)
        self._login_worker.finished.connect(self._on_login_ok,   Qt.QueuedConnection)
        self._login_worker.failed.connect(self._on_login_fail,   Qt.QueuedConnection)
        self._login_worker.finished.connect(self._login_thread.quit)
        self._login_worker.failed.connect(self._login_thread.quit)
        self._login_worker.finished.connect(self._login_worker.deleteLater)
        self._login_worker.failed.connect(self._login_worker.deleteLater)
        self._login_thread.finished.connect(self._login_thread.deleteLater)
        self._login_thread.start()

    def _on_login_ok(self, token: str) -> None:
        self._graph_token = token
        self._set_status("Angemeldet ✅")
        self.btn_load_sites.setEnabled(True)
        self.btn_logout.setEnabled(True)
        self.btn_login.setEnabled(False)
        self._set_buttons_busy(False)

    def _on_login_fail(self, err: str) -> None:
        self._set_status(f"Anmeldung fehlgeschlagen ❌")
        self._set_buttons_busy(False)
        QMessageBox.critical(self, "Login-Fehler", err)

    def _do_logout(self) -> None:
        if self._auth:
            try:
                self._auth.logout()
            except Exception:
                pass
        self._graph_token = None
        self._auth = None
        self.btn_login.setEnabled(True)
        self.btn_logout.setEnabled(False)
        self.btn_load_sites.setEnabled(False)
        self.btn_analyze.setEnabled(False)
        self.combo_site.clear()
        self.combo_site.setEnabled(False)
        self._set_status("Abgemeldet.")

    # ── Sites laden ────────────────────────────────────────────────────────────

    def _load_sites(self) -> None:
        if not self._graph_token:
            QMessageBox.warning(self, "Hinweis", "Bitte erst anmelden.")
            return
        if self._thread and self._thread.isRunning():
            QMessageBox.warning(self, "Hinweis", "Es läuft bereits ein Vorgang.")
            return
        self.log.clear()
        self.combo_site.clear()
        self.combo_site.setEnabled(False)
        self.btn_analyze.setEnabled(False)
        self._set_status("Sites werden geladen …")
        self._start_worker(
            SitesWorker(self._admin_url, self._graph_token),
            self._on_sites_loaded,
            self._on_error,
        )

    def _on_sites_loaded(self, sites: List[SPSite]) -> None:
        self._cleanup_thread()
        self._sites = sites
        self.combo_site.blockSignals(True)
        self.combo_site.clear()
        for s in sorted(sites, key=lambda x: x.title.lower()):
            used = f"{s.storage_used_gb:.1f} GB" if s.storage_used_gb else "? GB"
            self.combo_site.addItem(f"{s.title}  ({used})  – {s.url}", userData=s.url)
        self.combo_site.blockSignals(False)
        self.combo_site.setEnabled(True)
        self.btn_analyze.setEnabled(True)
        self.btn_diagnose.setEnabled(True)
        self._set_status(f"{len(sites)} Sites geladen ✅")

    # ── Analyse ────────────────────────────────────────────────────────────────

    def _run_treesize(self) -> None:
        site_url = self.combo_site.currentData()
        if not site_url:
            QMessageBox.warning(self, "Hinweis", "Bitte Site auswählen.")
            return
        if self._thread and self._thread.isRunning():
            QMessageBox.warning(self, "Hinweis", "Es läuft bereits ein Vorgang.")
            return

        self.tree.clear()
        self.file_table.setRowCount(0)
        self._set_export_buttons(False)
        self._result = None
        self.log.clear()

        title = self.combo_site.currentText().split("–")[0].strip()
        self._set_status(f"Analysiere {title} …")

        sp_token = None
        try:
            if self._auth:
                sp_token = self._auth.get_sp_token_silent(self._admin_url)
                if sp_token:
                    self._log("[INFO] SP-Token aus Cache ✅ (Versionsgrößen werden geladen)")
                else:
                    self._log("[INFO] SP-Token nicht im Cache – wird im Hintergrund geholt")
        except Exception as e:
            self._log(f"[WARN] SP-Token: {e}")

        self._start_worker(
            TreeSizeWorker(site_url, self._graph_token, sp_token,
                           self._auth, self._admin_url),
            self._on_treesize_done,
            self._on_error,
        )

    def _on_treesize_done(self, result: TreeSizeResult) -> None:
        self._cleanup_thread()
        self._result = result
        self._fill_tree(result)
        self._fill_file_table(result.top_files)
        self._set_export_buttons(True)

        root_folders = [f for f in result.folders if f.level == 0]
        total_gb     = sum(f.total_size_gb         for f in root_folders)
        total_ver    = sum(f.total_size_with_ver_gb for f in root_folders)
        ver_suffix   = f"  |  inkl. Versionen: {total_ver:.2f} GB" if total_ver > total_gb * 1.05 else ""
        self._set_status(
            f"Fertig ✅  –  {len(result.folders)} Ordner  |  "
            f"{len(result.all_files)} Dateien  |  Gesamt: {total_gb:.2f} GB{ver_suffix}"
        )

    # ── Ordnerbaum ────────────────────────────────────────────────────────────

    def _fill_tree(self, result: TreeSizeResult) -> None:
        self.tree.setSortingEnabled(False)
        self.tree.clear()
        for root_folder in build_tree(result.folders):
            item = self._make_tree_item(root_folder)
            self._add_children(item, root_folder)
            self.tree.addTopLevelItem(item)
            item.setExpanded(True)
        self.tree.setSortingEnabled(True)
        self.tree.sortByColumn(1, Qt.DescendingOrder)

    def _make_tree_item(self, folder: SPFolder) -> QTreeWidgetItem:
        item = QTreeWidgetItem()
        item.setData(0, Qt.UserRole, folder)

        name = folder.folder_name or folder.folder_path.split("/")[-1]
        item.setText(0, name)
        item.setToolTip(0, folder.folder_path)

        item.setData(1, Qt.UserRole, folder.total_size_bytes)
        ver_gb = folder.total_size_with_ver_gb
        if ver_gb > 0 and ver_gb > folder.total_size_gb * 1.05:
            ver_str = folder.total_size_with_ver_readable or f"{ver_gb:.2f} GB"
            item.setText(1, f"{folder.total_size_readable}  ({ver_str})")
            item.setForeground(1, QBrush(QColor("#C00000")))
            item.setFont(1, QFont("Arial", -1, QFont.Bold))
        else:
            item.setText(1, folder.total_size_readable)
            if folder.total_size_gb >= 10:
                item.setForeground(1, QBrush(QColor("#C00000")))
                item.setFont(1, QFont("Arial", -1, QFont.Bold))
            elif folder.total_size_gb >= 1:
                item.setForeground(1, QBrush(QColor("#C55A11")))
        item.setTextAlignment(1, Qt.AlignRight | Qt.AlignVCenter)

        item.setData(2, Qt.UserRole, folder.direct_size_bytes)
        item.setText(2, folder.direct_size_readable)
        item.setTextAlignment(2, Qt.AlignRight | Qt.AlignVCenter)

        item.setData(3, Qt.UserRole, folder.total_file_count)
        item.setText(3, str(folder.total_file_count))
        item.setTextAlignment(3, Qt.AlignRight | Qt.AlignVCenter)

        item.setText(4, folder.library_name)
        item.setText(5, str(folder.level))
        item.setTextAlignment(5, Qt.AlignCenter)
        return item

    def _add_children(self, parent: QTreeWidgetItem, folder: SPFolder) -> None:
        for child in folder.children:
            child_item = self._make_tree_item(child)
            self._add_children(child_item, child)
            parent.addChild(child_item)

    def _on_item_expanded(self, item: QTreeWidgetItem) -> None:
        item.sortChildren(1, Qt.DescendingOrder)

    def _on_search(self, text: str) -> None:
        query = text.strip().lower()

        def _visible(item: QTreeWidgetItem, q: str) -> bool:
            own = (q in item.text(0).lower() or
                   q in (item.toolTip(0) or "").lower() or
                   q in item.text(4).lower())
            child_match = any(_visible(item.child(i), q) for i in range(item.childCount()))
            visible = own or child_match or not q
            item.setHidden(not visible)
            if child_match and q:
                item.setExpanded(True)
            return visible

        for i in range(self.tree.topLevelItemCount()):
            _visible(self.tree.topLevelItem(i), query)

    # ── Datei-Tabelle ──────────────────────────────────────────────────────────

    def _fill_file_table(self, files: List[SPFile]) -> None:
        self.file_table.setSortingEnabled(False)
        self.file_table.setUpdatesEnabled(False)
        self.file_table.setRowCount(0)
        for f in files:
            row = self.file_table.rowCount()
            self.file_table.insertRow(row)
            self.file_table.setItem(row, 0, QTableWidgetItem(f.file_name))
            self.file_table.setItem(row, 1, QTableWidgetItem(f.library_name))
            self.file_table.setItem(row, 2, _NumItem(f.size_bytes, f.size_readable))
            self.file_table.setItem(row, 3, _NumItem(f.size_mb, f"{f.size_mb:.2f}"))
            self.file_table.setItem(row, 4, QTableWidgetItem(
                f.last_modified[:10] if f.last_modified else ""
            ))
            p = QTableWidgetItem(f.file_path)
            p.setToolTip(f.file_path)
            self.file_table.setItem(row, 5, p)
        self.file_table.setUpdatesEnabled(True)
        self.file_table.setSortingEnabled(True)

    # ── Diagnose ──────────────────────────────────────────────────────────────

    def _run_diagnose(self) -> None:
        site_url = self.combo_site.currentData()
        if not site_url or not self._graph_token:
            QMessageBox.warning(self, "Hinweis", "Bitte anmelden und Site auswählen.")
            return
        if self._thread and self._thread.isRunning():
            QMessageBox.warning(self, "Hinweis", "Es läuft bereits ein Vorgang.")
            return
        self.log.clear()
        self._set_status("Diagnose läuft …")
        self._start_worker(
            DiagnoseWorker(site_url, self._graph_token),
            lambda _: self._set_status("Diagnose fertig ✅"),
            self._on_error,
        )

    # ── Exports ───────────────────────────────────────────────────────────────

    def _export_mgmt_report(self) -> None:
        if not self._result:
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "Management Report speichern",
            "SharePoint_Management_Report.xlsx", "Excel (*.xlsx)"
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            has_dates = export_management_report(path, self._result)
            note = "" if has_dates else (
                "\n\n⚠️  Hinweis: Keine Datumsfelder in den Daten.\n"
                "Bitte Analyse neu starten – das PowerShell-Script\n"
                "liefert jetzt lastModifiedDateTime."
            )
            QMessageBox.information(self, "Management Report",
                f"Report erstellt:\n{path}{note}")
        except Exception as e:
            QMessageBox.critical(self, "Fehler", str(e))

    def _export_xlsx(self) -> None:
        if not self._result:
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "Excel speichern", "SharePoint_TreeSize.xlsx", "Excel (*.xlsx)"
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            export_treesize_xlsx(path, self._result)
            QMessageBox.information(self, "Export",
                f"Exportiert ({len(self._result.all_files)} Dateien):\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "Fehler", str(e))

    def _export_csv(self) -> None:
        if not self._result:
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "CSV speichern", "SharePoint_Ordner.csv", "CSV (*.csv)"
        )
        if not path:
            return
        if not path.lower().endswith(".csv"):
            path += ".csv"
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.DictWriter(f, fieldnames=[
                    "folder_path", "folder_name", "library_name", "level",
                    "total_size_readable", "total_size_gb", "total_file_count",
                    "direct_size_readable", "direct_size_gb", "direct_file_count",
                ])
                w.writeheader()
                for folder in sorted(self._result.folders,
                                     key=lambda x: x.total_size_bytes, reverse=True):
                    w.writerow({
                        "folder_path":          folder.folder_path,
                        "folder_name":          folder.folder_name,
                        "library_name":         folder.library_name,
                        "level":                folder.level,
                        "total_size_readable":  folder.total_size_readable,
                        "total_size_gb":        folder.total_size_gb,
                        "total_file_count":     folder.total_file_count,
                        "direct_size_readable": folder.direct_size_readable,
                        "direct_size_gb":       folder.direct_size_gb,
                        "direct_file_count":    folder.direct_file_count,
                    })
            # 2. CSV: alle Dateien
            file_path = path.replace(".csv", "_dateien.csv")
            with open(file_path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.DictWriter(f, fieldnames=[
                    "file_name", "library_name", "size_readable", "size_mb", "size_gb",
                    "last_modified", "created", "file_path", "parent_folder",
                ])
                w.writeheader()
                for fi in self._result.all_files:
                    w.writerow({
                        "file_name":     fi.file_name,
                        "library_name":  fi.library_name,
                        "size_readable": fi.size_readable,
                        "size_mb":       fi.size_mb,
                        "size_gb":       fi.size_gb,
                        "last_modified": fi.last_modified,
                        "created":       fi.created,
                        "file_path":     fi.file_path,
                        "parent_folder": fi.parent_folder,
                    })
            QMessageBox.information(self, "CSV Export",
                f"Exportiert:\n{path}\n{file_path}")
        except Exception as e:
            QMessageBox.critical(self, "Fehler", str(e))

    # ── Worker Helpers ─────────────────────────────────────────────────────────

    def _start_worker(self, worker, on_ok, on_err) -> None:
        self._thread = QThread(self)
        self._worker = worker
        worker.moveToThread(self._thread)
        self._thread.started.connect(worker.run)
        worker.progress.connect(self._on_progress, Qt.QueuedConnection)
        worker.log_line.connect(self._append_log, Qt.QueuedConnection)
        if hasattr(worker, "notify"):
            worker.notify.connect(
                lambda title, msg: QMessageBox.information(self, title, msg),
                Qt.QueuedConnection,
            )
        worker.finished.connect(on_ok, Qt.QueuedConnection)
        worker.failed.connect(on_err, Qt.QueuedConnection)
        worker.finished.connect(self._thread.quit)
        worker.failed.connect(self._thread.quit)
        worker.finished.connect(worker.deleteLater)
        worker.failed.connect(worker.deleteLater)
        self._thread.finished.connect(self._thread.deleteLater)
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(True)
        self._thread.start()

    def _cleanup_thread(self) -> None:
        if self._thread:
            try:
                self._thread.quit()
                self._thread.wait(5000)
            except Exception:
                pass
        self._thread = None
        self._worker = None
        self.progress_bar.setVisible(False)

    def _on_progress(self, value: int, msg: str) -> None:
        self.progress_bar.setValue(value)
        self._set_status(msg)

    def _append_log(self, text: str) -> None:
        self.log.moveCursor(QTextCursor.End)
        self.log.insertPlainText(text.rstrip("\n") + "\n")
        self.log.moveCursor(QTextCursor.End)

    def _log(self, text: str) -> None:
        self._append_log(text)

    def _set_status(self, text: str) -> None:
        self.lbl_status.setText(text)

    def _set_export_buttons(self, enabled: bool) -> None:
        self.btn_mgmt_report.setEnabled(enabled)
        self.btn_export_xlsx.setEnabled(enabled)
        self.btn_export_csv.setEnabled(enabled)

    def _set_buttons_busy(self, busy: bool) -> None:
        self.btn_login.setEnabled(not busy)
        self.btn_load_sites.setEnabled(not busy and bool(self._graph_token))

    def _on_error(self, err: str) -> None:
        self._cleanup_thread()
        self._append_log(f"\n[ERROR] {err}\n")
        QMessageBox.critical(self, "Fehler", str(err))
        self._set_status("Fehler ❌")

    # Öffentliche API für externe Nutzung (z.B. Einbettung in anderes Projekt)
    def set_auth(self, auth) -> None:
        self._auth = auth

    def set_graph_token(self, token: str) -> None:
        self._graph_token = token
        self.btn_load_sites.setEnabled(True)
        self.btn_logout.setEnabled(True)
        self.btn_login.setEnabled(False)
