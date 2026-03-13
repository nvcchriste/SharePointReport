# ui/widgets/workers.py – QThread Worker für Hintergrundoperationen
from __future__ import annotations

import shutil
import subprocess
import threading
from pathlib import Path
from typing import List, Optional

from PySide6.QtCore import QObject, Signal

from core.sharepoint_treesize import (
    SPSite, TreeSizeResult,
    run_load_sites, run_treesize,
)
from core.config import CLIENT_ID


class SitesWorker(QObject):
    """Lädt alle SharePoint-Sites des Tenants via Graph API."""
    progress = Signal(int, str)
    log_line = Signal(str)
    finished = Signal(object)   # List[SPSite]
    failed   = Signal(str)

    def __init__(self, tenant_admin_url: str, graph_token: str):
        super().__init__()
        self._url   = tenant_admin_url
        self._token = graph_token

    def run(self) -> None:
        try:
            sites = run_load_sites(
                self._url, CLIENT_ID,
                progress_emit=lambda p, m: self.progress.emit(p, m),
                log_emit=lambda l: self.log_line.emit(l),
                graph_token=self._token,
            )
            self.finished.emit(sites)
        except Exception as e:
            self.failed.emit(str(e))


class TreeSizeWorker(QObject):
    """Analysiert alle Bibliotheken einer SharePoint-Site."""
    progress = Signal(int, str)
    log_line = Signal(str)
    notify   = Signal(str, str)   # title, message – für Popup aus Worker-Thread
    finished = Signal(object)     # TreeSizeResult
    failed   = Signal(str)

    def __init__(
        self,
        site_url: str,
        graph_token: str,
        sp_token: Optional[str] = None,
        auth=None,
        admin_url: str = "",
    ):
        super().__init__()
        self._site_url   = site_url
        self._token      = graph_token
        self._sp_token   = sp_token
        self._auth       = auth
        self._admin_url  = admin_url

    def run(self) -> None:
        try:
            sp_token = self._sp_token
            if not sp_token and self._auth:
                try:
                    self.log_line.emit("[INFO] SP-Token wird geholt – Browser öffnet sich …")
                    def sp_progress(pct, msg):
                        self.log_line.emit(f"[SP-Login] {msg}")
                        if "user_code" in msg.lower() or "code eingeben" in msg.lower():
                            self.notify.emit("SharePoint Login erforderlich", msg)
                    sp_token = self._auth.login_sharepoint(
                        self._admin_url, progress_emit=sp_progress
                    )
                    self.log_line.emit("[INFO] SP-Token erhalten ✅")
                except Exception as e:
                    self.log_line.emit(f"[WARN] SP-Token fehlgeschlagen: {e}")

            result = run_treesize(
                self._site_url, CLIENT_ID,
                progress_emit=lambda p, m: self.progress.emit(p, m),
                log_emit=lambda l: self.log_line.emit(l),
                graph_token=self._token,
                sp_token=sp_token,
            )
            self.finished.emit(result)
        except Exception as e:
            self.failed.emit(str(e))


class DiagnoseWorker(QObject):
    """Führt das PowerShell-Diagnose-Script aus."""
    progress = Signal(int, str)
    log_line = Signal(str)
    finished = Signal(str)
    failed   = Signal(str)

    def __init__(self, site_url: str, graph_token: str):
        super().__init__()
        self._url   = site_url
        self._token = graph_token

    def run(self) -> None:
        script = (
            Path(__file__).resolve().parent.parent.parent
            / "scripts" / "sharepoint_diagnose.ps1"
        )
        pwsh = shutil.which("pwsh") or shutil.which("powershell") or "pwsh"
        cmd  = [pwsh, "-NoProfile", "-ExecutionPolicy", "Bypass",
                "-File", str(script),
                "-SiteUrl", self._url,
                "-AccessToken", self._token]
        try:
            lines = []
            proc  = subprocess.Popen(
                cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                text=True, bufsize=1,
            )
            def _read(s):
                for l in iter(s.readline, ""):
                    if not l:
                        break
                    lines.append(l)
                    self.log_line.emit(l)
            t = threading.Thread(target=_read, args=(proc.stdout,), daemon=True)
            t.start()
            proc.wait()
            t.join(3)
            self.finished.emit("".join(lines))
        except Exception as e:
            self.failed.emit(str(e))
