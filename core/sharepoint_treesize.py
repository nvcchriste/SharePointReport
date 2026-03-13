# core/sharepoint_treesize.py
from __future__ import annotations

import json
import re
import shutil
import subprocess
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional


# ── Dataclasses ───────────────────────────────────────────────────────────────

@dataclass
class SPFolder:
    folder_path: str
    folder_name: str
    parent_folder_path: str
    library_name: str
    level: int
    direct_file_count: int
    total_file_count: int
    direct_size_bytes: int
    total_size_bytes: int
    direct_size_with_ver_bytes: int
    total_size_with_ver_bytes: int
    direct_size_readable: str
    total_size_readable: str
    total_size_with_ver_readable: str
    direct_size_mb: float
    total_size_mb: float
    direct_size_gb: float
    total_size_gb: float
    total_size_with_ver_gb: float
    children: List["SPFolder"] = field(default_factory=list)

    @staticmethod
    def from_dict(d: Dict[str, Any]) -> "SPFolder":
        return SPFolder(
            folder_path                  = str(d.get("FolderPath", "")),
            folder_name                  = str(d.get("FolderName", "")),
            parent_folder_path           = str(d.get("ParentFolderPath", "") or ""),
            library_name                 = str(d.get("LibraryName", "") or ""),
            level                        = int(d.get("Level", 0)),
            direct_file_count            = int(d.get("DirectFileCount", 0)),
            total_file_count             = int(d.get("TotalFileCount", 0)),
            direct_size_bytes            = int(d.get("DirectSizeBytes", 0)),
            total_size_bytes             = int(d.get("TotalSizeBytes", 0)),
            direct_size_with_ver_bytes   = int(d.get("DirectSizeWithVerBytes", 0)),
            total_size_with_ver_bytes    = int(d.get("TotalSizeWithVerBytes", 0)),
            direct_size_readable         = str(d.get("DirectSizeReadable", "")),
            total_size_readable          = str(d.get("TotalSizeReadable", "")),
            total_size_with_ver_readable = str(d.get("TotalSizeWithVerReadable", "")),
            direct_size_mb               = float(d.get("DirectSizeMB", 0)),
            total_size_mb                = float(d.get("TotalSizeMB", 0)),
            direct_size_gb               = float(d.get("DirectSizeGB", 0)),
            total_size_gb                = float(d.get("TotalSizeGB", 0)),
            total_size_with_ver_gb       = float(d.get("TotalSizeWithVerGB", 0)),
        )


@dataclass
class SPFile:
    file_name: str
    file_path: str
    parent_folder: str
    library_name: str
    size_bytes: int
    size_mb: float
    size_gb: float
    size_readable: str
    last_modified: str = ""
    created: str = ""

    @staticmethod
    def from_dict(d: Dict[str, Any]) -> "SPFile":
        return SPFile(
            file_name     = str(d.get("FileName", "")),
            file_path     = str(d.get("FilePath", "")),
            parent_folder = str(d.get("ParentFolder", "")),
            library_name  = str(d.get("LibraryName", "") or ""),
            size_bytes    = int(d.get("SizeBytes", 0)),
            size_mb       = float(d.get("SizeMB", 0)),
            size_gb       = float(d.get("SizeGB", 0)),
            size_readable = str(d.get("SizeReadable", "")),
            last_modified = str(d.get("LastModifiedDateTime", "") or ""),
            created       = str(d.get("CreatedDateTime", "") or ""),
        )


@dataclass
class SPSite:
    title: str
    url: str
    storage_used_gb: float
    storage_quota_gb: float
    template: str
    last_modified: str

    @staticmethod
    def from_dict(d: Dict[str, Any]) -> "SPSite":
        return SPSite(
            title            = str(d.get("Title", "")),
            url              = str(d.get("Url", "")),
            storage_used_gb  = float(d.get("StorageUsedGB", 0)),
            storage_quota_gb = float(d.get("StorageQuotaGB", 0)),
            template         = str(d.get("Template", "")),
            last_modified    = str(d.get("LastModified", "")),
        )


@dataclass
class TreeSizeResult:
    folders:   List[SPFolder]
    top_files: List[SPFile]       # top N fuer UI
    all_files: List[SPFile]       # alle Dateien fuer Export
    site_url:  str


# ── Helpers ───────────────────────────────────────────────────────────────────

def _find_powershell() -> str:
    for exe in ("pwsh", "powershell", "powershell.exe"):
        p = shutil.which(exe)
        if p:
            return p
    return "powershell.exe"


def _extract_json_block(text: str, begin_marker: str, end_marker: str) -> Optional[str]:
    pattern = re.compile(
        re.escape(begin_marker) + r"\s*(.*?)\s*" + re.escape(end_marker),
        re.DOTALL,
    )
    m = pattern.search(text)
    return m.group(1).strip() if m else None


def _parse_single_or_list(raw_json: str) -> List[Dict]:
    """PS ConvertTo-Json returns single object (not array) when only 1 item."""
    if not raw_json:
        return []
    data = json.loads(raw_json)
    if isinstance(data, dict):
        return [data]
    return data if isinstance(data, list) else []


def build_tree(folders: List[SPFolder]) -> List[SPFolder]:
    """
    Builds parent-child relationships. Returns root nodes only.
    Children sorted by total_size_bytes desc.
    """
    by_path: Dict[str, SPFolder] = {f.folder_path: f for f in folders}

    for folder in folders:
        folder.children = []

    roots: List[SPFolder] = []
    for folder in sorted(folders, key=lambda f: f.level):
        parent_path = folder.parent_folder_path
        if parent_path and parent_path in by_path and parent_path != folder.folder_path:
            by_path[parent_path].children.append(folder)
            by_path[parent_path].children.sort(key=lambda c: c.total_size_bytes, reverse=True)
        elif folder.level == 0:
            roots.append(folder)

    return roots


# ── PS Runner helper ──────────────────────────────────────────────────────────

def _run_ps_streamed(
    cmd: List[str],
    progress_emit: Callable[[int, str], None],
    progress_msg: str,
    log_emit: Optional[Callable[[str], None]],
    timeout_sec: int,
    idle_timeout_sec: int,
) -> str:
    if log_emit:
        log_emit(f"$ {' '.join(cmd)}\n")

    stdout_lines: List[str] = []
    last_output_ts = time.time()
    start_ts = time.time()

    proc = subprocess.Popen(
        cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        text=True, bufsize=1,
    )

    def _read(stream):
        nonlocal last_output_ts
        for line in iter(stream.readline, ""):
            if not line:
                break
            last_output_ts = time.time()
            stdout_lines.append(line)
            if log_emit:
                log_emit(line)

    t = threading.Thread(target=_read, args=(proc.stdout,), daemon=True)
    t.start()

    while True:
        rc = proc.poll()
        now = time.time()
        if rc is not None:
            break
        if timeout_sec and (now - start_ts) > timeout_sec:
            if log_emit:
                log_emit("[WATCHDOG] Timeout – Prozess beendet.\n")
            proc.kill()
            break
        if idle_timeout_sec and (now - last_output_ts) > idle_timeout_sec:
            if log_emit:
                log_emit("[WATCHDOG] Keine Ausgabe – Prozess beendet.\n")
            proc.kill()
            break
        elapsed = int(now - start_ts)
        progress_emit(10, f"{progress_msg} ({elapsed}s)")
        time.sleep(0.8)

    t.join(timeout=3)
    return "".join(stdout_lines)


# ── PS Runner: Sites laden ────────────────────────────────────────────────────

def run_load_sites(
    tenant_admin_url: str,
    client_id: str,
    progress_emit: Callable[[int, str], None],
    log_emit: Optional[Callable[[str], None]] = None,
    timeout_sec: int = 600,
    idle_timeout_sec: int = 120,
    graph_token: Optional[str] = None,
) -> List[SPSite]:
    script_path = Path(__file__).resolve().parent.parent / "scripts" / "sharepoint_sites.ps1"
    if not script_path.exists():
        raise FileNotFoundError(f"Script nicht gefunden: {script_path}")

    # Token: entweder direkt übergeben oder frisch via MSAL holen
    if not graph_token:
        progress_emit(3, "MSAL: Graph-Token für SharePoint holen …")
        from core.auth import MsalAuth
        from core.config import TENANT_ID, CLIENT_ID as APP_CLIENT_ID
        msal_auth = MsalAuth(TENANT_ID, APP_CLIENT_ID)
        graph_token = msal_auth.get_access_token(
            ["https://graph.microsoft.com/Sites.Read.All"],
            progress_emit=progress_emit,
        )

    pwsh = _find_powershell()
    cmd = [
        pwsh, "-NoProfile", "-ExecutionPolicy", "Bypass",
        "-File", str(script_path),
        "-AccessToken", graph_token,
        "-TenantAdminUrl", tenant_admin_url,
    ]

    progress_emit(10, "Sites werden geladen …")
    stdout = _run_ps_streamed(cmd, progress_emit, "Sites laden", log_emit, timeout_sec, idle_timeout_sec)

    raw_json = _extract_json_block(stdout, "[JSON_SITES_BEGIN]", "[JSON_SITES_END]")
    if not raw_json:
        raise RuntimeError(
            "Keine Site-Daten empfangen. Prüfe PowerShell-Log.\n"
            f"Rückgabe (Ende): {stdout[-600:]}"
        )

    data  = _parse_single_or_list(raw_json)
    sites = [SPSite.from_dict(d) for d in data]
    sites.sort(key=lambda s: s.storage_used_gb, reverse=True)

    progress_emit(100, f"{len(sites)} SharePoint-Sites geladen.")
    return sites


# ── PS Runner: TreeSize (alle Bibliotheken) ───────────────────────────────────

def run_treesize(
    site_url: str,
    client_id: str,
    progress_emit: Callable[[int, str], None],
    log_emit: Optional[Callable[[str], None]] = None,
    page_size: int = 200,
    top_files_view: int = 200,
    timeout_sec: int = 3600,
    idle_timeout_sec: int = 300,
    graph_token: Optional[str] = None,
    sp_token: Optional[str] = None,
) -> TreeSizeResult:
    script_path = Path(__file__).resolve().parent.parent / "scripts" / "sharepoint_treesize.ps1"
    if not script_path.exists():
        raise FileNotFoundError(f"Script nicht gefunden: {script_path}")

    # Token: entweder direkt übergeben oder frisch via MSAL holen
    if not graph_token:
        progress_emit(3, "MSAL: Graph-Token für SharePoint holen …")
        from core.auth import MsalAuth
        from core.config import TENANT_ID, CLIENT_ID as APP_CLIENT_ID
        msal_auth = MsalAuth(TENANT_ID, APP_CLIENT_ID)
        graph_token = msal_auth.get_access_token(
            ["https://graph.microsoft.com/Sites.Read.All"],
            progress_emit=progress_emit,
        )

    pwsh = _find_powershell()
    cmd = [
        pwsh, "-NoProfile", "-ExecutionPolicy", "Bypass",
        "-File", str(script_path),
        "-SiteUrl", site_url,
        "-AccessToken", graph_token,
        "-PageSize", str(page_size),
        "-TopFilesView", str(top_files_view),
    ]
    if sp_token:
        cmd += ["-SpAccessToken", sp_token]

    progress_emit(5, "PowerShell: Alle Bibliotheken werden analysiert …")
    stdout = _run_ps_streamed(cmd, progress_emit, "Analysiere", log_emit, timeout_sec, idle_timeout_sec)

    raw_folders   = _extract_json_block(stdout, "[JSON_FOLDERS_BEGIN]",   "[JSON_FOLDERS_END]")
    raw_top_files = _extract_json_block(stdout, "[JSON_FILES_BEGIN]",     "[JSON_FILES_END]")
    raw_all_files = _extract_json_block(stdout, "[JSON_ALL_FILES_BEGIN]", "[JSON_ALL_FILES_END]")

    if not raw_folders:
        raise RuntimeError(
            "Keine Ordner-Daten empfangen. Prüfe PowerShell-Log.\n"
            f"Letzte Ausgabe: {stdout[-800:]}"
        )

    folders   = [SPFolder.from_dict(d) for d in _parse_single_or_list(raw_folders)]
    top_files = [SPFile.from_dict(d)   for d in (_parse_single_or_list(raw_top_files) if raw_top_files else [])]
    all_files = [SPFile.from_dict(d)   for d in (_parse_single_or_list(raw_all_files) if raw_all_files else top_files)]

    progress_emit(100, f"Fertig – {len(folders)} Ordner, {len(all_files)} Dateien.")
    return TreeSizeResult(
        folders   = folders,
        top_files = top_files,
        all_files = all_files,
        site_url  = site_url,
    )