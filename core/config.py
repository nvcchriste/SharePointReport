# core/config.py – Konfiguration via .env oder Umgebungsvariablen
from __future__ import annotations

import os
from pathlib import Path
from typing import Optional


def _load_dotenv(env_path: Path) -> None:
    """Minimaler .env-Loader ohne externe Abhängigkeit."""
    try:
        if not env_path.exists():
            return
        for raw in env_path.read_text(encoding="utf-8").splitlines():
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            k = k.strip()
            v = v.strip().strip('"').strip("'")
            if k and k not in os.environ:
                os.environ[k] = v
    except Exception:
        pass


def _load_all_envs() -> None:
    candidates = [
        Path(os.getcwd()) / ".env",
        Path(__file__).resolve().parent.parent / ".env",
    ]
    # PyInstaller: neben der EXE
    try:
        if getattr(__import__("sys"), "frozen", False):
            import sys
            candidates.append(Path(sys.executable).resolve().parent / ".env")
    except Exception:
        pass
    for p in candidates:
        _load_dotenv(p)


_load_all_envs()

# Env-Variablen – unterstützt mehrere Präfix-Konventionen
TENANT_ID: str = (
    os.getenv("SPTREESIZE_TENANT_ID")
    or os.getenv("ADMINUSERCHECK_TENANT_ID")
    or os.getenv("AZURE_TENANT_ID")
    or ""
).strip()

CLIENT_ID: str = (
    os.getenv("SPTREESIZE_CLIENT_ID")
    or os.getenv("ADMINUSERCHECK_CLIENT_ID")
    or ""
).strip()

CACHE_PATH: Optional[str] = (
    os.getenv("SPTREESIZE_CACHE_PATH")
    or os.getenv("ADMINUSERCHECK_CACHE_PATH")
    or ""
).strip() or None

APP_NAME = "SP TreeSize"
APP_VERSION = "1.0.0"
