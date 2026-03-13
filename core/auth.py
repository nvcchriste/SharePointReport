# core/auth.py – MSAL Device-Flow Authentifizierung
from __future__ import annotations

import os
import pathlib
import webbrowser
from typing import Callable, List, Optional

import msal

from core.config import TENANT_ID, CLIENT_ID, CACHE_PATH

# Graph-Scopes für SharePoint Read
GRAPH_SCOPES = [
    "User.Read",
    "Sites.Read.All",
]

# SharePoint REST API – braucht eigene Audience (nicht Graph)
# AllSites.Manage für Versionsgrößen-Abfragen nötig
SP_SCOPES_TEMPLATE = "https://{tenant}.sharepoint.com/AllSites.Manage"


def _default_cache_path() -> str:
    if CACHE_PATH:
        return CACHE_PATH
    if os.name == "nt":
        root = os.getenv("APPDATA") or str(pathlib.Path.home() / "AppData" / "Roaming")
        p = pathlib.Path(root) / "SPTreeSize"
        p.mkdir(parents=True, exist_ok=True)
        return str(p / "token_cache.json")
    return str(pathlib.Path.home() / ".sptreesize_token_cache.json")


class MsalAuth:
    def __init__(self, tenant_id: str, client_id: str):
        if not tenant_id or not client_id:
            raise RuntimeError(
                "TENANT_ID / CLIENT_ID fehlen.\n"
                "Trage diese in der .env-Datei ein:\n"
                "  SPTREESIZE_TENANT_ID=...\n"
                "  SPTREESIZE_CLIENT_ID=..."
            )
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.authority = f"https://login.microsoftonline.com/{tenant_id}"
        self.cache_path = _default_cache_path()
        self.cache = msal.SerializableTokenCache()

        if os.path.exists(self.cache_path):
            try:
                self.cache.deserialize(
                    open(self.cache_path, "r", encoding="utf-8").read()
                )
            except Exception:
                pass

        self.app = msal.PublicClientApplication(
            client_id=self.client_id,
            authority=self.authority,
            token_cache=self.cache,
        )

    def _persist_cache(self) -> None:
        if self.cache.has_state_changed:
            try:
                with open(self.cache_path, "w", encoding="utf-8") as f:
                    f.write(self.cache.serialize())
            except Exception:
                pass

    def get_token(
        self,
        scopes: List[str],
        progress_emit: Optional[Callable[[int, str], None]] = None,
    ) -> str:
        if progress_emit:
            progress_emit(5, "MSAL: Prüfe Token-Cache …")
        accounts = self.app.get_accounts()
        if accounts:
            res = self.app.acquire_token_silent(scopes, account=accounts[0])
            if res and "access_token" in res:
                self._persist_cache()
                if progress_emit:
                    progress_emit(100, "Token aus Cache ✅")
                return res["access_token"]

        if progress_emit:
            progress_emit(15, "MSAL: Starte Device-Flow …")

        flow = self.app.initiate_device_flow(scopes=scopes)
        if "user_code" not in flow:
            raise RuntimeError(f"MSAL Device-Flow Fehler: {flow}")

        try:
            webbrowser.open(flow["verification_uri"], new=2)
        except Exception:
            pass

        if progress_emit:
            progress_emit(30, f"Browser öffnet sich – Code: {flow.get('user_code')}")

        res = self.app.acquire_token_by_device_flow(flow)
        if not res or "access_token" not in res:
            raise RuntimeError(str(res))

        self._persist_cache()
        if progress_emit:
            progress_emit(100, "Login erfolgreich ✅")
        return res["access_token"]

    def get_token_silent(self, scopes: List[str]) -> Optional[str]:
        accounts = self.app.get_accounts()
        if not accounts:
            return None
        try:
            res = self.app.acquire_token_silent(scopes, account=accounts[0])
            if res and "access_token" in res:
                return res["access_token"]
        except Exception:
            pass
        return None

    def logout(self) -> None:
        accounts = self.app.get_accounts()
        for acc in accounts:
            self.app.remove_account(acc)
        try:
            if os.path.exists(self.cache_path):
                os.remove(self.cache_path)
        except Exception:
            pass


class AuthManager:
    """Zentrale Auth-Klasse für Graph + SharePoint REST."""

    def __init__(self):
        self._msal = MsalAuth(TENANT_ID, CLIENT_ID)
        self._sp_scopes: Optional[List[str]] = None

    def _get_sp_scopes(self, admin_url: str) -> List[str]:
        """Leitet SP-Scope aus der Admin-URL ab (Tenant-Name)."""
        if self._sp_scopes:
            return self._sp_scopes
        # https://contoso-admin.sharepoint.com → contoso
        try:
            host = admin_url.split("//")[1].split(".")[0].replace("-admin", "")
            self._sp_scopes = [SP_SCOPES_TEMPLATE.format(tenant=host)]
        except Exception:
            self._sp_scopes = ["https://sharepoint.com/AllSites.Manage"]
        return self._sp_scopes

    def login_graph(self, progress_emit=None) -> str:
        return self._msal.get_token(GRAPH_SCOPES, progress_emit=progress_emit)

    def login_sharepoint(self, admin_url: str, progress_emit=None) -> str:
        scopes = self._get_sp_scopes(admin_url)
        return self._msal.get_token(scopes, progress_emit=progress_emit)

    def get_sp_token_silent(self, admin_url: str) -> Optional[str]:
        scopes = self._get_sp_scopes(admin_url)
        return self._msal.get_token_silent(scopes)

    def logout(self) -> None:
        self._msal.logout()
        self._sp_scopes = None
