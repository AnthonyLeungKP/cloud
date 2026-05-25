"""Microsoft Graph SharePoint upload helper.

Authenticates using a refresh token (saved from a prior interactive device-code login),
then uploads files to a SharePoint document library path.

Uses the well-known Azure CLI public client ID (`04b07795-8ddb-461a-bbee-02f9e1bf7b46`),
so no Azure AD app registration is required — the user just consents on first interactive
login, and the resulting refresh token can be reused for ~90 days (renewed on each use).

Environment variables expected at runtime:
  GRAPH_TENANT_ID      - "common" or your tenant GUID/domain
  GRAPH_CLIENT_ID      - Azure CLI client ID by default (set via setup_auth.py)
  GRAPH_REFRESH_TOKEN  - long-lived refresh token from setup_auth.py
  GRAPH_SITE_ID        - SharePoint site ID (set by setup_auth.py)
  GRAPH_DRIVE_ID       - SharePoint drive (document library) ID
"""
import os
import time
from pathlib import Path
import msal
import requests

AZURE_CLI_CLIENT_ID = "04b07795-8ddb-461a-bbee-02f9e1bf7b46"
SCOPES = ["Files.ReadWrite.All", "Sites.ReadWrite.All"]
GRAPH_BASE = "https://graph.microsoft.com/v1.0"


class GraphClient:
    def __init__(
        self,
        tenant_id: str | None = None,
        client_id: str | None = None,
        refresh_token: str | None = None,
    ):
        self.tenant_id = tenant_id or os.environ.get("GRAPH_TENANT_ID", "common")
        self.client_id = client_id or os.environ.get("GRAPH_CLIENT_ID", AZURE_CLI_CLIENT_ID)
        self.refresh_token = refresh_token or os.environ.get("GRAPH_REFRESH_TOKEN")
        if not self.refresh_token:
            raise RuntimeError("GRAPH_REFRESH_TOKEN env var is required")
        self._app = msal.PublicClientApplication(
            self.client_id,
            authority=f"https://login.microsoftonline.com/{self.tenant_id}",
        )
        self._access_token: str | None = None
        self._access_token_expires_at: float = 0.0
        self._latest_refresh_token: str = self.refresh_token

    def get_access_token(self) -> str:
        """Mint or reuse a Graph access token. Refresh tokens rotate; we keep the latest."""
        # Cache while > 60s left
        if self._access_token and time.time() < self._access_token_expires_at - 60:
            return self._access_token

        # MSAL doesn't natively expose acquire_token_by_refresh_token in v1.x stable API.
        # Use the protected method which is well-known and stable.
        result = self._app.acquire_token_by_refresh_token(self._latest_refresh_token, scopes=SCOPES)
        if "access_token" not in result:
            raise RuntimeError(f"Failed to refresh token: {result.get('error_description') or result}")
        self._access_token = result["access_token"]
        self._access_token_expires_at = time.time() + int(result.get("expires_in", 3600))
        # Refresh token may have rotated
        if "refresh_token" in result:
            self._latest_refresh_token = result["refresh_token"]
        return self._access_token

    def _headers(self, extra: dict | None = None) -> dict:
        h = {"Authorization": f"Bearer {self.get_access_token()}"}
        if extra:
            h.update(extra)
        return h

    def request(self, method: str, url: str, **kwargs):
        if not url.startswith("http"):
            url = f"{GRAPH_BASE}{url}"
        kwargs.setdefault("headers", {}).update(self._headers())
        resp = requests.request(method, url, **kwargs)
        if resp.status_code >= 400:
            raise RuntimeError(f"{method} {url} -> {resp.status_code}: {resp.text[:500]}")
        return resp

    # ---------- discovery helpers (used by setup_auth.py) ----------

    def search_sites(self, query: str) -> list[dict]:
        r = self.request("GET", f"/sites?search={query}")
        return r.json().get("value", [])

    def list_drives(self, site_id: str) -> list[dict]:
        r = self.request("GET", f"/sites/{site_id}/drives")
        return r.json().get("value", [])

    def me(self) -> dict:
        return self.request("GET", "/me").json()

    # ---------- folder + upload ----------

    def ensure_folder(self, site_id: str, drive_id: str, path: str) -> dict:
        """Ensure a folder exists at `path` (within the drive). Creates each segment if missing.
        Path is /-separated, no leading slash, relative to drive root.
        Returns the final folder's metadata.
        """
        parts = [p for p in path.split("/") if p]
        cur_path = ""
        meta = None
        for part in parts:
            parent = cur_path or "root"
            cur_path = f"{cur_path}/{part}" if cur_path else part

            # Try to GET it; if 404, create
            try:
                r = self.request("GET", f"/drives/{drive_id}/root:/{cur_path}")
                meta = r.json()
                continue
            except RuntimeError as e:
                if "404" not in str(e):
                    raise

            # Create. Use parent path syntax.
            if parent == "root":
                create_url = f"/drives/{drive_id}/root/children"
            else:
                create_url = f"/drives/{drive_id}/root:/{parent}:/children"
            r = self.request(
                "POST",
                create_url,
                json={"name": part, "folder": {}, "@microsoft.graph.conflictBehavior": "fail"},
            )
            meta = r.json()
        return meta

    def upload_file(self, site_id: str, drive_id: str, target_path: str, local_path: Path) -> dict:
        """Upload `local_path` to `target_path` (e.g. '2026-05/KDA.zip') in the drive.

        Uses a resumable upload session for safety with files up to a few hundred MB.
        Overwrites if the target already exists (`@microsoft.graph.conflictBehavior=replace`).
        """
        size = local_path.stat().st_size
        # For small files (<4MB), simple PUT is enough
        if size < 4 * 1024 * 1024:
            with local_path.open("rb") as f:
                r = self.request(
                    "PUT",
                    f"/drives/{drive_id}/root:/{target_path}:/content",
                    data=f.read(),
                    headers={"Content-Type": "application/octet-stream"},
                )
            return r.json()

        # Large files: upload session
        session = self.request(
            "POST",
            f"/drives/{drive_id}/root:/{target_path}:/createUploadSession",
            json={
                "item": {
                    "@microsoft.graph.conflictBehavior": "replace",
                    "name": Path(target_path).name,
                }
            },
        ).json()
        upload_url = session["uploadUrl"]
        chunk = 5 * 1024 * 1024  # 5MB
        with local_path.open("rb") as f:
            pos = 0
            while pos < size:
                data = f.read(chunk)
                end = pos + len(data) - 1
                headers = {
                    "Content-Length": str(len(data)),
                    "Content-Range": f"bytes {pos}-{end}/{size}",
                }
                resp = requests.put(upload_url, data=data, headers=headers)
                if resp.status_code not in (200, 201, 202):
                    raise RuntimeError(f"chunk upload failed: {resp.status_code} {resp.text[:300]}")
                pos = end + 1
            return resp.json()
