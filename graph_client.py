"""
graph_client.py  —  Talk to OneDrive through Microsoft Graph (app-only auth).
================================================================================
This is the ONLY file that talks to OneDrive and to Microsoft's email. Everything
is scoped to ONE drive (yours), addressed by file PATH under that drive's root.

"App-only" (client credentials) means there is NO signed-in human — the service
authenticates AS ITSELF using the Azure app's client id + secret. For that to be
allowed, the Azure app registration needs these APPLICATION permissions, both
admin-consented:
    Files.ReadWrite.All   -> read the workbooks/templates, write the outputs
    Mail.Send             -> send the notification emails as invprep@

The token is fetched lazily and cached until ~1 min before it expires, then
refreshed automatically. You normally never need to touch this file.
================================================================================
"""
from __future__ import annotations
import time
import logging
import requests
import msal                          # Microsoft's official auth library

import config

log = logging.getLogger("graph")
GRAPH = "https://graph.microsoft.com/v1.0"        # Graph API base URL
_UPLOAD_SIMPLE_MAX = 4 * 1024 * 1024              # <4 MB uploads use a simple PUT


class Graph:
    """A thin Graph wrapper: download / list / upload / delete files, and send mail."""

    def __init__(self):
        # MSAL "confidential client" = an app that holds a secret. This object knows
        # how to get and cache app-only tokens for our tenant.
        self._app = msal.ConfidentialClientApplication(
            client_id=config.GRAPH_CLIENT_ID,
            authority=f"https://login.microsoftonline.com/{config.GRAPH_TENANT_ID}",
            client_credential=config.GRAPH_CLIENT_SECRET,
        )
        self._token = None
        self._exp = 0                             # unix time when the cached token expires

        # Build the base URL for OUR drive, from either the drive id or the UPN.
        if config.GRAPH_DRIVE_ID:
            self._base = f"{GRAPH}/drives/{config.GRAPH_DRIVE_ID}"
        elif config.GRAPH_USER_UPN:
            self._base = f"{GRAPH}/users/{config.GRAPH_USER_UPN}/drive"
        else:
            raise RuntimeError("Set GRAPH_DRIVE_ID or GRAPH_USER_UPN in the environment")

    # ---- auth -------------------------------------------------------------
    def _headers(self, extra=None):
        """Return request headers with a valid Bearer token, refreshing if needed."""
        if time.time() >= self._exp - 60:         # refresh 60s before expiry
            res = self._app.acquire_token_for_client(
                scopes=["https://graph.microsoft.com/.default"])   # .default = the app's granted perms
            if "access_token" not in res:
                # Common cause: wrong client secret (see AADSTS7000215), or consent not granted.
                raise RuntimeError(f"Graph auth failed: {res.get('error_description', res)}")
            self._token = res["access_token"]
            self._exp = time.time() + int(res.get("expires_in", 3600))
        h = {"Authorization": f"Bearer {self._token}"}
        if extra:
            h.update(extra)
        return h

    def _request(self, method, url, **kw):
        """Do an HTTP request with auth, retrying on Graph's throttling/5xx codes."""
        for attempt in range(5):
            r = requests.request(method, url, headers=self._headers(kw.pop("headers", None)), **kw)
            if r.status_code in (429, 503, 504):  # throttled / temporarily unavailable
                wait = int(r.headers.get("Retry-After", 2 ** attempt))   # exponential backoff
                log.warning("Graph %s %s -> %s, retry in %ss", method, url, r.status_code, wait)
                time.sleep(wait)
                continue
            return r
        r.raise_for_status()
        return r

    # ---- reads ------------------------------------------------------------
    def download(self, path: str) -> bytes:
        """Download a file's bytes by its path under the drive root.
        e.g. path = 'Pacific - Financial Documents/.../USA/inventory-USA-ForUPLOAD.xlsx'"""
        r = self._request("GET", f"{self._base}/root:/{path}:/content")
        r.raise_for_status()
        return r.content

    def list_folder(self, folder: str) -> list[dict]:
        """List the FILES in a folder (folders themselves are filtered out).
        Handles Graph paging via @odata.nextLink."""
        items, url = [], f"{self._base}/root:/{folder}:/children?$select=id,name,size,folder&$top=200"
        while url:
            r = self._request("GET", url)
            r.raise_for_status()
            j = r.json()
            items += j.get("value", [])
            url = j.get("@odata.nextLink")        # None when there are no more pages
        return [i for i in items if "folder" not in i]

    # ---- writes -----------------------------------------------------------
    def upload(self, folder: str, name: str, data: bytes) -> None:
        """Upload/overwrite a file. Small files use a one-shot PUT; larger files
        (>=4 MB) use a chunked upload session. Our outputs are all small, but the
        session path is here for safety."""
        if len(data) < _UPLOAD_SIMPLE_MAX:
            r = self._request(
                "PUT", f"{self._base}/root:/{folder}/{name}:/content",
                headers={"Content-Type": "application/octet-stream"}, data=data)
            r.raise_for_status()
            return
        self._upload_session(folder, name, data)

    def _upload_session(self, folder: str, name: str, data: bytes) -> None:
        """Chunked upload for large files (>=4 MB)."""
        r = self._request("POST", f"{self._base}/root:/{folder}/{name}:/createUploadSession",
                          json={"item": {"@microsoft.graph.conflictBehavior": "replace"}})
        r.raise_for_status()
        url = r.json()["uploadUrl"]
        chunk, total = 8 * 1024 * 1024, len(data)         # 8 MB chunks
        for start in range(0, total, chunk):
            end = min(start + chunk, total) - 1
            part = data[start:end + 1]
            rr = requests.put(url, headers={
                "Content-Length": str(len(part)),
                "Content-Range": f"bytes {start}-{end}/{total}"}, data=part)
            if rr.status_code not in (200, 201, 202):
                rr.raise_for_status()

    def delete(self, item_id: str) -> None:
        """Delete an item by id (goes to the OneDrive recycle bin — recoverable).
        404 is treated as success (already gone)."""
        r = self._request("DELETE", f"{self._base}/items/{item_id}")
        if r.status_code not in (204, 404):
            r.raise_for_status()

    def clear_folder(self, folder: str) -> int:
        """Delete every file in a folder. Used to empty forUPLOAD before uploading
        the fresh set (only when CLEAR_OUTPUT is true). Returns how many were removed."""
        n = 0
        for it in self.list_folder(folder):
            self.delete(it["id"])
            n += 1
        return n

    # ---- mail -------------------------------------------------------------
    def send_mail(self, sender: str, to: list[str], cc: list[str], subject: str, text: str) -> None:
        """Send a plain-text email AS `sender` (a real/shared mailbox) via Graph.
        Needs the Mail.Send application permission. Graph returns 202 on success."""
        msg = {
            "message": {
                "subject": subject,
                "body": {"contentType": "Text", "content": text or subject},
                "toRecipients": [{"emailAddress": {"address": a.strip()}} for a in to if a.strip()],
                "ccRecipients": [{"emailAddress": {"address": a.strip()}} for a in (cc or []) if a.strip()],
            },
            "saveToSentItems": True,          # keep a copy in the mailbox's Sent Items
        }
        r = self._request("POST", f"{GRAPH}/users/{sender}/sendMail", json=msg)
        if r.status_code != 202:
            r.raise_for_status()
