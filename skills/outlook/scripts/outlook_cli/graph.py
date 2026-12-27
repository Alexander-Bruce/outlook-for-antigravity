"""Low-level HTTP transport, Microsoft Graph client, pagination, and chunked attachment upload."""

from __future__ import annotations

import base64
import json
import mimetypes
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any

from . import CLOUDS, MAX_INLINE_ATTACHMENT_BYTES, MAX_UPLOAD_SESSION_BYTES, UPLOAD_CHUNK_SIZE
from .config import die, load_store


def _http_raw(
    url: str,
    method: str = "GET",
    headers: dict[str, str] | None = None,
    body_bytes: bytes | None = None,
    timeout: int = 30,
) -> tuple[int, bytes]:
    req = urllib.request.Request(url, data=body_bytes, method=method)
    for k, v in (headers or {}).items():
        req.add_header(k, v)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status, resp.read()
    except urllib.error.HTTPError as e:
        return e.code, e.read()


def _http_json(
    url: str,
    method: str = "GET",
    headers: dict[str, str] | None = None,
    body_bytes: bytes | None = None,
    timeout: int = 30,
) -> tuple[int, Any]:
    status, raw = _http_raw(url, method=method, headers=headers, body_bytes=body_bytes, timeout=timeout)
    if not raw:
        return status, None
    try:
        return status, json.loads(raw.decode("utf-8", errors="replace"))
    except Exception:
        return status, {"raw": raw.decode("utf-8", errors="replace")}


def _endpoints(cfg: dict[str, Any]) -> tuple[str, str]:
    cloud = cfg.get("cloud", "global")
    if cloud not in CLOUDS:
        die(f"Unknown cloud '{cloud}'. Expected one of: {', '.join(CLOUDS)}")
    tenant = cfg.get("tenant", "common")
    auth_base = f"{CLOUDS[cloud]['auth_host']}/{tenant}/oauth2/v2.0"
    graph_base = CLOUDS[cloud]["graph_base"]
    return auth_base, graph_base


def graph_request(
    cfg: dict[str, Any],
    path: str,
    *,
    method: str = "GET",
    params: dict[str, str] | None = None,
    json_body: Any = None,
    extra_headers: dict[str, str] | None = None,
    account: str | None = None,
    raw_bytes: bool = False,
) -> Any:
    from .auth import _refresh_account_token, get_access_token

    _, graph_base = _endpoints(cfg)
    token, acc_key = get_access_token(cfg, account)
    url = path if path.startswith("https://") else f"{graph_base}{path}"
    if params:
        sep = "&" if "?" in url else "?"
        url = f"{url}{sep}{urllib.parse.urlencode(params, quote_via=urllib.parse.quote)}"

    headers = {"Authorization": f"Bearer {token}", "Accept": "*/*" if raw_bytes else "application/json"}
    body_bytes: bytes | None = None
    if json_body is not None:
        headers["Content-Type"] = "application/json; charset=utf-8"
        body_bytes = json.dumps(json_body, ensure_ascii=False).encode("utf-8")
    if extra_headers:
        headers.update(extra_headers)

    if raw_bytes:
        status, data = _http_raw(url, method=method, headers=headers, body_bytes=body_bytes)
    else:
        status, data = _http_json(url, method=method, headers=headers, body_bytes=body_bytes)

    if status == 401 and acc_key != "__env__":
        store = load_store()
        if acc_key in store.get("accounts", {}) and store["accounts"][acc_key].get("refresh_token"):
            acc = _refresh_account_token(cfg, store, acc_key)
            headers["Authorization"] = f"Bearer {acc['access_token']}"
            if raw_bytes:
                status, data = _http_raw(url, method=method, headers=headers, body_bytes=body_bytes)
            else:
                status, data = _http_json(url, method=method, headers=headers, body_bytes=body_bytes)

    if status < 200 or status >= 300:
        if raw_bytes and isinstance(data, bytes):
            try:
                data = json.loads(data.decode("utf-8", errors="replace"))
            except Exception:
                data = data.decode("utf-8", errors="replace")
        if isinstance(data, dict) and isinstance(data.get("error"), dict):
            ec = data["error"].get("code", "")
            em = data["error"].get("message", "")
            hint = ""
            if status == 403:
                hint = "\nHint: Missing permission scope or signed in read-only. Re-run `outlook auth login`."
            die(f"Graph API error (HTTP {status} {ec}): {em}{hint}")
        die(f"Graph API error (HTTP {status}): {data}")
    return data


def graph_paginate(
    cfg: dict[str, Any],
    path: str,
    *,
    params: dict[str, str] | None = None,
    extra_headers: dict[str, str] | None = None,
    max_items: int = 10,
    fetch_all: bool = False,
    account: str | None = None,
) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    next_url: str | None = path
    cur_params = params
    pages = 0
    while next_url:
        pages += 1
        data = graph_request(cfg, next_url, params=cur_params, extra_headers=extra_headers, account=account)
        cur_params = None  # @odata.nextLink already contains query params
        batch = data.get("value", []) if isinstance(data, dict) else []
        items.extend(batch)
        if not fetch_all and len(items) >= max_items:
            return items[:max_items]
        next_url = data.get("@odata.nextLink") if isinstance(data, dict) else None
        if not fetch_all or pages >= 50:
            break
    return items if fetch_all else items[:max_items]


def split_attachments(files: list[str] | None) -> tuple[list[dict[str, Any]], list[Path]]:
    """Split attachment files into inline (<=3 MB) Graph objects and large (>3 MB) upload-session paths."""
    inline: list[dict[str, Any]] = []
    large: list[Path] = []
    for fpath in files or []:
        p = Path(fpath)
        if not p.is_file():
            die(f"Attachment file not found: {fpath}")
        size = p.stat().st_size
        if size > MAX_UPLOAD_SESSION_BYTES:
            die(f"Attachment '{p.name}' exceeds Microsoft Graph's 150 MB limit ({size} bytes).")
        if size > MAX_INLINE_ATTACHMENT_BYTES:
            large.append(p)
        else:
            ctype, _ = mimetypes.guess_type(p.name)
            inline.append(
                {
                    "@odata.type": "#microsoft.graph.fileAttachment",
                    "name": p.name,
                    "contentType": ctype or "application/octet-stream",
                    "contentBytes": base64.b64encode(p.read_bytes()).decode("ascii"),
                }
            )
    return inline, large


def upload_large_attachment(
    cfg: dict[str, Any],
    message_id: str,
    file_path: Path,
    *,
    account: str | None = None,
    chunk_size: int = UPLOAD_CHUNK_SIZE,
) -> dict[str, Any]:
    """Upload a >3 MB attachment to a draft message via Microsoft Graph createUploadSession."""
    total_size = file_path.stat().st_size
    ctype, _ = mimetypes.guess_type(file_path.name)
    mid = urllib.parse.quote(message_id, safe="")
    session = graph_request(
        cfg,
        f"/me/messages/{mid}/attachments/createUploadSession",
        method="POST",
        json_body={
            "AttachmentItem": {
                "attachmentType": "file",
                "name": file_path.name,
                "size": total_size,
                "contentType": ctype or "application/octet-stream",
            }
        },
        account=account,
    )
    upload_url = (session or {}).get("uploadUrl")
    if not upload_url:
        die(f"Graph did not return uploadUrl for large attachment '{file_path.name}'.")

    last_resp: Any = {}
    with file_path.open("rb") as fh:
        offset = 0
        while offset < total_size:
            chunk = fh.read(chunk_size)
            if not chunk:
                break
            end = offset + len(chunk) - 1
            # Pre-authenticated Graph uploadUrl must NOT receive an Authorization header.
            status, data = _http_json(
                upload_url,
                method="PUT",
                headers={
                    "Content-Type": "application/octet-stream",
                    "Content-Length": str(len(chunk)),
                    "Content-Range": f"bytes {offset}-{end}/{total_size}",
                },
                body_bytes=chunk,
                timeout=60,
            )
            if status < 200 or status >= 300:
                die(f"Large attachment upload failed for '{file_path.name}' at bytes {offset}-{end} (HTTP {status}): {data}")
            last_resp = data
            offset = end + 1
    return last_resp if isinstance(last_resp, dict) else {"name": file_path.name, "size": total_size}
