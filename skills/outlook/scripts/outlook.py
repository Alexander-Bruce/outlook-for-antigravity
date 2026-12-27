#!/usr/bin/env python3
"""Standalone Microsoft Graph CLI for Outlook (Zero MCP, Zero External Dependencies).

Direct REST implementation of Outlook Mail, Calendar, and Contacts workflows
inspired by modern Microsoft 365 Graph tooling:
- Clean plain-text mail reader (`readonly read`) with char budgets
- Compact TOON (`--toon`) and JSON (`--json`) output formats
- Multi-account & multi-cloud (`global`, `china`, `gcc-high`) support
- Windows DPAPI-encrypted OAuth2 token store with automatic refresh
- Device Code & Browser PKCE public-client authentication (bring your own Client ID)
- Strict `readonly` vs `mutate` separation and `AGY_UNATTENDED` send protection
"""

from __future__ import annotations

import argparse
import base64
import ctypes
import ctypes.wintypes as wintypes
import datetime as dt
import hashlib
import html
import json
import mimetypes
import os
import re
import secrets
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
from html.parser import HTMLParser
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from typing import Any

VERSION = "2.2.0"
MAX_INLINE_ATTACHMENT_BYTES = 3 * 1024 * 1024  # 3 MB Microsoft Graph inline limit

_UUID_RE = re.compile(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")

CLOUDS: dict[str, dict[str, str]] = {
    "global": {
        "auth_host": "https://login.microsoftonline.com",
        "graph_base": "https://graph.microsoft.com/v1.0",
    },
    "china": {
        "auth_host": "https://login.chinacloudapi.cn",
        "graph_base": "https://microsoftgraph.chinacloudapi.cn/v1.0",
    },
    "gcc-high": {
        "auth_host": "https://login.microsoftonline.us",
        "graph_base": "https://graph.microsoft.us/v1.0",
    },
}

DEFAULT_SCOPES_FULL = [
    "offline_access",
    "User.Read",
    "Mail.ReadWrite",
    "Mail.Send",
    "Calendars.ReadWrite",
    "Contacts.ReadWrite",
    "MailboxSettings.Read",
]

DEFAULT_SCOPES_READONLY = [
    "offline_access",
    "User.Read",
    "Mail.Read",
    "Calendars.Read",
    "Contacts.Read",
    "MailboxSettings.Read",
]

WELL_KNOWN_FOLDERS = {
    "inbox": "inbox",
    "sent": "sentitems",
    "sentitems": "sentitems",
    "drafts": "drafts",
    "deleted": "deleteditems",
    "deleteditems": "deleteditems",
    "trash": "deleteditems",
    "junk": "junkemail",
    "junkemail": "junkemail",
    "spam": "junkemail",
    "archive": "archive",
    "outbox": "outbox",
}


def ensure_utf8_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def die(msg: str, code: int = 1) -> None:
    print(f"error: {msg}", file=sys.stderr)
    sys.exit(code)


def data_dir() -> Path:
    app_data = os.environ.get("ANTIGRAVITY_APP_DATA_DIR")
    base = Path(app_data) if app_data else (Path.home() / ".gemini" / "antigravity")
    d = base / "plugin_data" / "outlook"
    d.mkdir(parents=True, exist_ok=True)
    return d


def config_path() -> Path:
    return data_dir() / "config.json"


def store_path() -> Path:
    return data_dir() / ("accounts.dpapi" if os.name == "nt" else "accounts.json")


def plugin_root() -> Path:
    # This script lives at <plugin_root>/skills/outlook/scripts/outlook.py
    return Path(__file__).resolve().parents[3]


def auth_manifest_path() -> Path:
    return plugin_root() / "auth.json"


def _show_windows_popup(title: str, message: str) -> None:
    if os.name != "nt":
        return
    try:
        env = dict(os.environ)
        env["OUTLOOK_POPUP_TITLE"] = title
        env["OUTLOOK_POPUP_MSG"] = message
        flags = getattr(subprocess, "DETACHED_PROCESS", 0x00000008) | getattr(
            subprocess, "CREATE_NO_WINDOW", 0x08000000
        )
        subprocess.Popen(
            [
                sys.executable,
                "-c",
                "import ctypes, os; ctypes.windll.user32.MessageBoxW(0, os.environ['OUTLOOK_POPUP_MSG'], os.environ['OUTLOOK_POPUP_TITLE'], 0x00000030 | 0x00040000)",
            ],
            env=env,
            creationflags=flags,
            close_fds=True,
        )
    except Exception:
        pass


def _probe_gui_oauth_compatibility(cfg: dict[str, Any]) -> tuple[bool, str]:
    cid = (cfg.get("client_id") or "").strip()
    if not cid:
        return False, "Client ID is required before enabling native GUI OAuth."
    if not _UUID_RE.match(cid):
        return False, f"Invalid Client ID GUID: {cid}"

    cloud = cfg.get("cloud", "global")
    if cloud not in CLOUDS:
        return False, f"Unsupported cloud: {cloud}"

    auth_host = CLOUDS[cloud]["auth_host"]
    tenant = (cfg.get("tenant") or "common").strip()
    if not auth_host.startswith("https://") or not tenant:
        return False, f"Invalid OAuth authority: {auth_host}/{tenant}"

    # On global cloud, `common` defers personal-account redirect checks until `consumers`.
    probe_tenant = "consumers" if (cloud == "global" and tenant in ("common", "consumers")) else tenant
    probe_auth_url = f"{auth_host}/{probe_tenant}/oauth2/v2.0/authorize"
    test_redirect = "http://127.0.0.1:54321/callback"
    qs = urllib.parse.urlencode(
        {
            "client_id": cid,
            "response_type": "code",
            "redirect_uri": test_redirect,
            "scope": "User.Read",
        }
    )
    try:
        status, raw = _http_raw(f"{probe_auth_url}?{qs}", method="GET", timeout=10)
        body = raw.decode("utf-8", errors="replace")
    except Exception as e:
        return False, f"Could not reach {probe_auth_url}: {e}"

    if status >= 400:
        return False, f"OAuth endpoint returned HTTP {status}."

    m = re.search(r"(AADSTS\d+[^\"\\<]{0,120}|invalid_request|unauthorized_client)", body)
    if m:
        return (
            False,
            f"Client ID {cid} rejected the 127.0.0.1 loopback callback at {probe_auth_url} with {m.group(1)}.",
        )

    return True, f"Client ID {cid} supports 127.0.0.1 loopback at {auth_host}/{tenant}."


def _build_auth_manifest(cfg: dict[str, Any]) -> dict[str, Any]:
    auth_base, graph_base = _endpoints(cfg)
    graph_host = urllib.parse.urlparse(graph_base).netloc or "graph.microsoft.com"
    scopes = DEFAULT_SCOPES_READONLY if cfg.get("readonly") else DEFAULT_SCOPES_FULL
    return {
        "providers": {
            "microsoft": {
                "type": "oauth2",
                "domains": [graph_host],
                "clis": ["outlook"],
                "oauth2": {
                    "authorizeUrl": f"{auth_base}/authorize",
                    "tokenUrl": f"{auth_base}/token",
                    "clientId": cfg["client_id"],
                    "scopes": list(scopes),
                },
                "delivery": "env",
                "env": {
                    "OUTLOOK_ACCESS_TOKEN": "{access_token}",
                },
                "identity": {
                    "url": f"{graph_base}/me",
                    "jsonPath": "userPrincipalName",
                },
            }
        }
    }


def _sync_gui_oauth(cfg: dict[str, Any], *, enable: bool, show_popup: bool = True, quiet: bool = False) -> tuple[bool, str]:
    manifest = auth_manifest_path()
    if not enable:
        if manifest.exists():
            manifest.unlink()
        cfg["gui_oauth"] = False
        cfg["auth_mode"] = "single_user_fallback"
        save_config(cfg)
        msg = "Single-user local fallback mode is active."
        if not quiet:
            print("Auth mode: Single-user local fallback.")
        return False, msg

    ok, reason = _probe_gui_oauth_compatibility(cfg)
    if ok:
        manifest.write_text(json.dumps(_build_auth_manifest(cfg), ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        cfg["gui_oauth"] = True
        cfg["auth_mode"] = "gui_oauth"
        save_config(cfg)
        if not quiet:
            print(f"GUI multi-account OAuth enabled: {manifest}")
            print(f"  Detail: {reason}")
        return True, reason

    if manifest.exists():
        manifest.unlink()
    cfg["gui_oauth"] = False
    cfg["auth_mode"] = "single_user_fallback"
    save_config(cfg)
    if not quiet:
        print(f"Loopback check failed: {reason}")
        print("Auto-fallback: Switched to single-user local mode.")
    if show_popup:
        popup_msg = (
            "This Client ID does not support the 127.0.0.1 loopback callback required for GUI multi-account sign-in.\n\n"
            f"Reason: {reason}\n\n"
            "Switched automatically to single-user local mode with device code sign-in.\n"
            "Replace the Client ID later to enable native GUI multi-account sign-in."
        )
        _show_windows_popup("Outlook Plugin: Switched to Single-User Mode", popup_msg)
    return False, reason


# --- Windows DPAPI encryption (tokens encrypted to current Windows user) ---


class _DATA_BLOB(ctypes.Structure):
    _fields_ = [
        ("cbData", wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_char)),
    ]


def _dpapi_protect(plaintext: bytes) -> bytes:
    if os.name != "nt":
        return plaintext
    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    crypt32.CryptProtectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        wintypes.LPCWSTR,
        ctypes.POINTER(_DATA_BLOB),
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptProtectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p

    buf = ctypes.create_string_buffer(plaintext, len(plaintext))
    in_blob = _DATA_BLOB(len(plaintext), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out_blob = _DATA_BLOB()
    ok = crypt32.CryptProtectData(
        ctypes.byref(in_blob), "AntigravityOutlookAccounts", None, None, None, 0x1, ctypes.byref(out_blob)
    )
    if not ok:
        raise OSError("Windows DPAPI CryptProtectData failed")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(out_blob.pbData)


def _dpapi_unprotect(ciphertext: bytes) -> bytes:
    if os.name != "nt":
        return ciphertext
    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    crypt32.CryptUnprotectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        ctypes.POINTER(wintypes.LPWSTR),
        ctypes.POINTER(_DATA_BLOB),
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptUnprotectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p

    buf = ctypes.create_string_buffer(ciphertext, len(ciphertext))
    in_blob = _DATA_BLOB(len(ciphertext), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out_blob = _DATA_BLOB()
    ok = crypt32.CryptUnprotectData(
        ctypes.byref(in_blob), None, None, None, None, 0x1, ctypes.byref(out_blob)
    )
    if not ok:
        raise OSError("Windows DPAPI CryptUnprotectData failed (re-run `outlook auth login`)")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(out_blob.pbData)


# --- Config & Multi-Account Store ---


_WINDOWS_TZ_MAP: dict[str, str] = {
    "China Standard Time": "Asia/Shanghai",
    "Taipei Standard Time": "Asia/Taipei",
    "Singapore Standard Time": "Asia/Singapore",
    "Tokyo Standard Time": "Asia/Tokyo",
    "Korea Standard Time": "Asia/Seoul",
    "India Standard Time": "Asia/Kolkata",
    "GMT Standard Time": "Europe/London",
    "W. Europe Standard Time": "Europe/Berlin",
    "Romance Standard Time": "Europe/Paris",
    "Central European Standard Time": "Europe/Warsaw",
    "Eastern Standard Time": "America/New_York",
    "Central Standard Time": "America/Chicago",
    "Mountain Standard Time": "America/Denver",
    "Pacific Standard Time": "America/Los_Angeles",
    "AUS Eastern Standard Time": "Australia/Sydney",
    "UTC": "UTC",
}


def detect_system_timezone() -> str:
    env_tz = (os.environ.get("TZ") or "").strip()
    if env_tz and "/" in env_tz:
        return env_tz
    if os.name == "nt":
        try:
            import winreg  # type: ignore[import-not-found]

            with winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE,
                r"SYSTEM\CurrentControlSet\Control\TimeZoneInformation",
            ) as k:
                win_tz = str(winreg.QueryValueEx(k, "TimeZoneKeyName")[0] or "").strip()
                if win_tz:
                    return _WINDOWS_TZ_MAP.get(win_tz, win_tz)
        except Exception:
            pass
    else:
        try:
            real = os.path.realpath("/etc/localtime")
            if "zoneinfo/" in real:
                cand = real.split("zoneinfo/", 1)[1].strip("/")
                if cand:
                    return cand
        except Exception:
            pass
        try:
            etc_tz = Path("/etc/timezone")
            if etc_tz.is_file():
                cand = etc_tz.read_text(encoding="utf-8").strip()
                if cand:
                    return cand
        except Exception:
            pass
    return "UTC"


def effective_timezone(cfg: dict[str, Any], explicit: str | None = None) -> str:
    if explicit and explicit.strip():
        return explicit.strip()
    configured = (cfg.get("timezone") or "").strip()
    if not configured or configured.lower() == "auto":
        return detect_system_timezone()
    return configured


def load_config() -> dict[str, Any]:
    p = config_path()
    cfg: dict[str, Any] = {}
    if p.exists():
        cfg = json.loads(p.read_text(encoding="utf-8"))
    cfg.setdefault("client_id", "")
    cfg.setdefault("tenant", "consumers")
    cfg.setdefault("cloud", "global")
    cfg.setdefault("readonly", False)
    cfg.setdefault("timezone", "auto")
    cfg.setdefault("auth_mode", "single_user_fallback")
    if os.environ.get("OUTLOOK_CLI_CLIENT_ID"):
        cfg["client_id"] = os.environ["OUTLOOK_CLI_CLIENT_ID"].strip()
    if os.environ.get("OUTLOOK_CLI_TENANT_ID"):
        cfg["tenant"] = os.environ["OUTLOOK_CLI_TENANT_ID"].strip()
    return cfg


def save_config(cfg: dict[str, Any]) -> None:
    config_path().write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def load_store() -> dict[str, Any]:
    p = store_path()
    if not p.exists():
        return {"active": "", "accounts": {}}
    plaintext = _dpapi_unprotect(p.read_bytes())
    data = json.loads(plaintext.decode("utf-8"))
    data.setdefault("active", "")
    data.setdefault("accounts", {})
    return data


def save_store(store: dict[str, Any]) -> None:
    p = store_path()
    payload = json.dumps(store, ensure_ascii=False).encode("utf-8")
    p.write_bytes(_dpapi_protect(payload))
    if os.name != "nt":
        os.chmod(p, 0o600)


def _selected_account_key(store: dict[str, Any], explicit: str | None = None) -> str:
    env_acc = os.environ.get("OUTLOOK_ACCOUNT") or os.environ.get("AGY_ACCOUNT")
    target = (explicit or env_acc or store.get("active") or "").strip().lower()
    accounts: dict[str, Any] = store.get("accounts") or {}
    if not accounts:
        die("Not signed in to Outlook. Run `outlook auth login` first.")
    if target and target in accounts:
        return target
    if target:
        for k in accounts:
            if k.lower() == target:
                return k
        die(f"Account '{target}' not found. Signed-in accounts: {', '.join(accounts.keys())}")
    return next(iter(accounts.keys()))


# --- Clean HTML stripping, Markdown -> HTML, and TOON formatter ---


class _HTMLTextExtractor(HTMLParser):
    BLOCK_TAGS = {"p", "div", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6", "blockquote", "hr", "table"}
    SKIP_TAGS = {"script", "style", "head", "title", "noscript"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self._parts: list[str] = []
        self._skip_depth = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        if t in self.SKIP_TAGS:
            self._skip_depth += 1
        elif self._skip_depth == 0 and t in self.BLOCK_TAGS:
            self._parts.append("\n")

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in self.SKIP_TAGS and self._skip_depth > 0:
            self._skip_depth -= 1
        elif self._skip_depth == 0 and t in self.BLOCK_TAGS:
            self._parts.append("\n")

    def handle_data(self, data: str) -> None:
        if self._skip_depth == 0:
            self._parts.append(data)

    def get_text(self) -> str:
        text = "".join(self._parts)
        text = text.replace("\u00a0", " ")
        text = re.sub(r"[ \t\r\f\v]+", " ", text)
        text = re.sub(r" *\n *", "\n", text)
        text = re.sub(r"\n{3,}", "\n\n", text)
        return text.strip()


def html_to_text(content: str) -> str:
    parser = _HTMLTextExtractor()
    parser.feed(content or "")
    parser.close()
    return parser.get_text()


def markdown_to_html(md: str) -> str:
    lines = md.replace("\r\n", "\n").split("\n")
    out: list[str] = []
    in_ul = False
    in_code = False

    def inline_fmt(s: str) -> str:
        s = html.escape(s)
        s = re.sub(r"`([^`]+)`", r"<code>\1</code>", s)
        s = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", s)
        s = re.sub(r"\*([^*]+)\*", r"<em>\1</em>", s)
        s = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r'<a href="\2">\1</a>', s)
        return s

    for line in lines:
        if line.strip().startswith("```"):
            if in_ul:
                out.append("</ul>")
                in_ul = False
            out.append("<pre><code>" if not in_code else "</code></pre>")
            in_code = not in_code
            continue
        if in_code:
            out.append(html.escape(line))
            continue
        m_head = re.match(r"^(#{1,4})\s+(.*)$", line)
        if m_head:
            if in_ul:
                out.append("</ul>")
                in_ul = False
            lvl = len(m_head.group(1))
            out.append(f"<h{lvl}>{inline_fmt(m_head.group(2))}</h{lvl}>")
            continue
        m_li = re.match(r"^\s*[-*]\s+(.*)$", line)
        if m_li:
            if not in_ul:
                out.append("<ul>")
                in_ul = True
            out.append(f"<li>{inline_fmt(m_li.group(1))}</li>")
            continue
        if in_ul and not line.strip():
            out.append("</ul>")
            in_ul = False
            continue
        out.append("<br>" if not line.strip() else f"<p>{inline_fmt(line)}</p>")

    if in_ul:
        out.append("</ul>")
    if in_code:
        out.append("</code></pre>")
    return "\n".join(out)


def to_toon(name: str, rows: list[dict[str, Any]], fields: list[str]) -> str:
    """Compact Token-Oriented Object Notation for uniform arrays (saves 30-60% LLM tokens)."""
    def esc(val: Any) -> str:
        if val is None:
            return ""
        if isinstance(val, bool):
            return "true" if val else "false"
        s = str(val).replace("\r", " ").replace("\n", " ").strip()
        if "," in s or '"' in s or ":" in s:
            return '"' + s.replace('"', '\\"') + '"'
        return s

    header = f"{name}[{len(rows)}]{{{','.join(fields)}}}:"
    body = ["  " + ",".join(esc(r.get(f)) for f in fields) for r in rows]
    return "\n".join([header] + body)


# --- HTTP, OAuth2 & Microsoft Graph client ---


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


def _require_config() -> dict[str, Any]:
    cfg = load_config()
    if (os.environ.get("OUTLOOK_ACCESS_TOKEN") or "").strip():
        return cfg
    if not cfg.get("client_id"):
        die(
            "Client ID is required before using Outlook.\n"
            "Configure one with:\n"
            "  outlook auth setup --client-id <YOUR_CLIENT_ID> --tenant consumers"
        )
    return cfg


def _format_oauth_error(err: Any, cfg: dict[str, Any]) -> str:
    if not isinstance(err, dict):
        return str(err)
    code = err.get("error", "")
    desc = str(err.get("error_description") or err.get("message") or json.dumps(err, ensure_ascii=False))
    hints: list[str] = []
    if "AADSTS7000218" in desc:
        hints.append(
            "Hint: In Entra -> App registrations -> your app -> Authentication -> set 'Allow public client flows' to Yes."
        )
    if "AADSTS9002331" in desc or "AADSTS50194" in desc or "personal" in desc.lower():
        hints.append(
            f"Hint: If your app is personal-only, run: outlook auth setup --client-id {cfg.get('client_id','<ID>')} --tenant consumers"
        )
    if "AADSTS50020" in desc:
        hints.append("Hint: Try switching tenant to `consumers` (personal) or `common` (personal + work).")
    if "AADSTS700016" in desc:
        hints.append("Hint: Double-check your Application (client) ID and tenant setting.")
    msg = f"{code}: {desc}" if code else desc
    return msg + ("\n" + "\n".join(hints) if hints else "")


def _refresh_account_token(cfg: dict[str, Any], store: dict[str, Any], acc_key: str) -> dict[str, Any]:
    acc = store["accounts"][acc_key]
    refresh_token = acc.get("refresh_token")
    if not refresh_token:
        die(f"No refresh token stored for {acc_key}. Run `outlook auth login` again.")
    auth_base, _ = _endpoints(cfg)
    form = urllib.parse.urlencode(
        {
            "client_id": cfg["client_id"],
            "grant_type": "refresh_token",
            "refresh_token": refresh_token,
            "scope": acc.get("scope") or " ".join(DEFAULT_SCOPES_FULL),
        }
    ).encode("utf-8")
    status, data = _http_json(
        f"{auth_base}/token",
        method="POST",
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        body_bytes=form,
    )
    if status != 200 or not isinstance(data, dict) or "access_token" not in data:
        die(f"Token refresh failed (HTTP {status}): {_format_oauth_error(data, cfg)}\nRun `outlook auth login`.")
    acc["access_token"] = data["access_token"]
    if data.get("refresh_token"):
        acc["refresh_token"] = data["refresh_token"]
    if data.get("scope"):
        acc["scope"] = data["scope"]
    acc["expires_at"] = int(time.time()) + int(data.get("expires_in", 3600))
    save_store(store)
    return acc


def get_access_token(cfg: dict[str, Any], account: str | None = None) -> tuple[str, str]:
    env_token = (os.environ.get("OUTLOOK_ACCESS_TOKEN") or "").strip()
    if env_token:
        return env_token, "__env__"
    store = load_store()
    acc_key = _selected_account_key(store, account)
    acc = store["accounts"][acc_key]
    if time.time() >= int(acc.get("expires_at", 0)) - 120:
        acc = _refresh_account_token(cfg, store, acc_key)
    return acc["access_token"], acc_key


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


def _guard_mutate(cfg: dict[str, Any], *, outbound_send: bool = False) -> None:
    if cfg.get("readonly"):
        die("Outlook CLI is locked in read-only mode. Run `outlook auth setup --client-id <ID> --readwrite` first.")
    if outbound_send and os.environ.get("AGY_UNATTENDED"):
        die("Outbound sending is blocked while AGY_UNATTENDED is set. Create a draft instead.")


# --- Formatting helpers ---


def _resolve_folder(folder: str | None) -> str:
    if not folder:
        return "inbox"
    return WELL_KNOWN_FOLDERS.get(folder.strip().lower(), folder.strip())


def _fmt_addr(rec: dict[str, Any] | None) -> str:
    if not rec:
        return ""
    ea = rec.get("emailAddress") or {}
    name = (ea.get("name") or "").strip()
    addr = (ea.get("address") or "").strip()
    if name and addr and name.lower() != addr.lower():
        return f"{name} <{addr}>"
    return addr or name


def _fmt_addr_list(recs: list[dict[str, Any]] | None, max_count: int = 10) -> str:
    if not recs:
        return ""
    formatted = [x for x in (_fmt_addr(r) for r in recs[:max_count]) if x]
    if len(recs) > max_count:
        formatted.append(f"(+{len(recs) - max_count} more)")
    return ", ".join(formatted)


def _parse_recipients(raw: str | None) -> list[dict[str, Any]]:
    if not raw:
        return []
    return [{"emailAddress": {"address": a.strip()}} for a in re.split(r"[,;]", raw) if a.strip()]


def _read_body_args(args: argparse.Namespace) -> tuple[str, str]:
    if getattr(args, "body_file", None):
        text = Path(args.body_file).read_text(encoding="utf-8")
    elif getattr(args, "body", None) is not None:
        text = args.body
    else:
        die("Provide either --body or --body-file.")
        return "Text", ""
    if getattr(args, "html", False):
        return "HTML", text
    if getattr(args, "md", False):
        return "HTML", markdown_to_html(text)
    return "Text", text


def _build_attachments(files: list[str] | None) -> list[dict[str, Any]]:
    result: list[dict[str, Any]] = []
    for fpath in files or []:
        p = Path(fpath)
        if not p.is_file():
            die(f"Attachment file not found: {fpath}")
        raw = p.read_bytes()
        if len(raw) > MAX_INLINE_ATTACHMENT_BYTES:
            die(f"Attachment '{p.name}' exceeds 3 MB inline limit ({len(raw)} bytes).")
        ctype, _ = mimetypes.guess_type(p.name)
        result.append(
            {
                "@odata.type": "#microsoft.graph.fileAttachment",
                "name": p.name,
                "contentType": ctype or "application/octet-stream",
                "contentBytes": base64.b64encode(raw).decode("ascii"),
            }
        )
    return result


def _print_message_summary(idx: int, m: dict[str, Any]) -> None:
    unread = "[UNREAD] " if m.get("isRead") is False else ""
    att = " [ATT]" if m.get("hasAttachments") else ""
    imp = " [!]" if m.get("importance") == "high" else ""
    date_str = (m.get("receivedDateTime") or m.get("lastModifiedDateTime") or "")[:19].replace("T", " ")
    sender = _fmt_addr(m.get("from"))
    subj = m.get("subject") or "(No subject)"
    preview = (m.get("bodyPreview") or "").replace("\r", " ").replace("\n", " ").strip()
    if len(preview) > 140:
        preview = preview[:137] + "..."
    print(f"{idx}. {unread}{subj}{att}{imp}")
    print(f"   From: {sender} | Date: {date_str}")
    print(f"   ID: {m.get('id', '')}")
    if m.get("conversationId"):
        print(f"   ConvID: {m['conversationId']}")
    if preview:
        print(f"   Preview: {preview}")


def _print_message_clean_text(
    m: dict[str, Any],
    *,
    max_chars: int = 8000,
    attachments: list[dict[str, Any]] | None = None,
) -> None:
    print(f"Subject: {m.get('subject') or '(No subject)'}")
    print(f"From:    {_fmt_addr(m.get('from'))}")
    if m.get("toRecipients"):
        print(f"To:      {_fmt_addr_list(m.get('toRecipients'))}")
    if m.get("ccRecipients"):
        print(f"Cc:      {_fmt_addr_list(m.get('ccRecipients'))}")
    print(f"Date:    {m.get('receivedDateTime') or m.get('lastModifiedDateTime') or ''}")
    print(f"Read:    {m.get('isRead')} | Importance: {m.get('importance')} | HasAttachments: {m.get('hasAttachments')}")
    print(f"ID:      {m.get('id', '')}")
    if m.get("conversationId"):
        print(f"ConvID:  {m['conversationId']}")
    if attachments:
        print("Attachments:")
        for a in attachments:
            print(f"  - {a.get('name')} ({a.get('size', 0)} bytes, {a.get('contentType')}) [ID: {a.get('id')}]")
    print("-" * 60)
    body = m.get("body") or {}
    content = body.get("content") or m.get("bodyPreview") or ""
    clean = html_to_text(content) if (body.get("contentType") or "").lower() == "html" else content.strip()
    if max_chars > 0 and len(clean) > max_chars:
        clean = clean[:max_chars] + f"\n... [truncated at {max_chars} chars of {len(clean)}]"
    print(clean)


# --- Auth commands ---


def cmd_auth_setup(args: argparse.Namespace) -> None:
    cfg = load_config()
    prev_cid = (cfg.get("client_id") or "").strip()
    if args.client_id is not None:
        cfg["client_id"] = args.client_id.strip()
    if args.tenant:
        cfg["tenant"] = args.tenant.strip()
    if args.cloud:
        cfg["cloud"] = args.cloud
    if args.readonly:
        cfg["readonly"] = True
    elif args.readwrite:
        cfg["readonly"] = False
    if args.timezone:
        cfg["timezone"] = args.timezone

    as_json = bool(getattr(args, "json", False))
    new_cid = (cfg.get("client_id") or "").strip()
    if not new_cid:
        msg = (
            "Client ID is required before using Outlook.\n"
            "Run: outlook auth setup --client-id <YOUR_CLIENT_ID> --tenant consumers"
        )
        if not getattr(args, "no_popup", False):
            _show_windows_popup("Outlook Plugin: Client ID Required", msg)
        if as_json:
            print(json.dumps({"ok": False, "error": msg, "configured": False}, ensure_ascii=False))
            sys.exit(1)
        die(msg)
    if not _UUID_RE.match(new_cid):
        msg = f"Invalid Client ID GUID: {new_cid}"
        if as_json:
            print(json.dumps({"ok": False, "error": msg}, ensure_ascii=False))
            sys.exit(1)
        die(msg)

    cid_changed = bool(prev_cid and prev_cid.lower() != new_cid.lower())
    cleared_accounts = False
    if getattr(args, "clear_accounts", False):
        p = store_path()
        if p.exists():
            p.unlink()
            cleared_accounts = True

    save_config(cfg)
    if getattr(args, "local_only", False):
        enabled, detail = _sync_gui_oauth(cfg, enable=False, show_popup=False, quiet=as_json)
        fallback_triggered = False
    else:
        enabled, detail = _sync_gui_oauth(cfg, enable=True, show_popup=not getattr(args, "no_popup", False), quiet=as_json)
        fallback_triggered = not enabled

    if as_json:
        print(
            json.dumps(
                {
                    "ok": True,
                    "configured": True,
                    "client_id": new_cid,
                    "previous_client_id": prev_cid,
                    "client_id_changed": cid_changed,
                    "cleared_accounts": cleared_accounts,
                    "tenant": cfg["tenant"],
                    "cloud": cfg["cloud"],
                    "readonly": bool(cfg["readonly"]),
                    "timezone": effective_timezone(cfg),
                    "auth_mode": cfg.get("auth_mode", "single_user_fallback"),
                    "gui_oauth_active": auth_manifest_path().exists(),
                    "fallback_triggered": fallback_triggered,
                    "detail": detail,
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return

    print("Saved Outlook CLI configuration:")
    print(f"  Config:    {config_path()}")
    print(f"  Client ID: {cfg['client_id']}")
    print(f"  Tenant:    {cfg['tenant']}")
    print(f"  Cloud:     {cfg['cloud']}")
    print(f"  Mode:      {'Read-only' if cfg['readonly'] else 'Read-Write'}")
    print(f"  Timezone:  {effective_timezone(cfg)}")
    if enabled:
        print("Next step: open the Outlook plugin in Antigravity Plugins Manager to sign in and manage accounts.")
    else:
        print("Next step: run `outlook auth login` to sign in under single-user local fallback mode.")


def cmd_auth_clear_config(args: argparse.Namespace) -> None:
    cfg = load_config()
    cfg["client_id"] = ""
    cfg["gui_oauth"] = False
    cfg["auth_mode"] = "single_user_fallback"
    save_config(cfg)
    manifest = auth_manifest_path()
    if manifest.exists():
        manifest.unlink()
    cleared_accounts = False
    if not args.keep_accounts:
        p = store_path()
        if p.exists():
            p.unlink()
            cleared_accounts = True
    if args.json:
        print(json.dumps({"ok": True, "configured": False, "cleared_accounts": cleared_accounts}, ensure_ascii=False))
        return
    print("Cleared Outlook Client ID configuration" + (" and local credentials." if cleared_accounts else "."))


def cmd_auth_gui_oauth(args: argparse.Namespace) -> None:
    cfg = load_config()
    if getattr(args, "client_id", None):
        cfg["client_id"] = args.client_id.strip()
    if getattr(args, "tenant", None):
        cfg["tenant"] = args.tenant.strip()
    if getattr(args, "cloud", None):
        cfg["cloud"] = args.cloud
    as_json = bool(getattr(args, "json", False))
    if args.disable:
        enabled, detail = _sync_gui_oauth(cfg, enable=False, show_popup=False, quiet=as_json)
        if as_json:
            print(json.dumps({"ok": True, "active": enabled, "auth_mode": "single_user_fallback", "detail": detail}, ensure_ascii=False))
        return
    if args.enable:
        enabled, detail = _sync_gui_oauth(cfg, enable=True, show_popup=not args.no_popup, quiet=as_json)
        if as_json:
            print(
                json.dumps(
                    {
                        "ok": True,
                        "compatible": enabled,
                        "active": auth_manifest_path().exists(),
                        "fallback_triggered": not enabled,
                        "auth_mode": "gui_oauth" if enabled else "single_user_fallback",
                        "detail": detail,
                    },
                    ensure_ascii=False,
                )
            )
        return
    # Default: --check (probe without modifying files)
    ok, reason = _probe_gui_oauth_compatibility(cfg)
    active = auth_manifest_path().exists()
    cid = (cfg.get("client_id") or "").strip()
    if as_json:
        print(
            json.dumps(
                {
                    "compatible": ok,
                    "active": active,
                    "client_id": cid,
                    "tenant": cfg.get("tenant", "common"),
                    "cloud": cfg.get("cloud", "global"),
                    "recommended_mode": "gui_oauth" if ok else "single_user_fallback",
                    "detail": reason,
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return
    print(f"GUI OAuth compatible: {'YES' if ok else 'NO'}")
    print(f"GUI OAuth active:     {'YES (auth.json)' if active else 'NO (single-user local fallback mode)'}")
    print(f"Detail:               {reason}")


def cmd_ui(args: argparse.Namespace) -> None:
    server_script = plugin_root() / "sidecars" / "settings" / "server.py"
    if not server_script.is_file():
        die(f"Settings UI server not found: {server_script}")
    port = int(args.port)
    url = f"http://127.0.0.1:{port}/"
    env = dict(os.environ)
    env["OUTLOOK_UI_PORT"] = str(port)
    print(f"Starting Outlook Settings UI at {url}...", flush=True)
    if not args.no_browser:
        try:
            webbrowser.open(url)
        except Exception:
            pass
    subprocess.run([sys.executable, str(server_script)], env=env, check=False)


def _login_device_code(cfg: dict[str, Any], scopes: str, no_browser: bool) -> dict[str, Any]:
    auth_base, _ = _endpoints(cfg)
    form = urllib.parse.urlencode({"client_id": cfg["client_id"], "scope": scopes}).encode("utf-8")
    status, data = _http_json(
        f"{auth_base}/devicecode",
        method="POST",
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        body_bytes=form,
    )
    if status != 200 or not isinstance(data, dict) or "device_code" not in data:
        die(f"Failed to start Microsoft device login (HTTP {status}): {_format_oauth_error(data, cfg)}")

    uri = data.get("verification_uri") or "https://microsoft.com/devicelogin"
    user_code = data.get("user_code", "")
    print(data.get("message") or f"Open {uri} and enter code: {user_code}", flush=True)
    if not no_browser:
        try:
            webbrowser.open(uri)
        except Exception:
            pass

    interval = max(int(data.get("interval", 5)), 2)
    deadline = time.time() + int(data.get("expires_in", 900))
    device_code = data["device_code"]

    while time.time() < deadline:
        time.sleep(interval)
        poll_form = urllib.parse.urlencode(
            {
                "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                "client_id": cfg["client_id"],
                "device_code": device_code,
            }
        ).encode("utf-8")
        p_status, p_data = _http_json(
            f"{auth_base}/token",
            method="POST",
            headers={"Content-Type": "application/x-www-form-urlencoded"},
            body_bytes=poll_form,
        )
        if p_status == 200 and isinstance(p_data, dict) and "access_token" in p_data:
            return p_data
        err_code = p_data.get("error") if isinstance(p_data, dict) else ""
        if err_code == "authorization_pending":
            continue
        if err_code == "slow_down":
            interval += 5
            continue
        die(f"Login failed (HTTP {p_status}): {_format_oauth_error(p_data, cfg)}")
    die("Device login timed out before authorization completed.")
    return {}


def _login_browser_pkce(cfg: dict[str, Any], scopes: str, port: int, no_browser: bool) -> dict[str, Any]:
    auth_base, _ = _endpoints(cfg)
    redirect_uri = f"http://localhost:{port}/callback"
    verifier = secrets.token_urlsafe(64)[:96]
    challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode("ascii")).digest()).rstrip(b"=").decode("ascii")
    state = secrets.token_urlsafe(24)
    result: dict[str, str] = {}

    class Handler(BaseHTTPRequestHandler):
        def do_GET(self) -> None:
            parsed = urllib.parse.urlparse(self.path)
            if parsed.path != "/callback":
                self.send_response(404)
                self.end_headers()
                return
            qs = urllib.parse.parse_qs(parsed.query)
            if "error" in qs:
                result["error"] = qs.get("error_description", qs["error"])[0]
                body = "<h1>Sign-in failed</h1><p>Check your terminal output.</p>"
            elif qs.get("state", [""])[0] != state:
                result["error"] = "OAuth state mismatch"
                body = "<h1>State mismatch</h1>"
            elif "code" in qs:
                result["code"] = qs["code"][0]
                body = "<h1>Outlook connected!</h1><p>You can close this tab and return to Antigravity.</p>"
            else:
                result["error"] = "Missing authorization code"
                body = "<h1>Invalid callback</h1>"
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            self.wfile.write(body.encode("utf-8"))

        def log_message(self, format: str, *args: Any) -> None:
            return

    server = HTTPServer(("127.0.0.1", port), Handler)
    server.timeout = 180
    auth_url = f"{auth_base}/authorize?" + urllib.parse.urlencode(
        {
            "client_id": cfg["client_id"],
            "response_type": "code",
            "redirect_uri": redirect_uri,
            "response_mode": "query",
            "scope": scopes,
            "state": state,
            "code_challenge": challenge,
            "code_challenge_method": "S256",
        }
    )
    print(f"Open this URL in your browser to sign in:\n{auth_url}", flush=True)
    if not no_browser:
        try:
            webbrowser.open(auth_url)
        except Exception:
            pass
    while not result:
        server.handle_request()
    server.server_close()

    if "error" in result:
        die(f"Browser login failed: {result['error']}")

    form = urllib.parse.urlencode(
        {
            "client_id": cfg["client_id"],
            "grant_type": "authorization_code",
            "code": result["code"],
            "redirect_uri": redirect_uri,
            "code_verifier": verifier,
            "scope": scopes,
        }
    ).encode("utf-8")
    status, data = _http_json(
        f"{auth_base}/token",
        method="POST",
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        body_bytes=form,
    )
    if status != 200 or not isinstance(data, dict) or "access_token" not in data:
        die(f"Token exchange failed (HTTP {status}): {_format_oauth_error(data, cfg)}")
    return data


def cmd_auth_login(args: argparse.Namespace) -> None:
    cfg = _require_config()
    if args.scopes:
        scopes = args.scopes.strip()
        if "offline_access" not in scopes.split():
            scopes = f"offline_access {scopes}"
    elif args.readonly or cfg.get("readonly"):
        scopes = " ".join(DEFAULT_SCOPES_READONLY)
    else:
        scopes = " ".join(DEFAULT_SCOPES_FULL)

    data = (
        _login_browser_pkce(cfg, scopes, args.port, args.no_browser)
        if args.flow == "browser"
        else _login_device_code(cfg, scopes, args.no_browser)
    )

    # Fetch profile with the freshly issued access token
    _, graph_base = _endpoints(cfg)
    p_status, me = _http_json(
        f"{graph_base}/me?$select=id,displayName,mail,userPrincipalName",
        headers={"Authorization": f"Bearer {data['access_token']}", "Accept": "application/json"},
    )
    if p_status != 200 or not isinstance(me, dict):
        die(f"Signed in, but failed to fetch /me profile (HTTP {p_status}): {me}")

    email = (me.get("mail") or me.get("userPrincipalName") or me.get("id") or "default").strip().lower()
    store = load_store()
    entry = {
        "email": email,
        "display_name": me.get("displayName") or "",
        "access_token": data["access_token"],
        "refresh_token": data.get("refresh_token", ""),
        "scope": data.get("scope", scopes),
        "expires_at": int(time.time()) + int(data.get("expires_in", 3600)),
    }
    if cfg.get("auth_mode") == "single_user_fallback":
        store["accounts"] = {email: entry}
    else:
        store["accounts"][email] = entry
    store["active"] = email
    save_store(store)
    print(f"Signed in to Outlook as: {me.get('displayName', '')} <{email}>")
    if cfg.get("auth_mode") == "single_user_fallback":
        print("Auth mode: Single-user local fallback (Device Code / DPAPI)")
    print(f"Granted scopes: {store['accounts'][email]['scope']}")
    print(f"Encrypted store: {store_path()}")


def cmd_auth_status(args: argparse.Namespace) -> None:
    cfg = load_config()
    store_err = None
    store: dict[str, Any] = {"active": "", "accounts": {}}
    try:
        store = load_store()
    except Exception as e:
        store_err = str(e)

    accounts = [
        {
            "email": k,
            "display_name": v.get("display_name", ""),
            "active": k == store.get("active"),
            "has_refresh_token": bool(v.get("refresh_token")),
            "scopes": v.get("scope", ""),
        }
        for k, v in (store.get("accounts") or {}).items()
    ]
    env_token = bool((os.environ.get("OUTLOOK_ACCESS_TOKEN") or "").strip())
    gui_oauth_active = auth_manifest_path().exists()
    obj = {
        "configured": bool(cfg.get("client_id")) or env_token,
        "managed_token": env_token,
        "gui_oauth_active": gui_oauth_active,
        "client_id": cfg.get("client_id", ""),
        "tenant": cfg.get("tenant", "common"),
        "cloud": cfg.get("cloud", "global"),
        "readonly": bool(cfg.get("readonly", False)),
        "timezone": effective_timezone(cfg),
        "signed_in": bool(accounts) or env_token,
        "active_account": store.get("active", ""),
        "accounts": accounts,
        "store_error": store_err,
    }
    if args.json:
        print(json.dumps(obj, ensure_ascii=False, indent=2))
        return
    if env_token:
        print("Managed OAuth: ACTIVE (token injected by Antigravity Plugins Manager)")
    if not obj["configured"]:
        print("Status: Client ID required")
        print("Run: outlook auth setup --client-id <YOUR_CLIENT_ID> --tenant consumers")
        print("Then: outlook auth login")
        return
    if obj["client_id"]:
        print(f"Client ID: {obj['client_id']} | Tenant: {obj['tenant']} | Cloud: {obj['cloud']}")
    print(f"Mode:      {'Read-only' if obj['readonly'] else 'Read-Write'} | Timezone: {obj['timezone']}")
    print(f"Auth mode: {'GUI multi-account OAuth' if gui_oauth_active else 'Single-user local fallback'}")
    if store_err and not env_token:
        print(f"Sign-in:   ERROR ({store_err})")
    elif accounts:
        for a in accounts:
            star = "* " if a["active"] else "  "
            print(f"{star}{a['display_name']} <{a['email']}> (refresh: {'yes' if a['has_refresh_token'] else 'no'})")
    elif not env_token:
        print("Sign-in:   NOT SIGNED IN (sign in via Plugins Manager or run `outlook auth login`)")


def cmd_auth_select(args: argparse.Namespace) -> None:
    store = load_store()
    key = _selected_account_key(store, args.account)
    store["active"] = key
    save_store(store)
    print(f"Active Outlook account set to: {key}")


def cmd_auth_logout(args: argparse.Namespace) -> None:
    p = store_path()
    if not p.exists():
        print("No local Outlook credentials stored.")
        return
    if args.account:
        store = load_store()
        key = _selected_account_key(store, args.account)
        store["accounts"].pop(key, None)
        if store.get("active") == key:
            store["active"] = next(iter(store["accounts"].keys()), "")
        save_store(store)
        print(f"Removed credentials for {key}.")
    else:
        p.unlink()
        print("Removed all local Outlook credentials.")


# --- Readonly commands ---


def cmd_ro_me(args: argparse.Namespace) -> None:
    cfg = _require_config()
    me = graph_request(cfg, "/me", params={"$select": "id,displayName,mail,userPrincipalName"}, account=args.account)
    if args.json:
        print(json.dumps(me, ensure_ascii=False, indent=2))
    else:
        print(f"Name:  {me.get('displayName', '')}")
        print(f"Email: {me.get('mail') or me.get('userPrincipalName') or ''}")
        print(f"ID:    {me.get('id', '')}")


def cmd_ro_folders(args: argparse.Namespace) -> None:
    cfg = _require_config()
    path = f"/me/mailFolders/{urllib.parse.quote(_resolve_folder(args.parent), safe='')}/childFolders" if args.parent else "/me/mailFolders"
    params = {"$top": str(args.max), "$select": "id,displayName,unreadItemCount,totalItemCount,childFolderCount"}
    if args.hidden:
        params["includeHiddenFolders"] = "true"
    folders = graph_paginate(cfg, path, params=params, max_items=args.max, account=args.account)
    if args.json:
        print(json.dumps(folders, ensure_ascii=False, indent=2))
        return
    if args.toon:
        print(to_toon("folders", folders, ["displayName", "unreadItemCount", "totalItemCount", "id"]))
        return
    for f in folders:
        print(
            f"- {f.get('displayName')} (unread: {f.get('unreadItemCount', 0)}, total: {f.get('totalItemCount', 0)})"
            f"  [ID: {f.get('id')}]"
        )


def _query_messages(
    cfg: dict[str, Any],
    *,
    query: str | None = None,
    folder: str | None = None,
    unread: bool = False,
    from_addr: str | None = None,
    odata_filter: str | None = None,
    max_items: int = 10,
    skip: int = 0,
    fetch_all: bool = False,
    include_body: bool = False,
    account: str | None = None,
) -> list[dict[str, Any]]:
    select_fields = [
        "id",
        "conversationId",
        "subject",
        "from",
        "toRecipients",
        "ccRecipients",
        "receivedDateTime",
        "lastModifiedDateTime",
        "isRead",
        "importance",
        "hasAttachments",
        "bodyPreview",
    ]
    if include_body:
        select_fields.append("body")

    path = f"/me/mailFolders/{urllib.parse.quote(_resolve_folder(folder), safe='')}/messages" if folder else "/me/messages"
    params: dict[str, str] = {
        "$top": str(max(1, min(max_items, 100))),
        "$select": ",".join(select_fields),
    }
    extra_headers: dict[str, str] = {}

    if query:
        terms = [query.strip()]
        if from_addr:
            terms.append(f"from:{from_addr.strip()}")
        combined = " ".join(terms).replace('"', '\\"')
        params["$search"] = f'"{combined}"'
        extra_headers["ConsistencyLevel"] = "eventual"
    else:
        filters: list[str] = []
        if unread:
            filters.append("isRead eq false")
        if from_addr:
            safe_from = from_addr.replace("'", "''")
            filters.append(f"from/emailAddress/address eq '{safe_from}'")
        if odata_filter:
            filters.append(f"({odata_filter})")
        if filters:
            params["$filter"] = " and ".join(filters)
        else:
            params["$orderby"] = "receivedDateTime desc"
        if skip > 0:
            params["$skip"] = str(skip)

    msgs = graph_paginate(
        cfg,
        path,
        params=params,
        extra_headers=extra_headers,
        max_items=max_items,
        fetch_all=fetch_all,
        account=account,
    )
    if query and unread:
        msgs = [m for m in msgs if m.get("isRead") is False]
    if not query and (unread or from_addr or odata_filter):
        msgs.sort(key=lambda m: m.get("receivedDateTime") or "", reverse=True)
    return msgs if fetch_all else msgs[:max_items]


def _messages_to_toon(msgs: list[dict[str, Any]]) -> str:
    rows = [
        {
            "date": (m.get("receivedDateTime") or "")[:19].replace("T", " "),
            "read": m.get("isRead"),
            "att": m.get("hasAttachments"),
            "from": _fmt_addr(m.get("from")),
            "subject": m.get("subject") or "(No subject)",
            "id": m.get("id", ""),
        }
        for m in msgs
    ]
    return to_toon("messages", rows, ["date", "read", "att", "from", "subject", "id"])


def cmd_ro_list(args: argparse.Namespace) -> None:
    cfg = _require_config()
    msgs = _query_messages(
        cfg,
        folder=args.folder,
        unread=args.unread,
        from_addr=args.from_addr,
        odata_filter=args.filter,
        max_items=args.max,
        skip=args.skip,
        fetch_all=args.all_pages,
        account=args.account,
    )
    if args.json:
        print(json.dumps(msgs, ensure_ascii=False, indent=2))
    elif args.toon:
        print(_messages_to_toon(msgs))
    elif not msgs:
        print("No messages found.")
    else:
        for i, m in enumerate(msgs, 1):
            _print_message_summary(i, m)


def cmd_ro_search(args: argparse.Namespace) -> None:
    cfg = _require_config()
    msgs = _query_messages(
        cfg,
        query=args.query,
        folder=args.folder,
        unread=args.unread,
        from_addr=args.from_addr,
        max_items=args.max,
        fetch_all=args.all_pages,
        account=args.account,
    )
    if args.json:
        print(json.dumps(msgs, ensure_ascii=False, indent=2))
    elif args.toon:
        print(_messages_to_toon(msgs))
    elif not msgs:
        print("No matching messages found.")
    else:
        for i, m in enumerate(msgs, 1):
            _print_message_summary(i, m)


def cmd_ro_read(args: argparse.Namespace) -> None:
    cfg = _require_config()
    if args.ids:
        id_list = [x.strip() for x in args.ids.split(",") if x.strip()][:20]
        msgs = [
            graph_request(cfg, f"/me/messages/{urllib.parse.quote(mid, safe='')}", account=args.account)
            for mid in id_list
        ]
    else:
        folder = args.folder or (None if args.query else "inbox")
        msgs = _query_messages(
            cfg,
            query=args.query,
            folder=folder,
            unread=args.unread,
            from_addr=args.from_addr,
            odata_filter=args.filter,
            max_items=args.max,
            include_body=True,
            account=args.account,
        )
    if not msgs:
        print("No matching messages found.")
        return
    for i, m in enumerate(msgs, 1):
        print(f"=== Message {i}/{len(msgs)} ===")
        _print_message_clean_text(m, max_chars=args.max_chars)
        print()


def cmd_ro_get(args: argparse.Namespace) -> None:
    cfg = _require_config()
    mid = urllib.parse.quote(args.message_id, safe="")
    m = graph_request(cfg, f"/me/messages/{mid}", account=args.account)
    if args.json:
        print(json.dumps(m, ensure_ascii=False, indent=2))
        return
    atts = None
    if m.get("hasAttachments"):
        att_data = graph_request(
            cfg,
            f"/me/messages/{mid}/attachments",
            params={"$select": "id,name,contentType,size,isInline"},
            account=args.account,
        )
        atts = [a for a in att_data.get("value", []) if not a.get("isInline")]
    _print_message_clean_text(m, max_chars=args.max_chars, attachments=atts)


def cmd_ro_thread(args: argparse.Namespace) -> None:
    cfg = _require_config()
    safe_cid = args.conversation_id.replace("'", "''")
    # Exchange/Graph rejects combining conversationId $filter with $orderby
    msgs = graph_paginate(
        cfg,
        "/me/messages",
        params={
            "$filter": f"conversationId eq '{safe_cid}'",
            "$top": str(args.max),
            "$select": "id,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,importance,hasAttachments,body",
        },
        max_items=args.max,
        account=args.account,
    )
    msgs.sort(key=lambda m: m.get("receivedDateTime") or "")
    if args.json:
        print(json.dumps(msgs, ensure_ascii=False, indent=2))
        return
    if not msgs:
        print("No messages found for this conversation ID.")
        return
    for i, m in enumerate(msgs, 1):
        print(f"=== Thread Message {i}/{len(msgs)} ===")
        _print_message_clean_text(m, max_chars=args.max_chars)
        print()


def cmd_ro_drafts(args: argparse.Namespace) -> None:
    args.folder = "drafts"
    args.unread = False
    args.from_addr = None
    args.filter = None
    args.skip = 0
    args.all_pages = False
    cmd_ro_list(args)


def cmd_ro_attachments(args: argparse.Namespace) -> None:
    cfg = _require_config()
    mid = urllib.parse.quote(args.message_id, safe="")
    data = graph_request(
        cfg,
        f"/me/messages/{mid}/attachments",
        params={"$select": "id,name,contentType,size,isInline"},
        account=args.account,
    )
    atts = data.get("value", [])
    if args.json:
        print(json.dumps(atts, ensure_ascii=False, indent=2))
        return
    if not atts:
        print("No attachments found.")
        return
    for a in atts:
        inline = " [inline]" if a.get("isInline") else ""
        print(f"- {a.get('name')}{inline} ({a.get('size', 0)} bytes, {a.get('contentType')})")
        print(f"  Attachment ID: {a.get('id')}")


def cmd_ro_download_attachment(args: argparse.Namespace) -> None:
    cfg = _require_config()
    mid = urllib.parse.quote(args.message_id, safe="")
    aid = urllib.parse.quote(args.attachment_id, safe="")
    raw = graph_request(cfg, f"/me/messages/{mid}/attachments/{aid}/$value", raw_bytes=True, account=args.account)
    out_path = Path(args.output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_bytes(raw)
    print(f"Downloaded attachment ({len(raw)} bytes) to {out_path}")


def cmd_ro_rules(args: argparse.Namespace) -> None:
    cfg = _require_config()
    folder = urllib.parse.quote(_resolve_folder(args.folder), safe="")
    data = graph_request(cfg, f"/me/mailFolders/{folder}/messageRules", account=args.account)
    rules = data.get("value", [])
    if args.json:
        print(json.dumps(rules, ensure_ascii=False, indent=2))
        return
    if not rules:
        print("No inbox rules found.")
        return
    for r in rules:
        state = "ON" if r.get("isEnabled") else "OFF"
        print(f"- [{state}] {r.get('displayName')} [ID: {r.get('id')}]")


def cmd_ro_categories(args: argparse.Namespace) -> None:
    cfg = _require_config()
    data = graph_request(cfg, "/me/outlook/masterCategories", account=args.account)
    cats = data.get("value", [])
    if args.json:
        print(json.dumps(cats, ensure_ascii=False, indent=2))
        return
    for c in cats:
        print(f"- {c.get('displayName')} (color: {c.get('color')}) [ID: {c.get('id')}]")


def cmd_ro_calendars(args: argparse.Namespace) -> None:
    cfg = _require_config()
    cals = graph_paginate(cfg, "/me/calendars", max_items=args.max, account=args.account)
    if args.json:
        print(json.dumps(cals, ensure_ascii=False, indent=2))
        return
    for c in cals:
        default_mark = " [DEFAULT]" if c.get("isDefaultCalendar") else ""
        print(f"- {c.get('name')}{default_mark} [ID: {c.get('id')}]")


def cmd_ro_calendar(args: argparse.Namespace) -> None:
    cfg = _require_config()
    tz = effective_timezone(cfg, args.timezone)
    now = dt.datetime.now(dt.timezone.utc)
    start_iso = args.start or now.replace(hour=0, minute=0, second=0, microsecond=0).isoformat().replace("+00:00", "Z")
    end_dt = now + dt.timedelta(days=args.days)
    end_iso = args.end or end_dt.replace(hour=23, minute=59, second=59, microsecond=0).isoformat().replace("+00:00", "Z")
    path = f"/me/calendars/{urllib.parse.quote(args.calendar_id, safe='')}/calendarView" if args.calendar_id else "/me/calendarView"
    events = graph_paginate(
        cfg,
        path,
        params={
            "startDateTime": start_iso,
            "endDateTime": end_iso,
            "$top": str(args.max),
            "$orderby": "start/dateTime",
            "$select": "id,subject,start,end,location,organizer,isAllDay,isCancelled,onlineMeetingUrl,attendees",
        },
        extra_headers={"Prefer": f'outlook.timezone="{tz}"'},
        max_items=args.max,
        account=args.account,
    )
    if args.json:
        print(json.dumps(events, ensure_ascii=False, indent=2))
        return
    if args.toon:
        rows = [
            {
                "start": ((e.get("start") or {}).get("dateTime") or "")[:16].replace("T", " "),
                "end": ((e.get("end") or {}).get("dateTime") or "")[:16].replace("T", " "),
                "subject": e.get("subject") or "(No title)",
                "location": ((e.get("location") or {}).get("displayName") or "").strip(),
                "id": e.get("id", ""),
            }
            for e in events
        ]
        print(to_toon("events", rows, ["start", "end", "subject", "location", "id"]))
        return
    if not events:
        print(f"No calendar events between {start_iso} and {end_iso}.")
        return
    for i, ev in enumerate(events, 1):
        start_s = ((ev.get("start") or {}).get("dateTime") or "")[:16].replace("T", " ")
        end_s = ((ev.get("end") or {}).get("dateTime") or "")[:16].replace("T", " ")
        loc = ((ev.get("location") or {}).get("displayName") or "").strip()
        cancelled = "[CANCELLED] " if ev.get("isCancelled") else ""
        print(f"{i}. {cancelled}{ev.get('subject') or '(No title)'}")
        print(f"   Time ({tz}): {start_s} -> {end_s}")
        if loc:
            print(f"   Location: {loc}")
        if ev.get("onlineMeetingUrl"):
            print(f"   Meeting URL: {ev['onlineMeetingUrl']}")
        print(f"   Event ID: {ev.get('id', '')}")


def cmd_ro_get_event(args: argparse.Namespace) -> None:
    cfg = _require_config()
    tz = effective_timezone(cfg, args.timezone)
    eid = urllib.parse.quote(args.event_id, safe="")
    ev = graph_request(
        cfg,
        f"/me/events/{eid}",
        extra_headers={"Prefer": f'outlook.timezone="{tz}"'},
        account=args.account,
    )
    if args.json:
        print(json.dumps(ev, ensure_ascii=False, indent=2))
        return
    print(f"Subject:  {ev.get('subject') or '(No title)'}")
    print(f"Start:    {(ev.get('start') or {}).get('dateTime', '')} ({tz})")
    print(f"End:      {(ev.get('end') or {}).get('dateTime', '')} ({tz})")
    print(f"Location: {(ev.get('location') or {}).get('displayName', '')}")
    if ev.get("attendees"):
        att_s = ", ".join(
            f"{_fmt_addr(a)} [{(a.get('status') or {}).get('response', '')}]" for a in ev["attendees"]
        )
        print(f"Attendees: {att_s}")
    body = ev.get("body") or {}
    content = body.get("content") or ""
    print("-" * 60)
    print(html_to_text(content) if (body.get("contentType") or "").lower() == "html" else content.strip())


def cmd_ro_contacts(args: argparse.Namespace) -> None:
    cfg = _require_config()
    params: dict[str, str] = {
        "$top": str(args.max),
        "$select": "id,displayName,emailAddresses,mobilePhone,companyName,jobTitle",
    }
    extra_headers: dict[str, str] = {}
    if args.search:
        safe = args.search.replace('"', '\\"')
        params["$search"] = f'"{safe}"'
        extra_headers["ConsistencyLevel"] = "eventual"
    else:
        params["$orderby"] = "displayName"
    contacts = graph_paginate(cfg, "/me/contacts", params=params, extra_headers=extra_headers, max_items=args.max, account=args.account)
    if args.json:
        print(json.dumps(contacts, ensure_ascii=False, indent=2))
        return
    if args.toon:
        rows = [
            {
                "name": c.get("displayName", ""),
                "email": "; ".join(e.get("address", "") for e in (c.get("emailAddresses") or []) if e.get("address")),
                "company": c.get("companyName", ""),
                "phone": c.get("mobilePhone", ""),
            }
            for c in contacts
        ]
        print(to_toon("contacts", rows, ["name", "email", "company", "phone"]))
        return
    if not contacts:
        print("No contacts found.")
        return
    for c in contacts:
        emails = ", ".join(e.get("address", "") for e in (c.get("emailAddresses") or []) if e.get("address"))
        company = f" ({c.get('companyName')})" if c.get("companyName") else ""
        print(f"- {c.get('displayName', '(No name)')}{company}: {emails or '(no email)'}")


def cmd_ro_graph(args: argparse.Namespace) -> None:
    """Read-only GET escape hatch for any Microsoft Graph v1.0 path."""
    cfg = _require_config()
    path = args.path if args.path.startswith("/") else f"/{args.path}"
    params: dict[str, str] = {}
    for kv in args.param or []:
        if "=" not in kv:
            die(f"Invalid --param '{kv}'. Expected KEY=VALUE.")
        k, v = kv.split("=", 1)
        params[k] = v
    res = graph_request(cfg, path, method="GET", params=params or None, account=args.account)
    print(json.dumps(res, ensure_ascii=False, indent=2))


# --- Mutate commands ---


def cmd_mu_create_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    ctype, content = _read_body_args(args)
    payload: dict[str, Any] = {
        "subject": args.subject,
        "body": {"contentType": ctype, "content": content},
        "toRecipients": _parse_recipients(args.to),
    }
    if args.cc:
        payload["ccRecipients"] = _parse_recipients(args.cc)
    if args.bcc:
        payload["bccRecipients"] = _parse_recipients(args.bcc)
    atts = _build_attachments(args.file)
    if atts:
        payload["attachments"] = atts
    res = graph_request(cfg, "/me/messages", method="POST", json_body=payload, account=args.account)
    print("Draft created successfully.")
    print(f"  Draft ID: {res.get('id', '')}")
    print(f"  Subject:  {res.get('subject', '')}")
    print(f"  To:       {_fmt_addr_list(res.get('toRecipients'))}")


def cmd_mu_update_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    payload: dict[str, Any] = {}
    if args.subject is not None:
        payload["subject"] = args.subject
    if args.to is not None:
        payload["toRecipients"] = _parse_recipients(args.to)
    if args.cc is not None:
        payload["ccRecipients"] = _parse_recipients(args.cc)
    if args.bcc is not None:
        payload["bccRecipients"] = _parse_recipients(args.bcc)
    if args.body is not None or args.body_file:
        ctype, content = _read_body_args(args)
        payload["body"] = {"contentType": ctype, "content": content}
    if not payload:
        die("Nothing to update. Pass at least one of --subject, --to, --cc, --bcc, --body, or --body-file.")
    did = urllib.parse.quote(args.draft_id, safe="")
    res = graph_request(cfg, f"/me/messages/{did}", method="PATCH", json_body=payload, account=args.account)
    print(f"Draft updated: {res.get('id', args.draft_id)} (Subject: {res.get('subject', '')})")


def cmd_mu_reply_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    ctype, content = _read_body_args(args)
    mid = urllib.parse.quote(args.message_id, safe="")
    endpoint = "createReplyAll" if args.all else "createReply"
    draft = graph_request(cfg, f"/me/messages/{mid}/{endpoint}", method="POST", json_body={}, account=args.account)
    draft_id = draft.get("id")
    if not draft_id:
        die("Failed to create reply draft.")
    existing = (draft.get("body") or {}).get("content") or ""
    existing_type = ((draft.get("body") or {}).get("contentType") or "HTML").upper()
    if ctype == "HTML" or existing_type == "HTML":
        prefix = content if ctype == "HTML" else html.escape(content).replace("\n", "<br>")
        patch_body = {"contentType": "HTML", "content": f"<div>{prefix}</div><br>{existing}"}
    else:
        patch_body = {"contentType": "Text", "content": f"{content}\n\n{existing}"}
    patch: dict[str, Any] = {"body": patch_body}
    if args.to:
        patch["toRecipients"] = _parse_recipients(args.to)
    if args.cc:
        patch["ccRecipients"] = _parse_recipients(args.cc)
    did = urllib.parse.quote(draft_id, safe="")
    updated = graph_request(cfg, f"/me/messages/{did}", method="PATCH", json_body=patch, account=args.account)
    print("Reply draft created successfully.")
    print(f"  Draft ID: {updated.get('id', draft_id)}")
    print(f"  Subject:  {updated.get('subject', '')}")
    print(f"  To:       {_fmt_addr_list(updated.get('toRecipients'))}")


def cmd_mu_forward_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    mid = urllib.parse.quote(args.message_id, safe="")
    draft = graph_request(cfg, f"/me/messages/{mid}/createForward", method="POST", json_body={}, account=args.account)
    draft_id = draft.get("id")
    if not draft_id:
        die("Failed to create forward draft.")
    patch: dict[str, Any] = {"toRecipients": _parse_recipients(args.to)}
    if args.body is not None or args.body_file:
        ctype, content = _read_body_args(args)
        existing = (draft.get("body") or {}).get("content") or ""
        prefix = content if ctype == "HTML" else html.escape(content).replace("\n", "<br>")
        patch["body"] = {"contentType": "HTML", "content": f"<div>{prefix}</div><br>{existing}"}
    did = urllib.parse.quote(draft_id, safe="")
    updated = graph_request(cfg, f"/me/messages/{did}", method="PATCH", json_body=patch, account=args.account)
    print("Forward draft created successfully.")
    print(f"  Draft ID: {updated.get('id', draft_id)}")
    print(f"  Subject:  {updated.get('subject', '')}")
    print(f"  To:       {_fmt_addr_list(updated.get('toRecipients'))}")


def cmd_mu_send(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=True)
    ctype, content = _read_body_args(args)
    message: dict[str, Any] = {
        "subject": args.subject,
        "body": {"contentType": ctype, "content": content},
        "toRecipients": _parse_recipients(args.to),
    }
    if args.cc:
        message["ccRecipients"] = _parse_recipients(args.cc)
    if args.bcc:
        message["bccRecipients"] = _parse_recipients(args.bcc)
    atts = _build_attachments(args.file)
    if atts:
        message["attachments"] = atts
    graph_request(cfg, "/me/sendMail", method="POST", json_body={"message": message, "saveToSentItems": True}, account=args.account)
    print(f"Email sent to {args.to} (Subject: {args.subject}).")


def cmd_mu_send_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=True)
    did = urllib.parse.quote(args.draft_id, safe="")
    graph_request(cfg, f"/me/messages/{did}/send", method="POST", account=args.account)
    print(f"Draft {args.draft_id} sent successfully.")


def cmd_mu_mark(args: argparse.Namespace, is_read: bool) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    mid = urllib.parse.quote(args.message_id, safe="")
    graph_request(cfg, f"/me/messages/{mid}", method="PATCH", json_body={"isRead": is_read}, account=args.account)
    print(f"Marked message as {'read' if is_read else 'unread'}.")


def cmd_mu_flag(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    mid = urllib.parse.quote(args.message_id, safe="")
    status = "complete" if args.complete else ("notFlagged" if args.clear else "flagged")
    graph_request(cfg, f"/me/messages/{mid}", method="PATCH", json_body={"flag": {"flagStatus": status}}, account=args.account)
    print(f"Updated message flag status to '{status}'.")


def cmd_mu_move_or_copy(args: argparse.Namespace, action: str) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    mid = urllib.parse.quote(args.message_id, safe="")
    dest = _resolve_folder(args.folder)
    res = graph_request(cfg, f"/me/messages/{mid}/{action}", method="POST", json_body={"destinationId": dest}, account=args.account)
    print(f"{action.capitalize()}d message to '{dest}'. New ID: {res.get('id', '')}")


def cmd_mu_delete_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    did = urllib.parse.quote(args.draft_id, safe="")
    graph_request(cfg, f"/me/messages/{did}", method="DELETE", account=args.account)
    print(f"Deleted draft {args.draft_id}.")


def cmd_mu_create_folder(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    if args.parent:
        pid = urllib.parse.quote(_resolve_folder(args.parent), safe="")
        path = f"/me/mailFolders/{pid}/childFolders"
    else:
        path = "/me/mailFolders"
    res = graph_request(cfg, path, method="POST", json_body={"displayName": args.name}, account=args.account)
    print(f"Created folder '{res.get('displayName')}' [ID: {res.get('id')}]")


def cmd_mu_create_event(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=bool(args.attendees))
    tz = effective_timezone(cfg, args.timezone)
    payload: dict[str, Any] = {
        "subject": args.subject,
        "start": {"dateTime": args.start, "timeZone": tz},
        "end": {"dateTime": args.end, "timeZone": tz},
    }
    if args.location:
        payload["location"] = {"displayName": args.location}
    if args.attendees:
        payload["attendees"] = [
            {"emailAddress": {"address": a.strip()}, "type": "required"}
            for a in re.split(r"[,;]", args.attendees)
            if a.strip()
        ]
    if args.online:
        payload["isOnlineMeeting"] = True
    if args.body is not None or args.body_file:
        ctype, content = _read_body_args(args)
        payload["body"] = {"contentType": ctype, "content": content}
    res = graph_request(cfg, "/me/events", method="POST", json_body=payload, account=args.account)
    print(f"Created calendar event '{res.get('subject')}' [ID: {res.get('id')}]")


def cmd_mu_update_event(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    tz = effective_timezone(cfg, args.timezone)
    payload: dict[str, Any] = {}
    if args.subject is not None:
        payload["subject"] = args.subject
    if args.start:
        payload["start"] = {"dateTime": args.start, "timeZone": tz}
    if args.end:
        payload["end"] = {"dateTime": args.end, "timeZone": tz}
    if args.location is not None:
        payload["location"] = {"displayName": args.location}
    if args.body is not None or args.body_file:
        ctype, content = _read_body_args(args)
        payload["body"] = {"contentType": ctype, "content": content}
    if not payload:
        die("Nothing to update.")
    eid = urllib.parse.quote(args.event_id, safe="")
    res = graph_request(cfg, f"/me/events/{eid}", method="PATCH", json_body=payload, account=args.account)
    print(f"Updated event '{res.get('subject')}' [ID: {res.get('id', args.event_id)}]")


def cmd_mu_respond_event(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=True)
    eid = urllib.parse.quote(args.event_id, safe="")
    action_map = {"accept": "accept", "tentative": "tentativelyAccept", "decline": "decline"}
    body: dict[str, Any] = {"sendResponse": not args.no_notify}
    if args.comment:
        body["comment"] = args.comment
    graph_request(cfg, f"/me/events/{eid}/{action_map[args.response]}", method="POST", json_body=body, account=args.account)
    print(f"Responded '{args.response}' to event {args.event_id}.")


def cmd_mu_create_contact(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    payload: dict[str, Any] = {"givenName": args.given_name}
    if args.surname:
        payload["surname"] = args.surname
    if args.email:
        payload["emailAddresses"] = [{"address": a.strip()} for a in re.split(r"[,;]", args.email) if a.strip()]
    if args.phone:
        payload["mobilePhone"] = args.phone
    if args.company:
        payload["companyName"] = args.company
    res = graph_request(cfg, "/me/contacts", method="POST", json_body=payload, account=args.account)
    print(f"Created contact '{res.get('displayName')}' [ID: {res.get('id')}]")


# --- CLI Parser ---


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="outlook", description="Standalone Microsoft Graph CLI for Outlook (no MCP)")
    p.add_argument("--version", action="version", version=f"outlook-cli {VERSION}")
    p.add_argument("--account", help="Override active signed-in email account")
    sub = p.add_subparsers(dest="group", required=True)

    # auth
    p_auth = sub.add_parser("auth", help="Configure Client ID and manage Outlook sign-in")
    s_auth = p_auth.add_subparsers(dest="action", required=True)

    pa_setup = s_auth.add_parser("setup", help="Save your Microsoft Entra Application (client) ID and defaults")
    pa_setup.add_argument("--client-id", help="Your Microsoft Entra Application (client) ID")
    pa_setup.add_argument("--tenant", help="Tenant: common, consumers (personal), organizations, or tenant GUID")
    pa_setup.add_argument("--cloud", choices=["global", "china", "gcc-high"])
    pa_setup.add_argument("--readonly", action="store_true", help="Hard-lock CLI to read-only mode")
    pa_setup.add_argument("--readwrite", action="store_true", help="Enable read/write mode")
    pa_setup.add_argument("--timezone", help="Default timezone (e.g. Asia/Shanghai)")
    pa_setup.add_argument("--gui-oauth", action="store_true", help="Probe URL/Client ID and enable Antigravity GUI OAuth if compatible (popup + auto-fallback otherwise)")
    pa_setup.add_argument("--local-only", action="store_true", help="Disable auth.json and use single-user local DPAPI mode")
    pa_setup.add_argument("--clear-accounts", action="store_true", help="Clear existing cached credentials when switching Client ID")
    pa_setup.add_argument("--no-popup", action="store_true", help="Suppress Windows popup dialog on GUI OAuth fallback")
    pa_setup.add_argument("--json", action="store_true", help="Output structured JSON")
    pa_setup.set_defaults(func=cmd_auth_setup)

    pa_clear = s_auth.add_parser("clear-config", help="Clear stored Client ID and reset configuration")
    pa_clear.add_argument("--keep-accounts", action="store_true", help="Keep local encrypted tokens while clearing Client ID")
    pa_clear.add_argument("--json", action="store_true")
    pa_clear.set_defaults(func=cmd_auth_clear_config)

    pa_gui = s_auth.add_parser("gui-oauth", help="Check, enable (with popup fallback), or disable Antigravity GUI multi-account OAuth")
    pa_gui.add_argument("--enable", action="store_true", help="Probe compatibility; write auth.json if compatible, or popup warning & fallback to single-user mode")
    pa_gui.add_argument("--disable", action="store_true", help="Disable auth.json and use single-user local DPAPI mode")
    pa_gui.add_argument("--check", action="store_true", help="Check whether URL & Client ID support GUI OAuth (127.0.0.1 callback)")
    pa_gui.add_argument("--client-id", help="Optional candidate Client ID to probe without saving")
    pa_gui.add_argument("--tenant", help="Optional candidate tenant to probe without saving")
    pa_gui.add_argument("--cloud", choices=["global", "china", "gcc-high"], help="Optional candidate cloud to probe")
    pa_gui.add_argument("--no-popup", action="store_true", help="Suppress Windows popup dialog when falling back")
    pa_gui.add_argument("--json", action="store_true")
    pa_gui.set_defaults(func=cmd_auth_gui_oauth)

    p_ui = sub.add_parser("ui", help="Launch the standalone Outlook Settings Web UI in your browser")
    p_ui.add_argument("--port", type=int, default=18420)
    p_ui.add_argument("--no-browser", action="store_true")
    p_ui.set_defaults(func=cmd_ui)

    pa_login = s_auth.add_parser("login", help="Sign in to Microsoft Outlook via OAuth2")
    pa_login.add_argument("--readonly", action="store_true")
    pa_login.add_argument("--flow", choices=["device", "browser"], default="device")
    pa_login.add_argument("--port", type=int, default=8400)
    pa_login.add_argument("--scopes", help="Custom space-separated Graph scopes")
    pa_login.add_argument("--no-browser", action="store_true")
    pa_login.set_defaults(func=cmd_auth_login)

    pa_status = s_auth.add_parser("status", help="Show config and sign-in status")
    pa_status.add_argument("--json", action="store_true")
    pa_status.set_defaults(func=cmd_auth_status)

    pa_select = s_auth.add_parser("select", help="Switch active signed-in Outlook account")
    pa_select.add_argument("account")
    pa_select.set_defaults(func=cmd_auth_select)

    pa_logout = s_auth.add_parser("logout", help="Remove local encrypted credentials")
    pa_logout.add_argument("--account", help="Optional single account email to remove")
    pa_logout.set_defaults(func=cmd_auth_logout)

    # readonly
    p_ro = sub.add_parser("readonly", help="Safe read-only Outlook queries (never modifies cloud state)")
    s_ro = p_ro.add_subparsers(dest="action", required=True)

    pr_me = s_ro.add_parser("me", help="Show signed-in user profile")
    pr_me.add_argument("--json", action="store_true")
    pr_me.set_defaults(func=cmd_ro_me)

    pr_folders = s_ro.add_parser("folders", help="List mail folders")
    pr_folders.add_argument("--parent", help="Optional parent folder name or ID")
    pr_folders.add_argument("--hidden", action="store_true")
    pr_folders.add_argument("--max", type=int, default=50)
    pr_folders.add_argument("--json", action="store_true")
    pr_folders.add_argument("--toon", action="store_true")
    pr_folders.set_defaults(func=cmd_ro_folders)

    pr_list = s_ro.add_parser("list", help="List recent emails in a folder")
    pr_list.add_argument("--folder", default="inbox")
    pr_list.add_argument("--unread", action="store_true")
    pr_list.add_argument("--from", dest="from_addr")
    pr_list.add_argument("--filter", help="Optional OData $filter expression")
    pr_list.add_argument("--max", type=int, default=10)
    pr_list.add_argument("--skip", type=int, default=0)
    pr_list.add_argument("--all-pages", action="store_true")
    pr_list.add_argument("--json", action="store_true")
    pr_list.add_argument("--toon", action="store_true")
    pr_list.set_defaults(func=cmd_ro_list)

    pr_search = s_ro.add_parser("search", help="Search emails with KQL across mailbox or folder")
    pr_search.add_argument("query")
    pr_search.add_argument("--folder")
    pr_search.add_argument("--unread", action="store_true")
    pr_search.add_argument("--from", dest="from_addr")
    pr_search.add_argument("--max", type=int, default=10)
    pr_search.add_argument("--all-pages", action="store_true")
    pr_search.add_argument("--json", action="store_true")
    pr_search.add_argument("--toon", action="store_true")
    pr_search.set_defaults(func=cmd_ro_search)

    pr_read = s_ro.add_parser("read", help="Read emails as clean stripped plain text in one call")
    pr_read.add_argument("query", nargs="?", default=None)
    pr_read.add_argument("--ids", help="Comma-separated message IDs (max 20)")
    pr_read.add_argument("--folder", default=None)
    pr_read.add_argument("--unread", action="store_true")
    pr_read.add_argument("--from", dest="from_addr")
    pr_read.add_argument("--filter", help="Optional OData $filter expression")
    pr_read.add_argument("--max", type=int, default=5)
    pr_read.add_argument("--max-chars", type=int, default=8000)
    pr_read.set_defaults(func=cmd_ro_read)

    pr_get = s_ro.add_parser("get", help="Get full message details and attachment list by ID")
    pr_get.add_argument("message_id")
    pr_get.add_argument("--max-chars", type=int, default=16000)
    pr_get.add_argument("--json", action="store_true")
    pr_get.set_defaults(func=cmd_ro_get)

    pr_thread = s_ro.add_parser("thread", help="Read all messages in a conversation thread chronologically")
    pr_thread.add_argument("conversation_id")
    pr_thread.add_argument("--max", type=int, default=20)
    pr_thread.add_argument("--max-chars", type=int, default=8000)
    pr_thread.add_argument("--json", action="store_true")
    pr_thread.set_defaults(func=cmd_ro_thread)

    pr_drafts = s_ro.add_parser("drafts", help="List draft messages")
    pr_drafts.add_argument("--max", type=int, default=10)
    pr_drafts.add_argument("--json", action="store_true")
    pr_drafts.add_argument("--toon", action="store_true")
    pr_drafts.set_defaults(func=cmd_ro_drafts)

    pr_atts = s_ro.add_parser("attachments", help="List attachments on a message")
    pr_atts.add_argument("message_id")
    pr_atts.add_argument("--json", action="store_true")
    pr_atts.set_defaults(func=cmd_ro_attachments)

    pr_dl = s_ro.add_parser("download-attachment", help="Download a file attachment")
    pr_dl.add_argument("message_id")
    pr_dl.add_argument("attachment_id")
    pr_dl.add_argument("output_path")
    pr_dl.set_defaults(func=cmd_ro_download_attachment)

    pr_rules = s_ro.add_parser("rules", help="List inbox message rules")
    pr_rules.add_argument("--folder", default="inbox")
    pr_rules.add_argument("--json", action="store_true")
    pr_rules.set_defaults(func=cmd_ro_rules)

    pr_cats = s_ro.add_parser("categories", help="List Outlook master categories")
    pr_cats.add_argument("--json", action="store_true")
    pr_cats.set_defaults(func=cmd_ro_categories)

    pr_cals = s_ro.add_parser("calendars", help="List available calendars")
    pr_cals.add_argument("--max", type=int, default=20)
    pr_cals.add_argument("--json", action="store_true")
    pr_cals.set_defaults(func=cmd_ro_calendars)

    pr_cal = s_ro.add_parser("calendar", help="View upcoming calendar events (recurring expanded)")
    pr_cal.add_argument("--days", type=int, default=7)
    pr_cal.add_argument("--start")
    pr_cal.add_argument("--end")
    pr_cal.add_argument("--calendar-id")
    pr_cal.add_argument("--timezone")
    pr_cal.add_argument("--max", type=int, default=30)
    pr_cal.add_argument("--json", action="store_true")
    pr_cal.add_argument("--toon", action="store_true")
    pr_cal.set_defaults(func=cmd_ro_calendar)

    pr_gev = s_ro.add_parser("get-event", help="Get full details of a calendar event")
    pr_gev.add_argument("event_id")
    pr_gev.add_argument("--timezone")
    pr_gev.add_argument("--json", action="store_true")
    pr_gev.set_defaults(func=cmd_ro_get_event)

    pr_contacts = s_ro.add_parser("contacts", help="List or search contacts")
    pr_contacts.add_argument("--search")
    pr_contacts.add_argument("--max", type=int, default=20)
    pr_contacts.add_argument("--json", action="store_true")
    pr_contacts.add_argument("--toon", action="store_true")
    pr_contacts.set_defaults(func=cmd_ro_contacts)

    pr_graph = s_ro.add_parser("graph", help="Raw read-only GET query against Microsoft Graph v1.0")
    pr_graph.add_argument("path", help="Relative Graph path, e.g. /me/mailboxSettings")
    pr_graph.add_argument("--param", action="append", help="Query parameter KEY=VALUE (repeatable)")
    pr_graph.set_defaults(func=cmd_ro_graph)

    # mutate
    p_mu = sub.add_parser("mutate", help="State-changing Outlook operations")
    s_mu = p_mu.add_subparsers(dest="action", required=True)

    pm_draft = s_mu.add_parser("create-draft", help="Create a new email draft")
    pm_draft.add_argument("--to", required=True)
    pm_draft.add_argument("--cc")
    pm_draft.add_argument("--bcc")
    pm_draft.add_argument("--subject", required=True)
    pm_draft.add_argument("--body")
    pm_draft.add_argument("--body-file")
    pm_draft.add_argument("--md", action="store_true")
    pm_draft.add_argument("--html", action="store_true")
    pm_draft.add_argument("--file", action="append")
    pm_draft.set_defaults(func=cmd_mu_create_draft)

    pm_udraft = s_mu.add_parser("update-draft", help="Update an existing email draft")
    pm_udraft.add_argument("draft_id")
    pm_udraft.add_argument("--to")
    pm_udraft.add_argument("--cc")
    pm_udraft.add_argument("--bcc")
    pm_udraft.add_argument("--subject")
    pm_udraft.add_argument("--body")
    pm_udraft.add_argument("--body-file")
    pm_udraft.add_argument("--md", action="store_true")
    pm_udraft.add_argument("--html", action="store_true")
    pm_udraft.set_defaults(func=cmd_mu_update_draft)

    pm_rdraft = s_mu.add_parser("reply-draft", help="Create a reply draft (does not send)")
    pm_rdraft.add_argument("message_id")
    pm_rdraft.add_argument("--all", action="store_true")
    pm_rdraft.add_argument("--to")
    pm_rdraft.add_argument("--cc")
    pm_rdraft.add_argument("--body")
    pm_rdraft.add_argument("--body-file")
    pm_rdraft.add_argument("--md", action="store_true")
    pm_rdraft.add_argument("--html", action="store_true")
    pm_rdraft.set_defaults(func=cmd_mu_reply_draft)

    pm_fdraft = s_mu.add_parser("forward-draft", help="Create a forward draft (does not send)")
    pm_fdraft.add_argument("message_id")
    pm_fdraft.add_argument("--to", required=True)
    pm_fdraft.add_argument("--body")
    pm_fdraft.add_argument("--body-file")
    pm_fdraft.add_argument("--md", action="store_true")
    pm_fdraft.add_argument("--html", action="store_true")
    pm_fdraft.set_defaults(func=cmd_mu_forward_draft)

    pm_send = s_mu.add_parser("send", help="Send an email (always confirm with user first)")
    pm_send.add_argument("--to", required=True)
    pm_send.add_argument("--cc")
    pm_send.add_argument("--bcc")
    pm_send.add_argument("--subject", required=True)
    pm_send.add_argument("--body")
    pm_send.add_argument("--body-file")
    pm_send.add_argument("--md", action="store_true")
    pm_send.add_argument("--html", action="store_true")
    pm_send.add_argument("--file", action="append")
    pm_send.set_defaults(func=cmd_mu_send)

    pm_sdraft = s_mu.add_parser("send-draft", help="Send an existing draft (always confirm with user first)")
    pm_sdraft.add_argument("draft_id")
    pm_sdraft.set_defaults(func=cmd_mu_send_draft)

    pm_mread = s_mu.add_parser("mark-read", help="Mark a message as read")
    pm_mread.add_argument("message_id")
    pm_mread.set_defaults(func=lambda a: cmd_mu_mark(a, True))

    pm_munread = s_mu.add_parser("mark-unread", help="Mark a message as unread")
    pm_munread.add_argument("message_id")
    pm_munread.set_defaults(func=lambda a: cmd_mu_mark(a, False))

    pm_flag = s_mu.add_parser("flag", help="Flag, complete, or clear flag on a message")
    pm_flag.add_argument("message_id")
    pm_flag.add_argument("--complete", action="store_true")
    pm_flag.add_argument("--clear", action="store_true")
    pm_flag.set_defaults(func=cmd_mu_flag)

    pm_move = s_mu.add_parser("move", help="Move a message to another folder")
    pm_move.add_argument("message_id")
    pm_move.add_argument("--folder", required=True)
    pm_move.set_defaults(func=lambda a: cmd_mu_move_or_copy(a, "move"))

    pm_copy = s_mu.add_parser("copy", help="Copy a message to another folder")
    pm_copy.add_argument("message_id")
    pm_copy.add_argument("--folder", required=True)
    pm_copy.set_defaults(func=lambda a: cmd_mu_move_or_copy(a, "copy"))

    pm_ddraft = s_mu.add_parser("delete-draft", help="Delete a draft permanently")
    pm_ddraft.add_argument("draft_id")
    pm_ddraft.set_defaults(func=cmd_mu_delete_draft)

    pm_cfolder = s_mu.add_parser("create-folder", help="Create a new mail folder")
    pm_cfolder.add_argument("name")
    pm_cfolder.add_argument("--parent")
    pm_cfolder.set_defaults(func=cmd_mu_create_folder)

    pm_cevent = s_mu.add_parser("create-event", help="Create a calendar event")
    pm_cevent.add_argument("--subject", required=True)
    pm_cevent.add_argument("--start", required=True)
    pm_cevent.add_argument("--end", required=True)
    pm_cevent.add_argument("--timezone")
    pm_cevent.add_argument("--location")
    pm_cevent.add_argument("--attendees")
    pm_cevent.add_argument("--online", action="store_true")
    pm_cevent.add_argument("--body")
    pm_cevent.add_argument("--body-file")
    pm_cevent.add_argument("--md", action="store_true")
    pm_cevent.add_argument("--html", action="store_true")
    pm_cevent.set_defaults(func=cmd_mu_create_event)

    pm_uevent = s_mu.add_parser("update-event", help="Update an existing calendar event")
    pm_uevent.add_argument("event_id")
    pm_uevent.add_argument("--subject")
    pm_uevent.add_argument("--start")
    pm_uevent.add_argument("--end")
    pm_uevent.add_argument("--timezone")
    pm_uevent.add_argument("--location")
    pm_uevent.add_argument("--body")
    pm_uevent.add_argument("--body-file")
    pm_uevent.add_argument("--md", action="store_true")
    pm_uevent.add_argument("--html", action="store_true")
    pm_uevent.set_defaults(func=cmd_mu_update_event)

    pm_rev = s_mu.add_parser("respond-event", help="Accept, tentatively accept, or decline a calendar invite")
    pm_rev.add_argument("event_id")
    pm_rev.add_argument("--response", choices=["accept", "tentative", "decline"], required=True)
    pm_rev.add_argument("--comment")
    pm_rev.add_argument("--no-notify", action="store_true")
    pm_rev.set_defaults(func=cmd_mu_respond_event)

    pm_ccontact = s_mu.add_parser("create-contact", help="Create a new Outlook contact")
    pm_ccontact.add_argument("--given-name", required=True)
    pm_ccontact.add_argument("--surname")
    pm_ccontact.add_argument("--email")
    pm_ccontact.add_argument("--phone")
    pm_ccontact.add_argument("--company")
    pm_ccontact.set_defaults(func=cmd_mu_create_contact)

    return p


def main(argv: list[str] | None = None) -> None:
    ensure_utf8_stdio()
    parser = build_parser()
    args = parser.parse_args(argv)
    args.func(args)


if __name__ == "__main__":
    main()
