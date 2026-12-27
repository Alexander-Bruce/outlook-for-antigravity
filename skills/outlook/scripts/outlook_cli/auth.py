"""OAuth2 authentication, loopback probing, auth.json synchronization, and token refresh."""

from __future__ import annotations

import base64
import hashlib
import json
import os
import re
import secrets
import subprocess
import sys
import time
import urllib.parse
import webbrowser
from http.server import BaseHTTPRequestHandler, HTTPServer
from typing import Any

from . import CLOUDS, DEFAULT_SCOPES_FULL, DEFAULT_SCOPES_READONLY, UUID_RE
from .config import (
    _selected_account_key,
    auth_manifest_path,
    die,
    load_config,
    load_store,
    save_config,
    save_store,
)
from .graph import _endpoints, _http_json, _http_raw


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
    if not UUID_RE.match(cid):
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


def _safe_unlink(path: Any) -> None:
    try:
        if path.exists():
            path.unlink()
    except OSError:
        pass


def _sync_gui_oauth(
    cfg: dict[str, Any],
    *,
    enable: bool,
    show_popup: bool = True,
    quiet: bool = False,
) -> tuple[bool, str]:
    manifest = auth_manifest_path()
    if not enable:
        _safe_unlink(manifest)
        cfg["gui_oauth"] = False
        cfg["auth_mode"] = "single_user_fallback"
        save_config(cfg)
        msg = "Single-user local fallback mode is active."
        if not quiet:
            print("Auth mode: Single-user local fallback.")
        return False, msg

    ok, reason = _probe_gui_oauth_compatibility(cfg)
    if ok:
        try:
            manifest.write_text(
                json.dumps(_build_auth_manifest(cfg), ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
            cfg["gui_oauth"] = True
            cfg["auth_mode"] = "gui_oauth"
            save_config(cfg)
            if not quiet:
                print(f"GUI multi-account OAuth enabled: {manifest}")
                print(f"  Detail: {reason}")
            return True, reason
        except OSError as e:
            reason = f"Plugin directory is not writable ({e}); falling back to local single-user mode."

    _safe_unlink(manifest)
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


def _build_loopback_redirect_uri(port: int) -> str:
    # RFC 8252 Section 7.3: use explicit IPv4 loopback literal matching Entra `http://127.0.0.1/callback`.
    return f"http://127.0.0.1:{port}/callback"


def _login_browser_pkce(cfg: dict[str, Any], scopes: str, port: int, no_browser: bool) -> dict[str, Any]:
    auth_base, _ = _endpoints(cfg)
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
    bound_port = server.server_address[1]
    redirect_uri = _build_loopback_redirect_uri(bound_port)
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
