#!/usr/bin/env python3
"""Zero-dependency Python 3 Web UI server for Outlook Settings sidecar."""

from __future__ import annotations

import hmac
import http.cookies
import json
import os
import re
import secrets
import signal
import subprocess
import sys
import threading
import time
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

HERE = Path(__file__).resolve().parent
PLUGIN_ROOT = HERE.parents[1]
OUTLOOK_PY = PLUGIN_ROOT / "skills" / "outlook" / "scripts" / "outlook.py"
LOGO_PATH = PLUGIN_ROOT / "assets" / "logo.svg"
MAX_BODY_BYTES = 32 * 1024

UUID_RE = re.compile(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")
LOOPBACK_HOST_RE = re.compile(r"^(127\.0\.0\.1|localhost)(:\d+)?$", re.I)
ALLOWED_CLOUDS = {"global", "china", "gcc-high"}

STATIC_FILES: dict[str, tuple[Path, str]] = {
    "/": (HERE / "index.html", "text/html; charset=utf-8"),
    "/index.html": (HERE / "index.html", "text/html; charset=utf-8"),
    "/styles.css": (HERE / "styles.css", "text/css; charset=utf-8"),
    "/app.js": (HERE / "app.js", "application/javascript; charset=utf-8"),
    "/logo.svg": (LOGO_PATH, "image/svg+xml; charset=utf-8"),
}


def run_outlook(args: list[str], timeout: int = 20) -> dict[str, Any]:
    env = dict(os.environ)
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
    try:
        proc = subprocess.run(
            [sys.executable, str(OUTLOOK_PY), *args],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            env=env,
            creationflags=creationflags,
        )
        return {
            "ok": proc.returncode == 0,
            "code": proc.returncode,
            "stdout": (proc.stdout or "").strip(),
            "stderr": (proc.stderr or "").strip(),
        }
    except Exception as e:
        return {"ok": False, "code": 1, "stdout": "", "stderr": str(e)}


def parse_json_safe(raw: str, fallback: Any = None) -> Any:
    try:
        return json.loads(raw)
    except Exception:
        return fallback


class DeviceLoginManager:
    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._state = "idle"
        self._uri = ""
        self._code = ""
        self._message = ""
        self._started_at = 0.0
        self._proc: subprocess.Popen[str] | None = None

    def snapshot(self) -> dict[str, Any]:
        with self._lock:
            return {
                "state": self._state,
                "verification_uri": self._uri,
                "user_code": self._code,
                "message": self._message,
                "started_at": self._started_at,
            }

    def cancel(self) -> None:
        with self._lock:
            proc = self._proc
            self._proc = None
            self._state = "idle"
            self._uri = ""
            self._code = ""
            self._message = ""
            self._started_at = 0.0
        if proc and proc.poll() is None:
            try:
                proc.terminate()
            except Exception:
                pass

    def start(self) -> dict[str, Any]:
        self.cancel()
        env = dict(os.environ)
        env["PYTHONUTF8"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
        proc = subprocess.Popen(
            [sys.executable, str(OUTLOOK_PY), "auth", "login", "--no-browser"],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=env,
            creationflags=creationflags,
        )
        ready = threading.Event()
        with self._lock:
            self._proc = proc
            self._state = "starting"
            self._message = "Requesting Microsoft device code..."
            self._started_at = time.time()

        def reader() -> None:
            out_lines: list[str] = []
            try:
                assert proc.stdout is not None
                for line in proc.stdout:
                    out_lines.append(line)
                    joined = "".join(out_lines)
                    uri_m = re.search(r"https://[^\s]+", joined)
                    code_m = re.search(r"enter the code ([A-Z0-9-]{6,16})", joined, re.I) or re.search(
                        r"code:\s*([A-Z0-9-]{6,16})", joined, re.I
                    )
                    with self._lock:
                        if self._proc is not proc:
                            return
                        if uri_m and code_m and self._state == "starting":
                            self._state = "pending"
                            self._uri = uri_m.group(0).rstrip(".,;")
                            self._code = code_m.group(1)
                            self._message = "Enter this code in your browser. Status updates automatically."
                            ready.set()
                        if re.search(r"Signed in to Outlook as:", joined, re.I):
                            who = re.search(r"Signed in to Outlook as:\s*(.+)", joined, re.I)
                            self._state = "completed"
                            self._message = f"Signed in as {who.group(1).strip()}" if who else "Signed in"
                            self._proc = None
                            ready.set()
            except Exception:
                pass
            rc = proc.wait()
            err_txt = ""
            try:
                if proc.stderr:
                    err_txt = (proc.stderr.read() or "").strip()
            except Exception:
                pass
            joined = "".join(out_lines)
            with self._lock:
                if self._proc is not proc:
                    ready.set()
                    return
                self._proc = None
                if rc == 0 and re.search(r"Signed in to Outlook as:", joined, re.I):
                    who = re.search(r"Signed in to Outlook as:\s*(.+)", joined, re.I)
                    self._state = "completed"
                    self._message = f"Signed in as {who.group(1).strip()}" if who else "Signed in"
                elif self._state != "completed":
                    self._state = "error"
                    self._message = err_txt or joined.strip() or f"Sign-in exited with code {rc}"
            ready.set()

        threading.Thread(target=reader, daemon=True).start()
        ready.wait(timeout=7.0)
        return self.snapshot()


DEVICE_LOGIN = DeviceLoginManager()


def read_host_theme_mode() -> str:
    """Resolve optional host theme hint from environment without touching host config files."""
    mode = (
        os.environ.get("ANTIGRAVITY_THEME_MODE")
        or os.environ.get("OUTLOOK_THEME_MODE")
        or ""
    ).strip()
    return {
        "THEME_MODE_DARK": "dark",
        "THEME_MODE_LIGHT": "light",
        "THEME_MODE_SYSTEM": "system",
        "dark": "dark",
        "light": "light",
        "system": "system",
    }.get(mode, "system")


def handle_get_status() -> dict[str, Any]:
    st_res = run_outlook(["auth", "status", "--json"])
    probe_res = run_outlook(["auth", "gui-oauth", "--check", "--json"])
    status = parse_json_safe(
        st_res["stdout"],
        {
            "configured": False,
            "client_id": "",
            "tenant": "consumers",
            "cloud": "global",
            "readonly": False,
            "timezone": "UTC",
            "signed_in": False,
            "active_account": "",
            "accounts": [],
            "gui_oauth_active": False,
        },
    )
    probe = parse_json_safe(
        probe_res["stdout"],
        {
            "compatible": False,
            "active": False,
            "recommended_mode": "single_user_fallback",
            "detail": probe_res["stderr"] or "Client ID not configured.",
        },
    )
    return {
        "ok": True,
        "status": status,
        "probe": probe,
        "device_login": DEVICE_LOGIN.snapshot(),
        "host_theme": read_host_theme_mode(),
    }


def handle_save_config(body: dict[str, Any]) -> tuple[int, dict[str, Any]]:
    client_id = str(body.get("client_id") or "").strip()
    tenant = str(body.get("tenant") or "consumers").strip() or "consumers"
    cloud = str(body.get("cloud") or "global").strip() or "global"
    readonly = bool(body.get("readonly"))
    clear_accounts = bool(body.get("clear_accounts"))

    if not client_id:
        return 400, {"ok": False, "error": "Client ID is required."}
    if not UUID_RE.match(client_id):
        return 400, {"ok": False, "error": "Enter a valid 36-character Microsoft Entra Client ID."}
    if cloud not in ALLOWED_CLOUDS:
        return 400, {"ok": False, "error": f"Unsupported cloud: {cloud}"}

    args = [
        "auth",
        "setup",
        "--client-id",
        client_id,
        "--tenant",
        tenant,
        "--cloud",
        cloud,
        "--readonly" if readonly else "--readwrite",
        "--timezone",
        "auto",
        "--no-popup",
        "--json",
    ]
    if clear_accounts:
        args.append("--clear-accounts")

    res = run_outlook(args)
    parsed = parse_json_safe(res["stdout"])
    if not res["ok"] or not isinstance(parsed, dict) or not parsed.get("ok"):
        err = parsed.get("error") if isinstance(parsed, dict) else ""
        return 400, {"ok": False, "error": err or res["stderr"] or "Could not save settings."}

    if parsed.get("client_id_changed"):
        DEVICE_LOGIN.cancel()

    latest = handle_get_status()
    return 200, {"ok": True, "result": parsed, **latest}


def handle_clear_config() -> tuple[int, dict[str, Any]]:
    DEVICE_LOGIN.cancel()
    run_outlook(["auth", "clear-config", "--json"])
    return 200, handle_get_status()


def handle_logout() -> tuple[int, dict[str, Any]]:
    DEVICE_LOGIN.cancel()
    run_outlook(["auth", "logout"])
    return 200, handle_get_status()


def make_handler(expected_token: str) -> type[BaseHTTPRequestHandler]:
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: Any) -> None:
            return

        def _send_bytes(
            self,
            status: int,
            content_type: str,
            data: bytes,
            extra_headers: dict[str, str] | None = None,
        ) -> None:
            self.send_response(status)
            self.send_header("Content-Type", content_type)
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.send_header("Content-Length", str(len(data)))
            for k, v in (extra_headers or {}).items():
                self.send_header(k, v)
            self.end_headers()
            self.wfile.write(data)

        def _send_json(self, status: int, obj: Any) -> None:
            raw = json.dumps(obj, ensure_ascii=False).encode("utf-8")
            self._send_bytes(status, "application/json; charset=utf-8", raw)

        def _check_loopback_host(self) -> bool:
            host = self.headers.get("Host") or ""
            return bool(LOOPBACK_HOST_RE.match(host))

        def _extract_non_cookie_token(self, query: dict[str, list[str]]) -> str:
            for key in ("token", "_sidecar_token"):
                vals = query.get(key)
                if vals and vals[0]:
                    return vals[0]
            for h in ("X-Sidecar-Token", "X-Antigravity-Token"):
                val = (self.headers.get(h) or "").strip()
                if val:
                    return val
            auth = (self.headers.get("Authorization") or "").strip()
            if auth.lower().startswith("bearer "):
                return auth[7:].strip()
            return ""

        def _extract_token(self, query: dict[str, list[str]]) -> str:
            direct = self._extract_non_cookie_token(query)
            if direct:
                return direct
            raw_cookie = self.headers.get("Cookie") or ""
            if raw_cookie:
                c = http.cookies.SimpleCookie()
                try:
                    c.load(raw_cookie)
                    if "_sidecar_token" in c:
                        return c["_sidecar_token"].value
                except Exception:
                    pass
            return ""

        def _authorized(self, query: dict[str, list[str]], *, require_non_cookie: bool = False) -> bool:
            if not expected_token:
                return False
            provided = (
                self._extract_non_cookie_token(query)
                if require_non_cookie
                else self._extract_token(query)
            )
            return bool(provided) and hmac.compare_digest(provided, expected_token)

        def do_GET(self) -> None:
            if not self._check_loopback_host():
                self._send_bytes(403, "text/plain; charset=utf-8", b"Forbidden")
                return
            parsed = urllib.parse.urlparse(self.path)
            query = urllib.parse.parse_qs(parsed.query)
            if not self._authorized(query):
                self._send_json(401, {"ok": False, "error": "Unauthorized"})
                return

            path = parsed.path
            extra_headers: dict[str, str] = {}
            if expected_token and path in ("/", "/index.html"):
                extra_headers["Set-Cookie"] = (
                    f"_sidecar_token={expected_token}; Path=/; HttpOnly; SameSite=Strict"
                )

            if path == "/preload.js":
                preload_js = (
                    "(function(){\n"
                    "  window.addEventListener('message', function(ev){\n"
                    "    var d = ev && ev.data;\n"
                    "    if (!d || typeof d !== 'object') return;\n"
                    "    var vars = d.variables || d.cssVariables || d.vars || (d.styles && d.styles.variables);\n"
                    "    if (vars && typeof vars === 'object') {\n"
                    "      var r = document.documentElement;\n"
                    "      Object.keys(vars).forEach(function(k){\n"
                    "        if (k.indexOf('--') === 0 && typeof vars[k] === 'string') r.style.setProperty(k, vars[k]);\n"
                    "      });\n"
                    "    }\n"
                    "    var t = typeof d.theme === 'string' ? d.theme : (typeof d.themeMode === 'string' ? d.themeMode : '');\n"
                    "    if (t === 'dark' || t === 'light') {\n"
                    "      document.documentElement.dataset.hostTheme = t;\n"
                    "      window.dispatchEvent(new CustomEvent('outlook:host-theme', { detail: t }));\n"
                    "    }\n"
                    "  });\n"
                    "})();\n"
                ).encode("utf-8")
                self._send_bytes(200, "application/javascript; charset=utf-8", preload_js)
                return
            if path == "/_sidecar/info":
                self._send_json(200, {"id": "outlook/settings", "runtime": "python"})
                return
            if path == "/api/theme":
                self._send_json(200, {"ok": True, "mode": read_host_theme_mode()})
                return
            if path == "/api/status":
                self._send_json(200, handle_get_status())
                return
            if path == "/api/device-login/status":
                self._send_json(200, {"ok": True, "device_login": DEVICE_LOGIN.snapshot()})
                return
            if path in STATIC_FILES:
                fpath, ctype = STATIC_FILES[path]
                if fpath.is_file():
                    self._send_bytes(200, ctype, fpath.read_bytes(), extra_headers)
                    return
            self._send_bytes(404, "text/plain; charset=utf-8", b"Not found")

        def do_POST(self) -> None:
            if not self._check_loopback_host():
                self._send_json(403, {"ok": False, "error": "Forbidden"})
                return
            host = self.headers.get("Host") or ""
            origin = self.headers.get("Origin")
            parsed = urllib.parse.urlparse(self.path)
            query = urllib.parse.parse_qs(parsed.query)

            if origin == "null":
                # Only allow sandboxed WebView `Origin: null` when accompanied by an explicit non-cookie token.
                if not self._authorized(query, require_non_cookie=True):
                    self._send_json(403, {"ok": False, "error": "Cross-origin request rejected"})
                    return
            elif origin and origin != f"http://{host}":
                self._send_json(403, {"ok": False, "error": "Cross-origin request rejected"})
                return

            if not self._authorized(query):
                self._send_json(401, {"ok": False, "error": "Unauthorized"})
                return

            try:
                length = int(self.headers.get("Content-Length") or "0")
            except ValueError:
                length = 0
            if length > MAX_BODY_BYTES:
                self._send_json(413, {"ok": False, "error": "Payload too large"})
                return
            raw = self.rfile.read(length) if length > 0 else b"{}"
            try:
                body = json.loads(raw.decode("utf-8") or "{}")
            except Exception:
                self._send_json(400, {"ok": False, "error": "Invalid JSON"})
                return

            path = parsed.path
            if path == "/api/config":
                status, payload = handle_save_config(body)
                self._send_json(status, payload)
                return
            if path == "/api/config/clear":
                status, payload = handle_clear_config()
                self._send_json(status, payload)
                return
            if path == "/api/device-login/start":
                self._send_json(200, {"ok": True, "device_login": DEVICE_LOGIN.start()})
                return
            if path == "/api/device-login/cancel":
                DEVICE_LOGIN.cancel()
                self._send_json(200, {"ok": True, "device_login": DEVICE_LOGIN.snapshot()})
                return
            if path == "/api/logout":
                status, payload = handle_logout()
                self._send_json(status, payload)
                return

            self._send_json(404, {"ok": False, "error": "Not found"})

    return Handler


def main() -> None:
    port_raw = (
        os.environ.get("ANTIGRAVITY_SIDECAR_WEB_PORT")
        or os.environ.get("PORT")
        or os.environ.get("OUTLOOK_UI_PORT")
        or "18420"
    )
    port = int(port_raw)
    token = (os.environ.get("ANTIGRAVITY_SIDECAR_WEB_TOKEN") or "").strip()
    generated_token = False
    if not token:
        token = secrets.token_urlsafe(32)
        generated_token = True

    server = ThreadingHTTPServer(("127.0.0.1", port), make_handler(token))

    def shutdown_handler(_signum: int, _frame: Any) -> None:
        DEVICE_LOGIN.cancel()
        threading.Thread(target=server.shutdown, daemon=True).start()

    for sig in (signal.SIGINT, signal.SIGTERM):
        try:
            signal.signal(sig, shutdown_handler)
        except Exception:
            pass

    bound_port = server.server_address[1]
    if generated_token:
        print(f"[sidecar] listening on http://127.0.0.1:{bound_port}/?token={token}", flush=True)
    else:
        print(f"[sidecar] listening on 127.0.0.1:{bound_port}", flush=True)
    try:
        server.serve_forever()
    finally:
        DEVICE_LOGIN.cancel()
        server.server_close()


if __name__ == "__main__":
    main()
