"""Integration tests for the Outlook Settings sidecar HTTP server security and APIs."""

from __future__ import annotations

import http.client
import importlib.util
import json
import os
import threading
import unittest
from http.server import ThreadingHTTPServer
from pathlib import Path
from unittest import mock

SERVER_PY = Path(__file__).resolve().parents[1] / "sidecars" / "settings" / "server.py"
_SPEC = importlib.util.spec_from_file_location("outlook_sidecar_server", SERVER_PY)
assert _SPEC and _SPEC.loader
sidecar_server = importlib.util.module_from_spec(_SPEC)
_SPEC.loader.exec_module(sidecar_server)


class TestSidecarServer(unittest.TestCase):
    def setUp(self) -> None:
        self.token = "test-secret-token-123456"
        self.httpd = ThreadingHTTPServer(("127.0.0.1", 0), sidecar_server.make_handler(self.token))
        self.port = self.httpd.server_address[1]
        self.thread = threading.Thread(target=self.httpd.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self) -> None:
        self.httpd.shutdown()
        self.httpd.server_close()

    def _req(self, method: str, path: str, headers: dict[str, str] | None = None, body: bytes | None = None):
        conn = http.client.HTTPConnection("127.0.0.1", self.port, timeout=5)
        try:
            conn.request(method, path, body=body, headers=headers or {})
            resp = conn.getresponse()
            data = resp.read()
            return resp.status, dict(resp.getheaders()), data
        finally:
            conn.close()

    def test_requires_token_and_sets_httponly_cookie(self) -> None:
        status, _, _ = self._req("GET", "/_sidecar/info")
        self.assertEqual(status, 401)

        status, _, body = self._req("GET", f"/_sidecar/info?token={self.token}")
        self.assertEqual(status, 200)
        self.assertEqual(json.loads(body)["id"], "outlook/settings")

        status, headers, _ = self._req("GET", f"/?token={self.token}")
        self.assertEqual(status, 200)
        cookie = headers.get("Set-Cookie", "")
        self.assertIn("HttpOnly", cookie)
        self.assertIn("SameSite=Strict", cookie)

    def test_rejects_dns_rebinding_host_and_cross_origin_post(self) -> None:
        status, _, _ = self._req(
            "GET",
            f"/_sidecar/info?token={self.token}",
            headers={"Host": "evil.example.com"},
        )
        self.assertEqual(status, 403)

        status, _, _ = self._req(
            "POST",
            f"/api/config?token={self.token}",
            headers={"Origin": "https://attacker.example", "Content-Type": "application/json"},
            body=b"{}",
        )
        self.assertEqual(status, 403)

    def test_origin_null_rejected_with_cookie_only_but_allowed_with_header_token(self) -> None:
        # Cookie-only + Origin: null must be blocked (CSRF protection)
        status, _, _ = self._req(
            "POST",
            "/api/config",
            headers={
                "Origin": "null",
                "Cookie": f"_sidecar_token={self.token}",
                "Content-Type": "application/json",
            },
            body=b'{"client_id":"invalid"}',
        )
        self.assertEqual(status, 403)

        # Explicit non-cookie header token + Origin: null reaches validation handler (400 invalid GUID)
        status, _, body = self._req(
            "POST",
            "/api/config",
            headers={
                "Origin": "null",
                "X-Sidecar-Token": self.token,
                "Content-Type": "application/json",
            },
            body=b'{"client_id":"invalid"}',
        )
        self.assertEqual(status, 400)
        self.assertFalse(json.loads(body)["ok"])

    def test_theme_mode_uses_env_not_host_config_file(self) -> None:
        with mock.patch.dict(os.environ, {"ANTIGRAVITY_THEME_MODE": "THEME_MODE_DARK"}, clear=False):
            status, _, body = self._req("GET", "/api/theme", headers={"X-Sidecar-Token": self.token})
            self.assertEqual(status, 200)
            self.assertEqual(json.loads(body)["mode"], "dark")


if __name__ == "__main__":
    unittest.main()
