"""Unit tests for OAuth probing, auth.json sync fallback, loopback URI, and token refresh."""

from __future__ import annotations

import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

SCRIPTS_DIR = str(Path(__file__).resolve().parents[1] / "skills" / "outlook" / "scripts")
if SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, SCRIPTS_DIR)

from outlook_cli import auth, config  # noqa: E402

SAMPLE_CID = "11111111-2222-3333-4444-555555555555"


class TestAuthAndOAuth(unittest.TestCase):
    def test_loopback_redirect_uri_uses_127_0_0_1(self) -> None:
        uri = auth._build_loopback_redirect_uri(8400)
        self.assertEqual(uri, "http://127.0.0.1:8400/callback")
        self.assertNotIn("localhost", uri)

    def test_probe_gui_oauth_validation_and_responses(self) -> None:
        ok, msg = auth._probe_gui_oauth_compatibility({"client_id": ""})
        self.assertFalse(ok)
        self.assertIn("required", msg.lower())

        ok, msg = auth._probe_gui_oauth_compatibility({"client_id": "not-a-uuid"})
        self.assertFalse(ok)
        self.assertIn("Invalid", msg)

        with mock.patch.object(auth, "_http_raw", return_value=(200, b"<html>Sign in</html>")):
            ok, _ = auth._probe_gui_oauth_compatibility({"client_id": SAMPLE_CID, "tenant": "consumers", "cloud": "global"})
            self.assertTrue(ok)

        with mock.patch.object(auth, "_http_raw", return_value=(200, b"Error AADSTS50011: reply URL mismatch")):
            ok, msg = auth._probe_gui_oauth_compatibility({"client_id": SAMPLE_CID, "tenant": "consumers", "cloud": "global"})
            self.assertFalse(ok)
            self.assertIn("AADSTS50011", msg)

        with mock.patch.object(auth, "_http_raw", return_value=(400, b"Bad Request")):
            ok, msg = auth._probe_gui_oauth_compatibility({"client_id": SAMPLE_CID, "tenant": "consumers", "cloud": "global"})
            self.assertFalse(ok)
            self.assertIn("400", msg)

    def test_sync_gui_oauth_and_readonly_plugin_dir_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            fake_manifest = Path(tmp) / "auth.json"
            with mock.patch.dict(os.environ, {"ANTIGRAVITY_APP_DATA_DIR": tmp}, clear=False), \
                 mock.patch.object(auth, "auth_manifest_path", return_value=fake_manifest):
                cfg = {"client_id": SAMPLE_CID, "tenant": "consumers", "cloud": "global", "readonly": False}

                with mock.patch.object(auth, "_probe_gui_oauth_compatibility", return_value=(True, "ok")):
                    enabled, _ = auth._sync_gui_oauth(cfg, enable=True, show_popup=False, quiet=True)
                    self.assertTrue(enabled)
                    self.assertTrue(fake_manifest.is_file())

                # Simulate read-only plugin directory causing PermissionError only on auth.json
                real_write_text = Path.write_text

                def selective_write(self_path: Path, *args, **kwargs):
                    if self_path == fake_manifest:
                        raise PermissionError("read-only")
                    return real_write_text(self_path, *args, **kwargs)

                with mock.patch.object(auth, "_probe_gui_oauth_compatibility", return_value=(True, "ok")), \
                     mock.patch.object(Path, "write_text", autospec=True, side_effect=selective_write):
                    enabled, detail = auth._sync_gui_oauth(cfg, enable=True, show_popup=False, quiet=True)
                    self.assertFalse(enabled)
                    self.assertIn("not writable", detail)
                    self.assertEqual(cfg["auth_mode"], "single_user_fallback")

    def test_refresh_account_token_updates_store(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with mock.patch.dict(os.environ, {"ANTIGRAVITY_APP_DATA_DIR": tmp}, clear=False):
                cfg = {"client_id": SAMPLE_CID, "tenant": "consumers", "cloud": "global"}
                store = {
                    "active": "a@outlook.com",
                    "accounts": {
                        "a@outlook.com": {
                            "email": "a@outlook.com",
                            "access_token": "old_tok",
                            "refresh_token": "old_rt",
                            "scope": "offline_access User.Read",
                            "expires_at": 0,
                        }
                    },
                }
                config.save_store(store)
                mock_resp = (200, {"access_token": "new_tok", "refresh_token": "new_rt", "expires_in": 3600})
                with mock.patch.object(auth, "_http_json", return_value=mock_resp):
                    tok, key = auth.get_access_token(cfg)
                    self.assertEqual(tok, "new_tok")
                    self.assertEqual(key, "a@outlook.com")
                reloaded = config.load_store()
                self.assertEqual(reloaded["accounts"]["a@outlook.com"]["refresh_token"], "new_rt")

    def test_format_oauth_error_hints(self) -> None:
        cfg = {"client_id": SAMPLE_CID}
        self.assertIn("Allow public client flows", auth._format_oauth_error({"error_description": "AADSTS7000218"}, cfg))
        self.assertIn("--tenant consumers", auth._format_oauth_error({"error_description": "AADSTS9002331"}, cfg))
        self.assertIn("consumers", auth._format_oauth_error({"error_description": "AADSTS50020"}, cfg))


if __name__ == "__main__":
    unittest.main()
