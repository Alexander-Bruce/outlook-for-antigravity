"""Unit tests for config, timezone detection, and encrypted credential storage."""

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

from outlook_cli import config  # noqa: E402


class TestConfigAndStore(unittest.TestCase):
    def test_plugin_root_contains_plugin_json(self) -> None:
        root = config.plugin_root()
        self.assertTrue((root / "plugin.json").is_file(), f"plugin.json missing under {root}")

    def test_config_roundtrip_and_env_override(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            env = {
                "ANTIGRAVITY_APP_DATA_DIR": tmp,
                "OUTLOOK_CLI_CLIENT_ID": "",
                "OUTLOOK_CLI_TENANT_ID": "",
            }
            with mock.patch.dict(os.environ, env, clear=False):
                cfg = config.load_config()
                self.assertEqual(cfg["client_id"], "")
                self.assertEqual(cfg["tenant"], "consumers")

                cfg["client_id"] = "11111111-2222-3333-4444-555555555555"
                cfg["readonly"] = True
                config.save_config(cfg)

                reloaded = config.load_config()
                self.assertEqual(reloaded["client_id"], "11111111-2222-3333-4444-555555555555")
                self.assertTrue(reloaded["readonly"])

                with mock.patch.dict(
                    os.environ,
                    {
                        "OUTLOOK_CLI_CLIENT_ID": "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
                        "OUTLOOK_CLI_TENANT_ID": "common",
                    },
                    clear=False,
                ):
                    overridden = config.load_config()
                    self.assertEqual(overridden["client_id"], "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee")
                    self.assertEqual(overridden["tenant"], "common")

    def test_encrypted_store_roundtrip_and_account_selection(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with mock.patch.dict(os.environ, {"ANTIGRAVITY_APP_DATA_DIR": tmp}, clear=False):
                sample_store = {
                    "active": "alice@outlook.com",
                    "accounts": {
                        "alice@outlook.com": {
                            "email": "alice@outlook.com",
                            "display_name": "测试用户",
                            "access_token": "tok_abc",
                            "refresh_token": "rt_中文",
                            "expires_at": 9999999999,
                        },
                        "bob@hotmail.com": {
                            "email": "bob@hotmail.com",
                            "display_name": "Bob",
                            "access_token": "tok_bob",
                            "refresh_token": "rt_bob",
                            "expires_at": 9999999999,
                        },
                    },
                }
                config.save_store(sample_store)
                raw_on_disk = config.store_path().read_bytes()
                if os.name == "nt":
                    # DPAPI ciphertext must not expose plaintext tokens
                    self.assertNotIn(b"tok_abc", raw_on_disk)

                loaded = config.load_store()
                self.assertEqual(loaded["active"], "alice@outlook.com")
                self.assertEqual(loaded["accounts"]["alice@outlook.com"]["refresh_token"], "rt_中文")

                self.assertEqual(config._selected_account_key(loaded), "alice@outlook.com")
                self.assertEqual(config._selected_account_key(loaded, "BOB@HOTMAIL.COM"), "bob@hotmail.com")
                with mock.patch.dict(os.environ, {"AGY_ACCOUNT": "bob@hotmail.com"}, clear=False):
                    self.assertEqual(config._selected_account_key(loaded), "bob@hotmail.com")

                with self.assertRaises(SystemExit):
                    config._selected_account_key(loaded, "missing@example.com")

                self.assertTrue(config.clear_store())
                self.assertEqual(config.load_store(), {"active": "", "accounts": {}})

    def test_timezone_resolution(self) -> None:
        self.assertEqual(config.effective_timezone({"timezone": "auto"}, explicit="America/New_York"), "America/New_York")
        self.assertEqual(config.effective_timezone({"timezone": "Asia/Tokyo"}), "Asia/Tokyo")
        with mock.patch.dict(os.environ, {"TZ": "Europe/Berlin"}, clear=False):
            self.assertEqual(config.detect_system_timezone(), "Europe/Berlin")


if __name__ == "__main__":
    unittest.main()
