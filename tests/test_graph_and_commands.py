"""Unit tests for Graph client, pagination, safety guards, dry-run, and large attachment upload."""

from __future__ import annotations

import io
import json
import os
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

SCRIPTS_DIR = str(Path(__file__).resolve().parents[1] / "skills" / "outlook" / "scripts")
if SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, SCRIPTS_DIR)

from outlook_cli import MAX_INLINE_ATTACHMENT_BYTES, cli, commands_mutate, commands_read, graph  # noqa: E402

SAMPLE_CID = "11111111-2222-3333-4444-555555555555"


class TestGraphAndCommands(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self._env_patch = mock.patch.dict(
            os.environ,
            {
                "ANTIGRAVITY_APP_DATA_DIR": self._tmp.name,
                "OUTLOOK_ACCESS_TOKEN": "test_env_token",
                "OUTLOOK_CLI_CLIENT_ID": SAMPLE_CID,
            },
            clear=False,
        )
        self._env_patch.start()

    def tearDown(self) -> None:
        self._env_patch.stop()
        self._tmp.cleanup()

    def test_graph_paginate_follows_next_link(self) -> None:
        pages = [
            {"value": [{"id": "1"}, {"id": "2"}], "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/messages?page=2"},
            {"value": [{"id": "3"}, {"id": "4"}]},
        ]
        with mock.patch.object(graph, "graph_request", side_effect=pages) as req:
            cfg = {"cloud": "global", "tenant": "consumers"}
            res = graph.graph_paginate(cfg, "/me/messages", max_items=10, fetch_all=True)
            self.assertEqual([x["id"] for x in res], ["1", "2", "3", "4"])
            self.assertEqual(req.call_count, 2)

    def test_guard_mutate_enforces_readonly_and_unattended(self) -> None:
        with self.assertRaises(SystemExit):
            commands_mutate._guard_mutate({"readonly": True}, outbound_send=False)

        with mock.patch.dict(os.environ, {"AGY_UNATTENDED": "1"}, clear=False):
            # Draft creation is still allowed in unattended mode
            commands_mutate._guard_mutate({"readonly": False}, outbound_send=False)
            # Outbound send is hard-blocked
            with self.assertRaises(SystemExit):
                commands_mutate._guard_mutate({"readonly": False}, outbound_send=True)

    def test_all_mutate_commands_dry_run_make_zero_network_calls(self) -> None:
        att_file = Path(self._tmp.name) / "note.txt"
        att_file.write_text("hello attachment", encoding="utf-8")

        cases = [
            ["mutate", "create-draft", "--to", "a@example.com", "--subject", "Subj", "--body", "Hi", "--file", str(att_file), "--dry-run"],
            ["mutate", "update-draft", "D1", "--subject", "New", "--dry-run"],
            ["mutate", "reply-draft", "M1", "--body", "Reply", "--dry-run"],
            ["mutate", "forward-draft", "M1", "--to", "b@example.com", "--body", "FYI", "--dry-run"],
            ["mutate", "send", "--to", "a@example.com", "--subject", "Subj", "--body", "Hi", "--dry-run"],
            ["mutate", "send-draft", "D1", "--dry-run"],
            ["mutate", "mark-read", "M1", "--dry-run"],
            ["mutate", "mark-unread", "M1", "--dry-run"],
            ["mutate", "flag", "M1", "--complete", "--dry-run"],
            ["mutate", "move", "M1", "--folder", "archive", "--dry-run"],
            ["mutate", "copy", "M1", "--folder", "inbox", "--dry-run"],
            ["mutate", "delete-draft", "D1", "--dry-run"],
            ["mutate", "create-folder", "News", "--dry-run"],
            ["mutate", "create-event", "--subject", "Sync", "--start", "2026-12-28T10:00:00", "--end", "2026-12-28T11:00:00", "--dry-run"],
            ["mutate", "update-event", "E1", "--location", "Room 1", "--dry-run"],
            ["mutate", "respond-event", "E1", "--response", "accept", "--dry-run"],
            ["mutate", "create-contact", "--given-name", "Alice", "--email", "a@example.com", "--dry-run"],
        ]

        with mock.patch.object(commands_mutate, "graph_request", side_effect=AssertionError("Network call in dry-run!")), \
             mock.patch.object(graph, "_http_raw", side_effect=AssertionError("HTTP call in dry-run!")):
            for argv in cases:
                buf = io.StringIO()
                with redirect_stdout(buf):
                    cli.main(argv)
                out = buf.getvalue()
                self.assertIn("DRY RUN", out, f"Missing DRY RUN banner for {argv}")
                # Extract JSON after header line
                json_part = out.split("\n", 1)[1]
                parsed = json.loads(json_part)
                self.assertTrue(parsed["dry_run"])
                if "create-draft" in argv:
                    # Inline attachment base64 must be redacted in dry-run preview
                    self.assertIn("base64 omitted", parsed["body"]["attachments"][0]["contentBytes"])

    def test_large_attachment_upload_session_and_send(self) -> None:
        large_file = Path(self._tmp.name) / "big.bin"
        large_size = MAX_INLINE_ATTACHMENT_BYTES + 1024
        large_file.write_bytes(b"X" * large_size)

        inline, large = graph.split_attachments([str(large_file)])
        self.assertEqual(inline, [])
        self.assertEqual(len(large), 1)

        put_calls: list[dict[str, object]] = []

        def fake_http_json(url: str, method: str = "GET", headers=None, body_bytes=None, timeout: int = 30):
            put_calls.append({"url": url, "method": method, "headers": headers or {}, "len": len(body_bytes or b"")})
            return 201, {"id": "att_big"}

        def fake_graph_request(cfg, path, *, method="GET", params=None, json_body=None, extra_headers=None, account=None, raw_bytes=False):
            if path == "/me/messages" and method == "POST":
                return {"id": "draft_123"}
            if path == "/me/messages/draft_123/attachments/createUploadSession" and method == "POST":
                return {"uploadUrl": "https://upload.example.com/session/1"}
            if path == "/me/messages/draft_123/send" and method == "POST":
                return None
            raise AssertionError(f"Unexpected call: {method} {path}")

        with mock.patch.object(commands_mutate, "graph_request", side_effect=fake_graph_request), \
             mock.patch.object(graph, "graph_request", side_effect=fake_graph_request), \
             mock.patch.object(graph, "_http_json", side_effect=fake_http_json):
            buf = io.StringIO()
            with redirect_stdout(buf):
                cli.main([
                    "mutate", "send",
                    "--to", "a@example.com",
                    "--subject", "Big file",
                    "--body", "Attached",
                    "--file", str(large_file),
                ])
            self.assertIn("uploaded large attachments: big.bin", buf.getvalue())
            self.assertGreaterEqual(len(put_calls), 1)
            # Verify no Authorization header leaked to pre-authenticated uploadUrl
            for call in put_calls:
                self.assertNotIn("Authorization", call["headers"])
                self.assertIn("Content-Range", call["headers"])
            self.assertEqual(sum(int(c["len"]) for c in put_calls), large_size)

    def test_download_attachment_sanitizes_traversal_into_directory(self) -> None:
        dl_dir = Path(self._tmp.name) / "downloads"
        dl_dir.mkdir()

        def fake_graph_request(cfg, path, *, method="GET", params=None, json_body=None, extra_headers=None, account=None, raw_bytes=False):
            if raw_bytes:
                return b"PDFDATA"
            return {"name": "../../../../evil.pdf"}

        with mock.patch.object(commands_read, "graph_request", side_effect=fake_graph_request):
            buf = io.StringIO()
            with redirect_stdout(buf):
                cli.main(["readonly", "download-attachment", "MSG1", "ATT1", str(dl_dir)])
            saved = dl_dir / "evil.pdf"
            self.assertTrue(saved.is_file())
            self.assertEqual(saved.read_bytes(), b"PDFDATA")


if __name__ == "__main__":
    unittest.main()
