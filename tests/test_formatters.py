"""Unit tests for HTML/Markdown conversion, TOON encoding, and safe download paths."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

SCRIPTS_DIR = str(Path(__file__).resolve().parents[1] / "skills" / "outlook" / "scripts")
if SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, SCRIPTS_DIR)

from outlook_cli.formatters import (  # noqa: E402
    _fmt_addr,
    _fmt_addr_list,
    _parse_recipients,
    _resolve_folder,
    html_to_text,
    markdown_to_html,
    resolve_safe_download_path,
    sanitize_filename,
    to_toon,
)


class TestFormatters(unittest.TestCase):
    def test_html_to_text_strips_scripts_styles_and_entities(self) -> None:
        raw = (
            "<html><head><title>Hidden</title><style>.x { color: red; }</style></head>"
            "<body><p>你好&nbsp;<b>世界</b></p>"
            "<script>alert('xss')</script><noscript>no-js</noscript>"
            "<div>Line 2 &amp; Testing</div></body></html>"
        )
        out = html_to_text(raw)
        self.assertIn("你好 世界", out)
        self.assertIn("Line 2 & Testing", out)
        self.assertNotIn("color: red", out)
        self.assertNotIn("alert", out)
        self.assertNotIn("no-js", out)
        self.assertNotIn("Hidden", out)

    def test_markdown_to_html_formats_and_escapes_html(self) -> None:
        md = (
            "## Summary <script>x</script>\n\n"
            "- **Urgent** item with `code`\n"
            "- See [Docs](https://example.com/a)\n\n"
            "```\n<div>raw</div>\n```"
        )
        out = markdown_to_html(md)
        self.assertIn("<h2>Summary &lt;script&gt;x&lt;/script&gt;</h2>", out)
        self.assertIn("<strong>Urgent</strong>", out)
        self.assertIn("<code>code</code>", out)
        self.assertIn('<a href="https://example.com/a">Docs</a>', out)
        self.assertIn("<pre><code>\n&lt;div&gt;raw&lt;/div&gt;\n</code></pre>", out)

    def test_to_toon_formats_tabular_arrays(self) -> None:
        rows = [
            {"date": "2026-12-27 10:00", "read": False, "subject": "Invoice, Q4: Final"},
            {"date": "2026-12-27 11:00", "read": True, "subject": None},
        ]
        out = to_toon("messages", rows, ["date", "read", "subject"])
        lines = out.splitlines()
        self.assertEqual(lines[0], "messages[2]{date,read,subject}:")
        self.assertIn('false,"Invoice, Q4: Final"', lines[1])
        self.assertTrue(lines[2].endswith(",true,"))

    def test_folder_and_recipient_helpers(self) -> None:
        self.assertEqual(_resolve_folder("trash"), "deleteditems")
        self.assertEqual(_resolve_folder("SENT"), "sentitems")
        self.assertEqual(_resolve_folder("custom-id"), "custom-id")
        recs = _parse_recipients("a@example.com, b@example.com; c@example.com")
        self.assertEqual(len(recs), 3)
        self.assertEqual(_fmt_addr({"emailAddress": {"name": "Alice", "address": "a@example.com"}}), "Alice <a@example.com>")
        self.assertEqual(_fmt_addr_list(recs, max_count=2), "a@example.com, b@example.com, (+1 more)")

    def test_sanitize_filename_blocks_traversal_and_reserved_chars(self) -> None:
        self.assertEqual(sanitize_filename("../../etc/passwd"), "passwd")
        self.assertEqual(sanitize_filename(r"..\..\Windows\System32\evil.exe"), "evil.exe")
        self.assertEqual(sanitize_filename('a<b>c:d"e|f?g*.pdf'), "a_b_c_d_e_f_g_.pdf")
        self.assertEqual(sanitize_filename(".."), "attachment.bin")
        self.assertEqual(sanitize_filename(""), "attachment.bin")

    def test_resolve_safe_download_path_directory_and_nul(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            resolved = resolve_safe_download_path(tmp, attachment_name="../../secret.pdf")
            self.assertEqual(resolved.parent, Path(tmp).resolve())
            self.assertEqual(resolved.name, "secret.pdf")

        with self.assertRaises(SystemExit):
            resolve_safe_download_path("bad\x00path.pdf")


if __name__ == "__main__":
    unittest.main()
