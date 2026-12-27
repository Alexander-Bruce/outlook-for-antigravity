"""HTML/Markdown conversion, TOON encoding, message printing, and safe filename helpers."""

from __future__ import annotations

import argparse
import html
import re
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

from . import WELL_KNOWN_FOLDERS
from .config import die

_UNSAFE_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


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


def sanitize_filename(name: str | None, fallback: str = "attachment.bin") -> str:
    """Strip path traversal components and unsafe characters from an untrusted filename."""
    raw = (name or "").strip()
    # Extract only the final segment across both POSIX and Windows separators
    leaf = re.split(r"[/\\]+", raw)[-1] if raw else ""
    leaf = _UNSAFE_FILENAME_RE.sub("_", leaf).strip(" .")
    if not leaf or leaf in (".", ".."):
        return fallback
    return leaf[:200]


def resolve_safe_download_path(output_path: str, attachment_name: str | None = None) -> Path:
    """Resolve attachment output path safely, preventing traversal when saving into a directory."""
    if "\x00" in output_path:
        die("Invalid output path: contains NUL byte.")
    raw_str = output_path.strip()
    if not raw_str:
        die("Output path cannot be empty.")

    target = Path(raw_str)
    is_dir_hint = raw_str.endswith(("/", "\\")) or (target.exists() and target.is_dir())
    if is_dir_hint:
        base_dir = target.resolve()
        safe_leaf = sanitize_filename(attachment_name)
        candidate = (base_dir / safe_leaf).resolve()
        if not candidate.is_relative_to(base_dir):
            die(f"Unsafe attachment filename rejected: {attachment_name!r}")
        return candidate

    resolved = target.resolve()
    if any(part == ".." for part in Path(raw_str).parts):
        # Allow explicit parent paths only if not escaping via untrusted attachment names;
        # still validate the final filename itself is non-empty and not '.' or '..'.
        if resolved.name in ("", ".", ".."):
            die(f"Invalid output file path: {output_path}")
    return resolved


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
