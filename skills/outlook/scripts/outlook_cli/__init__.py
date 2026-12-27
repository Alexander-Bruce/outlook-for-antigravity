"""Modular Microsoft Graph CLI package for Outlook (zero external dependencies)."""

from __future__ import annotations

import re

VERSION = "2.3.0"
MAX_INLINE_ATTACHMENT_BYTES = 3 * 1024 * 1024  # 3 MB Microsoft Graph inline limit
MAX_UPLOAD_SESSION_BYTES = 150 * 1024 * 1024  # 150 MB Graph upload session limit
UPLOAD_CHUNK_SIZE = 327680 * 10  # 3,276,800 bytes (exact multiple of 320 KiB)

UUID_RE = re.compile(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")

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
