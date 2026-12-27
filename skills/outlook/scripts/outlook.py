#!/usr/bin/env python3
"""Entrypoint wrapper for the modular `outlook_cli` package."""

from __future__ import annotations

import sys
from pathlib import Path

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from outlook_cli import (  # noqa: E402,F401
    CLOUDS,
    DEFAULT_SCOPES_FULL,
    DEFAULT_SCOPES_READONLY,
    MAX_INLINE_ATTACHMENT_BYTES,
    MAX_UPLOAD_SESSION_BYTES,
    UPLOAD_CHUNK_SIZE,
    UUID_RE,
    VERSION,
    WELL_KNOWN_FOLDERS,
)
from outlook_cli.auth import (  # noqa: E402,F401
    _build_auth_manifest,
    _build_loopback_redirect_uri,
    _format_oauth_error,
    _probe_gui_oauth_compatibility,
    _refresh_account_token,
    _sync_gui_oauth,
    get_access_token,
)
from outlook_cli.cli import build_parser, main  # noqa: E402,F401
from outlook_cli.commands_mutate import _guard_mutate  # noqa: E402,F401
from outlook_cli.config import (  # noqa: E402,F401
    _dpapi_protect,
    _dpapi_unprotect,
    auth_manifest_path,
    clear_store,
    config_path,
    data_dir,
    detect_system_timezone,
    effective_timezone,
    load_config,
    load_store,
    plugin_root,
    save_config,
    save_store,
    store_path,
)
from outlook_cli.formatters import (  # noqa: E402,F401
    html_to_text,
    markdown_to_html,
    resolve_safe_download_path,
    sanitize_filename,
    to_toon,
)
from outlook_cli.graph import (  # noqa: E402,F401
    graph_paginate,
    graph_request,
    split_attachments,
    upload_large_attachment,
)

if __name__ == "__main__":
    main()
