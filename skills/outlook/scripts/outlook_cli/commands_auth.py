"""Auth, setup, GUI OAuth, account management, and standalone UI commands."""

from __future__ import annotations

import argparse
import json
import os
import secrets
import subprocess
import sys
import time
import webbrowser
from typing import Any

from . import DEFAULT_SCOPES_FULL, DEFAULT_SCOPES_READONLY, UUID_RE
from .auth import (
    _login_browser_pkce,
    _login_device_code,
    _probe_gui_oauth_compatibility,
    _require_config,
    _safe_unlink,
    _show_windows_popup,
    _sync_gui_oauth,
)
from .config import (
    _selected_account_key,
    auth_manifest_path,
    clear_store,
    config_path,
    die,
    effective_timezone,
    load_config,
    load_store,
    plugin_root,
    save_config,
    save_store,
    store_path,
)
from .graph import _endpoints, _http_json


def cmd_auth_setup(args: argparse.Namespace) -> None:
    cfg = load_config()
    prev_cid = (cfg.get("client_id") or "").strip()
    if args.client_id is not None:
        cfg["client_id"] = args.client_id.strip()
    if args.tenant:
        cfg["tenant"] = args.tenant.strip()
    if args.cloud:
        cfg["cloud"] = args.cloud
    if args.readonly:
        cfg["readonly"] = True
    elif args.readwrite:
        cfg["readonly"] = False
    if args.timezone:
        cfg["timezone"] = args.timezone

    as_json = bool(getattr(args, "json", False))
    new_cid = (cfg.get("client_id") or "").strip()
    if not new_cid:
        msg = (
            "Client ID is required before using Outlook.\n"
            "Run: outlook auth setup --client-id <YOUR_CLIENT_ID> --tenant consumers"
        )
        if not getattr(args, "no_popup", False):
            _show_windows_popup("Outlook Plugin: Client ID Required", msg)
        if as_json:
            print(json.dumps({"ok": False, "error": msg, "configured": False}, ensure_ascii=False))
            sys.exit(1)
        die(msg)
    if not UUID_RE.match(new_cid):
        msg = f"Invalid Client ID GUID: {new_cid}"
        if as_json:
            print(json.dumps({"ok": False, "error": msg}, ensure_ascii=False))
            sys.exit(1)
        die(msg)

    cid_changed = bool(prev_cid and prev_cid.lower() != new_cid.lower())
    cleared_accounts = False
    if getattr(args, "clear_accounts", False):
        cleared_accounts = clear_store()

    save_config(cfg)
    if getattr(args, "local_only", False):
        enabled, detail = _sync_gui_oauth(cfg, enable=False, show_popup=False, quiet=as_json)
        fallback_triggered = False
    else:
        enabled, detail = _sync_gui_oauth(
            cfg,
            enable=True,
            show_popup=not getattr(args, "no_popup", False),
            quiet=as_json,
        )
        fallback_triggered = not enabled

    if as_json:
        print(
            json.dumps(
                {
                    "ok": True,
                    "configured": True,
                    "client_id": new_cid,
                    "previous_client_id": prev_cid,
                    "client_id_changed": cid_changed,
                    "cleared_accounts": cleared_accounts,
                    "tenant": cfg["tenant"],
                    "cloud": cfg["cloud"],
                    "readonly": bool(cfg["readonly"]),
                    "timezone": effective_timezone(cfg),
                    "auth_mode": cfg.get("auth_mode", "single_user_fallback"),
                    "gui_oauth_active": auth_manifest_path().exists(),
                    "fallback_triggered": fallback_triggered,
                    "detail": detail,
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return

    print("Saved Outlook CLI configuration:")
    print(f"  Config:    {config_path()}")
    print(f"  Client ID: {cfg['client_id']}")
    print(f"  Tenant:    {cfg['tenant']}")
    print(f"  Cloud:     {cfg['cloud']}")
    print(f"  Mode:      {'Read-only' if cfg['readonly'] else 'Read-Write'}")
    print(f"  Timezone:  {effective_timezone(cfg)}")
    if enabled:
        print("Next step: open the Outlook plugin in Antigravity Plugins Manager to sign in and manage accounts.")
    else:
        print("Next step: run `outlook auth login` to sign in under single-user local fallback mode.")


def cmd_auth_clear_config(args: argparse.Namespace) -> None:
    cfg = load_config()
    cfg["client_id"] = ""
    cfg["gui_oauth"] = False
    cfg["auth_mode"] = "single_user_fallback"
    save_config(cfg)
    _safe_unlink(auth_manifest_path())
    cleared_accounts = False
    if not args.keep_accounts:
        cleared_accounts = clear_store()
    if args.json:
        print(json.dumps({"ok": True, "configured": False, "cleared_accounts": cleared_accounts}, ensure_ascii=False))
        return
    print("Cleared Outlook Client ID configuration" + (" and local credentials." if cleared_accounts else "."))


def cmd_auth_gui_oauth(args: argparse.Namespace) -> None:
    cfg = load_config()
    if getattr(args, "client_id", None):
        cfg["client_id"] = args.client_id.strip()
    if getattr(args, "tenant", None):
        cfg["tenant"] = args.tenant.strip()
    if getattr(args, "cloud", None):
        cfg["cloud"] = args.cloud
    as_json = bool(getattr(args, "json", False))
    if args.disable:
        enabled, detail = _sync_gui_oauth(cfg, enable=False, show_popup=False, quiet=as_json)
        if as_json:
            print(json.dumps({"ok": True, "active": enabled, "auth_mode": "single_user_fallback", "detail": detail}, ensure_ascii=False))
        return
    if args.enable:
        enabled, detail = _sync_gui_oauth(cfg, enable=True, show_popup=not args.no_popup, quiet=as_json)
        if as_json:
            print(
                json.dumps(
                    {
                        "ok": True,
                        "compatible": enabled,
                        "active": auth_manifest_path().exists(),
                        "fallback_triggered": not enabled,
                        "auth_mode": "gui_oauth" if enabled else "single_user_fallback",
                        "detail": detail,
                    },
                    ensure_ascii=False,
                )
            )
        return
    # Default: --check (probe without modifying files)
    ok, reason = _probe_gui_oauth_compatibility(cfg)
    active = auth_manifest_path().exists()
    cid = (cfg.get("client_id") or "").strip()
    if as_json:
        print(
            json.dumps(
                {
                    "compatible": ok,
                    "active": active,
                    "client_id": cid,
                    "tenant": cfg.get("tenant", "common"),
                    "cloud": cfg.get("cloud", "global"),
                    "recommended_mode": "gui_oauth" if ok else "single_user_fallback",
                    "detail": reason,
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return
    print(f"GUI OAuth compatible: {'YES' if ok else 'NO'}")
    print(f"GUI OAuth active:     {'YES (auth.json)' if active else 'NO (single-user local fallback mode)'}")
    print(f"Detail:               {reason}")


def cmd_ui(args: argparse.Namespace) -> None:
    server_script = plugin_root() / "sidecars" / "settings" / "server.py"
    if not server_script.is_file():
        die(f"Settings UI server not found: {server_script}")
    port = int(args.port)
    token = (os.environ.get("ANTIGRAVITY_SIDECAR_WEB_TOKEN") or "").strip() or secrets.token_urlsafe(32)
    url = f"http://127.0.0.1:{port}/?token={token}"
    env = dict(os.environ)
    env["OUTLOOK_UI_PORT"] = str(port)
    env["ANTIGRAVITY_SIDECAR_WEB_TOKEN"] = token
    print(f"Starting Outlook Settings UI at {url}...", flush=True)
    if not args.no_browser:
        try:
            webbrowser.open(url)
        except Exception:
            pass
    subprocess.run([sys.executable, str(server_script)], env=env, check=False)


def cmd_auth_login(args: argparse.Namespace) -> None:
    cfg = _require_config()
    if args.scopes:
        scopes = args.scopes.strip()
        if "offline_access" not in scopes.split():
            scopes = f"offline_access {scopes}"
    elif args.readonly or cfg.get("readonly"):
        scopes = " ".join(DEFAULT_SCOPES_READONLY)
    else:
        scopes = " ".join(DEFAULT_SCOPES_FULL)

    data = (
        _login_browser_pkce(cfg, scopes, args.port, args.no_browser)
        if args.flow == "browser"
        else _login_device_code(cfg, scopes, args.no_browser)
    )

    _, graph_base = _endpoints(cfg)
    p_status, me = _http_json(
        f"{graph_base}/me?$select=id,displayName,mail,userPrincipalName",
        headers={"Authorization": f"Bearer {data['access_token']}", "Accept": "application/json"},
    )
    if p_status != 200 or not isinstance(me, dict):
        die(f"Signed in, but failed to fetch /me profile (HTTP {p_status}): {me}")

    email = (me.get("mail") or me.get("userPrincipalName") or me.get("id") or "default").strip().lower()
    store = load_store()
    entry = {
        "email": email,
        "display_name": me.get("displayName") or "",
        "access_token": data["access_token"],
        "refresh_token": data.get("refresh_token", ""),
        "scope": data.get("scope", scopes),
        "expires_at": int(time.time()) + int(data.get("expires_in", 3600)),
    }
    if cfg.get("auth_mode") == "single_user_fallback":
        store["accounts"] = {email: entry}
    else:
        store["accounts"][email] = entry
    store["active"] = email
    save_store(store)
    print(f"Signed in to Outlook as: {me.get('displayName', '')} <{email}>")
    if cfg.get("auth_mode") == "single_user_fallback":
        print("Auth mode: Single-user local fallback (Device Code / local store)")
    print(f"Granted scopes: {store['accounts'][email]['scope']}")
    print(f"Credential store: {store_path()}")


def cmd_auth_status(args: argparse.Namespace) -> None:
    cfg = load_config()
    store_err = None
    store: dict[str, Any] = {"active": "", "accounts": {}}
    try:
        store = load_store()
    except Exception as e:
        store_err = str(e)

    accounts = [
        {
            "email": k,
            "display_name": v.get("display_name", ""),
            "active": k == store.get("active"),
            "has_refresh_token": bool(v.get("refresh_token")),
            "scopes": v.get("scope", ""),
        }
        for k, v in (store.get("accounts") or {}).items()
    ]
    env_token = bool((os.environ.get("OUTLOOK_ACCESS_TOKEN") or "").strip())
    gui_oauth_active = auth_manifest_path().exists()
    obj = {
        "configured": bool(cfg.get("client_id")) or env_token,
        "managed_token": env_token,
        "gui_oauth_active": gui_oauth_active,
        "client_id": cfg.get("client_id", ""),
        "tenant": cfg.get("tenant", "common"),
        "cloud": cfg.get("cloud", "global"),
        "readonly": bool(cfg.get("readonly", False)),
        "timezone": effective_timezone(cfg),
        "signed_in": bool(accounts) or env_token,
        "active_account": store.get("active", ""),
        "accounts": accounts,
        "store_error": store_err,
    }
    if args.json:
        print(json.dumps(obj, ensure_ascii=False, indent=2))
        return
    if env_token:
        print("Managed OAuth: ACTIVE (token injected by Antigravity Plugins Manager)")
    if not obj["configured"]:
        print("Status: Client ID required")
        print("Run: outlook auth setup --client-id <YOUR_CLIENT_ID> --tenant consumers")
        print("Then: outlook auth login")
        return
    if obj["client_id"]:
        print(f"Client ID: {obj['client_id']} | Tenant: {obj['tenant']} | Cloud: {obj['cloud']}")
    print(f"Mode:      {'Read-only' if obj['readonly'] else 'Read-Write'} | Timezone: {obj['timezone']}")
    print(f"Auth mode: {'GUI multi-account OAuth' if gui_oauth_active else 'Single-user local fallback'}")
    if store_err and not env_token:
        print(f"Sign-in:   ERROR ({store_err})")
    elif accounts:
        for a in accounts:
            star = "* " if a["active"] else "  "
            print(f"{star}{a['display_name']} <{a['email']}> (refresh: {'yes' if a['has_refresh_token'] else 'no'})")
    elif not env_token:
        print("Sign-in:   NOT SIGNED IN (sign in via Plugins Manager or run `outlook auth login`)")


def cmd_auth_select(args: argparse.Namespace) -> None:
    store = load_store()
    key = _selected_account_key(store, args.account)
    store["active"] = key
    save_store(store)
    print(f"Active Outlook account set to: {key}")


def cmd_auth_logout(args: argparse.Namespace) -> None:
    if args.account:
        store = load_store()
        if not store.get("accounts"):
            print("No local Outlook credentials stored.")
            return
        key = _selected_account_key(store, args.account)
        store["accounts"].pop(key, None)
        if store.get("active") == key:
            store["active"] = next(iter(store["accounts"].keys()), "")
        if store["accounts"]:
            save_store(store)
        else:
            clear_store()
        print(f"Removed credentials for {key}.")
    else:
        if clear_store():
            print("Removed all local Outlook credentials.")
        else:
            print("No local Outlook credentials stored.")
