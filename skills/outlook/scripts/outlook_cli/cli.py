"""Argument parser and main CLI dispatcher for outlook_cli."""

from __future__ import annotations

import argparse

from . import VERSION
from .commands_auth import (
    cmd_auth_clear_config,
    cmd_auth_gui_oauth,
    cmd_auth_login,
    cmd_auth_logout,
    cmd_auth_select,
    cmd_auth_setup,
    cmd_auth_status,
    cmd_ui,
)
from .commands_mutate import (
    cmd_mu_create_contact,
    cmd_mu_create_draft,
    cmd_mu_create_event,
    cmd_mu_create_folder,
    cmd_mu_delete_draft,
    cmd_mu_flag,
    cmd_mu_forward_draft,
    cmd_mu_mark,
    cmd_mu_move_or_copy,
    cmd_mu_reply_draft,
    cmd_mu_respond_event,
    cmd_mu_send,
    cmd_mu_send_draft,
    cmd_mu_update_draft,
    cmd_mu_update_event,
)
from .commands_read import (
    cmd_ro_attachments,
    cmd_ro_calendar,
    cmd_ro_calendars,
    cmd_ro_categories,
    cmd_ro_contacts,
    cmd_ro_download_attachment,
    cmd_ro_drafts,
    cmd_ro_folders,
    cmd_ro_get,
    cmd_ro_get_event,
    cmd_ro_graph,
    cmd_ro_list,
    cmd_ro_me,
    cmd_ro_read,
    cmd_ro_rules,
    cmd_ro_search,
    cmd_ro_thread,
)
from .config import ensure_utf8_stdio


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="outlook", description="Standalone Microsoft Graph CLI for Outlook (no MCP)")
    p.add_argument("--version", action="version", version=f"outlook-cli {VERSION}")
    p.add_argument("--account", help="Override active signed-in email account")
    sub = p.add_subparsers(dest="group", required=True)

    # auth
    p_auth = sub.add_parser("auth", help="Configure Client ID and manage Outlook sign-in")
    s_auth = p_auth.add_subparsers(dest="action", required=True)

    pa_setup = s_auth.add_parser("setup", help="Save your Microsoft Entra Application (client) ID and defaults")
    pa_setup.add_argument("--client-id", help="Your Microsoft Entra Application (client) ID")
    pa_setup.add_argument("--tenant", help="Tenant: common, consumers (personal), organizations, or tenant GUID")
    pa_setup.add_argument("--cloud", choices=["global", "china", "gcc-high"])
    pa_setup.add_argument("--readonly", action="store_true", help="Hard-lock CLI to read-only mode")
    pa_setup.add_argument("--readwrite", action="store_true", help="Enable read/write mode")
    pa_setup.add_argument("--timezone", help="Default timezone (e.g. Asia/Shanghai or auto)")
    pa_setup.add_argument("--gui-oauth", action="store_true", help="Probe URL/Client ID and enable Antigravity GUI OAuth if compatible")
    pa_setup.add_argument("--local-only", action="store_true", help="Disable auth.json and use single-user local DPAPI mode")
    pa_setup.add_argument("--clear-accounts", action="store_true", help="Clear existing cached credentials when switching Client ID")
    pa_setup.add_argument("--no-popup", action="store_true", help="Suppress Windows popup dialog on GUI OAuth fallback")
    pa_setup.add_argument("--json", action="store_true", help="Output structured JSON")
    pa_setup.set_defaults(func=cmd_auth_setup)

    pa_clear = s_auth.add_parser("clear-config", help="Clear stored Client ID and reset configuration")
    pa_clear.add_argument("--keep-accounts", action="store_true", help="Keep local encrypted tokens while clearing Client ID")
    pa_clear.add_argument("--json", action="store_true")
    pa_clear.set_defaults(func=cmd_auth_clear_config)

    pa_gui = s_auth.add_parser("gui-oauth", help="Check, enable (with popup fallback), or disable Antigravity GUI multi-account OAuth")
    pa_gui.add_argument("--enable", action="store_true", help="Probe compatibility; write auth.json if compatible, or fallback to single-user mode")
    pa_gui.add_argument("--disable", action="store_true", help="Disable auth.json and use single-user local mode")
    pa_gui.add_argument("--check", action="store_true", help="Check whether URL & Client ID support GUI OAuth (127.0.0.1 callback)")
    pa_gui.add_argument("--client-id", help="Optional candidate Client ID to probe without saving")
    pa_gui.add_argument("--tenant", help="Optional candidate tenant to probe without saving")
    pa_gui.add_argument("--cloud", choices=["global", "china", "gcc-high"], help="Optional candidate cloud to probe")
    pa_gui.add_argument("--no-popup", action="store_true", help="Suppress Windows popup dialog when falling back")
    pa_gui.add_argument("--json", action="store_true")
    pa_gui.set_defaults(func=cmd_auth_gui_oauth)

    p_ui = sub.add_parser("ui", help="Launch the standalone Outlook Settings Web UI in your browser")
    p_ui.add_argument("--port", type=int, default=18420)
    p_ui.add_argument("--no-browser", action="store_true")
    p_ui.set_defaults(func=cmd_ui)

    pa_login = s_auth.add_parser("login", help="Sign in to Microsoft Outlook via OAuth2")
    pa_login.add_argument("--readonly", action="store_true")
    pa_login.add_argument("--flow", choices=["device", "browser"], default="device")
    pa_login.add_argument("--port", type=int, default=8400)
    pa_login.add_argument("--scopes", help="Custom space-separated Graph scopes")
    pa_login.add_argument("--no-browser", action="store_true")
    pa_login.set_defaults(func=cmd_auth_login)

    pa_status = s_auth.add_parser("status", help="Show config and sign-in status")
    pa_status.add_argument("--json", action="store_true")
    pa_status.set_defaults(func=cmd_auth_status)

    pa_select = s_auth.add_parser("select", help="Switch active signed-in Outlook account")
    pa_select.add_argument("account")
    pa_select.set_defaults(func=cmd_auth_select)

    pa_logout = s_auth.add_parser("logout", help="Remove local encrypted credentials")
    pa_logout.add_argument("--account", help="Optional single account email to remove")
    pa_logout.set_defaults(func=cmd_auth_logout)

    # readonly
    p_ro = sub.add_parser("readonly", help="Safe read-only Outlook queries (never modifies cloud state)")
    s_ro = p_ro.add_subparsers(dest="action", required=True)

    pr_me = s_ro.add_parser("me", help="Show signed-in user profile")
    pr_me.add_argument("--json", action="store_true")
    pr_me.set_defaults(func=cmd_ro_me)

    pr_folders = s_ro.add_parser("folders", help="List mail folders")
    pr_folders.add_argument("--parent", help="Optional parent folder name or ID")
    pr_folders.add_argument("--hidden", action="store_true")
    pr_folders.add_argument("--max", type=int, default=50)
    pr_folders.add_argument("--json", action="store_true")
    pr_folders.add_argument("--toon", action="store_true")
    pr_folders.set_defaults(func=cmd_ro_folders)

    pr_list = s_ro.add_parser("list", help="List recent emails in a folder")
    pr_list.add_argument("--folder", default="inbox")
    pr_list.add_argument("--unread", action="store_true")
    pr_list.add_argument("--from", dest="from_addr")
    pr_list.add_argument("--filter", help="Optional OData $filter expression")
    pr_list.add_argument("--max", type=int, default=10)
    pr_list.add_argument("--skip", type=int, default=0)
    pr_list.add_argument("--all-pages", action="store_true")
    pr_list.add_argument("--json", action="store_true")
    pr_list.add_argument("--toon", action="store_true")
    pr_list.set_defaults(func=cmd_ro_list)

    pr_search = s_ro.add_parser("search", help="Search emails with KQL across mailbox or folder")
    pr_search.add_argument("query")
    pr_search.add_argument("--folder")
    pr_search.add_argument("--unread", action="store_true")
    pr_search.add_argument("--from", dest="from_addr")
    pr_search.add_argument("--max", type=int, default=10)
    pr_search.add_argument("--all-pages", action="store_true")
    pr_search.add_argument("--json", action="store_true")
    pr_search.add_argument("--toon", action="store_true")
    pr_search.set_defaults(func=cmd_ro_search)

    pr_read = s_ro.add_parser("read", help="Read emails as clean stripped plain text in one call")
    pr_read.add_argument("query", nargs="?", default=None)
    pr_read.add_argument("--ids", help="Comma-separated message IDs (max 20)")
    pr_read.add_argument("--folder", default=None)
    pr_read.add_argument("--unread", action="store_true")
    pr_read.add_argument("--from", dest="from_addr")
    pr_read.add_argument("--filter", help="Optional OData $filter expression")
    pr_read.add_argument("--max", type=int, default=5)
    pr_read.add_argument("--max-chars", type=int, default=8000)
    pr_read.set_defaults(func=cmd_ro_read)

    pr_get = s_ro.add_parser("get", help="Get full message details and attachment list by ID")
    pr_get.add_argument("message_id")
    pr_get.add_argument("--max-chars", type=int, default=16000)
    pr_get.add_argument("--json", action="store_true")
    pr_get.set_defaults(func=cmd_ro_get)

    pr_thread = s_ro.add_parser("thread", help="Read all messages in a conversation thread chronologically")
    pr_thread.add_argument("conversation_id")
    pr_thread.add_argument("--max", type=int, default=20)
    pr_thread.add_argument("--max-chars", type=int, default=8000)
    pr_thread.add_argument("--json", action="store_true")
    pr_thread.set_defaults(func=cmd_ro_thread)

    pr_drafts = s_ro.add_parser("drafts", help="List draft messages")
    pr_drafts.add_argument("--max", type=int, default=10)
    pr_drafts.add_argument("--json", action="store_true")
    pr_drafts.add_argument("--toon", action="store_true")
    pr_drafts.set_defaults(func=cmd_ro_drafts)

    pr_atts = s_ro.add_parser("attachments", help="List attachments on a message")
    pr_atts.add_argument("message_id")
    pr_atts.add_argument("--json", action="store_true")
    pr_atts.set_defaults(func=cmd_ro_attachments)

    pr_dl = s_ro.add_parser("download-attachment", help="Download a file attachment")
    pr_dl.add_argument("message_id")
    pr_dl.add_argument("attachment_id")
    pr_dl.add_argument("output_path")
    pr_dl.set_defaults(func=cmd_ro_download_attachment)

    pr_rules = s_ro.add_parser("rules", help="List inbox message rules")
    pr_rules.add_argument("--folder", default="inbox")
    pr_rules.add_argument("--json", action="store_true")
    pr_rules.set_defaults(func=cmd_ro_rules)

    pr_cats = s_ro.add_parser("categories", help="List Outlook master categories")
    pr_cats.add_argument("--json", action="store_true")
    pr_cats.set_defaults(func=cmd_ro_categories)

    pr_cals = s_ro.add_parser("calendars", help="List available calendars")
    pr_cals.add_argument("--max", type=int, default=20)
    pr_cals.add_argument("--json", action="store_true")
    pr_cals.set_defaults(func=cmd_ro_calendars)

    pr_cal = s_ro.add_parser("calendar", help="View upcoming calendar events (recurring expanded)")
    pr_cal.add_argument("--days", type=int, default=7)
    pr_cal.add_argument("--start")
    pr_cal.add_argument("--end")
    pr_cal.add_argument("--calendar-id")
    pr_cal.add_argument("--timezone")
    pr_cal.add_argument("--max", type=int, default=30)
    pr_cal.add_argument("--json", action="store_true")
    pr_cal.add_argument("--toon", action="store_true")
    pr_cal.set_defaults(func=cmd_ro_calendar)

    pr_gev = s_ro.add_parser("get-event", help="Get full details of a calendar event")
    pr_gev.add_argument("event_id")
    pr_gev.add_argument("--timezone")
    pr_gev.add_argument("--json", action="store_true")
    pr_gev.set_defaults(func=cmd_ro_get_event)

    pr_contacts = s_ro.add_parser("contacts", help="List or search contacts")
    pr_contacts.add_argument("--search")
    pr_contacts.add_argument("--max", type=int, default=20)
    pr_contacts.add_argument("--json", action="store_true")
    pr_contacts.add_argument("--toon", action="store_true")
    pr_contacts.set_defaults(func=cmd_ro_contacts)

    pr_graph = s_ro.add_parser("graph", help="Raw read-only GET query against Microsoft Graph v1.0")
    pr_graph.add_argument("path", help="Relative Graph path, e.g. /me/mailboxSettings")
    pr_graph.add_argument("--param", action="append", help="Query parameter KEY=VALUE (repeatable)")
    pr_graph.set_defaults(func=cmd_ro_graph)

    # mutate (shared --dry-run on every mutating subcommand)
    dry_run_parent = argparse.ArgumentParser(add_help=False)
    dry_run_parent.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate arguments and print the Graph API request without making any network call",
    )

    p_mu = sub.add_parser("mutate", help="State-changing Outlook operations")
    s_mu = p_mu.add_subparsers(dest="action", required=True)

    pm_draft = s_mu.add_parser("create-draft", parents=[dry_run_parent], help="Create a new email draft")
    pm_draft.add_argument("--to", required=True)
    pm_draft.add_argument("--cc")
    pm_draft.add_argument("--bcc")
    pm_draft.add_argument("--subject", required=True)
    pm_draft.add_argument("--body")
    pm_draft.add_argument("--body-file")
    pm_draft.add_argument("--md", action="store_true")
    pm_draft.add_argument("--html", action="store_true")
    pm_draft.add_argument("--file", action="append")
    pm_draft.set_defaults(func=cmd_mu_create_draft)

    pm_udraft = s_mu.add_parser("update-draft", parents=[dry_run_parent], help="Update an existing email draft")
    pm_udraft.add_argument("draft_id")
    pm_udraft.add_argument("--to")
    pm_udraft.add_argument("--cc")
    pm_udraft.add_argument("--bcc")
    pm_udraft.add_argument("--subject")
    pm_udraft.add_argument("--body")
    pm_udraft.add_argument("--body-file")
    pm_udraft.add_argument("--md", action="store_true")
    pm_udraft.add_argument("--html", action="store_true")
    pm_udraft.set_defaults(func=cmd_mu_update_draft)

    pm_rdraft = s_mu.add_parser("reply-draft", parents=[dry_run_parent], help="Create a reply draft (does not send)")
    pm_rdraft.add_argument("message_id")
    pm_rdraft.add_argument("--all", action="store_true")
    pm_rdraft.add_argument("--to")
    pm_rdraft.add_argument("--cc")
    pm_rdraft.add_argument("--body")
    pm_rdraft.add_argument("--body-file")
    pm_rdraft.add_argument("--md", action="store_true")
    pm_rdraft.add_argument("--html", action="store_true")
    pm_rdraft.set_defaults(func=cmd_mu_reply_draft)

    pm_fdraft = s_mu.add_parser("forward-draft", parents=[dry_run_parent], help="Create a forward draft (does not send)")
    pm_fdraft.add_argument("message_id")
    pm_fdraft.add_argument("--to", required=True)
    pm_fdraft.add_argument("--body")
    pm_fdraft.add_argument("--body-file")
    pm_fdraft.add_argument("--md", action="store_true")
    pm_fdraft.add_argument("--html", action="store_true")
    pm_fdraft.set_defaults(func=cmd_mu_forward_draft)

    pm_send = s_mu.add_parser("send", parents=[dry_run_parent], help="Send an email (always confirm with user first)")
    pm_send.add_argument("--to", required=True)
    pm_send.add_argument("--cc")
    pm_send.add_argument("--bcc")
    pm_send.add_argument("--subject", required=True)
    pm_send.add_argument("--body")
    pm_send.add_argument("--body-file")
    pm_send.add_argument("--md", action="store_true")
    pm_send.add_argument("--html", action="store_true")
    pm_send.add_argument("--file", action="append")
    pm_send.set_defaults(func=cmd_mu_send)

    pm_sdraft = s_mu.add_parser("send-draft", parents=[dry_run_parent], help="Send an existing draft (always confirm with user first)")
    pm_sdraft.add_argument("draft_id")
    pm_sdraft.set_defaults(func=cmd_mu_send_draft)

    pm_mread = s_mu.add_parser("mark-read", parents=[dry_run_parent], help="Mark a message as read")
    pm_mread.add_argument("message_id")
    pm_mread.set_defaults(func=lambda a: cmd_mu_mark(a, True))

    pm_munread = s_mu.add_parser("mark-unread", parents=[dry_run_parent], help="Mark a message as unread")
    pm_munread.add_argument("message_id")
    pm_munread.set_defaults(func=lambda a: cmd_mu_mark(a, False))

    pm_flag = s_mu.add_parser("flag", parents=[dry_run_parent], help="Flag, complete, or clear flag on a message")
    pm_flag.add_argument("message_id")
    pm_flag.add_argument("--complete", action="store_true")
    pm_flag.add_argument("--clear", action="store_true")
    pm_flag.set_defaults(func=cmd_mu_flag)

    pm_move = s_mu.add_parser("move", parents=[dry_run_parent], help="Move a message to another folder")
    pm_move.add_argument("message_id")
    pm_move.add_argument("--folder", required=True)
    pm_move.set_defaults(func=lambda a: cmd_mu_move_or_copy(a, "move"))

    pm_copy = s_mu.add_parser("copy", parents=[dry_run_parent], help="Copy a message to another folder")
    pm_copy.add_argument("message_id")
    pm_copy.add_argument("--folder", required=True)
    pm_copy.set_defaults(func=lambda a: cmd_mu_move_or_copy(a, "copy"))

    pm_ddraft = s_mu.add_parser("delete-draft", parents=[dry_run_parent], help="Delete a draft permanently")
    pm_ddraft.add_argument("draft_id")
    pm_ddraft.set_defaults(func=cmd_mu_delete_draft)

    pm_cfolder = s_mu.add_parser("create-folder", parents=[dry_run_parent], help="Create a new mail folder")
    pm_cfolder.add_argument("name")
    pm_cfolder.add_argument("--parent")
    pm_cfolder.set_defaults(func=cmd_mu_create_folder)

    pm_cevent = s_mu.add_parser("create-event", parents=[dry_run_parent], help="Create a calendar event")
    pm_cevent.add_argument("--subject", required=True)
    pm_cevent.add_argument("--start", required=True)
    pm_cevent.add_argument("--end", required=True)
    pm_cevent.add_argument("--timezone")
    pm_cevent.add_argument("--location")
    pm_cevent.add_argument("--attendees")
    pm_cevent.add_argument("--online", action="store_true")
    pm_cevent.add_argument("--body")
    pm_cevent.add_argument("--body-file")
    pm_cevent.add_argument("--md", action="store_true")
    pm_cevent.add_argument("--html", action="store_true")
    pm_cevent.set_defaults(func=cmd_mu_create_event)

    pm_uevent = s_mu.add_parser("update-event", parents=[dry_run_parent], help="Update an existing calendar event")
    pm_uevent.add_argument("event_id")
    pm_uevent.add_argument("--subject")
    pm_uevent.add_argument("--start")
    pm_uevent.add_argument("--end")
    pm_uevent.add_argument("--timezone")
    pm_uevent.add_argument("--location")
    pm_uevent.add_argument("--body")
    pm_uevent.add_argument("--body-file")
    pm_uevent.add_argument("--md", action="store_true")
    pm_uevent.add_argument("--html", action="store_true")
    pm_uevent.set_defaults(func=cmd_mu_update_event)

    pm_rev = s_mu.add_parser("respond-event", parents=[dry_run_parent], help="Accept, tentatively accept, or decline a calendar invite")
    pm_rev.add_argument("event_id")
    pm_rev.add_argument("--response", choices=["accept", "tentative", "decline"], required=True)
    pm_rev.add_argument("--comment")
    pm_rev.add_argument("--no-notify", action="store_true")
    pm_rev.set_defaults(func=cmd_mu_respond_event)

    pm_ccontact = s_mu.add_parser("create-contact", parents=[dry_run_parent], help="Create a new Outlook contact")
    pm_ccontact.add_argument("--given-name", required=True)
    pm_ccontact.add_argument("--surname")
    pm_ccontact.add_argument("--email")
    pm_ccontact.add_argument("--phone")
    pm_ccontact.add_argument("--company")
    pm_ccontact.set_defaults(func=cmd_mu_create_contact)

    return p


def main(argv: list[str] | None = None) -> None:
    ensure_utf8_stdio()
    parser = build_parser()
    args = parser.parse_args(argv)
    args.func(args)
