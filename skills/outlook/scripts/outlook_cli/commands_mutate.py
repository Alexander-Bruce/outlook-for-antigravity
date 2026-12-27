"""State-changing Outlook commands with universal --dry-run and large-attachment upload sessions."""

from __future__ import annotations

import argparse
import html
import json
import os
import re
import urllib.parse
from pathlib import Path
from typing import Any

from .auth import _require_config
from .config import die, effective_timezone
from .formatters import (
    _fmt_addr_list,
    _parse_recipients,
    _read_body_args,
    _resolve_folder,
)
from .graph import _endpoints, graph_request, split_attachments, upload_large_attachment


def _guard_mutate(cfg: dict[str, Any], *, outbound_send: bool = False) -> None:
    if cfg.get("readonly"):
        die("Outlook CLI is locked in read-only mode. Run `outlook auth setup --client-id <ID> --readwrite` first.")
    if outbound_send and os.environ.get("AGY_UNATTENDED"):
        die("Outbound sending is blocked while AGY_UNATTENDED is set. Create a draft instead.")


def _sanitize_dry_run_obj(obj: Any) -> Any:
    if isinstance(obj, dict):
        out: dict[str, Any] = {}
        for k, v in obj.items():
            if k == "contentBytes" and isinstance(v, str):
                out[k] = f"<base64 omitted, {len(v)} chars>"
            else:
                out[k] = _sanitize_dry_run_obj(v)
        return out
    if isinstance(obj, list):
        return [_sanitize_dry_run_obj(x) for x in obj]
    return obj


def _emit_dry_run(
    cfg: dict[str, Any],
    method: str,
    path: str,
    payload: Any = None,
    *,
    extra_steps: list[dict[str, Any]] | None = None,
) -> None:
    _, graph_base = _endpoints(cfg)
    url = path if path.startswith("https://") else f"{graph_base}{path}"
    plan: dict[str, Any] = {
        "dry_run": True,
        "method": method,
        "url": url,
    }
    if payload is not None:
        plan["body"] = _sanitize_dry_run_obj(payload)
    if extra_steps:
        plan["follow_up_steps"] = _sanitize_dry_run_obj(extra_steps)
    print("DRY RUN — nothing was sent or modified:")
    print(json.dumps(plan, ensure_ascii=False, indent=2))


def _large_attachment_steps(large_files: list[Path], *, send_after: bool = False) -> list[dict[str, Any]]:
    steps: list[dict[str, Any]] = [
        {
            "method": "POST + PUT (chunked)",
            "path": "/me/messages/{draft_id}/attachments/createUploadSession",
            "file": p.name,
            "size_bytes": p.stat().st_size,
        }
        for p in large_files
    ]
    if send_after:
        steps.append({"method": "POST", "path": "/me/messages/{draft_id}/send"})
    return steps


def cmd_mu_create_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    ctype, content = _read_body_args(args)
    payload: dict[str, Any] = {
        "subject": args.subject,
        "body": {"contentType": ctype, "content": content},
        "toRecipients": _parse_recipients(args.to),
    }
    if args.cc:
        payload["ccRecipients"] = _parse_recipients(args.cc)
    if args.bcc:
        payload["bccRecipients"] = _parse_recipients(args.bcc)
    inline_atts, large_atts = split_attachments(args.file)
    if inline_atts:
        payload["attachments"] = inline_atts
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "POST", "/me/messages", payload, extra_steps=_large_attachment_steps(large_atts) or None)
        return
    res = graph_request(cfg, "/me/messages", method="POST", json_body=payload, account=args.account)
    draft_id = res.get("id", "")
    for large_path in large_atts:
        upload_large_attachment(cfg, draft_id, large_path, account=args.account)
    print("Draft created successfully.")
    print(f"  Draft ID: {draft_id}")
    print(f"  Subject:  {res.get('subject', '')}")
    print(f"  To:       {_fmt_addr_list(res.get('toRecipients'))}")
    if large_atts:
        print(f"  Uploaded large attachments: {', '.join(p.name for p in large_atts)}")


def cmd_mu_update_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    payload: dict[str, Any] = {}
    if args.subject is not None:
        payload["subject"] = args.subject
    if args.to is not None:
        payload["toRecipients"] = _parse_recipients(args.to)
    if args.cc is not None:
        payload["ccRecipients"] = _parse_recipients(args.cc)
    if args.bcc is not None:
        payload["bccRecipients"] = _parse_recipients(args.bcc)
    if args.body is not None or args.body_file:
        ctype, content = _read_body_args(args)
        payload["body"] = {"contentType": ctype, "content": content}
    if not payload:
        die("Nothing to update. Pass at least one of --subject, --to, --cc, --bcc, --body, or --body-file.")
    did = urllib.parse.quote(args.draft_id, safe="")
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "PATCH", f"/me/messages/{did}", payload)
        return
    res = graph_request(cfg, f"/me/messages/{did}", method="PATCH", json_body=payload, account=args.account)
    print(f"Draft updated: {res.get('id', args.draft_id)} (Subject: {res.get('subject', '')})")


def cmd_mu_reply_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    ctype, content = _read_body_args(args)
    mid = urllib.parse.quote(args.message_id, safe="")
    endpoint = "createReplyAll" if args.all else "createReply"
    if getattr(args, "dry_run", False):
        patch_preview: dict[str, Any] = {"body": {"contentType": ctype, "content": content}}
        if args.to:
            patch_preview["toRecipients"] = _parse_recipients(args.to)
        if args.cc:
            patch_preview["ccRecipients"] = _parse_recipients(args.cc)
        _emit_dry_run(
            cfg,
            "POST",
            f"/me/messages/{mid}/{endpoint}",
            {},
            extra_steps=[{"method": "PATCH", "path": "/me/messages/{draft_id}", "body": patch_preview}],
        )
        return
    draft = graph_request(cfg, f"/me/messages/{mid}/{endpoint}", method="POST", json_body={}, account=args.account)
    draft_id = draft.get("id")
    if not draft_id:
        die("Failed to create reply draft.")
    existing = (draft.get("body") or {}).get("content") or ""
    existing_type = ((draft.get("body") or {}).get("contentType") or "HTML").upper()
    if ctype == "HTML" or existing_type == "HTML":
        prefix = content if ctype == "HTML" else html.escape(content).replace("\n", "<br>")
        patch_body = {"contentType": "HTML", "content": f"<div>{prefix}</div><br>{existing}"}
    else:
        patch_body = {"contentType": "Text", "content": f"{content}\n\n{existing}"}
    patch: dict[str, Any] = {"body": patch_body}
    if args.to:
        patch["toRecipients"] = _parse_recipients(args.to)
    if args.cc:
        patch["ccRecipients"] = _parse_recipients(args.cc)
    did = urllib.parse.quote(draft_id, safe="")
    updated = graph_request(cfg, f"/me/messages/{did}", method="PATCH", json_body=patch, account=args.account)
    print("Reply draft created successfully.")
    print(f"  Draft ID: {updated.get('id', draft_id)}")
    print(f"  Subject:  {updated.get('subject', '')}")
    print(f"  To:       {_fmt_addr_list(updated.get('toRecipients'))}")


def cmd_mu_forward_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    mid = urllib.parse.quote(args.message_id, safe="")
    has_body = args.body is not None or bool(args.body_file)
    body_pair = _read_body_args(args) if has_body else None
    if getattr(args, "dry_run", False):
        patch_preview: dict[str, Any] = {"toRecipients": _parse_recipients(args.to)}
        if body_pair:
            patch_preview["body"] = {"contentType": body_pair[0], "content": body_pair[1]}
        _emit_dry_run(
            cfg,
            "POST",
            f"/me/messages/{mid}/createForward",
            {},
            extra_steps=[{"method": "PATCH", "path": "/me/messages/{draft_id}", "body": patch_preview}],
        )
        return
    draft = graph_request(cfg, f"/me/messages/{mid}/createForward", method="POST", json_body={}, account=args.account)
    draft_id = draft.get("id")
    if not draft_id:
        die("Failed to create forward draft.")
    patch: dict[str, Any] = {"toRecipients": _parse_recipients(args.to)}
    if body_pair:
        ctype, content = body_pair
        existing = (draft.get("body") or {}).get("content") or ""
        prefix = content if ctype == "HTML" else html.escape(content).replace("\n", "<br>")
        patch["body"] = {"contentType": "HTML", "content": f"<div>{prefix}</div><br>{existing}"}
    did = urllib.parse.quote(draft_id, safe="")
    updated = graph_request(cfg, f"/me/messages/{did}", method="PATCH", json_body=patch, account=args.account)
    print("Forward draft created successfully.")
    print(f"  Draft ID: {updated.get('id', draft_id)}")
    print(f"  Subject:  {updated.get('subject', '')}")
    print(f"  To:       {_fmt_addr_list(updated.get('toRecipients'))}")


def cmd_mu_send(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=True)
    ctype, content = _read_body_args(args)
    message: dict[str, Any] = {
        "subject": args.subject,
        "body": {"contentType": ctype, "content": content},
        "toRecipients": _parse_recipients(args.to),
    }
    if args.cc:
        message["ccRecipients"] = _parse_recipients(args.cc)
    if args.bcc:
        message["bccRecipients"] = _parse_recipients(args.bcc)
    inline_atts, large_atts = split_attachments(args.file)
    if inline_atts:
        message["attachments"] = inline_atts

    if large_atts:
        # Graph `/me/sendMail` caps payload at 3 MB; large attachments require draft -> uploadSession -> send.
        if getattr(args, "dry_run", False):
            _emit_dry_run(
                cfg,
                "POST",
                "/me/messages",
                message,
                extra_steps=_large_attachment_steps(large_atts, send_after=True),
            )
            return
        draft = graph_request(cfg, "/me/messages", method="POST", json_body=message, account=args.account)
        draft_id = draft.get("id")
        if not draft_id:
            die("Failed to create draft for large-attachment send.")
        for large_path in large_atts:
            upload_large_attachment(cfg, draft_id, large_path, account=args.account)
        did = urllib.parse.quote(draft_id, safe="")
        graph_request(cfg, f"/me/messages/{did}/send", method="POST", account=args.account)
        print(
            f"Email sent to {args.to} (Subject: {args.subject}; uploaded large attachments: "
            f"{', '.join(p.name for p in large_atts)})."
        )
        return

    send_payload = {"message": message, "saveToSentItems": True}
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "POST", "/me/sendMail", send_payload)
        return
    graph_request(cfg, "/me/sendMail", method="POST", json_body=send_payload, account=args.account)
    print(f"Email sent to {args.to} (Subject: {args.subject}).")


def cmd_mu_send_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=True)
    did = urllib.parse.quote(args.draft_id, safe="")
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "POST", f"/me/messages/{did}/send")
        return
    graph_request(cfg, f"/me/messages/{did}/send", method="POST", account=args.account)
    print(f"Draft {args.draft_id} sent successfully.")


def cmd_mu_mark(args: argparse.Namespace, is_read: bool) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    mid = urllib.parse.quote(args.message_id, safe="")
    payload = {"isRead": is_read}
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "PATCH", f"/me/messages/{mid}", payload)
        return
    graph_request(cfg, f"/me/messages/{mid}", method="PATCH", json_body=payload, account=args.account)
    print(f"Marked message as {'read' if is_read else 'unread'}.")


def cmd_mu_flag(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    mid = urllib.parse.quote(args.message_id, safe="")
    status = "complete" if args.complete else ("notFlagged" if args.clear else "flagged")
    payload = {"flag": {"flagStatus": status}}
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "PATCH", f"/me/messages/{mid}", payload)
        return
    graph_request(cfg, f"/me/messages/{mid}", method="PATCH", json_body=payload, account=args.account)
    print(f"Updated message flag status to '{status}'.")


def cmd_mu_move_or_copy(args: argparse.Namespace, action: str) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    mid = urllib.parse.quote(args.message_id, safe="")
    dest = _resolve_folder(args.folder)
    payload = {"destinationId": dest}
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "POST", f"/me/messages/{mid}/{action}", payload)
        return
    res = graph_request(cfg, f"/me/messages/{mid}/{action}", method="POST", json_body=payload, account=args.account)
    print(f"{action.capitalize()}d message to '{dest}'. New ID: {res.get('id', '')}")


def cmd_mu_delete_draft(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    did = urllib.parse.quote(args.draft_id, safe="")
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "DELETE", f"/me/messages/{did}")
        return
    graph_request(cfg, f"/me/messages/{did}", method="DELETE", account=args.account)
    print(f"Deleted draft {args.draft_id}.")


def cmd_mu_create_folder(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    if args.parent:
        pid = urllib.parse.quote(_resolve_folder(args.parent), safe="")
        path = f"/me/mailFolders/{pid}/childFolders"
    else:
        path = "/me/mailFolders"
    payload = {"displayName": args.name}
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "POST", path, payload)
        return
    res = graph_request(cfg, path, method="POST", json_body=payload, account=args.account)
    print(f"Created folder '{res.get('displayName')}' [ID: {res.get('id')}]")


def cmd_mu_create_event(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=bool(args.attendees))
    tz = effective_timezone(cfg, args.timezone)
    payload: dict[str, Any] = {
        "subject": args.subject,
        "start": {"dateTime": args.start, "timeZone": tz},
        "end": {"dateTime": args.end, "timeZone": tz},
    }
    if args.location:
        payload["location"] = {"displayName": args.location}
    if args.attendees:
        payload["attendees"] = [
            {"emailAddress": {"address": a.strip()}, "type": "required"}
            for a in re.split(r"[,;]", args.attendees)
            if a.strip()
        ]
    if args.online:
        payload["isOnlineMeeting"] = True
    if args.body is not None or args.body_file:
        ctype, content = _read_body_args(args)
        payload["body"] = {"contentType": ctype, "content": content}
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "POST", "/me/events", payload)
        return
    res = graph_request(cfg, "/me/events", method="POST", json_body=payload, account=args.account)
    print(f"Created calendar event '{res.get('subject')}' [ID: {res.get('id')}]")


def cmd_mu_update_event(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    tz = effective_timezone(cfg, args.timezone)
    payload: dict[str, Any] = {}
    if args.subject is not None:
        payload["subject"] = args.subject
    if args.start:
        payload["start"] = {"dateTime": args.start, "timeZone": tz}
    if args.end:
        payload["end"] = {"dateTime": args.end, "timeZone": tz}
    if args.location is not None:
        payload["location"] = {"displayName": args.location}
    if args.body is not None or args.body_file:
        ctype, content = _read_body_args(args)
        payload["body"] = {"contentType": ctype, "content": content}
    if not payload:
        die("Nothing to update.")
    eid = urllib.parse.quote(args.event_id, safe="")
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "PATCH", f"/me/events/{eid}", payload)
        return
    res = graph_request(cfg, f"/me/events/{eid}", method="PATCH", json_body=payload, account=args.account)
    print(f"Updated event '{res.get('subject')}' [ID: {res.get('id', args.event_id)}]")


def cmd_mu_respond_event(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=True)
    eid = urllib.parse.quote(args.event_id, safe="")
    action_map = {"accept": "accept", "tentative": "tentativelyAccept", "decline": "decline"}
    body: dict[str, Any] = {"sendResponse": not args.no_notify}
    if args.comment:
        body["comment"] = args.comment
    path = f"/me/events/{eid}/{action_map[args.response]}"
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "POST", path, body)
        return
    graph_request(cfg, path, method="POST", json_body=body, account=args.account)
    print(f"Responded '{args.response}' to event {args.event_id}.")


def cmd_mu_create_contact(args: argparse.Namespace) -> None:
    cfg = _require_config()
    _guard_mutate(cfg, outbound_send=False)
    payload: dict[str, Any] = {"givenName": args.given_name}
    if args.surname:
        payload["surname"] = args.surname
    if args.email:
        payload["emailAddresses"] = [{"address": a.strip()} for a in re.split(r"[,;]", args.email) if a.strip()]
    if args.phone:
        payload["mobilePhone"] = args.phone
    if args.company:
        payload["companyName"] = args.company
    if getattr(args, "dry_run", False):
        _emit_dry_run(cfg, "POST", "/me/contacts", payload)
        return
    res = graph_request(cfg, "/me/contacts", method="POST", json_body=payload, account=args.account)
    print(f"Created contact '{res.get('displayName')}' [ID: {res.get('id')}]")
