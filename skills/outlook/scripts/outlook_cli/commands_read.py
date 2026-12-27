"""Read-only Outlook commands (strictly GET requests, never modifies cloud state)."""

from __future__ import annotations

import argparse
import datetime as dt
import json
import urllib.parse
from pathlib import Path
from typing import Any

from .auth import _require_config
from .config import die, effective_timezone
from .formatters import (
    _fmt_addr,
    _print_message_clean_text,
    _print_message_summary,
    _resolve_folder,
    html_to_text,
    resolve_safe_download_path,
    to_toon,
)
from .graph import graph_paginate, graph_request


def cmd_ro_me(args: argparse.Namespace) -> None:
    cfg = _require_config()
    me = graph_request(cfg, "/me", params={"$select": "id,displayName,mail,userPrincipalName"}, account=args.account)
    if args.json:
        print(json.dumps(me, ensure_ascii=False, indent=2))
    else:
        print(f"Name:  {me.get('displayName', '')}")
        print(f"Email: {me.get('mail') or me.get('userPrincipalName') or ''}")
        print(f"ID:    {me.get('id', '')}")


def cmd_ro_folders(args: argparse.Namespace) -> None:
    cfg = _require_config()
    path = (
        f"/me/mailFolders/{urllib.parse.quote(_resolve_folder(args.parent), safe='')}/childFolders"
        if args.parent
        else "/me/mailFolders"
    )
    params = {"$top": str(args.max), "$select": "id,displayName,unreadItemCount,totalItemCount,childFolderCount"}
    if args.hidden:
        params["includeHiddenFolders"] = "true"
    folders = graph_paginate(cfg, path, params=params, max_items=args.max, account=args.account)
    if args.json:
        print(json.dumps(folders, ensure_ascii=False, indent=2))
        return
    if args.toon:
        print(to_toon("folders", folders, ["displayName", "unreadItemCount", "totalItemCount", "id"]))
        return
    for f in folders:
        print(
            f"- {f.get('displayName')} (unread: {f.get('unreadItemCount', 0)}, total: {f.get('totalItemCount', 0)})"
            f"  [ID: {f.get('id')}]"
        )


def _query_messages(
    cfg: dict[str, Any],
    *,
    query: str | None = None,
    folder: str | None = None,
    unread: bool = False,
    from_addr: str | None = None,
    odata_filter: str | None = None,
    max_items: int = 10,
    skip: int = 0,
    fetch_all: bool = False,
    include_body: bool = False,
    account: str | None = None,
) -> list[dict[str, Any]]:
    select_fields = [
        "id",
        "conversationId",
        "subject",
        "from",
        "toRecipients",
        "ccRecipients",
        "receivedDateTime",
        "lastModifiedDateTime",
        "isRead",
        "importance",
        "hasAttachments",
        "bodyPreview",
    ]
    if include_body:
        select_fields.append("body")

    path = f"/me/mailFolders/{urllib.parse.quote(_resolve_folder(folder), safe='')}/messages" if folder else "/me/messages"
    params: dict[str, str] = {
        "$top": str(max(1, min(max_items, 100))),
        "$select": ",".join(select_fields),
    }
    extra_headers: dict[str, str] = {}

    if query:
        terms = [query.strip()]
        if from_addr:
            terms.append(f"from:{from_addr.strip()}")
        combined = " ".join(terms).replace('"', '\\"')
        params["$search"] = f'"{combined}"'
        extra_headers["ConsistencyLevel"] = "eventual"
    else:
        filters: list[str] = []
        if unread:
            filters.append("isRead eq false")
        if from_addr:
            safe_from = from_addr.replace("'", "''")
            filters.append(f"from/emailAddress/address eq '{safe_from}'")
        if odata_filter:
            filters.append(f"({odata_filter})")
        if filters:
            params["$filter"] = " and ".join(filters)
        else:
            params["$orderby"] = "receivedDateTime desc"
        if skip > 0:
            params["$skip"] = str(skip)

    msgs = graph_paginate(
        cfg,
        path,
        params=params,
        extra_headers=extra_headers,
        max_items=max_items,
        fetch_all=fetch_all,
        account=account,
    )
    if query and unread:
        msgs = [m for m in msgs if m.get("isRead") is False]
    if not query and (unread or from_addr or odata_filter):
        msgs.sort(key=lambda m: m.get("receivedDateTime") or "", reverse=True)
    return msgs if fetch_all else msgs[:max_items]


def _messages_to_toon(msgs: list[dict[str, Any]]) -> str:
    rows = [
        {
            "date": (m.get("receivedDateTime") or "")[:19].replace("T", " "),
            "read": m.get("isRead"),
            "att": m.get("hasAttachments"),
            "from": _fmt_addr(m.get("from")),
            "subject": m.get("subject") or "(No subject)",
            "id": m.get("id", ""),
        }
        for m in msgs
    ]
    return to_toon("messages", rows, ["date", "read", "att", "from", "subject", "id"])


def cmd_ro_list(args: argparse.Namespace) -> None:
    cfg = _require_config()
    msgs = _query_messages(
        cfg,
        folder=args.folder,
        unread=args.unread,
        from_addr=args.from_addr,
        odata_filter=args.filter,
        max_items=args.max,
        skip=args.skip,
        fetch_all=args.all_pages,
        account=args.account,
    )
    if args.json:
        print(json.dumps(msgs, ensure_ascii=False, indent=2))
    elif args.toon:
        print(_messages_to_toon(msgs))
    elif not msgs:
        print("No messages found.")
    else:
        for i, m in enumerate(msgs, 1):
            _print_message_summary(i, m)


def cmd_ro_search(args: argparse.Namespace) -> None:
    cfg = _require_config()
    msgs = _query_messages(
        cfg,
        query=args.query,
        folder=args.folder,
        unread=args.unread,
        from_addr=args.from_addr,
        max_items=args.max,
        fetch_all=args.all_pages,
        account=args.account,
    )
    if args.json:
        print(json.dumps(msgs, ensure_ascii=False, indent=2))
    elif args.toon:
        print(_messages_to_toon(msgs))
    elif not msgs:
        print("No matching messages found.")
    else:
        for i, m in enumerate(msgs, 1):
            _print_message_summary(i, m)


def cmd_ro_read(args: argparse.Namespace) -> None:
    cfg = _require_config()
    if args.ids:
        id_list = [x.strip() for x in args.ids.split(",") if x.strip()][:20]
        msgs = [
            graph_request(cfg, f"/me/messages/{urllib.parse.quote(mid, safe='')}", account=args.account)
            for mid in id_list
        ]
    else:
        folder = args.folder or (None if args.query else "inbox")
        msgs = _query_messages(
            cfg,
            query=args.query,
            folder=folder,
            unread=args.unread,
            from_addr=args.from_addr,
            odata_filter=args.filter,
            max_items=args.max,
            include_body=True,
            account=args.account,
        )
    if not msgs:
        print("No matching messages found.")
        return
    for i, m in enumerate(msgs, 1):
        print(f"=== Message {i}/{len(msgs)} ===")
        _print_message_clean_text(m, max_chars=args.max_chars)
        print()


def cmd_ro_get(args: argparse.Namespace) -> None:
    cfg = _require_config()
    mid = urllib.parse.quote(args.message_id, safe="")
    m = graph_request(cfg, f"/me/messages/{mid}", account=args.account)
    if args.json:
        print(json.dumps(m, ensure_ascii=False, indent=2))
        return
    atts = None
    if m.get("hasAttachments"):
        att_data = graph_request(
            cfg,
            f"/me/messages/{mid}/attachments",
            params={"$select": "id,name,contentType,size,isInline"},
            account=args.account,
        )
        atts = [a for a in att_data.get("value", []) if not a.get("isInline")]
    _print_message_clean_text(m, max_chars=args.max_chars, attachments=atts)


def cmd_ro_thread(args: argparse.Namespace) -> None:
    cfg = _require_config()
    safe_cid = args.conversation_id.replace("'", "''")
    # Exchange/Graph rejects combining conversationId $filter with $orderby
    msgs = graph_paginate(
        cfg,
        "/me/messages",
        params={
            "$filter": f"conversationId eq '{safe_cid}'",
            "$top": str(args.max),
            "$select": "id,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,importance,hasAttachments,body",
        },
        max_items=args.max,
        account=args.account,
    )
    msgs.sort(key=lambda m: m.get("receivedDateTime") or "")
    if args.json:
        print(json.dumps(msgs, ensure_ascii=False, indent=2))
        return
    if not msgs:
        print("No messages found for this conversation ID.")
        return
    for i, m in enumerate(msgs, 1):
        print(f"=== Thread Message {i}/{len(msgs)} ===")
        _print_message_clean_text(m, max_chars=args.max_chars)
        print()


def cmd_ro_drafts(args: argparse.Namespace) -> None:
    args.folder = "drafts"
    args.unread = False
    args.from_addr = None
    args.filter = None
    args.skip = 0
    args.all_pages = False
    cmd_ro_list(args)


def cmd_ro_attachments(args: argparse.Namespace) -> None:
    cfg = _require_config()
    mid = urllib.parse.quote(args.message_id, safe="")
    data = graph_request(
        cfg,
        f"/me/messages/{mid}/attachments",
        params={"$select": "id,name,contentType,size,isInline"},
        account=args.account,
    )
    atts = data.get("value", [])
    if args.json:
        print(json.dumps(atts, ensure_ascii=False, indent=2))
        return
    if not atts:
        print("No attachments found.")
        return
    for a in atts:
        inline = " [inline]" if a.get("isInline") else ""
        print(f"- {a.get('name')}{inline} ({a.get('size', 0)} bytes, {a.get('contentType')})")
        print(f"  Attachment ID: {a.get('id')}")


def cmd_ro_download_attachment(args: argparse.Namespace) -> None:
    cfg = _require_config()
    mid = urllib.parse.quote(args.message_id, safe="")
    aid = urllib.parse.quote(args.attachment_id, safe="")

    raw_out = args.output_path.strip()
    is_dir_target = raw_out.endswith(("/", "\\")) or (Path(raw_out).exists() and Path(raw_out).is_dir())
    att_name: str | None = None
    if is_dir_target:
        meta = graph_request(
            cfg,
            f"/me/messages/{mid}/attachments/{aid}",
            params={"$select": "name"},
            account=args.account,
        )
        att_name = (meta or {}).get("name")

    out_path = resolve_safe_download_path(args.output_path, attachment_name=att_name)
    raw = graph_request(cfg, f"/me/messages/{mid}/attachments/{aid}/$value", raw_bytes=True, account=args.account)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_bytes(raw)
    print(f"Downloaded attachment ({len(raw)} bytes) to {out_path}")


def cmd_ro_rules(args: argparse.Namespace) -> None:
    cfg = _require_config()
    folder = urllib.parse.quote(_resolve_folder(args.folder), safe="")
    data = graph_request(cfg, f"/me/mailFolders/{folder}/messageRules", account=args.account)
    rules = data.get("value", [])
    if args.json:
        print(json.dumps(rules, ensure_ascii=False, indent=2))
        return
    if not rules:
        print("No inbox rules found.")
        return
    for r in rules:
        state = "ON" if r.get("isEnabled") else "OFF"
        print(f"- [{state}] {r.get('displayName')} [ID: {r.get('id')}]")


def cmd_ro_categories(args: argparse.Namespace) -> None:
    cfg = _require_config()
    data = graph_request(cfg, "/me/outlook/masterCategories", account=args.account)
    cats = data.get("value", [])
    if args.json:
        print(json.dumps(cats, ensure_ascii=False, indent=2))
        return
    for c in cats:
        print(f"- {c.get('displayName')} (color: {c.get('color')}) [ID: {c.get('id')}]")


def cmd_ro_calendars(args: argparse.Namespace) -> None:
    cfg = _require_config()
    cals = graph_paginate(cfg, "/me/calendars", max_items=args.max, account=args.account)
    if args.json:
        print(json.dumps(cals, ensure_ascii=False, indent=2))
        return
    for c in cals:
        default_mark = " [DEFAULT]" if c.get("isDefaultCalendar") else ""
        print(f"- {c.get('name')}{default_mark} [ID: {c.get('id')}]")


def cmd_ro_calendar(args: argparse.Namespace) -> None:
    cfg = _require_config()
    tz = effective_timezone(cfg, args.timezone)
    now = dt.datetime.now(dt.timezone.utc)
    start_iso = args.start or now.replace(hour=0, minute=0, second=0, microsecond=0).isoformat().replace("+00:00", "Z")
    end_dt = now + dt.timedelta(days=args.days)
    end_iso = args.end or end_dt.replace(hour=23, minute=59, second=59, microsecond=0).isoformat().replace("+00:00", "Z")
    path = f"/me/calendars/{urllib.parse.quote(args.calendar_id, safe='')}/calendarView" if args.calendar_id else "/me/calendarView"
    events = graph_paginate(
        cfg,
        path,
        params={
            "startDateTime": start_iso,
            "endDateTime": end_iso,
            "$top": str(args.max),
            "$orderby": "start/dateTime",
            "$select": "id,subject,start,end,location,organizer,isAllDay,isCancelled,onlineMeetingUrl,attendees",
        },
        extra_headers={"Prefer": f'outlook.timezone="{tz}"'},
        max_items=args.max,
        account=args.account,
    )
    if args.json:
        print(json.dumps(events, ensure_ascii=False, indent=2))
        return
    if args.toon:
        rows = [
            {
                "start": ((e.get("start") or {}).get("dateTime") or "")[:16].replace("T", " "),
                "end": ((e.get("end") or {}).get("dateTime") or "")[:16].replace("T", " "),
                "subject": e.get("subject") or "(No title)",
                "location": ((e.get("location") or {}).get("displayName") or "").strip(),
                "id": e.get("id", ""),
            }
            for e in events
        ]
        print(to_toon("events", rows, ["start", "end", "subject", "location", "id"]))
        return
    if not events:
        print(f"No calendar events between {start_iso} and {end_iso}.")
        return
    for i, ev in enumerate(events, 1):
        start_s = ((ev.get("start") or {}).get("dateTime") or "")[:16].replace("T", " ")
        end_s = ((ev.get("end") or {}).get("dateTime") or "")[:16].replace("T", " ")
        loc = ((ev.get("location") or {}).get("displayName") or "").strip()
        cancelled = "[CANCELLED] " if ev.get("isCancelled") else ""
        print(f"{i}. {cancelled}{ev.get('subject') or '(No title)'}")
        print(f"   Time ({tz}): {start_s} -> {end_s}")
        if loc:
            print(f"   Location: {loc}")
        if ev.get("onlineMeetingUrl"):
            print(f"   Meeting URL: {ev['onlineMeetingUrl']}")
        print(f"   Event ID: {ev.get('id', '')}")


def cmd_ro_get_event(args: argparse.Namespace) -> None:
    cfg = _require_config()
    tz = effective_timezone(cfg, args.timezone)
    eid = urllib.parse.quote(args.event_id, safe="")
    ev = graph_request(
        cfg,
        f"/me/events/{eid}",
        extra_headers={"Prefer": f'outlook.timezone="{tz}"'},
        account=args.account,
    )
    if args.json:
        print(json.dumps(ev, ensure_ascii=False, indent=2))
        return
    print(f"Subject:  {ev.get('subject') or '(No title)'}")
    print(f"Start:    {(ev.get('start') or {}).get('dateTime', '')} ({tz})")
    print(f"End:      {(ev.get('end') or {}).get('dateTime', '')} ({tz})")
    print(f"Location: {(ev.get('location') or {}).get('displayName', '')}")
    if ev.get("attendees"):
        att_s = ", ".join(
            f"{_fmt_addr(a)} [{(a.get('status') or {}).get('response', '')}]" for a in ev["attendees"]
        )
        print(f"Attendees: {att_s}")
    body = ev.get("body") or {}
    content = body.get("content") or ""
    print("-" * 60)
    print(html_to_text(content) if (body.get("contentType") or "").lower() == "html" else content.strip())


def cmd_ro_contacts(args: argparse.Namespace) -> None:
    cfg = _require_config()
    params: dict[str, str] = {
        "$top": str(args.max),
        "$select": "id,displayName,emailAddresses,mobilePhone,companyName,jobTitle",
    }
    extra_headers: dict[str, str] = {}
    if args.search:
        safe = args.search.replace('"', '\\"')
        params["$search"] = f'"{safe}"'
        extra_headers["ConsistencyLevel"] = "eventual"
    else:
        params["$orderby"] = "displayName"
    contacts = graph_paginate(
        cfg, "/me/contacts", params=params, extra_headers=extra_headers, max_items=args.max, account=args.account
    )
    if args.json:
        print(json.dumps(contacts, ensure_ascii=False, indent=2))
        return
    if args.toon:
        rows = [
            {
                "name": c.get("displayName", ""),
                "email": "; ".join(e.get("address", "") for e in (c.get("emailAddresses") or []) if e.get("address")),
                "company": c.get("companyName", ""),
                "phone": c.get("mobilePhone", ""),
            }
            for c in contacts
        ]
        print(to_toon("contacts", rows, ["name", "email", "company", "phone"]))
        return
    if not contacts:
        print("No contacts found.")
        return
    for c in contacts:
        emails = ", ".join(e.get("address", "") for e in (c.get("emailAddresses") or []) if e.get("address"))
        company = f" ({c.get('companyName')})" if c.get("companyName") else ""
        print(f"- {c.get('displayName', '(No name)')}{company}: {emails or '(no email)'}")


def cmd_ro_graph(args: argparse.Namespace) -> None:
    """Read-only GET escape hatch for any Microsoft Graph v1.0 path."""
    cfg = _require_config()
    path = args.path if args.path.startswith("/") else f"/{args.path}"
    params: dict[str, str] = {}
    for kv in args.param or []:
        if "=" not in kv:
            die(f"Invalid --param '{kv}'. Expected KEY=VALUE.")
        k, v = kv.split("=", 1)
        params[k] = v
    res = graph_request(cfg, path, method="GET", params=params or None, account=args.account)
    print(json.dumps(res, ensure_ascii=False, indent=2))
