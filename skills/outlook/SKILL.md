---
name: outlook
description: >-
    Read, search, draft, and send Microsoft Outlook emails, manage folders and
    attachments, and inspect Outlook calendar events and contacts via a local
    Microsoft Graph CLI. Use for Outlook, Hotmail, Live, or Microsoft 365
    email, calendar, or contacts. Do not use for Gmail or Google Calendar.
---

# outlook

Direct Microsoft Graph CLI for Outlook email, calendar, and contacts with encrypted local Windows DPAPI storage, compact `--toon` output, and an embedded Settings UI panel.

## Setup & Authentication

Verify `outlook --version` first. If `outlook` is not on `PATH` yet, run the launcher once to register `%USERPROFILE%\.gemini\antigravity\bin\outlook.cmd`:

```powershell
& "$env:USERPROFILE\.gemini\config\plugins\outlook\skills\outlook\scripts\outlook.cmd" --version
```

`outlook` requires a Microsoft Entra Client ID before use and selects the authentication mode automatically:

1. **Client ID required**: Tell the user a Client ID must be entered first. They can configure or replace it in the `[Outlook Settings](sidecar://outlook/settings/)` panel, via `outlook ui`, or with `outlook auth setup --client-id "<YOUR_CLIENT_ID>" --tenant consumers`.
2. **Automatic loopback probe and fallback**: Saving a Client ID tests whether the OAuth endpoint accepts `http://127.0.0.1:<port>/callback`.
   - **Compatible**: Enables native Antigravity GUI multi-account OAuth via `auth.json`. Check connected accounts with `list_plugin_accounts` and select one with `AGY_ACCOUNT=<account>`.
   - **Incompatible**: Shows a warning dialog and falls back automatically to single-user local mode with Device Code Flow (`outlook auth login`) and Windows DPAPI token storage.
3. Check status anytime with `outlook auth status` or `outlook auth gui-oauth --check`.

Never inspect or dump `accounts.dpapi`.

## Safety Rules

- **Namespaces**:
  - `readonly`: Reads data via GET requests without modifying cloud state.
  - `mutate`: Creates drafts, updates messages or calendar events, or sends mail.
- **Explicit confirmation before external actions**:
  - Always show recipients, subject, and body summary and obtain explicit user confirmation before running `mutate send`, `mutate send-draft`, `mutate delete-draft`, `mutate respond-event`, or `mutate create-event` with `--attendees`.
  - Default to `mutate create-draft`, `mutate reply-draft`, or `mutate forward-draft` when drafting responses.
- **Dry-run verification**: Every `mutate` subcommand supports `--dry-run` to validate inputs and preview the exact Graph API request without making any network call.
- **Large attachments**: `--file` supports inline attachments up to 3 MB and automatically switches to Microsoft Graph chunked upload sessions (`createUploadSession`) for files up to 150 MB.
- **Windows multiline or `%` bodies**: Write multiline, Markdown `--md`, HTML `--html`, or `%`-containing bodies to a UTF-8 scratch file with `write_file` and pass `--body-file <path>`.

## Workflows

### 1. Read, Search & Triage Emails

```powershell
outlook readonly list --folder inbox --unread --max 15 --toon
outlook readonly read --folder inbox --unread --max 5
outlook readonly read "invoice" --max 5
outlook readonly search "from:alice@example.com report" --max 10 --toon
outlook readonly read --ids "MSG_ID1,MSG_ID2"
outlook readonly get <MESSAGE_ID>
outlook readonly thread <CONVERSATION_ID>
```

### 2. Folders, Rules, Categories & Attachments

```powershell
outlook readonly folders --toon
outlook readonly rules
outlook readonly categories
outlook readonly attachments <MESSAGE_ID>
outlook readonly download-attachment <MESSAGE_ID> <ATTACHMENT_ID> ./attachment.pdf
outlook mutate mark-read <MESSAGE_ID>
outlook mutate flag <MESSAGE_ID>
outlook mutate move <MESSAGE_ID> --folder archive
outlook mutate create-folder "Read Later"
```

### 3. Drafts, Replies & Sending

```powershell
outlook readonly drafts
outlook mutate create-draft --to "alice@example.com" --subject "Follow-up" --md --body-file ./body.md
outlook mutate update-draft <DRAFT_ID> --md --body-file ./body_v2.md
outlook mutate reply-draft <MESSAGE_ID> --md --body-file ./reply.md
outlook mutate forward-draft <MESSAGE_ID> --to "bob@example.com" --body "FYI"

# Preview without sending:
outlook mutate send --to "alice@example.com" --subject "Update" --md --body-file ./body.md --dry-run

# Only after explicit user confirmation:
outlook mutate send-draft <DRAFT_ID>
outlook mutate send --to "alice@example.com" --subject "Update" --md --body-file ./body.md --file ./report.pdf
```

### 4. Calendar, Contacts & Raw Graph Read

```powershell
outlook readonly calendars
outlook readonly calendar --days 7 --toon
outlook readonly get-event <EVENT_ID>
outlook mutate create-event --subject "1:1 Sync" --start 2026-12-28T15:00:00 --end 2026-12-28T15:30:00
outlook mutate update-event <EVENT_ID> --location "Room A"
outlook mutate respond-event <EVENT_ID> --response accept --comment "See you then"

outlook readonly contacts --search "Alice" --toon
outlook mutate create-contact --given-name "Alice" --surname "Chen" --email "alice@example.com"
outlook readonly graph /me/mailboxSettings
```
