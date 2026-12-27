# Outlook for Antigravity

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
![Python 3](https://img.shields.io/badge/Python-3.9%2B-3776AB.svg)
![Microsoft Graph](https://img.shields.io/badge/API-Microsoft%20Graph-0078D4.svg)

Zero-dependency Microsoft Graph Outlook plugin for Google Antigravity with a built-in settings UI.

Read, search, draft, and send Outlook emails, manage calendar events, and inspect contacts directly through the official Microsoft Graph REST API. Built entirely on the Python 3 standard library with no MCP server and no Node.js runtime required.

## Highlights

- **Direct Microsoft Graph CLI**: Pure Python 3 standard library across Windows, macOS, and Linux.
- **Built-In Settings UI**: Rounded side-pane web panel for entering or replacing your Client ID, choosing access mode, and signing in. Automatically syncs with Antigravity's Dark and Light themes as well as your operating system color scheme.
- **Smart Authentication Modes**: Automatically tests `http://127.0.0.1` loopback compatibility when you save a Client ID. Compatible apps enable native Antigravity multi-account GUI OAuth; all others fall back cleanly to single-user Device Code sign-in.
- **Safe by Default**: Strict `readonly` and `mutate` command namespaces, draft-first replies, confirmation before outbound sends or deletes, Windows DPAPI encrypted local token storage, and automatic system timezone detection.

## Settings UI

<table>
  <tr>
    <td align="center" width="50%">
      <img src="assets/settings-light.png" alt="Outlook Settings UI in Light Mode" width="100%">
      <br><sub>Light mode</sub>
    </td>
    <td align="center" width="50%">
      <img src="assets/settings-dark.png" alt="Outlook Settings UI in Dark Mode" width="100%">
      <br><sub>Dark mode</sub>
    </td>
  </tr>
</table>

## Quick Start

### 1. Install the Plugin

Install directly with the Antigravity CLI:

```bash
agy plugin install https://github.com/Alexander-Bruce/outlook-for-antigravity
```

Or clone manually into your global Antigravity plugins directory:

```bash
# macOS / Linux
git clone https://github.com/Alexander-Bruce/outlook-for-antigravity.git ~/.gemini/config/plugins/outlook
```

```powershell
# Windows PowerShell
git clone https://github.com/Alexander-Bruce/outlook-for-antigravity.git "$env:USERPROFILE\.gemini\config\plugins\outlook"
```

### 2. Register Your Own Microsoft Entra Client ID

This repository ships with **no hardcoded or shared Client ID**. Create your own free Microsoft Entra application following the official Microsoft guide:

- Official quickstart: https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app
- Microsoft Entra admin center: https://entra.microsoft.com

When creating your app registration:

1. **Supported account types**: Pick personal Microsoft accounts, organizational accounts, or both to match your mailbox.
2. **Redirect URI**: Choose **Mobile and desktop applications** and add `http://127.0.0.1/callback` if you want native Antigravity multi-account GUI sign-in. Apps without a `127.0.0.1` callback still work automatically through single-user Device Code fallback.
3. **Authentication**: Turn on **Allow public client flows**.
4. **API permissions**: Add the delegated Microsoft Graph permissions listed below.

### 3. Configure and Sign In

**Option A — Built-In Settings UI**

Open the **Outlook Settings** panel in the Antigravity side pane, or launch it in your browser with:

```bash
outlook ui
```

Paste your Client ID, select **Account Type** and **Access**, click **Save**, and sign in.

**Option B — Terminal CLI**

```bash
# Save your Client ID and auto-detect OAuth mode
outlook auth setup --client-id "<YOUR_CLIENT_ID>" --tenant consumers

# Sign in via Microsoft Device Code Flow
outlook auth login

# Verify sign-in and list latest inbox emails
outlook auth status
outlook readonly list --folder inbox --max 5
```

Use `--tenant common` for both personal and work accounts, or add `--readonly` to hard-lock read-only mode.

## Required Client ID Permissions

Add these **Microsoft Graph Delegated permissions** to your Microsoft Entra application:

| Permission | Required For | Purpose |
|---|---|---|
| `offline_access` | Read-Only & Read-Write | Automatically refresh expired access tokens |
| `User.Read` | Read-Only & Read-Write | Read your signed-in name and email address |
| `MailboxSettings.Read` | Read-Only & Read-Write | Read mailbox settings and metadata |
| `Mail.Read` | Read-Only | List, search, and read emails and attachments |
| `Mail.ReadWrite` | Read-Write | Read mail, create or update drafts, flag, mark read, and move messages |
| `Mail.Send` | Read-Write | Send emails and drafts after explicit user confirmation |
| `Calendars.Read` | Read-Only | List calendars and read upcoming events |
| `Calendars.ReadWrite` | Read-Write | Read, create, update, and respond to calendar events |
| `Contacts.Read` | Read-Only | List and search contacts |
| `Contacts.ReadWrite` | Read-Write | Search and create contacts |

## Settings Guide

The settings UI keeps everyday configuration minimal and tucks rare regional or enterprise options into a collapsed **Advanced** section:

- **Client ID**: Your 36-character Microsoft Entra application GUID. Required before the plugin can operate. Saving automatically checks `127.0.0.1` loopback support.
- **Account Type**: Chooses personal Hotmail/Outlook.com accounts, work or school accounts, or both.
- **Access**: Switches between full **Read & Write** and strict **Read-Only** mode.
- **Why Advanced Exists**: Most users run on the standard global Microsoft cloud and never need regional endpoints or single-tenant directory overrides. Hiding them under **Advanced** keeps first-time setup uncluttered while still supporting enterprise and regional environments:
  - **Cloud**: Defaults to **Global** for all personal and international Microsoft 365 accounts. Change to **China 21Vianet** only for Microsoft 365 operated by 21Vianet, or **US Gov** for GCC High.
  - **Custom Tenant ID**: Optional directory GUID override used only when an organization restricts its Entra app to a single tenant.
- **Timezone**: Automatically detected from your operating system with no manual setup required.

## Common CLI Commands

```bash
# Read and search email
outlook readonly list --folder inbox --unread --max 10 --toon
outlook readonly read --folder inbox --unread --max 5
outlook readonly search "invoice" --max 10 --toon
outlook readonly thread "<CONVERSATION_ID>"

# Create and manage drafts
outlook readonly drafts
outlook mutate create-draft --to "alice@example.com" --subject "Follow-up" --md --body-file ./body.md
outlook mutate reply-draft "<MESSAGE_ID>" --md --body-file ./reply.md

# Calendar and contacts
outlook readonly calendar --days 7 --toon
outlook readonly contacts --search "Alice" --toon

# Standalone settings UI
outlook ui
```

## Safety and Privacy

- **Draft-first workflow**: New messages and replies default to drafts rather than sending immediately.
- **Confirmation boundaries**: Sending mail, responding to calendar invites, and deleting drafts require explicit confirmation and are mapped to separate actions in `policy.json`.
- **Encrypted local credentials**: Local tokens are encrypted with Windows DPAPI on Windows and `0600` file permissions on macOS and Linux, stored outside the plugin folder under `~/.gemini/antigravity/plugin_data/outlook/`.

## License

Licensed under the [MIT License](LICENSE). Copyright © 2026 Alexander-Bruce.
