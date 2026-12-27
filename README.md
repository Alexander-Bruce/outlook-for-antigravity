<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/hero-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="assets/hero-light.svg">
  <img alt="Outlook for Antigravity" src="assets/hero-light.svg" width="420">
</picture>

<p>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-0078D4?style=flat-square" alt="MIT License"></a>
  <img src="https://img.shields.io/badge/MCP-zero-16a34a?style=flat-square" alt="Zero MCP">
  <img src="https://img.shields.io/badge/Python-3.9%2B-3776AB?style=flat-square" alt="Python 3.9+">
  <img src="https://img.shields.io/badge/Windows-supported-4b5563?style=flat-square" alt="Windows">
  <img src="https://img.shields.io/badge/macOS-supported-4b5563?style=flat-square" alt="macOS">
  <img src="https://img.shields.io/badge/Linux-supported-4b5563?style=flat-square" alt="Linux">
</p>

<p><strong>Plug-and-play Outlook plugin for Google Antigravity. Zero MCP, zero dependencies.</strong></p>

</div>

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

## Highlights

- **Zero MCP Server**: Calls the official Microsoft Graph REST API directly on demand. No resident background server, no JSON-RPC overhead, no Node.js runtime.
- **Plug-and-Play Experience**: Native Antigravity plugin with a built-in Settings UI, skills, and permission policies — works just like built-in Gmail and Outlook connectors. Install, paste your Client ID, and go.
- **Pure Python & Cross-Platform**: Built entirely on the Python 3 standard library. Runs cleanly on Windows, macOS, and Linux with zero pip installs.
- **Safe & Theme-Aware by Default**: Separate `readonly` and `mutate` namespaces, draft-first replies, explicit confirmation before sending or deleting, encrypted local credentials, automatic system timezone, and live Antigravity Dark and Light theme sync.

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

This repository ships with **no hardcoded or shared Client ID**. Create your own free Microsoft Entra application using Microsoft's official guide:

- Official quickstart: https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app
- Microsoft Entra admin center: https://entra.microsoft.com

Key settings when creating your app:

1. **Supported account types**: Select personal accounts, organizational accounts, or both to match your mailbox.
2. **Redirect URI**: Choose **Mobile and desktop applications** and add `http://127.0.0.1/callback` for native multi-account GUI sign-in. Apps without a `127.0.0.1` callback automatically fall back to single-user Device Code sign-in.
3. **Authentication**: Enable **Allow public client flows**.
4. **API permissions**: Add the delegated Microsoft Graph permissions listed below.

### 3. Configure and Sign In

**Option A — Built-In Settings UI**

Open **Outlook Settings** in the Antigravity side pane, or launch it in your browser with:

```bash
outlook ui
```

Paste your Client ID, pick **Account Type** and **Access**, click **Save**, and sign in.

**Option B — Terminal CLI**

```bash
outlook auth setup --client-id "<YOUR_CLIENT_ID>" --tenant consumers
outlook auth login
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

Everyday setup stays minimal, while regional and single-tenant options live inside a collapsed **Advanced** section:

- **Client ID**: Required 36-character Microsoft Entra application GUID.
- **Account Type**: Personal Hotmail/Outlook.com accounts, work or school accounts, or both.
- **Access**: Full **Read & Write** or strict **Read-Only** lock.
- **Why Advanced Exists**: Almost everyone uses the default global Microsoft cloud, so rare regional and single-tenant overrides stay hidden under **Advanced**:
  - **Cloud**: Defaults to **Global**. Change to **China 21Vianet** only for Microsoft 365 operated by 21Vianet, or **US Gov** for GCC High.
  - **Custom Tenant ID**: Optional directory GUID override used only when an organization locks an Entra app to a single tenant.
- **Timezone**: Automatically detected from your operating system.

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
