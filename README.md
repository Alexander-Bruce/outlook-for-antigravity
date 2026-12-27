<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/hero-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="assets/hero-light.svg">
  <img alt="Outlook for Antigravity" src="assets/hero-light.svg" width="420">
</picture>

<p>
  <img src="https://img.shields.io/badge/Python-3.9%2B-3776AB?style=flat-square" alt="Python 3.9+">
  <img src="https://img.shields.io/badge/Microsoft%20Graph-v1.0-0078D4?style=flat-square" alt="Microsoft Graph v1.0">
  <img src="https://img.shields.io/badge/Platform-Windows%20%C2%B7%20macOS%20%C2%B7%20Linux-4b5563?style=flat-square" alt="Windows, macOS, Linux">
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-4b5563?style=flat-square" alt="MIT License"></a>
</p>

<p><strong>Plug-and-play Outlook plugin for Google Antigravity.</strong></p>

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

- **Full Outlook Coverage**: Mail (read, search, threads, drafts, reply/forward, flags, folders), Calendar (expanded recurring views, create/update, RSVP), Contacts, Inbox Rules, Categories, large attachments up to 150 MB (`createUploadSession`), compact `--toon` output, and raw read-only Microsoft Graph `GET` queries.
- **Zero MCP & Zero Dependencies**: Pure Python 3.9+ standard library talking directly to Microsoft Graph v1.0 on demand — no resident MCP server, no `pip` or `npm` dependencies.
- **Plug-and-Play for Antigravity**: Embedded **Outlook Settings** side-pane UI with automatic Dark/Light theme sync, adaptive multi-account GUI OAuth (with Device Code fallback), skills, and granular `policy.json` permissions.
- **Safe by Default**: Draft-first replies, `--dry-run` preview on every mutating command, confirmation before sending or deleting, encrypted local tokens (Windows DPAPI / macOS Keychain / Linux Secret Service), path-safe attachment downloads, and automatic system timezone detection.

## Compatibility

- **Antigravity App (2.0+)**: Full support, including the embedded **Outlook Settings** side pane, native `policy.json` approval prompts, and GUI multi-account OAuth.
- **Antigravity CLI (`agy`) & Antigravity IDE**: Full CLI and Skill support (`outlook ui` launches the Settings UI in your browser).
- **Runtime**: Python 3.9+ on Windows, macOS, and Linux (standard library only).

## Quick Start

### 1. Install

**Install with Antigravity Agent**

Paste this prompt into Antigravity:

```text
Install https://github.com/Alexander-Bruce/outlook-for-antigravity into my global Antigravity plugins folder as outlook, then guide me through setting up my Microsoft Entra Client ID.
```

**Or install via CLI**

```bash
agy plugin install https://github.com/Alexander-Bruce/outlook-for-antigravity
```

### 2. Create Your Microsoft Entra Client ID

No shared Client ID is bundled. Register your own free app using Microsoft's official documentation:

- Quickstart guide: https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app
- Microsoft Entra admin center: https://entra.microsoft.com

When registering your app:

1. **Supported account types**: Pick personal accounts, work accounts, or both.
2. **Redirect URI**: Select **Mobile and desktop applications** and add `http://127.0.0.1/callback` for native multi-account GUI sign-in. Apps without it fall back automatically to single-user Device Code sign-in.
3. **Authentication**: Enable **Allow public client flows**.
4. **API permissions**: Add the Microsoft Graph delegated permissions below.

### 3. Configure & Sign In

Open **Outlook Settings** in the Antigravity side pane or run `outlook ui`, enter your Client ID, click **Save**, and sign in.

> **macOS / Linux note**: Antigravity launches the sidecar via `python`. If your system only provides `python3`, run `outlook ui` (which resolves `python3` automatically) or symlink `python` to `python3`.

## Required Client ID Permissions

Add these **Microsoft Graph Delegated** permissions to your Entra app:

| Permission | Scope | Purpose |
|---|---|---|
| `offline_access` | Required | Auto-refresh tokens |
| `User.Read` | Required | Read signed-in profile |
| `MailboxSettings.Read` | Required | Read mailbox metadata |
| `Mail.Read` | Read-Only | Read emails and attachments |
| `Mail.ReadWrite` | Read & Write | Read mail, draft, flag, and move |
| `Mail.Send` | Read & Write | Send mail after confirmation |
| `Calendars.Read` | Read-Only | View calendar events |
| `Calendars.ReadWrite` | Read & Write | Manage and RSVP to events |
| `Contacts.Read` | Read-Only | Search contacts |
| `Contacts.ReadWrite` | Read & Write | Search and create contacts |

## Settings & Advanced

Most users only need **Client ID**, **Account Type**, and **Access**. Rare regional and enterprise options stay collapsed under **Advanced** to keep setup clean:

- **Cloud**: Defaults to **Global** for personal and international Microsoft 365 accounts. Switch to **China 21Vianet** or **US Gov** only for sovereign clouds.
- **Custom Tenant ID**: Optional directory GUID override for single-tenant company apps.

## Safety and Privacy

- **Draft-first & `--dry-run`**: New messages and replies default to drafts, and every `mutate` command supports `--dry-run` to preview the exact Microsoft Graph request without network side effects.
- **Confirmation boundaries**: Sending mail, responding to calendar invites, and deleting drafts require explicit confirmation and map to dedicated actions in `policy.json`.
- **Encrypted local credentials**: Tokens are encrypted via Windows DPAPI, macOS Keychain, or Linux Secret Service (with `0600` fallback), stored outside the plugin folder under `~/.gemini/antigravity/plugin_data/outlook/`.
- **Hardened local UI**: The Settings UI sidecar binds strictly to `127.0.0.1`, enforces per-session cryptographic tokens (including standalone `outlook ui`), and blocks DNS-rebinding and cross-origin POST requests.

## Development & Tests

```bash
python -m unittest discover -s tests -v
```

## License

Licensed under the [MIT License](LICENSE). Copyright © 2026 Alexander-Bruce.
