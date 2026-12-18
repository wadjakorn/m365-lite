# M365 Lite — Minimal UI + Proactive Agent + Local Relay & MCP Bridge

> 🌐 **Language:** **English** · [ภาษาไทย](README.th.md) | [![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE) [![CI](https://github.com/wadjakorn/m365-lite/actions/workflows/ci.yml/badge.svg)](https://github.com/wadjakorn/m365-lite/actions/workflows/ci.yml)

A lightweight, local-first toolkit for **Microsoft Teams Web (1:1 & Group Chat)** and **Outlook Web (Mail & Calendar)** — combining a distraction-free Minimal UI Chrome Extension, an AI **Proactive Triage & Follow-up Agent**, and a **Zero-Playwright Local Relay + MCP Server** for AI coding agents. **No Entra ID / IT Admin app registration required.**

```text
m365-lite/
├── extension/   # Part 1: Chrome Extension (Minimal UI + Proactive Triage + Side Panel Chat + Relay Control)
├── bridge/      # Part 2: Local Relay (AI CLI LLM + WS Extension Bridge + OS Service / Native Host) + CLI + MCP
├── installers/  # 1-Click Installers for non-technical users (macOS .command; Linux/Windows scripts are untested)
├── scripts/     # Automated verification & test suite
└── docs/        # UI Preview screenshots (fictional mock data)
```

---

## UI Preview (v2.6)

> Actual Chrome Extension screenshots rendered with fictional mock data. Supports both **Dark** and **Light** modes.

<table>
  <tr>
    <td align="center" width="33%">
      <img src="docs/screenshots/inbox-dark.png" alt="Proactive Inbox (Dark Mode)" width="250" /><br />
      <strong>Proactive Inbox (Dark)</strong><br />
      <sub>P0/P1 Triage, 1-line Draft Preview &amp; Search</sub>
    </td>
    <td align="center" width="33%">
      <img src="docs/screenshots/inbox-light.png" alt="Proactive Inbox (Light Mode)" width="250" /><br />
      <strong>Proactive Inbox (Light)</strong><br />
      <sub>Warm Editorial Paper Theme</sub>
    </td>
    <td align="center" width="33%">
      <img src="docs/screenshots/chat-dark.png" alt="Side Panel AI Chat" width="250" /><br />
      <strong>AI Chat &amp; Draft-First</strong><br />
      <sub>Markdown, Context Pill &amp; Insert Draft</sub>
    </td>
  </tr>
  <tr>
    <td align="center" width="33%">
      <img src="docs/screenshots/digest-dark.png" alt="Daily Digest & Calendar" width="250" /><br />
      <strong>Daily Digest &amp; Briefing</strong><br />
      <sub>Clickable KPIs, AI Summary &amp; Calendar</sub>
    </td>
    <td align="center" width="33%">
      <img src="docs/screenshots/settings-dark.png" alt="Relay & LLM Settings" width="250" /><br />
      <strong>Relay &amp; LLM Settings</strong><br />
      <sub>1-Click Relay Control &amp; Brand Picker</sub>
    </td>
    <td align="center" width="33%">
      <img src="docs/screenshots/popup-dark.png" alt="Extension Popup" width="250" /><br />
      <strong>Quick Popup Controls</strong><br />
      <sub>Workspace Layout, Privacy Blur &amp; Shortcuts</sub>
    </td>
  </tr>
</table>

---

## Part 1: Chrome Extension (Minimal UI + Proactive Triage Agent)

Supported on **macOS** (Chrome, Edge, Brave, Arc). Linux and Windows are not supported yet. Reuses your existing browser session with minimal memory overhead.

### Installation

1. Open `chrome://extensions` in Chrome (or your Chromium browser).
2. Enable **Developer mode** (top right) → click **Load unpacked** → select the `extension/` folder from this repo.
3. Open your M365 web apps:
   - Teams Web: https://teams.cloud.microsoft/
   - Outlook Mail: https://outlook.cloud.microsoft/mail/
   - Outlook Calendar: https://outlook.cloud.microsoft/calendar/view/week
4. **Optional PWA tip:** In Chrome menu → **Cast, save, and share** → **Install page as app...** to run Teams / Outlook as clean standalone Dock/Taskbar apps with M365 Lite active.

### Key Features (v2.6)

- **Distraction-Free Minimal UI:** Toggle **Lite Mode** (Master switch that remembers your layout preferences) to hide the App Rail, Top Bar, Outlook Ribbon, Folder/Chat Sidebar (collapsing cleanly flush-left), Clutter/Copilot banners, enable Compact Density, or blur sensitive content with **Privacy Blur**.
- **Passive Real-Time Observer:** Watches Teams Chat Rail and Outlook Mail List without stealing focus or clicking around, and marks tabs `autoDiscardable: false` so Chrome Memory Saver will not kill background tabs.
- **4-Tier Priority Triage (`P0 Urgent` / `P1 Actionable` / `P2 FYI` / `Noise`):**
  - Works **100% offline with Rules Only** (VIP List, `@mention`, Urgent Keywords, Muted Rooms, Quiet Hours) — no API key required.
  - Persistent state and deduplication stored locally in **IndexedDB**.
- **Unreplied Follow-up Tracker (Teams + Outlook):**
  - Tracks overdue `P0`/`P1` items past your follow-up threshold (default `2h`) in the **Follow-ups** tab with a single polite reminder.
  - **Read-but-Unreplied Teams Tracker:** Catches today's opened-but-unreplied Teams DMs, substantive group questions, VIP/`@mention` messages, and unsent drafts while filtering out closing acks (`ok`, `thanks`, emojis).
  - **Auto-Clear on Reply:** Automatically marks a Teams card **Done** as soon as you reply directly in Teams Web.
- **Meeting-Aware Quiet Mode:** Passively reads your Outlook Calendar tab to pause non-VIP popups during active meetings and deliver a **Post-Meeting Catch-up** afterward.
- **Pluggable LLM (configured in Side Panel → ⚙ Settings):**
  - **Local Relay — AI CLI Subscription:** Reuse existing local AI CLIs (`claude`, `codex`, `agy`, or `auto`) with a built-in Brand & Model picker.
  - **Direct Providers:** Rules Only (Offline), Google Gemini API, OpenAI API, Anthropic Claude API, OpenRouter, Ollama (Local), or any OpenAI-compatible endpoint.
  - API keys stay exclusively in `chrome.storage.local` (never synced to the cloud).
- **Side Panel Interactive Chat (`✦ Chat`) & Daily Digest:**
  - Per-item threads, Focus Card with **Open** (scroll + auto-search fallback) and **Read Full**, Quote-Reply, Agent Memory Notes, 1-click Draft Refine (`Shorter`, `Polite`, `Quick Ack`), and **Draft-First Insert** (never auto-sends).
  - Morning / End-of-Day **Daily Digest** with clickable KPIs, calendar schedule, and on-demand AI Executive Summary.

### Keyboard Shortcuts

| Shortcut (macOS) | Action |
| :--- | :--- |
| `Option/Alt + Shift + I` | Open **Proactive Triage Inbox (Side Panel)** |
| `Option/Alt + Shift + M` | Toggle **Lite / Full UI Mode** |
| `Option/Alt + Shift + S` | Toggle **Sidebar (Chat List / Outlook Folders)** |
| `Option/Alt + Shift + T` | Toggle **Top Bar** |
| `Option/Alt + Shift + R` | Toggle **Outlook Command Ribbon** |
| `Option/Alt + Shift + B` | Toggle **Privacy Blur** |
| `Option/Alt + Shift + K` | Focus **Search** |

---

## Part 2: Local Relay & Browser Bridge (Zero-Playwright MCP + AI CLI LLM)

### Local Relay Mode (Recommended — 1-Click Setup)

| OS | Install | Runs as (no terminal stays open) |
| :--- | :--- | :--- |
| macOS | Double-click `installers/Install M365 Lite Relay.command` | LaunchAgent `com.m365lite.relay` (restarts on crash) |

> **Supported platform: macOS only.** The Linux path of `installers/install.sh` and the Windows `installers/*.bat` scripts are in the repo but untested and not supported yet — contributions that verify them are welcome.

The installer window is only for setup — close it when it says *Done*. Re-run the installer after updating the repo. Uninstall: double-click `installers/Uninstall M365 Lite Relay.command` (or `./installers/install.sh --uninstall`). `m365-lite service status` prints a readable summary (`--json` for scripts).

This installs the Chrome Native Messaging Helper, configures auto-start, and starts the local relay so you can **Start / Stop / Restart / View Logs** directly inside Side Panel → ⚙ Settings.

**Or install via CLI (requires Node.js 20+ & pnpm):**
```bash
cd bridge
pnpm install
node ./bin/m365-lite.mjs service install   # Register native helper + enable auto-start + start relay
node ./bin/m365-lite.mjs service status    # Check relay status
node ./bin/m365-lite.mjs service restart   # Restart relay
node ./bin/m365-lite.mjs service stop      # Stop relay
node ./bin/m365-lite.mjs relay             # Or run in foreground
```

The Local Relay binds strictly to **`127.0.0.1:3865`** and serves two roles:
1. **OpenAI-Compatible CLI LLM (`POST http://127.0.0.1:3865/v1/chat/completions`):** Lets the Chrome Extension invoke your local AI CLI subscriptions for triage summaries, drafts, and digests.
2. **WebSocket Extension Relay (`ws://127.0.0.1:3865/ws`):** Routes MCP and CLI commands directly to your already-open Chrome Teams/Outlook tabs (Zero-Playwright, low RAM, no profile lock conflicts) — with automatic **Playwright fallback** when tabs or relay are closed.

### Playwright Standalone Fallback (Optional)

```bash
cd bridge
pnpm install
node ./bin/m365-lite.mjs login   # Sign in once (supports corporate MFA)
node ./bin/m365-lite.mjs status  # Verify session
```

### CLI Examples

```bash
# Teams Chat (1:1 & Group)
node ./bin/m365-lite.mjs teams chats --limit 15
node ./bin/m365-lite.mjs teams read --chat "Design Sync" --limit 20
node ./bin/m365-lite.mjs teams send --chat "Design Sync" --message "Draft reply"          # Draft-first
node ./bin/m365-lite.mjs teams send --chat "Design Sync" --message "Send now" --send      # Actually send

# Outlook Mail (read, group, organize, folders, reply/forward)
node ./bin/m365-lite.mjs mail list --unread --limit 15
node ./bin/m365-lite.mjs mail search --query "invoice"
node ./bin/m365-lite.mjs mail read --index 0
node ./bin/m365-lite.mjs mail folders
node ./bin/m365-lite.mjs mail create-folder --name "Invoices"
node ./bin/m365-lite.mjs mail group --by category --limit 30
node ./bin/m365-lite.mjs mail manage --action archive --query "newsletter@" --dry-run
node ./bin/m365-lite.mjs mail manage --action move --folder "Invoices" --query "Invoice"
node ./bin/m365-lite.mjs mail reply --index 0 --body "Got it, reviewing now."             # Draft-first
node ./bin/m365-lite.mjs mail compose --to "user@example.com" --subject "Hi" --body "Draft" # Draft-first

# Outlook Calendar
node ./bin/m365-lite.mjs calendar list --view week
node ./bin/m365-lite.mjs calendar create \
  --title "Sync" \
  --start "2026-12-05T10:00:00+07:00" \
  --end "2026-12-05T10:30:00+07:00" \
  --attendees "teammate@example.com"
# Pass --save to actually save and send invites
```

### MCP Server Setup (Claude Desktop, Cursor, Antigravity, Codex, etc.)

Add to your MCP client configuration (replace `/path/to/m365-lite` with your local clone path):

```json
{
  "mcpServers": {
    "m365-lite": {
      "command": "node",
      "args": ["/path/to/m365-lite/bridge/src/mcp.mjs"]
    }
  }
}
```

> **macOS GUI app tip:** If your MCP client cannot find `node` in `PATH`, use the full path from `which node` in `"command"`.

### Available MCP Tools (16)

| Tool | Description |
| :--- | :--- |
| `m365_status` | Check Teams & Outlook connection/login status (Extension Relay & Playwright) |
| `teams_list_chats` | List 1:1 and Group chats (supports `query` filter) |
| `teams_read_chat` | Read recent messages from a Teams chat |
| `teams_send_message` | Draft or send a Teams message (`confirmSend=false` by default) |
| `mail_list_emails` | List emails from `inbox`, `drafts`, `sent`, `archive`, `deleted`, `junk`, or any custom folder |
| `mail_search_emails` | Search Outlook Mail |
| `mail_read_email` | Open and read a full email thread |
| `mail_draft_or_send` | Create a new Outlook email draft (`confirmSend=false` by default) |
| `mail_reply_or_forward` | Reply, Reply All, or Forward an email (`confirmSend=false` by default) |
| `mail_list_folders` | List all system and custom Outlook mail folders |
| `mail_create_folder` | Create a new Outlook mail folder |
| `mail_group_emails` | Filter & group emails by `domain`, `sender`, `category` (`alerts`, `newsletters`, `approvals`, `invoices`, `meetings`, `direct`), `thread`, or `date` |
| `mail_manage_emails` | Single or batch actions (`mark_read`, `mark_unread`, `archive`, `delete`, `flag`, `unflag`, `pin`, `unpin`, `move`, `categorize`) with `dryRun: true` preview |
| `calendar_list_events` | List calendar events (`day`, `workweek`, `week`, `month`) |
| `calendar_create_event` | Prepare or save a calendar invite (`confirmSave=false` by default) |
| `m365_debug_dom` | Inspect detected DOM landmarks for troubleshooting selectors |

---

## Privacy & Security Model

- **100% Local-First:** No backend server, no telemetry, no analytics. Triage state stays in IndexedDB; API keys stay in `chrome.storage.local` only.
- **Loopback-Only Relay:** The Local Relay HTTP & WebSocket server listens exclusively on `127.0.0.1`.
- **Token-Authenticated Relay:** All relay calls except `/health` need the bearer token in `~/.config/m365-lite/relay-token` (auto-created, `0600`). The extension gets it through the Native Helper; without the helper, paste it into Settings → Relay token.
- **Draft-First by Design:** Outbound actions (`teams_send_message`, `mail_draft_or_send`, `mail_reply_or_forward`, `calendar_create_event`) default to draft-only and require explicit confirmation; bulk email actions support `dryRun: true` and cap batch sizes.
- See [SECURITY.md](SECURITY.md) for security details and vulnerability reporting.

## Contributing

Contributions, bug reports, and DOM selector fixes are welcome! See [CONTRIBUTING.md](CONTRIBUTING.md) and run `node scripts/check.mjs` before opening a PR. Participation is covered by the [Code of Conduct](CODE_OF_CONDUCT.md).

## Disclaimer & License

- **Unofficial Project:** M365 Lite is an independent open-source project and is **not affiliated with, endorsed by, or sponsored by Microsoft Corporation**. Microsoft Teams, Outlook, and Microsoft 365 are trademarks of Microsoft Corporation.
- Please review your organization's IT and Acceptable Use policies before using browser automation or third-party LLMs with workplace accounts.
- **Use at your own risk:** the software is provided as-is. It drives the Teams/Outlook web UI, which Microsoft can change at any time; review every draft before you send it.
- Released under the **[MIT License](LICENSE)**.
