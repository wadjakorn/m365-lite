# Security Policy

## Security Architecture

M365 Lite is designed around a **local-first, draft-first** security model:

- **No central backend or telemetry:** The extension and bridge never phone home or transmit messages to any project-operated server.
- **Loopback-only Local Relay:** `bridge/src/relay.mjs` binds strictly to `127.0.0.1` (default port `3865`) and is never exposed to LAN/WAN interfaces.
- **Authenticated relay:** every relay endpoint except `GET /health` requires `Authorization: Bearer <token>`; the WebSocket (`/ws`) requires `?token=<token>` and a `chrome-extension://` origin. The token is a random 256-bit secret stored at `~/.config/m365-lite/relay-token` (mode `0600`); the extension fetches it through the Native Messaging host (restricted to allow-listed extension IDs) or from a value pasted into Settings. Set `M365_LITE_EXTENSION_ID` to pin the accepted extension origin.
- **Origin and Host checks:** origins are parsed and must be exactly `http://localhost` / `http://127.0.0.1` (any port) or an extension origin — `http://localhost.example.com` is rejected. The `Host` header must name the loopback interface (DNS-rebinding guard).
- **Exact targeting for writes:** `teams_send_message` with `confirmSend: true` only sends when the opened chat title exactly matches `chatName`. For mail read/reply/forward/manage, a given `convId` (or `convIds`) is authoritative: if it is not found the call fails, and `query` is only used when no `convId` is given. No call falls back to the top row when a `convId` or `query` was given; rows without a `convId` are skipped.
- **Local-only credentials:** User-provided LLM API keys are stored solely in `chrome.storage.local` (never `chrome.storage.sync`). Microsoft authentication relies on your browser's existing session; M365 Lite never asks for or stores Microsoft passwords or OAuth tokens.
- **Draft-first outbound safety:** MCP tools and Side Panel buttons that compose messages, emails, or calendar invites default to draft mode (`confirmSend: false` / `confirmSave: false`). Batch email actions support `dryRun: true` and enforce a per-call batch cap.
- **Safe Markdown rendering:** AI chat responses are rendered with HTML escaping and strict URL protocol validation (`http:` / `https:` only).

## Supported Versions

| Version | Supported |
| :--- | :--- |
| `2.6.x` | Yes |
| `< 2.6` | Please upgrade to the latest release |

## Reporting a Vulnerability

Please **do not** open a public GitHub Issue for security vulnerabilities.

Instead, use **GitHub Private Vulnerability Reporting** under the **Security → Advisories** tab of this repository, and include:
1. A description of the vulnerability and affected component (`extension/`, `bridge/`, or `installers/`).
2. Steps to reproduce or a proof-of-concept.
3. Any suggested mitigation.

We aim to acknowledge reports within 72 hours.
