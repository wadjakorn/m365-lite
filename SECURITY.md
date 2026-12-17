# Security Policy

## Security Architecture

M365 Lite is designed around a **local-first, draft-first** security model:

- **No central backend or telemetry:** The extension and bridge never phone home or transmit messages to any project-operated server.
- **Loopback-only Local Relay:** `bridge/src/relay.mjs` binds strictly to `127.0.0.1` (default port `3865`) and is never exposed to LAN/WAN interfaces.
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
