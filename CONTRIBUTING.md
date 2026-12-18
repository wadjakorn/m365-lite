# Contributing to M365 Lite

Thanks for your interest in contributing to **M365 Lite**!

## Repository Layout

```text
extension/
├── manifest.json            # Chrome Extension Manifest V3
├── background/              # Service Worker, IndexedDB store, Rule Engine, LLM & Relay clients
├── scripts/                 # defaults.js, content.js (Minimal UI + Pill), observer.js (Passive scan + RPC)
├── styles/minimal.css       # Minimal UI CSS rules (Teams + Outlook)
├── popup/                   # Toolbar Popup UI
└── sidepanel/               # Proactive Triage Inbox, Interactive Chat, Digest, Settings UI

bridge/
├── bin/m365-lite.mjs        # CLI entrypoint
└── src/                     # Relay server, MCP server, CLI, Playwright fallbacks, OS service manager

scripts/
└── check.mjs                # Automated syntax, undefined-identifier (ESLint), unit, DOM ID parity, CSS & MCP verification
```

## Local Development

1. Fork and clone the repository.
2. Load `extension/` in `chrome://extensions` (**Developer mode → Load unpacked**).
3. Install the bridge dependencies (Node.js 20.19+; the verification suite uses them too, including ESLint):
   ```bash
   cd bridge
   pnpm install
   ```
4. After making changes, run the verification suite from the repo root:
   ```bash
   node scripts/check.mjs
   ```

## Fixing Microsoft Web DOM Breakages

Microsoft periodically updates Teams Web and Outlook Web DOM attributes. If a layout toggle or MCP tool stops matching:
1. Open the affected Teams/Outlook tab, open the M365 Lite Popup, and click **Copy DOM Debug** (or run `m365_debug_dom` via MCP/CLI).
2. Remove any personal/organizational data (chat titles, emails, URLs) before pasting diagnostics into an Issue or PR.
3. Prefer resilient selectors (`data-tid`, `data-app-section`, ARIA roles/labels in both English and localized UIs) over hashed CSS class names.

## Pull Request Guidelines

- Keep PRs focused and well-scoped.
- Ensure `node scripts/check.mjs` passes with zero errors.
- Never commit real API keys, tokens, cookies, personal emails, or real workplace screenshots (always use fictional mock data for screenshots/tests).
- By contributing, you agree that your contributions will be licensed under the [MIT License](LICENSE).
