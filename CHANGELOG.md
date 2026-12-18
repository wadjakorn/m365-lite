# Changelog

All notable changes to this project are listed here. Versions follow the `version` field in
`extension/manifest.json` and `bridge/package.json`. No git tags or GitHub releases exist yet.

## Unreleased

### Security
- Mail read/reply/forward/manage: a given `convId` / `convIds` is now authoritative. A `convId` that is
  not in the visible list fails the call instead of falling back to a `query` match from another thread,
  and `mail_manage_emails` no longer adds `query` matches on top of the given `convIds`.
- Relay: bearer-token auth on every endpoint except `GET /health`, origin/host checks, and exact chat
  targeting for `teams_send_message`.

### Fixed
- Undefined `now` in the badge update (broke **Save Settings**) and the chat starter cards calling a
  missing function.
- Fluent icon glyphs leaking into sender/title text; stored cards are repaired on update.
- Opening an Outlook card now matches the exact `convId`, including mail moved to other folders.

### Added
- `scripts/check.mjs` runs ESLint `no-undef` over the extension, bridge and scripts.
- MIT license, English/Thai READMEs, SECURITY, CONTRIBUTING, Code of Conduct, issue/PR templates and CI.

## 2.6.0 — 2026-12-17
- MCP email management, grouping and folder tools; upgraded unreplied Teams tracker.
- Scroll + search fallback when opening off-screen Outlook emails and Teams chats.
- Lite Mode master toggle kept in sync across Popup, Pill and shortcuts.

## 2.5.0 — 2026-12-17
- UX and information-architecture overhaul of the Side Panel.

## 2.4.0 — 2026-12-17
- UI revamp across Side Panel, Popup and Floating Pill.
- Digest: fingerprint cache, ask/prep from digest; triage filters canceled, RSVP and past invites.

## 2.3.0 — 2026-12-17
- Chat: per-item threads, focus card, read full, quote-reply, notes and markdown.

## 2.2.0 — 2026-12-15
- Side Panel Chat, subscription brand/model picker and 1-click Relay manager.

## Earlier — 2026-12-15
- Initial Chrome extension (Minimal UI), local browser bridge (CLI + MCP), Proactive Agent with Side
  Panel Inbox, and the Local Relay (AI CLI as LLM, zero-Playwright WebSocket).
