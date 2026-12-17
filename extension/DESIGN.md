---
name: M365 Lite Warm Editorial Workspace
version: alpha
colors:
  primary: "#B84B29"
  primary-hover: "#A34021"
  accent-text-dark: "#E28362"
  accent-text-light: "#A63E1E"
  bg-dark: "#131312"
  surface-dark: "#1B1B19"
  surface-alt-dark: "#232220"
  text-dark: "#F2EFE9"
  text-secondary-dark: "#B5B0A6"
  muted-dark: "#969187"
  bg-light: "#F5F3EC"
  surface-light: "#FCFBF7"
  surface-alt-light: "#ECE9E0"
  text-light: "#1C1B18"
  text-secondary-light: "#4E4C46"
  muted-light: "#69665E"
  danger-dark: "#F28B84"
  warning-dark: "#E8B668"
  success-dark: "#6FD19E"
  info-dark: "#8AC0EE"
  danger-light: "#B8322A"
  warning-light: "#945D0A"
  success-light: "#1E7249"
  info-light: "#236299"
  white: "#FFFFFF"
typography:
  title-sm:
    fontFamily: "-apple-system, BlinkMacSystemFont, SF Pro Text, Inter, Noto Sans Thai, sans-serif"
    fontSize: 0.9375rem
    fontWeight: 600
    lineHeight: 1.3
    letterSpacing: "-0.02em"
  editorial-heading:
    fontFamily: "Iowan Old Style, New York, Georgia, Noto Serif Thai, serif"
    fontSize: 1rem
    fontWeight: 600
    lineHeight: 1.35
    letterSpacing: "-0.01em"
  body-sm:
    fontFamily: "-apple-system, BlinkMacSystemFont, SF Pro Text, Inter, Noto Sans Thai, sans-serif"
    fontSize: 0.8125rem
    fontWeight: 400
    lineHeight: 1.48
  meta-xs:
    fontFamily: "-apple-system, BlinkMacSystemFont, SF Pro Text, Inter, Noto Sans Thai, sans-serif"
    fontSize: 0.6875rem
    fontWeight: 500
    lineHeight: 1.35
    letterSpacing: "0.01em"
  mono-xs:
    fontFamily: "ui-monospace, SFMono-Regular, SF Mono, Menlo, monospace"
    fontSize: 0.71875rem
    fontWeight: 500
    lineHeight: 1.4
rounded:
  xs: 5px
  sm: 7px
  md: 10px
  lg: 12px
  pill: 999px
spacing:
  xs: 4px
  sm: 8px
  md: 12px
  lg: 16px
components:
  button-primary:
    backgroundColor: "{colors.primary}"
    textColor: "{colors.white}"
    typography: "{typography.body-sm}"
    rounded: "{rounded.sm}"
    padding: 8px
  button-primary-hover:
    backgroundColor: "{colors.primary-hover}"
    textColor: "{colors.white}"
    rounded: "{rounded.sm}"
    padding: 8px
  card-dark:
    backgroundColor: "{colors.surface-dark}"
    textColor: "{colors.text-dark}"
    typography: "{typography.body-sm}"
    rounded: "{rounded.md}"
    padding: 12px
  card-light:
    backgroundColor: "{colors.surface-light}"
    textColor: "{colors.text-light}"
    typography: "{typography.body-sm}"
    rounded: "{rounded.md}"
    padding: 12px
  nav-track-dark:
    backgroundColor: "{colors.surface-alt-dark}"
    textColor: "{colors.text-secondary-dark}"
    rounded: "{rounded.md}"
    padding: 3px
  nav-track-light:
    backgroundColor: "{colors.surface-alt-light}"
    textColor: "{colors.text-secondary-light}"
    rounded: "{rounded.md}"
    padding: 3px
  accent-link-dark:
    backgroundColor: "{colors.surface-dark}"
    textColor: "{colors.accent-text-dark}"
    typography: "{typography.meta-xs}"
  accent-link-light:
    backgroundColor: "{colors.surface-light}"
    textColor: "{colors.accent-text-light}"
    typography: "{typography.meta-xs}"
  status-urgent-dark:
    backgroundColor: "{colors.bg-dark}"
    textColor: "{colors.danger-dark}"
    typography: "{typography.meta-xs}"
    rounded: "{rounded.pill}"
  status-action-dark:
    backgroundColor: "{colors.bg-dark}"
    textColor: "{colors.warning-dark}"
    typography: "{typography.meta-xs}"
    rounded: "{rounded.pill}"
  status-live-dark:
    backgroundColor: "{colors.bg-dark}"
    textColor: "{colors.success-dark}"
    typography: "{typography.meta-xs}"
    rounded: "{rounded.pill}"
  status-meeting-dark:
    backgroundColor: "{colors.bg-dark}"
    textColor: "{colors.info-dark}"
    typography: "{typography.meta-xs}"
    rounded: "{rounded.pill}"
  status-muted-dark:
    backgroundColor: "{colors.surface-dark}"
    textColor: "{colors.muted-dark}"
    typography: "{typography.meta-xs}"
  status-urgent-light:
    backgroundColor: "{colors.bg-light}"
    textColor: "{colors.danger-light}"
    typography: "{typography.meta-xs}"
    rounded: "{rounded.pill}"
  status-action-light:
    backgroundColor: "{colors.bg-light}"
    textColor: "{colors.warning-light}"
    typography: "{typography.meta-xs}"
    rounded: "{rounded.pill}"
  status-live-light:
    backgroundColor: "{colors.bg-light}"
    textColor: "{colors.success-light}"
    typography: "{typography.meta-xs}"
    rounded: "{rounded.pill}"
  status-meeting-light:
    backgroundColor: "{colors.bg-light}"
    textColor: "{colors.info-light}"
    typography: "{typography.meta-xs}"
    rounded: "{rounded.pill}"
  status-muted-light:
    backgroundColor: "{colors.surface-light}"
    textColor: "{colors.muted-light}"
    typography: "{typography.meta-xs}"
---

## Overview

**M365 Lite Warm Editorial Workspace** is a calm, high-signal executive productivity surface tailored for narrow Chrome Side Panels (360–420px), Extension Popups (320px), and in-page Shadow DOM quick controls across Microsoft Teams and Outlook Web.

It pairs warm olive-charcoal dark surfaces ("Obsidian Warm") and warm parchment light surfaces ("Warm Parchment") with a single burnt terracotta interaction accent (`#B84B29`), crisp hairline borders, monochrome inline SVG iconography, and progressive disclosure so busy inboxes stay scannable at a glance.

## Colors

- **Brand Terracotta (`#B84B29`)**: Sole primary interaction accent for high-emphasis CTAs (`Insert Draft`, `AI Summary`, `Send`, `Proactive Triage Inbox`), verified at 5.15:1 contrast with white text.
- **Warm Neutrals (Dark)**: `#131312` canvas, `#1B1B19` card surface, `#232220` recessed controls, `#F2EFE9` primary ink, `#B5B0A6` secondary copy, `#969187` muted metadata.
- **Warm Neutrals (Light)**: `#F5F3EC` parchment canvas, `#FCFBF7` ivory card surface, `#ECE9E0` warm sand controls, `#1C1B18` deep ink, `#4E4C46` secondary copy, `#69665E` muted metadata.
- **Semantic Status**: Restrained crimson (P0 Urgent), amber (P1 Action / Follow-up), sage emerald (Connected / Live), and muted slate-blue (In Meeting / Full context). Every pair meets WCAG AA (≥ 4.5:1) in both themes.

## Typography

- **UI & Thai/Latin Body**: Native system humanist stack with `Noto Sans Thai` fallback, `13px` base (`1.48` line-height for Thai vowel/tone-mark legibility), and `-0.02em` tracking on headings.
- **Editorial Accent**: Serif accent reserved strictly for the Executive Briefing headline so summaries read like a composed memo.
- **Numeric Discipline**: `font-variant-numeric: tabular-nums` enforced on all counters, KPI tiles, timestamps, and slider readouts.

## Layout

- **Zero Horizontal Overflow**: Every grid track uses `minmax(0, 1fr)` and flex children carry `min-width: 0`.
- **Two-Tier Navigation**: Compact segmented control (`Inbox`, `Chat`, `Digest`) with a wrapping sub-filter strip visible only in `Inbox` mode.
- **Progressive Disclosure**: Inbox cards show title, sender, triage summary, notes, and a tight action bar by default. The reply composer expands inline when a draft exists or when the user clicks `Reply` / `AI Draft`.

## Elevation & Depth

- **Gradient-Free Surfaces**: Depth is conveyed through stepped warm neutral tones (`bg` → `surface` → `surface-alt`) and `1px` warm hairline borders, never neon glows or indigo-to-cyan gradients.
- **Subtle Ring Shadows**: Active segmented pills and floating controls use `0 1px 2px rgba(0, 0, 0, 0.24)` rather than heavy drop shadows.

## Shapes

- **Cards & Panels**: `10px` radius (`rounded.md`).
- **Buttons, Inputs & Badges**: `7px` radius (`rounded.sm`) for interactive controls; `999px` capsule pills for status badges and toggle switches.

## Components

- **No Colored Left Accent Rails**: Triage cards communicate priority via crisp badges and subtle status dots, never `border-left: 3px solid` stripes.
- **Uniform Capsule Switches**: Both the Side Panel Settings and the Extension Popup use the exact same custom capsule toggle switch.
- **Monochrome Hairline SVGs**: 14px–15px `1.75px`-stroke inline SVG icons replace mixed OS emojis in navigation and toolbar controls.

## Do's and Don'ts

- **Do** keep Draft Reply collapsed until needed or already populated, and never auto-send any message.
- **Do** preserve WCAG AA (≥ 4.5:1) contrast across both Dark and Light themes.
- **Don't** use generic indigo/violet accents (`#6366f1`), rainbow gradients, or decorative glows.
- **Don't** introduce nested bordered containers where a single `1px` hairline divider suffices.
