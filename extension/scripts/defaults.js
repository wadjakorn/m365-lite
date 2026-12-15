(() => {
  const M365_LITE_DEFAULTS = Object.freeze({
    enabled: true,
    hideAppBar: true,
    hideTopBar: false,
    hideRibbon: false,
    hideSidebar: false,
    compactMode: true,
    hideClutter: true,
    privacyBlur: false,
    showFloatingPill: true,
    sidebarWidth: 272,
  });

  const M365_LITE_STORAGE_KEY = 'm365LiteSettings';

  const M365_LITE_SHORTCUTS = Object.freeze([
    { keys: 'Alt + Shift + M', label: 'Toggle Lite / Full Mode' },
    { keys: 'Alt + Shift + S', label: 'Toggle Sidebar / Folders (Focus)' },
    { keys: 'Alt + Shift + T', label: 'Toggle Top Bar' },
    { keys: 'Alt + Shift + R', label: 'Toggle Outlook Ribbon' },
    { keys: 'Alt + Shift + B', label: 'Toggle Privacy Blur' },
    { keys: 'Alt + Shift + K', label: 'Quick Search' },
  ]);

  function normalizeSettings(raw) {
    const merged = Object.assign({}, M365_LITE_DEFAULTS, raw || {});
    const width = Number(merged.sidebarWidth);
    merged.sidebarWidth = Number.isFinite(width)
      ? Math.max(200, Math.min(380, Math.round(width)))
      : M365_LITE_DEFAULTS.sidebarWidth;
    return merged;
  }

  globalThis.M365LiteConfig = {
    DEFAULTS: M365_LITE_DEFAULTS,
    STORAGE_KEY: M365_LITE_STORAGE_KEY,
    SHORTCUTS: M365_LITE_SHORTCUTS,
    normalizeSettings,
  };
})();
