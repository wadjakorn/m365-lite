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

  const LITE_SUB_KEYS = Object.freeze([
    'hideAppBar',
    'hideTopBar',
    'hideRibbon',
    'hideSidebar',
    'compactMode',
    'hideClutter',
    'privacyBlur',
  ]);

  const LITE_PRESET_DEFAULTS = Object.freeze({
    hideAppBar: true,
    compactMode: true,
    hideClutter: true,
  });

  const M365_LITE_STORAGE_KEY = 'm365LiteSettings';

  const M365_LITE_SHORTCUTS = Object.freeze([
    { keys: 'Alt + Shift + I', label: 'Open Proactive Triage Inbox' },
    { keys: 'Alt + Shift + M', label: 'Toggle Lite / Full Mode' },
    { keys: 'Alt + Shift + S', label: 'Toggle Sidebar / Folders (Focus)' },
    { keys: 'Alt + Shift + T', label: 'Toggle Top Bar' },
    { keys: 'Alt + Shift + R', label: 'Toggle Outlook Ribbon' },
    { keys: 'Alt + Shift + B', label: 'Toggle Privacy Blur' },
    { keys: 'Alt + Shift + K', label: 'Quick Search' },
  ]);

  const PROACTIVE_STORAGE_KEY = 'm365ProactiveConfig';

  const LLM_PRESETS = Object.freeze({
    none: {
      label: 'Rules Only (Offline, No LLM)',
      endpoint: '',
      defaultModel: '',
      needsKey: false,
    },
    relay: {
      label: 'Local Relay — AI CLI Subscription (claude / codex / agy)',
      endpoint: 'http://127.0.0.1:3865/v1/chat/completions',
      defaultModel: 'auto',
      needsKey: false,
    },
    gemini: {
      label: 'Google Gemini API',
      endpoint: 'https://generativelanguage.googleapis.com/v1beta',
      defaultModel: 'gemini-2.5-flash',
      needsKey: true,
    },
    openai: {
      label: 'OpenAI API',
      endpoint: 'https://api.openai.com/v1/chat/completions',
      defaultModel: 'gpt-4o-mini',
      needsKey: true,
    },
    anthropic: {
      label: 'Anthropic Claude API',
      endpoint: 'https://api.anthropic.com/v1/messages',
      defaultModel: 'claude-3-5-haiku-latest',
      needsKey: true,
    },
    openrouter: {
      label: 'OpenRouter API',
      endpoint: 'https://openrouter.ai/api/v1/chat/completions',
      defaultModel: 'google/gemini-2.5-flash',
      needsKey: true,
    },
    ollama: {
      label: 'Ollama (Local)',
      endpoint: 'http://127.0.0.1:11434/api/chat',
      defaultModel: 'qwen2.5:7b',
      needsKey: false,
    },
    custom: {
      label: 'Custom OpenAI-Compatible Endpoint',
      endpoint: 'http://127.0.0.1:3865/v1/chat/completions',
      defaultModel: 'default',
      needsKey: false,
    },
  });

  const PROACTIVE_DEFAULTS = Object.freeze({
    enabled: true,
    notifyP0: true,
    notifyP1: false,
    protectTabs: true,
    watchTeams: true,
    watchOutlook: true,
    replyLanguage: 'auto',
    vipList: [],
    urgentKeywords: [
      'urgent',
      'asap',
      'prod',
      'production',
      'down',
      'outage',
      'incident',
      'blocker',
      'p0',
      'hotfix',
      'approve',
      'ด่วน',
      'ล่ม',
      'แก้ด่วน',
    ],
    mutedRooms: [],
    quietHours: {
      enabled: false,
      start: '20:00',
      end: '08:30',
      allowVipBreakthrough: true,
    },
    relay: {
      enabled: false,
      url: 'ws://127.0.0.1:3865/ws',
    },
    followUpHours: 2,
    followUpReminder: true,
    meetingAwareDnd: true,
    digest: {
      morningEnabled: false,
      morningTime: '09:00',
      eodEnabled: false,
      eodTime: '17:30',
    },
    llm: {
      provider: 'none',
      endpoint: '',
      model: '',
      apiKey: '',
      customInstructions: '',
    },
  });

  function normalizeSettings(raw) {
    const merged = Object.assign({}, M365_LITE_DEFAULTS, raw || {});
    const width = Number(merged.sidebarWidth);
    merged.sidebarWidth = Number.isFinite(width)
      ? Math.max(200, Math.min(380, Math.round(width)))
      : M365_LITE_DEFAULTS.sidebarWidth;
    return merged;
  }

  function normalizeStringList(arr, fallback) {
    if (!Array.isArray(arr)) return Array.isArray(fallback) ? fallback.slice() : [];
    const seen = new Set();
    const out = [];
    for (const item of arr) {
      const s = String(item || '').trim();
      const key = s.toLowerCase();
      if (!s || seen.has(key)) continue;
      seen.add(key);
      out.push(s);
    }
    return out;
  }

  function normalizeProactiveConfig(raw) {
    const src = raw || {};
    const llmRaw = Object.assign({}, PROACTIVE_DEFAULTS.llm, src.llm || {});
    const provider = Object.prototype.hasOwnProperty.call(LLM_PRESETS, llmRaw.provider)
      ? llmRaw.provider
      : 'none';
    const preset = LLM_PRESETS[provider];

    const followUpNum = Number(src.followUpHours);
    const followUpHours = Number.isFinite(followUpNum)
      ? Math.max(0.5, Math.min(72, Math.round(followUpNum * 2) / 2))
      : PROACTIVE_DEFAULTS.followUpHours;

    return {
      enabled: src.enabled !== undefined ? Boolean(src.enabled) : PROACTIVE_DEFAULTS.enabled,
      notifyP0: src.notifyP0 !== undefined ? Boolean(src.notifyP0) : PROACTIVE_DEFAULTS.notifyP0,
      notifyP1: src.notifyP1 !== undefined ? Boolean(src.notifyP1) : PROACTIVE_DEFAULTS.notifyP1,
      protectTabs:
        src.protectTabs !== undefined ? Boolean(src.protectTabs) : PROACTIVE_DEFAULTS.protectTabs,
      watchTeams:
        src.watchTeams !== undefined ? Boolean(src.watchTeams) : PROACTIVE_DEFAULTS.watchTeams,
      watchOutlook:
        src.watchOutlook !== undefined ? Boolean(src.watchOutlook) : PROACTIVE_DEFAULTS.watchOutlook,
      replyLanguage: ['auto', 'th', 'en'].includes(src.replyLanguage) ? src.replyLanguage : 'auto',
      vipList: normalizeStringList(src.vipList, PROACTIVE_DEFAULTS.vipList),
      urgentKeywords: normalizeStringList(
        src.urgentKeywords,
        PROACTIVE_DEFAULTS.urgentKeywords
      ),
      mutedRooms: normalizeStringList(src.mutedRooms, PROACTIVE_DEFAULTS.mutedRooms),
      quietHours: {
        enabled: Boolean(src.quietHours?.enabled),
        start: String(src.quietHours?.start || PROACTIVE_DEFAULTS.quietHours.start),
        end: String(src.quietHours?.end || PROACTIVE_DEFAULTS.quietHours.end),
        allowVipBreakthrough:
          src.quietHours?.allowVipBreakthrough !== undefined
            ? Boolean(src.quietHours.allowVipBreakthrough)
            : PROACTIVE_DEFAULTS.quietHours.allowVipBreakthrough,
      },
      relay: {
        enabled:
          src.relay?.enabled !== undefined
            ? Boolean(src.relay.enabled)
            : PROACTIVE_DEFAULTS.relay.enabled,
        url: String(src.relay?.url || PROACTIVE_DEFAULTS.relay.url).trim(),
      },
      followUpHours,
      followUpReminder:
        src.followUpReminder !== undefined
          ? Boolean(src.followUpReminder)
          : PROACTIVE_DEFAULTS.followUpReminder,
      meetingAwareDnd:
        src.meetingAwareDnd !== undefined
          ? Boolean(src.meetingAwareDnd)
          : PROACTIVE_DEFAULTS.meetingAwareDnd,
      digest: {
        morningEnabled: Boolean(src.digest?.morningEnabled),
        morningTime: String(src.digest?.morningTime || PROACTIVE_DEFAULTS.digest.morningTime),
        eodEnabled: Boolean(src.digest?.eodEnabled),
        eodTime: String(src.digest?.eodTime || PROACTIVE_DEFAULTS.digest.eodTime),
      },
      llm: {
        provider,
        endpoint: String(llmRaw.endpoint || preset.endpoint || '').trim(),
        model: String(llmRaw.model || preset.defaultModel || '').trim(),
        apiKey: String(llmRaw.apiKey || '').trim(),
        customInstructions: String(llmRaw.customInstructions || '').trim(),
      },
    };
  }

  function getApplicableLiteSubKeys(appType) {
    if (appType === 'teams') {
      return LITE_SUB_KEYS.filter((k) => k !== 'hideRibbon');
    }
    return LITE_SUB_KEYS;
  }

  function hasAnyLiteSubEnabled(settings, appType = null) {
    const keys = getApplicableLiteSubKeys(appType);
    return keys.some((k) => Boolean(settings[k]));
  }

  function applyLiteToggle(current, key, { nextVal = undefined, appType = null } = {}) {
    const cur = normalizeSettings(current);

    if (key === 'enabled') {
      const target = nextVal !== undefined ? Boolean(nextVal) : !cur.enabled;
      if (!target) {
        return normalizeSettings({ ...cur, enabled: false });
      }
      const patch = { ...cur, enabled: true };
      if (!hasAnyLiteSubEnabled(patch, appType)) {
        Object.assign(patch, LITE_PRESET_DEFAULTS);
      }
      return normalizeSettings(patch);
    }

    if (!LITE_SUB_KEYS.includes(key)) {
      const target = nextVal !== undefined ? Boolean(nextVal) : !cur[key];
      return normalizeSettings({ ...cur, [key]: target });
    }

    // Sub-options only take effect while Lite Mode is enabled.
    // While paused, clicking any sub-option resumes Lite Mode with that option ON.
    if (!cur.enabled) {
      return normalizeSettings({ ...cur, enabled: true, [key]: true });
    }

    const target = nextVal !== undefined ? Boolean(nextVal) : !cur[key];
    const next = normalizeSettings({ ...cur, [key]: target });
    if (!hasAnyLiteSubEnabled(next, appType)) {
      next.enabled = false;
    }
    return next;
  }

  globalThis.M365LiteConfig = {
    DEFAULTS: M365_LITE_DEFAULTS,
    LITE_SUB_KEYS,
    LITE_PRESET_DEFAULTS,
    STORAGE_KEY: M365_LITE_STORAGE_KEY,
    SHORTCUTS: M365_LITE_SHORTCUTS,
    PROACTIVE_STORAGE_KEY,
    PROACTIVE_DEFAULTS,
    LLM_PRESETS,
    normalizeSettings,
    normalizeProactiveConfig,
    hasAnyLiteSubEnabled,
    applyLiteToggle,
  };
})();
