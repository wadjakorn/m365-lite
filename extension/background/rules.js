export const PROACTIVE_STORAGE_KEY = 'm365ProactiveConfig';

export const LLM_PRESETS = Object.freeze({
  none: {
    label: 'Rules Only (Offline, No LLM)',
    endpoint: '',
    defaultModel: '',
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
    label: 'Custom OpenAI-Compatible / Local Relay',
    endpoint: 'http://127.0.0.1:3865/v1/chat/completions',
    defaultModel: 'default',
    needsKey: false,
  },
});

export const PROACTIVE_DEFAULTS = Object.freeze({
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
  llm: {
    provider: 'none',
    endpoint: '',
    model: '',
    apiKey: '',
    customInstructions: '',
  },
});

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

export function normalizeProactiveConfig(raw) {
  const src = raw || {};
  const llmRaw = Object.assign({}, PROACTIVE_DEFAULTS.llm, src.llm || {});
  const provider = Object.prototype.hasOwnProperty.call(LLM_PRESETS, llmRaw.provider)
    ? llmRaw.provider
    : 'none';
  const preset = LLM_PRESETS[provider];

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
    urgentKeywords: normalizeStringList(src.urgentKeywords, PROACTIVE_DEFAULTS.urgentKeywords),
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
    llm: {
      provider,
      endpoint: String(llmRaw.endpoint || preset.endpoint || '').trim(),
      model: String(llmRaw.model || preset.defaultModel || '').trim(),
      apiKey: String(llmRaw.apiKey || '').trim(),
      customInstructions: String(llmRaw.customInstructions || '').trim(),
    },
  };
}

export async function loadProactiveConfig() {
  const res = await chrome.storage.local.get([PROACTIVE_STORAGE_KEY]);
  return normalizeProactiveConfig(res[PROACTIVE_STORAGE_KEY]);
}

export async function saveProactiveConfig(patch) {
  const current = await loadProactiveConfig();
  const merged = Object.assign({}, current, patch || {});
  if (patch && patch.quietHours) {
    merged.quietHours = Object.assign({}, current.quietHours, patch.quietHours);
  }
  if (patch && patch.llm) {
    merged.llm = Object.assign({}, current.llm, patch.llm);
  }
  const normalized = normalizeProactiveConfig(merged);
  await chrome.storage.local.set({ [PROACTIVE_STORAGE_KEY]: normalized });
  return normalized;
}

export function makeFingerprint(event) {
  const norm = (s) =>
    String(s || '')
      .toLowerCase()
      .replace(/\s+/g, ' ')
      .trim();
  const base = `${norm(event.source)}|${norm(event.roomId)}|${norm(event.title)}|${norm(event.preview).slice(0, 140)}`;
  // Lightweight FNV-1a 32-bit hash for compact IndexedDB keys
  let hash = 0x811c9dc5;
  for (let i = 0; i < base.length; i++) {
    hash ^= base.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193);
  }
  return `${norm(event.source)}:${norm(event.roomId).slice(0, 48)}:${(hash >>> 0).toString(16)}`;
}

function parseMinutes(hhmm, fallback) {
  const m = /^(\d{1,2}):(\d{2})$/.exec(String(hhmm || '').trim());
  if (!m) return fallback;
  return Number(m[1]) * 60 + Number(m[2]);
}

export function isQuietHoursNow(quietHours, now = new Date()) {
  if (!quietHours || !quietHours.enabled) return false;
  const start = parseMinutes(quietHours.start, 20 * 60);
  const end = parseMinutes(quietHours.end, 8 * 60 + 30);
  const cur = now.getHours() * 60 + now.getMinutes();

  if (start === end) return false;
  if (start < end) {
    return cur >= start && cur < end;
  }
  // Spans midnight (e.g., 20:00 -> 08:30)
  return cur >= start || cur < end;
}

function matchesAny(haystack, needles) {
  const lower = String(haystack || '').toLowerCase();
  if (!lower) return null;
  for (const needle of needles || []) {
    const n = String(needle || '').trim().toLowerCase();
    if (n && lower.includes(n)) return needle;
  }
  return null;
}

export function evaluateRules(event, config) {
  const roomText = `${event.title || ''} ${event.sender || ''}`;
  const fullText = `${event.title || ''} ${event.sender || ''} ${event.preview || ''} ${event.ariaLabel || ''}`;

  const mutedMatch = matchesAny(roomText, config.mutedRooms);
  if (mutedMatch) {
    return {
      priority: 'noise',
      reason: `Muted room (${mutedMatch})`,
      summary: event.preview || event.title || '',
      actionRequired: false,
      suggestedReply: '',
      isVip: false,
      isMuted: true,
      matchedRule: 'muted',
    };
  }

  const vipMatch = matchesAny(roomText, config.vipList);
  const keywordMatch = matchesAny(fullText, config.urgentKeywords);
  const isMention = Boolean(event.mentioned);

  const reasons = [];
  if (vipMatch) reasons.push(`VIP: ${vipMatch}`);
  if (isMention) reasons.push('Direct @mention');
  if (keywordMatch) reasons.push(`Urgent keyword: "${keywordMatch}"`);

  let priority = 'P1';
  if (vipMatch || isMention || keywordMatch) {
    priority = 'P0';
  } else if (!event.unread) {
    priority = 'P2';
  }

  // Detect automated/no-reply emails as P2 unless VIP or urgent keyword
  const lowerSender = String(event.sender || '').toLowerCase();
  if (
    priority === 'P1' &&
    event.source === 'outlook' &&
    (lowerSender.includes('noreply') ||
      lowerSender.includes('no-reply') ||
      lowerSender.includes('newsletter') ||
      lowerSender.includes('notification@'))
  ) {
    priority = 'P2';
    reasons.push('Automated sender');
  }

  return {
    priority,
    reason:
      reasons.length > 0
        ? reasons.join(' · ')
        : event.source === 'teams'
          ? 'Unread Teams message'
          : 'Unread Outlook email',
    summary: event.preview || event.title || '',
    actionRequired: priority === 'P0' || priority === 'P1',
    suggestedReply: '',
    isVip: Boolean(vipMatch),
    isMuted: false,
    matchedRule: vipMatch ? 'vip' : keywordMatch ? 'keyword' : isMention ? 'mention' : 'default',
  };
}
