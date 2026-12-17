// Rule-based triage engine, config helpers, and Phase 2B smart proactive helpers

export const PROACTIVE_STORAGE_KEY = 'm365ProactiveConfig';

export const PRIORITY_RANK = Object.freeze({
  P0: 3,
  P1: 2,
  P2: 1,
  noise: 0,
});

export const LLM_PRESETS = Object.freeze({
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
  if (patch && patch.relay) {
    merged.relay = Object.assign({}, current.relay, patch.relay);
  }
  if (patch && patch.digest) {
    merged.digest = Object.assign({}, current.digest, patch.digest);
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

export function getLocalDateKey(now = new Date()) {
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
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
  return cur >= start || cur < end;
}

export function getFollowUpOverdueHours(item, config, now = Date.now()) {
  if (!item || item.status !== 'active') return 0;
  if (item.priority !== 'P0' && item.priority !== 'P1') return 0;
  if (item.repliedAt) return 0;

  const thresholdHours = Number(config?.followUpHours ?? PROACTIVE_DEFAULTS.followUpHours);
  const thresholdMs = Math.max(0.5, thresholdHours) * 3600 * 1000;
  const baseTime = item.updatedAt || item.createdAt || now;
  const elapsedMs = now - baseTime;
  if (elapsedMs < thresholdMs) return 0;
  return Math.round((elapsedMs / (3600 * 1000)) * 10) / 10;
}

export function isFollowUpDue(item, config, now = Date.now()) {
  return getFollowUpOverdueHours(item, config, now) > 0;
}

export function findActiveMeeting(meetings, now = new Date()) {
  if (!Array.isArray(meetings) || meetings.length === 0) return null;
  const nowMs = now instanceof Date ? now.getTime() : Number(now);
  for (const m of meetings) {
    if (!m || m.allDay || m.cancelled || m.declined || m.isFree) continue;
    const start = Number(m.startMs);
    const end = Number(m.endMs);
    if (!Number.isFinite(start) || !Number.isFinite(end) || end <= start) continue;
    if (nowMs >= start && nowMs < end) {
      return m;
    }
  }
  return null;
}

export function getTodaysMeetings(meetings, now = new Date()) {
  if (!Array.isArray(meetings) || meetings.length === 0) return [];
  const todayKey = getLocalDateKey(now);
  return meetings
    .filter((m) => {
      if (!m || m.cancelled || m.declined || m.isFree) return false;
      if (m.dateKey) return m.dateKey === todayKey;
      if (Number.isFinite(Number(m.startMs))) {
        return getLocalDateKey(new Date(Number(m.startMs))) === todayKey;
      }
      return false;
    })
    .sort((a, b) => (Number(a.startMs) || 0) - (Number(b.startMs) || 0));
}

export function shouldTriggerScheduledDigest(digestCfg, lastSentMap = {}, now = new Date()) {
  if (!digestCfg) return null;
  const todayKey = getLocalDateKey(now);
  const curMin = now.getHours() * 60 + now.getMinutes();

  const slots = [
    { key: 'morning', enabled: Boolean(digestCfg.morningEnabled), time: digestCfg.morningTime || '09:00' },
    { key: 'eod', enabled: Boolean(digestCfg.eodEnabled), time: digestCfg.eodTime || '17:30' },
  ];

  for (const slot of slots) {
    if (!slot.enabled) continue;
    if (lastSentMap && lastSentMap[slot.key] === todayKey) continue;
    const targetMin = parseMinutes(slot.time, -1);
    if (targetMin < 0) continue;
    if (curMin >= targetMin && curMin <= targetMin + 15) {
      return slot.key;
    }
  }

  return null;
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

  const lowerSender = String(event.sender || '').toLowerCase();
  const lowerFull = fullText.toLowerCase();
  const isAutomatedMail =
    lowerSender.includes('noreply') ||
    lowerSender.includes('no-reply') ||
    lowerSender.includes('do-not-reply') ||
    lowerSender.includes('donotreply') ||
    lowerSender.includes('newsletter') ||
    lowerSender.includes('notification@') ||
    lowerFull.includes('do not reply') ||
    lowerFull.includes('automated message') ||
    lowerFull.includes('ส่งอัตโนมัติ') ||
    lowerFull.includes('อีเมลอัตโนมัติ') ||
    lowerFull.includes('กรุณาอย่าตอบกลับ') ||
    lowerFull.includes('ไม่ต้องตอบกลับ') ||
    lowerFull.includes('ห้ามตอบกลับ') ||
    lowerFull.includes('แจ้งเตือนอัตโนมัติ');

  if (priority === 'P1' && event.source === 'outlook' && isAutomatedMail) {
    priority = 'P2';
    reasons.push('Automated / no-reply email');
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
