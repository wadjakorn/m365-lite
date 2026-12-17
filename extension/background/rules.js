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
    token: '',
  },
  followUpHours: 2,
  followUpReminder: true,
  trackReadUnrepliedTeams: true,
  autoClearRepliedTeams: true,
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
      token: String(src.relay?.token || '').trim(),
    },
    followUpHours,
    followUpReminder:
      src.followUpReminder !== undefined
        ? Boolean(src.followUpReminder)
        : PROACTIVE_DEFAULTS.followUpReminder,
    trackReadUnrepliedTeams:
      src.trackReadUnrepliedTeams !== undefined
        ? Boolean(src.trackReadUnrepliedTeams)
        : PROACTIVE_DEFAULTS.trackReadUnrepliedTeams,
    autoClearRepliedTeams:
      src.autoClearRepliedTeams !== undefined
        ? Boolean(src.autoClearRepliedTeams)
        : PROACTIVE_DEFAULTS.autoClearRepliedTeams,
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
    if (!m || m.allDay || isNonAttendingMeeting(m)) continue;
    const start = Number(m.startMs);
    const end = Number(m.endMs);
    if (!Number.isFinite(start) || !Number.isFinite(end) || end <= start) continue;
    if (nowMs >= start && nowMs < end) {
      return m;
    }
  }
  return null;
}

function isNonAttendingMeeting(m) {
  if (!m) return true;
  if (m.cancelled || m.declined || m.isFree) return true;
  const title = String(m.title || '').trim();
  if (/^(canceled|cancelled|ยกเลิก)\s*[:：\-]/i.test(title)) return true;
  const raw = String(m.rawDetails || '').toLowerCase();
  if (raw && (/,\s*free(?:\s*,|$)/.test(raw) || /\bdeclined\b/.test(raw) || raw.includes('canceled:') || raw.includes('cancelled:'))) {
    return true;
  }
  return false;
}

export function getTodaysMeetings(meetings, now = new Date()) {
  if (!Array.isArray(meetings) || meetings.length === 0) return [];
  const todayKey = getLocalDateKey(now);
  const seen = new Set();
  const out = [];
  for (const m of meetings) {
    if (isNonAttendingMeeting(m)) continue;
    // Reject ghost wrapper entries that have neither a valid timestamp nor allDay flag
    const hasValidTime = m.allDay || (m.startMs !== null && m.startMs !== undefined && Number.isFinite(Number(m.startMs)) && Number(m.startMs) > 0);
    if (!hasValidTime) continue;

    const effectiveKey =
      m.startMs !== null && m.startMs !== undefined && Number.isFinite(Number(m.startMs)) && Number(m.startMs) > 0
        ? getLocalDateKey(new Date(Number(m.startMs)))
        : m.dateKey;
    if (effectiveKey !== todayKey) continue;

    const dedupeKey = `${effectiveKey}|${m.timeLabel || ''}|${String(m.title || '').trim().toLowerCase()}`;
    if (seen.has(dedupeKey)) continue;
    seen.add(dedupeKey);
    out.push(m);
  }
  return out.sort((a, b) => (Number(a.startMs) || 0) - (Number(b.startMs) || 0));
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

const EN_MONTHS = {
  january: 0, jan: 0,
  february: 1, feb: 1,
  march: 2, mar: 2,
  april: 3, apr: 3,
  may: 4,
  june: 5, jun: 5,
  july: 6, jul: 6,
  august: 7, aug: 7,
  september: 8, sep: 8, sept: 8,
  october: 9, oct: 9,
  november: 10, nov: 10,
  december: 11, dec: 11,
};

const TH_MONTHS = {
  'มกราคม': 0, 'ม.ค.': 0,
  'กุมภาพันธ์': 1, 'ก.พ.': 1,
  'มีนาคม': 2, 'มี.ค.': 2,
  'เมษายน': 3, 'เม.ย.': 3,
  'พฤษภาคม': 4, 'พ.ค.': 4,
  'มิถุนายน': 5, 'มิ.ย.': 5,
  'กรกฎาคม': 6, 'ก.ค.': 6,
  'สิงหาคม': 7, 'ส.ค.': 7,
  'กันยายน': 8, 'ก.ย.': 8,
  'ตุลาคม': 9, 'ต.ค.': 9,
  'พฤศจิกายน': 10, 'พ.ย.': 10,
  'ธันวาคม': 11, 'ธ.ค.': 11,
};

function makeValidDate(year, month, day) {
  if (!Number.isInteger(year) || !Number.isInteger(month) || !Number.isInteger(day)) return null;
  if (month < 0 || month > 11 || day < 1 || day > 31) return null;
  const d = new Date(year, month, day);
  if (d.getFullYear() !== year || d.getMonth() !== month || d.getDate() !== day) return null;
  return d;
}

function extractCandidateDatesFromText(text, now = new Date()) {
  const str = String(text || '');
  const dates = [];
  const startOfToday = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
  const DAY_MS = 86_400_000;

  // 1) ISO YYYY-MM-DD
  for (const m of str.matchAll(/\b(20\d{2})-(\d{1,2})-(\d{1,2})\b/g)) {
    const d = makeValidDate(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    if (d) dates.push(d);
  }

  // 2) English "Dec 15, 2026" or "December 15" (without year only if plausible within past 180d..future 180d)
  for (const m of str.matchAll(/\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\.?\s+(\d{1,2})(?:,?\s*(20\d{2}))?\b/gi)) {
    const month = EN_MONTHS[m[1].toLowerCase()];
    const day = Number(m[2]);
    let year = m[3] ? Number(m[3]) : now.getFullYear();
    if (!m[3]) {
      const candidate = makeValidDate(year, month, day);
      if (candidate && candidate.getTime() - startOfToday < -180 * DAY_MS) year += 1;
      else if (candidate && candidate.getTime() - startOfToday > 180 * DAY_MS) year -= 1;
    }
    const d = makeValidDate(year, month, day);
    if (d) dates.push(d);
  }

  // 3) English "15 Dec 2026" or "15 December"
  for (const m of str.matchAll(/\b(\d{1,2})\s+(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\.?(?:,?\s*(20\d{2}))?\b/gi)) {
    const day = Number(m[1]);
    const month = EN_MONTHS[m[2].toLowerCase()];
    let year = m[3] ? Number(m[3]) : now.getFullYear();
    if (!m[3]) {
      const candidate = makeValidDate(year, month, day);
      if (candidate && candidate.getTime() - startOfToday < -180 * DAY_MS) year += 1;
      else if (candidate && candidate.getTime() - startOfToday > 180 * DAY_MS) year -= 1;
    }
    const d = makeValidDate(year, month, day);
    if (d) dates.push(d);
  }

  // 4) Thai "15 ธ.ค. 2569" / "15 ธันวาคม 2026" / "15 ธ.ค."
  for (const m of str.matchAll(/(\d{1,2})\s*(มกราคม|กุมภาพันธ์|มีนาคม|เมษายน|พฤษภาคม|มิถุนายน|กรกฎาคม|สิงหาคม|กันยายน|ตุลาคม|พฤศจิกายน|ธันวาคม|ม\.ค\.|ก\.พ\.|มี\.ค\.|เม\.ย\.|พ\.ค\.|มิ\.ย\.|ก\.ค\.|ส\.ค\.|ก\.ย\.|ต\.ค\.|พ\.ย\.|ธ\.ค\.)(?:\s*(\d{4}))?/g)) {
    const day = Number(m[1]);
    const month = TH_MONTHS[m[2]];
    let year = m[3] ? Number(m[3]) : now.getFullYear();
    if (year > 2400) year -= 543;
    if (!m[3]) {
      const candidate = makeValidDate(year, month, day);
      if (candidate && candidate.getTime() - startOfToday < -180 * DAY_MS) year += 1;
      else if (candidate && candidate.getTime() - startOfToday > 180 * DAY_MS) year -= 1;
    }
    const d = makeValidDate(year, month, day);
    if (d) dates.push(d);
  }

  // 5) Numeric slash dates (e.g. "Tue 12/15/2026" or "15/12/2026" or "12/15")
  // Conservative: if both MM/DD and DD/MM are valid, include BOTH so a date is only considered past if ALL valid interpretations are in the past!
  for (const m of str.matchAll(/\b(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?\b/g)) {
    const a = Number(m[1]);
    const b = Number(m[2]);
    let year = m[3] ? Number(m[3]) : now.getFullYear();
    if (year < 100) year += 2000;
    if (year > 2400) year -= 543;
    if (year < 2000 || year > 2100) continue;

    const dMDY = makeValidDate(year, a - 1, b);
    const dDMY = makeValidDate(year, b - 1, a);
    const resolveNoYear = (d) => {
      if (!d || m[3]) return d;
      if (d.getTime() - startOfToday < -180 * DAY_MS) return makeValidDate(year + 1, d.getMonth(), d.getDate());
      if (d.getTime() - startOfToday > 180 * DAY_MS) return makeValidDate(year - 1, d.getMonth(), d.getDate());
      return d;
    };
    if (dMDY) dates.push(resolveNoYear(dMDY));
    if (dDMY && (!dMDY || dDMY.getTime() !== dMDY.getTime())) dates.push(resolveNoYear(dDMY));
  }

  return dates.filter(Boolean);
}

export function detectStaleOrNoiseMeetingMail(event, now = new Date()) {
  if (!event || event.source !== 'outlook') return null;

  const title = String(event.title || '').trim();
  const lowerTitle = title.toLowerCase();
  const combined = `${title} ${event.preview || ''} ${event.summary || ''} ${event.ariaLabel || ''} ${String(event.fullContext || '').slice(0, 800)}`;
  const lowerAll = combined.toLowerCase();

  // 1) Canceled meeting email
  if (
    /^(canceled|cancelled|ยกเลิก)\s*[:：\-]/i.test(title) ||
    lowerAll.includes('this event has been canceled') ||
    lowerAll.includes('this event has been cancelled') ||
    lowerAll.includes('this meeting has been canceled') ||
    lowerAll.includes('this meeting has been cancelled') ||
    lowerAll.includes('event has been canceled') ||
    lowerAll.includes('meeting has been canceled') ||
    lowerAll.includes('event canceled') ||
    lowerAll.includes('การประชุมนี้ถูกยกเลิก') ||
    lowerAll.includes('นัดหมายนี้ถูกยกเลิก') ||
    lowerAll.includes('ยกเลิกการประชุม')
  ) {
    return { isNoise: true, reason: 'Canceled meeting notification' };
  }

  // 2) Meeting RSVP response emails (Accepted / Declined / Tentative)
  if (
    /^(accepted|declined|tentative|ตอบรับ|ปฏิเสธ|ตอบรับชั่วคราว|ไม่แน่นอน)\s*[:：\-\(]/i.test(title) ||
    lowerAll.includes('has accepted this invitation') ||
    lowerAll.includes('has declined this invitation') ||
    lowerAll.includes('tentatively accepted') ||
    lowerAll.includes('ตอบรับคำเชิญ') ||
    lowerAll.includes('ปฏิเสธคำเชิญ')
  ) {
    return { isNoise: true, reason: 'Meeting RSVP notification' };
  }

  // 3) Outlook explicit "already passed" indicator
  if (
    lowerAll.includes('event has already passed') ||
    lowerAll.includes('this event is in the past') ||
    lowerAll.includes('this meeting has already passed') ||
    lowerAll.includes('meeting has ended') ||
    lowerAll.includes('กิจกรรมนี้ผ่านไปแล้ว') ||
    lowerAll.includes('นัดหมายนี้ผ่านไปแล้ว') ||
    lowerAll.includes('การประชุมนี้ผ่านไปแล้ว')
  ) {
    return { isNoise: true, reason: 'Past meeting invite (already ended)' };
  }

  // 4) Meeting invite email whose meeting date has already passed
  const isMeetingInvite =
    /^(invitation|updated invitation|meeting invite|meeting forward notification|เชิญประชุม|คำเชิญประชุม|อัปเดตคำเชิญ)/i.test(title) ||
    lowerAll.includes('microsoft teams meeting') ||
    lowerAll.includes('teams meeting') ||
    lowerAll.includes('join the meeting') ||
    lowerAll.includes('join microsoft teams') ||
    lowerAll.includes('meeting invitation') ||
    lowerAll.includes('no response required') ||
    lowerAll.includes('event reminder') ||
    lowerAll.includes('calendar event') ||
    lowerAll.includes('เชิญประชุม') ||
    lowerAll.includes('คำเชิญประชุม') ||
    lowerAll.includes('เข้าร่วมการประชุม') ||
    /\b(when|organizer)\s*:/i.test(combined) ||
    (/\b(mon|tue|wed|thu|fri|sat|sun)\b/i.test(combined) &&
      /\d{1,2}:\d{2}\s*(am|pm)?\s*[-–toถึง]\s*\d{1,2}:\d{2}/i.test(combined));

  if (isMeetingInvite) {
    const startOfToday = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
    const dates = extractCandidateDatesFromText(combined, now);
    if (dates.length > 0) {
      const latestMs = Math.max(...dates.map((d) => d.getTime()));
      if (latestMs < startOfToday) {
        return { isNoise: true, reason: 'Past meeting invite (already ended)' };
      }
    }
  }

  return null;
}


const TEAMS_SYSTEM_OR_CLOSING_RE =
  /^(?:ok(?:ay)?|k|kk|thanks?|thx|ty|got it|noted|sure|sounds good|np|no problem|yup|yep|done|lgtm|approved|👍|👌|🙏|✅|โอเค|เค|ขอบคุณ(?:ครับ|ค่ะ)?|รับทราบ(?:ครับ|ค่ะ)?|ได้(?:ครับ|ค่ะ)|เรียบร้อย(?:ครับ|ค่ะ)?|ครับ|ค่ะ)[.!🙏👍👌✅\s]*$/i;

const TEAMS_SYSTEM_EVENT_RE =
  /(?:meeting ended|started (?:the )?recording|stopped (?:the )?recording|joined the (?:chat|meeting)|left the (?:chat|meeting)|added .+ to the chat|removed .+ from the chat|renamed the chat|reacted .+ to your message|liked a message|สิ้นสุดการประชุม|เริ่มการบันทึก|หยุดการบันทึก|เข้าร่วมการแชท|ออกจากแชท|แสดงความรู้สึกต่อข้อความ|ถูกใจข้อความ)/i;

const TEAMS_REQUEST_CUE_RE =
  /(\?|ช่วย|ฝาก|รบกวน|เช็ก|ดูให้|อัปเดต|ยืนยัน|อนุมัติ|ด่วน|เมื่อไหร่|ไหม|มั้ย|หรือยัง|ยังไง|please|pls|can you|could you|would you|confirm|check|update|review|approve|eta|status|@)/i;

export function isActionableReadUnrepliedTeams(event, config) {
  if (!event || event.source !== "teams") return false;
  if (event.unread || event.repliedByMe) return false;
  if (!event.isRecentToday) return false;

  const roomText = `${event.title || ""} ${event.sender || ""}`;
  if (matchesAny(roomText, config?.mutedRooms)) return false;

  const preview = String(event.preview || "").trim();
  const fullText = `${roomText} ${preview} ${event.ariaLabel || ""}`;

  // Strip leading "SenderName:" and timestamps to inspect actual message text
  const cleanMsg = preview
    .replace(/^[^:：]{1,40}[:：]\s*/, "")
    .replace(/\b\d{1,2}:\d{2}\s*(?:am|pm)?\b/gi, "")
    .replace(/·/g, " ")
    .trim();

  if (TEAMS_SYSTEM_EVENT_RE.test(preview) || TEAMS_SYSTEM_EVENT_RE.test(event.ariaLabel || "")) {
    return false;
  }

  // User started a draft in this chat and forgot to send it
  if (event.hasDraft) return true;

  // Skip tiny closing acknowledgements like "ok", "thanks", "ขอบคุณครับ"
  if (!cleanMsg || cleanMsg.length <= 2 || TEAMS_SYSTEM_OR_CLOSING_RE.test(cleanMsg)) {
    return false;
  }

  const isVip = Boolean(matchesAny(roomText, config?.vipList));
  const hasUrgentKw = Boolean(matchesAny(fullText, config?.urgentKeywords));
  if (isVip || event.mentioned || hasUrgentKw) return true;

  // 1:1 DM where the other person sent a substantive message
  if (!event.isGroupChat) return true;

  // Group chat: only track when it clearly asks a question or requests action
  return TEAMS_REQUEST_CUE_RE.test(cleanMsg);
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

  const staleMeeting = detectStaleOrNoiseMeetingMail(event);
  if (staleMeeting && staleMeeting.isNoise) {
    return {
      priority: 'noise',
      reason: staleMeeting.reason,
      summary: event.preview || event.title || '',
      actionRequired: false,
      suggestedReply: '',
      isVip: false,
      isMuted: true,
      matchedRule: 'stale_meeting',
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
    priority = event.readUnreplied ? 'P1' : 'P2';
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
          ? event.readUnreplied
            ? event.hasDraft
              ? 'Unsent draft in Teams'
              : 'Read in Teams · Waiting for your reply'
            : 'Unread Teams message'
          : 'Unread Outlook email',
    summary: event.preview || event.title || '',
    actionRequired: priority === 'P0' || priority === 'P1',
    suggestedReply: '',
    isVip: Boolean(vipMatch),
    isMuted: false,
    matchedRule: vipMatch ? 'vip' : keywordMatch ? 'keyword' : isMention ? 'mention' : 'default',
  };
}
