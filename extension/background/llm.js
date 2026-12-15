// Pluggable LLM client supporting Rules-only, Local Relay CLI (claude/codex/agy),
// Gemini, OpenAI, Anthropic, OpenRouter, Ollama, and Custom OpenAI-compatible endpoints.

import { LLM_PRESETS, PRIORITY_RANK, isFollowUpDue } from './rules.js';

function buildPrompts(event, ruleResult, config) {
  const langInstruction =
    config.replyLanguage === 'th'
      ? 'Write summary and suggestedReply in natural, concise Thai.'
      : config.replyLanguage === 'en'
        ? 'Write summary and suggestedReply in natural, concise English.'
        : 'Match the language of the incoming message (Thai or English) for summary and suggestedReply.';

  const systemPrompt = [
    'You are M365 Lite Proactive Agent — an executive assistant triaging Microsoft Teams chats and Outlook emails.',
    'Analyze the incoming message/email and return ONLY valid JSON with these exact keys:',
    '{"priority":"P0|P1|P2|noise","reason":"string","summary":"string","actionRequired":boolean,"suggestedReply":"string"}',
    'Priority definitions:',
    '- P0: Urgent blocker, production issue, direct urgent question from VIP/manager, time-sensitive approval.',
    '- P1: Actionable work message/email that needs a reply or task today.',
    '- P2: Informational FYI, status update, CC email, no immediate reply needed.',
    '- noise: Bot spam, marketing, irrelevant chatter.',
    'Keep summary to 1-2 short sentences. Keep suggestedReply brief, polite, and ready to send (or empty string if no reply needed).',
    langInstruction,
    config.llm.customInstructions ? `User instructions: ${config.llm.customInstructions}` : '',
  ]
    .filter(Boolean)
    .join('\n');

  const contextLines =
    Array.isArray(event.recentMessages) && event.recentMessages.length > 0
      ? event.recentMessages.map((m) => `- ${m.sender ? `${m.sender}: ` : ''}${m.text}`).join('\n')
      : '';

  const userPrompt = [
    `Source: ${event.source === 'teams' ? 'Microsoft Teams Chat' : 'Outlook Mail'}`,
    `Chat/Subject: ${event.title || '(unknown)'}`,
    event.sender ? `Sender: ${event.sender}` : '',
    `Unread: ${Boolean(event.unread)}, Mentioned: ${Boolean(event.mentioned)}, RuleBasePriority: ${ruleResult.priority} (${ruleResult.reason})`,
    `Preview: ${event.preview || '(empty)'}`,
    contextLines ? `Recent thread context:\n${contextLines}` : '',
  ]
    .filter(Boolean)
    .join('\n');

  return { systemPrompt, userPrompt };
}

function extractJsonObject(text) {
  const raw = String(text || '').trim();
  if (!raw) throw new Error('Empty LLM response');

  const stripped = raw
    .replace(/^```(?:json)?\s*/i, '')
    .replace(/\s*```$/i, '')
    .trim();

  try {
    return JSON.parse(stripped);
  } catch {
    const start = stripped.indexOf('{');
    const end = stripped.lastIndexOf('}');
    if (start !== -1 && end > start) {
      return JSON.parse(stripped.slice(start, end + 1));
    }
    throw new Error(`Invalid JSON from LLM: ${stripped.slice(0, 140)}`);
  }
}

async function callProvider(llmConfig, systemPrompt, userPrompt, { maxTokens = 450 } = {}) {
  const provider = llmConfig.provider;
  const preset = LLM_PRESETS[provider] || LLM_PRESETS.none;
  const endpoint = llmConfig.endpoint || preset.endpoint;
  const model = llmConfig.model || preset.defaultModel;
  const apiKey = llmConfig.apiKey || '';

  if (preset.needsKey && !apiKey) {
    throw new Error(`Missing API key for ${preset.label}`);
  }
  if (!endpoint) {
    throw new Error(`Missing endpoint URL for ${provider}`);
  }

  // Local CLI relay may take longer on cold start
  const timeoutMs = provider === 'relay' || provider === 'ollama' ? 65_000 : 25_000;
  const signal = AbortSignal.timeout(timeoutMs);

  if (provider === 'gemini') {
    const base = endpoint.replace(/\/+$/, '');
    const url = `${base}/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(apiKey)}`;
    const res = await fetch(url, {
      method: 'POST',
      signal,
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        systemInstruction: { parts: [{ text: systemPrompt }] },
        contents: [{ role: 'user', parts: [{ text: userPrompt }] }],
        generationConfig: {
          temperature: 0.2,
          responseMimeType: 'application/json',
        },
      }),
    });
    if (!res.ok) {
      const body = await res.text().catch(() => '');
      throw new Error(`Gemini HTTP ${res.status}: ${body.slice(0, 180)}`);
    }
    const data = await res.json();
    return data?.candidates?.[0]?.content?.parts?.map((p) => p.text || '').join('') || '';
  }

  if (provider === 'anthropic') {
    const res = await fetch(endpoint, {
      method: 'POST',
      signal,
      headers: {
        'Content-Type': 'application/json',
        'x-api-key': apiKey,
        'anthropic-version': '2023-06-01',
        'anthropic-dangerous-direct-browser-access': 'true',
      },
      body: JSON.stringify({
        model,
        max_tokens: maxTokens,
        temperature: 0.2,
        system: systemPrompt,
        messages: [{ role: 'user', content: userPrompt }],
      }),
    });
    if (!res.ok) {
      const body = await res.text().catch(() => '');
      throw new Error(`Anthropic HTTP ${res.status}: ${body.slice(0, 180)}`);
    }
    const data = await res.json();
    return (data?.content || []).map((c) => c.text || '').join('');
  }

  if (provider === 'ollama') {
    const res = await fetch(endpoint, {
      method: 'POST',
      signal,
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        model,
        stream: false,
        format: 'json',
        messages: [
          { role: 'system', content: systemPrompt },
          { role: 'user', content: userPrompt },
        ],
      }),
    });
    if (!res.ok) {
      const body = await res.text().catch(() => '');
      throw new Error(`Ollama HTTP ${res.status}: ${body.slice(0, 180)}`);
    }
    const data = await res.json();
    return data?.message?.content || data?.response || '';
  }

  // OpenAI, OpenRouter, Local Relay (OpenAI-compatible), or Custom OpenAI-Compatible endpoint
  const headers = { 'Content-Type': 'application/json' };
  if (apiKey) headers.Authorization = `Bearer ${apiKey}`;
  if (provider === 'openrouter') {
    headers['X-Title'] = 'M365 Lite Proactive Agent';
  }

  const res = await fetch(endpoint, {
    method: 'POST',
    signal,
    headers,
    body: JSON.stringify({
      model,
      temperature: 0.2,
      response_format: { type: 'json_object' },
      messages: [
        { role: 'system', content: systemPrompt },
        { role: 'user', content: userPrompt },
      ],
    }),
  });
  if (!res.ok) {
    const body = await res.text().catch(() => '');
    throw new Error(`${provider} HTTP ${res.status}: ${body.slice(0, 180)}`);
  }
  const data = await res.json();
  return data?.choices?.[0]?.message?.content || '';
}

export async function enrichWithLlm(event, ruleResult, config) {
  if (!config?.llm || config.llm.provider === 'none') {
    return { ...ruleResult, llmUsed: false, llmError: null };
  }

  try {
    const { systemPrompt, userPrompt } = buildPrompts(event, ruleResult, config);
    const rawText = await callProvider(config.llm, systemPrompt, userPrompt);
    const parsed = extractJsonObject(rawText);

    const llmPriority = ['P0', 'P1', 'P2', 'noise'].includes(parsed.priority)
      ? parsed.priority
      : ruleResult.priority;

    // Never downgrade an explicit VIP match below P0
    let finalPriority = llmPriority;
    if (ruleResult.isVip && PRIORITY_RANK[finalPriority] < PRIORITY_RANK.P0) {
      finalPriority = 'P0';
    }

    return {
      ...ruleResult,
      priority: finalPriority,
      reason: String(parsed.reason || ruleResult.reason).slice(0, 200),
      summary: String(parsed.summary || ruleResult.summary).slice(0, 400),
      actionRequired:
        parsed.actionRequired !== undefined ? Boolean(parsed.actionRequired) : ruleResult.actionRequired,
      suggestedReply: String(parsed.suggestedReply || '').slice(0, 800),
      llmUsed: true,
      llmError: null,
    };
  } catch (err) {
    return {
      ...ruleResult,
      llmUsed: false,
      llmError: err instanceof Error ? err.message : String(err),
    };
  }
}

export async function generateDigestSummary(items, meetings, config) {
  if (!config?.llm || config.llm.provider === 'none') {
    throw new Error('Configure an LLM provider (or Local Relay CLI) in Settings to generate AI Executive Summary.');
  }

  const now = Date.now();
  const active = (items || []).filter((i) => i.status === 'active' && i.priority !== 'noise');
  const p0 = active.filter((i) => i.priority === 'P0');
  const p1 = active.filter((i) => i.priority === 'P1');
  const overdue = active.filter((i) => isFollowUpDue(i, config, now));

  const langInstruction =
    config.replyLanguage === 'th'
      ? 'Write the briefing in clear, concise Thai.'
      : config.replyLanguage === 'en'
        ? 'Write the briefing in clear, concise English.'
        : 'Use Thai if the messages are mostly Thai, otherwise English.';

  const systemPrompt = [
    'You are an executive assistant preparing a crisp Daily Briefing from Microsoft Teams, Outlook Mail, and Calendar.',
    'Return ONLY valid JSON with these exact keys:',
    '{"headline":"string","summary":"string","highlights":["string"],"nextActions":["string"]}',
    'Keep headline <= 12 words. Keep summary to 2-3 sentences. Return up to 4 highlights and up to 4 prioritized nextActions.',
    langInstruction,
    config.llm.customInstructions ? `User instructions: ${config.llm.customInstructions}` : '',
  ]
    .filter(Boolean)
    .join('\n');

  const formatItem = (i) =>
    `- [${i.priority}${isFollowUpDue(i, config, now) ? '/OVERDUE' : ''}] (${i.source}) ${i.title}${i.sender ? ` from ${i.sender}` : ''}: ${(i.summary || i.preview || '').slice(0, 140)}`;

  const meetingLines = (meetings || [])
    .slice(0, 10)
    .map((m) => `- ${m.timeLabel || ''} ${m.title || m.rawDetails || ''}`.trim());

  const userPrompt = [
    `Stats: Urgent(P0)=${p0.length}, Action(P1)=${p1.length}, Overdue Follow-ups=${overdue.length}, Total Active=${active.length}, Today Meetings=${meetingLines.length}`,
    '',
    'Top Active Items:',
    ...[...p0, ...p1].slice(0, 12).map(formatItem),
    '',
    meetingLines.length > 0 ? `Today's Calendar:\n${meetingLines.join('\n')}` : 'Today\'s Calendar: (not captured yet)',
  ].join('\n');

  const rawText = await callProvider(config.llm, systemPrompt, userPrompt, { maxTokens: 700 });
  const parsed = extractJsonObject(rawText);

  return {
    ok: true,
    headline: String(parsed.headline || 'Daily Briefing').slice(0, 140),
    summary: String(parsed.summary || '').slice(0, 800),
    highlights: Array.isArray(parsed.highlights)
      ? parsed.highlights.map((s) => String(s || '').trim()).filter(Boolean).slice(0, 5)
      : [],
    nextActions: Array.isArray(parsed.nextActions)
      ? parsed.nextActions.map((s) => String(s || '').trim()).filter(Boolean).slice(0, 5)
      : [],
    provider: config.llm.provider,
    model: config.llm.model || LLM_PRESETS[config.llm.provider]?.defaultModel || '',
    generatedAt: Date.now(),
  };
}

export async function testLlmConnection(llmConfig) {
  if (!llmConfig || llmConfig.provider === 'none') {
    return { ok: true, message: 'Rules-only mode active (offline, no LLM call needed).' };
  }

  const start = Date.now();
  const raw = await callProvider(
    llmConfig,
    'Respond ONLY with valid JSON: {"ok":true,"reply":"pong"}',
    'ping'
  );
  const parsed = extractJsonObject(raw);
  return {
    ok: true,
    latencyMs: Date.now() - start,
    model: llmConfig.model || LLM_PRESETS[llmConfig.provider]?.defaultModel || '',
    sample: parsed,
  };
}
