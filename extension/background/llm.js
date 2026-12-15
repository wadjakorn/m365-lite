import { LLM_PRESETS } from './rules.js';

const PRIORITY_RANK = { P0: 3, P1: 2, P2: 1, noise: 0 };

function buildPrompts(event, ruleResult, config) {
  const langInstruction =
    config.replyLanguage === 'th'
      ? 'Write summary, reason, and suggestedReply in concise natural Thai.'
      : config.replyLanguage === 'en'
        ? 'Write summary, reason, and suggestedReply in concise natural English.'
        : 'Match the language of the incoming message (Thai if Thai, English if English).';

  const systemPrompt = [
    'You are a proactive executive communication triage assistant for Microsoft Teams and Outlook.',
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

  const contextLines = Array.isArray(event.recentMessages) && event.recentMessages.length > 0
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

  // Strip optional markdown code fences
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

async function callProvider(llmConfig, systemPrompt, userPrompt) {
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

  const signal = AbortSignal.timeout(25_000);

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
    const text = data?.candidates?.[0]?.content?.parts?.map((p) => p.text || '').join('') || '';
    return text;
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
        max_tokens: 450,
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
    const text = (data?.content || []).map((c) => c.text || '').join('');
    return text;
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

  // OpenAI, OpenRouter, or Custom OpenAI-Compatible endpoint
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

    // Never downgrade an explicit VIP or urgent keyword match below P0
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
