import { readRelayToken } from './relay-auth.mjs';

const RELAY_BASE =
  process.env.M365_LITE_RELAY_URL ||
  `http://127.0.0.1:${process.env.M365_LITE_RELAY_PORT || 3865}`;

export async function getRelayHealth() {
  try {
    const res = await fetch(`${RELAY_BASE}/health`, {
      signal: AbortSignal.timeout(1200),
    });
    if (!res.ok) return null;
    return await res.json();
  } catch {
    return null;
  }
}

export async function tryExtensionRpc(method, params = {}) {
  if (process.env.M365_LITE_NO_RELAY === '1') {
    return { used: false };
  }
  const health = await getRelayHealth();
  if (!health || !health.ok || !health.extensionConnected) {
    return { used: false };
  }

  const res = await fetch(`${RELAY_BASE}/rpc`, {
    method: 'POST',
    signal: AbortSignal.timeout(26_000),
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${readRelayToken() || ''}`,
    },
    body: JSON.stringify({ method, params }),
  });

  const payload = await res.json().catch(() => ({}));
  if (!res.ok || !payload.ok) {
    // The Extension deliberately hands some writes (confirmSend/confirmSave) to Playwright.
    if (/delegated to Playwright fallback/i.test(String(payload.error || ''))) {
      return { used: false, delegated: true };
    }
    if (res.status === 401) {
      throw new Error('Relay rejected the token: check ~/.config/m365-lite/relay-token (same user as the relay), or run with --no-relay');
    }
    throw new Error(payload.error || `Relay RPC "${method}" failed (HTTP ${res.status})`);
  }
  return { used: true, data: payload.data };
}
