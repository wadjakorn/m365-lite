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
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ method, params }),
  });

  const payload = await res.json().catch(() => ({}));
  if (!res.ok || !payload.ok) {
    throw new Error(payload.error || `Relay RPC "${method}" failed (HTTP ${res.status})`);
  }
  return { used: true, data: payload.data };
}
