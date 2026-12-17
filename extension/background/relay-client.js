// WebSocket client connecting the Chrome Extension MV3 Service Worker
// to the local M365 Lite Relay (ws://127.0.0.1:3865/ws) for zero-Playwright MCP/CLI RPC.

let socket = null;
let connecting = false;
let reconnectTimer = null;
let reconnectAttempts = 0;
let desiredConfig = { enabled: false, url: 'ws://127.0.0.1:3865/ws' };
let activeHandlers = null;

// Relay bearer token: fetched once via the Native Messaging host and cached in
// chrome.storage.local; Settings may also supply it manually (relay.token).
const NATIVE_HOST = 'com.m365lite.relay_manager';
let cachedToken = null;

export async function getRelayToken({ refresh = false } = {}) {
  if (desiredConfig.token) return desiredConfig.token; // manual Settings value wins
  if (cachedToken && !refresh) return cachedToken;
  try {
    const stored = await chrome.storage.local.get('m365RelayToken');
    if (!refresh && stored?.m365RelayToken) {
      cachedToken = stored.m365RelayToken;
      return cachedToken;
    }
  } catch {
    // storage unavailable
  }
  const fromNative = await new Promise((resolve) => {
    try {
      chrome.runtime.sendNativeMessage(NATIVE_HOST, { action: 'get_token' }, (res) => {
        resolve(chrome.runtime.lastError ? null : res?.token || null);
      });
    } catch {
      resolve(null);
    }
  });
  const token = fromNative || null;
  if (token) {
    cachedToken = token;
    try {
      await chrome.storage.local.set({ m365RelayToken: token });
    } catch {
      // ignore
    }
  }
  return token;
}

const state = {
  enabled: false,
  connected: false,
  url: 'ws://127.0.0.1:3865/ws',
  installedClis: [],
  connectedAt: null,
  lastError: null,
};

function isLocalWsUrl(rawUrl) {
  try {
    const u = new URL(rawUrl);
    return (
      (u.protocol === 'ws:' || u.protocol === 'wss:') &&
      (u.hostname === '127.0.0.1' || u.hostname === 'localhost')
    );
  } catch {
    return false;
  }
}

function notifyChange() {
  if (activeHandlers && typeof activeHandlers.onStateChange === 'function') {
    try {
      activeHandlers.onStateChange(getRelayState());
    } catch {
      // Ignore callback errors
    }
  }
}

function clearReconnectTimer() {
  if (reconnectTimer) {
    clearTimeout(reconnectTimer);
    reconnectTimer = null;
  }
}

function scheduleReconnect() {
  clearReconnectTimer();
  if (!desiredConfig.enabled) return;
  const delays = [10_000, 20_000, 45_000, 60_000];
  const delay = delays[Math.min(reconnectAttempts, delays.length - 1)];
  reconnectAttempts++;
  reconnectTimer = setTimeout(() => {
    reconnectTimer = null;
    connectNow();
  }, delay);
}

export function disconnectRelay() {
  clearReconnectTimer();
  reconnectAttempts = 0;
  connecting = false;
  if (socket) {
    try {
      socket.onopen = null;
      socket.onmessage = null;
      socket.onerror = null;
      socket.onclose = null;
      socket.close(1000, 'Disabled');
    } catch {
      // Ignore close error
    }
    socket = null;
  }
  const changed = state.connected || state.enabled;
  state.enabled = false;
  state.connected = false;
  state.connectedAt = null;
  if (changed) notifyChange();
}

async function connectNow() {
  if (!desiredConfig.enabled) return;
  const url = desiredConfig.url || 'ws://127.0.0.1:3865/ws';
  state.url = url;
  state.enabled = true;

  if (!isLocalWsUrl(url)) {
    state.lastError = 'Relay URL must be ws://127.0.0.1 or ws://localhost';
    state.connected = false;
    notifyChange();
    return;
  }

  if (
    connecting ||
    (socket && (socket.readyState === WebSocket.OPEN || socket.readyState === WebSocket.CONNECTING))
  ) {
    return;
  }

  connecting = true;
  try {
    // Pre-flight health check prevents noisy Chrome Extension WebSocket ERR_CONNECTION_REFUSED logs when Relay is stopped
    const health = await probeRelayHealth(url);
    if (!desiredConfig.enabled) return;
    if (!health || !health.ok) {
      state.connected = false;
      state.connectedAt = null;
      state.lastError = 'Local Relay offline (click Start in Settings)';
      scheduleReconnect();
      return;
    }

    let ws;
    try {
      const token = await getRelayToken();
      if (!token) {
        state.lastError = 'Relay token unavailable (install the Relay Helper or paste the token in Settings)';
        state.connected = false;
        notifyChange();
        scheduleReconnect();
        return;
      }
      const wsUrl = new URL(url);
      wsUrl.searchParams.set('token', token);
      ws = new WebSocket(wsUrl.toString());
    } catch (err) {
      state.lastError = err instanceof Error ? err.message : String(err);
      state.connected = false;
      notifyChange();
      scheduleReconnect();
      return;
    }

    socket = ws;

    ws.onopen = async () => {
      if (socket !== ws) return;
      reconnectAttempts = 0;
      state.connected = true;
      state.connectedAt = Date.now();
      state.lastError = null;

      let tabStatus = { teamsOpen: false, outlookOpen: false, version: '2.2.0' };
      try {
        if (activeHandlers && typeof activeHandlers.getStatus === 'function') {
          tabStatus = await activeHandlers.getStatus();
        }
      } catch {
        // Fallback
      }

      try {
        ws.send(
          JSON.stringify({
            type: 'hello',
            version: tabStatus.version || '2.2.0',
            teamsOpen: Boolean(tabStatus.teamsOpen),
            outlookOpen: Boolean(tabStatus.outlookOpen),
          })
        );
      } catch {
        // Ignore
      }
      notifyChange();
    };

    ws.onmessage = async (evt) => {
      if (socket !== ws) return;
      let msg;
      try {
        msg = JSON.parse(String(evt.data || ''));
      } catch {
        return;
      }

      if (msg.type === 'welcome') {
        state.installedClis = Array.isArray(msg.installedClis) ? msg.installedClis : [];
        notifyChange();
        return;
      }

      if (msg.type === 'ping') {
        let tabStatus = { teamsOpen: false, outlookOpen: false };
        try {
          if (activeHandlers && typeof activeHandlers.getStatus === 'function') {
            tabStatus = await activeHandlers.getStatus();
          }
        } catch {
          // Ignore
        }
        if (ws.readyState === WebSocket.OPEN) {
          ws.send(
            JSON.stringify({
              type: 'pong',
              ts: Date.now(),
              teamsOpen: Boolean(tabStatus.teamsOpen),
              outlookOpen: Boolean(tabStatus.outlookOpen),
            })
          );
        }
        return;
      }

      if (msg.type === 'rpc_request' && msg.id && msg.method) {
        try {
          if (!activeHandlers || typeof activeHandlers.onRpcRequest !== 'function') {
            throw new Error('RPC handler not initialized');
          }
          const data = await activeHandlers.onRpcRequest(msg.method, msg.params || {});
          if (ws.readyState === WebSocket.OPEN) {
            ws.send(JSON.stringify({ type: 'rpc_response', id: msg.id, ok: true, data }));
          }
        } catch (err) {
          if (ws.readyState === WebSocket.OPEN) {
            ws.send(
              JSON.stringify({
                type: 'rpc_response',
                id: msg.id,
                ok: false,
                error: err instanceof Error ? err.message : String(err),
              })
            );
          }
        }
      }
    };

    ws.onerror = () => {
      if (socket !== ws) return;
      state.lastError = 'Local Relay disconnected';
    };

    ws.onclose = () => {
      if (socket !== ws) return;
      socket = null;
      const wasConnected = state.connected;
      state.connected = false;
      state.connectedAt = null;
      if (!wasConnected) {
        // Health check passed but the WS handshake failed → most likely a stale token.
        // Re-fetch from the native host on the next attempt (manual Settings token still wins).
        cachedToken = null;
        chrome.storage.local.remove('m365RelayToken').catch(() => {});
      }
      if (wasConnected || state.lastError) {
        notifyChange();
      }
      if (desiredConfig.enabled) {
        scheduleReconnect();
      }
    };
  } finally {
    connecting = false;
  }
}

export function syncRelayConnection(relayConfig, handlers) {
  if (handlers) {
    activeHandlers = handlers;
  }
  const nextEnabled = Boolean(relayConfig?.enabled);
  const nextUrl = String(relayConfig?.url || 'ws://127.0.0.1:3865/ws').trim();
  const nextToken = String(relayConfig?.token || '').trim() || null;
  const urlChanged = nextUrl !== desiredConfig.url || nextToken !== desiredConfig.token;

  desiredConfig = { enabled: nextEnabled, url: nextUrl, token: nextToken };
  state.enabled = nextEnabled;
  state.url = nextUrl;

  if (!nextEnabled) {
    disconnectRelay();
    return;
  }

  reconnectAttempts = 0;
  clearReconnectTimer();

  if (urlChanged && socket) {
    try {
      socket.close(1000, 'URL changed');
    } catch {
      // Ignore
    }
    socket = null;
  }

  connectNow();
}

export function getRelayState() {
  return {
    enabled: state.enabled,
    connected: state.connected,
    url: state.url,
    installedClis: state.installedClis.slice(),
    connectedAt: state.connectedAt,
    lastError: state.lastError,
  };
}

export async function probeRelayHealth(wsUrl = 'ws://127.0.0.1:3865/ws') {
  try {
    const u = new URL(wsUrl || 'ws://127.0.0.1:3865/ws');
    if (u.hostname !== '127.0.0.1' && u.hostname !== 'localhost') {
      return { ok: false, error: 'Only localhost/127.0.0.1 relay is allowed' };
    }
    const httpUrl = `http://${u.host}/health`;
    const res = await fetch(httpUrl, { signal: AbortSignal.timeout(1500) });
    if (!res.ok) return { ok: false, error: `HTTP ${res.status}` };
    const data = await res.json();
    if (Array.isArray(data.installedClis)) {
      state.installedClis = data.installedClis;
    }
    return data;
  } catch {
    return { ok: false, error: 'Relay not running (click Start in Settings or run: m365-lite service start)' };
  }
}
