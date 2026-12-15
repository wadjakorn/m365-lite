// WebSocket client connecting the Chrome Extension MV3 Service Worker
// to the local M365 Lite Relay (ws://127.0.0.1:3865/ws) for zero-Playwright MCP/CLI RPC.

let socket = null;
let reconnectTimer = null;
let reconnectAttempts = 0;
let desiredConfig = { enabled: false, url: 'ws://127.0.0.1:3865/ws' };
let activeHandlers = null;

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
  const delay = Math.min(30_000, 4_000 * Math.pow(1.6, Math.min(reconnectAttempts, 5)));
  reconnectAttempts++;
  reconnectTimer = setTimeout(() => {
    reconnectTimer = null;
    connectNow();
  }, delay);
}

export function disconnectRelay() {
  clearReconnectTimer();
  reconnectAttempts = 0;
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

function connectNow() {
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

  if (socket && (socket.readyState === WebSocket.OPEN || socket.readyState === WebSocket.CONNECTING)) {
    return;
  }

  let ws;
  try {
    ws = new WebSocket(url);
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

    let tabStatus = { teamsOpen: false, outlookOpen: false, version: '2.1.0' };
    try {
      if (activeHandlers && typeof activeHandlers.getStatus === 'function') {
        tabStatus = await activeHandlers.getStatus();
      }
    } catch {
      // Fallback to default tabStatus
    }

    try {
      ws.send(
        JSON.stringify({
          type: 'hello',
          version: tabStatus.version || '2.1.0',
          teamsOpen: Boolean(tabStatus.teamsOpen),
          outlookOpen: Boolean(tabStatus.outlookOpen),
        })
      );
    } catch {
      // Ignore send failure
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
    state.lastError = 'Local Relay offline (run: m365-lite relay)';
  };

  ws.onclose = () => {
    if (socket !== ws) return;
    socket = null;
    const wasConnected = state.connected;
    state.connected = false;
    state.connectedAt = null;
    if (wasConnected || state.lastError) {
      notifyChange();
    }
    if (desiredConfig.enabled) {
      scheduleReconnect();
    }
  };
}

export function syncRelayConnection(relayConfig, handlers) {
  if (handlers) {
    activeHandlers = handlers;
  }
  const nextEnabled = Boolean(relayConfig?.enabled);
  const nextUrl = String(relayConfig?.url || 'ws://127.0.0.1:3865/ws').trim();
  const urlChanged = nextUrl !== desiredConfig.url;

  desiredConfig = { enabled: nextEnabled, url: nextUrl };
  state.enabled = nextEnabled;
  state.url = nextUrl;

  if (!nextEnabled) {
    disconnectRelay();
    return;
  }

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
    const res = await fetch(httpUrl, { signal: AbortSignal.timeout(2_500) });
    if (!res.ok) return { ok: false, error: `HTTP ${res.status}` };
    const data = await res.json();
    if (Array.isArray(data.installedClis)) {
      state.installedClis = data.installedClis;
    }
    return data;
  } catch {
    return { ok: false, error: 'Relay not running (start with: m365-lite relay)' };
  }
}
