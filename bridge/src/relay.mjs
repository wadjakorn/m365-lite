import http from 'node:http';
import crypto from 'node:crypto';
import { WebSocketServer } from 'ws';
import { detectInstalledClis, runCliCompletion } from './cli-llm.mjs';
import { ensureRelayToken, tokensEqual } from './relay-auth.mjs';

export const DEFAULT_RELAY_HOST = '127.0.0.1';
export const DEFAULT_RELAY_PORT = Number(process.env.M365_LITE_RELAY_PORT || 3865);

const LOOPBACK_HOSTNAMES = new Set(['127.0.0.1', 'localhost', '[::1]']);

// Pin the extension origin with M365_LITE_EXTENSION_ID (comma-separated) when set.
function allowedExtensionIds() {
  return String(process.env.M365_LITE_EXTENSION_ID || '')
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
}

export function isAllowedOrigin(origin) {
  if (!origin) return true; // CLI / curl / Node client (still needs the bearer token)
  let u;
  try {
    u = new URL(origin);
  } catch {
    return false;
  }
  if (u.protocol === 'chrome-extension:' || u.protocol === 'moz-extension:') {
    const pinned = allowedExtensionIds();
    return pinned.length === 0 || pinned.includes(u.hostname);
  }
  return u.protocol === 'http:' && LOOPBACK_HOSTNAMES.has(u.hostname);
}

// DNS-rebinding guard: the Host header must name the loopback interface.
export function isAllowedHost(hostHeader) {
  if (!hostHeader) return false;
  let u;
  try {
    u = new URL(`http://${hostHeader}`);
  } catch {
    return false;
  }
  return LOOPBACK_HOSTNAMES.has(u.hostname);
}

function bearerFrom(req) {
  const h = String(req.headers.authorization || '');
  return h.startsWith('Bearer ') ? h.slice(7).trim() : '';
}

function setCorsHeaders(req, res) {
  const origin = req.headers.origin;
  if (origin && isAllowedOrigin(origin)) {
    res.setHeader('Access-Control-Allow-Origin', origin);
    res.setHeader('Vary', 'Origin');
  }
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, Authorization');
}

function readJsonBody(req, maxBytes = 1024 * 1024) {
  return new Promise((resolve, reject) => {
    let total = 0;
    const chunks = [];
    req.on('data', (chunk) => {
      total += chunk.length;
      if (total > maxBytes) {
        reject(new Error('Request body too large'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      try {
        const raw = Buffer.concat(chunks).toString('utf8').trim();
        resolve(raw ? JSON.parse(raw) : {});
      } catch {
        reject(new Error('Invalid JSON body'));
      }
    });
    req.on('error', reject);
  });
}

function sendJson(res, status, payload) {
  res.statusCode = status;
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.end(JSON.stringify(payload, null, 2));
}

export async function startRelayServer({
  host = DEFAULT_RELAY_HOST,
  port = DEFAULT_RELAY_PORT,
  silent = false,
  token = ensureRelayToken(),
} = {}) {
  let activeExtSocket = null;
  let closeRelay = () => Promise.resolve();
  let extInfo = null;
  const pendingRpc = new Map();

  function callExtensionRpc(method, params = {}, timeoutMs = 25_000) {
    if (!activeExtSocket || activeExtSocket.readyState !== 1) {
      return Promise.reject(
        new Error('Chrome Extension is not connected to Local Relay. Enable Local Relay in M365 Lite Settings.')
      );
    }

    const id = crypto.randomUUID();
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        pendingRpc.delete(id);
        reject(new Error(`Extension RPC "${method}" timed out after ${timeoutMs}ms`));
      }, timeoutMs);

      pendingRpc.set(id, { resolve, reject, timer });
      activeExtSocket.send(JSON.stringify({ type: 'rpc_request', id, method, params }));
    });
  }

  const server = http.createServer(async (req, res) => {
    const origin = req.headers.origin;
    if (!isAllowedHost(req.headers.host) || !isAllowedOrigin(origin)) {
      sendJson(res, 403, { error: 'Origin or Host not allowed' });
      return;
    }
    setCorsHeaders(req, res);

    if (req.method === 'OPTIONS') {
      res.statusCode = 204;
      res.end();
      return;
    }

    const url = new URL(req.url || '/', `http://${host}:${port}`);

    // Everything except /health requires the shared bearer token.
    if (url.pathname !== '/health' && !tokensEqual(bearerFrom(req), token)) {
      sendJson(res, 401, { error: 'Missing or invalid relay token' });
      return;
    }

    try {
      if (req.method === 'GET' && url.pathname === '/health') {
        sendJson(res, 200, {
          ok: true,
          host,
          port,
          extensionConnected: Boolean(activeExtSocket && activeExtSocket.readyState === 1),
          installedClis: Object.keys(detectInstalledClis()),
        });
        return;
      }

      if (req.method === 'POST' && url.pathname === '/v1/chat/completions') {
        const body = await readJsonBody(req);
        const completion = await runCliCompletion({
          model: body.model || 'auto',
          messages: body.messages || [],
        });
        sendJson(res, 200, completion);
        return;
      }

      if (req.method === 'POST' && url.pathname === '/rpc') {
        const body = await readJsonBody(req);
        if (!body.method) {
          sendJson(res, 400, { error: 'method is required' });
          return;
        }
        const data = await callExtensionRpc(body.method, body.params || {}, body.timeoutMs || 25_000);
        sendJson(res, 200, { ok: true, data });
        return;
      }

      if (req.method === 'POST' && url.pathname === '/control/shutdown') {
        const remote = req.socket?.remoteAddress || '';
        const isLoopback = remote === '127.0.0.1' || remote === '::1' || remote === '::ffff:127.0.0.1';
        if (!isLoopback) {
          sendJson(res, 403, { error: 'Loopback only' });
          return;
        }
        sendJson(res, 200, { ok: true, stopping: true });
        setTimeout(() => {
          closeRelay().then(() => {
            if (!silent) process.exit(0);
          });
        }, 40);
        return;
      }

      sendJson(res, 404, { error: `Not found: ${url.pathname}` });
    } catch (err) {
      sendJson(res, 500, {
        error: err instanceof Error ? err.message : String(err),
      });
    }
  });

  const wss = new WebSocketServer({ noServer: true });

  server.on('upgrade', (req, socket, head) => {
    const url = new URL(req.url || '/', `http://${host}:${port}`);
    const origin = req.headers.origin || '';
    const isExtensionOrigin = /^(chrome|moz)-extension:\/\//.test(origin);
    if (
      url.pathname !== '/ws' ||
      !isAllowedHost(req.headers.host) ||
      !isExtensionOrigin ||
      !isAllowedOrigin(origin) ||
      !tokensEqual(url.searchParams.get('token') || '', token)
    ) {
      socket.write('HTTP/1.1 403 Forbidden\r\n\r\n');
      socket.destroy();
      return;
    }
    wss.handleUpgrade(req, socket, head, (ws) => {
      wss.emit('connection', ws, req);
    });
  });

  wss.on('connection', (ws) => {
    if (activeExtSocket && activeExtSocket !== ws) {
      activeExtSocket.close(1000, 'Replaced by newer extension connection');
    }
    activeExtSocket = ws;
    extInfo = { connectedAt: new Date().toISOString() };
    if (!silent) console.error('[m365-relay] Chrome Extension connected via WebSocket');

    ws.on('message', (raw) => {
      let msg;
      try {
        msg = JSON.parse(raw.toString('utf8'));
      } catch {
        return;
      }

      if (msg.type === 'hello') {
        extInfo = {
          ...extInfo,
          version: msg.version || 'unknown',
          teamsOpen: Boolean(msg.teamsOpen),
          outlookOpen: Boolean(msg.outlookOpen),
        };
        ws.send(
          JSON.stringify({
            type: 'welcome',
            installedClis: Object.keys(detectInstalledClis()),
          })
        );
      } else if (msg.type === 'pong') {
        if (msg.teamsOpen !== undefined || msg.outlookOpen !== undefined) {
          extInfo = {
            ...extInfo,
            teamsOpen: Boolean(msg.teamsOpen),
            outlookOpen: Boolean(msg.outlookOpen),
          };
        }
      } else if (msg.type === 'rpc_response' && msg.id && pendingRpc.has(msg.id)) {
        const entry = pendingRpc.get(msg.id);
        pendingRpc.delete(msg.id);
        clearTimeout(entry.timer);
        if (msg.ok) {
          entry.resolve(msg.data);
        } else {
          entry.reject(new Error(msg.error || 'Extension RPC error'));
        }
      }
    });

    ws.on('close', () => {
      if (activeExtSocket === ws) {
        activeExtSocket = null;
        extInfo = null;
        if (!silent) console.error('[m365-relay] Chrome Extension disconnected');
      }
      for (const [id, entry] of pendingRpc.entries()) {
        clearTimeout(entry.timer);
        entry.reject(new Error('Chrome Extension disconnected before replying'));
        pendingRpc.delete(id);
      }
    });
  });

  // 20s WebSocket heartbeat keeps Chrome MV3 Service Worker alive cleanly
  const heartbeat = setInterval(() => {
    if (activeExtSocket && activeExtSocket.readyState === 1) {
      activeExtSocket.send(JSON.stringify({ type: 'ping', ts: Date.now() }));
    }
  }, 20_000);
  heartbeat.unref();

  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(port, host, resolve);
  });

  if (!silent) {
    const clis = Object.keys(detectInstalledClis());
    console.error(`[m365-relay] Listening on http://${host}:${port}`);
    console.error(`[m365-relay] WebSocket: ws://${host}:${port}/ws`);
    console.error(`[m365-relay] CLI LLM Endpoint: http://${host}:${port}/v1/chat/completions`);
    console.error(`[m365-relay] Detected AI CLIs: ${clis.length ? clis.join(', ') : 'none'}`);
  }

  let closingPromise = null;

  closeRelay = () => {
      if (closingPromise) return closingPromise;
      closingPromise = new Promise((resolve) => {
        clearInterval(heartbeat);

        for (const [id, entry] of pendingRpc.entries()) {
          clearTimeout(entry.timer);
          entry.reject(new Error("Relay server shutting down"));
          pendingRpc.delete(id);
        }

        for (const client of wss.clients) {
          try {
            client.terminate();
          } catch {}
        }
        activeExtSocket = null;

        try {
          wss.close();
        } catch {}

        let finished = false;
        const done = () => {
          if (finished) return;
          finished = true;
          clearTimeout(forceTimer);
          resolve();
        };

        const forceTimer = setTimeout(done, 1500);
        forceTimer.unref();

        server.close(done);
        if (typeof server.closeAllConnections === "function") {
          server.closeAllConnections();
        }
      });
      return closingPromise;
  };

  return {
    server,
    wss,
    close: closeRelay,
  };
}
