#!/usr/bin/env node
// Chrome Native Messaging Host for M365 Lite Local Relay Manager
// Strictly allowlisted actions: status, start, stop, restart, enable_autostart, disable_autostart, logs, get_token

import {
  disableAutoStart,
  enableAutoStart,
  getServiceStatus,
  readRelayLogs,
  restartRelayService,
  startRelayService,
  stopRelayService,
} from './service.mjs';
import { DEFAULT_RELAY_PORT } from './relay.mjs';
import { ensureRelayToken } from './relay-auth.mjs';

function writeNativeMessage(obj) {
  const json = Buffer.from(JSON.stringify(obj), 'utf8');
  const header = Buffer.alloc(4);
  header.writeUInt32LE(json.length, 0);
  process.stdout.write(Buffer.concat([header, json]));
}

function readOneNativeMessage() {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let totalLen = 0;
    let expectedLen = null;

    const cleanup = () => {
      process.stdin.off('data', onData);
      process.stdin.off('end', onEnd);
      process.stdin.off('error', onError);
    };

    const onError = (err) => {
      cleanup();
      reject(err);
    };

    const onEnd = () => {
      cleanup();
      resolve(null);
    };

    const onData = (chunk) => {
      chunks.push(chunk);
      totalLen += chunk.length;

      if (expectedLen === null && totalLen >= 4) {
        const buf = Buffer.concat(chunks, totalLen);
        expectedLen = buf.readUInt32LE(0);
        if (expectedLen === 0 || expectedLen > 64 * 1024) {
          cleanup();
          reject(new Error(`Invalid native message length: ${expectedLen}`));
          return;
        }
      }

      if (expectedLen !== null && totalLen >= 4 + expectedLen) {
        const buf = Buffer.concat(chunks, totalLen);
        const body = buf.subarray(4, 4 + expectedLen).toString('utf8');
        cleanup();
        try {
          resolve(JSON.parse(body));
        } catch {
          reject(new Error('Invalid JSON in native message'));
        }
      }
    };

    process.stdin.on('data', onData);
    process.stdin.on('end', onEnd);
    process.stdin.on('error', onError);
  });
}

async function handleAction(msg) {
  const action = String(msg?.action || 'status').trim();
  const port = Number.isInteger(Number(msg?.port)) && Number(msg.port) > 1024 && Number(msg.port) < 65535
    ? Number(msg.port)
    : DEFAULT_RELAY_PORT;

  switch (action) {
    case 'status':
      return getServiceStatus({ port });
    case 'start':
      return startRelayService({ port });
    case 'stop':
      return stopRelayService({ port });
    case 'restart':
      return restartRelayService({ port });
    case 'enable_autostart':
      return enableAutoStart({ port });
    case 'disable_autostart':
      return disableAutoStart({ port });
    case 'get_token':
      // Only reachable by extension IDs listed in the native host manifest (allowed_origins).
      return { ok: true, token: ensureRelayToken() };
    case 'logs':
      return readRelayLogs(msg?.lines || 40);
    default:
      return { ok: false, error: `Unsupported action: ${action}` };
  }
}

async function main() {
  try {
    const msg = await readOneNativeMessage();
    if (!msg) {
      process.exit(0);
    }
    const result = await handleAction(msg);
    writeNativeMessage(result);
  } catch (err) {
    writeNativeMessage({
      ok: false,
      error: err instanceof Error ? err.message : String(err),
    });
  } finally {
    // Allow stdout flush before exit
    setTimeout(() => process.exit(0), 20);
  }
}

main();
