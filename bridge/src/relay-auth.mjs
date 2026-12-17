// Shared secret between the Local Relay, its Node clients (MCP / CLI) and the Chrome Extension.
// Stored at ~/.config/m365-lite/relay-token with 0600 permissions (on Windows it relies on the
// user-profile ACL). The Extension obtains it via
// the Native Messaging host (action: get_token) or from a value pasted into Settings.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';

export const TOKEN_FILE = path.join(os.homedir(), '.config', 'm365-lite', 'relay-token');

export function readRelayToken() {
  try {
    const t = fs.readFileSync(TOKEN_FILE, 'utf8').trim();
    return t.length >= 32 ? t : null;
  } catch {
    return null;
  }
}

export function ensureRelayToken() {
  const existing = readRelayToken();
  if (existing) return existing;
  const token = crypto.randomBytes(32).toString('base64url');
  fs.mkdirSync(path.dirname(TOKEN_FILE), { recursive: true, mode: 0o700 });
  try {
    // 'wx' = exclusive create: if the relay and the native host race on first run, one wins
    // and the other re-reads the winner's token instead of overwriting it.
    fs.writeFileSync(TOKEN_FILE, token + '\n', { mode: 0o600, flag: 'wx' });
  } catch (err) {
    if (err?.code !== 'EEXIST') throw err;
    const winner = readRelayToken();
    if (winner) return winner;
    throw new Error(`Relay token file ${TOKEN_FILE} exists but is invalid; delete it and restart the relay`);
  }
  return token;
}

export function tokensEqual(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string') return false;
  const ba = Buffer.from(a);
  const bb = Buffer.from(b);
  return ba.length === bb.length && crypto.timingSafeEqual(ba, bb);
}
