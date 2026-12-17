import fs from 'node:fs';
import os from 'node:os';
import crypto from 'node:crypto';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { execFileSync, spawn } from 'node:child_process';
import { DEFAULT_RELAY_PORT } from './relay.mjs';
import { detectInstalledClis } from './cli-llm.mjs';
import { readRelayToken } from './relay-auth.mjs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const BRIDGE_BIN = path.resolve(__dirname, '..', 'bin', 'm365-lite.mjs');
const NATIVE_HOST_SCRIPT = path.resolve(__dirname, 'native-host.mjs');
const EXTENSION_DIR = path.resolve(__dirname, '..', '..', 'extension');

export const CONFIG_DIR = path.join(os.homedir(), '.config', 'm365-lite');
export const PID_FILE = path.join(CONFIG_DIR, 'relay.pid');
export const LOG_FILE = path.join(CONFIG_DIR, 'relay.log');
export const NATIVE_HOST_NAME = 'com.m365lite.relay_manager';
export const LAUNCHD_LABEL = 'com.m365lite.relay';

const LAUNCHD_PLIST = path.join(
  os.homedir(),
  'Library',
  'LaunchAgents',
  `${LAUNCHD_LABEL}.plist`
);
const SYSTEMD_UNIT = path.join(
  os.homedir(),
  '.config',
  'systemd',
  'user',
  'm365-lite-relay.service'
);
const LINUX_AUTOSTART_DESKTOP = path.join(
  os.homedir(),
  '.config',
  'autostart',
  'm365-lite-relay.desktop'
);

function getWindowsStartupVbs() {
  const appData = process.env.APPDATA || path.join(os.homedir(), 'AppData', 'Roaming');
  return path.join(
    appData,
    'Microsoft',
    'Windows',
    'Start Menu',
    'Programs',
    'Startup',
    'M365LiteRelay.vbs'
  );
}

function buildServiceEnv() {
  const extra =
    process.platform === 'win32'
      ? []
      : [
          path.join(os.homedir(), '.local', 'bin'),
          '/opt/homebrew/bin',
          '/usr/local/bin',
          '/usr/bin',
          '/bin',
        ];
  const parts = (process.env.PATH || '').split(path.delimiter).filter(Boolean);
  for (const dir of extra) {
    if (!parts.includes(dir)) parts.push(dir);
  }
  return { ...process.env, PATH: parts.join(path.delimiter) };
}

function ensureConfigDir() {
  fs.mkdirSync(CONFIG_DIR, { recursive: true });
}

function readPid() {
  try {
    const raw = fs.readFileSync(PID_FILE, 'utf8').trim();
    const pid = Number(raw);
    return Number.isInteger(pid) && pid > 1 ? pid : null;
  } catch {
    return null;
  }
}

function isPidAlive(pid) {
  if (!pid) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch {
    return false;
  }
}

function removePidFile() {
  try {
    fs.unlinkSync(PID_FILE);
  } catch {
    // Ignore
  }
}

async function probeHealth(port = DEFAULT_RELAY_PORT, timeoutMs = 1200) {
  try {
    const res = await fetch(`http://127.0.0.1:${port}/health`, {
      signal: AbortSignal.timeout(timeoutMs),
    });
    if (!res.ok) return null;
    return await res.json();
  } catch {
    return null;
  }
}

function escapeXml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function getNativeHostDirs() {
  const home = os.homedir();
  if (process.platform === 'darwin') {
    const appSupport = path.join(home, 'Library', 'Application Support');
    return [
      { browser: 'Chrome', base: path.join(appSupport, 'Google', 'Chrome'), dir: path.join(appSupport, 'Google', 'Chrome', 'NativeMessagingHosts') },
      { browser: 'Brave', base: path.join(appSupport, 'BraveSoftware', 'Brave-Browser'), dir: path.join(appSupport, 'BraveSoftware', 'Brave-Browser', 'NativeMessagingHosts') },
      { browser: 'Edge', base: path.join(appSupport, 'Microsoft Edge'), dir: path.join(appSupport, 'Microsoft Edge', 'NativeMessagingHosts') },
      { browser: 'Arc', base: path.join(appSupport, 'Arc', 'User Data'), dir: path.join(appSupport, 'Arc', 'User Data', 'NativeMessagingHosts') },
    ];
  }
  if (process.platform === 'linux') {
    const cfg = path.join(home, '.config');
    return [
      { browser: 'Chrome', base: path.join(cfg, 'google-chrome'), dir: path.join(cfg, 'google-chrome', 'NativeMessagingHosts') },
      { browser: 'Chromium', base: path.join(cfg, 'chromium'), dir: path.join(cfg, 'chromium', 'NativeMessagingHosts') },
      { browser: 'Brave', base: path.join(cfg, 'BraveSoftware', 'Brave-Browser'), dir: path.join(cfg, 'BraveSoftware', 'Brave-Browser', 'NativeMessagingHosts') },
      { browser: 'Edge', base: path.join(cfg, 'microsoft-edge'), dir: path.join(cfg, 'microsoft-edge', 'NativeMessagingHosts') },
    ];
  }
  return [];
}

export function isAutoStartEnabled() {
  if (process.platform === 'darwin') {
    return fs.existsSync(LAUNCHD_PLIST);
  }
  if (process.platform === 'win32') {
    return fs.existsSync(getWindowsStartupVbs());
  }
  return fs.existsSync(SYSTEMD_UNIT) || fs.existsSync(LINUX_AUTOSTART_DESKTOP);
}

export function isNativeHostInstalled() {
  if (process.platform === 'win32') {
    return fs.existsSync(path.join(CONFIG_DIR, `${NATIVE_HOST_NAME}.json`));
  }
  for (const entry of getNativeHostDirs()) {
    if (fs.existsSync(path.join(entry.dir, `${NATIVE_HOST_NAME}.json`))) {
      return true;
    }
  }
  return false;
}


// Deterministic Chromium GenerateIdForPath algorithm for unpacked extensions
// Works without needing TCC / Full Disk Access to read Chrome Preferences on macOS
export function computeUnpackedExtensionId(extDir = EXTENSION_DIR) {
  try {
    let resolved = fs.existsSync(extDir) ? fs.realpathSync(extDir) : path.resolve(extDir);
    let bytes;
    if (process.platform === 'win32') {
      // Chromium normalizes Windows drive letters to uppercase and hashes UTF-16LE
      if (/^[a-z]:/.test(resolved)) {
        resolved = resolved[0].toUpperCase() + resolved.slice(1);
      }
      bytes = Buffer.from(resolved, 'utf16le');
    } else {
      bytes = Buffer.from(resolved, 'utf8');
    }
    const hex = crypto.createHash('sha256').update(bytes).digest('hex').slice(0, 32);
    const map = 'abcdefghijklmnop';
    return Array.from(hex, (ch) => map[parseInt(ch, 16)]).join('');
  } catch {
    return null;
  }
}

export function detectChromeExtensionIds() {
  const found = new Set();
  const computed = computeUnpackedExtensionId(EXTENSION_DIR);
  if (computed && /^[a-p]{32}$/.test(computed)) {
    found.add(computed);
  }
  const home = os.homedir();
  const bases = [];

  if (process.platform === 'darwin') {
    const appSupport = path.join(home, 'Library', 'Application Support');
    bases.push(
      path.join(appSupport, 'Google', 'Chrome'),
      path.join(appSupport, 'BraveSoftware', 'Brave-Browser'),
      path.join(appSupport, 'Microsoft Edge'),
      path.join(appSupport, 'Arc', 'User Data')
    );
  } else if (process.platform === 'win32') {
    const localAppData = process.env.LOCALAPPDATA || path.join(home, 'AppData', 'Local');
    bases.push(
      path.join(localAppData, 'Google', 'Chrome', 'User Data'),
      path.join(localAppData, 'BraveSoftware', 'Brave-Browser', 'User Data'),
      path.join(localAppData, 'Microsoft', 'Edge', 'User Data')
    );
  } else {
    const cfg = path.join(home, '.config');
    bases.push(
      path.join(cfg, 'google-chrome'),
      path.join(cfg, 'chromium'),
      path.join(cfg, 'BraveSoftware', 'Brave-Browser'),
      path.join(cfg, 'microsoft-edge')
    );
  }

  for (const base of bases) {
    if (!fs.existsSync(base)) continue;
    let entries = [];
    try {
      entries = fs.readdirSync(base, { withFileTypes: true });
    } catch {
      continue;
    }

    for (const ent of entries) {
      if (!ent.isDirectory()) continue;
      if (ent.name !== 'Default' && !ent.name.startsWith('Profile ')) continue;

      for (const prefName of ['Secure Preferences', 'Preferences']) {
        const prefPath = path.join(base, ent.name, prefName);
        if (!fs.existsSync(prefPath)) continue;
        try {
          const data = JSON.parse(fs.readFileSync(prefPath, 'utf8'));
          const settings = data?.extensions?.settings || {};
          for (const [id, info] of Object.entries(settings)) {
            if (!/^[a-p]{32}$/.test(id)) continue;
            const name = String(info?.manifest?.name || '');
            const extPath = String(info?.path || '');
            if (
              name.toLowerCase().includes('m365 lite') ||
              extPath.toLowerCase().includes('m365-lite')
            ) {
              found.add(id);
            }
          }
        } catch {
          // Ignore unreadable or locked preferences file
        }
      }
    }
  }

  return Array.from(found);
}

export async function getServiceStatus({ port = DEFAULT_RELAY_PORT } = {}) {
  const health = await probeHealth(port);
  let pid = readPid();
  if (pid && !isPidAlive(pid)) {
    removePidFile();
    pid = null;
  }

  return {
    ok: true,
    platform: process.platform,
    running: Boolean(health?.ok),
    pid,
    port,
    autostart: isAutoStartEnabled(),
    nativeHostInstalled: isNativeHostInstalled(),
    extensionConnected: Boolean(health?.extensionConnected),
    installedClis: Array.isArray(health?.installedClis)
      ? health.installedClis
      : Object.keys(detectInstalledClis()),
    logFile: LOG_FILE,
  };
}

function tryLaunchctl(args) {
  try {
    execFileSync('launchctl', args, { stdio: 'ignore' });
    return true;
  } catch {
    return false;
  }
}

export async function startRelayService({ port = DEFAULT_RELAY_PORT } = {}) {
  const existing = await probeHealth(port);
  if (existing?.ok) {
    return { ...(await getServiceStatus({ port })), alreadyRunning: true };
  }

  ensureConfigDir();

  // If macOS LaunchAgent is configured, start via launchctl so launchd stays in sync
  if (process.platform === 'darwin' && fs.existsSync(LAUNCHD_PLIST) && typeof process.getuid === 'function') {
    const domain = `gui/${process.getuid()}`;
    tryLaunchctl(['bootout', `${domain}/${LAUNCHD_LABEL}`]);
    tryLaunchctl(['bootstrap', domain, LAUNCHD_PLIST]);
    tryLaunchctl(['kickstart', '-k', `${domain}/${LAUNCHD_LABEL}`]);
  } else {
    const logFd = fs.openSync(LOG_FILE, 'a');
    try {
      const child = spawn(process.execPath, [BRIDGE_BIN, 'relay', '--port', String(port)], {
        detached: true,
        windowsHide: true,
        stdio: ['ignore', logFd, logFd],
        env: buildServiceEnv(),
      });
      child.unref();
      if (child.pid) {
        fs.writeFileSync(PID_FILE, `${child.pid}\n`, 'utf8');
      }
    } finally {
      fs.closeSync(logFd);
    }
  }

  // Wait up to 5s for relay HTTP /health to come online
  const deadline = Date.now() + 5000;
  while (Date.now() < deadline) {
    const health = await probeHealth(port, 400);
    if (health?.ok) {
      return { ...(await getServiceStatus({ port })), started: true };
    }
    await new Promise((r) => setTimeout(r, 150));
  }

  const status = await getServiceStatus({ port });
  return {
    ...status,
    ok: status.running,
    error: status.running ? undefined : `Relay did not respond on 127.0.0.1:${port}. Check ${LOG_FILE}`,
  };
}

export async function stopRelayService({ port = DEFAULT_RELAY_PORT } = {}) {
  if (process.platform === 'darwin' && typeof process.getuid === 'function') {
    const domain = `gui/${process.getuid()}`;
    tryLaunchctl(['bootout', `${domain}/${LAUNCHD_LABEL}`]);
  }

  const pid = readPid();
  if (pid && isPidAlive(pid)) {
    try {
      process.kill(pid, 'SIGTERM');
    } catch {
      // Ignore
    }
    const deadline = Date.now() + 2000;
    while (Date.now() < deadline && isPidAlive(pid)) {
      await new Promise((r) => setTimeout(r, 100));
    }
    if (isPidAlive(pid)) {
      try {
        process.kill(pid, 'SIGKILL');
      } catch {
        // Ignore
      }
    }
  }
  removePidFile();

  // If still responding (e.g., started manually in a terminal), ask it to shut down cleanly
  const stillUp = await probeHealth(port, 500);
  if (stillUp?.ok) {
    try {
      await fetch(`http://127.0.0.1:${port}/control/shutdown`, {
        method: 'POST',
        headers: { Authorization: `Bearer ${readRelayToken() || ''}` },
        signal: AbortSignal.timeout(1500),
      });
    } catch {
      // Connection closes immediately on shutdown
    }
    const deadline = Date.now() + 2000;
    while (Date.now() < deadline) {
      const check = await probeHealth(port, 250);
      if (!check) break;
      await new Promise((r) => setTimeout(r, 120));
    }
  }

  const status = await getServiceStatus({ port });
  return { ...status, stopped: !status.running };
}

export async function restartRelayService({ port = DEFAULT_RELAY_PORT } = {}) {
  await stopRelayService({ port });
  await new Promise((r) => setTimeout(r, 200));
  return startRelayService({ port });
}

export async function enableAutoStart({ port = DEFAULT_RELAY_PORT } = {}) {
  ensureConfigDir();
  const env = buildServiceEnv();

  if (process.platform === 'darwin') {
    fs.mkdirSync(path.dirname(LAUNCHD_PLIST), { recursive: true });
    const plist = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key>
  <string>${escapeXml(LAUNCHD_LABEL)}</string>
  <key>ProgramArguments</key>
  <array>
    <string>${escapeXml(process.execPath)}</string>
    <string>${escapeXml(BRIDGE_BIN)}</string>
    <string>relay</string>
    <string>--port</string>
    <string>${escapeXml(String(port))}</string>
  </array>
  <key>EnvironmentVariables</key>
  <dict>
    <key>PATH</key>
    <string>${escapeXml(env.PATH)}</string>
  </dict>
  <key>RunAtLoad</key>
  <true/>
  <key>KeepAlive</key>
  <dict>
    <key>SuccessfulExit</key>
    <false/>
  </dict>
  <key>ThrottleInterval</key>
  <integer>10</integer>
  <key>StandardOutPath</key>
  <string>${escapeXml(LOG_FILE)}</string>
  <key>StandardErrorPath</key>
  <string>${escapeXml(LOG_FILE)}</string>
</dict>
</plist>
`;
    fs.writeFileSync(LAUNCHD_PLIST, plist, 'utf8');
    return { ...(await getServiceStatus({ port })), autostart: true, plist: LAUNCHD_PLIST };
  }

  if (process.platform === 'win32') {
    const vbsPath = getWindowsStartupVbs();
    fs.mkdirSync(path.dirname(vbsPath), { recursive: true });
    const cmd = `"""${process.execPath}"" ""${BRIDGE_BIN}"" relay --port ${port}"`;
    const vbs = `Set WshShell = CreateObject("WScript.Shell")\r\nWshShell.Run ${cmd}, 0, False\r\n`;
    fs.writeFileSync(vbsPath, vbs, 'utf8');
    return { ...(await getServiceStatus({ port })), autostart: true, startupFile: vbsPath };
  }

  // Linux: systemd user service + desktop autostart fallback
  fs.mkdirSync(path.dirname(SYSTEMD_UNIT), { recursive: true });
  const unit = `[Unit]
Description=M365 Lite Local Relay
After=network.target

[Service]
ExecStart="${process.execPath}" "${BRIDGE_BIN}" relay --port ${port}
Environment=PATH=${env.PATH}
Restart=on-failure
StandardOutput=append:${LOG_FILE}
StandardError=append:${LOG_FILE}

[Install]
WantedBy=default.target
`;
  fs.writeFileSync(SYSTEMD_UNIT, unit, 'utf8');
  try {
    execFileSync('systemctl', ['--user', 'daemon-reload'], { stdio: 'ignore' });
    execFileSync('systemctl', ['--user', 'enable', 'm365-lite-relay.service'], { stdio: 'ignore' });
  } catch {
    fs.mkdirSync(path.dirname(LINUX_AUTOSTART_DESKTOP), { recursive: true });
    const desktop = `[Desktop Entry]
Type=Application
Name=M365 Lite Local Relay
Exec="${process.execPath}" "${BRIDGE_BIN}" relay --port ${port}
Hidden=false
NoDisplay=true
X-GNOME-Autostart-enabled=true
`;
    fs.writeFileSync(LINUX_AUTOSTART_DESKTOP, desktop, 'utf8');
  }

  return { ...(await getServiceStatus({ port })), autostart: true };
}

export async function disableAutoStart({ port = DEFAULT_RELAY_PORT } = {}) {
  if (process.platform === 'darwin') {
    if (typeof process.getuid === 'function') {
      tryLaunchctl(['bootout', `gui/${process.getuid()}/${LAUNCHD_LABEL}`]);
    }
    try {
      fs.unlinkSync(LAUNCHD_PLIST);
    } catch {
      // Ignore
    }
  } else if (process.platform === 'win32') {
    try {
      fs.unlinkSync(getWindowsStartupVbs());
    } catch {
      // Ignore
    }
  } else {
    try {
      execFileSync('systemctl', ['--user', 'disable', 'm365-lite-relay.service'], { stdio: 'ignore' });
    } catch {
      // Ignore
    }
    for (const f of [SYSTEMD_UNIT, LINUX_AUTOSTART_DESKTOP]) {
      try {
        fs.unlinkSync(f);
      } catch {
        // Ignore
      }
    }
  }

  return { ...(await getServiceStatus({ port })), autostart: false };
}

export function readRelayLogs(maxLines = 40) {
  if (!fs.existsSync(LOG_FILE)) {
    return { ok: true, logFile: LOG_FILE, lines: [] };
  }
  const stat = fs.statSync(LOG_FILE);
  const readBytes = Math.min(stat.size, 32 * 1024);
  const fd = fs.openSync(LOG_FILE, 'r');
  try {
    const buf = Buffer.alloc(readBytes);
    fs.readSync(fd, buf, 0, readBytes, Math.max(0, stat.size - readBytes));
    const lines = buf
      .toString('utf8')
      .split(/\r?\n/)
      .filter((l) => l.length > 0)
      .slice(-Math.max(1, Math.min(200, Number(maxLines) || 40)));
    return { ok: true, logFile: LOG_FILE, lines };
  } finally {
    fs.closeSync(fd);
  }
}

export function installNativeMessagingHost({ extensionIds = [] } = {}) {
  ensureConfigDir();
  const detected = detectChromeExtensionIds();
  const allIds = Array.from(
    new Set(
      [...extensionIds, ...detected]
        .map((id) => String(id || '').trim().toLowerCase())
        .filter((id) => /^[a-p]{32}$/.test(id))
    )
  );

  if (allIds.length === 0) {
    throw new Error(
      'Could not auto-detect M365 Lite Chrome Extension ID. Load the extension in chrome://extensions first, or pass --extension-id <32-char-id>.'
    );
  }

  const allowedOrigins = allIds.map((id) => `chrome-extension://${id}/`);
  let wrapperPath;

  if (process.platform === 'win32') {
    wrapperPath = path.join(CONFIG_DIR, 'm365-lite-native-host.bat');
    const bat = `@echo off\r\n"${process.execPath}" "${NATIVE_HOST_SCRIPT}"\r\n`;
    fs.writeFileSync(wrapperPath, bat, 'utf8');

    const manifestPath = path.join(CONFIG_DIR, `${NATIVE_HOST_NAME}.json`);
    const manifest = {
      name: NATIVE_HOST_NAME,
      description: 'M365 Lite Local Relay Manager',
      path: wrapperPath,
      type: 'stdio',
      allowed_origins: allowedOrigins,
    };
    fs.writeFileSync(manifestPath, JSON.stringify(manifest, null, 2) + '\n', 'utf8');

    const regKeys = [
      `HKCU\\Software\\Google\\Chrome\\NativeMessagingHosts\\${NATIVE_HOST_NAME}`,
      `HKCU\\Software\\Microsoft\\Edge\\NativeMessagingHosts\\${NATIVE_HOST_NAME}`,
      `HKCU\\Software\\BraveSoftware\\Brave-Browser\\NativeMessagingHosts\\${NATIVE_HOST_NAME}`,
    ];
    for (const key of regKeys) {
      try {
        execFileSync('reg', ['add', key, '/ve', '/t', 'REG_SZ', '/d', manifestPath, '/f'], {
          stdio: 'ignore',
        });
      } catch {
        // Ignore if browser key fails
      }
    }

    return { ok: true, extensionIds: allIds, wrapperPath, manifests: [manifestPath] };
  }

  // macOS & Linux wrapper using exact resolved node path
  wrapperPath = path.join(CONFIG_DIR, 'm365-lite-native-host.sh');
  const sh = `#!/bin/sh\nexec "${process.execPath}" "${NATIVE_HOST_SCRIPT}"\n`;
  fs.writeFileSync(wrapperPath, sh, { mode: 0o755 });
  fs.chmodSync(wrapperPath, 0o755);

  const manifest = {
    name: NATIVE_HOST_NAME,
    description: 'M365 Lite Local Relay Manager',
    path: wrapperPath,
    type: 'stdio',
    allowed_origins: allowedOrigins,
  };

  const written = [];
  const skipped = [];
  const targets = getNativeHostDirs();
  for (const t of targets) {
    try {
      if (!fs.existsSync(t.base) && t.browser !== 'Chrome') continue;
      fs.mkdirSync(t.dir, { recursive: true });
      const outPath = path.join(t.dir, `${NATIVE_HOST_NAME}.json`);
      fs.writeFileSync(outPath, JSON.stringify(manifest, null, 2) + '\n', 'utf8');
      written.push(outPath);
    } catch (err) {
      skipped.push({ browser: t.browser, error: err instanceof Error ? err.message : String(err) });
    }
  }

  if (written.length === 0) {
    throw new Error(
      `Could not write NativeMessagingHosts manifest (permission denied on all browsers): ${skipped.map((s) => s.browser + ": " + s.error).join("; ")}`
    );
  }

  return { ok: true, extensionIds: allIds, wrapperPath, manifests: written, skipped };
}

export function uninstallNativeMessagingHost() {
  const removed = [];
  if (process.platform === 'win32') {
    for (const f of [
      path.join(CONFIG_DIR, 'm365-lite-native-host.bat'),
      path.join(CONFIG_DIR, `${NATIVE_HOST_NAME}.json`),
    ]) {
      try {
        fs.unlinkSync(f);
        removed.push(f);
      } catch {}
    }
    const regKeys = [
      `HKCU\\Software\\Google\\Chrome\\NativeMessagingHosts\\${NATIVE_HOST_NAME}`,
      `HKCU\\Software\\Microsoft\\Edge\\NativeMessagingHosts\\${NATIVE_HOST_NAME}`,
      `HKCU\\Software\\BraveSoftware\\Brave-Browser\\NativeMessagingHosts\\${NATIVE_HOST_NAME}`,
    ];
    for (const key of regKeys) {
      try {
        execFileSync('reg', ['delete', key, '/f'], { stdio: 'ignore' });
      } catch {}
    }
  } else {
    try {
      fs.unlinkSync(path.join(CONFIG_DIR, 'm365-lite-native-host.sh'));
      removed.push(path.join(CONFIG_DIR, 'm365-lite-native-host.sh'));
    } catch {}
    for (const t of getNativeHostDirs()) {
      const f = path.join(t.dir, `${NATIVE_HOST_NAME}.json`);
      try {
        fs.unlinkSync(f);
        removed.push(f);
      } catch {}
    }
  }
  return { ok: true, removed };
}
