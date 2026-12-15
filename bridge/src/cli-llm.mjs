import { spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';

const EXTRA_BIN_DIRS = [
  path.join(os.homedir(), '.local', 'bin'),
  '/opt/homebrew/bin',
  '/usr/local/bin',
];

function buildEnv() {
  const curPath = process.env.PATH || '';
  const parts = curPath.split(path.delimiter).filter(Boolean);
  for (const dir of EXTRA_BIN_DIRS) {
    if (!parts.includes(dir)) parts.push(dir);
  }
  return { ...process.env, PATH: parts.join(path.delimiter) };
}

function findBinary(name) {
  const env = buildEnv();
  const dirs = env.PATH.split(path.delimiter).filter(Boolean);
  for (const dir of dirs) {
    const candidate = path.join(dir, name);
    try {
      fs.accessSync(candidate, fs.constants.X_OK);
      return candidate;
    } catch {
      // continue
    }
  }
  return null;
}

export function detectInstalledClis() {
  const out = {};
  for (const name of ['claude', 'codex', 'agy']) {
    const bin = findBinary(name);
    if (bin) out[name] = bin;
  }
  return out;
}

function parseModelSpec(modelStr) {
  const raw = String(modelStr || 'auto').trim();
  if (!raw || raw === 'auto' || raw === 'default') {
    return { cli: 'auto', subModel: '' };
  }
  const colonIdx = raw.indexOf(':');
  if (colonIdx !== -1) {
    const prefix = raw.slice(0, colonIdx).toLowerCase();
    const rest = raw.slice(colonIdx + 1).trim();
    if (['claude', 'codex', 'agy'].includes(prefix)) {
      return { cli: prefix, subModel: rest };
    }
  }
  const lower = raw.toLowerCase();
  if (['claude', 'codex', 'agy'].includes(lower)) {
    return { cli: lower, subModel: '' };
  }
  // Heuristics for common model names
  if (lower.includes('claude') || lower.includes('sonnet') || lower.includes('haiku') || lower.includes('opus')) {
    return { cli: 'claude', subModel: raw };
  }
  if (lower.includes('gpt') || lower.includes('o3') || lower.includes('o4') || lower.includes('codex')) {
    return { cli: 'codex', subModel: raw };
  }
  if (lower.includes('gemini') || lower.includes('flash') || lower.includes('pro')) {
    return { cli: 'agy', subModel: raw };
  }
  return { cli: 'auto', subModel: '' };
}

function formatMessagesAsPrompt(messages) {
  if (!Array.isArray(messages) || messages.length === 0) {
    throw new Error('messages array is required');
  }
  const sections = [];
  for (const m of messages) {
    const role = String(m.role || 'user').toUpperCase();
    const content =
      typeof m.content === 'string'
        ? m.content
        : Array.isArray(m.content)
          ? m.content.map((p) => p?.text || '').join('\n')
          : String(m.content || '');
    if (content.trim()) {
      sections.push(`[${role}]\n${content.trim()}`);
    }
  }
  return sections.join('\n\n');
}

function execBinary(binPath, args, { stdinText = '', timeoutMs = 60_000 } = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn(binPath, args, {
      cwd: os.tmpdir(),
      env: buildEnv(),
      stdio: ['pipe', 'pipe', 'pipe'],
    });

    let stdout = '';
    let stderr = '';
    let settled = false;

    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      child.kill('SIGTERM');
      setTimeout(() => child.kill('SIGKILL'), 1500).unref();
      reject(new Error(`CLI timed out after ${Math.round(timeoutMs / 1000)}s`));
    }, timeoutMs);

    child.stdout.on('data', (d) => (stdout += d.toString()));
    child.stderr.on('data', (d) => (stderr += d.toString()));

    child.on('error', (err) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      reject(err);
    });

    child.on('close', (code) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (code === 0) {
        resolve({ stdout: stdout.trim(), stderr: stderr.trim() });
      } else {
        reject(
          new Error(
            `CLI exited with code ${code}: ${(stderr || stdout || 'unknown error').slice(0, 300)}`
          )
        );
      }
    });

    if (stdinText) {
      child.stdin.write(stdinText);
    }
    child.stdin.end();
  });
}

// Serial queue so bursts of notifications don't spawn concurrent CLI storms
let cliQueueTail = Promise.resolve();

export function runCliCompletion({ model = 'auto', messages = [], timeoutMs = 60_000 } = {}) {
  const job = cliQueueTail.then(async () => {
    const installed = detectInstalledClis();
    const spec = parseModelSpec(model);

    let chosen = spec.cli;
    if (chosen === 'auto') {
      const preference = (process.env.M365_LITE_CLI_LLM || 'claude,agy,codex')
        .split(',')
        .map((s) => s.trim().toLowerCase())
        .filter(Boolean);
      chosen = preference.find((name) => Boolean(installed[name])) || Object.keys(installed)[0];
    }

    if (!chosen || !installed[chosen]) {
      const available = Object.keys(installed);
      throw new Error(
        `Requested CLI "${spec.cli}" not found. Installed CLIs: ${available.length ? available.join(', ') : 'none'}.`
      );
    }

    const binPath = installed[chosen];
    const prompt = formatMessagesAsPrompt(messages);
    let content = '';

    if (chosen === 'claude') {
      const args = ['-p', '--output-format', 'text', '--no-session-persistence', '--tools', ''];
      if (spec.subModel) args.push('--model', spec.subModel);
      const res = await execBinary(binPath, args, { stdinText: prompt, timeoutMs });
      content = res.stdout;
    } else if (chosen === 'agy') {
      const args = ['-p', '--output-format', 'text', '--disable-slash-commands'];
      if (spec.subModel) args.push('--model', spec.subModel);
      args.push(prompt);
      const res = await execBinary(binPath, args, { timeoutMs });
      content = res.stdout;
    } else if (chosen === 'codex') {
      const outFile = path.join(
        os.tmpdir(),
        `m365-codex-${crypto.randomBytes(6).toString('hex')}.txt`
      );
      const args = [
        'exec',
        '--skip-git-repo-check',
        '--sandbox',
        'read-only',
        '--output-last-message',
        outFile,
      ];
      if (spec.subModel) args.push('-m', spec.subModel);
      args.push('-');
      try {
        const res = await execBinary(binPath, args, { stdinText: prompt, timeoutMs });
        if (fs.existsSync(outFile)) {
          content = fs.readFileSync(outFile, 'utf8').trim();
        }
        if (!content) content = res.stdout;
      } finally {
        fs.rmSync(outFile, { force: true });
      }
    }

    return {
      id: `chatcmpl-m365-${Date.now()}`,
      object: 'chat.completion',
      created: Math.floor(Date.now() / 1000),
      model: `${chosen}${spec.subModel ? `:${spec.subModel}` : ''}`,
      choices: [
        {
          index: 0,
          message: { role: 'assistant', content },
          finish_reason: 'stop',
        },
      ],
    };
  });

  cliQueueTail = job.catch(() => {});
  return job;
}
