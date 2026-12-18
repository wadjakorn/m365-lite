#!/usr/bin/env node
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import { fileURLToPath } from "node:url";
import { execFileSync, spawn } from "node:child_process";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, "..");

function walk(dir, extRe, out = []) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    if (entry.name === "node_modules" || entry.name === ".git") continue;
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) walk(full, extRe, out);
    else if (extRe.test(entry.name)) out.push(full);
  }
  return out;
}

// 1. Syntax-check every .js and .mjs file
const jsFiles = walk(root, /\.(mjs|js)$/);
for (const file of jsFiles) {
  execFileSync(process.execPath, ["--check", file], { stdio: "pipe" });
}
console.log(`[PASS] Syntax check (${jsFiles.length} JS/MJS files)`);

// 1b. Undefined identifiers (ESLint no-undef). `node --check` only parses, so a call to a
// missing function or an undeclared variable passes it and fails at runtime.
{
  const { createRequire } = await import("node:module");
  const requireFromBridge = createRequire(path.join(root, "bridge/package.json"));
  const { ESLint } = requireFromBridge("eslint");
  const globals = requireFromBridge("globals");
  const browserish = { ...globals.browser, ...globals.webextensions };
  const eslint = new ESLint({
    cwd: root,
    overrideConfigFile: true,
    overrideConfig: [
      { ignores: ["**/node_modules/**"] },
      {
        files: ["extension/**/*.js"],
        languageOptions: { ecmaVersion: "latest", sourceType: "script", globals: browserish },
        rules: { "no-undef": "error" },
      },
      {
        files: ["extension/background/**/*.js"],
        languageOptions: { sourceType: "module", globals: { ...globals.serviceworker, ...globals.webextensions } },
      },
      {
        // Bridge code runs in Node; callbacks passed to page.evaluate run in the page.
        files: ["bridge/**/*.mjs", "scripts/**/*.mjs"],
        languageOptions: { ecmaVersion: "latest", sourceType: "module", globals: { ...globals.node, ...globals.browser } },
        rules: { "no-undef": "error" },
      },
    ],
  });
  const results = await eslint.lintFiles(["extension/**/*.js", "bridge/**/*.mjs", "scripts/**/*.mjs"]);
  const problems = results.flatMap((r) =>
    r.messages.map((m) => `${path.relative(root, r.filePath)}:${m.line}:${m.column} ${m.message}`)
  );
  assert.deepEqual(problems, [], `ESLint no-undef:\n${problems.join("\n")}`);
  console.log(`[PASS] No undefined identifiers (${results.length} files, ESLint no-undef)`);
}

// 2. JSON validity check (manifest.json & bridge/package.json)
const manifest = JSON.parse(fs.readFileSync(path.join(root, "extension/manifest.json"), "utf8"));
const bridgePkg = JSON.parse(fs.readFileSync(path.join(root, "bridge/package.json"), "utf8"));
assert.equal(manifest.manifest_version, 3, "manifest_version must be 3");
assert.ok(manifest.version && bridgePkg.version, "versions must be present");
console.log(`[PASS] JSON manifests valid (extension v${manifest.version}, bridge v${bridgePkg.version})`);

// 3. CSS brace balance check
const cssFiles = walk(root, /\.css$/);
for (const file of cssFiles) {
  const css = fs.readFileSync(file, "utf8");
  const opens = (css.match(/\{/g) || []).length;
  const closes = (css.match(/\}/g) || []).length;
  assert.equal(opens, closes, `Unbalanced braces in ${path.relative(root, file)}: ${opens} vs ${closes}`);
}
console.log(`[PASS] CSS brace balance (${cssFiles.length} CSS files)`);

// 4. DOM ID parity check for Side Panel & Popup
for (const [htmlRel, jsRel] of [
  ["extension/sidepanel/sidepanel.html", "extension/sidepanel/sidepanel.js"],
  ["extension/popup/popup.html", "extension/popup/popup.js"],
]) {
  const html = fs.readFileSync(path.join(root, htmlRel), "utf8");
  const js = fs.readFileSync(path.join(root, jsRel), "utf8");
  const definedIds = new Set([
    ...[...html.matchAll(/\bid="([^"]+)"/g)].map((m) => m[1]),
    ...[...js.matchAll(/\bid="([^"]+)"/g)].map((m) => m[1]),
  ]);
  const missing = [];
  for (const m of js.matchAll(/getElementById\(['"]([^"']+)['"]\)/g)) {
    if (!definedIds.has(m[1])) missing.push(m[1]);
  }
  assert.deepEqual(missing, [], `Missing DOM IDs in ${htmlRel}: ${missing.join(", ")}`);
}
console.log("[PASS] DOM ID parity (sidepanel + popup)");

// 5. Unit tests: defaults.js applyLiteToggle state machine
{
  const ctx = { globalThis: {} };
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(root, "extension/scripts/defaults.js"), "utf8"), ctx);
  const { DEFAULTS, applyLiteToggle, normalizeSettings } = ctx.globalThis.M365LiteConfig;

  let s = normalizeSettings(DEFAULTS);
  s = applyLiteToggle(s, "enabled");
  assert.equal(s.enabled, false);
  assert.equal(s.hideAppBar, true);
  assert.equal(s.compactMode, true);

  const resumed = applyLiteToggle(s, "enabled");
  assert.equal(resumed.enabled, true);
  assert.equal(resumed.hideAppBar, true);

  const viaSub = applyLiteToggle(s, "hideTopBar");
  assert.equal(viaSub.enabled, true);
  assert.equal(viaSub.hideTopBar, true);
  assert.equal(viaSub.hideAppBar, true);

  const viaRemembered = applyLiteToggle(s, "hideAppBar");
  assert.equal(viaRemembered.enabled, true);
  assert.equal(viaRemembered.hideAppBar, true);

  let lastOnly = normalizeSettings({
    ...DEFAULTS,
    enabled: true,
    hideAppBar: true,
    hideTopBar: false,
    hideRibbon: false,
    hideSidebar: false,
    compactMode: false,
    hideClutter: false,
    privacyBlur: false,
  });
  lastOnly = applyLiteToggle(lastOnly, "hideAppBar");
  assert.equal(lastOnly.enabled, false);

  const presetRestored = applyLiteToggle(lastOnly, "enabled");
  assert.equal(presetRestored.enabled, true);
  assert.equal(presetRestored.hideAppBar, true);
  assert.equal(presetRestored.compactMode, true);
  assert.equal(presetRestored.hideClutter, true);

  const independentPill = applyLiteToggle(s, "showFloatingPill");
  assert.equal(independentPill.enabled, false);
  assert.equal(independentPill.showFloatingPill, false);
}
console.log("[PASS] defaults.js Lite Mode toggle unit tests");

// 6. Unit tests: rules.js (read-but-unreplied Teams tracker & triage rules)
{
  const rules = await import(path.join(root, "extension/background/rules.js"));
  const cfg = rules.normalizeProactiveConfig({});
  assert.equal(cfg.trackReadUnrepliedTeams, true);
  assert.equal(cfg.autoClearRepliedTeams, true);

  const baseEv = {
    source: "teams",
    roomId: "dm-1",
    title: "Alex Rivera",
    sender: "Alex Rivera",
    unread: false,
    repliedByMe: false,
    hasDraft: false,
    isGroupChat: false,
    isRecentToday: true,
    preview: "Can you review the Q4 proposal before 3pm?",
  };
  assert.equal(rules.isActionableReadUnrepliedTeams(baseEv, cfg), true);
  assert.equal(rules.isActionableReadUnrepliedTeams({ ...baseEv, repliedByMe: true }, cfg), false);
  assert.equal(rules.isActionableReadUnrepliedTeams({ ...baseEv, isRecentToday: false }, cfg), false);
  assert.equal(rules.isActionableReadUnrepliedTeams({ ...baseEv, preview: "ok" }, cfg), false);
  assert.equal(rules.isActionableReadUnrepliedTeams({ ...baseEv, preview: "ขอบคุณครับ" }, cfg), false);
  assert.equal(rules.isActionableReadUnrepliedTeams({ ...baseEv, preview: "Meeting ended 32m" }, cfg), false);
  assert.equal(rules.isActionableReadUnrepliedTeams({ ...baseEv, hasDraft: true, preview: "Draft: soon" }, cfg), true);
  assert.equal(rules.isActionableReadUnrepliedTeams({ ...baseEv, isGroupChat: true, title: "Dev Team", preview: "lunch!" }, cfg), false);
  assert.equal(rules.isActionableReadUnrepliedTeams({ ...baseEv, isGroupChat: true, title: "Dev Team", preview: "Could someone check staging?" }, cfg), true);

  const evalRead = rules.evaluateRules({ ...baseEv, readUnreplied: true }, cfg);
  assert.equal(evalRead.priority, "P1");
}
console.log("[PASS] rules.js triage & Teams unreplied unit tests");

// 7. CLI & MCP server checks (runs when bridge dependencies are installed)
const hasBridgeDeps = fs.existsSync(path.join(root, "bridge/node_modules/@modelcontextprotocol/sdk"));
if (hasBridgeDeps) {
  const helpOut = execFileSync(process.execPath, [path.join(root, "bridge/bin/m365-lite.mjs"), "--help"], {
    encoding: "utf8",
  });
  for (const cmd of ["folders", "create-folder", "group", "manage", "reply"]) {
    assert.ok(helpOut.includes(cmd), `CLI --help missing ${cmd}`);
  }
  console.log("[PASS] CLI --help smoke check");

  await new Promise((resolve, reject) => {
    const proc = spawn(process.execPath, [path.join(root, "bridge/src/mcp.mjs")], {
      stdio: ["pipe", "pipe", "pipe"],
    });
    let buf = "";
    let errBuf = "";
    const timer = setTimeout(() => {
      proc.kill();
      reject(new Error(`MCP tools/list timeout: ${errBuf}`));
    }, 8000);
    proc.stderr.on("data", (d) => (errBuf += d.toString()));
    proc.stdout.on("data", (d) => {
      buf += d.toString();
      const lines = buf.split("\n");
      buf = lines.pop();
      for (const line of lines) {
        if (!line.trim()) continue;
        const msg = JSON.parse(line);
        if (msg.id === 1) {
          proc.stdin.write(JSON.stringify({ jsonrpc: "2.0", method: "notifications/initialized" }) + "\n");
          proc.stdin.write(JSON.stringify({ jsonrpc: "2.0", id: 2, method: "tools/list", params: {} }) + "\n");
        } else if (msg.id === 2) {
          clearTimeout(timer);
          const names = (msg.result?.tools || []).map((t) => t.name);
          try {
            assert.equal(names.length, 16, `Expected 16 MCP tools, got ${names.length}`);
            console.log(`[PASS] MCP server stdio handshake (${names.length} tools registered)`);
            proc.kill();
            resolve();
          } catch (err) {
            proc.kill();
            reject(err);
          }
        }
      }
    });
    proc.stdin.write(
      JSON.stringify({
        jsonrpc: "2.0",
        id: 1,
        method: "initialize",
        params: { protocolVersion: "2024-11-05", capabilities: {}, clientInfo: { name: "ci", version: "1.0" } },
      }) + "\n"
    );
  });
} else {
  console.log("[SKIP] Bridge deps not installed (run `cd bridge && pnpm install` to include MCP smoke test)");
}
