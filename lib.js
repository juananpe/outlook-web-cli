'use strict';
/**
 * lib.js — shared helpers for driving Outlook Web through the Playwright
 * Chrome extension (the user's REAL, authenticated browser).
 *
 * Hard-won rules (see https://github.com — lessons learned 2026-07-26):
 *   - After `attach --extension=chrome`, EVERY command needs `--s=chrome`,
 *     otherwise playwright silently launches a fresh cookie-less temp browser.
 *   - Use `goto`, NOT `open` (open also launches a fresh temp browser).
 *   - Outlook pages always log console errors — only match real failure
 *     signatures, never the word "error" alone.
 *   - `goto` within Outlook triggers a beforeunload modal; navigate in-app
 *     by clicking tree items instead, and dismiss modals when they appear.
 *   - CLI output wraps long lines MID-STRING — rejoin lines before parsing.
 */

const { spawnSync } = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');

const SCRIPT_DIR = __dirname;
const OUTLOOK_MAIL = 'https://outlook.cloud.microsoft/mail/';
const AUTH_FILE = path.join(SCRIPT_DIR, '.auth-state.json');
const FAIL_RE = /### Error|Timeout .* exceeded|waiting for|not open|Unknown command|locator .* not/i;

// Which playwright-cli session commands target. 'chrome' = the attached real
// browser via the extension; null = the default session (headless launch).
let SESSION = 'chrome';
function useSession(name) { SESSION = name; }

function loadEnv() {
  const envPath = path.join(SCRIPT_DIR, '.env');
  if (!fs.existsSync(envPath)) return;
  for (const line of fs.readFileSync(envPath, 'utf8').split('\n')) {
    const m = line.match(/^\s*([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*)\s*$/);
    if (m && !line.trim().startsWith('#') && !(m[1] in process.env)) {
      process.env[m[1]] = m[2].replace(/^["']|["']$/g, '');
    }
  }
}

function sleep(ms) {
  Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);
}

/** Run a command, returning { status, output }. Never throws. */
function run(cmd, args) {
  if (process.platform === 'win32' && cmd === 'playwright-cli') {
    const pathEntries = (process.env.PATH || '').split(path.delimiter);
    if (process.env.APPDATA) pathEntries.push(path.join(process.env.APPDATA, 'npm'));
    for (const dir of pathEntries) {
      const cliScript = path.join(dir, 'node_modules', '@playwright', 'cli', 'playwright-cli.js');
      if (fs.existsSync(cliScript)) {
        cmd = process.execPath;
        args = [cliScript, ...args];
        break;
      }
    }
  }

  const r = spawnSync(cmd, args, { encoding: 'utf8', env: process.env, maxBuffer: 32 * 1024 * 1024 });
  const output = (r.stdout || '') + (r.stderr || '') + (r.error ? `${r.error.message}\n` : '');
  return { status: r.status ?? 1, output };
}

/** Run a playwright-cli command against the active session. */
function pw(...args) {
  return run('playwright-cli', SESSION ? ['--s=' + SESSION, ...args] : args);
}

/** Run a playwright-cli step; exit(1) loudly on real failure. */
function step(desc, ...args) {
  const { status, output } = pw(...args);
  if (status !== 0 || FAIL_RE.test(output)) {
    console.error(`❌ FAILED: ${desc}`);
    console.error(output.split('\n').slice(-15).join('\n'));
    process.exit(1);
  }
  return output;
}

/** Page snapshot with automatic beforeunload-modal dismissal. */
function snapshot() {
  let out = pw('snapshot').output;
  if (out.includes('modal state')) {
    pw('dialog-dismiss'); // ignore result (errors if no dialog is showing)
    sleep(1000);
    out = pw('snapshot').output;
  }
  return out;
}

/** Whitespace-insensitive match: CLI output wraps long lines mid-word. */
function snapIncludes(snap, text) {
  const squash = (s) => s.replace(/\s+/g, '');
  return squash(snap).includes(squash(text));
}

/** Attach to the user's real Chrome via the Playwright extension. */
function attach() {
  if (!process.env.PLAYWRIGHT_MCP_EXTENSION_TOKEN) {
    console.error('❌ PLAYWRIGHT_MCP_EXTENSION_TOKEN missing — put it in .env next to the scripts');
    process.exit(2);
  }
  const { status, output } = run('playwright-cli', ['attach', '--extension=chrome']);
  if (status !== 0 || FAIL_RE.test(output)) {
    console.error('❌ FAILED: attach to Chrome (is Chrome running with the Playwright extension?)');
    console.error(output.split('\n').slice(-10).join('\n'));
    process.exit(1);
  }
  useSession('chrome');
}

/**
 * Save the authenticated storage state (cookies + localStorage) from the
 * attached real Chrome to AUTH_FILE. Requires attach() first.
 */
function saveAuthState() {
  const { status, output } = pw('state-save', AUTH_FILE);
  if (status !== 0 || FAIL_RE.test(output) || !fs.existsSync(AUTH_FILE)) {
    console.error('❌ FAILED: could not save auth state');
    console.error(output.split('\n').slice(-10).join('\n'));
    process.exit(1);
  }
  return AUTH_FILE;
}

/**
 * Launch a HEADLESS browser (default session, `open` is headless by default)
 * and load the previously saved auth state. Requires `node auth.js` to have
 * been run while logged in in the real Chrome.
 */
function launchHeadless() {
  if (!fs.existsSync(AUTH_FILE)) {
    console.error('❌ No saved auth state (.auth-state.json).');
    console.error('   Run `node auth.js` first — while logged in to Outlook in your real Chrome.');
    process.exit(2);
  }
  useSession(null);
  pw('close'); // ignore — a previous default-session browser may be running
  sleep(500);
  const o = pw('open');
  if (o.status !== 0 || FAIL_RE.test(o.output)) {
    console.error('❌ FAILED: could not launch headless browser');
    console.error(o.output.split('\n').slice(-10).join('\n'));
    process.exit(1);
  }
  const l = pw('state-load', AUTH_FILE);
  if (l.status !== 0 || FAIL_RE.test(l.output)) {
    console.error('❌ FAILED: could not load auth state — delete .auth-state.json and re-run `node auth.js`');
    console.error(l.output.split('\n').slice(-10).join('\n'));
    process.exit(1);
  }
}

/** Navigate to Outlook and verify the session is logged in. */
function openOutlook(headless = false) {
  step('navigate to Outlook', 'goto', OUTLOOK_MAIL);
  sleep(5000);
  if (!/new mail/i.test(snapshot())) {
    console.error("❌ FAILED: not logged in to Outlook (no 'New mail' button found).");
    if (headless) {
      console.error('   The saved auth state is missing or expired — re-run `node auth.js` to refresh it.');
    } else {
      console.error('   Sign in to your Microsoft account in the extension-controlled Chrome window, then retry.');
    }
    process.exit(1);
  }
}

/**
 * Evaluate a JS function (source string) in the page and parse its JSON
 * result. playwright-cli prints the result as a quoted JSON string whose
 * lines are wrapped mid-content, so rejoin before parsing.
 */function evalJs(fnSource) {
  let { status, output } = pw('eval', fnSource);
  if (output.includes('modal state')) {
    pw('dialog-dismiss');
    sleep(1000);
    ({ status, output } = pw('eval', fnSource));
  }
  if (status !== 0 || FAIL_RE.test(output)) {
    throw new Error('eval failed: ' + output.split('\n').slice(-8).join('\n'));
  }
  const lines = output.split('\n');
  const i = lines.findIndex((l) => l.startsWith('### Result'));
  if (i === -1) throw new Error('no "### Result" in eval output:\n' + output.slice(-400));
  let raw = '';
  for (let j = i + 1; j < lines.length && !lines[j].startsWith('###'); j++) raw += lines[j];
  const inner = JSON.parse(raw);      // unwrap the quoted string
  return typeof inner === 'string' ? JSON.parse(inner) : inner;
}

/**
 * Scroll the OWA virtualized message list down one page; returns scrollTop.
 * The scrollable ancestor is the one with overflow-y auto/scroll — a plain
 * scrollHeight>clientHeight check stops at the row itself (119 > 115 there).
 * Shared by inbox.js and read.js.
 */
const SCROLL_LIST_FN = String.raw`() => {
  const row = document.querySelector('div[role=option][data-convid]');
  if (!row) return JSON.stringify(-1);
  let sc = row.parentElement;
  while (sc) {
    const oy = getComputedStyle(sc).overflowY;
    if ((oy === 'auto' || oy === 'scroll') && sc.scrollHeight > sc.clientHeight + 50) break;
    sc = sc.parentElement;
  }
  if (!sc) return JSON.stringify(-1);
  sc.scrollTop += Math.floor(sc.clientHeight * 0.9);
  return JSON.stringify(sc.scrollTop);
}`;

/**
 * Collect all currently-rendered message rows (inbox list AND search
 * results — same anatomy): div[role=option][data-convid] with leaf spans.
 * Sender = leaf span with title="<email>"; date = leaf with a full-date
 * title; attachments = leaf title ending in .<ext>; preview = longest
 * remaining leaf span; folder = the .fui-InteractionTag pill (search
 * results only). The subject is rebuilt from the row's aria-label
 * (search HIGHLIGHTS the matched term with <mark>, splitting the subject
 * into pieces) with a leaf-based fallback. Obfuscated classes never used.
 */
const MESSAGE_COLLECT_FN = String.raw`() => {
  const PUA = /[\uE000-\uF8FF]/;  // icon-font private-use glyphs
  const rows = [...document.querySelectorAll('div[role=option][data-convid]')];
  return JSON.stringify(rows.map(r => {
    // Sender/date/attachments: query at ANY depth — search highlights matched
    // terms with <mark>, so the titled span is no longer a leaf (its children
    // are). textContent still holds the full value.
    const fromEl = r.querySelector('span[title*="@"]');
    const dateEl = [...r.querySelectorAll('[title]')]
      .find(e => /\d{1,2}\/\d{1,2}\/\d{4}/.test(e.getAttribute('title')));
    const attachEls = [...r.querySelectorAll('[title]')]
      .filter(e => e !== dateEl
                && !e.getAttribute('title').includes('@')
                && /\.\w{2,5}$/.test(e.getAttribute('title')));

    // Preview: longest leaf text (excluding chrome/icons/titled elements).
    const leaves = [...r.querySelectorAll('*')].filter(e => e.children.length === 0);
    const info = leaves.map(e => ({
      text: (e.textContent || '').trim(),
      title: e.getAttribute('title') || '',
      chrome: !!e.closest('button, [role=checkbox], [role=img]'),
      titled: !!e.closest('[title]'),
    })).filter(x => x.text && !PUA.test(x.text) && !x.chrome && !x.titled
                && !(x.text.length <= 3 && x.text === x.text.toUpperCase()));
    const previewEl = info.filter(x => x.text.length >= 40)
                          .sort((a, b) => b.text.length - a.text.length)[0];
    const preview = previewEl ? previewEl.text : '';
    const aria = (r.getAttribute('aria-label') || '')
      .replace(/\s*No conversations selected\s*$/, '');

    // Subject: slice of the aria-label between sender and short date.
    const fromText = fromEl ? fromEl.textContent.trim() : '';
    const dateText = dateEl ? dateEl.textContent.trim() : '';
    let subject = '';
    if (fromText && dateText) {
      const iFrom = aria.indexOf(fromText);
      const iDate = iFrom === -1 ? -1 : aria.indexOf(dateText, iFrom + fromText.length);
      if (iFrom !== -1 && iDate !== -1) {
        subject = aria.slice(iFrom + fromText.length, iDate).trim();
      }
    }
    if (!subject) {
      const subjEl = info.find(x => x.text !== preview && x.text.length > 1);
      subject = subjEl ? subjEl.text : '';
    }

    const folderEl = r.querySelector('.fui-InteractionTag');

    return {
      id: r.getAttribute('data-convid'),
      from: fromText,
      email: fromEl ? fromEl.getAttribute('title') : '',
      subject,
      date: dateEl ? dateEl.getAttribute('title') : '',
      preview: preview.slice(0, 300),
      attachments: attachEls.map(x => x.getAttribute('title')),
      folder: folderEl ? folderEl.textContent.trim() : '',
      unread: /\bUnread\b/.test(aria.slice(0, 60)),
    };
  }));
}`;

module.exports = {
  OUTLOOK_MAIL, AUTH_FILE, loadEnv, sleep, run, pw, step,
  snapshot, snapIncludes, attach, saveAuthState, launchHeadless,
  openOutlook, evalJs, useSession, SCROLL_LIST_FN, MESSAGE_COLLECT_FN,
};
