// Static checks for the v14 web build (no browser needed). Usage: node scripts/verify-web.js [web/index.html]
import fs from 'node:fs';
import crypto from 'node:crypto';
import assert from 'node:assert/strict';
import vm from 'node:vm';

const file = process.argv[2] || 'web/index.html';
const html = fs.readFileSync(file, 'utf8');

// 1) every inline script compiles
let n = 0;
for (const m of html.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script>/gi)) {
  if (/type\s*=\s*["']application\/json["']/i.test(m[1]) || !m[2].trim()) continue;
  new vm.Script(m[2], { filename: file + '#script' + n });
  n++;
}
assert.ok(n > 0, 'no inline scripts found');

// 2) no secrets / company data baked in
assert.ok(!/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]{20,}/.test(html), 'hard-coded Apps Script URL');
assert.ok(!/API_KEY\s*[:=]\s*['"][A-Za-z0-9]{16,}/.test(html), 'hard-coded API key');
const base = html.match(/<script[^>]*id=["']base["'][^>]*>([\s\S]*?)<\/script>/i);
if (base) { const b = JSON.parse(base[1]); assert.equal(b.items.length, 0, 'web build must ship with empty data'); }

// 3) PIN hashing: SHA-256 must equal the standard, and legacy hashes must still verify
const s = html.indexOf('function legacySha256('), e = html.indexOf('const rnd=', s);
assert.ok(s > 0 && e > s, 'PIN hashing block missing');
const A = new Function(html.slice(s, e) + ';return{sha256,hashPin,legacyHashPin,pinMatches}')();
for (const len of [0, 1, 55, 56, 64, 100, 200]) {
  const t = 'a'.repeat(len);
  assert.equal(A.sha256(t), crypto.createHash('sha256').update(t).digest('hex'), 'sha256 mismatch len ' + len);
}
const salt = 'abcd1234';
assert.ok(A.pinMatches('4821', { salt, h: A.legacyHashPin('4821', salt) }), 'legacy PIN must verify');
assert.ok(A.pinMatches('4821', { salt, h: A.hashPin('4821', salt) }), 'new PIN must verify');
assert.ok(!A.pinMatches('1111', { salt, h: A.hashPin('4821', salt) }), 'wrong PIN must fail');

// 4) v15 Apps Script page source and its embedded copy must stay in sync.
const appPage = fs.readFileSync('web-src/app-page.html', 'utf8');
let appScripts = 0;
for (const m of appPage.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script>/gi)) {
  if (/type\s*=\s*["']application\/json["']/i.test(m[1]) || !m[2].trim()) continue;
  new vm.Script(m[2], { filename: 'web-src/app-page.html#script' + appScripts });
  appScripts++;
}
assert.ok(appScripts > 0, 'v15 Apps Script page has no inline scripts');
assert.ok(appPage.includes('const nativeRun = window.google'), 'Apps Script native RPC bridge is missing');
assert.ok(appPage.includes('function callNative(payload)'), 'Apps Script native RPC wrapper is missing');
assert.ok(appPage.includes('if(nativeRun) return await callNative(payload)'), 'Apps Script page does not prefer native RPC');
assert.ok(appPage.includes("const response=await fetch(endpoint"), 'standalone PWA fetch fallback is missing');
const bridgeScript = [...appPage.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script>/gi)]
  .map(match => match[2]).find(script => script.includes('const URL_KEY'));
assert.ok(bridgeScript, 'v15 API bridge script is missing');
function runBridgeSmoke(hasNative) {
  const calls = [];
  const store = () => {
    const data = new Map();
    return { getItem: key => data.get(key) || null, setItem: (key, value) => data.set(key, String(value)), removeItem: key => data.delete(key) };
  };
  const local = store(), session = store();
  const native = hasNative ? {
    ok: null, no: null,
    withSuccessHandler(fn) { this.ok = fn; return this; },
    withFailureHandler(fn) { this.no = fn; return this; },
    login(uid, pin) { calls.push(['login', uid, pin]); this.ok({ token: 'smoke-token', user: { uid } }); },
    bootstrap() { calls.push(['bootstrap']); this.ok({ needsSetup: false }); },
    api(token, fn, args) { calls.push(['api', token, fn, args]); this.ok({ checked: fn }); }
  } : null;
  const window = { WP_API_ENDPOINT: 'https://example.invalid/exec', addEventListener() {} };
  if (native) window.google = { script: { run: native } };
  const context = {
    window, localStorage: local, sessionStorage: session, navigator: {}, Promise,
    fetch: async (url, options) => {
      calls.push(['fetch', url, options.method]);
      return { json: async () => ({ ok: true, data: { needsSetup: false } }) };
    }
  };
  vm.runInNewContext(bridgeScript, context, { timeout: 1000 });
  return { window, calls, local, session };
}
const gasSmoke = runBridgeSmoke(true);
await gasSmoke.window.WPApi.bootstrap();
await gasSmoke.window.WPApi.login('tester', '123456', false);
await gasSmoke.window.WPApi.call('getData', []);
assert.deepEqual(gasSmoke.calls.map(call => call[0]), ['bootstrap', 'login', 'api'], 'Apps Script HtmlService must use native RPC');
assert.equal(gasSmoke.calls[2][1], 'smoke-token', 'native RPC must forward the session token');
const pwaSmoke = runBridgeSmoke(false);
await pwaSmoke.window.WPApi.bootstrap();
assert.equal(pwaSmoke.calls[0][0], 'fetch', 'standalone PWA must retain fetch fallback');
const policy = appPage.match(/const needSign\s*=\s*t\s*=>\s*([^;]+);/);
assert.ok(policy, 'v15 signature policy is missing');
for (const type of ["Issue", "Transfer Out", "Return for Inspection"]) {
  assert.ok(policy[1].includes("'" + type + "'"), 'signature required for ' + type);
}
assert.ok(!policy[1].includes('Release from Inspection'), 'Release from Inspection must not require signatures');
const sourceCode = fs.readFileSync('apps-script/Code.gs', 'utf8');
const single = fs.readFileSync('apps-script/Code_single.gs', 'utf8');
const sourceBackend = sourceCode
  .replace(/function doGet\(\) \{[\s\S]*?\n\}\n/, '')
  .split('\n').filter(line => !line.includes('@split-only')).join('\n').trim();
const singleStart = single.indexOf('// مخازن بنبان v15');
const singleEnd = single.indexOf('// ===== الواجهة', singleStart);
assert.ok(singleStart >= 0 && singleEnd > singleStart, 'Code_single.gs backend boundary is missing');
assert.equal(single.slice(singleStart, singleEnd).trim(), sourceBackend, 'Code_single.gs backend differs from apps-script/Code.gs');
const embeddedBlock = single.match(/var PAGE_B64_\s*=\s*\[([\s\S]*?)\];/);
assert.ok(embeddedBlock, 'Code_single.gs embedded page is missing');
const embeddedBase64 = [...embeddedBlock[1].matchAll(/'([A-Za-z0-9+/=]+)'/g)].map(x => x[1]).join('');
assert.ok(embeddedBase64.length > 0, 'Code_single.gs embedded page is empty');
assert.equal(Buffer.from(embeddedBase64, 'base64').toString('utf8'), appPage, 'Code_single.gs page differs from web-src/app-page.html');

// 5) PWA files (legacy standalone package; separate from the v15 Apps Script page).
const dir = file.replace(/index\.html$/, '');
for (const f of ['manifest.json', 'sw.js', 'icons/icon-192.png', 'icons/icon-512.png']) assert.ok(fs.existsSync(dir + f), 'missing ' + f);
JSON.parse(fs.readFileSync(dir + 'manifest.json', 'utf8'));
console.log(`verify-web OK: ${n} PWA scripts + ${appScripts} v15 scripts compile; no secrets; PIN compatibility; v15 backend + page parity; signature policy; PWA files present`);
