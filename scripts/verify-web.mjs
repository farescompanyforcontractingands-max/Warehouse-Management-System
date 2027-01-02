// Static checks for the Warehouse Pro v15 standalone PWA and Apps Script build.
import fs from 'node:fs';
import assert from 'node:assert/strict';
import vm from 'node:vm';

const file = process.argv[2] || 'web/index.html';
const html = fs.readFileSync(file, 'utf8');
assert.ok(html.includes('name="app-version" content="v15'), 'PWA must be built from v15 source');

// Every inline script must compile.
let n = 0;
for (const m of html.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script>/gi)) {
  if (/type\s*=\s*["']application\/json["']/i.test(m[1]) || !m[2].trim()) continue;
  new vm.Script(m[2], { filename: file + '#script' + n });
  n++;
}
assert.ok(n > 0, 'no inline scripts found');

// No endpoint secrets or real data are baked into the PWA. PIN validation stays server-side.
assert.ok(!/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]{20,}/.test(html), 'hard-coded Apps Script URL');
assert.ok(!/API_KEY\s*[:=]\s*['"][A-Za-z0-9]{16,}/.test(html), 'hard-coded API key');
const base = html.match(/<script[^>]*id=["']base["'][^>]*>([\s\S]*?)<\/script>/i);
assert.ok(base, 'PWA data bootstrap missing');
const b = JSON.parse(base[1]);
assert.equal(b.items.length, 0, 'web build must ship with empty items');
assert.equal(b.tx.length, 0, 'web build must ship with empty transactions');
assert.ok(html.includes('function callNative(payload)'), 'server-auth bridge missing');
assert.ok(html.includes('src="vendor/jsQR.js"') && html.includes('src="vendor/qrcode.js"'), 'PWA QR libraries must be local assets');
assert.ok(html.includes('async function post(payload)'), 'POST fallback missing');
assert.ok(!html.includes('function legacySha256('), 'PIN hashing must remain server-side in v15');

// The PWA signature policy must match the required three movement types.
const pwaPolicy = html.match(/const needSign\s*=\s*t\s*=>\s*([^;]+);/);
assert.ok(pwaPolicy, 'PWA signature policy missing');
for (const type of ['Issue', 'Transfer Out', 'Return for Inspection']) {
  assert.ok(pwaPolicy[1].includes("'" + type + "'"), 'PWA signature required for ' + type);
}
assert.ok(!pwaPolicy[1].includes('Release from Inspection'), 'PWA Release from Inspection must not require signatures');

// Verify the Apps Script source page and embedded Code_single page.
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
assert.ok(appPage.includes('const response=await fetch(endpoint'), 'standalone PWA fetch fallback is missing');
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
  return { window, calls };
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
assert.ok(policy, 'Apps Script signature policy missing');
for (const type of ['Issue', 'Transfer Out', 'Return for Inspection']) {
  assert.ok(policy[1].includes("'" + type + "'"), 'Apps Script signature required for ' + type);
}
assert.ok(!policy[1].includes('Release from Inspection'), 'Apps Script Release from Inspection must not require signatures');

const sourceCode = fs.readFileSync('apps-script/Code.gs', 'utf8');
const single = fs.readFileSync('apps-script/Code_single.gs', 'utf8');
const sourceBackend = sourceCode.replace(/function doGet\(\) \{[\s\S]*?\n\}\n/, '')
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

const dir = file.replace(/index\.html$/, '');
for (const f of ['manifest.json', 'sw.js', 'icons/icon-192.png', 'icons/icon-512.png', 'vendor/jsQR.js', 'vendor/qrcode.js']) {
  assert.ok(fs.existsSync(dir + f), 'missing ' + f);
}
JSON.parse(fs.readFileSync(dir + 'manifest.json', 'utf8'));
console.log('verify-web OK: ' + n + ' v15 PWA scripts + ' + appScripts + ' Apps Script scripts compile; server-side PIN auth; bridge smoke; signature policy; backend/page parity; PWA assets');
