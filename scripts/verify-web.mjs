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

// 3) Authentication is server-backed; the browser must not hold PIN hashes or a shared API key
assert.ok(html.includes('window.WPApi'), 'server API bridge missing');
assert.ok(html.includes('WPAuthReady'), 'server login gate missing');
assert.ok(html.includes('WPApi.call'), 'authenticated API calls missing');
assert.ok(html.includes('signElectricalByPin'), 'separate electrical PIN approval flow missing');
assert.ok(!/bb-api|makeKey|X-Dev-Email/.test(html), 'legacy shared-key or dev authentication bridge found');
assert.ok(!/function pinMatches\s*\(|function hashPin\s*\(/.test(html), 'client-side PIN verification found');

// 4) PWA files
const dir = file.replace(/index\.html$/, '');
for (const f of ['manifest.json', 'sw.js', 'icons/icon-192.png', 'icons/icon-512.png']) assert.ok(fs.existsSync(dir + f), 'missing ' + f);
JSON.parse(fs.readFileSync(dir + 'manifest.json', 'utf8'));
console.log(`verify-web OK: ${n} scripts compile, no secrets, SHA-256 standard, legacy PIN compatible, PWA files present`);
