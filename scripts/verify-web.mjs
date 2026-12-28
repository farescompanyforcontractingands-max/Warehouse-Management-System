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

// 4) PWA files
const dir = file.replace(/index\.html$/, '');
for (const f of ['manifest.json', 'sw.js', 'icons/icon-192.png', 'icons/icon-512.png']) assert.ok(fs.existsSync(dir + f), 'missing ' + f);
JSON.parse(fs.readFileSync(dir + 'manifest.json', 'utf8'));
console.log(`verify-web OK: ${n} scripts compile, no secrets, SHA-256 standard, legacy PIN compatible, PWA files present`);
