const fs = require('node:fs');
const assert = require('node:assert/strict');

const html = fs.readFileSync('index.html', 'utf8');

// Compile every inline JavaScript block without executing browser code.
let checked = 0;
for (const match of html.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script>/gi)) {
  const attrs = match[1] || '';
  const body = match[2] || '';
  if (/type\s*=\s*["']application\/json["']/i.test(attrs) || !body.trim()) continue;
  new Function(body);
  checked++;
}
assert.ok(checked > 0, 'No inline JavaScript blocks were checked');

 // Exercise the actual PIN hash implementation from the app.
const hashStart = html.indexOf('function legacySha256(str){');
const hashEnd = html.indexOf('const rnd=', hashStart);
assert.ok(hashStart >= 0 && hashEnd > hashStart, 'PIN hashing implementation is missing');
const auth = new Function(html.slice(hashStart, hashEnd) + '; return { sha256, hashPin, legacyHashPin, pinMatches };')();
assert.equal(auth.sha256('abc'), 'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad', 'SHA-256 implementation failed its known test vector');
assert.equal(auth.hashPin('1234', 'salt'), auth.hashPin('1234', 'salt'), 'Same PIN and salt must hash consistently');
assert.notEqual(auth.hashPin('1234', 'salt'), auth.hashPin('1235', 'salt'), 'Different PINs must produce different hashes');
assert.notEqual(auth.hashPin('1234', 'saltA'), auth.hashPin('1234', 'saltB'), 'Different salts must produce different hashes');
assert.equal(auth.pinMatches('1234', { salt: 'salt', h: auth.legacyHashPin('1234', 'salt') }), true, 'Legacy local PINs must remain usable');
assert.equal(auth.pinMatches('1234', { salt: 'salt', h: auth.hashPin('1234', 'salt') }), true, 'Corrected local PINs must authenticate');
assert.equal(auth.pinMatches('1235', { salt: 'salt', h: auth.hashPin('1234', 'salt') }), false, 'Wrong PIN must be rejected');

// Recalculate the isolated demo stock using the app's movement signs.
const baseTag = html.match(/<script\b[^>]*\bid=["']base["'][^>]*>([\s\S]*?)<\/script>/i);
assert.ok(baseTag, 'Demo data block is missing');
const base = JSON.parse(baseTag[1]);
const stock = new Map();
for (const row of base.items) {
  const [id, , , , , , , , openABESO, openAESO] = row;
  stock.set(id, { ABESO: Number(openABESO) || 0, AESO: Number(openAESO) || 0 });
}
const impact = {
  Issue: -1, Receipt: 1, 'Shipment Receipt': 1, 'Transfer Out': -1,
  'Transfer In': 1, 'Return to Stock': 1, 'Damaged Return': 0,
  'Return for Inspection': 0, 'Release from Inspection': 1,
  'Return for Repair': 0, 'Return from Repair': 1,
  'Damaged Disposal': 0, 'Stock Adjustment (+)': 1, 'Stock Adjustment (-)': -1
};
for (const tx of base.tx) {
  const item = stock.get(tx.item);
  assert.ok(item, 'Demo transaction references an unknown item: ' + tx.id);
  assert.ok(Object.hasOwn(item, tx.wh), 'Demo transaction references an unknown warehouse: ' + tx.id);
  item[tx.wh] += (impact[tx.type] || 0) * (Number(tx.qty) || 0);
}
const totals = { ABESO: 0, AESO: 0 };
for (const value of stock.values()) {
  totals.ABESO += value.ABESO;
  totals.AESO += value.AESO;
}
assert.deepEqual(totals, { ABESO: 25, AESO: 21 }, 'Demo stock totals are incorrect');
assert.equal(totals.ABESO + totals.AESO, 46, 'Demo total available stock is incorrect');

// Regression guards for the required client-side validation.
assert.match(html, /requested>available/, 'Over-issue guard is missing');
assert.match(html, /يلزم توقيع المستودع وفريق الكهرباء/, 'Issue/transfer signature guard is missing');
assert.match(html, /Damaged Return.*Damaged/s, 'Damaged-return condition guard is missing');
assert.match(html, /Under Inspection/, 'Inspection condition handling is missing');

console.log('PASS: ' + checked + ' inline JavaScript blocks parse; demo stock = ABESO 25 + AESO 21 = 46; movement guards are present.');
