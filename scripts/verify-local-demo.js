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


 // Execute the app's actual compute() against demo and isolated movement fixtures.
const typesStart = html.indexOf('const TYPES=');
const typesEnd = html.indexOf('const tname=', typesStart) - 1;
assert.ok(typesStart >= 0 && typesEnd > typesStart, 'Movement type rules are missing');
const TYPES = new Function('return (' + html.slice(typesStart + 'const TYPES='.length, typesEnd) + ')')();
const computeStart = html.indexOf('function compute(){');
const computeEnd = html.indexOf('const av=', computeStart) - 1;
assert.ok(computeStart >= 0 && computeEnd > computeStart, 'Stock computation function is missing');
const computeSource = html.slice(computeStart, computeEnd);
const runCompute = (items, tx, opening = {}, histories = []) => {
  const args = [
    items, { tx, parts: [] }, ['ABESO','AESO'], TYPES, [], histories, [], [], opening,
    value => Number(value) || 0
  ];
  return new Function('baseItems','extra','WH','TYPES','baseTx','hist','pastSheet','pastDocs','OPEN','num',
    'let ITEMS=[],BY={},TX=[],PAST=[],ST={}; ' + computeSource + '; compute(); return {ST,ITEMS,BY,TX};'
  )(...args);
};
const demoItems = base.items.map(([id,code,name,unit,nu,locA,locB,min,openA,openB]) =>
  ({id,code,name,unit,nu,locA,locB,min,openA,openB}));
const demoHist = (base.hist || []).map(([wh,month,date,type,item,qty,serial,loc,ref]) => ({wh,date,type,item,qty,serial,loc,ref}));
const actualDemo = runCompute(demoItems, [], base.opening || {}, demoHist);
const actualTotals = { ABESO: 0, AESO: 0 };
for (const item of demoItems) for (const wh of ['ABESO','AESO']) actualTotals[wh] += actualDemo.ST[item.id+'|'+wh].av;
assert.deepEqual(actualTotals, {ABESO:25,AESO:21}, 'The app compute() does not produce the expected demo balances');

const fixture = (moves) => runCompute([{id:'T1',openA:100,openB:100}], moves.map((m,i)=>({id:'m'+i,item:'T1',wh:m.wh||'ABESO',type:m.type,qty:m.qty||3,xref:m.xref||'',date:'2026-12-27',at:i})));
for (const [type,sign] of Object.entries({
  Issue:-1, Receipt:1, 'Shipment Receipt':1, 'Transfer Out':-1, 'Transfer In':1,
  Transfer:0, 'Return to Stock':1, 'Damaged Return':0, 'Return for Inspection':0,
  'Release from Inspection':1, 'Return for Repair':0, 'Return from Repair':1,
  'Damaged Disposal':0, 'Stock Adjustment (+)':1, 'Stock Adjustment (-)':-1
})) {
  assert.ok(TYPES[type], 'Unknown movement type in test: '+type);
  const state=fixture([{type}]).ST['T1|ABESO'];
  assert.equal(state.av,100+sign*3,'Wrong available balance for '+type);
}
const transfer=fixture([{type:'Transfer Out',wh:'ABESO',xref:'X1'},{type:'Transfer In',wh:'AESO',xref:'X1'}]);
assert.equal(transfer.ST['T1|ABESO'].av,97,'Transfer source balance is wrong');
assert.equal(transfer.ST['T1|AESO'].av,103,'Transfer destination balance is wrong');
assert.equal(transfer.ST['T1|ABESO'].av+transfer.ST['T1|AESO'].av,200,'Transfer changed total stock');

const holds=fixture([
  {type:'Damaged Return'}, {type:'Return for Inspection'}, {type:'Return for Repair'}
]).ST['T1|ABESO'];
assert.equal(holds.av,100,'Damaged/inspection/repair stock must not increase available');
assert.equal(holds.dam,3,'Damaged stock bucket is wrong');
assert.equal(holds.insp,3,'Inspection stock bucket is wrong');
assert.equal(holds.rep,3,'Repair stock bucket is wrong');

console.log('PASS: ' + checked + ' inline JavaScript blocks parse; demo stock = ABESO 25 + AESO 21 = 46; movement guards are present.');
