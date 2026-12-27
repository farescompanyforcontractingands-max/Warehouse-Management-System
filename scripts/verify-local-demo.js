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
const typesEnd = html.indexOf(';', typesStart);
assert.ok(typesStart >= 0 && typesEnd > typesStart, 'Movement type rules are missing');
const TYPES = new Function('return (' + html.slice(typesStart + 'const TYPES='.length, typesEnd) + ')')();
const computeStart = html.indexOf('function compute(){');
const computeEnd = html.indexOf('const av=', computeStart);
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
const actualDemo = runCompute(demoItems, base.tx, base.opening || {}, demoHist);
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



// Exercise the real addTx() validation with isolated in-memory dependencies.
const addStart = html.indexOf('const addTx=t=>{');
const addEnd = html.indexOf('\n\nfunction refresh()', addStart);
assert.ok(addStart >= 0 && addEnd > addStart, 'addTx implementation is missing');
const addSource = html.slice(addStart, addEnd);
const writes = [];
const notices = [];
const makeAddTx = (available) => new Function('BY','WH','num','toast','full','av','write','fmt','uid',
  addSource + '; return addTx;'
)({I1:{id:'I1'}}, ['ABESO','AESO'], v=>Number(v)||0, m=>notices.push(m),
  t=>({date:'2026-12-27',ref:'',recv:'',hand:'',wsig:'No - لا',esig:'No - لا',...t}),
  (id,wh)=>available, (col,id,doc)=>{writes.push({col,id,doc});return Promise.resolve(true)},
  v=>String(v), p=>p+'TEST-ID');
const validIssue={item:'I1',wh:'ABESO',type:'Issue',qty:2,ref:'REF-1',recv:'Recipient',hand:'Storekeeper',wsig:'Yes - نعم',esig:'Yes - نعم'};
let add = makeAddTx(5);
assert.equal(await add({...validIssue,ref:''}),false,'Issue without Ref N. must be rejected');
assert.equal(writes.length,0,'Rejected issue must not be written');
assert.equal(await add({...validIssue,wsig:'No - لا'}),false,'Issue without warehouse signature must be rejected');
assert.equal(await add({...validIssue,esig:'No - لا'}),false,'Issue without Electrical Team signature must be rejected');
add = makeAddTx(1);
assert.equal(await add(validIssue),false,'Issue exceeding available stock must be rejected');
assert.equal(writes.length,0,'Over-issue must not be written');
add = makeAddTx(5);
assert.equal(await add(validIssue),true,'Valid issue should be accepted');
assert.equal(writes.length,1,'Valid issue should write exactly one movement');
assert.equal(writes[0].doc.type,'Issue');
assert.equal(writes[0].doc.qty,2);
assert.equal(await add({...validIssue,qty:0}),false,'Zero quantity must be rejected');
assert.equal(await add({...validIssue,item:'UNKNOWN'}),false,'Unknown item must be rejected');
assert.equal(await add({...validIssue,wh:'UNKNOWN'}),false,'Unknown warehouse must be rejected');
assert.equal(await add({...validIssue,recv:''}),false,'Missing receiver must be rejected');
assert.equal(await add({...validIssue,hand:''}),false,'Missing issuer must be rejected');

// Exercise the actual check() guard for movement identity, Ref N., signatures and transfer pairing.
const checkStart = html.indexOf('function check(t){');
const checkEnd = html.indexOf('\n}\n', checkStart) + 2;
assert.ok(checkStart >= 0 && checkEnd > checkStart, 'Movement check() implementation is missing');
const checkSource = html.slice(checkStart, checkEnd);
const makeCheck = (tx=[]) => new Function('BY','WH','TX','num','needSign',
  checkSource + '; return check;'
)({I1:{id:'I1'}}, ['ABESO','AESO'], tx, v=>Number(v)||0,
  t=>t.type==='Issue'||t.type==='Transfer Out');
const validCheck={item:'I1',wh:'ABESO',type:'Issue',qty:1,ref:'REF-1',recv:'R',hand:'H',wsig:'Yes - نعم',esig:'Yes - نعم'};
const check=makeCheck();
assert.equal(check({...validCheck,ref:''}),'رقم الإذن ناقص');
assert.equal(check({...validCheck,recv:''}),'المستلم ناقص');
assert.equal(check({...validCheck,hand:''}),'المُسلِّم ناقص');
assert.equal(check({...validCheck,wsig:'No - لا'}),'بانتظار التوقيع');
assert.equal(check({...validCheck,item:'UNKNOWN'}),'رقم صنف غير معروف');
assert.equal(check({...validCheck,wh:'UNKNOWN'}),'المخزن ناقص');
assert.equal(makeCheck([{xref:'X1',item:'I1',type:'Transfer Out',qty:2}])({...validCheck,type:'Transfer In',xref:'X1'}),'تحويل غير متوازن');

console.log('PASS: ' + checked + ' inline JavaScript blocks parse; demo stock = ABESO 25 + AESO 21 = 46; movement guards are present.');
