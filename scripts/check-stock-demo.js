const fs = require('fs');
const vm = require('vm');
const html = fs.readFileSync('index.html', 'utf8');
const baseMatch = html.match(/<script type="application\/json" id="base">([\s\S]*?)<\/script>/);
if (!baseMatch) throw new Error('Base demo data block is missing');
const base = JSON.parse(baseMatch[1]);
if (base.items.length !== 3 || base.tx.length !== 4) throw new Error('Expected 3 demo items and 4 demo movements');

const start = html.indexOf('function compute(){');
const end = html.indexOf('\nconst av=', start);
if (start < 0 || end < 0) throw new Error('Could not locate the real stock calculation function');
const computeSource = html.slice(start, end);
const TYPES = {
  'Issue':['صرف',-1], 'Receipt':['استلام بضاعة',1], 'Shipment Receipt':['استلام شحنة',1],
  'Transfer':['تحويل بين المخزنين',0], 'Transfer Out':['تحويل صادر',-1], 'Transfer In':['تحويل وارد',1],
  'Return to Stock':['إرجاع سليم للمخزن',1], 'Damaged Return':['إرجاع تالف',0],
  'Return for Inspection':['إرجاع للفحص',0], 'Release from Inspection':['خروج من الفحص',1],
  'Return for Repair':['إرجاع للإصلاح',0], 'Return from Repair':['عودة من الإصلاح',1],
  'Damaged Disposal':['إعدام / تدوير تالف',0], 'Stock Adjustment (+)':['تسوية جرد بالزيادة',1],
  'Stock Adjustment (-)':['تسوية جرد بالعجز',-1]
};
const context = {
  baseItems: base.items.map(([id,code,name,unit,nu,locA,locB,min,openA,openB]) => ({id,code,name,unit,nu,locA,locB,min,openA,openB})),
  baseTx: base.tx.map((t,k) => ({...t,id:'sheet'+k,sheet:true,at:k})),
  extra: {parts:[],tx:[],tools:[],cust:[]}, hist:[], pastSheet:[], pastDocs:[], OPEN:{},
  WH:['ABESO','AESO'], TYPES, num:v=>Number(v)||0,
  ITEMS:[], BY:{}, TX:[], ST:{}, PAST:[]
};
vm.runInNewContext(computeSource + '\ncompute();', context);
const n = (item, wh) => context.ST[item+'|'+wh].av;
const assert = (ok, msg) => { if (!ok) throw new Error(msg); };
assert(n('I001','ABESO') === 10, 'I001 ABESO opening balance should remain 10');
assert(n('I001','AESO') === 17, 'I001 AESO should be 20 opening - 3 issued = 17');
assert(n('I002','ABESO') === 13, 'I002 ABESO should be 8 opening + 5 received = 13');
assert(n('I003','AESO') === 6, 'Damaged return must not increase usable stock');
assert(context.ST['I003|AESO'].dam === 2, 'Damaged return must be tracked separately');
assert(context.ST['I001|ABESO'].insp === 1, 'Inspection quantity must remain outside usable stock');
const total = Object.values(context.ST).reduce((sum, row) => sum + row.av, 0);
assert(total === 50, 'Total usable stock should equal 50 across both warehouses');
assert(context.TX.length === 4, 'All four demo movements should be included exactly once');
console.log('PASS: actual compute() stock calculation; AESO/ABESO balances, damaged/inspection buckets, and dashboard total.');
