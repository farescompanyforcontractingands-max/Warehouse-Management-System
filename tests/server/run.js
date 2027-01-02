// اختبارات الخادم على بيانات اصطناعية. التشغيل: node tests/server/run.js
'use strict';
const assert = require('assert'), fs = require('fs'), path = require('path');
const { makeEnv, load } = require('./fake-gas');
const CODE = process.env.BB_CODE || path.join(__dirname, '../../apps-script/Code.gs');
const results = [];
let cur = '';
async function T(id, name, fn) {
  try { await fn(); results.push([id, name, 'PASS', '']); } catch (e) { results.push([id, name, 'FAIL', String(e && e.message || e).split('\n')[0]]); }
}
const ok = (c, m) => assert.ok(c, m);

function fresh(opts) {
  const env = makeEnv(opts), c = load(env, CODE);
  const call = (tok, fn, ...a) => JSON.parse(JSON.stringify(c.api(tok, fn, a) ?? null));
  const fails = (f, re) => { let e = null; try { f(); } catch (x) { e = x; } assert.ok(e, 'كان لازم يرفض'); if (re) assert.ok(re.test(e.message), 'رسالة غير متوقعة: ' + e.message); return e; };
  c.createFirstAdmin_('Admin One', 'admin1', '123456');
  const tok = {}; const login = (u, p) => c.login(u, p).token;
  tok.admin = login('admin1', '123456');
  const mkUser = (uid, name, role, pin, recvName) => call(tok.admin, 'saveUser', { uid, name, role, pin, recvName: recvName || '' });
  mkUser('keep1', 'Keeper One', 'keeper', '111111'); mkUser('keep2', 'Keeper Two', 'keeper', '222222');
  mkUser('elec1', 'Ahmed Elec', 'electrical', '333333', 'Ahmed Elec'); mkUser('elec2', 'Omar Elec', 'electrical', '444444', 'Omar Elec');
  mkUser('view1', 'Viewer One', 'viewer', '555555');
  tok.keep = login('keep1', '111111'); tok.keep2 = login('keep2', '222222'); tok.elec = login('elec1', '333333'); tok.elec2 = login('elec2', '444444'); tok.view = login('view1', '555555');
  const app = env.sheets.App_Transactions;
  const rows = () => { const r = []; for (let i = 2; i <= 2001; i++) if (app.cell(i, 17)) r.push(app.g[i - 1]); return r; };
  const avail = (id, wh) => { env.sheets.Items.refresh(); for (let i = 6; env.sheets.Items.cell(i, 1); i++) if (env.sheets.Items.cell(i, 1) === id) return env.sheets.Items.cell(i, wh === 'ABESO' ? 12 : 16); };
  const bucket = (id, wh, k) => { const s = env.sheets.Stock_Status; s.refresh(); for (let i = 5; s.cell(i, 1); i++) if (s.cell(i, 1) === id && s.cell(i, 4) === wh) return s.cell(i, { insp: 7, rep: 9, dam: 11 }[k]); };
  let n = 0;
  const tx = (o) => Object.assign({ id: 't' + (++n) + Math.random().toString(36).slice(2, 6), date: '2026-12-20', type: 'Issue', item: '00001', wh: 'ABESO', qty: 1, ref: 'R' + n, recv: 'Ahmed Elec', hand: 'Keeper One', serial: '', notes: '' }, o);
  const audit = () => (env.sheets.App_Audit ? env.sheets.App_Audit.g.slice(1) : []);
  return { env, c, call, fails, tok, rows, avail, bucket, tx, audit, app, login, mkUser };
}
const byId = (S, id) => S.rows().find(r => r[16] === id);

(async () => {
  // ---------- 1: رصيد لا يصبح سالب + تجميع الأسطر ----------
  await T('1a', 'دفعة صرف 6+6 على رصيد 10 ترفض كلها ولا يُكتب شيء', () => {
    const S = fresh(); const before = S.rows().length;
    const e = S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ qty: 6 }), S.tx({ qty: 6 })]), /الرصيد المتاح/);
    ok(S.rows().length === before, 'كُتب صف'); ok(S.avail('00001', 'ABESO') === 10);
  });
  await T('1b', 'صرف 10 يمر والرصيد 0 ثم أي صرف إضافي يرفض (لا سالب أبداً)', () => {
    const S = fresh(); S.call(S.tok.keep, 'saveTx', [S.tx({ qty: 10 })]); ok(S.avail('00001', 'ABESO') === 0);
    S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ qty: 1 })]), /الرصيد المتاح/); ok(S.avail('00001', 'ABESO') === 0);
  });
  await T('1c', 'صنف مجهول يرفض + الرصيد في مخزن آخر لا يغطي', () => {
    const S = fresh(); S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ item: '09999' })]), /صنف غير معروف/);
    S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ wh: 'AESO', qty: 6 })]), /الرصيد المتاح/); // AESO عنده 5
  });
  await T('1d', 'تسوية سالبة (Stock Adjustment -) خاضعة لنفس الفحص', () => {
    const S = fresh(); S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Stock Adjustment (-)', qty: 11, ref: '' })]), /الرصيد المتاح/);
  });
  // ---------- 2: التحويل ذري ----------
  const leg = (S, o) => ({ out: S.tx(Object.assign({ type: 'Transfer Out', wh: 'ABESO', xref: 'TR-1', ref: 'T100', qty: 4 }, o)), inn: S.tx(Object.assign({ type: 'Transfer In', wh: 'AESO', xref: 'TR-1', ref: 'T100', qty: 4 }, o)) });
  await T('2a', 'تحويل ناجح: صادر ووارد معاً والرصيد يتحرك', () => {
    const S = fresh(); const { out, inn } = leg(S); S.call(S.tok.keep, 'saveTx', [out, inn]);
    ok(S.avail('00001', 'ABESO') === 6 && S.avail('00001', 'AESO') === 9 && S.rows().length === 2);
  });
  await T('2b', 'فشل في أي خطوة كتابة للتحويل: صفين أو صفر (مش ساق واحدة) والإعادة بنفس الـ id تنجح', () => {
    for (let k = 0; k <= 14; k++) {
      const S = fresh(); const { out, inn } = leg(S); S.env.writes = 0; S.env.failAfter = k;
      try { S.call(S.tok.keep, 'saveTx', [out, inn]); } catch (e) {}
      S.env.failAfter = null; const n = S.rows().length; ok(n === 0 || n === 2, 'failAfter=' + k + ' صفوف=' + n);
      S.call(S.tok.keep, 'saveTx', [out, inn]); ok(S.rows().length === 2 && S.avail('00001', 'ABESO') === 6, 'الإعادة فشلت عند ' + k);
    }
  });
  await T('2c', 'ساق واحدة / ساقان غير متطابقتين / نفس المخزن ترفض', () => {
    const S = fresh(); const { out, inn } = leg(S);
    S.fails(() => S.call(S.tok.keep, 'saveTx', [out]), /صادر ووارد/);
    S.fails(() => S.call(S.tok.keep, 'saveTx', [out, Object.assign({}, inn, { qty: 3 })]), /يتطابقوا/);
    S.fails(() => S.call(S.tok.keep, 'saveTx', [out, Object.assign({}, inn, { wh: 'ABESO' })]), /بين ABESO و AESO/);
    ok(S.rows().length === 0);
  });
  await T('2d', 'تحويل أكبر من رصيد المصدر يرفض كاملاً', () => {
    const S = fresh(); const { out, inn } = leg(S, { qty: 11 }); S.fails(() => S.call(S.tok.keep, 'saveTx', [out, inn]), /الرصيد المتاح/); ok(S.rows().length === 0);
  });
  // ---------- 3: توقيعان منفصلان ----------
  const issue = (S, o) => { const t = S.tx(Object.assign({ qty: 1, recv: 'Ahmed Elec' }, o)); S.call(S.tok.keep, 'saveTx', [t]); return t; };
  await T('3a', 'الحركة تُحفظ بتوقيعين "No" مهما أرسلت الواجهة', () => {
    const S = fresh(); const t = issue(S, { wsig: 'Yes - نعم', esig: 'Yes - نعم' }); const r = byId(S, t.id); ok(r[6] === 'No - لا' && r[7] === 'No - لا');
  });
  await T('3b', 'توقيع المخزن فقط لا يوقّع الكهرباء + تسجيل الهوية والوقت', () => {
    const S = fresh(); const t = issue(S); S.call(S.tok.keep, 'signWarehouse', [t.id]); const r = byId(S, t.id);
    ok(r[6] === 'Yes - نعم' && r[7] === 'No - لا', 'esig اتغير'); ok(/keep1/.test(r[20]) && /^2026-12-29|^2026-12-28/.test(r[21]) && r[22] === 'session', JSON.stringify(r.slice(20, 23)));
    S.fails(() => S.call(S.tok.keep, 'signWarehouse', [t.id]), /قبل كده/);
  });
  await T('3c', 'أمين المخزن/المدير لا يستطيع توقيع الكهرباء مباشرة (role)', () => {
    const S = fresh(); const t = issue(S);
    S.fails(() => S.call(S.tok.keep, 'signElectrical', [t.id]), /FORBIDDEN/); S.fails(() => S.call(S.tok.admin, 'signElectrical', [t.id]), /FORBIDDEN/);
    ok(byId(S, t.id)[7] === 'No - لا');
  });
  await T('3d', 'مستلم الكهرباء يوقّع بنفسه من جهازه (self-login) وباسمه فقط', () => {
    const S = fresh(); const t = issue(S); const t2 = issue(S, { recv: 'Omar Elec' });
    S.call(S.tok.elec, 'signElectrical', [t.id]); const r = byId(S, t.id); ok(r[7] === 'Yes - نعم' && /elec1/.test(r[23]) && r[25] === 'self-login' && r[24].length >= 16);
    S.fails(() => S.call(S.tok.elec, 'signElectrical', [t2.id]), /مش باسم/); ok(byId(S, t2.id)[7] === 'No - لا');
    S.fails(() => S.call(S.tok.elec, 'signWarehouse', [t.id]), /FORBIDDEN/);
  });
  await T('3e', 'اعتماد على جهاز الأمين: رقم المستلم السري مطلوب ويُسجّل الجهاز', () => {
    const S = fresh(); const t = issue(S);
    S.fails(() => S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec1', '000000'), /غلط/); ok(byId(S, t.id)[7] === 'No - لا');
    S.fails(() => S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'keep1', '111111'), /مش مستلم كهرباء/);
    S.fails(() => S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec2', '444444'), /مش باسم/);
    S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec1', '333333'); const r = byId(S, t.id);
    ok(r[7] === 'Yes - نعم' && /elec1/.test(r[23]) && r[25] === 'pin-on-device:keep1', JSON.stringify(r.slice(23, 26)));
    S.fails(() => S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec1', '333333'), /قبل كده/);
  });
  await T('3f', 'لا توجد دالة توقيع تلقائي للطرفين (signTx القديمة غير موجودة)', () => {
    const S = fresh(); ok(typeof S.c.signTx === 'undefined'); S.fails(() => S.call(S.tok.admin, 'signTx', ['x']), /غير مسموح/);
  });
  await T('3g', 'محاولات رقم مستلم الكهرباء الخاطئة تقفل حسابه بعد 5', () => {
    const S = fresh(); const t = issue(S);
    for (let i = 0; i < 5; i++) try { S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec1', '000000'); } catch (e) {}
    S.fails(() => S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec1', '333333'), /LOCKED/);
  });
  await T('3h', 'تعديل التاريخ/المستلم بعد التوقيع ممنوع', () => {
    const S = fresh(); const t = issue(S); S.call(S.tok.keep, 'signWarehouse', [t.id]);
    S.fails(() => S.call(S.tok.keep, 'updateTx', [t.id], { recv: 'Someone Else' }), /موقّعة/); S.fails(() => S.call(S.tok.keep, 'updateTx', [t.id], { notes: 'ok' }), /موقّعة/);
  });
  // ---------- 4: لا حذف بلا تدقيق ----------
  await T('4a', 'لا يوجد حذف مباشر للحركات (deleteTx غير موجودة)', () => {
    const S = fresh(); ok(typeof S.c.deleteTx === 'undefined'); S.fails(() => S.call(S.tok.admin, 'deleteTx', ['x']), /غير مسموح/);
  });
  await T('4b', 'الإلغاء: مدير فقط + سبب إلزامي + حركة عكسية مرتبطة + الرصيد يرجع', () => {
    const S = fresh(); const t = issue(S, { qty: 3 }); ok(S.avail('00001', 'ABESO') === 7);
    S.fails(() => S.call(S.tok.keep, 'voidTx', t.id, 'غلط'), /FORBIDDEN/); S.fails(() => S.call(S.tok.admin, 'voidTx', t.id, ''), /مطلوب/);
    S.call(S.tok.admin, 'voidTx', t.id, 'تسجيل بالخطأ');
    ok(S.avail('00001', 'ABESO') === 10); const rs = S.rows(); ok(rs.length === 2);
    const rev = rs.find(r => /^VOID_OF/.test(r[26])); ok(rev[1] === 'Return to Stock' && rev[13] === 'VOID:' + t.id && /تسجيل بالخطأ/.test(rev[14]));
    ok(byId(S, t.id)[26] === 'VOIDED_BY:' + rev[16]);
    const a = S.audit().find(r => r[1] === 'voidTx'); ok(a && a[9] === 'تسجيل بالخطأ' && a[6] === 'admin1', 'سجل التدقيق');
    S.fails(() => S.call(S.tok.admin, 'voidTx', t.id, 'تاني'), /ملغاة/); S.fails(() => S.call(S.tok.admin, 'voidTx', rev[16], 'عكس العكس'), /عكسية/);
  });
  await T('4c', 'إلغاء تحويل يعكس الساقين معاً أو لا شيء (مع فحص رصيد الوجهة)', () => {
    const S = fresh(); const { out, inn } = leg(S); S.call(S.tok.keep, 'saveTx', [out, inn]);
    S.call(S.tok.keep, 'saveTx', [S.tx({ wh: 'AESO', qty: 8, ref: 'X1' })]); // الوجهة بقى عندها 1 بس
    const before = S.rows().length; S.fails(() => S.call(S.tok.admin, 'voidTx', out.id, 'إلغاء التحويل'), /الرصيد المتاح/); ok(S.rows().length === before, 'كُتب جزء');
    S.call(S.tok.admin, 'saveTx', [S.tx({ type: 'Receipt', wh: 'AESO', qty: 10, ref: '' })]).catch?.(() => 0);
  });
  await T('4d', 'إلغاء تحويل سليم يرجع الأرصدة', () => {
    const S = fresh(); const { out, inn } = leg(S); S.call(S.tok.keep, 'saveTx', [out, inn]); S.call(S.tok.admin, 'voidTx', out.id, 'تحويل بالغلط');
    ok(S.avail('00001', 'ABESO') === 10 && S.avail('00001', 'AESO') === 5 && S.rows().length === 4);
  });
  await T('4e', 'حركات التالف/الفحص/الإصلاح لا تُعكس تلقائياً ولا تتغير أرصدتها', () => {
    const S = fresh(); const t = S.tx({ type: 'Damaged Return', qty: 2, ref: '' }); S.call(S.tok.keep, 'saveTx', [t]);
    S.fails(() => S.call(S.tok.admin, 'voidTx', t.id, 'محاولة'), /مش بيتلغي/); ok(S.bucket('00001', 'ABESO', 'dam') === 2 && S.avail('00001', 'ABESO') === 10);
  });
  await T('4f', 'الحذف الناعم للسندات والكتالوج: يبقى الصف + تدقيق', () => {
    const S = fresh(); const d = { id: 'c1', no: '1', date: '2026-12-20', who: 'A', hand: 'B', lines: [{ name: 'Drill', qty: 1 }] };
    S.call(S.tok.keep, 'saveCust', d); S.fails(() => S.call(S.tok.keep, 'voidCust', 'c1', 'x y z'), /FORBIDDEN/);
    const g = S.call(S.tok.admin, 'voidCust', 'c1', 'سند مكرر'); ok(g.cust.length === 0); ok(S.env.sheets.App_Custody.cell(2, 9) === 'VOID' && S.env.sheets.App_Custody.cell(2, 1) === 'c1');
    S.call(S.tok.keep, 'saveTcat', [{ id: 'k1', item: 'Wrench', qty: 2, pieces: 1 }]); S.call(S.tok.admin, 'voidTcat', 'k1', 'تكرار'); ok(S.env.sheets.App_ToolCatalog.cell(2, 12) === 'VOID' && S.call(S.tok.viewer || S.tok.view, 'getData').tcat.length === 0);
    ok(S.audit().filter(r => /void/.test(r[1])).length >= 2);
  });
  // ---------- 5: الخادم يفرض الحقول ----------
  await T('5a', 'استدعاء saveTx مباشرة بحقول ناقصة/خاطئة يرفض (11 حالة)', () => {
    const S = fresh(); const bad = [
      { ref: '' }, { recv: '' }, { hand: '' }, { type: 'Hack;DROP' }, { type: '' }, { wh: 'MARS' }, { wh: '' }, { date: '2026-02-31' }, { date: 'x' }, { qty: -1 }, { qty: 0 }, { qty: 'abc' }, { item: '77777' }, { notes: 'x'.repeat(501) }, { id: 'bad id!' }];
    bad.forEach((b, i) => S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx(b)]), null)); ok(S.rows().length === 0);
    S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Receipt', ref: '', wh: 'AESO', qty: 5 })]); ok(S.rows().length === 1); // Receipt بدون Ref مسموح
  });
  await T('5b', 'updateTx: تاريخ غير صالح يرفض ولا يمسح التاريخ', () => {
    const S = fresh(); const t = issue(S); S.fails(() => S.call(S.tok.keep, 'updateTx', [t.id], { date: '2026-13-40' }), /تاريخ/); ok(byId(S, t.id)[0] === '2026-12-20' || byId(S, t.id)[0] !== '');
  });
  // ---------- 6: التالف/الفحص/الإصلاح خارج المتاح ----------
  await T('6a', 'Damaged Return لا يغيّر المتاح والتالف في حاويته', () => {
    const S = fresh(); S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Damaged Return', qty: 3, ref: '' })]); ok(S.avail('00001', 'ABESO') === 10 && S.bucket('00001', 'ABESO', 'dam') === 3);
  });
  await T('6b', 'الإفراج من الفحص لا يزيد عن رصيد الفحص', () => {
    const S = fresh(); S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Release from Inspection', qty: 1, ref: '' })]), /تحت الفحص/);
    S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Return for Inspection', qty: 3, ref: '' })]); ok(S.avail('00001', 'ABESO') === 10 && S.bucket('00001', 'ABESO', 'insp') === 3);
    S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Release from Inspection', qty: 2, ref: '' })]); ok(S.avail('00001', 'ABESO') === 12 && S.bucket('00001', 'ABESO', 'insp') === 1);
    S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Release from Inspection', qty: 2, ref: '' })]), /تحت الفحص/); ok(S.avail('00001', 'ABESO') === 12);
  });
  await T('6c', 'الرجوع من الإصلاح وإعدام التالف لا يتجاوزان رصيد حاويتهما', () => {
    const S = fresh(); S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Return from Repair', qty: 1, ref: '' })]), /تحت الإصلاح/);
    S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Damaged Disposal', qty: 1, wh: 'ABESO', ref: '' })]), /التالف/);
    S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Damaged Return', qty: 2, ref: '' })]); S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Damaged Disposal', qty: 2, ref: '' })]); ok(S.bucket('00001', 'ABESO', 'dam') === 0 && S.avail('00001', 'ABESO') === 10);
  });
  // ---------- 7: تكرار Ref N. على الحالات السبع ----------
  await T('7a', 'سبع حالات صرف+مرتجع بنفس Ref تُقبل وكل حركة لها id وصف مستقل', () => {
    const S = fresh(); for (let i = 1; i <= 7; i++) { S.call(S.tok.keep, 'saveTx', [S.tx({ ref: 'REF' + i, qty: 1 })]); S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Return to Stock', ref: 'REF' + i, qty: 1 })]); }
    ok(S.rows().length === 14 && new Set(S.rows().map(r => r[16])).size === 14); ok(S.avail('00001', 'ABESO') === 10);
  });
  await T('7b', 'نسخة طبق الأصل (نفس Ref/النوع/الصنف/المخزن/السيريال) بـ id جديد ترفض', () => {
    const S = fresh(); S.call(S.tok.keep, 'saveTx', [S.tx({ ref: 'D1' })]); S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ ref: 'd1' })]), /متسجلة قبل كده/);
    S.call(S.tok.keep, 'saveTx', [S.tx({ ref: 'D1', serial: 'S2' })]); S.call(S.tok.keep, 'saveTx', [S.tx({ ref: 'D1', item: '00002' })]); ok(S.rows().length === 3);
  });
  // ---------- 8: العهدة ----------
  const T1 = { code: 'T-1', name: 'Multimeter', serial: 'SN1', who: 'Ahmed Elec', wh: 'ABESO', date: '2026-12-20', ref: 'C100' };
  const issueTool = (S, o) => { S.call(S.tok.keep, 'saveTool', Object.assign({}, T1, o)); const sh = S.env.sheets.Tools_Custody; let r = 5; while (sh.cell(r + 1, 3)) r++; return 'tool' + r; };
  await T('8a', 'تسليم ثم إرجاع، وإرجاع مكرر يرفض، وكل ده في دفتر الأحداث', () => {
    const S = fresh(); const id = issueTool(S); S.call(S.tok.keep, 'saveTool', { id, name: 'Multimeter', back: '2026-12-21' });
    S.fails(() => S.call(S.tok.keep, 'saveTool', { id, name: 'Multimeter', back: '2026-12-22' }), /مش نشطة/); const led = S.call(S.tok.keep, 'getCustodyLedger', id); ok(led.map(e => e.type).join() === 'issue,return');
    S.fails(() => S.call(S.tok.keep, 'saveTool', Object.assign({}, T1, { ref: '' })), /مطلوب/);
  });
  await T('8b', 'النقل بين شخصين: الحائز السابق محفوظ، ولا يعدّل السجل القديم', () => {
    const S = fresh(); const id = issueTool(S); const sh = S.env.sheets.Tools_Custody;
    S.fails(() => S.call(S.tok.keep, 'transferTool', { id, to: 'ahmed elec', reason: 'نقل', date: '2026-12-22' }), /نفس الحائز/);
    S.fails(() => S.call(S.tok.keep, 'transferTool', { id, to: 'Omar Elec', reason: '', date: '2026-12-22' }), /مطلوب/);
    S.call(S.tok.keep, 'transferTool', { id, to: 'Omar Elec', reason: 'انتقال للموقع B', date: '2026-12-22' });
    const oldR = +id.slice(4); ok(sh.cell(oldR, 8) === 'Transferred' && sh.cell(oldR, 5) === 'Ahmed Elec' && sh.cell(oldR, 16) === 'نقل إلى Omar Elec');
    ok(sh.cell(oldR + 1, 5) === 'Omar Elec' && sh.cell(oldR + 1, 8) === 'Active'); const led = S.call(S.tok.keep, 'getCustodyLedger', id); const tr = led.find(e => e.type === 'transfer');
    ok(tr.from === 'Ahmed Elec' && tr.to === 'Omar Elec' && tr.reason === 'انتقال للموقع B' && tr.by === 'Keeper One');
    S.fails(() => S.call(S.tok.keep, 'transferTool', { id, to: 'X Y Z', reason: 'abc', date: '2026-12-22' }), /مش نشطة/);
  });
  await T('8c', 'الفقد بسبب إلزامي، وعلى عهدة نشطة فقط', () => {
    const S = fresh(); const id = issueTool(S); S.fails(() => S.call(S.tok.keep, 'lostTool', { id, reason: '', date: '2026-12-23' }), /مطلوب/);
    S.call(S.tok.keep, 'lostTool', { id, reason: 'ضاعت في الموقع', date: '2026-12-23' }); ok(S.env.sheets.Tools_Custody.cell(+id.slice(4), 8) === 'Lost');
    S.fails(() => S.call(S.tok.keep, 'lostTool', { id, reason: 'تاني', date: '2026-12-23' }), /مش نشطة/); ok(S.call(S.tok.view, 'getData').tools.find(t => t.id === id).status === 'Lost');
  });
  await T('8d', 'الجرد: فروق مفتوحة + عدم التكرار + كميات سالبة تُرفض + التسوية بقرار مدير', () => {
    const S = fresh(); const a = issueTool(S), b = issueTool(S, { code: 'T-2', name: 'Drill', serial: 'SN2' }), c2 = issueTool(S, { code: 'T-3', name: 'Saw', serial: 'SN3' });
    const cnt = { countId: 'cnt1', date: '2026-12-24', wh: 'ABESO', entries: [{ id: a, state: 'present' }, { id: b, state: 'missing', note: 'مش لاقيينه' }, { id: c2, state: 'other', holder: 'Omar Elec' }] };
    S.fails(() => S.call(S.tok.keep, 'custodyCount', Object.assign({}, cnt, { countId: 'neg', entries: [{ id: a, state: 'present', qty: -1 }] })), /كمية/);
    const r = S.call(S.tok.keep, 'custodyCount', cnt); ok(r.ok === 1 && r.variances.length === 2);
    S.fails(() => S.call(S.tok.keep, 'custodyCount', cnt), /اتسجل قبل كده/);
    S.fails(() => S.call(S.tok.keep, 'settleVariance', { ev: r.variances[0], action: 'lost', reason: 'تسوية' }), /FORBIDDEN/);
    S.call(S.tok.admin, 'settleVariance', { ev: r.variances[0], action: 'lost', reason: 'ثبت فقده', date: '2026-12-25' }); ok(S.env.sheets.Tools_Custody.cell(+b.slice(4), 8) === 'Lost');
    S.call(S.tok.admin, 'settleVariance', { ev: r.variances[1], action: 'reassign', reason: 'موجود مع عمر' }); ok(S.env.sheets.Tools_Custody.cell(+c2.slice(4), 8) === 'Transferred');
    S.fails(() => S.call(S.tok.admin, 'settleVariance', { ev: r.variances[0], action: 'dismiss', reason: 'تاني' }), /اتسوّى قبل كده/);
    const led = S.call(S.tok.keep, 'getCustodyLedger', ''); ok(led.filter(e => /^variance/.test(e.type) && e.open).length === 0 && led.filter(e => e.type === 'settle').length === 2);
  });
  await T('8e', 'دفتر العهدة إضافة فقط: الأحداث القديمة لا تتغير عند الأحداث الجديدة', () => {
    const S = fresh(); const id = issueTool(S); const snap = JSON.stringify(S.env.sheets.App_CustodyLedger.g.slice(0, 2));
    S.call(S.tok.keep, 'transferTool', { id, to: 'Omar Elec', reason: 'نقل جديد', date: '2026-12-22' }); ok(JSON.stringify(S.env.sheets.App_CustodyLedger.g.slice(0, 2)) === snap);
  });
  await T('8f', 'سندات العهدة: كمية سالبة/صفر وتواريخ خاطئة وقيم ناقصة ترفض', () => {
    const S = fresh(); const d = o => Object.assign({ id: 'c9', no: '1', date: '2026-12-20', who: 'A', hand: 'B', lines: [{ name: 'Drill', qty: 1 }] }, o);
    [{ lines: [{ name: 'X', qty: -2 }] }, { lines: [{ name: 'X', qty: 0 }] }, { lines: [] }, { date: '2026-99-99' }, { who: '' }, { id: 'a b' }].forEach(o => S.fails(() => S.call(S.tok.keep, 'saveCust', d(o)), null));
    S.fails(() => S.call(S.tok.keep, 'saveTcat', [{ id: 'k', item: 'W', qty: -3 }]), /عدد صحيح/);
  });
  // ---------- 9: الصلاحيات من جهة الخادم ----------
  await T('9a', 'لا token / token مزيف / منتهي ⇒ AUTH', () => {
    const S = fresh(); S.fails(() => S.c.api('', 'getData', []), /AUTH/); S.fails(() => S.c.api('a'.repeat(48), 'getData', []), /AUTH/); S.fails(() => S.c.api(null, 'saveTx', []), /AUTH/);
    S.env.now += 6 * 3600e3 + 1000; S.fails(() => S.c.api(S.tok.admin, 'getData', []), /AUTH/);
  });
  await T('9b', 'مصفوفة الأدوار عبر الاستدعاء المباشر (viewer/keeper/electrical/admin)', () => {
    const S = fresh(); const t = S.tx({ type: 'Receipt', ref: '' }); const exp = (tok, fn, args, allowed) => { let e = null; try { S.c.api(tok, fn, args); } catch (x) { e = x; } if (allowed) ok(!e || !/FORBIDDEN/.test(e.message), fn + ' اتمنع بالغلط: ' + (e && e.message)); else ok(e && /FORBIDDEN/.test(e.message), fn + ' ما اتمنعش'); };
    exp(S.tok.view, 'saveTx', [[t]], false); exp(S.tok.elec, 'saveTx', [[t]], false); exp(S.tok.view, 'getData', [], true); exp(S.tok.keep, 'saveItem', [{ id: '00001', name: 'x' }], false);
    exp(S.tok.keep, 'saveUser', [{}], false); exp(S.tok.keep, 'listUsers', [], false); exp(S.tok.keep, 'voidTx', ['x', 'abc'], false); exp(S.tok.keep, 'saveBrand', [{}], false); exp(S.tok.view, 'saveTool', [{}], false);
    exp(S.tok.elec, 'saveCust', [{}], false); exp(S.tok.keep, 'settleVariance', [{}], false); exp(S.tok.view, 'savePhoto', ['a', 'b'], false); exp(S.tok.keep, 'saveTx', [[t]], true); exp(S.tok.admin, 'saveItem', [{ id: '00001', name: 'N' }], true);
  });
  await T('9c', 'السطح العام للخادم = قائمة بيضاء فقط (لا دوال مكشوفة لـ google.script.run)', () => {
    const S = fresh(); const pub = Object.keys(S.c).filter(k => typeof S.c[k] === 'function' && !k.endsWith('_') && !/^(Date|Number|String|Array|Object|RegExp|Error|isFinite|parseInt|parseFloat|encodeURIComponent|unescape)$/.test(k)).sort();
    assert.deepStrictEqual(pub, ['api', 'benchmarkPinHash', 'bootstrap', 'doGet', 'doPost', 'login', 'migrateLegacyUsers', 'onOpen', 'resetAdminPin', 'setupAdmin'], pub.join());
  });
  await T('9d', 'دوال المحرر (setupAdmin/reset/migrate) مرفوضة لو نُفِّذت من زائر الويب', () => {
    const S = fresh(); S.env.emails.active = ''; ['setupAdmin', 'resetAdminPin', 'migrateLegacyUsers', 'benchmarkPinHash'].forEach(f => S.fails(() => S.c[f](), /للمحرر/)); S.env.emails.active = 'visitor@x.test'; S.fails(() => S.c.migrateLegacyUsers(), /للمحرر/);
  });
  await T('9e', 'getData لا يرجّع أي هاش/ملح، ولا مستخدمين، ويحمل هوية المستخدم', () => {
    const S = fresh(); const g = S.call(S.tok.view, 'getData'); const j = JSON.stringify(g); ok(!/"salt"|"h":|scheme|BB_U_/.test(j) && g.brand.users === '' && g.me.uid === 'view1' && g.me.role === 'viewer');
  });
  await T('9f', 'تعطيل/تغيير دور مستخدم يسري فوراً على token القائم', () => {
    const S = fresh(); S.call(S.tok.admin, 'setUserActive', 'keep2', false); S.fails(() => S.c.api(S.tok.keep2, 'getData', []), /AUTH/);
    S.call(S.tok.admin, 'saveUser', { uid: 'keep1', name: 'Keeper One', role: 'viewer' }); S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Receipt', ref: '' })]), /FORBIDDEN|AUTH/);
  });
  await T('9g', 'قفل المحاولات: 5 أخطاء ⇒ قفل 10 دقائق (حتى بالرقم الصح) ثم يفتح، ومستخدم آخر لا يتأثر', () => {
    const S = fresh(); for (let i = 0; i < 5; i++) S.fails(() => S.c.login('keep1', '000000'), /غلط|LOCKED/); S.fails(() => S.c.login('keep1', '111111'), /LOCKED/); ok(S.c.login('keep2', '222222').token);
    S.env.now += 601e3; ok(S.c.login('keep1', '111111').token);
  });
  await T('9h', 'المدير الأول مرة واحدة فقط (لا طريقة تأسيس ثانية) + الواجهة لا تنشئ مديراً', () => {
    const env = require('./fake-gas').makeEnv(), c = load(env, CODE); env.uiAnswers = ['Boss', 'boss', '654321', '654321']; c.setupAdmin(); ok(c.bootstrap().needsSetup === false);
    env.uiAnswers = ['Eve', 'eve1', '999999', '999999']; assert.throws(() => c.setupAdmin(), /مقفول/); assert.throws(() => c.createFirstAdmin_('X', 'xxx1', '123456'), /مقفول/);
    ok(c.login('boss', '٦٥٤٣٢١').token, 'أرقام عربية');
  });
  await T('9i', 'قواعد المستخدمين: رقم 6-12، لا حذف آخر مدير، reset للمدير الموجود فقط', () => {
    const S = fresh(); S.fails(() => S.call(S.tok.admin, 'saveUser', { uid: 'newu', name: 'N', role: 'keeper', pin: '1234' }), /6 إلى 12/);
    S.fails(() => S.call(S.tok.admin, 'saveUser', { uid: 'admin1', name: 'A', role: 'keeper' }), /آخر مدير/); S.fails(() => S.call(S.tok.admin, 'setUserActive', 'admin1', false), /آخر مدير/);
    S.fails(() => S.call(S.tok.admin, 'saveUser', { uid: 'el3', name: 'E', role: 'electrical', pin: '123456' }), /اسم الاستلام/); S.fails(() => S.c.resetAdminCore_('ghost', '123456'), /مفيش مدير/);
    S.c.resetAdminCore_('admin1', '777777'); ok(S.c.login('admin1', '777777').token); S.fails(() => S.c.resetAdminCore_('keep1', '123456'), /مفيش مدير/);
  });
  await T('9j', 'الدخول بنسخة المستخدمين القديمة (هاش الواجهة القديمة) يشتغل ثم يُرقّى', () => {
    const body = fs.readFileSync(path.join(__dirname, '../../web-src/body.html'), 'utf8'), i = body.indexOf('function legacySha256('), j = body.indexOf('function sha256(', i);
    const legacyClient = new Function('TextEncoder', body.slice(i, j) + ';return legacySha256')(TextEncoder); const salt = 'abc123', pin = '4821'; let h = legacyClient(salt + ':' + pin); for (let k = 0; k < 3000; k++) h = legacyClient(h + salt + pin);
    const S = fresh(); ['x', 'héllo', 'مرحبا ✓ 😀', 'a'.repeat(100)].forEach(s => ok(S.c.legacySha_(s) === legacyClient(s), 'تطابق legacy'));
    const done = S.c.migrateCore_([{ id: 'u1', name: 'Old Keeper', role: 'keeper', salt, h }]); ok(done.length === 1);
    const tk = S.c.login('oldkeeper', '٤٨٢١').token; ok(tk); ok(/^(v2|pbkdf2-sha256)$/.test(JSON.parse(S.env.props['BB_U_oldkeeper']).scheme)); ok(S.c.login('oldkeeper', '4821').token);
  });
  await T('9k', 'doPost: login/api بدون مفتاح مشترك، والرفض يرجع ok:false', () => {
    const S = fresh(); const post = o => JSON.parse(S.c.doPost({ postData: { contents: JSON.stringify(o) } }).text);
    const l = post({ fn: 'login', args: ['keep1', '111111'] }); ok(l.ok && l.data.token); ok(post({ fn: 'getData', token: l.data.token, args: [] }).ok);
    ok(!post({ fn: 'getData', args: [] }).ok); ok(!post({ fn: 'saveTx', token: 'x', args: [[]] }).ok); ok(!post({ fn: 'login', args: ['keep1', 'bad'] }).ok); ok(post({ fn: 'bootstrap' }).ok);
  });
  // ---------- 10: التزامن وإعادة الإرسال ----------
  await T('10a', 'إعادة إرسال نفس الحركة (نفس id) = صف واحد بدون خطأ', () => {
    const S = fresh(); const t = S.tx({ qty: 2 }); S.call(S.tok.keep, 'saveTx', [t]); S.call(S.tok.keep, 'saveTx', [t]); S.call(S.tok.keep, 'saveTx', [t]); ok(S.rows().length === 1 && S.avail('00001', 'ABESO') === 8);
  });
  await T('10b', 'جهازان يصرفان آخر 10 وحدات بالتتابع تحت القفل: واحد يمر والتاني يرفض', () => {
    const S = fresh(); S.call(S.tok.keep, 'saveTx', [S.tx({ qty: 10, ref: 'A1' })]); S.fails(() => S.call(S.tok.keep2, 'saveTx', [S.tx({ qty: 10, ref: 'B1' })]), /الرصيد المتاح/); ok(S.avail('00001', 'ABESO') === 0);
  });
  await T('10c', 'كل الكتابات تحدث تحت القفل (الأداة تفشل لو كتابة بدون قفل) + القفل المشغول يمنع الكتابة', () => {
    const S = fresh(); S.env.lockHeld = true; S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Receipt', ref: '' })]), /NOT_REENTRANT|LOCK/); S.env.lockHeld = false; ok(S.rows().length === 0 && !S.env.lockHeld);
    S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Receipt', ref: '' })]); ok(!S.env.lockHeld, 'القفل اتحرر');
  });
  await T('10d', 'فشل وسط عملية يحرر القفل (لا قفل عالق)', () => {
    const S = fresh(); S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ qty: 99 })]), null); ok(!S.env.lockHeld); S.call(S.tok.keep, 'saveTx', [S.tx({ qty: 1 })]);
  });
  await T('11a', 'تخمين أسماء مستخدمين عشوائية لا يكتب في Script Properties (منع ملء التخزين) ويتقفل بالكاش', () => {
    const S = fresh(); const before = Object.keys(S.env.props).length;
    for (let i = 0; i < 40; i++) S.fails(() => S.c.login('ghost' + i, '000000'), /غلط/);
    ok(Object.keys(S.env.props).length === before, 'اتكتب ' + (Object.keys(S.env.props).length - before) + ' مفتاح');
    for (let i = 0; i < 5; i++) try { S.c.login('ghostx', '000000'); } catch (e) {}
    S.fails(() => S.c.login('ghostx', '000000'), /LOCKED/); S.env.now += 601e3; S.fails(() => S.c.login('ghostx', '000000'), /غلط/);
    S.fails(() => S.c.login('a', '000000'), /غلط/); S.fails(() => S.c.login('x'.repeat(5000), '000000'), /غلط/); ok(Object.keys(S.env.props).length === before);
  });
  await T('11b', 'قفل مستخدم موجود يفضل محفوظ ويتصفّر بعد نجاح الدخول', () => {
    const S = fresh(); for (let i = 0; i < 4; i++) S.fails(() => S.c.login('keep1', '000000'), /غلط/); ok(S.c.login('keep1', '111111').token);
    for (let i = 0; i < 4; i++) S.fails(() => S.c.login('keep1', '000000'), /غلط/); ok(S.c.login('keep1', '111111').token, 'العدّاد ماتصفّرش');
  });
  await T('11c', 'عدد دورات PBKDF2 الافتراضي للإنتاج لا يزيد عن 20000 (تفادي تجاوز الحد الزمني)', () => {
    const src = fs.readFileSync(CODE, 'utf8'); const m = src.match(/\) \? 1500 : (\d+);/) || src.match(/PIN_ITER_ = (\d+)/); ok(m && +m[1] <= 20000 && +m[1] >= 1500, m && m[0]);
  });

  await T('11d', 'كل مستخدم يحتفظ بعدد دوراته (iter) والتحقق يستخدمه، حتى لو الافتراضي اتغيّر', () => {
    const S = fresh(); const salt = 'ab'.repeat(16);
    S.c.putUser_({ uid: 'itertest', name: 'Iter', role: 'viewer', recvName: '', active: true, authVersion: 1, scheme: 'pbkdf2-sha256', salt, iter: 777, h: S.c.pbkdf2Sha256_('246810', salt, 777) });
    ok(S.c.login('itertest', '246810').token); ok(JSON.parse(S.env.props.BB_U_itertest).iter === 777, 'اتغيّر iter');
    S.fails(() => S.c.login('itertest', '246811'), /غلط/);
  });

  await T('11e', 'عداد الأسماء غير الموجودة ذري: القفل المشغول يرفض مغلقًا، والخامسة تقفل المعرّف', () => {
    const S = fresh();
    S.env.scriptLockHeld = true;
    S.fails(() => S.c.login('ghost-lock', '000000'), /SCRIPT_LOCK_NOT_REENTRANT/);
    S.env.scriptLockHeld = false;
    for (let i = 0; i < 4; i++) S.fails(() => S.c.login('ghost-atomic', '000000'), /غلط/);
    S.fails(() => S.c.login('ghost-atomic', '000000'), /LOCKED/);
    S.fails(() => S.c.login('ghost-atomic', '000000'), /LOCKED/);
  });

  // ---------- 12: سياسة التوقيعات (Issue / Transfer Out / Return for Inspection فقط) ----------
  const sigOf = (S, id) => { const r = byId(S, id); return { w: /^Yes/.test(r[6]), e: /^Yes/.test(r[7]) }; };
  const savePending = (S, type) => {
    if (type === 'Transfer Out') { const { out, inn } = leg(S, { recv: 'Ahmed Elec' }); S.call(S.tok.keep, 'saveTx', [out, inn]); return { t: out, partner: inn }; }
    const o = { type, qty: 1, recv: 'Ahmed Elec' }; if (type === 'Return for Inspection') o.ref = ''; const t = S.tx(o); S.call(S.tok.keep, 'saveTx', [t]); return { t };
  };
  for (const type of ['Issue', 'Transfer Out', 'Return for Inspection']) {
    await T('12-' + type, type + ': يُحفظ معلّقًا بتوقيعين "No" مهما أرسلت الواجهة، والتوقيعان منفصلان وكلاهما مطلوب', () => {
      const S = fresh();
      const t0 = S.tx({ type: type === 'Transfer Out' ? 'Issue' : type, wsig: 'Yes - نعم', esig: 'Yes - نعم' }); // محاولة تمرير توقيعات من الواجهة
      if (type !== 'Transfer Out') { S.call(S.tok.keep, 'saveTx', [t0]); const s0 = sigOf(S, t0.id); ok(!s0.w && !s0.e, 'اتحفظ موقّع تلقائي'); }
      const S2 = fresh(); const { t } = savePending(S2, type); let s = sigOf(S2, t.id); ok(!s.w && !s.e, 'مش معلّقة');
      S2.call(S2.tok.keep, 'signWarehouse', [t.id]); s = sigOf(S2, t.id); ok(s.w && !s.e, 'توقيع المخزن وحده لازم يسيب الكهرباء معلّقة');
      S2.fails(() => S2.call(S2.tok.keep, 'signElectrical', [t.id]), /FORBIDDEN/);
      S2.call(S2.tok.elec, 'signElectrical', [t.id]); s = sigOf(S2, t.id); ok(s.w && s.e, 'مكتملة');
    });
  }
  await T('12-order', 'توقيع الكهرباء أولًا ثم المخزن يعمل برضه، ولا يتوقّع أحد الطرفين عن الآخر (Return for Inspection)', () => {
    const S = fresh(); const { t } = savePending(S, 'Return for Inspection'); S.call(S.tok.elec, 'signElectrical', [t.id]); let s = sigOf(S, t.id); ok(!s.w && s.e);
    S.call(S.tok.keep, 'signWarehouse', [t.id]); s = sigOf(S, t.id); ok(s.w && s.e);
  });
  await T('12-lock', 'Return for Inspection: بعد أي توقيع لا يُعدّل التاريخ/المرجع/المستلم/الملاحظات/السيريال/الموقع، والتعديل قبل التوقيع مسموح', () => {
    const S = fresh(); const { t } = savePending(S, 'Return for Inspection'); S.call(S.tok.keep, 'updateTx', [t.id], { notes: 'قبل التوقيع' });
    S.call(S.tok.keep, 'signWarehouse', [t.id]);
    ['notes', 'serial', 'loc', 'ref', 'recv', 'hand', 'date'].forEach(f => S.fails(() => S.call(S.tok.keep, 'updateTx', [t.id], { [f]: f === 'date' ? '2026-12-21' : 'x9' }), /موقّعة/));
  });
  await T('12-release', 'Release from Inspection لا يحتاج توقيعين: يُحفظ مكتمل، وأي محاولة توقيع ترفض', () => {
    const S = fresh(); S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Return for Inspection', qty: 2, ref: '', recv: 'Ahmed Elec' })]);
    const rel = S.tx({ type: 'Release from Inspection', qty: 1, ref: '', recv: 'Ahmed Elec' }); S.call(S.tok.keep, 'saveTx', [rel]); const s = sigOf(S, rel.id); ok(s.w && s.e);
    S.fails(() => S.call(S.tok.keep, 'signWarehouse', [rel.id]), /مش محتاجة توقيع/); S.fails(() => S.call(S.tok.elec, 'signElectrical', [rel.id]), /مش محتاجة توقيع/);
    S.call(S.tok.keep, 'updateTx', [rel.id], { notes: 'مسموح: لا توقيع مطلوب' });
  });
  await T('12-schema', 'App_Transactions: R=Audit_Flag محفوظ، والبيانات الوصفية S:AA تُكتب تحت القفل فقط', () => {
    const S = fresh(); S.app.put(2, 18, 'KEEP_AUDIT_FLAG');
    const t = S.tx({ qty: 1 }); S.call(S.tok.keep, 'saveTx', [t]);
    const r = byId(S, t.id);
    ok(S.app.cell(2, 18) === 'KEEP_AUDIT_FLAG', 'اتكتب فوق Audit_Flag');
    ok(S.app.getMaxColumns() >= 27, 'الأعمدة S:AA لم تُجهز');
    ok(/keep1/.test(r[18]) && r[19] !== '' && r[20] === '', 'ترتيب metadata غير صحيح');
  });
  await T('12-types', 'النوع "Inspection" غير موجود ويُرفض، وأنواع بدون توقيع (Receipt/Return to Stock/Damaged Return) تُحفظ مكتملة', () => {
    const S = fresh(); S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Inspection', ref: '' })]), null);
    ['Receipt', 'Return to Stock', 'Damaged Return', 'Return for Repair'].forEach(ty => { const x = S.tx({ type: ty, qty: 1, ref: '' }); S.call(S.tok.keep, 'saveTx', [x]); const s = sigOf(S, x.id); ok(s.w && s.e, ty); });
  });
  await T('12-stock', 'Return for Inspection لا يغيّر المتاح حتى قبل اكتمال التوقيعين (يدخل حاوية الفحص فقط)', () => {
    const S = fresh(); const { t } = savePending(S, 'Return for Inspection'); ok(S.avail('00001', 'ABESO') === 10 && S.bucket('00001', 'ABESO', 'insp') === 1);
    S.call(S.tok.admin, 'saveTx', [S.tx({ type: 'Return for Inspection', qty: 1, ref: '', recv: 'Ahmed Elec' })]);
  });

  // ---------- وإجمالي ----------
  await T('X1', 'سجل التدقيق: كل عملية كتابة تركت سطراً (إنشاء/توقيع/إلغاء/مستخدمين)', () => {
    const S = fresh(); const t = issue(S); S.call(S.tok.keep, 'signWarehouse', [t.id]); S.call(S.tok.admin, 'voidTx', t.id, 'اختبار التدقيق'); const fns = new Set(S.audit().map(r => r[1]));
    ['saveUser', 'saveTx', 'signWarehouse', 'voidTx', 'login'].forEach(f => ok(fns.has(f), 'مفيش تدقيق لـ ' + f));
  });
  await T('X2', 'اتساق الأرصدة: بعد خليط عمليات، المتاح = الافتتاحي + مجموع الآثار ولا يوجد سالب', () => {
    const S = fresh(); S.call(S.tok.keep, 'saveTx', [S.tx({ qty: 3 })]); S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Receipt', qty: 7, ref: '' })]); const { out, inn } = leg(S); S.call(S.tok.keep, 'saveTx', [out, inn]);
    S.call(S.tok.admin, 'voidTx', out.id, 'اختبار'); ok(S.avail('00001', 'ABESO') === 10 - 3 + 7 && S.avail('00001', 'AESO') === 5);
  });

  const w = Math.max(...results.map(r => r[1].length));
  results.forEach(r => console.log(`${r[2] === 'PASS' ? 'PASS' : 'FAIL'}  ${r[0].padEnd(4)} ${r[1]}${r[3] ? '\n        -> ' + r[3] : ''}`));
  const f = results.filter(r => r[2] === 'FAIL').length; console.log(`\n${results.length - f} passed, ${f} failed`); process.exit(f ? 1 : 0);
})();
