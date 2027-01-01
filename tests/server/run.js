// اختبارات الخادم على بيانات اصطناعية. التشغيل: node tests/server/run.js
'use strict';
const assert = require('assert'), fs = require('fs'), path = require('path');
const { makeEnv, load } = require('./fake-gas');
const CODE = path.join(__dirname, '../../apps-script/Code.gs');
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
const JPEG_FIXTURE = 'data:image/jpeg;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAoHBwgHBgoICAgLCgoLDhgQDg0NDh0VFhEYIx8lJCIfIiEmKzcvJik0KSEiMEExNDk7Pj4+JS5ESUM8SDc9Pjv/2wBDAQoLCw4NDhwQEBw7KCIoOzs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozs7Ozv/wAARCAABAAEDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD2aiiigD//2Q==';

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
  await T('1f', 'كل أنواع الحركات ترفض المخزن الفارغ بما فيها التالف والفحص والإصلاح', () => {
    const S = fresh(), before = S.rows().length;
    for (const type of ['Damaged Return', 'Return for Inspection', 'Return for Repair', 'Damaged Disposal'])
      S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type, wh: '' })]), /المخزن غير صحيح/);
    ok(S.rows().length === before, 'تم تسجيل حركة من غير مخزن');
  });
  await T('1e', 'رفض أي نوع حركة غير معتمد أو اسم التحويل المختصر من طلب API مباشر', () => {
    const S = fresh(), before = S.rows().length;
    S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Custom Movement' })]), /نوع الحركة غير مسموح/);
    S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Transfer' })]), /نوع الحركة غير مسموح/);
    ok(S.rows().length === before, 'تم حفظ حركة بنوع غير معتمد');
  });
  // ---------- 2: التحويل ذري ----------
  const leg = (S, o) => ({ out: S.tx(Object.assign({ type: 'Transfer Out', wh: 'ABESO', xref: 'TR-1', ref: 'T100', qty: 4 }, o)), inn: S.tx(Object.assign({ type: 'Transfer In', wh: 'AESO', xref: 'TR-1', ref: 'T100', qty: 4 }, o)) });
  await T('2a', 'تحويل ناجح: صادر ووارد معاً والرصيد يتحرك', () => {
    const S = fresh(); const { out, inn } = leg(S); S.call(S.tok.keep, 'saveTx', [out, inn]);
    ok(S.avail('00001', 'ABESO') === 6 && S.avail('00001', 'AESO') === 9 && S.rows().length === 2);
  });
  await T('2b', 'فشل أثناء كتابة الساق الثانية ⇒ لا ساق أولى (تراجع كامل)', () => {
    const S = fresh(); const { out, inn } = leg(S); S.env.writes = 0; S.env.failAfter = 6;
    const e = S.fails(() => S.call(S.tok.keep, 'saveTx', [out, inn]), /لم يتم تسجيل أي حركة/);
    ok(S.rows().length === 0, 'متبقي صفوف: ' + S.rows().length); ok(S.avail('00001', 'ABESO') === 10 && S.avail('00001', 'AESO') === 5);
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
    ok(r[6] === 'Yes - نعم' && r[7] === 'No - لا', 'esig اتغير'); ok(/keep1/.test(r[19]) && /^2026-12-29|^2026-12-28/.test(r[20]) && r[21] === 'session', JSON.stringify(r.slice(19, 22)));
    S.fails(() => S.call(S.tok.keep, 'signWarehouse', [t.id]), /قبل كده/);
  });
  await T('3c', 'أمين المخزن/المدير لا يستطيع توقيع الكهرباء مباشرة (role)', () => {
    const S = fresh(); const t = issue(S);
    S.fails(() => S.call(S.tok.keep, 'signElectrical', [t.id]), /FORBIDDEN/); S.fails(() => S.call(S.tok.admin, 'signElectrical', [t.id]), /FORBIDDEN/);
    ok(byId(S, t.id)[7] === 'No - لا');
  });
  await T('3d', 'مستلم الكهرباء يوقّع بنفسه من جهازه (self-login) وباسمه فقط', () => {
    const S = fresh(); const t = issue(S); const t2 = issue(S, { recv: 'Omar Elec' });
    S.call(S.tok.elec, 'signElectrical', [t.id]); const r = byId(S, t.id); ok(r[7] === 'Yes - نعم' && /elec1/.test(r[22]) && r[24] === 'self-login' && r[23].length >= 16);
    S.fails(() => S.call(S.tok.elec, 'signElectrical', [t2.id]), /مش باسم/); ok(byId(S, t2.id)[7] === 'No - لا');
    S.fails(() => S.call(S.tok.elec, 'signWarehouse', [t.id]), /FORBIDDEN/);
  });
  await T('3e', 'اعتماد على جهاز الأمين: رقم المستلم السري مطلوب ويُسجّل الجهاز', () => {
    const S = fresh(); const t = issue(S);
    S.fails(() => S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec1', '000000'), /غلط/); ok(byId(S, t.id)[7] === 'No - لا');
    S.fails(() => S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'keep1', '111111'), /مش مستلم كهرباء/);
    S.fails(() => S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec2', '444444'), /مش باسم/);
    S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec1', '333333'); const r = byId(S, t.id);
    ok(r[7] === 'Yes - نعم' && /elec1/.test(r[22]) && r[24] === 'pin-on-device:keep1', JSON.stringify(r.slice(22, 25)));
    S.fails(() => S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec1', '333333'), /قبل كده/);
  });
  await T('3f', 'لا توجد دالة توقيع تلقائي للطرفين (signTx القديمة غير موجودة)', () => {
    const S = fresh(); ok(typeof S.c.signTx === 'undefined'); S.fails(() => S.call(S.tok.admin, 'signTx', ['x']), /غير مسموح/);
  });
  await T('3g', 'محاولات رقم مستلم الكهرباء الخاطئة تقفل حسابه بعد 5 برسالة موحدة', () => {
    const S = fresh(); const t = issue(S); let wrong = '';
    for (let i = 0; i < 5; i++) try { S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec1', '000000'); } catch (e) { wrong = e.message; }
    const locked = S.fails(() => S.call(S.tok.keep, 'signElectricalByPin', [t.id], 'elec1', '333333'));
    ok(locked.message === wrong, 'رسالة القفل مختلفة عن رسالة PIN الخطأ');
  });
  await T('3h', 'كل بيانات الحركة مقفولة بعد التوقيع بما فيها الملاحظات', () => {
    const S = fresh(); const t = issue(S); S.call(S.tok.keep, 'signWarehouse', [t.id]);
    S.fails(() => S.call(S.tok.keep, 'updateTx', [t.id], { recv: 'Someone Else' }), /موقّعة/);
    S.fails(() => S.call(S.tok.keep, 'updateTx', [t.id], { serial: 'NEW-SERIAL' }), /موقّعة/);
    S.fails(() => S.call(S.tok.keep, 'updateTx', [t.id], { loc: 'NEW-LOCATION' }), /موقّعة/);
    S.fails(() => S.call(S.tok.keep, 'updateTx', [t.id], { notes: 'changed after signature' }), /موقّعة/);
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
    const rev = rs.find(r => /^VOID_OF/.test(r[25])); ok(rev[1] === 'Return to Stock' && rev[13] === 'VOID:' + t.id && /تسجيل بالخطأ/.test(rev[14]));
    ok(byId(S, t.id)[25] === 'VOIDED_BY:' + rev[16]);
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
    assert.deepStrictEqual(pub, ['api', 'bootstrap', 'doGet', 'doPost', 'login', 'migrateLegacyUsers', 'onOpen', 'resetAdminPin', 'setupAdmin'], pub.join());
  });
  await T('9d', 'دوال المحرر (setupAdmin/reset/migrate) مرفوضة لو نُفِّذت من زائر الويب', () => {
    const S = fresh(); S.env.emails.active = ''; ['setupAdmin', 'resetAdminPin', 'migrateLegacyUsers'].forEach(f => S.fails(() => S.c[f](), /للمحرر/)); S.env.emails.active = 'visitor@x.test'; S.fails(() => S.c.migrateLegacyUsers(), /للمحرر/); S.fails(() => S.c.api(S.tok.admin, 'benchmarkPinHash_', []), /أمر غير مسموح/);
  });
  await T('9e', 'getData لا يرجّع أي هاش/ملح، ولا مستخدمين، ويحمل هوية المستخدم', () => {
    const S = fresh(); const g = S.call(S.tok.view, 'getData'); const j = JSON.stringify(g); ok(!/"salt"|"h":|scheme|BB_U_/.test(j) && g.brand.users === '' && g.me.uid === 'view1' && g.me.role === 'viewer');
  });
  await T('9f', 'تعطيل/تغيير دور مستخدم يسري فوراً على token القائم', () => {
    const S = fresh(); S.call(S.tok.admin, 'setUserActive', 'keep2', false); S.fails(() => S.c.api(S.tok.keep2, 'getData', []), /AUTH/);
    S.call(S.tok.admin, 'saveUser', { uid: 'keep1', name: 'Keeper One', role: 'viewer' }); S.fails(() => S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Receipt', ref: '' })]), /AUTH/);
  });
  await T('9g', 'قفل المحاولات: 5 أخطاء ⇒ قفل 10 دقائق برسالة موحدة ثم يفتح، ومستخدم آخر لا يتأثر', () => {
    const S = fresh(); let wrong = '';
    for (let i = 0; i < 5; i++) wrong = S.fails(() => S.c.login('keep1', '000000'), /غلط/).message;
    const locked = S.fails(() => S.c.login('keep1', '111111'));
    ok(locked.message === wrong, 'رسالة القفل مختلفة عن رسالة PIN الخطأ');
    ok(S.c.login('keep2', '222222').token);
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
    const S = fresh(), salt = 'abc123', pin = '4821'; let h = S.c.legacySha_(salt + ':' + pin); for (let k = 0; k < 3000; k++) h = S.c.legacySha_(h + salt + pin);
    ['x', 'héllo', 'مرحبا ✓ 😀', 'a'.repeat(100)].forEach(s => ok(/^[a-f0-9]{64}$/.test(S.c.legacySha_(s)), 'legacy SHA-256 output'));
    const legacy = [{ id: 'u1', name: 'Old Keeper', role: 'keeper', salt, h }];
    const done = S.c.migrateCore_(legacy); ok(done.length === 1);
    const tk = S.c.login('oldkeeper', '٤٨٢١').token; ok(tk); ok(JSON.parse(S.env.props['BB_U_oldkeeper']).scheme === 'pbkdf2-sha256'); ok(S.c.login('oldkeeper', '4821').token);
    const before = S.c.allUsers_().length; S.c.migrateCore_(legacy); ok(S.c.allUsers_().length === before, 'الترحيل كرر حساباً موجوداً');
  });
  await T('9k0', 'واجهة API ترفض args غير المصفوفة والطلبات الأكبر من الحد', () => {
    const S = fresh();
    S.fails(() => S.c.api(S.tok.keep, 'getData', 'bad'), /بيانات الطلب غير صالحة/);
    const post = o => JSON.parse(S.c.doPost({ postData: { contents: o } }).text);
    ok(!post('x'.repeat(1000001)).ok, 'تم قبول جسم طلب أكبر من الحد');
  });
  await T('9k', 'doPost: login/api بدون مفتاح مشترك، والرفض يرجع ok:false', () => {
    const S = fresh(); const post = o => JSON.parse(S.c.doPost({ postData: { contents: JSON.stringify(o) } }).text);
    const l = post({ fn: 'login', args: ['keep1', '111111'] }); ok(l.ok && l.data.token); ok(post({ fn: 'getData', token: l.data.token, args: [] }).ok);
    ok(!post({ fn: 'getData', args: [] }).ok); ok(!post({ fn: 'saveTx', token: 'x', args: [[]] }).ok); ok(!post({ fn: 'login', args: ['keep1', 'bad'] }).ok); ok(post({ fn: 'bootstrap' }).ok);
  });
  await T('9l', 'البيانات والعهدة والصور ودفتر الأحداث مقيدة حسب دور المستخدم والمستلم', () => {
    const S = fresh();
    const a = issueTool(S, { who: 'Ahmed Elec' }), o = issueTool(S, { who: 'Omar Elec' });
    S.call(S.tok.keep, 'saveCust', { id: 'cAhmed', no: 'A-1', date: '2026-12-20', who: 'Ahmed Elec', hand: 'Keeper One', lines: [{ name: 'Meter A', qty: 1, photo: 'photoA' }] });
    S.call(S.tok.keep, 'saveCust', { id: 'cOmar', no: 'O-1', date: '2026-12-20', who: 'Omar Elec', hand: 'Keeper One', lines: [{ name: 'Meter O', qty: 1, photo: 'photoO' }] });
    S.call(S.tok.keep, 'savePhoto', 'photoA', JPEG_FIXTURE);
    S.call(S.tok.keep, 'savePhoto', 'photoO', JPEG_FIXTURE);
    const ta = issue(S, { ref: 'A-ISSUE', recv: 'Ahmed Elec' }), to = issue(S, { ref: 'O-ISSUE', recv: 'Omar Elec' });
    const own = S.call(S.tok.elec, 'getData');
    ok(own.tools.length === 1 && own.tools[0].id === a && own.tools[0].who === 'Ahmed Elec');
    ok(own.cust.length === 1 && own.cust[0].id === 'cAhmed');
    ok(own.tx.some(x => x.id === ta.id) && !own.tx.some(x => x.id === to.id));
    ok(own.past.length === 0 && own.hist.length === 0);
    const photos = S.call(S.tok.elec, 'getPhotos', ['photoA', 'photoO']);
    ok(!!photos.photoA && !photos.photoO);
    const ledger = S.call(S.tok.elec, 'getCustodyLedger', '');
    ok(ledger.length > 0 && ledger.every(x => x.to === 'Ahmed Elec' || x.from === 'Ahmed Elec'));
    const view = S.call(S.tok.view, 'getData'); ok(view.tools.length === 2 && view.cust.length === 0);
    S.fails(() => S.call(S.tok.view, 'getPhotos', ['photoA']), /FORBIDDEN/);
  });
  await T('9m', 'PBKDF2-HMAC-SHA256 مطابق لمتجهات RFC ويُستخدم لكل الحسابات الجديدة', () => {
    const S = fresh();
    ok(S.c.pbkdf2Sha256_('password', '73616c74', 1) === '120fb6cffcf8b32c43e7225256c4f837a86548c92ccc35480805987cb70be17b');
    ok(S.c.pbkdf2Sha256_('password', '73616c74', 2) === 'ae4d0c95af6b46d32d0adff928f06dd02a303f8ef3c251dfd6e2d85a95474c43');
    const c = S.c.newCred_('123456'); ok(c.scheme === 'pbkdf2-sha256' && c.iter === 1500);
    const source = fs.readFileSync(CODE, 'utf8'); ok(source.includes('PIN_ITER_') && source.includes('600000'), 'إعداد الإنتاج لازم يكون 600000 دورة');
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
  // ---------- وإجمالي ----------
  await T('X1', 'سجل التدقيق: كل عملية كتابة تركت سطراً (إنشاء/توقيع/إلغاء/مستخدمين)', () => {
    const S = fresh(); const t = issue(S); S.call(S.tok.keep, 'signWarehouse', [t.id]); S.call(S.tok.admin, 'voidTx', t.id, 'اختبار التدقيق'); const fns = new Set(S.audit().map(r => r[1]));
    ['saveUser', 'saveTx', 'signWarehouse', 'voidTx', 'login'].forEach(f => ok(fns.has(f), 'مفيش تدقيق لـ ' + f));
  });
  await T('X2', 'اتساق الأرصدة: بعد خليط عمليات، المتاح = الافتتاحي + مجموع الآثار ولا يوجد سالب', () => {
    const S = fresh(); S.call(S.tok.keep, 'saveTx', [S.tx({ qty: 3 })]); S.call(S.tok.keep, 'saveTx', [S.tx({ type: 'Receipt', qty: 7, ref: '' })]); const { out, inn } = leg(S); S.call(S.tok.keep, 'saveTx', [out, inn]);
    S.call(S.tok.admin, 'voidTx', out.id, 'اختبار'); ok(S.avail('00001', 'ABESO') === 10 - 3 + 7 && S.avail('00001', 'AESO') === 5);
  });

  // ---------- 11: إصلاحات المراجعة النهائية ----------
  await T('11d', 'إعادة تعيين الرقم السري تبطل الجلسة القديمة فوراً', () => {
    const S = fresh(); S.call(S.tok.admin, 'resetUserPin', 'keep1', '777777');
    S.fails(() => S.c.api(S.tok.keep, 'getData', []), /AUTH/);
    ok(S.c.login('keep1', '777777').token);
  });
  await T('11a', 'بيانات منشئ الحركة ووقتها تحفظ في أعمدتها الصحيحة قبل التوقيع', () => {
    const S = fresh(); const t = issue(S); const r = byId(S, t.id);
    ok(r[17] === 'Keeper One (keep1)', 'Entered_By لم يُسجل في R');
    ok(!!r[18], 'Entered_At لم يُسجل في S');
    ok(!r[19] && !r[20], 'بيانات التوقيع اتكتبت قبل الاعتماد');
    S.call(S.tok.keep, 'signWarehouse', [t.id]); const signed = byId(S, t.id);
    ok(/keep1/.test(signed[19]) && !!signed[20] && signed[21] === 'session');
  });
  await T('11b', 'إعادة استخدام Ref بعد إلغاء الحركة الأصلية مسموح', () => {
    const S = fresh(); const t = issue(S, { ref: 'REUSE-REF-1' });
    S.call(S.tok.admin, 'voidTx', t.id, 'إلغاء الحركة الأصلية');
    const next = S.tx({ ref: 'REUSE-REF-1', qty: 1 }); S.call(S.tok.keep, 'saveTx', [next]);
    ok(!!byId(S, next.id) && S.avail('00001', 'ABESO') === 9);
  });
  await T('11c', 'تسوية فرق العهدة ترفض التاريخ غير الصحيح ولا تسجل تسوية جزئية', () => {
    const S = fresh();
    S.call(S.tok.keep, 'saveTool', { name: 'Test Meter', who: 'Ahmed Elec', wh: 'ABESO', date: '2026-12-20', ref: 'C-900' });
    const count = S.call(S.tok.keep, 'custodyCount', { countId: 'count-bad-date', date: '2026-12-21', wh: 'ABESO', entries: [{ id: 'tool5', state: 'missing', note: 'missing' }] });
    const ev = count.variances[0];
    S.fails(() => S.call(S.tok.admin, 'settleVariance', { ev, action: 'lost', reason: 'ثبت الفقد', date: '2026-02-31' }), /تاريخ التسوية/);
    ok(S.env.sheets.Tools_Custody.cell(5, 8) === 'Active');
    ok(!S.c.ledgerRows_().some(e => e.type === 'settle' && e.link === ev));
  });
  await T('11e', 'PBKDF2 لا يعمل أثناء الاحتفاظ بقفل المستند في أي مسار لإدارة PIN', () => {
    const S = fresh(); let calls = 0;
    const wrap = (c, env) => {
      const original = c.pbkdf2Sha256_;
      c.pbkdf2Sha256_ = function () {
        ok(!env.lockHeld, 'PBKDF2 اشتغل والقفل ممسوك');
        calls++;
        return original.apply(this, arguments);
      };
    };
    wrap(S.c, S.env);
    S.c.login('keep1', '111111');
    S.call(S.tok.admin, 'saveUser', { uid: 'newkeeper', name: 'New Keeper', role: 'keeper', pin: '666666' });
    S.call(S.tok.admin, 'resetUserPin', 'newkeeper', '777777');
    S.call(S.tok.keep, 'changeOwnPin', '111111', '888888');
    S.c.resetAdminCore_('admin1', '999999');
    const env = require('./fake-gas').makeEnv(), c = load(env, CODE);
    wrap(c, env); c.createFirstAdmin_('Boss', 'boss1', '123456');
    ok(calls >= 6, 'لم تمر كل مسارات توليد/تحقق PIN من الاختبار');
  });
  await T('11i', 'رفع الصور يرفض MIME غير مسموح وترويسة JPEG مزيفة والحجم الزائد', () => {
    const S = fresh();
    S.call(S.tok.keep, 'savePhoto', 'good-photo', JPEG_FIXTURE);
    S.fails(() => S.call(S.tok.keep, 'savePhoto', 'svg-photo', 'data:image/svg+xml;base64,PHN2Zy8+'), /صورة غير صالحة/);
    S.fails(() => S.call(S.tok.keep, 'savePhoto', 'fake-photo', 'data:image/jpeg;base64,/9j/AAAA'), /صورة غير صالحة/);
    S.fails(() => S.call(S.tok.keep, 'savePhoto', 'large-photo', JPEG_FIXTURE + 'A'.repeat(49000)), /صورة غير صالحة/);
    const got = S.call(S.tok.keep, 'getPhotos', ['good-photo', 'fake-photo']);
    ok(got['good-photo'] === JPEG_FIXTURE && !got['fake-photo']);
  });
  await T('11j', 'أسماء المستخدمين الطويلة أو غير الصالحة تُرفض برسالة موحدة دون أخطاء Cache', () => {
    const S = fresh();
    S.fails(() => S.c.login('x'.repeat(10000), '123456'), /اسم المستخدم أو الرقم السري غلط/);
    S.fails(() => S.c.login('@@@', '123456'), /اسم المستخدم أو الرقم السري غلط/);
  });
  await T('11h', 'تسجيل حدث قفل مؤقت بعد خمس محاولات دون تسجيل الرقم السري', () => {
    const S = fresh();
    for (let i = 0; i < 5; i++) S.fails(() => S.c.login('keep1', '000000'), /اسم المستخدم أو الرقم السري غلط/);
    const ev = S.audit().filter(r => r[1] === 'authFailure' && r[2] === 'keep1');
    ok(ev.length === 1 && ev[0][3] === 'temporary-lockout', 'حدث القفل لم يسجل مرة واحدة');
    ok(!JSON.stringify(ev).includes('000000'), 'تم تسجيل الرقم السري في سجل التدقيق');
  });
  await T('11g', 'PIN غير صالح الطول لا يدخل PBKDF2 ولا يكشف سبب رفض الدخول', () => {
    const S = fresh(); let calls = 0, original = S.c.pbkdf2Sha256_;
    S.c.pbkdf2Sha256_ = function () { calls++; return original.apply(this, arguments); };
    const err = S.fails(() => S.c.login('keep1', '1'.repeat(100000)), /اسم المستخدم أو الرقم السري غلط/);
    ok(calls === 0, 'تم تمرير PIN طويل إلى PBKDF2');
    S.fails(() => S.c.login('keep1', '123'), /اسم المستخدم أو الرقم السري غلط/);
    ok(calls === 0, 'تم تمرير PIN قصير إلى PBKDF2');
  });
  await T('11f', 'تغيير PIN الشخصي يطبق قفل المحاولات الخاطئة بنفس سياسة الدخول', () => {
    const S = fresh();
    for (let i = 0; i < 5; i++) S.fails(() => S.call(S.tok.keep, 'changeOwnPin', '000000', '999999'), /اسم المستخدم أو الرقم السري غلط/);
    S.fails(() => S.call(S.tok.keep, 'changeOwnPin', '111111', '999999'), /اسم المستخدم أو الرقم السري غلط/);
    S.env.now += 601e3;
    S.call(S.tok.keep, 'changeOwnPin', '111111', '999999');
    ok(S.c.login('keep1', '999999').token);
  });

  const w = Math.max(...results.map(r => r[1].length));
  results.forEach(r => console.log(`${r[2] === 'PASS' ? 'PASS' : 'FAIL'}  ${r[0].padEnd(4)} ${r[1]}${r[3] ? '\n        -> ' + r[3] : ''}`));
  const f = results.filter(r => r[2] === 'FAIL').length; console.log(`\n${results.length - f} passed, ${f} failed`); process.exit(f ? 1 : 0);
})();
