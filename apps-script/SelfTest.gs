// Warehouse Pro – اختبار ذاتي للخادم (SelfTest.gs)
// ⚠️ للنسخة التجريبية فقط: بيرفض يشتغل إلا لو اسم ملف الـ Google Spreadsheet بيبدأ بـ TEST (بالحروف الكبيرة).
// بيعمل حركات وعهدة اصطناعية (ملاحظاتها SELFTEST) ومستخدمين تجريبيين أسماؤهم selftest_* ويحذفهم في الآخر.
// لا يستدعي إنشاء المدير الأول، ولا يمس أي مستخدم حقيقي ولا BB_ADMIN_SETUP.
// التشغيل: من محرر Apps Script اختاري runSelfTest ثم Run. التقرير في تاب SELFTEST_REPORT وفي Executions/Logs.
// الملف ده مكمّل للملف الواحد Code_single.gs (أو Code.gs) في نفس المشروع. متعدّش تنشريه على الشيت الأصلي.

var ST_PIN_ = { admin: '900001', keeper: '900002', keeper2: '900003', electrical: '900004', viewer: '900005' };
var ST_RECV_ = 'SELFTEST RECV';

function runSelfTest() {
  var name = SpreadsheetApp.getActiveSpreadsheet().getName();
  if (String(name).indexOf('TEST') !== 0) {
    throw new Error('مرفوض: اسم الملف لازم يبدأ بـ TEST. الاسم الحالي: "' + name + '". الاختبار ده مش للشيت الأصلي.');
  }
  editorOnly_();
  var R = stRun_();
  var out = stReport_(R);
  try { Logger.log(out.text); } catch (e) {}
  try { SpreadsheetApp.getUi().alert(out.summary); } catch (e) {}
  return out.summary;
}

function stRun_() {
  var results = [], stamp = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyMMddHHmmss'), seq = 0;
  var today = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd');
  var tok = {}, uids = {};
  function nid() { seq++; return ('st' + stamp + '-' + seq).slice(0, 40); }
  function ref() { return 'ST-' + stamp + '-' + (++seq); }
  function test(id, title, fn) {
    var t0 = Date.now();
    try { fn(); results.push({ id: id, title: title, status: 'PASS', note: '', ms: Date.now() - t0 }); }
    catch (e) { results.push({ id: id, title: title, status: 'FAIL', note: String(e && e.message || e).slice(0, 300), ms: Date.now() - t0 }); }
  }
  function ok(c, m) { if (!c) throw new Error(m || 'assertion failed'); }
  function fails(fn, re) {
    var err = null; try { fn(); } catch (e) { err = e; }
    if (!err) throw new Error('كان لازم يرفض');
    if (re && !re.test(String(err.message))) throw new Error('رسالة غير متوقعة: ' + err.message);
    return err;
  }
  function call(t, fn, args) { return api(t, fn, args || []); }
  function avail(item, wh) { SpreadsheetApp.flush(); var m = itemsMap_()[id_(item)]; return wh === 'ABESO' ? m.A : m.B; }
  function bucketOf(item, wh, k) { SpreadsheetApp.flush(); var b = bucketsMap_()[id_(item) + '|' + wh]; return b ? b[k] : 0; }
  function rowOf(id) {
    var s = sh_(APP), ids = s.getRange(APP_FIRST, ID_COL, ROWS, 1).getValues();
    for (var i = 0; i < ids.length; i++) if (str_(ids[i][0]) === id) return s.getRange(APP_FIRST + i, 1, 1, LAST_COL).getValues()[0];
    return null;
  }
  function countRows() { var s = sh_(APP); return s.getRange(APP_FIRST, ID_COL, ROWS, 1).getValues().filter(function (r) { return str_(r[0]) !== ''; }).length; }
  function mkUser(key, role, recvName) {
    var uid = 'selftest_' + key, salt = randHex_(32), iter = 1000;
    putUser_({ uid: uid, name: 'SelfTest ' + key, role: role, recvName: recvName || '', active: true, authVersion: 1, scheme: 'pbkdf2-sha256', salt: salt, iter: iter, h: pbkdf2Sha256_(ST_PIN_[key], salt, iter), created: now_(), createdBy: 'selftest' });
    uids[key] = uid; tok[key] = login(uid, ST_PIN_[key]).token;
  }
  function cleanupUsers() {
    var p = props_(), list = uidList_().filter(function (u) { return u.indexOf('selftest_') !== 0; });
    uidList_().forEach(function (u) { if (u.indexOf('selftest_') === 0) p.deleteProperty('BB_U_' + u); });
    p.setProperty('BB_UIDS', JSON.stringify(list));
  }
  function tx(o) {
    var t = { id: nid(), date: today, type: 'Issue', item: ITEM, wh: 'ABESO', qty: 1, ref: ref(), recv: ST_RECV_, hand: 'SelfTest Keeper', serial: '', notes: 'SELFTEST' };
    for (var k in o) t[k] = o[k]; return t;
  }

  // ---------- تجهيز ----------
  var ITEM = '';
  try {
    cleanupUsers();
    var it = sh_('Items').getRange(6, 1, 1, 1).getValues()[0][0]; ITEM = id_(it);
    if (!ITEM) throw new Error('مفيش أصناف في تاب Items');
    mkUser('admin', 'admin'); mkUser('keeper', 'keeper'); mkUser('keeper2', 'keeper'); mkUser('electrical', 'electrical', ST_RECV_); mkUser('viewer', 'viewer');
  } catch (e) {
    cleanupUsers();
    results.push({ id: 'setup', title: 'تجهيز مستخدمين وصنف الاختبار', status: 'FAIL', note: String(e && e.message || e), ms: 0 });
    return results;
  }

  try {
    test('01', 'المدخل العام: لا token / token مزيف ⇒ AUTH', function () {
      fails(function () { api('', 'getData', []); }, /AUTH/); fails(function () { api('f'.repeat(48), 'getData', []); }, /AUTH/);
    });
    test('02', 'صلاحيات مباشرة: مشاهد لا يسجل، أمين لا يلغي، أمين لا يدير مستخدمين', function () {
      fails(function () { call(tok.viewer, 'saveTx', [[tx({ type: 'Receipt', ref: '' })]]); }, /FORBIDDEN/);
      fails(function () { call(tok.keeper, 'voidTx', ['x', 'سبب تجربة']); }, /FORBIDDEN/);
      fails(function () { call(tok.keeper, 'saveUser', [{}]); }, /FORBIDDEN/);
      fails(function () { call(tok.electrical, 'saveTx', [[tx({ type: 'Receipt', ref: '' })]]); }, /FORBIDDEN/);
    });
    test('03', 'لا توجد دالة حذف حركات، ولا signTx تلقائي', function () {
      ok(typeof deleteTx === 'undefined' && typeof signTx === 'undefined', 'فيه دالة قديمة');
      fails(function () { call(tok.admin, 'deleteTx', ['x']); }, /غير مسموح|FORBIDDEN/);
    });
    var b0A, b0B;
    test('04', 'استلام بضاعة +20 في كل مخزن يزوّد الرصيد 20', function () {
      b0A = avail(ITEM, 'ABESO'); b0B = avail(ITEM, 'AESO');
      call(tok.keeper, 'saveTx', [[tx({ type: 'Receipt', ref: '', wh: 'ABESO', qty: 20 }), tx({ type: 'Receipt', ref: '', wh: 'AESO', qty: 20 })]]);
      ok(avail(ITEM, 'ABESO') === b0A + 20 && avail(ITEM, 'AESO') === b0B + 20, 'الرصيد مش زي المتوقع');
    });
    test('05', 'دفعة صرف تتجاوز الرصيد مجمّعة ⇒ ترفض ولا يُكتب أي صف', function () {
      var a = avail(ITEM, 'ABESO'), half = Math.floor(a / 2) + 1, rows = countRows();
      fails(function () { call(tok.keeper, 'saveTx', [[tx({ qty: half }), tx({ qty: half })]]); }, /الرصيد المتاح/);
      ok(countRows() === rows && avail(ITEM, 'ABESO') === a, 'اتكتب صف');
    });
    test('06', 'صرف أكبر من الرصيد بواحد يرفض، والرصيد لا يصبح سالب', function () {
      var a = avail(ITEM, 'ABESO'); fails(function () { call(tok.keeper, 'saveTx', [[tx({ qty: a + 1 })]]); }, /الرصيد المتاح/); ok(avail(ITEM, 'ABESO') === a);
    });
    test('07', 'الخادم يفرض المرجع/المستلم/المسلّم/النوع/المخزن/التاريخ/الكمية', function () {
      var rows = countRows();
      [{ ref: '' }, { recv: '' }, { hand: '' }, { type: 'Inspection' }, { type: 'X;Y' }, { wh: 'MARS' }, { date: '2026-02-31' }, { qty: -1 }, { qty: 0 }, { item: 'NOPE999' }].forEach(function (b, i) {
        fails(function () { call(tok.keeper, 'saveTx', [[tx(b)]]); }, null);
      });
      ok(countRows() === rows, 'اتكتب صف من حالة مرفوضة');
    });
    var issueId;
    test('08', 'الصرف يُحفظ معلّقًا: التوقيعان "No" حتى لو الواجهة أرسلت "Yes"', function () {
      var t = tx({ qty: 1, wsig: 'Yes - نعم', esig: 'Yes - نعم' }); issueId = t.id; call(tok.keeper, 'saveTx', [[t]]);
      var r = rowOf(t.id); ok(r && /^No/.test(str_(r[6])) && /^No/.test(str_(r[7])), 'اتوقّع تلقائيًا');
    });
    test('09', 'توقيع المخزن منفصل: يسجّل الاسم والوقت ولا يوقّع الكهرباء، وأمين المخزن لا يوقّع الكهرباء', function () {
      call(tok.keeper, 'signWarehouse', [[issueId]]); var r = rowOf(issueId);
      ok(/^Yes/.test(str_(r[6])) && /^No/.test(str_(r[7])), 'التوقيعين اتلخبطوا');
      ok(str_(r[C_WBY - 1]).indexOf('selftest_keeper') >= 0 && str_(r[C_WAT - 1]) !== '' && str_(r[C_WMT - 1]) !== '', 'هوية/وقت توقيع المخزن ناقصة');
      fails(function () { call(tok.keeper, 'signElectrical', [[issueId]]); }, /FORBIDDEN/); fails(function () { call(tok.admin, 'signElectrical', [[issueId]]); }, /FORBIDDEN/);
    });
    test('10', 'مستلم الكهرباء يوقّع من جهازه (self-login) وباسمه المسجّل فقط', function () {
      call(tok.electrical, 'signElectrical', [[issueId]]); var r = rowOf(issueId);
      ok(/^Yes/.test(str_(r[7])) && str_(r[C_EBY - 1]).indexOf('selftest_electrical') >= 0 && str_(r[C_EMT - 1]) === 'self-login', 'توقيع الكهرباء ناقص');
      var other = tx({ recv: 'SOMEONE ELSE' }); call(tok.keeper, 'saveTx', [[other]]); fails(function () { call(tok.electrical, 'signElectrical', [[other.id]]); }, /مش باسم/);
    });
    test('11', 'توقيع الكهرباء برقم المستلم السري على جهاز الأمين: رقم غلط يرفض، الصح ينجح وتُسجّل الطريقة', function () {
      var t = tx({}); call(tok.keeper, 'saveTx', [[t]]);
      fails(function () { call(tok.keeper, 'signElectricalByPin', [[t.id], uids.electrical, '000000']); }, /غلط/);
      fails(function () { call(tok.keeper, 'signElectricalByPin', [[t.id], uids.keeper2, ST_PIN_.keeper2]); }, /مش مستلم كهرباء/);
      call(tok.keeper, 'signElectricalByPin', [[t.id], uids.electrical, ST_PIN_.electrical]); var r = rowOf(t.id);
      ok(/^Yes/.test(str_(r[7])) && str_(r[C_EMT - 1]).indexOf('pin-on-device:selftest_keeper') === 0, 'الطريقة مش متسجلة');
    });
    test('12', 'تعديل الملاحظات/السيريال/الموقع/المرجع بعد التوقيع ممنوع', function () {
      ['notes', 'serial', 'loc', 'ref'].forEach(function (f) { var p = {}; p[f] = 'zz9'; fails(function () { call(tok.keeper, 'updateTx', [[issueId], p]); }, /موقّعة/); });
    });
    var trRef = ref(), xr = 'TR-ST-' + stamp;
    test('13', 'التحويل: ساق واحدة ترفض، والزوج يتحرك ذريًا بين المخزنين', function () {
      var out = tx({ type: 'Transfer Out', wh: 'ABESO', qty: 3, ref: trRef, xref: xr }), inn = tx({ type: 'Transfer In', wh: 'AESO', qty: 3, ref: trRef, xref: xr });
      var a = avail(ITEM, 'ABESO'), b = avail(ITEM, 'AESO'), rows = countRows();
      fails(function () { call(tok.keeper, 'saveTx', [[out]]); }, /صادر ووارد/); ok(countRows() === rows, 'اتكتبت ساق');
      call(tok.keeper, 'saveTx', [[out, inn]]); ok(avail(ITEM, 'ABESO') === a - 3 && avail(ITEM, 'AESO') === b + 3, 'الأرصدة غلط');
      ok(/^No/.test(str_(rowOf(out.id)[6])), 'التحويل الصادر لازم يكون معلّق التوقيع');
      window_ = { out: out.id, inn: inn.id };
    });
    var window_;
    test('14', 'الإلغاء: بسبب إلزامي، للمدير فقط، بحركة عكسية مرتبطة، والرصيد يرجع، والإلغاء المزدوج ممنوع', function () {
      var t = tx({ qty: 2 }); call(tok.keeper, 'saveTx', [[t]]); var a = avail(ITEM, 'ABESO');
      fails(function () { call(tok.admin, 'voidTx', [t.id, '']); }, /مطلوب/);
      call(tok.admin, 'voidTx', [t.id, 'تجربة SELFTEST']); ok(avail(ITEM, 'ABESO') === a + 2, 'الرصيد مارجعش');
      ok(/^VOIDED_BY:/.test(str_(rowOf(t.id)[C_VOID - 1])), 'مفيش ربط بالحركة العكسية');
      fails(function () { call(tok.admin, 'voidTx', [t.id, 'تاني تجربة']); }, /ملغاة/);
    });
    test('15', 'إلغاء التحويل يعكس الساقين معًا', function () {
      var a = avail(ITEM, 'ABESO'), b = avail(ITEM, 'AESO'); call(tok.admin, 'voidTx', [window_.out, 'إلغاء تحويل SELFTEST']);
      ok(avail(ITEM, 'ABESO') === a + 3 && avail(ITEM, 'AESO') === b - 3, 'ساق واحدة اتعكست');
    });
    test('16', 'التالف/الفحص لا يغيّر المتاح، والإفراج من الفحص لا يزيد عن رصيد الفحص', function () {
      var a = avail(ITEM, 'ABESO'), ins0 = bucketOf(ITEM, 'ABESO', 'insp');
      call(tok.keeper, 'saveTx', [[tx({ type: 'Damaged Return', qty: 1, ref: '' })]]); ok(avail(ITEM, 'ABESO') === a, 'التالف غيّر المتاح');
      var ri = tx({ type: 'Return for Inspection', qty: 1, ref: '' }); call(tok.keeper, 'saveTx', [[ri]]);
      ok(avail(ITEM, 'ABESO') === a && bucketOf(ITEM, 'ABESO', 'insp') === ins0 + 1, 'الفحص غلط');
      ok(/^No/.test(str_(rowOf(ri.id)[6])) && /^No/.test(str_(rowOf(ri.id)[7])), 'إرجاع للفحص لازم يكون معلّق التوقيعين');
      fails(function () { call(tok.keeper, 'saveTx', [[tx({ type: 'Release from Inspection', qty: bucketOf(ITEM, 'ABESO', 'insp') + 1, ref: '' })]]); }, /تحت الفحص/);
      var rel = tx({ type: 'Release from Inspection', qty: 1, ref: '' }); call(tok.keeper, 'saveTx', [[rel]]);
      ok(/^Yes/.test(str_(rowOf(rel.id)[6])) && /^Yes/.test(str_(rowOf(rel.id)[7])), 'الإفراج لا يحتاج توقيع');
    });
    test('17', 'المرجع المكرر: صرف ومرتجع بنفس المرجع يُقبلان، ونسخة طبق الأصل تُرفض، وإعادة إرسال نفس الـ id لا تكرر', function () {
      var r = ref(), issue = tx({ ref: r, qty: 1 }), ret = tx({ type: 'Return to Stock', ref: r, qty: 1 });
      call(tok.keeper, 'saveTx', [[issue]]); call(tok.keeper, 'saveTx', [[ret]]);
      fails(function () { call(tok.keeper, 'saveTx', [[tx({ ref: r, qty: 1 })]]); }, /متسجلة قبل كده/);
      var rows = countRows(); call(tok.keeper, 'saveTx', [[issue]]); ok(countRows() === rows, 'إعادة الإرسال كررت الصف');
    });
    var toolSerial = 'STSER' + stamp, toolId;
    function findTool() { var d = call(tok.keeper, 'getData'); var t = (d.tools || []).filter(function (x) { return x.serial === toolSerial || x.serial === toolSerial; }).pop(); return t; }
    test('18', 'العهدة: تسليم ثم نقل لشخص آخر (الحائز السابق محفوظ) ثم فقد بسبب', function () {
      call(tok.keeper, 'saveTool', [{ code: 'ST-T1', name: 'SELFTEST Tool', serial: toolSerial, who: ST_RECV_, wh: 'ABESO', date: today, ref: ref() }]);
      var t = findTool(); ok(t, 'العهدة ماظهرتش'); toolId = t.id;
      fails(function () { call(tok.keeper, 'transferTool', [{ id: toolId, to: ST_RECV_, reason: 'نفس الحائز', date: today }]); }, /نفس الحائز/);
      call(tok.keeper, 'transferTool', [{ id: toolId, to: 'SELFTEST OTHER', reason: 'نقل تجربة', date: today }]);
      var led = call(tok.keeper, 'getCustodyLedger', [toolId]); var tr = led.filter(function (e) { return e.type === 'transfer'; })[0];
      ok(tr && tr.from === ST_RECV_ && tr.to === 'SELFTEST OTHER', 'الحائز السابق مش متسجل');
      var moved = (call(tok.keeper, 'getData').tools || []).filter(function (x) { return x.serial === toolSerial && x.who === 'SELFTEST OTHER'; }).pop();
      ok(moved && moved.id !== toolId, 'مفيش عهدة جديدة للحائز الجديد'); var newId = moved.id;
      fails(function () { call(tok.keeper, 'lostTool', [{ id: newId, reason: '', date: today }]); }, /مطلوب/);
      call(tok.keeper, 'lostTool', [{ id: newId, reason: 'ضاعت في التجربة', date: today }]);
      fails(function () { call(tok.keeper, 'lostTool', [{ id: newId, reason: 'تاني', date: today }]); }, /مش نشطة/);
    });
    test('19', 'الجرد: كمية سالبة ترفض، والفروق تُسجّل، والتسوية للمدير فقط', function () {
      call(tok.keeper, 'saveTool', [{ code: 'ST-T2', name: 'SELFTEST Tool 2', serial: toolSerial + 'B', who: ST_RECV_, wh: 'ABESO', date: today, ref: ref() }]);
      var d = call(tok.keeper, 'getData'); var t2 = (d.tools || []).filter(function (x) { return x.serial === toolSerial + 'B'; }).pop(); ok(t2, 'العهدة 2 ماظهرتش');
      fails(function () { call(tok.keeper, 'custodyCount', [{ countId: 'c' + nid(), date: today, wh: 'ABESO', entries: [{ id: t2.id, state: 'present', qty: -1 }] }]); }, /كمية|غير صالح/);
      var res = call(tok.keeper, 'custodyCount', [{ countId: 'c' + nid(), date: today, wh: 'ABESO', entries: [{ id: t2.id, state: 'missing', note: 'تجربة' }] }]);
      ok(res && res.variances && res.variances.length === 1, 'الفرق ماتسجلش');
      fails(function () { call(tok.keeper, 'settleVariance', [{ ev: res.variances[0], action: 'dismiss', reason: 'تجربة' }]); }, /FORBIDDEN/);
      call(tok.admin, 'settleVariance', [{ ev: res.variances[0], action: 'dismiss', reason: 'تسوية تجربة SELFTEST' }]);
    });
    test('20', 'سجل التدقيق: فيه أسطر للإلغاء والتوقيع والنقل', function () {
      var s = ss_().getSheetByName('App_Audit'); ok(s, 'مفيش App_Audit');
      var fnsSeen = {}; s.getRange(1, 1, s.getLastRow(), 2).getValues().forEach(function (r) { fnsSeen[str_(r[1])] = 1; });
      ['voidTx', 'signWarehouse', 'signElectrical', 'transferTool', 'saveTx'].forEach(function (f) { ok(fnsSeen[f], 'مفيش تدقيق لـ ' + f); });
    });
    test('21', 'قفل المحاولات: 5 أخطاء ⇒ قفل، والمستخدم الآخر لا يتأثر، ومعرّف غير موجود لا يكتب في Script Properties', function () {
      var before = Object.keys(props_().getProperties()).length;
      for (var i = 0; i < 6; i++) { try { login('selftest_ghost' + i, '000000'); } catch (e) {} }
      ok(Object.keys(props_().getProperties()).length === before, 'اتكتبت مفاتيح لأسماء وهمية');
      for (i = 0; i < 5; i++) { try { login(uids.viewer, '000000'); } catch (e) {} }
      fails(function () { login(uids.viewer, ST_PIN_.viewer); }, /LOCKED/); ok(login(uids.keeper2, ST_PIN_.keeper2).token, 'مستخدم آخر اتقفل');
      props_().deleteProperty('BB_FAIL_' + sha_('selftest_viewer'));
    });
    test('22', 'تعطيل مستخدم أو تغيير دوره يلغي جلسته فورًا', function () {
      call(tok.admin, 'setUserActive', [uids.keeper2, false]); fails(function () { api(tok.keeper2 || login(uids.keeper2, ST_PIN_.keeper2).token, 'getData', []); }, /AUTH/);
    });
    test('23', 'getData لا يرجّع هاشات ولا قائمة مستخدمين', function () {
      var j = JSON.stringify(call(tok.viewer, 'getData')); ok(!/"salt"|"scheme"|BB_U_|pbkdf2/.test(j), 'فيه بيانات حسابات');
    });
  } finally {
    cleanupUsers();
  }
  return results;
}

function stReport_(results) {
  var pass = results.filter(function (r) { return r.status === 'PASS'; }).length, fail = results.length - pass;
  var lines = results.map(function (r) { return r.status + '  ' + r.id + '  ' + r.title + (r.note ? '\n      -> ' + r.note : '') + '  (' + r.ms + 'ms)'; });
  var summary = 'SelfTest: ' + pass + ' نجح، ' + fail + ' فشل من ' + results.length + (fail ? '\nشوفي تاب SELFTEST_REPORT.' : '\nالحركات والعهدة الاصطناعية (SELFTEST) فضلت في النسخة التجريبية، والمستخدمين التجريبيين اتمسحوا.');
  try {
    var ss = ss_(), sh = ss.getSheetByName('SELFTEST_REPORT') || ss.insertSheet('SELFTEST_REPORT');
    sh.clearContents(); sh.getRange(1, 1, 1, 5).setValues([['#', 'الاختبار', 'النتيجة', 'ملاحظة', 'ms']]);
    if (results.length) sh.getRange(2, 1, results.length, 5).setValues(results.map(function (r) { return [r.id, r.title, r.status, r.note, r.ms]; }));
    sh.getRange(results.length + 3, 1).setValue(summary);
  } catch (e) {}
  return { text: lines.join('\n') + '\n' + summary, summary: summary };
}
