// مخازن بنبان: الربط بين البرنامج والشيت
// Transactions معادلات بتنسخ من App_Transactions، فالكتابة دايما في App_Transactions
var TX = 'Transactions', APP = 'App_Transactions', TX_FIRST = 7, APP_FIRST = 2, ROWS = 2000, ID_COL = 17; // Q
var F = ['date','type','item','wh','qty','ref','wsig','esig','recv','hand','cond','serial','loc','xref','notes']; // A..O
var BB_SPLIT_ = true; // @split-only  (يُحذف تلقائياً من Code_single.gs)
// حماية: لو الملفين Code.gs و Code_single.gs اتحطوا مع بعض في نفس المشروع، التطبيق يرفض يشتغل برسالة واضحة
function guardBundle_() {
  if (typeof BB_SPLIT_ !== 'undefined' && typeof BB_SINGLE_ !== 'undefined')
    throw new Error('المشروع فيه Code.gs و Code_single.gs مع بعض. استخدمي ملف واحد بس: امسحي واحد منهم.');
}

function doGet() {
  guardBundle_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('مخازن بنبان')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sh_(name) {
  var s = ss_().getSheetByName(name);
  if (!s) throw new Error('التاب غير موجود: ' + name);
  if (name === APP && s.getMaxRows && s.getMaxRows() < ROWS + APP_FIRST - 1) s.insertRowsAfter(s.getMaxRows(), ROWS + APP_FIRST - 1 - s.getMaxRows());
  return s;
}
function rows_(name, first, cols) {
  var s = sh_(name), last = s.getLastRow();
  return last < first ? [] : s.getRange(first, 1, last - first + 1, Math.min(cols, s.getMaxColumns())).getValues();
}
function str_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v).trim();
}
function num_(v) { return Number(v) || 0; }
function id_(v) { var s = str_(v); return /^\d+$/.test(s) ? ('00000' + s).slice(-Math.max(5, s.length)) : s; }
// يمنع تحويل النص المكتوب إلى معادلة
function safe_(v) { return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : (v === undefined || v === null ? '' : v); }
function date_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || '');
  return m ? Utilities.parseDate(s, ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : '';
}

// مقارنة بزمن ثابت
function safeEq_(a, b) {
  if (a.length !== b.length) return false;
  var d = 0;
  for (var i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}
// تاريخ yyyy-MM-dd صحيح فعلاً (مش 2026-02-31)
function validDate_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  if (!m) return false;
  var y = +m[1], mo = +m[2], d = +m[3], t = new Date(Date.UTC(y, mo - 1, d));
  return y >= 2000 && y <= 2100 && t.getUTCFullYear() === y && t.getUTCMonth() === mo - 1 && t.getUTCDate() === d;
}
function need_(v, label, max) {
  var s = str_(v);
  if (!s) throw new Error(label + ' مطلوب');
  if (s.length > max) throw new Error(label + ' أطول من المسموح (' + max + ' حرف)');
  return s;
}
function max_(v, label, max) {
  if (str_(v).length > max) throw new Error(label + ' أطول من المسموح (' + max + ' حرف)');
}
var ID_RE_ = /^[A-Za-z0-9_-]{1,40}$/;
// سجل تدقيق: تاب مخفي. "claimed_by" هو الاسم اللي بعته التطبيق (غير موثّق من الخادم) و active_user من جوجل لو متاح
var AUD = 'App_Audit';
function audit_(fn, target, action, before, after, claimed, reason) {
  var s = textSheet_(AUD, ['ts', 'fn', 'target', 'action', 'before', 'after', 'claimed_by', 'active_user', 'reason']);
  var who = '';
  try { who = Session.getActiveUser().getEmail() || ''; } catch (e) {}
  var cut = function (v) { return typeof v === 'string' ? v.slice(0, 20000) : JSON.stringify(v === undefined ? null : v).slice(0, 20000); };
  var row = lastUsed_(s) + 1;
  s.getRange(row, 1, 1, 9).setNumberFormat('@').setValues([[Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'), fn, safe_(str_(target)), action, safe_(cut(before)), safe_(cut(after)), safe_(str_(claimed)), safe_(who), safe_(str_(reason).slice(0, 300))]]);
}
function itemsMap_() {
  var s = sh_('Items'), data = s.getRange(6, 1, Math.max(1, s.getLastRow() - 5), 16).getValues(), m = {};
  data.forEach(function (r) { if (r[0] !== '') m[id_(r[0])] = { A: num_(r[11]), B: num_(r[15]) }; });
  return m;
}

function getData() {
  var items = rows_('Items', 6, 13).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { id: id_(r[0]), code: str_(r[1]), name: str_(r[2]), unit: str_(r[3]), nu: str_(r[4]), locA: str_(r[5]), locB: str_(r[6]),
      min: r[7] === '' ? null : num_(r[7]), openA: num_(r[8]), openB: num_(r[12]) };
  });
  var tx = [];
  var appIds = sh_(APP).getRange(APP_FIRST, ID_COL, ROWS, 3).getValues();
  rows_(TX, TX_FIRST, 15).forEach(function (r, k) {
    if (r[0] === '' && r[2] === '') return;
    var t = {};
    F.forEach(function (f, i) { t[f] = str_(r[i]); });
    t.item = id_(r[2]); t.qty = num_(r[4]);
    var appId = k < ROWS ? str_(appIds[k][0]) : '';
    t.id = appId || 'row' + (TX_FIRST + k);
    t.sheet = !appId;
    t.at = k;
    if (appId) { t.by = str_(appIds[k][1]); t.ts = str_(appIds[k][2]); }
    tx.push(t);
  });
  var hist = rows_('History_2026', 5, 14).filter(function (r) { return r[4] !== ''; }).map(function (r) {
    return { wh: str_(r[0]), month: num_(r[1]), date: str_(r[2]), type: str_(r[3]), item: id_(r[4]), qty: num_(r[7]), serial: str_(r[10]), loc: str_(r[11]), ref: str_(r[13]), hist: true };
  });
  var opening = {};
  rows_('Stock_Status', 5, 10).forEach(function (r) {
    if (r[0] !== '') opening[id_(r[0]) + '|' + str_(r[3])] = [num_(r[5]), num_(r[7]), num_(r[9])];
  });
  var defmin = sh_('Settings').getRange(9, 2).getValue();
  var openDate = str_(sh_('Settings').getRange(11, 2).getValue()) || '2026-11-30';
  var past = [];
  ss_().getSheets().forEach(function (sh) {
    var m = /^History_(\d{4})$/.exec(sh.getName());
    if (!m || m[1] === '2026') return;
    rows_(sh.getName(), 5, 14).forEach(function (r) {
      if (r[4] === '') return;
      var d = str_(r[2]);
      if (!d && num_(r[1])) d = m[1] + '-' + ('0' + num_(r[1])).slice(-2);
      past.push({ wh: str_(r[0]), date: d, type: str_(r[3]), item: id_(r[4]), qty: num_(r[7]), serial: str_(r[10]), loc: str_(r[11]), ref: str_(r[13]) });
    });
  });
  var cust = [];
  var cs = ss_().getSheetByName(CU);
  if (cs && cs.getLastRow() > 1) cs.getRange(2, 1, cs.getLastRow() - 1, 7).getValues().forEach(function (r) {
    if (r[0] === '') return;
    var lines = [];
    try { lines = JSON.parse(r[6]); } catch (e) {}
    cust.push({ id: str_(r[0]), no: str_(r[1]), date: str_(r[2]), who: str_(r[3]), hand: str_(r[4]), notes: str_(r[5]), lines: lines });
  });
  var people = rows_('Settings', 5, 21).filter(function (r) { return /^(WH|RC)-/.test(str_(r[16])) && r[20] === 'Yes'; })
    .map(function (r) { return [str_(r[16]), str_(r[17]), str_(r[18]), str_(r[19])]; });
  var tools = [];
  rows_('Tools_Custody', 5, 16).forEach(function (r, k) {
    if (r[1] === '' && r[2] === '') return;
    tools.push({ id: 'tool' + (k + 5), code: str_(r[1]), name: str_(r[2]), serial: str_(r[3]), who: str_(r[4]), wh: str_(r[5]), date: str_(r[6]),
      ref: str_(r[10]), due: str_(r[13]), back: str_(r[14]) || (r[7] === 'Returned' ? str_(r[6]) : '') });
  });
  var b = ss_().getSheetByName('App_Branding');
  var bv = b ? b.getRange(1, 1, 1, 5).getValues()[0] : ['', '', '', '', ''];
  var company = str_(bv[0]) || str_(sh_('Settings').getRange(5, 2).getValue());
  return { cust: cust, past: past, opening: opening, defmin: defmin === '' ? 5 : num_(defmin), openDate: /^\d{4}-\d{2}-\d{2}$/.test(openDate) ? openDate : '2026-11-30', tcat: readTcat_(), brand: { company: company, title: str_(bv[1]), logo: str_(bv[2]), prefs: str_(bv[3]), users: str_(bv[4]) }, items: items, tx: tx, hist: hist, people: people, tools: tools };
}

function locked_(fn) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try { fn(); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  return getData();
}
function txRow_(s, id) {
  var ids = s.getRange(APP_FIRST, ID_COL, ROWS, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return APP_FIRST + i;
  return 0;
}
function writeTx_(s, row, t) {
  var values = F.map(function (f) {
    if (f === 'date') return date_(t.date);
    if (f === 'qty') return num_(t.qty);
    return safe_(t[f]);
  });
  values.push('BENBAN|ITEM|' + t.item, safe_(t.id)); // P, Q
  s.getRange(row, 3).setNumberFormat('@');
  s.getRange(row, 6, 1, 10).setNumberFormat('@');
  s.getRange(row, 1, 1, ID_COL).setValues([values]);
  if (s.getRange(1, ID_COL + 1).getValue() === '') s.getRange(1, ID_COL + 1, 1, 2).setValues([['Entered_By', 'Entered_At']]);
  s.getRange(row, ID_COL + 1, 1, 2).setValues([[safe_(t.by || ''), Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')]]);
}
// صف فاضي في App_Transactions وقصاده صف معادلات سليم في Transactions
function freeRows_(s, count) {
  var data = s.getRange(APP_FIRST, 1, ROWS, ID_COL).getValues();
  var mirror = sh_(TX).getRange(TX_FIRST, 1, ROWS, 1).getFormulas();
  var last = -1;
  data.forEach(function (r, i) { if (r.join('') !== '') last = i; });
  var free = [];
  for (var i = last + 1; i < ROWS && free.length < count; i++)
    if (String(mirror[i][0]).indexOf(APP) >= 0) free.push(APP_FIRST + i);
  if (free.length < count) throw new Error('مفيش صفوف فاضية بمعادلاتها في Transactions. تأكد إن معادلات التاب سليمة');
  return free;
}
// expect: رصيد النظام وقت الجرد
var NEED_REF_ = { 'Issue': 1, 'Transfer Out': 1, 'Transfer In': 1 };
function validateTx_(t, items) {
  if (!ID_RE_.test(str_(t.id))) throw new Error('رقم الحركة غير صالح');
  if (!(num_(t.qty) > 0) || num_(t.qty) > 1000000) throw new Error('الكمية لازم تكون أكبر من صفر');
  if (['ABESO', 'AESO'].indexOf(t.wh) < 0 && !/^Damaged|^Return for|^Damaged Disposal/.test(String(t.type))) throw new Error('المخزن غير صحيح');
  if (!/^[A-Za-z][A-Za-z ()+\-\/]*$/.test(String(t.type)) || String(t.type).length > 40) throw new Error('نوع الحركة غير صحيح');
  if (!items[id_(t.item)]) throw new Error('رقم صنف غير معروف: ' + str_(t.item).slice(0, 20));
  if (!validDate_(t.date)) throw new Error('تاريخ الحركة غير صحيح');
  need_(t.recv, 'المستلم', 80);
  need_(t.hand, 'المُسلِّم', 80);
  if (NEED_REF_[t.type]) need_(t.ref, 'رقم الإذن / Ref N.', 40); else max_(t.ref, 'رقم الإذن', 40);
  max_(t.serial, 'الرقم التسلسلي', 60); max_(t.loc, 'الموقع', 120); max_(t.notes, 'الملاحظات', 500);
  max_(t.cond, 'الحالة', 60); max_(t.xref, 'مرجع التحويل', 60); max_(t.wsig, 'توقيع المخزن', 60); max_(t.esig, 'توقيع الكهرباء', 60);
  max_(t.by, 'اسم المُدخِل', 60);
}
// منع تكرار نفس (Ref + النوع + الصنف + المخزن + السيريال). الصرف والمرتجع على نفس الـ Ref مسموحين لأن النوع مختلف
function dupKey_(ref, type, item, wh, serial) { return [str_(ref).toUpperCase(), str_(type), id_(item), str_(wh), str_(serial)].join('|'); }
function checkDup_(fresh) {
  var seen = {};
  rows_(TX, TX_FIRST, 15).forEach(function (r) { if (str_(r[5]) !== '') seen[dupKey_(r[5], r[1], r[2], r[3], r[11])] = 1; });
  fresh.forEach(function (t) {
    if (str_(t.ref) === '') return;
    var k = dupKey_(t.ref, t.type, t.item, t.wh, t.serial);
    if (seen[k]) throw new Error('الحركة دي متسجلة قبل كده (نفس Ref N. والنوع والصنف والمخزن): ' + str_(t.ref));
    seen[k] = 1;
  });
}
function saveTx(list, expect) {
  if (!Array.isArray(list) || !list.length || list.length > 20) throw new Error('بيانات الحركات غير صالحة');
  var items = itemsMap_();
  list.forEach(function (t) { validateTx_(t, items); });
  return locked_(function () {
    var s = sh_(APP);
    var fresh = list.filter(function (t) { return !txRow_(s, t.id); });
    if (!fresh.length) return;
    if (expect) checkCount_(expect);
    checkStock_(fresh);
    checkDup_(fresh);
    var rows = freeRows_(s, fresh.length);
    fresh.forEach(function (t, i) { writeTx_(s, rows[i], t); audit_('saveTx', t.id, 'create', '', { type: t.type, item: t.item, wh: t.wh, qty: t.qty, ref: t.ref, date: t.date }, t.by); });
  });
}
function updateTx(ids, p) {
  if (!Array.isArray(ids) || !ids.length || ids.length > 4 || !p || typeof p !== 'object') throw new Error('بيانات التعديل غير صالحة');
  ids.forEach(function (id) { if (!/^(row\d{1,5}|[A-Za-z0-9_-]{1,40})$/.test(String(id))) throw new Error('رقم حركة غير صالح'); });
  if (p.date !== undefined && p.date !== '' && !validDate_(p.date)) throw new Error('تاريخ غير صحيح');
  [['ref', 'رقم الإذن', 40], ['recv', 'المستلم', 80], ['hand', 'المُسلِّم', 80], ['serial', 'الرقم التسلسلي', 60], ['loc', 'الموقع', 120], ['notes', 'الملاحظات', 500]].forEach(function (c) {
    if (typeof p[c[0]] === 'string') max_(p[c[0]], c[1], c[2]);
  });
  return locked_(function () {
    var s = sh_(APP), rows = [];
    ids.forEach(function (id) {
      var row = txRow_(s, id);
      if (!row) {
        var m = /^row(\d+)$/.exec(String(id));
        if (m) {
          var k = +m[1] - TX_FIRST;
          if (k >= 0 && k < ROWS) {
            var cand = APP_FIRST + k;
            var a = s.getRange(cand, 1, 1, 15).getValues()[0].join('|'), b = sh_(TX).getRange(+m[1], 1, 1, 15).getValues()[0].join('|');
            if (a === b && a.replace(/\|/g, '') !== '') row = cand;
          }
        }
      }
      if (!row) throw new Error('الحركة دي مكتوبة مباشرة في تاب Transactions أو اتلغت. عدّليها من الشيت نفسه.');
      rows.push(row);
    });
    rows.forEach(function (row, i) {
      var before = s.getRange(row, 1, 1, 15).getValues()[0].map(str_);
      if (p.date) s.getRange(row, 1).setValue(date_(p.date));
      if (i === 0 && ['ABESO', 'AESO'].indexOf(p.wh) >= 0 && str_(s.getRange(row, 4).getValue()) === '') s.getRange(row, 4).setValue(p.wh);
      [['ref', 6], ['recv', 9], ['hand', 10], ['serial', 12], ['loc', 13], ['notes', 15]].forEach(function (c) {
        if (typeof p[c[0]] === 'string') s.getRange(row, c[1]).setNumberFormat('@').setValue(safe_(p[c[0]]));
      });
      [['wsig', 7], ['esig', 8]].forEach(function (c) {
        if (/^(Yes|No)/.test(String(p[c[0]]))) s.getRange(row, c[1]).setValue(String(p[c[0]]));
      });
      audit_('updateTx', str_(s.getRange(row, ID_COL).getValue()) || ('row' + row), 'update', before, s.getRange(row, 1, 1, 15).getValues()[0].map(str_), p.by);
    });
    return getData();
  });
}
// which: 'w' توقيع المخزن فقط، 'e' توقيع الكهرباء فقط، بدون which = الاتنين (السلوك القديم)
function signTx(ids, which) {
  if (!Array.isArray(ids) || !ids.length || ids.length > 4) throw new Error('بيانات التوقيع غير صالحة');
  if (which !== undefined && which !== null && which !== 'w' && which !== 'e') throw new Error('نوع التوقيع غير صالح');
  return locked_(function () {
    var s = sh_(APP);
    ids.forEach(function (id) {
      var row = txRow_(s, id);
      if (!row) throw new Error('الحركة دي اتلغت أو مش موجودة');
      var before = s.getRange(row, 7, 1, 2).getValues()[0].map(str_);
      if (which !== 'e') s.getRange(row, 7).setValue('Yes - نعم');
      if (which !== 'w') s.getRange(row, 8).setValue('Yes - نعم');
      audit_('signTx', id, 'sign' + (which ? ':' + which : ':both'), before, s.getRange(row, 7, 1, 2).getValues()[0].map(str_), '');
    });
  });
}
// الحذف بيتسجل في App_Audit بنسخة كاملة من الصف قبل المسح (التراجع اليدوي ممكن). البديل الأفضل (حركة عكسية) مقترح وينتظر الموافقة
function deleteTx(ids, reason) {
  if (!Array.isArray(ids) || !ids.length || ids.length > 4) throw new Error('بيانات الحذف غير صالحة');
  return locked_(function () {
    var s = sh_(APP);
    ids.forEach(function (id) {
      var row = txRow_(s, id);
      if (!row) return;
      var snap = s.getRange(row, 1, 1, ID_COL + 2).getValues()[0].map(str_);
      audit_('deleteTx', id, 'delete', snap, '', snap[ID_COL] || '', reason);
      s.getRange(row, 1, 1, ID_COL + 2).clearContent();
    });
  });
}
// يمنع الصرف أكتر من الرصيد لو حد تاني سجل في نفس الوقت
function checkCount_(e) {
  var s = sh_('Items'), data = s.getRange(6, 1, s.getLastRow() - 5, 16).getValues();
  for (var i = 0; i < data.length; i++) if (id_(data[i][0]) === e.item) {
    var have = num_(data[i][e.wh === 'ABESO' ? 11 : 15]);
    if (have !== num_(e.sys)) throw new Error('الرصيد اتغير وأنت بتجرد (بقى ' + have + '). حدّث الصفحة وأعد العد');
  }
}
// يجمع الكميات المطلوبة لكل (صنف + مخزن) في المجموعة كلها ويقارنها بالرصيد قبل ما يكتب أي صف
function checkStock_(fresh) {
  var out = { 'Issue': 1, 'Transfer Out': 1, 'Stock Adjustment (-)': 1 };
  var items = itemsMap_(), need = {}, order = [];
  fresh.forEach(function (t) {
    if (!out[t.type]) return;
    var id = id_(t.item), k = id + '|' + t.wh;
    if (!items[id]) throw new Error('رقم صنف غير معروف: ' + str_(t.item).slice(0, 20));
    if (t.wh !== 'ABESO' && t.wh !== 'AESO') throw new Error('المخزن غير صحيح');
    if (!(k in need)) { need[k] = 0; order.push(k); }
    need[k] += num_(t.qty);
  });
  order.forEach(function (k) {
    var p = k.split('|'), have = items[p[0]][p[1] === 'ABESO' ? 'A' : 'B'];
    if (need[k] > have) throw new Error('الرصيد المتاح للصنف ' + p[0] + ' في ' + p[1] + ' هو ' + have + ' والمطلوب ' + need[k]);
  });
}
function saveBrand(d) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    var s = ss_().getSheetByName('App_Branding') || ss_().insertSheet('App_Branding');
    var logo = /^data:image\/png;base64,/.test(d.logo || '') && d.logo.length <= 49000 ? d.logo : '';
    s.getRange(1, 1, 1, 3).setValues([[safe_(d.company), safe_(d.title), logo]]);
    if (typeof d.prefs === 'string') s.getRange(1, 4).setValue(safe_(d.prefs.slice(0, 45000)));
    if (typeof d.users === 'string') s.getRange(1, 5).setValue(safe_(d.users.slice(0, 45000)));
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return getData();
}
function saveItem(p) {
  if (!p || !ID_RE_.test(str_(p.id)) && !/^\d{1,10}$/.test(str_(p.id))) throw new Error('رقم الصنف غير صالح');
  max_(p.code, 'الكود', 60); max_(p.name, 'اسم الصنف', 200); max_(p.unit, 'الوحدة', 30); max_(p.locA, 'موقع AESO', 120); max_(p.locB, 'موقع ABESO', 120);
  if (p.min !== null && p.min !== undefined && p.min !== '' && !(num_(p.min) >= 0 && num_(p.min) <= 1000000)) throw new Error('الحد الأدنى غير صحيح');
  if (!str_(p.name)) throw new Error('اسم الصنف مطلوب');
  return locked_(function () {
    var s = sh_('Items');
    var ids = s.getRange(6, 1, s.getLastRow() - 5, 1).getValues();
    for (var i = 0; i < ids.length; i++) if (id_(ids[i][0]) === id_(p.id)) {
      audit_('saveItem', p.id, 'update', s.getRange(6 + i, 2, 1, 7).getValues()[0].map(str_), { code: p.code, name: p.name, unit: p.unit, locA: p.locA, locB: p.locB, min: p.min }, p.by);
      s.getRange(6 + i, 2, 1, 3).setValues([[safe_(p.code), safe_(p.name), safe_(p.unit)]]);
      s.getRange(6 + i, 6, 1, 3).setValues([[safe_(p.locA), safe_(p.locB), p.min === null ? '' : num_(p.min)]]);
      return;
    }
    throw new Error('أضف الصنف الجديد من الشيت نفسه');
  });
}
function saveTool(t) {
  if (!t || typeof t !== 'object') throw new Error('بيانات العهدة غير صالحة');
  var ret = /^tool(\d+)$/.exec(str_(t.id));
  if (ret) {
    if (!validDate_(t.back)) throw new Error('تاريخ الاستلام غير صحيح');
  } else {
    need_(t.name, 'اسم الأداة', 120); need_(t.who, 'المستلم', 80); max_(t.code, 'كود الأداة', 40); max_(t.serial, 'الرقم التسلسلي', 60); max_(t.ref, 'رقم إذن العهدة', 40);
    if (['ABESO', 'AESO'].indexOf(t.wh) < 0) throw new Error('المخزن غير صحيح');
    if (!validDate_(t.date)) throw new Error('تاريخ التسليم غير صحيح');
    if (t.due && !validDate_(t.due)) throw new Error('تاريخ الاستحقاق غير صحيح');
  }
  return locked_(function () {
    var s = sh_('Tools_Custody');
    var m = ret;
    if (m) { // استلام عهدة
      var r = +m[1];
      if (r < 5 || r > s.getLastRow()) throw new Error('العهدة غير موجودة');
      if (str_(s.getRange(r, 3).getValue()) !== str_(t.name)) throw new Error('الشيت اتغير، حدّث الصفحة وحاول تاني');
      if (str_(s.getRange(r, 8).getValue()) === 'Returned') throw new Error('العهدة دي اتسلّمت قبل كده');
      audit_('saveTool', t.id, 'return', s.getRange(r, 1, 1, 15).getValues()[0].map(str_), { back: t.back }, t.by);
      s.getRange(r, 8).setValue('Returned');
      s.getRange(r, 15).setValue(date_(t.back));
      return;
    }
    var row = 5, used = rows_('Tools_Custody', 5, 3);
    for (var i = used.length - 1; i >= 0; i--) if (used[i][1] !== '' || used[i][2] !== '') { row = 6 + i; break; }
    s.getRange(row, 1, 1, 8).setValues([[row - 4, safe_(t.code), safe_(t.name), safe_(t.serial), safe_(t.who), t.wh, date_(t.date), 'Active']]);
    s.getRange(row, 11).setValue(safe_(t.ref));
    s.getRange(row, 14).setValue(date_(t.due));
    audit_('saveTool', 'tool' + row, 'create', '', { code: t.code, name: t.name, who: t.who, wh: t.wh, date: t.date, ref: t.ref }, t.by);
  });
}

// ===== سندات العهدة والصور =====
var CU = 'App_Custody', CP = 'App_CustodyPhotos';
var PHOTO_RE = /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/;
function textSheet_(name, header) {
  var s = ss_().getSheetByName(name);
  if (!s) {
    s = ss_().insertSheet(name);
    s.getRange(1, 1, 1, header.length).setValues([header]);
    s.getRange(1, 1, 1000, header.length).setNumberFormat('@');
    s.hideSheet && s.hideSheet();
  }
  return s;
}
function findRow_(s, id) {
  var n = s.getLastRow();
  if (n < 2) return 0;
  var ids = s.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return 2 + i;
  return 0;
}
function lastUsed_(s) {
  var n = s.getLastRow();
  if (n < 2) return 1;
  var ids = s.getRange(1, 1, n, 1).getValues();
  for (var i = n - 1; i >= 0; i--) if (ids[i][0] !== '') return i + 1;
  return 1;
}
function saveCust(d) {
  if (!d || typeof d !== 'object' || !ID_RE_.test(str_(d.id))) throw new Error('رقم سند غير صالح');
  need_(d.who, 'المستلم', 80); need_(d.hand, 'المُسلِّم', 80); max_(d.no, 'رقم السند', 40); max_(d.notes, 'الملاحظات', 500);
  if (!validDate_(d.date)) throw new Error('تاريخ السند غير صحيح');
  if (!Array.isArray(d.lines) || !d.lines.length || d.lines.length > 60) throw new Error('السند لازم يكون فيه من 1 إلى 60 بند');
  d.lines.forEach(function (l) {
    need_(l.name, 'اسم الأداة', 120); max_(l.code, 'الكود', 40); max_(l.serial, 'الرقم التسلسلي', 60); max_(l.cond, 'الحالة', 60);
    if (!(num_(l.qty) > 0) || num_(l.qty) > 100000) throw new Error('كمية البند لازم تكون أكبر من صفر');
    if (l.photo && !ID_RE_.test(str_(l.photo))) throw new Error('رقم صورة غير صالح');
  });
  return locked_(function () {
    var s = textSheet_(CU, ['id', 'no', 'date', 'who', 'hand', 'notes', 'lines', 'saved']);
    var lines = (d.lines || []).map(function (l) {
      return { name: str_(l.name), code: str_(l.code), serial: str_(l.serial), qty: num_(l.qty) || 1, cond: str_(l.cond), photo: str_(l.photo), back: str_(l.back) };
    });
    var json = JSON.stringify(lines);
    if (json.length > 45000) throw new Error('السند كبير. قسّمه على سندين');
    if (!/^[A-Za-z0-9_-]{1,40}$/.test(str_(d.id))) throw new Error('رقم سند غير صالح');
    var row = findRow_(s, d.id) || lastUsed_(s) + 1;
    audit_('saveCust', d.id, findRow_(s, d.id) ? 'update' : 'create', findRow_(s, d.id) ? s.getRange(row, 1, 1, 7).getValues()[0].map(str_) : '', { no: d.no, who: d.who, hand: d.hand, lines: lines.length }, d.by);
    s.getRange(row, 1, 1, 8).setNumberFormat('@').setValues([[d.id, str_(d.no), str_(d.date), str_(d.who), str_(d.hand), str_(d.notes), json, new Date().toISOString()]]);
  });
}
function deleteCust(id) {
  if (!ID_RE_.test(str_(id))) throw new Error('رقم سند غير صالح');
  return locked_(function () {
    var s = ss_().getSheetByName(CU), row = s ? findRow_(s, id) : 0;
    if (!row) return;
    audit_('deleteCust', id, 'delete', s.getRange(row, 1, 1, 7).getValues()[0].map(str_), '', '');
    var lines = [];
    try { lines = JSON.parse(s.getRange(row, 7).getValue()); } catch (e) {}
    var p = ss_().getSheetByName(CP);
    if (p) lines.forEach(function (l) {
      var r = findRow_(p, l.photo);
      if (r) p.getRange(r, 1, 1, 2).clearContent();
    });
    s.getRange(row, 1, 1, 8).clearContent();
  });
}
function savePhoto(id, data) {
  if (!/^[A-Za-z0-9_-]{1,40}$/.test(id) || !PHOTO_RE.test(data) || data.length > 49000) throw new Error('صورة غير صالحة');
  var lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    var s = textSheet_(CP, ['id', 'data']);
    var row = findRow_(s, id) || lastUsed_(s) + 1;
    s.getRange(row, 1, 1, 2).setNumberFormat('@').setValues([[id, data]]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return true;
}
function getPhotos(ids) {
  var out = {}, s = ss_().getSheetByName(CP);
  if (!s || s.getLastRow() < 2) return out;
  s.getRange(2, 1, s.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (ids.indexOf(String(r[0])) >= 0 && PHOTO_RE.test(String(r[1]))) out[r[0]] = r[1];
  });
  return out;
}


// ===== واجهة API للتطبيق المثبّت (PWA) =====
// 1) شغّل makeKey() مرة واحدة من المحرر واقرأ المفتاح من Execution log
// 2) انشر كـ Web app: Execute as Me / Who has access: Anyone
var API_FNS_ = ['getData','saveTx','signTx','deleteTx','saveItem','saveTool','saveBrand','saveCust','deleteCust','savePhoto','getPhotos','saveTcat','deleteTcat','updateTx'];
function makeKey() {
  var k = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  PropertiesService.getScriptProperties().setProperty('API_KEY', k);
  Logger.log('API KEY: ' + k);
  return k;
}
function doPost(e) {
  var out = function (o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); };
  try {
    guardBundle_();
    var req = JSON.parse(e.postData.contents);
    var key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key || !safeEq_(String(req.key), key)) return out({ok: false, error: 'مفتاح غير صحيح'});
    if (API_FNS_.indexOf(req.fn) < 0) return out({ok: false, error: 'أمر غير مسموح'});
    var r = this[req.fn].apply(null, req.args || []);
    return out({ok: true, data: r === undefined ? null : r});
  } catch (err) {
    return out({ok: false, error: String(err && err.message || err)});
  }
}


// ===== جرد العدة (App_ToolCatalog): كل صف طقم أو وحدة بكود QR =====
var TCAT = 'App_ToolCatalog', TCH_ = ['id', 'no', 'item', 'model', 'pieces', 'qty', 'loc', 'cond', 'contents', 'notes', 'saved'];
function catSheet_() {
  var s = ss_().getSheetByName(TCAT);
  if (!s) {
    s = ss_().insertSheet(TCAT);
    s.getRange(1, 1, 1, TCH_.length).setValues([TCH_]);
    s.getRange(1, 1, 3000, TCH_.length).setNumberFormat('@');
  }
  return s;
}
function readTcat_() {
  var s = ss_().getSheetByName(TCAT);
  if (!s || s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, TCH_.length).getValues().filter(function (r) { return str_(r[0]) !== ''; }).map(function (r) {
    return { id: str_(r[0]), no: str_(r[1]), item: str_(r[2]), model: str_(r[3]), pieces: num_(r[4]) || 1, qty: num_(r[5]) || 1, loc: str_(r[6]), cond: str_(r[7]), contents: str_(r[8]), notes: str_(r[9]) };
  });
}
function saveTcat(list) {
  return locked_(function () {
    var s = catSheet_(), n = s.getLastRow();
    var ids = n > 1 ? s.getRange(2, 1, n - 1, 1).getValues() : [];
    var pos = {};
    ids.forEach(function (r, i) { if (str_(r[0]) !== '') pos[str_(r[0])] = i + 2; });
    var add = [], now = new Date().toISOString();
    list.forEach(function (d) {
      if (!/^[A-Za-z0-9_-]{1,40}$/.test(str_(d.id))) throw new Error('رقم غير صالح');
      if (!str_(d.item)) throw new Error('اسم الصنف مطلوب');
      if (!(num_(d.qty || 1) > 0 && num_(d.qty || 1) <= 1000000) || !(num_(d.pieces || 1) > 0 && num_(d.pieces || 1) <= 1000000)) throw new Error('العدد أو عدد القطع غير صحيح');
      var row = [d.id, safe_(str_(d.no).slice(0, 30)), safe_(str_(d.item).slice(0, 120)), safe_(str_(d.model).slice(0, 120)), String(num_(d.pieces) || 1), String(num_(d.qty) || 1),
        safe_(str_(d.loc).slice(0, 120)), safe_(str_(d.cond).slice(0, 60)), safe_(str_(d.contents).slice(0, 1500)), safe_(str_(d.notes).slice(0, 300)), now];
      if (pos[d.id]) s.getRange(pos[d.id], 1, 1, TCH_.length).setNumberFormat('@').setValues([row]);
      else add.push(row);
    });
    if (add.length) {
      var start = Math.max(n, 1) + 1;
      s.getRange(start, 1, add.length, TCH_.length).setNumberFormat('@').setValues(add);
    }
  });
}
function deleteTcat(id) {
  if (!ID_RE_.test(str_(id))) throw new Error('رقم غير صالح');
  return locked_(function () {
    var s = ss_().getSheetByName(TCAT);
    if (!s || s.getLastRow() < 2) return;
    var ids = s.getRange(2, 1, s.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) if (str_(ids[i][0]) === id) { audit_('deleteTcat', id, 'delete', s.getRange(i + 2, 1, 1, TCH_.length).getValues()[0].map(str_), '', ''); s.getRange(i + 2, 1, 1, TCH_.length).clearContent(); return; }
  });
}
