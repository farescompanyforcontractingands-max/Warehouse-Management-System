// مخازن بنبان: الربط بين البرنامج والشيت
// Transactions معادلات بتنسخ من App_Transactions، فالكتابة دايما في App_Transactions
var TX = 'Transactions', APP = 'App_Transactions', TX_FIRST = 7, APP_FIRST = 2, ROWS = 2000, ID_COL = 17; // Q
var F = ['date','type','item','wh','qty','ref','wsig','esig','recv','hand','cond','serial','loc','xref','notes']; // A..O

function doGet() {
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
function saveTx(list, expect) {
  list.forEach(function (t) {
    if (!(num_(t.qty) > 0)) throw new Error('الكمية لازم تكون أكبر من صفر');
    if (['ABESO', 'AESO'].indexOf(t.wh) < 0 && !/^Damaged|^Return for|^Damaged Disposal/.test(String(t.type))) throw new Error('المخزن غير صحيح');
    if (!/^[A-Za-z][A-Za-z ()+\-\/]*$/.test(String(t.type))) throw new Error('نوع الحركة غير صحيح');
  });
  return locked_(function () {
    var s = sh_(APP);
    var fresh = list.filter(function (t) { return !txRow_(s, t.id); });
    if (!fresh.length) return;
    if (expect) checkCount_(expect);
    checkStock_(fresh);
    var rows = freeRows_(s, fresh.length);
    fresh.forEach(function (t, i) { writeTx_(s, rows[i], t); });
  });
}
function updateTx(ids, p) {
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
      if (p.date) s.getRange(row, 1).setValue(date_(p.date));
      if (i === 0 && ['ABESO', 'AESO'].indexOf(p.wh) >= 0 && str_(s.getRange(row, 4).getValue()) === '') s.getRange(row, 4).setValue(p.wh);
      [['ref', 6], ['recv', 9], ['hand', 10], ['serial', 12], ['loc', 13], ['notes', 15]].forEach(function (c) {
        if (typeof p[c[0]] === 'string') s.getRange(row, c[1]).setNumberFormat('@').setValue(safe_(p[c[0]]));
      });
      [['wsig', 7], ['esig', 8]].forEach(function (c) {
        if (/^(Yes|No)/.test(String(p[c[0]]))) s.getRange(row, c[1]).setValue(String(p[c[0]]));
      });
    });
    return getData();
  });
}
function signTx(ids) {
  return locked_(function () {
    var s = sh_(APP);
    ids.forEach(function (id) {
      var row = txRow_(s, id);
      if (!row) throw new Error('الحركة دي اتلغت أو مش موجودة');
      s.getRange(row, 7, 1, 2).setValues([['Yes - نعم', 'Yes - نعم']]);
    });
  });
}
function deleteTx(ids) {
  return locked_(function () {
    var s = sh_(APP);
    ids.forEach(function (id) {
      var row = txRow_(s, id);
      if (row) s.getRange(row, 1, 1, ID_COL + 2).clearContent();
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
function checkStock_(fresh) {
  var out = { 'Issue': 1, 'Transfer Out': 1, 'Stock Adjustment (-)': 1 };
  var s = sh_('Items'), data = s.getRange(6, 1, s.getLastRow() - 5, 16).getValues();
  fresh.forEach(function (t) {
    if (!out[t.type]) return;
    for (var i = 0; i < data.length; i++) if (id_(data[i][0]) === t.item) {
      var have = num_(data[i][t.wh === 'ABESO' ? 11 : 15]);
      if (num_(t.qty) > have) throw new Error('الرصيد المتاح في الشيت ' + have + ' فقط');
    }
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
  return locked_(function () {
    var s = sh_('Items');
    var ids = s.getRange(6, 1, s.getLastRow() - 5, 1).getValues();
    for (var i = 0; i < ids.length; i++) if (id_(ids[i][0]) === p.id) {
      s.getRange(6 + i, 2, 1, 3).setValues([[safe_(p.code), safe_(p.name), safe_(p.unit)]]);
      s.getRange(6 + i, 6, 1, 3).setValues([[safe_(p.locA), safe_(p.locB), p.min === null ? '' : num_(p.min)]]);
      return;
    }
    throw new Error('أضف الصنف الجديد من الشيت نفسه');
  });
}
function saveTool(t) {
  return locked_(function () {
    var s = sh_('Tools_Custody');
    var m = /^tool(\d+)$/.exec(t.id);
    if (m) { // استلام عهدة
      var r = +m[1];
      if (str_(s.getRange(r, 3).getValue()) !== t.name) throw new Error('الشيت اتغير، حدّث الصفحة وحاول تاني');
      s.getRange(r, 8).setValue('Returned');
      s.getRange(r, 15).setValue(date_(t.back));
      return;
    }
    var row = 5, used = rows_('Tools_Custody', 5, 3);
    for (var i = used.length - 1; i >= 0; i--) if (used[i][1] !== '' || used[i][2] !== '') { row = 6 + i; break; }
    s.getRange(row, 1, 1, 8).setValues([[row - 4, safe_(t.code), safe_(t.name), safe_(t.serial), safe_(t.who), t.wh, date_(t.date), 'Active']]);
    s.getRange(row, 11).setValue(safe_(t.ref));
    s.getRange(row, 14).setValue(date_(t.due));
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
  return locked_(function () {
    var s = textSheet_(CU, ['id', 'no', 'date', 'who', 'hand', 'notes', 'lines', 'saved']);
    var lines = (d.lines || []).map(function (l) {
      return { name: str_(l.name), code: str_(l.code), serial: str_(l.serial), qty: num_(l.qty) || 1, cond: str_(l.cond), photo: str_(l.photo), back: str_(l.back) };
    });
    var json = JSON.stringify(lines);
    if (json.length > 45000) throw new Error('السند كبير. قسّمه على سندين');
    if (!/^[A-Za-z0-9_-]{1,40}$/.test(str_(d.id))) throw new Error('رقم سند غير صالح');
    var row = findRow_(s, d.id) || lastUsed_(s) + 1;
    s.getRange(row, 1, 1, 8).setNumberFormat('@').setValues([[d.id, str_(d.no), str_(d.date), str_(d.who), str_(d.hand), str_(d.notes), json, new Date().toISOString()]]);
  });
}
function deleteCust(id) {
  return locked_(function () {
    var s = ss_().getSheetByName(CU), row = s ? findRow_(s, id) : 0;
    if (!row) return;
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
    var req = JSON.parse(e.postData.contents);
    var key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key || String(req.key) !== key) return out({ok: false, error: 'مفتاح غير صحيح'});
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
  return locked_(function () {
    var s = ss_().getSheetByName(TCAT);
    if (!s || s.getLastRow() < 2) return;
    var ids = s.getRange(2, 1, s.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) if (str_(ids[i][0]) === id) { s.getRange(i + 2, 1, 1, TCH_.length).clearContent(); return; }
  });
}
