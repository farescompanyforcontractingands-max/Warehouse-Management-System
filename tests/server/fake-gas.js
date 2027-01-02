// بيئة وهمية لـ Google Apps Script + شيت اصطناعي (بيانات اختبار فقط، مفيش بيانات شركة)
'use strict';
const fs = require('fs'), vm = require('vm'), crypto = require('crypto');

function colLetter() {}
class Sheet {
  constructor(env, name, rows, cols) { this.env = env; this.name = name; this.g = []; this.maxR = rows; this.maxC = cols; this.hidden = false; this.hook = null; this.readonly = false; this.fmt = {}; }
  getName() { return this.name; }
  hideSheet() { this.hidden = true; }
  getMaxRows() { return this.maxR; } getMaxColumns() { return this.maxC; }
  insertRowsAfter(a, n) { this.guard(); this.maxR += n; } insertColumnsAfter(a, n) { this.guard(); this.maxC += n; }
  getLastRow() { this.refresh(); for (let i = this.g.length - 1; i >= 0; i--) if ((this.g[i] || []).some(x => x !== '' && x !== undefined && x !== null)) return i + 1; return 0; }
  refresh() { if (this.hook) this.hook(); }
  guard() { if (!this.env.lockHeld && !(this.name === 'App_Audit' && this.env.scriptLockHeld) && !this.env.allowUnlockedWrites) throw new Error('WRITE_WITHOUT_LOCK on ' + this.name); if (this.readonly) throw new Error('WRITE_TO_FORMULA_SHEET ' + this.name); this.env.writes++; if (this.env.failAfter !== null && this.env.writes > this.env.failAfter) { this.env.failAfter = null; throw new Error('INJECTED_FAILURE'); } }
  cell(r, c) { return (this.g[r - 1] || [])[c - 1]; }
  put(r, c, v) { if (!this.g[r - 1]) this.g[r - 1] = []; this.g[r - 1][c - 1] = v; if (c > this.maxC) this.maxC = c; if (r > this.maxR) this.maxR = r; }
  getRange(r, c, h = 1, w = 1) {
    const S = this;
    return {
      getValues() { S.refresh(); return Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => { const v = S.cell(r + i, c + j); return v === undefined || v === null ? '' : v; })); },
      getValue() { return this.getValues()[0][0]; },
      getFormulas() { return Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => S.formulaAt ? S.formulaAt(r + i, c + j) : '')); },
      setValues(a) { S.guard(); a.forEach((row, i) => row.forEach((v, j) => S.put(r + i, c + j, v))); return this; },
      setValue(v) { S.guard(); for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) S.put(r + i, c + j, v); return this; },
      clearContent() { S.guard(); for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) S.put(r + i, c + j, ''); return this; },
      setNumberFormat() { S.guard(); return this; }
    };
  }
}

function makeEnv(opts = {}) {
  const env = { lockHeld: false, allowUnlockedWrites: false, writes: 0, failAfter: null, sheets: {}, props: {}, cache: {}, now: Date.parse('2026-12-28T10:00:00Z'), emails: { active: 'owner@x.test', effective: 'owner@x.test' }, uiAnswers: [], lockWaits: 0 };
  const mk = (n, r = 3000, c = 40) => env.sheets[n] = new Sheet(env, n, r, c);
  const EFF = { 'Receipt': 1, 'Issue': -1, 'Transfer Out': -1, 'Transfer In': 1, 'Return to Stock': 1, 'Damaged Return': 0, 'Return for Inspection': 0, 'Return for Repair': 0, 'Release from Inspection': 1, 'Return from Repair': 1, 'Damaged Disposal': 0, 'Shipment Receipt': 1, 'Stock Adjustment (+)': 1, 'Stock Adjustment (-)': -1 };
  // الأصناف: A..P (I افتتاحي ABESO, M افتتاحي AESO, L و P الحالي محسوب)
  const items = mk('Items'); const itemRows = opts.items || [['00001', 'E-1', 'Item One', 'PC', 'N', 10, 10, 'ABESO'], ['00002', 'E-2', 'Item Two', 'PC', 'N', 50, 5], ['00003', 'E-3', 'Item Three', 'M', 'N', 0, 0]];
  const openA = opts.openA || { '00001': 10, '00002': 50, '00003': 0 }, openB = opts.openB || { '00001': 5, '00002': 5, '00003': 0 };
  Object.keys(openA).forEach((id, i) => { items.put(6 + i, 1, id); items.put(6 + i, 2, 'C-' + id); items.put(6 + i, 3, 'Item ' + id); items.put(6 + i, 4, 'PC'); items.put(6 + i, 9, openA[id]); items.put(6 + i, 13, openB[id]); items.put(6 + i, 8, 2); });
  // يطابق ملف الاختبار المرفوع: 220 صفاً و18 عموداً حتى R=Audit_Flag فقط.
  // الكود يجب أن يقرأ هذا الحجم دون كتابة خارج القفل، ويوسّعه عند أول عملية كتابة فقط.
  const app = mk('App_Transactions', 220, 18); const tx = mk('Transactions', 2006, 20); tx.readonly = true;
  tx.formulaAt = (r, c) => (r >= 7 && r <= 2006 && c === 1) ? '=App_Transactions!A' + (r - 5) : '';
  tx.hook = () => { for (let i = 0; i < 2000; i++) for (let j = 1; j <= 15; j++) { const v = app.cell(i + 2, j); tx.put(i + 7, j, v === undefined ? '' : v); } };
  const eff = () => { const rows = []; for (let i = 2; i <= 2001; i++) if (app.cell(i, 3) && app.cell(i, 2)) rows.push([app.cell(i, 2), String(app.cell(i, 3)), app.cell(i, 4), +app.cell(i, 5) || 0]); return rows; };
  items.hook = () => { const E = eff(); for (let i = 6; items.cell(i, 1); i++) { const id = items.cell(i, 1); let a = 0, b = 0; E.forEach(([t, it, wh, q]) => { if (it === id) { if (wh === 'ABESO') a += q * (EFF[t] || 0); if (wh === 'AESO') b += q * (EFF[t] || 0); } }); items.g[i - 1][11] = (+items.cell(i, 9) || 0) + a; items.g[i - 1][15] = (+items.cell(i, 13) || 0) + b; } };
  const st = mk('Stock_Status'); let k = 0; Object.keys(openA).forEach(id => ['ABESO', 'AESO'].forEach(wh => { st.put(5 + k, 1, id); st.put(5 + k, 4, wh); st.put(5 + k, 6, (opts.openInsp || {})[id + wh] || 0); st.put(5 + k, 8, (opts.openRep || {})[id + wh] || 0); st.put(5 + k, 10, (opts.openDam || {})[id + wh] || 0); k++; }));
  st.hook = () => { const E = eff(); for (let i = 5; st.cell(i, 1); i++) { const id = st.cell(i, 1), wh = st.cell(i, 4); let ins = +st.cell(i, 6) || 0, rep = +st.cell(i, 8) || 0, dam = +st.cell(i, 10) || 0; E.forEach(([t, it, w, q]) => { if (it === id && w === wh) { if (t === 'Return for Inspection') ins += q; if (t === 'Release from Inspection') ins -= q; if (t === 'Return for Repair') rep += q; if (t === 'Return from Repair') rep -= q; if (t === 'Damaged Return') dam += q; if (t === 'Damaged Disposal') dam -= q; } }); st.g[i - 1][6] = ins; st.g[i - 1][8] = rep; st.g[i - 1][10] = dam; } };
  const setg = mk('Settings'); setg.put(5, 2, 'Test Co'); setg.put(9, 2, 5); setg.put(11, 2, '2026-11-30');
  mk('History_2026'); const tc = mk('Tools_Custody'); tc.put(4, 3, 'Tool'); mk('App_Branding');
  // أدوات للاختبار
  env.insertSheet = (n) => mk(n, 1000, 20);
  return env;
}

function load(env, codePath) {
  const E = env;
  const clock = () => E.now;
  class FDate extends Date { constructor(...a) { a.length ? super(...a) : super(clock()); } static now() { return clock(); } }
  const lockObj = { waitLock() { if (E.lockHeld) throw new Error('LOCK_NOT_REENTRANT'); E.lockHeld = true; E.lockWaits++; }, releaseLock() { E.lockHeld = false; } };
  const cacheOf = (store) => ({ get: k => { const e = store[k]; if (!e) return null; if (e.exp <= E.now) { delete store[k]; return null; } return e.v; }, put: (k, v, ttl) => { store[k] = { v: String(v), exp: E.now + (ttl || 600) * 1000 }; }, remove: k => { delete store[k]; } });
  const fmt = (d, tz, f) => { const x = new Date(d.getTime() + 2 * 3600e3), p = n => String(n).padStart(2, '0'); const Y = x.getUTCFullYear(), M = p(x.getUTCMonth() + 1), D = p(x.getUTCDate()), h = p(x.getUTCHours()), m = p(x.getUTCMinutes()), s = p(x.getUTCSeconds()); return f.replace('yyyy', Y).replace('MM', M).replace('dd', D).replace('HH', h).replace('mm', m).replace('ss', s); };
  const ctx = {
    console, Date: FDate, JSON, Math, Number, String, Array, Object, RegExp, Error, isFinite, parseInt, parseFloat, encodeURIComponent, unescape,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({ getName: () => E.ssName || 'TEST', getSheetByName: n => E.sheets[n] || null, insertSheet: n => { if (E.sheets[n]) throw new Error('exists ' + n); if (!E.lockHeld && !E.allowUnlockedWrites) throw new Error('INSERT_WITHOUT_LOCK'); return E.insertSheet(n); }, getSpreadsheetTimeZone: () => 'Africa/Cairo', getSheets: () => Object.values(E.sheets) }),
      flush() {},
      getUi: () => ({ ButtonSet: { OK_CANCEL: 1 }, Button: { OK: 'OK' }, prompt: () => { const a = E.uiAnswers.shift(); return { getSelectedButton: () => a === null ? 'CANCEL' : 'OK', getResponseText: () => a }; }, alert() {}, createMenu: () => ({ addItem() { return this; }, addToUi() {} }) })
    },
    LockService: { getDocumentLock: () => lockObj, getScriptLock: () => ({ waitLock() { if (E.scriptLockHeld) throw new Error('SCRIPT_LOCK_NOT_REENTRANT'); E.scriptLockHeld = true; }, releaseLock() { E.scriptLockHeld = false; } }) },
    CacheService: { getScriptCache: () => cacheOf(E.cache) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => k in E.props ? E.props[k] : null, setProperty: (k, v) => { E.props[k] = String(v); }, deleteProperty: k => { delete E.props[k]; }, getProperties: () => Object.assign({}, E.props) }) },
    Session: { getActiveUser: () => ({ getEmail: () => E.emails.active }), getEffectiveUser: () => ({ getEmail: () => E.emails.effective }), getScriptTimeZone: () => 'Africa/Cairo' },
    Utilities: {
      getUuid: () => crypto.randomUUID(), formatDate: fmt, parseDate: (s) => new Date(s + 'T00:00:00Z'),
      DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' },
      Utilities_hmacCalls: 0,
      MacAlgorithm: { HMAC_SHA_256: 'hmac256' },
      computeHmacSignature: (alg, v, k) => { E.hmacCalls = (E.hmacCalls || 0) + 1; const tb = a => Buffer.from(a.map(x => (x + 256) % 256)); return Array.from(crypto.createHmac('sha256', tb(k)).update(tb(v)).digest()).map(b => b > 127 ? b - 256 : b); },
      computeDigest: (alg, s) => Array.from(crypto.createHash('sha256').update(s, 'utf8').digest()).map(b => b > 127 ? b - 256 : b)
    },
    Logger: { log(m) { if (E.logSink) E.logSink(m); } },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: s => ({ text: s, setMimeType() { return this; } }) },
    HtmlService: { createHtmlOutputFromFile: () => ({ setTitle() { return this; }, addMetaTag() { return this; } }) }
  };
  ctx.globalThis = ctx; if (process.env.BB_TEST_MODE) ctx.BB_TEST_MODE_ = true;
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(codePath, 'utf8'), ctx, { filename: codePath });
  return ctx;
}
module.exports = { makeEnv, load };
