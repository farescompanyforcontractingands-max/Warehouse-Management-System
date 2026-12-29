// مخازن بنبان: الربط بين البرنامج والشيت
// ملف واحد جاهز: لا تستخدميه مع Code.gs (استخدمي واحد بس)
var BB_SINGLE_ = true;
function doGet() {
  guardBundle_();
  var html = Utilities.newBlob(Utilities.base64Decode(PAGE_B64_.join(''))).getDataAsString('UTF-8');
  var endpoint = ScriptApp.getService().getUrl() || '';
  var configure = '<script>if(window.WPApi)window.WPApi.configure(' + JSON.stringify(endpoint) + ')</script>';
  html = html.replace('</head>', configure + '</head>');
  return HtmlService.createHtmlOutput(html)
    .setTitle('Warehouse Pro')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
// مخازن بنبان v15 (تحصين الخادم): كل الصلاحيات والتحقق من الخادم
// Transactions معادلات بتنسخ من App_Transactions، فالكتابة دايما في App_Transactions
// ملاحظة: كل الدوال اللي اسمها بشرطة سفلية (_) مش قابلة للاستدعاء من المتصفح. المدخل الوحيد: api() و login() و bootstrap()
var TX = 'Transactions', APP = 'App_Transactions', TX_FIRST = 7, APP_FIRST = 2, ROWS = 2000, ID_COL = 17; // Q
var F = ['date','type','item','wh','qty','ref','wsig','esig','recv','hand','cond','serial','loc','xref','notes']; // A..O
// أعمدة إضافية في App_Transactions (بعد Entered_By/Entered_At): توقيعات موثّقة + ربط الإلغاء
var C_WBY = 20, C_WAT = 21, C_WMT = 22, C_EBY = 23, C_EAT = 24, C_EMT = 25, C_VOID = 26; // T..Z
var LAST_COL = 26;
// حماية: لو الملفين Code.gs و Code_single.gs اتحطوا مع بعض، التطبيق يرفض يشتغل برسالة واضحة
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
  if (name === APP) {
    if (s.getMaxRows() < ROWS + APP_FIRST - 1) s.insertRowsAfter(s.getMaxRows(), ROWS + APP_FIRST - 1 - s.getMaxRows());
    if (s.getMaxColumns() < LAST_COL) s.insertColumnsAfter(s.getMaxColumns(), LAST_COL - s.getMaxColumns());
  }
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
// تاريخ yyyy-MM-dd صحيح فعلاً (مش 2026-02-31)
function validDate_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  if (!m) return false;
  var y = +m[1], mo = +m[2], d = +m[3], t = new Date(Date.UTC(y, mo - 1, d));
  return y >= 2000 && y <= 2100 && t.getUTCFullYear() === y && t.getUTCMonth() === mo - 1 && t.getUTCDate() === d;
}
function today_() { return Utilities.formatDate(new Date(), ss_().getSpreadsheetTimeZone() || Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'); }
function need_(v, label, max) {
  var s = str_(v);
  if (!s) throw new Error(label + ' مطلوب');
  if (s.length > max) throw new Error(label + ' أطول من المسموح (' + max + ' حرف)');
  return s;
}
function max_(v, label, max) {
  if (str_(v).length > max) throw new Error(label + ' أطول من المسموح (' + max + ' حرف)');
}
function posInt_(v, label, max) {
  var n = Number(v);
  if (!isFinite(n) || n <= 0 || n > max || Math.floor(n) !== n) throw new Error(label + ' لازم يكون عدد صحيح أكبر من صفر');
  return n;
}
var ID_RE_ = /^[A-Za-z0-9_-]{1,40}$/;
function norm_(s) { return str_(s).toLowerCase().replace(/[\s.\-_]+/g, ''); }

// ===== سجل التدقيق (إضافة فقط) =====
var AUD = 'App_Audit';
function textSheet_(name, header) {
  var s = ss_().getSheetByName(name);
  if (!s) {
    s = ss_().insertSheet(name);
    s.getRange(1, 1, 1, header.length).setValues([header]);
    s.getRange(1, 1, 1000, header.length).setNumberFormat('@');
    if (s.hideSheet) s.hideSheet();
  }
  return s;
}
function lastUsed_(s) {
  var n = s.getLastRow();
  if (n < 2) return 1;
  var ids = s.getRange(1, 1, n, 1).getValues();
  for (var i = n - 1; i >= 0; i--) if (ids[i][0] !== '') return i + 1;
  return 1;
}
function audit_(ctx, fn, target, action, before, after, reason) {
  if (LOCK_DEPTH_ === 0) return locked_(function () { audit_(ctx, fn, target, action, before, after, reason); });
  var s = textSheet_(AUD, ['ts', 'fn', 'target', 'action', 'before', 'after', 'by_uid', 'by_name', 'role', 'reason']);
  var cut = function (v) { return typeof v === 'string' ? v.slice(0, 20000) : JSON.stringify(v === undefined ? null : v).slice(0, 20000); };
  var row = lastUsed_(s) + 1;
  s.getRange(row, 1, 1, 10).setNumberFormat('@').setValues([[now_(), fn, safe_(str_(target)), action, safe_(cut(before)), safe_(cut(after)),
    safe_(ctx ? ctx.uid : ''), safe_(ctx ? ctx.name : ''), ctx ? ctx.role : '', safe_(str_(reason).slice(0, 300))]]);
}

// ===== المستخدمين والجلسات (من الخادم فقط؛ الأرقام السرية ما بتخرجش من Script Properties) =====
var ROLES_ = ['viewer', 'keeper', 'electrical', 'admin'];
var SESSION_TTL_ = 21600, LOCK_MAX_ = 5, LOCK_SECS_ = 600, PIN_ITER_ = 1500;
function props_() { return PropertiesService.getScriptProperties(); }
function uidList_() { try { return JSON.parse(props_().getProperty('BB_UIDS') || '[]'); } catch (e) { return []; } }
function getUser_(uid) {
  var raw = props_().getProperty('BB_U_' + uid);
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (e) { return null; }
}
function putUser_(u) {
  var list = uidList_();
  if (list.indexOf(u.uid) < 0) { list.push(u.uid); props_().setProperty('BB_UIDS', JSON.stringify(list)); }
  props_().setProperty('BB_U_' + u.uid, JSON.stringify(u));
}
function allUsers_() { return uidList_().map(getUser_).filter(function (u) { return !!u; }); }
function pubUser_(u) { return { uid: u.uid, name: u.name, role: u.role, recvName: u.recvName || '', active: u.active !== false }; }
function normPin_(p) {
  return String(p === undefined || p === null ? '' : p).replace(/[٠-٩۰-۹]/g, function (d) { var c = d.charCodeAt(0); return String(c > 1775 ? c - 1776 : c - 1632); });
}
function checkNewPin_(p) {
  if (!/^[0-9]{6,12}$/.test(p)) throw new Error('الرقم السري لازم يكون من 6 إلى 12 رقم');
}
function bytesHex_(b) { return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join(''); }
function sha_(s) { return bytesHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function hashV2_(pin, salt, iter) {
  var h = sha_(salt + ':' + pin);
  for (var i = 0; i < iter; i++) h = sha_(h + salt + pin);
  return h;
}
function randHex_(n) {
  var s = '';
  while (s.length < n) s += Utilities.getUuid().replace(/-/g, '');
  return s.slice(0, n);
}
function newCred_(pin) {
  var salt = randHex_(16);
  return { scheme: 'v2', salt: salt, iter: PIN_ITER_, h: hashV2_(pin, salt, PIN_ITER_) };
}
// الحسابات القديمة (من الواجهة v14) كانت بتتجزّأ بخوارزمية غير قياسية. بنتحقق منها مرة واحدة ثم نرقّيها
// نسخة حرفية من دالة الواجهة القديمة (غير قياسية عمداً للتوافق مع الأرقام السرية المحفوظة)
// UTF-8 يدوي (Apps Script V8 ما فيهوش TextEncoder). الحروف اليتيمة => U+FFFD زي TextEncoder
function utf8Bytes_(str) {
  var out = [], s = String(str);
  for (var i = 0; i < s.length; i++) {
    var c = s.charCodeAt(i);
    if (c >= 0xD800 && c <= 0xDBFF) {
      var d = i + 1 < s.length ? s.charCodeAt(i + 1) : 0;
      if (d >= 0xDC00 && d <= 0xDFFF) { c = 0x10000 + ((c - 0xD800) << 10) + (d - 0xDC00); i++; } else c = 0xFFFD;
    } else if (c >= 0xDC00 && c <= 0xDFFF) c = 0xFFFD;
    if (c < 0x80) out.push(c);
    else if (c < 0x800) out.push(0xC0 | (c >> 6), 0x80 | (c & 63));
    else if (c < 0x10000) out.push(0xE0 | (c >> 12), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
    else out.push(0xF0 | (c >> 18), 0x80 | ((c >> 12) & 63), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
  }
  return out;
}
function legacySha_(str){const K=[0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
  const b=utf8Bytes_(str),l=b.length*8;b.push(0x80);while(b.length%64!==56)b.push(0);for(let i=7;i>=0;i--)b.push(i>3?0:(l>>>(i*8))&255);
  let h=[0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19];const r=(x,n)=>(x>>>n)|(x<<(32-n));
  for(let o=0;o<b.length;o+=64){const w=[];for(let i=0;i<16;i++)w[i]=(b[o+4*i]<<24)|(b[o+4*i+1]<<16)|(b[o+4*i+2]<<8)|b[o+4*i+3];
    for(let i=16;i<64;i++){const s0=r(w[i-15],7)^r(w[i-15],18)^(w[i-15]>>>3),s1=r(w[i-2],17)^r(w[i-2],19)^(w[i-2]>>>10);w[i]=(w[i-16]+s0+w[i-7]+s1)|0}
    let[a,c,d,e,f,g,hh,j]=h;for(let i=0;i<64;i++){const S1=r(e,6)^r(e,11)^r(e,25),ch=(e&f)^(~e&g),t1=(j+S1+ch+K[i]+w[i])|0,S0=r(a,2)^r(a,13)^r(a,22),mj=(a&c)^(a&d)^(c&d),t2=(S0+mj)|0;j=hh;hh=g;g=f;f=e;e=(d+t1)|0;d=c;c=a;a=(t1+t2)|0}
    h=[h[0]+a|0,h[1]+c|0,h[2]+d|0,h[3]+e|0,h[4]+f|0,h[5]+g|0,h[6]+hh|0,h[7]+j|0]}
  return h.map(x=>(x>>>0).toString(16).padStart(8,'0')).join('')}

function verifyPin_(u, pin) {
  pin = normPin_(pin);
  if (!u.salt || !u.h) return false;
  if (u.scheme === 'v2') return hashV2_(pin, u.salt, u.iter || PIN_ITER_) === u.h;
  // حسابات مرحّلة من الواجهة القديمة: جرّب القياسي ثم القديم غير القياسي
  if (hashV2_(pin, u.salt, 3000) === u.h) return true;
  var h = legacySha_(u.salt + ':' + pin);
  for (var i = 0; i < 3000; i++) h = legacySha_(h + u.salt + pin);
  return h === u.h;
}
function failKey_(uid) { return 'BB_F_' + uid; }
function lockedOut_(uid) {
  var v = CacheService.getScriptCache().get(failKey_(uid));
  return (+v || 0) >= LOCK_MAX_;
}
function noteFail_(uid) {
  var c = CacheService.getScriptCache(), k = failKey_(uid);
  c.put(k, String((+c.get(k) || 0) + 1), LOCK_SECS_);
}
// يتحقق من رقم سري لمستخدم مع قفل المحاولات (يُستخدم في الدخول وفي اعتماد الكهرباء بالرقم السري)
function checkCred_(uid, pin) {
  uid = String(uid || '').toLowerCase();
  return locked_(function () {
    if (lockedOut_(uid)) throw new Error('LOCKED: المحاولات كتير. جرّبي بعد 10 دقائق');
    var u = /^[a-z0-9._-]{3,30}$/.test(uid) ? getUser_(uid) : null;
    var ok = !!u && u.active !== false && verifyPin_(u, pin);
    if (!ok) { noteFail_(uid); throw new Error('اسم المستخدم أو الرقم السري غلط'); }
    CacheService.getScriptCache().remove(failKey_(uid));
    if (u.scheme !== 'v2') {
      var c = newCred_(normPin_(pin));
      var f = getUser_(u.uid) || u; f.scheme = c.scheme; f.salt = c.salt; f.iter = c.iter; f.h = c.h; putUser_(f);
    }
    return getUser_(u.uid) || u;
  });
}
function login(uid, pin) {
  guardBundle_();
  var u = checkCred_(uid, pin);
  var token = randHex_(48);
  CacheService.getScriptCache().put('BB_S_' + token, JSON.stringify({ uid: u.uid, at: Date.now(), authVersion: u.authVersion || 1 }), SESSION_TTL_);
  audit_({ uid: u.uid, name: u.name, role: u.role }, 'login', u.uid, 'login', '', '', '');
  return { token: token, user: pubUser_(u), ttl: SESSION_TTL_ };
}
function logout_(ctx) { CacheService.getScriptCache().remove('BB_S_' + ctx.token); return true; }
function session_(token) {
  var raw = /^[a-f0-9]{48}$/.test(String(token || '')) ? CacheService.getScriptCache().get('BB_S_' + token) : null;
  if (!raw) throw new Error('AUTH: سجّلي الدخول من جديد');
  var s = JSON.parse(raw), u = getUser_(s.uid);
  if (!u || u.active === false) throw new Error('AUTH: الحساب غير مفعّل');
  if ((s.authVersion || 1) !== (u.authVersion || 1)) throw new Error('AUTH: تم تغيير بيانات الحساب. سجّل الدخول من جديد');
  return { uid: u.uid, name: u.name, role: u.role, recvName: u.recvName || '', token: token };
}
// معلومات عامة قبل الدخول (من غير أي بيانات تشغيل)
function bootstrap() {
  guardBundle_();
  var b = ss_().getSheetByName('App_Branding'), v = b ? b.getRange(1, 1, 1, 3).getValues()[0] : ['', '', ''];
  return { needsSetup: uidList_().length === 0, company: str_(v[0]), title: str_(v[1]), logo: str_(v[2]) };
}

// ===== إنشاء أول مدير (مرة واحدة فقط، من داخل الشيت/المحرر) =====
function createFirstAdmin_(name, uid, pin) { return locked_(function () { return createFirstAdminCore_(name, uid, pin); }); }
function createFirstAdminCore_(name, uid, pin) {
  var p = props_();
  if (p.getProperty('BB_ADMIN_SETUP') || uidList_().length) throw new Error('تم إنشاء المدير الأول من قبل. التأسيس مقفول.');
  uid = String(uid || '').toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(uid)) throw new Error('اسم المستخدم: حروف إنجليزية وأرقام فقط (3 إلى 30)');
  pin = normPin_(pin); checkNewPin_(pin); need_(name, 'الاسم', 60);
  var c = newCred_(pin);
  putUser_({ uid: uid, name: str_(name), role: 'admin', recvName: '', active: true, authVersion: 1, scheme: c.scheme, salt: c.salt, iter: c.iter, h: c.h, created: now_(), createdBy: 'setup' });
  p.setProperty('BB_ADMIN_SETUP', now_());
  audit_({ uid: uid, name: str_(name), role: 'admin' }, 'setupAdmin', uid, 'create-first-admin', '', { uid: uid }, '');
  return uid;
}
function ask_(ui, title, msg) {
  var r = ui.prompt(title, msg, ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) throw new Error('تم الإلغاء');
  return r.getResponseText();
}
function onOpen() {
  try { SpreadsheetApp.getUi().createMenu('Warehouse Pro').addItem('إنشاء المدير الأول (مرة واحدة)', 'setupAdmin').addItem('ترحيل مستخدمي النسخة القديمة', 'migrateLegacyUsers').addToUi(); } catch (e) {}
}
// الدوال دي ممكن تتنادى من المتصفح (google.script.run) فلازم نتأكد إن اللي بينفذ هو مالك/محرر الملف فعلاً
function editorOnly_() {
  var a = '', e = '';
  try { a = Session.getActiveUser().getEmail(); e = Session.getEffectiveUser().getEmail(); } catch (x) {}
  if (!a || a !== e) throw new Error('الأمر ده للمحرر فقط (من قائمة Warehouse Pro داخل الشيت أو من محرر Apps Script)');
}
function setupAdmin() {
  editorOnly_();
  var ui = SpreadsheetApp.getUi();
  var name = ask_(ui, 'المدير الأول', 'الاسم الكامل');
  var uid = ask_(ui, 'المدير الأول', 'اسم المستخدم (حروف إنجليزية وأرقام)');
  var pin = ask_(ui, 'المدير الأول', 'الرقم السري (6 إلى 12 رقم)');
  var pin2 = ask_(ui, 'المدير الأول', 'أعيدي كتابة الرقم السري');
  if (pin !== pin2) throw new Error('الرقمان غير متطابقين');
  createFirstAdmin_(name, uid, pin);
  ui.alert('تم إنشاء المدير الأول. الإنشاء بنفس الطريقة ده بقى مقفول.');
}
// طوارئ: إعادة تعيين رقم مدير موجود فقط (مش بتنشئ مدير جديد). تشتغل من المحرر لمن يملك الشيت
function resetAdminPin() {
  editorOnly_();
  var ui = SpreadsheetApp.getUi();
  var uid = ask_(ui, 'إعادة تعيين', 'اسم المدير').toLowerCase();
  var pin = normPin_(ask_(ui, 'إعادة تعيين', 'الرقم السري الجديد (6 إلى 12 رقم)'));
  resetAdminCore_(uid, pin);
  ui.alert('تم.');
}
function resetAdminCore_(uid, pin) { return locked_(function () { return resetAdminCore2_(uid, pin); }); }
function resetAdminCore2_(uid, pin) {
  var u = getUser_(uid);
  if (!u || u.role !== 'admin') throw new Error('مفيش مدير بالاسم ده');
  checkNewPin_(pin);
  var c = newCred_(pin);
  u.scheme = c.scheme; u.salt = c.salt; u.iter = c.iter; u.h = c.h; u.active = true; u.authVersion = (u.authVersion || 1) + 1; putUser_(u);
  CacheService.getScriptCache().remove(failKey_(uid));
  audit_({ uid: 'editor', name: 'script-editor', role: 'owner' }, 'resetAdminPin', uid, 'reset-admin-pin', '', '', '');
}
// ترحيل مستخدمي الواجهة القديمة (App_Branding!E1). مش بتحذف E1. المدير الأول المرحَّل بيقفل التأسيس
function migrateLegacyUsers() {
  editorOnly_();
  var b = ss_().getSheetByName('App_Branding');
  var list = [];
  try { list = JSON.parse(str_(b && b.getRange(1, 5).getValue()) || '[]'); } catch (e) {}
  return migrateCore_(list);
}
function migrateCore_(list) { return locked_(function () { return migrateCore2_(list); }); }
function migrateCore2_(list) {
  var done = [], hasAdmin = false;
  list.forEach(function (o) {
    if (!o || !o.name || !o.salt || !o.h || ROLES_.indexOf(o.role) < 0) return;
    var base = String(o.name).toLowerCase().replace(/[^a-z0-9]+/g, '').slice(0, 24) || 'user';
    var legacyKey = sha_(String(o.name) + '|' + o.role + '|' + o.salt + '|' + o.h);
    var existing = allUsers_().filter(function (u) { return u.legacyKey === legacyKey || (u.name === String(o.name).slice(0, 60) && u.role === o.role && u.salt === String(o.salt) && u.h === String(o.h)); })[0];
    if (existing) { done.push(existing.uid + ' (' + existing.role + ') - already migrated'); if (existing.role === 'admin') hasAdmin = true; return; }
    var uid = base, n = 1;
    while (getUser_(uid)) { n++; uid = (base + n).slice(0, 30); }
    if (uid.length < 3) uid = (uid + 'usr').slice(0, 30);
    putUser_({ uid: uid, name: String(o.name).slice(0, 60), role: o.role, recvName: '', active: true, authVersion: 1, legacyKey: legacyKey, scheme: 'legacy', salt: String(o.salt), h: String(o.h), created: now_(), createdBy: 'migrate' });
    if (o.role === 'admin') hasAdmin = true;
    done.push(uid + ' (' + o.role + ')');
  });
  if (hasAdmin) props_().setProperty('BB_ADMIN_SETUP', 'migrated ' + now_());
  audit_({ uid: 'editor', name: 'script-editor', role: 'owner' }, 'migrateLegacyUsers', '', 'migrate', '', done, '');
  return done;
}

// ===== إدارة المستخدمين (مدير فقط) =====
function listUsers_(ctx) { return allUsers_().map(pubUser_); }
function saveUser_(ctx, d) {
  if (!d || typeof d !== 'object') throw new Error('بيانات غير صالحة');
  var uid = String(d.uid || '').toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(uid)) throw new Error('اسم المستخدم: حروف إنجليزية وأرقام فقط (3 إلى 30)');
  if (ROLES_.indexOf(d.role) < 0) throw new Error('الصلاحية غير صحيحة');
  need_(d.name, 'الاسم', 60); max_(d.recvName, 'اسم الاستلام', 80);
  if (d.role === 'electrical' && !str_(d.recvName)) throw new Error('مستلم الكهرباء لازم له "اسم الاستلام" زي ما بيظهر في الحركات');
  return locked_(function () {
    var u = getUser_(uid), before = u ? pubUser_(u) : '';
    if (!u) {
      var pin = normPin_(d.pin); checkNewPin_(pin);
      var c = newCred_(pin);
      u = { uid: uid, scheme: c.scheme, salt: c.salt, iter: c.iter, h: c.h, created: now_(), createdBy: ctx.uid };
    } else if (u.role === 'admin' && d.role !== 'admin' && adminCount_() <= 1) throw new Error('مينفعش تشيلي آخر مدير');
    if (u.role !== d.role) u.authVersion = (u.authVersion || 1) + 1;
    u.name = str_(d.name); u.role = d.role; u.recvName = str_(d.recvName); if (u.active === undefined) u.active = true; if (!u.authVersion) u.authVersion = 1;
    putUser_(u);
    audit_(ctx, 'saveUser', uid, before ? 'update' : 'create', before, pubUser_(u), '');
    return listUsers_(ctx);
  });
}
function adminCount_() { return allUsers_().filter(function (u) { return u.role === 'admin' && u.active !== false; }).length; }
function setUserActive_(ctx, uid, active) {
  return locked_(function () {
    var u = getUser_(String(uid || '').toLowerCase());
    if (!u) throw new Error('المستخدم مش موجود');
    if (!active && u.role === 'admin' && adminCount_() <= 1) throw new Error('مينفعش توقفي آخر مدير');
    if (u.active !== !!active) u.authVersion = (u.authVersion || 1) + 1;
    u.active = !!active; if (!u.authVersion) u.authVersion = 1; putUser_(u);
    audit_(ctx, 'setUserActive', u.uid, active ? 'enable' : 'disable', '', '', '');
    return listUsers_(ctx);
  });
}
function resetUserPin_(ctx, uid, newPin) {
  return locked_(function () {
    var u = getUser_(String(uid || '').toLowerCase());
    if (!u) throw new Error('المستخدم مش موجود');
    var pin = normPin_(newPin); checkNewPin_(pin);
    var c = newCred_(pin); u.scheme = c.scheme; u.salt = c.salt; u.iter = c.iter; u.h = c.h; u.authVersion = (u.authVersion || 1) + 1; putUser_(u);
    CacheService.getScriptCache().remove(failKey_(u.uid));
    audit_(ctx, 'resetUserPin', u.uid, 'reset-pin', '', '', '');
    return true;
  });
}
function changeOwnPin_(ctx, oldPin, newPin) {
  return locked_(function () {
    var u = getUser_(ctx.uid);
    if (!u || !verifyPin_(u, oldPin)) { noteFail_(ctx.uid); throw new Error('الرقم السري الحالي غلط'); }
    var pin = normPin_(newPin); checkNewPin_(pin);
    var c = newCred_(pin), f = getUser_(ctx.uid);
    f.scheme = c.scheme; f.salt = c.salt; f.iter = c.iter; f.h = c.h; f.authVersion = (f.authVersion || 1) + 1; putUser_(f);
    audit_(ctx, 'changeOwnPin', u.uid, 'change-pin', '', '', '');
    return true;
  });
}

// ===== قراءة البيانات =====
function getData_(ctx) {
  var items = rows_('Items', 6, 13).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { id: id_(r[0]), code: str_(r[1]), name: str_(r[2]), unit: str_(r[3]), nu: str_(r[4]), locA: str_(r[5]), locB: str_(r[6]),
      min: r[7] === '' ? null : num_(r[7]), openA: num_(r[8]), openB: num_(r[12]) };
  });
  var tx = [];
  var appIds = sh_(APP).getRange(APP_FIRST, ID_COL, ROWS, 10).getValues();
  rows_(TX, TX_FIRST, 15).forEach(function (r, k) {
    if (r[0] === '' && r[2] === '') return;
    var t = {};
    F.forEach(function (f, i) { t[f] = str_(r[i]); });
    t.item = id_(r[2]); t.qty = num_(r[4]);
    var appId = k < ROWS ? str_(appIds[k][0]) : '';
    t.id = appId || 'row' + (TX_FIRST + k);
    t.sheet = !appId;
    t.at = k;
    if (appId) { t.by = str_(appIds[k][1]); t.ts = str_(appIds[k][2]); t.wby = str_(appIds[k][3]); t.wat = str_(appIds[k][4]); t.wmt = str_(appIds[k][5]); t.eby = str_(appIds[k][6]); t.eat = str_(appIds[k][7]); t.emt = str_(appIds[k][8]); t.voidLink = str_(appIds[k][9]); }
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
  if (cs && cs.getLastRow() > 1) cs.getRange(2, 1, cs.getLastRow() - 1, 9).getValues().forEach(function (r) {
    if (r[0] === '' || str_(r[8]) === 'VOID') return;
    var lines = [];
    try { lines = JSON.parse(r[6]); } catch (e) {}
    cust.push({ id: str_(r[0]), no: str_(r[1]), date: str_(r[2]), who: str_(r[3]), hand: str_(r[4]), notes: str_(r[5]), lines: lines });
  });
  var people = rows_('Settings', 5, 21).filter(function (r) { return /^(WH|RC)-/.test(str_(r[16])) && r[20] === 'Yes'; })
    .map(function (r) { return [str_(r[16]), str_(r[17]), str_(r[18]), str_(r[19])]; });
  var tools = [];
  rows_('Tools_Custody', 5, 16).forEach(function (r, k) {
    if (r[1] === '' && r[2] === '') return;
    tools.push({ id: 'tool' + (k + 5), status: str_(r[7]), code: str_(r[1]), name: str_(r[2]), serial: str_(r[3]), who: str_(r[4]), wh: str_(r[5]), date: str_(r[6]),
      ref: str_(r[10]), due: str_(r[13]), back: str_(r[14]) || (r[7] === 'Returned' ? str_(r[6]) : '') });
  });
  var b = ss_().getSheetByName('App_Branding');
  var bv = b ? b.getRange(1, 1, 1, 5).getValues()[0] : ['', '', '', '', ''];
  var company = str_(bv[0]) || str_(sh_('Settings').getRange(5, 2).getValue());
  if (ctx && ctx.role === 'electrical') {
    tx = tx.filter(function (t) { return norm_(t.recv) === norm_(ctx.recvName); });
    cust = cust.filter(function (c) { return norm_(c.who) === norm_(ctx.recvName); });
    tools = tools.filter(function (t) { return norm_(t.who) === norm_(ctx.recvName); });
    hist = []; past = [];
  } else if (ctx && ctx.role === 'viewer') { cust = []; }
  return { cust: cust, past: past, opening: opening, defmin: defmin === '' ? 5 : num_(defmin), openDate: /^\d{4}-\d{2}-\d{2}$/.test(openDate) ? openDate : '2026-11-30', tcat: readTcat_(), brand: { company: company, title: str_(bv[1]), logo: str_(bv[2]), prefs: str_(bv[3]), users: '' }, items: items, tx: tx, hist: hist, people: people, tools: tools, me: ctx ? { uid: ctx.uid, name: ctx.name, role: ctx.role, recvName: ctx.recvName } : null };
}


var LOCK_DEPTH_ = 0;
function locked_(fn) {
  if (LOCK_DEPTH_ > 0) return fn(); // الاستدعاء المتداخل بيستخدم نفس القفل (القفل مش reentrant في Apps Script)
  var lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  LOCK_DEPTH_ = 1;
  try { var r = fn(); SpreadsheetApp.flush(); return r; } finally { LOCK_DEPTH_ = 0; lock.releaseLock(); }
}
function txRow_(s, id) {
  var ids = s.getRange(APP_FIRST, ID_COL, ROWS, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return APP_FIRST + i;
  return 0;
}
// يلاقي الصف حسب id الحركة أو "rowN" (صف مكتوب مباشرة في Transactions ومتطابق مع App_Transactions)
function findTxRow_(s, id) {
  var row = txRow_(s, id);
  if (row) return row;
  var m = /^row(\d+)$/.exec(String(id));
  if (!m) return 0;
  var k = +m[1] - TX_FIRST;
  if (k < 0 || k >= ROWS) return 0;
  var cand = APP_FIRST + k;
  var a = s.getRange(cand, 1, 1, 15).getValues()[0].join('|'), b = sh_(TX).getRange(+m[1], 1, 1, 15).getValues()[0].join('|');
  return a === b && a.replace(/\|/g, '') !== '' ? cand : 0;
}
function writeTx_(ctx, s, row, t, sigs) {
  var values = F.map(function (f) {
    if (f === 'date') return date_(t.date);
    if (f === 'qty') return num_(t.qty);
    if (f === 'wsig') return sigs.w;
    if (f === 'esig') return sigs.e;
    return safe_(t[f]);
  });
  values.push('BENBAN|ITEM|' + t.item, safe_(t.id)); // P, Q
  s.getRange(row, 3).setNumberFormat('@');
  s.getRange(row, 6, 1, 10).setNumberFormat('@');
  var head = s.getRange(1, ID_COL + 1, 1, LAST_COL - ID_COL);
  if (s.getRange(1, ID_COL + 1).getValue() === '') head.setValues([['Entered_By', 'Entered_At', 'WSig_By', 'WSig_At', 'WSig_Method', 'ESig_By', 'ESig_At', 'ESig_Method', 'Void_Link']]);
  s.getRange(row, 1, 1, ID_COL).setValues([values]);
  s.getRange(row, ID_COL + 1, 1, 2).setValues([[safe_(ctx.name + ' (' + ctx.uid + ')'), now_().slice(0, 16)]]);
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
// كتابة ذرية: لو أي صف فشل، نمسح اللي اتكتب قبله ونرمي الخطأ
function writeAll_(ctx, s, rows, list, sigsOf) {
  var written = [];
  try {
    list.forEach(function (t, i) { written.push(rows[i]); writeTx_(ctx, s, rows[i], t, sigsOf(t)); });
  } catch (e) {
    written.forEach(function (r) { s.getRange(r, 1, 1, LAST_COL).clearContent(); });
    throw new Error('فشلت الكتابة ولم يتم تسجيل أي حركة: ' + (e && e.message || e));
  }
}

// ===== أرصدة =====
function itemsMap_() {
  var s = sh_('Items'), data = s.getRange(6, 1, Math.max(1, s.getLastRow() - 5), 16).getValues(), m = {};
  data.forEach(function (r) { if (r[0] !== '') m[id_(r[0])] = { A: num_(r[11]), B: num_(r[15]) }; });
  return m;
}
// Stock_Status: G تحت الفحص، I تحت الإصلاح، K التالف (معادلات الشيت)
function bucketsMap_() {
  var m = {};
  rows_('Stock_Status', 5, 11).forEach(function (r) { if (r[0] !== '') m[id_(r[0]) + '|' + str_(r[3])] = { insp: num_(r[6]), rep: num_(r[8]), dam: num_(r[10]) }; });
  return m;
}
var OUT_ = { 'Issue': 1, 'Transfer Out': 1, 'Stock Adjustment (-)': 1 };
// الصرف/التحويل الصادر/التسوية السالبة: لازم المجموع (لكل صنف+مخزن) لا يزيد عن المتاح. الدفعة كلها تتجمع قبل الكتابة
function checkStock_(fresh) {
  var items = itemsMap_(), need = {}, order = [];
  fresh.forEach(function (t) {
    if (!OUT_[t.type]) return;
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
// الإفراج من الفحص/الرجوع من الإصلاح/إعدام التالف: لا يزيد عن رصيد الحاوية نفسها (ولا يخلق كمية متاحة من لا شيء)
var BUCKET_OF_ = { 'Release from Inspection': 'insp', 'Return from Repair': 'rep', 'Damaged Disposal': 'dam' };
var BUCKET_NAME_ = { insp: 'تحت الفحص', rep: 'تحت الإصلاح', dam: 'التالف' };
function checkBuckets_(fresh) {
  var b = bucketsMap_(), need = {}, order = [];
  fresh.forEach(function (t) {
    var bk = BUCKET_OF_[t.type];
    if (!bk) return;
    var k = id_(t.item) + '|' + t.wh + '|' + bk;
    if (!(k in need)) { need[k] = 0; order.push(k); }
    need[k] += num_(t.qty);
  });
  order.forEach(function (k) {
    var p = k.split('|'), cur = b[p[0] + '|' + p[1]];
    var have = cur ? cur[p[2]] : 0;
    if (need[k] > have) throw new Error('كمية ' + BUCKET_NAME_[p[2]] + ' للصنف ' + p[0] + ' في ' + p[1] + ' هي ' + have + ' والمطلوب ' + need[k]);
  });
}
// يمنع الجرد على رصيد اتغير
function checkCount_(e) {
  var s = sh_('Items'), data = s.getRange(6, 1, s.getLastRow() - 5, 16).getValues();
  for (var i = 0; i < data.length; i++) if (id_(data[i][0]) === e.item) {
    var have = num_(data[i][e.wh === 'ABESO' ? 11 : 15]);
    if (have !== num_(e.sys)) throw new Error('الرصيد اتغير وأنت بتجرد (بقى ' + have + '). حدّث الصفحة وأعد العد');
  }
}

// ===== الحركات =====
var NEED_REF_ = { 'Issue': 1, 'Transfer Out': 1, 'Transfer In': 1 };
var NEED_SIGN_ = { 'Issue': 1, 'Transfer Out': 1 };
function validateTx_(t, items) {
  if (!t || typeof t !== 'object') throw new Error('بيانات الحركة غير صالحة');
  if (!ID_RE_.test(str_(t.id))) throw new Error('رقم الحركة غير صالح');
  if (!(num_(t.qty) > 0) || num_(t.qty) > 1000000) throw new Error('الكمية لازم تكون أكبر من صفر');
  if (!/^[A-Za-z][A-Za-z ()+\-\/]*$/.test(String(t.type)) || String(t.type).length > 40) throw new Error('نوع الحركة غير صحيح');
  if (['ABESO', 'AESO'].indexOf(t.wh) < 0 && !/^Damaged|^Return for|^Damaged Disposal/.test(String(t.type))) throw new Error('المخزن غير صحيح');
  if (t.wh && ['ABESO', 'AESO'].indexOf(t.wh) < 0) throw new Error('المخزن غير صحيح');
  if (!items[id_(t.item)]) throw new Error('رقم صنف غير معروف: ' + str_(t.item).slice(0, 20));
  if (!validDate_(t.date)) throw new Error('تاريخ الحركة غير صحيح');
  need_(t.recv, 'المستلم', 80);
  need_(t.hand, 'المُسلِّم', 80);
  if (NEED_REF_[t.type]) need_(t.ref, 'رقم الإذن / Ref N.', 40); else max_(t.ref, 'رقم الإذن', 40);
  max_(t.serial, 'الرقم التسلسلي', 60); max_(t.loc, 'الموقع', 120); max_(t.notes, 'الملاحظات', 500);
  max_(t.cond, 'الحالة', 60); max_(t.xref, 'مرجع التحويل', 60);
}
// التحويل: ساقان (صادر + وارد) بنفس الصنف والكمية والمرجع، من مخزن لمخزن مختلف. مفيش ساق لوحدها
function checkTransfers_(list) {
  var outs = list.filter(function (t) { return t.type === 'Transfer Out'; }), ins = list.filter(function (t) { return t.type === 'Transfer In'; });
  if (outs.length !== ins.length) throw new Error('التحويل لازم يتسجل صادر ووارد مع بعض');
  outs.forEach(function (o) {
    need_(o.xref, 'مرجع التحويل', 60);
    var m = ins.filter(function (i) { return i.xref === o.xref; });
    if (m.length !== 1) throw new Error('التحويل ' + o.xref + ' مفيش له ساق وارد واحدة مطابقة');
    var i = m[0];
    if (id_(i.item) !== id_(o.item) || num_(i.qty) !== num_(o.qty) || str_(i.ref).toUpperCase() !== str_(o.ref).toUpperCase()) throw new Error('ساقا التحويل لازم يتطابقوا في الصنف والكمية والرقم');
    if (i.wh === o.wh || ['ABESO', 'AESO'].indexOf(i.wh) < 0 || ['ABESO', 'AESO'].indexOf(o.wh) < 0) throw new Error('التحويل لازم يكون بين ABESO و AESO');
  });
}
// منع تكرار نفس (Ref + النوع + الصنف + المخزن + السيريال). الصرف والمرتجع على نفس الـ Ref مسموحين (نوع مختلف)
function dupKey_(ref, type, item, wh, serial) { return [str_(ref).toUpperCase(), str_(type), id_(item), str_(wh), str_(serial)].join('|'); }
function checkDup_(fresh) {
  var seen = {}, meta = sh_(APP).getRange(APP_FIRST, ID_COL, ROWS, 10).getValues();
  rows_(TX, TX_FIRST, 15).forEach(function (r, k) {
    var voidLink = k < meta.length ? str_(meta[k][9]) : '';
    if (/^VOIDED_BY:/.test(voidLink) || /^VOID_OF:/.test(voidLink)) return;
    if (str_(r[5]) !== '') seen[dupKey_(r[5], r[1], r[2], r[3], r[11])] = 1;
  });
  fresh.forEach(function (t) {
    if (str_(t.ref) === '' || /^VOID:/.test(str_(t.xref))) return;
    var k = dupKey_(t.ref, t.type, t.item, t.wh, t.serial);
    if (seen[k]) throw new Error('الحركة دي متسجلة قبل كده (نفس Ref N. والنوع والصنف والمخزن): ' + str_(t.ref));
    seen[k] = 1;
  });
}
function sigsOf_(t) { return NEED_SIGN_[t.type] ? { w: 'No - لا', e: 'No - لا' } : { w: 'Yes - نعم', e: 'Yes - نعم' }; }
function saveTx_(ctx, list, expect) {
  if (!Array.isArray(list) || !list.length || list.length > 20) throw new Error('بيانات الحركات غير صالحة');
  var items = itemsMap_();
  list.forEach(function (t) { validateTx_(t, items); });
  var ids = {};
  list.forEach(function (t) { if (ids[t.id]) throw new Error('رقم حركة مكرر في نفس الطلب'); ids[t.id] = 1; });
  checkTransfers_(list);
  return locked_(function () {
    var s = sh_(APP);
    var fresh = list.filter(function (t) { return !txRow_(s, t.id); }); // إعادة الإرسال بنفس الرقم = تجاهل
    if (!fresh.length) return;
    if (fresh.length !== list.length) throw new Error('جزء من الحركات متسجل قبل كده. حدّثي الصفحة');
    if (expect) checkCount_(expect);
    checkStock_(fresh);
    checkBuckets_(fresh);
    checkDup_(fresh);
    var rows = freeRows_(s, fresh.length);
    writeAll_(ctx, s, rows, fresh, sigsOf_);
    fresh.forEach(function (t) { audit_(ctx, 'saveTx', t.id, 'create', '', { type: t.type, item: t.item, wh: t.wh, qty: t.qty, ref: t.ref, date: t.date }, ''); });
  });
}

// ===== التوقيع (مستقل لكل طرف) =====
function sigRows_(s, ids) {
  if (!Array.isArray(ids) || !ids.length || ids.length > 4) throw new Error('بيانات التوقيع غير صالحة');
  return ids.map(function (id) {
    var row = txRow_(s, id);
    if (!row) throw new Error('الحركة دي اتلغت أو مش موجودة');
    var v = s.getRange(row, 1, 1, LAST_COL).getValues()[0];
    if (!NEED_SIGN_[str_(v[1])]) throw new Error('الحركة دي مش محتاجة توقيع');
    if (str_(v[C_VOID - 1])) throw new Error('الحركة دي ملغاة');
    return { id: id, row: row, v: v };
  });
}
function signWarehouse_(ctx, ids) {
  return locked_(function () {
    var s = sh_(APP);
    sigRows_(s, ids).forEach(function (r) {
      if (/^Yes/.test(str_(r.v[6]))) throw new Error('توقيع المخزن موجود قبل كده');
      s.getRange(r.row, 7).setValue('Yes - نعم');
      s.getRange(r.row, C_WBY, 1, 3).setValues([[safe_(ctx.name + ' (' + ctx.uid + ')'), now_().slice(0, 16), 'session']]);
      audit_(ctx, 'signWarehouse', r.id, 'sign-warehouse', '', { by: ctx.uid }, '');
    });
  });
}
function recvMatches_(tx, user) {
  return !!str_(user.recvName) && norm_(tx[8]) === norm_(user.recvName);
}
function signElectricalCore_(ctx, ids, signer, method) {
  return locked_(function () {
    var s = sh_(APP);
    sigRows_(s, ids).forEach(function (r) {
      if (/^Yes/.test(str_(r.v[7]))) throw new Error('توقيع الكهرباء موجود قبل كده');
      if (!recvMatches_(r.v, signer)) throw new Error('الحركة دي مش باسم ' + signer.name);
      s.getRange(r.row, 8).setValue('Yes - نعم');
      s.getRange(r.row, C_EBY, 1, 3).setValues([[safe_(signer.name + ' (' + signer.uid + ')'), now_().slice(0, 16), method]]);
      audit_(ctx, 'signElectrical', r.id, 'sign-electrical', '', { signer: signer.uid, method: method }, '');
    });
  });
}
// 1) المستلم نفسه بعد تسجيل دخوله على جهازه
function signElectrical_(ctx, ids) {
  return signElectricalCore_(ctx, ids, ctx, 'self-login');
}
// 2) على جهاز أمين المخزن: لازم اسم مستخدم + رقم سري خاصين بالمستلم (تحقق مستقل، بنفس قفل المحاولات)
function signElectricalByPin_(ctx, ids, uid, pin) {
  var signer = checkCred_(uid, pin);
  if (signer.role !== 'electrical') throw new Error('الحساب ده مش مستلم كهرباء');
  if (signer.uid === ctx.uid) throw new Error('مينفعش');
  return signElectricalCore_(ctx, ids, signer, 'pin-on-device:' + ctx.uid);
}

// ===== التعديل (من غير التوقيعات) =====
function updateTx_(ctx, ids, p) {
  if (!Array.isArray(ids) || !ids.length || ids.length > 4 || !p || typeof p !== 'object') throw new Error('بيانات التعديل غير صالحة');
  ids.forEach(function (id) { if (!/^(row\d{1,5}|[A-Za-z0-9_-]{1,40})$/.test(String(id))) throw new Error('رقم حركة غير صالح'); });
  if (p.date !== undefined && p.date !== '' && !validDate_(p.date)) throw new Error('تاريخ غير صحيح');
  [['ref', 'رقم الإذن', 40], ['recv', 'المستلم', 80], ['hand', 'المُسلِّم', 80], ['serial', 'الرقم التسلسلي', 60], ['loc', 'الموقع', 120], ['notes', 'الملاحظات', 500]].forEach(function (c) {
    if (typeof p[c[0]] === 'string') max_(p[c[0]], c[1], c[2]);
  });
  return locked_(function () {
    var s = sh_(APP), rows = [];
    ids.forEach(function (id) {
      var row = findTxRow_(s, id);
      if (!row) throw new Error('الحركة دي مكتوبة مباشرة في تاب Transactions أو اتلغت. عدّليها من الشيت نفسه.');
      rows.push(row);
    });
    rows.forEach(function (row, i) {
      var cur = s.getRange(row, 1, 1, LAST_COL).getValues()[0];
      if (str_(cur[C_VOID - 1])) throw new Error('الحركة دي ملغاة');
      var signed = NEED_SIGN_[str_(cur[1])] && (/^Yes/.test(str_(cur[6])) || /^Yes/.test(str_(cur[7])));
      var protectedFields = { date: 0, ref: 5, recv: 8, hand: 9, serial: 11, loc: 12, notes: 14 };
      if (signed && Object.keys(protectedFields).some(function (k) { return p[k] !== undefined && String(p[k]) !== str_(cur[protectedFields[k]]); }))
        throw new Error('الحركة موقّعة: لا يمكن تعديل بياناتها بعد التوقيع. ألغِها بحركة عكسية وسجّل حركة جديدة');
      var before = cur.slice(0, 15).map(str_);
      if (p.date) s.getRange(row, 1).setValue(date_(p.date));
      if (i === 0 && ['ABESO', 'AESO'].indexOf(p.wh) >= 0 && str_(cur[3]) === '') s.getRange(row, 4).setValue(p.wh);
      [['ref', 6], ['recv', 9], ['hand', 10], ['serial', 12], ['loc', 13], ['notes', 15]].forEach(function (c) {
        if (typeof p[c[0]] === 'string') s.getRange(row, c[1]).setNumberFormat('@').setValue(safe_(p[c[0]]));
      });
      audit_(ctx, 'updateTx', str_(cur[ID_COL - 1]) || ('row' + row), 'update', before, s.getRange(row, 1, 1, 15).getValues()[0].map(str_), '');
    });
    return true;
  });
}

// ===== الإلغاء بحركة عكسية (بدل الحذف) =====
var REV_ = { 'Issue': 'Return to Stock', 'Receipt': 'Stock Adjustment (-)', 'Shipment Receipt': 'Stock Adjustment (-)', 'Return to Stock': 'Stock Adjustment (-)',
  'Stock Adjustment (+)': 'Stock Adjustment (-)', 'Stock Adjustment (-)': 'Stock Adjustment (+)', 'Transfer Out': 'Transfer In', 'Transfer In': 'Transfer Out' };
function rowObj_(v) {
  var t = {}; F.forEach(function (f, i) { t[f] = str_(v[i]); });
  t.item = id_(v[2]); t.qty = num_(v[4]); t.id = str_(v[ID_COL - 1]); t.voidLink = str_(v[C_VOID - 1]);
  return t;
}
function voidTx_(ctx, id, reason) {
  if (!ID_RE_.test(str_(id))) throw new Error('رقم حركة غير صالح');
  var why = need_(reason, 'سبب الإلغاء', 300);
  if (why.length < 3) throw new Error('سبب الإلغاء لازم يكون واضح');
  return locked_(function () {
    var s = sh_(APP), row = txRow_(s, id);
    if (!row) throw new Error('الحركة مش موجودة');
    var orig = [rowObj_(s.getRange(row, 1, 1, LAST_COL).getValues()[0])], origRows = [row];
    var o = orig[0];
    if (/^VOID/.test(o.xref) || /^VOID_OF/.test(o.voidLink)) throw new Error('دي حركة عكسية أصلاً. مينفعش تتلغي');
    if (o.voidLink) throw new Error('الحركة دي ملغاة قبل كده');
    if (!REV_[o.type]) throw new Error('نوع الحركة (' + o.type + ') مش بيتلغي تلقائياً في الإصدار ده. التالف والفحص والإصلاح بتتصحح بحركة يدوية بموافقة المدير');
    if (o.type === 'Transfer Out' || o.type === 'Transfer In') {
      if (!o.xref) throw new Error('تحويل بدون مرجع');
      var all = s.getRange(APP_FIRST, 1, ROWS, LAST_COL).getValues(), other = null;
      all.forEach(function (v, i) {
        if (APP_FIRST + i === row) return;
        if (str_(v[13]) === o.xref && str_(v[ID_COL - 1]) && /^Transfer (In|Out)$/.test(str_(v[1])) && str_(v[1]) !== o.type) { other = rowObj_(v); origRows.push(APP_FIRST + i); }
      });
      if (!other) throw new Error('ساق التحويل المقابلة مش موجودة');
      if (other.voidLink) throw new Error('التحويل ملغي قبل كده');
      orig.push(other);
    }
    var revId = 'v' + randHex_(12), revs = orig.map(function (x, i) {
      return { id: revId + (orig.length > 1 ? String.fromCharCode(97 + i) : ''), date: today_(), type: REV_[x.type], item: x.item, wh: x.wh, qty: x.qty, ref: x.ref,
        recv: x.recv, hand: x.hand, cond: x.cond, serial: x.serial, loc: x.loc, xref: 'VOID:' + (x.xref || x.id), notes: ('إلغاء ' + x.id + ': ' + why).slice(0, 500) };
    });
    var fresh = revs;
    checkStock_(fresh);
    var rows = freeRows_(s, fresh.length);
    writeAll_(ctx, s, rows, fresh, function () { return { w: 'Yes - نعم', e: 'Yes - نعم' }; });
    rows.forEach(function (r, i) { s.getRange(r, C_VOID).setValue('VOID_OF:' + orig[i].id); });
    origRows.forEach(function (r, i) { s.getRange(r, C_VOID).setValue('VOIDED_BY:' + revs[i].id); });
    audit_(ctx, 'voidTx', id, 'void', orig, revs.map(function (x) { return { id: x.id, type: x.type, qty: x.qty, wh: x.wh }; }), why);
    return true;
  });
}

// ===== الأصناف والهوية البصرية =====
function saveItem_(ctx, p) {
  if (!p || (!ID_RE_.test(str_(p.id)) && !/^\d{1,10}$/.test(str_(p.id)))) throw new Error('رقم الصنف غير صالح');
  max_(p.code, 'الكود', 60); max_(p.name, 'اسم الصنف', 200); max_(p.unit, 'الوحدة', 30); max_(p.locA, 'موقع AESO', 120); max_(p.locB, 'موقع ABESO', 120);
  if (p.min !== null && p.min !== undefined && p.min !== '' && !(num_(p.min) >= 0 && num_(p.min) <= 1000000)) throw new Error('الحد الأدنى غير صحيح');
  if (!str_(p.name)) throw new Error('اسم الصنف مطلوب');
  return locked_(function () {
    var s = sh_('Items');
    var ids = s.getRange(6, 1, s.getLastRow() - 5, 1).getValues();
    for (var i = 0; i < ids.length; i++) if (id_(ids[i][0]) === id_(p.id)) {
      audit_(ctx, 'saveItem', p.id, 'update', s.getRange(6 + i, 2, 1, 7).getValues()[0].map(str_), { code: p.code, name: p.name, unit: p.unit, locA: p.locA, locB: p.locB, min: p.min }, '');
      s.getRange(6 + i, 2, 1, 3).setValues([[safe_(p.code), safe_(p.name), safe_(p.unit)]]);
      s.getRange(6 + i, 6, 1, 3).setValues([[safe_(p.locA), safe_(p.locB), p.min === null || p.min === '' ? '' : num_(p.min)]]);
      return;
    }
    throw new Error('أضف الصنف الجديد من الشيت نفسه');
  });
}
function saveBrand_(ctx, d) {
  if (!d || typeof d !== 'object') throw new Error('بيانات غير صالحة');
  return locked_(function () {
    var s = ss_().getSheetByName('App_Branding') || ss_().insertSheet('App_Branding');
    var logo = /^data:image\/png;base64,/.test(d.logo || '') && d.logo.length <= 49000 ? d.logo : '';
    audit_(ctx, 'saveBrand', 'brand', 'update', '', { company: d.company, title: d.title }, '');
    s.getRange(1, 1, 1, 3).setValues([[safe_(str_(d.company).slice(0, 120)), safe_(str_(d.title).slice(0, 120)), logo]]);
    if (typeof d.prefs === 'string') s.getRange(1, 4).setValue(safe_(d.prefs.slice(0, 45000)));
    // العمود E (المستخدمين القدام) الواجهة ما بتكتبش فيه تاني
  });
}

// ===== سندات العهدة والصور =====
var CU = 'App_Custody', CP = 'App_CustodyPhotos';
var PHOTO_RE = /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/;
function findRow_(s, id) {
  var n = s.getLastRow();
  if (n < 2) return 0;
  var ids = s.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return 2 + i;
  return 0;
}
function saveCust_(ctx, d) {
  if (!d || typeof d !== 'object' || !ID_RE_.test(str_(d.id))) throw new Error('رقم سند غير صالح');
  need_(d.who, 'المستلم', 80); need_(d.hand, 'المُسلِّم', 80); max_(d.no, 'رقم السند', 40); max_(d.notes, 'الملاحظات', 500);
  if (!validDate_(d.date)) throw new Error('تاريخ السند غير صحيح');
  if (!Array.isArray(d.lines) || !d.lines.length || d.lines.length > 60) throw new Error('السند لازم يكون فيه من 1 إلى 60 بند');
  d.lines.forEach(function (l) {
    need_(l.name, 'اسم الأداة', 120); max_(l.code, 'الكود', 40); max_(l.serial, 'الرقم التسلسلي', 60); max_(l.cond, 'الحالة', 60);
    if (!(Number(l.qty) > 0) || Number(l.qty) > 100000) throw new Error('كمية البند لازم تكون أكبر من صفر');
    if (l.photo && !ID_RE_.test(str_(l.photo))) throw new Error('رقم صورة غير صالح');
    if (l.back && !validDate_(l.back)) throw new Error('تاريخ الإرجاع غير صحيح');
  });
  return locked_(function () {
    var s = textSheet_(CU, ['id', 'no', 'date', 'who', 'hand', 'notes', 'lines', 'saved', 'status', 'void_reason', 'void_by', 'void_at']);
    var lines = d.lines.map(function (l) {
      return { name: str_(l.name), code: str_(l.code), serial: str_(l.serial), qty: Number(l.qty), cond: str_(l.cond), photo: str_(l.photo), back: str_(l.back) };
    });
    var json = JSON.stringify(lines);
    if (json.length > 45000) throw new Error('السند كبير. قسّمه على سندين');
    var ex = findRow_(s, d.id), row = ex || lastUsed_(s) + 1;
    if (ex && str_(s.getRange(ex, 9).getValue()) === 'VOID') throw new Error('السند ملغي');
    audit_(ctx, 'saveCust', d.id, ex ? 'update' : 'create', ex ? s.getRange(row, 1, 1, 7).getValues()[0].map(str_) : '', { no: d.no, who: d.who, hand: d.hand, lines: lines.length }, '');
    s.getRange(row, 1, 1, 8).setNumberFormat('@').setValues([[d.id, safe_(str_(d.no)), str_(d.date), safe_(str_(d.who)), safe_(str_(d.hand)), safe_(str_(d.notes)), json, new Date().toISOString()]]);
  });
}
function voidCust_(ctx, id, reason) {
  if (!ID_RE_.test(str_(id))) throw new Error('رقم سند غير صالح');
  var why = need_(reason, 'سبب الإلغاء', 300);
  return locked_(function () {
    var s = ss_().getSheetByName(CU), row = s ? findRow_(s, id) : 0;
    if (!row) throw new Error('السند مش موجود');
    if (str_(s.getRange(row, 9).getValue()) === 'VOID') throw new Error('السند ملغي قبل كده');
    audit_(ctx, 'voidCust', id, 'void', s.getRange(row, 1, 1, 7).getValues()[0].map(str_), '', why);
    s.getRange(row, 9, 1, 4).setNumberFormat('@').setValues([['VOID', safe_(why), safe_(ctx.name + ' (' + ctx.uid + ')'), now_()]]);
  });
}
function savePhoto_(ctx, id, data) {
  if (!ID_RE_.test(str_(id)) || !PHOTO_RE.test(String(data)) || String(data).length > 49000) throw new Error('صورة غير صالحة');
  return locked_(function () {
    var s = textSheet_(CP, ['id', 'data']);
    var row = findRow_(s, id) || lastUsed_(s) + 1;
    s.getRange(row, 1, 1, 2).setNumberFormat('@').setValues([[id, data]]);
    return true;
  });
}
function getPhotos_(ctx, ids) {
  var out = {}, s = ss_().getSheetByName(CP), allowed = null;
  if (!Array.isArray(ids) || ids.length > 200 || !s || s.getLastRow() < 2) return out;
  if (ctx.role === 'electrical') {
    allowed = {};
    var c = ss_().getSheetByName(CU);
    if (c && c.getLastRow() > 1) c.getRange(2, 1, c.getLastRow() - 1, 7).getValues().forEach(function (r) {
      if (norm_(r[3]) !== norm_(ctx.recvName)) return;
      var lines = []; try { lines = JSON.parse(str_(r[6]) || '[]'); } catch (e) {}
      lines.forEach(function (line) { if (line.photo) allowed[str_(line.photo)] = 1; });
    });
  }
  s.getRange(2, 1, s.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (ids.indexOf(String(r[0])) >= 0 && (!allowed || allowed[String(r[0])]) && PHOTO_RE.test(String(r[1]))) out[r[0]] = r[1];
  });
  return out;
}

// ===== العهدة (Tools_Custody) + دفتر أحداث إضافة فقط (App_CustodyLedger) =====
var LED = 'App_CustodyLedger', LEDH_ = ['ts', 'ev', 'tool', 'type', 'from', 'to', 'wh', 'ref', 'reason', 'by_uid', 'by_name', 'link', 'json'];
function ledger_(ctx, type, tool, o) {
  o = o || {};
  var s = textSheet_(LED, LEDH_), ev = 'ce' + randHex_(12), row = lastUsed_(s) + 1;
  s.getRange(row, 1, 1, 13).setNumberFormat('@').setValues([[now_(), ev, tool, type, safe_(str_(o.from)), safe_(str_(o.to)), str_(o.wh), safe_(str_(o.ref)), safe_(str_(o.reason).slice(0, 300)), ctx.uid, safe_(ctx.name), str_(o.link), safe_(JSON.stringify(o.json || {}).slice(0, 4000))]]);
  return ev;
}
function toolRow_(s, id) {
  var m = /^tool(\d+)$/.exec(str_(id));
  if (!m) throw new Error('رقم عهدة غير صالح');
  var r = +m[1];
  if (r < 5 || r > s.getLastRow()) throw new Error('العهدة غير موجودة');
  return r;
}
function toolInfo_(s, r) {
  var v = s.getRange(r, 1, 1, 16).getValues()[0];
  return { code: str_(v[1]), name: str_(v[2]), serial: str_(v[3]), who: str_(v[4]), wh: str_(v[5]), status: str_(v[7]) || 'Active', ref: str_(v[10]) };
}
function activeTool_(s, id) {
  var r = toolRow_(s, id), t = toolInfo_(s, r);
  if (t.status !== 'Active') throw new Error('العهدة مش نشطة (' + t.status + ')');
  return { r: r, t: t };
}
function appendNote_(s, r, text) {
  var cur = str_(s.getRange(r, 10).getValue());
  s.getRange(r, 10).setValue(safe_((cur ? cur + ' | ' : '') + text).slice(0, 500));
}
function newToolRow_(s) {
  var used = rows_('Tools_Custody', 5, 3), row = 5;
  for (var i = used.length - 1; i >= 0; i--) if (used[i][1] !== '' || used[i][2] !== '') { row = 6 + i; break; }
  return row;
}
function issueCore_(ctx, t) {
  need_(t.name, 'اسم الأداة', 120); need_(t.who, 'المستلم', 80); max_(t.code, 'كود الأداة', 40); max_(t.serial, 'الرقم التسلسلي', 60); need_(t.ref, 'رقم إذن العهدة', 40);
  if (['ABESO', 'AESO'].indexOf(t.wh) < 0) throw new Error('المخزن غير صحيح');
  if (!validDate_(t.date)) throw new Error('تاريخ التسليم غير صحيح');
  if (t.due && !validDate_(t.due)) throw new Error('تاريخ الاستحقاق غير صحيح');
  var s = sh_('Tools_Custody'), row = newToolRow_(s);
  s.getRange(row, 1, 1, 8).setValues([[row - 4, safe_(t.code), safe_(t.name), safe_(t.serial), safe_(t.who), t.wh, date_(t.date), 'Active']]);
  s.getRange(row, 11).setValue(safe_(t.ref));
  s.getRange(row, 14).setValue(t.due ? date_(t.due) : '');
  ledger_(ctx, 'issue', 'tool' + row, { to: t.who, wh: t.wh, ref: t.ref, json: { code: t.code, name: t.name, serial: t.serial } });
  audit_(ctx, 'saveTool', 'tool' + row, 'create', '', { code: t.code, name: t.name, who: t.who, wh: t.wh, date: t.date, ref: t.ref }, '');
  return row;
}
function returnCore_(ctx, t) {
  if (!validDate_(t.back)) throw new Error('تاريخ الاستلام غير صحيح');
  var s = sh_('Tools_Custody'), a = activeTool_(s, t.id);
  if (a.t.name !== str_(t.name)) throw new Error('الشيت اتغير، حدّث الصفحة وحاول تاني');
  audit_(ctx, 'saveTool', t.id, 'return', s.getRange(a.r, 1, 1, 16).getValues()[0].map(str_), { back: t.back }, '');
  s.getRange(a.r, 8).setValue('Returned');
  s.getRange(a.r, 15).setValue(date_(t.back));
  ledger_(ctx, 'return', t.id, { from: a.t.who, wh: a.t.wh, ref: a.t.ref, json: { back: t.back } });
}
function saveTool_(ctx, t) {
  if (!t || typeof t !== 'object') throw new Error('بيانات العهدة غير صالحة');
  return locked_(function () { if (/^tool\d+$/.test(str_(t.id))) returnCore_(ctx, t); else issueCore_(ctx, t); });
}
function transferCore_(ctx, d, link) {
  var to = need_(d.to, 'المستلم الجديد', 80), why = need_(d.reason, 'سبب النقل', 300);
  if (why.length < 3) throw new Error('سبب النقل لازم يكون واضح');
  if (!validDate_(d.date)) throw new Error('تاريخ النقل غير صحيح');
  max_(d.ref, 'رقم الإذن', 40);
  var s = sh_('Tools_Custody'), a = activeTool_(s, d.id);
  if (norm_(a.t.who) === norm_(to)) throw new Error('المستلم الجديد هو نفس الحائز الحالي');
  var row = newToolRow_(s);
  s.getRange(row, 1, 1, 8).setValues([[row - 4, safe_(a.t.code), safe_(a.t.name), safe_(a.t.serial), safe_(to), a.t.wh, date_(d.date), 'Active']]);
  s.getRange(row, 11).setValue(safe_(str_(d.ref) || a.t.ref));
  appendNote_(s, row, 'نقل من ' + a.t.who + ' (' + d.id + ')');
  s.getRange(a.r, 8).setValue('Transferred');
  s.getRange(a.r, 15).setValue(date_(d.date));
  s.getRange(a.r, 16).setValue(safe_('نقل إلى ' + to));
  var ev = ledger_(ctx, 'transfer', d.id, { from: a.t.who, to: to, wh: a.t.wh, ref: d.ref, reason: why, link: link || '', json: { newTool: 'tool' + row } });
  audit_(ctx, 'transferTool', d.id, 'transfer', { who: a.t.who }, { to: to, newTool: 'tool' + row }, why);
  return { ev: ev, newTool: 'tool' + row };
}
function transferTool_(ctx, d) {
  if (!d || typeof d !== 'object') throw new Error('بيانات غير صالحة');
  return locked_(function () { transferCore_(ctx, d); });
}
function lostCore_(ctx, d, link) {
  var why = need_(d.reason, 'سبب الفقد', 300);
  if (why.length < 3) throw new Error('سبب الفقد لازم يكون واضح');
  if (!validDate_(d.date)) throw new Error('تاريخ الفقد غير صحيح');
  var s = sh_('Tools_Custody'), a = activeTool_(s, d.id);
  s.getRange(a.r, 8).setValue('Lost');
  appendNote_(s, a.r, 'فقد ' + d.date + ': ' + why);
  ledger_(ctx, 'lost', d.id, { from: a.t.who, wh: a.t.wh, ref: a.t.ref, reason: why, link: link || '' });
  audit_(ctx, 'lostTool', d.id, 'lost', { who: a.t.who }, '', why);
}
function lostTool_(ctx, d) {
  if (!d || typeof d !== 'object') throw new Error('بيانات غير صالحة');
  return locked_(function () { lostCore_(ctx, d); });
}
function ledgerRows_() {
  var s = ss_().getSheetByName(LED);
  if (!s || s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, 13).getValues().filter(function (r) { return str_(r[1]) !== ''; }).map(function (r) {
    var j = {}; try { j = JSON.parse(str_(r[12]) || '{}'); } catch (e) {}
    return { ts: str_(r[0]), ev: str_(r[1]), tool: str_(r[2]), type: str_(r[3]), from: str_(r[4]), to: str_(r[5]), wh: str_(r[6]), ref: str_(r[7]), reason: str_(r[8]), by: str_(r[10]), link: str_(r[11]), json: j };
  });
}
function getCustodyLedger_(ctx, tool) {
  var all = ledgerRows_(), settled = {};
  if (ctx.role === 'electrical') all = all.filter(function (e) { return norm_(e.from) === norm_(ctx.recvName) || norm_(e.to) === norm_(ctx.recvName); });
  all.forEach(function (e) { if (e.type === 'settle' && e.link) settled[e.link] = 1; });
  return all.filter(function (e) { return !tool || e.tool === tool; }).map(function (e) { if (/^variance/.test(e.type)) e.open = !settled[e.ev]; return e; }).slice(-500);
}
// جرد العهدة: كل عنصر present (موجود عند حائزه المسجل) / missing / other (موجود عند شخص تاني). الفروق بتتسجل كأحداث مفتوحة وبتتسوّى بقرار مدير
function custodyCount_(ctx, d) {
  if (!d || typeof d !== 'object' || !ID_RE_.test(str_(d.countId))) throw new Error('رقم الجرد غير صالح');
  if (!validDate_(d.date)) throw new Error('تاريخ الجرد غير صحيح');
  if (!Array.isArray(d.entries) || !d.entries.length || d.entries.length > 300) throw new Error('بنود الجرد غير صالحة');
  var seen = {};
  d.entries.forEach(function (e) {
    if (!e || !/^tool\d+$/.test(str_(e.id)) || seen[e.id]) throw new Error('بند جرد غير صالح أو مكرر');
    seen[e.id] = 1;
    if (['present', 'missing', 'other'].indexOf(e.state) < 0) throw new Error('حالة الجرد غير صحيحة');
    if (e.state === 'other') need_(e.holder, 'الحائز الفعلي', 80);
    if (e.qty !== undefined && !(Number(e.qty) >= 0 && Number(e.qty) <= 100000)) throw new Error('كمية الجرد غير صحيحة');
  });
  return locked_(function () {
    if (ledgerRows_().some(function (e) { return e.type === 'count' && e.json && e.json.countId === d.countId; })) throw new Error('الجرد ده اتسجل قبل كده');
    var s = sh_('Tools_Custody'), variances = [], okN = 0, counted = {};
    var plan = d.entries.map(function (e) { var a = activeTool_(s, e.id); return { e: e, a: a }; }); // أي بند مش نشط = رفض الجرد كله قبل أي كتابة
    plan.forEach(function (p) {
      counted[p.e.id] = 1;
      if (p.e.state === 'present') { okN++; return; }
      var type = p.e.state === 'missing' ? 'variance-missing' : 'variance-holder';
      variances.push(ledger_(ctx, type, p.e.id, { from: p.a.t.who, to: str_(p.e.holder), wh: p.a.t.wh, ref: p.a.t.ref, reason: str_(p.e.note).slice(0, 300), json: { countId: d.countId, date: d.date } }));
    });
    var notCounted = [];
    for (var r = 5; r <= s.getLastRow(); r++) { var t = toolInfo_(s, r); if ((t.name || t.code) && t.status === 'Active' && !counted['tool' + r] && (!d.wh || t.wh === d.wh)) notCounted.push('tool' + r); }
    ledger_(ctx, 'count', '', { wh: str_(d.wh), reason: 'جرد عهدة', json: { countId: d.countId, date: d.date, ok: okN, variances: variances.length, notCounted: notCounted.length } });
    audit_(ctx, 'custodyCount', d.countId, 'count', '', { ok: okN, variances: variances.length, notCounted: notCounted.length }, '');
    return { ok: okN, variances: variances, notCounted: notCounted };
  });
}
function settleVariance_(ctx, d) {
  if (!d || !ID_RE_.test(str_(d.ev)) || ['lost', 'reassign', 'dismiss'].indexOf(d.action) < 0) throw new Error('بيانات التسوية غير صالحة');
  var why = need_(d.reason, 'سبب التسوية', 300);
  if (why.length < 3) throw new Error('سبب التسوية لازم يكون واضح');
  if (d.date !== undefined && d.date !== '' && !validDate_(d.date)) throw new Error('تاريخ التسوية غير صحيح');
  return locked_(function () {
    var all = ledgerRows_(), v = all.filter(function (e) { return e.ev === d.ev && /^variance/.test(e.type); })[0];
    if (!v) throw new Error('الفرق مش موجود');
    if (all.some(function (e) { return e.type === 'settle' && e.link === d.ev; })) throw new Error('الفرق ده اتسوّى قبل كده');
    var date = d.date || today_();
    if (d.action === 'lost') lostCore_(ctx, { id: v.tool, reason: why, date: date }, d.ev);
    else if (d.action === 'reassign') {
      if (v.type !== 'variance-holder') throw new Error('إعادة التعيين متاحة لفروق الحائز فقط');
      transferCore_(ctx, { id: v.tool, to: v.to, reason: why, date: date }, d.ev);
    }
    ledger_(ctx, 'settle', v.tool, { reason: why, link: d.ev, json: { action: d.action } });
    audit_(ctx, 'settleVariance', d.ev, d.action, v, '', why);
  });
}

// ===== جرد العدة (App_ToolCatalog): كل صف طقم أو وحدة بكود QR =====
var TCAT = 'App_ToolCatalog', TCH_ = ['id', 'no', 'item', 'model', 'pieces', 'qty', 'loc', 'cond', 'contents', 'notes', 'saved', 'status'];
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
  var w = Math.min(TCH_.length, s.getMaxColumns());
  return s.getRange(2, 1, s.getLastRow() - 1, w).getValues().filter(function (r) { return str_(r[0]) !== '' && str_(r[11]) !== 'VOID'; }).map(function (r) {
    return { id: str_(r[0]), no: str_(r[1]), item: str_(r[2]), model: str_(r[3]), pieces: num_(r[4]) || 1, qty: num_(r[5]) || 1, loc: str_(r[6]), cond: str_(r[7]), contents: str_(r[8]), notes: str_(r[9]) };
  });
}
function saveTcat_(ctx, list) {
  if (!Array.isArray(list) || !list.length || list.length > 300) throw new Error('بيانات غير صالحة');
  list.forEach(function (d) {
    if (!d || !ID_RE_.test(str_(d.id))) throw new Error('رقم غير صالح');
    need_(d.item, 'اسم الصنف', 120);
    posInt_(d.qty === undefined || d.qty === '' ? 1 : d.qty, 'العدد', 1000000); posInt_(d.pieces === undefined || d.pieces === '' ? 1 : d.pieces, 'عدد القطع', 1000000);
  });
  return locked_(function () {
    var s = catSheet_(), n = s.getLastRow();
    if (s.getMaxColumns() < TCH_.length) s.insertColumnsAfter(s.getMaxColumns(), TCH_.length - s.getMaxColumns());
    if (str_(s.getRange(1, TCH_.length).getValue()) === '') s.getRange(1, TCH_.length).setValue('status');
    var ids = n > 1 ? s.getRange(2, 1, n - 1, TCH_.length).getValues() : [];
    var pos = {}, voided = {};
    ids.forEach(function (r, i) { if (str_(r[0]) !== '') { pos[str_(r[0])] = i + 2; if (str_(r[11]) === 'VOID') voided[str_(r[0])] = 1; } });
    var add = [], now = new Date().toISOString();
    list.forEach(function (d) {
      if (voided[d.id]) throw new Error('الصنف ملغي');
      var row = [d.id, safe_(str_(d.no).slice(0, 30)), safe_(str_(d.item).slice(0, 120)), safe_(str_(d.model).slice(0, 120)), String(Number(d.pieces) || 1), String(Number(d.qty) || 1),
        safe_(str_(d.loc).slice(0, 120)), safe_(str_(d.cond).slice(0, 60)), safe_(str_(d.contents).slice(0, 1500)), safe_(str_(d.notes).slice(0, 300)), now, ''];
      if (pos[d.id]) {
        audit_(ctx, 'saveTcat', d.id, 'update', ids[pos[d.id] - 2].map(str_), row, '');
        s.getRange(pos[d.id], 1, 1, TCH_.length).setNumberFormat('@').setValues([row]);
      } else add.push(row);
    });
    if (add.length) {
      var start = Math.max(n, 1) + 1;
      s.getRange(start, 1, add.length, TCH_.length).setNumberFormat('@').setValues(add);
      add.forEach(function (r) { audit_(ctx, 'saveTcat', r[0], 'create', '', { item: r[2], qty: r[5] }, ''); });
    }
  });
}
function voidTcat_(ctx, id, reason) {
  if (!ID_RE_.test(str_(id))) throw new Error('رقم غير صالح');
  var why = need_(reason, 'سبب الإلغاء', 300);
  return locked_(function () {
    var s = ss_().getSheetByName(TCAT);
    if (!s || s.getLastRow() < 2) throw new Error('مش موجود');
    var ids = s.getRange(2, 1, s.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) if (str_(ids[i][0]) === id) {
      audit_(ctx, 'voidTcat', id, 'void', s.getRange(i + 2, 1, 1, TCH_.length).getValues()[0].map(str_), '', why);
      s.getRange(i + 2, TCH_.length).setNumberFormat('@').setValue('VOID');
      return;
    }
    throw new Error('مش موجود');
  });
}

// ===== نقطة الدخول الوحيدة بعد الدخول: api(token, fn, args) =====
var ALL_ = ['viewer', 'keeper', 'electrical', 'admin'], W_ = ['keeper', 'admin'], A_ = ['admin'];
var PERM_ = {
  getData: { r: ALL_, d: 1 }, logout: { r: ALL_ }, changeOwnPin: { r: ALL_ }, getCustodyLedger: { r: W_.concat(['electrical']) }, getPhotos: { r: W_.concat(['electrical']) },
  saveTx: { r: W_, d: 1 }, updateTx: { r: W_, d: 1 }, signWarehouse: { r: W_, d: 1 }, signElectrical: { r: ['electrical'], d: 1 }, signElectricalByPin: { r: W_, d: 1 },
  voidTx: { r: A_, d: 1 }, saveItem: { r: A_, d: 1 }, saveBrand: { r: A_, d: 1 },
  saveTool: { r: W_, d: 1 }, transferTool: { r: W_, d: 1 }, lostTool: { r: W_, d: 1 }, custodyCount: { r: W_ }, settleVariance: { r: A_, d: 1 },
  saveCust: { r: W_, d: 1 }, voidCust: { r: A_, d: 1 }, savePhoto: { r: W_ }, saveTcat: { r: W_, d: 1 }, voidTcat: { r: A_, d: 1 },
  listUsers: { r: A_ }, saveUser: { r: A_ }, setUserActive: { r: A_ }, resetUserPin: { r: A_ }
};
var IMPL_ = {
  getData: getData_, logout: logout_, changeOwnPin: changeOwnPin_, getCustodyLedger: getCustodyLedger_, getPhotos: getPhotos_,
  saveTx: saveTx_, updateTx: updateTx_, signWarehouse: signWarehouse_, signElectrical: signElectrical_, signElectricalByPin: signElectricalByPin_,
  voidTx: voidTx_, saveItem: saveItem_, saveBrand: saveBrand_, saveTool: saveTool_, transferTool: transferTool_, lostTool: lostTool_, custodyCount: custodyCount_,
  settleVariance: settleVariance_, saveCust: saveCust_, voidCust: voidCust_, savePhoto: savePhoto_, saveTcat: saveTcat_, voidTcat: voidTcat_,
  listUsers: listUsers_, saveUser: saveUser_, setUserActive: setUserActive_, resetUserPin: resetUserPin_
};
function api(token, fn, args) {
  guardBundle_();
  var ctx = session_(token), p = PERM_[String(fn)];
  if (!p || !IMPL_[String(fn)]) throw new Error('أمر غير مسموح');
  if (p.r.indexOf(ctx.role) < 0) throw new Error('FORBIDDEN: صلاحيتك لا تسمح بالعملية دي');
  if (!Array.isArray(args) || args.length > 6) args = [];
  var out = IMPL_[String(fn)].apply(null, [ctx].concat(args));
  return p.d ? getData_(ctx) : (out === undefined ? null : out);
}
// واجهة التطبيق المثبّت (PWA/APK): نفس api لكن عبر POST. مفيش مفتاح مشترك: الدخول بالمستخدم والرقم السري ثم token
function doPost(e) {
  var out = function (o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); };
  try {
    guardBundle_();
    var req = JSON.parse(e.postData.contents), fn = String(req.fn || '');
    if (fn === 'bootstrap') return out({ ok: true, data: bootstrap() });
    if (fn === 'login') return out({ ok: true, data: login((req.args || [])[0], (req.args || [])[1]) });
    return out({ ok: true, data: api(req.token, fn, req.args || []) });
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

// ===== الواجهة (Index.html) مدمجة هنا – لا تعدّلي هذا الجزء =====
var PAGE_B64_ = [
'PCFkb2N0eXBlIGh0bWw+CjxodG1sIGxhbmc9ImFyIiBkaXI9InJ0bCI+CjxoZWFkPgo8bWV0YSBjaGFyc2V0PSJ1dGYtOCI+CjxzdHlsZT5ib2R5e21hcmdp',
'bjowfVtoaWRkZW5de2Rpc3BsYXk6bm9uZSFpbXBvcnRhbnR9PC9zdHlsZT4KPHRpdGxlPldhcmVob3VzZSBQcm88L3RpdGxlPgo8bWV0YSBuYW1lPSJhcHAt',
'dmVyc2lvbiIgY29udGVudD0idjE1IC0gMjAyNi0xMi0yOSI+XG48bWV0YSBuYW1lPSJkZXNjcmlwdGlvbiIgY29udGVudD0iV2FyZWhvdXNlIFBybyDigJQg',
'VG90YWxFbmVyZ2llcyBCZW5iYW4gd2FyZWhvdXNlIGFuZCBlbGVjdHJpY2FsIGN1c3RvZHkgbWFuYWdlbWVudC4iPgo8bWV0YSBuYW1lPSJjbGF1ZGU6c2Vh',
'cmNoIiBjb250ZW50PSLYqNix2YbYp9mF2Kwg2YXYrtin2LLZhiBBQkVTTyDZiCBBRVNPINmE2YXYrdi32Kkg2KjZhtio2KfZhjog2YTZiNit2Kkg2KrYrdmD',
'2YUg2YXYqtit2LHZg9ip2Iwg2K3YsdmD2KfYqiDYtdix2YEg2YjYp9iz2KrZhNin2YUg2YjYqtit2YjZitmE2Iwg2KzYsdivINio2YPZiNivIFFS2Iwg2K3Y',
'p9mE2Kkg2KfZhNmF2K7YstmI2YbYjCDYqtmC2LHZitixINin2LPYqtmH2YTYp9mDINmI2LnZh9iv2Kkg2KPYr9mI2KfYqi4gU29sYXIgcGxhbnQgc3BhcmUg',
'cGFydHMgd2FyZWhvdXNlIHN5c3RlbSB3aXRoIFFSIHN0b2NrdGFraW5nLiI+CjxtZXRhIG5hbWU9ImNsYXVkZTp2aWV3cG9ydC1maXQtc2lkZXMiIGNvbnRl',
'bnQ9ImNvdmVyIj4KPGxpbmsgcmVsPSJzdHlsZXNoZWV0IiBocmVmPSJodHRwczovL2ZvbnRzLmdvb2dsZWFwaXMuY29tL2NzczI/ZmFtaWx5PUNhaXJvOndn',
'aHRANDAwOzYwMDs3MDA7OTAwJmRpc3BsYXk9c3dhcCI+CjxzdHlsZT4KLyogYXBwIHNoZWxsOiBkYXJrIHJhaWwgKyB3b3JrIGFyZWE7IGJsdWUgPSB3YXJl',
'aG91c2UgMSwgb3JhbmdlID0gd2FyZWhvdXNlIDIgKi8KOnJvb3R7LS1iZzojZWVmMWY2Oy0tY2FyZDojZmZmOy0tZmc6IzE0MWIyZDstLW11dDojNWQ2ODgx',
'Oy0tbGluZTojZGRlMmVjOy0tcmFpbDojMTIxYTJlOy0tcmFpbGZnOiNhZWI4ZDA7LS13MTojMmE3OGQ2Oy0tdzI6I2ViNjgzNDstLWFjYzojZjViODFmOy0t',
'YWNjZmc6IzI0MWEwMDstLW9rOiMxNDg3NGY7LS1iYWQ6I2NjMzM0MDstLXNvZnQ6I2Y0ZjZmYX0KQG1lZGlhIChwcmVmZXJzLWNvbG9yLXNjaGVtZTpkYXJr',
'KXs6cm9vdDpub3QoW2RhdGEtdGhlbWU9ImxpZ2h0Il0pey0tYmc6IzBkMTExYzstLWNhcmQ6IzE2MWMyYjstLWZnOiNlOGVjZjY7LS1tdXQ6Izk3YTJiYjst',
'LWxpbmU6IzI4MzE0NzstLXJhaWw6IzA5MGQxNzstLXJhaWxmZzojOWFhNWJmOy0tdzE6IzM5ODdlNTstLXcyOiNkOTU5MjY7LS1vazojM2ZiZjdmOy0tYmFk',
'OiNmMDcwN2E7LS1zb2Z0OiMxZDI0MzY7Y29sb3Itc2NoZW1lOmRhcmt9fQo6cm9vdFtkYXRhLXRoZW1lPSJkYXJrIl17LS1iZzojMGQxMTFjOy0tY2FyZDoj',
'MTYxYzJiOy0tZmc6I2U4ZWNmNjstLW11dDojOTdhMmJiOy0tbGluZTojMjgzMTQ3Oy0tcmFpbDojMDkwZDE3Oy0tcmFpbGZnOiM5YWE1YmY7LS13MTojMzk4',
'N2U1Oy0tdzI6I2Q5NTkyNjstLW9rOiMzZmJmN2Y7LS1iYWQ6I2YwNzA3YTstLXNvZnQ6IzFkMjQzNjtjb2xvci1zY2hlbWU6ZGFya30KKntib3gtc2l6aW5n',
'OmJvcmRlci1ib3h9CmJvZHl7YmFja2dyb3VuZDp2YXIoLS1iZyk7Y29sb3I6dmFyKC0tZmcpO2ZvbnQ6MTRweC8xLjYgQ2Fpcm8sc3lzdGVtLXVpLFRhaG9t',
'YSxzYW5zLXNlcmlmO2RpcmVjdGlvbjpydGx9Ci5hcHB7ZGlzcGxheTpncmlkO2dyaWQtdGVtcGxhdGUtY29sdW1uczoyMjBweCBtaW5tYXgoMCwxZnIpO21p',
'bi1oZWlnaHQ6MTAwdmg7ZGlyZWN0aW9uOnJ0bH0KbmF2e2JhY2tncm91bmQ6dmFyKC0tcmFpbCk7Y29sb3I6dmFyKC0tcmFpbGZnKTtwYWRkaW5nOjE4cHgg',
'MTJweDtkaXNwbGF5OmZsZXg7ZmxleC1kaXJlY3Rpb246Y29sdW1uO2dhcDo0cHg7cG9zaXRpb246c3RpY2t5O3RvcDowO2hlaWdodDoxMDB2aH0KLmxvZ297',
'ZGlzcGxheTpmbGV4O2FsaWduLWl0ZW1zOmNlbnRlcjtnYXA6MTBweDtjb2xvcjojZmZmO2ZvbnQtd2VpZ2h0OjkwMDtmb250LXNpemU6MjBweDttYXJnaW46',
'MCA2cHggMTZweH0KLmxvZ28gaXt3aWR0aDozNHB4O2hlaWdodDozNHB4O2JvcmRlci1yYWRpdXM6OXB4O2JhY2tncm91bmQ6dmFyKC0tYWNjKTtkaXNwbGF5',
'OmdyaWQ7cGxhY2UtaXRlbXM6Y2VudGVyO2NvbG9yOnZhcigtLWFjY2ZnKTtmb250LXN0eWxlOm5vcm1hbH0KbmF2IGJ1dHRvbnthbGw6dW5zZXQ7Y3Vyc29y',
'OnBvaW50ZXI7ZGlzcGxheTpmbGV4O2dhcDoxMHB4O2FsaWduLWl0ZW1zOmNlbnRlcjtwYWRkaW5nOjEwcHggMTJweDtib3JkZXItcmFkaXVzOjEwcHg7Zm9u',
'dC13ZWlnaHQ6NjAwO3doaXRlLXNwYWNlOm5vd3JhcH0KbmF2IGJ1dHRvbiBzdmd7d2lkdGg6MTlweDtoZWlnaHQ6MTlweDtmbGV4Om5vbmU7ZmlsbDpub25l',
'O3N0cm9rZTpjdXJyZW50Q29sb3I7c3Ryb2tlLXdpZHRoOjEuODtzdHJva2UtbGluZWNhcDpyb3VuZDtzdHJva2UtbGluZWpvaW46cm91bmR9Cm5hdiBidXR0',
'b246aG92ZXJ7Y29sb3I6I2ZmZjtiYWNrZ3JvdW5kOiNmZmZmZmYxMn0KbmF2IGJ1dHRvblthcmlhLWN1cnJlbnQ9InBhZ2UiXXtiYWNrZ3JvdW5kOnZhcigt',
'LWFjYyk7Y29sb3I6dmFyKC0tYWNjZmcpfQpuYXYgYnV0dG9uOmZvY3VzLXZpc2libGUsLmJ0bjpmb2N1cy12aXNpYmxle291dGxpbmU6MnB4IHNvbGlkIHZh',
'cigtLWFjYyk7b3V0bGluZS1vZmZzZXQ6MnB4fQouc3RhdHVze21hcmdpbi10b3A6YXV0bztmb250LXNpemU6MTJweDtwYWRkaW5nOjhweCAxMHB4O2Rpc3Bs',
'YXk6ZmxleDtnYXA6OHB4O2FsaWduLWl0ZW1zOmNlbnRlcn0KLmRvdHt3aWR0aDo4cHg7aGVpZ2h0OjhweDtib3JkZXItcmFkaXVzOjUwJTtiYWNrZ3JvdW5k',
'OiMzZmJmN2Y7YW5pbWF0aW9uOnB1bHNlIDEuNnMgaW5maW5pdGU7ZmxleDpub25lfQpAa2V5ZnJhbWVzIHB1bHNlezUwJXtvcGFjaXR5Oi4zO3RyYW5zZm9y',
'bTpzY2FsZSguNyl9fQptYWlue3BhZGRpbmctYmxvY2s6MjBweCA0MHB4O3BhZGRpbmctbGVmdDptYXgoMjBweCxlbnYoc2FmZS1hcmVhLWluc2V0LWxlZnQs',
'MHB4KSk7cGFkZGluZy1yaWdodDptYXgoMjBweCxlbnYoc2FmZS1hcmVhLWluc2V0LXJpZ2h0LDBweCkpO21pbi13aWR0aDowfQpoZWFkZXJ7ZGlzcGxheTpm',
'bGV4O2p1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuO2FsaWduLWl0ZW1zOmNlbnRlcjtnYXA6MTJweDtmbGV4LXdyYXA6d3JhcDttYXJnaW4tYm90dG9t',
'OjE2cHh9Cmgxe2ZvbnQtc2l6ZToyMnB4O21hcmdpbjowO2ZvbnQtd2VpZ2h0OjkwMH1oMntmb250LXNpemU6MTVweDttYXJnaW46MCAwIDEwcHh9Ci5ncmlk',
'e2Rpc3BsYXk6Z3JpZDtnYXA6MTRweDttYXJnaW4tYm90dG9tOjE0cHh9Ci5nNHtncmlkLXRlbXBsYXRlLWNvbHVtbnM6cmVwZWF0KDQsbWlubWF4KDAsMWZy',
'KSl9Lmcye2dyaWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoMixtaW5tYXgoMCwxZnIpKX0KLmNhcmR7YmFja2dyb3VuZDp2YXIoLS1jYXJkKTtib3JkZXI6',
'MXB4IHNvbGlkIHZhcigtLWxpbmUpO2JvcmRlci1yYWRpdXM6MTRweDtwYWRkaW5nOjE2cHg7bWluLXdpZHRoOjB9Ci5hbmltIC5jYXJke2FuaW1hdGlvbjpy',
'aXNlIC41cyBlYXNlIGJvdGh9LmFuaW0gLmdyaWQ+LmNhcmQ6bnRoLWNoaWxkKDIpe2FuaW1hdGlvbi1kZWxheTouMDdzfS5hbmltIC5ncmlkPi5jYXJkOm50',
'aC1jaGlsZCgzKXthbmltYXRpb24tZGVsYXk6LjE0c30uYW5pbSAuZ3JpZD4uY2FyZDpudGgtY2hpbGQoNCl7YW5pbWF0aW9uLWRlbGF5Oi4yMXN9CkBrZXlm',
'cmFtZXMgcmlzZXtmcm9te3RyYW5zZm9ybTp0cmFuc2xhdGVZKDE0cHgpO29wYWNpdHk6LjJ9fQoua3BpIGJ7ZGlzcGxheTpibG9jaztmb250LXNpemU6Mjhw',
'eDtmb250LXdlaWdodDo5MDA7bGluZS1oZWlnaHQ6MS4zO2ZvbnQtdmFyaWFudC1udW1lcmljOnRhYnVsYXItbnVtc30KLmtwaSBzcGFue2NvbG9yOnZhcigt',
'LW11dCl9Ci5idG57Zm9udDppbmhlcml0O2ZvbnQtd2VpZ2h0OjcwMDtib3JkZXI6MXB4IHNvbGlkIHZhcigtLWxpbmUpO2JhY2tncm91bmQ6dmFyKC0tY2Fy',
'ZCk7Y29sb3I6dmFyKC0tZmcpO2JvcmRlci1yYWRpdXM6MTBweDtwYWRkaW5nOjdweCAxNHB4O2N1cnNvcjpwb2ludGVyO2Rpc3BsYXk6aW5saW5lLWJsb2Nr',
'fQouYnRuOmhvdmVye2JvcmRlci1jb2xvcjp2YXIoLS1tdXQpfS5idG4ucHJpe2JhY2tncm91bmQ6dmFyKC0tYWNjKTtib3JkZXItY29sb3I6dmFyKC0tYWNj',
'KTtjb2xvcjp2YXIoLS1hY2NmZyl9LmJ0bi5iYWR7Y29sb3I6dmFyKC0tYmFkKX0uYnRuOmRpc2FibGVke29wYWNpdHk6LjU7Y3Vyc29yOmRlZmF1bHR9Ci5i',
'dG4ub257YmFja2dyb3VuZDp2YXIoLS1mZyk7Y29sb3I6dmFyKC0tY2FyZCk7Ym9yZGVyLWNvbG9yOnZhcigtLWZnKX0KaW5wdXQsc2VsZWN0e2ZvbnQ6aW5o',
'ZXJpdDtiYWNrZ3JvdW5kOnZhcigtLXNvZnQpO2NvbG9yOnZhcigtLWZnKTtib3JkZXI6MXB4IHNvbGlkIHZhcigtLWxpbmUpO2JvcmRlci1yYWRpdXM6MTBw',
'eDtwYWRkaW5nOjhweCAxMHB4O3dpZHRoOjEwMCU7bWluLXdpZHRoOjB9CmxhYmVse2Rpc3BsYXk6YmxvY2s7Zm9udC13ZWlnaHQ6NjAwO2NvbG9yOnZhcigt',
'LW11dCk7Zm9udC1zaXplOjEycHh9Ci5yb3d7ZGlzcGxheTpmbGV4O2dhcDo4cHg7ZmxleC13cmFwOndyYXA7YWxpZ24taXRlbXM6ZW5kfS5yb3c+bGFiZWx7',
'ZmxleDoxIDEgMTUwcHh9Ci50YW5rc3tkaXNwbGF5OmdyaWQ7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOjFmciAxZnI7Z2FwOjE0cHh9Ci50YW5re2FsbDp1bnNl',
'dDtjdXJzb3I6cG9pbnRlcjt0ZXh0LWFsaWduOmNlbnRlcjtib3JkZXItcmFkaXVzOjEycHg7cGFkZGluZzo2cHh9Ci50YW5rLnNlbHtiYWNrZ3JvdW5kOnZh',
'cigtLXNvZnQpO291dGxpbmU6MnB4IHNvbGlkIHZhcigtLWxpbmUpfS50YW5rOmZvY3VzLXZpc2libGV7b3V0bGluZToycHggc29saWQgdmFyKC0tYWNjKX0K',
'LnRhbmsgc3Zne3dpZHRoOjEwMCU7bWF4LXdpZHRoOjE5MHB4O2hlaWdodDoxNTBweH0KLndhdmV7YW5pbWF0aW9uOndhdmUgM3MgbGluZWFyIGluZmluaXRl',
'fUBrZXlmcmFtZXMgd2F2ZXt0b3t0cmFuc2Zvcm06dHJhbnNsYXRlWCgtODBweCl9fQouYW5pbSAuZmlsbHthbmltYXRpb246ZmlsbCAxLjNzIGN1YmljLWJl',
'emllciguMiwuOCwuMiwxKSBib3RofUBrZXlmcmFtZXMgZmlsbHtmcm9te3RyYW5zZm9ybTp0cmFuc2xhdGVZKDEyMHB4KX19Ci5hbmltIC5iYXJ7YW5pbWF0',
'aW9uOmdyb3cgLjlzIGN1YmljLWJlemllciguMiwuOCwuMiwxKSBib3RoO3RyYW5zZm9ybS1vcmlnaW46cmlnaHR9QGtleWZyYW1lcyBncm93e2Zyb217dHJh',
'bnNmb3JtOnNjYWxlWCgwKX19Ci5hbmltIC5zZWd7YW5pbWF0aW9uOnNlZyAxLjFzIGVhc2UgYm90aH1Aa2V5ZnJhbWVzIHNlZ3tmcm9te3N0cm9rZS1kYXNo',
'YXJyYXk6MCA0MDB9fQouYW5pbSAuZHJhd3tzdHJva2UtZGFzaGFycmF5OjE7YW5pbWF0aW9uOmRyYXcgMS42cyBlYXNlIGJvdGh9QGtleWZyYW1lcyBkcmF3',
'e2Zyb217c3Ryb2tlLWRhc2hvZmZzZXQ6MX19Ci5icm93e2Rpc3BsYXk6Z3JpZDtncmlkLXRlbXBsYXRlLWNvbHVtbnM6MTEwcHggbWlubWF4KDAsMWZyKTtn',
'YXA6OHB4O2FsaWduLWl0ZW1zOmNlbnRlcjttYXJnaW4tYm90dG9tOjhweH0KLmJyb3c+c3BhbntvdmVyZmxvdzpoaWRkZW47dGV4dC1vdmVyZmxvdzplbGxp',
'cHNpczt3aGl0ZS1zcGFjZTpub3dyYXB9Ci5iYXJzIGRpdntoZWlnaHQ6OXB4O2Rpc3BsYXk6ZmxleDthbGlnbi1pdGVtczpjZW50ZXI7Z2FwOjZweDttYXJn',
'aW46MnB4IDA7Zm9udC1zaXplOjExcHg7Y29sb3I6dmFyKC0tbXV0KX0KLmJhcntoZWlnaHQ6MTAwJTtib3JkZXItcmFkaXVzOjRweDtkaXNwbGF5OmlubGlu',
'ZS1ibG9jazttaW4td2lkdGg6MnB4fQoubGVnZW5ke2Rpc3BsYXk6ZmxleDtnYXA6MTRweDtmbGV4LXdyYXA6d3JhcDtjb2xvcjp2YXIoLS1tdXQpO2ZvbnQt',
'c2l6ZToxMnB4O21hcmdpbi10b3A6OHB4fQoubGVnZW5kIGl7ZGlzcGxheTppbmxpbmUtYmxvY2s7d2lkdGg6MTBweDtoZWlnaHQ6MTBweDtib3JkZXItcmFk',
'aXVzOjNweDttYXJnaW4taW5saW5lLWVuZDo1cHh9Ci5zY3JvbGx7b3ZlcmZsb3cteDphdXRvfXRhYmxle2JvcmRlci1jb2xsYXBzZTpjb2xsYXBzZTt3aWR0',
'aDoxMDAlO3doaXRlLXNwYWNlOm5vd3JhcH0KdGgsdGR7dGV4dC1hbGlnbjpzdGFydDtwYWRkaW5nOjlweCAxMHB4O2JvcmRlci1ib3R0b206MXB4IHNvbGlk',
'IHZhcigtLWxpbmUpfXRoe2NvbG9yOnZhcigtLW11dCk7Zm9udC1zaXplOjEycHh9CnRib2R5IHRyOmhvdmVye2JhY2tncm91bmQ6dmFyKC0tc29mdCl9dGR7',
'Zm9udC12YXJpYW50LW51bWVyaWM6dGFidWxhci1udW1zfQoucGlsbHtmb250LXNpemU6MTJweDtmb250LXdlaWdodDo3MDA7Ym9yZGVyLXJhZGl1czo5OXB4',
'O3BhZGRpbmc6MXB4IDEwcHg7YmFja2dyb3VuZDp2YXIoLS1zb2Z0KX0KLnBpbGwubG93e2NvbG9yOnZhcigtLWJhZCl9LnBpbGwub2t7Y29sb3I6dmFyKC0t',
'b2spfQoubGlzdHtsaXN0LXN0eWxlOm5vbmU7bWFyZ2luOjA7cGFkZGluZzowfS5saXN0IGxpe2Rpc3BsYXk6ZmxleDtqdXN0aWZ5LWNvbnRlbnQ6c3BhY2Ut',
'YmV0d2VlbjtnYXA6MTBweDtwYWRkaW5nOjdweCAwO2JvcmRlci1ib3R0b206MXB4IHNvbGlkIHZhcigtLWxpbmUpfQoubXV0e2NvbG9yOnZhcigtLW11dCl9',
'Ci5zY2FuYm94e3Bvc2l0aW9uOnJlbGF0aXZlO2JvcmRlci1yYWRpdXM6MTRweDtvdmVyZmxvdzpoaWRkZW47YmFja2dyb3VuZDojMGEwZTE5O21pbi1oZWln',
'aHQ6MjIwcHg7ZGlzcGxheTpncmlkO3BsYWNlLWl0ZW1zOmNlbnRlcjtjb2xvcjojYWViOGQwO3RleHQtYWxpZ246Y2VudGVyO3BhZGRpbmc6MTZweH0KLnNj',
'YW5ib3ggdmlkZW97bWF4LXdpZHRoOjEwMCU7bWF4LWhlaWdodDozMjBweH0KLnNjYW5ib3g6OmFmdGVye2NvbnRlbnQ6IiI7cG9zaXRpb246YWJzb2x1dGU7',
'aW5zZXQtaW5saW5lOjEyJTtoZWlnaHQ6MnB4O2JhY2tncm91bmQ6dmFyKC0tYWNjKTtib3gtc2hhZG93OjAgMCAxNHB4IHZhcigtLWFjYyk7YW5pbWF0aW9u',
'OnNjYW4gMi4ycyBlYXNlLWluLW91dCBpbmZpbml0ZSBhbHRlcm5hdGV9CkBrZXlmcmFtZXMgc2Nhbntmcm9te3RvcDoxMiV9dG97dG9wOjg4JX19Ci5sYWJl',
'bHN7ZGlzcGxheTpncmlkO2dyaWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoYXV0by1maWxsLG1pbm1heCgxNTBweCwxZnIpKTtnYXA6MTJweH0KLnFye2Jh',
'Y2tncm91bmQ6I2ZmZjtjb2xvcjojMTExO2JvcmRlcjoxcHggc29saWQgdmFyKC0tbGluZSk7Ym9yZGVyLXJhZGl1czoxMnB4O3BhZGRpbmc6MTBweDt0ZXh0',
'LWFsaWduOmNlbnRlcn0KLnFyIGNhbnZhc3t3aWR0aDoxMTBweDtoZWlnaHQ6MTEwcHg7aW1hZ2UtcmVuZGVyaW5nOnBpeGVsYXRlZH0KZGlhbG9ne2JvcmRl',
'cjoxcHggc29saWQgdmFyKC0tbGluZSk7Ym9yZGVyLXJhZGl1czoxNnB4O2JhY2tncm91bmQ6dmFyKC0tY2FyZCk7Y29sb3I6dmFyKC0tZmcpO3dpZHRoOm1p',
'big0NDBweCw5NHZ3KTtwYWRkaW5nOjE4cHg7ZGlyZWN0aW9uOnJ0bH0KZGlhbG9nOjpiYWNrZHJvcHtiYWNrZ3JvdW5kOiMwMDA4fQojdG9hc3R7cG9zaXRp',
'b246Zml4ZWQ7Ym90dG9tOmNhbGMoMTZweCArIGVudihzYWZlLWFyZWEtaW5zZXQtYm90dG9tLDBweCkpO2xlZnQ6MTZweDtiYWNrZ3JvdW5kOnZhcigtLWZn',
'KTtjb2xvcjp2YXIoLS1jYXJkKTtwYWRkaW5nOjEwcHggMTZweDtib3JkZXItcmFkaXVzOjEwcHg7Zm9udC13ZWlnaHQ6NzAwO3otaW5kZXg6MjA7bWF4LXdp',
'ZHRoOjgwdnd9CkBtZWRpYShtYXgtd2lkdGg6OTAwcHgpey5nNHtncmlkLXRlbXBsYXRlLWNvbHVtbnM6cmVwZWF0KDIsbWlubWF4KDAsMWZyKSl9Lmcye2dy',
'aWQtdGVtcGxhdGUtY29sdW1uczptaW5tYXgoMCwxZnIpfX0KQG1lZGlhKG1heC13aWR0aDo3MDBweCl7LmFwcHtkaXNwbGF5OmJsb2NrfW5hdntmbGV4LWRp',
'cmVjdGlvbjpyb3c7aGVpZ2h0OmF1dG87b3ZlcmZsb3cteDphdXRvO3BhZGRpbmc6OHB4O3otaW5kZXg6NX0ubG9nbywuc3RhdHVze2Rpc3BsYXk6bm9uZX1u',
'YXYgYnV0dG9ue2ZsZXgtZGlyZWN0aW9uOmNvbHVtbjtnYXA6MDtmb250LXNpemU6MTFweDtwYWRkaW5nOjZweCAxMHB4fW1haW57cGFkZGluZy1sZWZ0Om1h',
'eCgxNnB4LGVudihzYWZlLWFyZWEtaW5zZXQtbGVmdCwwcHgpKTtwYWRkaW5nLXJpZ2h0Om1heCgxNnB4LGVudihzYWZlLWFyZWEtaW5zZXQtcmlnaHQsMHB4',
'KSl9fQpAbWVkaWEocHJlZmVycy1yZWR1Y2VkLW1vdGlvbjpyZWR1Y2UpeyosKjo6YWZ0ZXJ7YW5pbWF0aW9uOm5vbmUhaW1wb3J0YW50fX0KLnRhbmsgc3Zn',
'e2hlaWdodDoxNTBweH0uZzV7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVhdCg1LG1pbm1heCgwLDFmcikpfQoubW9udGhze2Rpc3BsYXk6Z3JpZDtncmlk',
'LXRlbXBsYXRlLWNvbHVtbnM6cmVwZWF0KDEyLG1pbm1heCgwLDFmcikpO2dhcDo0cHg7YWxpZ24taXRlbXM6ZW5kO2hlaWdodDoxOTBweDtkaXJlY3Rpb246',
'bHRyfQoubW9udGhzPmRpdntkaXNwbGF5OmZsZXg7ZmxleC1kaXJlY3Rpb246Y29sdW1uO2p1c3RpZnktY29udGVudDplbmQ7YWxpZ24taXRlbXM6Y2VudGVy',
'O2hlaWdodDoxMDAlO2ZvbnQtc2l6ZToxMHB4O2NvbG9yOnZhcigtLW11dCl9Ci5tb250aHMuZGVuc2UgaXt3aWR0aDozcHh9Lm1vbnRocy5kZW5zZSBwe2dh',
'cDoxcHh9LnBmYmFyIGxhYmVse2ZvbnQtc2l6ZToxM3B4fQoubW9udGhzIHB7ZGlzcGxheTpmbGV4O2dhcDoycHg7YWxpZ24taXRlbXM6ZW5kO21hcmdpbjow',
'O2hlaWdodDoxNjVweH0ubW9udGhzIGl7d2lkdGg6OHB4O2JvcmRlci1yYWRpdXM6M3B4IDNweCAwIDA7ZGlzcGxheTpibG9ja30KLmFuaW0gLm1vbnRocyBp',
'e2FuaW1hdGlvbjp1cCAxcyBjdWJpYy1iZXppZXIoLjIsLjgsLjIsMSkgYm90aDt0cmFuc2Zvcm0tb3JpZ2luOmJvdHRvbX1Aa2V5ZnJhbWVzIHVwe2Zyb217',
'dHJhbnNmb3JtOnNjYWxlWSgwKX19Ci5waWxsLndhcm57Y29sb3I6I2I3NzkxZn10ZC53cmFwe3doaXRlLXNwYWNlOm5vcm1hbDttaW4td2lkdGg6MTkwcHh9',
'dGQgYnV0dG9uLmJ0bntwYWRkaW5nOjJweCAxMHB4fQouZm9ybXtkaXNwbGF5OmdyaWQ7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVhdChhdXRvLWZpdCxt',
'aW5tYXgoMTkwcHgsMWZyKSk7Z2FwOjEwcHh9CkBtZWRpYShtYXgtd2lkdGg6OTAwcHgpey5nNXtncmlkLXRlbXBsYXRlLWNvbHVtbnM6cmVwZWF0KDIsbWlu',
'bWF4KDAsMWZyKSl9fQpodG1sW2Rpcj0ibHRyIl0gYm9keSxodG1sW2Rpcj0ibHRyIl0gLmFwcCxodG1sW2Rpcj0ibHRyIl0gZGlhbG9ne2RpcmVjdGlvbjps',
'dHJ9CnRoLHRke3RleHQtYWxpZ246c3RhcnR9aHRtbFtkaXI9Imx0ciJdIC5hbmltIC5iYXJ7dHJhbnNmb3JtLW9yaWdpbjpsZWZ0fQoubG9nbyBpbWd7d2lk',
'dGg6NDBweDtoZWlnaHQ6NDBweDtvYmplY3QtZml0OmNvbnRhaW47YmFja2dyb3VuZDojZmZmO2JvcmRlci1yYWRpdXM6OXB4O3BhZGRpbmc6M3B4O2ZsZXg6',
'bm9uZX0ubG9nbyBzcGFue2ZvbnQtc2l6ZToxNnB4O2xpbmUtaGVpZ2h0OjEuM30KLnBhcGVye2JhY2tncm91bmQ6I2ZmZjtjb2xvcjojMTExO2JvcmRlci1y',
'YWRpdXM6MTJweDtwYWRkaW5nOjE2cHg7Ym9yZGVyOjFweCBzb2xpZCB2YXIoLS1saW5lKTtvdmVyZmxvdy14OmF1dG99Ci5wYXBlciAucGh7ZGlzcGxheTpm',
'bGV4O2p1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuO2FsaWduLWl0ZW1zOmNlbnRlcjtnYXA6MTJweDtib3JkZXItYm90dG9tOjJweCBzb2xpZCAjMTEx',
'O3BhZGRpbmctYm90dG9tOjhweH0ucGFwZXIgLnBoIGltZ3ttYXgtaGVpZ2h0OjYwcHg7bWF4LXdpZHRoOjE2MHB4fQoucGFwZXIgaDN7bWFyZ2luOjE0cHgg',
'MCA2cHg7Zm9udC1zaXplOjE0cHh9LnBhcGVyIHRhYmxle3doaXRlLXNwYWNlOm5vcm1hbDtmb250LXNpemU6MTJweH0ucGFwZXIgdGgsLnBhcGVyIHRke2Jv',
'cmRlcjoxcHggc29saWQgIzk5OTtwYWRkaW5nOjRweCA2cHg7Y29sb3I6IzExMX0ucGFwZXIgdGh7YmFja2dyb3VuZDojZWVlfQoucGFwZXIgdGJvZHkgdHI6',
'aG92ZXJ7YmFja2dyb3VuZDpub25lfS5wYXBlciAuc2lnbntkaXNwbGF5OmZsZXg7anVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW47Z2FwOjE2cHg7bWFy',
'Z2luLXRvcDozMHB4O2ZsZXgtd3JhcDp3cmFwfS5wYXBlciAuc2lnbiBkaXZ7ZmxleDoxO21pbi13aWR0aDoxNTBweDtib3JkZXItdG9wOjFweCBzb2xpZCAj',
'MTExO3BhZGRpbmctdG9wOjRweH0KI3ByaW50e2Rpc3BsYXk6bm9uZX0KQG1lZGlhIHByaW50e0BwYWdle3NpemU6QTQgbGFuZHNjYXBlO21hcmdpbjoxMG1t',
'fWh0bWwsYm9keXtiYWNrZ3JvdW5kOiNmZmYhaW1wb3J0YW50fS5hcHAsZGlhbG9nLCN0b2FzdHtkaXNwbGF5Om5vbmUhaW1wb3J0YW50fSNwcmludHtkaXNw',
'bGF5OmJsb2NrfSNwcmludCAucGFwZXJ7Ym9yZGVyOjA7cGFkZGluZzowO292ZXJmbG93OnZpc2libGV9I3ByaW50IHRye2JyZWFrLWluc2lkZTphdm9pZH0j',
'cHJpbnQgdGhlYWR7ZGlzcGxheTp0YWJsZS1oZWFkZXItZ3JvdXB9fQpkaWFsb2cud2lkZXt3aWR0aDptaW4oOTYwcHgsOTZ2dyk7bWF4LWhlaWdodDo5MnZo',
'O292ZXJmbG93OmF1dG99LnBhcGVyIC5jaXttYXgtd2lkdGg6MTEwcHg7bWF4LWhlaWdodDo4NHB4O2JvcmRlci1yYWRpdXM6NHB4fS5wYXBlciAuc2lnbntt',
'YXJnaW4tdG9wOjU2cHh9CgovKiBzb2xhci1mYXJtIGJhY2tncm91bmQ6IHN1biByaXNlcyBhbmQgc2V0cyBvbiBhIGxvb3AgKi8KI3NreXtwb3NpdGlvbjpm',
'aXhlZDtpbnNldDowO3otaW5kZXg6LTE7cG9pbnRlci1ldmVudHM6bm9uZTtvdmVyZmxvdzpoaWRkZW47YmFja2dyb3VuZDojMGExMzMwfQojc2t5IHN2Z3t3',
'aWR0aDoxMDAlO2hlaWdodDoxMDAlO2Rpc3BsYXk6YmxvY2t9CiNza3k6OmFmdGVye2NvbnRlbnQ6IiI7cG9zaXRpb246YWJzb2x1dGU7aW5zZXQ6MDtiYWNr',
'Z3JvdW5kOmxpbmVhci1ncmFkaWVudCgxODBkZWcsY29sb3ItbWl4KGluIHNyZ2IsdmFyKC0tYmcpIHZhcigtLXYxLDglKSx0cmFuc3BhcmVudCksY29sb3It',
'bWl4KGluIHNyZ2IsdmFyKC0tYmcpIHZhcigtLXYyLDMwJSksdHJhbnNwYXJlbnQpKX0KYm9keTpub3QoLnNreSkgI3NreXtkaXNwbGF5Om5vbmV9CmJvZHku',
'c2t5IC5jYXJke2JhY2tncm91bmQ6Y29sb3ItbWl4KGluIHNyZ2IsdmFyKC0tY2FyZCkgdmFyKC0tY28sODQlKSx0cmFuc3BhcmVudCk7LXdlYmtpdC1iYWNr',
'ZHJvcC1maWx0ZXI6Ymx1cig2cHgpO2JhY2tkcm9wLWZpbHRlcjpibHVyKDZweCl9CmJvZHkuc2t5IG1haW4+I3ZpZXc+aGVhZGVye2JhY2tncm91bmQ6Y29s',
'b3ItbWl4KGluIHNyZ2IsdmFyKC0tY2FyZCkgNzglLHRyYW5zcGFyZW50KTstd2Via2l0LWJhY2tkcm9wLWZpbHRlcjpibHVyKDhweCk7YmFja2Ryb3AtZmls',
'dGVyOmJsdXIoOHB4KTtwYWRkaW5nOjhweCAxNHB4O2JvcmRlci1yYWRpdXM6MTRweDtib3JkZXI6MXB4IHNvbGlkIHZhcigtLWxpbmUpfQojc2t5IC5sLWRh',
'eXtvcGFjaXR5OjE7YW5pbWF0aW9uOnNreURheSA5MHMgbGluZWFyIGluZmluaXRlfSNza3kgLmwtd2FybXtvcGFjaXR5OjA7YW5pbWF0aW9uOnNreVdhcm0g',
'OTBzIGxpbmVhciBpbmZpbml0ZX0jc2t5IC5zdGFyc3tvcGFjaXR5OjA7YW5pbWF0aW9uOnNreVN0YXJzIDkwcyBsaW5lYXIgaW5maW5pdGV9CiNza3kgLnN1',
'bnt0cmFuc2Zvcm06dHJhbnNsYXRlKDUwMHB4LDExMHB4KTthbmltYXRpb246c3VuTW92ZSA5MHMgbGluZWFyIGluZmluaXRlfSNza3kgLnN1bnd7b3BhY2l0',
'eTowO2FuaW1hdGlvbjpzdW5XYXJtIDkwcyBsaW5lYXIgaW5maW5pdGV9I3NreSAubW9vbnt0cmFuc2Zvcm06dHJhbnNsYXRlKDUwMHB4LDg2MHB4KTthbmlt',
'YXRpb246bW9vbk1vdmUgOTBzIGxpbmVhciBpbmZpbml0ZX0KI3NreSAucGFuZWxze2ZpbHRlcjpicmlnaHRuZXNzKDEuMTUpO2FuaW1hdGlvbjpwYW5lbFRv',
'bmUgOTBzIGxpbmVhciBpbmZpbml0ZX0jc2t5IC5oZ2xvd3tvcGFjaXR5OjA7YW5pbWF0aW9uOnNreVdhcm0gOTBzIGxpbmVhciBpbmZpbml0ZX0jc2t5IC5j',
'bG91ZHN7b3BhY2l0eTouNTU7YW5pbWF0aW9uOmNsb3VkVG9uZSA5MHMgbGluZWFyIGluZmluaXRlfQojc2t5IC5jbHthbmltYXRpb246ZHJpZnQgMTQwcyBs',
'aW5lYXIgaW5maW5pdGV9I3NreSAuY2wye2FuaW1hdGlvbi1kdXJhdGlvbjoyMDBzO2FuaW1hdGlvbi1kZWxheTotOTBzfSNza3kgLmNsM3thbmltYXRpb24t',
'ZHVyYXRpb246MTcwczthbmltYXRpb24tZGVsYXk6LTQwc31Aa2V5ZnJhbWVzIGRyaWZ0e2Zyb217dHJhbnNmb3JtOnRyYW5zbGF0ZVgoLTMwMHB4KX10b3t0',
'cmFuc2Zvcm06dHJhbnNsYXRlWCgxMzAwcHgpfX0KI3NreSAudHd7YW5pbWF0aW9uOnR3IDNzIGVhc2UtaW4tb3V0IGluZmluaXRlIGFsdGVybmF0ZX1Aa2V5',
'ZnJhbWVzIHR3e2Zyb217b3BhY2l0eTouMzV9dG97b3BhY2l0eToxfX0KQGtleWZyYW1lcyBzdW5Nb3ZlezAuMDAle3RyYW5zZm9ybTp0cmFuc2xhdGUoMTEw',
'cHgsMjgxcHgpfTIuMDgle3RyYW5zZm9ybTp0cmFuc2xhdGUoMTM3cHgsMjQzcHgpfTQuMTcle3RyYW5zZm9ybTp0cmFuc2xhdGUoMTcxcHgsMjA4cHgpfTYu',
'MjUle3RyYW5zZm9ybTp0cmFuc2xhdGUoMjA5cHgsMTc3cHgpfTguMzMle3RyYW5zZm9ybTp0cmFuc2xhdGUoMjUzcHgsMTUwcHgpfTEwLjQyJXt0cmFuc2Zv',
'cm06dHJhbnNsYXRlKDMwMXB4LDEyN3B4KX0xMi41MCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgzNTNweCwxMTBweCl9MTQuNTgle3RyYW5zZm9ybTp0cmFuc2xh',
'dGUoNDA3cHgsOThweCl9MTYuNjcle3RyYW5zZm9ybTp0cmFuc2xhdGUoNDYzcHgsOTFweCl9MTguNzUle3RyYW5zZm9ybTp0cmFuc2xhdGUoNTE5cHgsOTBw',
'eCl9MjAuODMle3RyYW5zZm9ybTp0cmFuc2xhdGUoNTc1cHgsOTVweCl9MjIuOTIle3RyYW5zZm9ybTp0cmFuc2xhdGUoNjI5cHgsMTA1cHgpfTI1LjAwJXt0',
'cmFuc2Zvcm06dHJhbnNsYXRlKDY4MnB4LDEyMXB4KX0yNy4wOCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg3MzFweCwxNDJweCl9MjkuMTcle3RyYW5zZm9ybTp0',
'cmFuc2xhdGUoNzc2cHgsMTY3cHgpfTMxLjI1JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDgxN3B4LDE5N3B4KX0zMy4zMyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4',
'NTJweCwyMzFweCl9MzUuNDIle3RyYW5zZm9ybTp0cmFuc2xhdGUoODgxcHgsMjY4cHgpfTM3LjUwJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDkwNHB4LDMwN3B4',
'KX0zOS41OCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MjBweCwzNDlweCl9NDEuNjcle3RyYW5zZm9ybTp0cmFuc2xhdGUoOTI4cHgsMzkxcHgpfTQzLjc1JXt0',
'cmFuc2Zvcm06dHJhbnNsYXRlKDkzMHB4LDQzNHB4KX00NS44MyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MjNweCw0NzdweCl9NDcuOTIle3RyYW5zZm9ybTp0',
'cmFuc2xhdGUoOTEwcHgsNTE5cHgpfTUwLjAwJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDg5MHB4LDU1OXB4KX01Mi4wOCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4',
'NjNweCw1OTdweCl9NTQuMTcle3RyYW5zZm9ybTp0cmFuc2xhdGUoODI5cHgsNjMycHgpfTU2LjI1JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDc5MXB4LDY2M3B4',
'KX01OC4zMyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg3NDdweCw2OTBweCl9NjAuNDIle3RyYW5zZm9ybTp0cmFuc2xhdGUoNjk5cHgsNzEzcHgpfTYyLjUwJXt0',
'cmFuc2Zvcm06dHJhbnNsYXRlKDY0N3B4LDczMHB4KX02NC41OCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg1OTNweCw3NDJweCl9NjYuNjcle3RyYW5zZm9ybTp0',
'cmFuc2xhdGUoNTM3cHgsNzQ5cHgpfTY4Ljc1JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDQ4MXB4LDc1MHB4KX03MC44MyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg0',
'MjVweCw3NDVweCl9NzIuOTIle3RyYW5zZm9ybTp0cmFuc2xhdGUoMzcxcHgsNzM1cHgpfTc1LjAwJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDMxOHB4LDcxOXB4',
'KX03Ny4wOCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgyNjlweCw2OThweCl9NzkuMTcle3RyYW5zZm9ybTp0cmFuc2xhdGUoMjI0cHgsNjczcHgpfTgxLjI1JXt0',
'cmFuc2Zvcm06dHJhbnNsYXRlKDE4M3B4LDY0M3B4KX04My4zMyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgxNDhweCw2MDlweCl9ODUuNDIle3RyYW5zZm9ybTp0',
'cmFuc2xhdGUoMTE5cHgsNTcycHgpfTg3LjUwJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDk2cHgsNTMzcHgpfTg5LjU4JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDgw',
'cHgsNDkxcHgpfTkxLjY3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDcycHgsNDQ5cHgpfTkzLjc1JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDcwcHgsNDA2cHgpfTk1',
'LjgzJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDc3cHgsMzYzcHgpfTk3LjkyJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDkwcHgsMzIxcHgpfTEwMC4wMCV7dHJhbnNm',
'b3JtOnRyYW5zbGF0ZSgxMTBweCwyODFweCl9fUBrZXlmcmFtZXMgbW9vbk1vdmV7MC4wMCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4OTBweCw1NTlweCl9Mi4w',
'OCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4NjNweCw1OTdweCl9NC4xNyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4MjlweCw2MzJweCl9Ni4yNSV7dHJhbnNmb3Jt',
'OnRyYW5zbGF0ZSg3OTFweCw2NjNweCl9OC4zMyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg3NDdweCw2OTBweCl9MTAuNDIle3RyYW5zZm9ybTp0cmFuc2xhdGUo',
'Njk5cHgsNzEzcHgpfTEyLjUwJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDY0N3B4LDczMHB4KX0xNC41OCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg1OTNweCw3NDJw',
'eCl9MTYuNjcle3RyYW5zZm9ybTp0cmFuc2xhdGUoNTM3cHgsNzQ5cHgpfTE4Ljc1JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDQ4MXB4LDc1MHB4KX0yMC44MyV7',
'dHJhbnNmb3JtOnRyYW5zbGF0ZSg0MjVweCw3NDVweCl9MjIuOTIle3RyYW5zZm9ybTp0cmFuc2xhdGUoMzcxcHgsNzM1cHgpfTI1LjAwJXt0cmFuc2Zvcm06',
'dHJhbnNsYXRlKDMxOHB4LDcxOXB4KX0yNy4wOCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgyNjlweCw2OThweCl9MjkuMTcle3RyYW5zZm9ybTp0cmFuc2xhdGUo',
'MjI0cHgsNjczcHgpfTMxLjI1JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDE4M3B4LDY0M3B4KX0zMy4zMyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgxNDhweCw2MDlw',
'eCl9MzUuNDIle3RyYW5zZm9ybTp0cmFuc2xhdGUoMTE5cHgsNTcycHgpfTM3LjUwJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDk2cHgsNTMzcHgpfTM5LjU4JXt0',
'cmFuc2Zvcm06dHJhbnNsYXRlKDgwcHgsNDkxcHgpfTQxLjY3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDcycHgsNDQ5cHgpfTQzLjc1JXt0cmFuc2Zvcm06dHJh',
'bnNsYXRlKDcwcHgsNDA2cHgpfTQ1LjgzJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDc3cHgsMzYzcHgpfTQ3LjkyJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDkwcHgs',
'MzIxcHgpfTUwLjAwJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDExMHB4LDI4MXB4KX01Mi4wOCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgxMzdweCwyNDNweCl9NTQu',
'MTcle3RyYW5zZm9ybTp0cmFuc2xhdGUoMTcxcHgsMjA4cHgpfTU2LjI1JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDIwOXB4LDE3N3B4KX01OC4zMyV7dHJhbnNm',
'b3JtOnRyYW5zbGF0ZSgyNTNweCwxNTBweCl9NjAuNDIle3RyYW5zZm9ybTp0cmFuc2xhdGUoMzAxcHgsMTI3cHgpfTYyLjUwJXt0cmFuc2Zvcm06dHJhbnNs',
'YXRlKDM1M3B4LDExMHB4KX02NC41OCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg0MDdweCw5OHB4KX02Ni42NyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg0NjNweCw5',
'MXB4KX02OC43NSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg1MTlweCw5MHB4KX03MC44MyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg1NzVweCw5NXB4KX03Mi45MiV7',
'dHJhbnNmb3JtOnRyYW5zbGF0ZSg2MjlweCwxMDVweCl9NzUuMDAle3RyYW5zZm9ybTp0cmFuc2xhdGUoNjgycHgsMTIxcHgpfTc3LjA4JXt0cmFuc2Zvcm06',
'dHJhbnNsYXRlKDczMXB4LDE0MnB4KX03OS4xNyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg3NzZweCwxNjdweCl9ODEuMjUle3RyYW5zZm9ybTp0cmFuc2xhdGUo',
'ODE3cHgsMTk3cHgpfTgzLjMzJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDg1MnB4LDIzMXB4KX04NS40MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4ODFweCwyNjhw',
'eCl9ODcuNTAle3RyYW5zZm9ybTp0cmFuc2xhdGUoOTA0cHgsMzA3cHgpfTg5LjU4JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDkyMHB4LDM0OXB4KX05MS42NyV7',
'dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MjhweCwzOTFweCl9OTMuNzUle3RyYW5zZm9ybTp0cmFuc2xhdGUoOTMwcHgsNDM0cHgpfTk1LjgzJXt0cmFuc2Zvcm06',
'dHJhbnNsYXRlKDkyM3B4LDQ3N3B4KX05Ny45MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MTBweCw1MTlweCl9MTAwLjAwJXt0cmFuc2Zvcm06dHJhbnNsYXRl',
'KDg5MHB4LDU1OXB4KX19QGtleWZyYW1lcyBza3lEYXl7MC4wMCV7b3BhY2l0eToxLjAwfTIuMDgle29wYWNpdHk6MS4wMH00LjE3JXtvcGFjaXR5OjEuMDB9',
'Ni4yNSV7b3BhY2l0eToxLjAwfTguMzMle29wYWNpdHk6MS4wMH0xMC40MiV7b3BhY2l0eToxLjAwfTEyLjUwJXtvcGFjaXR5OjEuMDB9MTQuNTgle29wYWNp',
'dHk6MS4wMH0xNi42NyV7b3BhY2l0eToxLjAwfTE4Ljc1JXtvcGFjaXR5OjEuMDB9MjAuODMle29wYWNpdHk6MS4wMH0yMi45MiV7b3BhY2l0eToxLjAwfTI1',
'LjAwJXtvcGFjaXR5OjEuMDB9MjcuMDgle29wYWNpdHk6MS4wMH0yOS4xNyV7b3BhY2l0eToxLjAwfTMxLjI1JXtvcGFjaXR5OjEuMDB9MzMuMzMle29wYWNp',
'dHk6MS4wMH0zNS40MiV7b3BhY2l0eToxLjAwfTM3LjUwJXtvcGFjaXR5OjEuMDB9MzkuNTgle29wYWNpdHk6MC44MX00MS42NyV7b3BhY2l0eTowLjQzfTQz',
'Ljc1JXtvcGFjaXR5OjAuMDV9NDUuODMle29wYWNpdHk6MC4wMH00Ny45MiV7b3BhY2l0eTowLjAwfTUwLjAwJXtvcGFjaXR5OjAuMDB9NTIuMDgle29wYWNp',
'dHk6MC4wMH01NC4xNyV7b3BhY2l0eTowLjAwfTU2LjI1JXtvcGFjaXR5OjAuMDB9NTguMzMle29wYWNpdHk6MC4wMH02MC40MiV7b3BhY2l0eTowLjAwfTYy',
'LjUwJXtvcGFjaXR5OjAuMDB9NjQuNTgle29wYWNpdHk6MC4wMH02Ni42NyV7b3BhY2l0eTowLjAwfTY4Ljc1JXtvcGFjaXR5OjAuMDB9NzAuODMle29wYWNp',
'dHk6MC4wMH03Mi45MiV7b3BhY2l0eTowLjAwfTc1LjAwJXtvcGFjaXR5OjAuMDB9NzcuMDgle29wYWNpdHk6MC4wMH03OS4xNyV7b3BhY2l0eTowLjAwfTgx',
'LjI1JXtvcGFjaXR5OjAuMDB9ODMuMzMle29wYWNpdHk6MC4wMH04NS40MiV7b3BhY2l0eTowLjAwfTg3LjUwJXtvcGFjaXR5OjAuMDB9ODkuNTgle29wYWNp',
'dHk6MC4wMH05MS42NyV7b3BhY2l0eTowLjAwfTkzLjc1JXtvcGFjaXR5OjAuMzB9OTUuODMle29wYWNpdHk6MC42OX05Ny45MiV7b3BhY2l0eToxLjAwfTEw',
'MC4wMCV7b3BhY2l0eToxLjAwfX1Aa2V5ZnJhbWVzIHNreVdhcm17MC4wMCV7b3BhY2l0eTowLjAwfTIuMDgle29wYWNpdHk6MC4wMH00LjE3JXtvcGFjaXR5',
'OjAuMDB9Ni4yNSV7b3BhY2l0eTowLjAwfTguMzMle29wYWNpdHk6MC4wMH0xMC40MiV7b3BhY2l0eTowLjAwfTEyLjUwJXtvcGFjaXR5OjAuMDB9MTQuNTgl',
'e29wYWNpdHk6MC4wMH0xNi42NyV7b3BhY2l0eTowLjAwfTE4Ljc1JXtvcGFjaXR5OjAuMDB9MjAuODMle29wYWNpdHk6MC4wMH0yMi45MiV7b3BhY2l0eTow',
'LjAwfTI1LjAwJXtvcGFjaXR5OjAuMDB9MjcuMDgle29wYWNpdHk6MC4wMH0yOS4xNyV7b3BhY2l0eTowLjAwfTMxLjI1JXtvcGFjaXR5OjAuMDB9MzMuMzMl',
'e29wYWNpdHk6MC4wMH0zNS40MiV7b3BhY2l0eTowLjAwfTM3LjUwJXtvcGFjaXR5OjAuMDB9MzkuNTgle29wYWNpdHk6MC4yMH00MS42NyV7b3BhY2l0eTow',
'LjYxfTQzLjc1JXtvcGFjaXR5OjAuODh9NDUuODMle29wYWNpdHk6MC40Nn00Ny45MiV7b3BhY2l0eTowLjA2fTUwLjAwJXtvcGFjaXR5OjAuMDB9NTIuMDgl',
'e29wYWNpdHk6MC4wMH01NC4xNyV7b3BhY2l0eTowLjAwfTU2LjI1JXtvcGFjaXR5OjAuMDB9NTguMzMle29wYWNpdHk6MC4wMH02MC40MiV7b3BhY2l0eTow',
'LjAwfTYyLjUwJXtvcGFjaXR5OjAuMDB9NjQuNTgle29wYWNpdHk6MC4wMH02Ni42NyV7b3BhY2l0eTowLjAwfTY4Ljc1JXtvcGFjaXR5OjAuMDB9NzAuODMl',
'e29wYWNpdHk6MC4wMH03Mi45MiV7b3BhY2l0eTowLjAwfTc1LjAwJXtvcGFjaXR5OjAuMDB9NzcuMDgle29wYWNpdHk6MC4wMH03OS4xNyV7b3BhY2l0eTow',
'LjAwfTgxLjI1JXtvcGFjaXR5OjAuMDB9ODMuMzMle29wYWNpdHk6MC4wMH04NS40MiV7b3BhY2l0eTowLjAwfTg3LjUwJXtvcGFjaXR5OjAuMDB9ODkuNTgl',
'e29wYWNpdHk6MC4zM305MS42NyV7b3BhY2l0eTowLjc0fTkzLjc1JXtvcGFjaXR5OjAuNzV9OTUuODMle29wYWNpdHk6MC4zNH05Ny45MiV7b3BhY2l0eTow',
'LjAwfTEwMC4wMCV7b3BhY2l0eTowLjAwfX1Aa2V5ZnJhbWVzIHN1bldhcm17MC4wMCV7b3BhY2l0eTowLjIzfTIuMDgle29wYWNpdHk6MC4wMn00LjE3JXtv',
'cGFjaXR5OjAuMDB9Ni4yNSV7b3BhY2l0eTowLjAwfTguMzMle29wYWNpdHk6MC4wMH0xMC40MiV7b3BhY2l0eTowLjAwfTEyLjUwJXtvcGFjaXR5OjAuMDB9',
'MTQuNTgle29wYWNpdHk6MC4wMH0xNi42NyV7b3BhY2l0eTowLjAwfTE4Ljc1JXtvcGFjaXR5OjAuMDB9MjAuODMle29wYWNpdHk6MC4wMH0yMi45MiV7b3Bh',
'Y2l0eTowLjAwfTI1LjAwJXtvcGFjaXR5OjAuMDB9MjcuMDgle29wYWNpdHk6MC4wMH0yOS4xNyV7b3BhY2l0eTowLjAwfTMxLjI1JXtvcGFjaXR5OjAuMDB9',
'MzMuMzMle29wYWNpdHk6MC4wMH0zNS40MiV7b3BhY2l0eTowLjE2fTM3LjUwJXtvcGFjaXR5OjAuMzh9MzkuNTgle29wYWNpdHk6MC42MX00MS42NyV7b3Bh',
'Y2l0eTowLjg0fTQzLjc1JXtvcGFjaXR5OjEuMDB9NDUuODMle29wYWNpdHk6MS4wMH00Ny45MiV7b3BhY2l0eToxLjAwfTUwLjAwJXtvcGFjaXR5OjEuMDB9',
'NTIuMDgle29wYWNpdHk6MS4wMH01NC4xNyV7b3BhY2l0eToxLjAwfTU2LjI1JXtvcGFjaXR5OjEuMDB9NTguMzMle29wYWNpdHk6MS4wMH02MC40MiV7b3Bh',
'Y2l0eToxLjAwfTYyLjUwJXtvcGFjaXR5OjEuMDB9NjQuNTgle29wYWNpdHk6MS4wMH02Ni42NyV7b3BhY2l0eToxLjAwfTY4Ljc1JXtvcGFjaXR5OjEuMDB9',
'NzAuODMle29wYWNpdHk6MS4wMH03Mi45MiV7b3BhY2l0eToxLjAwfTc1LjAwJXtvcGFjaXR5OjEuMDB9NzcuMDgle29wYWNpdHk6MS4wMH03OS4xNyV7b3Bh',
'Y2l0eToxLjAwfTgxLjI1JXtvcGFjaXR5OjEuMDB9ODMuMzMle29wYWNpdHk6MS4wMH04NS40MiV7b3BhY2l0eToxLjAwfTg3LjUwJXtvcGFjaXR5OjEuMDB9',
'ODkuNTgle29wYWNpdHk6MS4wMH05MS42NyV7b3BhY2l0eToxLjAwfTkzLjc1JXtvcGFjaXR5OjAuOTJ9OTUuODMle29wYWNpdHk6MC42OH05Ny45MiV7b3Bh',
'Y2l0eTowLjQ1fTEwMC4wMCV7b3BhY2l0eTowLjIzfX1Aa2V5ZnJhbWVzIHNreVN0YXJzezAuMDAle29wYWNpdHk6MC4wMH0yLjA4JXtvcGFjaXR5OjAuMDB9',
'NC4xNyV7b3BhY2l0eTowLjAwfTYuMjUle29wYWNpdHk6MC4wMH04LjMzJXtvcGFjaXR5OjAuMDB9MTAuNDIle29wYWNpdHk6MC4wMH0xMi41MCV7b3BhY2l0',
'eTowLjAwfTE0LjU4JXtvcGFjaXR5OjAuMDB9MTYuNjcle29wYWNpdHk6MC4wMH0xOC43NSV7b3BhY2l0eTowLjAwfTIwLjgzJXtvcGFjaXR5OjAuMDB9MjIu',
'OTIle29wYWNpdHk6MC4wMH0yNS4wMCV7b3BhY2l0eTowLjAwfTI3LjA4JXtvcGFjaXR5OjAuMDB9MjkuMTcle29wYWNpdHk6MC4wMH0zMS4yNSV7b3BhY2l0',
'eTowLjAwfTMzLjMzJXtvcGFjaXR5OjAuMDB9MzUuNDIle29wYWNpdHk6MC4wMH0zNy41MCV7b3BhY2l0eTowLjAwfTM5LjU4JXtvcGFjaXR5OjAuMDB9NDEu',
'Njcle29wYWNpdHk6MC4wMH00My43NSV7b3BhY2l0eTowLjAwfTQ1LjgzJXtvcGFjaXR5OjAuNDF9NDcuOTIle29wYWNpdHk6MC44NH01MC4wMCV7b3BhY2l0',
'eToxLjAwfTUyLjA4JXtvcGFjaXR5OjEuMDB9NTQuMTcle29wYWNpdHk6MS4wMH01Ni4yNSV7b3BhY2l0eToxLjAwfTU4LjMzJXtvcGFjaXR5OjEuMDB9NjAu',
'NDIle29wYWNpdHk6MS4wMH02Mi41MCV7b3BhY2l0eToxLjAwfTY0LjU4JXtvcGFjaXR5OjEuMDB9NjYuNjcle29wYWNpdHk6MS4wMH02OC43NSV7b3BhY2l0',
'eToxLjAwfTcwLjgzJXtvcGFjaXR5OjEuMDB9NzIuOTIle29wYWNpdHk6MS4wMH03NS4wMCV7b3BhY2l0eToxLjAwfTc3LjA4JXtvcGFjaXR5OjEuMDB9Nzku',
'MTcle29wYWNpdHk6MS4wMH04MS4yNSV7b3BhY2l0eToxLjAwfTgzLjMzJXtvcGFjaXR5OjEuMDB9ODUuNDIle29wYWNpdHk6MS4wMH04Ny41MCV7b3BhY2l0',
'eTowLjk3fTg5LjU4JXtvcGFjaXR5OjAuNTV9OTEuNjcle29wYWNpdHk6MC4xMn05My43NSV7b3BhY2l0eTowLjAwfTk1LjgzJXtvcGFjaXR5OjAuMDB9OTcu',
'OTIle29wYWNpdHk6MC4wMH0xMDAuMDAle29wYWNpdHk6MC4wMH19QGtleWZyYW1lcyBwYW5lbFRvbmV7MC4wMCV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9',
'Mi4wOCV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9NC4xNyV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9Ni4yNSV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9',
'OC4zMyV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9MTAuNDIle2ZpbHRlcjpicmlnaHRuZXNzKDEuMjApfTEyLjUwJXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIw',
'KX0xNC41OCV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9MTYuNjcle2ZpbHRlcjpicmlnaHRuZXNzKDEuMjApfTE4Ljc1JXtmaWx0ZXI6YnJpZ2h0bmVzcygx',
'LjIwKX0yMC44MyV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9MjIuOTIle2ZpbHRlcjpicmlnaHRuZXNzKDEuMjApfTI1LjAwJXtmaWx0ZXI6YnJpZ2h0bmVz',
'cygxLjIwKX0yNy4wOCV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9MjkuMTcle2ZpbHRlcjpicmlnaHRuZXNzKDEuMjApfTMxLjI1JXtmaWx0ZXI6YnJpZ2h0',
'bmVzcygxLjIwKX0zMy4zMyV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9MzUuNDIle2ZpbHRlcjpicmlnaHRuZXNzKDEuMjApfTM3LjUwJXtmaWx0ZXI6YnJp',
'Z2h0bmVzcygxLjE5KX0zOS41OCV7ZmlsdGVyOmJyaWdodG5lc3MoMC45Nyl9NDEuNjcle2ZpbHRlcjpicmlnaHRuZXNzKDAuNzQpfTQzLjc1JXtmaWx0ZXI6',
'YnJpZ2h0bmVzcygwLjUyKX00NS44MyV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9NDcuOTIle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTUwLjAwJXtmaWx0',
'ZXI6YnJpZ2h0bmVzcygwLjQyKX01Mi4wOCV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9NTQuMTcle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTU2LjI1JXtm',
'aWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX01OC4zMyV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9NjAuNDIle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTYyLjUw',
'JXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX02NC41OCV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9NjYuNjcle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTY4',
'Ljc1JXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX03MC44MyV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9NzIuOTIle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIp',
'fTc1LjAwJXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX03Ny4wOCV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9NzkuMTcle2ZpbHRlcjpicmlnaHRuZXNzKDAu',
'NDIpfTgxLjI1JXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX04My4zMyV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9ODUuNDIle2ZpbHRlcjpicmlnaHRuZXNz',
'KDAuNDIpfTg3LjUwJXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX04OS41OCV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9OTEuNjcle2ZpbHRlcjpicmlnaHRu',
'ZXNzKDAuNDQpfTkzLjc1JXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjY3KX05NS44MyV7ZmlsdGVyOmJyaWdodG5lc3MoMC44OSl9OTcuOTIle2ZpbHRlcjpicmln',
'aHRuZXNzKDEuMTEpfTEwMC4wMCV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9fUBrZXlmcmFtZXMgY2xvdWRUb25lezAuMDAle29wYWNpdHk6MC42MH0yLjA4',
'JXtvcGFjaXR5OjAuNjB9NC4xNyV7b3BhY2l0eTowLjYwfTYuMjUle29wYWNpdHk6MC42MH04LjMzJXtvcGFjaXR5OjAuNjB9MTAuNDIle29wYWNpdHk6MC42',
'MH0xMi41MCV7b3BhY2l0eTowLjYwfTE0LjU4JXtvcGFjaXR5OjAuNjB9MTYuNjcle29wYWNpdHk6MC42MH0xOC43NSV7b3BhY2l0eTowLjYwfTIwLjgzJXtv',
'cGFjaXR5OjAuNjB9MjIuOTIle29wYWNpdHk6MC42MH0yNS4wMCV7b3BhY2l0eTowLjYwfTI3LjA4JXtvcGFjaXR5OjAuNjB9MjkuMTcle29wYWNpdHk6MC42',
'MH0zMS4yNSV7b3BhY2l0eTowLjYwfTMzLjMzJXtvcGFjaXR5OjAuNjB9MzUuNDIle29wYWNpdHk6MC42MH0zNy41MCV7b3BhY2l0eTowLjU5fTM5LjU4JXtv',
'cGFjaXR5OjAuNDd9NDEuNjcle29wYWNpdHk6MC4zNH00My43NSV7b3BhY2l0eTowLjIxfTQ1LjgzJXtvcGFjaXR5OjAuMTB9NDcuOTIle29wYWNpdHk6MC4x',
'MH01MC4wMCV7b3BhY2l0eTowLjEwfTUyLjA4JXtvcGFjaXR5OjAuMTB9NTQuMTcle29wYWNpdHk6MC4xMH01Ni4yNSV7b3BhY2l0eTowLjEwfTU4LjMzJXtv',
'cGFjaXR5OjAuMTB9NjAuNDIle29wYWNpdHk6MC4xMH02Mi41MCV7b3BhY2l0eTowLjEwfTY0LjU4JXtvcGFjaXR5OjAuMTB9NjYuNjcle29wYWNpdHk6MC4x',
'MH02OC43NSV7b3BhY2l0eTowLjEwfTcwLjgzJXtvcGFjaXR5OjAuMTB9NzIuOTIle29wYWNpdHk6MC4xMH03NS4wMCV7b3BhY2l0eTowLjEwfTc3LjA4JXtv',
'cGFjaXR5OjAuMTB9NzkuMTcle29wYWNpdHk6MC4xMH04MS4yNSV7b3BhY2l0eTowLjEwfTgzLjMzJXtvcGFjaXR5OjAuMTB9ODUuNDIle29wYWNpdHk6MC4x',
'MH04Ny41MCV7b3BhY2l0eTowLjEwfTg5LjU4JXtvcGFjaXR5OjAuMTB9OTEuNjcle29wYWNpdHk6MC4xNn05My43NSV7b3BhY2l0eTowLjI5fTk1LjgzJXtv',
'cGFjaXR5OjAuNDJ9OTcuOTIle29wYWNpdHk6MC41NX0xMDAuMDAle29wYWNpdHk6MC42MH19QG1lZGlhKHByZWZlcnMtcmVkdWNlZC1tb3Rpb246cmVkdWNl',
'KXsjc2t5ICp7YW5pbWF0aW9uOm5vbmUhaW1wb3J0YW50fX0KQG1lZGlhIHByaW50eyNza3l7ZGlzcGxheTpub25lIWltcG9ydGFudH19CmJvZHkuYmdwaG90',
'byAjc2t5IHN2Z3tkaXNwbGF5Om5vbmV9I3NreSAucGh7cG9zaXRpb246YWJzb2x1dGU7aW5zZXQ6MDtiYWNrZ3JvdW5kOmNlbnRlci9jb3ZlciBuby1yZXBl',
'YXQ7b3BhY2l0eTowO3RyYW5zaXRpb246b3BhY2l0eSAzcyBlYXNlfSNza3kgLnBoLm9ue29wYWNpdHk6MX0KLmJidS1nYXRle3Bvc2l0aW9uOmZpeGVkO2lu',
'c2V0OjA7ei1pbmRleDoxMDAwMDA7YmFja2dyb3VuZDp2YXIoLS1yYWlsKTtkaXNwbGF5OmdyaWQ7cGxhY2UtaXRlbXM6Y2VudGVyO3BhZGRpbmc6MTZweDtk',
'aXJlY3Rpb246cnRsfS5iYnUtb3Z7YmFja2dyb3VuZDojMDAwYX0uYmJ1LWJveHtiYWNrZ3JvdW5kOnZhcigtLWNhcmQpO2NvbG9yOnZhcigtLWZnKTtib3Jk',
'ZXItcmFkaXVzOjE2cHg7cGFkZGluZzoyMHB4O3dpZHRoOm1pbigzODBweCwxMDAlKTtkaXNwbGF5OmdyaWQ7Z2FwOjEycHh9QG1lZGlhIHByaW50ey5iYnUt',
'Z2F0ZXtkaXNwbGF5Om5vbmUhaW1wb3J0YW50fX0KQG1lZGlhKG1pbi13aWR0aDo3MDFweCl7bmF2e292ZXJmbG93LXk6YXV0bztzY3JvbGxiYXItd2lkdGg6',
'dGhpbn1uYXYgLnN0YXR1c3ttYXJnaW4tdG9wOjEycHh9fQp0ZXh0YXJlYXtmb250OmluaGVyaXQ7YmFja2dyb3VuZDp2YXIoLS1zb2Z0KTtjb2xvcjp2YXIo',
'LS1mZyk7Ym9yZGVyOjFweCBzb2xpZCB2YXIoLS1saW5lKTtib3JkZXItcmFkaXVzOjEwcHg7cGFkZGluZzo4cHggMTBweDt3aWR0aDoxMDAlO21pbi13aWR0',
'aDowO3Jlc2l6ZTp2ZXJ0aWNhbH10ci5ncnAgdGR7YmFja2dyb3VuZDp2YXIoLS1zb2Z0KTtmb250LXNpemU6MTNweH0KPC9zdHlsZT4KCjxzY3JpcHQ+Cihm',
'dW5jdGlvbigpewpjb25zdCBVUkxfS0VZPSd3cC13ZWJhcHAtdXJsJywgU0VTU0lPTl9LRVk9J3dwLXNlc3Npb24nLCBVU0VSX0tFWT0nd3AtdXNlcic7CmZ1',
'bmN0aW9uIHJlYWQoa2V5LHN0b3JlKXt0cnl7cmV0dXJuIHN0b3JlLmdldEl0ZW0oa2V5KXx8Jyd9Y2F0Y2goZSl7cmV0dXJuICcnfX0KZnVuY3Rpb24gdG9r',
'ZW4oKXtyZXR1cm4gcmVhZChTRVNTSU9OX0tFWSxzZXNzaW9uU3RvcmFnZSl8fHJlYWQoU0VTU0lPTl9LRVksbG9jYWxTdG9yYWdlKX0KZnVuY3Rpb24gdXNl',
'cigpe3RyeXtyZXR1cm4gSlNPTi5wYXJzZShyZWFkKFVTRVJfS0VZLHNlc3Npb25TdG9yYWdlKXx8cmVhZChVU0VSX0tFWSxsb2NhbFN0b3JhZ2UpfHwnbnVs',
'bCcpfWNhdGNoKGUpe3JldHVybiBudWxsfX0KZnVuY3Rpb24gdXJsKCl7Y29uc3Qgc2F2ZWQ9cmVhZChVUkxfS0VZLGxvY2FsU3RvcmFnZSk7aWYoc2F2ZWQp',
'cmV0dXJuIHNhdmVkO2NvbnN0IHA9bG9jYXRpb24ucGF0aG5hbWV8fCcnO2lmKGxvY2F0aW9uLmhvc3RuYW1lPT09J3NjcmlwdC5nb29nbGUuY29tJyYmL15c',
'XC9tYWNyb3NcXC9zXFwvW14vXStcXC9leGVjJC8udGVzdChwKSlyZXR1cm4gbG9jYXRpb24ub3JpZ2luK3A7cmV0dXJuICcnfQpmdW5jdGlvbiBjbGVhckF1',
'dGgoKXt0cnl7c2Vzc2lvblN0b3JhZ2UucmVtb3ZlSXRlbShTRVNTSU9OX0tFWSk7c2Vzc2lvblN0b3JhZ2UucmVtb3ZlSXRlbShVU0VSX0tFWSk7bG9jYWxT',
'dG9yYWdlLnJlbW92ZUl0ZW0oU0VTU0lPTl9LRVkpO2xvY2FsU3RvcmFnZS5yZW1vdmVJdGVtKFVTRVJfS0VZKX1jYXRjaChlKXt9fQpmdW5jdGlvbiBzdG9y',
'ZUF1dGgoZGF0YSxyZW1lbWJlcil7Y2xlYXJBdXRoKCk7Y29uc3Qgc3RvcmU9cmVtZW1iZXI/bG9jYWxTdG9yYWdlOnNlc3Npb25TdG9yYWdlO3N0b3JlLnNl',
'dEl0ZW0oU0VTU0lPTl9LRVksZGF0YS50b2tlbik7c3RvcmUuc2V0SXRlbShVU0VSX0tFWSxKU09OLnN0cmluZ2lmeShkYXRhLnVzZXJ8fHt9KSl9CmFzeW5j',
'IGZ1bmN0aW9uIHBvc3QocGF5bG9hZCl7CiAgY29uc3QgZW5kcG9pbnQ9dXJsKCk7aWYoIWVuZHBvaW50KXRocm93IG5ldyBFcnJvcign2KPYr9iu2YQg2LHY',
'p9io2LcgR29vZ2xlIEFwcHMgU2NyaXB0IFdlYiBBcHAg2KPZiNmE2KfZiycpOwogIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGZldGNoKGVuZHBvaW50LHttZXRo',
'b2Q6J1BPU1QnLGhlYWRlcnM6eydDb250ZW50LVR5cGUnOid0ZXh0L3BsYWluO2NoYXJzZXQ9dXRmLTgnfSxib2R5OkpTT04uc3RyaW5naWZ5KHBheWxvYWQp',
'LHJlZGlyZWN0Oidmb2xsb3cnfSk7CiAgbGV0IHJlc3VsdDt0cnl7cmVzdWx0PWF3YWl0IHJlc3BvbnNlLmpzb24oKX1jYXRjaChlKXt0aHJvdyBuZXcgRXJy',
'b3IoJ9ix2K8g2LrZitixINi12KfZhNitINmF2YYgR29vZ2xlIEFwcHMgU2NyaXB0LiDYsdin2KzYuSDYsdin2KjYtyDYp9mE2YbYtNixJyl9OwogIGlmKCFy',
'ZXN1bHR8fHJlc3VsdC5vayE9PXRydWUpdGhyb3cgbmV3IEVycm9yKHJlc3VsdCYmcmVzdWx0LmVycm9yP3Jlc3VsdC5lcnJvcjon2KrYudiw2LEg2KrZhtmB',
'2YrYsCDYp9mE2LfZhNioJyk7CiAgcmV0dXJuIHJlc3VsdC5kYXRhOwp9CmFzeW5jIGZ1bmN0aW9uIGNhbGwoZm4sYXJncyl7CiAgY29uc3QgdD10b2tlbigp',
'O2lmKCF0KXRocm93IG5ldyBFcnJvcignQVVUSDog2LPYrNmR2YQg2KfZhNiv2K7ZiNmEINij2YjZhNin2YsnKTsKICB0cnl7cmV0dXJuIGF3YWl0IHBvc3Qo',
'e2ZuOlN0cmluZyhmbiksdG9rZW46dCxhcmdzOkFycmF5LmlzQXJyYXkoYXJncyk/YXJnczpbXX0pfQogIGNhdGNoKGUpe2lmKC9eQVVUSDovLnRlc3QoU3Ry',
'aW5nKGUmJmUubWVzc2FnZXx8ZSkpKXtjbGVhckF1dGgoKTtzZXRUaW1lb3V0KCgpPT5sb2NhdGlvbi5yZWxvYWQoKSwzMDApfXRocm93IGV9Cn0KYXN5bmMg',
'ZnVuY3Rpb24gbG9naW4odWlkLHBpbixyZW1lbWJlcil7Y29uc3QgZGF0YT1hd2FpdCBwb3N0KHtmbjonbG9naW4nLGFyZ3M6W3VpZCxwaW5dfSk7c3RvcmVB',
'dXRoKGRhdGEsISFyZW1lbWJlcik7cmV0dXJuIGRhdGF9CmFzeW5jIGZ1bmN0aW9uIGJvb3RzdHJhcCgpe3JldHVybiBwb3N0KHtmbjonYm9vdHN0cmFwJ30p',
'fQpsZXQgcmVzb2x2ZUF1dGg7Y29uc3QgYXV0aFJlYWR5PW5ldyBQcm9taXNlKHJlc29sdmU9PntyZXNvbHZlQXV0aD1yZXNvbHZlfSk7CndpbmRvdy5XUEFw',
'aT17dXJsLGNvbmZpZ3VyZSh2YWx1ZSl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oVVJMX0tFWSxTdHJpbmcodmFsdWV8fCcnKS50cmltKCkpfSxhdXRoZW50aWNh',
'dGVkKCl7cmV0dXJuICEhdG9rZW4oKX0sdG9rZW4sdXNlcixjbGVhckF1dGgsbG9naW4sYm9vdHN0cmFwLGNhbGwscmVzb2x2ZSgpe3Jlc29sdmVBdXRoKHRy',
'dWUpfX07CndpbmRvdy5XUEF1dGhSZWFkeT1hdXRoUmVhZHk7CmZ1bmN0aW9uIG1ha2VSdW4ob2ssbm8pe3JldHVybiBuZXcgUHJveHkoe30se2dldDoodGFy',
'Z2V0LGZuKT0+e2lmKGZuPT09J3dpdGhTdWNjZXNzSGFuZGxlcicpcmV0dXJuIGg9Pm1ha2VSdW4oaCxubyk7aWYoZm49PT0nd2l0aEZhaWx1cmVIYW5kbGVy',
'JylyZXR1cm4gaD0+bWFrZVJ1bihvayxoKTtyZXR1cm4oLi4uYXJncyk9Pnt3aW5kb3cuV1BBcGkuY2FsbChTdHJpbmcoZm4pLGFyZ3MpLnRoZW4ob2t8fCgo',
'KT0+e30pLG5vfHwoKCk9Pnt9KSl9fX0pfQp3aW5kb3cuZ29vZ2xlPXdpbmRvdy5nb29nbGV8fHt9O3dpbmRvdy5nb29nbGUuc2NyaXB0PXdpbmRvdy5nb29n',
'bGUuc2NyaXB0fHx7fTt3aW5kb3cuZ29vZ2xlLnNjcmlwdC5ydW49bWFrZVJ1bigpOwp3aW5kb3cuYWRkRXZlbnRMaXN0ZW5lcignRE9NQ29udGVudExvYWRl',
'ZCcsKCk9PnsKICBjb25zdCBzdGFuZGFsb25lPW1hdGNoTWVkaWEoJyhkaXNwbGF5LW1vZGU6IHN0YW5kYWxvbmUpJykubWF0Y2hlc3x8bmF2aWdhdG9yLnN0',
'YW5kYWxvbmU7CiAgbGV0IGV2PW51bGwsYmFyPW51bGwsc2tpcD1mYWxzZTt0cnl7c2tpcD1EYXRlLm5vdygpLSgrbG9jYWxTdG9yYWdlLmdldEl0ZW0oJ3dw',
'LW5vaW5zdCcpfHwwKTw3Kjg2NGU1fWNhdGNoKGUpe30KICBjb25zdCBzaG93PShodG1sLGFjdGlvbik9PntpZihiYXIpYmFyLnJlbW92ZSgpO2Jhcj1kb2N1',
'bWVudC5jcmVhdGVFbGVtZW50KCdkaXYnKTtiYXIuc3R5bGUuY3NzVGV4dD0ncG9zaXRpb246Zml4ZWQ7Ym90dG9tOjE0cHg7bGVmdDo1MCU7dHJhbnNmb3Jt',
'OnRyYW5zbGF0ZVgoLTUwJSk7ei1pbmRleDo5OTk5MDtiYWNrZ3JvdW5kOiMwZjZiNWM7Y29sb3I6I2ZmZjtwYWRkaW5nOjEwcHggMTRweDtib3JkZXItcmFk',
'aXVzOjE0cHg7Zm9udDo2MDAgMTRweCBzeXN0ZW0tdWksc2Fucy1zZXJpZjtkaXNwbGF5OmZsZXg7Z2FwOjEwcHg7YWxpZ24taXRlbXM6Y2VudGVyO2JveC1z',
'aGFkb3c6MCA2cHggMjRweCAjMDAwNjttYXgtd2lkdGg6OTJ2dztkaXJlY3Rpb246cnRsJztiYXIuaW5uZXJIVE1MPWh0bWwrJzxidXR0b24gc3R5bGU9ImFs',
'bDp1bnNldDtjdXJzb3I6cG9pbnRlcjtvcGFjaXR5Oi44O3BhZGRpbmc6MCA2cHgiPuKclTwvYnV0dG9uPic7YmFyLmxhc3RDaGlsZC5vbmNsaWNrPSgpPT57',
'YmFyLnJlbW92ZSgpO3RyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbSgnd3Atbm9pbnN0JyxTdHJpbmcoRGF0ZS5ub3coKSkpfWNhdGNoKGUpe319O2lmKGFjdGlv',
'biliYXIuZmlyc3RDaGlsZC5vbmNsaWNrPWFjdGlvbjtkb2N1bWVudC5ib2R5LmFwcGVuZENoaWxkKGJhcil9OwogIHdpbmRvdy5hZGRFdmVudExpc3RlbmVy',
'KCdiZWZvcmVpbnN0YWxscHJvbXB0JyxlPT57ZS5wcmV2ZW50RGVmYXVsdCgpO2V2PWU7aWYoc3RhbmRhbG9uZXx8c2tpcClyZXR1cm47c2hvdygnPGJ1dHRv',
'biBzdHlsZT0iYWxsOnVuc2V0O2N1cnNvcjpwb2ludGVyIj7wn5OyINiq2KvYqNmK2Kog2KfZhNiq2LfYqNmK2YIg2LnZhNmJINis2YfYp9iy2YM8L2J1dHRv',
'bj4nLGFzeW5jKCk9PntiYXIucmVtb3ZlKCk7ZXYucHJvbXB0KCk7YXdhaXQgZXYudXNlckNob2ljZS5jYXRjaCgoKT0+e30pO2V2PW51bGx9KX0pOwogIHdp',
'bmRvdy5hZGRFdmVudExpc3RlbmVyKCdhcHBpbnN0YWxsZWQnLCgpPT5iYXImJmJhci5yZW1vdmUoKSk7CiAgaWYoIXN0YW5kYWxvbmUmJiFza2lwJiYvaXBo',
'b25lfGlwYWR8aXBvZC9pLnRlc3QobmF2aWdhdG9yLnVzZXJBZ2VudCkmJiEvY3Jpb3N8Znhpb3MvaS50ZXN0KG5hdmlnYXRvci51c2VyQWdlbnQpKXNob3co',
'JzxzcGFuPtmE2YTYqtir2KjZitiqINi52YTZiSDYp9mE2KPZitmB2YjZhjog2LLYsSDYp9mE2YXYtNin2LHZg9ipINir2YUgwqvYpdi22KfZgdipINil2YTZ',
'iSDYp9mE2LTYp9i02Kkg2KfZhNix2KbZitiz2YrYqcK7PC9zcGFuPicpOwp9KTsKaWYoJ3NlcnZpY2VXb3JrZXInIGluIG5hdmlnYXRvciYmKGxvY2F0aW9u',
'LnByb3RvY29sPT09J2h0dHBzOid8fGxvY2F0aW9uLmhvc3RuYW1lPT09J2xvY2FsaG9zdCcpJiZsb2NhdGlvbi5ob3N0bmFtZSE9PSdzY3JpcHQuZ29vZ2xl',
'LmNvbScmJmxvY2F0aW9uLmhvc3RuYW1lIT09J3NjcmlwdC5nb29nbGV1c2VyY29udGVudC5jb20nKXdpbmRvdy5hZGRFdmVudExpc3RlbmVyKCdsb2FkJywo',
'KT0+bmF2aWdhdG9yLnNlcnZpY2VXb3JrZXIucmVnaXN0ZXIoJ3N3LmpzJyx7c2NvcGU6Jy4vJ30pKTsKfSkoKTsKPC9zY3JpcHQ+Cgo8c2NyaXB0PmlmKHdp',
'bmRvdy5CQl9GT1JDRV9MT0dJTj09PXVuZGVmaW5lZCl3aW5kb3cuQkJfRk9SQ0VfTE9HSU49dHJ1ZTwvc2NyaXB0PjwvaGVhZD4KPGJvZHk+CjxkaXYgY2xh',
'c3M9ImFwcCI+PG5hdiBpZD0ibmF2Ij48L25hdj48bWFpbj48ZGl2IGlkPSJ2aWV3Ij48L2Rpdj48L21haW4+PC9kaXY+CjxkaWFsb2cgaWQ9ImRsZyI+PC9k',
'aWFsb2c+PGRpdiBpZD0idG9hc3QiIHJvbGU9InN0YXR1cyIgaGlkZGVuPjwvZGl2Pgo8c2NyaXB0IHNyYz0iaHR0cHM6Ly9jZG4uanNkZWxpdnIubmV0L25w',
'bS9qc3FyQDEuNC4wL2Rpc3QvanNRUi5qcyI+PC9zY3JpcHQ+CjxzY3JpcHQgc3JjPSJodHRwczovL2NkbmpzLmNsb3VkZmxhcmUuY29tL2FqYXgvbGlicy9x',
'cmNvZGUtZ2VuZXJhdG9yLzEuNC40L3FyY29kZS5taW4uanMiPjwvc2NyaXB0Pgo8c2NyaXB0IHR5cGU9ImFwcGxpY2F0aW9uL2pzb24iIGlkPSJiYXNlIj57',
'Iml0ZW1zIjpbXSwiaGlzdCI6W10sInR4IjpbXSwicGVvcGxlIjpbXX08L3NjcmlwdD4KPHNjcmlwdD4KKCgpPT57CmNvbnN0IEQ9eyLYrtmE2YHZitipINin',
'2YTYtNmF2LMiOiAiU3VuIGJhY2tncm91bmQiLCAi2LXYsdmBIjogIklzc3VlIiwgItin2LPYqtmE2KfZhSDYqNi22KfYudipIjogIkdvb2RzIHJlY2VpcHQi',
'LCAi2KfYs9iq2YTYp9mFINi02K3ZhtipIjogIlNoaXBtZW50IHJlY2VpcHQiLCAi2KrYrdmI2YrZhCDYqNmK2YYg2KfZhNmF2K7YstmG2YrZhiI6ICJUcmFu',
'c2ZlciBiZXR3ZWVuIHdhcmVob3VzZXMiLCAi2KrYrdmI2YrZhCDYtdin2K/YsSI6ICJUcmFuc2ZlciBvdXQiLCAi2KrYrdmI2YrZhCDZiNin2LHYryI6ICJU',
'cmFuc2ZlciBpbiIsICLYpdix2KzYp9i5INiz2YTZitmFINmE2YTZhdiu2LLZhiI6ICJSZXR1cm4gdG8gc3RvY2siLCAi2KXYsdis2KfYuSDYqtin2YTZgSI6',
'ICJEYW1hZ2VkIHJldHVybiIsICLYpdix2KzYp9i5INmE2YTZgdit2LUiOiAiUmV0dXJuIGZvciBpbnNwZWN0aW9uIiwgItiu2LHZiNisINmF2YYg2KfZhNmB',
'2K3YtSI6ICJSZWxlYXNlIGZyb20gaW5zcGVjdGlvbiIsICLYpdix2KzYp9i5INmE2YTYpdi12YTYp9itIjogIlJldHVybiBmb3IgcmVwYWlyIiwgIti52YjY',
'r9ipINmF2YYg2KfZhNil2LXZhNin2K0iOiAiUmV0dXJuIGZyb20gcmVwYWlyIiwgItil2LnYr9in2YUgLyDYqtiv2YjZitixINiq2KfZhNmBIjogIkRhbWFn',
'ZWQgZGlzcG9zYWwiLCAi2KrYs9mI2YrYqSDYrNix2K8g2KjYp9mE2LLZitin2K/YqSI6ICJTdG9jayBhZGp1c3RtZW50ICgrKSIsICLYqtiz2YjZitipINis',
'2LHYryDYqNin2YTYudis2LIiOiAiU3RvY2sgYWRqdXN0bWVudCAoLSkiLCAi2KjYp9mE2LPYp9mE2KgiOiAiTmVnYXRpdmUiLCAi2LHYtdmK2K8g2LXZgdix',
'IjogIk91dCBvZiBzdG9jayIsICLZhdmG2K7Zgdi2IjogIkxvdyIsICLZhdiq2YjZgdixIjogIkluIHN0b2NrIiwgItix2YLZhSDYtdmG2YEg2LrZitixINmF',
'2LnYsdmI2YEiOiAiVW5rbm93biBpdGVtIElEIiwgItin2YTZhdiu2LLZhiDZhtin2YLYtSI6ICJXYXJlaG91c2UgbWlzc2luZyIsICLYsdmC2YUg2KfZhNil',
'2LDZhiDZhtin2YLYtSI6ICJSZWYgTm8uIG1pc3NpbmciLCAi2KfZhNmF2LPYqtmE2YUg2YbYp9mC2LUiOiAiUmVjZWl2ZXIgbWlzc2luZyIsICLYp9mE2YXZ',
'j9iz2YTZkNmR2YUg2YbYp9mC2LUiOiAiSXNzdWVyIG1pc3NpbmciLCAi2KrYrdmI2YrZhCDYutmK2LEg2YXYqtmI2KfYstmGIjogIlVuYmFsYW5jZWQgdHJh',
'bnNmZXIiLCAi2KjYp9mG2KrYuNin2LEg2KfZhNiq2YjZgtmK2LkiOiAiQXdhaXRpbmcgc2lnbmF0dXJlIiwgItmF2LPYp9it2Kkg2KfZhNmF2KrYtdmB2K0g',
'2YXZhdiq2YTYptip2Iwg2KfZhNiq2LrZitmK2LEg2YTZhSDZitmP2K3Zgdi4IjogIkJyb3dzZXIgc3RvcmFnZSBpcyBmdWxsLCB0aGUgY2hhbmdlIHdhcyBu',
'b3Qgc2F2ZWQiLCAi2YTZhSDZitiq2YUg2KfZhNit2YHYuCDYo9mIINin2YTZgtix2KfYodipIjogIkNvdWxkIG5vdCBzYXZlIG9yIHJlYWQiLCAi2YLYp9i5',
'2K/YqSDYp9mE2KjZitin2YbYp9iqINin2YXYqtmE2KPYqiI6ICJEYXRhYmFzZSBpcyBmdWxsIiwgItin2YTYrdmB2Lgg2YTZhSDZitiq2YUuINiq2KPZg9iv',
'INmF2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE2KrYudiv2YrZhCI6ICJOb3Qgc2F2ZWQuIENoZWNrIHlvdXIgY29ubmVjdGlv',
'biBhbmQgZWRpdCBwZXJtaXNzaW9uIiwgItmE2KciOiAiTm8iLCAi2KrYudiw2LEg2YLYsdin2KHYqSDYp9mE2KjZitin2YbYp9iqLiDYp9mE2KPYsdi12K/Y',
'qSDYp9mE2YXYudix2YjYttipINmC2K8g2YTYpyDYqtmD2YjZhiDZhdit2K/Yq9ipIjogIkNvdWxkIG5vdCByZWFkIHRoZSBkYXRhLiBCYWxhbmNlcyBzaG93',
'biBtYXkgYmUgb3V0IG9mIGRhdGUiLCAi2KrYrNin2YjYstiqIDEwMDAg2K3YsdmD2Kkg2YHZiiDYtNmH2LEiOiAiTW9yZSB0aGFuIDEwMDAgbW92ZW1lbnRz',
'IGluIG1vbnRoIiwgItin2YTYo9ix2LXYr9ipINmC2K8g2KrZg9mI2YYg2YbYp9mC2LXYqSI6ICJiYWxhbmNlcyBtYXkgYmUgaW5jb21wbGV0ZSIsICLZhNmF',
'INmG2LXZhCDZhNmC2KfYudiv2Kkg2KfZhNio2YrYp9mG2KfYqiDYqNi52K8iOiAiVGhlIGRhdGFiYXNlIGhhcyBub3QgcmVzcG9uZGVkIHlldCIsICLZhNmI',
'2K3YqSDYp9mE2KrYrdmD2YUiOiAiRGFzaGJvYXJkIiwgItin2YTYo9i12YbYp9mBIjogIkl0ZW1zIiwgItit2LHZg9ipINis2K/Zitiv2KkiOiAiTmV3IG1v',
'dmVtZW50IiwgItmF2LPYrSDZiNis2LHYryI6ICJTY2FuICYgY291bnQiLCAi2K3Yp9mE2Kkg2KfZhNmF2K7YstmI2YYiOiAiU3RvY2sgc3RhdHVzIiwgItin',
'2YTYs9is2YQiOiAiSGlzdG9yeSIsICLYqtmC2LHZitixINin2YTYp9iz2KrZh9mE2KfZgyI6ICJDb25zdW1wdGlvbiByZXBvcnQiLCAi2LnZh9iv2Kkg2KfZ',
'hNij2K/ZiNin2KoiOiAiVG9vbCBjdXN0b2R5IiwgItmF2YTYtdmC2KfYqiI6ICJMYWJlbHMiLCAi2KgiOiAiQiIsICLZhdiu2KfYstmGINio2YbYqNin2YYi',
'OiAiQmVuYmFuIFN0b3JlcyIsICLZhdiq2LXZhCDYqNin2YTYtNmK2KoiOiAiQ29ubmVjdGVkIHRvIHRoZSBzaGVldCIsICLZhdiq2LXZhNiMINin2YTYrdix',
'2YPYp9iqINmF2K3ZgdmI2LjYqSI6ICJDb25uZWN0ZWQsIG1vdmVtZW50cyBzYXZlZCIsICLZhtiz2K7YqSDYudmE2Ykg2YfYsNinINin2YTYrNmH2KfYsiI6',
'ICJDb3B5IG9uIHRoaXMgZGV2aWNlIiwgItis2KfYsdmKINiq2K3ZhdmK2YQg2KfZhNit2LHZg9in2KoiOiAiTG9hZGluZyBtb3ZlbWVudHMiLCAi2YTYpyDY',
'qtmI2KzYryDYqNmK2KfZhtin2KoiOiAiTm8gZGF0YSIsICLYp9mE2YXYrtiy2YbZitmGIjogIkJvdGggd2FyZWhvdXNlcyIsICLZhdiu2LLZhiI6ICJXYXJl',
'aG91c2UiLCAi2YjYrdiv2KkiOiAidW5pdHMiLCAi2LXZhtmBINmB2YjZgiDYp9mE2K3YryI6ICJpdGVtcyBhYm92ZSBtaW5pbXVtIiwgItiq2KfZhNmBINix',
'2KfYrNi5IjogIkRhbWFnZWQgcmV0dXJuZWQiLCAi2LPZhNmK2YUg2LHYp9is2LkiOiAiU2VydmljZWFibGUgcmV0dXJuZWQiLCAi2LnYr9ivINin2YTYo9i1',
'2YbYp9mBIjogIkl0ZW0gY291bnQiLCAi2YjYrdiv2KfYqiDZhdiq2KfYrdipIjogIkF2YWlsYWJsZSB1bml0cyIsICLYp9mE2YXYtdix2YjZgSI6ICJJc3N1',
'ZWQiLCAi2KrYp9mE2YEg2YXZiNis2YjYryI6ICJEYW1hZ2VkIG9uIGhhbmQiLCAi2YXZhtiu2YHYtiDYo9mIINi12YHYsSI6ICJMb3cgb3IgemVybyIsICLY',
'tdit2Kkg2KfZhNmF2K7YstmI2YY6INmG2LPYqNipINin2YTYo9i12YbYp9mBINmB2YjZgiDYp9mE2K3YryDYp9mE2KPYr9mG2YkiOiAiU3RvY2sgaGVhbHRo',
'OiBzaGFyZSBvZiBpdGVtcyBhYm92ZSBtaW5pbXVtIGxldmVsIiwgItin2LbYuti3INi52YTZiSDZhdiu2LLZhiDZhNiq2LXZgdmK2Kkg2KfZhNmE2YjYrdip',
'IjogIkNsaWNrIGEgd2FyZWhvdXNlIHRvIGZpbHRlciB0aGUgZGFzaGJvYXJkIiwgItit2KfZhNipINin2YTYo9i12YbYp9mBIjogIkl0ZW0gc3RhdHVzIiwg',
'ItmB2YoiOiAiaW4iLCAi2KfZhNit2LHZg9ipINin2YTYtNmH2LHZitipIjogIk1vbnRobHkgbW92ZW1lbnQiLCAi2KPZg9ir2LEg2KfZhNij2LXZhtin2YEg',
'2LXYsdmB2YvYpyI6ICJNb3N0IGlzc3VlZCBpdGVtcyIsICLYo9i12YbYp9mBINmF2LPYqtmH2YTZg9ipINmI2LHYtdmK2K/Zh9inINmG2KfZgti1IjogIkNv',
'bnN1bWVkIGl0ZW1zIHJ1bm5pbmcgbG93IiwgItmE2Kcg2KrZiNis2K8g2KPYtdmG2KfZgSDZhtin2YLYtdipINmF2YYg2KfZhNmF2LPYqtmH2YTZg9ipIjog',
'Ik5vIGNvbnN1bWVkIGl0ZW1zIGFyZSBydW5uaW5nIGxvdyIsICLYrdix2YPYp9iqINiq2K3Yqtin2Kwg2YXYsdin2KzYudipIjogIk1vdmVtZW50cyB0byBy',
'ZXZpZXciLCAi2KXYsNmGIjogIlJlZiIsICLYp9mE2LPYp9io2YIiOiAiUHJldmlvdXMiLCAi2LXZgdit2KkiOiAiUGFnZSIsICLZhdmGIjogIm9mIiwgItmG',
'2KrZitis2KkiOiAicmVzdWx0cyIsICLYp9mE2KrYp9mE2YoiOiAiTmV4dCIsICLYp9mE2YPZiNivIjogIkNvZGUiLCAi2KfZhNmI2LXZgSI6ICJEZXNjcmlw',
'dGlvbiIsICLYp9mE2YjYrdiv2KkiOiAiVW5pdCIsICLYp9mE2KXYrNmF2KfZhNmKIjogIlRvdGFsIiwgItin2YTZhdmI2YLYuSI6ICJMb2NhdGlvbiIsICLY',
'p9mE2K3Yp9mE2KkiOiAiU3RhdHVzIiwgItmE2Kcg2KrZiNis2K8g2KPYtdmG2KfZgSDZhdi32KfYqNmC2KkiOiAiTm8gbWF0Y2hpbmcgaXRlbXMiLCAi2KjY',
'rdirINio2KfZhNmD2YjYryDYo9mIINin2YTZiNi12YEg2KPZiCDYp9mE2YXZiNmC2LkiOiAiU2VhcmNoIGJ5IGNvZGUsIGRlc2NyaXB0aW9uIG9yIGxvY2F0',
'aW9uIiwgItin2YTZg9mEIjogIkFsbCIsICLYtdmG2YEg2KzYr9mK2K8iOiAiTmV3IGl0ZW0iLCAi2KrYtdiv2YrYsSDYp9mE2KPYsdi12K/YqSI6ICJFeHBv',
'cnQgYmFsYW5jZXMiLCAi2KfZhNmF2K7YstmGIjogIldhcmVob3VzZSIsICLZhdiq2KfYrSI6ICJBdmFpbGFibGUiLCAi2YHYrdi1IjogIkluc3BlY3Rpb24i',
'LCAi2KXYtdmE2KfYrSI6ICJSZXBhaXIiLCAi2KrYp9mE2YEiOiAiRGFtYWdlZCIsICLYqtiz2KzZitmEINit2LHZg9ipIjogIlJlY29yZCBtb3ZlbWVudCIs',
'ICLYqti52K/ZitmEINin2YTYtdmG2YEiOiAiRWRpdCBpdGVtIiwgItil2LrZhNin2YIiOiAiQ2xvc2UiLCAi2KLYrtixINin2YTYrdix2YPYp9iqIjogIlJl',
'Y2VudCBtb3ZlbWVudHMiLCAi2KfZhNiq2KfYsdmK2K4iOiAiRGF0ZSIsICLYp9mE2K3YsdmD2KkiOiAiTW92ZW1lbnQiLCAi2KfZhNmD2YXZitipIjogIlF0',
'eSIsICLYp9mE2LPZitix2YrYp9mEIjogIlNlcmlhbCBOby4iLCAi2YTYpyDYqtmI2KzYryDYrdix2YPYp9iqINmE2YfYsNinINin2YTYtdmG2YEiOiAiTm8g',
'bW92ZW1lbnRzIGZvciB0aGlzIGl0ZW0iLCAi2KrYudiv2YrZhCDYtdmG2YEiOiAiRWRpdCBpdGVtIiwgItmD2YjYryDYp9mE2LXZhtmBIjogIkl0ZW0gY29k',
'ZSIsICLYp9mE2K3YryDYp9mE2KPYr9mG2YkgKNmB2KfYsdi6IjogIk1pbmltdW0gbGV2ZWwgKGVtcHR5IiwgItin2YTZhdmI2YLYuSDZgdmKIjogIkxvY2F0',
'aW9uIGluIiwgItix2LXZitivIjogIkJhbGFuY2UiLCAi2K3Zgdi4IjogIlNhdmUiLCAi2KXZhNi62KfYoSI6ICJDYW5jZWwiLCAi2KfYrtiq2LEiOiAiU2Vs',
'ZWN0IiwgItin2YTZhdiq2KfYrSI6ICJBdmFpbGFibGUiLCAi2YTYpyDZitmI2KzYryDYtdmG2YEg2KjZh9iw2Kcg2KfZhNix2YLZhSDYo9mIINin2YTZg9mI',
'2K8iOiAiTm8gaXRlbSB3aXRoIHRoaXMgSUQgb3IgY29kZSIsICLYp9mD2KrYqCDYsdmC2YUg2KfZhNi12YbZgSDYo9mIINin2YTZg9mI2K8g2KPZiCDYrNiy',
'2KEg2YXZhiDYp9mE2YjYtdmBINmI2KfYrtiq2LEiOiAiVHlwZSB0aGUgaXRlbSBJRCwgY29kZSBvciBwYXJ0IG9mIHRoZSBkZXNjcmlwdGlvbiBhbmQgcGlj',
'ayBpdCIsICLYo9mG2YjYp9i5INij2K7YsdmJIjogIk90aGVyIHR5cGVzIiwgItin2YTYtdmG2YEiOiAiSXRlbSIsICLZhdmGINmF2K7YstmGIjogIkZyb20g',
'd2FyZWhvdXNlIiwgItix2YLZhSDYpdiw2YYg2KfZhNi12LHZgSI6ICJJc3N1ZSB2b3VjaGVyIE5vLiIsICLYp9mE2YXYs9iq2YTZhSI6ICJSZWNlaXZlZCBi',
'eSIsICLYp9mE2YXZj9iz2YTZkNmR2YUiOiAiSGFuZGVkIG92ZXIgYnkiLCAi2K3Yp9mE2Kkg2KfZhNi12YbZgSI6ICJDb25kaXRpb24iLCAi2KfZhNix2YLZ',
'hSDYp9mE2KrYs9mE2LPZhNmKIjogIlNlcmlhbCBudW1iZXIiLCAi2KfZhNmF2YjZgti5IC8g2KfZhNmI2KzZh9ipIjogIkxvY2F0aW9uIC8gZGVzdGluYXRp',
'b24iLCAi2YXZhNin2K3YuNin2KoiOiAiTm90ZXMiLCAi2KrZiNmC2YrYuSDZgdix2YrZgiDYp9mE2YXYs9iq2YjYr9i5IjogIldhcmVob3VzZSB0ZWFtIHNp',
'Z25lZCIsICLYqtmI2YLZiti5INin2YTZg9mH2LHYqNin2KEiOiAiRWxlY3RyaWNhbCB0ZWFtIHNpZ25lZCIsICLYqtiz2KzZitmEINin2YTYrdix2YPYqSI6',
'ICJTYXZlIG1vdmVtZW50IiwgIti12YjZkdixINmF2YTYtdmCIjogIlBob3RvZ3JhcGggdGhlIiwgItin2YTYrtin2LUg2KjYp9mE2LXZhtmBIjogImxhYmVs',
'IG9mIHRoZSBpdGVtIiwgIti12YjZkdixINmD2YjYryI6ICJTY2FuIiwgItmD2KfZhdmK2LHYpyDZhdio2KfYtNix2KkiOiAiTGl2ZSBjYW1lcmEiLCAi2KPZ',
'iCDYp9mD2KrYqCDYp9mE2LHZgtmFIC8g2KfZhNmD2YjYr9iMINij2Ygg2KfYs9iq2K7Yr9mFINmC2KfYsdimINin2YTYqNin2LHZg9mI2K8iOiAiT3IgdHlw',
'ZSB0aGUgSUQgLyBjb2RlLCBvciB1c2UgYSBiYXJjb2RlIHJlYWRlciIsICLYqNit2KsiOiAiU2VhcmNoIiwgIti62YrYsSDZhdiz2KzZhCI6ICJOb3QgcmVj',
'b3JkZWQiLCAi2LHYtdmK2K8g2KfZhNmG2LjYp9mFINmB2YoiOiAiU3lzdGVtIGJhbGFuY2UgaW4iLCAi2KfZhNi52K/YryDYp9mE2YHYudmE2YoiOiAiQWN0',
'dWFsIGNvdW50IiwgItin2YTZgtin2KbZhSDYqNin2YTYrNix2K8iOiAiQ291bnRlZCBieSIsICLYp9i52KrZhdin2K8g2KfZhNis2LHYryI6ICJDb25maXJt',
'IGNvdW50IiwgIti12LHZgSDYo9mIINin2LPYqtmE2KfZhSDZh9iw2Kcg2KfZhNi12YbZgSI6ICJJc3N1ZSBvciByZWNlaXZlIHRoaXMgaXRlbSIsICLYqtmB',
'2KfYtdmK2YTZhyI6ICJEZXRhaWxzIiwgItin2YTYtdmG2YEg2KfZhNmF2YXYs9mI2K0iOiAiU2Nhbm5lZCBpdGVtIiwgItin2YXYs9itINmD2YjYryDYp9mE',
'2LXZhtmBINmE2YrYuNmH2LEg2LHYtdmK2K/ZhyDZiNmF2YjZgti52YfYjCDYq9mFINiz2KzZkdmEINin2YTYudiv2K8g2KfZhNmB2LnZhNmKIjogIlNjYW4g',
'YW4gaXRlbSBjb2RlIHRvIHNlZSBpdHMgYmFsYW5jZSBhbmQgbG9jYXRpb24sIHRoZW4gZW50ZXIgdGhlIGFjdHVhbCBjb3VudCIsICLYrNmE2LPYqSDYp9mE',
'2KzYsdivIjogIkNvdW50IHNlc3Npb24iLCAi2KjYr9ihINis2YTYs9ipINis2K/Zitiv2KkiOiAiU3RhcnQgbmV3IHNlc3Npb24iLCAi2KfZhNmG2LjYp9mF',
'IjogIlN5c3RlbSIsICLYp9mE2YHYudmE2YoiOiAiQWN0dWFsIiwgItin2YTZgdix2YIiOiAiRGlmZmVyZW5jZSIsICLZhNmFINmK2KrZhSDYrNix2K8g2KPZ',
'iiDYtdmG2YEg2KjYudivIjogIk5vIGl0ZW1zIGNvdW50ZWQgeWV0IiwgItmE2Kcg2YrZiNis2K8g2LXZhtmBINio2KfZhNmD2YjYryI6ICJObyBpdGVtIHdp',
'dGggY29kZSIsICLYp9mE2YPYp9mF2YrYsdinINin2YTZhdio2KfYtNix2Kkg2LrZitixINmF2KrYp9it2Kkg2YfZhtinLiDYp9iz2KrYrtiv2YUg2LLYsSDC',
'q9i12YjZkdixINmD2YjYryI6ICJMaXZlIGNhbWVyYSBpcyBub3QgYXZhaWxhYmxlIGhlcmUuIFVzZSB0aGUgYnV0dG9uIFwiU2NhbiIsICLCuyI6ICJcIiIs',
'ICLZhNmFINij2KrYudix2YEg2LnZhNmJINin2YTZg9mI2K8uINmC2LHZkdioINin2YTZg9in2YXZitix2Kcg2YjYtdmI2ZHYsSDZgdmKINil2LbYp9ih2Kkg',
'2KPZiNi22K0iOiAiQ29kZSBub3QgcmVjb2duaXNlZC4gTW92ZSBjbG9zZXIgYW5kIHRha2UgdGhlIHBob3RvIGluIGJldHRlciBsaWdodCIsICLYqti52LDY',
'sSDZgdiq2K0g2KfZhNi12YjYsdipIjogIkNvdWxkIG5vdCBvcGVuIHRoZSBpbWFnZSIsICLYqtit2Kog2KfZhNmB2K3YtSI6ICJVbmRlciBpbnNwZWN0aW9u',
'IiwgItiq2K3YqiDYp9mE2KXYtdmE2KfYrSI6ICJVbmRlciByZXBhaXIiLCAi2KXYrNmF2KfZhNmKINmB2LnZhNmKIjogIlRvdGFsIHBoeXNpY2FsIiwgItix',
'2YLZhSDYp9mE2KXYsNmGIjogIlJlZiBOby4iLCAi2KfZhNiq2K3ZgtmCIjogIkNoZWNrIiwgItiz2KzZhCI6ICJMb2ciLCAi2LPZhNmK2YUiOiAiT0siLCAi',
'2YXZhiDYp9mE2LTZitiqIjogIkZyb20gdGhlIHNoZWV0IiwgItiq2YUg2KfZhNiq2YjZgtmK2LkiOiAiTWFyayBzaWduZWQiLCAi2KjYrdirINio2KfZhNi1',
'2YbZgSDYo9mIINix2YLZhSDYp9mE2KXYsNmGINij2Ygg2KfZhNmF2LPYqtmE2YUg2KPZiCDYp9mE2YXZiNmC2Lkg2KPZiCDYp9mE2LPZitix2YrYp9mEIjog',
'IlNlYXJjaCBieSBpdGVtLCByZWYgTm8uLCByZWNlaXZlciwgbG9jYXRpb24gb3Igc2VyaWFsIiwgItiq2LXYr9mK2LEg2KfZhNiz2KzZhCI6ICJFeHBvcnQg',
'bG9nIiwgItin2LfZhNioINmB2YjYsdmL2KciOiAiT3JkZXIgbm93IiwgItin2LfZhNioINmC2LHZitio2YvYpyI6ICJPcmRlciBzb29uIiwgItin2YTYtNmH',
'2LEiOiAiTW9udGgiLCAi2KrYtdiv2YrYsSDYp9mE2KrZgtix2YrYsSI6ICJFeHBvcnQgcmVwb3J0IiwgItil2KzZhdin2YTZiiDYp9mE2LXYsdmBIjogIlRv',
'dGFsIGlzc3VlZCIsICLZhdix2KrYrNi52KfYqiDYtdin2YTYrdipIjogIlVzYWJsZSByZXR1cm5zIiwgIti12KfZgdmKINmF2YbYsCDYqNiv2KfZitipINin',
'2YTYs9mG2KkiOiAiTmV0IHNpbmNlIEphbnVhcnkiLCAi2KPYtdmG2KfZgSDYqtit2KrYp9isINi32YTYqCI6ICJJdGVtcyB0byByZW9yZGVyIiwgIti12LHZ',
'gSDYp9mE2LTZh9ixIjogIklzc3VlZCB0aGlzIG1vbnRoIiwgItmF2LHYqtis2LkiOiAiUmV0dXJuZWQiLCAi2LXYp9mB2YoiOiAiTmV0IiwgItmF2YbYsCDY',
'qNiv2KfZitipINin2YTYs9mG2KkiOiAiWWVhciB0byBkYXRlIiwgItin2YTZhdiq2YjYs9i3INin2YTYtNmH2LHZiiI6ICJNb250aGx5IGF2ZXJhZ2UiLCAi',
'2KfZhNix2LXZitivIjogIkJhbGFuY2UiLCAi2LTZh9mI2LEg2KfZhNiq2LrYt9mK2KkiOiAiTW9udGhzIG9mIGNvdmVyIiwgItiq2YbYqNmK2Ycg2KfZhNi3',
'2YTYqCI6ICJSZW9yZGVyIGFsZXJ0IiwgItmE2Kcg2YrZiNis2K8g2LXYsdmBINij2Ygg2KfYsdiq2KzYp9i5INmB2Yog2YfYsNmHINin2YTZgdiq2LHYqSI6',
'ICJObyBpc3N1ZXMgb3IgcmV0dXJucyBpbiB0aGlzIHBlcmlvZCIsICLYtdin2YHZiiDYp9mE2KfYs9iq2YfZhNin2YMiOiAiTmV0IGNvbnN1bXB0aW9uIiwg',
'Itin2YTYtdix2YEg4oiSINin2YTZhdix2KrYrNi5INin2YTYtdin2YTYrS4gwqvYp9i32YTYqCDZgtix2YrYqNmL2KfCuyDYudmG2K/ZhdinINiq2LrYt9mK',
'INin2YTZg9mF2YrYqSDYo9mC2YQg2YXZhiI6ICJJc3N1ZSDiiJIgdXNhYmxlIHJldHVybnMuIFwiT3JkZXIgc29vblwiIHdoZW4gdGhlIHN0b2NrIGNvdmVy',
'cyBsZXNzIHRoYW4iLCAi2LTZh9ixICjZhdiv2Kkg2KfZhNiq2YjYsdmK2K8g2KfZhNmF2YHYqtix2LbYqSDZgdmKINin2YTYtNmK2KoiOiAibW9udGgocykg',
'KGxlYWQgdGltZSBhc3N1bWVkIGluIHRoZSBzaGVldCIsICLYqtiz2YTZitmFINi52YfYr9ipIjogIkhhbmQgb3V0IGEgdG9vbCIsICLZg9mI2K8g2KfZhNij',
'2K/Yp9ipIjogIlRvb2wgY29kZSIsICLYp9mE2KPYr9in2KkgLyDYp9mE2KzZh9in2LIiOiAiVG9vbCAvIGluc3RydW1lbnQiLCAi2KrYp9ix2YrYriDYp9mE',
'2LXYsdmBIjogIklzc3VlIGRhdGUiLCAi2YXZiNi52K8g2KfZhNil2LHYrNin2Lkg2KfZhNmF2KrZiNmC2LkiOiAiRXhwZWN0ZWQgcmV0dXJuIGRhdGUiLCAi',
'2KrYs9is2YrZhCDYp9mE2LnZh9iv2KkiOiAiU2F2ZSBjdXN0b2R5IiwgItin2YTYo9iv2KfYqSI6ICJUb29sIiwgItin2YTZhdiv2Kkg2KjYp9mE2KPZitin',
'2YUiOiAiRGF5cyIsICLYsdis2LnYqiI6ICJSZXR1cm5lZCBvbiIsICLZhdiq2KPYrtix2KkiOiAiT3ZlcmR1ZSIsICLZgdmKINin2YTYudmH2K/YqSI6ICJJ',
'biBjdXN0b2R5IiwgItin2LPYqtmE2KfZhSI6ICJSZWNlaXZlIGJhY2siLCAi2YTYpyDYqtmI2KzYryDYudmH2K8g2YXYs9is2YTYqSDYqNi52K8iOiAiTm8g',
'Y3VzdG9keSByZWNvcmRzIHlldCIsICLYrdmB2Lgg2YXZhNi12YLYp9iqINin2YTYtdmB2K3YqSDZg9i12YjYsdipIjogIlNhdmUgdGhpcyBwYWdlJ3MgbGFi',
'ZWxzIGFzIGFuIGltYWdlIiwgItin2YTZhdmE2LXZgtin2Kog2KjZhtmB2LMg2LXZiti62Kkg2KfZhNi02YrYqtiMINmB2KfZhNmF2YTYtdmC2KfYqiDYp9mE',
'2YXYt9io2YjYudipINmC2KjZhCDZg9iv2Ycg2KrYtNiq2LrZhCI6ICJMYWJlbHMgdXNlIHRoZSBzYW1lIGZvcm1hdCBhcyB0aGUgc2hlZXQsIHNvIGxhYmVs',
'cyBhbHJlYWR5IHByaW50ZWQga2VlcCB3b3JraW5nIiwgItiq2LnYsNixINin2YTYrdmB2Lgg2YfZhtinIjogIkNvdWxkIG5vdCBzYXZlIGhlcmUiLCAi2KfZ',
'hNit2YHYuCDYutmK2LEg2YXYqtin2K0g2YHZiiDZh9iw2Kcg2KfZhNi52LHYtiI6ICJTYXZpbmcgaXMgbm90IGF2YWlsYWJsZSBpbiB0aGlzIHZpZXciLCAi',
'2YbYudmFIjogIlllcyIsICLYqtij2YPZitivINin2YTYpdmE2LrYp9ihIjogIkNvbmZpcm0gY2FuY2VsIiwgItin2K7YqtixINin2YTZgtin2KbZhSDYqNin',
'2YTYrNix2K8iOiAiU2VsZWN0IHdobyBjb3VudGVkIiwgItis2LHYryI6ICJDb3VudCIsICLYp9mE2LHYtdmK2K8g2YXYt9in2KjZgiI6ICJCYWxhbmNlIG1h',
'dGNoZXMiLCAi2KrZhSDYqtiz2KzZitmEINiq2LPZiNmK2Kkg2KfZhNis2LHYryI6ICJDb3VudCBhZGp1c3RtZW50IHNhdmVkIiwgItin2K7YqtixINi12YbZ',
'gdmL2Kcg2LXYrdmK2K3Zi9inIjogIlNlbGVjdCBhIHZhbGlkIGl0ZW0iLCAi2KfZhNmD2YXZitipINmK2KzYqCDYo9mGINiq2LLZitivINi52YYg2LXZgdix',
'IjogIlF1YW50aXR5IG11c3QgYmUgbW9yZSB0aGFuIHplcm8iLCAi2KfYrtiq2LEg2KfZhNmF2LPYqtmE2YUg2YjYp9mE2YXZj9iz2YTZkNmR2YUiOiAiU2Vs',
'ZWN0IHJlY2VpdmVyIGFuZCBpc3N1ZXIiLCAi2KfZhNmD2YXZitipINij2YPYqNixINmF2YYg2KfZhNmF2KrYp9itIjogIlF1YW50aXR5IGlzIG1vcmUgdGhh',
'biBhdmFpbGFibGUiLCAi2KrZhSDYqtiz2KzZitmEIjogIlNhdmVkOiIsICLZh9iw2Kcg2KfZhNmD2YjYryDZhdiz2KrYrtiv2YUg2YXZhiDZgtio2YQiOiAi',
'VGhpcyBjb2RlIGlzIGFscmVhZHkgdXNlZCIsICLYqtmFINin2YTYrdmB2LgiOiAiU2F2ZWQiLCAi2KfYrtiq2LEg2KfZhNmF2LPYqtmE2YUiOiAiU2VsZWN0',
'IHRoZSByZWNlaXZlciIsICLYqtmFINiq2LPYrNmK2YQg2KfZhNi52YfYr9ipIjogIkN1c3RvZHkgc2F2ZWQiLCAi2YXYs9itINmI2KzYsdivIFFSIjogIlFS',
'IHNjYW4gJiBjb3VudCIsICLZhdmE2LXZgtin2KogUVIiOiAiUVIgbGFiZWxzIiwgItiq2LnYr9mK2YQiOiAiRWRpdCIsICLYqtiz2KzZitmEIjogIlNhdmUi',
'LCAi2LXZhtmBIjogIml0ZW0iLCAi2KzYsdivIFFSIjogIlFSIGNvdW50In07Ck9iamVjdC5hc3NpZ24oRCx7Itin2YTYo9ix2LXYr9ipIjoiQmFsYW5jZXMi',
'LCLYp9mE2LPZhtipIjoiWWVhciIsItin2YTYtNmH2LEiOiJNb250aCIsItmD2YQg2KfZhNiz2YbZiNin2KoiOiJBbGwgeWVhcnMiLCLZg9mEINin2YTYtNmH',
'2YjYsSI6IkFsbCBtb250aHMiLCLZhdmGINmK2YjZhSI6IkZyb20iLCLYpdmE2Ykg2YrZiNmFIjoiVG8iLCLYp9mE2LnYsdi2INio2YAiOiJWaWV3IGJ5Iiwi',
'2KrZhNmC2KfYptmKIjoiQXV0byIsItmK2YjZhSI6IkRheSIsItiz2YbYqSI6IlllYXIiLCLYp9mE2YrZiNmFIjoiVG9kYXkiLCLZh9iw2Kcg2KfZhNi02YfY',
'sSI6IlRoaXMgbW9udGgiLCLZh9iw2Ycg2KfZhNiz2YbYqSI6IlRoaXMgeWVhciIsItin2YTZgdiq2LHYqSDYp9mE2YXYudix2YjYttipIjoiUGVyaW9kIHNo',
'b3duIiwi2LHYtdmK2K8g2KPZiNmEINin2YTZgdiq2LHYqSI6Ik9wZW5pbmcgYmFsYW5jZSIsItil2KzZhdin2YTZiiDYp9mE2YjYp9ix2K8iOiJUb3RhbCBp',
'biIsItil2KzZhdin2YTZiiDYp9mE2LXYp9iv2LEiOiJUb3RhbCBvdXQiLCLYsdi12YrYryDYotiu2LEg2KfZhNmB2KrYsdipIjoiQ2xvc2luZyBiYWxhbmNl',
'Iiwi2YjYrdiv2KfYqiDZhdiq2KfYrdipICjYotiu2LEg2KfZhNmB2KrYsdipKSI6IkF2YWlsYWJsZSB1bml0cyAocGVyaW9kIGVuZCkiLCLZgdit2YjYtdin',
'2Kog2KfZhNmF2LfYp9io2YLYqSI6IlJlY29uY2lsaWF0aW9uIGNoZWNrcyIsItiq2YLYr9mK2LHZiiI6IkVzdGltYXRlZCIsItmB2LnZhNmKIjoiQWN0dWFs',
'Iiwi2KrZgdi12YrZhCDYp9mE2KPYtdmG2KfZgSI6Ikl0ZW0gZGV0YWlsIiwi2KrYtdiv2YrYsSBFeGNlbC9DU1YiOiJFeHBvcnQgRXhjZWwvQ1NWIiwi2KfZ',
'hNmB2KrYsdipIjoiUGVyaW9kIiwi2YjYp9ix2K8iOiJJbiIsItmF2LHYqtis2Lkg2LPZhNmK2YUiOiJSZXR1cm5lZCBPSyIsIti12LHZgSI6Iklzc3VlIiwi',
'2KLYrtixINin2YTZgdiq2LHYqSI6IkNsb3NpbmciLCLYo9mI2YQg2KfZhNmB2KrYsdipIjoiT3BlbmluZyIsItin2LPYqtmE2KfZhSI6IlJlY2VpcHQiLCLY',
'qtit2YjZitmEINmI2KfYsdivIjoiVHJhbnNmZXIgaW4iLCLYqtit2YjZitmEINi12KfYr9ixIjoiVHJhbnNmZXIgb3V0Iiwi2KrYs9mI2YrYqSAo4oiSKSI6',
'IkFkanVzdCAo4oiSKSIsItiq2KfZhNmBINix2KfYrNi5IjoiRGFtYWdlZCByZXR1cm5lZCIsItil2LjZh9in2LEg2KfZhNij2LXZhtin2YEg2KjYr9mI2YYg',
'2K3YsdmD2KkiOiJTaG93IGl0ZW1zIHdpdGggbm8gbW92ZW1lbnQiLCLYpdmG2LTYp9ihINit2LPYp9ioINin2YTZhdiv2YrYsSI6IkNyZWF0ZSBhZG1pbiBh',
'Y2NvdW50Iiwi2KrYs9is2YrZhCDYp9mE2K/YrtmI2YQiOiJTaWduIGluIn0pOwpPYmplY3QuYXNzaWduKEQseyLYs9mG2K/Yp9iqINin2YTYudmH2K/YqSI6',
'ICJDdXN0b2R5IGZvcm1zIiwgItiz2YbYryDYudmH2K/YqSDYrNiv2YrYryI6ICJOZXcgY3VzdG9keSBmb3JtIiwgItiz2YbYryDZiNin2K3YryDZhdmF2YPZ',
'hiDZiti22YUg2KPYtdmG2KfZgSDZg9iq2YrYsdiMINmE2YPZhCDYtdmG2YEg2LXZiNix2KnYjCDZiNmK2KrYt9io2Lkg2YTZhNiq2YjZgtmK2LkiOiAiT25l',
'IGZvcm0gY2FuIGhvbGQgbWFueSBpdGVtcywgZWFjaCB3aXRoIGEgcGhvdG8sIGFuZCBpcyBwcmludGVkIGZvciBzaWduYXR1cmVzIiwgItix2YLZhSDYp9mE',
'2LPZhtivIjogIkZvcm0gTm8uIiwgIti52K/YryDYp9mE2KjZhtmI2K8iOiAiSXRlbXMiLCAi2YHZiiDYp9mE2LnZh9iv2KkiOiAiSW4gY3VzdG9keSIsICLY',
'sdis2Lkg2KzYstihIjogIlBhcnRseSByZXR1cm5lZCIsICLYsdis2LnYqiDZg9mE2YfYpyI6ICJBbGwgcmV0dXJuZWQiLCAi2LnYsdi2INmI2LfYqNin2LnY',
'qSI6ICJWaWV3ICYgcHJpbnQiLCAi2YTYpyDYqtmI2KzYryDYs9mG2K/Yp9iqINi52YfYr9ipINio2LnYryI6ICJObyBjdXN0b2R5IGZvcm1zIHlldCIsICLY',
'p9mE2KPYr9in2KkgLyDYp9mE2LXZhtmBIjogIlRvb2wgLyBpdGVtIiwgItmE2Kcg2KrZiNis2K8g2LXZiNix2KkiOiAiTm8gcGhvdG8iLCAi2KrYutmK2YrY',
'sSDYp9mE2LXZiNix2KkiOiAiQ2hhbmdlIHBob3RvIiwgIti12YjZkdixINij2Ygg2KfYrtiq2LEg2LXZiNix2KkiOiAiVGFrZSBvciBjaG9vc2UgYSBwaG90',
'byIsICLYrdiw2YEg2KfZhNio2YbYryI6ICJSZW1vdmUgaXRlbSIsICLYpdi22KfZgdipINio2YbYryI6ICJBZGQgaXRlbSIsICLYrdmB2Lgg2KfZhNiz2YbY',
'ryI6ICJTYXZlIGZvcm0iLCAi2KfZhNmF2LPYqtmE2YUiOiAiUmVjZWl2ZXIiLCAi2LfYqNin2LnYqSDZhNmE2KrZiNmC2YrYuSI6ICJQcmludCBmb3Igc2ln',
'bmF0dXJlcyIsICLYqtiz2KzZitmEINin2YTYpdix2KzYp9i5IjogIlJlY29yZCByZXR1cm4iLCAi2LHYrNi5IjogIlJldHVybmVkIiwgItit2LDZgSDYp9mE',
'2LPZhtivIjogIkRlbGV0ZSBmb3JtIiwgItiq2KPZg9mK2K8g2K3YsNmBINin2YTYs9mG2K8iOiAiQ29uZmlybSBkZWxldGUiLCAi2KfZhNio2YbYryI6ICJJ',
'dGVtIiwgItiz2YbYryDYqtiz2YTZitmFINi52YfYr9ipINi02K7YtdmK2KkiOiAiUGVyc29uYWwgY3VzdG9keSBoYW5kb3ZlciBmb3JtIiwgItio2YrYp9mG',
'2KfYqiDYp9mE2LPZhtivIjogIkZvcm0gZGV0YWlscyIsICLYqNmG2YjYryDYp9mE2LnZh9iv2KkiOiAiQ3VzdG9keSBpdGVtcyIsICLYp9mE2LXZiNix2Kki',
'OiAiUGhvdG8iLCAi2KfZhNiq2YjZgtmK2LkiOiAiU2lnbmF0dXJlIiwgItij2YLYsSDYo9mG2KciOiAiSSwiLCAi2KjYp9iz2KrZhNin2YUg2KfZhNij2K/Z',
'iNin2Kog2YjYp9mE2YXYudiv2KfYqiDYp9mE2YXYqNmK2YbYqSDYo9i52YTYp9mHINmI2LXZiNix2YfYpyDYp9mE2YXYsdmB2YLYqSDYqNit2KfZhNiq2YfY',
'pyDYp9mE2YXZiNi22K3YqdiMINmI2KPYqti52YfYryDYqNin2YTZhdit2KfZgdi42Kkg2LnZhNmK2YfYpyDZiNil2LnYp9iv2KrZh9inINi52YbYryDYp9mE',
'2LfZhNioINij2Ygg2LnZhtivINin2YbYqtmH2KfYoSDYp9mE2LnZhdmE2Iwg2YjYo9iq2K3ZhdmEINmF2LPYpNmI2YTZitipINmB2YLYr9mH2Kcg2KPZiCDY',
'qtmE2YHZh9inIjogImFja25vd2xlZGdlIHJlY2VpdmluZyB0aGUgdG9vbHMgYW5kIGVxdWlwbWVudCBsaXN0ZWQgYWJvdmUgYW5kIHNob3duIGluIHRoZSBh',
'dHRhY2hlZCBwaG90b3MsIGluIHRoZSBjb25kaXRpb24gc3RhdGVkLCBhbmQgdW5kZXJ0YWtlIHRvIHRha2UgY2FyZSBvZiB0aGVtIGFuZCByZXR1cm4gdGhl',
'bSBvbiByZXF1ZXN0IG9yIGF0IHRoZSBlbmQgb2Ygd29yaywgYW5kIGFjY2VwdCByZXNwb25zaWJpbGl0eSBmb3IgdGhlaXIgbG9zcyBvciBkYW1hZ2UiLCAi',
'2KfZg9iq2Kgg2KfYs9mFINin2YTZhdiz2KrZhNmFIjogIkVudGVyIHRoZSByZWNlaXZlcidzIG5hbWUiLCAi2KfYrtiq2LEg2KfZhNmF2Y/Ys9mE2ZDZkdmF',
'IjogIlNlbGVjdCB0aGUgaXNzdWVyIiwgItin2YPYqtioINin2LPZhSDZg9mEINio2YbYryI6ICJFbnRlciBhIG5hbWUgZm9yIGV2ZXJ5IGl0ZW0iLCAi2YTY',
'p9iy2YUg2LXZiNix2Kkg2YTZg9mEINio2YbYryI6ICJFdmVyeSBpdGVtIG5lZWRzIGEgcGhvdG8iLCAi2KrZhSDYrdmB2Lgg2KfZhNiz2YbYryI6ICJGb3Jt',
'IHNhdmVkIiwgItiq2LnYsNixINiq2KzZh9mK2LIg2KfZhNi12YjYsdipIjogIkNvdWxkIG5vdCBwcmVwYXJlIHRoZSBwaG90byIsICLYsdmB2Lkg2KfZhNi1',
'2YjYsdipINmE2YUg2YrYqtmFLiDYqtij2YPYryDZhdmGINin2YTYp9iq2LXYp9mEINmI2YXZhiDYtdmE2KfYrdmK2Kkg2KfZhNiq2LnYr9mK2YQiOiAiUGhv',
'dG8gdXBsb2FkIGZhaWxlZC4gQ2hlY2sgeW91ciBjb25uZWN0aW9uIGFuZCBlZGl0IHBlcm1pc3Npb24iLCAi2YXYs9in2K3YqSDYp9mE2YXYqti12YHYrSDZ',
'hdmF2KrZhNim2KnYjCDYp9mE2LXZiNix2Kkg2YTZhSDYqtmP2K3Zgdi4IjogIkJyb3dzZXIgc3RvcmFnZSBpcyBmdWxsLCB0aGUgcGhvdG8gd2FzIG5vdCBz',
'YXZlZCJ9KTsKT2JqZWN0LmFzc2lnbihELHsi2KzYsdivINi02YfYsdmKINmD2KfZhdmEOiDYp9mB2KrYqtin2K3ZiiDZiNmI2KfYsdivINmI2LXYp9iv2LEg',
'2YjYrtiq2KfZhdmKINmI2KrYp9mE2YEiOiAiRnVsbCBtb250aGx5IHN0b2NrdGFrZTogb3BlbmluZywgaW4sIG91dCwgY2xvc2luZywgZGFtYWdlZCIsICLY',
'qtmC2LHZitixINit2LHZg9in2Kog2KfZhNi02YfYsSI6ICJNb250aGx5IG1vdmVtZW50cyByZXBvcnQiLCAi2YXZhNiu2LUg2KfZhNi02YfYsSI6ICJNb250',
'aCBzdW1tYXJ5IiwgItin2LPYqtmF2KfYsdipINi52YfYr9ipINi02K7YtdmK2KkiOiAiUGVyc29uYWwgY3VzdG9keSBmb3JtIiwgItin2YTYrNix2K8g2KfZ',
'hNi02YfYsdmKINin2YTZg9in2YXZhCDZitio2K/YoyDZhdmGINiv2YrYs9mF2KjYsSAyMDI2ICjYsdi12YrYryDYo9mI2YQg2KfZhNmF2K/YqSAzMCDZhtmI',
'2YHZhdio2LEpLiDYp9iu2KrYsSDYr9mK2LPZhdio2LEg2KPZiCDYqNi52K/ZhyI6ICJGdWxsIG1vbnRobHkgc3RvY2t0YWtlIHN0YXJ0cyBpbiBEZWNlbWJl',
'ciAyMDI2IChvcGVuaW5nIGJhbGFuY2UgMzAgTm92ZW1iZXIpLiBQaWNrIERlY2VtYmVyIG9yIGxhdGVyIiwgItin2YTYsdi12YrYryDYp9mE2KfZgdiq2KrY',
'p9it2YogKNio2K/ZiNmGINin2YTYqtin2YTZgSkiOiAiT3BlbmluZyBiYWxhbmNlIChleGNsdWRpbmcgZGFtYWdlZCkiLCAi2KfZhNix2LXZitivINin2YTY',
'p9mB2KrYqtin2K3ZiiI6ICJPcGVuaW5nIGJhbGFuY2UiLCAi2YjYp9ix2K8iOiAiSW4iLCAi2LXYp9iv2LEiOiAiT3V0IiwgItin2YTYsdi12YrYryDYp9mE',
'2K7Yqtin2YXZiiI6ICJDbG9zaW5nIGJhbGFuY2UiLCAi2KrYp9mE2YEg2KfZhNi02YfYsSI6ICJEYW1hZ2VkIHRoaXMgbW9udGgiLCAi2KXYrNmF2KfZhNmK',
'INin2YTYqtin2YTZgSDYotiu2LEg2KfZhNi02YfYsSI6ICJUb3RhbCBkYW1hZ2VkIGF0IG1vbnRoIGVuZCIsICLYp9mE2KXYrNmF2KfZhNmKIjogIlRvdGFs',
'IiwgItio2YbYryI6ICJsaW5lcyIsICLYp9mE2KzYsdivINin2YTZg9in2YXZhCI6ICJGdWxsIHN0b2NrdGFrZSIsICLYp9mE2LHYtdmK2K8g2KfZhNin2YHY',
'qtiq2KfYrdmKINmI2KfZhNiu2KrYp9mF2Yog2YfZiCDYp9mE2YXYqtin2K0g2YHZgti3ICjYqNiv2YjZhiDYp9mE2KrYp9mE2YEpIjogIm9wZW5pbmcgYW5k',
'IGNsb3NpbmcgYXJlIGF2YWlsYWJsZSBzdG9jayBvbmx5IChleGNsdWRpbmcgZGFtYWdlZCkiLCAi2KfZhNi52YbYp9i12LEg2KfZhNiq2KfZhNmB2Kkg2K7Z',
'hNin2YQg2KfZhNi02YfYsSI6ICJEYW1hZ2VkIGl0ZW1zIGR1cmluZyB0aGUgbW9udGgiLCAi2YTYpyDYqtmI2KzYryDYudmH2K8g2YXZgdiq2YjYrdipIjog',
'Ik5vIG9wZW4gY3VzdG9keSIsICLYp9mE2LnZh9iv2Kkg2KfZhNi02K7YtdmK2KkiOiAiUGVyc29uYWwgY3VzdG9keSIsICLZg9mI2K8g2KfZhNij2K/Yp9ip',
'IjogIlRvb2wgY29kZSIsICLYqtin2LHZitiuINin2YTYtdix2YEiOiAiSXNzdWUgZGF0ZSIsICLZhdmI2LnYryDYp9mE2KXYsdis2KfYuSI6ICJSZXR1cm4g',
'ZHVlIiwgItij2YLYsSDYo9mG2KciOiAiSSwiLCAi2KjYp9iz2KrZhNin2YUg2KfZhNij2K/ZiNin2Kog2YjYp9mE2YXYudiv2KfYqiDYp9mE2YXYqNmK2YbY',
'qSDYo9i52YTYp9mHINio2K3Yp9mE2Kkg2LPZhNmK2YXYqdiMINmI2KPYqti52YfYryDYqNin2YTZhdit2KfZgdi42Kkg2LnZhNmK2YfYpyDZiNil2LnYp9iv',
'2KrZh9inINi52YbYryDYp9mE2LfZhNioINij2Ygg2LnZhtivINin2YbYqtmH2KfYoSDYp9mE2LnZhdmE2Iwg2YjYo9iq2K3ZhdmEINmF2LPYpNmI2YTZitip',
'INmB2YLYr9mH2Kcg2KPZiCDYqtmE2YHZh9inIjogImFja25vd2xlZGdlIHJlY2VpdmluZyB0aGUgdG9vbHMgYW5kIGVxdWlwbWVudCBsaXN0ZWQgYWJvdmUg',
'aW4gZ29vZCBjb25kaXRpb24sIGFuZCB1bmRlcnRha2UgdG8gdGFrZSBjYXJlIG9mIHRoZW0gYW5kIHJldHVybiB0aGVtIG9uIHJlcXVlc3Qgb3IgYXQgdGhl',
'IGVuZCBvZiB3b3JrLCBhbmQgYWNjZXB0IHJlc3BvbnNpYmlsaXR5IGZvciB0aGVpciBsb3NzIG9yIGRhbWFnZSIsICLYp9mE2YXYs9iq2YTZhSI6ICJSZWNl',
'aXZlciIsICLYp9mE2LTYrti1IjogIlBlcnNvbiIsICLZg9mEINij2LXYrdin2Kgg2KfZhNi52YfYr9ipIjogIkFsbCBjdXN0b2R5IGhvbGRlcnMiLCAi2KfZ',
'hNij2LXZhtin2YEg2KfZhNmE2Yog2YTZh9inINix2LXZitivINij2Ygg2K3YsdmD2Kkg2YHZgti3IjogIk9ubHkgaXRlbXMgd2l0aCBiYWxhbmNlIG9yIG1v',
'dmVtZW50IiwgItmG2LPYriDZhNmE2LXZgtmHINmB2YogV29yZCI6ICJDb3B5IHRvIHBhc3RlIGludG8gV29yZCIsICLYqtmFINin2YTZhtiz2K4uINin2YTY',
'tdmC2Ycg2YHZiiBXb3JkIjogIkNvcGllZC4gUGFzdGUgaXQgaW50byBXb3JkIiwgItiq2LnYsNixINin2YTZhtiz2K4uINit2K/YryDYp9mE2KzYr9mI2YQg',
'2YjYp9mG2LPYrtmHINmK2K/ZiNmK2YvYpyI6ICJDb3VsZCBub3QgY29weS4gU2VsZWN0IHRoZSB0YWJsZSBhbmQgY29weSBpdCBtYW51YWxseSIsICLYp9mE',
'2LPZhtmI2KfYqiDYp9mE2LPYp9io2YLYqSI6ICJQcmV2aW91cyB5ZWFycyIsICLYs9mG2KkgMjAyNiDZhdiv2YXYrNipLiDYqtmC2K/YsSDYqti22YrZgSDY',
's9mG2YjYp9iqINmC2KjZhNmH2Kcg2YTYqti42YfYsSDZgdmKINin2YTZhNmI2K3YqSDZiNiq2YLYsdmK2LEg2KfZhNin2LPYqtmH2YTYp9mDINmI2KfZhNiz',
'2KzZhCDZiNiq2YLYp9ix2YrYsSDYp9mE2K3YsdmD2KfYqiI6ICIyMDI2IGlzIGJ1aWx0IGluLiBZb3UgY2FuIGFkZCBlYXJsaWVyIHllYXJzIHRvIHNob3cg',
'aW4gdGhlIGRhc2hib2FyZCwgY29uc3VtcHRpb24gcmVwb3J0LCBsb2cgYW5kIG1vdmVtZW50IHJlcG9ydHMiLCAi2YHZiiDZiNi22Lkg2KfZhNi02YrYqjog',
'2KPYttmBINiq2KfYqCBIaXN0b3J5XzIwMjUg2KjZhtmB2LMg2KrYsdiq2YrYqCDYo9i52YXYr9ipIEhpc3RvcnlfMjAyNiI6ICJJbiBzaGVldCBtb2RlOiBh',
'ZGQgYSBIaXN0b3J5XzIwMjUgdGFiIHdpdGggdGhlIHNhbWUgY29sdW1ucyBhcyBIaXN0b3J5XzIwMjYiLCAi2K3YsdmD2KkiOiAibW92ZW1lbnRzIiwgItmE',
'2Kcg2KrZiNis2K8g2LPZhtmI2KfYqiDYs9in2KjZgtipINio2LnYryI6ICJObyBwcmV2aW91cyB5ZWFycyB5ZXQiLCAi2K3YsNmBIjogIkRlbGV0ZSIsICLY',
'p9iz2KrZitix2KfYryDYs9mG2Kkg2YXZhiDZhdmE2YEgQ1NWIjogIkltcG9ydCBhIHllYXIgZnJvbSBhIENTViBmaWxlIiwgItin2YTYo9i52YXYr9ipINin',
'2YTZhdi32YTZiNio2KkiOiAiUmVxdWlyZWQgY29sdW1ucyIsICLYo9mIIjogIm9yIiwgItmI2KfYrtiq2YrYp9ix2YoiOiAib3B0aW9uYWwiLCAi2KfZhNiz',
'2YbZiNin2Kog2KfZhNiz2KfYqNmC2Kkg2YTZhNmF2LnZhNmI2YXYp9iqINmI2KfZhNiq2YLYp9ix2YrYsSDZgdmC2Lcg2YjZhNinINiq2LrZitixINin2YTY',
'o9ix2LXYr9ipIjogIlByZXZpb3VzIHllYXJzIGFyZSBmb3IgaW5mb3JtYXRpb24gYW5kIHJlcG9ydHMgb25seSBhbmQgZG8gbm90IGNoYW5nZSBiYWxhbmNl',
'cyIsICLZgdmKINmI2LbYuSDYp9mE2LTZitiqOiDYo9i22YEg2KrYp9ioIjogIkluIHNoZWV0IG1vZGU6IGFkZCBhIHRhYiIsICLYqNmG2YHYsyDYqtix2KrZ',
'itioINij2LnZhdiv2KkiOiAid2l0aCB0aGUgc2FtZSBjb2x1bW5zIGFzIiwgItmI2YfZiti42YfYsSDYqtmE2YLYp9im2YrZi9inIjogImFuZCBpdCB3aWxs',
'IGFwcGVhciBhdXRvbWF0aWNhbGx5IiwgItin2YTZhdmE2YEg2YHYp9i22YoiOiAiVGhlIGZpbGUgaXMgZW1wdHkiLCAi2KfZhNmF2YTZgSDZhNin2LLZhSDZ',
'itit2KrZiNmKINij2LnZhdiv2Kk6INin2YTYqtin2LHZitiuINmI2KfZhNit2LHZg9ipINmI2KfZhNi12YbZgSDZiNin2YTZg9mF2YrYqSI6ICJUaGUgZmls',
'ZSBtdXN0IGNvbnRhaW4gY29sdW1uczogZGF0ZSwgZXZlbnQsIGl0ZW0gYW5kIHF1YW50aXR5IiwgItmF2Kcg2YHZiti0INi12YHZiNmBINi12KfZhNit2Kku',
'INin2YTYqtmI2KfYsdmK2K4g2YTYp9iy2YUg2KrZg9mI2YYg2YLYqNmEIDIwMjYiOiAiTm8gdmFsaWQgcm93cy4gRGF0ZXMgbXVzdCBiZSBiZWZvcmUgMjAy',
'NiIsICLYp9iq2KzYp9mH2YQiOiAiaWdub3JlZCIsICLYtdmBINi62YrYsSDYtdin2YTYrSI6ICJpbnZhbGlkIHJvd3MiLCAi2KrZhSDYp9iz2KrZitix2KfY',
'ryI6ICJJbXBvcnRlZCIsICLZhdiz2KfYrdipINin2YTZhdiq2LXZgditINmF2YXYqtmE2KbYqdiMINin2YTYs9mG2Kkg2YTZhSDYqtmP2K3Zgdi4IjogIkJy',
'b3dzZXIgc3RvcmFnZSBpcyBmdWxsLCB0aGUgeWVhciB3YXMgbm90IHNhdmVkIiwgItin2YTYrdiw2YEg2YTZhSDZitiq2YUiOiAiRGVsZXRlIGZhaWxlZCJ9',
'KTsKT2JqZWN0LmFzc2lnbihELHsi2LfYqNin2LnYqSDZiFdvcmQiOiAiUHJpbnQgJiBXb3JkIiwgItin2YTYpdi52K/Yp9iv2KfYqiI6ICJTZXR0aW5ncyIs',
'ICLYp9mE2KrZgtix2YrYsSDYp9mE2LTZh9ix2YoiOiAiTW9udGhseSByZXBvcnQiLCAi2K3YsdmD2Kkg2KfZhNmF2K7YstmGINiu2YTYp9mEINin2YTYtNmH',
'2LEiOiAiV2FyZWhvdXNlIG1vdmVtZW50cyBpbiB0aGUgbW9udGgiLCAi2YjYsdmC2Kkg2KzYsdivINmE2YTYqti52KjYptipIjogIkJsYW5rIHN0b2NrdGFr',
'ZSBzaGVldCIsICLZhtiq2YrYrNipINis2YTYs9ipINin2YTYrNix2K8iOiAiQ291bnQgc2Vzc2lvbiByZXN1bHQiLCAi2YHYsdmI2YLYp9iqINin2YTYrNix',
'2K8g2K7ZhNin2YQg2KfZhNi02YfYsSI6ICJDb3VudCBkaWZmZXJlbmNlcyBpbiB0aGUgbW9udGgiLCAi2KPYsdi12K/YqSDYotiu2LEg2KfZhNi02YfYsSI6',
'ICJNb250aC1lbmQgYmFsYW5jZXMiLCAi2KPZhdmK2YYg2KfZhNmF2K7YstmGIjogIlN0b3Jla2VlcGVyIiwgItin2YTZhdmH2YbYr9izINin2YTZhdiz2KTZ',
'iNmEIjogIlJlc3BvbnNpYmxlIGVuZ2luZWVyIiwgItmF2K/ZitixINin2YTZhdiu2KfYstmGIjogIldhcmVob3VzZSBtYW5hZ2VyIiwgItin2YTZgtin2KbZ',
'hSDYqNin2YTYrNix2K8iOiAiQ291bnRlZCBieSIsICLYtNmH2LEiOiAiTW9udGgiLCAi2KrYp9ix2YrYriI6ICJEYXRlIiwgItmF2K7YstmGIjogIldhcmVo',
'b3VzZSIsICLYp9mE2K3YsdmD2KfYqiI6ICJNb3ZlbWVudHMiLCAi2KrYs9mI2YrYp9iqINin2YTYrNix2K8iOiAiQ291bnQgYWRqdXN0bWVudHMiLCAi2KfZ',
'hNij2LXZhtin2YEiOiAiSXRlbXMiLCAi2YUiOiAiIyIsICLYsdi12YrYryDYp9mE2YbYuNin2YUiOiAiU3lzdGVtIGJhbGFuY2UiLCAi2KfZhNi52K/YryDY',
'p9mE2YHYudmE2YoiOiAiQWN0dWFsIGNvdW50IiwgItmF2YTYp9it2LjYp9iqIjogIk5vdGVzIiwgItmF2LfYp9io2YIiOiAiTWF0Y2hlZCIsICLYstmK2KfY',
'r9ipIjogIlN1cnBsdXMiLCAi2LnYrNiyIjogIlNob3J0YWdlIiwgItin2YTYo9i12YbYp9mBINin2YTYqtmKINiq2YUg2KzYsdiv2YfYpyI6ICJJdGVtcyBj',
'b3VudGVkIiwgItin2YTZhtiq2YrYrNipIjogIlJlc3VsdCIsICLYp9mE2KPYsdi12K/YqSI6ICJCYWxhbmNlcyIsICLYp9mE2KPYsdi12K/YqSDYqtio2K/Y',
'oyDZhdmGINiv2YrYs9mF2KjYsSAyMDI2ICjYsdi12YrYryDYo9mI2YQg2KfZhNmF2K/YqSAzMCDZhtmI2YHZhdio2LEpLiDYp9iu2KrYp9ixINi02YfYsSDZ',
'hdmGINiv2YrYs9mF2KjYsSDYo9mIINio2LnYr9mHIjogIkJhbGFuY2VzIHN0YXJ0IGluIERlY2VtYmVyIDIwMjYgKG9wZW5pbmcgYmFsYW5jZSAzMCBOb3Zl',
'bWJlcikuIFBpY2sgRGVjZW1iZXIgb3IgbGF0ZXIiLCAi2KfZhNi12LHZgSI6ICJJc3N1ZXMiLCAi2YXZhNiu2LUg2KfZhNi02YfYsSAo2YPZhdmK2KfYqiki',
'OiAiTW9udGggc3VtbWFyeSAocXVhbnRpdGllcykiLCAi2KfZhNio2YrYp9mGIjogIkxpbmUiLCAi2KfZhNmF2LXYsdmI2YEiOiAiSXNzdWVkIiwgItin2YTY',
'sdi12YrYryDYp9mE2K3Yp9mE2YoiOiAiQ3VycmVudCBiYWxhbmNlIiwgItin2YTYrdin2YTYqSDYp9mE2K3Yp9mE2YrYqSI6ICJDdXJyZW50IHN0YXR1cyIs',
'ICLYo9i12YbYp9mBINi12Y/YsdmB2Kog2K7ZhNin2YQg2KfZhNi02YfYsSDZiNix2LXZitiv2YfYpyDYp9mE2K3Yp9mE2Yog2YbYp9mC2LUiOiAiSXRlbXMg',
'aXNzdWVkIHRoaXMgbW9udGggdGhhdCBhcmUgbm93IGxvdyIsICLYp9mE2K3YryDYp9mE2KPYr9mG2YkiOiAiTWluaW11bSBsZXZlbCIsICLYp9mE2YXZhNin',
'2K3YuNipIjogIklzc3VlIiwgIti52YfYryDYp9mE2KPYr9mI2KfYqiDYp9mE2YXZgdiq2YjYrdipINit2KfZhNmK2YvYpyI6ICJUb29scyBjdXJyZW50bHkg',
'aW4gY3VzdG9keSIsICLZhdmI2LnYryDYp9mE2KXYsdis2KfYuSI6ICJSZXR1cm4gZHVlIiwgItin2YTZhdiz2KrZhNmFIjogIlJlY2VpdmVyIiwgItmG2YjY',
'uSDYp9mE2YjYsdmC2KkiOiAiUmVwb3J0IHR5cGUiLCAi2KrYtdmB2YrYqSDYqNin2YTZhdmI2YLYuSI6ICJGaWx0ZXIgYnkgbG9jYXRpb24iLCAi2KzYsdiv',
'INij2LnZhdmJICjZhdmGINi62YrYsSDZhdinINmK2LjZh9ixINix2LXZitivINin2YTZhti42KfZhSkiOiAiQmxpbmQgY291bnQgKGhpZGUgc3lzdGVtIGJh',
'bGFuY2UpIiwgIti32KjYp9i52KkgLyDYrdmB2LggUERGIjogIlByaW50IC8gc2F2ZSBhcyBQREYiLCAi2KrZhtiy2YrZhCBXb3JkIjogIkRvd25sb2FkIFdv',
'cmQiLCAi2KrZhtiy2YrZhCBFeGNlbCAoQ1NWKSI6ICJEb3dubG9hZCBFeGNlbCAoQ1NWKSIsICLYp9iz2YUg2KfZhNi02LHZg9ipIjogIkNvbXBhbnkgbmFt',
'ZSIsICLYp9iz2YUg2KfZhNio2LHZhtin2YXYrCI6ICJBcHAgbmFtZSIsICLZhNmI2KzZiCDYp9mE2LTYsdmD2KkiOiAiQ29tcGFueSBsb2dvIiwgItmE2YUg',
'2YrYqtmFINix2YHYuSDZhNmI2KzZiCDYqNi52K8iOiAiTm8gbG9nbyB1cGxvYWRlZCB5ZXQiLCAi2KfYrtiq2YrYp9ixINi12YjYsdipINin2YTZhNmI2KzZ',
'iCI6ICJDaG9vc2UgbG9nbyBpbWFnZSIsICLYrdiw2YEg2KfZhNmE2YjYrNmIIjogIlJlbW92ZSBsb2dvIiwgItio2YrYuNmH2LEg2YHZiiDYp9mE2YLYp9im',
'2YXYqSDZiNmB2Yog2KfZhNiq2YLYp9ix2YrYsSDYp9mE2YXYt9io2YjYudipINmI2YXZhNmBIFdvcmQiOiAiU2hvd24gaW4gdGhlIG1lbnUsIHByaW50ZWQg',
'cmVwb3J0cyBhbmQgdGhlIFdvcmQgZmlsZSIsICLYqtmFINit2YHYuCDYp9mE2YTZiNis2YgiOiAiTG9nbyBzYXZlZCIsICLZhNinINmK2YXZg9mGINin2YTY',
'pdmE2LrYp9ihOiDYp9mE2YPZhdmK2Kkg2K/ZiiDYp9iq2LXYsdmB2Kog2KjYudivINmD2K/ZhyDZiNin2YTYsdi12YrYryDZh9mK2KjZgtmJINio2KfZhNiz',
'2KfZhNioIjogIkNhbm5vdCBjYW5jZWw6IHRoaXMgcXVhbnRpdHkgd2FzIHVzZWQgc2luY2UsIGFuZCB0aGUgYmFsYW5jZSB3b3VsZCBnbyBuZWdhdGl2ZSJ9',
'KTsKT2JqZWN0LmFzc2lnbihELHsi2KrYrti12YrYtSDYp9mE2YjYp9is2YfYqSI6ICJDdXN0b21pemUgaW50ZXJmYWNlIiwgItij2Yog2KrYutmK2YrYsSDY',
'qNmK2KrYt9io2YIg2YHZiNix2YvYpyDZiNio2YrYqtit2YHYuCDZhdi5INil2LnYr9in2K/Yp9iq2YMuINin2YTYtdmI2LEg2KjYqtiq2K3Zgdi4INi52YTZ',
'iSDYp9mE2KzZh9in2LIg2K/ZhyDYqNizLiI6ICJDaGFuZ2VzIGFwcGx5IGluc3RhbnRseSBhbmQgYXJlIHNhdmVkIHdpdGggeW91ciBzZXR0aW5ncy4gUGhv',
'dG9zIGFyZSBrZXB0IG9uIHRoaXMgZGV2aWNlIG9ubHkuIiwgItin2YTZhdi42YfYsSI6ICJBcHBlYXJhbmNlIiwgItiq2YTZgtin2KbZiiI6ICJBdXRvIiwg',
'ItmB2KfYqtitIjogIkxpZ2h0IiwgItiv2KfZg9mGIjogIkRhcmsiLCAi2YXYsdmK2K0iOiAiQ29tZm9ydGFibGUiLCAi2YXYtti62YjYtyI6ICJDb21wYWN0',
'IiwgItmE2YjZhiDYp9mE2KrZhdmK2YrYsiDZiNin2YTYo9iy2LHYp9ixIjogIkFjY2VudCBhbmQgYnV0dG9ucyBjb2xvciIsICLZhNmI2YYg2KfZhNmF2K7Y',
'stmGINin2YTYo9mI2YQiOiAiV2FyZWhvdXNlIDEgY29sb3IiLCAi2YTZiNmGINin2YTZhdiu2LLZhiDYp9mE2KrYp9mG2YoiOiAiV2FyZWhvdXNlIDIgY29s',
'b3IiLCAi2YTZiNmGINin2YTZgtin2YrZhdipINin2YTYrNin2YbYqNmK2KkiOiAiU2lkZWJhciBjb2xvciIsICLYp9mE2KPZhNmI2KfZhiDYp9mE2KPYtdmE',
'2YrYqSI6ICJEZWZhdWx0IGNvbG9ycyIsICLYrdis2YUg2KfZhNiu2Lcg2YjYp9mE2LnZhtin2LXYsSI6ICJGb250IGFuZCBlbGVtZW50IHNpemUiLCAi2KfY',
's9iq2K/Yp9ix2Kkg2KfZhNiy2YjYp9mK2KciOiAiQ29ybmVyIHJvdW5kbmVzcyIsICLYp9mE2K7ZhNmB2YrYqSI6ICJCYWNrZ3JvdW5kIiwgItix2LPZhSDZ',
'hdiq2K3YsdmDICjYtNmF2LMg2KrYtNix2YIg2YjYqti62LHYqCkiOiAiQW5pbWF0ZWQgc2NlbmUgKHN1bnJpc2UgYW5kIHN1bnNldCkiLCAi2LXZiNixINit',
'2YLZitmC2YrYqSI6ICJSZWFsIHBob3RvcyIsICLYqNiv2YjZhiDYrtmE2YHZitipIjogIk5vIGJhY2tncm91bmQiLCAi2KrYuti32YrYqSDYp9mE2K7ZhNmB',
'2YrYqSAo2YTZhNmI2LbZiNitKSI6ICJCYWNrZ3JvdW5kIHZlaWwgKGZvciBjbGFyaXR5KSIsICLYudiq2KfZhdipINin2YTZg9ix2YjYqiI6ICJDYXJkIG9w',
'YWNpdHkiLCAi2LXYqNin2K0gKDUg4oCTIDgpIjogIk1vcm5pbmcgKDUg4oCTIDgpIiwgItmG2YfYp9ixICg4IOKAkyA0OjMwKSI6ICJEYXkgKDgg4oCTIDQ6',
'MzApIiwgIti62LHZiNioICg0OjMwIOKAkyA3KSI6ICJTdW5zZXQgKDQ6MzAg4oCTIDcpIiwgItmE2YrZhCAoNyDigJMgNSkiOiAiTmlnaHQgKDcg4oCTIDUp',
'IiwgItmE2Kcg2KrZiNis2K8g2LXZiNix2KkiOiAiTm8gcGhvdG8iLCAi2KrYutmK2YrYsSI6ICJDaGFuZ2UiLCAi2LHZgdi5INi12YjYsdipIjogIlVwbG9h',
'ZCBwaG90byIsICLYp9mE2YLYp9mK2YXYqSDYp9mE2KzYp9mG2KjZitipIjogIlNpZGViYXIiLCAi2LnZhtin2LXYsSDZhNmI2K3YqSDYp9mE2KrYrdmD2YUi',
'OiAiRGFzaGJvYXJkIHdpZGdldHMiLCAi2KPYsdmC2KfZhSDYp9mE2YXZhNiu2LUg2KfZhNiu2YXYs9ipIjogIkZpdmUgc3VtbWFyeSBudW1iZXJzIiwgIti1',
'2K3YqSDYp9mE2YXYrtiy2YjZhiAo2KfZhNiu2LLYp9mG2KfYqikiOiAiU3RvY2sgaGVhbHRoICh0YW5rcykiLCAi2K3Yp9mE2Kkg2KfZhNij2LXZhtin2YEg',
'KNin2YTYr9in2KbYsdipKSI6ICJJdGVtIHN0YXR1cyAoZG9udXQpIiwgItin2YTYrdix2YPYqSDYp9mE2LTZh9ix2YrYqSI6ICJNb250aGx5IG1vdmVtZW50',
'IiwgItiq2LnYr9mK2YQg2KPZiiDZg9mE2YXYqSDZgdmKINin2YTYqNix2YbYp9mF2KwiOiAiRWRpdCBhbnkgdGV4dCBpbiB0aGUgYXBwIiwgItmI2LbYuSDY',
'qti52K/ZitmEINin2YTZhti12YjYtSI6ICJUZXh0IGVkaXQgbW9kZSIsICLZhNinINiq2YjYrNivINiq2LnYr9mK2YTYp9iqINi52YTZiSDYp9mE2YbYtdmI',
'2LUiOiAiTm8gdGV4dCBlZGl0cyIsICLYp9iz2KrYsdis2KfYuSI6ICJSZXN0b3JlIiwgItil2LnYp9iv2Kkg2LbYqNi3INmD2YQg2KfZhNiq2K7YtdmK2LUi',
'OiAiUmVzZXQgYWxsIGN1c3RvbWl6YXRpb24iLCAi2KfYtti62LfZiiDYqtin2YbZiiDZhNmE2KrYo9mD2YrYryI6ICJQcmVzcyBhZ2FpbiB0byBjb25maXJt',
'IiwgItiu2YTZgdmK2Kkg2KfZhNi02YXYsyI6ICJTdW4gYmFja2dyb3VuZCJ9KTsKT2JqZWN0LmFzc2lnbihELHsi2KfZhNmF2LPYqtiu2K/ZhdmI2YYg2YjY',
'p9mE2LXZhNin2K3Zitin2KoiOiAiVXNlcnMgYW5kIHBlcm1pc3Npb25zIiwgItiq2LPYrNmK2YQg2KfZhNiv2K7ZiNmEIjogIlNpZ24gaW4iLCAi2KfZhNmF',
'2LPYqtiu2K/ZhSI6ICJVc2VyIiwgItin2YTYsdmC2YUg2KfZhNiz2LHZiiI6ICJQSU4iLCAi2K/YrtmI2YQiOiAiU2lnbiBpbiIsICLYqtiz2KzZitmEINiu',
'2LHZiNisIjogIlNpZ24gb3V0IiwgItiq2LrZitmK2LEg2KfZhNix2YLZhSDYp9mE2LPYsdmKIjogIkNoYW5nZSBQSU4iLCAi2YXYr9mK2LEiOiAiQWRtaW4i',
'LCAi2KPZhdmK2YYg2YXYrtiy2YYiOiAiU3RvcmVrZWVwZXIiLCAi2YXYtNin2YfYr9ipINmB2YLYtyI6ICJWaWV3IG9ubHkiLCAi2KfZhNi12YTYp9it2YrY',
'qSI6ICJSb2xlIiwgItil2LbYp9mB2KkiOiAiQWRkIiwgItil2YbYtNin2KEg2K3Ys9in2Kgg2KfZhNmF2K/ZitixIjogIkNyZWF0ZSBhZG1pbiBhY2NvdW50',
'IiwgItix2YLZhSDYs9ix2Yog2KzYr9mK2K8iOiAiTmV3IFBJTiIsICLYrNin2LHZiiDYp9mE2KrYrdmF2YrZhOKApiI6ICJMb2FkaW5n4oCmIiwgItin2YTY',
'sdmC2YUg2KfZhNiz2LHZiiDYutmE2LciOiAiV3JvbmcgUElOIiwgItij2YbYqiI6ICJZb3UiLCAi2KXYutmE2KfZgiI6ICJDbG9zZSIsICLYpdmE2LrYp9ih',
'IjogIkNhbmNlbCJ9KTsKT2JqZWN0LmFzc2lnbihELHsi2KzYsdivINin2YTYudiv2KkiOiAiVG9vbHMgaW52ZW50b3J5IiwgItio2K3YqyDYqNin2YTZg9mI',
'2K8g2KPZiCDYp9mE2LXZhtmBINij2Ygg2KfZhNmG2YjYuSDYo9mIINin2YTZhdmI2YLYuSI6ICJTZWFyY2ggYnkgY29kZSwgaXRlbSwgbW9kZWwgb3IgbG9j',
'YXRpb24iLCAi2KfYs9iq2YrYsdin2K8g2YLYp9im2YXYqSI6ICJJbXBvcnQgbGlzdCIsICIrINi32YLZhSAvINmC2LfYudipIjogIisgU2V0IC8gcGllY2Ui',
'LCAi2LfYqNin2LnYqSDZhdmE2LXZgtin2KogUVIiOiAiUHJpbnQgUVIgbGFiZWxzIiwgIti32KjYp9i52Kkg2YjYsdmC2Kkg2KfZhNis2LHYryI6ICJQcmlu',
'dCBjb3VudCBzaGVldCIsICLZhdmE2LXZgtin2KogUVIgKFdvcmQpIjogIlFSIGxhYmVscyAoV29yZCkiLCAi2YjYsdmC2Kkg2KfZhNis2LHYryAoV29yZCki',
'OiAiQ291bnQgc2hlZXQgKFdvcmQpIiwgIti32YLZhSAvINmI2K3Yr9ipIjogInNldCAvIHVuaXQiLCAi2YLYt9i52KkiOiAicGllY2VzIiwgItmB2Yog2KfZ',
'hNi52YfYr9ipIjogImluIGN1c3RvZHkiLCAi2KfZhNi32YLZhSAvINin2YTZhtmI2LkiOiAiU2V0IC8gbW9kZWwiLCAi2LnYr9ivINin2YTZgti32LkiOiAi',
'UGllY2VzIiwgItmF2KrYp9itIjogIkF2YWlsYWJsZSIsICLYp9mE2KrZiNmB2LEiOiAiQXZhaWxhYmlsaXR5IiwgItiq2LPZhNmK2YUg2LnZh9iv2KkiOiAi',
'SGFuZCBvdmVyIiwgItiq2LnYr9mK2YQiOiAiRWRpdCIsICLYrdmB2Lgg2LXZiNix2KkgUVIiOiAiU2F2ZSBRUiBpbWFnZSIsICLYt9io2KfYudipINin2YTZ',
'hdmE2LXZgiI6ICJQcmludCBsYWJlbCIsICLYrdiw2YEiOiAiRGVsZXRlIiwgIti52K/YryDYp9mE2YLYt9i5INmB2Yog2KfZhNi32YLZhSI6ICJQaWVjZXMg',
'aW4gc2V0IiwgIti52K/YryDYp9mE2KPYt9mC2YUg2KfZhNmF2KrYt9in2KjZgtipIjogIklkZW50aWNhbCBzZXRzIiwgItmF2K3YqtmI2YrYp9iqINin2YTY',
't9mC2YU6IjogIlNldCBjb250ZW50czoiLCAi2LfZgtmFIC8g2YLYt9i52Kkg2KzYr9mK2K/YqSI6ICJOZXcgc2V0IC8gcGllY2UiLCAi2KfZhNmG2YjYuSAv',
'INin2YTZhdmI2K/ZitmEIC8g2LHZgtmFINin2YTYt9mC2YUiOiAiVHlwZSAvIG1vZGVsIC8gc2V0IG5vLiIsICLZhdit2KrZiNmK2KfYqiDYp9mE2LfZgtmF',
'ICjYp9mE2YXZgtin2LPYp9iqINij2Ygg2KfZhNio2YbZiNivKSI6ICJTZXQgY29udGVudHMgKHNpemVzIG9yIGl0ZW1zKSIsICLYp9iz2KrZitix2KfYryDZ',
'gtin2KbZhdipINin2YTYudiv2KkiOiAiSW1wb3J0IHRvb2xzIGxpc3QiLCAi2KfYrtiq2YrYp9ixINmF2YTZgSBDU1YiOiAiQ2hvb3NlIENTViBmaWxlIiwg',
'Itiq2K3ZhdmK2YQg2YbZhdmI2LDYrCDYrNin2YfYsiI6ICJEb3dubG9hZCB0ZW1wbGF0ZSIsICLZhdi52KfZitmG2KkiOiAiUHJldmlldyIsICLYp9iz2KrZ',
'itix2KfYryDYp9mE2KLZhiI6ICJJbXBvcnQgbm93IiwgItmF2YTYtdmC2KfYqiBRUiDZhNmE2LnYr9ipIjogIlRvb2wgUVIgbGFiZWxzIiwgItmC2KfYptmF',
'2Kkg2KfZhNis2LHYryI6ICJJbnZlbnRvcnkgbGlzdCIsICLYp9mE2LnYr9ivINin2YTZgdi52YTZiiI6ICJBY3R1YWwgY291bnQiLCAi2YXZhNin2K3YuNin',
'2Kog2KfZhNis2LHYryI6ICJDb3VudCBub3RlcyIsICLZhNinINiq2YjYrNivINi52K/YqSDYqNi52K8uINin2LPYqtmI2LHYr9mKINin2YTZgtin2KbZhdip',
'INij2Ygg2KPYttmK2YHZiiDYt9mC2YUiOiAiTm8gdG9vbHMgeWV0LiBJbXBvcnQgYSBsaXN0IG9yIGFkZCBhIHNldCJ9KTsKY29uc3QgQVI9J1tcXHUwNjIx',
'LVxcdTA2NTJdJyxyZT1uZXcgUmVnRXhwKCcoPzwhJytBUisnKSgnK09iamVjdC5rZXlzKEQpLnNvcnQoKGEsYik9PmIubGVuZ3RoLWEubGVuZ3RoKS5tYXAo',
'az0+ay5yZXBsYWNlKC9bLiorP14ke30oKXxbXF1cXF0vZywnXFwkJicpKS5qb2luKCd8JykrJykoPyEnK0FSKycpJywnZycpOwpsZXQgbGFuZz0nYXInO3Ry',
'eXtsYW5nPWxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi1sYW5nJyl8fCdhcid9Y2F0Y2goZSl7fQpjb25zdCBUPXM9Pmxhbmc9PT0nZW4nP1N0cmluZyhzKS5y',
'ZXBsYWNlKHJlLG09PkRbbV0pLnJlcGxhY2UoL9iML2csJywnKS5yZXBsYWNlKC/Cqy9nLCciJykucmVwbGFjZSgvwrsvZywnIicpOnM7CmZ1bmN0aW9uIHRy',
'KG4pewogIGlmKG4ubm9kZVR5cGU9PT0zKXtjb25zdCB0PVQobi5ub2RlVmFsdWUpO2lmKHQhPT1uLm5vZGVWYWx1ZSluLm5vZGVWYWx1ZT10O3JldHVybn0K',
'ICBpZihuLm5vZGVUeXBlIT09MXx8bi50YWdOYW1lPT09J1NDUklQVCd8fG4udGFnTmFtZT09PSdTVFlMRSd8fG4udGFnTmFtZT09PSdURVhUQVJFQScpcmV0',
'dXJuOwogIGZvcihjb25zdCBhIG9mIFsncGxhY2Vob2xkZXInLCd0aXRsZScsJ2FyaWEtbGFiZWwnXSlpZihuLmhhc0F0dHJpYnV0ZShhKSl7Y29uc3Qgdj1u',
'LmdldEF0dHJpYnV0ZShhKSx0PVQodik7aWYodCE9PXYpbi5zZXRBdHRyaWJ1dGUoYSx0KX0KICBuLmNoaWxkTm9kZXMuZm9yRWFjaCh0cik7Cn0KY29uc3Qg',
'ZGlyPSgpPT57ZG9jdW1lbnQuZG9jdW1lbnRFbGVtZW50LmRpcj1sYW5nPT09J2VuJz8nbHRyJzoncnRsJztkb2N1bWVudC5kb2N1bWVudEVsZW1lbnQubGFu',
'Zz1sYW5nfTsKbmV3IE11dGF0aW9uT2JzZXJ2ZXIobGlzdD0+e2lmKGxhbmchPT0nZW4nKXJldHVybjtmb3IoY29uc3QgbSBvZiBsaXN0KXtpZihtLnR5cGU9',
'PT0nY2hhcmFjdGVyRGF0YScpdHIobS50YXJnZXQpO2Vsc2UgbS5hZGRlZE5vZGVzLmZvckVhY2godHIpfX0pLm9ic2VydmUoZG9jdW1lbnQuYm9keSx7Y2hp',
'bGRMaXN0OnRydWUsc3VidHJlZTp0cnVlLGNoYXJhY3RlckRhdGE6dHJ1ZX0pOwp3aW5kb3cuQkJMPXt0OlQsZ2V0IGxhbmcoKXtyZXR1cm4gbGFuZ30sdG9n',
'Z2xlKCl7bGFuZz1sYW5nPT09J2VuJz8nYXInOidlbic7dHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1sYW5nJyxsYW5nKX1jYXRjaChlKXt9ZGlyKCl9',
'fTsKZGlyKCk7Cn0pKCk7Cjwvc2NyaXB0Pgo8c2NyaXB0PgooKCk9PnsKY29uc3QgJD0ocyxyPWRvY3VtZW50KT0+ci5xdWVyeVNlbGVjdG9yKHMpLCQkPShz',
'LHI9ZG9jdW1lbnQpPT5bLi4uci5xdWVyeVNlbGVjdG9yQWxsKHMpXTsKY29uc3QgZXNjPXY9PlN0cmluZyh2Pz8nJykucmVwbGFjZSgvWyY8PiInXS9nLGM9',
'Pih7JyYnOicmYW1wOycsJzwnOicmbHQ7JywnPic6JyZndDsnLCciJzonJnF1b3Q7JywiJyI6JyYjMzk7J31bY10pKTsKY29uc3QgbnVtPXY9Pk51bWJlcih2',
'KXx8MCxmbXQ9dj0+bnVtKHYpLnRvTG9jYWxlU3RyaW5nKCdlbi1VUycse21heGltdW1GcmFjdGlvbkRpZ2l0czoyfSk7CmNvbnN0IEJBU0U9SlNPTi5wYXJz',
'ZSgkKCcjYmFzZScpLnRleHRDb250ZW50KSxHUz13aW5kb3cuZ29vZ2xlPy5zY3JpcHQ/LnJ1bixXSD1bJ0FCRVNPJywnQUVTTyddLExFQUQ9MjsKY29uc3Qg',
'VFlQRVM9eydJc3N1ZSc6WyfYtdix2YEnLC0xXSwnUmVjZWlwdCc6WyfYp9iz2KrZhNin2YUg2KjYttin2LnYqScsMV0sJ1NoaXBtZW50IFJlY2VpcHQnOlsn',
'2KfYs9iq2YTYp9mFINi02K3ZhtipJywxXSwnVHJhbnNmZXInOlsn2KrYrdmI2YrZhCDYqNmK2YYg2KfZhNmF2K7YstmG2YrZhicsMF0sJ1RyYW5zZmVyIE91',
'dCc6WyfYqtit2YjZitmEINi12KfYr9ixJywtMV0sJ1RyYW5zZmVyIEluJzpbJ9iq2K3ZiNmK2YQg2YjYp9ix2K8nLDFdLCdSZXR1cm4gdG8gU3RvY2snOlsn',
'2KXYsdis2KfYuSDYs9mE2YrZhSDZhNmE2YXYrtiy2YYnLDFdLCdEYW1hZ2VkIFJldHVybic6WyfYpdix2KzYp9i5INiq2KfZhNmBJywwXSwnUmV0dXJuIGZv',
'ciBJbnNwZWN0aW9uJzpbJ9il2LHYrNin2Lkg2YTZhNmB2K3YtScsMF0sJ1JlbGVhc2UgZnJvbSBJbnNwZWN0aW9uJzpbJ9iu2LHZiNisINmF2YYg2KfZhNmB',
'2K3YtScsMV0sJ1JldHVybiBmb3IgUmVwYWlyJzpbJ9il2LHYrNin2Lkg2YTZhNil2LXZhNin2K0nLDBdLCdSZXR1cm4gZnJvbSBSZXBhaXInOlsn2LnZiNiv',
'2Kkg2YXZhiDYp9mE2KXYtdmE2KfYrScsMV0sJ0RhbWFnZWQgRGlzcG9zYWwnOlsn2KXYudiv2KfZhSAvINiq2K/ZiNmK2LEg2KrYp9mE2YEnLDBdLCdTdG9j',
'ayBBZGp1c3RtZW50ICgrKSc6WyfYqtiz2YjZitipINis2LHYryDYqNin2YTYstmK2KfYr9ipJywxXSwnU3RvY2sgQWRqdXN0bWVudCAoLSknOlsn2KrYs9mI',
'2YrYqSDYrNix2K8g2KjYp9mE2LnYrNiyJywtMV19Owpjb25zdCB0bmFtZT10PT5UWVBFU1t0XT8uWzBdfHxTdHJpbmcodD8/JycpLnJlcGxhY2UoL1s8PiYi',
'J10vZywnJyk7CmNvbnN0IENPTkRTPVsnTmV3IC8gVW51c2VkJywnVXNlZCAmIFdvcmtpbmcnLCdVbmRlciBJbnNwZWN0aW9uJywnVW5kZXIgUmVwYWlyJywn',
'RGFtYWdlZCddOwpjb25zdCB0b2RheT0oKT0+e2NvbnN0IGQ9bmV3IERhdGUoKTtyZXR1cm4gZC5nZXRGdWxsWWVhcigpKyctJytTdHJpbmcoZC5nZXRNb250',
'aCgpKzEpLnBhZFN0YXJ0KDIsJzAnKSsnLScrU3RyaW5nKGQuZ2V0RGF0ZSgpKS5wYWRTdGFydCgyLCcwJyl9OwpsZXQgYmFzZUl0ZW1zPUJBU0UuaXRlbXMu',
'bWFwKChbaWQsY29kZSxuYW1lLHVuaXQsbnUsbG9jQSxsb2NCLG1pbixvcGVuQSxvcGVuQl0pPT4oe2lkLGNvZGUsbmFtZSx1bml0LG51LGxvY0EsbG9jQixt',
'aW4sb3BlbkEsb3BlbkJ9KSk7CmxldCBiYXNlVHg9QkFTRS50eC5tYXAoKHQsayk9Pih7Li4udCxpZDonc2hlZXQnK2ssc2hlZXQ6dHJ1ZSxhdDprfSkpOwpj',
'b25zdCBwYWQyPW49PlN0cmluZyhuKS5wYWRTdGFydCgyLCcwJyksbGFzdERheT0oeSxtKT0+bmV3IERhdGUoRGF0ZS5VVEMoeSxtLDApKS5nZXRVVENEYXRl',
'KCk7CmNvbnN0IE9EMD1CQVNFLm9wZW5EYXRlfHwnMjAyNi0xMS0zMCc7Ci8vIGFuIGFyY2hpdmVkIGxpbmUgZGF0ZWQgYWZ0ZXIgdGhlIG9wZW5pbmcgY291',
'bnQgaXMgYSBkYXkvbW9udGggdHlwbyAoZS5nLiAyMDI2LTEyLTA4ID0gMTIgQXVnKTogc3dhcCB0aGVtIGJhY2sgd2hlbiB0aGF0IGdpdmVzIGEgdmFsaWQg',
'ZWFybGllciBkYXRlCmNvbnN0IGhkPShkYXRlLG1vbnRoKT0+e2lmKC9eXGR7NH0tXGR7Mn0tXGR7Mn0kLy50ZXN0KGRhdGUpKXtpZihkYXRlPk9EMCYmK2Rh',
'dGUuc2xpY2UoOCwxMCk8PTEyKXtjb25zdCB5PStkYXRlLnNsaWNlKDAsNCksc3c9eSsnLScrZGF0ZS5zbGljZSg4LDEwKSsnLScrZGF0ZS5zbGljZSg1LDcp',
'O2lmKHN3PD1PRDAmJitzdy5zbGljZSg1LDcpPj0xKXJldHVybiBzd31yZXR1cm4gZGF0ZX1yZXR1cm4gbW9udGg+MCYmbW9udGg8PTEyPycyMDI2LScrcGFk',
'Mihtb250aCk6Jyd9Owpjb25zdCBoZHg9aD0+e2NvbnN0IG49aGQoaC5kYXRlLGgubW9udGgpO3JldHVybiB7Li4uaCxkYXRlOm4sZml4Om4hPT1oLmRhdGUm',
'Ji9eXGR7NH0tXGR7Mn0tXGR7Mn0kLy50ZXN0KGguZGF0ZSk/aC5kYXRlOicnfX07CmxldCBoaXN0PUJBU0UuaGlzdC5tYXAoKFt3aCxtb250aCxkYXRlLHR5',
'cGUsaXRlbSxxdHksc2VyaWFsLGxvYyxyZWZdKT0+KHsuLi5oZHgoe3doLG1vbnRoLGRhdGV9KSx0eXBlLGl0ZW0scXR5LHNlcmlhbCxsb2MscmVmLGhpc3Q6',
'dHJ1ZX0pKTsKbGV0IGRiPW51bGwsZGw9bnVsbCxvbmxpbmU9ZmFsc2UscmVhZHk9ZmFsc2UsZmlyc3Q9dHJ1ZSx2aWV3PSdkYXNoJyxmaWx0ZXI9Jycsc3Ry',
'ZWFtPW51bGw7CmNvbnN0IERFRkJSQU5EPXtjb21wYW55OidUb3RhbEVuZXJnaWVzIC0gQmVuYmFuJyx0aXRsZTonV2FyZWhvdXNlIFBybycsbG9nbzonJ307',
'CmxldCBicmFuZD17Li4uREVGQlJBTkR9LGRpcnR5PWZhbHNlOwpjb25zdCBsb2dvT2s9bD0+L15kYXRhOmltYWdlXC9wbmc7YmFzZTY0LFtBLVphLXowLTkr',
'XC89XSskLy50ZXN0KGx8fCcnKT9sOicnOwpjb25zdCBzZXRCcmFuZD1kPT57YnJhbmQ9e2NvbXBhbnk6ZD8uY29tcGFueXx8REVGQlJBTkQuY29tcGFueSx0',
'aXRsZTpkPy50aXRsZXx8REVGQlJBTkQudGl0bGUsbG9nbzpsb2dvT2soZD8ubG9nbykscHJlZnM6dHlwZW9mIGQ/LnByZWZzPT09J3N0cmluZyc/ZC5wcmVm',
'czonJyx1c2Vyczp0eXBlb2YgZD8udXNlcnM9PT0nc3RyaW5nJz9kLnVzZXJzOicnfTtkb2N1bWVudC50aXRsZT1icmFuZC50aXRsZTt3aW5kb3cuX19wcmVm',
'cz1icmFuZC5wcmVmczt3aW5kb3cuX191c2Vycz1icmFuZC51c2Vyczt3aW5kb3cuQkJQJiZCQlAubG9hZCgpO3dpbmRvdy5CQlUmJkJCVS5sb2FkKCl9Owps',
'ZXQgcGFzdERvY3M9W10sUEFTVD1bXSxwYXN0U2hlZXQ9W107CmxldCBERUZNSU49QkFTRS5kZWZtaW4/PzUsT1BFTj1CQVNFLm9wZW5pbmd8fHt9LGV4dHJh',
'PXt0eDpbXSxwYXJ0czpbXSx0b29sczpbXSxjdXN0OltdLHRjYXQ6W119LElURU1TPVtdLEJZPXt9LFRYPVtdLFNUPXt9Owpjb25zdCB1aT17cTonJyxzdGF0',
'dXM6JycscGFnZTowLHR4VHlwZTonSXNzdWUnLHR4SXRlbTonJyx0eFdoOidBQkVTTycsaGlzdFE6JycsbW9udGg6dG9kYXkoKS5zbGljZSgwLDcpLHJlcFdo',
'OicnLGN3aDonQUJFU08nLGN1cjpudWxsLGRvbmU6e30sd2hvOicnLGxxOicnLHRxOicnLHllYXI6dG9kYXkoKS5zbGljZSgwLDQpLHBUeXBlOidpbnYnLHBQ',
'ZXJzb246JycscEFjdGl2ZTp0cnVlLHBNb250aDp0b2RheSgpLnNsaWNlKDAsNykscFdoOicnLHBMb2M6JycsYmxpbmQ6ZmFsc2V9Owp0cnl7T2JqZWN0LmFz',
'c2lnbih1aSxKU09OLnBhcnNlKGxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi11aScpfHwne30nKSl9Y2F0Y2goZSl7fQpjb25zdCBrZWVwPSgpPT57dHJ5e2xv',
'Y2FsU3RvcmFnZS5zZXRJdGVtKCdiYi11aScsSlNPTi5zdHJpbmdpZnkoe2N3aDp1aS5jd2gsZG9uZTp1aS5kb25lLHdobzp1aS53aG99KSl9Y2F0Y2goZSl7',
'fX07CgovKiAtLS0tLS0tLS0tIHN0b2NrIHJ1bGVzIChzYW1lIGFzIHRoZSB3b3JrYm9vaykgLS0tLS0tLS0tLSAqLwpmdW5jdGlvbiBjb21wdXRlKCl7CiAg',
'Y29uc3QgbT1uZXcgTWFwKGJhc2VJdGVtcy5tYXAoaT0+W2kuaWQsaV0pKTsKICBmb3IoY29uc3QgcCBvZiBleHRyYS5wYXJ0cyl7Y29uc3QgYj1tLmdldChw',
'LmlkKXx8e29wZW5BOjAsb3BlbkI6MH07bS5zZXQocC5pZCx7Li4uYiwuLi5wfSl9CiAgSVRFTVM9Wy4uLm0udmFsdWVzKCldO0JZPU9iamVjdC5mcm9tRW50',
'cmllcyhJVEVNUy5tYXAoaT0+W2kuaWQsaV0pKTsKICBUWD1bLi4uYmFzZVR4LC4uLmV4dHJhLnR4XS5zb3J0KChhLGIpPT5TdHJpbmcoYi5kYXRlKS5sb2Nh',
'bGVDb21wYXJlKGEuZGF0ZSl8fGIuYXQtYS5hdCk7CiAgUEFTVD1bLi4ucGFzdFNoZWV0LC4uLnBhc3REb2NzLmZsYXRNYXAoZD0+ZC5yb3dzLm1hcChyPT4o',
'e3doOnJbMF0sZGF0ZTpyWzFdLHR5cGU6clsyXSxpdGVtOnJbM10scXR5OnJbNF0scmVmOnJbNV0sbG9jOnJbNl0sc2VyaWFsOnJbN10saGlzdDp0cnVlLHBh',
'c3Q6dHJ1ZX0pKSldOwogIFNUPXt9OwogIGZvcihjb25zdCBpIG9mIElURU1TKWZvcihjb25zdCB3IG9mIFdIKVNUW2kuaWQrJ3wnK3ddPXthdjpudW0odz09',
'PSdBQkVTTyc/aS5vcGVuQTppLm9wZW5CKSxpbnNwOjAscmVwOjAsZGFtOjB9OwogIGZvcihjb25zdCBoIG9mIGhpc3Qpe2NvbnN0IHM9U1RbaC5pdGVtKyd8',
'JytoLndoXTtpZihzJiZoLnR5cGU9PT0nRGFtYWdlZCBSZXR1cm4nKXMuZGFtKz1oLnF0eX0KICBmb3IoY29uc3QgayBpbiBPUEVOKXtjb25zdCBzPVNUW2td',
'O2lmKHMpW3MuaW5zcCxzLnJlcCxzLmRhbV09T1BFTltrXX0KICBmb3IoY29uc3QgdCBvZiBUWCl7Y29uc3Qgcz1TVFt0Lml0ZW0rJ3wnK3Qud2hdO2lmKCFz',
'KWNvbnRpbnVlO2NvbnN0IHE9bnVtKHQucXR5KTsKICAgIHMuYXYrPShUWVBFU1t0LnR5cGVdPy5bMV18fDApKnE7CiAgICBpZih0LnR5cGU9PT0nUmV0dXJu',
'IGZvciBJbnNwZWN0aW9uJylzLmluc3ArPXE7aWYodC50eXBlPT09J1JlbGVhc2UgZnJvbSBJbnNwZWN0aW9uJylzLmluc3AtPXE7CiAgICBpZih0LnR5cGU9',
'PT0nUmV0dXJuIGZvciBSZXBhaXInKXMucmVwKz1xO2lmKHQudHlwZT09PSdSZXR1cm4gZnJvbSBSZXBhaXInKXMucmVwLT1xOwogICAgaWYodC50eXBlPT09',
'J0RhbWFnZWQgUmV0dXJuJylzLmRhbSs9cTtpZih0LnR5cGU9PT0nRGFtYWdlZCBEaXNwb3NhbCcpcy5kYW0tPXE7fQp9CmNvbnN0IGF2PShpZCx3KT0+dz9T',
'VFtpZCsnfCcrd10/LmF2fHwwOmF2KGlkLCdBQkVTTycpK2F2KGlkLCdBRVNPJyk7CmNvbnN0IG1pbk9mPWk9PmkubWluPT1udWxsfHxpLm1pbj09PScnP0RF',
'Rk1JTjpudW0oaS5taW4pOwpjb25zdCBzdGF0dXM9KGksdyk9Pntjb25zdCBxPWF2KGkuaWQsdyk7cmV0dXJuIHE8MD8nTkVHQVRJVkUnOnE9PT0wPydaZXJv',
'JzpxPD1taW5PZihpKT8nTG93JzonT0snfTsKY29uc3QgU05BTUU9e05FR0FUSVZFOifYqNin2YTYs9in2YTYqCcsWmVybzon2LHYtdmK2K8g2LXZgdixJyxM',
'b3c6J9mF2YbYrtmB2LYnLE9LOifZhdiq2YjZgdixJ30sU0NMUz17TkVHQVRJVkU6J2xvdycsWmVybzonbG93JyxMb3c6J3dhcm4nLE9LOidvayd9Owpjb25z',
'dCBwaWxsPXM9PmA8c3BhbiBjbGFzcz0icGlsbCAke1NDTFNbc119Ij4ke1NOQU1FW3NdfTwvc3Bhbj5gOwpjb25zdCBtb3Zlcz0oKT0+Wy4uLlRYLC4uLmhp',
'c3QsLi4uUEFTVF07CmNvbnN0IG5lZWRTaWduPXQ9PnQudHlwZT09PSdJc3N1ZSd8fHQudHlwZT09PSdUcmFuc2ZlciBPdXQnOwpmdW5jdGlvbiBjaGVjayh0',
'KXsKICBpZighQllbdC5pdGVtXSlyZXR1cm4gJ9ix2YLZhSDYtdmG2YEg2LrZitixINmF2LnYsdmI2YEnOwogIGlmKCFXSC5pbmNsdWRlcyh0LndoKSlyZXR1',
'cm4gJ9in2YTZhdiu2LLZhiDZhtin2YLYtSc7CiAgaWYoKHQudHlwZT09PSdJc3N1ZSd8fHQudHlwZT09PSdUcmFuc2ZlciBPdXQnKSYmIXQucmVmKXJldHVy',
'biAn2LHZgtmFINin2YTYpdiw2YYg2YbYp9mC2LUnOwogIGlmKCF0LnJlY3YpcmV0dXJuICfYp9mE2YXYs9iq2YTZhSDZhtin2YLYtSc7aWYoIXQuaGFuZCly',
'ZXR1cm4gJ9in2YTZhdmP2LPZhNmQ2ZHZhSDZhtin2YLYtSc7CiAgaWYodC54cmVmKXtjb25zdCBzdW09az0+VFguZmlsdGVyKHg9PngueHJlZj09PXQueHJl',
'ZiYmeC5pdGVtPT09dC5pdGVtJiZ4LnR5cGU9PT1rKS5yZWR1Y2UoKGEseCk9PmErbnVtKHgucXR5KSwwKTtpZihzdW0oJ1RyYW5zZmVyIE91dCcpIT09c3Vt',
'KCdUcmFuc2ZlciBJbicpKXJldHVybiAn2KrYrdmI2YrZhCDYutmK2LEg2YXYqtmI2KfYstmGJ30KICBpZihuZWVkU2lnbih0KSYmKCFTdHJpbmcodC53c2ln',
'KS5zdGFydHNXaXRoKCdZZXMnKXx8IVN0cmluZyh0LmVzaWcpLnN0YXJ0c1dpdGgoJ1llcycpKSlyZXR1cm4gJ9io2KfZhtiq2LjYp9ixINin2YTYqtmI2YLZ',
'iti5JzsKICByZXR1cm4gJyc7Cn0KCmZ1bmN0aW9uIHRvYXN0KHQpe2NvbnN0IGU9JCgnI3RvYXN0Jyk7ZS50ZXh0Q29udGVudD10O2UuaGlkZGVuPWZhbHNl',
'O2NsZWFyVGltZW91dCh0b2FzdC50KTt0b2FzdC50PXNldFRpbWVvdXQoKCk9PmUuaGlkZGVuPXRydWUsNDAwMCl9Ci8qIC0tLS0tLS0tLS0gc3RvcmFnZSAt',
'LS0tLS0tLS0tICovCmNvbnN0IHBlcnNpc3Q9KCk9Pnt0cnl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oJ2JiLWRhdGEnLEpTT04uc3RyaW5naWZ5KGV4dHJhKSk7',
'cmV0dXJuIHRydWV9Y2F0Y2goZSl7dG9hc3QoJ9mF2LPYp9it2Kkg2KfZhNmF2KrYtdmB2K0g2YXZhdiq2YTYptip2Iwg2KfZhNiq2LrZitmK2LEg2YTZhSDZ',
'itmP2K3Zgdi4Jyk7cmV0dXJuIGZhbHNlfX07CmxldCBjaGFpbj1Qcm9taXNlLnJlc29sdmUoKTsKY29uc3QgY2FsbD0oZm4sYXJncz1bXSk9Pm5ldyBQcm9t',
'aXNlKChvayxubyk9Pmdvb2dsZS5zY3JpcHQucnVuLndpdGhTdWNjZXNzSGFuZGxlcihvaykud2l0aEZhaWx1cmVIYW5kbGVyKG5vKVtmbl0oLi4uYXJncykp',
'OwpmdW5jdGlvbiBhcHBseShkKXtzZXRCcmFuZChkLmJyYW5kKTtPUEVOPWQub3BlbmluZztERUZNSU49ZC5kZWZtaW47YmFzZUl0ZW1zPWQuaXRlbXM7YmFz',
'ZVR4PVtdO09QRU5fREFURT1kLm9wZW5EYXRlfHxPUEVOX0RBVEU7aGlzdD1kLmhpc3QubWFwKGg9Pih7Li4uaGR4KGgpLGhpc3Q6dHJ1ZX0pKTtwYXN0U2hl',
'ZXQ9KGQucGFzdHx8W10pLm1hcChoPT4oey4uLmgsaGlzdDp0cnVlLHBhc3Q6dHJ1ZX0pKTtCQVNFLnBlb3BsZT1kLnBlb3BsZTtleHRyYT17dHg6ZC50eCxw',
'YXJ0czpbXSx0b29sczpkLnRvb2xzLGN1c3Q6ZC5jdXN0fHxbXSx0Y2F0OmQudGNhdHx8W119O2NvbXB1dGUoKX0KY29uc3QgZmFpbD1lPT57dG9hc3QoJ9mE',
'2YUg2YrYqtmFINin2YTYrdmB2Lgg2KPZiCDYp9mE2YLYsdin2KHYqTogJytTdHJpbmcoZT8ubWVzc2FnZXx8ZSkuc2xpY2UoMCwxNTApKTtyZXR1cm4gZmFs',
'c2V9OwpmdW5jdGlvbiBzaGVldE9wKGZuLGFyZ3Mpe2NvbnN0IHJvbGU9d2luZG93LkJCVT9CQlUudXNlcigpPy5yb2xlOicnO2NvbnN0IGFsbG93ZWQ9Zm49',
'PT0nc2F2ZUJyYW5kJ3x8Zm49PT0nc2F2ZUl0ZW0nfHxmbj09PSd2b2lkVHgnfHxmbj09PSd2b2lkQ3VzdCd8fGZuPT09J3ZvaWRUY2F0J3x8Zm49PT0ncmVz',
'ZXRVc2VyUGluJ3x8Zm49PT0nc2F2ZVVzZXInfHxmbj09PSdzZXRVc2VyQWN0aXZlJz9yb2xlPT09J2FkbWluJzpmbj09PSdzaWduRWxlY3RyaWNhbCc/cm9s',
'ZT09PSdlbGVjdHJpY2FsJzpmbj09PSdzaWduV2FyZWhvdXNlJ3x8Zm49PT0nc2lnbkVsZWN0cmljYWxCeVBpbic/QkJVLmNhbignd3JpdGUnKTpCQlUuY2Fu',
'KCd3cml0ZScpO2lmKHdpbmRvdy5CQlUmJiFhbGxvd2VkKXt0b2FzdCgn2LXZhNin2K3Zitiq2YMg2YTYpyDYqtiz2YXYrSDYqNin2YTYqti52K/ZitmEJyk7',
'cmV0dXJuIFByb21pc2UucmVzb2x2ZShmYWxzZSl9Y29uc3QgcD1jaGFpbi50aGVuKCgpPT5jYWxsKGZuLGFyZ3MpKS50aGVuKGQ9PnthcHBseShkKTtyZXR1',
'cm4gdHJ1ZX0sZmFpbCk7Y2hhaW49cC5jYXRjaCgoKT0+e30pO3JldHVybiBwfQpmdW5jdGlvbiB3cml0ZShjb2wsaWQsZG9jKXsKICBpZih3aW5kb3cuQkJV',
'JiYhQkJVLmNhbignd3JpdGUnKSl7dG9hc3QoJ9i12YTYp9it2YrYqtmDINmE2Kcg2KrYs9mF2K0g2KjYp9mE2KrYudiv2YrZhCcpO3JldHVybiBQcm9taXNl',
'LnJlc29sdmUoZmFsc2UpfQogIGlmKEdTKXtpZihkb2M9PT1udWxsKXtjb25zdCB3aHk9cHJvbXB0KCfYp9mD2KrYqCDYs9io2Kgg2KfZhNil2YTYutin2KEg',
'2KfZhNil2KzYqNin2LHZiicpO2lmKCF3aHl8fHdoeS50cmltKCkubGVuZ3RoPDMpcmV0dXJuIFByb21pc2UucmVzb2x2ZShmYWxzZSk7aWYoY29sPT09J3Rj',
'YXQnKXJldHVybiBzaGVldE9wKCd2b2lkVGNhdCcsW2lkLHdoeV0pO2lmKGNvbD09PSdjdXN0JylyZXR1cm4gc2hlZXRPcCgndm9pZEN1c3QnLFtpZCx3aHld',
'KTtpZihjb2w9PT0ndHgnKXJldHVybiBzaGVldE9wKCd2b2lkVHgnLFtpZCx3aHldKTtyZXR1cm4gUHJvbWlzZS5yZXNvbHZlKGZhbHNlKX1pZihjb2w9PT0n',
'dGNhdCcpcmV0dXJuIHNoZWV0T3AoJ3NhdmVUY2F0JyxbW3suLi5kb2MsaWR9XV0pO2lmKGNvbD09PSdjdXN0JylyZXR1cm4gc2hlZXRPcCgnc2F2ZUN1c3Qn',
'LFt7Li4uZG9jLGlkfV0pO2lmKGNvbD09PSd0eCcpcmV0dXJuIHNoZWV0T3AoJ3NhdmVUeCcsW1t7Li4uZG9jLGlkfV1dKTtyZXR1cm4gc2hlZXRPcChjb2w9',
'PT0ncGFydHMnPydzYXZlSXRlbSc6J3NhdmVUb29sJyxbey4uLmRvYyxpZH1dKX0KICBpZighb25saW5lKXtjb25zdCBhPWV4dHJhW2NvbF0saz1hLmZpbmRJ',
'bmRleCh4PT54LmlkPT09aWQpO2lmKGRvYz09PW51bGwpe2lmKGs+PTApYS5zcGxpY2UoaywxKX1lbHNlIGs8MD9hLnB1c2goey4uLmRvYyxpZH0pOmFba109',
'ey4uLmRvYyxpZH07Y29uc3Qgb2s9cGVyc2lzdCgpO2NvbXB1dGUoKTtyZXR1cm4gUHJvbWlzZS5yZXNvbHZlKG9rKX0KICBjb25zdCBwPWNoYWluLnRoZW4o',
'KCk9Pntjb25zdCByPWRiLmRvYygoY29sPT09J2N1c3QnPydjdXN0b2R5Jzpjb2wpKycvJytpZCk7aWYoZG9jPT09bnVsbClyZXR1cm4gci5kZWxldGUoKTtj',
'b25zdCBjPXsuLi5kb2N9O2RlbGV0ZSBjLmlkO3JldHVybiByLnNldChjKX0pLnRoZW4oKCk9Pntjb25zdCBhPWV4dHJhW2NvbF0saz1hLmZpbmRJbmRleCh4',
'PT54LmlkPT09aWQpO2lmKGRvYz09PW51bGwpe2lmKGs+PTApYS5zcGxpY2UoaywxKX1lbHNlIGs8MD9hLnB1c2goey4uLmRvYyxpZH0pOmFba109ey4uLmRv',
'YyxpZH07Y29tcHV0ZSgpO3JldHVybiB0cnVlfSxlPT57dG9hc3QoZS5jb2RlPT09J3F1b3RhX2V4Y2VlZGVkJz8n2YLYp9i52K/YqSDYp9mE2KjZitin2YbY',
'p9iqINin2YXYqtmE2KPYqic6J9in2YTYrdmB2Lgg2YTZhSDZitiq2YUuINiq2KPZg9ivINmF2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrY',
'qSDYp9mE2KrYudiv2YrZhCcpO3JldHVybiBmYWxzZX0pOwogIGNoYWluPXA7cmV0dXJuIHA7Cn0KY29uc3QgdWlkPXA9PnArRGF0ZS5ub3coKS50b1N0cmlu',
'ZygzNikrTWF0aC5yYW5kb20oKS50b1N0cmluZygzNikuc2xpY2UoMiw2KTsKY29uc3QgZnVsbD10PT4oe2RhdGU6dG9kYXkoKSx5bToodC5kYXRlfHx0b2Rh',
'eSgpKS5zbGljZSgwLDcpLHNlcmlhbDonJyxsb2M6JycseHJlZjonJyxub3RlczonJyxjb25kOicnLHJlZjonJyxyZWN2OicnLGhhbmQ6Jycsd3NpZzonTm8g',
'LSDZhNinJyxlc2lnOidObyAtINmE2KcnLGJ5Oih3aW5kb3cuQkJVJiZCQlUudXNlcigpPy5uYW1lKXx8JycsLi4udCxhdDpEYXRlLm5vdygpfSk7CmNvbnN0',
'IGFkZFR4PXQ9PndyaXRlKCd0eCcsdWlkKCd0JyksZnVsbCh0KSk7CgpmdW5jdGlvbiByZWZyZXNoKCl7Y29uc3QgcD1jaGFpbi50aGVuKCgpPT5jYWxsKCdn',
'ZXREYXRhJykpLnRoZW4oZD0+e2FwcGx5KGQpO3JlYWR5PXRydWU7Y2hhbmdlZCgpfSxmYWlsKTtjaGFpbj1wLmNhdGNoKCgpPT57fSk7cmV0dXJuIHB9CmFz',
'eW5jIGZ1bmN0aW9uIGJvb3QoKXsKICBpZihHUyl7b25saW5lPXRydWU7cmVhZHk9ZmFsc2U7cmVuZGVyKCk7aWYod2luZG93LldQQXV0aFJlYWR5KWF3YWl0',
'IHdpbmRvdy5XUEF1dGhSZWFkeTtpZighd2luZG93LldQQXBpPy5hdXRoZW50aWNhdGVkKCkpcmV0dXJuO2F3YWl0IHJlZnJlc2goKTtzZXRJbnRlcnZhbCgo',
'KT0+e2lmKCFkb2N1bWVudC5oaWRkZW4mJiEkKCcjZGxnJykub3BlbilyZWZyZXNoKCl9LDYwMDAwKTtyZXR1cm59CiAgdHJ5e2lmKHdpbmRvdy5jbGF1ZGUp',
'e2RiPWF3YWl0IGNsYXVkZS51c2UoJ2RiJyk7ZGw9YXdhaXQgY2xhdWRlLnVzZSgnZG93bmxvYWRzJyl9fWNhdGNoKGUpe30KICBpZighZGIpe3RyeXtwYXN0',
'RG9jcz1KU09OLnBhcnNlKGxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi1wYXN0Jyl8fCdbXScpfWNhdGNoKGUpe310cnl7c2V0QnJhbmQoSlNPTi5wYXJzZShs',
'b2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItYnJhbmQnKSkpfWNhdGNoKGUpe310cnl7T2JqZWN0LmFzc2lnbihleHRyYSxKU09OLnBhcnNlKGxvY2FsU3RvcmFn',
'ZS5nZXRJdGVtKCdiYi1kYXRhJyl8fCd7fScpKX1jYXRjaChlKXt9Y29tcHV0ZSgpO3JlYWR5PXRydWU7cmVuZGVyKHRydWUpO3JldHVybn0KICBvbmxpbmU9',
'dHJ1ZTtjb21wdXRlKCk7cmVuZGVyKCk7CiAgZGIuZG9jKCdzZXR0aW5ncy9icmFuZCcpLm9uU25hcHNob3QoZD0+e3NldEJyYW5kKGQuZGF0YSgpKTtjaGFu',
'Z2VkKCl9LCgpPT57fSk7CiAgY29uc3QgZ290PXt9OwogIGNvbnN0IG1vbnRocz1bXTtmb3IobGV0IGQ9bmV3IERhdGUoMjAyNiwxMSwxKTtkPD1uZXcgRGF0',
'ZSgpO2Quc2V0TW9udGgoZC5nZXRNb250aCgpKzEpKW1vbnRocy5wdXNoKGQuZ2V0RnVsbFllYXIoKSsnLScrU3RyaW5nKGQuZ2V0TW9udGgoKSsxKS5wYWRT',
'dGFydCgyLCcwJykpOwogIGlmKCFtb250aHMubGVuZ3RoKW1vbnRocy5wdXNoKCcyMDI2LTEyJyk7CiAgY29uc3QgbmVlZD1tb250aHMubGVuZ3RoKzUsZmFp',
'bD0oKT0+dG9hc3QoJ9iq2LnYsNixINmC2LHYp9ih2Kkg2KfZhNio2YrYp9mG2KfYqi4g2KfZhNij2LHYtdiv2Kkg2KfZhNmF2LnYsdmI2LbYqSDZgtivINmE',
'2Kcg2KrZg9mI2YYg2YXYrdiv2KvYqScpOwogIGNvbnN0IGRvbmU9az0+e2dvdFtrXT0xO2NvbXB1dGUoKTtyZWFkeT1PYmplY3Qua2V5cyhnb3QpLmxlbmd0',
'aD09PW5lZWQ7Y2hhbmdlZCgpfTsKICBkYi5jb2xsZWN0aW9uKCdjdXN0b2R5JykubGltaXQoMTAwMCkub25TbmFwc2hvdChxPT57ZXh0cmEuY3VzdD1xLmRv',
'Y3MubWFwKGQ9Pih7Li4uZC5kYXRhKCksaWQ6ZC5pZH0pKTtkb25lKCdjdXN0b2R5Jyl9LGZhaWwpOwogIGRiLmNvbGxlY3Rpb24oJ3Bhc3QnKS5saW1pdCgz',
'MDApLm9uU25hcHNob3QocT0+e3Bhc3REb2NzPXEuZG9jcy5tYXAoZD0+KHsuLi5kLmRhdGEoKSxpZDpkLmlkfSkpO2RvbmUoJ3Bhc3QnKX0sZmFpbCk7CiAg',
'Zm9yKGNvbnN0IGNvbCBvZiBbJ3BhcnRzJywndG9vbHMnLCd0Y2F0J10pZGIuY29sbGVjdGlvbihjb2wpLmxpbWl0KDEwMDApLm9uU25hcHNob3QocT0+e2V4',
'dHJhW2NvbF09cS5kb2NzLm1hcChkPT4oey4uLmQuZGF0YSgpLGlkOmQuaWR9KSk7ZG9uZShjb2wpfSxmYWlsKTsKICBmb3IoY29uc3QgeW0gb2YgbW9udGhz',
'KWRiLmNvbGxlY3Rpb24oJ3R4Jykud2hlcmUoJ3ltJywnPT0nLHltKS5saW1pdCgxMDAwKS5vblNuYXBzaG90KHE9PntleHRyYS50eD1leHRyYS50eC5maWx0',
'ZXIodD0+dC55bSE9PXltKS5jb25jYXQocS5kb2NzLm1hcChkPT4oey4uLmQuZGF0YSgpLGlkOmQuaWR9KSkpO2lmKHEuc2l6ZT49MTAwMCl0b2FzdCgn2KrY',
'rNin2YjYstiqIDEwMDAg2K3YsdmD2Kkg2YHZiiDYtNmH2LEgJyt5bSsn2Iwg2KfZhNij2LHYtdiv2Kkg2YLYryDYqtmD2YjZhiDZhtin2YLYtdipJyk7ZG9u',
'ZSh5bSl9LGZhaWwpOwogIHNldFRpbWVvdXQoKCk9PntpZighcmVhZHkpdG9hc3QoJ9mE2YUg2YbYtdmEINmE2YLYp9i52K/YqSDYp9mE2KjZitin2YbYp9iq',
'INio2LnYrycpfSwxMDAwMCk7Cn0KZnVuY3Rpb24gY2hhbmdlZCgpewogIGlmKCFyZWFkeSlyZXR1cm47Y29uc3QgYT1kb2N1bWVudC5hY3RpdmVFbGVtZW50',
'OwogIGlmKCQoJyN2aWV3JykuY29udGFpbnMoYSkmJi9JTlBVVHxTRUxFQ1R8VEVYVEFSRUEvLnRlc3QoYS50YWdOYW1lKSl7YS5hZGRFdmVudExpc3RlbmVy',
'KCdibHVyJywoKT0+c2V0VGltZW91dChjaGFuZ2VkLDIwMCkse29uY2U6dHJ1ZX0pO3JldHVybn0KICBpZihkaXJ0eSYmWydtb3ZlJywndG9vbHMnLCdjb3Vu',
'dCcsJ3NldHRpbmdzJ10uaW5jbHVkZXModmlldykpe2lmKHZpZXc9PT0nbW92ZScpaGludCgpO3JldHVybn0KICByZW5kZXIoZmlyc3QpO2ZpcnN0PWZhbHNl',
'Owp9CgovKiAtLS0tLS0tLS0tIG5hdmlnYXRpb24gLS0tLS0tLS0tLSAqLwpjb25zdCBJQ09OPXt0Y2F0OidNNCA0aDZ2Nkg0ek0xNCA0aDZ2NmgtNnpNNCAx',
'NGg2djZINHpNMTQgMTRoMnYyaC0yek0xOCAxOGgydjJoLTJ6TTE0IDE4aDJ2MmgtMnpNMTggMTRoMnYyaC0yeicsY3VzdDonTTkgM2g2bDEgMmgzdjE2SDVW',
'NWgzek04IDExaDhNOCAxNWg4JyxwcmludDonTTcgOFYzaDEwdjVNNyAxN0g0di03aDE2djdoLTNNNyAxNGgxMHY3SDd6JyxzZXR0aW5nczonTTQgN2gxME0x',
'OCA3aDJNNCAxN2gyTTEwIDE3aDEwTTE0IDV2NE04IDE1djQnLGRhc2g6J000IDEzaDZWNEg0ek0xNCAyMGg2di05aC02ek00IDIwaDZ2LTRINHpNMTQgOGg2',
'VjRoLTZ6JyxpdGVtczonTTMgOGw5LTUgOSA1djhsLTkgNS05LTV6TTMgOGw5IDUgOS01TTEyIDEzdjgnLGNvdW50OidNNCA4VjRoNE0xNiA0aDR2NE0yMCAx',
'NnY0aC00TTggMjBINHYtNE03IDEyaDEwJyxtb3ZlOidNNyA3aDEzTTE2IDNsNCA0LTQgNE0xNyAxN0g0TTggMTNsLTQgNCA0IDQnLGxhYmVsczonTTQgNGg2',
'djZINHpNMTQgNGg2djZoLTZ6TTQgMTRoNnY2SDR6TTE0IDE0aDJ2MmgtMnpNMTggMThoMnYyaC0yeicsbG9nOidNOCA2aDEyTTggMTJoMTJNOCAxOGgxMk00',
'IDZoLjAxTTQgMTJoLjAxTTQgMThoLjAxJyxyZXA6J000IDIwVjRNNCAyMGgxNk04IDE2di01TTEzIDE2VjdNMTggMTZ2LTgnLHN0b2NrOidNMTIgM2w4IDN2',
'NmMwIDUtNCA4LTggOS00LTEtOC00LTgtOVY2eicsdG9vbHM6J00xNCA2YTQgNCAwIDAgMC01IDVsLTUgNSA0IDQgNS01YTQgNCAwIDAgMCA1LTVsLTMgMy0z',
'LTN6J307CmNvbnN0IFBBR0VTPVtbJ2Rhc2gnLCfZhNmI2K3YqSDYp9mE2KrYrdmD2YUnXSxbJ2l0ZW1zJywn2KfZhNij2LXZhtin2YEnXSxbJ21vdmUnLCfY',
'rdix2YPYqSDYrNiv2YrYr9ipJ10sWydjb3VudCcsJ9mF2LPYrSDZiNis2LHYryBRUiddLFsnc3RvY2snLCfYrdin2YTYqSDYp9mE2YXYrtiy2YjZhiddLFsn',
'YmFsJywn2KfZhNij2LHYtdiv2KknXSxbJ2xvZycsJ9in2YTYs9is2YQnXSxbJ3JlcCcsJ9iq2YLYsdmK2LEg2KfZhNin2LPYqtmH2YTYp9mDJ10sWyd0b29s',
'cycsJ9i52YfYr9ipINin2YTYo9iv2YjYp9iqJ10sWyd0Y2F0Jywn2KzYsdivINin2YTYudiv2KknXSxbJ2N1c3QnLCfYs9mG2K/Yp9iqINin2YTYudmH2K/Y',
'qSddLFsnbGFiZWxzJywn2YXZhNi12YLYp9iqIFFSJ10sWydwcmludCcsJ9i32KjYp9i52Kkg2YhXb3JkJ10sWydzZXR0aW5ncycsJ9in2YTYpdi52K/Yp9iv',
'2KfYqiddXTsKZnVuY3Rpb24gcmVuZGVyKGFuaW1hdGUpewogICQoJyNuYXYnKS5pbm5lckhUTUw9YDxkaXYgY2xhc3M9ImxvZ28iPiR7YnJhbmQubG9nbz9g',
'PGltZyBzcmM9IiR7YnJhbmQubG9nb30iIGFsdD0iIj5gOmA8aT4ke2VzYyhicmFuZC50aXRsZS50cmltKClbMF18fCfZhScpfTwvaT5gfTxzcGFuPiR7ZXNj',
'KGJyYW5kLnRpdGxlKX08L3NwYW4+PC9kaXY+YCsod2luZG93LkJCUD9CQlAucGFnZXMoUEFHRVMpOlBBR0VTKS5tYXAoKFtrLHRdKT0+YDxidXR0b24gZGF0',
'YS1nbz0iJHtrfSIgJHtrPT09dmlldz8nYXJpYS1jdXJyZW50PSJwYWdlIic6Jyd9Pjxzdmcgdmlld0JveD0iMCAwIDI0IDI0Ij48cGF0aCBkPSIke0lDT05b',
'a119Ii8+PC9zdmc+JHt0fTwvYnV0dG9uPmApLmpvaW4oJycpK2Ake3dpbmRvdy5CQlU/QkJVLm5hdkh0bWwoKTonJ308YnV0dG9uIGRhdGEtc2t5PSIxIj48',
'c3ZnIHZpZXdCb3g9IjAgMCAyNCAyNCI+PGNpcmNsZSBjeD0iMTIiIGN5PSIxMiIgcj0iNCIvPjxwYXRoIGQ9Ik0xMiAydjJNMTIgMjB2Mk00LjkgNC45bDEu',
'NCAxLjRNMTcuNyAxNy43bDEuNCAxLjRNMiAxMmgyTTIwIDEyaDJNNC45IDE5LjFsMS40LTEuNE0xNy43IDYuM2wxLjQtMS40Ii8+PC9zdmc+2K7ZhNmB2YrY',
'qSDYp9mE2LTZhdizPC9idXR0b24+PGJ1dHRvbiBkYXRhLWxhbmc9IjEiPjxzdmcgdmlld0JveD0iMCAwIDI0IDI0Ij48cGF0aCBkPSJNMTIgM2E5IDkgMCAx',
'IDAgMCAxOCA5IDkgMCAwIDAgMC0xOE0zIDEyaDE4TTEyIDNjMyAzIDMgMTUgMCAxOE0xMiAzYy0zIDMtMyAxNSAwIDE4Ii8+PC9zdmc+JHtCQkwubGFuZz09',
'PSdlbic/J1x1MDYzOVx1MDYzMVx1MDYyOFx1MDY0YSc6J0VuZ2xpc2gnfTwvYnV0dG9uPjxkaXYgY2xhc3M9InN0YXR1cyI+PHNwYW4gY2xhc3M9ImRvdCI+',
'PC9zcGFuPiR7R1M/J9mF2KrYtdmEINio2KfZhNi02YrYqic6b25saW5lPyfZhdiq2LXZhNiMINin2YTYrdix2YPYp9iqINmF2K3ZgdmI2LjYqSc6J9mG2LPY',
'rtipINi52YTZiSDZh9iw2Kcg2KfZhNis2YfYp9iyJ308L2Rpdj5gOwogIGNvbnN0IHY9JCgnI3ZpZXcnKTt2LmNsYXNzTmFtZT1hbmltYXRlPydhbmltJzon',
'JzsKICBpZighcmVhZHkpe3YuaW5uZXJIVE1MPSc8ZGl2IGNsYXNzPSJjYXJkIj7YrNin2LHZiiDYqtit2YXZitmEINin2YTYrdix2YPYp9iq4oCmPC9kaXY+',
'JztyZXR1cm59CiAgdi5pbm5lckhUTUw9YDxoZWFkZXI+PGgxPiR7UEFHRVMuZmluZChwPT5wWzBdPT09dmlldylbMV19PC9oMT48c3BhbiBjbGFzcz0ibXV0',
'Ij4ke2VzYyhicmFuZC5jb21wYW55KX0gwrcgJHtuZXcgRGF0ZSgpLnRvTG9jYWxlRGF0ZVN0cmluZyhCQkwubGFuZz09PSdlbic/J2VuLUdCJzonYXItRUcn',
'LHt3ZWVrZGF5Oidsb25nJyxkYXk6J251bWVyaWMnLG1vbnRoOidsb25nJ30pfTwvc3Bhbj48L2hlYWRlcj5gK1ZJRVdTW3ZpZXddKCk7CiAgQUZURVJbdmll',
'd10/LihhbmltYXRlKTsKfQpmdW5jdGlvbiBnbyhrKXtpZihrIT09J3Rvb2xzJyl1aS50cHJlPW51bGw7aWYod2luZG93LkJCVSYmIUJCVS5wYWdlKGspKWs9',
'J2Rhc2gnO2RpcnR5PWZhbHNlO3N0b3BDYW0oKTt2aWV3PWs7dWkuY3VyPW51bGw7dWkucGFnZT0wO3JlbmRlcih0cnVlKTtzY3JvbGxUbygwLDApfQpjb25z',
'dCBWSUVXUz17fSxBRlRFUj17fTsKY29uc3QgdGFibGU9KGhlYWRzLHJvd3MsZW1wdHkpPT5gPGRpdiBjbGFzcz0ic2Nyb2xsIj48dGFibGU+PHRoZWFkPjx0',
'cj4ke2hlYWRzLm1hcChoPT5gPHRoPiR7aH08L3RoPmApLmpvaW4oJycpfTwvdHI+PC90aGVhZD48dGJvZHk+JHtyb3dzfHxgPHRyPjx0ZCBjb2xzcGFuPSIk',
'e2hlYWRzLmxlbmd0aH0iPiR7ZW1wdHl8fCfZhNinINiq2YjYrNivINio2YrYp9mG2KfYqid9PC90ZD48L3RyPmB9PC90Ym9keT48L3RhYmxlPjwvZGl2PmA7',
'CmNvbnN0IHdoU2VsPShpZCxzZWwsYWxsKT0+YDxzZWxlY3QgaWQ9IiR7aWR9IiBuYW1lPSIke2lkfSI+JHthbGw/JzxvcHRpb24gdmFsdWU9IiI+2KfZhNmF',
'2K7YstmG2YrZhjwvb3B0aW9uPic6Jyd9JHtXSC5tYXAodz0+YDxvcHRpb24gJHtzZWw9PT13PydzZWxlY3RlZCc6Jyd9PiR7d308L29wdGlvbj5gKS5qb2lu',
'KCcnKX08L3NlbGVjdD5gOwpjb25zdCBpdGVtTGluaz1pZD0+YDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1pdGVtPSIke2VzYyhpZCl9IiBkaXI9Imx0ciI+',
'JHtlc2MoQllbaWRdPy5jb2RlfHxpZCl9PC9idXR0b24+YDsKCi8qIC0tLS0tLS0tLS0gZGFzaGJvYXJkIC0tLS0tLS0tLS0gKi8KZnVuY3Rpb24gdGFuayh3',
'LG4pewogIGNvbnN0IGluU3RvY2s9SVRFTVMuZmlsdGVyKGk9PmF2KGkuaWQsdyk+bWluT2YoaSkpLmxlbmd0aCxwPUlURU1TLmxlbmd0aD9pblN0b2NrL0lU',
'RU1TLmxlbmd0aDowLHk9MTMwLXAqMTIwLHVuaXRzPUlURU1TLnJlZHVjZSgocyxpKT0+cythdihpLmlkLHcpLDApOwogIGxldCBkPSdNMCAwJztmb3IobGV0',
'IHg9MDt4PDI4MDt4Kz00MClkKz0ncTEwIC03IDIwIDB0MjAgMCc7ZCs9J1YxNDBIMFonOwogIHJldHVybiBgPGJ1dHRvbiBjbGFzcz0idGFuayAke2ZpbHRl',
'cj09PXc/J3NlbCc6Jyd9IiBkYXRhLWZpbHRlcj0iJHt3fSIgYXJpYS1wcmVzc2VkPSIke2ZpbHRlcj09PXd9Ij48c3ZnIHZpZXdCb3g9IjAgMCAxNjAgMTQw',
'IiBhcmlhLWhpZGRlbj0idHJ1ZSI+PGRlZnM+PGNsaXBQYXRoIGlkPSJjJHtufSI+PHJlY3QgeD0iMTUiIHk9IjEwIiB3aWR0aD0iMTMwIiBoZWlnaHQ9IjEy',
'MCIgcng9IjEyIi8+PC9jbGlwUGF0aD48L2RlZnM+PHJlY3QgeD0iMTUiIHk9IjEwIiB3aWR0aD0iMTMwIiBoZWlnaHQ9IjEyMCIgcng9IjEyIiBmaWxsPSJ2',
'YXIoLS1zb2Z0KSIvPjxnIGNsaXAtcGF0aD0idXJsKCNjJHtufSkiPjxnIGNsYXNzPSJmaWxsIj48ZyB0cmFuc2Zvcm09InRyYW5zbGF0ZSgwICR7eX0pIj48',
'cGF0aCBjbGFzcz0id2F2ZSIgZD0iJHtkfSIgZmlsbD0idmFyKC0tdyR7bn0pIi8+PC9nPjwvZz48L2c+PHJlY3QgeD0iMTUiIHk9IjEwIiB3aWR0aD0iMTMw',
'IiBoZWlnaHQ9IjEyMCIgcng9IjEyIiBmaWxsPSJub25lIiBzdHJva2U9InZhcigtLWxpbmUpIiBzdHJva2Utd2lkdGg9IjMiLz48dGV4dCB4PSI4MCIgeT0i',
'NzgiIHRleHQtYW5jaG9yPSJtaWRkbGUiIGZvbnQtc2l6ZT0iMjgiIGZvbnQtd2VpZ2h0PSI5MDAiIGZpbGw9InZhcigtLWZnKSIgc3Ryb2tlPSJ2YXIoLS1j',
'YXJkKSIgc3Ryb2tlLXdpZHRoPSI0IiBzdHlsZT0icGFpbnQtb3JkZXI6c3Ryb2tlIj4ke01hdGgucm91bmQocCoxMDApfSU8L3RleHQ+PC9zdmc+PGRpdj48',
'Yj7Zhdiu2LLZhiAke3d9PC9iPjwvZGl2PjxkaXYgY2xhc3M9Im11dCI+JHtmbXQodW5pdHMpfSDZiNit2K/YqSDCtyAke2luU3RvY2t9INi12YbZgSDZgdmI',
'2YIg2KfZhNit2K88L2Rpdj48L2J1dHRvbj5gOwp9CmNvbnN0IGhiYXJzPShyb3dzLGNvbG9yKT0+e2NvbnN0IG14PU1hdGgubWF4KDEsLi4ucm93cy5tYXAo',
'cj0+clsxXSkpO3JldHVybiByb3dzLm1hcCgoW24sdixpZF0pPT5gPGRpdiBjbGFzcz0iYnJvdyIgc3R5bGU9ImdyaWQtdGVtcGxhdGUtY29sdW1uczptaW5t',
'YXgoMCwxNzBweCkgbWlubWF4KDAsMWZyKSI+PHNwYW4gdGl0bGU9IiR7ZXNjKG4pfSIgZGlyPSJhdXRvIj4ke2VzYyhuKX08L3NwYW4+PGRpdiBjbGFzcz0i',
'YmFycyI+PGRpdiBzdHlsZT0iaGVpZ2h0OjE0cHgiPjxzcGFuIGNsYXNzPSJiYXIiIHN0eWxlPSJ3aWR0aDoke3YvbXgqODJ9JTtiYWNrZ3JvdW5kOiR7Y29s',
'b3J9Ij48L3NwYW4+JHtmbXQodil9PC9kaXY+PC9kaXY+PC9kaXY+YCkuam9pbignJyl8fCc8cCBjbGFzcz0ibXV0Ij7ZhNinINiq2YjYrNivINio2YrYp9mG',
'2KfYqjwvcD4nfTsKVklFV1MuZGFzaD0oKT0+ewogIGNvbnN0IFI9cGZSYW5nZSgpLGluUj1tPT57Y29uc3QgZD1lZmZEYXRlKG0uZGF0ZSk7cmV0dXJuIGQm',
'JmQ+PVIuZnJvbSYmZDw9Ui50b30sbXM9YWxsRXZlbnRzKCkuZmlsdGVyKGU9PighZmlsdGVyfHxlLndoPT09ZmlsdGVyKSYmaW5GbG93KGUsUi5mcm9tLFIu',
'dG8pKS5tYXAoZT0+KHt0eXBlOmUudCxpdGVtOmUuaWQscXR5OmUucSx3aDplLndoLGRhdGU6ZS5kfSkpLHllYXI9Ui5sYWJlbCxQQz1jYWxjKFIuZnJvbSxS',
'LnRvLGZpbHRlciksU0c9ZWZmR3JhbihSKSxTUz1zZXJpZXMoUi5mcm9tLFIudG8sZmlsdGVyLFNHKTsKICBjb25zdCBjPXtPSzowLExvdzowLFplcm86MCxO',
'RUdBVElWRTowfTtJVEVNUy5mb3JFYWNoKGk9PmNbc3RhdHVzKGksZmlsdGVyKV0rKyk7CiAgY29uc3QgdW5pdHM9UEMuVC5jbG9zZSxpc3N1ZWQ9bXMuZmls',
'dGVyKG09Pm0udHlwZT09PSdJc3N1ZScpLnJlZHVjZSgocyxtKT0+cytudW0obS5xdHkpLDApOwogIGNvbnN0IGRhbT1JVEVNUy5yZWR1Y2UoKHMsaSk9PnMr',
'KGZpbHRlcj9bZmlsdGVyXTpXSCkucmVkdWNlKChhLHcpPT5hK1NUW2kuaWQrJ3wnK3ddLmRhbSwwKSwwKTsKICBjb25zdCBBPVNTLkIubWFwKGI9PmIuaXNz',
'KSxCPVNTLkIubWFwKGI9PmIuZG1nKSxDPVNTLkIubWFwKGI9PmIucmV0KSxteD1NYXRoLm1heCgxLC4uLkEsLi4uQiwuLi5DKTsKICBjb25zdCBjc2VyPVtb',
'QSwndmFyKC0tdzEpJywn2LXYsdmBJ10sW0IsJ3ZhcigtLWJhZCknLCfYqtin2YTZgSDYsdin2KzYuSddLFtDLCd2YXIoLS1vayknLCfYs9mE2YrZhSDYsdin',
'2KzYuSddXTsKICBjb25zdCB1c2VkPXt9O21zLmZvckVhY2gobT0+e2lmKG0udHlwZT09PSdJc3N1ZScpdXNlZFttLml0ZW1dPSh1c2VkW20uaXRlbV18fDAp',
'K251bShtLnF0eSl9KTsKICBjb25zdCB0b3A9T2JqZWN0LmVudHJpZXModXNlZCkuc29ydCgoYSxiKT0+YlsxXS1hWzFdKS5zbGljZSgwLDgpLm1hcCgoW2lk',
'LHZdKT0+W0JZW2lkXT8ubmFtZXx8aWQsdl0pOwogIGNvbnN0IHBhcnRzPVtbJ09LJywnIzFiYWE3YSddLFsnTG93JywnI2VkYTEwMCddLFsnWmVybycsJyNj',
'YzMzNDAnXSxbJ05FR0FUSVZFJywnIzhhNjNkMiddXTtsZXQgb2ZmPTA7CiAgY29uc3Qgc2Vncz1wYXJ0cy5tYXAoKFtrLGNvbF0pPT57Y29uc3QgbD1jW2td',
'LyhJVEVNUy5sZW5ndGh8fDEpKjEwMCxzPWw/YDxjaXJjbGUgY2xhc3M9InNlZyIgcj0iMTUuOTE1IiBjeD0iMjEiIGN5PSIyMSIgZmlsbD0ibm9uZSIgc3Ry',
'b2tlPSIke2NvbH0iIHN0cm9rZS13aWR0aD0iNiIgc3Ryb2tlLWRhc2hhcnJheT0iJHtNYXRoLm1heCguMixsLS42KX0gJHsxMDAtTWF0aC5tYXgoLjIsbC0u',
'Nil9IiBzdHJva2UtZGFzaG9mZnNldD0iJHsyNS1vZmZ9Ii8+YDonJztvZmYrPWw7cmV0dXJuIHN9KS5qb2luKCcnKTsKICBjb25zdCBjcml0PUlURU1TLmZp',
'bHRlcihpPT51c2VkW2kuaWRdJiZzdGF0dXMoaSxmaWx0ZXIpIT09J09LJykuc29ydCgoYSxiKT0+dXNlZFtiLmlkXS11c2VkW2EuaWRdKS5zbGljZSgwLDgp',
'OwogIGNvbnN0IHBlbmRpbmc9VFguZmlsdGVyKHQ9PighZmlsdGVyfHx0LndoPT09ZmlsdGVyfHwhdC53aCkmJmNoZWNrKHQpKTsKICBjb25zdCBrcGk9KGws',
'dixjb2wpPT5gPGRpdiBjbGFzcz0iY2FyZCBrcGkiPjxzcGFuPiR7bH08L3NwYW4+PGIgZGF0YS1uPSIke3Z9IiAke2NvbD9gc3R5bGU9ImNvbG9yOiR7Y29s',
'fSJgOicnfT4ke2ZtdCh2KX08L2I+PC9kaXY+YDsKICByZXR1cm4gcGZCYXIoZmFsc2UpK2A8ZGl2IGNsYXNzPSJncmlkIGc0IiBkYXRhLXc9ImtwaTIiIHN0',
'eWxlPSJtYXJnaW4tYm90dG9tOjEycHgiPiR7a3BpKCfYsdi12YrYryDYo9mI2YQg2KfZhNmB2KrYsdipJyxQQy5ULm9wZW4pfSR7a3BpKCfYpdis2YXYp9mE',
'2Yog2KfZhNmI2KfYsdivJyxQQy5ULmluLCd2YXIoLS1vayknKX0ke2twaSgn2KXYrNmF2KfZhNmKINin2YTYtdin2K/YsScsUEMuVC5vdXQsJ3ZhcigtLXcx',
'KScpfSR7a3BpKCfYsdi12YrYryDYotiu2LEg2KfZhNmB2KrYsdipJyxQQy5ULmNsb3NlKX08L2Rpdj48ZGl2IGNsYXNzPSJncmlkIGc1IiBkYXRhLXc9Imtw',
'aSI+JHtrcGkoJ9i52K/YryDYp9mE2KPYtdmG2KfZgScsSVRFTVMubGVuZ3RoKX0ke2twaSgn2YjYrdiv2KfYqiDZhdiq2KfYrdipICjYotiu2LEg2KfZhNmB',
'2KrYsdipKScsdW5pdHMpfSR7a3BpKCfYp9mE2YXYtdix2YjZgSAnK3llYXIsaXNzdWVkKX0ke2twaSgn2KrYp9mE2YEg2YXZiNis2YjYrycsZGFtLCd2YXIo',
'LS13MiknKX0ke2twaSgn2YXZhtiu2YHYtiDYo9mIINi12YHYsScsYy5Mb3crYy5aZXJvK2MuTkVHQVRJVkUsJ3ZhcigtLWJhZCknKX08L2Rpdj4KICA8ZGl2',
'IGNsYXNzPSJncmlkIGcyIj48ZGl2IGNsYXNzPSJjYXJkIiBkYXRhLXc9InRhbmtzIj48aDI+2LXYrdipINin2YTZhdiu2LLZiNmGOiDZhtiz2KjYqSDYp9mE',
'2KPYtdmG2KfZgSDZgdmI2YIg2KfZhNit2K8g2KfZhNij2K/ZhtmJPC9oMj48ZGl2IGNsYXNzPSJ0YW5rcyI+JHt0YW5rKCdBQkVTTycsMSl9JHt0YW5rKCdB',
'RVNPJywyKX08L2Rpdj48ZGl2IGNsYXNzPSJtdXQiPtin2LbYuti3INi52YTZiSDZhdiu2LLZhiDZhNiq2LXZgdmK2Kkg2KfZhNmE2YjYrdipLjwvZGl2Pjwv',
'ZGl2PgogIDxkaXYgY2xhc3M9ImNhcmQiIGRhdGEtdz0iZG9udXQiPjxoMj7Yrdin2YTYqSDYp9mE2KPYtdmG2KfZgSAke2ZpbHRlcj8n2YHZiiAnK2ZpbHRl',
'cjonJ308L2gyPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9ImFsaWduLWl0ZW1zOmNlbnRlciI+PHN2ZyB2aWV3Qm94PSIwIDAgNDIgNDIiIHN0eWxlPSJ3aWR0',
'aDoxNzBweDtmbGV4Om5vbmUiPiR7c2Vnc308L3N2Zz48dWwgY2xhc3M9Imxpc3QiIHN0eWxlPSJmbGV4OjEgMSAxNTBweCI+JHtwYXJ0cy5tYXAoKFtrLGNv',
'bF0pPT5gPGxpPjxzcGFuPjxpIHN0eWxlPSJkaXNwbGF5OmlubGluZS1ibG9jazt3aWR0aDoxMHB4O2hlaWdodDoxMHB4O2JvcmRlci1yYWRpdXM6M3B4O2Jh',
'Y2tncm91bmQ6JHtjb2x9O21hcmdpbi1pbmxpbmUtZW5kOjZweCI+PC9pPiR7U05BTUVba119PC9zcGFuPjxiPiR7Y1trXX08L2I+PC9saT5gKS5qb2luKCcn',
'KX08L3VsPjwvZGl2PjwvZGl2PjwvZGl2PgogIDxkaXYgY2xhc3M9ImNhcmQgZ3JpZCIgZGF0YS13PSJtb250aGx5Ij48ZGl2IGNsYXNzPSJyb3ciIHN0eWxl',
'PSJqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbiI+PGgyPtin2YTYrdix2YPYqSAke1NHPT09J2RheSc/J9in2YTZitmI2YXZitipJzpTRz09PSdtb250',
'aCc/J9in2YTYtNmH2LHZitipJzon2KfZhNiz2YbZiNmK2KknfSA8c3BhbiBjbGFzcz0ibXV0IiBkaXI9Imx0ciI+JHtlc2MoeWVhcil9PC9zcGFuPjwvaDI+',
'PC9kaXY+PGRpdiBjbGFzcz0ibW9udGhzICR7U1MuQi5sZW5ndGg+MTQ/J2RlbnNlJzonJ30iIHN0eWxlPSJncmlkLXRlbXBsYXRlLWNvbHVtbnM6cmVwZWF0',
'KCR7U1MuQi5sZW5ndGh8fDF9LG1pbm1heCgwLDFmcikpIj4ke1NTLkIubWFwKChiayxrKT0+YDxkaXY+PHA+JHtjc2VyLm1hcCgoW2EsY29sLG5dKT0+YDxp',
'IHRpdGxlPSIke2JrLmx9IMK3ICR7bn06ICR7Zm10KGFba10pfSIgc3R5bGU9ImhlaWdodDoke2Fba10vbXgqMTAwfSU7YmFja2dyb3VuZDoke2NvbH0iPjwv',
'aT5gKS5qb2luKCcnKX08L3A+JHtTUy5CLmxlbmd0aD4zMT8oayVNYXRoLmNlaWwoU1MuQi5sZW5ndGgvMTYpPycnOmVzYyhiay5sLnNsaWNlKC01KSkpOmVz',
'Yyhiay5sLnNsaWNlKC0yKSl9PC9kaXY+YCkuam9pbignJyl9PC9kaXY+PGRpdiBjbGFzcz0ibGVnZW5kIj4ke2NzZXIubWFwKHM9PmA8c3Bhbj48aSBzdHls',
'ZT0iYmFja2dyb3VuZDoke3NbMV19Ij48L2k+JHtzWzJdfTwvc3Bhbj5gKS5qb2luKCcnKX08L2Rpdj48L2Rpdj4KICA8ZGl2IGNsYXNzPSJncmlkIGcyIj48',
'ZGl2IGNsYXNzPSJjYXJkIiBkYXRhLXc9InRvcCI+PGgyPtij2YPYq9ixINin2YTYo9i12YbYp9mBINi12LHZgdmL2Kc8L2gyPiR7aGJhcnModG9wLCd2YXIo',
'LS13MSknKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIiBkYXRhLXc9ImNyaXQiPjxoMj7Yo9i12YbYp9mBINmF2LPYqtmH2YTZg9ipINmI2LHYtdmK2K/Z',
'h9inINmG2KfZgti1PC9oMj48dWwgY2xhc3M9Imxpc3QiPiR7Y3JpdC5tYXAoaT0+YDxsaT48c3BhbiBzdHlsZT0ibWluLXdpZHRoOjAiPiR7aXRlbUxpbmso',
'aS5pZCl9IDxiZGk+JHtlc2MoaS5uYW1lKX08L2JkaT48L3NwYW4+PHNwYW4gc3R5bGU9IndoaXRlLXNwYWNlOm5vd3JhcCI+JHtmbXQoYXYoaS5pZCxmaWx0',
'ZXIpKX0gJHtwaWxsKHN0YXR1cyhpLGZpbHRlcikpfTwvc3Bhbj48L2xpPmApLmpvaW4oJycpfHwnPGxpPtmE2Kcg2KrZiNis2K8g2KPYtdmG2KfZgSDZhtin',
'2YLYtdipINmF2YYg2KfZhNmF2LPYqtmH2YTZg9ipPC9saT4nfTwvdWw+PC9kaXY+PC9kaXY+CiAgJHtwZW5kaW5nLmxlbmd0aD9gPGRpdiBjbGFzcz0iY2Fy',
'ZCIgZGF0YS13PSJwZW5kaW5nIj48aDI+2K3YsdmD2KfYqiDYqtit2KrYp9isINmF2LHYp9is2LnYqSAoJHtwZW5kaW5nLmxlbmd0aH0pPC9oMj48dWwgY2xh',
'c3M9Imxpc3QiPiR7cGVuZGluZy5zbGljZSgwLDgpLm1hcCh0PT5gPGxpIGRhdGEtZml4PSIke2VzYyh0LmlkKX0iIHJvbGU9ImJ1dHRvbiIgdGFiaW5kZXg9',
'IjAiIHN0eWxlPSJjdXJzb3I6cG9pbnRlciI+PHNwYW4+JHt0bmFtZSh0LnR5cGUpfSDCtyA8YmRpPiR7ZXNjKEJZW3QuaXRlbV0/Lm5hbWV8fHQuaXRlbSl9',
'PC9iZGk+IMK3INil2LDZhiAke2VzYyh0LnJlZnx8J+KAlCcpfTwvc3Bhbj48c3BhbiBjbGFzcz0icGlsbCB3YXJuIj4ke2NoZWNrKHQpfSDil4Ig2KrYudiv',
'2YrZhDwvc3Bhbj48L2xpPmApLmpvaW4oJycpfTwvdWw+JHtwZW5kaW5nLmxlbmd0aD44P2A8cCBjbGFzcz0ibXV0Ij7ZiNmB2YrZhyAke3BlbmRpbmcubGVu',
'Z3RoLTh9INit2LHZg9ipINiq2KfZhtmK2KnYjCDYp9mB2KrYrdmKINin2YTYs9is2YQuPC9wPmA6Jyd9PC9kaXY+YDonJ31gOwp9OwpBRlRFUi5kYXNoPWFu',
'aW1hdGU9PnsKICBpZighYW5pbWF0ZXx8bWF0Y2hNZWRpYSgnKHByZWZlcnMtcmVkdWNlZC1tb3Rpb246cmVkdWNlKScpLm1hdGNoZXMpcmV0dXJuOwogICQk',
'KCdbZGF0YS1uXScpLmZvckVhY2goZWw9Pntjb25zdCBuPStlbC5kYXRhc2V0Lm4sdDA9cGVyZm9ybWFuY2Uubm93KCk7Y29uc3QgZj10PT57Y29uc3QgcD1N',
'YXRoLm1heCgwLE1hdGgubWluKDEsKHQtdDApLzExMDApKTtlbC50ZXh0Q29udGVudD1mbXQoTWF0aC5yb3VuZChuKigxLSgxLXApKiozKSkpO2lmKHA8MSly',
'ZXF1ZXN0QW5pbWF0aW9uRnJhbWUoZik7ZWxzZSBlbC50ZXh0Q29udGVudD1mbXQobil9O3JlcXVlc3RBbmltYXRpb25GcmFtZShmKX0pOwp9OwoKLyogLS0t',
'LS0tLS0tLSBpdGVtcyAtLS0tLS0tLS0tICovCmNvbnN0IG1hdGNoPShpLHEpPT4oaS5pZCsnICcraS5jb2RlKycgJytpLm5hbWUrJyAnK2kubG9jQSsnICcr',
'aS5sb2NCKS50b0xvd2VyQ2FzZSgpLmluY2x1ZGVzKHEudG9Mb3dlckNhc2UoKSk7CmZ1bmN0aW9uIHBhZ2VyKG4sc2l6ZSl7Y29uc3QgcGFnZXM9TWF0aC5t',
'YXgoMSxNYXRoLmNlaWwobi9zaXplKSk7dWkucGFnZT1NYXRoLm1pbih1aS5wYWdlLHBhZ2VzLTEpO3JldHVybiBgPGRpdiBjbGFzcz0icm93IiBzdHlsZT0i',
'bWFyZ2luLXRvcDoxMHB4O2FsaWduLWl0ZW1zOmNlbnRlciI+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXBhZ2U9Ii0xIiAke3VpLnBhZ2U/Jyc6J2Rpc2Fi',
'bGVkJ30+2KfZhNiz2KfYqNmCPC9idXR0b24+PHNwYW4gY2xhc3M9Im11dCI+2LXZgdit2KkgJHt1aS5wYWdlKzF9INmF2YYgJHtwYWdlc30gwrcgJHtufSDZ',
'htiq2YrYrNipPC9zcGFuPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1wYWdlPSIxIiAke3VpLnBhZ2U8cGFnZXMtMT8nJzonZGlzYWJsZWQnfT7Yp9mE2KrY',
'p9mE2Yo8L2J1dHRvbj48L2Rpdj5gfQpmdW5jdGlvbiBpdGVtc1RhYmxlKCl7CiAgY29uc3QgTD1JVEVNUy5maWx0ZXIoaT0+bWF0Y2goaSx1aS5xKSYmKCF1',
'aS5zdGF0dXN8fHN0YXR1cyhpKT09PXVpLnN0YXR1cykpLHBnPXBhZ2VyKEwubGVuZ3RoLDMwKTsKICByZXR1cm4gdGFibGUoWyfYp9mE2YPZiNivJywn2KfZ',
'hNmI2LXZgScsJ9in2YTZiNit2K/YqScsJ0FCRVNPJywnQUVTTycsJ9in2YTYpdis2YXYp9mE2YonLCfYp9mE2YXZiNmC2LkgQUJFU08gLyBBRVNPJywn2KfZ',
'hNit2KfZhNipJ10sTC5zbGljZSh1aS5wYWdlKjMwLHVpLnBhZ2UqMzArMzApLm1hcChpPT5gPHRyPjx0ZD4ke2l0ZW1MaW5rKGkuaWQpfTwvdGQ+PHRkIGNs',
'YXNzPSJ3cmFwIj48YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC90ZD48dGQ+JHtlc2MoaS51bml0KX08L3RkPjx0ZD4ke2ZtdChhdihpLmlkLCdBQkVTTycp',
'KX08L3RkPjx0ZD4ke2ZtdChhdihpLmlkLCdBRVNPJykpfTwvdGQ+PHRkPjxiPiR7Zm10KGF2KGkuaWQpKX08L2I+PC90ZD48dGQ+PGJkaT4ke2VzYyhpLmxv',
'Y0F8fCfigJQnKX08L2JkaT4gLyA8YmRpPiR7ZXNjKGkubG9jQnx8J+KAlCcpfTwvYmRpPjwvdGQ+PHRkPiR7cGlsbChzdGF0dXMoaSkpfTwvdGQ+PC90cj5g',
'KS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDYo9i12YbYp9mBINmF2LfYp9io2YLYqScpK3BnOwp9ClZJRVdTLml0ZW1zPSgpPT5gPGRpdiBjbGFzcz0iY2Fy',
'ZCI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij48bGFiZWw+2KjYrdirINio2KfZhNmD2YjYryDYo9mIINin2YTZiNi12YEg',
'2KPZiCDYp9mE2YXZiNmC2Lk8aW5wdXQgaWQ9InEiIHZhbHVlPSIke2VzYyh1aS5xKX0iPjwvbGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxNzBweCI+',
'2KfZhNit2KfZhNipPHNlbGVjdCBpZD0ic3RhdHVzIj48b3B0aW9uIHZhbHVlPSIiPtin2YTZg9mEPC9vcHRpb24+JHtPYmplY3QuZW50cmllcyhTTkFNRSku',
'bWFwKChbayx2XSk9PmA8b3B0aW9uIHZhbHVlPSIke2t9IiAke3VpLnN0YXR1cz09PWs/J3NlbGVjdGVkJzonJ30+JHt2fTwvb3B0aW9uPmApLmpvaW4oJycp',
'fTwvc2VsZWN0PjwvbGFiZWw+JHtHUz8nJzonPGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIgZGF0YS1hY3Q9Im5ld2l0ZW0iPisg2LXZhtmBINis2K/ZitivPC9i',
'dXR0b24+J308YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjc3ZTdG9jayI+2KrYtdiv2YrYsSDYp9mE2KPYsdi12K/YqTwvYnV0dG9uPjwvZGl2Pjxk',
'aXYgaWQ9Imxpc3QiPiR7aXRlbXNUYWJsZSgpfTwvZGl2PjwvZGl2PmA7CmZ1bmN0aW9uIHNob3dJdGVtKGlkKXsKICBjb25zdCBpPUJZW2lkXTtpZighaSly',
'ZXR1cm47Y29uc3QgaD1tb3ZlcygpLmZpbHRlcihtPT5tLml0ZW09PT1pZCkuc29ydCgoYSxiKT0+Yi5kYXRlLmxvY2FsZUNvbXBhcmUoYS5kYXRlKSkuc2xp',
'Y2UoMCwzMCk7CiAgJCgnI2RsZycpLmlubmVySFRNTD1gPGgyPjxiZGk+JHtlc2MoaS5uYW1lKX08L2JkaT48L2gyPjxwIGNsYXNzPSJtdXQiIGRpcj0ibHRy',
'Ij4ke2VzYyhpLmlkKX0gwrcgJHtlc2MoaS5jb2RlKX0gwrcgJHtlc2MoaS51bml0KX08L3A+JHt0YWJsZShbJ9in2YTZhdiu2LLZhicsJ9mF2KrYp9itJywn',
'2YHYrdi1Jywn2KXYtdmE2KfYrScsJ9iq2KfZhNmBJywn2KfZhNmF2YjZgti5J10sV0gubWFwKHc9Pntjb25zdCBzPVNUW2lkKyd8Jyt3XTtyZXR1cm4gYDx0',
'cj48dGQ+JHt3fTwvdGQ+PHRkPjxiPiR7Zm10KHMuYXYpfTwvYj48L3RkPjx0ZD4ke2ZtdChzLmluc3ApfTwvdGQ+PHRkPiR7Zm10KHMucmVwKX08L3RkPjx0',
'ZD4ke2ZtdChzLmRhbSl9PC90ZD48dGQ+PGJkaT4ke2VzYyh3PT09J0FCRVNPJz9pLmxvY0E6aS5sb2NCKX08L2JkaT48L3RkPjwvdHI+YH0pLmpvaW4oJycp',
'KX08ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW46MTBweCAwIj48YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idHhmb3IiIGRhdGEtaWQ9',
'IiR7ZXNjKGlkKX0iPtiq2LPYrNmK2YQg2K3YsdmD2Kk8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJlZGl0aXRlbSIgZGF0YS1pZD0i',
'JHtlc2MoaWQpfSI+2KrYudiv2YrZhCDYp9mE2LXZhtmBPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2LrZhNin2YI8',
'L2J1dHRvbj48L2Rpdj48aDI+2KLYrtixINin2YTYrdix2YPYp9iqPC9oMj4ke3RhYmxlKFsn2KfZhNiq2KfYsdmK2K4nLCfYp9mE2K3YsdmD2KknLCfYp9mE',
'2YXYrtiy2YYnLCfYp9mE2YPZhdmK2KknLCfYp9mE2YXZiNmC2LknLCfYp9mE2LPZitix2YrYp9mEJ10saC5tYXAobT0+YDx0cj48dGQ+JHtlc2MobS5kYXRl',
'KX08L3RkPjx0ZD4ke3RuYW1lKG0udHlwZSl9PC90ZD48dGQ+JHtlc2MobS53aCl9PC90ZD48dGQ+JHtmbXQobS5xdHkpfTwvdGQ+PHRkPiR7ZXNjKG0ubG9j',
'KX08L3RkPjx0ZD4ke2VzYyhtLnNlcmlhbCl9PC90ZD48L3RyPmApLmpvaW4oJycpLCfZhNinINiq2YjYrNivINit2LHZg9in2Kog2YTZh9iw2Kcg2KfZhNi1',
'2YbZgScpfWA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsKfQpjb25zdCBmaWVsZD0oayxsLHYsdHlwZT0ndGV4dCcsZXh0',
'cmE9JycpPT5gPGxhYmVsPiR7bH08aW5wdXQgbmFtZT0iJHtrfSIgdHlwZT0iJHt0eXBlfSIgdmFsdWU9IiR7ZXNjKHY/PycnKX0iICR7ZXh0cmF9PjwvbGFi',
'ZWw+YDsKZnVuY3Rpb24gaXRlbUZvcm0oaSl7CiAgY29uc3QgaWQ9aT8uaWR8fFN0cmluZyhNYXRoLm1heCgwLC4uLklURU1TLm1hcCh4PT5wYXJzZUludCh4',
'LmlkKXx8MCkpKzEpLnBhZFN0YXJ0KDUsJzAnKTsKICAkKCcjZGxnJykuaW5uZXJIVE1MPWA8Zm9ybSBpZD0iaXRlbUZvcm0iIGRhdGEtaWQ9IiR7ZXNjKGlk',
'KX0iIGRhdGEtbmV3PSIke2k/Jyc6MX0iPjxoMj4ke2k/J9iq2LnYr9mK2YQg2LXZhtmBJzon2LXZhtmBINis2K/ZitivJ30gPHNwYW4gY2xhc3M9InBpbGwi',
'IGRpcj0ibHRyIj4ke2VzYyhpZCl9PC9zcGFuPjwvaDI+PGRpdiBjbGFzcz0iZm9ybSI+JHtmaWVsZCgnY29kZScsJ9mD2YjYryDYp9mE2LXZhtmBJyxpPy5j',
'b2RlLCd0ZXh0JywncmVxdWlyZWQgZGlyPSJsdHIiJyl9JHtmaWVsZCgnbmFtZScsJ9in2YTZiNi12YEnLGk/Lm5hbWUsJ3RleHQnLCdyZXF1aXJlZCcpfSR7',
'ZmllbGQoJ3VuaXQnLCfYp9mE2YjYrdiv2KknLGk/LnVuaXQ/PydQQycpfSR7ZmllbGQoJ21pbicsJ9in2YTYrdivINin2YTYo9iv2YbZiSAo2YHYp9ix2Log',
'PSA1KScsaT8ubWluLCdudW1iZXInLCdtaW49IjAiIHN0ZXA9ImFueSInKX0ke2ZpZWxkKCdsb2NBJywn2KfZhNmF2YjZgti5INmB2YogQUJFU08nLGk/Lmxv',
'Y0EpfSR7ZmllbGQoJ2xvY0InLCfYp9mE2YXZiNmC2Lkg2YHZiiBBRVNPJyxpPy5sb2NCKX0ke2k/Jyc6ZmllbGQoJ29wZW5BJywn2LHYtdmK2K8gQUJFU08n',
'LDAsJ251bWJlcicsJ21pbj0iMCIgc3RlcD0iYW55IicpK2ZpZWxkKCdvcGVuQicsJ9ix2LXZitivIEFFU08nLDAsJ251bWJlcicsJ21pbj0iMCIgc3RlcD0i',
'YW55IicpfTwvZGl2PjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6MTJweCI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4PC9idXR0',
'b24+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjbG9zZSI+2KXZhNi62KfYoTwvYnV0dG9uPjwvZGl2PjwvZm9ybT5gOwog',
'IGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFsKCk7Cn0KCi8qIC0tLS0tLS0tLS0gbmV3IHRyYW5zYWN0aW9uIC0tLS0tLS0tLS0gKi8K',
'Y29uc3QgcGVyc29uPShrLGwsdGVhbSxzZWwpPT5gPGxhYmVsPiR7bH08c2VsZWN0IG5hbWU9IiR7a30iPjxvcHRpb24gdmFsdWU9IiI+2KfYrtiq2LE8L29w',
'dGlvbj4ke0JBU0UucGVvcGxlLmZpbHRlcihwPT5wWzNdPT09dGVhbSkubWFwKHA9PmA8b3B0aW9uICR7c2VsPT09cFsxXT8nc2VsZWN0ZWQnOicnfT4ke2Vz',
'YyhwWzFdKX08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPmA7CmNvbnN0IGl0ZW1MaXN0PSgpPT5gPGRhdGFsaXN0IGlkPSJhbGxJdGVt',
'cyI+JHtJVEVNUy5tYXAoaT0+YDxvcHRpb24gdmFsdWU9IiR7ZXNjKGkuaWQpfSI+JHtlc2MoaS5jb2RlKX0gfCAke2VzYyhpLm5hbWUpfTwvb3B0aW9uPmAp',
'LmpvaW4oJycpfTwvZGF0YWxpc3Q+YDsKZnVuY3Rpb24gZmluZEl0ZW0odCl7Y29uc3Qgcz1TdHJpbmcodCkudHJpbSgpO2lmKCFzKXJldHVybiBudWxsO2Nv',
'bnN0IHA9cy5zcGxpdCgnfCcpO2NvbnN0IGs9KC9eQkVOQkFOXHwvaS50ZXN0KHMpP3BbcC5sZW5ndGgtMV06cFswXSkudHJpbSgpLnRvTG93ZXJDYXNlKCk7',
'cmV0dXJuIEJZW2tdfHxCWVtrLnBhZFN0YXJ0KDUsJzAnKV18fElURU1TLmZpbmQoaT0+aS5jb2RlLnRvTG93ZXJDYXNlKCk9PT1rKXx8bnVsbH0KZnVuY3Rp',
'b24gaGludCgpe2NvbnN0IGY9JCgnI3R4Rm9ybScpO2lmKCFmKXJldHVybjtjb25zdCBpPWZpbmRJdGVtKGYuZWxlbWVudHMuc2t1LnZhbHVlKTt1aS50eEl0',
'ZW09Zi5lbGVtZW50cy5za3UudmFsdWU7JCgnI2hpbnQnKS5pbm5lckhUTUw9aT9gPGI+PGJkaT4ke2VzYyhpLm5hbWUpfTwvYmRpPjwvYj4gwrcg2KfZhNmF',
'2KrYp9itOiBBQkVTTyA8Yj4ke2ZtdChhdihpLmlkLCdBQkVTTycpKX08L2I+IMK3IEFFU08gPGI+JHtmbXQoYXYoaS5pZCwnQUVTTycpKX08L2I+ICR7ZXNj',
'KGkudW5pdCl9YDooZi5lbGVtZW50cy5za3UudmFsdWU/J9mE2Kcg2YrZiNis2K8g2LXZhtmBINio2YfYsNinINin2YTYsdmC2YUg2KPZiCDYp9mE2YPZiNiv',
'Jzon2KfZg9iq2Kgg2LHZgtmFINin2YTYtdmG2YEg2KPZiCDYp9mE2YPZiNivINij2Ygg2KzYstihINmF2YYg2KfZhNmI2LXZgSDZiNin2K7YqtixJyl9ClZJ',
'RVdTLm1vdmU9KCk9PnsKICBjb25zdCB0PXVpLnR4VHlwZSx4PXQ9PT0nVHJhbnNmZXInOwogIHJldHVybiBgPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBjbGFz',
'cz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMnB4Ij4ke1snSXNzdWUnLCdSZWNlaXB0JywnVHJhbnNmZXInLCdSZXR1cm4gdG8gU3RvY2snLCdEYW1h',
'Z2VkIFJldHVybiddLm1hcChrPT5gPGJ1dHRvbiBjbGFzcz0iYnRuICR7dD09PWs/J29uJzonJ30iIGRhdGEtdHQ9IiR7a30iPiR7dG5hbWUoayl9PC9idXR0',
'b24+YCkuam9pbignJyl9PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAyMTBweCI+2KPZhtmI2KfYuSDYo9iu2LHZiTxzZWxlY3QgaWQ9Im1vcmVUeXBlIj48b3B0',
'aW9uIHZhbHVlPSIiPtin2K7YqtixPC9vcHRpb24+JHtPYmplY3Qua2V5cyhUWVBFUykuZmlsdGVyKGs9PiFbJ0lzc3VlJywnUmVjZWlwdCcsJ1RyYW5zZmVy',
'JywnUmV0dXJuIHRvIFN0b2NrJywnRGFtYWdlZCBSZXR1cm4nLCdUcmFuc2ZlciBPdXQnLCdUcmFuc2ZlciBJbiddLmluY2x1ZGVzKGspKS5tYXAoaz0+YDxv',
'cHRpb24gdmFsdWU9IiR7a30iICR7dD09PWs/J3NlbGVjdGVkJzonJ30+JHt0bmFtZShrKX08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVs',
'PjwvZGl2PgogIDxmb3JtIGlkPSJ0eEZvcm0iPjxoMj4ke3RuYW1lKHQpfTwvaDI+PGRpdiBjbGFzcz0iZm9ybSI+PGxhYmVsPtin2YTYtdmG2YE8aW5wdXQg',
'bmFtZT0ic2t1IiBsaXN0PSJhbGxJdGVtcyIgdmFsdWU9IiR7ZXNjKHVpLnR4SXRlbSl9IiByZXF1aXJlZCBhdXRvY29tcGxldGU9Im9mZiI+PC9sYWJlbD48',
'bGFiZWw+JHt4PyfZhdmGINmF2K7YstmGJzon2KfZhNmF2K7YstmGJ30ke3doU2VsKCd3aCcsdWkudHhXaCl9PC9sYWJlbD4ke2ZpZWxkKCdxdHknLCfYp9mE',
'2YPZhdmK2KknLCcnLCdudW1iZXInLCdtaW49IjAuMDEiIHN0ZXA9ImFueSIgcmVxdWlyZWQnKX0ke2ZpZWxkKCdkYXRlJywn2KfZhNiq2KfYsdmK2K4nLHRv',
'ZGF5KCksJ2RhdGUnLCdyZXF1aXJlZCBtaW49IjIwMjYtMTItMDEiIG1heD0iJyt0b2RheSgpKyciJyl9JHtmaWVsZCgncmVmJywn2LHZgtmFINil2LDZhiDY',
'p9mE2LXYsdmBJywnJywndGV4dCcsdD09PSdJc3N1ZSd8fHg/J3JlcXVpcmVkJzonJyl9JHtwZXJzb24oJ3JlY3YnLCfYp9mE2YXYs9iq2YTZhScsJ0VsZWN0',
'cmljYWwgVGVhbScpfSR7cGVyc29uKCdoYW5kJywn2KfZhNmF2Y/Ys9mE2ZDZkdmFJywnV2FyZWhvdXNlIFRlYW0nLHVpLndobyl9PGxhYmVsPtit2KfZhNip',
'INin2YTYtdmG2YE8c2VsZWN0IG5hbWU9ImNvbmQiPjxvcHRpb24gdmFsdWU9IiI+2KfYrtiq2LE8L29wdGlvbj4ke0NPTkRTLm1hcChjPT5gPG9wdGlvbj4k',
'e2N9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD4ke2ZpZWxkKCdzZXJpYWwnLCfYp9mE2LHZgtmFINin2YTYqtiz2YTYs9mE2YonLCcn',
'KX0ke2ZpZWxkKCdsb2MnLCfYp9mE2YXZiNmC2LkgLyDYp9mE2YjYrNmH2KknLCcnKX0ke2ZpZWxkKCdub3RlcycsJ9mF2YTYp9it2LjYp9iqJywnJyl9PC9k',
'aXY+CiAgPHAgY2xhc3M9Im11dCIgc3R5bGU9Im1hcmdpbjoxMnB4IDAiPtio2LnYryDYqtiz2KzZitmEINin2YTYrdix2YPYqdiMINmK2LnYqtmF2K/Zh9in',
'INij2YXZitmGINin2YTZhdiu2LLZhiDYq9mFINmF2LPYqtmE2YUg2KfZhNmD2YfYsdio2KfYoSDZg9mE2Ywg2KjYrdiz2KfYqNmHINij2Ygg2KjYsdmC2YUg',
'UElOINin2YTYrtin2LUg2KjZhy4g2YTYpyDYqtmP2LPYrNmR2Y7ZhCDYp9mE2KrZiNmC2YrYudin2Kog2LnZhtivINil2YbYtNin2KEg2KfZhNit2LHZg9ip',
'LjwvcD48cCBpZD0iaGludCIgY2xhc3M9Im11dCI+PC9wPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtiq2LPYrNmK2YQg2KfZhNit2LHZg9ipPC9idXR0b24+',
'PC9mb3JtPiR7aXRlbUxpc3QoKX08L2Rpdj5gOwp9OwpBRlRFUi5tb3ZlPWhpbnQ7CgovKiAtLS0tLS0tLS0tIHNjYW4gJiBjb3VudCAtLS0tLS0tLS0tICov',
'ClZJRVdTLmNvdW50PSgpPT57CiAgY29uc3QgaT11aS5jdXImJkJZW3VpLmN1cl0scm93cz1PYmplY3QuZW50cmllcyh1aS5kb25lKS5tYXAoKFtrLGRdKT0+',
'YDx0cj48dGQ+JHtpdGVtTGluayhrLnNwbGl0KCd8JylbMF0pfTwvdGQ+PHRkPiR7ay5zcGxpdCgnfCcpWzFdfTwvdGQ+PHRkPiR7Zm10KGQuc3lzKX08L3Rk',
'Pjx0ZD4ke2ZtdChkLmFjdCl9PC90ZD48dGQ+PHNwYW4gY2xhc3M9InBpbGwgJHtkLmFjdC1kLnN5cz8nbG93Jzonb2snfSIgZGlyPSJsdHIiPiR7ZC5hY3Q+',
'ZC5zeXM/JysnOicnfSR7Zm10KGQuYWN0LWQuc3lzKX08L3NwYW4+PC90ZD48L3RyPmApLmpvaW4oJycpOwogIHJldHVybiBgPGRpdiBjbGFzcz0iZ3JpZCBn',
'MiI+PGRpdiBjbGFzcz0iY2FyZCI+PGxhYmVsPtin2YTZhdiu2LLZhiR7d2hTZWwoJ2N3aCcsdWkuY3doKX08L2xhYmVsPgogIDxkaXYgY2xhc3M9InNjYW5i',
'b3giIHN0eWxlPSJtYXJnaW46MTBweCAwIj48dmlkZW8gaWQ9InZpZGVvIiBwbGF5c2lubGluZSBtdXRlZCBoaWRkZW4+PC92aWRlbz48ZGl2IGlkPSJjYW1N',
'c2ciPti12YjZkdixINmF2YTYtdmCIFFSINin2YTYrtin2LUg2KjYp9mE2LXZhtmBPC9kaXY+PC9kaXY+CiAgPGRpdiBjbGFzcz0icm93Ij48bGFiZWwgY2xh',
'c3M9ImJ0biBwcmkiIHN0eWxlPSJmbGV4OjE7dGV4dC1hbGlnbjpjZW50ZXI7Zm9udC1zaXplOjE0cHg7Y29sb3I6dmFyKC0tYWNjZmcpIj7wn5O3INi12YjZ',
'kdixINmD2YjYryBRUjxpbnB1dCBpZD0ic2hvdCIgdHlwZT0iZmlsZSIgYWNjZXB0PSJpbWFnZS8qIiBjYXB0dXJlPSJlbnZpcm9ubWVudCIgaGlkZGVuPjwv',
'bGFiZWw+JHtvbmxpbmU/Jyc6JzxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNhbSI+2YPYp9mF2YrYsdinINmF2KjYp9i02LHYqTwvYnV0dG9uPid9',
'PC9kaXY+CiAgPGZvcm0gaWQ9ImNvZGVGb3JtIiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPjxsYWJlbD7Yo9mIINin2YPYqtioINin2YTY',
'sdmC2YUgLyDYp9mE2YPZiNiv2Iwg2KPZiCDYp9iz2KrYrtiv2YUg2YLYp9ix2KYg2KfZhNio2KfYsdmD2YjYrzxpbnB1dCBpZD0iY29kZSIgbGlzdD0iYWxs',
'SXRlbXMiIGF1dG9jb21wbGV0ZT0ib2ZmIj48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biI+2KjYrdirPC9idXR0b24+PC9mb3JtPiR7aXRlbUxpc3QoKX08',
'L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIj4ke2k/YDxoMj48YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC9oMj48cCBjbGFzcz0ibXV0IiBkaXI9Imx0ciI+',
'JHtlc2MoaS5pZCl9IMK3ICR7ZXNjKGkuY29kZSl9PC9wPjxwPtin2YTZhdmI2YLYuTogPGJkaT4ke2VzYygodWkuY3doPT09J0FCRVNPJz9pLmxvY0E6aS5s',
'b2NCKXx8J9i62YrYsSDZhdiz2KzZhCcpfTwvYmRpPjxicj7Ysdi12YrYryDYp9mE2YbYuNin2YUg2YHZiiAke3VpLmN3aH06IDxiIHN0eWxlPSJmb250LXNp',
'emU6MjZweCI+JHtmbXQoYXYoaS5pZCx1aS5jd2gpKX08L2I+ICR7ZXNjKGkudW5pdCl9PC9wPjxmb3JtIGlkPSJjb3VudEZvcm0iIGNsYXNzPSJmb3JtIiBk',
'YXRhLXN5cz0iJHthdihpLmlkLHVpLmN3aCl9Ij4ke2ZpZWxkKCdhY3R1YWwnLCfYp9mE2LnYr9ivINin2YTZgdi52YTZiicsJycsJ251bWJlcicsJ21pbj0i',
'MCIgc3RlcD0iYW55IiByZXF1aXJlZCBpbnB1dG1vZGU9ImRlY2ltYWwiJyl9JHtwZXJzb24oJ3dobycsJ9in2YTZgtin2KbZhSDYqNin2YTYrNix2K8nLCdX',
'YXJlaG91c2UgVGVhbScsdWkud2hvKX08YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7Yp9i52KrZhdin2K8g2KfZhNis2LHYrzwvYnV0dG9uPjwvZm9ybT48ZGl2',
'IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tdG9wOjEwcHgiPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InR4Zm9yIiBkYXRhLWlkPSIke2VzYyhp',
'LmlkKX0iPti12LHZgSDYo9mIINin2LPYqtmE2KfZhSDZh9iw2Kcg2KfZhNi12YbZgTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1pdGVtPSIk',
'e2VzYyhpLmlkKX0iPtiq2YHYp9i12YrZhNmHPC9idXR0b24+PC9kaXY+YDonPGgyPtin2YTYtdmG2YEg2KfZhNmF2YXYs9mI2K08L2gyPjxwIGNsYXNzPSJt',
'dXQiPtin2YXYs9itINmD2YjYryDYp9mE2LXZhtmBINmE2YrYuNmH2LEg2LHYtdmK2K/ZhyDZiNmF2YjZgti52YfYjCDYq9mFINiz2KzZkdmEINin2YTYudiv',
'2K8g2KfZhNmB2LnZhNmKLjwvcD4nfTwvZGl2PjwvZGl2PgogIDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29u',
'dGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+2KzZhNiz2Kkg2KfZhNis2LHYryAoJHtPYmplY3Qua2V5cyh1aS5kb25lKS5sZW5ndGh9KTwvaDI+PGJ1dHRvbiBj',
'bGFzcz0iYnRuIiBkYXRhLWFjdD0icmVzZXQiPtio2K/YoSDYrNmE2LPYqSDYrNiv2YrYr9ipPC9idXR0b24+PC9kaXY+JHt0YWJsZShbJ9in2YTYtdmG2YEn',
'LCfYp9mE2YXYrtiy2YYnLCfYp9mE2YbYuNin2YUnLCfYp9mE2YHYudmE2YonLCfYp9mE2YHYsdmCJ10scm93cywn2YTZhSDZitiq2YUg2KzYsdivINij2Yog',
'2LXZhtmBINio2LnYrycpfTwvZGl2PmA7Cn07CmZ1bmN0aW9uIGZvdW5kKHQpe2RpcnR5PWZhbHNlO2lmKC9eQkVOQkFOXHxUT09MXHwvaS50ZXN0KFN0cmlu',
'Zyh0KS50cmltKCkpfHwoL15ULVxkKyQvaS50ZXN0KFN0cmluZyh0KS50cmltKCkpJiZleHRyYS50Y2F0LnNvbWUodT0+dS5uby50b0xvd2VyQ2FzZSgpPT09',
'U3RyaW5nKHQpLnRyaW0oKS50b0xvd2VyQ2FzZSgpKSkpe3RjRm91bmQodCk7cmV0dXJufWNvbnN0IGk9ZmluZEl0ZW0odCk7aWYoIWkpe3RvYXN0KCfZhNin',
'INmK2YjYrNivINi12YbZgSDYqNin2YTZg9mI2K8gJytTdHJpbmcodCkuc2xpY2UoMCw0MCkpO3JldHVybn1zdG9wQ2FtKCk7dWkuY3VyPWkuaWQ7bmF2aWdh',
'dG9yLnZpYnJhdGU/Lig4MCk7cmVuZGVyKCk7JCgnI2FjdHVhbCxbbmFtZT1hY3R1YWxdJyk/LmZvY3VzKCl9CmZ1bmN0aW9uIHN0b3BDYW0oKXtzdHJlYW0/',
'LmdldFRyYWNrcygpLmZvckVhY2godD0+dC5zdG9wKCkpO3N0cmVhbT1udWxsfQpjb25zdCBjdj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMnKSxj',
'eD1jdi5nZXRDb250ZXh0KCcyZCcse3dpbGxSZWFkRnJlcXVlbnRseTp0cnVlfSk7CmZ1bmN0aW9uIGRlY29kZShzcmMsdyxoLG1heCl7Y29uc3Qgaz1NYXRo',
'Lm1pbigxLG1heC9NYXRoLm1heCh3LGgpKTtjdi53aWR0aD13Kmt8MDtjdi5oZWlnaHQ9aCprfDA7Y3guZHJhd0ltYWdlKHNyYywwLDAsY3Yud2lkdGgsY3Yu',
'aGVpZ2h0KTtjb25zdCBkPWN4LmdldEltYWdlRGF0YSgwLDAsY3Yud2lkdGgsY3YuaGVpZ2h0KTtyZXR1cm4gd2luZG93LmpzUVI/anNRUihkLmRhdGEsZC53',
'aWR0aCxkLmhlaWdodCk/LmRhdGE6bnVsbH0KYXN5bmMgZnVuY3Rpb24gc3RhcnRDYW0oKXsKICB0cnl7c3RyZWFtPWF3YWl0IG5hdmlnYXRvci5tZWRpYURl',
'dmljZXMuZ2V0VXNlck1lZGlhKHt2aWRlbzp7ZmFjaW5nTW9kZTonZW52aXJvbm1lbnQnfX0pO2NvbnN0IHY9JCgnI3ZpZGVvJyk7di5zcmNPYmplY3Q9c3Ry',
'ZWFtO3YuaGlkZGVuPWZhbHNlOyQoJyNjYW1Nc2cnKS5oaWRkZW49dHJ1ZTthd2FpdCB2LnBsYXkoKTsKICAgIGNvbnN0IHRpY2s9KCk9PntpZighc3RyZWFt',
'fHwhdi5pc0Nvbm5lY3RlZClyZXR1cm4gc3RvcENhbSgpO2lmKHYudmlkZW9XaWR0aCl7Y29uc3QgdD1kZWNvZGUodix2LnZpZGVvV2lkdGgsdi52aWRlb0hl',
'aWdodCw4MDApO2lmKHQpcmV0dXJuIGZvdW5kKHQpfXJlcXVlc3RBbmltYXRpb25GcmFtZSh0aWNrKX07dGljaygpOwogIH1jYXRjaChlKXtjb25zdCBtPSQo',
'JyNjYW1Nc2cnKTtpZihtKW0udGV4dENvbnRlbnQ9J9in2YTZg9in2YXZitix2Kcg2KfZhNmF2KjYp9i02LHYqSDYutmK2LEg2YXYqtin2K3YqSDZh9mG2Kcu',
'INin2LPYqtiu2K/ZhSDYstixIMKr2LXZiNmR2LEg2YPZiNivIFFSwrsuJ30KfQpmdW5jdGlvbiBzaG90KGZpbGUpe2NvbnN0IGltZz1uZXcgSW1hZ2UoKSx1',
'cmw9VVJMLmNyZWF0ZU9iamVjdFVSTChmaWxlKTtpbWcub25sb2FkPSgpPT57Y29uc3QgdD1kZWNvZGUoaW1nLGltZy53aWR0aCxpbWcuaGVpZ2h0LDE0MDAp',
'fHxkZWNvZGUoaW1nLGltZy53aWR0aCxpbWcuaGVpZ2h0LDcwMCk7VVJMLnJldm9rZU9iamVjdFVSTCh1cmwpO3Q/Zm91bmQodCk6dG9hc3QoJ9mE2YUg2KPY',
'qti52LHZgSDYudmE2Ykg2KfZhNmD2YjYry4g2YLYsdmR2Kgg2KfZhNmD2KfZhdmK2LHYpyDZiNi12YjZkdixINmB2Yog2KXYttin2KHYqSDYo9mI2LbYrScp',
'fTtpbWcub25lcnJvcj0oKT0+dG9hc3QoJ9iq2LnYsNixINmB2KrYrSDYp9mE2LXZiNix2KknKTtpbWcuc3JjPXVybH0KCi8qIC0tLS0tLS0tLS0gc3RvY2sg',
'c3RhdHVzLCBsb2csIHJlcG9ydCwgdG9vbHMgLS0tLS0tLS0tLSAqLwpmdW5jdGlvbiBzdG9ja1RhYmxlKCl7CiAgY29uc3QgTD1bXTtmb3IoY29uc3QgaSBv',
'ZiBJVEVNUylpZihtYXRjaChpLHVpLnEpKWZvcihjb25zdCB3IG9mIFdIKXtpZihmaWx0ZXImJnchPT1maWx0ZXIpY29udGludWU7Y29uc3Qgcz1TVFtpLmlk',
'Kyd8Jyt3XTtpZih1aS5zdGF0dXM/c3RhdHVzKGksdyk9PT11aS5zdGF0dXM6dHJ1ZSlMLnB1c2goW2ksdyxzXSl9CiAgY29uc3QgcGc9cGFnZXIoTC5sZW5n',
'dGgsNDApOwogIHJldHVybiB0YWJsZShbJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2K7YstmGJywn2YXYqtin2K0nLCfYqtit2Kog2KfZhNmB',
'2K3YtScsJ9iq2K3YqiDYp9mE2KXYtdmE2KfYrScsJ9iq2KfZhNmBJywn2KXYrNmF2KfZhNmKINmB2LnZhNmKJywn2KfZhNit2KfZhNipJ10sTC5zbGljZSh1',
'aS5wYWdlKjQwLHVpLnBhZ2UqNDArNDApLm1hcCgoW2ksdyxzXSk9PmA8dHI+PHRkPiR7aXRlbUxpbmsoaS5pZCl9PC90ZD48dGQgY2xhc3M9IndyYXAiPjxi',
'ZGk+JHtlc2MoaS5uYW1lKX08L2JkaT48L3RkPjx0ZD4ke3d9PC90ZD48dGQ+PGI+JHtmbXQocy5hdil9PC9iPjwvdGQ+PHRkPiR7Zm10KHMuaW5zcCl9PC90',
'ZD48dGQ+JHtmbXQocy5yZXApfTwvdGQ+PHRkPiR7Zm10KHMuZGFtKX08L3RkPjx0ZD4ke2ZtdChzLmF2K3MuaW5zcCtzLnJlcCtzLmRhbSl9PC90ZD48dGQ+',
'JHtwaWxsKHN0YXR1cyhpLHcpKX08L3RkPjwvdHI+YCkuam9pbignJykpK3BnOwp9ClZJRVdTLnN0b2NrPSgpPT5gPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBj',
'bGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij48bGFiZWw+2KjYrdirPGlucHV0IGlkPSJxIiB2YWx1ZT0iJHtlc2ModWkucSl9Ij48L2xh',
'YmVsPjxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTUwcHgiPtin2YTZhdiu2LLZhiR7d2hTZWwoJ2ZpbHRlcicsZmlsdGVyLHRydWUpfTwvbGFiZWw+PGxhYmVs',
'IHN0eWxlPSJmbGV4OjAgMSAxNTBweCI+2KfZhNit2KfZhNipPHNlbGVjdCBpZD0ic3RhdHVzIj48b3B0aW9uIHZhbHVlPSIiPtin2YTZg9mEPC9vcHRpb24+',
'JHtPYmplY3QuZW50cmllcyhTTkFNRSkubWFwKChbayx2XSk9PmA8b3B0aW9uIHZhbHVlPSIke2t9IiAke3VpLnN0YXR1cz09PWs/J3NlbGVjdGVkJzonJ30+',
'JHt2fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PC9kaXY+PGRpdiBpZD0ibGlzdCI+JHtzdG9ja1RhYmxlKCl9PC9kaXY+PC9kaXY+',
'YDsKZnVuY3Rpb24gbG9nVGFibGUoKXsKICBjb25zdCBxPXVpLmhpc3RRLnRvTG93ZXJDYXNlKCksTD1bLi4uVFgsLi4uaGlzdC5zbGljZSgpLnJldmVyc2Uo',
'KSwuLi5QQVNULnNsaWNlKCkucmV2ZXJzZSgpXS5maWx0ZXIobT0+IXF8fFttLmRhdGUsdG5hbWUobS50eXBlKSxtLnR5cGUsbS53aCxtLml0ZW0sQllbbS5p',
'dGVtXT8uY29kZSxCWVttLml0ZW1dPy5uYW1lLG0ucmVmLG0ucmVjdixtLmxvYyxtLnNlcmlhbF0uam9pbignICcpLnRvTG93ZXJDYXNlKCkuaW5jbHVkZXMo',
'cSkpLHBnPXBhZ2VyKEwubGVuZ3RoLDQwKTsKICByZXR1cm4gdGFibGUoWyfYp9mE2KrYp9ix2YrYricsJ9in2YTYrdix2YPYqScsJ9in2YTZhdiu2LLZhics',
'J9in2YTYtdmG2YEnLCfYp9mE2YjYtdmBJywn2KfZhNmD2YXZitipJywn2LHZgtmFINin2YTYpdiw2YYnLCfYp9mE2YXYs9iq2YTZhScsJ9in2YTZhdmI2YLY',
'uScsJ9in2YTYs9mK2LHZitin2YQnLCfYs9is2ZHZhNmH2KcnLCfYp9mE2KrYrdmC2YInXSxMLnNsaWNlKHVpLnBhZ2UqNDAsdWkucGFnZSo0MCs0MCkubWFw',
'KG09Pntjb25zdCBjPW0uaGlzdD8nJzpjaGVjayhtKSxzaWduZWQ9U3RyaW5nKG0ud3NpZykuc3RhcnRzV2l0aCgnWWVzJykmJlN0cmluZyhtLmVzaWcpLnN0',
'YXJ0c1dpdGgoJ1llcycpLGNhblNpZ249WydhZG1pbicsJ2tlZXBlcicsJ2VsZWN0cmljYWwnXS5pbmNsdWRlcyhCQlUudXNlcigpPy5yb2xlKSxjYW5FZGl0',
'PUJCVS5jYW4oJ3dyaXRlJykmJighbmVlZFNpZ24obSl8fCFzaWduZWQpO3JldHVybiBgPHRyPjx0ZD4ke2VzYyhtLmRhdGUpfTwvdGQ+PHRkPiR7dG5hbWUo',
'bS50eXBlKX08L3RkPjx0ZD4ke2VzYyhtLndofHwn4oCUJyl9PC90ZD48dGQ+JHtpdGVtTGluayhtLml0ZW0pfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRp',
'PiR7ZXNjKEJZW20uaXRlbV0/Lm5hbWUpfTwvYmRpPjwvdGQ+PHRkPiR7Zm10KG0ucXR5KX08L3RkPjx0ZD4ke2VzYyhtLnJlZil9PC90ZD48dGQ+JHtlc2Mo',
'bS5yZWN2fHwnJyl9PC90ZD48dGQ+JHtlc2MobS5sb2MpfTwvdGQ+PHRkPiR7ZXNjKG0uc2VyaWFsKX08L3RkPjx0ZD4ke20uYnk/YDxiZGk+JHtlc2MobS5i',
'eSl9PC9iZGk+JHttLnRzP2A8ZGl2IGNsYXNzPSJtdXQiIHN0eWxlPSJmb250LXNpemU6MTFweCI+JHtlc2MobS50cyl9PC9kaXY+YDonJ31gOic8c3BhbiBj',
'bGFzcz0ibXV0Ij7igJQ8L3NwYW4+J308L3RkPjx0ZD4ke20uaGlzdD8nPHNwYW4gY2xhc3M9Im11dCI+2LPYrNmEIDIwMjY8L3NwYW4+JzpgJHtjP2A8YnV0',
'dG9uIGNsYXNzPSJwaWxsIHdhcm4iIHN0eWxlPSJib3JkZXI6MDtjdXJzb3I6cG9pbnRlciIgZGF0YS1maXg9IiR7ZXNjKG0uaWQpfSI+JHtjfTwvYnV0dG9u',
'PmA6JzxzcGFuIGNsYXNzPSJwaWxsIG9rIj7Ys9mE2YrZhTwvc3Bhbj4nfSR7bS5zaGVldD8oR1M/KGNhbkVkaXQ/YCA8YnV0dG9uIGNsYXNzPSJidG4iIGRh',
'dGEtZml4PSIke2VzYyhtLmlkKX0iPtiq2LnYr9mK2YQ8L2J1dHRvbj5gOicnKTonIDxzcGFuIGNsYXNzPSJtdXQiPtmF2YYg2KfZhNi02YrYqjwvc3Bhbj4n',
'KTpgJHtjYW5FZGl0P2A8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtZml4PSIke2VzYyhtLmlkKX0iPtiq2LnYr9mK2YQ8L2J1dHRvbj5gOicnfSAke3NpZ25l',
'ZHx8IW5lZWRTaWduKG0pfHwhY2FuU2lnbj8nJzpgIDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1zaWduPSIke2VzYyhtLmlkKX0iPiR7QkJVLnVzZXIoKT8u',
'cm9sZT09PSdlbGVjdHJpY2FsJz8n2KfYudiq2YXYp9ivINin2YTZg9mH2LHYqNin2KEnOifYp9iz2KrZg9mF2KfZhCDYp9mE2KrZiNmC2YrYuSd9PC9idXR0',
'b24+YH0gJHtCQlUudXNlcigpPy5yb2xlPT09J2FkbWluJz9gPGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0YS12b2lkPSIke2VzYyhtLmlkKX0iPtil2YTY',
'utin2KE8L2J1dHRvbj5gOicnfWB9YH08L3RkPjwvdHI+YH0pLmpvaW4oJycpKStwZzsKfQpWSUVXUy5sb2c9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2',
'IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEwcHgiPjxsYWJlbD7YqNit2Ksg2KjYp9mE2LXZhtmBINij2Ygg2LHZgtmFINin2YTYpdiw2YYg',
'2KPZiCDYp9mE2YXYs9iq2YTZhSDYo9mIINin2YTZhdmI2YLYuSDYo9mIINin2YTYs9mK2LHZitin2YQ8aW5wdXQgaWQ9Imhpc3RRIiB2YWx1ZT0iJHtlc2Mo',
'dWkuaGlzdFEpfSI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjc3ZMb2ciPtiq2LXYr9mK2LEg2KfZhNiz2KzZhDwvYnV0dG9uPjwv',
'ZGl2PjxkaXYgaWQ9Imxpc3QiPiR7bG9nVGFibGUoKX08L2Rpdj48L2Rpdj5gOwpmdW5jdGlvbiByZXBvcnQoKXsKICBjb25zdCB5PXVpLm1vbnRoLnNsaWNl',
'KDAsNCksbW89K3VpLm1vbnRoLnNsaWNlKDUpLGFnZz17fTsKICBmb3IoY29uc3QgbSBvZiBtb3ZlcygpKXtpZih1aS5yZXBXaCYmbS53aCE9PXVpLnJlcFdo',
'KWNvbnRpbnVlO2lmKG0udHlwZSE9PSdJc3N1ZScmJm0udHlwZSE9PSdSZXR1cm4gdG8gU3RvY2snKWNvbnRpbnVlO2lmKCFtLmRhdGUuc3RhcnRzV2l0aCh5',
'KXx8bS5kYXRlLnNsaWNlKDAsNyk+dWkubW9udGgpY29udGludWU7Y29uc3QgYT1hZ2dbbS5pdGVtXXx8KGFnZ1ttLml0ZW1dPXtpc3M6MCxyZXQ6MCx5dGQ6',
'MH0pLHE9bnVtKG0ucXR5KTthLnl0ZCs9bS50eXBlPT09J0lzc3VlJz9xOi1xO2lmKG0uZGF0ZS5zdGFydHNXaXRoKHVpLm1vbnRoKSltLnR5cGU9PT0nSXNz',
'dWUnP2EuaXNzKz1xOmEucmV0Kz1xfQogIHJldHVybiBPYmplY3QuZW50cmllcyhhZ2cpLmZpbHRlcigoW2lkXSk9PkJZW2lkXSkubWFwKChbaWQsYV0pPT57',
'Y29uc3QgaT1CWVtpZF0sYXZnPWEueXRkL21vLHN0PWF2KGlkLHVpLnJlcFdoKSxjb3Zlcj1hdmc+MD9zdC9hdmc6bnVsbDtyZXR1cm57aSwuLi5hLG5ldDph',
'Lmlzcy1hLnJldCxhdmcsc3QsY292ZXIsZmxhZzphdmc8PTA/Jyc6c3Q8PTA/J9in2LfZhNioINmB2YjYsdmL2KcnOmNvdmVyPExFQUQ/J9in2LfZhNioINmC',
'2LHZitio2YvYpyc6Jyd9fSkuc29ydCgoYSxiKT0+Yi5uZXQtYS5uZXR8fGIueXRkLWEueXRkKTsKfQpWSUVXUy5yZXA9KCk9PnsKICBjb25zdCBSPXJlcG9y',
'dCgpLHN1bT1rPT5SLnJlZHVjZSgocyxyKT0+cytyW2tdLDApLHJlPVIuZmlsdGVyKHI9PnIuZmxhZykubGVuZ3RoLHBnPXBhZ2VyKFIubGVuZ3RoLDMwKTsK',
'ICByZXR1cm4gYDxkaXYgY2xhc3M9ImNhcmQgZ3JpZCI+PGRpdiBjbGFzcz0icm93Ij48bGFiZWw+2KfZhNi02YfYsTxpbnB1dCB0eXBlPSJtb250aCIgaWQ9',
'Im1vbnRoIiB2YWx1ZT0iJHtlc2ModWkubW9udGgpfSI+PC9sYWJlbD48bGFiZWw+2KfZhNmF2K7YstmGJHt3aFNlbCgncmVwV2gnLHVpLnJlcFdoLHRydWUp',
'fTwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY3N2UmVwIj7Yqti12K/ZitixINin2YTYqtmC2LHZitixPC9idXR0b24+PC9kaXY+PC9k',
'aXY+CiAgPGRpdiBjbGFzcz0iZ3JpZCBnNCI+JHtbWyfYpdis2YXYp9mE2Yog2KfZhNi12LHZgScsc3VtKCdpc3MnKV0sWyfZhdix2KrYrNi52KfYqiDYtdin',
'2YTYrdipJyxzdW0oJ3JldCcpXSxbJ9i12KfZgdmKINmF2YbYsCDYqNiv2KfZitipINin2YTYs9mG2KknLHN1bSgneXRkJyldLFsn2KPYtdmG2KfZgSDYqtit',
'2KrYp9isINi32YTYqCcscmVdXS5tYXAoKFtsLHZdKT0+YDxkaXYgY2xhc3M9ImNhcmQga3BpIj48c3Bhbj4ke2x9PC9zcGFuPjxiPiR7Zm10KHYpfTwvYj48',
'L2Rpdj5gKS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIj4ke3RhYmxlKFsn2KfZhNmD2YjYrycsJ9in2YTZiNi12YEnLCfYtdix2YEg2KfZ',
'hNi02YfYsScsJ9mF2LHYqtis2LknLCfYtdin2YHZiicsJ9mF2YbYsCDYqNiv2KfZitipINin2YTYs9mG2KknLCfYp9mE2YXYqtmI2LPYtyDYp9mE2LTZh9ix',
'2YonLCfYp9mE2LHYtdmK2K8nLCfYtNmH2YjYsSDYp9mE2KrYuti32YrYqScsJ9iq2YbYqNmK2Ycg2KfZhNi32YTYqCddLFIuc2xpY2UodWkucGFnZSozMCx1',
'aS5wYWdlKjMwKzMwKS5tYXAocj0+YDx0cj48dGQ+JHtpdGVtTGluayhyLmkuaWQpfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKHIuaS5uYW1l',
'KX08L2JkaT48L3RkPjx0ZD4ke2ZtdChyLmlzcyl9PC90ZD48dGQ+JHtmbXQoci5yZXQpfTwvdGQ+PHRkPjxiPiR7Zm10KHIubmV0KX08L2I+PC90ZD48dGQ+',
'JHtmbXQoci55dGQpfTwvdGQ+PHRkPiR7Zm10KHIuYXZnKX08L3RkPjx0ZD4ke2ZtdChyLnN0KX08L3RkPjx0ZD4ke3IuY292ZXI9PW51bGw/J+KAlCc6Zm10',
'KE1hdGgucm91bmQoci5jb3ZlcioxMCkvMTApfTwvdGQ+PHRkPiR7ci5mbGFnP2A8c3BhbiBjbGFzcz0icGlsbCBsb3ciPiR7ci5mbGFnfTwvc3Bhbj5gOicn',
'fTwvdGQ+PC90cj5gKS5qb2luKCcnKSwn2YTYpyDZitmI2KzYryDYtdix2YEg2KPZiCDYp9ix2KrYrNin2Lkg2YHZiiDZh9iw2Ycg2KfZhNmB2KrYsdipJyl9',
'JHtwZ308cCBjbGFzcz0ibXV0Ij7Ytdin2YHZiiDYp9mE2KfYs9iq2YfZhNin2YMgPSDYp9mE2LXYsdmBIOKIkiDYp9mE2YXYsdiq2KzYuSDYp9mE2LXYp9mE',
'2K0uIMKr2KfYt9mE2Kgg2YLYsdmK2KjZi9inwrsg2LnZhtiv2YXYpyDYqti62LfZiiDYp9mE2YPZhdmK2Kkg2KPZgtmEINmF2YYgJHtMRUFEfSDYtNmH2LEg',
'KNmF2K/YqSDYp9mE2KrZiNix2YrYryDYp9mE2YXZgdiq2LHYttipINmB2Yog2KfZhNi02YrYqikuPC9wPjwvZGl2PmA7Cn07ClZJRVdTLnRvb2xzPSgpPT5g',
'PGRpdiBjbGFzcz0iY2FyZCBncmlkIj48aDI+2KrYs9mE2YrZhSDYudmH2K/YqTwvaDI+PGZvcm0gaWQ9InRvb2xGb3JtIiBjbGFzcz0iZm9ybSI+JHtmaWVs',
'ZCgnY29kZScsJ9mD2YjYryDYp9mE2KPYr9in2KknLHVpLnRwcmU/LmNvZGV8fCcnLCd0ZXh0JywnbGlzdD0idGNvZGVzIicpfSR7dGNEYXRhbGlzdCgpfSR7',
'ZmllbGQoJ25hbWUnLCfYp9mE2KPYr9in2KkgLyDYp9mE2KzZh9in2LInLHVpLnRwcmU/Lm5hbWV8fCcnLCd0ZXh0JywncmVxdWlyZWQnKX0ke2ZpZWxkKCdz',
'ZXJpYWwnLCfYp9mE2LHZgtmFINin2YTYqtiz2YTYs9mE2YonLCcnKX0ke3BlcnNvbignd2hvJywn2KfZhNmF2LPYqtmE2YUnLCdFbGVjdHJpY2FsIFRlYW0n',
'KX08bGFiZWw+2KfZhNmF2K7YstmGJHt3aFNlbCgnd2gnLCdBQkVTTycpfTwvbGFiZWw+JHtmaWVsZCgnZGF0ZScsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScs',
'dG9kYXkoKSwnZGF0ZScsJ3JlcXVpcmVkJyl9JHtmaWVsZCgnZHVlJywn2YXZiNi52K8g2KfZhNil2LHYrNin2Lkg2KfZhNmF2KrZiNmC2LknLCcnLCdkYXRl',
'Jyl9JHtmaWVsZCgncmVmJywn2LHZgtmFINin2YTYpdiw2YYnLCcnKX08YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7Yqtiz2KzZitmEINin2YTYudmH2K/YqTwv',
'YnV0dG9uPjwvZm9ybT48L2Rpdj4KPGRpdiBjbGFzcz0iY2FyZCI+JHt0YWJsZShbJ9in2YTYo9iv2KfYqScsJ9in2YTYs9mK2LHZitin2YQnLCfYp9mE2YXY',
's9iq2YTZhScsJ9in2YTZhdiu2LLZhicsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScsJ9in2YTZhdiv2Kkg2KjYp9mE2KPZitin2YUnLCfYp9mE2K3Yp9mE2Kkn',
'LCcnXSxbLi4uZXh0cmEudG9vbHNdLnNvcnQoKGEsYik9PmIuZGF0ZS5sb2NhbGVDb21wYXJlKGEuZGF0ZSkpLm1hcCh0PT57Y29uc3QgZGF5cz1NYXRoLnJv',
'dW5kKChuZXcgRGF0ZSh0LmJhY2t8fHRvZGF5KCkpLW5ldyBEYXRlKHQuZGF0ZSkpLzg2NGU1KSxsYXRlPSF0LmJhY2smJnQuZHVlJiZ0LmR1ZTx0b2RheSgp',
'O3JldHVybiBgPHRyPjx0ZD48YmRpPiR7ZXNjKHQubmFtZSl9PC9iZGk+IDxzcGFuIGNsYXNzPSJtdXQiPiR7ZXNjKHQuY29kZSl9PC9zcGFuPjwvdGQ+PHRk',
'PiR7ZXNjKHQuc2VyaWFsKX08L3RkPjx0ZD4ke2VzYyh0Lndobyl9PC90ZD48dGQ+JHtlc2ModC53aCl9PC90ZD48dGQ+JHtlc2ModC5kYXRlKX08L3RkPjx0',
'ZD4ke2RheXN9PC90ZD48dGQ+PHNwYW4gY2xhc3M9InBpbGwgJHt0LmJhY2s/J29rJzpsYXRlPydsb3cnOid3YXJuJ30iPiR7dC5iYWNrPyfYsdis2LnYqiAn',
'K2VzYyh0LmJhY2spOmxhdGU/J9mF2KrYo9iu2LHYqSc6J9mB2Yog2KfZhNi52YfYr9ipJ308L3NwYW4+PC90ZD48dGQ+JHt0LmJhY2s/Jyc6YDxidXR0b24g',
'Y2xhc3M9ImJ0biIgZGF0YS1iYWNrPSIke2VzYyh0LmlkKX0iPtin2LPYqtmE2KfZhTwvYnV0dG9uPmB9PC90ZD48L3RyPmB9KS5qb2luKCcnKSwn2YTYpyDY',
'qtmI2KzYryDYudmH2K8g2YXYs9is2YTYqSDYqNi52K8nKX08L2Rpdj5gOwoKLyogLS0tLS0tLS0tLSB0b29scyBjYXRhbG9nICjYrNix2K8g2KfZhNi52K/Y',
'qSkgLS0tLS0tLS0tLSAqLwpjb25zdCB0Y05vPSgpPT4nVC0nK1N0cmluZyhNYXRoLm1heCgwLC4uLmV4dHJhLnRjYXQubWFwKHU9PnBhcnNlSW50KFN0cmlu',
'Zyh1Lm5vKS5yZXBsYWNlKC9cRC9nLCcnKSl8fDApKSsxKS5wYWRTdGFydCg0LCcwJyk7CmNvbnN0IHRjUGF5PXU9PidCRU5CQU58VE9PTHwnK3Uubm87CmNv',
'bnN0IHRjT3V0PXU9PmV4dHJhLnRvb2xzLmZpbmQodD0+dC5jb2RlPT09dS5ubyYmIXQuYmFjayk7CmNvbnN0IHRjVW5pdHM9KCk9PmV4dHJhLnRjYXQuc2xp',
'Y2UoKS5zb3J0KChhLGIpPT5TdHJpbmcoYS5pdGVtKS5sb2NhbGVDb21wYXJlKFN0cmluZyhiLml0ZW0pLCdhcicpfHxTdHJpbmcoYS5ubykubG9jYWxlQ29t',
'cGFyZShTdHJpbmcoYi5ubykpKTsKY29uc3QgdGNNYXRjaD0odSxxKT0+IXF8fFt1Lm5vLHUuaXRlbSx1Lm1vZGVsLHUubG9jLHUuY29udGVudHMsdS5ub3Rl',
'cyx1LmNvbmRdLmpvaW4oJyAnKS50b0xvd2VyQ2FzZSgpLmluY2x1ZGVzKFN0cmluZyhxKS50b0xvd2VyQ2FzZSgpKTsKY29uc3QgdGNQaWVjZXM9dT0+KG51',
'bSh1LnBpZWNlcyl8fDEpKihudW0odS5xdHkpfHwxKTsKZnVuY3Rpb24gdGNUYWJsZSgpewogIGNvbnN0IGFsbD10Y1VuaXRzKCksTD1hbGwuZmlsdGVyKHU9',
'PnRjTWF0Y2godSx1aS50cSkpLHBnPXBhZ2VyKEwubGVuZ3RoLDMwKTsKICBjb25zdCBUPXtpdGVtczpuZXcgU2V0KEwubWFwKHU9PnUuaXRlbSkpLnNpemUs',
'dW5pdHM6TC5sZW5ndGgscGllY2VzOkwucmVkdWNlKChzLHUpPT5zK3RjUGllY2VzKHUpLDApLG91dDpMLmZpbHRlcih0Y091dCkubGVuZ3RofTsKICBsZXQg',
'bGFzdD1udWxsOwogIGNvbnN0IGJvZHk9TC5zbGljZSh1aS5wYWdlKjMwLHVpLnBhZ2UqMzArMzApLm1hcCh1PT57CiAgICBsZXQgaD0nJztpZih1Lml0ZW0h',
'PT1sYXN0KXtsYXN0PXUuaXRlbTtjb25zdCBnPWFsbC5maWx0ZXIoeD0+eC5pdGVtPT09dS5pdGVtKTtoPWA8dHIgY2xhc3M9ImdycCI+PHRkIGNvbHNwYW49',
'IjciPjxiPjxiZGk+JHtlc2ModS5pdGVtKX08L2JkaT48L2I+IDxzcGFuIGNsYXNzPSJtdXQiPsK3ICR7Zy5sZW5ndGh9INi32YLZhSAvINmI2K3Yr9ipIMK3',
'ICR7Zy5yZWR1Y2UoKHMseCk9PnMrdGNQaWVjZXMoeCksMCl9INmC2LfYudipPC9zcGFuPjwvdGQ+PC90cj5gfQogICAgY29uc3Qgbz10Y091dCh1KTsKICAg',
'IHJldHVybiBoK2A8dHI+PHRkIGRpcj0ibHRyIj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtdGN2aWV3PSIke2VzYyh1LmlkKX0iPiR7ZXNjKHUubm8pfTwv',
'YnV0dG9uPjwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKHUubW9kZWx8fCfigJQnKX08L2JkaT48L3RkPjx0ZD4ke2VzYyh1LnBpZWNlcyl9PC90',
'ZD48dGQ+JHtlc2ModS5xdHkpfTwvdGQ+PHRkPjxiZGk+JHtlc2ModS5sb2MpfTwvYmRpPjwvdGQ+PHRkPiR7ZXNjKHUuY29uZCl9PC90ZD48dGQ+PHNwYW4g',
'Y2xhc3M9InBpbGwgJHtvPyd3YXJuJzonb2snfSI+JHtvPyfZhdi5ICcrZXNjKG8ud2hvKTon2YXYqtin2K0nfTwvc3Bhbj48L3RkPjwvdHI+YH0pLmpvaW4o',
'JycpOwogIHJldHVybiBgPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbTo4cHgiPjxzcGFuIGNsYXNzPSJwaWxsIj4ke1QuaXRlbXN9INi1',
'2YbZgTwvc3Bhbj48c3BhbiBjbGFzcz0icGlsbCI+JHtULnVuaXRzfSDYt9mC2YUgLyDZiNit2K/YqTwvc3Bhbj48c3BhbiBjbGFzcz0icGlsbCI+JHtULnBp',
'ZWNlc30g2YLYt9i52Kk8L3NwYW4+PHNwYW4gY2xhc3M9InBpbGwgd2FybiI+JHtULm91dH0g2YHZiiDYp9mE2LnZh9iv2Kk8L3NwYW4+PC9kaXY+YCt0YWJs',
'ZShbJ9in2YTZg9mI2K8nLCfYp9mE2LfZgtmFIC8g2KfZhNmG2YjYuScsJ9i52K/YryDYp9mE2YLYt9i5Jywn2KfZhNi52K/YrycsJ9in2YTZhdmI2YLYuScs',
'J9in2YTYrdin2YTYqScsJ9in2YTYqtmI2YHYsSddLGJvZHksJ9mE2Kcg2KrZiNis2K8g2LnYr9ipINio2LnYry4g2KfYs9iq2YjYsdiv2Yog2KfZhNmC2KfY',
'ptmF2Kkg2KPZiCDYo9i22YrZgdmKINi32YLZhScpK3BnOwp9ClZJRVdTLnRjYXQ9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ciIHN0',
'eWxlPSJtYXJnaW4tYm90dG9tOjEwcHgiPjxsYWJlbCBzdHlsZT0iZmxleDoyIDEgMjIwcHgiPtio2K3YqyDYqNin2YTZg9mI2K8g2KPZiCDYp9mE2LXZhtmB',
'INij2Ygg2KfZhNmG2YjYuSDYo9mIINin2YTZhdmI2YLYuTxpbnB1dCBpZD0idHEiIHZhbHVlPSIke2VzYyh1aS50cSl9Ij48L2xhYmVsPjxsYWJlbCBjbGFz',
'cz0iYnRuIHByaSIgc3R5bGU9ImZsZXg6MCAwIGF1dG87Zm9udC1zaXplOjE0cHg7Y29sb3I6dmFyKC0tYWNjZmcpIj7wn5O3INi12YjZkdixIFFSPGlucHV0',
'IGlkPSJzaG90IiB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGNhcHR1cmU9ImVudmlyb25tZW50IiBoaWRkZW4+PC9sYWJlbD48L2Rpdj4KPGRpdiBj',
'bGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij48YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idGNpbXAiPtin2LPYqtmK2LHY',
'p9ivINmC2KfYptmF2Kk8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJ0Y25ldyI+KyDYt9mC2YUgLyDZgti32LnYqTwvYnV0dG9uPjxi',
'dXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRjY3N2Ij7Yqti12K/ZitixIENTVjwvYnV0dG9uPiR7d2luZG93LmNsYXVkZT8nJzonPGJ1dHRvbiBjbGFz',
'cz0iYnRuIiBkYXRhLWFjdD0idGNscHJpbnQiPti32KjYp9i52Kkg2YXZhNi12YLYp9iqIFFSPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFj',
'dD0idGNjcHJpbnQiPti32KjYp9i52Kkg2YjYsdmC2Kkg2KfZhNis2LHYrzwvYnV0dG9uPid9PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGNsd29y',
'ZCI+2YXZhNi12YLYp9iqIFFSIChXb3JkKTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRjY3dvcmQiPtmI2LHZgtipINin2YTYrNix',
'2K8gKFdvcmQpPC9idXR0b24+PC9kaXY+PGRpdiBpZD0ibGlzdCI+JHt0Y1RhYmxlKCl9PC9kaXY+PC9kaXY+YDsKY29uc3QgdGNEYXRhbGlzdD0oKT0+YDxk',
'YXRhbGlzdCBpZD0idGNvZGVzIj4ke2V4dHJhLnRjYXQubWFwKHU9PmA8b3B0aW9uIHZhbHVlPSIke2VzYyh1Lm5vKX0iPiR7ZXNjKHUuaXRlbSsnICcrdS5t',
'b2RlbCl9PC9vcHRpb24+YCkuam9pbignJyl9PC9kYXRhbGlzdD5gOwpmdW5jdGlvbiB0Y1ZpZXcoaWQpewogIGNvbnN0IHU9ZXh0cmEudGNhdC5maW5kKHg9',
'PnguaWQ9PT1pZCk7aWYoIXUpcmV0dXJuO2NvbnN0IG89dGNPdXQodSk7CiAgJCgnI2RsZycpLmNsYXNzTmFtZT0nJzsKICAkKCcjZGxnJykuaW5uZXJIVE1M',
'PWA8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbiI+PGgyIGRpcj0ibHRyIj4ke2VzYyh1Lm5vKX08L2gyPjxi',
'dXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7Ypdi62YTYp9mCPC9idXR0b24+PC9kaXY+PGRpdiBzdHlsZT0idGV4dC1hbGlnbjpjZW50ZXIi',
'IGlkPSJ0Y1FyIj48L2Rpdj4KPHA+PGI+PGJkaT4ke2VzYyh1Lml0ZW0pfTwvYmRpPjwvYj48YnI+PGJkaT4ke2VzYyh1Lm1vZGVsKX08L2JkaT48L3A+PHVs',
'IGNsYXNzPSJsaXN0Ij48bGk+PHNwYW4+2LnYr9ivINin2YTZgti32Lkg2YHZiiDYp9mE2LfZgtmFPC9zcGFuPjxiPiR7ZXNjKHUucGllY2VzKX08L2I+PC9s',
'aT48bGk+PHNwYW4+2LnYr9ivINin2YTYo9i32YLZhSDYp9mE2YXYqti32KfYqNmC2Kk8L3NwYW4+PGI+JHtlc2ModS5xdHkpfTwvYj48L2xpPjxsaT48c3Bh',
'bj7Yp9mE2YXZiNmC2Lk8L3NwYW4+PGI+PGJkaT4ke2VzYyh1LmxvY3x8J+KAlCcpfTwvYmRpPjwvYj48L2xpPjxsaT48c3Bhbj7Yp9mE2K3Yp9mE2Kk8L3Nw',
'YW4+PGI+JHtlc2ModS5jb25kKX08L2I+PC9saT48bGk+PHNwYW4+2KfZhNiq2YjZgdixPC9zcGFuPjxiPiR7bz8n2YXYuSAnK2VzYyhvLndobykrJyDZhdmG',
'2LAgJytlc2Moby5kYXRlKTon2YXYqtin2K0nfTwvYj48L2xpPjwvdWw+CiR7dS5jb250ZW50cz9gPHA+PGI+2YXYrdiq2YjZitin2Kog2KfZhNi32YLZhTo8',
'L2I+PGJyPjxiZGkgc3R5bGU9IndoaXRlLXNwYWNlOnByZS13cmFwIj4ke2VzYyh1LmNvbnRlbnRzKX08L2JkaT48L3A+YDonJ30ke3Uubm90ZXM/YDxwIGNs',
'YXNzPSJtdXQiPjxiZGk+JHtlc2ModS5ub3Rlcyl9PC9iZGk+PC9wPmA6Jyd9CjxkaXYgY2xhc3M9InJvdyI+JHtvPycnOmA8YnV0dG9uIGNsYXNzPSJidG4g',
'cHJpIiBkYXRhLXRjcGFzcz0iJHtlc2MoaWQpfSI+2KrYs9mE2YrZhSDYudmH2K/YqTwvYnV0dG9uPmB9PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXRjZWRp',
'dD0iJHtlc2MoaWQpfSI+2KrYudiv2YrZhDwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS10Y3BuZz0iJHtlc2MoaWQpfSI+2K3Zgdi4INi12YjY',
'sdipIFFSPC9idXR0b24+JHt3aW5kb3cuY2xhdWRlPycnOmA8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtdGNwcm49IiR7ZXNjKGlkKX0iPti32KjYp9i52Kkg',
'2KfZhNmF2YTYtdmCPC9idXR0b24+YH08YnV0dG9uIGNsYXNzPSJidG4gYmFkIiBkYXRhLXRjZGVsPSIke2VzYyhpZCl9Ij7Yrdiw2YE8L2J1dHRvbj48L2Rp',
'dj5gOwogICQoJyN0Y1FyJykuYXBwZW5kKHFyQ2FudmFzKHRjUGF5KHUpLDIyMCkpOwogIGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFs',
'KCk7Cn0KZnVuY3Rpb24gdGNFZGl0KGlkKXsKICBjb25zdCB1PWlkP2V4dHJhLnRjYXQuZmluZCh4PT54LmlkPT09aWQpOm51bGwsZD11fHx7aXRlbTonJyxt',
'b2RlbDonJyxwaWVjZXM6MSxxdHk6MSxsb2M6JycsY29uZDpDT05EU1swXSxjb250ZW50czonJyxub3RlczonJ307CiAgY29uc3QgY29uZHM9Q09ORFMuaW5j',
'bHVkZXMoZC5jb25kKT9DT05EUzpbZC5jb25kLC4uLkNPTkRTXTsKICAkKCcjZGxnJykuY2xhc3NOYW1lPScnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxo',
'Mj4ke3U/J9iq2LnYr9mK2YQgJytlc2ModS5ubyk6J9i32YLZhSAvINmC2LfYudipINis2K/Zitiv2KknfTwvaDI+PGZvcm0gaWQ9InRjRm9ybSIgZGF0YS1p',
'ZD0iJHt1P2VzYyh1LmlkKTonJ30iIGNsYXNzPSJmb3JtIj4ke2ZpZWxkKCdpdGVtJywn2KfZhNi12YbZgSAo2YXYq9in2YQ6INmF2YHYp9iq2YrYrSDYqNmE',
'2K/ZiiknLGQuaXRlbSwndGV4dCcsJ3JlcXVpcmVkIGxpc3Q9InRjaXRlbXMiIG1heGxlbmd0aD0iMTIwIicpfTxkYXRhbGlzdCBpZD0idGNpdGVtcyI+JHtb',
'Li4ubmV3IFNldChleHRyYS50Y2F0Lm1hcCh4PT54Lml0ZW0pKV0ubWFwKHg9PmA8b3B0aW9uIHZhbHVlPSIke2VzYyh4KX0iPmApLmpvaW4oJycpfTwvZGF0',
'YWxpc3Q+JHtmaWVsZCgnbW9kZWwnLCfYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK2YQgLyDYsdmC2YUg2KfZhNi32YLZhScsZC5tb2RlbCwndGV4dCcsJ21h',
'eGxlbmd0aD0iMTIwIicpfSR7ZmllbGQoJ3BpZWNlcycsJ9i52K/YryDYp9mE2YLYt9i5INmB2Yog2KfZhNi32YLZhScsZC5waWVjZXMsJ251bWJlcicsJ21p',
'bj0iMSIgcmVxdWlyZWQnKX0ke2ZpZWxkKCdxdHknLCfYudiv2K8g2KfZhNij2LfZgtmFINin2YTZhdiq2LfYp9io2YLYqScsZC5xdHksJ251bWJlcicsJ21p',
'bj0iMSIgcmVxdWlyZWQnKX0ke2ZpZWxkKCdsb2MnLCfYp9mE2YXZiNmC2LknLGQubG9jLCd0ZXh0JywnbWF4bGVuZ3RoPSIxMjAiJyl9PGxhYmVsPtin2YTY',
'rdin2YTYqTxzZWxlY3QgbmFtZT0iY29uZCI+JHtjb25kcy5tYXAoYz0+YDxvcHRpb24gJHtjPT09ZC5jb25kPydzZWxlY3RlZCc6Jyd9PiR7ZXNjKGMpfTwv',
'b3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsIHN0eWxlPSJncmlkLWNvbHVtbjoxLy0xIj7Zhdit2KrZiNmK2KfYqiDYp9mE2LfZ',
'gtmFICjYp9mE2YXZgtin2LPYp9iqINij2Ygg2KfZhNio2YbZiNivKTx0ZXh0YXJlYSBuYW1lPSJjb250ZW50cyIgcm93cz0iMyIgbWF4bGVuZ3RoPSIxNTAw',
'Ij4ke2VzYyhkLmNvbnRlbnRzKX08L3RleHRhcmVhPjwvbGFiZWw+JHtmaWVsZCgnbm90ZXMnLCfZhdmE2KfYrdi42KfYqicsZC5ub3RlcywndGV4dCcsJ21h',
'eGxlbmd0aD0iMzAwIicpfTxkaXYgY2xhc3M9InJvdyIgc3R5bGU9ImdyaWQtY29sdW1uOjEvLTEiPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtit2YHYuDwv',
'YnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2YTYutin2KE8L2J1dHRvbj48L2Rpdj48L2Zvcm0+',
'YDsKICBpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dNb2RhbCgpOwp9CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMg',
'ZT0+e2NvbnN0IGY9ZS50YXJnZXQ7aWYoZi5pZCE9PSd0Y0Zvcm0nKXJldHVybjtlLnByZXZlbnREZWZhdWx0KCk7Y29uc3QgYnRuPWYucXVlcnlTZWxlY3Rv',
'cignYnV0dG9uLnByaScpO2lmKGJ0bi5kaXNhYmxlZClyZXR1cm47CiAgY29uc3Qgdj1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGYpKSxvbGQ9',
'Zi5kYXRhc2V0LmlkP2V4dHJhLnRjYXQuZmluZCh4PT54LmlkPT09Zi5kYXRhc2V0LmlkKTpudWxsOwogIGNvbnN0IGRvYz17bm86b2xkPy5ub3x8dGNObygp',
'LGl0ZW06di5pdGVtLnRyaW0oKSxtb2RlbDp2Lm1vZGVsLnRyaW0oKSxwaWVjZXM6TWF0aC5tYXgoMSxudW0odi5waWVjZXMpfHwxKSxxdHk6TWF0aC5tYXgo',
'MSxudW0odi5xdHkpfHwxKSxsb2M6di5sb2MudHJpbSgpLGNvbmQ6di5jb25kLGNvbnRlbnRzOnYuY29udGVudHMudHJpbSgpLG5vdGVzOnYubm90ZXMudHJp',
'bSgpfTsKICBpZighZG9jLml0ZW0pcmV0dXJuIHRvYXN0KCfYp9mD2KrYqNmKINin2LPZhSDYp9mE2LXZhtmBJyk7YnRuLmRpc2FibGVkPXRydWU7CiAgaWYo',
'YXdhaXQgd3JpdGUoJ3RjYXQnLG9sZD8uaWR8fHVpZCgndGMnKSxkb2MpKXskKCcjZGxnJykuY2xvc2UoKTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYp9mE2K3Z',
'gdi4ICcrZG9jLm5vKX1lbHNlIGJ0bi5kaXNhYmxlZD1mYWxzZX0pOwovKiAtLS0tIGltcG9ydCAtLS0tICovCmNvbnN0IFRDSD17aXRlbTpbJ9in2YTYtdmG',
'2YEnLCfYp9mE2KPYr9in2KknLCfYp9mE2KfYs9mFJywn2KfZhNmI2LXZgScsJ9in2LPZhSDYp9mE2LXZhtmBJywnaXRlbScsJ25hbWUnLCd0b29sJywnZGVz',
'Y3JpcHRpb24nXSxtb2RlbDpbJ9in2YTZhtmI2LknLCfYp9mE2YXZiNiv2YrZhCcsJ9in2YTYt9mC2YUnLCfYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK2YQn',
'LCdtb2RlbCcsJ3R5cGUnLCdzZXQnXSxwaWVjZXM6WyfYudiv2K8g2KfZhNmC2LfYuScsJ9in2YTZgti32LknLCfYudiv2K8g2KfZhNmF2YHYp9iq2YrYrScs',
'J3BpZWNlcycsJ3BhcnRzJ10scXR5Olsn2KfZhNi52K/YrycsJ9in2YTZg9mF2YrYqScsJ9i52K/YryDYp9mE2KPYt9mC2YUnLCdxdHknLCdxdWFudGl0eScs',
'J2NvdW50J10sbG9jOlsn2KfZhNmF2YjZgti5Jywn2KfZhNmF2YPYp9mGJywn2YXZg9in2YYg2KfZhNiq2K7YstmK2YYnLCdsb2MnLCdsb2NhdGlvbiddLGNv',
'bmQ6WyfYp9mE2K3Yp9mE2KknLCdjb25kJywnY29uZGl0aW9uJ10sY29udGVudHM6WyfYp9mE2YXYrdiq2YjZitin2KonLCfYp9mE2YXZgtin2LPYp9iqJywn',
'2KfZhNiq2YHYp9i12YrZhCcsJ2NvbnRlbnRzJywnc2l6ZXMnLCdkZXRhaWxzJ10sbm90ZXM6WyfZhdmE2KfYrdi42KfYqicsJ25vdGVzJywncmVtYXJrcydd',
'LG5vOlsn2KfZhNmD2YjYrycsJ9mD2YjYryDYp9mE2KPYr9in2KknLCdjb2RlJywnbm8nLCdpZCddfTsKY29uc3QgVENPUkQ9WydpdGVtJywnbW9kZWwnLCdw',
'aWVjZXMnLCdxdHknLCdsb2MnLCdjb25kJywnY29udGVudHMnLCdub3RlcyddOwpmdW5jdGlvbiBwYXJzZVJvd3ModGV4dCl7CiAgdGV4dD1TdHJpbmcodGV4',
'dCkucmVwbGFjZSgvXlx1RkVGRi8sJycpO2NvbnN0IGZpcnN0PXRleHQuc3BsaXQoL1xyP1xuLyw2KS5zb3J0KChhLGMpPT5jLnNwbGl0KCdcdCcpLmxlbmd0',
'aC1hLnNwbGl0KCdcdCcpLmxlbmd0aClbMF0sY250PWM9PmZpcnN0LnNwbGl0KGMpLmxlbmd0aC0xLGRlbD1jbnQoJ1x0Jyk+PTE/J1x0JzpjbnQoJzsnKT5j',
'bnQoJywnKT8nOyc6JywnOwogIGNvbnN0IHJvd3M9W107bGV0IHI9W10sZj0nJyxxPWZhbHNlOwogIGZvcihsZXQgaT0wO2k8dGV4dC5sZW5ndGg7aSsrKXtj',
'b25zdCBjPXRleHRbaV07CiAgICBpZihxKXtpZihjPT09JyInKXtpZih0ZXh0W2krMV09PT0nIicpe2YrPSciJztpKyt9ZWxzZSBxPWZhbHNlfWVsc2UgZis9',
'Y30KICAgIGVsc2UgaWYoYz09PSciJyYmZj09PScnKXE9dHJ1ZTsKICAgIGVsc2UgaWYoYz09PWRlbCl7ci5wdXNoKGYpO2Y9Jyd9CiAgICBlbHNlIGlmKGM9',
'PT0nXG4nfHxjPT09J1xyJyl7aWYoYz09PSdccicmJnRleHRbaSsxXT09PSdcbicpaSsrO3IucHVzaChmKTtmPScnO2lmKHIuc29tZSh4PT54LnRyaW0oKSkp',
'cm93cy5wdXNoKHIpO3I9W119CiAgICBlbHNlIGYrPWN9CiAgci5wdXNoKGYpO2lmKHIuc29tZSh4PT54LnRyaW0oKSkpcm93cy5wdXNoKHIpO3JldHVybiBy',
'b3dzfQpsZXQgdGNJbXA9bnVsbCx0Y1Jvd3M9bnVsbDsKZnVuY3Rpb24gdGNCdWlsZCh0ZXh0LHNwbGl0KXsKICBjb25zdCByb3dzPXRjUm93cyYmdGV4dD09',
'PXRjVHN2KHRjUm93cyk/dGNSb3dzLm1hcChyPT5yLnNsaWNlKCkpOnBhcnNlUm93cyh0ZXh0KTtpZighcm93cy5sZW5ndGgpcmV0dXJue3VuaXRzOltdLHNr',
'aXBwZWQ6MCxkdXA6MH07CiAgY29uc3Qgbm9ybT1zPT5TdHJpbmcocykudHJpbSgpLnRvTG93ZXJDYXNlKCkucmVwbGFjZSgvXHMrL2csJyAnKTsKICBjb25z',
'dCBoaT1yb3dzLnNsaWNlKDAsMTApLmZpbmRJbmRleChyPT5yLnNvbWUoYz0+VENILml0ZW0uc29tZShhPT5ub3JtKGEpPT09bm9ybShjKSkpKTtpZihoaT4w',
'KXJvd3Muc3BsaWNlKDAsaGkpOwogIGNvbnN0IGhlYWRzPXJvd3NbMF0ubWFwKG5vcm0pLGNvbD17fTsKICBmb3IoY29uc3QgayBvZiBPYmplY3Qua2V5cyhU',
'Q0gpKXtjb25zdCBpPWhlYWRzLmZpbmRJbmRleChoPT5UQ0hba10uc29tZShhPT5ub3JtKGEpPT09aCkpO2lmKGk+PTApY29sW2tdPWl9CiAgbGV0IGRhdGE9',
'cm93cy5zbGljZSgxKTtpZihjb2wuaXRlbT09PXVuZGVmaW5lZCl7VENPUkQuZm9yRWFjaCgoayxpKT0+Y29sW2tdPWkpO2RhdGE9cm93c30KICBjb25zdCBn',
'PShyLGspPT5jb2xba109PT11bmRlZmluZWQ/Jyc6U3RyaW5nKHJbY29sW2tdXT8/JycpLnRyaW0oKTsKICBjb25zdCBoYXZlPW5ldyBTZXQoZXh0cmEudGNh',
'dC5tYXAodT0+dS5uby50b0xvd2VyQ2FzZSgpKSksdXNlZD1uZXcgU2V0KGhhdmUpO2xldCBuPU1hdGgubWF4KDAsLi4uZXh0cmEudGNhdC5tYXAodT0+cGFy',
'c2VJbnQoU3RyaW5nKHUubm8pLnJlcGxhY2UoL1xEL2csJycpKXx8MCkpOwogIGNvbnN0IG5leHRObz0oKT0+e2xldCBjO2Rve24rKztjPSdULScrU3RyaW5n',
'KG4pLnBhZFN0YXJ0KDQsJzAnKX13aGlsZSh1c2VkLmhhcyhjLnRvTG93ZXJDYXNlKCkpKTt1c2VkLmFkZChjLnRvTG93ZXJDYXNlKCkpO3JldHVybiBjfTsK',
'ICBjb25zdCB1bml0cz1bXTtsZXQgc2tpcHBlZD0wLGR1cD0wOwogIGZvcihjb25zdCByIG9mIGRhdGEpe2NvbnN0IGl0ZW09ZyhyLCdpdGVtJyk7aWYoIWl0',
'ZW0pe3NraXBwZWQrKztjb250aW51ZX0KICAgIGNvbnN0IGJhc2U9e2l0ZW06aXRlbS5zbGljZSgwLDEyMCksbW9kZWw6ZyhyLCdtb2RlbCcpLnNsaWNlKDAs',
'MTIwKSxwaWVjZXM6TWF0aC5tYXgoMSxudW0oZyhyLCdwaWVjZXMnKSl8fDEpLGxvYzpnKHIsJ2xvYycpLnNsaWNlKDAsMTIwKSxjb25kOmcociwnY29uZCcp',
'fHxDT05EU1swXSxjb250ZW50czpnKHIsJ2NvbnRlbnRzJykuc2xpY2UoMCwxNTAwKSxub3RlczpnKHIsJ25vdGVzJykuc2xpY2UoMCwzMDApfTsKICAgIGNv',
'bnN0IHF0eT1NYXRoLm1heCgxLE1hdGgucm91bmQobnVtKGcociwncXR5JykpfHwxKSksZ2l2ZW49ZyhyLCdubycpOwogICAgaWYoZ2l2ZW4mJmhhdmUuaGFz',
'KGdpdmVuLnRvTG93ZXJDYXNlKCkpKXtkdXArKztjb250aW51ZX0KICAgIGNvbnN0IGs9c3BsaXQmJnF0eT4xP3F0eToxOwogICAgZm9yKGxldCBpPTA7aTxr',
'O2krKyl7bGV0IG5vO2lmKGdpdmVuJiZpPT09MCYmIXVzZWQuaGFzKGdpdmVuLnRvTG93ZXJDYXNlKCkpKXtubz1naXZlbjt1c2VkLmFkZChnaXZlbi50b0xv',
'd2VyQ2FzZSgpKX1lbHNlIG5vPW5leHRObygpO3VuaXRzLnB1c2goey4uLmJhc2UscXR5OnNwbGl0PzE6cXR5LG5vLGlkOnVpZCgndGMnKX0pfX0KICByZXR1',
'cm57dW5pdHMsc2tpcHBlZCxkdXB9fQpmdW5jdGlvbiB0Y0ltcERsZygpewogICQoJyNkbGcnKS5jbGFzc05hbWU9J3dpZGUnOwogICQoJyNkbGcnKS5pbm5l',
'ckhUTUw9YDxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+2KfYs9iq2YrYsdin2K8g2YLYp9im2YXY',
'qSDYp9mE2LnYr9ipPC9oMj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjbG9zZSI+2KXYutmE2KfZgjwvYnV0dG9uPjwvZGl2Pgo8cCBjbGFzcz0i',
'bXV0Ij7Yo9iz2YfZhCDYt9ix2YrZgtipOiDYp9mB2KrYrdmKINmC2KfYptmF2KrZgyDZgdmKIEV4Y2Vs2Iwg2K3Yr9mR2K/ZiiDYp9mE2KzYr9mI2YQg2YPZ',
'hNmHICjZhdi5INi12YEg2KfZhNi52YbYp9mI2YrZhikg2YjYp9i52YXZhNmK2Ycg2YbYs9iu2Iwg2YjYp9mE2LXZgtmK2Ycg2YHZiiDYp9mE2YXYsdio2Lkg',
'2KrYrdiqLiDYo9mIINin2K7Yqtin2LHZiiDZhdmE2YEgQ1NWLiDYp9mE2KPYudmF2K/YqSDYp9mE2YXYudix2YjZgdipOiA8Yj7Yp9mE2LXZhtmB2Iwg2KfZ',
'hNmG2YjYuSAvINin2YTZhdmI2K/ZitmE2Iwg2LnYr9ivINin2YTZgti32LnYjCDYp9mE2LnYr9iv2Iwg2KfZhNmF2YjZgti52Iwg2KfZhNit2KfZhNip2Iwg',
'2KfZhNmF2K3YqtmI2YrYp9iq2Iwg2YXZhNin2K3YuNin2Ko8L2I+2Iwg2YjYp9mE2YPZiNivINin2K7YqtmK2KfYsdmKLiDZg9mEINi12YEgPSDYt9mC2YUg',
'2KPZiCDZiNit2K/YqSDZiNin2K3Yr9ipINio2YPZiNivIFFSINmI2KfYrdivLiDYo9i32YLZhSDYqNmG2YHYsyDYp9mE2LXZhtmBINmI2YbZiNi5INmF2K7Y',
'qtmE2YEg2KrYqtmD2KrYqCDZgdmKINi12YHZiNmBINmF2YbZgdi12YTYqSDZiNiq2KrYrNmF2Lkg2KrYrdiqINmG2YHYsyDYp9mE2LXZhtmBLjwvcD4KPGRp',
'diBjbGFzcz0icm93Ij48c3BhbiBpZD0idGNTaGVldEJveCI+PC9zcGFuPjxsYWJlbCBjbGFzcz0iYnRuIiBzdHlsZT0iZmxleDowIDAgYXV0byI+2KfYrtiq',
'2YrYp9ixINmF2YTZgSBFeGNlbCDYo9mIIENTVjxpbnB1dCBpZD0idGNGaWxlIiB0eXBlPSJmaWxlIiBhY2NlcHQ9Ii54bHN4LC5jc3YsLnRzdiwudHh0LHRl',
'eHQvY3N2LHRleHQvcGxhaW4sYXBwbGljYXRpb24vdm5kLm9wZW54bWxmb3JtYXRzLW9mZmljZWRvY3VtZW50LnNwcmVhZHNoZWV0bWwuc2hlZXQiIGhpZGRl',
'bj48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRjdG1wbCI+2KrYrdmF2YrZhCDZhtmF2YjYsNisINis2KfZh9iyPC9idXR0b24+PC9k',
'aXY+CjxsYWJlbCBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPtij2Ygg2KfZhNi12YLZiiDYp9mE2YLYp9im2YXYqSDZh9mG2Kc8dGV4dGFyZWEgaWQ9InRjVGV4',
'dCIgcm93cz0iNyIgcGxhY2Vob2xkZXI9Itin2YTYtdmG2YFcdNin2YTZhtmI2LkgLyDYp9mE2YXZiNiv2YrZhFx02LnYr9ivINin2YTZgti32LlcdNin2YTY',
'udiv2K9cdNin2YTZhdmI2YLYuSI+PC90ZXh0YXJlYT48L2xhYmVsPgo8bGFiZWwgY2xhc3M9ImNoayIgc3R5bGU9ImRpc3BsYXk6ZmxleDtnYXA6OHB4O2Fs',
'aWduLWl0ZW1zOmNlbnRlcjttYXJnaW46OHB4IDA7Zm9udC13ZWlnaHQ6NjAwIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIGlkPSJ0Y1NwbGl0IiBzdHlsZT0i',
'd2lkdGg6YXV0byI+INmE2Ygg2KfZhNi52K/YryDYo9mD2KrYsSDZhdmGIDHYjCDYp9i52YXZhNmKINmE2YPZhCDZiNin2K3Yr9ipINmD2YjYryBRUiDZhdiz',
'2KrZgtmEPC9sYWJlbD4KPGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idGNwYXJzZSI+2YXYudin2YrZhtipPC9i',
'dXR0b24+PC9kaXY+PGRpdiBpZD0idGNQcmV2IiBzdHlsZT0ibWFyZ2luLXRvcDoxMHB4Ij48L2Rpdj5gOwogIHRjSW1wPW51bGw7aWYoISQoJyNkbGcnKS5v',
'cGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsKfQpmdW5jdGlvbiB0Y1ByZXZpZXcoKXsKICBjb25zdCB0ZXh0PSQoJyN0Y1RleHQnKS52YWx1ZTtpZighdGV4',
'dC50cmltKCkpcmV0dXJuIHRvYXN0KCfYp9mE2LXZgtmKINin2YTZgtin2KbZhdipINij2Ygg2KfYrtiq2KfYsdmKINmF2YTZgScpOwogIGNvbnN0IHI9dGNC',
'dWlsZCh0ZXh0LCQoJyN0Y1NwbGl0JykuY2hlY2tlZCk7dGNJbXA9ci51bml0czsKICAkKCcjdGNQcmV2JykuaW5uZXJIVE1MPXIudW5pdHMubGVuZ3RoP2A8',
'ZGl2IGNsYXNzPSJyb3ciPjxzcGFuIGNsYXNzPSJwaWxsIG9rIj4ke3IudW5pdHMubGVuZ3RofSDZiNit2K/YqSDYrNiv2YrYr9ipINmH2KrYqti22KfZgTwv',
'c3Bhbj48c3BhbiBjbGFzcz0icGlsbCI+JHtuZXcgU2V0KHIudW5pdHMubWFwKHU9PnUuaXRlbSkpLnNpemV9INi12YbZgTwvc3Bhbj4ke3IuZHVwP2A8c3Bh',
'biBjbGFzcz0icGlsbCB3YXJuIj4ke3IuZHVwfSDZhdmI2KzZiNivINmC2KjZhCDZg9iv2YcgKNin2KrYrti32YkpPC9zcGFuPmA6Jyd9JHtyLnNraXBwZWQ/',
'YDxzcGFuIGNsYXNzPSJwaWxsIHdhcm4iPiR7ci5za2lwcGVkfSDYtdmBINio2K/ZiNmGINin2LPZhSAo2KfYqtiu2LfZiSk8L3NwYW4+YDonJ308L2Rpdj4k',
'e3RhYmxlKFsn2KfZhNmD2YjYrycsJ9in2YTYtdmG2YEnLCfYp9mE2YbZiNi5Jywn2KfZhNmC2LfYuScsJ9in2YTYudiv2K8nLCfYp9mE2YXZiNmC2LknXSxy',
'LnVuaXRzLnNsaWNlKDAsOCkubWFwKHU9PmA8dHI+PHRkIGRpcj0ibHRyIj4ke2VzYyh1Lm5vKX08L3RkPjx0ZD48YmRpPiR7ZXNjKHUuaXRlbSl9PC9iZGk+',
'PC90ZD48dGQ+PGJkaT4ke2VzYyh1Lm1vZGVsKX08L2JkaT48L3RkPjx0ZD4ke3UucGllY2VzfTwvdGQ+PHRkPiR7dS5xdHl9PC90ZD48dGQ+PGJkaT4ke2Vz',
'Yyh1LmxvYyl9PC9iZGk+PC90ZD48L3RyPmApLmpvaW4oJycpKX0ke3IudW5pdHMubGVuZ3RoPjg/YDxwIGNsYXNzPSJtdXQiPuKAptmIJHtyLnVuaXRzLmxl',
'bmd0aC04fSDZg9mF2KfZhjwvcD5gOicnfTxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJ0Y2dvIj7Yp9iz2KrZitix2KfYryAke3IudW5pdHMu',
'bGVuZ3RofSDZiNit2K/YqTwvYnV0dG9uPmA6JzxwIHN0eWxlPSJjb2xvcjp2YXIoLS1iYWQpO2ZvbnQtd2VpZ2h0OjcwMCI+2YXZgdmK2LQg2LXZgdmI2YEg',
'2LXYp9mE2K3YqSDZhNmE2KfYs9iq2YrYsdin2K8uINin2KrYo9mD2K/ZiiDYpdmGINmB2YrZhyDYudmF2YjYryAi2KfZhNi12YbZgSIuPC9wPic7Cn0KYXN5',
'bmMgZnVuY3Rpb24gd3JpdGVCdWxrKGNvbCxkb2NzKXsKICBpZih3aW5kb3cuQkJVJiYhQkJVLmNhbignd3JpdGUnKSl7dG9hc3QoJ9i12YTYp9it2YrYqtmD',
'INmE2Kcg2KrYs9mF2K0g2KjYp9mE2KrYudiv2YrZhCcpO3JldHVybiBmYWxzZX0KICBpZihHUylyZXR1cm4gc2hlZXRPcCgnc2F2ZVRjYXQnLFtkb2NzXSk7',
'CiAgaWYoIW9ubGluZSl7Zm9yKGNvbnN0IGQgb2YgZG9jcylleHRyYVtjb2xdLnB1c2goZCk7Y29uc3Qgb2s9cGVyc2lzdCgpO2NvbXB1dGUoKTtyZXR1cm4g',
'b2t9CiAgdHJ5e2ZvcihsZXQgaT0wO2k8ZG9jcy5sZW5ndGg7aSs9MTUpYXdhaXQgUHJvbWlzZS5hbGwoZG9jcy5zbGljZShpLGkrMTUpLm1hcChkPT57Y29u',
'c3QgYz17Li4uZH07ZGVsZXRlIGMuaWQ7cmV0dXJuIGRiLmRvYyhjb2wrJy8nK2QuaWQpLnNldChjKX0pKTtmb3IoY29uc3QgZCBvZiBkb2NzKWV4dHJhW2Nv',
'bF0ucHVzaChkKTtjb21wdXRlKCk7cmV0dXJuIHRydWV9CiAgY2F0Y2goZSl7dG9hc3QoJ9in2YTYp9iz2KrZitix2KfYryDYqtmI2YLZgSDZgdmKINin2YTZ',
'hti1LiDYsdin2KzYudmKINin2YTZgtin2KbZhdipINmI2KPYudmK2K/ZiiDYp9iz2KrZitix2KfYryDYp9mE2KjYp9mC2YonKTtyZXR1cm4gZmFsc2V9fQov',
'KiAtLS0tIHhsc3ggcmVhZGVyIChubyBsaWJyYXJpZXMpOiB6aXAgKyBzaGFyZWRTdHJpbmdzICsgc2hlZXQgeG1sIC0tLS0gKi8KYXN5bmMgZnVuY3Rpb24g',
'dW56aXAoYnVmKXsKICBjb25zdCB1OD1uZXcgVWludDhBcnJheShidWYpLGR2PW5ldyBEYXRhVmlldyhidWYpO2xldCBlPXU4Lmxlbmd0aC0yMjt3aGlsZShl',
'Pj0wJiZkdi5nZXRVaW50MzIoZSx0cnVlKSE9PTB4MDYwNTRiNTApZS0tO2lmKGU8MCl0aHJvdyBuZXcgRXJyb3IoJ3ppcCcpOwogIGNvbnN0IG49ZHYuZ2V0',
'VWludDE2KGUrMTAsdHJ1ZSk7bGV0IHA9ZHYuZ2V0VWludDMyKGUrMTYsdHJ1ZSk7Y29uc3Qgb3V0PXt9OwogIGZvcihsZXQgaT0wO2k8bjtpKyspe2lmKGR2',
'LmdldFVpbnQzMihwLHRydWUpIT09MHgwMjAxNGI1MClicmVhaztjb25zdCBtZXRob2Q9ZHYuZ2V0VWludDE2KHArMTAsdHJ1ZSksY3N6PWR2LmdldFVpbnQz',
'MihwKzIwLHRydWUpLG5sPWR2LmdldFVpbnQxNihwKzI4LHRydWUpLHhsPWR2LmdldFVpbnQxNihwKzMwLHRydWUpLGNsPWR2LmdldFVpbnQxNihwKzMyLHRy',
'dWUpLG9mZj1kdi5nZXRVaW50MzIocCs0Mix0cnVlKSxuYW1lPW5ldyBUZXh0RGVjb2RlcigpLmRlY29kZSh1OC5zdWJhcnJheShwKzQ2LHArNDYrbmwpKTtw',
'Kz00NitubCt4bCtjbDsKICAgIGlmKCEvXnhsXC8od29ya2Jvb2tcLnhtbHxfcmVsc1wvd29ya2Jvb2tcLnhtbFwucmVsc3xzaGFyZWRTdHJpbmdzXC54bWx8',
'd29ya3NoZWV0c1wvW14vXStcLnhtbCkkLy50ZXN0KG5hbWUpKWNvbnRpbnVlOwogICAgY29uc3QgZHM9b2ZmKzMwK2R2LmdldFVpbnQxNihvZmYrMjYsdHJ1',
'ZSkrZHYuZ2V0VWludDE2KG9mZisyOCx0cnVlKSxyYXc9dTguc3ViYXJyYXkoZHMsZHMrY3N6KTsKICAgIG91dFtuYW1lXT1tZXRob2Q9PT0wP25ldyBUZXh0',
'RGVjb2RlcigpLmRlY29kZShyYXcpOmF3YWl0IG5ldyBSZXNwb25zZShuZXcgQmxvYihbcmF3XSkuc3RyZWFtKCkucGlwZVRocm91Z2gobmV3IERlY29tcHJl',
'c3Npb25TdHJlYW0oJ2RlZmxhdGUtcmF3JykpKS50ZXh0KCl9CiAgcmV0dXJuIG91dH0KZnVuY3Rpb24geGxzeFNoZWV0cyhmaWxlcyl7CiAgY29uc3QgWD1z',
'PT5uZXcgRE9NUGFyc2VyKCkucGFyc2VGcm9tU3RyaW5nKHMsJ2FwcGxpY2F0aW9uL3htbCcpLHNzPVtdOwogIGlmKGZpbGVzWyd4bC9zaGFyZWRTdHJpbmdz',
'LnhtbCddKWZvcihjb25zdCBzaSBvZiBYKGZpbGVzWyd4bC9zaGFyZWRTdHJpbmdzLnhtbCddKS5nZXRFbGVtZW50c0J5VGFnTmFtZSgnc2knKSlzcy5wdXNo',
'KFsuLi5zaS5nZXRFbGVtZW50c0J5VGFnTmFtZSgndCcpXS5tYXAodD0+dC50ZXh0Q29udGVudCkuam9pbignJykpOwogIGNvbnN0IHJlbD17fTtmb3IoY29u',
'c3QgciBvZiBYKGZpbGVzWyd4bC9fcmVscy93b3JrYm9vay54bWwucmVscyddfHwnPHgvPicpLmdldEVsZW1lbnRzQnlUYWdOYW1lKCdSZWxhdGlvbnNoaXAn',
'KSlyZWxbci5nZXRBdHRyaWJ1dGUoJ0lkJyldPXIuZ2V0QXR0cmlidXRlKCdUYXJnZXQnKTsKICBjb25zdCBjb2w9cz0+e2xldCBuPTA7Zm9yKGNvbnN0IGNo',
'IG9mIHMucmVwbGFjZSgvXGQvZywnJykpbj1uKjI2K2NoLmNoYXJDb2RlQXQoMCktNjQ7cmV0dXJuIG4tMX07CiAgY29uc3QgcmVzPVtdOwogIGZvcihjb25z',
'dCBzIG9mIFgoZmlsZXNbJ3hsL3dvcmtib29rLnhtbCddfHwnPHgvPicpLmdldEVsZW1lbnRzQnlUYWdOYW1lKCdzaGVldCcpKXsKICAgIGNvbnN0IHJpZD1z',
'LmdldEF0dHJpYnV0ZSgncjppZCcpfHxzLmdldEF0dHJpYnV0ZU5TKCdodHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQv',
'MjAwNi9yZWxhdGlvbnNoaXBzJywnaWQnKSx0PShyZWxbcmlkXXx8JycpLnJlcGxhY2UoL15cLz8oeGxcLyk/LywnJykseG1sPWZpbGVzWyd4bC8nK3RdO2lm',
'KCF4bWwpY29udGludWU7CiAgICBjb25zdCByb3dzPVtdO2Zvcihjb25zdCByb3cgb2YgWCh4bWwpLmdldEVsZW1lbnRzQnlUYWdOYW1lKCdyb3cnKSl7Y29u',
'c3Qgcj1bXTtmb3IoY29uc3QgYyBvZiByb3cuZ2V0RWxlbWVudHNCeVRhZ05hbWUoJ2MnKSl7Y29uc3QgdHk9Yy5nZXRBdHRyaWJ1dGUoJ3QnKSx2PWMuZ2V0',
'RWxlbWVudHNCeVRhZ05hbWUoJ3YnKVswXT8udGV4dENvbnRlbnQ/PycnO2xldCB2YWw9dHk9PT0ncyc/c3NbK3ZdPz8nJzp0eT09PSdpbmxpbmVTdHInP1su',
'Li5jLmdldEVsZW1lbnRzQnlUYWdOYW1lKCd0JyldLm1hcCh4PT54LnRleHRDb250ZW50KS5qb2luKCcnKTp2O3JbY29sKGMuZ2V0QXR0cmlidXRlKCdyJyl8',
'fCdBMScpXT12YWx9CiAgICAgIGZvcihsZXQgaT0wO2k8ci5sZW5ndGg7aSsrKWlmKHJbaV09PT11bmRlZmluZWQpcltpXT0nJztpZihyLnNvbWUoeD0+U3Ry',
'aW5nKHgpLnRyaW0oKSkpcm93cy5wdXNoKHIpfQogICAgcmVzLnB1c2goe25hbWU6cy5nZXRBdHRyaWJ1dGUoJ25hbWUnKSxyb3dzfSl9CiAgcmV0dXJuIHJl',
'cy5maWx0ZXIocz0+cy5yb3dzLmxlbmd0aCl9CmNvbnN0IHRjVHN2PXJvd3M9PnJvd3MubWFwKHI9PnIubWFwKGM9PlN0cmluZyhjPz8nJykucmVwbGFjZSgv',
'W1x0XHJcbl0rL2csJyAnKSkuam9pbignXHQnKSkuam9pbignXG4nKTsKbGV0IHRjU2hlZXRzPW51bGw7Ci8qINi02YrYqiDYrNix2K8g2KjYqtmG2LPZitmC',
'ICJJRCZDb2xvciAvIEl0ZW0gLyBNb2RlbCAvIFF0eS5wZXIgbW9kZWwiICjZg9mEINi12YbZgSDZhNmHINi12YHZiNmBINit2LPYqCDYp9mE2YXZiNiv2YrZ',
'hCkgKi8KZnVuY3Rpb24gdGNHcm91cGVkKHJvd3MsbmFtZSl7CiAgY29uc3Qgbj1jPT5TdHJpbmcoYz8/JycpLnRyaW0oKS50b0xvd2VyQ2FzZSgpLnJlcGxh',
'Y2UoL1xzKy9nLCcgJyk7CiAgY29uc3QgaD1yb3dzLnNsaWNlKDAsMTIpLmZpbmRJbmRleChyPT5yLnNvbWUoYz0+bihjKT09PSdpZCZjb2xvcicpJiZyLnNv',
'bWUoYz0+bihjKT09PSdtb2RlbCcpKTtpZihoPDApcmV0dXJuIG51bGw7CiAgY29uc3QgSD1yb3dzW2hdLm1hcChuKSxpeD1rPT5ILmZpbmRJbmRleCh4PT5r',
'LnNvbWUoYT0+eC5zdGFydHNXaXRoKGEpKSk7CiAgY29uc3QgQz17aWQ6aXgoWydpZCZjb2xvciddKSxpdDppeChbJ2l0ZW0vZGVzY3JpcHRpb24nXSksbW9k',
'ZWw6aXgoWydtb2RlbCddKSxxOml4KFsncXR5LnBlciBtb2RlbCcsJ3F0eSBwZXIgbW9kZWwnXSksZ29vZDppeChbJ2dvb2QnXSksZGFtOml4KFsnZGFtYWdl',
'ZCddKSxtaXM6aXgoWydtaXNzaW5nJ10pLHdoOml4KFsnd2FyZWhvdXNlIHN0b2NrJ10pLGZpbjppeChbJ2ZpbmFsIHN0b2NrJ10pLG50Oml4KFsnbm90ZXMn',
'XSl9OwogIGlmKEMuaXQ8MHx8Qy5xPDApcmV0dXJuIG51bGw7CiAgY29uc3QgbG9jPVN0cmluZyhuYW1lfHwnJykudHJpbSgpLnNwbGl0KC9ccysvKVswXSxv',
'dXQ9W1sn2KfZhNi12YbZgScsJ9in2YTZhtmI2LkgLyDYp9mE2YXZiNiv2YrZhCcsJ9i52K/YryDYp9mE2YLYt9i5Jywn2KfZhNi52K/YrycsJ9in2YTZhdmI',
'2YLYuScsJ9in2YTYrdin2YTYqScsJ9in2YTZhdit2KrZiNmK2KfYqicsJ9mF2YTYp9it2LjYp9iqJ11dOwogIGxldCBjdXI9bnVsbCx6ZXJvPTA7Y29uc3Qg',
'Zz0ocixrKT0+azwwPycnOlN0cmluZyhyW2tdPz8nJykudHJpbSgpOwogIGZvcihjb25zdCByIG9mIHJvd3Muc2xpY2UoaCsxKSl7CiAgICBjb25zdCBpZD1n',
'KHIsQy5pZCk7aWYoaWQpY3VyPXtpZCxlbjpnKHIsQy5pdCksYXI6U3RyaW5nKHJbQy5pdCsxXT8/JycpLnRyaW0oKX07CiAgICBjb25zdCBxPXBhcnNlRmxv',
'YXQoZyhyLEMucSkpLG1vZGVsPWcocixDLm1vZGVsKTsKICAgIGlmKCFjdXJ8fCghaWQmJiFtb2RlbCYmIShxPj0wKSkpY29udGludWU7CiAgICBpZighKHE+',
'MCkpe2lmKGlkfHxtb2RlbCl6ZXJvKys7Y29udGludWV9CiAgICBjb25zdCBudD1bXTtmb3IoY29uc3RbayxsXW9mW1snZ29vZCcsJ9iz2YTZitmFJ10sWydk',
'YW0nLCfYqtin2YTZgSddLFsnbWlzJywn2YXZgdmC2YjYryddXSl7Y29uc3Qgdj1nKHIsQ1trXSk7aWYodiYmcGFyc2VGbG9hdCh2KT4wKW50LnB1c2gobCsn',
'ICcrdil9CiAgICBjb25zdCB4PWcocixDLm50KTtpZih4KW50LnB1c2goeC5yZXBsYWNlKC9ccypcblxzKi9nLCcgLyAnKSk7CiAgICBvdXQucHVzaChbKGN1',
'ci5lbnx8Y3VyLmFyKT9jdXIuZW4rKGN1ci5hcj8oY3VyLmVuPycgLSAnOicnKStjdXIuYXI6JycpOico2KjYr9mI2YYg2KfYs9mFINmB2Yog2KfZhNmF2YTZ',
'gSkgJytjdXIuaWQsbW9kZWw9PT0nTi9BJz8nJzptb2RlbCwnMScsU3RyaW5nKHEpLGxvYywnJywn2YPZiNivINin2YTYrNix2K8gJytjdXIuaWQsbnQuam9p',
'bignIMK3ICcpXSl9CiAgb3V0Lnplcm89emVybztyZXR1cm4gb3V0fQpmdW5jdGlvbiB0Y1BpY2tTaGVldChpKXt0Y1Jvd3M9dGNTaGVldHNbaV0ucm93cztj',
'b25zdCBncj10Y0dyb3VwZWQodGNSb3dzLHRjU2hlZXRzW2ldLm5hbWUpO2lmKGdyKXt0Y1Jvd3M9Z3I7dG9hc3QoJ9iq2YbYs9mK2YIg2KzYsdivINmF2YHZ',
'h9mI2YU6ICcrKGdyLmxlbmd0aC0xKSsnINio2YbYrycrKGdyLnplcm8/J9iMINmI2KrYrti32ZHZitiqICcrZ3IuemVybysnINio2YbYryDYsdi12YrYr9mH',
'INi12YHYsSc6JycpKX0kKCcjdGNUZXh0JykudmFsdWU9dGNUc3YodGNSb3dzKTt0Y1ByZXZpZXcoKX0KYXN5bmMgZnVuY3Rpb24gdGNGaWxlKGZpbGUpewog',
'IHRjU2hlZXRzPW51bGw7dGNSb3dzPW51bGw7JCgnI3RjU2hlZXRCb3gnKS5pbm5lckhUTUw9Jyc7CiAgY29uc3QgYnVmPWF3YWl0IGZpbGUuYXJyYXlCdWZm',
'ZXIoKTsKICBpZigvXC54bHN4JC9pLnRlc3QoZmlsZS5uYW1lKXx8bmV3IFVpbnQ4QXJyYXkoYnVmLnNsaWNlKDAsMikpLmpvaW4oKT09PSc4MCw3NScpewog',
'ICAgdHJ5e3RjU2hlZXRzPXhsc3hTaGVldHMoYXdhaXQgdW56aXAoYnVmKSl9Y2F0Y2goZSl7dG9hc3QoJ9iq2LnYsNixINmC2LHYp9ih2Kkg2YXZhNmBIEV4',
'Y2VsLiDYp9mG2LPYrtmKINin2YTYrNiv2YjZhCDZiNin2YTYtdmC2YrZh9iMINij2Ygg2KfYrdmB2LjZitmHIENTVicpO3JldHVybn0KICAgIGlmKCF0Y1No',
'ZWV0cy5sZW5ndGgpe3RvYXN0KCfYp9mE2YXZhNmBINmF2YHZitmH2YjYtCDYqNmK2KfZhtin2KonKTtyZXR1cm59CiAgICBpZih0Y1NoZWV0cy5sZW5ndGg+',
'MSl7JCgnI3RjU2hlZXRCb3gnKS5pbm5lckhUTUw9YDxzZWxlY3QgaWQ9InRjU2hlZXRTZWwiIHN0eWxlPSJ3aWR0aDphdXRvIj4ke3RjU2hlZXRzLm1hcCgo',
'cyxpKT0+YDxvcHRpb24gdmFsdWU9IiR7aX0iPiR7ZXNjKHMubmFtZSl9ICgke3Mucm93cy5sZW5ndGh9INi12YEpPC9vcHRpb24+YCkuam9pbignJyl9PC9z',
'ZWxlY3Q+YDtjb25zdCBiZXN0PXRjU2hlZXRzLmZpbmRJbmRleChzPT5zLnJvd3Muc2xpY2UoMCwxMikuc29tZShyPT5yLnNvbWUoYz0+WydpZCZjb2xvcics',
'Li4uVENILml0ZW1dLmluY2x1ZGVzKFN0cmluZyhjKS50cmltKCkudG9Mb3dlckNhc2UoKSkpKSk7aWYoYmVzdD49MCkkKCcjdGNTaGVldFNlbCcpLnZhbHVl',
'PWJlc3Q7dGNQaWNrU2hlZXQoKyQoJyN0Y1NoZWV0U2VsJykudmFsdWUpfQogICAgZWxzZSB0Y1BpY2tTaGVldCgwKTtyZXR1cm59CiAgbGV0IHQ7dHJ5e3Q9',
'bmV3IFRleHREZWNvZGVyKCd1dGYtOCcse2ZhdGFsOnRydWV9KS5kZWNvZGUoYnVmKX1jYXRjaChlKXt0PW5ldyBUZXh0RGVjb2Rlcignd2luZG93cy0xMjU2',
'JykuZGVjb2RlKGJ1Zil9CiAgJCgnI3RjVGV4dCcpLnZhbHVlPXQ7dGNQcmV2aWV3KCl9Ci8qIC0tLS0gcmVwb3J0cyAtLS0tICovCmNvbnN0IHRjSnBnPXU9',
'PnFyQ2FudmFzKHRjUGF5KHUpLDIyMCkudG9EYXRhVVJMKCdpbWFnZS9qcGVnJywuOTIpOwpjb25zdCB0Y0xpc3Q9KCk9PnRjVW5pdHMoKS5maWx0ZXIodT0+',
'dGNNYXRjaCh1LHVpLnRxKSk7CmZ1bmN0aW9uIHRjUmVwb3J0KGtpbmQsbGlzdCl7CiAgY29uc3QgTD1saXN0fHx0Y0xpc3QoKTsKICBpZihraW5kPT09J2xh',
'YmVscycpcmV0dXJue3RpdGxlOifZhdmE2LXZgtin2KogUVIg2YTZhNi52K/YqScsc3ViOnRvZGF5KCkrJyDCtyAnK0wubGVuZ3RoKycg2YXZhNi12YInLHNl',
'Y3Rpb25zOlt7aDon2YXZhNi12YLYp9iqJyxoZWFkczpbJ1FSJywn2KfZhNmD2YjYrycsJ9in2YTYtdmG2YEnLCfYp9mE2LfZgtmFIC8g2KfZhNmG2YjYuScs',
'J9i52K/YryDYp9mE2YLYt9i5J10scm93czpMLm1hcCh1PT5be2ltZzp0Y0pwZyh1KX0sdS5ubyx1Lml0ZW0sdS5tb2RlbCx1LnBpZWNlc10pfV0sc2lnbjpb',
'XX07CiAgcmV0dXJue3RpdGxlOifYrNix2K8g2KfZhNi52K/YqScsc3ViOnRvZGF5KCkrJyDCtyAnK0wubGVuZ3RoKycg2YjYrdiv2KknLHNlY3Rpb25zOlt7',
'aDon2YLYp9im2YXYqSDYp9mE2KzYsdivJyxoZWFkczpbJ9mFJywn2KfZhNmD2YjYrycsJ9in2YTYtdmG2YEnLCfYp9mE2LfZgtmFIC8g2KfZhNmG2YjYuScs',
'J9in2YTZgti32LknLCfYp9mE2LnYr9ivJywn2KfZhNmF2YjZgti5Jywn2KfZhNiq2YjZgdixJywn2KfZhNi52K/YryDYp9mE2YHYudmE2YonLCfZhdmE2KfY',
'rdi42KfYqiDYp9mE2KzYsdivJ10scm93czpMLm1hcCgodSxpKT0+W2krMSx1Lm5vLHUuaXRlbSx1Lm1vZGVsLHUucGllY2VzLHUucXR5LHUubG9jLHRjT3V0',
'KHUpPyfZhdi5ICcrdGNPdXQodSkud2hvOifZhdiq2KfYrScsJycsJyddKX1dLHNpZ246WyfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfYp9mE2YXYsdin2KzY',
'uSddfTsKfQpmdW5jdGlvbiB0Y0ZvdW5kKHQpe2NvbnN0IG5vPVN0cmluZyh0KS50cmltKCkuc3BsaXQoJ3wnKS5wb3AoKS50cmltKCkudG9Mb3dlckNhc2Uo',
'KSx1PWV4dHJhLnRjYXQuZmluZCh4PT5TdHJpbmcoeC5ubykudG9Mb3dlckNhc2UoKT09PW5vKTtpZighdSl7dG9hc3QoJ9mE2Kcg2KrZiNis2K8g2LnYr9ip',
'INio2KfZhNmD2YjYryAnK25vLnNsaWNlKDAsMzApKTtyZXR1cm59c3RvcENhbSgpO25hdmlnYXRvci52aWJyYXRlPy4oODApO2lmKHZpZXchPT0ndGNhdCcp',
'e3ZpZXc9J3RjYXQnO3JlbmRlcigpfXRjVmlldyh1LmlkKX0KCi8qIC0tLS0tLS0tLS0gbGFiZWxzICYgZXhwb3J0IC0tLS0tLS0tLS0gKi8KZnVuY3Rpb24g',
'cXJDYW52YXModGV4dCxweCl7Y29uc3QgcT1xcmNvZGUoMCwnTScpO3EuYWRkRGF0YSh0ZXh0KTtxLm1ha2UoKTtjb25zdCBuPXEuZ2V0TW9kdWxlQ291bnQo',
'KSxtPW4rOCxzPU1hdGgubWF4KDEsTWF0aC5mbG9vcihweC9tKSksYz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMnKTtjLndpZHRoPWMuaGVpZ2h0',
'PW0qcztjb25zdCBnPWMuZ2V0Q29udGV4dCgnMmQnKTtnLmZpbGxTdHlsZT0nI2ZmZic7Zy5maWxsUmVjdCgwLDAsYy53aWR0aCxjLmhlaWdodCk7Zy5maWxs',
'U3R5bGU9JyMwMDAnO2ZvcihsZXQgcj0wO3I8bjtyKyspZm9yKGxldCBrPTA7azxuO2srKylpZihxLmlzRGFyayhyLGspKWcuZmlsbFJlY3QoKGsrNCkqcywo',
'cis0KSpzLHMscyk7cmV0dXJuIGN9CmNvbnN0IHBheWxvYWQ9aT0+J0JFTkJBTnxJVEVNfCcraS5pZDsKY29uc3QgbGFiZWxMaXN0PSgpPT5JVEVNUy5maWx0',
'ZXIoaT0+bWF0Y2goaSx1aS5scSkpOwpmdW5jdGlvbiBsYWJlbEdyaWQoKXtjb25zdCBMPWxhYmVsTGlzdCgpLHBnPXBhZ2VyKEwubGVuZ3RoLDI0KTtyZXR1',
'cm4gYDxkaXYgY2xhc3M9ImxhYmVscyI+JHtMLnNsaWNlKHVpLnBhZ2UqMjQsdWkucGFnZSoyNCsyNCkubWFwKGk9PmA8ZGl2IGNsYXNzPSJxciIgZGF0YS1p',
'ZD0iJHtlc2MoaS5pZCl9Ij48ZGl2IGRpcj0ibHRyIj48Yj4ke2VzYyhpLmNvZGUpfTwvYj48L2Rpdj48ZGl2IGRpcj0ibHRyIiBzdHlsZT0iZm9udC1zaXpl',
'OjExcHgiPiR7ZXNjKGkubmFtZSl9PC9kaXY+PGRpdiBkaXI9Imx0ciI+JHtlc2MoaS5pZCl9PC9kaXY+PC9kaXY+YCkuam9pbignJyl8fCfZhNinINiq2YjY',
'rNivINij2LXZhtin2YEg2YXYt9in2KjZgtipJ308L2Rpdj4ke3BnfWB9CmNvbnN0IGRyYXdRUj0oKT0+JCQoJy5xcicpLmZvckVhY2goZT0+ZS5wcmVwZW5k',
'KHFyQ2FudmFzKHBheWxvYWQoQllbZS5kYXRhc2V0LmlkXSksMjIwKSkpOwpWSUVXUy5sYWJlbHM9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNz',
'PSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEycHgiPjxsYWJlbD7YqNit2Ksg2KjYp9mE2YPZiNivINij2Ygg2KfZhNmI2LXZgSDYo9mIINin2YTZhdmI',
'2YLYuTxpbnB1dCBpZD0ibHEiIHZhbHVlPSIke2VzYyh1aS5scSl9Ij48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJzaGVldCI+',
'2K3Zgdi4INmF2YTYtdmC2KfYqiDYp9mE2LXZgdit2Kkg2YPYtdmI2LHYqTwvYnV0dG9uPjwvZGl2PjxwIGNsYXNzPSJtdXQiPtin2YTZhdmE2LXZgtin2Kog',
'2KjZhtmB2LMg2LXZiti62Kkg2KfZhNi02YrYqtiMINmB2KfZhNmF2YTYtdmC2KfYqiDYp9mE2YXYt9io2YjYudipINmC2KjZhCDZg9iv2Ycg2KrYtNiq2LrZ',
'hC48L3A+PGRpdiBpZD0ibGlzdCI+JHtsYWJlbEdyaWQoKX08L2Rpdj48L2Rpdj5gOwpBRlRFUi5sYWJlbHM9ZHJhd1FSOwphc3luYyBmdW5jdGlvbiBzYXZl',
'KGZpbGVuYW1lLGRhdGEpewogIGlmKGRsKXt0cnl7YXdhaXQgZGwuc2F2ZSh7ZmlsZW5hbWUsZGF0YX0pfWNhdGNoKGUpe2lmKGUuY29kZSE9PSdkZWNsaW5l',
'ZCcpdG9hc3QoJ9iq2LnYsNixINin2YTYrdmB2Lgg2YfZhtinJyl9cmV0dXJufQogIGlmKHdpbmRvdy5jbGF1ZGUpe3RvYXN0KCfYp9mE2K3Zgdi4INi62YrY',
'sSDZhdiq2KfYrSDZgdmKINmH2LDYpyDYp9mE2LnYsdi2Jyk7cmV0dXJufQogIGNvbnN0IGE9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnYScpO2EuaHJlZj1V',
'UkwuY3JlYXRlT2JqZWN0VVJMKGRhdGEpO2EuZG93bmxvYWQ9ZmlsZW5hbWU7YS5jbGljaygpOwp9CmZ1bmN0aW9uIHNoZWV0KCl7CiAgY29uc3QgTD1sYWJl',
'bExpc3QoKS5zbGljZSh1aS5wYWdlKjI0LHVpLnBhZ2UqMjQrMjQpO2lmKCFMLmxlbmd0aClyZXR1cm47CiAgY29uc3QgY29scz00LHc9MzAwLGg9MzYwLGM9',
'ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnY2FudmFzJyk7Yy53aWR0aD1jb2xzKnc7Yy5oZWlnaHQ9TWF0aC5jZWlsKEwubGVuZ3RoL2NvbHMpKmg7Y29uc3Qg',
'Zz1jLmdldENvbnRleHQoJzJkJyk7Zy5maWxsU3R5bGU9JyNmZmYnO2cuZmlsbFJlY3QoMCwwLGMud2lkdGgsYy5oZWlnaHQpO2cudGV4dEFsaWduPSdjZW50',
'ZXInO2cuZGlyZWN0aW9uPSdsdHInOwogIEwuZm9yRWFjaCgoaSxrKT0+e2NvbnN0IHg9ayVjb2xzKncseT1NYXRoLmZsb29yKGsvY29scykqaCxxPXFyQ2Fu',
'dmFzKHBheWxvYWQoaSksMjUwKTtnLmRyYXdJbWFnZShxLHgrKHctcS53aWR0aCkvMix5KzgpO2cuZmlsbFN0eWxlPScjMDAwJztnLmZvbnQ9J2JvbGQgMjJw',
'eCBzYW5zLXNlcmlmJztnLmZpbGxUZXh0KGkuY29kZSx4K3cvMix5KzI4NSx3LTE2KTtnLmZvbnQ9JzE3cHggc2Fucy1zZXJpZic7Zy5maWxsVGV4dChpLm5h',
'bWUseCt3LzIseSszMTIsdy0xNik7Zy5maWxsVGV4dChpLmlkLHgrdy8yLHkrMzM4KTtnLnN0cm9rZVN0eWxlPScjYmJiJztnLnN0cm9rZVJlY3QoeCs0LHkr',
'NCx3LTgsaC04KX0pOwogIGMudG9CbG9iKGI9PnNhdmUoJ3FyLWxhYmVscy0nKyh1aS5wYWdlKzEpKycucG5nJyxiKSk7Cn0KZnVuY3Rpb24gY3N2KG5hbWUs',
'cm93cyl7Y29uc3QgcT12PT57bGV0IHM9U3RyaW5nKHY/PycnKTtpZih0eXBlb2YgdiE9PSdudW1iZXInJiYvXls9K1wtQF0vLnRlc3Qocykpcz0iJyIrczty',
'ZXR1cm4gJyInK3MucmVwbGFjZSgvIi9nLCciIicpKyciJ307c2F2ZShuYW1lLG5ldyBCbG9iKFsn77u/Jytyb3dzLm1hcChyPT5yLm1hcChxKS5qb2luKCcs',
'JykpLmpvaW4oJ1xyXG4nKV0se3R5cGU6J3RleHQvY3N2J30pKX0KCi8qIC0tLS0tLS0tLS0gcHJpbnRhYmxlIHJlcG9ydHMgLS0tLS0tLS0tLSAqLwpjb25z',
'dCBQVFlQRVM9e2ludjon2KzYsdivINi02YfYsdmKINmD2KfZhdmEOiDYp9mB2KrYqtin2K3ZiiDZiNmI2KfYsdivINmI2LXYp9iv2LEg2YjYrtiq2KfZhdmK',
'INmI2KrYp9mE2YEnLG1vdmVzOifYqtmC2LHZitixINit2LHZg9in2Kog2KfZhNi02YfYsScsbW9udGhseTon2YXZhNiu2LUg2KfZhNi02YfYsScsY3VzdG9k',
'eTon2KfYs9iq2YXYp9ix2Kkg2LnZh9iv2Kkg2LTYrti12YrYqScsc2hlZXQ6J9mI2LHZgtipINis2LHYryDZhNmE2KrYudio2KbYqScsc2Vzc2lvbjon2YbY',
'qtmK2KzYqSDYrNmE2LPYqSDYp9mE2KzYsdivJyxkaWZmOifZgdix2YjZgtin2Kog2KfZhNis2LHYryDYrtmE2KfZhCDYp9mE2LTZh9ixJ307CmNvbnN0IERB',
'VEVEPVsnaW52JywnbW9udGhseScsJ21vdmVzJywnZGlmZiddOwpjb25zdCBtb250aE5hbWU9eW09Pm5ldyBEYXRlKHltKyctMDFUMTI6MDAnKS50b0xvY2Fs',
'ZURhdGVTdHJpbmcoQkJMLmxhbmc9PT0nZW4nPydlbi1HQic6J2FyLUVHJyx7bW9udGg6J2xvbmcnLHllYXI6J251bWVyaWMnfSk7CmNvbnN0IG1vbnRoTGlz',
'dD0oKT0+Wy4uLm5ldyBTZXQobW92ZXMoKS5tYXAobT0+U3RyaW5nKG0uZGF0ZSkuc2xpY2UoMCw3KSkuY29uY2F0KHRvZGF5KCkuc2xpY2UoMCw3KSx1aS5w',
'TW9udGgpKV0uZmlsdGVyKHg9Pi9eXGR7NH0tXGR7Mn0kLy50ZXN0KHgpKS5zb3J0KCkucmV2ZXJzZSgpOwpjb25zdCBtdj0oKT0+bW92ZXMoKS5maWx0ZXIo',
'bT0+U3RyaW5nKG0uZGF0ZSkuc3RhcnRzV2l0aCh1aS5wTW9udGgpJiYoIXVpLnBXaHx8bS53aD09PXVpLnBXaCkpLnNvcnQoKGEsYik9PmEuZGF0ZS5sb2Nh',
'bGVDb21wYXJlKGIuZGF0ZSkpOwpjb25zdCBubT1pZD0+QllbaWRdPy5uYW1lfHxpZCxjZD1pZD0+QllbaWRdPy5jb2RlfHxpZDsKY29uc3QgYmFsQXQ9KGlk',
'LHcseW0pPT5UWC5yZWR1Y2UoKHMsdCk9PnQuaXRlbT09PWlkJiZ0LndoPT09dyYmU3RyaW5nKHQuZGF0ZSkuc2xpY2UoMCw3KT55bT9zLShUWVBFU1t0LnR5',
'cGVdPy5bMV18fDApKm51bSh0LnF0eSk6cyxhdihpZCx3KSk7CmNvbnN0IE1IRUFEPVsn2KfZhNiq2KfYsdmK2K4nLCfYp9mE2K3YsdmD2KknLCfYp9mE2YXY',
'rtiy2YYnLCfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZg9mF2YrYqScsJ9ix2YLZhSDYp9mE2KXYsNmGJywn2KfZhNmF2LPYqtmE2YUnLCfYp9mE',
'2YXZiNmC2LknXTsKY29uc3QgbXJvdz1tPT5bbS5kYXRlLHRuYW1lKG0udHlwZSksbS53aHx8J+KAlCcsY2QobS5pdGVtKSxubShtLml0ZW0pLGZtdChtLnF0',
'eSksbS5yZWZ8fCcnLG0ucmVjdnx8JycsbS5sb2N8fCcnXTsKZnVuY3Rpb24gYnVpbGRSZXBvcnQoKXsKICBjb25zdCB0PXVpLnBUeXBlLHdocz11aS5wV2g/',
'W3VpLnBXaF06V0gsUj17dGl0bGU6UFRZUEVTW3RdLHN1YjonJyxzZWN0aW9uczpbXSxzaWduOlsn2KPZhdmK2YYg2KfZhNmF2K7YstmGJywn2KfZhNmF2YfZ',
'htiv2LMg2KfZhNmF2LPYpNmI2YQnLCfZhdiv2YrYsSDYp9mE2YXYrtin2LLZhiddfTsKICBjb25zdCBkYXRlZD1EQVRFRC5pbmNsdWRlcyh0KTsKICBSLnN1',
'Yj0oZGF0ZWQ/J9i02YfYsSAnK21vbnRoTmFtZSh1aS5wTW9udGgpOifYqtin2LHZitiuICcrdG9kYXkoKSkrJyDCtyAnKyh1aS5wV2g/J9mF2K7YstmGICcr',
'dWkucFdoOifYp9mE2YXYrtiy2YbZitmGJyk7CiAgY29uc3QgaXRlbXM9SVRFTVMuZmlsdGVyKGk9PiEodD09PSdzaGVldCcmJnVpLnBMb2MpfHx3aHMuc29t',
'ZSh3PT5TdHJpbmcodz09PSdBQkVTTyc/aS5sb2NBOmkubG9jQikudG9Mb3dlckNhc2UoKS5pbmNsdWRlcyh1aS5wTG9jLnRvTG93ZXJDYXNlKCkpKSk7CiAg',
'aWYodD09PSdtb3ZlcycpUi5zZWN0aW9ucy5wdXNoKHtoOifYp9mE2K3YsdmD2KfYqiAoJyttdigpLmxlbmd0aCsnKScsaGVhZHM6TUhFQUQscm93czptdigp',
'Lm1hcChtcm93KX0pOwogIGlmKHQ9PT0nZGlmZicpUi5zZWN0aW9ucy5wdXNoKHtoOifYqtiz2YjZitin2Kog2KfZhNis2LHYrycsaGVhZHM6TUhFQUQscm93',
'czptdigpLmZpbHRlcihtPT5TdHJpbmcobS50eXBlKS5zdGFydHNXaXRoKCdTdG9jayBBZGp1c3RtZW50JykpLm1hcChtcm93KX0pOwogIGlmKHQ9PT0nc2hl',
'ZXQnKXtjb25zdCByb3dzPVtdO2Zvcihjb25zdCB3IG9mIHdocylmb3IoY29uc3QgaSBvZiBpdGVtcylyb3dzLnB1c2goW3Jvd3MubGVuZ3RoKzEsdyxjZChp',
'LmlkKSxpLm5hbWUsKHc9PT0nQUJFU08nP2kubG9jQTppLmxvY0IpfHwnJyxpLnVuaXQsLi4uKHVpLmJsaW5kP1tdOltmbXQoYXYoaS5pZCx3KSldKSwnJywn',
'JywnJ10pOwogICAgUi5zZWN0aW9ucy5wdXNoKHtoOifYp9mE2KPYtdmG2KfZgSAoJytyb3dzLmxlbmd0aCsnKScsaGVhZHM6WyfZhScsJ9in2YTZhdiu2LLZ',
'hicsJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2YjZgti5Jywn2KfZhNmI2K3Yr9ipJywuLi4odWkuYmxpbmQ/W106WyfYsdi12YrYryDYp9mE',
'2YbYuNin2YUnXSksJ9in2YTYudiv2K8g2KfZhNmB2LnZhNmKJywn2KfZhNmB2LHZgicsJ9mF2YTYp9it2LjYp9iqJ10scm93c30pO1Iuc2lnbj1bJ9in2YTZ',
'gtin2KbZhSDYqNin2YTYrNix2K8nLCfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfZhdiv2YrYsSDYp9mE2YXYrtin2LLZhiddfQogIGlmKHQ9PT0nc2Vzc2lv',
'bicpe2NvbnN0IHJvd3M9T2JqZWN0LmVudHJpZXModWkuZG9uZSkubWFwKChbayxkXSk9Pntjb25zdFtpZCx3XT1rLnNwbGl0KCd8Jyk7cmV0dXJuW3csY2Qo',
'aWQpLG5tKGlkKSxmbXQoZC5zeXMpLGZtdChkLmFjdCksZm10KGQuYWN0LWQuc3lzKSxkLmFjdD09PWQuc3lzPyfZhdi32KfYqNmCJzpkLmFjdD5kLnN5cz8n',
'2LLZitin2K/YqSc6J9i52KzYsiddfSkuZmlsdGVyKHI9PiF1aS5wV2h8fHJbMF09PT11aS5wV2gpOwogICAgUi5zdWI9J9iq2KfYsdmK2K4gJyt0b2RheSgp',
'O1Iuc2VjdGlvbnMucHVzaCh7aDon2KfZhNij2LXZhtin2YEg2KfZhNiq2Yog2KrZhSDYrNix2K/Zh9inICgnK3Jvd3MubGVuZ3RoKycpJyxoZWFkczpbJ9in',
'2YTZhdiu2LLZhicsJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmG2LjYp9mFJywn2KfZhNmB2LnZhNmKJywn2KfZhNmB2LHZgicsJ9in2YTZhtiq',
'2YrYrNipJ10scm93c30pO1Iuc2lnbj1bJ9in2YTZgtin2KbZhSDYqNin2YTYrNix2K8nLCfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfZhdiv2YrYsSDYp9mE',
'2YXYrtin2LLZhiddfQogIGlmKHQ9PT0naW52Jyl7CiAgICBjb25zdCB5bT11aS5wTW9udGg7CiAgICBpZih5bTwnMjAyNi0xMicpUi5zZWN0aW9ucy5wdXNo',
'KHtoOifYp9mE2KzYsdivINin2YTYtNmH2LHZiiDYp9mE2YPYp9mF2YQg2YrYqNiv2KMg2YXZhiDYr9mK2LPZhdio2LEgMjAyNiAo2LHYtdmK2K8g2KPZiNmE',
'INin2YTZhdiv2KkgMzAg2YbZiNmB2YXYqNixKS4g2KfYrtiq2LEg2K/Zitiz2YXYqNixINij2Ygg2KjYudiv2YcnLGhlYWRzOlsn4oCUJ10scm93czpbXX0p',
'OwogICAgZWxzZXsKICAgICAgY29uc3QgQT17fSxnPWs9PkFba118fChBW2tdPXtpbm46MCxvdXQ6MCxsYXRlcjowLGRtOjAsbGQ6MH0pOwogICAgICBmb3Io',
'Y29uc3QgeCBvZiBUWCl7Y29uc3QgbW89U3RyaW5nKHguZGF0ZSkuc2xpY2UoMCw3KSxhPWcoeC5pdGVtKyd8Jyt4LndoKSxlPShUWVBFU1t4LnR5cGVdPy5b',
'MV18fDApKm51bSh4LnF0eSkscT1udW0oeC5xdHkpOwogICAgICAgIGlmKG1vPnltKXthLmxhdGVyKz1lO2lmKHgudHlwZT09PSdEYW1hZ2VkIFJldHVybicp',
'YS5sZCs9cTtpZih4LnR5cGU9PT0nRGFtYWdlZCBEaXNwb3NhbCcpYS5sZC09cX0KICAgICAgICBlbHNlIGlmKG1vPT09eW0pe2U+MD9hLmlubis9ZTphLm91',
'dC09ZTtpZih4LnR5cGU9PT0nRGFtYWdlZCBSZXR1cm4nKWEuZG0rPXF9fQogICAgICBjb25zdCByb3dzPVtdLHRvdD1bMCwwLDAsMCwwLDBdOwogICAgICBm',
'b3IoY29uc3QgaSBvZiBpdGVtcylmb3IoY29uc3QgdyBvZiB3aHMpe2NvbnN0IHM9U1RbaS5pZCsnfCcrd10sYT1nKGkuaWQrJ3wnK3cpLGNsb3NlPXMuYXYt',
'YS5sYXRlcixvcGVuPWNsb3NlLWEuaW5uK2Eub3V0LGRFbmQ9cy5kYW0tYS5sZCx2PVtvcGVuLGEuaW5uLGEub3V0LGNsb3NlLGEuZG0sZEVuZF07CiAgICAg',
'ICAgaWYodWkucEFjdGl2ZSYmIXYuc29tZSh4PT54KSljb250aW51ZTt2LmZvckVhY2goKHgsayk9PnRvdFtrXSs9eCk7cm93cy5wdXNoKFtpLmNvZGUsaS5u',
'YW1lLGkudW5pdCx3LC4uLnYubWFwKGZtdCldKX0KICAgICAgcm93cy5wdXNoKFsnJywn2KfZhNil2KzZhdin2YTZiicsJycsJycsLi4udG90Lm1hcChmbXQp',
'XSk7CiAgICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2KfZhNis2LHYryDYp9mE2YPYp9mF2YQgKCcrKHJvd3MubGVuZ3RoLTEpKycg2KjZhtivKSDigJQg2KfZ',
'hNix2LXZitivINin2YTYp9mB2KrYqtin2K3ZiiDZiNin2YTYrtiq2KfZhdmKINmH2Ygg2KfZhNmF2KrYp9itINmB2YLYtyAo2KjYr9mI2YYg2KfZhNiq2KfZ',
'hNmBKScsaGVhZHM6WyfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZiNit2K/YqScsJ9in2YTZhdiu2LLZhicsJ9in2YTYsdi12YrYryDYp9mE2KfZ',
'gdiq2KrYp9it2YogKNio2K/ZiNmGINin2YTYqtin2YTZgSknLCfZiNin2LHYrycsJ9i12KfYr9ixJywn2KfZhNix2LXZitivINin2YTYrtiq2KfZhdmKJywn',
'2KrYp9mE2YEg2KfZhNi02YfYsScsJ9il2KzZhdin2YTZiiDYp9mE2KrYp9mE2YEg2KLYrtixINin2YTYtNmH2LEnXSxyb3dzfSk7CiAgICAgIFIuc2VjdGlv',
'bnMucHVzaCh7aDon2KfZhNi52YbYp9i12LEg2KfZhNiq2KfZhNmB2Kkg2K7ZhNin2YQg2KfZhNi02YfYsScsaGVhZHM6WyfYp9mE2KrYp9ix2YrYricsJ9in',
'2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2K7YstmGJywn2KfZhNmD2YXZitipJywn2KfZhNiz2YrYsdmK2KfZhCcsJ9ix2YLZhSDYp9mE2KXYsNmG',
'Jywn2KfZhNmF2YjZgti5J10scm93czptdigpLmZpbHRlcihtPT5tLnR5cGU9PT0nRGFtYWdlZCBSZXR1cm4nKS5tYXAobT0+W20uZGF0ZSxjZChtLml0ZW0p',
'LG5tKG0uaXRlbSksbS53aHx8J+KAlCcsZm10KG0ucXR5KSxtLnNlcmlhbHx8JycsbS5yZWZ8fCcnLG0ubG9jfHwnJ10pfSk7CiAgICB9CiAgICBSLnNpZ249',
'WyfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfYp9mE2YXZh9mG2K/YsyDYp9mE2YXYs9ik2YjZhCcsJ9mF2K/ZitixINin2YTZhdiu2KfYstmGJ107CiAgfQog',
'IGlmKHQ9PT0nY3VzdG9keScpewogICAgY29uc3Qgb3Blbj1leHRyYS50b29scy5maWx0ZXIoeD0+IXguYmFjayYmKCF1aS5wV2h8fHgud2g9PT11aS5wV2gp',
'JiYoIXVpLnBQZXJzb258fHgud2hvPT09dWkucFBlcnNvbikpLHBlb3BsZT1bLi4ubmV3IFNldChvcGVuLm1hcCh4PT54LndobykpXS5zb3J0KCk7CiAgICBS',
'LnN1Yj0n2KrYp9ix2YrYriAnK3RvZGF5KCk7Ui5zaWduPVtdOwogICAgZm9yKGNvbnN0IHAgb2YgcGVvcGxlKVIuc2VjdGlvbnMucHVzaCh7aDon2KfZhNi5',
'2YfYr9ipINin2YTYtNiu2LXZitipOiAnK3AscGI6dHJ1ZSxoZWFkczpbJ9mFJywn2YPZiNivINin2YTYo9iv2KfYqScsJ9in2YTYo9iv2KfYqSAvINin2YTY',
'rNmH2KfYsicsJ9in2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZiicsJ9in2YTZhdiu2LLZhicsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScsJ9mF2YjYudivINin',
'2YTYpdix2KzYp9i5Jywn2LHZgtmFINin2YTYpdiw2YYnXSxyb3dzOm9wZW4uZmlsdGVyKHg9Pngud2hvPT09cCkubWFwKCh4LGspPT5baysxLHguY29kZSx4',
'Lm5hbWUseC5zZXJpYWwseC53aCx4LmRhdGUseC5kdWV8fCcnLHgucmVmfHwnJ10pLHBsZWRnZTon2KPZgtixINij2YbYpyAnK3ArJyDYqNin2LPYqtmE2KfZ',
'hSDYp9mE2KPYr9mI2KfYqiDZiNin2YTZhdi52K/Yp9iqINin2YTZhdio2YrZhtipINij2LnZhNin2Ycg2KjYrdin2YTYqSDYs9mE2YrZhdip2Iwg2YjYo9iq',
'2LnZh9ivINio2KfZhNmF2K3Yp9mB2LjYqSDYudmE2YrZh9inINmI2KXYudin2K/YqtmH2Kcg2LnZhtivINin2YTYt9mE2Kgg2KPZiCDYudmG2K8g2KfZhtiq',
'2YfYp9ihINin2YTYudmF2YTYjCDZiNij2KrYrdmF2YQg2YXYs9ik2YjZhNmK2Kkg2YHZgtiv2YfYpyDYo9mIINiq2YTZgdmH2KcuJyxzaWduOlsn2KfZhNmF',
'2LPYqtmE2YU6ICcrcCwn2KPZhdmK2YYg2KfZhNmF2K7YstmGJywn2KfZhNmF2YfZhtiv2LMg2KfZhNmF2LPYpNmI2YQnXX0pOwogICAgaWYoIXBlb3BsZS5s',
'ZW5ndGgpUi5zZWN0aW9ucy5wdXNoKHtoOifZhNinINiq2YjYrNivINi52YfYryDZhdmB2KrZiNit2KknLGhlYWRzOlsn4oCUJ10scm93czpbXX0pOwogIH0K',
'ICBpZih0PT09J21vbnRobHknKXsKICAgIGNvbnN0IE09bXYoKSxzdW09KHcsdHlwZXMpPT5NLmZpbHRlcihtPT5tLndoPT09dyYmdHlwZXMuaW5jbHVkZXMo',
'bS50eXBlKSkucmVkdWNlKChzLG0pPT5zK251bShtLnF0eSksMCk7CiAgICBjb25zdCBsaW5lcz1bWyfYp9mE2LXYsdmBJyxbJ0lzc3VlJ11dLFsn2KfYs9iq',
'2YTYp9mFINio2LbYp9i52KknLFsnUmVjZWlwdCcsJ1NoaXBtZW50IFJlY2VpcHQnXV0sWyfYqtit2YjZitmEINi12KfYr9ixJyxbJ1RyYW5zZmVyIE91dCdd',
'XSxbJ9iq2K3ZiNmK2YQg2YjYp9ix2K8nLFsnVHJhbnNmZXIgSW4nXV0sWyfYpdix2KzYp9i5INiz2YTZitmFINmE2YTZhdiu2LLZhicsWydSZXR1cm4gdG8g',
'U3RvY2snXV0sWyfYpdix2KzYp9i5INiq2KfZhNmBJyxbJ0RhbWFnZWQgUmV0dXJuJ11dLFsn2KrYs9mI2YrYqSDYrNix2K8g2KjYp9mE2LLZitin2K/YqScs',
'WydTdG9jayBBZGp1c3RtZW50ICgrKSddXSxbJ9iq2LPZiNmK2Kkg2KzYsdivINio2KfZhNi52KzYsicsWydTdG9jayBBZGp1c3RtZW50ICgtKSddXV07CiAg',
'ICBSLnNlY3Rpb25zLnB1c2goe2g6J9mF2YTYrti1INin2YTYtNmH2LEgKNmD2YXZitin2KopJyxoZWFkczpbJ9in2YTYqNmK2KfZhicsLi4ud2hzLCfYp9mE',
'2KXYrNmF2KfZhNmKJ10scm93czpsaW5lcy5tYXAoKFtsLHR5XSk9Pntjb25zdCBxPXdocy5tYXAodz0+c3VtKHcsdHkpKTtyZXR1cm5bbCwuLi5xLm1hcChm',
'bXQpLGZtdChxLnJlZHVjZSgoYSxjKT0+YStjLDApKV19KX0pOwogICAgY29uc3QgdXNlZD17fTtNLmZpbHRlcihtPT5tLnR5cGU9PT0nSXNzdWUnKS5mb3JF',
'YWNoKG09PnVzZWRbbS5pdGVtXT0odXNlZFttLml0ZW1dfHwwKStudW0obS5xdHkpKTsKICAgIGNvbnN0IHRvcD1PYmplY3QuZW50cmllcyh1c2VkKS5zb3J0',
'KChhLGIpPT5iWzFdLWFbMV0pOwogICAgUi5zZWN0aW9ucy5wdXNoKHtoOifYo9mD2KvYsSDYp9mE2KPYtdmG2KfZgSDYtdix2YHZi9inJyxoZWFkczpbJ9in',
'2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2LXYsdmI2YEnLCfYp9mE2LHYtdmK2K8g2KfZhNit2KfZhNmKJywn2KfZhNit2KfZhNipINin2YTYrdin',
'2YTZitipJ10scm93czp0b3Auc2xpY2UoMCwxNSkubWFwKChbaWQscV0pPT57Y29uc3QgaT1CWVtpZF07cmV0dXJuW2NkKGlkKSxubShpZCksZm10KHEpLGk/',
'Zm10KGF2KGlkLHVpLnBXaCkpOicnLGk/U05BTUVbc3RhdHVzKGksdWkucFdoKV06JyddfSl9KTsKICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2KPYtdmG2KfZ',
'gSDYtdmP2LHZgdiqINiu2YTYp9mEINin2YTYtNmH2LEg2YjYsdi12YrYr9mH2Kcg2KfZhNit2KfZhNmKINmG2KfZgti1JyxoZWFkczpbJ9in2YTZg9mI2K8n',
'LCfYp9mE2YjYtdmBJywn2KfZhNix2LXZitivINin2YTYrdin2YTZiicsJ9in2YTYrdivINin2YTYo9iv2YbZiSddLHJvd3M6dG9wLmZpbHRlcigoW2lkXSk9',
'PkJZW2lkXSYmc3RhdHVzKEJZW2lkXSx1aS5wV2gpIT09J09LJykubWFwKChbaWRdKT0+W2NkKGlkKSxubShpZCksZm10KGF2KGlkLHVpLnBXaCkpLGZtdCht',
'aW5PZihCWVtpZF0pKV0pfSk7CiAgICBjb25zdCBwZW5kPVRYLmZpbHRlcih4PT5TdHJpbmcoeC5kYXRlKS5zdGFydHNXaXRoKHVpLnBNb250aCkmJighdWku',
'cFdofHx4LndoPT09dWkucFdoKSYmY2hlY2soeCkpOwogICAgUi5zZWN0aW9ucy5wdXNoKHtoOifYrdix2YPYp9iqINiq2K3Yqtin2Kwg2YXYsdin2KzYudip',
'JyxoZWFkczpbJ9in2YTYqtin2LHZitiuJywn2KfZhNit2LHZg9ipJywn2KfZhNmI2LXZgScsJ9ix2YLZhSDYp9mE2KXYsNmGJywn2KfZhNmF2YTYp9it2LjY',
'qSddLHJvd3M6cGVuZC5tYXAoeD0+W3guZGF0ZSx0bmFtZSh4LnR5cGUpLG5tKHguaXRlbSkseC5yZWZ8fCcnLGNoZWNrKHgpXSl9KTsKICAgIFIuc2VjdGlv',
'bnMucHVzaCh7aDon2LnZh9ivINin2YTYo9iv2YjYp9iqINin2YTZhdmB2KrZiNit2Kkg2K3Yp9mE2YrZi9inJyxoZWFkczpbJ9in2YTYo9iv2KfYqScsJ9in',
'2YTZhdiz2KrZhNmFJywn2KfZhNmF2K7YstmGJywn2KrYp9ix2YrYriDYp9mE2LXYsdmBJywn2YXZiNi52K8g2KfZhNil2LHYrNin2LknXSxyb3dzOmV4dHJh',
'LnRvb2xzLmZpbHRlcih4PT4heC5iYWNrJiYoIXVpLnBXaHx8eC53aD09PXVpLnBXaCkpLm1hcCh4PT5beC5uYW1lLHgud2hvLHgud2gseC5kYXRlLHguZHVl',
'fHwnJ10pfSk7CiAgfQogIHJldHVybiBSOwp9CmNvbnN0IHRibD0oaGVhZHMscm93cyk9PmA8dGFibGU+PHRoZWFkPjx0cj4ke2hlYWRzLm1hcChoPT5gPHRo',
'PiR7ZXNjKGgpfTwvdGg+YCkuam9pbignJyl9PC90cj48L3RoZWFkPjx0Ym9keT4ke3Jvd3MubWFwKHI9PmA8dHI+JHtyLm1hcChjPT5gPHRkPiR7YyYmdHlw',
'ZW9mIGM9PT0nb2JqZWN0Jz8oUEhSRS50ZXN0KGMuaW1nKT9gPGltZyBjbGFzcz0iY2kiIHNyYz0iJHtjLmltZ30iIGFsdD0iIj5gOicnKTpgPGJkaT4ke2Vz',
'YyhjKX08L2JkaT5gfTwvdGQ+YCkuam9pbignJyl9PC90cj5gKS5qb2luKCcnKXx8YDx0cj48dGQgY29sc3Bhbj0iJHtoZWFkcy5sZW5ndGh9Ij7ZhNinINiq',
'2YjYrNivINio2YrYp9mG2KfYqjwvdGQ+PC90cj5gfTwvdGJvZHk+PC90YWJsZT5gOwpjb25zdCBwYXBlcj1SPT5gPGRpdiBjbGFzcz0icGFwZXIiPjxkaXYg',
'Y2xhc3M9InBoIj48ZGl2PjxiIHN0eWxlPSJmb250LXNpemU6MThweCI+JHtlc2MoYnJhbmQuY29tcGFueSl9PC9iPjxkaXYgc3R5bGU9ImZvbnQtc2l6ZTox',
'NnB4Ij4ke2VzYyhSLnRpdGxlKX08L2Rpdj48ZGl2PiR7ZXNjKFIuc3ViKX08L2Rpdj48L2Rpdj4ke2JyYW5kLmxvZ28/YDxpbWcgc3JjPSIke2JyYW5kLmxv',
'Z299IiBhbHQ9IiI+YDonJ308L2Rpdj4ke1Iuc2VjdGlvbnMubWFwKHM9PmA8ZGl2IGNsYXNzPSJzZWMgJHtzLnBiPydwYic6Jyd9Ij48aDM+JHtlc2Mocy5o',
'KX08L2gzPiR7dGJsKHMuaGVhZHMscy5yb3dzKX0ke3MucGxlZGdlP2A8cD4ke2VzYyhzLnBsZWRnZSl9PC9wPmA6Jyd9JHtzLnNpZ24/YDxkaXYgY2xhc3M9',
'InNpZ24iPiR7cy5zaWduLm1hcCh4PT5gPGRpdj4ke2VzYyh4KX08L2Rpdj5gKS5qb2luKCcnKX08L2Rpdj5gOicnfTwvZGl2PmApLmpvaW4oJycpfSR7Ui5z',
'aWduLmxlbmd0aD9gPGRpdiBjbGFzcz0ic2lnbiI+JHtSLnNpZ24ubWFwKHM9PmA8ZGl2PiR7ZXNjKHMpfTwvZGl2PmApLmpvaW4oJycpfTwvZGl2PmA6Jyd9',
'PC9kaXY+YDsKVklFV1MucHJpbnQ9KCk9PnsKICBjb25zdCB0PXVpLnBUeXBlLGRhdGVkPURBVEVELmluY2x1ZGVzKHQpLGxvYz10PT09J3NoZWV0JyxwZW9w',
'bGU9Wy4uLm5ldyBTZXQoZXh0cmEudG9vbHMuZmlsdGVyKHg9PiF4LmJhY2spLm1hcCh4PT54LndobykpXS5zb3J0KCk7CiAgcmV0dXJuIGA8ZGl2IGNsYXNz',
'PSJjYXJkIGdyaWQiPjxkaXYgY2xhc3M9ImZvcm0iPjxsYWJlbD7ZhtmI2Lkg2KfZhNmI2LHZgtipPHNlbGVjdCBpZD0icFR5cGUiPiR7T2JqZWN0LmVudHJp',
'ZXMoUFRZUEVTKS5tYXAoKFtrLHZdKT0+YDxvcHRpb24gdmFsdWU9IiR7a30iICR7dD09PWs/J3NlbGVjdGVkJzonJ30+JHt2fTwvb3B0aW9uPmApLmpvaW4o',
'JycpfTwvc2VsZWN0PjwvbGFiZWw+JHtkYXRlZD9gPGxhYmVsPtin2YTYtNmH2LE8c2VsZWN0IGlkPSJwTW9udGgiPiR7bW9udGhMaXN0KCkubWFwKG09PmA8',
'b3B0aW9uIHZhbHVlPSIke219IiAke209PT11aS5wTW9udGg/J3NlbGVjdGVkJzonJ30+JHttb250aE5hbWUobSl9PC9vcHRpb24+YCkuam9pbignJyl9PC9z',
'ZWxlY3Q+PC9sYWJlbD5gOicnfTxsYWJlbD7Yp9mE2YXYrtiy2YYke3doU2VsKCdwV2gnLHVpLnBXaCx0cnVlKX08L2xhYmVsPiR7bG9jP2A8bGFiZWw+2KrY',
'tdmB2YrYqSDYqNin2YTZhdmI2YLYuTxpbnB1dCBpZD0icExvYyIgdmFsdWU9IiR7ZXNjKHVpLnBMb2MpfSIgcGxhY2Vob2xkZXI9IlNlY3Rpb24oRikiPjwv',
'bGFiZWw+YDonJ30ke3Q9PT0nY3VzdG9keSc/YDxsYWJlbD7Yp9mE2LTYrti1PHNlbGVjdCBpZD0icFBlcnNvbiI+PG9wdGlvbiB2YWx1ZT0iIj7Zg9mEINij',
'2LXYrdin2Kgg2KfZhNi52YfYr9ipPC9vcHRpb24+JHtwZW9wbGUubWFwKHA9PmA8b3B0aW9uICR7cD09PXVpLnBQZXJzb24/J3NlbGVjdGVkJzonJ30+JHtl',
'c2MocCl9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD5gOicnfTwvZGl2PgogICR7dD09PSdpbnYnP2A8bGFiZWwgc3R5bGU9Im1hcmdp',
'bi10b3A6OHB4Ij48aW5wdXQgdHlwZT0iY2hlY2tib3giIGlkPSJwQWN0aXZlIiBzdHlsZT0id2lkdGg6YXV0byIgJHt1aS5wQWN0aXZlPydjaGVja2VkJzon',
'J30+INin2YTYo9i12YbYp9mBINin2YTZhNmKINmE2YfYpyDYsdi12YrYryDYo9mIINit2LHZg9ipINmB2YLYtzwvbGFiZWw+YDonJ30KICAke3Q9PT0nc2hl',
'ZXQnP2A8bGFiZWwgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48aW5wdXQgdHlwZT0iY2hlY2tib3giIGlkPSJibGluZCIgc3R5bGU9IndpZHRoOmF1dG8iICR7',
'dWkuYmxpbmQ/J2NoZWNrZWQnOicnfT4g2KzYsdivINij2LnZhdmJICjZhdmGINi62YrYsSDZhdinINmK2LjZh9ixINix2LXZitivINin2YTZhti42KfZhSk8',
'L2xhYmVsPmA6Jyd9CiAgPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDoxMnB4Ij4ke3dpbmRvdy5jbGF1ZGU/Jyc6JzxidXR0b24gY2xhc3M9',
'ImJ0biBwcmkiIGRhdGEtYWN0PSJwcmludCI+2LfYqNin2LnYqSAvINit2YHYuCBQREY8L2J1dHRvbj4nfTxidXR0b24gY2xhc3M9ImJ0biAke3dpbmRvdy5j',
'bGF1ZGU/J3ByaSc6Jyd9IiBkYXRhLWFjdD0id29yZCI+2KrZhtiy2YrZhCBXb3JkPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY29w',
'eSI+2YbYs9iuINmE2YTYtdmC2Ycg2YHZiiBXb3JkPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0ieGxzIj7YqtmG2LLZitmEIEV4Y2Vs',
'IChDU1YpPC9idXR0b24+PC9kaXY+PC9kaXY+JHtwYXBlcihidWlsZFJlcG9ydCgpKX1gOwp9OwpmdW5jdGlvbiBjb3B5UmVwb3J0KCl7Y29uc3QgZWw9JCgn',
'I2RsZ1tvcGVuXSAucGFwZXInKXx8JCgnLnBhcGVyJykscj1kb2N1bWVudC5jcmVhdGVSYW5nZSgpO3Iuc2VsZWN0Tm9kZUNvbnRlbnRzKGVsKTtjb25zdCBz',
'PWdldFNlbGVjdGlvbigpO3MucmVtb3ZlQWxsUmFuZ2VzKCk7cy5hZGRSYW5nZShyKTtsZXQgb2s9ZmFsc2U7dHJ5e29rPWRvY3VtZW50LmV4ZWNDb21tYW5k',
'KCdjb3B5Jyl9Y2F0Y2goZSl7fXMucmVtb3ZlQWxsUmFuZ2VzKCk7dG9hc3Qob2s/J9iq2YUg2KfZhNmG2LPYri4g2KfZhNi12YLZhyDZgdmKIFdvcmQnOifY',
'qti52LDYsSDYp9mE2YbYs9iuLiDYrdiv2K8g2KfZhNis2K/ZiNmEINmI2KfZhtiz2K7ZhyDZitiv2YjZitmL2KcnKX0KZnVuY3Rpb24gZG9QcmludChSKXts',
'ZXQgcD0kKCcjcHJpbnQnKTtpZighcCl7cD1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdkaXYnKTtwLmlkPSdwcmludCc7ZG9jdW1lbnQuYm9keS5hcHBlbmRD',
'aGlsZChwKX1wLmlubmVySFRNTD1wYXBlcihSfHxidWlsZFJlcG9ydCgpKTtzZXRUaW1lb3V0KCgpPT53aW5kb3cucHJpbnQoKSwxNTApfQpmdW5jdGlvbiBk',
'b0Nzdigpe2NvbnN0IFI9YnVpbGRSZXBvcnQoKSxyb3dzPVtbYnJhbmQuY29tcGFueV0sW1IudGl0bGUsUi5zdWJdXTtmb3IoY29uc3QgcyBvZiBSLnNlY3Rp',
'b25zKXJvd3MucHVzaChbXSxbcy5oXSxzLmhlYWRzLC4uLnMucm93cyk7Y3N2KHVpLnBUeXBlKyctJyt1aS5wTW9udGgrJy5jc3YnLHJvd3MubWFwKHI9PnIu',
'bWFwKGM9PnR5cGVvZiBjIT09J3N0cmluZyc/YzovXi0/KFsxLTldXGR7MCwyfSgsXGR7M30pK3xbMS05XVxkKnwwKShcLlxkKyk/JC8udGVzdChjKT9OdW1i',
'ZXIoYy5yZXBsYWNlKC8sL2csJycpKTpCQkwudChjKSkpKX0KCi8qIGEgc21hbGwgLmRvY3ggd3JpdGVyOiBhIFpJUCB3aXRoIHN0b3JlZCBlbnRyaWVzICov',
'CmNvbnN0IENSQz1BcnJheS5mcm9tKHtsZW5ndGg6MjU2fSwoXyxuKT0+e2xldCBjPW47Zm9yKGxldCBrPTA7azw4O2srKyljPWMmMT8weEVEQjg4MzIwXihj',
'Pj4+MSk6Yz4+PjE7cmV0dXJuIGM+Pj4wfSk7CmZ1bmN0aW9uIHppcChmaWxlcyl7CiAgY29uc3QgZW5jPW5ldyBUZXh0RW5jb2RlcigpLHBhcnRzPVtdLGRp',
'cj1bXTtsZXQgb2ZmPTA7CiAgY29uc3QgdT0obixsZW4pPT5BcnJheS5mcm9tKHtsZW5ndGg6bGVufSwoXyxpKT0+KG4+Pj4oOCppKSkmMjU1KTsKICBmb3Io',
'Y29uc3RbbmFtZSxjb250ZW50XW9mIGZpbGVzKXsKICAgIGNvbnN0IG5iPWVuYy5lbmNvZGUobmFtZSksZGF0YT10eXBlb2YgY29udGVudD09PSdzdHJpbmcn',
'P2VuYy5lbmNvZGUoY29udGVudCk6Y29udGVudDtsZXQgYz1+MDtmb3IoY29uc3QgeCBvZiBkYXRhKWM9Q1JDWyhjXngpJjI1NV1eKGM+Pj44KTtjPX5jPj4+',
'MDsKICAgIGNvbnN0IGNvbW1vbj1bLi4udSgyMCwyKSwuLi51KDB4ODAwLDIpLC4uLnUoMCwyKSwuLi51KDAsMiksLi4udSgweDVCOTEsMiksLi4udShjLDQp',
'LC4uLnUoZGF0YS5sZW5ndGgsNCksLi4udShkYXRhLmxlbmd0aCw0KSwuLi51KG5iLmxlbmd0aCwyKSwuLi51KDAsMildOwogICAgY29uc3QgbG9jYWw9bmV3',
'IFVpbnQ4QXJyYXkoWy4uLnUoMHgwNDAzNGI1MCw0KSwuLi5jb21tb25dKTtwYXJ0cy5wdXNoKGxvY2FsLG5iLGRhdGEpOwogICAgZGlyLnB1c2gobmV3IFVp',
'bnQ4QXJyYXkoWy4uLnUoMHgwMjAxNGI1MCw0KSwuLi51KDIwLDIpLC4uLmNvbW1vbiwuLi51KDAsMiksLi4udSgwLDIpLC4uLnUoMCwyKSwuLi51KDAsNCks',
'Li4udShvZmYsNCldKSxuYik7CiAgICBvZmYrPWxvY2FsLmxlbmd0aCtuYi5sZW5ndGgrZGF0YS5sZW5ndGg7CiAgfQogIGNvbnN0IHNpemU9ZGlyLnJlZHVj',
'ZSgocyxhKT0+cythLmxlbmd0aCwwKTsKICByZXR1cm4gbmV3IEJsb2IoWy4uLnBhcnRzLC4uLmRpcixuZXcgVWludDhBcnJheShbLi4udSgweDA2MDU0YjUw',
'LDQpLC4uLnUoMCw0KSwuLi51KGZpbGVzLmxlbmd0aCwyKSwuLi51KGZpbGVzLmxlbmd0aCwyKSwuLi51KHNpemUsNCksLi4udShvZmYsNCksLi4udSgwLDIp',
'XSldLHt0eXBlOidhcHBsaWNhdGlvbi92bmQub3BlbnhtbGZvcm1hdHMtb2ZmaWNlZG9jdW1lbnQud29yZHByb2Nlc3NpbmdtbC5kb2N1bWVudCd9KTsKfQpj',
'b25zdCB4bWw9cz0+ZXNjKFN0cmluZyhzPz8nJykucmVwbGFjZSgvW1x4MDAtXHgwOFx4MEJceDBDXHgwRS1ceDFGXS9nLCcnKSk7CmFzeW5jIGZ1bmN0aW9u',
'IGRvV29yZChSMCxmbmFtZSl7CiAgY29uc3QgUj1SMHx8YnVpbGRSZXBvcnQoKSxlbj1CQkwubGFuZz09PSdlbicsYmlkaT1lbj8nJzonPHc6YmlkaS8+JzsK',
'ICBjb25zdCBydW49KHQsc3osYm9sZCk9Pnt0PUJCTC50KFN0cmluZyh0Pz8nJykpO2NvbnN0IGFyPS9bXHUwNjAwLVx1MDZGRl0vLnRlc3QodCk7cmV0dXJu',
'IGA8dzpyPjx3OnJQcj48dzpyRm9udHMgdzphc2NpaT0iQ2FsaWJyaSIgdzpoQW5zaT0iQ2FsaWJyaSIgdzpjcz0iQXJpYWwiLz4ke2JvbGQ/Jzx3OmIvPjx3',
'OmJDcy8+JzonJ308dzpzeiB3OnZhbD0iJHtzen0iLz48dzpzekNzIHc6dmFsPSIke3N6fSIvPiR7YXI/Jzx3OnJ0bC8+JzonJ308L3c6clByPjx3OnQgeG1s',
'OnNwYWNlPSJwcmVzZXJ2ZSI+JHt4bWwodCl9PC93OnQ+PC93OnI+YH07CiAgY29uc3QgcGFyYT0odCxzej0yMCxib2xkPWZhbHNlKT0+YDx3OnA+PHc6cFBy',
'PiR7YmlkaX08dzpzcGFjaW5nIHc6YWZ0ZXI9IjYwIi8+PC93OnBQcj4ke3J1bih0LHN6LGJvbGQpfTwvdzpwPmA7CiAgY29uc3QgYm9yZGVyPVsndG9wJywn',
'bGVmdCcsJ2JvdHRvbScsJ3JpZ2h0JywnaW5zaWRlSCcsJ2luc2lkZVYnXS5tYXAocz0+YDx3OiR7c30gdzp2YWw9InNpbmdsZSIgdzpzej0iNCIgdzpjb2xv',
'cj0iODA4MDgwIi8+YCkuam9pbignJyk7CiAgY29uc3QgSD0naHR0cDonKycvJysnL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL2RyYXdpbmdtbC8yMDA2',
'Lyc7CiAgY29uc3QgaW1ncz1bXTtmb3IoY29uc3QgcyBvZiBSLnNlY3Rpb25zKWZvcihjb25zdCByIG9mIHMucm93cylmb3IoY29uc3QgYyBvZiByKWlmKGMm',
'JnR5cGVvZiBjPT09J29iamVjdCcmJlBIUkUudGVzdChjLmltZykpe2NvbnN0IGltPW5ldyBJbWFnZSgpO2ltLnNyYz1jLmltZzthd2FpdCBpbS5kZWNvZGUo',
'KTtjLms9J3JJbWcnK2ltZ3MubGVuZ3RoO2Mudz1pbS53aWR0aDtjLmg9aW0uaGVpZ2h0O2MuYnl0ZXM9VWludDhBcnJheS5mcm9tKGF0b2IoYy5pbWcuc3Bs',
'aXQoJywnKVsxXSkseD0+eC5jaGFyQ29kZUF0KDApKTtpbWdzLnB1c2goYyl9CiAgY29uc3QgcGljPWM9PntsZXQgY3k9OTAwMDAwLGN4PU1hdGgucm91bmQo',
'Y3kqYy53L2MuaCk7aWYoY3g+MTUwMDAwMCl7Y3g9MTUwMDAwMDtjeT1NYXRoLnJvdW5kKGN4KmMuaC9jLncpfWNvbnN0IG49aW1ncy5pbmRleE9mKGMpO3Jl',
'dHVybiBgPHc6cD48dzpyPjx3OmRyYXdpbmc+PHdwOmlubGluZT48d3A6ZXh0ZW50IGN4PSIke2N4fSIgY3k9IiR7Y3l9Ii8+PHdwOmRvY1ByIGlkPSIke24r',
'MTB9IiBuYW1lPSJwJHtufSIvPjxhOmdyYXBoaWM+PGE6Z3JhcGhpY0RhdGEgdXJpPSIke0h9cGljdHVyZSI+PHBpYzpwaWM+PHBpYzpudlBpY1ByPjxwaWM6',
'Y052UHIgaWQ9IiR7bisxMH0iIG5hbWU9InAke259LmpwZyIvPjxwaWM6Y052UGljUHIvPjwvcGljOm52UGljUHI+PHBpYzpibGlwRmlsbD48YTpibGlwIHI6',
'ZW1iZWQ9IiR7Yy5rfSIvPjxhOnN0cmV0Y2g+PGE6ZmlsbFJlY3QvPjwvYTpzdHJldGNoPjwvcGljOmJsaXBGaWxsPjxwaWM6c3BQcj48YTp4ZnJtPjxhOm9m',
'ZiB4PSIwIiB5PSIwIi8+PGE6ZXh0IGN4PSIke2N4fSIgY3k9IiR7Y3l9Ii8+PC9hOnhmcm0+PGE6cHJzdEdlb20gcHJzdD0icmVjdCIvPjwvcGljOnNwUHI+',
'PC9waWM6cGljPjwvYTpncmFwaGljRGF0YT48L2E6Z3JhcGhpYz48L3dwOmlubGluZT48L3c6ZHJhd2luZz48L3c6cj48L3c6cD5gfTsKICBjb25zdCB0YWJs',
'ZT0oaGVhZHMscm93cyx0YWxsKT0+YDx3OnRibD48dzp0YmxQcj4ke2VuPycnOic8dzpiaWRpVmlzdWFsLz4nfTx3OnRibFcgdzp3PSI1MDAwIiB3OnR5cGU9',
'InBjdCIvPjx3OnRibEJvcmRlcnM+JHtib3JkZXJ9PC93OnRibEJvcmRlcnM+PC93OnRibFByPjx3OnRibEdyaWQ+JHtoZWFkcy5tYXAoKCk9PmA8dzpncmlk',
'Q29sIHc6dz0iJHtNYXRoLmZsb29yKDE1MDAwL2hlYWRzLmxlbmd0aCl9Ii8+YCkuam9pbignJyl9PC93OnRibEdyaWQ+JHtbaGVhZHMsLi4uKHJvd3MubGVu',
'Z3RoP3Jvd3M6W2hlYWRzLm1hcCgoXyxpKT0+aT8nJzon2YTYpyDYqtmI2KzYryDYqNmK2KfZhtin2KonKV0pXS5tYXAoKHIsaSk9PmA8dzp0cj4ke2k/KHRh',
'bGw/Jzx3OnRyUHI+PHc6dHJIZWlnaHQgdzp2YWw9IjExMDAiIHc6aFJ1bGU9ImF0TGVhc3QiLz48L3c6dHJQcj4nOicnKTonPHc6dHJQcj48dzp0YmxIZWFk',
'ZXIvPjwvdzp0clByPid9JHtyLm1hcChjPT5gPHc6dGM+PHc6dGNQcj4ke2k/Jyc6Jzx3OnNoZCB3OnZhbD0iY2xlYXIiIHc6ZmlsbD0iRTdFOUVFIi8+J308',
'L3c6dGNQcj4ke2MmJnR5cGVvZiBjPT09J29iamVjdCc/KGMuaz9waWMoYyk6Jzx3OnAvPicpOmA8dzpwPjx3OnBQcj4ke2JpZGl9PC93OnBQcj4ke3J1bihj',
'LDE2LCFpKX08L3c6cD5gfTwvdzp0Yz5gKS5qb2luKCcnKX08L3c6dHI+YCkuam9pbignJyl9PC93OnRibD5gOwogIGxldCBsb2dvPScnLGZpbGVzPVtdOwog',
'IGlmKGJyYW5kLmxvZ28pewogICAgY29uc3QgaW1nPW5ldyBJbWFnZSgpO2ltZy5zcmM9YnJhbmQubG9nbzthd2FpdCBpbWcuZGVjb2RlKCk7CiAgICBjb25z',
'dCBjeT02NDAwMDAsY3g9TWF0aC5taW4oMjQwMDAwMCxNYXRoLnJvdW5kKGN5KmltZy53aWR0aC9pbWcuaGVpZ2h0KSk7CiAgICBmaWxlcy5wdXNoKFsnd29y',
'ZC9tZWRpYS9sb2dvLnBuZycsVWludDhBcnJheS5mcm9tKGF0b2IoYnJhbmQubG9nby5zcGxpdCgnLCcpWzFdKSxjPT5jLmNoYXJDb2RlQXQoMCkpXSk7CiAg',
'ICBsb2dvPWA8dzpwPjx3OnI+PHc6ZHJhd2luZz48d3A6aW5saW5lPjx3cDpleHRlbnQgY3g9IiR7Y3h9IiBjeT0iJHtjeX0iLz48d3A6ZG9jUHIgaWQ9IjEi',
'IG5hbWU9ImxvZ28iLz48YTpncmFwaGljPjxhOmdyYXBoaWNEYXRhIHVyaT0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvZHJhd2luZ21s',
'LzIwMDYvcGljdHVyZSI+PHBpYzpwaWM+PHBpYzpudlBpY1ByPjxwaWM6Y052UHIgaWQ9IjEiIG5hbWU9ImxvZ28ucG5nIi8+PHBpYzpjTnZQaWNQci8+PC9w',
'aWM6bnZQaWNQcj48cGljOmJsaXBGaWxsPjxhOmJsaXAgcjplbWJlZD0ickxvZ28iLz48YTpzdHJldGNoPjxhOmZpbGxSZWN0Lz48L2E6c3RyZXRjaD48L3Bp',
'YzpibGlwRmlsbD48cGljOnNwUHI+PGE6eGZybT48YTpvZmYgeD0iMCIgeT0iMCIvPjxhOmV4dCBjeD0iJHtjeH0iIGN5PSIke2N5fSIvPjwvYTp4ZnJtPjxh',
'OnByc3RHZW9tIHByc3Q9InJlY3QiLz48L3BpYzpzcFByPjwvcGljOnBpYz48L2E6Z3JhcGhpY0RhdGE+PC9hOmdyYXBoaWM+PC93cDppbmxpbmU+PC93OmRy',
'YXdpbmc+PC93OnI+PC93OnA+YDsKICB9CiAgY29uc3QgYm9keT1sb2dvK3BhcmEoYnJhbmQuY29tcGFueSwzMix0cnVlKStwYXJhKFIudGl0bGUsMjgsdHJ1',
'ZSkrcGFyYShSLnN1YikrUi5zZWN0aW9ucy5tYXAoKHMsaSk9PihzLnBiJiZpPyc8dzpwPjx3OnI+PHc6YnIgdzp0eXBlPSJwYWdlIi8+PC93OnI+PC93OnA+',
'JzonJykrcGFyYShzLmgsMjIsdHJ1ZSkrdGFibGUocy5oZWFkcyxzLnJvd3MpKyhzLnBsZWRnZT9wYXJhKHMucGxlZGdlKTonJykrKHMuc2lnbj9wYXJhKCcn',
'KStwYXJhKCcnKSt0YWJsZShzLnNpZ24sW3Muc2lnbi5tYXAoKCk9PicgJyldLDEpOicnKSkuam9pbignJykrKFIuc2lnbi5sZW5ndGg/cGFyYSgnJykrcGFy',
'YSgnJykrdGFibGUoUi5zaWduLFtSLnNpZ24ubWFwKCgpPT4nICcpXSwxKTonJyk7CiAgY29uc3QgcmVscz0obGlzdCk9PmA8P3htbCB2ZXJzaW9uPSIxLjAi',
'IGVuY29kaW5nPSJVVEYtOCIgc3RhbmRhbG9uZT0ieWVzIj8+PFJlbGF0aW9uc2hpcHMgeG1sbnM9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMu',
'b3JnL3BhY2thZ2UvMjAwNi9yZWxhdGlvbnNoaXBzIj4ke2xpc3R9PC9SZWxhdGlvbnNoaXBzPmA7CiAgaW1ncy5mb3JFYWNoKGM9PmZpbGVzLnB1c2goWyd3',
'b3JkL21lZGlhLycrYy5rKycuanBnJyxjLmJ5dGVzXSkpOwogIGZpbGVzLnVuc2hpZnQoWydbQ29udGVudF9UeXBlc10ueG1sJywnPD94bWwgdmVyc2lvbj0i',
'MS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/PjxUeXBlcyB4bWxucz0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcv',
'cGFja2FnZS8yMDA2L2NvbnRlbnQtdHlwZXMiPjxEZWZhdWx0IEV4dGVuc2lvbj0icmVscyIgQ29udGVudFR5cGU9ImFwcGxpY2F0aW9uL3ZuZC5vcGVueG1s',
'Zm9ybWF0cy1wYWNrYWdlLnJlbGF0aW9uc2hpcHMreG1sIi8+PERlZmF1bHQgRXh0ZW5zaW9uPSJ4bWwiIENvbnRlbnRUeXBlPSJhcHBsaWNhdGlvbi94bWwi',
'Lz48RGVmYXVsdCBFeHRlbnNpb249InBuZyIgQ29udGVudFR5cGU9ImltYWdlL3BuZyIvPjxEZWZhdWx0IEV4dGVuc2lvbj0ianBnIiBDb250ZW50VHlwZT0i',
'aW1hZ2UvanBlZyIvPjxPdmVycmlkZSBQYXJ0TmFtZT0iL3dvcmQvZG9jdW1lbnQueG1sIiBDb250ZW50VHlwZT0iYXBwbGljYXRpb24vdm5kLm9wZW54bWxm',
'b3JtYXRzLW9mZmljZWRvY3VtZW50LndvcmRwcm9jZXNzaW5nbWwuZG9jdW1lbnQubWFpbit4bWwiLz48L1R5cGVzPiddLAogICAgWydfcmVscy8ucmVscycs',
'cmVscygnPFJlbGF0aW9uc2hpcCBJZD0icklkMSIgVHlwZT0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAw',
'Ni9yZWxhdGlvbnNoaXBzL29mZmljZURvY3VtZW50IiBUYXJnZXQ9IndvcmQvZG9jdW1lbnQueG1sIi8+JyldLAogICAgWyd3b3JkL19yZWxzL2RvY3VtZW50',
'LnhtbC5yZWxzJyxyZWxzKGltZ3MubWFwKGM9PmA8UmVsYXRpb25zaGlwIElkPSIke2Mua30iIFR5cGU9IiR7SH0uLi9vZmZpY2VEb2N1bWVudC8yMDA2L3Jl',
'bGF0aW9uc2hpcHMvaW1hZ2UiIFRhcmdldD0ibWVkaWEvJHtjLmt9LmpwZyIvPmApLmpvaW4oJycpKyhicmFuZC5sb2dvPyc8UmVsYXRpb25zaGlwIElkPSJy',
'TG9nbyIgVHlwZT0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNoaXBzL2ltYWdlIiBU',
'YXJnZXQ9Im1lZGlhL2xvZ28ucG5nIi8+JzonJykpIF0sCiAgICBbJ3dvcmQvZG9jdW1lbnQueG1sJyxgPD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0i',
'VVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pjx3OmRvY3VtZW50IHhtbG5zOnc9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL3dvcmRwcm9j',
'ZXNzaW5nbWwvMjAwNi9tYWluIiB4bWxuczpyPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9vZmZpY2VEb2N1bWVudC8yMDA2L3JlbGF0',
'aW9uc2hpcHMiIHhtbG5zOndwPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9kcmF3aW5nbWwvMjAwNi93b3JkcHJvY2Vzc2luZ0RyYXdp',
'bmciIHhtbG5zOmE9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL2RyYXdpbmdtbC8yMDA2L21haW4iIHhtbG5zOnBpYz0iaHR0cDpcL1wv',
'c2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvZHJhd2luZ21sLzIwMDYvcGljdHVyZSI+PHc6Ym9keT4ke2JvZHl9PHc6c2VjdFByPjx3OnBnU3ogdzp3PSIx',
'NjgzOCIgdzpoPSIxMTkwNiIgdzpvcmllbnQ9ImxhbmRzY2FwZSIvPjx3OnBnTWFyIHc6dG9wPSI3MjAiIHc6cmlnaHQ9IjcyMCIgdzpib3R0b209IjcyMCIg',
'dzpsZWZ0PSI3MjAiIHc6aGVhZGVyPSIzNjAiIHc6Zm9vdGVyPSIzNjAiIHc6Z3V0dGVyPSIwIi8+JHtiaWRpfTwvdzpzZWN0UHI+PC93OmJvZHk+PC93OmRv',
'Y3VtZW50PmBdKTsKICBzYXZlKGZuYW1lfHx1aS5wVHlwZSsnLScrKERBVEVELmluY2x1ZGVzKHVpLnBUeXBlKT91aS5wTW9udGg6dG9kYXkoKSkrJy5kb2N4',
'Jyx6aXAoZmlsZXMpKTsKfQoKLyogLS0tLS0tLS0tLSBjdXN0b2R5IGZvcm1zIChtdWx0aS1pdGVtLCB3aXRoIHBob3RvcyBhbmQgc2lnbmF0dXJlcykgLS0t',
'LS0tLS0tLSAqLwpjb25zdCBQSD17fSxQSFJFPS9eZGF0YTppbWFnZVwvanBlZztiYXNlNjQsW0EtWmEtejAtOStcLz1dKyQvOwphc3luYyBmdW5jdGlvbiBw',
'dXRQaG90byhpZCxkYXRhKXsKICBQSFtpZF09ZGF0YTsKICBpZihHUylyZXR1cm4gY2FsbCgnc2F2ZVBob3RvJyxbaWQsZGF0YV0pLnRoZW4oKCk9PnRydWUs',
'ZmFpbCk7CiAgaWYob25saW5lKXt0cnl7YXdhaXQgZGIuZG9jKCdjcGhvdG9zLycraWQpLnNldCh7ZDpkYXRhfSk7cmV0dXJuIHRydWV9Y2F0Y2goZSl7dG9h',
'c3QoJ9ix2YHYuSDYp9mE2LXZiNix2Kkg2YTZhSDZitiq2YUuINiq2KPZg9ivINmF2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE',
'2KrYudiv2YrZhCcpO3JldHVybiBmYWxzZX19CiAgdHJ5e2NvbnN0IG09SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItY3BoJyl8fCd7fScp',
'O21baWRdPWRhdGE7bG9jYWxTdG9yYWdlLnNldEl0ZW0oJ2JiLWNwaCcsSlNPTi5zdHJpbmdpZnkobSkpO3JldHVybiB0cnVlfWNhdGNoKGUpe3RvYXN0KCfZ',
'hdiz2KfYrdipINin2YTZhdiq2LXZgditINmF2YXYqtmE2KbYqdiMINin2YTYtdmI2LHYqSDZhNmFINiq2Y/YrdmB2LgnKTtyZXR1cm4gZmFsc2V9Cn0KYXN5',
'bmMgZnVuY3Rpb24gZ2V0UGhvdG8oaWQpewogIGlmKCFpZClyZXR1cm4nJztpZihQSFtpZF0pcmV0dXJuIFBIW2lkXTtsZXQgZD0nJzsKICB0cnl7aWYoR1Mp',
'ZD0oKGF3YWl0IGNhbGwoJ2dldFBob3RvcycsW1tpZF1dKSl8fHt9KVtpZF18fCcnO2Vsc2UgaWYob25saW5lKWQ9KGF3YWl0IGRiLmRvYygnY3Bob3Rvcy8n',
'K2lkKS5nZXQoKSkuZGF0YSgpPy5kfHwnJztlbHNlIGQ9SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItY3BoJyl8fCd7fScpW2lkXXx8Jyd9',
'Y2F0Y2goZSl7fQogIGlmKFBIUkUudGVzdChkKSYmZC5sZW5ndGg8PTYwMDAwKVBIW2lkXT1kO3JldHVybiBQSFtpZF18fCcnOwp9CmNvbnN0IHBob3RvU21h',
'bGw9ZmlsZT0+bmV3IFByb21pc2UoKG9rLG5vKT0+e2NvbnN0IGltZz1uZXcgSW1hZ2UoKSx1cmw9VVJMLmNyZWF0ZU9iamVjdFVSTChmaWxlKTsKICBpbWcu',
'b25sb2FkPSgpPT57bGV0IG1heD01MjAscT0uNzIsb3V0PScnO2ZvcihsZXQgbj0wO248ODtuKyspe2NvbnN0IGs9TWF0aC5taW4oMSxtYXgvTWF0aC5tYXgo',
'aW1nLndpZHRoLGltZy5oZWlnaHQpKSxjPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2NhbnZhcycpO2Mud2lkdGg9TWF0aC5tYXgoMSxpbWcud2lkdGgqa3ww',
'KTtjLmhlaWdodD1NYXRoLm1heCgxLGltZy5oZWlnaHQqa3wwKTtjb25zdCBnPWMuZ2V0Q29udGV4dCgnMmQnKTtnLmZpbGxTdHlsZT0nI2ZmZic7Zy5maWxs',
'UmVjdCgwLDAsYy53aWR0aCxjLmhlaWdodCk7Zy5kcmF3SW1hZ2UoaW1nLDAsMCxjLndpZHRoLGMuaGVpZ2h0KTtvdXQ9Yy50b0RhdGFVUkwoJ2ltYWdlL2pw',
'ZWcnLHEpO2lmKG91dC5sZW5ndGg8PTQ0MDAwKWJyZWFrO21heD1tYXgqLjg1fDA7cT1NYXRoLm1heCguNCxxLS4wNil9VVJMLnJldm9rZU9iamVjdFVSTCh1',
'cmwpO291dC5sZW5ndGg8PTQ4MDAwP29rKG91dCk6bm8oKX07CiAgaW1nLm9uZXJyb3I9KCk9PntVUkwucmV2b2tlT2JqZWN0VVJMKHVybCk7bm8oKX07aW1n',
'LnNyYz11cmx9KTsKbGV0IGNmPW51bGw7CmNvbnN0IGN1c3RObz0oKT0+J0NVLScrU3RyaW5nKE1hdGgubWF4KDAsLi4uZXh0cmEuY3VzdC5tYXAoYz0+cGFy',
'c2VJbnQoU3RyaW5nKGMubm8pLnJlcGxhY2UoL1xEL2csJycpKXx8MCkpKzEpLnBhZFN0YXJ0KDQsJzAnKTsKY29uc3QgY3VzdFN0YXRlPWM9Pntjb25zdCBu',
'PWMubGluZXMuZmlsdGVyKGw9PmwuYmFjaykubGVuZ3RoO3JldHVybiBuPT09MD8nb3Blbic6bj09PWMubGluZXMubGVuZ3RoPydiYWNrJzoncGFydCd9Owpj',
'b25zdCBDU1Q9e29wZW46WyfZgdmKINin2YTYudmH2K/YqScsJ3dhcm4nXSxwYXJ0Olsn2LHYrNi5INis2LLYoScsJ3dhcm4nXSxiYWNrOlsn2LHYrNi52Kog',
'2YPZhNmH2KcnLCdvayddfTsKVklFV1MuY3VzdD0oKT0+YDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206',
'MTBweDtqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbiI+PHNwYW4gY2xhc3M9Im11dCI+2LPZhtivINmI2KfYrdivINmF2YXZg9mGINmK2LbZhSDYo9i1',
'2YbYp9mBINmD2KrZitix2Iwg2YTZg9mEINi12YbZgSDYtdmI2LHYqdiMINmI2YrYqti32KjYuSDZhNmE2KrZiNmC2YrYuS48L3NwYW4+PGJ1dHRvbiBjbGFz',
'cz0iYnRuIHByaSIgZGF0YS1hY3Q9Im5ld2N1c3QiPisg2LPZhtivINi52YfYr9ipINis2K/ZitivPC9idXR0b24+PC9kaXY+JHt0YWJsZShbJ9ix2YLZhSDY',
'p9mE2LPZhtivJywn2KfZhNiq2KfYsdmK2K4nLCfYp9mE2YXYs9iq2YTZhScsJ9in2YTZhdmP2LPZhNmQ2ZHZhScsJ9i52K/YryDYp9mE2KjZhtmI2K8nLCfY',
'p9mE2K3Yp9mE2KknLCcnXSxbLi4uZXh0cmEuY3VzdF0uc29ydCgoYSxiKT0+U3RyaW5nKGIuZGF0ZSkubG9jYWxlQ29tcGFyZShhLmRhdGUpfHxTdHJpbmco',
'Yi5ubykubG9jYWxlQ29tcGFyZShhLm5vKSkubWFwKGM9Pntjb25zdCBzPWN1c3RTdGF0ZShjKTtyZXR1cm4gYDx0cj48dGQ+JHtlc2MoYy5ubyl9PC90ZD48',
'dGQ+JHtlc2MoYy5kYXRlKX08L3RkPjx0ZD4ke2VzYyhjLndobyl9PC90ZD48dGQ+JHtlc2MoYy5oYW5kKX08L3RkPjx0ZD4ke2MubGluZXMubGVuZ3RofTwv',
'dGQ+PHRkPjxzcGFuIGNsYXNzPSJwaWxsICR7Q1NUW3NdWzFdfSI+JHtDU1Rbc11bMF19PC9zcGFuPjwvdGQ+PHRkPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0',
'YS1jdmlldz0iJHtlc2MoYy5pZCl9Ij7Yudix2LYg2YjYt9io2KfYudipPC9idXR0b24+PC90ZD48L3RyPmB9KS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDY',
's9mG2K/Yp9iqINi52YfYr9ipINio2LnYrycpfTwvZGl2PmA7CmNvbnN0IGxpbmVIdG1sPShsLGkpPT5gPGRpdiBjbGFzcz0iY2FyZCIgc3R5bGU9Im1hcmdp',
'bjoxMHB4IDA7cGFkZGluZzoxMnB4Ij48ZGl2IGNsYXNzPSJmb3JtIj4ke2ZpZWxkKCduYW1lJywn2KfZhNij2K/Yp9ipIC8g2KfZhNi12YbZgScsbC5uYW1l',
'LCd0ZXh0JyxgcmVxdWlyZWQgZGF0YS1mPSJuYW1lIiBkYXRhLWk9IiR7aX0iYCl9JHtmaWVsZCgnY29kZScsJ9in2YTZg9mI2K8nLGwuY29kZSwndGV4dCcs',
'YGRhdGEtZj0iY29kZSIgZGF0YS1pPSIke2l9ImApfSR7ZmllbGQoJ3NlcmlhbCcsJ9in2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZiicsbC5zZXJpYWwsJ3Rl',
'eHQnLGBkYXRhLWY9InNlcmlhbCIgZGF0YS1pPSIke2l9ImApfSR7ZmllbGQoJ3F0eScsJ9in2YTZg9mF2YrYqScsbC5xdHksJ251bWJlcicsYG1pbj0iMC4w',
'MSIgc3RlcD0iYW55IiBkYXRhLWY9InF0eSIgZGF0YS1pPSIke2l9ImApfTxsYWJlbD7Yp9mE2K3Yp9mE2Kk8c2VsZWN0IGRhdGEtZj0iY29uZCIgZGF0YS1p',
'PSIke2l9Ij4ke0NPTkRTLm1hcChjPT5gPG9wdGlvbiAke2wuY29uZD09PWM/J3NlbGVjdGVkJzonJ30+JHtjfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2Vs',
'ZWN0PjwvbGFiZWw+PC9kaXY+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHg7YWxpZ24taXRlbXM6Y2VudGVyIj4ke1BIW2wucGhvdG9d',
'P2A8aW1nIHNyYz0iJHtQSFtsLnBob3RvXX0iIGFsdD0iIiBzdHlsZT0iaGVpZ2h0OjY0cHg7Ym9yZGVyLXJhZGl1czo4cHg7Ym9yZGVyOjFweCBzb2xpZCB2',
'YXIoLS1saW5lKSI+YDonPHNwYW4gY2xhc3M9Im11dCI+2YTYpyDYqtmI2KzYryDYtdmI2LHYqTwvc3Bhbj4nfTxsYWJlbCBjbGFzcz0iYnRuICR7UEhbbC5w',
'aG90b10/Jyc6J3ByaSd9IiBzdHlsZT0iZmxleDowIDAgYXV0bztmb250LXNpemU6MTNweCI+8J+TtyAke1BIW2wucGhvdG9dPyfYqti62YrZitixINin2YTY',
'tdmI2LHYqSc6J9i12YjZkdixINij2Ygg2KfYrtiq2LEg2LXZiNix2KknfTxpbnB1dCB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGNhcHR1cmU9ImVu',
'dmlyb25tZW50IiBoaWRkZW4gZGF0YS1waG90bz0iJHtpfSI+PC9sYWJlbD4ke2NmLmxpbmVzLmxlbmd0aD4xP2A8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xh',
'c3M9ImJ0biBiYWQiIGRhdGEtcm1saW5lPSIke2l9Ij7Yrdiw2YEg2KfZhNio2YbYrzwvYnV0dG9uPmA6Jyd9PC9kaXY+PC9kaXY+YDsKZnVuY3Rpb24gZHJh',
'd0NGKCl7CiAgY29uc3QgZWw9ZG9jdW1lbnQuYWN0aXZlRWxlbWVudDsKICAkKCcjZGxnJykuY2xhc3NOYW1lPSd3aWRlJzsKICAkKCcjZGxnJykuaW5uZXJI',
'VE1MPWA8Zm9ybSBpZD0iY3VzdEZvcm0iPjxoMj7Ys9mG2K8g2LnZh9iv2Kkg2KzYr9mK2K88L2gyPjxkaXYgY2xhc3M9ImZvcm0iPjxsYWJlbD7Yp9mE2YXY',
's9iq2YTZhTxpbnB1dCBkYXRhLWY9IndobyIgbGlzdD0icmN2IiB2YWx1ZT0iJHtlc2MoY2Yud2hvKX0iIHJlcXVpcmVkIGF1dG9jb21wbGV0ZT0ib2ZmIj48',
'L2xhYmVsPjxkYXRhbGlzdCBpZD0icmN2Ij4ke1suLi5uZXcgU2V0KFsuLi5CQVNFLnBlb3BsZS5maWx0ZXIocD0+cFszXT09PSdFbGVjdHJpY2FsIFRlYW0n',
'KS5tYXAocD0+cFsxXSksLi4uZXh0cmEuY3VzdC5tYXAoYz0+Yy53aG8pXSldLm1hcChuPT5gPG9wdGlvbiB2YWx1ZT0iJHtlc2Mobil9Ij5gKS5qb2luKCcn',
'KX08L2RhdGFsaXN0PiR7cGVyc29uKCdoYW5kJywn2KfZhNmF2Y/Ys9mE2ZDZkdmFJywnV2FyZWhvdXNlIFRlYW0nLGNmLmhhbmQpLnJlcGxhY2UoJzxzZWxl',
'Y3QgbmFtZT0iaGFuZCI+JywnPHNlbGVjdCBuYW1lPSJoYW5kIiBkYXRhLWY9ImhhbmQiPicpfSR7ZmllbGQoJ2RhdGUnLCfYp9mE2KrYp9ix2YrYricsY2Yu',
'ZGF0ZSwnZGF0ZScsJ3JlcXVpcmVkIGRhdGEtZj0iZGF0ZSInKX0ke2ZpZWxkKCdub3RlcycsJ9mF2YTYp9it2LjYp9iqJyxjZi5ub3RlcywndGV4dCcsJ2Rh',
'dGEtZj0ibm90ZXMiJyl9PC9kaXY+JHtjZi5saW5lcy5tYXAobGluZUh0bWwpLmpvaW4oJycpfTxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiB0eXBlPSJidXR0',
'b24iIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJhZGRsaW5lIj4rINil2LbYp9mB2Kkg2KjZhtivPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Z',
'gdi4INin2YTYs9mG2K88L2J1dHRvbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7YpdmE2LrYp9ihPC9idXR0',
'b24+PC9kaXY+PC9mb3JtPmA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsKfQphc3luYyBmdW5jdGlvbiB2aWV3Q3VzdChp',
'ZCl7CiAgY29uc3QgYz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWlkKTtpZighYylyZXR1cm47CiAgYXdhaXQgUHJvbWlzZS5hbGwoYy5saW5lcy5tYXAo',
'bD0+Z2V0UGhvdG8obC5waG90bykpKTsKICBjb25zdCBzPWN1c3RTdGF0ZShjKTsKICAkKCcjZGxnJykuY2xhc3NOYW1lPSd3aWRlJzsKICAkKCcjZGxnJyku',
'aW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbjttYXJnaW4tYm90dG9tOjhweCI+PGgyPiR7',
'ZXNjKGMubm8pfSA8c3BhbiBjbGFzcz0icGlsbCAke0NTVFtzXVsxXX0iPiR7Q1NUW3NdWzBdfTwvc3Bhbj48L2gyPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0',
'YS1hY3Q9ImNsb3NlIj7Ypdi62YTYp9mCPC9idXR0b24+PC9kaXY+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij4ke3dpbmRv',
'dy5jbGF1ZGU/Jyc6YDxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtY3ByaW50PSIke2VzYyhpZCl9Ij7Yt9io2KfYudipINmE2YTYqtmI2YLZiti5PC9i',
'dXR0b24+YH08YnV0dG9uIGNsYXNzPSJidG4gJHt3aW5kb3cuY2xhdWRlPydwcmknOicnfSIgZGF0YS1jd29yZD0iJHtlc2MoaWQpfSI+2KrZhtiy2YrZhCBX',
'b3JkPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWNjb3B5PSIxIj7Zhtiz2K4g2YTZhNi12YLZhyDZgdmKIFdvcmQ8L2J1dHRvbj48L2Rpdj4k',
'e3BhcGVyKGN1c3RSZXBvcnQoYykpfTxoMz7Yqtiz2KzZitmEINin2YTYpdix2KzYp9i5PC9oMz4ke3RhYmxlKFsn2KfZhNio2YbYrycsJ9in2YTYrdin2YTY',
'qScsJyddLGMubGluZXMubWFwKChsLGkpPT5gPHRyPjx0ZD48YmRpPiR7ZXNjKGwubmFtZSl9PC9iZGk+IDxzcGFuIGNsYXNzPSJtdXQiPiR7ZXNjKGwuc2Vy',
'aWFsKX08L3NwYW4+PC90ZD48dGQ+JHtsLmJhY2s/J9ix2KzYuSAnK2VzYyhsLmJhY2spOifZgdmKINin2YTYudmH2K/YqSd9PC90ZD48dGQ+JHtsLmJhY2s/',
'Jyc6YDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1jYmFjaz0iJHtlc2MoaWQpfXwke2l9Ij7Yqtiz2KzZitmEINin2YTYpdix2KzYp9i5PC9idXR0b24+YH08',
'L3RkPjwvdHI+YCkuam9pbignJykpfTxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6MTBweCI+PGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0',
'YS1jZGVsPSIke2VzYyhpZCl9Ij7Yrdiw2YEg2KfZhNiz2YbYrzwvYnV0dG9uPjwvZGl2PmA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93',
'TW9kYWwoKTsKfQpjb25zdCBjdXN0UmVwb3J0PWM9Pih7dGl0bGU6J9iz2YbYryDYqtiz2YTZitmFINi52YfYr9ipINi02K7YtdmK2KknLHN1Yjon2LHZgtmF',
'ICcrYy5ubysnIMK3ICcrYy5kYXRlLHNlY3Rpb25zOlsKICB7aDon2KjZitin2YbYp9iqINin2YTYs9mG2K8nLGhlYWRzOlsn2KfZhNmF2LPYqtmE2YUnLCfY',
'p9mE2YXZj9iz2YTZkNmR2YUnLCfYp9mE2KrYp9ix2YrYricsJ9ix2YLZhSDYp9mE2LPZhtivJywn2YXZhNin2K3YuNin2KonXSxyb3dzOltbYy53aG8sYy5o',
'YW5kLGMuZGF0ZSxjLm5vLGMubm90ZXN8fCcnXV19LAogIHtoOifYqNmG2YjYryDYp9mE2LnZh9iv2KknLGhlYWRzOlsn2YUnLCfYp9mE2KPYr9in2KkgLyDY',
'p9mE2LXZhtmBJywn2KfZhNmD2YjYrycsJ9in2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZiicsJ9in2YTZg9mF2YrYqScsJ9in2YTYrdin2YTYqScsJ9in2YTY',
'tdmI2LHYqSddLHJvd3M6Yy5saW5lcy5tYXAoKGwsaSk9PltpKzEsbC5uYW1lLGwuY29kZSxsLnNlcmlhbCxsLnF0eSxsLmNvbmQse2ltZzpQSFtsLnBob3Rv',
'XXx8Jyd9XSksCiAgIHBsZWRnZTon2KPZgtixINij2YbYpyAnK2Mud2hvKycg2KjYp9iz2KrZhNin2YUg2KfZhNij2K/ZiNin2Kog2YjYp9mE2YXYudiv2KfY',
'qiDYp9mE2YXYqNmK2YbYqSDYo9i52YTYp9mHINmI2LXZiNix2YfYpyDYp9mE2YXYsdmB2YLYqSDYqNit2KfZhNiq2YfYpyDYp9mE2YXZiNi22K3YqdiMINmI',
'2KPYqti52YfYryDYqNin2YTZhdit2KfZgdi42Kkg2LnZhNmK2YfYpyDZiNil2LnYp9iv2KrZh9inINi52YbYryDYp9mE2LfZhNioINij2Ygg2LnZhtivINin',
'2YbYqtmH2KfYoSDYp9mE2LnZhdmE2Iwg2YjYo9iq2K3ZhdmEINmF2LPYpNmI2YTZitipINmB2YLYr9mH2Kcg2KPZiCDYqtmE2YHZh9inLicsCiAgIHNpZ246',
'WyfYp9mE2YXYs9iq2YTZhTogJytjLndobysnIOKAlCDYp9mE2KrZiNmC2YrYuScsJ9in2YTZhdmP2LPZhNmQ2ZHZhTogJytjLmhhbmQrJyDigJQg2KfZhNiq',
'2YjZgtmK2LknLCfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnXX1dLHNpZ246W119KTsKYXN5bmMgZnVuY3Rpb24gc2F2ZUNGKGYsYnRuKXsKICBjb25zdCBMPWNm',
'LmxpbmVzLm1hcChsPT4oey4uLmwsbmFtZTpsLm5hbWUudHJpbSgpLHF0eTpudW0obC5xdHkpfHwxfSkpOwogIGlmKCFjZi53aG8udHJpbSgpKXJldHVybiB0',
'b2FzdCgn2KfZg9iq2Kgg2KfYs9mFINin2YTZhdiz2KrZhNmFJyk7aWYoIWNmLmhhbmQpcmV0dXJuIHRvYXN0KCfYp9iu2KrYsSDYp9mE2YXZj9iz2YTZkNmR',
'2YUnKTsKICBpZihMLnNvbWUobD0+IWwubmFtZSkpcmV0dXJuIHRvYXN0KCfYp9mD2KrYqCDYp9iz2YUg2YPZhCDYqNmG2K8nKTsKICBpZihMLnNvbWUobD0+',
'IWwucGhvdG8pKXJldHVybiB0b2FzdCgn2YTYp9iy2YUg2LXZiNix2Kkg2YTZg9mEINio2YbYrycpOwogIGJ0bi5kaXNhYmxlZD10cnVlO3VpLndobz1jZi5o',
'YW5kO2tlZXAoKTsKICBmb3IoY29uc3QgbCBvZiBMKWlmKGwuaXNuZXcmJiFhd2FpdCBwdXRQaG90byhsLnBob3RvLFBIW2wucGhvdG9dKSl7YnRuLmRpc2Fi',
'bGVkPWZhbHNlO3JldHVybn0KICBjb25zdCBkb2M9e25vOmN1c3RObygpLGRhdGU6Y2YuZGF0ZSx3aG86Y2Yud2hvLnRyaW0oKSxoYW5kOmNmLmhhbmQsbm90',
'ZXM6Y2Yubm90ZXMudHJpbSgpLGxpbmVzOkwubWFwKGw9Pih7bmFtZTpsLm5hbWUsY29kZTpsLmNvZGUudHJpbSgpLHNlcmlhbDpsLnNlcmlhbC50cmltKCks',
'cXR5OmwucXR5LGNvbmQ6bC5jb25kLHBob3RvOmwucGhvdG8sYmFjazonJ30pKSxhdDpEYXRlLm5vdygpfTsKICBpZihhd2FpdCB3cml0ZSgnY3VzdCcsdWlk',
'KCdjJyksZG9jKSl7JCgnI2RsZycpLmNsb3NlKCk7Y2Y9bnVsbDtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYrdmB2Lgg2KfZhNiz2YbYryAnK2RvYy5ubyl9ZWxz',
'ZSBidG4uZGlzYWJsZWQ9ZmFsc2U7Cn0KCi8qIC0tLS0tLS0tLS0gcHJldmlvdXMgeWVhcnMgLS0tLS0tLS0tLSAqLwpmdW5jdGlvbiBwYXJzZUNTVih0KXtj',
'b25zdCByb3dzPVtdO2xldCByPVtdLGM9JycscT1mYWxzZTt0PXQucmVwbGFjZSgvXlx1ZmVmZi8sJycpO2ZvcihsZXQgaT0wO2k8dC5sZW5ndGg7aSsrKXtj',
'b25zdCBjaD10W2ldO2lmKHEpe2lmKGNoPT09JyInKXtpZih0W2krMV09PT0nIicpe2MrPSciJztpKyt9ZWxzZSBxPWZhbHNlfWVsc2UgYys9Y2h9ZWxzZSBp',
'ZihjaD09PSciJylxPXRydWU7ZWxzZSBpZihjaD09PScsJ3x8Y2g9PT0nOyd8fGNoPT09J1x0Jyl7ci5wdXNoKGMpO2M9Jyd9ZWxzZSBpZihjaD09PSdcbid8',
'fGNoPT09J1xyJyl7aWYoY2g9PT0nXHInJiZ0W2krMV09PT0nXG4nKWkrKztyLnB1c2goYyk7Yz0nJztpZihyLnNvbWUoeD0+eCE9PScnKSlyb3dzLnB1c2go',
'cik7cj1bXX1lbHNlIGMrPWNofXIucHVzaChjKTtpZihyLnNvbWUoeD0+eCE9PScnKSlyb3dzLnB1c2gocik7cmV0dXJuIHJvd3N9CmNvbnN0IHBkYXRlPXY9',
'Pnt2PVN0cmluZyh2Pz8nJykudHJpbSgpO2xldCBtO2lmKC9eXGR7NH0tXGR7Mn0tXGR7Mn0vLnRlc3QodikpcmV0dXJuIHYuc2xpY2UoMCwxMCk7aWYobT12',
'Lm1hdGNoKC9eKFxkezEsMn0pW1wvXC0uXShcZHsxLDJ9KVtcL1wtLl0oXGR7NH0pLykpcmV0dXJuIG1bM10rJy0nK21bMl0ucGFkU3RhcnQoMiwnMCcpKyct',
'JyttWzFdLnBhZFN0YXJ0KDIsJzAnKTtpZigvXlxkezV9JC8udGVzdCh2KSlyZXR1cm4gbmV3IERhdGUoRGF0ZS5VVEMoMTg5OSwxMSwzMCkrdio4NjRlNSku',
'dG9JU09TdHJpbmcoKS5zbGljZSgwLDEwKTtyZXR1cm4nJ307CmFzeW5jIGZ1bmN0aW9uIHBlcnNpc3RQYXN0KCl7CiAgaWYoIW9ubGluZSl7dHJ5e2xvY2Fs',
'U3RvcmFnZS5zZXRJdGVtKCdiYi1wYXN0JyxKU09OLnN0cmluZ2lmeShwYXN0RG9jcykpO3JldHVybiB0cnVlfWNhdGNoKGUpe3RvYXN0KCfZhdiz2KfYrdip',
'INin2YTZhdiq2LXZgditINmF2YXYqtmE2KbYqdiMINin2YTYs9mG2Kkg2YTZhSDYqtmP2K3Zgdi4Jyk7cmV0dXJuIGZhbHNlfX1yZXR1cm4gdHJ1ZX0KYXN5',
'bmMgZnVuY3Rpb24gaW1wb3J0UGFzdChmaWxlKXsKICBpZihHUylyZXR1cm4gdG9hc3QoJ9mB2Yog2YjYtti5INin2YTYtNmK2Ko6INij2LbZgSDYqtin2Kgg',
'SGlzdG9yeV8yMDI1INio2YbZgdizINiq2LHYqtmK2Kgg2KPYudmF2K/YqSBIaXN0b3J5XzIwMjYg2YjZh9mK2LjZh9ixINiq2YTZgtin2KbZitmL2KcnKTsK',
'ICBjb25zdCByb3dzPXBhcnNlQ1NWKGF3YWl0IGZpbGUudGV4dCgpKTtpZihyb3dzLmxlbmd0aDwyKXJldHVybiB0b2FzdCgn2KfZhNmF2YTZgSDZgdin2LbZ',
'iicpOwogIGNvbnN0IEg9cm93c1swXS5tYXAoeD0+eC50b0xvd2VyQ2FzZSgpLnRyaW0oKSksaXg9cmU9PkguZmluZEluZGV4KGg9PnJlLnRlc3QoaCkpOwog',
'IGNvbnN0IGM9e3doOml4KC93YXJlaG91c2V82KfZhNmF2K7YstmGLyksZGF0ZTppeCgvZGF0ZXzYp9mE2KrYp9ix2YrYri8pLHR5cGU6aXgoL2V2ZW50fHR5',
'cGV82KfZhNit2LHZg9ipfNmG2YjYuS8pLGl0ZW06aXgoL2l0ZW0gaWR82LHZgtmFINin2YTYqti52LHZitmBLyk+PTA/aXgoL2l0ZW0gaWR82LHZgtmFINin',
'2YTYqti52LHZitmBLyk6aXgoL2l0ZW0gY29kZXzZg9mI2K98XmlkJHzYp9mE2LXZhtmBLykscXR5Oml4KC9xdHl8cXVhbnRpdHl82KfZhNmD2YXZitipLyks',
'cmVmOml4KC9yZWZ82KfZhNil2LDZhi8pLGxvYzppeCgvbG9jYXRpb2582KfZhNmF2YjZgti5Lyksc2VyaWFsOml4KC9zZXJpYWx82KfZhNiz2YrYsdmK2KfZ',
'hHzYp9mE2KrYs9mE2LPZhNmKLyl9OwogIGlmKGMuZGF0ZTwwfHxjLml0ZW08MHx8Yy5xdHk8MHx8Yy50eXBlPDApcmV0dXJuIHRvYXN0KCfYp9mE2YXZhNmB',
'INmE2KfYstmFINmK2K3YqtmI2Yog2KPYudmF2K/YqTog2KfZhNiq2KfYsdmK2K4g2YjYp9mE2K3YsdmD2Kkg2YjYp9mE2LXZhtmBINmI2KfZhNmD2YXZitip',
'Jyk7CiAgY29uc3QgYnk9e307bGV0IHNraXBwZWQ9MDsKICBmb3IoY29uc3QgciBvZiByb3dzLnNsaWNlKDEpKXtjb25zdCBkPXBkYXRlKHJbYy5kYXRlXSks',
'cmF3PVN0cmluZyhyW2MuaXRlbV0/PycnKS50cmltKCkscT1udW0ocltjLnF0eV0pO2lmKCFkfHwhcmF3fHwhcSl7c2tpcHBlZCsrO2NvbnRpbnVlfQogICAg',
'Y29uc3QgeT1kLnNsaWNlKDAsNCk7aWYoeT49JzIwMjYnKXtza2lwcGVkKys7Y29udGludWV9CiAgICBjb25zdCBpdD1maW5kSXRlbShyYXcpLHRwPVN0cmlu',
'ZyhyW2MudHlwZV0/PycnKS50cmltKCksa2V5PU9iamVjdC5rZXlzKFRZUEVTKS5maW5kKGs9PmsudG9Mb3dlckNhc2UoKT09PXRwLnRvTG93ZXJDYXNlKCkp',
'fHx0cCxnPWs9PmNba10+PTA/U3RyaW5nKHJbY1trXV0/PycnKS50cmltKCk6Jyc7CiAgICAoYnlbeV18fChieVt5XT1bXSkpLnB1c2goW2coJ3doJykudG9V',
'cHBlckNhc2UoKSxkLGtleSxpdD9pdC5pZDpyYXcscSxnKCdyZWYnKSxnKCdsb2MnKSxnKCdzZXJpYWwnKV0pfQogIGNvbnN0IHllYXJzPU9iamVjdC5rZXlz',
'KGJ5KTtpZigheWVhcnMubGVuZ3RoKXJldHVybiB0b2FzdCgn2YXYpyDZgdmK2LQg2LXZgdmI2YEg2LXYp9mE2K3YqS4g2KfZhNiq2YjYp9ix2YrYriDZhNin',
'2LLZhSDYqtmD2YjZhiDZgtio2YQgMjAyNicrKHNraXBwZWQ/JyAo2KfYqtis2KfZh9mEICcrc2tpcHBlZCsnINi12YEpJzonJykpOwogIGNvbnN0IG9sZD1w',
'YXN0RG9jcy5maWx0ZXIoZD0+eWVhcnMuaW5jbHVkZXMoU3RyaW5nKGQueWVhcikpKSxuZXU9W107CiAgZm9yKGNvbnN0IHkgb2YgeWVhcnMpZm9yKGxldCBr',
'PTA7ayozMDA8YnlbeV0ubGVuZ3RoO2srKyluZXUucHVzaCh7aWQ6J3AnK3krJ18nK2sseWVhcjoreSxyb3dzOmJ5W3ldLnNsaWNlKGsqMzAwLGsqMzAwKzMw',
'MCl9KTsKICBpZihvbmxpbmUpe3RyeXtmb3IoY29uc3QgZCBvZiBvbGQpYXdhaXQgZGIuZG9jKCdwYXN0LycrZC5pZCkuZGVsZXRlKCk7Zm9yKGNvbnN0IGQg',
'b2YgbmV1KXtjb25zdCB4PXsuLi5kfTtkZWxldGUgeC5pZDthd2FpdCBkYi5kb2MoJ3Bhc3QvJytkLmlkKS5zZXQoeCl9fWNhdGNoKGUpe3JldHVybiB0b2Fz',
'dCgn2KfZhNit2YHYuCDZhNmFINmK2KrZhS4g2KrYo9mD2K8g2YXZhiDYp9mE2KfYqti12KfZhCDZiNmF2YYg2LXZhNin2K3ZitipINin2YTYqti52K/ZitmE',
'Jyl9fQogIHBhc3REb2NzPVsuLi5wYXN0RG9jcy5maWx0ZXIoZD0+IW9sZC5pbmNsdWRlcyhkKSksLi4ubmV1XTsKICBpZighYXdhaXQgcGVyc2lzdFBhc3Qo',
'KSlyZXR1cm47CiAgY29tcHV0ZSgpO3JlbmRlcigpO3RvYXN0KCfYqtmFINin2LPYqtmK2LHYp9ivICcreWVhcnMuam9pbign2IwgJykrKHNraXBwZWQ/JyAo',
'2KfYqtis2KfZh9mEICcrc2tpcHBlZCsnINi12YEg2LrZitixINi12KfZhNitKSc6JycpKTsKfQphc3luYyBmdW5jdGlvbiBkZWxQYXN0KHkpewogIGNvbnN0',
'IGRlbD1wYXN0RG9jcy5maWx0ZXIoZD0+U3RyaW5nKGQueWVhcik9PT1TdHJpbmcoeSkpOwogIGlmKG9ubGluZSl7dHJ5e2Zvcihjb25zdCBkIG9mIGRlbClh',
'd2FpdCBkYi5kb2MoJ3Bhc3QvJytkLmlkKS5kZWxldGUoKX1jYXRjaChlKXtyZXR1cm4gdG9hc3QoJ9in2YTYrdiw2YEg2YTZhSDZitiq2YUnKX19CiAgcGFz',
'dERvY3M9cGFzdERvY3MuZmlsdGVyKGQ9PiFkZWwuaW5jbHVkZXMoZCkpO2F3YWl0IHBlcnNpc3RQYXN0KCk7Y29tcHV0ZSgpO3JlbmRlcigpOwp9CmNvbnN0',
'IHBhc3RZZWFycz0oKT0+e2NvbnN0IG09e307UEFTVC5mb3JFYWNoKHg9Pntjb25zdCB5PVN0cmluZyh4LmRhdGUpLnNsaWNlKDAsNCk7bVt5XT0obVt5XXx8',
'MCkrMX0pO3JldHVybiBtfTsKCi8qIC0tLS0tLS0tLS0gY29tcGFueSBzZXR0aW5ncyAtLS0tLS0tLS0tICovCmFzeW5jIGZ1bmN0aW9uIHNhdmVCcmFuZChk',
'KXsKICBpZih3aW5kb3cuQkJVJiYhQkJVLmNhbignYWRtaW4nKSYmdHlwZW9mIGQudXNlcnM9PT0nc3RyaW5nJyYmIUJCVS5zZWxmUGluKGQudXNlcnMpKXJl',
'dHVybiBmYWxzZTsKICBjb25zdCBkb2M9e2NvbXBhbnk6ZC5jb21wYW55fHxERUZCUkFORC5jb21wYW55LHRpdGxlOmQudGl0bGV8fERFRkJSQU5ELnRpdGxl',
'LGxvZ286bG9nb09rKGQubG9nbykscHJlZnM6dHlwZW9mIGQucHJlZnM9PT0nc3RyaW5nJz9kLnByZWZzLnNsaWNlKDAsNDUwMDApOmJyYW5kLnByZWZzLHVz',
'ZXJzOnR5cGVvZiBkLnVzZXJzPT09J3N0cmluZyc/ZC51c2Vycy5zbGljZSgwLDQwMDAwKTpicmFuZC51c2Vyc307CiAgaWYoR1Mpe2NvbnN0IGc9ey4uLmRv',
'Y307aWYodHlwZW9mIGQudXNlcnMhPT0nc3RyaW5nJylkZWxldGUgZy51c2VycztpZih0eXBlb2YgZC5wcmVmcyE9PSdzdHJpbmcnKWRlbGV0ZSBnLnByZWZz',
'O3JldHVybiBzaGVldE9wKCdzYXZlQnJhbmQnLFtnXSl9CiAgaWYob25saW5lKXt0cnl7YXdhaXQgZGIuZG9jKCdzZXR0aW5ncy9icmFuZCcpLnNldChkb2Mp',
'O3NldEJyYW5kKGRvYyk7cmV0dXJuIHRydWV9Y2F0Y2goZSl7dG9hc3QoJ9in2YTYrdmB2Lgg2YTZhSDZitiq2YUuINiq2KPZg9ivINmF2YYg2KfZhNin2KrY',
'tdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE2KrYudiv2YrZhCcpO3JldHVybiBmYWxzZX19CiAgdHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1i',
'cmFuZCcsSlNPTi5zdHJpbmdpZnkoZG9jKSl9Y2F0Y2goZSl7dG9hc3QoJ9mF2LPYp9it2Kkg2KfZhNmF2KrYtdmB2K0g2YXZhdiq2YTYptip2Iwg2KfZhNiq',
'2LrZitmK2LEg2YTZhSDZitmP2K3Zgdi4Jyk7cmV0dXJuIGZhbHNlfQogIHNldEJyYW5kKGRvYyk7cmV0dXJuIHRydWU7Cn0KZnVuY3Rpb24gbG9hZExvZ28o',
'ZmlsZSl7CiAgY29uc3QgaW1nPW5ldyBJbWFnZSgpLHVybD1VUkwuY3JlYXRlT2JqZWN0VVJMKGZpbGUpOwogIGltZy5vbmxvYWQ9YXN5bmMoKT0+e2xldCBt',
'YXg9MzIwLG91dD0nJztkb3tjb25zdCBrPU1hdGgubWluKDEsbWF4L01hdGgubWF4KGltZy53aWR0aHx8bWF4LGltZy5oZWlnaHR8fG1heCkpLGM9ZG9jdW1l',
'bnQuY3JlYXRlRWxlbWVudCgnY2FudmFzJyk7Yy53aWR0aD1NYXRoLm1heCgxLChpbWcud2lkdGh8fG1heCkqa3wwKTtjLmhlaWdodD1NYXRoLm1heCgxLChp',
'bWcuaGVpZ2h0fHxtYXgpKmt8MCk7Yy5nZXRDb250ZXh0KCcyZCcpLmRyYXdJbWFnZShpbWcsMCwwLGMud2lkdGgsYy5oZWlnaHQpO291dD1jLnRvRGF0YVVS',
'TCgnaW1hZ2UvcG5nJyk7bWF4PW1heCouNzV8MH13aGlsZShvdXQubGVuZ3RoPjQ1MDAwJiZtYXg+NDApO1VSTC5yZXZva2VPYmplY3RVUkwodXJsKTsKICAg',
'IGNvbnN0IGY9JCgnI2JyYW5kRm9ybScpLHY9Zj9PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGYpKTpicmFuZDsKICAgIGlmKGF3YWl0IHNhdmVC',
'cmFuZCh7Y29tcGFueTp2LmNvbXBhbnksdGl0bGU6di50aXRsZSxsb2dvOm91dH0pKXtkaXJ0eT1mYWxzZTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYrdmB2Lgg',
'2KfZhNmE2YjYrNmIJyl9fTsKICBpbWcub25lcnJvcj0oKT0+dG9hc3QoJ9iq2LnYsNixINmB2KrYrSDYp9mE2LXZiNix2KknKTtpbWcuc3JjPXVybDsKfQpW',
'SUVXUy5zZXR0aW5ncz0oKT0+YCR7d2luZG93LkJCVT9CQlUuaHRtbCgpOicnfSR7d2luZG93LkJCUD9CQlAuaHRtbCgpOicnfTxkaXYgY2xhc3M9ImNhcmQi',
'IHN0eWxlPSJtYXgtd2lkdGg6NjQwcHg7bWFyZ2luLWJvdHRvbToxNHB4Ij48aDI+2KfZhNiz2YbZiNin2Kog2KfZhNiz2KfYqNmC2Kk8L2gyPjxwIGNsYXNz',
'PSJtdXQiPtiz2YbYqSAyMDI2INmF2K/Zhdis2KkuINiq2YLYr9ixINiq2LbZitmBINiz2YbZiNin2Kog2YLYqNmE2YfYpyDZhNiq2LjZh9ixINmB2Yog2KfZ',
'hNmE2YjYrdipINmI2KrZgtix2YrYsSDYp9mE2KfYs9iq2YfZhNin2YMg2YjYp9mE2LPYrNmEINmI2KrZgtin2LHZitixINin2YTYrdix2YPYp9iqLiR7R1M/',
'JyDZgdmKINmI2LbYuSDYp9mE2LTZitiqOiDYo9i22YEg2KrYp9ioIEhpc3RvcnlfMjAyNSDYqNmG2YHYsyDYqtix2KrZitioINij2LnZhdiv2KkgSGlzdG9y',
'eV8yMDI2Lic6Jyd9PC9wPjx1bCBjbGFzcz0ibGlzdCI+JHtPYmplY3QuZW50cmllcyhwYXN0WWVhcnMoKSkuc29ydCgpLm1hcCgoW3ksbl0pPT5gPGxpPjxz',
'cGFuPiR7eX06ICR7bn0g2K3YsdmD2Kk8L3NwYW4+JHtHUz8nJzpgPGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1kZWx5ZWFyPSIke3l9Ij7Yrdiw2YE8',
'L2J1dHRvbj5gfTwvbGk+YCkuam9pbignJyl8fCc8bGkgY2xhc3M9Im11dCI+2YTYpyDYqtmI2KzYryDYs9mG2YjYp9iqINiz2KfYqNmC2Kkg2KjYudivPC9s',
'aT4nfTwvdWw+JHtHUz8nJzonPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPjxsYWJlbCBjbGFzcz0iYnRuIHByaSIgc3R5bGU9ImZs',
'ZXg6MCAwIGF1dG87Y29sb3I6dmFyKC0tYWNjZmcpO2ZvbnQtc2l6ZToxNHB4Ij7Yp9iz2KrZitix2KfYryDYs9mG2Kkg2YXZhiDZhdmE2YEgQ1NWPGlucHV0',
'IGlkPSJwYXN0RmlsZSIgdHlwZT0iZmlsZSIgYWNjZXB0PSIuY3N2LHRleHQvY3N2IiBoaWRkZW4+PC9sYWJlbD48L2Rpdj48cCBjbGFzcz0ibXV0Ij7Yp9mE',
'2KPYudmF2K/YqSDYp9mE2YXYt9mE2YjYqNipOiBEYXRlINij2Ygg2KfZhNiq2KfYsdmK2K7YjCBFdmVudCDYo9mIIFR5cGXYjCBJdGVtIElEINij2YggSXRl',
'bSBDb2Rl2IwgUXR5LiDZiNin2K7YqtmK2KfYsdmKOiBXYXJlaG91c2Ug2YhSZWYg2YhMb2NhdGlvbiDZiFNlcmlhbC4g2KfZhNiz2YbZiNin2Kog2KfZhNiz',
'2KfYqNmC2Kkg2YTZhNmF2LnZhNmI2YXYp9iqINmI2KfZhNiq2YLYp9ix2YrYsSDZgdmC2Lcg2YjZhNinINiq2LrZitixINin2YTYo9ix2LXYr9ipLjwvcD4n',
'fTwvZGl2Pgo8ZGl2IGNsYXNzPSJjYXJkIiBzdHlsZT0ibWF4LXdpZHRoOjY0MHB4Ij48Zm9ybSBpZD0iYnJhbmRGb3JtIiBjbGFzcz0iZm9ybSI+JHtmaWVs',
'ZCgnY29tcGFueScsJ9in2LPZhSDYp9mE2LTYsdmD2KknLGJyYW5kLmNvbXBhbnksJ3RleHQnLCdyZXF1aXJlZCBtYXhsZW5ndGg9IjgwIicpfSR7ZmllbGQo',
'J3RpdGxlJywn2KfYs9mFINin2YTYqNix2YbYp9mF2KwnLGJyYW5kLnRpdGxlLCd0ZXh0JywncmVxdWlyZWQgbWF4bGVuZ3RoPSI0MCInKX08YnV0dG9uIGNs',
'YXNzPSJidG4gcHJpIj7YrdmB2Lg8L2J1dHRvbj48L2Zvcm0+PC9kaXY+CjxkaXYgY2xhc3M9ImNhcmQiIHN0eWxlPSJtYXgtd2lkdGg6NjQwcHg7bWFyZ2lu',
'LXRvcDoxNHB4Ij48aDI+2YTZiNis2Ygg2KfZhNi02LHZg9ipPC9oMj4ke2JyYW5kLmxvZ28/YDxwPjxpbWcgc3JjPSIke2JyYW5kLmxvZ299IiBhbHQ9Imxv',
'Z28iIHN0eWxlPSJtYXgtaGVpZ2h0OjExMHB4O2JhY2tncm91bmQ6I2ZmZjtwYWRkaW5nOjhweDtib3JkZXItcmFkaXVzOjEwcHgiPjwvcD5gOic8cCBjbGFz',
'cz0ibXV0Ij7ZhNmFINmK2KrZhSDYsdmB2Lkg2YTZiNis2Ygg2KjYudivLjwvcD4nfTxkaXYgY2xhc3M9InJvdyI+PGxhYmVsIGNsYXNzPSJidG4gcHJpIiBz',
'dHlsZT0iZmxleDowIDAgYXV0bztjb2xvcjp2YXIoLS1hY2NmZyk7Zm9udC1zaXplOjE0cHgiPtin2K7YqtmK2KfYsSDYtdmI2LHYqSDYp9mE2YTZiNis2Yg8',
'aW5wdXQgaWQ9ImxvZ29GaWxlIiB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGhpZGRlbj48L2xhYmVsPiR7YnJhbmQubG9nbz8nPGJ1dHRvbiBjbGFz',
'cz0iYnRuIGJhZCIgZGF0YS1hY3Q9Im5vbG9nbyI+2K3YsNmBINin2YTZhNmI2KzZiDwvYnV0dG9uPic6Jyd9PC9kaXY+PHAgY2xhc3M9Im11dCI+2KjZiti4',
'2YfYsSDZgdmKINin2YTZgtin2KbZhdipINmI2YHZiiDYp9mE2KrZgtin2LHZitixINin2YTZhdi32KjZiNi52Kkg2YjZhdmE2YEgV29yZC48L3A+PC9kaXY+',
'YDsKCi8qIC0tLS0tLS0tLS0gcGVyaW9kIGJhbGFuY2VzLCBmaWx0ZXJzIGFuZCByZWNvbmNpbGlhdGlvbiAtLS0tLS0tLS0tICovCmxldCBPUEVOX0RBVEU9',
'QkFTRS5vcGVuRGF0ZXx8JzIwMjYtMTEtMzAnOwpjb25zdCBhZGREYXlzPShkLG4pPT57Y29uc3QgeD1uZXcgRGF0ZShkKydUMTI6MDA6MDBaJyk7eC5zZXRV',
'VENEYXRlKHguZ2V0VVRDRGF0ZSgpK24pO3JldHVybiB4LnRvSVNPU3RyaW5nKCkuc2xpY2UoMCwxMCl9Owpjb25zdCBlZmZEYXRlPWQ9PntkPVN0cmluZyhk',
'fHwnJyk7cmV0dXJuIC9eXGR7NH0tXGR7Mn0tXGR7Mn0vLnRlc3QoZCk/ZC5zbGljZSgwLDEwKTovXlxkezR9LVxkezJ9JC8udGVzdChkKT9kKyctMDEnOicn',
'fTsKY29uc3QgU0lHTj10PT5UWVBFU1t0XT8uWzFdfHwwOwpjb25zdCBJTl9UPXsnUmVjZWlwdCc6J3JlYycsJ1NoaXBtZW50IFJlY2VpcHQnOidyZWMnLCdS',
'ZWxlYXNlIGZyb20gSW5zcGVjdGlvbic6J3JlYycsJ1JldHVybiBmcm9tIFJlcGFpcic6J3JlYycsJ1N0b2NrIEFkanVzdG1lbnQgKCspJzoncmVjJywnUmV0',
'dXJuIHRvIFN0b2NrJzoncmV0JywnVHJhbnNmZXIgSW4nOid4aW4nfTsKY29uc3QgT1VUX1Q9eydJc3N1ZSc6J2lzcycsJ1RyYW5zZmVyIE91dCc6J3hvdXQn',
'LCdTdG9jayBBZGp1c3RtZW50ICgtKSc6J2Fkaid9Owpjb25zdCBJTkZPX1Q9eydEYW1hZ2VkIFJldHVybic6J2RtZycsJ1JldHVybiBmb3IgSW5zcGVjdGlv',
'bic6J2luc3AnLCdSZXR1cm4gZm9yIFJlcGFpcic6J3JwcicsJ0RhbWFnZWQgRGlzcG9zYWwnOidkaXNwJ307CmxldCBza2lwcGVkRXY9W107CmZ1bmN0aW9u',
'IGFsbEV2ZW50cygpe2NvbnN0IG89W107c2tpcHBlZEV2PVtdO2NvbnN0IGFkZD0obSxzcmMpPT57Y29uc3Qgaz1tLml0ZW0rJ3wnK20ud2g7aWYoIVNUW2td',
'KXtza2lwcGVkRXYucHVzaChtKTtyZXR1cm59by5wdXNoKHtrLGlkOm0uaXRlbSx3aDptLndoLGQ6ZWZmRGF0ZShtLmRhdGUpfHwoc3JjPT09J3R4Jz9hZGRE',
'YXlzKE9QRU5fREFURSwxKTonJyksdW5kYXRlZDpzcmM9PT0ndHgnJiYhZWZmRGF0ZShtLmRhdGUpLHQ6bS50eXBlLHE6bnVtKG0ucXR5KSxzcmN9KX07VFgu',
'Zm9yRWFjaChtPT5hZGQobSwndHgnKSk7aGlzdC5mb3JFYWNoKG09PmFkZChtLCdoaXN0JykpO1BBU1QuZm9yRWFjaChtPT5hZGQobSwncGFzdCcpKTtyZXR1',
'cm4gb30KLyogZWZmZWN0IG9mIG9uZSBldmVudCBvbiB0aGUgYXZhaWxhYmxlIGJhbGFuY2UgYXQgdGhlIGVuZCBvZiBkYXkgZC4KICAgQmFsYW5jZSA9IHRo',
'ZSBwaHlzaWNhbCBjb3VudCBvbiBPUEVOX0RBVEUgKyBtb3ZlbWVudHMgZW50ZXJlZCBhZnRlciBpdDsgZWFybGllciBkYXRlcyBhcmUgZGVyaXZlZCBieSB1',
'bmRvaW5nIGFyY2hpdmVkIG1vdmVtZW50cy4gKi8KY29uc3QgZWZmZWN0PShlLGQpPT57Y29uc3Qgcz1TSUdOKGUudCk7aWYoIXMpcmV0dXJuIDA7CiAgaWYo',
'ZS5zcmM9PT0ndHgnKXJldHVybiAoZS5kP2UuZDw9ZDpkPj1PUEVOX0RBVEUpP3MqZS5xOjA7CiAgaWYoIWUuZHx8ZS5kPk9QRU5fREFURSlyZXR1cm4gMDty',
'ZXR1cm4gZDxPUEVOX0RBVEUmJmUuZD5kPy1zKmUucTowfTsKY29uc3QgaW5GbG93PShlLGZyb20sdG8pPT5lLmQmJmUuZD49ZnJvbSYmZS5kPD10byYmKGUu',
'c3JjPT09J3R4J3x8ZS5kPD1PUEVOX0RBVEUpOwpjb25zdCBvcGVuT2Y9KGlkLHcpPT57Y29uc3QgaXQ9QllbaWRdO3JldHVybiBudW0odz09PSdBQkVTTyc/',
'aXQub3BlbkE6aXQub3BlbkIpfTsKZnVuY3Rpb24gY2FsYyhmcm9tLHRvLHdoZixFKXsKICBFPUV8fGFsbEV2ZW50cygpO2NvbnN0IHA9YWRkRGF5cyhmcm9t',
'LC0xKSxSPW5ldyBNYXAoKTsKICBmb3IoY29uc3QgayBpbiBTVCl7aWYod2hmJiYhay5lbmRzV2l0aCgnfCcrd2hmKSljb250aW51ZTtjb25zdCBbaWQsd109',
'ay5zcGxpdCgnfCcpLE89b3Blbk9mKGlkLHcpO1Iuc2V0KGsse2ssaWQsd2g6dyxPLG9wZW46TyxjbG9zZTpPLHJlYzowLHJldDowLHhpbjowLGlzczowLHhv',
'dXQ6MCxhZGo6MCxkbWc6MCxpbnNwOjAscnByOjAsZGlzcDowfSl9CiAgZm9yKGNvbnN0IGUgb2YgRSl7Y29uc3Qgcj1SLmdldChlLmspO2lmKCFyKWNvbnRp',
'bnVlO3Iub3Blbis9ZWZmZWN0KGUscCk7ci5jbG9zZSs9ZWZmZWN0KGUsdG8pOwogICAgaWYoaW5GbG93KGUsZnJvbSx0bykpe2NvbnN0IGM9SU5fVFtlLnRd',
'fHxPVVRfVFtlLnRdfHxJTkZPX1RbZS50XTtpZihjKXJbY10rPWUucX19CiAgY29uc3Qgcm93cz1bLi4uUi52YWx1ZXMoKV0sVD17b3BlbjowLGNsb3NlOjAs',
'cmVjOjAscmV0OjAseGluOjAsaXNzOjAseG91dDowLGFkajowLGRtZzowLGluc3A6MCxycHI6MCxkaXNwOjB9OwogIGZvcihjb25zdCByIG9mIHJvd3Mpe3Iu',
'aW49ci5yZWMrci5yZXQrci54aW47ci5vdXQ9ci5pc3Mrci54b3V0K3IuYWRqO3IuYmFkPU1hdGguYWJzKHIub3BlbityLmluLXIub3V0LXIuY2xvc2UpPjFl',
'LTY7Zm9yKGNvbnN0IGsgaW4gVClUW2tdKz1yW2tdfQogIFQuaW49VC5yZWMrVC5yZXQrVC54aW47VC5vdXQ9VC5pc3MrVC54b3V0K1QuYWRqO3JldHVybiB7',
'cm93cyxULGZyb20sdG99Cn0KZnVuY3Rpb24gYnVja2V0cyhmcm9tLHRvLGdyYW4pe2NvbnN0IGI9W107CiAgaWYoZ3Jhbj09PSdkYXknKXtmb3IobGV0IGQ9',
'ZnJvbTtkPD10byYmYi5sZW5ndGg8NDAwO2Q9YWRkRGF5cyhkLDEpKWIucHVzaCh7ZjpkLHQ6ZCxsOmQuc2xpY2UoOCl9KX0KICBlbHNlIGlmKGdyYW49PT0n',
'bW9udGgnKXtsZXQgeT0rZnJvbS5zbGljZSgwLDQpLG09K2Zyb20uc2xpY2UoNSw3KTtmb3IoO2IubGVuZ3RoPDQwMDspe2NvbnN0IGY9eSsnLScrcGFkMiht',
'KSsnLTAxJyx0PXkrJy0nK3BhZDIobSkrJy0nK3BhZDIobGFzdERheSh5LG0pKTtpZihmPnRvKWJyZWFrO2IucHVzaCh7ZjpmPGZyb20/ZnJvbTpmLHQ6dD50',
'bz90bzp0LGw6eSsnLScrcGFkMihtKX0pO2lmKCsrbT4xMil7bT0xO3krK319fQogIGVsc2V7Zm9yKGxldCB5PStmcm9tLnNsaWNlKDAsNCk7eTw9K3RvLnNs',
'aWNlKDAsNCkmJmIubGVuZ3RoPDQwMDt5Kyspe2NvbnN0IGY9eSsnLTAxLTAxJyx0PXkrJy0xMi0zMSc7Yi5wdXNoKHtmOmY8ZnJvbT9mcm9tOmYsdDp0PnRv',
'P3RvOnQsbDpTdHJpbmcoeSl9KX19CiAgcmV0dXJuIGJ9CmZ1bmN0aW9uIHNlcmllcyhmcm9tLHRvLHdoZixncmFuLEUpewogIEU9RXx8YWxsRXZlbnRzKCk7',
'RT1FLmZpbHRlcihlPT4hd2hmfHxlLndoPT09d2hmKTtjb25zdCBCPWJ1Y2tldHMoZnJvbSx0byxncmFuKTsKICBsZXQgYmFzZT0wO2Zvcihjb25zdCBrIGlu',
'IFNUKXtpZih3aGYmJiFrLmVuZHNXaXRoKCd8Jyt3aGYpKWNvbnRpbnVlO2NvbnN0IFtpZCx3XT1rLnNwbGl0KCd8Jyk7YmFzZSs9b3Blbk9mKGlkLHcpfQog',
'IGNvbnN0IHA9YWRkRGF5cyhmcm9tLC0xKTtsZXQgb3Blbj1iYXNlO2Zvcihjb25zdCBlIG9mIEUpb3Blbis9ZWZmZWN0KGUscCk7CiAgY29uc3QgaW5pdD0o',
'KT0+KHtyZWM6MCxyZXQ6MCx4aW46MCxpc3M6MCx4b3V0OjAsYWRqOjAsZG1nOjAsaW5zcDowLHJwcjowLGRpc3A6MH0pO0IuZm9yRWFjaChiPT5PYmplY3Qu',
'YXNzaWduKGIsaW5pdCgpKSk7CiAgY29uc3QgaWR4PWQ9PmdyYW49PT0nZGF5Jz9NYXRoLnJvdW5kKChEYXRlLnBhcnNlKGQpLURhdGUucGFyc2UoZnJvbSkp',
'Lzg2NGU1KTpncmFuPT09J21vbnRoJz8oK2Quc2xpY2UoMCw0KS0rZnJvbS5zbGljZSgwLDQpKSoxMisoK2Quc2xpY2UoNSw3KS0rZnJvbS5zbGljZSg1LDcp',
'KTorZC5zbGljZSgwLDQpLStmcm9tLnNsaWNlKDAsNCk7CiAgZm9yKGNvbnN0IGUgb2YgRSl7aWYoIWluRmxvdyhlLGZyb20sdG8pKWNvbnRpbnVlO2NvbnN0',
'IGI9QltpZHgoZS5kKV07aWYoIWIpY29udGludWU7Y29uc3QgYz1JTl9UW2UudF18fE9VVF9UW2UudF18fElORk9fVFtlLnRdO2lmKGMpYltjXSs9ZS5xfQog',
'IGxldCBjdXI9b3Blbjtmb3IoY29uc3QgYiBvZiBCKXtiLm9wZW49Y3VyO2IuaW49Yi5yZWMrYi5yZXQrYi54aW47Yi5vdXQ9Yi5pc3MrYi54b3V0K2IuYWRq',
'O2IuY2xvc2U9Y3VyK2IuaW4tYi5vdXQ7Y3VyPWIuY2xvc2U7Yi5lc3Q9YWRkRGF5cyhiLmYsLTEpPE9QRU5fREFURX0KICBsZXQgZGlyZWN0PWJhc2U7Zm9y',
'KGNvbnN0IGUgb2YgRSlkaXJlY3QrPWVmZmVjdChlLHRvKTsKICByZXR1cm4ge0Isb3BlbixjbG9zZTpjdXIsZGlyZWN0fQp9Ci8qIC0tLS0gZmlsdGVyIHN0',
'YXRlIC0tLS0gKi8KdWkucGY9dWkucGZ8fHt5OnRvZGF5KCkuc2xpY2UoMCw0KSxtOicnLGZyb206JycsdG86JycsZ3JhbjonYXV0bycsYWxsOmZhbHNlfTsK',
'Y29uc3QgeWVhcnNMaXN0PSgpPT5bLi4ubmV3IFNldChhbGxFdmVudHMoKS5tYXAoZT0+ZS5kLnNsaWNlKDAsNCkpLmNvbmNhdCh0b2RheSgpLnNsaWNlKDAs',
'NCkpKV0uZmlsdGVyKEJvb2xlYW4pLnNvcnQoKS5yZXZlcnNlKCk7CmZ1bmN0aW9uIHBmUmFuZ2UoKXtjb25zdCBmPXVpLnBmOwogIGlmKGYuZnJvbSYmZi50',
'byYmZi5mcm9tPD1mLnRvKXJldHVybiB7ZnJvbTpmLmZyb20sdG86Zi50byxsYWJlbDpmLmZyb20rJyDihpIgJytmLnRvfTsKICBpZihmLnkmJmYubSl7Y29u',
'c3QgeT0rZi55LG09K2YubTtyZXR1cm4ge2Zyb206eSsnLScrcGFkMihtKSsnLTAxJyx0bzp5KyctJytwYWQyKG0pKyctJytwYWQyKGxhc3REYXkoeSxtKSks',
'bGFiZWw6eSsnLScrcGFkMihtKX19CiAgaWYoZi55KXJldHVybiB7ZnJvbTpmLnkrJy0wMS0wMScsdG86Zi55KyctMTItMzEnLGxhYmVsOmYueX07CiAgY29u',
'c3QgZHM9YWxsRXZlbnRzKCkubWFwKGU9PmUuZCkuZmlsdGVyKEJvb2xlYW4pLnNvcnQoKTtyZXR1cm4ge2Zyb206ZHNbMF18fHRvZGF5KCksdG86W2RzW2Rz',
'Lmxlbmd0aC0xXXx8dG9kYXkoKSx0b2RheSgpXS5zb3J0KCkucG9wKCksbGFiZWw6J9mD2YQg2KfZhNiz2YbZiNin2KonfX0KY29uc3QgZWZmR3Jhbj1yPT57',
'Y29uc3QgZz11aS5wZi5ncmFuO2NvbnN0IGRheXM9KERhdGUucGFyc2Uoci50byktRGF0ZS5wYXJzZShyLmZyb20pKS84NjRlNSsxO2lmKGc9PT0nZGF5Jyly',
'ZXR1cm4gZGF5cz4xMjA/J21vbnRoJzonZGF5JztpZihnPT09J21vbnRoJ3x8Zz09PSd5ZWFyJylyZXR1cm4gZztyZXR1cm4gZGF5czw9NjI/J2RheSc6ZGF5',
'czw9MTEwMD8nbW9udGgnOid5ZWFyJ307CmZ1bmN0aW9uIHBmQmFyKHdpdGhHcmFuKXtjb25zdCByPXBmUmFuZ2UoKSxmPXVpLnBmOwogIHJldHVybiBgPGRp',
'diBjbGFzcz0iY2FyZCBwZmJhciI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0iYWxpZ24taXRlbXM6ZW5kIj48bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDEyMHB4',
'Ij7Yp9mE2LPZhtipPHNlbGVjdCBkYXRhLXBmPSJ5Ij48b3B0aW9uIHZhbHVlPSIiPtmD2YQg2KfZhNiz2YbZiNin2Ko8L29wdGlvbj4ke3llYXJzTGlzdCgp',
'Lm1hcCh5PT5gPG9wdGlvbiAke2YueT09PXkmJiFmLmZyb20/J3NlbGVjdGVkJzonJ30+JHt5fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFi',
'ZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxMzBweCI+2KfZhNi02YfYsTxzZWxlY3QgZGF0YS1wZj0ibSIgJHtmLnkmJiFmLmZyb20/Jyc6J2Rpc2FibGVk',
'J30+PG9wdGlvbiB2YWx1ZT0iIj7Zg9mEINin2YTYtNmH2YjYsTwvb3B0aW9uPiR7Wy4uLkFycmF5KDEyKV0ubWFwKChfLGspPT5gPG9wdGlvbiB2YWx1ZT0i',
'JHtrKzF9IiAkeytmLm09PT1rKzEmJiFmLmZyb20/J3NlbGVjdGVkJzonJ30+JHtrKzF9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD48',
'bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDE2MHB4Ij7ZhdmGINmK2YjZhTxpbnB1dCB0eXBlPSJkYXRlIiBkYXRhLXBmPSJmcm9tIiB2YWx1ZT0iJHtyLmZyb219',
'Ij48L2xhYmVsPjxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTYwcHgiPtil2YTZiSDZitmI2YU8aW5wdXQgdHlwZT0iZGF0ZSIgZGF0YS1wZj0idG8iIHZhbHVl',
'PSIke3IudG99Ij48L2xhYmVsPiR7d2l0aEdyYW4/YDxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTMwcHgiPtin2YTYudix2LYg2KjZgDxzZWxlY3QgZGF0YS1w',
'Zj0iZ3JhbiI+JHtbWydhdXRvJywn2KrZhNmC2KfYptmKJ10sWydkYXknLCfZitmI2YUnXSxbJ21vbnRoJywn2LTZh9ixJ10sWyd5ZWFyJywn2LPZhtipJ11d',
'Lm1hcCgoW2ssdl0pPT5gPG9wdGlvbiB2YWx1ZT0iJHtrfSIgJHtmLmdyYW49PT1rPydzZWxlY3RlZCc6Jyd9PiR7dn08L29wdGlvbj5gKS5qb2luKCcnKX08',
'L3NlbGVjdD48L2xhYmVsPmA6Jyd9PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxNDBweCI+2KfZhNmF2K7YstmGPHNlbGVjdCBkYXRhLXBmPSJ3aCI+PG9wdGlv',
'biB2YWx1ZT0iIj7Yp9mE2YXYrtiy2YbZitmGPC9vcHRpb24+JHtXSC5tYXAodz0+YDxvcHRpb24gJHtmaWx0ZXI9PT13PydzZWxlY3RlZCc6Jyd9PiR7d308',
'L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPjwvZGl2PjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48YnV0dG9u',
'IGNsYXNzPSJidG4iIGRhdGEtcGZxPSJ0b2RheSI+2KfZhNmK2YjZhTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1wZnE9Im1vbnRoIj7Zh9iw',
'2Kcg2KfZhNi02YfYsTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1wZnE9InllYXIiPtmH2LDZhyDYp9mE2LPZhtipPC9idXR0b24+PHNwYW4g',
'Y2xhc3M9Im11dCI+2KfZhNmB2KrYsdipINin2YTZhdi52LHZiNi22Kk6IDxiIGRpcj0ibHRyIj4ke2VzYyhyLmxhYmVsKX08L2I+PC9zcGFuPjwvZGl2Pjwv',
'ZGl2PmB9CmZ1bmN0aW9uIHBmU2V0KGssdil7Y29uc3QgZj11aS5wZjsKICBpZihrPT09J3knKXtmLnk9djtmLm09Jyc7Zi5mcm9tPWYudG89Jyd9CiAgZWxz',
'ZSBpZihrPT09J20nKXtmLm09djtmLmZyb209Zi50bz0nJ30KICBlbHNlIGlmKGs9PT0nZnJvbSd8fGs9PT0ndG8nKXtjb25zdCBvPWs9PT0nZnJvbSc/e2Zy',
'b206dix0bzpmLnRvfHxwZlJhbmdlKCkudG99Ontmcm9tOmYuZnJvbXx8cGZSYW5nZSgpLmZyb20sdG86dn07aWYoIW8uZnJvbXx8IW8udG8pcmV0dXJuO2lm',
'KG8uZnJvbT5vLnRvKXt0b2FzdCgn2KrYp9ix2YrYriDYp9mE2KjYr9in2YrYqSDYqNi52K8g2KrYp9ix2YrYriDYp9mE2YbZh9in2YrYqScpO3JldHVybn1m',
'LmZyb209by5mcm9tO2YudG89by50b30KICBlbHNlIGlmKGs9PT0nZ3JhbicpZi5ncmFuPXY7CiAgZWxzZSBpZihrPT09J3doJylmaWx0ZXI9djsKICB1aS5w',
'YWdlPTA7cmVuZGVyKCl9CmZ1bmN0aW9uIHBmUXVpY2soayl7Y29uc3QgdD10b2RheSgpLGY9dWkucGY7Zi5mcm9tPWYudG89Jyc7Zi55PXQuc2xpY2UoMCw0',
'KTtmLm09az09PSdtb250aCc/U3RyaW5nKCt0LnNsaWNlKDUsNykpOicnO2lmKGs9PT0ndG9kYXknKXtmLmZyb209Zi50bz10fXVpLnBhZ2U9MDtyZW5kZXIo',
'KX0KLyogLS0tLSByZWNvbmNpbGlhdGlvbiAtLS0tICovCmZ1bmN0aW9uIGNoZWNrcyhmcm9tLHRvLHdoZil7CiAgY29uc3QgRT1hbGxFdmVudHMoKSxvdXQ9',
'W10sQz1jYWxjKGZyb20sdG8sd2hmLEUpLEFMTD1jYWxjKCcwMDAwLTAxLTAxJywnOTk5OS0xMi0zMScsd2hmLEUpOwogIGNvbnN0IG9rPSh0LGQpPT5vdXQu',
'cHVzaCh7czonb2snLHQsZH0pLGJhZD0odCxkKT0+b3V0LnB1c2goe3M6J2JhZCcsdCxkfSksd2Fybj0odCxkKT0+b3V0LnB1c2goe3M6J3dhcm4nLHQsZH0p',
'OwogIGNvbnN0IHN0Tm93PU9iamVjdC5lbnRyaWVzKFNUKS5maWx0ZXIoKFtrXSk9PiF3aGZ8fGsuZW5kc1dpdGgoJ3wnK3doZikpLnJlZHVjZSgocyxbLHZd',
'KT0+cyt2LmF2LDApOwogIGNvbnN0IG1pc209QUxMLnJvd3MuZmlsdGVyKHI9Pk1hdGguYWJzKHIuY2xvc2UtU1Rbci5rXS5hdik+MWUtNik7CiAgKG1pc20u',
'bGVuZ3RofHxNYXRoLmFicyhBTEwuVC5jbG9zZS1zdE5vdyk+MWUtNj9iYWQ6b2spKCfYp9mE2LHYtdmK2K8g2KfZhNit2KfZhNmKINin2YTZhdit2LPZiNio',
'INmF2YYg2KfZhNit2LHZg9in2KogPSDYsdi12YrYryDYp9mE2YbYuNin2YUgKNit2KfZhNipINin2YTZhdiu2LLZiNmGINmI2KfZhNij2LXZhtin2YEpJywn',
'2KXYrNmF2KfZhNmKICcrZm10KEFMTC5ULmNsb3NlKSsnINmF2YLYp9io2YQgJytmbXQoc3ROb3cpKyhtaXNtLmxlbmd0aD8nIMK3ICcrbWlzbS5sZW5ndGgr',
'JyDYtdmG2YEg2YXYrtiq2YTZgSc6JycpKTsKICBjb25zdCBpZG49Qy5yb3dzLmZpbHRlcihyPT5yLmJhZCkubGVuZ3RoOyhpZG4/YmFkOm9rKSgn2YTZg9mE',
'INi12YbZgTog2KPZiNmEINin2YTZgdiq2LHYqSArINin2YTZiNin2LHYryDiiJIg2KfZhNi12KfYr9ixID0g2KLYrtixINin2YTZgdiq2LHYqScsaWRuP2lk',
'bisnINi12YbZgSDZhNinINmK2KrYt9in2KjZgic6J9mD2YQg2KfZhNij2LXZhtin2YEgKCcrQy5yb3dzLmxlbmd0aCsnKSDZhdiq2LfYp9io2YLYqScpOwog',
'IGNvbnN0IGlzcz1tb3ZlcygpLmZpbHRlcihtPT5tLnR5cGU9PT0nSXNzdWUnJiYoIXdoZnx8bS53aD09PXdoZikmJlNUW20uaXRlbSsnfCcrbS53aF0pLmZp',
'bHRlcihtPT57Y29uc3QgZD1lZmZEYXRlKG0uZGF0ZSk7cmV0dXJuIGQmJmQ+PWZyb20mJmQ8PXRvJiYoIW0ucGFzdCYmIW0uaGlzdHx8ZDw9T1BFTl9EQVRF',
'KX0pLnJlZHVjZSgocyxtKT0+cytudW0obS5xdHkpLDApOwogIChNYXRoLmFicyhpc3MtQy5ULmlzcyk+MWUtNj9iYWQ6b2spKCfYpdis2YXYp9mE2Yog2KfZ',
'hNi12LHZgSDZgdmKINmH2LDZhyDYp9mE2YHYqtix2KkgPSDYpdis2YXYp9mE2Yog2KfZhNi12LHZgSDZgdmKINiz2KzZhCDYp9mE2K3YsdmD2KfYqicsZm10',
'KEMuVC5pc3MpKycg2YXZgtin2KjZhCAnK2ZtdChpc3MpKTsKICBjb25zdCBTPXNlcmllcyhmcm9tLHRvLHdoZixlZmZHcmFuKHtmcm9tLHRvfSksRSk7KE1h',
'dGguYWJzKFMuY2xvc2UtUy5kaXJlY3QpPjFlLTZ8fE1hdGguYWJzKFMuY2xvc2UtQy5ULmNsb3NlKT4xZS02P2JhZDpvaykoJ9is2K/ZiNmEINin2YTZgdiq',
'2LHYp9iqICjZitmI2YUv2LTZh9ixL9iz2YbYqSkg2YrYt9mE2Lkg2YbZgdizINin2YTYsdi12YrYryDYp9mE2K7Yqtin2YXZiiDZhNmE2KPYtdmG2KfZgScs',
'Zm10KFMuY2xvc2UpKycgLyAnK2ZtdChTLmRpcmVjdCkrJyAvICcrZm10KEMuVC5jbG9zZSkpOwogIGNvbnN0IE9EPWNhbGMoT1BFTl9EQVRFLE9QRU5fREFU',
'RSx3aGYsRSksY250PU9iamVjdC5lbnRyaWVzKFNUKS5maWx0ZXIoKFtrXSk9PiF3aGZ8fGsuZW5kc1dpdGgoJ3wnK3doZikpLnJlZHVjZSgocyxba10pPT5z',
'K29wZW5PZiguLi5rLnNwbGl0KCd8JykpLDApOwogIChNYXRoLmFicyhPRC5ULmNsb3NlLWNudCk+MWUtNj93YXJuOm9rKSgn2LHYtdmK2K8gJytPUEVOX0RB',
'VEUrJyDYp9mE2YXYrdiz2YjYqCA9INin2YTYrNix2K8g2KfZhNin2YHYqtiq2KfYrdmKINmB2Yog2KfZhNi02YrYqicsTWF0aC5hYnMoT0QuVC5jbG9zZS1j',
'bnQpPjFlLTY/J9mF2K7YqtmE2YE6ICcrZm10KE9ELlQuY2xvc2UpKycg2YXZgtin2KjZhCAnK2ZtdChjbnQpKycgKNmB2YrZhyDYrdix2YPYp9iqINmF2LPY',
'rNmE2Kkg2KjYqtin2LHZitiuINmC2KjZhCDYp9mE2KzYsdivKSc6Zm10KGNudCkpOwogIGNvbnN0IHVuZDA9RS5maWx0ZXIoZT0+ZS51bmRhdGVkKS5sZW5n',
'dGg7aWYodW5kMCliYWQoJ9it2LHZg9in2Kog2K3Yp9mE2YrYqSDYqNiv2YjZhiDYqtin2LHZitiuINi12KfZhNitICjZhdit2LPZiNio2Kkg2YHZiiDYo9mI',
'2YQg2YrZiNmFINio2LnYryDYp9mE2KzYsdivKScsdW5kMCsnINit2LHZg9ip2Iwg2KfZg9iq2KjZiiDZhNmH2Kcg2KrYp9ix2YrYriDZgdmKINin2YTYtNmK',
'2KonKTsKICBjb25zdCBlYXJseT1UWC5maWx0ZXIodD0+ZWZmRGF0ZSh0LmRhdGUpJiZlZmZEYXRlKHQuZGF0ZSk8PU9QRU5fREFURSkubGVuZ3RoO2lmKGVh',
'cmx5KXdhcm4oJ9it2LHZg9in2Kog2YXYs9is2YTYqSDYqNiq2KfYsdmK2K4g2YrYs9in2YjZiiDYo9mIINmC2KjZhCDYqtin2LHZitiuINin2YTYrNix2K8n',
'LGVhcmx5Kycg2K3YsdmD2Kkg2YXYrdiz2YjYqNipINmB2YjZgiDYp9mE2KzYsdiv2Iwg2LHYp9is2LnZitmH2KcnKTsKICBjb25zdCB1bmQ9Wy4uLmhpc3Qs',
'Li4uUEFTVF0uZmlsdGVyKG09PiFlZmZEYXRlKG0uZGF0ZSkpLmxlbmd0aDtpZih1bmQpd2Fybign2K3YsdmD2KfYqiDYo9ix2LTZitmBINio2K/ZiNmGINij',
'2Yog2KrYp9ix2YrYriAo2YXYtCDYr9in2K7ZhNipINmB2Yog2KPZiiDZgdiq2LHYqSknLHVuZCsnINit2LHZg9ipJyk7CiAgY29uc3QgbW89Wy4uLmhpc3Qs',
'Li4uUEFTVF0uZmlsdGVyKG09Pi9eXGR7NH0tXGR7Mn0kLy50ZXN0KFN0cmluZyhtLmRhdGUpKSkubGVuZ3RoO2lmKG1vKXdhcm4oJ9it2LHZg9in2Kog2KPY',
'sdi02YrZgSDZhdi52LHZiNmBINi02YfYsdmH2Kcg2KjYsyAo2YXYrdiz2YjYqNipINmB2Yog2KPZiNmEINin2YTYtNmH2LEpJyxtbysnINit2LHZg9ipJyk7',
'CiAgY29uc3QgZng9aGlzdC5maWx0ZXIobT0+bS5maXgpO2lmKGZ4Lmxlbmd0aCl3YXJuKCfYqtmI2KfYsdmK2K4g2KfYqti12YTYrdiqICjZitmI2YUg2YjY',
'tNmH2LEg2YXZgtmE2YjYqNmK2YYg2KjYudivINiq2KfYsdmK2K4g2KfZhNis2LHYryknLGZ4Lmxlbmd0aCsnINit2LHZg9ipICjZhdir2KfZhDogJytmeFsw',
'XS5maXgrJyDihpAgJytmeFswXS5kYXRlKycpJyk7CiAgY29uc3QgbGF0ZT1bLi4uaGlzdCwuLi5QQVNUXS5maWx0ZXIobT0+ZWZmRGF0ZShtLmRhdGUpPk9Q',
'RU5fREFURSkubGVuZ3RoO2lmKGxhdGUpd2Fybign2K3YsdmD2KfYqiDYo9ix2LTZitmBINio2KrYp9ix2YrYriDYqNi52K8g2KfZhNis2LHYryDYp9mE2KfZ',
'gdiq2KrYp9it2YogKNmF2LQg2YXYrdiz2YjYqNipKScsbGF0ZSsnINit2LHZg9ipJyk7CiAgaWYoc2tpcHBlZEV2Lmxlbmd0aCl7Y29uc3QgZWZmPXNraXBw',
'ZWRFdi5maWx0ZXIobT0+U0lHTihtLnR5cGUpKS5sZW5ndGgsZXg9c2tpcHBlZEV2WzBdOyhlZmY/YmFkOndhcm4pKCfYrdix2YPYp9iqINi12YbZgdmH2Kcg',
'2KPZiCDZhdiu2LLZhtmH2Kcg2LrZitixINmF2LnYsdmI2YEgKNmF2LQg2YXYrdiz2YjYqNipINmB2Yog2KfZhNij2LHYtdiv2KkpJyxza2lwcGVkRXYubGVu',
'Z3RoKycg2K3YsdmD2KknKyhlZmY/JyDZhdmG2YfYpyAnK2VmZisnINio2KrYo9ir2LEg2LnZhNmJINin2YTYsdi12YrYryc6JyAo2YbZiNi52YfYpyDZhdio',
'2YrYo9ir2LHYtCDYudmE2Ykg2KfZhNmF2KrYp9itKScpKycgwrcg2YXYq9in2YQ6ICcrdG5hbWUoZXgudHlwZSkrJyDYtdmG2YEgJytleC5pdGVtKycg2KjY',
'qtin2LHZitiuICcrZXguZGF0ZSsnINil2LDZhiAnKyhleC5yZWZ8fCfigJQnKSsnIMK3INmE2KfYstmFINmK2KrYrdiv2K8g2KfZhNmF2K7YstmGINij2Ygg',
'2KfZhNi12YbZgSDZhdmGINin2YTYtNmK2KonKX1lbHNlIG9rKCfZg9mEINin2YTYrdix2YPYp9iqINmF2LHYqNmI2LfYqSDYqNi12YbZgSDZiNmF2K7YstmG',
'INmF2LnYsdmI2YHZitmGJywnJyk7CiAgY29uc3QgZmlyc3Q9YWxsRXZlbnRzKCkuZmlsdGVyKGU9PmUuc3JjIT09J3R4JyYmZS5kKS5tYXAoZT0+ZS5kKS5z',
'b3J0KClbMF07CiAgaWYoZmlyc3Qpe2NvbnN0IHo9Y2FsYyhmaXJzdCxmaXJzdCwnJyxFKSxuZWc9ei5yb3dzLmZpbHRlcihyPT5yLm9wZW48MCkubGVuZ3Ro',
'O2lmKG5lZyl3YXJuKCfYo9ix2LXYr9ipINiq2YLYr9mK2LHZitipINmC2KjZhCDYp9mE2KzYsdivOiDYo9i12YbYp9mBINix2LXZitiv2YfYpyDYp9mE2YXY',
'tNiq2YIg2YHZiiDYo9mI2YQg2KfZhNiz2KzZhCDYs9in2YTYqCcsbmVnKycg2LXZhtmBL9mF2K7YstmG2Iwg2YrYudmG2Yog2YHZitmHINin2LPYqtmE2KfZ',
'hdin2Kog2YXYtCDZhdiz2KzZhNipINmB2Yog2KfZhNiz2KzZhC4g2KfZhNij2LHYtdiv2Kkg2YLYqNmEICcrT1BFTl9EQVRFKycg2KrZgtiv2YrYsdmK2Kku',
'Jyk7ZWxzZSBvaygn2KfZhNij2LHYtdiv2Kkg2KfZhNmF2LTYqtmC2Kkg2YLYqNmEINin2YTYrNix2K8g2YPZhNmH2Kcg2YXZiNis2KjYqScsJycpfQogIGNv',
'bnN0IHBlbmQ9VFguZmlsdGVyKHQ9PmNoZWNrKHQpKS5sZW5ndGg7aWYocGVuZCl3YXJuKCfYrdix2YPYp9iqINiq2K3Yqtin2Kwg2YXYsdin2KzYudipINij',
'2Ygg2KrZiNmC2YrYuScscGVuZCsnINit2LHZg9ipJyk7CiAgcmV0dXJuIG91dH0KLyogLS0tLSBiYWxhbmNlcyBwYWdlIC0tLS0gKi8KY29uc3QgQkFMX0g9',
'WyfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9ij2YjZhCDYp9mE2YHYqtix2KknLCfYp9iz2KrZhNin2YUnLCfZhdix2KrYrNi5INiz2YTZitmFJywn2KrY',
'rdmI2YrZhCDZiNin2LHYrycsJ9i12LHZgScsJ9iq2K3ZiNmK2YQg2LXYp9iv2LEnLCfYqtiz2YjZitipICjiiJIpJywn2KLYrtixINin2YTZgdiq2LHYqScs',
'J9iq2KfZhNmBINix2KfYrNi5J107CmZ1bmN0aW9uIGJhbFJvd3MoQyl7Y29uc3QgbT1uZXcgTWFwKCk7Zm9yKGNvbnN0IHIgb2YgQy5yb3dzKXtjb25zdCBr',
'PWZpbHRlcj9yLms6ci5pZDtsZXQgeD1tLmdldChrKTtpZigheCl7eD17aWQ6ci5pZCxvcGVuOjAscmVjOjAscmV0OjAseGluOjAsaXNzOjAseG91dDowLGFk',
'ajowLGNsb3NlOjAsZG1nOjB9O20uc2V0KGsseCl9Zm9yKGNvbnN0IGYgb2YgWydvcGVuJywncmVjJywncmV0JywneGluJywnaXNzJywneG91dCcsJ2Fkaics',
'J2Nsb3NlJywnZG1nJ10peFtmXSs9cltmXX0KICBsZXQgTD1bLi4ubS52YWx1ZXMoKV0uZmlsdGVyKHg9Pm1hdGNoKEJZW3guaWRdLHVpLmJxfHwnJykpO2lm',
'KCF1aS5wZi5hbGwpTD1MLmZpbHRlcih4PT54Lm9wZW58fHguY2xvc2V8fHgucmVjfHx4LnJldHx8eC54aW58fHguaXNzfHx4LnhvdXR8fHguYWRqfHx4LmRt',
'Zyk7cmV0dXJuIEwuc29ydCgoYSxiKT0+KEJZW2EuaWRdLmNvZGUpLmxvY2FsZUNvbXBhcmUoQllbYi5pZF0uY29kZSkpfQpmdW5jdGlvbiBiYWxUYWJsZSgp',
'e2NvbnN0IHI9cGZSYW5nZSgpLEM9Y2FsYyhyLmZyb20sci50byxmaWx0ZXIpLEw9YmFsUm93cyhDKSxwZz1wYWdlcihMLmxlbmd0aCw0MCksVD1DLlQ7CiAg',
'Y29uc3QgdG90PWA8dHIgc3R5bGU9ImZvbnQtd2VpZ2h0OjcwMDtiYWNrZ3JvdW5kOnZhcigtLXNvZnQpIj48dGQgY29sc3Bhbj0iMiI+2KfZhNil2KzZhdin',
'2YTZiiAoJHtDLnJvd3MubGVuZ3RoPyfZg9mEINin2YTYo9i12YbYp9mBJzonJ30pPC90ZD48dGQ+JHtmbXQoVC5vcGVuKX08L3RkPjx0ZD4ke2ZtdChULnJl',
'Yyl9PC90ZD48dGQ+JHtmbXQoVC5yZXQpfTwvdGQ+PHRkPiR7Zm10KFQueGluKX08L3RkPjx0ZD4ke2ZtdChULmlzcyl9PC90ZD48dGQ+JHtmbXQoVC54b3V0',
'KX08L3RkPjx0ZD4ke2ZtdChULmFkail9PC90ZD48dGQ+JHtmbXQoVC5jbG9zZSl9PC90ZD48dGQ+JHtmbXQoVC5kbWcpfTwvdGQ+PC90cj5gOwogIHJldHVy',
'biB0YWJsZShCQUxfSCx0b3QrTC5zbGljZSh1aS5wYWdlKjQwLHVpLnBhZ2UqNDArNDApLm1hcCh4PT5gPHRyPjx0ZD4ke2l0ZW1MaW5rKHguaWQpfTwvdGQ+',
'PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKEJZW3guaWRdLm5hbWUpfTwvYmRpPjwvdGQ+PHRkPiR7Zm10KHgub3Blbil9PC90ZD48dGQ+JHtmbXQoeC5y',
'ZWMpfTwvdGQ+PHRkPiR7Zm10KHgucmV0KX08L3RkPjx0ZD4ke2ZtdCh4Lnhpbil9PC90ZD48dGQ+JHtmbXQoeC5pc3MpfTwvdGQ+PHRkPiR7Zm10KHgueG91',
'dCl9PC90ZD48dGQ+JHtmbXQoeC5hZGopfTwvdGQ+PHRkPjxiPiR7Zm10KHguY2xvc2UpfTwvYj48L3RkPjx0ZD4ke2ZtdCh4LmRtZyl9PC90ZD48L3RyPmAp',
'LmpvaW4oJycpLCfZhNinINiq2YjYrNivINij2LXZhtin2YEg2KjYrdix2YPYqSDYo9mIINix2LXZitivINmB2Yog2YfYsNmHINin2YTZgdiq2LHYqScpK3Bn',
'fQpWSUVXUy5iYWw9KCk9Pntjb25zdCByPXBmUmFuZ2UoKSxnPWVmZkdyYW4ociksUz1zZXJpZXMoci5mcm9tLHIudG8sZmlsdGVyLGcpLEM9Y2FsYyhyLmZy',
'b20sci50byxmaWx0ZXIpLGNrPWNoZWNrcyhyLmZyb20sci50byxmaWx0ZXIpLG5iPWNrLmZpbHRlcih4PT54LnM9PT0nYmFkJykubGVuZ3RoLG53PWNrLmZp',
'bHRlcih4PT54LnM9PT0nd2FybicpLmxlbmd0aDsKICBjb25zdCBlc3Q9ci5mcm9tPD1PUEVOX0RBVEU7CiAgcmV0dXJuIHBmQmFyKHRydWUpK2A8ZGl2IGNs',
'YXNzPSJncmlkIGc0Ij4ke1tbJ9ix2LXZitivINij2YjZhCDYp9mE2YHYqtix2KknLEMuVC5vcGVuXSxbJ9il2KzZhdin2YTZiiDYp9mE2YjYp9ix2K8nLEMu',
'VC5pbl0sWyfYpdis2YXYp9mE2Yog2KfZhNi12KfYr9ixJyxDLlQub3V0XSxbJ9ix2LXZitivINii2K7YsSDYp9mE2YHYqtix2KknLEMuVC5jbG9zZV1dLm1h',
'cCgoW2wsdl0pPT5gPGRpdiBjbGFzcz0iY2FyZCBrcGkiPjxzcGFuPiR7bH08L3NwYW4+PGI+JHtmbXQodil9PC9iPjwvZGl2PmApLmpvaW4oJycpfTwvZGl2',
'PgogICR7ZXN0P2A8ZGl2IGNsYXNzPSJjYXJkIiBzdHlsZT0iYm9yZGVyLWNvbG9yOnZhcigtLXcyKSI+PGI+2KrZhtio2YrZhzo8L2I+INin2YTZgdiq2LHY',
'qSDZgdmK2YfYpyDYo9mK2KfZhSDZgtio2YQg2KfZhNis2LHYryDYp9mE2KfZgdiq2KrYp9it2YogKCR7ZXNjKE9QRU5fREFURSl9KS4g2KfZhNij2LHYtdiv',
'2Kkg2YLYqNmEINin2YTYqtin2LHZitiuINiv2YcgPGI+2KrZgtiv2YrYsdmK2Kk8L2I+OiDYqNiq2KrYrdiz2Kgg2KjYp9mE2LHYrNmI2Lkg2YXZhiDYp9mE',
'2KzYsdivINmI2LnZg9izINit2LHZg9in2Kog2KfZhNiz2KzZhNiMINmI2YXZgdmK2LQg2KzYsdivINmB2LnZhNmKINmE2YfYpy48L2Rpdj5gOicnfQogIDxk',
'aXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+2KfZhNij2LHYtdiv2Kkg',
'2K3Ys9ioICR7Zz09PSdkYXknPyfYp9mE2YrZiNmFJzpnPT09J21vbnRoJz8n2KfZhNi02YfYsSc6J9in2YTYs9mG2KknfTwvaDI+PGJ1dHRvbiBjbGFzcz0i',
'YnRuIiBkYXRhLWFjdD0iY3N2QmFsIj7Yqti12K/ZitixIEV4Y2VsL0NTVjwvYnV0dG9uPjwvZGl2PiR7dGFibGUoWyfYp9mE2YHYqtix2KknLCfYo9mI2YQg',
'2KfZhNmB2KrYsdipJywn2YjYp9ix2K8nLCfZhdix2KrYrNi5INiz2YTZitmFJywn2LXYsdmBJywn2LXYp9iv2LEg2KLYrtixJywn2KLYrtixINin2YTZgdiq',
'2LHYqScsJ9iq2KfZhNmBINix2KfYrNi5JywnJ10sUy5CLm1hcChiPT5gPHRyPjx0ZCBkaXI9Imx0ciI+JHtlc2MoYi5sKX08L3RkPjx0ZD4ke2ZtdChiLm9w',
'ZW4pfTwvdGQ+PHRkPiR7Zm10KGIucmVjK2IueGluKX08L3RkPjx0ZD4ke2ZtdChiLnJldCl9PC90ZD48dGQ+JHtmbXQoYi5pc3MpfTwvdGQ+PHRkPiR7Zm10',
'KGIueG91dCtiLmFkail9PC90ZD48dGQ+PGI+JHtmbXQoYi5jbG9zZSl9PC9iPjwvdGQ+PHRkPiR7Zm10KGIuZG1nKX08L3RkPjx0ZD4ke2IuZXN0Pyc8c3Bh',
'biBjbGFzcz0icGlsbCB3YXJuIj7YqtmC2K/Zitix2Yo8L3NwYW4+JzonPHNwYW4gY2xhc3M9InBpbGwgb2siPtmB2LnZhNmKPC9zcGFuPid9PC90ZD48L3Ry',
'PmApLmpvaW4oJycpK2A8dHIgc3R5bGU9ImZvbnQtd2VpZ2h0OjcwMDtiYWNrZ3JvdW5kOnZhcigtLXNvZnQpIj48dGQ+2KfZhNil2KzZhdin2YTZijwvdGQ+',
'PHRkPiR7Zm10KFMub3Blbil9PC90ZD48dGQ+JHtmbXQoQy5ULnJlYytDLlQueGluKX08L3RkPjx0ZD4ke2ZtdChDLlQucmV0KX08L3RkPjx0ZD4ke2ZtdChD',
'LlQuaXNzKX08L3RkPjx0ZD4ke2ZtdChDLlQueG91dCtDLlQuYWRqKX08L3RkPjx0ZD4ke2ZtdChTLmNsb3NlKX08L3RkPjx0ZD4ke2ZtdChDLlQuZG1nKX08',
'L3RkPjx0ZD48L3RkPjwvdHI+YCl9PHAgY2xhc3M9Im11dCI+wqvZiNin2LHYr8K7ID0g2KfYs9iq2YTYp9mFICsg2KrYrdmI2YrZhCDZiNin2LHYryArINiu',
'2LHZiNisINmF2YYg2KfZhNmB2K3YtS/YudmI2K/YqSDZhdmGINin2YTYpdi12YTYp9itICsg2KrYs9mI2YrYqSDYqNin2YTYstmK2KfYr9ipLiDCq9i12KfY',
'r9ixINii2K7YscK7ID0g2KrYrdmI2YrZhCDYtdin2K/YsSArINiq2LPZiNmK2Kkg2KjYp9mE2LnYrNiyLjwvcD48L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJk',
'Ij48aDI+2KrZgdi12YrZhCDYp9mE2KPYtdmG2KfZgTwvaDI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbTo4cHgiPjxsYWJlbD7YqNit',
'2Ks8aW5wdXQgaWQ9ImJxIiB2YWx1ZT0iJHtlc2ModWkuYnF8fCcnKX0iPjwvbGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMCBhdXRvO2FsaWduLXNlbGY6',
'ZW5kIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIGRhdGEtcGY9ImFsbCIgJHt1aS5wZi5hbGw/J2NoZWNrZWQnOicnfSBzdHlsZT0id2lkdGg6YXV0byI+INil',
'2LjZh9in2LEg2KfZhNij2LXZhtin2YEg2KjYr9mI2YYg2K3YsdmD2Kk8L2xhYmVsPjwvZGl2PjxkaXYgaWQ9Imxpc3QiPiR7YmFsVGFibGUoKX08L2Rpdj48',
'L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIj48aDI+2YHYrdmI2LXYp9iqINin2YTZhdi32KfYqNmC2KkgPHNwYW4gY2xhc3M9InBpbGwgJHtuYj8nbG93Jzpu',
'dz8nd2Fybic6J29rJ30iPiR7bmI/bmIrJyDYrti32KMnOm53P253Kycg2YXZhNin2K3YuNipJzon2LPZhNmK2YUnfTwvc3Bhbj48L2gyPjx1bCBjbGFzcz0i',
'bGlzdCI+JHtjay5tYXAoeD0+YDxsaT48c3Bhbj4ke3gucz09PSdvayc/J+KchSc6eC5zPT09J2JhZCc/J+KdjCc6J+KaoO+4jyd9ICR7ZXNjKHgudCl9PC9z',
'cGFuPjxzcGFuIGNsYXNzPSJtdXQiIHN0eWxlPSJ0ZXh0LWFsaWduOmVuZCI+JHtlc2MoeC5kKX08L3NwYW4+PC9saT5gKS5qb2luKCcnKX08L3VsPjwvZGl2',
'PmB9OwpmdW5jdGlvbiBjc3ZCYWwoKXtjb25zdCByPXBmUmFuZ2UoKSxDPWNhbGMoci5mcm9tLHIudG8sZmlsdGVyKSxTPXNlcmllcyhyLmZyb20sci50byxm',
'aWx0ZXIsZWZmR3JhbihyKSk7CiAgY3N2KCdiYWxhbmNlcy0nK3IuZnJvbSsnXycrci50bysnLmNzdicsW1snUGVyaW9kJywnT3BlbmluZycsJ1JlY2VpcHQn',
'LCdSZXR1cm5lZCBPSycsJ1RyYW5zZmVyIGluJywnSXNzdWUnLCdUcmFuc2ZlciBvdXQnLCdBZGp1c3QgKC0pJywnQ2xvc2luZycsJ0RhbWFnZWQgcmV0dXJu',
'ZWQnLCdCYXNpcyddLC4uLlMuQi5tYXAoYj0+W2IubCxiLm9wZW4sYi5yZWMsYi5yZXQsYi54aW4sYi5pc3MsYi54b3V0LGIuYWRqLGIuY2xvc2UsYi5kbWcs',
'Yi5lc3Q/J2VzdGltYXRlZCc6J2FjdHVhbCddKSxbXSxbJ0l0ZW0gSUQnLCdJdGVtIENvZGUnLCdEZXNjcmlwdGlvbicsJ09wZW5pbmcnLCdSZWNlaXB0Jywn',
'UmV0dXJuZWQgT0snLCdUcmFuc2ZlciBpbicsJ0lzc3VlJywnVHJhbnNmZXIgb3V0JywnQWRqdXN0ICgtKScsJ0Nsb3NpbmcnLCdEYW1hZ2VkIHJldHVybmVk',
'J10sLi4uYmFsUm93cyhDKS5tYXAoeD0+W3guaWQsQllbeC5pZF0uY29kZSxCWVt4LmlkXS5uYW1lLHgub3Blbix4LnJlYyx4LnJldCx4Lnhpbix4Lmlzcyx4',
'LnhvdXQseC5hZGoseC5jbG9zZSx4LmRtZ10pLFsnVE9UQUwnLCcnLCcnLEMuVC5vcGVuLEMuVC5yZWMsQy5ULnJldCxDLlQueGluLEMuVC5pc3MsQy5ULnhv',
'dXQsQy5ULmFkaixDLlQuY2xvc2UsQy5ULmRtZ11dKX0Kd2luZG93Ll9fYmI9e2NhbGMsc2VyaWVzLGNoZWNrcyxhbGxFdmVudHMscGZSYW5nZSxlZmZEYXRl',
'LGdldCBPUEVOX0RBVEUoKXtyZXR1cm4gT1BFTl9EQVRFfX07CgovKiAtLS0tLS0tLS0tIGZpeCBhIGZsYWdnZWQgbW92ZW1lbnQgc3RyYWlnaHQgZnJvbSB0',
'aGUgYWxlcnQgLS0tLS0tLS0tLSAqLwpjb25zdCBGSVhGPXsn2KfZhNmF2K7YstmGINmG2KfZgti1Jzond2gnLCfYsdmC2YUg2KfZhNil2LDZhiDZhtin2YLY',
'tSc6J3JlZicsJ9in2YTZhdiz2KrZhNmFINmG2KfZgti1JzoncmVjdicsJ9in2YTZhdmP2LPZhNmQ2ZHZhSDZhtin2YLYtSc6J2hhbmQnLCfYqNin2YbYqti4',
'2KfYsSDYp9mE2KrZiNmC2YrYuSc6J3dzaWcnfTsKZnVuY3Rpb24gZml4VHgoaWQpewogIGNvbnN0IHQ9VFguZmluZCh4PT54LmlkPT09aWQpO2lmKCF0KXJl',
'dHVybiB0b2FzdCgn2KfZhNit2LHZg9ipINiv2Yog2YXYtCDZhdmI2KzZiNiv2KknKTsKICBjb25zdCBjPWNoZWNrKHQpLGY9RklYRltjXXx8JycsaGVhZD1g',
'PGgyPiR7dG5hbWUodC50eXBlKX0gwrcgPGJkaT4ke2VzYyhCWVt0Lml0ZW1dPy5uYW1lfHx0Lml0ZW0pfTwvYmRpPjwvaDI+PHAgY2xhc3M9Im11dCI+JHtl',
'c2ModC5kYXRlKX0gwrcg2KfZhNmD2YXZitipICR7Zm10KHQucXR5KX0ke3Qud2g/JyDCtyAnK2VzYyh0LndoKTonJ30gwrcg2KXYsNmGICR7ZXNjKHQucmVm',
'fHwn4oCUJyl9PC9wPmA7CiAgY29uc3QgY2xvc2U9JzxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2LrZhNin',
'2YI8L2J1dHRvbj4nOwogIGlmKCFjKXskKCcjZGxnJykuaW5uZXJIVE1MPWhlYWQrJzxwPtin2YTYrdix2YPYqSDYr9mKINiz2YTZitmF2Kkg2YjZhdmB2YrY',
'tCDYudmE2YrZh9inINmF2YTYp9it2LjYp9iqLjwvcD48ZGl2IGNsYXNzPSJyb3ciPicrY2xvc2UrJzwvZGl2Pic7aWYoISQoJyNkbGcnKS5vcGVuKSQoJyNk',
'bGcnKS5zaG93TW9kYWwoKTtyZXR1cm59CiAgaWYoYz09PSfYsdmC2YUg2LXZhtmBINi62YrYsSDZhdi52LHZiNmBJ3x8Yz09PSfYqtit2YjZitmEINi62YrY',
'sSDZhdiq2YjYp9iy2YYnfHwoIUdTJiZ0LnNoZWV0KSl7CiAgICBjb25zdCB3aHk9Yz09PSfYqtit2YjZitmEINi62YrYsSDZhdiq2YjYp9iy2YYnPyfYp9mE',
'2KrYrdmI2YrZhCDYr9mHINmD2YXZitmR2KrYpyDYp9mE2LXYp9iv2LEg2YjYp9mE2YjYp9ix2K8g2YHZitmHINmF2LQg2YXYqtiz2KfZiNmK2KrZitmGLiDY',
'tNmI2YHZiiDYp9mE2K3YsdmD2KrZitmGINmB2Yog2KfZhNiz2KzZhNiMINmI2KPZhNi62Yog2KfZhNi62YTYtyDZiNiz2KzZkdmE2YrZhyDZhdmGINis2K/Z',
'itivLic6Yz09PSfYsdmC2YUg2LXZhtmBINi62YrYsSDZhdi52LHZiNmBJz8n2LHZgtmFINin2YTYtdmG2YEg2YXYtCDZhdmI2KzZiNivINmB2Yog2YLYp9im',
'2YXYqSDYp9mE2KPYtdmG2KfZgS4g2KPZhNi62Yog2KfZhNit2LHZg9ipINmI2LPYrNmR2YTZitmH2Kcg2KjYp9mE2LXZhtmBINin2YTYtditLic6J9in2YTY',
'rdix2YPYqSDYr9mKINis2KfZitipINmF2YYg2KfZhNi02YrYqiDYp9mE2KPYtdmE2Yog2YjZhdiq2KrYudiv2YTYtCDZhdmGINmH2YbYpy4g2LnYr9mR2YTZ',
'itmH2Kcg2YXZhiDYqtin2KggQXBwX1RyYW5zYWN0aW9ucyDZgdmKINin2YTYtNmK2KouJzsKICAgICQoJyNkbGcnKS5pbm5lckhUTUw9aGVhZCtgPHA+PHNw',
'YW4gY2xhc3M9InBpbGwgd2FybiI+JHtlc2MoYyl9PC9zcGFuPjwvcD48cD4ke3doeX08L3A+PGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIHR5cGU9ImJ1dHRv',
'biIgY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJ0b2xvZyIgZGF0YS1xPSIke2VzYyh0LnhyZWZ8fHQucmVmfHx0Lml0ZW0pfSI+2KfZgdiq2K3ZiiDYp9mE',
'2LPYrNmEINi52YTZiSDYp9mE2K3YsdmD2Kkg2K/ZijwvYnV0dG9uPiR7Y2xvc2V9PC9kaXY+YDtpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dN',
'b2RhbCgpO3JldHVybn0KICBjb25zdCBsZWdzPXQueHJlZj9UWC5maWx0ZXIoeD0+eC54cmVmPT09dC54cmVmJiZ4Lml0ZW09PT10Lml0ZW0pOlt0XSxwZW9w',
'bGU9Wy4uLm5ldyBTZXQoQkFTRS5wZW9wbGUubWFwKHA9PnBbMV0pLmZpbHRlcihCb29sZWFuKSldOwogIGNvbnN0IG5lZWQ9az0+Zj09PWs/JyBzdHlsZT0i',
'b3V0bGluZTozcHggc29saWQgdmFyKC0tYmFkKTtib3JkZXItcmFkaXVzOjhweCInOicnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxmb3JtIGlkPSJmaXhG',
'b3JtIiBkYXRhLWlkPSIke2VzYyh0LmlkKX0iPiR7aGVhZH08cD48c3BhbiBjbGFzcz0icGlsbCB3YXJuIj4ke2VzYyhjKX08L3NwYW4+ICR7bGVncy5sZW5n',
'dGg+MT8nPHNwYW4gY2xhc3M9Im11dCI+KNin2YTYqti52K/ZitmEINio2YrYqti32KjZgiDYudmE2Ykg2LfYsdmB2Yog2KfZhNiq2K3ZiNmK2YQpPC9zcGFu',
'Pic6Jyd9PC9wPjxkaXYgY2xhc3M9ImZvcm0iPgogIDxsYWJlbD7Yp9mE2KrYp9ix2YrYrjxpbnB1dCBuYW1lPSJkYXRlIiB0eXBlPSJkYXRlIiB2YWx1ZT0i',
'JHtlc2MoU3RyaW5nKHQuZGF0ZSkuc2xpY2UoMCwxMCkpfSI+PC9sYWJlbD4KICA8bGFiZWwke25lZWQoJ3doJyl9Ptin2YTZhdiu2LLZhjxzZWxlY3QgbmFt',
'ZT0id2giICR7V0guaW5jbHVkZXModC53aCk/J2Rpc2FibGVkJzonJ30+PG9wdGlvbiB2YWx1ZT0iIj7Yp9iu2KrYp9ix2Yo8L29wdGlvbj4ke1dILm1hcCh3',
'PT5gPG9wdGlvbiAke3Qud2g9PT13PydzZWxlY3RlZCc6Jyd9PiR7d308L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPgogIDxsYWJlbCR7',
'bmVlZCgncmVmJyl9Ptix2YLZhSDYp9mE2KXYsNmGPGlucHV0IG5hbWU9InJlZiIgdmFsdWU9IiR7ZXNjKHQucmVmKX0iIGF1dG9jb21wbGV0ZT0ib2ZmIj48',
'L2xhYmVsPgogIDxsYWJlbCR7bmVlZCgncmVjdicpfT7Yp9mE2YXYs9iq2YTZhTxpbnB1dCBuYW1lPSJyZWN2IiBsaXN0PSJmeHAiIHZhbHVlPSIke2VzYyh0',
'LnJlY3YpfSIgYXV0b2NvbXBsZXRlPSJvZmYiPjwvbGFiZWw+CiAgPGxhYmVsJHtuZWVkKCdoYW5kJyl9Ptin2YTZhdmP2LPZhNmQ2ZHZhTxpbnB1dCBuYW1l',
'PSJoYW5kIiBsaXN0PSJmeHAiIHZhbHVlPSIke2VzYyh0LmhhbmQpfSIgYXV0b2NvbXBsZXRlPSJvZmYiPjwvbGFiZWw+PGRhdGFsaXN0IGlkPSJmeHAiPiR7',
'cGVvcGxlLm1hcChwPT5gPG9wdGlvbiB2YWx1ZT0iJHtlc2MocCl9Ij5gKS5qb2luKCcnKX08L2RhdGFsaXN0PgogIDxsYWJlbD7Yp9mE2LPZitix2YrYp9mE',
'PGlucHV0IG5hbWU9InNlcmlhbCIgdmFsdWU9IiR7ZXNjKHQuc2VyaWFsKX0iPjwvbGFiZWw+PGxhYmVsPtin2YTZhdmI2YLYuTxpbnB1dCBuYW1lPSJsb2Mi',
'IHZhbHVlPSIke2VzYyh0LmxvYyl9Ij48L2xhYmVsPjxsYWJlbD7ZhdmE2KfYrdi42KfYqjxpbnB1dCBuYW1lPSJub3RlcyIgdmFsdWU9IiR7ZXNjKHQubm90',
'ZXMpfSI+PC9sYWJlbD48L2Rpdj4KICAke25lZWRTaWduKHQpP2A8cCBjbGFzcz0ibXV0Ij7Yrdin2YTYqSDYp9mE2KfYudiq2YXYp9ivOiDYp9mE2YXYrtiy',
'2YYgJHtTdHJpbmcodC53c2lnKS5zdGFydHNXaXRoKCdZZXMnKT8n2YXZiNmC2ZHYuSc6J9io2KfZhtiq2LjYp9ixINin2YTYqtmI2YLZiti5J30gwrcg2KfZ',
'hNmD2YfYsdio2KfYoSAke1N0cmluZyh0LmVzaWcpLnN0YXJ0c1dpdGgoJ1llcycpPyfZhdmI2YLZkdi5Jzon2KjYp9mG2KrYuNin2LEg2KfZhNiq2YjZgtmK',
'2LknfTwvcD5gOicnfQogIDxkaXYgaWQ9ImZpeEVyciIgc3R5bGU9ImNvbG9yOnZhcigtLWJhZCk7Zm9udC13ZWlnaHQ6NzAwO21pbi1oZWlnaHQ6MS40ZW0i',
'PjwvZGl2PjxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4INin2YTYqti52K/ZitmEPC9idXR0b24+JHtjbG9zZX08L2Rp',
'dj48L2Zvcm0+YDsKICBpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dNb2RhbCgpO2NvbnN0IGVsPSQoJyNmaXhGb3JtJylbZj09PSd3c2lnJz8n',
'd3NpZyc6Znx8J3JlZiddO2VsPy5mb2N1cz8uKCl9CmFzeW5jIGZ1bmN0aW9uIGZpeFNhdmUoZm9ybSl7CiAgY29uc3QgaWQ9Zm9ybS5kYXRhc2V0LmlkLHQ9',
'VFguZmluZCh4PT54LmlkPT09aWQpLGVycj0kKCcjZml4RXJyJyk7aWYoIXQpcmV0dXJuOwogIGNvbnN0IGxlZ3M9dC54cmVmP1RYLmZpbHRlcih4PT54Lnhy',
'ZWY9PT10LnhyZWYmJnguaXRlbT09PXQuaXRlbSk6W3RdLHY9az0+Zm9ybVtrXT9mb3JtW2tdLnZhbHVlLnRyaW0oKTonJzsKICBjb25zdCBwPXtkYXRlOnYo',
'J2RhdGUnKXx8dC5kYXRlLHJlZjp2KCdyZWYnKSxyZWN2OnYoJ3JlY3YnKSxoYW5kOnYoJ2hhbmQnKSxzZXJpYWw6dignc2VyaWFsJyksbG9jOnYoJ2xvYycp',
'LG5vdGVzOnYoJ25vdGVzJyl9OwogIGlmKCFXSC5pbmNsdWRlcyh0LndoKSlwLndoPXYoJ3doJyk7CiAgaWYoIVdILmluY2x1ZGVzKHQud2gpJiYhcC53aCly',
'ZXR1cm4gZXJyLnRleHRDb250ZW50PSfYp9iu2KrYp9ix2Yog2KfZhNmF2K7YstmGJzsKICBjb25zdCBpZHM9W3QuaWQsLi4ubGVncy5maWx0ZXIoeD0+eC5p',
'ZCE9PXQuaWQpLm1hcCh4PT54LmlkKV07bGV0IG9rPXRydWU7CiAgaWYoR1Mpb2s9YXdhaXQgc2hlZXRPcCgndXBkYXRlVHgnLFtpZHMscF0pO2Vsc2UgZm9y',
'KGNvbnN0IHggb2YgbGVncyl7Y29uc3QgcT17Li4ueCwuLi5wfTtpZih4LmlkIT09dC5pZClxLndoPXgud2g7b2s9YXdhaXQgd3JpdGUoJ3R4Jyx4LmlkLHEp',
'O2lmKCFvaylicmVha30KICBpZighb2spe2Vyci50ZXh0Q29udGVudD0n2KfZhNit2YHYuCDZhNmFINmK2KrZhS4g2KfYqtij2YPYr9mKINmF2YYg2KfZhNin',
'2KrYtdin2YQnO3JldHVybn0KICAkKCcjZGxnJykuY2xvc2UoKTt0b2FzdCgn2KrZhSDYqti52K/ZitmEINin2YTYrdix2YPYqScpO3JlbmRlcigpfQovKiAt',
'LS0tLS0tLS0tIGV2ZW50cyAtLS0tLS0tLS0tICovCmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxlPT57Y29uc3QgcT1lLnRhcmdldC5jbG9z',
'ZXN0Py4oJ1tkYXRhLXBmcV0nKTtpZihxKXBmUXVpY2socS5kYXRhc2V0LnBmcSk7Y29uc3QgeD1lLnRhcmdldC5jbG9zZXN0Py4oJ1tkYXRhLWZpeF0nKTtp',
'Zih4KXtlLnByZXZlbnREZWZhdWx0KCk7Zml4VHgoeC5kYXRhc2V0LmZpeCl9fSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsZT0+e2lm',
'KGUudGFyZ2V0LmlkPT09J2ZpeEZvcm0nKXtlLnByZXZlbnREZWZhdWx0KCk7Zml4U2F2ZShlLnRhcmdldCl9fSk7CmNvbnN0IExJU1RTPXtiYWw6YmFsVGFi',
'bGUsaXRlbXM6aXRlbXNUYWJsZSxzdG9jazpzdG9ja1RhYmxlLGxvZzpsb2dUYWJsZSxsYWJlbHM6bGFiZWxHcmlkLHRjYXQ6dGNUYWJsZX07CmNvbnN0IHJl',
'bGlzdD0oKT0+eyQoJyNsaXN0JykuaW5uZXJIVE1MPUxJU1RTW3ZpZXddKCk7aWYodmlldz09PSdsYWJlbHMnKWRyYXdRUigpfTsKd2luZG93LkJCSD17c2F2',
'ZUJyYW5kOnA9PndpbmRvdy5CQlUmJiFCQlUuY2FuKCdhZG1pbicpP1Byb21pc2UucmVzb2x2ZShmYWxzZSk6c2F2ZUJyYW5kKHtjb21wYW55OmJyYW5kLmNv',
'bXBhbnksdGl0bGU6YnJhbmQudGl0bGUsbG9nbzpicmFuZC5sb2dvLHByZWZzOnB9KSxnbzprPT5nbyhrKSxzYXZlVXNlcnM6dT0+c2F2ZUJyYW5kKHtjb21w',
'YW55OmJyYW5kLmNvbXBhbnksdGl0bGU6YnJhbmQudGl0bGUsbG9nbzpicmFuZC5sb2dvLHVzZXJzOnV9KSx0b2FzdDptPT50b2FzdChtKSxwYWdlczooKT0+',
'UEFHRVN9Owpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdiYnAnLCgpPT57aWYod2luZG93LkJCVSYmIUJCVS5wYWdlKHZpZXcpKXZpZXc9J2Rhc2gnO3Jl',
'bmRlcigpfSk7ZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignYmJwLWxvZ2luJywoKT0+e3ZpZXc9J2Rhc2gnO3JlbmRlcih0cnVlKX0pO2RvY3VtZW50LmFk',
'ZEV2ZW50TGlzdGVuZXIoJ2JicC1zb2Z0JywoKT0+cmVuZGVyKCkpOwpjb25zdCBhcm09KGIsdCk9PntpZihiLmRhdGFzZXQuYXJtZWQpcmV0dXJuIHRydWU7',
'Yi5kYXRhc2V0LmFybWVkPTE7Yi50ZXh0Q29udGVudD10O3JldHVybiBmYWxzZX07CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxhc3luYyBl',
'PT57CiAgY29uc3QgYj1lLnRhcmdldC5jbG9zZXN0KCdidXR0b24nKTtpZighYilyZXR1cm47Y29uc3QgZD1iLmRhdGFzZXQ7CiAgaWYoZC5tZSlCQlUubWUo',
'KTtlbHNlIGlmKGQuc2t5KXRvZ2dsZVNreSgpO2Vsc2UgaWYoZC5sYW5nKXtCQkwudG9nZ2xlKCk7JCgnI2RsZycpLmNsb3NlKCk7cmVuZGVyKCl9CiAgZWxz',
'ZSBpZihkLmdvKWdvKGQuZ28pOwogIGVsc2UgaWYoZC5maWx0ZXIpe2ZpbHRlcj1maWx0ZXI9PT1kLmZpbHRlcj8nJzpkLmZpbHRlcjtyZW5kZXIodHJ1ZSl9',
'CiAgZWxzZSBpZihkLml0ZW0pc2hvd0l0ZW0oZC5pdGVtKTsKICBlbHNlIGlmKGQucGFnZSl7dWkucGFnZSs9K2QucGFnZTtMSVNUU1t2aWV3XT9yZWxpc3Qo',
'KTpyZW5kZXIoKX0KICBlbHNlIGlmKGQudHQpe2RpcnR5PWZhbHNlO3VpLnR4VHlwZT1kLnR0O3JlbmRlcigpfQogIGVsc2UgaWYoZC5hY3Q9PT0nY2xvc2Un',
'KSQoJyNkbGcnKS5jbG9zZSgpOwogIGVsc2UgaWYoZC5hY3Q9PT0nbmV3aXRlbScpaXRlbUZvcm0oKTsKICBlbHNlIGlmKGQuYWN0PT09J2VkaXRpdGVtJylp',
'dGVtRm9ybShCWVtkLmlkXSk7CiAgZWxzZSBpZihkLmFjdD09PSd0eGZvcicpe3VpLnR4SXRlbT1kLmlkO3VpLnR4V2g9dmlldz09PSdjb3VudCc/dWkuY3do',
'OnVpLnR4V2g7JCgnI2RsZycpLmNsb3NlKCk7Z28oJ21vdmUnKX0KICBlbHNlIGlmKGQuYWN0PT09J2NhbScpc3RhcnRDYW0oKTsKICBlbHNlIGlmKGQuYWN0',
'PT09J3Jlc2V0Jyl7dWkuZG9uZT17fTt1aS5jdXI9bnVsbDtrZWVwKCk7cmVuZGVyKCl9CiAgZWxzZSBpZihkLmFjdD09PSdzaGVldCcpc2hlZXQoKTsKICBl',
'bHNlIGlmKGQuYWN0PT09J3ByaW50Jylkb1ByaW50KCk7CiAgZWxzZSBpZihkLmFjdD09PSduZXdjdXN0Jyl7Y2Y9e3dobzonJyxoYW5kOnVpLndob3x8Jycs',
'ZGF0ZTp0b2RheSgpLG5vdGVzOicnLGxpbmVzOlt7bmFtZTonJyxjb2RlOicnLHNlcmlhbDonJyxxdHk6MSxjb25kOkNPTkRTWzBdLHBob3RvOicnfV19O2Ry',
'YXdDRigpfQogIGVsc2UgaWYoZC5hY3Q9PT0nYWRkbGluZScpe2NmLmxpbmVzLnB1c2goe25hbWU6JycsY29kZTonJyxzZXJpYWw6JycscXR5OjEsY29uZDpD',
'T05EU1swXSxwaG90bzonJ30pO2RyYXdDRigpfQogIGVsc2UgaWYoZC5ybWxpbmUhPT11bmRlZmluZWQpe2NmLmxpbmVzLnNwbGljZSgrZC5ybWxpbmUsMSk7',
'ZHJhd0NGKCl9CiAgZWxzZSBpZihkLmFjdD09PSd0Y25ldycpdGNFZGl0KG51bGwpOwogIGVsc2UgaWYoZC5hY3Q9PT0ndGNpbXAnKXRjSW1wRGxnKCk7CiAg',
'ZWxzZSBpZihkLmFjdD09PSd0Y3BhcnNlJyl0Y1ByZXZpZXcoKTsKICBlbHNlIGlmKGQuYWN0PT09J3RjdG1wbCcpY3N2KCd0b29scy10ZW1wbGF0ZS5jc3Yn',
'LFtbJ9in2YTYtdmG2YEnLCfYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK2YQnLCfYudiv2K8g2KfZhNmC2LfYuScsJ9in2YTYudiv2K8nLCfYp9mE2YXZiNmC',
'2LknLCfYp9mE2K3Yp9mE2KknLCfYp9mE2YXYrdiq2YjZitin2KonLCfZhdmE2KfYrdi42KfYqiddLFsn2YXZgdin2KrZititINio2YTYr9mKJywn2LfZgtmF',
'IDEgLSDZhdmI2K/ZitmEIEEnLCcxMicsJzEnLCfYr9mI2YTYp9ioIDMnLCdVc2VkICYgV29ya2luZycsJ9mF2YYgNiDYpdmE2YkgMzIg2YXZhNmFJywnJ10s',
'WyfZhdmB2KfYqtmK2K0g2KjZhNiv2YonLCfYt9mC2YUgMiAtINmF2YjYr9mK2YQgQicsJzknLCcxJywn2K/ZiNmE2KfYqCAzJywnVXNlZCAmIFdvcmtpbmcn',
'LCcnLCcnXSxbJ9mF2YHZgycsJ9i52KfYr9mKIDYg2YXZhNmFJywnMScsJzUnLCfYsdmBIDInLCdOZXcgLyBVbnVzZWQnLCcnLCcnXV0pCiAgZWxzZSBpZihk',
'LmFjdD09PSd0Y2dvJyl7aWYoIXRjSW1wPy5sZW5ndGgpcmV0dXJuO2IuZGlzYWJsZWQ9dHJ1ZTtpZihhd2FpdCB3cml0ZUJ1bGsoJ3RjYXQnLHRjSW1wKSl7',
'dGNJbXA9bnVsbDskKCcjZGxnJykuY2xvc2UoKTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYp9iz2KrZitix2KfYryDYp9mE2YLYp9im2YXYqScpfWVsc2UgYi5k',
'aXNhYmxlZD1mYWxzZX0KICBlbHNlIGlmKGQuYWN0PT09J3RjY3N2Jyljc3YoJ3Rvb2xzLWNhdGFsb2cuY3N2JyxbWydDb2RlJywnSXRlbScsJ01vZGVsJywn',
'UGllY2VzJywnUXR5JywnTG9jYXRpb24nLCdDb25kaXRpb24nLCdDb250ZW50cycsJ05vdGVzJywnT3V0IHdpdGgnXSwuLi50Y1VuaXRzKCkubWFwKHU9Plt1',
'Lm5vLHUuaXRlbSx1Lm1vZGVsLHUucGllY2VzLHUucXR5LHUubG9jLHUuY29uZCx1LmNvbnRlbnRzLHUubm90ZXMsdGNPdXQodSk/Lndob3x8JyddKV0pCiAg',
'ZWxzZSBpZihkLmFjdD09PSd0Y2xwcmludCcpZG9QcmludCh0Y1JlcG9ydCgnbGFiZWxzJykpOwogIGVsc2UgaWYoZC5hY3Q9PT0ndGNjcHJpbnQnKWRvUHJp',
'bnQodGNSZXBvcnQoJ2NvdW50JykpOwogIGVsc2UgaWYoZC5hY3Q9PT0ndGNsd29yZCcpZG9Xb3JkKHRjUmVwb3J0KCdsYWJlbHMnKSwndG9vbHMtbGFiZWxz',
'LmRvY3gnKTsKICBlbHNlIGlmKGQuYWN0PT09J3RjY3dvcmQnKWRvV29yZCh0Y1JlcG9ydCgnY291bnQnKSwndG9vbHMtY291bnQtc2hlZXQuZG9jeCcpOwog',
'IGVsc2UgaWYoZC50Y3ZpZXcpdGNWaWV3KGQudGN2aWV3KTsKICBlbHNlIGlmKGQudGNlZGl0KXRjRWRpdChkLnRjZWRpdCk7CiAgZWxzZSBpZihkLnRjZGVs',
'KXtpZighYXJtKGIsJ9iq2KPZg9mK2K8g2KfZhNit2LDZgScpKXJldHVybjtpZihhd2FpdCB3cml0ZSgndGNhdCcsZC50Y2RlbCxudWxsKSl7JCgnI2RsZycp',
'LmNsb3NlKCk7cmVuZGVyKCl9fQogIGVsc2UgaWYoZC50Y3Bhc3Mpe2NvbnN0IHU9ZXh0cmEudGNhdC5maW5kKHg9PnguaWQ9PT1kLnRjcGFzcyk7aWYodSl7',
'dWkudHByZT17Y29kZTp1Lm5vLG5hbWU6dS5pdGVtKyh1Lm1vZGVsPycgLSAnK3UubW9kZWw6JycpfTskKCcjZGxnJykuY2xvc2UoKTtnbygndG9vbHMnKX19',
'CiAgZWxzZSBpZihkLnRjcG5nKXtjb25zdCB1PWV4dHJhLnRjYXQuZmluZCh4PT54LmlkPT09ZC50Y3BuZyk7aWYodSlxckNhbnZhcyh0Y1BheSh1KSw2MDAp',
'LnRvQmxvYihibD0+c2F2ZSgnUVItJyt1Lm5vKycucG5nJyxibCkpfQogIGVsc2UgaWYoZC50Y3Bybil7Y29uc3QgdT1leHRyYS50Y2F0LmZpbmQoeD0+eC5p',
'ZD09PWQudGNwcm4pO2lmKHUpZG9QcmludCh0Y1JlcG9ydCgnbGFiZWxzJyxbdV0pKX0KICBlbHNlIGlmKGQuY3ZpZXcpdmlld0N1c3QoZC5jdmlldyk7CiAg',
'ZWxzZSBpZihkLmNwcmludCl7Y29uc3QgYz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWQuY3ByaW50KTtpZihjKWRvUHJpbnQoY3VzdFJlcG9ydChjKSl9',
'CiAgZWxzZSBpZihkLmN3b3JkKXtjb25zdCBjPWV4dHJhLmN1c3QuZmluZCh4PT54LmlkPT09ZC5jd29yZCk7aWYoYylkb1dvcmQoY3VzdFJlcG9ydChjKSwn',
'Y3VzdG9keS0nK2Mubm8rJy5kb2N4Jyl9CiAgZWxzZSBpZihkLmNjb3B5KWNvcHlSZXBvcnQoKTsKICBlbHNlIGlmKGQuY2JhY2spe2NvbnN0W2lkLGtdPWQu',
'Y2JhY2suc3BsaXQoJ3wnKSxjPWV4dHJhLmN1c3QuZmluZCh4PT54LmlkPT09aWQpO2lmKGMpe2IuZGlzYWJsZWQ9dHJ1ZTtjb25zdCBsaW5lcz1jLmxpbmVz',
'Lm1hcCgobCxpKT0+aT09PStrP3suLi5sLGJhY2s6dG9kYXkoKX06bCk7aWYoYXdhaXQgd3JpdGUoJ2N1c3QnLGlkLHsuLi5jLGxpbmVzfSkpe3JlbmRlcigp',
'O3ZpZXdDdXN0KGlkKX19fQogIGVsc2UgaWYoZC5jZGVsKXtpZighYXJtKGIsJ9iq2KPZg9mK2K8g2K3YsNmBINin2YTYs9mG2K8nKSlyZXR1cm47Y29uc3Qg',
'Yz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWQuY2RlbCk7aWYoYyYmYXdhaXQgd3JpdGUoJ2N1c3QnLGMuaWQsbnVsbCkpeyQoJyNkbGcnKS5jbG9zZSgp',
'O3JlbmRlcigpfX0KICBlbHNlIGlmKGQuYWN0PT09J2NvcHknKWNvcHlSZXBvcnQoKTsKICBlbHNlIGlmKGQuZGVseWVhcilkZWxQYXN0KGQuZGVseWVhcik7',
'CiAgZWxzZSBpZihkLmFjdD09PSd3b3JkJylkb1dvcmQoKTsKICBlbHNlIGlmKGQuYWN0PT09J3hscycpZG9Dc3YoKTsKICBlbHNlIGlmKGQuYWN0PT09J25v',
'bG9nbycpe2IuZGlzYWJsZWQ9dHJ1ZTthd2FpdCBzYXZlQnJhbmQoey4uLmJyYW5kLGxvZ286Jyd9KTtyZW5kZXIoKX0KICBlbHNlIGlmKGQuYWN0PT09J2Nz',
'dlN0b2NrJyljc3YoJ3N0b2NrLmNzdicsW1snSUQnLCdJdGVtIENvZGUnLCdEZXNjcmlwdGlvbicsJ1VuaXQnLCdBQkVTTycsJ0FFU08nLCdUb3RhbCcsJ1N0',
'YXR1cyddLC4uLklURU1TLm1hcChpPT5baS5pZCxpLmNvZGUsaS5uYW1lLGkudW5pdCxhdihpLmlkLCdBQkVTTycpLGF2KGkuaWQsJ0FFU08nKSxhdihpLmlk',
'KSxzdGF0dXMoaSldKV0pOwogIGVsc2UgaWYoZC5hY3Q9PT0nY3N2TG9nJyljc3YoJ3RyYW5zYWN0aW9ucy5jc3YnLFtbJ0RhdGUnLCdUeXBlJywnSXRlbSBJ',
'RCcsJ0l0ZW0gQ29kZScsJ1dhcmVob3VzZScsJ1F0eScsJ1JlZiBOLicsJ1JlY2VpdmVkIEJ5JywnSGFuZGVkIE92ZXIgQnknLCdDb25kaXRpb24nLCdTZXJp',
'YWwnLCdMb2NhdGlvbicsJ1RyYW5zZmVyIFJlZicsJ1JlbWFya3MnLCdFbnRlcmVkIEJ5JywnRW50ZXJlZCBBdCddLC4uLlsuLi5UWCwuLi5oaXN0LC4uLlBB',
'U1RdLm1hcCh0PT5bdC5kYXRlLHQudHlwZSx0Lml0ZW0sQllbdC5pdGVtXT8uY29kZSx0LndoLHQucXR5LHQucmVmLHQucmVjdix0LmhhbmQsdC5jb25kLHQu',
'c2VyaWFsLHQubG9jLHQueHJlZix0Lm5vdGVzLHQuYnl8fCcnLHQudHN8fCcnXSldKTsKICBlbHNlIGlmKGQuYWN0PT09J2NzdkJhbCcpY3N2QmFsKCk7CiAg',
'ZWxzZSBpZihkLmFjdD09PSd0b2xvZycpeyQoJyNkbGcnKS5jbG9zZSgpO3VpLmhpc3RRPWQucXx8Jyc7dWkucGFnZT0wO2dvKCdsb2cnKX0KICBlbHNlIGlm',
'KGQuYWN0PT09J2NzdlJlcCcpY3N2KCdjb25zdW1wdGlvbi0nK3VpLm1vbnRoKycuY3N2JyxbWydJdGVtIElEJywnSXRlbSBDb2RlJywnRGVzY3JpcHRpb24n',
'LCdJc3N1ZWQnLCdSZXR1cm5lZCcsJ05ldCcsJ1lURCcsJ01vbnRobHkgYXZnJywnU3RvY2snLCdNb250aHMgb2YgY292ZXInXSwuLi5yZXBvcnQoKS5tYXAo',
'cj0+W3IuaS5pZCxyLmkuY29kZSxyLmkubmFtZSxyLmlzcyxyLnJldCxyLm5ldCxyLnl0ZCwrci5hdmcudG9GaXhlZCgyKSxyLnN0LHIuY292ZXI9PW51bGw/',
'Jyc6K3IuY292ZXIudG9GaXhlZCgxKV0pXSk7CiAgZWxzZSBpZihkLnNpZ24pe2NvbnN0IHQ9ZXh0cmEudHguZmluZCh4PT54LmlkPT09ZC5zaWduKTtpZih0',
'KXtiLmRpc2FibGVkPXRydWU7Y29uc3QgbGVncz10LnhyZWY/ZXh0cmEudHguZmlsdGVyKHg9PngueHJlZj09PXQueHJlZiYmeC5pdGVtPT09dC5pdGVtKTpb',
'dF0saWRzPWxlZ3MubWFwKHg9PnguaWQpLHJvbGU9QkJVLnVzZXIoKT8ucm9sZTtsZXQgb2s9ZmFsc2U7CiAgICBpZihyb2xlPT09J2VsZWN0cmljYWwnKW9r',
'PWF3YWl0IHNoZWV0T3AoJ3NpZ25FbGVjdHJpY2FsJyxbaWRzXSk7CiAgICBlbHNlIGlmKHJvbGU9PT0na2VlcGVyJ3x8cm9sZT09PSdhZG1pbicpe2lmKCFT',
'dHJpbmcodC53c2lnKS5zdGFydHNXaXRoKCdZZXMnKSlvaz1hd2FpdCBzaGVldE9wKCdzaWduV2FyZWhvdXNlJyxbaWRzXSk7ZWxzZXtjb25zdCB1aWQ9cHJv',
'bXB0KCfYp9iz2YUg2YXYs9iq2K7Yr9mFINmF2LPYqtmE2YUg2KfZhNmD2YfYsdio2KfYoScpLHBpbj11aWQ/cHJvbXB0KCdQSU4g2YXYs9iq2YTZhSDYp9mE',
'2YPZh9ix2KjYp9ihJyk6bnVsbDtpZih1aWQmJnBpbilvaz1hd2FpdCBzaGVldE9wKCdzaWduRWxlY3RyaWNhbEJ5UGluJyxbaWRzLHVpZCxwaW5dKX19CiAg',
'ICBlbHNlIHRvYXN0KCfYtdmE2KfYrdmK2KrZgyDZhNinINiq2LPZhditINio2KfZhNiq2YjZgtmK2LknKTtiLmRpc2FibGVkPWZhbHNlO2lmKG9rKXJlbGlz',
'dCgpfX0KICBlbHNlIGlmKGQudm9pZCl7aWYoIWFybShiLCfYqtij2YPZitivINin2YTYpdmE2LrYp9ihJykpcmV0dXJuO2NvbnN0IHJlYXNvbj1wcm9tcHQo',
'J9in2YPYqtioINiz2KjYqCDYp9mE2KXZhNi62KfYoSAoMyDYo9it2LHZgSDYudmE2Ykg2KfZhNij2YLZhCknKTtpZighcmVhc29ufHxyZWFzb24udHJpbSgp',
'Lmxlbmd0aDwzKXtiLmRpc2FibGVkPWZhbHNlO3JldHVybiB0b2FzdCgn2LPYqNioINin2YTYpdmE2LrYp9ihINmF2LfZhNmI2KgnKX1iLmRpc2FibGVkPXRy',
'dWU7Y29uc3Qgb2s9YXdhaXQgc2hlZXRPcCgndm9pZFR4JyxbZC52b2lkLHJlYXNvbi50cmltKCldKTtiLmRpc2FibGVkPWZhbHNlO2lmKG9rKXJlbGlzdCgp',
'fQogIGVsc2UgaWYoZC5iYWNrKXtjb25zdCB0PWV4dHJhLnRvb2xzLmZpbmQoeD0+eC5pZD09PWQuYmFjayk7aWYodCl7Yi5kaXNhYmxlZD10cnVlO2F3YWl0',
'IHdyaXRlKCd0b29scycsdC5pZCx7Li4udCxiYWNrOnRvZGF5KCl9KTtyZW5kZXIoKX19Cn0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcs',
'ZT0+e2NvbnN0IHQ9ZS50YXJnZXQ7CiAgaWYoY2YmJnQuY2xvc2VzdCgnI2N1c3RGb3JtJykmJnQuZGF0YXNldC5mKXtpZih0LmRhdGFzZXQuaSE9PXVuZGVm',
'aW5lZCljZi5saW5lc1srdC5kYXRhc2V0LmldW3QuZGF0YXNldC5mXT10LnZhbHVlO2Vsc2UgY2ZbdC5kYXRhc2V0LmZdPXQudmFsdWV9CiAgaWYodC5jbG9z',
'ZXN0KCcjdHhGb3JtLCN0b29sRm9ybSwjY291bnRGb3JtLCNicmFuZEZvcm0nKSlkaXJ0eT10cnVlOwogIGlmKFsncScsJ2hpc3RRJywnbHEnLCd0cScsJ2Jx',
'J10uaW5jbHVkZXModC5pZCkpe3VpW3QuaWRdPXQudmFsdWU7dWkucGFnZT0wO3JlbGlzdCgpfQogIGlmKHQubmFtZT09PSdza3UnKWhpbnQoKTsKfSk7CmRv',
'Y3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsYXN5bmMgZT0+e2NvbnN0IHQ9ZS50YXJnZXQ7CiAgaWYoY2YmJnQuY2xvc2VzdCgnI2N1c3RGb3Jt',
'JykmJnQuZGF0YXNldC5mJiZ0LnRhZ05hbWU9PT0nU0VMRUNUJyl7aWYodC5kYXRhc2V0LmkhPT11bmRlZmluZWQpY2YubGluZXNbK3QuZGF0YXNldC5pXVt0',
'LmRhdGFzZXQuZl09dC52YWx1ZTtlbHNlIGNmW3QuZGF0YXNldC5mXT10LnZhbHVlfQogIGlmKGNmJiZ0LmRhdGFzZXQucGhvdG8hPT11bmRlZmluZWQmJnQu',
'ZmlsZXNbMF0pe3RyeXtjb25zdCBkPWF3YWl0IHBob3RvU21hbGwodC5maWxlc1swXSksaWQ9dWlkKCdwaCcpO1BIW2lkXT1kO2NvbnN0IGw9Y2YubGluZXNb',
'K3QuZGF0YXNldC5waG90b107bC5waG90bz1pZDtsLmlzbmV3PXRydWU7ZHJhd0NGKCl9Y2F0Y2goeCl7dG9hc3QoJ9iq2LnYsNixINiq2KzZh9mK2LIg2KfZ',
'hNi12YjYsdipJyl9cmV0dXJufQogIGlmKHQuY2xvc2VzdCgnI3R4Rm9ybSwjdG9vbEZvcm0sI2NvdW50Rm9ybSwjYnJhbmRGb3JtJykpZGlydHk9dHJ1ZTsK',
'ICBpZih0LmlkPT09J3RjU2hlZXRTZWwnKXRjUGlja1NoZWV0KCt0LnZhbHVlKTsKICBlbHNlIGlmKHQuaWQ9PT0ndGNGaWxlJyYmdC5maWxlc1swXSl0Y0Zp',
'bGUodC5maWxlc1swXSk7CiAgZWxzZSBpZih0LmlkPT09J3Nob3QnJiZ0LmZpbGVzWzBdKXNob3QodC5maWxlc1swXSk7CiAgZWxzZSBpZih0LmlkPT09J2N3',
'aCcpe3VpLmN3aD10LnZhbHVlO2tlZXAoKTt0LmJsdXIoKTtyZW5kZXIoKX0KICBlbHNlIGlmKHQuaWQ9PT0nc3RhdHVzJyl7dWkuc3RhdHVzPXQudmFsdWU7',
'dWkucGFnZT0wO3JlbGlzdCgpfQogIGVsc2UgaWYodC5pZD09PSdmaWx0ZXInKXtmaWx0ZXI9dC52YWx1ZTt1aS5wYWdlPTA7cmVsaXN0KCl9CiAgZWxzZSBp',
'Zih0LmlkPT09J21vbnRoJyYmdC52YWx1ZSl7dWkubW9udGg9dC52YWx1ZTt1aS5wYWdlPTA7dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZih0LmlkPT09',
'J3JlcFdoJyl7dWkucmVwV2g9dC52YWx1ZTt1aS5wYWdlPTA7dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZihbJ3BUeXBlJywncE1vbnRoJywncFdoJywn',
'cExvYycsJ2JsaW5kJywncFBlcnNvbicsJ3BBY3RpdmUnXS5pbmNsdWRlcyh0LmlkKSl7dWlbdC5pZF09dC50eXBlPT09J2NoZWNrYm94Jz90LmNoZWNrZWQ6',
'dC52YWx1ZTt0LmJsdXIoKTtyZW5kZXIoKX0KICBlbHNlIGlmKHQuaWQ9PT0nbG9nb0ZpbGUnJiZ0LmZpbGVzWzBdKWxvYWRMb2dvKHQuZmlsZXNbMF0pOwog',
'IGVsc2UgaWYodC5pZD09PSdwYXN0RmlsZScmJnQuZmlsZXNbMF0pe2ltcG9ydFBhc3QodC5maWxlc1swXSk7dC52YWx1ZT0nJ30KICBlbHNlIGlmKHQuaWQ9',
'PT0neWVhcicpe3VpLnllYXI9dC52YWx1ZTt0LmJsdXIoKTtyZW5kZXIoKX0KICBlbHNlIGlmKHQuZGF0YXNldD8ucGYpe2lmKHQuZGF0YXNldC5wZj09PSdh',
'bGwnKXt1aS5wZi5hbGw9dC5jaGVja2VkO3VpLnBhZ2U9MDtyZW5kZXIoKX1lbHNle3BmU2V0KHQuZGF0YXNldC5wZix0LnZhbHVlKX19CiAgZWxzZSBpZih0',
'LmlkPT09J21vcmVUeXBlJyYmdC52YWx1ZSl7dWkudHhUeXBlPXQudmFsdWU7dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZih0LmZvcm0/LmlkPT09J3R4',
'Rm9ybScmJnQubmFtZT09PSd3aCcpdWkudHhXaD10LnZhbHVlOwp9KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBlPT57CiAg',
'ZS5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IGY9ZS50YXJnZXQsdj1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGYpKSxidG49Zi5xdWVyeVNlbGVj',
'dG9yKCdidXR0b246bm90KFt0eXBlPWJ1dHRvbl0pJyk7CiAgaWYoYnRuPy5kaXNhYmxlZClyZXR1cm47CiAgaWYoZi5pZD09PSdjdXN0Rm9ybScpe2F3YWl0',
'IHNhdmVDRihmLGJ0bik7cmV0dXJufQogIGlmKGYuaWQ9PT0nYnJhbmRGb3JtJyl7YnRuLmRpc2FibGVkPXRydWU7ZG9jdW1lbnQuYWN0aXZlRWxlbWVudC5i',
'bHVyKCk7aWYoYXdhaXQgc2F2ZUJyYW5kKHtjb21wYW55OnYuY29tcGFueS50cmltKCksdGl0bGU6di50aXRsZS50cmltKCksbG9nbzpicmFuZC5sb2dvfSkp',
'e2RpcnR5PWZhbHNlO3JlbmRlcigpO3RvYXN0KCfYqtmFINin2YTYrdmB2LgnKX1lbHNlIGJ0bi5kaXNhYmxlZD1mYWxzZTtyZXR1cm59CiAgaWYoZi5pZD09',
'PSdjb2RlRm9ybScpe2NvbnN0IGM9JCgnI2NvZGUnKS52YWx1ZTtpZihjKWZvdW5kKGMpO3JldHVybn0KICBpZihmLmlkPT09J2NvdW50Rm9ybScpewogICAg',
'Y29uc3QgaWQ9dWkuY3VyLHc9dWkuY3doLHN5cz1hdihpZCx3KSxhY3Q9bnVtKHYuYWN0dWFsKTtpZighdi53aG8pcmV0dXJuIHRvYXN0KCfYp9iu2KrYsSDY',
'p9mE2YLYp9im2YUg2KjYp9mE2KzYsdivJyk7CiAgICBpZihHUylhd2FpdCByZWZyZXNoKCk7CiAgICBpZihhdihpZCx3KSE9PW51bShmLmRhdGFzZXQuc3lz',
'KSl7ZGlydHk9ZmFsc2U7cmVuZGVyKCk7cmV0dXJuIHRvYXN0KCfYp9mE2LHYtdmK2K8g2KfYqti62YrYsSDZiNij2YbYqiDYqNiq2KzYsdivLiDYsdin2KzY',
'uSDYp9mE2LHYtdmK2K8g2KfZhNis2K/ZitivINmI2KPYudivINin2YTYudivJyl9CiAgICBidG4uZGlzYWJsZWQ9dHJ1ZTt1aS53aG89di53aG87ZG9jdW1l',
'bnQuYWN0aXZlRWxlbWVudC5ibHVyKCk7CiAgICBjb25zdCBhZGo9e3R5cGU6YWN0PnN5cz8nU3RvY2sgQWRqdXN0bWVudCAoKyknOidTdG9jayBBZGp1c3Rt',
'ZW50ICgtKScsaXRlbTppZCx3aDp3LHF0eTpNYXRoLmFicyhhY3Qtc3lzKSxyZWN2OnYud2hvLGhhbmQ6di53aG8sd3NpZzonWWVzIC0g2YbYudmFJyxlc2ln',
'OidZZXMgLSDZhti52YUnLG5vdGVzOifYrNix2K8gUVInfTsKICAgIGlmKGFjdCE9PXN5cyYmIShHUz9hd2FpdCBzaGVldE9wKCdzYXZlVHgnLFtbey4uLmZ1',
'bGwoYWRqKSxpZDp1aWQoJ3QnKX1dLHtpdGVtOmlkLHdoOncsc3lzfV0pOmF3YWl0IGFkZFR4KGFkaikpKXtidG4uZGlzYWJsZWQ9ZmFsc2U7cmV0dXJufQog',
'ICAgZGlydHk9ZmFsc2U7dWkuZG9uZVtpZCsnfCcrd109e3N5cyxhY3R9O3VpLmN1cj1udWxsO2tlZXAoKTtyZW5kZXIoKTt0b2FzdChhY3Q9PT1zeXM/J9in',
'2YTYsdi12YrYryDZhdi32KfYqNmCJzon2KrZhSDYqtiz2KzZitmEINiq2LPZiNmK2Kkg2KfZhNis2LHYrycpOwogIH0KICBpZihmLmlkPT09J3R4Rm9ybScp',
'ewogICAgY29uc3QgaT1maW5kSXRlbSh2LnNrdSkscT1udW0odi5xdHkpLHQ9dWkudHhUeXBlLHc9di53aDsKICAgIGlmKCFpKXJldHVybiB0b2FzdCgn2KfY',
'rtiq2LEg2LXZhtmB2YvYpyDYtdit2YrYrdmL2KcnKTtpZihxPD0wKXJldHVybiB0b2FzdCgn2KfZhNmD2YXZitipINmK2KzYqCDYo9mGINiq2LLZitivINi5',
'2YYg2LXZgdixJyk7CiAgICBpZighdi5yZWN2fHwhdi5oYW5kKXJldHVybiB0b2FzdCgn2KfYrtiq2LEg2KfZhNmF2LPYqtmE2YUg2YjYp9mE2YXZj9iz2YTZ',
'kNmR2YUnKTsKICAgIGNvbnN0IHM9U1RbaS5pZCsnfCcrd10saGF2ZT10PT09J1JlbGVhc2UgZnJvbSBJbnNwZWN0aW9uJz9zLmluc3A6dD09PSdSZXR1cm4g',
'ZnJvbSBSZXBhaXInP3MucmVwOnQ9PT0nRGFtYWdlZCBEaXNwb3NhbCc/cy5kYW06KFRZUEVTW3RdWzFdPDB8fHQ9PT0nVHJhbnNmZXInKT9zLmF2OkluZmlu',
'aXR5OwogICAgaWYocT5oYXZlKXJldHVybiB0b2FzdCgn2KfZhNmD2YXZitipINij2YPYqNixINmF2YYg2KfZhNmF2KrYp9itICgnK2ZtdChoYXZlKSsnKScp',
'OwogICAgYnRuLmRpc2FibGVkPXRydWU7dWkud2hvPXYuaGFuZDtrZWVwKCk7ZG9jdW1lbnQuYWN0aXZlRWxlbWVudC5ibHVyKCk7CiAgICBjb25zdCBkb2M9',
'e2l0ZW06aS5pZCx3aDp3LHF0eTpxLGRhdGU6di5kYXRlLHJlZjp2LnJlZi50cmltKCkscmVjdjp2LnJlY3YsaGFuZDp2LmhhbmQsY29uZDp2LmNvbmQsc2Vy',
'aWFsOnYuc2VyaWFsLnRyaW0oKSxsb2M6di5sb2MudHJpbSgpLG5vdGVzOnYubm90ZXMudHJpbSgpLHdzaWc6di53c2lnPydZZXMgLSDZhti52YUnOidObyAt',
'INmE2KcnLGVzaWc6di5lc2lnPydZZXMgLSDZhti52YUnOidObyAtINmE2KcnfTsKICAgIGxldCBvazsKICAgIGlmKHQ9PT0nVHJhbnNmZXInKXtjb25zdCB4',
'cmVmPXVpZCgnVFItJykudG9VcHBlckNhc2UoKTtjb25zdCBvdXQ9ey4uLmRvYyx0eXBlOidUcmFuc2ZlciBPdXQnLHhyZWZ9LGlubj17Li4uZG9jLHR5cGU6',
'J1RyYW5zZmVyIEluJyx3aDpXSC5maW5kKHg9PnghPT13KSx4cmVmfTtpZihHUylvaz1hd2FpdCBzaGVldE9wKCdzYXZlVHgnLFtbey4uLmZ1bGwob3V0KSxp',
'ZDp1aWQoJ3QnKX0sey4uLmZ1bGwoaW5uKSxpZDp1aWQoJ3QnKX1dXSk7ZWxzZXtjb25zdCBmaXJzdD11aWQoJ3QnKTtvaz1hd2FpdCB3cml0ZSgndHgnLGZp',
'cnN0LGZ1bGwob3V0KSk7aWYob2smJiFhd2FpdCBhZGRUeChpbm4pKXthd2FpdCB3cml0ZSgndHgnLGZpcnN0LG51bGwpO29rPWZhbHNlfX19CiAgICBlbHNl',
'IG9rPWF3YWl0IGFkZFR4KHsuLi5kb2MsdHlwZTp0fSk7CiAgICBpZihvayl7ZGlydHk9ZmFsc2U7dWkudHhJdGVtPScnO3JlbmRlcigpO3RvYXN0KCfYqtmF',
'INiq2LPYrNmK2YQgJyt0bmFtZSh0KSl9ZWxzZSBidG4uZGlzYWJsZWQ9ZmFsc2U7CiAgfQogIGlmKGYuaWQ9PT0naXRlbUZvcm0nKXsKICAgIGNvbnN0IGlk',
'PWYuZGF0YXNldC5pZCxvbGQ9QllbaWRdO2lmKElURU1TLnNvbWUoeD0+eC5pZCE9PWlkJiZ4LmNvZGUudG9Mb3dlckNhc2UoKT09PXYuY29kZS50cmltKCku',
'dG9Mb3dlckNhc2UoKSkmJihmLmRhdGFzZXQubmV3fHxvbGQuY29kZSE9PXYuY29kZS50cmltKCkpKXJldHVybiB0b2FzdCgn2YfYsNinINin2YTZg9mI2K8g',
'2YXYs9iq2K7Yr9mFINmF2YYg2YLYqNmEJyk7CiAgICBjb25zdCBwPXsuLi4ob2xkfHx7bnU6J04nLG9wZW5BOm51bSh2Lm9wZW5BKSxvcGVuQjpudW0odi5v',
'cGVuQil9KSxpZCxjb2RlOnYuY29kZS50cmltKCksbmFtZTp2Lm5hbWUudHJpbSgpLHVuaXQ6di51bml0LnRyaW0oKSxsb2NBOnYubG9jQS50cmltKCksbG9j',
'Qjp2LmxvY0IudHJpbSgpLG1pbjp2Lm1pbj09PScnP251bGw6bnVtKHYubWluKX07CiAgICBidG4uZGlzYWJsZWQ9dHJ1ZTtpZihhd2FpdCB3cml0ZSgncGFy',
'dHMnLGlkLHApKXskKCcjZGxnJykuY2xvc2UoKTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYp9mE2K3Zgdi4Jyl9ZWxzZSBidG4uZGlzYWJsZWQ9ZmFsc2U7CiAg',
'fQogIGlmKGYuaWQ9PT0ndG9vbEZvcm0nKXsKICAgIGlmKCF2LndobylyZXR1cm4gdG9hc3QoJ9in2K7YqtixINin2YTZhdiz2KrZhNmFJyk7YnRuLmRpc2Fi',
'bGVkPXRydWU7ZG9jdW1lbnQuYWN0aXZlRWxlbWVudC5ibHVyKCk7CiAgICBpZihhd2FpdCB3cml0ZSgndG9vbHMnLHVpZCgnYycpLHsuLi52LGJhY2s6Jyd9',
'KSl7ZGlydHk9ZmFsc2U7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg2KrYs9is2YrZhCDYp9mE2LnZh9iv2KknKX1lbHNlIGJ0bi5kaXNhYmxlZD1mYWxzZTsKICB9',
'Cn0pOwokKCcjZGxnJykuYWRkRXZlbnRMaXN0ZW5lcignY2xvc2UnLCgpPT57JCgnI2RsZycpLmNsYXNzTmFtZT0nJztjZj1udWxsfSk7CmNvbXB1dGUoKTty',
'ZW5kZXIoKTtib290KCk7Cn0pKCk7Cjwvc2NyaXB0Pgo8c2NyaXB0PgovKiBzb2xhciBmYXJtIHNjZW5lICovCihmdW5jdGlvbigpewogIGNvbnN0IGVsPWRv',
'Y3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2RpdicpO2VsLmlkPSdza3knO2VsLnNldEF0dHJpYnV0ZSgnYXJpYS1oaWRkZW4nLCd0cnVlJyk7CiAgbGV0IFA9Jyc7',
'CiAgZm9yKGxldCByPTA7cjw3O3IrKyl7Y29uc3QgZD1yLzYseT00MjgrZCpkKjE2NSxoPTUrZCpkKjYyLHc9MTYrZCpkKjkyLGc9MytkKmQqMTAseDA9LSgo',
'ciozNyklTWF0aC5yb3VuZCh3K2cpKTsKICAgIGZvcihsZXQgeD14MDt4PDEwMTA7eCs9dytnKVArPWA8cmVjdCB4PSIke3gudG9GaXhlZCgxKX0iIHk9IiR7',
'eS50b0ZpeGVkKDEpfSIgd2lkdGg9IiR7dy50b0ZpeGVkKDEpfSIgaGVpZ2h0PSIke2gudG9GaXhlZCgxKX0iIHJ4PSIxLjUiLz5gOwogICAgUCs9YDxyZWN0',
'IHg9IjAiIHk9IiR7KHkraCkudG9GaXhlZCgxKX0iIHdpZHRoPSIxMDAwIiBoZWlnaHQ9IiR7KDErZCozKS50b0ZpeGVkKDEpfSIgZmlsbD0iIzBiMTUyNCIg',
'b3BhY2l0eT0iLjciLz5gfQogIGxldCBTdD0nJztmb3IobGV0IGk9MDtpPDQ2O2krKyl7Y29uc3QgYT0oaSo5MzAxKzQ5Mjk3KSUyMzMyODAvMjMzMjgwLGI9',
'KGkqNzkxOSsxMyklMjMzMjgwLzIzMzI4MDtTdCs9YDxjaXJjbGUgY2xhc3M9InR3IiBjeD0iJHsoYSoxMDAwKS50b0ZpeGVkKDApfSIgY3k9IiR7KGIqMzMw',
'KzEwKS50b0ZpeGVkKDApfSIgcj0iJHsoLjgrKGklMykqLjUpLnRvRml4ZWQoMSl9IiBmaWxsPSIjZmZmIiBzdHlsZT0iYW5pbWF0aW9uLWRlbGF5Oi0keyhp',
'JTcpKi40fXMiLz5gfQogIGVsLmlubmVySFRNTD1gPHN2ZyB2aWV3Qm94PSIwIDAgMTAwMCA2MDAiIHByZXNlcnZlQXNwZWN0UmF0aW89InhNaWRZTWF4IHNs',
'aWNlIiB4bWxucz0iaHR0cDpcL1wvd3d3LnczLm9yZy8yMDAwL3N2ZyI+CjxkZWZzPjxsaW5lYXJHcmFkaWVudCBpZD0ic2tOIiB4MT0iMCIgeTE9IjAiIHgy',
'PSIwIiB5Mj0iMSI+PHN0b3Agb2Zmc2V0PSIwIiBzdG9wLWNvbG9yPSIjMDUwYjFmIi8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjMTUyYTU1Ii8+',
'PC9saW5lYXJHcmFkaWVudD4KPGxpbmVhckdyYWRpZW50IGlkPSJza0QiIHgxPSIwIiB5MT0iMCIgeDI9IjAiIHkyPSIxIj48c3RvcCBvZmZzZXQ9IjAiIHN0',
'b3AtY29sb3I9IiMyZjdmZDgiLz48c3RvcCBvZmZzZXQ9IjEiIHN0b3AtY29sb3I9IiNiZmUzZmYiLz48L2xpbmVhckdyYWRpZW50Pgo8bGluZWFyR3JhZGll',
'bnQgaWQ9InNrVyIgeDE9IjAiIHkxPSIwIiB4Mj0iMCIgeTI9IjEiPjxzdG9wIG9mZnNldD0iLjI1IiBzdG9wLWNvbG9yPSIjM2EzYTg1IiBzdG9wLW9wYWNp',
'dHk9IjAiLz48c3RvcCBvZmZzZXQ9Ii43IiBzdG9wLWNvbG9yPSIjZTg3MjVhIiBzdG9wLW9wYWNpdHk9Ii44NSIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1j',
'b2xvcj0iI2ZmYzI1NSIvPjwvbGluZWFyR3JhZGllbnQ+CjxyYWRpYWxHcmFkaWVudCBpZD0ic3VuRyI+PHN0b3Agb2Zmc2V0PSIwIiBzdG9wLWNvbG9yPSIj',
'ZmZmNmM4Ii8+PHN0b3Agb2Zmc2V0PSIuMjUiIHN0b3AtY29sb3I9IiNmZmQ4NGEiIHN0b3Atb3BhY2l0eT0iLjk1Ii8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9w',
'LWNvbG9yPSIjZmZiMDAwIiBzdG9wLW9wYWNpdHk9IjAiLz48L3JhZGlhbEdyYWRpZW50Pgo8cmFkaWFsR3JhZGllbnQgaWQ9ImhnbCI+PHN0b3Agb2Zmc2V0',
'PSIwIiBzdG9wLWNvbG9yPSIjZmZiMzQ3IiBzdG9wLW9wYWNpdHk9Ii45Ii8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjZmY3YTNjIiBzdG9wLW9w',
'YWNpdHk9IjAiLz48L3JhZGlhbEdyYWRpZW50Pgo8bGluZWFyR3JhZGllbnQgaWQ9ImdyIiB4MT0iMCIgeTE9IjAiIHgyPSIwIiB5Mj0iMSI+PHN0b3Agb2Zm',
'c2V0PSIwIiBzdG9wLWNvbG9yPSIjMmQ0YTJhIi8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjMTYyNTEyIi8+PC9saW5lYXJHcmFkaWVudD4KPGxp',
'bmVhckdyYWRpZW50IGlkPSJwbiIgeDE9IjAiIHkxPSIwIiB4Mj0iMSIgeTI9IjEiPjxzdG9wIG9mZnNldD0iMCIgc3RvcC1jb2xvcj0iIzJhNWZhOCIvPjxz',
'dG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iIzExMmE1NSIvPjwvbGluZWFyR3JhZGllbnQ+PGZpbHRlciBpZD0iYmwiPjxmZUdhdXNzaWFuQmx1ciBzdGRE',
'ZXZpYXRpb249IjkiLz48L2ZpbHRlcj48L2RlZnM+CjxyZWN0IHdpZHRoPSIxMDAwIiBoZWlnaHQ9IjYwMCIgZmlsbD0idXJsKCNza04pIi8+CjxnIGNsYXNz',
'PSJzdGFycyI+JHtTdH08L2c+CjxyZWN0IGNsYXNzPSJsLWRheSIgd2lkdGg9IjEwMDAiIGhlaWdodD0iNjAwIiBmaWxsPSJ1cmwoI3NrRCkiLz4KPGcgY2xh',
'c3M9Im1vb24iPjxjaXJjbGUgcj0iMjYiIGZpbGw9IiNlZWYyZmYiLz48Y2lyY2xlIGN4PSI5IiBjeT0iLTYiIHI9IjIyIiBmaWxsPSIjZDhkZWY1IiBvcGFj',
'aXR5PSIuNSIvPjwvZz4KPGcgY2xhc3M9InN1biI+PGNpcmNsZSByPSIxMjAiIGZpbGw9InVybCgjc3VuRykiLz48Y2lyY2xlIHI9IjM0IiBmaWxsPSIjZmZm',
'M2IwIi8+PGNpcmNsZSBjbGFzcz0ic3VudyIgcj0iMzQiIGZpbGw9IiNmZjhhM2QiLz48L2c+CjxyZWN0IGNsYXNzPSJsLXdhcm0iIHdpZHRoPSIxMDAwIiBo',
'ZWlnaHQ9IjYwMCIgZmlsbD0idXJsKCNza1cpIi8+CjxnIGNsYXNzPSJjbG91ZHMiIGZpbGw9IiNmZmYiIGZpbHRlcj0idXJsKCNibCkiPjxnIGNsYXNzPSJj',
'bCI+PGVsbGlwc2UgY3g9IjIwMCIgY3k9IjEyMCIgcng9IjkwIiByeT0iMjAiLz48ZWxsaXBzZSBjeD0iMjUwIiBjeT0iMTA2IiByeD0iNjAiIHJ5PSIxOCIv',
'PjwvZz48ZyBjbGFzcz0iY2wgY2wyIj48ZWxsaXBzZSBjeD0iNTAwIiBjeT0iMjAwIiByeD0iMTEwIiByeT0iMjIiLz48ZWxsaXBzZSBjeD0iNDQwIiBjeT0i',
'MTkwIiByeD0iNjAiIHJ5PSIxNiIvPjwvZz48ZyBjbGFzcz0iY2wgY2wzIj48ZWxsaXBzZSBjeD0iNzAwIiBjeT0iNzAiIHJ4PSI4MCIgcnk9IjE2Ii8+PC9n',
'PjwvZz4KPHBhdGggZD0iTTAgNDIwIEwwIDM5MiBROTAgMzYyIDE4MCAzODYgVDM2MCAzODAgVDU2MCAzOTAgVDc2MCAzNzQgVDEwMDAgMzg4IEwxMDAwIDQy',
'MFoiIGZpbGw9IiMxYzJmM2QiIG9wYWNpdHk9Ii44NSIvPgo8ZWxsaXBzZSBjbGFzcz0iaGdsb3ciIGN4PSI1MDAiIGN5PSI0MjIiIHJ4PSI1MjAiIHJ5PSI4',
'MCIgZmlsbD0idXJsKCNoZ2wpIi8+CjxyZWN0IHk9IjQyMCIgd2lkdGg9IjEwMDAiIGhlaWdodD0iMTgwIiBmaWxsPSJ1cmwoI2dyKSIvPgo8ZyBjbGFzcz0i',
'cGFuZWxzIiBmaWxsPSJ1cmwoI3BuKSI+JHtQfTwvZz4KPC9zdmc+YDsKICBkb2N1bWVudC5ib2R5LnByZXBlbmQoZWwpOwogIHdpbmRvdy5fX3NreT1lbDsK',
'fSkoKTsKPC9zY3JpcHQ+CjxzY3JpcHQ+Ci8qID09PT09IFVJIGN1c3RvbWl6YXRpb24gKHNldHRpbmdzIGNvbnRyb2wgdGhlIHdob2xlIGludGVyZmFjZSkg',
'PT09PT0gKi8KKGZ1bmN0aW9uKCl7CmNvbnN0IFI9ZG9jdW1lbnQuZG9jdW1lbnRFbGVtZW50LCQ9KHMscj1kb2N1bWVudCk9PnIucXVlcnlTZWxlY3Rvcihz',
'KTsKY29uc3QgREVGPXttb2RlOidhdXRvJyxhY2M6JyNmNWI4MWYnLHcxOicjMmE3OGQ2Jyx3MjonI2ViNjgzNCcscmFpbDonIzEyMWEyZScsZm9udDoxMDAs',
'cmFkaXVzOjE0LGRlbnNlOmZhbHNlLGJnOidzY2VuZScsYmdQcmV2OidzY2VuZScsdmVpbDozMCxjbzo4NCxoaWRlUGc6W10sb3JkZXI6W10saGlkZVc6W10s',
'dGV4dHM6e319Owpjb25zdCBXSURHPVtbJ2twaScsJ9ij2LHZgtin2YUg2KfZhNmF2YTYrti1INin2YTYrtmF2LPYqSddLFsndGFua3MnLCfYtdit2Kkg2KfZ',
'hNmF2K7YstmI2YYgKNin2YTYrtiy2KfZhtin2KopJ10sWydkb251dCcsJ9it2KfZhNipINin2YTYo9i12YbYp9mBICjYp9mE2K/Yp9im2LHYqSknXSxbJ21v',
'bnRobHknLCfYp9mE2K3YsdmD2Kkg2KfZhNi02YfYsdmK2KknXSxbJ3RvcCcsJ9ij2YPYq9ixINin2YTYo9i12YbYp9mBINi12LHZgdmL2KcnXSxbJ2NyaXQn',
'LCfYo9i12YbYp9mBINmF2LPYqtmH2YTZg9ipINmI2LHYtdmK2K/Zh9inINmG2KfZgti1J10sWydwZW5kaW5nJywn2K3YsdmD2KfYqiDYqtit2KrYp9isINmF',
'2LHYp9is2LnYqSddXTsKY29uc3QgU0xPVFM9W1snZGF3bicsJ9i12KjYp9itICg1IOKAkyA4KSddLFsnZGF5Jywn2YbZh9in2LEgKDgg4oCTIDQ6MzApJ10s',
'WydkdXNrJywn2LrYsdmI2KggKDQ6MzAg4oCTIDcpJ10sWyduaWdodCcsJ9mE2YrZhCAoNyDigJMgNSknXV07CmNvbnN0IGVzYz12PT5TdHJpbmcodj8/Jycp',
'LnJlcGxhY2UoL1smPD4iJ10vZyxjPT4oeycmJzonJmFtcDsnLCc8JzonJmx0OycsJz4nOicmZ3Q7JywnIic6JyZxdW90OycsIiciOicmIzM5Oyd9W2NdKSk7',
'CmxldCBQPUpTT04ucGFyc2UoSlNPTi5zdHJpbmdpZnkoREVGKSkscGVuZD1mYWxzZSx0aW1lcj0wLGVkaXQ9ZmFsc2U7CmNvbnN0IHBob3Rvcz17fSx1cmxz',
'PXt9Owpjb25zdCBjbGVhbj1vPT57Y29uc3QgcD1KU09OLnBhcnNlKEpTT04uc3RyaW5naWZ5KERFRikpO2lmKG8mJnR5cGVvZiBvPT09J29iamVjdCcpe2Zv',
'cihjb25zdCBrIG9mIE9iamVjdC5rZXlzKERFRikpaWYob1trXSE9PXVuZGVmaW5lZCYmdHlwZW9mIG9ba109PT10eXBlb2YgREVGW2tdKXBba109b1trXTsK',
'ICBjb25zdCBjb2w9L14jWzAtOWEtZl17Nn0kL2k7Zm9yKGNvbnN0IGsgb2YgWydhY2MnLCd3MScsJ3cyJywncmFpbCddKWlmKCFjb2wudGVzdChwW2tdKSlw',
'W2tdPURFRltrXTsKICBwLmZvbnQ9TWF0aC5tYXgoODAsTWF0aC5taW4oMTMwLCtwLmZvbnR8fDEwMCkpO3AucmFkaXVzPU1hdGgubWF4KDAsTWF0aC5taW4o',
'MjYsK3AucmFkaXVzfHwwKSk7cC52ZWlsPU1hdGgubWF4KDAsTWF0aC5taW4oNzAsK3AudmVpbHx8MCkpO3AuY289TWF0aC5tYXgoNTUsTWF0aC5taW4oMTAw',
'LCtwLmNvfHw4NCkpOwogIGlmKCFbJ2F1dG8nLCdsaWdodCcsJ2RhcmsnXS5pbmNsdWRlcyhwLm1vZGUpKXAubW9kZT0nYXV0byc7aWYoIVsnc2NlbmUnLCdw',
'aG90bycsJ25vbmUnXS5pbmNsdWRlcyhwLmJnKSlwLmJnPSdzY2VuZSc7aWYoIVsnc2NlbmUnLCdwaG90byddLmluY2x1ZGVzKHAuYmdQcmV2KSlwLmJnUHJl',
'dj0nc2NlbmUnOwogIHAuaGlkZVBnPShwLmhpZGVQZ3x8W10pLmZpbHRlcih4PT50eXBlb2YgeD09PSdzdHJpbmcnJiZ4IT09J3NldHRpbmdzJyk7cC5vcmRl',
'cj0ocC5vcmRlcnx8W10pLmZpbHRlcih4PT50eXBlb2YgeD09PSdzdHJpbmcnKTtwLmhpZGVXPShwLmhpZGVXfHxbXSkuZmlsdGVyKHg9PnR5cGVvZiB4PT09',
'J3N0cmluZycpOwogIGNvbnN0IHQ9e307aWYocC50ZXh0cyYmdHlwZW9mIHAudGV4dHM9PT0nb2JqZWN0Jylmb3IoY29uc3QgW2ssdl0gb2YgT2JqZWN0LmVu',
'dHJpZXMocC50ZXh0cykpaWYodHlwZW9mIHY9PT0nc3RyaW5nJyYmayYmdil0W2suc2xpY2UoMCwyMDApXT12LnNsaWNlKDAsMjAwKTtwLnRleHRzPXR9CiAg',
'cmV0dXJuIHB9Owpjb25zdCBsdW09aD0+e2NvbnN0IG49cGFyc2VJbnQoaC5zbGljZSgxKSwxNikscj1uPj4xNiYyNTUsZz1uPj44JjI1NSxiPW4mMjU1O3Jl',
'dHVybiguMjEyNipyKy43MTUyKmcrLjA3MjIqYikvMjU1fTsKbGV0IHN0PWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ3N0eWxlJyk7c3QuaWQ9J2JicC1jc3Mn',
'O2RvY3VtZW50LmhlYWQuYXBwZW5kQ2hpbGQoc3QpOwpmdW5jdGlvbiBhcHBseUNzcygpewogIFIuc3R5bGUuc2V0UHJvcGVydHkoJy0tYWNjJyxQLmFjYyk7',
'Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS1hY2NmZycsbHVtKFAuYWNjKT4uNTU/JyMyNDFhMDAnOicjZmZmZmZmJyk7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS13',
'MScsUC53MSk7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS13MicsUC53Mik7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS1yYWlsJyxQLnJhaWwpOwogIFIuc3R5bGUu',
'c2V0UHJvcGVydHkoJy0tY28nLFAuY28rJyUnKTtSLnN0eWxlLnNldFByb3BlcnR5KCctLXYxJywoUC52ZWlsKi4zKS50b0ZpeGVkKDApKyclJyk7Ui5zdHls',
'ZS5zZXRQcm9wZXJ0eSgnLS12MicsUC52ZWlsKyclJyk7CiAgaWYoUC5tb2RlPT09J2F1dG8nKVIucmVtb3ZlQXR0cmlidXRlKCdkYXRhLXRoZW1lJyk7ZWxz',
'ZSBSLnNldEF0dHJpYnV0ZSgnZGF0YS10aGVtZScsUC5tb2RlKTsKICBsZXQgYz0nLmFwcCxkaWFsb2d7em9vbTonKyhQLmZvbnQvMTAwKSsnfS5jYXJkLC5i',
'dG4saW5wdXQsc2VsZWN0LC5wYXBlcixkaWFsb2d7Ym9yZGVyLXJhZGl1czonK1AucmFkaXVzKydweH1uYXYgYnV0dG9ue2JvcmRlci1yYWRpdXM6JytNYXRo',
'Lm1heCg0LFAucmFkaXVzLTQpKydweH0nOwogIGlmKFAuZGVuc2UpYys9J3RoLHRke3BhZGRpbmc6NHB4IDhweH0uY2FyZHtwYWRkaW5nOjExcHh9LmdyaWR7',
'Z2FwOjlweDttYXJnaW4tYm90dG9tOjlweH1tYWlue3BhZGRpbmctdG9wOjEycHh9JzsKICBmb3IoY29uc3QgdyBvZiBQLmhpZGVXKWMrPSdbZGF0YS13PSIn',
'K3cucmVwbGFjZSgvW15hLXpdL2csJycpKyciXXtkaXNwbGF5Om5vbmUhaW1wb3J0YW50fSc7CiAgYys9J2JvZHkuYmJwLWVkaXQgbmF2ICo6aG92ZXIsYm9k',
'eS5iYnAtZWRpdCAjdmlldyAqOmhvdmVye291dGxpbmU6MXB4IGRhc2hlZCB2YXIoLS1hY2MpO291dGxpbmUtb2Zmc2V0OjFweDtjdXJzb3I6dGV4dH0uYmJw',
'LW92e3Bvc2l0aW9uOmZpeGVkO2luc2V0OjA7ei1pbmRleDo5OTk5ODtiYWNrZ3JvdW5kOiMwMDA3O2Rpc3BsYXk6Z3JpZDtwbGFjZS1pdGVtczpjZW50ZXI7',
'cGFkZGluZzoxNnB4fS5iYnAtb3YgZm9ybXtiYWNrZ3JvdW5kOnZhcigtLWNhcmQpO2NvbG9yOnZhcigtLWZnKTtib3JkZXItcmFkaXVzOjE0cHg7cGFkZGlu',
'ZzoxNnB4O3dpZHRoOm1pbig0MjBweCwxMDAlKTtkaXNwbGF5OmdyaWQ7Z2FwOjEwcHh9LmJicC1iYXJ7cG9zaXRpb246Zml4ZWQ7dG9wOjhweDtsZWZ0OjUw',
'JTt0cmFuc2Zvcm06dHJhbnNsYXRlWCgtNTAlKTt6LWluZGV4Ojk5OTk3O2JhY2tncm91bmQ6dmFyKC0tYWNjKTtjb2xvcjp2YXIoLS1hY2NmZyk7cGFkZGlu',
'Zzo4cHggMTRweDtib3JkZXItcmFkaXVzOjEycHg7Zm9udC13ZWlnaHQ6NzAwO2Rpc3BsYXk6ZmxleDtnYXA6MTBweDthbGlnbi1pdGVtczpjZW50ZXI7Ym94',
'LXNoYWRvdzowIDRweCAxOHB4ICMwMDA1fSc7CiAgYys9JyNwcmVmcyBoM3ttYXJnaW46MTZweCAwIDZweDtmb250LXNpemU6MTRweH0jcHJlZnMgLnN3e2Rp',
'c3BsYXk6ZmxleDtnYXA6MTBweDtmbGV4LXdyYXA6d3JhcDthbGlnbi1pdGVtczplbmR9I3ByZWZzIGlucHV0W3R5cGU9Y29sb3Jde3BhZGRpbmc6MnB4O2hl',
'aWdodDozOHB4O3dpZHRoOjY0cHh9I3ByZWZzIGlucHV0W3R5cGU9cmFuZ2Vde3BhZGRpbmc6MH0jcHJlZnMgLnBoNHtkaXNwbGF5OmdyaWQ7Z3JpZC10ZW1w',
'bGF0ZS1jb2x1bW5zOnJlcGVhdChhdXRvLWZpbGwsbWlubWF4KDE1MHB4LDFmcikpO2dhcDoxMHB4fSNwcmVmcyAucGg0PmRpdntiYWNrZ3JvdW5kOnZhcigt',
'LXNvZnQpO2JvcmRlci1yYWRpdXM6MTBweDtwYWRkaW5nOjhweDtkaXNwbGF5OmdyaWQ7Z2FwOjZweH0jcHJlZnMgLnBoNCBpbWd7d2lkdGg6MTAwJTtoZWln',
'aHQ6ODBweDtvYmplY3QtZml0OmNvdmVyO2JvcmRlci1yYWRpdXM6NnB4fSNwcmVmcyAucGg0IC5ub3toZWlnaHQ6ODBweDtkaXNwbGF5OmdyaWQ7cGxhY2Ut',
'aXRlbXM6Y2VudGVyO2NvbG9yOnZhcigtLW11dCk7Ym9yZGVyOjFweCBkYXNoZWQgdmFyKC0tbGluZSk7Ym9yZGVyLXJhZGl1czo2cHh9I3ByZWZzIC5wZ2wg',
'bGl7YWxpZ24taXRlbXM6Y2VudGVyfSNwcmVmcyAuY2hre2Rpc3BsYXk6ZmxleDtnYXA6OHB4O2FsaWduLWl0ZW1zOmNlbnRlcjtmb250LXdlaWdodDo2MDA7',
'Y29sb3I6dmFyKC0tZmcpO2ZvbnQtc2l6ZToxM3B4fSNwcmVmcyAuY2hrIGlucHV0e3dpZHRoOmF1dG99JzsKICBzdC50ZXh0Q29udGVudD1jOwogIGNvbnN0',
'IGhhc1BoPU9iamVjdC5rZXlzKHBob3RvcykubGVuZ3RoPjA7CiAgZG9jdW1lbnQuYm9keS5jbGFzc0xpc3QudG9nZ2xlKCdza3knLFAuYmchPT0nbm9uZScp',
'O2RvY3VtZW50LmJvZHkuY2xhc3NMaXN0LnRvZ2dsZSgnYmdwaG90bycsUC5iZz09PSdwaG90bycmJmhhc1BoKTsKICBwaWNrUGhvdG8oKTsKfQovKiAtLS0t',
'IHRleHQgb3ZlcnJpZGVzIC0tLS0gKi8KY29uc3Qgc2tpcD1uPT57Zm9yKGxldCBlPW4ucGFyZW50RWxlbWVudDtlO2U9ZS5wYXJlbnRFbGVtZW50KXtjb25z',
'dCB0PWUudGFnTmFtZTtpZih0PT09J1NDUklQVCd8fHQ9PT0nU1RZTEUnfHx0PT09J1RFWFRBUkVBJ3x8ZS5pZD09PSdza3knfHxlLmNsYXNzTGlzdD8uY29u',
'dGFpbnMoJ2JicC1vdicpfHxlLmNsYXNzTGlzdD8uY29udGFpbnMoJ2JicC1iYXInKSlyZXR1cm4gdHJ1ZX1yZXR1cm4gZmFsc2V9OwpmdW5jdGlvbiBvdk5v',
'ZGUobil7aWYobi5ub2RlVHlwZT09PTMpe2NvbnN0IHY9bi5ub2RlVmFsdWUsdD12LnRyaW0oKTtpZih0JiZQLnRleHRzW3RdIT09dW5kZWZpbmVkJiYhc2tp',
'cChuKSl7Y29uc3QgbnY9di5yZXBsYWNlKHQsKCk9PlAudGV4dHNbdF0pO2lmKG52IT09diluLm5vZGVWYWx1ZT1udn1yZXR1cm59CiAgaWYobi5ub2RlVHlw',
'ZSE9PTF8fG4udGFnTmFtZT09PSdTQ1JJUFQnfHxuLnRhZ05hbWU9PT0nU1RZTEUnfHxuLnRhZ05hbWU9PT0nVEVYVEFSRUEnfHxuLmlkPT09J3NreScpcmV0',
'dXJuO24uY2hpbGROb2Rlcy5mb3JFYWNoKG92Tm9kZSl9CmZ1bmN0aW9uIG92QWxsKCl7aWYoT2JqZWN0LmtleXMoUC50ZXh0cykubGVuZ3RoKW92Tm9kZShk',
'b2N1bWVudC5ib2R5KX0KbmV3IE11dGF0aW9uT2JzZXJ2ZXIobD0+e2lmKCFPYmplY3Qua2V5cyhQLnRleHRzKS5sZW5ndGgpcmV0dXJuO2Zvcihjb25zdCBt',
'IG9mIGwpe2lmKG0udHlwZT09PSdjaGFyYWN0ZXJEYXRhJylvdk5vZGUobS50YXJnZXQpO2Vsc2UgbS5hZGRlZE5vZGVzLmZvckVhY2gob3ZOb2RlKX19KS5v',
'YnNlcnZlKGRvY3VtZW50LmJvZHkse2NoaWxkTGlzdDp0cnVlLHN1YnRyZWU6dHJ1ZSxjaGFyYWN0ZXJEYXRhOnRydWV9KTsKLyogLS0tLSBzdG9yYWdlIC0t',
'LS0gKi8KZnVuY3Rpb24gbG9jYWwoKXt0cnl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oJ2JiLXByZWZzJyxKU09OLnN0cmluZ2lmeShQKSl9Y2F0Y2goZSl7fX0K',
'ZnVuY3Rpb24gc2F2ZSgpe2xvY2FsKCk7cGVuZD10cnVlO2NsZWFyVGltZW91dCh0aW1lcik7dGltZXI9c2V0VGltZW91dChhc3luYygpPT57dHJ5e2F3YWl0',
'IHdpbmRvdy5CQkg/LnNhdmVCcmFuZChKU09OLnN0cmluZ2lmeShQKSl9Y2F0Y2goZSl7fXBlbmQ9ZmFsc2V9LDcwMCl9CmZ1bmN0aW9uIGxvYWQoKXtpZihw',
'ZW5kKXJldHVybjtsZXQgbz1udWxsO2NvbnN0IHM9d2luZG93Ll9fcHJlZnM7aWYocyl7dHJ5e289SlNPTi5wYXJzZShzKX1jYXRjaChlKXt9fWVsc2V7dHJ5',
'e289SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItcHJlZnMnKXx8J251bGwnKX1jYXRjaChlKXt9fQogIGlmKCFvKXJldHVybjtjb25zdCBu',
'PUpTT04uc3RyaW5naWZ5KGNsZWFuKG8pKTtpZihuPT09SlNPTi5zdHJpbmdpZnkoUCkpcmV0dXJuO1A9Y2xlYW4obyk7bG9jYWwoKTthcHBseUNzcygpO2Rv',
'Y3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAtc29mdCcpKX0KLyogLS0tLSBwaG90b3MgKHBlciBkZXZpY2UsIEluZGV4ZWREQikgLS0tLSAq',
'Lwpjb25zdCBpZGI9KCk9Pm5ldyBQcm9taXNlKChvayxubyk9Pnt0cnl7Y29uc3Qgcj1pbmRleGVkREIub3BlbignYmItYmcnLDEpO3Iub251cGdyYWRlbmVl',
'ZGVkPSgpPT5yLnJlc3VsdC5jcmVhdGVPYmplY3RTdG9yZSgncCcpO3Iub25zdWNjZXNzPSgpPT5vayhyLnJlc3VsdCk7ci5vbmVycm9yPSgpPT5ubyhyLmVy',
'cm9yKX1jYXRjaChlKXtubyhlKX19KTsKY29uc3QgaWRiT3A9YXN5bmMobSxrLHYpPT57Y29uc3QgZD1hd2FpdCBpZGIoKTtyZXR1cm4gbmV3IFByb21pc2Uo',
'KG9rLG5vKT0+e2NvbnN0IHQ9ZC50cmFuc2FjdGlvbigncCcsbT09PSdnZXQnPydyZWFkb25seSc6J3JlYWR3cml0ZScpLHM9dC5vYmplY3RTdG9yZSgncCcp',
'LHE9bT09PSdnZXQnP3MuZ2V0KGspOm09PT0ncHV0Jz9zLnB1dCh2LGspOnMuZGVsZXRlKGspO3Eub25zdWNjZXNzPSgpPT5vayhxLnJlc3VsdCk7dC5vbmVy',
'cm9yPSgpPT5ubyh0LmVycm9yKX0pfTsKYXN5bmMgZnVuY3Rpb24gbG9hZFBob3Rvcygpe2Zvcihjb25zdCBba10gb2YgU0xPVFMpe3RyeXtjb25zdCBiPWF3',
'YWl0IGlkYk9wKCdnZXQnLGspO2lmKGIpe3Bob3Rvc1trXT1iO3VybHNba109VVJMLmNyZWF0ZU9iamVjdFVSTChiKX19Y2F0Y2goZSl7fX1tb3VudFBoKCk7',
'YXBwbHlDc3MoKX0KZnVuY3Rpb24gbW91bnRQaCgpe2NvbnN0IHNreT13aW5kb3cuX19za3k7aWYoIXNreSlyZXR1cm47Zm9yKGNvbnN0IFtrXSBvZiBTTE9U',
'Uyl7bGV0IGQ9c2t5LnF1ZXJ5U2VsZWN0b3IoJy5waFtkYXRhLXM9IicraysnIl0nKTtpZihwaG90b3Nba10pe2lmKCFkKXtkPWRvY3VtZW50LmNyZWF0ZUVs',
'ZW1lbnQoJ2RpdicpO2QuY2xhc3NOYW1lPSdwaCc7ZC5kYXRhc2V0LnM9aztza3kuaW5zZXJ0QmVmb3JlKGQsc2t5LmZpcnN0Q2hpbGQubmV4dFNpYmxpbmcp',
'fWQuc3R5bGUuYmFja2dyb3VuZEltYWdlPSd1cmwoJyt1cmxzW2tdKycpJ31lbHNlIGlmKGQpZC5yZW1vdmUoKX19CmZ1bmN0aW9uIHNsb3ROb3coKXtjb25z',
'dCB0PW5ldyBEYXRlKCksaD10LmdldEhvdXJzKCkrdC5nZXRNaW51dGVzKCkvNjA7cmV0dXJuIGg+PTUmJmg8OD8nZGF3bic6aD49OCYmaDwxNi41PydkYXkn',
'Omg+PTE2LjUmJmg8MTk/J2R1c2snOiduaWdodCd9CmNvbnN0IFBSRUY9e2Rhd246WydkYXduJywnZGF5JywnZHVzaycsJ25pZ2h0J10sZGF5OlsnZGF5Jywn',
'ZGF3bicsJ2R1c2snLCduaWdodCddLGR1c2s6WydkdXNrJywnZGF5JywnZGF3bicsJ25pZ2h0J10sbmlnaHQ6WyduaWdodCcsJ2R1c2snLCdkYXduJywnZGF5',
'J119OwpmdW5jdGlvbiBwaWNrUGhvdG8oKXtjb25zdCBza3k9d2luZG93Ll9fc2t5O2lmKCFza3kpcmV0dXJuO2NvbnN0IHVzZT1QUkVGW3Nsb3ROb3coKV0u',
'ZmluZChrPT5waG90b3Nba10pO3NreS5xdWVyeVNlbGVjdG9yQWxsKCcucGgnKS5mb3JFYWNoKGQ9PmQuY2xhc3NMaXN0LnRvZ2dsZSgnb24nLGQuZGF0YXNl',
'dC5zPT09dXNlJiZQLmJnPT09J3Bob3RvJykpfQpzZXRJbnRlcnZhbChwaWNrUGhvdG8sNjAwMDApOwpmdW5jdGlvbiBzaHJpbmsoZmlsZSl7cmV0dXJuIG5l',
'dyBQcm9taXNlKChvayxubyk9Pntjb25zdCB1PVVSTC5jcmVhdGVPYmplY3RVUkwoZmlsZSksaT1uZXcgSW1hZ2UoKTtpLm9ubG9hZD0oKT0+e2NvbnN0IGs9',
'TWF0aC5taW4oMSwxOTIwL01hdGgubWF4KGkud2lkdGgsaS5oZWlnaHQpKSxjPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2NhbnZhcycpO2Mud2lkdGg9TWF0',
'aC5yb3VuZChpLndpZHRoKmspO2MuaGVpZ2h0PU1hdGgucm91bmQoaS5oZWlnaHQqayk7Yy5nZXRDb250ZXh0KCcyZCcpLmRyYXdJbWFnZShpLDAsMCxjLndp',
'ZHRoLGMuaGVpZ2h0KTtVUkwucmV2b2tlT2JqZWN0VVJMKHUpO2MudG9CbG9iKGI9PmI/b2soYik6bm8oKSwnaW1hZ2UvanBlZycsLjgyKX07aS5vbmVycm9y',
'PSgpPT57VVJMLnJldm9rZU9iamVjdFVSTCh1KTtubygpfTtpLnNyYz11fSl9Ci8qIC0tLS0gcGFnZXMgLS0tLSAqLwp3aW5kb3cuQkJQPXtsb2FkLAogIHBh',
'Z2VzKGFsbCl7bGV0IGw9YWxsLnNsaWNlKCk7aWYoUC5vcmRlci5sZW5ndGgpbC5zb3J0KChhLGIpPT57Y29uc3QgeD1QLm9yZGVyLmluZGV4T2YoYVswXSks',
'eT1QLm9yZGVyLmluZGV4T2YoYlswXSk7cmV0dXJuKHg8MD85OTp4KS0oeTwwPzk5OnkpfSk7bD1sLmZpbHRlcihwPT5wWzBdPT09J3NldHRpbmdzJ3x8IVAu',
'aGlkZVBnLmluY2x1ZGVzKHBbMF0pKTtyZXR1cm4gd2luZG93LkJCVT9CQlUucGFnZXMobCk6bH0sCiAgaHRtbCgpe3JldHVybiAnPGRpdiBjbGFzcz0iY2Fy',
'ZCIgaWQ9InByZWZzIiBzdHlsZT0ibWF4LXdpZHRoOjg2MHB4O21hcmdpbi1ib3R0b206MTRweCI+Jytpbm5lcigpKyc8L2Rpdj4nfX07CndpbmRvdy50b2dn',
'bGVTa3k9KCk9PntpZihQLmJnPT09J25vbmUnKXtQLmJnPVAuYmdQcmV2fHwnc2NlbmUnfWVsc2V7UC5iZ1ByZXY9UC5iZztQLmJnPSdub25lJ31hcHBseUNz',
'cygpO3NhdmUoKTtyZWRyYXcoKX07CmZ1bmN0aW9uIHBhZ2VzQWxsKCl7cmV0dXJuIHdpbmRvdy5CQkg/QkJILnBhZ2VzKCk6W119CmZ1bmN0aW9uIGlubmVy',
'KCl7CiAgY29uc3QgQj0oYSx2LHQsY3VyKT0+YDxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuICR7Y3VyPT09dj8nb24nOicnfSIgZGF0YS1wYT0i',
'JHthfSIgZGF0YS12PSIke3Z9Ij4ke3R9PC9idXR0b24+YDsKICBjb25zdCBjb2w9KGssdCk9PmA8bGFiZWw+JHt0fTxpbnB1dCB0eXBlPSJjb2xvciIgZGF0',
'YS1wPSIke2t9IiB2YWx1ZT0iJHtQW2tdfSI+PC9sYWJlbD5gOwogIGNvbnN0IHJuZz0oayx0LG1uLG14LHUpPT5gPGxhYmVsPiR7dH06IDxiIGlkPSJwdi0k',
'e2t9Ij4ke1Bba119JHt1fTwvYj48aW5wdXQgdHlwZT0icmFuZ2UiIGRhdGEtcD0iJHtrfSIgbWluPSIke21ufSIgbWF4PSIke214fSIgdmFsdWU9IiR7UFtr',
'XX0iPjwvbGFiZWw+YDsKICBjb25zdCBwZz1wYWdlc0FsbCgpLG9yZD1wZy5zbGljZSgpLnNvcnQoKGEsYik9Pntjb25zdCB4PVAub3JkZXIuaW5kZXhPZihh',
'WzBdKSx5PVAub3JkZXIuaW5kZXhPZihiWzBdKTtyZXR1cm4oeDwwPzk5OngpLSh5PDA/OTk6eSl9KTsKICBjb25zdCBoYXNQPU9iamVjdC5rZXlzKHBob3Rv',
'cykubGVuZ3RoPjA7CiAgcmV0dXJuIGA8aDI+2KrYrti12YrYtSDYp9mE2YjYp9is2YfYqTwvaDI+PHAgY2xhc3M9Im11dCI+2KPZiiDYqti62YrZitixINio',
'2YrYqti32KjZgiDZgdmI2LHZi9inINmI2KjZitiq2K3Zgdi4INmF2Lkg2KXYudiv2KfYr9in2KrZgy4g2KfZhNi12YjYsSDYqNiq2KrYrdmB2Lgg2LnZhNmJ',
'INin2YTYrNmH2KfYsiDYr9mHINio2LMuPC9wPgo8aDM+2KfZhNmF2LjZh9ixPC9oMz48ZGl2IGNsYXNzPSJzdyI+JHtCKCdtb2RlJywnYXV0bycsJ9iq2YTZ',
'gtin2KbZiicsUC5tb2RlKX0ke0IoJ21vZGUnLCdsaWdodCcsJ9mB2KfYqtitJyxQLm1vZGUpfSR7QignbW9kZScsJ2RhcmsnLCfYr9in2YPZhicsUC5tb2Rl',
'KX08c3BhbiBzdHlsZT0iZmxleDoxIj48L3NwYW4+JHtCKCdkZW5zZScsJzAnLCfZhdix2YrYrScsUC5kZW5zZT8nMSc6JzAnKX0ke0IoJ2RlbnNlJywnMScs',
'J9mF2LbYutmI2LcnLFAuZGVuc2U/JzEnOicwJyl9PC9kaXY+CjxkaXYgY2xhc3M9InN3IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPiR7Y29sKCdhY2MnLCfZ',
'hNmI2YYg2KfZhNiq2YXZitmK2LIg2YjYp9mE2KPYstix2KfYsScpfSR7Y29sKCd3MScsJ9mE2YjZhiDYp9mE2YXYrtiy2YYg2KfZhNij2YjZhCcpfSR7Y29s',
'KCd3MicsJ9mE2YjZhiDYp9mE2YXYrtiy2YYg2KfZhNiq2KfZhtmKJyl9JHtjb2woJ3JhaWwnLCfZhNmI2YYg2KfZhNmC2KfZitmF2Kkg2KfZhNis2KfZhtio',
'2YrYqScpfTxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLXBhPSJjb2xvcnMiPtin2YTYo9mE2YjYp9mGINin2YTYo9i12YTZitipPC9i',
'dXR0b24+PC9kaXY+CjxkaXYgY2xhc3M9ImZvcm0iIHN0eWxlPSJtYXJnaW4tdG9wOjhweCI+JHtybmcoJ2ZvbnQnLCfYrdis2YUg2KfZhNiu2Lcg2YjYp9mE',
'2LnZhtin2LXYsScsODAsMTMwLCclJyl9JHtybmcoJ3JhZGl1cycsJ9in2LPYqtiv2KfYsdipINin2YTYstmI2KfZitinJywwLDI2LCdweCcpfTwvZGl2Pgo8',
'aDM+2KfZhNiu2YTZgdmK2Kk8L2gzPjxkaXYgY2xhc3M9InN3Ij4ke0IoJ2JnJywnc2NlbmUnLCfYsdiz2YUg2YXYqtit2LHZgyAo2LTZhdizINiq2LTYsdmC',
'INmI2KrYutix2KgpJyxQLmJnKX0ke0IoJ2JnJywncGhvdG8nLCfYtdmI2LEg2K3ZgtmK2YLZitipJyxQLmJnKX0ke0IoJ2JnJywnbm9uZScsJ9io2K/ZiNmG',
'INiu2YTZgdmK2KknLFAuYmcpfTwvZGl2Pgo8ZGl2IGNsYXNzPSJmb3JtIiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPiR7cm5nKCd2ZWlsJywn2KrYuti32YrY',
'qSDYp9mE2K7ZhNmB2YrYqSAo2YTZhNmI2LbZiNitKScsMCw3MCwnJScpfSR7cm5nKCdjbycsJ9i52KrYp9mF2Kkg2KfZhNmD2LHZiNiqJyw1NSwxMDAsJyUn',
'KX08L2Rpdj4KPHAgY2xhc3M9Im11dCIgc3R5bGU9Im1hcmdpbjo4cHggMCA0cHgiPti12YjYsSDYrdmC2YrZgtmK2Kkg2YTZhdit2LfYqtmDOiDYp9mE2LXZ',
'iNixINio2KrYqtio2K/ZhCDZhNmI2K3Yr9mH2Kcg2K3Ys9ioINiz2KfYudipINin2YTYrNmH2KfYsi4g2YTZiCDYsdmB2LnYqtmKINi12YjYsdipINmI2KfY',
'rdiv2Kkg2KjYsyDZh9iq2YHYttmEINir2KfYqNiq2KkuICR7UC5iZz09PSdwaG90bycmJiFoYXNQPyc8YiBzdHlsZT0iY29sb3I6dmFyKC0tYmFkKSI+2KfY',
'sdmB2LnZiiDYtdmI2LHYqSDZiNin2K3Yr9ipINi52YTZiSDYp9mE2KPZgtmEINi52LTYp9mGINiq2LjZh9ixLjwvYj4nOicnfTwvcD4KPGRpdiBjbGFzcz0i',
'cGg0Ij4ke1NMT1RTLm1hcCgoW2ssdF0pPT5gPGRpdj48Yj4ke3R9PC9iPiR7cGhvdG9zW2tdP2A8aW1nIHNyYz0iJHt1cmxzW2tdfSIgYWx0PSIiPmA6Jzxk',
'aXYgY2xhc3M9Im5vIj7ZhNinINiq2YjYrNivINi12YjYsdipPC9kaXY+J308bGFiZWwgY2xhc3M9ImJ0biIgc3R5bGU9InRleHQtYWxpZ246Y2VudGVyIj4k',
'e3Bob3Rvc1trXT8n2KrYutmK2YrYsSc6J9ix2YHYuSDYtdmI2LHYqSd9PGlucHV0IHR5cGU9ImZpbGUiIGFjY2VwdD0iaW1hZ2UvKiIgZGF0YS1zbG90PSIk',
'e2t9IiBoaWRkZW4+PC9sYWJlbD4ke3Bob3Rvc1trXT9gPGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4gYmFkIiBkYXRhLXBhPSJkZWxwaCIgZGF0',
'YS12PSIke2t9Ij7Yrdiw2YE8L2J1dHRvbj5gOicnfTwvZGl2PmApLmpvaW4oJycpfTwvZGl2Pgo8aDM+2KfZhNmC2KfZitmF2Kkg2KfZhNis2KfZhtio2YrY',
'qTwvaDM+PHVsIGNsYXNzPSJsaXN0IHBnbCI+JHtvcmQubWFwKChbayx0XSxpKT0+YDxsaT48bGFiZWwgY2xhc3M9ImNoayI+PGlucHV0IHR5cGU9ImNoZWNr',
'Ym94IiBkYXRhLXBnPSIke2t9IiAke1AuaGlkZVBnLmluY2x1ZGVzKGspPycnOidjaGVja2VkJ30gJHtrPT09J3NldHRpbmdzJz8nZGlzYWJsZWQnOicnfT4g',
'JHt0fTwvbGFiZWw+PHNwYW4+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtcGE9InVwIiBkYXRhLXY9IiR7a30iICR7aT8nJzonZGlz',
'YWJsZWQnfT7ilrI8L2J1dHRvbj4gPGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtcGE9ImRuIiBkYXRhLXY9IiR7a30iICR7aTxvcmQu',
'bGVuZ3RoLTE/Jyc6J2Rpc2FibGVkJ30+4pa8PC9idXR0b24+PC9zcGFuPjwvbGk+YCkuam9pbignJyl9PC91bD4KPGgzPti52YbYp9i12LEg2YTZiNit2Kkg',
'2KfZhNiq2K3Zg9mFPC9oMz48ZGl2IGNsYXNzPSJzdyI+JHtXSURHLm1hcCgoW2ssdF0pPT5gPGxhYmVsIGNsYXNzPSJjaGsiPjxpbnB1dCB0eXBlPSJjaGVj',
'a2JveCIgZGF0YS13PSIke2t9IiAke1AuaGlkZVcuaW5jbHVkZXMoayk/Jyc6J2NoZWNrZWQnfT4gJHt0fTwvbGFiZWw+YCkuam9pbignJyl9PC9kaXY+Cjxo',
'Mz7Yqti52K/ZitmEINij2Yog2YPZhNmF2Kkg2YHZiiDYp9mE2KjYsdmG2KfZhdisPC9oMz48cCBjbGFzcz0ibXV0IiBzdHlsZT0ibWFyZ2luOjAgMCA2cHgi',
'Ptin2LbYuti32YogItmI2LbYuSDYqti52K/ZitmEINin2YTZhti12YjYtSIg2YjYqNi52K/ZitmGINin2LbYuti32Yog2LnZhNmJINij2Yog2YPZhNmF2Kkg',
'2KPZiCDYudmG2YjYp9mGINij2Ygg2LLYsdin2LEg2YjYutmK2ZHYsdmK2YcuINin2YTYqti62YrZitixINio2YrYuNmH2LEg2YHZiiDYp9mE2LTYp9i02Kkg',
'2YPZhNmH2KcuPC9wPgo8ZGl2IGNsYXNzPSJzdyI+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4gcHJpIiBkYXRhLXBhPSJlZGl0Ij7ZiNi22Lkg',
'2KrYudiv2YrZhCDYp9mE2YbYtdmI2LU8L2J1dHRvbj48L2Rpdj4KPHVsIGNsYXNzPSJsaXN0IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPiR7T2JqZWN0LmVu',
'dHJpZXMoUC50ZXh0cykubWFwKChbayx2XSk9PmA8bGk+PHNwYW4+PGJkaT4ke2VzYyhrKX08L2JkaT4g4oaQIDxiPjxiZGk+JHtlc2Modil9PC9iZGk+PC9i',
'Pjwvc3Bhbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBiYWQiIGRhdGEtcGE9ImRlbHR4dCIgZGF0YS12PSIke2VzYyhrKX0iPtin2LPYqtix',
'2KzYp9i5PC9idXR0b24+PC9saT5gKS5qb2luKCcnKXx8JzxsaSBjbGFzcz0ibXV0Ij7ZhNinINiq2YjYrNivINiq2LnYr9mK2YTYp9iqINi52YTZiSDYp9mE',
'2YbYtdmI2LU8L2xpPid9PC91bD4KPGRpdiBjbGFzcz0ic3ciIHN0eWxlPSJtYXJnaW4tdG9wOjEycHgiPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0i',
'YnRuIGJhZCIgZGF0YS1wYT0icmVzZXRhbGwiPtil2LnYp9iv2Kkg2LbYqNi3INmD2YQg2KfZhNiq2K7YtdmK2LU8L2J1dHRvbj48L2Rpdj5gfQpmdW5jdGlv',
'biByZWRyYXcoKXtjb25zdCBlPWRvY3VtZW50LmdldEVsZW1lbnRCeUlkKCdwcmVmcycpO2lmKGUpZS5pbm5lckhUTUw9aW5uZXIoKX0KZnVuY3Rpb24gY2hh',
'bmdlZFN0cnVjdCgpe2FwcGx5Q3NzKCk7c2F2ZSgpO2RvY3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAnKSl9CmRvY3VtZW50LmFkZEV2ZW50',
'TGlzdGVuZXIoJ2lucHV0JyxlPT57Y29uc3QgdD1lLnRhcmdldDtpZighdC5jbG9zZXN0Py4oJyNwcmVmcycpfHwhdC5kYXRhc2V0LnApcmV0dXJuO2NvbnN0',
'IGs9dC5kYXRhc2V0LnA7UFtrXT10LnR5cGU9PT0ncmFuZ2UnPyt0LnZhbHVlOnQudmFsdWU7Y29uc3Qgbz1kb2N1bWVudC5nZXRFbGVtZW50QnlJZCgncHYt',
'JytrKTtpZihvKW8udGV4dENvbnRlbnQ9UFtrXSsoaz09PSdmb250Jz8nJSc6az09PSdyYWRpdXMnPydweCc6JyUnKTthcHBseUNzcygpO3NhdmUoKX0pOwpk',
'b2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLGFzeW5jIGU9Pntjb25zdCB0PWUudGFyZ2V0O2lmKCF0LmNsb3Nlc3Q/LignI3ByZWZzJykpcmV0',
'dXJuOwogIGlmKHQuZGF0YXNldC5wZyl7Y29uc3Qgaz10LmRhdGFzZXQucGc7UC5oaWRlUGc9UC5oaWRlUGcuZmlsdGVyKHg9PnghPT1rKTtpZighdC5jaGVj',
'a2VkKVAuaGlkZVBnLnB1c2goayk7Y2hhbmdlZFN0cnVjdCgpO3JldHVybn0KICBpZih0LmRhdGFzZXQudyl7Y29uc3Qgaz10LmRhdGFzZXQudztQLmhpZGVX',
'PVAuaGlkZVcuZmlsdGVyKHg9PnghPT1rKTtpZighdC5jaGVja2VkKVAuaGlkZVcucHVzaChrKTthcHBseUNzcygpO3NhdmUoKTtyZXR1cm59CiAgaWYodC5k',
'YXRhc2V0LnNsb3QmJnQuZmlsZXNbMF0pe2NvbnN0IGs9dC5kYXRhc2V0LnNsb3Q7dHJ5e2NvbnN0IGI9YXdhaXQgc2hyaW5rKHQuZmlsZXNbMF0pO2F3YWl0',
'IGlkYk9wKCdwdXQnLGssYik7cGhvdG9zW2tdPWI7aWYodXJsc1trXSlVUkwucmV2b2tlT2JqZWN0VVJMKHVybHNba10pO3VybHNba109VVJMLmNyZWF0ZU9i',
'amVjdFVSTChiKTttb3VudFBoKCk7aWYoUC5iZyE9PSdwaG90bycpe1AuYmc9J3Bob3RvJztzYXZlKCl9YXBwbHlDc3MoKTtyZWRyYXcoKX1jYXRjaCh4KXt3',
'aW5kb3cuQkJIPy50b2FzdCgn2KrYudiw2LEg2K3Zgdi4INin2YTYtdmI2LHYqdiMINis2LHZkdio2Yog2LXZiNix2Kkg2KrYp9mG2YrYqScpfX19KTsKZG9j',
'dW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jIGU9PnsKICBpZihlZGl0JiYhZS50YXJnZXQuY2xvc2VzdCgnLmJicC1vdiwuYmJwLWJhcicp',
'KXtlLnByZXZlbnREZWZhdWx0KCk7ZS5zdG9wUHJvcGFnYXRpb24oKTtlLnN0b3BJbW1lZGlhdGVQcm9wYWdhdGlvbigpO3JldHVybiBlZGl0QXQoZS5jbGll',
'bnRYLGUuY2xpZW50WSl9CiAgY29uc3QgYj1lLnRhcmdldC5jbG9zZXN0Py4oJyNwcmVmcyBbZGF0YS1wYV0nKTtpZighYilyZXR1cm47Y29uc3QgYT1iLmRh',
'dGFzZXQucGEsdj1iLmRhdGFzZXQudjsKICBpZihhPT09J21vZGUnKXtQLm1vZGU9djthcHBseUNzcygpO3NhdmUoKTtyZWRyYXcoKX0KICBlbHNlIGlmKGE9',
'PT0nZGVuc2UnKXtQLmRlbnNlPXY9PT0nMSc7YXBwbHlDc3MoKTtzYXZlKCk7cmVkcmF3KCl9CiAgZWxzZSBpZihhPT09J2JnJyl7UC5iZz12O2lmKHYhPT0n',
'bm9uZScpUC5iZ1ByZXY9djthcHBseUNzcygpO3NhdmUoKTtyZWRyYXcoKX0KICBlbHNlIGlmKGE9PT0nY29sb3JzJyl7T2JqZWN0LmFzc2lnbihQLHthY2M6',
'REVGLmFjYyx3MTpERUYudzEsdzI6REVGLncyLHJhaWw6REVGLnJhaWx9KTthcHBseUNzcygpO3NhdmUoKTtyZWRyYXcoKX0KICBlbHNlIGlmKGE9PT0nZGVs',
'cGgnKXt0cnl7YXdhaXQgaWRiT3AoJ2RlbCcsdil9Y2F0Y2goeCl7fWRlbGV0ZSBwaG90b3Nbdl07aWYodXJsc1t2XSl7VVJMLnJldm9rZU9iamVjdFVSTCh1',
'cmxzW3ZdKTtkZWxldGUgdXJsc1t2XX1tb3VudFBoKCk7YXBwbHlDc3MoKTtyZWRyYXcoKX0KICBlbHNlIGlmKGE9PT0ndXAnfHxhPT09J2RuJyl7Y29uc3Qg',
'aWRzPXBhZ2VzQWxsKCkubWFwKHA9PnBbMF0pLnNvcnQoKHgseSk9Pntjb25zdCBpPVAub3JkZXIuaW5kZXhPZih4KSxqPVAub3JkZXIuaW5kZXhPZih5KTty',
'ZXR1cm4oaTwwPzk5OmkpLShqPDA/OTk6ail9KSxpPWlkcy5pbmRleE9mKHYpLGo9YT09PSd1cCc/aS0xOmkrMTtpZihqPj0wJiZqPGlkcy5sZW5ndGgpe1tp',
'ZHNbaV0saWRzW2pdXT1baWRzW2pdLGlkc1tpXV07UC5vcmRlcj1pZHM7Y2hhbmdlZFN0cnVjdCgpfX0KICBlbHNlIGlmKGE9PT0nZWRpdCcpe3NldEVkaXQo',
'dHJ1ZSl9CiAgZWxzZSBpZihhPT09J2RlbHR4dCcpe2RlbGV0ZSBQLnRleHRzW3ZdO3NhdmUoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5ldyBFdmVudCgn',
'YmJwJykpfQogIGVsc2UgaWYoYT09PSdyZXNldGFsbCcpe2lmKCFiLmRhdGFzZXQuYXJtZWQpe2IuZGF0YXNldC5hcm1lZD0xO2IudGV4dENvbnRlbnQ9J9in',
'2LbYuti32Yog2KrYp9mG2Yog2YTZhNiq2KPZg9mK2K8nO3JldHVybn1jb25zdCBiZz1QLmJnO1A9Y2xlYW4obnVsbCk7YXBwbHlDc3MoKTtzYXZlKCk7ZG9j',
'dW1lbnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQoJ2JicCcpKX0KfSx0cnVlKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignYmJwJywoKT0+c2V0VGlt',
'ZW91dCgoKT0+e292QWxsKCk7cmVkcmF3KCl9LDApKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignYmJwLXNvZnQnLCgpPT5zZXRUaW1lb3V0KCgpPT57',
'b3ZBbGwoKTtyZWRyYXcoKX0sMCkpOwovKiAtLS0tIGNsaWNrLXRvLWVkaXQgdGV4dCAtLS0tICovCmZ1bmN0aW9uIHNldEVkaXQob24pe2VkaXQ9b247ZG9j',
'dW1lbnQuYm9keS5jbGFzc0xpc3QudG9nZ2xlKCdiYnAtZWRpdCcsb24pO2RvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJy5iYnAtYmFyJyk/LnJlbW92ZSgpOwog',
'IGlmKG9uKXtjb25zdCBkPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2RpdicpO2QuY2xhc3NOYW1lPSdiYnAtYmFyJztkLmlubmVySFRNTD0nPHNwYW4+2YjY',
'tti5INin2YTYqti52K/ZitmEOiDYp9i22LrYt9mKINi52YTZiSDYo9mKINmG2LUg2YTYqti62YrZitix2Yc8L3NwYW4+PGJ1dHRvbiBjbGFzcz0iYnRuIiB0',
'eXBlPSJidXR0b24iPtil2YbZh9in2KE8L2J1dHRvbj4nO2QucXVlcnlTZWxlY3RvcignYnV0dG9uJykub25jbGljaz1lPT57ZS5zdG9wUHJvcGFnYXRpb24o',
'KTtzZXRFZGl0KGZhbHNlKTtyZWRyYXcoKX07ZG9jdW1lbnQuYm9keS5hcHBlbmRDaGlsZChkKX19CmZ1bmN0aW9uIHRleHRBdCh4LHkpe2xldCBuPW51bGws',
'bz0wO2lmKGRvY3VtZW50LmNhcmV0UG9zaXRpb25Gcm9tUG9pbnQpe2NvbnN0IHA9ZG9jdW1lbnQuY2FyZXRQb3NpdGlvbkZyb21Qb2ludCh4LHkpO2lmKHAp',
'e249cC5vZmZzZXROb2RlO289cC5vZmZzZXR9fWVsc2UgaWYoZG9jdW1lbnQuY2FyZXRSYW5nZUZyb21Qb2ludCl7Y29uc3Qgcj1kb2N1bWVudC5jYXJldFJh',
'bmdlRnJvbVBvaW50KHgseSk7aWYocil7bj1yLnN0YXJ0Q29udGFpbmVyO289ci5zdGFydE9mZnNldH19CiAgaWYobiYmbi5ub2RlVHlwZT09PTMmJm4ubm9k',
'ZVZhbHVlLnRyaW0oKSl7Y29uc3Qgcj1kb2N1bWVudC5jcmVhdGVSYW5nZSgpO3Iuc2VsZWN0Tm9kZUNvbnRlbnRzKG4pO2NvbnN0IHJzPVsuLi5yLmdldENs',
'aWVudFJlY3RzKCldO2lmKHJzLnNvbWUocT0+eD49cS5sZWZ0LTQmJng8PXEucmlnaHQrNCYmeT49cS50b3AtNCYmeTw9cS5ib3R0b20rNCkpcmV0dXJuIG59',
'CiAgbGV0IGVsPWRvY3VtZW50LmVsZW1lbnRGcm9tUG9pbnQoeCx5KTtmb3IobGV0IGs9MDtlbCYmazw0JiZlbCE9PWRvY3VtZW50LmJvZHk7aysrLGVsPWVs',
'LnBhcmVudEVsZW1lbnQpe2NvbnN0IHc9ZG9jdW1lbnQuY3JlYXRlVHJlZVdhbGtlcihlbCxOb2RlRmlsdGVyLlNIT1dfVEVYVCk7bGV0IG07d2hpbGUobT13',
'Lm5leHROb2RlKCkpaWYobS5ub2RlVmFsdWUudHJpbSgpJiYhc2tpcChtKSlyZXR1cm4gbX1yZXR1cm4gbnVsbH0KZnVuY3Rpb24gZWRpdEF0KHgseSl7Y29u',
'c3Qgbj10ZXh0QXQoeCx5KTtpZighbnx8c2tpcChuKSlyZXR1cm4gd2luZG93LkJCSD8udG9hc3QoJ9mF2YHZiti0INmG2LUg2YfZhtinJyk7Y29uc3QgY3Vy',
'PW4ubm9kZVZhbHVlLnRyaW0oKTsKICBpZigvXltcZFxzLiw6JS8rXC3igJPCtygpXSskLy50ZXN0KGN1cikpcmV0dXJuIHdpbmRvdy5CQkg/LnRvYXN0KCfY',
'p9mE2KPYsdmC2KfZhSDYrNin2YrYqSDZhdmGINin2YTYqNmK2KfZhtin2Kog2YjZhdi0INio2KrYqti62YrYsSDZhdmGINmH2YbYpycpOwogIGNvbnN0IG9y',
'aWc9T2JqZWN0LmtleXMoUC50ZXh0cykuZmluZChrPT5QLnRleHRzW2tdPT09Y3VyKXx8Y3VyOwogIGNvbnN0IG89ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgn',
'ZGl2Jyk7by5jbGFzc05hbWU9J2JicC1vdic7by5pbm5lckhUTUw9Jzxmb3JtPjxiPtiq2LnYr9mK2YQg2KfZhNmG2LU8L2I+PHNwYW4gY2xhc3M9Im11dCI+',
'2KfZhNij2LXZhNmKOiA8YmRpPjwvYmRpPjwvc3Bhbj48aW5wdXQgbmFtZT0idiIgbWF4bGVuZ3RoPSIyMDAiIHJlcXVpcmVkPjxkaXYgY2xhc3M9InJvdyI+',
'PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4PC9idXR0b24+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtYz0iMSI+2KXZhNi6',
'2KfYoTwvYnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1yPSIxIj7Yp9iz2KrYsdis2KfYuSDYp9mE2KPYtdmE2Yo8',
'L2J1dHRvbj48L2Rpdj48L2Zvcm0+JzsKICBvLnF1ZXJ5U2VsZWN0b3IoJ2JkaScpLnRleHRDb250ZW50PW9yaWc7Y29uc3QgZj1vLnF1ZXJ5U2VsZWN0b3Io',
'J2Zvcm0nKTtmLnYudmFsdWU9Y3VyO2RvY3VtZW50LmJvZHkuYXBwZW5kQ2hpbGQobyk7Zi52LmZvY3VzKCk7Zi52LnNlbGVjdCgpOwogIG8uYWRkRXZlbnRM',
'aXN0ZW5lcignY2xpY2snLGV2PT57ZXYuc3RvcFByb3BhZ2F0aW9uKCk7aWYoZXYudGFyZ2V0PT09b3x8ZXYudGFyZ2V0LmRhdGFzZXQuYylvLnJlbW92ZSgp',
'O2Vsc2UgaWYoZXYudGFyZ2V0LmRhdGFzZXQucil7ZGVsZXRlIFAudGV4dHNbb3JpZ107by5yZW1vdmUoKTtzYXZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVu',
'dChuZXcgRXZlbnQoJ2JicCcpKX19KTsKICBmLm9uc3VibWl0PWV2PT57ZXYucHJldmVudERlZmF1bHQoKTtjb25zdCB2PWYudi52YWx1ZS50cmltKCk7aWYo',
'diYmdiE9PW9yaWcpUC50ZXh0c1tvcmlnXT12O2Vsc2UgZGVsZXRlIFAudGV4dHNbb3JpZ107by5yZW1vdmUoKTtzYXZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hF',
'dmVudChuZXcgRXZlbnQoJ2JicCcpKX19Ci8qIC0tLS0gaW5pdCAtLS0tICovCnRyeXtQPWNsZWFuKEpTT04ucGFyc2UobG9jYWxTdG9yYWdlLmdldEl0ZW0o',
'J2JiLXByZWZzJyl8fCdudWxsJykpfWNhdGNoKGUpe30KYXBwbHlDc3MoKTtsb2FkUGhvdG9zKCk7bG9hZCgpO3NldFRpbWVvdXQob3ZBbGwsMCk7Cn0pKCk7',
'Cjwvc2NyaXB0Pgo8c2NyaXB0PgovKiA9PT09PSBzZXJ2ZXItYmFja2VkIHVzZXJzLCByb2xlcyBhbmQgbG9naW4gPT09PT0gKi8KKGZ1bmN0aW9uKCl7CmNv',
'bnN0ICQ9KHMscj1kb2N1bWVudCk9PnIucXVlcnlTZWxlY3RvcihzKTsKY29uc3QgZXNjPXY9PlN0cmluZyh2Pz8nJykucmVwbGFjZSgvWyY8PiInXS9nLGM9',
'Pih7JyYnOicmYW1wOycsJzwnOicmbHQ7JywnPic6JyZndDsnLCciJzonJnF1b3Q7JywiJyI6JyYjMzk7J31bY10pKTsKY29uc3QgUk9MRT17YWRtaW46J9mF',
'2K/ZitixJyxrZWVwZXI6J9ij2YXZitmGINmF2K7YstmGJyxlbGVjdHJpY2FsOifZhdiz2KrZhNmFINmD2YfYsdio2KfYoScsdmlld2VyOifZhdi02KfZh9iv',
'2Kkg2YHZgti3J307CmNvbnN0IFZJRVdfUEc9WydkYXNoJywnaXRlbXMnLCdzdG9jaycsJ2JhbCcsJ2xvZycsJ3JlcCcsJ3RjYXQnLCdsYWJlbHMnLCdwcmlu',
'dCddOwpsZXQgbWU9d2luZG93LldQQXBpLnVzZXIoKSxnYXRlRWw9bnVsbCxzdGFydGVkPWZhbHNlOwpmdW5jdGlvbiBvdmVybGF5KGh0bWwpe2lmKCFnYXRl',
'RWwpe2dhdGVFbD1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdkaXYnKTtnYXRlRWwuY2xhc3NOYW1lPSdiYnUtZ2F0ZSc7ZG9jdW1lbnQuYm9keS5hcHBlbmRD',
'aGlsZChnYXRlRWwpfWdhdGVFbC5pbm5lckhUTUw9JzxkaXYgY2xhc3M9ImJidS1ib3giPicraHRtbCsnPC9kaXY+JztyZXR1cm4gZ2F0ZUVsfQpmdW5jdGlv',
'biBzaG93Q29uZmlnKGVycm9yKXsKICBjb25zdCBlbD1vdmVybGF5KCc8aDIgc3R5bGU9Im1hcmdpbjowIj7Ysdio2LcgV2FyZWhvdXNlIFBybyDYqNin2YTY',
'tNmK2Ko8L2gyPjxwIGNsYXNzPSJtdXQiPtij2K/YrtmEINix2KfYqNi3IEdvb2dsZSBBcHBzIFNjcmlwdCDYp9mE2YXZhti02YjYsSDZg9mAIFdlYiBBcHAg',
'2YjZitmG2KrZh9mKINio2YAgPGJkaT4vZXhlYzwvYmRpPi4g2YTYpyDZitmI2KzYryDZhdmB2KrYp9itINmF2LTYqtix2YMuPC9wPjxmb3JtIGlkPSJ3cENv',
'bmZpZyI+PGxhYmVsPtix2KfYqNi3IFdlYiBBcHA8aW5wdXQgbmFtZT0idXJsIiB0eXBlPSJ1cmwiIHJlcXVpcmVkIHBsYWNlaG9sZGVyPSJodHRwczovL3Nj',
'cmlwdC5nb29nbGUuY29tL21hY3Jvcy9zLy4uLi9leGVjIiB2YWx1ZT0iJytlc2MoV1BBcGkudXJsKCkpKyciIHN0eWxlPSJkaXJlY3Rpb246bHRyIj48L2xh',
'YmVsPjxkaXYgaWQ9IndwRXJyIiBzdHlsZT0iY29sb3I6dmFyKC0tYmFkKTttaW4taGVpZ2h0OjEuNGVtIj4nK2VzYyhlcnJvcnx8JycpKyc8L2Rpdj48YnV0',
'dG9uIGNsYXNzPSJidG4gcHJpIj7YrdmB2Lgg2YjYp9mE2KrYrdmC2YI8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgZWwucXVlcnlTZWxlY3RvcignI3dwQ29uZmln',
'Jykub25zdWJtaXQ9YXN5bmMgZT0+e2UucHJldmVudERlZmF1bHQoKTtjb25zdCB1cmw9ZS50YXJnZXQudXJsLnZhbHVlLnRyaW0oKSxlcnI9ZWwucXVlcnlT',
'ZWxlY3RvcignI3dwRXJyJyk7aWYoIS9eaHR0cHM6XC9cL3NjcmlwdFwuZ29vZ2xlXC5jb21cL21hY3Jvc1wvc1wvW14vXStcL2V4ZWMkLy50ZXN0KHVybCkp',
'e2Vyci50ZXh0Q29udGVudD0n2KfZhNix2KfYqNi3INi62YrYsSDYtdit2YrYrS4g2KfYs9iq2K7Yr9mFINix2KfYqNi3IFdlYiBBcHAg2KfZhNmF2YbYqtmH',
'2Yog2KjZgCAvZXhlYyc7cmV0dXJufVdQQXBpLmNvbmZpZ3VyZSh1cmwpO2Vyci50ZXh0Q29udGVudD0n2KzYp9ix2Yog2KfZhNiq2K3ZgtmCINmF2YYg2KfZ',
'hNin2KrYtdin2YTigKYnO2F3YWl0IHN0YXJ0KHRydWUpfTsKfQpmdW5jdGlvbiBzaG93U2V0dXAoZGF0YSl7CiAgY29uc3QgZWw9b3ZlcmxheSgnPGgyIHN0',
'eWxlPSJtYXJnaW46MCI+2KXYudiv2KfYryDYp9mE2YXYr9mK2LEg2KfZhNij2YjZhCDZhdi32YTZiNioPC9oMj48cD7ZhNmFINmK2KrZhSDYpdmG2LTYp9ih',
'INit2LPYp9ioINin2YTZhdiv2YrYsSDYp9mE2LHYptmK2LPZiiDYqNi52K8uINmF2YYgR29vZ2xlIFNoZWV0INin2YHYqtitINmC2KfYptmF2KkgPGI+V2Fy',
'ZWhvdXNlIFBybzwvYj4g2KvZhSDYp9iu2KrYsSA8Yj7YpdmG2LTYp9ihINin2YTZhdiv2YrYsSDYp9mE2KPZiNmEICjZhdix2Kkg2YjYp9it2K/YqSk8L2I+',
'LiDYqNi52K8g2KXZhti02KfYoSDYp9mE2K3Ys9in2Kgg2KfYsdis2Lkg2YfZhtinINmI2LPYrNmR2YQg2KfZhNiv2K7ZiNmELjwvcD48cCBjbGFzcz0ibXV0',
'Ij7ZhNmIINin2YTZgtin2KbZhdipINi62YrYsSDYuNin2YfYsdip2Iwg2KPYudivINiq2K3ZhdmK2YQg2YXZhNmBIEdvb2dsZSBTaGVldCDYo9mIINin2YHY',
'qtitINmF2K3YsdixIEFwcHMgU2NyaXB0INmI2LTYutmR2YQg2KXYrNix2KfYoSDYp9mE2KXYudiv2KfYryDYp9mE2YXYrti12LUg2YXZhiDZgtin2KbZhdip',
'INin2YTYqNix2YbYp9mF2KwuPC9wPjxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIgaWQ9IndwUmV0cnkiPtil2LnYp9iv2Kkg2KfZ',
'hNiq2K3ZgtmCPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBpZD0id3BVcmwiPtiq2LrZitmK2LEg2LHYp9io2Lcg2KfZhNix2KjYtzwvYnV0dG9uPjwv',
'ZGl2PicpOwogIGVsLnF1ZXJ5U2VsZWN0b3IoJyN3cFJldHJ5Jykub25jbGljaz0oKT0+c3RhcnQodHJ1ZSk7ZWwucXVlcnlTZWxlY3RvcignI3dwVXJsJyku',
'b25jbGljaz0oKT0+c2hvd0NvbmZpZygnJyk7Cn0KZnVuY3Rpb24gc2hvd0xvZ2luKGVycm9yKXsKICBjb25zdCBlbD1vdmVybGF5KCc8aDIgc3R5bGU9Im1h',
'cmdpbjowIj7Yqtiz2KzZitmEINin2YTYr9iu2YjZhDwvaDI+PHAgY2xhc3M9Im11dCI+2KfYs9iq2K7Yr9mFINin2LPZhSDYp9mE2YXYs9iq2K7Yr9mFINmI',
'2KfZhNix2YLZhSDYp9mE2LPYsdmKINin2YTYsNmKINij2YbYtNij2Ycg2YXYr9mK2LEg2KfZhNmG2LjYp9mFLjwvcD48Zm9ybSBpZD0id3BMb2dpbiIgY2xh',
'c3M9ImZvcm0iPjxsYWJlbD7Yp9iz2YUg2KfZhNmF2LPYqtiu2K/ZhTxpbnB1dCBuYW1lPSJ1aWQiIGF1dG9jb21wbGV0ZT0idXNlcm5hbWUiIHJlcXVpcmVk',
'IG1heGxlbmd0aD0iMzAiIHN0eWxlPSJkaXJlY3Rpb246bHRyIj48L2xhYmVsPjxsYWJlbD7Yp9mE2LHZgtmFINin2YTYs9ix2Yo8aW5wdXQgbmFtZT0icGlu',
'IiB0eXBlPSJwYXNzd29yZCIgaW5wdXRtb2RlPSJudW1lcmljIiBhdXRvY29tcGxldGU9ImN1cnJlbnQtcGFzc3dvcmQiIHJlcXVpcmVkIG1pbmxlbmd0aD0i',
'NiIgbWF4bGVuZ3RoPSIxMiI+PC9sYWJlbD48bGFiZWwgY2xhc3M9ImNoayIgc3R5bGU9ImRpc3BsYXk6ZmxleDtnYXA6OHB4O2FsaWduLWl0ZW1zOmNlbnRl',
'ciI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBuYW1lPSJyZW1lbWJlciIgc3R5bGU9IndpZHRoOmF1dG8iPiDYqtiw2YPYsdmG2Yog2LnZhNmJINmH2LDYpyDY',
'p9mE2KzZh9in2LI8L2xhYmVsPjxkaXYgaWQ9IndwRXJyIiBzdHlsZT0iY29sb3I6dmFyKC0tYmFkKTtmb250LXdlaWdodDo3MDA7bWluLWhlaWdodDoxLjRl',
'bSI+Jytlc2MoZXJyb3J8fCcnKSsnPC9kaXY+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K/YrtmI2YQ8L2J1dHRvbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIg',
'Y2xhc3M9ImJ0biIgaWQ9IndwQ2hhbmdlVXJsIj7Yqti62YrZitixINix2KfYqNi3INin2YTYsdio2Lc8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgY29uc3QgZm9y',
'bT1lbC5xdWVyeVNlbGVjdG9yKCcjd3BMb2dpbicpO2Zvcm0udWlkLmZvY3VzKCk7Zm9ybS5vbnN1Ym1pdD1hc3luYyBlPT57ZS5wcmV2ZW50RGVmYXVsdCgp',
'O2NvbnN0IGVycj1lbC5xdWVyeVNlbGVjdG9yKCcjd3BFcnInKSxidG49Zm9ybS5xdWVyeVNlbGVjdG9yKCdidXR0b25bdHlwZT0ic3VibWl0Il0sYnV0dG9u',
'Om5vdChbdHlwZV0pJyk7ZXJyLnRleHRDb250ZW50PScnO2J0bi5kaXNhYmxlZD10cnVlO3RyeXtjb25zdCByZXN1bHQ9YXdhaXQgV1BBcGkubG9naW4oZm9y',
'bS51aWQudmFsdWUudHJpbSgpLGZvcm0ucGluLnZhbHVlLGZvcm0ucmVtZW1iZXIuY2hlY2tlZCk7bWU9cmVzdWx0LnVzZXI7YXdhaXQgV1BBcGkuY2FsbCgn',
'Z2V0RGF0YScsW10pO2dhdGVFbD8ucmVtb3ZlKCk7Z2F0ZUVsPW51bGw7V1BBcGkucmVzb2x2ZSgpO2RvY3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2ZW50',
'KCdiYnAtbG9naW4nKSl9Y2F0Y2goeCl7ZXJyLnRleHRDb250ZW50PVN0cmluZyh4Py5tZXNzYWdlfHx4KTtidG4uZGlzYWJsZWQ9ZmFsc2V9fTsKICBlbC5x',
'dWVyeVNlbGVjdG9yKCcjd3BDaGFuZ2VVcmwnKS5vbmNsaWNrPSgpPT5zaG93Q29uZmlnKCcnKTsKfQphc3luYyBmdW5jdGlvbiBzdGFydChyZXRyeSl7CiAg',
'aWYoc3RhcnRlZCYmIXJldHJ5KXJldHVybjtzdGFydGVkPXRydWU7CiAgaWYoIVdQQXBpLnVybCgpKXtzaG93Q29uZmlnKCcnKTtyZXR1cm59CiAgdHJ5ewog',
'ICAgY29uc3QgaW5mbz1hd2FpdCBXUEFwaS5ib290c3RyYXAoKTsKICAgIGlmKGluZm8ubmVlZHNTZXR1cCl7c2hvd1NldHVwKGluZm8pO3JldHVybn0KICAg',
'IGlmKFdQQXBpLmF1dGhlbnRpY2F0ZWQoKSl7CiAgICAgIHRyeXthd2FpdCBXUEFwaS5jYWxsKCdnZXREYXRhJyxbXSk7bWU9V1BBcGkudXNlcigpO2dhdGVF',
'bD8ucmVtb3ZlKCk7Z2F0ZUVsPW51bGw7V1BBcGkucmVzb2x2ZSgpO3JldHVybn0KICAgICAgY2F0Y2goZSl7V1BBcGkuY2xlYXJBdXRoKCl9CiAgICB9CiAg',
'ICBzaG93TG9naW4oJycpOwogIH1jYXRjaChlKXtzaG93Q29uZmlnKGU/Lm1lc3NhZ2V8fCfYqti52LDYsSDYp9mE2KfYqti12KfZhCcpfQp9CmZ1bmN0aW9u',
'IHJlZnJlc2hVc2VycygpewogIGNvbnN0IGxpc3Q9JCgnI3dwVXNlckxpc3QnKTtpZighbGlzdHx8IW1lfHxtZS5yb2xlIT09J2FkbWluJylyZXR1cm47CiAg',
'V1BBcGkuY2FsbCgnbGlzdFVzZXJzJyxbXSkudGhlbih1c2Vycz0+ewogICAgY29uc3QgdGFyZ2V0PSQoJyN3cFVzZXJMaXN0Jyk7aWYoIXRhcmdldClyZXR1',
'cm47CiAgICB0YXJnZXQuaW5uZXJIVE1MPSh1c2Vyc3x8W10pLm1hcCh1PT4nPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ianVzdGlmeS1jb250ZW50OnNwYWNl',
'LWJldHdlZW47Ym9yZGVyLWJvdHRvbToxcHggc29saWQgdmFyKC0tbGluZSk7cGFkZGluZzo4cHggMCI+PGRpdj48Yj4nK2VzYyh1Lm5hbWUpKyc8L2I+PGRp',
'diBjbGFzcz0ibXV0Ij4nK2VzYyh1LnVpZCkrJyDCtyAnK2VzYyhST0xFW3Uucm9sZV18fHUucm9sZSkrJyDCtyAnKyh1LmFjdGl2ZT8n2YbYtNi3Jzon2YXZ',
'iNmC2YjZgScpKyh1LnJlY3ZOYW1lPycgwrcgJytlc2ModS5yZWN2TmFtZSk6JycpKyc8L2Rpdj48L2Rpdj48ZGl2IGNsYXNzPSJyb3ciPjxidXR0b24gdHlw',
'ZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLXdwLXJlc2V0PSInK2VzYyh1LnVpZCkrJyI+2KrYutmK2YrYsSBQSU48L2J1dHRvbj48YnV0dG9uIHR5cGU9',
'ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS13cC1hY3RpdmU9IicrZXNjKHUudWlkKSsnIiBkYXRhLWFjdGl2ZT0iJysodS5hY3RpdmU/JzAnOicxJykrJyI+',
'JysodS5hY3RpdmU/J9il2YrZgtin2YEnOifYqtmB2LnZitmEJykrJzwvYnV0dG9uPjwvZGl2PjwvZGl2PicpLmpvaW4oJycpfHwnPHAgY2xhc3M9Im11dCI+',
'2YTYpyDZitmI2KzYryDZhdiz2KrYrtiv2YXZiNmGLjwvcD4nOwogIH0pLmNhdGNoKGU9Pntjb25zdCB0YXJnZXQ9JCgnI3dwVXNlckxpc3QnKTtpZih0YXJn',
'ZXQpdGFyZ2V0LnRleHRDb250ZW50PSfYqti52LDYsSDYqtit2YXZitmEINin2YTZhdiz2KrYrtiv2YXZitmGOiAnK2UubWVzc2FnZX0pOwp9CmNvbnN0IEI9',
'ewogIGxvYWQoKXttZT1XUEFwaS51c2VyKCl8fG1lfSwKICBjYW4oYSl7Y29uc3Qgcj0obWV8fFdQQXBpLnVzZXIoKSk/LnJvbGU7aWYoYT09PSdhZG1pbicp',
'cmV0dXJuIHI9PT0nYWRtaW4nO3JldHVybiByPT09J2FkbWluJ3x8cj09PSdrZWVwZXInfSwKICBwYWdlKGspe2NvbnN0IHI9KG1lfHxXUEFwaS51c2VyKCkp',
'Py5yb2xlO2lmKHI9PT0nYWRtaW4nKXJldHVybiB0cnVlO2lmKHI9PT0na2VlcGVyJylyZXR1cm4gayE9PSdzZXR0aW5ncyc7cmV0dXJuIFZJRVdfUEcuaW5j',
'bHVkZXMoayl9LAogIHBhZ2VzKGwpe3JldHVybiBsLmZpbHRlcihwPT5CLnBhZ2UocFswXSkpfSwKICB1c2VyKCl7cmV0dXJuIG1lfHxXUEFwaS51c2VyKCl9',
'LAogIHNlbGZQaW4oKXtyZXR1cm4gZmFsc2V9LAogIG5hdkh0bWwoKXtjb25zdCB1PUIudXNlcigpO3JldHVybiB1Pyc8YnV0dG9uIGRhdGEtbWU9IjEiPjxz',
'dmcgdmlld0JveD0iMCAwIDI0IDI0Ij48Y2lyY2xlIGN4PSIxMiIgY3k9IjgiIHI9IjQiLz48cGF0aCBkPSJNNCAyMWMwLTQgNC02IDgtNnM4IDIgOCA2Ii8+',
'PC9zdmc+Jytlc2ModS5uYW1lKSsnIMK3ICcrZXNjKFJPTEVbdS5yb2xlXXx8dS5yb2xlKSsnPC9idXR0b24+JzonJ30sCiAgaHRtbCgpe2lmKCFCLmNhbign',
'YWRtaW4nKSlyZXR1cm4gJyc7c2V0VGltZW91dChyZWZyZXNoVXNlcnMsMCk7cmV0dXJuICc8ZGl2IGNsYXNzPSJjYXJkIiBpZD0id3BVc2VycyIgc3R5bGU9',
'Im1heC13aWR0aDo4NjBweDttYXJnaW4tYm90dG9tOjE0cHgiPjxoMj7Yp9mE2YXYs9iq2K7Yr9mF2YjZhiDZiNin2YTYtdmE2KfYrdmK2KfYqjwvaDI+PHAg',
'Y2xhc3M9Im11dCI+2KXZhti02KfYoSDYp9mE2K3Ys9in2KjYp9iqINmI2KXZitmC2KfZgdmH2Kcg2YjYpdi52KfYr9ipINiq2LnZitmK2YYgUElOLiDZhdiz',
'2KrZhNmFINin2YTZg9mH2LHYqNin2KEg2YrYrdiq2KfYrCDYp9iz2YUg2KfYs9iq2YTYp9mFINmF2LfYp9io2YLZi9inINmE2YTYp9iz2YUg2KfZhNmF2LPY',
'rNmEINmB2Yog2KfZhNit2LHZg9ipLjwvcD48Zm9ybSBpZD0id3BVc2VyRm9ybSIgY2xhc3M9ImZvcm0iPjxsYWJlbD7Yp9iz2YUg2KfZhNmF2LPYqtiu2K/Z',
'hTxpbnB1dCBuYW1lPSJ1aWQiIHJlcXVpcmVkIG1pbmxlbmd0aD0iMyIgbWF4bGVuZ3RoPSIzMCIgcGF0dGVybj0iW0EtWmEtejAtOS5fLV0rIiBzdHlsZT0i',
'ZGlyZWN0aW9uOmx0ciI+PC9sYWJlbD48bGFiZWw+2KfZhNin2LPZhSDYp9mE2LjYp9mH2LE8aW5wdXQgbmFtZT0ibmFtZSIgcmVxdWlyZWQgbWF4bGVuZ3Ro',
'PSI2MCI+PC9sYWJlbD48bGFiZWw+2KfZhNi12YTYp9it2YrYqTxzZWxlY3QgbmFtZT0icm9sZSI+PG9wdGlvbiB2YWx1ZT0ia2VlcGVyIj7Yo9mF2YrZhiDZ',
'hdiu2LLZhjwvb3B0aW9uPjxvcHRpb24gdmFsdWU9ImVsZWN0cmljYWwiPtmF2LPYqtmE2YUg2YPZh9ix2KjYp9ihPC9vcHRpb24+PG9wdGlvbiB2YWx1ZT0i',
'dmlld2VyIj7Zhdi02KfZh9iv2Kkg2YHZgti3PC9vcHRpb24+PG9wdGlvbiB2YWx1ZT0iYWRtaW4iPtmF2K/ZitixPC9vcHRpb24+PC9zZWxlY3Q+PC9sYWJl',
'bD48bGFiZWw+2KfYs9mFINin2YTYp9iz2KrZhNin2YUgKNmE2YTZg9mH2LHYqNin2KEpPGlucHV0IG5hbWU9InJlY3ZOYW1lIiBtYXhsZW5ndGg9IjgwIj48',
'L2xhYmVsPjxsYWJlbD5QSU4g2YXZhiA2INil2YTZiSAxMiDYsdmC2YXZi9inPGlucHV0IG5hbWU9InBpbiIgdHlwZT0icGFzc3dvcmQiIGlucHV0bW9kZT0i',
'bnVtZXJpYyIgbWlubGVuZ3RoPSI2IiBtYXhsZW5ndGg9IjEyIiBwbGFjZWhvbGRlcj0i2YXYt9mE2YjYqCDZhNmE2YXYs9iq2K7Yr9mFINin2YTYrNiv2YrY',
'ryDZgdmC2LciPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4INin2YTZhdiz2KrYrtiv2YU8L2J1dHRvbj48L2Zvcm0+PGRpdiBpZD0i',
'd3BVc2VyRXJyIiBjbGFzcz0ibXV0Ij48L2Rpdj48ZGl2IGlkPSJ3cFVzZXJMaXN0IiBzdHlsZT0ibWFyZ2luLXRvcDoxMnB4Ij7YrNin2LHZiiDYqtit2YXZ',
'itmEINin2YTZhdiz2KrYrtiv2YXZitmG4oCmPC9kaXY+PC9kaXY+J30sCiAgbWUoKXsKICAgIGNvbnN0IHU9Qi51c2VyKCk7aWYoIXUpcmV0dXJuOwogICAg',
'Y29uc3Qgb2xkPXByb21wdCgn2KPYr9iu2YQgUElOINin2YTYrdin2YTZiiDZhNiq2LrZitmK2LHZhycpO2lmKG9sZD09PW51bGwpcmV0dXJuOwogICAgY29u',
'c3QgbmV4dD1wcm9tcHQoJ9ij2K/YrtmEIFBJTiDYp9mE2KzYr9mK2K8gKDYg2KXZhNmJIDEyINix2YLZhdmL2KcpJyk7aWYobmV4dD09PW51bGwpcmV0dXJu',
'OwogICAgV1BBcGkuY2FsbCgnY2hhbmdlT3duUGluJyxbb2xkLG5leHRdKS50aGVuKCgpPT57YWxlcnQoJ9iq2YUg2KrYutmK2YrYsSBQSU4uINiz2KzZkdmE',
'INin2YTYr9iu2YjZhCDZhdix2Kkg2KPYrtix2YkuJyk7V1BBcGkuY2xlYXJBdXRoKCk7bG9jYXRpb24ucmVsb2FkKCl9KS5jYXRjaChlPT5hbGVydChlLm1l',
'c3NhZ2UpKTsKICB9Cn07CndpbmRvdy5CQlU9QjsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBlPT57CiAgaWYoZS50YXJnZXQu',
'aWQhPT0nd3BVc2VyRm9ybScpcmV0dXJuO2UucHJldmVudERlZmF1bHQoKTsKICBjb25zdCBmb3JtPWUudGFyZ2V0LHY9T2JqZWN0LmZyb21FbnRyaWVzKG5l',
'dyBGb3JtRGF0YShmb3JtKSksbXNnPSQoJyN3cFVzZXJFcnInKTsKICBtc2cudGV4dENvbnRlbnQ9J9is2KfYsdmKINin2YTYrdmB2LjigKYnOwogIHRyeXth',
'd2FpdCBXUEFwaS5jYWxsKCdzYXZlVXNlcicsW3t1aWQ6di51aWQudHJpbSgpLG5hbWU6di5uYW1lLnRyaW0oKSxyb2xlOnYucm9sZSxyZWN2TmFtZTp2LnJl',
'Y3ZOYW1lLnRyaW0oKSxwaW46di5waW59XSk7bXNnLnRleHRDb250ZW50PSfYqtmFINit2YHYuCDYp9mE2YXYs9iq2K7Yr9mFJztmb3JtLnJlc2V0KCk7cmVm',
'cmVzaFVzZXJzKCl9CiAgY2F0Y2goeCl7bXNnLnRleHRDb250ZW50PXg/Lm1lc3NhZ2V8fCfYqti52LDYsSDYrdmB2Lgg2KfZhNmF2LPYqtiu2K/ZhSd9Cn0p',
'Owpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsYXN5bmMgZT0+ewogIGNvbnN0IGE9ZS50YXJnZXQuY2xvc2VzdCgnW2RhdGEtd3AtYWN0aXZl',
'XScpO2lmKGEpe2EuZGlzYWJsZWQ9dHJ1ZTt0cnl7YXdhaXQgV1BBcGkuY2FsbCgnc2V0VXNlckFjdGl2ZScsW2EuZGF0YXNldC53cEFjdGl2ZSxhLmRhdGFz',
'ZXQuYWN0aXZlPT09JzEnXSk7cmVmcmVzaFVzZXJzKCl9Y2F0Y2goeCl7YWxlcnQoeC5tZXNzYWdlKTthLmRpc2FibGVkPWZhbHNlfXJldHVybn0KICBjb25z',
'dCByPWUudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLXdwLXJlc2V0XScpO2lmKHIpe2NvbnN0IHBpbj1wcm9tcHQoJ1BJTiDYp9mE2KzYr9mK2K8gKDYg2KXZhNmJ',
'IDEyINix2YLZhdmL2KcpJyk7aWYocGluPT09bnVsbClyZXR1cm47dHJ5e2F3YWl0IFdQQXBpLmNhbGwoJ3Jlc2V0VXNlclBpbicsW3IuZGF0YXNldC53cFJl',
'c2V0LHBpbl0pO2FsZXJ0KCfYqtmFINiq2LrZitmK2LEgUElOINmI2KXYqNi32KfZhCDYp9mE2KzZhNiz2KfYqiDYp9mE2YLYr9mK2YXYqScpO3JlZnJlc2hV',
'c2VycygpfWNhdGNoKHgpe2FsZXJ0KHgubWVzc2FnZSl9cmV0dXJufQp9KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignRE9NQ29udGVudExvYWRlZCcs',
'KCk9PnN0YXJ0KGZhbHNlKSx7b25jZTp0cnVlfSk7CmlmKGRvY3VtZW50LnJlYWR5U3RhdGUhPT0nbG9hZGluZycpc3RhcnQoZmFsc2UpOwp9KSgpOwoKPC9z',
'Y3JpcHQ+CjwvYm9keT4KPC9odG1sPgo='
];
