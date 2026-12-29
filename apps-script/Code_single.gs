// مخازن بنبان: الربط بين البرنامج والشيت
// ملف واحد جاهز: لا تستخدميه مع Code.gs (استخدمي واحد بس)
var BB_SINGLE_ = true;
function doGet() {
  guardBundle_();
  var html = Utilities.newBlob(Utilities.base64Decode(PAGE_B64_.join(''))).getDataAsString('UTF-8');
  return HtmlService.createHtmlOutput(html)
    .setTitle('مخازن بنبان')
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
  if (lockedOut_(uid)) throw new Error('LOCKED: المحاولات كتير. جرّبي بعد 10 دقائق');
  var u = /^[a-z0-9._-]{3,30}$/.test(uid) ? getUser_(uid) : null;
  var ok = !!u && u.active !== false && verifyPin_(u, pin);
  if (!ok) { noteFail_(uid); throw new Error('اسم المستخدم أو الرقم السري غلط'); }
  CacheService.getScriptCache().remove(failKey_(uid));
  if (u.scheme !== 'v2') { // ترقية تلقائية للتجزئة الجديدة
    var c = newCred_(normPin_(pin));
    locked_(function () { var f = getUser_(u.uid) || u; f.scheme = c.scheme; f.salt = c.salt; f.iter = c.iter; f.h = c.h; putUser_(f); });
  }
  return getUser_(u.uid) || u;
}
function login(uid, pin) {
  guardBundle_();
  var u = checkCred_(uid, pin);
  var token = randHex_(48);
  CacheService.getScriptCache().put('BB_S_' + token, JSON.stringify({ uid: u.uid, at: Date.now() }), SESSION_TTL_);
  audit_({ uid: u.uid, name: u.name, role: u.role }, 'login', u.uid, 'login', '', '', '');
  return { token: token, user: pubUser_(u), ttl: SESSION_TTL_ };
}
function logout_(ctx) { CacheService.getScriptCache().remove('BB_S_' + ctx.token); return true; }
function session_(token) {
  var raw = /^[a-f0-9]{48}$/.test(String(token || '')) ? CacheService.getScriptCache().get('BB_S_' + token) : null;
  if (!raw) throw new Error('AUTH: سجّلي الدخول من جديد');
  var s = JSON.parse(raw), u = getUser_(s.uid);
  if (!u || u.active === false) throw new Error('AUTH: الحساب غير مفعّل');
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
  putUser_({ uid: uid, name: str_(name), role: 'admin', recvName: '', active: true, scheme: c.scheme, salt: c.salt, iter: c.iter, h: c.h, created: now_(), createdBy: 'setup' });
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
  u.scheme = c.scheme; u.salt = c.salt; u.iter = c.iter; u.h = c.h; u.active = true; putUser_(u);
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
    var uid = base, n = 1;
    while (getUser_(uid)) { n++; uid = base + n; }
    if (uid.length < 3) uid = (uid + 'usr').slice(0, 30);
    putUser_({ uid: uid, name: String(o.name).slice(0, 60), role: o.role, recvName: '', active: true, scheme: 'legacy', salt: String(o.salt), h: String(o.h), created: now_(), createdBy: 'migrate' });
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
    u.name = str_(d.name); u.role = d.role; u.recvName = str_(d.recvName); if (u.active === undefined) u.active = true;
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
    u.active = !!active; putUser_(u);
    audit_(ctx, 'setUserActive', u.uid, active ? 'enable' : 'disable', '', '', '');
    return listUsers_(ctx);
  });
}
function resetUserPin_(ctx, uid, newPin) {
  return locked_(function () {
    var u = getUser_(String(uid || '').toLowerCase());
    if (!u) throw new Error('المستخدم مش موجود');
    var pin = normPin_(newPin); checkNewPin_(pin);
    var c = newCred_(pin); u.scheme = c.scheme; u.salt = c.salt; u.iter = c.iter; u.h = c.h; putUser_(u);
    CacheService.getScriptCache().remove(failKey_(u.uid));
    audit_(ctx, 'resetUserPin', u.uid, 'reset-pin', '', '', '');
    return true;
  });
}
function changeOwnPin_(ctx, oldPin, newPin) {
  var u = getUser_(ctx.uid);
  if (!u || !verifyPin_(u, oldPin)) { noteFail_(ctx.uid); throw new Error('الرقم السري الحالي غلط'); }
  var pin = normPin_(newPin); checkNewPin_(pin);
  var c = newCred_(pin);
  return locked_(function () {
    var f = getUser_(ctx.uid); f.scheme = c.scheme; f.salt = c.salt; f.iter = c.iter; f.h = c.h; putUser_(f);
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
  s.getRange(row, 1, 1, ID_COL).setValues([values]);
  var head = s.getRange(1, ID_COL + 1, 1, LAST_COL - ID_COL);
  if (s.getRange(1, ID_COL + 1).getValue() === '') head.setValues([['Entered_By', 'Entered_At', 'WSig_By', 'WSig_At', 'WSig_Method', 'ESig_By', 'ESig_At', 'ESig_Method', 'Void_Link']]);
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
    list.forEach(function (t, i) { writeTx_(ctx, s, rows[i], t, sigsOf(t)); written.push(rows[i]); });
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
  var seen = {};
  rows_(TX, TX_FIRST, 15).forEach(function (r) { if (str_(r[5]) !== '') seen[dupKey_(r[5], r[1], r[2], r[3], r[11])] = 1; });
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
      var signed = /^Yes/.test(str_(cur[6])) && NEED_SIGN_[str_(cur[1])] || /^Yes/.test(str_(cur[7])) && NEED_SIGN_[str_(cur[1])] && str_(cur[C_EBY - 1]);
      var keyEdit = p.date || typeof p.ref === 'string' || typeof p.recv === 'string' || typeof p.hand === 'string';
      if (signed && keyEdit && (p.date && p.date !== str_(cur[0]) || typeof p.ref === 'string' && p.ref !== str_(cur[5]) || typeof p.recv === 'string' && p.recv !== str_(cur[8]) || typeof p.hand === 'string' && p.hand !== str_(cur[9])))
        throw new Error('الحركة موقّعة: مينفعش تعدّلي التاريخ أو الإذن أو المستلم/المسلّم بعد التوقيع. الغيها بحركة عكسية وسجلي جديدة');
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
  var out = {}, s = ss_().getSheetByName(CP);
  if (!Array.isArray(ids) || ids.length > 200 || !s || s.getLastRow() < 2) return out;
  s.getRange(2, 1, s.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (ids.indexOf(String(r[0])) >= 0 && PHOTO_RE.test(String(r[1]))) out[r[0]] = r[1];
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
  return locked_(function () {
    var all = ledgerRows_(), v = all.filter(function (e) { return e.ev === d.ev && /^variance/.test(e.type); })[0];
    if (!v) throw new Error('الفرق مش موجود');
    if (all.some(function (e) { return e.type === 'settle' && e.link === d.ev; })) throw new Error('الفرق ده اتسوّى قبل كده');
    var date = validDate_(d.date) ? d.date : today_();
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
  getData: { r: ALL_, d: 1 }, logout: { r: ALL_ }, changeOwnPin: { r: ALL_ }, getCustodyLedger: { r: ALL_ }, getPhotos: { r: ALL_ },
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
'bjowfVtoaWRkZW5de2Rpc3BsYXk6bm9uZSFpbXBvcnRhbnR9PC9zdHlsZT4KPHRpdGxlPtmF2K7Yp9iy2YYg2KjZhtio2KfZhjwvdGl0bGU+CjxtZXRhIG5h',
'bWU9ImFwcC12ZXJzaW9uIiBjb250ZW50PSJ2MTQgLSAyMDI2LTEyLTI0Ij4KPG1ldGEgbmFtZT0iY2xhdWRlOnNlYXJjaCIgY29udGVudD0i2KjYsdmG2KfZ',
'hdisINmF2K7Yp9iy2YYgQUJFU08g2YggQUVTTyDZhNmF2K3Yt9ipINio2YbYqNin2YY6INmE2YjYrdipINiq2K3Zg9mFINmF2KrYrdix2YPYqdiMINit2LHZ',
'g9in2Kog2LXYsdmBINmI2KfYs9iq2YTYp9mFINmI2KrYrdmI2YrZhNiMINis2LHYryDYqNmD2YjYryBRUtiMINit2KfZhNipINin2YTZhdiu2LLZiNmG2Iwg',
'2KrZgtix2YrYsSDYp9iz2KrZh9mE2KfZgyDZiNi52YfYr9ipINij2K/ZiNin2KouIFNvbGFyIHBsYW50IHNwYXJlIHBhcnRzIHdhcmVob3VzZSBzeXN0ZW0g',
'd2l0aCBRUiBzdG9ja3Rha2luZy4iPgo8bWV0YSBuYW1lPSJjbGF1ZGU6dmlld3BvcnQtZml0LXNpZGVzIiBjb250ZW50PSJjb3ZlciI+CjxsaW5rIHJlbD0i',
'c3R5bGVzaGVldCIgaHJlZj0iaHR0cHM6Ly9mb250cy5nb29nbGVhcGlzLmNvbS9jc3MyP2ZhbWlseT1DYWlybzp3Z2h0QDQwMDs2MDA7NzAwOzkwMCZkaXNw',
'bGF5PXN3YXAiPgo8c3R5bGU+Ci8qIGFwcCBzaGVsbDogZGFyayByYWlsICsgd29yayBhcmVhOyBibHVlID0gd2FyZWhvdXNlIDEsIG9yYW5nZSA9IHdhcmVo',
'b3VzZSAyICovCjpyb290ey0tYmc6I2VlZjFmNjstLWNhcmQ6I2ZmZjstLWZnOiMxNDFiMmQ7LS1tdXQ6IzVkNjg4MTstLWxpbmU6I2RkZTJlYzstLXJhaWw6',
'IzEyMWEyZTstLXJhaWxmZzojYWViOGQwOy0tdzE6IzJhNzhkNjstLXcyOiNlYjY4MzQ7LS1hY2M6I2Y1YjgxZjstLWFjY2ZnOiMyNDFhMDA7LS1vazojMTQ4',
'NzRmOy0tYmFkOiNjYzMzNDA7LS1zb2Z0OiNmNGY2ZmF9CkBtZWRpYSAocHJlZmVycy1jb2xvci1zY2hlbWU6ZGFyayl7OnJvb3Q6bm90KFtkYXRhLXRoZW1l',
'PSJsaWdodCJdKXstLWJnOiMwZDExMWM7LS1jYXJkOiMxNjFjMmI7LS1mZzojZThlY2Y2Oy0tbXV0OiM5N2EyYmI7LS1saW5lOiMyODMxNDc7LS1yYWlsOiMw',
'OTBkMTc7LS1yYWlsZmc6IzlhYTViZjstLXcxOiMzOTg3ZTU7LS13MjojZDk1OTI2Oy0tb2s6IzNmYmY3ZjstLWJhZDojZjA3MDdhOy0tc29mdDojMWQyNDM2',
'O2NvbG9yLXNjaGVtZTpkYXJrfX0KOnJvb3RbZGF0YS10aGVtZT0iZGFyayJdey0tYmc6IzBkMTExYzstLWNhcmQ6IzE2MWMyYjstLWZnOiNlOGVjZjY7LS1t',
'dXQ6Izk3YTJiYjstLWxpbmU6IzI4MzE0NzstLXJhaWw6IzA5MGQxNzstLXJhaWxmZzojOWFhNWJmOy0tdzE6IzM5ODdlNTstLXcyOiNkOTU5MjY7LS1vazoj',
'M2ZiZjdmOy0tYmFkOiNmMDcwN2E7LS1zb2Z0OiMxZDI0MzY7Y29sb3Itc2NoZW1lOmRhcmt9Cip7Ym94LXNpemluZzpib3JkZXItYm94fQpib2R5e2JhY2tn',
'cm91bmQ6dmFyKC0tYmcpO2NvbG9yOnZhcigtLWZnKTtmb250OjE0cHgvMS42IENhaXJvLHN5c3RlbS11aSxUYWhvbWEsc2Fucy1zZXJpZjtkaXJlY3Rpb246',
'cnRsfQouYXBwe2Rpc3BsYXk6Z3JpZDtncmlkLXRlbXBsYXRlLWNvbHVtbnM6MjIwcHggbWlubWF4KDAsMWZyKTttaW4taGVpZ2h0OjEwMHZoO2RpcmVjdGlv',
'bjpydGx9Cm5hdntiYWNrZ3JvdW5kOnZhcigtLXJhaWwpO2NvbG9yOnZhcigtLXJhaWxmZyk7cGFkZGluZzoxOHB4IDEycHg7ZGlzcGxheTpmbGV4O2ZsZXgt',
'ZGlyZWN0aW9uOmNvbHVtbjtnYXA6NHB4O3Bvc2l0aW9uOnN0aWNreTt0b3A6MDtoZWlnaHQ6MTAwdmh9Ci5sb2dve2Rpc3BsYXk6ZmxleDthbGlnbi1pdGVt',
'czpjZW50ZXI7Z2FwOjEwcHg7Y29sb3I6I2ZmZjtmb250LXdlaWdodDo5MDA7Zm9udC1zaXplOjIwcHg7bWFyZ2luOjAgNnB4IDE2cHh9Ci5sb2dvIGl7d2lk',
'dGg6MzRweDtoZWlnaHQ6MzRweDtib3JkZXItcmFkaXVzOjlweDtiYWNrZ3JvdW5kOnZhcigtLWFjYyk7ZGlzcGxheTpncmlkO3BsYWNlLWl0ZW1zOmNlbnRl',
'cjtjb2xvcjp2YXIoLS1hY2NmZyk7Zm9udC1zdHlsZTpub3JtYWx9Cm5hdiBidXR0b257YWxsOnVuc2V0O2N1cnNvcjpwb2ludGVyO2Rpc3BsYXk6ZmxleDtn',
'YXA6MTBweDthbGlnbi1pdGVtczpjZW50ZXI7cGFkZGluZzoxMHB4IDEycHg7Ym9yZGVyLXJhZGl1czoxMHB4O2ZvbnQtd2VpZ2h0OjYwMDt3aGl0ZS1zcGFj',
'ZTpub3dyYXB9Cm5hdiBidXR0b24gc3Zne3dpZHRoOjE5cHg7aGVpZ2h0OjE5cHg7ZmxleDpub25lO2ZpbGw6bm9uZTtzdHJva2U6Y3VycmVudENvbG9yO3N0',
'cm9rZS13aWR0aDoxLjg7c3Ryb2tlLWxpbmVjYXA6cm91bmQ7c3Ryb2tlLWxpbmVqb2luOnJvdW5kfQpuYXYgYnV0dG9uOmhvdmVye2NvbG9yOiNmZmY7YmFj',
'a2dyb3VuZDojZmZmZmZmMTJ9Cm5hdiBidXR0b25bYXJpYS1jdXJyZW50PSJwYWdlIl17YmFja2dyb3VuZDp2YXIoLS1hY2MpO2NvbG9yOnZhcigtLWFjY2Zn',
'KX0KbmF2IGJ1dHRvbjpmb2N1cy12aXNpYmxlLC5idG46Zm9jdXMtdmlzaWJsZXtvdXRsaW5lOjJweCBzb2xpZCB2YXIoLS1hY2MpO291dGxpbmUtb2Zmc2V0',
'OjJweH0KLnN0YXR1c3ttYXJnaW4tdG9wOmF1dG87Zm9udC1zaXplOjEycHg7cGFkZGluZzo4cHggMTBweDtkaXNwbGF5OmZsZXg7Z2FwOjhweDthbGlnbi1p',
'dGVtczpjZW50ZXJ9Ci5kb3R7d2lkdGg6OHB4O2hlaWdodDo4cHg7Ym9yZGVyLXJhZGl1czo1MCU7YmFja2dyb3VuZDojM2ZiZjdmO2FuaW1hdGlvbjpwdWxz',
'ZSAxLjZzIGluZmluaXRlO2ZsZXg6bm9uZX0KQGtleWZyYW1lcyBwdWxzZXs1MCV7b3BhY2l0eTouMzt0cmFuc2Zvcm06c2NhbGUoLjcpfX0KbWFpbntwYWRk',
'aW5nLWJsb2NrOjIwcHggNDBweDtwYWRkaW5nLWxlZnQ6bWF4KDIwcHgsZW52KHNhZmUtYXJlYS1pbnNldC1sZWZ0LDBweCkpO3BhZGRpbmctcmlnaHQ6bWF4',
'KDIwcHgsZW52KHNhZmUtYXJlYS1pbnNldC1yaWdodCwwcHgpKTttaW4td2lkdGg6MH0KaGVhZGVye2Rpc3BsYXk6ZmxleDtqdXN0aWZ5LWNvbnRlbnQ6c3Bh',
'Y2UtYmV0d2VlbjthbGlnbi1pdGVtczpjZW50ZXI7Z2FwOjEycHg7ZmxleC13cmFwOndyYXA7bWFyZ2luLWJvdHRvbToxNnB4fQpoMXtmb250LXNpemU6MjJw',
'eDttYXJnaW46MDtmb250LXdlaWdodDo5MDB9aDJ7Zm9udC1zaXplOjE1cHg7bWFyZ2luOjAgMCAxMHB4fQouZ3JpZHtkaXNwbGF5OmdyaWQ7Z2FwOjE0cHg7',
'bWFyZ2luLWJvdHRvbToxNHB4fQouZzR7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVhdCg0LG1pbm1heCgwLDFmcikpfS5nMntncmlkLXRlbXBsYXRlLWNv',
'bHVtbnM6cmVwZWF0KDIsbWlubWF4KDAsMWZyKSl9Ci5jYXJke2JhY2tncm91bmQ6dmFyKC0tY2FyZCk7Ym9yZGVyOjFweCBzb2xpZCB2YXIoLS1saW5lKTti',
'b3JkZXItcmFkaXVzOjE0cHg7cGFkZGluZzoxNnB4O21pbi13aWR0aDowfQouYW5pbSAuY2FyZHthbmltYXRpb246cmlzZSAuNXMgZWFzZSBib3RofS5hbmlt',
'IC5ncmlkPi5jYXJkOm50aC1jaGlsZCgyKXthbmltYXRpb24tZGVsYXk6LjA3c30uYW5pbSAuZ3JpZD4uY2FyZDpudGgtY2hpbGQoMyl7YW5pbWF0aW9uLWRl',
'bGF5Oi4xNHN9LmFuaW0gLmdyaWQ+LmNhcmQ6bnRoLWNoaWxkKDQpe2FuaW1hdGlvbi1kZWxheTouMjFzfQpAa2V5ZnJhbWVzIHJpc2V7ZnJvbXt0cmFuc2Zv',
'cm06dHJhbnNsYXRlWSgxNHB4KTtvcGFjaXR5Oi4yfX0KLmtwaSBie2Rpc3BsYXk6YmxvY2s7Zm9udC1zaXplOjI4cHg7Zm9udC13ZWlnaHQ6OTAwO2xpbmUt',
'aGVpZ2h0OjEuMztmb250LXZhcmlhbnQtbnVtZXJpYzp0YWJ1bGFyLW51bXN9Ci5rcGkgc3Bhbntjb2xvcjp2YXIoLS1tdXQpfQouYnRue2ZvbnQ6aW5oZXJp',
'dDtmb250LXdlaWdodDo3MDA7Ym9yZGVyOjFweCBzb2xpZCB2YXIoLS1saW5lKTtiYWNrZ3JvdW5kOnZhcigtLWNhcmQpO2NvbG9yOnZhcigtLWZnKTtib3Jk',
'ZXItcmFkaXVzOjEwcHg7cGFkZGluZzo3cHggMTRweDtjdXJzb3I6cG9pbnRlcjtkaXNwbGF5OmlubGluZS1ibG9ja30KLmJ0bjpob3Zlcntib3JkZXItY29s',
'b3I6dmFyKC0tbXV0KX0uYnRuLnByaXtiYWNrZ3JvdW5kOnZhcigtLWFjYyk7Ym9yZGVyLWNvbG9yOnZhcigtLWFjYyk7Y29sb3I6dmFyKC0tYWNjZmcpfS5i',
'dG4uYmFke2NvbG9yOnZhcigtLWJhZCl9LmJ0bjpkaXNhYmxlZHtvcGFjaXR5Oi41O2N1cnNvcjpkZWZhdWx0fQouYnRuLm9ue2JhY2tncm91bmQ6dmFyKC0t',
'ZmcpO2NvbG9yOnZhcigtLWNhcmQpO2JvcmRlci1jb2xvcjp2YXIoLS1mZyl9CmlucHV0LHNlbGVjdHtmb250OmluaGVyaXQ7YmFja2dyb3VuZDp2YXIoLS1z',
'b2Z0KTtjb2xvcjp2YXIoLS1mZyk7Ym9yZGVyOjFweCBzb2xpZCB2YXIoLS1saW5lKTtib3JkZXItcmFkaXVzOjEwcHg7cGFkZGluZzo4cHggMTBweDt3aWR0',
'aDoxMDAlO21pbi13aWR0aDowfQpsYWJlbHtkaXNwbGF5OmJsb2NrO2ZvbnQtd2VpZ2h0OjYwMDtjb2xvcjp2YXIoLS1tdXQpO2ZvbnQtc2l6ZToxMnB4fQou',
'cm93e2Rpc3BsYXk6ZmxleDtnYXA6OHB4O2ZsZXgtd3JhcDp3cmFwO2FsaWduLWl0ZW1zOmVuZH0ucm93PmxhYmVse2ZsZXg6MSAxIDE1MHB4fQoudGFua3N7',
'ZGlzcGxheTpncmlkO2dyaWQtdGVtcGxhdGUtY29sdW1uczoxZnIgMWZyO2dhcDoxNHB4fQoudGFua3thbGw6dW5zZXQ7Y3Vyc29yOnBvaW50ZXI7dGV4dC1h',
'bGlnbjpjZW50ZXI7Ym9yZGVyLXJhZGl1czoxMnB4O3BhZGRpbmc6NnB4fQoudGFuay5zZWx7YmFja2dyb3VuZDp2YXIoLS1zb2Z0KTtvdXRsaW5lOjJweCBz',
'b2xpZCB2YXIoLS1saW5lKX0udGFuazpmb2N1cy12aXNpYmxle291dGxpbmU6MnB4IHNvbGlkIHZhcigtLWFjYyl9Ci50YW5rIHN2Z3t3aWR0aDoxMDAlO21h',
'eC13aWR0aDoxOTBweDtoZWlnaHQ6MTUwcHh9Ci53YXZle2FuaW1hdGlvbjp3YXZlIDNzIGxpbmVhciBpbmZpbml0ZX1Aa2V5ZnJhbWVzIHdhdmV7dG97dHJh',
'bnNmb3JtOnRyYW5zbGF0ZVgoLTgwcHgpfX0KLmFuaW0gLmZpbGx7YW5pbWF0aW9uOmZpbGwgMS4zcyBjdWJpYy1iZXppZXIoLjIsLjgsLjIsMSkgYm90aH1A',
'a2V5ZnJhbWVzIGZpbGx7ZnJvbXt0cmFuc2Zvcm06dHJhbnNsYXRlWSgxMjBweCl9fQouYW5pbSAuYmFye2FuaW1hdGlvbjpncm93IC45cyBjdWJpYy1iZXpp',
'ZXIoLjIsLjgsLjIsMSkgYm90aDt0cmFuc2Zvcm0tb3JpZ2luOnJpZ2h0fUBrZXlmcmFtZXMgZ3Jvd3tmcm9te3RyYW5zZm9ybTpzY2FsZVgoMCl9fQouYW5p',
'bSAuc2Vne2FuaW1hdGlvbjpzZWcgMS4xcyBlYXNlIGJvdGh9QGtleWZyYW1lcyBzZWd7ZnJvbXtzdHJva2UtZGFzaGFycmF5OjAgNDAwfX0KLmFuaW0gLmRy',
'YXd7c3Ryb2tlLWRhc2hhcnJheToxO2FuaW1hdGlvbjpkcmF3IDEuNnMgZWFzZSBib3RofUBrZXlmcmFtZXMgZHJhd3tmcm9te3N0cm9rZS1kYXNob2Zmc2V0',
'OjF9fQouYnJvd3tkaXNwbGF5OmdyaWQ7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOjExMHB4IG1pbm1heCgwLDFmcik7Z2FwOjhweDthbGlnbi1pdGVtczpjZW50',
'ZXI7bWFyZ2luLWJvdHRvbTo4cHh9Ci5icm93PnNwYW57b3ZlcmZsb3c6aGlkZGVuO3RleHQtb3ZlcmZsb3c6ZWxsaXBzaXM7d2hpdGUtc3BhY2U6bm93cmFw',
'fQouYmFycyBkaXZ7aGVpZ2h0OjlweDtkaXNwbGF5OmZsZXg7YWxpZ24taXRlbXM6Y2VudGVyO2dhcDo2cHg7bWFyZ2luOjJweCAwO2ZvbnQtc2l6ZToxMXB4',
'O2NvbG9yOnZhcigtLW11dCl9Ci5iYXJ7aGVpZ2h0OjEwMCU7Ym9yZGVyLXJhZGl1czo0cHg7ZGlzcGxheTppbmxpbmUtYmxvY2s7bWluLXdpZHRoOjJweH0K',
'LmxlZ2VuZHtkaXNwbGF5OmZsZXg7Z2FwOjE0cHg7ZmxleC13cmFwOndyYXA7Y29sb3I6dmFyKC0tbXV0KTtmb250LXNpemU6MTJweDttYXJnaW4tdG9wOjhw',
'eH0KLmxlZ2VuZCBpe2Rpc3BsYXk6aW5saW5lLWJsb2NrO3dpZHRoOjEwcHg7aGVpZ2h0OjEwcHg7Ym9yZGVyLXJhZGl1czozcHg7bWFyZ2luLWlubGluZS1l',
'bmQ6NXB4fQouc2Nyb2xse292ZXJmbG93LXg6YXV0b310YWJsZXtib3JkZXItY29sbGFwc2U6Y29sbGFwc2U7d2lkdGg6MTAwJTt3aGl0ZS1zcGFjZTpub3dy',
'YXB9CnRoLHRke3RleHQtYWxpZ246c3RhcnQ7cGFkZGluZzo5cHggMTBweDtib3JkZXItYm90dG9tOjFweCBzb2xpZCB2YXIoLS1saW5lKX10aHtjb2xvcjp2',
'YXIoLS1tdXQpO2ZvbnQtc2l6ZToxMnB4fQp0Ym9keSB0cjpob3ZlcntiYWNrZ3JvdW5kOnZhcigtLXNvZnQpfXRke2ZvbnQtdmFyaWFudC1udW1lcmljOnRh',
'YnVsYXItbnVtc30KLnBpbGx7Zm9udC1zaXplOjEycHg7Zm9udC13ZWlnaHQ6NzAwO2JvcmRlci1yYWRpdXM6OTlweDtwYWRkaW5nOjFweCAxMHB4O2JhY2tn',
'cm91bmQ6dmFyKC0tc29mdCl9Ci5waWxsLmxvd3tjb2xvcjp2YXIoLS1iYWQpfS5waWxsLm9re2NvbG9yOnZhcigtLW9rKX0KLmxpc3R7bGlzdC1zdHlsZTpu',
'b25lO21hcmdpbjowO3BhZGRpbmc6MH0ubGlzdCBsaXtkaXNwbGF5OmZsZXg7anVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW47Z2FwOjEwcHg7cGFkZGlu',
'Zzo3cHggMDtib3JkZXItYm90dG9tOjFweCBzb2xpZCB2YXIoLS1saW5lKX0KLm11dHtjb2xvcjp2YXIoLS1tdXQpfQouc2NhbmJveHtwb3NpdGlvbjpyZWxh',
'dGl2ZTtib3JkZXItcmFkaXVzOjE0cHg7b3ZlcmZsb3c6aGlkZGVuO2JhY2tncm91bmQ6IzBhMGUxOTttaW4taGVpZ2h0OjIyMHB4O2Rpc3BsYXk6Z3JpZDtw',
'bGFjZS1pdGVtczpjZW50ZXI7Y29sb3I6I2FlYjhkMDt0ZXh0LWFsaWduOmNlbnRlcjtwYWRkaW5nOjE2cHh9Ci5zY2FuYm94IHZpZGVve21heC13aWR0aDox',
'MDAlO21heC1oZWlnaHQ6MzIwcHh9Ci5zY2FuYm94OjphZnRlcntjb250ZW50OiIiO3Bvc2l0aW9uOmFic29sdXRlO2luc2V0LWlubGluZToxMiU7aGVpZ2h0',
'OjJweDtiYWNrZ3JvdW5kOnZhcigtLWFjYyk7Ym94LXNoYWRvdzowIDAgMTRweCB2YXIoLS1hY2MpO2FuaW1hdGlvbjpzY2FuIDIuMnMgZWFzZS1pbi1vdXQg',
'aW5maW5pdGUgYWx0ZXJuYXRlfQpAa2V5ZnJhbWVzIHNjYW57ZnJvbXt0b3A6MTIlfXRve3RvcDo4OCV9fQoubGFiZWxze2Rpc3BsYXk6Z3JpZDtncmlkLXRl',
'bXBsYXRlLWNvbHVtbnM6cmVwZWF0KGF1dG8tZmlsbCxtaW5tYXgoMTUwcHgsMWZyKSk7Z2FwOjEycHh9Ci5xcntiYWNrZ3JvdW5kOiNmZmY7Y29sb3I6IzEx',
'MTtib3JkZXI6MXB4IHNvbGlkIHZhcigtLWxpbmUpO2JvcmRlci1yYWRpdXM6MTJweDtwYWRkaW5nOjEwcHg7dGV4dC1hbGlnbjpjZW50ZXJ9Ci5xciBjYW52',
'YXN7d2lkdGg6MTEwcHg7aGVpZ2h0OjExMHB4O2ltYWdlLXJlbmRlcmluZzpwaXhlbGF0ZWR9CmRpYWxvZ3tib3JkZXI6MXB4IHNvbGlkIHZhcigtLWxpbmUp',
'O2JvcmRlci1yYWRpdXM6MTZweDtiYWNrZ3JvdW5kOnZhcigtLWNhcmQpO2NvbG9yOnZhcigtLWZnKTt3aWR0aDptaW4oNDQwcHgsOTR2dyk7cGFkZGluZzox',
'OHB4O2RpcmVjdGlvbjpydGx9CmRpYWxvZzo6YmFja2Ryb3B7YmFja2dyb3VuZDojMDAwOH0KI3RvYXN0e3Bvc2l0aW9uOmZpeGVkO2JvdHRvbTpjYWxjKDE2',
'cHggKyBlbnYoc2FmZS1hcmVhLWluc2V0LWJvdHRvbSwwcHgpKTtsZWZ0OjE2cHg7YmFja2dyb3VuZDp2YXIoLS1mZyk7Y29sb3I6dmFyKC0tY2FyZCk7cGFk',
'ZGluZzoxMHB4IDE2cHg7Ym9yZGVyLXJhZGl1czoxMHB4O2ZvbnQtd2VpZ2h0OjcwMDt6LWluZGV4OjIwO21heC13aWR0aDo4MHZ3fQpAbWVkaWEobWF4LXdp',
'ZHRoOjkwMHB4KXsuZzR7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVhdCgyLG1pbm1heCgwLDFmcikpfS5nMntncmlkLXRlbXBsYXRlLWNvbHVtbnM6bWlu',
'bWF4KDAsMWZyKX19CkBtZWRpYShtYXgtd2lkdGg6NzAwcHgpey5hcHB7ZGlzcGxheTpibG9ja31uYXZ7ZmxleC1kaXJlY3Rpb246cm93O2hlaWdodDphdXRv',
'O292ZXJmbG93LXg6YXV0bztwYWRkaW5nOjhweDt6LWluZGV4OjV9LmxvZ28sLnN0YXR1c3tkaXNwbGF5Om5vbmV9bmF2IGJ1dHRvbntmbGV4LWRpcmVjdGlv',
'bjpjb2x1bW47Z2FwOjA7Zm9udC1zaXplOjExcHg7cGFkZGluZzo2cHggMTBweH1tYWlue3BhZGRpbmctbGVmdDptYXgoMTZweCxlbnYoc2FmZS1hcmVhLWlu',
'c2V0LWxlZnQsMHB4KSk7cGFkZGluZy1yaWdodDptYXgoMTZweCxlbnYoc2FmZS1hcmVhLWluc2V0LXJpZ2h0LDBweCkpfX0KQG1lZGlhKHByZWZlcnMtcmVk',
'dWNlZC1tb3Rpb246cmVkdWNlKXsqLCo6OmFmdGVye2FuaW1hdGlvbjpub25lIWltcG9ydGFudH19Ci50YW5rIHN2Z3toZWlnaHQ6MTUwcHh9Lmc1e2dyaWQt',
'dGVtcGxhdGUtY29sdW1uczpyZXBlYXQoNSxtaW5tYXgoMCwxZnIpKX0KLm1vbnRoc3tkaXNwbGF5OmdyaWQ7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVh',
'dCgxMixtaW5tYXgoMCwxZnIpKTtnYXA6NHB4O2FsaWduLWl0ZW1zOmVuZDtoZWlnaHQ6MTkwcHg7ZGlyZWN0aW9uOmx0cn0KLm1vbnRocz5kaXZ7ZGlzcGxh',
'eTpmbGV4O2ZsZXgtZGlyZWN0aW9uOmNvbHVtbjtqdXN0aWZ5LWNvbnRlbnQ6ZW5kO2FsaWduLWl0ZW1zOmNlbnRlcjtoZWlnaHQ6MTAwJTtmb250LXNpemU6',
'MTBweDtjb2xvcjp2YXIoLS1tdXQpfQoubW9udGhzLmRlbnNlIGl7d2lkdGg6M3B4fS5tb250aHMuZGVuc2UgcHtnYXA6MXB4fS5wZmJhciBsYWJlbHtmb250',
'LXNpemU6MTNweH0KLm1vbnRocyBwe2Rpc3BsYXk6ZmxleDtnYXA6MnB4O2FsaWduLWl0ZW1zOmVuZDttYXJnaW46MDtoZWlnaHQ6MTY1cHh9Lm1vbnRocyBp',
'e3dpZHRoOjhweDtib3JkZXItcmFkaXVzOjNweCAzcHggMCAwO2Rpc3BsYXk6YmxvY2t9Ci5hbmltIC5tb250aHMgaXthbmltYXRpb246dXAgMXMgY3ViaWMt',
'YmV6aWVyKC4yLC44LC4yLDEpIGJvdGg7dHJhbnNmb3JtLW9yaWdpbjpib3R0b219QGtleWZyYW1lcyB1cHtmcm9te3RyYW5zZm9ybTpzY2FsZVkoMCl9fQou',
'cGlsbC53YXJue2NvbG9yOiNiNzc5MWZ9dGQud3JhcHt3aGl0ZS1zcGFjZTpub3JtYWw7bWluLXdpZHRoOjE5MHB4fXRkIGJ1dHRvbi5idG57cGFkZGluZzoy',
'cHggMTBweH0KLmZvcm17ZGlzcGxheTpncmlkO2dyaWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoYXV0by1maXQsbWlubWF4KDE5MHB4LDFmcikpO2dhcDox',
'MHB4fQpAbWVkaWEobWF4LXdpZHRoOjkwMHB4KXsuZzV7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVhdCgyLG1pbm1heCgwLDFmcikpfX0KaHRtbFtkaXI9',
'Imx0ciJdIGJvZHksaHRtbFtkaXI9Imx0ciJdIC5hcHAsaHRtbFtkaXI9Imx0ciJdIGRpYWxvZ3tkaXJlY3Rpb246bHRyfQp0aCx0ZHt0ZXh0LWFsaWduOnN0',
'YXJ0fWh0bWxbZGlyPSJsdHIiXSAuYW5pbSAuYmFye3RyYW5zZm9ybS1vcmlnaW46bGVmdH0KLmxvZ28gaW1ne3dpZHRoOjQwcHg7aGVpZ2h0OjQwcHg7b2Jq',
'ZWN0LWZpdDpjb250YWluO2JhY2tncm91bmQ6I2ZmZjtib3JkZXItcmFkaXVzOjlweDtwYWRkaW5nOjNweDtmbGV4Om5vbmV9LmxvZ28gc3Bhbntmb250LXNp',
'emU6MTZweDtsaW5lLWhlaWdodDoxLjN9Ci5wYXBlcntiYWNrZ3JvdW5kOiNmZmY7Y29sb3I6IzExMTtib3JkZXItcmFkaXVzOjEycHg7cGFkZGluZzoxNnB4',
'O2JvcmRlcjoxcHggc29saWQgdmFyKC0tbGluZSk7b3ZlcmZsb3cteDphdXRvfQoucGFwZXIgLnBoe2Rpc3BsYXk6ZmxleDtqdXN0aWZ5LWNvbnRlbnQ6c3Bh',
'Y2UtYmV0d2VlbjthbGlnbi1pdGVtczpjZW50ZXI7Z2FwOjEycHg7Ym9yZGVyLWJvdHRvbToycHggc29saWQgIzExMTtwYWRkaW5nLWJvdHRvbTo4cHh9LnBh',
'cGVyIC5waCBpbWd7bWF4LWhlaWdodDo2MHB4O21heC13aWR0aDoxNjBweH0KLnBhcGVyIGgze21hcmdpbjoxNHB4IDAgNnB4O2ZvbnQtc2l6ZToxNHB4fS5w',
'YXBlciB0YWJsZXt3aGl0ZS1zcGFjZTpub3JtYWw7Zm9udC1zaXplOjEycHh9LnBhcGVyIHRoLC5wYXBlciB0ZHtib3JkZXI6MXB4IHNvbGlkICM5OTk7cGFk',
'ZGluZzo0cHggNnB4O2NvbG9yOiMxMTF9LnBhcGVyIHRoe2JhY2tncm91bmQ6I2VlZX0KLnBhcGVyIHRib2R5IHRyOmhvdmVye2JhY2tncm91bmQ6bm9uZX0u',
'cGFwZXIgLnNpZ257ZGlzcGxheTpmbGV4O2p1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuO2dhcDoxNnB4O21hcmdpbi10b3A6MzBweDtmbGV4LXdyYXA6',
'd3JhcH0ucGFwZXIgLnNpZ24gZGl2e2ZsZXg6MTttaW4td2lkdGg6MTUwcHg7Ym9yZGVyLXRvcDoxcHggc29saWQgIzExMTtwYWRkaW5nLXRvcDo0cHh9CiNw',
'cmludHtkaXNwbGF5Om5vbmV9CkBtZWRpYSBwcmludHtAcGFnZXtzaXplOkE0IGxhbmRzY2FwZTttYXJnaW46MTBtbX1odG1sLGJvZHl7YmFja2dyb3VuZDoj',
'ZmZmIWltcG9ydGFudH0uYXBwLGRpYWxvZywjdG9hc3R7ZGlzcGxheTpub25lIWltcG9ydGFudH0jcHJpbnR7ZGlzcGxheTpibG9ja30jcHJpbnQgLnBhcGVy',
'e2JvcmRlcjowO3BhZGRpbmc6MDtvdmVyZmxvdzp2aXNpYmxlfSNwcmludCB0cnticmVhay1pbnNpZGU6YXZvaWR9I3ByaW50IHRoZWFke2Rpc3BsYXk6dGFi',
'bGUtaGVhZGVyLWdyb3VwfX0KZGlhbG9nLndpZGV7d2lkdGg6bWluKDk2MHB4LDk2dncpO21heC1oZWlnaHQ6OTJ2aDtvdmVyZmxvdzphdXRvfS5wYXBlciAu',
'Y2l7bWF4LXdpZHRoOjExMHB4O21heC1oZWlnaHQ6ODRweDtib3JkZXItcmFkaXVzOjRweH0ucGFwZXIgLnNpZ257bWFyZ2luLXRvcDo1NnB4fQoKLyogc29s',
'YXItZmFybSBiYWNrZ3JvdW5kOiBzdW4gcmlzZXMgYW5kIHNldHMgb24gYSBsb29wICovCiNza3l7cG9zaXRpb246Zml4ZWQ7aW5zZXQ6MDt6LWluZGV4Oi0x',
'O3BvaW50ZXItZXZlbnRzOm5vbmU7b3ZlcmZsb3c6aGlkZGVuO2JhY2tncm91bmQ6IzBhMTMzMH0KI3NreSBzdmd7d2lkdGg6MTAwJTtoZWlnaHQ6MTAwJTtk',
'aXNwbGF5OmJsb2NrfQojc2t5OjphZnRlcntjb250ZW50OiIiO3Bvc2l0aW9uOmFic29sdXRlO2luc2V0OjA7YmFja2dyb3VuZDpsaW5lYXItZ3JhZGllbnQo',
'MTgwZGVnLGNvbG9yLW1peChpbiBzcmdiLHZhcigtLWJnKSB2YXIoLS12MSw4JSksdHJhbnNwYXJlbnQpLGNvbG9yLW1peChpbiBzcmdiLHZhcigtLWJnKSB2',
'YXIoLS12MiwzMCUpLHRyYW5zcGFyZW50KSl9CmJvZHk6bm90KC5za3kpICNza3l7ZGlzcGxheTpub25lfQpib2R5LnNreSAuY2FyZHtiYWNrZ3JvdW5kOmNv',
'bG9yLW1peChpbiBzcmdiLHZhcigtLWNhcmQpIHZhcigtLWNvLDg0JSksdHJhbnNwYXJlbnQpOy13ZWJraXQtYmFja2Ryb3AtZmlsdGVyOmJsdXIoNnB4KTti',
'YWNrZHJvcC1maWx0ZXI6Ymx1cig2cHgpfQpib2R5LnNreSBtYWluPiN2aWV3PmhlYWRlcntiYWNrZ3JvdW5kOmNvbG9yLW1peChpbiBzcmdiLHZhcigtLWNh',
'cmQpIDc4JSx0cmFuc3BhcmVudCk7LXdlYmtpdC1iYWNrZHJvcC1maWx0ZXI6Ymx1cig4cHgpO2JhY2tkcm9wLWZpbHRlcjpibHVyKDhweCk7cGFkZGluZzo4',
'cHggMTRweDtib3JkZXItcmFkaXVzOjE0cHg7Ym9yZGVyOjFweCBzb2xpZCB2YXIoLS1saW5lKX0KI3NreSAubC1kYXl7b3BhY2l0eToxO2FuaW1hdGlvbjpz',
'a3lEYXkgOTBzIGxpbmVhciBpbmZpbml0ZX0jc2t5IC5sLXdhcm17b3BhY2l0eTowO2FuaW1hdGlvbjpza3lXYXJtIDkwcyBsaW5lYXIgaW5maW5pdGV9I3Nr',
'eSAuc3RhcnN7b3BhY2l0eTowO2FuaW1hdGlvbjpza3lTdGFycyA5MHMgbGluZWFyIGluZmluaXRlfQojc2t5IC5zdW57dHJhbnNmb3JtOnRyYW5zbGF0ZSg1',
'MDBweCwxMTBweCk7YW5pbWF0aW9uOnN1bk1vdmUgOTBzIGxpbmVhciBpbmZpbml0ZX0jc2t5IC5zdW53e29wYWNpdHk6MDthbmltYXRpb246c3VuV2FybSA5',
'MHMgbGluZWFyIGluZmluaXRlfSNza3kgLm1vb257dHJhbnNmb3JtOnRyYW5zbGF0ZSg1MDBweCw4NjBweCk7YW5pbWF0aW9uOm1vb25Nb3ZlIDkwcyBsaW5l',
'YXIgaW5maW5pdGV9CiNza3kgLnBhbmVsc3tmaWx0ZXI6YnJpZ2h0bmVzcygxLjE1KTthbmltYXRpb246cGFuZWxUb25lIDkwcyBsaW5lYXIgaW5maW5pdGV9',
'I3NreSAuaGdsb3d7b3BhY2l0eTowO2FuaW1hdGlvbjpza3lXYXJtIDkwcyBsaW5lYXIgaW5maW5pdGV9I3NreSAuY2xvdWRze29wYWNpdHk6LjU1O2FuaW1h',
'dGlvbjpjbG91ZFRvbmUgOTBzIGxpbmVhciBpbmZpbml0ZX0KI3NreSAuY2x7YW5pbWF0aW9uOmRyaWZ0IDE0MHMgbGluZWFyIGluZmluaXRlfSNza3kgLmNs',
'MnthbmltYXRpb24tZHVyYXRpb246MjAwczthbmltYXRpb24tZGVsYXk6LTkwc30jc2t5IC5jbDN7YW5pbWF0aW9uLWR1cmF0aW9uOjE3MHM7YW5pbWF0aW9u',
'LWRlbGF5Oi00MHN9QGtleWZyYW1lcyBkcmlmdHtmcm9te3RyYW5zZm9ybTp0cmFuc2xhdGVYKC0zMDBweCl9dG97dHJhbnNmb3JtOnRyYW5zbGF0ZVgoMTMw',
'MHB4KX19CiNza3kgLnR3e2FuaW1hdGlvbjp0dyAzcyBlYXNlLWluLW91dCBpbmZpbml0ZSBhbHRlcm5hdGV9QGtleWZyYW1lcyB0d3tmcm9te29wYWNpdHk6',
'LjM1fXRve29wYWNpdHk6MX19CkBrZXlmcmFtZXMgc3VuTW92ZXswLjAwJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDExMHB4LDI4MXB4KX0yLjA4JXt0cmFuc2Zv',
'cm06dHJhbnNsYXRlKDEzN3B4LDI0M3B4KX00LjE3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDE3MXB4LDIwOHB4KX02LjI1JXt0cmFuc2Zvcm06dHJhbnNsYXRl',
'KDIwOXB4LDE3N3B4KX04LjMzJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDI1M3B4LDE1MHB4KX0xMC40MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgzMDFweCwxMjdw',
'eCl9MTIuNTAle3RyYW5zZm9ybTp0cmFuc2xhdGUoMzUzcHgsMTEwcHgpfTE0LjU4JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDQwN3B4LDk4cHgpfTE2LjY3JXt0',
'cmFuc2Zvcm06dHJhbnNsYXRlKDQ2M3B4LDkxcHgpfTE4Ljc1JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDUxOXB4LDkwcHgpfTIwLjgzJXt0cmFuc2Zvcm06dHJh',
'bnNsYXRlKDU3NXB4LDk1cHgpfTIyLjkyJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDYyOXB4LDEwNXB4KX0yNS4wMCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg2ODJw',
'eCwxMjFweCl9MjcuMDgle3RyYW5zZm9ybTp0cmFuc2xhdGUoNzMxcHgsMTQycHgpfTI5LjE3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDc3NnB4LDE2N3B4KX0z',
'MS4yNSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4MTdweCwxOTdweCl9MzMuMzMle3RyYW5zZm9ybTp0cmFuc2xhdGUoODUycHgsMjMxcHgpfTM1LjQyJXt0cmFu',
'c2Zvcm06dHJhbnNsYXRlKDg4MXB4LDI2OHB4KX0zNy41MCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MDRweCwzMDdweCl9MzkuNTgle3RyYW5zZm9ybTp0cmFu',
'c2xhdGUoOTIwcHgsMzQ5cHgpfTQxLjY3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDkyOHB4LDM5MXB4KX00My43NSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MzBw',
'eCw0MzRweCl9NDUuODMle3RyYW5zZm9ybTp0cmFuc2xhdGUoOTIzcHgsNDc3cHgpfTQ3LjkyJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDkxMHB4LDUxOXB4KX01',
'MC4wMCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4OTBweCw1NTlweCl9NTIuMDgle3RyYW5zZm9ybTp0cmFuc2xhdGUoODYzcHgsNTk3cHgpfTU0LjE3JXt0cmFu',
'c2Zvcm06dHJhbnNsYXRlKDgyOXB4LDYzMnB4KX01Ni4yNSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg3OTFweCw2NjNweCl9NTguMzMle3RyYW5zZm9ybTp0cmFu',
'c2xhdGUoNzQ3cHgsNjkwcHgpfTYwLjQyJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDY5OXB4LDcxM3B4KX02Mi41MCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg2NDdw',
'eCw3MzBweCl9NjQuNTgle3RyYW5zZm9ybTp0cmFuc2xhdGUoNTkzcHgsNzQycHgpfTY2LjY3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDUzN3B4LDc0OXB4KX02',
'OC43NSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg0ODFweCw3NTBweCl9NzAuODMle3RyYW5zZm9ybTp0cmFuc2xhdGUoNDI1cHgsNzQ1cHgpfTcyLjkyJXt0cmFu',
'c2Zvcm06dHJhbnNsYXRlKDM3MXB4LDczNXB4KX03NS4wMCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgzMThweCw3MTlweCl9NzcuMDgle3RyYW5zZm9ybTp0cmFu',
'c2xhdGUoMjY5cHgsNjk4cHgpfTc5LjE3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDIyNHB4LDY3M3B4KX04MS4yNSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgxODNw',
'eCw2NDNweCl9ODMuMzMle3RyYW5zZm9ybTp0cmFuc2xhdGUoMTQ4cHgsNjA5cHgpfTg1LjQyJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDExOXB4LDU3MnB4KX04',
'Ny41MCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5NnB4LDUzM3B4KX04OS41OCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4MHB4LDQ5MXB4KX05MS42NyV7dHJhbnNm',
'b3JtOnRyYW5zbGF0ZSg3MnB4LDQ0OXB4KX05My43NSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg3MHB4LDQwNnB4KX05NS44MyV7dHJhbnNmb3JtOnRyYW5zbGF0',
'ZSg3N3B4LDM2M3B4KX05Ny45MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MHB4LDMyMXB4KX0xMDAuMDAle3RyYW5zZm9ybTp0cmFuc2xhdGUoMTEwcHgsMjgx',
'cHgpfX1Aa2V5ZnJhbWVzIG1vb25Nb3ZlezAuMDAle3RyYW5zZm9ybTp0cmFuc2xhdGUoODkwcHgsNTU5cHgpfTIuMDgle3RyYW5zZm9ybTp0cmFuc2xhdGUo',
'ODYzcHgsNTk3cHgpfTQuMTcle3RyYW5zZm9ybTp0cmFuc2xhdGUoODI5cHgsNjMycHgpfTYuMjUle3RyYW5zZm9ybTp0cmFuc2xhdGUoNzkxcHgsNjYzcHgp',
'fTguMzMle3RyYW5zZm9ybTp0cmFuc2xhdGUoNzQ3cHgsNjkwcHgpfTEwLjQyJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDY5OXB4LDcxM3B4KX0xMi41MCV7dHJh',
'bnNmb3JtOnRyYW5zbGF0ZSg2NDdweCw3MzBweCl9MTQuNTgle3RyYW5zZm9ybTp0cmFuc2xhdGUoNTkzcHgsNzQycHgpfTE2LjY3JXt0cmFuc2Zvcm06dHJh',
'bnNsYXRlKDUzN3B4LDc0OXB4KX0xOC43NSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg0ODFweCw3NTBweCl9MjAuODMle3RyYW5zZm9ybTp0cmFuc2xhdGUoNDI1',
'cHgsNzQ1cHgpfTIyLjkyJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDM3MXB4LDczNXB4KX0yNS4wMCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgzMThweCw3MTlweCl9',
'MjcuMDgle3RyYW5zZm9ybTp0cmFuc2xhdGUoMjY5cHgsNjk4cHgpfTI5LjE3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDIyNHB4LDY3M3B4KX0zMS4yNSV7dHJh',
'bnNmb3JtOnRyYW5zbGF0ZSgxODNweCw2NDNweCl9MzMuMzMle3RyYW5zZm9ybTp0cmFuc2xhdGUoMTQ4cHgsNjA5cHgpfTM1LjQyJXt0cmFuc2Zvcm06dHJh',
'bnNsYXRlKDExOXB4LDU3MnB4KX0zNy41MCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5NnB4LDUzM3B4KX0zOS41OCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4MHB4',
'LDQ5MXB4KX00MS42NyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg3MnB4LDQ0OXB4KX00My43NSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg3MHB4LDQwNnB4KX00NS44',
'MyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg3N3B4LDM2M3B4KX00Ny45MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MHB4LDMyMXB4KX01MC4wMCV7dHJhbnNmb3Jt',
'OnRyYW5zbGF0ZSgxMTBweCwyODFweCl9NTIuMDgle3RyYW5zZm9ybTp0cmFuc2xhdGUoMTM3cHgsMjQzcHgpfTU0LjE3JXt0cmFuc2Zvcm06dHJhbnNsYXRl',
'KDE3MXB4LDIwOHB4KX01Ni4yNSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgyMDlweCwxNzdweCl9NTguMzMle3RyYW5zZm9ybTp0cmFuc2xhdGUoMjUzcHgsMTUw',
'cHgpfTYwLjQyJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDMwMXB4LDEyN3B4KX02Mi41MCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgzNTNweCwxMTBweCl9NjQuNTgl',
'e3RyYW5zZm9ybTp0cmFuc2xhdGUoNDA3cHgsOThweCl9NjYuNjcle3RyYW5zZm9ybTp0cmFuc2xhdGUoNDYzcHgsOTFweCl9NjguNzUle3RyYW5zZm9ybTp0',
'cmFuc2xhdGUoNTE5cHgsOTBweCl9NzAuODMle3RyYW5zZm9ybTp0cmFuc2xhdGUoNTc1cHgsOTVweCl9NzIuOTIle3RyYW5zZm9ybTp0cmFuc2xhdGUoNjI5',
'cHgsMTA1cHgpfTc1LjAwJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDY4MnB4LDEyMXB4KX03Ny4wOCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg3MzFweCwxNDJweCl9',
'NzkuMTcle3RyYW5zZm9ybTp0cmFuc2xhdGUoNzc2cHgsMTY3cHgpfTgxLjI1JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDgxN3B4LDE5N3B4KX04My4zMyV7dHJh',
'bnNmb3JtOnRyYW5zbGF0ZSg4NTJweCwyMzFweCl9ODUuNDIle3RyYW5zZm9ybTp0cmFuc2xhdGUoODgxcHgsMjY4cHgpfTg3LjUwJXt0cmFuc2Zvcm06dHJh',
'bnNsYXRlKDkwNHB4LDMwN3B4KX04OS41OCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MjBweCwzNDlweCl9OTEuNjcle3RyYW5zZm9ybTp0cmFuc2xhdGUoOTI4',
'cHgsMzkxcHgpfTkzLjc1JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDkzMHB4LDQzNHB4KX05NS44MyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MjNweCw0NzdweCl9',
'OTcuOTIle3RyYW5zZm9ybTp0cmFuc2xhdGUoOTEwcHgsNTE5cHgpfTEwMC4wMCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4OTBweCw1NTlweCl9fUBrZXlmcmFt',
'ZXMgc2t5RGF5ezAuMDAle29wYWNpdHk6MS4wMH0yLjA4JXtvcGFjaXR5OjEuMDB9NC4xNyV7b3BhY2l0eToxLjAwfTYuMjUle29wYWNpdHk6MS4wMH04LjMz',
'JXtvcGFjaXR5OjEuMDB9MTAuNDIle29wYWNpdHk6MS4wMH0xMi41MCV7b3BhY2l0eToxLjAwfTE0LjU4JXtvcGFjaXR5OjEuMDB9MTYuNjcle29wYWNpdHk6',
'MS4wMH0xOC43NSV7b3BhY2l0eToxLjAwfTIwLjgzJXtvcGFjaXR5OjEuMDB9MjIuOTIle29wYWNpdHk6MS4wMH0yNS4wMCV7b3BhY2l0eToxLjAwfTI3LjA4',
'JXtvcGFjaXR5OjEuMDB9MjkuMTcle29wYWNpdHk6MS4wMH0zMS4yNSV7b3BhY2l0eToxLjAwfTMzLjMzJXtvcGFjaXR5OjEuMDB9MzUuNDIle29wYWNpdHk6',
'MS4wMH0zNy41MCV7b3BhY2l0eToxLjAwfTM5LjU4JXtvcGFjaXR5OjAuODF9NDEuNjcle29wYWNpdHk6MC40M300My43NSV7b3BhY2l0eTowLjA1fTQ1Ljgz',
'JXtvcGFjaXR5OjAuMDB9NDcuOTIle29wYWNpdHk6MC4wMH01MC4wMCV7b3BhY2l0eTowLjAwfTUyLjA4JXtvcGFjaXR5OjAuMDB9NTQuMTcle29wYWNpdHk6',
'MC4wMH01Ni4yNSV7b3BhY2l0eTowLjAwfTU4LjMzJXtvcGFjaXR5OjAuMDB9NjAuNDIle29wYWNpdHk6MC4wMH02Mi41MCV7b3BhY2l0eTowLjAwfTY0LjU4',
'JXtvcGFjaXR5OjAuMDB9NjYuNjcle29wYWNpdHk6MC4wMH02OC43NSV7b3BhY2l0eTowLjAwfTcwLjgzJXtvcGFjaXR5OjAuMDB9NzIuOTIle29wYWNpdHk6',
'MC4wMH03NS4wMCV7b3BhY2l0eTowLjAwfTc3LjA4JXtvcGFjaXR5OjAuMDB9NzkuMTcle29wYWNpdHk6MC4wMH04MS4yNSV7b3BhY2l0eTowLjAwfTgzLjMz',
'JXtvcGFjaXR5OjAuMDB9ODUuNDIle29wYWNpdHk6MC4wMH04Ny41MCV7b3BhY2l0eTowLjAwfTg5LjU4JXtvcGFjaXR5OjAuMDB9OTEuNjcle29wYWNpdHk6',
'MC4wMH05My43NSV7b3BhY2l0eTowLjMwfTk1LjgzJXtvcGFjaXR5OjAuNjl9OTcuOTIle29wYWNpdHk6MS4wMH0xMDAuMDAle29wYWNpdHk6MS4wMH19QGtl',
'eWZyYW1lcyBza3lXYXJtezAuMDAle29wYWNpdHk6MC4wMH0yLjA4JXtvcGFjaXR5OjAuMDB9NC4xNyV7b3BhY2l0eTowLjAwfTYuMjUle29wYWNpdHk6MC4w',
'MH04LjMzJXtvcGFjaXR5OjAuMDB9MTAuNDIle29wYWNpdHk6MC4wMH0xMi41MCV7b3BhY2l0eTowLjAwfTE0LjU4JXtvcGFjaXR5OjAuMDB9MTYuNjcle29w',
'YWNpdHk6MC4wMH0xOC43NSV7b3BhY2l0eTowLjAwfTIwLjgzJXtvcGFjaXR5OjAuMDB9MjIuOTIle29wYWNpdHk6MC4wMH0yNS4wMCV7b3BhY2l0eTowLjAw',
'fTI3LjA4JXtvcGFjaXR5OjAuMDB9MjkuMTcle29wYWNpdHk6MC4wMH0zMS4yNSV7b3BhY2l0eTowLjAwfTMzLjMzJXtvcGFjaXR5OjAuMDB9MzUuNDIle29w',
'YWNpdHk6MC4wMH0zNy41MCV7b3BhY2l0eTowLjAwfTM5LjU4JXtvcGFjaXR5OjAuMjB9NDEuNjcle29wYWNpdHk6MC42MX00My43NSV7b3BhY2l0eTowLjg4',
'fTQ1LjgzJXtvcGFjaXR5OjAuNDZ9NDcuOTIle29wYWNpdHk6MC4wNn01MC4wMCV7b3BhY2l0eTowLjAwfTUyLjA4JXtvcGFjaXR5OjAuMDB9NTQuMTcle29w',
'YWNpdHk6MC4wMH01Ni4yNSV7b3BhY2l0eTowLjAwfTU4LjMzJXtvcGFjaXR5OjAuMDB9NjAuNDIle29wYWNpdHk6MC4wMH02Mi41MCV7b3BhY2l0eTowLjAw',
'fTY0LjU4JXtvcGFjaXR5OjAuMDB9NjYuNjcle29wYWNpdHk6MC4wMH02OC43NSV7b3BhY2l0eTowLjAwfTcwLjgzJXtvcGFjaXR5OjAuMDB9NzIuOTIle29w',
'YWNpdHk6MC4wMH03NS4wMCV7b3BhY2l0eTowLjAwfTc3LjA4JXtvcGFjaXR5OjAuMDB9NzkuMTcle29wYWNpdHk6MC4wMH04MS4yNSV7b3BhY2l0eTowLjAw',
'fTgzLjMzJXtvcGFjaXR5OjAuMDB9ODUuNDIle29wYWNpdHk6MC4wMH04Ny41MCV7b3BhY2l0eTowLjAwfTg5LjU4JXtvcGFjaXR5OjAuMzN9OTEuNjcle29w',
'YWNpdHk6MC43NH05My43NSV7b3BhY2l0eTowLjc1fTk1LjgzJXtvcGFjaXR5OjAuMzR9OTcuOTIle29wYWNpdHk6MC4wMH0xMDAuMDAle29wYWNpdHk6MC4w',
'MH19QGtleWZyYW1lcyBzdW5XYXJtezAuMDAle29wYWNpdHk6MC4yM30yLjA4JXtvcGFjaXR5OjAuMDJ9NC4xNyV7b3BhY2l0eTowLjAwfTYuMjUle29wYWNp',
'dHk6MC4wMH04LjMzJXtvcGFjaXR5OjAuMDB9MTAuNDIle29wYWNpdHk6MC4wMH0xMi41MCV7b3BhY2l0eTowLjAwfTE0LjU4JXtvcGFjaXR5OjAuMDB9MTYu',
'Njcle29wYWNpdHk6MC4wMH0xOC43NSV7b3BhY2l0eTowLjAwfTIwLjgzJXtvcGFjaXR5OjAuMDB9MjIuOTIle29wYWNpdHk6MC4wMH0yNS4wMCV7b3BhY2l0',
'eTowLjAwfTI3LjA4JXtvcGFjaXR5OjAuMDB9MjkuMTcle29wYWNpdHk6MC4wMH0zMS4yNSV7b3BhY2l0eTowLjAwfTMzLjMzJXtvcGFjaXR5OjAuMDB9MzUu',
'NDIle29wYWNpdHk6MC4xNn0zNy41MCV7b3BhY2l0eTowLjM4fTM5LjU4JXtvcGFjaXR5OjAuNjF9NDEuNjcle29wYWNpdHk6MC44NH00My43NSV7b3BhY2l0',
'eToxLjAwfTQ1LjgzJXtvcGFjaXR5OjEuMDB9NDcuOTIle29wYWNpdHk6MS4wMH01MC4wMCV7b3BhY2l0eToxLjAwfTUyLjA4JXtvcGFjaXR5OjEuMDB9NTQu',
'MTcle29wYWNpdHk6MS4wMH01Ni4yNSV7b3BhY2l0eToxLjAwfTU4LjMzJXtvcGFjaXR5OjEuMDB9NjAuNDIle29wYWNpdHk6MS4wMH02Mi41MCV7b3BhY2l0',
'eToxLjAwfTY0LjU4JXtvcGFjaXR5OjEuMDB9NjYuNjcle29wYWNpdHk6MS4wMH02OC43NSV7b3BhY2l0eToxLjAwfTcwLjgzJXtvcGFjaXR5OjEuMDB9NzIu',
'OTIle29wYWNpdHk6MS4wMH03NS4wMCV7b3BhY2l0eToxLjAwfTc3LjA4JXtvcGFjaXR5OjEuMDB9NzkuMTcle29wYWNpdHk6MS4wMH04MS4yNSV7b3BhY2l0',
'eToxLjAwfTgzLjMzJXtvcGFjaXR5OjEuMDB9ODUuNDIle29wYWNpdHk6MS4wMH04Ny41MCV7b3BhY2l0eToxLjAwfTg5LjU4JXtvcGFjaXR5OjEuMDB9OTEu',
'Njcle29wYWNpdHk6MS4wMH05My43NSV7b3BhY2l0eTowLjkyfTk1LjgzJXtvcGFjaXR5OjAuNjh9OTcuOTIle29wYWNpdHk6MC40NX0xMDAuMDAle29wYWNp',
'dHk6MC4yM319QGtleWZyYW1lcyBza3lTdGFyc3swLjAwJXtvcGFjaXR5OjAuMDB9Mi4wOCV7b3BhY2l0eTowLjAwfTQuMTcle29wYWNpdHk6MC4wMH02LjI1',
'JXtvcGFjaXR5OjAuMDB9OC4zMyV7b3BhY2l0eTowLjAwfTEwLjQyJXtvcGFjaXR5OjAuMDB9MTIuNTAle29wYWNpdHk6MC4wMH0xNC41OCV7b3BhY2l0eTow',
'LjAwfTE2LjY3JXtvcGFjaXR5OjAuMDB9MTguNzUle29wYWNpdHk6MC4wMH0yMC44MyV7b3BhY2l0eTowLjAwfTIyLjkyJXtvcGFjaXR5OjAuMDB9MjUuMDAl',
'e29wYWNpdHk6MC4wMH0yNy4wOCV7b3BhY2l0eTowLjAwfTI5LjE3JXtvcGFjaXR5OjAuMDB9MzEuMjUle29wYWNpdHk6MC4wMH0zMy4zMyV7b3BhY2l0eTow',
'LjAwfTM1LjQyJXtvcGFjaXR5OjAuMDB9MzcuNTAle29wYWNpdHk6MC4wMH0zOS41OCV7b3BhY2l0eTowLjAwfTQxLjY3JXtvcGFjaXR5OjAuMDB9NDMuNzUl',
'e29wYWNpdHk6MC4wMH00NS44MyV7b3BhY2l0eTowLjQxfTQ3LjkyJXtvcGFjaXR5OjAuODR9NTAuMDAle29wYWNpdHk6MS4wMH01Mi4wOCV7b3BhY2l0eTox',
'LjAwfTU0LjE3JXtvcGFjaXR5OjEuMDB9NTYuMjUle29wYWNpdHk6MS4wMH01OC4zMyV7b3BhY2l0eToxLjAwfTYwLjQyJXtvcGFjaXR5OjEuMDB9NjIuNTAl',
'e29wYWNpdHk6MS4wMH02NC41OCV7b3BhY2l0eToxLjAwfTY2LjY3JXtvcGFjaXR5OjEuMDB9NjguNzUle29wYWNpdHk6MS4wMH03MC44MyV7b3BhY2l0eTox',
'LjAwfTcyLjkyJXtvcGFjaXR5OjEuMDB9NzUuMDAle29wYWNpdHk6MS4wMH03Ny4wOCV7b3BhY2l0eToxLjAwfTc5LjE3JXtvcGFjaXR5OjEuMDB9ODEuMjUl',
'e29wYWNpdHk6MS4wMH04My4zMyV7b3BhY2l0eToxLjAwfTg1LjQyJXtvcGFjaXR5OjEuMDB9ODcuNTAle29wYWNpdHk6MC45N304OS41OCV7b3BhY2l0eTow',
'LjU1fTkxLjY3JXtvcGFjaXR5OjAuMTJ9OTMuNzUle29wYWNpdHk6MC4wMH05NS44MyV7b3BhY2l0eTowLjAwfTk3LjkyJXtvcGFjaXR5OjAuMDB9MTAwLjAw',
'JXtvcGFjaXR5OjAuMDB9fUBrZXlmcmFtZXMgcGFuZWxUb25lezAuMDAle2ZpbHRlcjpicmlnaHRuZXNzKDEuMjApfTIuMDgle2ZpbHRlcjpicmlnaHRuZXNz',
'KDEuMjApfTQuMTcle2ZpbHRlcjpicmlnaHRuZXNzKDEuMjApfTYuMjUle2ZpbHRlcjpicmlnaHRuZXNzKDEuMjApfTguMzMle2ZpbHRlcjpicmlnaHRuZXNz',
'KDEuMjApfTEwLjQyJXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX0xMi41MCV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9MTQuNTgle2ZpbHRlcjpicmlnaHRu',
'ZXNzKDEuMjApfTE2LjY3JXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX0xOC43NSV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9MjAuODMle2ZpbHRlcjpicmln',
'aHRuZXNzKDEuMjApfTIyLjkyJXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX0yNS4wMCV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9MjcuMDgle2ZpbHRlcjpi',
'cmlnaHRuZXNzKDEuMjApfTI5LjE3JXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX0zMS4yNSV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9MzMuMzMle2ZpbHRl',
'cjpicmlnaHRuZXNzKDEuMjApfTM1LjQyJXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX0zNy41MCV7ZmlsdGVyOmJyaWdodG5lc3MoMS4xOSl9MzkuNTgle2Zp',
'bHRlcjpicmlnaHRuZXNzKDAuOTcpfTQxLjY3JXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjc0KX00My43NSV7ZmlsdGVyOmJyaWdodG5lc3MoMC41Mil9NDUuODMl',
'e2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTQ3LjkyJXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX01MC4wMCV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9NTIu',
'MDgle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTU0LjE3JXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX01Ni4yNSV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9',
'NTguMzMle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTYwLjQyJXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX02Mi41MCV7ZmlsdGVyOmJyaWdodG5lc3MoMC40',
'Mil9NjQuNTgle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTY2LjY3JXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX02OC43NSV7ZmlsdGVyOmJyaWdodG5lc3Mo',
'MC40Mil9NzAuODMle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTcyLjkyJXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX03NS4wMCV7ZmlsdGVyOmJyaWdodG5l',
'c3MoMC40Mil9NzcuMDgle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTc5LjE3JXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX04MS4yNSV7ZmlsdGVyOmJyaWdo',
'dG5lc3MoMC40Mil9ODMuMzMle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTg1LjQyJXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX04Ny41MCV7ZmlsdGVyOmJy',
'aWdodG5lc3MoMC40Mil9ODkuNTgle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTkxLjY3JXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQ0KX05My43NSV7ZmlsdGVy',
'OmJyaWdodG5lc3MoMC42Nyl9OTUuODMle2ZpbHRlcjpicmlnaHRuZXNzKDAuODkpfTk3LjkyJXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjExKX0xMDAuMDAle2Zp',
'bHRlcjpicmlnaHRuZXNzKDEuMjApfX1Aa2V5ZnJhbWVzIGNsb3VkVG9uZXswLjAwJXtvcGFjaXR5OjAuNjB9Mi4wOCV7b3BhY2l0eTowLjYwfTQuMTcle29w',
'YWNpdHk6MC42MH02LjI1JXtvcGFjaXR5OjAuNjB9OC4zMyV7b3BhY2l0eTowLjYwfTEwLjQyJXtvcGFjaXR5OjAuNjB9MTIuNTAle29wYWNpdHk6MC42MH0x',
'NC41OCV7b3BhY2l0eTowLjYwfTE2LjY3JXtvcGFjaXR5OjAuNjB9MTguNzUle29wYWNpdHk6MC42MH0yMC44MyV7b3BhY2l0eTowLjYwfTIyLjkyJXtvcGFj',
'aXR5OjAuNjB9MjUuMDAle29wYWNpdHk6MC42MH0yNy4wOCV7b3BhY2l0eTowLjYwfTI5LjE3JXtvcGFjaXR5OjAuNjB9MzEuMjUle29wYWNpdHk6MC42MH0z',
'My4zMyV7b3BhY2l0eTowLjYwfTM1LjQyJXtvcGFjaXR5OjAuNjB9MzcuNTAle29wYWNpdHk6MC41OX0zOS41OCV7b3BhY2l0eTowLjQ3fTQxLjY3JXtvcGFj',
'aXR5OjAuMzR9NDMuNzUle29wYWNpdHk6MC4yMX00NS44MyV7b3BhY2l0eTowLjEwfTQ3LjkyJXtvcGFjaXR5OjAuMTB9NTAuMDAle29wYWNpdHk6MC4xMH01',
'Mi4wOCV7b3BhY2l0eTowLjEwfTU0LjE3JXtvcGFjaXR5OjAuMTB9NTYuMjUle29wYWNpdHk6MC4xMH01OC4zMyV7b3BhY2l0eTowLjEwfTYwLjQyJXtvcGFj',
'aXR5OjAuMTB9NjIuNTAle29wYWNpdHk6MC4xMH02NC41OCV7b3BhY2l0eTowLjEwfTY2LjY3JXtvcGFjaXR5OjAuMTB9NjguNzUle29wYWNpdHk6MC4xMH03',
'MC44MyV7b3BhY2l0eTowLjEwfTcyLjkyJXtvcGFjaXR5OjAuMTB9NzUuMDAle29wYWNpdHk6MC4xMH03Ny4wOCV7b3BhY2l0eTowLjEwfTc5LjE3JXtvcGFj',
'aXR5OjAuMTB9ODEuMjUle29wYWNpdHk6MC4xMH04My4zMyV7b3BhY2l0eTowLjEwfTg1LjQyJXtvcGFjaXR5OjAuMTB9ODcuNTAle29wYWNpdHk6MC4xMH04',
'OS41OCV7b3BhY2l0eTowLjEwfTkxLjY3JXtvcGFjaXR5OjAuMTZ9OTMuNzUle29wYWNpdHk6MC4yOX05NS44MyV7b3BhY2l0eTowLjQyfTk3LjkyJXtvcGFj',
'aXR5OjAuNTV9MTAwLjAwJXtvcGFjaXR5OjAuNjB9fUBtZWRpYShwcmVmZXJzLXJlZHVjZWQtbW90aW9uOnJlZHVjZSl7I3NreSAqe2FuaW1hdGlvbjpub25l',
'IWltcG9ydGFudH19CkBtZWRpYSBwcmludHsjc2t5e2Rpc3BsYXk6bm9uZSFpbXBvcnRhbnR9fQpib2R5LmJncGhvdG8gI3NreSBzdmd7ZGlzcGxheTpub25l',
'fSNza3kgLnBoe3Bvc2l0aW9uOmFic29sdXRlO2luc2V0OjA7YmFja2dyb3VuZDpjZW50ZXIvY292ZXIgbm8tcmVwZWF0O29wYWNpdHk6MDt0cmFuc2l0aW9u',
'Om9wYWNpdHkgM3MgZWFzZX0jc2t5IC5waC5vbntvcGFjaXR5OjF9Ci5iYnUtZ2F0ZXtwb3NpdGlvbjpmaXhlZDtpbnNldDowO3otaW5kZXg6MTAwMDAwO2Jh',
'Y2tncm91bmQ6dmFyKC0tcmFpbCk7ZGlzcGxheTpncmlkO3BsYWNlLWl0ZW1zOmNlbnRlcjtwYWRkaW5nOjE2cHg7ZGlyZWN0aW9uOnJ0bH0uYmJ1LW92e2Jh',
'Y2tncm91bmQ6IzAwMGF9LmJidS1ib3h7YmFja2dyb3VuZDp2YXIoLS1jYXJkKTtjb2xvcjp2YXIoLS1mZyk7Ym9yZGVyLXJhZGl1czoxNnB4O3BhZGRpbmc6',
'MjBweDt3aWR0aDptaW4oMzgwcHgsMTAwJSk7ZGlzcGxheTpncmlkO2dhcDoxMnB4fUBtZWRpYSBwcmludHsuYmJ1LWdhdGV7ZGlzcGxheTpub25lIWltcG9y',
'dGFudH19CkBtZWRpYShtaW4td2lkdGg6NzAxcHgpe25hdntvdmVyZmxvdy15OmF1dG87c2Nyb2xsYmFyLXdpZHRoOnRoaW59bmF2IC5zdGF0dXN7bWFyZ2lu',
'LXRvcDoxMnB4fX0KdGV4dGFyZWF7Zm9udDppbmhlcml0O2JhY2tncm91bmQ6dmFyKC0tc29mdCk7Y29sb3I6dmFyKC0tZmcpO2JvcmRlcjoxcHggc29saWQg',
'dmFyKC0tbGluZSk7Ym9yZGVyLXJhZGl1czoxMHB4O3BhZGRpbmc6OHB4IDEwcHg7d2lkdGg6MTAwJTttaW4td2lkdGg6MDtyZXNpemU6dmVydGljYWx9dHIu',
'Z3JwIHRke2JhY2tncm91bmQ6dmFyKC0tc29mdCk7Zm9udC1zaXplOjEzcHh9Cjwvc3R5bGU+CjxzY3JpcHQ+aWYod2luZG93LkJCX0ZPUkNFX0xPR0lOPT09',
'dW5kZWZpbmVkKXdpbmRvdy5CQl9GT1JDRV9MT0dJTj10cnVlPC9zY3JpcHQ+PC9oZWFkPgo8Ym9keT4KPGRpdiBjbGFzcz0iYXBwIj48bmF2IGlkPSJuYXYi',
'PjwvbmF2PjxtYWluPjxkaXYgaWQ9InZpZXciPjwvZGl2PjwvbWFpbj48L2Rpdj4KPGRpYWxvZyBpZD0iZGxnIj48L2RpYWxvZz48ZGl2IGlkPSJ0b2FzdCIg',
'cm9sZT0ic3RhdHVzIiBoaWRkZW4+PC9kaXY+CjxzY3JpcHQgc3JjPSJodHRwczovL2Nkbi5qc2RlbGl2ci5uZXQvbnBtL2pzcXJAMS40LjAvZGlzdC9qc1FS',
'LmpzIj48L3NjcmlwdD4KPHNjcmlwdCBzcmM9Imh0dHBzOi8vY2RuanMuY2xvdWRmbGFyZS5jb20vYWpheC9saWJzL3FyY29kZS1nZW5lcmF0b3IvMS40LjQv',
'cXJjb2RlLm1pbi5qcyI+PC9zY3JpcHQ+CjxzY3JpcHQgdHlwZT0iYXBwbGljYXRpb24vanNvbiIgaWQ9ImJhc2UiPnsiaXRlbXMiOltdLCJoaXN0IjpbXSwi',
'dHgiOltdLCJwZW9wbGUiOltdfTwvc2NyaXB0Pgo8c2NyaXB0PgooKCk9PnsKY29uc3QgRD17Itiu2YTZgdmK2Kkg2KfZhNi02YXYsyI6ICJTdW4gYmFja2dy',
'b3VuZCIsICLYtdix2YEiOiAiSXNzdWUiLCAi2KfYs9iq2YTYp9mFINio2LbYp9i52KkiOiAiR29vZHMgcmVjZWlwdCIsICLYp9iz2KrZhNin2YUg2LTYrdmG',
'2KkiOiAiU2hpcG1lbnQgcmVjZWlwdCIsICLYqtit2YjZitmEINio2YrZhiDYp9mE2YXYrtiy2YbZitmGIjogIlRyYW5zZmVyIGJldHdlZW4gd2FyZWhvdXNl',
'cyIsICLYqtit2YjZitmEINi12KfYr9ixIjogIlRyYW5zZmVyIG91dCIsICLYqtit2YjZitmEINmI2KfYsdivIjogIlRyYW5zZmVyIGluIiwgItil2LHYrNin',
'2Lkg2LPZhNmK2YUg2YTZhNmF2K7YstmGIjogIlJldHVybiB0byBzdG9jayIsICLYpdix2KzYp9i5INiq2KfZhNmBIjogIkRhbWFnZWQgcmV0dXJuIiwgItil',
'2LHYrNin2Lkg2YTZhNmB2K3YtSI6ICJSZXR1cm4gZm9yIGluc3BlY3Rpb24iLCAi2K7YsdmI2Kwg2YXZhiDYp9mE2YHYrdi1IjogIlJlbGVhc2UgZnJvbSBp',
'bnNwZWN0aW9uIiwgItil2LHYrNin2Lkg2YTZhNil2LXZhNin2K0iOiAiUmV0dXJuIGZvciByZXBhaXIiLCAi2LnZiNiv2Kkg2YXZhiDYp9mE2KXYtdmE2KfY',
'rSI6ICJSZXR1cm4gZnJvbSByZXBhaXIiLCAi2KXYudiv2KfZhSAvINiq2K/ZiNmK2LEg2KrYp9mE2YEiOiAiRGFtYWdlZCBkaXNwb3NhbCIsICLYqtiz2YjZ',
'itipINis2LHYryDYqNin2YTYstmK2KfYr9ipIjogIlN0b2NrIGFkanVzdG1lbnQgKCspIiwgItiq2LPZiNmK2Kkg2KzYsdivINio2KfZhNi52KzYsiI6ICJT',
'dG9jayBhZGp1c3RtZW50ICgtKSIsICLYqNin2YTYs9in2YTYqCI6ICJOZWdhdGl2ZSIsICLYsdi12YrYryDYtdmB2LEiOiAiT3V0IG9mIHN0b2NrIiwgItmF',
'2YbYrtmB2LYiOiAiTG93IiwgItmF2KrZiNmB2LEiOiAiSW4gc3RvY2siLCAi2LHZgtmFINi12YbZgSDYutmK2LEg2YXYudix2YjZgSI6ICJVbmtub3duIGl0',
'ZW0gSUQiLCAi2KfZhNmF2K7YstmGINmG2KfZgti1IjogIldhcmVob3VzZSBtaXNzaW5nIiwgItix2YLZhSDYp9mE2KXYsNmGINmG2KfZgti1IjogIlJlZiBO',
'by4gbWlzc2luZyIsICLYp9mE2YXYs9iq2YTZhSDZhtin2YLYtSI6ICJSZWNlaXZlciBtaXNzaW5nIiwgItin2YTZhdmP2LPZhNmQ2ZHZhSDZhtin2YLYtSI6',
'ICJJc3N1ZXIgbWlzc2luZyIsICLYqtit2YjZitmEINi62YrYsSDZhdiq2YjYp9iy2YYiOiAiVW5iYWxhbmNlZCB0cmFuc2ZlciIsICLYqNin2YbYqti42KfY',
'sSDYp9mE2KrZiNmC2YrYuSI6ICJBd2FpdGluZyBzaWduYXR1cmUiLCAi2YXYs9in2K3YqSDYp9mE2YXYqti12YHYrSDZhdmF2KrZhNim2KnYjCDYp9mE2KrY',
'utmK2YrYsSDZhNmFINmK2Y/YrdmB2LgiOiAiQnJvd3NlciBzdG9yYWdlIGlzIGZ1bGwsIHRoZSBjaGFuZ2Ugd2FzIG5vdCBzYXZlZCIsICLZhNmFINmK2KrZ',
'hSDYp9mE2K3Zgdi4INij2Ygg2KfZhNmC2LHYp9ih2KkiOiAiQ291bGQgbm90IHNhdmUgb3IgcmVhZCIsICLZgtin2LnYr9ipINin2YTYqNmK2KfZhtin2Kog',
'2KfZhdiq2YTYo9iqIjogIkRhdGFiYXNlIGlzIGZ1bGwiLCAi2KfZhNit2YHYuCDZhNmFINmK2KrZhS4g2KrYo9mD2K8g2YXZhiDYp9mE2KfYqti12KfZhCDZ',
'iNmF2YYg2LXZhNin2K3ZitipINin2YTYqti52K/ZitmEIjogIk5vdCBzYXZlZC4gQ2hlY2sgeW91ciBjb25uZWN0aW9uIGFuZCBlZGl0IHBlcm1pc3Npb24i',
'LCAi2YTYpyI6ICJObyIsICLYqti52LDYsSDZgtix2KfYodipINin2YTYqNmK2KfZhtin2KouINin2YTYo9ix2LXYr9ipINin2YTZhdi52LHZiNi22Kkg2YLY',
'ryDZhNinINiq2YPZiNmGINmF2K3Yr9ir2KkiOiAiQ291bGQgbm90IHJlYWQgdGhlIGRhdGEuIEJhbGFuY2VzIHNob3duIG1heSBiZSBvdXQgb2YgZGF0ZSIs',
'ICLYqtis2KfZiNiy2KogMTAwMCDYrdix2YPYqSDZgdmKINi02YfYsSI6ICJNb3JlIHRoYW4gMTAwMCBtb3ZlbWVudHMgaW4gbW9udGgiLCAi2KfZhNij2LHY',
'tdiv2Kkg2YLYryDYqtmD2YjZhiDZhtin2YLYtdipIjogImJhbGFuY2VzIG1heSBiZSBpbmNvbXBsZXRlIiwgItmE2YUg2YbYtdmEINmE2YLYp9i52K/YqSDY',
'p9mE2KjZitin2YbYp9iqINio2LnYryI6ICJUaGUgZGF0YWJhc2UgaGFzIG5vdCByZXNwb25kZWQgeWV0IiwgItmE2YjYrdipINin2YTYqtit2YPZhSI6ICJE',
'YXNoYm9hcmQiLCAi2KfZhNij2LXZhtin2YEiOiAiSXRlbXMiLCAi2K3YsdmD2Kkg2KzYr9mK2K/YqSI6ICJOZXcgbW92ZW1lbnQiLCAi2YXYs9itINmI2KzY',
'sdivIjogIlNjYW4gJiBjb3VudCIsICLYrdin2YTYqSDYp9mE2YXYrtiy2YjZhiI6ICJTdG9jayBzdGF0dXMiLCAi2KfZhNiz2KzZhCI6ICJIaXN0b3J5Iiwg',
'Itiq2YLYsdmK2LEg2KfZhNin2LPYqtmH2YTYp9mDIjogIkNvbnN1bXB0aW9uIHJlcG9ydCIsICLYudmH2K/YqSDYp9mE2KPYr9mI2KfYqiI6ICJUb29sIGN1',
'c3RvZHkiLCAi2YXZhNi12YLYp9iqIjogIkxhYmVscyIsICLYqCI6ICJCIiwgItmF2K7Yp9iy2YYg2KjZhtio2KfZhiI6ICJCZW5iYW4gU3RvcmVzIiwgItmF',
'2KrYtdmEINio2KfZhNi02YrYqiI6ICJDb25uZWN0ZWQgdG8gdGhlIHNoZWV0IiwgItmF2KrYtdmE2Iwg2KfZhNit2LHZg9in2Kog2YXYrdmB2YjYuNipIjog',
'IkNvbm5lY3RlZCwgbW92ZW1lbnRzIHNhdmVkIiwgItmG2LPYrtipINi52YTZiSDZh9iw2Kcg2KfZhNis2YfYp9iyIjogIkNvcHkgb24gdGhpcyBkZXZpY2Ui',
'LCAi2KzYp9ix2Yog2KrYrdmF2YrZhCDYp9mE2K3YsdmD2KfYqiI6ICJMb2FkaW5nIG1vdmVtZW50cyIsICLZhNinINiq2YjYrNivINio2YrYp9mG2KfYqiI6',
'ICJObyBkYXRhIiwgItin2YTZhdiu2LLZhtmK2YYiOiAiQm90aCB3YXJlaG91c2VzIiwgItmF2K7YstmGIjogIldhcmVob3VzZSIsICLZiNit2K/YqSI6ICJ1',
'bml0cyIsICLYtdmG2YEg2YHZiNmCINin2YTYrdivIjogIml0ZW1zIGFib3ZlIG1pbmltdW0iLCAi2KrYp9mE2YEg2LHYp9is2LkiOiAiRGFtYWdlZCByZXR1',
'cm5lZCIsICLYs9mE2YrZhSDYsdin2KzYuSI6ICJTZXJ2aWNlYWJsZSByZXR1cm5lZCIsICLYudiv2K8g2KfZhNij2LXZhtin2YEiOiAiSXRlbSBjb3VudCIs',
'ICLZiNit2K/Yp9iqINmF2KrYp9it2KkiOiAiQXZhaWxhYmxlIHVuaXRzIiwgItin2YTZhdi12LHZiNmBIjogIklzc3VlZCIsICLYqtin2YTZgSDZhdmI2KzZ',
'iNivIjogIkRhbWFnZWQgb24gaGFuZCIsICLZhdmG2K7Zgdi2INij2Ygg2LXZgdixIjogIkxvdyBvciB6ZXJvIiwgIti12K3YqSDYp9mE2YXYrtiy2YjZhjog',
'2YbYs9io2Kkg2KfZhNij2LXZhtin2YEg2YHZiNmCINin2YTYrdivINin2YTYo9iv2YbZiSI6ICJTdG9jayBoZWFsdGg6IHNoYXJlIG9mIGl0ZW1zIGFib3Zl',
'IG1pbmltdW0gbGV2ZWwiLCAi2KfYtti62Lcg2LnZhNmJINmF2K7YstmGINmE2KrYtdmB2YrYqSDYp9mE2YTZiNit2KkiOiAiQ2xpY2sgYSB3YXJlaG91c2Ug',
'dG8gZmlsdGVyIHRoZSBkYXNoYm9hcmQiLCAi2K3Yp9mE2Kkg2KfZhNij2LXZhtin2YEiOiAiSXRlbSBzdGF0dXMiLCAi2YHZiiI6ICJpbiIsICLYp9mE2K3Y',
'sdmD2Kkg2KfZhNi02YfYsdmK2KkiOiAiTW9udGhseSBtb3ZlbWVudCIsICLYo9mD2KvYsSDYp9mE2KPYtdmG2KfZgSDYtdix2YHZi9inIjogIk1vc3QgaXNz',
'dWVkIGl0ZW1zIiwgItij2LXZhtin2YEg2YXYs9iq2YfZhNmD2Kkg2YjYsdi12YrYr9mH2Kcg2YbYp9mC2LUiOiAiQ29uc3VtZWQgaXRlbXMgcnVubmluZyBs',
'b3ciLCAi2YTYpyDYqtmI2KzYryDYo9i12YbYp9mBINmG2KfZgti12Kkg2YXZhiDYp9mE2YXYs9iq2YfZhNmD2KkiOiAiTm8gY29uc3VtZWQgaXRlbXMgYXJl',
'IHJ1bm5pbmcgbG93IiwgItit2LHZg9in2Kog2KrYrdiq2KfYrCDZhdix2KfYrNi52KkiOiAiTW92ZW1lbnRzIHRvIHJldmlldyIsICLYpdiw2YYiOiAiUmVm',
'IiwgItin2YTYs9in2KjZgiI6ICJQcmV2aW91cyIsICLYtdmB2K3YqSI6ICJQYWdlIiwgItmF2YYiOiAib2YiLCAi2YbYqtmK2KzYqSI6ICJyZXN1bHRzIiwg',
'Itin2YTYqtin2YTZiiI6ICJOZXh0IiwgItin2YTZg9mI2K8iOiAiQ29kZSIsICLYp9mE2YjYtdmBIjogIkRlc2NyaXB0aW9uIiwgItin2YTZiNit2K/YqSI6',
'ICJVbml0IiwgItin2YTYpdis2YXYp9mE2YoiOiAiVG90YWwiLCAi2KfZhNmF2YjZgti5IjogIkxvY2F0aW9uIiwgItin2YTYrdin2YTYqSI6ICJTdGF0dXMi',
'LCAi2YTYpyDYqtmI2KzYryDYo9i12YbYp9mBINmF2LfYp9io2YLYqSI6ICJObyBtYXRjaGluZyBpdGVtcyIsICLYqNit2Ksg2KjYp9mE2YPZiNivINij2Ygg',
'2KfZhNmI2LXZgSDYo9mIINin2YTZhdmI2YLYuSI6ICJTZWFyY2ggYnkgY29kZSwgZGVzY3JpcHRpb24gb3IgbG9jYXRpb24iLCAi2KfZhNmD2YQiOiAiQWxs',
'IiwgIti12YbZgSDYrNiv2YrYryI6ICJOZXcgaXRlbSIsICLYqti12K/ZitixINin2YTYo9ix2LXYr9ipIjogIkV4cG9ydCBiYWxhbmNlcyIsICLYp9mE2YXY',
'rtiy2YYiOiAiV2FyZWhvdXNlIiwgItmF2KrYp9itIjogIkF2YWlsYWJsZSIsICLZgdit2LUiOiAiSW5zcGVjdGlvbiIsICLYpdi12YTYp9itIjogIlJlcGFp',
'ciIsICLYqtin2YTZgSI6ICJEYW1hZ2VkIiwgItiq2LPYrNmK2YQg2K3YsdmD2KkiOiAiUmVjb3JkIG1vdmVtZW50IiwgItiq2LnYr9mK2YQg2KfZhNi12YbZ',
'gSI6ICJFZGl0IGl0ZW0iLCAi2KXYutmE2KfZgiI6ICJDbG9zZSIsICLYotiu2LEg2KfZhNit2LHZg9in2KoiOiAiUmVjZW50IG1vdmVtZW50cyIsICLYp9mE',
'2KrYp9ix2YrYriI6ICJEYXRlIiwgItin2YTYrdix2YPYqSI6ICJNb3ZlbWVudCIsICLYp9mE2YPZhdmK2KkiOiAiUXR5IiwgItin2YTYs9mK2LHZitin2YQi',
'OiAiU2VyaWFsIE5vLiIsICLZhNinINiq2YjYrNivINit2LHZg9in2Kog2YTZh9iw2Kcg2KfZhNi12YbZgSI6ICJObyBtb3ZlbWVudHMgZm9yIHRoaXMgaXRl',
'bSIsICLYqti52K/ZitmEINi12YbZgSI6ICJFZGl0IGl0ZW0iLCAi2YPZiNivINin2YTYtdmG2YEiOiAiSXRlbSBjb2RlIiwgItin2YTYrdivINin2YTYo9iv',
'2YbZiSAo2YHYp9ix2LoiOiAiTWluaW11bSBsZXZlbCAoZW1wdHkiLCAi2KfZhNmF2YjZgti5INmB2YoiOiAiTG9jYXRpb24gaW4iLCAi2LHYtdmK2K8iOiAi',
'QmFsYW5jZSIsICLYrdmB2LgiOiAiU2F2ZSIsICLYpdmE2LrYp9ihIjogIkNhbmNlbCIsICLYp9iu2KrYsSI6ICJTZWxlY3QiLCAi2KfZhNmF2KrYp9itIjog',
'IkF2YWlsYWJsZSIsICLZhNinINmK2YjYrNivINi12YbZgSDYqNmH2LDYpyDYp9mE2LHZgtmFINij2Ygg2KfZhNmD2YjYryI6ICJObyBpdGVtIHdpdGggdGhp',
'cyBJRCBvciBjb2RlIiwgItin2YPYqtioINix2YLZhSDYp9mE2LXZhtmBINij2Ygg2KfZhNmD2YjYryDYo9mIINis2LLYoSDZhdmGINin2YTZiNi12YEg2YjY',
'p9iu2KrYsSI6ICJUeXBlIHRoZSBpdGVtIElELCBjb2RlIG9yIHBhcnQgb2YgdGhlIGRlc2NyaXB0aW9uIGFuZCBwaWNrIGl0IiwgItij2YbZiNin2Lkg2KPY',
'rtix2YkiOiAiT3RoZXIgdHlwZXMiLCAi2KfZhNi12YbZgSI6ICJJdGVtIiwgItmF2YYg2YXYrtiy2YYiOiAiRnJvbSB3YXJlaG91c2UiLCAi2LHZgtmFINil',
'2LDZhiDYp9mE2LXYsdmBIjogIklzc3VlIHZvdWNoZXIgTm8uIiwgItin2YTZhdiz2KrZhNmFIjogIlJlY2VpdmVkIGJ5IiwgItin2YTZhdmP2LPZhNmQ2ZHZ',
'hSI6ICJIYW5kZWQgb3ZlciBieSIsICLYrdin2YTYqSDYp9mE2LXZhtmBIjogIkNvbmRpdGlvbiIsICLYp9mE2LHZgtmFINin2YTYqtiz2YTYs9mE2YoiOiAi',
'U2VyaWFsIG51bWJlciIsICLYp9mE2YXZiNmC2LkgLyDYp9mE2YjYrNmH2KkiOiAiTG9jYXRpb24gLyBkZXN0aW5hdGlvbiIsICLZhdmE2KfYrdi42KfYqiI6',
'ICJOb3RlcyIsICLYqtmI2YLZiti5INmB2LHZitmCINin2YTZhdiz2KrZiNiv2LkiOiAiV2FyZWhvdXNlIHRlYW0gc2lnbmVkIiwgItiq2YjZgtmK2Lkg2KfZ',
'hNmD2YfYsdio2KfYoSI6ICJFbGVjdHJpY2FsIHRlYW0gc2lnbmVkIiwgItiq2LPYrNmK2YQg2KfZhNit2LHZg9ipIjogIlNhdmUgbW92ZW1lbnQiLCAi2LXZ',
'iNmR2LEg2YXZhNi12YIiOiAiUGhvdG9ncmFwaCB0aGUiLCAi2KfZhNiu2KfYtSDYqNin2YTYtdmG2YEiOiAibGFiZWwgb2YgdGhlIGl0ZW0iLCAi2LXZiNmR',
'2LEg2YPZiNivIjogIlNjYW4iLCAi2YPYp9mF2YrYsdinINmF2KjYp9i02LHYqSI6ICJMaXZlIGNhbWVyYSIsICLYo9mIINin2YPYqtioINin2YTYsdmC2YUg',
'LyDYp9mE2YPZiNiv2Iwg2KPZiCDYp9iz2KrYrtiv2YUg2YLYp9ix2KYg2KfZhNio2KfYsdmD2YjYryI6ICJPciB0eXBlIHRoZSBJRCAvIGNvZGUsIG9yIHVz',
'ZSBhIGJhcmNvZGUgcmVhZGVyIiwgItio2K3YqyI6ICJTZWFyY2giLCAi2LrZitixINmF2LPYrNmEIjogIk5vdCByZWNvcmRlZCIsICLYsdi12YrYryDYp9mE',
'2YbYuNin2YUg2YHZiiI6ICJTeXN0ZW0gYmFsYW5jZSBpbiIsICLYp9mE2LnYr9ivINin2YTZgdi52YTZiiI6ICJBY3R1YWwgY291bnQiLCAi2KfZhNmC2KfY',
'ptmFINio2KfZhNis2LHYryI6ICJDb3VudGVkIGJ5IiwgItin2LnYqtmF2KfYryDYp9mE2KzYsdivIjogIkNvbmZpcm0gY291bnQiLCAi2LXYsdmBINij2Ygg',
'2KfYs9iq2YTYp9mFINmH2LDYpyDYp9mE2LXZhtmBIjogIklzc3VlIG9yIHJlY2VpdmUgdGhpcyBpdGVtIiwgItiq2YHYp9i12YrZhNmHIjogIkRldGFpbHMi',
'LCAi2KfZhNi12YbZgSDYp9mE2YXZhdiz2YjYrSI6ICJTY2FubmVkIGl0ZW0iLCAi2KfZhdiz2K0g2YPZiNivINin2YTYtdmG2YEg2YTZiti42YfYsSDYsdi1',
'2YrYr9mHINmI2YXZiNmC2LnZh9iMINir2YUg2LPYrNmR2YQg2KfZhNi52K/YryDYp9mE2YHYudmE2YoiOiAiU2NhbiBhbiBpdGVtIGNvZGUgdG8gc2VlIGl0',
'cyBiYWxhbmNlIGFuZCBsb2NhdGlvbiwgdGhlbiBlbnRlciB0aGUgYWN0dWFsIGNvdW50IiwgItis2YTYs9ipINin2YTYrNix2K8iOiAiQ291bnQgc2Vzc2lv',
'biIsICLYqNiv2KEg2KzZhNiz2Kkg2KzYr9mK2K/YqSI6ICJTdGFydCBuZXcgc2Vzc2lvbiIsICLYp9mE2YbYuNin2YUiOiAiU3lzdGVtIiwgItin2YTZgdi5',
'2YTZiiI6ICJBY3R1YWwiLCAi2KfZhNmB2LHZgiI6ICJEaWZmZXJlbmNlIiwgItmE2YUg2YrYqtmFINis2LHYryDYo9mKINi12YbZgSDYqNi52K8iOiAiTm8g',
'aXRlbXMgY291bnRlZCB5ZXQiLCAi2YTYpyDZitmI2KzYryDYtdmG2YEg2KjYp9mE2YPZiNivIjogIk5vIGl0ZW0gd2l0aCBjb2RlIiwgItin2YTZg9in2YXZ',
'itix2Kcg2KfZhNmF2KjYp9i02LHYqSDYutmK2LEg2YXYqtin2K3YqSDZh9mG2KcuINin2LPYqtiu2K/ZhSDYstixIMKr2LXZiNmR2LEg2YPZiNivIjogIkxp',
'dmUgY2FtZXJhIGlzIG5vdCBhdmFpbGFibGUgaGVyZS4gVXNlIHRoZSBidXR0b24gXCJTY2FuIiwgIsK7IjogIlwiIiwgItmE2YUg2KPYqti52LHZgSDYudmE',
'2Ykg2KfZhNmD2YjYry4g2YLYsdmR2Kgg2KfZhNmD2KfZhdmK2LHYpyDZiNi12YjZkdixINmB2Yog2KXYttin2KHYqSDYo9mI2LbYrSI6ICJDb2RlIG5vdCBy',
'ZWNvZ25pc2VkLiBNb3ZlIGNsb3NlciBhbmQgdGFrZSB0aGUgcGhvdG8gaW4gYmV0dGVyIGxpZ2h0IiwgItiq2LnYsNixINmB2KrYrSDYp9mE2LXZiNix2Kki',
'OiAiQ291bGQgbm90IG9wZW4gdGhlIGltYWdlIiwgItiq2K3YqiDYp9mE2YHYrdi1IjogIlVuZGVyIGluc3BlY3Rpb24iLCAi2KrYrdiqINin2YTYpdi12YTY',
'p9itIjogIlVuZGVyIHJlcGFpciIsICLYpdis2YXYp9mE2Yog2YHYudmE2YoiOiAiVG90YWwgcGh5c2ljYWwiLCAi2LHZgtmFINin2YTYpdiw2YYiOiAiUmVm',
'IE5vLiIsICLYp9mE2KrYrdmC2YIiOiAiQ2hlY2siLCAi2LPYrNmEIjogIkxvZyIsICLYs9mE2YrZhSI6ICJPSyIsICLZhdmGINin2YTYtNmK2KoiOiAiRnJv',
'bSB0aGUgc2hlZXQiLCAi2KrZhSDYp9mE2KrZiNmC2YrYuSI6ICJNYXJrIHNpZ25lZCIsICLYqNit2Ksg2KjYp9mE2LXZhtmBINij2Ygg2LHZgtmFINin2YTY',
'pdiw2YYg2KPZiCDYp9mE2YXYs9iq2YTZhSDYo9mIINin2YTZhdmI2YLYuSDYo9mIINin2YTYs9mK2LHZitin2YQiOiAiU2VhcmNoIGJ5IGl0ZW0sIHJlZiBO',
'by4sIHJlY2VpdmVyLCBsb2NhdGlvbiBvciBzZXJpYWwiLCAi2KrYtdiv2YrYsSDYp9mE2LPYrNmEIjogIkV4cG9ydCBsb2ciLCAi2KfYt9mE2Kgg2YHZiNix',
'2YvYpyI6ICJPcmRlciBub3ciLCAi2KfYt9mE2Kgg2YLYsdmK2KjZi9inIjogIk9yZGVyIHNvb24iLCAi2KfZhNi02YfYsSI6ICJNb250aCIsICLYqti12K/Z',
'itixINin2YTYqtmC2LHZitixIjogIkV4cG9ydCByZXBvcnQiLCAi2KXYrNmF2KfZhNmKINin2YTYtdix2YEiOiAiVG90YWwgaXNzdWVkIiwgItmF2LHYqtis',
'2LnYp9iqINi12KfZhNit2KkiOiAiVXNhYmxlIHJldHVybnMiLCAi2LXYp9mB2Yog2YXZhtiwINio2K/Yp9mK2Kkg2KfZhNiz2YbYqSI6ICJOZXQgc2luY2Ug',
'SmFudWFyeSIsICLYo9i12YbYp9mBINiq2K3Yqtin2Kwg2LfZhNioIjogIkl0ZW1zIHRvIHJlb3JkZXIiLCAi2LXYsdmBINin2YTYtNmH2LEiOiAiSXNzdWVk',
'IHRoaXMgbW9udGgiLCAi2YXYsdiq2KzYuSI6ICJSZXR1cm5lZCIsICLYtdin2YHZiiI6ICJOZXQiLCAi2YXZhtiwINio2K/Yp9mK2Kkg2KfZhNiz2YbYqSI6',
'ICJZZWFyIHRvIGRhdGUiLCAi2KfZhNmF2KrZiNiz2Lcg2KfZhNi02YfYsdmKIjogIk1vbnRobHkgYXZlcmFnZSIsICLYp9mE2LHYtdmK2K8iOiAiQmFsYW5j',
'ZSIsICLYtNmH2YjYsSDYp9mE2KrYuti32YrYqSI6ICJNb250aHMgb2YgY292ZXIiLCAi2KrZhtio2YrZhyDYp9mE2LfZhNioIjogIlJlb3JkZXIgYWxlcnQi',
'LCAi2YTYpyDZitmI2KzYryDYtdix2YEg2KPZiCDYp9ix2KrYrNin2Lkg2YHZiiDZh9iw2Ycg2KfZhNmB2KrYsdipIjogIk5vIGlzc3VlcyBvciByZXR1cm5z',
'IGluIHRoaXMgcGVyaW9kIiwgIti12KfZgdmKINin2YTYp9iz2KrZh9mE2KfZgyI6ICJOZXQgY29uc3VtcHRpb24iLCAi2KfZhNi12LHZgSDiiJIg2KfZhNmF',
'2LHYqtis2Lkg2KfZhNi12KfZhNitLiDCq9in2LfZhNioINmC2LHZitio2YvYp8K7INi52YbYr9mF2Kcg2KrYuti32Yog2KfZhNmD2YXZitipINij2YLZhCDZ',
'hdmGIjogIklzc3VlIOKIkiB1c2FibGUgcmV0dXJucy4gXCJPcmRlciBzb29uXCIgd2hlbiB0aGUgc3RvY2sgY292ZXJzIGxlc3MgdGhhbiIsICLYtNmH2LEg',
'KNmF2K/YqSDYp9mE2KrZiNix2YrYryDYp9mE2YXZgdiq2LHYttipINmB2Yog2KfZhNi02YrYqiI6ICJtb250aChzKSAobGVhZCB0aW1lIGFzc3VtZWQgaW4g',
'dGhlIHNoZWV0IiwgItiq2LPZhNmK2YUg2LnZh9iv2KkiOiAiSGFuZCBvdXQgYSB0b29sIiwgItmD2YjYryDYp9mE2KPYr9in2KkiOiAiVG9vbCBjb2RlIiwg',
'Itin2YTYo9iv2KfYqSAvINin2YTYrNmH2KfYsiI6ICJUb29sIC8gaW5zdHJ1bWVudCIsICLYqtin2LHZitiuINin2YTYtdix2YEiOiAiSXNzdWUgZGF0ZSIs',
'ICLZhdmI2LnYryDYp9mE2KXYsdis2KfYuSDYp9mE2YXYqtmI2YLYuSI6ICJFeHBlY3RlZCByZXR1cm4gZGF0ZSIsICLYqtiz2KzZitmEINin2YTYudmH2K/Y',
'qSI6ICJTYXZlIGN1c3RvZHkiLCAi2KfZhNij2K/Yp9ipIjogIlRvb2wiLCAi2KfZhNmF2K/YqSDYqNin2YTYo9mK2KfZhSI6ICJEYXlzIiwgItix2KzYudiq',
'IjogIlJldHVybmVkIG9uIiwgItmF2KrYo9iu2LHYqSI6ICJPdmVyZHVlIiwgItmB2Yog2KfZhNi52YfYr9ipIjogIkluIGN1c3RvZHkiLCAi2KfYs9iq2YTY',
'p9mFIjogIlJlY2VpdmUgYmFjayIsICLZhNinINiq2YjYrNivINi52YfYryDZhdiz2KzZhNipINio2LnYryI6ICJObyBjdXN0b2R5IHJlY29yZHMgeWV0Iiwg',
'Itit2YHYuCDZhdmE2LXZgtin2Kog2KfZhNi12YHYrdipINmD2LXZiNix2KkiOiAiU2F2ZSB0aGlzIHBhZ2UncyBsYWJlbHMgYXMgYW4gaW1hZ2UiLCAi2KfZ',
'hNmF2YTYtdmC2KfYqiDYqNmG2YHYsyDYtdmK2LrYqSDYp9mE2LTZitiq2Iwg2YHYp9mE2YXZhNi12YLYp9iqINin2YTZhdi32KjZiNi52Kkg2YLYqNmEINmD',
'2K/ZhyDYqti02KrYutmEIjogIkxhYmVscyB1c2UgdGhlIHNhbWUgZm9ybWF0IGFzIHRoZSBzaGVldCwgc28gbGFiZWxzIGFscmVhZHkgcHJpbnRlZCBrZWVw',
'IHdvcmtpbmciLCAi2KrYudiw2LEg2KfZhNit2YHYuCDZh9mG2KciOiAiQ291bGQgbm90IHNhdmUgaGVyZSIsICLYp9mE2K3Zgdi4INi62YrYsSDZhdiq2KfY',
'rSDZgdmKINmH2LDYpyDYp9mE2LnYsdi2IjogIlNhdmluZyBpcyBub3QgYXZhaWxhYmxlIGluIHRoaXMgdmlldyIsICLZhti52YUiOiAiWWVzIiwgItiq2KPZ',
'g9mK2K8g2KfZhNil2YTYutin2KEiOiAiQ29uZmlybSBjYW5jZWwiLCAi2KfYrtiq2LEg2KfZhNmC2KfYptmFINio2KfZhNis2LHYryI6ICJTZWxlY3Qgd2hv',
'IGNvdW50ZWQiLCAi2KzYsdivIjogIkNvdW50IiwgItin2YTYsdi12YrYryDZhdi32KfYqNmCIjogIkJhbGFuY2UgbWF0Y2hlcyIsICLYqtmFINiq2LPYrNmK',
'2YQg2KrYs9mI2YrYqSDYp9mE2KzYsdivIjogIkNvdW50IGFkanVzdG1lbnQgc2F2ZWQiLCAi2KfYrtiq2LEg2LXZhtmB2YvYpyDYtdit2YrYrdmL2KciOiAi',
'U2VsZWN0IGEgdmFsaWQgaXRlbSIsICLYp9mE2YPZhdmK2Kkg2YrYrNioINij2YYg2KrYstmK2K8g2LnZhiDYtdmB2LEiOiAiUXVhbnRpdHkgbXVzdCBiZSBt',
'b3JlIHRoYW4gemVybyIsICLYp9iu2KrYsSDYp9mE2YXYs9iq2YTZhSDZiNin2YTZhdmP2LPZhNmQ2ZHZhSI6ICJTZWxlY3QgcmVjZWl2ZXIgYW5kIGlzc3Vl',
'ciIsICLYp9mE2YPZhdmK2Kkg2KPZg9io2LEg2YXZhiDYp9mE2YXYqtin2K0iOiAiUXVhbnRpdHkgaXMgbW9yZSB0aGFuIGF2YWlsYWJsZSIsICLYqtmFINiq',
'2LPYrNmK2YQiOiAiU2F2ZWQ6IiwgItmH2LDYpyDYp9mE2YPZiNivINmF2LPYqtiu2K/ZhSDZhdmGINmC2KjZhCI6ICJUaGlzIGNvZGUgaXMgYWxyZWFkeSB1',
'c2VkIiwgItiq2YUg2KfZhNit2YHYuCI6ICJTYXZlZCIsICLYp9iu2KrYsSDYp9mE2YXYs9iq2YTZhSI6ICJTZWxlY3QgdGhlIHJlY2VpdmVyIiwgItiq2YUg',
'2KrYs9is2YrZhCDYp9mE2LnZh9iv2KkiOiAiQ3VzdG9keSBzYXZlZCIsICLZhdiz2K0g2YjYrNix2K8gUVIiOiAiUVIgc2NhbiAmIGNvdW50IiwgItmF2YTY',
'tdmC2KfYqiBRUiI6ICJRUiBsYWJlbHMiLCAi2KrYudiv2YrZhCI6ICJFZGl0IiwgItiq2LPYrNmK2YQiOiAiU2F2ZSIsICLYtdmG2YEiOiAiaXRlbSIsICLY',
'rNix2K8gUVIiOiAiUVIgY291bnQifTsKT2JqZWN0LmFzc2lnbihELHsi2KfZhNij2LHYtdiv2KkiOiJCYWxhbmNlcyIsItin2YTYs9mG2KkiOiJZZWFyIiwi',
'2KfZhNi02YfYsSI6Ik1vbnRoIiwi2YPZhCDYp9mE2LPZhtmI2KfYqiI6IkFsbCB5ZWFycyIsItmD2YQg2KfZhNi02YfZiNixIjoiQWxsIG1vbnRocyIsItmF',
'2YYg2YrZiNmFIjoiRnJvbSIsItil2YTZiSDZitmI2YUiOiJUbyIsItin2YTYudix2LYg2KjZgCI6IlZpZXcgYnkiLCLYqtmE2YLYp9im2YoiOiJBdXRvIiwi',
'2YrZiNmFIjoiRGF5Iiwi2LPZhtipIjoiWWVhciIsItin2YTZitmI2YUiOiJUb2RheSIsItmH2LDYpyDYp9mE2LTZh9ixIjoiVGhpcyBtb250aCIsItmH2LDZ',
'hyDYp9mE2LPZhtipIjoiVGhpcyB5ZWFyIiwi2KfZhNmB2KrYsdipINin2YTZhdi52LHZiNi22KkiOiJQZXJpb2Qgc2hvd24iLCLYsdi12YrYryDYo9mI2YQg',
'2KfZhNmB2KrYsdipIjoiT3BlbmluZyBiYWxhbmNlIiwi2KXYrNmF2KfZhNmKINin2YTZiNin2LHYryI6IlRvdGFsIGluIiwi2KXYrNmF2KfZhNmKINin2YTY',
'tdin2K/YsSI6IlRvdGFsIG91dCIsItix2LXZitivINii2K7YsSDYp9mE2YHYqtix2KkiOiJDbG9zaW5nIGJhbGFuY2UiLCLZiNit2K/Yp9iqINmF2KrYp9it',
'2KkgKNii2K7YsSDYp9mE2YHYqtix2KkpIjoiQXZhaWxhYmxlIHVuaXRzIChwZXJpb2QgZW5kKSIsItmB2K3ZiNi12KfYqiDYp9mE2YXYt9in2KjZgtipIjoi',
'UmVjb25jaWxpYXRpb24gY2hlY2tzIiwi2KrZgtiv2YrYsdmKIjoiRXN0aW1hdGVkIiwi2YHYudmE2YoiOiJBY3R1YWwiLCLYqtmB2LXZitmEINin2YTYo9i1',
'2YbYp9mBIjoiSXRlbSBkZXRhaWwiLCLYqti12K/ZitixIEV4Y2VsL0NTViI6IkV4cG9ydCBFeGNlbC9DU1YiLCLYp9mE2YHYqtix2KkiOiJQZXJpb2QiLCLZ',
'iNin2LHYryI6IkluIiwi2YXYsdiq2KzYuSDYs9mE2YrZhSI6IlJldHVybmVkIE9LIiwi2LXYsdmBIjoiSXNzdWUiLCLYotiu2LEg2KfZhNmB2KrYsdipIjoi',
'Q2xvc2luZyIsItij2YjZhCDYp9mE2YHYqtix2KkiOiJPcGVuaW5nIiwi2KfYs9iq2YTYp9mFIjoiUmVjZWlwdCIsItiq2K3ZiNmK2YQg2YjYp9ix2K8iOiJU',
'cmFuc2ZlciBpbiIsItiq2K3ZiNmK2YQg2LXYp9iv2LEiOiJUcmFuc2ZlciBvdXQiLCLYqtiz2YjZitipICjiiJIpIjoiQWRqdXN0ICjiiJIpIiwi2KrYp9mE',
'2YEg2LHYp9is2LkiOiJEYW1hZ2VkIHJldHVybmVkIiwi2KXYuNmH2KfYsSDYp9mE2KPYtdmG2KfZgSDYqNiv2YjZhiDYrdix2YPYqSI6IlNob3cgaXRlbXMg',
'd2l0aCBubyBtb3ZlbWVudCIsItil2YbYtNin2KEg2K3Ys9in2Kgg2KfZhNmF2K/ZitixIjoiQ3JlYXRlIGFkbWluIGFjY291bnQiLCLYqtiz2KzZitmEINin',
'2YTYr9iu2YjZhCI6IlNpZ24gaW4ifSk7Ck9iamVjdC5hc3NpZ24oRCx7Itiz2YbYr9in2Kog2KfZhNi52YfYr9ipIjogIkN1c3RvZHkgZm9ybXMiLCAi2LPZ',
'htivINi52YfYr9ipINis2K/ZitivIjogIk5ldyBjdXN0b2R5IGZvcm0iLCAi2LPZhtivINmI2KfYrdivINmF2YXZg9mGINmK2LbZhSDYo9i12YbYp9mBINmD',
'2KrZitix2Iwg2YTZg9mEINi12YbZgSDYtdmI2LHYqdiMINmI2YrYqti32KjYuSDZhNmE2KrZiNmC2YrYuSI6ICJPbmUgZm9ybSBjYW4gaG9sZCBtYW55IGl0',
'ZW1zLCBlYWNoIHdpdGggYSBwaG90bywgYW5kIGlzIHByaW50ZWQgZm9yIHNpZ25hdHVyZXMiLCAi2LHZgtmFINin2YTYs9mG2K8iOiAiRm9ybSBOby4iLCAi',
'2LnYr9ivINin2YTYqNmG2YjYryI6ICJJdGVtcyIsICLZgdmKINin2YTYudmH2K/YqSI6ICJJbiBjdXN0b2R5IiwgItix2KzYuSDYrNiy2KEiOiAiUGFydGx5',
'IHJldHVybmVkIiwgItix2KzYudiqINmD2YTZh9inIjogIkFsbCByZXR1cm5lZCIsICLYudix2LYg2YjYt9io2KfYudipIjogIlZpZXcgJiBwcmludCIsICLZ',
'hNinINiq2YjYrNivINiz2YbYr9in2Kog2LnZh9iv2Kkg2KjYudivIjogIk5vIGN1c3RvZHkgZm9ybXMgeWV0IiwgItin2YTYo9iv2KfYqSAvINin2YTYtdmG',
'2YEiOiAiVG9vbCAvIGl0ZW0iLCAi2YTYpyDYqtmI2KzYryDYtdmI2LHYqSI6ICJObyBwaG90byIsICLYqti62YrZitixINin2YTYtdmI2LHYqSI6ICJDaGFu',
'Z2UgcGhvdG8iLCAi2LXZiNmR2LEg2KPZiCDYp9iu2KrYsSDYtdmI2LHYqSI6ICJUYWtlIG9yIGNob29zZSBhIHBob3RvIiwgItit2LDZgSDYp9mE2KjZhtiv',
'IjogIlJlbW92ZSBpdGVtIiwgItil2LbYp9mB2Kkg2KjZhtivIjogIkFkZCBpdGVtIiwgItit2YHYuCDYp9mE2LPZhtivIjogIlNhdmUgZm9ybSIsICLYp9mE',
'2YXYs9iq2YTZhSI6ICJSZWNlaXZlciIsICLYt9io2KfYudipINmE2YTYqtmI2YLZiti5IjogIlByaW50IGZvciBzaWduYXR1cmVzIiwgItiq2LPYrNmK2YQg',
'2KfZhNil2LHYrNin2LkiOiAiUmVjb3JkIHJldHVybiIsICLYsdis2LkiOiAiUmV0dXJuZWQiLCAi2K3YsNmBINin2YTYs9mG2K8iOiAiRGVsZXRlIGZvcm0i',
'LCAi2KrYo9mD2YrYryDYrdiw2YEg2KfZhNiz2YbYryI6ICJDb25maXJtIGRlbGV0ZSIsICLYp9mE2KjZhtivIjogIkl0ZW0iLCAi2LPZhtivINiq2LPZhNmK',
'2YUg2LnZh9iv2Kkg2LTYrti12YrYqSI6ICJQZXJzb25hbCBjdXN0b2R5IGhhbmRvdmVyIGZvcm0iLCAi2KjZitin2YbYp9iqINin2YTYs9mG2K8iOiAiRm9y',
'bSBkZXRhaWxzIiwgItio2YbZiNivINin2YTYudmH2K/YqSI6ICJDdXN0b2R5IGl0ZW1zIiwgItin2YTYtdmI2LHYqSI6ICJQaG90byIsICLYp9mE2KrZiNmC',
'2YrYuSI6ICJTaWduYXR1cmUiLCAi2KPZgtixINij2YbYpyI6ICJJLCIsICLYqNin2LPYqtmE2KfZhSDYp9mE2KPYr9mI2KfYqiDZiNin2YTZhdi52K/Yp9iq',
'INin2YTZhdio2YrZhtipINij2LnZhNin2Ycg2YjYtdmI2LHZh9inINin2YTZhdix2YHZgtipINio2K3Yp9mE2KrZh9inINin2YTZhdmI2LbYrdip2Iwg2YjY',
'o9iq2LnZh9ivINio2KfZhNmF2K3Yp9mB2LjYqSDYudmE2YrZh9inINmI2KXYudin2K/YqtmH2Kcg2LnZhtivINin2YTYt9mE2Kgg2KPZiCDYudmG2K8g2KfZ',
'htiq2YfYp9ihINin2YTYudmF2YTYjCDZiNij2KrYrdmF2YQg2YXYs9ik2YjZhNmK2Kkg2YHZgtiv2YfYpyDYo9mIINiq2YTZgdmH2KciOiAiYWNrbm93bGVk',
'Z2UgcmVjZWl2aW5nIHRoZSB0b29scyBhbmQgZXF1aXBtZW50IGxpc3RlZCBhYm92ZSBhbmQgc2hvd24gaW4gdGhlIGF0dGFjaGVkIHBob3RvcywgaW4gdGhl',
'IGNvbmRpdGlvbiBzdGF0ZWQsIGFuZCB1bmRlcnRha2UgdG8gdGFrZSBjYXJlIG9mIHRoZW0gYW5kIHJldHVybiB0aGVtIG9uIHJlcXVlc3Qgb3IgYXQgdGhl',
'IGVuZCBvZiB3b3JrLCBhbmQgYWNjZXB0IHJlc3BvbnNpYmlsaXR5IGZvciB0aGVpciBsb3NzIG9yIGRhbWFnZSIsICLYp9mD2KrYqCDYp9iz2YUg2KfZhNmF',
'2LPYqtmE2YUiOiAiRW50ZXIgdGhlIHJlY2VpdmVyJ3MgbmFtZSIsICLYp9iu2KrYsSDYp9mE2YXZj9iz2YTZkNmR2YUiOiAiU2VsZWN0IHRoZSBpc3N1ZXIi',
'LCAi2KfZg9iq2Kgg2KfYs9mFINmD2YQg2KjZhtivIjogIkVudGVyIGEgbmFtZSBmb3IgZXZlcnkgaXRlbSIsICLZhNin2LLZhSDYtdmI2LHYqSDZhNmD2YQg',
'2KjZhtivIjogIkV2ZXJ5IGl0ZW0gbmVlZHMgYSBwaG90byIsICLYqtmFINit2YHYuCDYp9mE2LPZhtivIjogIkZvcm0gc2F2ZWQiLCAi2KrYudiw2LEg2KrY',
'rNmH2YrYsiDYp9mE2LXZiNix2KkiOiAiQ291bGQgbm90IHByZXBhcmUgdGhlIHBob3RvIiwgItix2YHYuSDYp9mE2LXZiNix2Kkg2YTZhSDZitiq2YUuINiq',
'2KPZg9ivINmF2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE2KrYudiv2YrZhCI6ICJQaG90byB1cGxvYWQgZmFpbGVkLiBDaGVj',
'ayB5b3VyIGNvbm5lY3Rpb24gYW5kIGVkaXQgcGVybWlzc2lvbiIsICLZhdiz2KfYrdipINin2YTZhdiq2LXZgditINmF2YXYqtmE2KbYqdiMINin2YTYtdmI',
'2LHYqSDZhNmFINiq2Y/YrdmB2LgiOiAiQnJvd3NlciBzdG9yYWdlIGlzIGZ1bGwsIHRoZSBwaG90byB3YXMgbm90IHNhdmVkIn0pOwpPYmplY3QuYXNzaWdu',
'KEQseyLYrNix2K8g2LTZh9ix2Yog2YPYp9mF2YQ6INin2YHYqtiq2KfYrdmKINmI2YjYp9ix2K8g2YjYtdin2K/YsSDZiNiu2KrYp9mF2Yog2YjYqtin2YTZ',
'gSI6ICJGdWxsIG1vbnRobHkgc3RvY2t0YWtlOiBvcGVuaW5nLCBpbiwgb3V0LCBjbG9zaW5nLCBkYW1hZ2VkIiwgItiq2YLYsdmK2LEg2K3YsdmD2KfYqiDY',
'p9mE2LTZh9ixIjogIk1vbnRobHkgbW92ZW1lbnRzIHJlcG9ydCIsICLZhdmE2K7YtSDYp9mE2LTZh9ixIjogIk1vbnRoIHN1bW1hcnkiLCAi2KfYs9iq2YXY',
'p9ix2Kkg2LnZh9iv2Kkg2LTYrti12YrYqSI6ICJQZXJzb25hbCBjdXN0b2R5IGZvcm0iLCAi2KfZhNis2LHYryDYp9mE2LTZh9ix2Yog2KfZhNmD2KfZhdmE',
'INmK2KjYr9ijINmF2YYg2K/Zitiz2YXYqNixIDIwMjYgKNix2LXZitivINij2YjZhCDYp9mE2YXYr9ipIDMwINmG2YjZgdmF2KjYsSkuINin2K7YqtixINiv',
'2YrYs9mF2KjYsSDYo9mIINio2LnYr9mHIjogIkZ1bGwgbW9udGhseSBzdG9ja3Rha2Ugc3RhcnRzIGluIERlY2VtYmVyIDIwMjYgKG9wZW5pbmcgYmFsYW5j',
'ZSAzMCBOb3ZlbWJlcikuIFBpY2sgRGVjZW1iZXIgb3IgbGF0ZXIiLCAi2KfZhNix2LXZitivINin2YTYp9mB2KrYqtin2K3ZiiAo2KjYr9mI2YYg2KfZhNiq',
'2KfZhNmBKSI6ICJPcGVuaW5nIGJhbGFuY2UgKGV4Y2x1ZGluZyBkYW1hZ2VkKSIsICLYp9mE2LHYtdmK2K8g2KfZhNin2YHYqtiq2KfYrdmKIjogIk9wZW5p',
'bmcgYmFsYW5jZSIsICLZiNin2LHYryI6ICJJbiIsICLYtdin2K/YsSI6ICJPdXQiLCAi2KfZhNix2LXZitivINin2YTYrtiq2KfZhdmKIjogIkNsb3Npbmcg',
'YmFsYW5jZSIsICLYqtin2YTZgSDYp9mE2LTZh9ixIjogIkRhbWFnZWQgdGhpcyBtb250aCIsICLYpdis2YXYp9mE2Yog2KfZhNiq2KfZhNmBINii2K7YsSDY',
'p9mE2LTZh9ixIjogIlRvdGFsIGRhbWFnZWQgYXQgbW9udGggZW5kIiwgItin2YTYpdis2YXYp9mE2YoiOiAiVG90YWwiLCAi2KjZhtivIjogImxpbmVzIiwg',
'Itin2YTYrNix2K8g2KfZhNmD2KfZhdmEIjogIkZ1bGwgc3RvY2t0YWtlIiwgItin2YTYsdi12YrYryDYp9mE2KfZgdiq2KrYp9it2Yog2YjYp9mE2K7Yqtin',
'2YXZiiDZh9mIINin2YTZhdiq2KfYrSDZgdmC2LcgKNio2K/ZiNmGINin2YTYqtin2YTZgSkiOiAib3BlbmluZyBhbmQgY2xvc2luZyBhcmUgYXZhaWxhYmxl',
'IHN0b2NrIG9ubHkgKGV4Y2x1ZGluZyBkYW1hZ2VkKSIsICLYp9mE2LnZhtin2LXYsSDYp9mE2KrYp9mE2YHYqSDYrtmE2KfZhCDYp9mE2LTZh9ixIjogIkRh',
'bWFnZWQgaXRlbXMgZHVyaW5nIHRoZSBtb250aCIsICLZhNinINiq2YjYrNivINi52YfYryDZhdmB2KrZiNit2KkiOiAiTm8gb3BlbiBjdXN0b2R5IiwgItin',
'2YTYudmH2K/YqSDYp9mE2LTYrti12YrYqSI6ICJQZXJzb25hbCBjdXN0b2R5IiwgItmD2YjYryDYp9mE2KPYr9in2KkiOiAiVG9vbCBjb2RlIiwgItiq2KfY',
'sdmK2K4g2KfZhNi12LHZgSI6ICJJc3N1ZSBkYXRlIiwgItmF2YjYudivINin2YTYpdix2KzYp9i5IjogIlJldHVybiBkdWUiLCAi2KPZgtixINij2YbYpyI6',
'ICJJLCIsICLYqNin2LPYqtmE2KfZhSDYp9mE2KPYr9mI2KfYqiDZiNin2YTZhdi52K/Yp9iqINin2YTZhdio2YrZhtipINij2LnZhNin2Ycg2KjYrdin2YTY',
'qSDYs9mE2YrZhdip2Iwg2YjYo9iq2LnZh9ivINio2KfZhNmF2K3Yp9mB2LjYqSDYudmE2YrZh9inINmI2KXYudin2K/YqtmH2Kcg2LnZhtivINin2YTYt9mE',
'2Kgg2KPZiCDYudmG2K8g2KfZhtiq2YfYp9ihINin2YTYudmF2YTYjCDZiNij2KrYrdmF2YQg2YXYs9ik2YjZhNmK2Kkg2YHZgtiv2YfYpyDYo9mIINiq2YTZ',
'gdmH2KciOiAiYWNrbm93bGVkZ2UgcmVjZWl2aW5nIHRoZSB0b29scyBhbmQgZXF1aXBtZW50IGxpc3RlZCBhYm92ZSBpbiBnb29kIGNvbmRpdGlvbiwgYW5k',
'IHVuZGVydGFrZSB0byB0YWtlIGNhcmUgb2YgdGhlbSBhbmQgcmV0dXJuIHRoZW0gb24gcmVxdWVzdCBvciBhdCB0aGUgZW5kIG9mIHdvcmssIGFuZCBhY2Nl',
'cHQgcmVzcG9uc2liaWxpdHkgZm9yIHRoZWlyIGxvc3Mgb3IgZGFtYWdlIiwgItin2YTZhdiz2KrZhNmFIjogIlJlY2VpdmVyIiwgItin2YTYtNiu2LUiOiAi',
'UGVyc29uIiwgItmD2YQg2KPYtdit2KfYqCDYp9mE2LnZh9iv2KkiOiAiQWxsIGN1c3RvZHkgaG9sZGVycyIsICLYp9mE2KPYtdmG2KfZgSDYp9mE2YTZiiDZ',
'hNmH2Kcg2LHYtdmK2K8g2KPZiCDYrdix2YPYqSDZgdmC2LciOiAiT25seSBpdGVtcyB3aXRoIGJhbGFuY2Ugb3IgbW92ZW1lbnQiLCAi2YbYs9iuINmE2YTY',
'tdmC2Ycg2YHZiiBXb3JkIjogIkNvcHkgdG8gcGFzdGUgaW50byBXb3JkIiwgItiq2YUg2KfZhNmG2LPYri4g2KfZhNi12YLZhyDZgdmKIFdvcmQiOiAiQ29w',
'aWVkLiBQYXN0ZSBpdCBpbnRvIFdvcmQiLCAi2KrYudiw2LEg2KfZhNmG2LPYri4g2K3Yr9ivINin2YTYrNiv2YjZhCDZiNin2YbYs9iu2Ycg2YrYr9mI2YrZ',
'i9inIjogIkNvdWxkIG5vdCBjb3B5LiBTZWxlY3QgdGhlIHRhYmxlIGFuZCBjb3B5IGl0IG1hbnVhbGx5IiwgItin2YTYs9mG2YjYp9iqINin2YTYs9in2KjZ',
'gtipIjogIlByZXZpb3VzIHllYXJzIiwgItiz2YbYqSAyMDI2INmF2K/Zhdis2KkuINiq2YLYr9ixINiq2LbZitmBINiz2YbZiNin2Kog2YLYqNmE2YfYpyDZ',
'hNiq2LjZh9ixINmB2Yog2KfZhNmE2YjYrdipINmI2KrZgtix2YrYsSDYp9mE2KfYs9iq2YfZhNin2YMg2YjYp9mE2LPYrNmEINmI2KrZgtin2LHZitixINin',
'2YTYrdix2YPYp9iqIjogIjIwMjYgaXMgYnVpbHQgaW4uIFlvdSBjYW4gYWRkIGVhcmxpZXIgeWVhcnMgdG8gc2hvdyBpbiB0aGUgZGFzaGJvYXJkLCBjb25z',
'dW1wdGlvbiByZXBvcnQsIGxvZyBhbmQgbW92ZW1lbnQgcmVwb3J0cyIsICLZgdmKINmI2LbYuSDYp9mE2LTZitiqOiDYo9i22YEg2KrYp9ioIEhpc3Rvcnlf',
'MjAyNSDYqNmG2YHYsyDYqtix2KrZitioINij2LnZhdiv2KkgSGlzdG9yeV8yMDI2IjogIkluIHNoZWV0IG1vZGU6IGFkZCBhIEhpc3RvcnlfMjAyNSB0YWIg',
'd2l0aCB0aGUgc2FtZSBjb2x1bW5zIGFzIEhpc3RvcnlfMjAyNiIsICLYrdix2YPYqSI6ICJtb3ZlbWVudHMiLCAi2YTYpyDYqtmI2KzYryDYs9mG2YjYp9iq',
'INiz2KfYqNmC2Kkg2KjYudivIjogIk5vIHByZXZpb3VzIHllYXJzIHlldCIsICLYrdiw2YEiOiAiRGVsZXRlIiwgItin2LPYqtmK2LHYp9ivINiz2YbYqSDZ',
'hdmGINmF2YTZgSBDU1YiOiAiSW1wb3J0IGEgeWVhciBmcm9tIGEgQ1NWIGZpbGUiLCAi2KfZhNij2LnZhdiv2Kkg2KfZhNmF2LfZhNmI2KjYqSI6ICJSZXF1',
'aXJlZCBjb2x1bW5zIiwgItij2YgiOiAib3IiLCAi2YjYp9iu2KrZitin2LHZiiI6ICJvcHRpb25hbCIsICLYp9mE2LPZhtmI2KfYqiDYp9mE2LPYp9io2YLY',
'qSDZhNmE2YXYudmE2YjZhdin2Kog2YjYp9mE2KrZgtin2LHZitixINmB2YLYtyDZiNmE2Kcg2KrYutmK2LEg2KfZhNij2LHYtdiv2KkiOiAiUHJldmlvdXMg',
'eWVhcnMgYXJlIGZvciBpbmZvcm1hdGlvbiBhbmQgcmVwb3J0cyBvbmx5IGFuZCBkbyBub3QgY2hhbmdlIGJhbGFuY2VzIiwgItmB2Yog2YjYtti5INin2YTY',
'tNmK2Ko6INij2LbZgSDYqtin2KgiOiAiSW4gc2hlZXQgbW9kZTogYWRkIGEgdGFiIiwgItio2YbZgdizINiq2LHYqtmK2Kgg2KPYudmF2K/YqSI6ICJ3aXRo',
'IHRoZSBzYW1lIGNvbHVtbnMgYXMiLCAi2YjZh9mK2LjZh9ixINiq2YTZgtin2KbZitmL2KciOiAiYW5kIGl0IHdpbGwgYXBwZWFyIGF1dG9tYXRpY2FsbHki',
'LCAi2KfZhNmF2YTZgSDZgdin2LbZiiI6ICJUaGUgZmlsZSBpcyBlbXB0eSIsICLYp9mE2YXZhNmBINmE2KfYstmFINmK2K3YqtmI2Yog2KPYudmF2K/YqTog',
'2KfZhNiq2KfYsdmK2K4g2YjYp9mE2K3YsdmD2Kkg2YjYp9mE2LXZhtmBINmI2KfZhNmD2YXZitipIjogIlRoZSBmaWxlIG11c3QgY29udGFpbiBjb2x1bW5z',
'OiBkYXRlLCBldmVudCwgaXRlbSBhbmQgcXVhbnRpdHkiLCAi2YXYpyDZgdmK2LQg2LXZgdmI2YEg2LXYp9mE2K3YqS4g2KfZhNiq2YjYp9ix2YrYriDZhNin',
'2LLZhSDYqtmD2YjZhiDZgtio2YQgMjAyNiI6ICJObyB2YWxpZCByb3dzLiBEYXRlcyBtdXN0IGJlIGJlZm9yZSAyMDI2IiwgItin2KrYrNin2YfZhCI6ICJp',
'Z25vcmVkIiwgIti12YEg2LrZitixINi12KfZhNitIjogImludmFsaWQgcm93cyIsICLYqtmFINin2LPYqtmK2LHYp9ivIjogIkltcG9ydGVkIiwgItmF2LPY',
'p9it2Kkg2KfZhNmF2KrYtdmB2K0g2YXZhdiq2YTYptip2Iwg2KfZhNiz2YbYqSDZhNmFINiq2Y/YrdmB2LgiOiAiQnJvd3NlciBzdG9yYWdlIGlzIGZ1bGws',
'IHRoZSB5ZWFyIHdhcyBub3Qgc2F2ZWQiLCAi2KfZhNit2LDZgSDZhNmFINmK2KrZhSI6ICJEZWxldGUgZmFpbGVkIn0pOwpPYmplY3QuYXNzaWduKEQseyLY',
't9io2KfYudipINmIV29yZCI6ICJQcmludCAmIFdvcmQiLCAi2KfZhNil2LnYr9in2K/Yp9iqIjogIlNldHRpbmdzIiwgItin2YTYqtmC2LHZitixINin2YTY',
'tNmH2LHZiiI6ICJNb250aGx5IHJlcG9ydCIsICLYrdix2YPYqSDYp9mE2YXYrtiy2YYg2K7ZhNin2YQg2KfZhNi02YfYsSI6ICJXYXJlaG91c2UgbW92ZW1l',
'bnRzIGluIHRoZSBtb250aCIsICLZiNix2YLYqSDYrNix2K8g2YTZhNiq2LnYqNim2KkiOiAiQmxhbmsgc3RvY2t0YWtlIHNoZWV0IiwgItmG2KrZitis2Kkg',
'2KzZhNiz2Kkg2KfZhNis2LHYryI6ICJDb3VudCBzZXNzaW9uIHJlc3VsdCIsICLZgdix2YjZgtin2Kog2KfZhNis2LHYryDYrtmE2KfZhCDYp9mE2LTZh9ix',
'IjogIkNvdW50IGRpZmZlcmVuY2VzIGluIHRoZSBtb250aCIsICLYo9ix2LXYr9ipINii2K7YsSDYp9mE2LTZh9ixIjogIk1vbnRoLWVuZCBiYWxhbmNlcyIs',
'ICLYo9mF2YrZhiDYp9mE2YXYrtiy2YYiOiAiU3RvcmVrZWVwZXIiLCAi2KfZhNmF2YfZhtiv2LMg2KfZhNmF2LPYpNmI2YQiOiAiUmVzcG9uc2libGUgZW5n',
'aW5lZXIiLCAi2YXYr9mK2LEg2KfZhNmF2K7Yp9iy2YYiOiAiV2FyZWhvdXNlIG1hbmFnZXIiLCAi2KfZhNmC2KfYptmFINio2KfZhNis2LHYryI6ICJDb3Vu',
'dGVkIGJ5IiwgIti02YfYsSI6ICJNb250aCIsICLYqtin2LHZitiuIjogIkRhdGUiLCAi2YXYrtiy2YYiOiAiV2FyZWhvdXNlIiwgItin2YTYrdix2YPYp9iq',
'IjogIk1vdmVtZW50cyIsICLYqtiz2YjZitin2Kog2KfZhNis2LHYryI6ICJDb3VudCBhZGp1c3RtZW50cyIsICLYp9mE2KPYtdmG2KfZgSI6ICJJdGVtcyIs',
'ICLZhSI6ICIjIiwgItix2LXZitivINin2YTZhti42KfZhSI6ICJTeXN0ZW0gYmFsYW5jZSIsICLYp9mE2LnYr9ivINin2YTZgdi52YTZiiI6ICJBY3R1YWwg',
'Y291bnQiLCAi2YXZhNin2K3YuNin2KoiOiAiTm90ZXMiLCAi2YXYt9in2KjZgiI6ICJNYXRjaGVkIiwgItiy2YrYp9iv2KkiOiAiU3VycGx1cyIsICLYudis',
'2LIiOiAiU2hvcnRhZ2UiLCAi2KfZhNij2LXZhtin2YEg2KfZhNiq2Yog2KrZhSDYrNix2K/Zh9inIjogIkl0ZW1zIGNvdW50ZWQiLCAi2KfZhNmG2KrZitis',
'2KkiOiAiUmVzdWx0IiwgItin2YTYo9ix2LXYr9ipIjogIkJhbGFuY2VzIiwgItin2YTYo9ix2LXYr9ipINiq2KjYr9ijINmF2YYg2K/Zitiz2YXYqNixIDIw',
'MjYgKNix2LXZitivINij2YjZhCDYp9mE2YXYr9ipIDMwINmG2YjZgdmF2KjYsSkuINin2K7Yqtin2LEg2LTZh9ixINmF2YYg2K/Zitiz2YXYqNixINij2Ygg',
'2KjYudiv2YciOiAiQmFsYW5jZXMgc3RhcnQgaW4gRGVjZW1iZXIgMjAyNiAob3BlbmluZyBiYWxhbmNlIDMwIE5vdmVtYmVyKS4gUGljayBEZWNlbWJlciBv',
'ciBsYXRlciIsICLYp9mE2LXYsdmBIjogIklzc3VlcyIsICLZhdmE2K7YtSDYp9mE2LTZh9ixICjZg9mF2YrYp9iqKSI6ICJNb250aCBzdW1tYXJ5IChxdWFu',
'dGl0aWVzKSIsICLYp9mE2KjZitin2YYiOiAiTGluZSIsICLYp9mE2YXYtdix2YjZgSI6ICJJc3N1ZWQiLCAi2KfZhNix2LXZitivINin2YTYrdin2YTZiiI6',
'ICJDdXJyZW50IGJhbGFuY2UiLCAi2KfZhNit2KfZhNipINin2YTYrdin2YTZitipIjogIkN1cnJlbnQgc3RhdHVzIiwgItij2LXZhtin2YEg2LXZj9ix2YHY',
'qiDYrtmE2KfZhCDYp9mE2LTZh9ixINmI2LHYtdmK2K/Zh9inINin2YTYrdin2YTZiiDZhtin2YLYtSI6ICJJdGVtcyBpc3N1ZWQgdGhpcyBtb250aCB0aGF0',
'IGFyZSBub3cgbG93IiwgItin2YTYrdivINin2YTYo9iv2YbZiSI6ICJNaW5pbXVtIGxldmVsIiwgItin2YTZhdmE2KfYrdi42KkiOiAiSXNzdWUiLCAi2LnZ',
'h9ivINin2YTYo9iv2YjYp9iqINin2YTZhdmB2KrZiNit2Kkg2K3Yp9mE2YrZi9inIjogIlRvb2xzIGN1cnJlbnRseSBpbiBjdXN0b2R5IiwgItmF2YjYudiv',
'INin2YTYpdix2KzYp9i5IjogIlJldHVybiBkdWUiLCAi2KfZhNmF2LPYqtmE2YUiOiAiUmVjZWl2ZXIiLCAi2YbZiNi5INin2YTZiNix2YLYqSI6ICJSZXBv',
'cnQgdHlwZSIsICLYqti12YHZitipINio2KfZhNmF2YjZgti5IjogIkZpbHRlciBieSBsb2NhdGlvbiIsICLYrNix2K8g2KPYudmF2YkgKNmF2YYg2LrZitix',
'INmF2Kcg2YrYuNmH2LEg2LHYtdmK2K8g2KfZhNmG2LjYp9mFKSI6ICJCbGluZCBjb3VudCAoaGlkZSBzeXN0ZW0gYmFsYW5jZSkiLCAi2LfYqNin2LnYqSAv',
'INit2YHYuCBQREYiOiAiUHJpbnQgLyBzYXZlIGFzIFBERiIsICLYqtmG2LLZitmEIFdvcmQiOiAiRG93bmxvYWQgV29yZCIsICLYqtmG2LLZitmEIEV4Y2Vs',
'IChDU1YpIjogIkRvd25sb2FkIEV4Y2VsIChDU1YpIiwgItin2LPZhSDYp9mE2LTYsdmD2KkiOiAiQ29tcGFueSBuYW1lIiwgItin2LPZhSDYp9mE2KjYsdmG',
'2KfZhdisIjogIkFwcCBuYW1lIiwgItmE2YjYrNmIINin2YTYtNix2YPYqSI6ICJDb21wYW55IGxvZ28iLCAi2YTZhSDZitiq2YUg2LHZgdi5INmE2YjYrNmI',
'INio2LnYryI6ICJObyBsb2dvIHVwbG9hZGVkIHlldCIsICLYp9iu2KrZitin2LEg2LXZiNix2Kkg2KfZhNmE2YjYrNmIIjogIkNob29zZSBsb2dvIGltYWdl',
'IiwgItit2LDZgSDYp9mE2YTZiNis2YgiOiAiUmVtb3ZlIGxvZ28iLCAi2KjZiti42YfYsSDZgdmKINin2YTZgtin2KbZhdipINmI2YHZiiDYp9mE2KrZgtin',
'2LHZitixINin2YTZhdi32KjZiNi52Kkg2YjZhdmE2YEgV29yZCI6ICJTaG93biBpbiB0aGUgbWVudSwgcHJpbnRlZCByZXBvcnRzIGFuZCB0aGUgV29yZCBm',
'aWxlIiwgItiq2YUg2K3Zgdi4INin2YTZhNmI2KzZiCI6ICJMb2dvIHNhdmVkIiwgItmE2Kcg2YrZhdmD2YYg2KfZhNil2YTYutin2KE6INin2YTZg9mF2YrY',
'qSDYr9mKINin2KrYtdix2YHYqiDYqNi52K8g2YPYr9mHINmI2KfZhNix2LXZitivINmH2YrYqNmC2Ykg2KjYp9mE2LPYp9mE2KgiOiAiQ2Fubm90IGNhbmNl',
'bDogdGhpcyBxdWFudGl0eSB3YXMgdXNlZCBzaW5jZSwgYW5kIHRoZSBiYWxhbmNlIHdvdWxkIGdvIG5lZ2F0aXZlIn0pOwpPYmplY3QuYXNzaWduKEQseyLY',
'qtiu2LXZiti1INin2YTZiNin2KzZh9ipIjogIkN1c3RvbWl6ZSBpbnRlcmZhY2UiLCAi2KPZiiDYqti62YrZitixINio2YrYqti32KjZgiDZgdmI2LHZi9in',
'INmI2KjZitiq2K3Zgdi4INmF2Lkg2KXYudiv2KfYr9in2KrZgy4g2KfZhNi12YjYsSDYqNiq2KrYrdmB2Lgg2LnZhNmJINin2YTYrNmH2KfYsiDYr9mHINio',
'2LMuIjogIkNoYW5nZXMgYXBwbHkgaW5zdGFudGx5IGFuZCBhcmUgc2F2ZWQgd2l0aCB5b3VyIHNldHRpbmdzLiBQaG90b3MgYXJlIGtlcHQgb24gdGhpcyBk',
'ZXZpY2Ugb25seS4iLCAi2KfZhNmF2LjZh9ixIjogIkFwcGVhcmFuY2UiLCAi2KrZhNmC2KfYptmKIjogIkF1dG8iLCAi2YHYp9iq2K0iOiAiTGlnaHQiLCAi',
'2K/Yp9mD2YYiOiAiRGFyayIsICLZhdix2YrYrSI6ICJDb21mb3J0YWJsZSIsICLZhdi22LrZiNi3IjogIkNvbXBhY3QiLCAi2YTZiNmGINin2YTYqtmF2YrZ',
'itiyINmI2KfZhNij2LLYsdin2LEiOiAiQWNjZW50IGFuZCBidXR0b25zIGNvbG9yIiwgItmE2YjZhiDYp9mE2YXYrtiy2YYg2KfZhNij2YjZhCI6ICJXYXJl',
'aG91c2UgMSBjb2xvciIsICLZhNmI2YYg2KfZhNmF2K7YstmGINin2YTYqtin2YbZiiI6ICJXYXJlaG91c2UgMiBjb2xvciIsICLZhNmI2YYg2KfZhNmC2KfZ',
'itmF2Kkg2KfZhNis2KfZhtio2YrYqSI6ICJTaWRlYmFyIGNvbG9yIiwgItin2YTYo9mE2YjYp9mGINin2YTYo9i12YTZitipIjogIkRlZmF1bHQgY29sb3Jz',
'IiwgItit2KzZhSDYp9mE2K7YtyDZiNin2YTYudmG2KfYtdixIjogIkZvbnQgYW5kIGVsZW1lbnQgc2l6ZSIsICLYp9iz2KrYr9in2LHYqSDYp9mE2LLZiNin',
'2YrYpyI6ICJDb3JuZXIgcm91bmRuZXNzIiwgItin2YTYrtmE2YHZitipIjogIkJhY2tncm91bmQiLCAi2LHYs9mFINmF2KrYrdix2YMgKNi02YXYsyDYqti0',
'2LHZgiDZiNiq2LrYsdioKSI6ICJBbmltYXRlZCBzY2VuZSAoc3VucmlzZSBhbmQgc3Vuc2V0KSIsICLYtdmI2LEg2K3ZgtmK2YLZitipIjogIlJlYWwgcGhv',
'dG9zIiwgItio2K/ZiNmGINiu2YTZgdmK2KkiOiAiTm8gYmFja2dyb3VuZCIsICLYqti62LfZitipINin2YTYrtmE2YHZitipICjZhNmE2YjYttmI2K0pIjog',
'IkJhY2tncm91bmQgdmVpbCAoZm9yIGNsYXJpdHkpIiwgIti52KrYp9mF2Kkg2KfZhNmD2LHZiNiqIjogIkNhcmQgb3BhY2l0eSIsICLYtdio2KfYrSAoNSDi',
'gJMgOCkiOiAiTW9ybmluZyAoNSDigJMgOCkiLCAi2YbZh9in2LEgKDgg4oCTIDQ6MzApIjogIkRheSAoOCDigJMgNDozMCkiLCAi2LrYsdmI2KggKDQ6MzAg',
'4oCTIDcpIjogIlN1bnNldCAoNDozMCDigJMgNykiLCAi2YTZitmEICg3IOKAkyA1KSI6ICJOaWdodCAoNyDigJMgNSkiLCAi2YTYpyDYqtmI2KzYryDYtdmI',
'2LHYqSI6ICJObyBwaG90byIsICLYqti62YrZitixIjogIkNoYW5nZSIsICLYsdmB2Lkg2LXZiNix2KkiOiAiVXBsb2FkIHBob3RvIiwgItin2YTZgtin2YrZ',
'hdipINin2YTYrNin2YbYqNmK2KkiOiAiU2lkZWJhciIsICLYudmG2KfYtdixINmE2YjYrdipINin2YTYqtit2YPZhSI6ICJEYXNoYm9hcmQgd2lkZ2V0cyIs',
'ICLYo9ix2YLYp9mFINin2YTZhdmE2K7YtSDYp9mE2K7Zhdiz2KkiOiAiRml2ZSBzdW1tYXJ5IG51bWJlcnMiLCAi2LXYrdipINin2YTZhdiu2LLZiNmGICjY',
'p9mE2K7Ystin2YbYp9iqKSI6ICJTdG9jayBoZWFsdGggKHRhbmtzKSIsICLYrdin2YTYqSDYp9mE2KPYtdmG2KfZgSAo2KfZhNiv2KfYptix2KkpIjogIkl0',
'ZW0gc3RhdHVzIChkb251dCkiLCAi2KfZhNit2LHZg9ipINin2YTYtNmH2LHZitipIjogIk1vbnRobHkgbW92ZW1lbnQiLCAi2KrYudiv2YrZhCDYo9mKINmD',
'2YTZhdipINmB2Yog2KfZhNio2LHZhtin2YXYrCI6ICJFZGl0IGFueSB0ZXh0IGluIHRoZSBhcHAiLCAi2YjYtti5INiq2LnYr9mK2YQg2KfZhNmG2LXZiNi1',
'IjogIlRleHQgZWRpdCBtb2RlIiwgItmE2Kcg2KrZiNis2K8g2KrYudiv2YrZhNin2Kog2LnZhNmJINin2YTZhti12YjYtSI6ICJObyB0ZXh0IGVkaXRzIiwg',
'Itin2LPYqtix2KzYp9i5IjogIlJlc3RvcmUiLCAi2KXYudin2K/YqSDYttio2Lcg2YPZhCDYp9mE2KrYrti12YrYtSI6ICJSZXNldCBhbGwgY3VzdG9taXph',
'dGlvbiIsICLYp9i22LrYt9mKINiq2KfZhtmKINmE2YTYqtij2YPZitivIjogIlByZXNzIGFnYWluIHRvIGNvbmZpcm0iLCAi2K7ZhNmB2YrYqSDYp9mE2LTZ',
'hdizIjogIlN1biBiYWNrZ3JvdW5kIn0pOwpPYmplY3QuYXNzaWduKEQseyLYp9mE2YXYs9iq2K7Yr9mF2YjZhiDZiNin2YTYtdmE2KfYrdmK2KfYqiI6ICJV',
'c2VycyBhbmQgcGVybWlzc2lvbnMiLCAi2KrYs9is2YrZhCDYp9mE2K/YrtmI2YQiOiAiU2lnbiBpbiIsICLYp9mE2YXYs9iq2K7Yr9mFIjogIlVzZXIiLCAi',
'2KfZhNix2YLZhSDYp9mE2LPYsdmKIjogIlBJTiIsICLYr9iu2YjZhCI6ICJTaWduIGluIiwgItiq2LPYrNmK2YQg2K7YsdmI2KwiOiAiU2lnbiBvdXQiLCAi',
'2KrYutmK2YrYsSDYp9mE2LHZgtmFINin2YTYs9ix2YoiOiAiQ2hhbmdlIFBJTiIsICLZhdiv2YrYsSI6ICJBZG1pbiIsICLYo9mF2YrZhiDZhdiu2LLZhiI6',
'ICJTdG9yZWtlZXBlciIsICLZhdi02KfZh9iv2Kkg2YHZgti3IjogIlZpZXcgb25seSIsICLYp9mE2LXZhNin2K3ZitipIjogIlJvbGUiLCAi2KXYttin2YHY',
'qSI6ICJBZGQiLCAi2KXZhti02KfYoSDYrdiz2KfYqCDYp9mE2YXYr9mK2LEiOiAiQ3JlYXRlIGFkbWluIGFjY291bnQiLCAi2LHZgtmFINiz2LHZiiDYrNiv',
'2YrYryI6ICJOZXcgUElOIiwgItis2KfYsdmKINin2YTYqtit2YXZitmE4oCmIjogIkxvYWRpbmfigKYiLCAi2KfZhNix2YLZhSDYp9mE2LPYsdmKINi62YTY',
'tyI6ICJXcm9uZyBQSU4iLCAi2KPZhtiqIjogIllvdSIsICLYpdi62YTYp9mCIjogIkNsb3NlIiwgItil2YTYutin2KEiOiAiQ2FuY2VsIn0pOwpPYmplY3Qu',
'YXNzaWduKEQseyLYrNix2K8g2KfZhNi52K/YqSI6ICJUb29scyBpbnZlbnRvcnkiLCAi2KjYrdirINio2KfZhNmD2YjYryDYo9mIINin2YTYtdmG2YEg2KPZ',
'iCDYp9mE2YbZiNi5INij2Ygg2KfZhNmF2YjZgti5IjogIlNlYXJjaCBieSBjb2RlLCBpdGVtLCBtb2RlbCBvciBsb2NhdGlvbiIsICLYp9iz2KrZitix2KfY',
'ryDZgtin2KbZhdipIjogIkltcG9ydCBsaXN0IiwgIisg2LfZgtmFIC8g2YLYt9i52KkiOiAiKyBTZXQgLyBwaWVjZSIsICLYt9io2KfYudipINmF2YTYtdmC',
'2KfYqiBRUiI6ICJQcmludCBRUiBsYWJlbHMiLCAi2LfYqNin2LnYqSDZiNix2YLYqSDYp9mE2KzYsdivIjogIlByaW50IGNvdW50IHNoZWV0IiwgItmF2YTY',
'tdmC2KfYqiBRUiAoV29yZCkiOiAiUVIgbGFiZWxzIChXb3JkKSIsICLZiNix2YLYqSDYp9mE2KzYsdivIChXb3JkKSI6ICJDb3VudCBzaGVldCAoV29yZCki',
'LCAi2LfZgtmFIC8g2YjYrdiv2KkiOiAic2V0IC8gdW5pdCIsICLZgti32LnYqSI6ICJwaWVjZXMiLCAi2YHZiiDYp9mE2LnZh9iv2KkiOiAiaW4gY3VzdG9k',
'eSIsICLYp9mE2LfZgtmFIC8g2KfZhNmG2YjYuSI6ICJTZXQgLyBtb2RlbCIsICLYudiv2K8g2KfZhNmC2LfYuSI6ICJQaWVjZXMiLCAi2YXYqtin2K0iOiAi',
'QXZhaWxhYmxlIiwgItin2YTYqtmI2YHYsSI6ICJBdmFpbGFiaWxpdHkiLCAi2KrYs9mE2YrZhSDYudmH2K/YqSI6ICJIYW5kIG92ZXIiLCAi2KrYudiv2YrZ',
'hCI6ICJFZGl0IiwgItit2YHYuCDYtdmI2LHYqSBRUiI6ICJTYXZlIFFSIGltYWdlIiwgIti32KjYp9i52Kkg2KfZhNmF2YTYtdmCIjogIlByaW50IGxhYmVs',
'IiwgItit2LDZgSI6ICJEZWxldGUiLCAi2LnYr9ivINin2YTZgti32Lkg2YHZiiDYp9mE2LfZgtmFIjogIlBpZWNlcyBpbiBzZXQiLCAi2LnYr9ivINin2YTY',
'o9i32YLZhSDYp9mE2YXYqti32KfYqNmC2KkiOiAiSWRlbnRpY2FsIHNldHMiLCAi2YXYrdiq2YjZitin2Kog2KfZhNi32YLZhToiOiAiU2V0IGNvbnRlbnRz',
'OiIsICLYt9mC2YUgLyDZgti32LnYqSDYrNiv2YrYr9ipIjogIk5ldyBzZXQgLyBwaWVjZSIsICLYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK2YQgLyDYsdmC',
'2YUg2KfZhNi32YLZhSI6ICJUeXBlIC8gbW9kZWwgLyBzZXQgbm8uIiwgItmF2K3YqtmI2YrYp9iqINin2YTYt9mC2YUgKNin2YTZhdmC2KfYs9in2Kog2KPZ',
'iCDYp9mE2KjZhtmI2K8pIjogIlNldCBjb250ZW50cyAoc2l6ZXMgb3IgaXRlbXMpIiwgItin2LPYqtmK2LHYp9ivINmC2KfYptmF2Kkg2KfZhNi52K/YqSI6',
'ICJJbXBvcnQgdG9vbHMgbGlzdCIsICLYp9iu2KrZitin2LEg2YXZhNmBIENTViI6ICJDaG9vc2UgQ1NWIGZpbGUiLCAi2KrYrdmF2YrZhCDZhtmF2YjYsNis',
'INis2KfZh9iyIjogIkRvd25sb2FkIHRlbXBsYXRlIiwgItmF2LnYp9mK2YbYqSI6ICJQcmV2aWV3IiwgItin2LPYqtmK2LHYp9ivINin2YTYotmGIjogIklt',
'cG9ydCBub3ciLCAi2YXZhNi12YLYp9iqIFFSINmE2YTYudiv2KkiOiAiVG9vbCBRUiBsYWJlbHMiLCAi2YLYp9im2YXYqSDYp9mE2KzYsdivIjogIkludmVu',
'dG9yeSBsaXN0IiwgItin2YTYudiv2K8g2KfZhNmB2LnZhNmKIjogIkFjdHVhbCBjb3VudCIsICLZhdmE2KfYrdi42KfYqiDYp9mE2KzYsdivIjogIkNvdW50',
'IG5vdGVzIiwgItmE2Kcg2KrZiNis2K8g2LnYr9ipINio2LnYry4g2KfYs9iq2YjYsdiv2Yog2KfZhNmC2KfYptmF2Kkg2KPZiCDYo9i22YrZgdmKINi32YLZ',
'hSI6ICJObyB0b29scyB5ZXQuIEltcG9ydCBhIGxpc3Qgb3IgYWRkIGEgc2V0In0pOwpjb25zdCBBUj0nW1xcdTA2MjEtXFx1MDY1Ml0nLHJlPW5ldyBSZWdF',
'eHAoJyg/PCEnK0FSKycpKCcrT2JqZWN0LmtleXMoRCkuc29ydCgoYSxiKT0+Yi5sZW5ndGgtYS5sZW5ndGgpLm1hcChrPT5rLnJlcGxhY2UoL1suKis/XiR7',
'fSgpfFtcXVxcXS9nLCdcXCQmJykpLmpvaW4oJ3wnKSsnKSg/IScrQVIrJyknLCdnJyk7CmxldCBsYW5nPSdhcic7dHJ5e2xhbmc9bG9jYWxTdG9yYWdlLmdl',
'dEl0ZW0oJ2JiLWxhbmcnKXx8J2FyJ31jYXRjaChlKXt9CmNvbnN0IFQ9cz0+bGFuZz09PSdlbic/U3RyaW5nKHMpLnJlcGxhY2UocmUsbT0+RFttXSkucmVw',
'bGFjZSgv2IwvZywnLCcpLnJlcGxhY2UoL8KrL2csJyInKS5yZXBsYWNlKC/Cuy9nLCciJyk6czsKZnVuY3Rpb24gdHIobil7CiAgaWYobi5ub2RlVHlwZT09',
'PTMpe2NvbnN0IHQ9VChuLm5vZGVWYWx1ZSk7aWYodCE9PW4ubm9kZVZhbHVlKW4ubm9kZVZhbHVlPXQ7cmV0dXJufQogIGlmKG4ubm9kZVR5cGUhPT0xfHxu',
'LnRhZ05hbWU9PT0nU0NSSVBUJ3x8bi50YWdOYW1lPT09J1NUWUxFJ3x8bi50YWdOYW1lPT09J1RFWFRBUkVBJylyZXR1cm47CiAgZm9yKGNvbnN0IGEgb2Yg',
'WydwbGFjZWhvbGRlcicsJ3RpdGxlJywnYXJpYS1sYWJlbCddKWlmKG4uaGFzQXR0cmlidXRlKGEpKXtjb25zdCB2PW4uZ2V0QXR0cmlidXRlKGEpLHQ9VCh2',
'KTtpZih0IT09diluLnNldEF0dHJpYnV0ZShhLHQpfQogIG4uY2hpbGROb2Rlcy5mb3JFYWNoKHRyKTsKfQpjb25zdCBkaXI9KCk9Pntkb2N1bWVudC5kb2N1',
'bWVudEVsZW1lbnQuZGlyPWxhbmc9PT0nZW4nPydsdHInOidydGwnO2RvY3VtZW50LmRvY3VtZW50RWxlbWVudC5sYW5nPWxhbmd9OwpuZXcgTXV0YXRpb25P',
'YnNlcnZlcihsaXN0PT57aWYobGFuZyE9PSdlbicpcmV0dXJuO2Zvcihjb25zdCBtIG9mIGxpc3Qpe2lmKG0udHlwZT09PSdjaGFyYWN0ZXJEYXRhJyl0ciht',
'LnRhcmdldCk7ZWxzZSBtLmFkZGVkTm9kZXMuZm9yRWFjaCh0cil9fSkub2JzZXJ2ZShkb2N1bWVudC5ib2R5LHtjaGlsZExpc3Q6dHJ1ZSxzdWJ0cmVlOnRy',
'dWUsY2hhcmFjdGVyRGF0YTp0cnVlfSk7CndpbmRvdy5CQkw9e3Q6VCxnZXQgbGFuZygpe3JldHVybiBsYW5nfSx0b2dnbGUoKXtsYW5nPWxhbmc9PT0nZW4n',
'Pydhcic6J2VuJzt0cnl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oJ2JiLWxhbmcnLGxhbmcpfWNhdGNoKGUpe31kaXIoKX19OwpkaXIoKTsKfSkoKTsKPC9zY3Jp',
'cHQ+CjxzY3JpcHQ+CigoKT0+ewpjb25zdCAkPShzLHI9ZG9jdW1lbnQpPT5yLnF1ZXJ5U2VsZWN0b3IocyksJCQ9KHMscj1kb2N1bWVudCk9PlsuLi5yLnF1',
'ZXJ5U2VsZWN0b3JBbGwocyldOwpjb25zdCBlc2M9dj0+U3RyaW5nKHY/PycnKS5yZXBsYWNlKC9bJjw+IiddL2csYz0+KHsnJic6JyZhbXA7JywnPCc6JyZs',
'dDsnLCc+JzonJmd0OycsJyInOicmcXVvdDsnLCInIjonJiMzOTsnfVtjXSkpOwpjb25zdCBudW09dj0+TnVtYmVyKHYpfHwwLGZtdD12PT5udW0odikudG9M',
'b2NhbGVTdHJpbmcoJ2VuLVVTJyx7bWF4aW11bUZyYWN0aW9uRGlnaXRzOjJ9KTsKY29uc3QgQkFTRT1KU09OLnBhcnNlKCQoJyNiYXNlJykudGV4dENvbnRl',
'bnQpLEdTPXdpbmRvdy5nb29nbGU/LnNjcmlwdD8ucnVuLFdIPVsnQUJFU08nLCdBRVNPJ10sTEVBRD0yOwpjb25zdCBUWVBFUz17J0lzc3VlJzpbJ9i12LHZ',
'gScsLTFdLCdSZWNlaXB0JzpbJ9in2LPYqtmE2KfZhSDYqNi22KfYudipJywxXSwnU2hpcG1lbnQgUmVjZWlwdCc6WyfYp9iz2KrZhNin2YUg2LTYrdmG2Kkn',
'LDFdLCdUcmFuc2Zlcic6WyfYqtit2YjZitmEINio2YrZhiDYp9mE2YXYrtiy2YbZitmGJywwXSwnVHJhbnNmZXIgT3V0JzpbJ9iq2K3ZiNmK2YQg2LXYp9iv',
'2LEnLC0xXSwnVHJhbnNmZXIgSW4nOlsn2KrYrdmI2YrZhCDZiNin2LHYrycsMV0sJ1JldHVybiB0byBTdG9jayc6WyfYpdix2KzYp9i5INiz2YTZitmFINmE',
'2YTZhdiu2LLZhicsMV0sJ0RhbWFnZWQgUmV0dXJuJzpbJ9il2LHYrNin2Lkg2KrYp9mE2YEnLDBdLCdSZXR1cm4gZm9yIEluc3BlY3Rpb24nOlsn2KXYsdis',
'2KfYuSDZhNmE2YHYrdi1JywwXSwnUmVsZWFzZSBmcm9tIEluc3BlY3Rpb24nOlsn2K7YsdmI2Kwg2YXZhiDYp9mE2YHYrdi1JywxXSwnUmV0dXJuIGZvciBS',
'ZXBhaXInOlsn2KXYsdis2KfYuSDZhNmE2KXYtdmE2KfYrScsMF0sJ1JldHVybiBmcm9tIFJlcGFpcic6WyfYudmI2K/YqSDZhdmGINin2YTYpdi12YTYp9it',
'JywxXSwnRGFtYWdlZCBEaXNwb3NhbCc6WyfYpdi52K/Yp9mFIC8g2KrYr9mI2YrYsSDYqtin2YTZgScsMF0sJ1N0b2NrIEFkanVzdG1lbnQgKCspJzpbJ9iq',
'2LPZiNmK2Kkg2KzYsdivINio2KfZhNiy2YrYp9iv2KknLDFdLCdTdG9jayBBZGp1c3RtZW50ICgtKSc6WyfYqtiz2YjZitipINis2LHYryDYqNin2YTYudis',
'2LInLC0xXX07CmNvbnN0IHRuYW1lPXQ9PlRZUEVTW3RdPy5bMF18fFN0cmluZyh0Pz8nJykucmVwbGFjZSgvWzw+JiInXS9nLCcnKTsKY29uc3QgQ09ORFM9',
'WydOZXcgLyBVbnVzZWQnLCdVc2VkICYgV29ya2luZycsJ1VuZGVyIEluc3BlY3Rpb24nLCdVbmRlciBSZXBhaXInLCdEYW1hZ2VkJ107CmNvbnN0IHRvZGF5',
'PSgpPT57Y29uc3QgZD1uZXcgRGF0ZSgpO3JldHVybiBkLmdldEZ1bGxZZWFyKCkrJy0nK1N0cmluZyhkLmdldE1vbnRoKCkrMSkucGFkU3RhcnQoMiwnMCcp',
'KyctJytTdHJpbmcoZC5nZXREYXRlKCkpLnBhZFN0YXJ0KDIsJzAnKX07CmxldCBiYXNlSXRlbXM9QkFTRS5pdGVtcy5tYXAoKFtpZCxjb2RlLG5hbWUsdW5p',
'dCxudSxsb2NBLGxvY0IsbWluLG9wZW5BLG9wZW5CXSk9Pih7aWQsY29kZSxuYW1lLHVuaXQsbnUsbG9jQSxsb2NCLG1pbixvcGVuQSxvcGVuQn0pKTsKbGV0',
'IGJhc2VUeD1CQVNFLnR4Lm1hcCgodCxrKT0+KHsuLi50LGlkOidzaGVldCcrayxzaGVldDp0cnVlLGF0Omt9KSk7CmNvbnN0IHBhZDI9bj0+U3RyaW5nKG4p',
'LnBhZFN0YXJ0KDIsJzAnKSxsYXN0RGF5PSh5LG0pPT5uZXcgRGF0ZShEYXRlLlVUQyh5LG0sMCkpLmdldFVUQ0RhdGUoKTsKY29uc3QgT0QwPUJBU0Uub3Bl',
'bkRhdGV8fCcyMDI2LTExLTMwJzsKLy8gYW4gYXJjaGl2ZWQgbGluZSBkYXRlZCBhZnRlciB0aGUgb3BlbmluZyBjb3VudCBpcyBhIGRheS9tb250aCB0eXBv',
'IChlLmcuIDIwMjYtMTItMDggPSAxMiBBdWcpOiBzd2FwIHRoZW0gYmFjayB3aGVuIHRoYXQgZ2l2ZXMgYSB2YWxpZCBlYXJsaWVyIGRhdGUKY29uc3QgaGQ9',
'KGRhdGUsbW9udGgpPT57aWYoL15cZHs0fS1cZHsyfS1cZHsyfSQvLnRlc3QoZGF0ZSkpe2lmKGRhdGU+T0QwJiYrZGF0ZS5zbGljZSg4LDEwKTw9MTIpe2Nv',
'bnN0IHk9K2RhdGUuc2xpY2UoMCw0KSxzdz15KyctJytkYXRlLnNsaWNlKDgsMTApKyctJytkYXRlLnNsaWNlKDUsNyk7aWYoc3c8PU9EMCYmK3N3LnNsaWNl',
'KDUsNyk+PTEpcmV0dXJuIHN3fXJldHVybiBkYXRlfXJldHVybiBtb250aD4wJiZtb250aDw9MTI/JzIwMjYtJytwYWQyKG1vbnRoKTonJ307CmNvbnN0IGhk',
'eD1oPT57Y29uc3Qgbj1oZChoLmRhdGUsaC5tb250aCk7cmV0dXJuIHsuLi5oLGRhdGU6bixmaXg6biE9PWguZGF0ZSYmL15cZHs0fS1cZHsyfS1cZHsyfSQv',
'LnRlc3QoaC5kYXRlKT9oLmRhdGU6Jyd9fTsKbGV0IGhpc3Q9QkFTRS5oaXN0Lm1hcCgoW3doLG1vbnRoLGRhdGUsdHlwZSxpdGVtLHF0eSxzZXJpYWwsbG9j',
'LHJlZl0pPT4oey4uLmhkeCh7d2gsbW9udGgsZGF0ZX0pLHR5cGUsaXRlbSxxdHksc2VyaWFsLGxvYyxyZWYsaGlzdDp0cnVlfSkpOwpsZXQgZGI9bnVsbCxk',
'bD1udWxsLG9ubGluZT1mYWxzZSxyZWFkeT1mYWxzZSxmaXJzdD10cnVlLHZpZXc9J2Rhc2gnLGZpbHRlcj0nJyxzdHJlYW09bnVsbDsKY29uc3QgREVGQlJB',
'TkQ9e2NvbXBhbnk6J1RvdGFsRW5lcmdpZXMgLSBCZW5iYW4nLHRpdGxlOifZhdiu2KfYstmGINio2YbYqNin2YYnLGxvZ286Jyd9OwpsZXQgYnJhbmQ9ey4u',
'LkRFRkJSQU5EfSxkaXJ0eT1mYWxzZTsKY29uc3QgbG9nb09rPWw9Pi9eZGF0YTppbWFnZVwvcG5nO2Jhc2U2NCxbQS1aYS16MC05K1wvPV0rJC8udGVzdChs',
'fHwnJyk/bDonJzsKY29uc3Qgc2V0QnJhbmQ9ZD0+e2JyYW5kPXtjb21wYW55OmQ/LmNvbXBhbnl8fERFRkJSQU5ELmNvbXBhbnksdGl0bGU6ZD8udGl0bGV8',
'fERFRkJSQU5ELnRpdGxlLGxvZ286bG9nb09rKGQ/LmxvZ28pLHByZWZzOnR5cGVvZiBkPy5wcmVmcz09PSdzdHJpbmcnP2QucHJlZnM6JycsdXNlcnM6dHlw',
'ZW9mIGQ/LnVzZXJzPT09J3N0cmluZyc/ZC51c2VyczonJ307ZG9jdW1lbnQudGl0bGU9YnJhbmQudGl0bGU7d2luZG93Ll9fcHJlZnM9YnJhbmQucHJlZnM7',
'd2luZG93Ll9fdXNlcnM9YnJhbmQudXNlcnM7d2luZG93LkJCUCYmQkJQLmxvYWQoKTt3aW5kb3cuQkJVJiZCQlUubG9hZCgpfTsKbGV0IHBhc3REb2NzPVtd',
'LFBBU1Q9W10scGFzdFNoZWV0PVtdOwpsZXQgREVGTUlOPUJBU0UuZGVmbWluPz81LE9QRU49QkFTRS5vcGVuaW5nfHx7fSxleHRyYT17dHg6W10scGFydHM6',
'W10sdG9vbHM6W10sY3VzdDpbXSx0Y2F0OltdfSxJVEVNUz1bXSxCWT17fSxUWD1bXSxTVD17fTsKY29uc3QgdWk9e3E6Jycsc3RhdHVzOicnLHBhZ2U6MCx0',
'eFR5cGU6J0lzc3VlJyx0eEl0ZW06JycsdHhXaDonQUJFU08nLGhpc3RROicnLG1vbnRoOnRvZGF5KCkuc2xpY2UoMCw3KSxyZXBXaDonJyxjd2g6J0FCRVNP',
'JyxjdXI6bnVsbCxkb25lOnt9LHdobzonJyxscTonJyx0cTonJyx5ZWFyOnRvZGF5KCkuc2xpY2UoMCw0KSxwVHlwZTonaW52JyxwUGVyc29uOicnLHBBY3Rp',
'dmU6dHJ1ZSxwTW9udGg6dG9kYXkoKS5zbGljZSgwLDcpLHBXaDonJyxwTG9jOicnLGJsaW5kOmZhbHNlfTsKdHJ5e09iamVjdC5hc3NpZ24odWksSlNPTi5w',
'YXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItdWknKXx8J3t9JykpfWNhdGNoKGUpe30KY29uc3Qga2VlcD0oKT0+e3RyeXtsb2NhbFN0b3JhZ2Uuc2V0',
'SXRlbSgnYmItdWknLEpTT04uc3RyaW5naWZ5KHtjd2g6dWkuY3doLGRvbmU6dWkuZG9uZSx3aG86dWkud2hvfSkpfWNhdGNoKGUpe319OwoKLyogLS0tLS0t',
'LS0tLSBzdG9jayBydWxlcyAoc2FtZSBhcyB0aGUgd29ya2Jvb2spIC0tLS0tLS0tLS0gKi8KZnVuY3Rpb24gY29tcHV0ZSgpewogIGNvbnN0IG09bmV3IE1h',
'cChiYXNlSXRlbXMubWFwKGk9PltpLmlkLGldKSk7CiAgZm9yKGNvbnN0IHAgb2YgZXh0cmEucGFydHMpe2NvbnN0IGI9bS5nZXQocC5pZCl8fHtvcGVuQTow',
'LG9wZW5COjB9O20uc2V0KHAuaWQsey4uLmIsLi4ucH0pfQogIElURU1TPVsuLi5tLnZhbHVlcygpXTtCWT1PYmplY3QuZnJvbUVudHJpZXMoSVRFTVMubWFw',
'KGk9PltpLmlkLGldKSk7CiAgVFg9Wy4uLmJhc2VUeCwuLi5leHRyYS50eF0uc29ydCgoYSxiKT0+U3RyaW5nKGIuZGF0ZSkubG9jYWxlQ29tcGFyZShhLmRh',
'dGUpfHxiLmF0LWEuYXQpOwogIFBBU1Q9Wy4uLnBhc3RTaGVldCwuLi5wYXN0RG9jcy5mbGF0TWFwKGQ9PmQucm93cy5tYXAocj0+KHt3aDpyWzBdLGRhdGU6',
'clsxXSx0eXBlOnJbMl0saXRlbTpyWzNdLHF0eTpyWzRdLHJlZjpyWzVdLGxvYzpyWzZdLHNlcmlhbDpyWzddLGhpc3Q6dHJ1ZSxwYXN0OnRydWV9KSkpXTsK',
'ICBTVD17fTsKICBmb3IoY29uc3QgaSBvZiBJVEVNUylmb3IoY29uc3QgdyBvZiBXSClTVFtpLmlkKyd8Jyt3XT17YXY6bnVtKHc9PT0nQUJFU08nP2kub3Bl',
'bkE6aS5vcGVuQiksaW5zcDowLHJlcDowLGRhbTowfTsKICBmb3IoY29uc3QgaCBvZiBoaXN0KXtjb25zdCBzPVNUW2guaXRlbSsnfCcraC53aF07aWYocyYm',
'aC50eXBlPT09J0RhbWFnZWQgUmV0dXJuJylzLmRhbSs9aC5xdHl9CiAgZm9yKGNvbnN0IGsgaW4gT1BFTil7Y29uc3Qgcz1TVFtrXTtpZihzKVtzLmluc3As',
'cy5yZXAscy5kYW1dPU9QRU5ba119CiAgZm9yKGNvbnN0IHQgb2YgVFgpe2NvbnN0IHM9U1RbdC5pdGVtKyd8Jyt0LndoXTtpZighcyljb250aW51ZTtjb25z',
'dCBxPW51bSh0LnF0eSk7CiAgICBzLmF2Kz0oVFlQRVNbdC50eXBlXT8uWzFdfHwwKSpxOwogICAgaWYodC50eXBlPT09J1JldHVybiBmb3IgSW5zcGVjdGlv',
'bicpcy5pbnNwKz1xO2lmKHQudHlwZT09PSdSZWxlYXNlIGZyb20gSW5zcGVjdGlvbicpcy5pbnNwLT1xOwogICAgaWYodC50eXBlPT09J1JldHVybiBmb3Ig',
'UmVwYWlyJylzLnJlcCs9cTtpZih0LnR5cGU9PT0nUmV0dXJuIGZyb20gUmVwYWlyJylzLnJlcC09cTsKICAgIGlmKHQudHlwZT09PSdEYW1hZ2VkIFJldHVy',
'bicpcy5kYW0rPXE7aWYodC50eXBlPT09J0RhbWFnZWQgRGlzcG9zYWwnKXMuZGFtLT1xO30KfQpjb25zdCBhdj0oaWQsdyk9Pnc/U1RbaWQrJ3wnK3ddPy5h',
'dnx8MDphdihpZCwnQUJFU08nKSthdihpZCwnQUVTTycpOwpjb25zdCBtaW5PZj1pPT5pLm1pbj09bnVsbHx8aS5taW49PT0nJz9ERUZNSU46bnVtKGkubWlu',
'KTsKY29uc3Qgc3RhdHVzPShpLHcpPT57Y29uc3QgcT1hdihpLmlkLHcpO3JldHVybiBxPDA/J05FR0FUSVZFJzpxPT09MD8nWmVybyc6cTw9bWluT2YoaSk/',
'J0xvdyc6J09LJ307CmNvbnN0IFNOQU1FPXtORUdBVElWRTon2KjYp9mE2LPYp9mE2KgnLFplcm86J9ix2LXZitivINi12YHYsScsTG93OifZhdmG2K7Zgdi2',
'JyxPSzon2YXYqtmI2YHYsSd9LFNDTFM9e05FR0FUSVZFOidsb3cnLFplcm86J2xvdycsTG93Oid3YXJuJyxPSzonb2snfTsKY29uc3QgcGlsbD1zPT5gPHNw',
'YW4gY2xhc3M9InBpbGwgJHtTQ0xTW3NdfSI+JHtTTkFNRVtzXX08L3NwYW4+YDsKY29uc3QgbW92ZXM9KCk9PlsuLi5UWCwuLi5oaXN0LC4uLlBBU1RdOwpj',
'b25zdCBuZWVkU2lnbj10PT50LnR5cGU9PT0nSXNzdWUnfHx0LnR5cGU9PT0nVHJhbnNmZXIgT3V0JzsKZnVuY3Rpb24gY2hlY2sodCl7CiAgaWYoIUJZW3Qu',
'aXRlbV0pcmV0dXJuICfYsdmC2YUg2LXZhtmBINi62YrYsSDZhdi52LHZiNmBJzsKICBpZighV0guaW5jbHVkZXModC53aCkpcmV0dXJuICfYp9mE2YXYrtiy',
'2YYg2YbYp9mC2LUnOwogIGlmKCh0LnR5cGU9PT0nSXNzdWUnfHx0LnR5cGU9PT0nVHJhbnNmZXIgT3V0JykmJiF0LnJlZilyZXR1cm4gJ9ix2YLZhSDYp9mE',
'2KXYsNmGINmG2KfZgti1JzsKICBpZighdC5yZWN2KXJldHVybiAn2KfZhNmF2LPYqtmE2YUg2YbYp9mC2LUnO2lmKCF0LmhhbmQpcmV0dXJuICfYp9mE2YXZ',
'j9iz2YTZkNmR2YUg2YbYp9mC2LUnOwogIGlmKHQueHJlZil7Y29uc3Qgc3VtPWs9PlRYLmZpbHRlcih4PT54LnhyZWY9PT10LnhyZWYmJnguaXRlbT09PXQu',
'aXRlbSYmeC50eXBlPT09aykucmVkdWNlKChhLHgpPT5hK251bSh4LnF0eSksMCk7aWYoc3VtKCdUcmFuc2ZlciBPdXQnKSE9PXN1bSgnVHJhbnNmZXIgSW4n',
'KSlyZXR1cm4gJ9iq2K3ZiNmK2YQg2LrZitixINmF2KrZiNin2LLZhid9CiAgaWYobmVlZFNpZ24odCkmJighU3RyaW5nKHQud3NpZykuc3RhcnRzV2l0aCgn',
'WWVzJyl8fCFTdHJpbmcodC5lc2lnKS5zdGFydHNXaXRoKCdZZXMnKSkpcmV0dXJuICfYqNin2YbYqti42KfYsSDYp9mE2KrZiNmC2YrYuSc7CiAgcmV0dXJu',
'ICcnOwp9CgpmdW5jdGlvbiB0b2FzdCh0KXtjb25zdCBlPSQoJyN0b2FzdCcpO2UudGV4dENvbnRlbnQ9dDtlLmhpZGRlbj1mYWxzZTtjbGVhclRpbWVvdXQo',
'dG9hc3QudCk7dG9hc3QudD1zZXRUaW1lb3V0KCgpPT5lLmhpZGRlbj10cnVlLDQwMDApfQovKiAtLS0tLS0tLS0tIHN0b3JhZ2UgLS0tLS0tLS0tLSAqLwpj',
'b25zdCBwZXJzaXN0PSgpPT57dHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1kYXRhJyxKU09OLnN0cmluZ2lmeShleHRyYSkpO3JldHVybiB0cnVlfWNh',
'dGNoKGUpe3RvYXN0KCfZhdiz2KfYrdipINin2YTZhdiq2LXZgditINmF2YXYqtmE2KbYqdiMINin2YTYqti62YrZitixINmE2YUg2YrZj9it2YHYuCcpO3Jl',
'dHVybiBmYWxzZX19OwpsZXQgY2hhaW49UHJvbWlzZS5yZXNvbHZlKCk7CmNvbnN0IGNhbGw9KGZuLGFyZ3M9W10pPT5uZXcgUHJvbWlzZSgob2ssbm8pPT5n',
'b29nbGUuc2NyaXB0LnJ1bi53aXRoU3VjY2Vzc0hhbmRsZXIob2spLndpdGhGYWlsdXJlSGFuZGxlcihubylbZm5dKC4uLmFyZ3MpKTsKZnVuY3Rpb24gYXBw',
'bHkoZCl7c2V0QnJhbmQoZC5icmFuZCk7T1BFTj1kLm9wZW5pbmc7REVGTUlOPWQuZGVmbWluO2Jhc2VJdGVtcz1kLml0ZW1zO2Jhc2VUeD1bXTtPUEVOX0RB',
'VEU9ZC5vcGVuRGF0ZXx8T1BFTl9EQVRFO2hpc3Q9ZC5oaXN0Lm1hcChoPT4oey4uLmhkeChoKSxoaXN0OnRydWV9KSk7cGFzdFNoZWV0PShkLnBhc3R8fFtd',
'KS5tYXAoaD0+KHsuLi5oLGhpc3Q6dHJ1ZSxwYXN0OnRydWV9KSk7QkFTRS5wZW9wbGU9ZC5wZW9wbGU7ZXh0cmE9e3R4OmQudHgscGFydHM6W10sdG9vbHM6',
'ZC50b29scyxjdXN0OmQuY3VzdHx8W10sdGNhdDpkLnRjYXR8fFtdfTtjb21wdXRlKCl9CmNvbnN0IGZhaWw9ZT0+e3RvYXN0KCfZhNmFINmK2KrZhSDYp9mE',
'2K3Zgdi4INij2Ygg2KfZhNmC2LHYp9ih2Kk6ICcrU3RyaW5nKGU/Lm1lc3NhZ2V8fGUpLnNsaWNlKDAsMTUwKSk7cmV0dXJuIGZhbHNlfTsKZnVuY3Rpb24g',
'c2hlZXRPcChmbixhcmdzKXtpZih3aW5kb3cuQkJVJiYhKGZuPT09J3NhdmVCcmFuZCc/KEJCVS5jYW4oJ2FkbWluJyl8fEJCVS5zZWxmUGluKGFyZ3NbMF0/',
'LnVzZXJzKSk6QkJVLmNhbignd3JpdGUnKSkpe3RvYXN0KCfYtdmE2KfYrdmK2KrZgyDZhNinINiq2LPZhditINio2KfZhNiq2LnYr9mK2YQnKTtyZXR1cm4g',
'UHJvbWlzZS5yZXNvbHZlKGZhbHNlKX1jb25zdCBwPWNoYWluLnRoZW4oKCk9PmNhbGwoZm4sYXJncykpLnRoZW4oZD0+e2FwcGx5KGQpO3JldHVybiB0cnVl',
'fSxmYWlsKTtjaGFpbj1wLmNhdGNoKCgpPT57fSk7cmV0dXJuIHB9CmZ1bmN0aW9uIHdyaXRlKGNvbCxpZCxkb2MpewogIGlmKHdpbmRvdy5CQlUmJiFCQlUu',
'Y2FuKCd3cml0ZScpKXt0b2FzdCgn2LXZhNin2K3Zitiq2YMg2YTYpyDYqtiz2YXYrSDYqNin2YTYqti52K/ZitmEJyk7cmV0dXJuIFByb21pc2UucmVzb2x2',
'ZShmYWxzZSl9CiAgaWYoR1Mpe2lmKGNvbD09PSd0Y2F0JylyZXR1cm4gZG9jPT09bnVsbD9zaGVldE9wKCdkZWxldGVUY2F0JyxbaWRdKTpzaGVldE9wKCdz',
'YXZlVGNhdCcsW1t7Li4uZG9jLGlkfV1dKTtpZihjb2w9PT0nY3VzdCcpcmV0dXJuIGRvYz09PW51bGw/c2hlZXRPcCgnZGVsZXRlQ3VzdCcsW2lkXSk6c2hl',
'ZXRPcCgnc2F2ZUN1c3QnLFt7Li4uZG9jLGlkfV0pO2lmKGNvbD09PSd0eCcpcmV0dXJuIGRvYz09PW51bGw/c2hlZXRPcCgnZGVsZXRlVHgnLFtbaWRdXSk6',
'c2hlZXRPcCgnc2F2ZVR4JyxbW3suLi5kb2MsaWR9XV0pO3JldHVybiBzaGVldE9wKGNvbD09PSdwYXJ0cyc/J3NhdmVJdGVtJzonc2F2ZVRvb2wnLFt7Li4u',
'ZG9jLGlkfV0pfQogIGlmKCFvbmxpbmUpe2NvbnN0IGE9ZXh0cmFbY29sXSxrPWEuZmluZEluZGV4KHg9PnguaWQ9PT1pZCk7aWYoZG9jPT09bnVsbCl7aWYo',
'az49MClhLnNwbGljZShrLDEpfWVsc2UgazwwP2EucHVzaCh7Li4uZG9jLGlkfSk6YVtrXT17Li4uZG9jLGlkfTtjb25zdCBvaz1wZXJzaXN0KCk7Y29tcHV0',
'ZSgpO3JldHVybiBQcm9taXNlLnJlc29sdmUob2spfQogIGNvbnN0IHA9Y2hhaW4udGhlbigoKT0+e2NvbnN0IHI9ZGIuZG9jKChjb2w9PT0nY3VzdCc/J2N1',
'c3RvZHknOmNvbCkrJy8nK2lkKTtpZihkb2M9PT1udWxsKXJldHVybiByLmRlbGV0ZSgpO2NvbnN0IGM9ey4uLmRvY307ZGVsZXRlIGMuaWQ7cmV0dXJuIHIu',
'c2V0KGMpfSkudGhlbigoKT0+e2NvbnN0IGE9ZXh0cmFbY29sXSxrPWEuZmluZEluZGV4KHg9PnguaWQ9PT1pZCk7aWYoZG9jPT09bnVsbCl7aWYoaz49MClh',
'LnNwbGljZShrLDEpfWVsc2UgazwwP2EucHVzaCh7Li4uZG9jLGlkfSk6YVtrXT17Li4uZG9jLGlkfTtjb21wdXRlKCk7cmV0dXJuIHRydWV9LGU9Pnt0b2Fz',
'dChlLmNvZGU9PT0ncXVvdGFfZXhjZWVkZWQnPyfZgtin2LnYr9ipINin2YTYqNmK2KfZhtin2Kog2KfZhdiq2YTYo9iqJzon2KfZhNit2YHYuCDZhNmFINmK',
'2KrZhS4g2KrYo9mD2K8g2YXZhiDYp9mE2KfYqti12KfZhCDZiNmF2YYg2LXZhNin2K3ZitipINin2YTYqti52K/ZitmEJyk7cmV0dXJuIGZhbHNlfSk7CiAg',
'Y2hhaW49cDtyZXR1cm4gcDsKfQpjb25zdCB1aWQ9cD0+cCtEYXRlLm5vdygpLnRvU3RyaW5nKDM2KStNYXRoLnJhbmRvbSgpLnRvU3RyaW5nKDM2KS5zbGlj',
'ZSgyLDYpOwpjb25zdCBmdWxsPXQ9Pih7ZGF0ZTp0b2RheSgpLHltOih0LmRhdGV8fHRvZGF5KCkpLnNsaWNlKDAsNyksc2VyaWFsOicnLGxvYzonJyx4cmVm',
'OicnLG5vdGVzOicnLGNvbmQ6JycscmVmOicnLHJlY3Y6JycsaGFuZDonJyx3c2lnOidObyAtINmE2KcnLGVzaWc6J05vIC0g2YTYpycsYnk6KHdpbmRvdy5C',
'QlUmJkJCVS51c2VyKCk/Lm5hbWUpfHwnJywuLi50LGF0OkRhdGUubm93KCl9KTsKY29uc3QgYWRkVHg9dD0+d3JpdGUoJ3R4Jyx1aWQoJ3QnKSxmdWxsKHQp',
'KTsKCmZ1bmN0aW9uIHJlZnJlc2goKXtjb25zdCBwPWNoYWluLnRoZW4oKCk9PmNhbGwoJ2dldERhdGEnKSkudGhlbihkPT57YXBwbHkoZCk7cmVhZHk9dHJ1',
'ZTtjaGFuZ2VkKCl9LGZhaWwpO2NoYWluPXAuY2F0Y2goKCk9Pnt9KTtyZXR1cm4gcH0KYXN5bmMgZnVuY3Rpb24gYm9vdCgpewogIGlmKEdTKXtvbmxpbmU9',
'dHJ1ZTtyZWFkeT1mYWxzZTtyZW5kZXIoKTthd2FpdCByZWZyZXNoKCk7c2V0SW50ZXJ2YWwoKCk9PntpZighZG9jdW1lbnQuaGlkZGVuJiYhJCgnI2RsZycp',
'Lm9wZW4pcmVmcmVzaCgpfSw2MDAwMCk7cmV0dXJufQogIHRyeXtpZih3aW5kb3cuY2xhdWRlKXtkYj1hd2FpdCBjbGF1ZGUudXNlKCdkYicpO2RsPWF3YWl0',
'IGNsYXVkZS51c2UoJ2Rvd25sb2FkcycpfX1jYXRjaChlKXt9CiAgaWYoIWRiKXt0cnl7cGFzdERvY3M9SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRl',
'bSgnYmItcGFzdCcpfHwnW10nKX1jYXRjaChlKXt9dHJ5e3NldEJyYW5kKEpTT04ucGFyc2UobG9jYWxTdG9yYWdlLmdldEl0ZW0oJ2JiLWJyYW5kJykpKX1j',
'YXRjaChlKXt9dHJ5e09iamVjdC5hc3NpZ24oZXh0cmEsSlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItZGF0YScpfHwne30nKSl9Y2F0Y2go',
'ZSl7fWNvbXB1dGUoKTtyZWFkeT10cnVlO3JlbmRlcih0cnVlKTtyZXR1cm59CiAgb25saW5lPXRydWU7Y29tcHV0ZSgpO3JlbmRlcigpOwogIGRiLmRvYygn',
'c2V0dGluZ3MvYnJhbmQnKS5vblNuYXBzaG90KGQ9PntzZXRCcmFuZChkLmRhdGEoKSk7Y2hhbmdlZCgpfSwoKT0+e30pOwogIGNvbnN0IGdvdD17fTsKICBj',
'b25zdCBtb250aHM9W107Zm9yKGxldCBkPW5ldyBEYXRlKDIwMjYsMTEsMSk7ZDw9bmV3IERhdGUoKTtkLnNldE1vbnRoKGQuZ2V0TW9udGgoKSsxKSltb250',
'aHMucHVzaChkLmdldEZ1bGxZZWFyKCkrJy0nK1N0cmluZyhkLmdldE1vbnRoKCkrMSkucGFkU3RhcnQoMiwnMCcpKTsKICBpZighbW9udGhzLmxlbmd0aClt',
'b250aHMucHVzaCgnMjAyNi0xMicpOwogIGNvbnN0IG5lZWQ9bW9udGhzLmxlbmd0aCs1LGZhaWw9KCk9PnRvYXN0KCfYqti52LDYsSDZgtix2KfYodipINin',
'2YTYqNmK2KfZhtin2KouINin2YTYo9ix2LXYr9ipINin2YTZhdi52LHZiNi22Kkg2YLYryDZhNinINiq2YPZiNmGINmF2K3Yr9ir2KknKTsKICBjb25zdCBk',
'b25lPWs9Pntnb3Rba109MTtjb21wdXRlKCk7cmVhZHk9T2JqZWN0LmtleXMoZ290KS5sZW5ndGg9PT1uZWVkO2NoYW5nZWQoKX07CiAgZGIuY29sbGVjdGlv',
'bignY3VzdG9keScpLmxpbWl0KDEwMDApLm9uU25hcHNob3QocT0+e2V4dHJhLmN1c3Q9cS5kb2NzLm1hcChkPT4oey4uLmQuZGF0YSgpLGlkOmQuaWR9KSk7',
'ZG9uZSgnY3VzdG9keScpfSxmYWlsKTsKICBkYi5jb2xsZWN0aW9uKCdwYXN0JykubGltaXQoMzAwKS5vblNuYXBzaG90KHE9PntwYXN0RG9jcz1xLmRvY3Mu',
'bWFwKGQ9Pih7Li4uZC5kYXRhKCksaWQ6ZC5pZH0pKTtkb25lKCdwYXN0Jyl9LGZhaWwpOwogIGZvcihjb25zdCBjb2wgb2YgWydwYXJ0cycsJ3Rvb2xzJywn',
'dGNhdCddKWRiLmNvbGxlY3Rpb24oY29sKS5saW1pdCgxMDAwKS5vblNuYXBzaG90KHE9PntleHRyYVtjb2xdPXEuZG9jcy5tYXAoZD0+KHsuLi5kLmRhdGEo',
'KSxpZDpkLmlkfSkpO2RvbmUoY29sKX0sZmFpbCk7CiAgZm9yKGNvbnN0IHltIG9mIG1vbnRocylkYi5jb2xsZWN0aW9uKCd0eCcpLndoZXJlKCd5bScsJz09',
'Jyx5bSkubGltaXQoMTAwMCkub25TbmFwc2hvdChxPT57ZXh0cmEudHg9ZXh0cmEudHguZmlsdGVyKHQ9PnQueW0hPT15bSkuY29uY2F0KHEuZG9jcy5tYXAo',
'ZD0+KHsuLi5kLmRhdGEoKSxpZDpkLmlkfSkpKTtpZihxLnNpemU+PTEwMDApdG9hc3QoJ9iq2KzYp9mI2LLYqiAxMDAwINit2LHZg9ipINmB2Yog2LTZh9ix',
'ICcreW0rJ9iMINin2YTYo9ix2LXYr9ipINmC2K8g2KrZg9mI2YYg2YbYp9mC2LXYqScpO2RvbmUoeW0pfSxmYWlsKTsKICBzZXRUaW1lb3V0KCgpPT57aWYo',
'IXJlYWR5KXRvYXN0KCfZhNmFINmG2LXZhCDZhNmC2KfYudiv2Kkg2KfZhNio2YrYp9mG2KfYqiDYqNi52K8nKX0sMTAwMDApOwp9CmZ1bmN0aW9uIGNoYW5n',
'ZWQoKXsKICBpZighcmVhZHkpcmV0dXJuO2NvbnN0IGE9ZG9jdW1lbnQuYWN0aXZlRWxlbWVudDsKICBpZigkKCcjdmlldycpLmNvbnRhaW5zKGEpJiYvSU5Q',
'VVR8U0VMRUNUfFRFWFRBUkVBLy50ZXN0KGEudGFnTmFtZSkpe2EuYWRkRXZlbnRMaXN0ZW5lcignYmx1cicsKCk9PnNldFRpbWVvdXQoY2hhbmdlZCwyMDAp',
'LHtvbmNlOnRydWV9KTtyZXR1cm59CiAgaWYoZGlydHkmJlsnbW92ZScsJ3Rvb2xzJywnY291bnQnLCdzZXR0aW5ncyddLmluY2x1ZGVzKHZpZXcpKXtpZih2',
'aWV3PT09J21vdmUnKWhpbnQoKTtyZXR1cm59CiAgcmVuZGVyKGZpcnN0KTtmaXJzdD1mYWxzZTsKfQoKLyogLS0tLS0tLS0tLSBuYXZpZ2F0aW9uIC0tLS0t',
'LS0tLS0gKi8KY29uc3QgSUNPTj17dGNhdDonTTQgNGg2djZINHpNMTQgNGg2djZoLTZ6TTQgMTRoNnY2SDR6TTE0IDE0aDJ2MmgtMnpNMTggMThoMnYyaC0y',
'ek0xNCAxOGgydjJoLTJ6TTE4IDE0aDJ2MmgtMnonLGN1c3Q6J005IDNoNmwxIDJoM3YxNkg1VjVoM3pNOCAxMWg4TTggMTVoOCcscHJpbnQ6J003IDhWM2gx',
'MHY1TTcgMTdINHYtN2gxNnY3aC0zTTcgMTRoMTB2N0g3eicsc2V0dGluZ3M6J000IDdoMTBNMTggN2gyTTQgMTdoMk0xMCAxN2gxME0xNCA1djRNOCAxNXY0',
'JyxkYXNoOidNNCAxM2g2VjRINHpNMTQgMjBoNnYtOWgtNnpNNCAyMGg2di00SDR6TTE0IDhoNlY0aC02eicsaXRlbXM6J00zIDhsOS01IDkgNXY4bC05IDUt',
'OS01ek0zIDhsOSA1IDktNU0xMiAxM3Y4Jyxjb3VudDonTTQgOFY0aDRNMTYgNGg0djRNMjAgMTZ2NGgtNE04IDIwSDR2LTRNNyAxMmgxMCcsbW92ZTonTTcg',
'N2gxM00xNiAzbDQgNC00IDRNMTcgMTdINE04IDEzbC00IDQgNCA0JyxsYWJlbHM6J000IDRoNnY2SDR6TTE0IDRoNnY2aC02ek00IDE0aDZ2Nkg0ek0xNCAx',
'NGgydjJoLTJ6TTE4IDE4aDJ2MmgtMnonLGxvZzonTTggNmgxMk04IDEyaDEyTTggMThoMTJNNCA2aC4wMU00IDEyaC4wMU00IDE4aC4wMScscmVwOidNNCAy',
'MFY0TTQgMjBoMTZNOCAxNnYtNU0xMyAxNlY3TTE4IDE2di04JyxzdG9jazonTTEyIDNsOCAzdjZjMCA1LTQgOC04IDktNC0xLTgtNC04LTlWNnonLHRvb2xz',
'OidNMTQgNmE0IDQgMCAwIDAtNSA1bC01IDUgNCA0IDUtNWE0IDQgMCAwIDAgNS01bC0zIDMtMy0zeid9Owpjb25zdCBQQUdFUz1bWydkYXNoJywn2YTZiNit',
'2Kkg2KfZhNiq2K3Zg9mFJ10sWydpdGVtcycsJ9in2YTYo9i12YbYp9mBJ10sWydtb3ZlJywn2K3YsdmD2Kkg2KzYr9mK2K/YqSddLFsnY291bnQnLCfZhdiz',
'2K0g2YjYrNix2K8gUVInXSxbJ3N0b2NrJywn2K3Yp9mE2Kkg2KfZhNmF2K7YstmI2YYnXSxbJ2JhbCcsJ9in2YTYo9ix2LXYr9ipJ10sWydsb2cnLCfYp9mE',
'2LPYrNmEJ10sWydyZXAnLCfYqtmC2LHZitixINin2YTYp9iz2KrZh9mE2KfZgyddLFsndG9vbHMnLCfYudmH2K/YqSDYp9mE2KPYr9mI2KfYqiddLFsndGNh',
'dCcsJ9is2LHYryDYp9mE2LnYr9ipJ10sWydjdXN0Jywn2LPZhtiv2KfYqiDYp9mE2LnZh9iv2KknXSxbJ2xhYmVscycsJ9mF2YTYtdmC2KfYqiBRUiddLFsn',
'cHJpbnQnLCfYt9io2KfYudipINmIV29yZCddLFsnc2V0dGluZ3MnLCfYp9mE2KXYudiv2KfYr9in2KonXV07CmZ1bmN0aW9uIHJlbmRlcihhbmltYXRlKXsK',
'ICAkKCcjbmF2JykuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJsb2dvIj4ke2JyYW5kLmxvZ28/YDxpbWcgc3JjPSIke2JyYW5kLmxvZ299IiBhbHQ9IiI+YDpg',
'PGk+JHtlc2MoYnJhbmQudGl0bGUudHJpbSgpWzBdfHwn2YUnKX08L2k+YH08c3Bhbj4ke2VzYyhicmFuZC50aXRsZSl9PC9zcGFuPjwvZGl2PmArKHdpbmRv',
'dy5CQlA/QkJQLnBhZ2VzKFBBR0VTKTpQQUdFUykubWFwKChbayx0XSk9PmA8YnV0dG9uIGRhdGEtZ289IiR7a30iICR7az09PXZpZXc/J2FyaWEtY3VycmVu',
'dD0icGFnZSInOicnfT48c3ZnIHZpZXdCb3g9IjAgMCAyNCAyNCI+PHBhdGggZD0iJHtJQ09OW2tdfSIvPjwvc3ZnPiR7dH08L2J1dHRvbj5gKS5qb2luKCcn',
'KStgJHt3aW5kb3cuQkJVP0JCVS5uYXZIdG1sKCk6Jyd9PGJ1dHRvbiBkYXRhLXNreT0iMSI+PHN2ZyB2aWV3Qm94PSIwIDAgMjQgMjQiPjxjaXJjbGUgY3g9',
'IjEyIiBjeT0iMTIiIHI9IjQiLz48cGF0aCBkPSJNMTIgMnYyTTEyIDIwdjJNNC45IDQuOWwxLjQgMS40TTE3LjcgMTcuN2wxLjQgMS40TTIgMTJoMk0yMCAx',
'MmgyTTQuOSAxOS4xbDEuNC0xLjRNMTcuNyA2LjNsMS40LTEuNCIvPjwvc3ZnPtiu2YTZgdmK2Kkg2KfZhNi02YXYszwvYnV0dG9uPjxidXR0b24gZGF0YS1s',
'YW5nPSIxIj48c3ZnIHZpZXdCb3g9IjAgMCAyNCAyNCI+PHBhdGggZD0iTTEyIDNhOSA5IDAgMSAwIDAgMTggOSA5IDAgMCAwIDAtMThNMyAxMmgxOE0xMiAz',
'YzMgMyAzIDE1IDAgMThNMTIgM2MtMyAzLTMgMTUgMCAxOCIvPjwvc3ZnPiR7QkJMLmxhbmc9PT0nZW4nPydcdTA2MzlcdTA2MzFcdTA2MjhcdTA2NGEnOidF',
'bmdsaXNoJ308L2J1dHRvbj48ZGl2IGNsYXNzPSJzdGF0dXMiPjxzcGFuIGNsYXNzPSJkb3QiPjwvc3Bhbj4ke0dTPyfZhdiq2LXZhCDYqNin2YTYtNmK2Kon',
'Om9ubGluZT8n2YXYqti12YTYjCDYp9mE2K3YsdmD2KfYqiDZhdit2YHZiNi42KknOifZhtiz2K7YqSDYudmE2Ykg2YfYsNinINin2YTYrNmH2KfYsid9PC9k',
'aXY+YDsKICBjb25zdCB2PSQoJyN2aWV3Jyk7di5jbGFzc05hbWU9YW5pbWF0ZT8nYW5pbSc6Jyc7CiAgaWYoIXJlYWR5KXt2LmlubmVySFRNTD0nPGRpdiBj',
'bGFzcz0iY2FyZCI+2KzYp9ix2Yog2KrYrdmF2YrZhCDYp9mE2K3YsdmD2KfYquKApjwvZGl2Pic7cmV0dXJufQogIHYuaW5uZXJIVE1MPWA8aGVhZGVyPjxo',
'MT4ke1BBR0VTLmZpbmQocD0+cFswXT09PXZpZXcpWzFdfTwvaDE+PHNwYW4gY2xhc3M9Im11dCI+JHtlc2MoYnJhbmQuY29tcGFueSl9IMK3ICR7bmV3IERh',
'dGUoKS50b0xvY2FsZURhdGVTdHJpbmcoQkJMLmxhbmc9PT0nZW4nPydlbi1HQic6J2FyLUVHJyx7d2Vla2RheTonbG9uZycsZGF5OidudW1lcmljJyxtb250',
'aDonbG9uZyd9KX08L3NwYW4+PC9oZWFkZXI+YCtWSUVXU1t2aWV3XSgpOwogIEFGVEVSW3ZpZXddPy4oYW5pbWF0ZSk7Cn0KZnVuY3Rpb24gZ28oayl7aWYo',
'ayE9PSd0b29scycpdWkudHByZT1udWxsO2lmKHdpbmRvdy5CQlUmJiFCQlUucGFnZShrKSlrPSdkYXNoJztkaXJ0eT1mYWxzZTtzdG9wQ2FtKCk7dmlldz1r',
'O3VpLmN1cj1udWxsO3VpLnBhZ2U9MDtyZW5kZXIodHJ1ZSk7c2Nyb2xsVG8oMCwwKX0KY29uc3QgVklFV1M9e30sQUZURVI9e307CmNvbnN0IHRhYmxlPSho',
'ZWFkcyxyb3dzLGVtcHR5KT0+YDxkaXYgY2xhc3M9InNjcm9sbCI+PHRhYmxlPjx0aGVhZD48dHI+JHtoZWFkcy5tYXAoaD0+YDx0aD4ke2h9PC90aD5gKS5q',
'b2luKCcnKX08L3RyPjwvdGhlYWQ+PHRib2R5PiR7cm93c3x8YDx0cj48dGQgY29sc3Bhbj0iJHtoZWFkcy5sZW5ndGh9Ij4ke2VtcHR5fHwn2YTYpyDYqtmI',
'2KzYryDYqNmK2KfZhtin2KonfTwvdGQ+PC90cj5gfTwvdGJvZHk+PC90YWJsZT48L2Rpdj5gOwpjb25zdCB3aFNlbD0oaWQsc2VsLGFsbCk9PmA8c2VsZWN0',
'IGlkPSIke2lkfSIgbmFtZT0iJHtpZH0iPiR7YWxsPyc8b3B0aW9uIHZhbHVlPSIiPtin2YTZhdiu2LLZhtmK2YY8L29wdGlvbj4nOicnfSR7V0gubWFwKHc9',
'PmA8b3B0aW9uICR7c2VsPT09dz8nc2VsZWN0ZWQnOicnfT4ke3d9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+YDsKY29uc3QgaXRlbUxpbms9aWQ9',
'PmA8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtaXRlbT0iJHtlc2MoaWQpfSIgZGlyPSJsdHIiPiR7ZXNjKEJZW2lkXT8uY29kZXx8aWQpfTwvYnV0dG9uPmA7',
'CgovKiAtLS0tLS0tLS0tIGRhc2hib2FyZCAtLS0tLS0tLS0tICovCmZ1bmN0aW9uIHRhbmsodyxuKXsKICBjb25zdCBpblN0b2NrPUlURU1TLmZpbHRlcihp',
'PT5hdihpLmlkLHcpPm1pbk9mKGkpKS5sZW5ndGgscD1JVEVNUy5sZW5ndGg/aW5TdG9jay9JVEVNUy5sZW5ndGg6MCx5PTEzMC1wKjEyMCx1bml0cz1JVEVN',
'Uy5yZWR1Y2UoKHMsaSk9PnMrYXYoaS5pZCx3KSwwKTsKICBsZXQgZD0nTTAgMCc7Zm9yKGxldCB4PTA7eDwyODA7eCs9NDApZCs9J3ExMCAtNyAyMCAwdDIw',
'IDAnO2QrPSdWMTQwSDBaJzsKICByZXR1cm4gYDxidXR0b24gY2xhc3M9InRhbmsgJHtmaWx0ZXI9PT13PydzZWwnOicnfSIgZGF0YS1maWx0ZXI9IiR7d30i',
'IGFyaWEtcHJlc3NlZD0iJHtmaWx0ZXI9PT13fSI+PHN2ZyB2aWV3Qm94PSIwIDAgMTYwIDE0MCIgYXJpYS1oaWRkZW49InRydWUiPjxkZWZzPjxjbGlwUGF0',
'aCBpZD0iYyR7bn0iPjxyZWN0IHg9IjE1IiB5PSIxMCIgd2lkdGg9IjEzMCIgaGVpZ2h0PSIxMjAiIHJ4PSIxMiIvPjwvY2xpcFBhdGg+PC9kZWZzPjxyZWN0',
'IHg9IjE1IiB5PSIxMCIgd2lkdGg9IjEzMCIgaGVpZ2h0PSIxMjAiIHJ4PSIxMiIgZmlsbD0idmFyKC0tc29mdCkiLz48ZyBjbGlwLXBhdGg9InVybCgjYyR7',
'bn0pIj48ZyBjbGFzcz0iZmlsbCI+PGcgdHJhbnNmb3JtPSJ0cmFuc2xhdGUoMCAke3l9KSI+PHBhdGggY2xhc3M9IndhdmUiIGQ9IiR7ZH0iIGZpbGw9InZh',
'cigtLXcke259KSIvPjwvZz48L2c+PC9nPjxyZWN0IHg9IjE1IiB5PSIxMCIgd2lkdGg9IjEzMCIgaGVpZ2h0PSIxMjAiIHJ4PSIxMiIgZmlsbD0ibm9uZSIg',
'c3Ryb2tlPSJ2YXIoLS1saW5lKSIgc3Ryb2tlLXdpZHRoPSIzIi8+PHRleHQgeD0iODAiIHk9Ijc4IiB0ZXh0LWFuY2hvcj0ibWlkZGxlIiBmb250LXNpemU9',
'IjI4IiBmb250LXdlaWdodD0iOTAwIiBmaWxsPSJ2YXIoLS1mZykiIHN0cm9rZT0idmFyKC0tY2FyZCkiIHN0cm9rZS13aWR0aD0iNCIgc3R5bGU9InBhaW50',
'LW9yZGVyOnN0cm9rZSI+JHtNYXRoLnJvdW5kKHAqMTAwKX0lPC90ZXh0Pjwvc3ZnPjxkaXY+PGI+2YXYrtiy2YYgJHt3fTwvYj48L2Rpdj48ZGl2IGNsYXNz',
'PSJtdXQiPiR7Zm10KHVuaXRzKX0g2YjYrdiv2KkgwrcgJHtpblN0b2NrfSDYtdmG2YEg2YHZiNmCINin2YTYrdivPC9kaXY+PC9idXR0b24+YDsKfQpjb25z',
'dCBoYmFycz0ocm93cyxjb2xvcik9Pntjb25zdCBteD1NYXRoLm1heCgxLC4uLnJvd3MubWFwKHI9PnJbMV0pKTtyZXR1cm4gcm93cy5tYXAoKFtuLHYsaWRd',
'KT0+YDxkaXYgY2xhc3M9ImJyb3ciIHN0eWxlPSJncmlkLXRlbXBsYXRlLWNvbHVtbnM6bWlubWF4KDAsMTcwcHgpIG1pbm1heCgwLDFmcikiPjxzcGFuIHRp',
'dGxlPSIke2VzYyhuKX0iIGRpcj0iYXV0byI+JHtlc2Mobil9PC9zcGFuPjxkaXYgY2xhc3M9ImJhcnMiPjxkaXYgc3R5bGU9ImhlaWdodDoxNHB4Ij48c3Bh',
'biBjbGFzcz0iYmFyIiBzdHlsZT0id2lkdGg6JHt2L214KjgyfSU7YmFja2dyb3VuZDoke2NvbG9yfSI+PC9zcGFuPiR7Zm10KHYpfTwvZGl2PjwvZGl2Pjwv',
'ZGl2PmApLmpvaW4oJycpfHwnPHAgY2xhc3M9Im11dCI+2YTYpyDYqtmI2KzYryDYqNmK2KfZhtin2Ko8L3A+J307ClZJRVdTLmRhc2g9KCk9PnsKICBjb25z',
'dCBSPXBmUmFuZ2UoKSxpblI9bT0+e2NvbnN0IGQ9ZWZmRGF0ZShtLmRhdGUpO3JldHVybiBkJiZkPj1SLmZyb20mJmQ8PVIudG99LG1zPWFsbEV2ZW50cygp',
'LmZpbHRlcihlPT4oIWZpbHRlcnx8ZS53aD09PWZpbHRlcikmJmluRmxvdyhlLFIuZnJvbSxSLnRvKSkubWFwKGU9Pih7dHlwZTplLnQsaXRlbTplLmlkLHF0',
'eTplLnEsd2g6ZS53aCxkYXRlOmUuZH0pKSx5ZWFyPVIubGFiZWwsUEM9Y2FsYyhSLmZyb20sUi50byxmaWx0ZXIpLFNHPWVmZkdyYW4oUiksU1M9c2VyaWVz',
'KFIuZnJvbSxSLnRvLGZpbHRlcixTRyk7CiAgY29uc3QgYz17T0s6MCxMb3c6MCxaZXJvOjAsTkVHQVRJVkU6MH07SVRFTVMuZm9yRWFjaChpPT5jW3N0YXR1',
'cyhpLGZpbHRlcildKyspOwogIGNvbnN0IHVuaXRzPVBDLlQuY2xvc2UsaXNzdWVkPW1zLmZpbHRlcihtPT5tLnR5cGU9PT0nSXNzdWUnKS5yZWR1Y2UoKHMs',
'bSk9PnMrbnVtKG0ucXR5KSwwKTsKICBjb25zdCBkYW09SVRFTVMucmVkdWNlKChzLGkpPT5zKyhmaWx0ZXI/W2ZpbHRlcl06V0gpLnJlZHVjZSgoYSx3KT0+',
'YStTVFtpLmlkKyd8Jyt3XS5kYW0sMCksMCk7CiAgY29uc3QgQT1TUy5CLm1hcChiPT5iLmlzcyksQj1TUy5CLm1hcChiPT5iLmRtZyksQz1TUy5CLm1hcChi',
'PT5iLnJldCksbXg9TWF0aC5tYXgoMSwuLi5BLC4uLkIsLi4uQyk7CiAgY29uc3QgY3Nlcj1bW0EsJ3ZhcigtLXcxKScsJ9i12LHZgSddLFtCLCd2YXIoLS1i',
'YWQpJywn2KrYp9mE2YEg2LHYp9is2LknXSxbQywndmFyKC0tb2spJywn2LPZhNmK2YUg2LHYp9is2LknXV07CiAgY29uc3QgdXNlZD17fTttcy5mb3JFYWNo',
'KG09PntpZihtLnR5cGU9PT0nSXNzdWUnKXVzZWRbbS5pdGVtXT0odXNlZFttLml0ZW1dfHwwKStudW0obS5xdHkpfSk7CiAgY29uc3QgdG9wPU9iamVjdC5l',
'bnRyaWVzKHVzZWQpLnNvcnQoKGEsYik9PmJbMV0tYVsxXSkuc2xpY2UoMCw4KS5tYXAoKFtpZCx2XSk9PltCWVtpZF0/Lm5hbWV8fGlkLHZdKTsKICBjb25z',
'dCBwYXJ0cz1bWydPSycsJyMxYmFhN2EnXSxbJ0xvdycsJyNlZGExMDAnXSxbJ1plcm8nLCcjY2MzMzQwJ10sWydORUdBVElWRScsJyM4YTYzZDInXV07bGV0',
'IG9mZj0wOwogIGNvbnN0IHNlZ3M9cGFydHMubWFwKChbayxjb2xdKT0+e2NvbnN0IGw9Y1trXS8oSVRFTVMubGVuZ3RofHwxKSoxMDAscz1sP2A8Y2lyY2xl',
'IGNsYXNzPSJzZWciIHI9IjE1LjkxNSIgY3g9IjIxIiBjeT0iMjEiIGZpbGw9Im5vbmUiIHN0cm9rZT0iJHtjb2x9IiBzdHJva2Utd2lkdGg9IjYiIHN0cm9r',
'ZS1kYXNoYXJyYXk9IiR7TWF0aC5tYXgoLjIsbC0uNil9ICR7MTAwLU1hdGgubWF4KC4yLGwtLjYpfSIgc3Ryb2tlLWRhc2hvZmZzZXQ9IiR7MjUtb2ZmfSIv',
'PmA6Jyc7b2ZmKz1sO3JldHVybiBzfSkuam9pbignJyk7CiAgY29uc3QgY3JpdD1JVEVNUy5maWx0ZXIoaT0+dXNlZFtpLmlkXSYmc3RhdHVzKGksZmlsdGVy',
'KSE9PSdPSycpLnNvcnQoKGEsYik9PnVzZWRbYi5pZF0tdXNlZFthLmlkXSkuc2xpY2UoMCw4KTsKICBjb25zdCBwZW5kaW5nPVRYLmZpbHRlcih0PT4oIWZp',
'bHRlcnx8dC53aD09PWZpbHRlcnx8IXQud2gpJiZjaGVjayh0KSk7CiAgY29uc3Qga3BpPShsLHYsY29sKT0+YDxkaXYgY2xhc3M9ImNhcmQga3BpIj48c3Bh',
'bj4ke2x9PC9zcGFuPjxiIGRhdGEtbj0iJHt2fSIgJHtjb2w/YHN0eWxlPSJjb2xvcjoke2NvbH0iYDonJ30+JHtmbXQodil9PC9iPjwvZGl2PmA7CiAgcmV0',
'dXJuIHBmQmFyKGZhbHNlKStgPGRpdiBjbGFzcz0iZ3JpZCBnNCIgZGF0YS13PSJrcGkyIiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMnB4Ij4ke2twaSgn2LHY',
'tdmK2K8g2KPZiNmEINin2YTZgdiq2LHYqScsUEMuVC5vcGVuKX0ke2twaSgn2KXYrNmF2KfZhNmKINin2YTZiNin2LHYrycsUEMuVC5pbiwndmFyKC0tb2sp',
'Jyl9JHtrcGkoJ9il2KzZhdin2YTZiiDYp9mE2LXYp9iv2LEnLFBDLlQub3V0LCd2YXIoLS13MSknKX0ke2twaSgn2LHYtdmK2K8g2KLYrtixINin2YTZgdiq',
'2LHYqScsUEMuVC5jbG9zZSl9PC9kaXY+PGRpdiBjbGFzcz0iZ3JpZCBnNSIgZGF0YS13PSJrcGkiPiR7a3BpKCfYudiv2K8g2KfZhNij2LXZhtin2YEnLElU',
'RU1TLmxlbmd0aCl9JHtrcGkoJ9mI2K3Yr9in2Kog2YXYqtin2K3YqSAo2KLYrtixINin2YTZgdiq2LHYqSknLHVuaXRzKX0ke2twaSgn2KfZhNmF2LXYsdmI',
'2YEgJyt5ZWFyLGlzc3VlZCl9JHtrcGkoJ9iq2KfZhNmBINmF2YjYrNmI2K8nLGRhbSwndmFyKC0tdzIpJyl9JHtrcGkoJ9mF2YbYrtmB2LYg2KPZiCDYtdmB',
'2LEnLGMuTG93K2MuWmVybytjLk5FR0FUSVZFLCd2YXIoLS1iYWQpJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0iZ3JpZCBnMiI+PGRpdiBjbGFzcz0iY2FyZCIg',
'ZGF0YS13PSJ0YW5rcyI+PGgyPti12K3YqSDYp9mE2YXYrtiy2YjZhjog2YbYs9io2Kkg2KfZhNij2LXZhtin2YEg2YHZiNmCINin2YTYrdivINin2YTYo9iv',
'2YbZiTwvaDI+PGRpdiBjbGFzcz0idGFua3MiPiR7dGFuaygnQUJFU08nLDEpfSR7dGFuaygnQUVTTycsMil9PC9kaXY+PGRpdiBjbGFzcz0ibXV0Ij7Yp9i2',
'2LrYtyDYudmE2Ykg2YXYrtiy2YYg2YTYqti12YHZitipINin2YTZhNmI2K3YqS48L2Rpdj48L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIiBkYXRhLXc9ImRv',
'bnV0Ij48aDI+2K3Yp9mE2Kkg2KfZhNij2LXZhtin2YEgJHtmaWx0ZXI/J9mB2YogJytmaWx0ZXI6Jyd9PC9oMj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJh',
'bGlnbi1pdGVtczpjZW50ZXIiPjxzdmcgdmlld0JveD0iMCAwIDQyIDQyIiBzdHlsZT0id2lkdGg6MTcwcHg7ZmxleDpub25lIj4ke3NlZ3N9PC9zdmc+PHVs',
'IGNsYXNzPSJsaXN0IiBzdHlsZT0iZmxleDoxIDEgMTUwcHgiPiR7cGFydHMubWFwKChbayxjb2xdKT0+YDxsaT48c3Bhbj48aSBzdHlsZT0iZGlzcGxheTpp',
'bmxpbmUtYmxvY2s7d2lkdGg6MTBweDtoZWlnaHQ6MTBweDtib3JkZXItcmFkaXVzOjNweDtiYWNrZ3JvdW5kOiR7Y29sfTttYXJnaW4taW5saW5lLWVuZDo2',
'cHgiPjwvaT4ke1NOQU1FW2tdfTwvc3Bhbj48Yj4ke2Nba119PC9iPjwvbGk+YCkuam9pbignJyl9PC91bD48L2Rpdj48L2Rpdj48L2Rpdj4KICA8ZGl2IGNs',
'YXNzPSJjYXJkIGdyaWQiIGRhdGEtdz0ibW9udGhseSI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ianVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW4iPjxo',
'Mj7Yp9mE2K3YsdmD2KkgJHtTRz09PSdkYXknPyfYp9mE2YrZiNmF2YrYqSc6U0c9PT0nbW9udGgnPyfYp9mE2LTZh9ix2YrYqSc6J9in2YTYs9mG2YjZitip',
'J30gPHNwYW4gY2xhc3M9Im11dCIgZGlyPSJsdHIiPiR7ZXNjKHllYXIpfTwvc3Bhbj48L2gyPjwvZGl2PjxkaXYgY2xhc3M9Im1vbnRocyAke1NTLkIubGVu',
'Z3RoPjE0PydkZW5zZSc6Jyd9IiBzdHlsZT0iZ3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVhdCgke1NTLkIubGVuZ3RofHwxfSxtaW5tYXgoMCwxZnIpKSI+',
'JHtTUy5CLm1hcCgoYmssayk9PmA8ZGl2PjxwPiR7Y3Nlci5tYXAoKFthLGNvbCxuXSk9PmA8aSB0aXRsZT0iJHtiay5sfSDCtyAke259OiAke2ZtdChhW2td',
'KX0iIHN0eWxlPSJoZWlnaHQ6JHthW2tdL214KjEwMH0lO2JhY2tncm91bmQ6JHtjb2x9Ij48L2k+YCkuam9pbignJyl9PC9wPiR7U1MuQi5sZW5ndGg+MzE/',
'KGslTWF0aC5jZWlsKFNTLkIubGVuZ3RoLzE2KT8nJzplc2MoYmsubC5zbGljZSgtNSkpKTplc2MoYmsubC5zbGljZSgtMikpfTwvZGl2PmApLmpvaW4oJycp',
'fTwvZGl2PjxkaXYgY2xhc3M9ImxlZ2VuZCI+JHtjc2VyLm1hcChzPT5gPHNwYW4+PGkgc3R5bGU9ImJhY2tncm91bmQ6JHtzWzFdfSI+PC9pPiR7c1syXX08',
'L3NwYW4+YCkuam9pbignJyl9PC9kaXY+PC9kaXY+CiAgPGRpdiBjbGFzcz0iZ3JpZCBnMiI+PGRpdiBjbGFzcz0iY2FyZCIgZGF0YS13PSJ0b3AiPjxoMj7Y',
'o9mD2KvYsSDYp9mE2KPYtdmG2KfZgSDYtdix2YHZi9inPC9oMj4ke2hiYXJzKHRvcCwndmFyKC0tdzEpJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0iY2FyZCIg',
'ZGF0YS13PSJjcml0Ij48aDI+2KPYtdmG2KfZgSDZhdiz2KrZh9mE2YPYqSDZiNix2LXZitiv2YfYpyDZhtin2YLYtTwvaDI+PHVsIGNsYXNzPSJsaXN0Ij4k',
'e2NyaXQubWFwKGk9PmA8bGk+PHNwYW4gc3R5bGU9Im1pbi13aWR0aDowIj4ke2l0ZW1MaW5rKGkuaWQpfSA8YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC9z',
'cGFuPjxzcGFuIHN0eWxlPSJ3aGl0ZS1zcGFjZTpub3dyYXAiPiR7Zm10KGF2KGkuaWQsZmlsdGVyKSl9ICR7cGlsbChzdGF0dXMoaSxmaWx0ZXIpKX08L3Nw',
'YW4+PC9saT5gKS5qb2luKCcnKXx8JzxsaT7ZhNinINiq2YjYrNivINij2LXZhtin2YEg2YbYp9mC2LXYqSDZhdmGINin2YTZhdiz2KrZh9mE2YPYqTwvbGk+',
'J308L3VsPjwvZGl2PjwvZGl2PgogICR7cGVuZGluZy5sZW5ndGg/YDxkaXYgY2xhc3M9ImNhcmQiIGRhdGEtdz0icGVuZGluZyI+PGgyPtit2LHZg9in2Kog',
'2KrYrdiq2KfYrCDZhdix2KfYrNi52KkgKCR7cGVuZGluZy5sZW5ndGh9KTwvaDI+PHVsIGNsYXNzPSJsaXN0Ij4ke3BlbmRpbmcuc2xpY2UoMCw4KS5tYXAo',
'dD0+YDxsaSBkYXRhLWZpeD0iJHtlc2ModC5pZCl9IiByb2xlPSJidXR0b24iIHRhYmluZGV4PSIwIiBzdHlsZT0iY3Vyc29yOnBvaW50ZXIiPjxzcGFuPiR7',
'dG5hbWUodC50eXBlKX0gwrcgPGJkaT4ke2VzYyhCWVt0Lml0ZW1dPy5uYW1lfHx0Lml0ZW0pfTwvYmRpPiDCtyDYpdiw2YYgJHtlc2ModC5yZWZ8fCfigJQn',
'KX08L3NwYW4+PHNwYW4gY2xhc3M9InBpbGwgd2FybiI+JHtjaGVjayh0KX0g4peCINiq2LnYr9mK2YQ8L3NwYW4+PC9saT5gKS5qb2luKCcnKX08L3VsPiR7',
'cGVuZGluZy5sZW5ndGg+OD9gPHAgY2xhc3M9Im11dCI+2YjZgdmK2YcgJHtwZW5kaW5nLmxlbmd0aC04fSDYrdix2YPYqSDYqtin2YbZitip2Iwg2KfZgdiq',
'2K3ZiiDYp9mE2LPYrNmELjwvcD5gOicnfTwvZGl2PmA6Jyd9YDsKfTsKQUZURVIuZGFzaD1hbmltYXRlPT57CiAgaWYoIWFuaW1hdGV8fG1hdGNoTWVkaWEo',
'JyhwcmVmZXJzLXJlZHVjZWQtbW90aW9uOnJlZHVjZSknKS5tYXRjaGVzKXJldHVybjsKICAkJCgnW2RhdGEtbl0nKS5mb3JFYWNoKGVsPT57Y29uc3Qgbj0r',
'ZWwuZGF0YXNldC5uLHQwPXBlcmZvcm1hbmNlLm5vdygpO2NvbnN0IGY9dD0+e2NvbnN0IHA9TWF0aC5tYXgoMCxNYXRoLm1pbigxLCh0LXQwKS8xMTAwKSk7',
'ZWwudGV4dENvbnRlbnQ9Zm10KE1hdGgucm91bmQobiooMS0oMS1wKSoqMykpKTtpZihwPDEpcmVxdWVzdEFuaW1hdGlvbkZyYW1lKGYpO2Vsc2UgZWwudGV4',
'dENvbnRlbnQ9Zm10KG4pfTtyZXF1ZXN0QW5pbWF0aW9uRnJhbWUoZil9KTsKfTsKCi8qIC0tLS0tLS0tLS0gaXRlbXMgLS0tLS0tLS0tLSAqLwpjb25zdCBt',
'YXRjaD0oaSxxKT0+KGkuaWQrJyAnK2kuY29kZSsnICcraS5uYW1lKycgJytpLmxvY0ErJyAnK2kubG9jQikudG9Mb3dlckNhc2UoKS5pbmNsdWRlcyhxLnRv',
'TG93ZXJDYXNlKCkpOwpmdW5jdGlvbiBwYWdlcihuLHNpemUpe2NvbnN0IHBhZ2VzPU1hdGgubWF4KDEsTWF0aC5jZWlsKG4vc2l6ZSkpO3VpLnBhZ2U9TWF0',
'aC5taW4odWkucGFnZSxwYWdlcy0xKTtyZXR1cm4gYDxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6MTBweDthbGlnbi1pdGVtczpjZW50ZXIi',
'PjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1wYWdlPSItMSIgJHt1aS5wYWdlPycnOidkaXNhYmxlZCd9Ptin2YTYs9in2KjZgjwvYnV0dG9uPjxzcGFuIGNs',
'YXNzPSJtdXQiPti12YHYrdipICR7dWkucGFnZSsxfSDZhdmGICR7cGFnZXN9IMK3ICR7bn0g2YbYqtmK2KzYqTwvc3Bhbj48YnV0dG9uIGNsYXNzPSJidG4i',
'IGRhdGEtcGFnZT0iMSIgJHt1aS5wYWdlPHBhZ2VzLTE/Jyc6J2Rpc2FibGVkJ30+2KfZhNiq2KfZhNmKPC9idXR0b24+PC9kaXY+YH0KZnVuY3Rpb24gaXRl',
'bXNUYWJsZSgpewogIGNvbnN0IEw9SVRFTVMuZmlsdGVyKGk9Pm1hdGNoKGksdWkucSkmJighdWkuc3RhdHVzfHxzdGF0dXMoaSk9PT11aS5zdGF0dXMpKSxw',
'Zz1wYWdlcihMLmxlbmd0aCwzMCk7CiAgcmV0dXJuIHRhYmxlKFsn2KfZhNmD2YjYrycsJ9in2YTZiNi12YEnLCfYp9mE2YjYrdiv2KknLCdBQkVTTycsJ0FF',
'U08nLCfYp9mE2KXYrNmF2KfZhNmKJywn2KfZhNmF2YjZgti5IEFCRVNPIC8gQUVTTycsJ9in2YTYrdin2YTYqSddLEwuc2xpY2UodWkucGFnZSozMCx1aS5w',
'YWdlKjMwKzMwKS5tYXAoaT0+YDx0cj48dGQ+JHtpdGVtTGluayhpLmlkKX08L3RkPjx0ZCBjbGFzcz0id3JhcCI+PGJkaT4ke2VzYyhpLm5hbWUpfTwvYmRp',
'PjwvdGQ+PHRkPiR7ZXNjKGkudW5pdCl9PC90ZD48dGQ+JHtmbXQoYXYoaS5pZCwnQUJFU08nKSl9PC90ZD48dGQ+JHtmbXQoYXYoaS5pZCwnQUVTTycpKX08',
'L3RkPjx0ZD48Yj4ke2ZtdChhdihpLmlkKSl9PC9iPjwvdGQ+PHRkPjxiZGk+JHtlc2MoaS5sb2NBfHwn4oCUJyl9PC9iZGk+IC8gPGJkaT4ke2VzYyhpLmxv',
'Y0J8fCfigJQnKX08L2JkaT48L3RkPjx0ZD4ke3BpbGwoc3RhdHVzKGkpKX08L3RkPjwvdHI+YCkuam9pbignJyksJ9mE2Kcg2KrZiNis2K8g2KPYtdmG2KfZ',
'gSDZhdi32KfYqNmC2KknKStwZzsKfQpWSUVXUy5pdGVtcz0oKT0+YDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1i',
'b3R0b206MTBweCI+PGxhYmVsPtio2K3YqyDYqNin2YTZg9mI2K8g2KPZiCDYp9mE2YjYtdmBINij2Ygg2KfZhNmF2YjZgti5PGlucHV0IGlkPSJxIiB2YWx1',
'ZT0iJHtlc2ModWkucSl9Ij48L2xhYmVsPjxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTcwcHgiPtin2YTYrdin2YTYqTxzZWxlY3QgaWQ9InN0YXR1cyI+PG9w',
'dGlvbiB2YWx1ZT0iIj7Yp9mE2YPZhDwvb3B0aW9uPiR7T2JqZWN0LmVudHJpZXMoU05BTUUpLm1hcCgoW2ssdl0pPT5gPG9wdGlvbiB2YWx1ZT0iJHtrfSIg',
'JHt1aS5zdGF0dXM9PT1rPydzZWxlY3RlZCc6Jyd9PiR7dn08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPiR7R1M/Jyc6JzxidXR0b24g',
'Y2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJuZXdpdGVtIj4rINi12YbZgSDYrNiv2YrYrzwvYnV0dG9uPid9PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFj',
'dD0iY3N2U3RvY2siPtiq2LXYr9mK2LEg2KfZhNij2LHYtdiv2Kk8L2J1dHRvbj48L2Rpdj48ZGl2IGlkPSJsaXN0Ij4ke2l0ZW1zVGFibGUoKX08L2Rpdj48',
'L2Rpdj5gOwpmdW5jdGlvbiBzaG93SXRlbShpZCl7CiAgY29uc3QgaT1CWVtpZF07aWYoIWkpcmV0dXJuO2NvbnN0IGg9bW92ZXMoKS5maWx0ZXIobT0+bS5p',
'dGVtPT09aWQpLnNvcnQoKGEsYik9PmIuZGF0ZS5sb2NhbGVDb21wYXJlKGEuZGF0ZSkpLnNsaWNlKDAsMzApOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxo',
'Mj48YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC9oMj48cCBjbGFzcz0ibXV0IiBkaXI9Imx0ciI+JHtlc2MoaS5pZCl9IMK3ICR7ZXNjKGkuY29kZSl9IMK3',
'ICR7ZXNjKGkudW5pdCl9PC9wPiR7dGFibGUoWyfYp9mE2YXYrtiy2YYnLCfZhdiq2KfYrScsJ9mB2K3YtScsJ9il2LXZhNin2K0nLCfYqtin2YTZgScsJ9in',
'2YTZhdmI2YLYuSddLFdILm1hcCh3PT57Y29uc3Qgcz1TVFtpZCsnfCcrd107cmV0dXJuIGA8dHI+PHRkPiR7d308L3RkPjx0ZD48Yj4ke2ZtdChzLmF2KX08',
'L2I+PC90ZD48dGQ+JHtmbXQocy5pbnNwKX08L3RkPjx0ZD4ke2ZtdChzLnJlcCl9PC90ZD48dGQ+JHtmbXQocy5kYW0pfTwvdGQ+PHRkPjxiZGk+JHtlc2Mo',
'dz09PSdBQkVTTyc/aS5sb2NBOmkubG9jQil9PC9iZGk+PC90ZD48L3RyPmB9KS5qb2luKCcnKSl9PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luOjEw',
'cHggMCI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIgZGF0YS1hY3Q9InR4Zm9yIiBkYXRhLWlkPSIke2VzYyhpZCl9Ij7Yqtiz2KzZitmEINit2LHZg9ipPC9i',
'dXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iZWRpdGl0ZW0iIGRhdGEtaWQ9IiR7ZXNjKGlkKX0iPtiq2LnYr9mK2YQg2KfZhNi12YbZgTwv',
'YnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7Ypdi62YTYp9mCPC9idXR0b24+PC9kaXY+PGgyPtii2K7YsSDYp9mE2K3YsdmD',
'2KfYqjwvaDI+JHt0YWJsZShbJ9in2YTYqtin2LHZitiuJywn2KfZhNit2LHZg9ipJywn2KfZhNmF2K7YstmGJywn2KfZhNmD2YXZitipJywn2KfZhNmF2YjZ',
'gti5Jywn2KfZhNiz2YrYsdmK2KfZhCddLGgubWFwKG09PmA8dHI+PHRkPiR7ZXNjKG0uZGF0ZSl9PC90ZD48dGQ+JHt0bmFtZShtLnR5cGUpfTwvdGQ+PHRk',
'PiR7ZXNjKG0ud2gpfTwvdGQ+PHRkPiR7Zm10KG0ucXR5KX08L3RkPjx0ZD4ke2VzYyhtLmxvYyl9PC90ZD48dGQ+JHtlc2MobS5zZXJpYWwpfTwvdGQ+PC90',
'cj5gKS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDYrdix2YPYp9iqINmE2YfYsNinINin2YTYtdmG2YEnKX1gOwogIGlmKCEkKCcjZGxnJykub3BlbikkKCcj',
'ZGxnJykuc2hvd01vZGFsKCk7Cn0KY29uc3QgZmllbGQ9KGssbCx2LHR5cGU9J3RleHQnLGV4dHJhPScnKT0+YDxsYWJlbD4ke2x9PGlucHV0IG5hbWU9IiR7',
'a30iIHR5cGU9IiR7dHlwZX0iIHZhbHVlPSIke2VzYyh2Pz8nJyl9IiAke2V4dHJhfT48L2xhYmVsPmA7CmZ1bmN0aW9uIGl0ZW1Gb3JtKGkpewogIGNvbnN0',
'IGlkPWk/LmlkfHxTdHJpbmcoTWF0aC5tYXgoMCwuLi5JVEVNUy5tYXAoeD0+cGFyc2VJbnQoeC5pZCl8fDApKSsxKS5wYWRTdGFydCg1LCcwJyk7CiAgJCgn',
'I2RsZycpLmlubmVySFRNTD1gPGZvcm0gaWQ9Iml0ZW1Gb3JtIiBkYXRhLWlkPSIke2VzYyhpZCl9IiBkYXRhLW5ldz0iJHtpPycnOjF9Ij48aDI+JHtpPyfY',
'qti52K/ZitmEINi12YbZgSc6J9i12YbZgSDYrNiv2YrYryd9IDxzcGFuIGNsYXNzPSJwaWxsIiBkaXI9Imx0ciI+JHtlc2MoaWQpfTwvc3Bhbj48L2gyPjxk',
'aXYgY2xhc3M9ImZvcm0iPiR7ZmllbGQoJ2NvZGUnLCfZg9mI2K8g2KfZhNi12YbZgScsaT8uY29kZSwndGV4dCcsJ3JlcXVpcmVkIGRpcj0ibHRyIicpfSR7',
'ZmllbGQoJ25hbWUnLCfYp9mE2YjYtdmBJyxpPy5uYW1lLCd0ZXh0JywncmVxdWlyZWQnKX0ke2ZpZWxkKCd1bml0Jywn2KfZhNmI2K3Yr9ipJyxpPy51bml0',
'Pz8nUEMnKX0ke2ZpZWxkKCdtaW4nLCfYp9mE2K3YryDYp9mE2KPYr9mG2YkgKNmB2KfYsdi6ID0gNSknLGk/Lm1pbiwnbnVtYmVyJywnbWluPSIwIiBzdGVw',
'PSJhbnkiJyl9JHtmaWVsZCgnbG9jQScsJ9in2YTZhdmI2YLYuSDZgdmKIEFCRVNPJyxpPy5sb2NBKX0ke2ZpZWxkKCdsb2NCJywn2KfZhNmF2YjZgti5INmB',
'2YogQUVTTycsaT8ubG9jQil9JHtpPycnOmZpZWxkKCdvcGVuQScsJ9ix2LXZitivIEFCRVNPJywwLCdudW1iZXInLCdtaW49IjAiIHN0ZXA9ImFueSInKStm',
'aWVsZCgnb3BlbkInLCfYsdi12YrYryBBRVNPJywwLCdudW1iZXInLCdtaW49IjAiIHN0ZXA9ImFueSInKX08L2Rpdj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxl',
'PSJtYXJnaW4tdG9wOjEycHgiPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtit2YHYuDwvYnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRu',
'IiBkYXRhLWFjdD0iY2xvc2UiPtil2YTYutin2KE8L2J1dHRvbj48L2Rpdj48L2Zvcm0+YDsKICBpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dN',
'b2RhbCgpOwp9CgovKiAtLS0tLS0tLS0tIG5ldyB0cmFuc2FjdGlvbiAtLS0tLS0tLS0tICovCmNvbnN0IHBlcnNvbj0oayxsLHRlYW0sc2VsKT0+YDxsYWJl',
'bD4ke2x9PHNlbGVjdCBuYW1lPSIke2t9Ij48b3B0aW9uIHZhbHVlPSIiPtin2K7YqtixPC9vcHRpb24+JHtCQVNFLnBlb3BsZS5maWx0ZXIocD0+cFszXT09',
'PXRlYW0pLm1hcChwPT5gPG9wdGlvbiAke3NlbD09PXBbMV0/J3NlbGVjdGVkJzonJ30+JHtlc2MocFsxXSl9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxl',
'Y3Q+PC9sYWJlbD5gOwpjb25zdCBpdGVtTGlzdD0oKT0+YDxkYXRhbGlzdCBpZD0iYWxsSXRlbXMiPiR7SVRFTVMubWFwKGk9PmA8b3B0aW9uIHZhbHVlPSIk',
'e2VzYyhpLmlkKX0iPiR7ZXNjKGkuY29kZSl9IHwgJHtlc2MoaS5uYW1lKX08L29wdGlvbj5gKS5qb2luKCcnKX08L2RhdGFsaXN0PmA7CmZ1bmN0aW9uIGZp',
'bmRJdGVtKHQpe2NvbnN0IHM9U3RyaW5nKHQpLnRyaW0oKTtpZighcylyZXR1cm4gbnVsbDtjb25zdCBwPXMuc3BsaXQoJ3wnKTtjb25zdCBrPSgvXkJFTkJB',
'Tlx8L2kudGVzdChzKT9wW3AubGVuZ3RoLTFdOnBbMF0pLnRyaW0oKS50b0xvd2VyQ2FzZSgpO3JldHVybiBCWVtrXXx8Qllbay5wYWRTdGFydCg1LCcwJyld',
'fHxJVEVNUy5maW5kKGk9PmkuY29kZS50b0xvd2VyQ2FzZSgpPT09ayl8fG51bGx9CmZ1bmN0aW9uIGhpbnQoKXtjb25zdCBmPSQoJyN0eEZvcm0nKTtpZigh',
'ZilyZXR1cm47Y29uc3QgaT1maW5kSXRlbShmLmVsZW1lbnRzLnNrdS52YWx1ZSk7dWkudHhJdGVtPWYuZWxlbWVudHMuc2t1LnZhbHVlOyQoJyNoaW50Jyku',
'aW5uZXJIVE1MPWk/YDxiPjxiZGk+JHtlc2MoaS5uYW1lKX08L2JkaT48L2I+IMK3INin2YTZhdiq2KfYrTogQUJFU08gPGI+JHtmbXQoYXYoaS5pZCwnQUJF',
'U08nKSl9PC9iPiDCtyBBRVNPIDxiPiR7Zm10KGF2KGkuaWQsJ0FFU08nKSl9PC9iPiAke2VzYyhpLnVuaXQpfWA6KGYuZWxlbWVudHMuc2t1LnZhbHVlPyfZ',
'hNinINmK2YjYrNivINi12YbZgSDYqNmH2LDYpyDYp9mE2LHZgtmFINij2Ygg2KfZhNmD2YjYryc6J9in2YPYqtioINix2YLZhSDYp9mE2LXZhtmBINij2Ygg',
'2KfZhNmD2YjYryDYo9mIINis2LLYoSDZhdmGINin2YTZiNi12YEg2YjYp9iu2KrYsScpfQpWSUVXUy5tb3ZlPSgpPT57CiAgY29uc3QgdD11aS50eFR5cGUs',
'eD10PT09J1RyYW5zZmVyJzsKICByZXR1cm4gYDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206MTJweCI+',
'JHtbJ0lzc3VlJywnUmVjZWlwdCcsJ1RyYW5zZmVyJywnUmV0dXJuIHRvIFN0b2NrJywnRGFtYWdlZCBSZXR1cm4nXS5tYXAoaz0+YDxidXR0b24gY2xhc3M9',
'ImJ0biAke3Q9PT1rPydvbic6Jyd9IiBkYXRhLXR0PSIke2t9Ij4ke3RuYW1lKGspfTwvYnV0dG9uPmApLmpvaW4oJycpfTxsYWJlbCBzdHlsZT0iZmxleDow',
'IDEgMjEwcHgiPtij2YbZiNin2Lkg2KPYrtix2Yk8c2VsZWN0IGlkPSJtb3JlVHlwZSI+PG9wdGlvbiB2YWx1ZT0iIj7Yp9iu2KrYsTwvb3B0aW9uPiR7T2Jq',
'ZWN0LmtleXMoVFlQRVMpLmZpbHRlcihrPT4hWydJc3N1ZScsJ1JlY2VpcHQnLCdUcmFuc2ZlcicsJ1JldHVybiB0byBTdG9jaycsJ0RhbWFnZWQgUmV0dXJu',
'JywnVHJhbnNmZXIgT3V0JywnVHJhbnNmZXIgSW4nXS5pbmNsdWRlcyhrKSkubWFwKGs9PmA8b3B0aW9uIHZhbHVlPSIke2t9IiAke3Q9PT1rPydzZWxlY3Rl',
'ZCc6Jyd9PiR7dG5hbWUoayl9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD48L2Rpdj4KICA8Zm9ybSBpZD0idHhGb3JtIj48aDI+JHt0',
'bmFtZSh0KX08L2gyPjxkaXYgY2xhc3M9ImZvcm0iPjxsYWJlbD7Yp9mE2LXZhtmBPGlucHV0IG5hbWU9InNrdSIgbGlzdD0iYWxsSXRlbXMiIHZhbHVlPSIk',
'e2VzYyh1aS50eEl0ZW0pfSIgcmVxdWlyZWQgYXV0b2NvbXBsZXRlPSJvZmYiPjwvbGFiZWw+PGxhYmVsPiR7eD8n2YXZhiDZhdiu2LLZhic6J9in2YTZhdiu',
'2LLZhid9JHt3aFNlbCgnd2gnLHVpLnR4V2gpfTwvbGFiZWw+JHtmaWVsZCgncXR5Jywn2KfZhNmD2YXZitipJywnJywnbnVtYmVyJywnbWluPSIwLjAxIiBz',
'dGVwPSJhbnkiIHJlcXVpcmVkJyl9JHtmaWVsZCgnZGF0ZScsJ9in2YTYqtin2LHZitiuJyx0b2RheSgpLCdkYXRlJywncmVxdWlyZWQgbWluPSIyMDI2LTEy',
'LTAxIiBtYXg9IicrdG9kYXkoKSsnIicpfSR7ZmllbGQoJ3JlZicsJ9ix2YLZhSDYpdiw2YYg2KfZhNi12LHZgScsJycsJ3RleHQnLHQ9PT0nSXNzdWUnfHx4',
'PydyZXF1aXJlZCc6JycpfSR7cGVyc29uKCdyZWN2Jywn2KfZhNmF2LPYqtmE2YUnLCdFbGVjdHJpY2FsIFRlYW0nKX0ke3BlcnNvbignaGFuZCcsJ9in2YTZ',
'hdmP2LPZhNmQ2ZHZhScsJ1dhcmVob3VzZSBUZWFtJyx1aS53aG8pfTxsYWJlbD7Yrdin2YTYqSDYp9mE2LXZhtmBPHNlbGVjdCBuYW1lPSJjb25kIj48b3B0',
'aW9uIHZhbHVlPSIiPtin2K7YqtixPC9vcHRpb24+JHtDT05EUy5tYXAoYz0+YDxvcHRpb24+JHtjfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0Pjwv',
'bGFiZWw+JHtmaWVsZCgnc2VyaWFsJywn2KfZhNix2YLZhSDYp9mE2KrYs9mE2LPZhNmKJywnJyl9JHtmaWVsZCgnbG9jJywn2KfZhNmF2YjZgti5IC8g2KfZ',
'hNmI2KzZh9ipJywnJyl9JHtmaWVsZCgnbm90ZXMnLCfZhdmE2KfYrdi42KfYqicsJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdp',
'bjoxMnB4IDAiPjxsYWJlbCBzdHlsZT0iZmxleDowIDAgYXV0byI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBuYW1lPSJ3c2lnIiBzdHlsZT0id2lkdGg6YXV0',
'byI+INiq2YjZgtmK2Lkg2YHYsdmK2YIg2KfZhNmF2LPYqtmI2K/YuTwvbGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMCBhdXRvIj48aW5wdXQgdHlwZT0i',
'Y2hlY2tib3giIG5hbWU9ImVzaWciIHN0eWxlPSJ3aWR0aDphdXRvIj4g2KrZiNmC2YrYuSDYp9mE2YPZh9ix2KjYp9ihPC9sYWJlbD48L2Rpdj48cCBpZD0i',
'aGludCIgY2xhc3M9Im11dCI+PC9wPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtiq2LPYrNmK2YQg2KfZhNit2LHZg9ipPC9idXR0b24+PC9mb3JtPiR7aXRl',
'bUxpc3QoKX08L2Rpdj5gOwp9OwpBRlRFUi5tb3ZlPWhpbnQ7CgovKiAtLS0tLS0tLS0tIHNjYW4gJiBjb3VudCAtLS0tLS0tLS0tICovClZJRVdTLmNvdW50',
'PSgpPT57CiAgY29uc3QgaT11aS5jdXImJkJZW3VpLmN1cl0scm93cz1PYmplY3QuZW50cmllcyh1aS5kb25lKS5tYXAoKFtrLGRdKT0+YDx0cj48dGQ+JHtp',
'dGVtTGluayhrLnNwbGl0KCd8JylbMF0pfTwvdGQ+PHRkPiR7ay5zcGxpdCgnfCcpWzFdfTwvdGQ+PHRkPiR7Zm10KGQuc3lzKX08L3RkPjx0ZD4ke2ZtdChk',
'LmFjdCl9PC90ZD48dGQ+PHNwYW4gY2xhc3M9InBpbGwgJHtkLmFjdC1kLnN5cz8nbG93Jzonb2snfSIgZGlyPSJsdHIiPiR7ZC5hY3Q+ZC5zeXM/JysnOicn',
'fSR7Zm10KGQuYWN0LWQuc3lzKX08L3NwYW4+PC90ZD48L3RyPmApLmpvaW4oJycpOwogIHJldHVybiBgPGRpdiBjbGFzcz0iZ3JpZCBnMiI+PGRpdiBjbGFz',
'cz0iY2FyZCI+PGxhYmVsPtin2YTZhdiu2LLZhiR7d2hTZWwoJ2N3aCcsdWkuY3doKX08L2xhYmVsPgogIDxkaXYgY2xhc3M9InNjYW5ib3giIHN0eWxlPSJt',
'YXJnaW46MTBweCAwIj48dmlkZW8gaWQ9InZpZGVvIiBwbGF5c2lubGluZSBtdXRlZCBoaWRkZW4+PC92aWRlbz48ZGl2IGlkPSJjYW1Nc2ciPti12YjZkdix',
'INmF2YTYtdmCIFFSINin2YTYrtin2LUg2KjYp9mE2LXZhtmBPC9kaXY+PC9kaXY+CiAgPGRpdiBjbGFzcz0icm93Ij48bGFiZWwgY2xhc3M9ImJ0biBwcmki',
'IHN0eWxlPSJmbGV4OjE7dGV4dC1hbGlnbjpjZW50ZXI7Zm9udC1zaXplOjE0cHg7Y29sb3I6dmFyKC0tYWNjZmcpIj7wn5O3INi12YjZkdixINmD2YjYryBR',
'UjxpbnB1dCBpZD0ic2hvdCIgdHlwZT0iZmlsZSIgYWNjZXB0PSJpbWFnZS8qIiBjYXB0dXJlPSJlbnZpcm9ubWVudCIgaGlkZGVuPjwvbGFiZWw+JHtvbmxp',
'bmU/Jyc6JzxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNhbSI+2YPYp9mF2YrYsdinINmF2KjYp9i02LHYqTwvYnV0dG9uPid9PC9kaXY+CiAgPGZv',
'cm0gaWQ9ImNvZGVGb3JtIiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPjxsYWJlbD7Yo9mIINin2YPYqtioINin2YTYsdmC2YUgLyDYp9mE',
'2YPZiNiv2Iwg2KPZiCDYp9iz2KrYrtiv2YUg2YLYp9ix2KYg2KfZhNio2KfYsdmD2YjYrzxpbnB1dCBpZD0iY29kZSIgbGlzdD0iYWxsSXRlbXMiIGF1dG9j',
'b21wbGV0ZT0ib2ZmIj48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biI+2KjYrdirPC9idXR0b24+PC9mb3JtPiR7aXRlbUxpc3QoKX08L2Rpdj4KICA8ZGl2',
'IGNsYXNzPSJjYXJkIj4ke2k/YDxoMj48YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC9oMj48cCBjbGFzcz0ibXV0IiBkaXI9Imx0ciI+JHtlc2MoaS5pZCl9',
'IMK3ICR7ZXNjKGkuY29kZSl9PC9wPjxwPtin2YTZhdmI2YLYuTogPGJkaT4ke2VzYygodWkuY3doPT09J0FCRVNPJz9pLmxvY0E6aS5sb2NCKXx8J9i62YrY',
'sSDZhdiz2KzZhCcpfTwvYmRpPjxicj7Ysdi12YrYryDYp9mE2YbYuNin2YUg2YHZiiAke3VpLmN3aH06IDxiIHN0eWxlPSJmb250LXNpemU6MjZweCI+JHtm',
'bXQoYXYoaS5pZCx1aS5jd2gpKX08L2I+ICR7ZXNjKGkudW5pdCl9PC9wPjxmb3JtIGlkPSJjb3VudEZvcm0iIGNsYXNzPSJmb3JtIiBkYXRhLXN5cz0iJHth',
'dihpLmlkLHVpLmN3aCl9Ij4ke2ZpZWxkKCdhY3R1YWwnLCfYp9mE2LnYr9ivINin2YTZgdi52YTZiicsJycsJ251bWJlcicsJ21pbj0iMCIgc3RlcD0iYW55',
'IiByZXF1aXJlZCBpbnB1dG1vZGU9ImRlY2ltYWwiJyl9JHtwZXJzb24oJ3dobycsJ9in2YTZgtin2KbZhSDYqNin2YTYrNix2K8nLCdXYXJlaG91c2UgVGVh',
'bScsdWkud2hvKX08YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7Yp9i52KrZhdin2K8g2KfZhNis2LHYrzwvYnV0dG9uPjwvZm9ybT48ZGl2IGNsYXNzPSJyb3ci',
'IHN0eWxlPSJtYXJnaW4tdG9wOjEwcHgiPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InR4Zm9yIiBkYXRhLWlkPSIke2VzYyhpLmlkKX0iPti12LHZ',
'gSDYo9mIINin2LPYqtmE2KfZhSDZh9iw2Kcg2KfZhNi12YbZgTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1pdGVtPSIke2VzYyhpLmlkKX0i',
'Ptiq2YHYp9i12YrZhNmHPC9idXR0b24+PC9kaXY+YDonPGgyPtin2YTYtdmG2YEg2KfZhNmF2YXYs9mI2K08L2gyPjxwIGNsYXNzPSJtdXQiPtin2YXYs9it',
'INmD2YjYryDYp9mE2LXZhtmBINmE2YrYuNmH2LEg2LHYtdmK2K/ZhyDZiNmF2YjZgti52YfYjCDYq9mFINiz2KzZkdmEINin2YTYudiv2K8g2KfZhNmB2LnZ',
'hNmKLjwvcD4nfTwvZGl2PjwvZGl2PgogIDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVudDpzcGFjZS1i',
'ZXR3ZWVuIj48aDI+2KzZhNiz2Kkg2KfZhNis2LHYryAoJHtPYmplY3Qua2V5cyh1aS5kb25lKS5sZW5ndGh9KTwvaDI+PGJ1dHRvbiBjbGFzcz0iYnRuIiBk',
'YXRhLWFjdD0icmVzZXQiPtio2K/YoSDYrNmE2LPYqSDYrNiv2YrYr9ipPC9idXR0b24+PC9kaXY+JHt0YWJsZShbJ9in2YTYtdmG2YEnLCfYp9mE2YXYrtiy',
'2YYnLCfYp9mE2YbYuNin2YUnLCfYp9mE2YHYudmE2YonLCfYp9mE2YHYsdmCJ10scm93cywn2YTZhSDZitiq2YUg2KzYsdivINij2Yog2LXZhtmBINio2LnY',
'rycpfTwvZGl2PmA7Cn07CmZ1bmN0aW9uIGZvdW5kKHQpe2RpcnR5PWZhbHNlO2lmKC9eQkVOQkFOXHxUT09MXHwvaS50ZXN0KFN0cmluZyh0KS50cmltKCkp',
'fHwoL15ULVxkKyQvaS50ZXN0KFN0cmluZyh0KS50cmltKCkpJiZleHRyYS50Y2F0LnNvbWUodT0+dS5uby50b0xvd2VyQ2FzZSgpPT09U3RyaW5nKHQpLnRy',
'aW0oKS50b0xvd2VyQ2FzZSgpKSkpe3RjRm91bmQodCk7cmV0dXJufWNvbnN0IGk9ZmluZEl0ZW0odCk7aWYoIWkpe3RvYXN0KCfZhNinINmK2YjYrNivINi1',
'2YbZgSDYqNin2YTZg9mI2K8gJytTdHJpbmcodCkuc2xpY2UoMCw0MCkpO3JldHVybn1zdG9wQ2FtKCk7dWkuY3VyPWkuaWQ7bmF2aWdhdG9yLnZpYnJhdGU/',
'Lig4MCk7cmVuZGVyKCk7JCgnI2FjdHVhbCxbbmFtZT1hY3R1YWxdJyk/LmZvY3VzKCl9CmZ1bmN0aW9uIHN0b3BDYW0oKXtzdHJlYW0/LmdldFRyYWNrcygp',
'LmZvckVhY2godD0+dC5zdG9wKCkpO3N0cmVhbT1udWxsfQpjb25zdCBjdj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMnKSxjeD1jdi5nZXRDb250',
'ZXh0KCcyZCcse3dpbGxSZWFkRnJlcXVlbnRseTp0cnVlfSk7CmZ1bmN0aW9uIGRlY29kZShzcmMsdyxoLG1heCl7Y29uc3Qgaz1NYXRoLm1pbigxLG1heC9N',
'YXRoLm1heCh3LGgpKTtjdi53aWR0aD13Kmt8MDtjdi5oZWlnaHQ9aCprfDA7Y3guZHJhd0ltYWdlKHNyYywwLDAsY3Yud2lkdGgsY3YuaGVpZ2h0KTtjb25z',
'dCBkPWN4LmdldEltYWdlRGF0YSgwLDAsY3Yud2lkdGgsY3YuaGVpZ2h0KTtyZXR1cm4gd2luZG93LmpzUVI/anNRUihkLmRhdGEsZC53aWR0aCxkLmhlaWdo',
'dCk/LmRhdGE6bnVsbH0KYXN5bmMgZnVuY3Rpb24gc3RhcnRDYW0oKXsKICB0cnl7c3RyZWFtPWF3YWl0IG5hdmlnYXRvci5tZWRpYURldmljZXMuZ2V0VXNl',
'ck1lZGlhKHt2aWRlbzp7ZmFjaW5nTW9kZTonZW52aXJvbm1lbnQnfX0pO2NvbnN0IHY9JCgnI3ZpZGVvJyk7di5zcmNPYmplY3Q9c3RyZWFtO3YuaGlkZGVu',
'PWZhbHNlOyQoJyNjYW1Nc2cnKS5oaWRkZW49dHJ1ZTthd2FpdCB2LnBsYXkoKTsKICAgIGNvbnN0IHRpY2s9KCk9PntpZighc3RyZWFtfHwhdi5pc0Nvbm5l',
'Y3RlZClyZXR1cm4gc3RvcENhbSgpO2lmKHYudmlkZW9XaWR0aCl7Y29uc3QgdD1kZWNvZGUodix2LnZpZGVvV2lkdGgsdi52aWRlb0hlaWdodCw4MDApO2lm',
'KHQpcmV0dXJuIGZvdW5kKHQpfXJlcXVlc3RBbmltYXRpb25GcmFtZSh0aWNrKX07dGljaygpOwogIH1jYXRjaChlKXtjb25zdCBtPSQoJyNjYW1Nc2cnKTtp',
'ZihtKW0udGV4dENvbnRlbnQ9J9in2YTZg9in2YXZitix2Kcg2KfZhNmF2KjYp9i02LHYqSDYutmK2LEg2YXYqtin2K3YqSDZh9mG2KcuINin2LPYqtiu2K/Z',
'hSDYstixIMKr2LXZiNmR2LEg2YPZiNivIFFSwrsuJ30KfQpmdW5jdGlvbiBzaG90KGZpbGUpe2NvbnN0IGltZz1uZXcgSW1hZ2UoKSx1cmw9VVJMLmNyZWF0',
'ZU9iamVjdFVSTChmaWxlKTtpbWcub25sb2FkPSgpPT57Y29uc3QgdD1kZWNvZGUoaW1nLGltZy53aWR0aCxpbWcuaGVpZ2h0LDE0MDApfHxkZWNvZGUoaW1n',
'LGltZy53aWR0aCxpbWcuaGVpZ2h0LDcwMCk7VVJMLnJldm9rZU9iamVjdFVSTCh1cmwpO3Q/Zm91bmQodCk6dG9hc3QoJ9mE2YUg2KPYqti52LHZgSDYudmE',
'2Ykg2KfZhNmD2YjYry4g2YLYsdmR2Kgg2KfZhNmD2KfZhdmK2LHYpyDZiNi12YjZkdixINmB2Yog2KXYttin2KHYqSDYo9mI2LbYrScpfTtpbWcub25lcnJv',
'cj0oKT0+dG9hc3QoJ9iq2LnYsNixINmB2KrYrSDYp9mE2LXZiNix2KknKTtpbWcuc3JjPXVybH0KCi8qIC0tLS0tLS0tLS0gc3RvY2sgc3RhdHVzLCBsb2cs',
'IHJlcG9ydCwgdG9vbHMgLS0tLS0tLS0tLSAqLwpmdW5jdGlvbiBzdG9ja1RhYmxlKCl7CiAgY29uc3QgTD1bXTtmb3IoY29uc3QgaSBvZiBJVEVNUylpZiht',
'YXRjaChpLHVpLnEpKWZvcihjb25zdCB3IG9mIFdIKXtpZihmaWx0ZXImJnchPT1maWx0ZXIpY29udGludWU7Y29uc3Qgcz1TVFtpLmlkKyd8Jyt3XTtpZih1',
'aS5zdGF0dXM/c3RhdHVzKGksdyk9PT11aS5zdGF0dXM6dHJ1ZSlMLnB1c2goW2ksdyxzXSl9CiAgY29uc3QgcGc9cGFnZXIoTC5sZW5ndGgsNDApOwogIHJl',
'dHVybiB0YWJsZShbJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2K7YstmGJywn2YXYqtin2K0nLCfYqtit2Kog2KfZhNmB2K3YtScsJ9iq2K3Y',
'qiDYp9mE2KXYtdmE2KfYrScsJ9iq2KfZhNmBJywn2KXYrNmF2KfZhNmKINmB2LnZhNmKJywn2KfZhNit2KfZhNipJ10sTC5zbGljZSh1aS5wYWdlKjQwLHVp',
'LnBhZ2UqNDArNDApLm1hcCgoW2ksdyxzXSk9PmA8dHI+PHRkPiR7aXRlbUxpbmsoaS5pZCl9PC90ZD48dGQgY2xhc3M9IndyYXAiPjxiZGk+JHtlc2MoaS5u',
'YW1lKX08L2JkaT48L3RkPjx0ZD4ke3d9PC90ZD48dGQ+PGI+JHtmbXQocy5hdil9PC9iPjwvdGQ+PHRkPiR7Zm10KHMuaW5zcCl9PC90ZD48dGQ+JHtmbXQo',
'cy5yZXApfTwvdGQ+PHRkPiR7Zm10KHMuZGFtKX08L3RkPjx0ZD4ke2ZtdChzLmF2K3MuaW5zcCtzLnJlcCtzLmRhbSl9PC90ZD48dGQ+JHtwaWxsKHN0YXR1',
'cyhpLHcpKX08L3RkPjwvdHI+YCkuam9pbignJykpK3BnOwp9ClZJRVdTLnN0b2NrPSgpPT5gPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBjbGFzcz0icm93IiBz',
'dHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij48bGFiZWw+2KjYrdirPGlucHV0IGlkPSJxIiB2YWx1ZT0iJHtlc2ModWkucSl9Ij48L2xhYmVsPjxsYWJlbCBz',
'dHlsZT0iZmxleDowIDEgMTUwcHgiPtin2YTZhdiu2LLZhiR7d2hTZWwoJ2ZpbHRlcicsZmlsdGVyLHRydWUpfTwvbGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4',
'OjAgMSAxNTBweCI+2KfZhNit2KfZhNipPHNlbGVjdCBpZD0ic3RhdHVzIj48b3B0aW9uIHZhbHVlPSIiPtin2YTZg9mEPC9vcHRpb24+JHtPYmplY3QuZW50',
'cmllcyhTTkFNRSkubWFwKChbayx2XSk9PmA8b3B0aW9uIHZhbHVlPSIke2t9IiAke3VpLnN0YXR1cz09PWs/J3NlbGVjdGVkJzonJ30+JHt2fTwvb3B0aW9u',
'PmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PC9kaXY+PGRpdiBpZD0ibGlzdCI+JHtzdG9ja1RhYmxlKCl9PC9kaXY+PC9kaXY+YDsKZnVuY3Rpb24g',
'bG9nVGFibGUoKXsKICBjb25zdCBxPXVpLmhpc3RRLnRvTG93ZXJDYXNlKCksTD1bLi4uVFgsLi4uaGlzdC5zbGljZSgpLnJldmVyc2UoKSwuLi5QQVNULnNs',
'aWNlKCkucmV2ZXJzZSgpXS5maWx0ZXIobT0+IXF8fFttLmRhdGUsdG5hbWUobS50eXBlKSxtLnR5cGUsbS53aCxtLml0ZW0sQllbbS5pdGVtXT8uY29kZSxC',
'WVttLml0ZW1dPy5uYW1lLG0ucmVmLG0ucmVjdixtLmxvYyxtLnNlcmlhbF0uam9pbignICcpLnRvTG93ZXJDYXNlKCkuaW5jbHVkZXMocSkpLHBnPXBhZ2Vy',
'KEwubGVuZ3RoLDQwKTsKICByZXR1cm4gdGFibGUoWyfYp9mE2KrYp9ix2YrYricsJ9in2YTYrdix2YPYqScsJ9in2YTZhdiu2LLZhicsJ9in2YTYtdmG2YEn',
'LCfYp9mE2YjYtdmBJywn2KfZhNmD2YXZitipJywn2LHZgtmFINin2YTYpdiw2YYnLCfYp9mE2YXYs9iq2YTZhScsJ9in2YTZhdmI2YLYuScsJ9in2YTYs9mK',
'2LHZitin2YQnLCfYs9is2ZHZhNmH2KcnLCfYp9mE2KrYrdmC2YInXSxMLnNsaWNlKHVpLnBhZ2UqNDAsdWkucGFnZSo0MCs0MCkubWFwKG09Pntjb25zdCBj',
'PW0uaGlzdD8nJzpjaGVjayhtKSxzaWduZWQ9U3RyaW5nKG0ud3NpZykuc3RhcnRzV2l0aCgnWWVzJykmJlN0cmluZyhtLmVzaWcpLnN0YXJ0c1dpdGgoJ1ll',
'cycpO3JldHVybiBgPHRyPjx0ZD4ke2VzYyhtLmRhdGUpfTwvdGQ+PHRkPiR7dG5hbWUobS50eXBlKX08L3RkPjx0ZD4ke2VzYyhtLndofHwn4oCUJyl9PC90',
'ZD48dGQ+JHtpdGVtTGluayhtLml0ZW0pfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKEJZW20uaXRlbV0/Lm5hbWUpfTwvYmRpPjwvdGQ+PHRk',
'PiR7Zm10KG0ucXR5KX08L3RkPjx0ZD4ke2VzYyhtLnJlZil9PC90ZD48dGQ+JHtlc2MobS5yZWN2fHwnJyl9PC90ZD48dGQ+JHtlc2MobS5sb2MpfTwvdGQ+',
'PHRkPiR7ZXNjKG0uc2VyaWFsKX08L3RkPjx0ZD4ke20uYnk/YDxiZGk+JHtlc2MobS5ieSl9PC9iZGk+JHttLnRzP2A8ZGl2IGNsYXNzPSJtdXQiIHN0eWxl',
'PSJmb250LXNpemU6MTFweCI+JHtlc2MobS50cyl9PC9kaXY+YDonJ31gOic8c3BhbiBjbGFzcz0ibXV0Ij7igJQ8L3NwYW4+J308L3RkPjx0ZD4ke20uaGlz',
'dD8nPHNwYW4gY2xhc3M9Im11dCI+2LPYrNmEIDIwMjY8L3NwYW4+JzpgJHtjP2A8YnV0dG9uIGNsYXNzPSJwaWxsIHdhcm4iIHN0eWxlPSJib3JkZXI6MDtj',
'dXJzb3I6cG9pbnRlciIgZGF0YS1maXg9IiR7ZXNjKG0uaWQpfSI+JHtjfTwvYnV0dG9uPmA6JzxzcGFuIGNsYXNzPSJwaWxsIG9rIj7Ys9mE2YrZhTwvc3Bh',
'bj4nfSR7bS5zaGVldD8oR1M/YCA8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtZml4PSIke2VzYyhtLmlkKX0iPtiq2LnYr9mK2YQ8L2J1dHRvbj5gOicgPHNw',
'YW4gY2xhc3M9Im11dCI+2YXZhiDYp9mE2LTZitiqPC9zcGFuPicpOmA8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtZml4PSIke2VzYyhtLmlkKX0iPtiq2LnY',
'r9mK2YQ8L2J1dHRvbj4gJHtzaWduZWR8fCFuZWVkU2lnbihtKT8nJzpgIDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1zaWduPSIke2VzYyhtLmlkKX0iPtiq',
'2YUg2KfZhNiq2YjZgtmK2Lk8L2J1dHRvbj5gfSA8YnV0dG9uIGNsYXNzPSJidG4gYmFkIiBkYXRhLXZvaWQ9IiR7ZXNjKG0uaWQpfSI+2KXZhNi62KfYoTwv',
'YnV0dG9uPmB9YH08L3RkPjwvdHI+YH0pLmpvaW4oJycpKStwZzsKfQpWSUVXUy5sb2c9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ci',
'IHN0eWxlPSJtYXJnaW4tYm90dG9tOjEwcHgiPjxsYWJlbD7YqNit2Ksg2KjYp9mE2LXZhtmBINij2Ygg2LHZgtmFINin2YTYpdiw2YYg2KPZiCDYp9mE2YXY',
's9iq2YTZhSDYo9mIINin2YTZhdmI2YLYuSDYo9mIINin2YTYs9mK2LHZitin2YQ8aW5wdXQgaWQ9Imhpc3RRIiB2YWx1ZT0iJHtlc2ModWkuaGlzdFEpfSI+',
'PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjc3ZMb2ciPtiq2LXYr9mK2LEg2KfZhNiz2KzZhDwvYnV0dG9uPjwvZGl2PjxkaXYgaWQ9',
'Imxpc3QiPiR7bG9nVGFibGUoKX08L2Rpdj48L2Rpdj5gOwpmdW5jdGlvbiByZXBvcnQoKXsKICBjb25zdCB5PXVpLm1vbnRoLnNsaWNlKDAsNCksbW89K3Vp',
'Lm1vbnRoLnNsaWNlKDUpLGFnZz17fTsKICBmb3IoY29uc3QgbSBvZiBtb3ZlcygpKXtpZih1aS5yZXBXaCYmbS53aCE9PXVpLnJlcFdoKWNvbnRpbnVlO2lm',
'KG0udHlwZSE9PSdJc3N1ZScmJm0udHlwZSE9PSdSZXR1cm4gdG8gU3RvY2snKWNvbnRpbnVlO2lmKCFtLmRhdGUuc3RhcnRzV2l0aCh5KXx8bS5kYXRlLnNs',
'aWNlKDAsNyk+dWkubW9udGgpY29udGludWU7Y29uc3QgYT1hZ2dbbS5pdGVtXXx8KGFnZ1ttLml0ZW1dPXtpc3M6MCxyZXQ6MCx5dGQ6MH0pLHE9bnVtKG0u',
'cXR5KTthLnl0ZCs9bS50eXBlPT09J0lzc3VlJz9xOi1xO2lmKG0uZGF0ZS5zdGFydHNXaXRoKHVpLm1vbnRoKSltLnR5cGU9PT0nSXNzdWUnP2EuaXNzKz1x',
'OmEucmV0Kz1xfQogIHJldHVybiBPYmplY3QuZW50cmllcyhhZ2cpLmZpbHRlcigoW2lkXSk9PkJZW2lkXSkubWFwKChbaWQsYV0pPT57Y29uc3QgaT1CWVtp',
'ZF0sYXZnPWEueXRkL21vLHN0PWF2KGlkLHVpLnJlcFdoKSxjb3Zlcj1hdmc+MD9zdC9hdmc6bnVsbDtyZXR1cm57aSwuLi5hLG5ldDphLmlzcy1hLnJldCxh',
'dmcsc3QsY292ZXIsZmxhZzphdmc8PTA/Jyc6c3Q8PTA/J9in2LfZhNioINmB2YjYsdmL2KcnOmNvdmVyPExFQUQ/J9in2LfZhNioINmC2LHZitio2YvYpyc6',
'Jyd9fSkuc29ydCgoYSxiKT0+Yi5uZXQtYS5uZXR8fGIueXRkLWEueXRkKTsKfQpWSUVXUy5yZXA9KCk9PnsKICBjb25zdCBSPXJlcG9ydCgpLHN1bT1rPT5S',
'LnJlZHVjZSgocyxyKT0+cytyW2tdLDApLHJlPVIuZmlsdGVyKHI9PnIuZmxhZykubGVuZ3RoLHBnPXBhZ2VyKFIubGVuZ3RoLDMwKTsKICByZXR1cm4gYDxk',
'aXYgY2xhc3M9ImNhcmQgZ3JpZCI+PGRpdiBjbGFzcz0icm93Ij48bGFiZWw+2KfZhNi02YfYsTxpbnB1dCB0eXBlPSJtb250aCIgaWQ9Im1vbnRoIiB2YWx1',
'ZT0iJHtlc2ModWkubW9udGgpfSI+PC9sYWJlbD48bGFiZWw+2KfZhNmF2K7YstmGJHt3aFNlbCgncmVwV2gnLHVpLnJlcFdoLHRydWUpfTwvbGFiZWw+PGJ1',
'dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY3N2UmVwIj7Yqti12K/ZitixINin2YTYqtmC2LHZitixPC9idXR0b24+PC9kaXY+PC9kaXY+CiAgPGRpdiBj',
'bGFzcz0iZ3JpZCBnNCI+JHtbWyfYpdis2YXYp9mE2Yog2KfZhNi12LHZgScsc3VtKCdpc3MnKV0sWyfZhdix2KrYrNi52KfYqiDYtdin2YTYrdipJyxzdW0o',
'J3JldCcpXSxbJ9i12KfZgdmKINmF2YbYsCDYqNiv2KfZitipINin2YTYs9mG2KknLHN1bSgneXRkJyldLFsn2KPYtdmG2KfZgSDYqtit2KrYp9isINi32YTY',
'qCcscmVdXS5tYXAoKFtsLHZdKT0+YDxkaXYgY2xhc3M9ImNhcmQga3BpIj48c3Bhbj4ke2x9PC9zcGFuPjxiPiR7Zm10KHYpfTwvYj48L2Rpdj5gKS5qb2lu',
'KCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIj4ke3RhYmxlKFsn2KfZhNmD2YjYrycsJ9in2YTZiNi12YEnLCfYtdix2YEg2KfZhNi02YfYsScsJ9mF',
'2LHYqtis2LknLCfYtdin2YHZiicsJ9mF2YbYsCDYqNiv2KfZitipINin2YTYs9mG2KknLCfYp9mE2YXYqtmI2LPYtyDYp9mE2LTZh9ix2YonLCfYp9mE2LHY',
'tdmK2K8nLCfYtNmH2YjYsSDYp9mE2KrYuti32YrYqScsJ9iq2YbYqNmK2Ycg2KfZhNi32YTYqCddLFIuc2xpY2UodWkucGFnZSozMCx1aS5wYWdlKjMwKzMw',
'KS5tYXAocj0+YDx0cj48dGQ+JHtpdGVtTGluayhyLmkuaWQpfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKHIuaS5uYW1lKX08L2JkaT48L3Rk',
'Pjx0ZD4ke2ZtdChyLmlzcyl9PC90ZD48dGQ+JHtmbXQoci5yZXQpfTwvdGQ+PHRkPjxiPiR7Zm10KHIubmV0KX08L2I+PC90ZD48dGQ+JHtmbXQoci55dGQp',
'fTwvdGQ+PHRkPiR7Zm10KHIuYXZnKX08L3RkPjx0ZD4ke2ZtdChyLnN0KX08L3RkPjx0ZD4ke3IuY292ZXI9PW51bGw/J+KAlCc6Zm10KE1hdGgucm91bmQo',
'ci5jb3ZlcioxMCkvMTApfTwvdGQ+PHRkPiR7ci5mbGFnP2A8c3BhbiBjbGFzcz0icGlsbCBsb3ciPiR7ci5mbGFnfTwvc3Bhbj5gOicnfTwvdGQ+PC90cj5g',
'KS5qb2luKCcnKSwn2YTYpyDZitmI2KzYryDYtdix2YEg2KPZiCDYp9ix2KrYrNin2Lkg2YHZiiDZh9iw2Ycg2KfZhNmB2KrYsdipJyl9JHtwZ308cCBjbGFz',
'cz0ibXV0Ij7Ytdin2YHZiiDYp9mE2KfYs9iq2YfZhNin2YMgPSDYp9mE2LXYsdmBIOKIkiDYp9mE2YXYsdiq2KzYuSDYp9mE2LXYp9mE2K0uIMKr2KfYt9mE',
'2Kgg2YLYsdmK2KjZi9inwrsg2LnZhtiv2YXYpyDYqti62LfZiiDYp9mE2YPZhdmK2Kkg2KPZgtmEINmF2YYgJHtMRUFEfSDYtNmH2LEgKNmF2K/YqSDYp9mE',
'2KrZiNix2YrYryDYp9mE2YXZgdiq2LHYttipINmB2Yog2KfZhNi02YrYqikuPC9wPjwvZGl2PmA7Cn07ClZJRVdTLnRvb2xzPSgpPT5gPGRpdiBjbGFzcz0i',
'Y2FyZCBncmlkIj48aDI+2KrYs9mE2YrZhSDYudmH2K/YqTwvaDI+PGZvcm0gaWQ9InRvb2xGb3JtIiBjbGFzcz0iZm9ybSI+JHtmaWVsZCgnY29kZScsJ9mD',
'2YjYryDYp9mE2KPYr9in2KknLHVpLnRwcmU/LmNvZGV8fCcnLCd0ZXh0JywnbGlzdD0idGNvZGVzIicpfSR7dGNEYXRhbGlzdCgpfSR7ZmllbGQoJ25hbWUn',
'LCfYp9mE2KPYr9in2KkgLyDYp9mE2KzZh9in2LInLHVpLnRwcmU/Lm5hbWV8fCcnLCd0ZXh0JywncmVxdWlyZWQnKX0ke2ZpZWxkKCdzZXJpYWwnLCfYp9mE',
'2LHZgtmFINin2YTYqtiz2YTYs9mE2YonLCcnKX0ke3BlcnNvbignd2hvJywn2KfZhNmF2LPYqtmE2YUnLCdFbGVjdHJpY2FsIFRlYW0nKX08bGFiZWw+2KfZ',
'hNmF2K7YstmGJHt3aFNlbCgnd2gnLCdBQkVTTycpfTwvbGFiZWw+JHtmaWVsZCgnZGF0ZScsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScsdG9kYXkoKSwnZGF0',
'ZScsJ3JlcXVpcmVkJyl9JHtmaWVsZCgnZHVlJywn2YXZiNi52K8g2KfZhNil2LHYrNin2Lkg2KfZhNmF2KrZiNmC2LknLCcnLCdkYXRlJyl9JHtmaWVsZCgn',
'cmVmJywn2LHZgtmFINin2YTYpdiw2YYnLCcnKX08YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7Yqtiz2KzZitmEINin2YTYudmH2K/YqTwvYnV0dG9uPjwvZm9y',
'bT48L2Rpdj4KPGRpdiBjbGFzcz0iY2FyZCI+JHt0YWJsZShbJ9in2YTYo9iv2KfYqScsJ9in2YTYs9mK2LHZitin2YQnLCfYp9mE2YXYs9iq2YTZhScsJ9in',
'2YTZhdiu2LLZhicsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScsJ9in2YTZhdiv2Kkg2KjYp9mE2KPZitin2YUnLCfYp9mE2K3Yp9mE2KknLCcnXSxbLi4uZXh0',
'cmEudG9vbHNdLnNvcnQoKGEsYik9PmIuZGF0ZS5sb2NhbGVDb21wYXJlKGEuZGF0ZSkpLm1hcCh0PT57Y29uc3QgZGF5cz1NYXRoLnJvdW5kKChuZXcgRGF0',
'ZSh0LmJhY2t8fHRvZGF5KCkpLW5ldyBEYXRlKHQuZGF0ZSkpLzg2NGU1KSxsYXRlPSF0LmJhY2smJnQuZHVlJiZ0LmR1ZTx0b2RheSgpO3JldHVybiBgPHRy',
'Pjx0ZD48YmRpPiR7ZXNjKHQubmFtZSl9PC9iZGk+IDxzcGFuIGNsYXNzPSJtdXQiPiR7ZXNjKHQuY29kZSl9PC9zcGFuPjwvdGQ+PHRkPiR7ZXNjKHQuc2Vy',
'aWFsKX08L3RkPjx0ZD4ke2VzYyh0Lndobyl9PC90ZD48dGQ+JHtlc2ModC53aCl9PC90ZD48dGQ+JHtlc2ModC5kYXRlKX08L3RkPjx0ZD4ke2RheXN9PC90',
'ZD48dGQ+PHNwYW4gY2xhc3M9InBpbGwgJHt0LmJhY2s/J29rJzpsYXRlPydsb3cnOid3YXJuJ30iPiR7dC5iYWNrPyfYsdis2LnYqiAnK2VzYyh0LmJhY2sp',
'OmxhdGU/J9mF2KrYo9iu2LHYqSc6J9mB2Yog2KfZhNi52YfYr9ipJ308L3NwYW4+PC90ZD48dGQ+JHt0LmJhY2s/Jyc6YDxidXR0b24gY2xhc3M9ImJ0biIg',
'ZGF0YS1iYWNrPSIke2VzYyh0LmlkKX0iPtin2LPYqtmE2KfZhTwvYnV0dG9uPmB9PC90ZD48L3RyPmB9KS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDYudmH',
'2K8g2YXYs9is2YTYqSDYqNi52K8nKX08L2Rpdj5gOwoKLyogLS0tLS0tLS0tLSB0b29scyBjYXRhbG9nICjYrNix2K8g2KfZhNi52K/YqSkgLS0tLS0tLS0t',
'LSAqLwpjb25zdCB0Y05vPSgpPT4nVC0nK1N0cmluZyhNYXRoLm1heCgwLC4uLmV4dHJhLnRjYXQubWFwKHU9PnBhcnNlSW50KFN0cmluZyh1Lm5vKS5yZXBs',
'YWNlKC9cRC9nLCcnKSl8fDApKSsxKS5wYWRTdGFydCg0LCcwJyk7CmNvbnN0IHRjUGF5PXU9PidCRU5CQU58VE9PTHwnK3Uubm87CmNvbnN0IHRjT3V0PXU9',
'PmV4dHJhLnRvb2xzLmZpbmQodD0+dC5jb2RlPT09dS5ubyYmIXQuYmFjayk7CmNvbnN0IHRjVW5pdHM9KCk9PmV4dHJhLnRjYXQuc2xpY2UoKS5zb3J0KChh',
'LGIpPT5TdHJpbmcoYS5pdGVtKS5sb2NhbGVDb21wYXJlKFN0cmluZyhiLml0ZW0pLCdhcicpfHxTdHJpbmcoYS5ubykubG9jYWxlQ29tcGFyZShTdHJpbmco',
'Yi5ubykpKTsKY29uc3QgdGNNYXRjaD0odSxxKT0+IXF8fFt1Lm5vLHUuaXRlbSx1Lm1vZGVsLHUubG9jLHUuY29udGVudHMsdS5ub3Rlcyx1LmNvbmRdLmpv',
'aW4oJyAnKS50b0xvd2VyQ2FzZSgpLmluY2x1ZGVzKFN0cmluZyhxKS50b0xvd2VyQ2FzZSgpKTsKY29uc3QgdGNQaWVjZXM9dT0+KG51bSh1LnBpZWNlcyl8',
'fDEpKihudW0odS5xdHkpfHwxKTsKZnVuY3Rpb24gdGNUYWJsZSgpewogIGNvbnN0IGFsbD10Y1VuaXRzKCksTD1hbGwuZmlsdGVyKHU9PnRjTWF0Y2godSx1',
'aS50cSkpLHBnPXBhZ2VyKEwubGVuZ3RoLDMwKTsKICBjb25zdCBUPXtpdGVtczpuZXcgU2V0KEwubWFwKHU9PnUuaXRlbSkpLnNpemUsdW5pdHM6TC5sZW5n',
'dGgscGllY2VzOkwucmVkdWNlKChzLHUpPT5zK3RjUGllY2VzKHUpLDApLG91dDpMLmZpbHRlcih0Y091dCkubGVuZ3RofTsKICBsZXQgbGFzdD1udWxsOwog',
'IGNvbnN0IGJvZHk9TC5zbGljZSh1aS5wYWdlKjMwLHVpLnBhZ2UqMzArMzApLm1hcCh1PT57CiAgICBsZXQgaD0nJztpZih1Lml0ZW0hPT1sYXN0KXtsYXN0',
'PXUuaXRlbTtjb25zdCBnPWFsbC5maWx0ZXIoeD0+eC5pdGVtPT09dS5pdGVtKTtoPWA8dHIgY2xhc3M9ImdycCI+PHRkIGNvbHNwYW49IjciPjxiPjxiZGk+',
'JHtlc2ModS5pdGVtKX08L2JkaT48L2I+IDxzcGFuIGNsYXNzPSJtdXQiPsK3ICR7Zy5sZW5ndGh9INi32YLZhSAvINmI2K3Yr9ipIMK3ICR7Zy5yZWR1Y2Uo',
'KHMseCk9PnMrdGNQaWVjZXMoeCksMCl9INmC2LfYudipPC9zcGFuPjwvdGQ+PC90cj5gfQogICAgY29uc3Qgbz10Y091dCh1KTsKICAgIHJldHVybiBoK2A8',
'dHI+PHRkIGRpcj0ibHRyIj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtdGN2aWV3PSIke2VzYyh1LmlkKX0iPiR7ZXNjKHUubm8pfTwvYnV0dG9uPjwvdGQ+',
'PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKHUubW9kZWx8fCfigJQnKX08L2JkaT48L3RkPjx0ZD4ke2VzYyh1LnBpZWNlcyl9PC90ZD48dGQ+JHtlc2Mo',
'dS5xdHkpfTwvdGQ+PHRkPjxiZGk+JHtlc2ModS5sb2MpfTwvYmRpPjwvdGQ+PHRkPiR7ZXNjKHUuY29uZCl9PC90ZD48dGQ+PHNwYW4gY2xhc3M9InBpbGwg',
'JHtvPyd3YXJuJzonb2snfSI+JHtvPyfZhdi5ICcrZXNjKG8ud2hvKTon2YXYqtin2K0nfTwvc3Bhbj48L3RkPjwvdHI+YH0pLmpvaW4oJycpOwogIHJldHVy',
'biBgPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbTo4cHgiPjxzcGFuIGNsYXNzPSJwaWxsIj4ke1QuaXRlbXN9INi12YbZgTwvc3Bhbj48',
'c3BhbiBjbGFzcz0icGlsbCI+JHtULnVuaXRzfSDYt9mC2YUgLyDZiNit2K/YqTwvc3Bhbj48c3BhbiBjbGFzcz0icGlsbCI+JHtULnBpZWNlc30g2YLYt9i5',
'2Kk8L3NwYW4+PHNwYW4gY2xhc3M9InBpbGwgd2FybiI+JHtULm91dH0g2YHZiiDYp9mE2LnZh9iv2Kk8L3NwYW4+PC9kaXY+YCt0YWJsZShbJ9in2YTZg9mI',
'2K8nLCfYp9mE2LfZgtmFIC8g2KfZhNmG2YjYuScsJ9i52K/YryDYp9mE2YLYt9i5Jywn2KfZhNi52K/YrycsJ9in2YTZhdmI2YLYuScsJ9in2YTYrdin2YTY',
'qScsJ9in2YTYqtmI2YHYsSddLGJvZHksJ9mE2Kcg2KrZiNis2K8g2LnYr9ipINio2LnYry4g2KfYs9iq2YjYsdiv2Yog2KfZhNmC2KfYptmF2Kkg2KPZiCDY',
'o9i22YrZgdmKINi32YLZhScpK3BnOwp9ClZJRVdTLnRjYXQ9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4t',
'Ym90dG9tOjEwcHgiPjxsYWJlbCBzdHlsZT0iZmxleDoyIDEgMjIwcHgiPtio2K3YqyDYqNin2YTZg9mI2K8g2KPZiCDYp9mE2LXZhtmBINij2Ygg2KfZhNmG',
'2YjYuSDYo9mIINin2YTZhdmI2YLYuTxpbnB1dCBpZD0idHEiIHZhbHVlPSIke2VzYyh1aS50cSl9Ij48L2xhYmVsPjxsYWJlbCBjbGFzcz0iYnRuIHByaSIg',
'c3R5bGU9ImZsZXg6MCAwIGF1dG87Zm9udC1zaXplOjE0cHg7Y29sb3I6dmFyKC0tYWNjZmcpIj7wn5O3INi12YjZkdixIFFSPGlucHV0IGlkPSJzaG90IiB0',
'eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGNhcHR1cmU9ImVudmlyb25tZW50IiBoaWRkZW4+PC9sYWJlbD48L2Rpdj4KPGRpdiBjbGFzcz0icm93IiBz',
'dHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij48YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idGNpbXAiPtin2LPYqtmK2LHYp9ivINmC2KfYptmF',
'2Kk8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJ0Y25ldyI+KyDYt9mC2YUgLyDZgti32LnYqTwvYnV0dG9uPjxidXR0b24gY2xhc3M9',
'ImJ0biIgZGF0YS1hY3Q9InRjY3N2Ij7Yqti12K/ZitixIENTVjwvYnV0dG9uPiR7d2luZG93LmNsYXVkZT8nJzonPGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRh',
'LWFjdD0idGNscHJpbnQiPti32KjYp9i52Kkg2YXZhNi12YLYp9iqIFFSPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGNjcHJpbnQi',
'Pti32KjYp9i52Kkg2YjYsdmC2Kkg2KfZhNis2LHYrzwvYnV0dG9uPid9PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGNsd29yZCI+2YXZhNi12YLY',
'p9iqIFFSIChXb3JkKTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRjY3dvcmQiPtmI2LHZgtipINin2YTYrNix2K8gKFdvcmQpPC9i',
'dXR0b24+PC9kaXY+PGRpdiBpZD0ibGlzdCI+JHt0Y1RhYmxlKCl9PC9kaXY+PC9kaXY+YDsKY29uc3QgdGNEYXRhbGlzdD0oKT0+YDxkYXRhbGlzdCBpZD0i',
'dGNvZGVzIj4ke2V4dHJhLnRjYXQubWFwKHU9PmA8b3B0aW9uIHZhbHVlPSIke2VzYyh1Lm5vKX0iPiR7ZXNjKHUuaXRlbSsnICcrdS5tb2RlbCl9PC9vcHRp',
'b24+YCkuam9pbignJyl9PC9kYXRhbGlzdD5gOwpmdW5jdGlvbiB0Y1ZpZXcoaWQpewogIGNvbnN0IHU9ZXh0cmEudGNhdC5maW5kKHg9PnguaWQ9PT1pZCk7',
'aWYoIXUpcmV0dXJuO2NvbnN0IG89dGNPdXQodSk7CiAgJCgnI2RsZycpLmNsYXNzTmFtZT0nJzsKICAkKCcjZGxnJykuaW5uZXJIVE1MPWA8ZGl2IGNsYXNz',
'PSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbiI+PGgyIGRpcj0ibHRyIj4ke2VzYyh1Lm5vKX08L2gyPjxidXR0b24gY2xhc3M9',
'ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7Ypdi62YTYp9mCPC9idXR0b24+PC9kaXY+PGRpdiBzdHlsZT0idGV4dC1hbGlnbjpjZW50ZXIiIGlkPSJ0Y1FyIj48',
'L2Rpdj4KPHA+PGI+PGJkaT4ke2VzYyh1Lml0ZW0pfTwvYmRpPjwvYj48YnI+PGJkaT4ke2VzYyh1Lm1vZGVsKX08L2JkaT48L3A+PHVsIGNsYXNzPSJsaXN0',
'Ij48bGk+PHNwYW4+2LnYr9ivINin2YTZgti32Lkg2YHZiiDYp9mE2LfZgtmFPC9zcGFuPjxiPiR7ZXNjKHUucGllY2VzKX08L2I+PC9saT48bGk+PHNwYW4+',
'2LnYr9ivINin2YTYo9i32YLZhSDYp9mE2YXYqti32KfYqNmC2Kk8L3NwYW4+PGI+JHtlc2ModS5xdHkpfTwvYj48L2xpPjxsaT48c3Bhbj7Yp9mE2YXZiNmC',
'2Lk8L3NwYW4+PGI+PGJkaT4ke2VzYyh1LmxvY3x8J+KAlCcpfTwvYmRpPjwvYj48L2xpPjxsaT48c3Bhbj7Yp9mE2K3Yp9mE2Kk8L3NwYW4+PGI+JHtlc2Mo',
'dS5jb25kKX08L2I+PC9saT48bGk+PHNwYW4+2KfZhNiq2YjZgdixPC9zcGFuPjxiPiR7bz8n2YXYuSAnK2VzYyhvLndobykrJyDZhdmG2LAgJytlc2Moby5k',
'YXRlKTon2YXYqtin2K0nfTwvYj48L2xpPjwvdWw+CiR7dS5jb250ZW50cz9gPHA+PGI+2YXYrdiq2YjZitin2Kog2KfZhNi32YLZhTo8L2I+PGJyPjxiZGkg',
'c3R5bGU9IndoaXRlLXNwYWNlOnByZS13cmFwIj4ke2VzYyh1LmNvbnRlbnRzKX08L2JkaT48L3A+YDonJ30ke3Uubm90ZXM/YDxwIGNsYXNzPSJtdXQiPjxi',
'ZGk+JHtlc2ModS5ub3Rlcyl9PC9iZGk+PC9wPmA6Jyd9CjxkaXYgY2xhc3M9InJvdyI+JHtvPycnOmA8YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLXRj',
'cGFzcz0iJHtlc2MoaWQpfSI+2KrYs9mE2YrZhSDYudmH2K/YqTwvYnV0dG9uPmB9PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXRjZWRpdD0iJHtlc2MoaWQp',
'fSI+2KrYudiv2YrZhDwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS10Y3BuZz0iJHtlc2MoaWQpfSI+2K3Zgdi4INi12YjYsdipIFFSPC9idXR0',
'b24+JHt3aW5kb3cuY2xhdWRlPycnOmA8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtdGNwcm49IiR7ZXNjKGlkKX0iPti32KjYp9i52Kkg2KfZhNmF2YTYtdmC',
'PC9idXR0b24+YH08YnV0dG9uIGNsYXNzPSJidG4gYmFkIiBkYXRhLXRjZGVsPSIke2VzYyhpZCl9Ij7Yrdiw2YE8L2J1dHRvbj48L2Rpdj5gOwogICQoJyN0',
'Y1FyJykuYXBwZW5kKHFyQ2FudmFzKHRjUGF5KHUpLDIyMCkpOwogIGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFsKCk7Cn0KZnVuY3Rp',
'b24gdGNFZGl0KGlkKXsKICBjb25zdCB1PWlkP2V4dHJhLnRjYXQuZmluZCh4PT54LmlkPT09aWQpOm51bGwsZD11fHx7aXRlbTonJyxtb2RlbDonJyxwaWVj',
'ZXM6MSxxdHk6MSxsb2M6JycsY29uZDpDT05EU1swXSxjb250ZW50czonJyxub3RlczonJ307CiAgY29uc3QgY29uZHM9Q09ORFMuaW5jbHVkZXMoZC5jb25k',
'KT9DT05EUzpbZC5jb25kLC4uLkNPTkRTXTsKICAkKCcjZGxnJykuY2xhc3NOYW1lPScnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxoMj4ke3U/J9iq2LnY',
'r9mK2YQgJytlc2ModS5ubyk6J9i32YLZhSAvINmC2LfYudipINis2K/Zitiv2KknfTwvaDI+PGZvcm0gaWQ9InRjRm9ybSIgZGF0YS1pZD0iJHt1P2VzYyh1',
'LmlkKTonJ30iIGNsYXNzPSJmb3JtIj4ke2ZpZWxkKCdpdGVtJywn2KfZhNi12YbZgSAo2YXYq9in2YQ6INmF2YHYp9iq2YrYrSDYqNmE2K/ZiiknLGQuaXRl',
'bSwndGV4dCcsJ3JlcXVpcmVkIGxpc3Q9InRjaXRlbXMiIG1heGxlbmd0aD0iMTIwIicpfTxkYXRhbGlzdCBpZD0idGNpdGVtcyI+JHtbLi4ubmV3IFNldChl',
'eHRyYS50Y2F0Lm1hcCh4PT54Lml0ZW0pKV0ubWFwKHg9PmA8b3B0aW9uIHZhbHVlPSIke2VzYyh4KX0iPmApLmpvaW4oJycpfTwvZGF0YWxpc3Q+JHtmaWVs',
'ZCgnbW9kZWwnLCfYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK2YQgLyDYsdmC2YUg2KfZhNi32YLZhScsZC5tb2RlbCwndGV4dCcsJ21heGxlbmd0aD0iMTIw',
'IicpfSR7ZmllbGQoJ3BpZWNlcycsJ9i52K/YryDYp9mE2YLYt9i5INmB2Yog2KfZhNi32YLZhScsZC5waWVjZXMsJ251bWJlcicsJ21pbj0iMSIgcmVxdWly',
'ZWQnKX0ke2ZpZWxkKCdxdHknLCfYudiv2K8g2KfZhNij2LfZgtmFINin2YTZhdiq2LfYp9io2YLYqScsZC5xdHksJ251bWJlcicsJ21pbj0iMSIgcmVxdWly',
'ZWQnKX0ke2ZpZWxkKCdsb2MnLCfYp9mE2YXZiNmC2LknLGQubG9jLCd0ZXh0JywnbWF4bGVuZ3RoPSIxMjAiJyl9PGxhYmVsPtin2YTYrdin2YTYqTxzZWxl',
'Y3QgbmFtZT0iY29uZCI+JHtjb25kcy5tYXAoYz0+YDxvcHRpb24gJHtjPT09ZC5jb25kPydzZWxlY3RlZCc6Jyd9PiR7ZXNjKGMpfTwvb3B0aW9uPmApLmpv',
'aW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsIHN0eWxlPSJncmlkLWNvbHVtbjoxLy0xIj7Zhdit2KrZiNmK2KfYqiDYp9mE2LfZgtmFICjYp9mE2YXZ',
'gtin2LPYp9iqINij2Ygg2KfZhNio2YbZiNivKTx0ZXh0YXJlYSBuYW1lPSJjb250ZW50cyIgcm93cz0iMyIgbWF4bGVuZ3RoPSIxNTAwIj4ke2VzYyhkLmNv',
'bnRlbnRzKX08L3RleHRhcmVhPjwvbGFiZWw+JHtmaWVsZCgnbm90ZXMnLCfZhdmE2KfYrdi42KfYqicsZC5ub3RlcywndGV4dCcsJ21heGxlbmd0aD0iMzAw',
'IicpfTxkaXYgY2xhc3M9InJvdyIgc3R5bGU9ImdyaWQtY29sdW1uOjEvLTEiPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtit2YHYuDwvYnV0dG9uPjxidXR0',
'b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2YTYutin2KE8L2J1dHRvbj48L2Rpdj48L2Zvcm0+YDsKICBpZighJCgn',
'I2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dNb2RhbCgpOwp9CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZT0+e2NvbnN0IGY9',
'ZS50YXJnZXQ7aWYoZi5pZCE9PSd0Y0Zvcm0nKXJldHVybjtlLnByZXZlbnREZWZhdWx0KCk7Y29uc3QgYnRuPWYucXVlcnlTZWxlY3RvcignYnV0dG9uLnBy',
'aScpO2lmKGJ0bi5kaXNhYmxlZClyZXR1cm47CiAgY29uc3Qgdj1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGYpKSxvbGQ9Zi5kYXRhc2V0Lmlk',
'P2V4dHJhLnRjYXQuZmluZCh4PT54LmlkPT09Zi5kYXRhc2V0LmlkKTpudWxsOwogIGNvbnN0IGRvYz17bm86b2xkPy5ub3x8dGNObygpLGl0ZW06di5pdGVt',
'LnRyaW0oKSxtb2RlbDp2Lm1vZGVsLnRyaW0oKSxwaWVjZXM6TWF0aC5tYXgoMSxudW0odi5waWVjZXMpfHwxKSxxdHk6TWF0aC5tYXgoMSxudW0odi5xdHkp',
'fHwxKSxsb2M6di5sb2MudHJpbSgpLGNvbmQ6di5jb25kLGNvbnRlbnRzOnYuY29udGVudHMudHJpbSgpLG5vdGVzOnYubm90ZXMudHJpbSgpfTsKICBpZigh',
'ZG9jLml0ZW0pcmV0dXJuIHRvYXN0KCfYp9mD2KrYqNmKINin2LPZhSDYp9mE2LXZhtmBJyk7YnRuLmRpc2FibGVkPXRydWU7CiAgaWYoYXdhaXQgd3JpdGUo',
'J3RjYXQnLG9sZD8uaWR8fHVpZCgndGMnKSxkb2MpKXskKCcjZGxnJykuY2xvc2UoKTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYp9mE2K3Zgdi4ICcrZG9jLm5v',
'KX1lbHNlIGJ0bi5kaXNhYmxlZD1mYWxzZX0pOwovKiAtLS0tIGltcG9ydCAtLS0tICovCmNvbnN0IFRDSD17aXRlbTpbJ9in2YTYtdmG2YEnLCfYp9mE2KPY',
'r9in2KknLCfYp9mE2KfYs9mFJywn2KfZhNmI2LXZgScsJ9in2LPZhSDYp9mE2LXZhtmBJywnaXRlbScsJ25hbWUnLCd0b29sJywnZGVzY3JpcHRpb24nXSxt',
'b2RlbDpbJ9in2YTZhtmI2LknLCfYp9mE2YXZiNiv2YrZhCcsJ9in2YTYt9mC2YUnLCfYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK2YQnLCdtb2RlbCcsJ3R5',
'cGUnLCdzZXQnXSxwaWVjZXM6WyfYudiv2K8g2KfZhNmC2LfYuScsJ9in2YTZgti32LknLCfYudiv2K8g2KfZhNmF2YHYp9iq2YrYrScsJ3BpZWNlcycsJ3Bh',
'cnRzJ10scXR5Olsn2KfZhNi52K/YrycsJ9in2YTZg9mF2YrYqScsJ9i52K/YryDYp9mE2KPYt9mC2YUnLCdxdHknLCdxdWFudGl0eScsJ2NvdW50J10sbG9j',
'Olsn2KfZhNmF2YjZgti5Jywn2KfZhNmF2YPYp9mGJywn2YXZg9in2YYg2KfZhNiq2K7YstmK2YYnLCdsb2MnLCdsb2NhdGlvbiddLGNvbmQ6WyfYp9mE2K3Y',
'p9mE2KknLCdjb25kJywnY29uZGl0aW9uJ10sY29udGVudHM6WyfYp9mE2YXYrdiq2YjZitin2KonLCfYp9mE2YXZgtin2LPYp9iqJywn2KfZhNiq2YHYp9i1',
'2YrZhCcsJ2NvbnRlbnRzJywnc2l6ZXMnLCdkZXRhaWxzJ10sbm90ZXM6WyfZhdmE2KfYrdi42KfYqicsJ25vdGVzJywncmVtYXJrcyddLG5vOlsn2KfZhNmD',
'2YjYrycsJ9mD2YjYryDYp9mE2KPYr9in2KknLCdjb2RlJywnbm8nLCdpZCddfTsKY29uc3QgVENPUkQ9WydpdGVtJywnbW9kZWwnLCdwaWVjZXMnLCdxdHkn',
'LCdsb2MnLCdjb25kJywnY29udGVudHMnLCdub3RlcyddOwpmdW5jdGlvbiBwYXJzZVJvd3ModGV4dCl7CiAgdGV4dD1TdHJpbmcodGV4dCkucmVwbGFjZSgv',
'Xlx1RkVGRi8sJycpO2NvbnN0IGZpcnN0PXRleHQuc3BsaXQoL1xyP1xuLyw2KS5zb3J0KChhLGMpPT5jLnNwbGl0KCdcdCcpLmxlbmd0aC1hLnNwbGl0KCdc',
'dCcpLmxlbmd0aClbMF0sY250PWM9PmZpcnN0LnNwbGl0KGMpLmxlbmd0aC0xLGRlbD1jbnQoJ1x0Jyk+PTE/J1x0JzpjbnQoJzsnKT5jbnQoJywnKT8nOyc6',
'JywnOwogIGNvbnN0IHJvd3M9W107bGV0IHI9W10sZj0nJyxxPWZhbHNlOwogIGZvcihsZXQgaT0wO2k8dGV4dC5sZW5ndGg7aSsrKXtjb25zdCBjPXRleHRb',
'aV07CiAgICBpZihxKXtpZihjPT09JyInKXtpZih0ZXh0W2krMV09PT0nIicpe2YrPSciJztpKyt9ZWxzZSBxPWZhbHNlfWVsc2UgZis9Y30KICAgIGVsc2Ug',
'aWYoYz09PSciJyYmZj09PScnKXE9dHJ1ZTsKICAgIGVsc2UgaWYoYz09PWRlbCl7ci5wdXNoKGYpO2Y9Jyd9CiAgICBlbHNlIGlmKGM9PT0nXG4nfHxjPT09',
'J1xyJyl7aWYoYz09PSdccicmJnRleHRbaSsxXT09PSdcbicpaSsrO3IucHVzaChmKTtmPScnO2lmKHIuc29tZSh4PT54LnRyaW0oKSkpcm93cy5wdXNoKHIp',
'O3I9W119CiAgICBlbHNlIGYrPWN9CiAgci5wdXNoKGYpO2lmKHIuc29tZSh4PT54LnRyaW0oKSkpcm93cy5wdXNoKHIpO3JldHVybiByb3dzfQpsZXQgdGNJ',
'bXA9bnVsbCx0Y1Jvd3M9bnVsbDsKZnVuY3Rpb24gdGNCdWlsZCh0ZXh0LHNwbGl0KXsKICBjb25zdCByb3dzPXRjUm93cyYmdGV4dD09PXRjVHN2KHRjUm93',
'cyk/dGNSb3dzLm1hcChyPT5yLnNsaWNlKCkpOnBhcnNlUm93cyh0ZXh0KTtpZighcm93cy5sZW5ndGgpcmV0dXJue3VuaXRzOltdLHNraXBwZWQ6MCxkdXA6',
'MH07CiAgY29uc3Qgbm9ybT1zPT5TdHJpbmcocykudHJpbSgpLnRvTG93ZXJDYXNlKCkucmVwbGFjZSgvXHMrL2csJyAnKTsKICBjb25zdCBoaT1yb3dzLnNs',
'aWNlKDAsMTApLmZpbmRJbmRleChyPT5yLnNvbWUoYz0+VENILml0ZW0uc29tZShhPT5ub3JtKGEpPT09bm9ybShjKSkpKTtpZihoaT4wKXJvd3Muc3BsaWNl',
'KDAsaGkpOwogIGNvbnN0IGhlYWRzPXJvd3NbMF0ubWFwKG5vcm0pLGNvbD17fTsKICBmb3IoY29uc3QgayBvZiBPYmplY3Qua2V5cyhUQ0gpKXtjb25zdCBp',
'PWhlYWRzLmZpbmRJbmRleChoPT5UQ0hba10uc29tZShhPT5ub3JtKGEpPT09aCkpO2lmKGk+PTApY29sW2tdPWl9CiAgbGV0IGRhdGE9cm93cy5zbGljZSgx',
'KTtpZihjb2wuaXRlbT09PXVuZGVmaW5lZCl7VENPUkQuZm9yRWFjaCgoayxpKT0+Y29sW2tdPWkpO2RhdGE9cm93c30KICBjb25zdCBnPShyLGspPT5jb2xb',
'a109PT11bmRlZmluZWQ/Jyc6U3RyaW5nKHJbY29sW2tdXT8/JycpLnRyaW0oKTsKICBjb25zdCBoYXZlPW5ldyBTZXQoZXh0cmEudGNhdC5tYXAodT0+dS5u',
'by50b0xvd2VyQ2FzZSgpKSksdXNlZD1uZXcgU2V0KGhhdmUpO2xldCBuPU1hdGgubWF4KDAsLi4uZXh0cmEudGNhdC5tYXAodT0+cGFyc2VJbnQoU3RyaW5n',
'KHUubm8pLnJlcGxhY2UoL1xEL2csJycpKXx8MCkpOwogIGNvbnN0IG5leHRObz0oKT0+e2xldCBjO2Rve24rKztjPSdULScrU3RyaW5nKG4pLnBhZFN0YXJ0',
'KDQsJzAnKX13aGlsZSh1c2VkLmhhcyhjLnRvTG93ZXJDYXNlKCkpKTt1c2VkLmFkZChjLnRvTG93ZXJDYXNlKCkpO3JldHVybiBjfTsKICBjb25zdCB1bml0',
'cz1bXTtsZXQgc2tpcHBlZD0wLGR1cD0wOwogIGZvcihjb25zdCByIG9mIGRhdGEpe2NvbnN0IGl0ZW09ZyhyLCdpdGVtJyk7aWYoIWl0ZW0pe3NraXBwZWQr',
'Kztjb250aW51ZX0KICAgIGNvbnN0IGJhc2U9e2l0ZW06aXRlbS5zbGljZSgwLDEyMCksbW9kZWw6ZyhyLCdtb2RlbCcpLnNsaWNlKDAsMTIwKSxwaWVjZXM6',
'TWF0aC5tYXgoMSxudW0oZyhyLCdwaWVjZXMnKSl8fDEpLGxvYzpnKHIsJ2xvYycpLnNsaWNlKDAsMTIwKSxjb25kOmcociwnY29uZCcpfHxDT05EU1swXSxj',
'b250ZW50czpnKHIsJ2NvbnRlbnRzJykuc2xpY2UoMCwxNTAwKSxub3RlczpnKHIsJ25vdGVzJykuc2xpY2UoMCwzMDApfTsKICAgIGNvbnN0IHF0eT1NYXRo',
'Lm1heCgxLE1hdGgucm91bmQobnVtKGcociwncXR5JykpfHwxKSksZ2l2ZW49ZyhyLCdubycpOwogICAgaWYoZ2l2ZW4mJmhhdmUuaGFzKGdpdmVuLnRvTG93',
'ZXJDYXNlKCkpKXtkdXArKztjb250aW51ZX0KICAgIGNvbnN0IGs9c3BsaXQmJnF0eT4xP3F0eToxOwogICAgZm9yKGxldCBpPTA7aTxrO2krKyl7bGV0IG5v',
'O2lmKGdpdmVuJiZpPT09MCYmIXVzZWQuaGFzKGdpdmVuLnRvTG93ZXJDYXNlKCkpKXtubz1naXZlbjt1c2VkLmFkZChnaXZlbi50b0xvd2VyQ2FzZSgpKX1l',
'bHNlIG5vPW5leHRObygpO3VuaXRzLnB1c2goey4uLmJhc2UscXR5OnNwbGl0PzE6cXR5LG5vLGlkOnVpZCgndGMnKX0pfX0KICByZXR1cm57dW5pdHMsc2tp',
'cHBlZCxkdXB9fQpmdW5jdGlvbiB0Y0ltcERsZygpewogICQoJyNkbGcnKS5jbGFzc05hbWU9J3dpZGUnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxkaXYg',
'Y2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+2KfYs9iq2YrYsdin2K8g2YLYp9im2YXYqSDYp9mE2LnYr9ip',
'PC9oMj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjbG9zZSI+2KXYutmE2KfZgjwvYnV0dG9uPjwvZGl2Pgo8cCBjbGFzcz0ibXV0Ij7Yo9iz2YfZ',
'hCDYt9ix2YrZgtipOiDYp9mB2KrYrdmKINmC2KfYptmF2KrZgyDZgdmKIEV4Y2Vs2Iwg2K3Yr9mR2K/ZiiDYp9mE2KzYr9mI2YQg2YPZhNmHICjZhdi5INi1',
'2YEg2KfZhNi52YbYp9mI2YrZhikg2YjYp9i52YXZhNmK2Ycg2YbYs9iu2Iwg2YjYp9mE2LXZgtmK2Ycg2YHZiiDYp9mE2YXYsdio2Lkg2KrYrdiqLiDYo9mI',
'INin2K7Yqtin2LHZiiDZhdmE2YEgQ1NWLiDYp9mE2KPYudmF2K/YqSDYp9mE2YXYudix2YjZgdipOiA8Yj7Yp9mE2LXZhtmB2Iwg2KfZhNmG2YjYuSAvINin',
'2YTZhdmI2K/ZitmE2Iwg2LnYr9ivINin2YTZgti32LnYjCDYp9mE2LnYr9iv2Iwg2KfZhNmF2YjZgti52Iwg2KfZhNit2KfZhNip2Iwg2KfZhNmF2K3YqtmI',
'2YrYp9iq2Iwg2YXZhNin2K3YuNin2Ko8L2I+2Iwg2YjYp9mE2YPZiNivINin2K7YqtmK2KfYsdmKLiDZg9mEINi12YEgPSDYt9mC2YUg2KPZiCDZiNit2K/Y',
'qSDZiNin2K3Yr9ipINio2YPZiNivIFFSINmI2KfYrdivLiDYo9i32YLZhSDYqNmG2YHYsyDYp9mE2LXZhtmBINmI2YbZiNi5INmF2K7YqtmE2YEg2KrYqtmD',
'2KrYqCDZgdmKINi12YHZiNmBINmF2YbZgdi12YTYqSDZiNiq2KrYrNmF2Lkg2KrYrdiqINmG2YHYsyDYp9mE2LXZhtmBLjwvcD4KPGRpdiBjbGFzcz0icm93',
'Ij48c3BhbiBpZD0idGNTaGVldEJveCI+PC9zcGFuPjxsYWJlbCBjbGFzcz0iYnRuIiBzdHlsZT0iZmxleDowIDAgYXV0byI+2KfYrtiq2YrYp9ixINmF2YTZ',
'gSBFeGNlbCDYo9mIIENTVjxpbnB1dCBpZD0idGNGaWxlIiB0eXBlPSJmaWxlIiBhY2NlcHQ9Ii54bHN4LC5jc3YsLnRzdiwudHh0LHRleHQvY3N2LHRleHQv',
'cGxhaW4sYXBwbGljYXRpb24vdm5kLm9wZW54bWxmb3JtYXRzLW9mZmljZWRvY3VtZW50LnNwcmVhZHNoZWV0bWwuc2hlZXQiIGhpZGRlbj48L2xhYmVsPjxi',
'dXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRjdG1wbCI+2KrYrdmF2YrZhCDZhtmF2YjYsNisINis2KfZh9iyPC9idXR0b24+PC9kaXY+CjxsYWJlbCBz',
'dHlsZT0ibWFyZ2luLXRvcDo4cHgiPtij2Ygg2KfZhNi12YLZiiDYp9mE2YLYp9im2YXYqSDZh9mG2Kc8dGV4dGFyZWEgaWQ9InRjVGV4dCIgcm93cz0iNyIg',
'cGxhY2Vob2xkZXI9Itin2YTYtdmG2YFcdNin2YTZhtmI2LkgLyDYp9mE2YXZiNiv2YrZhFx02LnYr9ivINin2YTZgti32LlcdNin2YTYudiv2K9cdNin2YTZ',
'hdmI2YLYuSI+PC90ZXh0YXJlYT48L2xhYmVsPgo8bGFiZWwgY2xhc3M9ImNoayIgc3R5bGU9ImRpc3BsYXk6ZmxleDtnYXA6OHB4O2FsaWduLWl0ZW1zOmNl',
'bnRlcjttYXJnaW46OHB4IDA7Zm9udC13ZWlnaHQ6NjAwIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIGlkPSJ0Y1NwbGl0IiBzdHlsZT0id2lkdGg6YXV0byI+',
'INmE2Ygg2KfZhNi52K/YryDYo9mD2KrYsSDZhdmGIDHYjCDYp9i52YXZhNmKINmE2YPZhCDZiNin2K3Yr9ipINmD2YjYryBRUiDZhdiz2KrZgtmEPC9sYWJl',
'bD4KPGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idGNwYXJzZSI+2YXYudin2YrZhtipPC9idXR0b24+PC9kaXY+',
'PGRpdiBpZD0idGNQcmV2IiBzdHlsZT0ibWFyZ2luLXRvcDoxMHB4Ij48L2Rpdj5gOwogIHRjSW1wPW51bGw7aWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcn',
'KS5zaG93TW9kYWwoKTsKfQpmdW5jdGlvbiB0Y1ByZXZpZXcoKXsKICBjb25zdCB0ZXh0PSQoJyN0Y1RleHQnKS52YWx1ZTtpZighdGV4dC50cmltKCkpcmV0',
'dXJuIHRvYXN0KCfYp9mE2LXZgtmKINin2YTZgtin2KbZhdipINij2Ygg2KfYrtiq2KfYsdmKINmF2YTZgScpOwogIGNvbnN0IHI9dGNCdWlsZCh0ZXh0LCQo',
'JyN0Y1NwbGl0JykuY2hlY2tlZCk7dGNJbXA9ci51bml0czsKICAkKCcjdGNQcmV2JykuaW5uZXJIVE1MPXIudW5pdHMubGVuZ3RoP2A8ZGl2IGNsYXNzPSJy',
'b3ciPjxzcGFuIGNsYXNzPSJwaWxsIG9rIj4ke3IudW5pdHMubGVuZ3RofSDZiNit2K/YqSDYrNiv2YrYr9ipINmH2KrYqti22KfZgTwvc3Bhbj48c3BhbiBj',
'bGFzcz0icGlsbCI+JHtuZXcgU2V0KHIudW5pdHMubWFwKHU9PnUuaXRlbSkpLnNpemV9INi12YbZgTwvc3Bhbj4ke3IuZHVwP2A8c3BhbiBjbGFzcz0icGls',
'bCB3YXJuIj4ke3IuZHVwfSDZhdmI2KzZiNivINmC2KjZhCDZg9iv2YcgKNin2KrYrti32YkpPC9zcGFuPmA6Jyd9JHtyLnNraXBwZWQ/YDxzcGFuIGNsYXNz',
'PSJwaWxsIHdhcm4iPiR7ci5za2lwcGVkfSDYtdmBINio2K/ZiNmGINin2LPZhSAo2KfYqtiu2LfZiSk8L3NwYW4+YDonJ308L2Rpdj4ke3RhYmxlKFsn2KfZ',
'hNmD2YjYrycsJ9in2YTYtdmG2YEnLCfYp9mE2YbZiNi5Jywn2KfZhNmC2LfYuScsJ9in2YTYudiv2K8nLCfYp9mE2YXZiNmC2LknXSxyLnVuaXRzLnNsaWNl',
'KDAsOCkubWFwKHU9PmA8dHI+PHRkIGRpcj0ibHRyIj4ke2VzYyh1Lm5vKX08L3RkPjx0ZD48YmRpPiR7ZXNjKHUuaXRlbSl9PC9iZGk+PC90ZD48dGQ+PGJk',
'aT4ke2VzYyh1Lm1vZGVsKX08L2JkaT48L3RkPjx0ZD4ke3UucGllY2VzfTwvdGQ+PHRkPiR7dS5xdHl9PC90ZD48dGQ+PGJkaT4ke2VzYyh1LmxvYyl9PC9i',
'ZGk+PC90ZD48L3RyPmApLmpvaW4oJycpKX0ke3IudW5pdHMubGVuZ3RoPjg/YDxwIGNsYXNzPSJtdXQiPuKAptmIJHtyLnVuaXRzLmxlbmd0aC04fSDZg9mF',
'2KfZhjwvcD5gOicnfTxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJ0Y2dvIj7Yp9iz2KrZitix2KfYryAke3IudW5pdHMubGVuZ3RofSDZiNit',
'2K/YqTwvYnV0dG9uPmA6JzxwIHN0eWxlPSJjb2xvcjp2YXIoLS1iYWQpO2ZvbnQtd2VpZ2h0OjcwMCI+2YXZgdmK2LQg2LXZgdmI2YEg2LXYp9mE2K3YqSDZ',
'hNmE2KfYs9iq2YrYsdin2K8uINin2KrYo9mD2K/ZiiDYpdmGINmB2YrZhyDYudmF2YjYryAi2KfZhNi12YbZgSIuPC9wPic7Cn0KYXN5bmMgZnVuY3Rpb24g',
'd3JpdGVCdWxrKGNvbCxkb2NzKXsKICBpZih3aW5kb3cuQkJVJiYhQkJVLmNhbignd3JpdGUnKSl7dG9hc3QoJ9i12YTYp9it2YrYqtmDINmE2Kcg2KrYs9mF',
'2K0g2KjYp9mE2KrYudiv2YrZhCcpO3JldHVybiBmYWxzZX0KICBpZihHUylyZXR1cm4gc2hlZXRPcCgnc2F2ZVRjYXQnLFtkb2NzXSk7CiAgaWYoIW9ubGlu',
'ZSl7Zm9yKGNvbnN0IGQgb2YgZG9jcylleHRyYVtjb2xdLnB1c2goZCk7Y29uc3Qgb2s9cGVyc2lzdCgpO2NvbXB1dGUoKTtyZXR1cm4gb2t9CiAgdHJ5e2Zv',
'cihsZXQgaT0wO2k8ZG9jcy5sZW5ndGg7aSs9MTUpYXdhaXQgUHJvbWlzZS5hbGwoZG9jcy5zbGljZShpLGkrMTUpLm1hcChkPT57Y29uc3QgYz17Li4uZH07',
'ZGVsZXRlIGMuaWQ7cmV0dXJuIGRiLmRvYyhjb2wrJy8nK2QuaWQpLnNldChjKX0pKTtmb3IoY29uc3QgZCBvZiBkb2NzKWV4dHJhW2NvbF0ucHVzaChkKTtj',
'b21wdXRlKCk7cmV0dXJuIHRydWV9CiAgY2F0Y2goZSl7dG9hc3QoJ9in2YTYp9iz2KrZitix2KfYryDYqtmI2YLZgSDZgdmKINin2YTZhti1LiDYsdin2KzY',
'udmKINin2YTZgtin2KbZhdipINmI2KPYudmK2K/ZiiDYp9iz2KrZitix2KfYryDYp9mE2KjYp9mC2YonKTtyZXR1cm4gZmFsc2V9fQovKiAtLS0tIHhsc3gg',
'cmVhZGVyIChubyBsaWJyYXJpZXMpOiB6aXAgKyBzaGFyZWRTdHJpbmdzICsgc2hlZXQgeG1sIC0tLS0gKi8KYXN5bmMgZnVuY3Rpb24gdW56aXAoYnVmKXsK',
'ICBjb25zdCB1OD1uZXcgVWludDhBcnJheShidWYpLGR2PW5ldyBEYXRhVmlldyhidWYpO2xldCBlPXU4Lmxlbmd0aC0yMjt3aGlsZShlPj0wJiZkdi5nZXRV',
'aW50MzIoZSx0cnVlKSE9PTB4MDYwNTRiNTApZS0tO2lmKGU8MCl0aHJvdyBuZXcgRXJyb3IoJ3ppcCcpOwogIGNvbnN0IG49ZHYuZ2V0VWludDE2KGUrMTAs',
'dHJ1ZSk7bGV0IHA9ZHYuZ2V0VWludDMyKGUrMTYsdHJ1ZSk7Y29uc3Qgb3V0PXt9OwogIGZvcihsZXQgaT0wO2k8bjtpKyspe2lmKGR2LmdldFVpbnQzMihw',
'LHRydWUpIT09MHgwMjAxNGI1MClicmVhaztjb25zdCBtZXRob2Q9ZHYuZ2V0VWludDE2KHArMTAsdHJ1ZSksY3N6PWR2LmdldFVpbnQzMihwKzIwLHRydWUp',
'LG5sPWR2LmdldFVpbnQxNihwKzI4LHRydWUpLHhsPWR2LmdldFVpbnQxNihwKzMwLHRydWUpLGNsPWR2LmdldFVpbnQxNihwKzMyLHRydWUpLG9mZj1kdi5n',
'ZXRVaW50MzIocCs0Mix0cnVlKSxuYW1lPW5ldyBUZXh0RGVjb2RlcigpLmRlY29kZSh1OC5zdWJhcnJheShwKzQ2LHArNDYrbmwpKTtwKz00NitubCt4bCtj',
'bDsKICAgIGlmKCEvXnhsXC8od29ya2Jvb2tcLnhtbHxfcmVsc1wvd29ya2Jvb2tcLnhtbFwucmVsc3xzaGFyZWRTdHJpbmdzXC54bWx8d29ya3NoZWV0c1wv',
'W14vXStcLnhtbCkkLy50ZXN0KG5hbWUpKWNvbnRpbnVlOwogICAgY29uc3QgZHM9b2ZmKzMwK2R2LmdldFVpbnQxNihvZmYrMjYsdHJ1ZSkrZHYuZ2V0VWlu',
'dDE2KG9mZisyOCx0cnVlKSxyYXc9dTguc3ViYXJyYXkoZHMsZHMrY3N6KTsKICAgIG91dFtuYW1lXT1tZXRob2Q9PT0wP25ldyBUZXh0RGVjb2RlcigpLmRl',
'Y29kZShyYXcpOmF3YWl0IG5ldyBSZXNwb25zZShuZXcgQmxvYihbcmF3XSkuc3RyZWFtKCkucGlwZVRocm91Z2gobmV3IERlY29tcHJlc3Npb25TdHJlYW0o',
'J2RlZmxhdGUtcmF3JykpKS50ZXh0KCl9CiAgcmV0dXJuIG91dH0KZnVuY3Rpb24geGxzeFNoZWV0cyhmaWxlcyl7CiAgY29uc3QgWD1zPT5uZXcgRE9NUGFy',
'c2VyKCkucGFyc2VGcm9tU3RyaW5nKHMsJ2FwcGxpY2F0aW9uL3htbCcpLHNzPVtdOwogIGlmKGZpbGVzWyd4bC9zaGFyZWRTdHJpbmdzLnhtbCddKWZvcihj',
'b25zdCBzaSBvZiBYKGZpbGVzWyd4bC9zaGFyZWRTdHJpbmdzLnhtbCddKS5nZXRFbGVtZW50c0J5VGFnTmFtZSgnc2knKSlzcy5wdXNoKFsuLi5zaS5nZXRF',
'bGVtZW50c0J5VGFnTmFtZSgndCcpXS5tYXAodD0+dC50ZXh0Q29udGVudCkuam9pbignJykpOwogIGNvbnN0IHJlbD17fTtmb3IoY29uc3QgciBvZiBYKGZp',
'bGVzWyd4bC9fcmVscy93b3JrYm9vay54bWwucmVscyddfHwnPHgvPicpLmdldEVsZW1lbnRzQnlUYWdOYW1lKCdSZWxhdGlvbnNoaXAnKSlyZWxbci5nZXRB',
'dHRyaWJ1dGUoJ0lkJyldPXIuZ2V0QXR0cmlidXRlKCdUYXJnZXQnKTsKICBjb25zdCBjb2w9cz0+e2xldCBuPTA7Zm9yKGNvbnN0IGNoIG9mIHMucmVwbGFj',
'ZSgvXGQvZywnJykpbj1uKjI2K2NoLmNoYXJDb2RlQXQoMCktNjQ7cmV0dXJuIG4tMX07CiAgY29uc3QgcmVzPVtdOwogIGZvcihjb25zdCBzIG9mIFgoZmls',
'ZXNbJ3hsL3dvcmtib29rLnhtbCddfHwnPHgvPicpLmdldEVsZW1lbnRzQnlUYWdOYW1lKCdzaGVldCcpKXsKICAgIGNvbnN0IHJpZD1zLmdldEF0dHJpYnV0',
'ZSgncjppZCcpfHxzLmdldEF0dHJpYnV0ZU5TKCdodHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAwNi9yZWxhdGlv',
'bnNoaXBzJywnaWQnKSx0PShyZWxbcmlkXXx8JycpLnJlcGxhY2UoL15cLz8oeGxcLyk/LywnJykseG1sPWZpbGVzWyd4bC8nK3RdO2lmKCF4bWwpY29udGlu',
'dWU7CiAgICBjb25zdCByb3dzPVtdO2Zvcihjb25zdCByb3cgb2YgWCh4bWwpLmdldEVsZW1lbnRzQnlUYWdOYW1lKCdyb3cnKSl7Y29uc3Qgcj1bXTtmb3Io',
'Y29uc3QgYyBvZiByb3cuZ2V0RWxlbWVudHNCeVRhZ05hbWUoJ2MnKSl7Y29uc3QgdHk9Yy5nZXRBdHRyaWJ1dGUoJ3QnKSx2PWMuZ2V0RWxlbWVudHNCeVRh',
'Z05hbWUoJ3YnKVswXT8udGV4dENvbnRlbnQ/PycnO2xldCB2YWw9dHk9PT0ncyc/c3NbK3ZdPz8nJzp0eT09PSdpbmxpbmVTdHInP1suLi5jLmdldEVsZW1l',
'bnRzQnlUYWdOYW1lKCd0JyldLm1hcCh4PT54LnRleHRDb250ZW50KS5qb2luKCcnKTp2O3JbY29sKGMuZ2V0QXR0cmlidXRlKCdyJyl8fCdBMScpXT12YWx9',
'CiAgICAgIGZvcihsZXQgaT0wO2k8ci5sZW5ndGg7aSsrKWlmKHJbaV09PT11bmRlZmluZWQpcltpXT0nJztpZihyLnNvbWUoeD0+U3RyaW5nKHgpLnRyaW0o',
'KSkpcm93cy5wdXNoKHIpfQogICAgcmVzLnB1c2goe25hbWU6cy5nZXRBdHRyaWJ1dGUoJ25hbWUnKSxyb3dzfSl9CiAgcmV0dXJuIHJlcy5maWx0ZXIocz0+',
'cy5yb3dzLmxlbmd0aCl9CmNvbnN0IHRjVHN2PXJvd3M9PnJvd3MubWFwKHI9PnIubWFwKGM9PlN0cmluZyhjPz8nJykucmVwbGFjZSgvW1x0XHJcbl0rL2cs',
'JyAnKSkuam9pbignXHQnKSkuam9pbignXG4nKTsKbGV0IHRjU2hlZXRzPW51bGw7Ci8qINi02YrYqiDYrNix2K8g2KjYqtmG2LPZitmCICJJRCZDb2xvciAv',
'IEl0ZW0gLyBNb2RlbCAvIFF0eS5wZXIgbW9kZWwiICjZg9mEINi12YbZgSDZhNmHINi12YHZiNmBINit2LPYqCDYp9mE2YXZiNiv2YrZhCkgKi8KZnVuY3Rp',
'b24gdGNHcm91cGVkKHJvd3MsbmFtZSl7CiAgY29uc3Qgbj1jPT5TdHJpbmcoYz8/JycpLnRyaW0oKS50b0xvd2VyQ2FzZSgpLnJlcGxhY2UoL1xzKy9nLCcg',
'Jyk7CiAgY29uc3QgaD1yb3dzLnNsaWNlKDAsMTIpLmZpbmRJbmRleChyPT5yLnNvbWUoYz0+bihjKT09PSdpZCZjb2xvcicpJiZyLnNvbWUoYz0+bihjKT09',
'PSdtb2RlbCcpKTtpZihoPDApcmV0dXJuIG51bGw7CiAgY29uc3QgSD1yb3dzW2hdLm1hcChuKSxpeD1rPT5ILmZpbmRJbmRleCh4PT5rLnNvbWUoYT0+eC5z',
'dGFydHNXaXRoKGEpKSk7CiAgY29uc3QgQz17aWQ6aXgoWydpZCZjb2xvciddKSxpdDppeChbJ2l0ZW0vZGVzY3JpcHRpb24nXSksbW9kZWw6aXgoWydtb2Rl',
'bCddKSxxOml4KFsncXR5LnBlciBtb2RlbCcsJ3F0eSBwZXIgbW9kZWwnXSksZ29vZDppeChbJ2dvb2QnXSksZGFtOml4KFsnZGFtYWdlZCddKSxtaXM6aXgo',
'WydtaXNzaW5nJ10pLHdoOml4KFsnd2FyZWhvdXNlIHN0b2NrJ10pLGZpbjppeChbJ2ZpbmFsIHN0b2NrJ10pLG50Oml4KFsnbm90ZXMnXSl9OwogIGlmKEMu',
'aXQ8MHx8Qy5xPDApcmV0dXJuIG51bGw7CiAgY29uc3QgbG9jPVN0cmluZyhuYW1lfHwnJykudHJpbSgpLnNwbGl0KC9ccysvKVswXSxvdXQ9W1sn2KfZhNi1',
'2YbZgScsJ9in2YTZhtmI2LkgLyDYp9mE2YXZiNiv2YrZhCcsJ9i52K/YryDYp9mE2YLYt9i5Jywn2KfZhNi52K/YrycsJ9in2YTZhdmI2YLYuScsJ9in2YTY',
'rdin2YTYqScsJ9in2YTZhdit2KrZiNmK2KfYqicsJ9mF2YTYp9it2LjYp9iqJ11dOwogIGxldCBjdXI9bnVsbCx6ZXJvPTA7Y29uc3QgZz0ocixrKT0+azww',
'PycnOlN0cmluZyhyW2tdPz8nJykudHJpbSgpOwogIGZvcihjb25zdCByIG9mIHJvd3Muc2xpY2UoaCsxKSl7CiAgICBjb25zdCBpZD1nKHIsQy5pZCk7aWYo',
'aWQpY3VyPXtpZCxlbjpnKHIsQy5pdCksYXI6U3RyaW5nKHJbQy5pdCsxXT8/JycpLnRyaW0oKX07CiAgICBjb25zdCBxPXBhcnNlRmxvYXQoZyhyLEMucSkp',
'LG1vZGVsPWcocixDLm1vZGVsKTsKICAgIGlmKCFjdXJ8fCghaWQmJiFtb2RlbCYmIShxPj0wKSkpY29udGludWU7CiAgICBpZighKHE+MCkpe2lmKGlkfHxt',
'b2RlbCl6ZXJvKys7Y29udGludWV9CiAgICBjb25zdCBudD1bXTtmb3IoY29uc3RbayxsXW9mW1snZ29vZCcsJ9iz2YTZitmFJ10sWydkYW0nLCfYqtin2YTZ',
'gSddLFsnbWlzJywn2YXZgdmC2YjYryddXSl7Y29uc3Qgdj1nKHIsQ1trXSk7aWYodiYmcGFyc2VGbG9hdCh2KT4wKW50LnB1c2gobCsnICcrdil9CiAgICBj',
'b25zdCB4PWcocixDLm50KTtpZih4KW50LnB1c2goeC5yZXBsYWNlKC9ccypcblxzKi9nLCcgLyAnKSk7CiAgICBvdXQucHVzaChbKGN1ci5lbnx8Y3VyLmFy',
'KT9jdXIuZW4rKGN1ci5hcj8oY3VyLmVuPycgLSAnOicnKStjdXIuYXI6JycpOico2KjYr9mI2YYg2KfYs9mFINmB2Yog2KfZhNmF2YTZgSkgJytjdXIuaWQs',
'bW9kZWw9PT0nTi9BJz8nJzptb2RlbCwnMScsU3RyaW5nKHEpLGxvYywnJywn2YPZiNivINin2YTYrNix2K8gJytjdXIuaWQsbnQuam9pbignIMK3ICcpXSl9',
'CiAgb3V0Lnplcm89emVybztyZXR1cm4gb3V0fQpmdW5jdGlvbiB0Y1BpY2tTaGVldChpKXt0Y1Jvd3M9dGNTaGVldHNbaV0ucm93cztjb25zdCBncj10Y0dy',
'b3VwZWQodGNSb3dzLHRjU2hlZXRzW2ldLm5hbWUpO2lmKGdyKXt0Y1Jvd3M9Z3I7dG9hc3QoJ9iq2YbYs9mK2YIg2KzYsdivINmF2YHZh9mI2YU6ICcrKGdy',
'Lmxlbmd0aC0xKSsnINio2YbYrycrKGdyLnplcm8/J9iMINmI2KrYrti32ZHZitiqICcrZ3IuemVybysnINio2YbYryDYsdi12YrYr9mHINi12YHYsSc6Jycp',
'KX0kKCcjdGNUZXh0JykudmFsdWU9dGNUc3YodGNSb3dzKTt0Y1ByZXZpZXcoKX0KYXN5bmMgZnVuY3Rpb24gdGNGaWxlKGZpbGUpewogIHRjU2hlZXRzPW51',
'bGw7dGNSb3dzPW51bGw7JCgnI3RjU2hlZXRCb3gnKS5pbm5lckhUTUw9Jyc7CiAgY29uc3QgYnVmPWF3YWl0IGZpbGUuYXJyYXlCdWZmZXIoKTsKICBpZigv',
'XC54bHN4JC9pLnRlc3QoZmlsZS5uYW1lKXx8bmV3IFVpbnQ4QXJyYXkoYnVmLnNsaWNlKDAsMikpLmpvaW4oKT09PSc4MCw3NScpewogICAgdHJ5e3RjU2hl',
'ZXRzPXhsc3hTaGVldHMoYXdhaXQgdW56aXAoYnVmKSl9Y2F0Y2goZSl7dG9hc3QoJ9iq2LnYsNixINmC2LHYp9ih2Kkg2YXZhNmBIEV4Y2VsLiDYp9mG2LPY',
'rtmKINin2YTYrNiv2YjZhCDZiNin2YTYtdmC2YrZh9iMINij2Ygg2KfYrdmB2LjZitmHIENTVicpO3JldHVybn0KICAgIGlmKCF0Y1NoZWV0cy5sZW5ndGgp',
'e3RvYXN0KCfYp9mE2YXZhNmBINmF2YHZitmH2YjYtCDYqNmK2KfZhtin2KonKTtyZXR1cm59CiAgICBpZih0Y1NoZWV0cy5sZW5ndGg+MSl7JCgnI3RjU2hl',
'ZXRCb3gnKS5pbm5lckhUTUw9YDxzZWxlY3QgaWQ9InRjU2hlZXRTZWwiIHN0eWxlPSJ3aWR0aDphdXRvIj4ke3RjU2hlZXRzLm1hcCgocyxpKT0+YDxvcHRp',
'b24gdmFsdWU9IiR7aX0iPiR7ZXNjKHMubmFtZSl9ICgke3Mucm93cy5sZW5ndGh9INi12YEpPC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+YDtjb25z',
'dCBiZXN0PXRjU2hlZXRzLmZpbmRJbmRleChzPT5zLnJvd3Muc2xpY2UoMCwxMikuc29tZShyPT5yLnNvbWUoYz0+WydpZCZjb2xvcicsLi4uVENILml0ZW1d',
'LmluY2x1ZGVzKFN0cmluZyhjKS50cmltKCkudG9Mb3dlckNhc2UoKSkpKSk7aWYoYmVzdD49MCkkKCcjdGNTaGVldFNlbCcpLnZhbHVlPWJlc3Q7dGNQaWNr',
'U2hlZXQoKyQoJyN0Y1NoZWV0U2VsJykudmFsdWUpfQogICAgZWxzZSB0Y1BpY2tTaGVldCgwKTtyZXR1cm59CiAgbGV0IHQ7dHJ5e3Q9bmV3IFRleHREZWNv',
'ZGVyKCd1dGYtOCcse2ZhdGFsOnRydWV9KS5kZWNvZGUoYnVmKX1jYXRjaChlKXt0PW5ldyBUZXh0RGVjb2Rlcignd2luZG93cy0xMjU2JykuZGVjb2RlKGJ1',
'Zil9CiAgJCgnI3RjVGV4dCcpLnZhbHVlPXQ7dGNQcmV2aWV3KCl9Ci8qIC0tLS0gcmVwb3J0cyAtLS0tICovCmNvbnN0IHRjSnBnPXU9PnFyQ2FudmFzKHRj',
'UGF5KHUpLDIyMCkudG9EYXRhVVJMKCdpbWFnZS9qcGVnJywuOTIpOwpjb25zdCB0Y0xpc3Q9KCk9PnRjVW5pdHMoKS5maWx0ZXIodT0+dGNNYXRjaCh1LHVp',
'LnRxKSk7CmZ1bmN0aW9uIHRjUmVwb3J0KGtpbmQsbGlzdCl7CiAgY29uc3QgTD1saXN0fHx0Y0xpc3QoKTsKICBpZihraW5kPT09J2xhYmVscycpcmV0dXJu',
'e3RpdGxlOifZhdmE2LXZgtin2KogUVIg2YTZhNi52K/YqScsc3ViOnRvZGF5KCkrJyDCtyAnK0wubGVuZ3RoKycg2YXZhNi12YInLHNlY3Rpb25zOlt7aDon',
'2YXZhNi12YLYp9iqJyxoZWFkczpbJ1FSJywn2KfZhNmD2YjYrycsJ9in2YTYtdmG2YEnLCfYp9mE2LfZgtmFIC8g2KfZhNmG2YjYuScsJ9i52K/YryDYp9mE',
'2YLYt9i5J10scm93czpMLm1hcCh1PT5be2ltZzp0Y0pwZyh1KX0sdS5ubyx1Lml0ZW0sdS5tb2RlbCx1LnBpZWNlc10pfV0sc2lnbjpbXX07CiAgcmV0dXJu',
'e3RpdGxlOifYrNix2K8g2KfZhNi52K/YqScsc3ViOnRvZGF5KCkrJyDCtyAnK0wubGVuZ3RoKycg2YjYrdiv2KknLHNlY3Rpb25zOlt7aDon2YLYp9im2YXY',
'qSDYp9mE2KzYsdivJyxoZWFkczpbJ9mFJywn2KfZhNmD2YjYrycsJ9in2YTYtdmG2YEnLCfYp9mE2LfZgtmFIC8g2KfZhNmG2YjYuScsJ9in2YTZgti32Lkn',
'LCfYp9mE2LnYr9ivJywn2KfZhNmF2YjZgti5Jywn2KfZhNiq2YjZgdixJywn2KfZhNi52K/YryDYp9mE2YHYudmE2YonLCfZhdmE2KfYrdi42KfYqiDYp9mE',
'2KzYsdivJ10scm93czpMLm1hcCgodSxpKT0+W2krMSx1Lm5vLHUuaXRlbSx1Lm1vZGVsLHUucGllY2VzLHUucXR5LHUubG9jLHRjT3V0KHUpPyfZhdi5ICcr',
'dGNPdXQodSkud2hvOifZhdiq2KfYrScsJycsJyddKX1dLHNpZ246WyfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfYp9mE2YXYsdin2KzYuSddfTsKfQpmdW5j',
'dGlvbiB0Y0ZvdW5kKHQpe2NvbnN0IG5vPVN0cmluZyh0KS50cmltKCkuc3BsaXQoJ3wnKS5wb3AoKS50cmltKCkudG9Mb3dlckNhc2UoKSx1PWV4dHJhLnRj',
'YXQuZmluZCh4PT5TdHJpbmcoeC5ubykudG9Mb3dlckNhc2UoKT09PW5vKTtpZighdSl7dG9hc3QoJ9mE2Kcg2KrZiNis2K8g2LnYr9ipINio2KfZhNmD2YjY',
'ryAnK25vLnNsaWNlKDAsMzApKTtyZXR1cm59c3RvcENhbSgpO25hdmlnYXRvci52aWJyYXRlPy4oODApO2lmKHZpZXchPT0ndGNhdCcpe3ZpZXc9J3RjYXQn',
'O3JlbmRlcigpfXRjVmlldyh1LmlkKX0KCi8qIC0tLS0tLS0tLS0gbGFiZWxzICYgZXhwb3J0IC0tLS0tLS0tLS0gKi8KZnVuY3Rpb24gcXJDYW52YXModGV4',
'dCxweCl7Y29uc3QgcT1xcmNvZGUoMCwnTScpO3EuYWRkRGF0YSh0ZXh0KTtxLm1ha2UoKTtjb25zdCBuPXEuZ2V0TW9kdWxlQ291bnQoKSxtPW4rOCxzPU1h',
'dGgubWF4KDEsTWF0aC5mbG9vcihweC9tKSksYz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMnKTtjLndpZHRoPWMuaGVpZ2h0PW0qcztjb25zdCBn',
'PWMuZ2V0Q29udGV4dCgnMmQnKTtnLmZpbGxTdHlsZT0nI2ZmZic7Zy5maWxsUmVjdCgwLDAsYy53aWR0aCxjLmhlaWdodCk7Zy5maWxsU3R5bGU9JyMwMDAn',
'O2ZvcihsZXQgcj0wO3I8bjtyKyspZm9yKGxldCBrPTA7azxuO2srKylpZihxLmlzRGFyayhyLGspKWcuZmlsbFJlY3QoKGsrNCkqcywocis0KSpzLHMscyk7',
'cmV0dXJuIGN9CmNvbnN0IHBheWxvYWQ9aT0+J0JFTkJBTnxJVEVNfCcraS5pZDsKY29uc3QgbGFiZWxMaXN0PSgpPT5JVEVNUy5maWx0ZXIoaT0+bWF0Y2go',
'aSx1aS5scSkpOwpmdW5jdGlvbiBsYWJlbEdyaWQoKXtjb25zdCBMPWxhYmVsTGlzdCgpLHBnPXBhZ2VyKEwubGVuZ3RoLDI0KTtyZXR1cm4gYDxkaXYgY2xh',
'c3M9ImxhYmVscyI+JHtMLnNsaWNlKHVpLnBhZ2UqMjQsdWkucGFnZSoyNCsyNCkubWFwKGk9PmA8ZGl2IGNsYXNzPSJxciIgZGF0YS1pZD0iJHtlc2MoaS5p',
'ZCl9Ij48ZGl2IGRpcj0ibHRyIj48Yj4ke2VzYyhpLmNvZGUpfTwvYj48L2Rpdj48ZGl2IGRpcj0ibHRyIiBzdHlsZT0iZm9udC1zaXplOjExcHgiPiR7ZXNj',
'KGkubmFtZSl9PC9kaXY+PGRpdiBkaXI9Imx0ciI+JHtlc2MoaS5pZCl9PC9kaXY+PC9kaXY+YCkuam9pbignJyl8fCfZhNinINiq2YjYrNivINij2LXZhtin',
'2YEg2YXYt9in2KjZgtipJ308L2Rpdj4ke3BnfWB9CmNvbnN0IGRyYXdRUj0oKT0+JCQoJy5xcicpLmZvckVhY2goZT0+ZS5wcmVwZW5kKHFyQ2FudmFzKHBh',
'eWxvYWQoQllbZS5kYXRhc2V0LmlkXSksMjIwKSkpOwpWSUVXUy5sYWJlbHM9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxl',
'PSJtYXJnaW4tYm90dG9tOjEycHgiPjxsYWJlbD7YqNit2Ksg2KjYp9mE2YPZiNivINij2Ygg2KfZhNmI2LXZgSDYo9mIINin2YTZhdmI2YLYuTxpbnB1dCBp',
'ZD0ibHEiIHZhbHVlPSIke2VzYyh1aS5scSl9Ij48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJzaGVldCI+2K3Zgdi4INmF2YTY',
'tdmC2KfYqiDYp9mE2LXZgdit2Kkg2YPYtdmI2LHYqTwvYnV0dG9uPjwvZGl2PjxwIGNsYXNzPSJtdXQiPtin2YTZhdmE2LXZgtin2Kog2KjZhtmB2LMg2LXZ',
'iti62Kkg2KfZhNi02YrYqtiMINmB2KfZhNmF2YTYtdmC2KfYqiDYp9mE2YXYt9io2YjYudipINmC2KjZhCDZg9iv2Ycg2KrYtNiq2LrZhC48L3A+PGRpdiBp',
'ZD0ibGlzdCI+JHtsYWJlbEdyaWQoKX08L2Rpdj48L2Rpdj5gOwpBRlRFUi5sYWJlbHM9ZHJhd1FSOwphc3luYyBmdW5jdGlvbiBzYXZlKGZpbGVuYW1lLGRh',
'dGEpewogIGlmKGRsKXt0cnl7YXdhaXQgZGwuc2F2ZSh7ZmlsZW5hbWUsZGF0YX0pfWNhdGNoKGUpe2lmKGUuY29kZSE9PSdkZWNsaW5lZCcpdG9hc3QoJ9iq',
'2LnYsNixINin2YTYrdmB2Lgg2YfZhtinJyl9cmV0dXJufQogIGlmKHdpbmRvdy5jbGF1ZGUpe3RvYXN0KCfYp9mE2K3Zgdi4INi62YrYsSDZhdiq2KfYrSDZ',
'gdmKINmH2LDYpyDYp9mE2LnYsdi2Jyk7cmV0dXJufQogIGNvbnN0IGE9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnYScpO2EuaHJlZj1VUkwuY3JlYXRlT2Jq',
'ZWN0VVJMKGRhdGEpO2EuZG93bmxvYWQ9ZmlsZW5hbWU7YS5jbGljaygpOwp9CmZ1bmN0aW9uIHNoZWV0KCl7CiAgY29uc3QgTD1sYWJlbExpc3QoKS5zbGlj',
'ZSh1aS5wYWdlKjI0LHVpLnBhZ2UqMjQrMjQpO2lmKCFMLmxlbmd0aClyZXR1cm47CiAgY29uc3QgY29scz00LHc9MzAwLGg9MzYwLGM9ZG9jdW1lbnQuY3Jl',
'YXRlRWxlbWVudCgnY2FudmFzJyk7Yy53aWR0aD1jb2xzKnc7Yy5oZWlnaHQ9TWF0aC5jZWlsKEwubGVuZ3RoL2NvbHMpKmg7Y29uc3QgZz1jLmdldENvbnRl',
'eHQoJzJkJyk7Zy5maWxsU3R5bGU9JyNmZmYnO2cuZmlsbFJlY3QoMCwwLGMud2lkdGgsYy5oZWlnaHQpO2cudGV4dEFsaWduPSdjZW50ZXInO2cuZGlyZWN0',
'aW9uPSdsdHInOwogIEwuZm9yRWFjaCgoaSxrKT0+e2NvbnN0IHg9ayVjb2xzKncseT1NYXRoLmZsb29yKGsvY29scykqaCxxPXFyQ2FudmFzKHBheWxvYWQo',
'aSksMjUwKTtnLmRyYXdJbWFnZShxLHgrKHctcS53aWR0aCkvMix5KzgpO2cuZmlsbFN0eWxlPScjMDAwJztnLmZvbnQ9J2JvbGQgMjJweCBzYW5zLXNlcmlm',
'JztnLmZpbGxUZXh0KGkuY29kZSx4K3cvMix5KzI4NSx3LTE2KTtnLmZvbnQ9JzE3cHggc2Fucy1zZXJpZic7Zy5maWxsVGV4dChpLm5hbWUseCt3LzIseSsz',
'MTIsdy0xNik7Zy5maWxsVGV4dChpLmlkLHgrdy8yLHkrMzM4KTtnLnN0cm9rZVN0eWxlPScjYmJiJztnLnN0cm9rZVJlY3QoeCs0LHkrNCx3LTgsaC04KX0p',
'OwogIGMudG9CbG9iKGI9PnNhdmUoJ3FyLWxhYmVscy0nKyh1aS5wYWdlKzEpKycucG5nJyxiKSk7Cn0KZnVuY3Rpb24gY3N2KG5hbWUscm93cyl7Y29uc3Qg',
'cT12PT57bGV0IHM9U3RyaW5nKHY/PycnKTtpZih0eXBlb2YgdiE9PSdudW1iZXInJiYvXls9K1wtQF0vLnRlc3Qocykpcz0iJyIrcztyZXR1cm4gJyInK3Mu',
'cmVwbGFjZSgvIi9nLCciIicpKyciJ307c2F2ZShuYW1lLG5ldyBCbG9iKFsn77u/Jytyb3dzLm1hcChyPT5yLm1hcChxKS5qb2luKCcsJykpLmpvaW4oJ1xy',
'XG4nKV0se3R5cGU6J3RleHQvY3N2J30pKX0KCi8qIC0tLS0tLS0tLS0gcHJpbnRhYmxlIHJlcG9ydHMgLS0tLS0tLS0tLSAqLwpjb25zdCBQVFlQRVM9e2lu',
'djon2KzYsdivINi02YfYsdmKINmD2KfZhdmEOiDYp9mB2KrYqtin2K3ZiiDZiNmI2KfYsdivINmI2LXYp9iv2LEg2YjYrtiq2KfZhdmKINmI2KrYp9mE2YEn',
'LG1vdmVzOifYqtmC2LHZitixINit2LHZg9in2Kog2KfZhNi02YfYsScsbW9udGhseTon2YXZhNiu2LUg2KfZhNi02YfYsScsY3VzdG9keTon2KfYs9iq2YXY',
'p9ix2Kkg2LnZh9iv2Kkg2LTYrti12YrYqScsc2hlZXQ6J9mI2LHZgtipINis2LHYryDZhNmE2KrYudio2KbYqScsc2Vzc2lvbjon2YbYqtmK2KzYqSDYrNmE',
'2LPYqSDYp9mE2KzYsdivJyxkaWZmOifZgdix2YjZgtin2Kog2KfZhNis2LHYryDYrtmE2KfZhCDYp9mE2LTZh9ixJ307CmNvbnN0IERBVEVEPVsnaW52Jywn',
'bW9udGhseScsJ21vdmVzJywnZGlmZiddOwpjb25zdCBtb250aE5hbWU9eW09Pm5ldyBEYXRlKHltKyctMDFUMTI6MDAnKS50b0xvY2FsZURhdGVTdHJpbmco',
'QkJMLmxhbmc9PT0nZW4nPydlbi1HQic6J2FyLUVHJyx7bW9udGg6J2xvbmcnLHllYXI6J251bWVyaWMnfSk7CmNvbnN0IG1vbnRoTGlzdD0oKT0+Wy4uLm5l',
'dyBTZXQobW92ZXMoKS5tYXAobT0+U3RyaW5nKG0uZGF0ZSkuc2xpY2UoMCw3KSkuY29uY2F0KHRvZGF5KCkuc2xpY2UoMCw3KSx1aS5wTW9udGgpKV0uZmls',
'dGVyKHg9Pi9eXGR7NH0tXGR7Mn0kLy50ZXN0KHgpKS5zb3J0KCkucmV2ZXJzZSgpOwpjb25zdCBtdj0oKT0+bW92ZXMoKS5maWx0ZXIobT0+U3RyaW5nKG0u',
'ZGF0ZSkuc3RhcnRzV2l0aCh1aS5wTW9udGgpJiYoIXVpLnBXaHx8bS53aD09PXVpLnBXaCkpLnNvcnQoKGEsYik9PmEuZGF0ZS5sb2NhbGVDb21wYXJlKGIu',
'ZGF0ZSkpOwpjb25zdCBubT1pZD0+QllbaWRdPy5uYW1lfHxpZCxjZD1pZD0+QllbaWRdPy5jb2RlfHxpZDsKY29uc3QgYmFsQXQ9KGlkLHcseW0pPT5UWC5y',
'ZWR1Y2UoKHMsdCk9PnQuaXRlbT09PWlkJiZ0LndoPT09dyYmU3RyaW5nKHQuZGF0ZSkuc2xpY2UoMCw3KT55bT9zLShUWVBFU1t0LnR5cGVdPy5bMV18fDAp',
'Km51bSh0LnF0eSk6cyxhdihpZCx3KSk7CmNvbnN0IE1IRUFEPVsn2KfZhNiq2KfYsdmK2K4nLCfYp9mE2K3YsdmD2KknLCfYp9mE2YXYrtiy2YYnLCfYp9mE',
'2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZg9mF2YrYqScsJ9ix2YLZhSDYp9mE2KXYsNmGJywn2KfZhNmF2LPYqtmE2YUnLCfYp9mE2YXZiNmC2LknXTsK',
'Y29uc3QgbXJvdz1tPT5bbS5kYXRlLHRuYW1lKG0udHlwZSksbS53aHx8J+KAlCcsY2QobS5pdGVtKSxubShtLml0ZW0pLGZtdChtLnF0eSksbS5yZWZ8fCcn',
'LG0ucmVjdnx8JycsbS5sb2N8fCcnXTsKZnVuY3Rpb24gYnVpbGRSZXBvcnQoKXsKICBjb25zdCB0PXVpLnBUeXBlLHdocz11aS5wV2g/W3VpLnBXaF06V0gs',
'Uj17dGl0bGU6UFRZUEVTW3RdLHN1YjonJyxzZWN0aW9uczpbXSxzaWduOlsn2KPZhdmK2YYg2KfZhNmF2K7YstmGJywn2KfZhNmF2YfZhtiv2LMg2KfZhNmF',
'2LPYpNmI2YQnLCfZhdiv2YrYsSDYp9mE2YXYrtin2LLZhiddfTsKICBjb25zdCBkYXRlZD1EQVRFRC5pbmNsdWRlcyh0KTsKICBSLnN1Yj0oZGF0ZWQ/J9i0',
'2YfYsSAnK21vbnRoTmFtZSh1aS5wTW9udGgpOifYqtin2LHZitiuICcrdG9kYXkoKSkrJyDCtyAnKyh1aS5wV2g/J9mF2K7YstmGICcrdWkucFdoOifYp9mE',
'2YXYrtiy2YbZitmGJyk7CiAgY29uc3QgaXRlbXM9SVRFTVMuZmlsdGVyKGk9PiEodD09PSdzaGVldCcmJnVpLnBMb2MpfHx3aHMuc29tZSh3PT5TdHJpbmco',
'dz09PSdBQkVTTyc/aS5sb2NBOmkubG9jQikudG9Mb3dlckNhc2UoKS5pbmNsdWRlcyh1aS5wTG9jLnRvTG93ZXJDYXNlKCkpKSk7CiAgaWYodD09PSdtb3Zl',
'cycpUi5zZWN0aW9ucy5wdXNoKHtoOifYp9mE2K3YsdmD2KfYqiAoJyttdigpLmxlbmd0aCsnKScsaGVhZHM6TUhFQUQscm93czptdigpLm1hcChtcm93KX0p',
'OwogIGlmKHQ9PT0nZGlmZicpUi5zZWN0aW9ucy5wdXNoKHtoOifYqtiz2YjZitin2Kog2KfZhNis2LHYrycsaGVhZHM6TUhFQUQscm93czptdigpLmZpbHRl',
'cihtPT5TdHJpbmcobS50eXBlKS5zdGFydHNXaXRoKCdTdG9jayBBZGp1c3RtZW50JykpLm1hcChtcm93KX0pOwogIGlmKHQ9PT0nc2hlZXQnKXtjb25zdCBy',
'b3dzPVtdO2Zvcihjb25zdCB3IG9mIHdocylmb3IoY29uc3QgaSBvZiBpdGVtcylyb3dzLnB1c2goW3Jvd3MubGVuZ3RoKzEsdyxjZChpLmlkKSxpLm5hbWUs',
'KHc9PT0nQUJFU08nP2kubG9jQTppLmxvY0IpfHwnJyxpLnVuaXQsLi4uKHVpLmJsaW5kP1tdOltmbXQoYXYoaS5pZCx3KSldKSwnJywnJywnJ10pOwogICAg',
'Ui5zZWN0aW9ucy5wdXNoKHtoOifYp9mE2KPYtdmG2KfZgSAoJytyb3dzLmxlbmd0aCsnKScsaGVhZHM6WyfZhScsJ9in2YTZhdiu2LLZhicsJ9in2YTZg9mI',
'2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2YjZgti5Jywn2KfZhNmI2K3Yr9ipJywuLi4odWkuYmxpbmQ/W106WyfYsdi12YrYryDYp9mE2YbYuNin2YUnXSks',
'J9in2YTYudiv2K8g2KfZhNmB2LnZhNmKJywn2KfZhNmB2LHZgicsJ9mF2YTYp9it2LjYp9iqJ10scm93c30pO1Iuc2lnbj1bJ9in2YTZgtin2KbZhSDYqNin',
'2YTYrNix2K8nLCfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfZhdiv2YrYsSDYp9mE2YXYrtin2LLZhiddfQogIGlmKHQ9PT0nc2Vzc2lvbicpe2NvbnN0IHJv',
'd3M9T2JqZWN0LmVudHJpZXModWkuZG9uZSkubWFwKChbayxkXSk9Pntjb25zdFtpZCx3XT1rLnNwbGl0KCd8Jyk7cmV0dXJuW3csY2QoaWQpLG5tKGlkKSxm',
'bXQoZC5zeXMpLGZtdChkLmFjdCksZm10KGQuYWN0LWQuc3lzKSxkLmFjdD09PWQuc3lzPyfZhdi32KfYqNmCJzpkLmFjdD5kLnN5cz8n2LLZitin2K/YqSc6',
'J9i52KzYsiddfSkuZmlsdGVyKHI9PiF1aS5wV2h8fHJbMF09PT11aS5wV2gpOwogICAgUi5zdWI9J9iq2KfYsdmK2K4gJyt0b2RheSgpO1Iuc2VjdGlvbnMu',
'cHVzaCh7aDon2KfZhNij2LXZhtin2YEg2KfZhNiq2Yog2KrZhSDYrNix2K/Zh9inICgnK3Jvd3MubGVuZ3RoKycpJyxoZWFkczpbJ9in2YTZhdiu2LLZhics',
'J9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmG2LjYp9mFJywn2KfZhNmB2LnZhNmKJywn2KfZhNmB2LHZgicsJ9in2YTZhtiq2YrYrNipJ10scm93',
'c30pO1Iuc2lnbj1bJ9in2YTZgtin2KbZhSDYqNin2YTYrNix2K8nLCfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfZhdiv2YrYsSDYp9mE2YXYrtin2LLZhidd',
'fQogIGlmKHQ9PT0naW52Jyl7CiAgICBjb25zdCB5bT11aS5wTW9udGg7CiAgICBpZih5bTwnMjAyNi0xMicpUi5zZWN0aW9ucy5wdXNoKHtoOifYp9mE2KzY',
'sdivINin2YTYtNmH2LHZiiDYp9mE2YPYp9mF2YQg2YrYqNiv2KMg2YXZhiDYr9mK2LPZhdio2LEgMjAyNiAo2LHYtdmK2K8g2KPZiNmEINin2YTZhdiv2Kkg',
'MzAg2YbZiNmB2YXYqNixKS4g2KfYrtiq2LEg2K/Zitiz2YXYqNixINij2Ygg2KjYudiv2YcnLGhlYWRzOlsn4oCUJ10scm93czpbXX0pOwogICAgZWxzZXsK',
'ICAgICAgY29uc3QgQT17fSxnPWs9PkFba118fChBW2tdPXtpbm46MCxvdXQ6MCxsYXRlcjowLGRtOjAsbGQ6MH0pOwogICAgICBmb3IoY29uc3QgeCBvZiBU',
'WCl7Y29uc3QgbW89U3RyaW5nKHguZGF0ZSkuc2xpY2UoMCw3KSxhPWcoeC5pdGVtKyd8Jyt4LndoKSxlPShUWVBFU1t4LnR5cGVdPy5bMV18fDApKm51bSh4',
'LnF0eSkscT1udW0oeC5xdHkpOwogICAgICAgIGlmKG1vPnltKXthLmxhdGVyKz1lO2lmKHgudHlwZT09PSdEYW1hZ2VkIFJldHVybicpYS5sZCs9cTtpZih4',
'LnR5cGU9PT0nRGFtYWdlZCBEaXNwb3NhbCcpYS5sZC09cX0KICAgICAgICBlbHNlIGlmKG1vPT09eW0pe2U+MD9hLmlubis9ZTphLm91dC09ZTtpZih4LnR5',
'cGU9PT0nRGFtYWdlZCBSZXR1cm4nKWEuZG0rPXF9fQogICAgICBjb25zdCByb3dzPVtdLHRvdD1bMCwwLDAsMCwwLDBdOwogICAgICBmb3IoY29uc3QgaSBv',
'ZiBpdGVtcylmb3IoY29uc3QgdyBvZiB3aHMpe2NvbnN0IHM9U1RbaS5pZCsnfCcrd10sYT1nKGkuaWQrJ3wnK3cpLGNsb3NlPXMuYXYtYS5sYXRlcixvcGVu',
'PWNsb3NlLWEuaW5uK2Eub3V0LGRFbmQ9cy5kYW0tYS5sZCx2PVtvcGVuLGEuaW5uLGEub3V0LGNsb3NlLGEuZG0sZEVuZF07CiAgICAgICAgaWYodWkucEFj',
'dGl2ZSYmIXYuc29tZSh4PT54KSljb250aW51ZTt2LmZvckVhY2goKHgsayk9PnRvdFtrXSs9eCk7cm93cy5wdXNoKFtpLmNvZGUsaS5uYW1lLGkudW5pdCx3',
'LC4uLnYubWFwKGZtdCldKX0KICAgICAgcm93cy5wdXNoKFsnJywn2KfZhNil2KzZhdin2YTZiicsJycsJycsLi4udG90Lm1hcChmbXQpXSk7CiAgICAgIFIu',
'c2VjdGlvbnMucHVzaCh7aDon2KfZhNis2LHYryDYp9mE2YPYp9mF2YQgKCcrKHJvd3MubGVuZ3RoLTEpKycg2KjZhtivKSDigJQg2KfZhNix2LXZitivINin',
'2YTYp9mB2KrYqtin2K3ZiiDZiNin2YTYrtiq2KfZhdmKINmH2Ygg2KfZhNmF2KrYp9itINmB2YLYtyAo2KjYr9mI2YYg2KfZhNiq2KfZhNmBKScsaGVhZHM6',
'WyfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZiNit2K/YqScsJ9in2YTZhdiu2LLZhicsJ9in2YTYsdi12YrYryDYp9mE2KfZgdiq2KrYp9it2Yog',
'KNio2K/ZiNmGINin2YTYqtin2YTZgSknLCfZiNin2LHYrycsJ9i12KfYr9ixJywn2KfZhNix2LXZitivINin2YTYrtiq2KfZhdmKJywn2KrYp9mE2YEg2KfZ',
'hNi02YfYsScsJ9il2KzZhdin2YTZiiDYp9mE2KrYp9mE2YEg2KLYrtixINin2YTYtNmH2LEnXSxyb3dzfSk7CiAgICAgIFIuc2VjdGlvbnMucHVzaCh7aDon',
'2KfZhNi52YbYp9i12LEg2KfZhNiq2KfZhNmB2Kkg2K7ZhNin2YQg2KfZhNi02YfYsScsaGVhZHM6WyfYp9mE2KrYp9ix2YrYricsJ9in2YTZg9mI2K8nLCfY',
'p9mE2YjYtdmBJywn2KfZhNmF2K7YstmGJywn2KfZhNmD2YXZitipJywn2KfZhNiz2YrYsdmK2KfZhCcsJ9ix2YLZhSDYp9mE2KXYsNmGJywn2KfZhNmF2YjZ',
'gti5J10scm93czptdigpLmZpbHRlcihtPT5tLnR5cGU9PT0nRGFtYWdlZCBSZXR1cm4nKS5tYXAobT0+W20uZGF0ZSxjZChtLml0ZW0pLG5tKG0uaXRlbSks',
'bS53aHx8J+KAlCcsZm10KG0ucXR5KSxtLnNlcmlhbHx8JycsbS5yZWZ8fCcnLG0ubG9jfHwnJ10pfSk7CiAgICB9CiAgICBSLnNpZ249WyfYo9mF2YrZhiDY',
'p9mE2YXYrtiy2YYnLCfYp9mE2YXZh9mG2K/YsyDYp9mE2YXYs9ik2YjZhCcsJ9mF2K/ZitixINin2YTZhdiu2KfYstmGJ107CiAgfQogIGlmKHQ9PT0nY3Vz',
'dG9keScpewogICAgY29uc3Qgb3Blbj1leHRyYS50b29scy5maWx0ZXIoeD0+IXguYmFjayYmKCF1aS5wV2h8fHgud2g9PT11aS5wV2gpJiYoIXVpLnBQZXJz',
'b258fHgud2hvPT09dWkucFBlcnNvbikpLHBlb3BsZT1bLi4ubmV3IFNldChvcGVuLm1hcCh4PT54LndobykpXS5zb3J0KCk7CiAgICBSLnN1Yj0n2KrYp9ix',
'2YrYriAnK3RvZGF5KCk7Ui5zaWduPVtdOwogICAgZm9yKGNvbnN0IHAgb2YgcGVvcGxlKVIuc2VjdGlvbnMucHVzaCh7aDon2KfZhNi52YfYr9ipINin2YTY',
'tNiu2LXZitipOiAnK3AscGI6dHJ1ZSxoZWFkczpbJ9mFJywn2YPZiNivINin2YTYo9iv2KfYqScsJ9in2YTYo9iv2KfYqSAvINin2YTYrNmH2KfYsicsJ9in',
'2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZiicsJ9in2YTZhdiu2LLZhicsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScsJ9mF2YjYudivINin2YTYpdix2KzYp9i5',
'Jywn2LHZgtmFINin2YTYpdiw2YYnXSxyb3dzOm9wZW4uZmlsdGVyKHg9Pngud2hvPT09cCkubWFwKCh4LGspPT5baysxLHguY29kZSx4Lm5hbWUseC5zZXJp',
'YWwseC53aCx4LmRhdGUseC5kdWV8fCcnLHgucmVmfHwnJ10pLHBsZWRnZTon2KPZgtixINij2YbYpyAnK3ArJyDYqNin2LPYqtmE2KfZhSDYp9mE2KPYr9mI',
'2KfYqiDZiNin2YTZhdi52K/Yp9iqINin2YTZhdio2YrZhtipINij2LnZhNin2Ycg2KjYrdin2YTYqSDYs9mE2YrZhdip2Iwg2YjYo9iq2LnZh9ivINio2KfZ',
'hNmF2K3Yp9mB2LjYqSDYudmE2YrZh9inINmI2KXYudin2K/YqtmH2Kcg2LnZhtivINin2YTYt9mE2Kgg2KPZiCDYudmG2K8g2KfZhtiq2YfYp9ihINin2YTY',
'udmF2YTYjCDZiNij2KrYrdmF2YQg2YXYs9ik2YjZhNmK2Kkg2YHZgtiv2YfYpyDYo9mIINiq2YTZgdmH2KcuJyxzaWduOlsn2KfZhNmF2LPYqtmE2YU6ICcr',
'cCwn2KPZhdmK2YYg2KfZhNmF2K7YstmGJywn2KfZhNmF2YfZhtiv2LMg2KfZhNmF2LPYpNmI2YQnXX0pOwogICAgaWYoIXBlb3BsZS5sZW5ndGgpUi5zZWN0',
'aW9ucy5wdXNoKHtoOifZhNinINiq2YjYrNivINi52YfYryDZhdmB2KrZiNit2KknLGhlYWRzOlsn4oCUJ10scm93czpbXX0pOwogIH0KICBpZih0PT09J21v',
'bnRobHknKXsKICAgIGNvbnN0IE09bXYoKSxzdW09KHcsdHlwZXMpPT5NLmZpbHRlcihtPT5tLndoPT09dyYmdHlwZXMuaW5jbHVkZXMobS50eXBlKSkucmVk',
'dWNlKChzLG0pPT5zK251bShtLnF0eSksMCk7CiAgICBjb25zdCBsaW5lcz1bWyfYp9mE2LXYsdmBJyxbJ0lzc3VlJ11dLFsn2KfYs9iq2YTYp9mFINio2LbY',
'p9i52KknLFsnUmVjZWlwdCcsJ1NoaXBtZW50IFJlY2VpcHQnXV0sWyfYqtit2YjZitmEINi12KfYr9ixJyxbJ1RyYW5zZmVyIE91dCddXSxbJ9iq2K3ZiNmK',
'2YQg2YjYp9ix2K8nLFsnVHJhbnNmZXIgSW4nXV0sWyfYpdix2KzYp9i5INiz2YTZitmFINmE2YTZhdiu2LLZhicsWydSZXR1cm4gdG8gU3RvY2snXV0sWyfY',
'pdix2KzYp9i5INiq2KfZhNmBJyxbJ0RhbWFnZWQgUmV0dXJuJ11dLFsn2KrYs9mI2YrYqSDYrNix2K8g2KjYp9mE2LLZitin2K/YqScsWydTdG9jayBBZGp1',
'c3RtZW50ICgrKSddXSxbJ9iq2LPZiNmK2Kkg2KzYsdivINio2KfZhNi52KzYsicsWydTdG9jayBBZGp1c3RtZW50ICgtKSddXV07CiAgICBSLnNlY3Rpb25z',
'LnB1c2goe2g6J9mF2YTYrti1INin2YTYtNmH2LEgKNmD2YXZitin2KopJyxoZWFkczpbJ9in2YTYqNmK2KfZhicsLi4ud2hzLCfYp9mE2KXYrNmF2KfZhNmK',
'J10scm93czpsaW5lcy5tYXAoKFtsLHR5XSk9Pntjb25zdCBxPXdocy5tYXAodz0+c3VtKHcsdHkpKTtyZXR1cm5bbCwuLi5xLm1hcChmbXQpLGZtdChxLnJl',
'ZHVjZSgoYSxjKT0+YStjLDApKV19KX0pOwogICAgY29uc3QgdXNlZD17fTtNLmZpbHRlcihtPT5tLnR5cGU9PT0nSXNzdWUnKS5mb3JFYWNoKG09PnVzZWRb',
'bS5pdGVtXT0odXNlZFttLml0ZW1dfHwwKStudW0obS5xdHkpKTsKICAgIGNvbnN0IHRvcD1PYmplY3QuZW50cmllcyh1c2VkKS5zb3J0KChhLGIpPT5iWzFd',
'LWFbMV0pOwogICAgUi5zZWN0aW9ucy5wdXNoKHtoOifYo9mD2KvYsSDYp9mE2KPYtdmG2KfZgSDYtdix2YHZi9inJyxoZWFkczpbJ9in2YTZg9mI2K8nLCfY',
'p9mE2YjYtdmBJywn2KfZhNmF2LXYsdmI2YEnLCfYp9mE2LHYtdmK2K8g2KfZhNit2KfZhNmKJywn2KfZhNit2KfZhNipINin2YTYrdin2YTZitipJ10scm93',
'czp0b3Auc2xpY2UoMCwxNSkubWFwKChbaWQscV0pPT57Y29uc3QgaT1CWVtpZF07cmV0dXJuW2NkKGlkKSxubShpZCksZm10KHEpLGk/Zm10KGF2KGlkLHVp',
'LnBXaCkpOicnLGk/U05BTUVbc3RhdHVzKGksdWkucFdoKV06JyddfSl9KTsKICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2KPYtdmG2KfZgSDYtdmP2LHZgdiq',
'INiu2YTYp9mEINin2YTYtNmH2LEg2YjYsdi12YrYr9mH2Kcg2KfZhNit2KfZhNmKINmG2KfZgti1JyxoZWFkczpbJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmB',
'Jywn2KfZhNix2LXZitivINin2YTYrdin2YTZiicsJ9in2YTYrdivINin2YTYo9iv2YbZiSddLHJvd3M6dG9wLmZpbHRlcigoW2lkXSk9PkJZW2lkXSYmc3Rh',
'dHVzKEJZW2lkXSx1aS5wV2gpIT09J09LJykubWFwKChbaWRdKT0+W2NkKGlkKSxubShpZCksZm10KGF2KGlkLHVpLnBXaCkpLGZtdChtaW5PZihCWVtpZF0p',
'KV0pfSk7CiAgICBjb25zdCBwZW5kPVRYLmZpbHRlcih4PT5TdHJpbmcoeC5kYXRlKS5zdGFydHNXaXRoKHVpLnBNb250aCkmJighdWkucFdofHx4LndoPT09',
'dWkucFdoKSYmY2hlY2soeCkpOwogICAgUi5zZWN0aW9ucy5wdXNoKHtoOifYrdix2YPYp9iqINiq2K3Yqtin2Kwg2YXYsdin2KzYudipJyxoZWFkczpbJ9in',
'2YTYqtin2LHZitiuJywn2KfZhNit2LHZg9ipJywn2KfZhNmI2LXZgScsJ9ix2YLZhSDYp9mE2KXYsNmGJywn2KfZhNmF2YTYp9it2LjYqSddLHJvd3M6cGVu',
'ZC5tYXAoeD0+W3guZGF0ZSx0bmFtZSh4LnR5cGUpLG5tKHguaXRlbSkseC5yZWZ8fCcnLGNoZWNrKHgpXSl9KTsKICAgIFIuc2VjdGlvbnMucHVzaCh7aDon',
'2LnZh9ivINin2YTYo9iv2YjYp9iqINin2YTZhdmB2KrZiNit2Kkg2K3Yp9mE2YrZi9inJyxoZWFkczpbJ9in2YTYo9iv2KfYqScsJ9in2YTZhdiz2KrZhNmF',
'Jywn2KfZhNmF2K7YstmGJywn2KrYp9ix2YrYriDYp9mE2LXYsdmBJywn2YXZiNi52K8g2KfZhNil2LHYrNin2LknXSxyb3dzOmV4dHJhLnRvb2xzLmZpbHRl',
'cih4PT4heC5iYWNrJiYoIXVpLnBXaHx8eC53aD09PXVpLnBXaCkpLm1hcCh4PT5beC5uYW1lLHgud2hvLHgud2gseC5kYXRlLHguZHVlfHwnJ10pfSk7CiAg',
'fQogIHJldHVybiBSOwp9CmNvbnN0IHRibD0oaGVhZHMscm93cyk9PmA8dGFibGU+PHRoZWFkPjx0cj4ke2hlYWRzLm1hcChoPT5gPHRoPiR7ZXNjKGgpfTwv',
'dGg+YCkuam9pbignJyl9PC90cj48L3RoZWFkPjx0Ym9keT4ke3Jvd3MubWFwKHI9PmA8dHI+JHtyLm1hcChjPT5gPHRkPiR7YyYmdHlwZW9mIGM9PT0nb2Jq',
'ZWN0Jz8oUEhSRS50ZXN0KGMuaW1nKT9gPGltZyBjbGFzcz0iY2kiIHNyYz0iJHtjLmltZ30iIGFsdD0iIj5gOicnKTpgPGJkaT4ke2VzYyhjKX08L2JkaT5g',
'fTwvdGQ+YCkuam9pbignJyl9PC90cj5gKS5qb2luKCcnKXx8YDx0cj48dGQgY29sc3Bhbj0iJHtoZWFkcy5sZW5ndGh9Ij7ZhNinINiq2YjYrNivINio2YrY',
'p9mG2KfYqjwvdGQ+PC90cj5gfTwvdGJvZHk+PC90YWJsZT5gOwpjb25zdCBwYXBlcj1SPT5gPGRpdiBjbGFzcz0icGFwZXIiPjxkaXYgY2xhc3M9InBoIj48',
'ZGl2PjxiIHN0eWxlPSJmb250LXNpemU6MThweCI+JHtlc2MoYnJhbmQuY29tcGFueSl9PC9iPjxkaXYgc3R5bGU9ImZvbnQtc2l6ZToxNnB4Ij4ke2VzYyhS',
'LnRpdGxlKX08L2Rpdj48ZGl2PiR7ZXNjKFIuc3ViKX08L2Rpdj48L2Rpdj4ke2JyYW5kLmxvZ28/YDxpbWcgc3JjPSIke2JyYW5kLmxvZ299IiBhbHQ9IiI+',
'YDonJ308L2Rpdj4ke1Iuc2VjdGlvbnMubWFwKHM9PmA8ZGl2IGNsYXNzPSJzZWMgJHtzLnBiPydwYic6Jyd9Ij48aDM+JHtlc2Mocy5oKX08L2gzPiR7dGJs',
'KHMuaGVhZHMscy5yb3dzKX0ke3MucGxlZGdlP2A8cD4ke2VzYyhzLnBsZWRnZSl9PC9wPmA6Jyd9JHtzLnNpZ24/YDxkaXYgY2xhc3M9InNpZ24iPiR7cy5z',
'aWduLm1hcCh4PT5gPGRpdj4ke2VzYyh4KX08L2Rpdj5gKS5qb2luKCcnKX08L2Rpdj5gOicnfTwvZGl2PmApLmpvaW4oJycpfSR7Ui5zaWduLmxlbmd0aD9g',
'PGRpdiBjbGFzcz0ic2lnbiI+JHtSLnNpZ24ubWFwKHM9PmA8ZGl2PiR7ZXNjKHMpfTwvZGl2PmApLmpvaW4oJycpfTwvZGl2PmA6Jyd9PC9kaXY+YDsKVklF',
'V1MucHJpbnQ9KCk9PnsKICBjb25zdCB0PXVpLnBUeXBlLGRhdGVkPURBVEVELmluY2x1ZGVzKHQpLGxvYz10PT09J3NoZWV0JyxwZW9wbGU9Wy4uLm5ldyBT',
'ZXQoZXh0cmEudG9vbHMuZmlsdGVyKHg9PiF4LmJhY2spLm1hcCh4PT54LndobykpXS5zb3J0KCk7CiAgcmV0dXJuIGA8ZGl2IGNsYXNzPSJjYXJkIGdyaWQi',
'PjxkaXYgY2xhc3M9ImZvcm0iPjxsYWJlbD7ZhtmI2Lkg2KfZhNmI2LHZgtipPHNlbGVjdCBpZD0icFR5cGUiPiR7T2JqZWN0LmVudHJpZXMoUFRZUEVTKS5t',
'YXAoKFtrLHZdKT0+YDxvcHRpb24gdmFsdWU9IiR7a30iICR7dD09PWs/J3NlbGVjdGVkJzonJ30+JHt2fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0',
'PjwvbGFiZWw+JHtkYXRlZD9gPGxhYmVsPtin2YTYtNmH2LE8c2VsZWN0IGlkPSJwTW9udGgiPiR7bW9udGhMaXN0KCkubWFwKG09PmA8b3B0aW9uIHZhbHVl',
'PSIke219IiAke209PT11aS5wTW9udGg/J3NlbGVjdGVkJzonJ30+JHttb250aE5hbWUobSl9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJl',
'bD5gOicnfTxsYWJlbD7Yp9mE2YXYrtiy2YYke3doU2VsKCdwV2gnLHVpLnBXaCx0cnVlKX08L2xhYmVsPiR7bG9jP2A8bGFiZWw+2KrYtdmB2YrYqSDYqNin',
'2YTZhdmI2YLYuTxpbnB1dCBpZD0icExvYyIgdmFsdWU9IiR7ZXNjKHVpLnBMb2MpfSIgcGxhY2Vob2xkZXI9IlNlY3Rpb24oRikiPjwvbGFiZWw+YDonJ30k',
'e3Q9PT0nY3VzdG9keSc/YDxsYWJlbD7Yp9mE2LTYrti1PHNlbGVjdCBpZD0icFBlcnNvbiI+PG9wdGlvbiB2YWx1ZT0iIj7Zg9mEINij2LXYrdin2Kgg2KfZ',
'hNi52YfYr9ipPC9vcHRpb24+JHtwZW9wbGUubWFwKHA9PmA8b3B0aW9uICR7cD09PXVpLnBQZXJzb24/J3NlbGVjdGVkJzonJ30+JHtlc2MocCl9PC9vcHRp',
'b24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD5gOicnfTwvZGl2PgogICR7dD09PSdpbnYnP2A8bGFiZWwgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48',
'aW5wdXQgdHlwZT0iY2hlY2tib3giIGlkPSJwQWN0aXZlIiBzdHlsZT0id2lkdGg6YXV0byIgJHt1aS5wQWN0aXZlPydjaGVja2VkJzonJ30+INin2YTYo9i1',
'2YbYp9mBINin2YTZhNmKINmE2YfYpyDYsdi12YrYryDYo9mIINit2LHZg9ipINmB2YLYtzwvbGFiZWw+YDonJ30KICAke3Q9PT0nc2hlZXQnP2A8bGFiZWwg',
'c3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48aW5wdXQgdHlwZT0iY2hlY2tib3giIGlkPSJibGluZCIgc3R5bGU9IndpZHRoOmF1dG8iICR7dWkuYmxpbmQ/J2No',
'ZWNrZWQnOicnfT4g2KzYsdivINij2LnZhdmJICjZhdmGINi62YrYsSDZhdinINmK2LjZh9ixINix2LXZitivINin2YTZhti42KfZhSk8L2xhYmVsPmA6Jyd9',
'CiAgPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDoxMnB4Ij4ke3dpbmRvdy5jbGF1ZGU/Jyc6JzxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRh',
'dGEtYWN0PSJwcmludCI+2LfYqNin2LnYqSAvINit2YHYuCBQREY8L2J1dHRvbj4nfTxidXR0b24gY2xhc3M9ImJ0biAke3dpbmRvdy5jbGF1ZGU/J3ByaSc6',
'Jyd9IiBkYXRhLWFjdD0id29yZCI+2KrZhtiy2YrZhCBXb3JkPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY29weSI+2YbYs9iuINmE',
'2YTYtdmC2Ycg2YHZiiBXb3JkPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0ieGxzIj7YqtmG2LLZitmEIEV4Y2VsIChDU1YpPC9idXR0',
'b24+PC9kaXY+PC9kaXY+JHtwYXBlcihidWlsZFJlcG9ydCgpKX1gOwp9OwpmdW5jdGlvbiBjb3B5UmVwb3J0KCl7Y29uc3QgZWw9JCgnI2RsZ1tvcGVuXSAu',
'cGFwZXInKXx8JCgnLnBhcGVyJykscj1kb2N1bWVudC5jcmVhdGVSYW5nZSgpO3Iuc2VsZWN0Tm9kZUNvbnRlbnRzKGVsKTtjb25zdCBzPWdldFNlbGVjdGlv',
'bigpO3MucmVtb3ZlQWxsUmFuZ2VzKCk7cy5hZGRSYW5nZShyKTtsZXQgb2s9ZmFsc2U7dHJ5e29rPWRvY3VtZW50LmV4ZWNDb21tYW5kKCdjb3B5Jyl9Y2F0',
'Y2goZSl7fXMucmVtb3ZlQWxsUmFuZ2VzKCk7dG9hc3Qob2s/J9iq2YUg2KfZhNmG2LPYri4g2KfZhNi12YLZhyDZgdmKIFdvcmQnOifYqti52LDYsSDYp9mE',
'2YbYs9iuLiDYrdiv2K8g2KfZhNis2K/ZiNmEINmI2KfZhtiz2K7ZhyDZitiv2YjZitmL2KcnKX0KZnVuY3Rpb24gZG9QcmludChSKXtsZXQgcD0kKCcjcHJp',
'bnQnKTtpZighcCl7cD1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdkaXYnKTtwLmlkPSdwcmludCc7ZG9jdW1lbnQuYm9keS5hcHBlbmRDaGlsZChwKX1wLmlu',
'bmVySFRNTD1wYXBlcihSfHxidWlsZFJlcG9ydCgpKTtzZXRUaW1lb3V0KCgpPT53aW5kb3cucHJpbnQoKSwxNTApfQpmdW5jdGlvbiBkb0Nzdigpe2NvbnN0',
'IFI9YnVpbGRSZXBvcnQoKSxyb3dzPVtbYnJhbmQuY29tcGFueV0sW1IudGl0bGUsUi5zdWJdXTtmb3IoY29uc3QgcyBvZiBSLnNlY3Rpb25zKXJvd3MucHVz',
'aChbXSxbcy5oXSxzLmhlYWRzLC4uLnMucm93cyk7Y3N2KHVpLnBUeXBlKyctJyt1aS5wTW9udGgrJy5jc3YnLHJvd3MubWFwKHI9PnIubWFwKGM9PnR5cGVv',
'ZiBjIT09J3N0cmluZyc/YzovXi0/KFsxLTldXGR7MCwyfSgsXGR7M30pK3xbMS05XVxkKnwwKShcLlxkKyk/JC8udGVzdChjKT9OdW1iZXIoYy5yZXBsYWNl',
'KC8sL2csJycpKTpCQkwudChjKSkpKX0KCi8qIGEgc21hbGwgLmRvY3ggd3JpdGVyOiBhIFpJUCB3aXRoIHN0b3JlZCBlbnRyaWVzICovCmNvbnN0IENSQz1B',
'cnJheS5mcm9tKHtsZW5ndGg6MjU2fSwoXyxuKT0+e2xldCBjPW47Zm9yKGxldCBrPTA7azw4O2srKyljPWMmMT8weEVEQjg4MzIwXihjPj4+MSk6Yz4+PjE7',
'cmV0dXJuIGM+Pj4wfSk7CmZ1bmN0aW9uIHppcChmaWxlcyl7CiAgY29uc3QgZW5jPW5ldyBUZXh0RW5jb2RlcigpLHBhcnRzPVtdLGRpcj1bXTtsZXQgb2Zm',
'PTA7CiAgY29uc3QgdT0obixsZW4pPT5BcnJheS5mcm9tKHtsZW5ndGg6bGVufSwoXyxpKT0+KG4+Pj4oOCppKSkmMjU1KTsKICBmb3IoY29uc3RbbmFtZSxj',
'b250ZW50XW9mIGZpbGVzKXsKICAgIGNvbnN0IG5iPWVuYy5lbmNvZGUobmFtZSksZGF0YT10eXBlb2YgY29udGVudD09PSdzdHJpbmcnP2VuYy5lbmNvZGUo',
'Y29udGVudCk6Y29udGVudDtsZXQgYz1+MDtmb3IoY29uc3QgeCBvZiBkYXRhKWM9Q1JDWyhjXngpJjI1NV1eKGM+Pj44KTtjPX5jPj4+MDsKICAgIGNvbnN0',
'IGNvbW1vbj1bLi4udSgyMCwyKSwuLi51KDB4ODAwLDIpLC4uLnUoMCwyKSwuLi51KDAsMiksLi4udSgweDVCOTEsMiksLi4udShjLDQpLC4uLnUoZGF0YS5s',
'ZW5ndGgsNCksLi4udShkYXRhLmxlbmd0aCw0KSwuLi51KG5iLmxlbmd0aCwyKSwuLi51KDAsMildOwogICAgY29uc3QgbG9jYWw9bmV3IFVpbnQ4QXJyYXko',
'Wy4uLnUoMHgwNDAzNGI1MCw0KSwuLi5jb21tb25dKTtwYXJ0cy5wdXNoKGxvY2FsLG5iLGRhdGEpOwogICAgZGlyLnB1c2gobmV3IFVpbnQ4QXJyYXkoWy4u',
'LnUoMHgwMjAxNGI1MCw0KSwuLi51KDIwLDIpLC4uLmNvbW1vbiwuLi51KDAsMiksLi4udSgwLDIpLC4uLnUoMCwyKSwuLi51KDAsNCksLi4udShvZmYsNCld',
'KSxuYik7CiAgICBvZmYrPWxvY2FsLmxlbmd0aCtuYi5sZW5ndGgrZGF0YS5sZW5ndGg7CiAgfQogIGNvbnN0IHNpemU9ZGlyLnJlZHVjZSgocyxhKT0+cyth',
'Lmxlbmd0aCwwKTsKICByZXR1cm4gbmV3IEJsb2IoWy4uLnBhcnRzLC4uLmRpcixuZXcgVWludDhBcnJheShbLi4udSgweDA2MDU0YjUwLDQpLC4uLnUoMCw0',
'KSwuLi51KGZpbGVzLmxlbmd0aCwyKSwuLi51KGZpbGVzLmxlbmd0aCwyKSwuLi51KHNpemUsNCksLi4udShvZmYsNCksLi4udSgwLDIpXSldLHt0eXBlOidh',
'cHBsaWNhdGlvbi92bmQub3BlbnhtbGZvcm1hdHMtb2ZmaWNlZG9jdW1lbnQud29yZHByb2Nlc3NpbmdtbC5kb2N1bWVudCd9KTsKfQpjb25zdCB4bWw9cz0+',
'ZXNjKFN0cmluZyhzPz8nJykucmVwbGFjZSgvW1x4MDAtXHgwOFx4MEJceDBDXHgwRS1ceDFGXS9nLCcnKSk7CmFzeW5jIGZ1bmN0aW9uIGRvV29yZChSMCxm',
'bmFtZSl7CiAgY29uc3QgUj1SMHx8YnVpbGRSZXBvcnQoKSxlbj1CQkwubGFuZz09PSdlbicsYmlkaT1lbj8nJzonPHc6YmlkaS8+JzsKICBjb25zdCBydW49',
'KHQsc3osYm9sZCk9Pnt0PUJCTC50KFN0cmluZyh0Pz8nJykpO2NvbnN0IGFyPS9bXHUwNjAwLVx1MDZGRl0vLnRlc3QodCk7cmV0dXJuIGA8dzpyPjx3OnJQ',
'cj48dzpyRm9udHMgdzphc2NpaT0iQ2FsaWJyaSIgdzpoQW5zaT0iQ2FsaWJyaSIgdzpjcz0iQXJpYWwiLz4ke2JvbGQ/Jzx3OmIvPjx3OmJDcy8+JzonJ308',
'dzpzeiB3OnZhbD0iJHtzen0iLz48dzpzekNzIHc6dmFsPSIke3N6fSIvPiR7YXI/Jzx3OnJ0bC8+JzonJ308L3c6clByPjx3OnQgeG1sOnNwYWNlPSJwcmVz',
'ZXJ2ZSI+JHt4bWwodCl9PC93OnQ+PC93OnI+YH07CiAgY29uc3QgcGFyYT0odCxzej0yMCxib2xkPWZhbHNlKT0+YDx3OnA+PHc6cFByPiR7YmlkaX08dzpz',
'cGFjaW5nIHc6YWZ0ZXI9IjYwIi8+PC93OnBQcj4ke3J1bih0LHN6LGJvbGQpfTwvdzpwPmA7CiAgY29uc3QgYm9yZGVyPVsndG9wJywnbGVmdCcsJ2JvdHRv',
'bScsJ3JpZ2h0JywnaW5zaWRlSCcsJ2luc2lkZVYnXS5tYXAocz0+YDx3OiR7c30gdzp2YWw9InNpbmdsZSIgdzpzej0iNCIgdzpjb2xvcj0iODA4MDgwIi8+',
'YCkuam9pbignJyk7CiAgY29uc3QgSD0naHR0cDonKycvJysnL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL2RyYXdpbmdtbC8yMDA2Lyc7CiAgY29uc3Qg',
'aW1ncz1bXTtmb3IoY29uc3QgcyBvZiBSLnNlY3Rpb25zKWZvcihjb25zdCByIG9mIHMucm93cylmb3IoY29uc3QgYyBvZiByKWlmKGMmJnR5cGVvZiBjPT09',
'J29iamVjdCcmJlBIUkUudGVzdChjLmltZykpe2NvbnN0IGltPW5ldyBJbWFnZSgpO2ltLnNyYz1jLmltZzthd2FpdCBpbS5kZWNvZGUoKTtjLms9J3JJbWcn',
'K2ltZ3MubGVuZ3RoO2Mudz1pbS53aWR0aDtjLmg9aW0uaGVpZ2h0O2MuYnl0ZXM9VWludDhBcnJheS5mcm9tKGF0b2IoYy5pbWcuc3BsaXQoJywnKVsxXSks',
'eD0+eC5jaGFyQ29kZUF0KDApKTtpbWdzLnB1c2goYyl9CiAgY29uc3QgcGljPWM9PntsZXQgY3k9OTAwMDAwLGN4PU1hdGgucm91bmQoY3kqYy53L2MuaCk7',
'aWYoY3g+MTUwMDAwMCl7Y3g9MTUwMDAwMDtjeT1NYXRoLnJvdW5kKGN4KmMuaC9jLncpfWNvbnN0IG49aW1ncy5pbmRleE9mKGMpO3JldHVybiBgPHc6cD48',
'dzpyPjx3OmRyYXdpbmc+PHdwOmlubGluZT48d3A6ZXh0ZW50IGN4PSIke2N4fSIgY3k9IiR7Y3l9Ii8+PHdwOmRvY1ByIGlkPSIke24rMTB9IiBuYW1lPSJw',
'JHtufSIvPjxhOmdyYXBoaWM+PGE6Z3JhcGhpY0RhdGEgdXJpPSIke0h9cGljdHVyZSI+PHBpYzpwaWM+PHBpYzpudlBpY1ByPjxwaWM6Y052UHIgaWQ9IiR7',
'bisxMH0iIG5hbWU9InAke259LmpwZyIvPjxwaWM6Y052UGljUHIvPjwvcGljOm52UGljUHI+PHBpYzpibGlwRmlsbD48YTpibGlwIHI6ZW1iZWQ9IiR7Yy5r',
'fSIvPjxhOnN0cmV0Y2g+PGE6ZmlsbFJlY3QvPjwvYTpzdHJldGNoPjwvcGljOmJsaXBGaWxsPjxwaWM6c3BQcj48YTp4ZnJtPjxhOm9mZiB4PSIwIiB5PSIw',
'Ii8+PGE6ZXh0IGN4PSIke2N4fSIgY3k9IiR7Y3l9Ii8+PC9hOnhmcm0+PGE6cHJzdEdlb20gcHJzdD0icmVjdCIvPjwvcGljOnNwUHI+PC9waWM6cGljPjwv',
'YTpncmFwaGljRGF0YT48L2E6Z3JhcGhpYz48L3dwOmlubGluZT48L3c6ZHJhd2luZz48L3c6cj48L3c6cD5gfTsKICBjb25zdCB0YWJsZT0oaGVhZHMscm93',
'cyx0YWxsKT0+YDx3OnRibD48dzp0YmxQcj4ke2VuPycnOic8dzpiaWRpVmlzdWFsLz4nfTx3OnRibFcgdzp3PSI1MDAwIiB3OnR5cGU9InBjdCIvPjx3OnRi',
'bEJvcmRlcnM+JHtib3JkZXJ9PC93OnRibEJvcmRlcnM+PC93OnRibFByPjx3OnRibEdyaWQ+JHtoZWFkcy5tYXAoKCk9PmA8dzpncmlkQ29sIHc6dz0iJHtN',
'YXRoLmZsb29yKDE1MDAwL2hlYWRzLmxlbmd0aCl9Ii8+YCkuam9pbignJyl9PC93OnRibEdyaWQ+JHtbaGVhZHMsLi4uKHJvd3MubGVuZ3RoP3Jvd3M6W2hl',
'YWRzLm1hcCgoXyxpKT0+aT8nJzon2YTYpyDYqtmI2KzYryDYqNmK2KfZhtin2KonKV0pXS5tYXAoKHIsaSk9PmA8dzp0cj4ke2k/KHRhbGw/Jzx3OnRyUHI+',
'PHc6dHJIZWlnaHQgdzp2YWw9IjExMDAiIHc6aFJ1bGU9ImF0TGVhc3QiLz48L3c6dHJQcj4nOicnKTonPHc6dHJQcj48dzp0YmxIZWFkZXIvPjwvdzp0clBy',
'Pid9JHtyLm1hcChjPT5gPHc6dGM+PHc6dGNQcj4ke2k/Jyc6Jzx3OnNoZCB3OnZhbD0iY2xlYXIiIHc6ZmlsbD0iRTdFOUVFIi8+J308L3c6dGNQcj4ke2Mm',
'JnR5cGVvZiBjPT09J29iamVjdCc/KGMuaz9waWMoYyk6Jzx3OnAvPicpOmA8dzpwPjx3OnBQcj4ke2JpZGl9PC93OnBQcj4ke3J1bihjLDE2LCFpKX08L3c6',
'cD5gfTwvdzp0Yz5gKS5qb2luKCcnKX08L3c6dHI+YCkuam9pbignJyl9PC93OnRibD5gOwogIGxldCBsb2dvPScnLGZpbGVzPVtdOwogIGlmKGJyYW5kLmxv',
'Z28pewogICAgY29uc3QgaW1nPW5ldyBJbWFnZSgpO2ltZy5zcmM9YnJhbmQubG9nbzthd2FpdCBpbWcuZGVjb2RlKCk7CiAgICBjb25zdCBjeT02NDAwMDAs',
'Y3g9TWF0aC5taW4oMjQwMDAwMCxNYXRoLnJvdW5kKGN5KmltZy53aWR0aC9pbWcuaGVpZ2h0KSk7CiAgICBmaWxlcy5wdXNoKFsnd29yZC9tZWRpYS9sb2dv',
'LnBuZycsVWludDhBcnJheS5mcm9tKGF0b2IoYnJhbmQubG9nby5zcGxpdCgnLCcpWzFdKSxjPT5jLmNoYXJDb2RlQXQoMCkpXSk7CiAgICBsb2dvPWA8dzpw',
'Pjx3OnI+PHc6ZHJhd2luZz48d3A6aW5saW5lPjx3cDpleHRlbnQgY3g9IiR7Y3h9IiBjeT0iJHtjeX0iLz48d3A6ZG9jUHIgaWQ9IjEiIG5hbWU9ImxvZ28i',
'Lz48YTpncmFwaGljPjxhOmdyYXBoaWNEYXRhIHVyaT0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvZHJhd2luZ21sLzIwMDYvcGljdHVy',
'ZSI+PHBpYzpwaWM+PHBpYzpudlBpY1ByPjxwaWM6Y052UHIgaWQ9IjEiIG5hbWU9ImxvZ28ucG5nIi8+PHBpYzpjTnZQaWNQci8+PC9waWM6bnZQaWNQcj48',
'cGljOmJsaXBGaWxsPjxhOmJsaXAgcjplbWJlZD0ickxvZ28iLz48YTpzdHJldGNoPjxhOmZpbGxSZWN0Lz48L2E6c3RyZXRjaD48L3BpYzpibGlwRmlsbD48',
'cGljOnNwUHI+PGE6eGZybT48YTpvZmYgeD0iMCIgeT0iMCIvPjxhOmV4dCBjeD0iJHtjeH0iIGN5PSIke2N5fSIvPjwvYTp4ZnJtPjxhOnByc3RHZW9tIHBy',
'c3Q9InJlY3QiLz48L3BpYzpzcFByPjwvcGljOnBpYz48L2E6Z3JhcGhpY0RhdGE+PC9hOmdyYXBoaWM+PC93cDppbmxpbmU+PC93OmRyYXdpbmc+PC93OnI+',
'PC93OnA+YDsKICB9CiAgY29uc3QgYm9keT1sb2dvK3BhcmEoYnJhbmQuY29tcGFueSwzMix0cnVlKStwYXJhKFIudGl0bGUsMjgsdHJ1ZSkrcGFyYShSLnN1',
'YikrUi5zZWN0aW9ucy5tYXAoKHMsaSk9PihzLnBiJiZpPyc8dzpwPjx3OnI+PHc6YnIgdzp0eXBlPSJwYWdlIi8+PC93OnI+PC93OnA+JzonJykrcGFyYShz',
'LmgsMjIsdHJ1ZSkrdGFibGUocy5oZWFkcyxzLnJvd3MpKyhzLnBsZWRnZT9wYXJhKHMucGxlZGdlKTonJykrKHMuc2lnbj9wYXJhKCcnKStwYXJhKCcnKSt0',
'YWJsZShzLnNpZ24sW3Muc2lnbi5tYXAoKCk9PicgJyldLDEpOicnKSkuam9pbignJykrKFIuc2lnbi5sZW5ndGg/cGFyYSgnJykrcGFyYSgnJykrdGFibGUo',
'Ui5zaWduLFtSLnNpZ24ubWFwKCgpPT4nICcpXSwxKTonJyk7CiAgY29uc3QgcmVscz0obGlzdCk9PmA8P3htbCB2ZXJzaW9uPSIxLjAiIGVuY29kaW5nPSJV',
'VEYtOCIgc3RhbmRhbG9uZT0ieWVzIj8+PFJlbGF0aW9uc2hpcHMgeG1sbnM9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL3BhY2thZ2Uv',
'MjAwNi9yZWxhdGlvbnNoaXBzIj4ke2xpc3R9PC9SZWxhdGlvbnNoaXBzPmA7CiAgaW1ncy5mb3JFYWNoKGM9PmZpbGVzLnB1c2goWyd3b3JkL21lZGlhLycr',
'Yy5rKycuanBnJyxjLmJ5dGVzXSkpOwogIGZpbGVzLnVuc2hpZnQoWydbQ29udGVudF9UeXBlc10ueG1sJywnPD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGlu',
'Zz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/PjxUeXBlcyB4bWxucz0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvcGFja2FnZS8yMDA2',
'L2NvbnRlbnQtdHlwZXMiPjxEZWZhdWx0IEV4dGVuc2lvbj0icmVscyIgQ29udGVudFR5cGU9ImFwcGxpY2F0aW9uL3ZuZC5vcGVueG1sZm9ybWF0cy1wYWNr',
'YWdlLnJlbGF0aW9uc2hpcHMreG1sIi8+PERlZmF1bHQgRXh0ZW5zaW9uPSJ4bWwiIENvbnRlbnRUeXBlPSJhcHBsaWNhdGlvbi94bWwiLz48RGVmYXVsdCBF',
'eHRlbnNpb249InBuZyIgQ29udGVudFR5cGU9ImltYWdlL3BuZyIvPjxEZWZhdWx0IEV4dGVuc2lvbj0ianBnIiBDb250ZW50VHlwZT0iaW1hZ2UvanBlZyIv',
'PjxPdmVycmlkZSBQYXJ0TmFtZT0iL3dvcmQvZG9jdW1lbnQueG1sIiBDb250ZW50VHlwZT0iYXBwbGljYXRpb24vdm5kLm9wZW54bWxmb3JtYXRzLW9mZmlj',
'ZWRvY3VtZW50LndvcmRwcm9jZXNzaW5nbWwuZG9jdW1lbnQubWFpbit4bWwiLz48L1R5cGVzPiddLAogICAgWydfcmVscy8ucmVscycscmVscygnPFJlbGF0',
'aW9uc2hpcCBJZD0icklkMSIgVHlwZT0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNo',
'aXBzL29mZmljZURvY3VtZW50IiBUYXJnZXQ9IndvcmQvZG9jdW1lbnQueG1sIi8+JyldLAogICAgWyd3b3JkL19yZWxzL2RvY3VtZW50LnhtbC5yZWxzJyxy',
'ZWxzKGltZ3MubWFwKGM9PmA8UmVsYXRpb25zaGlwIElkPSIke2Mua30iIFR5cGU9IiR7SH0uLi9vZmZpY2VEb2N1bWVudC8yMDA2L3JlbGF0aW9uc2hpcHMv',
'aW1hZ2UiIFRhcmdldD0ibWVkaWEvJHtjLmt9LmpwZyIvPmApLmpvaW4oJycpKyhicmFuZC5sb2dvPyc8UmVsYXRpb25zaGlwIElkPSJyTG9nbyIgVHlwZT0i',
'aHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNoaXBzL2ltYWdlIiBUYXJnZXQ9Im1lZGlh',
'L2xvZ28ucG5nIi8+JzonJykpIF0sCiAgICBbJ3dvcmQvZG9jdW1lbnQueG1sJyxgPD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5k',
'YWxvbmU9InllcyI/Pjx3OmRvY3VtZW50IHhtbG5zOnc9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL3dvcmRwcm9jZXNzaW5nbWwvMjAw',
'Ni9tYWluIiB4bWxuczpyPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9vZmZpY2VEb2N1bWVudC8yMDA2L3JlbGF0aW9uc2hpcHMiIHht',
'bG5zOndwPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9kcmF3aW5nbWwvMjAwNi93b3JkcHJvY2Vzc2luZ0RyYXdpbmciIHhtbG5zOmE9',
'Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL2RyYXdpbmdtbC8yMDA2L21haW4iIHhtbG5zOnBpYz0iaHR0cDpcL1wvc2NoZW1hcy5vcGVu',
'eG1sZm9ybWF0cy5vcmcvZHJhd2luZ21sLzIwMDYvcGljdHVyZSI+PHc6Ym9keT4ke2JvZHl9PHc6c2VjdFByPjx3OnBnU3ogdzp3PSIxNjgzOCIgdzpoPSIx',
'MTkwNiIgdzpvcmllbnQ9ImxhbmRzY2FwZSIvPjx3OnBnTWFyIHc6dG9wPSI3MjAiIHc6cmlnaHQ9IjcyMCIgdzpib3R0b209IjcyMCIgdzpsZWZ0PSI3MjAi',
'IHc6aGVhZGVyPSIzNjAiIHc6Zm9vdGVyPSIzNjAiIHc6Z3V0dGVyPSIwIi8+JHtiaWRpfTwvdzpzZWN0UHI+PC93OmJvZHk+PC93OmRvY3VtZW50PmBdKTsK',
'ICBzYXZlKGZuYW1lfHx1aS5wVHlwZSsnLScrKERBVEVELmluY2x1ZGVzKHVpLnBUeXBlKT91aS5wTW9udGg6dG9kYXkoKSkrJy5kb2N4Jyx6aXAoZmlsZXMp',
'KTsKfQoKLyogLS0tLS0tLS0tLSBjdXN0b2R5IGZvcm1zIChtdWx0aS1pdGVtLCB3aXRoIHBob3RvcyBhbmQgc2lnbmF0dXJlcykgLS0tLS0tLS0tLSAqLwpj',
'b25zdCBQSD17fSxQSFJFPS9eZGF0YTppbWFnZVwvanBlZztiYXNlNjQsW0EtWmEtejAtOStcLz1dKyQvOwphc3luYyBmdW5jdGlvbiBwdXRQaG90byhpZCxk',
'YXRhKXsKICBQSFtpZF09ZGF0YTsKICBpZihHUylyZXR1cm4gY2FsbCgnc2F2ZVBob3RvJyxbaWQsZGF0YV0pLnRoZW4oKCk9PnRydWUsZmFpbCk7CiAgaWYo',
'b25saW5lKXt0cnl7YXdhaXQgZGIuZG9jKCdjcGhvdG9zLycraWQpLnNldCh7ZDpkYXRhfSk7cmV0dXJuIHRydWV9Y2F0Y2goZSl7dG9hc3QoJ9ix2YHYuSDY',
'p9mE2LXZiNix2Kkg2YTZhSDZitiq2YUuINiq2KPZg9ivINmF2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE2KrYudiv2YrZhCcp',
'O3JldHVybiBmYWxzZX19CiAgdHJ5e2NvbnN0IG09SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItY3BoJyl8fCd7fScpO21baWRdPWRhdGE7',
'bG9jYWxTdG9yYWdlLnNldEl0ZW0oJ2JiLWNwaCcsSlNPTi5zdHJpbmdpZnkobSkpO3JldHVybiB0cnVlfWNhdGNoKGUpe3RvYXN0KCfZhdiz2KfYrdipINin',
'2YTZhdiq2LXZgditINmF2YXYqtmE2KbYqdiMINin2YTYtdmI2LHYqSDZhNmFINiq2Y/YrdmB2LgnKTtyZXR1cm4gZmFsc2V9Cn0KYXN5bmMgZnVuY3Rpb24g',
'Z2V0UGhvdG8oaWQpewogIGlmKCFpZClyZXR1cm4nJztpZihQSFtpZF0pcmV0dXJuIFBIW2lkXTtsZXQgZD0nJzsKICB0cnl7aWYoR1MpZD0oKGF3YWl0IGNh',
'bGwoJ2dldFBob3RvcycsW1tpZF1dKSl8fHt9KVtpZF18fCcnO2Vsc2UgaWYob25saW5lKWQ9KGF3YWl0IGRiLmRvYygnY3Bob3Rvcy8nK2lkKS5nZXQoKSku',
'ZGF0YSgpPy5kfHwnJztlbHNlIGQ9SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItY3BoJyl8fCd7fScpW2lkXXx8Jyd9Y2F0Y2goZSl7fQog',
'IGlmKFBIUkUudGVzdChkKSYmZC5sZW5ndGg8PTYwMDAwKVBIW2lkXT1kO3JldHVybiBQSFtpZF18fCcnOwp9CmNvbnN0IHBob3RvU21hbGw9ZmlsZT0+bmV3',
'IFByb21pc2UoKG9rLG5vKT0+e2NvbnN0IGltZz1uZXcgSW1hZ2UoKSx1cmw9VVJMLmNyZWF0ZU9iamVjdFVSTChmaWxlKTsKICBpbWcub25sb2FkPSgpPT57',
'bGV0IG1heD01MjAscT0uNzIsb3V0PScnO2ZvcihsZXQgbj0wO248ODtuKyspe2NvbnN0IGs9TWF0aC5taW4oMSxtYXgvTWF0aC5tYXgoaW1nLndpZHRoLGlt',
'Zy5oZWlnaHQpKSxjPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2NhbnZhcycpO2Mud2lkdGg9TWF0aC5tYXgoMSxpbWcud2lkdGgqa3wwKTtjLmhlaWdodD1N',
'YXRoLm1heCgxLGltZy5oZWlnaHQqa3wwKTtjb25zdCBnPWMuZ2V0Q29udGV4dCgnMmQnKTtnLmZpbGxTdHlsZT0nI2ZmZic7Zy5maWxsUmVjdCgwLDAsYy53',
'aWR0aCxjLmhlaWdodCk7Zy5kcmF3SW1hZ2UoaW1nLDAsMCxjLndpZHRoLGMuaGVpZ2h0KTtvdXQ9Yy50b0RhdGFVUkwoJ2ltYWdlL2pwZWcnLHEpO2lmKG91',
'dC5sZW5ndGg8PTQ0MDAwKWJyZWFrO21heD1tYXgqLjg1fDA7cT1NYXRoLm1heCguNCxxLS4wNil9VVJMLnJldm9rZU9iamVjdFVSTCh1cmwpO291dC5sZW5n',
'dGg8PTQ4MDAwP29rKG91dCk6bm8oKX07CiAgaW1nLm9uZXJyb3I9KCk9PntVUkwucmV2b2tlT2JqZWN0VVJMKHVybCk7bm8oKX07aW1nLnNyYz11cmx9KTsK',
'bGV0IGNmPW51bGw7CmNvbnN0IGN1c3RObz0oKT0+J0NVLScrU3RyaW5nKE1hdGgubWF4KDAsLi4uZXh0cmEuY3VzdC5tYXAoYz0+cGFyc2VJbnQoU3RyaW5n',
'KGMubm8pLnJlcGxhY2UoL1xEL2csJycpKXx8MCkpKzEpLnBhZFN0YXJ0KDQsJzAnKTsKY29uc3QgY3VzdFN0YXRlPWM9Pntjb25zdCBuPWMubGluZXMuZmls',
'dGVyKGw9PmwuYmFjaykubGVuZ3RoO3JldHVybiBuPT09MD8nb3Blbic6bj09PWMubGluZXMubGVuZ3RoPydiYWNrJzoncGFydCd9Owpjb25zdCBDU1Q9e29w',
'ZW46WyfZgdmKINin2YTYudmH2K/YqScsJ3dhcm4nXSxwYXJ0Olsn2LHYrNi5INis2LLYoScsJ3dhcm4nXSxiYWNrOlsn2LHYrNi52Kog2YPZhNmH2KcnLCdv',
'ayddfTsKVklFV1MuY3VzdD0oKT0+YDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206MTBweDtqdXN0aWZ5',
'LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbiI+PHNwYW4gY2xhc3M9Im11dCI+2LPZhtivINmI2KfYrdivINmF2YXZg9mGINmK2LbZhSDYo9i12YbYp9mBINmD2KrZ',
'itix2Iwg2YTZg9mEINi12YbZgSDYtdmI2LHYqdiMINmI2YrYqti32KjYuSDZhNmE2KrZiNmC2YrYuS48L3NwYW4+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIg',
'ZGF0YS1hY3Q9Im5ld2N1c3QiPisg2LPZhtivINi52YfYr9ipINis2K/ZitivPC9idXR0b24+PC9kaXY+JHt0YWJsZShbJ9ix2YLZhSDYp9mE2LPZhtivJywn',
'2KfZhNiq2KfYsdmK2K4nLCfYp9mE2YXYs9iq2YTZhScsJ9in2YTZhdmP2LPZhNmQ2ZHZhScsJ9i52K/YryDYp9mE2KjZhtmI2K8nLCfYp9mE2K3Yp9mE2Kkn',
'LCcnXSxbLi4uZXh0cmEuY3VzdF0uc29ydCgoYSxiKT0+U3RyaW5nKGIuZGF0ZSkubG9jYWxlQ29tcGFyZShhLmRhdGUpfHxTdHJpbmcoYi5ubykubG9jYWxl',
'Q29tcGFyZShhLm5vKSkubWFwKGM9Pntjb25zdCBzPWN1c3RTdGF0ZShjKTtyZXR1cm4gYDx0cj48dGQ+JHtlc2MoYy5ubyl9PC90ZD48dGQ+JHtlc2MoYy5k',
'YXRlKX08L3RkPjx0ZD4ke2VzYyhjLndobyl9PC90ZD48dGQ+JHtlc2MoYy5oYW5kKX08L3RkPjx0ZD4ke2MubGluZXMubGVuZ3RofTwvdGQ+PHRkPjxzcGFu',
'IGNsYXNzPSJwaWxsICR7Q1NUW3NdWzFdfSI+JHtDU1Rbc11bMF19PC9zcGFuPjwvdGQ+PHRkPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1jdmlldz0iJHtl',
'c2MoYy5pZCl9Ij7Yudix2LYg2YjYt9io2KfYudipPC9idXR0b24+PC90ZD48L3RyPmB9KS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDYs9mG2K/Yp9iqINi5',
'2YfYr9ipINio2LnYrycpfTwvZGl2PmA7CmNvbnN0IGxpbmVIdG1sPShsLGkpPT5gPGRpdiBjbGFzcz0iY2FyZCIgc3R5bGU9Im1hcmdpbjoxMHB4IDA7cGFk',
'ZGluZzoxMnB4Ij48ZGl2IGNsYXNzPSJmb3JtIj4ke2ZpZWxkKCduYW1lJywn2KfZhNij2K/Yp9ipIC8g2KfZhNi12YbZgScsbC5uYW1lLCd0ZXh0JyxgcmVx',
'dWlyZWQgZGF0YS1mPSJuYW1lIiBkYXRhLWk9IiR7aX0iYCl9JHtmaWVsZCgnY29kZScsJ9in2YTZg9mI2K8nLGwuY29kZSwndGV4dCcsYGRhdGEtZj0iY29k',
'ZSIgZGF0YS1pPSIke2l9ImApfSR7ZmllbGQoJ3NlcmlhbCcsJ9in2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZiicsbC5zZXJpYWwsJ3RleHQnLGBkYXRhLWY9',
'InNlcmlhbCIgZGF0YS1pPSIke2l9ImApfSR7ZmllbGQoJ3F0eScsJ9in2YTZg9mF2YrYqScsbC5xdHksJ251bWJlcicsYG1pbj0iMC4wMSIgc3RlcD0iYW55',
'IiBkYXRhLWY9InF0eSIgZGF0YS1pPSIke2l9ImApfTxsYWJlbD7Yp9mE2K3Yp9mE2Kk8c2VsZWN0IGRhdGEtZj0iY29uZCIgZGF0YS1pPSIke2l9Ij4ke0NP',
'TkRTLm1hcChjPT5gPG9wdGlvbiAke2wuY29uZD09PWM/J3NlbGVjdGVkJzonJ30+JHtjfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+',
'PC9kaXY+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHg7YWxpZ24taXRlbXM6Y2VudGVyIj4ke1BIW2wucGhvdG9dP2A8aW1nIHNyYz0i',
'JHtQSFtsLnBob3RvXX0iIGFsdD0iIiBzdHlsZT0iaGVpZ2h0OjY0cHg7Ym9yZGVyLXJhZGl1czo4cHg7Ym9yZGVyOjFweCBzb2xpZCB2YXIoLS1saW5lKSI+',
'YDonPHNwYW4gY2xhc3M9Im11dCI+2YTYpyDYqtmI2KzYryDYtdmI2LHYqTwvc3Bhbj4nfTxsYWJlbCBjbGFzcz0iYnRuICR7UEhbbC5waG90b10/Jyc6J3By',
'aSd9IiBzdHlsZT0iZmxleDowIDAgYXV0bztmb250LXNpemU6MTNweCI+8J+TtyAke1BIW2wucGhvdG9dPyfYqti62YrZitixINin2YTYtdmI2LHYqSc6J9i1',
'2YjZkdixINij2Ygg2KfYrtiq2LEg2LXZiNix2KknfTxpbnB1dCB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGNhcHR1cmU9ImVudmlyb25tZW50IiBo',
'aWRkZW4gZGF0YS1waG90bz0iJHtpfSI+PC9sYWJlbD4ke2NmLmxpbmVzLmxlbmd0aD4xP2A8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBiYWQi',
'IGRhdGEtcm1saW5lPSIke2l9Ij7Yrdiw2YEg2KfZhNio2YbYrzwvYnV0dG9uPmA6Jyd9PC9kaXY+PC9kaXY+YDsKZnVuY3Rpb24gZHJhd0NGKCl7CiAgY29u',
'c3QgZWw9ZG9jdW1lbnQuYWN0aXZlRWxlbWVudDsKICAkKCcjZGxnJykuY2xhc3NOYW1lPSd3aWRlJzsKICAkKCcjZGxnJykuaW5uZXJIVE1MPWA8Zm9ybSBp',
'ZD0iY3VzdEZvcm0iPjxoMj7Ys9mG2K8g2LnZh9iv2Kkg2KzYr9mK2K88L2gyPjxkaXYgY2xhc3M9ImZvcm0iPjxsYWJlbD7Yp9mE2YXYs9iq2YTZhTxpbnB1',
'dCBkYXRhLWY9IndobyIgbGlzdD0icmN2IiB2YWx1ZT0iJHtlc2MoY2Yud2hvKX0iIHJlcXVpcmVkIGF1dG9jb21wbGV0ZT0ib2ZmIj48L2xhYmVsPjxkYXRh',
'bGlzdCBpZD0icmN2Ij4ke1suLi5uZXcgU2V0KFsuLi5CQVNFLnBlb3BsZS5maWx0ZXIocD0+cFszXT09PSdFbGVjdHJpY2FsIFRlYW0nKS5tYXAocD0+cFsx',
'XSksLi4uZXh0cmEuY3VzdC5tYXAoYz0+Yy53aG8pXSldLm1hcChuPT5gPG9wdGlvbiB2YWx1ZT0iJHtlc2Mobil9Ij5gKS5qb2luKCcnKX08L2RhdGFsaXN0',
'PiR7cGVyc29uKCdoYW5kJywn2KfZhNmF2Y/Ys9mE2ZDZkdmFJywnV2FyZWhvdXNlIFRlYW0nLGNmLmhhbmQpLnJlcGxhY2UoJzxzZWxlY3QgbmFtZT0iaGFu',
'ZCI+JywnPHNlbGVjdCBuYW1lPSJoYW5kIiBkYXRhLWY9ImhhbmQiPicpfSR7ZmllbGQoJ2RhdGUnLCfYp9mE2KrYp9ix2YrYricsY2YuZGF0ZSwnZGF0ZScs',
'J3JlcXVpcmVkIGRhdGEtZj0iZGF0ZSInKX0ke2ZpZWxkKCdub3RlcycsJ9mF2YTYp9it2LjYp9iqJyxjZi5ub3RlcywndGV4dCcsJ2RhdGEtZj0ibm90ZXMi',
'Jyl9PC9kaXY+JHtjZi5saW5lcy5tYXAobGluZUh0bWwpLmpvaW4oJycpfTxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJi',
'dG4iIGRhdGEtYWN0PSJhZGRsaW5lIj4rINil2LbYp9mB2Kkg2KjZhtivPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4INin2YTYs9mG',
'2K88L2J1dHRvbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7YpdmE2LrYp9ihPC9idXR0b24+PC9kaXY+PC9m',
'b3JtPmA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsKfQphc3luYyBmdW5jdGlvbiB2aWV3Q3VzdChpZCl7CiAgY29uc3Qg',
'Yz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWlkKTtpZighYylyZXR1cm47CiAgYXdhaXQgUHJvbWlzZS5hbGwoYy5saW5lcy5tYXAobD0+Z2V0UGhvdG8o',
'bC5waG90bykpKTsKICBjb25zdCBzPWN1c3RTdGF0ZShjKTsKICAkKCcjZGxnJykuY2xhc3NOYW1lPSd3aWRlJzsKICAkKCcjZGxnJykuaW5uZXJIVE1MPWA8',
'ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbjttYXJnaW4tYm90dG9tOjhweCI+PGgyPiR7ZXNjKGMubm8pfSA8',
'c3BhbiBjbGFzcz0icGlsbCAke0NTVFtzXVsxXX0iPiR7Q1NUW3NdWzBdfTwvc3Bhbj48L2gyPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3Nl',
'Ij7Ypdi62YTYp9mCPC9idXR0b24+PC9kaXY+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij4ke3dpbmRvdy5jbGF1ZGU/Jyc6',
'YDxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtY3ByaW50PSIke2VzYyhpZCl9Ij7Yt9io2KfYudipINmE2YTYqtmI2YLZiti5PC9idXR0b24+YH08YnV0',
'dG9uIGNsYXNzPSJidG4gJHt3aW5kb3cuY2xhdWRlPydwcmknOicnfSIgZGF0YS1jd29yZD0iJHtlc2MoaWQpfSI+2KrZhtiy2YrZhCBXb3JkPC9idXR0b24+',
'PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWNjb3B5PSIxIj7Zhtiz2K4g2YTZhNi12YLZhyDZgdmKIFdvcmQ8L2J1dHRvbj48L2Rpdj4ke3BhcGVyKGN1c3RS',
'ZXBvcnQoYykpfTxoMz7Yqtiz2KzZitmEINin2YTYpdix2KzYp9i5PC9oMz4ke3RhYmxlKFsn2KfZhNio2YbYrycsJ9in2YTYrdin2YTYqScsJyddLGMubGlu',
'ZXMubWFwKChsLGkpPT5gPHRyPjx0ZD48YmRpPiR7ZXNjKGwubmFtZSl9PC9iZGk+IDxzcGFuIGNsYXNzPSJtdXQiPiR7ZXNjKGwuc2VyaWFsKX08L3NwYW4+',
'PC90ZD48dGQ+JHtsLmJhY2s/J9ix2KzYuSAnK2VzYyhsLmJhY2spOifZgdmKINin2YTYudmH2K/YqSd9PC90ZD48dGQ+JHtsLmJhY2s/Jyc6YDxidXR0b24g',
'Y2xhc3M9ImJ0biIgZGF0YS1jYmFjaz0iJHtlc2MoaWQpfXwke2l9Ij7Yqtiz2KzZitmEINin2YTYpdix2KzYp9i5PC9idXR0b24+YH08L3RkPjwvdHI+YCku',
'am9pbignJykpfTxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6MTBweCI+PGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1jZGVsPSIke2Vz',
'YyhpZCl9Ij7Yrdiw2YEg2KfZhNiz2YbYrzwvYnV0dG9uPjwvZGl2PmA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsKfQpj',
'b25zdCBjdXN0UmVwb3J0PWM9Pih7dGl0bGU6J9iz2YbYryDYqtiz2YTZitmFINi52YfYr9ipINi02K7YtdmK2KknLHN1Yjon2LHZgtmFICcrYy5ubysnIMK3',
'ICcrYy5kYXRlLHNlY3Rpb25zOlsKICB7aDon2KjZitin2YbYp9iqINin2YTYs9mG2K8nLGhlYWRzOlsn2KfZhNmF2LPYqtmE2YUnLCfYp9mE2YXZj9iz2YTZ',
'kNmR2YUnLCfYp9mE2KrYp9ix2YrYricsJ9ix2YLZhSDYp9mE2LPZhtivJywn2YXZhNin2K3YuNin2KonXSxyb3dzOltbYy53aG8sYy5oYW5kLGMuZGF0ZSxj',
'Lm5vLGMubm90ZXN8fCcnXV19LAogIHtoOifYqNmG2YjYryDYp9mE2LnZh9iv2KknLGhlYWRzOlsn2YUnLCfYp9mE2KPYr9in2KkgLyDYp9mE2LXZhtmBJywn',
'2KfZhNmD2YjYrycsJ9in2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZiicsJ9in2YTZg9mF2YrYqScsJ9in2YTYrdin2YTYqScsJ9in2YTYtdmI2LHYqSddLHJv',
'd3M6Yy5saW5lcy5tYXAoKGwsaSk9PltpKzEsbC5uYW1lLGwuY29kZSxsLnNlcmlhbCxsLnF0eSxsLmNvbmQse2ltZzpQSFtsLnBob3RvXXx8Jyd9XSksCiAg',
'IHBsZWRnZTon2KPZgtixINij2YbYpyAnK2Mud2hvKycg2KjYp9iz2KrZhNin2YUg2KfZhNij2K/ZiNin2Kog2YjYp9mE2YXYudiv2KfYqiDYp9mE2YXYqNmK',
'2YbYqSDYo9i52YTYp9mHINmI2LXZiNix2YfYpyDYp9mE2YXYsdmB2YLYqSDYqNit2KfZhNiq2YfYpyDYp9mE2YXZiNi22K3YqdiMINmI2KPYqti52YfYryDY',
'qNin2YTZhdit2KfZgdi42Kkg2LnZhNmK2YfYpyDZiNil2LnYp9iv2KrZh9inINi52YbYryDYp9mE2LfZhNioINij2Ygg2LnZhtivINin2YbYqtmH2KfYoSDY',
'p9mE2LnZhdmE2Iwg2YjYo9iq2K3ZhdmEINmF2LPYpNmI2YTZitipINmB2YLYr9mH2Kcg2KPZiCDYqtmE2YHZh9inLicsCiAgIHNpZ246WyfYp9mE2YXYs9iq',
'2YTZhTogJytjLndobysnIOKAlCDYp9mE2KrZiNmC2YrYuScsJ9in2YTZhdmP2LPZhNmQ2ZHZhTogJytjLmhhbmQrJyDigJQg2KfZhNiq2YjZgtmK2LknLCfY',
'o9mF2YrZhiDYp9mE2YXYrtiy2YYnXX1dLHNpZ246W119KTsKYXN5bmMgZnVuY3Rpb24gc2F2ZUNGKGYsYnRuKXsKICBjb25zdCBMPWNmLmxpbmVzLm1hcChs',
'PT4oey4uLmwsbmFtZTpsLm5hbWUudHJpbSgpLHF0eTpudW0obC5xdHkpfHwxfSkpOwogIGlmKCFjZi53aG8udHJpbSgpKXJldHVybiB0b2FzdCgn2KfZg9iq',
'2Kgg2KfYs9mFINin2YTZhdiz2KrZhNmFJyk7aWYoIWNmLmhhbmQpcmV0dXJuIHRvYXN0KCfYp9iu2KrYsSDYp9mE2YXZj9iz2YTZkNmR2YUnKTsKICBpZihM',
'LnNvbWUobD0+IWwubmFtZSkpcmV0dXJuIHRvYXN0KCfYp9mD2KrYqCDYp9iz2YUg2YPZhCDYqNmG2K8nKTsKICBpZihMLnNvbWUobD0+IWwucGhvdG8pKXJl',
'dHVybiB0b2FzdCgn2YTYp9iy2YUg2LXZiNix2Kkg2YTZg9mEINio2YbYrycpOwogIGJ0bi5kaXNhYmxlZD10cnVlO3VpLndobz1jZi5oYW5kO2tlZXAoKTsK',
'ICBmb3IoY29uc3QgbCBvZiBMKWlmKGwuaXNuZXcmJiFhd2FpdCBwdXRQaG90byhsLnBob3RvLFBIW2wucGhvdG9dKSl7YnRuLmRpc2FibGVkPWZhbHNlO3Jl',
'dHVybn0KICBjb25zdCBkb2M9e25vOmN1c3RObygpLGRhdGU6Y2YuZGF0ZSx3aG86Y2Yud2hvLnRyaW0oKSxoYW5kOmNmLmhhbmQsbm90ZXM6Y2Yubm90ZXMu',
'dHJpbSgpLGxpbmVzOkwubWFwKGw9Pih7bmFtZTpsLm5hbWUsY29kZTpsLmNvZGUudHJpbSgpLHNlcmlhbDpsLnNlcmlhbC50cmltKCkscXR5OmwucXR5LGNv',
'bmQ6bC5jb25kLHBob3RvOmwucGhvdG8sYmFjazonJ30pKSxhdDpEYXRlLm5vdygpfTsKICBpZihhd2FpdCB3cml0ZSgnY3VzdCcsdWlkKCdjJyksZG9jKSl7',
'JCgnI2RsZycpLmNsb3NlKCk7Y2Y9bnVsbDtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYrdmB2Lgg2KfZhNiz2YbYryAnK2RvYy5ubyl9ZWxzZSBidG4uZGlzYWJs',
'ZWQ9ZmFsc2U7Cn0KCi8qIC0tLS0tLS0tLS0gcHJldmlvdXMgeWVhcnMgLS0tLS0tLS0tLSAqLwpmdW5jdGlvbiBwYXJzZUNTVih0KXtjb25zdCByb3dzPVtd',
'O2xldCByPVtdLGM9JycscT1mYWxzZTt0PXQucmVwbGFjZSgvXlx1ZmVmZi8sJycpO2ZvcihsZXQgaT0wO2k8dC5sZW5ndGg7aSsrKXtjb25zdCBjaD10W2ld',
'O2lmKHEpe2lmKGNoPT09JyInKXtpZih0W2krMV09PT0nIicpe2MrPSciJztpKyt9ZWxzZSBxPWZhbHNlfWVsc2UgYys9Y2h9ZWxzZSBpZihjaD09PSciJylx',
'PXRydWU7ZWxzZSBpZihjaD09PScsJ3x8Y2g9PT0nOyd8fGNoPT09J1x0Jyl7ci5wdXNoKGMpO2M9Jyd9ZWxzZSBpZihjaD09PSdcbid8fGNoPT09J1xyJyl7',
'aWYoY2g9PT0nXHInJiZ0W2krMV09PT0nXG4nKWkrKztyLnB1c2goYyk7Yz0nJztpZihyLnNvbWUoeD0+eCE9PScnKSlyb3dzLnB1c2gocik7cj1bXX1lbHNl',
'IGMrPWNofXIucHVzaChjKTtpZihyLnNvbWUoeD0+eCE9PScnKSlyb3dzLnB1c2gocik7cmV0dXJuIHJvd3N9CmNvbnN0IHBkYXRlPXY9Pnt2PVN0cmluZyh2',
'Pz8nJykudHJpbSgpO2xldCBtO2lmKC9eXGR7NH0tXGR7Mn0tXGR7Mn0vLnRlc3QodikpcmV0dXJuIHYuc2xpY2UoMCwxMCk7aWYobT12Lm1hdGNoKC9eKFxk',
'ezEsMn0pW1wvXC0uXShcZHsxLDJ9KVtcL1wtLl0oXGR7NH0pLykpcmV0dXJuIG1bM10rJy0nK21bMl0ucGFkU3RhcnQoMiwnMCcpKyctJyttWzFdLnBhZFN0',
'YXJ0KDIsJzAnKTtpZigvXlxkezV9JC8udGVzdCh2KSlyZXR1cm4gbmV3IERhdGUoRGF0ZS5VVEMoMTg5OSwxMSwzMCkrdio4NjRlNSkudG9JU09TdHJpbmco',
'KS5zbGljZSgwLDEwKTtyZXR1cm4nJ307CmFzeW5jIGZ1bmN0aW9uIHBlcnNpc3RQYXN0KCl7CiAgaWYoIW9ubGluZSl7dHJ5e2xvY2FsU3RvcmFnZS5zZXRJ',
'dGVtKCdiYi1wYXN0JyxKU09OLnN0cmluZ2lmeShwYXN0RG9jcykpO3JldHVybiB0cnVlfWNhdGNoKGUpe3RvYXN0KCfZhdiz2KfYrdipINin2YTZhdiq2LXZ',
'gditINmF2YXYqtmE2KbYqdiMINin2YTYs9mG2Kkg2YTZhSDYqtmP2K3Zgdi4Jyk7cmV0dXJuIGZhbHNlfX1yZXR1cm4gdHJ1ZX0KYXN5bmMgZnVuY3Rpb24g',
'aW1wb3J0UGFzdChmaWxlKXsKICBpZihHUylyZXR1cm4gdG9hc3QoJ9mB2Yog2YjYtti5INin2YTYtNmK2Ko6INij2LbZgSDYqtin2KggSGlzdG9yeV8yMDI1',
'INio2YbZgdizINiq2LHYqtmK2Kgg2KPYudmF2K/YqSBIaXN0b3J5XzIwMjYg2YjZh9mK2LjZh9ixINiq2YTZgtin2KbZitmL2KcnKTsKICBjb25zdCByb3dz',
'PXBhcnNlQ1NWKGF3YWl0IGZpbGUudGV4dCgpKTtpZihyb3dzLmxlbmd0aDwyKXJldHVybiB0b2FzdCgn2KfZhNmF2YTZgSDZgdin2LbZiicpOwogIGNvbnN0',
'IEg9cm93c1swXS5tYXAoeD0+eC50b0xvd2VyQ2FzZSgpLnRyaW0oKSksaXg9cmU9PkguZmluZEluZGV4KGg9PnJlLnRlc3QoaCkpOwogIGNvbnN0IGM9e3do',
'Oml4KC93YXJlaG91c2V82KfZhNmF2K7YstmGLyksZGF0ZTppeCgvZGF0ZXzYp9mE2KrYp9ix2YrYri8pLHR5cGU6aXgoL2V2ZW50fHR5cGV82KfZhNit2LHZ',
'g9ipfNmG2YjYuS8pLGl0ZW06aXgoL2l0ZW0gaWR82LHZgtmFINin2YTYqti52LHZitmBLyk+PTA/aXgoL2l0ZW0gaWR82LHZgtmFINin2YTYqti52LHZitmB',
'Lyk6aXgoL2l0ZW0gY29kZXzZg9mI2K98XmlkJHzYp9mE2LXZhtmBLykscXR5Oml4KC9xdHl8cXVhbnRpdHl82KfZhNmD2YXZitipLykscmVmOml4KC9yZWZ8',
'2KfZhNil2LDZhi8pLGxvYzppeCgvbG9jYXRpb2582KfZhNmF2YjZgti5Lyksc2VyaWFsOml4KC9zZXJpYWx82KfZhNiz2YrYsdmK2KfZhHzYp9mE2KrYs9mE',
'2LPZhNmKLyl9OwogIGlmKGMuZGF0ZTwwfHxjLml0ZW08MHx8Yy5xdHk8MHx8Yy50eXBlPDApcmV0dXJuIHRvYXN0KCfYp9mE2YXZhNmBINmE2KfYstmFINmK',
'2K3YqtmI2Yog2KPYudmF2K/YqTog2KfZhNiq2KfYsdmK2K4g2YjYp9mE2K3YsdmD2Kkg2YjYp9mE2LXZhtmBINmI2KfZhNmD2YXZitipJyk7CiAgY29uc3Qg',
'Ynk9e307bGV0IHNraXBwZWQ9MDsKICBmb3IoY29uc3QgciBvZiByb3dzLnNsaWNlKDEpKXtjb25zdCBkPXBkYXRlKHJbYy5kYXRlXSkscmF3PVN0cmluZyhy',
'W2MuaXRlbV0/PycnKS50cmltKCkscT1udW0ocltjLnF0eV0pO2lmKCFkfHwhcmF3fHwhcSl7c2tpcHBlZCsrO2NvbnRpbnVlfQogICAgY29uc3QgeT1kLnNs',
'aWNlKDAsNCk7aWYoeT49JzIwMjYnKXtza2lwcGVkKys7Y29udGludWV9CiAgICBjb25zdCBpdD1maW5kSXRlbShyYXcpLHRwPVN0cmluZyhyW2MudHlwZV0/',
'PycnKS50cmltKCksa2V5PU9iamVjdC5rZXlzKFRZUEVTKS5maW5kKGs9PmsudG9Mb3dlckNhc2UoKT09PXRwLnRvTG93ZXJDYXNlKCkpfHx0cCxnPWs9PmNb',
'a10+PTA/U3RyaW5nKHJbY1trXV0/PycnKS50cmltKCk6Jyc7CiAgICAoYnlbeV18fChieVt5XT1bXSkpLnB1c2goW2coJ3doJykudG9VcHBlckNhc2UoKSxk',
'LGtleSxpdD9pdC5pZDpyYXcscSxnKCdyZWYnKSxnKCdsb2MnKSxnKCdzZXJpYWwnKV0pfQogIGNvbnN0IHllYXJzPU9iamVjdC5rZXlzKGJ5KTtpZigheWVh',
'cnMubGVuZ3RoKXJldHVybiB0b2FzdCgn2YXYpyDZgdmK2LQg2LXZgdmI2YEg2LXYp9mE2K3YqS4g2KfZhNiq2YjYp9ix2YrYriDZhNin2LLZhSDYqtmD2YjZ',
'hiDZgtio2YQgMjAyNicrKHNraXBwZWQ/JyAo2KfYqtis2KfZh9mEICcrc2tpcHBlZCsnINi12YEpJzonJykpOwogIGNvbnN0IG9sZD1wYXN0RG9jcy5maWx0',
'ZXIoZD0+eWVhcnMuaW5jbHVkZXMoU3RyaW5nKGQueWVhcikpKSxuZXU9W107CiAgZm9yKGNvbnN0IHkgb2YgeWVhcnMpZm9yKGxldCBrPTA7ayozMDA8Ynlb',
'eV0ubGVuZ3RoO2srKyluZXUucHVzaCh7aWQ6J3AnK3krJ18nK2sseWVhcjoreSxyb3dzOmJ5W3ldLnNsaWNlKGsqMzAwLGsqMzAwKzMwMCl9KTsKICBpZihv',
'bmxpbmUpe3RyeXtmb3IoY29uc3QgZCBvZiBvbGQpYXdhaXQgZGIuZG9jKCdwYXN0LycrZC5pZCkuZGVsZXRlKCk7Zm9yKGNvbnN0IGQgb2YgbmV1KXtjb25z',
'dCB4PXsuLi5kfTtkZWxldGUgeC5pZDthd2FpdCBkYi5kb2MoJ3Bhc3QvJytkLmlkKS5zZXQoeCl9fWNhdGNoKGUpe3JldHVybiB0b2FzdCgn2KfZhNit2YHY',
'uCDZhNmFINmK2KrZhS4g2KrYo9mD2K8g2YXZhiDYp9mE2KfYqti12KfZhCDZiNmF2YYg2LXZhNin2K3ZitipINin2YTYqti52K/ZitmEJyl9fQogIHBhc3RE',
'b2NzPVsuLi5wYXN0RG9jcy5maWx0ZXIoZD0+IW9sZC5pbmNsdWRlcyhkKSksLi4ubmV1XTsKICBpZighYXdhaXQgcGVyc2lzdFBhc3QoKSlyZXR1cm47CiAg',
'Y29tcHV0ZSgpO3JlbmRlcigpO3RvYXN0KCfYqtmFINin2LPYqtmK2LHYp9ivICcreWVhcnMuam9pbign2IwgJykrKHNraXBwZWQ/JyAo2KfYqtis2KfZh9mE',
'ICcrc2tpcHBlZCsnINi12YEg2LrZitixINi12KfZhNitKSc6JycpKTsKfQphc3luYyBmdW5jdGlvbiBkZWxQYXN0KHkpewogIGNvbnN0IGRlbD1wYXN0RG9j',
'cy5maWx0ZXIoZD0+U3RyaW5nKGQueWVhcik9PT1TdHJpbmcoeSkpOwogIGlmKG9ubGluZSl7dHJ5e2Zvcihjb25zdCBkIG9mIGRlbClhd2FpdCBkYi5kb2Mo',
'J3Bhc3QvJytkLmlkKS5kZWxldGUoKX1jYXRjaChlKXtyZXR1cm4gdG9hc3QoJ9in2YTYrdiw2YEg2YTZhSDZitiq2YUnKX19CiAgcGFzdERvY3M9cGFzdERv',
'Y3MuZmlsdGVyKGQ9PiFkZWwuaW5jbHVkZXMoZCkpO2F3YWl0IHBlcnNpc3RQYXN0KCk7Y29tcHV0ZSgpO3JlbmRlcigpOwp9CmNvbnN0IHBhc3RZZWFycz0o',
'KT0+e2NvbnN0IG09e307UEFTVC5mb3JFYWNoKHg9Pntjb25zdCB5PVN0cmluZyh4LmRhdGUpLnNsaWNlKDAsNCk7bVt5XT0obVt5XXx8MCkrMX0pO3JldHVy',
'biBtfTsKCi8qIC0tLS0tLS0tLS0gY29tcGFueSBzZXR0aW5ncyAtLS0tLS0tLS0tICovCmFzeW5jIGZ1bmN0aW9uIHNhdmVCcmFuZChkKXsKICBpZih3aW5k',
'b3cuQkJVJiYhQkJVLmNhbignYWRtaW4nKSYmdHlwZW9mIGQudXNlcnM9PT0nc3RyaW5nJyYmIUJCVS5zZWxmUGluKGQudXNlcnMpKXJldHVybiBmYWxzZTsK',
'ICBjb25zdCBkb2M9e2NvbXBhbnk6ZC5jb21wYW55fHxERUZCUkFORC5jb21wYW55LHRpdGxlOmQudGl0bGV8fERFRkJSQU5ELnRpdGxlLGxvZ286bG9nb09r',
'KGQubG9nbykscHJlZnM6dHlwZW9mIGQucHJlZnM9PT0nc3RyaW5nJz9kLnByZWZzLnNsaWNlKDAsNDUwMDApOmJyYW5kLnByZWZzLHVzZXJzOnR5cGVvZiBk',
'LnVzZXJzPT09J3N0cmluZyc/ZC51c2Vycy5zbGljZSgwLDQwMDAwKTpicmFuZC51c2Vyc307CiAgaWYoR1Mpe2NvbnN0IGc9ey4uLmRvY307aWYodHlwZW9m',
'IGQudXNlcnMhPT0nc3RyaW5nJylkZWxldGUgZy51c2VycztpZih0eXBlb2YgZC5wcmVmcyE9PSdzdHJpbmcnKWRlbGV0ZSBnLnByZWZzO3JldHVybiBzaGVl',
'dE9wKCdzYXZlQnJhbmQnLFtnXSl9CiAgaWYob25saW5lKXt0cnl7YXdhaXQgZGIuZG9jKCdzZXR0aW5ncy9icmFuZCcpLnNldChkb2MpO3NldEJyYW5kKGRv',
'Yyk7cmV0dXJuIHRydWV9Y2F0Y2goZSl7dG9hc3QoJ9in2YTYrdmB2Lgg2YTZhSDZitiq2YUuINiq2KPZg9ivINmF2YYg2KfZhNin2KrYtdin2YQg2YjZhdmG',
'INi12YTYp9it2YrYqSDYp9mE2KrYudiv2YrZhCcpO3JldHVybiBmYWxzZX19CiAgdHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1icmFuZCcsSlNPTi5z',
'dHJpbmdpZnkoZG9jKSl9Y2F0Y2goZSl7dG9hc3QoJ9mF2LPYp9it2Kkg2KfZhNmF2KrYtdmB2K0g2YXZhdiq2YTYptip2Iwg2KfZhNiq2LrZitmK2LEg2YTZ',
'hSDZitmP2K3Zgdi4Jyk7cmV0dXJuIGZhbHNlfQogIHNldEJyYW5kKGRvYyk7cmV0dXJuIHRydWU7Cn0KZnVuY3Rpb24gbG9hZExvZ28oZmlsZSl7CiAgY29u',
'c3QgaW1nPW5ldyBJbWFnZSgpLHVybD1VUkwuY3JlYXRlT2JqZWN0VVJMKGZpbGUpOwogIGltZy5vbmxvYWQ9YXN5bmMoKT0+e2xldCBtYXg9MzIwLG91dD0n',
'Jztkb3tjb25zdCBrPU1hdGgubWluKDEsbWF4L01hdGgubWF4KGltZy53aWR0aHx8bWF4LGltZy5oZWlnaHR8fG1heCkpLGM9ZG9jdW1lbnQuY3JlYXRlRWxl',
'bWVudCgnY2FudmFzJyk7Yy53aWR0aD1NYXRoLm1heCgxLChpbWcud2lkdGh8fG1heCkqa3wwKTtjLmhlaWdodD1NYXRoLm1heCgxLChpbWcuaGVpZ2h0fHxt',
'YXgpKmt8MCk7Yy5nZXRDb250ZXh0KCcyZCcpLmRyYXdJbWFnZShpbWcsMCwwLGMud2lkdGgsYy5oZWlnaHQpO291dD1jLnRvRGF0YVVSTCgnaW1hZ2UvcG5n',
'Jyk7bWF4PW1heCouNzV8MH13aGlsZShvdXQubGVuZ3RoPjQ1MDAwJiZtYXg+NDApO1VSTC5yZXZva2VPYmplY3RVUkwodXJsKTsKICAgIGNvbnN0IGY9JCgn',
'I2JyYW5kRm9ybScpLHY9Zj9PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGYpKTpicmFuZDsKICAgIGlmKGF3YWl0IHNhdmVCcmFuZCh7Y29tcGFu',
'eTp2LmNvbXBhbnksdGl0bGU6di50aXRsZSxsb2dvOm91dH0pKXtkaXJ0eT1mYWxzZTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYrdmB2Lgg2KfZhNmE2YjYrNmI',
'Jyl9fTsKICBpbWcub25lcnJvcj0oKT0+dG9hc3QoJ9iq2LnYsNixINmB2KrYrSDYp9mE2LXZiNix2KknKTtpbWcuc3JjPXVybDsKfQpWSUVXUy5zZXR0aW5n',
'cz0oKT0+YCR7d2luZG93LkJCVT9CQlUuaHRtbCgpOicnfSR7d2luZG93LkJCUD9CQlAuaHRtbCgpOicnfTxkaXYgY2xhc3M9ImNhcmQiIHN0eWxlPSJtYXgt',
'd2lkdGg6NjQwcHg7bWFyZ2luLWJvdHRvbToxNHB4Ij48aDI+2KfZhNiz2YbZiNin2Kog2KfZhNiz2KfYqNmC2Kk8L2gyPjxwIGNsYXNzPSJtdXQiPtiz2YbY',
'qSAyMDI2INmF2K/Zhdis2KkuINiq2YLYr9ixINiq2LbZitmBINiz2YbZiNin2Kog2YLYqNmE2YfYpyDZhNiq2LjZh9ixINmB2Yog2KfZhNmE2YjYrdipINmI',
'2KrZgtix2YrYsSDYp9mE2KfYs9iq2YfZhNin2YMg2YjYp9mE2LPYrNmEINmI2KrZgtin2LHZitixINin2YTYrdix2YPYp9iqLiR7R1M/JyDZgdmKINmI2LbY',
'uSDYp9mE2LTZitiqOiDYo9i22YEg2KrYp9ioIEhpc3RvcnlfMjAyNSDYqNmG2YHYsyDYqtix2KrZitioINij2LnZhdiv2KkgSGlzdG9yeV8yMDI2Lic6Jyd9',
'PC9wPjx1bCBjbGFzcz0ibGlzdCI+JHtPYmplY3QuZW50cmllcyhwYXN0WWVhcnMoKSkuc29ydCgpLm1hcCgoW3ksbl0pPT5gPGxpPjxzcGFuPiR7eX06ICR7',
'bn0g2K3YsdmD2Kk8L3NwYW4+JHtHUz8nJzpgPGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1kZWx5ZWFyPSIke3l9Ij7Yrdiw2YE8L2J1dHRvbj5gfTwv',
'bGk+YCkuam9pbignJyl8fCc8bGkgY2xhc3M9Im11dCI+2YTYpyDYqtmI2KzYryDYs9mG2YjYp9iqINiz2KfYqNmC2Kkg2KjYudivPC9saT4nfTwvdWw+JHtH',
'Uz8nJzonPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPjxsYWJlbCBjbGFzcz0iYnRuIHByaSIgc3R5bGU9ImZsZXg6MCAwIGF1dG87',
'Y29sb3I6dmFyKC0tYWNjZmcpO2ZvbnQtc2l6ZToxNHB4Ij7Yp9iz2KrZitix2KfYryDYs9mG2Kkg2YXZhiDZhdmE2YEgQ1NWPGlucHV0IGlkPSJwYXN0Rmls',
'ZSIgdHlwZT0iZmlsZSIgYWNjZXB0PSIuY3N2LHRleHQvY3N2IiBoaWRkZW4+PC9sYWJlbD48L2Rpdj48cCBjbGFzcz0ibXV0Ij7Yp9mE2KPYudmF2K/YqSDY',
'p9mE2YXYt9mE2YjYqNipOiBEYXRlINij2Ygg2KfZhNiq2KfYsdmK2K7YjCBFdmVudCDYo9mIIFR5cGXYjCBJdGVtIElEINij2YggSXRlbSBDb2Rl2IwgUXR5',
'LiDZiNin2K7YqtmK2KfYsdmKOiBXYXJlaG91c2Ug2YhSZWYg2YhMb2NhdGlvbiDZiFNlcmlhbC4g2KfZhNiz2YbZiNin2Kog2KfZhNiz2KfYqNmC2Kkg2YTZ',
'hNmF2LnZhNmI2YXYp9iqINmI2KfZhNiq2YLYp9ix2YrYsSDZgdmC2Lcg2YjZhNinINiq2LrZitixINin2YTYo9ix2LXYr9ipLjwvcD4nfTwvZGl2Pgo8ZGl2',
'IGNsYXNzPSJjYXJkIiBzdHlsZT0ibWF4LXdpZHRoOjY0MHB4Ij48Zm9ybSBpZD0iYnJhbmRGb3JtIiBjbGFzcz0iZm9ybSI+JHtmaWVsZCgnY29tcGFueScs',
'J9in2LPZhSDYp9mE2LTYsdmD2KknLGJyYW5kLmNvbXBhbnksJ3RleHQnLCdyZXF1aXJlZCBtYXhsZW5ndGg9IjgwIicpfSR7ZmllbGQoJ3RpdGxlJywn2KfY',
's9mFINin2YTYqNix2YbYp9mF2KwnLGJyYW5kLnRpdGxlLCd0ZXh0JywncmVxdWlyZWQgbWF4bGVuZ3RoPSI0MCInKX08YnV0dG9uIGNsYXNzPSJidG4gcHJp',
'Ij7YrdmB2Lg8L2J1dHRvbj48L2Zvcm0+PC9kaXY+CjxkaXYgY2xhc3M9ImNhcmQiIHN0eWxlPSJtYXgtd2lkdGg6NjQwcHg7bWFyZ2luLXRvcDoxNHB4Ij48',
'aDI+2YTZiNis2Ygg2KfZhNi02LHZg9ipPC9oMj4ke2JyYW5kLmxvZ28/YDxwPjxpbWcgc3JjPSIke2JyYW5kLmxvZ299IiBhbHQ9ImxvZ28iIHN0eWxlPSJt',
'YXgtaGVpZ2h0OjExMHB4O2JhY2tncm91bmQ6I2ZmZjtwYWRkaW5nOjhweDtib3JkZXItcmFkaXVzOjEwcHgiPjwvcD5gOic8cCBjbGFzcz0ibXV0Ij7ZhNmF',
'INmK2KrZhSDYsdmB2Lkg2YTZiNis2Ygg2KjYudivLjwvcD4nfTxkaXYgY2xhc3M9InJvdyI+PGxhYmVsIGNsYXNzPSJidG4gcHJpIiBzdHlsZT0iZmxleDow',
'IDAgYXV0bztjb2xvcjp2YXIoLS1hY2NmZyk7Zm9udC1zaXplOjE0cHgiPtin2K7YqtmK2KfYsSDYtdmI2LHYqSDYp9mE2YTZiNis2Yg8aW5wdXQgaWQ9Imxv',
'Z29GaWxlIiB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGhpZGRlbj48L2xhYmVsPiR7YnJhbmQubG9nbz8nPGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIg',
'ZGF0YS1hY3Q9Im5vbG9nbyI+2K3YsNmBINin2YTZhNmI2KzZiDwvYnV0dG9uPic6Jyd9PC9kaXY+PHAgY2xhc3M9Im11dCI+2KjZiti42YfYsSDZgdmKINin',
'2YTZgtin2KbZhdipINmI2YHZiiDYp9mE2KrZgtin2LHZitixINin2YTZhdi32KjZiNi52Kkg2YjZhdmE2YEgV29yZC48L3A+PC9kaXY+YDsKCi8qIC0tLS0t',
'LS0tLS0gcGVyaW9kIGJhbGFuY2VzLCBmaWx0ZXJzIGFuZCByZWNvbmNpbGlhdGlvbiAtLS0tLS0tLS0tICovCmxldCBPUEVOX0RBVEU9QkFTRS5vcGVuRGF0',
'ZXx8JzIwMjYtMTEtMzAnOwpjb25zdCBhZGREYXlzPShkLG4pPT57Y29uc3QgeD1uZXcgRGF0ZShkKydUMTI6MDA6MDBaJyk7eC5zZXRVVENEYXRlKHguZ2V0',
'VVRDRGF0ZSgpK24pO3JldHVybiB4LnRvSVNPU3RyaW5nKCkuc2xpY2UoMCwxMCl9Owpjb25zdCBlZmZEYXRlPWQ9PntkPVN0cmluZyhkfHwnJyk7cmV0dXJu',
'IC9eXGR7NH0tXGR7Mn0tXGR7Mn0vLnRlc3QoZCk/ZC5zbGljZSgwLDEwKTovXlxkezR9LVxkezJ9JC8udGVzdChkKT9kKyctMDEnOicnfTsKY29uc3QgU0lH',
'Tj10PT5UWVBFU1t0XT8uWzFdfHwwOwpjb25zdCBJTl9UPXsnUmVjZWlwdCc6J3JlYycsJ1NoaXBtZW50IFJlY2VpcHQnOidyZWMnLCdSZWxlYXNlIGZyb20g',
'SW5zcGVjdGlvbic6J3JlYycsJ1JldHVybiBmcm9tIFJlcGFpcic6J3JlYycsJ1N0b2NrIEFkanVzdG1lbnQgKCspJzoncmVjJywnUmV0dXJuIHRvIFN0b2Nr',
'JzoncmV0JywnVHJhbnNmZXIgSW4nOid4aW4nfTsKY29uc3QgT1VUX1Q9eydJc3N1ZSc6J2lzcycsJ1RyYW5zZmVyIE91dCc6J3hvdXQnLCdTdG9jayBBZGp1',
'c3RtZW50ICgtKSc6J2Fkaid9Owpjb25zdCBJTkZPX1Q9eydEYW1hZ2VkIFJldHVybic6J2RtZycsJ1JldHVybiBmb3IgSW5zcGVjdGlvbic6J2luc3AnLCdS',
'ZXR1cm4gZm9yIFJlcGFpcic6J3JwcicsJ0RhbWFnZWQgRGlzcG9zYWwnOidkaXNwJ307CmxldCBza2lwcGVkRXY9W107CmZ1bmN0aW9uIGFsbEV2ZW50cygp',
'e2NvbnN0IG89W107c2tpcHBlZEV2PVtdO2NvbnN0IGFkZD0obSxzcmMpPT57Y29uc3Qgaz1tLml0ZW0rJ3wnK20ud2g7aWYoIVNUW2tdKXtza2lwcGVkRXYu',
'cHVzaChtKTtyZXR1cm59by5wdXNoKHtrLGlkOm0uaXRlbSx3aDptLndoLGQ6ZWZmRGF0ZShtLmRhdGUpfHwoc3JjPT09J3R4Jz9hZGREYXlzKE9QRU5fREFU',
'RSwxKTonJyksdW5kYXRlZDpzcmM9PT0ndHgnJiYhZWZmRGF0ZShtLmRhdGUpLHQ6bS50eXBlLHE6bnVtKG0ucXR5KSxzcmN9KX07VFguZm9yRWFjaChtPT5h',
'ZGQobSwndHgnKSk7aGlzdC5mb3JFYWNoKG09PmFkZChtLCdoaXN0JykpO1BBU1QuZm9yRWFjaChtPT5hZGQobSwncGFzdCcpKTtyZXR1cm4gb30KLyogZWZm',
'ZWN0IG9mIG9uZSBldmVudCBvbiB0aGUgYXZhaWxhYmxlIGJhbGFuY2UgYXQgdGhlIGVuZCBvZiBkYXkgZC4KICAgQmFsYW5jZSA9IHRoZSBwaHlzaWNhbCBj',
'b3VudCBvbiBPUEVOX0RBVEUgKyBtb3ZlbWVudHMgZW50ZXJlZCBhZnRlciBpdDsgZWFybGllciBkYXRlcyBhcmUgZGVyaXZlZCBieSB1bmRvaW5nIGFyY2hp',
'dmVkIG1vdmVtZW50cy4gKi8KY29uc3QgZWZmZWN0PShlLGQpPT57Y29uc3Qgcz1TSUdOKGUudCk7aWYoIXMpcmV0dXJuIDA7CiAgaWYoZS5zcmM9PT0ndHgn',
'KXJldHVybiAoZS5kP2UuZDw9ZDpkPj1PUEVOX0RBVEUpP3MqZS5xOjA7CiAgaWYoIWUuZHx8ZS5kPk9QRU5fREFURSlyZXR1cm4gMDtyZXR1cm4gZDxPUEVO',
'X0RBVEUmJmUuZD5kPy1zKmUucTowfTsKY29uc3QgaW5GbG93PShlLGZyb20sdG8pPT5lLmQmJmUuZD49ZnJvbSYmZS5kPD10byYmKGUuc3JjPT09J3R4J3x8',
'ZS5kPD1PUEVOX0RBVEUpOwpjb25zdCBvcGVuT2Y9KGlkLHcpPT57Y29uc3QgaXQ9QllbaWRdO3JldHVybiBudW0odz09PSdBQkVTTyc/aXQub3BlbkE6aXQu',
'b3BlbkIpfTsKZnVuY3Rpb24gY2FsYyhmcm9tLHRvLHdoZixFKXsKICBFPUV8fGFsbEV2ZW50cygpO2NvbnN0IHA9YWRkRGF5cyhmcm9tLC0xKSxSPW5ldyBN',
'YXAoKTsKICBmb3IoY29uc3QgayBpbiBTVCl7aWYod2hmJiYhay5lbmRzV2l0aCgnfCcrd2hmKSljb250aW51ZTtjb25zdCBbaWQsd109ay5zcGxpdCgnfCcp',
'LE89b3Blbk9mKGlkLHcpO1Iuc2V0KGsse2ssaWQsd2g6dyxPLG9wZW46TyxjbG9zZTpPLHJlYzowLHJldDowLHhpbjowLGlzczowLHhvdXQ6MCxhZGo6MCxk',
'bWc6MCxpbnNwOjAscnByOjAsZGlzcDowfSl9CiAgZm9yKGNvbnN0IGUgb2YgRSl7Y29uc3Qgcj1SLmdldChlLmspO2lmKCFyKWNvbnRpbnVlO3Iub3Blbis9',
'ZWZmZWN0KGUscCk7ci5jbG9zZSs9ZWZmZWN0KGUsdG8pOwogICAgaWYoaW5GbG93KGUsZnJvbSx0bykpe2NvbnN0IGM9SU5fVFtlLnRdfHxPVVRfVFtlLnRd',
'fHxJTkZPX1RbZS50XTtpZihjKXJbY10rPWUucX19CiAgY29uc3Qgcm93cz1bLi4uUi52YWx1ZXMoKV0sVD17b3BlbjowLGNsb3NlOjAscmVjOjAscmV0OjAs',
'eGluOjAsaXNzOjAseG91dDowLGFkajowLGRtZzowLGluc3A6MCxycHI6MCxkaXNwOjB9OwogIGZvcihjb25zdCByIG9mIHJvd3Mpe3IuaW49ci5yZWMrci5y',
'ZXQrci54aW47ci5vdXQ9ci5pc3Mrci54b3V0K3IuYWRqO3IuYmFkPU1hdGguYWJzKHIub3BlbityLmluLXIub3V0LXIuY2xvc2UpPjFlLTY7Zm9yKGNvbnN0',
'IGsgaW4gVClUW2tdKz1yW2tdfQogIFQuaW49VC5yZWMrVC5yZXQrVC54aW47VC5vdXQ9VC5pc3MrVC54b3V0K1QuYWRqO3JldHVybiB7cm93cyxULGZyb20s',
'dG99Cn0KZnVuY3Rpb24gYnVja2V0cyhmcm9tLHRvLGdyYW4pe2NvbnN0IGI9W107CiAgaWYoZ3Jhbj09PSdkYXknKXtmb3IobGV0IGQ9ZnJvbTtkPD10byYm',
'Yi5sZW5ndGg8NDAwO2Q9YWRkRGF5cyhkLDEpKWIucHVzaCh7ZjpkLHQ6ZCxsOmQuc2xpY2UoOCl9KX0KICBlbHNlIGlmKGdyYW49PT0nbW9udGgnKXtsZXQg',
'eT0rZnJvbS5zbGljZSgwLDQpLG09K2Zyb20uc2xpY2UoNSw3KTtmb3IoO2IubGVuZ3RoPDQwMDspe2NvbnN0IGY9eSsnLScrcGFkMihtKSsnLTAxJyx0PXkr',
'Jy0nK3BhZDIobSkrJy0nK3BhZDIobGFzdERheSh5LG0pKTtpZihmPnRvKWJyZWFrO2IucHVzaCh7ZjpmPGZyb20/ZnJvbTpmLHQ6dD50bz90bzp0LGw6eSsn',
'LScrcGFkMihtKX0pO2lmKCsrbT4xMil7bT0xO3krK319fQogIGVsc2V7Zm9yKGxldCB5PStmcm9tLnNsaWNlKDAsNCk7eTw9K3RvLnNsaWNlKDAsNCkmJmIu',
'bGVuZ3RoPDQwMDt5Kyspe2NvbnN0IGY9eSsnLTAxLTAxJyx0PXkrJy0xMi0zMSc7Yi5wdXNoKHtmOmY8ZnJvbT9mcm9tOmYsdDp0PnRvP3RvOnQsbDpTdHJp',
'bmcoeSl9KX19CiAgcmV0dXJuIGJ9CmZ1bmN0aW9uIHNlcmllcyhmcm9tLHRvLHdoZixncmFuLEUpewogIEU9RXx8YWxsRXZlbnRzKCk7RT1FLmZpbHRlcihl',
'PT4hd2hmfHxlLndoPT09d2hmKTtjb25zdCBCPWJ1Y2tldHMoZnJvbSx0byxncmFuKTsKICBsZXQgYmFzZT0wO2Zvcihjb25zdCBrIGluIFNUKXtpZih3aGYm',
'JiFrLmVuZHNXaXRoKCd8Jyt3aGYpKWNvbnRpbnVlO2NvbnN0IFtpZCx3XT1rLnNwbGl0KCd8Jyk7YmFzZSs9b3Blbk9mKGlkLHcpfQogIGNvbnN0IHA9YWRk',
'RGF5cyhmcm9tLC0xKTtsZXQgb3Blbj1iYXNlO2Zvcihjb25zdCBlIG9mIEUpb3Blbis9ZWZmZWN0KGUscCk7CiAgY29uc3QgaW5pdD0oKT0+KHtyZWM6MCxy',
'ZXQ6MCx4aW46MCxpc3M6MCx4b3V0OjAsYWRqOjAsZG1nOjAsaW5zcDowLHJwcjowLGRpc3A6MH0pO0IuZm9yRWFjaChiPT5PYmplY3QuYXNzaWduKGIsaW5p',
'dCgpKSk7CiAgY29uc3QgaWR4PWQ9PmdyYW49PT0nZGF5Jz9NYXRoLnJvdW5kKChEYXRlLnBhcnNlKGQpLURhdGUucGFyc2UoZnJvbSkpLzg2NGU1KTpncmFu',
'PT09J21vbnRoJz8oK2Quc2xpY2UoMCw0KS0rZnJvbS5zbGljZSgwLDQpKSoxMisoK2Quc2xpY2UoNSw3KS0rZnJvbS5zbGljZSg1LDcpKTorZC5zbGljZSgw',
'LDQpLStmcm9tLnNsaWNlKDAsNCk7CiAgZm9yKGNvbnN0IGUgb2YgRSl7aWYoIWluRmxvdyhlLGZyb20sdG8pKWNvbnRpbnVlO2NvbnN0IGI9QltpZHgoZS5k',
'KV07aWYoIWIpY29udGludWU7Y29uc3QgYz1JTl9UW2UudF18fE9VVF9UW2UudF18fElORk9fVFtlLnRdO2lmKGMpYltjXSs9ZS5xfQogIGxldCBjdXI9b3Bl',
'bjtmb3IoY29uc3QgYiBvZiBCKXtiLm9wZW49Y3VyO2IuaW49Yi5yZWMrYi5yZXQrYi54aW47Yi5vdXQ9Yi5pc3MrYi54b3V0K2IuYWRqO2IuY2xvc2U9Y3Vy',
'K2IuaW4tYi5vdXQ7Y3VyPWIuY2xvc2U7Yi5lc3Q9YWRkRGF5cyhiLmYsLTEpPE9QRU5fREFURX0KICBsZXQgZGlyZWN0PWJhc2U7Zm9yKGNvbnN0IGUgb2Yg',
'RSlkaXJlY3QrPWVmZmVjdChlLHRvKTsKICByZXR1cm4ge0Isb3BlbixjbG9zZTpjdXIsZGlyZWN0fQp9Ci8qIC0tLS0gZmlsdGVyIHN0YXRlIC0tLS0gKi8K',
'dWkucGY9dWkucGZ8fHt5OnRvZGF5KCkuc2xpY2UoMCw0KSxtOicnLGZyb206JycsdG86JycsZ3JhbjonYXV0bycsYWxsOmZhbHNlfTsKY29uc3QgeWVhcnNM',
'aXN0PSgpPT5bLi4ubmV3IFNldChhbGxFdmVudHMoKS5tYXAoZT0+ZS5kLnNsaWNlKDAsNCkpLmNvbmNhdCh0b2RheSgpLnNsaWNlKDAsNCkpKV0uZmlsdGVy',
'KEJvb2xlYW4pLnNvcnQoKS5yZXZlcnNlKCk7CmZ1bmN0aW9uIHBmUmFuZ2UoKXtjb25zdCBmPXVpLnBmOwogIGlmKGYuZnJvbSYmZi50byYmZi5mcm9tPD1m',
'LnRvKXJldHVybiB7ZnJvbTpmLmZyb20sdG86Zi50byxsYWJlbDpmLmZyb20rJyDihpIgJytmLnRvfTsKICBpZihmLnkmJmYubSl7Y29uc3QgeT0rZi55LG09',
'K2YubTtyZXR1cm4ge2Zyb206eSsnLScrcGFkMihtKSsnLTAxJyx0bzp5KyctJytwYWQyKG0pKyctJytwYWQyKGxhc3REYXkoeSxtKSksbGFiZWw6eSsnLScr',
'cGFkMihtKX19CiAgaWYoZi55KXJldHVybiB7ZnJvbTpmLnkrJy0wMS0wMScsdG86Zi55KyctMTItMzEnLGxhYmVsOmYueX07CiAgY29uc3QgZHM9YWxsRXZl',
'bnRzKCkubWFwKGU9PmUuZCkuZmlsdGVyKEJvb2xlYW4pLnNvcnQoKTtyZXR1cm4ge2Zyb206ZHNbMF18fHRvZGF5KCksdG86W2RzW2RzLmxlbmd0aC0xXXx8',
'dG9kYXkoKSx0b2RheSgpXS5zb3J0KCkucG9wKCksbGFiZWw6J9mD2YQg2KfZhNiz2YbZiNin2KonfX0KY29uc3QgZWZmR3Jhbj1yPT57Y29uc3QgZz11aS5w',
'Zi5ncmFuO2NvbnN0IGRheXM9KERhdGUucGFyc2Uoci50byktRGF0ZS5wYXJzZShyLmZyb20pKS84NjRlNSsxO2lmKGc9PT0nZGF5JylyZXR1cm4gZGF5cz4x',
'MjA/J21vbnRoJzonZGF5JztpZihnPT09J21vbnRoJ3x8Zz09PSd5ZWFyJylyZXR1cm4gZztyZXR1cm4gZGF5czw9NjI/J2RheSc6ZGF5czw9MTEwMD8nbW9u',
'dGgnOid5ZWFyJ307CmZ1bmN0aW9uIHBmQmFyKHdpdGhHcmFuKXtjb25zdCByPXBmUmFuZ2UoKSxmPXVpLnBmOwogIHJldHVybiBgPGRpdiBjbGFzcz0iY2Fy',
'ZCBwZmJhciI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0iYWxpZ24taXRlbXM6ZW5kIj48bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDEyMHB4Ij7Yp9mE2LPZhtip',
'PHNlbGVjdCBkYXRhLXBmPSJ5Ij48b3B0aW9uIHZhbHVlPSIiPtmD2YQg2KfZhNiz2YbZiNin2Ko8L29wdGlvbj4ke3llYXJzTGlzdCgpLm1hcCh5PT5gPG9w',
'dGlvbiAke2YueT09PXkmJiFmLmZyb20/J3NlbGVjdGVkJzonJ30+JHt5fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsIHN0',
'eWxlPSJmbGV4OjAgMSAxMzBweCI+2KfZhNi02YfYsTxzZWxlY3QgZGF0YS1wZj0ibSIgJHtmLnkmJiFmLmZyb20/Jyc6J2Rpc2FibGVkJ30+PG9wdGlvbiB2',
'YWx1ZT0iIj7Zg9mEINin2YTYtNmH2YjYsTwvb3B0aW9uPiR7Wy4uLkFycmF5KDEyKV0ubWFwKChfLGspPT5gPG9wdGlvbiB2YWx1ZT0iJHtrKzF9IiAkeytm',
'Lm09PT1rKzEmJiFmLmZyb20/J3NlbGVjdGVkJzonJ30+JHtrKzF9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD48bGFiZWwgc3R5bGU9',
'ImZsZXg6MCAxIDE2MHB4Ij7ZhdmGINmK2YjZhTxpbnB1dCB0eXBlPSJkYXRlIiBkYXRhLXBmPSJmcm9tIiB2YWx1ZT0iJHtyLmZyb219Ij48L2xhYmVsPjxs',
'YWJlbCBzdHlsZT0iZmxleDowIDEgMTYwcHgiPtil2YTZiSDZitmI2YU8aW5wdXQgdHlwZT0iZGF0ZSIgZGF0YS1wZj0idG8iIHZhbHVlPSIke3IudG99Ij48',
'L2xhYmVsPiR7d2l0aEdyYW4/YDxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTMwcHgiPtin2YTYudix2LYg2KjZgDxzZWxlY3QgZGF0YS1wZj0iZ3JhbiI+JHtb',
'WydhdXRvJywn2KrZhNmC2KfYptmKJ10sWydkYXknLCfZitmI2YUnXSxbJ21vbnRoJywn2LTZh9ixJ10sWyd5ZWFyJywn2LPZhtipJ11dLm1hcCgoW2ssdl0p',
'PT5gPG9wdGlvbiB2YWx1ZT0iJHtrfSIgJHtmLmdyYW49PT1rPydzZWxlY3RlZCc6Jyd9PiR7dn08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xh',
'YmVsPmA6Jyd9PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxNDBweCI+2KfZhNmF2K7YstmGPHNlbGVjdCBkYXRhLXBmPSJ3aCI+PG9wdGlvbiB2YWx1ZT0iIj7Y',
'p9mE2YXYrtiy2YbZitmGPC9vcHRpb24+JHtXSC5tYXAodz0+YDxvcHRpb24gJHtmaWx0ZXI9PT13PydzZWxlY3RlZCc6Jyd9PiR7d308L29wdGlvbj5gKS5q',
'b2luKCcnKX08L3NlbGVjdD48L2xhYmVsPjwvZGl2PjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48YnV0dG9uIGNsYXNzPSJidG4i',
'IGRhdGEtcGZxPSJ0b2RheSI+2KfZhNmK2YjZhTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1wZnE9Im1vbnRoIj7Zh9iw2Kcg2KfZhNi02YfY',
'sTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1wZnE9InllYXIiPtmH2LDZhyDYp9mE2LPZhtipPC9idXR0b24+PHNwYW4gY2xhc3M9Im11dCI+',
'2KfZhNmB2KrYsdipINin2YTZhdi52LHZiNi22Kk6IDxiIGRpcj0ibHRyIj4ke2VzYyhyLmxhYmVsKX08L2I+PC9zcGFuPjwvZGl2PjwvZGl2PmB9CmZ1bmN0',
'aW9uIHBmU2V0KGssdil7Y29uc3QgZj11aS5wZjsKICBpZihrPT09J3knKXtmLnk9djtmLm09Jyc7Zi5mcm9tPWYudG89Jyd9CiAgZWxzZSBpZihrPT09J20n',
'KXtmLm09djtmLmZyb209Zi50bz0nJ30KICBlbHNlIGlmKGs9PT0nZnJvbSd8fGs9PT0ndG8nKXtjb25zdCBvPWs9PT0nZnJvbSc/e2Zyb206dix0bzpmLnRv',
'fHxwZlJhbmdlKCkudG99Ontmcm9tOmYuZnJvbXx8cGZSYW5nZSgpLmZyb20sdG86dn07aWYoIW8uZnJvbXx8IW8udG8pcmV0dXJuO2lmKG8uZnJvbT5vLnRv',
'KXt0b2FzdCgn2KrYp9ix2YrYriDYp9mE2KjYr9in2YrYqSDYqNi52K8g2KrYp9ix2YrYriDYp9mE2YbZh9in2YrYqScpO3JldHVybn1mLmZyb209by5mcm9t',
'O2YudG89by50b30KICBlbHNlIGlmKGs9PT0nZ3JhbicpZi5ncmFuPXY7CiAgZWxzZSBpZihrPT09J3doJylmaWx0ZXI9djsKICB1aS5wYWdlPTA7cmVuZGVy',
'KCl9CmZ1bmN0aW9uIHBmUXVpY2soayl7Y29uc3QgdD10b2RheSgpLGY9dWkucGY7Zi5mcm9tPWYudG89Jyc7Zi55PXQuc2xpY2UoMCw0KTtmLm09az09PSdt',
'b250aCc/U3RyaW5nKCt0LnNsaWNlKDUsNykpOicnO2lmKGs9PT0ndG9kYXknKXtmLmZyb209Zi50bz10fXVpLnBhZ2U9MDtyZW5kZXIoKX0KLyogLS0tLSBy',
'ZWNvbmNpbGlhdGlvbiAtLS0tICovCmZ1bmN0aW9uIGNoZWNrcyhmcm9tLHRvLHdoZil7CiAgY29uc3QgRT1hbGxFdmVudHMoKSxvdXQ9W10sQz1jYWxjKGZy',
'b20sdG8sd2hmLEUpLEFMTD1jYWxjKCcwMDAwLTAxLTAxJywnOTk5OS0xMi0zMScsd2hmLEUpOwogIGNvbnN0IG9rPSh0LGQpPT5vdXQucHVzaCh7czonb2sn',
'LHQsZH0pLGJhZD0odCxkKT0+b3V0LnB1c2goe3M6J2JhZCcsdCxkfSksd2Fybj0odCxkKT0+b3V0LnB1c2goe3M6J3dhcm4nLHQsZH0pOwogIGNvbnN0IHN0',
'Tm93PU9iamVjdC5lbnRyaWVzKFNUKS5maWx0ZXIoKFtrXSk9PiF3aGZ8fGsuZW5kc1dpdGgoJ3wnK3doZikpLnJlZHVjZSgocyxbLHZdKT0+cyt2LmF2LDAp',
'OwogIGNvbnN0IG1pc209QUxMLnJvd3MuZmlsdGVyKHI9Pk1hdGguYWJzKHIuY2xvc2UtU1Rbci5rXS5hdik+MWUtNik7CiAgKG1pc20ubGVuZ3RofHxNYXRo',
'LmFicyhBTEwuVC5jbG9zZS1zdE5vdyk+MWUtNj9iYWQ6b2spKCfYp9mE2LHYtdmK2K8g2KfZhNit2KfZhNmKINin2YTZhdit2LPZiNioINmF2YYg2KfZhNit',
'2LHZg9in2KogPSDYsdi12YrYryDYp9mE2YbYuNin2YUgKNit2KfZhNipINin2YTZhdiu2LLZiNmGINmI2KfZhNij2LXZhtin2YEpJywn2KXYrNmF2KfZhNmK',
'ICcrZm10KEFMTC5ULmNsb3NlKSsnINmF2YLYp9io2YQgJytmbXQoc3ROb3cpKyhtaXNtLmxlbmd0aD8nIMK3ICcrbWlzbS5sZW5ndGgrJyDYtdmG2YEg2YXY',
'rtiq2YTZgSc6JycpKTsKICBjb25zdCBpZG49Qy5yb3dzLmZpbHRlcihyPT5yLmJhZCkubGVuZ3RoOyhpZG4/YmFkOm9rKSgn2YTZg9mEINi12YbZgTog2KPZ',
'iNmEINin2YTZgdiq2LHYqSArINin2YTZiNin2LHYryDiiJIg2KfZhNi12KfYr9ixID0g2KLYrtixINin2YTZgdiq2LHYqScsaWRuP2lkbisnINi12YbZgSDZ',
'hNinINmK2KrYt9in2KjZgic6J9mD2YQg2KfZhNij2LXZhtin2YEgKCcrQy5yb3dzLmxlbmd0aCsnKSDZhdiq2LfYp9io2YLYqScpOwogIGNvbnN0IGlzcz1t',
'b3ZlcygpLmZpbHRlcihtPT5tLnR5cGU9PT0nSXNzdWUnJiYoIXdoZnx8bS53aD09PXdoZikmJlNUW20uaXRlbSsnfCcrbS53aF0pLmZpbHRlcihtPT57Y29u',
'c3QgZD1lZmZEYXRlKG0uZGF0ZSk7cmV0dXJuIGQmJmQ+PWZyb20mJmQ8PXRvJiYoIW0ucGFzdCYmIW0uaGlzdHx8ZDw9T1BFTl9EQVRFKX0pLnJlZHVjZSgo',
'cyxtKT0+cytudW0obS5xdHkpLDApOwogIChNYXRoLmFicyhpc3MtQy5ULmlzcyk+MWUtNj9iYWQ6b2spKCfYpdis2YXYp9mE2Yog2KfZhNi12LHZgSDZgdmK',
'INmH2LDZhyDYp9mE2YHYqtix2KkgPSDYpdis2YXYp9mE2Yog2KfZhNi12LHZgSDZgdmKINiz2KzZhCDYp9mE2K3YsdmD2KfYqicsZm10KEMuVC5pc3MpKycg',
'2YXZgtin2KjZhCAnK2ZtdChpc3MpKTsKICBjb25zdCBTPXNlcmllcyhmcm9tLHRvLHdoZixlZmZHcmFuKHtmcm9tLHRvfSksRSk7KE1hdGguYWJzKFMuY2xv',
'c2UtUy5kaXJlY3QpPjFlLTZ8fE1hdGguYWJzKFMuY2xvc2UtQy5ULmNsb3NlKT4xZS02P2JhZDpvaykoJ9is2K/ZiNmEINin2YTZgdiq2LHYp9iqICjZitmI',
'2YUv2LTZh9ixL9iz2YbYqSkg2YrYt9mE2Lkg2YbZgdizINin2YTYsdi12YrYryDYp9mE2K7Yqtin2YXZiiDZhNmE2KPYtdmG2KfZgScsZm10KFMuY2xvc2Up',
'KycgLyAnK2ZtdChTLmRpcmVjdCkrJyAvICcrZm10KEMuVC5jbG9zZSkpOwogIGNvbnN0IE9EPWNhbGMoT1BFTl9EQVRFLE9QRU5fREFURSx3aGYsRSksY250',
'PU9iamVjdC5lbnRyaWVzKFNUKS5maWx0ZXIoKFtrXSk9PiF3aGZ8fGsuZW5kc1dpdGgoJ3wnK3doZikpLnJlZHVjZSgocyxba10pPT5zK29wZW5PZiguLi5r',
'LnNwbGl0KCd8JykpLDApOwogIChNYXRoLmFicyhPRC5ULmNsb3NlLWNudCk+MWUtNj93YXJuOm9rKSgn2LHYtdmK2K8gJytPUEVOX0RBVEUrJyDYp9mE2YXY',
'rdiz2YjYqCA9INin2YTYrNix2K8g2KfZhNin2YHYqtiq2KfYrdmKINmB2Yog2KfZhNi02YrYqicsTWF0aC5hYnMoT0QuVC5jbG9zZS1jbnQpPjFlLTY/J9mF',
'2K7YqtmE2YE6ICcrZm10KE9ELlQuY2xvc2UpKycg2YXZgtin2KjZhCAnK2ZtdChjbnQpKycgKNmB2YrZhyDYrdix2YPYp9iqINmF2LPYrNmE2Kkg2KjYqtin',
'2LHZitiuINmC2KjZhCDYp9mE2KzYsdivKSc6Zm10KGNudCkpOwogIGNvbnN0IHVuZDA9RS5maWx0ZXIoZT0+ZS51bmRhdGVkKS5sZW5ndGg7aWYodW5kMCli',
'YWQoJ9it2LHZg9in2Kog2K3Yp9mE2YrYqSDYqNiv2YjZhiDYqtin2LHZitiuINi12KfZhNitICjZhdit2LPZiNio2Kkg2YHZiiDYo9mI2YQg2YrZiNmFINio',
'2LnYryDYp9mE2KzYsdivKScsdW5kMCsnINit2LHZg9ip2Iwg2KfZg9iq2KjZiiDZhNmH2Kcg2KrYp9ix2YrYriDZgdmKINin2YTYtNmK2KonKTsKICBjb25z',
'dCBlYXJseT1UWC5maWx0ZXIodD0+ZWZmRGF0ZSh0LmRhdGUpJiZlZmZEYXRlKHQuZGF0ZSk8PU9QRU5fREFURSkubGVuZ3RoO2lmKGVhcmx5KXdhcm4oJ9it',
'2LHZg9in2Kog2YXYs9is2YTYqSDYqNiq2KfYsdmK2K4g2YrYs9in2YjZiiDYo9mIINmC2KjZhCDYqtin2LHZitiuINin2YTYrNix2K8nLGVhcmx5Kycg2K3Y',
'sdmD2Kkg2YXYrdiz2YjYqNipINmB2YjZgiDYp9mE2KzYsdiv2Iwg2LHYp9is2LnZitmH2KcnKTsKICBjb25zdCB1bmQ9Wy4uLmhpc3QsLi4uUEFTVF0uZmls',
'dGVyKG09PiFlZmZEYXRlKG0uZGF0ZSkpLmxlbmd0aDtpZih1bmQpd2Fybign2K3YsdmD2KfYqiDYo9ix2LTZitmBINio2K/ZiNmGINij2Yog2KrYp9ix2YrY',
'riAo2YXYtCDYr9in2K7ZhNipINmB2Yog2KPZiiDZgdiq2LHYqSknLHVuZCsnINit2LHZg9ipJyk7CiAgY29uc3QgbW89Wy4uLmhpc3QsLi4uUEFTVF0uZmls',
'dGVyKG09Pi9eXGR7NH0tXGR7Mn0kLy50ZXN0KFN0cmluZyhtLmRhdGUpKSkubGVuZ3RoO2lmKG1vKXdhcm4oJ9it2LHZg9in2Kog2KPYsdi02YrZgSDZhdi5',
'2LHZiNmBINi02YfYsdmH2Kcg2KjYsyAo2YXYrdiz2YjYqNipINmB2Yog2KPZiNmEINin2YTYtNmH2LEpJyxtbysnINit2LHZg9ipJyk7CiAgY29uc3QgZng9',
'aGlzdC5maWx0ZXIobT0+bS5maXgpO2lmKGZ4Lmxlbmd0aCl3YXJuKCfYqtmI2KfYsdmK2K4g2KfYqti12YTYrdiqICjZitmI2YUg2YjYtNmH2LEg2YXZgtmE',
'2YjYqNmK2YYg2KjYudivINiq2KfYsdmK2K4g2KfZhNis2LHYryknLGZ4Lmxlbmd0aCsnINit2LHZg9ipICjZhdir2KfZhDogJytmeFswXS5maXgrJyDihpAg',
'JytmeFswXS5kYXRlKycpJyk7CiAgY29uc3QgbGF0ZT1bLi4uaGlzdCwuLi5QQVNUXS5maWx0ZXIobT0+ZWZmRGF0ZShtLmRhdGUpPk9QRU5fREFURSkubGVu',
'Z3RoO2lmKGxhdGUpd2Fybign2K3YsdmD2KfYqiDYo9ix2LTZitmBINio2KrYp9ix2YrYriDYqNi52K8g2KfZhNis2LHYryDYp9mE2KfZgdiq2KrYp9it2Yog',
'KNmF2LQg2YXYrdiz2YjYqNipKScsbGF0ZSsnINit2LHZg9ipJyk7CiAgaWYoc2tpcHBlZEV2Lmxlbmd0aCl7Y29uc3QgZWZmPXNraXBwZWRFdi5maWx0ZXIo',
'bT0+U0lHTihtLnR5cGUpKS5sZW5ndGgsZXg9c2tpcHBlZEV2WzBdOyhlZmY/YmFkOndhcm4pKCfYrdix2YPYp9iqINi12YbZgdmH2Kcg2KPZiCDZhdiu2LLZ',
'htmH2Kcg2LrZitixINmF2LnYsdmI2YEgKNmF2LQg2YXYrdiz2YjYqNipINmB2Yog2KfZhNij2LHYtdiv2KkpJyxza2lwcGVkRXYubGVuZ3RoKycg2K3YsdmD',
'2KknKyhlZmY/JyDZhdmG2YfYpyAnK2VmZisnINio2KrYo9ir2LEg2LnZhNmJINin2YTYsdi12YrYryc6JyAo2YbZiNi52YfYpyDZhdio2YrYo9ir2LHYtCDY',
'udmE2Ykg2KfZhNmF2KrYp9itKScpKycgwrcg2YXYq9in2YQ6ICcrdG5hbWUoZXgudHlwZSkrJyDYtdmG2YEgJytleC5pdGVtKycg2KjYqtin2LHZitiuICcr',
'ZXguZGF0ZSsnINil2LDZhiAnKyhleC5yZWZ8fCfigJQnKSsnIMK3INmE2KfYstmFINmK2KrYrdiv2K8g2KfZhNmF2K7YstmGINij2Ygg2KfZhNi12YbZgSDZ',
'hdmGINin2YTYtNmK2KonKX1lbHNlIG9rKCfZg9mEINin2YTYrdix2YPYp9iqINmF2LHYqNmI2LfYqSDYqNi12YbZgSDZiNmF2K7YstmGINmF2LnYsdmI2YHZ',
'itmGJywnJyk7CiAgY29uc3QgZmlyc3Q9YWxsRXZlbnRzKCkuZmlsdGVyKGU9PmUuc3JjIT09J3R4JyYmZS5kKS5tYXAoZT0+ZS5kKS5zb3J0KClbMF07CiAg',
'aWYoZmlyc3Qpe2NvbnN0IHo9Y2FsYyhmaXJzdCxmaXJzdCwnJyxFKSxuZWc9ei5yb3dzLmZpbHRlcihyPT5yLm9wZW48MCkubGVuZ3RoO2lmKG5lZyl3YXJu',
'KCfYo9ix2LXYr9ipINiq2YLYr9mK2LHZitipINmC2KjZhCDYp9mE2KzYsdivOiDYo9i12YbYp9mBINix2LXZitiv2YfYpyDYp9mE2YXYtNiq2YIg2YHZiiDY',
'o9mI2YQg2KfZhNiz2KzZhCDYs9in2YTYqCcsbmVnKycg2LXZhtmBL9mF2K7YstmG2Iwg2YrYudmG2Yog2YHZitmHINin2LPYqtmE2KfZhdin2Kog2YXYtCDZ',
'hdiz2KzZhNipINmB2Yog2KfZhNiz2KzZhC4g2KfZhNij2LHYtdiv2Kkg2YLYqNmEICcrT1BFTl9EQVRFKycg2KrZgtiv2YrYsdmK2KkuJyk7ZWxzZSBvaygn',
'2KfZhNij2LHYtdiv2Kkg2KfZhNmF2LTYqtmC2Kkg2YLYqNmEINin2YTYrNix2K8g2YPZhNmH2Kcg2YXZiNis2KjYqScsJycpfQogIGNvbnN0IHBlbmQ9VFgu',
'ZmlsdGVyKHQ9PmNoZWNrKHQpKS5sZW5ndGg7aWYocGVuZCl3YXJuKCfYrdix2YPYp9iqINiq2K3Yqtin2Kwg2YXYsdin2KzYudipINij2Ygg2KrZiNmC2YrY',
'uScscGVuZCsnINit2LHZg9ipJyk7CiAgcmV0dXJuIG91dH0KLyogLS0tLSBiYWxhbmNlcyBwYWdlIC0tLS0gKi8KY29uc3QgQkFMX0g9WyfYp9mE2YPZiNiv',
'Jywn2KfZhNmI2LXZgScsJ9ij2YjZhCDYp9mE2YHYqtix2KknLCfYp9iz2KrZhNin2YUnLCfZhdix2KrYrNi5INiz2YTZitmFJywn2KrYrdmI2YrZhCDZiNin',
'2LHYrycsJ9i12LHZgScsJ9iq2K3ZiNmK2YQg2LXYp9iv2LEnLCfYqtiz2YjZitipICjiiJIpJywn2KLYrtixINin2YTZgdiq2LHYqScsJ9iq2KfZhNmBINix',
'2KfYrNi5J107CmZ1bmN0aW9uIGJhbFJvd3MoQyl7Y29uc3QgbT1uZXcgTWFwKCk7Zm9yKGNvbnN0IHIgb2YgQy5yb3dzKXtjb25zdCBrPWZpbHRlcj9yLms6',
'ci5pZDtsZXQgeD1tLmdldChrKTtpZigheCl7eD17aWQ6ci5pZCxvcGVuOjAscmVjOjAscmV0OjAseGluOjAsaXNzOjAseG91dDowLGFkajowLGNsb3NlOjAs',
'ZG1nOjB9O20uc2V0KGsseCl9Zm9yKGNvbnN0IGYgb2YgWydvcGVuJywncmVjJywncmV0JywneGluJywnaXNzJywneG91dCcsJ2FkaicsJ2Nsb3NlJywnZG1n',
'J10peFtmXSs9cltmXX0KICBsZXQgTD1bLi4ubS52YWx1ZXMoKV0uZmlsdGVyKHg9Pm1hdGNoKEJZW3guaWRdLHVpLmJxfHwnJykpO2lmKCF1aS5wZi5hbGwp',
'TD1MLmZpbHRlcih4PT54Lm9wZW58fHguY2xvc2V8fHgucmVjfHx4LnJldHx8eC54aW58fHguaXNzfHx4LnhvdXR8fHguYWRqfHx4LmRtZyk7cmV0dXJuIEwu',
'c29ydCgoYSxiKT0+KEJZW2EuaWRdLmNvZGUpLmxvY2FsZUNvbXBhcmUoQllbYi5pZF0uY29kZSkpfQpmdW5jdGlvbiBiYWxUYWJsZSgpe2NvbnN0IHI9cGZS',
'YW5nZSgpLEM9Y2FsYyhyLmZyb20sci50byxmaWx0ZXIpLEw9YmFsUm93cyhDKSxwZz1wYWdlcihMLmxlbmd0aCw0MCksVD1DLlQ7CiAgY29uc3QgdG90PWA8',
'dHIgc3R5bGU9ImZvbnQtd2VpZ2h0OjcwMDtiYWNrZ3JvdW5kOnZhcigtLXNvZnQpIj48dGQgY29sc3Bhbj0iMiI+2KfZhNil2KzZhdin2YTZiiAoJHtDLnJv',
'd3MubGVuZ3RoPyfZg9mEINin2YTYo9i12YbYp9mBJzonJ30pPC90ZD48dGQ+JHtmbXQoVC5vcGVuKX08L3RkPjx0ZD4ke2ZtdChULnJlYyl9PC90ZD48dGQ+',
'JHtmbXQoVC5yZXQpfTwvdGQ+PHRkPiR7Zm10KFQueGluKX08L3RkPjx0ZD4ke2ZtdChULmlzcyl9PC90ZD48dGQ+JHtmbXQoVC54b3V0KX08L3RkPjx0ZD4k',
'e2ZtdChULmFkail9PC90ZD48dGQ+JHtmbXQoVC5jbG9zZSl9PC90ZD48dGQ+JHtmbXQoVC5kbWcpfTwvdGQ+PC90cj5gOwogIHJldHVybiB0YWJsZShCQUxf',
'SCx0b3QrTC5zbGljZSh1aS5wYWdlKjQwLHVpLnBhZ2UqNDArNDApLm1hcCh4PT5gPHRyPjx0ZD4ke2l0ZW1MaW5rKHguaWQpfTwvdGQ+PHRkIGNsYXNzPSJ3',
'cmFwIj48YmRpPiR7ZXNjKEJZW3guaWRdLm5hbWUpfTwvYmRpPjwvdGQ+PHRkPiR7Zm10KHgub3Blbil9PC90ZD48dGQ+JHtmbXQoeC5yZWMpfTwvdGQ+PHRk',
'PiR7Zm10KHgucmV0KX08L3RkPjx0ZD4ke2ZtdCh4Lnhpbil9PC90ZD48dGQ+JHtmbXQoeC5pc3MpfTwvdGQ+PHRkPiR7Zm10KHgueG91dCl9PC90ZD48dGQ+',
'JHtmbXQoeC5hZGopfTwvdGQ+PHRkPjxiPiR7Zm10KHguY2xvc2UpfTwvYj48L3RkPjx0ZD4ke2ZtdCh4LmRtZyl9PC90ZD48L3RyPmApLmpvaW4oJycpLCfZ',
'hNinINiq2YjYrNivINij2LXZhtin2YEg2KjYrdix2YPYqSDYo9mIINix2LXZitivINmB2Yog2YfYsNmHINin2YTZgdiq2LHYqScpK3BnfQpWSUVXUy5iYWw9',
'KCk9Pntjb25zdCByPXBmUmFuZ2UoKSxnPWVmZkdyYW4ociksUz1zZXJpZXMoci5mcm9tLHIudG8sZmlsdGVyLGcpLEM9Y2FsYyhyLmZyb20sci50byxmaWx0',
'ZXIpLGNrPWNoZWNrcyhyLmZyb20sci50byxmaWx0ZXIpLG5iPWNrLmZpbHRlcih4PT54LnM9PT0nYmFkJykubGVuZ3RoLG53PWNrLmZpbHRlcih4PT54LnM9',
'PT0nd2FybicpLmxlbmd0aDsKICBjb25zdCBlc3Q9ci5mcm9tPD1PUEVOX0RBVEU7CiAgcmV0dXJuIHBmQmFyKHRydWUpK2A8ZGl2IGNsYXNzPSJncmlkIGc0',
'Ij4ke1tbJ9ix2LXZitivINij2YjZhCDYp9mE2YHYqtix2KknLEMuVC5vcGVuXSxbJ9il2KzZhdin2YTZiiDYp9mE2YjYp9ix2K8nLEMuVC5pbl0sWyfYpdis',
'2YXYp9mE2Yog2KfZhNi12KfYr9ixJyxDLlQub3V0XSxbJ9ix2LXZitivINii2K7YsSDYp9mE2YHYqtix2KknLEMuVC5jbG9zZV1dLm1hcCgoW2wsdl0pPT5g',
'PGRpdiBjbGFzcz0iY2FyZCBrcGkiPjxzcGFuPiR7bH08L3NwYW4+PGI+JHtmbXQodil9PC9iPjwvZGl2PmApLmpvaW4oJycpfTwvZGl2PgogICR7ZXN0P2A8',
'ZGl2IGNsYXNzPSJjYXJkIiBzdHlsZT0iYm9yZGVyLWNvbG9yOnZhcigtLXcyKSI+PGI+2KrZhtio2YrZhzo8L2I+INin2YTZgdiq2LHYqSDZgdmK2YfYpyDY',
'o9mK2KfZhSDZgtio2YQg2KfZhNis2LHYryDYp9mE2KfZgdiq2KrYp9it2YogKCR7ZXNjKE9QRU5fREFURSl9KS4g2KfZhNij2LHYtdiv2Kkg2YLYqNmEINin',
'2YTYqtin2LHZitiuINiv2YcgPGI+2KrZgtiv2YrYsdmK2Kk8L2I+OiDYqNiq2KrYrdiz2Kgg2KjYp9mE2LHYrNmI2Lkg2YXZhiDYp9mE2KzYsdivINmI2LnZ',
'g9izINit2LHZg9in2Kog2KfZhNiz2KzZhNiMINmI2YXZgdmK2LQg2KzYsdivINmB2LnZhNmKINmE2YfYpy48L2Rpdj5gOicnfQogIDxkaXYgY2xhc3M9ImNh',
'cmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+2KfZhNij2LHYtdiv2Kkg2K3Ys9ioICR7Zz09',
'PSdkYXknPyfYp9mE2YrZiNmFJzpnPT09J21vbnRoJz8n2KfZhNi02YfYsSc6J9in2YTYs9mG2KknfTwvaDI+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFj',
'dD0iY3N2QmFsIj7Yqti12K/ZitixIEV4Y2VsL0NTVjwvYnV0dG9uPjwvZGl2PiR7dGFibGUoWyfYp9mE2YHYqtix2KknLCfYo9mI2YQg2KfZhNmB2KrYsdip',
'Jywn2YjYp9ix2K8nLCfZhdix2KrYrNi5INiz2YTZitmFJywn2LXYsdmBJywn2LXYp9iv2LEg2KLYrtixJywn2KLYrtixINin2YTZgdiq2LHYqScsJ9iq2KfZ',
'hNmBINix2KfYrNi5JywnJ10sUy5CLm1hcChiPT5gPHRyPjx0ZCBkaXI9Imx0ciI+JHtlc2MoYi5sKX08L3RkPjx0ZD4ke2ZtdChiLm9wZW4pfTwvdGQ+PHRk',
'PiR7Zm10KGIucmVjK2IueGluKX08L3RkPjx0ZD4ke2ZtdChiLnJldCl9PC90ZD48dGQ+JHtmbXQoYi5pc3MpfTwvdGQ+PHRkPiR7Zm10KGIueG91dCtiLmFk',
'ail9PC90ZD48dGQ+PGI+JHtmbXQoYi5jbG9zZSl9PC9iPjwvdGQ+PHRkPiR7Zm10KGIuZG1nKX08L3RkPjx0ZD4ke2IuZXN0Pyc8c3BhbiBjbGFzcz0icGls',
'bCB3YXJuIj7YqtmC2K/Zitix2Yo8L3NwYW4+JzonPHNwYW4gY2xhc3M9InBpbGwgb2siPtmB2LnZhNmKPC9zcGFuPid9PC90ZD48L3RyPmApLmpvaW4oJycp',
'K2A8dHIgc3R5bGU9ImZvbnQtd2VpZ2h0OjcwMDtiYWNrZ3JvdW5kOnZhcigtLXNvZnQpIj48dGQ+2KfZhNil2KzZhdin2YTZijwvdGQ+PHRkPiR7Zm10KFMu',
'b3Blbil9PC90ZD48dGQ+JHtmbXQoQy5ULnJlYytDLlQueGluKX08L3RkPjx0ZD4ke2ZtdChDLlQucmV0KX08L3RkPjx0ZD4ke2ZtdChDLlQuaXNzKX08L3Rk',
'Pjx0ZD4ke2ZtdChDLlQueG91dCtDLlQuYWRqKX08L3RkPjx0ZD4ke2ZtdChTLmNsb3NlKX08L3RkPjx0ZD4ke2ZtdChDLlQuZG1nKX08L3RkPjx0ZD48L3Rk',
'PjwvdHI+YCl9PHAgY2xhc3M9Im11dCI+wqvZiNin2LHYr8K7ID0g2KfYs9iq2YTYp9mFICsg2KrYrdmI2YrZhCDZiNin2LHYryArINiu2LHZiNisINmF2YYg',
'2KfZhNmB2K3YtS/YudmI2K/YqSDZhdmGINin2YTYpdi12YTYp9itICsg2KrYs9mI2YrYqSDYqNin2YTYstmK2KfYr9ipLiDCq9i12KfYr9ixINii2K7YscK7',
'ID0g2KrYrdmI2YrZhCDYtdin2K/YsSArINiq2LPZiNmK2Kkg2KjYp9mE2LnYrNiyLjwvcD48L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIj48aDI+2KrZgdi1',
'2YrZhCDYp9mE2KPYtdmG2KfZgTwvaDI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbTo4cHgiPjxsYWJlbD7YqNit2Ks8aW5wdXQgaWQ9',
'ImJxIiB2YWx1ZT0iJHtlc2ModWkuYnF8fCcnKX0iPjwvbGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMCBhdXRvO2FsaWduLXNlbGY6ZW5kIj48aW5wdXQg',
'dHlwZT0iY2hlY2tib3giIGRhdGEtcGY9ImFsbCIgJHt1aS5wZi5hbGw/J2NoZWNrZWQnOicnfSBzdHlsZT0id2lkdGg6YXV0byI+INil2LjZh9in2LEg2KfZ',
'hNij2LXZhtin2YEg2KjYr9mI2YYg2K3YsdmD2Kk8L2xhYmVsPjwvZGl2PjxkaXYgaWQ9Imxpc3QiPiR7YmFsVGFibGUoKX08L2Rpdj48L2Rpdj4KICA8ZGl2',
'IGNsYXNzPSJjYXJkIj48aDI+2YHYrdmI2LXYp9iqINin2YTZhdi32KfYqNmC2KkgPHNwYW4gY2xhc3M9InBpbGwgJHtuYj8nbG93Jzpudz8nd2Fybic6J29r',
'J30iPiR7bmI/bmIrJyDYrti32KMnOm53P253Kycg2YXZhNin2K3YuNipJzon2LPZhNmK2YUnfTwvc3Bhbj48L2gyPjx1bCBjbGFzcz0ibGlzdCI+JHtjay5t',
'YXAoeD0+YDxsaT48c3Bhbj4ke3gucz09PSdvayc/J+KchSc6eC5zPT09J2JhZCc/J+KdjCc6J+KaoO+4jyd9ICR7ZXNjKHgudCl9PC9zcGFuPjxzcGFuIGNs',
'YXNzPSJtdXQiIHN0eWxlPSJ0ZXh0LWFsaWduOmVuZCI+JHtlc2MoeC5kKX08L3NwYW4+PC9saT5gKS5qb2luKCcnKX08L3VsPjwvZGl2PmB9OwpmdW5jdGlv',
'biBjc3ZCYWwoKXtjb25zdCByPXBmUmFuZ2UoKSxDPWNhbGMoci5mcm9tLHIudG8sZmlsdGVyKSxTPXNlcmllcyhyLmZyb20sci50byxmaWx0ZXIsZWZmR3Jh',
'bihyKSk7CiAgY3N2KCdiYWxhbmNlcy0nK3IuZnJvbSsnXycrci50bysnLmNzdicsW1snUGVyaW9kJywnT3BlbmluZycsJ1JlY2VpcHQnLCdSZXR1cm5lZCBP',
'SycsJ1RyYW5zZmVyIGluJywnSXNzdWUnLCdUcmFuc2ZlciBvdXQnLCdBZGp1c3QgKC0pJywnQ2xvc2luZycsJ0RhbWFnZWQgcmV0dXJuZWQnLCdCYXNpcydd',
'LC4uLlMuQi5tYXAoYj0+W2IubCxiLm9wZW4sYi5yZWMsYi5yZXQsYi54aW4sYi5pc3MsYi54b3V0LGIuYWRqLGIuY2xvc2UsYi5kbWcsYi5lc3Q/J2VzdGlt',
'YXRlZCc6J2FjdHVhbCddKSxbXSxbJ0l0ZW0gSUQnLCdJdGVtIENvZGUnLCdEZXNjcmlwdGlvbicsJ09wZW5pbmcnLCdSZWNlaXB0JywnUmV0dXJuZWQgT0sn',
'LCdUcmFuc2ZlciBpbicsJ0lzc3VlJywnVHJhbnNmZXIgb3V0JywnQWRqdXN0ICgtKScsJ0Nsb3NpbmcnLCdEYW1hZ2VkIHJldHVybmVkJ10sLi4uYmFsUm93',
'cyhDKS5tYXAoeD0+W3guaWQsQllbeC5pZF0uY29kZSxCWVt4LmlkXS5uYW1lLHgub3Blbix4LnJlYyx4LnJldCx4Lnhpbix4Lmlzcyx4LnhvdXQseC5hZGos',
'eC5jbG9zZSx4LmRtZ10pLFsnVE9UQUwnLCcnLCcnLEMuVC5vcGVuLEMuVC5yZWMsQy5ULnJldCxDLlQueGluLEMuVC5pc3MsQy5ULnhvdXQsQy5ULmFkaixD',
'LlQuY2xvc2UsQy5ULmRtZ11dKX0Kd2luZG93Ll9fYmI9e2NhbGMsc2VyaWVzLGNoZWNrcyxhbGxFdmVudHMscGZSYW5nZSxlZmZEYXRlLGdldCBPUEVOX0RB',
'VEUoKXtyZXR1cm4gT1BFTl9EQVRFfX07CgovKiAtLS0tLS0tLS0tIGZpeCBhIGZsYWdnZWQgbW92ZW1lbnQgc3RyYWlnaHQgZnJvbSB0aGUgYWxlcnQgLS0t',
'LS0tLS0tLSAqLwpjb25zdCBGSVhGPXsn2KfZhNmF2K7YstmGINmG2KfZgti1Jzond2gnLCfYsdmC2YUg2KfZhNil2LDZhiDZhtin2YLYtSc6J3JlZicsJ9in',
'2YTZhdiz2KrZhNmFINmG2KfZgti1JzoncmVjdicsJ9in2YTZhdmP2LPZhNmQ2ZHZhSDZhtin2YLYtSc6J2hhbmQnLCfYqNin2YbYqti42KfYsSDYp9mE2KrZ',
'iNmC2YrYuSc6J3dzaWcnfTsKZnVuY3Rpb24gZml4VHgoaWQpewogIGNvbnN0IHQ9VFguZmluZCh4PT54LmlkPT09aWQpO2lmKCF0KXJldHVybiB0b2FzdCgn',
'2KfZhNit2LHZg9ipINiv2Yog2YXYtCDZhdmI2KzZiNiv2KknKTsKICBjb25zdCBjPWNoZWNrKHQpLGY9RklYRltjXXx8JycsaGVhZD1gPGgyPiR7dG5hbWUo',
'dC50eXBlKX0gwrcgPGJkaT4ke2VzYyhCWVt0Lml0ZW1dPy5uYW1lfHx0Lml0ZW0pfTwvYmRpPjwvaDI+PHAgY2xhc3M9Im11dCI+JHtlc2ModC5kYXRlKX0g',
'wrcg2KfZhNmD2YXZitipICR7Zm10KHQucXR5KX0ke3Qud2g/JyDCtyAnK2VzYyh0LndoKTonJ30gwrcg2KXYsNmGICR7ZXNjKHQucmVmfHwn4oCUJyl9PC9w',
'PmA7CiAgY29uc3QgY2xvc2U9JzxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2LrZhNin2YI8L2J1dHRvbj4n',
'OwogIGlmKCFjKXskKCcjZGxnJykuaW5uZXJIVE1MPWhlYWQrJzxwPtin2YTYrdix2YPYqSDYr9mKINiz2YTZitmF2Kkg2YjZhdmB2YrYtCDYudmE2YrZh9in',
'INmF2YTYp9it2LjYp9iqLjwvcD48ZGl2IGNsYXNzPSJyb3ciPicrY2xvc2UrJzwvZGl2Pic7aWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9k',
'YWwoKTtyZXR1cm59CiAgaWYoYz09PSfYsdmC2YUg2LXZhtmBINi62YrYsSDZhdi52LHZiNmBJ3x8Yz09PSfYqtit2YjZitmEINi62YrYsSDZhdiq2YjYp9iy',
'2YYnfHwoIUdTJiZ0LnNoZWV0KSl7CiAgICBjb25zdCB3aHk9Yz09PSfYqtit2YjZitmEINi62YrYsSDZhdiq2YjYp9iy2YYnPyfYp9mE2KrYrdmI2YrZhCDY',
'r9mHINmD2YXZitmR2KrYpyDYp9mE2LXYp9iv2LEg2YjYp9mE2YjYp9ix2K8g2YHZitmHINmF2LQg2YXYqtiz2KfZiNmK2KrZitmGLiDYtNmI2YHZiiDYp9mE',
'2K3YsdmD2KrZitmGINmB2Yog2KfZhNiz2KzZhNiMINmI2KPZhNi62Yog2KfZhNi62YTYtyDZiNiz2KzZkdmE2YrZhyDZhdmGINis2K/ZitivLic6Yz09PSfY',
'sdmC2YUg2LXZhtmBINi62YrYsSDZhdi52LHZiNmBJz8n2LHZgtmFINin2YTYtdmG2YEg2YXYtCDZhdmI2KzZiNivINmB2Yog2YLYp9im2YXYqSDYp9mE2KPY',
'tdmG2KfZgS4g2KPZhNi62Yog2KfZhNit2LHZg9ipINmI2LPYrNmR2YTZitmH2Kcg2KjYp9mE2LXZhtmBINin2YTYtditLic6J9in2YTYrdix2YPYqSDYr9mK',
'INis2KfZitipINmF2YYg2KfZhNi02YrYqiDYp9mE2KPYtdmE2Yog2YjZhdiq2KrYudiv2YTYtCDZhdmGINmH2YbYpy4g2LnYr9mR2YTZitmH2Kcg2YXZhiDY',
'qtin2KggQXBwX1RyYW5zYWN0aW9ucyDZgdmKINin2YTYtNmK2KouJzsKICAgICQoJyNkbGcnKS5pbm5lckhUTUw9aGVhZCtgPHA+PHNwYW4gY2xhc3M9InBp',
'bGwgd2FybiI+JHtlc2MoYyl9PC9zcGFuPjwvcD48cD4ke3doeX08L3A+PGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0',
'biBwcmkiIGRhdGEtYWN0PSJ0b2xvZyIgZGF0YS1xPSIke2VzYyh0LnhyZWZ8fHQucmVmfHx0Lml0ZW0pfSI+2KfZgdiq2K3ZiiDYp9mE2LPYrNmEINi52YTZ',
'iSDYp9mE2K3YsdmD2Kkg2K/ZijwvYnV0dG9uPiR7Y2xvc2V9PC9kaXY+YDtpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dNb2RhbCgpO3JldHVy',
'bn0KICBjb25zdCBsZWdzPXQueHJlZj9UWC5maWx0ZXIoeD0+eC54cmVmPT09dC54cmVmJiZ4Lml0ZW09PT10Lml0ZW0pOlt0XSxwZW9wbGU9Wy4uLm5ldyBT',
'ZXQoQkFTRS5wZW9wbGUubWFwKHA9PnBbMV0pLmZpbHRlcihCb29sZWFuKSldOwogIGNvbnN0IG5lZWQ9az0+Zj09PWs/JyBzdHlsZT0ib3V0bGluZTozcHgg',
'c29saWQgdmFyKC0tYmFkKTtib3JkZXItcmFkaXVzOjhweCInOicnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxmb3JtIGlkPSJmaXhGb3JtIiBkYXRhLWlk',
'PSIke2VzYyh0LmlkKX0iPiR7aGVhZH08cD48c3BhbiBjbGFzcz0icGlsbCB3YXJuIj4ke2VzYyhjKX08L3NwYW4+ICR7bGVncy5sZW5ndGg+MT8nPHNwYW4g',
'Y2xhc3M9Im11dCI+KNin2YTYqti52K/ZitmEINio2YrYqti32KjZgiDYudmE2Ykg2LfYsdmB2Yog2KfZhNiq2K3ZiNmK2YQpPC9zcGFuPic6Jyd9PC9wPjxk',
'aXYgY2xhc3M9ImZvcm0iPgogIDxsYWJlbD7Yp9mE2KrYp9ix2YrYrjxpbnB1dCBuYW1lPSJkYXRlIiB0eXBlPSJkYXRlIiB2YWx1ZT0iJHtlc2MoU3RyaW5n',
'KHQuZGF0ZSkuc2xpY2UoMCwxMCkpfSI+PC9sYWJlbD4KICA8bGFiZWwke25lZWQoJ3doJyl9Ptin2YTZhdiu2LLZhjxzZWxlY3QgbmFtZT0id2giICR7V0gu',
'aW5jbHVkZXModC53aCk/J2Rpc2FibGVkJzonJ30+PG9wdGlvbiB2YWx1ZT0iIj7Yp9iu2KrYp9ix2Yo8L29wdGlvbj4ke1dILm1hcCh3PT5gPG9wdGlvbiAk',
'e3Qud2g9PT13PydzZWxlY3RlZCc6Jyd9PiR7d308L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPgogIDxsYWJlbCR7bmVlZCgncmVmJyl9',
'Ptix2YLZhSDYp9mE2KXYsNmGPGlucHV0IG5hbWU9InJlZiIgdmFsdWU9IiR7ZXNjKHQucmVmKX0iIGF1dG9jb21wbGV0ZT0ib2ZmIj48L2xhYmVsPgogIDxs',
'YWJlbCR7bmVlZCgncmVjdicpfT7Yp9mE2YXYs9iq2YTZhTxpbnB1dCBuYW1lPSJyZWN2IiBsaXN0PSJmeHAiIHZhbHVlPSIke2VzYyh0LnJlY3YpfSIgYXV0',
'b2NvbXBsZXRlPSJvZmYiPjwvbGFiZWw+CiAgPGxhYmVsJHtuZWVkKCdoYW5kJyl9Ptin2YTZhdmP2LPZhNmQ2ZHZhTxpbnB1dCBuYW1lPSJoYW5kIiBsaXN0',
'PSJmeHAiIHZhbHVlPSIke2VzYyh0LmhhbmQpfSIgYXV0b2NvbXBsZXRlPSJvZmYiPjwvbGFiZWw+PGRhdGFsaXN0IGlkPSJmeHAiPiR7cGVvcGxlLm1hcChw',
'PT5gPG9wdGlvbiB2YWx1ZT0iJHtlc2MocCl9Ij5gKS5qb2luKCcnKX08L2RhdGFsaXN0PgogIDxsYWJlbD7Yp9mE2LPZitix2YrYp9mEPGlucHV0IG5hbWU9',
'InNlcmlhbCIgdmFsdWU9IiR7ZXNjKHQuc2VyaWFsKX0iPjwvbGFiZWw+PGxhYmVsPtin2YTZhdmI2YLYuTxpbnB1dCBuYW1lPSJsb2MiIHZhbHVlPSIke2Vz',
'Yyh0LmxvYyl9Ij48L2xhYmVsPjxsYWJlbD7ZhdmE2KfYrdi42KfYqjxpbnB1dCBuYW1lPSJub3RlcyIgdmFsdWU9IiR7ZXNjKHQubm90ZXMpfSI+PC9sYWJl',
'bD48L2Rpdj4KICAke25lZWRTaWduKHQpP2A8ZGl2IGNsYXNzPSJyb3ciJHtuZWVkKCd3c2lnJyl9IHN0eWxlPSJtYXJnaW46OHB4IDAke2Y9PT0nd3NpZyc/',
'JztvdXRsaW5lOjNweCBzb2xpZCB2YXIoLS1iYWQpO2JvcmRlci1yYWRpdXM6OHB4O3BhZGRpbmc6NnB4JzonJ30iPjxsYWJlbCBzdHlsZT0iZmxleDowIDAg',
'YXV0byI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBuYW1lPSJ3c2lnIiBzdHlsZT0id2lkdGg6YXV0byIgJHtTdHJpbmcodC53c2lnKS5zdGFydHNXaXRoKCdZ',
'ZXMnKT8nY2hlY2tlZCc6Jyd9PiDYqtmI2YLZiti5INin2YTZhdmP2LPZhNmQ2ZHZhTwvbGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMCBhdXRvIj48aW5w',
'dXQgdHlwZT0iY2hlY2tib3giIG5hbWU9ImVzaWciIHN0eWxlPSJ3aWR0aDphdXRvIiAke1N0cmluZyh0LmVzaWcpLnN0YXJ0c1dpdGgoJ1llcycpPydjaGVj',
'a2VkJzonJ30+INiq2YjZgtmK2Lkg2KfZhNmF2LPYqtmE2YU8L2xhYmVsPjwvZGl2PmA6Jyd9CiAgPGRpdiBpZD0iZml4RXJyIiBzdHlsZT0iY29sb3I6dmFy',
'KC0tYmFkKTtmb250LXdlaWdodDo3MDA7bWluLWhlaWdodDoxLjRlbSI+PC9kaXY+PGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7Y',
'rdmB2Lgg2KfZhNiq2LnYr9mK2YQ8L2J1dHRvbj4ke2Nsb3NlfTwvZGl2PjwvZm9ybT5gOwogIGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01v',
'ZGFsKCk7Y29uc3QgZWw9JCgnI2ZpeEZvcm0nKVtmPT09J3dzaWcnPyd3c2lnJzpmfHwncmVmJ107ZWw/LmZvY3VzPy4oKX0KYXN5bmMgZnVuY3Rpb24gZml4',
'U2F2ZShmb3JtKXsKICBjb25zdCBpZD1mb3JtLmRhdGFzZXQuaWQsdD1UWC5maW5kKHg9PnguaWQ9PT1pZCksZXJyPSQoJyNmaXhFcnInKTtpZighdClyZXR1',
'cm47CiAgY29uc3QgbGVncz10LnhyZWY/VFguZmlsdGVyKHg9PngueHJlZj09PXQueHJlZiYmeC5pdGVtPT09dC5pdGVtKTpbdF0sdj1rPT5mb3JtW2tdP2Zv',
'cm1ba10udmFsdWUudHJpbSgpOicnOwogIGNvbnN0IHA9e2RhdGU6dignZGF0ZScpfHx0LmRhdGUscmVmOnYoJ3JlZicpLHJlY3Y6digncmVjdicpLGhhbmQ6',
'dignaGFuZCcpLHNlcmlhbDp2KCdzZXJpYWwnKSxsb2M6dignbG9jJyksbm90ZXM6dignbm90ZXMnKX07CiAgaWYoIVdILmluY2x1ZGVzKHQud2gpKXAud2g9',
'dignd2gnKTsKICBpZihuZWVkU2lnbih0KSl7cC53c2lnPWZvcm0ud3NpZz8uY2hlY2tlZD8nWWVzIC0g2YbYudmFJzonTm8gLSDZhNinJztwLmVzaWc9Zm9y',
'bS5lc2lnPy5jaGVja2VkPydZZXMgLSDZhti52YUnOidObyAtINmE2KcnfQogIGlmKCFXSC5pbmNsdWRlcyh0LndoKSYmIXAud2gpcmV0dXJuIGVyci50ZXh0',
'Q29udGVudD0n2KfYrtiq2KfYsdmKINin2YTZhdiu2LLZhic7CiAgY29uc3QgaWRzPVt0LmlkLC4uLmxlZ3MuZmlsdGVyKHg9PnguaWQhPT10LmlkKS5tYXAo',
'eD0+eC5pZCldO2xldCBvaz10cnVlOwogIGlmKEdTKW9rPWF3YWl0IHNoZWV0T3AoJ3VwZGF0ZVR4JyxbaWRzLHBdKTtlbHNlIGZvcihjb25zdCB4IG9mIGxl',
'Z3Mpe2NvbnN0IHE9ey4uLngsLi4ucH07aWYoeC5pZCE9PXQuaWQpcS53aD14LndoO29rPWF3YWl0IHdyaXRlKCd0eCcseC5pZCxxKTtpZighb2spYnJlYWt9',
'CiAgaWYoIW9rKXtlcnIudGV4dENvbnRlbnQ9J9in2YTYrdmB2Lgg2YTZhSDZitiq2YUuINin2KrYo9mD2K/ZiiDZhdmGINin2YTYp9iq2LXYp9mEJztyZXR1',
'cm59CiAgJCgnI2RsZycpLmNsb3NlKCk7dG9hc3QoJ9iq2YUg2KrYudiv2YrZhCDYp9mE2K3YsdmD2KknKTtyZW5kZXIoKX0KLyogLS0tLS0tLS0tLSBldmVu',
'dHMgLS0tLS0tLS0tLSAqLwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZT0+e2NvbnN0IHE9ZS50YXJnZXQuY2xvc2VzdD8uKCdbZGF0YS1w',
'ZnFdJyk7aWYocSlwZlF1aWNrKHEuZGF0YXNldC5wZnEpO2NvbnN0IHg9ZS50YXJnZXQuY2xvc2VzdD8uKCdbZGF0YS1maXhdJyk7aWYoeCl7ZS5wcmV2ZW50',
'RGVmYXVsdCgpO2ZpeFR4KHguZGF0YXNldC5maXgpfX0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdzdWJtaXQnLGU9PntpZihlLnRhcmdldC5pZD09',
'PSdmaXhGb3JtJyl7ZS5wcmV2ZW50RGVmYXVsdCgpO2ZpeFNhdmUoZS50YXJnZXQpfX0pOwpjb25zdCBMSVNUUz17YmFsOmJhbFRhYmxlLGl0ZW1zOml0ZW1z',
'VGFibGUsc3RvY2s6c3RvY2tUYWJsZSxsb2c6bG9nVGFibGUsbGFiZWxzOmxhYmVsR3JpZCx0Y2F0OnRjVGFibGV9Owpjb25zdCByZWxpc3Q9KCk9PnskKCcj',
'bGlzdCcpLmlubmVySFRNTD1MSVNUU1t2aWV3XSgpO2lmKHZpZXc9PT0nbGFiZWxzJylkcmF3UVIoKX07CndpbmRvdy5CQkg9e3NhdmVCcmFuZDpwPT53aW5k',
'b3cuQkJVJiYhQkJVLmNhbignYWRtaW4nKT9Qcm9taXNlLnJlc29sdmUoZmFsc2UpOnNhdmVCcmFuZCh7Y29tcGFueTpicmFuZC5jb21wYW55LHRpdGxlOmJy',
'YW5kLnRpdGxlLGxvZ286YnJhbmQubG9nbyxwcmVmczpwfSksZ286az0+Z28oayksc2F2ZVVzZXJzOnU9PnNhdmVCcmFuZCh7Y29tcGFueTpicmFuZC5jb21w',
'YW55LHRpdGxlOmJyYW5kLnRpdGxlLGxvZ286YnJhbmQubG9nbyx1c2Vyczp1fSksdG9hc3Q6bT0+dG9hc3QobSkscGFnZXM6KCk9PlBBR0VTfTsKZG9jdW1l',
'bnQuYWRkRXZlbnRMaXN0ZW5lcignYmJwJywoKT0+e2lmKHdpbmRvdy5CQlUmJiFCQlUucGFnZSh2aWV3KSl2aWV3PSdkYXNoJztyZW5kZXIoKX0pO2RvY3Vt',
'ZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2JicC1sb2dpbicsKCk9Pnt2aWV3PSdkYXNoJztyZW5kZXIodHJ1ZSl9KTtkb2N1bWVudC5hZGRFdmVudExpc3RlbmVy',
'KCdiYnAtc29mdCcsKCk9PnJlbmRlcigpKTsKY29uc3QgYXJtPShiLHQpPT57aWYoYi5kYXRhc2V0LmFybWVkKXJldHVybiB0cnVlO2IuZGF0YXNldC5hcm1l',
'ZD0xO2IudGV4dENvbnRlbnQ9dDtyZXR1cm4gZmFsc2V9Owpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsYXN5bmMgZT0+ewogIGNvbnN0IGI9',
'ZS50YXJnZXQuY2xvc2VzdCgnYnV0dG9uJyk7aWYoIWIpcmV0dXJuO2NvbnN0IGQ9Yi5kYXRhc2V0OwogIGlmKGQubWUpQkJVLm1lKCk7ZWxzZSBpZihkLnNr',
'eSl0b2dnbGVTa3koKTtlbHNlIGlmKGQubGFuZyl7QkJMLnRvZ2dsZSgpOyQoJyNkbGcnKS5jbG9zZSgpO3JlbmRlcigpfQogIGVsc2UgaWYoZC5nbylnbyhk',
'LmdvKTsKICBlbHNlIGlmKGQuZmlsdGVyKXtmaWx0ZXI9ZmlsdGVyPT09ZC5maWx0ZXI/Jyc6ZC5maWx0ZXI7cmVuZGVyKHRydWUpfQogIGVsc2UgaWYoZC5p',
'dGVtKXNob3dJdGVtKGQuaXRlbSk7CiAgZWxzZSBpZihkLnBhZ2Upe3VpLnBhZ2UrPStkLnBhZ2U7TElTVFNbdmlld10/cmVsaXN0KCk6cmVuZGVyKCl9CiAg',
'ZWxzZSBpZihkLnR0KXtkaXJ0eT1mYWxzZTt1aS50eFR5cGU9ZC50dDtyZW5kZXIoKX0KICBlbHNlIGlmKGQuYWN0PT09J2Nsb3NlJykkKCcjZGxnJykuY2xv',
'c2UoKTsKICBlbHNlIGlmKGQuYWN0PT09J25ld2l0ZW0nKWl0ZW1Gb3JtKCk7CiAgZWxzZSBpZihkLmFjdD09PSdlZGl0aXRlbScpaXRlbUZvcm0oQllbZC5p',
'ZF0pOwogIGVsc2UgaWYoZC5hY3Q9PT0ndHhmb3InKXt1aS50eEl0ZW09ZC5pZDt1aS50eFdoPXZpZXc9PT0nY291bnQnP3VpLmN3aDp1aS50eFdoOyQoJyNk',
'bGcnKS5jbG9zZSgpO2dvKCdtb3ZlJyl9CiAgZWxzZSBpZihkLmFjdD09PSdjYW0nKXN0YXJ0Q2FtKCk7CiAgZWxzZSBpZihkLmFjdD09PSdyZXNldCcpe3Vp',
'LmRvbmU9e307dWkuY3VyPW51bGw7a2VlcCgpO3JlbmRlcigpfQogIGVsc2UgaWYoZC5hY3Q9PT0nc2hlZXQnKXNoZWV0KCk7CiAgZWxzZSBpZihkLmFjdD09',
'PSdwcmludCcpZG9QcmludCgpOwogIGVsc2UgaWYoZC5hY3Q9PT0nbmV3Y3VzdCcpe2NmPXt3aG86JycsaGFuZDp1aS53aG98fCcnLGRhdGU6dG9kYXkoKSxu',
'b3RlczonJyxsaW5lczpbe25hbWU6JycsY29kZTonJyxzZXJpYWw6JycscXR5OjEsY29uZDpDT05EU1swXSxwaG90bzonJ31dfTtkcmF3Q0YoKX0KICBlbHNl',
'IGlmKGQuYWN0PT09J2FkZGxpbmUnKXtjZi5saW5lcy5wdXNoKHtuYW1lOicnLGNvZGU6Jycsc2VyaWFsOicnLHF0eToxLGNvbmQ6Q09ORFNbMF0scGhvdG86',
'Jyd9KTtkcmF3Q0YoKX0KICBlbHNlIGlmKGQucm1saW5lIT09dW5kZWZpbmVkKXtjZi5saW5lcy5zcGxpY2UoK2Qucm1saW5lLDEpO2RyYXdDRigpfQogIGVs',
'c2UgaWYoZC5hY3Q9PT0ndGNuZXcnKXRjRWRpdChudWxsKTsKICBlbHNlIGlmKGQuYWN0PT09J3RjaW1wJyl0Y0ltcERsZygpOwogIGVsc2UgaWYoZC5hY3Q9',
'PT0ndGNwYXJzZScpdGNQcmV2aWV3KCk7CiAgZWxzZSBpZihkLmFjdD09PSd0Y3RtcGwnKWNzdigndG9vbHMtdGVtcGxhdGUuY3N2JyxbWyfYp9mE2LXZhtmB',
'Jywn2KfZhNmG2YjYuSAvINin2YTZhdmI2K/ZitmEJywn2LnYr9ivINin2YTZgti32LknLCfYp9mE2LnYr9ivJywn2KfZhNmF2YjZgti5Jywn2KfZhNit2KfZ',
'hNipJywn2KfZhNmF2K3YqtmI2YrYp9iqJywn2YXZhNin2K3YuNin2KonXSxbJ9mF2YHYp9iq2YrYrSDYqNmE2K/ZiicsJ9i32YLZhSAxIC0g2YXZiNiv2YrZ',
'hCBBJywnMTInLCcxJywn2K/ZiNmE2KfYqCAzJywnVXNlZCAmIFdvcmtpbmcnLCfZhdmGIDYg2KXZhNmJIDMyINmF2YTZhScsJyddLFsn2YXZgdin2KrZitit',
'INio2YTYr9mKJywn2LfZgtmFIDIgLSDZhdmI2K/ZitmEIEInLCc5JywnMScsJ9iv2YjZhNin2KggMycsJ1VzZWQgJiBXb3JraW5nJywnJywnJ10sWyfZhdmB',
'2YMnLCfYudin2K/ZiiA2INmF2YTZhScsJzEnLCc1Jywn2LHZgSAyJywnTmV3IC8gVW51c2VkJywnJywnJ11dKQogIGVsc2UgaWYoZC5hY3Q9PT0ndGNnbycp',
'e2lmKCF0Y0ltcD8ubGVuZ3RoKXJldHVybjtiLmRpc2FibGVkPXRydWU7aWYoYXdhaXQgd3JpdGVCdWxrKCd0Y2F0Jyx0Y0ltcCkpe3RjSW1wPW51bGw7JCgn',
'I2RsZycpLmNsb3NlKCk7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg2KfYs9iq2YrYsdin2K8g2KfZhNmC2KfYptmF2KknKX1lbHNlIGIuZGlzYWJsZWQ9ZmFsc2V9',
'CiAgZWxzZSBpZihkLmFjdD09PSd0Y2NzdicpY3N2KCd0b29scy1jYXRhbG9nLmNzdicsW1snQ29kZScsJ0l0ZW0nLCdNb2RlbCcsJ1BpZWNlcycsJ1F0eScs',
'J0xvY2F0aW9uJywnQ29uZGl0aW9uJywnQ29udGVudHMnLCdOb3RlcycsJ091dCB3aXRoJ10sLi4udGNVbml0cygpLm1hcCh1PT5bdS5ubyx1Lml0ZW0sdS5t',
'b2RlbCx1LnBpZWNlcyx1LnF0eSx1LmxvYyx1LmNvbmQsdS5jb250ZW50cyx1Lm5vdGVzLHRjT3V0KHUpPy53aG98fCcnXSldKQogIGVsc2UgaWYoZC5hY3Q9',
'PT0ndGNscHJpbnQnKWRvUHJpbnQodGNSZXBvcnQoJ2xhYmVscycpKTsKICBlbHNlIGlmKGQuYWN0PT09J3RjY3ByaW50Jylkb1ByaW50KHRjUmVwb3J0KCdj',
'b3VudCcpKTsKICBlbHNlIGlmKGQuYWN0PT09J3RjbHdvcmQnKWRvV29yZCh0Y1JlcG9ydCgnbGFiZWxzJyksJ3Rvb2xzLWxhYmVscy5kb2N4Jyk7CiAgZWxz',
'ZSBpZihkLmFjdD09PSd0Y2N3b3JkJylkb1dvcmQodGNSZXBvcnQoJ2NvdW50JyksJ3Rvb2xzLWNvdW50LXNoZWV0LmRvY3gnKTsKICBlbHNlIGlmKGQudGN2',
'aWV3KXRjVmlldyhkLnRjdmlldyk7CiAgZWxzZSBpZihkLnRjZWRpdCl0Y0VkaXQoZC50Y2VkaXQpOwogIGVsc2UgaWYoZC50Y2RlbCl7aWYoIWFybShiLCfY',
'qtij2YPZitivINin2YTYrdiw2YEnKSlyZXR1cm47aWYoYXdhaXQgd3JpdGUoJ3RjYXQnLGQudGNkZWwsbnVsbCkpeyQoJyNkbGcnKS5jbG9zZSgpO3JlbmRl',
'cigpfX0KICBlbHNlIGlmKGQudGNwYXNzKXtjb25zdCB1PWV4dHJhLnRjYXQuZmluZCh4PT54LmlkPT09ZC50Y3Bhc3MpO2lmKHUpe3VpLnRwcmU9e2NvZGU6',
'dS5ubyxuYW1lOnUuaXRlbSsodS5tb2RlbD8nIC0gJyt1Lm1vZGVsOicnKX07JCgnI2RsZycpLmNsb3NlKCk7Z28oJ3Rvb2xzJyl9fQogIGVsc2UgaWYoZC50',
'Y3BuZyl7Y29uc3QgdT1leHRyYS50Y2F0LmZpbmQoeD0+eC5pZD09PWQudGNwbmcpO2lmKHUpcXJDYW52YXModGNQYXkodSksNjAwKS50b0Jsb2IoYmw9PnNh',
'dmUoJ1FSLScrdS5ubysnLnBuZycsYmwpKX0KICBlbHNlIGlmKGQudGNwcm4pe2NvbnN0IHU9ZXh0cmEudGNhdC5maW5kKHg9PnguaWQ9PT1kLnRjcHJuKTtp',
'Zih1KWRvUHJpbnQodGNSZXBvcnQoJ2xhYmVscycsW3VdKSl9CiAgZWxzZSBpZihkLmN2aWV3KXZpZXdDdXN0KGQuY3ZpZXcpOwogIGVsc2UgaWYoZC5jcHJp',
'bnQpe2NvbnN0IGM9ZXh0cmEuY3VzdC5maW5kKHg9PnguaWQ9PT1kLmNwcmludCk7aWYoYylkb1ByaW50KGN1c3RSZXBvcnQoYykpfQogIGVsc2UgaWYoZC5j',
'd29yZCl7Y29uc3QgYz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWQuY3dvcmQpO2lmKGMpZG9Xb3JkKGN1c3RSZXBvcnQoYyksJ2N1c3RvZHktJytjLm5v',
'KycuZG9jeCcpfQogIGVsc2UgaWYoZC5jY29weSljb3B5UmVwb3J0KCk7CiAgZWxzZSBpZihkLmNiYWNrKXtjb25zdFtpZCxrXT1kLmNiYWNrLnNwbGl0KCd8',
'JyksYz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWlkKTtpZihjKXtiLmRpc2FibGVkPXRydWU7Y29uc3QgbGluZXM9Yy5saW5lcy5tYXAoKGwsaSk9Pmk9',
'PT0raz97Li4ubCxiYWNrOnRvZGF5KCl9OmwpO2lmKGF3YWl0IHdyaXRlKCdjdXN0JyxpZCx7Li4uYyxsaW5lc30pKXtyZW5kZXIoKTt2aWV3Q3VzdChpZCl9',
'fX0KICBlbHNlIGlmKGQuY2RlbCl7aWYoIWFybShiLCfYqtij2YPZitivINit2LDZgSDYp9mE2LPZhtivJykpcmV0dXJuO2NvbnN0IGM9ZXh0cmEuY3VzdC5m',
'aW5kKHg9PnguaWQ9PT1kLmNkZWwpO2lmKGMmJmF3YWl0IHdyaXRlKCdjdXN0JyxjLmlkLG51bGwpKXskKCcjZGxnJykuY2xvc2UoKTtyZW5kZXIoKX19CiAg',
'ZWxzZSBpZihkLmFjdD09PSdjb3B5Jyljb3B5UmVwb3J0KCk7CiAgZWxzZSBpZihkLmRlbHllYXIpZGVsUGFzdChkLmRlbHllYXIpOwogIGVsc2UgaWYoZC5h',
'Y3Q9PT0nd29yZCcpZG9Xb3JkKCk7CiAgZWxzZSBpZihkLmFjdD09PSd4bHMnKWRvQ3N2KCk7CiAgZWxzZSBpZihkLmFjdD09PSdub2xvZ28nKXtiLmRpc2Fi',
'bGVkPXRydWU7YXdhaXQgc2F2ZUJyYW5kKHsuLi5icmFuZCxsb2dvOicnfSk7cmVuZGVyKCl9CiAgZWxzZSBpZihkLmFjdD09PSdjc3ZTdG9jaycpY3N2KCdz',
'dG9jay5jc3YnLFtbJ0lEJywnSXRlbSBDb2RlJywnRGVzY3JpcHRpb24nLCdVbml0JywnQUJFU08nLCdBRVNPJywnVG90YWwnLCdTdGF0dXMnXSwuLi5JVEVN',
'Uy5tYXAoaT0+W2kuaWQsaS5jb2RlLGkubmFtZSxpLnVuaXQsYXYoaS5pZCwnQUJFU08nKSxhdihpLmlkLCdBRVNPJyksYXYoaS5pZCksc3RhdHVzKGkpXSld',
'KTsKICBlbHNlIGlmKGQuYWN0PT09J2NzdkxvZycpY3N2KCd0cmFuc2FjdGlvbnMuY3N2JyxbWydEYXRlJywnVHlwZScsJ0l0ZW0gSUQnLCdJdGVtIENvZGUn',
'LCdXYXJlaG91c2UnLCdRdHknLCdSZWYgTi4nLCdSZWNlaXZlZCBCeScsJ0hhbmRlZCBPdmVyIEJ5JywnQ29uZGl0aW9uJywnU2VyaWFsJywnTG9jYXRpb24n',
'LCdUcmFuc2ZlciBSZWYnLCdSZW1hcmtzJywnRW50ZXJlZCBCeScsJ0VudGVyZWQgQXQnXSwuLi5bLi4uVFgsLi4uaGlzdCwuLi5QQVNUXS5tYXAodD0+W3Qu',
'ZGF0ZSx0LnR5cGUsdC5pdGVtLEJZW3QuaXRlbV0/LmNvZGUsdC53aCx0LnF0eSx0LnJlZix0LnJlY3YsdC5oYW5kLHQuY29uZCx0LnNlcmlhbCx0LmxvYyx0',
'LnhyZWYsdC5ub3Rlcyx0LmJ5fHwnJyx0LnRzfHwnJ10pXSk7CiAgZWxzZSBpZihkLmFjdD09PSdjc3ZCYWwnKWNzdkJhbCgpOwogIGVsc2UgaWYoZC5hY3Q9',
'PT0ndG9sb2cnKXskKCcjZGxnJykuY2xvc2UoKTt1aS5oaXN0UT1kLnF8fCcnO3VpLnBhZ2U9MDtnbygnbG9nJyl9CiAgZWxzZSBpZihkLmFjdD09PSdjc3ZS',
'ZXAnKWNzdignY29uc3VtcHRpb24tJyt1aS5tb250aCsnLmNzdicsW1snSXRlbSBJRCcsJ0l0ZW0gQ29kZScsJ0Rlc2NyaXB0aW9uJywnSXNzdWVkJywnUmV0',
'dXJuZWQnLCdOZXQnLCdZVEQnLCdNb250aGx5IGF2ZycsJ1N0b2NrJywnTW9udGhzIG9mIGNvdmVyJ10sLi4ucmVwb3J0KCkubWFwKHI9PltyLmkuaWQsci5p',
'LmNvZGUsci5pLm5hbWUsci5pc3Msci5yZXQsci5uZXQsci55dGQsK3IuYXZnLnRvRml4ZWQoMiksci5zdCxyLmNvdmVyPT1udWxsPycnOityLmNvdmVyLnRv',
'Rml4ZWQoMSldKV0pOwogIGVsc2UgaWYoZC5zaWduKXtjb25zdCB0PWV4dHJhLnR4LmZpbmQoeD0+eC5pZD09PWQuc2lnbik7aWYodCl7Yi5kaXNhYmxlZD10',
'cnVlO2NvbnN0IGxlZ3M9dC54cmVmP2V4dHJhLnR4LmZpbHRlcih4PT54LnhyZWY9PT10LnhyZWYmJnguaXRlbT09PXQuaXRlbSk6W3RdOwogICAgaWYoR1Mp',
'YXdhaXQgc2hlZXRPcCgnc2lnblR4JyxbbGVncy5tYXAoeD0+eC5pZCldKTtlbHNlIGZvcihjb25zdCB4IG9mIGxlZ3MpaWYoIWF3YWl0IHdyaXRlKCd0eCcs',
'eC5pZCx7Li4ueCx3c2lnOidZZXMgLSDZhti52YUnLGVzaWc6J1llcyAtINmG2LnZhSd9KSlicmVhaztyZWxpc3QoKX19CiAgZWxzZSBpZihkLnZvaWQpe2lm',
'KCFhcm0oYiwn2KrYo9mD2YrYryDYp9mE2KXZhNi62KfYoScpKXJldHVybjtiLmRpc2FibGVkPXRydWU7Y29uc3QgdD1leHRyYS50eC5maW5kKHg9PnguaWQ9',
'PT1kLnZvaWQpO2lmKCF0KXJldHVybjtjb25zdCBncm91cD10LnhyZWY/ZXh0cmEudHguZmlsdGVyKHg9PngueHJlZj09PXQueHJlZiYmeC5pdGVtPT09dC5p',
'dGVtKTpbdF07CiAgZm9yKGNvbnN0IHggb2YgZ3JvdXApe2NvbnN0IHM9U1RbeC5pdGVtKyd8Jyt4LndoXSxxPW51bSh4LnF0eSkseT14LnR5cGU7aWYocyYm',
'KCgoVFlQRVNbeV0/LlsxXXx8MCk+MCYmcy5hdjxxKXx8KHk9PT0nUmV0dXJuIGZvciBJbnNwZWN0aW9uJyYmcy5pbnNwPHEpfHwoeT09PSdSZXR1cm4gZm9y',
'IFJlcGFpcicmJnMucmVwPHEpfHwoeT09PSdEYW1hZ2VkIFJldHVybicmJnMuZGFtPHEpKSl7Yi5kaXNhYmxlZD1mYWxzZTtyZXR1cm4gdG9hc3QoJ9mE2Kcg',
'2YrZhdmD2YYg2KfZhNil2YTYutin2KE6INin2YTZg9mF2YrYqSDYr9mKINin2KrYtdix2YHYqiDYqNi52K8g2YPYr9mHINmI2KfZhNix2LXZitivINmH2YrY',
'qNmC2Ykg2KjYp9mE2LPYp9mE2KgnKX19aWYoR1MpYXdhaXQgc2hlZXRPcCgnZGVsZXRlVHgnLFtncm91cC5tYXAoeD0+eC5pZCldKTtlbHNlIGZvcihjb25z',
'dCB4IG9mIFsuLi5ncm91cF0paWYoIWF3YWl0IHdyaXRlKCd0eCcseC5pZCxudWxsKSlicmVhaztyZWxpc3QoKX0KICBlbHNlIGlmKGQuYmFjayl7Y29uc3Qg',
'dD1leHRyYS50b29scy5maW5kKHg9PnguaWQ9PT1kLmJhY2spO2lmKHQpe2IuZGlzYWJsZWQ9dHJ1ZTthd2FpdCB3cml0ZSgndG9vbHMnLHQuaWQsey4uLnQs',
'YmFjazp0b2RheSgpfSk7cmVuZGVyKCl9fQp9KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGU9Pntjb25zdCB0PWUudGFyZ2V0OwogIGlm',
'KGNmJiZ0LmNsb3Nlc3QoJyNjdXN0Rm9ybScpJiZ0LmRhdGFzZXQuZil7aWYodC5kYXRhc2V0LmkhPT11bmRlZmluZWQpY2YubGluZXNbK3QuZGF0YXNldC5p',
'XVt0LmRhdGFzZXQuZl09dC52YWx1ZTtlbHNlIGNmW3QuZGF0YXNldC5mXT10LnZhbHVlfQogIGlmKHQuY2xvc2VzdCgnI3R4Rm9ybSwjdG9vbEZvcm0sI2Nv',
'dW50Rm9ybSwjYnJhbmRGb3JtJykpZGlydHk9dHJ1ZTsKICBpZihbJ3EnLCdoaXN0UScsJ2xxJywndHEnLCdicSddLmluY2x1ZGVzKHQuaWQpKXt1aVt0Lmlk',
'XT10LnZhbHVlO3VpLnBhZ2U9MDtyZWxpc3QoKX0KICBpZih0Lm5hbWU9PT0nc2t1JyloaW50KCk7Cn0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdj',
'aGFuZ2UnLGFzeW5jIGU9Pntjb25zdCB0PWUudGFyZ2V0OwogIGlmKGNmJiZ0LmNsb3Nlc3QoJyNjdXN0Rm9ybScpJiZ0LmRhdGFzZXQuZiYmdC50YWdOYW1l',
'PT09J1NFTEVDVCcpe2lmKHQuZGF0YXNldC5pIT09dW5kZWZpbmVkKWNmLmxpbmVzWyt0LmRhdGFzZXQuaV1bdC5kYXRhc2V0LmZdPXQudmFsdWU7ZWxzZSBj',
'Zlt0LmRhdGFzZXQuZl09dC52YWx1ZX0KICBpZihjZiYmdC5kYXRhc2V0LnBob3RvIT09dW5kZWZpbmVkJiZ0LmZpbGVzWzBdKXt0cnl7Y29uc3QgZD1hd2Fp',
'dCBwaG90b1NtYWxsKHQuZmlsZXNbMF0pLGlkPXVpZCgncGgnKTtQSFtpZF09ZDtjb25zdCBsPWNmLmxpbmVzWyt0LmRhdGFzZXQucGhvdG9dO2wucGhvdG89',
'aWQ7bC5pc25ldz10cnVlO2RyYXdDRigpfWNhdGNoKHgpe3RvYXN0KCfYqti52LDYsSDYqtis2YfZitiyINin2YTYtdmI2LHYqScpfXJldHVybn0KICBpZih0',
'LmNsb3Nlc3QoJyN0eEZvcm0sI3Rvb2xGb3JtLCNjb3VudEZvcm0sI2JyYW5kRm9ybScpKWRpcnR5PXRydWU7CiAgaWYodC5pZD09PSd0Y1NoZWV0U2VsJyl0',
'Y1BpY2tTaGVldCgrdC52YWx1ZSk7CiAgZWxzZSBpZih0LmlkPT09J3RjRmlsZScmJnQuZmlsZXNbMF0pdGNGaWxlKHQuZmlsZXNbMF0pOwogIGVsc2UgaWYo',
'dC5pZD09PSdzaG90JyYmdC5maWxlc1swXSlzaG90KHQuZmlsZXNbMF0pOwogIGVsc2UgaWYodC5pZD09PSdjd2gnKXt1aS5jd2g9dC52YWx1ZTtrZWVwKCk7',
'dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZih0LmlkPT09J3N0YXR1cycpe3VpLnN0YXR1cz10LnZhbHVlO3VpLnBhZ2U9MDtyZWxpc3QoKX0KICBlbHNl',
'IGlmKHQuaWQ9PT0nZmlsdGVyJyl7ZmlsdGVyPXQudmFsdWU7dWkucGFnZT0wO3JlbGlzdCgpfQogIGVsc2UgaWYodC5pZD09PSdtb250aCcmJnQudmFsdWUp',
'e3VpLm1vbnRoPXQudmFsdWU7dWkucGFnZT0wO3QuYmx1cigpO3JlbmRlcigpfQogIGVsc2UgaWYodC5pZD09PSdyZXBXaCcpe3VpLnJlcFdoPXQudmFsdWU7',
'dWkucGFnZT0wO3QuYmx1cigpO3JlbmRlcigpfQogIGVsc2UgaWYoWydwVHlwZScsJ3BNb250aCcsJ3BXaCcsJ3BMb2MnLCdibGluZCcsJ3BQZXJzb24nLCdw',
'QWN0aXZlJ10uaW5jbHVkZXModC5pZCkpe3VpW3QuaWRdPXQudHlwZT09PSdjaGVja2JveCc/dC5jaGVja2VkOnQudmFsdWU7dC5ibHVyKCk7cmVuZGVyKCl9',
'CiAgZWxzZSBpZih0LmlkPT09J2xvZ29GaWxlJyYmdC5maWxlc1swXSlsb2FkTG9nbyh0LmZpbGVzWzBdKTsKICBlbHNlIGlmKHQuaWQ9PT0ncGFzdEZpbGUn',
'JiZ0LmZpbGVzWzBdKXtpbXBvcnRQYXN0KHQuZmlsZXNbMF0pO3QudmFsdWU9Jyd9CiAgZWxzZSBpZih0LmlkPT09J3llYXInKXt1aS55ZWFyPXQudmFsdWU7',
'dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZih0LmRhdGFzZXQ/LnBmKXtpZih0LmRhdGFzZXQucGY9PT0nYWxsJyl7dWkucGYuYWxsPXQuY2hlY2tlZDt1',
'aS5wYWdlPTA7cmVuZGVyKCl9ZWxzZXtwZlNldCh0LmRhdGFzZXQucGYsdC52YWx1ZSl9fQogIGVsc2UgaWYodC5pZD09PSdtb3JlVHlwZScmJnQudmFsdWUp',
'e3VpLnR4VHlwZT10LnZhbHVlO3QuYmx1cigpO3JlbmRlcigpfQogIGVsc2UgaWYodC5mb3JtPy5pZD09PSd0eEZvcm0nJiZ0Lm5hbWU9PT0nd2gnKXVpLnR4',
'V2g9dC52YWx1ZTsKfSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZT0+ewogIGUucHJldmVudERlZmF1bHQoKTtjb25zdCBm',
'PWUudGFyZ2V0LHY9T2JqZWN0LmZyb21FbnRyaWVzKG5ldyBGb3JtRGF0YShmKSksYnRuPWYucXVlcnlTZWxlY3RvcignYnV0dG9uOm5vdChbdHlwZT1idXR0',
'b25dKScpOwogIGlmKGJ0bj8uZGlzYWJsZWQpcmV0dXJuOwogIGlmKGYuaWQ9PT0nY3VzdEZvcm0nKXthd2FpdCBzYXZlQ0YoZixidG4pO3JldHVybn0KICBp',
'ZihmLmlkPT09J2JyYW5kRm9ybScpe2J0bi5kaXNhYmxlZD10cnVlO2RvY3VtZW50LmFjdGl2ZUVsZW1lbnQuYmx1cigpO2lmKGF3YWl0IHNhdmVCcmFuZCh7',
'Y29tcGFueTp2LmNvbXBhbnkudHJpbSgpLHRpdGxlOnYudGl0bGUudHJpbSgpLGxvZ286YnJhbmQubG9nb30pKXtkaXJ0eT1mYWxzZTtyZW5kZXIoKTt0b2Fz',
'dCgn2KrZhSDYp9mE2K3Zgdi4Jyl9ZWxzZSBidG4uZGlzYWJsZWQ9ZmFsc2U7cmV0dXJufQogIGlmKGYuaWQ9PT0nY29kZUZvcm0nKXtjb25zdCBjPSQoJyNj',
'b2RlJykudmFsdWU7aWYoYylmb3VuZChjKTtyZXR1cm59CiAgaWYoZi5pZD09PSdjb3VudEZvcm0nKXsKICAgIGNvbnN0IGlkPXVpLmN1cix3PXVpLmN3aCxz',
'eXM9YXYoaWQsdyksYWN0PW51bSh2LmFjdHVhbCk7aWYoIXYud2hvKXJldHVybiB0b2FzdCgn2KfYrtiq2LEg2KfZhNmC2KfYptmFINio2KfZhNis2LHYrycp',
'OwogICAgaWYoR1MpYXdhaXQgcmVmcmVzaCgpOwogICAgaWYoYXYoaWQsdykhPT1udW0oZi5kYXRhc2V0LnN5cykpe2RpcnR5PWZhbHNlO3JlbmRlcigpO3Jl',
'dHVybiB0b2FzdCgn2KfZhNix2LXZitivINin2KrYutmK2LEg2YjYo9mG2Kog2KjYqtis2LHYry4g2LHYp9is2Lkg2KfZhNix2LXZitivINin2YTYrNiv2YrY',
'ryDZiNij2LnYryDYp9mE2LnYrycpfQogICAgYnRuLmRpc2FibGVkPXRydWU7dWkud2hvPXYud2hvO2RvY3VtZW50LmFjdGl2ZUVsZW1lbnQuYmx1cigpOwog',
'ICAgY29uc3QgYWRqPXt0eXBlOmFjdD5zeXM/J1N0b2NrIEFkanVzdG1lbnQgKCspJzonU3RvY2sgQWRqdXN0bWVudCAoLSknLGl0ZW06aWQsd2g6dyxxdHk6',
'TWF0aC5hYnMoYWN0LXN5cykscmVjdjp2LndobyxoYW5kOnYud2hvLHdzaWc6J1llcyAtINmG2LnZhScsZXNpZzonWWVzIC0g2YbYudmFJyxub3Rlczon2KzY',
'sdivIFFSJ307CiAgICBpZihhY3QhPT1zeXMmJiEoR1M/YXdhaXQgc2hlZXRPcCgnc2F2ZVR4JyxbW3suLi5mdWxsKGFkaiksaWQ6dWlkKCd0Jyl9XSx7aXRl',
'bTppZCx3aDp3LHN5c31dKTphd2FpdCBhZGRUeChhZGopKSl7YnRuLmRpc2FibGVkPWZhbHNlO3JldHVybn0KICAgIGRpcnR5PWZhbHNlO3VpLmRvbmVbaWQr',
'J3wnK3ddPXtzeXMsYWN0fTt1aS5jdXI9bnVsbDtrZWVwKCk7cmVuZGVyKCk7dG9hc3QoYWN0PT09c3lzPyfYp9mE2LHYtdmK2K8g2YXYt9in2KjZgic6J9iq',
'2YUg2KrYs9is2YrZhCDYqtiz2YjZitipINin2YTYrNix2K8nKTsKICB9CiAgaWYoZi5pZD09PSd0eEZvcm0nKXsKICAgIGNvbnN0IGk9ZmluZEl0ZW0odi5z',
'a3UpLHE9bnVtKHYucXR5KSx0PXVpLnR4VHlwZSx3PXYud2g7CiAgICBpZighaSlyZXR1cm4gdG9hc3QoJ9in2K7YqtixINi12YbZgdmL2Kcg2LXYrdmK2K3Z',
'i9inJyk7aWYocTw9MClyZXR1cm4gdG9hc3QoJ9in2YTZg9mF2YrYqSDZitis2Kgg2KPZhiDYqtiy2YrYryDYudmGINi12YHYsScpOwogICAgaWYoIXYucmVj',
'dnx8IXYuaGFuZClyZXR1cm4gdG9hc3QoJ9in2K7YqtixINin2YTZhdiz2KrZhNmFINmI2KfZhNmF2Y/Ys9mE2ZDZkdmFJyk7CiAgICBjb25zdCBzPVNUW2ku',
'aWQrJ3wnK3ddLGhhdmU9dD09PSdSZWxlYXNlIGZyb20gSW5zcGVjdGlvbic/cy5pbnNwOnQ9PT0nUmV0dXJuIGZyb20gUmVwYWlyJz9zLnJlcDp0PT09J0Rh',
'bWFnZWQgRGlzcG9zYWwnP3MuZGFtOihUWVBFU1t0XVsxXTwwfHx0PT09J1RyYW5zZmVyJyk/cy5hdjpJbmZpbml0eTsKICAgIGlmKHE+aGF2ZSlyZXR1cm4g',
'dG9hc3QoJ9in2YTZg9mF2YrYqSDYo9mD2KjYsSDZhdmGINin2YTZhdiq2KfYrSAoJytmbXQoaGF2ZSkrJyknKTsKICAgIGJ0bi5kaXNhYmxlZD10cnVlO3Vp',
'Lndobz12LmhhbmQ7a2VlcCgpO2RvY3VtZW50LmFjdGl2ZUVsZW1lbnQuYmx1cigpOwogICAgY29uc3QgZG9jPXtpdGVtOmkuaWQsd2g6dyxxdHk6cSxkYXRl',
'OnYuZGF0ZSxyZWY6di5yZWYudHJpbSgpLHJlY3Y6di5yZWN2LGhhbmQ6di5oYW5kLGNvbmQ6di5jb25kLHNlcmlhbDp2LnNlcmlhbC50cmltKCksbG9jOnYu',
'bG9jLnRyaW0oKSxub3Rlczp2Lm5vdGVzLnRyaW0oKSx3c2lnOnYud3NpZz8nWWVzIC0g2YbYudmFJzonTm8gLSDZhNinJyxlc2lnOnYuZXNpZz8nWWVzIC0g',
'2YbYudmFJzonTm8gLSDZhNinJ307CiAgICBsZXQgb2s7CiAgICBpZih0PT09J1RyYW5zZmVyJyl7Y29uc3QgeHJlZj11aWQoJ1RSLScpLnRvVXBwZXJDYXNl',
'KCk7Y29uc3Qgb3V0PXsuLi5kb2MsdHlwZTonVHJhbnNmZXIgT3V0Jyx4cmVmfSxpbm49ey4uLmRvYyx0eXBlOidUcmFuc2ZlciBJbicsd2g6V0guZmluZCh4',
'PT54IT09dykseHJlZn07aWYoR1Mpb2s9YXdhaXQgc2hlZXRPcCgnc2F2ZVR4JyxbW3suLi5mdWxsKG91dCksaWQ6dWlkKCd0Jyl9LHsuLi5mdWxsKGlubiks',
'aWQ6dWlkKCd0Jyl9XV0pO2Vsc2V7Y29uc3QgZmlyc3Q9dWlkKCd0Jyk7b2s9YXdhaXQgd3JpdGUoJ3R4JyxmaXJzdCxmdWxsKG91dCkpO2lmKG9rJiYhYXdh',
'aXQgYWRkVHgoaW5uKSl7YXdhaXQgd3JpdGUoJ3R4JyxmaXJzdCxudWxsKTtvaz1mYWxzZX19fQogICAgZWxzZSBvaz1hd2FpdCBhZGRUeCh7Li4uZG9jLHR5',
'cGU6dH0pOwogICAgaWYob2spe2RpcnR5PWZhbHNlO3VpLnR4SXRlbT0nJztyZW5kZXIoKTt0b2FzdCgn2KrZhSDYqtiz2KzZitmEICcrdG5hbWUodCkpfWVs',
'c2UgYnRuLmRpc2FibGVkPWZhbHNlOwogIH0KICBpZihmLmlkPT09J2l0ZW1Gb3JtJyl7CiAgICBjb25zdCBpZD1mLmRhdGFzZXQuaWQsb2xkPUJZW2lkXTtp',
'ZihJVEVNUy5zb21lKHg9PnguaWQhPT1pZCYmeC5jb2RlLnRvTG93ZXJDYXNlKCk9PT12LmNvZGUudHJpbSgpLnRvTG93ZXJDYXNlKCkpJiYoZi5kYXRhc2V0',
'Lm5ld3x8b2xkLmNvZGUhPT12LmNvZGUudHJpbSgpKSlyZXR1cm4gdG9hc3QoJ9mH2LDYpyDYp9mE2YPZiNivINmF2LPYqtiu2K/ZhSDZhdmGINmC2KjZhCcp',
'OwogICAgY29uc3QgcD17Li4uKG9sZHx8e251OidOJyxvcGVuQTpudW0odi5vcGVuQSksb3BlbkI6bnVtKHYub3BlbkIpfSksaWQsY29kZTp2LmNvZGUudHJp',
'bSgpLG5hbWU6di5uYW1lLnRyaW0oKSx1bml0OnYudW5pdC50cmltKCksbG9jQTp2LmxvY0EudHJpbSgpLGxvY0I6di5sb2NCLnRyaW0oKSxtaW46di5taW49',
'PT0nJz9udWxsOm51bSh2Lm1pbil9OwogICAgYnRuLmRpc2FibGVkPXRydWU7aWYoYXdhaXQgd3JpdGUoJ3BhcnRzJyxpZCxwKSl7JCgnI2RsZycpLmNsb3Nl',
'KCk7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg2KfZhNit2YHYuCcpfWVsc2UgYnRuLmRpc2FibGVkPWZhbHNlOwogIH0KICBpZihmLmlkPT09J3Rvb2xGb3JtJyl7',
'CiAgICBpZighdi53aG8pcmV0dXJuIHRvYXN0KCfYp9iu2KrYsSDYp9mE2YXYs9iq2YTZhScpO2J0bi5kaXNhYmxlZD10cnVlO2RvY3VtZW50LmFjdGl2ZUVs',
'ZW1lbnQuYmx1cigpOwogICAgaWYoYXdhaXQgd3JpdGUoJ3Rvb2xzJyx1aWQoJ2MnKSx7Li4udixiYWNrOicnfSkpe2RpcnR5PWZhbHNlO3JlbmRlcigpO3Rv',
'YXN0KCfYqtmFINiq2LPYrNmK2YQg2KfZhNi52YfYr9ipJyl9ZWxzZSBidG4uZGlzYWJsZWQ9ZmFsc2U7CiAgfQp9KTsKJCgnI2RsZycpLmFkZEV2ZW50TGlz',
'dGVuZXIoJ2Nsb3NlJywoKT0+eyQoJyNkbGcnKS5jbGFzc05hbWU9Jyc7Y2Y9bnVsbH0pOwpjb21wdXRlKCk7cmVuZGVyKCk7Ym9vdCgpOwp9KSgpOwo8L3Nj',
'cmlwdD4KPHNjcmlwdD4KLyogc29sYXIgZmFybSBzY2VuZSAqLwooZnVuY3Rpb24oKXsKICBjb25zdCBlbD1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdkaXYn',
'KTtlbC5pZD0nc2t5JztlbC5zZXRBdHRyaWJ1dGUoJ2FyaWEtaGlkZGVuJywndHJ1ZScpOwogIGxldCBQPScnOwogIGZvcihsZXQgcj0wO3I8NztyKyspe2Nv',
'bnN0IGQ9ci82LHk9NDI4K2QqZCoxNjUsaD01K2QqZCo2Mix3PTE2K2QqZCo5MixnPTMrZCpkKjEwLHgwPS0oKHIqMzcpJU1hdGgucm91bmQodytnKSk7CiAg',
'ICBmb3IobGV0IHg9eDA7eDwxMDEwO3grPXcrZylQKz1gPHJlY3QgeD0iJHt4LnRvRml4ZWQoMSl9IiB5PSIke3kudG9GaXhlZCgxKX0iIHdpZHRoPSIke3cu',
'dG9GaXhlZCgxKX0iIGhlaWdodD0iJHtoLnRvRml4ZWQoMSl9IiByeD0iMS41Ii8+YDsKICAgIFArPWA8cmVjdCB4PSIwIiB5PSIkeyh5K2gpLnRvRml4ZWQo',
'MSl9IiB3aWR0aD0iMTAwMCIgaGVpZ2h0PSIkeygxK2QqMykudG9GaXhlZCgxKX0iIGZpbGw9IiMwYjE1MjQiIG9wYWNpdHk9Ii43Ii8+YH0KICBsZXQgU3Q9',
'Jyc7Zm9yKGxldCBpPTA7aTw0NjtpKyspe2NvbnN0IGE9KGkqOTMwMSs0OTI5NyklMjMzMjgwLzIzMzI4MCxiPShpKjc5MTkrMTMpJTIzMzI4MC8yMzMyODA7',
'U3QrPWA8Y2lyY2xlIGNsYXNzPSJ0dyIgY3g9IiR7KGEqMTAwMCkudG9GaXhlZCgwKX0iIGN5PSIkeyhiKjMzMCsxMCkudG9GaXhlZCgwKX0iIHI9IiR7KC44',
'KyhpJTMpKi41KS50b0ZpeGVkKDEpfSIgZmlsbD0iI2ZmZiIgc3R5bGU9ImFuaW1hdGlvbi1kZWxheTotJHsoaSU3KSouNH1zIi8+YH0KICBlbC5pbm5lckhU',
'TUw9YDxzdmcgdmlld0JveD0iMCAwIDEwMDAgNjAwIiBwcmVzZXJ2ZUFzcGVjdFJhdGlvPSJ4TWlkWU1heCBzbGljZSIgeG1sbnM9Imh0dHA6XC9cL3d3dy53',
'My5vcmcvMjAwMC9zdmciPgo8ZGVmcz48bGluZWFyR3JhZGllbnQgaWQ9InNrTiIgeDE9IjAiIHkxPSIwIiB4Mj0iMCIgeTI9IjEiPjxzdG9wIG9mZnNldD0i',
'MCIgc3RvcC1jb2xvcj0iIzA1MGIxZiIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iIzE1MmE1NSIvPjwvbGluZWFyR3JhZGllbnQ+CjxsaW5lYXJH',
'cmFkaWVudCBpZD0ic2tEIiB4MT0iMCIgeTE9IjAiIHgyPSIwIiB5Mj0iMSI+PHN0b3Agb2Zmc2V0PSIwIiBzdG9wLWNvbG9yPSIjMmY3ZmQ4Ii8+PHN0b3Ag',
'b2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjYmZlM2ZmIi8+PC9saW5lYXJHcmFkaWVudD4KPGxpbmVhckdyYWRpZW50IGlkPSJza1ciIHgxPSIwIiB5MT0iMCIg',
'eDI9IjAiIHkyPSIxIj48c3RvcCBvZmZzZXQ9Ii4yNSIgc3RvcC1jb2xvcj0iIzNhM2E4NSIgc3RvcC1vcGFjaXR5PSIwIi8+PHN0b3Agb2Zmc2V0PSIuNyIg',
'c3RvcC1jb2xvcj0iI2U4NzI1YSIgc3RvcC1vcGFjaXR5PSIuODUiLz48c3RvcCBvZmZzZXQ9IjEiIHN0b3AtY29sb3I9IiNmZmMyNTUiLz48L2xpbmVhckdy',
'YWRpZW50Pgo8cmFkaWFsR3JhZGllbnQgaWQ9InN1bkciPjxzdG9wIG9mZnNldD0iMCIgc3RvcC1jb2xvcj0iI2ZmZjZjOCIvPjxzdG9wIG9mZnNldD0iLjI1',
'IiBzdG9wLWNvbG9yPSIjZmZkODRhIiBzdG9wLW9wYWNpdHk9Ii45NSIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iI2ZmYjAwMCIgc3RvcC1vcGFj',
'aXR5PSIwIi8+PC9yYWRpYWxHcmFkaWVudD4KPHJhZGlhbEdyYWRpZW50IGlkPSJoZ2wiPjxzdG9wIG9mZnNldD0iMCIgc3RvcC1jb2xvcj0iI2ZmYjM0NyIg',
'c3RvcC1vcGFjaXR5PSIuOSIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iI2ZmN2EzYyIgc3RvcC1vcGFjaXR5PSIwIi8+PC9yYWRpYWxHcmFkaWVu',
'dD4KPGxpbmVhckdyYWRpZW50IGlkPSJnciIgeDE9IjAiIHkxPSIwIiB4Mj0iMCIgeTI9IjEiPjxzdG9wIG9mZnNldD0iMCIgc3RvcC1jb2xvcj0iIzJkNGEy',
'YSIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iIzE2MjUxMiIvPjwvbGluZWFyR3JhZGllbnQ+CjxsaW5lYXJHcmFkaWVudCBpZD0icG4iIHgxPSIw',
'IiB5MT0iMCIgeDI9IjEiIHkyPSIxIj48c3RvcCBvZmZzZXQ9IjAiIHN0b3AtY29sb3I9IiMyYTVmYTgiLz48c3RvcCBvZmZzZXQ9IjEiIHN0b3AtY29sb3I9',
'IiMxMTJhNTUiLz48L2xpbmVhckdyYWRpZW50PjxmaWx0ZXIgaWQ9ImJsIj48ZmVHYXVzc2lhbkJsdXIgc3RkRGV2aWF0aW9uPSI5Ii8+PC9maWx0ZXI+PC9k',
'ZWZzPgo8cmVjdCB3aWR0aD0iMTAwMCIgaGVpZ2h0PSI2MDAiIGZpbGw9InVybCgjc2tOKSIvPgo8ZyBjbGFzcz0ic3RhcnMiPiR7U3R9PC9nPgo8cmVjdCBj',
'bGFzcz0ibC1kYXkiIHdpZHRoPSIxMDAwIiBoZWlnaHQ9IjYwMCIgZmlsbD0idXJsKCNza0QpIi8+CjxnIGNsYXNzPSJtb29uIj48Y2lyY2xlIHI9IjI2IiBm',
'aWxsPSIjZWVmMmZmIi8+PGNpcmNsZSBjeD0iOSIgY3k9Ii02IiByPSIyMiIgZmlsbD0iI2Q4ZGVmNSIgb3BhY2l0eT0iLjUiLz48L2c+CjxnIGNsYXNzPSJz',
'dW4iPjxjaXJjbGUgcj0iMTIwIiBmaWxsPSJ1cmwoI3N1bkcpIi8+PGNpcmNsZSByPSIzNCIgZmlsbD0iI2ZmZjNiMCIvPjxjaXJjbGUgY2xhc3M9InN1bnci',
'IHI9IjM0IiBmaWxsPSIjZmY4YTNkIi8+PC9nPgo8cmVjdCBjbGFzcz0ibC13YXJtIiB3aWR0aD0iMTAwMCIgaGVpZ2h0PSI2MDAiIGZpbGw9InVybCgjc2tX',
'KSIvPgo8ZyBjbGFzcz0iY2xvdWRzIiBmaWxsPSIjZmZmIiBmaWx0ZXI9InVybCgjYmwpIj48ZyBjbGFzcz0iY2wiPjxlbGxpcHNlIGN4PSIyMDAiIGN5PSIx',
'MjAiIHJ4PSI5MCIgcnk9IjIwIi8+PGVsbGlwc2UgY3g9IjI1MCIgY3k9IjEwNiIgcng9IjYwIiByeT0iMTgiLz48L2c+PGcgY2xhc3M9ImNsIGNsMiI+PGVs',
'bGlwc2UgY3g9IjUwMCIgY3k9IjIwMCIgcng9IjExMCIgcnk9IjIyIi8+PGVsbGlwc2UgY3g9IjQ0MCIgY3k9IjE5MCIgcng9IjYwIiByeT0iMTYiLz48L2c+',
'PGcgY2xhc3M9ImNsIGNsMyI+PGVsbGlwc2UgY3g9IjcwMCIgY3k9IjcwIiByeD0iODAiIHJ5PSIxNiIvPjwvZz48L2c+CjxwYXRoIGQ9Ik0wIDQyMCBMMCAz',
'OTIgUTkwIDM2MiAxODAgMzg2IFQzNjAgMzgwIFQ1NjAgMzkwIFQ3NjAgMzc0IFQxMDAwIDM4OCBMMTAwMCA0MjBaIiBmaWxsPSIjMWMyZjNkIiBvcGFjaXR5',
'PSIuODUiLz4KPGVsbGlwc2UgY2xhc3M9ImhnbG93IiBjeD0iNTAwIiBjeT0iNDIyIiByeD0iNTIwIiByeT0iODAiIGZpbGw9InVybCgjaGdsKSIvPgo8cmVj',
'dCB5PSI0MjAiIHdpZHRoPSIxMDAwIiBoZWlnaHQ9IjE4MCIgZmlsbD0idXJsKCNncikiLz4KPGcgY2xhc3M9InBhbmVscyIgZmlsbD0idXJsKCNwbikiPiR7',
'UH08L2c+Cjwvc3ZnPmA7CiAgZG9jdW1lbnQuYm9keS5wcmVwZW5kKGVsKTsKICB3aW5kb3cuX19za3k9ZWw7Cn0pKCk7Cjwvc2NyaXB0Pgo8c2NyaXB0Pgov',
'KiA9PT09PSBVSSBjdXN0b21pemF0aW9uIChzZXR0aW5ncyBjb250cm9sIHRoZSB3aG9sZSBpbnRlcmZhY2UpID09PT09ICovCihmdW5jdGlvbigpewpjb25z',
'dCBSPWRvY3VtZW50LmRvY3VtZW50RWxlbWVudCwkPShzLHI9ZG9jdW1lbnQpPT5yLnF1ZXJ5U2VsZWN0b3Iocyk7CmNvbnN0IERFRj17bW9kZTonYXV0bycs',
'YWNjOicjZjViODFmJyx3MTonIzJhNzhkNicsdzI6JyNlYjY4MzQnLHJhaWw6JyMxMjFhMmUnLGZvbnQ6MTAwLHJhZGl1czoxNCxkZW5zZTpmYWxzZSxiZzon',
'c2NlbmUnLGJnUHJldjonc2NlbmUnLHZlaWw6MzAsY286ODQsaGlkZVBnOltdLG9yZGVyOltdLGhpZGVXOltdLHRleHRzOnt9fTsKY29uc3QgV0lERz1bWydr',
'cGknLCfYo9ix2YLYp9mFINin2YTZhdmE2K7YtSDYp9mE2K7Zhdiz2KknXSxbJ3RhbmtzJywn2LXYrdipINin2YTZhdiu2LLZiNmGICjYp9mE2K7Ystin2YbY',
'p9iqKSddLFsnZG9udXQnLCfYrdin2YTYqSDYp9mE2KPYtdmG2KfZgSAo2KfZhNiv2KfYptix2KkpJ10sWydtb250aGx5Jywn2KfZhNit2LHZg9ipINin2YTY',
'tNmH2LHZitipJ10sWyd0b3AnLCfYo9mD2KvYsSDYp9mE2KPYtdmG2KfZgSDYtdix2YHZi9inJ10sWydjcml0Jywn2KPYtdmG2KfZgSDZhdiz2KrZh9mE2YPY',
'qSDZiNix2LXZitiv2YfYpyDZhtin2YLYtSddLFsncGVuZGluZycsJ9it2LHZg9in2Kog2KrYrdiq2KfYrCDZhdix2KfYrNi52KknXV07CmNvbnN0IFNMT1RT',
'PVtbJ2Rhd24nLCfYtdio2KfYrSAoNSDigJMgOCknXSxbJ2RheScsJ9mG2YfYp9ixICg4IOKAkyA0OjMwKSddLFsnZHVzaycsJ9i62LHZiNioICg0OjMwIOKA',
'kyA3KSddLFsnbmlnaHQnLCfZhNmK2YQgKDcg4oCTIDUpJ11dOwpjb25zdCBlc2M9dj0+U3RyaW5nKHY/PycnKS5yZXBsYWNlKC9bJjw+IiddL2csYz0+KHsn',
'Jic6JyZhbXA7JywnPCc6JyZsdDsnLCc+JzonJmd0OycsJyInOicmcXVvdDsnLCInIjonJiMzOTsnfVtjXSkpOwpsZXQgUD1KU09OLnBhcnNlKEpTT04uc3Ry',
'aW5naWZ5KERFRikpLHBlbmQ9ZmFsc2UsdGltZXI9MCxlZGl0PWZhbHNlOwpjb25zdCBwaG90b3M9e30sdXJscz17fTsKY29uc3QgY2xlYW49bz0+e2NvbnN0',
'IHA9SlNPTi5wYXJzZShKU09OLnN0cmluZ2lmeShERUYpKTtpZihvJiZ0eXBlb2Ygbz09PSdvYmplY3QnKXtmb3IoY29uc3QgayBvZiBPYmplY3Qua2V5cyhE',
'RUYpKWlmKG9ba10hPT11bmRlZmluZWQmJnR5cGVvZiBvW2tdPT09dHlwZW9mIERFRltrXSlwW2tdPW9ba107CiAgY29uc3QgY29sPS9eI1swLTlhLWZdezZ9',
'JC9pO2Zvcihjb25zdCBrIG9mIFsnYWNjJywndzEnLCd3MicsJ3JhaWwnXSlpZighY29sLnRlc3QocFtrXSkpcFtrXT1ERUZba107CiAgcC5mb250PU1hdGgu',
'bWF4KDgwLE1hdGgubWluKDEzMCwrcC5mb250fHwxMDApKTtwLnJhZGl1cz1NYXRoLm1heCgwLE1hdGgubWluKDI2LCtwLnJhZGl1c3x8MCkpO3AudmVpbD1N',
'YXRoLm1heCgwLE1hdGgubWluKDcwLCtwLnZlaWx8fDApKTtwLmNvPU1hdGgubWF4KDU1LE1hdGgubWluKDEwMCwrcC5jb3x8ODQpKTsKICBpZighWydhdXRv',
'JywnbGlnaHQnLCdkYXJrJ10uaW5jbHVkZXMocC5tb2RlKSlwLm1vZGU9J2F1dG8nO2lmKCFbJ3NjZW5lJywncGhvdG8nLCdub25lJ10uaW5jbHVkZXMocC5i',
'ZykpcC5iZz0nc2NlbmUnO2lmKCFbJ3NjZW5lJywncGhvdG8nXS5pbmNsdWRlcyhwLmJnUHJldikpcC5iZ1ByZXY9J3NjZW5lJzsKICBwLmhpZGVQZz0ocC5o',
'aWRlUGd8fFtdKS5maWx0ZXIoeD0+dHlwZW9mIHg9PT0nc3RyaW5nJyYmeCE9PSdzZXR0aW5ncycpO3Aub3JkZXI9KHAub3JkZXJ8fFtdKS5maWx0ZXIoeD0+',
'dHlwZW9mIHg9PT0nc3RyaW5nJyk7cC5oaWRlVz0ocC5oaWRlV3x8W10pLmZpbHRlcih4PT50eXBlb2YgeD09PSdzdHJpbmcnKTsKICBjb25zdCB0PXt9O2lm',
'KHAudGV4dHMmJnR5cGVvZiBwLnRleHRzPT09J29iamVjdCcpZm9yKGNvbnN0IFtrLHZdIG9mIE9iamVjdC5lbnRyaWVzKHAudGV4dHMpKWlmKHR5cGVvZiB2',
'PT09J3N0cmluZycmJmsmJnYpdFtrLnNsaWNlKDAsMjAwKV09di5zbGljZSgwLDIwMCk7cC50ZXh0cz10fQogIHJldHVybiBwfTsKY29uc3QgbHVtPWg9Pntj',
'b25zdCBuPXBhcnNlSW50KGguc2xpY2UoMSksMTYpLHI9bj4+MTYmMjU1LGc9bj4+OCYyNTUsYj1uJjI1NTtyZXR1cm4oLjIxMjYqcisuNzE1MipnKy4wNzIy',
'KmIpLzI1NX07CmxldCBzdD1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdzdHlsZScpO3N0LmlkPSdiYnAtY3NzJztkb2N1bWVudC5oZWFkLmFwcGVuZENoaWxk',
'KHN0KTsKZnVuY3Rpb24gYXBwbHlDc3MoKXsKICBSLnN0eWxlLnNldFByb3BlcnR5KCctLWFjYycsUC5hY2MpO1Iuc3R5bGUuc2V0UHJvcGVydHkoJy0tYWNj',
'ZmcnLGx1bShQLmFjYyk+LjU1PycjMjQxYTAwJzonI2ZmZmZmZicpO1Iuc3R5bGUuc2V0UHJvcGVydHkoJy0tdzEnLFAudzEpO1Iuc3R5bGUuc2V0UHJvcGVy',
'dHkoJy0tdzInLFAudzIpO1Iuc3R5bGUuc2V0UHJvcGVydHkoJy0tcmFpbCcsUC5yYWlsKTsKICBSLnN0eWxlLnNldFByb3BlcnR5KCctLWNvJyxQLmNvKycl',
'Jyk7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS12MScsKFAudmVpbCouMykudG9GaXhlZCgwKSsnJScpO1Iuc3R5bGUuc2V0UHJvcGVydHkoJy0tdjInLFAudmVp',
'bCsnJScpOwogIGlmKFAubW9kZT09PSdhdXRvJylSLnJlbW92ZUF0dHJpYnV0ZSgnZGF0YS10aGVtZScpO2Vsc2UgUi5zZXRBdHRyaWJ1dGUoJ2RhdGEtdGhl',
'bWUnLFAubW9kZSk7CiAgbGV0IGM9Jy5hcHAsZGlhbG9ne3pvb206JysoUC5mb250LzEwMCkrJ30uY2FyZCwuYnRuLGlucHV0LHNlbGVjdCwucGFwZXIsZGlh',
'bG9ne2JvcmRlci1yYWRpdXM6JytQLnJhZGl1cysncHh9bmF2IGJ1dHRvbntib3JkZXItcmFkaXVzOicrTWF0aC5tYXgoNCxQLnJhZGl1cy00KSsncHh9JzsK',
'ICBpZihQLmRlbnNlKWMrPSd0aCx0ZHtwYWRkaW5nOjRweCA4cHh9LmNhcmR7cGFkZGluZzoxMXB4fS5ncmlke2dhcDo5cHg7bWFyZ2luLWJvdHRvbTo5cHh9',
'bWFpbntwYWRkaW5nLXRvcDoxMnB4fSc7CiAgZm9yKGNvbnN0IHcgb2YgUC5oaWRlVyljKz0nW2RhdGEtdz0iJyt3LnJlcGxhY2UoL1teYS16XS9nLCcnKSsn',
'Il17ZGlzcGxheTpub25lIWltcG9ydGFudH0nOwogIGMrPSdib2R5LmJicC1lZGl0IG5hdiAqOmhvdmVyLGJvZHkuYmJwLWVkaXQgI3ZpZXcgKjpob3Zlcntv',
'dXRsaW5lOjFweCBkYXNoZWQgdmFyKC0tYWNjKTtvdXRsaW5lLW9mZnNldDoxcHg7Y3Vyc29yOnRleHR9LmJicC1vdntwb3NpdGlvbjpmaXhlZDtpbnNldDow',
'O3otaW5kZXg6OTk5OTg7YmFja2dyb3VuZDojMDAwNztkaXNwbGF5OmdyaWQ7cGxhY2UtaXRlbXM6Y2VudGVyO3BhZGRpbmc6MTZweH0uYmJwLW92IGZvcm17',
'YmFja2dyb3VuZDp2YXIoLS1jYXJkKTtjb2xvcjp2YXIoLS1mZyk7Ym9yZGVyLXJhZGl1czoxNHB4O3BhZGRpbmc6MTZweDt3aWR0aDptaW4oNDIwcHgsMTAw',
'JSk7ZGlzcGxheTpncmlkO2dhcDoxMHB4fS5iYnAtYmFye3Bvc2l0aW9uOmZpeGVkO3RvcDo4cHg7bGVmdDo1MCU7dHJhbnNmb3JtOnRyYW5zbGF0ZVgoLTUw',
'JSk7ei1pbmRleDo5OTk5NztiYWNrZ3JvdW5kOnZhcigtLWFjYyk7Y29sb3I6dmFyKC0tYWNjZmcpO3BhZGRpbmc6OHB4IDE0cHg7Ym9yZGVyLXJhZGl1czox',
'MnB4O2ZvbnQtd2VpZ2h0OjcwMDtkaXNwbGF5OmZsZXg7Z2FwOjEwcHg7YWxpZ24taXRlbXM6Y2VudGVyO2JveC1zaGFkb3c6MCA0cHggMThweCAjMDAwNX0n',
'OwogIGMrPScjcHJlZnMgaDN7bWFyZ2luOjE2cHggMCA2cHg7Zm9udC1zaXplOjE0cHh9I3ByZWZzIC5zd3tkaXNwbGF5OmZsZXg7Z2FwOjEwcHg7ZmxleC13',
'cmFwOndyYXA7YWxpZ24taXRlbXM6ZW5kfSNwcmVmcyBpbnB1dFt0eXBlPWNvbG9yXXtwYWRkaW5nOjJweDtoZWlnaHQ6MzhweDt3aWR0aDo2NHB4fSNwcmVm',
'cyBpbnB1dFt0eXBlPXJhbmdlXXtwYWRkaW5nOjB9I3ByZWZzIC5waDR7ZGlzcGxheTpncmlkO2dyaWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoYXV0by1m',
'aWxsLG1pbm1heCgxNTBweCwxZnIpKTtnYXA6MTBweH0jcHJlZnMgLnBoND5kaXZ7YmFja2dyb3VuZDp2YXIoLS1zb2Z0KTtib3JkZXItcmFkaXVzOjEwcHg7',
'cGFkZGluZzo4cHg7ZGlzcGxheTpncmlkO2dhcDo2cHh9I3ByZWZzIC5waDQgaW1ne3dpZHRoOjEwMCU7aGVpZ2h0OjgwcHg7b2JqZWN0LWZpdDpjb3Zlcjti',
'b3JkZXItcmFkaXVzOjZweH0jcHJlZnMgLnBoNCAubm97aGVpZ2h0OjgwcHg7ZGlzcGxheTpncmlkO3BsYWNlLWl0ZW1zOmNlbnRlcjtjb2xvcjp2YXIoLS1t',
'dXQpO2JvcmRlcjoxcHggZGFzaGVkIHZhcigtLWxpbmUpO2JvcmRlci1yYWRpdXM6NnB4fSNwcmVmcyAucGdsIGxpe2FsaWduLWl0ZW1zOmNlbnRlcn0jcHJl',
'ZnMgLmNoa3tkaXNwbGF5OmZsZXg7Z2FwOjhweDthbGlnbi1pdGVtczpjZW50ZXI7Zm9udC13ZWlnaHQ6NjAwO2NvbG9yOnZhcigtLWZnKTtmb250LXNpemU6',
'MTNweH0jcHJlZnMgLmNoayBpbnB1dHt3aWR0aDphdXRvfSc7CiAgc3QudGV4dENvbnRlbnQ9YzsKICBjb25zdCBoYXNQaD1PYmplY3Qua2V5cyhwaG90b3Mp',
'Lmxlbmd0aD4wOwogIGRvY3VtZW50LmJvZHkuY2xhc3NMaXN0LnRvZ2dsZSgnc2t5JyxQLmJnIT09J25vbmUnKTtkb2N1bWVudC5ib2R5LmNsYXNzTGlzdC50',
'b2dnbGUoJ2JncGhvdG8nLFAuYmc9PT0ncGhvdG8nJiZoYXNQaCk7CiAgcGlja1Bob3RvKCk7Cn0KLyogLS0tLSB0ZXh0IG92ZXJyaWRlcyAtLS0tICovCmNv',
'bnN0IHNraXA9bj0+e2ZvcihsZXQgZT1uLnBhcmVudEVsZW1lbnQ7ZTtlPWUucGFyZW50RWxlbWVudCl7Y29uc3QgdD1lLnRhZ05hbWU7aWYodD09PSdTQ1JJ',
'UFQnfHx0PT09J1NUWUxFJ3x8dD09PSdURVhUQVJFQSd8fGUuaWQ9PT0nc2t5J3x8ZS5jbGFzc0xpc3Q/LmNvbnRhaW5zKCdiYnAtb3YnKXx8ZS5jbGFzc0xp',
'c3Q/LmNvbnRhaW5zKCdiYnAtYmFyJykpcmV0dXJuIHRydWV9cmV0dXJuIGZhbHNlfTsKZnVuY3Rpb24gb3ZOb2RlKG4pe2lmKG4ubm9kZVR5cGU9PT0zKXtj',
'b25zdCB2PW4ubm9kZVZhbHVlLHQ9di50cmltKCk7aWYodCYmUC50ZXh0c1t0XSE9PXVuZGVmaW5lZCYmIXNraXAobikpe2NvbnN0IG52PXYucmVwbGFjZSh0',
'LCgpPT5QLnRleHRzW3RdKTtpZihudiE9PXYpbi5ub2RlVmFsdWU9bnZ9cmV0dXJufQogIGlmKG4ubm9kZVR5cGUhPT0xfHxuLnRhZ05hbWU9PT0nU0NSSVBU',
'J3x8bi50YWdOYW1lPT09J1NUWUxFJ3x8bi50YWdOYW1lPT09J1RFWFRBUkVBJ3x8bi5pZD09PSdza3knKXJldHVybjtuLmNoaWxkTm9kZXMuZm9yRWFjaChv',
'dk5vZGUpfQpmdW5jdGlvbiBvdkFsbCgpe2lmKE9iamVjdC5rZXlzKFAudGV4dHMpLmxlbmd0aClvdk5vZGUoZG9jdW1lbnQuYm9keSl9Cm5ldyBNdXRhdGlv',
'bk9ic2VydmVyKGw9PntpZighT2JqZWN0LmtleXMoUC50ZXh0cykubGVuZ3RoKXJldHVybjtmb3IoY29uc3QgbSBvZiBsKXtpZihtLnR5cGU9PT0nY2hhcmFj',
'dGVyRGF0YScpb3ZOb2RlKG0udGFyZ2V0KTtlbHNlIG0uYWRkZWROb2Rlcy5mb3JFYWNoKG92Tm9kZSl9fSkub2JzZXJ2ZShkb2N1bWVudC5ib2R5LHtjaGls',
'ZExpc3Q6dHJ1ZSxzdWJ0cmVlOnRydWUsY2hhcmFjdGVyRGF0YTp0cnVlfSk7Ci8qIC0tLS0gc3RvcmFnZSAtLS0tICovCmZ1bmN0aW9uIGxvY2FsKCl7dHJ5',
'e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1wcmVmcycsSlNPTi5zdHJpbmdpZnkoUCkpfWNhdGNoKGUpe319CmZ1bmN0aW9uIHNhdmUoKXtsb2NhbCgpO3Bl',
'bmQ9dHJ1ZTtjbGVhclRpbWVvdXQodGltZXIpO3RpbWVyPXNldFRpbWVvdXQoYXN5bmMoKT0+e3RyeXthd2FpdCB3aW5kb3cuQkJIPy5zYXZlQnJhbmQoSlNP',
'Ti5zdHJpbmdpZnkoUCkpfWNhdGNoKGUpe31wZW5kPWZhbHNlfSw3MDApfQpmdW5jdGlvbiBsb2FkKCl7aWYocGVuZClyZXR1cm47bGV0IG89bnVsbDtjb25z',
'dCBzPXdpbmRvdy5fX3ByZWZzO2lmKHMpe3RyeXtvPUpTT04ucGFyc2Uocyl9Y2F0Y2goZSl7fX1lbHNle3RyeXtvPUpTT04ucGFyc2UobG9jYWxTdG9yYWdl',
'LmdldEl0ZW0oJ2JiLXByZWZzJyl8fCdudWxsJyl9Y2F0Y2goZSl7fX0KICBpZighbylyZXR1cm47Y29uc3Qgbj1KU09OLnN0cmluZ2lmeShjbGVhbihvKSk7',
'aWYobj09PUpTT04uc3RyaW5naWZ5KFApKXJldHVybjtQPWNsZWFuKG8pO2xvY2FsKCk7YXBwbHlDc3MoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5ldyBF',
'dmVudCgnYmJwLXNvZnQnKSl9Ci8qIC0tLS0gcGhvdG9zIChwZXIgZGV2aWNlLCBJbmRleGVkREIpIC0tLS0gKi8KY29uc3QgaWRiPSgpPT5uZXcgUHJvbWlz',
'ZSgob2ssbm8pPT57dHJ5e2NvbnN0IHI9aW5kZXhlZERCLm9wZW4oJ2JiLWJnJywxKTtyLm9udXBncmFkZW5lZWRlZD0oKT0+ci5yZXN1bHQuY3JlYXRlT2Jq',
'ZWN0U3RvcmUoJ3AnKTtyLm9uc3VjY2Vzcz0oKT0+b2soci5yZXN1bHQpO3Iub25lcnJvcj0oKT0+bm8oci5lcnJvcil9Y2F0Y2goZSl7bm8oZSl9fSk7CmNv',
'bnN0IGlkYk9wPWFzeW5jKG0sayx2KT0+e2NvbnN0IGQ9YXdhaXQgaWRiKCk7cmV0dXJuIG5ldyBQcm9taXNlKChvayxubyk9Pntjb25zdCB0PWQudHJhbnNh',
'Y3Rpb24oJ3AnLG09PT0nZ2V0Jz8ncmVhZG9ubHknOidyZWFkd3JpdGUnKSxzPXQub2JqZWN0U3RvcmUoJ3AnKSxxPW09PT0nZ2V0Jz9zLmdldChrKTptPT09',
'J3B1dCc/cy5wdXQodixrKTpzLmRlbGV0ZShrKTtxLm9uc3VjY2Vzcz0oKT0+b2socS5yZXN1bHQpO3Qub25lcnJvcj0oKT0+bm8odC5lcnJvcil9KX07CmFz',
'eW5jIGZ1bmN0aW9uIGxvYWRQaG90b3MoKXtmb3IoY29uc3QgW2tdIG9mIFNMT1RTKXt0cnl7Y29uc3QgYj1hd2FpdCBpZGJPcCgnZ2V0JyxrKTtpZihiKXtw',
'aG90b3Nba109Yjt1cmxzW2tdPVVSTC5jcmVhdGVPYmplY3RVUkwoYil9fWNhdGNoKGUpe319bW91bnRQaCgpO2FwcGx5Q3NzKCl9CmZ1bmN0aW9uIG1vdW50',
'UGgoKXtjb25zdCBza3k9d2luZG93Ll9fc2t5O2lmKCFza3kpcmV0dXJuO2Zvcihjb25zdCBba10gb2YgU0xPVFMpe2xldCBkPXNreS5xdWVyeVNlbGVjdG9y',
'KCcucGhbZGF0YS1zPSInK2srJyJdJyk7aWYocGhvdG9zW2tdKXtpZighZCl7ZD1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdkaXYnKTtkLmNsYXNzTmFtZT0n',
'cGgnO2QuZGF0YXNldC5zPWs7c2t5Lmluc2VydEJlZm9yZShkLHNreS5maXJzdENoaWxkLm5leHRTaWJsaW5nKX1kLnN0eWxlLmJhY2tncm91bmRJbWFnZT0n',
'dXJsKCcrdXJsc1trXSsnKSd9ZWxzZSBpZihkKWQucmVtb3ZlKCl9fQpmdW5jdGlvbiBzbG90Tm93KCl7Y29uc3QgdD1uZXcgRGF0ZSgpLGg9dC5nZXRIb3Vy',
'cygpK3QuZ2V0TWludXRlcygpLzYwO3JldHVybiBoPj01JiZoPDg/J2Rhd24nOmg+PTgmJmg8MTYuNT8nZGF5JzpoPj0xNi41JiZoPDE5PydkdXNrJzonbmln',
'aHQnfQpjb25zdCBQUkVGPXtkYXduOlsnZGF3bicsJ2RheScsJ2R1c2snLCduaWdodCddLGRheTpbJ2RheScsJ2Rhd24nLCdkdXNrJywnbmlnaHQnXSxkdXNr',
'OlsnZHVzaycsJ2RheScsJ2Rhd24nLCduaWdodCddLG5pZ2h0OlsnbmlnaHQnLCdkdXNrJywnZGF3bicsJ2RheSddfTsKZnVuY3Rpb24gcGlja1Bob3RvKCl7',
'Y29uc3Qgc2t5PXdpbmRvdy5fX3NreTtpZighc2t5KXJldHVybjtjb25zdCB1c2U9UFJFRltzbG90Tm93KCldLmZpbmQoaz0+cGhvdG9zW2tdKTtza3kucXVl',
'cnlTZWxlY3RvckFsbCgnLnBoJykuZm9yRWFjaChkPT5kLmNsYXNzTGlzdC50b2dnbGUoJ29uJyxkLmRhdGFzZXQucz09PXVzZSYmUC5iZz09PSdwaG90bycp',
'KX0Kc2V0SW50ZXJ2YWwocGlja1Bob3RvLDYwMDAwKTsKZnVuY3Rpb24gc2hyaW5rKGZpbGUpe3JldHVybiBuZXcgUHJvbWlzZSgob2ssbm8pPT57Y29uc3Qg',
'dT1VUkwuY3JlYXRlT2JqZWN0VVJMKGZpbGUpLGk9bmV3IEltYWdlKCk7aS5vbmxvYWQ9KCk9Pntjb25zdCBrPU1hdGgubWluKDEsMTkyMC9NYXRoLm1heChp',
'LndpZHRoLGkuaGVpZ2h0KSksYz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMnKTtjLndpZHRoPU1hdGgucm91bmQoaS53aWR0aCprKTtjLmhlaWdo',
'dD1NYXRoLnJvdW5kKGkuaGVpZ2h0KmspO2MuZ2V0Q29udGV4dCgnMmQnKS5kcmF3SW1hZ2UoaSwwLDAsYy53aWR0aCxjLmhlaWdodCk7VVJMLnJldm9rZU9i',
'amVjdFVSTCh1KTtjLnRvQmxvYihiPT5iP29rKGIpOm5vKCksJ2ltYWdlL2pwZWcnLC44Mil9O2kub25lcnJvcj0oKT0+e1VSTC5yZXZva2VPYmplY3RVUkwo',
'dSk7bm8oKX07aS5zcmM9dX0pfQovKiAtLS0tIHBhZ2VzIC0tLS0gKi8Kd2luZG93LkJCUD17bG9hZCwKICBwYWdlcyhhbGwpe2xldCBsPWFsbC5zbGljZSgp',
'O2lmKFAub3JkZXIubGVuZ3RoKWwuc29ydCgoYSxiKT0+e2NvbnN0IHg9UC5vcmRlci5pbmRleE9mKGFbMF0pLHk9UC5vcmRlci5pbmRleE9mKGJbMF0pO3Jl',
'dHVybih4PDA/OTk6eCktKHk8MD85OTp5KX0pO2w9bC5maWx0ZXIocD0+cFswXT09PSdzZXR0aW5ncyd8fCFQLmhpZGVQZy5pbmNsdWRlcyhwWzBdKSk7cmV0',
'dXJuIHdpbmRvdy5CQlU/QkJVLnBhZ2VzKGwpOmx9LAogIGh0bWwoKXtyZXR1cm4gJzxkaXYgY2xhc3M9ImNhcmQiIGlkPSJwcmVmcyIgc3R5bGU9Im1heC13',
'aWR0aDo4NjBweDttYXJnaW4tYm90dG9tOjE0cHgiPicraW5uZXIoKSsnPC9kaXY+J319Owp3aW5kb3cudG9nZ2xlU2t5PSgpPT57aWYoUC5iZz09PSdub25l',
'Jyl7UC5iZz1QLmJnUHJldnx8J3NjZW5lJ31lbHNle1AuYmdQcmV2PVAuYmc7UC5iZz0nbm9uZSd9YXBwbHlDc3MoKTtzYXZlKCk7cmVkcmF3KCl9OwpmdW5j',
'dGlvbiBwYWdlc0FsbCgpe3JldHVybiB3aW5kb3cuQkJIP0JCSC5wYWdlcygpOltdfQpmdW5jdGlvbiBpbm5lcigpewogIGNvbnN0IEI9KGEsdix0LGN1cik9',
'PmA8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biAke2N1cj09PXY/J29uJzonJ30iIGRhdGEtcGE9IiR7YX0iIGRhdGEtdj0iJHt2fSI+JHt0fTwv',
'YnV0dG9uPmA7CiAgY29uc3QgY29sPShrLHQpPT5gPGxhYmVsPiR7dH08aW5wdXQgdHlwZT0iY29sb3IiIGRhdGEtcD0iJHtrfSIgdmFsdWU9IiR7UFtrXX0i',
'PjwvbGFiZWw+YDsKICBjb25zdCBybmc9KGssdCxtbixteCx1KT0+YDxsYWJlbD4ke3R9OiA8YiBpZD0icHYtJHtrfSI+JHtQW2tdfSR7dX08L2I+PGlucHV0',
'IHR5cGU9InJhbmdlIiBkYXRhLXA9IiR7a30iIG1pbj0iJHttbn0iIG1heD0iJHtteH0iIHZhbHVlPSIke1Bba119Ij48L2xhYmVsPmA7CiAgY29uc3QgcGc9',
'cGFnZXNBbGwoKSxvcmQ9cGcuc2xpY2UoKS5zb3J0KChhLGIpPT57Y29uc3QgeD1QLm9yZGVyLmluZGV4T2YoYVswXSkseT1QLm9yZGVyLmluZGV4T2YoYlsw',
'XSk7cmV0dXJuKHg8MD85OTp4KS0oeTwwPzk5OnkpfSk7CiAgY29uc3QgaGFzUD1PYmplY3Qua2V5cyhwaG90b3MpLmxlbmd0aD4wOwogIHJldHVybiBgPGgy',
'Ptiq2K7YtdmK2LUg2KfZhNmI2KfYrNmH2Kk8L2gyPjxwIGNsYXNzPSJtdXQiPtij2Yog2KrYutmK2YrYsSDYqNmK2KrYt9io2YIg2YHZiNix2YvYpyDZiNio',
'2YrYqtit2YHYuCDZhdi5INil2LnYr9in2K/Yp9iq2YMuINin2YTYtdmI2LEg2KjYqtiq2K3Zgdi4INi52YTZiSDYp9mE2KzZh9in2LIg2K/ZhyDYqNizLjwv',
'cD4KPGgzPtin2YTZhdi42YfYsTwvaDM+PGRpdiBjbGFzcz0ic3ciPiR7QignbW9kZScsJ2F1dG8nLCfYqtmE2YLYp9im2YonLFAubW9kZSl9JHtCKCdtb2Rl',
'JywnbGlnaHQnLCfZgdin2KrYrScsUC5tb2RlKX0ke0IoJ21vZGUnLCdkYXJrJywn2K/Yp9mD2YYnLFAubW9kZSl9PHNwYW4gc3R5bGU9ImZsZXg6MSI+PC9z',
'cGFuPiR7QignZGVuc2UnLCcwJywn2YXYsdmK2K0nLFAuZGVuc2U/JzEnOicwJyl9JHtCKCdkZW5zZScsJzEnLCfZhdi22LrZiNi3JyxQLmRlbnNlPycxJzon',
'MCcpfTwvZGl2Pgo8ZGl2IGNsYXNzPSJzdyIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij4ke2NvbCgnYWNjJywn2YTZiNmGINin2YTYqtmF2YrZitiyINmI2KfZ',
'hNij2LLYsdin2LEnKX0ke2NvbCgndzEnLCfZhNmI2YYg2KfZhNmF2K7YstmGINin2YTYo9mI2YQnKX0ke2NvbCgndzInLCfZhNmI2YYg2KfZhNmF2K7YstmG',
'INin2YTYqtin2YbZiicpfSR7Y29sKCdyYWlsJywn2YTZiNmGINin2YTZgtin2YrZhdipINin2YTYrNin2YbYqNmK2KknKX08YnV0dG9uIHR5cGU9ImJ1dHRv',
'biIgY2xhc3M9ImJ0biIgZGF0YS1wYT0iY29sb3JzIj7Yp9mE2KPZhNmI2KfZhiDYp9mE2KPYtdmE2YrYqTwvYnV0dG9uPjwvZGl2Pgo8ZGl2IGNsYXNzPSJm',
'b3JtIiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPiR7cm5nKCdmb250Jywn2K3YrNmFINin2YTYrti3INmI2KfZhNi52YbYp9i12LEnLDgwLDEzMCwnJScpfSR7',
'cm5nKCdyYWRpdXMnLCfYp9iz2KrYr9in2LHYqSDYp9mE2LLZiNin2YrYpycsMCwyNiwncHgnKX08L2Rpdj4KPGgzPtin2YTYrtmE2YHZitipPC9oMz48ZGl2',
'IGNsYXNzPSJzdyI+JHtCKCdiZycsJ3NjZW5lJywn2LHYs9mFINmF2KrYrdix2YMgKNi02YXYsyDYqti02LHZgiDZiNiq2LrYsdioKScsUC5iZyl9JHtCKCdi',
'ZycsJ3Bob3RvJywn2LXZiNixINit2YLZitmC2YrYqScsUC5iZyl9JHtCKCdiZycsJ25vbmUnLCfYqNiv2YjZhiDYrtmE2YHZitipJyxQLmJnKX08L2Rpdj4K',
'PGRpdiBjbGFzcz0iZm9ybSIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij4ke3JuZygndmVpbCcsJ9iq2LrYt9mK2Kkg2KfZhNiu2YTZgdmK2KkgKNmE2YTZiNi2',
'2YjYrSknLDAsNzAsJyUnKX0ke3JuZygnY28nLCfYudiq2KfZhdipINin2YTZg9ix2YjYqicsNTUsMTAwLCclJyl9PC9kaXY+CjxwIGNsYXNzPSJtdXQiIHN0',
'eWxlPSJtYXJnaW46OHB4IDAgNHB4Ij7YtdmI2LEg2K3ZgtmK2YLZitipINmE2YXYrdi32KrZgzog2KfZhNi12YjYsSDYqNiq2KrYqNiv2YQg2YTZiNit2K/Z',
'h9inINit2LPYqCDYs9in2LnYqSDYp9mE2KzZh9in2LIuINmE2Ygg2LHZgdi52KrZiiDYtdmI2LHYqSDZiNin2K3Yr9ipINio2LMg2YfYqtmB2LbZhCDYq9in',
'2KjYqtipLiAke1AuYmc9PT0ncGhvdG8nJiYhaGFzUD8nPGIgc3R5bGU9ImNvbG9yOnZhcigtLWJhZCkiPtin2LHZgdi52Yog2LXZiNix2Kkg2YjYp9it2K/Y',
'qSDYudmE2Ykg2KfZhNij2YLZhCDYudi02KfZhiDYqti42YfYsS48L2I+JzonJ308L3A+CjxkaXYgY2xhc3M9InBoNCI+JHtTTE9UUy5tYXAoKFtrLHRdKT0+',
'YDxkaXY+PGI+JHt0fTwvYj4ke3Bob3Rvc1trXT9gPGltZyBzcmM9IiR7dXJsc1trXX0iIGFsdD0iIj5gOic8ZGl2IGNsYXNzPSJubyI+2YTYpyDYqtmI2KzY',
'ryDYtdmI2LHYqTwvZGl2Pid9PGxhYmVsIGNsYXNzPSJidG4iIHN0eWxlPSJ0ZXh0LWFsaWduOmNlbnRlciI+JHtwaG90b3Nba10/J9iq2LrZitmK2LEnOifY',
'sdmB2Lkg2LXZiNix2KknfTxpbnB1dCB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGRhdGEtc2xvdD0iJHtrfSIgaGlkZGVuPjwvbGFiZWw+JHtwaG90',
'b3Nba10/YDxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1wYT0iZGVscGgiIGRhdGEtdj0iJHtrfSI+2K3YsNmBPC9idXR0b24+',
'YDonJ308L2Rpdj5gKS5qb2luKCcnKX08L2Rpdj4KPGgzPtin2YTZgtin2YrZhdipINin2YTYrNin2YbYqNmK2Kk8L2gzPjx1bCBjbGFzcz0ibGlzdCBwZ2wi',
'PiR7b3JkLm1hcCgoW2ssdF0saSk9PmA8bGk+PGxhYmVsIGNsYXNzPSJjaGsiPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgZGF0YS1wZz0iJHtrfSIgJHtQLmhp',
'ZGVQZy5pbmNsdWRlcyhrKT8nJzonY2hlY2tlZCd9ICR7az09PSdzZXR0aW5ncyc/J2Rpc2FibGVkJzonJ30+ICR7dH08L2xhYmVsPjxzcGFuPjxidXR0b24g',
'dHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLXBhPSJ1cCIgZGF0YS12PSIke2t9IiAke2k/Jyc6J2Rpc2FibGVkJ30+4payPC9idXR0b24+IDxidXR0',
'b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLXBhPSJkbiIgZGF0YS12PSIke2t9IiAke2k8b3JkLmxlbmd0aC0xPycnOidkaXNhYmxlZCd9PuKW',
'vDwvYnV0dG9uPjwvc3Bhbj48L2xpPmApLmpvaW4oJycpfTwvdWw+CjxoMz7YudmG2KfYtdixINmE2YjYrdipINin2YTYqtit2YPZhTwvaDM+PGRpdiBjbGFz',
'cz0ic3ciPiR7V0lERy5tYXAoKFtrLHRdKT0+YDxsYWJlbCBjbGFzcz0iY2hrIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIGRhdGEtdz0iJHtrfSIgJHtQLmhp',
'ZGVXLmluY2x1ZGVzKGspPycnOidjaGVja2VkJ30+ICR7dH08L2xhYmVsPmApLmpvaW4oJycpfTwvZGl2Pgo8aDM+2KrYudiv2YrZhCDYo9mKINmD2YTZhdip',
'INmB2Yog2KfZhNio2LHZhtin2YXYrDwvaDM+PHAgY2xhc3M9Im11dCIgc3R5bGU9Im1hcmdpbjowIDAgNnB4Ij7Yp9i22LrYt9mKICLZiNi22Lkg2KrYudiv',
'2YrZhCDYp9mE2YbYtdmI2LUiINmI2KjYudiv2YrZhiDYp9i22LrYt9mKINi52YTZiSDYo9mKINmD2YTZhdipINij2Ygg2LnZhtmI2KfZhiDYo9mIINiy2LHY',
'p9ixINmI2LrZitmR2LHZitmHLiDYp9mE2KrYutmK2YrYsSDYqNmK2LjZh9ixINmB2Yog2KfZhNi02KfYtNipINmD2YTZh9inLjwvcD4KPGRpdiBjbGFzcz0i',
'c3ciPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIHByaSIgZGF0YS1wYT0iZWRpdCI+2YjYtti5INiq2LnYr9mK2YQg2KfZhNmG2LXZiNi1PC9i',
'dXR0b24+PC9kaXY+Cjx1bCBjbGFzcz0ibGlzdCIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij4ke09iamVjdC5lbnRyaWVzKFAudGV4dHMpLm1hcCgoW2ssdl0p',
'PT5gPGxpPjxzcGFuPjxiZGk+JHtlc2Moayl9PC9iZGk+IOKGkCA8Yj48YmRpPiR7ZXNjKHYpfTwvYmRpPjwvYj48L3NwYW4+PGJ1dHRvbiB0eXBlPSJidXR0',
'b24iIGNsYXNzPSJidG4gYmFkIiBkYXRhLXBhPSJkZWx0eHQiIGRhdGEtdj0iJHtlc2Moayl9Ij7Yp9iz2KrYsdis2KfYuTwvYnV0dG9uPjwvbGk+YCkuam9p',
'bignJyl8fCc8bGkgY2xhc3M9Im11dCI+2YTYpyDYqtmI2KzYryDYqti52K/ZitmE2KfYqiDYudmE2Ykg2KfZhNmG2LXZiNi1PC9saT4nfTwvdWw+CjxkaXYg',
'Y2xhc3M9InN3IiBzdHlsZT0ibWFyZ2luLXRvcDoxMnB4Ij48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBiYWQiIGRhdGEtcGE9InJlc2V0YWxs',
'Ij7Ypdi52KfYr9ipINi22KjYtyDZg9mEINin2YTYqtiu2LXZiti1PC9idXR0b24+PC9kaXY+YH0KZnVuY3Rpb24gcmVkcmF3KCl7Y29uc3QgZT1kb2N1bWVu',
'dC5nZXRFbGVtZW50QnlJZCgncHJlZnMnKTtpZihlKWUuaW5uZXJIVE1MPWlubmVyKCl9CmZ1bmN0aW9uIGNoYW5nZWRTdHJ1Y3QoKXthcHBseUNzcygpO3Nh',
'dmUoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5ldyBFdmVudCgnYmJwJykpfQpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZT0+e2NvbnN0',
'IHQ9ZS50YXJnZXQ7aWYoIXQuY2xvc2VzdD8uKCcjcHJlZnMnKXx8IXQuZGF0YXNldC5wKXJldHVybjtjb25zdCBrPXQuZGF0YXNldC5wO1Bba109dC50eXBl',
'PT09J3JhbmdlJz8rdC52YWx1ZTp0LnZhbHVlO2NvbnN0IG89ZG9jdW1lbnQuZ2V0RWxlbWVudEJ5SWQoJ3B2LScrayk7aWYobylvLnRleHRDb250ZW50PVBb',
'a10rKGs9PT0nZm9udCc/JyUnOms9PT0ncmFkaXVzJz8ncHgnOiclJyk7YXBwbHlDc3MoKTtzYXZlKCl9KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcign',
'Y2hhbmdlJyxhc3luYyBlPT57Y29uc3QgdD1lLnRhcmdldDtpZighdC5jbG9zZXN0Py4oJyNwcmVmcycpKXJldHVybjsKICBpZih0LmRhdGFzZXQucGcpe2Nv',
'bnN0IGs9dC5kYXRhc2V0LnBnO1AuaGlkZVBnPVAuaGlkZVBnLmZpbHRlcih4PT54IT09ayk7aWYoIXQuY2hlY2tlZClQLmhpZGVQZy5wdXNoKGspO2NoYW5n',
'ZWRTdHJ1Y3QoKTtyZXR1cm59CiAgaWYodC5kYXRhc2V0Lncpe2NvbnN0IGs9dC5kYXRhc2V0Lnc7UC5oaWRlVz1QLmhpZGVXLmZpbHRlcih4PT54IT09ayk7',
'aWYoIXQuY2hlY2tlZClQLmhpZGVXLnB1c2goayk7YXBwbHlDc3MoKTtzYXZlKCk7cmV0dXJufQogIGlmKHQuZGF0YXNldC5zbG90JiZ0LmZpbGVzWzBdKXtj',
'b25zdCBrPXQuZGF0YXNldC5zbG90O3RyeXtjb25zdCBiPWF3YWl0IHNocmluayh0LmZpbGVzWzBdKTthd2FpdCBpZGJPcCgncHV0JyxrLGIpO3Bob3Rvc1tr',
'XT1iO2lmKHVybHNba10pVVJMLnJldm9rZU9iamVjdFVSTCh1cmxzW2tdKTt1cmxzW2tdPVVSTC5jcmVhdGVPYmplY3RVUkwoYik7bW91bnRQaCgpO2lmKFAu',
'YmchPT0ncGhvdG8nKXtQLmJnPSdwaG90byc7c2F2ZSgpfWFwcGx5Q3NzKCk7cmVkcmF3KCl9Y2F0Y2goeCl7d2luZG93LkJCSD8udG9hc3QoJ9iq2LnYsNix',
'INit2YHYuCDYp9mE2LXZiNix2KnYjCDYrNix2ZHYqNmKINi12YjYsdipINiq2KfZhtmK2KknKX19fSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2Ns',
'aWNrJyxhc3luYyBlPT57CiAgaWYoZWRpdCYmIWUudGFyZ2V0LmNsb3Nlc3QoJy5iYnAtb3YsLmJicC1iYXInKSl7ZS5wcmV2ZW50RGVmYXVsdCgpO2Uuc3Rv',
'cFByb3BhZ2F0aW9uKCk7ZS5zdG9wSW1tZWRpYXRlUHJvcGFnYXRpb24oKTtyZXR1cm4gZWRpdEF0KGUuY2xpZW50WCxlLmNsaWVudFkpfQogIGNvbnN0IGI9',
'ZS50YXJnZXQuY2xvc2VzdD8uKCcjcHJlZnMgW2RhdGEtcGFdJyk7aWYoIWIpcmV0dXJuO2NvbnN0IGE9Yi5kYXRhc2V0LnBhLHY9Yi5kYXRhc2V0LnY7CiAg',
'aWYoYT09PSdtb2RlJyl7UC5tb2RlPXY7YXBwbHlDc3MoKTtzYXZlKCk7cmVkcmF3KCl9CiAgZWxzZSBpZihhPT09J2RlbnNlJyl7UC5kZW5zZT12PT09JzEn',
'O2FwcGx5Q3NzKCk7c2F2ZSgpO3JlZHJhdygpfQogIGVsc2UgaWYoYT09PSdiZycpe1AuYmc9djtpZih2IT09J25vbmUnKVAuYmdQcmV2PXY7YXBwbHlDc3Mo',
'KTtzYXZlKCk7cmVkcmF3KCl9CiAgZWxzZSBpZihhPT09J2NvbG9ycycpe09iamVjdC5hc3NpZ24oUCx7YWNjOkRFRi5hY2MsdzE6REVGLncxLHcyOkRFRi53',
'MixyYWlsOkRFRi5yYWlsfSk7YXBwbHlDc3MoKTtzYXZlKCk7cmVkcmF3KCl9CiAgZWxzZSBpZihhPT09J2RlbHBoJyl7dHJ5e2F3YWl0IGlkYk9wKCdkZWwn',
'LHYpfWNhdGNoKHgpe31kZWxldGUgcGhvdG9zW3ZdO2lmKHVybHNbdl0pe1VSTC5yZXZva2VPYmplY3RVUkwodXJsc1t2XSk7ZGVsZXRlIHVybHNbdl19bW91',
'bnRQaCgpO2FwcGx5Q3NzKCk7cmVkcmF3KCl9CiAgZWxzZSBpZihhPT09J3VwJ3x8YT09PSdkbicpe2NvbnN0IGlkcz1wYWdlc0FsbCgpLm1hcChwPT5wWzBd',
'KS5zb3J0KCh4LHkpPT57Y29uc3QgaT1QLm9yZGVyLmluZGV4T2YoeCksaj1QLm9yZGVyLmluZGV4T2YoeSk7cmV0dXJuKGk8MD85OTppKS0oajwwPzk5Omop',
'fSksaT1pZHMuaW5kZXhPZih2KSxqPWE9PT0ndXAnP2ktMTppKzE7aWYoaj49MCYmajxpZHMubGVuZ3RoKXtbaWRzW2ldLGlkc1tqXV09W2lkc1tqXSxpZHNb',
'aV1dO1Aub3JkZXI9aWRzO2NoYW5nZWRTdHJ1Y3QoKX19CiAgZWxzZSBpZihhPT09J2VkaXQnKXtzZXRFZGl0KHRydWUpfQogIGVsc2UgaWYoYT09PSdkZWx0',
'eHQnKXtkZWxldGUgUC50ZXh0c1t2XTtzYXZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQoJ2JicCcpKX0KICBlbHNlIGlmKGE9PT0ncmVz',
'ZXRhbGwnKXtpZighYi5kYXRhc2V0LmFybWVkKXtiLmRhdGFzZXQuYXJtZWQ9MTtiLnRleHRDb250ZW50PSfYp9i22LrYt9mKINiq2KfZhtmKINmE2YTYqtij',
'2YPZitivJztyZXR1cm59Y29uc3QgYmc9UC5iZztQPWNsZWFuKG51bGwpO2FwcGx5Q3NzKCk7c2F2ZSgpO2RvY3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2',
'ZW50KCdiYnAnKSl9Cn0sdHJ1ZSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2JicCcsKCk9PnNldFRpbWVvdXQoKCk9PntvdkFsbCgpO3JlZHJhdygp',
'fSwwKSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2JicC1zb2Z0JywoKT0+c2V0VGltZW91dCgoKT0+e292QWxsKCk7cmVkcmF3KCl9LDApKTsKLyog',
'LS0tLSBjbGljay10by1lZGl0IHRleHQgLS0tLSAqLwpmdW5jdGlvbiBzZXRFZGl0KG9uKXtlZGl0PW9uO2RvY3VtZW50LmJvZHkuY2xhc3NMaXN0LnRvZ2ds',
'ZSgnYmJwLWVkaXQnLG9uKTtkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcuYmJwLWJhcicpPy5yZW1vdmUoKTsKICBpZihvbil7Y29uc3QgZD1kb2N1bWVudC5j',
'cmVhdGVFbGVtZW50KCdkaXYnKTtkLmNsYXNzTmFtZT0nYmJwLWJhcic7ZC5pbm5lckhUTUw9JzxzcGFuPtmI2LbYuSDYp9mE2KrYudiv2YrZhDog2KfYtti6',
'2LfZiiDYudmE2Ykg2KPZiiDZhti1INmE2KrYutmK2YrYsdmHPC9zcGFuPjxidXR0b24gY2xhc3M9ImJ0biIgdHlwZT0iYnV0dG9uIj7YpdmG2YfYp9ihPC9i',
'dXR0b24+JztkLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpLm9uY2xpY2s9ZT0+e2Uuc3RvcFByb3BhZ2F0aW9uKCk7c2V0RWRpdChmYWxzZSk7cmVkcmF3KCl9',
'O2RvY3VtZW50LmJvZHkuYXBwZW5kQ2hpbGQoZCl9fQpmdW5jdGlvbiB0ZXh0QXQoeCx5KXtsZXQgbj1udWxsLG89MDtpZihkb2N1bWVudC5jYXJldFBvc2l0',
'aW9uRnJvbVBvaW50KXtjb25zdCBwPWRvY3VtZW50LmNhcmV0UG9zaXRpb25Gcm9tUG9pbnQoeCx5KTtpZihwKXtuPXAub2Zmc2V0Tm9kZTtvPXAub2Zmc2V0',
'fX1lbHNlIGlmKGRvY3VtZW50LmNhcmV0UmFuZ2VGcm9tUG9pbnQpe2NvbnN0IHI9ZG9jdW1lbnQuY2FyZXRSYW5nZUZyb21Qb2ludCh4LHkpO2lmKHIpe249',
'ci5zdGFydENvbnRhaW5lcjtvPXIuc3RhcnRPZmZzZXR9fQogIGlmKG4mJm4ubm9kZVR5cGU9PT0zJiZuLm5vZGVWYWx1ZS50cmltKCkpe2NvbnN0IHI9ZG9j',
'dW1lbnQuY3JlYXRlUmFuZ2UoKTtyLnNlbGVjdE5vZGVDb250ZW50cyhuKTtjb25zdCBycz1bLi4uci5nZXRDbGllbnRSZWN0cygpXTtpZihycy5zb21lKHE9',
'Png+PXEubGVmdC00JiZ4PD1xLnJpZ2h0KzQmJnk+PXEudG9wLTQmJnk8PXEuYm90dG9tKzQpKXJldHVybiBufQogIGxldCBlbD1kb2N1bWVudC5lbGVtZW50',
'RnJvbVBvaW50KHgseSk7Zm9yKGxldCBrPTA7ZWwmJms8NCYmZWwhPT1kb2N1bWVudC5ib2R5O2srKyxlbD1lbC5wYXJlbnRFbGVtZW50KXtjb25zdCB3PWRv',
'Y3VtZW50LmNyZWF0ZVRyZWVXYWxrZXIoZWwsTm9kZUZpbHRlci5TSE9XX1RFWFQpO2xldCBtO3doaWxlKG09dy5uZXh0Tm9kZSgpKWlmKG0ubm9kZVZhbHVl',
'LnRyaW0oKSYmIXNraXAobSkpcmV0dXJuIG19cmV0dXJuIG51bGx9CmZ1bmN0aW9uIGVkaXRBdCh4LHkpe2NvbnN0IG49dGV4dEF0KHgseSk7aWYoIW58fHNr',
'aXAobikpcmV0dXJuIHdpbmRvdy5CQkg/LnRvYXN0KCfZhdmB2YrYtCDZhti1INmH2YbYpycpO2NvbnN0IGN1cj1uLm5vZGVWYWx1ZS50cmltKCk7CiAgaWYo',
'L15bXGRccy4sOiUvK1wt4oCTwrcoKV0rJC8udGVzdChjdXIpKXJldHVybiB3aW5kb3cuQkJIPy50b2FzdCgn2KfZhNij2LHZgtin2YUg2KzYp9mK2Kkg2YXZ',
'hiDYp9mE2KjZitin2YbYp9iqINmI2YXYtCDYqNiq2KrYutmK2LEg2YXZhiDZh9mG2KcnKTsKICBjb25zdCBvcmlnPU9iamVjdC5rZXlzKFAudGV4dHMpLmZp',
'bmQoaz0+UC50ZXh0c1trXT09PWN1cil8fGN1cjsKICBjb25zdCBvPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2RpdicpO28uY2xhc3NOYW1lPSdiYnAtb3Yn',
'O28uaW5uZXJIVE1MPSc8Zm9ybT48Yj7Yqti52K/ZitmEINin2YTZhti1PC9iPjxzcGFuIGNsYXNzPSJtdXQiPtin2YTYo9i12YTZijogPGJkaT48L2JkaT48',
'L3NwYW4+PGlucHV0IG5hbWU9InYiIG1heGxlbmd0aD0iMjAwIiByZXF1aXJlZD48ZGl2IGNsYXNzPSJyb3ciPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtit',
'2YHYuDwvYnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWM9IjEiPtil2YTYutin2KE8L2J1dHRvbj48YnV0dG9uIHR5cGU9',
'ImJ1dHRvbiIgY2xhc3M9ImJ0biBiYWQiIGRhdGEtcj0iMSI+2KfYs9iq2LHYrNin2Lkg2KfZhNij2LXZhNmKPC9idXR0b24+PC9kaXY+PC9mb3JtPic7CiAg',
'by5xdWVyeVNlbGVjdG9yKCdiZGknKS50ZXh0Q29udGVudD1vcmlnO2NvbnN0IGY9by5xdWVyeVNlbGVjdG9yKCdmb3JtJyk7Zi52LnZhbHVlPWN1cjtkb2N1',
'bWVudC5ib2R5LmFwcGVuZENoaWxkKG8pO2Yudi5mb2N1cygpO2Yudi5zZWxlY3QoKTsKICBvLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldj0+e2V2LnN0',
'b3BQcm9wYWdhdGlvbigpO2lmKGV2LnRhcmdldD09PW98fGV2LnRhcmdldC5kYXRhc2V0LmMpby5yZW1vdmUoKTtlbHNlIGlmKGV2LnRhcmdldC5kYXRhc2V0',
'LnIpe2RlbGV0ZSBQLnRleHRzW29yaWddO28ucmVtb3ZlKCk7c2F2ZSgpO2RvY3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAnKSl9fSk7CiAg',
'Zi5vbnN1Ym1pdD1ldj0+e2V2LnByZXZlbnREZWZhdWx0KCk7Y29uc3Qgdj1mLnYudmFsdWUudHJpbSgpO2lmKHYmJnYhPT1vcmlnKVAudGV4dHNbb3JpZ109',
'djtlbHNlIGRlbGV0ZSBQLnRleHRzW29yaWddO28ucmVtb3ZlKCk7c2F2ZSgpO2RvY3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAnKSl9fQov',
'KiAtLS0tIGluaXQgLS0tLSAqLwp0cnl7UD1jbGVhbihKU09OLnBhcnNlKGxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi1wcmVmcycpfHwnbnVsbCcpKX1jYXRj',
'aChlKXt9CmFwcGx5Q3NzKCk7bG9hZFBob3RvcygpO2xvYWQoKTtzZXRUaW1lb3V0KG92QWxsLDApOwp9KSgpOwo8L3NjcmlwdD4KPHNjcmlwdD4KLyogPT09',
'PT0gdXNlcnMsIHJvbGVzIGFuZCBQSU4gbG9naW4gPT09PT0gKi8KKGZ1bmN0aW9uKCl7CmNvbnN0ICQ9KHMscj1kb2N1bWVudCk9PnIucXVlcnlTZWxlY3Rv',
'cihzKTsKY29uc3QgZXNjPXY9PlN0cmluZyh2Pz8nJykucmVwbGFjZSgvWyY8PiInXS9nLGM9Pih7JyYnOicmYW1wOycsJzwnOicmbHQ7JywnPic6JyZndDsn',
'LCciJzonJnF1b3Q7JywiJyI6JyYjMzk7J31bY10pKTsKY29uc3QgUk9MRVM9e2FkbWluOifZhdiv2YrYsScsa2VlcGVyOifYo9mF2YrZhiDZhdiu2LLZhics',
'dmlld2VyOifZhdi02KfZh9iv2Kkg2YHZgti3J307CmNvbnN0IFZJRVdfUEc9WydkYXNoJywnaXRlbXMnLCdzdG9jaycsJ2JhbCcsJ2xvZycsJ3JlcCcsJ3Rj',
'YXQnLCdsYWJlbHMnLCdwcmludCddOwpmdW5jdGlvbiBsZWdhY3lTaGEyNTYoc3RyKXtjb25zdCBLPVsweDQyOGEyZjk4LDB4NzEzNzQ0OTEsMHhiNWMwZmJj',
'ZiwweGU5YjVkYmE1LDB4Mzk1NmMyNWIsMHg1OWYxMTFmMSwweDkyM2Y4MmE0LDB4YWIxYzVlZDUsMHhkODA3YWE5OCwweDEyODM1YjAxLDB4MjQzMTg1YmUs',
'MHg1NTBjN2RjMywweDcyYmU1ZDc0LDB4ODBkZWIxZmUsMHg5YmRjMDZhNywweGMxOWJmMTc0LDB4ZTQ5YjY5YzEsMHhlZmJlNDc4NiwweDBmYzE5ZGM2LDB4',
'MjQwY2ExY2MsMHgyZGU5MmM2ZiwweDRhNzQ4NGFhLDB4NWNiMGE5ZGMsMHg3NmY5ODhkYSwweDk4M2U1MTUyLDB4YTgzMWM2NmQsMHhiMDAzMjdjOCwweGJm',
'NTk3ZmM3LDB4YzZlMDBiZjMsMHhkNWE3OTE0NywweDA2Y2E2MzUxLDB4MTQyOTI5NjcsMHgyN2I3MGE4NSwweDJlMWIyMTM4LDB4NGQyYzZkZmMsMHg1MzM4',
'MGQxMywweDY1MGE3MzU0LDB4NzY2YTBhYmIsMHg4MWMyYzkyZSwweDkyNzIyYzg1LDB4YTJiZmU4YTEsMHhhODFhNjY0YiwweGMyNGI4YjcwLDB4Yzc2YzUx',
'YTMsMHhkMTkyZTgxOSwweGQ2OTkwNjI0LDB4ZjQwZTM1ODUsMHgxMDZhYTA3MCwweDE5YTRjMTE2LDB4MWUzNzZjMDgsMHgyNzQ4Nzc0YywweDM0YjBiY2I1',
'LDB4MzkxYzBjYjMsMHg0ZWQ4YWE0YSwweDViOWNjYTRmLDB4NjgyZTZmZjMsMHg3NDhmODJlZSwweDc4YTU2MzZmLDB4ODRjODc4MTQsMHg4Y2M3MDIwOCww',
'eDkwYmVmZmZhLDB4YTQ1MDZjZWIsMHhiZWY5YTNmNywweGM2NzE3OGYyXTsKICBjb25zdCBiPVsuLi5uZXcgVGV4dEVuY29kZXIoKS5lbmNvZGUoc3RyKV0s',
'bD1iLmxlbmd0aCo4O2IucHVzaCgweDgwKTt3aGlsZShiLmxlbmd0aCU2NCE9PTU2KWIucHVzaCgwKTtmb3IobGV0IGk9NztpPj0wO2ktLSliLnB1c2goaT4z',
'PzA6KGw+Pj4oaSo4KSkmMjU1KTsKICBsZXQgaD1bMHg2YTA5ZTY2NywweGJiNjdhZTg1LDB4M2M2ZWYzNzIsMHhhNTRmZjUzYSwweDUxMGU1MjdmLDB4OWIw',
'NTY4OGMsMHgxZjgzZDlhYiwweDViZTBjZDE5XTtjb25zdCByPSh4LG4pPT4oeD4+Pm4pfCh4PDwoMzItbikpOwogIGZvcihsZXQgbz0wO288Yi5sZW5ndGg7',
'bys9NjQpe2NvbnN0IHc9W107Zm9yKGxldCBpPTA7aTwxNjtpKyspd1tpXT0oYltvKzQqaV08PDI0KXwoYltvKzQqaSsxXTw8MTYpfChiW28rNCppKzJdPDw4',
'KXxiW28rNCppKzNdOwogICAgZm9yKGxldCBpPTE2O2k8NjQ7aSsrKXtjb25zdCBzMD1yKHdbaS0xNV0sNylecih3W2ktMTVdLDE4KV4od1tpLTE1XT4+PjMp',
'LHMxPXIod1tpLTJdLDE3KV5yKHdbaS0yXSwxOSleKHdbaS0yXT4+PjEwKTt3W2ldPSh3W2ktMTZdK3MwK3dbaS03XStzMSl8MH0KICAgIGxldFthLGMsZCxl',
'LGYsZyxoaCxqXT1oO2ZvcihsZXQgaT0wO2k8NjQ7aSsrKXtjb25zdCBTMT1yKGUsNilecihlLDExKV5yKGUsMjUpLGNoPShlJmYpXih+ZSZnKSx0MT0oaitT',
'MStjaCtLW2ldK3dbaV0pfDAsUzA9cihhLDIpXnIoYSwxMylecihhLDIyKSxtaj0oYSZjKV4oYSZkKV4oYyZkKSx0Mj0oUzArbWopfDA7aj1oaDtoaD1nO2c9',
'ZjtmPWU7ZT0oZCt0MSl8MDtkPWM7Yz1hO2E9KHQxK3QyKXwwfQogICAgaD1baFswXSthfDAsaFsxXStjfDAsaFsyXStkfDAsaFszXStlfDAsaFs0XStmfDAs',
'aFs1XStnfDAsaFs2XStoaHwwLGhbN10ranwwXX0KICByZXR1cm4gaC5tYXAoeD0+KHg+Pj4wKS50b1N0cmluZygxNikucGFkU3RhcnQoOCwnMCcpKS5qb2lu',
'KCcnKX0KZnVuY3Rpb24gc2hhMjU2KHN0cil7Y29uc3QgSz1bMHg0MjhhMmY5OCwweDcxMzc0NDkxLDB4YjVjMGZiY2YsMHhlOWI1ZGJhNSwweDM5NTZjMjVi',
'LDB4NTlmMTExZjEsMHg5MjNmODJhNCwweGFiMWM1ZWQ1LDB4ZDgwN2FhOTgsMHgxMjgzNWIwMSwweDI0MzE4NWJlLDB4NTUwYzdkYzMsMHg3MmJlNWQ3NCww',
'eDgwZGViMWZlLDB4OWJkYzA2YTcsMHhjMTliZjE3NCwweGU0OWI2OWMxLDB4ZWZiZTQ3ODYsMHgwZmMxOWRjNiwweDI0MGNhMWNjLDB4MmRlOTJjNmYsMHg0',
'YTc0ODRhYSwweDVjYjBhOWRjLDB4NzZmOTg4ZGEsMHg5ODNlNTE1MiwweGE4MzFjNjZkLDB4YjAwMzI3YzgsMHhiZjU5N2ZjNywweGM2ZTAwYmYzLDB4ZDVh',
'NzkxNDcsMHgwNmNhNjM1MSwweDE0MjkyOTY3LDB4MjdiNzBhODUsMHgyZTFiMjEzOCwweDRkMmM2ZGZjLDB4NTMzODBkMTMsMHg2NTBhNzM1NCwweDc2NmEw',
'YWJiLDB4ODFjMmM5MmUsMHg5MjcyMmM4NSwweGEyYmZlOGExLDB4YTgxYTY2NGIsMHhjMjRiOGI3MCwweGM3NmM1MWEzLDB4ZDE5MmU4MTksMHhkNjk5MDYy',
'NCwweGY0MGUzNTg1LDB4MTA2YWEwNzAsMHgxOWE0YzExNiwweDFlMzc2YzA4LDB4Mjc0ODc3NGMsMHgzNGIwYmNiNSwweDM5MWMwY2IzLDB4NGVkOGFhNGEs',
'MHg1YjljY2E0ZiwweDY4MmU2ZmYzLDB4NzQ4ZjgyZWUsMHg3OGE1NjM2ZiwweDg0Yzg3ODE0LDB4OGNjNzAyMDgsMHg5MGJlZmZmYSwweGE0NTA2Y2ViLDB4',
'YmVmOWEzZjcsMHhjNjcxNzhmMl07CiAgY29uc3QgYj1bLi4ubmV3IFRleHRFbmNvZGVyKCkuZW5jb2RlKHN0cildLGw9Yi5sZW5ndGgqODtiLnB1c2goMHg4',
'MCk7d2hpbGUoYi5sZW5ndGglNjQhPT01NiliLnB1c2goMCk7Zm9yKGxldCBpPTc7aT49MDtpLS0pYi5wdXNoKGk+Mz8wOihsPj4+KGkqOCkpJjI1NSk7CiAg',
'bGV0IGg9WzB4NmEwOWU2NjcsMHhiYjY3YWU4NSwweDNjNmVmMzcyLDB4YTU0ZmY1M2EsMHg1MTBlNTI3ZiwweDliMDU2ODhjLDB4MWY4M2Q5YWIsMHg1YmUw',
'Y2QxOV07Y29uc3Qgcj0oeCxuKT0+KHg+Pj5uKXwoeDw8KDMyLW4pKTsKICBmb3IobGV0IG89MDtvPGIubGVuZ3RoO28rPTY0KXtjb25zdCB3PVtdO2Zvcihs',
'ZXQgaT0wO2k8MTY7aSsrKXdbaV09KGJbbys0KmldPDwyNCl8KGJbbys0KmkrMV08PDE2KXwoYltvKzQqaSsyXTw8OCl8YltvKzQqaSszXTsKICAgIGZvcihs',
'ZXQgaT0xNjtpPDY0O2krKyl7Y29uc3QgczA9cih3W2ktMTVdLDcpXnIod1tpLTE1XSwxOCleKHdbaS0xNV0+Pj4zKSxzMT1yKHdbaS0yXSwxNylecih3W2kt',
'Ml0sMTkpXih3W2ktMl0+Pj4xMCk7d1tpXT0od1tpLTE2XStzMCt3W2ktN10rczEpfDB9CiAgICBsZXRbYSxiYixjLGQsZSxmLGcsaGhdPWg7Zm9yKGxldCBp',
'PTA7aTw2NDtpKyspe2NvbnN0IFMxPXIoZSw2KV5yKGUsMTEpXnIoZSwyNSksY2g9KGUmZileKH5lJmcpLHQxPShoaCtTMStjaCtLW2ldK3dbaV0pfDAsUzA9',
'cihhLDIpXnIoYSwxMylecihhLDIyKSxtaj0oYSZiYileKGEmYyleKGJiJmMpLHQyPShTMCttail8MDtoaD1nO2c9ZjtmPWU7ZT0oZCt0MSl8MDtkPWM7Yz1i',
'YjtiYj1hO2E9KHQxK3QyKXwwfQogICAgaD1baFswXSthfDAsaFsxXStiYnwwLGhbMl0rY3wwLGhbM10rZHwwLGhbNF0rZXwwLGhbNV0rZnwwLGhbNl0rZ3ww',
'LGhbN10raGh8MF19CiAgcmV0dXJuIGgubWFwKHg9Pih4Pj4+MCkudG9TdHJpbmcoMTYpLnBhZFN0YXJ0KDgsJzAnKSkuam9pbignJyl9CmNvbnN0IGhhc2hQ',
'aW49KHBpbixzYWx0KT0+e2xldCBoPXNoYTI1NihzYWx0Kyc6JytwaW4pO2ZvcihsZXQgaT0wO2k8MzAwMDtpKyspaD1zaGEyNTYoaCtzYWx0K3Bpbik7cmV0',
'dXJuIGh9Owpjb25zdCBwaW5NYXRjaGVzPShwaW4sdSk9PntwaW49bm9ybVBpbihwaW4pO3JldHVybiBoYXNoUGluKHBpbix1LnNhbHQpPT09dS5ofHxsZWdh',
'Y3lIYXNoUGluKHBpbix1LnNhbHQpPT09dS5ofTsKY29uc3QgbGVnYWN5SGFzaFBpbj0ocGluLHNhbHQpPT57bGV0IGg9bGVnYWN5U2hhMjU2KHNhbHQrJzon',
'K3Bpbik7Zm9yKGxldCBpPTA7aTwzMDAwO2krKyloPWxlZ2FjeVNoYTI1NihoK3NhbHQrcGluKTtyZXR1cm4gaH07CmNvbnN0IG5vcm1QaW49cD0+U3RyaW5n',
'KHA/PycnKS5yZXBsYWNlKC9b2aAt2anbsC3buV0vZyxkPT5TdHJpbmcoZC5jaGFyQ29kZUF0KDApPjE3NzU/ZC5jaGFyQ29kZUF0KDApLTE3NzY6ZC5jaGFy',
'Q29kZUF0KDApLTE2MzIpKTsKY29uc3Qgcm5kPSgpPT5bLi4uY3J5cHRvLmdldFJhbmRvbVZhbHVlcyhuZXcgVWludDhBcnJheSg4KSldLm1hcCh4PT54LnRv',
'U3RyaW5nKDE2KS5wYWRTdGFydCgyLCcwJykpLmpvaW4oJycpOwpsZXQgVT1bXSxrbm93bj1mYWxzZSxtZT1udWxsLGZhaWxzPTAsbG9ja1VudGlsPTA7CmNv',
'bnN0IHBhcnNlPXM9Pnt0cnl7Y29uc3QgYT1KU09OLnBhcnNlKHN8fCdbXScpO3JldHVybiBBcnJheS5pc0FycmF5KGEpP2EuZmlsdGVyKHU9PnUmJnUuaWQm',
'JnUubmFtZSYmUk9MRVNbdS5yb2xlXSYmdS5oJiZ1LnNhbHQpLm1hcCh1PT4oe2lkOlN0cmluZyh1LmlkKSxuYW1lOlN0cmluZyh1Lm5hbWUpLnNsaWNlKDAs',
'NjApLHJvbGU6dS5yb2xlLHNhbHQ6U3RyaW5nKHUuc2FsdCksaDpTdHJpbmcodS5oKX0pKTpbXX1jYXRjaChlKXtyZXR1cm5bXX19OwpmdW5jdGlvbiBzZXNz',
'aW9uKCl7dHJ5e2NvbnN0IHM9c2Vzc2lvblN0b3JhZ2UuZ2V0SXRlbSgnYmItc2VzcycpO2lmKHMpcmV0dXJuIHM7Y29uc3Qgcj1KU09OLnBhcnNlKGxvY2Fs',
'U3RvcmFnZS5nZXRJdGVtKCdiYi1yZW0nKXx8J251bGwnKTtpZihyJiZyLmV4cD5EYXRlLm5vdygpKXJldHVybiByLmlkfWNhdGNoKGUpe31yZXR1cm4gbnVs',
'bH0KZnVuY3Rpb24gY2hlY2tTZXNzaW9uKCl7Y29uc3QgaWQ9c2Vzc2lvbigpO21lPVUuZmluZCh1PT51LmlkPT09aWQpfHxudWxsO2lmKCFtZSYmaWQpe3Ry',
'eXtzZXNzaW9uU3RvcmFnZS5yZW1vdmVJdGVtKCdiYi1zZXNzJyk7bG9jYWxTdG9yYWdlLnJlbW92ZUl0ZW0oJ2JiLXJlbScpfWNhdGNoKGUpe319fQpsZXQg',
'bGFzdFNpZz0nJyx3YXNLbm93bj1mYWxzZTsKY29uc3Qgc2lnT2Y9KCk9PlUubWFwKHU9PnUuaWQrdS5yb2xlK3UuaCkuam9pbignLCcpKyd8JysobWU/bWUu',
'aWQrbWUucm9sZTonJyk7CmZ1bmN0aW9uIGxvYWQoKXtVPXBhcnNlKHdpbmRvdy5fX3VzZXJzKTtrbm93bj10cnVlO2NoZWNrU2Vzc2lvbigpO2NvbnN0IHNn',
'PXNpZ09mKCksY2g9c2chPT1sYXN0U2lnfHwhd2FzS25vd247bGFzdFNpZz1zZzt3YXNLbm93bj10cnVlO2lmKGNofHwhZ2F0ZUVsKWdhdGUoKTtpZihjaCYm',
'KFUubGVuZ3RofHxtZSkpZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQoJ2JicCcpKX0KY29uc3QgbmVlZD0oKT0+VS5sZW5ndGg+MDsKY29uc3Qg',
'cm9sZT0oKT0+bWU/bWUucm9sZToobmVlZCgpPydub25lJzonYWRtaW4nKTsKY29uc3QgQj17bG9hZCwKICBjYW4oYSl7aWYoIW5lZWQoKSlyZXR1cm4gdHJ1',
'ZTtpZihhPT09J2FkbWluJylyZXR1cm4gcm9sZSgpPT09J2FkbWluJztyZXR1cm4gcm9sZSgpPT09J2FkbWluJ3x8cm9sZSgpPT09J2tlZXBlcid9LAogIHBh',
'Z2Uoayl7Y29uc3Qgcj1yb2xlKCk7aWYocj09PSdhZG1pbid8fHI9PT0nbm9uZScmJmZhbHNlKXJldHVybiB0cnVlO2lmKCFuZWVkKCkpcmV0dXJuIHRydWU7',
'aWYocj09PSdrZWVwZXInKXJldHVybiBrIT09J3NldHRpbmdzJztpZihyPT09J3ZpZXdlcicpcmV0dXJuIFZJRVdfUEcuaW5jbHVkZXMoayk7cmV0dXJuIGZh',
'bHNlfSwKICBwYWdlcyhsKXtyZXR1cm4gbmVlZCgpP2wuZmlsdGVyKHA9PkIucGFnZShwWzBdKSk6bH0sCiAgdXNlcjooKT0+bWUsCiAgc2VsZlBpbihzKXtp',
'ZighbWUpcmV0dXJuIGZhbHNlO2xldCBuO3RyeXtuPUpTT04ucGFyc2Uoc3x8J1tdJyl9Y2F0Y2goZSl7cmV0dXJuIGZhbHNlfWlmKCFBcnJheS5pc0FycmF5',
'KG4pfHxuLmxlbmd0aCE9PVUubGVuZ3RoKXJldHVybiBmYWxzZTtyZXR1cm4gVS5ldmVyeSh1PT57Y29uc3QgeD1uLmZpbmQoeT0+eSYmeS5pZD09PXUuaWQp',
'O3JldHVybiB4JiZ4Lm5hbWU9PT11Lm5hbWUmJngucm9sZT09PXUucm9sZSYmKHUuaWQ9PT1tZS5pZHx8KHguaD09PXUuaCYmeC5zYWx0PT09dS5zYWx0KSl9',
'KX0sCiAgbmF2SHRtbCgpe3JldHVybiBuZWVkKCkmJm1lP2A8YnV0dG9uIGRhdGEtbWU9IjEiPjxzdmcgdmlld0JveD0iMCAwIDI0IDI0Ij48Y2lyY2xlIGN4',
'PSIxMiIgY3k9IjgiIHI9IjQiLz48cGF0aCBkPSJNNCAyMWMwLTQgNC02IDgtNnM4IDIgOCA2Ii8+PC9zdmc+JHtlc2MobWUubmFtZSl9IMK3ICR7Uk9MRVNb',
'bWUucm9sZV19PC9idXR0b24+YDonJ30sCiAgaHRtbCgpe3JldHVybiByb2xlKCk9PT0nYWRtaW4nPyc8ZGl2IGNsYXNzPSJjYXJkIiBpZD0idXNlcnMiIHN0',
'eWxlPSJtYXgtd2lkdGg6ODYwcHg7bWFyZ2luLWJvdHRvbToxNHB4Ij4nK2lubmVyKCkrJzwvZGl2Pic6Jyd9LAogIG1lOm9wZW5NZX07CndpbmRvdy5CQlU9',
'QjsKLyogLS0tLSBnYXRlIC0tLS0gKi8KbGV0IGdhdGVFbD1udWxsOwpjb25zdCBmb3JjZT0oKT0+d2luZG93LkJCX0ZPUkNFX0xPR0lOPT09dHJ1ZTsKZnVu',
'Y3Rpb24gZ2F0ZSgpe2NvbnN0IHNob3c9IWtub3dufHwoKG5lZWQoKXx8Zm9yY2UoKSkmJiFtZSk7aWYoIXNob3cpe2dhdGVFbD8ucmVtb3ZlKCk7Z2F0ZUVs',
'PW51bGw7cmV0dXJufQogIGlmKCFnYXRlRWwpe2dhdGVFbD1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdkaXYnKTtnYXRlRWwuY2xhc3NOYW1lPSdiYnUtZ2F0',
'ZSc7ZG9jdW1lbnQuYm9keS5hcHBlbmRDaGlsZChnYXRlRWwpfQogIGlmKCFrbm93bil7Z2F0ZUVsLmlubmVySFRNTD0nPGRpdiBjbGFzcz0iYmJ1LWJveCI+',
'PGI+2KzYp9ix2Yog2KfZhNiq2K3ZhdmK2YTigKY8L2I+PGRpdiBjbGFzcz0ibXV0IiBpZD0iYmJ1U2xvdyIgaGlkZGVuPtmE2Ygg2KfZhNiq2K3ZhdmK2YQg',
'2LfZiNmR2YTYjCDYp9iq2KPZg9iv2Yog2YXZhiDYp9mE2YbYqiDZiNij2LnZitiv2Yog2YHYqtitINin2YTYtdmB2K3YqS48L2Rpdj48L2Rpdj4nO3NldFRp',
'bWVvdXQoKCk9Pntjb25zdCBzPSQoJyNiYnVTbG93Jyk7aWYocylzLmhpZGRlbj1mYWxzZX0sMTIwMDApO3JldHVybn0KICBpZighbmVlZCgpKXtnYXRlRWwu',
'aW5uZXJIVE1MPSc8Zm9ybSBjbGFzcz0iYmJ1LWJveCI+PGgyIHN0eWxlPSJtYXJnaW46MCI+2KXZhti02KfYoSDYrdiz2KfYqCDYp9mE2YXYr9mK2LE8L2gy',
'PjxkaXYgY2xhc3M9Im11dCI+2KPZiNmEINmF2LHYqTog2KfYudmF2YTZiiDYrdiz2KfYqCDYp9mE2YXYr9mK2LEg2KfZhNix2KbZitiz2YouINio2LnYr9mH',
'INij2Yog2K3YryDZitmB2KrYrSDYp9mE2KjYsdmG2KfZhdisINmE2KfYstmFINmK2LPYrNmR2YQg2K/YrtmI2YQuPC9kaXY+PGxhYmVsPtin2LPZhdmDPGlu',
'cHV0IG5hbWU9Im4iIG1heGxlbmd0aD0iNjAiIHJlcXVpcmVkPjwvbGFiZWw+PGxhYmVsPtin2YTYsdmC2YUg2KfZhNiz2LHZiiAoNCDigJMgMTIg2LHZgtmF',
'KTxpbnB1dCBuYW1lPSJwIiB0eXBlPSJwYXNzd29yZCIgaW5wdXRtb2RlPSJudW1lcmljIiByZXF1aXJlZD48L2xhYmVsPjxsYWJlbD7Yqtij2YPZitivINin',
'2YTYsdmC2YUg2KfZhNiz2LHZijxpbnB1dCBuYW1lPSJwMiIgdHlwZT0icGFzc3dvcmQiIGlucHV0bW9kZT0ibnVtZXJpYyIgcmVxdWlyZWQ+PC9sYWJlbD48',
'ZGl2IGlkPSJiYnVFcnIiIHN0eWxlPSJjb2xvcjp2YXIoLS1iYWQpO2ZvbnQtd2VpZ2h0OjcwMDttaW4taGVpZ2h0OjEuNGVtIj48L2Rpdj48YnV0dG9uIGNs',
'YXNzPSJidG4gcHJpIj7YpdmG2LTYp9ihINin2YTYrdiz2KfYqCDZiNin2YTYr9iu2YjZhDwvYnV0dG9uPjwvZm9ybT4nOwogICAgY29uc3QgZj1nYXRlRWwu',
'cXVlcnlTZWxlY3RvcignZm9ybScpLGVycj1nYXRlRWwucXVlcnlTZWxlY3RvcignI2JidUVycicpO2Yubi5mb2N1cygpOwogICAgZi5vbnN1Ym1pdD1hc3lu',
'YyBlPT57ZS5wcmV2ZW50RGVmYXVsdCgpO2Vyci50ZXh0Q29udGVudD0nJztjb25zdCBuPWYubi52YWx1ZS50cmltKCkscD1ub3JtUGluKGYucC52YWx1ZSk7',
'aWYoIW4pcmV0dXJuIGVyci50ZXh0Q29udGVudD0n2KfZg9iq2KjZiiDYp9mE2KfYs9mFJztpZighb2tQaW4ocCkpcmV0dXJuIGVyci50ZXh0Q29udGVudD0n',
'2KfZhNix2YLZhSDYp9mE2LPYsdmKINmE2KfYstmFINmK2YPZiNmGINmF2YYgNCDYpdmE2YkgMTIg2LHZgtmFJztpZihwIT09bm9ybVBpbihmLnAyLnZhbHVl',
'KSlyZXR1cm4gZXJyLnRleHRDb250ZW50PSfYqtij2YPZitivINin2YTYsdmC2YUg2KfZhNiz2LHZiiDZhdi0INmF2LfYp9io2YInOwogICAgICBjb25zdCBz',
'YWx0PXJuZCgpLHU9e2lkOid1JytybmQoKSxuYW1lOm4scm9sZTonYWRtaW4nLHNhbHQsaDpoYXNoUGluKHAsc2FsdCl9O3RyeXtzZXNzaW9uU3RvcmFnZS5z',
'ZXRJdGVtKCdiYi1zZXNzJyx1LmlkKX1jYXRjaCh4KXt9CiAgICAgIGNvbnN0IG9rPWF3YWl0IHNhdmVVc2VycyhbdV0pO2lmKCFvayl7dHJ5e3Nlc3Npb25T',
'dG9yYWdlLnJlbW92ZUl0ZW0oJ2JiLXNlc3MnKX1jYXRjaCh4KXt9e2NvbnN0IGUyPWdhdGVFbCYmZ2F0ZUVsLnF1ZXJ5U2VsZWN0b3IoJyNiYnVFcnInKTty',
'ZXR1cm4gKGUyfHxlcnIpLnRleHRDb250ZW50PWxhc3RFcnJ8fCfYp9mE2K3Zgdi4INmE2YUg2YrYqtmFLiDYp9iq2KPZg9iv2Yog2YXZhiDYp9mE2KfYqti1',
'2KfZhCd9fQogICAgICBtZT1VLmZpbmQoeD0+eC5pZD09PXUuaWQpfHxudWxsO2dhdGUoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5ldyBFdmVudCgnYmJw',
'JykpO2dvMCgpO3dpbmRvdy5CQkgudG9hc3QoJ9iq2YUg2KXZhti02KfYoSDYrdiz2KfYqCDYp9mE2YXYr9mK2LEnKX07cmV0dXJufQogIGNvbnN0IGxpdmU9',
'VS5tYXAodT0+YDxvcHRpb24gdmFsdWU9IiR7ZXNjKHUuaWQpfSI+JHtlc2ModS5uYW1lKX0gKCR7Uk9MRVNbdS5yb2xlXX0pPC9vcHRpb24+YCkuam9pbign',
'Jyk7CiAgZ2F0ZUVsLmlubmVySFRNTD1gPGZvcm0gY2xhc3M9ImJidS1ib3giPjxoMiBzdHlsZT0ibWFyZ2luOjAiPtiq2LPYrNmK2YQg2KfZhNiv2K7ZiNmE',
'PC9oMj48bGFiZWw+2KfZhNmF2LPYqtiu2K/ZhTxzZWxlY3QgbmFtZT0idSI+JHtsaXZlfTwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPtin2YTYsdmC2YUg2KfZ',
'hNiz2LHZijxpbnB1dCBuYW1lPSJwIiB0eXBlPSJwYXNzd29yZCIgaW5wdXRtb2RlPSJudW1lcmljIiBhdXRvY29tcGxldGU9ImN1cnJlbnQtcGFzc3dvcmQi',
'IHJlcXVpcmVkPjwvbGFiZWw+PGxhYmVsIGNsYXNzPSJjaGsiIHN0eWxlPSJkaXNwbGF5OmZsZXg7Z2FwOjhweDthbGlnbi1pdGVtczpjZW50ZXIiPjxpbnB1',
'dCB0eXBlPSJjaGVja2JveCIgbmFtZT0iciIgc3R5bGU9IndpZHRoOmF1dG8iPiDYqtiw2YPYsdmG2Yog2LnZhNmJINin2YTYrNmH2KfYsiDYr9mHIDcg2KPZ',
'itin2YU8L2xhYmVsPjxkaXYgaWQ9ImJidUVyciIgc3R5bGU9ImNvbG9yOnZhcigtLWJhZCk7Zm9udC13ZWlnaHQ6NzAwO21pbi1oZWlnaHQ6MS40ZW0iPjwv',
'ZGl2PjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtiv2K7ZiNmEPC9idXR0b24+PC9mb3JtPmA7CiAgY29uc3QgZj1nYXRlRWwucXVlcnlTZWxlY3RvcignZm9y',
'bScpO2YucC5mb2N1cygpOwogIGYub25zdWJtaXQ9ZT0+e2UucHJldmVudERlZmF1bHQoKTtjb25zdCBlcnI9Z2F0ZUVsLnF1ZXJ5U2VsZWN0b3IoJyNiYnVF',
'cnInKTtpZihEYXRlLm5vdygpPGxvY2tVbnRpbCl7ZXJyLnRleHRDb250ZW50PSfZhdit2KfZiNmE2KfYqiDZg9iq2YrYsSDYutmE2LcuINin2LPYqtmG2Yog',
'JytNYXRoLmNlaWwoKGxvY2tVbnRpbC1EYXRlLm5vdygpKS8xMDAwKSsnINir2KfZhtmK2KknO3JldHVybn0KICAgIGNvbnN0IHU9VS5maW5kKHg9PnguaWQ9',
'PT1mLnUudmFsdWUpO2lmKHUmJnBpbk1hdGNoZXMoZi5wLnZhbHVlLHUpKXtmYWlscz0wO21lPXU7dHJ5e3Nlc3Npb25TdG9yYWdlLnNldEl0ZW0oJ2JiLXNl',
'c3MnLHUuaWQpO2lmKGYuci5jaGVja2VkKWxvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1yZW0nLEpTT04uc3RyaW5naWZ5KHtpZDp1LmlkLGV4cDpEYXRlLm5v',
'dygpKzcqODY0ZTV9KSl9Y2F0Y2goeCl7fWdhdGUoKTtnbzAoKX0KICAgIGVsc2V7ZmFpbHMrKztmLnAudmFsdWU9Jyc7ZXJyLnRleHRDb250ZW50PSfYp9mE',
'2LHZgtmFINin2YTYs9ix2Yog2LrZhNi3JztpZihmYWlscz49NSl7bG9ja1VudGlsPURhdGUubm93KCkrMzAwMDA7ZmFpbHM9MH19fX0KZnVuY3Rpb24gZ28w',
'KCl7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQoJ2JicC1sb2dpbicpKX0KLyogLS0tLSBvdmVybGF5cyAtLS0tICovCmZ1bmN0aW9uIG92KGh0',
'bWwsb25TdWJtaXQpe2NvbnN0IG89ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnZGl2Jyk7by5jbGFzc05hbWU9J2JidS1nYXRlIGJidS1vdic7by5pbm5lckhU',
'TUw9Jzxmb3JtIGNsYXNzPSJiYnUtYm94Ij4nK2h0bWwrJzxkaXYgaWQ9ImJidUUiIHN0eWxlPSJjb2xvcjp2YXIoLS1iYWQpO2ZvbnQtd2VpZ2h0OjcwMDtt',
'aW4taGVpZ2h0OjEuNGVtIj48L2Rpdj48ZGl2IGNsYXNzPSJyb3ciPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtit2YHYuDwvYnV0dG9uPjxidXR0b24gdHlw',
'ZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWM9IjEiPtil2YTYutin2KE8L2J1dHRvbj48L2Rpdj48L2Zvcm0+Jztkb2N1bWVudC5ib2R5LmFwcGVuZENo',
'aWxkKG8pO2NvbnN0IGY9by5xdWVyeVNlbGVjdG9yKCdmb3JtJyk7by5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZT0+e2lmKGUudGFyZ2V0PT09b3x8ZS50',
'YXJnZXQuZGF0YXNldC5jKW8ucmVtb3ZlKCl9KTtmLm9uc3VibWl0PWFzeW5jIGU9PntlLnByZXZlbnREZWZhdWx0KCk7Y29uc3QgbT1hd2FpdCBvblN1Ym1p',
'dChmKTtpZihtKW8ucXVlcnlTZWxlY3RvcignI2JidUUnKS50ZXh0Q29udGVudD1tO2Vsc2Ugby5yZW1vdmUoKX07Zi5xdWVyeVNlbGVjdG9yKCdpbnB1dCcp',
'Py5mb2N1cygpO3JldHVybiBvfQpjb25zdCBva1Bpbj1wPT4vXlswLTldezQsMTJ9JC8udGVzdChub3JtUGluKHApKTsKbGV0IGxhc3RFcnI9Jyc7CmFzeW5j',
'IGZ1bmN0aW9uIHNhdmVVc2VycyhsaXN0KXtsYXN0RXJyPScnO2NvbnN0IHM9SlNPTi5zdHJpbmdpZnkobGlzdC5tYXAoKHtpZCxuYW1lLHJvbGUsc2FsdCxo',
'fSk9Pih7aWQsbmFtZSxyb2xlLHNhbHQsaH0pKSk7dHJ5e2NvbnN0IG9rPWF3YWl0IHdpbmRvdy5CQkguc2F2ZVVzZXJzKHMpO2lmKCFvaylyZXR1cm4gZmFs',
'c2V9Y2F0Y2goZSl7cmV0dXJuIGZhbHNlfWNvbnN0IGdvdD1wYXJzZSh3aW5kb3cuX191c2Vycyk7aWYoZ290Lmxlbmd0aCE9PWxpc3QubGVuZ3RofHxsaXN0',
'LnNvbWUoeD0+IWdvdC5maW5kKGc9PmcuaWQ9PT14LmlkJiZnLmg9PT14LmgpKSl7bGFzdEVycj0n2KfZhNi02YrYqiDZhdinINit2YHYuNi0INin2YTZhdiz',
'2KrYrtiv2YXZitmGLiDYutin2YTYqNmL2Kcg2YPZiNivIEFwcHMgU2NyaXB0INmC2K/ZitmFOiDYrdiv2ZHYq9mKIENvZGUuZ3Mg2YjYp9mG2LTYsdmKINmG',
'2LPYrtipINis2K/Zitiv2KkgKE1hbmFnZSBkZXBsb3ltZW50cyDihpAgTmV3IHZlcnNpb24pLic7cmV0dXJuIGZhbHNlfWNoZWNrU2Vzc2lvbigpO3JldHVy',
'biB0cnVlfQpmdW5jdGlvbiBvcGVuTWUoKXtpZighbWUpcmV0dXJuOwogIGNvbnN0IG89ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnZGl2Jyk7by5jbGFzc05h',
'bWU9J2JidS1nYXRlIGJidS1vdic7by5pbm5lckhUTUw9YDxkaXYgY2xhc3M9ImJidS1ib3giPjxoMiBzdHlsZT0ibWFyZ2luOjAiPiR7ZXNjKG1lLm5hbWUp',
'fTwvaDI+PGRpdiBjbGFzcz0ibXV0Ij4ke1JPTEVTW21lLnJvbGVdfTwvZGl2PjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hPSJwaW4iPtiq2LrZitmK2LEg',
'2KfZhNix2YLZhSDYp9mE2LPYsdmKPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1hPSJvdXQiPtiq2LPYrNmK2YQg2K7YsdmI2Kw8L2J1',
'dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYT0ieCI+2KXYutmE2KfZgjwvYnV0dG9uPjwvZGl2PmA7ZG9jdW1lbnQuYm9keS5hcHBlbmRDaGlsZChv',
'KTsKICBvLm9uY2xpY2s9ZT0+e2NvbnN0IGE9ZS50YXJnZXQuZGF0YXNldC5hO2lmKGUudGFyZ2V0PT09b3x8YT09PSd4JylvLnJlbW92ZSgpO2Vsc2UgaWYo',
'YT09PSdvdXQnKXt0cnl7c2Vzc2lvblN0b3JhZ2UucmVtb3ZlSXRlbSgnYmItc2VzcycpO2xvY2FsU3RvcmFnZS5yZW1vdmVJdGVtKCdiYi1yZW0nKX1jYXRj',
'aCh4KXt9bWU9bnVsbDtvLnJlbW92ZSgpO2dhdGUoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5ldyBFdmVudCgnYmJwJykpfQogICAgZWxzZSBpZihhPT09',
'J3Bpbicpe28ucmVtb3ZlKCk7b3YoJzxoMiBzdHlsZT0ibWFyZ2luOjAiPtiq2LrZitmK2LEg2KfZhNix2YLZhSDYp9mE2LPYsdmKPC9oMj48bGFiZWw+2KfZ',
'hNix2YLZhSDYp9mE2K3Yp9mE2Yo8aW5wdXQgbmFtZT0ibyIgdHlwZT0icGFzc3dvcmQiIGlucHV0bW9kZT0ibnVtZXJpYyIgcmVxdWlyZWQ+PC9sYWJlbD48',
'bGFiZWw+2KfZhNix2YLZhSDYp9mE2KzYr9mK2K8gKDQg4oCTIDEyINix2YLZhSk8aW5wdXQgbmFtZT0ibiIgdHlwZT0icGFzc3dvcmQiIGlucHV0bW9kZT0i',
'bnVtZXJpYyIgcmVxdWlyZWQ+PC9sYWJlbD4nLGFzeW5jIGY9PntpZighcGluTWF0Y2hlcyhmLm8udmFsdWUsbWUpKXJldHVybifYp9mE2LHZgtmFINin2YTY',
'rdin2YTZiiDYutmE2LcnO2lmKCFva1BpbihmLm4udmFsdWUpKXJldHVybifYp9mE2LHZgtmFINin2YTYrNiv2YrYryDZhNin2LLZhSDZitmD2YjZhiDZhdmG',
'IDQg2KXZhNmJIDEyINix2YLZhSc7Y29uc3Qgc2FsdD1ybmQoKSxoPWhhc2hQaW4obm9ybVBpbihmLm4udmFsdWUpLHNhbHQpO2NvbnN0IG9rPWF3YWl0IHNh',
'dmVVc2VycyhVLm1hcCh1PT51LmlkPT09bWUuaWQ/ey4uLnUsc2FsdCxofTp1KSk7aWYoIW9rKXJldHVybifYp9mE2K3Zgdi4INmE2YUg2YrYqtmFLiDYp9iq',
'2KPZg9iv2Yog2YXZhiDYp9mE2KfYqti12KfZhCDZiNi12YTYp9it2YrYqtmDJzttZT1VLmZpbmQodT0+dS5pZD09PW1lLmlkKTt3aW5kb3cuQkJILnRvYXN0',
'KCfYqtmFINiq2LrZitmK2LEg2KfZhNix2YLZhSDYp9mE2LPYsdmKJyl9KX19fQovKiAtLS0tIGFkbWluIGNhcmQgLS0tLSAqLwpmdW5jdGlvbiBpbm5lcigp',
'ewogIGlmKCFuZWVkKCkpcmV0dXJuIGA8aDI+2KfZhNmF2LPYqtiu2K/ZhdmI2YYg2YjYp9mE2LXZhNin2K3Zitin2Ko8L2gyPjxwIGNsYXNzPSJtdXQiPtiv',
'2YTZiNmC2KrZiiDYo9mKINit2K8g2YrZgdiq2K0g2KfZhNio2LHZhtin2YXYrCDZitmC2K/YsSDZitiz2KrYrtiv2YXZhy4g2KPZhti02KbZiiDYrdiz2KfY',
'qCDYp9mE2YXYr9mK2LEg2KfZhNix2KbZitiz2YogKNil2YbYqtmQKSDZiNmF2YYg2KjYudiv2YfYpyDZg9mEINit2K8g2YfZitiv2K7ZhCDYqNix2YLZhSDY',
's9ix2YouPC9wPjxmb3JtIGlkPSJ1QWRtaW4iIGNsYXNzPSJmb3JtIj48bGFiZWw+2KfYs9mF2YM8aW5wdXQgbmFtZT0ibiIgbWF4bGVuZ3RoPSI2MCIgcmVx',
'dWlyZWQ+PC9sYWJlbD48bGFiZWw+2KfZhNix2YLZhSDYp9mE2LPYsdmKICg0IOKAkyAxMiDYsdmC2YUpPGlucHV0IG5hbWU9InAiIHR5cGU9InBhc3N3b3Jk',
'IiBpbnB1dG1vZGU9Im51bWVyaWMiIHJlcXVpcmVkPjwvbGFiZWw+PGxhYmVsPtiq2KPZg9mK2K8g2KfZhNix2YLZhSDYp9mE2LPYsdmKPGlucHV0IG5hbWU9',
'InAyIiB0eXBlPSJwYXNzd29yZCIgaW5wdXRtb2RlPSJudW1lcmljIiByZXF1aXJlZD48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtil2YbYtNin',
'2KEg2K3Ys9in2Kgg2KfZhNmF2K/ZitixPC9idXR0b24+PC9mb3JtPjxkaXYgaWQ9InVFcnIiIHN0eWxlPSJjb2xvcjp2YXIoLS1iYWQpO2ZvbnQtd2VpZ2h0',
'OjcwMCI+PC9kaXY+YDsKICByZXR1cm4gYDxoMj7Yp9mE2YXYs9iq2K7Yr9mF2YjZhiDZiNin2YTYtdmE2KfYrdmK2KfYqjwvaDI+PHAgY2xhc3M9Im11dCI+',
'2KfZhNmF2K/ZitixOiDZg9mEINit2KfYrNipINio2YXYpyDZgdmK2YfYpyDYp9mE2KXYudiv2KfYr9in2Kog2YjYp9mE2YXYs9iq2K7Yr9mF2YrZhi4g2KPZ',
'hdmK2YYg2KfZhNmF2K7YstmGOiDYp9mE2K3YsdmD2KfYqiDZiNin2YTYrNix2K8g2YjYp9mE2LnZh9iv2Kkg2YjYp9mE2KrZgtin2LHZitixLiDZhdi02KfZ',
'h9iv2Kkg2YHZgti3OiDYp9mE2YTZiNit2Kkg2YjYp9mE2KPYtdmG2KfZgSDZiNin2YTYs9is2YQg2YjYp9mE2KrZgtin2LHZitixINio2K/ZiNmGINiq2LnY',
'r9mK2YQuPC9wPgo8dWwgY2xhc3M9Imxpc3QiPiR7VS5tYXAodT0+YDxsaT48c3Bhbj48Yj4ke2VzYyh1Lm5hbWUpfTwvYj4gJHt1LmlkPT09bWU/LmlkPyc8',
'c3BhbiBjbGFzcz0icGlsbCBvayI+2KPZhtiqPC9zcGFuPic6Jyd9PC9zcGFuPjxzcGFuIGNsYXNzPSJyb3ciIHN0eWxlPSJmbGV4LXdyYXA6bm93cmFwIj48',
'c2VsZWN0IGRhdGEtdXI9IiR7ZXNjKHUuaWQpfSIgc3R5bGU9IndpZHRoOmF1dG8iPiR7T2JqZWN0LmVudHJpZXMoUk9MRVMpLm1hcCgoW2ssdl0pPT5gPG9w',
'dGlvbiB2YWx1ZT0iJHtrfSIgJHtrPT09dS5yb2xlPydzZWxlY3RlZCc6Jyd9PiR7dn08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48YnV0dG9uIHR5',
'cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS11YT0icGluIiBkYXRhLXY9IiR7ZXNjKHUuaWQpfSI+2LHZgtmFINiz2LHZiiDYrNiv2YrYrzwvYnV0dG9u',
'PjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIGJhZCIgZGF0YS11YT0iZGVsIiBkYXRhLXY9IiR7ZXNjKHUuaWQpfSI+2K3YsNmBPC9idXR0b24+',
'PC9zcGFuPjwvbGk+YCkuam9pbignJyl9PC91bD4KPGZvcm0gaWQ9InVBZGQiIGNsYXNzPSJmb3JtIiBzdHlsZT0ibWFyZ2luLXRvcDoxMHB4Ij48bGFiZWw+',
'2KfYs9mFINmF2LPYqtiu2K/ZhSDYrNiv2YrYrzxpbnB1dCBuYW1lPSJuIiBtYXhsZW5ndGg9IjYwIiByZXF1aXJlZD48L2xhYmVsPjxsYWJlbD7Yp9mE2LXZ',
'hNin2K3ZitipPHNlbGVjdCBuYW1lPSJyIj4ke09iamVjdC5lbnRyaWVzKFJPTEVTKS5maWx0ZXIoKFtrXSk9PmshPT0nYWRtaW4nKS5jb25jYXQoW1snYWRt',
'aW4nLFJPTEVTLmFkbWluXV0pLm1hcCgoW2ssdl0pPT5gPG9wdGlvbiB2YWx1ZT0iJHtrfSI+JHt2fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0Pjwv',
'bGFiZWw+PGxhYmVsPtin2YTYsdmC2YUg2KfZhNiz2LHZiiAoNCDigJMgMTIg2LHZgtmFKTxpbnB1dCBuYW1lPSJwIiB0eXBlPSJwYXNzd29yZCIgaW5wdXRt',
'b2RlPSJudW1lcmljIiByZXF1aXJlZD48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtil2LbYp9mB2Kk8L2J1dHRvbj48L2Zvcm0+PGRpdiBpZD0i',
'dUVyciIgc3R5bGU9ImNvbG9yOnZhcigtLWJhZCk7Zm9udC13ZWlnaHQ6NzAwIj48L2Rpdj4KPHAgY2xhc3M9Im11dCI+2YXZhNin2K3YuNipOiDYp9mE2K/Y',
'rtmI2YQg2KjYp9mE2LHZgtmFINin2YTYs9ix2Yog2KjZitmF2YbYuSDYp9mE2KfYs9iq2K7Yr9in2YUg2KfZhNi52KfYr9mKINmF2YYg2KfZhNi02KfYtNip',
'2Iwg2YTZg9mG2Ycg2YXYtCDYqNiv2YrZhCDZhNiq2KPZhdmK2YYg2KfZhNi02YrYqiDZhtmB2LPZhy4g2LTYp9ix2YPZiiDYp9mE2LTZitiqINmF2Lkg2KfZ',
'hNmG2KfYsyDYp9mE2YTZiiDZhdit2KrYp9is2KfZhyDYqNiz2Iwg2YjZgdmKINmG2LPYrtipINin2YTYqti32KjZitmCINin2YTZhdir2KjZkdiqINin2YTZ',
'hdmB2KrYp9itINin2YTYs9ix2Yog2KjZitit2YXZiiDYp9mE2LTZitiqLiDZhNmIINmG2LPZitiq2Yog2LHZgtmFINin2YTZhdiv2YrYsTog2KfZhdiz2K3Z',
'iiDYp9mE2K7ZhNmK2KkgRTEg2YHZiiDYqtin2KggQXBwX0JyYW5kaW5nICjZhtiz2K7YqSDYp9mE2LTZitiqKdiMINij2Ygg2KfZhdiz2K3ZiiDYqNmK2KfZ',
'htin2Kog2KfZhNmF2YjZgti5INmF2YYg2KfZhNmF2KrYtdmB2K0gKNin2YTZhtiz2K7YqSDYp9mE2YXYrdmE2YrYqSkuPC9wPmB9CmZ1bmN0aW9uIHJlZHJh',
'dygpe2NvbnN0IGU9JCgnI3VzZXJzJyk7aWYoZSllLmlubmVySFRNTD1pbm5lcigpfQpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdzdWJtaXQnLGFzeW5j',
'IGU9Pntjb25zdCBmPWUudGFyZ2V0O2lmKGYuaWQhPT0ndUFkbWluJyYmZi5pZCE9PSd1QWRkJylyZXR1cm47ZS5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IGVy',
'cj0kKCcjdUVycicpO2Vyci50ZXh0Q29udGVudD0nJzsKICBjb25zdCBuPWYubi52YWx1ZS50cmltKCkscD1ub3JtUGluKGYucC52YWx1ZSk7aWYoIW4pcmV0',
'dXJuIGVyci50ZXh0Q29udGVudD0n2KfZg9iq2KjZiiDYp9mE2KfYs9mFJztpZighb2tQaW4ocCkpcmV0dXJuIGVyci50ZXh0Q29udGVudD0n2KfZhNix2YLZ',
'hSDYp9mE2LPYsdmKINmE2KfYstmFINmK2YPZiNmGINmF2YYgNCDYpdmE2YkgMTIg2LHZgtmFJzsKICBpZihmLmlkPT09J3VBZG1pbicmJnAhPT1ub3JtUGlu',
'KGYucDIudmFsdWUpKXJldHVybiBlcnIudGV4dENvbnRlbnQ9J9iq2KPZg9mK2K8g2KfZhNix2YLZhSDYp9mE2LPYsdmKINmF2LQg2YXYt9in2KjZgic7CiAg',
'aWYoVS5zb21lKHU9PnUubmFtZS50b0xvd2VyQ2FzZSgpPT09bi50b0xvd2VyQ2FzZSgpKSlyZXR1cm4gZXJyLnRleHRDb250ZW50PSfYp9mE2KfYs9mFINmF',
'2YjYrNmI2K8g2YLYqNmEINmD2K/Zhyc7CiAgY29uc3Qgc2FsdD1ybmQoKSx1PXtpZDondScrcm5kKCksbmFtZTpuLHJvbGU6Zi5pZD09PSd1QWRtaW4nPydh',
'ZG1pbic6Zi5yLnZhbHVlLHNhbHQsaDpoYXNoUGluKHAsc2FsdCl9OwogIGNvbnN0IGZpcnN0PSFuZWVkKCk7aWYoZmlyc3Qpe3RyeXtzZXNzaW9uU3RvcmFn',
'ZS5zZXRJdGVtKCdiYi1zZXNzJyx1LmlkKX1jYXRjaCh4KXt9fWNvbnN0IG9rPWF3YWl0IHNhdmVVc2VycyhbLi4uVSx1XSk7aWYoIW9rKXtpZihmaXJzdCl7',
'dHJ5e3Nlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oJ2JiLXNlc3MnKX1jYXRjaCh4KXt9fXJldHVybiBlcnIudGV4dENvbnRlbnQ9bGFzdEVycnx8J9in2YTY',
'rdmB2Lgg2YTZhSDZitiq2YUuINin2KrYo9mD2K/ZiiDZhdmGINin2YTYp9iq2LXYp9mEJ30KICBpZihmaXJzdCltZT1VLmZpbmQoeD0+eC5pZD09PXUuaWQp',
'fHxtZTsKICBkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5ldyBFdmVudCgnYmJwJykpO3dpbmRvdy5CQkgudG9hc3QoJ9iq2YUg2KfZhNit2YHYuCcpfSk7CmRv',
'Y3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsYXN5bmMgZT0+e2NvbnN0IHQ9ZS50YXJnZXQ7aWYoIXQuZGF0YXNldD8udXIpcmV0dXJuO2NvbnN0',
'IHU9VS5maW5kKHg9PnguaWQ9PT10LmRhdGFzZXQudXIpO2lmKCF1KXJldHVybjsKICBpZih1LnJvbGU9PT0nYWRtaW4nJiZ0LnZhbHVlIT09J2FkbWluJyYm',
'VS5maWx0ZXIoeD0+eC5yb2xlPT09J2FkbWluJykubGVuZ3RoPDIpe3dpbmRvdy5CQkgudG9hc3QoJ9mE2KfYstmFINmK2YHYttmEINmF2K/ZitixINmI2KfY',
'rdivINi52YTZiSDYp9mE2KPZgtmEJyk7cmV0dXJuIHJlZHJhdygpfQogIGNvbnN0IG9rPWF3YWl0IHNhdmVVc2VycyhVLm1hcCh4PT54LmlkPT09dS5pZD97',
'Li4ueCxyb2xlOnQudmFsdWV9OngpKTtpZighb2spd2luZG93LkJCSC50b2FzdCgn2KfZhNit2YHYuCDZhNmFINmK2KrZhScpO2NoZWNrU2Vzc2lvbigpO2Rv',
'Y3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAnKSl9KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jIGU9Pntjb25z',
'dCBiPWUudGFyZ2V0LmNsb3Nlc3Q/LignW2RhdGEtdWFdJyk7aWYoIWIpcmV0dXJuO2NvbnN0IHU9VS5maW5kKHg9PnguaWQ9PT1iLmRhdGFzZXQudik7aWYo',
'IXUpcmV0dXJuOwogIGlmKGIuZGF0YXNldC51YT09PSdkZWwnKXtpZighYi5kYXRhc2V0LmFybWVkKXtiLmRhdGFzZXQuYXJtZWQ9MTtiLnRleHRDb250ZW50',
'PSfYp9i22LrYt9mKINiq2KfZhtmKINmE2YTYqtij2YPZitivJztyZXR1cm59CiAgICBpZih1LnJvbGU9PT0nYWRtaW4nJiZVLmZpbHRlcih4PT54LnJvbGU9',
'PT0nYWRtaW4nKS5sZW5ndGg8MilyZXR1cm4gd2luZG93LkJCSC50b2FzdCgn2YTYp9iy2YUg2YrZgdi22YQg2YXYr9mK2LEg2YjYp9it2K8g2LnZhNmJINin',
'2YTYo9mC2YQnKTsKICAgIGNvbnN0IG9rPWF3YWl0IHNhdmVVc2VycyhVLmZpbHRlcih4PT54LmlkIT09dS5pZCkpO2lmKCFvaylyZXR1cm4gd2luZG93LkJC',
'SC50b2FzdCgn2KfZhNit2LDZgSDZhNmFINmK2KrZhScpO2NoZWNrU2Vzc2lvbigpO2dhdGUoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5ldyBFdmVudCgn',
'YmJwJykpfQogIGVsc2Ugb3YoYDxoMiBzdHlsZT0ibWFyZ2luOjAiPtix2YLZhSDYs9ix2Yog2KzYr9mK2K8g2YTZgCAke2VzYyh1Lm5hbWUpfTwvaDI+PGxh',
'YmVsPtin2YTYsdmC2YUg2KfZhNis2K/ZitivICg0IOKAkyAxMiDYsdmC2YUpPGlucHV0IG5hbWU9Im4iIHR5cGU9InBhc3N3b3JkIiBpbnB1dG1vZGU9Im51',
'bWVyaWMiIHJlcXVpcmVkPjwvbGFiZWw+YCxhc3luYyBmPT57aWYoIW9rUGluKGYubi52YWx1ZSkpcmV0dXJuJ9in2YTYsdmC2YUg2YTYp9iy2YUg2YrZg9mI',
'2YYg2YXZhiA0INil2YTZiSAxMiDYsdmC2YUnO2NvbnN0IHNhbHQ9cm5kKCksaD1oYXNoUGluKG5vcm1QaW4oZi5uLnZhbHVlKSxzYWx0KTtjb25zdCBvaz1h',
'd2FpdCBzYXZlVXNlcnMoVS5tYXAoeD0+eC5pZD09PXUuaWQ/ey4uLngsc2FsdCxofTp4KSk7aWYoIW9rKXJldHVybifYp9mE2K3Zgdi4INmE2YUg2YrYqtmF',
'JztjaGVja1Nlc3Npb24oKTt3aW5kb3cuQkJILnRvYXN0KCfYqtmFINiq2LrZitmK2LEg2KfZhNix2YLZhSDYp9mE2LPYsdmKJyl9KX0sdHJ1ZSk7CmRvY3Vt',
'ZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2JicCcsKCk9PnNldFRpbWVvdXQocmVkcmF3LDApKTsKaWYod2luZG93Ll9fdXNlcnMhPT11bmRlZmluZWQpbG9hZCgp',
'O2Vsc2UgZ2F0ZSgpOwp9KSgpOwo8L3NjcmlwdD4KPC9ib2R5Pgo8L2h0bWw+Cg=='
];
