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
var SESSION_TTL_ = 21600, LOCK_MAX_ = 5, LOCK_SECS_ = 600;
var PIN_ITER_ = (typeof BB_TEST_MODE_ !== 'undefined' && BB_TEST_MODE_) ? 1500 : 600000;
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
function hexBytes_(hex) {
  var out = []; hex = String(hex || '');
  for (var i = 0; i + 1 < hex.length; i += 2) { var b = parseInt(hex.slice(i, i + 2), 16); if (!isFinite(b)) throw new Error('ملح التشفير غير صالح'); out.push(b > 127 ? b - 256 : b); }
  return out;
}
function bytesHex_(bytes) { return bytes.map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join(''); }
// RFC 8018 PBKDF2-HMAC-SHA256. Production uses 600k rounds; tests inject a reduced count.
function pbkdf2Sha256_(pin, saltHex, iterations) {
  var salt = hexBytes_(saltHex); salt.push(0, 0, 0, 1);
  var u = Utilities.computeHmacSha256Signature(salt, String(pin), Utilities.Charset.UTF_8), t = u.slice();
  for (var i = 1; i < iterations; i++) {
    u = Utilities.computeHmacSha256Signature(u, String(pin), Utilities.Charset.UTF_8);
    for (var j = 0; j < t.length; j++) t[j] = t[j] ^ u[j];
  }
  return bytesHex_(t);
}
function safeEqual_(a, b) {
  a = String(a || ''); b = String(b || ''); if (a.length !== b.length) return false;
  var diff = 0; for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i); return diff === 0;
}
function newCred_(pin) {
  var salt = randHex_(32);
  return { scheme: 'pbkdf2-sha256', salt: salt, iter: PIN_ITER_, h: pbkdf2Sha256_(pin, salt, PIN_ITER_) };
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
  if (u.scheme === 'pbkdf2-sha256') return safeEqual_(pbkdf2Sha256_(pin, u.salt, u.iter || PIN_ITER_), u.h);
  if (u.scheme === 'v2') return safeEqual_(hashV2_(pin, u.salt, u.iter || 1500), u.h);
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
    if (u.scheme !== 'pbkdf2-sha256') {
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
  try { SpreadsheetApp.getUi().createMenu('Warehouse Pro').addItem('إنشاء المدير الأول (مرة واحدة)', 'setupAdmin').addItem('ترحيل مستخدمي النسخة القديمة', 'migrateLegacyUsers').addItem('اختبار سرعة PIN (بدون حفظ)', 'benchmarkPinHash_').addToUi(); } catch (e) {}
}
// الدوال دي ممكن تتنادى من المتصفح (google.script.run) فلازم نتأكد إن اللي بينفذ هو مالك/محرر الملف فعلاً
function editorOnly_() {
  var a = '', e = '';
  try { a = Session.getActiveUser().getEmail(); e = Session.getEffectiveUser().getEmail(); } catch (x) {}
  if (!a || a !== e) throw new Error('الأمر ده للمحرر فقط (من قائمة Warehouse Pro داخل الشيت أو من محرر Apps Script)');
}
function benchmarkPinHash_() {
  editorOnly_();
  var start = Date.now(), c = newCred_('123456'), elapsed = Date.now() - start;
  var message = 'PBKDF2-HMAC-SHA256: ' + c.iter + ' دورة. زمن التنفيذ: ' + elapsed + ' ms. لم يتم حفظ أي بيانات.';
  try { Logger.log(message); } catch (e) {}
  SpreadsheetApp.getUi().alert(message);
  return { scheme: c.scheme, iterations: c.iter, elapsedMs: elapsed };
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
'cmV0dXJuIHNhdmVkO2NvbnN0IHA9bG9jYXRpb24ucGF0aG5hbWV8fCcnO2lmKGxvY2F0aW9uLmhvc3RuYW1lPT09J3NjcmlwdC5nb29nbGUuY29tJyYmcC5z',
'dGFydHNXaXRoKCcvbWFjcm9zL3MvJykmJnAuZW5kc1dpdGgoJy9leGVjJykpcmV0dXJuIGxvY2F0aW9uLm9yaWdpbitwO3JldHVybiAnJ30KZnVuY3Rpb24g',
'Y2xlYXJBdXRoKCl7dHJ5e3Nlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oU0VTU0lPTl9LRVkpO3Nlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oVVNFUl9LRVkp',
'O2xvY2FsU3RvcmFnZS5yZW1vdmVJdGVtKFNFU1NJT05fS0VZKTtsb2NhbFN0b3JhZ2UucmVtb3ZlSXRlbShVU0VSX0tFWSl9Y2F0Y2goZSl7fX0KZnVuY3Rp',
'b24gc3RvcmVBdXRoKGRhdGEscmVtZW1iZXIpe2NsZWFyQXV0aCgpO2NvbnN0IHN0b3JlPXJlbWVtYmVyP2xvY2FsU3RvcmFnZTpzZXNzaW9uU3RvcmFnZTtz',
'dG9yZS5zZXRJdGVtKFNFU1NJT05fS0VZLGRhdGEudG9rZW4pO3N0b3JlLnNldEl0ZW0oVVNFUl9LRVksSlNPTi5zdHJpbmdpZnkoZGF0YS51c2VyfHx7fSkp',
'fQphc3luYyBmdW5jdGlvbiBwb3N0KHBheWxvYWQpewogIGNvbnN0IGVuZHBvaW50PXVybCgpO2lmKCFlbmRwb2ludCl0aHJvdyBuZXcgRXJyb3IoJ9ij2K/Y',
'rtmEINix2KfYqNi3IEdvb2dsZSBBcHBzIFNjcmlwdCBXZWIgQXBwINij2YjZhNin2YsnKTsKICBjb25zdCByZXNwb25zZT1hd2FpdCBmZXRjaChlbmRwb2lu',
'dCx7bWV0aG9kOidQT1NUJyxoZWFkZXJzOnsnQ29udGVudC1UeXBlJzondGV4dC9wbGFpbjtjaGFyc2V0PXV0Zi04J30sYm9keTpKU09OLnN0cmluZ2lmeShw',
'YXlsb2FkKSxyZWRpcmVjdDonZm9sbG93J30pOwogIGxldCByZXN1bHQ7dHJ5e3Jlc3VsdD1hd2FpdCByZXNwb25zZS5qc29uKCl9Y2F0Y2goZSl7dGhyb3cg',
'bmV3IEVycm9yKCfYsdivINi62YrYsSDYtdin2YTYrSDZhdmGIEdvb2dsZSBBcHBzIFNjcmlwdC4g2LHYp9is2Lkg2LHYp9io2Lcg2KfZhNmG2LTYsScpfTsK',
'ICBpZighcmVzdWx0fHxyZXN1bHQub2shPT10cnVlKXRocm93IG5ldyBFcnJvcihyZXN1bHQmJnJlc3VsdC5lcnJvcj9yZXN1bHQuZXJyb3I6J9iq2LnYsNix',
'INiq2YbZgdmK2LAg2KfZhNi32YTYqCcpOwogIHJldHVybiByZXN1bHQuZGF0YTsKfQphc3luYyBmdW5jdGlvbiBjYWxsKGZuLGFyZ3MpewogIGNvbnN0IHQ9',
'dG9rZW4oKTtpZighdCl0aHJvdyBuZXcgRXJyb3IoJ0FVVEg6INiz2KzZkdmEINin2YTYr9iu2YjZhCDYo9mI2YTYp9mLJyk7CiAgdHJ5e3JldHVybiBhd2Fp',
'dCBwb3N0KHtmbjpTdHJpbmcoZm4pLHRva2VuOnQsYXJnczpBcnJheS5pc0FycmF5KGFyZ3MpP2FyZ3M6W119KX0KICBjYXRjaChlKXtpZigvXkFVVEg6Ly50',
'ZXN0KFN0cmluZyhlJiZlLm1lc3NhZ2V8fGUpKSl7Y2xlYXJBdXRoKCk7c2V0VGltZW91dCgoKT0+bG9jYXRpb24ucmVsb2FkKCksMzAwKX10aHJvdyBlfQp9',
'CmFzeW5jIGZ1bmN0aW9uIGxvZ2luKHVpZCxwaW4scmVtZW1iZXIpe2NvbnN0IGRhdGE9YXdhaXQgcG9zdCh7Zm46J2xvZ2luJyxhcmdzOlt1aWQscGluXX0p',
'O3N0b3JlQXV0aChkYXRhLCEhcmVtZW1iZXIpO3JldHVybiBkYXRhfQphc3luYyBmdW5jdGlvbiBib290c3RyYXAoKXtyZXR1cm4gcG9zdCh7Zm46J2Jvb3Rz',
'dHJhcCd9KX0KbGV0IHJlc29sdmVBdXRoO2NvbnN0IGF1dGhSZWFkeT1uZXcgUHJvbWlzZShyZXNvbHZlPT57cmVzb2x2ZUF1dGg9cmVzb2x2ZX0pOwp3aW5k',
'b3cuV1BBcGk9e3VybCxjb25maWd1cmUodmFsdWUpe2xvY2FsU3RvcmFnZS5zZXRJdGVtKFVSTF9LRVksU3RyaW5nKHZhbHVlfHwnJykudHJpbSgpKX0sYXV0',
'aGVudGljYXRlZCgpe3JldHVybiAhIXRva2VuKCl9LHRva2VuLHVzZXIsY2xlYXJBdXRoLGxvZ2luLGJvb3RzdHJhcCxjYWxsLHJlc29sdmUoKXtyZXNvbHZl',
'QXV0aCh0cnVlKX19Owp3aW5kb3cuV1BBdXRoUmVhZHk9YXV0aFJlYWR5OwpmdW5jdGlvbiBtYWtlUnVuKG9rLG5vKXtyZXR1cm4gbmV3IFByb3h5KHt9LHtn',
'ZXQ6KHRhcmdldCxmbik9PntpZihmbj09PSd3aXRoU3VjY2Vzc0hhbmRsZXInKXJldHVybiBoPT5tYWtlUnVuKGgsbm8pO2lmKGZuPT09J3dpdGhGYWlsdXJl',
'SGFuZGxlcicpcmV0dXJuIGg9Pm1ha2VSdW4ob2ssaCk7cmV0dXJuKC4uLmFyZ3MpPT57d2luZG93LldQQXBpLmNhbGwoU3RyaW5nKGZuKSxhcmdzKS50aGVu',
'KG9rfHwoKCk9Pnt9KSxub3x8KCgpPT57fSkpfX19KX0Kd2luZG93Lmdvb2dsZT13aW5kb3cuZ29vZ2xlfHx7fTt3aW5kb3cuZ29vZ2xlLnNjcmlwdD13aW5k',
'b3cuZ29vZ2xlLnNjcmlwdHx8e307d2luZG93Lmdvb2dsZS5zY3JpcHQucnVuPW1ha2VSdW4oKTsKd2luZG93LmFkZEV2ZW50TGlzdGVuZXIoJ0RPTUNvbnRl',
'bnRMb2FkZWQnLCgpPT57CiAgY29uc3Qgc3RhbmRhbG9uZT1tYXRjaE1lZGlhKCcoZGlzcGxheS1tb2RlOiBzdGFuZGFsb25lKScpLm1hdGNoZXN8fG5hdmln',
'YXRvci5zdGFuZGFsb25lOwogIGxldCBldj1udWxsLGJhcj1udWxsLHNraXA9ZmFsc2U7dHJ5e3NraXA9RGF0ZS5ub3coKS0oK2xvY2FsU3RvcmFnZS5nZXRJ',
'dGVtKCd3cC1ub2luc3QnKXx8MCk8Nyo4NjRlNX1jYXRjaChlKXt9CiAgY29uc3Qgc2hvdz0oaHRtbCxhY3Rpb24pPT57aWYoYmFyKWJhci5yZW1vdmUoKTti',
'YXI9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnZGl2Jyk7YmFyLnN0eWxlLmNzc1RleHQ9J3Bvc2l0aW9uOmZpeGVkO2JvdHRvbToxNHB4O2xlZnQ6NTAlO3Ry',
'YW5zZm9ybTp0cmFuc2xhdGVYKC01MCUpO3otaW5kZXg6OTk5OTA7YmFja2dyb3VuZDojMGY2YjVjO2NvbG9yOiNmZmY7cGFkZGluZzoxMHB4IDE0cHg7Ym9y',
'ZGVyLXJhZGl1czoxNHB4O2ZvbnQ6NjAwIDE0cHggc3lzdGVtLXVpLHNhbnMtc2VyaWY7ZGlzcGxheTpmbGV4O2dhcDoxMHB4O2FsaWduLWl0ZW1zOmNlbnRl',
'cjtib3gtc2hhZG93OjAgNnB4IDI0cHggIzAwMDY7bWF4LXdpZHRoOjkydnc7ZGlyZWN0aW9uOnJ0bCc7YmFyLmlubmVySFRNTD1odG1sKyc8YnV0dG9uIHN0',
'eWxlPSJhbGw6dW5zZXQ7Y3Vyc29yOnBvaW50ZXI7b3BhY2l0eTouODtwYWRkaW5nOjAgNnB4Ij7inJU8L2J1dHRvbj4nO2Jhci5sYXN0Q2hpbGQub25jbGlj',
'az0oKT0+e2Jhci5yZW1vdmUoKTt0cnl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oJ3dwLW5vaW5zdCcsU3RyaW5nKERhdGUubm93KCkpKX1jYXRjaChlKXt9fTtp',
'ZihhY3Rpb24pYmFyLmZpcnN0Q2hpbGQub25jbGljaz1hY3Rpb247ZG9jdW1lbnQuYm9keS5hcHBlbmRDaGlsZChiYXIpfTsKICB3aW5kb3cuYWRkRXZlbnRM',
'aXN0ZW5lcignYmVmb3JlaW5zdGFsbHByb21wdCcsZT0+e2UucHJldmVudERlZmF1bHQoKTtldj1lO2lmKHN0YW5kYWxvbmV8fHNraXApcmV0dXJuO3Nob3co',
'JzxidXR0b24gc3R5bGU9ImFsbDp1bnNldDtjdXJzb3I6cG9pbnRlciI+8J+TsiDYqtir2KjZitiqINin2YTYqti32KjZitmCINi52YTZiSDYrNmH2KfYstmD',
'PC9idXR0b24+Jyxhc3luYygpPT57YmFyLnJlbW92ZSgpO2V2LnByb21wdCgpO2F3YWl0IGV2LnVzZXJDaG9pY2UuY2F0Y2goKCk9Pnt9KTtldj1udWxsfSl9',
'KTsKICB3aW5kb3cuYWRkRXZlbnRMaXN0ZW5lcignYXBwaW5zdGFsbGVkJywoKT0+YmFyJiZiYXIucmVtb3ZlKCkpOwogIGlmKCFzdGFuZGFsb25lJiYhc2tp',
'cCYmL2lwaG9uZXxpcGFkfGlwb2QvaS50ZXN0KG5hdmlnYXRvci51c2VyQWdlbnQpJiYhL2NyaW9zfGZ4aW9zL2kudGVzdChuYXZpZ2F0b3IudXNlckFnZW50',
'KSlzaG93KCc8c3Bhbj7ZhNmE2KrYq9io2YrYqiDYudmE2Ykg2KfZhNij2YrZgdmI2YY6INiy2LEg2KfZhNmF2LTYp9ix2YPYqSDYq9mFIMKr2KXYttin2YHY',
'qSDYpdmE2Ykg2KfZhNi02KfYtNipINin2YTYsdim2YrYs9mK2KnCuzwvc3Bhbj4nKTsKfSk7CmlmKCdzZXJ2aWNlV29ya2VyJyBpbiBuYXZpZ2F0b3ImJihs',
'b2NhdGlvbi5wcm90b2NvbD09PSdodHRwczonfHxsb2NhdGlvbi5ob3N0bmFtZT09PSdsb2NhbGhvc3QnKSYmbG9jYXRpb24uaG9zdG5hbWUhPT0nc2NyaXB0',
'Lmdvb2dsZS5jb20nJiZsb2NhdGlvbi5ob3N0bmFtZSE9PSdzY3JpcHQuZ29vZ2xldXNlcmNvbnRlbnQuY29tJyl3aW5kb3cuYWRkRXZlbnRMaXN0ZW5lcign',
'bG9hZCcsKCk9Pm5hdmlnYXRvci5zZXJ2aWNlV29ya2VyLnJlZ2lzdGVyKCdzdy5qcycse3Njb3BlOicuLyd9KSk7Cn0pKCk7Cjwvc2NyaXB0PgoKPHNjcmlw',
'dD5pZih3aW5kb3cuQkJfRk9SQ0VfTE9HSU49PT11bmRlZmluZWQpd2luZG93LkJCX0ZPUkNFX0xPR0lOPXRydWU8L3NjcmlwdD48L2hlYWQ+Cjxib2R5Pgo8',
'ZGl2IGNsYXNzPSJhcHAiPjxuYXYgaWQ9Im5hdiI+PC9uYXY+PG1haW4+PGRpdiBpZD0idmlldyI+PC9kaXY+PC9tYWluPjwvZGl2Pgo8ZGlhbG9nIGlkPSJk',
'bGciPjwvZGlhbG9nPjxkaXYgaWQ9InRvYXN0IiByb2xlPSJzdGF0dXMiIGhpZGRlbj48L2Rpdj4KPHNjcmlwdCBzcmM9Imh0dHBzOi8vY2RuLmpzZGVsaXZy',
'Lm5ldC9ucG0vanNxckAxLjQuMC9kaXN0L2pzUVIuanMiPjwvc2NyaXB0Pgo8c2NyaXB0IHNyYz0iaHR0cHM6Ly9jZG5qcy5jbG91ZGZsYXJlLmNvbS9hamF4',
'L2xpYnMvcXJjb2RlLWdlbmVyYXRvci8xLjQuNC9xcmNvZGUubWluLmpzIj48L3NjcmlwdD4KPHNjcmlwdCB0eXBlPSJhcHBsaWNhdGlvbi9qc29uIiBpZD0i',
'YmFzZSI+eyJpdGVtcyI6W10sImhpc3QiOltdLCJ0eCI6W10sInBlb3BsZSI6W119PC9zY3JpcHQ+CjxzY3JpcHQ+CigoKT0+ewpjb25zdCBEPXsi2K7ZhNmB',
'2YrYqSDYp9mE2LTZhdizIjogIlN1biBiYWNrZ3JvdW5kIiwgIti12LHZgSI6ICJJc3N1ZSIsICLYp9iz2KrZhNin2YUg2KjYttin2LnYqSI6ICJHb29kcyBy',
'ZWNlaXB0IiwgItin2LPYqtmE2KfZhSDYtNit2YbYqSI6ICJTaGlwbWVudCByZWNlaXB0IiwgItiq2K3ZiNmK2YQg2KjZitmGINin2YTZhdiu2LLZhtmK2YYi',
'OiAiVHJhbnNmZXIgYmV0d2VlbiB3YXJlaG91c2VzIiwgItiq2K3ZiNmK2YQg2LXYp9iv2LEiOiAiVHJhbnNmZXIgb3V0IiwgItiq2K3ZiNmK2YQg2YjYp9ix',
'2K8iOiAiVHJhbnNmZXIgaW4iLCAi2KXYsdis2KfYuSDYs9mE2YrZhSDZhNmE2YXYrtiy2YYiOiAiUmV0dXJuIHRvIHN0b2NrIiwgItil2LHYrNin2Lkg2KrY',
'p9mE2YEiOiAiRGFtYWdlZCByZXR1cm4iLCAi2KXYsdis2KfYuSDZhNmE2YHYrdi1IjogIlJldHVybiBmb3IgaW5zcGVjdGlvbiIsICLYrtix2YjYrCDZhdmG',
'INin2YTZgdit2LUiOiAiUmVsZWFzZSBmcm9tIGluc3BlY3Rpb24iLCAi2KXYsdis2KfYuSDZhNmE2KXYtdmE2KfYrSI6ICJSZXR1cm4gZm9yIHJlcGFpciIs',
'ICLYudmI2K/YqSDZhdmGINin2YTYpdi12YTYp9itIjogIlJldHVybiBmcm9tIHJlcGFpciIsICLYpdi52K/Yp9mFIC8g2KrYr9mI2YrYsSDYqtin2YTZgSI6',
'ICJEYW1hZ2VkIGRpc3Bvc2FsIiwgItiq2LPZiNmK2Kkg2KzYsdivINio2KfZhNiy2YrYp9iv2KkiOiAiU3RvY2sgYWRqdXN0bWVudCAoKykiLCAi2KrYs9mI',
'2YrYqSDYrNix2K8g2KjYp9mE2LnYrNiyIjogIlN0b2NrIGFkanVzdG1lbnQgKC0pIiwgItio2KfZhNiz2KfZhNioIjogIk5lZ2F0aXZlIiwgItix2LXZitiv',
'INi12YHYsSI6ICJPdXQgb2Ygc3RvY2siLCAi2YXZhtiu2YHYtiI6ICJMb3ciLCAi2YXYqtmI2YHYsSI6ICJJbiBzdG9jayIsICLYsdmC2YUg2LXZhtmBINi6',
'2YrYsSDZhdi52LHZiNmBIjogIlVua25vd24gaXRlbSBJRCIsICLYp9mE2YXYrtiy2YYg2YbYp9mC2LUiOiAiV2FyZWhvdXNlIG1pc3NpbmciLCAi2LHZgtmF',
'INin2YTYpdiw2YYg2YbYp9mC2LUiOiAiUmVmIE5vLiBtaXNzaW5nIiwgItin2YTZhdiz2KrZhNmFINmG2KfZgti1IjogIlJlY2VpdmVyIG1pc3NpbmciLCAi',
'2KfZhNmF2Y/Ys9mE2ZDZkdmFINmG2KfZgti1IjogIklzc3VlciBtaXNzaW5nIiwgItiq2K3ZiNmK2YQg2LrZitixINmF2KrZiNin2LLZhiI6ICJVbmJhbGFu',
'Y2VkIHRyYW5zZmVyIiwgItio2KfZhtiq2LjYp9ixINin2YTYqtmI2YLZiti5IjogIkF3YWl0aW5nIHNpZ25hdHVyZSIsICLZhdiz2KfYrdipINin2YTZhdiq',
'2LXZgditINmF2YXYqtmE2KbYqdiMINin2YTYqti62YrZitixINmE2YUg2YrZj9it2YHYuCI6ICJCcm93c2VyIHN0b3JhZ2UgaXMgZnVsbCwgdGhlIGNoYW5n',
'ZSB3YXMgbm90IHNhdmVkIiwgItmE2YUg2YrYqtmFINin2YTYrdmB2Lgg2KPZiCDYp9mE2YLYsdin2KHYqSI6ICJDb3VsZCBub3Qgc2F2ZSBvciByZWFkIiwg',
'ItmC2KfYudiv2Kkg2KfZhNio2YrYp9mG2KfYqiDYp9mF2KrZhNij2KoiOiAiRGF0YWJhc2UgaXMgZnVsbCIsICLYp9mE2K3Zgdi4INmE2YUg2YrYqtmFLiDY',
'qtij2YPYryDZhdmGINin2YTYp9iq2LXYp9mEINmI2YXZhiDYtdmE2KfYrdmK2Kkg2KfZhNiq2LnYr9mK2YQiOiAiTm90IHNhdmVkLiBDaGVjayB5b3VyIGNv',
'bm5lY3Rpb24gYW5kIGVkaXQgcGVybWlzc2lvbiIsICLZhNinIjogIk5vIiwgItiq2LnYsNixINmC2LHYp9ih2Kkg2KfZhNio2YrYp9mG2KfYqi4g2KfZhNij',
'2LHYtdiv2Kkg2KfZhNmF2LnYsdmI2LbYqSDZgtivINmE2Kcg2KrZg9mI2YYg2YXYrdiv2KvYqSI6ICJDb3VsZCBub3QgcmVhZCB0aGUgZGF0YS4gQmFsYW5j',
'ZXMgc2hvd24gbWF5IGJlIG91dCBvZiBkYXRlIiwgItiq2KzYp9mI2LLYqiAxMDAwINit2LHZg9ipINmB2Yog2LTZh9ixIjogIk1vcmUgdGhhbiAxMDAwIG1v',
'dmVtZW50cyBpbiBtb250aCIsICLYp9mE2KPYsdi12K/YqSDZgtivINiq2YPZiNmGINmG2KfZgti12KkiOiAiYmFsYW5jZXMgbWF5IGJlIGluY29tcGxldGUi',
'LCAi2YTZhSDZhti12YQg2YTZgtin2LnYr9ipINin2YTYqNmK2KfZhtin2Kog2KjYudivIjogIlRoZSBkYXRhYmFzZSBoYXMgbm90IHJlc3BvbmRlZCB5ZXQi',
'LCAi2YTZiNit2Kkg2KfZhNiq2K3Zg9mFIjogIkRhc2hib2FyZCIsICLYp9mE2KPYtdmG2KfZgSI6ICJJdGVtcyIsICLYrdix2YPYqSDYrNiv2YrYr9ipIjog',
'Ik5ldyBtb3ZlbWVudCIsICLZhdiz2K0g2YjYrNix2K8iOiAiU2NhbiAmIGNvdW50IiwgItit2KfZhNipINin2YTZhdiu2LLZiNmGIjogIlN0b2NrIHN0YXR1',
'cyIsICLYp9mE2LPYrNmEIjogIkhpc3RvcnkiLCAi2KrZgtix2YrYsSDYp9mE2KfYs9iq2YfZhNin2YMiOiAiQ29uc3VtcHRpb24gcmVwb3J0IiwgIti52YfY',
'r9ipINin2YTYo9iv2YjYp9iqIjogIlRvb2wgY3VzdG9keSIsICLZhdmE2LXZgtin2KoiOiAiTGFiZWxzIiwgItioIjogIkIiLCAi2YXYrtin2LLZhiDYqNmG',
'2KjYp9mGIjogIkJlbmJhbiBTdG9yZXMiLCAi2YXYqti12YQg2KjYp9mE2LTZitiqIjogIkNvbm5lY3RlZCB0byB0aGUgc2hlZXQiLCAi2YXYqti12YTYjCDY',
'p9mE2K3YsdmD2KfYqiDZhdit2YHZiNi42KkiOiAiQ29ubmVjdGVkLCBtb3ZlbWVudHMgc2F2ZWQiLCAi2YbYs9iu2Kkg2LnZhNmJINmH2LDYpyDYp9mE2KzZ',
'h9in2LIiOiAiQ29weSBvbiB0aGlzIGRldmljZSIsICLYrNin2LHZiiDYqtit2YXZitmEINin2YTYrdix2YPYp9iqIjogIkxvYWRpbmcgbW92ZW1lbnRzIiwg',
'ItmE2Kcg2KrZiNis2K8g2KjZitin2YbYp9iqIjogIk5vIGRhdGEiLCAi2KfZhNmF2K7YstmG2YrZhiI6ICJCb3RoIHdhcmVob3VzZXMiLCAi2YXYrtiy2YYi',
'OiAiV2FyZWhvdXNlIiwgItmI2K3Yr9ipIjogInVuaXRzIiwgIti12YbZgSDZgdmI2YIg2KfZhNit2K8iOiAiaXRlbXMgYWJvdmUgbWluaW11bSIsICLYqtin',
'2YTZgSDYsdin2KzYuSI6ICJEYW1hZ2VkIHJldHVybmVkIiwgItiz2YTZitmFINix2KfYrNi5IjogIlNlcnZpY2VhYmxlIHJldHVybmVkIiwgIti52K/YryDY',
'p9mE2KPYtdmG2KfZgSI6ICJJdGVtIGNvdW50IiwgItmI2K3Yr9in2Kog2YXYqtin2K3YqSI6ICJBdmFpbGFibGUgdW5pdHMiLCAi2KfZhNmF2LXYsdmI2YEi',
'OiAiSXNzdWVkIiwgItiq2KfZhNmBINmF2YjYrNmI2K8iOiAiRGFtYWdlZCBvbiBoYW5kIiwgItmF2YbYrtmB2LYg2KPZiCDYtdmB2LEiOiAiTG93IG9yIHpl',
'cm8iLCAi2LXYrdipINin2YTZhdiu2LLZiNmGOiDZhtiz2KjYqSDYp9mE2KPYtdmG2KfZgSDZgdmI2YIg2KfZhNit2K8g2KfZhNij2K/ZhtmJIjogIlN0b2Nr',
'IGhlYWx0aDogc2hhcmUgb2YgaXRlbXMgYWJvdmUgbWluaW11bSBsZXZlbCIsICLYp9i22LrYtyDYudmE2Ykg2YXYrtiy2YYg2YTYqti12YHZitipINin2YTZ',
'hNmI2K3YqSI6ICJDbGljayBhIHdhcmVob3VzZSB0byBmaWx0ZXIgdGhlIGRhc2hib2FyZCIsICLYrdin2YTYqSDYp9mE2KPYtdmG2KfZgSI6ICJJdGVtIHN0',
'YXR1cyIsICLZgdmKIjogImluIiwgItin2YTYrdix2YPYqSDYp9mE2LTZh9ix2YrYqSI6ICJNb250aGx5IG1vdmVtZW50IiwgItij2YPYq9ixINin2YTYo9i1',
'2YbYp9mBINi12LHZgdmL2KciOiAiTW9zdCBpc3N1ZWQgaXRlbXMiLCAi2KPYtdmG2KfZgSDZhdiz2KrZh9mE2YPYqSDZiNix2LXZitiv2YfYpyDZhtin2YLY',
'tSI6ICJDb25zdW1lZCBpdGVtcyBydW5uaW5nIGxvdyIsICLZhNinINiq2YjYrNivINij2LXZhtin2YEg2YbYp9mC2LXYqSDZhdmGINin2YTZhdiz2KrZh9mE',
'2YPYqSI6ICJObyBjb25zdW1lZCBpdGVtcyBhcmUgcnVubmluZyBsb3ciLCAi2K3YsdmD2KfYqiDYqtit2KrYp9isINmF2LHYp9is2LnYqSI6ICJNb3ZlbWVu',
'dHMgdG8gcmV2aWV3IiwgItil2LDZhiI6ICJSZWYiLCAi2KfZhNiz2KfYqNmCIjogIlByZXZpb3VzIiwgIti12YHYrdipIjogIlBhZ2UiLCAi2YXZhiI6ICJv',
'ZiIsICLZhtiq2YrYrNipIjogInJlc3VsdHMiLCAi2KfZhNiq2KfZhNmKIjogIk5leHQiLCAi2KfZhNmD2YjYryI6ICJDb2RlIiwgItin2YTZiNi12YEiOiAi',
'RGVzY3JpcHRpb24iLCAi2KfZhNmI2K3Yr9ipIjogIlVuaXQiLCAi2KfZhNil2KzZhdin2YTZiiI6ICJUb3RhbCIsICLYp9mE2YXZiNmC2LkiOiAiTG9jYXRp',
'b24iLCAi2KfZhNit2KfZhNipIjogIlN0YXR1cyIsICLZhNinINiq2YjYrNivINij2LXZhtin2YEg2YXYt9in2KjZgtipIjogIk5vIG1hdGNoaW5nIGl0ZW1z',
'IiwgItio2K3YqyDYqNin2YTZg9mI2K8g2KPZiCDYp9mE2YjYtdmBINij2Ygg2KfZhNmF2YjZgti5IjogIlNlYXJjaCBieSBjb2RlLCBkZXNjcmlwdGlvbiBv',
'ciBsb2NhdGlvbiIsICLYp9mE2YPZhCI6ICJBbGwiLCAi2LXZhtmBINis2K/ZitivIjogIk5ldyBpdGVtIiwgItiq2LXYr9mK2LEg2KfZhNij2LHYtdiv2Kki',
'OiAiRXhwb3J0IGJhbGFuY2VzIiwgItin2YTZhdiu2LLZhiI6ICJXYXJlaG91c2UiLCAi2YXYqtin2K0iOiAiQXZhaWxhYmxlIiwgItmB2K3YtSI6ICJJbnNw',
'ZWN0aW9uIiwgItil2LXZhNin2K0iOiAiUmVwYWlyIiwgItiq2KfZhNmBIjogIkRhbWFnZWQiLCAi2KrYs9is2YrZhCDYrdix2YPYqSI6ICJSZWNvcmQgbW92',
'ZW1lbnQiLCAi2KrYudiv2YrZhCDYp9mE2LXZhtmBIjogIkVkaXQgaXRlbSIsICLYpdi62YTYp9mCIjogIkNsb3NlIiwgItii2K7YsSDYp9mE2K3YsdmD2KfY',
'qiI6ICJSZWNlbnQgbW92ZW1lbnRzIiwgItin2YTYqtin2LHZitiuIjogIkRhdGUiLCAi2KfZhNit2LHZg9ipIjogIk1vdmVtZW50IiwgItin2YTZg9mF2YrY',
'qSI6ICJRdHkiLCAi2KfZhNiz2YrYsdmK2KfZhCI6ICJTZXJpYWwgTm8uIiwgItmE2Kcg2KrZiNis2K8g2K3YsdmD2KfYqiDZhNmH2LDYpyDYp9mE2LXZhtmB',
'IjogIk5vIG1vdmVtZW50cyBmb3IgdGhpcyBpdGVtIiwgItiq2LnYr9mK2YQg2LXZhtmBIjogIkVkaXQgaXRlbSIsICLZg9mI2K8g2KfZhNi12YbZgSI6ICJJ',
'dGVtIGNvZGUiLCAi2KfZhNit2K8g2KfZhNij2K/ZhtmJICjZgdin2LHYuiI6ICJNaW5pbXVtIGxldmVsIChlbXB0eSIsICLYp9mE2YXZiNmC2Lkg2YHZiiI6',
'ICJMb2NhdGlvbiBpbiIsICLYsdi12YrYryI6ICJCYWxhbmNlIiwgItit2YHYuCI6ICJTYXZlIiwgItil2YTYutin2KEiOiAiQ2FuY2VsIiwgItin2K7Yqtix',
'IjogIlNlbGVjdCIsICLYp9mE2YXYqtin2K0iOiAiQXZhaWxhYmxlIiwgItmE2Kcg2YrZiNis2K8g2LXZhtmBINio2YfYsNinINin2YTYsdmC2YUg2KPZiCDY',
'p9mE2YPZiNivIjogIk5vIGl0ZW0gd2l0aCB0aGlzIElEIG9yIGNvZGUiLCAi2KfZg9iq2Kgg2LHZgtmFINin2YTYtdmG2YEg2KPZiCDYp9mE2YPZiNivINij',
'2Ygg2KzYstihINmF2YYg2KfZhNmI2LXZgSDZiNin2K7YqtixIjogIlR5cGUgdGhlIGl0ZW0gSUQsIGNvZGUgb3IgcGFydCBvZiB0aGUgZGVzY3JpcHRpb24g',
'YW5kIHBpY2sgaXQiLCAi2KPZhtmI2KfYuSDYo9iu2LHZiSI6ICJPdGhlciB0eXBlcyIsICLYp9mE2LXZhtmBIjogIkl0ZW0iLCAi2YXZhiDZhdiu2LLZhiI6',
'ICJGcm9tIHdhcmVob3VzZSIsICLYsdmC2YUg2KXYsNmGINin2YTYtdix2YEiOiAiSXNzdWUgdm91Y2hlciBOby4iLCAi2KfZhNmF2LPYqtmE2YUiOiAiUmVj',
'ZWl2ZWQgYnkiLCAi2KfZhNmF2Y/Ys9mE2ZDZkdmFIjogIkhhbmRlZCBvdmVyIGJ5IiwgItit2KfZhNipINin2YTYtdmG2YEiOiAiQ29uZGl0aW9uIiwgItin',
'2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZiiI6ICJTZXJpYWwgbnVtYmVyIiwgItin2YTZhdmI2YLYuSAvINin2YTZiNis2YfYqSI6ICJMb2NhdGlvbiAvIGRl',
'c3RpbmF0aW9uIiwgItmF2YTYp9it2LjYp9iqIjogIk5vdGVzIiwgItiq2YjZgtmK2Lkg2YHYsdmK2YIg2KfZhNmF2LPYqtmI2K/YuSI6ICJXYXJlaG91c2Ug',
'dGVhbSBzaWduZWQiLCAi2KrZiNmC2YrYuSDYp9mE2YPZh9ix2KjYp9ihIjogIkVsZWN0cmljYWwgdGVhbSBzaWduZWQiLCAi2KrYs9is2YrZhCDYp9mE2K3Y',
'sdmD2KkiOiAiU2F2ZSBtb3ZlbWVudCIsICLYtdmI2ZHYsSDZhdmE2LXZgiI6ICJQaG90b2dyYXBoIHRoZSIsICLYp9mE2K7Yp9i1INio2KfZhNi12YbZgSI6',
'ICJsYWJlbCBvZiB0aGUgaXRlbSIsICLYtdmI2ZHYsSDZg9mI2K8iOiAiU2NhbiIsICLZg9in2YXZitix2Kcg2YXYqNin2LTYsdipIjogIkxpdmUgY2FtZXJh',
'IiwgItij2Ygg2KfZg9iq2Kgg2KfZhNix2YLZhSAvINin2YTZg9mI2K/YjCDYo9mIINin2LPYqtiu2K/ZhSDZgtin2LHYpiDYp9mE2KjYp9ix2YPZiNivIjog',
'Ik9yIHR5cGUgdGhlIElEIC8gY29kZSwgb3IgdXNlIGEgYmFyY29kZSByZWFkZXIiLCAi2KjYrdirIjogIlNlYXJjaCIsICLYutmK2LEg2YXYs9is2YQiOiAi',
'Tm90IHJlY29yZGVkIiwgItix2LXZitivINin2YTZhti42KfZhSDZgdmKIjogIlN5c3RlbSBiYWxhbmNlIGluIiwgItin2YTYudiv2K8g2KfZhNmB2LnZhNmK',
'IjogIkFjdHVhbCBjb3VudCIsICLYp9mE2YLYp9im2YUg2KjYp9mE2KzYsdivIjogIkNvdW50ZWQgYnkiLCAi2KfYudiq2YXYp9ivINin2YTYrNix2K8iOiAi',
'Q29uZmlybSBjb3VudCIsICLYtdix2YEg2KPZiCDYp9iz2KrZhNin2YUg2YfYsNinINin2YTYtdmG2YEiOiAiSXNzdWUgb3IgcmVjZWl2ZSB0aGlzIGl0ZW0i',
'LCAi2KrZgdin2LXZitmE2YciOiAiRGV0YWlscyIsICLYp9mE2LXZhtmBINin2YTZhdmF2LPZiNitIjogIlNjYW5uZWQgaXRlbSIsICLYp9mF2LPYrSDZg9mI',
'2K8g2KfZhNi12YbZgSDZhNmK2LjZh9ixINix2LXZitiv2Ycg2YjZhdmI2YLYudmH2Iwg2KvZhSDYs9is2ZHZhCDYp9mE2LnYr9ivINin2YTZgdi52YTZiiI6',
'ICJTY2FuIGFuIGl0ZW0gY29kZSB0byBzZWUgaXRzIGJhbGFuY2UgYW5kIGxvY2F0aW9uLCB0aGVuIGVudGVyIHRoZSBhY3R1YWwgY291bnQiLCAi2KzZhNiz',
'2Kkg2KfZhNis2LHYryI6ICJDb3VudCBzZXNzaW9uIiwgItio2K/YoSDYrNmE2LPYqSDYrNiv2YrYr9ipIjogIlN0YXJ0IG5ldyBzZXNzaW9uIiwgItin2YTZ',
'hti42KfZhSI6ICJTeXN0ZW0iLCAi2KfZhNmB2LnZhNmKIjogIkFjdHVhbCIsICLYp9mE2YHYsdmCIjogIkRpZmZlcmVuY2UiLCAi2YTZhSDZitiq2YUg2KzY',
'sdivINij2Yog2LXZhtmBINio2LnYryI6ICJObyBpdGVtcyBjb3VudGVkIHlldCIsICLZhNinINmK2YjYrNivINi12YbZgSDYqNin2YTZg9mI2K8iOiAiTm8g',
'aXRlbSB3aXRoIGNvZGUiLCAi2KfZhNmD2KfZhdmK2LHYpyDYp9mE2YXYqNin2LTYsdipINi62YrYsSDZhdiq2KfYrdipINmH2YbYpy4g2KfYs9iq2K7Yr9mF',
'INiy2LEgwqvYtdmI2ZHYsSDZg9mI2K8iOiAiTGl2ZSBjYW1lcmEgaXMgbm90IGF2YWlsYWJsZSBoZXJlLiBVc2UgdGhlIGJ1dHRvbiBcIlNjYW4iLCAiwrsi',
'OiAiXCIiLCAi2YTZhSDYo9iq2LnYsdmBINi52YTZiSDYp9mE2YPZiNivLiDZgtix2ZHYqCDYp9mE2YPYp9mF2YrYsdinINmI2LXZiNmR2LEg2YHZiiDYpdi2',
'2KfYodipINij2YjYttitIjogIkNvZGUgbm90IHJlY29nbmlzZWQuIE1vdmUgY2xvc2VyIGFuZCB0YWtlIHRoZSBwaG90byBpbiBiZXR0ZXIgbGlnaHQiLCAi',
'2KrYudiw2LEg2YHYqtitINin2YTYtdmI2LHYqSI6ICJDb3VsZCBub3Qgb3BlbiB0aGUgaW1hZ2UiLCAi2KrYrdiqINin2YTZgdit2LUiOiAiVW5kZXIgaW5z',
'cGVjdGlvbiIsICLYqtit2Kog2KfZhNil2LXZhNin2K0iOiAiVW5kZXIgcmVwYWlyIiwgItil2KzZhdin2YTZiiDZgdi52YTZiiI6ICJUb3RhbCBwaHlzaWNh',
'bCIsICLYsdmC2YUg2KfZhNil2LDZhiI6ICJSZWYgTm8uIiwgItin2YTYqtit2YLZgiI6ICJDaGVjayIsICLYs9is2YQiOiAiTG9nIiwgItiz2YTZitmFIjog',
'Ik9LIiwgItmF2YYg2KfZhNi02YrYqiI6ICJGcm9tIHRoZSBzaGVldCIsICLYqtmFINin2YTYqtmI2YLZiti5IjogIk1hcmsgc2lnbmVkIiwgItio2K3YqyDY',
'qNin2YTYtdmG2YEg2KPZiCDYsdmC2YUg2KfZhNil2LDZhiDYo9mIINin2YTZhdiz2KrZhNmFINij2Ygg2KfZhNmF2YjZgti5INij2Ygg2KfZhNiz2YrYsdmK',
'2KfZhCI6ICJTZWFyY2ggYnkgaXRlbSwgcmVmIE5vLiwgcmVjZWl2ZXIsIGxvY2F0aW9uIG9yIHNlcmlhbCIsICLYqti12K/ZitixINin2YTYs9is2YQiOiAi',
'RXhwb3J0IGxvZyIsICLYp9i32YTYqCDZgdmI2LHZi9inIjogIk9yZGVyIG5vdyIsICLYp9i32YTYqCDZgtix2YrYqNmL2KciOiAiT3JkZXIgc29vbiIsICLY',
'p9mE2LTZh9ixIjogIk1vbnRoIiwgItiq2LXYr9mK2LEg2KfZhNiq2YLYsdmK2LEiOiAiRXhwb3J0IHJlcG9ydCIsICLYpdis2YXYp9mE2Yog2KfZhNi12LHZ',
'gSI6ICJUb3RhbCBpc3N1ZWQiLCAi2YXYsdiq2KzYudin2Kog2LXYp9mE2K3YqSI6ICJVc2FibGUgcmV0dXJucyIsICLYtdin2YHZiiDZhdmG2LAg2KjYr9in',
'2YrYqSDYp9mE2LPZhtipIjogIk5ldCBzaW5jZSBKYW51YXJ5IiwgItij2LXZhtin2YEg2KrYrdiq2KfYrCDYt9mE2KgiOiAiSXRlbXMgdG8gcmVvcmRlciIs',
'ICLYtdix2YEg2KfZhNi02YfYsSI6ICJJc3N1ZWQgdGhpcyBtb250aCIsICLZhdix2KrYrNi5IjogIlJldHVybmVkIiwgIti12KfZgdmKIjogIk5ldCIsICLZ',
'hdmG2LAg2KjYr9in2YrYqSDYp9mE2LPZhtipIjogIlllYXIgdG8gZGF0ZSIsICLYp9mE2YXYqtmI2LPYtyDYp9mE2LTZh9ix2YoiOiAiTW9udGhseSBhdmVy',
'YWdlIiwgItin2YTYsdi12YrYryI6ICJCYWxhbmNlIiwgIti02YfZiNixINin2YTYqti62LfZitipIjogIk1vbnRocyBvZiBjb3ZlciIsICLYqtmG2KjZitmH',
'INin2YTYt9mE2KgiOiAiUmVvcmRlciBhbGVydCIsICLZhNinINmK2YjYrNivINi12LHZgSDYo9mIINin2LHYqtis2KfYuSDZgdmKINmH2LDZhyDYp9mE2YHY',
'qtix2KkiOiAiTm8gaXNzdWVzIG9yIHJldHVybnMgaW4gdGhpcyBwZXJpb2QiLCAi2LXYp9mB2Yog2KfZhNin2LPYqtmH2YTYp9mDIjogIk5ldCBjb25zdW1w',
'dGlvbiIsICLYp9mE2LXYsdmBIOKIkiDYp9mE2YXYsdiq2KzYuSDYp9mE2LXYp9mE2K0uIMKr2KfYt9mE2Kgg2YLYsdmK2KjZi9inwrsg2LnZhtiv2YXYpyDY',
'qti62LfZiiDYp9mE2YPZhdmK2Kkg2KPZgtmEINmF2YYiOiAiSXNzdWUg4oiSIHVzYWJsZSByZXR1cm5zLiBcIk9yZGVyIHNvb25cIiB3aGVuIHRoZSBzdG9j',
'ayBjb3ZlcnMgbGVzcyB0aGFuIiwgIti02YfYsSAo2YXYr9ipINin2YTYqtmI2LHZitivINin2YTZhdmB2KrYsdi22Kkg2YHZiiDYp9mE2LTZitiqIjogIm1v',
'bnRoKHMpIChsZWFkIHRpbWUgYXNzdW1lZCBpbiB0aGUgc2hlZXQiLCAi2KrYs9mE2YrZhSDYudmH2K/YqSI6ICJIYW5kIG91dCBhIHRvb2wiLCAi2YPZiNiv',
'INin2YTYo9iv2KfYqSI6ICJUb29sIGNvZGUiLCAi2KfZhNij2K/Yp9ipIC8g2KfZhNis2YfYp9iyIjogIlRvb2wgLyBpbnN0cnVtZW50IiwgItiq2KfYsdmK',
'2K4g2KfZhNi12LHZgSI6ICJJc3N1ZSBkYXRlIiwgItmF2YjYudivINin2YTYpdix2KzYp9i5INin2YTZhdiq2YjZgti5IjogIkV4cGVjdGVkIHJldHVybiBk',
'YXRlIiwgItiq2LPYrNmK2YQg2KfZhNi52YfYr9ipIjogIlNhdmUgY3VzdG9keSIsICLYp9mE2KPYr9in2KkiOiAiVG9vbCIsICLYp9mE2YXYr9ipINio2KfZ',
'hNij2YrYp9mFIjogIkRheXMiLCAi2LHYrNi52KoiOiAiUmV0dXJuZWQgb24iLCAi2YXYqtij2K7YsdipIjogIk92ZXJkdWUiLCAi2YHZiiDYp9mE2LnZh9iv',
'2KkiOiAiSW4gY3VzdG9keSIsICLYp9iz2KrZhNin2YUiOiAiUmVjZWl2ZSBiYWNrIiwgItmE2Kcg2KrZiNis2K8g2LnZh9ivINmF2LPYrNmE2Kkg2KjYudiv',
'IjogIk5vIGN1c3RvZHkgcmVjb3JkcyB5ZXQiLCAi2K3Zgdi4INmF2YTYtdmC2KfYqiDYp9mE2LXZgdit2Kkg2YPYtdmI2LHYqSI6ICJTYXZlIHRoaXMgcGFn',
'ZSdzIGxhYmVscyBhcyBhbiBpbWFnZSIsICLYp9mE2YXZhNi12YLYp9iqINio2YbZgdizINi12YrYutipINin2YTYtNmK2KrYjCDZgdin2YTZhdmE2LXZgtin',
'2Kog2KfZhNmF2LfYqNmI2LnYqSDZgtio2YQg2YPYr9mHINiq2LTYqti62YQiOiAiTGFiZWxzIHVzZSB0aGUgc2FtZSBmb3JtYXQgYXMgdGhlIHNoZWV0LCBz',
'byBsYWJlbHMgYWxyZWFkeSBwcmludGVkIGtlZXAgd29ya2luZyIsICLYqti52LDYsSDYp9mE2K3Zgdi4INmH2YbYpyI6ICJDb3VsZCBub3Qgc2F2ZSBoZXJl',
'IiwgItin2YTYrdmB2Lgg2LrZitixINmF2KrYp9itINmB2Yog2YfYsNinINin2YTYudix2LYiOiAiU2F2aW5nIGlzIG5vdCBhdmFpbGFibGUgaW4gdGhpcyB2',
'aWV3IiwgItmG2LnZhSI6ICJZZXMiLCAi2KrYo9mD2YrYryDYp9mE2KXZhNi62KfYoSI6ICJDb25maXJtIGNhbmNlbCIsICLYp9iu2KrYsSDYp9mE2YLYp9im',
'2YUg2KjYp9mE2KzYsdivIjogIlNlbGVjdCB3aG8gY291bnRlZCIsICLYrNix2K8iOiAiQ291bnQiLCAi2KfZhNix2LXZitivINmF2LfYp9io2YIiOiAiQmFs',
'YW5jZSBtYXRjaGVzIiwgItiq2YUg2KrYs9is2YrZhCDYqtiz2YjZitipINin2YTYrNix2K8iOiAiQ291bnQgYWRqdXN0bWVudCBzYXZlZCIsICLYp9iu2KrY',
'sSDYtdmG2YHZi9inINi12K3Zitit2YvYpyI6ICJTZWxlY3QgYSB2YWxpZCBpdGVtIiwgItin2YTZg9mF2YrYqSDZitis2Kgg2KPZhiDYqtiy2YrYryDYudmG',
'INi12YHYsSI6ICJRdWFudGl0eSBtdXN0IGJlIG1vcmUgdGhhbiB6ZXJvIiwgItin2K7YqtixINin2YTZhdiz2KrZhNmFINmI2KfZhNmF2Y/Ys9mE2ZDZkdmF',
'IjogIlNlbGVjdCByZWNlaXZlciBhbmQgaXNzdWVyIiwgItin2YTZg9mF2YrYqSDYo9mD2KjYsSDZhdmGINin2YTZhdiq2KfYrSI6ICJRdWFudGl0eSBpcyBt',
'b3JlIHRoYW4gYXZhaWxhYmxlIiwgItiq2YUg2KrYs9is2YrZhCI6ICJTYXZlZDoiLCAi2YfYsNinINin2YTZg9mI2K8g2YXYs9iq2K7Yr9mFINmF2YYg2YLY',
'qNmEIjogIlRoaXMgY29kZSBpcyBhbHJlYWR5IHVzZWQiLCAi2KrZhSDYp9mE2K3Zgdi4IjogIlNhdmVkIiwgItin2K7YqtixINin2YTZhdiz2KrZhNmFIjog',
'IlNlbGVjdCB0aGUgcmVjZWl2ZXIiLCAi2KrZhSDYqtiz2KzZitmEINin2YTYudmH2K/YqSI6ICJDdXN0b2R5IHNhdmVkIiwgItmF2LPYrSDZiNis2LHYryBR',
'UiI6ICJRUiBzY2FuICYgY291bnQiLCAi2YXZhNi12YLYp9iqIFFSIjogIlFSIGxhYmVscyIsICLYqti52K/ZitmEIjogIkVkaXQiLCAi2KrYs9is2YrZhCI6',
'ICJTYXZlIiwgIti12YbZgSI6ICJpdGVtIiwgItis2LHYryBRUiI6ICJRUiBjb3VudCJ9OwpPYmplY3QuYXNzaWduKEQseyLYp9mE2KPYsdi12K/YqSI6IkJh',
'bGFuY2VzIiwi2KfZhNiz2YbYqSI6IlllYXIiLCLYp9mE2LTZh9ixIjoiTW9udGgiLCLZg9mEINin2YTYs9mG2YjYp9iqIjoiQWxsIHllYXJzIiwi2YPZhCDY',
'p9mE2LTZh9mI2LEiOiJBbGwgbW9udGhzIiwi2YXZhiDZitmI2YUiOiJGcm9tIiwi2KXZhNmJINmK2YjZhSI6IlRvIiwi2KfZhNi52LHYtiDYqNmAIjoiVmll',
'dyBieSIsItiq2YTZgtin2KbZiiI6IkF1dG8iLCLZitmI2YUiOiJEYXkiLCLYs9mG2KkiOiJZZWFyIiwi2KfZhNmK2YjZhSI6IlRvZGF5Iiwi2YfYsNinINin',
'2YTYtNmH2LEiOiJUaGlzIG1vbnRoIiwi2YfYsNmHINin2YTYs9mG2KkiOiJUaGlzIHllYXIiLCLYp9mE2YHYqtix2Kkg2KfZhNmF2LnYsdmI2LbYqSI6IlBl',
'cmlvZCBzaG93biIsItix2LXZitivINij2YjZhCDYp9mE2YHYqtix2KkiOiJPcGVuaW5nIGJhbGFuY2UiLCLYpdis2YXYp9mE2Yog2KfZhNmI2KfYsdivIjoi',
'VG90YWwgaW4iLCLYpdis2YXYp9mE2Yog2KfZhNi12KfYr9ixIjoiVG90YWwgb3V0Iiwi2LHYtdmK2K8g2KLYrtixINin2YTZgdiq2LHYqSI6IkNsb3Npbmcg',
'YmFsYW5jZSIsItmI2K3Yr9in2Kog2YXYqtin2K3YqSAo2KLYrtixINin2YTZgdiq2LHYqSkiOiJBdmFpbGFibGUgdW5pdHMgKHBlcmlvZCBlbmQpIiwi2YHY',
'rdmI2LXYp9iqINin2YTZhdi32KfYqNmC2KkiOiJSZWNvbmNpbGlhdGlvbiBjaGVja3MiLCLYqtmC2K/Zitix2YoiOiJFc3RpbWF0ZWQiLCLZgdi52YTZiiI6',
'IkFjdHVhbCIsItiq2YHYtdmK2YQg2KfZhNij2LXZhtin2YEiOiJJdGVtIGRldGFpbCIsItiq2LXYr9mK2LEgRXhjZWwvQ1NWIjoiRXhwb3J0IEV4Y2VsL0NT',
'ViIsItin2YTZgdiq2LHYqSI6IlBlcmlvZCIsItmI2KfYsdivIjoiSW4iLCLZhdix2KrYrNi5INiz2YTZitmFIjoiUmV0dXJuZWQgT0siLCLYtdix2YEiOiJJ',
'c3N1ZSIsItii2K7YsSDYp9mE2YHYqtix2KkiOiJDbG9zaW5nIiwi2KPZiNmEINin2YTZgdiq2LHYqSI6Ik9wZW5pbmciLCLYp9iz2KrZhNin2YUiOiJSZWNl',
'aXB0Iiwi2KrYrdmI2YrZhCDZiNin2LHYryI6IlRyYW5zZmVyIGluIiwi2KrYrdmI2YrZhCDYtdin2K/YsSI6IlRyYW5zZmVyIG91dCIsItiq2LPZiNmK2Kkg',
'KOKIkikiOiJBZGp1c3QgKOKIkikiLCLYqtin2YTZgSDYsdin2KzYuSI6IkRhbWFnZWQgcmV0dXJuZWQiLCLYpdi42YfYp9ixINin2YTYo9i12YbYp9mBINio',
'2K/ZiNmGINit2LHZg9ipIjoiU2hvdyBpdGVtcyB3aXRoIG5vIG1vdmVtZW50Iiwi2KXZhti02KfYoSDYrdiz2KfYqCDYp9mE2YXYr9mK2LEiOiJDcmVhdGUg',
'YWRtaW4gYWNjb3VudCIsItiq2LPYrNmK2YQg2KfZhNiv2K7ZiNmEIjoiU2lnbiBpbiJ9KTsKT2JqZWN0LmFzc2lnbihELHsi2LPZhtiv2KfYqiDYp9mE2LnZ',
'h9iv2KkiOiAiQ3VzdG9keSBmb3JtcyIsICLYs9mG2K8g2LnZh9iv2Kkg2KzYr9mK2K8iOiAiTmV3IGN1c3RvZHkgZm9ybSIsICLYs9mG2K8g2YjYp9it2K8g',
'2YXZhdmD2YYg2YrYttmFINij2LXZhtin2YEg2YPYqtmK2LHYjCDZhNmD2YQg2LXZhtmBINi12YjYsdip2Iwg2YjZitiq2LfYqNi5INmE2YTYqtmI2YLZiti5',
'IjogIk9uZSBmb3JtIGNhbiBob2xkIG1hbnkgaXRlbXMsIGVhY2ggd2l0aCBhIHBob3RvLCBhbmQgaXMgcHJpbnRlZCBmb3Igc2lnbmF0dXJlcyIsICLYsdmC',
'2YUg2KfZhNiz2YbYryI6ICJGb3JtIE5vLiIsICLYudiv2K8g2KfZhNio2YbZiNivIjogIkl0ZW1zIiwgItmB2Yog2KfZhNi52YfYr9ipIjogIkluIGN1c3Rv',
'ZHkiLCAi2LHYrNi5INis2LLYoSI6ICJQYXJ0bHkgcmV0dXJuZWQiLCAi2LHYrNi52Kog2YPZhNmH2KciOiAiQWxsIHJldHVybmVkIiwgIti52LHYtiDZiNi3',
'2KjYp9i52KkiOiAiVmlldyAmIHByaW50IiwgItmE2Kcg2KrZiNis2K8g2LPZhtiv2KfYqiDYudmH2K/YqSDYqNi52K8iOiAiTm8gY3VzdG9keSBmb3JtcyB5',
'ZXQiLCAi2KfZhNij2K/Yp9ipIC8g2KfZhNi12YbZgSI6ICJUb29sIC8gaXRlbSIsICLZhNinINiq2YjYrNivINi12YjYsdipIjogIk5vIHBob3RvIiwgItiq',
'2LrZitmK2LEg2KfZhNi12YjYsdipIjogIkNoYW5nZSBwaG90byIsICLYtdmI2ZHYsSDYo9mIINin2K7YqtixINi12YjYsdipIjogIlRha2Ugb3IgY2hvb3Nl',
'IGEgcGhvdG8iLCAi2K3YsNmBINin2YTYqNmG2K8iOiAiUmVtb3ZlIGl0ZW0iLCAi2KXYttin2YHYqSDYqNmG2K8iOiAiQWRkIGl0ZW0iLCAi2K3Zgdi4INin',
'2YTYs9mG2K8iOiAiU2F2ZSBmb3JtIiwgItin2YTZhdiz2KrZhNmFIjogIlJlY2VpdmVyIiwgIti32KjYp9i52Kkg2YTZhNiq2YjZgtmK2LkiOiAiUHJpbnQg',
'Zm9yIHNpZ25hdHVyZXMiLCAi2KrYs9is2YrZhCDYp9mE2KXYsdis2KfYuSI6ICJSZWNvcmQgcmV0dXJuIiwgItix2KzYuSI6ICJSZXR1cm5lZCIsICLYrdiw',
'2YEg2KfZhNiz2YbYryI6ICJEZWxldGUgZm9ybSIsICLYqtij2YPZitivINit2LDZgSDYp9mE2LPZhtivIjogIkNvbmZpcm0gZGVsZXRlIiwgItin2YTYqNmG',
'2K8iOiAiSXRlbSIsICLYs9mG2K8g2KrYs9mE2YrZhSDYudmH2K/YqSDYtNiu2LXZitipIjogIlBlcnNvbmFsIGN1c3RvZHkgaGFuZG92ZXIgZm9ybSIsICLY',
'qNmK2KfZhtin2Kog2KfZhNiz2YbYryI6ICJGb3JtIGRldGFpbHMiLCAi2KjZhtmI2K8g2KfZhNi52YfYr9ipIjogIkN1c3RvZHkgaXRlbXMiLCAi2KfZhNi1',
'2YjYsdipIjogIlBob3RvIiwgItin2YTYqtmI2YLZiti5IjogIlNpZ25hdHVyZSIsICLYo9mC2LEg2KPZhtinIjogIkksIiwgItio2KfYs9iq2YTYp9mFINin',
'2YTYo9iv2YjYp9iqINmI2KfZhNmF2LnYr9in2Kog2KfZhNmF2KjZitmG2Kkg2KPYudmE2KfZhyDZiNi12YjYsdmH2Kcg2KfZhNmF2LHZgdmC2Kkg2KjYrdin',
'2YTYqtmH2Kcg2KfZhNmF2YjYttit2KnYjCDZiNij2KrYudmH2K8g2KjYp9mE2YXYrdin2YHYuNipINi52YTZitmH2Kcg2YjYpdi52KfYr9iq2YfYpyDYudmG',
'2K8g2KfZhNi32YTYqCDYo9mIINi52YbYryDYp9mG2KrZh9in2KEg2KfZhNi52YXZhNiMINmI2KPYqtit2YXZhCDZhdiz2KTZiNmE2YrYqSDZgdmC2K/Zh9in',
'INij2Ygg2KrZhNmB2YfYpyI6ICJhY2tub3dsZWRnZSByZWNlaXZpbmcgdGhlIHRvb2xzIGFuZCBlcXVpcG1lbnQgbGlzdGVkIGFib3ZlIGFuZCBzaG93biBp',
'biB0aGUgYXR0YWNoZWQgcGhvdG9zLCBpbiB0aGUgY29uZGl0aW9uIHN0YXRlZCwgYW5kIHVuZGVydGFrZSB0byB0YWtlIGNhcmUgb2YgdGhlbSBhbmQgcmV0',
'dXJuIHRoZW0gb24gcmVxdWVzdCBvciBhdCB0aGUgZW5kIG9mIHdvcmssIGFuZCBhY2NlcHQgcmVzcG9uc2liaWxpdHkgZm9yIHRoZWlyIGxvc3Mgb3IgZGFt',
'YWdlIiwgItin2YPYqtioINin2LPZhSDYp9mE2YXYs9iq2YTZhSI6ICJFbnRlciB0aGUgcmVjZWl2ZXIncyBuYW1lIiwgItin2K7YqtixINin2YTZhdmP2LPZ',
'hNmQ2ZHZhSI6ICJTZWxlY3QgdGhlIGlzc3VlciIsICLYp9mD2KrYqCDYp9iz2YUg2YPZhCDYqNmG2K8iOiAiRW50ZXIgYSBuYW1lIGZvciBldmVyeSBpdGVt',
'IiwgItmE2KfYstmFINi12YjYsdipINmE2YPZhCDYqNmG2K8iOiAiRXZlcnkgaXRlbSBuZWVkcyBhIHBob3RvIiwgItiq2YUg2K3Zgdi4INin2YTYs9mG2K8i',
'OiAiRm9ybSBzYXZlZCIsICLYqti52LDYsSDYqtis2YfZitiyINin2YTYtdmI2LHYqSI6ICJDb3VsZCBub3QgcHJlcGFyZSB0aGUgcGhvdG8iLCAi2LHZgdi5',
'INin2YTYtdmI2LHYqSDZhNmFINmK2KrZhS4g2KrYo9mD2K8g2YXZhiDYp9mE2KfYqti12KfZhCDZiNmF2YYg2LXZhNin2K3ZitipINin2YTYqti52K/ZitmE',
'IjogIlBob3RvIHVwbG9hZCBmYWlsZWQuIENoZWNrIHlvdXIgY29ubmVjdGlvbiBhbmQgZWRpdCBwZXJtaXNzaW9uIiwgItmF2LPYp9it2Kkg2KfZhNmF2KrY',
'tdmB2K0g2YXZhdiq2YTYptip2Iwg2KfZhNi12YjYsdipINmE2YUg2KrZj9it2YHYuCI6ICJCcm93c2VyIHN0b3JhZ2UgaXMgZnVsbCwgdGhlIHBob3RvIHdh',
'cyBub3Qgc2F2ZWQifSk7Ck9iamVjdC5hc3NpZ24oRCx7Itis2LHYryDYtNmH2LHZiiDZg9in2YXZhDog2KfZgdiq2KrYp9it2Yog2YjZiNin2LHYryDZiNi1',
'2KfYr9ixINmI2K7Yqtin2YXZiiDZiNiq2KfZhNmBIjogIkZ1bGwgbW9udGhseSBzdG9ja3Rha2U6IG9wZW5pbmcsIGluLCBvdXQsIGNsb3NpbmcsIGRhbWFn',
'ZWQiLCAi2KrZgtix2YrYsSDYrdix2YPYp9iqINin2YTYtNmH2LEiOiAiTW9udGhseSBtb3ZlbWVudHMgcmVwb3J0IiwgItmF2YTYrti1INin2YTYtNmH2LEi',
'OiAiTW9udGggc3VtbWFyeSIsICLYp9iz2KrZhdin2LHYqSDYudmH2K/YqSDYtNiu2LXZitipIjogIlBlcnNvbmFsIGN1c3RvZHkgZm9ybSIsICLYp9mE2KzY',
'sdivINin2YTYtNmH2LHZiiDYp9mE2YPYp9mF2YQg2YrYqNiv2KMg2YXZhiDYr9mK2LPZhdio2LEgMjAyNiAo2LHYtdmK2K8g2KPZiNmEINin2YTZhdiv2Kkg',
'MzAg2YbZiNmB2YXYqNixKS4g2KfYrtiq2LEg2K/Zitiz2YXYqNixINij2Ygg2KjYudiv2YciOiAiRnVsbCBtb250aGx5IHN0b2NrdGFrZSBzdGFydHMgaW4g',
'RGVjZW1iZXIgMjAyNiAob3BlbmluZyBiYWxhbmNlIDMwIE5vdmVtYmVyKS4gUGljayBEZWNlbWJlciBvciBsYXRlciIsICLYp9mE2LHYtdmK2K8g2KfZhNin',
'2YHYqtiq2KfYrdmKICjYqNiv2YjZhiDYp9mE2KrYp9mE2YEpIjogIk9wZW5pbmcgYmFsYW5jZSAoZXhjbHVkaW5nIGRhbWFnZWQpIiwgItin2YTYsdi12YrY',
'ryDYp9mE2KfZgdiq2KrYp9it2YoiOiAiT3BlbmluZyBiYWxhbmNlIiwgItmI2KfYsdivIjogIkluIiwgIti12KfYr9ixIjogIk91dCIsICLYp9mE2LHYtdmK',
'2K8g2KfZhNiu2KrYp9mF2YoiOiAiQ2xvc2luZyBiYWxhbmNlIiwgItiq2KfZhNmBINin2YTYtNmH2LEiOiAiRGFtYWdlZCB0aGlzIG1vbnRoIiwgItil2KzZ',
'hdin2YTZiiDYp9mE2KrYp9mE2YEg2KLYrtixINin2YTYtNmH2LEiOiAiVG90YWwgZGFtYWdlZCBhdCBtb250aCBlbmQiLCAi2KfZhNil2KzZhdin2YTZiiI6',
'ICJUb3RhbCIsICLYqNmG2K8iOiAibGluZXMiLCAi2KfZhNis2LHYryDYp9mE2YPYp9mF2YQiOiAiRnVsbCBzdG9ja3Rha2UiLCAi2KfZhNix2LXZitivINin',
'2YTYp9mB2KrYqtin2K3ZiiDZiNin2YTYrtiq2KfZhdmKINmH2Ygg2KfZhNmF2KrYp9itINmB2YLYtyAo2KjYr9mI2YYg2KfZhNiq2KfZhNmBKSI6ICJvcGVu',
'aW5nIGFuZCBjbG9zaW5nIGFyZSBhdmFpbGFibGUgc3RvY2sgb25seSAoZXhjbHVkaW5nIGRhbWFnZWQpIiwgItin2YTYudmG2KfYtdixINin2YTYqtin2YTZ',
'gdipINiu2YTYp9mEINin2YTYtNmH2LEiOiAiRGFtYWdlZCBpdGVtcyBkdXJpbmcgdGhlIG1vbnRoIiwgItmE2Kcg2KrZiNis2K8g2LnZh9ivINmF2YHYqtmI',
'2K3YqSI6ICJObyBvcGVuIGN1c3RvZHkiLCAi2KfZhNi52YfYr9ipINin2YTYtNiu2LXZitipIjogIlBlcnNvbmFsIGN1c3RvZHkiLCAi2YPZiNivINin2YTY',
'o9iv2KfYqSI6ICJUb29sIGNvZGUiLCAi2KrYp9ix2YrYriDYp9mE2LXYsdmBIjogIklzc3VlIGRhdGUiLCAi2YXZiNi52K8g2KfZhNil2LHYrNin2LkiOiAi',
'UmV0dXJuIGR1ZSIsICLYo9mC2LEg2KPZhtinIjogIkksIiwgItio2KfYs9iq2YTYp9mFINin2YTYo9iv2YjYp9iqINmI2KfZhNmF2LnYr9in2Kog2KfZhNmF',
'2KjZitmG2Kkg2KPYudmE2KfZhyDYqNit2KfZhNipINiz2YTZitmF2KnYjCDZiNij2KrYudmH2K8g2KjYp9mE2YXYrdin2YHYuNipINi52YTZitmH2Kcg2YjY',
'pdi52KfYr9iq2YfYpyDYudmG2K8g2KfZhNi32YTYqCDYo9mIINi52YbYryDYp9mG2KrZh9in2KEg2KfZhNi52YXZhNiMINmI2KPYqtit2YXZhCDZhdiz2KTZ',
'iNmE2YrYqSDZgdmC2K/Zh9inINij2Ygg2KrZhNmB2YfYpyI6ICJhY2tub3dsZWRnZSByZWNlaXZpbmcgdGhlIHRvb2xzIGFuZCBlcXVpcG1lbnQgbGlzdGVk',
'IGFib3ZlIGluIGdvb2QgY29uZGl0aW9uLCBhbmQgdW5kZXJ0YWtlIHRvIHRha2UgY2FyZSBvZiB0aGVtIGFuZCByZXR1cm4gdGhlbSBvbiByZXF1ZXN0IG9y',
'IGF0IHRoZSBlbmQgb2Ygd29yaywgYW5kIGFjY2VwdCByZXNwb25zaWJpbGl0eSBmb3IgdGhlaXIgbG9zcyBvciBkYW1hZ2UiLCAi2KfZhNmF2LPYqtmE2YUi',
'OiAiUmVjZWl2ZXIiLCAi2KfZhNi02K7YtSI6ICJQZXJzb24iLCAi2YPZhCDYo9i12K3Yp9ioINin2YTYudmH2K/YqSI6ICJBbGwgY3VzdG9keSBob2xkZXJz',
'IiwgItin2YTYo9i12YbYp9mBINin2YTZhNmKINmE2YfYpyDYsdi12YrYryDYo9mIINit2LHZg9ipINmB2YLYtyI6ICJPbmx5IGl0ZW1zIHdpdGggYmFsYW5j',
'ZSBvciBtb3ZlbWVudCIsICLZhtiz2K4g2YTZhNi12YLZhyDZgdmKIFdvcmQiOiAiQ29weSB0byBwYXN0ZSBpbnRvIFdvcmQiLCAi2KrZhSDYp9mE2YbYs9iu',
'LiDYp9mE2LXZgtmHINmB2YogV29yZCI6ICJDb3BpZWQuIFBhc3RlIGl0IGludG8gV29yZCIsICLYqti52LDYsSDYp9mE2YbYs9iuLiDYrdiv2K8g2KfZhNis',
'2K/ZiNmEINmI2KfZhtiz2K7ZhyDZitiv2YjZitmL2KciOiAiQ291bGQgbm90IGNvcHkuIFNlbGVjdCB0aGUgdGFibGUgYW5kIGNvcHkgaXQgbWFudWFsbHki',
'LCAi2KfZhNiz2YbZiNin2Kog2KfZhNiz2KfYqNmC2KkiOiAiUHJldmlvdXMgeWVhcnMiLCAi2LPZhtipIDIwMjYg2YXYr9mF2KzYqS4g2KrZgtiv2LEg2KrY',
'ttmK2YEg2LPZhtmI2KfYqiDZgtio2YTZh9inINmE2KrYuNmH2LEg2YHZiiDYp9mE2YTZiNit2Kkg2YjYqtmC2LHZitixINin2YTYp9iz2KrZh9mE2KfZgyDZ',
'iNin2YTYs9is2YQg2YjYqtmC2KfYsdmK2LEg2KfZhNit2LHZg9in2KoiOiAiMjAyNiBpcyBidWlsdCBpbi4gWW91IGNhbiBhZGQgZWFybGllciB5ZWFycyB0',
'byBzaG93IGluIHRoZSBkYXNoYm9hcmQsIGNvbnN1bXB0aW9uIHJlcG9ydCwgbG9nIGFuZCBtb3ZlbWVudCByZXBvcnRzIiwgItmB2Yog2YjYtti5INin2YTY',
'tNmK2Ko6INij2LbZgSDYqtin2KggSGlzdG9yeV8yMDI1INio2YbZgdizINiq2LHYqtmK2Kgg2KPYudmF2K/YqSBIaXN0b3J5XzIwMjYiOiAiSW4gc2hlZXQg',
'bW9kZTogYWRkIGEgSGlzdG9yeV8yMDI1IHRhYiB3aXRoIHRoZSBzYW1lIGNvbHVtbnMgYXMgSGlzdG9yeV8yMDI2IiwgItit2LHZg9ipIjogIm1vdmVtZW50',
'cyIsICLZhNinINiq2YjYrNivINiz2YbZiNin2Kog2LPYp9io2YLYqSDYqNi52K8iOiAiTm8gcHJldmlvdXMgeWVhcnMgeWV0IiwgItit2LDZgSI6ICJEZWxl',
'dGUiLCAi2KfYs9iq2YrYsdin2K8g2LPZhtipINmF2YYg2YXZhNmBIENTViI6ICJJbXBvcnQgYSB5ZWFyIGZyb20gYSBDU1YgZmlsZSIsICLYp9mE2KPYudmF',
'2K/YqSDYp9mE2YXYt9mE2YjYqNipIjogIlJlcXVpcmVkIGNvbHVtbnMiLCAi2KPZiCI6ICJvciIsICLZiNin2K7YqtmK2KfYsdmKIjogIm9wdGlvbmFsIiwg',
'Itin2YTYs9mG2YjYp9iqINin2YTYs9in2KjZgtipINmE2YTZhdi52YTZiNmF2KfYqiDZiNin2YTYqtmC2KfYsdmK2LEg2YHZgti3INmI2YTYpyDYqti62YrY',
'sSDYp9mE2KPYsdi12K/YqSI6ICJQcmV2aW91cyB5ZWFycyBhcmUgZm9yIGluZm9ybWF0aW9uIGFuZCByZXBvcnRzIG9ubHkgYW5kIGRvIG5vdCBjaGFuZ2Ug',
'YmFsYW5jZXMiLCAi2YHZiiDZiNi22Lkg2KfZhNi02YrYqjog2KPYttmBINiq2KfYqCI6ICJJbiBzaGVldCBtb2RlOiBhZGQgYSB0YWIiLCAi2KjZhtmB2LMg',
'2KrYsdiq2YrYqCDYo9i52YXYr9ipIjogIndpdGggdGhlIHNhbWUgY29sdW1ucyBhcyIsICLZiNmH2YrYuNmH2LEg2KrZhNmC2KfYptmK2YvYpyI6ICJhbmQg',
'aXQgd2lsbCBhcHBlYXIgYXV0b21hdGljYWxseSIsICLYp9mE2YXZhNmBINmB2KfYttmKIjogIlRoZSBmaWxlIGlzIGVtcHR5IiwgItin2YTZhdmE2YEg2YTY',
'p9iy2YUg2YrYrdiq2YjZiiDYo9i52YXYr9ipOiDYp9mE2KrYp9ix2YrYriDZiNin2YTYrdix2YPYqSDZiNin2YTYtdmG2YEg2YjYp9mE2YPZhdmK2KkiOiAi',
'VGhlIGZpbGUgbXVzdCBjb250YWluIGNvbHVtbnM6IGRhdGUsIGV2ZW50LCBpdGVtIGFuZCBxdWFudGl0eSIsICLZhdinINmB2YrYtCDYtdmB2YjZgSDYtdin',
'2YTYrdipLiDYp9mE2KrZiNin2LHZitiuINmE2KfYstmFINiq2YPZiNmGINmC2KjZhCAyMDI2IjogIk5vIHZhbGlkIHJvd3MuIERhdGVzIG11c3QgYmUgYmVm',
'b3JlIDIwMjYiLCAi2KfYqtis2KfZh9mEIjogImlnbm9yZWQiLCAi2LXZgSDYutmK2LEg2LXYp9mE2K0iOiAiaW52YWxpZCByb3dzIiwgItiq2YUg2KfYs9iq',
'2YrYsdin2K8iOiAiSW1wb3J0ZWQiLCAi2YXYs9in2K3YqSDYp9mE2YXYqti12YHYrSDZhdmF2KrZhNim2KnYjCDYp9mE2LPZhtipINmE2YUg2KrZj9it2YHY',
'uCI6ICJCcm93c2VyIHN0b3JhZ2UgaXMgZnVsbCwgdGhlIHllYXIgd2FzIG5vdCBzYXZlZCIsICLYp9mE2K3YsNmBINmE2YUg2YrYqtmFIjogIkRlbGV0ZSBm',
'YWlsZWQifSk7Ck9iamVjdC5hc3NpZ24oRCx7Iti32KjYp9i52Kkg2YhXb3JkIjogIlByaW50ICYgV29yZCIsICLYp9mE2KXYudiv2KfYr9in2KoiOiAiU2V0',
'dGluZ3MiLCAi2KfZhNiq2YLYsdmK2LEg2KfZhNi02YfYsdmKIjogIk1vbnRobHkgcmVwb3J0IiwgItit2LHZg9ipINin2YTZhdiu2LLZhiDYrtmE2KfZhCDY',
'p9mE2LTZh9ixIjogIldhcmVob3VzZSBtb3ZlbWVudHMgaW4gdGhlIG1vbnRoIiwgItmI2LHZgtipINis2LHYryDZhNmE2KrYudio2KbYqSI6ICJCbGFuayBz',
'dG9ja3Rha2Ugc2hlZXQiLCAi2YbYqtmK2KzYqSDYrNmE2LPYqSDYp9mE2KzYsdivIjogIkNvdW50IHNlc3Npb24gcmVzdWx0IiwgItmB2LHZiNmC2KfYqiDY',
'p9mE2KzYsdivINiu2YTYp9mEINin2YTYtNmH2LEiOiAiQ291bnQgZGlmZmVyZW5jZXMgaW4gdGhlIG1vbnRoIiwgItij2LHYtdiv2Kkg2KLYrtixINin2YTY',
'tNmH2LEiOiAiTW9udGgtZW5kIGJhbGFuY2VzIiwgItij2YXZitmGINin2YTZhdiu2LLZhiI6ICJTdG9yZWtlZXBlciIsICLYp9mE2YXZh9mG2K/YsyDYp9mE',
'2YXYs9ik2YjZhCI6ICJSZXNwb25zaWJsZSBlbmdpbmVlciIsICLZhdiv2YrYsSDYp9mE2YXYrtin2LLZhiI6ICJXYXJlaG91c2UgbWFuYWdlciIsICLYp9mE',
'2YLYp9im2YUg2KjYp9mE2KzYsdivIjogIkNvdW50ZWQgYnkiLCAi2LTZh9ixIjogIk1vbnRoIiwgItiq2KfYsdmK2K4iOiAiRGF0ZSIsICLZhdiu2LLZhiI6',
'ICJXYXJlaG91c2UiLCAi2KfZhNit2LHZg9in2KoiOiAiTW92ZW1lbnRzIiwgItiq2LPZiNmK2KfYqiDYp9mE2KzYsdivIjogIkNvdW50IGFkanVzdG1lbnRz',
'IiwgItin2YTYo9i12YbYp9mBIjogIkl0ZW1zIiwgItmFIjogIiMiLCAi2LHYtdmK2K8g2KfZhNmG2LjYp9mFIjogIlN5c3RlbSBiYWxhbmNlIiwgItin2YTY',
'udiv2K8g2KfZhNmB2LnZhNmKIjogIkFjdHVhbCBjb3VudCIsICLZhdmE2KfYrdi42KfYqiI6ICJOb3RlcyIsICLZhdi32KfYqNmCIjogIk1hdGNoZWQiLCAi',
'2LLZitin2K/YqSI6ICJTdXJwbHVzIiwgIti52KzYsiI6ICJTaG9ydGFnZSIsICLYp9mE2KPYtdmG2KfZgSDYp9mE2KrZiiDYqtmFINis2LHYr9mH2KciOiAi',
'SXRlbXMgY291bnRlZCIsICLYp9mE2YbYqtmK2KzYqSI6ICJSZXN1bHQiLCAi2KfZhNij2LHYtdiv2KkiOiAiQmFsYW5jZXMiLCAi2KfZhNij2LHYtdiv2Kkg',
'2KrYqNiv2KMg2YXZhiDYr9mK2LPZhdio2LEgMjAyNiAo2LHYtdmK2K8g2KPZiNmEINin2YTZhdiv2KkgMzAg2YbZiNmB2YXYqNixKS4g2KfYrtiq2KfYsSDY',
'tNmH2LEg2YXZhiDYr9mK2LPZhdio2LEg2KPZiCDYqNi52K/ZhyI6ICJCYWxhbmNlcyBzdGFydCBpbiBEZWNlbWJlciAyMDI2IChvcGVuaW5nIGJhbGFuY2Ug',
'MzAgTm92ZW1iZXIpLiBQaWNrIERlY2VtYmVyIG9yIGxhdGVyIiwgItin2YTYtdix2YEiOiAiSXNzdWVzIiwgItmF2YTYrti1INin2YTYtNmH2LEgKNmD2YXZ',
'itin2KopIjogIk1vbnRoIHN1bW1hcnkgKHF1YW50aXRpZXMpIiwgItin2YTYqNmK2KfZhiI6ICJMaW5lIiwgItin2YTZhdi12LHZiNmBIjogIklzc3VlZCIs',
'ICLYp9mE2LHYtdmK2K8g2KfZhNit2KfZhNmKIjogIkN1cnJlbnQgYmFsYW5jZSIsICLYp9mE2K3Yp9mE2Kkg2KfZhNit2KfZhNmK2KkiOiAiQ3VycmVudCBz',
'dGF0dXMiLCAi2KPYtdmG2KfZgSDYtdmP2LHZgdiqINiu2YTYp9mEINin2YTYtNmH2LEg2YjYsdi12YrYr9mH2Kcg2KfZhNit2KfZhNmKINmG2KfZgti1Ijog',
'Ikl0ZW1zIGlzc3VlZCB0aGlzIG1vbnRoIHRoYXQgYXJlIG5vdyBsb3ciLCAi2KfZhNit2K8g2KfZhNij2K/ZhtmJIjogIk1pbmltdW0gbGV2ZWwiLCAi2KfZ',
'hNmF2YTYp9it2LjYqSI6ICJJc3N1ZSIsICLYudmH2K8g2KfZhNij2K/ZiNin2Kog2KfZhNmF2YHYqtmI2K3YqSDYrdin2YTZitmL2KciOiAiVG9vbHMgY3Vy',
'cmVudGx5IGluIGN1c3RvZHkiLCAi2YXZiNi52K8g2KfZhNil2LHYrNin2LkiOiAiUmV0dXJuIGR1ZSIsICLYp9mE2YXYs9iq2YTZhSI6ICJSZWNlaXZlciIs',
'ICLZhtmI2Lkg2KfZhNmI2LHZgtipIjogIlJlcG9ydCB0eXBlIiwgItiq2LXZgdmK2Kkg2KjYp9mE2YXZiNmC2LkiOiAiRmlsdGVyIGJ5IGxvY2F0aW9uIiwg',
'Itis2LHYryDYo9i52YXZiSAo2YXZhiDYutmK2LEg2YXYpyDZiti42YfYsSDYsdi12YrYryDYp9mE2YbYuNin2YUpIjogIkJsaW5kIGNvdW50IChoaWRlIHN5',
'c3RlbSBiYWxhbmNlKSIsICLYt9io2KfYudipIC8g2K3Zgdi4IFBERiI6ICJQcmludCAvIHNhdmUgYXMgUERGIiwgItiq2YbYstmK2YQgV29yZCI6ICJEb3du',
'bG9hZCBXb3JkIiwgItiq2YbYstmK2YQgRXhjZWwgKENTVikiOiAiRG93bmxvYWQgRXhjZWwgKENTVikiLCAi2KfYs9mFINin2YTYtNix2YPYqSI6ICJDb21w',
'YW55IG5hbWUiLCAi2KfYs9mFINin2YTYqNix2YbYp9mF2KwiOiAiQXBwIG5hbWUiLCAi2YTZiNis2Ygg2KfZhNi02LHZg9ipIjogIkNvbXBhbnkgbG9nbyIs',
'ICLZhNmFINmK2KrZhSDYsdmB2Lkg2YTZiNis2Ygg2KjYudivIjogIk5vIGxvZ28gdXBsb2FkZWQgeWV0IiwgItin2K7YqtmK2KfYsSDYtdmI2LHYqSDYp9mE',
'2YTZiNis2YgiOiAiQ2hvb3NlIGxvZ28gaW1hZ2UiLCAi2K3YsNmBINin2YTZhNmI2KzZiCI6ICJSZW1vdmUgbG9nbyIsICLYqNmK2LjZh9ixINmB2Yog2KfZ',
'hNmC2KfYptmF2Kkg2YjZgdmKINin2YTYqtmC2KfYsdmK2LEg2KfZhNmF2LfYqNmI2LnYqSDZiNmF2YTZgSBXb3JkIjogIlNob3duIGluIHRoZSBtZW51LCBw',
'cmludGVkIHJlcG9ydHMgYW5kIHRoZSBXb3JkIGZpbGUiLCAi2KrZhSDYrdmB2Lgg2KfZhNmE2YjYrNmIIjogIkxvZ28gc2F2ZWQiLCAi2YTYpyDZitmF2YPZ',
'hiDYp9mE2KXZhNi62KfYoTog2KfZhNmD2YXZitipINiv2Yog2KfYqti12LHZgdiqINio2LnYryDZg9iv2Ycg2YjYp9mE2LHYtdmK2K8g2YfZitio2YLZiSDY',
'qNin2YTYs9in2YTYqCI6ICJDYW5ub3QgY2FuY2VsOiB0aGlzIHF1YW50aXR5IHdhcyB1c2VkIHNpbmNlLCBhbmQgdGhlIGJhbGFuY2Ugd291bGQgZ28gbmVn',
'YXRpdmUifSk7Ck9iamVjdC5hc3NpZ24oRCx7Itiq2K7YtdmK2LUg2KfZhNmI2KfYrNmH2KkiOiAiQ3VzdG9taXplIGludGVyZmFjZSIsICLYo9mKINiq2LrZ',
'itmK2LEg2KjZitiq2LfYqNmCINmB2YjYsdmL2Kcg2YjYqNmK2KrYrdmB2Lgg2YXYuSDYpdi52K/Yp9iv2KfYqtmDLiDYp9mE2LXZiNixINio2KrYqtit2YHY',
'uCDYudmE2Ykg2KfZhNis2YfYp9iyINiv2Ycg2KjYsy4iOiAiQ2hhbmdlcyBhcHBseSBpbnN0YW50bHkgYW5kIGFyZSBzYXZlZCB3aXRoIHlvdXIgc2V0dGlu',
'Z3MuIFBob3RvcyBhcmUga2VwdCBvbiB0aGlzIGRldmljZSBvbmx5LiIsICLYp9mE2YXYuNmH2LEiOiAiQXBwZWFyYW5jZSIsICLYqtmE2YLYp9im2YoiOiAi',
'QXV0byIsICLZgdin2KrYrSI6ICJMaWdodCIsICLYr9in2YPZhiI6ICJEYXJrIiwgItmF2LHZititIjogIkNvbWZvcnRhYmxlIiwgItmF2LbYutmI2LciOiAi',
'Q29tcGFjdCIsICLZhNmI2YYg2KfZhNiq2YXZitmK2LIg2YjYp9mE2KPYstix2KfYsSI6ICJBY2NlbnQgYW5kIGJ1dHRvbnMgY29sb3IiLCAi2YTZiNmGINin',
'2YTZhdiu2LLZhiDYp9mE2KPZiNmEIjogIldhcmVob3VzZSAxIGNvbG9yIiwgItmE2YjZhiDYp9mE2YXYrtiy2YYg2KfZhNiq2KfZhtmKIjogIldhcmVob3Vz',
'ZSAyIGNvbG9yIiwgItmE2YjZhiDYp9mE2YLYp9mK2YXYqSDYp9mE2KzYp9mG2KjZitipIjogIlNpZGViYXIgY29sb3IiLCAi2KfZhNij2YTZiNin2YYg2KfZ',
'hNij2LXZhNmK2KkiOiAiRGVmYXVsdCBjb2xvcnMiLCAi2K3YrNmFINin2YTYrti3INmI2KfZhNi52YbYp9i12LEiOiAiRm9udCBhbmQgZWxlbWVudCBzaXpl',
'IiwgItin2LPYqtiv2KfYsdipINin2YTYstmI2KfZitinIjogIkNvcm5lciByb3VuZG5lc3MiLCAi2KfZhNiu2YTZgdmK2KkiOiAiQmFja2dyb3VuZCIsICLY',
'sdiz2YUg2YXYqtit2LHZgyAo2LTZhdizINiq2LTYsdmCINmI2KrYutix2KgpIjogIkFuaW1hdGVkIHNjZW5lIChzdW5yaXNlIGFuZCBzdW5zZXQpIiwgIti1',
'2YjYsSDYrdmC2YrZgtmK2KkiOiAiUmVhbCBwaG90b3MiLCAi2KjYr9mI2YYg2K7ZhNmB2YrYqSI6ICJObyBiYWNrZ3JvdW5kIiwgItiq2LrYt9mK2Kkg2KfZ',
'hNiu2YTZgdmK2KkgKNmE2YTZiNi22YjYrSkiOiAiQmFja2dyb3VuZCB2ZWlsIChmb3IgY2xhcml0eSkiLCAi2LnYqtin2YXYqSDYp9mE2YPYsdmI2KoiOiAi',
'Q2FyZCBvcGFjaXR5IiwgIti12KjYp9itICg1IOKAkyA4KSI6ICJNb3JuaW5nICg1IOKAkyA4KSIsICLZhtmH2KfYsSAoOCDigJMgNDozMCkiOiAiRGF5ICg4',
'IOKAkyA0OjMwKSIsICLYutix2YjYqCAoNDozMCDigJMgNykiOiAiU3Vuc2V0ICg0OjMwIOKAkyA3KSIsICLZhNmK2YQgKDcg4oCTIDUpIjogIk5pZ2h0ICg3',
'IOKAkyA1KSIsICLZhNinINiq2YjYrNivINi12YjYsdipIjogIk5vIHBob3RvIiwgItiq2LrZitmK2LEiOiAiQ2hhbmdlIiwgItix2YHYuSDYtdmI2LHYqSI6',
'ICJVcGxvYWQgcGhvdG8iLCAi2KfZhNmC2KfZitmF2Kkg2KfZhNis2KfZhtio2YrYqSI6ICJTaWRlYmFyIiwgIti52YbYp9i12LEg2YTZiNit2Kkg2KfZhNiq',
'2K3Zg9mFIjogIkRhc2hib2FyZCB3aWRnZXRzIiwgItij2LHZgtin2YUg2KfZhNmF2YTYrti1INin2YTYrtmF2LPYqSI6ICJGaXZlIHN1bW1hcnkgbnVtYmVy',
'cyIsICLYtdit2Kkg2KfZhNmF2K7YstmI2YYgKNin2YTYrtiy2KfZhtin2KopIjogIlN0b2NrIGhlYWx0aCAodGFua3MpIiwgItit2KfZhNipINin2YTYo9i1',
'2YbYp9mBICjYp9mE2K/Yp9im2LHYqSkiOiAiSXRlbSBzdGF0dXMgKGRvbnV0KSIsICLYp9mE2K3YsdmD2Kkg2KfZhNi02YfYsdmK2KkiOiAiTW9udGhseSBt',
'b3ZlbWVudCIsICLYqti52K/ZitmEINij2Yog2YPZhNmF2Kkg2YHZiiDYp9mE2KjYsdmG2KfZhdisIjogIkVkaXQgYW55IHRleHQgaW4gdGhlIGFwcCIsICLZ',
'iNi22Lkg2KrYudiv2YrZhCDYp9mE2YbYtdmI2LUiOiAiVGV4dCBlZGl0IG1vZGUiLCAi2YTYpyDYqtmI2KzYryDYqti52K/ZitmE2KfYqiDYudmE2Ykg2KfZ',
'hNmG2LXZiNi1IjogIk5vIHRleHQgZWRpdHMiLCAi2KfYs9iq2LHYrNin2LkiOiAiUmVzdG9yZSIsICLYpdi52KfYr9ipINi22KjYtyDZg9mEINin2YTYqtiu',
'2LXZiti1IjogIlJlc2V0IGFsbCBjdXN0b21pemF0aW9uIiwgItin2LbYuti32Yog2KrYp9mG2Yog2YTZhNiq2KPZg9mK2K8iOiAiUHJlc3MgYWdhaW4gdG8g',
'Y29uZmlybSIsICLYrtmE2YHZitipINin2YTYtNmF2LMiOiAiU3VuIGJhY2tncm91bmQifSk7Ck9iamVjdC5hc3NpZ24oRCx7Itin2YTZhdiz2KrYrtiv2YXZ',
'iNmGINmI2KfZhNi12YTYp9it2YrYp9iqIjogIlVzZXJzIGFuZCBwZXJtaXNzaW9ucyIsICLYqtiz2KzZitmEINin2YTYr9iu2YjZhCI6ICJTaWduIGluIiwg',
'Itin2YTZhdiz2KrYrtiv2YUiOiAiVXNlciIsICLYp9mE2LHZgtmFINin2YTYs9ix2YoiOiAiUElOIiwgItiv2K7ZiNmEIjogIlNpZ24gaW4iLCAi2KrYs9is',
'2YrZhCDYrtix2YjYrCI6ICJTaWduIG91dCIsICLYqti62YrZitixINin2YTYsdmC2YUg2KfZhNiz2LHZiiI6ICJDaGFuZ2UgUElOIiwgItmF2K/ZitixIjog',
'IkFkbWluIiwgItij2YXZitmGINmF2K7YstmGIjogIlN0b3Jla2VlcGVyIiwgItmF2LTYp9mH2K/YqSDZgdmC2LciOiAiVmlldyBvbmx5IiwgItin2YTYtdmE',
'2KfYrdmK2KkiOiAiUm9sZSIsICLYpdi22KfZgdipIjogIkFkZCIsICLYpdmG2LTYp9ihINit2LPYp9ioINin2YTZhdiv2YrYsSI6ICJDcmVhdGUgYWRtaW4g',
'YWNjb3VudCIsICLYsdmC2YUg2LPYsdmKINis2K/ZitivIjogIk5ldyBQSU4iLCAi2KzYp9ix2Yog2KfZhNiq2K3ZhdmK2YTigKYiOiAiTG9hZGluZ+KApiIs',
'ICLYp9mE2LHZgtmFINin2YTYs9ix2Yog2LrZhNi3IjogIldyb25nIFBJTiIsICLYo9mG2KoiOiAiWW91IiwgItil2LrZhNin2YIiOiAiQ2xvc2UiLCAi2KXZ',
'hNi62KfYoSI6ICJDYW5jZWwifSk7Ck9iamVjdC5hc3NpZ24oRCx7Itis2LHYryDYp9mE2LnYr9ipIjogIlRvb2xzIGludmVudG9yeSIsICLYqNit2Ksg2KjY',
'p9mE2YPZiNivINij2Ygg2KfZhNi12YbZgSDYo9mIINin2YTZhtmI2Lkg2KPZiCDYp9mE2YXZiNmC2LkiOiAiU2VhcmNoIGJ5IGNvZGUsIGl0ZW0sIG1vZGVs',
'IG9yIGxvY2F0aW9uIiwgItin2LPYqtmK2LHYp9ivINmC2KfYptmF2KkiOiAiSW1wb3J0IGxpc3QiLCAiKyDYt9mC2YUgLyDZgti32LnYqSI6ICIrIFNldCAv',
'IHBpZWNlIiwgIti32KjYp9i52Kkg2YXZhNi12YLYp9iqIFFSIjogIlByaW50IFFSIGxhYmVscyIsICLYt9io2KfYudipINmI2LHZgtipINin2YTYrNix2K8i',
'OiAiUHJpbnQgY291bnQgc2hlZXQiLCAi2YXZhNi12YLYp9iqIFFSIChXb3JkKSI6ICJRUiBsYWJlbHMgKFdvcmQpIiwgItmI2LHZgtipINin2YTYrNix2K8g',
'KFdvcmQpIjogIkNvdW50IHNoZWV0IChXb3JkKSIsICLYt9mC2YUgLyDZiNit2K/YqSI6ICJzZXQgLyB1bml0IiwgItmC2LfYudipIjogInBpZWNlcyIsICLZ',
'gdmKINin2YTYudmH2K/YqSI6ICJpbiBjdXN0b2R5IiwgItin2YTYt9mC2YUgLyDYp9mE2YbZiNi5IjogIlNldCAvIG1vZGVsIiwgIti52K/YryDYp9mE2YLY',
't9i5IjogIlBpZWNlcyIsICLZhdiq2KfYrSI6ICJBdmFpbGFibGUiLCAi2KfZhNiq2YjZgdixIjogIkF2YWlsYWJpbGl0eSIsICLYqtiz2YTZitmFINi52YfY',
'r9ipIjogIkhhbmQgb3ZlciIsICLYqti52K/ZitmEIjogIkVkaXQiLCAi2K3Zgdi4INi12YjYsdipIFFSIjogIlNhdmUgUVIgaW1hZ2UiLCAi2LfYqNin2LnY',
'qSDYp9mE2YXZhNi12YIiOiAiUHJpbnQgbGFiZWwiLCAi2K3YsNmBIjogIkRlbGV0ZSIsICLYudiv2K8g2KfZhNmC2LfYuSDZgdmKINin2YTYt9mC2YUiOiAi',
'UGllY2VzIGluIHNldCIsICLYudiv2K8g2KfZhNij2LfZgtmFINin2YTZhdiq2LfYp9io2YLYqSI6ICJJZGVudGljYWwgc2V0cyIsICLZhdit2KrZiNmK2KfY',
'qiDYp9mE2LfZgtmFOiI6ICJTZXQgY29udGVudHM6IiwgIti32YLZhSAvINmC2LfYudipINis2K/Zitiv2KkiOiAiTmV3IHNldCAvIHBpZWNlIiwgItin2YTZ',
'htmI2LkgLyDYp9mE2YXZiNiv2YrZhCAvINix2YLZhSDYp9mE2LfZgtmFIjogIlR5cGUgLyBtb2RlbCAvIHNldCBuby4iLCAi2YXYrdiq2YjZitin2Kog2KfZ',
'hNi32YLZhSAo2KfZhNmF2YLYp9iz2KfYqiDYo9mIINin2YTYqNmG2YjYrykiOiAiU2V0IGNvbnRlbnRzIChzaXplcyBvciBpdGVtcykiLCAi2KfYs9iq2YrY',
'sdin2K8g2YLYp9im2YXYqSDYp9mE2LnYr9ipIjogIkltcG9ydCB0b29scyBsaXN0IiwgItin2K7YqtmK2KfYsSDZhdmE2YEgQ1NWIjogIkNob29zZSBDU1Yg',
'ZmlsZSIsICLYqtit2YXZitmEINmG2YXZiNiw2Kwg2KzYp9mH2LIiOiAiRG93bmxvYWQgdGVtcGxhdGUiLCAi2YXYudin2YrZhtipIjogIlByZXZpZXciLCAi',
'2KfYs9iq2YrYsdin2K8g2KfZhNii2YYiOiAiSW1wb3J0IG5vdyIsICLZhdmE2LXZgtin2KogUVIg2YTZhNi52K/YqSI6ICJUb29sIFFSIGxhYmVscyIsICLZ',
'gtin2KbZhdipINin2YTYrNix2K8iOiAiSW52ZW50b3J5IGxpc3QiLCAi2KfZhNi52K/YryDYp9mE2YHYudmE2YoiOiAiQWN0dWFsIGNvdW50IiwgItmF2YTY',
'p9it2LjYp9iqINin2YTYrNix2K8iOiAiQ291bnQgbm90ZXMiLCAi2YTYpyDYqtmI2KzYryDYudiv2Kkg2KjYudivLiDYp9iz2KrZiNix2K/ZiiDYp9mE2YLY',
'p9im2YXYqSDYo9mIINij2LbZitmB2Yog2LfZgtmFIjogIk5vIHRvb2xzIHlldC4gSW1wb3J0IGEgbGlzdCBvciBhZGQgYSBzZXQifSk7CmNvbnN0IEFSPSdb',
'XFx1MDYyMS1cXHUwNjUyXScscmU9bmV3IFJlZ0V4cCgnKD88IScrQVIrJykoJytPYmplY3Qua2V5cyhEKS5zb3J0KChhLGIpPT5iLmxlbmd0aC1hLmxlbmd0',
'aCkubWFwKGs9PmsucmVwbGFjZSgvWy4qKz9eJHt9KCl8W1xdXFxdL2csJ1xcJCYnKSkuam9pbignfCcpKycpKD8hJytBUisnKScsJ2cnKTsKbGV0IGxhbmc9',
'J2FyJzt0cnl7bGFuZz1sb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItbGFuZycpfHwnYXInfWNhdGNoKGUpe30KY29uc3QgVD1zPT5sYW5nPT09J2VuJz9TdHJp',
'bmcocykucmVwbGFjZShyZSxtPT5EW21dKS5yZXBsYWNlKC/YjC9nLCcsJykucmVwbGFjZSgvwqsvZywnIicpLnJlcGxhY2UoL8K7L2csJyInKTpzOwpmdW5j',
'dGlvbiB0cihuKXsKICBpZihuLm5vZGVUeXBlPT09Myl7Y29uc3QgdD1UKG4ubm9kZVZhbHVlKTtpZih0IT09bi5ub2RlVmFsdWUpbi5ub2RlVmFsdWU9dDty',
'ZXR1cm59CiAgaWYobi5ub2RlVHlwZSE9PTF8fG4udGFnTmFtZT09PSdTQ1JJUFQnfHxuLnRhZ05hbWU9PT0nU1RZTEUnfHxuLnRhZ05hbWU9PT0nVEVYVEFS',
'RUEnKXJldHVybjsKICBmb3IoY29uc3QgYSBvZiBbJ3BsYWNlaG9sZGVyJywndGl0bGUnLCdhcmlhLWxhYmVsJ10paWYobi5oYXNBdHRyaWJ1dGUoYSkpe2Nv',
'bnN0IHY9bi5nZXRBdHRyaWJ1dGUoYSksdD1UKHYpO2lmKHQhPT12KW4uc2V0QXR0cmlidXRlKGEsdCl9CiAgbi5jaGlsZE5vZGVzLmZvckVhY2godHIpOwp9',
'CmNvbnN0IGRpcj0oKT0+e2RvY3VtZW50LmRvY3VtZW50RWxlbWVudC5kaXI9bGFuZz09PSdlbic/J2x0cic6J3J0bCc7ZG9jdW1lbnQuZG9jdW1lbnRFbGVt',
'ZW50Lmxhbmc9bGFuZ307Cm5ldyBNdXRhdGlvbk9ic2VydmVyKGxpc3Q9PntpZihsYW5nIT09J2VuJylyZXR1cm47Zm9yKGNvbnN0IG0gb2YgbGlzdCl7aWYo',
'bS50eXBlPT09J2NoYXJhY3RlckRhdGEnKXRyKG0udGFyZ2V0KTtlbHNlIG0uYWRkZWROb2Rlcy5mb3JFYWNoKHRyKX19KS5vYnNlcnZlKGRvY3VtZW50LmJv',
'ZHkse2NoaWxkTGlzdDp0cnVlLHN1YnRyZWU6dHJ1ZSxjaGFyYWN0ZXJEYXRhOnRydWV9KTsKd2luZG93LkJCTD17dDpULGdldCBsYW5nKCl7cmV0dXJuIGxh',
'bmd9LHRvZ2dsZSgpe2xhbmc9bGFuZz09PSdlbic/J2FyJzonZW4nO3RyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbSgnYmItbGFuZycsbGFuZyl9Y2F0Y2goZSl7',
'fWRpcigpfX07CmRpcigpOwp9KSgpOwo8L3NjcmlwdD4KPHNjcmlwdD4KKCgpPT57CmNvbnN0ICQ9KHMscj1kb2N1bWVudCk9PnIucXVlcnlTZWxlY3Rvcihz',
'KSwkJD0ocyxyPWRvY3VtZW50KT0+Wy4uLnIucXVlcnlTZWxlY3RvckFsbChzKV07CmNvbnN0IGVzYz12PT5TdHJpbmcodj8/JycpLnJlcGxhY2UoL1smPD4i',
'J10vZyxjPT4oeycmJzonJmFtcDsnLCc8JzonJmx0OycsJz4nOicmZ3Q7JywnIic6JyZxdW90OycsIiciOicmIzM5Oyd9W2NdKSk7CmNvbnN0IG51bT12PT5O',
'dW1iZXIodil8fDAsZm10PXY9Pm51bSh2KS50b0xvY2FsZVN0cmluZygnZW4tVVMnLHttYXhpbXVtRnJhY3Rpb25EaWdpdHM6Mn0pOwpjb25zdCBCQVNFPUpT',
'T04ucGFyc2UoJCgnI2Jhc2UnKS50ZXh0Q29udGVudCksR1M9d2luZG93Lmdvb2dsZT8uc2NyaXB0Py5ydW4sV0g9WydBQkVTTycsJ0FFU08nXSxMRUFEPTI7',
'CmNvbnN0IFRZUEVTPXsnSXNzdWUnOlsn2LXYsdmBJywtMV0sJ1JlY2VpcHQnOlsn2KfYs9iq2YTYp9mFINio2LbYp9i52KknLDFdLCdTaGlwbWVudCBSZWNl',
'aXB0JzpbJ9in2LPYqtmE2KfZhSDYtNit2YbYqScsMV0sJ1RyYW5zZmVyJzpbJ9iq2K3ZiNmK2YQg2KjZitmGINin2YTZhdiu2LLZhtmK2YYnLDBdLCdUcmFu',
'c2ZlciBPdXQnOlsn2KrYrdmI2YrZhCDYtdin2K/YsScsLTFdLCdUcmFuc2ZlciBJbic6WyfYqtit2YjZitmEINmI2KfYsdivJywxXSwnUmV0dXJuIHRvIFN0',
'b2NrJzpbJ9il2LHYrNin2Lkg2LPZhNmK2YUg2YTZhNmF2K7YstmGJywxXSwnRGFtYWdlZCBSZXR1cm4nOlsn2KXYsdis2KfYuSDYqtin2YTZgScsMF0sJ1Jl',
'dHVybiBmb3IgSW5zcGVjdGlvbic6WyfYpdix2KzYp9i5INmE2YTZgdit2LUnLDBdLCdSZWxlYXNlIGZyb20gSW5zcGVjdGlvbic6WyfYrtix2YjYrCDZhdmG',
'INin2YTZgdit2LUnLDFdLCdSZXR1cm4gZm9yIFJlcGFpcic6WyfYpdix2KzYp9i5INmE2YTYpdi12YTYp9itJywwXSwnUmV0dXJuIGZyb20gUmVwYWlyJzpb',
'J9i52YjYr9ipINmF2YYg2KfZhNil2LXZhNin2K0nLDFdLCdEYW1hZ2VkIERpc3Bvc2FsJzpbJ9il2LnYr9in2YUgLyDYqtiv2YjZitixINiq2KfZhNmBJyww',
'XSwnU3RvY2sgQWRqdXN0bWVudCAoKyknOlsn2KrYs9mI2YrYqSDYrNix2K8g2KjYp9mE2LLZitin2K/YqScsMV0sJ1N0b2NrIEFkanVzdG1lbnQgKC0pJzpb',
'J9iq2LPZiNmK2Kkg2KzYsdivINio2KfZhNi52KzYsicsLTFdfTsKY29uc3QgdG5hbWU9dD0+VFlQRVNbdF0/LlswXXx8U3RyaW5nKHQ/PycnKS5yZXBsYWNl',
'KC9bPD4mIiddL2csJycpOwpjb25zdCBDT05EUz1bJ05ldyAvIFVudXNlZCcsJ1VzZWQgJiBXb3JraW5nJywnVW5kZXIgSW5zcGVjdGlvbicsJ1VuZGVyIFJl',
'cGFpcicsJ0RhbWFnZWQnXTsKY29uc3QgdG9kYXk9KCk9Pntjb25zdCBkPW5ldyBEYXRlKCk7cmV0dXJuIGQuZ2V0RnVsbFllYXIoKSsnLScrU3RyaW5nKGQu',
'Z2V0TW9udGgoKSsxKS5wYWRTdGFydCgyLCcwJykrJy0nK1N0cmluZyhkLmdldERhdGUoKSkucGFkU3RhcnQoMiwnMCcpfTsKbGV0IGJhc2VJdGVtcz1CQVNF',
'Lml0ZW1zLm1hcCgoW2lkLGNvZGUsbmFtZSx1bml0LG51LGxvY0EsbG9jQixtaW4sb3BlbkEsb3BlbkJdKT0+KHtpZCxjb2RlLG5hbWUsdW5pdCxudSxsb2NB',
'LGxvY0IsbWluLG9wZW5BLG9wZW5CfSkpOwpsZXQgYmFzZVR4PUJBU0UudHgubWFwKCh0LGspPT4oey4uLnQsaWQ6J3NoZWV0JytrLHNoZWV0OnRydWUsYXQ6',
'a30pKTsKY29uc3QgcGFkMj1uPT5TdHJpbmcobikucGFkU3RhcnQoMiwnMCcpLGxhc3REYXk9KHksbSk9Pm5ldyBEYXRlKERhdGUuVVRDKHksbSwwKSkuZ2V0',
'VVRDRGF0ZSgpOwpjb25zdCBPRDA9QkFTRS5vcGVuRGF0ZXx8JzIwMjYtMTEtMzAnOwovLyBhbiBhcmNoaXZlZCBsaW5lIGRhdGVkIGFmdGVyIHRoZSBvcGVu',
'aW5nIGNvdW50IGlzIGEgZGF5L21vbnRoIHR5cG8gKGUuZy4gMjAyNi0xMi0wOCA9IDEyIEF1Zyk6IHN3YXAgdGhlbSBiYWNrIHdoZW4gdGhhdCBnaXZlcyBh',
'IHZhbGlkIGVhcmxpZXIgZGF0ZQpjb25zdCBoZD0oZGF0ZSxtb250aCk9PntpZigvXlxkezR9LVxkezJ9LVxkezJ9JC8udGVzdChkYXRlKSl7aWYoZGF0ZT5P',
'RDAmJitkYXRlLnNsaWNlKDgsMTApPD0xMil7Y29uc3QgeT0rZGF0ZS5zbGljZSgwLDQpLHN3PXkrJy0nK2RhdGUuc2xpY2UoOCwxMCkrJy0nK2RhdGUuc2xp',
'Y2UoNSw3KTtpZihzdzw9T0QwJiYrc3cuc2xpY2UoNSw3KT49MSlyZXR1cm4gc3d9cmV0dXJuIGRhdGV9cmV0dXJuIG1vbnRoPjAmJm1vbnRoPD0xMj8nMjAy',
'Ni0nK3BhZDIobW9udGgpOicnfTsKY29uc3QgaGR4PWg9Pntjb25zdCBuPWhkKGguZGF0ZSxoLm1vbnRoKTtyZXR1cm4gey4uLmgsZGF0ZTpuLGZpeDpuIT09',
'aC5kYXRlJiYvXlxkezR9LVxkezJ9LVxkezJ9JC8udGVzdChoLmRhdGUpP2guZGF0ZTonJ319OwpsZXQgaGlzdD1CQVNFLmhpc3QubWFwKChbd2gsbW9udGgs',
'ZGF0ZSx0eXBlLGl0ZW0scXR5LHNlcmlhbCxsb2MscmVmXSk9Pih7Li4uaGR4KHt3aCxtb250aCxkYXRlfSksdHlwZSxpdGVtLHF0eSxzZXJpYWwsbG9jLHJl',
'ZixoaXN0OnRydWV9KSk7CmxldCBkYj1udWxsLGRsPW51bGwsb25saW5lPWZhbHNlLHJlYWR5PWZhbHNlLGZpcnN0PXRydWUsdmlldz0nZGFzaCcsZmlsdGVy',
'PScnLHN0cmVhbT1udWxsOwpjb25zdCBERUZCUkFORD17Y29tcGFueTonVG90YWxFbmVyZ2llcyAtIEJlbmJhbicsdGl0bGU6J1dhcmVob3VzZSBQcm8nLGxv',
'Z286Jyd9OwpsZXQgYnJhbmQ9ey4uLkRFRkJSQU5EfSxkaXJ0eT1mYWxzZTsKY29uc3QgbG9nb09rPWw9Pi9eZGF0YTppbWFnZVwvcG5nO2Jhc2U2NCxbQS1a',
'YS16MC05K1wvPV0rJC8udGVzdChsfHwnJyk/bDonJzsKY29uc3Qgc2V0QnJhbmQ9ZD0+e2NvbnN0IHNhdmVkVGl0bGU9U3RyaW5nKGQ/LnRpdGxlfHwnJyku',
'dHJpbSgpLHRpdGxlPSghc2F2ZWRUaXRsZXx8c2F2ZWRUaXRsZT09PSfZhdiu2KfYstmGINio2YbYqNin2YYnfHxzYXZlZFRpdGxlPT09J0JlbmJhbiBXTVMn',
'KT9ERUZCUkFORC50aXRsZTpzYXZlZFRpdGxlO2JyYW5kPXtjb21wYW55OmQ/LmNvbXBhbnl8fERFRkJSQU5ELmNvbXBhbnksdGl0bGUsbG9nbzpsb2dvT2so',
'ZD8ubG9nbykscHJlZnM6dHlwZW9mIGQ/LnByZWZzPT09J3N0cmluZyc/ZC5wcmVmczonJyx1c2Vyczp0eXBlb2YgZD8udXNlcnM9PT0nc3RyaW5nJz9kLnVz',
'ZXJzOicnfTtkb2N1bWVudC50aXRsZT1icmFuZC50aXRsZTt3aW5kb3cuX19wcmVmcz1icmFuZC5wcmVmczt3aW5kb3cuX191c2Vycz1icmFuZC51c2Vyczt3',
'aW5kb3cuQkJQJiZCQlAubG9hZCgpO3dpbmRvdy5CQlUmJkJCVS5sb2FkKCl9OwpsZXQgcGFzdERvY3M9W10sUEFTVD1bXSxwYXN0U2hlZXQ9W107CmxldCBE',
'RUZNSU49QkFTRS5kZWZtaW4/PzUsT1BFTj1CQVNFLm9wZW5pbmd8fHt9LGV4dHJhPXt0eDpbXSxwYXJ0czpbXSx0b29sczpbXSxjdXN0OltdLHRjYXQ6W119',
'LElURU1TPVtdLEJZPXt9LFRYPVtdLFNUPXt9Owpjb25zdCB1aT17cTonJyxzdGF0dXM6JycscGFnZTowLHR4VHlwZTonSXNzdWUnLHR4SXRlbTonJyx0eFdo',
'OidBQkVTTycsaGlzdFE6JycsbW9udGg6dG9kYXkoKS5zbGljZSgwLDcpLHJlcFdoOicnLGN3aDonQUJFU08nLGN1cjpudWxsLGRvbmU6e30sd2hvOicnLGxx',
'OicnLHRxOicnLHllYXI6dG9kYXkoKS5zbGljZSgwLDQpLHBUeXBlOidpbnYnLHBQZXJzb246JycscEFjdGl2ZTp0cnVlLHBNb250aDp0b2RheSgpLnNsaWNl',
'KDAsNykscFdoOicnLHBMb2M6JycsYmxpbmQ6ZmFsc2V9Owp0cnl7T2JqZWN0LmFzc2lnbih1aSxKU09OLnBhcnNlKGxvY2FsU3RvcmFnZS5nZXRJdGVtKCdi',
'Yi11aScpfHwne30nKSl9Y2F0Y2goZSl7fQpjb25zdCBrZWVwPSgpPT57dHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi11aScsSlNPTi5zdHJpbmdpZnko',
'e2N3aDp1aS5jd2gsZG9uZTp1aS5kb25lLHdobzp1aS53aG99KSl9Y2F0Y2goZSl7fX07CgovKiAtLS0tLS0tLS0tIHN0b2NrIHJ1bGVzIChzYW1lIGFzIHRo',
'ZSB3b3JrYm9vaykgLS0tLS0tLS0tLSAqLwpmdW5jdGlvbiBjb21wdXRlKCl7CiAgY29uc3QgbT1uZXcgTWFwKGJhc2VJdGVtcy5tYXAoaT0+W2kuaWQsaV0p',
'KTsKICBmb3IoY29uc3QgcCBvZiBleHRyYS5wYXJ0cyl7Y29uc3QgYj1tLmdldChwLmlkKXx8e29wZW5BOjAsb3BlbkI6MH07bS5zZXQocC5pZCx7Li4uYiwu',
'Li5wfSl9CiAgSVRFTVM9Wy4uLm0udmFsdWVzKCldO0JZPU9iamVjdC5mcm9tRW50cmllcyhJVEVNUy5tYXAoaT0+W2kuaWQsaV0pKTsKICBUWD1bLi4uYmFz',
'ZVR4LC4uLmV4dHJhLnR4XS5zb3J0KChhLGIpPT5TdHJpbmcoYi5kYXRlKS5sb2NhbGVDb21wYXJlKGEuZGF0ZSl8fGIuYXQtYS5hdCk7CiAgUEFTVD1bLi4u',
'cGFzdFNoZWV0LC4uLnBhc3REb2NzLmZsYXRNYXAoZD0+ZC5yb3dzLm1hcChyPT4oe3doOnJbMF0sZGF0ZTpyWzFdLHR5cGU6clsyXSxpdGVtOnJbM10scXR5',
'OnJbNF0scmVmOnJbNV0sbG9jOnJbNl0sc2VyaWFsOnJbN10saGlzdDp0cnVlLHBhc3Q6dHJ1ZX0pKSldOwogIFNUPXt9OwogIGZvcihjb25zdCBpIG9mIElU',
'RU1TKWZvcihjb25zdCB3IG9mIFdIKVNUW2kuaWQrJ3wnK3ddPXthdjpudW0odz09PSdBQkVTTyc/aS5vcGVuQTppLm9wZW5CKSxpbnNwOjAscmVwOjAsZGFt',
'OjB9OwogIGZvcihjb25zdCBoIG9mIGhpc3Qpe2NvbnN0IHM9U1RbaC5pdGVtKyd8JytoLndoXTtpZihzJiZoLnR5cGU9PT0nRGFtYWdlZCBSZXR1cm4nKXMu',
'ZGFtKz1oLnF0eX0KICBmb3IoY29uc3QgayBpbiBPUEVOKXtjb25zdCBzPVNUW2tdO2lmKHMpW3MuaW5zcCxzLnJlcCxzLmRhbV09T1BFTltrXX0KICBmb3Io',
'Y29uc3QgdCBvZiBUWCl7Y29uc3Qgcz1TVFt0Lml0ZW0rJ3wnK3Qud2hdO2lmKCFzKWNvbnRpbnVlO2NvbnN0IHE9bnVtKHQucXR5KTsKICAgIHMuYXYrPShU',
'WVBFU1t0LnR5cGVdPy5bMV18fDApKnE7CiAgICBpZih0LnR5cGU9PT0nUmV0dXJuIGZvciBJbnNwZWN0aW9uJylzLmluc3ArPXE7aWYodC50eXBlPT09J1Jl',
'bGVhc2UgZnJvbSBJbnNwZWN0aW9uJylzLmluc3AtPXE7CiAgICBpZih0LnR5cGU9PT0nUmV0dXJuIGZvciBSZXBhaXInKXMucmVwKz1xO2lmKHQudHlwZT09',
'PSdSZXR1cm4gZnJvbSBSZXBhaXInKXMucmVwLT1xOwogICAgaWYodC50eXBlPT09J0RhbWFnZWQgUmV0dXJuJylzLmRhbSs9cTtpZih0LnR5cGU9PT0nRGFt',
'YWdlZCBEaXNwb3NhbCcpcy5kYW0tPXE7fQp9CmNvbnN0IGF2PShpZCx3KT0+dz9TVFtpZCsnfCcrd10/LmF2fHwwOmF2KGlkLCdBQkVTTycpK2F2KGlkLCdB',
'RVNPJyk7CmNvbnN0IG1pbk9mPWk9PmkubWluPT1udWxsfHxpLm1pbj09PScnP0RFRk1JTjpudW0oaS5taW4pOwpjb25zdCBzdGF0dXM9KGksdyk9Pntjb25z',
'dCBxPWF2KGkuaWQsdyk7cmV0dXJuIHE8MD8nTkVHQVRJVkUnOnE9PT0wPydaZXJvJzpxPD1taW5PZihpKT8nTG93JzonT0snfTsKY29uc3QgU05BTUU9e05F',
'R0FUSVZFOifYqNin2YTYs9in2YTYqCcsWmVybzon2LHYtdmK2K8g2LXZgdixJyxMb3c6J9mF2YbYrtmB2LYnLE9LOifZhdiq2YjZgdixJ30sU0NMUz17TkVH',
'QVRJVkU6J2xvdycsWmVybzonbG93JyxMb3c6J3dhcm4nLE9LOidvayd9Owpjb25zdCBwaWxsPXM9PmA8c3BhbiBjbGFzcz0icGlsbCAke1NDTFNbc119Ij4k',
'e1NOQU1FW3NdfTwvc3Bhbj5gOwpjb25zdCBtb3Zlcz0oKT0+Wy4uLlRYLC4uLmhpc3QsLi4uUEFTVF07CmNvbnN0IG5lZWRTaWduPXQ9PnQudHlwZT09PSdJ',
'c3N1ZSd8fHQudHlwZT09PSdUcmFuc2ZlciBPdXQnOwpmdW5jdGlvbiBjaGVjayh0KXsKICBpZighQllbdC5pdGVtXSlyZXR1cm4gJ9ix2YLZhSDYtdmG2YEg',
'2LrZitixINmF2LnYsdmI2YEnOwogIGlmKCFXSC5pbmNsdWRlcyh0LndoKSlyZXR1cm4gJ9in2YTZhdiu2LLZhiDZhtin2YLYtSc7CiAgaWYoKHQudHlwZT09',
'PSdJc3N1ZSd8fHQudHlwZT09PSdUcmFuc2ZlciBPdXQnKSYmIXQucmVmKXJldHVybiAn2LHZgtmFINin2YTYpdiw2YYg2YbYp9mC2LUnOwogIGlmKCF0LnJl',
'Y3YpcmV0dXJuICfYp9mE2YXYs9iq2YTZhSDZhtin2YLYtSc7aWYoIXQuaGFuZClyZXR1cm4gJ9in2YTZhdmP2LPZhNmQ2ZHZhSDZhtin2YLYtSc7CiAgaWYo',
'dC54cmVmKXtjb25zdCBzdW09az0+VFguZmlsdGVyKHg9PngueHJlZj09PXQueHJlZiYmeC5pdGVtPT09dC5pdGVtJiZ4LnR5cGU9PT1rKS5yZWR1Y2UoKGEs',
'eCk9PmErbnVtKHgucXR5KSwwKTtpZihzdW0oJ1RyYW5zZmVyIE91dCcpIT09c3VtKCdUcmFuc2ZlciBJbicpKXJldHVybiAn2KrYrdmI2YrZhCDYutmK2LEg',
'2YXYqtmI2KfYstmGJ30KICBpZihuZWVkU2lnbih0KSYmKCFTdHJpbmcodC53c2lnKS5zdGFydHNXaXRoKCdZZXMnKXx8IVN0cmluZyh0LmVzaWcpLnN0YXJ0',
'c1dpdGgoJ1llcycpKSlyZXR1cm4gJ9io2KfZhtiq2LjYp9ixINin2YTYqtmI2YLZiti5JzsKICByZXR1cm4gJyc7Cn0KCmZ1bmN0aW9uIHRvYXN0KHQpe2Nv',
'bnN0IGU9JCgnI3RvYXN0Jyk7ZS50ZXh0Q29udGVudD10O2UuaGlkZGVuPWZhbHNlO2NsZWFyVGltZW91dCh0b2FzdC50KTt0b2FzdC50PXNldFRpbWVvdXQo',
'KCk9PmUuaGlkZGVuPXRydWUsNDAwMCl9Ci8qIC0tLS0tLS0tLS0gc3RvcmFnZSAtLS0tLS0tLS0tICovCmNvbnN0IHBlcnNpc3Q9KCk9Pnt0cnl7bG9jYWxT',
'dG9yYWdlLnNldEl0ZW0oJ2JiLWRhdGEnLEpTT04uc3RyaW5naWZ5KGV4dHJhKSk7cmV0dXJuIHRydWV9Y2F0Y2goZSl7dG9hc3QoJ9mF2LPYp9it2Kkg2KfZ',
'hNmF2KrYtdmB2K0g2YXZhdiq2YTYptip2Iwg2KfZhNiq2LrZitmK2LEg2YTZhSDZitmP2K3Zgdi4Jyk7cmV0dXJuIGZhbHNlfX07CmxldCBjaGFpbj1Qcm9t',
'aXNlLnJlc29sdmUoKTsKY29uc3QgY2FsbD0oZm4sYXJncz1bXSk9Pm5ldyBQcm9taXNlKChvayxubyk9Pmdvb2dsZS5zY3JpcHQucnVuLndpdGhTdWNjZXNz',
'SGFuZGxlcihvaykud2l0aEZhaWx1cmVIYW5kbGVyKG5vKVtmbl0oLi4uYXJncykpOwpmdW5jdGlvbiBhcHBseShkKXtzZXRCcmFuZChkLmJyYW5kKTtPUEVO',
'PWQub3BlbmluZztERUZNSU49ZC5kZWZtaW47YmFzZUl0ZW1zPWQuaXRlbXM7YmFzZVR4PVtdO09QRU5fREFURT1kLm9wZW5EYXRlfHxPUEVOX0RBVEU7aGlz',
'dD1kLmhpc3QubWFwKGg9Pih7Li4uaGR4KGgpLGhpc3Q6dHJ1ZX0pKTtwYXN0U2hlZXQ9KGQucGFzdHx8W10pLm1hcChoPT4oey4uLmgsaGlzdDp0cnVlLHBh',
'c3Q6dHJ1ZX0pKTtCQVNFLnBlb3BsZT1kLnBlb3BsZTtleHRyYT17dHg6ZC50eCxwYXJ0czpbXSx0b29sczpkLnRvb2xzLGN1c3Q6ZC5jdXN0fHxbXSx0Y2F0',
'OmQudGNhdHx8W119O2NvbXB1dGUoKX0KY29uc3QgZmFpbD1lPT57dG9hc3QoJ9mE2YUg2YrYqtmFINin2YTYrdmB2Lgg2KPZiCDYp9mE2YLYsdin2KHYqTog',
'JytTdHJpbmcoZT8ubWVzc2FnZXx8ZSkuc2xpY2UoMCwxNTApKTtyZXR1cm4gZmFsc2V9OwpmdW5jdGlvbiBzaGVldE9wKGZuLGFyZ3Mpe2NvbnN0IHJvbGU9',
'd2luZG93LkJCVT9CQlUudXNlcigpPy5yb2xlOicnO2NvbnN0IGFsbG93ZWQ9Zm49PT0nc2F2ZUJyYW5kJ3x8Zm49PT0nc2F2ZUl0ZW0nfHxmbj09PSd2b2lk',
'VHgnfHxmbj09PSd2b2lkQ3VzdCd8fGZuPT09J3ZvaWRUY2F0J3x8Zm49PT0ncmVzZXRVc2VyUGluJ3x8Zm49PT0nc2F2ZVVzZXInfHxmbj09PSdzZXRVc2Vy',
'QWN0aXZlJz9yb2xlPT09J2FkbWluJzpmbj09PSdzaWduRWxlY3RyaWNhbCc/cm9sZT09PSdlbGVjdHJpY2FsJzpmbj09PSdzaWduV2FyZWhvdXNlJ3x8Zm49',
'PT0nc2lnbkVsZWN0cmljYWxCeVBpbic/QkJVLmNhbignd3JpdGUnKTpCQlUuY2FuKCd3cml0ZScpO2lmKHdpbmRvdy5CQlUmJiFhbGxvd2VkKXt0b2FzdCgn',
'2LXZhNin2K3Zitiq2YMg2YTYpyDYqtiz2YXYrSDYqNin2YTYqti52K/ZitmEJyk7cmV0dXJuIFByb21pc2UucmVzb2x2ZShmYWxzZSl9Y29uc3QgcD1jaGFp',
'bi50aGVuKCgpPT5jYWxsKGZuLGFyZ3MpKS50aGVuKGQ9PnthcHBseShkKTtyZXR1cm4gdHJ1ZX0sZmFpbCk7Y2hhaW49cC5jYXRjaCgoKT0+e30pO3JldHVy',
'biBwfQpmdW5jdGlvbiB3cml0ZShjb2wsaWQsZG9jKXsKICBpZih3aW5kb3cuQkJVJiYhQkJVLmNhbignd3JpdGUnKSl7dG9hc3QoJ9i12YTYp9it2YrYqtmD',
'INmE2Kcg2KrYs9mF2K0g2KjYp9mE2KrYudiv2YrZhCcpO3JldHVybiBQcm9taXNlLnJlc29sdmUoZmFsc2UpfQogIGlmKEdTKXtpZihkb2M9PT1udWxsKXtj',
'b25zdCB3aHk9cHJvbXB0KCfYp9mD2KrYqCDYs9io2Kgg2KfZhNil2YTYutin2KEg2KfZhNil2KzYqNin2LHZiicpO2lmKCF3aHl8fHdoeS50cmltKCkubGVu',
'Z3RoPDMpcmV0dXJuIFByb21pc2UucmVzb2x2ZShmYWxzZSk7aWYoY29sPT09J3RjYXQnKXJldHVybiBzaGVldE9wKCd2b2lkVGNhdCcsW2lkLHdoeV0pO2lm',
'KGNvbD09PSdjdXN0JylyZXR1cm4gc2hlZXRPcCgndm9pZEN1c3QnLFtpZCx3aHldKTtpZihjb2w9PT0ndHgnKXJldHVybiBzaGVldE9wKCd2b2lkVHgnLFtp',
'ZCx3aHldKTtyZXR1cm4gUHJvbWlzZS5yZXNvbHZlKGZhbHNlKX1pZihjb2w9PT0ndGNhdCcpcmV0dXJuIHNoZWV0T3AoJ3NhdmVUY2F0JyxbW3suLi5kb2Ms',
'aWR9XV0pO2lmKGNvbD09PSdjdXN0JylyZXR1cm4gc2hlZXRPcCgnc2F2ZUN1c3QnLFt7Li4uZG9jLGlkfV0pO2lmKGNvbD09PSd0eCcpcmV0dXJuIHNoZWV0',
'T3AoJ3NhdmVUeCcsW1t7Li4uZG9jLGlkfV1dKTtyZXR1cm4gc2hlZXRPcChjb2w9PT0ncGFydHMnPydzYXZlSXRlbSc6J3NhdmVUb29sJyxbey4uLmRvYyxp',
'ZH1dKX0KICBpZighb25saW5lKXtjb25zdCBhPWV4dHJhW2NvbF0saz1hLmZpbmRJbmRleCh4PT54LmlkPT09aWQpO2lmKGRvYz09PW51bGwpe2lmKGs+PTAp',
'YS5zcGxpY2UoaywxKX1lbHNlIGs8MD9hLnB1c2goey4uLmRvYyxpZH0pOmFba109ey4uLmRvYyxpZH07Y29uc3Qgb2s9cGVyc2lzdCgpO2NvbXB1dGUoKTty',
'ZXR1cm4gUHJvbWlzZS5yZXNvbHZlKG9rKX0KICBjb25zdCBwPWNoYWluLnRoZW4oKCk9Pntjb25zdCByPWRiLmRvYygoY29sPT09J2N1c3QnPydjdXN0b2R5',
'Jzpjb2wpKycvJytpZCk7aWYoZG9jPT09bnVsbClyZXR1cm4gci5kZWxldGUoKTtjb25zdCBjPXsuLi5kb2N9O2RlbGV0ZSBjLmlkO3JldHVybiByLnNldChj',
'KX0pLnRoZW4oKCk9Pntjb25zdCBhPWV4dHJhW2NvbF0saz1hLmZpbmRJbmRleCh4PT54LmlkPT09aWQpO2lmKGRvYz09PW51bGwpe2lmKGs+PTApYS5zcGxp',
'Y2UoaywxKX1lbHNlIGs8MD9hLnB1c2goey4uLmRvYyxpZH0pOmFba109ey4uLmRvYyxpZH07Y29tcHV0ZSgpO3JldHVybiB0cnVlfSxlPT57dG9hc3QoZS5j',
'b2RlPT09J3F1b3RhX2V4Y2VlZGVkJz8n2YLYp9i52K/YqSDYp9mE2KjZitin2YbYp9iqINin2YXYqtmE2KPYqic6J9in2YTYrdmB2Lgg2YTZhSDZitiq2YUu',
'INiq2KPZg9ivINmF2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE2KrYudiv2YrZhCcpO3JldHVybiBmYWxzZX0pOwogIGNoYWlu',
'PXA7cmV0dXJuIHA7Cn0KY29uc3QgdWlkPXA9PnArRGF0ZS5ub3coKS50b1N0cmluZygzNikrTWF0aC5yYW5kb20oKS50b1N0cmluZygzNikuc2xpY2UoMiw2',
'KTsKY29uc3QgZnVsbD10PT4oe2RhdGU6dG9kYXkoKSx5bToodC5kYXRlfHx0b2RheSgpKS5zbGljZSgwLDcpLHNlcmlhbDonJyxsb2M6JycseHJlZjonJyxu',
'b3RlczonJyxjb25kOicnLHJlZjonJyxyZWN2OicnLGhhbmQ6Jycsd3NpZzonTm8gLSDZhNinJyxlc2lnOidObyAtINmE2KcnLGJ5Oih3aW5kb3cuQkJVJiZC',
'QlUudXNlcigpPy5uYW1lKXx8JycsLi4udCxhdDpEYXRlLm5vdygpfSk7CmNvbnN0IGFkZFR4PXQ9PndyaXRlKCd0eCcsdWlkKCd0JyksZnVsbCh0KSk7Cgpm',
'dW5jdGlvbiByZWZyZXNoKCl7Y29uc3QgcD1jaGFpbi50aGVuKCgpPT5jYWxsKCdnZXREYXRhJykpLnRoZW4oZD0+e2FwcGx5KGQpO3JlYWR5PXRydWU7Y2hh',
'bmdlZCgpfSxmYWlsKTtjaGFpbj1wLmNhdGNoKCgpPT57fSk7cmV0dXJuIHB9CmFzeW5jIGZ1bmN0aW9uIGJvb3QoKXsKICBpZihHUyl7b25saW5lPXRydWU7',
'cmVhZHk9ZmFsc2U7cmVuZGVyKCk7aWYod2luZG93LldQQXV0aFJlYWR5KWF3YWl0IHdpbmRvdy5XUEF1dGhSZWFkeTtpZighd2luZG93LldQQXBpPy5hdXRo',
'ZW50aWNhdGVkKCkpcmV0dXJuO2F3YWl0IHJlZnJlc2goKTtzZXRJbnRlcnZhbCgoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4mJiEkKCcjZGxnJykub3Blbily',
'ZWZyZXNoKCl9LDYwMDAwKTtyZXR1cm59CiAgdHJ5e2lmKHdpbmRvdy5jbGF1ZGUpe2RiPWF3YWl0IGNsYXVkZS51c2UoJ2RiJyk7ZGw9YXdhaXQgY2xhdWRl',
'LnVzZSgnZG93bmxvYWRzJyl9fWNhdGNoKGUpe30KICBpZighZGIpe3RyeXtwYXN0RG9jcz1KU09OLnBhcnNlKGxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi1w',
'YXN0Jyl8fCdbXScpfWNhdGNoKGUpe310cnl7c2V0QnJhbmQoSlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItYnJhbmQnKSkpfWNhdGNoKGUp',
'e310cnl7T2JqZWN0LmFzc2lnbihleHRyYSxKU09OLnBhcnNlKGxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi1kYXRhJyl8fCd7fScpKX1jYXRjaChlKXt9Y29t',
'cHV0ZSgpO3JlYWR5PXRydWU7cmVuZGVyKHRydWUpO3JldHVybn0KICBvbmxpbmU9dHJ1ZTtjb21wdXRlKCk7cmVuZGVyKCk7CiAgZGIuZG9jKCdzZXR0aW5n',
'cy9icmFuZCcpLm9uU25hcHNob3QoZD0+e3NldEJyYW5kKGQuZGF0YSgpKTtjaGFuZ2VkKCl9LCgpPT57fSk7CiAgY29uc3QgZ290PXt9OwogIGNvbnN0IG1v',
'bnRocz1bXTtmb3IobGV0IGQ9bmV3IERhdGUoMjAyNiwxMSwxKTtkPD1uZXcgRGF0ZSgpO2Quc2V0TW9udGgoZC5nZXRNb250aCgpKzEpKW1vbnRocy5wdXNo',
'KGQuZ2V0RnVsbFllYXIoKSsnLScrU3RyaW5nKGQuZ2V0TW9udGgoKSsxKS5wYWRTdGFydCgyLCcwJykpOwogIGlmKCFtb250aHMubGVuZ3RoKW1vbnRocy5w',
'dXNoKCcyMDI2LTEyJyk7CiAgY29uc3QgbmVlZD1tb250aHMubGVuZ3RoKzUsZmFpbD0oKT0+dG9hc3QoJ9iq2LnYsNixINmC2LHYp9ih2Kkg2KfZhNio2YrY',
'p9mG2KfYqi4g2KfZhNij2LHYtdiv2Kkg2KfZhNmF2LnYsdmI2LbYqSDZgtivINmE2Kcg2KrZg9mI2YYg2YXYrdiv2KvYqScpOwogIGNvbnN0IGRvbmU9az0+',
'e2dvdFtrXT0xO2NvbXB1dGUoKTtyZWFkeT1PYmplY3Qua2V5cyhnb3QpLmxlbmd0aD09PW5lZWQ7Y2hhbmdlZCgpfTsKICBkYi5jb2xsZWN0aW9uKCdjdXN0',
'b2R5JykubGltaXQoMTAwMCkub25TbmFwc2hvdChxPT57ZXh0cmEuY3VzdD1xLmRvY3MubWFwKGQ9Pih7Li4uZC5kYXRhKCksaWQ6ZC5pZH0pKTtkb25lKCdj',
'dXN0b2R5Jyl9LGZhaWwpOwogIGRiLmNvbGxlY3Rpb24oJ3Bhc3QnKS5saW1pdCgzMDApLm9uU25hcHNob3QocT0+e3Bhc3REb2NzPXEuZG9jcy5tYXAoZD0+',
'KHsuLi5kLmRhdGEoKSxpZDpkLmlkfSkpO2RvbmUoJ3Bhc3QnKX0sZmFpbCk7CiAgZm9yKGNvbnN0IGNvbCBvZiBbJ3BhcnRzJywndG9vbHMnLCd0Y2F0J10p',
'ZGIuY29sbGVjdGlvbihjb2wpLmxpbWl0KDEwMDApLm9uU25hcHNob3QocT0+e2V4dHJhW2NvbF09cS5kb2NzLm1hcChkPT4oey4uLmQuZGF0YSgpLGlkOmQu',
'aWR9KSk7ZG9uZShjb2wpfSxmYWlsKTsKICBmb3IoY29uc3QgeW0gb2YgbW9udGhzKWRiLmNvbGxlY3Rpb24oJ3R4Jykud2hlcmUoJ3ltJywnPT0nLHltKS5s',
'aW1pdCgxMDAwKS5vblNuYXBzaG90KHE9PntleHRyYS50eD1leHRyYS50eC5maWx0ZXIodD0+dC55bSE9PXltKS5jb25jYXQocS5kb2NzLm1hcChkPT4oey4u',
'LmQuZGF0YSgpLGlkOmQuaWR9KSkpO2lmKHEuc2l6ZT49MTAwMCl0b2FzdCgn2KrYrNin2YjYstiqIDEwMDAg2K3YsdmD2Kkg2YHZiiDYtNmH2LEgJyt5bSsn',
'2Iwg2KfZhNij2LHYtdiv2Kkg2YLYryDYqtmD2YjZhiDZhtin2YLYtdipJyk7ZG9uZSh5bSl9LGZhaWwpOwogIHNldFRpbWVvdXQoKCk9PntpZighcmVhZHkp',
'dG9hc3QoJ9mE2YUg2YbYtdmEINmE2YLYp9i52K/YqSDYp9mE2KjZitin2YbYp9iqINio2LnYrycpfSwxMDAwMCk7Cn0KZnVuY3Rpb24gY2hhbmdlZCgpewog',
'IGlmKCFyZWFkeSlyZXR1cm47Y29uc3QgYT1kb2N1bWVudC5hY3RpdmVFbGVtZW50OwogIGlmKCQoJyN2aWV3JykuY29udGFpbnMoYSkmJi9JTlBVVHxTRUxF',
'Q1R8VEVYVEFSRUEvLnRlc3QoYS50YWdOYW1lKSl7YS5hZGRFdmVudExpc3RlbmVyKCdibHVyJywoKT0+c2V0VGltZW91dChjaGFuZ2VkLDIwMCkse29uY2U6',
'dHJ1ZX0pO3JldHVybn0KICBpZihkaXJ0eSYmWydtb3ZlJywndG9vbHMnLCdjb3VudCcsJ3NldHRpbmdzJ10uaW5jbHVkZXModmlldykpe2lmKHZpZXc9PT0n',
'bW92ZScpaGludCgpO3JldHVybn0KICByZW5kZXIoZmlyc3QpO2ZpcnN0PWZhbHNlOwp9CgovKiAtLS0tLS0tLS0tIG5hdmlnYXRpb24gLS0tLS0tLS0tLSAq',
'Lwpjb25zdCBJQ09OPXt0Y2F0OidNNCA0aDZ2Nkg0ek0xNCA0aDZ2NmgtNnpNNCAxNGg2djZINHpNMTQgMTRoMnYyaC0yek0xOCAxOGgydjJoLTJ6TTE0IDE4',
'aDJ2MmgtMnpNMTggMTRoMnYyaC0yeicsY3VzdDonTTkgM2g2bDEgMmgzdjE2SDVWNWgzek04IDExaDhNOCAxNWg4JyxwcmludDonTTcgOFYzaDEwdjVNNyAx',
'N0g0di03aDE2djdoLTNNNyAxNGgxMHY3SDd6JyxzZXR0aW5nczonTTQgN2gxME0xOCA3aDJNNCAxN2gyTTEwIDE3aDEwTTE0IDV2NE04IDE1djQnLGRhc2g6',
'J000IDEzaDZWNEg0ek0xNCAyMGg2di05aC02ek00IDIwaDZ2LTRINHpNMTQgOGg2VjRoLTZ6JyxpdGVtczonTTMgOGw5LTUgOSA1djhsLTkgNS05LTV6TTMg',
'OGw5IDUgOS01TTEyIDEzdjgnLGNvdW50OidNNCA4VjRoNE0xNiA0aDR2NE0yMCAxNnY0aC00TTggMjBINHYtNE03IDEyaDEwJyxtb3ZlOidNNyA3aDEzTTE2',
'IDNsNCA0LTQgNE0xNyAxN0g0TTggMTNsLTQgNCA0IDQnLGxhYmVsczonTTQgNGg2djZINHpNMTQgNGg2djZoLTZ6TTQgMTRoNnY2SDR6TTE0IDE0aDJ2Mmgt',
'MnpNMTggMThoMnYyaC0yeicsbG9nOidNOCA2aDEyTTggMTJoMTJNOCAxOGgxMk00IDZoLjAxTTQgMTJoLjAxTTQgMThoLjAxJyxyZXA6J000IDIwVjRNNCAy',
'MGgxNk04IDE2di01TTEzIDE2VjdNMTggMTZ2LTgnLHN0b2NrOidNMTIgM2w4IDN2NmMwIDUtNCA4LTggOS00LTEtOC00LTgtOVY2eicsdG9vbHM6J00xNCA2',
'YTQgNCAwIDAgMC01IDVsLTUgNSA0IDQgNS01YTQgNCAwIDAgMCA1LTVsLTMgMy0zLTN6J307CmNvbnN0IFBBR0VTPVtbJ2Rhc2gnLCfZhNmI2K3YqSDYp9mE',
'2KrYrdmD2YUnXSxbJ2l0ZW1zJywn2KfZhNij2LXZhtin2YEnXSxbJ21vdmUnLCfYrdix2YPYqSDYrNiv2YrYr9ipJ10sWydjb3VudCcsJ9mF2LPYrSDZiNis',
'2LHYryBRUiddLFsnc3RvY2snLCfYrdin2YTYqSDYp9mE2YXYrtiy2YjZhiddLFsnYmFsJywn2KfZhNij2LHYtdiv2KknXSxbJ2xvZycsJ9in2YTYs9is2YQn',
'XSxbJ3JlcCcsJ9iq2YLYsdmK2LEg2KfZhNin2LPYqtmH2YTYp9mDJ10sWyd0b29scycsJ9i52YfYr9ipINin2YTYo9iv2YjYp9iqJ10sWyd0Y2F0Jywn2KzY',
'sdivINin2YTYudiv2KknXSxbJ2N1c3QnLCfYs9mG2K/Yp9iqINin2YTYudmH2K/YqSddLFsnbGFiZWxzJywn2YXZhNi12YLYp9iqIFFSJ10sWydwcmludCcs',
'J9i32KjYp9i52Kkg2YhXb3JkJ10sWydzZXR0aW5ncycsJ9in2YTYpdi52K/Yp9iv2KfYqiddXTsKZnVuY3Rpb24gcmVuZGVyKGFuaW1hdGUpewogICQoJyNu',
'YXYnKS5pbm5lckhUTUw9YDxkaXYgY2xhc3M9ImxvZ28iPiR7YnJhbmQubG9nbz9gPGltZyBzcmM9IiR7YnJhbmQubG9nb30iIGFsdD0iIj5gOmA8aT4ke2Vz',
'YyhicmFuZC50aXRsZS50cmltKClbMF18fCfZhScpfTwvaT5gfTxzcGFuPiR7ZXNjKGJyYW5kLnRpdGxlKX08L3NwYW4+PC9kaXY+YCsod2luZG93LkJCUD9C',
'QlAucGFnZXMoUEFHRVMpOlBBR0VTKS5tYXAoKFtrLHRdKT0+YDxidXR0b24gZGF0YS1nbz0iJHtrfSIgJHtrPT09dmlldz8nYXJpYS1jdXJyZW50PSJwYWdl',
'Iic6Jyd9Pjxzdmcgdmlld0JveD0iMCAwIDI0IDI0Ij48cGF0aCBkPSIke0lDT05ba119Ii8+PC9zdmc+JHt0fTwvYnV0dG9uPmApLmpvaW4oJycpK2Ake3dp',
'bmRvdy5CQlU/QkJVLm5hdkh0bWwoKTonJ308YnV0dG9uIGRhdGEtc2t5PSIxIj48c3ZnIHZpZXdCb3g9IjAgMCAyNCAyNCI+PGNpcmNsZSBjeD0iMTIiIGN5',
'PSIxMiIgcj0iNCIvPjxwYXRoIGQ9Ik0xMiAydjJNMTIgMjB2Mk00LjkgNC45bDEuNCAxLjRNMTcuNyAxNy43bDEuNCAxLjRNMiAxMmgyTTIwIDEyaDJNNC45',
'IDE5LjFsMS40LTEuNE0xNy43IDYuM2wxLjQtMS40Ii8+PC9zdmc+2K7ZhNmB2YrYqSDYp9mE2LTZhdizPC9idXR0b24+PGJ1dHRvbiBkYXRhLWxhbmc9IjEi',
'Pjxzdmcgdmlld0JveD0iMCAwIDI0IDI0Ij48cGF0aCBkPSJNMTIgM2E5IDkgMCAxIDAgMCAxOCA5IDkgMCAwIDAgMC0xOE0zIDEyaDE4TTEyIDNjMyAzIDMg',
'MTUgMCAxOE0xMiAzYy0zIDMtMyAxNSAwIDE4Ii8+PC9zdmc+JHtCQkwubGFuZz09PSdlbic/J1x1MDYzOVx1MDYzMVx1MDYyOFx1MDY0YSc6J0VuZ2xpc2gn',
'fTwvYnV0dG9uPjxkaXYgY2xhc3M9InN0YXR1cyI+PHNwYW4gY2xhc3M9ImRvdCI+PC9zcGFuPiR7R1M/J9mF2KrYtdmEINio2KfZhNi02YrYqic6b25saW5l',
'PyfZhdiq2LXZhNiMINin2YTYrdix2YPYp9iqINmF2K3ZgdmI2LjYqSc6J9mG2LPYrtipINi52YTZiSDZh9iw2Kcg2KfZhNis2YfYp9iyJ308L2Rpdj5gOwog',
'IGNvbnN0IHY9JCgnI3ZpZXcnKTt2LmNsYXNzTmFtZT1hbmltYXRlPydhbmltJzonJzsKICBpZighcmVhZHkpe3YuaW5uZXJIVE1MPSc8ZGl2IGNsYXNzPSJj',
'YXJkIj7YrNin2LHZiiDYqtit2YXZitmEINin2YTYrdix2YPYp9iq4oCmPC9kaXY+JztyZXR1cm59CiAgdi5pbm5lckhUTUw9YDxoZWFkZXI+PGgxPiR7UEFH',
'RVMuZmluZChwPT5wWzBdPT09dmlldylbMV19PC9oMT48c3BhbiBjbGFzcz0ibXV0Ij4ke2VzYyhicmFuZC5jb21wYW55KX0gwrcgJHtuZXcgRGF0ZSgpLnRv',
'TG9jYWxlRGF0ZVN0cmluZyhCQkwubGFuZz09PSdlbic/J2VuLUdCJzonYXItRUcnLHt3ZWVrZGF5Oidsb25nJyxkYXk6J251bWVyaWMnLG1vbnRoOidsb25n',
'J30pfTwvc3Bhbj48L2hlYWRlcj5gK1ZJRVdTW3ZpZXddKCk7CiAgQUZURVJbdmlld10/LihhbmltYXRlKTsKfQpmdW5jdGlvbiBnbyhrKXtpZihrIT09J3Rv',
'b2xzJyl1aS50cHJlPW51bGw7aWYod2luZG93LkJCVSYmIUJCVS5wYWdlKGspKWs9J2Rhc2gnO2RpcnR5PWZhbHNlO3N0b3BDYW0oKTt2aWV3PWs7dWkuY3Vy',
'PW51bGw7dWkucGFnZT0wO3JlbmRlcih0cnVlKTtzY3JvbGxUbygwLDApfQpjb25zdCBWSUVXUz17fSxBRlRFUj17fTsKY29uc3QgdGFibGU9KGhlYWRzLHJv',
'd3MsZW1wdHkpPT5gPGRpdiBjbGFzcz0ic2Nyb2xsIj48dGFibGU+PHRoZWFkPjx0cj4ke2hlYWRzLm1hcChoPT5gPHRoPiR7aH08L3RoPmApLmpvaW4oJycp',
'fTwvdHI+PC90aGVhZD48dGJvZHk+JHtyb3dzfHxgPHRyPjx0ZCBjb2xzcGFuPSIke2hlYWRzLmxlbmd0aH0iPiR7ZW1wdHl8fCfZhNinINiq2YjYrNivINio',
'2YrYp9mG2KfYqid9PC90ZD48L3RyPmB9PC90Ym9keT48L3RhYmxlPjwvZGl2PmA7CmNvbnN0IHdoU2VsPShpZCxzZWwsYWxsKT0+YDxzZWxlY3QgaWQ9IiR7',
'aWR9IiBuYW1lPSIke2lkfSI+JHthbGw/JzxvcHRpb24gdmFsdWU9IiI+2KfZhNmF2K7YstmG2YrZhjwvb3B0aW9uPic6Jyd9JHtXSC5tYXAodz0+YDxvcHRp',
'b24gJHtzZWw9PT13PydzZWxlY3RlZCc6Jyd9PiR7d308L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD5gOwpjb25zdCBpdGVtTGluaz1pZD0+YDxidXR0',
'b24gY2xhc3M9ImJ0biIgZGF0YS1pdGVtPSIke2VzYyhpZCl9IiBkaXI9Imx0ciI+JHtlc2MoQllbaWRdPy5jb2RlfHxpZCl9PC9idXR0b24+YDsKCi8qIC0t',
'LS0tLS0tLS0gZGFzaGJvYXJkIC0tLS0tLS0tLS0gKi8KZnVuY3Rpb24gdGFuayh3LG4pewogIGNvbnN0IGluU3RvY2s9SVRFTVMuZmlsdGVyKGk9PmF2KGku',
'aWQsdyk+bWluT2YoaSkpLmxlbmd0aCxwPUlURU1TLmxlbmd0aD9pblN0b2NrL0lURU1TLmxlbmd0aDowLHk9MTMwLXAqMTIwLHVuaXRzPUlURU1TLnJlZHVj',
'ZSgocyxpKT0+cythdihpLmlkLHcpLDApOwogIGxldCBkPSdNMCAwJztmb3IobGV0IHg9MDt4PDI4MDt4Kz00MClkKz0ncTEwIC03IDIwIDB0MjAgMCc7ZCs9',
'J1YxNDBIMFonOwogIHJldHVybiBgPGJ1dHRvbiBjbGFzcz0idGFuayAke2ZpbHRlcj09PXc/J3NlbCc6Jyd9IiBkYXRhLWZpbHRlcj0iJHt3fSIgYXJpYS1w',
'cmVzc2VkPSIke2ZpbHRlcj09PXd9Ij48c3ZnIHZpZXdCb3g9IjAgMCAxNjAgMTQwIiBhcmlhLWhpZGRlbj0idHJ1ZSI+PGRlZnM+PGNsaXBQYXRoIGlkPSJj',
'JHtufSI+PHJlY3QgeD0iMTUiIHk9IjEwIiB3aWR0aD0iMTMwIiBoZWlnaHQ9IjEyMCIgcng9IjEyIi8+PC9jbGlwUGF0aD48L2RlZnM+PHJlY3QgeD0iMTUi',
'IHk9IjEwIiB3aWR0aD0iMTMwIiBoZWlnaHQ9IjEyMCIgcng9IjEyIiBmaWxsPSJ2YXIoLS1zb2Z0KSIvPjxnIGNsaXAtcGF0aD0idXJsKCNjJHtufSkiPjxn',
'IGNsYXNzPSJmaWxsIj48ZyB0cmFuc2Zvcm09InRyYW5zbGF0ZSgwICR7eX0pIj48cGF0aCBjbGFzcz0id2F2ZSIgZD0iJHtkfSIgZmlsbD0idmFyKC0tdyR7',
'bn0pIi8+PC9nPjwvZz48L2c+PHJlY3QgeD0iMTUiIHk9IjEwIiB3aWR0aD0iMTMwIiBoZWlnaHQ9IjEyMCIgcng9IjEyIiBmaWxsPSJub25lIiBzdHJva2U9',
'InZhcigtLWxpbmUpIiBzdHJva2Utd2lkdGg9IjMiLz48dGV4dCB4PSI4MCIgeT0iNzgiIHRleHQtYW5jaG9yPSJtaWRkbGUiIGZvbnQtc2l6ZT0iMjgiIGZv',
'bnQtd2VpZ2h0PSI5MDAiIGZpbGw9InZhcigtLWZnKSIgc3Ryb2tlPSJ2YXIoLS1jYXJkKSIgc3Ryb2tlLXdpZHRoPSI0IiBzdHlsZT0icGFpbnQtb3JkZXI6',
'c3Ryb2tlIj4ke01hdGgucm91bmQocCoxMDApfSU8L3RleHQ+PC9zdmc+PGRpdj48Yj7Zhdiu2LLZhiAke3d9PC9iPjwvZGl2PjxkaXYgY2xhc3M9Im11dCI+',
'JHtmbXQodW5pdHMpfSDZiNit2K/YqSDCtyAke2luU3RvY2t9INi12YbZgSDZgdmI2YIg2KfZhNit2K88L2Rpdj48L2J1dHRvbj5gOwp9CmNvbnN0IGhiYXJz',
'PShyb3dzLGNvbG9yKT0+e2NvbnN0IG14PU1hdGgubWF4KDEsLi4ucm93cy5tYXAocj0+clsxXSkpO3JldHVybiByb3dzLm1hcCgoW24sdixpZF0pPT5gPGRp',
'diBjbGFzcz0iYnJvdyIgc3R5bGU9ImdyaWQtdGVtcGxhdGUtY29sdW1uczptaW5tYXgoMCwxNzBweCkgbWlubWF4KDAsMWZyKSI+PHNwYW4gdGl0bGU9IiR7',
'ZXNjKG4pfSIgZGlyPSJhdXRvIj4ke2VzYyhuKX08L3NwYW4+PGRpdiBjbGFzcz0iYmFycyI+PGRpdiBzdHlsZT0iaGVpZ2h0OjE0cHgiPjxzcGFuIGNsYXNz',
'PSJiYXIiIHN0eWxlPSJ3aWR0aDoke3YvbXgqODJ9JTtiYWNrZ3JvdW5kOiR7Y29sb3J9Ij48L3NwYW4+JHtmbXQodil9PC9kaXY+PC9kaXY+PC9kaXY+YCku',
'am9pbignJyl8fCc8cCBjbGFzcz0ibXV0Ij7ZhNinINiq2YjYrNivINio2YrYp9mG2KfYqjwvcD4nfTsKVklFV1MuZGFzaD0oKT0+ewogIGNvbnN0IFI9cGZS',
'YW5nZSgpLGluUj1tPT57Y29uc3QgZD1lZmZEYXRlKG0uZGF0ZSk7cmV0dXJuIGQmJmQ+PVIuZnJvbSYmZDw9Ui50b30sbXM9YWxsRXZlbnRzKCkuZmlsdGVy',
'KGU9PighZmlsdGVyfHxlLndoPT09ZmlsdGVyKSYmaW5GbG93KGUsUi5mcm9tLFIudG8pKS5tYXAoZT0+KHt0eXBlOmUudCxpdGVtOmUuaWQscXR5OmUucSx3',
'aDplLndoLGRhdGU6ZS5kfSkpLHllYXI9Ui5sYWJlbCxQQz1jYWxjKFIuZnJvbSxSLnRvLGZpbHRlciksU0c9ZWZmR3JhbihSKSxTUz1zZXJpZXMoUi5mcm9t',
'LFIudG8sZmlsdGVyLFNHKTsKICBjb25zdCBjPXtPSzowLExvdzowLFplcm86MCxORUdBVElWRTowfTtJVEVNUy5mb3JFYWNoKGk9PmNbc3RhdHVzKGksZmls',
'dGVyKV0rKyk7CiAgY29uc3QgdW5pdHM9UEMuVC5jbG9zZSxpc3N1ZWQ9bXMuZmlsdGVyKG09Pm0udHlwZT09PSdJc3N1ZScpLnJlZHVjZSgocyxtKT0+cytu',
'dW0obS5xdHkpLDApOwogIGNvbnN0IGRhbT1JVEVNUy5yZWR1Y2UoKHMsaSk9PnMrKGZpbHRlcj9bZmlsdGVyXTpXSCkucmVkdWNlKChhLHcpPT5hK1NUW2ku',
'aWQrJ3wnK3ddLmRhbSwwKSwwKTsKICBjb25zdCBBPVNTLkIubWFwKGI9PmIuaXNzKSxCPVNTLkIubWFwKGI9PmIuZG1nKSxDPVNTLkIubWFwKGI9PmIucmV0',
'KSxteD1NYXRoLm1heCgxLC4uLkEsLi4uQiwuLi5DKTsKICBjb25zdCBjc2VyPVtbQSwndmFyKC0tdzEpJywn2LXYsdmBJ10sW0IsJ3ZhcigtLWJhZCknLCfY',
'qtin2YTZgSDYsdin2KzYuSddLFtDLCd2YXIoLS1vayknLCfYs9mE2YrZhSDYsdin2KzYuSddXTsKICBjb25zdCB1c2VkPXt9O21zLmZvckVhY2gobT0+e2lm',
'KG0udHlwZT09PSdJc3N1ZScpdXNlZFttLml0ZW1dPSh1c2VkW20uaXRlbV18fDApK251bShtLnF0eSl9KTsKICBjb25zdCB0b3A9T2JqZWN0LmVudHJpZXMo',
'dXNlZCkuc29ydCgoYSxiKT0+YlsxXS1hWzFdKS5zbGljZSgwLDgpLm1hcCgoW2lkLHZdKT0+W0JZW2lkXT8ubmFtZXx8aWQsdl0pOwogIGNvbnN0IHBhcnRz',
'PVtbJ09LJywnIzFiYWE3YSddLFsnTG93JywnI2VkYTEwMCddLFsnWmVybycsJyNjYzMzNDAnXSxbJ05FR0FUSVZFJywnIzhhNjNkMiddXTtsZXQgb2ZmPTA7',
'CiAgY29uc3Qgc2Vncz1wYXJ0cy5tYXAoKFtrLGNvbF0pPT57Y29uc3QgbD1jW2tdLyhJVEVNUy5sZW5ndGh8fDEpKjEwMCxzPWw/YDxjaXJjbGUgY2xhc3M9',
'InNlZyIgcj0iMTUuOTE1IiBjeD0iMjEiIGN5PSIyMSIgZmlsbD0ibm9uZSIgc3Ryb2tlPSIke2NvbH0iIHN0cm9rZS13aWR0aD0iNiIgc3Ryb2tlLWRhc2hh',
'cnJheT0iJHtNYXRoLm1heCguMixsLS42KX0gJHsxMDAtTWF0aC5tYXgoLjIsbC0uNil9IiBzdHJva2UtZGFzaG9mZnNldD0iJHsyNS1vZmZ9Ii8+YDonJztv',
'ZmYrPWw7cmV0dXJuIHN9KS5qb2luKCcnKTsKICBjb25zdCBjcml0PUlURU1TLmZpbHRlcihpPT51c2VkW2kuaWRdJiZzdGF0dXMoaSxmaWx0ZXIpIT09J09L',
'Jykuc29ydCgoYSxiKT0+dXNlZFtiLmlkXS11c2VkW2EuaWRdKS5zbGljZSgwLDgpOwogIGNvbnN0IHBlbmRpbmc9VFguZmlsdGVyKHQ9PighZmlsdGVyfHx0',
'LndoPT09ZmlsdGVyfHwhdC53aCkmJmNoZWNrKHQpKTsKICBjb25zdCBrcGk9KGwsdixjb2wpPT5gPGRpdiBjbGFzcz0iY2FyZCBrcGkiPjxzcGFuPiR7bH08',
'L3NwYW4+PGIgZGF0YS1uPSIke3Z9IiAke2NvbD9gc3R5bGU9ImNvbG9yOiR7Y29sfSJgOicnfT4ke2ZtdCh2KX08L2I+PC9kaXY+YDsKICByZXR1cm4gcGZC',
'YXIoZmFsc2UpK2A8ZGl2IGNsYXNzPSJncmlkIGc0IiBkYXRhLXc9ImtwaTIiIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEycHgiPiR7a3BpKCfYsdi12YrYryDY',
'o9mI2YQg2KfZhNmB2KrYsdipJyxQQy5ULm9wZW4pfSR7a3BpKCfYpdis2YXYp9mE2Yog2KfZhNmI2KfYsdivJyxQQy5ULmluLCd2YXIoLS1vayknKX0ke2tw',
'aSgn2KXYrNmF2KfZhNmKINin2YTYtdin2K/YsScsUEMuVC5vdXQsJ3ZhcigtLXcxKScpfSR7a3BpKCfYsdi12YrYryDYotiu2LEg2KfZhNmB2KrYsdipJyxQ',
'Qy5ULmNsb3NlKX08L2Rpdj48ZGl2IGNsYXNzPSJncmlkIGc1IiBkYXRhLXc9ImtwaSI+JHtrcGkoJ9i52K/YryDYp9mE2KPYtdmG2KfZgScsSVRFTVMubGVu',
'Z3RoKX0ke2twaSgn2YjYrdiv2KfYqiDZhdiq2KfYrdipICjYotiu2LEg2KfZhNmB2KrYsdipKScsdW5pdHMpfSR7a3BpKCfYp9mE2YXYtdix2YjZgSAnK3ll',
'YXIsaXNzdWVkKX0ke2twaSgn2KrYp9mE2YEg2YXZiNis2YjYrycsZGFtLCd2YXIoLS13MiknKX0ke2twaSgn2YXZhtiu2YHYtiDYo9mIINi12YHYsScsYy5M',
'b3crYy5aZXJvK2MuTkVHQVRJVkUsJ3ZhcigtLWJhZCknKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJncmlkIGcyIj48ZGl2IGNsYXNzPSJjYXJkIiBkYXRhLXc9',
'InRhbmtzIj48aDI+2LXYrdipINin2YTZhdiu2LLZiNmGOiDZhtiz2KjYqSDYp9mE2KPYtdmG2KfZgSDZgdmI2YIg2KfZhNit2K8g2KfZhNij2K/ZhtmJPC9o',
'Mj48ZGl2IGNsYXNzPSJ0YW5rcyI+JHt0YW5rKCdBQkVTTycsMSl9JHt0YW5rKCdBRVNPJywyKX08L2Rpdj48ZGl2IGNsYXNzPSJtdXQiPtin2LbYuti3INi5',
'2YTZiSDZhdiu2LLZhiDZhNiq2LXZgdmK2Kkg2KfZhNmE2YjYrdipLjwvZGl2PjwvZGl2PgogIDxkaXYgY2xhc3M9ImNhcmQiIGRhdGEtdz0iZG9udXQiPjxo',
'Mj7Yrdin2YTYqSDYp9mE2KPYtdmG2KfZgSAke2ZpbHRlcj8n2YHZiiAnK2ZpbHRlcjonJ308L2gyPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9ImFsaWduLWl0',
'ZW1zOmNlbnRlciI+PHN2ZyB2aWV3Qm94PSIwIDAgNDIgNDIiIHN0eWxlPSJ3aWR0aDoxNzBweDtmbGV4Om5vbmUiPiR7c2Vnc308L3N2Zz48dWwgY2xhc3M9',
'Imxpc3QiIHN0eWxlPSJmbGV4OjEgMSAxNTBweCI+JHtwYXJ0cy5tYXAoKFtrLGNvbF0pPT5gPGxpPjxzcGFuPjxpIHN0eWxlPSJkaXNwbGF5OmlubGluZS1i',
'bG9jazt3aWR0aDoxMHB4O2hlaWdodDoxMHB4O2JvcmRlci1yYWRpdXM6M3B4O2JhY2tncm91bmQ6JHtjb2x9O21hcmdpbi1pbmxpbmUtZW5kOjZweCI+PC9p',
'PiR7U05BTUVba119PC9zcGFuPjxiPiR7Y1trXX08L2I+PC9saT5gKS5qb2luKCcnKX08L3VsPjwvZGl2PjwvZGl2PjwvZGl2PgogIDxkaXYgY2xhc3M9ImNh',
'cmQgZ3JpZCIgZGF0YS13PSJtb250aGx5Ij48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbiI+PGgyPtin2YTY',
'rdix2YPYqSAke1NHPT09J2RheSc/J9in2YTZitmI2YXZitipJzpTRz09PSdtb250aCc/J9in2YTYtNmH2LHZitipJzon2KfZhNiz2YbZiNmK2KknfSA8c3Bh',
'biBjbGFzcz0ibXV0IiBkaXI9Imx0ciI+JHtlc2MoeWVhcil9PC9zcGFuPjwvaDI+PC9kaXY+PGRpdiBjbGFzcz0ibW9udGhzICR7U1MuQi5sZW5ndGg+MTQ/',
'J2RlbnNlJzonJ30iIHN0eWxlPSJncmlkLXRlbXBsYXRlLWNvbHVtbnM6cmVwZWF0KCR7U1MuQi5sZW5ndGh8fDF9LG1pbm1heCgwLDFmcikpIj4ke1NTLkIu',
'bWFwKChiayxrKT0+YDxkaXY+PHA+JHtjc2VyLm1hcCgoW2EsY29sLG5dKT0+YDxpIHRpdGxlPSIke2JrLmx9IMK3ICR7bn06ICR7Zm10KGFba10pfSIgc3R5',
'bGU9ImhlaWdodDoke2Fba10vbXgqMTAwfSU7YmFja2dyb3VuZDoke2NvbH0iPjwvaT5gKS5qb2luKCcnKX08L3A+JHtTUy5CLmxlbmd0aD4zMT8oayVNYXRo',
'LmNlaWwoU1MuQi5sZW5ndGgvMTYpPycnOmVzYyhiay5sLnNsaWNlKC01KSkpOmVzYyhiay5sLnNsaWNlKC0yKSl9PC9kaXY+YCkuam9pbignJyl9PC9kaXY+',
'PGRpdiBjbGFzcz0ibGVnZW5kIj4ke2NzZXIubWFwKHM9PmA8c3Bhbj48aSBzdHlsZT0iYmFja2dyb3VuZDoke3NbMV19Ij48L2k+JHtzWzJdfTwvc3Bhbj5g',
'KS5qb2luKCcnKX08L2Rpdj48L2Rpdj4KICA8ZGl2IGNsYXNzPSJncmlkIGcyIj48ZGl2IGNsYXNzPSJjYXJkIiBkYXRhLXc9InRvcCI+PGgyPtij2YPYq9ix',
'INin2YTYo9i12YbYp9mBINi12LHZgdmL2Kc8L2gyPiR7aGJhcnModG9wLCd2YXIoLS13MSknKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIiBkYXRhLXc9',
'ImNyaXQiPjxoMj7Yo9i12YbYp9mBINmF2LPYqtmH2YTZg9ipINmI2LHYtdmK2K/Zh9inINmG2KfZgti1PC9oMj48dWwgY2xhc3M9Imxpc3QiPiR7Y3JpdC5t',
'YXAoaT0+YDxsaT48c3BhbiBzdHlsZT0ibWluLXdpZHRoOjAiPiR7aXRlbUxpbmsoaS5pZCl9IDxiZGk+JHtlc2MoaS5uYW1lKX08L2JkaT48L3NwYW4+PHNw',
'YW4gc3R5bGU9IndoaXRlLXNwYWNlOm5vd3JhcCI+JHtmbXQoYXYoaS5pZCxmaWx0ZXIpKX0gJHtwaWxsKHN0YXR1cyhpLGZpbHRlcikpfTwvc3Bhbj48L2xp',
'PmApLmpvaW4oJycpfHwnPGxpPtmE2Kcg2KrZiNis2K8g2KPYtdmG2KfZgSDZhtin2YLYtdipINmF2YYg2KfZhNmF2LPYqtmH2YTZg9ipPC9saT4nfTwvdWw+',
'PC9kaXY+PC9kaXY+CiAgJHtwZW5kaW5nLmxlbmd0aD9gPGRpdiBjbGFzcz0iY2FyZCIgZGF0YS13PSJwZW5kaW5nIj48aDI+2K3YsdmD2KfYqiDYqtit2KrY',
'p9isINmF2LHYp9is2LnYqSAoJHtwZW5kaW5nLmxlbmd0aH0pPC9oMj48dWwgY2xhc3M9Imxpc3QiPiR7cGVuZGluZy5zbGljZSgwLDgpLm1hcCh0PT5gPGxp',
'IGRhdGEtZml4PSIke2VzYyh0LmlkKX0iIHJvbGU9ImJ1dHRvbiIgdGFiaW5kZXg9IjAiIHN0eWxlPSJjdXJzb3I6cG9pbnRlciI+PHNwYW4+JHt0bmFtZSh0',
'LnR5cGUpfSDCtyA8YmRpPiR7ZXNjKEJZW3QuaXRlbV0/Lm5hbWV8fHQuaXRlbSl9PC9iZGk+IMK3INil2LDZhiAke2VzYyh0LnJlZnx8J+KAlCcpfTwvc3Bh',
'bj48c3BhbiBjbGFzcz0icGlsbCB3YXJuIj4ke2NoZWNrKHQpfSDil4Ig2KrYudiv2YrZhDwvc3Bhbj48L2xpPmApLmpvaW4oJycpfTwvdWw+JHtwZW5kaW5n',
'Lmxlbmd0aD44P2A8cCBjbGFzcz0ibXV0Ij7ZiNmB2YrZhyAke3BlbmRpbmcubGVuZ3RoLTh9INit2LHZg9ipINiq2KfZhtmK2KnYjCDYp9mB2KrYrdmKINin',
'2YTYs9is2YQuPC9wPmA6Jyd9PC9kaXY+YDonJ31gOwp9OwpBRlRFUi5kYXNoPWFuaW1hdGU9PnsKICBpZighYW5pbWF0ZXx8bWF0Y2hNZWRpYSgnKHByZWZl',
'cnMtcmVkdWNlZC1tb3Rpb246cmVkdWNlKScpLm1hdGNoZXMpcmV0dXJuOwogICQkKCdbZGF0YS1uXScpLmZvckVhY2goZWw9Pntjb25zdCBuPStlbC5kYXRh',
'c2V0Lm4sdDA9cGVyZm9ybWFuY2Uubm93KCk7Y29uc3QgZj10PT57Y29uc3QgcD1NYXRoLm1heCgwLE1hdGgubWluKDEsKHQtdDApLzExMDApKTtlbC50ZXh0',
'Q29udGVudD1mbXQoTWF0aC5yb3VuZChuKigxLSgxLXApKiozKSkpO2lmKHA8MSlyZXF1ZXN0QW5pbWF0aW9uRnJhbWUoZik7ZWxzZSBlbC50ZXh0Q29udGVu',
'dD1mbXQobil9O3JlcXVlc3RBbmltYXRpb25GcmFtZShmKX0pOwp9OwoKLyogLS0tLS0tLS0tLSBpdGVtcyAtLS0tLS0tLS0tICovCmNvbnN0IG1hdGNoPShp',
'LHEpPT4oaS5pZCsnICcraS5jb2RlKycgJytpLm5hbWUrJyAnK2kubG9jQSsnICcraS5sb2NCKS50b0xvd2VyQ2FzZSgpLmluY2x1ZGVzKHEudG9Mb3dlckNh',
'c2UoKSk7CmZ1bmN0aW9uIHBhZ2VyKG4sc2l6ZSl7Y29uc3QgcGFnZXM9TWF0aC5tYXgoMSxNYXRoLmNlaWwobi9zaXplKSk7dWkucGFnZT1NYXRoLm1pbih1',
'aS5wYWdlLHBhZ2VzLTEpO3JldHVybiBgPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDoxMHB4O2FsaWduLWl0ZW1zOmNlbnRlciI+PGJ1dHRv',
'biBjbGFzcz0iYnRuIiBkYXRhLXBhZ2U9Ii0xIiAke3VpLnBhZ2U/Jyc6J2Rpc2FibGVkJ30+2KfZhNiz2KfYqNmCPC9idXR0b24+PHNwYW4gY2xhc3M9Im11',
'dCI+2LXZgdit2KkgJHt1aS5wYWdlKzF9INmF2YYgJHtwYWdlc30gwrcgJHtufSDZhtiq2YrYrNipPC9zcGFuPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1w',
'YWdlPSIxIiAke3VpLnBhZ2U8cGFnZXMtMT8nJzonZGlzYWJsZWQnfT7Yp9mE2KrYp9mE2Yo8L2J1dHRvbj48L2Rpdj5gfQpmdW5jdGlvbiBpdGVtc1RhYmxl',
'KCl7CiAgY29uc3QgTD1JVEVNUy5maWx0ZXIoaT0+bWF0Y2goaSx1aS5xKSYmKCF1aS5zdGF0dXN8fHN0YXR1cyhpKT09PXVpLnN0YXR1cykpLHBnPXBhZ2Vy',
'KEwubGVuZ3RoLDMwKTsKICByZXR1cm4gdGFibGUoWyfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZiNit2K/YqScsJ0FCRVNPJywnQUVTTycsJ9in',
'2YTYpdis2YXYp9mE2YonLCfYp9mE2YXZiNmC2LkgQUJFU08gLyBBRVNPJywn2KfZhNit2KfZhNipJ10sTC5zbGljZSh1aS5wYWdlKjMwLHVpLnBhZ2UqMzAr',
'MzApLm1hcChpPT5gPHRyPjx0ZD4ke2l0ZW1MaW5rKGkuaWQpfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC90ZD48',
'dGQ+JHtlc2MoaS51bml0KX08L3RkPjx0ZD4ke2ZtdChhdihpLmlkLCdBQkVTTycpKX08L3RkPjx0ZD4ke2ZtdChhdihpLmlkLCdBRVNPJykpfTwvdGQ+PHRk',
'PjxiPiR7Zm10KGF2KGkuaWQpKX08L2I+PC90ZD48dGQ+PGJkaT4ke2VzYyhpLmxvY0F8fCfigJQnKX08L2JkaT4gLyA8YmRpPiR7ZXNjKGkubG9jQnx8J+KA',
'lCcpfTwvYmRpPjwvdGQ+PHRkPiR7cGlsbChzdGF0dXMoaSkpfTwvdGQ+PC90cj5gKS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDYo9i12YbYp9mBINmF2LfY',
'p9io2YLYqScpK3BnOwp9ClZJRVdTLml0ZW1zPSgpPT5gPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbTox',
'MHB4Ij48bGFiZWw+2KjYrdirINio2KfZhNmD2YjYryDYo9mIINin2YTZiNi12YEg2KPZiCDYp9mE2YXZiNmC2Lk8aW5wdXQgaWQ9InEiIHZhbHVlPSIke2Vz',
'Yyh1aS5xKX0iPjwvbGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxNzBweCI+2KfZhNit2KfZhNipPHNlbGVjdCBpZD0ic3RhdHVzIj48b3B0aW9uIHZh',
'bHVlPSIiPtin2YTZg9mEPC9vcHRpb24+JHtPYmplY3QuZW50cmllcyhTTkFNRSkubWFwKChbayx2XSk9PmA8b3B0aW9uIHZhbHVlPSIke2t9IiAke3VpLnN0',
'YXR1cz09PWs/J3NlbGVjdGVkJzonJ30+JHt2fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+JHtHUz8nJzonPGJ1dHRvbiBjbGFzcz0i',
'YnRuIHByaSIgZGF0YS1hY3Q9Im5ld2l0ZW0iPisg2LXZhtmBINis2K/ZitivPC9idXR0b24+J308YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjc3ZT',
'dG9jayI+2KrYtdiv2YrYsSDYp9mE2KPYsdi12K/YqTwvYnV0dG9uPjwvZGl2PjxkaXYgaWQ9Imxpc3QiPiR7aXRlbXNUYWJsZSgpfTwvZGl2PjwvZGl2PmA7',
'CmZ1bmN0aW9uIHNob3dJdGVtKGlkKXsKICBjb25zdCBpPUJZW2lkXTtpZighaSlyZXR1cm47Y29uc3QgaD1tb3ZlcygpLmZpbHRlcihtPT5tLml0ZW09PT1p',
'ZCkuc29ydCgoYSxiKT0+Yi5kYXRlLmxvY2FsZUNvbXBhcmUoYS5kYXRlKSkuc2xpY2UoMCwzMCk7CiAgJCgnI2RsZycpLmlubmVySFRNTD1gPGgyPjxiZGk+',
'JHtlc2MoaS5uYW1lKX08L2JkaT48L2gyPjxwIGNsYXNzPSJtdXQiIGRpcj0ibHRyIj4ke2VzYyhpLmlkKX0gwrcgJHtlc2MoaS5jb2RlKX0gwrcgJHtlc2Mo',
'aS51bml0KX08L3A+JHt0YWJsZShbJ9in2YTZhdiu2LLZhicsJ9mF2KrYp9itJywn2YHYrdi1Jywn2KXYtdmE2KfYrScsJ9iq2KfZhNmBJywn2KfZhNmF2YjZ',
'gti5J10sV0gubWFwKHc9Pntjb25zdCBzPVNUW2lkKyd8Jyt3XTtyZXR1cm4gYDx0cj48dGQ+JHt3fTwvdGQ+PHRkPjxiPiR7Zm10KHMuYXYpfTwvYj48L3Rk',
'Pjx0ZD4ke2ZtdChzLmluc3ApfTwvdGQ+PHRkPiR7Zm10KHMucmVwKX08L3RkPjx0ZD4ke2ZtdChzLmRhbSl9PC90ZD48dGQ+PGJkaT4ke2VzYyh3PT09J0FC',
'RVNPJz9pLmxvY0E6aS5sb2NCKX08L2JkaT48L3RkPjwvdHI+YH0pLmpvaW4oJycpKX08ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW46MTBweCAwIj48',
'YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idHhmb3IiIGRhdGEtaWQ9IiR7ZXNjKGlkKX0iPtiq2LPYrNmK2YQg2K3YsdmD2Kk8L2J1dHRvbj48',
'YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJlZGl0aXRlbSIgZGF0YS1pZD0iJHtlc2MoaWQpfSI+2KrYudiv2YrZhCDYp9mE2LXZhtmBPC9idXR0b24+',
'PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2LrZhNin2YI8L2J1dHRvbj48L2Rpdj48aDI+2KLYrtixINin2YTYrdix2YPYp9iqPC9o',
'Mj4ke3RhYmxlKFsn2KfZhNiq2KfYsdmK2K4nLCfYp9mE2K3YsdmD2KknLCfYp9mE2YXYrtiy2YYnLCfYp9mE2YPZhdmK2KknLCfYp9mE2YXZiNmC2LknLCfY',
'p9mE2LPZitix2YrYp9mEJ10saC5tYXAobT0+YDx0cj48dGQ+JHtlc2MobS5kYXRlKX08L3RkPjx0ZD4ke3RuYW1lKG0udHlwZSl9PC90ZD48dGQ+JHtlc2Mo',
'bS53aCl9PC90ZD48dGQ+JHtmbXQobS5xdHkpfTwvdGQ+PHRkPiR7ZXNjKG0ubG9jKX08L3RkPjx0ZD4ke2VzYyhtLnNlcmlhbCl9PC90ZD48L3RyPmApLmpv',
'aW4oJycpLCfZhNinINiq2YjYrNivINit2LHZg9in2Kog2YTZh9iw2Kcg2KfZhNi12YbZgScpfWA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5z',
'aG93TW9kYWwoKTsKfQpjb25zdCBmaWVsZD0oayxsLHYsdHlwZT0ndGV4dCcsZXh0cmE9JycpPT5gPGxhYmVsPiR7bH08aW5wdXQgbmFtZT0iJHtrfSIgdHlw',
'ZT0iJHt0eXBlfSIgdmFsdWU9IiR7ZXNjKHY/PycnKX0iICR7ZXh0cmF9PjwvbGFiZWw+YDsKZnVuY3Rpb24gaXRlbUZvcm0oaSl7CiAgY29uc3QgaWQ9aT8u',
'aWR8fFN0cmluZyhNYXRoLm1heCgwLC4uLklURU1TLm1hcCh4PT5wYXJzZUludCh4LmlkKXx8MCkpKzEpLnBhZFN0YXJ0KDUsJzAnKTsKICAkKCcjZGxnJyku',
'aW5uZXJIVE1MPWA8Zm9ybSBpZD0iaXRlbUZvcm0iIGRhdGEtaWQ9IiR7ZXNjKGlkKX0iIGRhdGEtbmV3PSIke2k/Jyc6MX0iPjxoMj4ke2k/J9iq2LnYr9mK',
'2YQg2LXZhtmBJzon2LXZhtmBINis2K/ZitivJ30gPHNwYW4gY2xhc3M9InBpbGwiIGRpcj0ibHRyIj4ke2VzYyhpZCl9PC9zcGFuPjwvaDI+PGRpdiBjbGFz',
'cz0iZm9ybSI+JHtmaWVsZCgnY29kZScsJ9mD2YjYryDYp9mE2LXZhtmBJyxpPy5jb2RlLCd0ZXh0JywncmVxdWlyZWQgZGlyPSJsdHIiJyl9JHtmaWVsZCgn',
'bmFtZScsJ9in2YTZiNi12YEnLGk/Lm5hbWUsJ3RleHQnLCdyZXF1aXJlZCcpfSR7ZmllbGQoJ3VuaXQnLCfYp9mE2YjYrdiv2KknLGk/LnVuaXQ/PydQQycp',
'fSR7ZmllbGQoJ21pbicsJ9in2YTYrdivINin2YTYo9iv2YbZiSAo2YHYp9ix2LogPSA1KScsaT8ubWluLCdudW1iZXInLCdtaW49IjAiIHN0ZXA9ImFueSIn',
'KX0ke2ZpZWxkKCdsb2NBJywn2KfZhNmF2YjZgti5INmB2YogQUJFU08nLGk/LmxvY0EpfSR7ZmllbGQoJ2xvY0InLCfYp9mE2YXZiNmC2Lkg2YHZiiBBRVNP',
'JyxpPy5sb2NCKX0ke2k/Jyc6ZmllbGQoJ29wZW5BJywn2LHYtdmK2K8gQUJFU08nLDAsJ251bWJlcicsJ21pbj0iMCIgc3RlcD0iYW55IicpK2ZpZWxkKCdv',
'cGVuQicsJ9ix2LXZitivIEFFU08nLDAsJ251bWJlcicsJ21pbj0iMCIgc3RlcD0iYW55IicpfTwvZGl2PjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdp',
'bi10b3A6MTJweCI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4PC9idXR0b24+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEt',
'YWN0PSJjbG9zZSI+2KXZhNi62KfYoTwvYnV0dG9uPjwvZGl2PjwvZm9ybT5gOwogIGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFsKCk7',
'Cn0KCi8qIC0tLS0tLS0tLS0gbmV3IHRyYW5zYWN0aW9uIC0tLS0tLS0tLS0gKi8KY29uc3QgcGVyc29uPShrLGwsdGVhbSxzZWwpPT5gPGxhYmVsPiR7bH08',
'c2VsZWN0IG5hbWU9IiR7a30iPjxvcHRpb24gdmFsdWU9IiI+2KfYrtiq2LE8L29wdGlvbj4ke0JBU0UucGVvcGxlLmZpbHRlcihwPT5wWzNdPT09dGVhbSku',
'bWFwKHA9PmA8b3B0aW9uICR7c2VsPT09cFsxXT8nc2VsZWN0ZWQnOicnfT4ke2VzYyhwWzFdKX08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xh',
'YmVsPmA7CmNvbnN0IGl0ZW1MaXN0PSgpPT5gPGRhdGFsaXN0IGlkPSJhbGxJdGVtcyI+JHtJVEVNUy5tYXAoaT0+YDxvcHRpb24gdmFsdWU9IiR7ZXNjKGku',
'aWQpfSI+JHtlc2MoaS5jb2RlKX0gfCAke2VzYyhpLm5hbWUpfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvZGF0YWxpc3Q+YDsKZnVuY3Rpb24gZmluZEl0ZW0o',
'dCl7Y29uc3Qgcz1TdHJpbmcodCkudHJpbSgpO2lmKCFzKXJldHVybiBudWxsO2NvbnN0IHA9cy5zcGxpdCgnfCcpO2NvbnN0IGs9KC9eQkVOQkFOXHwvaS50',
'ZXN0KHMpP3BbcC5sZW5ndGgtMV06cFswXSkudHJpbSgpLnRvTG93ZXJDYXNlKCk7cmV0dXJuIEJZW2tdfHxCWVtrLnBhZFN0YXJ0KDUsJzAnKV18fElURU1T',
'LmZpbmQoaT0+aS5jb2RlLnRvTG93ZXJDYXNlKCk9PT1rKXx8bnVsbH0KZnVuY3Rpb24gaGludCgpe2NvbnN0IGY9JCgnI3R4Rm9ybScpO2lmKCFmKXJldHVy',
'bjtjb25zdCBpPWZpbmRJdGVtKGYuZWxlbWVudHMuc2t1LnZhbHVlKTt1aS50eEl0ZW09Zi5lbGVtZW50cy5za3UudmFsdWU7JCgnI2hpbnQnKS5pbm5lckhU',
'TUw9aT9gPGI+PGJkaT4ke2VzYyhpLm5hbWUpfTwvYmRpPjwvYj4gwrcg2KfZhNmF2KrYp9itOiBBQkVTTyA8Yj4ke2ZtdChhdihpLmlkLCdBQkVTTycpKX08',
'L2I+IMK3IEFFU08gPGI+JHtmbXQoYXYoaS5pZCwnQUVTTycpKX08L2I+ICR7ZXNjKGkudW5pdCl9YDooZi5lbGVtZW50cy5za3UudmFsdWU/J9mE2Kcg2YrZ',
'iNis2K8g2LXZhtmBINio2YfYsNinINin2YTYsdmC2YUg2KPZiCDYp9mE2YPZiNivJzon2KfZg9iq2Kgg2LHZgtmFINin2YTYtdmG2YEg2KPZiCDYp9mE2YPZ',
'iNivINij2Ygg2KzYstihINmF2YYg2KfZhNmI2LXZgSDZiNin2K7YqtixJyl9ClZJRVdTLm1vdmU9KCk9PnsKICBjb25zdCB0PXVpLnR4VHlwZSx4PXQ9PT0n',
'VHJhbnNmZXInOwogIHJldHVybiBgPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMnB4Ij4ke1snSXNz',
'dWUnLCdSZWNlaXB0JywnVHJhbnNmZXInLCdSZXR1cm4gdG8gU3RvY2snLCdEYW1hZ2VkIFJldHVybiddLm1hcChrPT5gPGJ1dHRvbiBjbGFzcz0iYnRuICR7',
'dD09PWs/J29uJzonJ30iIGRhdGEtdHQ9IiR7a30iPiR7dG5hbWUoayl9PC9idXR0b24+YCkuam9pbignJyl9PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAyMTBw',
'eCI+2KPZhtmI2KfYuSDYo9iu2LHZiTxzZWxlY3QgaWQ9Im1vcmVUeXBlIj48b3B0aW9uIHZhbHVlPSIiPtin2K7YqtixPC9vcHRpb24+JHtPYmplY3Qua2V5',
'cyhUWVBFUykuZmlsdGVyKGs9PiFbJ0lzc3VlJywnUmVjZWlwdCcsJ1RyYW5zZmVyJywnUmV0dXJuIHRvIFN0b2NrJywnRGFtYWdlZCBSZXR1cm4nLCdUcmFu',
'c2ZlciBPdXQnLCdUcmFuc2ZlciBJbiddLmluY2x1ZGVzKGspKS5tYXAoaz0+YDxvcHRpb24gdmFsdWU9IiR7a30iICR7dD09PWs/J3NlbGVjdGVkJzonJ30+',
'JHt0bmFtZShrKX08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPjwvZGl2PgogIDxmb3JtIGlkPSJ0eEZvcm0iPjxoMj4ke3RuYW1lKHQp',
'fTwvaDI+PGRpdiBjbGFzcz0iZm9ybSI+PGxhYmVsPtin2YTYtdmG2YE8aW5wdXQgbmFtZT0ic2t1IiBsaXN0PSJhbGxJdGVtcyIgdmFsdWU9IiR7ZXNjKHVp',
'LnR4SXRlbSl9IiByZXF1aXJlZCBhdXRvY29tcGxldGU9Im9mZiI+PC9sYWJlbD48bGFiZWw+JHt4PyfZhdmGINmF2K7YstmGJzon2KfZhNmF2K7YstmGJ30k',
'e3doU2VsKCd3aCcsdWkudHhXaCl9PC9sYWJlbD4ke2ZpZWxkKCdxdHknLCfYp9mE2YPZhdmK2KknLCcnLCdudW1iZXInLCdtaW49IjAuMDEiIHN0ZXA9ImFu',
'eSIgcmVxdWlyZWQnKX0ke2ZpZWxkKCdkYXRlJywn2KfZhNiq2KfYsdmK2K4nLHRvZGF5KCksJ2RhdGUnLCdyZXF1aXJlZCBtaW49IjIwMjYtMTItMDEiIG1h',
'eD0iJyt0b2RheSgpKyciJyl9JHtmaWVsZCgncmVmJywn2LHZgtmFINil2LDZhiDYp9mE2LXYsdmBJywnJywndGV4dCcsdD09PSdJc3N1ZSd8fHg/J3JlcXVp',
'cmVkJzonJyl9JHtwZXJzb24oJ3JlY3YnLCfYp9mE2YXYs9iq2YTZhScsJ0VsZWN0cmljYWwgVGVhbScpfSR7cGVyc29uKCdoYW5kJywn2KfZhNmF2Y/Ys9mE',
'2ZDZkdmFJywnV2FyZWhvdXNlIFRlYW0nLHVpLndobyl9PGxhYmVsPtit2KfZhNipINin2YTYtdmG2YE8c2VsZWN0IG5hbWU9ImNvbmQiPjxvcHRpb24gdmFs',
'dWU9IiI+2KfYrtiq2LE8L29wdGlvbj4ke0NPTkRTLm1hcChjPT5gPG9wdGlvbj4ke2N9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD4k',
'e2ZpZWxkKCdzZXJpYWwnLCfYp9mE2LHZgtmFINin2YTYqtiz2YTYs9mE2YonLCcnKX0ke2ZpZWxkKCdsb2MnLCfYp9mE2YXZiNmC2LkgLyDYp9mE2YjYrNmH',
'2KknLCcnKX0ke2ZpZWxkKCdub3RlcycsJ9mF2YTYp9it2LjYp9iqJywnJyl9PC9kaXY+CiAgPHAgY2xhc3M9Im11dCIgc3R5bGU9Im1hcmdpbjoxMnB4IDAi',
'Ptio2LnYryDYqtiz2KzZitmEINin2YTYrdix2YPYqdiMINmK2LnYqtmF2K/Zh9inINij2YXZitmGINin2YTZhdiu2LLZhiDYq9mFINmF2LPYqtmE2YUg2KfZ',
'hNmD2YfYsdio2KfYoSDZg9mE2Ywg2KjYrdiz2KfYqNmHINij2Ygg2KjYsdmC2YUgUElOINin2YTYrtin2LUg2KjZhy4g2YTYpyDYqtmP2LPYrNmR2Y7ZhCDY',
'p9mE2KrZiNmC2YrYudin2Kog2LnZhtivINil2YbYtNin2KEg2KfZhNit2LHZg9ipLjwvcD48cCBpZD0iaGludCIgY2xhc3M9Im11dCI+PC9wPjxidXR0b24g',
'Y2xhc3M9ImJ0biBwcmkiPtiq2LPYrNmK2YQg2KfZhNit2LHZg9ipPC9idXR0b24+PC9mb3JtPiR7aXRlbUxpc3QoKX08L2Rpdj5gOwp9OwpBRlRFUi5tb3Zl',
'PWhpbnQ7CgovKiAtLS0tLS0tLS0tIHNjYW4gJiBjb3VudCAtLS0tLS0tLS0tICovClZJRVdTLmNvdW50PSgpPT57CiAgY29uc3QgaT11aS5jdXImJkJZW3Vp',
'LmN1cl0scm93cz1PYmplY3QuZW50cmllcyh1aS5kb25lKS5tYXAoKFtrLGRdKT0+YDx0cj48dGQ+JHtpdGVtTGluayhrLnNwbGl0KCd8JylbMF0pfTwvdGQ+',
'PHRkPiR7ay5zcGxpdCgnfCcpWzFdfTwvdGQ+PHRkPiR7Zm10KGQuc3lzKX08L3RkPjx0ZD4ke2ZtdChkLmFjdCl9PC90ZD48dGQ+PHNwYW4gY2xhc3M9InBp',
'bGwgJHtkLmFjdC1kLnN5cz8nbG93Jzonb2snfSIgZGlyPSJsdHIiPiR7ZC5hY3Q+ZC5zeXM/JysnOicnfSR7Zm10KGQuYWN0LWQuc3lzKX08L3NwYW4+PC90',
'ZD48L3RyPmApLmpvaW4oJycpOwogIHJldHVybiBgPGRpdiBjbGFzcz0iZ3JpZCBnMiI+PGRpdiBjbGFzcz0iY2FyZCI+PGxhYmVsPtin2YTZhdiu2LLZhiR7',
'd2hTZWwoJ2N3aCcsdWkuY3doKX08L2xhYmVsPgogIDxkaXYgY2xhc3M9InNjYW5ib3giIHN0eWxlPSJtYXJnaW46MTBweCAwIj48dmlkZW8gaWQ9InZpZGVv',
'IiBwbGF5c2lubGluZSBtdXRlZCBoaWRkZW4+PC92aWRlbz48ZGl2IGlkPSJjYW1Nc2ciPti12YjZkdixINmF2YTYtdmCIFFSINin2YTYrtin2LUg2KjYp9mE',
'2LXZhtmBPC9kaXY+PC9kaXY+CiAgPGRpdiBjbGFzcz0icm93Ij48bGFiZWwgY2xhc3M9ImJ0biBwcmkiIHN0eWxlPSJmbGV4OjE7dGV4dC1hbGlnbjpjZW50',
'ZXI7Zm9udC1zaXplOjE0cHg7Y29sb3I6dmFyKC0tYWNjZmcpIj7wn5O3INi12YjZkdixINmD2YjYryBRUjxpbnB1dCBpZD0ic2hvdCIgdHlwZT0iZmlsZSIg',
'YWNjZXB0PSJpbWFnZS8qIiBjYXB0dXJlPSJlbnZpcm9ubWVudCIgaGlkZGVuPjwvbGFiZWw+JHtvbmxpbmU/Jyc6JzxidXR0b24gY2xhc3M9ImJ0biIgZGF0',
'YS1hY3Q9ImNhbSI+2YPYp9mF2YrYsdinINmF2KjYp9i02LHYqTwvYnV0dG9uPid9PC9kaXY+CiAgPGZvcm0gaWQ9ImNvZGVGb3JtIiBjbGFzcz0icm93IiBz',
'dHlsZT0ibWFyZ2luLXRvcDo4cHgiPjxsYWJlbD7Yo9mIINin2YPYqtioINin2YTYsdmC2YUgLyDYp9mE2YPZiNiv2Iwg2KPZiCDYp9iz2KrYrtiv2YUg2YLY',
'p9ix2KYg2KfZhNio2KfYsdmD2YjYrzxpbnB1dCBpZD0iY29kZSIgbGlzdD0iYWxsSXRlbXMiIGF1dG9jb21wbGV0ZT0ib2ZmIj48L2xhYmVsPjxidXR0b24g',
'Y2xhc3M9ImJ0biI+2KjYrdirPC9idXR0b24+PC9mb3JtPiR7aXRlbUxpc3QoKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIj4ke2k/YDxoMj48YmRpPiR7',
'ZXNjKGkubmFtZSl9PC9iZGk+PC9oMj48cCBjbGFzcz0ibXV0IiBkaXI9Imx0ciI+JHtlc2MoaS5pZCl9IMK3ICR7ZXNjKGkuY29kZSl9PC9wPjxwPtin2YTZ',
'hdmI2YLYuTogPGJkaT4ke2VzYygodWkuY3doPT09J0FCRVNPJz9pLmxvY0E6aS5sb2NCKXx8J9i62YrYsSDZhdiz2KzZhCcpfTwvYmRpPjxicj7Ysdi12YrY',
'ryDYp9mE2YbYuNin2YUg2YHZiiAke3VpLmN3aH06IDxiIHN0eWxlPSJmb250LXNpemU6MjZweCI+JHtmbXQoYXYoaS5pZCx1aS5jd2gpKX08L2I+ICR7ZXNj',
'KGkudW5pdCl9PC9wPjxmb3JtIGlkPSJjb3VudEZvcm0iIGNsYXNzPSJmb3JtIiBkYXRhLXN5cz0iJHthdihpLmlkLHVpLmN3aCl9Ij4ke2ZpZWxkKCdhY3R1',
'YWwnLCfYp9mE2LnYr9ivINin2YTZgdi52YTZiicsJycsJ251bWJlcicsJ21pbj0iMCIgc3RlcD0iYW55IiByZXF1aXJlZCBpbnB1dG1vZGU9ImRlY2ltYWwi',
'Jyl9JHtwZXJzb24oJ3dobycsJ9in2YTZgtin2KbZhSDYqNin2YTYrNix2K8nLCdXYXJlaG91c2UgVGVhbScsdWkud2hvKX08YnV0dG9uIGNsYXNzPSJidG4g',
'cHJpIj7Yp9i52KrZhdin2K8g2KfZhNis2LHYrzwvYnV0dG9uPjwvZm9ybT48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tdG9wOjEwcHgiPjxidXR0',
'b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InR4Zm9yIiBkYXRhLWlkPSIke2VzYyhpLmlkKX0iPti12LHZgSDYo9mIINin2LPYqtmE2KfZhSDZh9iw2Kcg2KfZ',
'hNi12YbZgTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1pdGVtPSIke2VzYyhpLmlkKX0iPtiq2YHYp9i12YrZhNmHPC9idXR0b24+PC9kaXY+',
'YDonPGgyPtin2YTYtdmG2YEg2KfZhNmF2YXYs9mI2K08L2gyPjxwIGNsYXNzPSJtdXQiPtin2YXYs9itINmD2YjYryDYp9mE2LXZhtmBINmE2YrYuNmH2LEg',
'2LHYtdmK2K/ZhyDZiNmF2YjZgti52YfYjCDYq9mFINiz2KzZkdmEINin2YTYudiv2K8g2KfZhNmB2LnZhNmKLjwvcD4nfTwvZGl2PjwvZGl2PgogIDxkaXYg',
'Y2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+2KzZhNiz2Kkg2KfZhNis2LHY',
'ryAoJHtPYmplY3Qua2V5cyh1aS5kb25lKS5sZW5ndGh9KTwvaDI+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0icmVzZXQiPtio2K/YoSDYrNmE2LPY',
'qSDYrNiv2YrYr9ipPC9idXR0b24+PC9kaXY+JHt0YWJsZShbJ9in2YTYtdmG2YEnLCfYp9mE2YXYrtiy2YYnLCfYp9mE2YbYuNin2YUnLCfYp9mE2YHYudmE',
'2YonLCfYp9mE2YHYsdmCJ10scm93cywn2YTZhSDZitiq2YUg2KzYsdivINij2Yog2LXZhtmBINio2LnYrycpfTwvZGl2PmA7Cn07CmZ1bmN0aW9uIGZvdW5k',
'KHQpe2RpcnR5PWZhbHNlO2lmKC9eQkVOQkFOXHxUT09MXHwvaS50ZXN0KFN0cmluZyh0KS50cmltKCkpfHwoL15ULVxkKyQvaS50ZXN0KFN0cmluZyh0KS50',
'cmltKCkpJiZleHRyYS50Y2F0LnNvbWUodT0+dS5uby50b0xvd2VyQ2FzZSgpPT09U3RyaW5nKHQpLnRyaW0oKS50b0xvd2VyQ2FzZSgpKSkpe3RjRm91bmQo',
'dCk7cmV0dXJufWNvbnN0IGk9ZmluZEl0ZW0odCk7aWYoIWkpe3RvYXN0KCfZhNinINmK2YjYrNivINi12YbZgSDYqNin2YTZg9mI2K8gJytTdHJpbmcodCku',
'c2xpY2UoMCw0MCkpO3JldHVybn1zdG9wQ2FtKCk7dWkuY3VyPWkuaWQ7bmF2aWdhdG9yLnZpYnJhdGU/Lig4MCk7cmVuZGVyKCk7JCgnI2FjdHVhbCxbbmFt',
'ZT1hY3R1YWxdJyk/LmZvY3VzKCl9CmZ1bmN0aW9uIHN0b3BDYW0oKXtzdHJlYW0/LmdldFRyYWNrcygpLmZvckVhY2godD0+dC5zdG9wKCkpO3N0cmVhbT1u',
'dWxsfQpjb25zdCBjdj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMnKSxjeD1jdi5nZXRDb250ZXh0KCcyZCcse3dpbGxSZWFkRnJlcXVlbnRseTp0',
'cnVlfSk7CmZ1bmN0aW9uIGRlY29kZShzcmMsdyxoLG1heCl7Y29uc3Qgaz1NYXRoLm1pbigxLG1heC9NYXRoLm1heCh3LGgpKTtjdi53aWR0aD13Kmt8MDtj',
'di5oZWlnaHQ9aCprfDA7Y3guZHJhd0ltYWdlKHNyYywwLDAsY3Yud2lkdGgsY3YuaGVpZ2h0KTtjb25zdCBkPWN4LmdldEltYWdlRGF0YSgwLDAsY3Yud2lk',
'dGgsY3YuaGVpZ2h0KTtyZXR1cm4gd2luZG93LmpzUVI/anNRUihkLmRhdGEsZC53aWR0aCxkLmhlaWdodCk/LmRhdGE6bnVsbH0KYXN5bmMgZnVuY3Rpb24g',
'c3RhcnRDYW0oKXsKICB0cnl7c3RyZWFtPWF3YWl0IG5hdmlnYXRvci5tZWRpYURldmljZXMuZ2V0VXNlck1lZGlhKHt2aWRlbzp7ZmFjaW5nTW9kZTonZW52',
'aXJvbm1lbnQnfX0pO2NvbnN0IHY9JCgnI3ZpZGVvJyk7di5zcmNPYmplY3Q9c3RyZWFtO3YuaGlkZGVuPWZhbHNlOyQoJyNjYW1Nc2cnKS5oaWRkZW49dHJ1',
'ZTthd2FpdCB2LnBsYXkoKTsKICAgIGNvbnN0IHRpY2s9KCk9PntpZighc3RyZWFtfHwhdi5pc0Nvbm5lY3RlZClyZXR1cm4gc3RvcENhbSgpO2lmKHYudmlk',
'ZW9XaWR0aCl7Y29uc3QgdD1kZWNvZGUodix2LnZpZGVvV2lkdGgsdi52aWRlb0hlaWdodCw4MDApO2lmKHQpcmV0dXJuIGZvdW5kKHQpfXJlcXVlc3RBbmlt',
'YXRpb25GcmFtZSh0aWNrKX07dGljaygpOwogIH1jYXRjaChlKXtjb25zdCBtPSQoJyNjYW1Nc2cnKTtpZihtKW0udGV4dENvbnRlbnQ9J9in2YTZg9in2YXZ',
'itix2Kcg2KfZhNmF2KjYp9i02LHYqSDYutmK2LEg2YXYqtin2K3YqSDZh9mG2KcuINin2LPYqtiu2K/ZhSDYstixIMKr2LXZiNmR2LEg2YPZiNivIFFSwrsu',
'J30KfQpmdW5jdGlvbiBzaG90KGZpbGUpe2NvbnN0IGltZz1uZXcgSW1hZ2UoKSx1cmw9VVJMLmNyZWF0ZU9iamVjdFVSTChmaWxlKTtpbWcub25sb2FkPSgp',
'PT57Y29uc3QgdD1kZWNvZGUoaW1nLGltZy53aWR0aCxpbWcuaGVpZ2h0LDE0MDApfHxkZWNvZGUoaW1nLGltZy53aWR0aCxpbWcuaGVpZ2h0LDcwMCk7VVJM',
'LnJldm9rZU9iamVjdFVSTCh1cmwpO3Q/Zm91bmQodCk6dG9hc3QoJ9mE2YUg2KPYqti52LHZgSDYudmE2Ykg2KfZhNmD2YjYry4g2YLYsdmR2Kgg2KfZhNmD',
'2KfZhdmK2LHYpyDZiNi12YjZkdixINmB2Yog2KXYttin2KHYqSDYo9mI2LbYrScpfTtpbWcub25lcnJvcj0oKT0+dG9hc3QoJ9iq2LnYsNixINmB2KrYrSDY',
'p9mE2LXZiNix2KknKTtpbWcuc3JjPXVybH0KCi8qIC0tLS0tLS0tLS0gc3RvY2sgc3RhdHVzLCBsb2csIHJlcG9ydCwgdG9vbHMgLS0tLS0tLS0tLSAqLwpm',
'dW5jdGlvbiBzdG9ja1RhYmxlKCl7CiAgY29uc3QgTD1bXTtmb3IoY29uc3QgaSBvZiBJVEVNUylpZihtYXRjaChpLHVpLnEpKWZvcihjb25zdCB3IG9mIFdI',
'KXtpZihmaWx0ZXImJnchPT1maWx0ZXIpY29udGludWU7Y29uc3Qgcz1TVFtpLmlkKyd8Jyt3XTtpZih1aS5zdGF0dXM/c3RhdHVzKGksdyk9PT11aS5zdGF0',
'dXM6dHJ1ZSlMLnB1c2goW2ksdyxzXSl9CiAgY29uc3QgcGc9cGFnZXIoTC5sZW5ndGgsNDApOwogIHJldHVybiB0YWJsZShbJ9in2YTZg9mI2K8nLCfYp9mE',
'2YjYtdmBJywn2KfZhNmF2K7YstmGJywn2YXYqtin2K0nLCfYqtit2Kog2KfZhNmB2K3YtScsJ9iq2K3YqiDYp9mE2KXYtdmE2KfYrScsJ9iq2KfZhNmBJywn',
'2KXYrNmF2KfZhNmKINmB2LnZhNmKJywn2KfZhNit2KfZhNipJ10sTC5zbGljZSh1aS5wYWdlKjQwLHVpLnBhZ2UqNDArNDApLm1hcCgoW2ksdyxzXSk9PmA8',
'dHI+PHRkPiR7aXRlbUxpbmsoaS5pZCl9PC90ZD48dGQgY2xhc3M9IndyYXAiPjxiZGk+JHtlc2MoaS5uYW1lKX08L2JkaT48L3RkPjx0ZD4ke3d9PC90ZD48',
'dGQ+PGI+JHtmbXQocy5hdil9PC9iPjwvdGQ+PHRkPiR7Zm10KHMuaW5zcCl9PC90ZD48dGQ+JHtmbXQocy5yZXApfTwvdGQ+PHRkPiR7Zm10KHMuZGFtKX08',
'L3RkPjx0ZD4ke2ZtdChzLmF2K3MuaW5zcCtzLnJlcCtzLmRhbSl9PC90ZD48dGQ+JHtwaWxsKHN0YXR1cyhpLHcpKX08L3RkPjwvdHI+YCkuam9pbignJykp',
'K3BnOwp9ClZJRVdTLnN0b2NrPSgpPT5gPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij48bGFi',
'ZWw+2KjYrdirPGlucHV0IGlkPSJxIiB2YWx1ZT0iJHtlc2ModWkucSl9Ij48L2xhYmVsPjxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTUwcHgiPtin2YTZhdiu',
'2LLZhiR7d2hTZWwoJ2ZpbHRlcicsZmlsdGVyLHRydWUpfTwvbGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxNTBweCI+2KfZhNit2KfZhNipPHNlbGVj',
'dCBpZD0ic3RhdHVzIj48b3B0aW9uIHZhbHVlPSIiPtin2YTZg9mEPC9vcHRpb24+JHtPYmplY3QuZW50cmllcyhTTkFNRSkubWFwKChbayx2XSk9PmA8b3B0',
'aW9uIHZhbHVlPSIke2t9IiAke3VpLnN0YXR1cz09PWs/J3NlbGVjdGVkJzonJ30+JHt2fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+',
'PC9kaXY+PGRpdiBpZD0ibGlzdCI+JHtzdG9ja1RhYmxlKCl9PC9kaXY+PC9kaXY+YDsKZnVuY3Rpb24gbG9nVGFibGUoKXsKICBjb25zdCBxPXVpLmhpc3RR',
'LnRvTG93ZXJDYXNlKCksTD1bLi4uVFgsLi4uaGlzdC5zbGljZSgpLnJldmVyc2UoKSwuLi5QQVNULnNsaWNlKCkucmV2ZXJzZSgpXS5maWx0ZXIobT0+IXF8',
'fFttLmRhdGUsdG5hbWUobS50eXBlKSxtLnR5cGUsbS53aCxtLml0ZW0sQllbbS5pdGVtXT8uY29kZSxCWVttLml0ZW1dPy5uYW1lLG0ucmVmLG0ucmVjdixt',
'LmxvYyxtLnNlcmlhbF0uam9pbignICcpLnRvTG93ZXJDYXNlKCkuaW5jbHVkZXMocSkpLHBnPXBhZ2VyKEwubGVuZ3RoLDQwKTsKICByZXR1cm4gdGFibGUo',
'WyfYp9mE2KrYp9ix2YrYricsJ9in2YTYrdix2YPYqScsJ9in2YTZhdiu2LLZhicsJ9in2YTYtdmG2YEnLCfYp9mE2YjYtdmBJywn2KfZhNmD2YXZitipJywn',
'2LHZgtmFINin2YTYpdiw2YYnLCfYp9mE2YXYs9iq2YTZhScsJ9in2YTZhdmI2YLYuScsJ9in2YTYs9mK2LHZitin2YQnLCfYs9is2ZHZhNmH2KcnLCfYp9mE',
'2KrYrdmC2YInXSxMLnNsaWNlKHVpLnBhZ2UqNDAsdWkucGFnZSo0MCs0MCkubWFwKG09Pntjb25zdCBjPW0uaGlzdD8nJzpjaGVjayhtKSxzaWduZWQ9U3Ry',
'aW5nKG0ud3NpZykuc3RhcnRzV2l0aCgnWWVzJykmJlN0cmluZyhtLmVzaWcpLnN0YXJ0c1dpdGgoJ1llcycpLGNhblNpZ249WydhZG1pbicsJ2tlZXBlcics',
'J2VsZWN0cmljYWwnXS5pbmNsdWRlcyhCQlUudXNlcigpPy5yb2xlKSxjYW5FZGl0PUJCVS5jYW4oJ3dyaXRlJykmJighbmVlZFNpZ24obSl8fCFzaWduZWQp',
'O3JldHVybiBgPHRyPjx0ZD4ke2VzYyhtLmRhdGUpfTwvdGQ+PHRkPiR7dG5hbWUobS50eXBlKX08L3RkPjx0ZD4ke2VzYyhtLndofHwn4oCUJyl9PC90ZD48',
'dGQ+JHtpdGVtTGluayhtLml0ZW0pfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKEJZW20uaXRlbV0/Lm5hbWUpfTwvYmRpPjwvdGQ+PHRkPiR7',
'Zm10KG0ucXR5KX08L3RkPjx0ZD4ke2VzYyhtLnJlZil9PC90ZD48dGQ+JHtlc2MobS5yZWN2fHwnJyl9PC90ZD48dGQ+JHtlc2MobS5sb2MpfTwvdGQ+PHRk',
'PiR7ZXNjKG0uc2VyaWFsKX08L3RkPjx0ZD4ke20uYnk/YDxiZGk+JHtlc2MobS5ieSl9PC9iZGk+JHttLnRzP2A8ZGl2IGNsYXNzPSJtdXQiIHN0eWxlPSJm',
'b250LXNpemU6MTFweCI+JHtlc2MobS50cyl9PC9kaXY+YDonJ31gOic8c3BhbiBjbGFzcz0ibXV0Ij7igJQ8L3NwYW4+J308L3RkPjx0ZD4ke20uaGlzdD8n',
'PHNwYW4gY2xhc3M9Im11dCI+2LPYrNmEIDIwMjY8L3NwYW4+JzpgJHtjP2A8YnV0dG9uIGNsYXNzPSJwaWxsIHdhcm4iIHN0eWxlPSJib3JkZXI6MDtjdXJz',
'b3I6cG9pbnRlciIgZGF0YS1maXg9IiR7ZXNjKG0uaWQpfSI+JHtjfTwvYnV0dG9uPmA6JzxzcGFuIGNsYXNzPSJwaWxsIG9rIj7Ys9mE2YrZhTwvc3Bhbj4n',
'fSR7bS5zaGVldD8oR1M/KGNhbkVkaXQ/YCA8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtZml4PSIke2VzYyhtLmlkKX0iPtiq2LnYr9mK2YQ8L2J1dHRvbj5g',
'OicnKTonIDxzcGFuIGNsYXNzPSJtdXQiPtmF2YYg2KfZhNi02YrYqjwvc3Bhbj4nKTpgJHtjYW5FZGl0P2A8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtZml4',
'PSIke2VzYyhtLmlkKX0iPtiq2LnYr9mK2YQ8L2J1dHRvbj5gOicnfSAke3NpZ25lZHx8IW5lZWRTaWduKG0pfHwhY2FuU2lnbj8nJzpgIDxidXR0b24gY2xh',
'c3M9ImJ0biIgZGF0YS1zaWduPSIke2VzYyhtLmlkKX0iPiR7QkJVLnVzZXIoKT8ucm9sZT09PSdlbGVjdHJpY2FsJz8n2KfYudiq2YXYp9ivINin2YTZg9mH',
'2LHYqNin2KEnOifYp9iz2KrZg9mF2KfZhCDYp9mE2KrZiNmC2YrYuSd9PC9idXR0b24+YH0gJHtCQlUudXNlcigpPy5yb2xlPT09J2FkbWluJz9gPGJ1dHRv',
'biBjbGFzcz0iYnRuIGJhZCIgZGF0YS12b2lkPSIke2VzYyhtLmlkKX0iPtil2YTYutin2KE8L2J1dHRvbj5gOicnfWB9YH08L3RkPjwvdHI+YH0pLmpvaW4o',
'JycpKStwZzsKfQpWSUVXUy5sb2c9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEwcHgiPjxs',
'YWJlbD7YqNit2Ksg2KjYp9mE2LXZhtmBINij2Ygg2LHZgtmFINin2YTYpdiw2YYg2KPZiCDYp9mE2YXYs9iq2YTZhSDYo9mIINin2YTZhdmI2YLYuSDYo9mI',
'INin2YTYs9mK2LHZitin2YQ8aW5wdXQgaWQ9Imhpc3RRIiB2YWx1ZT0iJHtlc2ModWkuaGlzdFEpfSI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJidG4iIGRh',
'dGEtYWN0PSJjc3ZMb2ciPtiq2LXYr9mK2LEg2KfZhNiz2KzZhDwvYnV0dG9uPjwvZGl2PjxkaXYgaWQ9Imxpc3QiPiR7bG9nVGFibGUoKX08L2Rpdj48L2Rp',
'dj5gOwpmdW5jdGlvbiByZXBvcnQoKXsKICBjb25zdCB5PXVpLm1vbnRoLnNsaWNlKDAsNCksbW89K3VpLm1vbnRoLnNsaWNlKDUpLGFnZz17fTsKICBmb3Io',
'Y29uc3QgbSBvZiBtb3ZlcygpKXtpZih1aS5yZXBXaCYmbS53aCE9PXVpLnJlcFdoKWNvbnRpbnVlO2lmKG0udHlwZSE9PSdJc3N1ZScmJm0udHlwZSE9PSdS',
'ZXR1cm4gdG8gU3RvY2snKWNvbnRpbnVlO2lmKCFtLmRhdGUuc3RhcnRzV2l0aCh5KXx8bS5kYXRlLnNsaWNlKDAsNyk+dWkubW9udGgpY29udGludWU7Y29u',
'c3QgYT1hZ2dbbS5pdGVtXXx8KGFnZ1ttLml0ZW1dPXtpc3M6MCxyZXQ6MCx5dGQ6MH0pLHE9bnVtKG0ucXR5KTthLnl0ZCs9bS50eXBlPT09J0lzc3VlJz9x',
'Oi1xO2lmKG0uZGF0ZS5zdGFydHNXaXRoKHVpLm1vbnRoKSltLnR5cGU9PT0nSXNzdWUnP2EuaXNzKz1xOmEucmV0Kz1xfQogIHJldHVybiBPYmplY3QuZW50',
'cmllcyhhZ2cpLmZpbHRlcigoW2lkXSk9PkJZW2lkXSkubWFwKChbaWQsYV0pPT57Y29uc3QgaT1CWVtpZF0sYXZnPWEueXRkL21vLHN0PWF2KGlkLHVpLnJl',
'cFdoKSxjb3Zlcj1hdmc+MD9zdC9hdmc6bnVsbDtyZXR1cm57aSwuLi5hLG5ldDphLmlzcy1hLnJldCxhdmcsc3QsY292ZXIsZmxhZzphdmc8PTA/Jyc6c3Q8',
'PTA/J9in2LfZhNioINmB2YjYsdmL2KcnOmNvdmVyPExFQUQ/J9in2LfZhNioINmC2LHZitio2YvYpyc6Jyd9fSkuc29ydCgoYSxiKT0+Yi5uZXQtYS5uZXR8',
'fGIueXRkLWEueXRkKTsKfQpWSUVXUy5yZXA9KCk9PnsKICBjb25zdCBSPXJlcG9ydCgpLHN1bT1rPT5SLnJlZHVjZSgocyxyKT0+cytyW2tdLDApLHJlPVIu',
'ZmlsdGVyKHI9PnIuZmxhZykubGVuZ3RoLHBnPXBhZ2VyKFIubGVuZ3RoLDMwKTsKICByZXR1cm4gYDxkaXYgY2xhc3M9ImNhcmQgZ3JpZCI+PGRpdiBjbGFz',
'cz0icm93Ij48bGFiZWw+2KfZhNi02YfYsTxpbnB1dCB0eXBlPSJtb250aCIgaWQ9Im1vbnRoIiB2YWx1ZT0iJHtlc2ModWkubW9udGgpfSI+PC9sYWJlbD48',
'bGFiZWw+2KfZhNmF2K7YstmGJHt3aFNlbCgncmVwV2gnLHVpLnJlcFdoLHRydWUpfTwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY3N2',
'UmVwIj7Yqti12K/ZitixINin2YTYqtmC2LHZitixPC9idXR0b24+PC9kaXY+PC9kaXY+CiAgPGRpdiBjbGFzcz0iZ3JpZCBnNCI+JHtbWyfYpdis2YXYp9mE',
'2Yog2KfZhNi12LHZgScsc3VtKCdpc3MnKV0sWyfZhdix2KrYrNi52KfYqiDYtdin2YTYrdipJyxzdW0oJ3JldCcpXSxbJ9i12KfZgdmKINmF2YbYsCDYqNiv',
'2KfZitipINin2YTYs9mG2KknLHN1bSgneXRkJyldLFsn2KPYtdmG2KfZgSDYqtit2KrYp9isINi32YTYqCcscmVdXS5tYXAoKFtsLHZdKT0+YDxkaXYgY2xh',
'c3M9ImNhcmQga3BpIj48c3Bhbj4ke2x9PC9zcGFuPjxiPiR7Zm10KHYpfTwvYj48L2Rpdj5gKS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJk',
'Ij4ke3RhYmxlKFsn2KfZhNmD2YjYrycsJ9in2YTZiNi12YEnLCfYtdix2YEg2KfZhNi02YfYsScsJ9mF2LHYqtis2LknLCfYtdin2YHZiicsJ9mF2YbYsCDY',
'qNiv2KfZitipINin2YTYs9mG2KknLCfYp9mE2YXYqtmI2LPYtyDYp9mE2LTZh9ix2YonLCfYp9mE2LHYtdmK2K8nLCfYtNmH2YjYsSDYp9mE2KrYuti32YrY',
'qScsJ9iq2YbYqNmK2Ycg2KfZhNi32YTYqCddLFIuc2xpY2UodWkucGFnZSozMCx1aS5wYWdlKjMwKzMwKS5tYXAocj0+YDx0cj48dGQ+JHtpdGVtTGluayhy',
'LmkuaWQpfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKHIuaS5uYW1lKX08L2JkaT48L3RkPjx0ZD4ke2ZtdChyLmlzcyl9PC90ZD48dGQ+JHtm',
'bXQoci5yZXQpfTwvdGQ+PHRkPjxiPiR7Zm10KHIubmV0KX08L2I+PC90ZD48dGQ+JHtmbXQoci55dGQpfTwvdGQ+PHRkPiR7Zm10KHIuYXZnKX08L3RkPjx0',
'ZD4ke2ZtdChyLnN0KX08L3RkPjx0ZD4ke3IuY292ZXI9PW51bGw/J+KAlCc6Zm10KE1hdGgucm91bmQoci5jb3ZlcioxMCkvMTApfTwvdGQ+PHRkPiR7ci5m',
'bGFnP2A8c3BhbiBjbGFzcz0icGlsbCBsb3ciPiR7ci5mbGFnfTwvc3Bhbj5gOicnfTwvdGQ+PC90cj5gKS5qb2luKCcnKSwn2YTYpyDZitmI2KzYryDYtdix',
'2YEg2KPZiCDYp9ix2KrYrNin2Lkg2YHZiiDZh9iw2Ycg2KfZhNmB2KrYsdipJyl9JHtwZ308cCBjbGFzcz0ibXV0Ij7Ytdin2YHZiiDYp9mE2KfYs9iq2YfZ',
'hNin2YMgPSDYp9mE2LXYsdmBIOKIkiDYp9mE2YXYsdiq2KzYuSDYp9mE2LXYp9mE2K0uIMKr2KfYt9mE2Kgg2YLYsdmK2KjZi9inwrsg2LnZhtiv2YXYpyDY',
'qti62LfZiiDYp9mE2YPZhdmK2Kkg2KPZgtmEINmF2YYgJHtMRUFEfSDYtNmH2LEgKNmF2K/YqSDYp9mE2KrZiNix2YrYryDYp9mE2YXZgdiq2LHYttipINmB',
'2Yog2KfZhNi02YrYqikuPC9wPjwvZGl2PmA7Cn07ClZJRVdTLnRvb2xzPSgpPT5gPGRpdiBjbGFzcz0iY2FyZCBncmlkIj48aDI+2KrYs9mE2YrZhSDYudmH',
'2K/YqTwvaDI+PGZvcm0gaWQ9InRvb2xGb3JtIiBjbGFzcz0iZm9ybSI+JHtmaWVsZCgnY29kZScsJ9mD2YjYryDYp9mE2KPYr9in2KknLHVpLnRwcmU/LmNv',
'ZGV8fCcnLCd0ZXh0JywnbGlzdD0idGNvZGVzIicpfSR7dGNEYXRhbGlzdCgpfSR7ZmllbGQoJ25hbWUnLCfYp9mE2KPYr9in2KkgLyDYp9mE2KzZh9in2LIn',
'LHVpLnRwcmU/Lm5hbWV8fCcnLCd0ZXh0JywncmVxdWlyZWQnKX0ke2ZpZWxkKCdzZXJpYWwnLCfYp9mE2LHZgtmFINin2YTYqtiz2YTYs9mE2YonLCcnKX0k',
'e3BlcnNvbignd2hvJywn2KfZhNmF2LPYqtmE2YUnLCdFbGVjdHJpY2FsIFRlYW0nKX08bGFiZWw+2KfZhNmF2K7YstmGJHt3aFNlbCgnd2gnLCdBQkVTTycp',
'fTwvbGFiZWw+JHtmaWVsZCgnZGF0ZScsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScsdG9kYXkoKSwnZGF0ZScsJ3JlcXVpcmVkJyl9JHtmaWVsZCgnZHVlJywn',
'2YXZiNi52K8g2KfZhNil2LHYrNin2Lkg2KfZhNmF2KrZiNmC2LknLCcnLCdkYXRlJyl9JHtmaWVsZCgncmVmJywn2LHZgtmFINin2YTYpdiw2YYnLCcnKX08',
'YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7Yqtiz2KzZitmEINin2YTYudmH2K/YqTwvYnV0dG9uPjwvZm9ybT48L2Rpdj4KPGRpdiBjbGFzcz0iY2FyZCI+JHt0',
'YWJsZShbJ9in2YTYo9iv2KfYqScsJ9in2YTYs9mK2LHZitin2YQnLCfYp9mE2YXYs9iq2YTZhScsJ9in2YTZhdiu2LLZhicsJ9iq2KfYsdmK2K4g2KfZhNi1',
'2LHZgScsJ9in2YTZhdiv2Kkg2KjYp9mE2KPZitin2YUnLCfYp9mE2K3Yp9mE2KknLCcnXSxbLi4uZXh0cmEudG9vbHNdLnNvcnQoKGEsYik9PmIuZGF0ZS5s',
'b2NhbGVDb21wYXJlKGEuZGF0ZSkpLm1hcCh0PT57Y29uc3QgZGF5cz1NYXRoLnJvdW5kKChuZXcgRGF0ZSh0LmJhY2t8fHRvZGF5KCkpLW5ldyBEYXRlKHQu',
'ZGF0ZSkpLzg2NGU1KSxsYXRlPSF0LmJhY2smJnQuZHVlJiZ0LmR1ZTx0b2RheSgpO3JldHVybiBgPHRyPjx0ZD48YmRpPiR7ZXNjKHQubmFtZSl9PC9iZGk+',
'IDxzcGFuIGNsYXNzPSJtdXQiPiR7ZXNjKHQuY29kZSl9PC9zcGFuPjwvdGQ+PHRkPiR7ZXNjKHQuc2VyaWFsKX08L3RkPjx0ZD4ke2VzYyh0Lndobyl9PC90',
'ZD48dGQ+JHtlc2ModC53aCl9PC90ZD48dGQ+JHtlc2ModC5kYXRlKX08L3RkPjx0ZD4ke2RheXN9PC90ZD48dGQ+PHNwYW4gY2xhc3M9InBpbGwgJHt0LmJh',
'Y2s/J29rJzpsYXRlPydsb3cnOid3YXJuJ30iPiR7dC5iYWNrPyfYsdis2LnYqiAnK2VzYyh0LmJhY2spOmxhdGU/J9mF2KrYo9iu2LHYqSc6J9mB2Yog2KfZ',
'hNi52YfYr9ipJ308L3NwYW4+PC90ZD48dGQ+JHt0LmJhY2s/Jyc6YDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1iYWNrPSIke2VzYyh0LmlkKX0iPtin2LPY',
'qtmE2KfZhTwvYnV0dG9uPmB9PC90ZD48L3RyPmB9KS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDYudmH2K8g2YXYs9is2YTYqSDYqNi52K8nKX08L2Rpdj5g',
'OwoKLyogLS0tLS0tLS0tLSB0b29scyBjYXRhbG9nICjYrNix2K8g2KfZhNi52K/YqSkgLS0tLS0tLS0tLSAqLwpjb25zdCB0Y05vPSgpPT4nVC0nK1N0cmlu',
'ZyhNYXRoLm1heCgwLC4uLmV4dHJhLnRjYXQubWFwKHU9PnBhcnNlSW50KFN0cmluZyh1Lm5vKS5yZXBsYWNlKC9cRC9nLCcnKSl8fDApKSsxKS5wYWRTdGFy',
'dCg0LCcwJyk7CmNvbnN0IHRjUGF5PXU9PidCRU5CQU58VE9PTHwnK3Uubm87CmNvbnN0IHRjT3V0PXU9PmV4dHJhLnRvb2xzLmZpbmQodD0+dC5jb2RlPT09',
'dS5ubyYmIXQuYmFjayk7CmNvbnN0IHRjVW5pdHM9KCk9PmV4dHJhLnRjYXQuc2xpY2UoKS5zb3J0KChhLGIpPT5TdHJpbmcoYS5pdGVtKS5sb2NhbGVDb21w',
'YXJlKFN0cmluZyhiLml0ZW0pLCdhcicpfHxTdHJpbmcoYS5ubykubG9jYWxlQ29tcGFyZShTdHJpbmcoYi5ubykpKTsKY29uc3QgdGNNYXRjaD0odSxxKT0+',
'IXF8fFt1Lm5vLHUuaXRlbSx1Lm1vZGVsLHUubG9jLHUuY29udGVudHMsdS5ub3Rlcyx1LmNvbmRdLmpvaW4oJyAnKS50b0xvd2VyQ2FzZSgpLmluY2x1ZGVz',
'KFN0cmluZyhxKS50b0xvd2VyQ2FzZSgpKTsKY29uc3QgdGNQaWVjZXM9dT0+KG51bSh1LnBpZWNlcyl8fDEpKihudW0odS5xdHkpfHwxKTsKZnVuY3Rpb24g',
'dGNUYWJsZSgpewogIGNvbnN0IGFsbD10Y1VuaXRzKCksTD1hbGwuZmlsdGVyKHU9PnRjTWF0Y2godSx1aS50cSkpLHBnPXBhZ2VyKEwubGVuZ3RoLDMwKTsK',
'ICBjb25zdCBUPXtpdGVtczpuZXcgU2V0KEwubWFwKHU9PnUuaXRlbSkpLnNpemUsdW5pdHM6TC5sZW5ndGgscGllY2VzOkwucmVkdWNlKChzLHUpPT5zK3Rj',
'UGllY2VzKHUpLDApLG91dDpMLmZpbHRlcih0Y091dCkubGVuZ3RofTsKICBsZXQgbGFzdD1udWxsOwogIGNvbnN0IGJvZHk9TC5zbGljZSh1aS5wYWdlKjMw',
'LHVpLnBhZ2UqMzArMzApLm1hcCh1PT57CiAgICBsZXQgaD0nJztpZih1Lml0ZW0hPT1sYXN0KXtsYXN0PXUuaXRlbTtjb25zdCBnPWFsbC5maWx0ZXIoeD0+',
'eC5pdGVtPT09dS5pdGVtKTtoPWA8dHIgY2xhc3M9ImdycCI+PHRkIGNvbHNwYW49IjciPjxiPjxiZGk+JHtlc2ModS5pdGVtKX08L2JkaT48L2I+IDxzcGFu',
'IGNsYXNzPSJtdXQiPsK3ICR7Zy5sZW5ndGh9INi32YLZhSAvINmI2K3Yr9ipIMK3ICR7Zy5yZWR1Y2UoKHMseCk9PnMrdGNQaWVjZXMoeCksMCl9INmC2LfY',
'udipPC9zcGFuPjwvdGQ+PC90cj5gfQogICAgY29uc3Qgbz10Y091dCh1KTsKICAgIHJldHVybiBoK2A8dHI+PHRkIGRpcj0ibHRyIj48YnV0dG9uIGNsYXNz',
'PSJidG4iIGRhdGEtdGN2aWV3PSIke2VzYyh1LmlkKX0iPiR7ZXNjKHUubm8pfTwvYnV0dG9uPjwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKHUu',
'bW9kZWx8fCfigJQnKX08L2JkaT48L3RkPjx0ZD4ke2VzYyh1LnBpZWNlcyl9PC90ZD48dGQ+JHtlc2ModS5xdHkpfTwvdGQ+PHRkPjxiZGk+JHtlc2ModS5s',
'b2MpfTwvYmRpPjwvdGQ+PHRkPiR7ZXNjKHUuY29uZCl9PC90ZD48dGQ+PHNwYW4gY2xhc3M9InBpbGwgJHtvPyd3YXJuJzonb2snfSI+JHtvPyfZhdi5ICcr',
'ZXNjKG8ud2hvKTon2YXYqtin2K0nfTwvc3Bhbj48L3RkPjwvdHI+YH0pLmpvaW4oJycpOwogIHJldHVybiBgPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFy',
'Z2luLWJvdHRvbTo4cHgiPjxzcGFuIGNsYXNzPSJwaWxsIj4ke1QuaXRlbXN9INi12YbZgTwvc3Bhbj48c3BhbiBjbGFzcz0icGlsbCI+JHtULnVuaXRzfSDY',
't9mC2YUgLyDZiNit2K/YqTwvc3Bhbj48c3BhbiBjbGFzcz0icGlsbCI+JHtULnBpZWNlc30g2YLYt9i52Kk8L3NwYW4+PHNwYW4gY2xhc3M9InBpbGwgd2Fy',
'biI+JHtULm91dH0g2YHZiiDYp9mE2LnZh9iv2Kk8L3NwYW4+PC9kaXY+YCt0YWJsZShbJ9in2YTZg9mI2K8nLCfYp9mE2LfZgtmFIC8g2KfZhNmG2YjYuScs',
'J9i52K/YryDYp9mE2YLYt9i5Jywn2KfZhNi52K/YrycsJ9in2YTZhdmI2YLYuScsJ9in2YTYrdin2YTYqScsJ9in2YTYqtmI2YHYsSddLGJvZHksJ9mE2Kcg',
'2KrZiNis2K8g2LnYr9ipINio2LnYry4g2KfYs9iq2YjYsdiv2Yog2KfZhNmC2KfYptmF2Kkg2KPZiCDYo9i22YrZgdmKINi32YLZhScpK3BnOwp9ClZJRVdT',
'LnRjYXQ9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEwcHgiPjxsYWJlbCBzdHlsZT0iZmxl',
'eDoyIDEgMjIwcHgiPtio2K3YqyDYqNin2YTZg9mI2K8g2KPZiCDYp9mE2LXZhtmBINij2Ygg2KfZhNmG2YjYuSDYo9mIINin2YTZhdmI2YLYuTxpbnB1dCBp',
'ZD0idHEiIHZhbHVlPSIke2VzYyh1aS50cSl9Ij48L2xhYmVsPjxsYWJlbCBjbGFzcz0iYnRuIHByaSIgc3R5bGU9ImZsZXg6MCAwIGF1dG87Zm9udC1zaXpl',
'OjE0cHg7Y29sb3I6dmFyKC0tYWNjZmcpIj7wn5O3INi12YjZkdixIFFSPGlucHV0IGlkPSJzaG90IiB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGNh',
'cHR1cmU9ImVudmlyb25tZW50IiBoaWRkZW4+PC9sYWJlbD48L2Rpdj4KPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij48YnV0',
'dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idGNpbXAiPtin2LPYqtmK2LHYp9ivINmC2KfYptmF2Kk8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4i',
'IGRhdGEtYWN0PSJ0Y25ldyI+KyDYt9mC2YUgLyDZgti32LnYqTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRjY3N2Ij7Yqti12K/Z',
'itixIENTVjwvYnV0dG9uPiR7d2luZG93LmNsYXVkZT8nJzonPGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGNscHJpbnQiPti32KjYp9i52Kkg2YXZ',
'hNi12YLYp9iqIFFSPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGNjcHJpbnQiPti32KjYp9i52Kkg2YjYsdmC2Kkg2KfZhNis2LHY',
'rzwvYnV0dG9uPid9PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGNsd29yZCI+2YXZhNi12YLYp9iqIFFSIChXb3JkKTwvYnV0dG9uPjxidXR0b24g',
'Y2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRjY3dvcmQiPtmI2LHZgtipINin2YTYrNix2K8gKFdvcmQpPC9idXR0b24+PC9kaXY+PGRpdiBpZD0ibGlzdCI+JHt0',
'Y1RhYmxlKCl9PC9kaXY+PC9kaXY+YDsKY29uc3QgdGNEYXRhbGlzdD0oKT0+YDxkYXRhbGlzdCBpZD0idGNvZGVzIj4ke2V4dHJhLnRjYXQubWFwKHU9PmA8',
'b3B0aW9uIHZhbHVlPSIke2VzYyh1Lm5vKX0iPiR7ZXNjKHUuaXRlbSsnICcrdS5tb2RlbCl9PC9vcHRpb24+YCkuam9pbignJyl9PC9kYXRhbGlzdD5gOwpm',
'dW5jdGlvbiB0Y1ZpZXcoaWQpewogIGNvbnN0IHU9ZXh0cmEudGNhdC5maW5kKHg9PnguaWQ9PT1pZCk7aWYoIXUpcmV0dXJuO2NvbnN0IG89dGNPdXQodSk7',
'CiAgJCgnI2RsZycpLmNsYXNzTmFtZT0nJzsKICAkKCcjZGxnJykuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRlbnQ6',
'c3BhY2UtYmV0d2VlbiI+PGgyIGRpcj0ibHRyIj4ke2VzYyh1Lm5vKX08L2gyPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7Ypdi62YTY',
'p9mCPC9idXR0b24+PC9kaXY+PGRpdiBzdHlsZT0idGV4dC1hbGlnbjpjZW50ZXIiIGlkPSJ0Y1FyIj48L2Rpdj4KPHA+PGI+PGJkaT4ke2VzYyh1Lml0ZW0p',
'fTwvYmRpPjwvYj48YnI+PGJkaT4ke2VzYyh1Lm1vZGVsKX08L2JkaT48L3A+PHVsIGNsYXNzPSJsaXN0Ij48bGk+PHNwYW4+2LnYr9ivINin2YTZgti32Lkg',
'2YHZiiDYp9mE2LfZgtmFPC9zcGFuPjxiPiR7ZXNjKHUucGllY2VzKX08L2I+PC9saT48bGk+PHNwYW4+2LnYr9ivINin2YTYo9i32YLZhSDYp9mE2YXYqti3',
'2KfYqNmC2Kk8L3NwYW4+PGI+JHtlc2ModS5xdHkpfTwvYj48L2xpPjxsaT48c3Bhbj7Yp9mE2YXZiNmC2Lk8L3NwYW4+PGI+PGJkaT4ke2VzYyh1LmxvY3x8',
'J+KAlCcpfTwvYmRpPjwvYj48L2xpPjxsaT48c3Bhbj7Yp9mE2K3Yp9mE2Kk8L3NwYW4+PGI+JHtlc2ModS5jb25kKX08L2I+PC9saT48bGk+PHNwYW4+2KfZ',
'hNiq2YjZgdixPC9zcGFuPjxiPiR7bz8n2YXYuSAnK2VzYyhvLndobykrJyDZhdmG2LAgJytlc2Moby5kYXRlKTon2YXYqtin2K0nfTwvYj48L2xpPjwvdWw+',
'CiR7dS5jb250ZW50cz9gPHA+PGI+2YXYrdiq2YjZitin2Kog2KfZhNi32YLZhTo8L2I+PGJyPjxiZGkgc3R5bGU9IndoaXRlLXNwYWNlOnByZS13cmFwIj4k',
'e2VzYyh1LmNvbnRlbnRzKX08L2JkaT48L3A+YDonJ30ke3Uubm90ZXM/YDxwIGNsYXNzPSJtdXQiPjxiZGk+JHtlc2ModS5ub3Rlcyl9PC9iZGk+PC9wPmA6',
'Jyd9CjxkaXYgY2xhc3M9InJvdyI+JHtvPycnOmA8YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLXRjcGFzcz0iJHtlc2MoaWQpfSI+2KrYs9mE2YrZhSDY',
'udmH2K/YqTwvYnV0dG9uPmB9PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXRjZWRpdD0iJHtlc2MoaWQpfSI+2KrYudiv2YrZhDwvYnV0dG9uPjxidXR0b24g',
'Y2xhc3M9ImJ0biIgZGF0YS10Y3BuZz0iJHtlc2MoaWQpfSI+2K3Zgdi4INi12YjYsdipIFFSPC9idXR0b24+JHt3aW5kb3cuY2xhdWRlPycnOmA8YnV0dG9u',
'IGNsYXNzPSJidG4iIGRhdGEtdGNwcm49IiR7ZXNjKGlkKX0iPti32KjYp9i52Kkg2KfZhNmF2YTYtdmCPC9idXR0b24+YH08YnV0dG9uIGNsYXNzPSJidG4g',
'YmFkIiBkYXRhLXRjZGVsPSIke2VzYyhpZCl9Ij7Yrdiw2YE8L2J1dHRvbj48L2Rpdj5gOwogICQoJyN0Y1FyJykuYXBwZW5kKHFyQ2FudmFzKHRjUGF5KHUp',
'LDIyMCkpOwogIGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFsKCk7Cn0KZnVuY3Rpb24gdGNFZGl0KGlkKXsKICBjb25zdCB1PWlkP2V4',
'dHJhLnRjYXQuZmluZCh4PT54LmlkPT09aWQpOm51bGwsZD11fHx7aXRlbTonJyxtb2RlbDonJyxwaWVjZXM6MSxxdHk6MSxsb2M6JycsY29uZDpDT05EU1sw',
'XSxjb250ZW50czonJyxub3RlczonJ307CiAgY29uc3QgY29uZHM9Q09ORFMuaW5jbHVkZXMoZC5jb25kKT9DT05EUzpbZC5jb25kLC4uLkNPTkRTXTsKICAk',
'KCcjZGxnJykuY2xhc3NOYW1lPScnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxoMj4ke3U/J9iq2LnYr9mK2YQgJytlc2ModS5ubyk6J9i32YLZhSAvINmC',
'2LfYudipINis2K/Zitiv2KknfTwvaDI+PGZvcm0gaWQ9InRjRm9ybSIgZGF0YS1pZD0iJHt1P2VzYyh1LmlkKTonJ30iIGNsYXNzPSJmb3JtIj4ke2ZpZWxk',
'KCdpdGVtJywn2KfZhNi12YbZgSAo2YXYq9in2YQ6INmF2YHYp9iq2YrYrSDYqNmE2K/ZiiknLGQuaXRlbSwndGV4dCcsJ3JlcXVpcmVkIGxpc3Q9InRjaXRl',
'bXMiIG1heGxlbmd0aD0iMTIwIicpfTxkYXRhbGlzdCBpZD0idGNpdGVtcyI+JHtbLi4ubmV3IFNldChleHRyYS50Y2F0Lm1hcCh4PT54Lml0ZW0pKV0ubWFw',
'KHg9PmA8b3B0aW9uIHZhbHVlPSIke2VzYyh4KX0iPmApLmpvaW4oJycpfTwvZGF0YWxpc3Q+JHtmaWVsZCgnbW9kZWwnLCfYp9mE2YbZiNi5IC8g2KfZhNmF',
'2YjYr9mK2YQgLyDYsdmC2YUg2KfZhNi32YLZhScsZC5tb2RlbCwndGV4dCcsJ21heGxlbmd0aD0iMTIwIicpfSR7ZmllbGQoJ3BpZWNlcycsJ9i52K/YryDY',
'p9mE2YLYt9i5INmB2Yog2KfZhNi32YLZhScsZC5waWVjZXMsJ251bWJlcicsJ21pbj0iMSIgcmVxdWlyZWQnKX0ke2ZpZWxkKCdxdHknLCfYudiv2K8g2KfZ',
'hNij2LfZgtmFINin2YTZhdiq2LfYp9io2YLYqScsZC5xdHksJ251bWJlcicsJ21pbj0iMSIgcmVxdWlyZWQnKX0ke2ZpZWxkKCdsb2MnLCfYp9mE2YXZiNmC',
'2LknLGQubG9jLCd0ZXh0JywnbWF4bGVuZ3RoPSIxMjAiJyl9PGxhYmVsPtin2YTYrdin2YTYqTxzZWxlY3QgbmFtZT0iY29uZCI+JHtjb25kcy5tYXAoYz0+',
'YDxvcHRpb24gJHtjPT09ZC5jb25kPydzZWxlY3RlZCc6Jyd9PiR7ZXNjKGMpfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PGxhYmVs',
'IHN0eWxlPSJncmlkLWNvbHVtbjoxLy0xIj7Zhdit2KrZiNmK2KfYqiDYp9mE2LfZgtmFICjYp9mE2YXZgtin2LPYp9iqINij2Ygg2KfZhNio2YbZiNivKTx0',
'ZXh0YXJlYSBuYW1lPSJjb250ZW50cyIgcm93cz0iMyIgbWF4bGVuZ3RoPSIxNTAwIj4ke2VzYyhkLmNvbnRlbnRzKX08L3RleHRhcmVhPjwvbGFiZWw+JHtm',
'aWVsZCgnbm90ZXMnLCfZhdmE2KfYrdi42KfYqicsZC5ub3RlcywndGV4dCcsJ21heGxlbmd0aD0iMzAwIicpfTxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imdy',
'aWQtY29sdW1uOjEvLTEiPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtit2YHYuDwvYnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBk',
'YXRhLWFjdD0iY2xvc2UiPtil2YTYutin2KE8L2J1dHRvbj48L2Rpdj48L2Zvcm0+YDsKICBpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dNb2Rh',
'bCgpOwp9CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZT0+e2NvbnN0IGY9ZS50YXJnZXQ7aWYoZi5pZCE9PSd0Y0Zvcm0nKXJl',
'dHVybjtlLnByZXZlbnREZWZhdWx0KCk7Y29uc3QgYnRuPWYucXVlcnlTZWxlY3RvcignYnV0dG9uLnByaScpO2lmKGJ0bi5kaXNhYmxlZClyZXR1cm47CiAg',
'Y29uc3Qgdj1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGYpKSxvbGQ9Zi5kYXRhc2V0LmlkP2V4dHJhLnRjYXQuZmluZCh4PT54LmlkPT09Zi5k',
'YXRhc2V0LmlkKTpudWxsOwogIGNvbnN0IGRvYz17bm86b2xkPy5ub3x8dGNObygpLGl0ZW06di5pdGVtLnRyaW0oKSxtb2RlbDp2Lm1vZGVsLnRyaW0oKSxw',
'aWVjZXM6TWF0aC5tYXgoMSxudW0odi5waWVjZXMpfHwxKSxxdHk6TWF0aC5tYXgoMSxudW0odi5xdHkpfHwxKSxsb2M6di5sb2MudHJpbSgpLGNvbmQ6di5j',
'b25kLGNvbnRlbnRzOnYuY29udGVudHMudHJpbSgpLG5vdGVzOnYubm90ZXMudHJpbSgpfTsKICBpZighZG9jLml0ZW0pcmV0dXJuIHRvYXN0KCfYp9mD2KrY',
'qNmKINin2LPZhSDYp9mE2LXZhtmBJyk7YnRuLmRpc2FibGVkPXRydWU7CiAgaWYoYXdhaXQgd3JpdGUoJ3RjYXQnLG9sZD8uaWR8fHVpZCgndGMnKSxkb2Mp',
'KXskKCcjZGxnJykuY2xvc2UoKTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYp9mE2K3Zgdi4ICcrZG9jLm5vKX1lbHNlIGJ0bi5kaXNhYmxlZD1mYWxzZX0pOwov',
'KiAtLS0tIGltcG9ydCAtLS0tICovCmNvbnN0IFRDSD17aXRlbTpbJ9in2YTYtdmG2YEnLCfYp9mE2KPYr9in2KknLCfYp9mE2KfYs9mFJywn2KfZhNmI2LXZ',
'gScsJ9in2LPZhSDYp9mE2LXZhtmBJywnaXRlbScsJ25hbWUnLCd0b29sJywnZGVzY3JpcHRpb24nXSxtb2RlbDpbJ9in2YTZhtmI2LknLCfYp9mE2YXZiNiv',
'2YrZhCcsJ9in2YTYt9mC2YUnLCfYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK2YQnLCdtb2RlbCcsJ3R5cGUnLCdzZXQnXSxwaWVjZXM6WyfYudiv2K8g2KfZ',
'hNmC2LfYuScsJ9in2YTZgti32LknLCfYudiv2K8g2KfZhNmF2YHYp9iq2YrYrScsJ3BpZWNlcycsJ3BhcnRzJ10scXR5Olsn2KfZhNi52K/YrycsJ9in2YTZ',
'g9mF2YrYqScsJ9i52K/YryDYp9mE2KPYt9mC2YUnLCdxdHknLCdxdWFudGl0eScsJ2NvdW50J10sbG9jOlsn2KfZhNmF2YjZgti5Jywn2KfZhNmF2YPYp9mG',
'Jywn2YXZg9in2YYg2KfZhNiq2K7YstmK2YYnLCdsb2MnLCdsb2NhdGlvbiddLGNvbmQ6WyfYp9mE2K3Yp9mE2KknLCdjb25kJywnY29uZGl0aW9uJ10sY29u',
'dGVudHM6WyfYp9mE2YXYrdiq2YjZitin2KonLCfYp9mE2YXZgtin2LPYp9iqJywn2KfZhNiq2YHYp9i12YrZhCcsJ2NvbnRlbnRzJywnc2l6ZXMnLCdkZXRh',
'aWxzJ10sbm90ZXM6WyfZhdmE2KfYrdi42KfYqicsJ25vdGVzJywncmVtYXJrcyddLG5vOlsn2KfZhNmD2YjYrycsJ9mD2YjYryDYp9mE2KPYr9in2KknLCdj',
'b2RlJywnbm8nLCdpZCddfTsKY29uc3QgVENPUkQ9WydpdGVtJywnbW9kZWwnLCdwaWVjZXMnLCdxdHknLCdsb2MnLCdjb25kJywnY29udGVudHMnLCdub3Rl',
'cyddOwpmdW5jdGlvbiBwYXJzZVJvd3ModGV4dCl7CiAgdGV4dD1TdHJpbmcodGV4dCkucmVwbGFjZSgvXlx1RkVGRi8sJycpO2NvbnN0IGZpcnN0PXRleHQu',
'c3BsaXQoL1xyP1xuLyw2KS5zb3J0KChhLGMpPT5jLnNwbGl0KCdcdCcpLmxlbmd0aC1hLnNwbGl0KCdcdCcpLmxlbmd0aClbMF0sY250PWM9PmZpcnN0LnNw',
'bGl0KGMpLmxlbmd0aC0xLGRlbD1jbnQoJ1x0Jyk+PTE/J1x0JzpjbnQoJzsnKT5jbnQoJywnKT8nOyc6JywnOwogIGNvbnN0IHJvd3M9W107bGV0IHI9W10s',
'Zj0nJyxxPWZhbHNlOwogIGZvcihsZXQgaT0wO2k8dGV4dC5sZW5ndGg7aSsrKXtjb25zdCBjPXRleHRbaV07CiAgICBpZihxKXtpZihjPT09JyInKXtpZih0',
'ZXh0W2krMV09PT0nIicpe2YrPSciJztpKyt9ZWxzZSBxPWZhbHNlfWVsc2UgZis9Y30KICAgIGVsc2UgaWYoYz09PSciJyYmZj09PScnKXE9dHJ1ZTsKICAg',
'IGVsc2UgaWYoYz09PWRlbCl7ci5wdXNoKGYpO2Y9Jyd9CiAgICBlbHNlIGlmKGM9PT0nXG4nfHxjPT09J1xyJyl7aWYoYz09PSdccicmJnRleHRbaSsxXT09',
'PSdcbicpaSsrO3IucHVzaChmKTtmPScnO2lmKHIuc29tZSh4PT54LnRyaW0oKSkpcm93cy5wdXNoKHIpO3I9W119CiAgICBlbHNlIGYrPWN9CiAgci5wdXNo',
'KGYpO2lmKHIuc29tZSh4PT54LnRyaW0oKSkpcm93cy5wdXNoKHIpO3JldHVybiByb3dzfQpsZXQgdGNJbXA9bnVsbCx0Y1Jvd3M9bnVsbDsKZnVuY3Rpb24g',
'dGNCdWlsZCh0ZXh0LHNwbGl0KXsKICBjb25zdCByb3dzPXRjUm93cyYmdGV4dD09PXRjVHN2KHRjUm93cyk/dGNSb3dzLm1hcChyPT5yLnNsaWNlKCkpOnBh',
'cnNlUm93cyh0ZXh0KTtpZighcm93cy5sZW5ndGgpcmV0dXJue3VuaXRzOltdLHNraXBwZWQ6MCxkdXA6MH07CiAgY29uc3Qgbm9ybT1zPT5TdHJpbmcocyku',
'dHJpbSgpLnRvTG93ZXJDYXNlKCkucmVwbGFjZSgvXHMrL2csJyAnKTsKICBjb25zdCBoaT1yb3dzLnNsaWNlKDAsMTApLmZpbmRJbmRleChyPT5yLnNvbWUo',
'Yz0+VENILml0ZW0uc29tZShhPT5ub3JtKGEpPT09bm9ybShjKSkpKTtpZihoaT4wKXJvd3Muc3BsaWNlKDAsaGkpOwogIGNvbnN0IGhlYWRzPXJvd3NbMF0u',
'bWFwKG5vcm0pLGNvbD17fTsKICBmb3IoY29uc3QgayBvZiBPYmplY3Qua2V5cyhUQ0gpKXtjb25zdCBpPWhlYWRzLmZpbmRJbmRleChoPT5UQ0hba10uc29t',
'ZShhPT5ub3JtKGEpPT09aCkpO2lmKGk+PTApY29sW2tdPWl9CiAgbGV0IGRhdGE9cm93cy5zbGljZSgxKTtpZihjb2wuaXRlbT09PXVuZGVmaW5lZCl7VENP',
'UkQuZm9yRWFjaCgoayxpKT0+Y29sW2tdPWkpO2RhdGE9cm93c30KICBjb25zdCBnPShyLGspPT5jb2xba109PT11bmRlZmluZWQ/Jyc6U3RyaW5nKHJbY29s',
'W2tdXT8/JycpLnRyaW0oKTsKICBjb25zdCBoYXZlPW5ldyBTZXQoZXh0cmEudGNhdC5tYXAodT0+dS5uby50b0xvd2VyQ2FzZSgpKSksdXNlZD1uZXcgU2V0',
'KGhhdmUpO2xldCBuPU1hdGgubWF4KDAsLi4uZXh0cmEudGNhdC5tYXAodT0+cGFyc2VJbnQoU3RyaW5nKHUubm8pLnJlcGxhY2UoL1xEL2csJycpKXx8MCkp',
'OwogIGNvbnN0IG5leHRObz0oKT0+e2xldCBjO2Rve24rKztjPSdULScrU3RyaW5nKG4pLnBhZFN0YXJ0KDQsJzAnKX13aGlsZSh1c2VkLmhhcyhjLnRvTG93',
'ZXJDYXNlKCkpKTt1c2VkLmFkZChjLnRvTG93ZXJDYXNlKCkpO3JldHVybiBjfTsKICBjb25zdCB1bml0cz1bXTtsZXQgc2tpcHBlZD0wLGR1cD0wOwogIGZv',
'cihjb25zdCByIG9mIGRhdGEpe2NvbnN0IGl0ZW09ZyhyLCdpdGVtJyk7aWYoIWl0ZW0pe3NraXBwZWQrKztjb250aW51ZX0KICAgIGNvbnN0IGJhc2U9e2l0',
'ZW06aXRlbS5zbGljZSgwLDEyMCksbW9kZWw6ZyhyLCdtb2RlbCcpLnNsaWNlKDAsMTIwKSxwaWVjZXM6TWF0aC5tYXgoMSxudW0oZyhyLCdwaWVjZXMnKSl8',
'fDEpLGxvYzpnKHIsJ2xvYycpLnNsaWNlKDAsMTIwKSxjb25kOmcociwnY29uZCcpfHxDT05EU1swXSxjb250ZW50czpnKHIsJ2NvbnRlbnRzJykuc2xpY2Uo',
'MCwxNTAwKSxub3RlczpnKHIsJ25vdGVzJykuc2xpY2UoMCwzMDApfTsKICAgIGNvbnN0IHF0eT1NYXRoLm1heCgxLE1hdGgucm91bmQobnVtKGcociwncXR5',
'JykpfHwxKSksZ2l2ZW49ZyhyLCdubycpOwogICAgaWYoZ2l2ZW4mJmhhdmUuaGFzKGdpdmVuLnRvTG93ZXJDYXNlKCkpKXtkdXArKztjb250aW51ZX0KICAg',
'IGNvbnN0IGs9c3BsaXQmJnF0eT4xP3F0eToxOwogICAgZm9yKGxldCBpPTA7aTxrO2krKyl7bGV0IG5vO2lmKGdpdmVuJiZpPT09MCYmIXVzZWQuaGFzKGdp',
'dmVuLnRvTG93ZXJDYXNlKCkpKXtubz1naXZlbjt1c2VkLmFkZChnaXZlbi50b0xvd2VyQ2FzZSgpKX1lbHNlIG5vPW5leHRObygpO3VuaXRzLnB1c2goey4u',
'LmJhc2UscXR5OnNwbGl0PzE6cXR5LG5vLGlkOnVpZCgndGMnKX0pfX0KICByZXR1cm57dW5pdHMsc2tpcHBlZCxkdXB9fQpmdW5jdGlvbiB0Y0ltcERsZygp',
'ewogICQoJyNkbGcnKS5jbGFzc05hbWU9J3dpZGUnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29u',
'dGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+2KfYs9iq2YrYsdin2K8g2YLYp9im2YXYqSDYp9mE2LnYr9ipPC9oMj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEt',
'YWN0PSJjbG9zZSI+2KXYutmE2KfZgjwvYnV0dG9uPjwvZGl2Pgo8cCBjbGFzcz0ibXV0Ij7Yo9iz2YfZhCDYt9ix2YrZgtipOiDYp9mB2KrYrdmKINmC2KfY',
'ptmF2KrZgyDZgdmKIEV4Y2Vs2Iwg2K3Yr9mR2K/ZiiDYp9mE2KzYr9mI2YQg2YPZhNmHICjZhdi5INi12YEg2KfZhNi52YbYp9mI2YrZhikg2YjYp9i52YXZ',
'hNmK2Ycg2YbYs9iu2Iwg2YjYp9mE2LXZgtmK2Ycg2YHZiiDYp9mE2YXYsdio2Lkg2KrYrdiqLiDYo9mIINin2K7Yqtin2LHZiiDZhdmE2YEgQ1NWLiDYp9mE',
'2KPYudmF2K/YqSDYp9mE2YXYudix2YjZgdipOiA8Yj7Yp9mE2LXZhtmB2Iwg2KfZhNmG2YjYuSAvINin2YTZhdmI2K/ZitmE2Iwg2LnYr9ivINin2YTZgti3',
'2LnYjCDYp9mE2LnYr9iv2Iwg2KfZhNmF2YjZgti52Iwg2KfZhNit2KfZhNip2Iwg2KfZhNmF2K3YqtmI2YrYp9iq2Iwg2YXZhNin2K3YuNin2Ko8L2I+2Iwg',
'2YjYp9mE2YPZiNivINin2K7YqtmK2KfYsdmKLiDZg9mEINi12YEgPSDYt9mC2YUg2KPZiCDZiNit2K/YqSDZiNin2K3Yr9ipINio2YPZiNivIFFSINmI2KfY',
'rdivLiDYo9i32YLZhSDYqNmG2YHYsyDYp9mE2LXZhtmBINmI2YbZiNi5INmF2K7YqtmE2YEg2KrYqtmD2KrYqCDZgdmKINi12YHZiNmBINmF2YbZgdi12YTY',
'qSDZiNiq2KrYrNmF2Lkg2KrYrdiqINmG2YHYsyDYp9mE2LXZhtmBLjwvcD4KPGRpdiBjbGFzcz0icm93Ij48c3BhbiBpZD0idGNTaGVldEJveCI+PC9zcGFu',
'PjxsYWJlbCBjbGFzcz0iYnRuIiBzdHlsZT0iZmxleDowIDAgYXV0byI+2KfYrtiq2YrYp9ixINmF2YTZgSBFeGNlbCDYo9mIIENTVjxpbnB1dCBpZD0idGNG',
'aWxlIiB0eXBlPSJmaWxlIiBhY2NlcHQ9Ii54bHN4LC5jc3YsLnRzdiwudHh0LHRleHQvY3N2LHRleHQvcGxhaW4sYXBwbGljYXRpb24vdm5kLm9wZW54bWxm',
'b3JtYXRzLW9mZmljZWRvY3VtZW50LnNwcmVhZHNoZWV0bWwuc2hlZXQiIGhpZGRlbj48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRj',
'dG1wbCI+2KrYrdmF2YrZhCDZhtmF2YjYsNisINis2KfZh9iyPC9idXR0b24+PC9kaXY+CjxsYWJlbCBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPtij2Ygg2KfZ',
'hNi12YLZiiDYp9mE2YLYp9im2YXYqSDZh9mG2Kc8dGV4dGFyZWEgaWQ9InRjVGV4dCIgcm93cz0iNyIgcGxhY2Vob2xkZXI9Itin2YTYtdmG2YFcdNin2YTZ',
'htmI2LkgLyDYp9mE2YXZiNiv2YrZhFx02LnYr9ivINin2YTZgti32LlcdNin2YTYudiv2K9cdNin2YTZhdmI2YLYuSI+PC90ZXh0YXJlYT48L2xhYmVsPgo8',
'bGFiZWwgY2xhc3M9ImNoayIgc3R5bGU9ImRpc3BsYXk6ZmxleDtnYXA6OHB4O2FsaWduLWl0ZW1zOmNlbnRlcjttYXJnaW46OHB4IDA7Zm9udC13ZWlnaHQ6',
'NjAwIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIGlkPSJ0Y1NwbGl0IiBzdHlsZT0id2lkdGg6YXV0byI+INmE2Ygg2KfZhNi52K/YryDYo9mD2KrYsSDZhdmG',
'IDHYjCDYp9i52YXZhNmKINmE2YPZhCDZiNin2K3Yr9ipINmD2YjYryBRUiDZhdiz2KrZgtmEPC9sYWJlbD4KPGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIGNs',
'YXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idGNwYXJzZSI+2YXYudin2YrZhtipPC9idXR0b24+PC9kaXY+PGRpdiBpZD0idGNQcmV2IiBzdHlsZT0ibWFyZ2lu',
'LXRvcDoxMHB4Ij48L2Rpdj5gOwogIHRjSW1wPW51bGw7aWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsKfQpmdW5jdGlvbiB0Y1By',
'ZXZpZXcoKXsKICBjb25zdCB0ZXh0PSQoJyN0Y1RleHQnKS52YWx1ZTtpZighdGV4dC50cmltKCkpcmV0dXJuIHRvYXN0KCfYp9mE2LXZgtmKINin2YTZgtin',
'2KbZhdipINij2Ygg2KfYrtiq2KfYsdmKINmF2YTZgScpOwogIGNvbnN0IHI9dGNCdWlsZCh0ZXh0LCQoJyN0Y1NwbGl0JykuY2hlY2tlZCk7dGNJbXA9ci51',
'bml0czsKICAkKCcjdGNQcmV2JykuaW5uZXJIVE1MPXIudW5pdHMubGVuZ3RoP2A8ZGl2IGNsYXNzPSJyb3ciPjxzcGFuIGNsYXNzPSJwaWxsIG9rIj4ke3Iu',
'dW5pdHMubGVuZ3RofSDZiNit2K/YqSDYrNiv2YrYr9ipINmH2KrYqti22KfZgTwvc3Bhbj48c3BhbiBjbGFzcz0icGlsbCI+JHtuZXcgU2V0KHIudW5pdHMu',
'bWFwKHU9PnUuaXRlbSkpLnNpemV9INi12YbZgTwvc3Bhbj4ke3IuZHVwP2A8c3BhbiBjbGFzcz0icGlsbCB3YXJuIj4ke3IuZHVwfSDZhdmI2KzZiNivINmC',
'2KjZhCDZg9iv2YcgKNin2KrYrti32YkpPC9zcGFuPmA6Jyd9JHtyLnNraXBwZWQ/YDxzcGFuIGNsYXNzPSJwaWxsIHdhcm4iPiR7ci5za2lwcGVkfSDYtdmB',
'INio2K/ZiNmGINin2LPZhSAo2KfYqtiu2LfZiSk8L3NwYW4+YDonJ308L2Rpdj4ke3RhYmxlKFsn2KfZhNmD2YjYrycsJ9in2YTYtdmG2YEnLCfYp9mE2YbZ',
'iNi5Jywn2KfZhNmC2LfYuScsJ9in2YTYudiv2K8nLCfYp9mE2YXZiNmC2LknXSxyLnVuaXRzLnNsaWNlKDAsOCkubWFwKHU9PmA8dHI+PHRkIGRpcj0ibHRy',
'Ij4ke2VzYyh1Lm5vKX08L3RkPjx0ZD48YmRpPiR7ZXNjKHUuaXRlbSl9PC9iZGk+PC90ZD48dGQ+PGJkaT4ke2VzYyh1Lm1vZGVsKX08L2JkaT48L3RkPjx0',
'ZD4ke3UucGllY2VzfTwvdGQ+PHRkPiR7dS5xdHl9PC90ZD48dGQ+PGJkaT4ke2VzYyh1LmxvYyl9PC9iZGk+PC90ZD48L3RyPmApLmpvaW4oJycpKX0ke3Iu',
'dW5pdHMubGVuZ3RoPjg/YDxwIGNsYXNzPSJtdXQiPuKAptmIJHtyLnVuaXRzLmxlbmd0aC04fSDZg9mF2KfZhjwvcD5gOicnfTxidXR0b24gY2xhc3M9ImJ0',
'biBwcmkiIGRhdGEtYWN0PSJ0Y2dvIj7Yp9iz2KrZitix2KfYryAke3IudW5pdHMubGVuZ3RofSDZiNit2K/YqTwvYnV0dG9uPmA6JzxwIHN0eWxlPSJjb2xv',
'cjp2YXIoLS1iYWQpO2ZvbnQtd2VpZ2h0OjcwMCI+2YXZgdmK2LQg2LXZgdmI2YEg2LXYp9mE2K3YqSDZhNmE2KfYs9iq2YrYsdin2K8uINin2KrYo9mD2K/Z',
'iiDYpdmGINmB2YrZhyDYudmF2YjYryAi2KfZhNi12YbZgSIuPC9wPic7Cn0KYXN5bmMgZnVuY3Rpb24gd3JpdGVCdWxrKGNvbCxkb2NzKXsKICBpZih3aW5k',
'b3cuQkJVJiYhQkJVLmNhbignd3JpdGUnKSl7dG9hc3QoJ9i12YTYp9it2YrYqtmDINmE2Kcg2KrYs9mF2K0g2KjYp9mE2KrYudiv2YrZhCcpO3JldHVybiBm',
'YWxzZX0KICBpZihHUylyZXR1cm4gc2hlZXRPcCgnc2F2ZVRjYXQnLFtkb2NzXSk7CiAgaWYoIW9ubGluZSl7Zm9yKGNvbnN0IGQgb2YgZG9jcylleHRyYVtj',
'b2xdLnB1c2goZCk7Y29uc3Qgb2s9cGVyc2lzdCgpO2NvbXB1dGUoKTtyZXR1cm4gb2t9CiAgdHJ5e2ZvcihsZXQgaT0wO2k8ZG9jcy5sZW5ndGg7aSs9MTUp',
'YXdhaXQgUHJvbWlzZS5hbGwoZG9jcy5zbGljZShpLGkrMTUpLm1hcChkPT57Y29uc3QgYz17Li4uZH07ZGVsZXRlIGMuaWQ7cmV0dXJuIGRiLmRvYyhjb2wr',
'Jy8nK2QuaWQpLnNldChjKX0pKTtmb3IoY29uc3QgZCBvZiBkb2NzKWV4dHJhW2NvbF0ucHVzaChkKTtjb21wdXRlKCk7cmV0dXJuIHRydWV9CiAgY2F0Y2go',
'ZSl7dG9hc3QoJ9in2YTYp9iz2KrZitix2KfYryDYqtmI2YLZgSDZgdmKINin2YTZhti1LiDYsdin2KzYudmKINin2YTZgtin2KbZhdipINmI2KPYudmK2K/Z',
'iiDYp9iz2KrZitix2KfYryDYp9mE2KjYp9mC2YonKTtyZXR1cm4gZmFsc2V9fQovKiAtLS0tIHhsc3ggcmVhZGVyIChubyBsaWJyYXJpZXMpOiB6aXAgKyBz',
'aGFyZWRTdHJpbmdzICsgc2hlZXQgeG1sIC0tLS0gKi8KYXN5bmMgZnVuY3Rpb24gdW56aXAoYnVmKXsKICBjb25zdCB1OD1uZXcgVWludDhBcnJheShidWYp',
'LGR2PW5ldyBEYXRhVmlldyhidWYpO2xldCBlPXU4Lmxlbmd0aC0yMjt3aGlsZShlPj0wJiZkdi5nZXRVaW50MzIoZSx0cnVlKSE9PTB4MDYwNTRiNTApZS0t',
'O2lmKGU8MCl0aHJvdyBuZXcgRXJyb3IoJ3ppcCcpOwogIGNvbnN0IG49ZHYuZ2V0VWludDE2KGUrMTAsdHJ1ZSk7bGV0IHA9ZHYuZ2V0VWludDMyKGUrMTYs',
'dHJ1ZSk7Y29uc3Qgb3V0PXt9OwogIGZvcihsZXQgaT0wO2k8bjtpKyspe2lmKGR2LmdldFVpbnQzMihwLHRydWUpIT09MHgwMjAxNGI1MClicmVhaztjb25z',
'dCBtZXRob2Q9ZHYuZ2V0VWludDE2KHArMTAsdHJ1ZSksY3N6PWR2LmdldFVpbnQzMihwKzIwLHRydWUpLG5sPWR2LmdldFVpbnQxNihwKzI4LHRydWUpLHhs',
'PWR2LmdldFVpbnQxNihwKzMwLHRydWUpLGNsPWR2LmdldFVpbnQxNihwKzMyLHRydWUpLG9mZj1kdi5nZXRVaW50MzIocCs0Mix0cnVlKSxuYW1lPW5ldyBU',
'ZXh0RGVjb2RlcigpLmRlY29kZSh1OC5zdWJhcnJheShwKzQ2LHArNDYrbmwpKTtwKz00NitubCt4bCtjbDsKICAgIGlmKCEvXnhsXC8od29ya2Jvb2tcLnht',
'bHxfcmVsc1wvd29ya2Jvb2tcLnhtbFwucmVsc3xzaGFyZWRTdHJpbmdzXC54bWx8d29ya3NoZWV0c1wvW14vXStcLnhtbCkkLy50ZXN0KG5hbWUpKWNvbnRp',
'bnVlOwogICAgY29uc3QgZHM9b2ZmKzMwK2R2LmdldFVpbnQxNihvZmYrMjYsdHJ1ZSkrZHYuZ2V0VWludDE2KG9mZisyOCx0cnVlKSxyYXc9dTguc3ViYXJy',
'YXkoZHMsZHMrY3N6KTsKICAgIG91dFtuYW1lXT1tZXRob2Q9PT0wP25ldyBUZXh0RGVjb2RlcigpLmRlY29kZShyYXcpOmF3YWl0IG5ldyBSZXNwb25zZShu',
'ZXcgQmxvYihbcmF3XSkuc3RyZWFtKCkucGlwZVRocm91Z2gobmV3IERlY29tcHJlc3Npb25TdHJlYW0oJ2RlZmxhdGUtcmF3JykpKS50ZXh0KCl9CiAgcmV0',
'dXJuIG91dH0KZnVuY3Rpb24geGxzeFNoZWV0cyhmaWxlcyl7CiAgY29uc3QgWD1zPT5uZXcgRE9NUGFyc2VyKCkucGFyc2VGcm9tU3RyaW5nKHMsJ2FwcGxp',
'Y2F0aW9uL3htbCcpLHNzPVtdOwogIGlmKGZpbGVzWyd4bC9zaGFyZWRTdHJpbmdzLnhtbCddKWZvcihjb25zdCBzaSBvZiBYKGZpbGVzWyd4bC9zaGFyZWRT',
'dHJpbmdzLnhtbCddKS5nZXRFbGVtZW50c0J5VGFnTmFtZSgnc2knKSlzcy5wdXNoKFsuLi5zaS5nZXRFbGVtZW50c0J5VGFnTmFtZSgndCcpXS5tYXAodD0+',
'dC50ZXh0Q29udGVudCkuam9pbignJykpOwogIGNvbnN0IHJlbD17fTtmb3IoY29uc3QgciBvZiBYKGZpbGVzWyd4bC9fcmVscy93b3JrYm9vay54bWwucmVs',
'cyddfHwnPHgvPicpLmdldEVsZW1lbnRzQnlUYWdOYW1lKCdSZWxhdGlvbnNoaXAnKSlyZWxbci5nZXRBdHRyaWJ1dGUoJ0lkJyldPXIuZ2V0QXR0cmlidXRl',
'KCdUYXJnZXQnKTsKICBjb25zdCBjb2w9cz0+e2xldCBuPTA7Zm9yKGNvbnN0IGNoIG9mIHMucmVwbGFjZSgvXGQvZywnJykpbj1uKjI2K2NoLmNoYXJDb2Rl',
'QXQoMCktNjQ7cmV0dXJuIG4tMX07CiAgY29uc3QgcmVzPVtdOwogIGZvcihjb25zdCBzIG9mIFgoZmlsZXNbJ3hsL3dvcmtib29rLnhtbCddfHwnPHgvPicp',
'LmdldEVsZW1lbnRzQnlUYWdOYW1lKCdzaGVldCcpKXsKICAgIGNvbnN0IHJpZD1zLmdldEF0dHJpYnV0ZSgncjppZCcpfHxzLmdldEF0dHJpYnV0ZU5TKCdo',
'dHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNoaXBzJywnaWQnKSx0PShyZWxbcmlkXXx8Jycp',
'LnJlcGxhY2UoL15cLz8oeGxcLyk/LywnJykseG1sPWZpbGVzWyd4bC8nK3RdO2lmKCF4bWwpY29udGludWU7CiAgICBjb25zdCByb3dzPVtdO2Zvcihjb25z',
'dCByb3cgb2YgWCh4bWwpLmdldEVsZW1lbnRzQnlUYWdOYW1lKCdyb3cnKSl7Y29uc3Qgcj1bXTtmb3IoY29uc3QgYyBvZiByb3cuZ2V0RWxlbWVudHNCeVRh',
'Z05hbWUoJ2MnKSl7Y29uc3QgdHk9Yy5nZXRBdHRyaWJ1dGUoJ3QnKSx2PWMuZ2V0RWxlbWVudHNCeVRhZ05hbWUoJ3YnKVswXT8udGV4dENvbnRlbnQ/Pycn',
'O2xldCB2YWw9dHk9PT0ncyc/c3NbK3ZdPz8nJzp0eT09PSdpbmxpbmVTdHInP1suLi5jLmdldEVsZW1lbnRzQnlUYWdOYW1lKCd0JyldLm1hcCh4PT54LnRl',
'eHRDb250ZW50KS5qb2luKCcnKTp2O3JbY29sKGMuZ2V0QXR0cmlidXRlKCdyJyl8fCdBMScpXT12YWx9CiAgICAgIGZvcihsZXQgaT0wO2k8ci5sZW5ndGg7',
'aSsrKWlmKHJbaV09PT11bmRlZmluZWQpcltpXT0nJztpZihyLnNvbWUoeD0+U3RyaW5nKHgpLnRyaW0oKSkpcm93cy5wdXNoKHIpfQogICAgcmVzLnB1c2go',
'e25hbWU6cy5nZXRBdHRyaWJ1dGUoJ25hbWUnKSxyb3dzfSl9CiAgcmV0dXJuIHJlcy5maWx0ZXIocz0+cy5yb3dzLmxlbmd0aCl9CmNvbnN0IHRjVHN2PXJv',
'd3M9PnJvd3MubWFwKHI9PnIubWFwKGM9PlN0cmluZyhjPz8nJykucmVwbGFjZSgvW1x0XHJcbl0rL2csJyAnKSkuam9pbignXHQnKSkuam9pbignXG4nKTsK',
'bGV0IHRjU2hlZXRzPW51bGw7Ci8qINi02YrYqiDYrNix2K8g2KjYqtmG2LPZitmCICJJRCZDb2xvciAvIEl0ZW0gLyBNb2RlbCAvIFF0eS5wZXIgbW9kZWwi',
'ICjZg9mEINi12YbZgSDZhNmHINi12YHZiNmBINit2LPYqCDYp9mE2YXZiNiv2YrZhCkgKi8KZnVuY3Rpb24gdGNHcm91cGVkKHJvd3MsbmFtZSl7CiAgY29u',
'c3Qgbj1jPT5TdHJpbmcoYz8/JycpLnRyaW0oKS50b0xvd2VyQ2FzZSgpLnJlcGxhY2UoL1xzKy9nLCcgJyk7CiAgY29uc3QgaD1yb3dzLnNsaWNlKDAsMTIp',
'LmZpbmRJbmRleChyPT5yLnNvbWUoYz0+bihjKT09PSdpZCZjb2xvcicpJiZyLnNvbWUoYz0+bihjKT09PSdtb2RlbCcpKTtpZihoPDApcmV0dXJuIG51bGw7',
'CiAgY29uc3QgSD1yb3dzW2hdLm1hcChuKSxpeD1rPT5ILmZpbmRJbmRleCh4PT5rLnNvbWUoYT0+eC5zdGFydHNXaXRoKGEpKSk7CiAgY29uc3QgQz17aWQ6',
'aXgoWydpZCZjb2xvciddKSxpdDppeChbJ2l0ZW0vZGVzY3JpcHRpb24nXSksbW9kZWw6aXgoWydtb2RlbCddKSxxOml4KFsncXR5LnBlciBtb2RlbCcsJ3F0',
'eSBwZXIgbW9kZWwnXSksZ29vZDppeChbJ2dvb2QnXSksZGFtOml4KFsnZGFtYWdlZCddKSxtaXM6aXgoWydtaXNzaW5nJ10pLHdoOml4KFsnd2FyZWhvdXNl',
'IHN0b2NrJ10pLGZpbjppeChbJ2ZpbmFsIHN0b2NrJ10pLG50Oml4KFsnbm90ZXMnXSl9OwogIGlmKEMuaXQ8MHx8Qy5xPDApcmV0dXJuIG51bGw7CiAgY29u',
'c3QgbG9jPVN0cmluZyhuYW1lfHwnJykudHJpbSgpLnNwbGl0KC9ccysvKVswXSxvdXQ9W1sn2KfZhNi12YbZgScsJ9in2YTZhtmI2LkgLyDYp9mE2YXZiNiv',
'2YrZhCcsJ9i52K/YryDYp9mE2YLYt9i5Jywn2KfZhNi52K/YrycsJ9in2YTZhdmI2YLYuScsJ9in2YTYrdin2YTYqScsJ9in2YTZhdit2KrZiNmK2KfYqics',
'J9mF2YTYp9it2LjYp9iqJ11dOwogIGxldCBjdXI9bnVsbCx6ZXJvPTA7Y29uc3QgZz0ocixrKT0+azwwPycnOlN0cmluZyhyW2tdPz8nJykudHJpbSgpOwog',
'IGZvcihjb25zdCByIG9mIHJvd3Muc2xpY2UoaCsxKSl7CiAgICBjb25zdCBpZD1nKHIsQy5pZCk7aWYoaWQpY3VyPXtpZCxlbjpnKHIsQy5pdCksYXI6U3Ry',
'aW5nKHJbQy5pdCsxXT8/JycpLnRyaW0oKX07CiAgICBjb25zdCBxPXBhcnNlRmxvYXQoZyhyLEMucSkpLG1vZGVsPWcocixDLm1vZGVsKTsKICAgIGlmKCFj',
'dXJ8fCghaWQmJiFtb2RlbCYmIShxPj0wKSkpY29udGludWU7CiAgICBpZighKHE+MCkpe2lmKGlkfHxtb2RlbCl6ZXJvKys7Y29udGludWV9CiAgICBjb25z',
'dCBudD1bXTtmb3IoY29uc3RbayxsXW9mW1snZ29vZCcsJ9iz2YTZitmFJ10sWydkYW0nLCfYqtin2YTZgSddLFsnbWlzJywn2YXZgdmC2YjYryddXSl7Y29u',
'c3Qgdj1nKHIsQ1trXSk7aWYodiYmcGFyc2VGbG9hdCh2KT4wKW50LnB1c2gobCsnICcrdil9CiAgICBjb25zdCB4PWcocixDLm50KTtpZih4KW50LnB1c2go',
'eC5yZXBsYWNlKC9ccypcblxzKi9nLCcgLyAnKSk7CiAgICBvdXQucHVzaChbKGN1ci5lbnx8Y3VyLmFyKT9jdXIuZW4rKGN1ci5hcj8oY3VyLmVuPycgLSAn',
'OicnKStjdXIuYXI6JycpOico2KjYr9mI2YYg2KfYs9mFINmB2Yog2KfZhNmF2YTZgSkgJytjdXIuaWQsbW9kZWw9PT0nTi9BJz8nJzptb2RlbCwnMScsU3Ry',
'aW5nKHEpLGxvYywnJywn2YPZiNivINin2YTYrNix2K8gJytjdXIuaWQsbnQuam9pbignIMK3ICcpXSl9CiAgb3V0Lnplcm89emVybztyZXR1cm4gb3V0fQpm',
'dW5jdGlvbiB0Y1BpY2tTaGVldChpKXt0Y1Jvd3M9dGNTaGVldHNbaV0ucm93cztjb25zdCBncj10Y0dyb3VwZWQodGNSb3dzLHRjU2hlZXRzW2ldLm5hbWUp',
'O2lmKGdyKXt0Y1Jvd3M9Z3I7dG9hc3QoJ9iq2YbYs9mK2YIg2KzYsdivINmF2YHZh9mI2YU6ICcrKGdyLmxlbmd0aC0xKSsnINio2YbYrycrKGdyLnplcm8/',
'J9iMINmI2KrYrti32ZHZitiqICcrZ3IuemVybysnINio2YbYryDYsdi12YrYr9mHINi12YHYsSc6JycpKX0kKCcjdGNUZXh0JykudmFsdWU9dGNUc3YodGNS',
'b3dzKTt0Y1ByZXZpZXcoKX0KYXN5bmMgZnVuY3Rpb24gdGNGaWxlKGZpbGUpewogIHRjU2hlZXRzPW51bGw7dGNSb3dzPW51bGw7JCgnI3RjU2hlZXRCb3gn',
'KS5pbm5lckhUTUw9Jyc7CiAgY29uc3QgYnVmPWF3YWl0IGZpbGUuYXJyYXlCdWZmZXIoKTsKICBpZigvXC54bHN4JC9pLnRlc3QoZmlsZS5uYW1lKXx8bmV3',
'IFVpbnQ4QXJyYXkoYnVmLnNsaWNlKDAsMikpLmpvaW4oKT09PSc4MCw3NScpewogICAgdHJ5e3RjU2hlZXRzPXhsc3hTaGVldHMoYXdhaXQgdW56aXAoYnVm',
'KSl9Y2F0Y2goZSl7dG9hc3QoJ9iq2LnYsNixINmC2LHYp9ih2Kkg2YXZhNmBIEV4Y2VsLiDYp9mG2LPYrtmKINin2YTYrNiv2YjZhCDZiNin2YTYtdmC2YrZ',
'h9iMINij2Ygg2KfYrdmB2LjZitmHIENTVicpO3JldHVybn0KICAgIGlmKCF0Y1NoZWV0cy5sZW5ndGgpe3RvYXN0KCfYp9mE2YXZhNmBINmF2YHZitmH2YjY',
'tCDYqNmK2KfZhtin2KonKTtyZXR1cm59CiAgICBpZih0Y1NoZWV0cy5sZW5ndGg+MSl7JCgnI3RjU2hlZXRCb3gnKS5pbm5lckhUTUw9YDxzZWxlY3QgaWQ9',
'InRjU2hlZXRTZWwiIHN0eWxlPSJ3aWR0aDphdXRvIj4ke3RjU2hlZXRzLm1hcCgocyxpKT0+YDxvcHRpb24gdmFsdWU9IiR7aX0iPiR7ZXNjKHMubmFtZSl9',
'ICgke3Mucm93cy5sZW5ndGh9INi12YEpPC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+YDtjb25zdCBiZXN0PXRjU2hlZXRzLmZpbmRJbmRleChzPT5z',
'LnJvd3Muc2xpY2UoMCwxMikuc29tZShyPT5yLnNvbWUoYz0+WydpZCZjb2xvcicsLi4uVENILml0ZW1dLmluY2x1ZGVzKFN0cmluZyhjKS50cmltKCkudG9M',
'b3dlckNhc2UoKSkpKSk7aWYoYmVzdD49MCkkKCcjdGNTaGVldFNlbCcpLnZhbHVlPWJlc3Q7dGNQaWNrU2hlZXQoKyQoJyN0Y1NoZWV0U2VsJykudmFsdWUp',
'fQogICAgZWxzZSB0Y1BpY2tTaGVldCgwKTtyZXR1cm59CiAgbGV0IHQ7dHJ5e3Q9bmV3IFRleHREZWNvZGVyKCd1dGYtOCcse2ZhdGFsOnRydWV9KS5kZWNv',
'ZGUoYnVmKX1jYXRjaChlKXt0PW5ldyBUZXh0RGVjb2Rlcignd2luZG93cy0xMjU2JykuZGVjb2RlKGJ1Zil9CiAgJCgnI3RjVGV4dCcpLnZhbHVlPXQ7dGNQ',
'cmV2aWV3KCl9Ci8qIC0tLS0gcmVwb3J0cyAtLS0tICovCmNvbnN0IHRjSnBnPXU9PnFyQ2FudmFzKHRjUGF5KHUpLDIyMCkudG9EYXRhVVJMKCdpbWFnZS9q',
'cGVnJywuOTIpOwpjb25zdCB0Y0xpc3Q9KCk9PnRjVW5pdHMoKS5maWx0ZXIodT0+dGNNYXRjaCh1LHVpLnRxKSk7CmZ1bmN0aW9uIHRjUmVwb3J0KGtpbmQs',
'bGlzdCl7CiAgY29uc3QgTD1saXN0fHx0Y0xpc3QoKTsKICBpZihraW5kPT09J2xhYmVscycpcmV0dXJue3RpdGxlOifZhdmE2LXZgtin2KogUVIg2YTZhNi5',
'2K/YqScsc3ViOnRvZGF5KCkrJyDCtyAnK0wubGVuZ3RoKycg2YXZhNi12YInLHNlY3Rpb25zOlt7aDon2YXZhNi12YLYp9iqJyxoZWFkczpbJ1FSJywn2KfZ',
'hNmD2YjYrycsJ9in2YTYtdmG2YEnLCfYp9mE2LfZgtmFIC8g2KfZhNmG2YjYuScsJ9i52K/YryDYp9mE2YLYt9i5J10scm93czpMLm1hcCh1PT5be2ltZzp0',
'Y0pwZyh1KX0sdS5ubyx1Lml0ZW0sdS5tb2RlbCx1LnBpZWNlc10pfV0sc2lnbjpbXX07CiAgcmV0dXJue3RpdGxlOifYrNix2K8g2KfZhNi52K/YqScsc3Vi',
'OnRvZGF5KCkrJyDCtyAnK0wubGVuZ3RoKycg2YjYrdiv2KknLHNlY3Rpb25zOlt7aDon2YLYp9im2YXYqSDYp9mE2KzYsdivJyxoZWFkczpbJ9mFJywn2KfZ',
'hNmD2YjYrycsJ9in2YTYtdmG2YEnLCfYp9mE2LfZgtmFIC8g2KfZhNmG2YjYuScsJ9in2YTZgti32LknLCfYp9mE2LnYr9ivJywn2KfZhNmF2YjZgti5Jywn',
'2KfZhNiq2YjZgdixJywn2KfZhNi52K/YryDYp9mE2YHYudmE2YonLCfZhdmE2KfYrdi42KfYqiDYp9mE2KzYsdivJ10scm93czpMLm1hcCgodSxpKT0+W2kr',
'MSx1Lm5vLHUuaXRlbSx1Lm1vZGVsLHUucGllY2VzLHUucXR5LHUubG9jLHRjT3V0KHUpPyfZhdi5ICcrdGNPdXQodSkud2hvOifZhdiq2KfYrScsJycsJydd',
'KX1dLHNpZ246WyfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfYp9mE2YXYsdin2KzYuSddfTsKfQpmdW5jdGlvbiB0Y0ZvdW5kKHQpe2NvbnN0IG5vPVN0cmlu',
'Zyh0KS50cmltKCkuc3BsaXQoJ3wnKS5wb3AoKS50cmltKCkudG9Mb3dlckNhc2UoKSx1PWV4dHJhLnRjYXQuZmluZCh4PT5TdHJpbmcoeC5ubykudG9Mb3dl',
'ckNhc2UoKT09PW5vKTtpZighdSl7dG9hc3QoJ9mE2Kcg2KrZiNis2K8g2LnYr9ipINio2KfZhNmD2YjYryAnK25vLnNsaWNlKDAsMzApKTtyZXR1cm59c3Rv',
'cENhbSgpO25hdmlnYXRvci52aWJyYXRlPy4oODApO2lmKHZpZXchPT0ndGNhdCcpe3ZpZXc9J3RjYXQnO3JlbmRlcigpfXRjVmlldyh1LmlkKX0KCi8qIC0t',
'LS0tLS0tLS0gbGFiZWxzICYgZXhwb3J0IC0tLS0tLS0tLS0gKi8KZnVuY3Rpb24gcXJDYW52YXModGV4dCxweCl7Y29uc3QgcT1xcmNvZGUoMCwnTScpO3Eu',
'YWRkRGF0YSh0ZXh0KTtxLm1ha2UoKTtjb25zdCBuPXEuZ2V0TW9kdWxlQ291bnQoKSxtPW4rOCxzPU1hdGgubWF4KDEsTWF0aC5mbG9vcihweC9tKSksYz1k',
'b2N1bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMnKTtjLndpZHRoPWMuaGVpZ2h0PW0qcztjb25zdCBnPWMuZ2V0Q29udGV4dCgnMmQnKTtnLmZpbGxTdHls',
'ZT0nI2ZmZic7Zy5maWxsUmVjdCgwLDAsYy53aWR0aCxjLmhlaWdodCk7Zy5maWxsU3R5bGU9JyMwMDAnO2ZvcihsZXQgcj0wO3I8bjtyKyspZm9yKGxldCBr',
'PTA7azxuO2srKylpZihxLmlzRGFyayhyLGspKWcuZmlsbFJlY3QoKGsrNCkqcywocis0KSpzLHMscyk7cmV0dXJuIGN9CmNvbnN0IHBheWxvYWQ9aT0+J0JF',
'TkJBTnxJVEVNfCcraS5pZDsKY29uc3QgbGFiZWxMaXN0PSgpPT5JVEVNUy5maWx0ZXIoaT0+bWF0Y2goaSx1aS5scSkpOwpmdW5jdGlvbiBsYWJlbEdyaWQo',
'KXtjb25zdCBMPWxhYmVsTGlzdCgpLHBnPXBhZ2VyKEwubGVuZ3RoLDI0KTtyZXR1cm4gYDxkaXYgY2xhc3M9ImxhYmVscyI+JHtMLnNsaWNlKHVpLnBhZ2Uq',
'MjQsdWkucGFnZSoyNCsyNCkubWFwKGk9PmA8ZGl2IGNsYXNzPSJxciIgZGF0YS1pZD0iJHtlc2MoaS5pZCl9Ij48ZGl2IGRpcj0ibHRyIj48Yj4ke2VzYyhp',
'LmNvZGUpfTwvYj48L2Rpdj48ZGl2IGRpcj0ibHRyIiBzdHlsZT0iZm9udC1zaXplOjExcHgiPiR7ZXNjKGkubmFtZSl9PC9kaXY+PGRpdiBkaXI9Imx0ciI+',
'JHtlc2MoaS5pZCl9PC9kaXY+PC9kaXY+YCkuam9pbignJyl8fCfZhNinINiq2YjYrNivINij2LXZhtin2YEg2YXYt9in2KjZgtipJ308L2Rpdj4ke3BnfWB9',
'CmNvbnN0IGRyYXdRUj0oKT0+JCQoJy5xcicpLmZvckVhY2goZT0+ZS5wcmVwZW5kKHFyQ2FudmFzKHBheWxvYWQoQllbZS5kYXRhc2V0LmlkXSksMjIwKSkp',
'OwpWSUVXUy5sYWJlbHM9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEycHgiPjxsYWJlbD7Y',
'qNit2Ksg2KjYp9mE2YPZiNivINij2Ygg2KfZhNmI2LXZgSDYo9mIINin2YTZhdmI2YLYuTxpbnB1dCBpZD0ibHEiIHZhbHVlPSIke2VzYyh1aS5scSl9Ij48',
'L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJzaGVldCI+2K3Zgdi4INmF2YTYtdmC2KfYqiDYp9mE2LXZgdit2Kkg2YPYtdmI2LHY',
'qTwvYnV0dG9uPjwvZGl2PjxwIGNsYXNzPSJtdXQiPtin2YTZhdmE2LXZgtin2Kog2KjZhtmB2LMg2LXZiti62Kkg2KfZhNi02YrYqtiMINmB2KfZhNmF2YTY',
'tdmC2KfYqiDYp9mE2YXYt9io2YjYudipINmC2KjZhCDZg9iv2Ycg2KrYtNiq2LrZhC48L3A+PGRpdiBpZD0ibGlzdCI+JHtsYWJlbEdyaWQoKX08L2Rpdj48',
'L2Rpdj5gOwpBRlRFUi5sYWJlbHM9ZHJhd1FSOwphc3luYyBmdW5jdGlvbiBzYXZlKGZpbGVuYW1lLGRhdGEpewogIGlmKGRsKXt0cnl7YXdhaXQgZGwuc2F2',
'ZSh7ZmlsZW5hbWUsZGF0YX0pfWNhdGNoKGUpe2lmKGUuY29kZSE9PSdkZWNsaW5lZCcpdG9hc3QoJ9iq2LnYsNixINin2YTYrdmB2Lgg2YfZhtinJyl9cmV0',
'dXJufQogIGlmKHdpbmRvdy5jbGF1ZGUpe3RvYXN0KCfYp9mE2K3Zgdi4INi62YrYsSDZhdiq2KfYrSDZgdmKINmH2LDYpyDYp9mE2LnYsdi2Jyk7cmV0dXJu',
'fQogIGNvbnN0IGE9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnYScpO2EuaHJlZj1VUkwuY3JlYXRlT2JqZWN0VVJMKGRhdGEpO2EuZG93bmxvYWQ9ZmlsZW5h',
'bWU7YS5jbGljaygpOwp9CmZ1bmN0aW9uIHNoZWV0KCl7CiAgY29uc3QgTD1sYWJlbExpc3QoKS5zbGljZSh1aS5wYWdlKjI0LHVpLnBhZ2UqMjQrMjQpO2lm',
'KCFMLmxlbmd0aClyZXR1cm47CiAgY29uc3QgY29scz00LHc9MzAwLGg9MzYwLGM9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnY2FudmFzJyk7Yy53aWR0aD1j',
'b2xzKnc7Yy5oZWlnaHQ9TWF0aC5jZWlsKEwubGVuZ3RoL2NvbHMpKmg7Y29uc3QgZz1jLmdldENvbnRleHQoJzJkJyk7Zy5maWxsU3R5bGU9JyNmZmYnO2cu',
'ZmlsbFJlY3QoMCwwLGMud2lkdGgsYy5oZWlnaHQpO2cudGV4dEFsaWduPSdjZW50ZXInO2cuZGlyZWN0aW9uPSdsdHInOwogIEwuZm9yRWFjaCgoaSxrKT0+',
'e2NvbnN0IHg9ayVjb2xzKncseT1NYXRoLmZsb29yKGsvY29scykqaCxxPXFyQ2FudmFzKHBheWxvYWQoaSksMjUwKTtnLmRyYXdJbWFnZShxLHgrKHctcS53',
'aWR0aCkvMix5KzgpO2cuZmlsbFN0eWxlPScjMDAwJztnLmZvbnQ9J2JvbGQgMjJweCBzYW5zLXNlcmlmJztnLmZpbGxUZXh0KGkuY29kZSx4K3cvMix5KzI4',
'NSx3LTE2KTtnLmZvbnQ9JzE3cHggc2Fucy1zZXJpZic7Zy5maWxsVGV4dChpLm5hbWUseCt3LzIseSszMTIsdy0xNik7Zy5maWxsVGV4dChpLmlkLHgrdy8y',
'LHkrMzM4KTtnLnN0cm9rZVN0eWxlPScjYmJiJztnLnN0cm9rZVJlY3QoeCs0LHkrNCx3LTgsaC04KX0pOwogIGMudG9CbG9iKGI9PnNhdmUoJ3FyLWxhYmVs',
'cy0nKyh1aS5wYWdlKzEpKycucG5nJyxiKSk7Cn0KZnVuY3Rpb24gY3N2KG5hbWUscm93cyl7Y29uc3QgcT12PT57bGV0IHM9U3RyaW5nKHY/PycnKTtpZih0',
'eXBlb2YgdiE9PSdudW1iZXInJiYvXls9K1wtQF0vLnRlc3Qocykpcz0iJyIrcztyZXR1cm4gJyInK3MucmVwbGFjZSgvIi9nLCciIicpKyciJ307c2F2ZShu',
'YW1lLG5ldyBCbG9iKFsn77u/Jytyb3dzLm1hcChyPT5yLm1hcChxKS5qb2luKCcsJykpLmpvaW4oJ1xyXG4nKV0se3R5cGU6J3RleHQvY3N2J30pKX0KCi8q',
'IC0tLS0tLS0tLS0gcHJpbnRhYmxlIHJlcG9ydHMgLS0tLS0tLS0tLSAqLwpjb25zdCBQVFlQRVM9e2ludjon2KzYsdivINi02YfYsdmKINmD2KfZhdmEOiDY',
'p9mB2KrYqtin2K3ZiiDZiNmI2KfYsdivINmI2LXYp9iv2LEg2YjYrtiq2KfZhdmKINmI2KrYp9mE2YEnLG1vdmVzOifYqtmC2LHZitixINit2LHZg9in2Kog',
'2KfZhNi02YfYsScsbW9udGhseTon2YXZhNiu2LUg2KfZhNi02YfYsScsY3VzdG9keTon2KfYs9iq2YXYp9ix2Kkg2LnZh9iv2Kkg2LTYrti12YrYqScsc2hl',
'ZXQ6J9mI2LHZgtipINis2LHYryDZhNmE2KrYudio2KbYqScsc2Vzc2lvbjon2YbYqtmK2KzYqSDYrNmE2LPYqSDYp9mE2KzYsdivJyxkaWZmOifZgdix2YjZ',
'gtin2Kog2KfZhNis2LHYryDYrtmE2KfZhCDYp9mE2LTZh9ixJ307CmNvbnN0IERBVEVEPVsnaW52JywnbW9udGhseScsJ21vdmVzJywnZGlmZiddOwpjb25z',
'dCBtb250aE5hbWU9eW09Pm5ldyBEYXRlKHltKyctMDFUMTI6MDAnKS50b0xvY2FsZURhdGVTdHJpbmcoQkJMLmxhbmc9PT0nZW4nPydlbi1HQic6J2FyLUVH',
'Jyx7bW9udGg6J2xvbmcnLHllYXI6J251bWVyaWMnfSk7CmNvbnN0IG1vbnRoTGlzdD0oKT0+Wy4uLm5ldyBTZXQobW92ZXMoKS5tYXAobT0+U3RyaW5nKG0u',
'ZGF0ZSkuc2xpY2UoMCw3KSkuY29uY2F0KHRvZGF5KCkuc2xpY2UoMCw3KSx1aS5wTW9udGgpKV0uZmlsdGVyKHg9Pi9eXGR7NH0tXGR7Mn0kLy50ZXN0KHgp',
'KS5zb3J0KCkucmV2ZXJzZSgpOwpjb25zdCBtdj0oKT0+bW92ZXMoKS5maWx0ZXIobT0+U3RyaW5nKG0uZGF0ZSkuc3RhcnRzV2l0aCh1aS5wTW9udGgpJiYo',
'IXVpLnBXaHx8bS53aD09PXVpLnBXaCkpLnNvcnQoKGEsYik9PmEuZGF0ZS5sb2NhbGVDb21wYXJlKGIuZGF0ZSkpOwpjb25zdCBubT1pZD0+QllbaWRdPy5u',
'YW1lfHxpZCxjZD1pZD0+QllbaWRdPy5jb2RlfHxpZDsKY29uc3QgYmFsQXQ9KGlkLHcseW0pPT5UWC5yZWR1Y2UoKHMsdCk9PnQuaXRlbT09PWlkJiZ0Lndo',
'PT09dyYmU3RyaW5nKHQuZGF0ZSkuc2xpY2UoMCw3KT55bT9zLShUWVBFU1t0LnR5cGVdPy5bMV18fDApKm51bSh0LnF0eSk6cyxhdihpZCx3KSk7CmNvbnN0',
'IE1IRUFEPVsn2KfZhNiq2KfYsdmK2K4nLCfYp9mE2K3YsdmD2KknLCfYp9mE2YXYrtiy2YYnLCfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZg9mF',
'2YrYqScsJ9ix2YLZhSDYp9mE2KXYsNmGJywn2KfZhNmF2LPYqtmE2YUnLCfYp9mE2YXZiNmC2LknXTsKY29uc3QgbXJvdz1tPT5bbS5kYXRlLHRuYW1lKG0u',
'dHlwZSksbS53aHx8J+KAlCcsY2QobS5pdGVtKSxubShtLml0ZW0pLGZtdChtLnF0eSksbS5yZWZ8fCcnLG0ucmVjdnx8JycsbS5sb2N8fCcnXTsKZnVuY3Rp',
'b24gYnVpbGRSZXBvcnQoKXsKICBjb25zdCB0PXVpLnBUeXBlLHdocz11aS5wV2g/W3VpLnBXaF06V0gsUj17dGl0bGU6UFRZUEVTW3RdLHN1YjonJyxzZWN0',
'aW9uczpbXSxzaWduOlsn2KPZhdmK2YYg2KfZhNmF2K7YstmGJywn2KfZhNmF2YfZhtiv2LMg2KfZhNmF2LPYpNmI2YQnLCfZhdiv2YrYsSDYp9mE2YXYrtin',
'2LLZhiddfTsKICBjb25zdCBkYXRlZD1EQVRFRC5pbmNsdWRlcyh0KTsKICBSLnN1Yj0oZGF0ZWQ/J9i02YfYsSAnK21vbnRoTmFtZSh1aS5wTW9udGgpOifY',
'qtin2LHZitiuICcrdG9kYXkoKSkrJyDCtyAnKyh1aS5wV2g/J9mF2K7YstmGICcrdWkucFdoOifYp9mE2YXYrtiy2YbZitmGJyk7CiAgY29uc3QgaXRlbXM9',
'SVRFTVMuZmlsdGVyKGk9PiEodD09PSdzaGVldCcmJnVpLnBMb2MpfHx3aHMuc29tZSh3PT5TdHJpbmcodz09PSdBQkVTTyc/aS5sb2NBOmkubG9jQikudG9M',
'b3dlckNhc2UoKS5pbmNsdWRlcyh1aS5wTG9jLnRvTG93ZXJDYXNlKCkpKSk7CiAgaWYodD09PSdtb3ZlcycpUi5zZWN0aW9ucy5wdXNoKHtoOifYp9mE2K3Y',
'sdmD2KfYqiAoJyttdigpLmxlbmd0aCsnKScsaGVhZHM6TUhFQUQscm93czptdigpLm1hcChtcm93KX0pOwogIGlmKHQ9PT0nZGlmZicpUi5zZWN0aW9ucy5w',
'dXNoKHtoOifYqtiz2YjZitin2Kog2KfZhNis2LHYrycsaGVhZHM6TUhFQUQscm93czptdigpLmZpbHRlcihtPT5TdHJpbmcobS50eXBlKS5zdGFydHNXaXRo',
'KCdTdG9jayBBZGp1c3RtZW50JykpLm1hcChtcm93KX0pOwogIGlmKHQ9PT0nc2hlZXQnKXtjb25zdCByb3dzPVtdO2Zvcihjb25zdCB3IG9mIHdocylmb3Io',
'Y29uc3QgaSBvZiBpdGVtcylyb3dzLnB1c2goW3Jvd3MubGVuZ3RoKzEsdyxjZChpLmlkKSxpLm5hbWUsKHc9PT0nQUJFU08nP2kubG9jQTppLmxvY0IpfHwn',
'JyxpLnVuaXQsLi4uKHVpLmJsaW5kP1tdOltmbXQoYXYoaS5pZCx3KSldKSwnJywnJywnJ10pOwogICAgUi5zZWN0aW9ucy5wdXNoKHtoOifYp9mE2KPYtdmG',
'2KfZgSAoJytyb3dzLmxlbmd0aCsnKScsaGVhZHM6WyfZhScsJ9in2YTZhdiu2LLZhicsJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2YjZgti5',
'Jywn2KfZhNmI2K3Yr9ipJywuLi4odWkuYmxpbmQ/W106WyfYsdi12YrYryDYp9mE2YbYuNin2YUnXSksJ9in2YTYudiv2K8g2KfZhNmB2LnZhNmKJywn2KfZ',
'hNmB2LHZgicsJ9mF2YTYp9it2LjYp9iqJ10scm93c30pO1Iuc2lnbj1bJ9in2YTZgtin2KbZhSDYqNin2YTYrNix2K8nLCfYo9mF2YrZhiDYp9mE2YXYrtiy',
'2YYnLCfZhdiv2YrYsSDYp9mE2YXYrtin2LLZhiddfQogIGlmKHQ9PT0nc2Vzc2lvbicpe2NvbnN0IHJvd3M9T2JqZWN0LmVudHJpZXModWkuZG9uZSkubWFw',
'KChbayxkXSk9Pntjb25zdFtpZCx3XT1rLnNwbGl0KCd8Jyk7cmV0dXJuW3csY2QoaWQpLG5tKGlkKSxmbXQoZC5zeXMpLGZtdChkLmFjdCksZm10KGQuYWN0',
'LWQuc3lzKSxkLmFjdD09PWQuc3lzPyfZhdi32KfYqNmCJzpkLmFjdD5kLnN5cz8n2LLZitin2K/YqSc6J9i52KzYsiddfSkuZmlsdGVyKHI9PiF1aS5wV2h8',
'fHJbMF09PT11aS5wV2gpOwogICAgUi5zdWI9J9iq2KfYsdmK2K4gJyt0b2RheSgpO1Iuc2VjdGlvbnMucHVzaCh7aDon2KfZhNij2LXZhtin2YEg2KfZhNiq',
'2Yog2KrZhSDYrNix2K/Zh9inICgnK3Jvd3MubGVuZ3RoKycpJyxoZWFkczpbJ9in2YTZhdiu2LLZhicsJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZ',
'hNmG2LjYp9mFJywn2KfZhNmB2LnZhNmKJywn2KfZhNmB2LHZgicsJ9in2YTZhtiq2YrYrNipJ10scm93c30pO1Iuc2lnbj1bJ9in2YTZgtin2KbZhSDYqNin',
'2YTYrNix2K8nLCfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfZhdiv2YrYsSDYp9mE2YXYrtin2LLZhiddfQogIGlmKHQ9PT0naW52Jyl7CiAgICBjb25zdCB5',
'bT11aS5wTW9udGg7CiAgICBpZih5bTwnMjAyNi0xMicpUi5zZWN0aW9ucy5wdXNoKHtoOifYp9mE2KzYsdivINin2YTYtNmH2LHZiiDYp9mE2YPYp9mF2YQg',
'2YrYqNiv2KMg2YXZhiDYr9mK2LPZhdio2LEgMjAyNiAo2LHYtdmK2K8g2KPZiNmEINin2YTZhdiv2KkgMzAg2YbZiNmB2YXYqNixKS4g2KfYrtiq2LEg2K/Z',
'itiz2YXYqNixINij2Ygg2KjYudiv2YcnLGhlYWRzOlsn4oCUJ10scm93czpbXX0pOwogICAgZWxzZXsKICAgICAgY29uc3QgQT17fSxnPWs9PkFba118fChB',
'W2tdPXtpbm46MCxvdXQ6MCxsYXRlcjowLGRtOjAsbGQ6MH0pOwogICAgICBmb3IoY29uc3QgeCBvZiBUWCl7Y29uc3QgbW89U3RyaW5nKHguZGF0ZSkuc2xp',
'Y2UoMCw3KSxhPWcoeC5pdGVtKyd8Jyt4LndoKSxlPShUWVBFU1t4LnR5cGVdPy5bMV18fDApKm51bSh4LnF0eSkscT1udW0oeC5xdHkpOwogICAgICAgIGlm',
'KG1vPnltKXthLmxhdGVyKz1lO2lmKHgudHlwZT09PSdEYW1hZ2VkIFJldHVybicpYS5sZCs9cTtpZih4LnR5cGU9PT0nRGFtYWdlZCBEaXNwb3NhbCcpYS5s',
'ZC09cX0KICAgICAgICBlbHNlIGlmKG1vPT09eW0pe2U+MD9hLmlubis9ZTphLm91dC09ZTtpZih4LnR5cGU9PT0nRGFtYWdlZCBSZXR1cm4nKWEuZG0rPXF9',
'fQogICAgICBjb25zdCByb3dzPVtdLHRvdD1bMCwwLDAsMCwwLDBdOwogICAgICBmb3IoY29uc3QgaSBvZiBpdGVtcylmb3IoY29uc3QgdyBvZiB3aHMpe2Nv',
'bnN0IHM9U1RbaS5pZCsnfCcrd10sYT1nKGkuaWQrJ3wnK3cpLGNsb3NlPXMuYXYtYS5sYXRlcixvcGVuPWNsb3NlLWEuaW5uK2Eub3V0LGRFbmQ9cy5kYW0t',
'YS5sZCx2PVtvcGVuLGEuaW5uLGEub3V0LGNsb3NlLGEuZG0sZEVuZF07CiAgICAgICAgaWYodWkucEFjdGl2ZSYmIXYuc29tZSh4PT54KSljb250aW51ZTt2',
'LmZvckVhY2goKHgsayk9PnRvdFtrXSs9eCk7cm93cy5wdXNoKFtpLmNvZGUsaS5uYW1lLGkudW5pdCx3LC4uLnYubWFwKGZtdCldKX0KICAgICAgcm93cy5w',
'dXNoKFsnJywn2KfZhNil2KzZhdin2YTZiicsJycsJycsLi4udG90Lm1hcChmbXQpXSk7CiAgICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2KfZhNis2LHYryDY',
'p9mE2YPYp9mF2YQgKCcrKHJvd3MubGVuZ3RoLTEpKycg2KjZhtivKSDigJQg2KfZhNix2LXZitivINin2YTYp9mB2KrYqtin2K3ZiiDZiNin2YTYrtiq2KfZ',
'hdmKINmH2Ygg2KfZhNmF2KrYp9itINmB2YLYtyAo2KjYr9mI2YYg2KfZhNiq2KfZhNmBKScsaGVhZHM6WyfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in',
'2YTZiNit2K/YqScsJ9in2YTZhdiu2LLZhicsJ9in2YTYsdi12YrYryDYp9mE2KfZgdiq2KrYp9it2YogKNio2K/ZiNmGINin2YTYqtin2YTZgSknLCfZiNin',
'2LHYrycsJ9i12KfYr9ixJywn2KfZhNix2LXZitivINin2YTYrtiq2KfZhdmKJywn2KrYp9mE2YEg2KfZhNi02YfYsScsJ9il2KzZhdin2YTZiiDYp9mE2KrY',
'p9mE2YEg2KLYrtixINin2YTYtNmH2LEnXSxyb3dzfSk7CiAgICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2KfZhNi52YbYp9i12LEg2KfZhNiq2KfZhNmB2Kkg',
'2K7ZhNin2YQg2KfZhNi02YfYsScsaGVhZHM6WyfYp9mE2KrYp9ix2YrYricsJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2K7YstmGJywn2KfZ',
'hNmD2YXZitipJywn2KfZhNiz2YrYsdmK2KfZhCcsJ9ix2YLZhSDYp9mE2KXYsNmGJywn2KfZhNmF2YjZgti5J10scm93czptdigpLmZpbHRlcihtPT5tLnR5',
'cGU9PT0nRGFtYWdlZCBSZXR1cm4nKS5tYXAobT0+W20uZGF0ZSxjZChtLml0ZW0pLG5tKG0uaXRlbSksbS53aHx8J+KAlCcsZm10KG0ucXR5KSxtLnNlcmlh',
'bHx8JycsbS5yZWZ8fCcnLG0ubG9jfHwnJ10pfSk7CiAgICB9CiAgICBSLnNpZ249WyfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfYp9mE2YXZh9mG2K/YsyDY',
'p9mE2YXYs9ik2YjZhCcsJ9mF2K/ZitixINin2YTZhdiu2KfYstmGJ107CiAgfQogIGlmKHQ9PT0nY3VzdG9keScpewogICAgY29uc3Qgb3Blbj1leHRyYS50',
'b29scy5maWx0ZXIoeD0+IXguYmFjayYmKCF1aS5wV2h8fHgud2g9PT11aS5wV2gpJiYoIXVpLnBQZXJzb258fHgud2hvPT09dWkucFBlcnNvbikpLHBlb3Bs',
'ZT1bLi4ubmV3IFNldChvcGVuLm1hcCh4PT54LndobykpXS5zb3J0KCk7CiAgICBSLnN1Yj0n2KrYp9ix2YrYriAnK3RvZGF5KCk7Ui5zaWduPVtdOwogICAg',
'Zm9yKGNvbnN0IHAgb2YgcGVvcGxlKVIuc2VjdGlvbnMucHVzaCh7aDon2KfZhNi52YfYr9ipINin2YTYtNiu2LXZitipOiAnK3AscGI6dHJ1ZSxoZWFkczpb',
'J9mFJywn2YPZiNivINin2YTYo9iv2KfYqScsJ9in2YTYo9iv2KfYqSAvINin2YTYrNmH2KfYsicsJ9in2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZiicsJ9in',
'2YTZhdiu2LLZhicsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScsJ9mF2YjYudivINin2YTYpdix2KzYp9i5Jywn2LHZgtmFINin2YTYpdiw2YYnXSxyb3dzOm9w',
'ZW4uZmlsdGVyKHg9Pngud2hvPT09cCkubWFwKCh4LGspPT5baysxLHguY29kZSx4Lm5hbWUseC5zZXJpYWwseC53aCx4LmRhdGUseC5kdWV8fCcnLHgucmVm',
'fHwnJ10pLHBsZWRnZTon2KPZgtixINij2YbYpyAnK3ArJyDYqNin2LPYqtmE2KfZhSDYp9mE2KPYr9mI2KfYqiDZiNin2YTZhdi52K/Yp9iqINin2YTZhdio',
'2YrZhtipINij2LnZhNin2Ycg2KjYrdin2YTYqSDYs9mE2YrZhdip2Iwg2YjYo9iq2LnZh9ivINio2KfZhNmF2K3Yp9mB2LjYqSDYudmE2YrZh9inINmI2KXY',
'udin2K/YqtmH2Kcg2LnZhtivINin2YTYt9mE2Kgg2KPZiCDYudmG2K8g2KfZhtiq2YfYp9ihINin2YTYudmF2YTYjCDZiNij2KrYrdmF2YQg2YXYs9ik2YjZ',
'hNmK2Kkg2YHZgtiv2YfYpyDYo9mIINiq2YTZgdmH2KcuJyxzaWduOlsn2KfZhNmF2LPYqtmE2YU6ICcrcCwn2KPZhdmK2YYg2KfZhNmF2K7YstmGJywn2KfZ',
'hNmF2YfZhtiv2LMg2KfZhNmF2LPYpNmI2YQnXX0pOwogICAgaWYoIXBlb3BsZS5sZW5ndGgpUi5zZWN0aW9ucy5wdXNoKHtoOifZhNinINiq2YjYrNivINi5',
'2YfYryDZhdmB2KrZiNit2KknLGhlYWRzOlsn4oCUJ10scm93czpbXX0pOwogIH0KICBpZih0PT09J21vbnRobHknKXsKICAgIGNvbnN0IE09bXYoKSxzdW09',
'KHcsdHlwZXMpPT5NLmZpbHRlcihtPT5tLndoPT09dyYmdHlwZXMuaW5jbHVkZXMobS50eXBlKSkucmVkdWNlKChzLG0pPT5zK251bShtLnF0eSksMCk7CiAg',
'ICBjb25zdCBsaW5lcz1bWyfYp9mE2LXYsdmBJyxbJ0lzc3VlJ11dLFsn2KfYs9iq2YTYp9mFINio2LbYp9i52KknLFsnUmVjZWlwdCcsJ1NoaXBtZW50IFJl',
'Y2VpcHQnXV0sWyfYqtit2YjZitmEINi12KfYr9ixJyxbJ1RyYW5zZmVyIE91dCddXSxbJ9iq2K3ZiNmK2YQg2YjYp9ix2K8nLFsnVHJhbnNmZXIgSW4nXV0s',
'WyfYpdix2KzYp9i5INiz2YTZitmFINmE2YTZhdiu2LLZhicsWydSZXR1cm4gdG8gU3RvY2snXV0sWyfYpdix2KzYp9i5INiq2KfZhNmBJyxbJ0RhbWFnZWQg',
'UmV0dXJuJ11dLFsn2KrYs9mI2YrYqSDYrNix2K8g2KjYp9mE2LLZitin2K/YqScsWydTdG9jayBBZGp1c3RtZW50ICgrKSddXSxbJ9iq2LPZiNmK2Kkg2KzY',
'sdivINio2KfZhNi52KzYsicsWydTdG9jayBBZGp1c3RtZW50ICgtKSddXV07CiAgICBSLnNlY3Rpb25zLnB1c2goe2g6J9mF2YTYrti1INin2YTYtNmH2LEg',
'KNmD2YXZitin2KopJyxoZWFkczpbJ9in2YTYqNmK2KfZhicsLi4ud2hzLCfYp9mE2KXYrNmF2KfZhNmKJ10scm93czpsaW5lcy5tYXAoKFtsLHR5XSk9Pntj',
'b25zdCBxPXdocy5tYXAodz0+c3VtKHcsdHkpKTtyZXR1cm5bbCwuLi5xLm1hcChmbXQpLGZtdChxLnJlZHVjZSgoYSxjKT0+YStjLDApKV19KX0pOwogICAg',
'Y29uc3QgdXNlZD17fTtNLmZpbHRlcihtPT5tLnR5cGU9PT0nSXNzdWUnKS5mb3JFYWNoKG09PnVzZWRbbS5pdGVtXT0odXNlZFttLml0ZW1dfHwwKStudW0o',
'bS5xdHkpKTsKICAgIGNvbnN0IHRvcD1PYmplY3QuZW50cmllcyh1c2VkKS5zb3J0KChhLGIpPT5iWzFdLWFbMV0pOwogICAgUi5zZWN0aW9ucy5wdXNoKHto',
'OifYo9mD2KvYsSDYp9mE2KPYtdmG2KfZgSDYtdix2YHZi9inJyxoZWFkczpbJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2LXYsdmI2YEnLCfY',
'p9mE2LHYtdmK2K8g2KfZhNit2KfZhNmKJywn2KfZhNit2KfZhNipINin2YTYrdin2YTZitipJ10scm93czp0b3Auc2xpY2UoMCwxNSkubWFwKChbaWQscV0p',
'PT57Y29uc3QgaT1CWVtpZF07cmV0dXJuW2NkKGlkKSxubShpZCksZm10KHEpLGk/Zm10KGF2KGlkLHVpLnBXaCkpOicnLGk/U05BTUVbc3RhdHVzKGksdWku',
'cFdoKV06JyddfSl9KTsKICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2KPYtdmG2KfZgSDYtdmP2LHZgdiqINiu2YTYp9mEINin2YTYtNmH2LEg2YjYsdi12YrY',
'r9mH2Kcg2KfZhNit2KfZhNmKINmG2KfZgti1JyxoZWFkczpbJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNix2LXZitivINin2YTYrdin2YTZiics',
'J9in2YTYrdivINin2YTYo9iv2YbZiSddLHJvd3M6dG9wLmZpbHRlcigoW2lkXSk9PkJZW2lkXSYmc3RhdHVzKEJZW2lkXSx1aS5wV2gpIT09J09LJykubWFw',
'KChbaWRdKT0+W2NkKGlkKSxubShpZCksZm10KGF2KGlkLHVpLnBXaCkpLGZtdChtaW5PZihCWVtpZF0pKV0pfSk7CiAgICBjb25zdCBwZW5kPVRYLmZpbHRl',
'cih4PT5TdHJpbmcoeC5kYXRlKS5zdGFydHNXaXRoKHVpLnBNb250aCkmJighdWkucFdofHx4LndoPT09dWkucFdoKSYmY2hlY2soeCkpOwogICAgUi5zZWN0',
'aW9ucy5wdXNoKHtoOifYrdix2YPYp9iqINiq2K3Yqtin2Kwg2YXYsdin2KzYudipJyxoZWFkczpbJ9in2YTYqtin2LHZitiuJywn2KfZhNit2LHZg9ipJywn',
'2KfZhNmI2LXZgScsJ9ix2YLZhSDYp9mE2KXYsNmGJywn2KfZhNmF2YTYp9it2LjYqSddLHJvd3M6cGVuZC5tYXAoeD0+W3guZGF0ZSx0bmFtZSh4LnR5cGUp',
'LG5tKHguaXRlbSkseC5yZWZ8fCcnLGNoZWNrKHgpXSl9KTsKICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2LnZh9ivINin2YTYo9iv2YjYp9iqINin2YTZhdmB',
'2KrZiNit2Kkg2K3Yp9mE2YrZi9inJyxoZWFkczpbJ9in2YTYo9iv2KfYqScsJ9in2YTZhdiz2KrZhNmFJywn2KfZhNmF2K7YstmGJywn2KrYp9ix2YrYriDY',
'p9mE2LXYsdmBJywn2YXZiNi52K8g2KfZhNil2LHYrNin2LknXSxyb3dzOmV4dHJhLnRvb2xzLmZpbHRlcih4PT4heC5iYWNrJiYoIXVpLnBXaHx8eC53aD09',
'PXVpLnBXaCkpLm1hcCh4PT5beC5uYW1lLHgud2hvLHgud2gseC5kYXRlLHguZHVlfHwnJ10pfSk7CiAgfQogIHJldHVybiBSOwp9CmNvbnN0IHRibD0oaGVh',
'ZHMscm93cyk9PmA8dGFibGU+PHRoZWFkPjx0cj4ke2hlYWRzLm1hcChoPT5gPHRoPiR7ZXNjKGgpfTwvdGg+YCkuam9pbignJyl9PC90cj48L3RoZWFkPjx0',
'Ym9keT4ke3Jvd3MubWFwKHI9PmA8dHI+JHtyLm1hcChjPT5gPHRkPiR7YyYmdHlwZW9mIGM9PT0nb2JqZWN0Jz8oUEhSRS50ZXN0KGMuaW1nKT9gPGltZyBj',
'bGFzcz0iY2kiIHNyYz0iJHtjLmltZ30iIGFsdD0iIj5gOicnKTpgPGJkaT4ke2VzYyhjKX08L2JkaT5gfTwvdGQ+YCkuam9pbignJyl9PC90cj5gKS5qb2lu',
'KCcnKXx8YDx0cj48dGQgY29sc3Bhbj0iJHtoZWFkcy5sZW5ndGh9Ij7ZhNinINiq2YjYrNivINio2YrYp9mG2KfYqjwvdGQ+PC90cj5gfTwvdGJvZHk+PC90',
'YWJsZT5gOwpjb25zdCBwYXBlcj1SPT5gPGRpdiBjbGFzcz0icGFwZXIiPjxkaXYgY2xhc3M9InBoIj48ZGl2PjxiIHN0eWxlPSJmb250LXNpemU6MThweCI+',
'JHtlc2MoYnJhbmQuY29tcGFueSl9PC9iPjxkaXYgc3R5bGU9ImZvbnQtc2l6ZToxNnB4Ij4ke2VzYyhSLnRpdGxlKX08L2Rpdj48ZGl2PiR7ZXNjKFIuc3Vi',
'KX08L2Rpdj48L2Rpdj4ke2JyYW5kLmxvZ28/YDxpbWcgc3JjPSIke2JyYW5kLmxvZ299IiBhbHQ9IiI+YDonJ308L2Rpdj4ke1Iuc2VjdGlvbnMubWFwKHM9',
'PmA8ZGl2IGNsYXNzPSJzZWMgJHtzLnBiPydwYic6Jyd9Ij48aDM+JHtlc2Mocy5oKX08L2gzPiR7dGJsKHMuaGVhZHMscy5yb3dzKX0ke3MucGxlZGdlP2A8',
'cD4ke2VzYyhzLnBsZWRnZSl9PC9wPmA6Jyd9JHtzLnNpZ24/YDxkaXYgY2xhc3M9InNpZ24iPiR7cy5zaWduLm1hcCh4PT5gPGRpdj4ke2VzYyh4KX08L2Rp',
'dj5gKS5qb2luKCcnKX08L2Rpdj5gOicnfTwvZGl2PmApLmpvaW4oJycpfSR7Ui5zaWduLmxlbmd0aD9gPGRpdiBjbGFzcz0ic2lnbiI+JHtSLnNpZ24ubWFw',
'KHM9PmA8ZGl2PiR7ZXNjKHMpfTwvZGl2PmApLmpvaW4oJycpfTwvZGl2PmA6Jyd9PC9kaXY+YDsKVklFV1MucHJpbnQ9KCk9PnsKICBjb25zdCB0PXVpLnBU',
'eXBlLGRhdGVkPURBVEVELmluY2x1ZGVzKHQpLGxvYz10PT09J3NoZWV0JyxwZW9wbGU9Wy4uLm5ldyBTZXQoZXh0cmEudG9vbHMuZmlsdGVyKHg9PiF4LmJh',
'Y2spLm1hcCh4PT54LndobykpXS5zb3J0KCk7CiAgcmV0dXJuIGA8ZGl2IGNsYXNzPSJjYXJkIGdyaWQiPjxkaXYgY2xhc3M9ImZvcm0iPjxsYWJlbD7ZhtmI',
'2Lkg2KfZhNmI2LHZgtipPHNlbGVjdCBpZD0icFR5cGUiPiR7T2JqZWN0LmVudHJpZXMoUFRZUEVTKS5tYXAoKFtrLHZdKT0+YDxvcHRpb24gdmFsdWU9IiR7',
'a30iICR7dD09PWs/J3NlbGVjdGVkJzonJ30+JHt2fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+JHtkYXRlZD9gPGxhYmVsPtin2YTY',
'tNmH2LE8c2VsZWN0IGlkPSJwTW9udGgiPiR7bW9udGhMaXN0KCkubWFwKG09PmA8b3B0aW9uIHZhbHVlPSIke219IiAke209PT11aS5wTW9udGg/J3NlbGVj',
'dGVkJzonJ30+JHttb250aE5hbWUobSl9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD5gOicnfTxsYWJlbD7Yp9mE2YXYrtiy2YYke3do',
'U2VsKCdwV2gnLHVpLnBXaCx0cnVlKX08L2xhYmVsPiR7bG9jP2A8bGFiZWw+2KrYtdmB2YrYqSDYqNin2YTZhdmI2YLYuTxpbnB1dCBpZD0icExvYyIgdmFs',
'dWU9IiR7ZXNjKHVpLnBMb2MpfSIgcGxhY2Vob2xkZXI9IlNlY3Rpb24oRikiPjwvbGFiZWw+YDonJ30ke3Q9PT0nY3VzdG9keSc/YDxsYWJlbD7Yp9mE2LTY',
'rti1PHNlbGVjdCBpZD0icFBlcnNvbiI+PG9wdGlvbiB2YWx1ZT0iIj7Zg9mEINij2LXYrdin2Kgg2KfZhNi52YfYr9ipPC9vcHRpb24+JHtwZW9wbGUubWFw',
'KHA9PmA8b3B0aW9uICR7cD09PXVpLnBQZXJzb24/J3NlbGVjdGVkJzonJ30+JHtlc2MocCl9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJl',
'bD5gOicnfTwvZGl2PgogICR7dD09PSdpbnYnP2A8bGFiZWwgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48aW5wdXQgdHlwZT0iY2hlY2tib3giIGlkPSJwQWN0',
'aXZlIiBzdHlsZT0id2lkdGg6YXV0byIgJHt1aS5wQWN0aXZlPydjaGVja2VkJzonJ30+INin2YTYo9i12YbYp9mBINin2YTZhNmKINmE2YfYpyDYsdi12YrY',
'ryDYo9mIINit2LHZg9ipINmB2YLYtzwvbGFiZWw+YDonJ30KICAke3Q9PT0nc2hlZXQnP2A8bGFiZWwgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48aW5wdXQg',
'dHlwZT0iY2hlY2tib3giIGlkPSJibGluZCIgc3R5bGU9IndpZHRoOmF1dG8iICR7dWkuYmxpbmQ/J2NoZWNrZWQnOicnfT4g2KzYsdivINij2LnZhdmJICjZ',
'hdmGINi62YrYsSDZhdinINmK2LjZh9ixINix2LXZitivINin2YTZhti42KfZhSk8L2xhYmVsPmA6Jyd9CiAgPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFy',
'Z2luLXRvcDoxMnB4Ij4ke3dpbmRvdy5jbGF1ZGU/Jyc6JzxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJwcmludCI+2LfYqNin2LnYqSAvINit',
'2YHYuCBQREY8L2J1dHRvbj4nfTxidXR0b24gY2xhc3M9ImJ0biAke3dpbmRvdy5jbGF1ZGU/J3ByaSc6Jyd9IiBkYXRhLWFjdD0id29yZCI+2KrZhtiy2YrZ',
'hCBXb3JkPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY29weSI+2YbYs9iuINmE2YTYtdmC2Ycg2YHZiiBXb3JkPC9idXR0b24+PGJ1',
'dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0ieGxzIj7YqtmG2LLZitmEIEV4Y2VsIChDU1YpPC9idXR0b24+PC9kaXY+PC9kaXY+JHtwYXBlcihidWlsZFJl',
'cG9ydCgpKX1gOwp9OwpmdW5jdGlvbiBjb3B5UmVwb3J0KCl7Y29uc3QgZWw9JCgnI2RsZ1tvcGVuXSAucGFwZXInKXx8JCgnLnBhcGVyJykscj1kb2N1bWVu',
'dC5jcmVhdGVSYW5nZSgpO3Iuc2VsZWN0Tm9kZUNvbnRlbnRzKGVsKTtjb25zdCBzPWdldFNlbGVjdGlvbigpO3MucmVtb3ZlQWxsUmFuZ2VzKCk7cy5hZGRS',
'YW5nZShyKTtsZXQgb2s9ZmFsc2U7dHJ5e29rPWRvY3VtZW50LmV4ZWNDb21tYW5kKCdjb3B5Jyl9Y2F0Y2goZSl7fXMucmVtb3ZlQWxsUmFuZ2VzKCk7dG9h',
'c3Qob2s/J9iq2YUg2KfZhNmG2LPYri4g2KfZhNi12YLZhyDZgdmKIFdvcmQnOifYqti52LDYsSDYp9mE2YbYs9iuLiDYrdiv2K8g2KfZhNis2K/ZiNmEINmI',
'2KfZhtiz2K7ZhyDZitiv2YjZitmL2KcnKX0KZnVuY3Rpb24gZG9QcmludChSKXtsZXQgcD0kKCcjcHJpbnQnKTtpZighcCl7cD1kb2N1bWVudC5jcmVhdGVF',
'bGVtZW50KCdkaXYnKTtwLmlkPSdwcmludCc7ZG9jdW1lbnQuYm9keS5hcHBlbmRDaGlsZChwKX1wLmlubmVySFRNTD1wYXBlcihSfHxidWlsZFJlcG9ydCgp',
'KTtzZXRUaW1lb3V0KCgpPT53aW5kb3cucHJpbnQoKSwxNTApfQpmdW5jdGlvbiBkb0Nzdigpe2NvbnN0IFI9YnVpbGRSZXBvcnQoKSxyb3dzPVtbYnJhbmQu',
'Y29tcGFueV0sW1IudGl0bGUsUi5zdWJdXTtmb3IoY29uc3QgcyBvZiBSLnNlY3Rpb25zKXJvd3MucHVzaChbXSxbcy5oXSxzLmhlYWRzLC4uLnMucm93cyk7',
'Y3N2KHVpLnBUeXBlKyctJyt1aS5wTW9udGgrJy5jc3YnLHJvd3MubWFwKHI9PnIubWFwKGM9PnR5cGVvZiBjIT09J3N0cmluZyc/YzovXi0/KFsxLTldXGR7',
'MCwyfSgsXGR7M30pK3xbMS05XVxkKnwwKShcLlxkKyk/JC8udGVzdChjKT9OdW1iZXIoYy5yZXBsYWNlKC8sL2csJycpKTpCQkwudChjKSkpKX0KCi8qIGEg',
'c21hbGwgLmRvY3ggd3JpdGVyOiBhIFpJUCB3aXRoIHN0b3JlZCBlbnRyaWVzICovCmNvbnN0IENSQz1BcnJheS5mcm9tKHtsZW5ndGg6MjU2fSwoXyxuKT0+',
'e2xldCBjPW47Zm9yKGxldCBrPTA7azw4O2srKyljPWMmMT8weEVEQjg4MzIwXihjPj4+MSk6Yz4+PjE7cmV0dXJuIGM+Pj4wfSk7CmZ1bmN0aW9uIHppcChm',
'aWxlcyl7CiAgY29uc3QgZW5jPW5ldyBUZXh0RW5jb2RlcigpLHBhcnRzPVtdLGRpcj1bXTtsZXQgb2ZmPTA7CiAgY29uc3QgdT0obixsZW4pPT5BcnJheS5m',
'cm9tKHtsZW5ndGg6bGVufSwoXyxpKT0+KG4+Pj4oOCppKSkmMjU1KTsKICBmb3IoY29uc3RbbmFtZSxjb250ZW50XW9mIGZpbGVzKXsKICAgIGNvbnN0IG5i',
'PWVuYy5lbmNvZGUobmFtZSksZGF0YT10eXBlb2YgY29udGVudD09PSdzdHJpbmcnP2VuYy5lbmNvZGUoY29udGVudCk6Y29udGVudDtsZXQgYz1+MDtmb3Io',
'Y29uc3QgeCBvZiBkYXRhKWM9Q1JDWyhjXngpJjI1NV1eKGM+Pj44KTtjPX5jPj4+MDsKICAgIGNvbnN0IGNvbW1vbj1bLi4udSgyMCwyKSwuLi51KDB4ODAw',
'LDIpLC4uLnUoMCwyKSwuLi51KDAsMiksLi4udSgweDVCOTEsMiksLi4udShjLDQpLC4uLnUoZGF0YS5sZW5ndGgsNCksLi4udShkYXRhLmxlbmd0aCw0KSwu',
'Li51KG5iLmxlbmd0aCwyKSwuLi51KDAsMildOwogICAgY29uc3QgbG9jYWw9bmV3IFVpbnQ4QXJyYXkoWy4uLnUoMHgwNDAzNGI1MCw0KSwuLi5jb21tb25d',
'KTtwYXJ0cy5wdXNoKGxvY2FsLG5iLGRhdGEpOwogICAgZGlyLnB1c2gobmV3IFVpbnQ4QXJyYXkoWy4uLnUoMHgwMjAxNGI1MCw0KSwuLi51KDIwLDIpLC4u',
'LmNvbW1vbiwuLi51KDAsMiksLi4udSgwLDIpLC4uLnUoMCwyKSwuLi51KDAsNCksLi4udShvZmYsNCldKSxuYik7CiAgICBvZmYrPWxvY2FsLmxlbmd0aCtu',
'Yi5sZW5ndGgrZGF0YS5sZW5ndGg7CiAgfQogIGNvbnN0IHNpemU9ZGlyLnJlZHVjZSgocyxhKT0+cythLmxlbmd0aCwwKTsKICByZXR1cm4gbmV3IEJsb2Io',
'Wy4uLnBhcnRzLC4uLmRpcixuZXcgVWludDhBcnJheShbLi4udSgweDA2MDU0YjUwLDQpLC4uLnUoMCw0KSwuLi51KGZpbGVzLmxlbmd0aCwyKSwuLi51KGZp',
'bGVzLmxlbmd0aCwyKSwuLi51KHNpemUsNCksLi4udShvZmYsNCksLi4udSgwLDIpXSldLHt0eXBlOidhcHBsaWNhdGlvbi92bmQub3BlbnhtbGZvcm1hdHMt',
'b2ZmaWNlZG9jdW1lbnQud29yZHByb2Nlc3NpbmdtbC5kb2N1bWVudCd9KTsKfQpjb25zdCB4bWw9cz0+ZXNjKFN0cmluZyhzPz8nJykucmVwbGFjZSgvW1x4',
'MDAtXHgwOFx4MEJceDBDXHgwRS1ceDFGXS9nLCcnKSk7CmFzeW5jIGZ1bmN0aW9uIGRvV29yZChSMCxmbmFtZSl7CiAgY29uc3QgUj1SMHx8YnVpbGRSZXBv',
'cnQoKSxlbj1CQkwubGFuZz09PSdlbicsYmlkaT1lbj8nJzonPHc6YmlkaS8+JzsKICBjb25zdCBydW49KHQsc3osYm9sZCk9Pnt0PUJCTC50KFN0cmluZyh0',
'Pz8nJykpO2NvbnN0IGFyPS9bXHUwNjAwLVx1MDZGRl0vLnRlc3QodCk7cmV0dXJuIGA8dzpyPjx3OnJQcj48dzpyRm9udHMgdzphc2NpaT0iQ2FsaWJyaSIg',
'dzpoQW5zaT0iQ2FsaWJyaSIgdzpjcz0iQXJpYWwiLz4ke2JvbGQ/Jzx3OmIvPjx3OmJDcy8+JzonJ308dzpzeiB3OnZhbD0iJHtzen0iLz48dzpzekNzIHc6',
'dmFsPSIke3N6fSIvPiR7YXI/Jzx3OnJ0bC8+JzonJ308L3c6clByPjx3OnQgeG1sOnNwYWNlPSJwcmVzZXJ2ZSI+JHt4bWwodCl9PC93OnQ+PC93OnI+YH07',
'CiAgY29uc3QgcGFyYT0odCxzej0yMCxib2xkPWZhbHNlKT0+YDx3OnA+PHc6cFByPiR7YmlkaX08dzpzcGFjaW5nIHc6YWZ0ZXI9IjYwIi8+PC93OnBQcj4k',
'e3J1bih0LHN6LGJvbGQpfTwvdzpwPmA7CiAgY29uc3QgYm9yZGVyPVsndG9wJywnbGVmdCcsJ2JvdHRvbScsJ3JpZ2h0JywnaW5zaWRlSCcsJ2luc2lkZVYn',
'XS5tYXAocz0+YDx3OiR7c30gdzp2YWw9InNpbmdsZSIgdzpzej0iNCIgdzpjb2xvcj0iODA4MDgwIi8+YCkuam9pbignJyk7CiAgY29uc3QgSD0naHR0cDon',
'KycvJysnL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL2RyYXdpbmdtbC8yMDA2Lyc7CiAgY29uc3QgaW1ncz1bXTtmb3IoY29uc3QgcyBvZiBSLnNlY3Rp',
'b25zKWZvcihjb25zdCByIG9mIHMucm93cylmb3IoY29uc3QgYyBvZiByKWlmKGMmJnR5cGVvZiBjPT09J29iamVjdCcmJlBIUkUudGVzdChjLmltZykpe2Nv',
'bnN0IGltPW5ldyBJbWFnZSgpO2ltLnNyYz1jLmltZzthd2FpdCBpbS5kZWNvZGUoKTtjLms9J3JJbWcnK2ltZ3MubGVuZ3RoO2Mudz1pbS53aWR0aDtjLmg9',
'aW0uaGVpZ2h0O2MuYnl0ZXM9VWludDhBcnJheS5mcm9tKGF0b2IoYy5pbWcuc3BsaXQoJywnKVsxXSkseD0+eC5jaGFyQ29kZUF0KDApKTtpbWdzLnB1c2go',
'Yyl9CiAgY29uc3QgcGljPWM9PntsZXQgY3k9OTAwMDAwLGN4PU1hdGgucm91bmQoY3kqYy53L2MuaCk7aWYoY3g+MTUwMDAwMCl7Y3g9MTUwMDAwMDtjeT1N',
'YXRoLnJvdW5kKGN4KmMuaC9jLncpfWNvbnN0IG49aW1ncy5pbmRleE9mKGMpO3JldHVybiBgPHc6cD48dzpyPjx3OmRyYXdpbmc+PHdwOmlubGluZT48d3A6',
'ZXh0ZW50IGN4PSIke2N4fSIgY3k9IiR7Y3l9Ii8+PHdwOmRvY1ByIGlkPSIke24rMTB9IiBuYW1lPSJwJHtufSIvPjxhOmdyYXBoaWM+PGE6Z3JhcGhpY0Rh',
'dGEgdXJpPSIke0h9cGljdHVyZSI+PHBpYzpwaWM+PHBpYzpudlBpY1ByPjxwaWM6Y052UHIgaWQ9IiR7bisxMH0iIG5hbWU9InAke259LmpwZyIvPjxwaWM6',
'Y052UGljUHIvPjwvcGljOm52UGljUHI+PHBpYzpibGlwRmlsbD48YTpibGlwIHI6ZW1iZWQ9IiR7Yy5rfSIvPjxhOnN0cmV0Y2g+PGE6ZmlsbFJlY3QvPjwv',
'YTpzdHJldGNoPjwvcGljOmJsaXBGaWxsPjxwaWM6c3BQcj48YTp4ZnJtPjxhOm9mZiB4PSIwIiB5PSIwIi8+PGE6ZXh0IGN4PSIke2N4fSIgY3k9IiR7Y3l9',
'Ii8+PC9hOnhmcm0+PGE6cHJzdEdlb20gcHJzdD0icmVjdCIvPjwvcGljOnNwUHI+PC9waWM6cGljPjwvYTpncmFwaGljRGF0YT48L2E6Z3JhcGhpYz48L3dw',
'OmlubGluZT48L3c6ZHJhd2luZz48L3c6cj48L3c6cD5gfTsKICBjb25zdCB0YWJsZT0oaGVhZHMscm93cyx0YWxsKT0+YDx3OnRibD48dzp0YmxQcj4ke2Vu',
'PycnOic8dzpiaWRpVmlzdWFsLz4nfTx3OnRibFcgdzp3PSI1MDAwIiB3OnR5cGU9InBjdCIvPjx3OnRibEJvcmRlcnM+JHtib3JkZXJ9PC93OnRibEJvcmRl',
'cnM+PC93OnRibFByPjx3OnRibEdyaWQ+JHtoZWFkcy5tYXAoKCk9PmA8dzpncmlkQ29sIHc6dz0iJHtNYXRoLmZsb29yKDE1MDAwL2hlYWRzLmxlbmd0aCl9',
'Ii8+YCkuam9pbignJyl9PC93OnRibEdyaWQ+JHtbaGVhZHMsLi4uKHJvd3MubGVuZ3RoP3Jvd3M6W2hlYWRzLm1hcCgoXyxpKT0+aT8nJzon2YTYpyDYqtmI',
'2KzYryDYqNmK2KfZhtin2KonKV0pXS5tYXAoKHIsaSk9PmA8dzp0cj4ke2k/KHRhbGw/Jzx3OnRyUHI+PHc6dHJIZWlnaHQgdzp2YWw9IjExMDAiIHc6aFJ1',
'bGU9ImF0TGVhc3QiLz48L3c6dHJQcj4nOicnKTonPHc6dHJQcj48dzp0YmxIZWFkZXIvPjwvdzp0clByPid9JHtyLm1hcChjPT5gPHc6dGM+PHc6dGNQcj4k',
'e2k/Jyc6Jzx3OnNoZCB3OnZhbD0iY2xlYXIiIHc6ZmlsbD0iRTdFOUVFIi8+J308L3c6dGNQcj4ke2MmJnR5cGVvZiBjPT09J29iamVjdCc/KGMuaz9waWMo',
'Yyk6Jzx3OnAvPicpOmA8dzpwPjx3OnBQcj4ke2JpZGl9PC93OnBQcj4ke3J1bihjLDE2LCFpKX08L3c6cD5gfTwvdzp0Yz5gKS5qb2luKCcnKX08L3c6dHI+',
'YCkuam9pbignJyl9PC93OnRibD5gOwogIGxldCBsb2dvPScnLGZpbGVzPVtdOwogIGlmKGJyYW5kLmxvZ28pewogICAgY29uc3QgaW1nPW5ldyBJbWFnZSgp',
'O2ltZy5zcmM9YnJhbmQubG9nbzthd2FpdCBpbWcuZGVjb2RlKCk7CiAgICBjb25zdCBjeT02NDAwMDAsY3g9TWF0aC5taW4oMjQwMDAwMCxNYXRoLnJvdW5k',
'KGN5KmltZy53aWR0aC9pbWcuaGVpZ2h0KSk7CiAgICBmaWxlcy5wdXNoKFsnd29yZC9tZWRpYS9sb2dvLnBuZycsVWludDhBcnJheS5mcm9tKGF0b2IoYnJh',
'bmQubG9nby5zcGxpdCgnLCcpWzFdKSxjPT5jLmNoYXJDb2RlQXQoMCkpXSk7CiAgICBsb2dvPWA8dzpwPjx3OnI+PHc6ZHJhd2luZz48d3A6aW5saW5lPjx3',
'cDpleHRlbnQgY3g9IiR7Y3h9IiBjeT0iJHtjeX0iLz48d3A6ZG9jUHIgaWQ9IjEiIG5hbWU9ImxvZ28iLz48YTpncmFwaGljPjxhOmdyYXBoaWNEYXRhIHVy',
'aT0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvZHJhd2luZ21sLzIwMDYvcGljdHVyZSI+PHBpYzpwaWM+PHBpYzpudlBpY1ByPjxwaWM6',
'Y052UHIgaWQ9IjEiIG5hbWU9ImxvZ28ucG5nIi8+PHBpYzpjTnZQaWNQci8+PC9waWM6bnZQaWNQcj48cGljOmJsaXBGaWxsPjxhOmJsaXAgcjplbWJlZD0i',
'ckxvZ28iLz48YTpzdHJldGNoPjxhOmZpbGxSZWN0Lz48L2E6c3RyZXRjaD48L3BpYzpibGlwRmlsbD48cGljOnNwUHI+PGE6eGZybT48YTpvZmYgeD0iMCIg',
'eT0iMCIvPjxhOmV4dCBjeD0iJHtjeH0iIGN5PSIke2N5fSIvPjwvYTp4ZnJtPjxhOnByc3RHZW9tIHByc3Q9InJlY3QiLz48L3BpYzpzcFByPjwvcGljOnBp',
'Yz48L2E6Z3JhcGhpY0RhdGE+PC9hOmdyYXBoaWM+PC93cDppbmxpbmU+PC93OmRyYXdpbmc+PC93OnI+PC93OnA+YDsKICB9CiAgY29uc3QgYm9keT1sb2dv',
'K3BhcmEoYnJhbmQuY29tcGFueSwzMix0cnVlKStwYXJhKFIudGl0bGUsMjgsdHJ1ZSkrcGFyYShSLnN1YikrUi5zZWN0aW9ucy5tYXAoKHMsaSk9PihzLnBi',
'JiZpPyc8dzpwPjx3OnI+PHc6YnIgdzp0eXBlPSJwYWdlIi8+PC93OnI+PC93OnA+JzonJykrcGFyYShzLmgsMjIsdHJ1ZSkrdGFibGUocy5oZWFkcyxzLnJv',
'd3MpKyhzLnBsZWRnZT9wYXJhKHMucGxlZGdlKTonJykrKHMuc2lnbj9wYXJhKCcnKStwYXJhKCcnKSt0YWJsZShzLnNpZ24sW3Muc2lnbi5tYXAoKCk9Picg',
'JyldLDEpOicnKSkuam9pbignJykrKFIuc2lnbi5sZW5ndGg/cGFyYSgnJykrcGFyYSgnJykrdGFibGUoUi5zaWduLFtSLnNpZ24ubWFwKCgpPT4nICcpXSwx',
'KTonJyk7CiAgY29uc3QgcmVscz0obGlzdCk9PmA8P3htbCB2ZXJzaW9uPSIxLjAiIGVuY29kaW5nPSJVVEYtOCIgc3RhbmRhbG9uZT0ieWVzIj8+PFJlbGF0',
'aW9uc2hpcHMgeG1sbnM9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL3BhY2thZ2UvMjAwNi9yZWxhdGlvbnNoaXBzIj4ke2xpc3R9PC9S',
'ZWxhdGlvbnNoaXBzPmA7CiAgaW1ncy5mb3JFYWNoKGM9PmZpbGVzLnB1c2goWyd3b3JkL21lZGlhLycrYy5rKycuanBnJyxjLmJ5dGVzXSkpOwogIGZpbGVz',
'LnVuc2hpZnQoWydbQ29udGVudF9UeXBlc10ueG1sJywnPD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/PjxU',
'eXBlcyB4bWxucz0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvcGFja2FnZS8yMDA2L2NvbnRlbnQtdHlwZXMiPjxEZWZhdWx0IEV4dGVu',
'c2lvbj0icmVscyIgQ29udGVudFR5cGU9ImFwcGxpY2F0aW9uL3ZuZC5vcGVueG1sZm9ybWF0cy1wYWNrYWdlLnJlbGF0aW9uc2hpcHMreG1sIi8+PERlZmF1',
'bHQgRXh0ZW5zaW9uPSJ4bWwiIENvbnRlbnRUeXBlPSJhcHBsaWNhdGlvbi94bWwiLz48RGVmYXVsdCBFeHRlbnNpb249InBuZyIgQ29udGVudFR5cGU9Imlt',
'YWdlL3BuZyIvPjxEZWZhdWx0IEV4dGVuc2lvbj0ianBnIiBDb250ZW50VHlwZT0iaW1hZ2UvanBlZyIvPjxPdmVycmlkZSBQYXJ0TmFtZT0iL3dvcmQvZG9j',
'dW1lbnQueG1sIiBDb250ZW50VHlwZT0iYXBwbGljYXRpb24vdm5kLm9wZW54bWxmb3JtYXRzLW9mZmljZWRvY3VtZW50LndvcmRwcm9jZXNzaW5nbWwuZG9j',
'dW1lbnQubWFpbit4bWwiLz48L1R5cGVzPiddLAogICAgWydfcmVscy8ucmVscycscmVscygnPFJlbGF0aW9uc2hpcCBJZD0icklkMSIgVHlwZT0iaHR0cDpc',
'L1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNoaXBzL29mZmljZURvY3VtZW50IiBUYXJnZXQ9Indv',
'cmQvZG9jdW1lbnQueG1sIi8+JyldLAogICAgWyd3b3JkL19yZWxzL2RvY3VtZW50LnhtbC5yZWxzJyxyZWxzKGltZ3MubWFwKGM9PmA8UmVsYXRpb25zaGlw',
'IElkPSIke2Mua30iIFR5cGU9IiR7SH0uLi9vZmZpY2VEb2N1bWVudC8yMDA2L3JlbGF0aW9uc2hpcHMvaW1hZ2UiIFRhcmdldD0ibWVkaWEvJHtjLmt9Lmpw',
'ZyIvPmApLmpvaW4oJycpKyhicmFuZC5sb2dvPyc8UmVsYXRpb25zaGlwIElkPSJyTG9nbyIgVHlwZT0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0',
'cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNoaXBzL2ltYWdlIiBUYXJnZXQ9Im1lZGlhL2xvZ28ucG5nIi8+JzonJykpIF0sCiAgICBbJ3dv',
'cmQvZG9jdW1lbnQueG1sJyxgPD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pjx3OmRvY3VtZW50IHhtbG5z',
'Onc9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL3dvcmRwcm9jZXNzaW5nbWwvMjAwNi9tYWluIiB4bWxuczpyPSJodHRwOlwvXC9zY2hl',
'bWFzLm9wZW54bWxmb3JtYXRzLm9yZy9vZmZpY2VEb2N1bWVudC8yMDA2L3JlbGF0aW9uc2hpcHMiIHhtbG5zOndwPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54',
'bWxmb3JtYXRzLm9yZy9kcmF3aW5nbWwvMjAwNi93b3JkcHJvY2Vzc2luZ0RyYXdpbmciIHhtbG5zOmE9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1h',
'dHMub3JnL2RyYXdpbmdtbC8yMDA2L21haW4iIHhtbG5zOnBpYz0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvZHJhd2luZ21sLzIwMDYv',
'cGljdHVyZSI+PHc6Ym9keT4ke2JvZHl9PHc6c2VjdFByPjx3OnBnU3ogdzp3PSIxNjgzOCIgdzpoPSIxMTkwNiIgdzpvcmllbnQ9ImxhbmRzY2FwZSIvPjx3',
'OnBnTWFyIHc6dG9wPSI3MjAiIHc6cmlnaHQ9IjcyMCIgdzpib3R0b209IjcyMCIgdzpsZWZ0PSI3MjAiIHc6aGVhZGVyPSIzNjAiIHc6Zm9vdGVyPSIzNjAi',
'IHc6Z3V0dGVyPSIwIi8+JHtiaWRpfTwvdzpzZWN0UHI+PC93OmJvZHk+PC93OmRvY3VtZW50PmBdKTsKICBzYXZlKGZuYW1lfHx1aS5wVHlwZSsnLScrKERB',
'VEVELmluY2x1ZGVzKHVpLnBUeXBlKT91aS5wTW9udGg6dG9kYXkoKSkrJy5kb2N4Jyx6aXAoZmlsZXMpKTsKfQoKLyogLS0tLS0tLS0tLSBjdXN0b2R5IGZv',
'cm1zIChtdWx0aS1pdGVtLCB3aXRoIHBob3RvcyBhbmQgc2lnbmF0dXJlcykgLS0tLS0tLS0tLSAqLwpjb25zdCBQSD17fSxQSFJFPS9eZGF0YTppbWFnZVwv',
'anBlZztiYXNlNjQsW0EtWmEtejAtOStcLz1dKyQvOwphc3luYyBmdW5jdGlvbiBwdXRQaG90byhpZCxkYXRhKXsKICBQSFtpZF09ZGF0YTsKICBpZihHUyly',
'ZXR1cm4gY2FsbCgnc2F2ZVBob3RvJyxbaWQsZGF0YV0pLnRoZW4oKCk9PnRydWUsZmFpbCk7CiAgaWYob25saW5lKXt0cnl7YXdhaXQgZGIuZG9jKCdjcGhv',
'dG9zLycraWQpLnNldCh7ZDpkYXRhfSk7cmV0dXJuIHRydWV9Y2F0Y2goZSl7dG9hc3QoJ9ix2YHYuSDYp9mE2LXZiNix2Kkg2YTZhSDZitiq2YUuINiq2KPZ',
'g9ivINmF2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE2KrYudiv2YrZhCcpO3JldHVybiBmYWxzZX19CiAgdHJ5e2NvbnN0IG09',
'SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItY3BoJyl8fCd7fScpO21baWRdPWRhdGE7bG9jYWxTdG9yYWdlLnNldEl0ZW0oJ2JiLWNwaCcs',
'SlNPTi5zdHJpbmdpZnkobSkpO3JldHVybiB0cnVlfWNhdGNoKGUpe3RvYXN0KCfZhdiz2KfYrdipINin2YTZhdiq2LXZgditINmF2YXYqtmE2KbYqdiMINin',
'2YTYtdmI2LHYqSDZhNmFINiq2Y/YrdmB2LgnKTtyZXR1cm4gZmFsc2V9Cn0KYXN5bmMgZnVuY3Rpb24gZ2V0UGhvdG8oaWQpewogIGlmKCFpZClyZXR1cm4n',
'JztpZihQSFtpZF0pcmV0dXJuIFBIW2lkXTtsZXQgZD0nJzsKICB0cnl7aWYoR1MpZD0oKGF3YWl0IGNhbGwoJ2dldFBob3RvcycsW1tpZF1dKSl8fHt9KVtp',
'ZF18fCcnO2Vsc2UgaWYob25saW5lKWQ9KGF3YWl0IGRiLmRvYygnY3Bob3Rvcy8nK2lkKS5nZXQoKSkuZGF0YSgpPy5kfHwnJztlbHNlIGQ9SlNPTi5wYXJz',
'ZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItY3BoJyl8fCd7fScpW2lkXXx8Jyd9Y2F0Y2goZSl7fQogIGlmKFBIUkUudGVzdChkKSYmZC5sZW5ndGg8PTYw',
'MDAwKVBIW2lkXT1kO3JldHVybiBQSFtpZF18fCcnOwp9CmNvbnN0IHBob3RvU21hbGw9ZmlsZT0+bmV3IFByb21pc2UoKG9rLG5vKT0+e2NvbnN0IGltZz1u',
'ZXcgSW1hZ2UoKSx1cmw9VVJMLmNyZWF0ZU9iamVjdFVSTChmaWxlKTsKICBpbWcub25sb2FkPSgpPT57bGV0IG1heD01MjAscT0uNzIsb3V0PScnO2Zvcihs',
'ZXQgbj0wO248ODtuKyspe2NvbnN0IGs9TWF0aC5taW4oMSxtYXgvTWF0aC5tYXgoaW1nLndpZHRoLGltZy5oZWlnaHQpKSxjPWRvY3VtZW50LmNyZWF0ZUVs',
'ZW1lbnQoJ2NhbnZhcycpO2Mud2lkdGg9TWF0aC5tYXgoMSxpbWcud2lkdGgqa3wwKTtjLmhlaWdodD1NYXRoLm1heCgxLGltZy5oZWlnaHQqa3wwKTtjb25z',
'dCBnPWMuZ2V0Q29udGV4dCgnMmQnKTtnLmZpbGxTdHlsZT0nI2ZmZic7Zy5maWxsUmVjdCgwLDAsYy53aWR0aCxjLmhlaWdodCk7Zy5kcmF3SW1hZ2UoaW1n',
'LDAsMCxjLndpZHRoLGMuaGVpZ2h0KTtvdXQ9Yy50b0RhdGFVUkwoJ2ltYWdlL2pwZWcnLHEpO2lmKG91dC5sZW5ndGg8PTQ0MDAwKWJyZWFrO21heD1tYXgq',
'Ljg1fDA7cT1NYXRoLm1heCguNCxxLS4wNil9VVJMLnJldm9rZU9iamVjdFVSTCh1cmwpO291dC5sZW5ndGg8PTQ4MDAwP29rKG91dCk6bm8oKX07CiAgaW1n',
'Lm9uZXJyb3I9KCk9PntVUkwucmV2b2tlT2JqZWN0VVJMKHVybCk7bm8oKX07aW1nLnNyYz11cmx9KTsKbGV0IGNmPW51bGw7CmNvbnN0IGN1c3RObz0oKT0+',
'J0NVLScrU3RyaW5nKE1hdGgubWF4KDAsLi4uZXh0cmEuY3VzdC5tYXAoYz0+cGFyc2VJbnQoU3RyaW5nKGMubm8pLnJlcGxhY2UoL1xEL2csJycpKXx8MCkp',
'KzEpLnBhZFN0YXJ0KDQsJzAnKTsKY29uc3QgY3VzdFN0YXRlPWM9Pntjb25zdCBuPWMubGluZXMuZmlsdGVyKGw9PmwuYmFjaykubGVuZ3RoO3JldHVybiBu',
'PT09MD8nb3Blbic6bj09PWMubGluZXMubGVuZ3RoPydiYWNrJzoncGFydCd9Owpjb25zdCBDU1Q9e29wZW46WyfZgdmKINin2YTYudmH2K/YqScsJ3dhcm4n',
'XSxwYXJ0Olsn2LHYrNi5INis2LLYoScsJ3dhcm4nXSxiYWNrOlsn2LHYrNi52Kog2YPZhNmH2KcnLCdvayddfTsKVklFV1MuY3VzdD0oKT0+YDxkaXYgY2xh',
'c3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206MTBweDtqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbiI+PHNwYW4g',
'Y2xhc3M9Im11dCI+2LPZhtivINmI2KfYrdivINmF2YXZg9mGINmK2LbZhSDYo9i12YbYp9mBINmD2KrZitix2Iwg2YTZg9mEINi12YbZgSDYtdmI2LHYqdiM',
'INmI2YrYqti32KjYuSDZhNmE2KrZiNmC2YrYuS48L3NwYW4+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIgZGF0YS1hY3Q9Im5ld2N1c3QiPisg2LPZhtivINi5',
'2YfYr9ipINis2K/ZitivPC9idXR0b24+PC9kaXY+JHt0YWJsZShbJ9ix2YLZhSDYp9mE2LPZhtivJywn2KfZhNiq2KfYsdmK2K4nLCfYp9mE2YXYs9iq2YTZ',
'hScsJ9in2YTZhdmP2LPZhNmQ2ZHZhScsJ9i52K/YryDYp9mE2KjZhtmI2K8nLCfYp9mE2K3Yp9mE2KknLCcnXSxbLi4uZXh0cmEuY3VzdF0uc29ydCgoYSxi',
'KT0+U3RyaW5nKGIuZGF0ZSkubG9jYWxlQ29tcGFyZShhLmRhdGUpfHxTdHJpbmcoYi5ubykubG9jYWxlQ29tcGFyZShhLm5vKSkubWFwKGM9Pntjb25zdCBz',
'PWN1c3RTdGF0ZShjKTtyZXR1cm4gYDx0cj48dGQ+JHtlc2MoYy5ubyl9PC90ZD48dGQ+JHtlc2MoYy5kYXRlKX08L3RkPjx0ZD4ke2VzYyhjLndobyl9PC90',
'ZD48dGQ+JHtlc2MoYy5oYW5kKX08L3RkPjx0ZD4ke2MubGluZXMubGVuZ3RofTwvdGQ+PHRkPjxzcGFuIGNsYXNzPSJwaWxsICR7Q1NUW3NdWzFdfSI+JHtD',
'U1Rbc11bMF19PC9zcGFuPjwvdGQ+PHRkPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1jdmlldz0iJHtlc2MoYy5pZCl9Ij7Yudix2LYg2YjYt9io2KfYudip',
'PC9idXR0b24+PC90ZD48L3RyPmB9KS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDYs9mG2K/Yp9iqINi52YfYr9ipINio2LnYrycpfTwvZGl2PmA7CmNvbnN0',
'IGxpbmVIdG1sPShsLGkpPT5gPGRpdiBjbGFzcz0iY2FyZCIgc3R5bGU9Im1hcmdpbjoxMHB4IDA7cGFkZGluZzoxMnB4Ij48ZGl2IGNsYXNzPSJmb3JtIj4k',
'e2ZpZWxkKCduYW1lJywn2KfZhNij2K/Yp9ipIC8g2KfZhNi12YbZgScsbC5uYW1lLCd0ZXh0JyxgcmVxdWlyZWQgZGF0YS1mPSJuYW1lIiBkYXRhLWk9IiR7',
'aX0iYCl9JHtmaWVsZCgnY29kZScsJ9in2YTZg9mI2K8nLGwuY29kZSwndGV4dCcsYGRhdGEtZj0iY29kZSIgZGF0YS1pPSIke2l9ImApfSR7ZmllbGQoJ3Nl',
'cmlhbCcsJ9in2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZiicsbC5zZXJpYWwsJ3RleHQnLGBkYXRhLWY9InNlcmlhbCIgZGF0YS1pPSIke2l9ImApfSR7Zmll',
'bGQoJ3F0eScsJ9in2YTZg9mF2YrYqScsbC5xdHksJ251bWJlcicsYG1pbj0iMC4wMSIgc3RlcD0iYW55IiBkYXRhLWY9InF0eSIgZGF0YS1pPSIke2l9ImAp',
'fTxsYWJlbD7Yp9mE2K3Yp9mE2Kk8c2VsZWN0IGRhdGEtZj0iY29uZCIgZGF0YS1pPSIke2l9Ij4ke0NPTkRTLm1hcChjPT5gPG9wdGlvbiAke2wuY29uZD09',
'PWM/J3NlbGVjdGVkJzonJ30+JHtjfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PC9kaXY+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0i',
'bWFyZ2luLXRvcDo4cHg7YWxpZ24taXRlbXM6Y2VudGVyIj4ke1BIW2wucGhvdG9dP2A8aW1nIHNyYz0iJHtQSFtsLnBob3RvXX0iIGFsdD0iIiBzdHlsZT0i',
'aGVpZ2h0OjY0cHg7Ym9yZGVyLXJhZGl1czo4cHg7Ym9yZGVyOjFweCBzb2xpZCB2YXIoLS1saW5lKSI+YDonPHNwYW4gY2xhc3M9Im11dCI+2YTYpyDYqtmI',
'2KzYryDYtdmI2LHYqTwvc3Bhbj4nfTxsYWJlbCBjbGFzcz0iYnRuICR7UEhbbC5waG90b10/Jyc6J3ByaSd9IiBzdHlsZT0iZmxleDowIDAgYXV0bztmb250',
'LXNpemU6MTNweCI+8J+TtyAke1BIW2wucGhvdG9dPyfYqti62YrZitixINin2YTYtdmI2LHYqSc6J9i12YjZkdixINij2Ygg2KfYrtiq2LEg2LXZiNix2Kkn',
'fTxpbnB1dCB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGNhcHR1cmU9ImVudmlyb25tZW50IiBoaWRkZW4gZGF0YS1waG90bz0iJHtpfSI+PC9sYWJl',
'bD4ke2NmLmxpbmVzLmxlbmd0aD4xP2A8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBiYWQiIGRhdGEtcm1saW5lPSIke2l9Ij7Yrdiw2YEg2KfZ',
'hNio2YbYrzwvYnV0dG9uPmA6Jyd9PC9kaXY+PC9kaXY+YDsKZnVuY3Rpb24gZHJhd0NGKCl7CiAgY29uc3QgZWw9ZG9jdW1lbnQuYWN0aXZlRWxlbWVudDsK',
'ICAkKCcjZGxnJykuY2xhc3NOYW1lPSd3aWRlJzsKICAkKCcjZGxnJykuaW5uZXJIVE1MPWA8Zm9ybSBpZD0iY3VzdEZvcm0iPjxoMj7Ys9mG2K8g2LnZh9iv',
'2Kkg2KzYr9mK2K88L2gyPjxkaXYgY2xhc3M9ImZvcm0iPjxsYWJlbD7Yp9mE2YXYs9iq2YTZhTxpbnB1dCBkYXRhLWY9IndobyIgbGlzdD0icmN2IiB2YWx1',
'ZT0iJHtlc2MoY2Yud2hvKX0iIHJlcXVpcmVkIGF1dG9jb21wbGV0ZT0ib2ZmIj48L2xhYmVsPjxkYXRhbGlzdCBpZD0icmN2Ij4ke1suLi5uZXcgU2V0KFsu',
'Li5CQVNFLnBlb3BsZS5maWx0ZXIocD0+cFszXT09PSdFbGVjdHJpY2FsIFRlYW0nKS5tYXAocD0+cFsxXSksLi4uZXh0cmEuY3VzdC5tYXAoYz0+Yy53aG8p',
'XSldLm1hcChuPT5gPG9wdGlvbiB2YWx1ZT0iJHtlc2Mobil9Ij5gKS5qb2luKCcnKX08L2RhdGFsaXN0PiR7cGVyc29uKCdoYW5kJywn2KfZhNmF2Y/Ys9mE',
'2ZDZkdmFJywnV2FyZWhvdXNlIFRlYW0nLGNmLmhhbmQpLnJlcGxhY2UoJzxzZWxlY3QgbmFtZT0iaGFuZCI+JywnPHNlbGVjdCBuYW1lPSJoYW5kIiBkYXRh',
'LWY9ImhhbmQiPicpfSR7ZmllbGQoJ2RhdGUnLCfYp9mE2KrYp9ix2YrYricsY2YuZGF0ZSwnZGF0ZScsJ3JlcXVpcmVkIGRhdGEtZj0iZGF0ZSInKX0ke2Zp',
'ZWxkKCdub3RlcycsJ9mF2YTYp9it2LjYp9iqJyxjZi5ub3RlcywndGV4dCcsJ2RhdGEtZj0ibm90ZXMiJyl9PC9kaXY+JHtjZi5saW5lcy5tYXAobGluZUh0',
'bWwpLmpvaW4oJycpfTxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJhZGRsaW5lIj4rINil2LbY',
'p9mB2Kkg2KjZhtivPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4INin2YTYs9mG2K88L2J1dHRvbj48YnV0dG9uIHR5cGU9ImJ1dHRv',
'biIgY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7YpdmE2LrYp9ihPC9idXR0b24+PC9kaXY+PC9mb3JtPmA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQo',
'JyNkbGcnKS5zaG93TW9kYWwoKTsKfQphc3luYyBmdW5jdGlvbiB2aWV3Q3VzdChpZCl7CiAgY29uc3QgYz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWlk',
'KTtpZighYylyZXR1cm47CiAgYXdhaXQgUHJvbWlzZS5hbGwoYy5saW5lcy5tYXAobD0+Z2V0UGhvdG8obC5waG90bykpKTsKICBjb25zdCBzPWN1c3RTdGF0',
'ZShjKTsKICAkKCcjZGxnJykuY2xhc3NOYW1lPSd3aWRlJzsKICAkKCcjZGxnJykuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5',
'LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbjttYXJnaW4tYm90dG9tOjhweCI+PGgyPiR7ZXNjKGMubm8pfSA8c3BhbiBjbGFzcz0icGlsbCAke0NTVFtzXVsxXX0i',
'PiR7Q1NUW3NdWzBdfTwvc3Bhbj48L2gyPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7Ypdi62YTYp9mCPC9idXR0b24+PC9kaXY+PGRp',
'diBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij4ke3dpbmRvdy5jbGF1ZGU/Jyc6YDxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEt',
'Y3ByaW50PSIke2VzYyhpZCl9Ij7Yt9io2KfYudipINmE2YTYqtmI2YLZiti5PC9idXR0b24+YH08YnV0dG9uIGNsYXNzPSJidG4gJHt3aW5kb3cuY2xhdWRl',
'PydwcmknOicnfSIgZGF0YS1jd29yZD0iJHtlc2MoaWQpfSI+2KrZhtiy2YrZhCBXb3JkPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWNjb3B5',
'PSIxIj7Zhtiz2K4g2YTZhNi12YLZhyDZgdmKIFdvcmQ8L2J1dHRvbj48L2Rpdj4ke3BhcGVyKGN1c3RSZXBvcnQoYykpfTxoMz7Yqtiz2KzZitmEINin2YTY',
'pdix2KzYp9i5PC9oMz4ke3RhYmxlKFsn2KfZhNio2YbYrycsJ9in2YTYrdin2YTYqScsJyddLGMubGluZXMubWFwKChsLGkpPT5gPHRyPjx0ZD48YmRpPiR7',
'ZXNjKGwubmFtZSl9PC9iZGk+IDxzcGFuIGNsYXNzPSJtdXQiPiR7ZXNjKGwuc2VyaWFsKX08L3NwYW4+PC90ZD48dGQ+JHtsLmJhY2s/J9ix2KzYuSAnK2Vz',
'YyhsLmJhY2spOifZgdmKINin2YTYudmH2K/YqSd9PC90ZD48dGQ+JHtsLmJhY2s/Jyc6YDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1jYmFjaz0iJHtlc2Mo',
'aWQpfXwke2l9Ij7Yqtiz2KzZitmEINin2YTYpdix2KzYp9i5PC9idXR0b24+YH08L3RkPjwvdHI+YCkuam9pbignJykpfTxkaXYgY2xhc3M9InJvdyIgc3R5',
'bGU9Im1hcmdpbi10b3A6MTBweCI+PGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1jZGVsPSIke2VzYyhpZCl9Ij7Yrdiw2YEg2KfZhNiz2YbYrzwvYnV0',
'dG9uPjwvZGl2PmA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsKfQpjb25zdCBjdXN0UmVwb3J0PWM9Pih7dGl0bGU6J9iz',
'2YbYryDYqtiz2YTZitmFINi52YfYr9ipINi02K7YtdmK2KknLHN1Yjon2LHZgtmFICcrYy5ubysnIMK3ICcrYy5kYXRlLHNlY3Rpb25zOlsKICB7aDon2KjZ',
'itin2YbYp9iqINin2YTYs9mG2K8nLGhlYWRzOlsn2KfZhNmF2LPYqtmE2YUnLCfYp9mE2YXZj9iz2YTZkNmR2YUnLCfYp9mE2KrYp9ix2YrYricsJ9ix2YLZ',
'hSDYp9mE2LPZhtivJywn2YXZhNin2K3YuNin2KonXSxyb3dzOltbYy53aG8sYy5oYW5kLGMuZGF0ZSxjLm5vLGMubm90ZXN8fCcnXV19LAogIHtoOifYqNmG',
'2YjYryDYp9mE2LnZh9iv2KknLGhlYWRzOlsn2YUnLCfYp9mE2KPYr9in2KkgLyDYp9mE2LXZhtmBJywn2KfZhNmD2YjYrycsJ9in2YTYsdmC2YUg2KfZhNiq',
'2LPZhNiz2YTZiicsJ9in2YTZg9mF2YrYqScsJ9in2YTYrdin2YTYqScsJ9in2YTYtdmI2LHYqSddLHJvd3M6Yy5saW5lcy5tYXAoKGwsaSk9PltpKzEsbC5u',
'YW1lLGwuY29kZSxsLnNlcmlhbCxsLnF0eSxsLmNvbmQse2ltZzpQSFtsLnBob3RvXXx8Jyd9XSksCiAgIHBsZWRnZTon2KPZgtixINij2YbYpyAnK2Mud2hv',
'Kycg2KjYp9iz2KrZhNin2YUg2KfZhNij2K/ZiNin2Kog2YjYp9mE2YXYudiv2KfYqiDYp9mE2YXYqNmK2YbYqSDYo9i52YTYp9mHINmI2LXZiNix2YfYpyDY',
'p9mE2YXYsdmB2YLYqSDYqNit2KfZhNiq2YfYpyDYp9mE2YXZiNi22K3YqdiMINmI2KPYqti52YfYryDYqNin2YTZhdit2KfZgdi42Kkg2LnZhNmK2YfYpyDZ',
'iNil2LnYp9iv2KrZh9inINi52YbYryDYp9mE2LfZhNioINij2Ygg2LnZhtivINin2YbYqtmH2KfYoSDYp9mE2LnZhdmE2Iwg2YjYo9iq2K3ZhdmEINmF2LPY',
'pNmI2YTZitipINmB2YLYr9mH2Kcg2KPZiCDYqtmE2YHZh9inLicsCiAgIHNpZ246WyfYp9mE2YXYs9iq2YTZhTogJytjLndobysnIOKAlCDYp9mE2KrZiNmC',
'2YrYuScsJ9in2YTZhdmP2LPZhNmQ2ZHZhTogJytjLmhhbmQrJyDigJQg2KfZhNiq2YjZgtmK2LknLCfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnXX1dLHNpZ246',
'W119KTsKYXN5bmMgZnVuY3Rpb24gc2F2ZUNGKGYsYnRuKXsKICBjb25zdCBMPWNmLmxpbmVzLm1hcChsPT4oey4uLmwsbmFtZTpsLm5hbWUudHJpbSgpLHF0',
'eTpudW0obC5xdHkpfHwxfSkpOwogIGlmKCFjZi53aG8udHJpbSgpKXJldHVybiB0b2FzdCgn2KfZg9iq2Kgg2KfYs9mFINin2YTZhdiz2KrZhNmFJyk7aWYo',
'IWNmLmhhbmQpcmV0dXJuIHRvYXN0KCfYp9iu2KrYsSDYp9mE2YXZj9iz2YTZkNmR2YUnKTsKICBpZihMLnNvbWUobD0+IWwubmFtZSkpcmV0dXJuIHRvYXN0',
'KCfYp9mD2KrYqCDYp9iz2YUg2YPZhCDYqNmG2K8nKTsKICBpZihMLnNvbWUobD0+IWwucGhvdG8pKXJldHVybiB0b2FzdCgn2YTYp9iy2YUg2LXZiNix2Kkg',
'2YTZg9mEINio2YbYrycpOwogIGJ0bi5kaXNhYmxlZD10cnVlO3VpLndobz1jZi5oYW5kO2tlZXAoKTsKICBmb3IoY29uc3QgbCBvZiBMKWlmKGwuaXNuZXcm',
'JiFhd2FpdCBwdXRQaG90byhsLnBob3RvLFBIW2wucGhvdG9dKSl7YnRuLmRpc2FibGVkPWZhbHNlO3JldHVybn0KICBjb25zdCBkb2M9e25vOmN1c3RObygp',
'LGRhdGU6Y2YuZGF0ZSx3aG86Y2Yud2hvLnRyaW0oKSxoYW5kOmNmLmhhbmQsbm90ZXM6Y2Yubm90ZXMudHJpbSgpLGxpbmVzOkwubWFwKGw9Pih7bmFtZTps',
'Lm5hbWUsY29kZTpsLmNvZGUudHJpbSgpLHNlcmlhbDpsLnNlcmlhbC50cmltKCkscXR5OmwucXR5LGNvbmQ6bC5jb25kLHBob3RvOmwucGhvdG8sYmFjazon',
'J30pKSxhdDpEYXRlLm5vdygpfTsKICBpZihhd2FpdCB3cml0ZSgnY3VzdCcsdWlkKCdjJyksZG9jKSl7JCgnI2RsZycpLmNsb3NlKCk7Y2Y9bnVsbDtyZW5k',
'ZXIoKTt0b2FzdCgn2KrZhSDYrdmB2Lgg2KfZhNiz2YbYryAnK2RvYy5ubyl9ZWxzZSBidG4uZGlzYWJsZWQ9ZmFsc2U7Cn0KCi8qIC0tLS0tLS0tLS0gcHJl',
'dmlvdXMgeWVhcnMgLS0tLS0tLS0tLSAqLwpmdW5jdGlvbiBwYXJzZUNTVih0KXtjb25zdCByb3dzPVtdO2xldCByPVtdLGM9JycscT1mYWxzZTt0PXQucmVw',
'bGFjZSgvXlx1ZmVmZi8sJycpO2ZvcihsZXQgaT0wO2k8dC5sZW5ndGg7aSsrKXtjb25zdCBjaD10W2ldO2lmKHEpe2lmKGNoPT09JyInKXtpZih0W2krMV09',
'PT0nIicpe2MrPSciJztpKyt9ZWxzZSBxPWZhbHNlfWVsc2UgYys9Y2h9ZWxzZSBpZihjaD09PSciJylxPXRydWU7ZWxzZSBpZihjaD09PScsJ3x8Y2g9PT0n',
'Oyd8fGNoPT09J1x0Jyl7ci5wdXNoKGMpO2M9Jyd9ZWxzZSBpZihjaD09PSdcbid8fGNoPT09J1xyJyl7aWYoY2g9PT0nXHInJiZ0W2krMV09PT0nXG4nKWkr',
'KztyLnB1c2goYyk7Yz0nJztpZihyLnNvbWUoeD0+eCE9PScnKSlyb3dzLnB1c2gocik7cj1bXX1lbHNlIGMrPWNofXIucHVzaChjKTtpZihyLnNvbWUoeD0+',
'eCE9PScnKSlyb3dzLnB1c2gocik7cmV0dXJuIHJvd3N9CmNvbnN0IHBkYXRlPXY9Pnt2PVN0cmluZyh2Pz8nJykudHJpbSgpO2xldCBtO2lmKC9eXGR7NH0t',
'XGR7Mn0tXGR7Mn0vLnRlc3QodikpcmV0dXJuIHYuc2xpY2UoMCwxMCk7aWYobT12Lm1hdGNoKC9eKFxkezEsMn0pW1wvXC0uXShcZHsxLDJ9KVtcL1wtLl0o',
'XGR7NH0pLykpcmV0dXJuIG1bM10rJy0nK21bMl0ucGFkU3RhcnQoMiwnMCcpKyctJyttWzFdLnBhZFN0YXJ0KDIsJzAnKTtpZigvXlxkezV9JC8udGVzdCh2',
'KSlyZXR1cm4gbmV3IERhdGUoRGF0ZS5VVEMoMTg5OSwxMSwzMCkrdio4NjRlNSkudG9JU09TdHJpbmcoKS5zbGljZSgwLDEwKTtyZXR1cm4nJ307CmFzeW5j',
'IGZ1bmN0aW9uIHBlcnNpc3RQYXN0KCl7CiAgaWYoIW9ubGluZSl7dHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1wYXN0JyxKU09OLnN0cmluZ2lmeShw',
'YXN0RG9jcykpO3JldHVybiB0cnVlfWNhdGNoKGUpe3RvYXN0KCfZhdiz2KfYrdipINin2YTZhdiq2LXZgditINmF2YXYqtmE2KbYqdiMINin2YTYs9mG2Kkg',
'2YTZhSDYqtmP2K3Zgdi4Jyk7cmV0dXJuIGZhbHNlfX1yZXR1cm4gdHJ1ZX0KYXN5bmMgZnVuY3Rpb24gaW1wb3J0UGFzdChmaWxlKXsKICBpZihHUylyZXR1',
'cm4gdG9hc3QoJ9mB2Yog2YjYtti5INin2YTYtNmK2Ko6INij2LbZgSDYqtin2KggSGlzdG9yeV8yMDI1INio2YbZgdizINiq2LHYqtmK2Kgg2KPYudmF2K/Y',
'qSBIaXN0b3J5XzIwMjYg2YjZh9mK2LjZh9ixINiq2YTZgtin2KbZitmL2KcnKTsKICBjb25zdCByb3dzPXBhcnNlQ1NWKGF3YWl0IGZpbGUudGV4dCgpKTtp',
'Zihyb3dzLmxlbmd0aDwyKXJldHVybiB0b2FzdCgn2KfZhNmF2YTZgSDZgdin2LbZiicpOwogIGNvbnN0IEg9cm93c1swXS5tYXAoeD0+eC50b0xvd2VyQ2Fz',
'ZSgpLnRyaW0oKSksaXg9cmU9PkguZmluZEluZGV4KGg9PnJlLnRlc3QoaCkpOwogIGNvbnN0IGM9e3doOml4KC93YXJlaG91c2V82KfZhNmF2K7YstmGLyks',
'ZGF0ZTppeCgvZGF0ZXzYp9mE2KrYp9ix2YrYri8pLHR5cGU6aXgoL2V2ZW50fHR5cGV82KfZhNit2LHZg9ipfNmG2YjYuS8pLGl0ZW06aXgoL2l0ZW0gaWR8',
'2LHZgtmFINin2YTYqti52LHZitmBLyk+PTA/aXgoL2l0ZW0gaWR82LHZgtmFINin2YTYqti52LHZitmBLyk6aXgoL2l0ZW0gY29kZXzZg9mI2K98XmlkJHzY',
'p9mE2LXZhtmBLykscXR5Oml4KC9xdHl8cXVhbnRpdHl82KfZhNmD2YXZitipLykscmVmOml4KC9yZWZ82KfZhNil2LDZhi8pLGxvYzppeCgvbG9jYXRpb258',
'2KfZhNmF2YjZgti5Lyksc2VyaWFsOml4KC9zZXJpYWx82KfZhNiz2YrYsdmK2KfZhHzYp9mE2KrYs9mE2LPZhNmKLyl9OwogIGlmKGMuZGF0ZTwwfHxjLml0',
'ZW08MHx8Yy5xdHk8MHx8Yy50eXBlPDApcmV0dXJuIHRvYXN0KCfYp9mE2YXZhNmBINmE2KfYstmFINmK2K3YqtmI2Yog2KPYudmF2K/YqTog2KfZhNiq2KfY',
'sdmK2K4g2YjYp9mE2K3YsdmD2Kkg2YjYp9mE2LXZhtmBINmI2KfZhNmD2YXZitipJyk7CiAgY29uc3QgYnk9e307bGV0IHNraXBwZWQ9MDsKICBmb3IoY29u',
'c3QgciBvZiByb3dzLnNsaWNlKDEpKXtjb25zdCBkPXBkYXRlKHJbYy5kYXRlXSkscmF3PVN0cmluZyhyW2MuaXRlbV0/PycnKS50cmltKCkscT1udW0ocltj',
'LnF0eV0pO2lmKCFkfHwhcmF3fHwhcSl7c2tpcHBlZCsrO2NvbnRpbnVlfQogICAgY29uc3QgeT1kLnNsaWNlKDAsNCk7aWYoeT49JzIwMjYnKXtza2lwcGVk',
'Kys7Y29udGludWV9CiAgICBjb25zdCBpdD1maW5kSXRlbShyYXcpLHRwPVN0cmluZyhyW2MudHlwZV0/PycnKS50cmltKCksa2V5PU9iamVjdC5rZXlzKFRZ',
'UEVTKS5maW5kKGs9PmsudG9Mb3dlckNhc2UoKT09PXRwLnRvTG93ZXJDYXNlKCkpfHx0cCxnPWs9PmNba10+PTA/U3RyaW5nKHJbY1trXV0/PycnKS50cmlt',
'KCk6Jyc7CiAgICAoYnlbeV18fChieVt5XT1bXSkpLnB1c2goW2coJ3doJykudG9VcHBlckNhc2UoKSxkLGtleSxpdD9pdC5pZDpyYXcscSxnKCdyZWYnKSxn',
'KCdsb2MnKSxnKCdzZXJpYWwnKV0pfQogIGNvbnN0IHllYXJzPU9iamVjdC5rZXlzKGJ5KTtpZigheWVhcnMubGVuZ3RoKXJldHVybiB0b2FzdCgn2YXYpyDZ',
'gdmK2LQg2LXZgdmI2YEg2LXYp9mE2K3YqS4g2KfZhNiq2YjYp9ix2YrYriDZhNin2LLZhSDYqtmD2YjZhiDZgtio2YQgMjAyNicrKHNraXBwZWQ/JyAo2KfY',
'qtis2KfZh9mEICcrc2tpcHBlZCsnINi12YEpJzonJykpOwogIGNvbnN0IG9sZD1wYXN0RG9jcy5maWx0ZXIoZD0+eWVhcnMuaW5jbHVkZXMoU3RyaW5nKGQu',
'eWVhcikpKSxuZXU9W107CiAgZm9yKGNvbnN0IHkgb2YgeWVhcnMpZm9yKGxldCBrPTA7ayozMDA8YnlbeV0ubGVuZ3RoO2srKyluZXUucHVzaCh7aWQ6J3An',
'K3krJ18nK2sseWVhcjoreSxyb3dzOmJ5W3ldLnNsaWNlKGsqMzAwLGsqMzAwKzMwMCl9KTsKICBpZihvbmxpbmUpe3RyeXtmb3IoY29uc3QgZCBvZiBvbGQp',
'YXdhaXQgZGIuZG9jKCdwYXN0LycrZC5pZCkuZGVsZXRlKCk7Zm9yKGNvbnN0IGQgb2YgbmV1KXtjb25zdCB4PXsuLi5kfTtkZWxldGUgeC5pZDthd2FpdCBk',
'Yi5kb2MoJ3Bhc3QvJytkLmlkKS5zZXQoeCl9fWNhdGNoKGUpe3JldHVybiB0b2FzdCgn2KfZhNit2YHYuCDZhNmFINmK2KrZhS4g2KrYo9mD2K8g2YXZhiDY',
'p9mE2KfYqti12KfZhCDZiNmF2YYg2LXZhNin2K3ZitipINin2YTYqti52K/ZitmEJyl9fQogIHBhc3REb2NzPVsuLi5wYXN0RG9jcy5maWx0ZXIoZD0+IW9s',
'ZC5pbmNsdWRlcyhkKSksLi4ubmV1XTsKICBpZighYXdhaXQgcGVyc2lzdFBhc3QoKSlyZXR1cm47CiAgY29tcHV0ZSgpO3JlbmRlcigpO3RvYXN0KCfYqtmF',
'INin2LPYqtmK2LHYp9ivICcreWVhcnMuam9pbign2IwgJykrKHNraXBwZWQ/JyAo2KfYqtis2KfZh9mEICcrc2tpcHBlZCsnINi12YEg2LrZitixINi12KfZ',
'hNitKSc6JycpKTsKfQphc3luYyBmdW5jdGlvbiBkZWxQYXN0KHkpewogIGNvbnN0IGRlbD1wYXN0RG9jcy5maWx0ZXIoZD0+U3RyaW5nKGQueWVhcik9PT1T',
'dHJpbmcoeSkpOwogIGlmKG9ubGluZSl7dHJ5e2Zvcihjb25zdCBkIG9mIGRlbClhd2FpdCBkYi5kb2MoJ3Bhc3QvJytkLmlkKS5kZWxldGUoKX1jYXRjaChl',
'KXtyZXR1cm4gdG9hc3QoJ9in2YTYrdiw2YEg2YTZhSDZitiq2YUnKX19CiAgcGFzdERvY3M9cGFzdERvY3MuZmlsdGVyKGQ9PiFkZWwuaW5jbHVkZXMoZCkp',
'O2F3YWl0IHBlcnNpc3RQYXN0KCk7Y29tcHV0ZSgpO3JlbmRlcigpOwp9CmNvbnN0IHBhc3RZZWFycz0oKT0+e2NvbnN0IG09e307UEFTVC5mb3JFYWNoKHg9',
'Pntjb25zdCB5PVN0cmluZyh4LmRhdGUpLnNsaWNlKDAsNCk7bVt5XT0obVt5XXx8MCkrMX0pO3JldHVybiBtfTsKCi8qIC0tLS0tLS0tLS0gY29tcGFueSBz',
'ZXR0aW5ncyAtLS0tLS0tLS0tICovCmFzeW5jIGZ1bmN0aW9uIHNhdmVCcmFuZChkKXsKICBpZih3aW5kb3cuQkJVJiYhQkJVLmNhbignYWRtaW4nKSYmdHlw',
'ZW9mIGQudXNlcnM9PT0nc3RyaW5nJyYmIUJCVS5zZWxmUGluKGQudXNlcnMpKXJldHVybiBmYWxzZTsKICBjb25zdCBkb2M9e2NvbXBhbnk6ZC5jb21wYW55',
'fHxERUZCUkFORC5jb21wYW55LHRpdGxlOmQudGl0bGV8fERFRkJSQU5ELnRpdGxlLGxvZ286bG9nb09rKGQubG9nbykscHJlZnM6dHlwZW9mIGQucHJlZnM9',
'PT0nc3RyaW5nJz9kLnByZWZzLnNsaWNlKDAsNDUwMDApOmJyYW5kLnByZWZzLHVzZXJzOnR5cGVvZiBkLnVzZXJzPT09J3N0cmluZyc/ZC51c2Vycy5zbGlj',
'ZSgwLDQwMDAwKTpicmFuZC51c2Vyc307CiAgaWYoR1Mpe2NvbnN0IGc9ey4uLmRvY307aWYodHlwZW9mIGQudXNlcnMhPT0nc3RyaW5nJylkZWxldGUgZy51',
'c2VycztpZih0eXBlb2YgZC5wcmVmcyE9PSdzdHJpbmcnKWRlbGV0ZSBnLnByZWZzO3JldHVybiBzaGVldE9wKCdzYXZlQnJhbmQnLFtnXSl9CiAgaWYob25s',
'aW5lKXt0cnl7YXdhaXQgZGIuZG9jKCdzZXR0aW5ncy9icmFuZCcpLnNldChkb2MpO3NldEJyYW5kKGRvYyk7cmV0dXJuIHRydWV9Y2F0Y2goZSl7dG9hc3Qo',
'J9in2YTYrdmB2Lgg2YTZhSDZitiq2YUuINiq2KPZg9ivINmF2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE2KrYudiv2YrZhCcp',
'O3JldHVybiBmYWxzZX19CiAgdHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1icmFuZCcsSlNPTi5zdHJpbmdpZnkoZG9jKSl9Y2F0Y2goZSl7dG9hc3Qo',
'J9mF2LPYp9it2Kkg2KfZhNmF2KrYtdmB2K0g2YXZhdiq2YTYptip2Iwg2KfZhNiq2LrZitmK2LEg2YTZhSDZitmP2K3Zgdi4Jyk7cmV0dXJuIGZhbHNlfQog',
'IHNldEJyYW5kKGRvYyk7cmV0dXJuIHRydWU7Cn0KZnVuY3Rpb24gbG9hZExvZ28oZmlsZSl7CiAgY29uc3QgaW1nPW5ldyBJbWFnZSgpLHVybD1VUkwuY3Jl',
'YXRlT2JqZWN0VVJMKGZpbGUpOwogIGltZy5vbmxvYWQ9YXN5bmMoKT0+e2xldCBtYXg9MzIwLG91dD0nJztkb3tjb25zdCBrPU1hdGgubWluKDEsbWF4L01h',
'dGgubWF4KGltZy53aWR0aHx8bWF4LGltZy5oZWlnaHR8fG1heCkpLGM9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnY2FudmFzJyk7Yy53aWR0aD1NYXRoLm1h',
'eCgxLChpbWcud2lkdGh8fG1heCkqa3wwKTtjLmhlaWdodD1NYXRoLm1heCgxLChpbWcuaGVpZ2h0fHxtYXgpKmt8MCk7Yy5nZXRDb250ZXh0KCcyZCcpLmRy',
'YXdJbWFnZShpbWcsMCwwLGMud2lkdGgsYy5oZWlnaHQpO291dD1jLnRvRGF0YVVSTCgnaW1hZ2UvcG5nJyk7bWF4PW1heCouNzV8MH13aGlsZShvdXQubGVu',
'Z3RoPjQ1MDAwJiZtYXg+NDApO1VSTC5yZXZva2VPYmplY3RVUkwodXJsKTsKICAgIGNvbnN0IGY9JCgnI2JyYW5kRm9ybScpLHY9Zj9PYmplY3QuZnJvbUVu',
'dHJpZXMobmV3IEZvcm1EYXRhKGYpKTpicmFuZDsKICAgIGlmKGF3YWl0IHNhdmVCcmFuZCh7Y29tcGFueTp2LmNvbXBhbnksdGl0bGU6di50aXRsZSxsb2dv',
'Om91dH0pKXtkaXJ0eT1mYWxzZTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYrdmB2Lgg2KfZhNmE2YjYrNmIJyl9fTsKICBpbWcub25lcnJvcj0oKT0+dG9hc3Qo',
'J9iq2LnYsNixINmB2KrYrSDYp9mE2LXZiNix2KknKTtpbWcuc3JjPXVybDsKfQpWSUVXUy5zZXR0aW5ncz0oKT0+YCR7d2luZG93LkJCVT9CQlUuaHRtbCgp',
'OicnfSR7d2luZG93LkJCUD9CQlAuaHRtbCgpOicnfTxkaXYgY2xhc3M9ImNhcmQiIHN0eWxlPSJtYXgtd2lkdGg6NjQwcHg7bWFyZ2luLWJvdHRvbToxNHB4',
'Ij48aDI+2KfZhNiz2YbZiNin2Kog2KfZhNiz2KfYqNmC2Kk8L2gyPjxwIGNsYXNzPSJtdXQiPtiz2YbYqSAyMDI2INmF2K/Zhdis2KkuINiq2YLYr9ixINiq',
'2LbZitmBINiz2YbZiNin2Kog2YLYqNmE2YfYpyDZhNiq2LjZh9ixINmB2Yog2KfZhNmE2YjYrdipINmI2KrZgtix2YrYsSDYp9mE2KfYs9iq2YfZhNin2YMg',
'2YjYp9mE2LPYrNmEINmI2KrZgtin2LHZitixINin2YTYrdix2YPYp9iqLiR7R1M/JyDZgdmKINmI2LbYuSDYp9mE2LTZitiqOiDYo9i22YEg2KrYp9ioIEhp',
'c3RvcnlfMjAyNSDYqNmG2YHYsyDYqtix2KrZitioINij2LnZhdiv2KkgSGlzdG9yeV8yMDI2Lic6Jyd9PC9wPjx1bCBjbGFzcz0ibGlzdCI+JHtPYmplY3Qu',
'ZW50cmllcyhwYXN0WWVhcnMoKSkuc29ydCgpLm1hcCgoW3ksbl0pPT5gPGxpPjxzcGFuPiR7eX06ICR7bn0g2K3YsdmD2Kk8L3NwYW4+JHtHUz8nJzpgPGJ1',
'dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1kZWx5ZWFyPSIke3l9Ij7Yrdiw2YE8L2J1dHRvbj5gfTwvbGk+YCkuam9pbignJyl8fCc8bGkgY2xhc3M9Im11',
'dCI+2YTYpyDYqtmI2KzYryDYs9mG2YjYp9iqINiz2KfYqNmC2Kkg2KjYudivPC9saT4nfTwvdWw+JHtHUz8nJzonPGRpdiBjbGFzcz0icm93IiBzdHlsZT0i',
'bWFyZ2luLXRvcDo4cHgiPjxsYWJlbCBjbGFzcz0iYnRuIHByaSIgc3R5bGU9ImZsZXg6MCAwIGF1dG87Y29sb3I6dmFyKC0tYWNjZmcpO2ZvbnQtc2l6ZTox',
'NHB4Ij7Yp9iz2KrZitix2KfYryDYs9mG2Kkg2YXZhiDZhdmE2YEgQ1NWPGlucHV0IGlkPSJwYXN0RmlsZSIgdHlwZT0iZmlsZSIgYWNjZXB0PSIuY3N2LHRl',
'eHQvY3N2IiBoaWRkZW4+PC9sYWJlbD48L2Rpdj48cCBjbGFzcz0ibXV0Ij7Yp9mE2KPYudmF2K/YqSDYp9mE2YXYt9mE2YjYqNipOiBEYXRlINij2Ygg2KfZ',
'hNiq2KfYsdmK2K7YjCBFdmVudCDYo9mIIFR5cGXYjCBJdGVtIElEINij2YggSXRlbSBDb2Rl2IwgUXR5LiDZiNin2K7YqtmK2KfYsdmKOiBXYXJlaG91c2Ug',
'2YhSZWYg2YhMb2NhdGlvbiDZiFNlcmlhbC4g2KfZhNiz2YbZiNin2Kog2KfZhNiz2KfYqNmC2Kkg2YTZhNmF2LnZhNmI2YXYp9iqINmI2KfZhNiq2YLYp9ix',
'2YrYsSDZgdmC2Lcg2YjZhNinINiq2LrZitixINin2YTYo9ix2LXYr9ipLjwvcD4nfTwvZGl2Pgo8ZGl2IGNsYXNzPSJjYXJkIiBzdHlsZT0ibWF4LXdpZHRo',
'OjY0MHB4Ij48Zm9ybSBpZD0iYnJhbmRGb3JtIiBjbGFzcz0iZm9ybSI+JHtmaWVsZCgnY29tcGFueScsJ9in2LPZhSDYp9mE2LTYsdmD2KknLGJyYW5kLmNv',
'bXBhbnksJ3RleHQnLCdyZXF1aXJlZCBtYXhsZW5ndGg9IjgwIicpfSR7ZmllbGQoJ3RpdGxlJywn2KfYs9mFINin2YTYqNix2YbYp9mF2KwnLGJyYW5kLnRp',
'dGxlLCd0ZXh0JywncmVxdWlyZWQgbWF4bGVuZ3RoPSI0MCInKX08YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7YrdmB2Lg8L2J1dHRvbj48L2Zvcm0+PC9kaXY+',
'CjxkaXYgY2xhc3M9ImNhcmQiIHN0eWxlPSJtYXgtd2lkdGg6NjQwcHg7bWFyZ2luLXRvcDoxNHB4Ij48aDI+2YTZiNis2Ygg2KfZhNi02LHZg9ipPC9oMj4k',
'e2JyYW5kLmxvZ28/YDxwPjxpbWcgc3JjPSIke2JyYW5kLmxvZ299IiBhbHQ9ImxvZ28iIHN0eWxlPSJtYXgtaGVpZ2h0OjExMHB4O2JhY2tncm91bmQ6I2Zm',
'ZjtwYWRkaW5nOjhweDtib3JkZXItcmFkaXVzOjEwcHgiPjwvcD5gOic8cCBjbGFzcz0ibXV0Ij7ZhNmFINmK2KrZhSDYsdmB2Lkg2YTZiNis2Ygg2KjYudiv',
'LjwvcD4nfTxkaXYgY2xhc3M9InJvdyI+PGxhYmVsIGNsYXNzPSJidG4gcHJpIiBzdHlsZT0iZmxleDowIDAgYXV0bztjb2xvcjp2YXIoLS1hY2NmZyk7Zm9u',
'dC1zaXplOjE0cHgiPtin2K7YqtmK2KfYsSDYtdmI2LHYqSDYp9mE2YTZiNis2Yg8aW5wdXQgaWQ9ImxvZ29GaWxlIiB0eXBlPSJmaWxlIiBhY2NlcHQ9Imlt',
'YWdlLyoiIGhpZGRlbj48L2xhYmVsPiR7YnJhbmQubG9nbz8nPGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1hY3Q9Im5vbG9nbyI+2K3YsNmBINin2YTZ',
'hNmI2KzZiDwvYnV0dG9uPic6Jyd9PC9kaXY+PHAgY2xhc3M9Im11dCI+2KjZiti42YfYsSDZgdmKINin2YTZgtin2KbZhdipINmI2YHZiiDYp9mE2KrZgtin',
'2LHZitixINin2YTZhdi32KjZiNi52Kkg2YjZhdmE2YEgV29yZC48L3A+PC9kaXY+YDsKCi8qIC0tLS0tLS0tLS0gcGVyaW9kIGJhbGFuY2VzLCBmaWx0ZXJz',
'IGFuZCByZWNvbmNpbGlhdGlvbiAtLS0tLS0tLS0tICovCmxldCBPUEVOX0RBVEU9QkFTRS5vcGVuRGF0ZXx8JzIwMjYtMTEtMzAnOwpjb25zdCBhZGREYXlz',
'PShkLG4pPT57Y29uc3QgeD1uZXcgRGF0ZShkKydUMTI6MDA6MDBaJyk7eC5zZXRVVENEYXRlKHguZ2V0VVRDRGF0ZSgpK24pO3JldHVybiB4LnRvSVNPU3Ry',
'aW5nKCkuc2xpY2UoMCwxMCl9Owpjb25zdCBlZmZEYXRlPWQ9PntkPVN0cmluZyhkfHwnJyk7cmV0dXJuIC9eXGR7NH0tXGR7Mn0tXGR7Mn0vLnRlc3QoZCk/',
'ZC5zbGljZSgwLDEwKTovXlxkezR9LVxkezJ9JC8udGVzdChkKT9kKyctMDEnOicnfTsKY29uc3QgU0lHTj10PT5UWVBFU1t0XT8uWzFdfHwwOwpjb25zdCBJ',
'Tl9UPXsnUmVjZWlwdCc6J3JlYycsJ1NoaXBtZW50IFJlY2VpcHQnOidyZWMnLCdSZWxlYXNlIGZyb20gSW5zcGVjdGlvbic6J3JlYycsJ1JldHVybiBmcm9t',
'IFJlcGFpcic6J3JlYycsJ1N0b2NrIEFkanVzdG1lbnQgKCspJzoncmVjJywnUmV0dXJuIHRvIFN0b2NrJzoncmV0JywnVHJhbnNmZXIgSW4nOid4aW4nfTsK',
'Y29uc3QgT1VUX1Q9eydJc3N1ZSc6J2lzcycsJ1RyYW5zZmVyIE91dCc6J3hvdXQnLCdTdG9jayBBZGp1c3RtZW50ICgtKSc6J2Fkaid9Owpjb25zdCBJTkZP',
'X1Q9eydEYW1hZ2VkIFJldHVybic6J2RtZycsJ1JldHVybiBmb3IgSW5zcGVjdGlvbic6J2luc3AnLCdSZXR1cm4gZm9yIFJlcGFpcic6J3JwcicsJ0RhbWFn',
'ZWQgRGlzcG9zYWwnOidkaXNwJ307CmxldCBza2lwcGVkRXY9W107CmZ1bmN0aW9uIGFsbEV2ZW50cygpe2NvbnN0IG89W107c2tpcHBlZEV2PVtdO2NvbnN0',
'IGFkZD0obSxzcmMpPT57Y29uc3Qgaz1tLml0ZW0rJ3wnK20ud2g7aWYoIVNUW2tdKXtza2lwcGVkRXYucHVzaChtKTtyZXR1cm59by5wdXNoKHtrLGlkOm0u',
'aXRlbSx3aDptLndoLGQ6ZWZmRGF0ZShtLmRhdGUpfHwoc3JjPT09J3R4Jz9hZGREYXlzKE9QRU5fREFURSwxKTonJyksdW5kYXRlZDpzcmM9PT0ndHgnJiYh',
'ZWZmRGF0ZShtLmRhdGUpLHQ6bS50eXBlLHE6bnVtKG0ucXR5KSxzcmN9KX07VFguZm9yRWFjaChtPT5hZGQobSwndHgnKSk7aGlzdC5mb3JFYWNoKG09PmFk',
'ZChtLCdoaXN0JykpO1BBU1QuZm9yRWFjaChtPT5hZGQobSwncGFzdCcpKTtyZXR1cm4gb30KLyogZWZmZWN0IG9mIG9uZSBldmVudCBvbiB0aGUgYXZhaWxh',
'YmxlIGJhbGFuY2UgYXQgdGhlIGVuZCBvZiBkYXkgZC4KICAgQmFsYW5jZSA9IHRoZSBwaHlzaWNhbCBjb3VudCBvbiBPUEVOX0RBVEUgKyBtb3ZlbWVudHMg',
'ZW50ZXJlZCBhZnRlciBpdDsgZWFybGllciBkYXRlcyBhcmUgZGVyaXZlZCBieSB1bmRvaW5nIGFyY2hpdmVkIG1vdmVtZW50cy4gKi8KY29uc3QgZWZmZWN0',
'PShlLGQpPT57Y29uc3Qgcz1TSUdOKGUudCk7aWYoIXMpcmV0dXJuIDA7CiAgaWYoZS5zcmM9PT0ndHgnKXJldHVybiAoZS5kP2UuZDw9ZDpkPj1PUEVOX0RB',
'VEUpP3MqZS5xOjA7CiAgaWYoIWUuZHx8ZS5kPk9QRU5fREFURSlyZXR1cm4gMDtyZXR1cm4gZDxPUEVOX0RBVEUmJmUuZD5kPy1zKmUucTowfTsKY29uc3Qg',
'aW5GbG93PShlLGZyb20sdG8pPT5lLmQmJmUuZD49ZnJvbSYmZS5kPD10byYmKGUuc3JjPT09J3R4J3x8ZS5kPD1PUEVOX0RBVEUpOwpjb25zdCBvcGVuT2Y9',
'KGlkLHcpPT57Y29uc3QgaXQ9QllbaWRdO3JldHVybiBudW0odz09PSdBQkVTTyc/aXQub3BlbkE6aXQub3BlbkIpfTsKZnVuY3Rpb24gY2FsYyhmcm9tLHRv',
'LHdoZixFKXsKICBFPUV8fGFsbEV2ZW50cygpO2NvbnN0IHA9YWRkRGF5cyhmcm9tLC0xKSxSPW5ldyBNYXAoKTsKICBmb3IoY29uc3QgayBpbiBTVCl7aWYo',
'd2hmJiYhay5lbmRzV2l0aCgnfCcrd2hmKSljb250aW51ZTtjb25zdCBbaWQsd109ay5zcGxpdCgnfCcpLE89b3Blbk9mKGlkLHcpO1Iuc2V0KGsse2ssaWQs',
'd2g6dyxPLG9wZW46TyxjbG9zZTpPLHJlYzowLHJldDowLHhpbjowLGlzczowLHhvdXQ6MCxhZGo6MCxkbWc6MCxpbnNwOjAscnByOjAsZGlzcDowfSl9CiAg',
'Zm9yKGNvbnN0IGUgb2YgRSl7Y29uc3Qgcj1SLmdldChlLmspO2lmKCFyKWNvbnRpbnVlO3Iub3Blbis9ZWZmZWN0KGUscCk7ci5jbG9zZSs9ZWZmZWN0KGUs',
'dG8pOwogICAgaWYoaW5GbG93KGUsZnJvbSx0bykpe2NvbnN0IGM9SU5fVFtlLnRdfHxPVVRfVFtlLnRdfHxJTkZPX1RbZS50XTtpZihjKXJbY10rPWUucX19',
'CiAgY29uc3Qgcm93cz1bLi4uUi52YWx1ZXMoKV0sVD17b3BlbjowLGNsb3NlOjAscmVjOjAscmV0OjAseGluOjAsaXNzOjAseG91dDowLGFkajowLGRtZzow',
'LGluc3A6MCxycHI6MCxkaXNwOjB9OwogIGZvcihjb25zdCByIG9mIHJvd3Mpe3IuaW49ci5yZWMrci5yZXQrci54aW47ci5vdXQ9ci5pc3Mrci54b3V0K3Iu',
'YWRqO3IuYmFkPU1hdGguYWJzKHIub3BlbityLmluLXIub3V0LXIuY2xvc2UpPjFlLTY7Zm9yKGNvbnN0IGsgaW4gVClUW2tdKz1yW2tdfQogIFQuaW49VC5y',
'ZWMrVC5yZXQrVC54aW47VC5vdXQ9VC5pc3MrVC54b3V0K1QuYWRqO3JldHVybiB7cm93cyxULGZyb20sdG99Cn0KZnVuY3Rpb24gYnVja2V0cyhmcm9tLHRv',
'LGdyYW4pe2NvbnN0IGI9W107CiAgaWYoZ3Jhbj09PSdkYXknKXtmb3IobGV0IGQ9ZnJvbTtkPD10byYmYi5sZW5ndGg8NDAwO2Q9YWRkRGF5cyhkLDEpKWIu',
'cHVzaCh7ZjpkLHQ6ZCxsOmQuc2xpY2UoOCl9KX0KICBlbHNlIGlmKGdyYW49PT0nbW9udGgnKXtsZXQgeT0rZnJvbS5zbGljZSgwLDQpLG09K2Zyb20uc2xp',
'Y2UoNSw3KTtmb3IoO2IubGVuZ3RoPDQwMDspe2NvbnN0IGY9eSsnLScrcGFkMihtKSsnLTAxJyx0PXkrJy0nK3BhZDIobSkrJy0nK3BhZDIobGFzdERheSh5',
'LG0pKTtpZihmPnRvKWJyZWFrO2IucHVzaCh7ZjpmPGZyb20/ZnJvbTpmLHQ6dD50bz90bzp0LGw6eSsnLScrcGFkMihtKX0pO2lmKCsrbT4xMil7bT0xO3kr',
'K319fQogIGVsc2V7Zm9yKGxldCB5PStmcm9tLnNsaWNlKDAsNCk7eTw9K3RvLnNsaWNlKDAsNCkmJmIubGVuZ3RoPDQwMDt5Kyspe2NvbnN0IGY9eSsnLTAx',
'LTAxJyx0PXkrJy0xMi0zMSc7Yi5wdXNoKHtmOmY8ZnJvbT9mcm9tOmYsdDp0PnRvP3RvOnQsbDpTdHJpbmcoeSl9KX19CiAgcmV0dXJuIGJ9CmZ1bmN0aW9u',
'IHNlcmllcyhmcm9tLHRvLHdoZixncmFuLEUpewogIEU9RXx8YWxsRXZlbnRzKCk7RT1FLmZpbHRlcihlPT4hd2hmfHxlLndoPT09d2hmKTtjb25zdCBCPWJ1',
'Y2tldHMoZnJvbSx0byxncmFuKTsKICBsZXQgYmFzZT0wO2Zvcihjb25zdCBrIGluIFNUKXtpZih3aGYmJiFrLmVuZHNXaXRoKCd8Jyt3aGYpKWNvbnRpbnVl',
'O2NvbnN0IFtpZCx3XT1rLnNwbGl0KCd8Jyk7YmFzZSs9b3Blbk9mKGlkLHcpfQogIGNvbnN0IHA9YWRkRGF5cyhmcm9tLC0xKTtsZXQgb3Blbj1iYXNlO2Zv',
'cihjb25zdCBlIG9mIEUpb3Blbis9ZWZmZWN0KGUscCk7CiAgY29uc3QgaW5pdD0oKT0+KHtyZWM6MCxyZXQ6MCx4aW46MCxpc3M6MCx4b3V0OjAsYWRqOjAs',
'ZG1nOjAsaW5zcDowLHJwcjowLGRpc3A6MH0pO0IuZm9yRWFjaChiPT5PYmplY3QuYXNzaWduKGIsaW5pdCgpKSk7CiAgY29uc3QgaWR4PWQ9PmdyYW49PT0n',
'ZGF5Jz9NYXRoLnJvdW5kKChEYXRlLnBhcnNlKGQpLURhdGUucGFyc2UoZnJvbSkpLzg2NGU1KTpncmFuPT09J21vbnRoJz8oK2Quc2xpY2UoMCw0KS0rZnJv',
'bS5zbGljZSgwLDQpKSoxMisoK2Quc2xpY2UoNSw3KS0rZnJvbS5zbGljZSg1LDcpKTorZC5zbGljZSgwLDQpLStmcm9tLnNsaWNlKDAsNCk7CiAgZm9yKGNv',
'bnN0IGUgb2YgRSl7aWYoIWluRmxvdyhlLGZyb20sdG8pKWNvbnRpbnVlO2NvbnN0IGI9QltpZHgoZS5kKV07aWYoIWIpY29udGludWU7Y29uc3QgYz1JTl9U',
'W2UudF18fE9VVF9UW2UudF18fElORk9fVFtlLnRdO2lmKGMpYltjXSs9ZS5xfQogIGxldCBjdXI9b3Blbjtmb3IoY29uc3QgYiBvZiBCKXtiLm9wZW49Y3Vy',
'O2IuaW49Yi5yZWMrYi5yZXQrYi54aW47Yi5vdXQ9Yi5pc3MrYi54b3V0K2IuYWRqO2IuY2xvc2U9Y3VyK2IuaW4tYi5vdXQ7Y3VyPWIuY2xvc2U7Yi5lc3Q9',
'YWRkRGF5cyhiLmYsLTEpPE9QRU5fREFURX0KICBsZXQgZGlyZWN0PWJhc2U7Zm9yKGNvbnN0IGUgb2YgRSlkaXJlY3QrPWVmZmVjdChlLHRvKTsKICByZXR1',
'cm4ge0Isb3BlbixjbG9zZTpjdXIsZGlyZWN0fQp9Ci8qIC0tLS0gZmlsdGVyIHN0YXRlIC0tLS0gKi8KdWkucGY9dWkucGZ8fHt5OnRvZGF5KCkuc2xpY2Uo',
'MCw0KSxtOicnLGZyb206JycsdG86JycsZ3JhbjonYXV0bycsYWxsOmZhbHNlfTsKY29uc3QgeWVhcnNMaXN0PSgpPT5bLi4ubmV3IFNldChhbGxFdmVudHMo',
'KS5tYXAoZT0+ZS5kLnNsaWNlKDAsNCkpLmNvbmNhdCh0b2RheSgpLnNsaWNlKDAsNCkpKV0uZmlsdGVyKEJvb2xlYW4pLnNvcnQoKS5yZXZlcnNlKCk7CmZ1',
'bmN0aW9uIHBmUmFuZ2UoKXtjb25zdCBmPXVpLnBmOwogIGlmKGYuZnJvbSYmZi50byYmZi5mcm9tPD1mLnRvKXJldHVybiB7ZnJvbTpmLmZyb20sdG86Zi50',
'byxsYWJlbDpmLmZyb20rJyDihpIgJytmLnRvfTsKICBpZihmLnkmJmYubSl7Y29uc3QgeT0rZi55LG09K2YubTtyZXR1cm4ge2Zyb206eSsnLScrcGFkMiht',
'KSsnLTAxJyx0bzp5KyctJytwYWQyKG0pKyctJytwYWQyKGxhc3REYXkoeSxtKSksbGFiZWw6eSsnLScrcGFkMihtKX19CiAgaWYoZi55KXJldHVybiB7ZnJv',
'bTpmLnkrJy0wMS0wMScsdG86Zi55KyctMTItMzEnLGxhYmVsOmYueX07CiAgY29uc3QgZHM9YWxsRXZlbnRzKCkubWFwKGU9PmUuZCkuZmlsdGVyKEJvb2xl',
'YW4pLnNvcnQoKTtyZXR1cm4ge2Zyb206ZHNbMF18fHRvZGF5KCksdG86W2RzW2RzLmxlbmd0aC0xXXx8dG9kYXkoKSx0b2RheSgpXS5zb3J0KCkucG9wKCks',
'bGFiZWw6J9mD2YQg2KfZhNiz2YbZiNin2KonfX0KY29uc3QgZWZmR3Jhbj1yPT57Y29uc3QgZz11aS5wZi5ncmFuO2NvbnN0IGRheXM9KERhdGUucGFyc2Uo',
'ci50byktRGF0ZS5wYXJzZShyLmZyb20pKS84NjRlNSsxO2lmKGc9PT0nZGF5JylyZXR1cm4gZGF5cz4xMjA/J21vbnRoJzonZGF5JztpZihnPT09J21vbnRo',
'J3x8Zz09PSd5ZWFyJylyZXR1cm4gZztyZXR1cm4gZGF5czw9NjI/J2RheSc6ZGF5czw9MTEwMD8nbW9udGgnOid5ZWFyJ307CmZ1bmN0aW9uIHBmQmFyKHdp',
'dGhHcmFuKXtjb25zdCByPXBmUmFuZ2UoKSxmPXVpLnBmOwogIHJldHVybiBgPGRpdiBjbGFzcz0iY2FyZCBwZmJhciI+PGRpdiBjbGFzcz0icm93IiBzdHls',
'ZT0iYWxpZ24taXRlbXM6ZW5kIj48bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDEyMHB4Ij7Yp9mE2LPZhtipPHNlbGVjdCBkYXRhLXBmPSJ5Ij48b3B0aW9uIHZh',
'bHVlPSIiPtmD2YQg2KfZhNiz2YbZiNin2Ko8L29wdGlvbj4ke3llYXJzTGlzdCgpLm1hcCh5PT5gPG9wdGlvbiAke2YueT09PXkmJiFmLmZyb20/J3NlbGVj',
'dGVkJzonJ30+JHt5fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxMzBweCI+2KfZhNi02YfY',
'sTxzZWxlY3QgZGF0YS1wZj0ibSIgJHtmLnkmJiFmLmZyb20/Jyc6J2Rpc2FibGVkJ30+PG9wdGlvbiB2YWx1ZT0iIj7Zg9mEINin2YTYtNmH2YjYsTwvb3B0',
'aW9uPiR7Wy4uLkFycmF5KDEyKV0ubWFwKChfLGspPT5gPG9wdGlvbiB2YWx1ZT0iJHtrKzF9IiAkeytmLm09PT1rKzEmJiFmLmZyb20/J3NlbGVjdGVkJzon',
'J30+JHtrKzF9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD48bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDE2MHB4Ij7ZhdmGINmK2YjZhTxp',
'bnB1dCB0eXBlPSJkYXRlIiBkYXRhLXBmPSJmcm9tIiB2YWx1ZT0iJHtyLmZyb219Ij48L2xhYmVsPjxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTYwcHgiPtil',
'2YTZiSDZitmI2YU8aW5wdXQgdHlwZT0iZGF0ZSIgZGF0YS1wZj0idG8iIHZhbHVlPSIke3IudG99Ij48L2xhYmVsPiR7d2l0aEdyYW4/YDxsYWJlbCBzdHls',
'ZT0iZmxleDowIDEgMTMwcHgiPtin2YTYudix2LYg2KjZgDxzZWxlY3QgZGF0YS1wZj0iZ3JhbiI+JHtbWydhdXRvJywn2KrZhNmC2KfYptmKJ10sWydkYXkn',
'LCfZitmI2YUnXSxbJ21vbnRoJywn2LTZh9ixJ10sWyd5ZWFyJywn2LPZhtipJ11dLm1hcCgoW2ssdl0pPT5gPG9wdGlvbiB2YWx1ZT0iJHtrfSIgJHtmLmdy',
'YW49PT1rPydzZWxlY3RlZCc6Jyd9PiR7dn08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPmA6Jyd9PGxhYmVsIHN0eWxlPSJmbGV4OjAg',
'MSAxNDBweCI+2KfZhNmF2K7YstmGPHNlbGVjdCBkYXRhLXBmPSJ3aCI+PG9wdGlvbiB2YWx1ZT0iIj7Yp9mE2YXYrtiy2YbZitmGPC9vcHRpb24+JHtXSC5t',
'YXAodz0+YDxvcHRpb24gJHtmaWx0ZXI9PT13PydzZWxlY3RlZCc6Jyd9PiR7d308L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPjwvZGl2',
'PjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtcGZxPSJ0b2RheSI+2KfZhNmK2YjZhTwv',
'YnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1wZnE9Im1vbnRoIj7Zh9iw2Kcg2KfZhNi02YfYsTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIg',
'ZGF0YS1wZnE9InllYXIiPtmH2LDZhyDYp9mE2LPZhtipPC9idXR0b24+PHNwYW4gY2xhc3M9Im11dCI+2KfZhNmB2KrYsdipINin2YTZhdi52LHZiNi22Kk6',
'IDxiIGRpcj0ibHRyIj4ke2VzYyhyLmxhYmVsKX08L2I+PC9zcGFuPjwvZGl2PjwvZGl2PmB9CmZ1bmN0aW9uIHBmU2V0KGssdil7Y29uc3QgZj11aS5wZjsK',
'ICBpZihrPT09J3knKXtmLnk9djtmLm09Jyc7Zi5mcm9tPWYudG89Jyd9CiAgZWxzZSBpZihrPT09J20nKXtmLm09djtmLmZyb209Zi50bz0nJ30KICBlbHNl',
'IGlmKGs9PT0nZnJvbSd8fGs9PT0ndG8nKXtjb25zdCBvPWs9PT0nZnJvbSc/e2Zyb206dix0bzpmLnRvfHxwZlJhbmdlKCkudG99Ontmcm9tOmYuZnJvbXx8',
'cGZSYW5nZSgpLmZyb20sdG86dn07aWYoIW8uZnJvbXx8IW8udG8pcmV0dXJuO2lmKG8uZnJvbT5vLnRvKXt0b2FzdCgn2KrYp9ix2YrYriDYp9mE2KjYr9in',
'2YrYqSDYqNi52K8g2KrYp9ix2YrYriDYp9mE2YbZh9in2YrYqScpO3JldHVybn1mLmZyb209by5mcm9tO2YudG89by50b30KICBlbHNlIGlmKGs9PT0nZ3Jh',
'bicpZi5ncmFuPXY7CiAgZWxzZSBpZihrPT09J3doJylmaWx0ZXI9djsKICB1aS5wYWdlPTA7cmVuZGVyKCl9CmZ1bmN0aW9uIHBmUXVpY2soayl7Y29uc3Qg',
'dD10b2RheSgpLGY9dWkucGY7Zi5mcm9tPWYudG89Jyc7Zi55PXQuc2xpY2UoMCw0KTtmLm09az09PSdtb250aCc/U3RyaW5nKCt0LnNsaWNlKDUsNykpOicn',
'O2lmKGs9PT0ndG9kYXknKXtmLmZyb209Zi50bz10fXVpLnBhZ2U9MDtyZW5kZXIoKX0KLyogLS0tLSByZWNvbmNpbGlhdGlvbiAtLS0tICovCmZ1bmN0aW9u',
'IGNoZWNrcyhmcm9tLHRvLHdoZil7CiAgY29uc3QgRT1hbGxFdmVudHMoKSxvdXQ9W10sQz1jYWxjKGZyb20sdG8sd2hmLEUpLEFMTD1jYWxjKCcwMDAwLTAx',
'LTAxJywnOTk5OS0xMi0zMScsd2hmLEUpOwogIGNvbnN0IG9rPSh0LGQpPT5vdXQucHVzaCh7czonb2snLHQsZH0pLGJhZD0odCxkKT0+b3V0LnB1c2goe3M6',
'J2JhZCcsdCxkfSksd2Fybj0odCxkKT0+b3V0LnB1c2goe3M6J3dhcm4nLHQsZH0pOwogIGNvbnN0IHN0Tm93PU9iamVjdC5lbnRyaWVzKFNUKS5maWx0ZXIo',
'KFtrXSk9PiF3aGZ8fGsuZW5kc1dpdGgoJ3wnK3doZikpLnJlZHVjZSgocyxbLHZdKT0+cyt2LmF2LDApOwogIGNvbnN0IG1pc209QUxMLnJvd3MuZmlsdGVy',
'KHI9Pk1hdGguYWJzKHIuY2xvc2UtU1Rbci5rXS5hdik+MWUtNik7CiAgKG1pc20ubGVuZ3RofHxNYXRoLmFicyhBTEwuVC5jbG9zZS1zdE5vdyk+MWUtNj9i',
'YWQ6b2spKCfYp9mE2LHYtdmK2K8g2KfZhNit2KfZhNmKINin2YTZhdit2LPZiNioINmF2YYg2KfZhNit2LHZg9in2KogPSDYsdi12YrYryDYp9mE2YbYuNin',
'2YUgKNit2KfZhNipINin2YTZhdiu2LLZiNmGINmI2KfZhNij2LXZhtin2YEpJywn2KXYrNmF2KfZhNmKICcrZm10KEFMTC5ULmNsb3NlKSsnINmF2YLYp9io',
'2YQgJytmbXQoc3ROb3cpKyhtaXNtLmxlbmd0aD8nIMK3ICcrbWlzbS5sZW5ndGgrJyDYtdmG2YEg2YXYrtiq2YTZgSc6JycpKTsKICBjb25zdCBpZG49Qy5y',
'b3dzLmZpbHRlcihyPT5yLmJhZCkubGVuZ3RoOyhpZG4/YmFkOm9rKSgn2YTZg9mEINi12YbZgTog2KPZiNmEINin2YTZgdiq2LHYqSArINin2YTZiNin2LHY',
'ryDiiJIg2KfZhNi12KfYr9ixID0g2KLYrtixINin2YTZgdiq2LHYqScsaWRuP2lkbisnINi12YbZgSDZhNinINmK2KrYt9in2KjZgic6J9mD2YQg2KfZhNij',
'2LXZhtin2YEgKCcrQy5yb3dzLmxlbmd0aCsnKSDZhdiq2LfYp9io2YLYqScpOwogIGNvbnN0IGlzcz1tb3ZlcygpLmZpbHRlcihtPT5tLnR5cGU9PT0nSXNz',
'dWUnJiYoIXdoZnx8bS53aD09PXdoZikmJlNUW20uaXRlbSsnfCcrbS53aF0pLmZpbHRlcihtPT57Y29uc3QgZD1lZmZEYXRlKG0uZGF0ZSk7cmV0dXJuIGQm',
'JmQ+PWZyb20mJmQ8PXRvJiYoIW0ucGFzdCYmIW0uaGlzdHx8ZDw9T1BFTl9EQVRFKX0pLnJlZHVjZSgocyxtKT0+cytudW0obS5xdHkpLDApOwogIChNYXRo',
'LmFicyhpc3MtQy5ULmlzcyk+MWUtNj9iYWQ6b2spKCfYpdis2YXYp9mE2Yog2KfZhNi12LHZgSDZgdmKINmH2LDZhyDYp9mE2YHYqtix2KkgPSDYpdis2YXY',
'p9mE2Yog2KfZhNi12LHZgSDZgdmKINiz2KzZhCDYp9mE2K3YsdmD2KfYqicsZm10KEMuVC5pc3MpKycg2YXZgtin2KjZhCAnK2ZtdChpc3MpKTsKICBjb25z',
'dCBTPXNlcmllcyhmcm9tLHRvLHdoZixlZmZHcmFuKHtmcm9tLHRvfSksRSk7KE1hdGguYWJzKFMuY2xvc2UtUy5kaXJlY3QpPjFlLTZ8fE1hdGguYWJzKFMu',
'Y2xvc2UtQy5ULmNsb3NlKT4xZS02P2JhZDpvaykoJ9is2K/ZiNmEINin2YTZgdiq2LHYp9iqICjZitmI2YUv2LTZh9ixL9iz2YbYqSkg2YrYt9mE2Lkg2YbZ',
'gdizINin2YTYsdi12YrYryDYp9mE2K7Yqtin2YXZiiDZhNmE2KPYtdmG2KfZgScsZm10KFMuY2xvc2UpKycgLyAnK2ZtdChTLmRpcmVjdCkrJyAvICcrZm10',
'KEMuVC5jbG9zZSkpOwogIGNvbnN0IE9EPWNhbGMoT1BFTl9EQVRFLE9QRU5fREFURSx3aGYsRSksY250PU9iamVjdC5lbnRyaWVzKFNUKS5maWx0ZXIoKFtr',
'XSk9PiF3aGZ8fGsuZW5kc1dpdGgoJ3wnK3doZikpLnJlZHVjZSgocyxba10pPT5zK29wZW5PZiguLi5rLnNwbGl0KCd8JykpLDApOwogIChNYXRoLmFicyhP',
'RC5ULmNsb3NlLWNudCk+MWUtNj93YXJuOm9rKSgn2LHYtdmK2K8gJytPUEVOX0RBVEUrJyDYp9mE2YXYrdiz2YjYqCA9INin2YTYrNix2K8g2KfZhNin2YHY',
'qtiq2KfYrdmKINmB2Yog2KfZhNi02YrYqicsTWF0aC5hYnMoT0QuVC5jbG9zZS1jbnQpPjFlLTY/J9mF2K7YqtmE2YE6ICcrZm10KE9ELlQuY2xvc2UpKycg',
'2YXZgtin2KjZhCAnK2ZtdChjbnQpKycgKNmB2YrZhyDYrdix2YPYp9iqINmF2LPYrNmE2Kkg2KjYqtin2LHZitiuINmC2KjZhCDYp9mE2KzYsdivKSc6Zm10',
'KGNudCkpOwogIGNvbnN0IHVuZDA9RS5maWx0ZXIoZT0+ZS51bmRhdGVkKS5sZW5ndGg7aWYodW5kMCliYWQoJ9it2LHZg9in2Kog2K3Yp9mE2YrYqSDYqNiv',
'2YjZhiDYqtin2LHZitiuINi12KfZhNitICjZhdit2LPZiNio2Kkg2YHZiiDYo9mI2YQg2YrZiNmFINio2LnYryDYp9mE2KzYsdivKScsdW5kMCsnINit2LHZ',
'g9ip2Iwg2KfZg9iq2KjZiiDZhNmH2Kcg2KrYp9ix2YrYriDZgdmKINin2YTYtNmK2KonKTsKICBjb25zdCBlYXJseT1UWC5maWx0ZXIodD0+ZWZmRGF0ZSh0',
'LmRhdGUpJiZlZmZEYXRlKHQuZGF0ZSk8PU9QRU5fREFURSkubGVuZ3RoO2lmKGVhcmx5KXdhcm4oJ9it2LHZg9in2Kog2YXYs9is2YTYqSDYqNiq2KfYsdmK',
'2K4g2YrYs9in2YjZiiDYo9mIINmC2KjZhCDYqtin2LHZitiuINin2YTYrNix2K8nLGVhcmx5Kycg2K3YsdmD2Kkg2YXYrdiz2YjYqNipINmB2YjZgiDYp9mE',
'2KzYsdiv2Iwg2LHYp9is2LnZitmH2KcnKTsKICBjb25zdCB1bmQ9Wy4uLmhpc3QsLi4uUEFTVF0uZmlsdGVyKG09PiFlZmZEYXRlKG0uZGF0ZSkpLmxlbmd0',
'aDtpZih1bmQpd2Fybign2K3YsdmD2KfYqiDYo9ix2LTZitmBINio2K/ZiNmGINij2Yog2KrYp9ix2YrYriAo2YXYtCDYr9in2K7ZhNipINmB2Yog2KPZiiDZ',
'gdiq2LHYqSknLHVuZCsnINit2LHZg9ipJyk7CiAgY29uc3QgbW89Wy4uLmhpc3QsLi4uUEFTVF0uZmlsdGVyKG09Pi9eXGR7NH0tXGR7Mn0kLy50ZXN0KFN0',
'cmluZyhtLmRhdGUpKSkubGVuZ3RoO2lmKG1vKXdhcm4oJ9it2LHZg9in2Kog2KPYsdi02YrZgSDZhdi52LHZiNmBINi02YfYsdmH2Kcg2KjYsyAo2YXYrdiz',
'2YjYqNipINmB2Yog2KPZiNmEINin2YTYtNmH2LEpJyxtbysnINit2LHZg9ipJyk7CiAgY29uc3QgZng9aGlzdC5maWx0ZXIobT0+bS5maXgpO2lmKGZ4Lmxl',
'bmd0aCl3YXJuKCfYqtmI2KfYsdmK2K4g2KfYqti12YTYrdiqICjZitmI2YUg2YjYtNmH2LEg2YXZgtmE2YjYqNmK2YYg2KjYudivINiq2KfYsdmK2K4g2KfZ',
'hNis2LHYryknLGZ4Lmxlbmd0aCsnINit2LHZg9ipICjZhdir2KfZhDogJytmeFswXS5maXgrJyDihpAgJytmeFswXS5kYXRlKycpJyk7CiAgY29uc3QgbGF0',
'ZT1bLi4uaGlzdCwuLi5QQVNUXS5maWx0ZXIobT0+ZWZmRGF0ZShtLmRhdGUpPk9QRU5fREFURSkubGVuZ3RoO2lmKGxhdGUpd2Fybign2K3YsdmD2KfYqiDY',
'o9ix2LTZitmBINio2KrYp9ix2YrYriDYqNi52K8g2KfZhNis2LHYryDYp9mE2KfZgdiq2KrYp9it2YogKNmF2LQg2YXYrdiz2YjYqNipKScsbGF0ZSsnINit',
'2LHZg9ipJyk7CiAgaWYoc2tpcHBlZEV2Lmxlbmd0aCl7Y29uc3QgZWZmPXNraXBwZWRFdi5maWx0ZXIobT0+U0lHTihtLnR5cGUpKS5sZW5ndGgsZXg9c2tp',
'cHBlZEV2WzBdOyhlZmY/YmFkOndhcm4pKCfYrdix2YPYp9iqINi12YbZgdmH2Kcg2KPZiCDZhdiu2LLZhtmH2Kcg2LrZitixINmF2LnYsdmI2YEgKNmF2LQg',
'2YXYrdiz2YjYqNipINmB2Yog2KfZhNij2LHYtdiv2KkpJyxza2lwcGVkRXYubGVuZ3RoKycg2K3YsdmD2KknKyhlZmY/JyDZhdmG2YfYpyAnK2VmZisnINio',
'2KrYo9ir2LEg2LnZhNmJINin2YTYsdi12YrYryc6JyAo2YbZiNi52YfYpyDZhdio2YrYo9ir2LHYtCDYudmE2Ykg2KfZhNmF2KrYp9itKScpKycgwrcg2YXY',
'q9in2YQ6ICcrdG5hbWUoZXgudHlwZSkrJyDYtdmG2YEgJytleC5pdGVtKycg2KjYqtin2LHZitiuICcrZXguZGF0ZSsnINil2LDZhiAnKyhleC5yZWZ8fCfi',
'gJQnKSsnIMK3INmE2KfYstmFINmK2KrYrdiv2K8g2KfZhNmF2K7YstmGINij2Ygg2KfZhNi12YbZgSDZhdmGINin2YTYtNmK2KonKX1lbHNlIG9rKCfZg9mE',
'INin2YTYrdix2YPYp9iqINmF2LHYqNmI2LfYqSDYqNi12YbZgSDZiNmF2K7YstmGINmF2LnYsdmI2YHZitmGJywnJyk7CiAgY29uc3QgZmlyc3Q9YWxsRXZl',
'bnRzKCkuZmlsdGVyKGU9PmUuc3JjIT09J3R4JyYmZS5kKS5tYXAoZT0+ZS5kKS5zb3J0KClbMF07CiAgaWYoZmlyc3Qpe2NvbnN0IHo9Y2FsYyhmaXJzdCxm',
'aXJzdCwnJyxFKSxuZWc9ei5yb3dzLmZpbHRlcihyPT5yLm9wZW48MCkubGVuZ3RoO2lmKG5lZyl3YXJuKCfYo9ix2LXYr9ipINiq2YLYr9mK2LHZitipINmC',
'2KjZhCDYp9mE2KzYsdivOiDYo9i12YbYp9mBINix2LXZitiv2YfYpyDYp9mE2YXYtNiq2YIg2YHZiiDYo9mI2YQg2KfZhNiz2KzZhCDYs9in2YTYqCcsbmVn',
'Kycg2LXZhtmBL9mF2K7YstmG2Iwg2YrYudmG2Yog2YHZitmHINin2LPYqtmE2KfZhdin2Kog2YXYtCDZhdiz2KzZhNipINmB2Yog2KfZhNiz2KzZhC4g2KfZ',
'hNij2LHYtdiv2Kkg2YLYqNmEICcrT1BFTl9EQVRFKycg2KrZgtiv2YrYsdmK2KkuJyk7ZWxzZSBvaygn2KfZhNij2LHYtdiv2Kkg2KfZhNmF2LTYqtmC2Kkg',
'2YLYqNmEINin2YTYrNix2K8g2YPZhNmH2Kcg2YXZiNis2KjYqScsJycpfQogIGNvbnN0IHBlbmQ9VFguZmlsdGVyKHQ9PmNoZWNrKHQpKS5sZW5ndGg7aWYo',
'cGVuZCl3YXJuKCfYrdix2YPYp9iqINiq2K3Yqtin2Kwg2YXYsdin2KzYudipINij2Ygg2KrZiNmC2YrYuScscGVuZCsnINit2LHZg9ipJyk7CiAgcmV0dXJu',
'IG91dH0KLyogLS0tLSBiYWxhbmNlcyBwYWdlIC0tLS0gKi8KY29uc3QgQkFMX0g9WyfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9ij2YjZhCDYp9mE2YHY',
'qtix2KknLCfYp9iz2KrZhNin2YUnLCfZhdix2KrYrNi5INiz2YTZitmFJywn2KrYrdmI2YrZhCDZiNin2LHYrycsJ9i12LHZgScsJ9iq2K3ZiNmK2YQg2LXY',
'p9iv2LEnLCfYqtiz2YjZitipICjiiJIpJywn2KLYrtixINin2YTZgdiq2LHYqScsJ9iq2KfZhNmBINix2KfYrNi5J107CmZ1bmN0aW9uIGJhbFJvd3MoQyl7',
'Y29uc3QgbT1uZXcgTWFwKCk7Zm9yKGNvbnN0IHIgb2YgQy5yb3dzKXtjb25zdCBrPWZpbHRlcj9yLms6ci5pZDtsZXQgeD1tLmdldChrKTtpZigheCl7eD17',
'aWQ6ci5pZCxvcGVuOjAscmVjOjAscmV0OjAseGluOjAsaXNzOjAseG91dDowLGFkajowLGNsb3NlOjAsZG1nOjB9O20uc2V0KGsseCl9Zm9yKGNvbnN0IGYg',
'b2YgWydvcGVuJywncmVjJywncmV0JywneGluJywnaXNzJywneG91dCcsJ2FkaicsJ2Nsb3NlJywnZG1nJ10peFtmXSs9cltmXX0KICBsZXQgTD1bLi4ubS52',
'YWx1ZXMoKV0uZmlsdGVyKHg9Pm1hdGNoKEJZW3guaWRdLHVpLmJxfHwnJykpO2lmKCF1aS5wZi5hbGwpTD1MLmZpbHRlcih4PT54Lm9wZW58fHguY2xvc2V8',
'fHgucmVjfHx4LnJldHx8eC54aW58fHguaXNzfHx4LnhvdXR8fHguYWRqfHx4LmRtZyk7cmV0dXJuIEwuc29ydCgoYSxiKT0+KEJZW2EuaWRdLmNvZGUpLmxv',
'Y2FsZUNvbXBhcmUoQllbYi5pZF0uY29kZSkpfQpmdW5jdGlvbiBiYWxUYWJsZSgpe2NvbnN0IHI9cGZSYW5nZSgpLEM9Y2FsYyhyLmZyb20sci50byxmaWx0',
'ZXIpLEw9YmFsUm93cyhDKSxwZz1wYWdlcihMLmxlbmd0aCw0MCksVD1DLlQ7CiAgY29uc3QgdG90PWA8dHIgc3R5bGU9ImZvbnQtd2VpZ2h0OjcwMDtiYWNr',
'Z3JvdW5kOnZhcigtLXNvZnQpIj48dGQgY29sc3Bhbj0iMiI+2KfZhNil2KzZhdin2YTZiiAoJHtDLnJvd3MubGVuZ3RoPyfZg9mEINin2YTYo9i12YbYp9mB',
'JzonJ30pPC90ZD48dGQ+JHtmbXQoVC5vcGVuKX08L3RkPjx0ZD4ke2ZtdChULnJlYyl9PC90ZD48dGQ+JHtmbXQoVC5yZXQpfTwvdGQ+PHRkPiR7Zm10KFQu',
'eGluKX08L3RkPjx0ZD4ke2ZtdChULmlzcyl9PC90ZD48dGQ+JHtmbXQoVC54b3V0KX08L3RkPjx0ZD4ke2ZtdChULmFkail9PC90ZD48dGQ+JHtmbXQoVC5j',
'bG9zZSl9PC90ZD48dGQ+JHtmbXQoVC5kbWcpfTwvdGQ+PC90cj5gOwogIHJldHVybiB0YWJsZShCQUxfSCx0b3QrTC5zbGljZSh1aS5wYWdlKjQwLHVpLnBh',
'Z2UqNDArNDApLm1hcCh4PT5gPHRyPjx0ZD4ke2l0ZW1MaW5rKHguaWQpfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKEJZW3guaWRdLm5hbWUp',
'fTwvYmRpPjwvdGQ+PHRkPiR7Zm10KHgub3Blbil9PC90ZD48dGQ+JHtmbXQoeC5yZWMpfTwvdGQ+PHRkPiR7Zm10KHgucmV0KX08L3RkPjx0ZD4ke2ZtdCh4',
'Lnhpbil9PC90ZD48dGQ+JHtmbXQoeC5pc3MpfTwvdGQ+PHRkPiR7Zm10KHgueG91dCl9PC90ZD48dGQ+JHtmbXQoeC5hZGopfTwvdGQ+PHRkPjxiPiR7Zm10',
'KHguY2xvc2UpfTwvYj48L3RkPjx0ZD4ke2ZtdCh4LmRtZyl9PC90ZD48L3RyPmApLmpvaW4oJycpLCfZhNinINiq2YjYrNivINij2LXZhtin2YEg2KjYrdix',
'2YPYqSDYo9mIINix2LXZitivINmB2Yog2YfYsNmHINin2YTZgdiq2LHYqScpK3BnfQpWSUVXUy5iYWw9KCk9Pntjb25zdCByPXBmUmFuZ2UoKSxnPWVmZkdy',
'YW4ociksUz1zZXJpZXMoci5mcm9tLHIudG8sZmlsdGVyLGcpLEM9Y2FsYyhyLmZyb20sci50byxmaWx0ZXIpLGNrPWNoZWNrcyhyLmZyb20sci50byxmaWx0',
'ZXIpLG5iPWNrLmZpbHRlcih4PT54LnM9PT0nYmFkJykubGVuZ3RoLG53PWNrLmZpbHRlcih4PT54LnM9PT0nd2FybicpLmxlbmd0aDsKICBjb25zdCBlc3Q9',
'ci5mcm9tPD1PUEVOX0RBVEU7CiAgcmV0dXJuIHBmQmFyKHRydWUpK2A8ZGl2IGNsYXNzPSJncmlkIGc0Ij4ke1tbJ9ix2LXZitivINij2YjZhCDYp9mE2YHY',
'qtix2KknLEMuVC5vcGVuXSxbJ9il2KzZhdin2YTZiiDYp9mE2YjYp9ix2K8nLEMuVC5pbl0sWyfYpdis2YXYp9mE2Yog2KfZhNi12KfYr9ixJyxDLlQub3V0',
'XSxbJ9ix2LXZitivINii2K7YsSDYp9mE2YHYqtix2KknLEMuVC5jbG9zZV1dLm1hcCgoW2wsdl0pPT5gPGRpdiBjbGFzcz0iY2FyZCBrcGkiPjxzcGFuPiR7',
'bH08L3NwYW4+PGI+JHtmbXQodil9PC9iPjwvZGl2PmApLmpvaW4oJycpfTwvZGl2PgogICR7ZXN0P2A8ZGl2IGNsYXNzPSJjYXJkIiBzdHlsZT0iYm9yZGVy',
'LWNvbG9yOnZhcigtLXcyKSI+PGI+2KrZhtio2YrZhzo8L2I+INin2YTZgdiq2LHYqSDZgdmK2YfYpyDYo9mK2KfZhSDZgtio2YQg2KfZhNis2LHYryDYp9mE',
'2KfZgdiq2KrYp9it2YogKCR7ZXNjKE9QRU5fREFURSl9KS4g2KfZhNij2LHYtdiv2Kkg2YLYqNmEINin2YTYqtin2LHZitiuINiv2YcgPGI+2KrZgtiv2YrY',
'sdmK2Kk8L2I+OiDYqNiq2KrYrdiz2Kgg2KjYp9mE2LHYrNmI2Lkg2YXZhiDYp9mE2KzYsdivINmI2LnZg9izINit2LHZg9in2Kog2KfZhNiz2KzZhNiMINmI',
'2YXZgdmK2LQg2KzYsdivINmB2LnZhNmKINmE2YfYpy48L2Rpdj5gOicnfQogIDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1',
'c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+2KfZhNij2LHYtdiv2Kkg2K3Ys9ioICR7Zz09PSdkYXknPyfYp9mE2YrZiNmFJzpnPT09J21vbnRo',
'Jz8n2KfZhNi02YfYsSc6J9in2YTYs9mG2KknfTwvaDI+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY3N2QmFsIj7Yqti12K/ZitixIEV4Y2VsL0NT',
'VjwvYnV0dG9uPjwvZGl2PiR7dGFibGUoWyfYp9mE2YHYqtix2KknLCfYo9mI2YQg2KfZhNmB2KrYsdipJywn2YjYp9ix2K8nLCfZhdix2KrYrNi5INiz2YTZ',
'itmFJywn2LXYsdmBJywn2LXYp9iv2LEg2KLYrtixJywn2KLYrtixINin2YTZgdiq2LHYqScsJ9iq2KfZhNmBINix2KfYrNi5JywnJ10sUy5CLm1hcChiPT5g',
'PHRyPjx0ZCBkaXI9Imx0ciI+JHtlc2MoYi5sKX08L3RkPjx0ZD4ke2ZtdChiLm9wZW4pfTwvdGQ+PHRkPiR7Zm10KGIucmVjK2IueGluKX08L3RkPjx0ZD4k',
'e2ZtdChiLnJldCl9PC90ZD48dGQ+JHtmbXQoYi5pc3MpfTwvdGQ+PHRkPiR7Zm10KGIueG91dCtiLmFkail9PC90ZD48dGQ+PGI+JHtmbXQoYi5jbG9zZSl9',
'PC9iPjwvdGQ+PHRkPiR7Zm10KGIuZG1nKX08L3RkPjx0ZD4ke2IuZXN0Pyc8c3BhbiBjbGFzcz0icGlsbCB3YXJuIj7YqtmC2K/Zitix2Yo8L3NwYW4+Jzon',
'PHNwYW4gY2xhc3M9InBpbGwgb2siPtmB2LnZhNmKPC9zcGFuPid9PC90ZD48L3RyPmApLmpvaW4oJycpK2A8dHIgc3R5bGU9ImZvbnQtd2VpZ2h0OjcwMDti',
'YWNrZ3JvdW5kOnZhcigtLXNvZnQpIj48dGQ+2KfZhNil2KzZhdin2YTZijwvdGQ+PHRkPiR7Zm10KFMub3Blbil9PC90ZD48dGQ+JHtmbXQoQy5ULnJlYytD',
'LlQueGluKX08L3RkPjx0ZD4ke2ZtdChDLlQucmV0KX08L3RkPjx0ZD4ke2ZtdChDLlQuaXNzKX08L3RkPjx0ZD4ke2ZtdChDLlQueG91dCtDLlQuYWRqKX08',
'L3RkPjx0ZD4ke2ZtdChTLmNsb3NlKX08L3RkPjx0ZD4ke2ZtdChDLlQuZG1nKX08L3RkPjx0ZD48L3RkPjwvdHI+YCl9PHAgY2xhc3M9Im11dCI+wqvZiNin',
'2LHYr8K7ID0g2KfYs9iq2YTYp9mFICsg2KrYrdmI2YrZhCDZiNin2LHYryArINiu2LHZiNisINmF2YYg2KfZhNmB2K3YtS/YudmI2K/YqSDZhdmGINin2YTY',
'pdi12YTYp9itICsg2KrYs9mI2YrYqSDYqNin2YTYstmK2KfYr9ipLiDCq9i12KfYr9ixINii2K7YscK7ID0g2KrYrdmI2YrZhCDYtdin2K/YsSArINiq2LPZ',
'iNmK2Kkg2KjYp9mE2LnYrNiyLjwvcD48L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIj48aDI+2KrZgdi12YrZhCDYp9mE2KPYtdmG2KfZgTwvaDI+PGRpdiBj',
'bGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbTo4cHgiPjxsYWJlbD7YqNit2Ks8aW5wdXQgaWQ9ImJxIiB2YWx1ZT0iJHtlc2ModWkuYnF8fCcnKX0i',
'PjwvbGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMCBhdXRvO2FsaWduLXNlbGY6ZW5kIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIGRhdGEtcGY9ImFsbCIg',
'JHt1aS5wZi5hbGw/J2NoZWNrZWQnOicnfSBzdHlsZT0id2lkdGg6YXV0byI+INil2LjZh9in2LEg2KfZhNij2LXZhtin2YEg2KjYr9mI2YYg2K3YsdmD2Kk8',
'L2xhYmVsPjwvZGl2PjxkaXYgaWQ9Imxpc3QiPiR7YmFsVGFibGUoKX08L2Rpdj48L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIj48aDI+2YHYrdmI2LXYp9iq',
'INin2YTZhdi32KfYqNmC2KkgPHNwYW4gY2xhc3M9InBpbGwgJHtuYj8nbG93Jzpudz8nd2Fybic6J29rJ30iPiR7bmI/bmIrJyDYrti32KMnOm53P253Kycg',
'2YXZhNin2K3YuNipJzon2LPZhNmK2YUnfTwvc3Bhbj48L2gyPjx1bCBjbGFzcz0ibGlzdCI+JHtjay5tYXAoeD0+YDxsaT48c3Bhbj4ke3gucz09PSdvayc/',
'J+KchSc6eC5zPT09J2JhZCc/J+KdjCc6J+KaoO+4jyd9ICR7ZXNjKHgudCl9PC9zcGFuPjxzcGFuIGNsYXNzPSJtdXQiIHN0eWxlPSJ0ZXh0LWFsaWduOmVu',
'ZCI+JHtlc2MoeC5kKX08L3NwYW4+PC9saT5gKS5qb2luKCcnKX08L3VsPjwvZGl2PmB9OwpmdW5jdGlvbiBjc3ZCYWwoKXtjb25zdCByPXBmUmFuZ2UoKSxD',
'PWNhbGMoci5mcm9tLHIudG8sZmlsdGVyKSxTPXNlcmllcyhyLmZyb20sci50byxmaWx0ZXIsZWZmR3JhbihyKSk7CiAgY3N2KCdiYWxhbmNlcy0nK3IuZnJv',
'bSsnXycrci50bysnLmNzdicsW1snUGVyaW9kJywnT3BlbmluZycsJ1JlY2VpcHQnLCdSZXR1cm5lZCBPSycsJ1RyYW5zZmVyIGluJywnSXNzdWUnLCdUcmFu',
'c2ZlciBvdXQnLCdBZGp1c3QgKC0pJywnQ2xvc2luZycsJ0RhbWFnZWQgcmV0dXJuZWQnLCdCYXNpcyddLC4uLlMuQi5tYXAoYj0+W2IubCxiLm9wZW4sYi5y',
'ZWMsYi5yZXQsYi54aW4sYi5pc3MsYi54b3V0LGIuYWRqLGIuY2xvc2UsYi5kbWcsYi5lc3Q/J2VzdGltYXRlZCc6J2FjdHVhbCddKSxbXSxbJ0l0ZW0gSUQn',
'LCdJdGVtIENvZGUnLCdEZXNjcmlwdGlvbicsJ09wZW5pbmcnLCdSZWNlaXB0JywnUmV0dXJuZWQgT0snLCdUcmFuc2ZlciBpbicsJ0lzc3VlJywnVHJhbnNm',
'ZXIgb3V0JywnQWRqdXN0ICgtKScsJ0Nsb3NpbmcnLCdEYW1hZ2VkIHJldHVybmVkJ10sLi4uYmFsUm93cyhDKS5tYXAoeD0+W3guaWQsQllbeC5pZF0uY29k',
'ZSxCWVt4LmlkXS5uYW1lLHgub3Blbix4LnJlYyx4LnJldCx4Lnhpbix4Lmlzcyx4LnhvdXQseC5hZGoseC5jbG9zZSx4LmRtZ10pLFsnVE9UQUwnLCcnLCcn',
'LEMuVC5vcGVuLEMuVC5yZWMsQy5ULnJldCxDLlQueGluLEMuVC5pc3MsQy5ULnhvdXQsQy5ULmFkaixDLlQuY2xvc2UsQy5ULmRtZ11dKX0Kd2luZG93Ll9f',
'YmI9e2NhbGMsc2VyaWVzLGNoZWNrcyxhbGxFdmVudHMscGZSYW5nZSxlZmZEYXRlLGdldCBPUEVOX0RBVEUoKXtyZXR1cm4gT1BFTl9EQVRFfX07CgovKiAt',
'LS0tLS0tLS0tIGZpeCBhIGZsYWdnZWQgbW92ZW1lbnQgc3RyYWlnaHQgZnJvbSB0aGUgYWxlcnQgLS0tLS0tLS0tLSAqLwpjb25zdCBGSVhGPXsn2KfZhNmF',
'2K7YstmGINmG2KfZgti1Jzond2gnLCfYsdmC2YUg2KfZhNil2LDZhiDZhtin2YLYtSc6J3JlZicsJ9in2YTZhdiz2KrZhNmFINmG2KfZgti1JzoncmVjdics',
'J9in2YTZhdmP2LPZhNmQ2ZHZhSDZhtin2YLYtSc6J2hhbmQnLCfYqNin2YbYqti42KfYsSDYp9mE2KrZiNmC2YrYuSc6J3dzaWcnfTsKZnVuY3Rpb24gZml4',
'VHgoaWQpewogIGNvbnN0IHQ9VFguZmluZCh4PT54LmlkPT09aWQpO2lmKCF0KXJldHVybiB0b2FzdCgn2KfZhNit2LHZg9ipINiv2Yog2YXYtCDZhdmI2KzZ',
'iNiv2KknKTsKICBjb25zdCBjPWNoZWNrKHQpLGY9RklYRltjXXx8JycsaGVhZD1gPGgyPiR7dG5hbWUodC50eXBlKX0gwrcgPGJkaT4ke2VzYyhCWVt0Lml0',
'ZW1dPy5uYW1lfHx0Lml0ZW0pfTwvYmRpPjwvaDI+PHAgY2xhc3M9Im11dCI+JHtlc2ModC5kYXRlKX0gwrcg2KfZhNmD2YXZitipICR7Zm10KHQucXR5KX0k',
'e3Qud2g/JyDCtyAnK2VzYyh0LndoKTonJ30gwrcg2KXYsNmGICR7ZXNjKHQucmVmfHwn4oCUJyl9PC9wPmA7CiAgY29uc3QgY2xvc2U9JzxidXR0b24gdHlw',
'ZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2LrZhNin2YI8L2J1dHRvbj4nOwogIGlmKCFjKXskKCcjZGxnJykuaW5uZXJIVE1M',
'PWhlYWQrJzxwPtin2YTYrdix2YPYqSDYr9mKINiz2YTZitmF2Kkg2YjZhdmB2YrYtCDYudmE2YrZh9inINmF2YTYp9it2LjYp9iqLjwvcD48ZGl2IGNsYXNz',
'PSJyb3ciPicrY2xvc2UrJzwvZGl2Pic7aWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTtyZXR1cm59CiAgaWYoYz09PSfYsdmC2YUg',
'2LXZhtmBINi62YrYsSDZhdi52LHZiNmBJ3x8Yz09PSfYqtit2YjZitmEINi62YrYsSDZhdiq2YjYp9iy2YYnfHwoIUdTJiZ0LnNoZWV0KSl7CiAgICBjb25z',
'dCB3aHk9Yz09PSfYqtit2YjZitmEINi62YrYsSDZhdiq2YjYp9iy2YYnPyfYp9mE2KrYrdmI2YrZhCDYr9mHINmD2YXZitmR2KrYpyDYp9mE2LXYp9iv2LEg',
'2YjYp9mE2YjYp9ix2K8g2YHZitmHINmF2LQg2YXYqtiz2KfZiNmK2KrZitmGLiDYtNmI2YHZiiDYp9mE2K3YsdmD2KrZitmGINmB2Yog2KfZhNiz2KzZhNiM',
'INmI2KPZhNi62Yog2KfZhNi62YTYtyDZiNiz2KzZkdmE2YrZhyDZhdmGINis2K/ZitivLic6Yz09PSfYsdmC2YUg2LXZhtmBINi62YrYsSDZhdi52LHZiNmB',
'Jz8n2LHZgtmFINin2YTYtdmG2YEg2YXYtCDZhdmI2KzZiNivINmB2Yog2YLYp9im2YXYqSDYp9mE2KPYtdmG2KfZgS4g2KPZhNi62Yog2KfZhNit2LHZg9ip',
'INmI2LPYrNmR2YTZitmH2Kcg2KjYp9mE2LXZhtmBINin2YTYtditLic6J9in2YTYrdix2YPYqSDYr9mKINis2KfZitipINmF2YYg2KfZhNi02YrYqiDYp9mE',
'2KPYtdmE2Yog2YjZhdiq2KrYudiv2YTYtCDZhdmGINmH2YbYpy4g2LnYr9mR2YTZitmH2Kcg2YXZhiDYqtin2KggQXBwX1RyYW5zYWN0aW9ucyDZgdmKINin',
'2YTYtNmK2KouJzsKICAgICQoJyNkbGcnKS5pbm5lckhUTUw9aGVhZCtgPHA+PHNwYW4gY2xhc3M9InBpbGwgd2FybiI+JHtlc2MoYyl9PC9zcGFuPjwvcD48',
'cD4ke3doeX08L3A+PGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJ0b2xvZyIgZGF0YS1x',
'PSIke2VzYyh0LnhyZWZ8fHQucmVmfHx0Lml0ZW0pfSI+2KfZgdiq2K3ZiiDYp9mE2LPYrNmEINi52YTZiSDYp9mE2K3YsdmD2Kkg2K/ZijwvYnV0dG9uPiR7',
'Y2xvc2V9PC9kaXY+YDtpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dNb2RhbCgpO3JldHVybn0KICBjb25zdCBsZWdzPXQueHJlZj9UWC5maWx0',
'ZXIoeD0+eC54cmVmPT09dC54cmVmJiZ4Lml0ZW09PT10Lml0ZW0pOlt0XSxwZW9wbGU9Wy4uLm5ldyBTZXQoQkFTRS5wZW9wbGUubWFwKHA9PnBbMV0pLmZp',
'bHRlcihCb29sZWFuKSldOwogIGNvbnN0IG5lZWQ9az0+Zj09PWs/JyBzdHlsZT0ib3V0bGluZTozcHggc29saWQgdmFyKC0tYmFkKTtib3JkZXItcmFkaXVz',
'OjhweCInOicnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxmb3JtIGlkPSJmaXhGb3JtIiBkYXRhLWlkPSIke2VzYyh0LmlkKX0iPiR7aGVhZH08cD48c3Bh',
'biBjbGFzcz0icGlsbCB3YXJuIj4ke2VzYyhjKX08L3NwYW4+ICR7bGVncy5sZW5ndGg+MT8nPHNwYW4gY2xhc3M9Im11dCI+KNin2YTYqti52K/ZitmEINio',
'2YrYqti32KjZgiDYudmE2Ykg2LfYsdmB2Yog2KfZhNiq2K3ZiNmK2YQpPC9zcGFuPic6Jyd9PC9wPjxkaXYgY2xhc3M9ImZvcm0iPgogIDxsYWJlbD7Yp9mE',
'2KrYp9ix2YrYrjxpbnB1dCBuYW1lPSJkYXRlIiB0eXBlPSJkYXRlIiB2YWx1ZT0iJHtlc2MoU3RyaW5nKHQuZGF0ZSkuc2xpY2UoMCwxMCkpfSI+PC9sYWJl',
'bD4KICA8bGFiZWwke25lZWQoJ3doJyl9Ptin2YTZhdiu2LLZhjxzZWxlY3QgbmFtZT0id2giICR7V0guaW5jbHVkZXModC53aCk/J2Rpc2FibGVkJzonJ30+',
'PG9wdGlvbiB2YWx1ZT0iIj7Yp9iu2KrYp9ix2Yo8L29wdGlvbj4ke1dILm1hcCh3PT5gPG9wdGlvbiAke3Qud2g9PT13PydzZWxlY3RlZCc6Jyd9PiR7d308',
'L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPgogIDxsYWJlbCR7bmVlZCgncmVmJyl9Ptix2YLZhSDYp9mE2KXYsNmGPGlucHV0IG5hbWU9',
'InJlZiIgdmFsdWU9IiR7ZXNjKHQucmVmKX0iIGF1dG9jb21wbGV0ZT0ib2ZmIj48L2xhYmVsPgogIDxsYWJlbCR7bmVlZCgncmVjdicpfT7Yp9mE2YXYs9iq',
'2YTZhTxpbnB1dCBuYW1lPSJyZWN2IiBsaXN0PSJmeHAiIHZhbHVlPSIke2VzYyh0LnJlY3YpfSIgYXV0b2NvbXBsZXRlPSJvZmYiPjwvbGFiZWw+CiAgPGxh',
'YmVsJHtuZWVkKCdoYW5kJyl9Ptin2YTZhdmP2LPZhNmQ2ZHZhTxpbnB1dCBuYW1lPSJoYW5kIiBsaXN0PSJmeHAiIHZhbHVlPSIke2VzYyh0LmhhbmQpfSIg',
'YXV0b2NvbXBsZXRlPSJvZmYiPjwvbGFiZWw+PGRhdGFsaXN0IGlkPSJmeHAiPiR7cGVvcGxlLm1hcChwPT5gPG9wdGlvbiB2YWx1ZT0iJHtlc2MocCl9Ij5g',
'KS5qb2luKCcnKX08L2RhdGFsaXN0PgogIDxsYWJlbD7Yp9mE2LPZitix2YrYp9mEPGlucHV0IG5hbWU9InNlcmlhbCIgdmFsdWU9IiR7ZXNjKHQuc2VyaWFs',
'KX0iPjwvbGFiZWw+PGxhYmVsPtin2YTZhdmI2YLYuTxpbnB1dCBuYW1lPSJsb2MiIHZhbHVlPSIke2VzYyh0LmxvYyl9Ij48L2xhYmVsPjxsYWJlbD7ZhdmE',
'2KfYrdi42KfYqjxpbnB1dCBuYW1lPSJub3RlcyIgdmFsdWU9IiR7ZXNjKHQubm90ZXMpfSI+PC9sYWJlbD48L2Rpdj4KICAke25lZWRTaWduKHQpP2A8cCBj',
'bGFzcz0ibXV0Ij7Yrdin2YTYqSDYp9mE2KfYudiq2YXYp9ivOiDYp9mE2YXYrtiy2YYgJHtTdHJpbmcodC53c2lnKS5zdGFydHNXaXRoKCdZZXMnKT8n2YXZ',
'iNmC2ZHYuSc6J9io2KfZhtiq2LjYp9ixINin2YTYqtmI2YLZiti5J30gwrcg2KfZhNmD2YfYsdio2KfYoSAke1N0cmluZyh0LmVzaWcpLnN0YXJ0c1dpdGgo',
'J1llcycpPyfZhdmI2YLZkdi5Jzon2KjYp9mG2KrYuNin2LEg2KfZhNiq2YjZgtmK2LknfTwvcD5gOicnfQogIDxkaXYgaWQ9ImZpeEVyciIgc3R5bGU9ImNv',
'bG9yOnZhcigtLWJhZCk7Zm9udC13ZWlnaHQ6NzAwO21pbi1oZWlnaHQ6MS40ZW0iPjwvZGl2PjxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiBjbGFzcz0iYnRu',
'IHByaSI+2K3Zgdi4INin2YTYqti52K/ZitmEPC9idXR0b24+JHtjbG9zZX08L2Rpdj48L2Zvcm0+YDsKICBpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycp',
'LnNob3dNb2RhbCgpO2NvbnN0IGVsPSQoJyNmaXhGb3JtJylbZj09PSd3c2lnJz8nd3NpZyc6Znx8J3JlZiddO2VsPy5mb2N1cz8uKCl9CmFzeW5jIGZ1bmN0',
'aW9uIGZpeFNhdmUoZm9ybSl7CiAgY29uc3QgaWQ9Zm9ybS5kYXRhc2V0LmlkLHQ9VFguZmluZCh4PT54LmlkPT09aWQpLGVycj0kKCcjZml4RXJyJyk7aWYo',
'IXQpcmV0dXJuOwogIGNvbnN0IGxlZ3M9dC54cmVmP1RYLmZpbHRlcih4PT54LnhyZWY9PT10LnhyZWYmJnguaXRlbT09PXQuaXRlbSk6W3RdLHY9az0+Zm9y',
'bVtrXT9mb3JtW2tdLnZhbHVlLnRyaW0oKTonJzsKICBjb25zdCBwPXtkYXRlOnYoJ2RhdGUnKXx8dC5kYXRlLHJlZjp2KCdyZWYnKSxyZWN2OnYoJ3JlY3Yn',
'KSxoYW5kOnYoJ2hhbmQnKSxzZXJpYWw6dignc2VyaWFsJyksbG9jOnYoJ2xvYycpLG5vdGVzOnYoJ25vdGVzJyl9OwogIGlmKCFXSC5pbmNsdWRlcyh0Lndo',
'KSlwLndoPXYoJ3doJyk7CiAgaWYoIVdILmluY2x1ZGVzKHQud2gpJiYhcC53aClyZXR1cm4gZXJyLnRleHRDb250ZW50PSfYp9iu2KrYp9ix2Yog2KfZhNmF',
'2K7YstmGJzsKICBjb25zdCBpZHM9W3QuaWQsLi4ubGVncy5maWx0ZXIoeD0+eC5pZCE9PXQuaWQpLm1hcCh4PT54LmlkKV07bGV0IG9rPXRydWU7CiAgaWYo',
'R1Mpb2s9YXdhaXQgc2hlZXRPcCgndXBkYXRlVHgnLFtpZHMscF0pO2Vsc2UgZm9yKGNvbnN0IHggb2YgbGVncyl7Y29uc3QgcT17Li4ueCwuLi5wfTtpZih4',
'LmlkIT09dC5pZClxLndoPXgud2g7b2s9YXdhaXQgd3JpdGUoJ3R4Jyx4LmlkLHEpO2lmKCFvaylicmVha30KICBpZighb2spe2Vyci50ZXh0Q29udGVudD0n',
'2KfZhNit2YHYuCDZhNmFINmK2KrZhS4g2KfYqtij2YPYr9mKINmF2YYg2KfZhNin2KrYtdin2YQnO3JldHVybn0KICAkKCcjZGxnJykuY2xvc2UoKTt0b2Fz',
'dCgn2KrZhSDYqti52K/ZitmEINin2YTYrdix2YPYqScpO3JlbmRlcigpfQovKiAtLS0tLS0tLS0tIGV2ZW50cyAtLS0tLS0tLS0tICovCmRvY3VtZW50LmFk',
'ZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxlPT57Y29uc3QgcT1lLnRhcmdldC5jbG9zZXN0Py4oJ1tkYXRhLXBmcV0nKTtpZihxKXBmUXVpY2socS5kYXRhc2V0',
'LnBmcSk7Y29uc3QgeD1lLnRhcmdldC5jbG9zZXN0Py4oJ1tkYXRhLWZpeF0nKTtpZih4KXtlLnByZXZlbnREZWZhdWx0KCk7Zml4VHgoeC5kYXRhc2V0LmZp',
'eCl9fSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsZT0+e2lmKGUudGFyZ2V0LmlkPT09J2ZpeEZvcm0nKXtlLnByZXZlbnREZWZhdWx0',
'KCk7Zml4U2F2ZShlLnRhcmdldCl9fSk7CmNvbnN0IExJU1RTPXtiYWw6YmFsVGFibGUsaXRlbXM6aXRlbXNUYWJsZSxzdG9jazpzdG9ja1RhYmxlLGxvZzps',
'b2dUYWJsZSxsYWJlbHM6bGFiZWxHcmlkLHRjYXQ6dGNUYWJsZX07CmNvbnN0IHJlbGlzdD0oKT0+eyQoJyNsaXN0JykuaW5uZXJIVE1MPUxJU1RTW3ZpZXdd',
'KCk7aWYodmlldz09PSdsYWJlbHMnKWRyYXdRUigpfTsKd2luZG93LkJCSD17c2F2ZUJyYW5kOnA9PndpbmRvdy5CQlUmJiFCQlUuY2FuKCdhZG1pbicpP1By',
'b21pc2UucmVzb2x2ZShmYWxzZSk6c2F2ZUJyYW5kKHtjb21wYW55OmJyYW5kLmNvbXBhbnksdGl0bGU6YnJhbmQudGl0bGUsbG9nbzpicmFuZC5sb2dvLHBy',
'ZWZzOnB9KSxnbzprPT5nbyhrKSxzYXZlVXNlcnM6dT0+c2F2ZUJyYW5kKHtjb21wYW55OmJyYW5kLmNvbXBhbnksdGl0bGU6YnJhbmQudGl0bGUsbG9nbzpi',
'cmFuZC5sb2dvLHVzZXJzOnV9KSx0b2FzdDptPT50b2FzdChtKSxwYWdlczooKT0+UEFHRVN9Owpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdiYnAnLCgp',
'PT57aWYod2luZG93LkJCVSYmIUJCVS5wYWdlKHZpZXcpKXZpZXc9J2Rhc2gnO3JlbmRlcigpfSk7ZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignYmJwLWxv',
'Z2luJywoKT0+e3ZpZXc9J2Rhc2gnO3JlbmRlcih0cnVlKX0pO2RvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2JicC1zb2Z0JywoKT0+cmVuZGVyKCkpOwpj',
'b25zdCBhcm09KGIsdCk9PntpZihiLmRhdGFzZXQuYXJtZWQpcmV0dXJuIHRydWU7Yi5kYXRhc2V0LmFybWVkPTE7Yi50ZXh0Q29udGVudD10O3JldHVybiBm',
'YWxzZX07CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxhc3luYyBlPT57CiAgY29uc3QgYj1lLnRhcmdldC5jbG9zZXN0KCdidXR0b24nKTtp',
'ZighYilyZXR1cm47Y29uc3QgZD1iLmRhdGFzZXQ7CiAgaWYoZC5tZSlCQlUubWUoKTtlbHNlIGlmKGQuc2t5KXRvZ2dsZVNreSgpO2Vsc2UgaWYoZC5sYW5n',
'KXtCQkwudG9nZ2xlKCk7JCgnI2RsZycpLmNsb3NlKCk7cmVuZGVyKCl9CiAgZWxzZSBpZihkLmdvKWdvKGQuZ28pOwogIGVsc2UgaWYoZC5maWx0ZXIpe2Zp',
'bHRlcj1maWx0ZXI9PT1kLmZpbHRlcj8nJzpkLmZpbHRlcjtyZW5kZXIodHJ1ZSl9CiAgZWxzZSBpZihkLml0ZW0pc2hvd0l0ZW0oZC5pdGVtKTsKICBlbHNl',
'IGlmKGQucGFnZSl7dWkucGFnZSs9K2QucGFnZTtMSVNUU1t2aWV3XT9yZWxpc3QoKTpyZW5kZXIoKX0KICBlbHNlIGlmKGQudHQpe2RpcnR5PWZhbHNlO3Vp',
'LnR4VHlwZT1kLnR0O3JlbmRlcigpfQogIGVsc2UgaWYoZC5hY3Q9PT0nY2xvc2UnKSQoJyNkbGcnKS5jbG9zZSgpOwogIGVsc2UgaWYoZC5hY3Q9PT0nbmV3',
'aXRlbScpaXRlbUZvcm0oKTsKICBlbHNlIGlmKGQuYWN0PT09J2VkaXRpdGVtJylpdGVtRm9ybShCWVtkLmlkXSk7CiAgZWxzZSBpZihkLmFjdD09PSd0eGZv',
'cicpe3VpLnR4SXRlbT1kLmlkO3VpLnR4V2g9dmlldz09PSdjb3VudCc/dWkuY3doOnVpLnR4V2g7JCgnI2RsZycpLmNsb3NlKCk7Z28oJ21vdmUnKX0KICBl',
'bHNlIGlmKGQuYWN0PT09J2NhbScpc3RhcnRDYW0oKTsKICBlbHNlIGlmKGQuYWN0PT09J3Jlc2V0Jyl7dWkuZG9uZT17fTt1aS5jdXI9bnVsbDtrZWVwKCk7',
'cmVuZGVyKCl9CiAgZWxzZSBpZihkLmFjdD09PSdzaGVldCcpc2hlZXQoKTsKICBlbHNlIGlmKGQuYWN0PT09J3ByaW50Jylkb1ByaW50KCk7CiAgZWxzZSBp',
'ZihkLmFjdD09PSduZXdjdXN0Jyl7Y2Y9e3dobzonJyxoYW5kOnVpLndob3x8JycsZGF0ZTp0b2RheSgpLG5vdGVzOicnLGxpbmVzOlt7bmFtZTonJyxjb2Rl',
'OicnLHNlcmlhbDonJyxxdHk6MSxjb25kOkNPTkRTWzBdLHBob3RvOicnfV19O2RyYXdDRigpfQogIGVsc2UgaWYoZC5hY3Q9PT0nYWRkbGluZScpe2NmLmxp',
'bmVzLnB1c2goe25hbWU6JycsY29kZTonJyxzZXJpYWw6JycscXR5OjEsY29uZDpDT05EU1swXSxwaG90bzonJ30pO2RyYXdDRigpfQogIGVsc2UgaWYoZC5y',
'bWxpbmUhPT11bmRlZmluZWQpe2NmLmxpbmVzLnNwbGljZSgrZC5ybWxpbmUsMSk7ZHJhd0NGKCl9CiAgZWxzZSBpZihkLmFjdD09PSd0Y25ldycpdGNFZGl0',
'KG51bGwpOwogIGVsc2UgaWYoZC5hY3Q9PT0ndGNpbXAnKXRjSW1wRGxnKCk7CiAgZWxzZSBpZihkLmFjdD09PSd0Y3BhcnNlJyl0Y1ByZXZpZXcoKTsKICBl',
'bHNlIGlmKGQuYWN0PT09J3RjdG1wbCcpY3N2KCd0b29scy10ZW1wbGF0ZS5jc3YnLFtbJ9in2YTYtdmG2YEnLCfYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK',
'2YQnLCfYudiv2K8g2KfZhNmC2LfYuScsJ9in2YTYudiv2K8nLCfYp9mE2YXZiNmC2LknLCfYp9mE2K3Yp9mE2KknLCfYp9mE2YXYrdiq2YjZitin2KonLCfZ',
'hdmE2KfYrdi42KfYqiddLFsn2YXZgdin2KrZititINio2YTYr9mKJywn2LfZgtmFIDEgLSDZhdmI2K/ZitmEIEEnLCcxMicsJzEnLCfYr9mI2YTYp9ioIDMn',
'LCdVc2VkICYgV29ya2luZycsJ9mF2YYgNiDYpdmE2YkgMzIg2YXZhNmFJywnJ10sWyfZhdmB2KfYqtmK2K0g2KjZhNiv2YonLCfYt9mC2YUgMiAtINmF2YjY',
'r9mK2YQgQicsJzknLCcxJywn2K/ZiNmE2KfYqCAzJywnVXNlZCAmIFdvcmtpbmcnLCcnLCcnXSxbJ9mF2YHZgycsJ9i52KfYr9mKIDYg2YXZhNmFJywnMScs',
'JzUnLCfYsdmBIDInLCdOZXcgLyBVbnVzZWQnLCcnLCcnXV0pCiAgZWxzZSBpZihkLmFjdD09PSd0Y2dvJyl7aWYoIXRjSW1wPy5sZW5ndGgpcmV0dXJuO2Iu',
'ZGlzYWJsZWQ9dHJ1ZTtpZihhd2FpdCB3cml0ZUJ1bGsoJ3RjYXQnLHRjSW1wKSl7dGNJbXA9bnVsbDskKCcjZGxnJykuY2xvc2UoKTtyZW5kZXIoKTt0b2Fz',
'dCgn2KrZhSDYp9iz2KrZitix2KfYryDYp9mE2YLYp9im2YXYqScpfWVsc2UgYi5kaXNhYmxlZD1mYWxzZX0KICBlbHNlIGlmKGQuYWN0PT09J3RjY3N2Jylj',
'c3YoJ3Rvb2xzLWNhdGFsb2cuY3N2JyxbWydDb2RlJywnSXRlbScsJ01vZGVsJywnUGllY2VzJywnUXR5JywnTG9jYXRpb24nLCdDb25kaXRpb24nLCdDb250',
'ZW50cycsJ05vdGVzJywnT3V0IHdpdGgnXSwuLi50Y1VuaXRzKCkubWFwKHU9Plt1Lm5vLHUuaXRlbSx1Lm1vZGVsLHUucGllY2VzLHUucXR5LHUubG9jLHUu',
'Y29uZCx1LmNvbnRlbnRzLHUubm90ZXMsdGNPdXQodSk/Lndob3x8JyddKV0pCiAgZWxzZSBpZihkLmFjdD09PSd0Y2xwcmludCcpZG9QcmludCh0Y1JlcG9y',
'dCgnbGFiZWxzJykpOwogIGVsc2UgaWYoZC5hY3Q9PT0ndGNjcHJpbnQnKWRvUHJpbnQodGNSZXBvcnQoJ2NvdW50JykpOwogIGVsc2UgaWYoZC5hY3Q9PT0n',
'dGNsd29yZCcpZG9Xb3JkKHRjUmVwb3J0KCdsYWJlbHMnKSwndG9vbHMtbGFiZWxzLmRvY3gnKTsKICBlbHNlIGlmKGQuYWN0PT09J3RjY3dvcmQnKWRvV29y',
'ZCh0Y1JlcG9ydCgnY291bnQnKSwndG9vbHMtY291bnQtc2hlZXQuZG9jeCcpOwogIGVsc2UgaWYoZC50Y3ZpZXcpdGNWaWV3KGQudGN2aWV3KTsKICBlbHNl',
'IGlmKGQudGNlZGl0KXRjRWRpdChkLnRjZWRpdCk7CiAgZWxzZSBpZihkLnRjZGVsKXtpZighYXJtKGIsJ9iq2KPZg9mK2K8g2KfZhNit2LDZgScpKXJldHVy',
'bjtpZihhd2FpdCB3cml0ZSgndGNhdCcsZC50Y2RlbCxudWxsKSl7JCgnI2RsZycpLmNsb3NlKCk7cmVuZGVyKCl9fQogIGVsc2UgaWYoZC50Y3Bhc3Mpe2Nv',
'bnN0IHU9ZXh0cmEudGNhdC5maW5kKHg9PnguaWQ9PT1kLnRjcGFzcyk7aWYodSl7dWkudHByZT17Y29kZTp1Lm5vLG5hbWU6dS5pdGVtKyh1Lm1vZGVsPycg',
'LSAnK3UubW9kZWw6JycpfTskKCcjZGxnJykuY2xvc2UoKTtnbygndG9vbHMnKX19CiAgZWxzZSBpZihkLnRjcG5nKXtjb25zdCB1PWV4dHJhLnRjYXQuZmlu',
'ZCh4PT54LmlkPT09ZC50Y3BuZyk7aWYodSlxckNhbnZhcyh0Y1BheSh1KSw2MDApLnRvQmxvYihibD0+c2F2ZSgnUVItJyt1Lm5vKycucG5nJyxibCkpfQog',
'IGVsc2UgaWYoZC50Y3Bybil7Y29uc3QgdT1leHRyYS50Y2F0LmZpbmQoeD0+eC5pZD09PWQudGNwcm4pO2lmKHUpZG9QcmludCh0Y1JlcG9ydCgnbGFiZWxz',
'JyxbdV0pKX0KICBlbHNlIGlmKGQuY3ZpZXcpdmlld0N1c3QoZC5jdmlldyk7CiAgZWxzZSBpZihkLmNwcmludCl7Y29uc3QgYz1leHRyYS5jdXN0LmZpbmQo',
'eD0+eC5pZD09PWQuY3ByaW50KTtpZihjKWRvUHJpbnQoY3VzdFJlcG9ydChjKSl9CiAgZWxzZSBpZihkLmN3b3JkKXtjb25zdCBjPWV4dHJhLmN1c3QuZmlu',
'ZCh4PT54LmlkPT09ZC5jd29yZCk7aWYoYylkb1dvcmQoY3VzdFJlcG9ydChjKSwnY3VzdG9keS0nK2Mubm8rJy5kb2N4Jyl9CiAgZWxzZSBpZihkLmNjb3B5',
'KWNvcHlSZXBvcnQoKTsKICBlbHNlIGlmKGQuY2JhY2spe2NvbnN0W2lkLGtdPWQuY2JhY2suc3BsaXQoJ3wnKSxjPWV4dHJhLmN1c3QuZmluZCh4PT54Lmlk',
'PT09aWQpO2lmKGMpe2IuZGlzYWJsZWQ9dHJ1ZTtjb25zdCBsaW5lcz1jLmxpbmVzLm1hcCgobCxpKT0+aT09PStrP3suLi5sLGJhY2s6dG9kYXkoKX06bCk7',
'aWYoYXdhaXQgd3JpdGUoJ2N1c3QnLGlkLHsuLi5jLGxpbmVzfSkpe3JlbmRlcigpO3ZpZXdDdXN0KGlkKX19fQogIGVsc2UgaWYoZC5jZGVsKXtpZighYXJt',
'KGIsJ9iq2KPZg9mK2K8g2K3YsNmBINin2YTYs9mG2K8nKSlyZXR1cm47Y29uc3QgYz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWQuY2RlbCk7aWYoYyYm',
'YXdhaXQgd3JpdGUoJ2N1c3QnLGMuaWQsbnVsbCkpeyQoJyNkbGcnKS5jbG9zZSgpO3JlbmRlcigpfX0KICBlbHNlIGlmKGQuYWN0PT09J2NvcHknKWNvcHlS',
'ZXBvcnQoKTsKICBlbHNlIGlmKGQuZGVseWVhcilkZWxQYXN0KGQuZGVseWVhcik7CiAgZWxzZSBpZihkLmFjdD09PSd3b3JkJylkb1dvcmQoKTsKICBlbHNl',
'IGlmKGQuYWN0PT09J3hscycpZG9Dc3YoKTsKICBlbHNlIGlmKGQuYWN0PT09J25vbG9nbycpe2IuZGlzYWJsZWQ9dHJ1ZTthd2FpdCBzYXZlQnJhbmQoey4u',
'LmJyYW5kLGxvZ286Jyd9KTtyZW5kZXIoKX0KICBlbHNlIGlmKGQuYWN0PT09J2NzdlN0b2NrJyljc3YoJ3N0b2NrLmNzdicsW1snSUQnLCdJdGVtIENvZGUn',
'LCdEZXNjcmlwdGlvbicsJ1VuaXQnLCdBQkVTTycsJ0FFU08nLCdUb3RhbCcsJ1N0YXR1cyddLC4uLklURU1TLm1hcChpPT5baS5pZCxpLmNvZGUsaS5uYW1l',
'LGkudW5pdCxhdihpLmlkLCdBQkVTTycpLGF2KGkuaWQsJ0FFU08nKSxhdihpLmlkKSxzdGF0dXMoaSldKV0pOwogIGVsc2UgaWYoZC5hY3Q9PT0nY3N2TG9n',
'Jyljc3YoJ3RyYW5zYWN0aW9ucy5jc3YnLFtbJ0RhdGUnLCdUeXBlJywnSXRlbSBJRCcsJ0l0ZW0gQ29kZScsJ1dhcmVob3VzZScsJ1F0eScsJ1JlZiBOLics',
'J1JlY2VpdmVkIEJ5JywnSGFuZGVkIE92ZXIgQnknLCdDb25kaXRpb24nLCdTZXJpYWwnLCdMb2NhdGlvbicsJ1RyYW5zZmVyIFJlZicsJ1JlbWFya3MnLCdF',
'bnRlcmVkIEJ5JywnRW50ZXJlZCBBdCddLC4uLlsuLi5UWCwuLi5oaXN0LC4uLlBBU1RdLm1hcCh0PT5bdC5kYXRlLHQudHlwZSx0Lml0ZW0sQllbdC5pdGVt',
'XT8uY29kZSx0LndoLHQucXR5LHQucmVmLHQucmVjdix0LmhhbmQsdC5jb25kLHQuc2VyaWFsLHQubG9jLHQueHJlZix0Lm5vdGVzLHQuYnl8fCcnLHQudHN8',
'fCcnXSldKTsKICBlbHNlIGlmKGQuYWN0PT09J2NzdkJhbCcpY3N2QmFsKCk7CiAgZWxzZSBpZihkLmFjdD09PSd0b2xvZycpeyQoJyNkbGcnKS5jbG9zZSgp',
'O3VpLmhpc3RRPWQucXx8Jyc7dWkucGFnZT0wO2dvKCdsb2cnKX0KICBlbHNlIGlmKGQuYWN0PT09J2NzdlJlcCcpY3N2KCdjb25zdW1wdGlvbi0nK3VpLm1v',
'bnRoKycuY3N2JyxbWydJdGVtIElEJywnSXRlbSBDb2RlJywnRGVzY3JpcHRpb24nLCdJc3N1ZWQnLCdSZXR1cm5lZCcsJ05ldCcsJ1lURCcsJ01vbnRobHkg',
'YXZnJywnU3RvY2snLCdNb250aHMgb2YgY292ZXInXSwuLi5yZXBvcnQoKS5tYXAocj0+W3IuaS5pZCxyLmkuY29kZSxyLmkubmFtZSxyLmlzcyxyLnJldCxy',
'Lm5ldCxyLnl0ZCwrci5hdmcudG9GaXhlZCgyKSxyLnN0LHIuY292ZXI9PW51bGw/Jyc6K3IuY292ZXIudG9GaXhlZCgxKV0pXSk7CiAgZWxzZSBpZihkLnNp',
'Z24pe2NvbnN0IHQ9ZXh0cmEudHguZmluZCh4PT54LmlkPT09ZC5zaWduKTtpZih0KXtiLmRpc2FibGVkPXRydWU7Y29uc3QgbGVncz10LnhyZWY/ZXh0cmEu',
'dHguZmlsdGVyKHg9PngueHJlZj09PXQueHJlZiYmeC5pdGVtPT09dC5pdGVtKTpbdF0saWRzPWxlZ3MubWFwKHg9PnguaWQpLHJvbGU9QkJVLnVzZXIoKT8u',
'cm9sZTtsZXQgb2s9ZmFsc2U7CiAgICBpZihyb2xlPT09J2VsZWN0cmljYWwnKW9rPWF3YWl0IHNoZWV0T3AoJ3NpZ25FbGVjdHJpY2FsJyxbaWRzXSk7CiAg',
'ICBlbHNlIGlmKHJvbGU9PT0na2VlcGVyJ3x8cm9sZT09PSdhZG1pbicpe2lmKCFTdHJpbmcodC53c2lnKS5zdGFydHNXaXRoKCdZZXMnKSlvaz1hd2FpdCBz',
'aGVldE9wKCdzaWduV2FyZWhvdXNlJyxbaWRzXSk7ZWxzZXtjb25zdCB1aWQ9cHJvbXB0KCfYp9iz2YUg2YXYs9iq2K7Yr9mFINmF2LPYqtmE2YUg2KfZhNmD',
'2YfYsdio2KfYoScpLHBpbj11aWQ/cHJvbXB0KCdQSU4g2YXYs9iq2YTZhSDYp9mE2YPZh9ix2KjYp9ihJyk6bnVsbDtpZih1aWQmJnBpbilvaz1hd2FpdCBz',
'aGVldE9wKCdzaWduRWxlY3RyaWNhbEJ5UGluJyxbaWRzLHVpZCxwaW5dKX19CiAgICBlbHNlIHRvYXN0KCfYtdmE2KfYrdmK2KrZgyDZhNinINiq2LPZhdit',
'INio2KfZhNiq2YjZgtmK2LknKTtiLmRpc2FibGVkPWZhbHNlO2lmKG9rKXJlbGlzdCgpfX0KICBlbHNlIGlmKGQudm9pZCl7aWYoIWFybShiLCfYqtij2YPZ',
'itivINin2YTYpdmE2LrYp9ihJykpcmV0dXJuO2NvbnN0IHJlYXNvbj1wcm9tcHQoJ9in2YPYqtioINiz2KjYqCDYp9mE2KXZhNi62KfYoSAoMyDYo9it2LHZ',
'gSDYudmE2Ykg2KfZhNij2YLZhCknKTtpZighcmVhc29ufHxyZWFzb24udHJpbSgpLmxlbmd0aDwzKXtiLmRpc2FibGVkPWZhbHNlO3JldHVybiB0b2FzdCgn',
'2LPYqNioINin2YTYpdmE2LrYp9ihINmF2LfZhNmI2KgnKX1iLmRpc2FibGVkPXRydWU7Y29uc3Qgb2s9YXdhaXQgc2hlZXRPcCgndm9pZFR4JyxbZC52b2lk',
'LHJlYXNvbi50cmltKCldKTtiLmRpc2FibGVkPWZhbHNlO2lmKG9rKXJlbGlzdCgpfQogIGVsc2UgaWYoZC5iYWNrKXtjb25zdCB0PWV4dHJhLnRvb2xzLmZp',
'bmQoeD0+eC5pZD09PWQuYmFjayk7aWYodCl7Yi5kaXNhYmxlZD10cnVlO2F3YWl0IHdyaXRlKCd0b29scycsdC5pZCx7Li4udCxiYWNrOnRvZGF5KCl9KTty',
'ZW5kZXIoKX19Cn0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZT0+e2NvbnN0IHQ9ZS50YXJnZXQ7CiAgaWYoY2YmJnQuY2xvc2VzdCgn',
'I2N1c3RGb3JtJykmJnQuZGF0YXNldC5mKXtpZih0LmRhdGFzZXQuaSE9PXVuZGVmaW5lZCljZi5saW5lc1srdC5kYXRhc2V0LmldW3QuZGF0YXNldC5mXT10',
'LnZhbHVlO2Vsc2UgY2ZbdC5kYXRhc2V0LmZdPXQudmFsdWV9CiAgaWYodC5jbG9zZXN0KCcjdHhGb3JtLCN0b29sRm9ybSwjY291bnRGb3JtLCNicmFuZEZv',
'cm0nKSlkaXJ0eT10cnVlOwogIGlmKFsncScsJ2hpc3RRJywnbHEnLCd0cScsJ2JxJ10uaW5jbHVkZXModC5pZCkpe3VpW3QuaWRdPXQudmFsdWU7dWkucGFn',
'ZT0wO3JlbGlzdCgpfQogIGlmKHQubmFtZT09PSdza3UnKWhpbnQoKTsKfSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsYXN5bmMgZT0+',
'e2NvbnN0IHQ9ZS50YXJnZXQ7CiAgaWYoY2YmJnQuY2xvc2VzdCgnI2N1c3RGb3JtJykmJnQuZGF0YXNldC5mJiZ0LnRhZ05hbWU9PT0nU0VMRUNUJyl7aWYo',
'dC5kYXRhc2V0LmkhPT11bmRlZmluZWQpY2YubGluZXNbK3QuZGF0YXNldC5pXVt0LmRhdGFzZXQuZl09dC52YWx1ZTtlbHNlIGNmW3QuZGF0YXNldC5mXT10',
'LnZhbHVlfQogIGlmKGNmJiZ0LmRhdGFzZXQucGhvdG8hPT11bmRlZmluZWQmJnQuZmlsZXNbMF0pe3RyeXtjb25zdCBkPWF3YWl0IHBob3RvU21hbGwodC5m',
'aWxlc1swXSksaWQ9dWlkKCdwaCcpO1BIW2lkXT1kO2NvbnN0IGw9Y2YubGluZXNbK3QuZGF0YXNldC5waG90b107bC5waG90bz1pZDtsLmlzbmV3PXRydWU7',
'ZHJhd0NGKCl9Y2F0Y2goeCl7dG9hc3QoJ9iq2LnYsNixINiq2KzZh9mK2LIg2KfZhNi12YjYsdipJyl9cmV0dXJufQogIGlmKHQuY2xvc2VzdCgnI3R4Rm9y',
'bSwjdG9vbEZvcm0sI2NvdW50Rm9ybSwjYnJhbmRGb3JtJykpZGlydHk9dHJ1ZTsKICBpZih0LmlkPT09J3RjU2hlZXRTZWwnKXRjUGlja1NoZWV0KCt0LnZh',
'bHVlKTsKICBlbHNlIGlmKHQuaWQ9PT0ndGNGaWxlJyYmdC5maWxlc1swXSl0Y0ZpbGUodC5maWxlc1swXSk7CiAgZWxzZSBpZih0LmlkPT09J3Nob3QnJiZ0',
'LmZpbGVzWzBdKXNob3QodC5maWxlc1swXSk7CiAgZWxzZSBpZih0LmlkPT09J2N3aCcpe3VpLmN3aD10LnZhbHVlO2tlZXAoKTt0LmJsdXIoKTtyZW5kZXIo',
'KX0KICBlbHNlIGlmKHQuaWQ9PT0nc3RhdHVzJyl7dWkuc3RhdHVzPXQudmFsdWU7dWkucGFnZT0wO3JlbGlzdCgpfQogIGVsc2UgaWYodC5pZD09PSdmaWx0',
'ZXInKXtmaWx0ZXI9dC52YWx1ZTt1aS5wYWdlPTA7cmVsaXN0KCl9CiAgZWxzZSBpZih0LmlkPT09J21vbnRoJyYmdC52YWx1ZSl7dWkubW9udGg9dC52YWx1',
'ZTt1aS5wYWdlPTA7dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZih0LmlkPT09J3JlcFdoJyl7dWkucmVwV2g9dC52YWx1ZTt1aS5wYWdlPTA7dC5ibHVy',
'KCk7cmVuZGVyKCl9CiAgZWxzZSBpZihbJ3BUeXBlJywncE1vbnRoJywncFdoJywncExvYycsJ2JsaW5kJywncFBlcnNvbicsJ3BBY3RpdmUnXS5pbmNsdWRl',
'cyh0LmlkKSl7dWlbdC5pZF09dC50eXBlPT09J2NoZWNrYm94Jz90LmNoZWNrZWQ6dC52YWx1ZTt0LmJsdXIoKTtyZW5kZXIoKX0KICBlbHNlIGlmKHQuaWQ9',
'PT0nbG9nb0ZpbGUnJiZ0LmZpbGVzWzBdKWxvYWRMb2dvKHQuZmlsZXNbMF0pOwogIGVsc2UgaWYodC5pZD09PSdwYXN0RmlsZScmJnQuZmlsZXNbMF0pe2lt',
'cG9ydFBhc3QodC5maWxlc1swXSk7dC52YWx1ZT0nJ30KICBlbHNlIGlmKHQuaWQ9PT0neWVhcicpe3VpLnllYXI9dC52YWx1ZTt0LmJsdXIoKTtyZW5kZXIo',
'KX0KICBlbHNlIGlmKHQuZGF0YXNldD8ucGYpe2lmKHQuZGF0YXNldC5wZj09PSdhbGwnKXt1aS5wZi5hbGw9dC5jaGVja2VkO3VpLnBhZ2U9MDtyZW5kZXIo',
'KX1lbHNle3BmU2V0KHQuZGF0YXNldC5wZix0LnZhbHVlKX19CiAgZWxzZSBpZih0LmlkPT09J21vcmVUeXBlJyYmdC52YWx1ZSl7dWkudHhUeXBlPXQudmFs',
'dWU7dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZih0LmZvcm0/LmlkPT09J3R4Rm9ybScmJnQubmFtZT09PSd3aCcpdWkudHhXaD10LnZhbHVlOwp9KTsK',
'ZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBlPT57CiAgZS5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IGY9ZS50YXJnZXQsdj1PYmpl',
'Y3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGYpKSxidG49Zi5xdWVyeVNlbGVjdG9yKCdidXR0b246bm90KFt0eXBlPWJ1dHRvbl0pJyk7CiAgaWYoYnRu',
'Py5kaXNhYmxlZClyZXR1cm47CiAgaWYoZi5pZD09PSdjdXN0Rm9ybScpe2F3YWl0IHNhdmVDRihmLGJ0bik7cmV0dXJufQogIGlmKGYuaWQ9PT0nYnJhbmRG',
'b3JtJyl7YnRuLmRpc2FibGVkPXRydWU7ZG9jdW1lbnQuYWN0aXZlRWxlbWVudC5ibHVyKCk7aWYoYXdhaXQgc2F2ZUJyYW5kKHtjb21wYW55OnYuY29tcGFu',
'eS50cmltKCksdGl0bGU6di50aXRsZS50cmltKCksbG9nbzpicmFuZC5sb2dvfSkpe2RpcnR5PWZhbHNlO3JlbmRlcigpO3RvYXN0KCfYqtmFINin2YTYrdmB',
'2LgnKX1lbHNlIGJ0bi5kaXNhYmxlZD1mYWxzZTtyZXR1cm59CiAgaWYoZi5pZD09PSdjb2RlRm9ybScpe2NvbnN0IGM9JCgnI2NvZGUnKS52YWx1ZTtpZihj',
'KWZvdW5kKGMpO3JldHVybn0KICBpZihmLmlkPT09J2NvdW50Rm9ybScpewogICAgY29uc3QgaWQ9dWkuY3VyLHc9dWkuY3doLHN5cz1hdihpZCx3KSxhY3Q9',
'bnVtKHYuYWN0dWFsKTtpZighdi53aG8pcmV0dXJuIHRvYXN0KCfYp9iu2KrYsSDYp9mE2YLYp9im2YUg2KjYp9mE2KzYsdivJyk7CiAgICBpZihHUylhd2Fp',
'dCByZWZyZXNoKCk7CiAgICBpZihhdihpZCx3KSE9PW51bShmLmRhdGFzZXQuc3lzKSl7ZGlydHk9ZmFsc2U7cmVuZGVyKCk7cmV0dXJuIHRvYXN0KCfYp9mE',
'2LHYtdmK2K8g2KfYqti62YrYsSDZiNij2YbYqiDYqNiq2KzYsdivLiDYsdin2KzYuSDYp9mE2LHYtdmK2K8g2KfZhNis2K/ZitivINmI2KPYudivINin2YTY',
'udivJyl9CiAgICBidG4uZGlzYWJsZWQ9dHJ1ZTt1aS53aG89di53aG87ZG9jdW1lbnQuYWN0aXZlRWxlbWVudC5ibHVyKCk7CiAgICBjb25zdCBhZGo9e3R5',
'cGU6YWN0PnN5cz8nU3RvY2sgQWRqdXN0bWVudCAoKyknOidTdG9jayBBZGp1c3RtZW50ICgtKScsaXRlbTppZCx3aDp3LHF0eTpNYXRoLmFicyhhY3Qtc3lz',
'KSxyZWN2OnYud2hvLGhhbmQ6di53aG8sd3NpZzonWWVzIC0g2YbYudmFJyxlc2lnOidZZXMgLSDZhti52YUnLG5vdGVzOifYrNix2K8gUVInfTsKICAgIGlm',
'KGFjdCE9PXN5cyYmIShHUz9hd2FpdCBzaGVldE9wKCdzYXZlVHgnLFtbey4uLmZ1bGwoYWRqKSxpZDp1aWQoJ3QnKX1dLHtpdGVtOmlkLHdoOncsc3lzfV0p',
'OmF3YWl0IGFkZFR4KGFkaikpKXtidG4uZGlzYWJsZWQ9ZmFsc2U7cmV0dXJufQogICAgZGlydHk9ZmFsc2U7dWkuZG9uZVtpZCsnfCcrd109e3N5cyxhY3R9',
'O3VpLmN1cj1udWxsO2tlZXAoKTtyZW5kZXIoKTt0b2FzdChhY3Q9PT1zeXM/J9in2YTYsdi12YrYryDZhdi32KfYqNmCJzon2KrZhSDYqtiz2KzZitmEINiq',
'2LPZiNmK2Kkg2KfZhNis2LHYrycpOwogIH0KICBpZihmLmlkPT09J3R4Rm9ybScpewogICAgY29uc3QgaT1maW5kSXRlbSh2LnNrdSkscT1udW0odi5xdHkp',
'LHQ9dWkudHhUeXBlLHc9di53aDsKICAgIGlmKCFpKXJldHVybiB0b2FzdCgn2KfYrtiq2LEg2LXZhtmB2YvYpyDYtdit2YrYrdmL2KcnKTtpZihxPD0wKXJl',
'dHVybiB0b2FzdCgn2KfZhNmD2YXZitipINmK2KzYqCDYo9mGINiq2LLZitivINi52YYg2LXZgdixJyk7CiAgICBpZighdi5yZWN2fHwhdi5oYW5kKXJldHVy',
'biB0b2FzdCgn2KfYrtiq2LEg2KfZhNmF2LPYqtmE2YUg2YjYp9mE2YXZj9iz2YTZkNmR2YUnKTsKICAgIGNvbnN0IHM9U1RbaS5pZCsnfCcrd10saGF2ZT10',
'PT09J1JlbGVhc2UgZnJvbSBJbnNwZWN0aW9uJz9zLmluc3A6dD09PSdSZXR1cm4gZnJvbSBSZXBhaXInP3MucmVwOnQ9PT0nRGFtYWdlZCBEaXNwb3NhbCc/',
'cy5kYW06KFRZUEVTW3RdWzFdPDB8fHQ9PT0nVHJhbnNmZXInKT9zLmF2OkluZmluaXR5OwogICAgaWYocT5oYXZlKXJldHVybiB0b2FzdCgn2KfZhNmD2YXZ',
'itipINij2YPYqNixINmF2YYg2KfZhNmF2KrYp9itICgnK2ZtdChoYXZlKSsnKScpOwogICAgYnRuLmRpc2FibGVkPXRydWU7dWkud2hvPXYuaGFuZDtrZWVw',
'KCk7ZG9jdW1lbnQuYWN0aXZlRWxlbWVudC5ibHVyKCk7CiAgICBjb25zdCBkb2M9e2l0ZW06aS5pZCx3aDp3LHF0eTpxLGRhdGU6di5kYXRlLHJlZjp2LnJl',
'Zi50cmltKCkscmVjdjp2LnJlY3YsaGFuZDp2LmhhbmQsY29uZDp2LmNvbmQsc2VyaWFsOnYuc2VyaWFsLnRyaW0oKSxsb2M6di5sb2MudHJpbSgpLG5vdGVz',
'OnYubm90ZXMudHJpbSgpLHdzaWc6di53c2lnPydZZXMgLSDZhti52YUnOidObyAtINmE2KcnLGVzaWc6di5lc2lnPydZZXMgLSDZhti52YUnOidObyAtINmE',
'2KcnfTsKICAgIGxldCBvazsKICAgIGlmKHQ9PT0nVHJhbnNmZXInKXtjb25zdCB4cmVmPXVpZCgnVFItJykudG9VcHBlckNhc2UoKTtjb25zdCBvdXQ9ey4u',
'LmRvYyx0eXBlOidUcmFuc2ZlciBPdXQnLHhyZWZ9LGlubj17Li4uZG9jLHR5cGU6J1RyYW5zZmVyIEluJyx3aDpXSC5maW5kKHg9PnghPT13KSx4cmVmfTtp',
'ZihHUylvaz1hd2FpdCBzaGVldE9wKCdzYXZlVHgnLFtbey4uLmZ1bGwob3V0KSxpZDp1aWQoJ3QnKX0sey4uLmZ1bGwoaW5uKSxpZDp1aWQoJ3QnKX1dXSk7',
'ZWxzZXtjb25zdCBmaXJzdD11aWQoJ3QnKTtvaz1hd2FpdCB3cml0ZSgndHgnLGZpcnN0LGZ1bGwob3V0KSk7aWYob2smJiFhd2FpdCBhZGRUeChpbm4pKXth',
'd2FpdCB3cml0ZSgndHgnLGZpcnN0LG51bGwpO29rPWZhbHNlfX19CiAgICBlbHNlIG9rPWF3YWl0IGFkZFR4KHsuLi5kb2MsdHlwZTp0fSk7CiAgICBpZihv',
'ayl7ZGlydHk9ZmFsc2U7dWkudHhJdGVtPScnO3JlbmRlcigpO3RvYXN0KCfYqtmFINiq2LPYrNmK2YQgJyt0bmFtZSh0KSl9ZWxzZSBidG4uZGlzYWJsZWQ9',
'ZmFsc2U7CiAgfQogIGlmKGYuaWQ9PT0naXRlbUZvcm0nKXsKICAgIGNvbnN0IGlkPWYuZGF0YXNldC5pZCxvbGQ9QllbaWRdO2lmKElURU1TLnNvbWUoeD0+',
'eC5pZCE9PWlkJiZ4LmNvZGUudG9Mb3dlckNhc2UoKT09PXYuY29kZS50cmltKCkudG9Mb3dlckNhc2UoKSkmJihmLmRhdGFzZXQubmV3fHxvbGQuY29kZSE9',
'PXYuY29kZS50cmltKCkpKXJldHVybiB0b2FzdCgn2YfYsNinINin2YTZg9mI2K8g2YXYs9iq2K7Yr9mFINmF2YYg2YLYqNmEJyk7CiAgICBjb25zdCBwPXsu',
'Li4ob2xkfHx7bnU6J04nLG9wZW5BOm51bSh2Lm9wZW5BKSxvcGVuQjpudW0odi5vcGVuQil9KSxpZCxjb2RlOnYuY29kZS50cmltKCksbmFtZTp2Lm5hbWUu',
'dHJpbSgpLHVuaXQ6di51bml0LnRyaW0oKSxsb2NBOnYubG9jQS50cmltKCksbG9jQjp2LmxvY0IudHJpbSgpLG1pbjp2Lm1pbj09PScnP251bGw6bnVtKHYu',
'bWluKX07CiAgICBidG4uZGlzYWJsZWQ9dHJ1ZTtpZihhd2FpdCB3cml0ZSgncGFydHMnLGlkLHApKXskKCcjZGxnJykuY2xvc2UoKTtyZW5kZXIoKTt0b2Fz',
'dCgn2KrZhSDYp9mE2K3Zgdi4Jyl9ZWxzZSBidG4uZGlzYWJsZWQ9ZmFsc2U7CiAgfQogIGlmKGYuaWQ9PT0ndG9vbEZvcm0nKXsKICAgIGlmKCF2Lndobyly',
'ZXR1cm4gdG9hc3QoJ9in2K7YqtixINin2YTZhdiz2KrZhNmFJyk7YnRuLmRpc2FibGVkPXRydWU7ZG9jdW1lbnQuYWN0aXZlRWxlbWVudC5ibHVyKCk7CiAg',
'ICBpZihhd2FpdCB3cml0ZSgndG9vbHMnLHVpZCgnYycpLHsuLi52LGJhY2s6Jyd9KSl7ZGlydHk9ZmFsc2U7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg2KrYs9is',
'2YrZhCDYp9mE2LnZh9iv2KknKX1lbHNlIGJ0bi5kaXNhYmxlZD1mYWxzZTsKICB9Cn0pOwokKCcjZGxnJykuYWRkRXZlbnRMaXN0ZW5lcignY2xvc2UnLCgp',
'PT57JCgnI2RsZycpLmNsYXNzTmFtZT0nJztjZj1udWxsfSk7CmNvbXB1dGUoKTtyZW5kZXIoKTtib290KCk7Cn0pKCk7Cjwvc2NyaXB0Pgo8c2NyaXB0Pgov',
'KiBzb2xhciBmYXJtIHNjZW5lICovCihmdW5jdGlvbigpewogIGNvbnN0IGVsPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2RpdicpO2VsLmlkPSdza3knO2Vs',
'LnNldEF0dHJpYnV0ZSgnYXJpYS1oaWRkZW4nLCd0cnVlJyk7CiAgbGV0IFA9Jyc7CiAgZm9yKGxldCByPTA7cjw3O3IrKyl7Y29uc3QgZD1yLzYseT00Mjgr',
'ZCpkKjE2NSxoPTUrZCpkKjYyLHc9MTYrZCpkKjkyLGc9MytkKmQqMTAseDA9LSgociozNyklTWF0aC5yb3VuZCh3K2cpKTsKICAgIGZvcihsZXQgeD14MDt4',
'PDEwMTA7eCs9dytnKVArPWA8cmVjdCB4PSIke3gudG9GaXhlZCgxKX0iIHk9IiR7eS50b0ZpeGVkKDEpfSIgd2lkdGg9IiR7dy50b0ZpeGVkKDEpfSIgaGVp',
'Z2h0PSIke2gudG9GaXhlZCgxKX0iIHJ4PSIxLjUiLz5gOwogICAgUCs9YDxyZWN0IHg9IjAiIHk9IiR7KHkraCkudG9GaXhlZCgxKX0iIHdpZHRoPSIxMDAw',
'IiBoZWlnaHQ9IiR7KDErZCozKS50b0ZpeGVkKDEpfSIgZmlsbD0iIzBiMTUyNCIgb3BhY2l0eT0iLjciLz5gfQogIGxldCBTdD0nJztmb3IobGV0IGk9MDtp',
'PDQ2O2krKyl7Y29uc3QgYT0oaSo5MzAxKzQ5Mjk3KSUyMzMyODAvMjMzMjgwLGI9KGkqNzkxOSsxMyklMjMzMjgwLzIzMzI4MDtTdCs9YDxjaXJjbGUgY2xh',
'c3M9InR3IiBjeD0iJHsoYSoxMDAwKS50b0ZpeGVkKDApfSIgY3k9IiR7KGIqMzMwKzEwKS50b0ZpeGVkKDApfSIgcj0iJHsoLjgrKGklMykqLjUpLnRvRml4',
'ZWQoMSl9IiBmaWxsPSIjZmZmIiBzdHlsZT0iYW5pbWF0aW9uLWRlbGF5Oi0keyhpJTcpKi40fXMiLz5gfQogIGVsLmlubmVySFRNTD1gPHN2ZyB2aWV3Qm94',
'PSIwIDAgMTAwMCA2MDAiIHByZXNlcnZlQXNwZWN0UmF0aW89InhNaWRZTWF4IHNsaWNlIiB4bWxucz0iaHR0cDpcL1wvd3d3LnczLm9yZy8yMDAwL3N2ZyI+',
'CjxkZWZzPjxsaW5lYXJHcmFkaWVudCBpZD0ic2tOIiB4MT0iMCIgeTE9IjAiIHgyPSIwIiB5Mj0iMSI+PHN0b3Agb2Zmc2V0PSIwIiBzdG9wLWNvbG9yPSIj',
'MDUwYjFmIi8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjMTUyYTU1Ii8+PC9saW5lYXJHcmFkaWVudD4KPGxpbmVhckdyYWRpZW50IGlkPSJza0Qi',
'IHgxPSIwIiB5MT0iMCIgeDI9IjAiIHkyPSIxIj48c3RvcCBvZmZzZXQ9IjAiIHN0b3AtY29sb3I9IiMyZjdmZDgiLz48c3RvcCBvZmZzZXQ9IjEiIHN0b3At',
'Y29sb3I9IiNiZmUzZmYiLz48L2xpbmVhckdyYWRpZW50Pgo8bGluZWFyR3JhZGllbnQgaWQ9InNrVyIgeDE9IjAiIHkxPSIwIiB4Mj0iMCIgeTI9IjEiPjxz',
'dG9wIG9mZnNldD0iLjI1IiBzdG9wLWNvbG9yPSIjM2EzYTg1IiBzdG9wLW9wYWNpdHk9IjAiLz48c3RvcCBvZmZzZXQ9Ii43IiBzdG9wLWNvbG9yPSIjZTg3',
'MjVhIiBzdG9wLW9wYWNpdHk9Ii44NSIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iI2ZmYzI1NSIvPjwvbGluZWFyR3JhZGllbnQ+CjxyYWRpYWxH',
'cmFkaWVudCBpZD0ic3VuRyI+PHN0b3Agb2Zmc2V0PSIwIiBzdG9wLWNvbG9yPSIjZmZmNmM4Ii8+PHN0b3Agb2Zmc2V0PSIuMjUiIHN0b3AtY29sb3I9IiNm',
'ZmQ4NGEiIHN0b3Atb3BhY2l0eT0iLjk1Ii8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjZmZiMDAwIiBzdG9wLW9wYWNpdHk9IjAiLz48L3JhZGlh',
'bEdyYWRpZW50Pgo8cmFkaWFsR3JhZGllbnQgaWQ9ImhnbCI+PHN0b3Agb2Zmc2V0PSIwIiBzdG9wLWNvbG9yPSIjZmZiMzQ3IiBzdG9wLW9wYWNpdHk9Ii45',
'Ii8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjZmY3YTNjIiBzdG9wLW9wYWNpdHk9IjAiLz48L3JhZGlhbEdyYWRpZW50Pgo8bGluZWFyR3JhZGll',
'bnQgaWQ9ImdyIiB4MT0iMCIgeTE9IjAiIHgyPSIwIiB5Mj0iMSI+PHN0b3Agb2Zmc2V0PSIwIiBzdG9wLWNvbG9yPSIjMmQ0YTJhIi8+PHN0b3Agb2Zmc2V0',
'PSIxIiBzdG9wLWNvbG9yPSIjMTYyNTEyIi8+PC9saW5lYXJHcmFkaWVudD4KPGxpbmVhckdyYWRpZW50IGlkPSJwbiIgeDE9IjAiIHkxPSIwIiB4Mj0iMSIg',
'eTI9IjEiPjxzdG9wIG9mZnNldD0iMCIgc3RvcC1jb2xvcj0iIzJhNWZhOCIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iIzExMmE1NSIvPjwvbGlu',
'ZWFyR3JhZGllbnQ+PGZpbHRlciBpZD0iYmwiPjxmZUdhdXNzaWFuQmx1ciBzdGREZXZpYXRpb249IjkiLz48L2ZpbHRlcj48L2RlZnM+CjxyZWN0IHdpZHRo',
'PSIxMDAwIiBoZWlnaHQ9IjYwMCIgZmlsbD0idXJsKCNza04pIi8+CjxnIGNsYXNzPSJzdGFycyI+JHtTdH08L2c+CjxyZWN0IGNsYXNzPSJsLWRheSIgd2lk',
'dGg9IjEwMDAiIGhlaWdodD0iNjAwIiBmaWxsPSJ1cmwoI3NrRCkiLz4KPGcgY2xhc3M9Im1vb24iPjxjaXJjbGUgcj0iMjYiIGZpbGw9IiNlZWYyZmYiLz48',
'Y2lyY2xlIGN4PSI5IiBjeT0iLTYiIHI9IjIyIiBmaWxsPSIjZDhkZWY1IiBvcGFjaXR5PSIuNSIvPjwvZz4KPGcgY2xhc3M9InN1biI+PGNpcmNsZSByPSIx',
'MjAiIGZpbGw9InVybCgjc3VuRykiLz48Y2lyY2xlIHI9IjM0IiBmaWxsPSIjZmZmM2IwIi8+PGNpcmNsZSBjbGFzcz0ic3VudyIgcj0iMzQiIGZpbGw9IiNm',
'ZjhhM2QiLz48L2c+CjxyZWN0IGNsYXNzPSJsLXdhcm0iIHdpZHRoPSIxMDAwIiBoZWlnaHQ9IjYwMCIgZmlsbD0idXJsKCNza1cpIi8+CjxnIGNsYXNzPSJj',
'bG91ZHMiIGZpbGw9IiNmZmYiIGZpbHRlcj0idXJsKCNibCkiPjxnIGNsYXNzPSJjbCI+PGVsbGlwc2UgY3g9IjIwMCIgY3k9IjEyMCIgcng9IjkwIiByeT0i',
'MjAiLz48ZWxsaXBzZSBjeD0iMjUwIiBjeT0iMTA2IiByeD0iNjAiIHJ5PSIxOCIvPjwvZz48ZyBjbGFzcz0iY2wgY2wyIj48ZWxsaXBzZSBjeD0iNTAwIiBj',
'eT0iMjAwIiByeD0iMTEwIiByeT0iMjIiLz48ZWxsaXBzZSBjeD0iNDQwIiBjeT0iMTkwIiByeD0iNjAiIHJ5PSIxNiIvPjwvZz48ZyBjbGFzcz0iY2wgY2wz',
'Ij48ZWxsaXBzZSBjeD0iNzAwIiBjeT0iNzAiIHJ4PSI4MCIgcnk9IjE2Ii8+PC9nPjwvZz4KPHBhdGggZD0iTTAgNDIwIEwwIDM5MiBROTAgMzYyIDE4MCAz',
'ODYgVDM2MCAzODAgVDU2MCAzOTAgVDc2MCAzNzQgVDEwMDAgMzg4IEwxMDAwIDQyMFoiIGZpbGw9IiMxYzJmM2QiIG9wYWNpdHk9Ii44NSIvPgo8ZWxsaXBz',
'ZSBjbGFzcz0iaGdsb3ciIGN4PSI1MDAiIGN5PSI0MjIiIHJ4PSI1MjAiIHJ5PSI4MCIgZmlsbD0idXJsKCNoZ2wpIi8+CjxyZWN0IHk9IjQyMCIgd2lkdGg9',
'IjEwMDAiIGhlaWdodD0iMTgwIiBmaWxsPSJ1cmwoI2dyKSIvPgo8ZyBjbGFzcz0icGFuZWxzIiBmaWxsPSJ1cmwoI3BuKSI+JHtQfTwvZz4KPC9zdmc+YDsK',
'ICBkb2N1bWVudC5ib2R5LnByZXBlbmQoZWwpOwogIHdpbmRvdy5fX3NreT1lbDsKfSkoKTsKPC9zY3JpcHQ+CjxzY3JpcHQ+Ci8qID09PT09IFVJIGN1c3Rv',
'bWl6YXRpb24gKHNldHRpbmdzIGNvbnRyb2wgdGhlIHdob2xlIGludGVyZmFjZSkgPT09PT0gKi8KKGZ1bmN0aW9uKCl7CmNvbnN0IFI9ZG9jdW1lbnQuZG9j',
'dW1lbnRFbGVtZW50LCQ9KHMscj1kb2N1bWVudCk9PnIucXVlcnlTZWxlY3RvcihzKTsKY29uc3QgREVGPXttb2RlOidhdXRvJyxhY2M6JyNmNWI4MWYnLHcx',
'OicjMmE3OGQ2Jyx3MjonI2ViNjgzNCcscmFpbDonIzEyMWEyZScsZm9udDoxMDAscmFkaXVzOjE0LGRlbnNlOmZhbHNlLGJnOidzY2VuZScsYmdQcmV2Oidz',
'Y2VuZScsdmVpbDozMCxjbzo4NCxoaWRlUGc6W10sb3JkZXI6W10saGlkZVc6W10sdGV4dHM6e319Owpjb25zdCBXSURHPVtbJ2twaScsJ9ij2LHZgtin2YUg',
'2KfZhNmF2YTYrti1INin2YTYrtmF2LPYqSddLFsndGFua3MnLCfYtdit2Kkg2KfZhNmF2K7YstmI2YYgKNin2YTYrtiy2KfZhtin2KopJ10sWydkb251dCcs',
'J9it2KfZhNipINin2YTYo9i12YbYp9mBICjYp9mE2K/Yp9im2LHYqSknXSxbJ21vbnRobHknLCfYp9mE2K3YsdmD2Kkg2KfZhNi02YfYsdmK2KknXSxbJ3Rv',
'cCcsJ9ij2YPYq9ixINin2YTYo9i12YbYp9mBINi12LHZgdmL2KcnXSxbJ2NyaXQnLCfYo9i12YbYp9mBINmF2LPYqtmH2YTZg9ipINmI2LHYtdmK2K/Zh9in',
'INmG2KfZgti1J10sWydwZW5kaW5nJywn2K3YsdmD2KfYqiDYqtit2KrYp9isINmF2LHYp9is2LnYqSddXTsKY29uc3QgU0xPVFM9W1snZGF3bicsJ9i12KjY',
'p9itICg1IOKAkyA4KSddLFsnZGF5Jywn2YbZh9in2LEgKDgg4oCTIDQ6MzApJ10sWydkdXNrJywn2LrYsdmI2KggKDQ6MzAg4oCTIDcpJ10sWyduaWdodCcs',
'J9mE2YrZhCAoNyDigJMgNSknXV07CmNvbnN0IGVzYz12PT5TdHJpbmcodj8/JycpLnJlcGxhY2UoL1smPD4iJ10vZyxjPT4oeycmJzonJmFtcDsnLCc8Jzon',
'Jmx0OycsJz4nOicmZ3Q7JywnIic6JyZxdW90OycsIiciOicmIzM5Oyd9W2NdKSk7CmxldCBQPUpTT04ucGFyc2UoSlNPTi5zdHJpbmdpZnkoREVGKSkscGVu',
'ZD1mYWxzZSx0aW1lcj0wLGVkaXQ9ZmFsc2U7CmNvbnN0IHBob3Rvcz17fSx1cmxzPXt9Owpjb25zdCBjbGVhbj1vPT57Y29uc3QgcD1KU09OLnBhcnNlKEpT',
'T04uc3RyaW5naWZ5KERFRikpO2lmKG8mJnR5cGVvZiBvPT09J29iamVjdCcpe2Zvcihjb25zdCBrIG9mIE9iamVjdC5rZXlzKERFRikpaWYob1trXSE9PXVu',
'ZGVmaW5lZCYmdHlwZW9mIG9ba109PT10eXBlb2YgREVGW2tdKXBba109b1trXTsKICBjb25zdCBjb2w9L14jWzAtOWEtZl17Nn0kL2k7Zm9yKGNvbnN0IGsg',
'b2YgWydhY2MnLCd3MScsJ3cyJywncmFpbCddKWlmKCFjb2wudGVzdChwW2tdKSlwW2tdPURFRltrXTsKICBwLmZvbnQ9TWF0aC5tYXgoODAsTWF0aC5taW4o',
'MTMwLCtwLmZvbnR8fDEwMCkpO3AucmFkaXVzPU1hdGgubWF4KDAsTWF0aC5taW4oMjYsK3AucmFkaXVzfHwwKSk7cC52ZWlsPU1hdGgubWF4KDAsTWF0aC5t',
'aW4oNzAsK3AudmVpbHx8MCkpO3AuY289TWF0aC5tYXgoNTUsTWF0aC5taW4oMTAwLCtwLmNvfHw4NCkpOwogIGlmKCFbJ2F1dG8nLCdsaWdodCcsJ2Rhcmsn',
'XS5pbmNsdWRlcyhwLm1vZGUpKXAubW9kZT0nYXV0byc7aWYoIVsnc2NlbmUnLCdwaG90bycsJ25vbmUnXS5pbmNsdWRlcyhwLmJnKSlwLmJnPSdzY2VuZSc7',
'aWYoIVsnc2NlbmUnLCdwaG90byddLmluY2x1ZGVzKHAuYmdQcmV2KSlwLmJnUHJldj0nc2NlbmUnOwogIHAuaGlkZVBnPShwLmhpZGVQZ3x8W10pLmZpbHRl',
'cih4PT50eXBlb2YgeD09PSdzdHJpbmcnJiZ4IT09J3NldHRpbmdzJyk7cC5vcmRlcj0ocC5vcmRlcnx8W10pLmZpbHRlcih4PT50eXBlb2YgeD09PSdzdHJp',
'bmcnKTtwLmhpZGVXPShwLmhpZGVXfHxbXSkuZmlsdGVyKHg9PnR5cGVvZiB4PT09J3N0cmluZycpOwogIGNvbnN0IHQ9e307aWYocC50ZXh0cyYmdHlwZW9m',
'IHAudGV4dHM9PT0nb2JqZWN0Jylmb3IoY29uc3QgW2ssdl0gb2YgT2JqZWN0LmVudHJpZXMocC50ZXh0cykpaWYodHlwZW9mIHY9PT0nc3RyaW5nJyYmayYm',
'dil0W2suc2xpY2UoMCwyMDApXT12LnNsaWNlKDAsMjAwKTtwLnRleHRzPXR9CiAgcmV0dXJuIHB9Owpjb25zdCBsdW09aD0+e2NvbnN0IG49cGFyc2VJbnQo',
'aC5zbGljZSgxKSwxNikscj1uPj4xNiYyNTUsZz1uPj44JjI1NSxiPW4mMjU1O3JldHVybiguMjEyNipyKy43MTUyKmcrLjA3MjIqYikvMjU1fTsKbGV0IHN0',
'PWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ3N0eWxlJyk7c3QuaWQ9J2JicC1jc3MnO2RvY3VtZW50LmhlYWQuYXBwZW5kQ2hpbGQoc3QpOwpmdW5jdGlvbiBh',
'cHBseUNzcygpewogIFIuc3R5bGUuc2V0UHJvcGVydHkoJy0tYWNjJyxQLmFjYyk7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS1hY2NmZycsbHVtKFAuYWNjKT4u',
'NTU/JyMyNDFhMDAnOicjZmZmZmZmJyk7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS13MScsUC53MSk7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS13MicsUC53Mik7',
'Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS1yYWlsJyxQLnJhaWwpOwogIFIuc3R5bGUuc2V0UHJvcGVydHkoJy0tY28nLFAuY28rJyUnKTtSLnN0eWxlLnNldFBy',
'b3BlcnR5KCctLXYxJywoUC52ZWlsKi4zKS50b0ZpeGVkKDApKyclJyk7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS12MicsUC52ZWlsKyclJyk7CiAgaWYoUC5t',
'b2RlPT09J2F1dG8nKVIucmVtb3ZlQXR0cmlidXRlKCdkYXRhLXRoZW1lJyk7ZWxzZSBSLnNldEF0dHJpYnV0ZSgnZGF0YS10aGVtZScsUC5tb2RlKTsKICBs',
'ZXQgYz0nLmFwcCxkaWFsb2d7em9vbTonKyhQLmZvbnQvMTAwKSsnfS5jYXJkLC5idG4saW5wdXQsc2VsZWN0LC5wYXBlcixkaWFsb2d7Ym9yZGVyLXJhZGl1',
'czonK1AucmFkaXVzKydweH1uYXYgYnV0dG9ue2JvcmRlci1yYWRpdXM6JytNYXRoLm1heCg0LFAucmFkaXVzLTQpKydweH0nOwogIGlmKFAuZGVuc2UpYys9',
'J3RoLHRke3BhZGRpbmc6NHB4IDhweH0uY2FyZHtwYWRkaW5nOjExcHh9LmdyaWR7Z2FwOjlweDttYXJnaW4tYm90dG9tOjlweH1tYWlue3BhZGRpbmctdG9w',
'OjEycHh9JzsKICBmb3IoY29uc3QgdyBvZiBQLmhpZGVXKWMrPSdbZGF0YS13PSInK3cucmVwbGFjZSgvW15hLXpdL2csJycpKyciXXtkaXNwbGF5Om5vbmUh',
'aW1wb3J0YW50fSc7CiAgYys9J2JvZHkuYmJwLWVkaXQgbmF2ICo6aG92ZXIsYm9keS5iYnAtZWRpdCAjdmlldyAqOmhvdmVye291dGxpbmU6MXB4IGRhc2hl',
'ZCB2YXIoLS1hY2MpO291dGxpbmUtb2Zmc2V0OjFweDtjdXJzb3I6dGV4dH0uYmJwLW92e3Bvc2l0aW9uOmZpeGVkO2luc2V0OjA7ei1pbmRleDo5OTk5ODti',
'YWNrZ3JvdW5kOiMwMDA3O2Rpc3BsYXk6Z3JpZDtwbGFjZS1pdGVtczpjZW50ZXI7cGFkZGluZzoxNnB4fS5iYnAtb3YgZm9ybXtiYWNrZ3JvdW5kOnZhcigt',
'LWNhcmQpO2NvbG9yOnZhcigtLWZnKTtib3JkZXItcmFkaXVzOjE0cHg7cGFkZGluZzoxNnB4O3dpZHRoOm1pbig0MjBweCwxMDAlKTtkaXNwbGF5OmdyaWQ7',
'Z2FwOjEwcHh9LmJicC1iYXJ7cG9zaXRpb246Zml4ZWQ7dG9wOjhweDtsZWZ0OjUwJTt0cmFuc2Zvcm06dHJhbnNsYXRlWCgtNTAlKTt6LWluZGV4Ojk5OTk3',
'O2JhY2tncm91bmQ6dmFyKC0tYWNjKTtjb2xvcjp2YXIoLS1hY2NmZyk7cGFkZGluZzo4cHggMTRweDtib3JkZXItcmFkaXVzOjEycHg7Zm9udC13ZWlnaHQ6',
'NzAwO2Rpc3BsYXk6ZmxleDtnYXA6MTBweDthbGlnbi1pdGVtczpjZW50ZXI7Ym94LXNoYWRvdzowIDRweCAxOHB4ICMwMDA1fSc7CiAgYys9JyNwcmVmcyBo',
'M3ttYXJnaW46MTZweCAwIDZweDtmb250LXNpemU6MTRweH0jcHJlZnMgLnN3e2Rpc3BsYXk6ZmxleDtnYXA6MTBweDtmbGV4LXdyYXA6d3JhcDthbGlnbi1p',
'dGVtczplbmR9I3ByZWZzIGlucHV0W3R5cGU9Y29sb3Jde3BhZGRpbmc6MnB4O2hlaWdodDozOHB4O3dpZHRoOjY0cHh9I3ByZWZzIGlucHV0W3R5cGU9cmFu',
'Z2Vde3BhZGRpbmc6MH0jcHJlZnMgLnBoNHtkaXNwbGF5OmdyaWQ7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVhdChhdXRvLWZpbGwsbWlubWF4KDE1MHB4',
'LDFmcikpO2dhcDoxMHB4fSNwcmVmcyAucGg0PmRpdntiYWNrZ3JvdW5kOnZhcigtLXNvZnQpO2JvcmRlci1yYWRpdXM6MTBweDtwYWRkaW5nOjhweDtkaXNw',
'bGF5OmdyaWQ7Z2FwOjZweH0jcHJlZnMgLnBoNCBpbWd7d2lkdGg6MTAwJTtoZWlnaHQ6ODBweDtvYmplY3QtZml0OmNvdmVyO2JvcmRlci1yYWRpdXM6NnB4',
'fSNwcmVmcyAucGg0IC5ub3toZWlnaHQ6ODBweDtkaXNwbGF5OmdyaWQ7cGxhY2UtaXRlbXM6Y2VudGVyO2NvbG9yOnZhcigtLW11dCk7Ym9yZGVyOjFweCBk',
'YXNoZWQgdmFyKC0tbGluZSk7Ym9yZGVyLXJhZGl1czo2cHh9I3ByZWZzIC5wZ2wgbGl7YWxpZ24taXRlbXM6Y2VudGVyfSNwcmVmcyAuY2hre2Rpc3BsYXk6',
'ZmxleDtnYXA6OHB4O2FsaWduLWl0ZW1zOmNlbnRlcjtmb250LXdlaWdodDo2MDA7Y29sb3I6dmFyKC0tZmcpO2ZvbnQtc2l6ZToxM3B4fSNwcmVmcyAuY2hr',
'IGlucHV0e3dpZHRoOmF1dG99JzsKICBzdC50ZXh0Q29udGVudD1jOwogIGNvbnN0IGhhc1BoPU9iamVjdC5rZXlzKHBob3RvcykubGVuZ3RoPjA7CiAgZG9j',
'dW1lbnQuYm9keS5jbGFzc0xpc3QudG9nZ2xlKCdza3knLFAuYmchPT0nbm9uZScpO2RvY3VtZW50LmJvZHkuY2xhc3NMaXN0LnRvZ2dsZSgnYmdwaG90bycs',
'UC5iZz09PSdwaG90bycmJmhhc1BoKTsKICBwaWNrUGhvdG8oKTsKfQovKiAtLS0tIHRleHQgb3ZlcnJpZGVzIC0tLS0gKi8KY29uc3Qgc2tpcD1uPT57Zm9y',
'KGxldCBlPW4ucGFyZW50RWxlbWVudDtlO2U9ZS5wYXJlbnRFbGVtZW50KXtjb25zdCB0PWUudGFnTmFtZTtpZih0PT09J1NDUklQVCd8fHQ9PT0nU1RZTEUn',
'fHx0PT09J1RFWFRBUkVBJ3x8ZS5pZD09PSdza3knfHxlLmNsYXNzTGlzdD8uY29udGFpbnMoJ2JicC1vdicpfHxlLmNsYXNzTGlzdD8uY29udGFpbnMoJ2Ji',
'cC1iYXInKSlyZXR1cm4gdHJ1ZX1yZXR1cm4gZmFsc2V9OwpmdW5jdGlvbiBvdk5vZGUobil7aWYobi5ub2RlVHlwZT09PTMpe2NvbnN0IHY9bi5ub2RlVmFs',
'dWUsdD12LnRyaW0oKTtpZih0JiZQLnRleHRzW3RdIT09dW5kZWZpbmVkJiYhc2tpcChuKSl7Y29uc3QgbnY9di5yZXBsYWNlKHQsKCk9PlAudGV4dHNbdF0p',
'O2lmKG52IT09diluLm5vZGVWYWx1ZT1udn1yZXR1cm59CiAgaWYobi5ub2RlVHlwZSE9PTF8fG4udGFnTmFtZT09PSdTQ1JJUFQnfHxuLnRhZ05hbWU9PT0n',
'U1RZTEUnfHxuLnRhZ05hbWU9PT0nVEVYVEFSRUEnfHxuLmlkPT09J3NreScpcmV0dXJuO24uY2hpbGROb2Rlcy5mb3JFYWNoKG92Tm9kZSl9CmZ1bmN0aW9u',
'IG92QWxsKCl7aWYoT2JqZWN0LmtleXMoUC50ZXh0cykubGVuZ3RoKW92Tm9kZShkb2N1bWVudC5ib2R5KX0KbmV3IE11dGF0aW9uT2JzZXJ2ZXIobD0+e2lm',
'KCFPYmplY3Qua2V5cyhQLnRleHRzKS5sZW5ndGgpcmV0dXJuO2Zvcihjb25zdCBtIG9mIGwpe2lmKG0udHlwZT09PSdjaGFyYWN0ZXJEYXRhJylvdk5vZGUo',
'bS50YXJnZXQpO2Vsc2UgbS5hZGRlZE5vZGVzLmZvckVhY2gob3ZOb2RlKX19KS5vYnNlcnZlKGRvY3VtZW50LmJvZHkse2NoaWxkTGlzdDp0cnVlLHN1YnRy',
'ZWU6dHJ1ZSxjaGFyYWN0ZXJEYXRhOnRydWV9KTsKLyogLS0tLSBzdG9yYWdlIC0tLS0gKi8KZnVuY3Rpb24gbG9jYWwoKXt0cnl7bG9jYWxTdG9yYWdlLnNl',
'dEl0ZW0oJ2JiLXByZWZzJyxKU09OLnN0cmluZ2lmeShQKSl9Y2F0Y2goZSl7fX0KZnVuY3Rpb24gc2F2ZSgpe2xvY2FsKCk7cGVuZD10cnVlO2NsZWFyVGlt',
'ZW91dCh0aW1lcik7dGltZXI9c2V0VGltZW91dChhc3luYygpPT57dHJ5e2F3YWl0IHdpbmRvdy5CQkg/LnNhdmVCcmFuZChKU09OLnN0cmluZ2lmeShQKSl9',
'Y2F0Y2goZSl7fXBlbmQ9ZmFsc2V9LDcwMCl9CmZ1bmN0aW9uIGxvYWQoKXtpZihwZW5kKXJldHVybjtsZXQgbz1udWxsO2NvbnN0IHM9d2luZG93Ll9fcHJl',
'ZnM7aWYocyl7dHJ5e289SlNPTi5wYXJzZShzKX1jYXRjaChlKXt9fWVsc2V7dHJ5e289SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItcHJl',
'ZnMnKXx8J251bGwnKX1jYXRjaChlKXt9fQogIGlmKCFvKXJldHVybjtjb25zdCBuPUpTT04uc3RyaW5naWZ5KGNsZWFuKG8pKTtpZihuPT09SlNPTi5zdHJp',
'bmdpZnkoUCkpcmV0dXJuO1A9Y2xlYW4obyk7bG9jYWwoKTthcHBseUNzcygpO2RvY3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAtc29mdCcp',
'KX0KLyogLS0tLSBwaG90b3MgKHBlciBkZXZpY2UsIEluZGV4ZWREQikgLS0tLSAqLwpjb25zdCBpZGI9KCk9Pm5ldyBQcm9taXNlKChvayxubyk9Pnt0cnl7',
'Y29uc3Qgcj1pbmRleGVkREIub3BlbignYmItYmcnLDEpO3Iub251cGdyYWRlbmVlZGVkPSgpPT5yLnJlc3VsdC5jcmVhdGVPYmplY3RTdG9yZSgncCcpO3Iu',
'b25zdWNjZXNzPSgpPT5vayhyLnJlc3VsdCk7ci5vbmVycm9yPSgpPT5ubyhyLmVycm9yKX1jYXRjaChlKXtubyhlKX19KTsKY29uc3QgaWRiT3A9YXN5bmMo',
'bSxrLHYpPT57Y29uc3QgZD1hd2FpdCBpZGIoKTtyZXR1cm4gbmV3IFByb21pc2UoKG9rLG5vKT0+e2NvbnN0IHQ9ZC50cmFuc2FjdGlvbigncCcsbT09PSdn',
'ZXQnPydyZWFkb25seSc6J3JlYWR3cml0ZScpLHM9dC5vYmplY3RTdG9yZSgncCcpLHE9bT09PSdnZXQnP3MuZ2V0KGspOm09PT0ncHV0Jz9zLnB1dCh2LGsp',
'OnMuZGVsZXRlKGspO3Eub25zdWNjZXNzPSgpPT5vayhxLnJlc3VsdCk7dC5vbmVycm9yPSgpPT5ubyh0LmVycm9yKX0pfTsKYXN5bmMgZnVuY3Rpb24gbG9h',
'ZFBob3Rvcygpe2Zvcihjb25zdCBba10gb2YgU0xPVFMpe3RyeXtjb25zdCBiPWF3YWl0IGlkYk9wKCdnZXQnLGspO2lmKGIpe3Bob3Rvc1trXT1iO3VybHNb',
'a109VVJMLmNyZWF0ZU9iamVjdFVSTChiKX19Y2F0Y2goZSl7fX1tb3VudFBoKCk7YXBwbHlDc3MoKX0KZnVuY3Rpb24gbW91bnRQaCgpe2NvbnN0IHNreT13',
'aW5kb3cuX19za3k7aWYoIXNreSlyZXR1cm47Zm9yKGNvbnN0IFtrXSBvZiBTTE9UUyl7bGV0IGQ9c2t5LnF1ZXJ5U2VsZWN0b3IoJy5waFtkYXRhLXM9Iicr',
'aysnIl0nKTtpZihwaG90b3Nba10pe2lmKCFkKXtkPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2RpdicpO2QuY2xhc3NOYW1lPSdwaCc7ZC5kYXRhc2V0LnM9',
'aztza3kuaW5zZXJ0QmVmb3JlKGQsc2t5LmZpcnN0Q2hpbGQubmV4dFNpYmxpbmcpfWQuc3R5bGUuYmFja2dyb3VuZEltYWdlPSd1cmwoJyt1cmxzW2tdKycp',
'J31lbHNlIGlmKGQpZC5yZW1vdmUoKX19CmZ1bmN0aW9uIHNsb3ROb3coKXtjb25zdCB0PW5ldyBEYXRlKCksaD10LmdldEhvdXJzKCkrdC5nZXRNaW51dGVz',
'KCkvNjA7cmV0dXJuIGg+PTUmJmg8OD8nZGF3bic6aD49OCYmaDwxNi41PydkYXknOmg+PTE2LjUmJmg8MTk/J2R1c2snOiduaWdodCd9CmNvbnN0IFBSRUY9',
'e2Rhd246WydkYXduJywnZGF5JywnZHVzaycsJ25pZ2h0J10sZGF5OlsnZGF5JywnZGF3bicsJ2R1c2snLCduaWdodCddLGR1c2s6WydkdXNrJywnZGF5Jywn',
'ZGF3bicsJ25pZ2h0J10sbmlnaHQ6WyduaWdodCcsJ2R1c2snLCdkYXduJywnZGF5J119OwpmdW5jdGlvbiBwaWNrUGhvdG8oKXtjb25zdCBza3k9d2luZG93',
'Ll9fc2t5O2lmKCFza3kpcmV0dXJuO2NvbnN0IHVzZT1QUkVGW3Nsb3ROb3coKV0uZmluZChrPT5waG90b3Nba10pO3NreS5xdWVyeVNlbGVjdG9yQWxsKCcu',
'cGgnKS5mb3JFYWNoKGQ9PmQuY2xhc3NMaXN0LnRvZ2dsZSgnb24nLGQuZGF0YXNldC5zPT09dXNlJiZQLmJnPT09J3Bob3RvJykpfQpzZXRJbnRlcnZhbChw',
'aWNrUGhvdG8sNjAwMDApOwpmdW5jdGlvbiBzaHJpbmsoZmlsZSl7cmV0dXJuIG5ldyBQcm9taXNlKChvayxubyk9Pntjb25zdCB1PVVSTC5jcmVhdGVPYmpl',
'Y3RVUkwoZmlsZSksaT1uZXcgSW1hZ2UoKTtpLm9ubG9hZD0oKT0+e2NvbnN0IGs9TWF0aC5taW4oMSwxOTIwL01hdGgubWF4KGkud2lkdGgsaS5oZWlnaHQp',
'KSxjPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2NhbnZhcycpO2Mud2lkdGg9TWF0aC5yb3VuZChpLndpZHRoKmspO2MuaGVpZ2h0PU1hdGgucm91bmQoaS5o',
'ZWlnaHQqayk7Yy5nZXRDb250ZXh0KCcyZCcpLmRyYXdJbWFnZShpLDAsMCxjLndpZHRoLGMuaGVpZ2h0KTtVUkwucmV2b2tlT2JqZWN0VVJMKHUpO2MudG9C',
'bG9iKGI9PmI/b2soYik6bm8oKSwnaW1hZ2UvanBlZycsLjgyKX07aS5vbmVycm9yPSgpPT57VVJMLnJldm9rZU9iamVjdFVSTCh1KTtubygpfTtpLnNyYz11',
'fSl9Ci8qIC0tLS0gcGFnZXMgLS0tLSAqLwp3aW5kb3cuQkJQPXtsb2FkLAogIHBhZ2VzKGFsbCl7bGV0IGw9YWxsLnNsaWNlKCk7aWYoUC5vcmRlci5sZW5n',
'dGgpbC5zb3J0KChhLGIpPT57Y29uc3QgeD1QLm9yZGVyLmluZGV4T2YoYVswXSkseT1QLm9yZGVyLmluZGV4T2YoYlswXSk7cmV0dXJuKHg8MD85OTp4KS0o',
'eTwwPzk5OnkpfSk7bD1sLmZpbHRlcihwPT5wWzBdPT09J3NldHRpbmdzJ3x8IVAuaGlkZVBnLmluY2x1ZGVzKHBbMF0pKTtyZXR1cm4gd2luZG93LkJCVT9C',
'QlUucGFnZXMobCk6bH0sCiAgaHRtbCgpe3JldHVybiAnPGRpdiBjbGFzcz0iY2FyZCIgaWQ9InByZWZzIiBzdHlsZT0ibWF4LXdpZHRoOjg2MHB4O21hcmdp',
'bi1ib3R0b206MTRweCI+Jytpbm5lcigpKyc8L2Rpdj4nfX07CndpbmRvdy50b2dnbGVTa3k9KCk9PntpZihQLmJnPT09J25vbmUnKXtQLmJnPVAuYmdQcmV2',
'fHwnc2NlbmUnfWVsc2V7UC5iZ1ByZXY9UC5iZztQLmJnPSdub25lJ31hcHBseUNzcygpO3NhdmUoKTtyZWRyYXcoKX07CmZ1bmN0aW9uIHBhZ2VzQWxsKCl7',
'cmV0dXJuIHdpbmRvdy5CQkg/QkJILnBhZ2VzKCk6W119CmZ1bmN0aW9uIGlubmVyKCl7CiAgY29uc3QgQj0oYSx2LHQsY3VyKT0+YDxidXR0b24gdHlwZT0i',
'YnV0dG9uIiBjbGFzcz0iYnRuICR7Y3VyPT09dj8nb24nOicnfSIgZGF0YS1wYT0iJHthfSIgZGF0YS12PSIke3Z9Ij4ke3R9PC9idXR0b24+YDsKICBjb25z',
'dCBjb2w9KGssdCk9PmA8bGFiZWw+JHt0fTxpbnB1dCB0eXBlPSJjb2xvciIgZGF0YS1wPSIke2t9IiB2YWx1ZT0iJHtQW2tdfSI+PC9sYWJlbD5gOwogIGNv',
'bnN0IHJuZz0oayx0LG1uLG14LHUpPT5gPGxhYmVsPiR7dH06IDxiIGlkPSJwdi0ke2t9Ij4ke1Bba119JHt1fTwvYj48aW5wdXQgdHlwZT0icmFuZ2UiIGRh',
'dGEtcD0iJHtrfSIgbWluPSIke21ufSIgbWF4PSIke214fSIgdmFsdWU9IiR7UFtrXX0iPjwvbGFiZWw+YDsKICBjb25zdCBwZz1wYWdlc0FsbCgpLG9yZD1w',
'Zy5zbGljZSgpLnNvcnQoKGEsYik9Pntjb25zdCB4PVAub3JkZXIuaW5kZXhPZihhWzBdKSx5PVAub3JkZXIuaW5kZXhPZihiWzBdKTtyZXR1cm4oeDwwPzk5',
'OngpLSh5PDA/OTk6eSl9KTsKICBjb25zdCBoYXNQPU9iamVjdC5rZXlzKHBob3RvcykubGVuZ3RoPjA7CiAgcmV0dXJuIGA8aDI+2KrYrti12YrYtSDYp9mE',
'2YjYp9is2YfYqTwvaDI+PHAgY2xhc3M9Im11dCI+2KPZiiDYqti62YrZitixINio2YrYqti32KjZgiDZgdmI2LHZi9inINmI2KjZitiq2K3Zgdi4INmF2Lkg',
'2KXYudiv2KfYr9in2KrZgy4g2KfZhNi12YjYsSDYqNiq2KrYrdmB2Lgg2LnZhNmJINin2YTYrNmH2KfYsiDYr9mHINio2LMuPC9wPgo8aDM+2KfZhNmF2LjZ',
'h9ixPC9oMz48ZGl2IGNsYXNzPSJzdyI+JHtCKCdtb2RlJywnYXV0bycsJ9iq2YTZgtin2KbZiicsUC5tb2RlKX0ke0IoJ21vZGUnLCdsaWdodCcsJ9mB2KfY',
'qtitJyxQLm1vZGUpfSR7QignbW9kZScsJ2RhcmsnLCfYr9in2YPZhicsUC5tb2RlKX08c3BhbiBzdHlsZT0iZmxleDoxIj48L3NwYW4+JHtCKCdkZW5zZScs',
'JzAnLCfZhdix2YrYrScsUC5kZW5zZT8nMSc6JzAnKX0ke0IoJ2RlbnNlJywnMScsJ9mF2LbYutmI2LcnLFAuZGVuc2U/JzEnOicwJyl9PC9kaXY+CjxkaXYg',
'Y2xhc3M9InN3IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPiR7Y29sKCdhY2MnLCfZhNmI2YYg2KfZhNiq2YXZitmK2LIg2YjYp9mE2KPYstix2KfYsScpfSR7',
'Y29sKCd3MScsJ9mE2YjZhiDYp9mE2YXYrtiy2YYg2KfZhNij2YjZhCcpfSR7Y29sKCd3MicsJ9mE2YjZhiDYp9mE2YXYrtiy2YYg2KfZhNiq2KfZhtmKJyl9',
'JHtjb2woJ3JhaWwnLCfZhNmI2YYg2KfZhNmC2KfZitmF2Kkg2KfZhNis2KfZhtio2YrYqScpfTxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBk',
'YXRhLXBhPSJjb2xvcnMiPtin2YTYo9mE2YjYp9mGINin2YTYo9i12YTZitipPC9idXR0b24+PC9kaXY+CjxkaXYgY2xhc3M9ImZvcm0iIHN0eWxlPSJtYXJn',
'aW4tdG9wOjhweCI+JHtybmcoJ2ZvbnQnLCfYrdis2YUg2KfZhNiu2Lcg2YjYp9mE2LnZhtin2LXYsScsODAsMTMwLCclJyl9JHtybmcoJ3JhZGl1cycsJ9in',
'2LPYqtiv2KfYsdipINin2YTYstmI2KfZitinJywwLDI2LCdweCcpfTwvZGl2Pgo8aDM+2KfZhNiu2YTZgdmK2Kk8L2gzPjxkaXYgY2xhc3M9InN3Ij4ke0Io',
'J2JnJywnc2NlbmUnLCfYsdiz2YUg2YXYqtit2LHZgyAo2LTZhdizINiq2LTYsdmCINmI2KrYutix2KgpJyxQLmJnKX0ke0IoJ2JnJywncGhvdG8nLCfYtdmI',
'2LEg2K3ZgtmK2YLZitipJyxQLmJnKX0ke0IoJ2JnJywnbm9uZScsJ9io2K/ZiNmGINiu2YTZgdmK2KknLFAuYmcpfTwvZGl2Pgo8ZGl2IGNsYXNzPSJmb3Jt',
'IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPiR7cm5nKCd2ZWlsJywn2KrYuti32YrYqSDYp9mE2K7ZhNmB2YrYqSAo2YTZhNmI2LbZiNitKScsMCw3MCwnJScp',
'fSR7cm5nKCdjbycsJ9i52KrYp9mF2Kkg2KfZhNmD2LHZiNiqJyw1NSwxMDAsJyUnKX08L2Rpdj4KPHAgY2xhc3M9Im11dCIgc3R5bGU9Im1hcmdpbjo4cHgg',
'MCA0cHgiPti12YjYsSDYrdmC2YrZgtmK2Kkg2YTZhdit2LfYqtmDOiDYp9mE2LXZiNixINio2KrYqtio2K/ZhCDZhNmI2K3Yr9mH2Kcg2K3Ys9ioINiz2KfY',
'udipINin2YTYrNmH2KfYsi4g2YTZiCDYsdmB2LnYqtmKINi12YjYsdipINmI2KfYrdiv2Kkg2KjYsyDZh9iq2YHYttmEINir2KfYqNiq2KkuICR7UC5iZz09',
'PSdwaG90bycmJiFoYXNQPyc8YiBzdHlsZT0iY29sb3I6dmFyKC0tYmFkKSI+2KfYsdmB2LnZiiDYtdmI2LHYqSDZiNin2K3Yr9ipINi52YTZiSDYp9mE2KPZ',
'gtmEINi52LTYp9mGINiq2LjZh9ixLjwvYj4nOicnfTwvcD4KPGRpdiBjbGFzcz0icGg0Ij4ke1NMT1RTLm1hcCgoW2ssdF0pPT5gPGRpdj48Yj4ke3R9PC9i',
'PiR7cGhvdG9zW2tdP2A8aW1nIHNyYz0iJHt1cmxzW2tdfSIgYWx0PSIiPmA6JzxkaXYgY2xhc3M9Im5vIj7ZhNinINiq2YjYrNivINi12YjYsdipPC9kaXY+',
'J308bGFiZWwgY2xhc3M9ImJ0biIgc3R5bGU9InRleHQtYWxpZ246Y2VudGVyIj4ke3Bob3Rvc1trXT8n2KrYutmK2YrYsSc6J9ix2YHYuSDYtdmI2LHYqSd9',
'PGlucHV0IHR5cGU9ImZpbGUiIGFjY2VwdD0iaW1hZ2UvKiIgZGF0YS1zbG90PSIke2t9IiBoaWRkZW4+PC9sYWJlbD4ke3Bob3Rvc1trXT9gPGJ1dHRvbiB0',
'eXBlPSJidXR0b24iIGNsYXNzPSJidG4gYmFkIiBkYXRhLXBhPSJkZWxwaCIgZGF0YS12PSIke2t9Ij7Yrdiw2YE8L2J1dHRvbj5gOicnfTwvZGl2PmApLmpv',
'aW4oJycpfTwvZGl2Pgo8aDM+2KfZhNmC2KfZitmF2Kkg2KfZhNis2KfZhtio2YrYqTwvaDM+PHVsIGNsYXNzPSJsaXN0IHBnbCI+JHtvcmQubWFwKChbayx0',
'XSxpKT0+YDxsaT48bGFiZWwgY2xhc3M9ImNoayI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBkYXRhLXBnPSIke2t9IiAke1AuaGlkZVBnLmluY2x1ZGVzKGsp',
'PycnOidjaGVja2VkJ30gJHtrPT09J3NldHRpbmdzJz8nZGlzYWJsZWQnOicnfT4gJHt0fTwvbGFiZWw+PHNwYW4+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNs',
'YXNzPSJidG4iIGRhdGEtcGE9InVwIiBkYXRhLXY9IiR7a30iICR7aT8nJzonZGlzYWJsZWQnfT7ilrI8L2J1dHRvbj4gPGJ1dHRvbiB0eXBlPSJidXR0b24i',
'IGNsYXNzPSJidG4iIGRhdGEtcGE9ImRuIiBkYXRhLXY9IiR7a30iICR7aTxvcmQubGVuZ3RoLTE/Jyc6J2Rpc2FibGVkJ30+4pa8PC9idXR0b24+PC9zcGFu',
'PjwvbGk+YCkuam9pbignJyl9PC91bD4KPGgzPti52YbYp9i12LEg2YTZiNit2Kkg2KfZhNiq2K3Zg9mFPC9oMz48ZGl2IGNsYXNzPSJzdyI+JHtXSURHLm1h',
'cCgoW2ssdF0pPT5gPGxhYmVsIGNsYXNzPSJjaGsiPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgZGF0YS13PSIke2t9IiAke1AuaGlkZVcuaW5jbHVkZXMoayk/',
'Jyc6J2NoZWNrZWQnfT4gJHt0fTwvbGFiZWw+YCkuam9pbignJyl9PC9kaXY+CjxoMz7Yqti52K/ZitmEINij2Yog2YPZhNmF2Kkg2YHZiiDYp9mE2KjYsdmG',
'2KfZhdisPC9oMz48cCBjbGFzcz0ibXV0IiBzdHlsZT0ibWFyZ2luOjAgMCA2cHgiPtin2LbYuti32YogItmI2LbYuSDYqti52K/ZitmEINin2YTZhti12YjY',
'tSIg2YjYqNi52K/ZitmGINin2LbYuti32Yog2LnZhNmJINij2Yog2YPZhNmF2Kkg2KPZiCDYudmG2YjYp9mGINij2Ygg2LLYsdin2LEg2YjYutmK2ZHYsdmK',
'2YcuINin2YTYqti62YrZitixINio2YrYuNmH2LEg2YHZiiDYp9mE2LTYp9i02Kkg2YPZhNmH2KcuPC9wPgo8ZGl2IGNsYXNzPSJzdyI+PGJ1dHRvbiB0eXBl',
'PSJidXR0b24iIGNsYXNzPSJidG4gcHJpIiBkYXRhLXBhPSJlZGl0Ij7ZiNi22Lkg2KrYudiv2YrZhCDYp9mE2YbYtdmI2LU8L2J1dHRvbj48L2Rpdj4KPHVs',
'IGNsYXNzPSJsaXN0IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPiR7T2JqZWN0LmVudHJpZXMoUC50ZXh0cykubWFwKChbayx2XSk9PmA8bGk+PHNwYW4+PGJk',
'aT4ke2VzYyhrKX08L2JkaT4g4oaQIDxiPjxiZGk+JHtlc2Modil9PC9iZGk+PC9iPjwvc3Bhbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBi',
'YWQiIGRhdGEtcGE9ImRlbHR4dCIgZGF0YS12PSIke2VzYyhrKX0iPtin2LPYqtix2KzYp9i5PC9idXR0b24+PC9saT5gKS5qb2luKCcnKXx8JzxsaSBjbGFz',
'cz0ibXV0Ij7ZhNinINiq2YjYrNivINiq2LnYr9mK2YTYp9iqINi52YTZiSDYp9mE2YbYtdmI2LU8L2xpPid9PC91bD4KPGRpdiBjbGFzcz0ic3ciIHN0eWxl',
'PSJtYXJnaW4tdG9wOjEycHgiPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1wYT0icmVzZXRhbGwiPtil2LnYp9iv2Kkg2LbY',
'qNi3INmD2YQg2KfZhNiq2K7YtdmK2LU8L2J1dHRvbj48L2Rpdj5gfQpmdW5jdGlvbiByZWRyYXcoKXtjb25zdCBlPWRvY3VtZW50LmdldEVsZW1lbnRCeUlk',
'KCdwcmVmcycpO2lmKGUpZS5pbm5lckhUTUw9aW5uZXIoKX0KZnVuY3Rpb24gY2hhbmdlZFN0cnVjdCgpe2FwcGx5Q3NzKCk7c2F2ZSgpO2RvY3VtZW50LmRp',
'c3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAnKSl9CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxlPT57Y29uc3QgdD1lLnRhcmdldDtpZigh',
'dC5jbG9zZXN0Py4oJyNwcmVmcycpfHwhdC5kYXRhc2V0LnApcmV0dXJuO2NvbnN0IGs9dC5kYXRhc2V0LnA7UFtrXT10LnR5cGU9PT0ncmFuZ2UnPyt0LnZh',
'bHVlOnQudmFsdWU7Y29uc3Qgbz1kb2N1bWVudC5nZXRFbGVtZW50QnlJZCgncHYtJytrKTtpZihvKW8udGV4dENvbnRlbnQ9UFtrXSsoaz09PSdmb250Jz8n',
'JSc6az09PSdyYWRpdXMnPydweCc6JyUnKTthcHBseUNzcygpO3NhdmUoKX0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLGFzeW5jIGU9',
'Pntjb25zdCB0PWUudGFyZ2V0O2lmKCF0LmNsb3Nlc3Q/LignI3ByZWZzJykpcmV0dXJuOwogIGlmKHQuZGF0YXNldC5wZyl7Y29uc3Qgaz10LmRhdGFzZXQu',
'cGc7UC5oaWRlUGc9UC5oaWRlUGcuZmlsdGVyKHg9PnghPT1rKTtpZighdC5jaGVja2VkKVAuaGlkZVBnLnB1c2goayk7Y2hhbmdlZFN0cnVjdCgpO3JldHVy',
'bn0KICBpZih0LmRhdGFzZXQudyl7Y29uc3Qgaz10LmRhdGFzZXQudztQLmhpZGVXPVAuaGlkZVcuZmlsdGVyKHg9PnghPT1rKTtpZighdC5jaGVja2VkKVAu',
'aGlkZVcucHVzaChrKTthcHBseUNzcygpO3NhdmUoKTtyZXR1cm59CiAgaWYodC5kYXRhc2V0LnNsb3QmJnQuZmlsZXNbMF0pe2NvbnN0IGs9dC5kYXRhc2V0',
'LnNsb3Q7dHJ5e2NvbnN0IGI9YXdhaXQgc2hyaW5rKHQuZmlsZXNbMF0pO2F3YWl0IGlkYk9wKCdwdXQnLGssYik7cGhvdG9zW2tdPWI7aWYodXJsc1trXSlV',
'UkwucmV2b2tlT2JqZWN0VVJMKHVybHNba10pO3VybHNba109VVJMLmNyZWF0ZU9iamVjdFVSTChiKTttb3VudFBoKCk7aWYoUC5iZyE9PSdwaG90bycpe1Au',
'Ymc9J3Bob3RvJztzYXZlKCl9YXBwbHlDc3MoKTtyZWRyYXcoKX1jYXRjaCh4KXt3aW5kb3cuQkJIPy50b2FzdCgn2KrYudiw2LEg2K3Zgdi4INin2YTYtdmI',
'2LHYqdiMINis2LHZkdio2Yog2LXZiNix2Kkg2KrYp9mG2YrYqScpfX19KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jIGU9PnsK',
'ICBpZihlZGl0JiYhZS50YXJnZXQuY2xvc2VzdCgnLmJicC1vdiwuYmJwLWJhcicpKXtlLnByZXZlbnREZWZhdWx0KCk7ZS5zdG9wUHJvcGFnYXRpb24oKTtl',
'LnN0b3BJbW1lZGlhdGVQcm9wYWdhdGlvbigpO3JldHVybiBlZGl0QXQoZS5jbGllbnRYLGUuY2xpZW50WSl9CiAgY29uc3QgYj1lLnRhcmdldC5jbG9zZXN0',
'Py4oJyNwcmVmcyBbZGF0YS1wYV0nKTtpZighYilyZXR1cm47Y29uc3QgYT1iLmRhdGFzZXQucGEsdj1iLmRhdGFzZXQudjsKICBpZihhPT09J21vZGUnKXtQ',
'Lm1vZGU9djthcHBseUNzcygpO3NhdmUoKTtyZWRyYXcoKX0KICBlbHNlIGlmKGE9PT0nZGVuc2UnKXtQLmRlbnNlPXY9PT0nMSc7YXBwbHlDc3MoKTtzYXZl',
'KCk7cmVkcmF3KCl9CiAgZWxzZSBpZihhPT09J2JnJyl7UC5iZz12O2lmKHYhPT0nbm9uZScpUC5iZ1ByZXY9djthcHBseUNzcygpO3NhdmUoKTtyZWRyYXco',
'KX0KICBlbHNlIGlmKGE9PT0nY29sb3JzJyl7T2JqZWN0LmFzc2lnbihQLHthY2M6REVGLmFjYyx3MTpERUYudzEsdzI6REVGLncyLHJhaWw6REVGLnJhaWx9',
'KTthcHBseUNzcygpO3NhdmUoKTtyZWRyYXcoKX0KICBlbHNlIGlmKGE9PT0nZGVscGgnKXt0cnl7YXdhaXQgaWRiT3AoJ2RlbCcsdil9Y2F0Y2goeCl7fWRl',
'bGV0ZSBwaG90b3Nbdl07aWYodXJsc1t2XSl7VVJMLnJldm9rZU9iamVjdFVSTCh1cmxzW3ZdKTtkZWxldGUgdXJsc1t2XX1tb3VudFBoKCk7YXBwbHlDc3Mo',
'KTtyZWRyYXcoKX0KICBlbHNlIGlmKGE9PT0ndXAnfHxhPT09J2RuJyl7Y29uc3QgaWRzPXBhZ2VzQWxsKCkubWFwKHA9PnBbMF0pLnNvcnQoKHgseSk9Pntj',
'b25zdCBpPVAub3JkZXIuaW5kZXhPZih4KSxqPVAub3JkZXIuaW5kZXhPZih5KTtyZXR1cm4oaTwwPzk5OmkpLShqPDA/OTk6ail9KSxpPWlkcy5pbmRleE9m',
'KHYpLGo9YT09PSd1cCc/aS0xOmkrMTtpZihqPj0wJiZqPGlkcy5sZW5ndGgpe1tpZHNbaV0saWRzW2pdXT1baWRzW2pdLGlkc1tpXV07UC5vcmRlcj1pZHM7',
'Y2hhbmdlZFN0cnVjdCgpfX0KICBlbHNlIGlmKGE9PT0nZWRpdCcpe3NldEVkaXQodHJ1ZSl9CiAgZWxzZSBpZihhPT09J2RlbHR4dCcpe2RlbGV0ZSBQLnRl',
'eHRzW3ZdO3NhdmUoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5ldyBFdmVudCgnYmJwJykpfQogIGVsc2UgaWYoYT09PSdyZXNldGFsbCcpe2lmKCFiLmRh',
'dGFzZXQuYXJtZWQpe2IuZGF0YXNldC5hcm1lZD0xO2IudGV4dENvbnRlbnQ9J9in2LbYuti32Yog2KrYp9mG2Yog2YTZhNiq2KPZg9mK2K8nO3JldHVybn1j',
'b25zdCBiZz1QLmJnO1A9Y2xlYW4obnVsbCk7YXBwbHlDc3MoKTtzYXZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQoJ2JicCcpKX0KfSx0',
'cnVlKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignYmJwJywoKT0+c2V0VGltZW91dCgoKT0+e292QWxsKCk7cmVkcmF3KCl9LDApKTsKZG9jdW1lbnQu',
'YWRkRXZlbnRMaXN0ZW5lcignYmJwLXNvZnQnLCgpPT5zZXRUaW1lb3V0KCgpPT57b3ZBbGwoKTtyZWRyYXcoKX0sMCkpOwovKiAtLS0tIGNsaWNrLXRvLWVk',
'aXQgdGV4dCAtLS0tICovCmZ1bmN0aW9uIHNldEVkaXQob24pe2VkaXQ9b247ZG9jdW1lbnQuYm9keS5jbGFzc0xpc3QudG9nZ2xlKCdiYnAtZWRpdCcsb24p',
'O2RvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJy5iYnAtYmFyJyk/LnJlbW92ZSgpOwogIGlmKG9uKXtjb25zdCBkPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2Rp',
'dicpO2QuY2xhc3NOYW1lPSdiYnAtYmFyJztkLmlubmVySFRNTD0nPHNwYW4+2YjYtti5INin2YTYqti52K/ZitmEOiDYp9i22LrYt9mKINi52YTZiSDYo9mK',
'INmG2LUg2YTYqti62YrZitix2Yc8L3NwYW4+PGJ1dHRvbiBjbGFzcz0iYnRuIiB0eXBlPSJidXR0b24iPtil2YbZh9in2KE8L2J1dHRvbj4nO2QucXVlcnlT',
'ZWxlY3RvcignYnV0dG9uJykub25jbGljaz1lPT57ZS5zdG9wUHJvcGFnYXRpb24oKTtzZXRFZGl0KGZhbHNlKTtyZWRyYXcoKX07ZG9jdW1lbnQuYm9keS5h',
'cHBlbmRDaGlsZChkKX19CmZ1bmN0aW9uIHRleHRBdCh4LHkpe2xldCBuPW51bGwsbz0wO2lmKGRvY3VtZW50LmNhcmV0UG9zaXRpb25Gcm9tUG9pbnQpe2Nv',
'bnN0IHA9ZG9jdW1lbnQuY2FyZXRQb3NpdGlvbkZyb21Qb2ludCh4LHkpO2lmKHApe249cC5vZmZzZXROb2RlO289cC5vZmZzZXR9fWVsc2UgaWYoZG9jdW1l',
'bnQuY2FyZXRSYW5nZUZyb21Qb2ludCl7Y29uc3Qgcj1kb2N1bWVudC5jYXJldFJhbmdlRnJvbVBvaW50KHgseSk7aWYocil7bj1yLnN0YXJ0Q29udGFpbmVy',
'O289ci5zdGFydE9mZnNldH19CiAgaWYobiYmbi5ub2RlVHlwZT09PTMmJm4ubm9kZVZhbHVlLnRyaW0oKSl7Y29uc3Qgcj1kb2N1bWVudC5jcmVhdGVSYW5n',
'ZSgpO3Iuc2VsZWN0Tm9kZUNvbnRlbnRzKG4pO2NvbnN0IHJzPVsuLi5yLmdldENsaWVudFJlY3RzKCldO2lmKHJzLnNvbWUocT0+eD49cS5sZWZ0LTQmJng8',
'PXEucmlnaHQrNCYmeT49cS50b3AtNCYmeTw9cS5ib3R0b20rNCkpcmV0dXJuIG59CiAgbGV0IGVsPWRvY3VtZW50LmVsZW1lbnRGcm9tUG9pbnQoeCx5KTtm',
'b3IobGV0IGs9MDtlbCYmazw0JiZlbCE9PWRvY3VtZW50LmJvZHk7aysrLGVsPWVsLnBhcmVudEVsZW1lbnQpe2NvbnN0IHc9ZG9jdW1lbnQuY3JlYXRlVHJl',
'ZVdhbGtlcihlbCxOb2RlRmlsdGVyLlNIT1dfVEVYVCk7bGV0IG07d2hpbGUobT13Lm5leHROb2RlKCkpaWYobS5ub2RlVmFsdWUudHJpbSgpJiYhc2tpcCht',
'KSlyZXR1cm4gbX1yZXR1cm4gbnVsbH0KZnVuY3Rpb24gZWRpdEF0KHgseSl7Y29uc3Qgbj10ZXh0QXQoeCx5KTtpZighbnx8c2tpcChuKSlyZXR1cm4gd2lu',
'ZG93LkJCSD8udG9hc3QoJ9mF2YHZiti0INmG2LUg2YfZhtinJyk7Y29uc3QgY3VyPW4ubm9kZVZhbHVlLnRyaW0oKTsKICBpZigvXltcZFxzLiw6JS8rXC3i',
'gJPCtygpXSskLy50ZXN0KGN1cikpcmV0dXJuIHdpbmRvdy5CQkg/LnRvYXN0KCfYp9mE2KPYsdmC2KfZhSDYrNin2YrYqSDZhdmGINin2YTYqNmK2KfZhtin',
'2Kog2YjZhdi0INio2KrYqti62YrYsSDZhdmGINmH2YbYpycpOwogIGNvbnN0IG9yaWc9T2JqZWN0LmtleXMoUC50ZXh0cykuZmluZChrPT5QLnRleHRzW2td',
'PT09Y3VyKXx8Y3VyOwogIGNvbnN0IG89ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnZGl2Jyk7by5jbGFzc05hbWU9J2JicC1vdic7by5pbm5lckhUTUw9Jzxm',
'b3JtPjxiPtiq2LnYr9mK2YQg2KfZhNmG2LU8L2I+PHNwYW4gY2xhc3M9Im11dCI+2KfZhNij2LXZhNmKOiA8YmRpPjwvYmRpPjwvc3Bhbj48aW5wdXQgbmFt',
'ZT0idiIgbWF4bGVuZ3RoPSIyMDAiIHJlcXVpcmVkPjxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4PC9idXR0b24+PGJ1',
'dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtYz0iMSI+2KXZhNi62KfYoTwvYnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0i',
'YnRuIGJhZCIgZGF0YS1yPSIxIj7Yp9iz2KrYsdis2KfYuSDYp9mE2KPYtdmE2Yo8L2J1dHRvbj48L2Rpdj48L2Zvcm0+JzsKICBvLnF1ZXJ5U2VsZWN0b3Io',
'J2JkaScpLnRleHRDb250ZW50PW9yaWc7Y29uc3QgZj1vLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKTtmLnYudmFsdWU9Y3VyO2RvY3VtZW50LmJvZHkuYXBwZW5k',
'Q2hpbGQobyk7Zi52LmZvY3VzKCk7Zi52LnNlbGVjdCgpOwogIG8uYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2PT57ZXYuc3RvcFByb3BhZ2F0aW9uKCk7',
'aWYoZXYudGFyZ2V0PT09b3x8ZXYudGFyZ2V0LmRhdGFzZXQuYylvLnJlbW92ZSgpO2Vsc2UgaWYoZXYudGFyZ2V0LmRhdGFzZXQucil7ZGVsZXRlIFAudGV4',
'dHNbb3JpZ107by5yZW1vdmUoKTtzYXZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQoJ2JicCcpKX19KTsKICBmLm9uc3VibWl0PWV2PT57',
'ZXYucHJldmVudERlZmF1bHQoKTtjb25zdCB2PWYudi52YWx1ZS50cmltKCk7aWYodiYmdiE9PW9yaWcpUC50ZXh0c1tvcmlnXT12O2Vsc2UgZGVsZXRlIFAu',
'dGV4dHNbb3JpZ107by5yZW1vdmUoKTtzYXZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQoJ2JicCcpKX19Ci8qIC0tLS0gaW5pdCAtLS0t',
'ICovCnRyeXtQPWNsZWFuKEpTT04ucGFyc2UobG9jYWxTdG9yYWdlLmdldEl0ZW0oJ2JiLXByZWZzJyl8fCdudWxsJykpfWNhdGNoKGUpe30KYXBwbHlDc3Mo',
'KTtsb2FkUGhvdG9zKCk7bG9hZCgpO3NldFRpbWVvdXQob3ZBbGwsMCk7Cn0pKCk7Cjwvc2NyaXB0Pgo8c2NyaXB0PgovKiA9PT09PSBzZXJ2ZXItYmFja2Vk',
'IHVzZXJzLCByb2xlcyBhbmQgbG9naW4gPT09PT0gKi8KKGZ1bmN0aW9uKCl7CmNvbnN0ICQ9KHMscj1kb2N1bWVudCk9PnIucXVlcnlTZWxlY3RvcihzKTsK',
'Y29uc3QgZXNjPXY9PlN0cmluZyh2Pz8nJykucmVwbGFjZSgvWyY8PiInXS9nLGM9Pih7JyYnOicmYW1wOycsJzwnOicmbHQ7JywnPic6JyZndDsnLCciJzon',
'JnF1b3Q7JywiJyI6JyYjMzk7J31bY10pKTsKY29uc3QgUk9MRT17YWRtaW46J9mF2K/ZitixJyxrZWVwZXI6J9ij2YXZitmGINmF2K7YstmGJyxlbGVjdHJp',
'Y2FsOifZhdiz2KrZhNmFINmD2YfYsdio2KfYoScsdmlld2VyOifZhdi02KfZh9iv2Kkg2YHZgti3J307CmNvbnN0IFZJRVdfUEc9WydkYXNoJywnaXRlbXMn',
'LCdzdG9jaycsJ2JhbCcsJ2xvZycsJ3JlcCcsJ3RjYXQnLCdsYWJlbHMnLCdwcmludCddOwpsZXQgbWU9d2luZG93LldQQXBpLnVzZXIoKSxnYXRlRWw9bnVs',
'bCxzdGFydGVkPWZhbHNlOwpmdW5jdGlvbiBvdmVybGF5KGh0bWwpe2lmKCFnYXRlRWwpe2dhdGVFbD1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdkaXYnKTtn',
'YXRlRWwuY2xhc3NOYW1lPSdiYnUtZ2F0ZSc7ZG9jdW1lbnQuYm9keS5hcHBlbmRDaGlsZChnYXRlRWwpfWdhdGVFbC5pbm5lckhUTUw9JzxkaXYgY2xhc3M9',
'ImJidS1ib3giPicraHRtbCsnPC9kaXY+JztyZXR1cm4gZ2F0ZUVsfQpmdW5jdGlvbiBzaG93Q29uZmlnKGVycm9yKXsKICBjb25zdCBlbD1vdmVybGF5KCc8',
'aDIgc3R5bGU9Im1hcmdpbjowIj7Ysdio2LcgV2FyZWhvdXNlIFBybyDYqNin2YTYtNmK2Ko8L2gyPjxwIGNsYXNzPSJtdXQiPtij2K/YrtmEINix2KfYqNi3',
'IEdvb2dsZSBBcHBzIFNjcmlwdCDYp9mE2YXZhti02YjYsSDZg9mAIFdlYiBBcHAg2YjZitmG2KrZh9mKINio2YAgPGJkaT4vZXhlYzwvYmRpPi4g2YTYpyDZ',
'itmI2KzYryDZhdmB2KrYp9itINmF2LTYqtix2YMuPC9wPjxmb3JtIGlkPSJ3cENvbmZpZyI+PGxhYmVsPtix2KfYqNi3IFdlYiBBcHA8aW5wdXQgbmFtZT0i',
'dXJsIiB0eXBlPSJ1cmwiIHJlcXVpcmVkIHBsYWNlaG9sZGVyPSJodHRwczovL3NjcmlwdC5nb29nbGUuY29tL21hY3Jvcy9zLy4uLi9leGVjIiB2YWx1ZT0i',
'Jytlc2MoV1BBcGkudXJsKCkpKyciIHN0eWxlPSJkaXJlY3Rpb246bHRyIj48L2xhYmVsPjxkaXYgaWQ9IndwRXJyIiBzdHlsZT0iY29sb3I6dmFyKC0tYmFk',
'KTttaW4taGVpZ2h0OjEuNGVtIj4nK2VzYyhlcnJvcnx8JycpKyc8L2Rpdj48YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7YrdmB2Lgg2YjYp9mE2KrYrdmC2YI8',
'L2J1dHRvbj48L2Zvcm0+Jyk7CiAgZWwucXVlcnlTZWxlY3RvcignI3dwQ29uZmlnJykub25zdWJtaXQ9YXN5bmMgZT0+e2UucHJldmVudERlZmF1bHQoKTtj',
'b25zdCB1cmw9ZS50YXJnZXQudXJsLnZhbHVlLnRyaW0oKSxlcnI9ZWwucXVlcnlTZWxlY3RvcignI3dwRXJyJyk7aWYoIS9eaHR0cHM6XC9cL3NjcmlwdFwu',
'Z29vZ2xlXC5jb21cL21hY3Jvc1wvc1wvW14vXStcL2V4ZWMkLy50ZXN0KHVybCkpe2Vyci50ZXh0Q29udGVudD0n2KfZhNix2KfYqNi3INi62YrYsSDYtdit',
'2YrYrS4g2KfYs9iq2K7Yr9mFINix2KfYqNi3IFdlYiBBcHAg2KfZhNmF2YbYqtmH2Yog2KjZgCAvZXhlYyc7cmV0dXJufVdQQXBpLmNvbmZpZ3VyZSh1cmwp',
'O2Vyci50ZXh0Q29udGVudD0n2KzYp9ix2Yog2KfZhNiq2K3ZgtmCINmF2YYg2KfZhNin2KrYtdin2YTigKYnO2F3YWl0IHN0YXJ0KHRydWUpfTsKfQpmdW5j',
'dGlvbiBzaG93U2V0dXAoZGF0YSl7CiAgY29uc3QgZWw9b3ZlcmxheSgnPGgyIHN0eWxlPSJtYXJnaW46MCI+2KXYudiv2KfYryDYp9mE2YXYr9mK2LEg2KfZ',
'hNij2YjZhCDZhdi32YTZiNioPC9oMj48cD7ZhNmFINmK2KrZhSDYpdmG2LTYp9ihINit2LPYp9ioINin2YTZhdiv2YrYsSDYp9mE2LHYptmK2LPZiiDYqNi5',
'2K8uINmF2YYgR29vZ2xlIFNoZWV0INin2YHYqtitINmC2KfYptmF2KkgPGI+V2FyZWhvdXNlIFBybzwvYj4g2KvZhSDYp9iu2KrYsSA8Yj7YpdmG2LTYp9ih',
'INin2YTZhdiv2YrYsSDYp9mE2KPZiNmEICjZhdix2Kkg2YjYp9it2K/YqSk8L2I+LiDYqNi52K8g2KXZhti02KfYoSDYp9mE2K3Ys9in2Kgg2KfYsdis2Lkg',
'2YfZhtinINmI2LPYrNmR2YQg2KfZhNiv2K7ZiNmELjwvcD48cCBjbGFzcz0ibXV0Ij7ZhNmIINin2YTZgtin2KbZhdipINi62YrYsSDYuNin2YfYsdip2Iwg',
'2KPYudivINiq2K3ZhdmK2YQg2YXZhNmBIEdvb2dsZSBTaGVldCDYo9mIINin2YHYqtitINmF2K3YsdixIEFwcHMgU2NyaXB0INmI2LTYutmR2YQg2KXYrNix',
'2KfYoSDYp9mE2KXYudiv2KfYryDYp9mE2YXYrti12LUg2YXZhiDZgtin2KbZhdipINin2YTYqNix2YbYp9mF2KwuPC9wPjxkaXYgY2xhc3M9InJvdyI+PGJ1',
'dHRvbiBjbGFzcz0iYnRuIHByaSIgaWQ9IndwUmV0cnkiPtil2LnYp9iv2Kkg2KfZhNiq2K3ZgtmCPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBpZD0i',
'd3BVcmwiPtiq2LrZitmK2LEg2LHYp9io2Lcg2KfZhNix2KjYtzwvYnV0dG9uPjwvZGl2PicpOwogIGVsLnF1ZXJ5U2VsZWN0b3IoJyN3cFJldHJ5Jykub25j',
'bGljaz0oKT0+c3RhcnQodHJ1ZSk7ZWwucXVlcnlTZWxlY3RvcignI3dwVXJsJykub25jbGljaz0oKT0+c2hvd0NvbmZpZygnJyk7Cn0KZnVuY3Rpb24gc2hv',
'd0xvZ2luKGVycm9yKXsKICBjb25zdCBlbD1vdmVybGF5KCc8aDIgc3R5bGU9Im1hcmdpbjowIj7Yqtiz2KzZitmEINin2YTYr9iu2YjZhDwvaDI+PHAgY2xh',
'c3M9Im11dCI+2KfYs9iq2K7Yr9mFINin2LPZhSDYp9mE2YXYs9iq2K7Yr9mFINmI2KfZhNix2YLZhSDYp9mE2LPYsdmKINin2YTYsNmKINij2YbYtNij2Ycg',
'2YXYr9mK2LEg2KfZhNmG2LjYp9mFLjwvcD48Zm9ybSBpZD0id3BMb2dpbiIgY2xhc3M9ImZvcm0iPjxsYWJlbD7Yp9iz2YUg2KfZhNmF2LPYqtiu2K/ZhTxp',
'bnB1dCBuYW1lPSJ1aWQiIGF1dG9jb21wbGV0ZT0idXNlcm5hbWUiIHJlcXVpcmVkIG1heGxlbmd0aD0iMzAiIHN0eWxlPSJkaXJlY3Rpb246bHRyIj48L2xh',
'YmVsPjxsYWJlbD7Yp9mE2LHZgtmFINin2YTYs9ix2Yo8aW5wdXQgbmFtZT0icGluIiB0eXBlPSJwYXNzd29yZCIgaW5wdXRtb2RlPSJudW1lcmljIiBhdXRv',
'Y29tcGxldGU9ImN1cnJlbnQtcGFzc3dvcmQiIHJlcXVpcmVkIG1pbmxlbmd0aD0iNiIgbWF4bGVuZ3RoPSIxMiI+PC9sYWJlbD48bGFiZWwgY2xhc3M9ImNo',
'ayIgc3R5bGU9ImRpc3BsYXk6ZmxleDtnYXA6OHB4O2FsaWduLWl0ZW1zOmNlbnRlciI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBuYW1lPSJyZW1lbWJlciIg',
'c3R5bGU9IndpZHRoOmF1dG8iPiDYqtiw2YPYsdmG2Yog2LnZhNmJINmH2LDYpyDYp9mE2KzZh9in2LI8L2xhYmVsPjxkaXYgaWQ9IndwRXJyIiBzdHlsZT0i',
'Y29sb3I6dmFyKC0tYmFkKTtmb250LXdlaWdodDo3MDA7bWluLWhlaWdodDoxLjRlbSI+Jytlc2MoZXJyb3J8fCcnKSsnPC9kaXY+PGJ1dHRvbiBjbGFzcz0i',
'YnRuIHByaSI+2K/YrtmI2YQ8L2J1dHRvbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgaWQ9IndwQ2hhbmdlVXJsIj7Yqti62YrZitixINix',
'2KfYqNi3INin2YTYsdio2Lc8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgY29uc3QgZm9ybT1lbC5xdWVyeVNlbGVjdG9yKCcjd3BMb2dpbicpO2Zvcm0udWlkLmZv',
'Y3VzKCk7Zm9ybS5vbnN1Ym1pdD1hc3luYyBlPT57ZS5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IGVycj1lbC5xdWVyeVNlbGVjdG9yKCcjd3BFcnInKSxidG49',
'Zm9ybS5xdWVyeVNlbGVjdG9yKCdidXR0b25bdHlwZT0ic3VibWl0Il0sYnV0dG9uOm5vdChbdHlwZV0pJyk7ZXJyLnRleHRDb250ZW50PScnO2J0bi5kaXNh',
'YmxlZD10cnVlO3RyeXtjb25zdCByZXN1bHQ9YXdhaXQgV1BBcGkubG9naW4oZm9ybS51aWQudmFsdWUudHJpbSgpLGZvcm0ucGluLnZhbHVlLGZvcm0ucmVt',
'ZW1iZXIuY2hlY2tlZCk7bWU9cmVzdWx0LnVzZXI7YXdhaXQgV1BBcGkuY2FsbCgnZ2V0RGF0YScsW10pO2dhdGVFbD8ucmVtb3ZlKCk7Z2F0ZUVsPW51bGw7',
'V1BBcGkucmVzb2x2ZSgpO2RvY3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAtbG9naW4nKSl9Y2F0Y2goeCl7ZXJyLnRleHRDb250ZW50PVN0',
'cmluZyh4Py5tZXNzYWdlfHx4KTtidG4uZGlzYWJsZWQ9ZmFsc2V9fTsKICBlbC5xdWVyeVNlbGVjdG9yKCcjd3BDaGFuZ2VVcmwnKS5vbmNsaWNrPSgpPT5z',
'aG93Q29uZmlnKCcnKTsKfQphc3luYyBmdW5jdGlvbiBzdGFydChyZXRyeSl7CiAgaWYoc3RhcnRlZCYmIXJldHJ5KXJldHVybjtzdGFydGVkPXRydWU7CiAg',
'aWYoIVdQQXBpLnVybCgpKXtzaG93Q29uZmlnKCcnKTtyZXR1cm59CiAgdHJ5ewogICAgY29uc3QgaW5mbz1hd2FpdCBXUEFwaS5ib290c3RyYXAoKTsKICAg',
'IGlmKGluZm8ubmVlZHNTZXR1cCl7c2hvd1NldHVwKGluZm8pO3JldHVybn0KICAgIGlmKFdQQXBpLmF1dGhlbnRpY2F0ZWQoKSl7CiAgICAgIHRyeXthd2Fp',
'dCBXUEFwaS5jYWxsKCdnZXREYXRhJyxbXSk7bWU9V1BBcGkudXNlcigpO2dhdGVFbD8ucmVtb3ZlKCk7Z2F0ZUVsPW51bGw7V1BBcGkucmVzb2x2ZSgpO3Jl',
'dHVybn0KICAgICAgY2F0Y2goZSl7V1BBcGkuY2xlYXJBdXRoKCl9CiAgICB9CiAgICBzaG93TG9naW4oJycpOwogIH1jYXRjaChlKXtzaG93Q29uZmlnKGU/',
'Lm1lc3NhZ2V8fCfYqti52LDYsSDYp9mE2KfYqti12KfZhCcpfQp9CmZ1bmN0aW9uIHJlZnJlc2hVc2VycygpewogIGNvbnN0IGxpc3Q9JCgnI3dwVXNlckxp',
'c3QnKTtpZighbGlzdHx8IW1lfHxtZS5yb2xlIT09J2FkbWluJylyZXR1cm47CiAgV1BBcGkuY2FsbCgnbGlzdFVzZXJzJyxbXSkudGhlbih1c2Vycz0+ewog',
'ICAgY29uc3QgdGFyZ2V0PSQoJyN3cFVzZXJMaXN0Jyk7aWYoIXRhcmdldClyZXR1cm47CiAgICB0YXJnZXQuaW5uZXJIVE1MPSh1c2Vyc3x8W10pLm1hcCh1',
'PT4nPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ianVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW47Ym9yZGVyLWJvdHRvbToxcHggc29saWQgdmFyKC0tbGlu',
'ZSk7cGFkZGluZzo4cHggMCI+PGRpdj48Yj4nK2VzYyh1Lm5hbWUpKyc8L2I+PGRpdiBjbGFzcz0ibXV0Ij4nK2VzYyh1LnVpZCkrJyDCtyAnK2VzYyhST0xF',
'W3Uucm9sZV18fHUucm9sZSkrJyDCtyAnKyh1LmFjdGl2ZT8n2YbYtNi3Jzon2YXZiNmC2YjZgScpKyh1LnJlY3ZOYW1lPycgwrcgJytlc2ModS5yZWN2TmFt',
'ZSk6JycpKyc8L2Rpdj48L2Rpdj48ZGl2IGNsYXNzPSJyb3ciPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLXdwLXJlc2V0PSInK2Vz',
'Yyh1LnVpZCkrJyI+2KrYutmK2YrYsSBQSU48L2J1dHRvbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS13cC1hY3RpdmU9IicrZXNj',
'KHUudWlkKSsnIiBkYXRhLWFjdGl2ZT0iJysodS5hY3RpdmU/JzAnOicxJykrJyI+JysodS5hY3RpdmU/J9il2YrZgtin2YEnOifYqtmB2LnZitmEJykrJzwv',
'YnV0dG9uPjwvZGl2PjwvZGl2PicpLmpvaW4oJycpfHwnPHAgY2xhc3M9Im11dCI+2YTYpyDZitmI2KzYryDZhdiz2KrYrtiv2YXZiNmGLjwvcD4nOwogIH0p',
'LmNhdGNoKGU9Pntjb25zdCB0YXJnZXQ9JCgnI3dwVXNlckxpc3QnKTtpZih0YXJnZXQpdGFyZ2V0LnRleHRDb250ZW50PSfYqti52LDYsSDYqtit2YXZitmE',
'INin2YTZhdiz2KrYrtiv2YXZitmGOiAnK2UubWVzc2FnZX0pOwp9CmNvbnN0IEI9ewogIGxvYWQoKXttZT1XUEFwaS51c2VyKCl8fG1lfSwKICBjYW4oYSl7',
'Y29uc3Qgcj0obWV8fFdQQXBpLnVzZXIoKSk/LnJvbGU7aWYoYT09PSdhZG1pbicpcmV0dXJuIHI9PT0nYWRtaW4nO3JldHVybiByPT09J2FkbWluJ3x8cj09',
'PSdrZWVwZXInfSwKICBwYWdlKGspe2NvbnN0IHI9KG1lfHxXUEFwaS51c2VyKCkpPy5yb2xlO2lmKHI9PT0nYWRtaW4nKXJldHVybiB0cnVlO2lmKHI9PT0n',
'a2VlcGVyJylyZXR1cm4gayE9PSdzZXR0aW5ncyc7cmV0dXJuIFZJRVdfUEcuaW5jbHVkZXMoayl9LAogIHBhZ2VzKGwpe3JldHVybiBsLmZpbHRlcihwPT5C',
'LnBhZ2UocFswXSkpfSwKICB1c2VyKCl7cmV0dXJuIG1lfHxXUEFwaS51c2VyKCl9LAogIHNlbGZQaW4oKXtyZXR1cm4gZmFsc2V9LAogIG5hdkh0bWwoKXtj',
'b25zdCB1PUIudXNlcigpO3JldHVybiB1Pyc8YnV0dG9uIGRhdGEtbWU9IjEiPjxzdmcgdmlld0JveD0iMCAwIDI0IDI0Ij48Y2lyY2xlIGN4PSIxMiIgY3k9',
'IjgiIHI9IjQiLz48cGF0aCBkPSJNNCAyMWMwLTQgNC02IDgtNnM4IDIgOCA2Ii8+PC9zdmc+Jytlc2ModS5uYW1lKSsnIMK3ICcrZXNjKFJPTEVbdS5yb2xl',
'XXx8dS5yb2xlKSsnPC9idXR0b24+JzonJ30sCiAgaHRtbCgpe2lmKCFCLmNhbignYWRtaW4nKSlyZXR1cm4gJyc7c2V0VGltZW91dChyZWZyZXNoVXNlcnMs',
'MCk7cmV0dXJuICc8ZGl2IGNsYXNzPSJjYXJkIiBpZD0id3BVc2VycyIgc3R5bGU9Im1heC13aWR0aDo4NjBweDttYXJnaW4tYm90dG9tOjE0cHgiPjxoMj7Y',
'p9mE2YXYs9iq2K7Yr9mF2YjZhiDZiNin2YTYtdmE2KfYrdmK2KfYqjwvaDI+PHAgY2xhc3M9Im11dCI+2KXZhti02KfYoSDYp9mE2K3Ys9in2KjYp9iqINmI',
'2KXZitmC2KfZgdmH2Kcg2YjYpdi52KfYr9ipINiq2LnZitmK2YYgUElOLiDZhdiz2KrZhNmFINin2YTZg9mH2LHYqNin2KEg2YrYrdiq2KfYrCDYp9iz2YUg',
'2KfYs9iq2YTYp9mFINmF2LfYp9io2YLZi9inINmE2YTYp9iz2YUg2KfZhNmF2LPYrNmEINmB2Yog2KfZhNit2LHZg9ipLjwvcD48Zm9ybSBpZD0id3BVc2Vy',
'Rm9ybSIgY2xhc3M9ImZvcm0iPjxsYWJlbD7Yp9iz2YUg2KfZhNmF2LPYqtiu2K/ZhTxpbnB1dCBuYW1lPSJ1aWQiIHJlcXVpcmVkIG1pbmxlbmd0aD0iMyIg',
'bWF4bGVuZ3RoPSIzMCIgcGF0dGVybj0iW0EtWmEtejAtOS5fLV0rIiBzdHlsZT0iZGlyZWN0aW9uOmx0ciI+PC9sYWJlbD48bGFiZWw+2KfZhNin2LPZhSDY',
'p9mE2LjYp9mH2LE8aW5wdXQgbmFtZT0ibmFtZSIgcmVxdWlyZWQgbWF4bGVuZ3RoPSI2MCI+PC9sYWJlbD48bGFiZWw+2KfZhNi12YTYp9it2YrYqTxzZWxl',
'Y3QgbmFtZT0icm9sZSI+PG9wdGlvbiB2YWx1ZT0ia2VlcGVyIj7Yo9mF2YrZhiDZhdiu2LLZhjwvb3B0aW9uPjxvcHRpb24gdmFsdWU9ImVsZWN0cmljYWwi',
'PtmF2LPYqtmE2YUg2YPZh9ix2KjYp9ihPC9vcHRpb24+PG9wdGlvbiB2YWx1ZT0idmlld2VyIj7Zhdi02KfZh9iv2Kkg2YHZgti3PC9vcHRpb24+PG9wdGlv',
'biB2YWx1ZT0iYWRtaW4iPtmF2K/ZitixPC9vcHRpb24+PC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+2KfYs9mFINin2YTYp9iz2KrZhNin2YUgKNmE2YTZg9mH',
'2LHYqNin2KEpPGlucHV0IG5hbWU9InJlY3ZOYW1lIiBtYXhsZW5ndGg9IjgwIj48L2xhYmVsPjxsYWJlbD5QSU4g2YXZhiA2INil2YTZiSAxMiDYsdmC2YXZ',
'i9inPGlucHV0IG5hbWU9InBpbiIgdHlwZT0icGFzc3dvcmQiIGlucHV0bW9kZT0ibnVtZXJpYyIgbWlubGVuZ3RoPSI2IiBtYXhsZW5ndGg9IjEyIiBwbGFj',
'ZWhvbGRlcj0i2YXYt9mE2YjYqCDZhNmE2YXYs9iq2K7Yr9mFINin2YTYrNiv2YrYryDZgdmC2LciPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+',
'2K3Zgdi4INin2YTZhdiz2KrYrtiv2YU8L2J1dHRvbj48L2Zvcm0+PGRpdiBpZD0id3BVc2VyRXJyIiBjbGFzcz0ibXV0Ij48L2Rpdj48ZGl2IGlkPSJ3cFVz',
'ZXJMaXN0IiBzdHlsZT0ibWFyZ2luLXRvcDoxMnB4Ij7YrNin2LHZiiDYqtit2YXZitmEINin2YTZhdiz2KrYrtiv2YXZitmG4oCmPC9kaXY+PC9kaXY+J30s',
'CiAgbWUoKXsKICAgIGNvbnN0IHU9Qi51c2VyKCk7aWYoIXUpcmV0dXJuOwogICAgY29uc3Qgb2xkPXByb21wdCgn2KPYr9iu2YQgUElOINin2YTYrdin2YTZ',
'iiDZhNiq2LrZitmK2LHZhycpO2lmKG9sZD09PW51bGwpcmV0dXJuOwogICAgY29uc3QgbmV4dD1wcm9tcHQoJ9ij2K/YrtmEIFBJTiDYp9mE2KzYr9mK2K8g',
'KDYg2KXZhNmJIDEyINix2YLZhdmL2KcpJyk7aWYobmV4dD09PW51bGwpcmV0dXJuOwogICAgV1BBcGkuY2FsbCgnY2hhbmdlT3duUGluJyxbb2xkLG5leHRd',
'KS50aGVuKCgpPT57YWxlcnQoJ9iq2YUg2KrYutmK2YrYsSBQSU4uINiz2KzZkdmEINin2YTYr9iu2YjZhCDZhdix2Kkg2KPYrtix2YkuJyk7V1BBcGkuY2xl',
'YXJBdXRoKCk7bG9jYXRpb24ucmVsb2FkKCl9KS5jYXRjaChlPT5hbGVydChlLm1lc3NhZ2UpKTsKICB9Cn07CndpbmRvdy5CQlU9QjsKZG9jdW1lbnQuYWRk',
'RXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBlPT57CiAgaWYoZS50YXJnZXQuaWQhPT0nd3BVc2VyRm9ybScpcmV0dXJuO2UucHJldmVudERlZmF1bHQo',
'KTsKICBjb25zdCBmb3JtPWUudGFyZ2V0LHY9T2JqZWN0LmZyb21FbnRyaWVzKG5ldyBGb3JtRGF0YShmb3JtKSksbXNnPSQoJyN3cFVzZXJFcnInKTsKICBt',
'c2cudGV4dENvbnRlbnQ9J9is2KfYsdmKINin2YTYrdmB2LjigKYnOwogIHRyeXthd2FpdCBXUEFwaS5jYWxsKCdzYXZlVXNlcicsW3t1aWQ6di51aWQudHJp',
'bSgpLG5hbWU6di5uYW1lLnRyaW0oKSxyb2xlOnYucm9sZSxyZWN2TmFtZTp2LnJlY3ZOYW1lLnRyaW0oKSxwaW46di5waW59XSk7bXNnLnRleHRDb250ZW50',
'PSfYqtmFINit2YHYuCDYp9mE2YXYs9iq2K7Yr9mFJztmb3JtLnJlc2V0KCk7cmVmcmVzaFVzZXJzKCl9CiAgY2F0Y2goeCl7bXNnLnRleHRDb250ZW50PXg/',
'Lm1lc3NhZ2V8fCfYqti52LDYsSDYrdmB2Lgg2KfZhNmF2LPYqtiu2K/ZhSd9Cn0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsYXN5bmMg',
'ZT0+ewogIGNvbnN0IGE9ZS50YXJnZXQuY2xvc2VzdCgnW2RhdGEtd3AtYWN0aXZlXScpO2lmKGEpe2EuZGlzYWJsZWQ9dHJ1ZTt0cnl7YXdhaXQgV1BBcGku',
'Y2FsbCgnc2V0VXNlckFjdGl2ZScsW2EuZGF0YXNldC53cEFjdGl2ZSxhLmRhdGFzZXQuYWN0aXZlPT09JzEnXSk7cmVmcmVzaFVzZXJzKCl9Y2F0Y2goeCl7',
'YWxlcnQoeC5tZXNzYWdlKTthLmRpc2FibGVkPWZhbHNlfXJldHVybn0KICBjb25zdCByPWUudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLXdwLXJlc2V0XScpO2lm',
'KHIpe2NvbnN0IHBpbj1wcm9tcHQoJ1BJTiDYp9mE2KzYr9mK2K8gKDYg2KXZhNmJIDEyINix2YLZhdmL2KcpJyk7aWYocGluPT09bnVsbClyZXR1cm47dHJ5',
'e2F3YWl0IFdQQXBpLmNhbGwoJ3Jlc2V0VXNlclBpbicsW3IuZGF0YXNldC53cFJlc2V0LHBpbl0pO2FsZXJ0KCfYqtmFINiq2LrZitmK2LEgUElOINmI2KXY',
'qNi32KfZhCDYp9mE2KzZhNiz2KfYqiDYp9mE2YLYr9mK2YXYqScpO3JlZnJlc2hVc2VycygpfWNhdGNoKHgpe2FsZXJ0KHgubWVzc2FnZSl9cmV0dXJufQp9',
'KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignRE9NQ29udGVudExvYWRlZCcsKCk9PnN0YXJ0KGZhbHNlKSx7b25jZTp0cnVlfSk7CmlmKGRvY3VtZW50',
'LnJlYWR5U3RhdGUhPT0nbG9hZGluZycpc3RhcnQoZmFsc2UpOwp9KSgpOwoKPC9zY3JpcHQ+CjwvYm9keT4KPC9odG1sPgo='
];
