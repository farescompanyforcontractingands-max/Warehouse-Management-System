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
'YS16MC05K1wvPV0rJC8udGVzdChsfHwnJyk/bDonJzsKY29uc3Qgc2V0QnJhbmQ9ZD0+e2JyYW5kPXtjb21wYW55OmQ/LmNvbXBhbnl8fERFRkJSQU5ELmNv',
'bXBhbnksdGl0bGU6ZD8udGl0bGV8fERFRkJSQU5ELnRpdGxlLGxvZ286bG9nb09rKGQ/LmxvZ28pLHByZWZzOnR5cGVvZiBkPy5wcmVmcz09PSdzdHJpbmcn',
'P2QucHJlZnM6JycsdXNlcnM6dHlwZW9mIGQ/LnVzZXJzPT09J3N0cmluZyc/ZC51c2VyczonJ307ZG9jdW1lbnQudGl0bGU9YnJhbmQudGl0bGU7d2luZG93',
'Ll9fcHJlZnM9YnJhbmQucHJlZnM7d2luZG93Ll9fdXNlcnM9YnJhbmQudXNlcnM7d2luZG93LkJCUCYmQkJQLmxvYWQoKTt3aW5kb3cuQkJVJiZCQlUubG9h',
'ZCgpfTsKbGV0IHBhc3REb2NzPVtdLFBBU1Q9W10scGFzdFNoZWV0PVtdOwpsZXQgREVGTUlOPUJBU0UuZGVmbWluPz81LE9QRU49QkFTRS5vcGVuaW5nfHx7',
'fSxleHRyYT17dHg6W10scGFydHM6W10sdG9vbHM6W10sY3VzdDpbXSx0Y2F0OltdfSxJVEVNUz1bXSxCWT17fSxUWD1bXSxTVD17fTsKY29uc3QgdWk9e3E6',
'Jycsc3RhdHVzOicnLHBhZ2U6MCx0eFR5cGU6J0lzc3VlJyx0eEl0ZW06JycsdHhXaDonQUJFU08nLGhpc3RROicnLG1vbnRoOnRvZGF5KCkuc2xpY2UoMCw3',
'KSxyZXBXaDonJyxjd2g6J0FCRVNPJyxjdXI6bnVsbCxkb25lOnt9LHdobzonJyxscTonJyx0cTonJyx5ZWFyOnRvZGF5KCkuc2xpY2UoMCw0KSxwVHlwZTon',
'aW52JyxwUGVyc29uOicnLHBBY3RpdmU6dHJ1ZSxwTW9udGg6dG9kYXkoKS5zbGljZSgwLDcpLHBXaDonJyxwTG9jOicnLGJsaW5kOmZhbHNlfTsKdHJ5e09i',
'amVjdC5hc3NpZ24odWksSlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItdWknKXx8J3t9JykpfWNhdGNoKGUpe30KY29uc3Qga2VlcD0oKT0+',
'e3RyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbSgnYmItdWknLEpTT04uc3RyaW5naWZ5KHtjd2g6dWkuY3doLGRvbmU6dWkuZG9uZSx3aG86dWkud2hvfSkpfWNh',
'dGNoKGUpe319OwoKLyogLS0tLS0tLS0tLSBzdG9jayBydWxlcyAoc2FtZSBhcyB0aGUgd29ya2Jvb2spIC0tLS0tLS0tLS0gKi8KZnVuY3Rpb24gY29tcHV0',
'ZSgpewogIGNvbnN0IG09bmV3IE1hcChiYXNlSXRlbXMubWFwKGk9PltpLmlkLGldKSk7CiAgZm9yKGNvbnN0IHAgb2YgZXh0cmEucGFydHMpe2NvbnN0IGI9',
'bS5nZXQocC5pZCl8fHtvcGVuQTowLG9wZW5COjB9O20uc2V0KHAuaWQsey4uLmIsLi4ucH0pfQogIElURU1TPVsuLi5tLnZhbHVlcygpXTtCWT1PYmplY3Qu',
'ZnJvbUVudHJpZXMoSVRFTVMubWFwKGk9PltpLmlkLGldKSk7CiAgVFg9Wy4uLmJhc2VUeCwuLi5leHRyYS50eF0uc29ydCgoYSxiKT0+U3RyaW5nKGIuZGF0',
'ZSkubG9jYWxlQ29tcGFyZShhLmRhdGUpfHxiLmF0LWEuYXQpOwogIFBBU1Q9Wy4uLnBhc3RTaGVldCwuLi5wYXN0RG9jcy5mbGF0TWFwKGQ9PmQucm93cy5t',
'YXAocj0+KHt3aDpyWzBdLGRhdGU6clsxXSx0eXBlOnJbMl0saXRlbTpyWzNdLHF0eTpyWzRdLHJlZjpyWzVdLGxvYzpyWzZdLHNlcmlhbDpyWzddLGhpc3Q6',
'dHJ1ZSxwYXN0OnRydWV9KSkpXTsKICBTVD17fTsKICBmb3IoY29uc3QgaSBvZiBJVEVNUylmb3IoY29uc3QgdyBvZiBXSClTVFtpLmlkKyd8Jyt3XT17YXY6',
'bnVtKHc9PT0nQUJFU08nP2kub3BlbkE6aS5vcGVuQiksaW5zcDowLHJlcDowLGRhbTowfTsKICBmb3IoY29uc3QgaCBvZiBoaXN0KXtjb25zdCBzPVNUW2gu',
'aXRlbSsnfCcraC53aF07aWYocyYmaC50eXBlPT09J0RhbWFnZWQgUmV0dXJuJylzLmRhbSs9aC5xdHl9CiAgZm9yKGNvbnN0IGsgaW4gT1BFTil7Y29uc3Qg',
'cz1TVFtrXTtpZihzKVtzLmluc3Ascy5yZXAscy5kYW1dPU9QRU5ba119CiAgZm9yKGNvbnN0IHQgb2YgVFgpe2NvbnN0IHM9U1RbdC5pdGVtKyd8Jyt0Lndo',
'XTtpZighcyljb250aW51ZTtjb25zdCBxPW51bSh0LnF0eSk7CiAgICBzLmF2Kz0oVFlQRVNbdC50eXBlXT8uWzFdfHwwKSpxOwogICAgaWYodC50eXBlPT09',
'J1JldHVybiBmb3IgSW5zcGVjdGlvbicpcy5pbnNwKz1xO2lmKHQudHlwZT09PSdSZWxlYXNlIGZyb20gSW5zcGVjdGlvbicpcy5pbnNwLT1xOwogICAgaWYo',
'dC50eXBlPT09J1JldHVybiBmb3IgUmVwYWlyJylzLnJlcCs9cTtpZih0LnR5cGU9PT0nUmV0dXJuIGZyb20gUmVwYWlyJylzLnJlcC09cTsKICAgIGlmKHQu',
'dHlwZT09PSdEYW1hZ2VkIFJldHVybicpcy5kYW0rPXE7aWYodC50eXBlPT09J0RhbWFnZWQgRGlzcG9zYWwnKXMuZGFtLT1xO30KfQpjb25zdCBhdj0oaWQs',
'dyk9Pnc/U1RbaWQrJ3wnK3ddPy5hdnx8MDphdihpZCwnQUJFU08nKSthdihpZCwnQUVTTycpOwpjb25zdCBtaW5PZj1pPT5pLm1pbj09bnVsbHx8aS5taW49',
'PT0nJz9ERUZNSU46bnVtKGkubWluKTsKY29uc3Qgc3RhdHVzPShpLHcpPT57Y29uc3QgcT1hdihpLmlkLHcpO3JldHVybiBxPDA/J05FR0FUSVZFJzpxPT09',
'MD8nWmVybyc6cTw9bWluT2YoaSk/J0xvdyc6J09LJ307CmNvbnN0IFNOQU1FPXtORUdBVElWRTon2KjYp9mE2LPYp9mE2KgnLFplcm86J9ix2LXZitivINi1',
'2YHYsScsTG93OifZhdmG2K7Zgdi2JyxPSzon2YXYqtmI2YHYsSd9LFNDTFM9e05FR0FUSVZFOidsb3cnLFplcm86J2xvdycsTG93Oid3YXJuJyxPSzonb2sn',
'fTsKY29uc3QgcGlsbD1zPT5gPHNwYW4gY2xhc3M9InBpbGwgJHtTQ0xTW3NdfSI+JHtTTkFNRVtzXX08L3NwYW4+YDsKY29uc3QgbW92ZXM9KCk9PlsuLi5U',
'WCwuLi5oaXN0LC4uLlBBU1RdOwpjb25zdCBuZWVkU2lnbj10PT50LnR5cGU9PT0nSXNzdWUnfHx0LnR5cGU9PT0nVHJhbnNmZXIgT3V0JzsKZnVuY3Rpb24g',
'Y2hlY2sodCl7CiAgaWYoIUJZW3QuaXRlbV0pcmV0dXJuICfYsdmC2YUg2LXZhtmBINi62YrYsSDZhdi52LHZiNmBJzsKICBpZighV0guaW5jbHVkZXModC53',
'aCkpcmV0dXJuICfYp9mE2YXYrtiy2YYg2YbYp9mC2LUnOwogIGlmKCh0LnR5cGU9PT0nSXNzdWUnfHx0LnR5cGU9PT0nVHJhbnNmZXIgT3V0JykmJiF0LnJl',
'ZilyZXR1cm4gJ9ix2YLZhSDYp9mE2KXYsNmGINmG2KfZgti1JzsKICBpZighdC5yZWN2KXJldHVybiAn2KfZhNmF2LPYqtmE2YUg2YbYp9mC2LUnO2lmKCF0',
'LmhhbmQpcmV0dXJuICfYp9mE2YXZj9iz2YTZkNmR2YUg2YbYp9mC2LUnOwogIGlmKHQueHJlZil7Y29uc3Qgc3VtPWs9PlRYLmZpbHRlcih4PT54LnhyZWY9',
'PT10LnhyZWYmJnguaXRlbT09PXQuaXRlbSYmeC50eXBlPT09aykucmVkdWNlKChhLHgpPT5hK251bSh4LnF0eSksMCk7aWYoc3VtKCdUcmFuc2ZlciBPdXQn',
'KSE9PXN1bSgnVHJhbnNmZXIgSW4nKSlyZXR1cm4gJ9iq2K3ZiNmK2YQg2LrZitixINmF2KrZiNin2LLZhid9CiAgaWYobmVlZFNpZ24odCkmJighU3RyaW5n',
'KHQud3NpZykuc3RhcnRzV2l0aCgnWWVzJyl8fCFTdHJpbmcodC5lc2lnKS5zdGFydHNXaXRoKCdZZXMnKSkpcmV0dXJuICfYqNin2YbYqti42KfYsSDYp9mE',
'2KrZiNmC2YrYuSc7CiAgcmV0dXJuICcnOwp9CgpmdW5jdGlvbiB0b2FzdCh0KXtjb25zdCBlPSQoJyN0b2FzdCcpO2UudGV4dENvbnRlbnQ9dDtlLmhpZGRl',
'bj1mYWxzZTtjbGVhclRpbWVvdXQodG9hc3QudCk7dG9hc3QudD1zZXRUaW1lb3V0KCgpPT5lLmhpZGRlbj10cnVlLDQwMDApfQovKiAtLS0tLS0tLS0tIHN0',
'b3JhZ2UgLS0tLS0tLS0tLSAqLwpjb25zdCBwZXJzaXN0PSgpPT57dHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1kYXRhJyxKU09OLnN0cmluZ2lmeShl',
'eHRyYSkpO3JldHVybiB0cnVlfWNhdGNoKGUpe3RvYXN0KCfZhdiz2KfYrdipINin2YTZhdiq2LXZgditINmF2YXYqtmE2KbYqdiMINin2YTYqti62YrZitix',
'INmE2YUg2YrZj9it2YHYuCcpO3JldHVybiBmYWxzZX19OwpsZXQgY2hhaW49UHJvbWlzZS5yZXNvbHZlKCk7CmNvbnN0IGNhbGw9KGZuLGFyZ3M9W10pPT5u',
'ZXcgUHJvbWlzZSgob2ssbm8pPT5nb29nbGUuc2NyaXB0LnJ1bi53aXRoU3VjY2Vzc0hhbmRsZXIob2spLndpdGhGYWlsdXJlSGFuZGxlcihubylbZm5dKC4u',
'LmFyZ3MpKTsKZnVuY3Rpb24gYXBwbHkoZCl7c2V0QnJhbmQoZC5icmFuZCk7T1BFTj1kLm9wZW5pbmc7REVGTUlOPWQuZGVmbWluO2Jhc2VJdGVtcz1kLml0',
'ZW1zO2Jhc2VUeD1bXTtPUEVOX0RBVEU9ZC5vcGVuRGF0ZXx8T1BFTl9EQVRFO2hpc3Q9ZC5oaXN0Lm1hcChoPT4oey4uLmhkeChoKSxoaXN0OnRydWV9KSk7',
'cGFzdFNoZWV0PShkLnBhc3R8fFtdKS5tYXAoaD0+KHsuLi5oLGhpc3Q6dHJ1ZSxwYXN0OnRydWV9KSk7QkFTRS5wZW9wbGU9ZC5wZW9wbGU7ZXh0cmE9e3R4',
'OmQudHgscGFydHM6W10sdG9vbHM6ZC50b29scyxjdXN0OmQuY3VzdHx8W10sdGNhdDpkLnRjYXR8fFtdfTtjb21wdXRlKCl9CmNvbnN0IGZhaWw9ZT0+e3Rv',
'YXN0KCfZhNmFINmK2KrZhSDYp9mE2K3Zgdi4INij2Ygg2KfZhNmC2LHYp9ih2Kk6ICcrU3RyaW5nKGU/Lm1lc3NhZ2V8fGUpLnNsaWNlKDAsMTUwKSk7cmV0',
'dXJuIGZhbHNlfTsKZnVuY3Rpb24gc2hlZXRPcChmbixhcmdzKXtjb25zdCByb2xlPXdpbmRvdy5CQlU/QkJVLnVzZXIoKT8ucm9sZTonJztjb25zdCBhbGxv',
'd2VkPWZuPT09J3NhdmVCcmFuZCd8fGZuPT09J3NhdmVJdGVtJ3x8Zm49PT0ndm9pZFR4J3x8Zm49PT0ndm9pZEN1c3QnfHxmbj09PSd2b2lkVGNhdCd8fGZu',
'PT09J3Jlc2V0VXNlclBpbid8fGZuPT09J3NhdmVVc2VyJ3x8Zm49PT0nc2V0VXNlckFjdGl2ZSc/cm9sZT09PSdhZG1pbic6Zm49PT0nc2lnbkVsZWN0cmlj',
'YWwnP3JvbGU9PT0nZWxlY3RyaWNhbCc6Zm49PT0nc2lnbldhcmVob3VzZSd8fGZuPT09J3NpZ25FbGVjdHJpY2FsQnlQaW4nP0JCVS5jYW4oJ3dyaXRlJyk6',
'QkJVLmNhbignd3JpdGUnKTtpZih3aW5kb3cuQkJVJiYhYWxsb3dlZCl7dG9hc3QoJ9i12YTYp9it2YrYqtmDINmE2Kcg2KrYs9mF2K0g2KjYp9mE2KrYudiv',
'2YrZhCcpO3JldHVybiBQcm9taXNlLnJlc29sdmUoZmFsc2UpfWNvbnN0IHA9Y2hhaW4udGhlbigoKT0+Y2FsbChmbixhcmdzKSkudGhlbihkPT57YXBwbHko',
'ZCk7cmV0dXJuIHRydWV9LGZhaWwpO2NoYWluPXAuY2F0Y2goKCk9Pnt9KTtyZXR1cm4gcH0KZnVuY3Rpb24gd3JpdGUoY29sLGlkLGRvYyl7CiAgaWYod2lu',
'ZG93LkJCVSYmIUJCVS5jYW4oJ3dyaXRlJykpe3RvYXN0KCfYtdmE2KfYrdmK2KrZgyDZhNinINiq2LPZhditINio2KfZhNiq2LnYr9mK2YQnKTtyZXR1cm4g',
'UHJvbWlzZS5yZXNvbHZlKGZhbHNlKX0KICBpZihHUyl7aWYoZG9jPT09bnVsbCl7Y29uc3Qgd2h5PXByb21wdCgn2KfZg9iq2Kgg2LPYqNioINin2YTYpdmE',
'2LrYp9ihINin2YTYpdis2KjYp9ix2YonKTtpZighd2h5fHx3aHkudHJpbSgpLmxlbmd0aDwzKXJldHVybiBQcm9taXNlLnJlc29sdmUoZmFsc2UpO2lmKGNv',
'bD09PSd0Y2F0JylyZXR1cm4gc2hlZXRPcCgndm9pZFRjYXQnLFtpZCx3aHldKTtpZihjb2w9PT0nY3VzdCcpcmV0dXJuIHNoZWV0T3AoJ3ZvaWRDdXN0Jyxb',
'aWQsd2h5XSk7aWYoY29sPT09J3R4JylyZXR1cm4gc2hlZXRPcCgndm9pZFR4JyxbaWQsd2h5XSk7cmV0dXJuIFByb21pc2UucmVzb2x2ZShmYWxzZSl9aWYo',
'Y29sPT09J3RjYXQnKXJldHVybiBzaGVldE9wKCdzYXZlVGNhdCcsW1t7Li4uZG9jLGlkfV1dKTtpZihjb2w9PT0nY3VzdCcpcmV0dXJuIHNoZWV0T3AoJ3Nh',
'dmVDdXN0Jyxbey4uLmRvYyxpZH1dKTtpZihjb2w9PT0ndHgnKXJldHVybiBzaGVldE9wKCdzYXZlVHgnLFtbey4uLmRvYyxpZH1dXSk7cmV0dXJuIHNoZWV0',
'T3AoY29sPT09J3BhcnRzJz8nc2F2ZUl0ZW0nOidzYXZlVG9vbCcsW3suLi5kb2MsaWR9XSl9CiAgaWYoIW9ubGluZSl7Y29uc3QgYT1leHRyYVtjb2xdLGs9',
'YS5maW5kSW5kZXgoeD0+eC5pZD09PWlkKTtpZihkb2M9PT1udWxsKXtpZihrPj0wKWEuc3BsaWNlKGssMSl9ZWxzZSBrPDA/YS5wdXNoKHsuLi5kb2MsaWR9',
'KTphW2tdPXsuLi5kb2MsaWR9O2NvbnN0IG9rPXBlcnNpc3QoKTtjb21wdXRlKCk7cmV0dXJuIFByb21pc2UucmVzb2x2ZShvayl9CiAgY29uc3QgcD1jaGFp',
'bi50aGVuKCgpPT57Y29uc3Qgcj1kYi5kb2MoKGNvbD09PSdjdXN0Jz8nY3VzdG9keSc6Y29sKSsnLycraWQpO2lmKGRvYz09PW51bGwpcmV0dXJuIHIuZGVs',
'ZXRlKCk7Y29uc3QgYz17Li4uZG9jfTtkZWxldGUgYy5pZDtyZXR1cm4gci5zZXQoYyl9KS50aGVuKCgpPT57Y29uc3QgYT1leHRyYVtjb2xdLGs9YS5maW5k',
'SW5kZXgoeD0+eC5pZD09PWlkKTtpZihkb2M9PT1udWxsKXtpZihrPj0wKWEuc3BsaWNlKGssMSl9ZWxzZSBrPDA/YS5wdXNoKHsuLi5kb2MsaWR9KTphW2td',
'PXsuLi5kb2MsaWR9O2NvbXB1dGUoKTtyZXR1cm4gdHJ1ZX0sZT0+e3RvYXN0KGUuY29kZT09PSdxdW90YV9leGNlZWRlZCc/J9mC2KfYudiv2Kkg2KfZhNio',
'2YrYp9mG2KfYqiDYp9mF2KrZhNij2KonOifYp9mE2K3Zgdi4INmE2YUg2YrYqtmFLiDYqtij2YPYryDZhdmGINin2YTYp9iq2LXYp9mEINmI2YXZhiDYtdmE',
'2KfYrdmK2Kkg2KfZhNiq2LnYr9mK2YQnKTtyZXR1cm4gZmFsc2V9KTsKICBjaGFpbj1wO3JldHVybiBwOwp9CmNvbnN0IHVpZD1wPT5wK0RhdGUubm93KCku',
'dG9TdHJpbmcoMzYpK01hdGgucmFuZG9tKCkudG9TdHJpbmcoMzYpLnNsaWNlKDIsNik7CmNvbnN0IGZ1bGw9dD0+KHtkYXRlOnRvZGF5KCkseW06KHQuZGF0',
'ZXx8dG9kYXkoKSkuc2xpY2UoMCw3KSxzZXJpYWw6JycsbG9jOicnLHhyZWY6Jycsbm90ZXM6JycsY29uZDonJyxyZWY6JycscmVjdjonJyxoYW5kOicnLHdz',
'aWc6J05vIC0g2YTYpycsZXNpZzonTm8gLSDZhNinJyxieTood2luZG93LkJCVSYmQkJVLnVzZXIoKT8ubmFtZSl8fCcnLC4uLnQsYXQ6RGF0ZS5ub3coKX0p',
'Owpjb25zdCBhZGRUeD10PT53cml0ZSgndHgnLHVpZCgndCcpLGZ1bGwodCkpOwoKZnVuY3Rpb24gcmVmcmVzaCgpe2NvbnN0IHA9Y2hhaW4udGhlbigoKT0+',
'Y2FsbCgnZ2V0RGF0YScpKS50aGVuKGQ9PnthcHBseShkKTtyZWFkeT10cnVlO2NoYW5nZWQoKX0sZmFpbCk7Y2hhaW49cC5jYXRjaCgoKT0+e30pO3JldHVy',
'biBwfQphc3luYyBmdW5jdGlvbiBib290KCl7CiAgaWYoR1Mpe29ubGluZT10cnVlO3JlYWR5PWZhbHNlO3JlbmRlcigpO2lmKHdpbmRvdy5XUEF1dGhSZWFk',
'eSlhd2FpdCB3aW5kb3cuV1BBdXRoUmVhZHk7aWYoIXdpbmRvdy5XUEFwaT8uYXV0aGVudGljYXRlZCgpKXJldHVybjthd2FpdCByZWZyZXNoKCk7c2V0SW50',
'ZXJ2YWwoKCk9PntpZighZG9jdW1lbnQuaGlkZGVuJiYhJCgnI2RsZycpLm9wZW4pcmVmcmVzaCgpfSw2MDAwMCk7cmV0dXJufQogIHRyeXtpZih3aW5kb3cu',
'Y2xhdWRlKXtkYj1hd2FpdCBjbGF1ZGUudXNlKCdkYicpO2RsPWF3YWl0IGNsYXVkZS51c2UoJ2Rvd25sb2FkcycpfX1jYXRjaChlKXt9CiAgaWYoIWRiKXt0',
'cnl7cGFzdERvY3M9SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItcGFzdCcpfHwnW10nKX1jYXRjaChlKXt9dHJ5e3NldEJyYW5kKEpTT04u',
'cGFyc2UobG9jYWxTdG9yYWdlLmdldEl0ZW0oJ2JiLWJyYW5kJykpKX1jYXRjaChlKXt9dHJ5e09iamVjdC5hc3NpZ24oZXh0cmEsSlNPTi5wYXJzZShsb2Nh',
'bFN0b3JhZ2UuZ2V0SXRlbSgnYmItZGF0YScpfHwne30nKSl9Y2F0Y2goZSl7fWNvbXB1dGUoKTtyZWFkeT10cnVlO3JlbmRlcih0cnVlKTtyZXR1cm59CiAg',
'b25saW5lPXRydWU7Y29tcHV0ZSgpO3JlbmRlcigpOwogIGRiLmRvYygnc2V0dGluZ3MvYnJhbmQnKS5vblNuYXBzaG90KGQ9PntzZXRCcmFuZChkLmRhdGEo',
'KSk7Y2hhbmdlZCgpfSwoKT0+e30pOwogIGNvbnN0IGdvdD17fTsKICBjb25zdCBtb250aHM9W107Zm9yKGxldCBkPW5ldyBEYXRlKDIwMjYsMTEsMSk7ZDw9',
'bmV3IERhdGUoKTtkLnNldE1vbnRoKGQuZ2V0TW9udGgoKSsxKSltb250aHMucHVzaChkLmdldEZ1bGxZZWFyKCkrJy0nK1N0cmluZyhkLmdldE1vbnRoKCkr',
'MSkucGFkU3RhcnQoMiwnMCcpKTsKICBpZighbW9udGhzLmxlbmd0aCltb250aHMucHVzaCgnMjAyNi0xMicpOwogIGNvbnN0IG5lZWQ9bW9udGhzLmxlbmd0',
'aCs1LGZhaWw9KCk9PnRvYXN0KCfYqti52LDYsSDZgtix2KfYodipINin2YTYqNmK2KfZhtin2KouINin2YTYo9ix2LXYr9ipINin2YTZhdi52LHZiNi22Kkg',
'2YLYryDZhNinINiq2YPZiNmGINmF2K3Yr9ir2KknKTsKICBjb25zdCBkb25lPWs9Pntnb3Rba109MTtjb21wdXRlKCk7cmVhZHk9T2JqZWN0LmtleXMoZ290',
'KS5sZW5ndGg9PT1uZWVkO2NoYW5nZWQoKX07CiAgZGIuY29sbGVjdGlvbignY3VzdG9keScpLmxpbWl0KDEwMDApLm9uU25hcHNob3QocT0+e2V4dHJhLmN1',
'c3Q9cS5kb2NzLm1hcChkPT4oey4uLmQuZGF0YSgpLGlkOmQuaWR9KSk7ZG9uZSgnY3VzdG9keScpfSxmYWlsKTsKICBkYi5jb2xsZWN0aW9uKCdwYXN0Jyku',
'bGltaXQoMzAwKS5vblNuYXBzaG90KHE9PntwYXN0RG9jcz1xLmRvY3MubWFwKGQ9Pih7Li4uZC5kYXRhKCksaWQ6ZC5pZH0pKTtkb25lKCdwYXN0Jyl9LGZh',
'aWwpOwogIGZvcihjb25zdCBjb2wgb2YgWydwYXJ0cycsJ3Rvb2xzJywndGNhdCddKWRiLmNvbGxlY3Rpb24oY29sKS5saW1pdCgxMDAwKS5vblNuYXBzaG90',
'KHE9PntleHRyYVtjb2xdPXEuZG9jcy5tYXAoZD0+KHsuLi5kLmRhdGEoKSxpZDpkLmlkfSkpO2RvbmUoY29sKX0sZmFpbCk7CiAgZm9yKGNvbnN0IHltIG9m',
'IG1vbnRocylkYi5jb2xsZWN0aW9uKCd0eCcpLndoZXJlKCd5bScsJz09Jyx5bSkubGltaXQoMTAwMCkub25TbmFwc2hvdChxPT57ZXh0cmEudHg9ZXh0cmEu',
'dHguZmlsdGVyKHQ9PnQueW0hPT15bSkuY29uY2F0KHEuZG9jcy5tYXAoZD0+KHsuLi5kLmRhdGEoKSxpZDpkLmlkfSkpKTtpZihxLnNpemU+PTEwMDApdG9h',
'c3QoJ9iq2KzYp9mI2LLYqiAxMDAwINit2LHZg9ipINmB2Yog2LTZh9ixICcreW0rJ9iMINin2YTYo9ix2LXYr9ipINmC2K8g2KrZg9mI2YYg2YbYp9mC2LXY',
'qScpO2RvbmUoeW0pfSxmYWlsKTsKICBzZXRUaW1lb3V0KCgpPT57aWYoIXJlYWR5KXRvYXN0KCfZhNmFINmG2LXZhCDZhNmC2KfYudiv2Kkg2KfZhNio2YrY',
'p9mG2KfYqiDYqNi52K8nKX0sMTAwMDApOwp9CmZ1bmN0aW9uIGNoYW5nZWQoKXsKICBpZighcmVhZHkpcmV0dXJuO2NvbnN0IGE9ZG9jdW1lbnQuYWN0aXZl',
'RWxlbWVudDsKICBpZigkKCcjdmlldycpLmNvbnRhaW5zKGEpJiYvSU5QVVR8U0VMRUNUfFRFWFRBUkVBLy50ZXN0KGEudGFnTmFtZSkpe2EuYWRkRXZlbnRM',
'aXN0ZW5lcignYmx1cicsKCk9PnNldFRpbWVvdXQoY2hhbmdlZCwyMDApLHtvbmNlOnRydWV9KTtyZXR1cm59CiAgaWYoZGlydHkmJlsnbW92ZScsJ3Rvb2xz',
'JywnY291bnQnLCdzZXR0aW5ncyddLmluY2x1ZGVzKHZpZXcpKXtpZih2aWV3PT09J21vdmUnKWhpbnQoKTtyZXR1cm59CiAgcmVuZGVyKGZpcnN0KTtmaXJz',
'dD1mYWxzZTsKfQoKLyogLS0tLS0tLS0tLSBuYXZpZ2F0aW9uIC0tLS0tLS0tLS0gKi8KY29uc3QgSUNPTj17dGNhdDonTTQgNGg2djZINHpNMTQgNGg2djZo',
'LTZ6TTQgMTRoNnY2SDR6TTE0IDE0aDJ2MmgtMnpNMTggMThoMnYyaC0yek0xNCAxOGgydjJoLTJ6TTE4IDE0aDJ2MmgtMnonLGN1c3Q6J005IDNoNmwxIDJo',
'M3YxNkg1VjVoM3pNOCAxMWg4TTggMTVoOCcscHJpbnQ6J003IDhWM2gxMHY1TTcgMTdINHYtN2gxNnY3aC0zTTcgMTRoMTB2N0g3eicsc2V0dGluZ3M6J000',
'IDdoMTBNMTggN2gyTTQgMTdoMk0xMCAxN2gxME0xNCA1djRNOCAxNXY0JyxkYXNoOidNNCAxM2g2VjRINHpNMTQgMjBoNnYtOWgtNnpNNCAyMGg2di00SDR6',
'TTE0IDhoNlY0aC02eicsaXRlbXM6J00zIDhsOS01IDkgNXY4bC05IDUtOS01ek0zIDhsOSA1IDktNU0xMiAxM3Y4Jyxjb3VudDonTTQgOFY0aDRNMTYgNGg0',
'djRNMjAgMTZ2NGgtNE04IDIwSDR2LTRNNyAxMmgxMCcsbW92ZTonTTcgN2gxM00xNiAzbDQgNC00IDRNMTcgMTdINE04IDEzbC00IDQgNCA0JyxsYWJlbHM6',
'J000IDRoNnY2SDR6TTE0IDRoNnY2aC02ek00IDE0aDZ2Nkg0ek0xNCAxNGgydjJoLTJ6TTE4IDE4aDJ2MmgtMnonLGxvZzonTTggNmgxMk04IDEyaDEyTTgg',
'MThoMTJNNCA2aC4wMU00IDEyaC4wMU00IDE4aC4wMScscmVwOidNNCAyMFY0TTQgMjBoMTZNOCAxNnYtNU0xMyAxNlY3TTE4IDE2di04JyxzdG9jazonTTEy',
'IDNsOCAzdjZjMCA1LTQgOC04IDktNC0xLTgtNC04LTlWNnonLHRvb2xzOidNMTQgNmE0IDQgMCAwIDAtNSA1bC01IDUgNCA0IDUtNWE0IDQgMCAwIDAgNS01',
'bC0zIDMtMy0zeid9Owpjb25zdCBQQUdFUz1bWydkYXNoJywn2YTZiNit2Kkg2KfZhNiq2K3Zg9mFJ10sWydpdGVtcycsJ9in2YTYo9i12YbYp9mBJ10sWydt',
'b3ZlJywn2K3YsdmD2Kkg2KzYr9mK2K/YqSddLFsnY291bnQnLCfZhdiz2K0g2YjYrNix2K8gUVInXSxbJ3N0b2NrJywn2K3Yp9mE2Kkg2KfZhNmF2K7YstmI',
'2YYnXSxbJ2JhbCcsJ9in2YTYo9ix2LXYr9ipJ10sWydsb2cnLCfYp9mE2LPYrNmEJ10sWydyZXAnLCfYqtmC2LHZitixINin2YTYp9iz2KrZh9mE2KfZgydd',
'LFsndG9vbHMnLCfYudmH2K/YqSDYp9mE2KPYr9mI2KfYqiddLFsndGNhdCcsJ9is2LHYryDYp9mE2LnYr9ipJ10sWydjdXN0Jywn2LPZhtiv2KfYqiDYp9mE',
'2LnZh9iv2KknXSxbJ2xhYmVscycsJ9mF2YTYtdmC2KfYqiBRUiddLFsncHJpbnQnLCfYt9io2KfYudipINmIV29yZCddLFsnc2V0dGluZ3MnLCfYp9mE2KXY',
'udiv2KfYr9in2KonXV07CmZ1bmN0aW9uIHJlbmRlcihhbmltYXRlKXsKICAkKCcjbmF2JykuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJsb2dvIj4ke2JyYW5k',
'LmxvZ28/YDxpbWcgc3JjPSIke2JyYW5kLmxvZ299IiBhbHQ9IiI+YDpgPGk+JHtlc2MoYnJhbmQudGl0bGUudHJpbSgpWzBdfHwn2YUnKX08L2k+YH08c3Bh',
'bj4ke2VzYyhicmFuZC50aXRsZSl9PC9zcGFuPjwvZGl2PmArKHdpbmRvdy5CQlA/QkJQLnBhZ2VzKFBBR0VTKTpQQUdFUykubWFwKChbayx0XSk9PmA8YnV0',
'dG9uIGRhdGEtZ289IiR7a30iICR7az09PXZpZXc/J2FyaWEtY3VycmVudD0icGFnZSInOicnfT48c3ZnIHZpZXdCb3g9IjAgMCAyNCAyNCI+PHBhdGggZD0i',
'JHtJQ09OW2tdfSIvPjwvc3ZnPiR7dH08L2J1dHRvbj5gKS5qb2luKCcnKStgJHt3aW5kb3cuQkJVP0JCVS5uYXZIdG1sKCk6Jyd9PGJ1dHRvbiBkYXRhLXNr',
'eT0iMSI+PHN2ZyB2aWV3Qm94PSIwIDAgMjQgMjQiPjxjaXJjbGUgY3g9IjEyIiBjeT0iMTIiIHI9IjQiLz48cGF0aCBkPSJNMTIgMnYyTTEyIDIwdjJNNC45',
'IDQuOWwxLjQgMS40TTE3LjcgMTcuN2wxLjQgMS40TTIgMTJoMk0yMCAxMmgyTTQuOSAxOS4xbDEuNC0xLjRNMTcuNyA2LjNsMS40LTEuNCIvPjwvc3ZnPtiu',
'2YTZgdmK2Kkg2KfZhNi02YXYszwvYnV0dG9uPjxidXR0b24gZGF0YS1sYW5nPSIxIj48c3ZnIHZpZXdCb3g9IjAgMCAyNCAyNCI+PHBhdGggZD0iTTEyIDNh',
'OSA5IDAgMSAwIDAgMTggOSA5IDAgMCAwIDAtMThNMyAxMmgxOE0xMiAzYzMgMyAzIDE1IDAgMThNMTIgM2MtMyAzLTMgMTUgMCAxOCIvPjwvc3ZnPiR7QkJM',
'Lmxhbmc9PT0nZW4nPydcdTA2MzlcdTA2MzFcdTA2MjhcdTA2NGEnOidFbmdsaXNoJ308L2J1dHRvbj48ZGl2IGNsYXNzPSJzdGF0dXMiPjxzcGFuIGNsYXNz',
'PSJkb3QiPjwvc3Bhbj4ke0dTPyfZhdiq2LXZhCDYqNin2YTYtNmK2KonOm9ubGluZT8n2YXYqti12YTYjCDYp9mE2K3YsdmD2KfYqiDZhdit2YHZiNi42Kkn',
'OifZhtiz2K7YqSDYudmE2Ykg2YfYsNinINin2YTYrNmH2KfYsid9PC9kaXY+YDsKICBjb25zdCB2PSQoJyN2aWV3Jyk7di5jbGFzc05hbWU9YW5pbWF0ZT8n',
'YW5pbSc6Jyc7CiAgaWYoIXJlYWR5KXt2LmlubmVySFRNTD0nPGRpdiBjbGFzcz0iY2FyZCI+2KzYp9ix2Yog2KrYrdmF2YrZhCDYp9mE2K3YsdmD2KfYquKA',
'pjwvZGl2Pic7cmV0dXJufQogIHYuaW5uZXJIVE1MPWA8aGVhZGVyPjxoMT4ke1BBR0VTLmZpbmQocD0+cFswXT09PXZpZXcpWzFdfTwvaDE+PHNwYW4gY2xh',
'c3M9Im11dCI+JHtlc2MoYnJhbmQuY29tcGFueSl9IMK3ICR7bmV3IERhdGUoKS50b0xvY2FsZURhdGVTdHJpbmcoQkJMLmxhbmc9PT0nZW4nPydlbi1HQic6',
'J2FyLUVHJyx7d2Vla2RheTonbG9uZycsZGF5OidudW1lcmljJyxtb250aDonbG9uZyd9KX08L3NwYW4+PC9oZWFkZXI+YCtWSUVXU1t2aWV3XSgpOwogIEFG',
'VEVSW3ZpZXddPy4oYW5pbWF0ZSk7Cn0KZnVuY3Rpb24gZ28oayl7aWYoayE9PSd0b29scycpdWkudHByZT1udWxsO2lmKHdpbmRvdy5CQlUmJiFCQlUucGFn',
'ZShrKSlrPSdkYXNoJztkaXJ0eT1mYWxzZTtzdG9wQ2FtKCk7dmlldz1rO3VpLmN1cj1udWxsO3VpLnBhZ2U9MDtyZW5kZXIodHJ1ZSk7c2Nyb2xsVG8oMCww',
'KX0KY29uc3QgVklFV1M9e30sQUZURVI9e307CmNvbnN0IHRhYmxlPShoZWFkcyxyb3dzLGVtcHR5KT0+YDxkaXYgY2xhc3M9InNjcm9sbCI+PHRhYmxlPjx0',
'aGVhZD48dHI+JHtoZWFkcy5tYXAoaD0+YDx0aD4ke2h9PC90aD5gKS5qb2luKCcnKX08L3RyPjwvdGhlYWQ+PHRib2R5PiR7cm93c3x8YDx0cj48dGQgY29s',
'c3Bhbj0iJHtoZWFkcy5sZW5ndGh9Ij4ke2VtcHR5fHwn2YTYpyDYqtmI2KzYryDYqNmK2KfZhtin2KonfTwvdGQ+PC90cj5gfTwvdGJvZHk+PC90YWJsZT48',
'L2Rpdj5gOwpjb25zdCB3aFNlbD0oaWQsc2VsLGFsbCk9PmA8c2VsZWN0IGlkPSIke2lkfSIgbmFtZT0iJHtpZH0iPiR7YWxsPyc8b3B0aW9uIHZhbHVlPSIi',
'Ptin2YTZhdiu2LLZhtmK2YY8L29wdGlvbj4nOicnfSR7V0gubWFwKHc9PmA8b3B0aW9uICR7c2VsPT09dz8nc2VsZWN0ZWQnOicnfT4ke3d9PC9vcHRpb24+',
'YCkuam9pbignJyl9PC9zZWxlY3Q+YDsKY29uc3QgaXRlbUxpbms9aWQ9PmA8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtaXRlbT0iJHtlc2MoaWQpfSIgZGly',
'PSJsdHIiPiR7ZXNjKEJZW2lkXT8uY29kZXx8aWQpfTwvYnV0dG9uPmA7CgovKiAtLS0tLS0tLS0tIGRhc2hib2FyZCAtLS0tLS0tLS0tICovCmZ1bmN0aW9u',
'IHRhbmsodyxuKXsKICBjb25zdCBpblN0b2NrPUlURU1TLmZpbHRlcihpPT5hdihpLmlkLHcpPm1pbk9mKGkpKS5sZW5ndGgscD1JVEVNUy5sZW5ndGg/aW5T',
'dG9jay9JVEVNUy5sZW5ndGg6MCx5PTEzMC1wKjEyMCx1bml0cz1JVEVNUy5yZWR1Y2UoKHMsaSk9PnMrYXYoaS5pZCx3KSwwKTsKICBsZXQgZD0nTTAgMCc7',
'Zm9yKGxldCB4PTA7eDwyODA7eCs9NDApZCs9J3ExMCAtNyAyMCAwdDIwIDAnO2QrPSdWMTQwSDBaJzsKICByZXR1cm4gYDxidXR0b24gY2xhc3M9InRhbmsg',
'JHtmaWx0ZXI9PT13PydzZWwnOicnfSIgZGF0YS1maWx0ZXI9IiR7d30iIGFyaWEtcHJlc3NlZD0iJHtmaWx0ZXI9PT13fSI+PHN2ZyB2aWV3Qm94PSIwIDAg',
'MTYwIDE0MCIgYXJpYS1oaWRkZW49InRydWUiPjxkZWZzPjxjbGlwUGF0aCBpZD0iYyR7bn0iPjxyZWN0IHg9IjE1IiB5PSIxMCIgd2lkdGg9IjEzMCIgaGVp',
'Z2h0PSIxMjAiIHJ4PSIxMiIvPjwvY2xpcFBhdGg+PC9kZWZzPjxyZWN0IHg9IjE1IiB5PSIxMCIgd2lkdGg9IjEzMCIgaGVpZ2h0PSIxMjAiIHJ4PSIxMiIg',
'ZmlsbD0idmFyKC0tc29mdCkiLz48ZyBjbGlwLXBhdGg9InVybCgjYyR7bn0pIj48ZyBjbGFzcz0iZmlsbCI+PGcgdHJhbnNmb3JtPSJ0cmFuc2xhdGUoMCAk',
'e3l9KSI+PHBhdGggY2xhc3M9IndhdmUiIGQ9IiR7ZH0iIGZpbGw9InZhcigtLXcke259KSIvPjwvZz48L2c+PC9nPjxyZWN0IHg9IjE1IiB5PSIxMCIgd2lk',
'dGg9IjEzMCIgaGVpZ2h0PSIxMjAiIHJ4PSIxMiIgZmlsbD0ibm9uZSIgc3Ryb2tlPSJ2YXIoLS1saW5lKSIgc3Ryb2tlLXdpZHRoPSIzIi8+PHRleHQgeD0i',
'ODAiIHk9Ijc4IiB0ZXh0LWFuY2hvcj0ibWlkZGxlIiBmb250LXNpemU9IjI4IiBmb250LXdlaWdodD0iOTAwIiBmaWxsPSJ2YXIoLS1mZykiIHN0cm9rZT0i',
'dmFyKC0tY2FyZCkiIHN0cm9rZS13aWR0aD0iNCIgc3R5bGU9InBhaW50LW9yZGVyOnN0cm9rZSI+JHtNYXRoLnJvdW5kKHAqMTAwKX0lPC90ZXh0Pjwvc3Zn',
'PjxkaXY+PGI+2YXYrtiy2YYgJHt3fTwvYj48L2Rpdj48ZGl2IGNsYXNzPSJtdXQiPiR7Zm10KHVuaXRzKX0g2YjYrdiv2KkgwrcgJHtpblN0b2NrfSDYtdmG',
'2YEg2YHZiNmCINin2YTYrdivPC9kaXY+PC9idXR0b24+YDsKfQpjb25zdCBoYmFycz0ocm93cyxjb2xvcik9Pntjb25zdCBteD1NYXRoLm1heCgxLC4uLnJv',
'd3MubWFwKHI9PnJbMV0pKTtyZXR1cm4gcm93cy5tYXAoKFtuLHYsaWRdKT0+YDxkaXYgY2xhc3M9ImJyb3ciIHN0eWxlPSJncmlkLXRlbXBsYXRlLWNvbHVt',
'bnM6bWlubWF4KDAsMTcwcHgpIG1pbm1heCgwLDFmcikiPjxzcGFuIHRpdGxlPSIke2VzYyhuKX0iIGRpcj0iYXV0byI+JHtlc2Mobil9PC9zcGFuPjxkaXYg',
'Y2xhc3M9ImJhcnMiPjxkaXYgc3R5bGU9ImhlaWdodDoxNHB4Ij48c3BhbiBjbGFzcz0iYmFyIiBzdHlsZT0id2lkdGg6JHt2L214KjgyfSU7YmFja2dyb3Vu',
'ZDoke2NvbG9yfSI+PC9zcGFuPiR7Zm10KHYpfTwvZGl2PjwvZGl2PjwvZGl2PmApLmpvaW4oJycpfHwnPHAgY2xhc3M9Im11dCI+2YTYpyDYqtmI2KzYryDY',
'qNmK2KfZhtin2Ko8L3A+J307ClZJRVdTLmRhc2g9KCk9PnsKICBjb25zdCBSPXBmUmFuZ2UoKSxpblI9bT0+e2NvbnN0IGQ9ZWZmRGF0ZShtLmRhdGUpO3Jl',
'dHVybiBkJiZkPj1SLmZyb20mJmQ8PVIudG99LG1zPWFsbEV2ZW50cygpLmZpbHRlcihlPT4oIWZpbHRlcnx8ZS53aD09PWZpbHRlcikmJmluRmxvdyhlLFIu',
'ZnJvbSxSLnRvKSkubWFwKGU9Pih7dHlwZTplLnQsaXRlbTplLmlkLHF0eTplLnEsd2g6ZS53aCxkYXRlOmUuZH0pKSx5ZWFyPVIubGFiZWwsUEM9Y2FsYyhS',
'LmZyb20sUi50byxmaWx0ZXIpLFNHPWVmZkdyYW4oUiksU1M9c2VyaWVzKFIuZnJvbSxSLnRvLGZpbHRlcixTRyk7CiAgY29uc3QgYz17T0s6MCxMb3c6MCxa',
'ZXJvOjAsTkVHQVRJVkU6MH07SVRFTVMuZm9yRWFjaChpPT5jW3N0YXR1cyhpLGZpbHRlcildKyspOwogIGNvbnN0IHVuaXRzPVBDLlQuY2xvc2UsaXNzdWVk',
'PW1zLmZpbHRlcihtPT5tLnR5cGU9PT0nSXNzdWUnKS5yZWR1Y2UoKHMsbSk9PnMrbnVtKG0ucXR5KSwwKTsKICBjb25zdCBkYW09SVRFTVMucmVkdWNlKChz',
'LGkpPT5zKyhmaWx0ZXI/W2ZpbHRlcl06V0gpLnJlZHVjZSgoYSx3KT0+YStTVFtpLmlkKyd8Jyt3XS5kYW0sMCksMCk7CiAgY29uc3QgQT1TUy5CLm1hcChi',
'PT5iLmlzcyksQj1TUy5CLm1hcChiPT5iLmRtZyksQz1TUy5CLm1hcChiPT5iLnJldCksbXg9TWF0aC5tYXgoMSwuLi5BLC4uLkIsLi4uQyk7CiAgY29uc3Qg',
'Y3Nlcj1bW0EsJ3ZhcigtLXcxKScsJ9i12LHZgSddLFtCLCd2YXIoLS1iYWQpJywn2KrYp9mE2YEg2LHYp9is2LknXSxbQywndmFyKC0tb2spJywn2LPZhNmK',
'2YUg2LHYp9is2LknXV07CiAgY29uc3QgdXNlZD17fTttcy5mb3JFYWNoKG09PntpZihtLnR5cGU9PT0nSXNzdWUnKXVzZWRbbS5pdGVtXT0odXNlZFttLml0',
'ZW1dfHwwKStudW0obS5xdHkpfSk7CiAgY29uc3QgdG9wPU9iamVjdC5lbnRyaWVzKHVzZWQpLnNvcnQoKGEsYik9PmJbMV0tYVsxXSkuc2xpY2UoMCw4KS5t',
'YXAoKFtpZCx2XSk9PltCWVtpZF0/Lm5hbWV8fGlkLHZdKTsKICBjb25zdCBwYXJ0cz1bWydPSycsJyMxYmFhN2EnXSxbJ0xvdycsJyNlZGExMDAnXSxbJ1pl',
'cm8nLCcjY2MzMzQwJ10sWydORUdBVElWRScsJyM4YTYzZDInXV07bGV0IG9mZj0wOwogIGNvbnN0IHNlZ3M9cGFydHMubWFwKChbayxjb2xdKT0+e2NvbnN0',
'IGw9Y1trXS8oSVRFTVMubGVuZ3RofHwxKSoxMDAscz1sP2A8Y2lyY2xlIGNsYXNzPSJzZWciIHI9IjE1LjkxNSIgY3g9IjIxIiBjeT0iMjEiIGZpbGw9Im5v',
'bmUiIHN0cm9rZT0iJHtjb2x9IiBzdHJva2Utd2lkdGg9IjYiIHN0cm9rZS1kYXNoYXJyYXk9IiR7TWF0aC5tYXgoLjIsbC0uNil9ICR7MTAwLU1hdGgubWF4',
'KC4yLGwtLjYpfSIgc3Ryb2tlLWRhc2hvZmZzZXQ9IiR7MjUtb2ZmfSIvPmA6Jyc7b2ZmKz1sO3JldHVybiBzfSkuam9pbignJyk7CiAgY29uc3QgY3JpdD1J',
'VEVNUy5maWx0ZXIoaT0+dXNlZFtpLmlkXSYmc3RhdHVzKGksZmlsdGVyKSE9PSdPSycpLnNvcnQoKGEsYik9PnVzZWRbYi5pZF0tdXNlZFthLmlkXSkuc2xp',
'Y2UoMCw4KTsKICBjb25zdCBwZW5kaW5nPVRYLmZpbHRlcih0PT4oIWZpbHRlcnx8dC53aD09PWZpbHRlcnx8IXQud2gpJiZjaGVjayh0KSk7CiAgY29uc3Qg',
'a3BpPShsLHYsY29sKT0+YDxkaXYgY2xhc3M9ImNhcmQga3BpIj48c3Bhbj4ke2x9PC9zcGFuPjxiIGRhdGEtbj0iJHt2fSIgJHtjb2w/YHN0eWxlPSJjb2xv',
'cjoke2NvbH0iYDonJ30+JHtmbXQodil9PC9iPjwvZGl2PmA7CiAgcmV0dXJuIHBmQmFyKGZhbHNlKStgPGRpdiBjbGFzcz0iZ3JpZCBnNCIgZGF0YS13PSJr',
'cGkyIiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMnB4Ij4ke2twaSgn2LHYtdmK2K8g2KPZiNmEINin2YTZgdiq2LHYqScsUEMuVC5vcGVuKX0ke2twaSgn2KXY',
'rNmF2KfZhNmKINin2YTZiNin2LHYrycsUEMuVC5pbiwndmFyKC0tb2spJyl9JHtrcGkoJ9il2KzZhdin2YTZiiDYp9mE2LXYp9iv2LEnLFBDLlQub3V0LCd2',
'YXIoLS13MSknKX0ke2twaSgn2LHYtdmK2K8g2KLYrtixINin2YTZgdiq2LHYqScsUEMuVC5jbG9zZSl9PC9kaXY+PGRpdiBjbGFzcz0iZ3JpZCBnNSIgZGF0',
'YS13PSJrcGkiPiR7a3BpKCfYudiv2K8g2KfZhNij2LXZhtin2YEnLElURU1TLmxlbmd0aCl9JHtrcGkoJ9mI2K3Yr9in2Kog2YXYqtin2K3YqSAo2KLYrtix',
'INin2YTZgdiq2LHYqSknLHVuaXRzKX0ke2twaSgn2KfZhNmF2LXYsdmI2YEgJyt5ZWFyLGlzc3VlZCl9JHtrcGkoJ9iq2KfZhNmBINmF2YjYrNmI2K8nLGRh',
'bSwndmFyKC0tdzIpJyl9JHtrcGkoJ9mF2YbYrtmB2LYg2KPZiCDYtdmB2LEnLGMuTG93K2MuWmVybytjLk5FR0FUSVZFLCd2YXIoLS1iYWQpJyl9PC9kaXY+',
'CiAgPGRpdiBjbGFzcz0iZ3JpZCBnMiI+PGRpdiBjbGFzcz0iY2FyZCIgZGF0YS13PSJ0YW5rcyI+PGgyPti12K3YqSDYp9mE2YXYrtiy2YjZhjog2YbYs9io',
'2Kkg2KfZhNij2LXZhtin2YEg2YHZiNmCINin2YTYrdivINin2YTYo9iv2YbZiTwvaDI+PGRpdiBjbGFzcz0idGFua3MiPiR7dGFuaygnQUJFU08nLDEpfSR7',
'dGFuaygnQUVTTycsMil9PC9kaXY+PGRpdiBjbGFzcz0ibXV0Ij7Yp9i22LrYtyDYudmE2Ykg2YXYrtiy2YYg2YTYqti12YHZitipINin2YTZhNmI2K3YqS48',
'L2Rpdj48L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIiBkYXRhLXc9ImRvbnV0Ij48aDI+2K3Yp9mE2Kkg2KfZhNij2LXZhtin2YEgJHtmaWx0ZXI/J9mB2Yog',
'JytmaWx0ZXI6Jyd9PC9oMj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJhbGlnbi1pdGVtczpjZW50ZXIiPjxzdmcgdmlld0JveD0iMCAwIDQyIDQyIiBzdHls',
'ZT0id2lkdGg6MTcwcHg7ZmxleDpub25lIj4ke3NlZ3N9PC9zdmc+PHVsIGNsYXNzPSJsaXN0IiBzdHlsZT0iZmxleDoxIDEgMTUwcHgiPiR7cGFydHMubWFw',
'KChbayxjb2xdKT0+YDxsaT48c3Bhbj48aSBzdHlsZT0iZGlzcGxheTppbmxpbmUtYmxvY2s7d2lkdGg6MTBweDtoZWlnaHQ6MTBweDtib3JkZXItcmFkaXVz',
'OjNweDtiYWNrZ3JvdW5kOiR7Y29sfTttYXJnaW4taW5saW5lLWVuZDo2cHgiPjwvaT4ke1NOQU1FW2tdfTwvc3Bhbj48Yj4ke2Nba119PC9iPjwvbGk+YCku',
'am9pbignJyl9PC91bD48L2Rpdj48L2Rpdj48L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIGdyaWQiIGRhdGEtdz0ibW9udGhseSI+PGRpdiBjbGFzcz0icm93',
'IiBzdHlsZT0ianVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW4iPjxoMj7Yp9mE2K3YsdmD2KkgJHtTRz09PSdkYXknPyfYp9mE2YrZiNmF2YrYqSc6U0c9',
'PT0nbW9udGgnPyfYp9mE2LTZh9ix2YrYqSc6J9in2YTYs9mG2YjZitipJ30gPHNwYW4gY2xhc3M9Im11dCIgZGlyPSJsdHIiPiR7ZXNjKHllYXIpfTwvc3Bh',
'bj48L2gyPjwvZGl2PjxkaXYgY2xhc3M9Im1vbnRocyAke1NTLkIubGVuZ3RoPjE0PydkZW5zZSc6Jyd9IiBzdHlsZT0iZ3JpZC10ZW1wbGF0ZS1jb2x1bW5z',
'OnJlcGVhdCgke1NTLkIubGVuZ3RofHwxfSxtaW5tYXgoMCwxZnIpKSI+JHtTUy5CLm1hcCgoYmssayk9PmA8ZGl2PjxwPiR7Y3Nlci5tYXAoKFthLGNvbCxu',
'XSk9PmA8aSB0aXRsZT0iJHtiay5sfSDCtyAke259OiAke2ZtdChhW2tdKX0iIHN0eWxlPSJoZWlnaHQ6JHthW2tdL214KjEwMH0lO2JhY2tncm91bmQ6JHtj',
'b2x9Ij48L2k+YCkuam9pbignJyl9PC9wPiR7U1MuQi5sZW5ndGg+MzE/KGslTWF0aC5jZWlsKFNTLkIubGVuZ3RoLzE2KT8nJzplc2MoYmsubC5zbGljZSgt',
'NSkpKTplc2MoYmsubC5zbGljZSgtMikpfTwvZGl2PmApLmpvaW4oJycpfTwvZGl2PjxkaXYgY2xhc3M9ImxlZ2VuZCI+JHtjc2VyLm1hcChzPT5gPHNwYW4+',
'PGkgc3R5bGU9ImJhY2tncm91bmQ6JHtzWzFdfSI+PC9pPiR7c1syXX08L3NwYW4+YCkuam9pbignJyl9PC9kaXY+PC9kaXY+CiAgPGRpdiBjbGFzcz0iZ3Jp',
'ZCBnMiI+PGRpdiBjbGFzcz0iY2FyZCIgZGF0YS13PSJ0b3AiPjxoMj7Yo9mD2KvYsSDYp9mE2KPYtdmG2KfZgSDYtdix2YHZi9inPC9oMj4ke2hiYXJzKHRv',
'cCwndmFyKC0tdzEpJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0iY2FyZCIgZGF0YS13PSJjcml0Ij48aDI+2KPYtdmG2KfZgSDZhdiz2KrZh9mE2YPYqSDZiNix',
'2LXZitiv2YfYpyDZhtin2YLYtTwvaDI+PHVsIGNsYXNzPSJsaXN0Ij4ke2NyaXQubWFwKGk9PmA8bGk+PHNwYW4gc3R5bGU9Im1pbi13aWR0aDowIj4ke2l0',
'ZW1MaW5rKGkuaWQpfSA8YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC9zcGFuPjxzcGFuIHN0eWxlPSJ3aGl0ZS1zcGFjZTpub3dyYXAiPiR7Zm10KGF2KGku',
'aWQsZmlsdGVyKSl9ICR7cGlsbChzdGF0dXMoaSxmaWx0ZXIpKX08L3NwYW4+PC9saT5gKS5qb2luKCcnKXx8JzxsaT7ZhNinINiq2YjYrNivINij2LXZhtin',
'2YEg2YbYp9mC2LXYqSDZhdmGINin2YTZhdiz2KrZh9mE2YPYqTwvbGk+J308L3VsPjwvZGl2PjwvZGl2PgogICR7cGVuZGluZy5sZW5ndGg/YDxkaXYgY2xh',
'c3M9ImNhcmQiIGRhdGEtdz0icGVuZGluZyI+PGgyPtit2LHZg9in2Kog2KrYrdiq2KfYrCDZhdix2KfYrNi52KkgKCR7cGVuZGluZy5sZW5ndGh9KTwvaDI+',
'PHVsIGNsYXNzPSJsaXN0Ij4ke3BlbmRpbmcuc2xpY2UoMCw4KS5tYXAodD0+YDxsaSBkYXRhLWZpeD0iJHtlc2ModC5pZCl9IiByb2xlPSJidXR0b24iIHRh',
'YmluZGV4PSIwIiBzdHlsZT0iY3Vyc29yOnBvaW50ZXIiPjxzcGFuPiR7dG5hbWUodC50eXBlKX0gwrcgPGJkaT4ke2VzYyhCWVt0Lml0ZW1dPy5uYW1lfHx0',
'Lml0ZW0pfTwvYmRpPiDCtyDYpdiw2YYgJHtlc2ModC5yZWZ8fCfigJQnKX08L3NwYW4+PHNwYW4gY2xhc3M9InBpbGwgd2FybiI+JHtjaGVjayh0KX0g4peC',
'INiq2LnYr9mK2YQ8L3NwYW4+PC9saT5gKS5qb2luKCcnKX08L3VsPiR7cGVuZGluZy5sZW5ndGg+OD9gPHAgY2xhc3M9Im11dCI+2YjZgdmK2YcgJHtwZW5k',
'aW5nLmxlbmd0aC04fSDYrdix2YPYqSDYqtin2YbZitip2Iwg2KfZgdiq2K3ZiiDYp9mE2LPYrNmELjwvcD5gOicnfTwvZGl2PmA6Jyd9YDsKfTsKQUZURVIu',
'ZGFzaD1hbmltYXRlPT57CiAgaWYoIWFuaW1hdGV8fG1hdGNoTWVkaWEoJyhwcmVmZXJzLXJlZHVjZWQtbW90aW9uOnJlZHVjZSknKS5tYXRjaGVzKXJldHVy',
'bjsKICAkJCgnW2RhdGEtbl0nKS5mb3JFYWNoKGVsPT57Y29uc3Qgbj0rZWwuZGF0YXNldC5uLHQwPXBlcmZvcm1hbmNlLm5vdygpO2NvbnN0IGY9dD0+e2Nv',
'bnN0IHA9TWF0aC5tYXgoMCxNYXRoLm1pbigxLCh0LXQwKS8xMTAwKSk7ZWwudGV4dENvbnRlbnQ9Zm10KE1hdGgucm91bmQobiooMS0oMS1wKSoqMykpKTtp',
'ZihwPDEpcmVxdWVzdEFuaW1hdGlvbkZyYW1lKGYpO2Vsc2UgZWwudGV4dENvbnRlbnQ9Zm10KG4pfTtyZXF1ZXN0QW5pbWF0aW9uRnJhbWUoZil9KTsKfTsK',
'Ci8qIC0tLS0tLS0tLS0gaXRlbXMgLS0tLS0tLS0tLSAqLwpjb25zdCBtYXRjaD0oaSxxKT0+KGkuaWQrJyAnK2kuY29kZSsnICcraS5uYW1lKycgJytpLmxv',
'Y0ErJyAnK2kubG9jQikudG9Mb3dlckNhc2UoKS5pbmNsdWRlcyhxLnRvTG93ZXJDYXNlKCkpOwpmdW5jdGlvbiBwYWdlcihuLHNpemUpe2NvbnN0IHBhZ2Vz',
'PU1hdGgubWF4KDEsTWF0aC5jZWlsKG4vc2l6ZSkpO3VpLnBhZ2U9TWF0aC5taW4odWkucGFnZSxwYWdlcy0xKTtyZXR1cm4gYDxkaXYgY2xhc3M9InJvdyIg',
'c3R5bGU9Im1hcmdpbi10b3A6MTBweDthbGlnbi1pdGVtczpjZW50ZXIiPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1wYWdlPSItMSIgJHt1aS5wYWdlPycn',
'OidkaXNhYmxlZCd9Ptin2YTYs9in2KjZgjwvYnV0dG9uPjxzcGFuIGNsYXNzPSJtdXQiPti12YHYrdipICR7dWkucGFnZSsxfSDZhdmGICR7cGFnZXN9IMK3',
'ICR7bn0g2YbYqtmK2KzYqTwvc3Bhbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtcGFnZT0iMSIgJHt1aS5wYWdlPHBhZ2VzLTE/Jyc6J2Rpc2FibGVkJ30+',
'2KfZhNiq2KfZhNmKPC9idXR0b24+PC9kaXY+YH0KZnVuY3Rpb24gaXRlbXNUYWJsZSgpewogIGNvbnN0IEw9SVRFTVMuZmlsdGVyKGk9Pm1hdGNoKGksdWku',
'cSkmJighdWkuc3RhdHVzfHxzdGF0dXMoaSk9PT11aS5zdGF0dXMpKSxwZz1wYWdlcihMLmxlbmd0aCwzMCk7CiAgcmV0dXJuIHRhYmxlKFsn2KfZhNmD2YjY',
'rycsJ9in2YTZiNi12YEnLCfYp9mE2YjYrdiv2KknLCdBQkVTTycsJ0FFU08nLCfYp9mE2KXYrNmF2KfZhNmKJywn2KfZhNmF2YjZgti5IEFCRVNPIC8gQUVT',
'TycsJ9in2YTYrdin2YTYqSddLEwuc2xpY2UodWkucGFnZSozMCx1aS5wYWdlKjMwKzMwKS5tYXAoaT0+YDx0cj48dGQ+JHtpdGVtTGluayhpLmlkKX08L3Rk',
'Pjx0ZCBjbGFzcz0id3JhcCI+PGJkaT4ke2VzYyhpLm5hbWUpfTwvYmRpPjwvdGQ+PHRkPiR7ZXNjKGkudW5pdCl9PC90ZD48dGQ+JHtmbXQoYXYoaS5pZCwn',
'QUJFU08nKSl9PC90ZD48dGQ+JHtmbXQoYXYoaS5pZCwnQUVTTycpKX08L3RkPjx0ZD48Yj4ke2ZtdChhdihpLmlkKSl9PC9iPjwvdGQ+PHRkPjxiZGk+JHtl',
'c2MoaS5sb2NBfHwn4oCUJyl9PC9iZGk+IC8gPGJkaT4ke2VzYyhpLmxvY0J8fCfigJQnKX08L2JkaT48L3RkPjx0ZD4ke3BpbGwoc3RhdHVzKGkpKX08L3Rk',
'PjwvdHI+YCkuam9pbignJyksJ9mE2Kcg2KrZiNis2K8g2KPYtdmG2KfZgSDZhdi32KfYqNmC2KknKStwZzsKfQpWSUVXUy5pdGVtcz0oKT0+YDxkaXYgY2xh',
'c3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206MTBweCI+PGxhYmVsPtio2K3YqyDYqNin2YTZg9mI2K8g2KPZiCDYp9mE',
'2YjYtdmBINij2Ygg2KfZhNmF2YjZgti5PGlucHV0IGlkPSJxIiB2YWx1ZT0iJHtlc2ModWkucSl9Ij48L2xhYmVsPjxsYWJlbCBzdHlsZT0iZmxleDowIDEg',
'MTcwcHgiPtin2YTYrdin2YTYqTxzZWxlY3QgaWQ9InN0YXR1cyI+PG9wdGlvbiB2YWx1ZT0iIj7Yp9mE2YPZhDwvb3B0aW9uPiR7T2JqZWN0LmVudHJpZXMo',
'U05BTUUpLm1hcCgoW2ssdl0pPT5gPG9wdGlvbiB2YWx1ZT0iJHtrfSIgJHt1aS5zdGF0dXM9PT1rPydzZWxlY3RlZCc6Jyd9PiR7dn08L29wdGlvbj5gKS5q',
'b2luKCcnKX08L3NlbGVjdD48L2xhYmVsPiR7R1M/Jyc6JzxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJuZXdpdGVtIj4rINi12YbZgSDYrNiv',
'2YrYrzwvYnV0dG9uPid9PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY3N2U3RvY2siPtiq2LXYr9mK2LEg2KfZhNij2LHYtdiv2Kk8L2J1dHRvbj48',
'L2Rpdj48ZGl2IGlkPSJsaXN0Ij4ke2l0ZW1zVGFibGUoKX08L2Rpdj48L2Rpdj5gOwpmdW5jdGlvbiBzaG93SXRlbShpZCl7CiAgY29uc3QgaT1CWVtpZF07',
'aWYoIWkpcmV0dXJuO2NvbnN0IGg9bW92ZXMoKS5maWx0ZXIobT0+bS5pdGVtPT09aWQpLnNvcnQoKGEsYik9PmIuZGF0ZS5sb2NhbGVDb21wYXJlKGEuZGF0',
'ZSkpLnNsaWNlKDAsMzApOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxoMj48YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC9oMj48cCBjbGFzcz0ibXV0IiBk',
'aXI9Imx0ciI+JHtlc2MoaS5pZCl9IMK3ICR7ZXNjKGkuY29kZSl9IMK3ICR7ZXNjKGkudW5pdCl9PC9wPiR7dGFibGUoWyfYp9mE2YXYrtiy2YYnLCfZhdiq',
'2KfYrScsJ9mB2K3YtScsJ9il2LXZhNin2K0nLCfYqtin2YTZgScsJ9in2YTZhdmI2YLYuSddLFdILm1hcCh3PT57Y29uc3Qgcz1TVFtpZCsnfCcrd107cmV0',
'dXJuIGA8dHI+PHRkPiR7d308L3RkPjx0ZD48Yj4ke2ZtdChzLmF2KX08L2I+PC90ZD48dGQ+JHtmbXQocy5pbnNwKX08L3RkPjx0ZD4ke2ZtdChzLnJlcCl9',
'PC90ZD48dGQ+JHtmbXQocy5kYW0pfTwvdGQ+PHRkPjxiZGk+JHtlc2Modz09PSdBQkVTTyc/aS5sb2NBOmkubG9jQil9PC9iZGk+PC90ZD48L3RyPmB9KS5q',
'b2luKCcnKSl9PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luOjEwcHggMCI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIgZGF0YS1hY3Q9InR4Zm9yIiBk',
'YXRhLWlkPSIke2VzYyhpZCl9Ij7Yqtiz2KzZitmEINit2LHZg9ipPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iZWRpdGl0ZW0iIGRh',
'dGEtaWQ9IiR7ZXNjKGlkKX0iPtiq2LnYr9mK2YQg2KfZhNi12YbZgTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7Ypdi6',
'2YTYp9mCPC9idXR0b24+PC9kaXY+PGgyPtii2K7YsSDYp9mE2K3YsdmD2KfYqjwvaDI+JHt0YWJsZShbJ9in2YTYqtin2LHZitiuJywn2KfZhNit2LHZg9ip',
'Jywn2KfZhNmF2K7YstmGJywn2KfZhNmD2YXZitipJywn2KfZhNmF2YjZgti5Jywn2KfZhNiz2YrYsdmK2KfZhCddLGgubWFwKG09PmA8dHI+PHRkPiR7ZXNj',
'KG0uZGF0ZSl9PC90ZD48dGQ+JHt0bmFtZShtLnR5cGUpfTwvdGQ+PHRkPiR7ZXNjKG0ud2gpfTwvdGQ+PHRkPiR7Zm10KG0ucXR5KX08L3RkPjx0ZD4ke2Vz',
'YyhtLmxvYyl9PC90ZD48dGQ+JHtlc2MobS5zZXJpYWwpfTwvdGQ+PC90cj5gKS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDYrdix2YPYp9iqINmE2YfYsNin',
'INin2YTYtdmG2YEnKX1gOwogIGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFsKCk7Cn0KY29uc3QgZmllbGQ9KGssbCx2LHR5cGU9J3Rl',
'eHQnLGV4dHJhPScnKT0+YDxsYWJlbD4ke2x9PGlucHV0IG5hbWU9IiR7a30iIHR5cGU9IiR7dHlwZX0iIHZhbHVlPSIke2VzYyh2Pz8nJyl9IiAke2V4dHJh',
'fT48L2xhYmVsPmA7CmZ1bmN0aW9uIGl0ZW1Gb3JtKGkpewogIGNvbnN0IGlkPWk/LmlkfHxTdHJpbmcoTWF0aC5tYXgoMCwuLi5JVEVNUy5tYXAoeD0+cGFy',
'c2VJbnQoeC5pZCl8fDApKSsxKS5wYWRTdGFydCg1LCcwJyk7CiAgJCgnI2RsZycpLmlubmVySFRNTD1gPGZvcm0gaWQ9Iml0ZW1Gb3JtIiBkYXRhLWlkPSIk',
'e2VzYyhpZCl9IiBkYXRhLW5ldz0iJHtpPycnOjF9Ij48aDI+JHtpPyfYqti52K/ZitmEINi12YbZgSc6J9i12YbZgSDYrNiv2YrYryd9IDxzcGFuIGNsYXNz',
'PSJwaWxsIiBkaXI9Imx0ciI+JHtlc2MoaWQpfTwvc3Bhbj48L2gyPjxkaXYgY2xhc3M9ImZvcm0iPiR7ZmllbGQoJ2NvZGUnLCfZg9mI2K8g2KfZhNi12YbZ',
'gScsaT8uY29kZSwndGV4dCcsJ3JlcXVpcmVkIGRpcj0ibHRyIicpfSR7ZmllbGQoJ25hbWUnLCfYp9mE2YjYtdmBJyxpPy5uYW1lLCd0ZXh0JywncmVxdWly',
'ZWQnKX0ke2ZpZWxkKCd1bml0Jywn2KfZhNmI2K3Yr9ipJyxpPy51bml0Pz8nUEMnKX0ke2ZpZWxkKCdtaW4nLCfYp9mE2K3YryDYp9mE2KPYr9mG2YkgKNmB',
'2KfYsdi6ID0gNSknLGk/Lm1pbiwnbnVtYmVyJywnbWluPSIwIiBzdGVwPSJhbnkiJyl9JHtmaWVsZCgnbG9jQScsJ9in2YTZhdmI2YLYuSDZgdmKIEFCRVNP',
'JyxpPy5sb2NBKX0ke2ZpZWxkKCdsb2NCJywn2KfZhNmF2YjZgti5INmB2YogQUVTTycsaT8ubG9jQil9JHtpPycnOmZpZWxkKCdvcGVuQScsJ9ix2LXZitiv',
'IEFCRVNPJywwLCdudW1iZXInLCdtaW49IjAiIHN0ZXA9ImFueSInKStmaWVsZCgnb3BlbkInLCfYsdi12YrYryBBRVNPJywwLCdudW1iZXInLCdtaW49IjAi',
'IHN0ZXA9ImFueSInKX08L2Rpdj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tdG9wOjEycHgiPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtit2YHY',
'uDwvYnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2YTYutin2KE8L2J1dHRvbj48L2Rpdj48L2Zv',
'cm0+YDsKICBpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dNb2RhbCgpOwp9CgovKiAtLS0tLS0tLS0tIG5ldyB0cmFuc2FjdGlvbiAtLS0tLS0t',
'LS0tICovCmNvbnN0IHBlcnNvbj0oayxsLHRlYW0sc2VsKT0+YDxsYWJlbD4ke2x9PHNlbGVjdCBuYW1lPSIke2t9Ij48b3B0aW9uIHZhbHVlPSIiPtin2K7Y',
'qtixPC9vcHRpb24+JHtCQVNFLnBlb3BsZS5maWx0ZXIocD0+cFszXT09PXRlYW0pLm1hcChwPT5gPG9wdGlvbiAke3NlbD09PXBbMV0/J3NlbGVjdGVkJzon',
'J30+JHtlc2MocFsxXSl9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD5gOwpjb25zdCBpdGVtTGlzdD0oKT0+YDxkYXRhbGlzdCBpZD0i',
'YWxsSXRlbXMiPiR7SVRFTVMubWFwKGk9PmA8b3B0aW9uIHZhbHVlPSIke2VzYyhpLmlkKX0iPiR7ZXNjKGkuY29kZSl9IHwgJHtlc2MoaS5uYW1lKX08L29w',
'dGlvbj5gKS5qb2luKCcnKX08L2RhdGFsaXN0PmA7CmZ1bmN0aW9uIGZpbmRJdGVtKHQpe2NvbnN0IHM9U3RyaW5nKHQpLnRyaW0oKTtpZighcylyZXR1cm4g',
'bnVsbDtjb25zdCBwPXMuc3BsaXQoJ3wnKTtjb25zdCBrPSgvXkJFTkJBTlx8L2kudGVzdChzKT9wW3AubGVuZ3RoLTFdOnBbMF0pLnRyaW0oKS50b0xvd2Vy',
'Q2FzZSgpO3JldHVybiBCWVtrXXx8Qllbay5wYWRTdGFydCg1LCcwJyldfHxJVEVNUy5maW5kKGk9PmkuY29kZS50b0xvd2VyQ2FzZSgpPT09ayl8fG51bGx9',
'CmZ1bmN0aW9uIGhpbnQoKXtjb25zdCBmPSQoJyN0eEZvcm0nKTtpZighZilyZXR1cm47Y29uc3QgaT1maW5kSXRlbShmLmVsZW1lbnRzLnNrdS52YWx1ZSk7',
'dWkudHhJdGVtPWYuZWxlbWVudHMuc2t1LnZhbHVlOyQoJyNoaW50JykuaW5uZXJIVE1MPWk/YDxiPjxiZGk+JHtlc2MoaS5uYW1lKX08L2JkaT48L2I+IMK3',
'INin2YTZhdiq2KfYrTogQUJFU08gPGI+JHtmbXQoYXYoaS5pZCwnQUJFU08nKSl9PC9iPiDCtyBBRVNPIDxiPiR7Zm10KGF2KGkuaWQsJ0FFU08nKSl9PC9i',
'PiAke2VzYyhpLnVuaXQpfWA6KGYuZWxlbWVudHMuc2t1LnZhbHVlPyfZhNinINmK2YjYrNivINi12YbZgSDYqNmH2LDYpyDYp9mE2LHZgtmFINij2Ygg2KfZ',
'hNmD2YjYryc6J9in2YPYqtioINix2YLZhSDYp9mE2LXZhtmBINij2Ygg2KfZhNmD2YjYryDYo9mIINis2LLYoSDZhdmGINin2YTZiNi12YEg2YjYp9iu2KrY',
'sScpfQpWSUVXUy5tb3ZlPSgpPT57CiAgY29uc3QgdD11aS50eFR5cGUseD10PT09J1RyYW5zZmVyJzsKICByZXR1cm4gYDxkaXYgY2xhc3M9ImNhcmQiPjxk',
'aXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206MTJweCI+JHtbJ0lzc3VlJywnUmVjZWlwdCcsJ1RyYW5zZmVyJywnUmV0dXJuIHRvIFN0b2Nr',
'JywnRGFtYWdlZCBSZXR1cm4nXS5tYXAoaz0+YDxidXR0b24gY2xhc3M9ImJ0biAke3Q9PT1rPydvbic6Jyd9IiBkYXRhLXR0PSIke2t9Ij4ke3RuYW1lKGsp',
'fTwvYnV0dG9uPmApLmpvaW4oJycpfTxsYWJlbCBzdHlsZT0iZmxleDowIDEgMjEwcHgiPtij2YbZiNin2Lkg2KPYrtix2Yk8c2VsZWN0IGlkPSJtb3JlVHlw',
'ZSI+PG9wdGlvbiB2YWx1ZT0iIj7Yp9iu2KrYsTwvb3B0aW9uPiR7T2JqZWN0LmtleXMoVFlQRVMpLmZpbHRlcihrPT4hWydJc3N1ZScsJ1JlY2VpcHQnLCdU',
'cmFuc2ZlcicsJ1JldHVybiB0byBTdG9jaycsJ0RhbWFnZWQgUmV0dXJuJywnVHJhbnNmZXIgT3V0JywnVHJhbnNmZXIgSW4nXS5pbmNsdWRlcyhrKSkubWFw',
'KGs9PmA8b3B0aW9uIHZhbHVlPSIke2t9IiAke3Q9PT1rPydzZWxlY3RlZCc6Jyd9PiR7dG5hbWUoayl9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+',
'PC9sYWJlbD48L2Rpdj4KICA8Zm9ybSBpZD0idHhGb3JtIj48aDI+JHt0bmFtZSh0KX08L2gyPjxkaXYgY2xhc3M9ImZvcm0iPjxsYWJlbD7Yp9mE2LXZhtmB',
'PGlucHV0IG5hbWU9InNrdSIgbGlzdD0iYWxsSXRlbXMiIHZhbHVlPSIke2VzYyh1aS50eEl0ZW0pfSIgcmVxdWlyZWQgYXV0b2NvbXBsZXRlPSJvZmYiPjwv',
'bGFiZWw+PGxhYmVsPiR7eD8n2YXZhiDZhdiu2LLZhic6J9in2YTZhdiu2LLZhid9JHt3aFNlbCgnd2gnLHVpLnR4V2gpfTwvbGFiZWw+JHtmaWVsZCgncXR5',
'Jywn2KfZhNmD2YXZitipJywnJywnbnVtYmVyJywnbWluPSIwLjAxIiBzdGVwPSJhbnkiIHJlcXVpcmVkJyl9JHtmaWVsZCgnZGF0ZScsJ9in2YTYqtin2LHZ',
'itiuJyx0b2RheSgpLCdkYXRlJywncmVxdWlyZWQgbWluPSIyMDI2LTEyLTAxIiBtYXg9IicrdG9kYXkoKSsnIicpfSR7ZmllbGQoJ3JlZicsJ9ix2YLZhSDY',
'pdiw2YYg2KfZhNi12LHZgScsJycsJ3RleHQnLHQ9PT0nSXNzdWUnfHx4PydyZXF1aXJlZCc6JycpfSR7cGVyc29uKCdyZWN2Jywn2KfZhNmF2LPYqtmE2YUn',
'LCdFbGVjdHJpY2FsIFRlYW0nKX0ke3BlcnNvbignaGFuZCcsJ9in2YTZhdmP2LPZhNmQ2ZHZhScsJ1dhcmVob3VzZSBUZWFtJyx1aS53aG8pfTxsYWJlbD7Y',
'rdin2YTYqSDYp9mE2LXZhtmBPHNlbGVjdCBuYW1lPSJjb25kIj48b3B0aW9uIHZhbHVlPSIiPtin2K7YqtixPC9vcHRpb24+JHtDT05EUy5tYXAoYz0+YDxv',
'cHRpb24+JHtjfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+JHtmaWVsZCgnc2VyaWFsJywn2KfZhNix2YLZhSDYp9mE2KrYs9mE2LPZ',
'hNmKJywnJyl9JHtmaWVsZCgnbG9jJywn2KfZhNmF2YjZgti5IC8g2KfZhNmI2KzZh9ipJywnJyl9JHtmaWVsZCgnbm90ZXMnLCfZhdmE2KfYrdi42KfYqics',
'JycpfTwvZGl2PgogIDxwIGNsYXNzPSJtdXQiIHN0eWxlPSJtYXJnaW46MTJweCAwIj7YqNi52K8g2KrYs9is2YrZhCDYp9mE2K3YsdmD2KnYjCDZiti52KrZ',
'hdiv2YfYpyDYo9mF2YrZhiDYp9mE2YXYrtiy2YYg2KvZhSDZhdiz2KrZhNmFINin2YTZg9mH2LHYqNin2KEg2YPZhNmMINio2K3Ys9in2KjZhyDYo9mIINio',
'2LHZgtmFIFBJTiDYp9mE2K7Yp9i1INio2YcuINmE2Kcg2KrZj9iz2KzZkdmO2YQg2KfZhNiq2YjZgtmK2LnYp9iqINi52YbYryDYpdmG2LTYp9ihINin2YTY',
'rdix2YPYqS48L3A+PHAgaWQ9ImhpbnQiIGNsYXNzPSJtdXQiPjwvcD48YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7Yqtiz2KzZitmEINin2YTYrdix2YPYqTwv',
'YnV0dG9uPjwvZm9ybT4ke2l0ZW1MaXN0KCl9PC9kaXY+YDsKfTsKQUZURVIubW92ZT1oaW50OwoKLyogLS0tLS0tLS0tLSBzY2FuICYgY291bnQgLS0tLS0t',
'LS0tLSAqLwpWSUVXUy5jb3VudD0oKT0+ewogIGNvbnN0IGk9dWkuY3VyJiZCWVt1aS5jdXJdLHJvd3M9T2JqZWN0LmVudHJpZXModWkuZG9uZSkubWFwKChb',
'ayxkXSk9PmA8dHI+PHRkPiR7aXRlbUxpbmsoay5zcGxpdCgnfCcpWzBdKX08L3RkPjx0ZD4ke2suc3BsaXQoJ3wnKVsxXX08L3RkPjx0ZD4ke2ZtdChkLnN5',
'cyl9PC90ZD48dGQ+JHtmbXQoZC5hY3QpfTwvdGQ+PHRkPjxzcGFuIGNsYXNzPSJwaWxsICR7ZC5hY3QtZC5zeXM/J2xvdyc6J29rJ30iIGRpcj0ibHRyIj4k',
'e2QuYWN0PmQuc3lzPycrJzonJ30ke2ZtdChkLmFjdC1kLnN5cyl9PC9zcGFuPjwvdGQ+PC90cj5gKS5qb2luKCcnKTsKICByZXR1cm4gYDxkaXYgY2xhc3M9',
'ImdyaWQgZzIiPjxkaXYgY2xhc3M9ImNhcmQiPjxsYWJlbD7Yp9mE2YXYrtiy2YYke3doU2VsKCdjd2gnLHVpLmN3aCl9PC9sYWJlbD4KICA8ZGl2IGNsYXNz',
'PSJzY2FuYm94IiBzdHlsZT0ibWFyZ2luOjEwcHggMCI+PHZpZGVvIGlkPSJ2aWRlbyIgcGxheXNpbmxpbmUgbXV0ZWQgaGlkZGVuPjwvdmlkZW8+PGRpdiBp',
'ZD0iY2FtTXNnIj7YtdmI2ZHYsSDZhdmE2LXZgiBRUiDYp9mE2K7Yp9i1INio2KfZhNi12YbZgTwvZGl2PjwvZGl2PgogIDxkaXYgY2xhc3M9InJvdyI+PGxh',
'YmVsIGNsYXNzPSJidG4gcHJpIiBzdHlsZT0iZmxleDoxO3RleHQtYWxpZ246Y2VudGVyO2ZvbnQtc2l6ZToxNHB4O2NvbG9yOnZhcigtLWFjY2ZnKSI+8J+T',
'tyDYtdmI2ZHYsSDZg9mI2K8gUVI8aW5wdXQgaWQ9InNob3QiIHR5cGU9ImZpbGUiIGFjY2VwdD0iaW1hZ2UvKiIgY2FwdHVyZT0iZW52aXJvbm1lbnQiIGhp',
'ZGRlbj48L2xhYmVsPiR7b25saW5lPycnOic8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjYW0iPtmD2KfZhdmK2LHYpyDZhdio2KfYtNix2Kk8L2J1',
'dHRvbj4nfTwvZGl2PgogIDxmb3JtIGlkPSJjb2RlRm9ybSIgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48bGFiZWw+2KPZiCDYp9mD2KrY',
'qCDYp9mE2LHZgtmFIC8g2KfZhNmD2YjYr9iMINij2Ygg2KfYs9iq2K7Yr9mFINmC2KfYsdimINin2YTYqNin2LHZg9mI2K88aW5wdXQgaWQ9ImNvZGUiIGxp',
'c3Q9ImFsbEl0ZW1zIiBhdXRvY29tcGxldGU9Im9mZiI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJidG4iPtio2K3YqzwvYnV0dG9uPjwvZm9ybT4ke2l0ZW1M',
'aXN0KCl9PC9kaXY+CiAgPGRpdiBjbGFzcz0iY2FyZCI+JHtpP2A8aDI+PGJkaT4ke2VzYyhpLm5hbWUpfTwvYmRpPjwvaDI+PHAgY2xhc3M9Im11dCIgZGly',
'PSJsdHIiPiR7ZXNjKGkuaWQpfSDCtyAke2VzYyhpLmNvZGUpfTwvcD48cD7Yp9mE2YXZiNmC2Lk6IDxiZGk+JHtlc2MoKHVpLmN3aD09PSdBQkVTTyc/aS5s',
'b2NBOmkubG9jQil8fCfYutmK2LEg2YXYs9is2YQnKX08L2JkaT48YnI+2LHYtdmK2K8g2KfZhNmG2LjYp9mFINmB2YogJHt1aS5jd2h9OiA8YiBzdHlsZT0i',
'Zm9udC1zaXplOjI2cHgiPiR7Zm10KGF2KGkuaWQsdWkuY3doKSl9PC9iPiAke2VzYyhpLnVuaXQpfTwvcD48Zm9ybSBpZD0iY291bnRGb3JtIiBjbGFzcz0i',
'Zm9ybSIgZGF0YS1zeXM9IiR7YXYoaS5pZCx1aS5jd2gpfSI+JHtmaWVsZCgnYWN0dWFsJywn2KfZhNi52K/YryDYp9mE2YHYudmE2YonLCcnLCdudW1iZXIn',
'LCdtaW49IjAiIHN0ZXA9ImFueSIgcmVxdWlyZWQgaW5wdXRtb2RlPSJkZWNpbWFsIicpfSR7cGVyc29uKCd3aG8nLCfYp9mE2YLYp9im2YUg2KjYp9mE2KzY',
'sdivJywnV2FyZWhvdXNlIFRlYW0nLHVpLndobyl9PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2KfYudiq2YXYp9ivINin2YTYrNix2K88L2J1dHRvbj48L2Zv',
'cm0+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDoxMHB4Ij48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJ0eGZvciIgZGF0YS1pZD0i',
'JHtlc2MoaS5pZCl9Ij7Ytdix2YEg2KPZiCDYp9iz2KrZhNin2YUg2YfYsNinINin2YTYtdmG2YE8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEt',
'aXRlbT0iJHtlc2MoaS5pZCl9Ij7YqtmB2KfYtdmK2YTZhzwvYnV0dG9uPjwvZGl2PmA6JzxoMj7Yp9mE2LXZhtmBINin2YTZhdmF2LPZiNitPC9oMj48cCBj',
'bGFzcz0ibXV0Ij7Yp9mF2LPYrSDZg9mI2K8g2KfZhNi12YbZgSDZhNmK2LjZh9ixINix2LXZitiv2Ycg2YjZhdmI2YLYudmH2Iwg2KvZhSDYs9is2ZHZhCDY',
'p9mE2LnYr9ivINin2YTZgdi52YTZii48L3A+J308L2Rpdj48L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0',
'aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbiI+PGgyPtis2YTYs9ipINin2YTYrNix2K8gKCR7T2JqZWN0LmtleXModWkuZG9uZSkubGVuZ3RofSk8L2gyPjxi',
'dXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InJlc2V0Ij7YqNiv2KEg2KzZhNiz2Kkg2KzYr9mK2K/YqTwvYnV0dG9uPjwvZGl2PiR7dGFibGUoWyfYp9mE',
'2LXZhtmBJywn2KfZhNmF2K7YstmGJywn2KfZhNmG2LjYp9mFJywn2KfZhNmB2LnZhNmKJywn2KfZhNmB2LHZgiddLHJvd3MsJ9mE2YUg2YrYqtmFINis2LHY',
'ryDYo9mKINi12YbZgSDYqNi52K8nKX08L2Rpdj5gOwp9OwpmdW5jdGlvbiBmb3VuZCh0KXtkaXJ0eT1mYWxzZTtpZigvXkJFTkJBTlx8VE9PTFx8L2kudGVz',
'dChTdHJpbmcodCkudHJpbSgpKXx8KC9eVC1cZCskL2kudGVzdChTdHJpbmcodCkudHJpbSgpKSYmZXh0cmEudGNhdC5zb21lKHU9PnUubm8udG9Mb3dlckNh',
'c2UoKT09PVN0cmluZyh0KS50cmltKCkudG9Mb3dlckNhc2UoKSkpKXt0Y0ZvdW5kKHQpO3JldHVybn1jb25zdCBpPWZpbmRJdGVtKHQpO2lmKCFpKXt0b2Fz',
'dCgn2YTYpyDZitmI2KzYryDYtdmG2YEg2KjYp9mE2YPZiNivICcrU3RyaW5nKHQpLnNsaWNlKDAsNDApKTtyZXR1cm59c3RvcENhbSgpO3VpLmN1cj1pLmlk',
'O25hdmlnYXRvci52aWJyYXRlPy4oODApO3JlbmRlcigpOyQoJyNhY3R1YWwsW25hbWU9YWN0dWFsXScpPy5mb2N1cygpfQpmdW5jdGlvbiBzdG9wQ2FtKCl7',
'c3RyZWFtPy5nZXRUcmFja3MoKS5mb3JFYWNoKHQ9PnQuc3RvcCgpKTtzdHJlYW09bnVsbH0KY29uc3QgY3Y9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnY2Fu',
'dmFzJyksY3g9Y3YuZ2V0Q29udGV4dCgnMmQnLHt3aWxsUmVhZEZyZXF1ZW50bHk6dHJ1ZX0pOwpmdW5jdGlvbiBkZWNvZGUoc3JjLHcsaCxtYXgpe2NvbnN0',
'IGs9TWF0aC5taW4oMSxtYXgvTWF0aC5tYXgodyxoKSk7Y3Yud2lkdGg9dyprfDA7Y3YuaGVpZ2h0PWgqa3wwO2N4LmRyYXdJbWFnZShzcmMsMCwwLGN2Lndp',
'ZHRoLGN2LmhlaWdodCk7Y29uc3QgZD1jeC5nZXRJbWFnZURhdGEoMCwwLGN2LndpZHRoLGN2LmhlaWdodCk7cmV0dXJuIHdpbmRvdy5qc1FSP2pzUVIoZC5k',
'YXRhLGQud2lkdGgsZC5oZWlnaHQpPy5kYXRhOm51bGx9CmFzeW5jIGZ1bmN0aW9uIHN0YXJ0Q2FtKCl7CiAgdHJ5e3N0cmVhbT1hd2FpdCBuYXZpZ2F0b3Iu',
'bWVkaWFEZXZpY2VzLmdldFVzZXJNZWRpYSh7dmlkZW86e2ZhY2luZ01vZGU6J2Vudmlyb25tZW50J319KTtjb25zdCB2PSQoJyN2aWRlbycpO3Yuc3JjT2Jq',
'ZWN0PXN0cmVhbTt2LmhpZGRlbj1mYWxzZTskKCcjY2FtTXNnJykuaGlkZGVuPXRydWU7YXdhaXQgdi5wbGF5KCk7CiAgICBjb25zdCB0aWNrPSgpPT57aWYo',
'IXN0cmVhbXx8IXYuaXNDb25uZWN0ZWQpcmV0dXJuIHN0b3BDYW0oKTtpZih2LnZpZGVvV2lkdGgpe2NvbnN0IHQ9ZGVjb2RlKHYsdi52aWRlb1dpZHRoLHYu',
'dmlkZW9IZWlnaHQsODAwKTtpZih0KXJldHVybiBmb3VuZCh0KX1yZXF1ZXN0QW5pbWF0aW9uRnJhbWUodGljayl9O3RpY2soKTsKICB9Y2F0Y2goZSl7Y29u',
'c3QgbT0kKCcjY2FtTXNnJyk7aWYobSltLnRleHRDb250ZW50PSfYp9mE2YPYp9mF2YrYsdinINin2YTZhdio2KfYtNix2Kkg2LrZitixINmF2KrYp9it2Kkg',
'2YfZhtinLiDYp9iz2KrYrtiv2YUg2LLYsSDCq9i12YjZkdixINmD2YjYryBRUsK7Lid9Cn0KZnVuY3Rpb24gc2hvdChmaWxlKXtjb25zdCBpbWc9bmV3IElt',
'YWdlKCksdXJsPVVSTC5jcmVhdGVPYmplY3RVUkwoZmlsZSk7aW1nLm9ubG9hZD0oKT0+e2NvbnN0IHQ9ZGVjb2RlKGltZyxpbWcud2lkdGgsaW1nLmhlaWdo',
'dCwxNDAwKXx8ZGVjb2RlKGltZyxpbWcud2lkdGgsaW1nLmhlaWdodCw3MDApO1VSTC5yZXZva2VPYmplY3RVUkwodXJsKTt0P2ZvdW5kKHQpOnRvYXN0KCfZ',
'hNmFINij2KrYudix2YEg2LnZhNmJINin2YTZg9mI2K8uINmC2LHZkdioINin2YTZg9in2YXZitix2Kcg2YjYtdmI2ZHYsSDZgdmKINil2LbYp9ih2Kkg2KPZ',
'iNi22K0nKX07aW1nLm9uZXJyb3I9KCk9PnRvYXN0KCfYqti52LDYsSDZgdiq2K0g2KfZhNi12YjYsdipJyk7aW1nLnNyYz11cmx9CgovKiAtLS0tLS0tLS0t',
'IHN0b2NrIHN0YXR1cywgbG9nLCByZXBvcnQsIHRvb2xzIC0tLS0tLS0tLS0gKi8KZnVuY3Rpb24gc3RvY2tUYWJsZSgpewogIGNvbnN0IEw9W107Zm9yKGNv',
'bnN0IGkgb2YgSVRFTVMpaWYobWF0Y2goaSx1aS5xKSlmb3IoY29uc3QgdyBvZiBXSCl7aWYoZmlsdGVyJiZ3IT09ZmlsdGVyKWNvbnRpbnVlO2NvbnN0IHM9',
'U1RbaS5pZCsnfCcrd107aWYodWkuc3RhdHVzP3N0YXR1cyhpLHcpPT09dWkuc3RhdHVzOnRydWUpTC5wdXNoKFtpLHcsc10pfQogIGNvbnN0IHBnPXBhZ2Vy',
'KEwubGVuZ3RoLDQwKTsKICByZXR1cm4gdGFibGUoWyfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZhdiu2LLZhicsJ9mF2KrYp9itJywn2KrYrdiq',
'INin2YTZgdit2LUnLCfYqtit2Kog2KfZhNil2LXZhNin2K0nLCfYqtin2YTZgScsJ9il2KzZhdin2YTZiiDZgdi52YTZiicsJ9in2YTYrdin2YTYqSddLEwu',
'c2xpY2UodWkucGFnZSo0MCx1aS5wYWdlKjQwKzQwKS5tYXAoKFtpLHcsc10pPT5gPHRyPjx0ZD4ke2l0ZW1MaW5rKGkuaWQpfTwvdGQ+PHRkIGNsYXNzPSJ3',
'cmFwIj48YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC90ZD48dGQ+JHt3fTwvdGQ+PHRkPjxiPiR7Zm10KHMuYXYpfTwvYj48L3RkPjx0ZD4ke2ZtdChzLmlu',
'c3ApfTwvdGQ+PHRkPiR7Zm10KHMucmVwKX08L3RkPjx0ZD4ke2ZtdChzLmRhbSl9PC90ZD48dGQ+JHtmbXQocy5hditzLmluc3Arcy5yZXArcy5kYW0pfTwv',
'dGQ+PHRkPiR7cGlsbChzdGF0dXMoaSx3KSl9PC90ZD48L3RyPmApLmpvaW4oJycpKStwZzsKfQpWSUVXUy5zdG9jaz0oKT0+YDxkaXYgY2xhc3M9ImNhcmQi',
'PjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206MTBweCI+PGxhYmVsPtio2K3YqzxpbnB1dCBpZD0icSIgdmFsdWU9IiR7ZXNjKHVpLnEp',
'fSI+PC9sYWJlbD48bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDE1MHB4Ij7Yp9mE2YXYrtiy2YYke3doU2VsKCdmaWx0ZXInLGZpbHRlcix0cnVlKX08L2xhYmVs',
'PjxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTUwcHgiPtin2YTYrdin2YTYqTxzZWxlY3QgaWQ9InN0YXR1cyI+PG9wdGlvbiB2YWx1ZT0iIj7Yp9mE2YPZhDwv',
'b3B0aW9uPiR7T2JqZWN0LmVudHJpZXMoU05BTUUpLm1hcCgoW2ssdl0pPT5gPG9wdGlvbiB2YWx1ZT0iJHtrfSIgJHt1aS5zdGF0dXM9PT1rPydzZWxlY3Rl',
'ZCc6Jyd9PiR7dn08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPjwvZGl2PjxkaXYgaWQ9Imxpc3QiPiR7c3RvY2tUYWJsZSgpfTwvZGl2',
'PjwvZGl2PmA7CmZ1bmN0aW9uIGxvZ1RhYmxlKCl7CiAgY29uc3QgcT11aS5oaXN0US50b0xvd2VyQ2FzZSgpLEw9Wy4uLlRYLC4uLmhpc3Quc2xpY2UoKS5y',
'ZXZlcnNlKCksLi4uUEFTVC5zbGljZSgpLnJldmVyc2UoKV0uZmlsdGVyKG09PiFxfHxbbS5kYXRlLHRuYW1lKG0udHlwZSksbS50eXBlLG0ud2gsbS5pdGVt',
'LEJZW20uaXRlbV0/LmNvZGUsQllbbS5pdGVtXT8ubmFtZSxtLnJlZixtLnJlY3YsbS5sb2MsbS5zZXJpYWxdLmpvaW4oJyAnKS50b0xvd2VyQ2FzZSgpLmlu',
'Y2x1ZGVzKHEpKSxwZz1wYWdlcihMLmxlbmd0aCw0MCk7CiAgcmV0dXJuIHRhYmxlKFsn2KfZhNiq2KfYsdmK2K4nLCfYp9mE2K3YsdmD2KknLCfYp9mE2YXY',
'rtiy2YYnLCfYp9mE2LXZhtmBJywn2KfZhNmI2LXZgScsJ9in2YTZg9mF2YrYqScsJ9ix2YLZhSDYp9mE2KXYsNmGJywn2KfZhNmF2LPYqtmE2YUnLCfYp9mE',
'2YXZiNmC2LknLCfYp9mE2LPZitix2YrYp9mEJywn2LPYrNmR2YTZh9inJywn2KfZhNiq2K3ZgtmCJ10sTC5zbGljZSh1aS5wYWdlKjQwLHVpLnBhZ2UqNDAr',
'NDApLm1hcChtPT57Y29uc3QgYz1tLmhpc3Q/Jyc6Y2hlY2sobSksc2lnbmVkPVN0cmluZyhtLndzaWcpLnN0YXJ0c1dpdGgoJ1llcycpJiZTdHJpbmcobS5l',
'c2lnKS5zdGFydHNXaXRoKCdZZXMnKSxjYW5TaWduPVsnYWRtaW4nLCdrZWVwZXInLCdlbGVjdHJpY2FsJ10uaW5jbHVkZXMoQkJVLnVzZXIoKT8ucm9sZSks',
'Y2FuRWRpdD1CQlUuY2FuKCd3cml0ZScpJiYoIW5lZWRTaWduKG0pfHwhc2lnbmVkKTtyZXR1cm4gYDx0cj48dGQ+JHtlc2MobS5kYXRlKX08L3RkPjx0ZD4k',
'e3RuYW1lKG0udHlwZSl9PC90ZD48dGQ+JHtlc2MobS53aHx8J+KAlCcpfTwvdGQ+PHRkPiR7aXRlbUxpbmsobS5pdGVtKX08L3RkPjx0ZCBjbGFzcz0id3Jh',
'cCI+PGJkaT4ke2VzYyhCWVttLml0ZW1dPy5uYW1lKX08L2JkaT48L3RkPjx0ZD4ke2ZtdChtLnF0eSl9PC90ZD48dGQ+JHtlc2MobS5yZWYpfTwvdGQ+PHRk',
'PiR7ZXNjKG0ucmVjdnx8JycpfTwvdGQ+PHRkPiR7ZXNjKG0ubG9jKX08L3RkPjx0ZD4ke2VzYyhtLnNlcmlhbCl9PC90ZD48dGQ+JHttLmJ5P2A8YmRpPiR7',
'ZXNjKG0uYnkpfTwvYmRpPiR7bS50cz9gPGRpdiBjbGFzcz0ibXV0IiBzdHlsZT0iZm9udC1zaXplOjExcHgiPiR7ZXNjKG0udHMpfTwvZGl2PmA6Jyd9YDon',
'PHNwYW4gY2xhc3M9Im11dCI+4oCUPC9zcGFuPid9PC90ZD48dGQ+JHttLmhpc3Q/JzxzcGFuIGNsYXNzPSJtdXQiPtiz2KzZhCAyMDI2PC9zcGFuPic6YCR7',
'Yz9gPGJ1dHRvbiBjbGFzcz0icGlsbCB3YXJuIiBzdHlsZT0iYm9yZGVyOjA7Y3Vyc29yOnBvaW50ZXIiIGRhdGEtZml4PSIke2VzYyhtLmlkKX0iPiR7Y308',
'L2J1dHRvbj5gOic8c3BhbiBjbGFzcz0icGlsbCBvayI+2LPZhNmK2YU8L3NwYW4+J30ke20uc2hlZXQ/KEdTPyhjYW5FZGl0P2AgPGJ1dHRvbiBjbGFzcz0i',
'YnRuIiBkYXRhLWZpeD0iJHtlc2MobS5pZCl9Ij7Yqti52K/ZitmEPC9idXR0b24+YDonJyk6JyA8c3BhbiBjbGFzcz0ibXV0Ij7ZhdmGINin2YTYtNmK2Ko8',
'L3NwYW4+Jyk6YCR7Y2FuRWRpdD9gPGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWZpeD0iJHtlc2MobS5pZCl9Ij7Yqti52K/ZitmEPC9idXR0b24+YDonJ30g',
'JHtzaWduZWR8fCFuZWVkU2lnbihtKXx8IWNhblNpZ24/Jyc6YCA8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtc2lnbj0iJHtlc2MobS5pZCl9Ij4ke0JCVS51',
'c2VyKCk/LnJvbGU9PT0nZWxlY3RyaWNhbCc/J9in2LnYqtmF2KfYryDYp9mE2YPZh9ix2KjYp9ihJzon2KfYs9iq2YPZhdin2YQg2KfZhNiq2YjZgtmK2Lkn',
'fTwvYnV0dG9uPmB9ICR7QkJVLnVzZXIoKT8ucm9sZT09PSdhZG1pbic/YDxidXR0b24gY2xhc3M9ImJ0biBiYWQiIGRhdGEtdm9pZD0iJHtlc2MobS5pZCl9',
'Ij7YpdmE2LrYp9ihPC9idXR0b24+YDonJ31gfWB9PC90ZD48L3RyPmB9KS5qb2luKCcnKSkrcGc7Cn0KVklFV1MubG9nPSgpPT5gPGRpdiBjbGFzcz0iY2Fy',
'ZCI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij48bGFiZWw+2KjYrdirINio2KfZhNi12YbZgSDYo9mIINix2YLZhSDYp9mE',
'2KXYsNmGINij2Ygg2KfZhNmF2LPYqtmE2YUg2KPZiCDYp9mE2YXZiNmC2Lkg2KPZiCDYp9mE2LPZitix2YrYp9mEPGlucHV0IGlkPSJoaXN0USIgdmFsdWU9',
'IiR7ZXNjKHVpLmhpc3RRKX0iPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY3N2TG9nIj7Yqti12K/ZitixINin2YTYs9is2YQ8L2J1',
'dHRvbj48L2Rpdj48ZGl2IGlkPSJsaXN0Ij4ke2xvZ1RhYmxlKCl9PC9kaXY+PC9kaXY+YDsKZnVuY3Rpb24gcmVwb3J0KCl7CiAgY29uc3QgeT11aS5tb250',
'aC5zbGljZSgwLDQpLG1vPSt1aS5tb250aC5zbGljZSg1KSxhZ2c9e307CiAgZm9yKGNvbnN0IG0gb2YgbW92ZXMoKSl7aWYodWkucmVwV2gmJm0ud2ghPT11',
'aS5yZXBXaCljb250aW51ZTtpZihtLnR5cGUhPT0nSXNzdWUnJiZtLnR5cGUhPT0nUmV0dXJuIHRvIFN0b2NrJyljb250aW51ZTtpZighbS5kYXRlLnN0YXJ0',
'c1dpdGgoeSl8fG0uZGF0ZS5zbGljZSgwLDcpPnVpLm1vbnRoKWNvbnRpbnVlO2NvbnN0IGE9YWdnW20uaXRlbV18fChhZ2dbbS5pdGVtXT17aXNzOjAscmV0',
'OjAseXRkOjB9KSxxPW51bShtLnF0eSk7YS55dGQrPW0udHlwZT09PSdJc3N1ZSc/cTotcTtpZihtLmRhdGUuc3RhcnRzV2l0aCh1aS5tb250aCkpbS50eXBl',
'PT09J0lzc3VlJz9hLmlzcys9cTphLnJldCs9cX0KICByZXR1cm4gT2JqZWN0LmVudHJpZXMoYWdnKS5maWx0ZXIoKFtpZF0pPT5CWVtpZF0pLm1hcCgoW2lk',
'LGFdKT0+e2NvbnN0IGk9QllbaWRdLGF2Zz1hLnl0ZC9tbyxzdD1hdihpZCx1aS5yZXBXaCksY292ZXI9YXZnPjA/c3QvYXZnOm51bGw7cmV0dXJue2ksLi4u',
'YSxuZXQ6YS5pc3MtYS5yZXQsYXZnLHN0LGNvdmVyLGZsYWc6YXZnPD0wPycnOnN0PD0wPyfYp9i32YTYqCDZgdmI2LHZi9inJzpjb3ZlcjxMRUFEPyfYp9i3',
'2YTYqCDZgtix2YrYqNmL2KcnOicnfX0pLnNvcnQoKGEsYik9PmIubmV0LWEubmV0fHxiLnl0ZC1hLnl0ZCk7Cn0KVklFV1MucmVwPSgpPT57CiAgY29uc3Qg',
'Uj1yZXBvcnQoKSxzdW09az0+Ui5yZWR1Y2UoKHMscik9PnMrcltrXSwwKSxyZT1SLmZpbHRlcihyPT5yLmZsYWcpLmxlbmd0aCxwZz1wYWdlcihSLmxlbmd0',
'aCwzMCk7CiAgcmV0dXJuIGA8ZGl2IGNsYXNzPSJjYXJkIGdyaWQiPjxkaXYgY2xhc3M9InJvdyI+PGxhYmVsPtin2YTYtNmH2LE8aW5wdXQgdHlwZT0ibW9u',
'dGgiIGlkPSJtb250aCIgdmFsdWU9IiR7ZXNjKHVpLm1vbnRoKX0iPjwvbGFiZWw+PGxhYmVsPtin2YTZhdiu2LLZhiR7d2hTZWwoJ3JlcFdoJyx1aS5yZXBX',
'aCx0cnVlKX08L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNzdlJlcCI+2KrYtdiv2YrYsSDYp9mE2KrZgtix2YrYsTwvYnV0dG9uPjwv',
'ZGl2PjwvZGl2PgogIDxkaXYgY2xhc3M9ImdyaWQgZzQiPiR7W1sn2KXYrNmF2KfZhNmKINin2YTYtdix2YEnLHN1bSgnaXNzJyldLFsn2YXYsdiq2KzYudin',
'2Kog2LXYp9mE2K3YqScsc3VtKCdyZXQnKV0sWyfYtdin2YHZiiDZhdmG2LAg2KjYr9in2YrYqSDYp9mE2LPZhtipJyxzdW0oJ3l0ZCcpXSxbJ9ij2LXZhtin',
'2YEg2KrYrdiq2KfYrCDYt9mE2KgnLHJlXV0ubWFwKChbbCx2XSk9PmA8ZGl2IGNsYXNzPSJjYXJkIGtwaSI+PHNwYW4+JHtsfTwvc3Bhbj48Yj4ke2ZtdCh2',
'KX08L2I+PC9kaXY+YCkuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0iY2FyZCI+JHt0YWJsZShbJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2LXY',
'sdmBINin2YTYtNmH2LEnLCfZhdix2KrYrNi5Jywn2LXYp9mB2YonLCfZhdmG2LAg2KjYr9in2YrYqSDYp9mE2LPZhtipJywn2KfZhNmF2KrZiNiz2Lcg2KfZ',
'hNi02YfYsdmKJywn2KfZhNix2LXZitivJywn2LTZh9mI2LEg2KfZhNiq2LrYt9mK2KknLCfYqtmG2KjZitmHINin2YTYt9mE2KgnXSxSLnNsaWNlKHVpLnBh',
'Z2UqMzAsdWkucGFnZSozMCszMCkubWFwKHI9PmA8dHI+PHRkPiR7aXRlbUxpbmsoci5pLmlkKX08L3RkPjx0ZCBjbGFzcz0id3JhcCI+PGJkaT4ke2VzYyhy',
'LmkubmFtZSl9PC9iZGk+PC90ZD48dGQ+JHtmbXQoci5pc3MpfTwvdGQ+PHRkPiR7Zm10KHIucmV0KX08L3RkPjx0ZD48Yj4ke2ZtdChyLm5ldCl9PC9iPjwv',
'dGQ+PHRkPiR7Zm10KHIueXRkKX08L3RkPjx0ZD4ke2ZtdChyLmF2Zyl9PC90ZD48dGQ+JHtmbXQoci5zdCl9PC90ZD48dGQ+JHtyLmNvdmVyPT1udWxsPyfi',
'gJQnOmZtdChNYXRoLnJvdW5kKHIuY292ZXIqMTApLzEwKX08L3RkPjx0ZD4ke3IuZmxhZz9gPHNwYW4gY2xhc3M9InBpbGwgbG93Ij4ke3IuZmxhZ308L3Nw',
'YW4+YDonJ308L3RkPjwvdHI+YCkuam9pbignJyksJ9mE2Kcg2YrZiNis2K8g2LXYsdmBINij2Ygg2KfYsdiq2KzYp9i5INmB2Yog2YfYsNmHINin2YTZgdiq',
'2LHYqScpfSR7cGd9PHAgY2xhc3M9Im11dCI+2LXYp9mB2Yog2KfZhNin2LPYqtmH2YTYp9mDID0g2KfZhNi12LHZgSDiiJIg2KfZhNmF2LHYqtis2Lkg2KfZ',
'hNi12KfZhNitLiDCq9in2LfZhNioINmC2LHZitio2YvYp8K7INi52YbYr9mF2Kcg2KrYuti32Yog2KfZhNmD2YXZitipINij2YLZhCDZhdmGICR7TEVBRH0g',
'2LTZh9ixICjZhdiv2Kkg2KfZhNiq2YjYsdmK2K8g2KfZhNmF2YHYqtix2LbYqSDZgdmKINin2YTYtNmK2KopLjwvcD48L2Rpdj5gOwp9OwpWSUVXUy50b29s',
'cz0oKT0+YDxkaXYgY2xhc3M9ImNhcmQgZ3JpZCI+PGgyPtiq2LPZhNmK2YUg2LnZh9iv2Kk8L2gyPjxmb3JtIGlkPSJ0b29sRm9ybSIgY2xhc3M9ImZvcm0i',
'PiR7ZmllbGQoJ2NvZGUnLCfZg9mI2K8g2KfZhNij2K/Yp9ipJyx1aS50cHJlPy5jb2RlfHwnJywndGV4dCcsJ2xpc3Q9InRjb2RlcyInKX0ke3RjRGF0YWxp',
'c3QoKX0ke2ZpZWxkKCduYW1lJywn2KfZhNij2K/Yp9ipIC8g2KfZhNis2YfYp9iyJyx1aS50cHJlPy5uYW1lfHwnJywndGV4dCcsJ3JlcXVpcmVkJyl9JHtm',
'aWVsZCgnc2VyaWFsJywn2KfZhNix2YLZhSDYp9mE2KrYs9mE2LPZhNmKJywnJyl9JHtwZXJzb24oJ3dobycsJ9in2YTZhdiz2KrZhNmFJywnRWxlY3RyaWNh',
'bCBUZWFtJyl9PGxhYmVsPtin2YTZhdiu2LLZhiR7d2hTZWwoJ3doJywnQUJFU08nKX08L2xhYmVsPiR7ZmllbGQoJ2RhdGUnLCfYqtin2LHZitiuINin2YTY',
'tdix2YEnLHRvZGF5KCksJ2RhdGUnLCdyZXF1aXJlZCcpfSR7ZmllbGQoJ2R1ZScsJ9mF2YjYudivINin2YTYpdix2KzYp9i5INin2YTZhdiq2YjZgti5Jywn',
'JywnZGF0ZScpfSR7ZmllbGQoJ3JlZicsJ9ix2YLZhSDYp9mE2KXYsNmGJywnJyl9PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2KrYs9is2YrZhCDYp9mE2LnZ',
'h9iv2Kk8L2J1dHRvbj48L2Zvcm0+PC9kaXY+CjxkaXYgY2xhc3M9ImNhcmQiPiR7dGFibGUoWyfYp9mE2KPYr9in2KknLCfYp9mE2LPZitix2YrYp9mEJywn',
'2KfZhNmF2LPYqtmE2YUnLCfYp9mE2YXYrtiy2YYnLCfYqtin2LHZitiuINin2YTYtdix2YEnLCfYp9mE2YXYr9ipINio2KfZhNij2YrYp9mFJywn2KfZhNit',
'2KfZhNipJywnJ10sWy4uLmV4dHJhLnRvb2xzXS5zb3J0KChhLGIpPT5iLmRhdGUubG9jYWxlQ29tcGFyZShhLmRhdGUpKS5tYXAodD0+e2NvbnN0IGRheXM9',
'TWF0aC5yb3VuZCgobmV3IERhdGUodC5iYWNrfHx0b2RheSgpKS1uZXcgRGF0ZSh0LmRhdGUpKS84NjRlNSksbGF0ZT0hdC5iYWNrJiZ0LmR1ZSYmdC5kdWU8',
'dG9kYXkoKTtyZXR1cm4gYDx0cj48dGQ+PGJkaT4ke2VzYyh0Lm5hbWUpfTwvYmRpPiA8c3BhbiBjbGFzcz0ibXV0Ij4ke2VzYyh0LmNvZGUpfTwvc3Bhbj48',
'L3RkPjx0ZD4ke2VzYyh0LnNlcmlhbCl9PC90ZD48dGQ+JHtlc2ModC53aG8pfTwvdGQ+PHRkPiR7ZXNjKHQud2gpfTwvdGQ+PHRkPiR7ZXNjKHQuZGF0ZSl9',
'PC90ZD48dGQ+JHtkYXlzfTwvdGQ+PHRkPjxzcGFuIGNsYXNzPSJwaWxsICR7dC5iYWNrPydvayc6bGF0ZT8nbG93Jzond2Fybid9Ij4ke3QuYmFjaz8n2LHY',
'rNi52KogJytlc2ModC5iYWNrKTpsYXRlPyfZhdiq2KPYrtix2KknOifZgdmKINin2YTYudmH2K/YqSd9PC9zcGFuPjwvdGQ+PHRkPiR7dC5iYWNrPycnOmA8',
'YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYmFjaz0iJHtlc2ModC5pZCl9Ij7Yp9iz2KrZhNin2YU8L2J1dHRvbj5gfTwvdGQ+PC90cj5gfSkuam9pbignJyks',
'J9mE2Kcg2KrZiNis2K8g2LnZh9ivINmF2LPYrNmE2Kkg2KjYudivJyl9PC9kaXY+YDsKCi8qIC0tLS0tLS0tLS0gdG9vbHMgY2F0YWxvZyAo2KzYsdivINin',
'2YTYudiv2KkpIC0tLS0tLS0tLS0gKi8KY29uc3QgdGNObz0oKT0+J1QtJytTdHJpbmcoTWF0aC5tYXgoMCwuLi5leHRyYS50Y2F0Lm1hcCh1PT5wYXJzZUlu',
'dChTdHJpbmcodS5ubykucmVwbGFjZSgvXEQvZywnJykpfHwwKSkrMSkucGFkU3RhcnQoNCwnMCcpOwpjb25zdCB0Y1BheT11PT4nQkVOQkFOfFRPT0x8Jyt1',
'Lm5vOwpjb25zdCB0Y091dD11PT5leHRyYS50b29scy5maW5kKHQ9PnQuY29kZT09PXUubm8mJiF0LmJhY2spOwpjb25zdCB0Y1VuaXRzPSgpPT5leHRyYS50',
'Y2F0LnNsaWNlKCkuc29ydCgoYSxiKT0+U3RyaW5nKGEuaXRlbSkubG9jYWxlQ29tcGFyZShTdHJpbmcoYi5pdGVtKSwnYXInKXx8U3RyaW5nKGEubm8pLmxv',
'Y2FsZUNvbXBhcmUoU3RyaW5nKGIubm8pKSk7CmNvbnN0IHRjTWF0Y2g9KHUscSk9PiFxfHxbdS5ubyx1Lml0ZW0sdS5tb2RlbCx1LmxvYyx1LmNvbnRlbnRz',
'LHUubm90ZXMsdS5jb25kXS5qb2luKCcgJykudG9Mb3dlckNhc2UoKS5pbmNsdWRlcyhTdHJpbmcocSkudG9Mb3dlckNhc2UoKSk7CmNvbnN0IHRjUGllY2Vz',
'PXU9PihudW0odS5waWVjZXMpfHwxKSoobnVtKHUucXR5KXx8MSk7CmZ1bmN0aW9uIHRjVGFibGUoKXsKICBjb25zdCBhbGw9dGNVbml0cygpLEw9YWxsLmZp',
'bHRlcih1PT50Y01hdGNoKHUsdWkudHEpKSxwZz1wYWdlcihMLmxlbmd0aCwzMCk7CiAgY29uc3QgVD17aXRlbXM6bmV3IFNldChMLm1hcCh1PT51Lml0ZW0p',
'KS5zaXplLHVuaXRzOkwubGVuZ3RoLHBpZWNlczpMLnJlZHVjZSgocyx1KT0+cyt0Y1BpZWNlcyh1KSwwKSxvdXQ6TC5maWx0ZXIodGNPdXQpLmxlbmd0aH07',
'CiAgbGV0IGxhc3Q9bnVsbDsKICBjb25zdCBib2R5PUwuc2xpY2UodWkucGFnZSozMCx1aS5wYWdlKjMwKzMwKS5tYXAodT0+ewogICAgbGV0IGg9Jyc7aWYo',
'dS5pdGVtIT09bGFzdCl7bGFzdD11Lml0ZW07Y29uc3QgZz1hbGwuZmlsdGVyKHg9PnguaXRlbT09PXUuaXRlbSk7aD1gPHRyIGNsYXNzPSJncnAiPjx0ZCBj',
'b2xzcGFuPSI3Ij48Yj48YmRpPiR7ZXNjKHUuaXRlbSl9PC9iZGk+PC9iPiA8c3BhbiBjbGFzcz0ibXV0Ij7CtyAke2cubGVuZ3RofSDYt9mC2YUgLyDZiNit',
'2K/YqSDCtyAke2cucmVkdWNlKChzLHgpPT5zK3RjUGllY2VzKHgpLDApfSDZgti32LnYqTwvc3Bhbj48L3RkPjwvdHI+YH0KICAgIGNvbnN0IG89dGNPdXQo',
'dSk7CiAgICByZXR1cm4gaCtgPHRyPjx0ZCBkaXI9Imx0ciI+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXRjdmlldz0iJHtlc2ModS5pZCl9Ij4ke2VzYyh1',
'Lm5vKX08L2J1dHRvbj48L3RkPjx0ZCBjbGFzcz0id3JhcCI+PGJkaT4ke2VzYyh1Lm1vZGVsfHwn4oCUJyl9PC9iZGk+PC90ZD48dGQ+JHtlc2ModS5waWVj',
'ZXMpfTwvdGQ+PHRkPiR7ZXNjKHUucXR5KX08L3RkPjx0ZD48YmRpPiR7ZXNjKHUubG9jKX08L2JkaT48L3RkPjx0ZD4ke2VzYyh1LmNvbmQpfTwvdGQ+PHRk',
'PjxzcGFuIGNsYXNzPSJwaWxsICR7bz8nd2Fybic6J29rJ30iPiR7bz8n2YXYuSAnK2VzYyhvLndobyk6J9mF2KrYp9itJ308L3NwYW4+PC90ZD48L3RyPmB9',
'KS5qb2luKCcnKTsKICByZXR1cm4gYDxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206OHB4Ij48c3BhbiBjbGFzcz0icGlsbCI+JHtULml0',
'ZW1zfSDYtdmG2YE8L3NwYW4+PHNwYW4gY2xhc3M9InBpbGwiPiR7VC51bml0c30g2LfZgtmFIC8g2YjYrdiv2Kk8L3NwYW4+PHNwYW4gY2xhc3M9InBpbGwi',
'PiR7VC5waWVjZXN9INmC2LfYudipPC9zcGFuPjxzcGFuIGNsYXNzPSJwaWxsIHdhcm4iPiR7VC5vdXR9INmB2Yog2KfZhNi52YfYr9ipPC9zcGFuPjwvZGl2',
'PmArdGFibGUoWyfYp9mE2YPZiNivJywn2KfZhNi32YLZhSAvINin2YTZhtmI2LknLCfYudiv2K8g2KfZhNmC2LfYuScsJ9in2YTYudiv2K8nLCfYp9mE2YXZ',
'iNmC2LknLCfYp9mE2K3Yp9mE2KknLCfYp9mE2KrZiNmB2LEnXSxib2R5LCfZhNinINiq2YjYrNivINi52K/YqSDYqNi52K8uINin2LPYqtmI2LHYr9mKINin',
'2YTZgtin2KbZhdipINij2Ygg2KPYttmK2YHZiiDYt9mC2YUnKStwZzsKfQpWSUVXUy50Y2F0PSgpPT5gPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBjbGFzcz0i',
'cm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij48bGFiZWwgc3R5bGU9ImZsZXg6MiAxIDIyMHB4Ij7YqNit2Ksg2KjYp9mE2YPZiNivINij2Ygg2KfZ',
'hNi12YbZgSDYo9mIINin2YTZhtmI2Lkg2KPZiCDYp9mE2YXZiNmC2Lk8aW5wdXQgaWQ9InRxIiB2YWx1ZT0iJHtlc2ModWkudHEpfSI+PC9sYWJlbD48bGFi',
'ZWwgY2xhc3M9ImJ0biBwcmkiIHN0eWxlPSJmbGV4OjAgMCBhdXRvO2ZvbnQtc2l6ZToxNHB4O2NvbG9yOnZhcigtLWFjY2ZnKSI+8J+TtyDYtdmI2ZHYsSBR',
'UjxpbnB1dCBpZD0ic2hvdCIgdHlwZT0iZmlsZSIgYWNjZXB0PSJpbWFnZS8qIiBjYXB0dXJlPSJlbnZpcm9ubWVudCIgaGlkZGVuPjwvbGFiZWw+PC9kaXY+',
'CjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206MTBweCI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIgZGF0YS1hY3Q9InRjaW1wIj7Yp9iz',
'2KrZitix2KfYryDZgtin2KbZhdipPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGNuZXciPisg2LfZgtmFIC8g2YLYt9i52Kk8L2J1',
'dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJ0Y2NzdiI+2KrYtdiv2YrYsSBDU1Y8L2J1dHRvbj4ke3dpbmRvdy5jbGF1ZGU/Jyc6JzxidXR0',
'b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRjbHByaW50Ij7Yt9io2KfYudipINmF2YTYtdmC2KfYqiBRUjwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIg',
'ZGF0YS1hY3Q9InRjY3ByaW50Ij7Yt9io2KfYudipINmI2LHZgtipINin2YTYrNix2K88L2J1dHRvbj4nfTxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9',
'InRjbHdvcmQiPtmF2YTYtdmC2KfYqiBRUiAoV29yZCk8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJ0Y2N3b3JkIj7ZiNix2YLYqSDY',
'p9mE2KzYsdivIChXb3JkKTwvYnV0dG9uPjwvZGl2PjxkaXYgaWQ9Imxpc3QiPiR7dGNUYWJsZSgpfTwvZGl2PjwvZGl2PmA7CmNvbnN0IHRjRGF0YWxpc3Q9',
'KCk9PmA8ZGF0YWxpc3QgaWQ9InRjb2RlcyI+JHtleHRyYS50Y2F0Lm1hcCh1PT5gPG9wdGlvbiB2YWx1ZT0iJHtlc2ModS5ubyl9Ij4ke2VzYyh1Lml0ZW0r',
'JyAnK3UubW9kZWwpfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvZGF0YWxpc3Q+YDsKZnVuY3Rpb24gdGNWaWV3KGlkKXsKICBjb25zdCB1PWV4dHJhLnRjYXQu',
'ZmluZCh4PT54LmlkPT09aWQpO2lmKCF1KXJldHVybjtjb25zdCBvPXRjT3V0KHUpOwogICQoJyNkbGcnKS5jbGFzc05hbWU9Jyc7CiAgJCgnI2RsZycpLmlu',
'bmVySFRNTD1gPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ianVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW4iPjxoMiBkaXI9Imx0ciI+JHtlc2ModS5ubyl9',
'PC9oMj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjbG9zZSI+2KXYutmE2KfZgjwvYnV0dG9uPjwvZGl2PjxkaXYgc3R5bGU9InRleHQtYWxpZ246',
'Y2VudGVyIiBpZD0idGNRciI+PC9kaXY+CjxwPjxiPjxiZGk+JHtlc2ModS5pdGVtKX08L2JkaT48L2I+PGJyPjxiZGk+JHtlc2ModS5tb2RlbCl9PC9iZGk+',
'PC9wPjx1bCBjbGFzcz0ibGlzdCI+PGxpPjxzcGFuPti52K/YryDYp9mE2YLYt9i5INmB2Yog2KfZhNi32YLZhTwvc3Bhbj48Yj4ke2VzYyh1LnBpZWNlcyl9',
'PC9iPjwvbGk+PGxpPjxzcGFuPti52K/YryDYp9mE2KPYt9mC2YUg2KfZhNmF2KrYt9in2KjZgtipPC9zcGFuPjxiPiR7ZXNjKHUucXR5KX08L2I+PC9saT48',
'bGk+PHNwYW4+2KfZhNmF2YjZgti5PC9zcGFuPjxiPjxiZGk+JHtlc2ModS5sb2N8fCfigJQnKX08L2JkaT48L2I+PC9saT48bGk+PHNwYW4+2KfZhNit2KfZ',
'hNipPC9zcGFuPjxiPiR7ZXNjKHUuY29uZCl9PC9iPjwvbGk+PGxpPjxzcGFuPtin2YTYqtmI2YHYsTwvc3Bhbj48Yj4ke28/J9mF2LkgJytlc2Moby53aG8p',
'Kycg2YXZhtiwICcrZXNjKG8uZGF0ZSk6J9mF2KrYp9itJ308L2I+PC9saT48L3VsPgoke3UuY29udGVudHM/YDxwPjxiPtmF2K3YqtmI2YrYp9iqINin2YTY',
't9mC2YU6PC9iPjxicj48YmRpIHN0eWxlPSJ3aGl0ZS1zcGFjZTpwcmUtd3JhcCI+JHtlc2ModS5jb250ZW50cyl9PC9iZGk+PC9wPmA6Jyd9JHt1Lm5vdGVz',
'P2A8cCBjbGFzcz0ibXV0Ij48YmRpPiR7ZXNjKHUubm90ZXMpfTwvYmRpPjwvcD5gOicnfQo8ZGl2IGNsYXNzPSJyb3ciPiR7bz8nJzpgPGJ1dHRvbiBjbGFz',
'cz0iYnRuIHByaSIgZGF0YS10Y3Bhc3M9IiR7ZXNjKGlkKX0iPtiq2LPZhNmK2YUg2LnZh9iv2Kk8L2J1dHRvbj5gfTxidXR0b24gY2xhc3M9ImJ0biIgZGF0',
'YS10Y2VkaXQ9IiR7ZXNjKGlkKX0iPtiq2LnYr9mK2YQ8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtdGNwbmc9IiR7ZXNjKGlkKX0iPtit2YHY',
'uCDYtdmI2LHYqSBRUjwvYnV0dG9uPiR7d2luZG93LmNsYXVkZT8nJzpgPGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXRjcHJuPSIke2VzYyhpZCl9Ij7Yt9io',
'2KfYudipINin2YTZhdmE2LXZgjwvYnV0dG9uPmB9PGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0YS10Y2RlbD0iJHtlc2MoaWQpfSI+2K3YsNmBPC9idXR0',
'b24+PC9kaXY+YDsKICAkKCcjdGNRcicpLmFwcGVuZChxckNhbnZhcyh0Y1BheSh1KSwyMjApKTsKICBpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNo',
'b3dNb2RhbCgpOwp9CmZ1bmN0aW9uIHRjRWRpdChpZCl7CiAgY29uc3QgdT1pZD9leHRyYS50Y2F0LmZpbmQoeD0+eC5pZD09PWlkKTpudWxsLGQ9dXx8e2l0',
'ZW06JycsbW9kZWw6JycscGllY2VzOjEscXR5OjEsbG9jOicnLGNvbmQ6Q09ORFNbMF0sY29udGVudHM6Jycsbm90ZXM6Jyd9OwogIGNvbnN0IGNvbmRzPUNP',
'TkRTLmluY2x1ZGVzKGQuY29uZCk/Q09ORFM6W2QuY29uZCwuLi5DT05EU107CiAgJCgnI2RsZycpLmNsYXNzTmFtZT0nJzsKICAkKCcjZGxnJykuaW5uZXJI',
'VE1MPWA8aDI+JHt1PyfYqti52K/ZitmEICcrZXNjKHUubm8pOifYt9mC2YUgLyDZgti32LnYqSDYrNiv2YrYr9ipJ308L2gyPjxmb3JtIGlkPSJ0Y0Zvcm0i',
'IGRhdGEtaWQ9IiR7dT9lc2ModS5pZCk6Jyd9IiBjbGFzcz0iZm9ybSI+JHtmaWVsZCgnaXRlbScsJ9in2YTYtdmG2YEgKNmF2KvYp9mEOiDZhdmB2KfYqtmK',
'2K0g2KjZhNiv2YopJyxkLml0ZW0sJ3RleHQnLCdyZXF1aXJlZCBsaXN0PSJ0Y2l0ZW1zIiBtYXhsZW5ndGg9IjEyMCInKX08ZGF0YWxpc3QgaWQ9InRjaXRl',
'bXMiPiR7Wy4uLm5ldyBTZXQoZXh0cmEudGNhdC5tYXAoeD0+eC5pdGVtKSldLm1hcCh4PT5gPG9wdGlvbiB2YWx1ZT0iJHtlc2MoeCl9Ij5gKS5qb2luKCcn',
'KX08L2RhdGFsaXN0PiR7ZmllbGQoJ21vZGVsJywn2KfZhNmG2YjYuSAvINin2YTZhdmI2K/ZitmEIC8g2LHZgtmFINin2YTYt9mC2YUnLGQubW9kZWwsJ3Rl',
'eHQnLCdtYXhsZW5ndGg9IjEyMCInKX0ke2ZpZWxkKCdwaWVjZXMnLCfYudiv2K8g2KfZhNmC2LfYuSDZgdmKINin2YTYt9mC2YUnLGQucGllY2VzLCdudW1i',
'ZXInLCdtaW49IjEiIHJlcXVpcmVkJyl9JHtmaWVsZCgncXR5Jywn2LnYr9ivINin2YTYo9i32YLZhSDYp9mE2YXYqti32KfYqNmC2KknLGQucXR5LCdudW1i',
'ZXInLCdtaW49IjEiIHJlcXVpcmVkJyl9JHtmaWVsZCgnbG9jJywn2KfZhNmF2YjZgti5JyxkLmxvYywndGV4dCcsJ21heGxlbmd0aD0iMTIwIicpfTxsYWJl',
'bD7Yp9mE2K3Yp9mE2Kk8c2VsZWN0IG5hbWU9ImNvbmQiPiR7Y29uZHMubWFwKGM9PmA8b3B0aW9uICR7Yz09PWQuY29uZD8nc2VsZWN0ZWQnOicnfT4ke2Vz',
'YyhjKX08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPjxsYWJlbCBzdHlsZT0iZ3JpZC1jb2x1bW46MS8tMSI+2YXYrdiq2YjZitin2Kog',
'2KfZhNi32YLZhSAo2KfZhNmF2YLYp9iz2KfYqiDYo9mIINin2YTYqNmG2YjYryk8dGV4dGFyZWEgbmFtZT0iY29udGVudHMiIHJvd3M9IjMiIG1heGxlbmd0',
'aD0iMTUwMCI+JHtlc2MoZC5jb250ZW50cyl9PC90ZXh0YXJlYT48L2xhYmVsPiR7ZmllbGQoJ25vdGVzJywn2YXZhNin2K3YuNin2KonLGQubm90ZXMsJ3Rl',
'eHQnLCdtYXhsZW5ndGg9IjMwMCInKX08ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJncmlkLWNvbHVtbjoxLy0xIj48YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7Y',
'rdmB2Lg8L2J1dHRvbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7YpdmE2LrYp9ihPC9idXR0b24+PC9kaXY+',
'PC9mb3JtPmA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsKfQpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdzdWJtaXQn',
'LGFzeW5jIGU9Pntjb25zdCBmPWUudGFyZ2V0O2lmKGYuaWQhPT0ndGNGb3JtJylyZXR1cm47ZS5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IGJ0bj1mLnF1ZXJ5',
'U2VsZWN0b3IoJ2J1dHRvbi5wcmknKTtpZihidG4uZGlzYWJsZWQpcmV0dXJuOwogIGNvbnN0IHY9T2JqZWN0LmZyb21FbnRyaWVzKG5ldyBGb3JtRGF0YShm',
'KSksb2xkPWYuZGF0YXNldC5pZD9leHRyYS50Y2F0LmZpbmQoeD0+eC5pZD09PWYuZGF0YXNldC5pZCk6bnVsbDsKICBjb25zdCBkb2M9e25vOm9sZD8ubm98',
'fHRjTm8oKSxpdGVtOnYuaXRlbS50cmltKCksbW9kZWw6di5tb2RlbC50cmltKCkscGllY2VzOk1hdGgubWF4KDEsbnVtKHYucGllY2VzKXx8MSkscXR5Ok1h',
'dGgubWF4KDEsbnVtKHYucXR5KXx8MSksbG9jOnYubG9jLnRyaW0oKSxjb25kOnYuY29uZCxjb250ZW50czp2LmNvbnRlbnRzLnRyaW0oKSxub3Rlczp2Lm5v',
'dGVzLnRyaW0oKX07CiAgaWYoIWRvYy5pdGVtKXJldHVybiB0b2FzdCgn2KfZg9iq2KjZiiDYp9iz2YUg2KfZhNi12YbZgScpO2J0bi5kaXNhYmxlZD10cnVl',
'OwogIGlmKGF3YWl0IHdyaXRlKCd0Y2F0JyxvbGQ/LmlkfHx1aWQoJ3RjJyksZG9jKSl7JCgnI2RsZycpLmNsb3NlKCk7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg',
'2KfZhNit2YHYuCAnK2RvYy5ubyl9ZWxzZSBidG4uZGlzYWJsZWQ9ZmFsc2V9KTsKLyogLS0tLSBpbXBvcnQgLS0tLSAqLwpjb25zdCBUQ0g9e2l0ZW06WyfY',
'p9mE2LXZhtmBJywn2KfZhNij2K/Yp9ipJywn2KfZhNin2LPZhScsJ9in2YTZiNi12YEnLCfYp9iz2YUg2KfZhNi12YbZgScsJ2l0ZW0nLCduYW1lJywndG9v',
'bCcsJ2Rlc2NyaXB0aW9uJ10sbW9kZWw6WyfYp9mE2YbZiNi5Jywn2KfZhNmF2YjYr9mK2YQnLCfYp9mE2LfZgtmFJywn2KfZhNmG2YjYuSAvINin2YTZhdmI',
'2K/ZitmEJywnbW9kZWwnLCd0eXBlJywnc2V0J10scGllY2VzOlsn2LnYr9ivINin2YTZgti32LknLCfYp9mE2YLYt9i5Jywn2LnYr9ivINin2YTZhdmB2KfY',
'qtmK2K0nLCdwaWVjZXMnLCdwYXJ0cyddLHF0eTpbJ9in2YTYudiv2K8nLCfYp9mE2YPZhdmK2KknLCfYudiv2K8g2KfZhNij2LfZgtmFJywncXR5JywncXVh',
'bnRpdHknLCdjb3VudCddLGxvYzpbJ9in2YTZhdmI2YLYuScsJ9in2YTZhdmD2KfZhicsJ9mF2YPYp9mGINin2YTYqtiu2LLZitmGJywnbG9jJywnbG9jYXRp',
'b24nXSxjb25kOlsn2KfZhNit2KfZhNipJywnY29uZCcsJ2NvbmRpdGlvbiddLGNvbnRlbnRzOlsn2KfZhNmF2K3YqtmI2YrYp9iqJywn2KfZhNmF2YLYp9iz',
'2KfYqicsJ9in2YTYqtmB2KfYtdmK2YQnLCdjb250ZW50cycsJ3NpemVzJywnZGV0YWlscyddLG5vdGVzOlsn2YXZhNin2K3YuNin2KonLCdub3RlcycsJ3Jl',
'bWFya3MnXSxubzpbJ9in2YTZg9mI2K8nLCfZg9mI2K8g2KfZhNij2K/Yp9ipJywnY29kZScsJ25vJywnaWQnXX07CmNvbnN0IFRDT1JEPVsnaXRlbScsJ21v',
'ZGVsJywncGllY2VzJywncXR5JywnbG9jJywnY29uZCcsJ2NvbnRlbnRzJywnbm90ZXMnXTsKZnVuY3Rpb24gcGFyc2VSb3dzKHRleHQpewogIHRleHQ9U3Ry',
'aW5nKHRleHQpLnJlcGxhY2UoL15cdUZFRkYvLCcnKTtjb25zdCBmaXJzdD10ZXh0LnNwbGl0KC9ccj9cbi8sNikuc29ydCgoYSxjKT0+Yy5zcGxpdCgnXHQn',
'KS5sZW5ndGgtYS5zcGxpdCgnXHQnKS5sZW5ndGgpWzBdLGNudD1jPT5maXJzdC5zcGxpdChjKS5sZW5ndGgtMSxkZWw9Y250KCdcdCcpPj0xPydcdCc6Y250',
'KCc7Jyk+Y250KCcsJyk/JzsnOicsJzsKICBjb25zdCByb3dzPVtdO2xldCByPVtdLGY9JycscT1mYWxzZTsKICBmb3IobGV0IGk9MDtpPHRleHQubGVuZ3Ro',
'O2krKyl7Y29uc3QgYz10ZXh0W2ldOwogICAgaWYocSl7aWYoYz09PSciJyl7aWYodGV4dFtpKzFdPT09JyInKXtmKz0nIic7aSsrfWVsc2UgcT1mYWxzZX1l',
'bHNlIGYrPWN9CiAgICBlbHNlIGlmKGM9PT0nIicmJmY9PT0nJylxPXRydWU7CiAgICBlbHNlIGlmKGM9PT1kZWwpe3IucHVzaChmKTtmPScnfQogICAgZWxz',
'ZSBpZihjPT09J1xuJ3x8Yz09PSdccicpe2lmKGM9PT0nXHInJiZ0ZXh0W2krMV09PT0nXG4nKWkrKztyLnB1c2goZik7Zj0nJztpZihyLnNvbWUoeD0+eC50',
'cmltKCkpKXJvd3MucHVzaChyKTtyPVtdfQogICAgZWxzZSBmKz1jfQogIHIucHVzaChmKTtpZihyLnNvbWUoeD0+eC50cmltKCkpKXJvd3MucHVzaChyKTty',
'ZXR1cm4gcm93c30KbGV0IHRjSW1wPW51bGwsdGNSb3dzPW51bGw7CmZ1bmN0aW9uIHRjQnVpbGQodGV4dCxzcGxpdCl7CiAgY29uc3Qgcm93cz10Y1Jvd3Mm',
'JnRleHQ9PT10Y1Rzdih0Y1Jvd3MpP3RjUm93cy5tYXAocj0+ci5zbGljZSgpKTpwYXJzZVJvd3ModGV4dCk7aWYoIXJvd3MubGVuZ3RoKXJldHVybnt1bml0',
'czpbXSxza2lwcGVkOjAsZHVwOjB9OwogIGNvbnN0IG5vcm09cz0+U3RyaW5nKHMpLnRyaW0oKS50b0xvd2VyQ2FzZSgpLnJlcGxhY2UoL1xzKy9nLCcgJyk7',
'CiAgY29uc3QgaGk9cm93cy5zbGljZSgwLDEwKS5maW5kSW5kZXgocj0+ci5zb21lKGM9PlRDSC5pdGVtLnNvbWUoYT0+bm9ybShhKT09PW5vcm0oYykpKSk7',
'aWYoaGk+MClyb3dzLnNwbGljZSgwLGhpKTsKICBjb25zdCBoZWFkcz1yb3dzWzBdLm1hcChub3JtKSxjb2w9e307CiAgZm9yKGNvbnN0IGsgb2YgT2JqZWN0',
'LmtleXMoVENIKSl7Y29uc3QgaT1oZWFkcy5maW5kSW5kZXgoaD0+VENIW2tdLnNvbWUoYT0+bm9ybShhKT09PWgpKTtpZihpPj0wKWNvbFtrXT1pfQogIGxl',
'dCBkYXRhPXJvd3Muc2xpY2UoMSk7aWYoY29sLml0ZW09PT11bmRlZmluZWQpe1RDT1JELmZvckVhY2goKGssaSk9PmNvbFtrXT1pKTtkYXRhPXJvd3N9CiAg',
'Y29uc3QgZz0ocixrKT0+Y29sW2tdPT09dW5kZWZpbmVkPycnOlN0cmluZyhyW2NvbFtrXV0/PycnKS50cmltKCk7CiAgY29uc3QgaGF2ZT1uZXcgU2V0KGV4',
'dHJhLnRjYXQubWFwKHU9PnUubm8udG9Mb3dlckNhc2UoKSkpLHVzZWQ9bmV3IFNldChoYXZlKTtsZXQgbj1NYXRoLm1heCgwLC4uLmV4dHJhLnRjYXQubWFw',
'KHU9PnBhcnNlSW50KFN0cmluZyh1Lm5vKS5yZXBsYWNlKC9cRC9nLCcnKSl8fDApKTsKICBjb25zdCBuZXh0Tm89KCk9PntsZXQgYztkb3tuKys7Yz0nVC0n',
'K1N0cmluZyhuKS5wYWRTdGFydCg0LCcwJyl9d2hpbGUodXNlZC5oYXMoYy50b0xvd2VyQ2FzZSgpKSk7dXNlZC5hZGQoYy50b0xvd2VyQ2FzZSgpKTtyZXR1',
'cm4gY307CiAgY29uc3QgdW5pdHM9W107bGV0IHNraXBwZWQ9MCxkdXA9MDsKICBmb3IoY29uc3QgciBvZiBkYXRhKXtjb25zdCBpdGVtPWcociwnaXRlbScp',
'O2lmKCFpdGVtKXtza2lwcGVkKys7Y29udGludWV9CiAgICBjb25zdCBiYXNlPXtpdGVtOml0ZW0uc2xpY2UoMCwxMjApLG1vZGVsOmcociwnbW9kZWwnKS5z',
'bGljZSgwLDEyMCkscGllY2VzOk1hdGgubWF4KDEsbnVtKGcociwncGllY2VzJykpfHwxKSxsb2M6ZyhyLCdsb2MnKS5zbGljZSgwLDEyMCksY29uZDpnKHIs',
'J2NvbmQnKXx8Q09ORFNbMF0sY29udGVudHM6ZyhyLCdjb250ZW50cycpLnNsaWNlKDAsMTUwMCksbm90ZXM6ZyhyLCdub3RlcycpLnNsaWNlKDAsMzAwKX07',
'CiAgICBjb25zdCBxdHk9TWF0aC5tYXgoMSxNYXRoLnJvdW5kKG51bShnKHIsJ3F0eScpKXx8MSkpLGdpdmVuPWcociwnbm8nKTsKICAgIGlmKGdpdmVuJiZo',
'YXZlLmhhcyhnaXZlbi50b0xvd2VyQ2FzZSgpKSl7ZHVwKys7Y29udGludWV9CiAgICBjb25zdCBrPXNwbGl0JiZxdHk+MT9xdHk6MTsKICAgIGZvcihsZXQg',
'aT0wO2k8aztpKyspe2xldCBubztpZihnaXZlbiYmaT09PTAmJiF1c2VkLmhhcyhnaXZlbi50b0xvd2VyQ2FzZSgpKSl7bm89Z2l2ZW47dXNlZC5hZGQoZ2l2',
'ZW4udG9Mb3dlckNhc2UoKSl9ZWxzZSBubz1uZXh0Tm8oKTt1bml0cy5wdXNoKHsuLi5iYXNlLHF0eTpzcGxpdD8xOnF0eSxubyxpZDp1aWQoJ3RjJyl9KX19',
'CiAgcmV0dXJue3VuaXRzLHNraXBwZWQsZHVwfX0KZnVuY3Rpb24gdGNJbXBEbGcoKXsKICAkKCcjZGxnJykuY2xhc3NOYW1lPSd3aWRlJzsKICAkKCcjZGxn',
'JykuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbiI+PGgyPtin2LPYqtmK2LHYp9ivINmC',
'2KfYptmF2Kkg2KfZhNi52K/YqTwvaDI+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2LrZhNin2YI8L2J1dHRvbj48L2Rpdj4KPHAg',
'Y2xhc3M9Im11dCI+2KPYs9mH2YQg2LfYsdmK2YLYqTog2KfZgdiq2K3ZiiDZgtin2KbZhdiq2YMg2YHZiiBFeGNlbNiMINit2K/Zkdiv2Yog2KfZhNis2K/Z',
'iNmEINmD2YTZhyAo2YXYuSDYtdmBINin2YTYudmG2KfZiNmK2YYpINmI2KfYudmF2YTZitmHINmG2LPYrtiMINmI2KfZhNi12YLZitmHINmB2Yog2KfZhNmF',
'2LHYqNi5INiq2K3Yqi4g2KPZiCDYp9iu2KrYp9ix2Yog2YXZhNmBIENTVi4g2KfZhNij2LnZhdiv2Kkg2KfZhNmF2LnYsdmI2YHYqTogPGI+2KfZhNi12YbZ',
'gdiMINin2YTZhtmI2LkgLyDYp9mE2YXZiNiv2YrZhNiMINi52K/YryDYp9mE2YLYt9i52Iwg2KfZhNi52K/Yr9iMINin2YTZhdmI2YLYudiMINin2YTYrdin',
'2YTYqdiMINin2YTZhdit2KrZiNmK2KfYqtiMINmF2YTYp9it2LjYp9iqPC9iPtiMINmI2KfZhNmD2YjYryDYp9iu2KrZitin2LHZii4g2YPZhCDYtdmBID0g',
'2LfZgtmFINij2Ygg2YjYrdiv2Kkg2YjYp9it2K/YqSDYqNmD2YjYryBRUiDZiNin2K3Yry4g2KPYt9mC2YUg2KjZhtmB2LMg2KfZhNi12YbZgSDZiNmG2YjY',
'uSDZhdiu2KrZhNmBINiq2KrZg9iq2Kgg2YHZiiDYtdmB2YjZgSDZhdmG2YHYtdmE2Kkg2YjYqtiq2KzZhdi5INiq2K3YqiDZhtmB2LMg2KfZhNi12YbZgS48',
'L3A+CjxkaXYgY2xhc3M9InJvdyI+PHNwYW4gaWQ9InRjU2hlZXRCb3giPjwvc3Bhbj48bGFiZWwgY2xhc3M9ImJ0biIgc3R5bGU9ImZsZXg6MCAwIGF1dG8i',
'Ptin2K7YqtmK2KfYsSDZhdmE2YEgRXhjZWwg2KPZiCBDU1Y8aW5wdXQgaWQ9InRjRmlsZSIgdHlwZT0iZmlsZSIgYWNjZXB0PSIueGxzeCwuY3N2LC50c3Ys',
'LnR4dCx0ZXh0L2Nzdix0ZXh0L3BsYWluLGFwcGxpY2F0aW9uL3ZuZC5vcGVueG1sZm9ybWF0cy1vZmZpY2Vkb2N1bWVudC5zcHJlYWRzaGVldG1sLnNoZWV0',
'IiBoaWRkZW4+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJ0Y3RtcGwiPtiq2K3ZhdmK2YQg2YbZhdmI2LDYrCDYrNin2YfYsjwvYnV0',
'dG9uPjwvZGl2Pgo8bGFiZWwgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij7Yo9mIINin2YTYtdmC2Yog2KfZhNmC2KfYptmF2Kkg2YfZhtinPHRleHRhcmVhIGlk',
'PSJ0Y1RleHQiIHJvd3M9IjciIHBsYWNlaG9sZGVyPSLYp9mE2LXZhtmBXHTYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK2YRcdNi52K/YryDYp9mE2YLYt9i5',
'XHTYp9mE2LnYr9ivXHTYp9mE2YXZiNmC2LkiPjwvdGV4dGFyZWE+PC9sYWJlbD4KPGxhYmVsIGNsYXNzPSJjaGsiIHN0eWxlPSJkaXNwbGF5OmZsZXg7Z2Fw',
'OjhweDthbGlnbi1pdGVtczpjZW50ZXI7bWFyZ2luOjhweCAwO2ZvbnQtd2VpZ2h0OjYwMCI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBpZD0idGNTcGxpdCIg',
'c3R5bGU9IndpZHRoOmF1dG8iPiDZhNmIINin2YTYudiv2K8g2KPZg9iq2LEg2YXZhiAx2Iwg2KfYudmF2YTZiiDZhNmD2YQg2YjYp9it2K/YqSDZg9mI2K8g',
'UVIg2YXYs9iq2YLZhDwvbGFiZWw+CjxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIgZGF0YS1hY3Q9InRjcGFyc2UiPtmF2LnYp9mK',
'2YbYqTwvYnV0dG9uPjwvZGl2PjxkaXYgaWQ9InRjUHJldiIgc3R5bGU9Im1hcmdpbi10b3A6MTBweCI+PC9kaXY+YDsKICB0Y0ltcD1udWxsO2lmKCEkKCcj',
'ZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFsKCk7Cn0KZnVuY3Rpb24gdGNQcmV2aWV3KCl7CiAgY29uc3QgdGV4dD0kKCcjdGNUZXh0JykudmFsdWU7',
'aWYoIXRleHQudHJpbSgpKXJldHVybiB0b2FzdCgn2KfZhNi12YLZiiDYp9mE2YLYp9im2YXYqSDYo9mIINin2K7Yqtin2LHZiiDZhdmE2YEnKTsKICBjb25z',
'dCByPXRjQnVpbGQodGV4dCwkKCcjdGNTcGxpdCcpLmNoZWNrZWQpO3RjSW1wPXIudW5pdHM7CiAgJCgnI3RjUHJldicpLmlubmVySFRNTD1yLnVuaXRzLmxl',
'bmd0aD9gPGRpdiBjbGFzcz0icm93Ij48c3BhbiBjbGFzcz0icGlsbCBvayI+JHtyLnVuaXRzLmxlbmd0aH0g2YjYrdiv2Kkg2KzYr9mK2K/YqSDZh9iq2KrY',
'ttin2YE8L3NwYW4+PHNwYW4gY2xhc3M9InBpbGwiPiR7bmV3IFNldChyLnVuaXRzLm1hcCh1PT51Lml0ZW0pKS5zaXplfSDYtdmG2YE8L3NwYW4+JHtyLmR1',
'cD9gPHNwYW4gY2xhc3M9InBpbGwgd2FybiI+JHtyLmR1cH0g2YXZiNis2YjYryDZgtio2YQg2YPYr9mHICjYp9iq2K7Yt9mJKTwvc3Bhbj5gOicnfSR7ci5z',
'a2lwcGVkP2A8c3BhbiBjbGFzcz0icGlsbCB3YXJuIj4ke3Iuc2tpcHBlZH0g2LXZgSDYqNiv2YjZhiDYp9iz2YUgKNin2KrYrti32YkpPC9zcGFuPmA6Jyd9',
'PC9kaXY+JHt0YWJsZShbJ9in2YTZg9mI2K8nLCfYp9mE2LXZhtmBJywn2KfZhNmG2YjYuScsJ9in2YTZgti32LknLCfYp9mE2LnYr9ivJywn2KfZhNmF2YjZ',
'gti5J10sci51bml0cy5zbGljZSgwLDgpLm1hcCh1PT5gPHRyPjx0ZCBkaXI9Imx0ciI+JHtlc2ModS5ubyl9PC90ZD48dGQ+PGJkaT4ke2VzYyh1Lml0ZW0p',
'fTwvYmRpPjwvdGQ+PHRkPjxiZGk+JHtlc2ModS5tb2RlbCl9PC9iZGk+PC90ZD48dGQ+JHt1LnBpZWNlc308L3RkPjx0ZD4ke3UucXR5fTwvdGQ+PHRkPjxi',
'ZGk+JHtlc2ModS5sb2MpfTwvYmRpPjwvdGQ+PC90cj5gKS5qb2luKCcnKSl9JHtyLnVuaXRzLmxlbmd0aD44P2A8cCBjbGFzcz0ibXV0Ij7igKbZiCR7ci51',
'bml0cy5sZW5ndGgtOH0g2YPZhdin2YY8L3A+YDonJ308YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idGNnbyI+2KfYs9iq2YrYsdin2K8gJHty',
'LnVuaXRzLmxlbmd0aH0g2YjYrdiv2Kk8L2J1dHRvbj5gOic8cCBzdHlsZT0iY29sb3I6dmFyKC0tYmFkKTtmb250LXdlaWdodDo3MDAiPtmF2YHZiti0INi1',
'2YHZiNmBINi12KfZhNit2Kkg2YTZhNin2LPYqtmK2LHYp9ivLiDYp9iq2KPZg9iv2Yog2KXZhiDZgdmK2Ycg2LnZhdmI2K8gItin2YTYtdmG2YEiLjwvcD4n',
'Owp9CmFzeW5jIGZ1bmN0aW9uIHdyaXRlQnVsayhjb2wsZG9jcyl7CiAgaWYod2luZG93LkJCVSYmIUJCVS5jYW4oJ3dyaXRlJykpe3RvYXN0KCfYtdmE2KfY',
'rdmK2KrZgyDZhNinINiq2LPZhditINio2KfZhNiq2LnYr9mK2YQnKTtyZXR1cm4gZmFsc2V9CiAgaWYoR1MpcmV0dXJuIHNoZWV0T3AoJ3NhdmVUY2F0Jyxb',
'ZG9jc10pOwogIGlmKCFvbmxpbmUpe2Zvcihjb25zdCBkIG9mIGRvY3MpZXh0cmFbY29sXS5wdXNoKGQpO2NvbnN0IG9rPXBlcnNpc3QoKTtjb21wdXRlKCk7',
'cmV0dXJuIG9rfQogIHRyeXtmb3IobGV0IGk9MDtpPGRvY3MubGVuZ3RoO2krPTE1KWF3YWl0IFByb21pc2UuYWxsKGRvY3Muc2xpY2UoaSxpKzE1KS5tYXAo',
'ZD0+e2NvbnN0IGM9ey4uLmR9O2RlbGV0ZSBjLmlkO3JldHVybiBkYi5kb2MoY29sKycvJytkLmlkKS5zZXQoYyl9KSk7Zm9yKGNvbnN0IGQgb2YgZG9jcyll',
'eHRyYVtjb2xdLnB1c2goZCk7Y29tcHV0ZSgpO3JldHVybiB0cnVlfQogIGNhdGNoKGUpe3RvYXN0KCfYp9mE2KfYs9iq2YrYsdin2K8g2KrZiNmC2YEg2YHZ',
'iiDYp9mE2YbYtS4g2LHYp9is2LnZiiDYp9mE2YLYp9im2YXYqSDZiNij2LnZitiv2Yog2KfYs9iq2YrYsdin2K8g2KfZhNio2KfZgtmKJyk7cmV0dXJuIGZh',
'bHNlfX0KLyogLS0tLSB4bHN4IHJlYWRlciAobm8gbGlicmFyaWVzKTogemlwICsgc2hhcmVkU3RyaW5ncyArIHNoZWV0IHhtbCAtLS0tICovCmFzeW5jIGZ1',
'bmN0aW9uIHVuemlwKGJ1Zil7CiAgY29uc3QgdTg9bmV3IFVpbnQ4QXJyYXkoYnVmKSxkdj1uZXcgRGF0YVZpZXcoYnVmKTtsZXQgZT11OC5sZW5ndGgtMjI7',
'd2hpbGUoZT49MCYmZHYuZ2V0VWludDMyKGUsdHJ1ZSkhPT0weDA2MDU0YjUwKWUtLTtpZihlPDApdGhyb3cgbmV3IEVycm9yKCd6aXAnKTsKICBjb25zdCBu',
'PWR2LmdldFVpbnQxNihlKzEwLHRydWUpO2xldCBwPWR2LmdldFVpbnQzMihlKzE2LHRydWUpO2NvbnN0IG91dD17fTsKICBmb3IobGV0IGk9MDtpPG47aSsr',
'KXtpZihkdi5nZXRVaW50MzIocCx0cnVlKSE9PTB4MDIwMTRiNTApYnJlYWs7Y29uc3QgbWV0aG9kPWR2LmdldFVpbnQxNihwKzEwLHRydWUpLGNzej1kdi5n',
'ZXRVaW50MzIocCsyMCx0cnVlKSxubD1kdi5nZXRVaW50MTYocCsyOCx0cnVlKSx4bD1kdi5nZXRVaW50MTYocCszMCx0cnVlKSxjbD1kdi5nZXRVaW50MTYo',
'cCszMix0cnVlKSxvZmY9ZHYuZ2V0VWludDMyKHArNDIsdHJ1ZSksbmFtZT1uZXcgVGV4dERlY29kZXIoKS5kZWNvZGUodTguc3ViYXJyYXkocCs0NixwKzQ2',
'K25sKSk7cCs9NDYrbmwreGwrY2w7CiAgICBpZighL154bFwvKHdvcmtib29rXC54bWx8X3JlbHNcL3dvcmtib29rXC54bWxcLnJlbHN8c2hhcmVkU3RyaW5n',
'c1wueG1sfHdvcmtzaGVldHNcL1teL10rXC54bWwpJC8udGVzdChuYW1lKSljb250aW51ZTsKICAgIGNvbnN0IGRzPW9mZiszMCtkdi5nZXRVaW50MTYob2Zm',
'KzI2LHRydWUpK2R2LmdldFVpbnQxNihvZmYrMjgsdHJ1ZSkscmF3PXU4LnN1YmFycmF5KGRzLGRzK2Nzeik7CiAgICBvdXRbbmFtZV09bWV0aG9kPT09MD9u',
'ZXcgVGV4dERlY29kZXIoKS5kZWNvZGUocmF3KTphd2FpdCBuZXcgUmVzcG9uc2UobmV3IEJsb2IoW3Jhd10pLnN0cmVhbSgpLnBpcGVUaHJvdWdoKG5ldyBE',
'ZWNvbXByZXNzaW9uU3RyZWFtKCdkZWZsYXRlLXJhdycpKSkudGV4dCgpfQogIHJldHVybiBvdXR9CmZ1bmN0aW9uIHhsc3hTaGVldHMoZmlsZXMpewogIGNv',
'bnN0IFg9cz0+bmV3IERPTVBhcnNlcigpLnBhcnNlRnJvbVN0cmluZyhzLCdhcHBsaWNhdGlvbi94bWwnKSxzcz1bXTsKICBpZihmaWxlc1sneGwvc2hhcmVk',
'U3RyaW5ncy54bWwnXSlmb3IoY29uc3Qgc2kgb2YgWChmaWxlc1sneGwvc2hhcmVkU3RyaW5ncy54bWwnXSkuZ2V0RWxlbWVudHNCeVRhZ05hbWUoJ3NpJykp',
'c3MucHVzaChbLi4uc2kuZ2V0RWxlbWVudHNCeVRhZ05hbWUoJ3QnKV0ubWFwKHQ9PnQudGV4dENvbnRlbnQpLmpvaW4oJycpKTsKICBjb25zdCByZWw9e307',
'Zm9yKGNvbnN0IHIgb2YgWChmaWxlc1sneGwvX3JlbHMvd29ya2Jvb2sueG1sLnJlbHMnXXx8Jzx4Lz4nKS5nZXRFbGVtZW50c0J5VGFnTmFtZSgnUmVsYXRp',
'b25zaGlwJykpcmVsW3IuZ2V0QXR0cmlidXRlKCdJZCcpXT1yLmdldEF0dHJpYnV0ZSgnVGFyZ2V0Jyk7CiAgY29uc3QgY29sPXM9PntsZXQgbj0wO2Zvcihj',
'b25zdCBjaCBvZiBzLnJlcGxhY2UoL1xkL2csJycpKW49bioyNitjaC5jaGFyQ29kZUF0KDApLTY0O3JldHVybiBuLTF9OwogIGNvbnN0IHJlcz1bXTsKICBm',
'b3IoY29uc3QgcyBvZiBYKGZpbGVzWyd4bC93b3JrYm9vay54bWwnXXx8Jzx4Lz4nKS5nZXRFbGVtZW50c0J5VGFnTmFtZSgnc2hlZXQnKSl7CiAgICBjb25z',
'dCByaWQ9cy5nZXRBdHRyaWJ1dGUoJ3I6aWQnKXx8cy5nZXRBdHRyaWJ1dGVOUygnaHR0cDovL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL29mZmljZURv',
'Y3VtZW50LzIwMDYvcmVsYXRpb25zaGlwcycsJ2lkJyksdD0ocmVsW3JpZF18fCcnKS5yZXBsYWNlKC9eXC8/KHhsXC8pPy8sJycpLHhtbD1maWxlc1sneGwv',
'Jyt0XTtpZigheG1sKWNvbnRpbnVlOwogICAgY29uc3Qgcm93cz1bXTtmb3IoY29uc3Qgcm93IG9mIFgoeG1sKS5nZXRFbGVtZW50c0J5VGFnTmFtZSgncm93',
'Jykpe2NvbnN0IHI9W107Zm9yKGNvbnN0IGMgb2Ygcm93LmdldEVsZW1lbnRzQnlUYWdOYW1lKCdjJykpe2NvbnN0IHR5PWMuZ2V0QXR0cmlidXRlKCd0Jyks',
'dj1jLmdldEVsZW1lbnRzQnlUYWdOYW1lKCd2JylbMF0/LnRleHRDb250ZW50Pz8nJztsZXQgdmFsPXR5PT09J3MnP3NzWyt2XT8/Jyc6dHk9PT0naW5saW5l',
'U3RyJz9bLi4uYy5nZXRFbGVtZW50c0J5VGFnTmFtZSgndCcpXS5tYXAoeD0+eC50ZXh0Q29udGVudCkuam9pbignJyk6djtyW2NvbChjLmdldEF0dHJpYnV0',
'ZSgncicpfHwnQTEnKV09dmFsfQogICAgICBmb3IobGV0IGk9MDtpPHIubGVuZ3RoO2krKylpZihyW2ldPT09dW5kZWZpbmVkKXJbaV09Jyc7aWYoci5zb21l',
'KHg9PlN0cmluZyh4KS50cmltKCkpKXJvd3MucHVzaChyKX0KICAgIHJlcy5wdXNoKHtuYW1lOnMuZ2V0QXR0cmlidXRlKCduYW1lJykscm93c30pfQogIHJl',
'dHVybiByZXMuZmlsdGVyKHM9PnMucm93cy5sZW5ndGgpfQpjb25zdCB0Y1Rzdj1yb3dzPT5yb3dzLm1hcChyPT5yLm1hcChjPT5TdHJpbmcoYz8/JycpLnJl',
'cGxhY2UoL1tcdFxyXG5dKy9nLCcgJykpLmpvaW4oJ1x0JykpLmpvaW4oJ1xuJyk7CmxldCB0Y1NoZWV0cz1udWxsOwovKiDYtNmK2Kog2KzYsdivINio2KrZ',
'htiz2YrZgiAiSUQmQ29sb3IgLyBJdGVtIC8gTW9kZWwgLyBRdHkucGVyIG1vZGVsIiAo2YPZhCDYtdmG2YEg2YTZhyDYtdmB2YjZgSDYrdiz2Kgg2KfZhNmF',
'2YjYr9mK2YQpICovCmZ1bmN0aW9uIHRjR3JvdXBlZChyb3dzLG5hbWUpewogIGNvbnN0IG49Yz0+U3RyaW5nKGM/PycnKS50cmltKCkudG9Mb3dlckNhc2Uo',
'KS5yZXBsYWNlKC9ccysvZywnICcpOwogIGNvbnN0IGg9cm93cy5zbGljZSgwLDEyKS5maW5kSW5kZXgocj0+ci5zb21lKGM9Pm4oYyk9PT0naWQmY29sb3In',
'KSYmci5zb21lKGM9Pm4oYyk9PT0nbW9kZWwnKSk7aWYoaDwwKXJldHVybiBudWxsOwogIGNvbnN0IEg9cm93c1toXS5tYXAobiksaXg9az0+SC5maW5kSW5k',
'ZXgoeD0+ay5zb21lKGE9Pnguc3RhcnRzV2l0aChhKSkpOwogIGNvbnN0IEM9e2lkOml4KFsnaWQmY29sb3InXSksaXQ6aXgoWydpdGVtL2Rlc2NyaXB0aW9u',
'J10pLG1vZGVsOml4KFsnbW9kZWwnXSkscTppeChbJ3F0eS5wZXIgbW9kZWwnLCdxdHkgcGVyIG1vZGVsJ10pLGdvb2Q6aXgoWydnb29kJ10pLGRhbTppeChb',
'J2RhbWFnZWQnXSksbWlzOml4KFsnbWlzc2luZyddKSx3aDppeChbJ3dhcmVob3VzZSBzdG9jayddKSxmaW46aXgoWydmaW5hbCBzdG9jayddKSxudDppeChb',
'J25vdGVzJ10pfTsKICBpZihDLml0PDB8fEMucTwwKXJldHVybiBudWxsOwogIGNvbnN0IGxvYz1TdHJpbmcobmFtZXx8JycpLnRyaW0oKS5zcGxpdCgvXHMr',
'LylbMF0sb3V0PVtbJ9in2YTYtdmG2YEnLCfYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK2YQnLCfYudiv2K8g2KfZhNmC2LfYuScsJ9in2YTYudiv2K8nLCfY',
'p9mE2YXZiNmC2LknLCfYp9mE2K3Yp9mE2KknLCfYp9mE2YXYrdiq2YjZitin2KonLCfZhdmE2KfYrdi42KfYqiddXTsKICBsZXQgY3VyPW51bGwsemVybz0w',
'O2NvbnN0IGc9KHIsayk9Pms8MD8nJzpTdHJpbmcocltrXT8/JycpLnRyaW0oKTsKICBmb3IoY29uc3QgciBvZiByb3dzLnNsaWNlKGgrMSkpewogICAgY29u',
'c3QgaWQ9ZyhyLEMuaWQpO2lmKGlkKWN1cj17aWQsZW46ZyhyLEMuaXQpLGFyOlN0cmluZyhyW0MuaXQrMV0/PycnKS50cmltKCl9OwogICAgY29uc3QgcT1w',
'YXJzZUZsb2F0KGcocixDLnEpKSxtb2RlbD1nKHIsQy5tb2RlbCk7CiAgICBpZighY3VyfHwoIWlkJiYhbW9kZWwmJiEocT49MCkpKWNvbnRpbnVlOwogICAg',
'aWYoIShxPjApKXtpZihpZHx8bW9kZWwpemVybysrO2NvbnRpbnVlfQogICAgY29uc3QgbnQ9W107Zm9yKGNvbnN0W2ssbF1vZltbJ2dvb2QnLCfYs9mE2YrZ',
'hSddLFsnZGFtJywn2KrYp9mE2YEnXSxbJ21pcycsJ9mF2YHZgtmI2K8nXV0pe2NvbnN0IHY9ZyhyLENba10pO2lmKHYmJnBhcnNlRmxvYXQodik+MCludC5w',
'dXNoKGwrJyAnK3YpfQogICAgY29uc3QgeD1nKHIsQy5udCk7aWYoeCludC5wdXNoKHgucmVwbGFjZSgvXHMqXG5ccyovZywnIC8gJykpOwogICAgb3V0LnB1',
'c2goWyhjdXIuZW58fGN1ci5hcik/Y3VyLmVuKyhjdXIuYXI/KGN1ci5lbj8nIC0gJzonJykrY3VyLmFyOicnKTonKNio2K/ZiNmGINin2LPZhSDZgdmKINin',
'2YTZhdmE2YEpICcrY3VyLmlkLG1vZGVsPT09J04vQSc/Jyc6bW9kZWwsJzEnLFN0cmluZyhxKSxsb2MsJycsJ9mD2YjYryDYp9mE2KzYsdivICcrY3VyLmlk',
'LG50LmpvaW4oJyDCtyAnKV0pfQogIG91dC56ZXJvPXplcm87cmV0dXJuIG91dH0KZnVuY3Rpb24gdGNQaWNrU2hlZXQoaSl7dGNSb3dzPXRjU2hlZXRzW2ld',
'LnJvd3M7Y29uc3QgZ3I9dGNHcm91cGVkKHRjUm93cyx0Y1NoZWV0c1tpXS5uYW1lKTtpZihncil7dGNSb3dzPWdyO3RvYXN0KCfYqtmG2LPZitmCINis2LHY',
'ryDZhdmB2YfZiNmFOiAnKyhnci5sZW5ndGgtMSkrJyDYqNmG2K8nKyhnci56ZXJvPyfYjCDZiNiq2K7Yt9mR2YrYqiAnK2dyLnplcm8rJyDYqNmG2K8g2LHY',
'tdmK2K/ZhyDYtdmB2LEnOicnKSl9JCgnI3RjVGV4dCcpLnZhbHVlPXRjVHN2KHRjUm93cyk7dGNQcmV2aWV3KCl9CmFzeW5jIGZ1bmN0aW9uIHRjRmlsZShm',
'aWxlKXsKICB0Y1NoZWV0cz1udWxsO3RjUm93cz1udWxsOyQoJyN0Y1NoZWV0Qm94JykuaW5uZXJIVE1MPScnOwogIGNvbnN0IGJ1Zj1hd2FpdCBmaWxlLmFy',
'cmF5QnVmZmVyKCk7CiAgaWYoL1wueGxzeCQvaS50ZXN0KGZpbGUubmFtZSl8fG5ldyBVaW50OEFycmF5KGJ1Zi5zbGljZSgwLDIpKS5qb2luKCk9PT0nODAs',
'NzUnKXsKICAgIHRyeXt0Y1NoZWV0cz14bHN4U2hlZXRzKGF3YWl0IHVuemlwKGJ1ZikpfWNhdGNoKGUpe3RvYXN0KCfYqti52LDYsSDZgtix2KfYodipINmF',
'2YTZgSBFeGNlbC4g2KfZhtiz2K7ZiiDYp9mE2KzYr9mI2YQg2YjYp9mE2LXZgtmK2YfYjCDYo9mIINin2K3Zgdi42YrZhyBDU1YnKTtyZXR1cm59CiAgICBp',
'ZighdGNTaGVldHMubGVuZ3RoKXt0b2FzdCgn2KfZhNmF2YTZgSDZhdmB2YrZh9mI2LQg2KjZitin2YbYp9iqJyk7cmV0dXJufQogICAgaWYodGNTaGVldHMu',
'bGVuZ3RoPjEpeyQoJyN0Y1NoZWV0Qm94JykuaW5uZXJIVE1MPWA8c2VsZWN0IGlkPSJ0Y1NoZWV0U2VsIiBzdHlsZT0id2lkdGg6YXV0byI+JHt0Y1NoZWV0',
'cy5tYXAoKHMsaSk9PmA8b3B0aW9uIHZhbHVlPSIke2l9Ij4ke2VzYyhzLm5hbWUpfSAoJHtzLnJvd3MubGVuZ3RofSDYtdmBKTwvb3B0aW9uPmApLmpvaW4o',
'JycpfTwvc2VsZWN0PmA7Y29uc3QgYmVzdD10Y1NoZWV0cy5maW5kSW5kZXgocz0+cy5yb3dzLnNsaWNlKDAsMTIpLnNvbWUocj0+ci5zb21lKGM9PlsnaWQm',
'Y29sb3InLC4uLlRDSC5pdGVtXS5pbmNsdWRlcyhTdHJpbmcoYykudHJpbSgpLnRvTG93ZXJDYXNlKCkpKSkpO2lmKGJlc3Q+PTApJCgnI3RjU2hlZXRTZWwn',
'KS52YWx1ZT1iZXN0O3RjUGlja1NoZWV0KCskKCcjdGNTaGVldFNlbCcpLnZhbHVlKX0KICAgIGVsc2UgdGNQaWNrU2hlZXQoMCk7cmV0dXJufQogIGxldCB0',
'O3RyeXt0PW5ldyBUZXh0RGVjb2RlcigndXRmLTgnLHtmYXRhbDp0cnVlfSkuZGVjb2RlKGJ1Zil9Y2F0Y2goZSl7dD1uZXcgVGV4dERlY29kZXIoJ3dpbmRv',
'd3MtMTI1NicpLmRlY29kZShidWYpfQogICQoJyN0Y1RleHQnKS52YWx1ZT10O3RjUHJldmlldygpfQovKiAtLS0tIHJlcG9ydHMgLS0tLSAqLwpjb25zdCB0',
'Y0pwZz11PT5xckNhbnZhcyh0Y1BheSh1KSwyMjApLnRvRGF0YVVSTCgnaW1hZ2UvanBlZycsLjkyKTsKY29uc3QgdGNMaXN0PSgpPT50Y1VuaXRzKCkuZmls',
'dGVyKHU9PnRjTWF0Y2godSx1aS50cSkpOwpmdW5jdGlvbiB0Y1JlcG9ydChraW5kLGxpc3QpewogIGNvbnN0IEw9bGlzdHx8dGNMaXN0KCk7CiAgaWYoa2lu',
'ZD09PSdsYWJlbHMnKXJldHVybnt0aXRsZTon2YXZhNi12YLYp9iqIFFSINmE2YTYudiv2KknLHN1Yjp0b2RheSgpKycgwrcgJytMLmxlbmd0aCsnINmF2YTY',
'tdmCJyxzZWN0aW9uczpbe2g6J9mF2YTYtdmC2KfYqicsaGVhZHM6WydRUicsJ9in2YTZg9mI2K8nLCfYp9mE2LXZhtmBJywn2KfZhNi32YLZhSAvINin2YTZ',
'htmI2LknLCfYudiv2K8g2KfZhNmC2LfYuSddLHJvd3M6TC5tYXAodT0+W3tpbWc6dGNKcGcodSl9LHUubm8sdS5pdGVtLHUubW9kZWwsdS5waWVjZXNdKX1d',
'LHNpZ246W119OwogIHJldHVybnt0aXRsZTon2KzYsdivINin2YTYudiv2KknLHN1Yjp0b2RheSgpKycgwrcgJytMLmxlbmd0aCsnINmI2K3Yr9ipJyxzZWN0',
'aW9uczpbe2g6J9mC2KfYptmF2Kkg2KfZhNis2LHYrycsaGVhZHM6WyfZhScsJ9in2YTZg9mI2K8nLCfYp9mE2LXZhtmBJywn2KfZhNi32YLZhSAvINin2YTZ',
'htmI2LknLCfYp9mE2YLYt9i5Jywn2KfZhNi52K/YrycsJ9in2YTZhdmI2YLYuScsJ9in2YTYqtmI2YHYsScsJ9in2YTYudiv2K8g2KfZhNmB2LnZhNmKJywn',
'2YXZhNin2K3YuNin2Kog2KfZhNis2LHYryddLHJvd3M6TC5tYXAoKHUsaSk9PltpKzEsdS5ubyx1Lml0ZW0sdS5tb2RlbCx1LnBpZWNlcyx1LnF0eSx1Lmxv',
'Yyx0Y091dCh1KT8n2YXYuSAnK3RjT3V0KHUpLndobzon2YXYqtin2K0nLCcnLCcnXSl9XSxzaWduOlsn2KPZhdmK2YYg2KfZhNmF2K7YstmGJywn2KfZhNmF',
'2LHYp9is2LknXX07Cn0KZnVuY3Rpb24gdGNGb3VuZCh0KXtjb25zdCBubz1TdHJpbmcodCkudHJpbSgpLnNwbGl0KCd8JykucG9wKCkudHJpbSgpLnRvTG93',
'ZXJDYXNlKCksdT1leHRyYS50Y2F0LmZpbmQoeD0+U3RyaW5nKHgubm8pLnRvTG93ZXJDYXNlKCk9PT1ubyk7aWYoIXUpe3RvYXN0KCfZhNinINiq2YjYrNiv',
'INi52K/YqSDYqNin2YTZg9mI2K8gJytuby5zbGljZSgwLDMwKSk7cmV0dXJufXN0b3BDYW0oKTtuYXZpZ2F0b3IudmlicmF0ZT8uKDgwKTtpZih2aWV3IT09',
'J3RjYXQnKXt2aWV3PSd0Y2F0JztyZW5kZXIoKX10Y1ZpZXcodS5pZCl9CgovKiAtLS0tLS0tLS0tIGxhYmVscyAmIGV4cG9ydCAtLS0tLS0tLS0tICovCmZ1',
'bmN0aW9uIHFyQ2FudmFzKHRleHQscHgpe2NvbnN0IHE9cXJjb2RlKDAsJ00nKTtxLmFkZERhdGEodGV4dCk7cS5tYWtlKCk7Y29uc3Qgbj1xLmdldE1vZHVs',
'ZUNvdW50KCksbT1uKzgscz1NYXRoLm1heCgxLE1hdGguZmxvb3IocHgvbSkpLGM9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnY2FudmFzJyk7Yy53aWR0aD1j',
'LmhlaWdodD1tKnM7Y29uc3QgZz1jLmdldENvbnRleHQoJzJkJyk7Zy5maWxsU3R5bGU9JyNmZmYnO2cuZmlsbFJlY3QoMCwwLGMud2lkdGgsYy5oZWlnaHQp',
'O2cuZmlsbFN0eWxlPScjMDAwJztmb3IobGV0IHI9MDtyPG47cisrKWZvcihsZXQgaz0wO2s8bjtrKyspaWYocS5pc0RhcmsocixrKSlnLmZpbGxSZWN0KChr',
'KzQpKnMsKHIrNCkqcyxzLHMpO3JldHVybiBjfQpjb25zdCBwYXlsb2FkPWk9PidCRU5CQU58SVRFTXwnK2kuaWQ7CmNvbnN0IGxhYmVsTGlzdD0oKT0+SVRF',
'TVMuZmlsdGVyKGk9Pm1hdGNoKGksdWkubHEpKTsKZnVuY3Rpb24gbGFiZWxHcmlkKCl7Y29uc3QgTD1sYWJlbExpc3QoKSxwZz1wYWdlcihMLmxlbmd0aCwy',
'NCk7cmV0dXJuIGA8ZGl2IGNsYXNzPSJsYWJlbHMiPiR7TC5zbGljZSh1aS5wYWdlKjI0LHVpLnBhZ2UqMjQrMjQpLm1hcChpPT5gPGRpdiBjbGFzcz0icXIi',
'IGRhdGEtaWQ9IiR7ZXNjKGkuaWQpfSI+PGRpdiBkaXI9Imx0ciI+PGI+JHtlc2MoaS5jb2RlKX08L2I+PC9kaXY+PGRpdiBkaXI9Imx0ciIgc3R5bGU9ImZv',
'bnQtc2l6ZToxMXB4Ij4ke2VzYyhpLm5hbWUpfTwvZGl2PjxkaXYgZGlyPSJsdHIiPiR7ZXNjKGkuaWQpfTwvZGl2PjwvZGl2PmApLmpvaW4oJycpfHwn2YTY',
'pyDYqtmI2KzYryDYo9i12YbYp9mBINmF2LfYp9io2YLYqSd9PC9kaXY+JHtwZ31gfQpjb25zdCBkcmF3UVI9KCk9PiQkKCcucXInKS5mb3JFYWNoKGU9PmUu',
'cHJlcGVuZChxckNhbnZhcyhwYXlsb2FkKEJZW2UuZGF0YXNldC5pZF0pLDIyMCkpKTsKVklFV1MubGFiZWxzPSgpPT5gPGRpdiBjbGFzcz0iY2FyZCI+PGRp',
'diBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMnB4Ij48bGFiZWw+2KjYrdirINio2KfZhNmD2YjYryDYo9mIINin2YTZiNi12YEg2KPZiCDY',
'p9mE2YXZiNmC2Lk8aW5wdXQgaWQ9ImxxIiB2YWx1ZT0iJHtlc2ModWkubHEpfSI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0i',
'c2hlZXQiPtit2YHYuCDZhdmE2LXZgtin2Kog2KfZhNi12YHYrdipINmD2LXZiNix2Kk8L2J1dHRvbj48L2Rpdj48cCBjbGFzcz0ibXV0Ij7Yp9mE2YXZhNi1',
'2YLYp9iqINio2YbZgdizINi12YrYutipINin2YTYtNmK2KrYjCDZgdin2YTZhdmE2LXZgtin2Kog2KfZhNmF2LfYqNmI2LnYqSDZgtio2YQg2YPYr9mHINiq',
'2LTYqti62YQuPC9wPjxkaXYgaWQ9Imxpc3QiPiR7bGFiZWxHcmlkKCl9PC9kaXY+PC9kaXY+YDsKQUZURVIubGFiZWxzPWRyYXdRUjsKYXN5bmMgZnVuY3Rp',
'b24gc2F2ZShmaWxlbmFtZSxkYXRhKXsKICBpZihkbCl7dHJ5e2F3YWl0IGRsLnNhdmUoe2ZpbGVuYW1lLGRhdGF9KX1jYXRjaChlKXtpZihlLmNvZGUhPT0n',
'ZGVjbGluZWQnKXRvYXN0KCfYqti52LDYsSDYp9mE2K3Zgdi4INmH2YbYpycpfXJldHVybn0KICBpZih3aW5kb3cuY2xhdWRlKXt0b2FzdCgn2KfZhNit2YHY',
'uCDYutmK2LEg2YXYqtin2K0g2YHZiiDZh9iw2Kcg2KfZhNi52LHYticpO3JldHVybn0KICBjb25zdCBhPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2EnKTth',
'LmhyZWY9VVJMLmNyZWF0ZU9iamVjdFVSTChkYXRhKTthLmRvd25sb2FkPWZpbGVuYW1lO2EuY2xpY2soKTsKfQpmdW5jdGlvbiBzaGVldCgpewogIGNvbnN0',
'IEw9bGFiZWxMaXN0KCkuc2xpY2UodWkucGFnZSoyNCx1aS5wYWdlKjI0KzI0KTtpZighTC5sZW5ndGgpcmV0dXJuOwogIGNvbnN0IGNvbHM9NCx3PTMwMCxo',
'PTM2MCxjPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2NhbnZhcycpO2Mud2lkdGg9Y29scyp3O2MuaGVpZ2h0PU1hdGguY2VpbChMLmxlbmd0aC9jb2xzKSpo',
'O2NvbnN0IGc9Yy5nZXRDb250ZXh0KCcyZCcpO2cuZmlsbFN0eWxlPScjZmZmJztnLmZpbGxSZWN0KDAsMCxjLndpZHRoLGMuaGVpZ2h0KTtnLnRleHRBbGln',
'bj0nY2VudGVyJztnLmRpcmVjdGlvbj0nbHRyJzsKICBMLmZvckVhY2goKGksayk9Pntjb25zdCB4PWslY29scyp3LHk9TWF0aC5mbG9vcihrL2NvbHMpKmgs',
'cT1xckNhbnZhcyhwYXlsb2FkKGkpLDI1MCk7Zy5kcmF3SW1hZ2UocSx4Kyh3LXEud2lkdGgpLzIseSs4KTtnLmZpbGxTdHlsZT0nIzAwMCc7Zy5mb250PSdi',
'b2xkIDIycHggc2Fucy1zZXJpZic7Zy5maWxsVGV4dChpLmNvZGUseCt3LzIseSsyODUsdy0xNik7Zy5mb250PScxN3B4IHNhbnMtc2VyaWYnO2cuZmlsbFRl',
'eHQoaS5uYW1lLHgrdy8yLHkrMzEyLHctMTYpO2cuZmlsbFRleHQoaS5pZCx4K3cvMix5KzMzOCk7Zy5zdHJva2VTdHlsZT0nI2JiYic7Zy5zdHJva2VSZWN0',
'KHgrNCx5KzQsdy04LGgtOCl9KTsKICBjLnRvQmxvYihiPT5zYXZlKCdxci1sYWJlbHMtJysodWkucGFnZSsxKSsnLnBuZycsYikpOwp9CmZ1bmN0aW9uIGNz',
'dihuYW1lLHJvd3Mpe2NvbnN0IHE9dj0+e2xldCBzPVN0cmluZyh2Pz8nJyk7aWYodHlwZW9mIHYhPT0nbnVtYmVyJyYmL15bPStcLUBdLy50ZXN0KHMpKXM9',
'IiciK3M7cmV0dXJuICciJytzLnJlcGxhY2UoLyIvZywnIiInKSsnIid9O3NhdmUobmFtZSxuZXcgQmxvYihbJ++7vycrcm93cy5tYXAocj0+ci5tYXAocSku',
'am9pbignLCcpKS5qb2luKCdcclxuJyldLHt0eXBlOid0ZXh0L2Nzdid9KSl9CgovKiAtLS0tLS0tLS0tIHByaW50YWJsZSByZXBvcnRzIC0tLS0tLS0tLS0g',
'Ki8KY29uc3QgUFRZUEVTPXtpbnY6J9is2LHYryDYtNmH2LHZiiDZg9in2YXZhDog2KfZgdiq2KrYp9it2Yog2YjZiNin2LHYryDZiNi12KfYr9ixINmI2K7Y',
'qtin2YXZiiDZiNiq2KfZhNmBJyxtb3Zlczon2KrZgtix2YrYsSDYrdix2YPYp9iqINin2YTYtNmH2LEnLG1vbnRobHk6J9mF2YTYrti1INin2YTYtNmH2LEn',
'LGN1c3RvZHk6J9in2LPYqtmF2KfYsdipINi52YfYr9ipINi02K7YtdmK2KknLHNoZWV0OifZiNix2YLYqSDYrNix2K8g2YTZhNiq2LnYqNim2KknLHNlc3Np',
'b246J9mG2KrZitis2Kkg2KzZhNiz2Kkg2KfZhNis2LHYrycsZGlmZjon2YHYsdmI2YLYp9iqINin2YTYrNix2K8g2K7ZhNin2YQg2KfZhNi02YfYsSd9Owpj',
'b25zdCBEQVRFRD1bJ2ludicsJ21vbnRobHknLCdtb3ZlcycsJ2RpZmYnXTsKY29uc3QgbW9udGhOYW1lPXltPT5uZXcgRGF0ZSh5bSsnLTAxVDEyOjAwJyku',
'dG9Mb2NhbGVEYXRlU3RyaW5nKEJCTC5sYW5nPT09J2VuJz8nZW4tR0InOidhci1FRycse21vbnRoOidsb25nJyx5ZWFyOidudW1lcmljJ30pOwpjb25zdCBt',
'b250aExpc3Q9KCk9PlsuLi5uZXcgU2V0KG1vdmVzKCkubWFwKG09PlN0cmluZyhtLmRhdGUpLnNsaWNlKDAsNykpLmNvbmNhdCh0b2RheSgpLnNsaWNlKDAs',
'NyksdWkucE1vbnRoKSldLmZpbHRlcih4PT4vXlxkezR9LVxkezJ9JC8udGVzdCh4KSkuc29ydCgpLnJldmVyc2UoKTsKY29uc3QgbXY9KCk9Pm1vdmVzKCku',
'ZmlsdGVyKG09PlN0cmluZyhtLmRhdGUpLnN0YXJ0c1dpdGgodWkucE1vbnRoKSYmKCF1aS5wV2h8fG0ud2g9PT11aS5wV2gpKS5zb3J0KChhLGIpPT5hLmRh',
'dGUubG9jYWxlQ29tcGFyZShiLmRhdGUpKTsKY29uc3Qgbm09aWQ9PkJZW2lkXT8ubmFtZXx8aWQsY2Q9aWQ9PkJZW2lkXT8uY29kZXx8aWQ7CmNvbnN0IGJh',
'bEF0PShpZCx3LHltKT0+VFgucmVkdWNlKChzLHQpPT50Lml0ZW09PT1pZCYmdC53aD09PXcmJlN0cmluZyh0LmRhdGUpLnNsaWNlKDAsNyk+eW0/cy0oVFlQ',
'RVNbdC50eXBlXT8uWzFdfHwwKSpudW0odC5xdHkpOnMsYXYoaWQsdykpOwpjb25zdCBNSEVBRD1bJ9in2YTYqtin2LHZitiuJywn2KfZhNit2LHZg9ipJywn',
'2KfZhNmF2K7YstmGJywn2KfZhNmD2YjYrycsJ9in2YTZiNi12YEnLCfYp9mE2YPZhdmK2KknLCfYsdmC2YUg2KfZhNil2LDZhicsJ9in2YTZhdiz2KrZhNmF',
'Jywn2KfZhNmF2YjZgti5J107CmNvbnN0IG1yb3c9bT0+W20uZGF0ZSx0bmFtZShtLnR5cGUpLG0ud2h8fCfigJQnLGNkKG0uaXRlbSksbm0obS5pdGVtKSxm',
'bXQobS5xdHkpLG0ucmVmfHwnJyxtLnJlY3Z8fCcnLG0ubG9jfHwnJ107CmZ1bmN0aW9uIGJ1aWxkUmVwb3J0KCl7CiAgY29uc3QgdD11aS5wVHlwZSx3aHM9',
'dWkucFdoP1t1aS5wV2hdOldILFI9e3RpdGxlOlBUWVBFU1t0XSxzdWI6Jycsc2VjdGlvbnM6W10sc2lnbjpbJ9ij2YXZitmGINin2YTZhdiu2LLZhicsJ9in',
'2YTZhdmH2YbYr9izINin2YTZhdiz2KTZiNmEJywn2YXYr9mK2LEg2KfZhNmF2K7Yp9iy2YYnXX07CiAgY29uc3QgZGF0ZWQ9REFURUQuaW5jbHVkZXModCk7',
'CiAgUi5zdWI9KGRhdGVkPyfYtNmH2LEgJyttb250aE5hbWUodWkucE1vbnRoKTon2KrYp9ix2YrYriAnK3RvZGF5KCkpKycgwrcgJysodWkucFdoPyfZhdiu',
'2LLZhiAnK3VpLnBXaDon2KfZhNmF2K7YstmG2YrZhicpOwogIGNvbnN0IGl0ZW1zPUlURU1TLmZpbHRlcihpPT4hKHQ9PT0nc2hlZXQnJiZ1aS5wTG9jKXx8',
'd2hzLnNvbWUodz0+U3RyaW5nKHc9PT0nQUJFU08nP2kubG9jQTppLmxvY0IpLnRvTG93ZXJDYXNlKCkuaW5jbHVkZXModWkucExvYy50b0xvd2VyQ2FzZSgp',
'KSkpOwogIGlmKHQ9PT0nbW92ZXMnKVIuc2VjdGlvbnMucHVzaCh7aDon2KfZhNit2LHZg9in2KogKCcrbXYoKS5sZW5ndGgrJyknLGhlYWRzOk1IRUFELHJv',
'd3M6bXYoKS5tYXAobXJvdyl9KTsKICBpZih0PT09J2RpZmYnKVIuc2VjdGlvbnMucHVzaCh7aDon2KrYs9mI2YrYp9iqINin2YTYrNix2K8nLGhlYWRzOk1I',
'RUFELHJvd3M6bXYoKS5maWx0ZXIobT0+U3RyaW5nKG0udHlwZSkuc3RhcnRzV2l0aCgnU3RvY2sgQWRqdXN0bWVudCcpKS5tYXAobXJvdyl9KTsKICBpZih0',
'PT09J3NoZWV0Jyl7Y29uc3Qgcm93cz1bXTtmb3IoY29uc3QgdyBvZiB3aHMpZm9yKGNvbnN0IGkgb2YgaXRlbXMpcm93cy5wdXNoKFtyb3dzLmxlbmd0aCsx',
'LHcsY2QoaS5pZCksaS5uYW1lLCh3PT09J0FCRVNPJz9pLmxvY0E6aS5sb2NCKXx8JycsaS51bml0LC4uLih1aS5ibGluZD9bXTpbZm10KGF2KGkuaWQsdykp',
'XSksJycsJycsJyddKTsKICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2KfZhNij2LXZhtin2YEgKCcrcm93cy5sZW5ndGgrJyknLGhlYWRzOlsn2YUnLCfYp9mE',
'2YXYrtiy2YYnLCfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZhdmI2YLYuScsJ9in2YTZiNit2K/YqScsLi4uKHVpLmJsaW5kP1tdOlsn2LHYtdmK',
'2K8g2KfZhNmG2LjYp9mFJ10pLCfYp9mE2LnYr9ivINin2YTZgdi52YTZiicsJ9in2YTZgdix2YInLCfZhdmE2KfYrdi42KfYqiddLHJvd3N9KTtSLnNpZ249',
'WyfYp9mE2YLYp9im2YUg2KjYp9mE2KzYsdivJywn2KPZhdmK2YYg2KfZhNmF2K7YstmGJywn2YXYr9mK2LEg2KfZhNmF2K7Yp9iy2YYnXX0KICBpZih0PT09',
'J3Nlc3Npb24nKXtjb25zdCByb3dzPU9iamVjdC5lbnRyaWVzKHVpLmRvbmUpLm1hcCgoW2ssZF0pPT57Y29uc3RbaWQsd109ay5zcGxpdCgnfCcpO3JldHVy',
'blt3LGNkKGlkKSxubShpZCksZm10KGQuc3lzKSxmbXQoZC5hY3QpLGZtdChkLmFjdC1kLnN5cyksZC5hY3Q9PT1kLnN5cz8n2YXYt9in2KjZgic6ZC5hY3Q+',
'ZC5zeXM/J9iy2YrYp9iv2KknOifYudis2LInXX0pLmZpbHRlcihyPT4hdWkucFdofHxyWzBdPT09dWkucFdoKTsKICAgIFIuc3ViPSfYqtin2LHZitiuICcr',
'dG9kYXkoKTtSLnNlY3Rpb25zLnB1c2goe2g6J9in2YTYo9i12YbYp9mBINin2YTYqtmKINiq2YUg2KzYsdiv2YfYpyAoJytyb3dzLmxlbmd0aCsnKScsaGVh',
'ZHM6WyfYp9mE2YXYrtiy2YYnLCfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZhti42KfZhScsJ9in2YTZgdi52YTZiicsJ9in2YTZgdix2YInLCfY',
'p9mE2YbYqtmK2KzYqSddLHJvd3N9KTtSLnNpZ249WyfYp9mE2YLYp9im2YUg2KjYp9mE2KzYsdivJywn2KPZhdmK2YYg2KfZhNmF2K7YstmGJywn2YXYr9mK',
'2LEg2KfZhNmF2K7Yp9iy2YYnXX0KICBpZih0PT09J2ludicpewogICAgY29uc3QgeW09dWkucE1vbnRoOwogICAgaWYoeW08JzIwMjYtMTInKVIuc2VjdGlv',
'bnMucHVzaCh7aDon2KfZhNis2LHYryDYp9mE2LTZh9ix2Yog2KfZhNmD2KfZhdmEINmK2KjYr9ijINmF2YYg2K/Zitiz2YXYqNixIDIwMjYgKNix2LXZitiv',
'INij2YjZhCDYp9mE2YXYr9ipIDMwINmG2YjZgdmF2KjYsSkuINin2K7YqtixINiv2YrYs9mF2KjYsSDYo9mIINio2LnYr9mHJyxoZWFkczpbJ+KAlCddLHJv',
'd3M6W119KTsKICAgIGVsc2V7CiAgICAgIGNvbnN0IEE9e30sZz1rPT5BW2tdfHwoQVtrXT17aW5uOjAsb3V0OjAsbGF0ZXI6MCxkbTowLGxkOjB9KTsKICAg',
'ICAgZm9yKGNvbnN0IHggb2YgVFgpe2NvbnN0IG1vPVN0cmluZyh4LmRhdGUpLnNsaWNlKDAsNyksYT1nKHguaXRlbSsnfCcreC53aCksZT0oVFlQRVNbeC50',
'eXBlXT8uWzFdfHwwKSpudW0oeC5xdHkpLHE9bnVtKHgucXR5KTsKICAgICAgICBpZihtbz55bSl7YS5sYXRlcis9ZTtpZih4LnR5cGU9PT0nRGFtYWdlZCBS',
'ZXR1cm4nKWEubGQrPXE7aWYoeC50eXBlPT09J0RhbWFnZWQgRGlzcG9zYWwnKWEubGQtPXF9CiAgICAgICAgZWxzZSBpZihtbz09PXltKXtlPjA/YS5pbm4r',
'PWU6YS5vdXQtPWU7aWYoeC50eXBlPT09J0RhbWFnZWQgUmV0dXJuJylhLmRtKz1xfX0KICAgICAgY29uc3Qgcm93cz1bXSx0b3Q9WzAsMCwwLDAsMCwwXTsK',
'ICAgICAgZm9yKGNvbnN0IGkgb2YgaXRlbXMpZm9yKGNvbnN0IHcgb2Ygd2hzKXtjb25zdCBzPVNUW2kuaWQrJ3wnK3ddLGE9ZyhpLmlkKyd8Jyt3KSxjbG9z',
'ZT1zLmF2LWEubGF0ZXIsb3Blbj1jbG9zZS1hLmlubithLm91dCxkRW5kPXMuZGFtLWEubGQsdj1bb3BlbixhLmlubixhLm91dCxjbG9zZSxhLmRtLGRFbmRd',
'OwogICAgICAgIGlmKHVpLnBBY3RpdmUmJiF2LnNvbWUoeD0+eCkpY29udGludWU7di5mb3JFYWNoKCh4LGspPT50b3Rba10rPXgpO3Jvd3MucHVzaChbaS5j',
'b2RlLGkubmFtZSxpLnVuaXQsdywuLi52Lm1hcChmbXQpXSl9CiAgICAgIHJvd3MucHVzaChbJycsJ9in2YTYpdis2YXYp9mE2YonLCcnLCcnLC4uLnRvdC5t',
'YXAoZm10KV0pOwogICAgICBSLnNlY3Rpb25zLnB1c2goe2g6J9in2YTYrNix2K8g2KfZhNmD2KfZhdmEICgnKyhyb3dzLmxlbmd0aC0xKSsnINio2YbYrykg',
'4oCUINin2YTYsdi12YrYryDYp9mE2KfZgdiq2KrYp9it2Yog2YjYp9mE2K7Yqtin2YXZiiDZh9mIINin2YTZhdiq2KfYrSDZgdmC2LcgKNio2K/ZiNmGINin',
'2YTYqtin2YTZgSknLGhlYWRzOlsn2KfZhNmD2YjYrycsJ9in2YTZiNi12YEnLCfYp9mE2YjYrdiv2KknLCfYp9mE2YXYrtiy2YYnLCfYp9mE2LHYtdmK2K8g',
'2KfZhNin2YHYqtiq2KfYrdmKICjYqNiv2YjZhiDYp9mE2KrYp9mE2YEpJywn2YjYp9ix2K8nLCfYtdin2K/YsScsJ9in2YTYsdi12YrYryDYp9mE2K7Yqtin',
'2YXZiicsJ9iq2KfZhNmBINin2YTYtNmH2LEnLCfYpdis2YXYp9mE2Yog2KfZhNiq2KfZhNmBINii2K7YsSDYp9mE2LTZh9ixJ10scm93c30pOwogICAgICBS',
'LnNlY3Rpb25zLnB1c2goe2g6J9in2YTYudmG2KfYtdixINin2YTYqtin2YTZgdipINiu2YTYp9mEINin2YTYtNmH2LEnLGhlYWRzOlsn2KfZhNiq2KfYsdmK',
'2K4nLCfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZhdiu2LLZhicsJ9in2YTZg9mF2YrYqScsJ9in2YTYs9mK2LHZitin2YQnLCfYsdmC2YUg2KfZ',
'hNil2LDZhicsJ9in2YTZhdmI2YLYuSddLHJvd3M6bXYoKS5maWx0ZXIobT0+bS50eXBlPT09J0RhbWFnZWQgUmV0dXJuJykubWFwKG09PlttLmRhdGUsY2Qo',
'bS5pdGVtKSxubShtLml0ZW0pLG0ud2h8fCfigJQnLGZtdChtLnF0eSksbS5zZXJpYWx8fCcnLG0ucmVmfHwnJyxtLmxvY3x8JyddKX0pOwogICAgfQogICAg',
'Ui5zaWduPVsn2KPZhdmK2YYg2KfZhNmF2K7YstmGJywn2KfZhNmF2YfZhtiv2LMg2KfZhNmF2LPYpNmI2YQnLCfZhdiv2YrYsSDYp9mE2YXYrtin2LLZhidd',
'OwogIH0KICBpZih0PT09J2N1c3RvZHknKXsKICAgIGNvbnN0IG9wZW49ZXh0cmEudG9vbHMuZmlsdGVyKHg9PiF4LmJhY2smJighdWkucFdofHx4LndoPT09',
'dWkucFdoKSYmKCF1aS5wUGVyc29ufHx4Lndobz09PXVpLnBQZXJzb24pKSxwZW9wbGU9Wy4uLm5ldyBTZXQob3Blbi5tYXAoeD0+eC53aG8pKV0uc29ydCgp',
'OwogICAgUi5zdWI9J9iq2KfYsdmK2K4gJyt0b2RheSgpO1Iuc2lnbj1bXTsKICAgIGZvcihjb25zdCBwIG9mIHBlb3BsZSlSLnNlY3Rpb25zLnB1c2goe2g6',
'J9in2YTYudmH2K/YqSDYp9mE2LTYrti12YrYqTogJytwLHBiOnRydWUsaGVhZHM6WyfZhScsJ9mD2YjYryDYp9mE2KPYr9in2KknLCfYp9mE2KPYr9in2Kkg',
'LyDYp9mE2KzZh9in2LInLCfYp9mE2LHZgtmFINin2YTYqtiz2YTYs9mE2YonLCfYp9mE2YXYrtiy2YYnLCfYqtin2LHZitiuINin2YTYtdix2YEnLCfZhdmI',
'2LnYryDYp9mE2KXYsdis2KfYuScsJ9ix2YLZhSDYp9mE2KXYsNmGJ10scm93czpvcGVuLmZpbHRlcih4PT54Lndobz09PXApLm1hcCgoeCxrKT0+W2srMSx4',
'LmNvZGUseC5uYW1lLHguc2VyaWFsLHgud2gseC5kYXRlLHguZHVlfHwnJyx4LnJlZnx8JyddKSxwbGVkZ2U6J9ij2YLYsSDYo9mG2KcgJytwKycg2KjYp9iz',
'2KrZhNin2YUg2KfZhNij2K/ZiNin2Kog2YjYp9mE2YXYudiv2KfYqiDYp9mE2YXYqNmK2YbYqSDYo9i52YTYp9mHINio2K3Yp9mE2Kkg2LPZhNmK2YXYqdiM',
'INmI2KPYqti52YfYryDYqNin2YTZhdit2KfZgdi42Kkg2LnZhNmK2YfYpyDZiNil2LnYp9iv2KrZh9inINi52YbYryDYp9mE2LfZhNioINij2Ygg2LnZhtiv',
'INin2YbYqtmH2KfYoSDYp9mE2LnZhdmE2Iwg2YjYo9iq2K3ZhdmEINmF2LPYpNmI2YTZitipINmB2YLYr9mH2Kcg2KPZiCDYqtmE2YHZh9inLicsc2lnbjpb',
'J9in2YTZhdiz2KrZhNmFOiAnK3AsJ9ij2YXZitmGINin2YTZhdiu2LLZhicsJ9in2YTZhdmH2YbYr9izINin2YTZhdiz2KTZiNmEJ119KTsKICAgIGlmKCFw',
'ZW9wbGUubGVuZ3RoKVIuc2VjdGlvbnMucHVzaCh7aDon2YTYpyDYqtmI2KzYryDYudmH2K8g2YXZgdiq2YjYrdipJyxoZWFkczpbJ+KAlCddLHJvd3M6W119',
'KTsKICB9CiAgaWYodD09PSdtb250aGx5Jyl7CiAgICBjb25zdCBNPW12KCksc3VtPSh3LHR5cGVzKT0+TS5maWx0ZXIobT0+bS53aD09PXcmJnR5cGVzLmlu',
'Y2x1ZGVzKG0udHlwZSkpLnJlZHVjZSgocyxtKT0+cytudW0obS5xdHkpLDApOwogICAgY29uc3QgbGluZXM9W1sn2KfZhNi12LHZgScsWydJc3N1ZSddXSxb',
'J9in2LPYqtmE2KfZhSDYqNi22KfYudipJyxbJ1JlY2VpcHQnLCdTaGlwbWVudCBSZWNlaXB0J11dLFsn2KrYrdmI2YrZhCDYtdin2K/YsScsWydUcmFuc2Zl',
'ciBPdXQnXV0sWyfYqtit2YjZitmEINmI2KfYsdivJyxbJ1RyYW5zZmVyIEluJ11dLFsn2KXYsdis2KfYuSDYs9mE2YrZhSDZhNmE2YXYrtiy2YYnLFsnUmV0',
'dXJuIHRvIFN0b2NrJ11dLFsn2KXYsdis2KfYuSDYqtin2YTZgScsWydEYW1hZ2VkIFJldHVybiddXSxbJ9iq2LPZiNmK2Kkg2KzYsdivINio2KfZhNiy2YrY',
'p9iv2KknLFsnU3RvY2sgQWRqdXN0bWVudCAoKyknXV0sWyfYqtiz2YjZitipINis2LHYryDYqNin2YTYudis2LInLFsnU3RvY2sgQWRqdXN0bWVudCAoLSkn',
'XV1dOwogICAgUi5zZWN0aW9ucy5wdXNoKHtoOifZhdmE2K7YtSDYp9mE2LTZh9ixICjZg9mF2YrYp9iqKScsaGVhZHM6WyfYp9mE2KjZitin2YYnLC4uLndo',
'cywn2KfZhNil2KzZhdin2YTZiiddLHJvd3M6bGluZXMubWFwKChbbCx0eV0pPT57Y29uc3QgcT13aHMubWFwKHc9PnN1bSh3LHR5KSk7cmV0dXJuW2wsLi4u',
'cS5tYXAoZm10KSxmbXQocS5yZWR1Y2UoKGEsYyk9PmErYywwKSldfSl9KTsKICAgIGNvbnN0IHVzZWQ9e307TS5maWx0ZXIobT0+bS50eXBlPT09J0lzc3Vl',
'JykuZm9yRWFjaChtPT51c2VkW20uaXRlbV09KHVzZWRbbS5pdGVtXXx8MCkrbnVtKG0ucXR5KSk7CiAgICBjb25zdCB0b3A9T2JqZWN0LmVudHJpZXModXNl',
'ZCkuc29ydCgoYSxiKT0+YlsxXS1hWzFdKTsKICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2KPZg9ir2LEg2KfZhNij2LXZhtin2YEg2LXYsdmB2YvYpycsaGVh',
'ZHM6WyfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZhdi12LHZiNmBJywn2KfZhNix2LXZitivINin2YTYrdin2YTZiicsJ9in2YTYrdin2YTYqSDY',
'p9mE2K3Yp9mE2YrYqSddLHJvd3M6dG9wLnNsaWNlKDAsMTUpLm1hcCgoW2lkLHFdKT0+e2NvbnN0IGk9QllbaWRdO3JldHVybltjZChpZCksbm0oaWQpLGZt',
'dChxKSxpP2ZtdChhdihpZCx1aS5wV2gpKTonJyxpP1NOQU1FW3N0YXR1cyhpLHVpLnBXaCldOicnXX0pfSk7CiAgICBSLnNlY3Rpb25zLnB1c2goe2g6J9ij',
'2LXZhtin2YEg2LXZj9ix2YHYqiDYrtmE2KfZhCDYp9mE2LTZh9ixINmI2LHYtdmK2K/Zh9inINin2YTYrdin2YTZiiDZhtin2YLYtScsaGVhZHM6WyfYp9mE',
'2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTYsdi12YrYryDYp9mE2K3Yp9mE2YonLCfYp9mE2K3YryDYp9mE2KPYr9mG2YknXSxyb3dzOnRvcC5maWx0ZXIo',
'KFtpZF0pPT5CWVtpZF0mJnN0YXR1cyhCWVtpZF0sdWkucFdoKSE9PSdPSycpLm1hcCgoW2lkXSk9PltjZChpZCksbm0oaWQpLGZtdChhdihpZCx1aS5wV2gp',
'KSxmbXQobWluT2YoQllbaWRdKSldKX0pOwogICAgY29uc3QgcGVuZD1UWC5maWx0ZXIoeD0+U3RyaW5nKHguZGF0ZSkuc3RhcnRzV2l0aCh1aS5wTW9udGgp',
'JiYoIXVpLnBXaHx8eC53aD09PXVpLnBXaCkmJmNoZWNrKHgpKTsKICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2K3YsdmD2KfYqiDYqtit2KrYp9isINmF2LHY',
'p9is2LnYqScsaGVhZHM6WyfYp9mE2KrYp9ix2YrYricsJ9in2YTYrdix2YPYqScsJ9in2YTZiNi12YEnLCfYsdmC2YUg2KfZhNil2LDZhicsJ9in2YTZhdmE',
'2KfYrdi42KknXSxyb3dzOnBlbmQubWFwKHg9Plt4LmRhdGUsdG5hbWUoeC50eXBlKSxubSh4Lml0ZW0pLHgucmVmfHwnJyxjaGVjayh4KV0pfSk7CiAgICBS',
'LnNlY3Rpb25zLnB1c2goe2g6J9i52YfYryDYp9mE2KPYr9mI2KfYqiDYp9mE2YXZgdiq2YjYrdipINit2KfZhNmK2YvYpycsaGVhZHM6WyfYp9mE2KPYr9in',
'2KknLCfYp9mE2YXYs9iq2YTZhScsJ9in2YTZhdiu2LLZhicsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScsJ9mF2YjYudivINin2YTYpdix2KzYp9i5J10scm93',
'czpleHRyYS50b29scy5maWx0ZXIoeD0+IXguYmFjayYmKCF1aS5wV2h8fHgud2g9PT11aS5wV2gpKS5tYXAoeD0+W3gubmFtZSx4Lndobyx4LndoLHguZGF0',
'ZSx4LmR1ZXx8JyddKX0pOwogIH0KICByZXR1cm4gUjsKfQpjb25zdCB0Ymw9KGhlYWRzLHJvd3MpPT5gPHRhYmxlPjx0aGVhZD48dHI+JHtoZWFkcy5tYXAo',
'aD0+YDx0aD4ke2VzYyhoKX08L3RoPmApLmpvaW4oJycpfTwvdHI+PC90aGVhZD48dGJvZHk+JHtyb3dzLm1hcChyPT5gPHRyPiR7ci5tYXAoYz0+YDx0ZD4k',
'e2MmJnR5cGVvZiBjPT09J29iamVjdCc/KFBIUkUudGVzdChjLmltZyk/YDxpbWcgY2xhc3M9ImNpIiBzcmM9IiR7Yy5pbWd9IiBhbHQ9IiI+YDonJyk6YDxi',
'ZGk+JHtlc2MoYyl9PC9iZGk+YH08L3RkPmApLmpvaW4oJycpfTwvdHI+YCkuam9pbignJyl8fGA8dHI+PHRkIGNvbHNwYW49IiR7aGVhZHMubGVuZ3RofSI+',
'2YTYpyDYqtmI2KzYryDYqNmK2KfZhtin2Ko8L3RkPjwvdHI+YH08L3Rib2R5PjwvdGFibGU+YDsKY29uc3QgcGFwZXI9Uj0+YDxkaXYgY2xhc3M9InBhcGVy',
'Ij48ZGl2IGNsYXNzPSJwaCI+PGRpdj48YiBzdHlsZT0iZm9udC1zaXplOjE4cHgiPiR7ZXNjKGJyYW5kLmNvbXBhbnkpfTwvYj48ZGl2IHN0eWxlPSJmb250',
'LXNpemU6MTZweCI+JHtlc2MoUi50aXRsZSl9PC9kaXY+PGRpdj4ke2VzYyhSLnN1Yil9PC9kaXY+PC9kaXY+JHticmFuZC5sb2dvP2A8aW1nIHNyYz0iJHti',
'cmFuZC5sb2dvfSIgYWx0PSIiPmA6Jyd9PC9kaXY+JHtSLnNlY3Rpb25zLm1hcChzPT5gPGRpdiBjbGFzcz0ic2VjICR7cy5wYj8ncGInOicnfSI+PGgzPiR7',
'ZXNjKHMuaCl9PC9oMz4ke3RibChzLmhlYWRzLHMucm93cyl9JHtzLnBsZWRnZT9gPHA+JHtlc2Mocy5wbGVkZ2UpfTwvcD5gOicnfSR7cy5zaWduP2A8ZGl2',
'IGNsYXNzPSJzaWduIj4ke3Muc2lnbi5tYXAoeD0+YDxkaXY+JHtlc2MoeCl9PC9kaXY+YCkuam9pbignJyl9PC9kaXY+YDonJ308L2Rpdj5gKS5qb2luKCcn',
'KX0ke1Iuc2lnbi5sZW5ndGg/YDxkaXYgY2xhc3M9InNpZ24iPiR7Ui5zaWduLm1hcChzPT5gPGRpdj4ke2VzYyhzKX08L2Rpdj5gKS5qb2luKCcnKX08L2Rp',
'dj5gOicnfTwvZGl2PmA7ClZJRVdTLnByaW50PSgpPT57CiAgY29uc3QgdD11aS5wVHlwZSxkYXRlZD1EQVRFRC5pbmNsdWRlcyh0KSxsb2M9dD09PSdzaGVl',
'dCcscGVvcGxlPVsuLi5uZXcgU2V0KGV4dHJhLnRvb2xzLmZpbHRlcih4PT4heC5iYWNrKS5tYXAoeD0+eC53aG8pKV0uc29ydCgpOwogIHJldHVybiBgPGRp',
'diBjbGFzcz0iY2FyZCBncmlkIj48ZGl2IGNsYXNzPSJmb3JtIj48bGFiZWw+2YbZiNi5INin2YTZiNix2YLYqTxzZWxlY3QgaWQ9InBUeXBlIj4ke09iamVj',
'dC5lbnRyaWVzKFBUWVBFUykubWFwKChbayx2XSk9PmA8b3B0aW9uIHZhbHVlPSIke2t9IiAke3Q9PT1rPydzZWxlY3RlZCc6Jyd9PiR7dn08L29wdGlvbj5g',
'KS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPiR7ZGF0ZWQ/YDxsYWJlbD7Yp9mE2LTZh9ixPHNlbGVjdCBpZD0icE1vbnRoIj4ke21vbnRoTGlzdCgpLm1h',
'cChtPT5gPG9wdGlvbiB2YWx1ZT0iJHttfSIgJHttPT09dWkucE1vbnRoPydzZWxlY3RlZCc6Jyd9PiR7bW9udGhOYW1lKG0pfTwvb3B0aW9uPmApLmpvaW4o',
'JycpfTwvc2VsZWN0PjwvbGFiZWw+YDonJ308bGFiZWw+2KfZhNmF2K7YstmGJHt3aFNlbCgncFdoJyx1aS5wV2gsdHJ1ZSl9PC9sYWJlbD4ke2xvYz9gPGxh',
'YmVsPtiq2LXZgdmK2Kkg2KjYp9mE2YXZiNmC2Lk8aW5wdXQgaWQ9InBMb2MiIHZhbHVlPSIke2VzYyh1aS5wTG9jKX0iIHBsYWNlaG9sZGVyPSJTZWN0aW9u',
'KEYpIj48L2xhYmVsPmA6Jyd9JHt0PT09J2N1c3RvZHknP2A8bGFiZWw+2KfZhNi02K7YtTxzZWxlY3QgaWQ9InBQZXJzb24iPjxvcHRpb24gdmFsdWU9IiI+',
'2YPZhCDYo9i12K3Yp9ioINin2YTYudmH2K/YqTwvb3B0aW9uPiR7cGVvcGxlLm1hcChwPT5gPG9wdGlvbiAke3A9PT11aS5wUGVyc29uPydzZWxlY3RlZCc6',
'Jyd9PiR7ZXNjKHApfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+YDonJ308L2Rpdj4KICAke3Q9PT0naW52Jz9gPGxhYmVsIHN0eWxl',
'PSJtYXJnaW4tdG9wOjhweCI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBpZD0icEFjdGl2ZSIgc3R5bGU9IndpZHRoOmF1dG8iICR7dWkucEFjdGl2ZT8nY2hl',
'Y2tlZCc6Jyd9PiDYp9mE2KPYtdmG2KfZgSDYp9mE2YTZiiDZhNmH2Kcg2LHYtdmK2K8g2KPZiCDYrdix2YPYqSDZgdmC2Lc8L2xhYmVsPmA6Jyd9CiAgJHt0',
'PT09J3NoZWV0Jz9gPGxhYmVsIHN0eWxlPSJtYXJnaW4tdG9wOjhweCI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBpZD0iYmxpbmQiIHN0eWxlPSJ3aWR0aDph',
'dXRvIiAke3VpLmJsaW5kPydjaGVja2VkJzonJ30+INis2LHYryDYo9i52YXZiSAo2YXZhiDYutmK2LEg2YXYpyDZiti42YfYsSDYsdi12YrYryDYp9mE2YbY',
'uNin2YUpPC9sYWJlbD5gOicnfQogIDxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6MTJweCI+JHt3aW5kb3cuY2xhdWRlPycnOic8YnV0dG9u',
'IGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0icHJpbnQiPti32KjYp9i52KkgLyDYrdmB2LggUERGPC9idXR0b24+J308YnV0dG9uIGNsYXNzPSJidG4gJHt3',
'aW5kb3cuY2xhdWRlPydwcmknOicnfSIgZGF0YS1hY3Q9IndvcmQiPtiq2YbYstmK2YQgV29yZDwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1h',
'Y3Q9ImNvcHkiPtmG2LPYriDZhNmE2LXZgtmHINmB2YogV29yZDwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InhscyI+2KrZhtiy2YrZ',
'hCBFeGNlbCAoQ1NWKTwvYnV0dG9uPjwvZGl2PjwvZGl2PiR7cGFwZXIoYnVpbGRSZXBvcnQoKSl9YDsKfTsKZnVuY3Rpb24gY29weVJlcG9ydCgpe2NvbnN0',
'IGVsPSQoJyNkbGdbb3Blbl0gLnBhcGVyJyl8fCQoJy5wYXBlcicpLHI9ZG9jdW1lbnQuY3JlYXRlUmFuZ2UoKTtyLnNlbGVjdE5vZGVDb250ZW50cyhlbCk7',
'Y29uc3Qgcz1nZXRTZWxlY3Rpb24oKTtzLnJlbW92ZUFsbFJhbmdlcygpO3MuYWRkUmFuZ2Uocik7bGV0IG9rPWZhbHNlO3RyeXtvaz1kb2N1bWVudC5leGVj',
'Q29tbWFuZCgnY29weScpfWNhdGNoKGUpe31zLnJlbW92ZUFsbFJhbmdlcygpO3RvYXN0KG9rPyfYqtmFINin2YTZhtiz2K4uINin2YTYtdmC2Ycg2YHZiiBX',
'b3JkJzon2KrYudiw2LEg2KfZhNmG2LPYri4g2K3Yr9ivINin2YTYrNiv2YjZhCDZiNin2YbYs9iu2Ycg2YrYr9mI2YrZi9inJyl9CmZ1bmN0aW9uIGRvUHJp',
'bnQoUil7bGV0IHA9JCgnI3ByaW50Jyk7aWYoIXApe3A9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnZGl2Jyk7cC5pZD0ncHJpbnQnO2RvY3VtZW50LmJvZHku',
'YXBwZW5kQ2hpbGQocCl9cC5pbm5lckhUTUw9cGFwZXIoUnx8YnVpbGRSZXBvcnQoKSk7c2V0VGltZW91dCgoKT0+d2luZG93LnByaW50KCksMTUwKX0KZnVu',
'Y3Rpb24gZG9Dc3YoKXtjb25zdCBSPWJ1aWxkUmVwb3J0KCkscm93cz1bW2JyYW5kLmNvbXBhbnldLFtSLnRpdGxlLFIuc3ViXV07Zm9yKGNvbnN0IHMgb2Yg',
'Ui5zZWN0aW9ucylyb3dzLnB1c2goW10sW3MuaF0scy5oZWFkcywuLi5zLnJvd3MpO2Nzdih1aS5wVHlwZSsnLScrdWkucE1vbnRoKycuY3N2Jyxyb3dzLm1h',
'cChyPT5yLm1hcChjPT50eXBlb2YgYyE9PSdzdHJpbmcnP2M6L14tPyhbMS05XVxkezAsMn0oLFxkezN9KSt8WzEtOV1cZCp8MCkoXC5cZCspPyQvLnRlc3Qo',
'Yyk/TnVtYmVyKGMucmVwbGFjZSgvLC9nLCcnKSk6QkJMLnQoYykpKSl9CgovKiBhIHNtYWxsIC5kb2N4IHdyaXRlcjogYSBaSVAgd2l0aCBzdG9yZWQgZW50',
'cmllcyAqLwpjb25zdCBDUkM9QXJyYXkuZnJvbSh7bGVuZ3RoOjI1Nn0sKF8sbik9PntsZXQgYz1uO2ZvcihsZXQgaz0wO2s8ODtrKyspYz1jJjE/MHhFREI4',
'ODMyMF4oYz4+PjEpOmM+Pj4xO3JldHVybiBjPj4+MH0pOwpmdW5jdGlvbiB6aXAoZmlsZXMpewogIGNvbnN0IGVuYz1uZXcgVGV4dEVuY29kZXIoKSxwYXJ0',
'cz1bXSxkaXI9W107bGV0IG9mZj0wOwogIGNvbnN0IHU9KG4sbGVuKT0+QXJyYXkuZnJvbSh7bGVuZ3RoOmxlbn0sKF8saSk9PihuPj4+KDgqaSkpJjI1NSk7',
'CiAgZm9yKGNvbnN0W25hbWUsY29udGVudF1vZiBmaWxlcyl7CiAgICBjb25zdCBuYj1lbmMuZW5jb2RlKG5hbWUpLGRhdGE9dHlwZW9mIGNvbnRlbnQ9PT0n',
'c3RyaW5nJz9lbmMuZW5jb2RlKGNvbnRlbnQpOmNvbnRlbnQ7bGV0IGM9fjA7Zm9yKGNvbnN0IHggb2YgZGF0YSljPUNSQ1soY154KSYyNTVdXihjPj4+OCk7',
'Yz1+Yz4+PjA7CiAgICBjb25zdCBjb21tb249Wy4uLnUoMjAsMiksLi4udSgweDgwMCwyKSwuLi51KDAsMiksLi4udSgwLDIpLC4uLnUoMHg1QjkxLDIpLC4u',
'LnUoYyw0KSwuLi51KGRhdGEubGVuZ3RoLDQpLC4uLnUoZGF0YS5sZW5ndGgsNCksLi4udShuYi5sZW5ndGgsMiksLi4udSgwLDIpXTsKICAgIGNvbnN0IGxv',
'Y2FsPW5ldyBVaW50OEFycmF5KFsuLi51KDB4MDQwMzRiNTAsNCksLi4uY29tbW9uXSk7cGFydHMucHVzaChsb2NhbCxuYixkYXRhKTsKICAgIGRpci5wdXNo',
'KG5ldyBVaW50OEFycmF5KFsuLi51KDB4MDIwMTRiNTAsNCksLi4udSgyMCwyKSwuLi5jb21tb24sLi4udSgwLDIpLC4uLnUoMCwyKSwuLi51KDAsMiksLi4u',
'dSgwLDQpLC4uLnUob2ZmLDQpXSksbmIpOwogICAgb2ZmKz1sb2NhbC5sZW5ndGgrbmIubGVuZ3RoK2RhdGEubGVuZ3RoOwogIH0KICBjb25zdCBzaXplPWRp',
'ci5yZWR1Y2UoKHMsYSk9PnMrYS5sZW5ndGgsMCk7CiAgcmV0dXJuIG5ldyBCbG9iKFsuLi5wYXJ0cywuLi5kaXIsbmV3IFVpbnQ4QXJyYXkoWy4uLnUoMHgw',
'NjA1NGI1MCw0KSwuLi51KDAsNCksLi4udShmaWxlcy5sZW5ndGgsMiksLi4udShmaWxlcy5sZW5ndGgsMiksLi4udShzaXplLDQpLC4uLnUob2ZmLDQpLC4u',
'LnUoMCwyKV0pXSx7dHlwZTonYXBwbGljYXRpb24vdm5kLm9wZW54bWxmb3JtYXRzLW9mZmljZWRvY3VtZW50LndvcmRwcm9jZXNzaW5nbWwuZG9jdW1lbnQn',
'fSk7Cn0KY29uc3QgeG1sPXM9PmVzYyhTdHJpbmcocz8/JycpLnJlcGxhY2UoL1tceDAwLVx4MDhceDBCXHgwQ1x4MEUtXHgxRl0vZywnJykpOwphc3luYyBm',
'dW5jdGlvbiBkb1dvcmQoUjAsZm5hbWUpewogIGNvbnN0IFI9UjB8fGJ1aWxkUmVwb3J0KCksZW49QkJMLmxhbmc9PT0nZW4nLGJpZGk9ZW4/Jyc6Jzx3OmJp',
'ZGkvPic7CiAgY29uc3QgcnVuPSh0LHN6LGJvbGQpPT57dD1CQkwudChTdHJpbmcodD8/JycpKTtjb25zdCBhcj0vW1x1MDYwMC1cdTA2RkZdLy50ZXN0KHQp',
'O3JldHVybiBgPHc6cj48dzpyUHI+PHc6ckZvbnRzIHc6YXNjaWk9IkNhbGlicmkiIHc6aEFuc2k9IkNhbGlicmkiIHc6Y3M9IkFyaWFsIi8+JHtib2xkPyc8',
'dzpiLz48dzpiQ3MvPic6Jyd9PHc6c3ogdzp2YWw9IiR7c3p9Ii8+PHc6c3pDcyB3OnZhbD0iJHtzen0iLz4ke2FyPyc8dzpydGwvPic6Jyd9PC93OnJQcj48',
'dzp0IHhtbDpzcGFjZT0icHJlc2VydmUiPiR7eG1sKHQpfTwvdzp0PjwvdzpyPmB9OwogIGNvbnN0IHBhcmE9KHQsc3o9MjAsYm9sZD1mYWxzZSk9PmA8dzpw',
'Pjx3OnBQcj4ke2JpZGl9PHc6c3BhY2luZyB3OmFmdGVyPSI2MCIvPjwvdzpwUHI+JHtydW4odCxzeixib2xkKX08L3c6cD5gOwogIGNvbnN0IGJvcmRlcj1b',
'J3RvcCcsJ2xlZnQnLCdib3R0b20nLCdyaWdodCcsJ2luc2lkZUgnLCdpbnNpZGVWJ10ubWFwKHM9PmA8dzoke3N9IHc6dmFsPSJzaW5nbGUiIHc6c3o9IjQi',
'IHc6Y29sb3I9IjgwODA4MCIvPmApLmpvaW4oJycpOwogIGNvbnN0IEg9J2h0dHA6JysnLycrJy9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9kcmF3aW5n',
'bWwvMjAwNi8nOwogIGNvbnN0IGltZ3M9W107Zm9yKGNvbnN0IHMgb2YgUi5zZWN0aW9ucylmb3IoY29uc3QgciBvZiBzLnJvd3MpZm9yKGNvbnN0IGMgb2Yg',
'cilpZihjJiZ0eXBlb2YgYz09PSdvYmplY3QnJiZQSFJFLnRlc3QoYy5pbWcpKXtjb25zdCBpbT1uZXcgSW1hZ2UoKTtpbS5zcmM9Yy5pbWc7YXdhaXQgaW0u',
'ZGVjb2RlKCk7Yy5rPSdySW1nJytpbWdzLmxlbmd0aDtjLnc9aW0ud2lkdGg7Yy5oPWltLmhlaWdodDtjLmJ5dGVzPVVpbnQ4QXJyYXkuZnJvbShhdG9iKGMu',
'aW1nLnNwbGl0KCcsJylbMV0pLHg9PnguY2hhckNvZGVBdCgwKSk7aW1ncy5wdXNoKGMpfQogIGNvbnN0IHBpYz1jPT57bGV0IGN5PTkwMDAwMCxjeD1NYXRo',
'LnJvdW5kKGN5KmMudy9jLmgpO2lmKGN4PjE1MDAwMDApe2N4PTE1MDAwMDA7Y3k9TWF0aC5yb3VuZChjeCpjLmgvYy53KX1jb25zdCBuPWltZ3MuaW5kZXhP',
'ZihjKTtyZXR1cm4gYDx3OnA+PHc6cj48dzpkcmF3aW5nPjx3cDppbmxpbmU+PHdwOmV4dGVudCBjeD0iJHtjeH0iIGN5PSIke2N5fSIvPjx3cDpkb2NQciBp',
'ZD0iJHtuKzEwfSIgbmFtZT0icCR7bn0iLz48YTpncmFwaGljPjxhOmdyYXBoaWNEYXRhIHVyaT0iJHtIfXBpY3R1cmUiPjxwaWM6cGljPjxwaWM6bnZQaWNQ',
'cj48cGljOmNOdlByIGlkPSIke24rMTB9IiBuYW1lPSJwJHtufS5qcGciLz48cGljOmNOdlBpY1ByLz48L3BpYzpudlBpY1ByPjxwaWM6YmxpcEZpbGw+PGE6',
'YmxpcCByOmVtYmVkPSIke2Mua30iLz48YTpzdHJldGNoPjxhOmZpbGxSZWN0Lz48L2E6c3RyZXRjaD48L3BpYzpibGlwRmlsbD48cGljOnNwUHI+PGE6eGZy',
'bT48YTpvZmYgeD0iMCIgeT0iMCIvPjxhOmV4dCBjeD0iJHtjeH0iIGN5PSIke2N5fSIvPjwvYTp4ZnJtPjxhOnByc3RHZW9tIHByc3Q9InJlY3QiLz48L3Bp',
'YzpzcFByPjwvcGljOnBpYz48L2E6Z3JhcGhpY0RhdGE+PC9hOmdyYXBoaWM+PC93cDppbmxpbmU+PC93OmRyYXdpbmc+PC93OnI+PC93OnA+YH07CiAgY29u',
'c3QgdGFibGU9KGhlYWRzLHJvd3MsdGFsbCk9PmA8dzp0Ymw+PHc6dGJsUHI+JHtlbj8nJzonPHc6YmlkaVZpc3VhbC8+J308dzp0YmxXIHc6dz0iNTAwMCIg',
'dzp0eXBlPSJwY3QiLz48dzp0YmxCb3JkZXJzPiR7Ym9yZGVyfTwvdzp0YmxCb3JkZXJzPjwvdzp0YmxQcj48dzp0YmxHcmlkPiR7aGVhZHMubWFwKCgpPT5g',
'PHc6Z3JpZENvbCB3Onc9IiR7TWF0aC5mbG9vcigxNTAwMC9oZWFkcy5sZW5ndGgpfSIvPmApLmpvaW4oJycpfTwvdzp0YmxHcmlkPiR7W2hlYWRzLC4uLihy',
'b3dzLmxlbmd0aD9yb3dzOltoZWFkcy5tYXAoKF8saSk9Pmk/Jyc6J9mE2Kcg2KrZiNis2K8g2KjZitin2YbYp9iqJyldKV0ubWFwKChyLGkpPT5gPHc6dHI+',
'JHtpPyh0YWxsPyc8dzp0clByPjx3OnRySGVpZ2h0IHc6dmFsPSIxMTAwIiB3OmhSdWxlPSJhdExlYXN0Ii8+PC93OnRyUHI+JzonJyk6Jzx3OnRyUHI+PHc6',
'dGJsSGVhZGVyLz48L3c6dHJQcj4nfSR7ci5tYXAoYz0+YDx3OnRjPjx3OnRjUHI+JHtpPycnOic8dzpzaGQgdzp2YWw9ImNsZWFyIiB3OmZpbGw9IkU3RTlF',
'RSIvPid9PC93OnRjUHI+JHtjJiZ0eXBlb2YgYz09PSdvYmplY3QnPyhjLms/cGljKGMpOic8dzpwLz4nKTpgPHc6cD48dzpwUHI+JHtiaWRpfTwvdzpwUHI+',
'JHtydW4oYywxNiwhaSl9PC93OnA+YH08L3c6dGM+YCkuam9pbignJyl9PC93OnRyPmApLmpvaW4oJycpfTwvdzp0Ymw+YDsKICBsZXQgbG9nbz0nJyxmaWxl',
'cz1bXTsKICBpZihicmFuZC5sb2dvKXsKICAgIGNvbnN0IGltZz1uZXcgSW1hZ2UoKTtpbWcuc3JjPWJyYW5kLmxvZ287YXdhaXQgaW1nLmRlY29kZSgpOwog',
'ICAgY29uc3QgY3k9NjQwMDAwLGN4PU1hdGgubWluKDI0MDAwMDAsTWF0aC5yb3VuZChjeSppbWcud2lkdGgvaW1nLmhlaWdodCkpOwogICAgZmlsZXMucHVz',
'aChbJ3dvcmQvbWVkaWEvbG9nby5wbmcnLFVpbnQ4QXJyYXkuZnJvbShhdG9iKGJyYW5kLmxvZ28uc3BsaXQoJywnKVsxXSksYz0+Yy5jaGFyQ29kZUF0KDAp',
'KV0pOwogICAgbG9nbz1gPHc6cD48dzpyPjx3OmRyYXdpbmc+PHdwOmlubGluZT48d3A6ZXh0ZW50IGN4PSIke2N4fSIgY3k9IiR7Y3l9Ii8+PHdwOmRvY1By',
'IGlkPSIxIiBuYW1lPSJsb2dvIi8+PGE6Z3JhcGhpYz48YTpncmFwaGljRGF0YSB1cmk9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL2Ry',
'YXdpbmdtbC8yMDA2L3BpY3R1cmUiPjxwaWM6cGljPjxwaWM6bnZQaWNQcj48cGljOmNOdlByIGlkPSIxIiBuYW1lPSJsb2dvLnBuZyIvPjxwaWM6Y052UGlj',
'UHIvPjwvcGljOm52UGljUHI+PHBpYzpibGlwRmlsbD48YTpibGlwIHI6ZW1iZWQ9InJMb2dvIi8+PGE6c3RyZXRjaD48YTpmaWxsUmVjdC8+PC9hOnN0cmV0',
'Y2g+PC9waWM6YmxpcEZpbGw+PHBpYzpzcFByPjxhOnhmcm0+PGE6b2ZmIHg9IjAiIHk9IjAiLz48YTpleHQgY3g9IiR7Y3h9IiBjeT0iJHtjeX0iLz48L2E6',
'eGZybT48YTpwcnN0R2VvbSBwcnN0PSJyZWN0Ii8+PC9waWM6c3BQcj48L3BpYzpwaWM+PC9hOmdyYXBoaWNEYXRhPjwvYTpncmFwaGljPjwvd3A6aW5saW5l',
'PjwvdzpkcmF3aW5nPjwvdzpyPjwvdzpwPmA7CiAgfQogIGNvbnN0IGJvZHk9bG9nbytwYXJhKGJyYW5kLmNvbXBhbnksMzIsdHJ1ZSkrcGFyYShSLnRpdGxl',
'LDI4LHRydWUpK3BhcmEoUi5zdWIpK1Iuc2VjdGlvbnMubWFwKChzLGkpPT4ocy5wYiYmaT8nPHc6cD48dzpyPjx3OmJyIHc6dHlwZT0icGFnZSIvPjwvdzpy',
'PjwvdzpwPic6JycpK3BhcmEocy5oLDIyLHRydWUpK3RhYmxlKHMuaGVhZHMscy5yb3dzKSsocy5wbGVkZ2U/cGFyYShzLnBsZWRnZSk6JycpKyhzLnNpZ24/',
'cGFyYSgnJykrcGFyYSgnJykrdGFibGUocy5zaWduLFtzLnNpZ24ubWFwKCgpPT4nICcpXSwxKTonJykpLmpvaW4oJycpKyhSLnNpZ24ubGVuZ3RoP3BhcmEo',
'JycpK3BhcmEoJycpK3RhYmxlKFIuc2lnbixbUi5zaWduLm1hcCgoKT0+JyAnKV0sMSk6JycpOwogIGNvbnN0IHJlbHM9KGxpc3QpPT5gPD94bWwgdmVyc2lv',
'bj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/PjxSZWxhdGlvbnNoaXBzIHhtbG5zPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxm',
'b3JtYXRzLm9yZy9wYWNrYWdlLzIwMDYvcmVsYXRpb25zaGlwcyI+JHtsaXN0fTwvUmVsYXRpb25zaGlwcz5gOwogIGltZ3MuZm9yRWFjaChjPT5maWxlcy5w',
'dXNoKFsnd29yZC9tZWRpYS8nK2MuaysnLmpwZycsYy5ieXRlc10pKTsKICBmaWxlcy51bnNoaWZ0KFsnW0NvbnRlbnRfVHlwZXNdLnhtbCcsJzw/eG1sIHZl',
'cnNpb249IjEuMCIgZW5jb2Rpbmc9IlVURi04IiBzdGFuZGFsb25lPSJ5ZXMiPz48VHlwZXMgeG1sbnM9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1h',
'dHMub3JnL3BhY2thZ2UvMjAwNi9jb250ZW50LXR5cGVzIj48RGVmYXVsdCBFeHRlbnNpb249InJlbHMiIENvbnRlbnRUeXBlPSJhcHBsaWNhdGlvbi92bmQu',
'b3BlbnhtbGZvcm1hdHMtcGFja2FnZS5yZWxhdGlvbnNoaXBzK3htbCIvPjxEZWZhdWx0IEV4dGVuc2lvbj0ieG1sIiBDb250ZW50VHlwZT0iYXBwbGljYXRp',
'b24veG1sIi8+PERlZmF1bHQgRXh0ZW5zaW9uPSJwbmciIENvbnRlbnRUeXBlPSJpbWFnZS9wbmciLz48RGVmYXVsdCBFeHRlbnNpb249ImpwZyIgQ29udGVu',
'dFR5cGU9ImltYWdlL2pwZWciLz48T3ZlcnJpZGUgUGFydE5hbWU9Ii93b3JkL2RvY3VtZW50LnhtbCIgQ29udGVudFR5cGU9ImFwcGxpY2F0aW9uL3ZuZC5v',
'cGVueG1sZm9ybWF0cy1vZmZpY2Vkb2N1bWVudC53b3JkcHJvY2Vzc2luZ21sLmRvY3VtZW50Lm1haW4reG1sIi8+PC9UeXBlcz4nXSwKICAgIFsnX3JlbHMv',
'LnJlbHMnLHJlbHMoJzxSZWxhdGlvbnNoaXAgSWQ9InJJZDEiIFR5cGU9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL29mZmljZURvY3Vt',
'ZW50LzIwMDYvcmVsYXRpb25zaGlwcy9vZmZpY2VEb2N1bWVudCIgVGFyZ2V0PSJ3b3JkL2RvY3VtZW50LnhtbCIvPicpXSwKICAgIFsnd29yZC9fcmVscy9k',
'b2N1bWVudC54bWwucmVscycscmVscyhpbWdzLm1hcChjPT5gPFJlbGF0aW9uc2hpcCBJZD0iJHtjLmt9IiBUeXBlPSIke0h9Li4vb2ZmaWNlRG9jdW1lbnQv',
'MjAwNi9yZWxhdGlvbnNoaXBzL2ltYWdlIiBUYXJnZXQ9Im1lZGlhLyR7Yy5rfS5qcGciLz5gKS5qb2luKCcnKSsoYnJhbmQubG9nbz8nPFJlbGF0aW9uc2hp',
'cCBJZD0ickxvZ28iIFR5cGU9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL29mZmljZURvY3VtZW50LzIwMDYvcmVsYXRpb25zaGlwcy9p',
'bWFnZSIgVGFyZ2V0PSJtZWRpYS9sb2dvLnBuZyIvPic6JycpKSBdLAogICAgWyd3b3JkL2RvY3VtZW50LnhtbCcsYDw/eG1sIHZlcnNpb249IjEuMCIgZW5j',
'b2Rpbmc9IlVURi04IiBzdGFuZGFsb25lPSJ5ZXMiPz48dzpkb2N1bWVudCB4bWxuczp3PSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy93',
'b3JkcHJvY2Vzc2luZ21sLzIwMDYvbWFpbiIgeG1sbnM6cj0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNlRG9jdW1lbnQvMjAw',
'Ni9yZWxhdGlvbnNoaXBzIiB4bWxuczp3cD0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvZHJhd2luZ21sLzIwMDYvd29yZHByb2Nlc3Np',
'bmdEcmF3aW5nIiB4bWxuczphPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9kcmF3aW5nbWwvMjAwNi9tYWluIiB4bWxuczpwaWM9Imh0',
'dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL2RyYXdpbmdtbC8yMDA2L3BpY3R1cmUiPjx3OmJvZHk+JHtib2R5fTx3OnNlY3RQcj48dzpwZ1N6',
'IHc6dz0iMTY4MzgiIHc6aD0iMTE5MDYiIHc6b3JpZW50PSJsYW5kc2NhcGUiLz48dzpwZ01hciB3OnRvcD0iNzIwIiB3OnJpZ2h0PSI3MjAiIHc6Ym90dG9t',
'PSI3MjAiIHc6bGVmdD0iNzIwIiB3OmhlYWRlcj0iMzYwIiB3OmZvb3Rlcj0iMzYwIiB3Omd1dHRlcj0iMCIvPiR7YmlkaX08L3c6c2VjdFByPjwvdzpib2R5',
'Pjwvdzpkb2N1bWVudD5gXSk7CiAgc2F2ZShmbmFtZXx8dWkucFR5cGUrJy0nKyhEQVRFRC5pbmNsdWRlcyh1aS5wVHlwZSk/dWkucE1vbnRoOnRvZGF5KCkp',
'KycuZG9jeCcsemlwKGZpbGVzKSk7Cn0KCi8qIC0tLS0tLS0tLS0gY3VzdG9keSBmb3JtcyAobXVsdGktaXRlbSwgd2l0aCBwaG90b3MgYW5kIHNpZ25hdHVy',
'ZXMpIC0tLS0tLS0tLS0gKi8KY29uc3QgUEg9e30sUEhSRT0vXmRhdGE6aW1hZ2VcL2pwZWc7YmFzZTY0LFtBLVphLXowLTkrXC89XSskLzsKYXN5bmMgZnVu',
'Y3Rpb24gcHV0UGhvdG8oaWQsZGF0YSl7CiAgUEhbaWRdPWRhdGE7CiAgaWYoR1MpcmV0dXJuIGNhbGwoJ3NhdmVQaG90bycsW2lkLGRhdGFdKS50aGVuKCgp',
'PT50cnVlLGZhaWwpOwogIGlmKG9ubGluZSl7dHJ5e2F3YWl0IGRiLmRvYygnY3Bob3Rvcy8nK2lkKS5zZXQoe2Q6ZGF0YX0pO3JldHVybiB0cnVlfWNhdGNo',
'KGUpe3RvYXN0KCfYsdmB2Lkg2KfZhNi12YjYsdipINmE2YUg2YrYqtmFLiDYqtij2YPYryDZhdmGINin2YTYp9iq2LXYp9mEINmI2YXZhiDYtdmE2KfYrdmK',
'2Kkg2KfZhNiq2LnYr9mK2YQnKTtyZXR1cm4gZmFsc2V9fQogIHRyeXtjb25zdCBtPUpTT04ucGFyc2UobG9jYWxTdG9yYWdlLmdldEl0ZW0oJ2JiLWNwaCcp',
'fHwne30nKTttW2lkXT1kYXRhO2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1jcGgnLEpTT04uc3RyaW5naWZ5KG0pKTtyZXR1cm4gdHJ1ZX1jYXRjaChlKXt0',
'b2FzdCgn2YXYs9in2K3YqSDYp9mE2YXYqti12YHYrSDZhdmF2KrZhNim2KnYjCDYp9mE2LXZiNix2Kkg2YTZhSDYqtmP2K3Zgdi4Jyk7cmV0dXJuIGZhbHNl',
'fQp9CmFzeW5jIGZ1bmN0aW9uIGdldFBob3RvKGlkKXsKICBpZighaWQpcmV0dXJuJyc7aWYoUEhbaWRdKXJldHVybiBQSFtpZF07bGV0IGQ9Jyc7CiAgdHJ5',
'e2lmKEdTKWQ9KChhd2FpdCBjYWxsKCdnZXRQaG90b3MnLFtbaWRdXSkpfHx7fSlbaWRdfHwnJztlbHNlIGlmKG9ubGluZSlkPShhd2FpdCBkYi5kb2MoJ2Nw',
'aG90b3MvJytpZCkuZ2V0KCkpLmRhdGEoKT8uZHx8Jyc7ZWxzZSBkPUpTT04ucGFyc2UobG9jYWxTdG9yYWdlLmdldEl0ZW0oJ2JiLWNwaCcpfHwne30nKVtp',
'ZF18fCcnfWNhdGNoKGUpe30KICBpZihQSFJFLnRlc3QoZCkmJmQubGVuZ3RoPD02MDAwMClQSFtpZF09ZDtyZXR1cm4gUEhbaWRdfHwnJzsKfQpjb25zdCBw',
'aG90b1NtYWxsPWZpbGU9Pm5ldyBQcm9taXNlKChvayxubyk9Pntjb25zdCBpbWc9bmV3IEltYWdlKCksdXJsPVVSTC5jcmVhdGVPYmplY3RVUkwoZmlsZSk7',
'CiAgaW1nLm9ubG9hZD0oKT0+e2xldCBtYXg9NTIwLHE9LjcyLG91dD0nJztmb3IobGV0IG49MDtuPDg7bisrKXtjb25zdCBrPU1hdGgubWluKDEsbWF4L01h',
'dGgubWF4KGltZy53aWR0aCxpbWcuaGVpZ2h0KSksYz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMnKTtjLndpZHRoPU1hdGgubWF4KDEsaW1nLndp',
'ZHRoKmt8MCk7Yy5oZWlnaHQ9TWF0aC5tYXgoMSxpbWcuaGVpZ2h0Kmt8MCk7Y29uc3QgZz1jLmdldENvbnRleHQoJzJkJyk7Zy5maWxsU3R5bGU9JyNmZmYn',
'O2cuZmlsbFJlY3QoMCwwLGMud2lkdGgsYy5oZWlnaHQpO2cuZHJhd0ltYWdlKGltZywwLDAsYy53aWR0aCxjLmhlaWdodCk7b3V0PWMudG9EYXRhVVJMKCdp',
'bWFnZS9qcGVnJyxxKTtpZihvdXQubGVuZ3RoPD00NDAwMClicmVhazttYXg9bWF4Ki44NXwwO3E9TWF0aC5tYXgoLjQscS0uMDYpfVVSTC5yZXZva2VPYmpl',
'Y3RVUkwodXJsKTtvdXQubGVuZ3RoPD00ODAwMD9vayhvdXQpOm5vKCl9OwogIGltZy5vbmVycm9yPSgpPT57VVJMLnJldm9rZU9iamVjdFVSTCh1cmwpO25v',
'KCl9O2ltZy5zcmM9dXJsfSk7CmxldCBjZj1udWxsOwpjb25zdCBjdXN0Tm89KCk9PidDVS0nK1N0cmluZyhNYXRoLm1heCgwLC4uLmV4dHJhLmN1c3QubWFw',
'KGM9PnBhcnNlSW50KFN0cmluZyhjLm5vKS5yZXBsYWNlKC9cRC9nLCcnKSl8fDApKSsxKS5wYWRTdGFydCg0LCcwJyk7CmNvbnN0IGN1c3RTdGF0ZT1jPT57',
'Y29uc3Qgbj1jLmxpbmVzLmZpbHRlcihsPT5sLmJhY2spLmxlbmd0aDtyZXR1cm4gbj09PTA/J29wZW4nOm49PT1jLmxpbmVzLmxlbmd0aD8nYmFjayc6J3Bh',
'cnQnfTsKY29uc3QgQ1NUPXtvcGVuOlsn2YHZiiDYp9mE2LnZh9iv2KknLCd3YXJuJ10scGFydDpbJ9ix2KzYuSDYrNiy2KEnLCd3YXJuJ10sYmFjazpbJ9ix',
'2KzYudiqINmD2YTZh9inJywnb2snXX07ClZJRVdTLmN1c3Q9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4t',
'Ym90dG9tOjEwcHg7anVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW4iPjxzcGFuIGNsYXNzPSJtdXQiPtiz2YbYryDZiNin2K3YryDZhdmF2YPZhiDZiti2',
'2YUg2KPYtdmG2KfZgSDZg9iq2YrYsdiMINmE2YPZhCDYtdmG2YEg2LXZiNix2KnYjCDZiNmK2KrYt9io2Lkg2YTZhNiq2YjZgtmK2LkuPC9zcGFuPjxidXR0',
'b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJuZXdjdXN0Ij4rINiz2YbYryDYudmH2K/YqSDYrNiv2YrYrzwvYnV0dG9uPjwvZGl2PiR7dGFibGUoWyfY',
'sdmC2YUg2KfZhNiz2YbYrycsJ9in2YTYqtin2LHZitiuJywn2KfZhNmF2LPYqtmE2YUnLCfYp9mE2YXZj9iz2YTZkNmR2YUnLCfYudiv2K8g2KfZhNio2YbZ',
'iNivJywn2KfZhNit2KfZhNipJywnJ10sWy4uLmV4dHJhLmN1c3RdLnNvcnQoKGEsYik9PlN0cmluZyhiLmRhdGUpLmxvY2FsZUNvbXBhcmUoYS5kYXRlKXx8',
'U3RyaW5nKGIubm8pLmxvY2FsZUNvbXBhcmUoYS5ubykpLm1hcChjPT57Y29uc3Qgcz1jdXN0U3RhdGUoYyk7cmV0dXJuIGA8dHI+PHRkPiR7ZXNjKGMubm8p',
'fTwvdGQ+PHRkPiR7ZXNjKGMuZGF0ZSl9PC90ZD48dGQ+JHtlc2MoYy53aG8pfTwvdGQ+PHRkPiR7ZXNjKGMuaGFuZCl9PC90ZD48dGQ+JHtjLmxpbmVzLmxl',
'bmd0aH08L3RkPjx0ZD48c3BhbiBjbGFzcz0icGlsbCAke0NTVFtzXVsxXX0iPiR7Q1NUW3NdWzBdfTwvc3Bhbj48L3RkPjx0ZD48YnV0dG9uIGNsYXNzPSJi',
'dG4iIGRhdGEtY3ZpZXc9IiR7ZXNjKGMuaWQpfSI+2LnYsdi2INmI2LfYqNin2LnYqTwvYnV0dG9uPjwvdGQ+PC90cj5gfSkuam9pbignJyksJ9mE2Kcg2KrZ',
'iNis2K8g2LPZhtiv2KfYqiDYudmH2K/YqSDYqNi52K8nKX08L2Rpdj5gOwpjb25zdCBsaW5lSHRtbD0obCxpKT0+YDxkaXYgY2xhc3M9ImNhcmQiIHN0eWxl',
'PSJtYXJnaW46MTBweCAwO3BhZGRpbmc6MTJweCI+PGRpdiBjbGFzcz0iZm9ybSI+JHtmaWVsZCgnbmFtZScsJ9in2YTYo9iv2KfYqSAvINin2YTYtdmG2YEn',
'LGwubmFtZSwndGV4dCcsYHJlcXVpcmVkIGRhdGEtZj0ibmFtZSIgZGF0YS1pPSIke2l9ImApfSR7ZmllbGQoJ2NvZGUnLCfYp9mE2YPZiNivJyxsLmNvZGUs',
'J3RleHQnLGBkYXRhLWY9ImNvZGUiIGRhdGEtaT0iJHtpfSJgKX0ke2ZpZWxkKCdzZXJpYWwnLCfYp9mE2LHZgtmFINin2YTYqtiz2YTYs9mE2YonLGwuc2Vy',
'aWFsLCd0ZXh0JyxgZGF0YS1mPSJzZXJpYWwiIGRhdGEtaT0iJHtpfSJgKX0ke2ZpZWxkKCdxdHknLCfYp9mE2YPZhdmK2KknLGwucXR5LCdudW1iZXInLGBt',
'aW49IjAuMDEiIHN0ZXA9ImFueSIgZGF0YS1mPSJxdHkiIGRhdGEtaT0iJHtpfSJgKX08bGFiZWw+2KfZhNit2KfZhNipPHNlbGVjdCBkYXRhLWY9ImNvbmQi',
'IGRhdGEtaT0iJHtpfSI+JHtDT05EUy5tYXAoYz0+YDxvcHRpb24gJHtsLmNvbmQ9PT1jPydzZWxlY3RlZCc6Jyd9PiR7Y308L29wdGlvbj5gKS5qb2luKCcn',
'KX08L3NlbGVjdD48L2xhYmVsPjwvZGl2PjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6OHB4O2FsaWduLWl0ZW1zOmNlbnRlciI+JHtQSFts',
'LnBob3RvXT9gPGltZyBzcmM9IiR7UEhbbC5waG90b119IiBhbHQ9IiIgc3R5bGU9ImhlaWdodDo2NHB4O2JvcmRlci1yYWRpdXM6OHB4O2JvcmRlcjoxcHgg',
'c29saWQgdmFyKC0tbGluZSkiPmA6JzxzcGFuIGNsYXNzPSJtdXQiPtmE2Kcg2KrZiNis2K8g2LXZiNix2Kk8L3NwYW4+J308bGFiZWwgY2xhc3M9ImJ0biAk',
'e1BIW2wucGhvdG9dPycnOidwcmknfSIgc3R5bGU9ImZsZXg6MCAwIGF1dG87Zm9udC1zaXplOjEzcHgiPvCfk7cgJHtQSFtsLnBob3RvXT8n2KrYutmK2YrY',
'sSDYp9mE2LXZiNix2KknOifYtdmI2ZHYsSDYo9mIINin2K7YqtixINi12YjYsdipJ308aW5wdXQgdHlwZT0iZmlsZSIgYWNjZXB0PSJpbWFnZS8qIiBjYXB0',
'dXJlPSJlbnZpcm9ubWVudCIgaGlkZGVuIGRhdGEtcGhvdG89IiR7aX0iPjwvbGFiZWw+JHtjZi5saW5lcy5sZW5ndGg+MT9gPGJ1dHRvbiB0eXBlPSJidXR0',
'b24iIGNsYXNzPSJidG4gYmFkIiBkYXRhLXJtbGluZT0iJHtpfSI+2K3YsNmBINin2YTYqNmG2K88L2J1dHRvbj5gOicnfTwvZGl2PjwvZGl2PmA7CmZ1bmN0',
'aW9uIGRyYXdDRigpewogIGNvbnN0IGVsPWRvY3VtZW50LmFjdGl2ZUVsZW1lbnQ7CiAgJCgnI2RsZycpLmNsYXNzTmFtZT0nd2lkZSc7CiAgJCgnI2RsZycp',
'LmlubmVySFRNTD1gPGZvcm0gaWQ9ImN1c3RGb3JtIj48aDI+2LPZhtivINi52YfYr9ipINis2K/ZitivPC9oMj48ZGl2IGNsYXNzPSJmb3JtIj48bGFiZWw+',
'2KfZhNmF2LPYqtmE2YU8aW5wdXQgZGF0YS1mPSJ3aG8iIGxpc3Q9InJjdiIgdmFsdWU9IiR7ZXNjKGNmLndobyl9IiByZXF1aXJlZCBhdXRvY29tcGxldGU9',
'Im9mZiI+PC9sYWJlbD48ZGF0YWxpc3QgaWQ9InJjdiI+JHtbLi4ubmV3IFNldChbLi4uQkFTRS5wZW9wbGUuZmlsdGVyKHA9PnBbM109PT0nRWxlY3RyaWNh',
'bCBUZWFtJykubWFwKHA9PnBbMV0pLC4uLmV4dHJhLmN1c3QubWFwKGM9PmMud2hvKV0pXS5tYXAobj0+YDxvcHRpb24gdmFsdWU9IiR7ZXNjKG4pfSI+YCku',
'am9pbignJyl9PC9kYXRhbGlzdD4ke3BlcnNvbignaGFuZCcsJ9in2YTZhdmP2LPZhNmQ2ZHZhScsJ1dhcmVob3VzZSBUZWFtJyxjZi5oYW5kKS5yZXBsYWNl',
'KCc8c2VsZWN0IG5hbWU9ImhhbmQiPicsJzxzZWxlY3QgbmFtZT0iaGFuZCIgZGF0YS1mPSJoYW5kIj4nKX0ke2ZpZWxkKCdkYXRlJywn2KfZhNiq2KfYsdmK',
'2K4nLGNmLmRhdGUsJ2RhdGUnLCdyZXF1aXJlZCBkYXRhLWY9ImRhdGUiJyl9JHtmaWVsZCgnbm90ZXMnLCfZhdmE2KfYrdi42KfYqicsY2Yubm90ZXMsJ3Rl',
'eHQnLCdkYXRhLWY9Im5vdGVzIicpfTwvZGl2PiR7Y2YubGluZXMubWFwKGxpbmVIdG1sKS5qb2luKCcnKX08ZGl2IGNsYXNzPSJyb3ciPjxidXR0b24gdHlw',
'ZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iYWRkbGluZSI+KyDYpdi22KfZgdipINio2YbYrzwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biBw',
'cmkiPtit2YHYuCDYp9mE2LPZhtivPC9idXR0b24+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjbG9zZSI+2KXZhNi62KfY',
'oTwvYnV0dG9uPjwvZGl2PjwvZm9ybT5gOwogIGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFsKCk7Cn0KYXN5bmMgZnVuY3Rpb24gdmll',
'd0N1c3QoaWQpewogIGNvbnN0IGM9ZXh0cmEuY3VzdC5maW5kKHg9PnguaWQ9PT1pZCk7aWYoIWMpcmV0dXJuOwogIGF3YWl0IFByb21pc2UuYWxsKGMubGlu',
'ZXMubWFwKGw9PmdldFBob3RvKGwucGhvdG8pKSk7CiAgY29uc3Qgcz1jdXN0U3RhdGUoYyk7CiAgJCgnI2RsZycpLmNsYXNzTmFtZT0nd2lkZSc7CiAgJCgn',
'I2RsZycpLmlubmVySFRNTD1gPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ianVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW47bWFyZ2luLWJvdHRvbTo4cHgi',
'PjxoMj4ke2VzYyhjLm5vKX0gPHNwYW4gY2xhc3M9InBpbGwgJHtDU1Rbc11bMV19Ij4ke0NTVFtzXVswXX08L3NwYW4+PC9oMj48YnV0dG9uIGNsYXNzPSJi',
'dG4iIGRhdGEtYWN0PSJjbG9zZSI+2KXYutmE2KfZgjwvYnV0dG9uPjwvZGl2PjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206MTBweCI+',
'JHt3aW5kb3cuY2xhdWRlPycnOmA8YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWNwcmludD0iJHtlc2MoaWQpfSI+2LfYqNin2LnYqSDZhNmE2KrZiNmC',
'2YrYuTwvYnV0dG9uPmB9PGJ1dHRvbiBjbGFzcz0iYnRuICR7d2luZG93LmNsYXVkZT8ncHJpJzonJ30iIGRhdGEtY3dvcmQ9IiR7ZXNjKGlkKX0iPtiq2YbY',
'stmK2YQgV29yZDwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1jY29weT0iMSI+2YbYs9iuINmE2YTYtdmC2Ycg2YHZiiBXb3JkPC9idXR0b24+',
'PC9kaXY+JHtwYXBlcihjdXN0UmVwb3J0KGMpKX08aDM+2KrYs9is2YrZhCDYp9mE2KXYsdis2KfYuTwvaDM+JHt0YWJsZShbJ9in2YTYqNmG2K8nLCfYp9mE',
'2K3Yp9mE2KknLCcnXSxjLmxpbmVzLm1hcCgobCxpKT0+YDx0cj48dGQ+PGJkaT4ke2VzYyhsLm5hbWUpfTwvYmRpPiA8c3BhbiBjbGFzcz0ibXV0Ij4ke2Vz',
'YyhsLnNlcmlhbCl9PC9zcGFuPjwvdGQ+PHRkPiR7bC5iYWNrPyfYsdis2LkgJytlc2MobC5iYWNrKTon2YHZiiDYp9mE2LnZh9iv2KknfTwvdGQ+PHRkPiR7',
'bC5iYWNrPycnOmA8YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtY2JhY2s9IiR7ZXNjKGlkKX18JHtpfSI+2KrYs9is2YrZhCDYp9mE2KXYsdis2KfYuTwvYnV0',
'dG9uPmB9PC90ZD48L3RyPmApLmpvaW4oJycpKX08ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tdG9wOjEwcHgiPjxidXR0b24gY2xhc3M9ImJ0biBi',
'YWQiIGRhdGEtY2RlbD0iJHtlc2MoaWQpfSI+2K3YsNmBINin2YTYs9mG2K88L2J1dHRvbj48L2Rpdj5gOwogIGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxn',
'Jykuc2hvd01vZGFsKCk7Cn0KY29uc3QgY3VzdFJlcG9ydD1jPT4oe3RpdGxlOifYs9mG2K8g2KrYs9mE2YrZhSDYudmH2K/YqSDYtNiu2LXZitipJyxzdWI6',
'J9ix2YLZhSAnK2Mubm8rJyDCtyAnK2MuZGF0ZSxzZWN0aW9uczpbCiAge2g6J9io2YrYp9mG2KfYqiDYp9mE2LPZhtivJyxoZWFkczpbJ9in2YTZhdiz2KrZ',
'hNmFJywn2KfZhNmF2Y/Ys9mE2ZDZkdmFJywn2KfZhNiq2KfYsdmK2K4nLCfYsdmC2YUg2KfZhNiz2YbYrycsJ9mF2YTYp9it2LjYp9iqJ10scm93czpbW2Mu',
'd2hvLGMuaGFuZCxjLmRhdGUsYy5ubyxjLm5vdGVzfHwnJ11dfSwKICB7aDon2KjZhtmI2K8g2KfZhNi52YfYr9ipJyxoZWFkczpbJ9mFJywn2KfZhNij2K/Y',
'p9ipIC8g2KfZhNi12YbZgScsJ9in2YTZg9mI2K8nLCfYp9mE2LHZgtmFINin2YTYqtiz2YTYs9mE2YonLCfYp9mE2YPZhdmK2KknLCfYp9mE2K3Yp9mE2Kkn',
'LCfYp9mE2LXZiNix2KknXSxyb3dzOmMubGluZXMubWFwKChsLGkpPT5baSsxLGwubmFtZSxsLmNvZGUsbC5zZXJpYWwsbC5xdHksbC5jb25kLHtpbWc6UEhb',
'bC5waG90b118fCcnfV0pLAogICBwbGVkZ2U6J9ij2YLYsSDYo9mG2KcgJytjLndobysnINio2KfYs9iq2YTYp9mFINin2YTYo9iv2YjYp9iqINmI2KfZhNmF',
'2LnYr9in2Kog2KfZhNmF2KjZitmG2Kkg2KPYudmE2KfZhyDZiNi12YjYsdmH2Kcg2KfZhNmF2LHZgdmC2Kkg2KjYrdin2YTYqtmH2Kcg2KfZhNmF2YjYttit',
'2KnYjCDZiNij2KrYudmH2K8g2KjYp9mE2YXYrdin2YHYuNipINi52YTZitmH2Kcg2YjYpdi52KfYr9iq2YfYpyDYudmG2K8g2KfZhNi32YTYqCDYo9mIINi5',
'2YbYryDYp9mG2KrZh9in2KEg2KfZhNi52YXZhNiMINmI2KPYqtit2YXZhCDZhdiz2KTZiNmE2YrYqSDZgdmC2K/Zh9inINij2Ygg2KrZhNmB2YfYpy4nLAog',
'ICBzaWduOlsn2KfZhNmF2LPYqtmE2YU6ICcrYy53aG8rJyDigJQg2KfZhNiq2YjZgtmK2LknLCfYp9mE2YXZj9iz2YTZkNmR2YU6ICcrYy5oYW5kKycg4oCU',
'INin2YTYqtmI2YLZiti5Jywn2KPZhdmK2YYg2KfZhNmF2K7YstmGJ119XSxzaWduOltdfSk7CmFzeW5jIGZ1bmN0aW9uIHNhdmVDRihmLGJ0bil7CiAgY29u',
'c3QgTD1jZi5saW5lcy5tYXAobD0+KHsuLi5sLG5hbWU6bC5uYW1lLnRyaW0oKSxxdHk6bnVtKGwucXR5KXx8MX0pKTsKICBpZighY2Yud2hvLnRyaW0oKSly',
'ZXR1cm4gdG9hc3QoJ9in2YPYqtioINin2LPZhSDYp9mE2YXYs9iq2YTZhScpO2lmKCFjZi5oYW5kKXJldHVybiB0b2FzdCgn2KfYrtiq2LEg2KfZhNmF2Y/Y',
's9mE2ZDZkdmFJyk7CiAgaWYoTC5zb21lKGw9PiFsLm5hbWUpKXJldHVybiB0b2FzdCgn2KfZg9iq2Kgg2KfYs9mFINmD2YQg2KjZhtivJyk7CiAgaWYoTC5z',
'b21lKGw9PiFsLnBob3RvKSlyZXR1cm4gdG9hc3QoJ9mE2KfYstmFINi12YjYsdipINmE2YPZhCDYqNmG2K8nKTsKICBidG4uZGlzYWJsZWQ9dHJ1ZTt1aS53',
'aG89Y2YuaGFuZDtrZWVwKCk7CiAgZm9yKGNvbnN0IGwgb2YgTClpZihsLmlzbmV3JiYhYXdhaXQgcHV0UGhvdG8obC5waG90byxQSFtsLnBob3RvXSkpe2J0',
'bi5kaXNhYmxlZD1mYWxzZTtyZXR1cm59CiAgY29uc3QgZG9jPXtubzpjdXN0Tm8oKSxkYXRlOmNmLmRhdGUsd2hvOmNmLndoby50cmltKCksaGFuZDpjZi5o',
'YW5kLG5vdGVzOmNmLm5vdGVzLnRyaW0oKSxsaW5lczpMLm1hcChsPT4oe25hbWU6bC5uYW1lLGNvZGU6bC5jb2RlLnRyaW0oKSxzZXJpYWw6bC5zZXJpYWwu',
'dHJpbSgpLHF0eTpsLnF0eSxjb25kOmwuY29uZCxwaG90bzpsLnBob3RvLGJhY2s6Jyd9KSksYXQ6RGF0ZS5ub3coKX07CiAgaWYoYXdhaXQgd3JpdGUoJ2N1',
'c3QnLHVpZCgnYycpLGRvYykpeyQoJyNkbGcnKS5jbG9zZSgpO2NmPW51bGw7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg2K3Zgdi4INin2YTYs9mG2K8gJytkb2Mu',
'bm8pfWVsc2UgYnRuLmRpc2FibGVkPWZhbHNlOwp9CgovKiAtLS0tLS0tLS0tIHByZXZpb3VzIHllYXJzIC0tLS0tLS0tLS0gKi8KZnVuY3Rpb24gcGFyc2VD',
'U1YodCl7Y29uc3Qgcm93cz1bXTtsZXQgcj1bXSxjPScnLHE9ZmFsc2U7dD10LnJlcGxhY2UoL15cdWZlZmYvLCcnKTtmb3IobGV0IGk9MDtpPHQubGVuZ3Ro',
'O2krKyl7Y29uc3QgY2g9dFtpXTtpZihxKXtpZihjaD09PSciJyl7aWYodFtpKzFdPT09JyInKXtjKz0nIic7aSsrfWVsc2UgcT1mYWxzZX1lbHNlIGMrPWNo',
'fWVsc2UgaWYoY2g9PT0nIicpcT10cnVlO2Vsc2UgaWYoY2g9PT0nLCd8fGNoPT09JzsnfHxjaD09PSdcdCcpe3IucHVzaChjKTtjPScnfWVsc2UgaWYoY2g9',
'PT0nXG4nfHxjaD09PSdccicpe2lmKGNoPT09J1xyJyYmdFtpKzFdPT09J1xuJylpKys7ci5wdXNoKGMpO2M9Jyc7aWYoci5zb21lKHg9PnghPT0nJykpcm93',
'cy5wdXNoKHIpO3I9W119ZWxzZSBjKz1jaH1yLnB1c2goYyk7aWYoci5zb21lKHg9PnghPT0nJykpcm93cy5wdXNoKHIpO3JldHVybiByb3dzfQpjb25zdCBw',
'ZGF0ZT12PT57dj1TdHJpbmcodj8/JycpLnRyaW0oKTtsZXQgbTtpZigvXlxkezR9LVxkezJ9LVxkezJ9Ly50ZXN0KHYpKXJldHVybiB2LnNsaWNlKDAsMTAp',
'O2lmKG09di5tYXRjaCgvXihcZHsxLDJ9KVtcL1wtLl0oXGR7MSwyfSlbXC9cLS5dKFxkezR9KS8pKXJldHVybiBtWzNdKyctJyttWzJdLnBhZFN0YXJ0KDIs',
'JzAnKSsnLScrbVsxXS5wYWRTdGFydCgyLCcwJyk7aWYoL15cZHs1fSQvLnRlc3QodikpcmV0dXJuIG5ldyBEYXRlKERhdGUuVVRDKDE4OTksMTEsMzApK3Yq',
'ODY0ZTUpLnRvSVNPU3RyaW5nKCkuc2xpY2UoMCwxMCk7cmV0dXJuJyd9Owphc3luYyBmdW5jdGlvbiBwZXJzaXN0UGFzdCgpewogIGlmKCFvbmxpbmUpe3Ry',
'eXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbSgnYmItcGFzdCcsSlNPTi5zdHJpbmdpZnkocGFzdERvY3MpKTtyZXR1cm4gdHJ1ZX1jYXRjaChlKXt0b2FzdCgn2YXY',
's9in2K3YqSDYp9mE2YXYqti12YHYrSDZhdmF2KrZhNim2KnYjCDYp9mE2LPZhtipINmE2YUg2KrZj9it2YHYuCcpO3JldHVybiBmYWxzZX19cmV0dXJuIHRy',
'dWV9CmFzeW5jIGZ1bmN0aW9uIGltcG9ydFBhc3QoZmlsZSl7CiAgaWYoR1MpcmV0dXJuIHRvYXN0KCfZgdmKINmI2LbYuSDYp9mE2LTZitiqOiDYo9i22YEg',
'2KrYp9ioIEhpc3RvcnlfMjAyNSDYqNmG2YHYsyDYqtix2KrZitioINij2LnZhdiv2KkgSGlzdG9yeV8yMDI2INmI2YfZiti42YfYsSDYqtmE2YLYp9im2YrZ',
'i9inJyk7CiAgY29uc3Qgcm93cz1wYXJzZUNTVihhd2FpdCBmaWxlLnRleHQoKSk7aWYocm93cy5sZW5ndGg8MilyZXR1cm4gdG9hc3QoJ9in2YTZhdmE2YEg',
'2YHYp9i22YonKTsKICBjb25zdCBIPXJvd3NbMF0ubWFwKHg9PngudG9Mb3dlckNhc2UoKS50cmltKCkpLGl4PXJlPT5ILmZpbmRJbmRleChoPT5yZS50ZXN0',
'KGgpKTsKICBjb25zdCBjPXt3aDppeCgvd2FyZWhvdXNlfNin2YTZhdiu2LLZhi8pLGRhdGU6aXgoL2RhdGV82KfZhNiq2KfYsdmK2K4vKSx0eXBlOml4KC9l',
'dmVudHx0eXBlfNin2YTYrdix2YPYqXzZhtmI2LkvKSxpdGVtOml4KC9pdGVtIGlkfNix2YLZhSDYp9mE2KrYudix2YrZgS8pPj0wP2l4KC9pdGVtIGlkfNix',
'2YLZhSDYp9mE2KrYudix2YrZgS8pOml4KC9pdGVtIGNvZGV82YPZiNivfF5pZCR82KfZhNi12YbZgS8pLHF0eTppeCgvcXR5fHF1YW50aXR5fNin2YTZg9mF',
'2YrYqS8pLHJlZjppeCgvcmVmfNin2YTYpdiw2YYvKSxsb2M6aXgoL2xvY2F0aW9ufNin2YTZhdmI2YLYuS8pLHNlcmlhbDppeCgvc2VyaWFsfNin2YTYs9mK',
'2LHZitin2YR82KfZhNiq2LPZhNiz2YTZii8pfTsKICBpZihjLmRhdGU8MHx8Yy5pdGVtPDB8fGMucXR5PDB8fGMudHlwZTwwKXJldHVybiB0b2FzdCgn2KfZ',
'hNmF2YTZgSDZhNin2LLZhSDZitit2KrZiNmKINij2LnZhdiv2Kk6INin2YTYqtin2LHZitiuINmI2KfZhNit2LHZg9ipINmI2KfZhNi12YbZgSDZiNin2YTZ',
'g9mF2YrYqScpOwogIGNvbnN0IGJ5PXt9O2xldCBza2lwcGVkPTA7CiAgZm9yKGNvbnN0IHIgb2Ygcm93cy5zbGljZSgxKSl7Y29uc3QgZD1wZGF0ZShyW2Mu',
'ZGF0ZV0pLHJhdz1TdHJpbmcocltjLml0ZW1dPz8nJykudHJpbSgpLHE9bnVtKHJbYy5xdHldKTtpZighZHx8IXJhd3x8IXEpe3NraXBwZWQrKztjb250aW51',
'ZX0KICAgIGNvbnN0IHk9ZC5zbGljZSgwLDQpO2lmKHk+PScyMDI2Jyl7c2tpcHBlZCsrO2NvbnRpbnVlfQogICAgY29uc3QgaXQ9ZmluZEl0ZW0ocmF3KSx0',
'cD1TdHJpbmcocltjLnR5cGVdPz8nJykudHJpbSgpLGtleT1PYmplY3Qua2V5cyhUWVBFUykuZmluZChrPT5rLnRvTG93ZXJDYXNlKCk9PT10cC50b0xvd2Vy',
'Q2FzZSgpKXx8dHAsZz1rPT5jW2tdPj0wP1N0cmluZyhyW2Nba11dPz8nJykudHJpbSgpOicnOwogICAgKGJ5W3ldfHwoYnlbeV09W10pKS5wdXNoKFtnKCd3',
'aCcpLnRvVXBwZXJDYXNlKCksZCxrZXksaXQ/aXQuaWQ6cmF3LHEsZygncmVmJyksZygnbG9jJyksZygnc2VyaWFsJyldKX0KICBjb25zdCB5ZWFycz1PYmpl',
'Y3Qua2V5cyhieSk7aWYoIXllYXJzLmxlbmd0aClyZXR1cm4gdG9hc3QoJ9mF2Kcg2YHZiti0INi12YHZiNmBINi12KfZhNit2KkuINin2YTYqtmI2KfYsdmK',
'2K4g2YTYp9iy2YUg2KrZg9mI2YYg2YLYqNmEIDIwMjYnKyhza2lwcGVkPycgKNin2KrYrNin2YfZhCAnK3NraXBwZWQrJyDYtdmBKSc6JycpKTsKICBjb25z',
'dCBvbGQ9cGFzdERvY3MuZmlsdGVyKGQ9PnllYXJzLmluY2x1ZGVzKFN0cmluZyhkLnllYXIpKSksbmV1PVtdOwogIGZvcihjb25zdCB5IG9mIHllYXJzKWZv',
'cihsZXQgaz0wO2sqMzAwPGJ5W3ldLmxlbmd0aDtrKyspbmV1LnB1c2goe2lkOidwJyt5KydfJytrLHllYXI6K3kscm93czpieVt5XS5zbGljZShrKjMwMCxr',
'KjMwMCszMDApfSk7CiAgaWYob25saW5lKXt0cnl7Zm9yKGNvbnN0IGQgb2Ygb2xkKWF3YWl0IGRiLmRvYygncGFzdC8nK2QuaWQpLmRlbGV0ZSgpO2Zvcihj',
'b25zdCBkIG9mIG5ldSl7Y29uc3QgeD17Li4uZH07ZGVsZXRlIHguaWQ7YXdhaXQgZGIuZG9jKCdwYXN0LycrZC5pZCkuc2V0KHgpfX1jYXRjaChlKXtyZXR1',
'cm4gdG9hc3QoJ9in2YTYrdmB2Lgg2YTZhSDZitiq2YUuINiq2KPZg9ivINmF2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE2KrY',
'udiv2YrZhCcpfX0KICBwYXN0RG9jcz1bLi4ucGFzdERvY3MuZmlsdGVyKGQ9PiFvbGQuaW5jbHVkZXMoZCkpLC4uLm5ldV07CiAgaWYoIWF3YWl0IHBlcnNp',
'c3RQYXN0KCkpcmV0dXJuOwogIGNvbXB1dGUoKTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYp9iz2KrZitix2KfYryAnK3llYXJzLmpvaW4oJ9iMICcpKyhza2lw',
'cGVkPycgKNin2KrYrNin2YfZhCAnK3NraXBwZWQrJyDYtdmBINi62YrYsSDYtdin2YTYrSknOicnKSk7Cn0KYXN5bmMgZnVuY3Rpb24gZGVsUGFzdCh5KXsK',
'ICBjb25zdCBkZWw9cGFzdERvY3MuZmlsdGVyKGQ9PlN0cmluZyhkLnllYXIpPT09U3RyaW5nKHkpKTsKICBpZihvbmxpbmUpe3RyeXtmb3IoY29uc3QgZCBv',
'ZiBkZWwpYXdhaXQgZGIuZG9jKCdwYXN0LycrZC5pZCkuZGVsZXRlKCl9Y2F0Y2goZSl7cmV0dXJuIHRvYXN0KCfYp9mE2K3YsNmBINmE2YUg2YrYqtmFJyl9',
'fQogIHBhc3REb2NzPXBhc3REb2NzLmZpbHRlcihkPT4hZGVsLmluY2x1ZGVzKGQpKTthd2FpdCBwZXJzaXN0UGFzdCgpO2NvbXB1dGUoKTtyZW5kZXIoKTsK',
'fQpjb25zdCBwYXN0WWVhcnM9KCk9Pntjb25zdCBtPXt9O1BBU1QuZm9yRWFjaCh4PT57Y29uc3QgeT1TdHJpbmcoeC5kYXRlKS5zbGljZSgwLDQpO21beV09',
'KG1beV18fDApKzF9KTtyZXR1cm4gbX07CgovKiAtLS0tLS0tLS0tIGNvbXBhbnkgc2V0dGluZ3MgLS0tLS0tLS0tLSAqLwphc3luYyBmdW5jdGlvbiBzYXZl',
'QnJhbmQoZCl7CiAgaWYod2luZG93LkJCVSYmIUJCVS5jYW4oJ2FkbWluJykmJnR5cGVvZiBkLnVzZXJzPT09J3N0cmluZycmJiFCQlUuc2VsZlBpbihkLnVz',
'ZXJzKSlyZXR1cm4gZmFsc2U7CiAgY29uc3QgZG9jPXtjb21wYW55OmQuY29tcGFueXx8REVGQlJBTkQuY29tcGFueSx0aXRsZTpkLnRpdGxlfHxERUZCUkFO',
'RC50aXRsZSxsb2dvOmxvZ29PayhkLmxvZ28pLHByZWZzOnR5cGVvZiBkLnByZWZzPT09J3N0cmluZyc/ZC5wcmVmcy5zbGljZSgwLDQ1MDAwKTpicmFuZC5w',
'cmVmcyx1c2Vyczp0eXBlb2YgZC51c2Vycz09PSdzdHJpbmcnP2QudXNlcnMuc2xpY2UoMCw0MDAwMCk6YnJhbmQudXNlcnN9OwogIGlmKEdTKXtjb25zdCBn',
'PXsuLi5kb2N9O2lmKHR5cGVvZiBkLnVzZXJzIT09J3N0cmluZycpZGVsZXRlIGcudXNlcnM7aWYodHlwZW9mIGQucHJlZnMhPT0nc3RyaW5nJylkZWxldGUg',
'Zy5wcmVmcztyZXR1cm4gc2hlZXRPcCgnc2F2ZUJyYW5kJyxbZ10pfQogIGlmKG9ubGluZSl7dHJ5e2F3YWl0IGRiLmRvYygnc2V0dGluZ3MvYnJhbmQnKS5z',
'ZXQoZG9jKTtzZXRCcmFuZChkb2MpO3JldHVybiB0cnVlfWNhdGNoKGUpe3RvYXN0KCfYp9mE2K3Zgdi4INmE2YUg2YrYqtmFLiDYqtij2YPYryDZhdmGINin',
'2YTYp9iq2LXYp9mEINmI2YXZhiDYtdmE2KfYrdmK2Kkg2KfZhNiq2LnYr9mK2YQnKTtyZXR1cm4gZmFsc2V9fQogIHRyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRl',
'bSgnYmItYnJhbmQnLEpTT04uc3RyaW5naWZ5KGRvYykpfWNhdGNoKGUpe3RvYXN0KCfZhdiz2KfYrdipINin2YTZhdiq2LXZgditINmF2YXYqtmE2KbYqdiM',
'INin2YTYqti62YrZitixINmE2YUg2YrZj9it2YHYuCcpO3JldHVybiBmYWxzZX0KICBzZXRCcmFuZChkb2MpO3JldHVybiB0cnVlOwp9CmZ1bmN0aW9uIGxv',
'YWRMb2dvKGZpbGUpewogIGNvbnN0IGltZz1uZXcgSW1hZ2UoKSx1cmw9VVJMLmNyZWF0ZU9iamVjdFVSTChmaWxlKTsKICBpbWcub25sb2FkPWFzeW5jKCk9',
'PntsZXQgbWF4PTMyMCxvdXQ9Jyc7ZG97Y29uc3Qgaz1NYXRoLm1pbigxLG1heC9NYXRoLm1heChpbWcud2lkdGh8fG1heCxpbWcuaGVpZ2h0fHxtYXgpKSxj',
'PWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2NhbnZhcycpO2Mud2lkdGg9TWF0aC5tYXgoMSwoaW1nLndpZHRofHxtYXgpKmt8MCk7Yy5oZWlnaHQ9TWF0aC5t',
'YXgoMSwoaW1nLmhlaWdodHx8bWF4KSprfDApO2MuZ2V0Q29udGV4dCgnMmQnKS5kcmF3SW1hZ2UoaW1nLDAsMCxjLndpZHRoLGMuaGVpZ2h0KTtvdXQ9Yy50',
'b0RhdGFVUkwoJ2ltYWdlL3BuZycpO21heD1tYXgqLjc1fDB9d2hpbGUob3V0Lmxlbmd0aD40NTAwMCYmbWF4PjQwKTtVUkwucmV2b2tlT2JqZWN0VVJMKHVy',
'bCk7CiAgICBjb25zdCBmPSQoJyNicmFuZEZvcm0nKSx2PWY/T2JqZWN0LmZyb21FbnRyaWVzKG5ldyBGb3JtRGF0YShmKSk6YnJhbmQ7CiAgICBpZihhd2Fp',
'dCBzYXZlQnJhbmQoe2NvbXBhbnk6di5jb21wYW55LHRpdGxlOnYudGl0bGUsbG9nbzpvdXR9KSl7ZGlydHk9ZmFsc2U7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg',
'2K3Zgdi4INin2YTZhNmI2KzZiCcpfX07CiAgaW1nLm9uZXJyb3I9KCk9PnRvYXN0KCfYqti52LDYsSDZgdiq2K0g2KfZhNi12YjYsdipJyk7aW1nLnNyYz11',
'cmw7Cn0KVklFV1Muc2V0dGluZ3M9KCk9PmAke3dpbmRvdy5CQlU/QkJVLmh0bWwoKTonJ30ke3dpbmRvdy5CQlA/QkJQLmh0bWwoKTonJ308ZGl2IGNsYXNz',
'PSJjYXJkIiBzdHlsZT0ibWF4LXdpZHRoOjY0MHB4O21hcmdpbi1ib3R0b206MTRweCI+PGgyPtin2YTYs9mG2YjYp9iqINin2YTYs9in2KjZgtipPC9oMj48',
'cCBjbGFzcz0ibXV0Ij7Ys9mG2KkgMjAyNiDZhdiv2YXYrNipLiDYqtmC2K/YsSDYqti22YrZgSDYs9mG2YjYp9iqINmC2KjZhNmH2Kcg2YTYqti42YfYsSDZ',
'gdmKINin2YTZhNmI2K3YqSDZiNiq2YLYsdmK2LEg2KfZhNin2LPYqtmH2YTYp9mDINmI2KfZhNiz2KzZhCDZiNiq2YLYp9ix2YrYsSDYp9mE2K3YsdmD2KfY',
'qi4ke0dTPycg2YHZiiDZiNi22Lkg2KfZhNi02YrYqjog2KPYttmBINiq2KfYqCBIaXN0b3J5XzIwMjUg2KjZhtmB2LMg2KrYsdiq2YrYqCDYo9i52YXYr9ip',
'IEhpc3RvcnlfMjAyNi4nOicnfTwvcD48dWwgY2xhc3M9Imxpc3QiPiR7T2JqZWN0LmVudHJpZXMocGFzdFllYXJzKCkpLnNvcnQoKS5tYXAoKFt5LG5dKT0+',
'YDxsaT48c3Bhbj4ke3l9OiAke259INit2LHZg9ipPC9zcGFuPiR7R1M/Jyc6YDxidXR0b24gY2xhc3M9ImJ0biBiYWQiIGRhdGEtZGVseWVhcj0iJHt5fSI+',
'2K3YsNmBPC9idXR0b24+YH08L2xpPmApLmpvaW4oJycpfHwnPGxpIGNsYXNzPSJtdXQiPtmE2Kcg2KrZiNis2K8g2LPZhtmI2KfYqiDYs9in2KjZgtipINio',
'2LnYrzwvbGk+J308L3VsPiR7R1M/Jyc6JzxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48bGFiZWwgY2xhc3M9ImJ0biBwcmkiIHN0',
'eWxlPSJmbGV4OjAgMCBhdXRvO2NvbG9yOnZhcigtLWFjY2ZnKTtmb250LXNpemU6MTRweCI+2KfYs9iq2YrYsdin2K8g2LPZhtipINmF2YYg2YXZhNmBIENT',
'VjxpbnB1dCBpZD0icGFzdEZpbGUiIHR5cGU9ImZpbGUiIGFjY2VwdD0iLmNzdix0ZXh0L2NzdiIgaGlkZGVuPjwvbGFiZWw+PC9kaXY+PHAgY2xhc3M9Im11',
'dCI+2KfZhNij2LnZhdiv2Kkg2KfZhNmF2LfZhNmI2KjYqTogRGF0ZSDYo9mIINin2YTYqtin2LHZitiu2IwgRXZlbnQg2KPZiCBUeXBl2IwgSXRlbSBJRCDY',
'o9mIIEl0ZW0gQ29kZdiMIFF0eS4g2YjYp9iu2KrZitin2LHZijogV2FyZWhvdXNlINmIUmVmINmITG9jYXRpb24g2YhTZXJpYWwuINin2YTYs9mG2YjYp9iq',
'INin2YTYs9in2KjZgtipINmE2YTZhdi52YTZiNmF2KfYqiDZiNin2YTYqtmC2KfYsdmK2LEg2YHZgti3INmI2YTYpyDYqti62YrYsSDYp9mE2KPYsdi12K/Y',
'qS48L3A+J308L2Rpdj4KPGRpdiBjbGFzcz0iY2FyZCIgc3R5bGU9Im1heC13aWR0aDo2NDBweCI+PGZvcm0gaWQ9ImJyYW5kRm9ybSIgY2xhc3M9ImZvcm0i',
'PiR7ZmllbGQoJ2NvbXBhbnknLCfYp9iz2YUg2KfZhNi02LHZg9ipJyxicmFuZC5jb21wYW55LCd0ZXh0JywncmVxdWlyZWQgbWF4bGVuZ3RoPSI4MCInKX0k',
'e2ZpZWxkKCd0aXRsZScsJ9in2LPZhSDYp9mE2KjYsdmG2KfZhdisJyxicmFuZC50aXRsZSwndGV4dCcsJ3JlcXVpcmVkIG1heGxlbmd0aD0iNDAiJyl9PGJ1',
'dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4PC9idXR0b24+PC9mb3JtPjwvZGl2Pgo8ZGl2IGNsYXNzPSJjYXJkIiBzdHlsZT0ibWF4LXdpZHRoOjY0MHB4',
'O21hcmdpbi10b3A6MTRweCI+PGgyPtmE2YjYrNmIINin2YTYtNix2YPYqTwvaDI+JHticmFuZC5sb2dvP2A8cD48aW1nIHNyYz0iJHticmFuZC5sb2dvfSIg',
'YWx0PSJsb2dvIiBzdHlsZT0ibWF4LWhlaWdodDoxMTBweDtiYWNrZ3JvdW5kOiNmZmY7cGFkZGluZzo4cHg7Ym9yZGVyLXJhZGl1czoxMHB4Ij48L3A+YDon',
'PHAgY2xhc3M9Im11dCI+2YTZhSDZitiq2YUg2LHZgdi5INmE2YjYrNmIINio2LnYry48L3A+J308ZGl2IGNsYXNzPSJyb3ciPjxsYWJlbCBjbGFzcz0iYnRu',
'IHByaSIgc3R5bGU9ImZsZXg6MCAwIGF1dG87Y29sb3I6dmFyKC0tYWNjZmcpO2ZvbnQtc2l6ZToxNHB4Ij7Yp9iu2KrZitin2LEg2LXZiNix2Kkg2KfZhNmE',
'2YjYrNmIPGlucHV0IGlkPSJsb2dvRmlsZSIgdHlwZT0iZmlsZSIgYWNjZXB0PSJpbWFnZS8qIiBoaWRkZW4+PC9sYWJlbD4ke2JyYW5kLmxvZ28/JzxidXR0',
'b24gY2xhc3M9ImJ0biBiYWQiIGRhdGEtYWN0PSJub2xvZ28iPtit2LDZgSDYp9mE2YTZiNis2Yg8L2J1dHRvbj4nOicnfTwvZGl2PjxwIGNsYXNzPSJtdXQi',
'Ptio2YrYuNmH2LEg2YHZiiDYp9mE2YLYp9im2YXYqSDZiNmB2Yog2KfZhNiq2YLYp9ix2YrYsSDYp9mE2YXYt9io2YjYudipINmI2YXZhNmBIFdvcmQuPC9w',
'PjwvZGl2PmA7CgovKiAtLS0tLS0tLS0tIHBlcmlvZCBiYWxhbmNlcywgZmlsdGVycyBhbmQgcmVjb25jaWxpYXRpb24gLS0tLS0tLS0tLSAqLwpsZXQgT1BF',
'Tl9EQVRFPUJBU0Uub3BlbkRhdGV8fCcyMDI2LTExLTMwJzsKY29uc3QgYWRkRGF5cz0oZCxuKT0+e2NvbnN0IHg9bmV3IERhdGUoZCsnVDEyOjAwOjAwWicp',
'O3guc2V0VVRDRGF0ZSh4LmdldFVUQ0RhdGUoKStuKTtyZXR1cm4geC50b0lTT1N0cmluZygpLnNsaWNlKDAsMTApfTsKY29uc3QgZWZmRGF0ZT1kPT57ZD1T',
'dHJpbmcoZHx8JycpO3JldHVybiAvXlxkezR9LVxkezJ9LVxkezJ9Ly50ZXN0KGQpP2Quc2xpY2UoMCwxMCk6L15cZHs0fS1cZHsyfSQvLnRlc3QoZCk/ZCsn',
'LTAxJzonJ307CmNvbnN0IFNJR049dD0+VFlQRVNbdF0/LlsxXXx8MDsKY29uc3QgSU5fVD17J1JlY2VpcHQnOidyZWMnLCdTaGlwbWVudCBSZWNlaXB0Jzon',
'cmVjJywnUmVsZWFzZSBmcm9tIEluc3BlY3Rpb24nOidyZWMnLCdSZXR1cm4gZnJvbSBSZXBhaXInOidyZWMnLCdTdG9jayBBZGp1c3RtZW50ICgrKSc6J3Jl',
'YycsJ1JldHVybiB0byBTdG9jayc6J3JldCcsJ1RyYW5zZmVyIEluJzoneGluJ307CmNvbnN0IE9VVF9UPXsnSXNzdWUnOidpc3MnLCdUcmFuc2ZlciBPdXQn',
'Oid4b3V0JywnU3RvY2sgQWRqdXN0bWVudCAoLSknOidhZGonfTsKY29uc3QgSU5GT19UPXsnRGFtYWdlZCBSZXR1cm4nOidkbWcnLCdSZXR1cm4gZm9yIElu',
'c3BlY3Rpb24nOidpbnNwJywnUmV0dXJuIGZvciBSZXBhaXInOidycHInLCdEYW1hZ2VkIERpc3Bvc2FsJzonZGlzcCd9OwpsZXQgc2tpcHBlZEV2PVtdOwpm',
'dW5jdGlvbiBhbGxFdmVudHMoKXtjb25zdCBvPVtdO3NraXBwZWRFdj1bXTtjb25zdCBhZGQ9KG0sc3JjKT0+e2NvbnN0IGs9bS5pdGVtKyd8JyttLndoO2lm',
'KCFTVFtrXSl7c2tpcHBlZEV2LnB1c2gobSk7cmV0dXJufW8ucHVzaCh7ayxpZDptLml0ZW0sd2g6bS53aCxkOmVmZkRhdGUobS5kYXRlKXx8KHNyYz09PSd0',
'eCc/YWRkRGF5cyhPUEVOX0RBVEUsMSk6JycpLHVuZGF0ZWQ6c3JjPT09J3R4JyYmIWVmZkRhdGUobS5kYXRlKSx0Om0udHlwZSxxOm51bShtLnF0eSksc3Jj',
'fSl9O1RYLmZvckVhY2gobT0+YWRkKG0sJ3R4JykpO2hpc3QuZm9yRWFjaChtPT5hZGQobSwnaGlzdCcpKTtQQVNULmZvckVhY2gobT0+YWRkKG0sJ3Bhc3Qn',
'KSk7cmV0dXJuIG99Ci8qIGVmZmVjdCBvZiBvbmUgZXZlbnQgb24gdGhlIGF2YWlsYWJsZSBiYWxhbmNlIGF0IHRoZSBlbmQgb2YgZGF5IGQuCiAgIEJhbGFu',
'Y2UgPSB0aGUgcGh5c2ljYWwgY291bnQgb24gT1BFTl9EQVRFICsgbW92ZW1lbnRzIGVudGVyZWQgYWZ0ZXIgaXQ7IGVhcmxpZXIgZGF0ZXMgYXJlIGRlcml2',
'ZWQgYnkgdW5kb2luZyBhcmNoaXZlZCBtb3ZlbWVudHMuICovCmNvbnN0IGVmZmVjdD0oZSxkKT0+e2NvbnN0IHM9U0lHTihlLnQpO2lmKCFzKXJldHVybiAw',
'OwogIGlmKGUuc3JjPT09J3R4JylyZXR1cm4gKGUuZD9lLmQ8PWQ6ZD49T1BFTl9EQVRFKT9zKmUucTowOwogIGlmKCFlLmR8fGUuZD5PUEVOX0RBVEUpcmV0',
'dXJuIDA7cmV0dXJuIGQ8T1BFTl9EQVRFJiZlLmQ+ZD8tcyplLnE6MH07CmNvbnN0IGluRmxvdz0oZSxmcm9tLHRvKT0+ZS5kJiZlLmQ+PWZyb20mJmUuZDw9',
'dG8mJihlLnNyYz09PSd0eCd8fGUuZDw9T1BFTl9EQVRFKTsKY29uc3Qgb3Blbk9mPShpZCx3KT0+e2NvbnN0IGl0PUJZW2lkXTtyZXR1cm4gbnVtKHc9PT0n',
'QUJFU08nP2l0Lm9wZW5BOml0Lm9wZW5CKX07CmZ1bmN0aW9uIGNhbGMoZnJvbSx0byx3aGYsRSl7CiAgRT1FfHxhbGxFdmVudHMoKTtjb25zdCBwPWFkZERh',
'eXMoZnJvbSwtMSksUj1uZXcgTWFwKCk7CiAgZm9yKGNvbnN0IGsgaW4gU1Qpe2lmKHdoZiYmIWsuZW5kc1dpdGgoJ3wnK3doZikpY29udGludWU7Y29uc3Qg',
'W2lkLHddPWsuc3BsaXQoJ3wnKSxPPW9wZW5PZihpZCx3KTtSLnNldChrLHtrLGlkLHdoOncsTyxvcGVuOk8sY2xvc2U6TyxyZWM6MCxyZXQ6MCx4aW46MCxp',
'c3M6MCx4b3V0OjAsYWRqOjAsZG1nOjAsaW5zcDowLHJwcjowLGRpc3A6MH0pfQogIGZvcihjb25zdCBlIG9mIEUpe2NvbnN0IHI9Ui5nZXQoZS5rKTtpZigh',
'ciljb250aW51ZTtyLm9wZW4rPWVmZmVjdChlLHApO3IuY2xvc2UrPWVmZmVjdChlLHRvKTsKICAgIGlmKGluRmxvdyhlLGZyb20sdG8pKXtjb25zdCBjPUlO',
'X1RbZS50XXx8T1VUX1RbZS50XXx8SU5GT19UW2UudF07aWYoYylyW2NdKz1lLnF9fQogIGNvbnN0IHJvd3M9Wy4uLlIudmFsdWVzKCldLFQ9e29wZW46MCxj',
'bG9zZTowLHJlYzowLHJldDowLHhpbjowLGlzczowLHhvdXQ6MCxhZGo6MCxkbWc6MCxpbnNwOjAscnByOjAsZGlzcDowfTsKICBmb3IoY29uc3QgciBvZiBy',
'b3dzKXtyLmluPXIucmVjK3IucmV0K3IueGluO3Iub3V0PXIuaXNzK3IueG91dCtyLmFkajtyLmJhZD1NYXRoLmFicyhyLm9wZW4rci5pbi1yLm91dC1yLmNs',
'b3NlKT4xZS02O2Zvcihjb25zdCBrIGluIFQpVFtrXSs9cltrXX0KICBULmluPVQucmVjK1QucmV0K1QueGluO1Qub3V0PVQuaXNzK1QueG91dCtULmFkajty',
'ZXR1cm4ge3Jvd3MsVCxmcm9tLHRvfQp9CmZ1bmN0aW9uIGJ1Y2tldHMoZnJvbSx0byxncmFuKXtjb25zdCBiPVtdOwogIGlmKGdyYW49PT0nZGF5Jyl7Zm9y',
'KGxldCBkPWZyb207ZDw9dG8mJmIubGVuZ3RoPDQwMDtkPWFkZERheXMoZCwxKSliLnB1c2goe2Y6ZCx0OmQsbDpkLnNsaWNlKDgpfSl9CiAgZWxzZSBpZihn',
'cmFuPT09J21vbnRoJyl7bGV0IHk9K2Zyb20uc2xpY2UoMCw0KSxtPStmcm9tLnNsaWNlKDUsNyk7Zm9yKDtiLmxlbmd0aDw0MDA7KXtjb25zdCBmPXkrJy0n',
'K3BhZDIobSkrJy0wMScsdD15KyctJytwYWQyKG0pKyctJytwYWQyKGxhc3REYXkoeSxtKSk7aWYoZj50bylicmVhaztiLnB1c2goe2Y6Zjxmcm9tP2Zyb206',
'Zix0OnQ+dG8/dG86dCxsOnkrJy0nK3BhZDIobSl9KTtpZigrK20+MTIpe209MTt5Kyt9fX0KICBlbHNle2ZvcihsZXQgeT0rZnJvbS5zbGljZSgwLDQpO3k8',
'PSt0by5zbGljZSgwLDQpJiZiLmxlbmd0aDw0MDA7eSsrKXtjb25zdCBmPXkrJy0wMS0wMScsdD15KyctMTItMzEnO2IucHVzaCh7ZjpmPGZyb20/ZnJvbTpm',
'LHQ6dD50bz90bzp0LGw6U3RyaW5nKHkpfSl9fQogIHJldHVybiBifQpmdW5jdGlvbiBzZXJpZXMoZnJvbSx0byx3aGYsZ3JhbixFKXsKICBFPUV8fGFsbEV2',
'ZW50cygpO0U9RS5maWx0ZXIoZT0+IXdoZnx8ZS53aD09PXdoZik7Y29uc3QgQj1idWNrZXRzKGZyb20sdG8sZ3Jhbik7CiAgbGV0IGJhc2U9MDtmb3IoY29u',
'c3QgayBpbiBTVCl7aWYod2hmJiYhay5lbmRzV2l0aCgnfCcrd2hmKSljb250aW51ZTtjb25zdCBbaWQsd109ay5zcGxpdCgnfCcpO2Jhc2UrPW9wZW5PZihp',
'ZCx3KX0KICBjb25zdCBwPWFkZERheXMoZnJvbSwtMSk7bGV0IG9wZW49YmFzZTtmb3IoY29uc3QgZSBvZiBFKW9wZW4rPWVmZmVjdChlLHApOwogIGNvbnN0',
'IGluaXQ9KCk9Pih7cmVjOjAscmV0OjAseGluOjAsaXNzOjAseG91dDowLGFkajowLGRtZzowLGluc3A6MCxycHI6MCxkaXNwOjB9KTtCLmZvckVhY2goYj0+',
'T2JqZWN0LmFzc2lnbihiLGluaXQoKSkpOwogIGNvbnN0IGlkeD1kPT5ncmFuPT09J2RheSc/TWF0aC5yb3VuZCgoRGF0ZS5wYXJzZShkKS1EYXRlLnBhcnNl',
'KGZyb20pKS84NjRlNSk6Z3Jhbj09PSdtb250aCc/KCtkLnNsaWNlKDAsNCktK2Zyb20uc2xpY2UoMCw0KSkqMTIrKCtkLnNsaWNlKDUsNyktK2Zyb20uc2xp',
'Y2UoNSw3KSk6K2Quc2xpY2UoMCw0KS0rZnJvbS5zbGljZSgwLDQpOwogIGZvcihjb25zdCBlIG9mIEUpe2lmKCFpbkZsb3coZSxmcm9tLHRvKSljb250aW51',
'ZTtjb25zdCBiPUJbaWR4KGUuZCldO2lmKCFiKWNvbnRpbnVlO2NvbnN0IGM9SU5fVFtlLnRdfHxPVVRfVFtlLnRdfHxJTkZPX1RbZS50XTtpZihjKWJbY10r',
'PWUucX0KICBsZXQgY3VyPW9wZW47Zm9yKGNvbnN0IGIgb2YgQil7Yi5vcGVuPWN1cjtiLmluPWIucmVjK2IucmV0K2IueGluO2Iub3V0PWIuaXNzK2IueG91',
'dCtiLmFkajtiLmNsb3NlPWN1citiLmluLWIub3V0O2N1cj1iLmNsb3NlO2IuZXN0PWFkZERheXMoYi5mLC0xKTxPUEVOX0RBVEV9CiAgbGV0IGRpcmVjdD1i',
'YXNlO2Zvcihjb25zdCBlIG9mIEUpZGlyZWN0Kz1lZmZlY3QoZSx0byk7CiAgcmV0dXJuIHtCLG9wZW4sY2xvc2U6Y3VyLGRpcmVjdH0KfQovKiAtLS0tIGZp',
'bHRlciBzdGF0ZSAtLS0tICovCnVpLnBmPXVpLnBmfHx7eTp0b2RheSgpLnNsaWNlKDAsNCksbTonJyxmcm9tOicnLHRvOicnLGdyYW46J2F1dG8nLGFsbDpm',
'YWxzZX07CmNvbnN0IHllYXJzTGlzdD0oKT0+Wy4uLm5ldyBTZXQoYWxsRXZlbnRzKCkubWFwKGU9PmUuZC5zbGljZSgwLDQpKS5jb25jYXQodG9kYXkoKS5z',
'bGljZSgwLDQpKSldLmZpbHRlcihCb29sZWFuKS5zb3J0KCkucmV2ZXJzZSgpOwpmdW5jdGlvbiBwZlJhbmdlKCl7Y29uc3QgZj11aS5wZjsKICBpZihmLmZy',
'b20mJmYudG8mJmYuZnJvbTw9Zi50bylyZXR1cm4ge2Zyb206Zi5mcm9tLHRvOmYudG8sbGFiZWw6Zi5mcm9tKycg4oaSICcrZi50b307CiAgaWYoZi55JiZm',
'Lm0pe2NvbnN0IHk9K2YueSxtPStmLm07cmV0dXJuIHtmcm9tOnkrJy0nK3BhZDIobSkrJy0wMScsdG86eSsnLScrcGFkMihtKSsnLScrcGFkMihsYXN0RGF5',
'KHksbSkpLGxhYmVsOnkrJy0nK3BhZDIobSl9fQogIGlmKGYueSlyZXR1cm4ge2Zyb206Zi55KyctMDEtMDEnLHRvOmYueSsnLTEyLTMxJyxsYWJlbDpmLnl9',
'OwogIGNvbnN0IGRzPWFsbEV2ZW50cygpLm1hcChlPT5lLmQpLmZpbHRlcihCb29sZWFuKS5zb3J0KCk7cmV0dXJuIHtmcm9tOmRzWzBdfHx0b2RheSgpLHRv',
'Oltkc1tkcy5sZW5ndGgtMV18fHRvZGF5KCksdG9kYXkoKV0uc29ydCgpLnBvcCgpLGxhYmVsOifZg9mEINin2YTYs9mG2YjYp9iqJ319CmNvbnN0IGVmZkdy',
'YW49cj0+e2NvbnN0IGc9dWkucGYuZ3Jhbjtjb25zdCBkYXlzPShEYXRlLnBhcnNlKHIudG8pLURhdGUucGFyc2Uoci5mcm9tKSkvODY0ZTUrMTtpZihnPT09',
'J2RheScpcmV0dXJuIGRheXM+MTIwPydtb250aCc6J2RheSc7aWYoZz09PSdtb250aCd8fGc9PT0neWVhcicpcmV0dXJuIGc7cmV0dXJuIGRheXM8PTYyPydk',
'YXknOmRheXM8PTExMDA/J21vbnRoJzoneWVhcid9OwpmdW5jdGlvbiBwZkJhcih3aXRoR3Jhbil7Y29uc3Qgcj1wZlJhbmdlKCksZj11aS5wZjsKICByZXR1',
'cm4gYDxkaXYgY2xhc3M9ImNhcmQgcGZiYXIiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9ImFsaWduLWl0ZW1zOmVuZCI+PGxhYmVsIHN0eWxlPSJmbGV4OjAg',
'MSAxMjBweCI+2KfZhNiz2YbYqTxzZWxlY3QgZGF0YS1wZj0ieSI+PG9wdGlvbiB2YWx1ZT0iIj7Zg9mEINin2YTYs9mG2YjYp9iqPC9vcHRpb24+JHt5ZWFy',
'c0xpc3QoKS5tYXAoeT0+YDxvcHRpb24gJHtmLnk9PT15JiYhZi5mcm9tPydzZWxlY3RlZCc6Jyd9PiR7eX08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVj',
'dD48L2xhYmVsPjxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTMwcHgiPtin2YTYtNmH2LE8c2VsZWN0IGRhdGEtcGY9Im0iICR7Zi55JiYhZi5mcm9tPycnOidk',
'aXNhYmxlZCd9PjxvcHRpb24gdmFsdWU9IiI+2YPZhCDYp9mE2LTZh9mI2LE8L29wdGlvbj4ke1suLi5BcnJheSgxMildLm1hcCgoXyxrKT0+YDxvcHRpb24g',
'dmFsdWU9IiR7aysxfSIgJHsrZi5tPT09aysxJiYhZi5mcm9tPydzZWxlY3RlZCc6Jyd9PiR7aysxfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0Pjwv',
'bGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxNjBweCI+2YXZhiDZitmI2YU8aW5wdXQgdHlwZT0iZGF0ZSIgZGF0YS1wZj0iZnJvbSIgdmFsdWU9IiR7',
'ci5mcm9tfSI+PC9sYWJlbD48bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDE2MHB4Ij7YpdmE2Ykg2YrZiNmFPGlucHV0IHR5cGU9ImRhdGUiIGRhdGEtcGY9InRv',
'IiB2YWx1ZT0iJHtyLnRvfSI+PC9sYWJlbD4ke3dpdGhHcmFuP2A8bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDEzMHB4Ij7Yp9mE2LnYsdi2INio2YA8c2VsZWN0',
'IGRhdGEtcGY9ImdyYW4iPiR7W1snYXV0bycsJ9iq2YTZgtin2KbZiiddLFsnZGF5Jywn2YrZiNmFJ10sWydtb250aCcsJ9i02YfYsSddLFsneWVhcicsJ9iz',
'2YbYqSddXS5tYXAoKFtrLHZdKT0+YDxvcHRpb24gdmFsdWU9IiR7a30iICR7Zi5ncmFuPT09az8nc2VsZWN0ZWQnOicnfT4ke3Z9PC9vcHRpb24+YCkuam9p',
'bignJyl9PC9zZWxlY3Q+PC9sYWJlbD5gOicnfTxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTQwcHgiPtin2YTZhdiu2LLZhjxzZWxlY3QgZGF0YS1wZj0id2gi',
'PjxvcHRpb24gdmFsdWU9IiI+2KfZhNmF2K7YstmG2YrZhjwvb3B0aW9uPiR7V0gubWFwKHc9PmA8b3B0aW9uICR7ZmlsdGVyPT09dz8nc2VsZWN0ZWQnOicn',
'fT4ke3d9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD48L2Rpdj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tdG9wOjhweCI+',
'PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXBmcT0idG9kYXkiPtin2YTZitmI2YU8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtcGZxPSJtb250',
'aCI+2YfYsNinINin2YTYtNmH2LE8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtcGZxPSJ5ZWFyIj7Zh9iw2Ycg2KfZhNiz2YbYqTwvYnV0dG9u',
'PjxzcGFuIGNsYXNzPSJtdXQiPtin2YTZgdiq2LHYqSDYp9mE2YXYudix2YjYttipOiA8YiBkaXI9Imx0ciI+JHtlc2Moci5sYWJlbCl9PC9iPjwvc3Bhbj48',
'L2Rpdj48L2Rpdj5gfQpmdW5jdGlvbiBwZlNldChrLHYpe2NvbnN0IGY9dWkucGY7CiAgaWYoaz09PSd5Jyl7Zi55PXY7Zi5tPScnO2YuZnJvbT1mLnRvPScn',
'fQogIGVsc2UgaWYoaz09PSdtJyl7Zi5tPXY7Zi5mcm9tPWYudG89Jyd9CiAgZWxzZSBpZihrPT09J2Zyb20nfHxrPT09J3RvJyl7Y29uc3Qgbz1rPT09J2Zy',
'b20nP3tmcm9tOnYsdG86Zi50b3x8cGZSYW5nZSgpLnRvfTp7ZnJvbTpmLmZyb218fHBmUmFuZ2UoKS5mcm9tLHRvOnZ9O2lmKCFvLmZyb218fCFvLnRvKXJl',
'dHVybjtpZihvLmZyb20+by50byl7dG9hc3QoJ9iq2KfYsdmK2K4g2KfZhNio2K/Yp9mK2Kkg2KjYudivINiq2KfYsdmK2K4g2KfZhNmG2YfYp9mK2KknKTty',
'ZXR1cm59Zi5mcm9tPW8uZnJvbTtmLnRvPW8udG99CiAgZWxzZSBpZihrPT09J2dyYW4nKWYuZ3Jhbj12OwogIGVsc2UgaWYoaz09PSd3aCcpZmlsdGVyPXY7',
'CiAgdWkucGFnZT0wO3JlbmRlcigpfQpmdW5jdGlvbiBwZlF1aWNrKGspe2NvbnN0IHQ9dG9kYXkoKSxmPXVpLnBmO2YuZnJvbT1mLnRvPScnO2YueT10LnNs',
'aWNlKDAsNCk7Zi5tPWs9PT0nbW9udGgnP1N0cmluZygrdC5zbGljZSg1LDcpKTonJztpZihrPT09J3RvZGF5Jyl7Zi5mcm9tPWYudG89dH11aS5wYWdlPTA7',
'cmVuZGVyKCl9Ci8qIC0tLS0gcmVjb25jaWxpYXRpb24gLS0tLSAqLwpmdW5jdGlvbiBjaGVja3MoZnJvbSx0byx3aGYpewogIGNvbnN0IEU9YWxsRXZlbnRz',
'KCksb3V0PVtdLEM9Y2FsYyhmcm9tLHRvLHdoZixFKSxBTEw9Y2FsYygnMDAwMC0wMS0wMScsJzk5OTktMTItMzEnLHdoZixFKTsKICBjb25zdCBvaz0odCxk',
'KT0+b3V0LnB1c2goe3M6J29rJyx0LGR9KSxiYWQ9KHQsZCk9Pm91dC5wdXNoKHtzOidiYWQnLHQsZH0pLHdhcm49KHQsZCk9Pm91dC5wdXNoKHtzOid3YXJu',
'Jyx0LGR9KTsKICBjb25zdCBzdE5vdz1PYmplY3QuZW50cmllcyhTVCkuZmlsdGVyKChba10pPT4hd2hmfHxrLmVuZHNXaXRoKCd8Jyt3aGYpKS5yZWR1Y2Uo',
'KHMsWyx2XSk9PnMrdi5hdiwwKTsKICBjb25zdCBtaXNtPUFMTC5yb3dzLmZpbHRlcihyPT5NYXRoLmFicyhyLmNsb3NlLVNUW3Iua10uYXYpPjFlLTYpOwog',
'IChtaXNtLmxlbmd0aHx8TWF0aC5hYnMoQUxMLlQuY2xvc2Utc3ROb3cpPjFlLTY/YmFkOm9rKSgn2KfZhNix2LXZitivINin2YTYrdin2YTZiiDYp9mE2YXY',
'rdiz2YjYqCDZhdmGINin2YTYrdix2YPYp9iqID0g2LHYtdmK2K8g2KfZhNmG2LjYp9mFICjYrdin2YTYqSDYp9mE2YXYrtiy2YjZhiDZiNin2YTYo9i12YbY',
'p9mBKScsJ9il2KzZhdin2YTZiiAnK2ZtdChBTEwuVC5jbG9zZSkrJyDZhdmC2KfYqNmEICcrZm10KHN0Tm93KSsobWlzbS5sZW5ndGg/JyDCtyAnK21pc20u',
'bGVuZ3RoKycg2LXZhtmBINmF2K7YqtmE2YEnOicnKSk7CiAgY29uc3QgaWRuPUMucm93cy5maWx0ZXIocj0+ci5iYWQpLmxlbmd0aDsoaWRuP2JhZDpvayko',
'J9mE2YPZhCDYtdmG2YE6INij2YjZhCDYp9mE2YHYqtix2KkgKyDYp9mE2YjYp9ix2K8g4oiSINin2YTYtdin2K/YsSA9INii2K7YsSDYp9mE2YHYqtix2Kkn',
'LGlkbj9pZG4rJyDYtdmG2YEg2YTYpyDZitiq2LfYp9io2YInOifZg9mEINin2YTYo9i12YbYp9mBICgnK0Mucm93cy5sZW5ndGgrJykg2YXYqti32KfYqNmC',
'2KknKTsKICBjb25zdCBpc3M9bW92ZXMoKS5maWx0ZXIobT0+bS50eXBlPT09J0lzc3VlJyYmKCF3aGZ8fG0ud2g9PT13aGYpJiZTVFttLml0ZW0rJ3wnK20u',
'd2hdKS5maWx0ZXIobT0+e2NvbnN0IGQ9ZWZmRGF0ZShtLmRhdGUpO3JldHVybiBkJiZkPj1mcm9tJiZkPD10byYmKCFtLnBhc3QmJiFtLmhpc3R8fGQ8PU9Q',
'RU5fREFURSl9KS5yZWR1Y2UoKHMsbSk9PnMrbnVtKG0ucXR5KSwwKTsKICAoTWF0aC5hYnMoaXNzLUMuVC5pc3MpPjFlLTY/YmFkOm9rKSgn2KXYrNmF2KfZ',
'hNmKINin2YTYtdix2YEg2YHZiiDZh9iw2Ycg2KfZhNmB2KrYsdipID0g2KXYrNmF2KfZhNmKINin2YTYtdix2YEg2YHZiiDYs9is2YQg2KfZhNit2LHZg9in',
'2KonLGZtdChDLlQuaXNzKSsnINmF2YLYp9io2YQgJytmbXQoaXNzKSk7CiAgY29uc3QgUz1zZXJpZXMoZnJvbSx0byx3aGYsZWZmR3Jhbih7ZnJvbSx0b30p',
'LEUpOyhNYXRoLmFicyhTLmNsb3NlLVMuZGlyZWN0KT4xZS02fHxNYXRoLmFicyhTLmNsb3NlLUMuVC5jbG9zZSk+MWUtNj9iYWQ6b2spKCfYrNiv2YjZhCDY',
'p9mE2YHYqtix2KfYqiAo2YrZiNmFL9i02YfYsS/Ys9mG2KkpINmK2LfZhNi5INmG2YHYsyDYp9mE2LHYtdmK2K8g2KfZhNiu2KrYp9mF2Yog2YTZhNij2LXZ',
'htin2YEnLGZtdChTLmNsb3NlKSsnIC8gJytmbXQoUy5kaXJlY3QpKycgLyAnK2ZtdChDLlQuY2xvc2UpKTsKICBjb25zdCBPRD1jYWxjKE9QRU5fREFURSxP',
'UEVOX0RBVEUsd2hmLEUpLGNudD1PYmplY3QuZW50cmllcyhTVCkuZmlsdGVyKChba10pPT4hd2hmfHxrLmVuZHNXaXRoKCd8Jyt3aGYpKS5yZWR1Y2UoKHMs',
'W2tdKT0+cytvcGVuT2YoLi4uay5zcGxpdCgnfCcpKSwwKTsKICAoTWF0aC5hYnMoT0QuVC5jbG9zZS1jbnQpPjFlLTY/d2FybjpvaykoJ9ix2LXZitivICcr',
'T1BFTl9EQVRFKycg2KfZhNmF2K3Ys9mI2KggPSDYp9mE2KzYsdivINin2YTYp9mB2KrYqtin2K3ZiiDZgdmKINin2YTYtNmK2KonLE1hdGguYWJzKE9ELlQu',
'Y2xvc2UtY250KT4xZS02PyfZhdiu2KrZhNmBOiAnK2ZtdChPRC5ULmNsb3NlKSsnINmF2YLYp9io2YQgJytmbXQoY250KSsnICjZgdmK2Ycg2K3YsdmD2KfY',
'qiDZhdiz2KzZhNipINio2KrYp9ix2YrYriDZgtio2YQg2KfZhNis2LHYryknOmZtdChjbnQpKTsKICBjb25zdCB1bmQwPUUuZmlsdGVyKGU9PmUudW5kYXRl',
'ZCkubGVuZ3RoO2lmKHVuZDApYmFkKCfYrdix2YPYp9iqINit2KfZhNmK2Kkg2KjYr9mI2YYg2KrYp9ix2YrYriDYtdin2YTYrSAo2YXYrdiz2YjYqNipINmB',
'2Yog2KPZiNmEINmK2YjZhSDYqNi52K8g2KfZhNis2LHYryknLHVuZDArJyDYrdix2YPYqdiMINin2YPYqtio2Yog2YTZh9inINiq2KfYsdmK2K4g2YHZiiDY',
'p9mE2LTZitiqJyk7CiAgY29uc3QgZWFybHk9VFguZmlsdGVyKHQ9PmVmZkRhdGUodC5kYXRlKSYmZWZmRGF0ZSh0LmRhdGUpPD1PUEVOX0RBVEUpLmxlbmd0',
'aDtpZihlYXJseSl3YXJuKCfYrdix2YPYp9iqINmF2LPYrNmE2Kkg2KjYqtin2LHZitiuINmK2LPYp9mI2Yog2KPZiCDZgtio2YQg2KrYp9ix2YrYriDYp9mE',
'2KzYsdivJyxlYXJseSsnINit2LHZg9ipINmF2K3Ys9mI2KjYqSDZgdmI2YIg2KfZhNis2LHYr9iMINix2KfYrNi52YrZh9inJyk7CiAgY29uc3QgdW5kPVsu',
'Li5oaXN0LC4uLlBBU1RdLmZpbHRlcihtPT4hZWZmRGF0ZShtLmRhdGUpKS5sZW5ndGg7aWYodW5kKXdhcm4oJ9it2LHZg9in2Kog2KPYsdi02YrZgSDYqNiv',
'2YjZhiDYo9mKINiq2KfYsdmK2K4gKNmF2LQg2K/Yp9iu2YTYqSDZgdmKINij2Yog2YHYqtix2KkpJyx1bmQrJyDYrdix2YPYqScpOwogIGNvbnN0IG1vPVsu',
'Li5oaXN0LC4uLlBBU1RdLmZpbHRlcihtPT4vXlxkezR9LVxkezJ9JC8udGVzdChTdHJpbmcobS5kYXRlKSkpLmxlbmd0aDtpZihtbyl3YXJuKCfYrdix2YPY',
'p9iqINij2LHYtNmK2YEg2YXYudix2YjZgSDYtNmH2LHZh9inINio2LMgKNmF2K3Ys9mI2KjYqSDZgdmKINij2YjZhCDYp9mE2LTZh9ixKScsbW8rJyDYrdix',
'2YPYqScpOwogIGNvbnN0IGZ4PWhpc3QuZmlsdGVyKG09Pm0uZml4KTtpZihmeC5sZW5ndGgpd2Fybign2KrZiNin2LHZitiuINin2KrYtdmE2K3YqiAo2YrZ',
'iNmFINmI2LTZh9ixINmF2YLZhNmI2KjZitmGINio2LnYryDYqtin2LHZitiuINin2YTYrNix2K8pJyxmeC5sZW5ndGgrJyDYrdix2YPYqSAo2YXYq9in2YQ6',
'ICcrZnhbMF0uZml4Kycg4oaQICcrZnhbMF0uZGF0ZSsnKScpOwogIGNvbnN0IGxhdGU9Wy4uLmhpc3QsLi4uUEFTVF0uZmlsdGVyKG09PmVmZkRhdGUobS5k',
'YXRlKT5PUEVOX0RBVEUpLmxlbmd0aDtpZihsYXRlKXdhcm4oJ9it2LHZg9in2Kog2KPYsdi02YrZgSDYqNiq2KfYsdmK2K4g2KjYudivINin2YTYrNix2K8g',
'2KfZhNin2YHYqtiq2KfYrdmKICjZhdi0INmF2K3Ys9mI2KjYqSknLGxhdGUrJyDYrdix2YPYqScpOwogIGlmKHNraXBwZWRFdi5sZW5ndGgpe2NvbnN0IGVm',
'Zj1za2lwcGVkRXYuZmlsdGVyKG09PlNJR04obS50eXBlKSkubGVuZ3RoLGV4PXNraXBwZWRFdlswXTsoZWZmP2JhZDp3YXJuKSgn2K3YsdmD2KfYqiDYtdmG',
'2YHZh9inINij2Ygg2YXYrtiy2YbZh9inINi62YrYsSDZhdi52LHZiNmBICjZhdi0INmF2K3Ys9mI2KjYqSDZgdmKINin2YTYo9ix2LXYr9ipKScsc2tpcHBl',
'ZEV2Lmxlbmd0aCsnINit2LHZg9ipJysoZWZmPycg2YXZhtmH2KcgJytlZmYrJyDYqNiq2KPYq9ixINi52YTZiSDYp9mE2LHYtdmK2K8nOicgKNmG2YjYudmH',
'2Kcg2YXYqNmK2KPYq9ix2LQg2LnZhNmJINin2YTZhdiq2KfYrSknKSsnIMK3INmF2KvYp9mEOiAnK3RuYW1lKGV4LnR5cGUpKycg2LXZhtmBICcrZXguaXRl',
'bSsnINio2KrYp9ix2YrYriAnK2V4LmRhdGUrJyDYpdiw2YYgJysoZXgucmVmfHwn4oCUJykrJyDCtyDZhNin2LLZhSDZitiq2K3Yr9ivINin2YTZhdiu2LLZ',
'hiDYo9mIINin2YTYtdmG2YEg2YXZhiDYp9mE2LTZitiqJyl9ZWxzZSBvaygn2YPZhCDYp9mE2K3YsdmD2KfYqiDZhdix2KjZiNi32Kkg2KjYtdmG2YEg2YjZ',
'hdiu2LLZhiDZhdi52LHZiNmB2YrZhicsJycpOwogIGNvbnN0IGZpcnN0PWFsbEV2ZW50cygpLmZpbHRlcihlPT5lLnNyYyE9PSd0eCcmJmUuZCkubWFwKGU9',
'PmUuZCkuc29ydCgpWzBdOwogIGlmKGZpcnN0KXtjb25zdCB6PWNhbGMoZmlyc3QsZmlyc3QsJycsRSksbmVnPXoucm93cy5maWx0ZXIocj0+ci5vcGVuPDAp',
'Lmxlbmd0aDtpZihuZWcpd2Fybign2KPYsdi12K/YqSDYqtmC2K/Zitix2YrYqSDZgtio2YQg2KfZhNis2LHYrzog2KPYtdmG2KfZgSDYsdi12YrYr9mH2Kcg',
'2KfZhNmF2LTYqtmCINmB2Yog2KPZiNmEINin2YTYs9is2YQg2LPYp9mE2KgnLG5lZysnINi12YbZgS/Zhdiu2LLZhtiMINmK2LnZhtmKINmB2YrZhyDYp9iz',
'2KrZhNin2YXYp9iqINmF2LQg2YXYs9is2YTYqSDZgdmKINin2YTYs9is2YQuINin2YTYo9ix2LXYr9ipINmC2KjZhCAnK09QRU5fREFURSsnINiq2YLYr9mK',
'2LHZitipLicpO2Vsc2Ugb2soJ9in2YTYo9ix2LXYr9ipINin2YTZhdi02KrZgtipINmC2KjZhCDYp9mE2KzYsdivINmD2YTZh9inINmF2YjYrNio2KknLCcn',
'KX0KICBjb25zdCBwZW5kPVRYLmZpbHRlcih0PT5jaGVjayh0KSkubGVuZ3RoO2lmKHBlbmQpd2Fybign2K3YsdmD2KfYqiDYqtit2KrYp9isINmF2LHYp9is',
'2LnYqSDYo9mIINiq2YjZgtmK2LknLHBlbmQrJyDYrdix2YPYqScpOwogIHJldHVybiBvdXR9Ci8qIC0tLS0gYmFsYW5jZXMgcGFnZSAtLS0tICovCmNvbnN0',
'IEJBTF9IPVsn2KfZhNmD2YjYrycsJ9in2YTZiNi12YEnLCfYo9mI2YQg2KfZhNmB2KrYsdipJywn2KfYs9iq2YTYp9mFJywn2YXYsdiq2KzYuSDYs9mE2YrZ',
'hScsJ9iq2K3ZiNmK2YQg2YjYp9ix2K8nLCfYtdix2YEnLCfYqtit2YjZitmEINi12KfYr9ixJywn2KrYs9mI2YrYqSAo4oiSKScsJ9ii2K7YsSDYp9mE2YHY',
'qtix2KknLCfYqtin2YTZgSDYsdin2KzYuSddOwpmdW5jdGlvbiBiYWxSb3dzKEMpe2NvbnN0IG09bmV3IE1hcCgpO2Zvcihjb25zdCByIG9mIEMucm93cyl7',
'Y29uc3Qgaz1maWx0ZXI/ci5rOnIuaWQ7bGV0IHg9bS5nZXQoayk7aWYoIXgpe3g9e2lkOnIuaWQsb3BlbjowLHJlYzowLHJldDowLHhpbjowLGlzczowLHhv',
'dXQ6MCxhZGo6MCxjbG9zZTowLGRtZzowfTttLnNldChrLHgpfWZvcihjb25zdCBmIG9mIFsnb3BlbicsJ3JlYycsJ3JldCcsJ3hpbicsJ2lzcycsJ3hvdXQn',
'LCdhZGonLCdjbG9zZScsJ2RtZyddKXhbZl0rPXJbZl19CiAgbGV0IEw9Wy4uLm0udmFsdWVzKCldLmZpbHRlcih4PT5tYXRjaChCWVt4LmlkXSx1aS5icXx8',
'JycpKTtpZighdWkucGYuYWxsKUw9TC5maWx0ZXIoeD0+eC5vcGVufHx4LmNsb3NlfHx4LnJlY3x8eC5yZXR8fHgueGlufHx4Lmlzc3x8eC54b3V0fHx4LmFk',
'anx8eC5kbWcpO3JldHVybiBMLnNvcnQoKGEsYik9PihCWVthLmlkXS5jb2RlKS5sb2NhbGVDb21wYXJlKEJZW2IuaWRdLmNvZGUpKX0KZnVuY3Rpb24gYmFs',
'VGFibGUoKXtjb25zdCByPXBmUmFuZ2UoKSxDPWNhbGMoci5mcm9tLHIudG8sZmlsdGVyKSxMPWJhbFJvd3MoQykscGc9cGFnZXIoTC5sZW5ndGgsNDApLFQ9',
'Qy5UOwogIGNvbnN0IHRvdD1gPHRyIHN0eWxlPSJmb250LXdlaWdodDo3MDA7YmFja2dyb3VuZDp2YXIoLS1zb2Z0KSI+PHRkIGNvbHNwYW49IjIiPtin2YTY',
'pdis2YXYp9mE2YogKCR7Qy5yb3dzLmxlbmd0aD8n2YPZhCDYp9mE2KPYtdmG2KfZgSc6Jyd9KTwvdGQ+PHRkPiR7Zm10KFQub3Blbil9PC90ZD48dGQ+JHtm',
'bXQoVC5yZWMpfTwvdGQ+PHRkPiR7Zm10KFQucmV0KX08L3RkPjx0ZD4ke2ZtdChULnhpbil9PC90ZD48dGQ+JHtmbXQoVC5pc3MpfTwvdGQ+PHRkPiR7Zm10',
'KFQueG91dCl9PC90ZD48dGQ+JHtmbXQoVC5hZGopfTwvdGQ+PHRkPiR7Zm10KFQuY2xvc2UpfTwvdGQ+PHRkPiR7Zm10KFQuZG1nKX08L3RkPjwvdHI+YDsK',
'ICByZXR1cm4gdGFibGUoQkFMX0gsdG90K0wuc2xpY2UodWkucGFnZSo0MCx1aS5wYWdlKjQwKzQwKS5tYXAoeD0+YDx0cj48dGQ+JHtpdGVtTGluayh4Lmlk',
'KX08L3RkPjx0ZCBjbGFzcz0id3JhcCI+PGJkaT4ke2VzYyhCWVt4LmlkXS5uYW1lKX08L2JkaT48L3RkPjx0ZD4ke2ZtdCh4Lm9wZW4pfTwvdGQ+PHRkPiR7',
'Zm10KHgucmVjKX08L3RkPjx0ZD4ke2ZtdCh4LnJldCl9PC90ZD48dGQ+JHtmbXQoeC54aW4pfTwvdGQ+PHRkPiR7Zm10KHguaXNzKX08L3RkPjx0ZD4ke2Zt',
'dCh4LnhvdXQpfTwvdGQ+PHRkPiR7Zm10KHguYWRqKX08L3RkPjx0ZD48Yj4ke2ZtdCh4LmNsb3NlKX08L2I+PC90ZD48dGQ+JHtmbXQoeC5kbWcpfTwvdGQ+',
'PC90cj5gKS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDYo9i12YbYp9mBINio2K3YsdmD2Kkg2KPZiCDYsdi12YrYryDZgdmKINmH2LDZhyDYp9mE2YHYqtix',
'2KknKStwZ30KVklFV1MuYmFsPSgpPT57Y29uc3Qgcj1wZlJhbmdlKCksZz1lZmZHcmFuKHIpLFM9c2VyaWVzKHIuZnJvbSxyLnRvLGZpbHRlcixnKSxDPWNh',
'bGMoci5mcm9tLHIudG8sZmlsdGVyKSxjaz1jaGVja3Moci5mcm9tLHIudG8sZmlsdGVyKSxuYj1jay5maWx0ZXIoeD0+eC5zPT09J2JhZCcpLmxlbmd0aCxu',
'dz1jay5maWx0ZXIoeD0+eC5zPT09J3dhcm4nKS5sZW5ndGg7CiAgY29uc3QgZXN0PXIuZnJvbTw9T1BFTl9EQVRFOwogIHJldHVybiBwZkJhcih0cnVlKStg',
'PGRpdiBjbGFzcz0iZ3JpZCBnNCI+JHtbWyfYsdi12YrYryDYo9mI2YQg2KfZhNmB2KrYsdipJyxDLlQub3Blbl0sWyfYpdis2YXYp9mE2Yog2KfZhNmI2KfY',
'sdivJyxDLlQuaW5dLFsn2KXYrNmF2KfZhNmKINin2YTYtdin2K/YsScsQy5ULm91dF0sWyfYsdi12YrYryDYotiu2LEg2KfZhNmB2KrYsdipJyxDLlQuY2xv',
'c2VdXS5tYXAoKFtsLHZdKT0+YDxkaXYgY2xhc3M9ImNhcmQga3BpIj48c3Bhbj4ke2x9PC9zcGFuPjxiPiR7Zm10KHYpfTwvYj48L2Rpdj5gKS5qb2luKCcn',
'KX08L2Rpdj4KICAke2VzdD9gPGRpdiBjbGFzcz0iY2FyZCIgc3R5bGU9ImJvcmRlci1jb2xvcjp2YXIoLS13MikiPjxiPtiq2YbYqNmK2Yc6PC9iPiDYp9mE',
'2YHYqtix2Kkg2YHZitmH2Kcg2KPZitin2YUg2YLYqNmEINin2YTYrNix2K8g2KfZhNin2YHYqtiq2KfYrdmKICgke2VzYyhPUEVOX0RBVEUpfSkuINin2YTY',
'o9ix2LXYr9ipINmC2KjZhCDYp9mE2KrYp9ix2YrYriDYr9mHIDxiPtiq2YLYr9mK2LHZitipPC9iPjog2KjYqtiq2K3Ys9ioINio2KfZhNix2KzZiNi5INmF',
'2YYg2KfZhNis2LHYryDZiNi52YPYsyDYrdix2YPYp9iqINin2YTYs9is2YTYjCDZiNmF2YHZiti0INis2LHYryDZgdi52YTZiiDZhNmH2KcuPC9kaXY+YDon',
'J30KICA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbiI+PGgyPtin2YTYo9ix',
'2LXYr9ipINit2LPYqCAke2c9PT0nZGF5Jz8n2KfZhNmK2YjZhSc6Zz09PSdtb250aCc/J9in2YTYtNmH2LEnOifYp9mE2LPZhtipJ308L2gyPjxidXR0b24g',
'Y2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNzdkJhbCI+2KrYtdiv2YrYsSBFeGNlbC9DU1Y8L2J1dHRvbj48L2Rpdj4ke3RhYmxlKFsn2KfZhNmB2KrYsdipJywn',
'2KPZiNmEINin2YTZgdiq2LHYqScsJ9mI2KfYsdivJywn2YXYsdiq2KzYuSDYs9mE2YrZhScsJ9i12LHZgScsJ9i12KfYr9ixINii2K7YsScsJ9ii2K7YsSDY',
'p9mE2YHYqtix2KknLCfYqtin2YTZgSDYsdin2KzYuScsJyddLFMuQi5tYXAoYj0+YDx0cj48dGQgZGlyPSJsdHIiPiR7ZXNjKGIubCl9PC90ZD48dGQ+JHtm',
'bXQoYi5vcGVuKX08L3RkPjx0ZD4ke2ZtdChiLnJlYytiLnhpbil9PC90ZD48dGQ+JHtmbXQoYi5yZXQpfTwvdGQ+PHRkPiR7Zm10KGIuaXNzKX08L3RkPjx0',
'ZD4ke2ZtdChiLnhvdXQrYi5hZGopfTwvdGQ+PHRkPjxiPiR7Zm10KGIuY2xvc2UpfTwvYj48L3RkPjx0ZD4ke2ZtdChiLmRtZyl9PC90ZD48dGQ+JHtiLmVz',
'dD8nPHNwYW4gY2xhc3M9InBpbGwgd2FybiI+2KrZgtiv2YrYsdmKPC9zcGFuPic6JzxzcGFuIGNsYXNzPSJwaWxsIG9rIj7Zgdi52YTZijwvc3Bhbj4nfTwv',
'dGQ+PC90cj5gKS5qb2luKCcnKStgPHRyIHN0eWxlPSJmb250LXdlaWdodDo3MDA7YmFja2dyb3VuZDp2YXIoLS1zb2Z0KSI+PHRkPtin2YTYpdis2YXYp9mE',
'2Yo8L3RkPjx0ZD4ke2ZtdChTLm9wZW4pfTwvdGQ+PHRkPiR7Zm10KEMuVC5yZWMrQy5ULnhpbil9PC90ZD48dGQ+JHtmbXQoQy5ULnJldCl9PC90ZD48dGQ+',
'JHtmbXQoQy5ULmlzcyl9PC90ZD48dGQ+JHtmbXQoQy5ULnhvdXQrQy5ULmFkail9PC90ZD48dGQ+JHtmbXQoUy5jbG9zZSl9PC90ZD48dGQ+JHtmbXQoQy5U',
'LmRtZyl9PC90ZD48dGQ+PC90ZD48L3RyPmApfTxwIGNsYXNzPSJtdXQiPsKr2YjYp9ix2K/CuyA9INin2LPYqtmE2KfZhSArINiq2K3ZiNmK2YQg2YjYp9ix',
'2K8gKyDYrtix2YjYrCDZhdmGINin2YTZgdit2LUv2LnZiNiv2Kkg2YXZhiDYp9mE2KXYtdmE2KfYrSArINiq2LPZiNmK2Kkg2KjYp9mE2LLZitin2K/YqS4g',
'wqvYtdin2K/YsSDYotiu2LHCuyA9INiq2K3ZiNmK2YQg2LXYp9iv2LEgKyDYqtiz2YjZitipINio2KfZhNi52KzYsi48L3A+PC9kaXY+CiAgPGRpdiBjbGFz',
'cz0iY2FyZCI+PGgyPtiq2YHYtdmK2YQg2KfZhNij2LXZhtin2YE8L2gyPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206OHB4Ij48bGFi',
'ZWw+2KjYrdirPGlucHV0IGlkPSJicSIgdmFsdWU9IiR7ZXNjKHVpLmJxfHwnJyl9Ij48L2xhYmVsPjxsYWJlbCBzdHlsZT0iZmxleDowIDAgYXV0bzthbGln',
'bi1zZWxmOmVuZCI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBkYXRhLXBmPSJhbGwiICR7dWkucGYuYWxsPydjaGVja2VkJzonJ30gc3R5bGU9IndpZHRoOmF1',
'dG8iPiDYpdi42YfYp9ixINin2YTYo9i12YbYp9mBINio2K/ZiNmGINit2LHZg9ipPC9sYWJlbD48L2Rpdj48ZGl2IGlkPSJsaXN0Ij4ke2JhbFRhYmxlKCl9',
'PC9kaXY+PC9kaXY+CiAgPGRpdiBjbGFzcz0iY2FyZCI+PGgyPtmB2K3ZiNi12KfYqiDYp9mE2YXYt9in2KjZgtipIDxzcGFuIGNsYXNzPSJwaWxsICR7bmI/',
'J2xvdyc6bnc/J3dhcm4nOidvayd9Ij4ke25iP25iKycg2K7Yt9ijJzpudz9udysnINmF2YTYp9it2LjYqSc6J9iz2YTZitmFJ308L3NwYW4+PC9oMj48dWwg',
'Y2xhc3M9Imxpc3QiPiR7Y2subWFwKHg9PmA8bGk+PHNwYW4+JHt4LnM9PT0nb2snPyfinIUnOngucz09PSdiYWQnPyfinYwnOifimqDvuI8nfSAke2VzYyh4',
'LnQpfTwvc3Bhbj48c3BhbiBjbGFzcz0ibXV0IiBzdHlsZT0idGV4dC1hbGlnbjplbmQiPiR7ZXNjKHguZCl9PC9zcGFuPjwvbGk+YCkuam9pbignJyl9PC91',
'bD48L2Rpdj5gfTsKZnVuY3Rpb24gY3N2QmFsKCl7Y29uc3Qgcj1wZlJhbmdlKCksQz1jYWxjKHIuZnJvbSxyLnRvLGZpbHRlciksUz1zZXJpZXMoci5mcm9t',
'LHIudG8sZmlsdGVyLGVmZkdyYW4ocikpOwogIGNzdignYmFsYW5jZXMtJytyLmZyb20rJ18nK3IudG8rJy5jc3YnLFtbJ1BlcmlvZCcsJ09wZW5pbmcnLCdS',
'ZWNlaXB0JywnUmV0dXJuZWQgT0snLCdUcmFuc2ZlciBpbicsJ0lzc3VlJywnVHJhbnNmZXIgb3V0JywnQWRqdXN0ICgtKScsJ0Nsb3NpbmcnLCdEYW1hZ2Vk',
'IHJldHVybmVkJywnQmFzaXMnXSwuLi5TLkIubWFwKGI9PltiLmwsYi5vcGVuLGIucmVjLGIucmV0LGIueGluLGIuaXNzLGIueG91dCxiLmFkaixiLmNsb3Nl',
'LGIuZG1nLGIuZXN0Pydlc3RpbWF0ZWQnOidhY3R1YWwnXSksW10sWydJdGVtIElEJywnSXRlbSBDb2RlJywnRGVzY3JpcHRpb24nLCdPcGVuaW5nJywnUmVj',
'ZWlwdCcsJ1JldHVybmVkIE9LJywnVHJhbnNmZXIgaW4nLCdJc3N1ZScsJ1RyYW5zZmVyIG91dCcsJ0FkanVzdCAoLSknLCdDbG9zaW5nJywnRGFtYWdlZCBy',
'ZXR1cm5lZCddLC4uLmJhbFJvd3MoQykubWFwKHg9Plt4LmlkLEJZW3guaWRdLmNvZGUsQllbeC5pZF0ubmFtZSx4Lm9wZW4seC5yZWMseC5yZXQseC54aW4s',
'eC5pc3MseC54b3V0LHguYWRqLHguY2xvc2UseC5kbWddKSxbJ1RPVEFMJywnJywnJyxDLlQub3BlbixDLlQucmVjLEMuVC5yZXQsQy5ULnhpbixDLlQuaXNz',
'LEMuVC54b3V0LEMuVC5hZGosQy5ULmNsb3NlLEMuVC5kbWddXSl9CndpbmRvdy5fX2JiPXtjYWxjLHNlcmllcyxjaGVja3MsYWxsRXZlbnRzLHBmUmFuZ2Us',
'ZWZmRGF0ZSxnZXQgT1BFTl9EQVRFKCl7cmV0dXJuIE9QRU5fREFURX19OwoKLyogLS0tLS0tLS0tLSBmaXggYSBmbGFnZ2VkIG1vdmVtZW50IHN0cmFpZ2h0',
'IGZyb20gdGhlIGFsZXJ0IC0tLS0tLS0tLS0gKi8KY29uc3QgRklYRj17J9in2YTZhdiu2LLZhiDZhtin2YLYtSc6J3doJywn2LHZgtmFINin2YTYpdiw2YYg',
'2YbYp9mC2LUnOidyZWYnLCfYp9mE2YXYs9iq2YTZhSDZhtin2YLYtSc6J3JlY3YnLCfYp9mE2YXZj9iz2YTZkNmR2YUg2YbYp9mC2LUnOidoYW5kJywn2KjY',
'p9mG2KrYuNin2LEg2KfZhNiq2YjZgtmK2LknOid3c2lnJ307CmZ1bmN0aW9uIGZpeFR4KGlkKXsKICBjb25zdCB0PVRYLmZpbmQoeD0+eC5pZD09PWlkKTtp',
'ZighdClyZXR1cm4gdG9hc3QoJ9in2YTYrdix2YPYqSDYr9mKINmF2LQg2YXZiNis2YjYr9ipJyk7CiAgY29uc3QgYz1jaGVjayh0KSxmPUZJWEZbY118fCcn',
'LGhlYWQ9YDxoMj4ke3RuYW1lKHQudHlwZSl9IMK3IDxiZGk+JHtlc2MoQllbdC5pdGVtXT8ubmFtZXx8dC5pdGVtKX08L2JkaT48L2gyPjxwIGNsYXNzPSJt',
'dXQiPiR7ZXNjKHQuZGF0ZSl9IMK3INin2YTZg9mF2YrYqSAke2ZtdCh0LnF0eSl9JHt0LndoPycgwrcgJytlc2ModC53aCk6Jyd9IMK3INil2LDZhiAke2Vz',
'Yyh0LnJlZnx8J+KAlCcpfTwvcD5gOwogIGNvbnN0IGNsb3NlPSc8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7Y',
'pdi62YTYp9mCPC9idXR0b24+JzsKICBpZighYyl7JCgnI2RsZycpLmlubmVySFRNTD1oZWFkKyc8cD7Yp9mE2K3YsdmD2Kkg2K/ZiiDYs9mE2YrZhdipINmI',
'2YXZgdmK2LQg2LnZhNmK2YfYpyDZhdmE2KfYrdi42KfYqi48L3A+PGRpdiBjbGFzcz0icm93Ij4nK2Nsb3NlKyc8L2Rpdj4nO2lmKCEkKCcjZGxnJykub3Bl',
'bikkKCcjZGxnJykuc2hvd01vZGFsKCk7cmV0dXJufQogIGlmKGM9PT0n2LHZgtmFINi12YbZgSDYutmK2LEg2YXYudix2YjZgSd8fGM9PT0n2KrYrdmI2YrZ',
'hCDYutmK2LEg2YXYqtmI2KfYstmGJ3x8KCFHUyYmdC5zaGVldCkpewogICAgY29uc3Qgd2h5PWM9PT0n2KrYrdmI2YrZhCDYutmK2LEg2YXYqtmI2KfYstmG',
'Jz8n2KfZhNiq2K3ZiNmK2YQg2K/ZhyDZg9mF2YrZkdiq2Kcg2KfZhNi12KfYr9ixINmI2KfZhNmI2KfYsdivINmB2YrZhyDZhdi0INmF2KrYs9in2YjZitiq',
'2YrZhi4g2LTZiNmB2Yog2KfZhNit2LHZg9iq2YrZhiDZgdmKINin2YTYs9is2YTYjCDZiNij2YTYutmKINin2YTYutmE2Lcg2YjYs9is2ZHZhNmK2Ycg2YXZ',
'hiDYrNiv2YrYry4nOmM9PT0n2LHZgtmFINi12YbZgSDYutmK2LEg2YXYudix2YjZgSc/J9ix2YLZhSDYp9mE2LXZhtmBINmF2LQg2YXZiNis2YjYryDZgdmK',
'INmC2KfYptmF2Kkg2KfZhNij2LXZhtin2YEuINij2YTYutmKINin2YTYrdix2YPYqSDZiNiz2KzZkdmE2YrZh9inINio2KfZhNi12YbZgSDYp9mE2LXYrS4n',
'OifYp9mE2K3YsdmD2Kkg2K/ZiiDYrNin2YrYqSDZhdmGINin2YTYtNmK2Kog2KfZhNij2LXZhNmKINmI2YXYqtiq2LnYr9mE2LQg2YXZhiDZh9mG2KcuINi5',
'2K/ZkdmE2YrZh9inINmF2YYg2KrYp9ioIEFwcF9UcmFuc2FjdGlvbnMg2YHZiiDYp9mE2LTZitiqLic7CiAgICAkKCcjZGxnJykuaW5uZXJIVE1MPWhlYWQr',
'YDxwPjxzcGFuIGNsYXNzPSJwaWxsIHdhcm4iPiR7ZXNjKGMpfTwvc3Bhbj48L3A+PHA+JHt3aHl9PC9wPjxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiB0eXBl',
'PSJidXR0b24iIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idG9sb2ciIGRhdGEtcT0iJHtlc2ModC54cmVmfHx0LnJlZnx8dC5pdGVtKX0iPtin2YHYqtit',
'2Yog2KfZhNiz2KzZhCDYudmE2Ykg2KfZhNit2LHZg9ipINiv2Yo8L2J1dHRvbj4ke2Nsb3NlfTwvZGl2PmA7aWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcn',
'KS5zaG93TW9kYWwoKTtyZXR1cm59CiAgY29uc3QgbGVncz10LnhyZWY/VFguZmlsdGVyKHg9PngueHJlZj09PXQueHJlZiYmeC5pdGVtPT09dC5pdGVtKTpb',
'dF0scGVvcGxlPVsuLi5uZXcgU2V0KEJBU0UucGVvcGxlLm1hcChwPT5wWzFdKS5maWx0ZXIoQm9vbGVhbikpXTsKICBjb25zdCBuZWVkPWs9PmY9PT1rPycg',
'c3R5bGU9Im91dGxpbmU6M3B4IHNvbGlkIHZhcigtLWJhZCk7Ym9yZGVyLXJhZGl1czo4cHgiJzonJzsKICAkKCcjZGxnJykuaW5uZXJIVE1MPWA8Zm9ybSBp',
'ZD0iZml4Rm9ybSIgZGF0YS1pZD0iJHtlc2ModC5pZCl9Ij4ke2hlYWR9PHA+PHNwYW4gY2xhc3M9InBpbGwgd2FybiI+JHtlc2MoYyl9PC9zcGFuPiAke2xl',
'Z3MubGVuZ3RoPjE/JzxzcGFuIGNsYXNzPSJtdXQiPijYp9mE2KrYudiv2YrZhCDYqNmK2KrYt9io2YIg2LnZhNmJINi32LHZgdmKINin2YTYqtit2YjZitmE',
'KTwvc3Bhbj4nOicnfTwvcD48ZGl2IGNsYXNzPSJmb3JtIj4KICA8bGFiZWw+2KfZhNiq2KfYsdmK2K48aW5wdXQgbmFtZT0iZGF0ZSIgdHlwZT0iZGF0ZSIg',
'dmFsdWU9IiR7ZXNjKFN0cmluZyh0LmRhdGUpLnNsaWNlKDAsMTApKX0iPjwvbGFiZWw+CiAgPGxhYmVsJHtuZWVkKCd3aCcpfT7Yp9mE2YXYrtiy2YY8c2Vs',
'ZWN0IG5hbWU9IndoIiAke1dILmluY2x1ZGVzKHQud2gpPydkaXNhYmxlZCc6Jyd9PjxvcHRpb24gdmFsdWU9IiI+2KfYrtiq2KfYsdmKPC9vcHRpb24+JHtX',
'SC5tYXAodz0+YDxvcHRpb24gJHt0LndoPT09dz8nc2VsZWN0ZWQnOicnfT4ke3d9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD4KICA8',
'bGFiZWwke25lZWQoJ3JlZicpfT7YsdmC2YUg2KfZhNil2LDZhjxpbnB1dCBuYW1lPSJyZWYiIHZhbHVlPSIke2VzYyh0LnJlZil9IiBhdXRvY29tcGxldGU9',
'Im9mZiI+PC9sYWJlbD4KICA8bGFiZWwke25lZWQoJ3JlY3YnKX0+2KfZhNmF2LPYqtmE2YU8aW5wdXQgbmFtZT0icmVjdiIgbGlzdD0iZnhwIiB2YWx1ZT0i',
'JHtlc2ModC5yZWN2KX0iIGF1dG9jb21wbGV0ZT0ib2ZmIj48L2xhYmVsPgogIDxsYWJlbCR7bmVlZCgnaGFuZCcpfT7Yp9mE2YXZj9iz2YTZkNmR2YU8aW5w',
'dXQgbmFtZT0iaGFuZCIgbGlzdD0iZnhwIiB2YWx1ZT0iJHtlc2ModC5oYW5kKX0iIGF1dG9jb21wbGV0ZT0ib2ZmIj48L2xhYmVsPjxkYXRhbGlzdCBpZD0i',
'ZnhwIj4ke3Blb3BsZS5tYXAocD0+YDxvcHRpb24gdmFsdWU9IiR7ZXNjKHApfSI+YCkuam9pbignJyl9PC9kYXRhbGlzdD4KICA8bGFiZWw+2KfZhNiz2YrY',
'sdmK2KfZhDxpbnB1dCBuYW1lPSJzZXJpYWwiIHZhbHVlPSIke2VzYyh0LnNlcmlhbCl9Ij48L2xhYmVsPjxsYWJlbD7Yp9mE2YXZiNmC2Lk8aW5wdXQgbmFt',
'ZT0ibG9jIiB2YWx1ZT0iJHtlc2ModC5sb2MpfSI+PC9sYWJlbD48bGFiZWw+2YXZhNin2K3YuNin2Ko8aW5wdXQgbmFtZT0ibm90ZXMiIHZhbHVlPSIke2Vz',
'Yyh0Lm5vdGVzKX0iPjwvbGFiZWw+PC9kaXY+CiAgJHtuZWVkU2lnbih0KT9gPHAgY2xhc3M9Im11dCI+2K3Yp9mE2Kkg2KfZhNin2LnYqtmF2KfYrzog2KfZ',
'hNmF2K7YstmGICR7U3RyaW5nKHQud3NpZykuc3RhcnRzV2l0aCgnWWVzJyk/J9mF2YjZgtmR2LknOifYqNin2YbYqti42KfYsSDYp9mE2KrZiNmC2YrYuSd9',
'IMK3INin2YTZg9mH2LHYqNin2KEgJHtTdHJpbmcodC5lc2lnKS5zdGFydHNXaXRoKCdZZXMnKT8n2YXZiNmC2ZHYuSc6J9io2KfZhtiq2LjYp9ixINin2YTY',
'qtmI2YLZiti5J308L3A+YDonJ30KICA8ZGl2IGlkPSJmaXhFcnIiIHN0eWxlPSJjb2xvcjp2YXIoLS1iYWQpO2ZvbnQtd2VpZ2h0OjcwMDttaW4taGVpZ2h0',
'OjEuNGVtIj48L2Rpdj48ZGl2IGNsYXNzPSJyb3ciPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtit2YHYuCDYp9mE2KrYudiv2YrZhDwvYnV0dG9uPiR7Y2xv',
'c2V9PC9kaXY+PC9mb3JtPmA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTtjb25zdCBlbD0kKCcjZml4Rm9ybScpW2Y9PT0n',
'd3NpZyc/J3dzaWcnOmZ8fCdyZWYnXTtlbD8uZm9jdXM/LigpfQphc3luYyBmdW5jdGlvbiBmaXhTYXZlKGZvcm0pewogIGNvbnN0IGlkPWZvcm0uZGF0YXNl',
'dC5pZCx0PVRYLmZpbmQoeD0+eC5pZD09PWlkKSxlcnI9JCgnI2ZpeEVycicpO2lmKCF0KXJldHVybjsKICBjb25zdCBsZWdzPXQueHJlZj9UWC5maWx0ZXIo',
'eD0+eC54cmVmPT09dC54cmVmJiZ4Lml0ZW09PT10Lml0ZW0pOlt0XSx2PWs9PmZvcm1ba10/Zm9ybVtrXS52YWx1ZS50cmltKCk6Jyc7CiAgY29uc3QgcD17',
'ZGF0ZTp2KCdkYXRlJyl8fHQuZGF0ZSxyZWY6digncmVmJykscmVjdjp2KCdyZWN2JyksaGFuZDp2KCdoYW5kJyksc2VyaWFsOnYoJ3NlcmlhbCcpLGxvYzp2',
'KCdsb2MnKSxub3Rlczp2KCdub3RlcycpfTsKICBpZighV0guaW5jbHVkZXModC53aCkpcC53aD12KCd3aCcpOwogIGlmKCFXSC5pbmNsdWRlcyh0LndoKSYm',
'IXAud2gpcmV0dXJuIGVyci50ZXh0Q29udGVudD0n2KfYrtiq2KfYsdmKINin2YTZhdiu2LLZhic7CiAgY29uc3QgaWRzPVt0LmlkLC4uLmxlZ3MuZmlsdGVy',
'KHg9PnguaWQhPT10LmlkKS5tYXAoeD0+eC5pZCldO2xldCBvaz10cnVlOwogIGlmKEdTKW9rPWF3YWl0IHNoZWV0T3AoJ3VwZGF0ZVR4JyxbaWRzLHBdKTtl',
'bHNlIGZvcihjb25zdCB4IG9mIGxlZ3Mpe2NvbnN0IHE9ey4uLngsLi4ucH07aWYoeC5pZCE9PXQuaWQpcS53aD14LndoO29rPWF3YWl0IHdyaXRlKCd0eCcs',
'eC5pZCxxKTtpZighb2spYnJlYWt9CiAgaWYoIW9rKXtlcnIudGV4dENvbnRlbnQ9J9in2YTYrdmB2Lgg2YTZhSDZitiq2YUuINin2KrYo9mD2K/ZiiDZhdmG',
'INin2YTYp9iq2LXYp9mEJztyZXR1cm59CiAgJCgnI2RsZycpLmNsb3NlKCk7dG9hc3QoJ9iq2YUg2KrYudiv2YrZhCDYp9mE2K3YsdmD2KknKTtyZW5kZXIo',
'KX0KLyogLS0tLS0tLS0tLSBldmVudHMgLS0tLS0tLS0tLSAqLwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZT0+e2NvbnN0IHE9ZS50YXJn',
'ZXQuY2xvc2VzdD8uKCdbZGF0YS1wZnFdJyk7aWYocSlwZlF1aWNrKHEuZGF0YXNldC5wZnEpO2NvbnN0IHg9ZS50YXJnZXQuY2xvc2VzdD8uKCdbZGF0YS1m',
'aXhdJyk7aWYoeCl7ZS5wcmV2ZW50RGVmYXVsdCgpO2ZpeFR4KHguZGF0YXNldC5maXgpfX0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdzdWJtaXQn',
'LGU9PntpZihlLnRhcmdldC5pZD09PSdmaXhGb3JtJyl7ZS5wcmV2ZW50RGVmYXVsdCgpO2ZpeFNhdmUoZS50YXJnZXQpfX0pOwpjb25zdCBMSVNUUz17YmFs',
'OmJhbFRhYmxlLGl0ZW1zOml0ZW1zVGFibGUsc3RvY2s6c3RvY2tUYWJsZSxsb2c6bG9nVGFibGUsbGFiZWxzOmxhYmVsR3JpZCx0Y2F0OnRjVGFibGV9Owpj',
'b25zdCByZWxpc3Q9KCk9PnskKCcjbGlzdCcpLmlubmVySFRNTD1MSVNUU1t2aWV3XSgpO2lmKHZpZXc9PT0nbGFiZWxzJylkcmF3UVIoKX07CndpbmRvdy5C',
'Qkg9e3NhdmVCcmFuZDpwPT53aW5kb3cuQkJVJiYhQkJVLmNhbignYWRtaW4nKT9Qcm9taXNlLnJlc29sdmUoZmFsc2UpOnNhdmVCcmFuZCh7Y29tcGFueTpi',
'cmFuZC5jb21wYW55LHRpdGxlOmJyYW5kLnRpdGxlLGxvZ286YnJhbmQubG9nbyxwcmVmczpwfSksZ286az0+Z28oayksc2F2ZVVzZXJzOnU9PnNhdmVCcmFu',
'ZCh7Y29tcGFueTpicmFuZC5jb21wYW55LHRpdGxlOmJyYW5kLnRpdGxlLGxvZ286YnJhbmQubG9nbyx1c2Vyczp1fSksdG9hc3Q6bT0+dG9hc3QobSkscGFn',
'ZXM6KCk9PlBBR0VTfTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignYmJwJywoKT0+e2lmKHdpbmRvdy5CQlUmJiFCQlUucGFnZSh2aWV3KSl2aWV3PSdk',
'YXNoJztyZW5kZXIoKX0pO2RvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2JicC1sb2dpbicsKCk9Pnt2aWV3PSdkYXNoJztyZW5kZXIodHJ1ZSl9KTtkb2N1',
'bWVudC5hZGRFdmVudExpc3RlbmVyKCdiYnAtc29mdCcsKCk9PnJlbmRlcigpKTsKY29uc3QgYXJtPShiLHQpPT57aWYoYi5kYXRhc2V0LmFybWVkKXJldHVy',
'biB0cnVlO2IuZGF0YXNldC5hcm1lZD0xO2IudGV4dENvbnRlbnQ9dDtyZXR1cm4gZmFsc2V9Owpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdjbGljaycs',
'YXN5bmMgZT0+ewogIGNvbnN0IGI9ZS50YXJnZXQuY2xvc2VzdCgnYnV0dG9uJyk7aWYoIWIpcmV0dXJuO2NvbnN0IGQ9Yi5kYXRhc2V0OwogIGlmKGQubWUp',
'QkJVLm1lKCk7ZWxzZSBpZihkLnNreSl0b2dnbGVTa3koKTtlbHNlIGlmKGQubGFuZyl7QkJMLnRvZ2dsZSgpOyQoJyNkbGcnKS5jbG9zZSgpO3JlbmRlcigp',
'fQogIGVsc2UgaWYoZC5nbylnbyhkLmdvKTsKICBlbHNlIGlmKGQuZmlsdGVyKXtmaWx0ZXI9ZmlsdGVyPT09ZC5maWx0ZXI/Jyc6ZC5maWx0ZXI7cmVuZGVy',
'KHRydWUpfQogIGVsc2UgaWYoZC5pdGVtKXNob3dJdGVtKGQuaXRlbSk7CiAgZWxzZSBpZihkLnBhZ2Upe3VpLnBhZ2UrPStkLnBhZ2U7TElTVFNbdmlld10/',
'cmVsaXN0KCk6cmVuZGVyKCl9CiAgZWxzZSBpZihkLnR0KXtkaXJ0eT1mYWxzZTt1aS50eFR5cGU9ZC50dDtyZW5kZXIoKX0KICBlbHNlIGlmKGQuYWN0PT09',
'J2Nsb3NlJykkKCcjZGxnJykuY2xvc2UoKTsKICBlbHNlIGlmKGQuYWN0PT09J25ld2l0ZW0nKWl0ZW1Gb3JtKCk7CiAgZWxzZSBpZihkLmFjdD09PSdlZGl0',
'aXRlbScpaXRlbUZvcm0oQllbZC5pZF0pOwogIGVsc2UgaWYoZC5hY3Q9PT0ndHhmb3InKXt1aS50eEl0ZW09ZC5pZDt1aS50eFdoPXZpZXc9PT0nY291bnQn',
'P3VpLmN3aDp1aS50eFdoOyQoJyNkbGcnKS5jbG9zZSgpO2dvKCdtb3ZlJyl9CiAgZWxzZSBpZihkLmFjdD09PSdjYW0nKXN0YXJ0Q2FtKCk7CiAgZWxzZSBp',
'ZihkLmFjdD09PSdyZXNldCcpe3VpLmRvbmU9e307dWkuY3VyPW51bGw7a2VlcCgpO3JlbmRlcigpfQogIGVsc2UgaWYoZC5hY3Q9PT0nc2hlZXQnKXNoZWV0',
'KCk7CiAgZWxzZSBpZihkLmFjdD09PSdwcmludCcpZG9QcmludCgpOwogIGVsc2UgaWYoZC5hY3Q9PT0nbmV3Y3VzdCcpe2NmPXt3aG86JycsaGFuZDp1aS53',
'aG98fCcnLGRhdGU6dG9kYXkoKSxub3RlczonJyxsaW5lczpbe25hbWU6JycsY29kZTonJyxzZXJpYWw6JycscXR5OjEsY29uZDpDT05EU1swXSxwaG90bzon',
'J31dfTtkcmF3Q0YoKX0KICBlbHNlIGlmKGQuYWN0PT09J2FkZGxpbmUnKXtjZi5saW5lcy5wdXNoKHtuYW1lOicnLGNvZGU6Jycsc2VyaWFsOicnLHF0eTox',
'LGNvbmQ6Q09ORFNbMF0scGhvdG86Jyd9KTtkcmF3Q0YoKX0KICBlbHNlIGlmKGQucm1saW5lIT09dW5kZWZpbmVkKXtjZi5saW5lcy5zcGxpY2UoK2Qucm1s',
'aW5lLDEpO2RyYXdDRigpfQogIGVsc2UgaWYoZC5hY3Q9PT0ndGNuZXcnKXRjRWRpdChudWxsKTsKICBlbHNlIGlmKGQuYWN0PT09J3RjaW1wJyl0Y0ltcERs',
'ZygpOwogIGVsc2UgaWYoZC5hY3Q9PT0ndGNwYXJzZScpdGNQcmV2aWV3KCk7CiAgZWxzZSBpZihkLmFjdD09PSd0Y3RtcGwnKWNzdigndG9vbHMtdGVtcGxh',
'dGUuY3N2JyxbWyfYp9mE2LXZhtmBJywn2KfZhNmG2YjYuSAvINin2YTZhdmI2K/ZitmEJywn2LnYr9ivINin2YTZgti32LknLCfYp9mE2LnYr9ivJywn2KfZ',
'hNmF2YjZgti5Jywn2KfZhNit2KfZhNipJywn2KfZhNmF2K3YqtmI2YrYp9iqJywn2YXZhNin2K3YuNin2KonXSxbJ9mF2YHYp9iq2YrYrSDYqNmE2K/Ziics',
'J9i32YLZhSAxIC0g2YXZiNiv2YrZhCBBJywnMTInLCcxJywn2K/ZiNmE2KfYqCAzJywnVXNlZCAmIFdvcmtpbmcnLCfZhdmGIDYg2KXZhNmJIDMyINmF2YTZ',
'hScsJyddLFsn2YXZgdin2KrZititINio2YTYr9mKJywn2LfZgtmFIDIgLSDZhdmI2K/ZitmEIEInLCc5JywnMScsJ9iv2YjZhNin2KggMycsJ1VzZWQgJiBX',
'b3JraW5nJywnJywnJ10sWyfZhdmB2YMnLCfYudin2K/ZiiA2INmF2YTZhScsJzEnLCc1Jywn2LHZgSAyJywnTmV3IC8gVW51c2VkJywnJywnJ11dKQogIGVs',
'c2UgaWYoZC5hY3Q9PT0ndGNnbycpe2lmKCF0Y0ltcD8ubGVuZ3RoKXJldHVybjtiLmRpc2FibGVkPXRydWU7aWYoYXdhaXQgd3JpdGVCdWxrKCd0Y2F0Jyx0',
'Y0ltcCkpe3RjSW1wPW51bGw7JCgnI2RsZycpLmNsb3NlKCk7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg2KfYs9iq2YrYsdin2K8g2KfZhNmC2KfYptmF2KknKX1l',
'bHNlIGIuZGlzYWJsZWQ9ZmFsc2V9CiAgZWxzZSBpZihkLmFjdD09PSd0Y2NzdicpY3N2KCd0b29scy1jYXRhbG9nLmNzdicsW1snQ29kZScsJ0l0ZW0nLCdN',
'b2RlbCcsJ1BpZWNlcycsJ1F0eScsJ0xvY2F0aW9uJywnQ29uZGl0aW9uJywnQ29udGVudHMnLCdOb3RlcycsJ091dCB3aXRoJ10sLi4udGNVbml0cygpLm1h',
'cCh1PT5bdS5ubyx1Lml0ZW0sdS5tb2RlbCx1LnBpZWNlcyx1LnF0eSx1LmxvYyx1LmNvbmQsdS5jb250ZW50cyx1Lm5vdGVzLHRjT3V0KHUpPy53aG98fCcn',
'XSldKQogIGVsc2UgaWYoZC5hY3Q9PT0ndGNscHJpbnQnKWRvUHJpbnQodGNSZXBvcnQoJ2xhYmVscycpKTsKICBlbHNlIGlmKGQuYWN0PT09J3RjY3ByaW50',
'Jylkb1ByaW50KHRjUmVwb3J0KCdjb3VudCcpKTsKICBlbHNlIGlmKGQuYWN0PT09J3RjbHdvcmQnKWRvV29yZCh0Y1JlcG9ydCgnbGFiZWxzJyksJ3Rvb2xz',
'LWxhYmVscy5kb2N4Jyk7CiAgZWxzZSBpZihkLmFjdD09PSd0Y2N3b3JkJylkb1dvcmQodGNSZXBvcnQoJ2NvdW50JyksJ3Rvb2xzLWNvdW50LXNoZWV0LmRv',
'Y3gnKTsKICBlbHNlIGlmKGQudGN2aWV3KXRjVmlldyhkLnRjdmlldyk7CiAgZWxzZSBpZihkLnRjZWRpdCl0Y0VkaXQoZC50Y2VkaXQpOwogIGVsc2UgaWYo',
'ZC50Y2RlbCl7aWYoIWFybShiLCfYqtij2YPZitivINin2YTYrdiw2YEnKSlyZXR1cm47aWYoYXdhaXQgd3JpdGUoJ3RjYXQnLGQudGNkZWwsbnVsbCkpeyQo',
'JyNkbGcnKS5jbG9zZSgpO3JlbmRlcigpfX0KICBlbHNlIGlmKGQudGNwYXNzKXtjb25zdCB1PWV4dHJhLnRjYXQuZmluZCh4PT54LmlkPT09ZC50Y3Bhc3Mp',
'O2lmKHUpe3VpLnRwcmU9e2NvZGU6dS5ubyxuYW1lOnUuaXRlbSsodS5tb2RlbD8nIC0gJyt1Lm1vZGVsOicnKX07JCgnI2RsZycpLmNsb3NlKCk7Z28oJ3Rv',
'b2xzJyl9fQogIGVsc2UgaWYoZC50Y3BuZyl7Y29uc3QgdT1leHRyYS50Y2F0LmZpbmQoeD0+eC5pZD09PWQudGNwbmcpO2lmKHUpcXJDYW52YXModGNQYXko',
'dSksNjAwKS50b0Jsb2IoYmw9PnNhdmUoJ1FSLScrdS5ubysnLnBuZycsYmwpKX0KICBlbHNlIGlmKGQudGNwcm4pe2NvbnN0IHU9ZXh0cmEudGNhdC5maW5k',
'KHg9PnguaWQ9PT1kLnRjcHJuKTtpZih1KWRvUHJpbnQodGNSZXBvcnQoJ2xhYmVscycsW3VdKSl9CiAgZWxzZSBpZihkLmN2aWV3KXZpZXdDdXN0KGQuY3Zp',
'ZXcpOwogIGVsc2UgaWYoZC5jcHJpbnQpe2NvbnN0IGM9ZXh0cmEuY3VzdC5maW5kKHg9PnguaWQ9PT1kLmNwcmludCk7aWYoYylkb1ByaW50KGN1c3RSZXBv',
'cnQoYykpfQogIGVsc2UgaWYoZC5jd29yZCl7Y29uc3QgYz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWQuY3dvcmQpO2lmKGMpZG9Xb3JkKGN1c3RSZXBv',
'cnQoYyksJ2N1c3RvZHktJytjLm5vKycuZG9jeCcpfQogIGVsc2UgaWYoZC5jY29weSljb3B5UmVwb3J0KCk7CiAgZWxzZSBpZihkLmNiYWNrKXtjb25zdFtp',
'ZCxrXT1kLmNiYWNrLnNwbGl0KCd8JyksYz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWlkKTtpZihjKXtiLmRpc2FibGVkPXRydWU7Y29uc3QgbGluZXM9',
'Yy5saW5lcy5tYXAoKGwsaSk9Pmk9PT0raz97Li4ubCxiYWNrOnRvZGF5KCl9OmwpO2lmKGF3YWl0IHdyaXRlKCdjdXN0JyxpZCx7Li4uYyxsaW5lc30pKXty',
'ZW5kZXIoKTt2aWV3Q3VzdChpZCl9fX0KICBlbHNlIGlmKGQuY2RlbCl7aWYoIWFybShiLCfYqtij2YPZitivINit2LDZgSDYp9mE2LPZhtivJykpcmV0dXJu',
'O2NvbnN0IGM9ZXh0cmEuY3VzdC5maW5kKHg9PnguaWQ9PT1kLmNkZWwpO2lmKGMmJmF3YWl0IHdyaXRlKCdjdXN0JyxjLmlkLG51bGwpKXskKCcjZGxnJyku',
'Y2xvc2UoKTtyZW5kZXIoKX19CiAgZWxzZSBpZihkLmFjdD09PSdjb3B5Jyljb3B5UmVwb3J0KCk7CiAgZWxzZSBpZihkLmRlbHllYXIpZGVsUGFzdChkLmRl',
'bHllYXIpOwogIGVsc2UgaWYoZC5hY3Q9PT0nd29yZCcpZG9Xb3JkKCk7CiAgZWxzZSBpZihkLmFjdD09PSd4bHMnKWRvQ3N2KCk7CiAgZWxzZSBpZihkLmFj',
'dD09PSdub2xvZ28nKXtiLmRpc2FibGVkPXRydWU7YXdhaXQgc2F2ZUJyYW5kKHsuLi5icmFuZCxsb2dvOicnfSk7cmVuZGVyKCl9CiAgZWxzZSBpZihkLmFj',
'dD09PSdjc3ZTdG9jaycpY3N2KCdzdG9jay5jc3YnLFtbJ0lEJywnSXRlbSBDb2RlJywnRGVzY3JpcHRpb24nLCdVbml0JywnQUJFU08nLCdBRVNPJywnVG90',
'YWwnLCdTdGF0dXMnXSwuLi5JVEVNUy5tYXAoaT0+W2kuaWQsaS5jb2RlLGkubmFtZSxpLnVuaXQsYXYoaS5pZCwnQUJFU08nKSxhdihpLmlkLCdBRVNPJyks',
'YXYoaS5pZCksc3RhdHVzKGkpXSldKTsKICBlbHNlIGlmKGQuYWN0PT09J2NzdkxvZycpY3N2KCd0cmFuc2FjdGlvbnMuY3N2JyxbWydEYXRlJywnVHlwZScs',
'J0l0ZW0gSUQnLCdJdGVtIENvZGUnLCdXYXJlaG91c2UnLCdRdHknLCdSZWYgTi4nLCdSZWNlaXZlZCBCeScsJ0hhbmRlZCBPdmVyIEJ5JywnQ29uZGl0aW9u',
'JywnU2VyaWFsJywnTG9jYXRpb24nLCdUcmFuc2ZlciBSZWYnLCdSZW1hcmtzJywnRW50ZXJlZCBCeScsJ0VudGVyZWQgQXQnXSwuLi5bLi4uVFgsLi4uaGlz',
'dCwuLi5QQVNUXS5tYXAodD0+W3QuZGF0ZSx0LnR5cGUsdC5pdGVtLEJZW3QuaXRlbV0/LmNvZGUsdC53aCx0LnF0eSx0LnJlZix0LnJlY3YsdC5oYW5kLHQu',
'Y29uZCx0LnNlcmlhbCx0LmxvYyx0LnhyZWYsdC5ub3Rlcyx0LmJ5fHwnJyx0LnRzfHwnJ10pXSk7CiAgZWxzZSBpZihkLmFjdD09PSdjc3ZCYWwnKWNzdkJh',
'bCgpOwogIGVsc2UgaWYoZC5hY3Q9PT0ndG9sb2cnKXskKCcjZGxnJykuY2xvc2UoKTt1aS5oaXN0UT1kLnF8fCcnO3VpLnBhZ2U9MDtnbygnbG9nJyl9CiAg',
'ZWxzZSBpZihkLmFjdD09PSdjc3ZSZXAnKWNzdignY29uc3VtcHRpb24tJyt1aS5tb250aCsnLmNzdicsW1snSXRlbSBJRCcsJ0l0ZW0gQ29kZScsJ0Rlc2Ny',
'aXB0aW9uJywnSXNzdWVkJywnUmV0dXJuZWQnLCdOZXQnLCdZVEQnLCdNb250aGx5IGF2ZycsJ1N0b2NrJywnTW9udGhzIG9mIGNvdmVyJ10sLi4ucmVwb3J0',
'KCkubWFwKHI9PltyLmkuaWQsci5pLmNvZGUsci5pLm5hbWUsci5pc3Msci5yZXQsci5uZXQsci55dGQsK3IuYXZnLnRvRml4ZWQoMiksci5zdCxyLmNvdmVy',
'PT1udWxsPycnOityLmNvdmVyLnRvRml4ZWQoMSldKV0pOwogIGVsc2UgaWYoZC5zaWduKXtjb25zdCB0PWV4dHJhLnR4LmZpbmQoeD0+eC5pZD09PWQuc2ln',
'bik7aWYodCl7Yi5kaXNhYmxlZD10cnVlO2NvbnN0IGxlZ3M9dC54cmVmP2V4dHJhLnR4LmZpbHRlcih4PT54LnhyZWY9PT10LnhyZWYmJnguaXRlbT09PXQu',
'aXRlbSk6W3RdLGlkcz1sZWdzLm1hcCh4PT54LmlkKSxyb2xlPUJCVS51c2VyKCk/LnJvbGU7bGV0IG9rPWZhbHNlOwogICAgaWYocm9sZT09PSdlbGVjdHJp',
'Y2FsJylvaz1hd2FpdCBzaGVldE9wKCdzaWduRWxlY3RyaWNhbCcsW2lkc10pOwogICAgZWxzZSBpZihyb2xlPT09J2tlZXBlcid8fHJvbGU9PT0nYWRtaW4n',
'KXtpZighU3RyaW5nKHQud3NpZykuc3RhcnRzV2l0aCgnWWVzJykpb2s9YXdhaXQgc2hlZXRPcCgnc2lnbldhcmVob3VzZScsW2lkc10pO2Vsc2V7Y29uc3Qg',
'dWlkPXByb21wdCgn2KfYs9mFINmF2LPYqtiu2K/ZhSDZhdiz2KrZhNmFINin2YTZg9mH2LHYqNin2KEnKSxwaW49dWlkP3Byb21wdCgnUElOINmF2LPYqtmE',
'2YUg2KfZhNmD2YfYsdio2KfYoScpOm51bGw7aWYodWlkJiZwaW4pb2s9YXdhaXQgc2hlZXRPcCgnc2lnbkVsZWN0cmljYWxCeVBpbicsW2lkcyx1aWQscGlu',
'XSl9fQogICAgZWxzZSB0b2FzdCgn2LXZhNin2K3Zitiq2YMg2YTYpyDYqtiz2YXYrSDYqNin2YTYqtmI2YLZiti5Jyk7Yi5kaXNhYmxlZD1mYWxzZTtpZihv',
'aylyZWxpc3QoKX19CiAgZWxzZSBpZihkLnZvaWQpe2lmKCFhcm0oYiwn2KrYo9mD2YrYryDYp9mE2KXZhNi62KfYoScpKXJldHVybjtjb25zdCByZWFzb249',
'cHJvbXB0KCfYp9mD2KrYqCDYs9io2Kgg2KfZhNil2YTYutin2KEgKDMg2KPYrdix2YEg2LnZhNmJINin2YTYo9mC2YQpJyk7aWYoIXJlYXNvbnx8cmVhc29u',
'LnRyaW0oKS5sZW5ndGg8Myl7Yi5kaXNhYmxlZD1mYWxzZTtyZXR1cm4gdG9hc3QoJ9iz2KjYqCDYp9mE2KXZhNi62KfYoSDZhdi32YTZiNioJyl9Yi5kaXNh',
'YmxlZD10cnVlO2NvbnN0IG9rPWF3YWl0IHNoZWV0T3AoJ3ZvaWRUeCcsW2Qudm9pZCxyZWFzb24udHJpbSgpXSk7Yi5kaXNhYmxlZD1mYWxzZTtpZihvayly',
'ZWxpc3QoKX0KICBlbHNlIGlmKGQuYmFjayl7Y29uc3QgdD1leHRyYS50b29scy5maW5kKHg9PnguaWQ9PT1kLmJhY2spO2lmKHQpe2IuZGlzYWJsZWQ9dHJ1',
'ZTthd2FpdCB3cml0ZSgndG9vbHMnLHQuaWQsey4uLnQsYmFjazp0b2RheSgpfSk7cmVuZGVyKCl9fQp9KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcign',
'aW5wdXQnLGU9Pntjb25zdCB0PWUudGFyZ2V0OwogIGlmKGNmJiZ0LmNsb3Nlc3QoJyNjdXN0Rm9ybScpJiZ0LmRhdGFzZXQuZil7aWYodC5kYXRhc2V0Lmkh',
'PT11bmRlZmluZWQpY2YubGluZXNbK3QuZGF0YXNldC5pXVt0LmRhdGFzZXQuZl09dC52YWx1ZTtlbHNlIGNmW3QuZGF0YXNldC5mXT10LnZhbHVlfQogIGlm',
'KHQuY2xvc2VzdCgnI3R4Rm9ybSwjdG9vbEZvcm0sI2NvdW50Rm9ybSwjYnJhbmRGb3JtJykpZGlydHk9dHJ1ZTsKICBpZihbJ3EnLCdoaXN0UScsJ2xxJywn',
'dHEnLCdicSddLmluY2x1ZGVzKHQuaWQpKXt1aVt0LmlkXT10LnZhbHVlO3VpLnBhZ2U9MDtyZWxpc3QoKX0KICBpZih0Lm5hbWU9PT0nc2t1JyloaW50KCk7',
'Cn0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLGFzeW5jIGU9Pntjb25zdCB0PWUudGFyZ2V0OwogIGlmKGNmJiZ0LmNsb3Nlc3QoJyNj',
'dXN0Rm9ybScpJiZ0LmRhdGFzZXQuZiYmdC50YWdOYW1lPT09J1NFTEVDVCcpe2lmKHQuZGF0YXNldC5pIT09dW5kZWZpbmVkKWNmLmxpbmVzWyt0LmRhdGFz',
'ZXQuaV1bdC5kYXRhc2V0LmZdPXQudmFsdWU7ZWxzZSBjZlt0LmRhdGFzZXQuZl09dC52YWx1ZX0KICBpZihjZiYmdC5kYXRhc2V0LnBob3RvIT09dW5kZWZp',
'bmVkJiZ0LmZpbGVzWzBdKXt0cnl7Y29uc3QgZD1hd2FpdCBwaG90b1NtYWxsKHQuZmlsZXNbMF0pLGlkPXVpZCgncGgnKTtQSFtpZF09ZDtjb25zdCBsPWNm',
'LmxpbmVzWyt0LmRhdGFzZXQucGhvdG9dO2wucGhvdG89aWQ7bC5pc25ldz10cnVlO2RyYXdDRigpfWNhdGNoKHgpe3RvYXN0KCfYqti52LDYsSDYqtis2YfZ',
'itiyINin2YTYtdmI2LHYqScpfXJldHVybn0KICBpZih0LmNsb3Nlc3QoJyN0eEZvcm0sI3Rvb2xGb3JtLCNjb3VudEZvcm0sI2JyYW5kRm9ybScpKWRpcnR5',
'PXRydWU7CiAgaWYodC5pZD09PSd0Y1NoZWV0U2VsJyl0Y1BpY2tTaGVldCgrdC52YWx1ZSk7CiAgZWxzZSBpZih0LmlkPT09J3RjRmlsZScmJnQuZmlsZXNb',
'MF0pdGNGaWxlKHQuZmlsZXNbMF0pOwogIGVsc2UgaWYodC5pZD09PSdzaG90JyYmdC5maWxlc1swXSlzaG90KHQuZmlsZXNbMF0pOwogIGVsc2UgaWYodC5p',
'ZD09PSdjd2gnKXt1aS5jd2g9dC52YWx1ZTtrZWVwKCk7dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZih0LmlkPT09J3N0YXR1cycpe3VpLnN0YXR1cz10',
'LnZhbHVlO3VpLnBhZ2U9MDtyZWxpc3QoKX0KICBlbHNlIGlmKHQuaWQ9PT0nZmlsdGVyJyl7ZmlsdGVyPXQudmFsdWU7dWkucGFnZT0wO3JlbGlzdCgpfQog',
'IGVsc2UgaWYodC5pZD09PSdtb250aCcmJnQudmFsdWUpe3VpLm1vbnRoPXQudmFsdWU7dWkucGFnZT0wO3QuYmx1cigpO3JlbmRlcigpfQogIGVsc2UgaWYo',
'dC5pZD09PSdyZXBXaCcpe3VpLnJlcFdoPXQudmFsdWU7dWkucGFnZT0wO3QuYmx1cigpO3JlbmRlcigpfQogIGVsc2UgaWYoWydwVHlwZScsJ3BNb250aCcs',
'J3BXaCcsJ3BMb2MnLCdibGluZCcsJ3BQZXJzb24nLCdwQWN0aXZlJ10uaW5jbHVkZXModC5pZCkpe3VpW3QuaWRdPXQudHlwZT09PSdjaGVja2JveCc/dC5j',
'aGVja2VkOnQudmFsdWU7dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZih0LmlkPT09J2xvZ29GaWxlJyYmdC5maWxlc1swXSlsb2FkTG9nbyh0LmZpbGVz',
'WzBdKTsKICBlbHNlIGlmKHQuaWQ9PT0ncGFzdEZpbGUnJiZ0LmZpbGVzWzBdKXtpbXBvcnRQYXN0KHQuZmlsZXNbMF0pO3QudmFsdWU9Jyd9CiAgZWxzZSBp',
'Zih0LmlkPT09J3llYXInKXt1aS55ZWFyPXQudmFsdWU7dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZih0LmRhdGFzZXQ/LnBmKXtpZih0LmRhdGFzZXQu',
'cGY9PT0nYWxsJyl7dWkucGYuYWxsPXQuY2hlY2tlZDt1aS5wYWdlPTA7cmVuZGVyKCl9ZWxzZXtwZlNldCh0LmRhdGFzZXQucGYsdC52YWx1ZSl9fQogIGVs',
'c2UgaWYodC5pZD09PSdtb3JlVHlwZScmJnQudmFsdWUpe3VpLnR4VHlwZT10LnZhbHVlO3QuYmx1cigpO3JlbmRlcigpfQogIGVsc2UgaWYodC5mb3JtPy5p',
'ZD09PSd0eEZvcm0nJiZ0Lm5hbWU9PT0nd2gnKXVpLnR4V2g9dC52YWx1ZTsKfSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMg',
'ZT0+ewogIGUucHJldmVudERlZmF1bHQoKTtjb25zdCBmPWUudGFyZ2V0LHY9T2JqZWN0LmZyb21FbnRyaWVzKG5ldyBGb3JtRGF0YShmKSksYnRuPWYucXVl',
'cnlTZWxlY3RvcignYnV0dG9uOm5vdChbdHlwZT1idXR0b25dKScpOwogIGlmKGJ0bj8uZGlzYWJsZWQpcmV0dXJuOwogIGlmKGYuaWQ9PT0nY3VzdEZvcm0n',
'KXthd2FpdCBzYXZlQ0YoZixidG4pO3JldHVybn0KICBpZihmLmlkPT09J2JyYW5kRm9ybScpe2J0bi5kaXNhYmxlZD10cnVlO2RvY3VtZW50LmFjdGl2ZUVs',
'ZW1lbnQuYmx1cigpO2lmKGF3YWl0IHNhdmVCcmFuZCh7Y29tcGFueTp2LmNvbXBhbnkudHJpbSgpLHRpdGxlOnYudGl0bGUudHJpbSgpLGxvZ286YnJhbmQu',
'bG9nb30pKXtkaXJ0eT1mYWxzZTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYp9mE2K3Zgdi4Jyl9ZWxzZSBidG4uZGlzYWJsZWQ9ZmFsc2U7cmV0dXJufQogIGlm',
'KGYuaWQ9PT0nY29kZUZvcm0nKXtjb25zdCBjPSQoJyNjb2RlJykudmFsdWU7aWYoYylmb3VuZChjKTtyZXR1cm59CiAgaWYoZi5pZD09PSdjb3VudEZvcm0n',
'KXsKICAgIGNvbnN0IGlkPXVpLmN1cix3PXVpLmN3aCxzeXM9YXYoaWQsdyksYWN0PW51bSh2LmFjdHVhbCk7aWYoIXYud2hvKXJldHVybiB0b2FzdCgn2KfY',
'rtiq2LEg2KfZhNmC2KfYptmFINio2KfZhNis2LHYrycpOwogICAgaWYoR1MpYXdhaXQgcmVmcmVzaCgpOwogICAgaWYoYXYoaWQsdykhPT1udW0oZi5kYXRh',
'c2V0LnN5cykpe2RpcnR5PWZhbHNlO3JlbmRlcigpO3JldHVybiB0b2FzdCgn2KfZhNix2LXZitivINin2KrYutmK2LEg2YjYo9mG2Kog2KjYqtis2LHYry4g',
'2LHYp9is2Lkg2KfZhNix2LXZitivINin2YTYrNiv2YrYryDZiNij2LnYryDYp9mE2LnYrycpfQogICAgYnRuLmRpc2FibGVkPXRydWU7dWkud2hvPXYud2hv',
'O2RvY3VtZW50LmFjdGl2ZUVsZW1lbnQuYmx1cigpOwogICAgY29uc3QgYWRqPXt0eXBlOmFjdD5zeXM/J1N0b2NrIEFkanVzdG1lbnQgKCspJzonU3RvY2sg',
'QWRqdXN0bWVudCAoLSknLGl0ZW06aWQsd2g6dyxxdHk6TWF0aC5hYnMoYWN0LXN5cykscmVjdjp2LndobyxoYW5kOnYud2hvLHdzaWc6J1llcyAtINmG2LnZ',
'hScsZXNpZzonWWVzIC0g2YbYudmFJyxub3Rlczon2KzYsdivIFFSJ307CiAgICBpZihhY3QhPT1zeXMmJiEoR1M/YXdhaXQgc2hlZXRPcCgnc2F2ZVR4Jyxb',
'W3suLi5mdWxsKGFkaiksaWQ6dWlkKCd0Jyl9XSx7aXRlbTppZCx3aDp3LHN5c31dKTphd2FpdCBhZGRUeChhZGopKSl7YnRuLmRpc2FibGVkPWZhbHNlO3Jl',
'dHVybn0KICAgIGRpcnR5PWZhbHNlO3VpLmRvbmVbaWQrJ3wnK3ddPXtzeXMsYWN0fTt1aS5jdXI9bnVsbDtrZWVwKCk7cmVuZGVyKCk7dG9hc3QoYWN0PT09',
'c3lzPyfYp9mE2LHYtdmK2K8g2YXYt9in2KjZgic6J9iq2YUg2KrYs9is2YrZhCDYqtiz2YjZitipINin2YTYrNix2K8nKTsKICB9CiAgaWYoZi5pZD09PSd0',
'eEZvcm0nKXsKICAgIGNvbnN0IGk9ZmluZEl0ZW0odi5za3UpLHE9bnVtKHYucXR5KSx0PXVpLnR4VHlwZSx3PXYud2g7CiAgICBpZighaSlyZXR1cm4gdG9h',
'c3QoJ9in2K7YqtixINi12YbZgdmL2Kcg2LXYrdmK2K3Zi9inJyk7aWYocTw9MClyZXR1cm4gdG9hc3QoJ9in2YTZg9mF2YrYqSDZitis2Kgg2KPZhiDYqtiy',
'2YrYryDYudmGINi12YHYsScpOwogICAgaWYoIXYucmVjdnx8IXYuaGFuZClyZXR1cm4gdG9hc3QoJ9in2K7YqtixINin2YTZhdiz2KrZhNmFINmI2KfZhNmF',
'2Y/Ys9mE2ZDZkdmFJyk7CiAgICBjb25zdCBzPVNUW2kuaWQrJ3wnK3ddLGhhdmU9dD09PSdSZWxlYXNlIGZyb20gSW5zcGVjdGlvbic/cy5pbnNwOnQ9PT0n',
'UmV0dXJuIGZyb20gUmVwYWlyJz9zLnJlcDp0PT09J0RhbWFnZWQgRGlzcG9zYWwnP3MuZGFtOihUWVBFU1t0XVsxXTwwfHx0PT09J1RyYW5zZmVyJyk/cy5h',
'djpJbmZpbml0eTsKICAgIGlmKHE+aGF2ZSlyZXR1cm4gdG9hc3QoJ9in2YTZg9mF2YrYqSDYo9mD2KjYsSDZhdmGINin2YTZhdiq2KfYrSAoJytmbXQoaGF2',
'ZSkrJyknKTsKICAgIGJ0bi5kaXNhYmxlZD10cnVlO3VpLndobz12LmhhbmQ7a2VlcCgpO2RvY3VtZW50LmFjdGl2ZUVsZW1lbnQuYmx1cigpOwogICAgY29u',
'c3QgZG9jPXtpdGVtOmkuaWQsd2g6dyxxdHk6cSxkYXRlOnYuZGF0ZSxyZWY6di5yZWYudHJpbSgpLHJlY3Y6di5yZWN2LGhhbmQ6di5oYW5kLGNvbmQ6di5j',
'b25kLHNlcmlhbDp2LnNlcmlhbC50cmltKCksbG9jOnYubG9jLnRyaW0oKSxub3Rlczp2Lm5vdGVzLnRyaW0oKSx3c2lnOnYud3NpZz8nWWVzIC0g2YbYudmF',
'JzonTm8gLSDZhNinJyxlc2lnOnYuZXNpZz8nWWVzIC0g2YbYudmFJzonTm8gLSDZhNinJ307CiAgICBsZXQgb2s7CiAgICBpZih0PT09J1RyYW5zZmVyJyl7',
'Y29uc3QgeHJlZj11aWQoJ1RSLScpLnRvVXBwZXJDYXNlKCk7Y29uc3Qgb3V0PXsuLi5kb2MsdHlwZTonVHJhbnNmZXIgT3V0Jyx4cmVmfSxpbm49ey4uLmRv',
'Yyx0eXBlOidUcmFuc2ZlciBJbicsd2g6V0guZmluZCh4PT54IT09dykseHJlZn07aWYoR1Mpb2s9YXdhaXQgc2hlZXRPcCgnc2F2ZVR4JyxbW3suLi5mdWxs',
'KG91dCksaWQ6dWlkKCd0Jyl9LHsuLi5mdWxsKGlubiksaWQ6dWlkKCd0Jyl9XV0pO2Vsc2V7Y29uc3QgZmlyc3Q9dWlkKCd0Jyk7b2s9YXdhaXQgd3JpdGUo',
'J3R4JyxmaXJzdCxmdWxsKG91dCkpO2lmKG9rJiYhYXdhaXQgYWRkVHgoaW5uKSl7YXdhaXQgd3JpdGUoJ3R4JyxmaXJzdCxudWxsKTtvaz1mYWxzZX19fQog',
'ICAgZWxzZSBvaz1hd2FpdCBhZGRUeCh7Li4uZG9jLHR5cGU6dH0pOwogICAgaWYob2spe2RpcnR5PWZhbHNlO3VpLnR4SXRlbT0nJztyZW5kZXIoKTt0b2Fz',
'dCgn2KrZhSDYqtiz2KzZitmEICcrdG5hbWUodCkpfWVsc2UgYnRuLmRpc2FibGVkPWZhbHNlOwogIH0KICBpZihmLmlkPT09J2l0ZW1Gb3JtJyl7CiAgICBj',
'b25zdCBpZD1mLmRhdGFzZXQuaWQsb2xkPUJZW2lkXTtpZihJVEVNUy5zb21lKHg9PnguaWQhPT1pZCYmeC5jb2RlLnRvTG93ZXJDYXNlKCk9PT12LmNvZGUu',
'dHJpbSgpLnRvTG93ZXJDYXNlKCkpJiYoZi5kYXRhc2V0Lm5ld3x8b2xkLmNvZGUhPT12LmNvZGUudHJpbSgpKSlyZXR1cm4gdG9hc3QoJ9mH2LDYpyDYp9mE',
'2YPZiNivINmF2LPYqtiu2K/ZhSDZhdmGINmC2KjZhCcpOwogICAgY29uc3QgcD17Li4uKG9sZHx8e251OidOJyxvcGVuQTpudW0odi5vcGVuQSksb3BlbkI6',
'bnVtKHYub3BlbkIpfSksaWQsY29kZTp2LmNvZGUudHJpbSgpLG5hbWU6di5uYW1lLnRyaW0oKSx1bml0OnYudW5pdC50cmltKCksbG9jQTp2LmxvY0EudHJp',
'bSgpLGxvY0I6di5sb2NCLnRyaW0oKSxtaW46di5taW49PT0nJz9udWxsOm51bSh2Lm1pbil9OwogICAgYnRuLmRpc2FibGVkPXRydWU7aWYoYXdhaXQgd3Jp',
'dGUoJ3BhcnRzJyxpZCxwKSl7JCgnI2RsZycpLmNsb3NlKCk7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg2KfZhNit2YHYuCcpfWVsc2UgYnRuLmRpc2FibGVkPWZh',
'bHNlOwogIH0KICBpZihmLmlkPT09J3Rvb2xGb3JtJyl7CiAgICBpZighdi53aG8pcmV0dXJuIHRvYXN0KCfYp9iu2KrYsSDYp9mE2YXYs9iq2YTZhScpO2J0',
'bi5kaXNhYmxlZD10cnVlO2RvY3VtZW50LmFjdGl2ZUVsZW1lbnQuYmx1cigpOwogICAgaWYoYXdhaXQgd3JpdGUoJ3Rvb2xzJyx1aWQoJ2MnKSx7Li4udixi',
'YWNrOicnfSkpe2RpcnR5PWZhbHNlO3JlbmRlcigpO3RvYXN0KCfYqtmFINiq2LPYrNmK2YQg2KfZhNi52YfYr9ipJyl9ZWxzZSBidG4uZGlzYWJsZWQ9ZmFs',
'c2U7CiAgfQp9KTsKJCgnI2RsZycpLmFkZEV2ZW50TGlzdGVuZXIoJ2Nsb3NlJywoKT0+eyQoJyNkbGcnKS5jbGFzc05hbWU9Jyc7Y2Y9bnVsbH0pOwpjb21w',
'dXRlKCk7cmVuZGVyKCk7Ym9vdCgpOwp9KSgpOwo8L3NjcmlwdD4KPHNjcmlwdD4KLyogc29sYXIgZmFybSBzY2VuZSAqLwooZnVuY3Rpb24oKXsKICBjb25z',
'dCBlbD1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdkaXYnKTtlbC5pZD0nc2t5JztlbC5zZXRBdHRyaWJ1dGUoJ2FyaWEtaGlkZGVuJywndHJ1ZScpOwogIGxl',
'dCBQPScnOwogIGZvcihsZXQgcj0wO3I8NztyKyspe2NvbnN0IGQ9ci82LHk9NDI4K2QqZCoxNjUsaD01K2QqZCo2Mix3PTE2K2QqZCo5MixnPTMrZCpkKjEw',
'LHgwPS0oKHIqMzcpJU1hdGgucm91bmQodytnKSk7CiAgICBmb3IobGV0IHg9eDA7eDwxMDEwO3grPXcrZylQKz1gPHJlY3QgeD0iJHt4LnRvRml4ZWQoMSl9',
'IiB5PSIke3kudG9GaXhlZCgxKX0iIHdpZHRoPSIke3cudG9GaXhlZCgxKX0iIGhlaWdodD0iJHtoLnRvRml4ZWQoMSl9IiByeD0iMS41Ii8+YDsKICAgIFAr',
'PWA8cmVjdCB4PSIwIiB5PSIkeyh5K2gpLnRvRml4ZWQoMSl9IiB3aWR0aD0iMTAwMCIgaGVpZ2h0PSIkeygxK2QqMykudG9GaXhlZCgxKX0iIGZpbGw9IiMw',
'YjE1MjQiIG9wYWNpdHk9Ii43Ii8+YH0KICBsZXQgU3Q9Jyc7Zm9yKGxldCBpPTA7aTw0NjtpKyspe2NvbnN0IGE9KGkqOTMwMSs0OTI5NyklMjMzMjgwLzIz',
'MzI4MCxiPShpKjc5MTkrMTMpJTIzMzI4MC8yMzMyODA7U3QrPWA8Y2lyY2xlIGNsYXNzPSJ0dyIgY3g9IiR7KGEqMTAwMCkudG9GaXhlZCgwKX0iIGN5PSIk',
'eyhiKjMzMCsxMCkudG9GaXhlZCgwKX0iIHI9IiR7KC44KyhpJTMpKi41KS50b0ZpeGVkKDEpfSIgZmlsbD0iI2ZmZiIgc3R5bGU9ImFuaW1hdGlvbi1kZWxh',
'eTotJHsoaSU3KSouNH1zIi8+YH0KICBlbC5pbm5lckhUTUw9YDxzdmcgdmlld0JveD0iMCAwIDEwMDAgNjAwIiBwcmVzZXJ2ZUFzcGVjdFJhdGlvPSJ4TWlk',
'WU1heCBzbGljZSIgeG1sbnM9Imh0dHA6XC9cL3d3dy53My5vcmcvMjAwMC9zdmciPgo8ZGVmcz48bGluZWFyR3JhZGllbnQgaWQ9InNrTiIgeDE9IjAiIHkx',
'PSIwIiB4Mj0iMCIgeTI9IjEiPjxzdG9wIG9mZnNldD0iMCIgc3RvcC1jb2xvcj0iIzA1MGIxZiIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iIzE1',
'MmE1NSIvPjwvbGluZWFyR3JhZGllbnQ+CjxsaW5lYXJHcmFkaWVudCBpZD0ic2tEIiB4MT0iMCIgeTE9IjAiIHgyPSIwIiB5Mj0iMSI+PHN0b3Agb2Zmc2V0',
'PSIwIiBzdG9wLWNvbG9yPSIjMmY3ZmQ4Ii8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjYmZlM2ZmIi8+PC9saW5lYXJHcmFkaWVudD4KPGxpbmVh',
'ckdyYWRpZW50IGlkPSJza1ciIHgxPSIwIiB5MT0iMCIgeDI9IjAiIHkyPSIxIj48c3RvcCBvZmZzZXQ9Ii4yNSIgc3RvcC1jb2xvcj0iIzNhM2E4NSIgc3Rv',
'cC1vcGFjaXR5PSIwIi8+PHN0b3Agb2Zmc2V0PSIuNyIgc3RvcC1jb2xvcj0iI2U4NzI1YSIgc3RvcC1vcGFjaXR5PSIuODUiLz48c3RvcCBvZmZzZXQ9IjEi',
'IHN0b3AtY29sb3I9IiNmZmMyNTUiLz48L2xpbmVhckdyYWRpZW50Pgo8cmFkaWFsR3JhZGllbnQgaWQ9InN1bkciPjxzdG9wIG9mZnNldD0iMCIgc3RvcC1j',
'b2xvcj0iI2ZmZjZjOCIvPjxzdG9wIG9mZnNldD0iLjI1IiBzdG9wLWNvbG9yPSIjZmZkODRhIiBzdG9wLW9wYWNpdHk9Ii45NSIvPjxzdG9wIG9mZnNldD0i',
'MSIgc3RvcC1jb2xvcj0iI2ZmYjAwMCIgc3RvcC1vcGFjaXR5PSIwIi8+PC9yYWRpYWxHcmFkaWVudD4KPHJhZGlhbEdyYWRpZW50IGlkPSJoZ2wiPjxzdG9w',
'IG9mZnNldD0iMCIgc3RvcC1jb2xvcj0iI2ZmYjM0NyIgc3RvcC1vcGFjaXR5PSIuOSIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iI2ZmN2EzYyIg',
'c3RvcC1vcGFjaXR5PSIwIi8+PC9yYWRpYWxHcmFkaWVudD4KPGxpbmVhckdyYWRpZW50IGlkPSJnciIgeDE9IjAiIHkxPSIwIiB4Mj0iMCIgeTI9IjEiPjxz',
'dG9wIG9mZnNldD0iMCIgc3RvcC1jb2xvcj0iIzJkNGEyYSIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iIzE2MjUxMiIvPjwvbGluZWFyR3JhZGll',
'bnQ+CjxsaW5lYXJHcmFkaWVudCBpZD0icG4iIHgxPSIwIiB5MT0iMCIgeDI9IjEiIHkyPSIxIj48c3RvcCBvZmZzZXQ9IjAiIHN0b3AtY29sb3I9IiMyYTVm',
'YTgiLz48c3RvcCBvZmZzZXQ9IjEiIHN0b3AtY29sb3I9IiMxMTJhNTUiLz48L2xpbmVhckdyYWRpZW50PjxmaWx0ZXIgaWQ9ImJsIj48ZmVHYXVzc2lhbkJs',
'dXIgc3RkRGV2aWF0aW9uPSI5Ii8+PC9maWx0ZXI+PC9kZWZzPgo8cmVjdCB3aWR0aD0iMTAwMCIgaGVpZ2h0PSI2MDAiIGZpbGw9InVybCgjc2tOKSIvPgo8',
'ZyBjbGFzcz0ic3RhcnMiPiR7U3R9PC9nPgo8cmVjdCBjbGFzcz0ibC1kYXkiIHdpZHRoPSIxMDAwIiBoZWlnaHQ9IjYwMCIgZmlsbD0idXJsKCNza0QpIi8+',
'CjxnIGNsYXNzPSJtb29uIj48Y2lyY2xlIHI9IjI2IiBmaWxsPSIjZWVmMmZmIi8+PGNpcmNsZSBjeD0iOSIgY3k9Ii02IiByPSIyMiIgZmlsbD0iI2Q4ZGVm',
'NSIgb3BhY2l0eT0iLjUiLz48L2c+CjxnIGNsYXNzPSJzdW4iPjxjaXJjbGUgcj0iMTIwIiBmaWxsPSJ1cmwoI3N1bkcpIi8+PGNpcmNsZSByPSIzNCIgZmls',
'bD0iI2ZmZjNiMCIvPjxjaXJjbGUgY2xhc3M9InN1bnciIHI9IjM0IiBmaWxsPSIjZmY4YTNkIi8+PC9nPgo8cmVjdCBjbGFzcz0ibC13YXJtIiB3aWR0aD0i',
'MTAwMCIgaGVpZ2h0PSI2MDAiIGZpbGw9InVybCgjc2tXKSIvPgo8ZyBjbGFzcz0iY2xvdWRzIiBmaWxsPSIjZmZmIiBmaWx0ZXI9InVybCgjYmwpIj48ZyBj',
'bGFzcz0iY2wiPjxlbGxpcHNlIGN4PSIyMDAiIGN5PSIxMjAiIHJ4PSI5MCIgcnk9IjIwIi8+PGVsbGlwc2UgY3g9IjI1MCIgY3k9IjEwNiIgcng9IjYwIiBy',
'eT0iMTgiLz48L2c+PGcgY2xhc3M9ImNsIGNsMiI+PGVsbGlwc2UgY3g9IjUwMCIgY3k9IjIwMCIgcng9IjExMCIgcnk9IjIyIi8+PGVsbGlwc2UgY3g9IjQ0',
'MCIgY3k9IjE5MCIgcng9IjYwIiByeT0iMTYiLz48L2c+PGcgY2xhc3M9ImNsIGNsMyI+PGVsbGlwc2UgY3g9IjcwMCIgY3k9IjcwIiByeD0iODAiIHJ5PSIx',
'NiIvPjwvZz48L2c+CjxwYXRoIGQ9Ik0wIDQyMCBMMCAzOTIgUTkwIDM2MiAxODAgMzg2IFQzNjAgMzgwIFQ1NjAgMzkwIFQ3NjAgMzc0IFQxMDAwIDM4OCBM',
'MTAwMCA0MjBaIiBmaWxsPSIjMWMyZjNkIiBvcGFjaXR5PSIuODUiLz4KPGVsbGlwc2UgY2xhc3M9ImhnbG93IiBjeD0iNTAwIiBjeT0iNDIyIiByeD0iNTIw',
'IiByeT0iODAiIGZpbGw9InVybCgjaGdsKSIvPgo8cmVjdCB5PSI0MjAiIHdpZHRoPSIxMDAwIiBoZWlnaHQ9IjE4MCIgZmlsbD0idXJsKCNncikiLz4KPGcg',
'Y2xhc3M9InBhbmVscyIgZmlsbD0idXJsKCNwbikiPiR7UH08L2c+Cjwvc3ZnPmA7CiAgZG9jdW1lbnQuYm9keS5wcmVwZW5kKGVsKTsKICB3aW5kb3cuX19z',
'a3k9ZWw7Cn0pKCk7Cjwvc2NyaXB0Pgo8c2NyaXB0PgovKiA9PT09PSBVSSBjdXN0b21pemF0aW9uIChzZXR0aW5ncyBjb250cm9sIHRoZSB3aG9sZSBpbnRl',
'cmZhY2UpID09PT09ICovCihmdW5jdGlvbigpewpjb25zdCBSPWRvY3VtZW50LmRvY3VtZW50RWxlbWVudCwkPShzLHI9ZG9jdW1lbnQpPT5yLnF1ZXJ5U2Vs',
'ZWN0b3Iocyk7CmNvbnN0IERFRj17bW9kZTonYXV0bycsYWNjOicjZjViODFmJyx3MTonIzJhNzhkNicsdzI6JyNlYjY4MzQnLHJhaWw6JyMxMjFhMmUnLGZv',
'bnQ6MTAwLHJhZGl1czoxNCxkZW5zZTpmYWxzZSxiZzonc2NlbmUnLGJnUHJldjonc2NlbmUnLHZlaWw6MzAsY286ODQsaGlkZVBnOltdLG9yZGVyOltdLGhp',
'ZGVXOltdLHRleHRzOnt9fTsKY29uc3QgV0lERz1bWydrcGknLCfYo9ix2YLYp9mFINin2YTZhdmE2K7YtSDYp9mE2K7Zhdiz2KknXSxbJ3RhbmtzJywn2LXY',
'rdipINin2YTZhdiu2LLZiNmGICjYp9mE2K7Ystin2YbYp9iqKSddLFsnZG9udXQnLCfYrdin2YTYqSDYp9mE2KPYtdmG2KfZgSAo2KfZhNiv2KfYptix2Kkp',
'J10sWydtb250aGx5Jywn2KfZhNit2LHZg9ipINin2YTYtNmH2LHZitipJ10sWyd0b3AnLCfYo9mD2KvYsSDYp9mE2KPYtdmG2KfZgSDYtdix2YHZi9inJ10s',
'Wydjcml0Jywn2KPYtdmG2KfZgSDZhdiz2KrZh9mE2YPYqSDZiNix2LXZitiv2YfYpyDZhtin2YLYtSddLFsncGVuZGluZycsJ9it2LHZg9in2Kog2KrYrdiq',
'2KfYrCDZhdix2KfYrNi52KknXV07CmNvbnN0IFNMT1RTPVtbJ2Rhd24nLCfYtdio2KfYrSAoNSDigJMgOCknXSxbJ2RheScsJ9mG2YfYp9ixICg4IOKAkyA0',
'OjMwKSddLFsnZHVzaycsJ9i62LHZiNioICg0OjMwIOKAkyA3KSddLFsnbmlnaHQnLCfZhNmK2YQgKDcg4oCTIDUpJ11dOwpjb25zdCBlc2M9dj0+U3RyaW5n',
'KHY/PycnKS5yZXBsYWNlKC9bJjw+IiddL2csYz0+KHsnJic6JyZhbXA7JywnPCc6JyZsdDsnLCc+JzonJmd0OycsJyInOicmcXVvdDsnLCInIjonJiMzOTsn',
'fVtjXSkpOwpsZXQgUD1KU09OLnBhcnNlKEpTT04uc3RyaW5naWZ5KERFRikpLHBlbmQ9ZmFsc2UsdGltZXI9MCxlZGl0PWZhbHNlOwpjb25zdCBwaG90b3M9',
'e30sdXJscz17fTsKY29uc3QgY2xlYW49bz0+e2NvbnN0IHA9SlNPTi5wYXJzZShKU09OLnN0cmluZ2lmeShERUYpKTtpZihvJiZ0eXBlb2Ygbz09PSdvYmpl',
'Y3QnKXtmb3IoY29uc3QgayBvZiBPYmplY3Qua2V5cyhERUYpKWlmKG9ba10hPT11bmRlZmluZWQmJnR5cGVvZiBvW2tdPT09dHlwZW9mIERFRltrXSlwW2td',
'PW9ba107CiAgY29uc3QgY29sPS9eI1swLTlhLWZdezZ9JC9pO2Zvcihjb25zdCBrIG9mIFsnYWNjJywndzEnLCd3MicsJ3JhaWwnXSlpZighY29sLnRlc3Qo',
'cFtrXSkpcFtrXT1ERUZba107CiAgcC5mb250PU1hdGgubWF4KDgwLE1hdGgubWluKDEzMCwrcC5mb250fHwxMDApKTtwLnJhZGl1cz1NYXRoLm1heCgwLE1h',
'dGgubWluKDI2LCtwLnJhZGl1c3x8MCkpO3AudmVpbD1NYXRoLm1heCgwLE1hdGgubWluKDcwLCtwLnZlaWx8fDApKTtwLmNvPU1hdGgubWF4KDU1LE1hdGgu',
'bWluKDEwMCwrcC5jb3x8ODQpKTsKICBpZighWydhdXRvJywnbGlnaHQnLCdkYXJrJ10uaW5jbHVkZXMocC5tb2RlKSlwLm1vZGU9J2F1dG8nO2lmKCFbJ3Nj',
'ZW5lJywncGhvdG8nLCdub25lJ10uaW5jbHVkZXMocC5iZykpcC5iZz0nc2NlbmUnO2lmKCFbJ3NjZW5lJywncGhvdG8nXS5pbmNsdWRlcyhwLmJnUHJldikp',
'cC5iZ1ByZXY9J3NjZW5lJzsKICBwLmhpZGVQZz0ocC5oaWRlUGd8fFtdKS5maWx0ZXIoeD0+dHlwZW9mIHg9PT0nc3RyaW5nJyYmeCE9PSdzZXR0aW5ncycp',
'O3Aub3JkZXI9KHAub3JkZXJ8fFtdKS5maWx0ZXIoeD0+dHlwZW9mIHg9PT0nc3RyaW5nJyk7cC5oaWRlVz0ocC5oaWRlV3x8W10pLmZpbHRlcih4PT50eXBl',
'b2YgeD09PSdzdHJpbmcnKTsKICBjb25zdCB0PXt9O2lmKHAudGV4dHMmJnR5cGVvZiBwLnRleHRzPT09J29iamVjdCcpZm9yKGNvbnN0IFtrLHZdIG9mIE9i',
'amVjdC5lbnRyaWVzKHAudGV4dHMpKWlmKHR5cGVvZiB2PT09J3N0cmluZycmJmsmJnYpdFtrLnNsaWNlKDAsMjAwKV09di5zbGljZSgwLDIwMCk7cC50ZXh0',
'cz10fQogIHJldHVybiBwfTsKY29uc3QgbHVtPWg9Pntjb25zdCBuPXBhcnNlSW50KGguc2xpY2UoMSksMTYpLHI9bj4+MTYmMjU1LGc9bj4+OCYyNTUsYj1u',
'JjI1NTtyZXR1cm4oLjIxMjYqcisuNzE1MipnKy4wNzIyKmIpLzI1NX07CmxldCBzdD1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdzdHlsZScpO3N0LmlkPSdi',
'YnAtY3NzJztkb2N1bWVudC5oZWFkLmFwcGVuZENoaWxkKHN0KTsKZnVuY3Rpb24gYXBwbHlDc3MoKXsKICBSLnN0eWxlLnNldFByb3BlcnR5KCctLWFjYycs',
'UC5hY2MpO1Iuc3R5bGUuc2V0UHJvcGVydHkoJy0tYWNjZmcnLGx1bShQLmFjYyk+LjU1PycjMjQxYTAwJzonI2ZmZmZmZicpO1Iuc3R5bGUuc2V0UHJvcGVy',
'dHkoJy0tdzEnLFAudzEpO1Iuc3R5bGUuc2V0UHJvcGVydHkoJy0tdzInLFAudzIpO1Iuc3R5bGUuc2V0UHJvcGVydHkoJy0tcmFpbCcsUC5yYWlsKTsKICBS',
'LnN0eWxlLnNldFByb3BlcnR5KCctLWNvJyxQLmNvKyclJyk7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS12MScsKFAudmVpbCouMykudG9GaXhlZCgwKSsnJScp',
'O1Iuc3R5bGUuc2V0UHJvcGVydHkoJy0tdjInLFAudmVpbCsnJScpOwogIGlmKFAubW9kZT09PSdhdXRvJylSLnJlbW92ZUF0dHJpYnV0ZSgnZGF0YS10aGVt',
'ZScpO2Vsc2UgUi5zZXRBdHRyaWJ1dGUoJ2RhdGEtdGhlbWUnLFAubW9kZSk7CiAgbGV0IGM9Jy5hcHAsZGlhbG9ne3pvb206JysoUC5mb250LzEwMCkrJ30u',
'Y2FyZCwuYnRuLGlucHV0LHNlbGVjdCwucGFwZXIsZGlhbG9ne2JvcmRlci1yYWRpdXM6JytQLnJhZGl1cysncHh9bmF2IGJ1dHRvbntib3JkZXItcmFkaXVz',
'OicrTWF0aC5tYXgoNCxQLnJhZGl1cy00KSsncHh9JzsKICBpZihQLmRlbnNlKWMrPSd0aCx0ZHtwYWRkaW5nOjRweCA4cHh9LmNhcmR7cGFkZGluZzoxMXB4',
'fS5ncmlke2dhcDo5cHg7bWFyZ2luLWJvdHRvbTo5cHh9bWFpbntwYWRkaW5nLXRvcDoxMnB4fSc7CiAgZm9yKGNvbnN0IHcgb2YgUC5oaWRlVyljKz0nW2Rh',
'dGEtdz0iJyt3LnJlcGxhY2UoL1teYS16XS9nLCcnKSsnIl17ZGlzcGxheTpub25lIWltcG9ydGFudH0nOwogIGMrPSdib2R5LmJicC1lZGl0IG5hdiAqOmhv',
'dmVyLGJvZHkuYmJwLWVkaXQgI3ZpZXcgKjpob3ZlcntvdXRsaW5lOjFweCBkYXNoZWQgdmFyKC0tYWNjKTtvdXRsaW5lLW9mZnNldDoxcHg7Y3Vyc29yOnRl',
'eHR9LmJicC1vdntwb3NpdGlvbjpmaXhlZDtpbnNldDowO3otaW5kZXg6OTk5OTg7YmFja2dyb3VuZDojMDAwNztkaXNwbGF5OmdyaWQ7cGxhY2UtaXRlbXM6',
'Y2VudGVyO3BhZGRpbmc6MTZweH0uYmJwLW92IGZvcm17YmFja2dyb3VuZDp2YXIoLS1jYXJkKTtjb2xvcjp2YXIoLS1mZyk7Ym9yZGVyLXJhZGl1czoxNHB4',
'O3BhZGRpbmc6MTZweDt3aWR0aDptaW4oNDIwcHgsMTAwJSk7ZGlzcGxheTpncmlkO2dhcDoxMHB4fS5iYnAtYmFye3Bvc2l0aW9uOmZpeGVkO3RvcDo4cHg7',
'bGVmdDo1MCU7dHJhbnNmb3JtOnRyYW5zbGF0ZVgoLTUwJSk7ei1pbmRleDo5OTk5NztiYWNrZ3JvdW5kOnZhcigtLWFjYyk7Y29sb3I6dmFyKC0tYWNjZmcp',
'O3BhZGRpbmc6OHB4IDE0cHg7Ym9yZGVyLXJhZGl1czoxMnB4O2ZvbnQtd2VpZ2h0OjcwMDtkaXNwbGF5OmZsZXg7Z2FwOjEwcHg7YWxpZ24taXRlbXM6Y2Vu',
'dGVyO2JveC1zaGFkb3c6MCA0cHggMThweCAjMDAwNX0nOwogIGMrPScjcHJlZnMgaDN7bWFyZ2luOjE2cHggMCA2cHg7Zm9udC1zaXplOjE0cHh9I3ByZWZz',
'IC5zd3tkaXNwbGF5OmZsZXg7Z2FwOjEwcHg7ZmxleC13cmFwOndyYXA7YWxpZ24taXRlbXM6ZW5kfSNwcmVmcyBpbnB1dFt0eXBlPWNvbG9yXXtwYWRkaW5n',
'OjJweDtoZWlnaHQ6MzhweDt3aWR0aDo2NHB4fSNwcmVmcyBpbnB1dFt0eXBlPXJhbmdlXXtwYWRkaW5nOjB9I3ByZWZzIC5waDR7ZGlzcGxheTpncmlkO2dy',
'aWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoYXV0by1maWxsLG1pbm1heCgxNTBweCwxZnIpKTtnYXA6MTBweH0jcHJlZnMgLnBoND5kaXZ7YmFja2dyb3Vu',
'ZDp2YXIoLS1zb2Z0KTtib3JkZXItcmFkaXVzOjEwcHg7cGFkZGluZzo4cHg7ZGlzcGxheTpncmlkO2dhcDo2cHh9I3ByZWZzIC5waDQgaW1ne3dpZHRoOjEw',
'MCU7aGVpZ2h0OjgwcHg7b2JqZWN0LWZpdDpjb3Zlcjtib3JkZXItcmFkaXVzOjZweH0jcHJlZnMgLnBoNCAubm97aGVpZ2h0OjgwcHg7ZGlzcGxheTpncmlk',
'O3BsYWNlLWl0ZW1zOmNlbnRlcjtjb2xvcjp2YXIoLS1tdXQpO2JvcmRlcjoxcHggZGFzaGVkIHZhcigtLWxpbmUpO2JvcmRlci1yYWRpdXM6NnB4fSNwcmVm',
'cyAucGdsIGxpe2FsaWduLWl0ZW1zOmNlbnRlcn0jcHJlZnMgLmNoa3tkaXNwbGF5OmZsZXg7Z2FwOjhweDthbGlnbi1pdGVtczpjZW50ZXI7Zm9udC13ZWln',
'aHQ6NjAwO2NvbG9yOnZhcigtLWZnKTtmb250LXNpemU6MTNweH0jcHJlZnMgLmNoayBpbnB1dHt3aWR0aDphdXRvfSc7CiAgc3QudGV4dENvbnRlbnQ9YzsK',
'ICBjb25zdCBoYXNQaD1PYmplY3Qua2V5cyhwaG90b3MpLmxlbmd0aD4wOwogIGRvY3VtZW50LmJvZHkuY2xhc3NMaXN0LnRvZ2dsZSgnc2t5JyxQLmJnIT09',
'J25vbmUnKTtkb2N1bWVudC5ib2R5LmNsYXNzTGlzdC50b2dnbGUoJ2JncGhvdG8nLFAuYmc9PT0ncGhvdG8nJiZoYXNQaCk7CiAgcGlja1Bob3RvKCk7Cn0K',
'LyogLS0tLSB0ZXh0IG92ZXJyaWRlcyAtLS0tICovCmNvbnN0IHNraXA9bj0+e2ZvcihsZXQgZT1uLnBhcmVudEVsZW1lbnQ7ZTtlPWUucGFyZW50RWxlbWVu',
'dCl7Y29uc3QgdD1lLnRhZ05hbWU7aWYodD09PSdTQ1JJUFQnfHx0PT09J1NUWUxFJ3x8dD09PSdURVhUQVJFQSd8fGUuaWQ9PT0nc2t5J3x8ZS5jbGFzc0xp',
'c3Q/LmNvbnRhaW5zKCdiYnAtb3YnKXx8ZS5jbGFzc0xpc3Q/LmNvbnRhaW5zKCdiYnAtYmFyJykpcmV0dXJuIHRydWV9cmV0dXJuIGZhbHNlfTsKZnVuY3Rp',
'b24gb3ZOb2RlKG4pe2lmKG4ubm9kZVR5cGU9PT0zKXtjb25zdCB2PW4ubm9kZVZhbHVlLHQ9di50cmltKCk7aWYodCYmUC50ZXh0c1t0XSE9PXVuZGVmaW5l',
'ZCYmIXNraXAobikpe2NvbnN0IG52PXYucmVwbGFjZSh0LCgpPT5QLnRleHRzW3RdKTtpZihudiE9PXYpbi5ub2RlVmFsdWU9bnZ9cmV0dXJufQogIGlmKG4u',
'bm9kZVR5cGUhPT0xfHxuLnRhZ05hbWU9PT0nU0NSSVBUJ3x8bi50YWdOYW1lPT09J1NUWUxFJ3x8bi50YWdOYW1lPT09J1RFWFRBUkVBJ3x8bi5pZD09PSdz',
'a3knKXJldHVybjtuLmNoaWxkTm9kZXMuZm9yRWFjaChvdk5vZGUpfQpmdW5jdGlvbiBvdkFsbCgpe2lmKE9iamVjdC5rZXlzKFAudGV4dHMpLmxlbmd0aClv',
'dk5vZGUoZG9jdW1lbnQuYm9keSl9Cm5ldyBNdXRhdGlvbk9ic2VydmVyKGw9PntpZighT2JqZWN0LmtleXMoUC50ZXh0cykubGVuZ3RoKXJldHVybjtmb3Io',
'Y29uc3QgbSBvZiBsKXtpZihtLnR5cGU9PT0nY2hhcmFjdGVyRGF0YScpb3ZOb2RlKG0udGFyZ2V0KTtlbHNlIG0uYWRkZWROb2Rlcy5mb3JFYWNoKG92Tm9k',
'ZSl9fSkub2JzZXJ2ZShkb2N1bWVudC5ib2R5LHtjaGlsZExpc3Q6dHJ1ZSxzdWJ0cmVlOnRydWUsY2hhcmFjdGVyRGF0YTp0cnVlfSk7Ci8qIC0tLS0gc3Rv',
'cmFnZSAtLS0tICovCmZ1bmN0aW9uIGxvY2FsKCl7dHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1wcmVmcycsSlNPTi5zdHJpbmdpZnkoUCkpfWNhdGNo',
'KGUpe319CmZ1bmN0aW9uIHNhdmUoKXtsb2NhbCgpO3BlbmQ9dHJ1ZTtjbGVhclRpbWVvdXQodGltZXIpO3RpbWVyPXNldFRpbWVvdXQoYXN5bmMoKT0+e3Ry',
'eXthd2FpdCB3aW5kb3cuQkJIPy5zYXZlQnJhbmQoSlNPTi5zdHJpbmdpZnkoUCkpfWNhdGNoKGUpe31wZW5kPWZhbHNlfSw3MDApfQpmdW5jdGlvbiBsb2Fk',
'KCl7aWYocGVuZClyZXR1cm47bGV0IG89bnVsbDtjb25zdCBzPXdpbmRvdy5fX3ByZWZzO2lmKHMpe3RyeXtvPUpTT04ucGFyc2Uocyl9Y2F0Y2goZSl7fX1l',
'bHNle3RyeXtvPUpTT04ucGFyc2UobG9jYWxTdG9yYWdlLmdldEl0ZW0oJ2JiLXByZWZzJyl8fCdudWxsJyl9Y2F0Y2goZSl7fX0KICBpZighbylyZXR1cm47',
'Y29uc3Qgbj1KU09OLnN0cmluZ2lmeShjbGVhbihvKSk7aWYobj09PUpTT04uc3RyaW5naWZ5KFApKXJldHVybjtQPWNsZWFuKG8pO2xvY2FsKCk7YXBwbHlD',
'c3MoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5ldyBFdmVudCgnYmJwLXNvZnQnKSl9Ci8qIC0tLS0gcGhvdG9zIChwZXIgZGV2aWNlLCBJbmRleGVkREIp',
'IC0tLS0gKi8KY29uc3QgaWRiPSgpPT5uZXcgUHJvbWlzZSgob2ssbm8pPT57dHJ5e2NvbnN0IHI9aW5kZXhlZERCLm9wZW4oJ2JiLWJnJywxKTtyLm9udXBn',
'cmFkZW5lZWRlZD0oKT0+ci5yZXN1bHQuY3JlYXRlT2JqZWN0U3RvcmUoJ3AnKTtyLm9uc3VjY2Vzcz0oKT0+b2soci5yZXN1bHQpO3Iub25lcnJvcj0oKT0+',
'bm8oci5lcnJvcil9Y2F0Y2goZSl7bm8oZSl9fSk7CmNvbnN0IGlkYk9wPWFzeW5jKG0sayx2KT0+e2NvbnN0IGQ9YXdhaXQgaWRiKCk7cmV0dXJuIG5ldyBQ',
'cm9taXNlKChvayxubyk9Pntjb25zdCB0PWQudHJhbnNhY3Rpb24oJ3AnLG09PT0nZ2V0Jz8ncmVhZG9ubHknOidyZWFkd3JpdGUnKSxzPXQub2JqZWN0U3Rv',
'cmUoJ3AnKSxxPW09PT0nZ2V0Jz9zLmdldChrKTptPT09J3B1dCc/cy5wdXQodixrKTpzLmRlbGV0ZShrKTtxLm9uc3VjY2Vzcz0oKT0+b2socS5yZXN1bHQp',
'O3Qub25lcnJvcj0oKT0+bm8odC5lcnJvcil9KX07CmFzeW5jIGZ1bmN0aW9uIGxvYWRQaG90b3MoKXtmb3IoY29uc3QgW2tdIG9mIFNMT1RTKXt0cnl7Y29u',
'c3QgYj1hd2FpdCBpZGJPcCgnZ2V0JyxrKTtpZihiKXtwaG90b3Nba109Yjt1cmxzW2tdPVVSTC5jcmVhdGVPYmplY3RVUkwoYil9fWNhdGNoKGUpe319bW91',
'bnRQaCgpO2FwcGx5Q3NzKCl9CmZ1bmN0aW9uIG1vdW50UGgoKXtjb25zdCBza3k9d2luZG93Ll9fc2t5O2lmKCFza3kpcmV0dXJuO2Zvcihjb25zdCBba10g',
'b2YgU0xPVFMpe2xldCBkPXNreS5xdWVyeVNlbGVjdG9yKCcucGhbZGF0YS1zPSInK2srJyJdJyk7aWYocGhvdG9zW2tdKXtpZighZCl7ZD1kb2N1bWVudC5j',
'cmVhdGVFbGVtZW50KCdkaXYnKTtkLmNsYXNzTmFtZT0ncGgnO2QuZGF0YXNldC5zPWs7c2t5Lmluc2VydEJlZm9yZShkLHNreS5maXJzdENoaWxkLm5leHRT',
'aWJsaW5nKX1kLnN0eWxlLmJhY2tncm91bmRJbWFnZT0ndXJsKCcrdXJsc1trXSsnKSd9ZWxzZSBpZihkKWQucmVtb3ZlKCl9fQpmdW5jdGlvbiBzbG90Tm93',
'KCl7Y29uc3QgdD1uZXcgRGF0ZSgpLGg9dC5nZXRIb3VycygpK3QuZ2V0TWludXRlcygpLzYwO3JldHVybiBoPj01JiZoPDg/J2Rhd24nOmg+PTgmJmg8MTYu',
'NT8nZGF5JzpoPj0xNi41JiZoPDE5PydkdXNrJzonbmlnaHQnfQpjb25zdCBQUkVGPXtkYXduOlsnZGF3bicsJ2RheScsJ2R1c2snLCduaWdodCddLGRheTpb',
'J2RheScsJ2Rhd24nLCdkdXNrJywnbmlnaHQnXSxkdXNrOlsnZHVzaycsJ2RheScsJ2Rhd24nLCduaWdodCddLG5pZ2h0OlsnbmlnaHQnLCdkdXNrJywnZGF3',
'bicsJ2RheSddfTsKZnVuY3Rpb24gcGlja1Bob3RvKCl7Y29uc3Qgc2t5PXdpbmRvdy5fX3NreTtpZighc2t5KXJldHVybjtjb25zdCB1c2U9UFJFRltzbG90',
'Tm93KCldLmZpbmQoaz0+cGhvdG9zW2tdKTtza3kucXVlcnlTZWxlY3RvckFsbCgnLnBoJykuZm9yRWFjaChkPT5kLmNsYXNzTGlzdC50b2dnbGUoJ29uJyxk',
'LmRhdGFzZXQucz09PXVzZSYmUC5iZz09PSdwaG90bycpKX0Kc2V0SW50ZXJ2YWwocGlja1Bob3RvLDYwMDAwKTsKZnVuY3Rpb24gc2hyaW5rKGZpbGUpe3Jl',
'dHVybiBuZXcgUHJvbWlzZSgob2ssbm8pPT57Y29uc3QgdT1VUkwuY3JlYXRlT2JqZWN0VVJMKGZpbGUpLGk9bmV3IEltYWdlKCk7aS5vbmxvYWQ9KCk9Pntj',
'b25zdCBrPU1hdGgubWluKDEsMTkyMC9NYXRoLm1heChpLndpZHRoLGkuaGVpZ2h0KSksYz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMnKTtjLndp',
'ZHRoPU1hdGgucm91bmQoaS53aWR0aCprKTtjLmhlaWdodD1NYXRoLnJvdW5kKGkuaGVpZ2h0KmspO2MuZ2V0Q29udGV4dCgnMmQnKS5kcmF3SW1hZ2UoaSww',
'LDAsYy53aWR0aCxjLmhlaWdodCk7VVJMLnJldm9rZU9iamVjdFVSTCh1KTtjLnRvQmxvYihiPT5iP29rKGIpOm5vKCksJ2ltYWdlL2pwZWcnLC44Mil9O2ku',
'b25lcnJvcj0oKT0+e1VSTC5yZXZva2VPYmplY3RVUkwodSk7bm8oKX07aS5zcmM9dX0pfQovKiAtLS0tIHBhZ2VzIC0tLS0gKi8Kd2luZG93LkJCUD17bG9h',
'ZCwKICBwYWdlcyhhbGwpe2xldCBsPWFsbC5zbGljZSgpO2lmKFAub3JkZXIubGVuZ3RoKWwuc29ydCgoYSxiKT0+e2NvbnN0IHg9UC5vcmRlci5pbmRleE9m',
'KGFbMF0pLHk9UC5vcmRlci5pbmRleE9mKGJbMF0pO3JldHVybih4PDA/OTk6eCktKHk8MD85OTp5KX0pO2w9bC5maWx0ZXIocD0+cFswXT09PSdzZXR0aW5n',
'cyd8fCFQLmhpZGVQZy5pbmNsdWRlcyhwWzBdKSk7cmV0dXJuIHdpbmRvdy5CQlU/QkJVLnBhZ2VzKGwpOmx9LAogIGh0bWwoKXtyZXR1cm4gJzxkaXYgY2xh',
'c3M9ImNhcmQiIGlkPSJwcmVmcyIgc3R5bGU9Im1heC13aWR0aDo4NjBweDttYXJnaW4tYm90dG9tOjE0cHgiPicraW5uZXIoKSsnPC9kaXY+J319Owp3aW5k',
'b3cudG9nZ2xlU2t5PSgpPT57aWYoUC5iZz09PSdub25lJyl7UC5iZz1QLmJnUHJldnx8J3NjZW5lJ31lbHNle1AuYmdQcmV2PVAuYmc7UC5iZz0nbm9uZSd9',
'YXBwbHlDc3MoKTtzYXZlKCk7cmVkcmF3KCl9OwpmdW5jdGlvbiBwYWdlc0FsbCgpe3JldHVybiB3aW5kb3cuQkJIP0JCSC5wYWdlcygpOltdfQpmdW5jdGlv',
'biBpbm5lcigpewogIGNvbnN0IEI9KGEsdix0LGN1cik9PmA8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biAke2N1cj09PXY/J29uJzonJ30iIGRh',
'dGEtcGE9IiR7YX0iIGRhdGEtdj0iJHt2fSI+JHt0fTwvYnV0dG9uPmA7CiAgY29uc3QgY29sPShrLHQpPT5gPGxhYmVsPiR7dH08aW5wdXQgdHlwZT0iY29s',
'b3IiIGRhdGEtcD0iJHtrfSIgdmFsdWU9IiR7UFtrXX0iPjwvbGFiZWw+YDsKICBjb25zdCBybmc9KGssdCxtbixteCx1KT0+YDxsYWJlbD4ke3R9OiA8YiBp',
'ZD0icHYtJHtrfSI+JHtQW2tdfSR7dX08L2I+PGlucHV0IHR5cGU9InJhbmdlIiBkYXRhLXA9IiR7a30iIG1pbj0iJHttbn0iIG1heD0iJHtteH0iIHZhbHVl',
'PSIke1Bba119Ij48L2xhYmVsPmA7CiAgY29uc3QgcGc9cGFnZXNBbGwoKSxvcmQ9cGcuc2xpY2UoKS5zb3J0KChhLGIpPT57Y29uc3QgeD1QLm9yZGVyLmlu',
'ZGV4T2YoYVswXSkseT1QLm9yZGVyLmluZGV4T2YoYlswXSk7cmV0dXJuKHg8MD85OTp4KS0oeTwwPzk5OnkpfSk7CiAgY29uc3QgaGFzUD1PYmplY3Qua2V5',
'cyhwaG90b3MpLmxlbmd0aD4wOwogIHJldHVybiBgPGgyPtiq2K7YtdmK2LUg2KfZhNmI2KfYrNmH2Kk8L2gyPjxwIGNsYXNzPSJtdXQiPtij2Yog2KrYutmK',
'2YrYsSDYqNmK2KrYt9io2YIg2YHZiNix2YvYpyDZiNio2YrYqtit2YHYuCDZhdi5INil2LnYr9in2K/Yp9iq2YMuINin2YTYtdmI2LEg2KjYqtiq2K3Zgdi4',
'INi52YTZiSDYp9mE2KzZh9in2LIg2K/ZhyDYqNizLjwvcD4KPGgzPtin2YTZhdi42YfYsTwvaDM+PGRpdiBjbGFzcz0ic3ciPiR7QignbW9kZScsJ2F1dG8n',
'LCfYqtmE2YLYp9im2YonLFAubW9kZSl9JHtCKCdtb2RlJywnbGlnaHQnLCfZgdin2KrYrScsUC5tb2RlKX0ke0IoJ21vZGUnLCdkYXJrJywn2K/Yp9mD2YYn',
'LFAubW9kZSl9PHNwYW4gc3R5bGU9ImZsZXg6MSI+PC9zcGFuPiR7QignZGVuc2UnLCcwJywn2YXYsdmK2K0nLFAuZGVuc2U/JzEnOicwJyl9JHtCKCdkZW5z',
'ZScsJzEnLCfZhdi22LrZiNi3JyxQLmRlbnNlPycxJzonMCcpfTwvZGl2Pgo8ZGl2IGNsYXNzPSJzdyIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij4ke2NvbCgn',
'YWNjJywn2YTZiNmGINin2YTYqtmF2YrZitiyINmI2KfZhNij2LLYsdin2LEnKX0ke2NvbCgndzEnLCfZhNmI2YYg2KfZhNmF2K7YstmGINin2YTYo9mI2YQn',
'KX0ke2NvbCgndzInLCfZhNmI2YYg2KfZhNmF2K7YstmGINin2YTYqtin2YbZiicpfSR7Y29sKCdyYWlsJywn2YTZiNmGINin2YTZgtin2YrZhdipINin2YTY',
'rNin2YbYqNmK2KknKX08YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS1wYT0iY29sb3JzIj7Yp9mE2KPZhNmI2KfZhiDYp9mE2KPYtdmE',
'2YrYqTwvYnV0dG9uPjwvZGl2Pgo8ZGl2IGNsYXNzPSJmb3JtIiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPiR7cm5nKCdmb250Jywn2K3YrNmFINin2YTYrti3',
'INmI2KfZhNi52YbYp9i12LEnLDgwLDEzMCwnJScpfSR7cm5nKCdyYWRpdXMnLCfYp9iz2KrYr9in2LHYqSDYp9mE2LLZiNin2YrYpycsMCwyNiwncHgnKX08',
'L2Rpdj4KPGgzPtin2YTYrtmE2YHZitipPC9oMz48ZGl2IGNsYXNzPSJzdyI+JHtCKCdiZycsJ3NjZW5lJywn2LHYs9mFINmF2KrYrdix2YMgKNi02YXYsyDY',
'qti02LHZgiDZiNiq2LrYsdioKScsUC5iZyl9JHtCKCdiZycsJ3Bob3RvJywn2LXZiNixINit2YLZitmC2YrYqScsUC5iZyl9JHtCKCdiZycsJ25vbmUnLCfY',
'qNiv2YjZhiDYrtmE2YHZitipJyxQLmJnKX08L2Rpdj4KPGRpdiBjbGFzcz0iZm9ybSIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij4ke3JuZygndmVpbCcsJ9iq',
'2LrYt9mK2Kkg2KfZhNiu2YTZgdmK2KkgKNmE2YTZiNi22YjYrSknLDAsNzAsJyUnKX0ke3JuZygnY28nLCfYudiq2KfZhdipINin2YTZg9ix2YjYqicsNTUs',
'MTAwLCclJyl9PC9kaXY+CjxwIGNsYXNzPSJtdXQiIHN0eWxlPSJtYXJnaW46OHB4IDAgNHB4Ij7YtdmI2LEg2K3ZgtmK2YLZitipINmE2YXYrdi32KrZgzog',
'2KfZhNi12YjYsSDYqNiq2KrYqNiv2YQg2YTZiNit2K/Zh9inINit2LPYqCDYs9in2LnYqSDYp9mE2KzZh9in2LIuINmE2Ygg2LHZgdi52KrZiiDYtdmI2LHY',
'qSDZiNin2K3Yr9ipINio2LMg2YfYqtmB2LbZhCDYq9in2KjYqtipLiAke1AuYmc9PT0ncGhvdG8nJiYhaGFzUD8nPGIgc3R5bGU9ImNvbG9yOnZhcigtLWJh',
'ZCkiPtin2LHZgdi52Yog2LXZiNix2Kkg2YjYp9it2K/YqSDYudmE2Ykg2KfZhNij2YLZhCDYudi02KfZhiDYqti42YfYsS48L2I+JzonJ308L3A+CjxkaXYg',
'Y2xhc3M9InBoNCI+JHtTTE9UUy5tYXAoKFtrLHRdKT0+YDxkaXY+PGI+JHt0fTwvYj4ke3Bob3Rvc1trXT9gPGltZyBzcmM9IiR7dXJsc1trXX0iIGFsdD0i',
'Ij5gOic8ZGl2IGNsYXNzPSJubyI+2YTYpyDYqtmI2KzYryDYtdmI2LHYqTwvZGl2Pid9PGxhYmVsIGNsYXNzPSJidG4iIHN0eWxlPSJ0ZXh0LWFsaWduOmNl',
'bnRlciI+JHtwaG90b3Nba10/J9iq2LrZitmK2LEnOifYsdmB2Lkg2LXZiNix2KknfTxpbnB1dCB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGRhdGEt',
'c2xvdD0iJHtrfSIgaGlkZGVuPjwvbGFiZWw+JHtwaG90b3Nba10/YDxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1wYT0iZGVs',
'cGgiIGRhdGEtdj0iJHtrfSI+2K3YsNmBPC9idXR0b24+YDonJ308L2Rpdj5gKS5qb2luKCcnKX08L2Rpdj4KPGgzPtin2YTZgtin2YrZhdipINin2YTYrNin',
'2YbYqNmK2Kk8L2gzPjx1bCBjbGFzcz0ibGlzdCBwZ2wiPiR7b3JkLm1hcCgoW2ssdF0saSk9PmA8bGk+PGxhYmVsIGNsYXNzPSJjaGsiPjxpbnB1dCB0eXBl',
'PSJjaGVja2JveCIgZGF0YS1wZz0iJHtrfSIgJHtQLmhpZGVQZy5pbmNsdWRlcyhrKT8nJzonY2hlY2tlZCd9ICR7az09PSdzZXR0aW5ncyc/J2Rpc2FibGVk',
'JzonJ30+ICR7dH08L2xhYmVsPjxzcGFuPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLXBhPSJ1cCIgZGF0YS12PSIke2t9IiAke2k/',
'Jyc6J2Rpc2FibGVkJ30+4payPC9idXR0b24+IDxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLXBhPSJkbiIgZGF0YS12PSIke2t9IiAk',
'e2k8b3JkLmxlbmd0aC0xPycnOidkaXNhYmxlZCd9PuKWvDwvYnV0dG9uPjwvc3Bhbj48L2xpPmApLmpvaW4oJycpfTwvdWw+CjxoMz7YudmG2KfYtdixINmE',
'2YjYrdipINin2YTYqtit2YPZhTwvaDM+PGRpdiBjbGFzcz0ic3ciPiR7V0lERy5tYXAoKFtrLHRdKT0+YDxsYWJlbCBjbGFzcz0iY2hrIj48aW5wdXQgdHlw',
'ZT0iY2hlY2tib3giIGRhdGEtdz0iJHtrfSIgJHtQLmhpZGVXLmluY2x1ZGVzKGspPycnOidjaGVja2VkJ30+ICR7dH08L2xhYmVsPmApLmpvaW4oJycpfTwv',
'ZGl2Pgo8aDM+2KrYudiv2YrZhCDYo9mKINmD2YTZhdipINmB2Yog2KfZhNio2LHZhtin2YXYrDwvaDM+PHAgY2xhc3M9Im11dCIgc3R5bGU9Im1hcmdpbjow',
'IDAgNnB4Ij7Yp9i22LrYt9mKICLZiNi22Lkg2KrYudiv2YrZhCDYp9mE2YbYtdmI2LUiINmI2KjYudiv2YrZhiDYp9i22LrYt9mKINi52YTZiSDYo9mKINmD',
'2YTZhdipINij2Ygg2LnZhtmI2KfZhiDYo9mIINiy2LHYp9ixINmI2LrZitmR2LHZitmHLiDYp9mE2KrYutmK2YrYsSDYqNmK2LjZh9ixINmB2Yog2KfZhNi0',
'2KfYtNipINmD2YTZh9inLjwvcD4KPGRpdiBjbGFzcz0ic3ciPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIHByaSIgZGF0YS1wYT0iZWRpdCI+',
'2YjYtti5INiq2LnYr9mK2YQg2KfZhNmG2LXZiNi1PC9idXR0b24+PC9kaXY+Cjx1bCBjbGFzcz0ibGlzdCIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij4ke09i',
'amVjdC5lbnRyaWVzKFAudGV4dHMpLm1hcCgoW2ssdl0pPT5gPGxpPjxzcGFuPjxiZGk+JHtlc2Moayl9PC9iZGk+IOKGkCA8Yj48YmRpPiR7ZXNjKHYpfTwv',
'YmRpPjwvYj48L3NwYW4+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4gYmFkIiBkYXRhLXBhPSJkZWx0eHQiIGRhdGEtdj0iJHtlc2Moayl9Ij7Y',
'p9iz2KrYsdis2KfYuTwvYnV0dG9uPjwvbGk+YCkuam9pbignJyl8fCc8bGkgY2xhc3M9Im11dCI+2YTYpyDYqtmI2KzYryDYqti52K/ZitmE2KfYqiDYudmE',
'2Ykg2KfZhNmG2LXZiNi1PC9saT4nfTwvdWw+CjxkaXYgY2xhc3M9InN3IiBzdHlsZT0ibWFyZ2luLXRvcDoxMnB4Ij48YnV0dG9uIHR5cGU9ImJ1dHRvbiIg',
'Y2xhc3M9ImJ0biBiYWQiIGRhdGEtcGE9InJlc2V0YWxsIj7Ypdi52KfYr9ipINi22KjYtyDZg9mEINin2YTYqtiu2LXZiti1PC9idXR0b24+PC9kaXY+YH0K',
'ZnVuY3Rpb24gcmVkcmF3KCl7Y29uc3QgZT1kb2N1bWVudC5nZXRFbGVtZW50QnlJZCgncHJlZnMnKTtpZihlKWUuaW5uZXJIVE1MPWlubmVyKCl9CmZ1bmN0',
'aW9uIGNoYW5nZWRTdHJ1Y3QoKXthcHBseUNzcygpO3NhdmUoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5ldyBFdmVudCgnYmJwJykpfQpkb2N1bWVudC5h',
'ZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZT0+e2NvbnN0IHQ9ZS50YXJnZXQ7aWYoIXQuY2xvc2VzdD8uKCcjcHJlZnMnKXx8IXQuZGF0YXNldC5wKXJldHVy',
'bjtjb25zdCBrPXQuZGF0YXNldC5wO1Bba109dC50eXBlPT09J3JhbmdlJz8rdC52YWx1ZTp0LnZhbHVlO2NvbnN0IG89ZG9jdW1lbnQuZ2V0RWxlbWVudEJ5',
'SWQoJ3B2LScrayk7aWYobylvLnRleHRDb250ZW50PVBba10rKGs9PT0nZm9udCc/JyUnOms9PT0ncmFkaXVzJz8ncHgnOiclJyk7YXBwbHlDc3MoKTtzYXZl',
'KCl9KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxhc3luYyBlPT57Y29uc3QgdD1lLnRhcmdldDtpZighdC5jbG9zZXN0Py4oJyNwcmVm',
'cycpKXJldHVybjsKICBpZih0LmRhdGFzZXQucGcpe2NvbnN0IGs9dC5kYXRhc2V0LnBnO1AuaGlkZVBnPVAuaGlkZVBnLmZpbHRlcih4PT54IT09ayk7aWYo',
'IXQuY2hlY2tlZClQLmhpZGVQZy5wdXNoKGspO2NoYW5nZWRTdHJ1Y3QoKTtyZXR1cm59CiAgaWYodC5kYXRhc2V0Lncpe2NvbnN0IGs9dC5kYXRhc2V0Lnc7',
'UC5oaWRlVz1QLmhpZGVXLmZpbHRlcih4PT54IT09ayk7aWYoIXQuY2hlY2tlZClQLmhpZGVXLnB1c2goayk7YXBwbHlDc3MoKTtzYXZlKCk7cmV0dXJufQog',
'IGlmKHQuZGF0YXNldC5zbG90JiZ0LmZpbGVzWzBdKXtjb25zdCBrPXQuZGF0YXNldC5zbG90O3RyeXtjb25zdCBiPWF3YWl0IHNocmluayh0LmZpbGVzWzBd',
'KTthd2FpdCBpZGJPcCgncHV0JyxrLGIpO3Bob3Rvc1trXT1iO2lmKHVybHNba10pVVJMLnJldm9rZU9iamVjdFVSTCh1cmxzW2tdKTt1cmxzW2tdPVVSTC5j',
'cmVhdGVPYmplY3RVUkwoYik7bW91bnRQaCgpO2lmKFAuYmchPT0ncGhvdG8nKXtQLmJnPSdwaG90byc7c2F2ZSgpfWFwcGx5Q3NzKCk7cmVkcmF3KCl9Y2F0',
'Y2goeCl7d2luZG93LkJCSD8udG9hc3QoJ9iq2LnYsNixINit2YHYuCDYp9mE2LXZiNix2KnYjCDYrNix2ZHYqNmKINi12YjYsdipINiq2KfZhtmK2KknKX19',
'fSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxhc3luYyBlPT57CiAgaWYoZWRpdCYmIWUudGFyZ2V0LmNsb3Nlc3QoJy5iYnAtb3YsLmJi',
'cC1iYXInKSl7ZS5wcmV2ZW50RGVmYXVsdCgpO2Uuc3RvcFByb3BhZ2F0aW9uKCk7ZS5zdG9wSW1tZWRpYXRlUHJvcGFnYXRpb24oKTtyZXR1cm4gZWRpdEF0',
'KGUuY2xpZW50WCxlLmNsaWVudFkpfQogIGNvbnN0IGI9ZS50YXJnZXQuY2xvc2VzdD8uKCcjcHJlZnMgW2RhdGEtcGFdJyk7aWYoIWIpcmV0dXJuO2NvbnN0',
'IGE9Yi5kYXRhc2V0LnBhLHY9Yi5kYXRhc2V0LnY7CiAgaWYoYT09PSdtb2RlJyl7UC5tb2RlPXY7YXBwbHlDc3MoKTtzYXZlKCk7cmVkcmF3KCl9CiAgZWxz',
'ZSBpZihhPT09J2RlbnNlJyl7UC5kZW5zZT12PT09JzEnO2FwcGx5Q3NzKCk7c2F2ZSgpO3JlZHJhdygpfQogIGVsc2UgaWYoYT09PSdiZycpe1AuYmc9djtp',
'Zih2IT09J25vbmUnKVAuYmdQcmV2PXY7YXBwbHlDc3MoKTtzYXZlKCk7cmVkcmF3KCl9CiAgZWxzZSBpZihhPT09J2NvbG9ycycpe09iamVjdC5hc3NpZ24o',
'UCx7YWNjOkRFRi5hY2MsdzE6REVGLncxLHcyOkRFRi53MixyYWlsOkRFRi5yYWlsfSk7YXBwbHlDc3MoKTtzYXZlKCk7cmVkcmF3KCl9CiAgZWxzZSBpZihh',
'PT09J2RlbHBoJyl7dHJ5e2F3YWl0IGlkYk9wKCdkZWwnLHYpfWNhdGNoKHgpe31kZWxldGUgcGhvdG9zW3ZdO2lmKHVybHNbdl0pe1VSTC5yZXZva2VPYmpl',
'Y3RVUkwodXJsc1t2XSk7ZGVsZXRlIHVybHNbdl19bW91bnRQaCgpO2FwcGx5Q3NzKCk7cmVkcmF3KCl9CiAgZWxzZSBpZihhPT09J3VwJ3x8YT09PSdkbicp',
'e2NvbnN0IGlkcz1wYWdlc0FsbCgpLm1hcChwPT5wWzBdKS5zb3J0KCh4LHkpPT57Y29uc3QgaT1QLm9yZGVyLmluZGV4T2YoeCksaj1QLm9yZGVyLmluZGV4',
'T2YoeSk7cmV0dXJuKGk8MD85OTppKS0oajwwPzk5OmopfSksaT1pZHMuaW5kZXhPZih2KSxqPWE9PT0ndXAnP2ktMTppKzE7aWYoaj49MCYmajxpZHMubGVu',
'Z3RoKXtbaWRzW2ldLGlkc1tqXV09W2lkc1tqXSxpZHNbaV1dO1Aub3JkZXI9aWRzO2NoYW5nZWRTdHJ1Y3QoKX19CiAgZWxzZSBpZihhPT09J2VkaXQnKXtz',
'ZXRFZGl0KHRydWUpfQogIGVsc2UgaWYoYT09PSdkZWx0eHQnKXtkZWxldGUgUC50ZXh0c1t2XTtzYXZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcg',
'RXZlbnQoJ2JicCcpKX0KICBlbHNlIGlmKGE9PT0ncmVzZXRhbGwnKXtpZighYi5kYXRhc2V0LmFybWVkKXtiLmRhdGFzZXQuYXJtZWQ9MTtiLnRleHRDb250',
'ZW50PSfYp9i22LrYt9mKINiq2KfZhtmKINmE2YTYqtij2YPZitivJztyZXR1cm59Y29uc3QgYmc9UC5iZztQPWNsZWFuKG51bGwpO2FwcGx5Q3NzKCk7c2F2',
'ZSgpO2RvY3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAnKSl9Cn0sdHJ1ZSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2JicCcsKCk9',
'PnNldFRpbWVvdXQoKCk9PntvdkFsbCgpO3JlZHJhdygpfSwwKSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2JicC1zb2Z0JywoKT0+c2V0VGltZW91',
'dCgoKT0+e292QWxsKCk7cmVkcmF3KCl9LDApKTsKLyogLS0tLSBjbGljay10by1lZGl0IHRleHQgLS0tLSAqLwpmdW5jdGlvbiBzZXRFZGl0KG9uKXtlZGl0',
'PW9uO2RvY3VtZW50LmJvZHkuY2xhc3NMaXN0LnRvZ2dsZSgnYmJwLWVkaXQnLG9uKTtkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcuYmJwLWJhcicpPy5yZW1v',
'dmUoKTsKICBpZihvbil7Y29uc3QgZD1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdkaXYnKTtkLmNsYXNzTmFtZT0nYmJwLWJhcic7ZC5pbm5lckhUTUw9Jzxz',
'cGFuPtmI2LbYuSDYp9mE2KrYudiv2YrZhDog2KfYtti62LfZiiDYudmE2Ykg2KPZiiDZhti1INmE2KrYutmK2YrYsdmHPC9zcGFuPjxidXR0b24gY2xhc3M9',
'ImJ0biIgdHlwZT0iYnV0dG9uIj7YpdmG2YfYp9ihPC9idXR0b24+JztkLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpLm9uY2xpY2s9ZT0+e2Uuc3RvcFByb3Bh',
'Z2F0aW9uKCk7c2V0RWRpdChmYWxzZSk7cmVkcmF3KCl9O2RvY3VtZW50LmJvZHkuYXBwZW5kQ2hpbGQoZCl9fQpmdW5jdGlvbiB0ZXh0QXQoeCx5KXtsZXQg',
'bj1udWxsLG89MDtpZihkb2N1bWVudC5jYXJldFBvc2l0aW9uRnJvbVBvaW50KXtjb25zdCBwPWRvY3VtZW50LmNhcmV0UG9zaXRpb25Gcm9tUG9pbnQoeCx5',
'KTtpZihwKXtuPXAub2Zmc2V0Tm9kZTtvPXAub2Zmc2V0fX1lbHNlIGlmKGRvY3VtZW50LmNhcmV0UmFuZ2VGcm9tUG9pbnQpe2NvbnN0IHI9ZG9jdW1lbnQu',
'Y2FyZXRSYW5nZUZyb21Qb2ludCh4LHkpO2lmKHIpe249ci5zdGFydENvbnRhaW5lcjtvPXIuc3RhcnRPZmZzZXR9fQogIGlmKG4mJm4ubm9kZVR5cGU9PT0z',
'JiZuLm5vZGVWYWx1ZS50cmltKCkpe2NvbnN0IHI9ZG9jdW1lbnQuY3JlYXRlUmFuZ2UoKTtyLnNlbGVjdE5vZGVDb250ZW50cyhuKTtjb25zdCBycz1bLi4u',
'ci5nZXRDbGllbnRSZWN0cygpXTtpZihycy5zb21lKHE9Png+PXEubGVmdC00JiZ4PD1xLnJpZ2h0KzQmJnk+PXEudG9wLTQmJnk8PXEuYm90dG9tKzQpKXJl',
'dHVybiBufQogIGxldCBlbD1kb2N1bWVudC5lbGVtZW50RnJvbVBvaW50KHgseSk7Zm9yKGxldCBrPTA7ZWwmJms8NCYmZWwhPT1kb2N1bWVudC5ib2R5O2sr',
'KyxlbD1lbC5wYXJlbnRFbGVtZW50KXtjb25zdCB3PWRvY3VtZW50LmNyZWF0ZVRyZWVXYWxrZXIoZWwsTm9kZUZpbHRlci5TSE9XX1RFWFQpO2xldCBtO3do',
'aWxlKG09dy5uZXh0Tm9kZSgpKWlmKG0ubm9kZVZhbHVlLnRyaW0oKSYmIXNraXAobSkpcmV0dXJuIG19cmV0dXJuIG51bGx9CmZ1bmN0aW9uIGVkaXRBdCh4',
'LHkpe2NvbnN0IG49dGV4dEF0KHgseSk7aWYoIW58fHNraXAobikpcmV0dXJuIHdpbmRvdy5CQkg/LnRvYXN0KCfZhdmB2YrYtCDZhti1INmH2YbYpycpO2Nv',
'bnN0IGN1cj1uLm5vZGVWYWx1ZS50cmltKCk7CiAgaWYoL15bXGRccy4sOiUvK1wt4oCTwrcoKV0rJC8udGVzdChjdXIpKXJldHVybiB3aW5kb3cuQkJIPy50',
'b2FzdCgn2KfZhNij2LHZgtin2YUg2KzYp9mK2Kkg2YXZhiDYp9mE2KjZitin2YbYp9iqINmI2YXYtCDYqNiq2KrYutmK2LEg2YXZhiDZh9mG2KcnKTsKICBj',
'b25zdCBvcmlnPU9iamVjdC5rZXlzKFAudGV4dHMpLmZpbmQoaz0+UC50ZXh0c1trXT09PWN1cil8fGN1cjsKICBjb25zdCBvPWRvY3VtZW50LmNyZWF0ZUVs',
'ZW1lbnQoJ2RpdicpO28uY2xhc3NOYW1lPSdiYnAtb3YnO28uaW5uZXJIVE1MPSc8Zm9ybT48Yj7Yqti52K/ZitmEINin2YTZhti1PC9iPjxzcGFuIGNsYXNz',
'PSJtdXQiPtin2YTYo9i12YTZijogPGJkaT48L2JkaT48L3NwYW4+PGlucHV0IG5hbWU9InYiIG1heGxlbmd0aD0iMjAwIiByZXF1aXJlZD48ZGl2IGNsYXNz',
'PSJyb3ciPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtit2YHYuDwvYnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWM9IjEi',
'Ptil2YTYutin2KE8L2J1dHRvbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBiYWQiIGRhdGEtcj0iMSI+2KfYs9iq2LHYrNin2Lkg2KfZhNij',
'2LXZhNmKPC9idXR0b24+PC9kaXY+PC9mb3JtPic7CiAgby5xdWVyeVNlbGVjdG9yKCdiZGknKS50ZXh0Q29udGVudD1vcmlnO2NvbnN0IGY9by5xdWVyeVNl',
'bGVjdG9yKCdmb3JtJyk7Zi52LnZhbHVlPWN1cjtkb2N1bWVudC5ib2R5LmFwcGVuZENoaWxkKG8pO2Yudi5mb2N1cygpO2Yudi5zZWxlY3QoKTsKICBvLmFk',
'ZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldj0+e2V2LnN0b3BQcm9wYWdhdGlvbigpO2lmKGV2LnRhcmdldD09PW98fGV2LnRhcmdldC5kYXRhc2V0LmMpby5y',
'ZW1vdmUoKTtlbHNlIGlmKGV2LnRhcmdldC5kYXRhc2V0LnIpe2RlbGV0ZSBQLnRleHRzW29yaWddO28ucmVtb3ZlKCk7c2F2ZSgpO2RvY3VtZW50LmRpc3Bh',
'dGNoRXZlbnQobmV3IEV2ZW50KCdiYnAnKSl9fSk7CiAgZi5vbnN1Ym1pdD1ldj0+e2V2LnByZXZlbnREZWZhdWx0KCk7Y29uc3Qgdj1mLnYudmFsdWUudHJp',
'bSgpO2lmKHYmJnYhPT1vcmlnKVAudGV4dHNbb3JpZ109djtlbHNlIGRlbGV0ZSBQLnRleHRzW29yaWddO28ucmVtb3ZlKCk7c2F2ZSgpO2RvY3VtZW50LmRp',
'c3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAnKSl9fQovKiAtLS0tIGluaXQgLS0tLSAqLwp0cnl7UD1jbGVhbihKU09OLnBhcnNlKGxvY2FsU3RvcmFnZS5n',
'ZXRJdGVtKCdiYi1wcmVmcycpfHwnbnVsbCcpKX1jYXRjaChlKXt9CmFwcGx5Q3NzKCk7bG9hZFBob3RvcygpO2xvYWQoKTtzZXRUaW1lb3V0KG92QWxsLDAp',
'Owp9KSgpOwo8L3NjcmlwdD4KPHNjcmlwdD4KLyogPT09PT0gc2VydmVyLWJhY2tlZCB1c2Vycywgcm9sZXMgYW5kIGxvZ2luID09PT09ICovCihmdW5jdGlv',
'bigpewpjb25zdCAkPShzLHI9ZG9jdW1lbnQpPT5yLnF1ZXJ5U2VsZWN0b3Iocyk7CmNvbnN0IGVzYz12PT5TdHJpbmcodj8/JycpLnJlcGxhY2UoL1smPD4i',
'J10vZyxjPT4oeycmJzonJmFtcDsnLCc8JzonJmx0OycsJz4nOicmZ3Q7JywnIic6JyZxdW90OycsIiciOicmIzM5Oyd9W2NdKSk7CmNvbnN0IFJPTEU9e2Fk',
'bWluOifZhdiv2YrYsScsa2VlcGVyOifYo9mF2YrZhiDZhdiu2LLZhicsZWxlY3RyaWNhbDon2YXYs9iq2YTZhSDZg9mH2LHYqNin2KEnLHZpZXdlcjon2YXY',
'tNin2YfYr9ipINmB2YLYtyd9Owpjb25zdCBWSUVXX1BHPVsnZGFzaCcsJ2l0ZW1zJywnc3RvY2snLCdiYWwnLCdsb2cnLCdyZXAnLCd0Y2F0JywnbGFiZWxz',
'JywncHJpbnQnXTsKbGV0IG1lPXdpbmRvdy5XUEFwaS51c2VyKCksZ2F0ZUVsPW51bGwsc3RhcnRlZD1mYWxzZTsKZnVuY3Rpb24gb3ZlcmxheShodG1sKXtp',
'ZighZ2F0ZUVsKXtnYXRlRWw9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnZGl2Jyk7Z2F0ZUVsLmNsYXNzTmFtZT0nYmJ1LWdhdGUnO2RvY3VtZW50LmJvZHku',
'YXBwZW5kQ2hpbGQoZ2F0ZUVsKX1nYXRlRWwuaW5uZXJIVE1MPSc8ZGl2IGNsYXNzPSJiYnUtYm94Ij4nK2h0bWwrJzwvZGl2Pic7cmV0dXJuIGdhdGVFbH0K',
'ZnVuY3Rpb24gc2hvd0NvbmZpZyhlcnJvcil7CiAgY29uc3QgZWw9b3ZlcmxheSgnPGgyIHN0eWxlPSJtYXJnaW46MCI+2LHYqNi3IFdhcmVob3VzZSBQcm8g',
'2KjYp9mE2LTZitiqPC9oMj48cCBjbGFzcz0ibXV0Ij7Yo9iv2K7ZhCDYsdin2KjYtyBHb29nbGUgQXBwcyBTY3JpcHQg2KfZhNmF2YbYtNmI2LEg2YPZgCBX',
'ZWIgQXBwINmI2YrZhtiq2YfZiiDYqNmAIDxiZGk+L2V4ZWM8L2JkaT4uINmE2Kcg2YrZiNis2K8g2YXZgdiq2KfYrSDZhdi02KrYsdmDLjwvcD48Zm9ybSBp',
'ZD0id3BDb25maWciPjxsYWJlbD7Ysdin2KjYtyBXZWIgQXBwPGlucHV0IG5hbWU9InVybCIgdHlwZT0idXJsIiByZXF1aXJlZCBwbGFjZWhvbGRlcj0iaHR0',
'cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mvcy8uLi4vZXhlYyIgdmFsdWU9IicrZXNjKFdQQXBpLnVybCgpKSsnIiBzdHlsZT0iZGlyZWN0aW9uOmx0',
'ciI+PC9sYWJlbD48ZGl2IGlkPSJ3cEVyciIgc3R5bGU9ImNvbG9yOnZhcigtLWJhZCk7bWluLWhlaWdodDoxLjRlbSI+Jytlc2MoZXJyb3J8fCcnKSsnPC9k',
'aXY+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4INmI2KfZhNiq2K3ZgtmCPC9idXR0b24+PC9mb3JtPicpOwogIGVsLnF1ZXJ5U2VsZWN0b3IoJyN3',
'cENvbmZpZycpLm9uc3VibWl0PWFzeW5jIGU9PntlLnByZXZlbnREZWZhdWx0KCk7Y29uc3QgdXJsPWUudGFyZ2V0LnVybC52YWx1ZS50cmltKCksZXJyPWVs',
'LnF1ZXJ5U2VsZWN0b3IoJyN3cEVycicpO2lmKCEvXmh0dHBzOlwvXC9zY3JpcHRcLmdvb2dsZVwuY29tXC9tYWNyb3NcL3NcL1teL10rXC9leGVjJC8udGVz',
'dCh1cmwpKXtlcnIudGV4dENvbnRlbnQ9J9in2YTYsdin2KjYtyDYutmK2LEg2LXYrdmK2K0uINin2LPYqtiu2K/ZhSDYsdin2KjYtyBXZWIgQXBwINin2YTZ',
'hdmG2KrZh9mKINio2YAgL2V4ZWMnO3JldHVybn1XUEFwaS5jb25maWd1cmUodXJsKTtlcnIudGV4dENvbnRlbnQ9J9is2KfYsdmKINin2YTYqtit2YLZgiDZ',
'hdmGINin2YTYp9iq2LXYp9mE4oCmJzthd2FpdCBzdGFydCh0cnVlKX07Cn0KZnVuY3Rpb24gc2hvd1NldHVwKGRhdGEpewogIGNvbnN0IGVsPW92ZXJsYXko',
'JzxoMiBzdHlsZT0ibWFyZ2luOjAiPtil2LnYr9in2K8g2KfZhNmF2K/ZitixINin2YTYo9mI2YQg2YXYt9mE2YjYqDwvaDI+PHA+2YTZhSDZitiq2YUg2KXZ',
'hti02KfYoSDYrdiz2KfYqCDYp9mE2YXYr9mK2LEg2KfZhNix2KbZitiz2Yog2KjYudivLiDZhdmGIEdvb2dsZSBTaGVldCDYp9mB2KrYrSDZgtin2KbZhdip',
'IDxiPldhcmVob3VzZSBQcm88L2I+INir2YUg2KfYrtiq2LEgPGI+2KXZhti02KfYoSDYp9mE2YXYr9mK2LEg2KfZhNij2YjZhCAo2YXYsdipINmI2KfYrdiv',
'2KkpPC9iPi4g2KjYudivINil2YbYtNin2KEg2KfZhNit2LPYp9ioINin2LHYrNi5INmH2YbYpyDZiNiz2KzZkdmEINin2YTYr9iu2YjZhC48L3A+PHAgY2xh',
'c3M9Im11dCI+2YTZiCDYp9mE2YLYp9im2YXYqSDYutmK2LEg2LjYp9mH2LHYqdiMINij2LnYryDYqtit2YXZitmEINmF2YTZgSBHb29nbGUgU2hlZXQg2KPZ',
'iCDYp9mB2KrYrSDZhdit2LHYsSBBcHBzIFNjcmlwdCDZiNi02LrZkdmEINil2KzYsdin2KEg2KfZhNil2LnYr9in2K8g2KfZhNmF2K7Ytdi1INmF2YYg2YLY',
'p9im2YXYqSDYp9mE2KjYsdmG2KfZhdisLjwvcD48ZGl2IGNsYXNzPSJyb3ciPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGlkPSJ3cFJldHJ5Ij7Ypdi52KfY',
'r9ipINin2YTYqtit2YLZgjwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgaWQ9IndwVXJsIj7Yqti62YrZitixINix2KfYqNi3INin2YTYsdio2Lc8L2J1',
'dHRvbj48L2Rpdj4nKTsKICBlbC5xdWVyeVNlbGVjdG9yKCcjd3BSZXRyeScpLm9uY2xpY2s9KCk9PnN0YXJ0KHRydWUpO2VsLnF1ZXJ5U2VsZWN0b3IoJyN3',
'cFVybCcpLm9uY2xpY2s9KCk9PnNob3dDb25maWcoJycpOwp9CmZ1bmN0aW9uIHNob3dMb2dpbihlcnJvcil7CiAgY29uc3QgZWw9b3ZlcmxheSgnPGgyIHN0',
'eWxlPSJtYXJnaW46MCI+2KrYs9is2YrZhCDYp9mE2K/YrtmI2YQ8L2gyPjxwIGNsYXNzPSJtdXQiPtin2LPYqtiu2K/ZhSDYp9iz2YUg2KfZhNmF2LPYqtiu',
'2K/ZhSDZiNin2YTYsdmC2YUg2KfZhNiz2LHZiiDYp9mE2LDZiiDYo9mG2LTYo9mHINmF2K/ZitixINin2YTZhti42KfZhS48L3A+PGZvcm0gaWQ9IndwTG9n',
'aW4iIGNsYXNzPSJmb3JtIj48bGFiZWw+2KfYs9mFINin2YTZhdiz2KrYrtiv2YU8aW5wdXQgbmFtZT0idWlkIiBhdXRvY29tcGxldGU9InVzZXJuYW1lIiBy',
'ZXF1aXJlZCBtYXhsZW5ndGg9IjMwIiBzdHlsZT0iZGlyZWN0aW9uOmx0ciI+PC9sYWJlbD48bGFiZWw+2KfZhNix2YLZhSDYp9mE2LPYsdmKPGlucHV0IG5h',
'bWU9InBpbiIgdHlwZT0icGFzc3dvcmQiIGlucHV0bW9kZT0ibnVtZXJpYyIgYXV0b2NvbXBsZXRlPSJjdXJyZW50LXBhc3N3b3JkIiByZXF1aXJlZCBtaW5s',
'ZW5ndGg9IjYiIG1heGxlbmd0aD0iMTIiPjwvbGFiZWw+PGxhYmVsIGNsYXNzPSJjaGsiIHN0eWxlPSJkaXNwbGF5OmZsZXg7Z2FwOjhweDthbGlnbi1pdGVt',
'czpjZW50ZXIiPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgbmFtZT0icmVtZW1iZXIiIHN0eWxlPSJ3aWR0aDphdXRvIj4g2KrYsNmD2LHZhtmKINi52YTZiSDZ',
'h9iw2Kcg2KfZhNis2YfYp9iyPC9sYWJlbD48ZGl2IGlkPSJ3cEVyciIgc3R5bGU9ImNvbG9yOnZhcigtLWJhZCk7Zm9udC13ZWlnaHQ6NzAwO21pbi1oZWln',
'aHQ6MS40ZW0iPicrZXNjKGVycm9yfHwnJykrJzwvZGl2PjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtiv2K7ZiNmEPC9idXR0b24+PGJ1dHRvbiB0eXBlPSJi',
'dXR0b24iIGNsYXNzPSJidG4iIGlkPSJ3cENoYW5nZVVybCI+2KrYutmK2YrYsSDYsdin2KjYtyDYp9mE2LHYqNi3PC9idXR0b24+PC9mb3JtPicpOwogIGNv',
'bnN0IGZvcm09ZWwucXVlcnlTZWxlY3RvcignI3dwTG9naW4nKTtmb3JtLnVpZC5mb2N1cygpO2Zvcm0ub25zdWJtaXQ9YXN5bmMgZT0+e2UucHJldmVudERl',
'ZmF1bHQoKTtjb25zdCBlcnI9ZWwucXVlcnlTZWxlY3RvcignI3dwRXJyJyksYnRuPWZvcm0ucXVlcnlTZWxlY3RvcignYnV0dG9uW3R5cGU9InN1Ym1pdCJd',
'LGJ1dHRvbjpub3QoW3R5cGVdKScpO2Vyci50ZXh0Q29udGVudD0nJztidG4uZGlzYWJsZWQ9dHJ1ZTt0cnl7Y29uc3QgcmVzdWx0PWF3YWl0IFdQQXBpLmxv',
'Z2luKGZvcm0udWlkLnZhbHVlLnRyaW0oKSxmb3JtLnBpbi52YWx1ZSxmb3JtLnJlbWVtYmVyLmNoZWNrZWQpO21lPXJlc3VsdC51c2VyO2F3YWl0IFdQQXBp',
'LmNhbGwoJ2dldERhdGEnLFtdKTtnYXRlRWw/LnJlbW92ZSgpO2dhdGVFbD1udWxsO1dQQXBpLnJlc29sdmUoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5l',
'dyBFdmVudCgnYmJwLWxvZ2luJykpfWNhdGNoKHgpe2Vyci50ZXh0Q29udGVudD1TdHJpbmcoeD8ubWVzc2FnZXx8eCk7YnRuLmRpc2FibGVkPWZhbHNlfX07',
'CiAgZWwucXVlcnlTZWxlY3RvcignI3dwQ2hhbmdlVXJsJykub25jbGljaz0oKT0+c2hvd0NvbmZpZygnJyk7Cn0KYXN5bmMgZnVuY3Rpb24gc3RhcnQocmV0',
'cnkpewogIGlmKHN0YXJ0ZWQmJiFyZXRyeSlyZXR1cm47c3RhcnRlZD10cnVlOwogIGlmKCFXUEFwaS51cmwoKSl7c2hvd0NvbmZpZygnJyk7cmV0dXJufQog',
'IHRyeXsKICAgIGNvbnN0IGluZm89YXdhaXQgV1BBcGkuYm9vdHN0cmFwKCk7CiAgICBpZihpbmZvLm5lZWRzU2V0dXApe3Nob3dTZXR1cChpbmZvKTtyZXR1',
'cm59CiAgICBpZihXUEFwaS5hdXRoZW50aWNhdGVkKCkpewogICAgICB0cnl7YXdhaXQgV1BBcGkuY2FsbCgnZ2V0RGF0YScsW10pO21lPVdQQXBpLnVzZXIo',
'KTtnYXRlRWw/LnJlbW92ZSgpO2dhdGVFbD1udWxsO1dQQXBpLnJlc29sdmUoKTtyZXR1cm59CiAgICAgIGNhdGNoKGUpe1dQQXBpLmNsZWFyQXV0aCgpfQog',
'ICAgfQogICAgc2hvd0xvZ2luKCcnKTsKICB9Y2F0Y2goZSl7c2hvd0NvbmZpZyhlPy5tZXNzYWdlfHwn2KrYudiw2LEg2KfZhNin2KrYtdin2YQnKX0KfQpm',
'dW5jdGlvbiByZWZyZXNoVXNlcnMoKXsKICBjb25zdCBsaXN0PSQoJyN3cFVzZXJMaXN0Jyk7aWYoIWxpc3R8fCFtZXx8bWUucm9sZSE9PSdhZG1pbicpcmV0',
'dXJuOwogIFdQQXBpLmNhbGwoJ2xpc3RVc2VycycsW10pLnRoZW4odXNlcnM9PnsKICAgIGNvbnN0IHRhcmdldD0kKCcjd3BVc2VyTGlzdCcpO2lmKCF0YXJn',
'ZXQpcmV0dXJuOwogICAgdGFyZ2V0LmlubmVySFRNTD0odXNlcnN8fFtdKS5tYXAodT0+JzxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVu',
'dDpzcGFjZS1iZXR3ZWVuO2JvcmRlci1ib3R0b206MXB4IHNvbGlkIHZhcigtLWxpbmUpO3BhZGRpbmc6OHB4IDAiPjxkaXY+PGI+Jytlc2ModS5uYW1lKSsn',
'PC9iPjxkaXYgY2xhc3M9Im11dCI+Jytlc2ModS51aWQpKycgwrcgJytlc2MoUk9MRVt1LnJvbGVdfHx1LnJvbGUpKycgwrcgJysodS5hY3RpdmU/J9mG2LTY',
'tyc6J9mF2YjZgtmI2YEnKSsodS5yZWN2TmFtZT8nIMK3ICcrZXNjKHUucmVjdk5hbWUpOicnKSsnPC9kaXY+PC9kaXY+PGRpdiBjbGFzcz0icm93Ij48YnV0',
'dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS13cC1yZXNldD0iJytlc2ModS51aWQpKyciPtiq2LrZitmK2LEgUElOPC9idXR0b24+PGJ1dHRv',
'biB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtd3AtYWN0aXZlPSInK2VzYyh1LnVpZCkrJyIgZGF0YS1hY3RpdmU9IicrKHUuYWN0aXZlPycwJzon',
'MScpKyciPicrKHUuYWN0aXZlPyfYpdmK2YLYp9mBJzon2KrZgdi52YrZhCcpKyc8L2J1dHRvbj48L2Rpdj48L2Rpdj4nKS5qb2luKCcnKXx8JzxwIGNsYXNz',
'PSJtdXQiPtmE2Kcg2YrZiNis2K8g2YXYs9iq2K7Yr9mF2YjZhi48L3A+JzsKICB9KS5jYXRjaChlPT57Y29uc3QgdGFyZ2V0PSQoJyN3cFVzZXJMaXN0Jyk7',
'aWYodGFyZ2V0KXRhcmdldC50ZXh0Q29udGVudD0n2KrYudiw2LEg2KrYrdmF2YrZhCDYp9mE2YXYs9iq2K7Yr9mF2YrZhjogJytlLm1lc3NhZ2V9KTsKfQpj',
'b25zdCBCPXsKICBsb2FkKCl7bWU9V1BBcGkudXNlcigpfHxtZX0sCiAgY2FuKGEpe2NvbnN0IHI9KG1lfHxXUEFwaS51c2VyKCkpPy5yb2xlO2lmKGE9PT0n',
'YWRtaW4nKXJldHVybiByPT09J2FkbWluJztyZXR1cm4gcj09PSdhZG1pbid8fHI9PT0na2VlcGVyJ30sCiAgcGFnZShrKXtjb25zdCByPShtZXx8V1BBcGku',
'dXNlcigpKT8ucm9sZTtpZihyPT09J2FkbWluJylyZXR1cm4gdHJ1ZTtpZihyPT09J2tlZXBlcicpcmV0dXJuIGshPT0nc2V0dGluZ3MnO3JldHVybiBWSUVX',
'X1BHLmluY2x1ZGVzKGspfSwKICBwYWdlcyhsKXtyZXR1cm4gbC5maWx0ZXIocD0+Qi5wYWdlKHBbMF0pKX0sCiAgdXNlcigpe3JldHVybiBtZXx8V1BBcGku',
'dXNlcigpfSwKICBzZWxmUGluKCl7cmV0dXJuIGZhbHNlfSwKICBuYXZIdG1sKCl7Y29uc3QgdT1CLnVzZXIoKTtyZXR1cm4gdT8nPGJ1dHRvbiBkYXRhLW1l',
'PSIxIj48c3ZnIHZpZXdCb3g9IjAgMCAyNCAyNCI+PGNpcmNsZSBjeD0iMTIiIGN5PSI4IiByPSI0Ii8+PHBhdGggZD0iTTQgMjFjMC00IDQtNiA4LTZzOCAy',
'IDggNiIvPjwvc3ZnPicrZXNjKHUubmFtZSkrJyDCtyAnK2VzYyhST0xFW3Uucm9sZV18fHUucm9sZSkrJzwvYnV0dG9uPic6Jyd9LAogIGh0bWwoKXtpZigh',
'Qi5jYW4oJ2FkbWluJykpcmV0dXJuICcnO3NldFRpbWVvdXQocmVmcmVzaFVzZXJzLDApO3JldHVybiAnPGRpdiBjbGFzcz0iY2FyZCIgaWQ9IndwVXNlcnMi',
'IHN0eWxlPSJtYXgtd2lkdGg6ODYwcHg7bWFyZ2luLWJvdHRvbToxNHB4Ij48aDI+2KfZhNmF2LPYqtiu2K/ZhdmI2YYg2YjYp9mE2LXZhNin2K3Zitin2Ko8',
'L2gyPjxwIGNsYXNzPSJtdXQiPtil2YbYtNin2KEg2KfZhNit2LPYp9io2KfYqiDZiNil2YrZgtin2YHZh9inINmI2KXYudin2K/YqSDYqti52YrZitmGIFBJ',
'Ti4g2YXYs9iq2YTZhSDYp9mE2YPZh9ix2KjYp9ihINmK2K3Yqtin2Kwg2KfYs9mFINin2LPYqtmE2KfZhSDZhdi32KfYqNmC2YvYpyDZhNmE2KfYs9mFINin',
'2YTZhdiz2KzZhCDZgdmKINin2YTYrdix2YPYqS48L3A+PGZvcm0gaWQ9IndwVXNlckZvcm0iIGNsYXNzPSJmb3JtIj48bGFiZWw+2KfYs9mFINin2YTZhdiz',
'2KrYrtiv2YU8aW5wdXQgbmFtZT0idWlkIiByZXF1aXJlZCBtaW5sZW5ndGg9IjMiIG1heGxlbmd0aD0iMzAiIHBhdHRlcm49IltBLVphLXowLTkuXy1dKyIg',
'c3R5bGU9ImRpcmVjdGlvbjpsdHIiPjwvbGFiZWw+PGxhYmVsPtin2YTYp9iz2YUg2KfZhNi42KfZh9ixPGlucHV0IG5hbWU9Im5hbWUiIHJlcXVpcmVkIG1h',
'eGxlbmd0aD0iNjAiPjwvbGFiZWw+PGxhYmVsPtin2YTYtdmE2KfYrdmK2Kk8c2VsZWN0IG5hbWU9InJvbGUiPjxvcHRpb24gdmFsdWU9ImtlZXBlciI+2KPZ',
'hdmK2YYg2YXYrtiy2YY8L29wdGlvbj48b3B0aW9uIHZhbHVlPSJlbGVjdHJpY2FsIj7Zhdiz2KrZhNmFINmD2YfYsdio2KfYoTwvb3B0aW9uPjxvcHRpb24g',
'dmFsdWU9InZpZXdlciI+2YXYtNin2YfYr9ipINmB2YLYtzwvb3B0aW9uPjxvcHRpb24gdmFsdWU9ImFkbWluIj7Zhdiv2YrYsTwvb3B0aW9uPjwvc2VsZWN0',
'PjwvbGFiZWw+PGxhYmVsPtin2LPZhSDYp9mE2KfYs9iq2YTYp9mFICjZhNmE2YPZh9ix2KjYp9ihKTxpbnB1dCBuYW1lPSJyZWN2TmFtZSIgbWF4bGVuZ3Ro',
'PSI4MCI+PC9sYWJlbD48bGFiZWw+UElOINmF2YYgNiDYpdmE2YkgMTIg2LHZgtmF2YvYpzxpbnB1dCBuYW1lPSJwaW4iIHR5cGU9InBhc3N3b3JkIiBpbnB1',
'dG1vZGU9Im51bWVyaWMiIG1pbmxlbmd0aD0iNiIgbWF4bGVuZ3RoPSIxMiIgcGxhY2Vob2xkZXI9ItmF2LfZhNmI2Kgg2YTZhNmF2LPYqtiu2K/ZhSDYp9mE',
'2KzYr9mK2K8g2YHZgti3Ij48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtit2YHYuCDYp9mE2YXYs9iq2K7Yr9mFPC9idXR0b24+PC9mb3JtPjxk',
'aXYgaWQ9IndwVXNlckVyciIgY2xhc3M9Im11dCI+PC9kaXY+PGRpdiBpZD0id3BVc2VyTGlzdCIgc3R5bGU9Im1hcmdpbi10b3A6MTJweCI+2KzYp9ix2Yog',
'2KrYrdmF2YrZhCDYp9mE2YXYs9iq2K7Yr9mF2YrZhuKApjwvZGl2PjwvZGl2Pid9LAogIG1lKCl7CiAgICBjb25zdCB1PUIudXNlcigpO2lmKCF1KXJldHVy',
'bjsKICAgIGNvbnN0IG9sZD1wcm9tcHQoJ9ij2K/YrtmEIFBJTiDYp9mE2K3Yp9mE2Yog2YTYqti62YrZitix2YcnKTtpZihvbGQ9PT1udWxsKXJldHVybjsK',
'ICAgIGNvbnN0IG5leHQ9cHJvbXB0KCfYo9iv2K7ZhCBQSU4g2KfZhNis2K/ZitivICg2INil2YTZiSAxMiDYsdmC2YXZi9inKScpO2lmKG5leHQ9PT1udWxs',
'KXJldHVybjsKICAgIFdQQXBpLmNhbGwoJ2NoYW5nZU93blBpbicsW29sZCxuZXh0XSkudGhlbigoKT0+e2FsZXJ0KCfYqtmFINiq2LrZitmK2LEgUElOLiDY',
's9is2ZHZhCDYp9mE2K/YrtmI2YQg2YXYsdipINij2K7YsdmJLicpO1dQQXBpLmNsZWFyQXV0aCgpO2xvY2F0aW9uLnJlbG9hZCgpfSkuY2F0Y2goZT0+YWxl',
'cnQoZS5tZXNzYWdlKSk7CiAgfQp9Owp3aW5kb3cuQkJVPUI7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZT0+ewogIGlmKGUu',
'dGFyZ2V0LmlkIT09J3dwVXNlckZvcm0nKXJldHVybjtlLnByZXZlbnREZWZhdWx0KCk7CiAgY29uc3QgZm9ybT1lLnRhcmdldCx2PU9iamVjdC5mcm9tRW50',
'cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpLG1zZz0kKCcjd3BVc2VyRXJyJyk7CiAgbXNnLnRleHRDb250ZW50PSfYrNin2LHZiiDYp9mE2K3Zgdi44oCmJzsK',
'ICB0cnl7YXdhaXQgV1BBcGkuY2FsbCgnc2F2ZVVzZXInLFt7dWlkOnYudWlkLnRyaW0oKSxuYW1lOnYubmFtZS50cmltKCkscm9sZTp2LnJvbGUscmVjdk5h',
'bWU6di5yZWN2TmFtZS50cmltKCkscGluOnYucGlufV0pO21zZy50ZXh0Q29udGVudD0n2KrZhSDYrdmB2Lgg2KfZhNmF2LPYqtiu2K/ZhSc7Zm9ybS5yZXNl',
'dCgpO3JlZnJlc2hVc2VycygpfQogIGNhdGNoKHgpe21zZy50ZXh0Q29udGVudD14Py5tZXNzYWdlfHwn2KrYudiw2LEg2K3Zgdi4INin2YTZhdiz2KrYrtiv',
'2YUnfQp9KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jIGU9PnsKICBjb25zdCBhPWUudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLXdw',
'LWFjdGl2ZV0nKTtpZihhKXthLmRpc2FibGVkPXRydWU7dHJ5e2F3YWl0IFdQQXBpLmNhbGwoJ3NldFVzZXJBY3RpdmUnLFthLmRhdGFzZXQud3BBY3RpdmUs',
'YS5kYXRhc2V0LmFjdGl2ZT09PScxJ10pO3JlZnJlc2hVc2VycygpfWNhdGNoKHgpe2FsZXJ0KHgubWVzc2FnZSk7YS5kaXNhYmxlZD1mYWxzZX1yZXR1cm59',
'CiAgY29uc3Qgcj1lLnRhcmdldC5jbG9zZXN0KCdbZGF0YS13cC1yZXNldF0nKTtpZihyKXtjb25zdCBwaW49cHJvbXB0KCdQSU4g2KfZhNis2K/ZitivICg2',
'INil2YTZiSAxMiDYsdmC2YXZi9inKScpO2lmKHBpbj09PW51bGwpcmV0dXJuO3RyeXthd2FpdCBXUEFwaS5jYWxsKCdyZXNldFVzZXJQaW4nLFtyLmRhdGFz',
'ZXQud3BSZXNldCxwaW5dKTthbGVydCgn2KrZhSDYqti62YrZitixIFBJTiDZiNil2KjYt9in2YQg2KfZhNis2YTYs9in2Kog2KfZhNmC2K/ZitmF2KknKTty',
'ZWZyZXNoVXNlcnMoKX1jYXRjaCh4KXthbGVydCh4Lm1lc3NhZ2UpfXJldHVybn0KfSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ0RPTUNvbnRlbnRM',
'b2FkZWQnLCgpPT5zdGFydChmYWxzZSkse29uY2U6dHJ1ZX0pOwppZihkb2N1bWVudC5yZWFkeVN0YXRlIT09J2xvYWRpbmcnKXN0YXJ0KGZhbHNlKTsKfSko',
'KTsKCjwvc2NyaXB0Pgo8L2JvZHk+CjwvaHRtbD4K'
];
