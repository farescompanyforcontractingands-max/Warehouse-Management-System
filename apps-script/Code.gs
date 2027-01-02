// مخازن بنبان v15 (تحصين الخادم): كل الصلاحيات والتحقق من الخادم
// Transactions معادلات بتنسخ من App_Transactions، فالكتابة دايما في App_Transactions
// ملاحظة: كل الدوال اللي اسمها بشرطة سفلية (_) مش قابلة للاستدعاء من المتصفح. المدخل الوحيد: api() و login() و bootstrap()
var TX = 'Transactions', APP = 'App_Transactions', TX_FIRST = 7, APP_FIRST = 2, ROWS = 2000, ID_COL = 17; // Q
var F = ['date','type','item','wh','qty','ref','wsig','esig','recv','hand','cond','serial','loc','xref','notes']; // A..O
// أعمدة إضافية في App_Transactions (بعد Entered_By/Entered_At): توقيعات موثّقة + ربط الإلغاء
// R في نسخة الشيت الحالية هو Audit_Flag؛ نحافظ عليه ونضع بيانات النظام من S إلى AA.
var C_WBY = 21, C_WAT = 22, C_WMT = 23, C_EBY = 24, C_EAT = 25, C_EMT = 26, C_VOID = 27; // U..AA
var LAST_COL = 27;
var BB_SPLIT_ = true; // @split-only  (يُحذف تلقائياً من Code_single.gs)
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
  // القراءة لا تغيّر بنية الشيت. توسعة App_Transactions تتم فقط داخل locked_.
  return s;
}
function ensureAppCapacity_() {
  var s = ss_().getSheetByName(APP);
  if (!s) throw new Error('التاب غير موجود: ' + APP);
  if (s.getMaxRows() < ROWS + APP_FIRST - 1) s.insertRowsAfter(s.getMaxRows(), ROWS + APP_FIRST - 1 - s.getMaxRows());
  if (s.getMaxColumns() < LAST_COL) s.insertColumnsAfter(s.getMaxColumns(), LAST_COL - s.getMaxColumns());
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
  // App_Audit append-only: ScriptLock يحمي صف الإضافة وحده بدل انتظار DocumentLock الخاص بحركات المخزن.
  var outer = LOCK_DEPTH_ === 0, lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var s = textSheet_(AUD, ['ts', 'fn', 'target', 'action', 'before', 'after', 'by_uid', 'by_name', 'role', 'reason']);
    var cut = function (v) { return typeof v === 'string' ? v.slice(0, 20000) : JSON.stringify(v === undefined ? null : v).slice(0, 20000); };
    var row = Math.max(1, s.getLastRow()) + 1;
    s.getRange(row, 1, 1, 10).setNumberFormat('@').setValues([[now_(), fn, safe_(str_(target)), action, safe_(cut(before)), safe_(cut(after)),
      safe_(ctx ? ctx.uid : ''), safe_(ctx ? ctx.name : ''), ctx ? ctx.role : '', safe_(str_(reason).slice(0, 300))]]);
    if (outer) SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
}

// ===== المستخدمين والجلسات (من الخادم فقط؛ الأرقام السرية ما بتخرجش من Script Properties) =====
var ROLES_ = ['viewer', 'keeper', 'electrical', 'admin'];
var SESSION_TTL_ = 21600, LOCK_MAX_ = 5, LOCK_SECS_ = 600;
// عدد دورات PBKDF2. كل دورة استدعاء Utilities منفصل في Apps Script، فالأعداد الكبيرة (مئات الآلاف) ممكن تتخطى الحد الزمني
// وتوقف الدخول نهائيًا. القيمة الافتراضية صغيرة ومحفوظة مع كل مستخدم (iter) فتقدري ترفعيها بعد قياس benchmarkPinHash.
// الحماية الأساسية: قفل المحاولات + إن الهاشات خاصة بالمحررين في Script Properties.
var PIN_ITER_ = (typeof BB_TEST_MODE_ !== 'undefined' && BB_TEST_MODE_) ? 1500 : 10000;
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
  // Apps Script Byte[] overload: computeHmacSignature(algorithm, valueBytes, keyBytes).
  // Do not mix the byte[] overload with the String/Charset overload.
  var salt = hexBytes_(saltHex); salt.push(0, 0, 0, 1);
  var key = utf8Bytes_(String(pin)).map(function (b) { return b > 127 ? b - 256 : b; });
  var u = Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, salt, key), t = u.slice();
  for (var i = 1; i < iterations; i++) {
    u = Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, u, key);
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
function failKey_(uid) { return 'BB_FAIL_' + sha_(String(uid || '').slice(0, 256)); }
// عدّاد المحاولات محفوظ في ScriptProperties (مش CacheService) حتى لا يختفي عند إخلاء الكاش.
// القفل قصير ولا يُحتفظ به أثناء PBKDF2.
function attemptCount_(uid, mode) {
  var lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    var p = props_(), k = failKey_(uid), raw = p.getProperty(k), state = null, now = Date.now();
    try { state = raw ? JSON.parse(raw) : null; } catch (e) { state = null; }
    if (!state || !isFinite(Number(state.until)) || Number(state.until) <= now) state = { n: 0, until: now + LOCK_SECS_ * 1000 };
    var n = Math.max(0, Number(state.n) || 0);
    if (mode === 'fail') {
      n++;
      state = { n: n, until: now + LOCK_SECS_ * 1000 };
      p.setProperty(k, JSON.stringify(state));
    } else if (mode === 'success') {
      p.deleteProperty(k);
      n = 0;
    } else if (n === 0 && raw) {
      p.deleteProperty(k);
    }
    return n;
  } finally { lock.releaseLock(); }
}
function lockedOut_(uid) { return attemptCount_(uid, 'check') >= LOCK_MAX_; }
// معرّفات غير موجودة: عدّاد ذري قصير في CacheService بدل Script Properties لمنع ملء التخزين.
function ghostKey_(uid) { return 'BB_GF_' + sha_(String(uid || '').slice(0, 256)); }
function ghostAttempt_(uid, mode) {
  var lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    var cache = CacheService.getScriptCache(), key = ghostKey_(uid);
    var n = Math.max(0, Number(cache.get(key)) || 0);
    if (mode === 'fail') {
      n++;
      cache.put(key, String(n), LOCK_SECS_);
    }
    return n;
  } finally { lock.releaseLock(); }
}
function ghostCount_(uid) { return ghostAttempt_(uid, 'check'); }
function ghostFail_(uid) { return ghostAttempt_(uid, 'fail'); }
function noteFail_(uid) { return attemptCount_(uid, 'fail'); }
function sameCredential_(a, b) {
  return !!a && !!b && a.uid === b.uid && a.scheme === b.scheme && a.salt === b.salt &&
    a.h === b.h && Number(a.iter || 0) === Number(b.iter || 0) &&
    Number(a.authVersion || 1) === Number(b.authVersion || 1) && a.active !== false && b.active !== false;
}
// يتحقق من PIN خارج DocumentLock؛ ثم يستخدم قفلًا قصيرًا لإعادة التحقق من أن الحساب لم يتغير.
function checkCred_(uid, pin) {
  uid = String(uid || '').toLowerCase();
  var u = /^[a-z0-9._-]{3,30}$/.test(uid) ? getUser_(uid) : null;
  if (u ? lockedOut_(uid) : ghostAttempt_(uid, 'fail') >= LOCK_MAX_) throw new Error('LOCKED: المحاولات كتير. جرّبي بعد 10 دقائق');
  var ok = !!u && u.active !== false && verifyPin_(u, pin);
  if (!ok) {
    if (u && noteFail_(uid) >= LOCK_MAX_) throw new Error('LOCKED: المحاولات كتير. جرّبي بعد 10 دقائق');
    throw new Error('اسم المستخدم أو الرقم السري غلط');
  }
  var upgraded = u.scheme !== 'pbkdf2-sha256' ? newCred_(normPin_(pin)) : null;
  var current;
  if (upgraded) {
    current = locked_(function () {
      var fresh = getUser_(u.uid);
      if (!sameCredential_(u, fresh)) throw new Error('AUTH: بيانات الحساب اتغيرت أثناء تسجيل الدخول. حاولي مرة تانية');
      fresh.scheme = upgraded.scheme; fresh.salt = upgraded.salt; fresh.iter = upgraded.iter; fresh.h = upgraded.h;
      putUser_(fresh);
      return getUser_(u.uid) || fresh;
    });
  } else {
    // حسابات PBKDF2 لا تحتاج أي كتابة؛ إعادة القراءة تكفي، وsession_ يعيد التحقق من authVersion بكل طلب.
    current = getUser_(u.uid);
    if (!sameCredential_(u, current)) throw new Error('AUTH: بيانات الحساب اتغيرت أثناء تسجيل الدخول. حاولي مرة تانية');
  }
  attemptCount_(uid, 'success');
  return current;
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
function createFirstAdmin_(name, uid, pin) {
  uid = String(uid || '').toLowerCase(); pin = normPin_(pin); checkNewPin_(pin); need_(name, 'الاسم', 60);
  var prepared = newCred_(pin);
  return locked_(function () { return createFirstAdminCore_(name, uid, pin, prepared); });
}
function createFirstAdminCore_(name, uid, pin, prepared) {
  var p = props_();
  if (p.getProperty('BB_ADMIN_SETUP') || uidList_().length) throw new Error('تم إنشاء المدير الأول من قبل. التأسيس مقفول.');
  uid = String(uid || '').toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(uid)) throw new Error('اسم المستخدم: حروف إنجليزية وأرقام فقط (3 إلى 30)');
  pin = normPin_(pin); checkNewPin_(pin); need_(name, 'الاسم', 60);
  var c = prepared || newCred_(pin);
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
  try { SpreadsheetApp.getUi().createMenu('Warehouse Pro').addItem('إنشاء المدير الأول (مرة واحدة)', 'setupAdmin').addItem('ترحيل مستخدمي النسخة القديمة', 'migrateLegacyUsers').addItem('اختبار سرعة PIN (بدون حفظ)', 'benchmarkPinHash').addToUi(); } catch (e) {}
}
// الدوال دي ممكن تتنادى من المتصفح (google.script.run) فلازم نتأكد إن اللي بينفذ هو مالك/محرر الملف فعلاً
function editorOnly_() {
  var a = '', e = '';
  try { a = Session.getActiveUser().getEmail(); e = Session.getEffectiveUser().getEmail(); } catch (x) {}
  if (!a || a !== e) throw new Error('الأمر ده للمحرر فقط (من قائمة Warehouse Pro داخل الشيت أو من محرر Apps Script)');
}
function benchmarkPinHash() {
  editorOnly_();
  // اختبار آمن: لا يحفظ أي بيانات ولا يغيّر إعدادات PIN. بيقيس زمن PBKDF2 على خوادم Google.
  var rounds = [2000, 5000, 10000, 20000], results = [], salt = '00112233445566778899aabbccddeeff';
  for (var k = 0; k < rounds.length; k++) {
    var start = Date.now(), n = rounds[k];
    var digest = pbkdf2Sha256_('123456', salt, n);
    var r = { iterations: n, elapsedMs: Date.now() - start, outputLength: String(digest).length };
    results.push(r);
    try { Logger.log(JSON.stringify(r)); } catch (e) {}
    if (r.elapsedMs > 60000) break; // لا تكمّلي لو بقى بطيء جدًا
  }
  var message = 'اختبار PBKDF2 انتهى بدون حفظ بيانات.\n' + results.map(function (r) {
    return r.iterations + ' دورة: ' + r.elapsedMs + ' ms';
  }).join('\n') + '\nالمطلوب: زمن الدخول (دورة واحدة للتحقق) أقل من حوالي 2000 ms.';
  try { SpreadsheetApp.getUi().alert(message); } catch (e) {}
  return results;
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
function resetAdminCore_(uid, pin) {
  pin = normPin_(pin); checkNewPin_(pin);
  var prepared = newCred_(pin); // الحساب المكلف خارج DocumentLock
  return locked_(function () { return resetAdminCore2_(uid, prepared); });
}
function resetAdminCore2_(uid, c) {
  var u = getUser_(uid);
  if (!u || u.role !== 'admin') throw new Error('مفيش مدير بالاسم ده');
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
  var initial = getUser_(uid), prepared = null;
  if (!initial) { var initialPin = normPin_(d.pin); checkNewPin_(initialPin); prepared = newCred_(initialPin); }
  return locked_(function () {
    var u = getUser_(uid), before = u ? pubUser_(u) : '';
    if (!u) {
      if (!prepared) throw new Error('الحساب اتغير أثناء الحفظ. حدّثي الصفحة وحاولي تاني');
      var c = prepared;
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
  var key = String(uid || '').toLowerCase(), pin = normPin_(newPin); checkNewPin_(pin);
  var c = newCred_(pin);
  return locked_(function () {
    var u = getUser_(key);
    if (!u) throw new Error('المستخدم مش موجود');
    u.scheme = c.scheme; u.salt = c.salt; u.iter = c.iter; u.h = c.h;
    u.authVersion = (u.authVersion || 1) + 1; putUser_(u);
    attemptCount_(u.uid, 'success');
    audit_(ctx, 'resetUserPin', u.uid, 'reset-pin', '', '', '');
    return true;
  });
}
function changeOwnPin_(ctx, oldPin, newPin) {
  // Apply the same temporary lockout to PIN changes as to normal login attempts.
  if (lockedOut_(ctx.uid)) throw new Error('LOCKED: المحاولات كتير. جرّبي بعد 10 دقائق');
  var snapshot = getUser_(ctx.uid);
  if (!snapshot || snapshot.active === false || !verifyPin_(snapshot, oldPin)) {
    if (noteFail_(ctx.uid) >= LOCK_MAX_) throw new Error('LOCKED: المحاولات كتير. جرّبي بعد 10 دقائق');
    throw new Error('الرقم السري الحالي غلط');
  }
  var pin = normPin_(newPin); checkNewPin_(pin);
  var c = newCred_(pin);
  return locked_(function () {
    var f = getUser_(ctx.uid);
    if (!sameCredential_(snapshot, f)) throw new Error('بيانات الحساب اتغيرت. سجّلي الدخول من جديد وحاولي مرة تانية');
    f.scheme = c.scheme; f.salt = c.salt; f.iter = c.iter; f.h = c.h;
    f.authVersion = (f.authVersion || 1) + 1; putUser_(f);
    attemptCount_(ctx.uid, 'success');
    audit_(ctx, 'changeOwnPin', f.uid, 'change-pin', '', '', '');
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
  var appSheet = sh_(APP), appMetaWidth = Math.max(1, Math.min(11, appSheet.getMaxColumns() - ID_COL + 1));
  var appMetaRows = Math.max(1, Math.min(ROWS, appSheet.getMaxRows() - APP_FIRST + 1));
  var appIds = appSheet.getRange(APP_FIRST, ID_COL, appMetaRows, appMetaWidth).getValues();
  rows_(TX, TX_FIRST, 15).forEach(function (r, k) {
    if (r[0] === '' && r[2] === '') return;
    var t = {};
    F.forEach(function (f, i) { t[f] = str_(r[i]); });
    t.item = id_(r[2]); t.qty = num_(r[4]);
    var appId = k < appIds.length ? str_(appIds[k][0]) : '';
    t.id = appId || 'row' + (TX_FIRST + k);
    t.sheet = !appId;
    t.at = k;
    if (appId) { t.by = str_(appIds[k][2]); t.ts = str_(appIds[k][3]); t.wby = str_(appIds[k][4]); t.wat = str_(appIds[k][5]); t.wmt = str_(appIds[k][6]); t.eby = str_(appIds[k][7]); t.eat = str_(appIds[k][8]); t.emt = str_(appIds[k][9]); t.voidLink = str_(appIds[k][10]); }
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
  try {
    // أي توسيع لبنية App_Transactions يجب أن يحدث تحت DocumentLock.
    ensureAppCapacity_();
    var r = fn(); SpreadsheetApp.flush(); return r;
  } finally { LOCK_DEPTH_ = 0; lock.releaseLock(); }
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
  var head = s.getRange(1, C_WBY - 2, 1, 9);
  if (s.getRange(1, C_WBY - 2).getValue() === '') head.setValues([['Entered_By', 'Entered_At', 'WSig_By', 'WSig_At', 'WSig_Method', 'ESig_By', 'ESig_At', 'ESig_Method', 'Void_Link']]);
  s.getRange(row, 1, 1, ID_COL).setValues([values]);
  s.getRange(row, C_WBY - 2, 1, 2).setValues([[safe_(ctx.name + ' (' + ctx.uid + ')'), now_().slice(0, 16)]]);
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
// تجهيز الدفعة كاملة ثم كتابتها في طلب Sheets واحد؛ يمنع ظهور نصف دفعة بسبب فشل صف لاحق.
function writeAll_(ctx, s, rows, list, sigsOf) {
  if (!rows.length || rows.length !== list.length) throw new Error('دفعة الحركات غير مكتملة');
  for (var i = 1; i < rows.length; i++) if (rows[i] !== rows[0] + i)
    throw new Error('صفوف الحركات غير متصلة بسبب نقص معادلات في App_Transactions. لم تتم الكتابة.');
  var head = s.getRange(1, C_WBY - 2, 1, 9);
  if (s.getRange(1, C_WBY - 2).getValue() === '')
    head.setValues([['Entered_By', 'Entered_At', 'WSig_By', 'WSig_At', 'WSig_Method', 'ESig_By', 'ESig_At', 'ESig_Method', 'Void_Link']]);
  var stamp = now_().slice(0, 16);
  var matrix = list.map(function (t) {
    var v = F.map(function (f) {
      if (f === 'date') return date_(t.date);
      if (f === 'qty') return num_(t.qty);
      if (f === 'wsig') return sigsOf(t).w;
      if (f === 'esig') return sigsOf(t).e;
      return safe_(t[f]);
    });
    v.push('BENBAN|ITEM|' + t.item, safe_(t.id));
    return v;
  });
  var meta = list.map(function (t) { return [safe_(ctx.name + ' (' + ctx.uid + ')'), stamp, '', '', '', '', '', '', '']; });
  s.getRange(rows[0], 3, rows.length, 1).setNumberFormat('@');
  s.getRange(rows[0], 6, rows.length, 10).setNumberFormat('@');
  s.getRange(rows[0], 1, rows.length, ID_COL).setValues(matrix);
  s.getRange(rows[0], C_WBY - 2, rows.length, 9).setValues(meta);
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
// سياسة التوقيعات المعتمدة: توقيع المخزن + توقيع الكهرباء مطلوبين في هذه الأنواع فقط (Release from Inspection مش منهم)
var NEED_SIGN_ = { 'Issue': 1, 'Transfer Out': 1, 'Return for Inspection': 1 };
// أنواع الحركات المعتمدة فقط (نفس جدول Settings!F5:G18). أي نوع تاني مرفوض، ومفيش نوع اسمه Inspection.
var KNOWN_TYPES_ = { 'Receipt': 1, 'Issue': 1, 'Transfer Out': 1, 'Transfer In': 1, 'Return to Stock': 1, 'Damaged Return': 1, 'Return for Inspection': 1,
  'Return for Repair': 1, 'Release from Inspection': 1, 'Return from Repair': 1, 'Damaged Disposal': 1, 'Shipment Receipt': 1, 'Stock Adjustment (+)': 1, 'Stock Adjustment (-)': 1 };
function validateTx_(t, items) {
  if (!t || typeof t !== 'object') throw new Error('بيانات الحركة غير صالحة');
  if (!ID_RE_.test(str_(t.id))) throw new Error('رقم الحركة غير صالح');
  if (!(num_(t.qty) > 0) || num_(t.qty) > 1000000) throw new Error('الكمية لازم تكون أكبر من صفر');
  if (!KNOWN_TYPES_[String(t.type)]) throw new Error('نوع الحركة غير صحيح');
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
  var seen = {}, meta = sh_(APP).getRange(APP_FIRST, ID_COL, ROWS, 11).getValues();
  rows_(TX, TX_FIRST, 15).forEach(function (r, k) {
    var voidLink = k < meta.length ? str_(meta[k][10]) : '';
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
    var s = sh_(APP), plan = sigRows_(s, ids);
    plan.forEach(function (r) { if (/^Yes/.test(str_(r.v[6]))) throw new Error('توقيع المخزن موجود قبل كده'); });
    plan.forEach(function (r) {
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
    var s = sh_(APP), plan = sigRows_(s, ids);
    plan.forEach(function (r) {
      if (/^Yes/.test(str_(r.v[7]))) throw new Error('توقيع الكهرباء موجود قبل كده');
      if (!recvMatches_(r.v, signer)) throw new Error('الحركة دي مش باسم ' + signer.name);
    });
    plan.forEach(function (r) {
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
    var plan = rows.map(function (row) {
      var cur = s.getRange(row, 1, 1, LAST_COL).getValues()[0];
      if (str_(cur[C_VOID - 1])) throw new Error('الحركة دي ملغاة');
      var signed = NEED_SIGN_[str_(cur[1])] && (/^Yes/.test(str_(cur[6])) || /^Yes/.test(str_(cur[7])));
      var protectedFields = { date: 0, ref: 5, recv: 8, hand: 9, serial: 11, loc: 12, notes: 14 };
      if (signed && Object.keys(protectedFields).some(function (k) { return p[k] !== undefined && String(p[k]) !== str_(cur[protectedFields[k]]); }))
        throw new Error('الحركة موقّعة: لا يمكن تعديل بياناتها بعد التوقيع. ألغِها بحركة عكسية وسجّل حركة جديدة');
      return { row: row, cur: cur, before: cur.slice(0, 15).map(str_) };
    });
    plan.forEach(function (item, i) {
      var row = item.row, cur = item.cur;
      if (p.date) s.getRange(row, 1).setValue(date_(p.date));
      if (i === 0 && ['ABESO', 'AESO'].indexOf(p.wh) >= 0 && str_(cur[3]) === '') s.getRange(row, 4).setValue(p.wh);
      [['ref', 6], ['recv', 9], ['hand', 10], ['serial', 12], ['loc', 13], ['notes', 15]].forEach(function (c) {
        if (typeof p[c[0]] === 'string') s.getRange(row, c[1]).setNumberFormat('@').setValue(safe_(p[c[0]]));
      });
      audit_(ctx, 'updateTx', str_(cur[ID_COL - 1]) || ('row' + row), 'update', item.before, s.getRange(row, 1, 1, 15).getValues()[0].map(str_), '');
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
      if (id_(other.item) !== id_(o.item) || num_(other.qty) !== num_(o.qty) ||
          str_(other.ref).toUpperCase() !== str_(o.ref).toUpperCase() || other.wh === o.wh)
        throw new Error('بيانات ساق التحويل المقابلة غير متطابقة. لم يتم الإلغاء.');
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
