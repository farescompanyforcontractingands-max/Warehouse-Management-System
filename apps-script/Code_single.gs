// مخازن بنبان: الربط بين البرنامج والشيت
// ملف واحد جاهز: لا تستخدميه مع Code.gs (استخدمي واحد بس)
var BB_SINGLE_ = true;
function doGet() {
  guardBundle_();
  var html = Utilities.newBlob(Utilities.base64Decode(PAGE_B64_.join(''))).getDataAsString('UTF-8');
  var endpoint = ScriptApp.getService().getUrl() || '';
  var configure = '<script>window.WP_API_ENDPOINT=' + JSON.stringify(endpoint) + ';try{localStorage.setItem(\'wp-webapp-url\',' + JSON.stringify(endpoint) + ')}catch(e){}</script>';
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
// معرّفات غير موجودة: عدّاد في CacheService (بيمسح نفسه) بدل Script Properties، علشان محدش يملّى مساحة التخزين بأسماء عشوائية.
function ghostKey_(uid) { return 'BB_GF_' + sha_(String(uid || '').slice(0, 256)); }
function ghostCount_(uid) { return +CacheService.getScriptCache().get(ghostKey_(uid)) || 0; }
function ghostFail_(uid) { var c = CacheService.getScriptCache(), n = ghostCount_(uid) + 1; c.put(ghostKey_(uid), String(n), LOCK_SECS_); return n; }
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
  if (u ? lockedOut_(uid) : ghostCount_(uid) >= LOCK_MAX_) throw new Error('LOCKED: المحاولات كتير. جرّبي بعد 10 دقائق');
  var ok = !!u && u.active !== false && verifyPin_(u, pin);
  if (!ok) {
    if ((u ? noteFail_(uid) : ghostFail_(uid)) >= LOCK_MAX_) throw new Error('LOCKED: المحاولات كتير. جرّبي بعد 10 دقائق');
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
// تجهيز الدفعة كاملة ثم كتابتها في طلب Sheets واحد؛ يمنع ظهور نصف دفعة بسبب فشل صف لاحق.
function writeAll_(ctx, s, rows, list, sigsOf) {
  if (!rows.length || rows.length !== list.length) throw new Error('دفعة الحركات غير مكتملة');
  for (var i = 1; i < rows.length; i++) if (rows[i] !== rows[0] + i)
    throw new Error('صفوف الحركات غير متصلة بسبب نقص معادلات في App_Transactions. لم تتم الكتابة.');
  var head = s.getRange(1, ID_COL + 1, 1, LAST_COL - ID_COL);
  if (s.getRange(1, ID_COL + 1).getValue() === '')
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
    v.push('BENBAN|ITEM|' + t.item, safe_(t.id), safe_(ctx.name + ' (' + ctx.uid + ')'), stamp);
    return v;
  });
  s.getRange(rows[0], 3, rows.length, 1).setNumberFormat('@');
  s.getRange(rows[0], 6, rows.length, 10).setNumberFormat('@');
  s.getRange(rows[0], 1, rows.length, 19).setValues(matrix);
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

// ===== الواجهة (Index.html) مدمجة هنا – لا تعدّلي هذا الجزء =====
var PAGE_B64_ = [
'PCFkb2N0eXBlIGh0bWw+CjxodG1sIGxhbmc9ImFyIiBkaXI9InJ0bCI+CjxoZWFkPgo8bWV0YSBj',
'aGFyc2V0PSJ1dGYtOCI+CjxzdHlsZT5ib2R5e21hcmdpbjowfVtoaWRkZW5de2Rpc3BsYXk6bm9u',
'ZSFpbXBvcnRhbnR9PC9zdHlsZT4KPHRpdGxlPldhcmVob3VzZSBQcm88L3RpdGxlPgo8bWV0YSBu',
'YW1lPSJhcHAtdmVyc2lvbiIgY29udGVudD0idjE1IC0gMjAyNi0xMi0yOSI+CjxtZXRhIG5hbWU9',
'ImRlc2NyaXB0aW9uIiBjb250ZW50PSJXYXJlaG91c2UgUHJvIOKAlCBUb3RhbEVuZXJnaWVzIEJl',
'bmJhbiB3YXJlaG91c2UgYW5kIGVsZWN0cmljYWwgY3VzdG9keSBtYW5hZ2VtZW50LiI+CjxtZXRh',
'IG5hbWU9ImNsYXVkZTpzZWFyY2giIGNvbnRlbnQ9Itio2LHZhtin2YXYrCDZhdiu2KfYstmGIEFC',
'RVNPINmIIEFFU08g2YTZhdit2LfYqSDYqNmG2KjYp9mGOiDZhNmI2K3YqSDYqtit2YPZhSDZhdiq',
'2K3YsdmD2KnYjCDYrdix2YPYp9iqINi12LHZgSDZiNin2LPYqtmE2KfZhSDZiNiq2K3ZiNmK2YTY',
'jCDYrNix2K8g2KjZg9mI2K8gUVLYjCDYrdin2YTYqSDYp9mE2YXYrtiy2YjZhtiMINiq2YLYsdmK',
'2LEg2KfYs9iq2YfZhNin2YMg2YjYudmH2K/YqSDYo9iv2YjYp9iqLiBTb2xhciBwbGFudCBzcGFy',
'ZSBwYXJ0cyB3YXJlaG91c2Ugc3lzdGVtIHdpdGggUVIgc3RvY2t0YWtpbmcuIj4KPG1ldGEgbmFt',
'ZT0iY2xhdWRlOnZpZXdwb3J0LWZpdC1zaWRlcyIgY29udGVudD0iY292ZXIiPgo8bGluayByZWw9',
'InN0eWxlc2hlZXQiIGhyZWY9Imh0dHBzOi8vZm9udHMuZ29vZ2xlYXBpcy5jb20vY3NzMj9mYW1p',
'bHk9Q2Fpcm86d2dodEA0MDA7NjAwOzcwMDs5MDAmZGlzcGxheT1zd2FwIj4KPHN0eWxlPgovKiBh',
'cHAgc2hlbGw6IGRhcmsgcmFpbCArIHdvcmsgYXJlYTsgYmx1ZSA9IHdhcmVob3VzZSAxLCBvcmFu',
'Z2UgPSB3YXJlaG91c2UgMiAqLwo6cm9vdHstLWJnOiNlZWYxZjY7LS1jYXJkOiNmZmY7LS1mZzoj',
'MTQxYjJkOy0tbXV0OiM1ZDY4ODE7LS1saW5lOiNkZGUyZWM7LS1yYWlsOiMxMjFhMmU7LS1yYWls',
'Zmc6I2FlYjhkMDstLXcxOiMyYTc4ZDY7LS13MjojZWI2ODM0Oy0tYWNjOiNmNWI4MWY7LS1hY2Nm',
'ZzojMjQxYTAwOy0tb2s6IzE0ODc0ZjstLWJhZDojY2MzMzQwOy0tc29mdDojZjRmNmZhfQpAbWVk',
'aWEgKHByZWZlcnMtY29sb3Itc2NoZW1lOmRhcmspezpyb290Om5vdChbZGF0YS10aGVtZT0ibGln',
'aHQiXSl7LS1iZzojMGQxMTFjOy0tY2FyZDojMTYxYzJiOy0tZmc6I2U4ZWNmNjstLW11dDojOTdh',
'MmJiOy0tbGluZTojMjgzMTQ3Oy0tcmFpbDojMDkwZDE3Oy0tcmFpbGZnOiM5YWE1YmY7LS13MToj',
'Mzk4N2U1Oy0tdzI6I2Q5NTkyNjstLW9rOiMzZmJmN2Y7LS1iYWQ6I2YwNzA3YTstLXNvZnQ6IzFk',
'MjQzNjtjb2xvci1zY2hlbWU6ZGFya319Cjpyb290W2RhdGEtdGhlbWU9ImRhcmsiXXstLWJnOiMw',
'ZDExMWM7LS1jYXJkOiMxNjFjMmI7LS1mZzojZThlY2Y2Oy0tbXV0OiM5N2EyYmI7LS1saW5lOiMy',
'ODMxNDc7LS1yYWlsOiMwOTBkMTc7LS1yYWlsZmc6IzlhYTViZjstLXcxOiMzOTg3ZTU7LS13Mjoj',
'ZDk1OTI2Oy0tb2s6IzNmYmY3ZjstLWJhZDojZjA3MDdhOy0tc29mdDojMWQyNDM2O2NvbG9yLXNj',
'aGVtZTpkYXJrfQoqe2JveC1zaXppbmc6Ym9yZGVyLWJveH0KYm9keXtiYWNrZ3JvdW5kOnZhcigt',
'LWJnKTtjb2xvcjp2YXIoLS1mZyk7Zm9udDoxNHB4LzEuNiBDYWlybyxzeXN0ZW0tdWksVGFob21h',
'LHNhbnMtc2VyaWY7ZGlyZWN0aW9uOnJ0bH0KLmFwcHtkaXNwbGF5OmdyaWQ7Z3JpZC10ZW1wbGF0',
'ZS1jb2x1bW5zOjIyMHB4IG1pbm1heCgwLDFmcik7bWluLWhlaWdodDoxMDB2aDtkaXJlY3Rpb246',
'cnRsfQpuYXZ7YmFja2dyb3VuZDp2YXIoLS1yYWlsKTtjb2xvcjp2YXIoLS1yYWlsZmcpO3BhZGRp',
'bmc6MThweCAxMnB4O2Rpc3BsYXk6ZmxleDtmbGV4LWRpcmVjdGlvbjpjb2x1bW47Z2FwOjRweDtw',
'b3NpdGlvbjpzdGlja3k7dG9wOjA7aGVpZ2h0OjEwMHZofQoubG9nb3tkaXNwbGF5OmZsZXg7YWxp',
'Z24taXRlbXM6Y2VudGVyO2dhcDoxMHB4O2NvbG9yOiNmZmY7Zm9udC13ZWlnaHQ6OTAwO2ZvbnQt',
'c2l6ZToyMHB4O21hcmdpbjowIDZweCAxNnB4fQoubG9nbyBpe3dpZHRoOjM0cHg7aGVpZ2h0OjM0',
'cHg7Ym9yZGVyLXJhZGl1czo5cHg7YmFja2dyb3VuZDp2YXIoLS1hY2MpO2Rpc3BsYXk6Z3JpZDtw',
'bGFjZS1pdGVtczpjZW50ZXI7Y29sb3I6dmFyKC0tYWNjZmcpO2ZvbnQtc3R5bGU6bm9ybWFsfQpu',
'YXYgYnV0dG9ue2FsbDp1bnNldDtjdXJzb3I6cG9pbnRlcjtkaXNwbGF5OmZsZXg7Z2FwOjEwcHg7',
'YWxpZ24taXRlbXM6Y2VudGVyO3BhZGRpbmc6MTBweCAxMnB4O2JvcmRlci1yYWRpdXM6MTBweDtm',
'b250LXdlaWdodDo2MDA7d2hpdGUtc3BhY2U6bm93cmFwfQpuYXYgYnV0dG9uIHN2Z3t3aWR0aDox',
'OXB4O2hlaWdodDoxOXB4O2ZsZXg6bm9uZTtmaWxsOm5vbmU7c3Ryb2tlOmN1cnJlbnRDb2xvcjtz',
'dHJva2Utd2lkdGg6MS44O3N0cm9rZS1saW5lY2FwOnJvdW5kO3N0cm9rZS1saW5lam9pbjpyb3Vu',
'ZH0KbmF2IGJ1dHRvbjpob3Zlcntjb2xvcjojZmZmO2JhY2tncm91bmQ6I2ZmZmZmZjEyfQpuYXYg',
'YnV0dG9uW2FyaWEtY3VycmVudD0icGFnZSJde2JhY2tncm91bmQ6dmFyKC0tYWNjKTtjb2xvcjp2',
'YXIoLS1hY2NmZyl9Cm5hdiBidXR0b246Zm9jdXMtdmlzaWJsZSwuYnRuOmZvY3VzLXZpc2libGV7',
'b3V0bGluZToycHggc29saWQgdmFyKC0tYWNjKTtvdXRsaW5lLW9mZnNldDoycHh9Ci5zdGF0dXN7',
'bWFyZ2luLXRvcDphdXRvO2ZvbnQtc2l6ZToxMnB4O3BhZGRpbmc6OHB4IDEwcHg7ZGlzcGxheTpm',
'bGV4O2dhcDo4cHg7YWxpZ24taXRlbXM6Y2VudGVyfQouZG90e3dpZHRoOjhweDtoZWlnaHQ6OHB4',
'O2JvcmRlci1yYWRpdXM6NTAlO2JhY2tncm91bmQ6IzNmYmY3ZjthbmltYXRpb246cHVsc2UgMS42',
'cyBpbmZpbml0ZTtmbGV4Om5vbmV9CkBrZXlmcmFtZXMgcHVsc2V7NTAle29wYWNpdHk6LjM7dHJh',
'bnNmb3JtOnNjYWxlKC43KX19Cm1haW57cGFkZGluZy1ibG9jazoyMHB4IDQwcHg7cGFkZGluZy1s',
'ZWZ0Om1heCgyMHB4LGVudihzYWZlLWFyZWEtaW5zZXQtbGVmdCwwcHgpKTtwYWRkaW5nLXJpZ2h0',
'Om1heCgyMHB4LGVudihzYWZlLWFyZWEtaW5zZXQtcmlnaHQsMHB4KSk7bWluLXdpZHRoOjB9Cmhl',
'YWRlcntkaXNwbGF5OmZsZXg7anVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW47YWxpZ24taXRl',
'bXM6Y2VudGVyO2dhcDoxMnB4O2ZsZXgtd3JhcDp3cmFwO21hcmdpbi1ib3R0b206MTZweH0KaDF7',
'Zm9udC1zaXplOjIycHg7bWFyZ2luOjA7Zm9udC13ZWlnaHQ6OTAwfWgye2ZvbnQtc2l6ZToxNXB4',
'O21hcmdpbjowIDAgMTBweH0KLmdyaWR7ZGlzcGxheTpncmlkO2dhcDoxNHB4O21hcmdpbi1ib3R0',
'b206MTRweH0KLmc0e2dyaWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoNCxtaW5tYXgoMCwxZnIp',
'KX0uZzJ7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVhdCgyLG1pbm1heCgwLDFmcikpfQouY2Fy',
'ZHtiYWNrZ3JvdW5kOnZhcigtLWNhcmQpO2JvcmRlcjoxcHggc29saWQgdmFyKC0tbGluZSk7Ym9y',
'ZGVyLXJhZGl1czoxNHB4O3BhZGRpbmc6MTZweDttaW4td2lkdGg6MH0KLmFuaW0gLmNhcmR7YW5p',
'bWF0aW9uOnJpc2UgLjVzIGVhc2UgYm90aH0uYW5pbSAuZ3JpZD4uY2FyZDpudGgtY2hpbGQoMil7',
'YW5pbWF0aW9uLWRlbGF5Oi4wN3N9LmFuaW0gLmdyaWQ+LmNhcmQ6bnRoLWNoaWxkKDMpe2FuaW1h',
'dGlvbi1kZWxheTouMTRzfS5hbmltIC5ncmlkPi5jYXJkOm50aC1jaGlsZCg0KXthbmltYXRpb24t',
'ZGVsYXk6LjIxc30KQGtleWZyYW1lcyByaXNle2Zyb217dHJhbnNmb3JtOnRyYW5zbGF0ZVkoMTRw',
'eCk7b3BhY2l0eTouMn19Ci5rcGkgYntkaXNwbGF5OmJsb2NrO2ZvbnQtc2l6ZToyOHB4O2ZvbnQt',
'd2VpZ2h0OjkwMDtsaW5lLWhlaWdodDoxLjM7Zm9udC12YXJpYW50LW51bWVyaWM6dGFidWxhci1u',
'dW1zfQoua3BpIHNwYW57Y29sb3I6dmFyKC0tbXV0KX0KLmJ0bntmb250OmluaGVyaXQ7Zm9udC13',
'ZWlnaHQ6NzAwO2JvcmRlcjoxcHggc29saWQgdmFyKC0tbGluZSk7YmFja2dyb3VuZDp2YXIoLS1j',
'YXJkKTtjb2xvcjp2YXIoLS1mZyk7Ym9yZGVyLXJhZGl1czoxMHB4O3BhZGRpbmc6N3B4IDE0cHg7',
'Y3Vyc29yOnBvaW50ZXI7ZGlzcGxheTppbmxpbmUtYmxvY2t9Ci5idG46aG92ZXJ7Ym9yZGVyLWNv',
'bG9yOnZhcigtLW11dCl9LmJ0bi5wcml7YmFja2dyb3VuZDp2YXIoLS1hY2MpO2JvcmRlci1jb2xv',
'cjp2YXIoLS1hY2MpO2NvbG9yOnZhcigtLWFjY2ZnKX0uYnRuLmJhZHtjb2xvcjp2YXIoLS1iYWQp',
'fS5idG46ZGlzYWJsZWR7b3BhY2l0eTouNTtjdXJzb3I6ZGVmYXVsdH0KLmJ0bi5vbntiYWNrZ3Jv',
'dW5kOnZhcigtLWZnKTtjb2xvcjp2YXIoLS1jYXJkKTtib3JkZXItY29sb3I6dmFyKC0tZmcpfQpp',
'bnB1dCxzZWxlY3R7Zm9udDppbmhlcml0O2JhY2tncm91bmQ6dmFyKC0tc29mdCk7Y29sb3I6dmFy',
'KC0tZmcpO2JvcmRlcjoxcHggc29saWQgdmFyKC0tbGluZSk7Ym9yZGVyLXJhZGl1czoxMHB4O3Bh',
'ZGRpbmc6OHB4IDEwcHg7d2lkdGg6MTAwJTttaW4td2lkdGg6MH0KbGFiZWx7ZGlzcGxheTpibG9j',
'aztmb250LXdlaWdodDo2MDA7Y29sb3I6dmFyKC0tbXV0KTtmb250LXNpemU6MTJweH0KLnJvd3tk',
'aXNwbGF5OmZsZXg7Z2FwOjhweDtmbGV4LXdyYXA6d3JhcDthbGlnbi1pdGVtczplbmR9LnJvdz5s',
'YWJlbHtmbGV4OjEgMSAxNTBweH0KLnRhbmtze2Rpc3BsYXk6Z3JpZDtncmlkLXRlbXBsYXRlLWNv',
'bHVtbnM6MWZyIDFmcjtnYXA6MTRweH0KLnRhbmt7YWxsOnVuc2V0O2N1cnNvcjpwb2ludGVyO3Rl',
'eHQtYWxpZ246Y2VudGVyO2JvcmRlci1yYWRpdXM6MTJweDtwYWRkaW5nOjZweH0KLnRhbmsuc2Vs',
'e2JhY2tncm91bmQ6dmFyKC0tc29mdCk7b3V0bGluZToycHggc29saWQgdmFyKC0tbGluZSl9LnRh',
'bms6Zm9jdXMtdmlzaWJsZXtvdXRsaW5lOjJweCBzb2xpZCB2YXIoLS1hY2MpfQoudGFuayBzdmd7',
'd2lkdGg6MTAwJTttYXgtd2lkdGg6MTkwcHg7aGVpZ2h0OjE1MHB4fQoud2F2ZXthbmltYXRpb246',
'd2F2ZSAzcyBsaW5lYXIgaW5maW5pdGV9QGtleWZyYW1lcyB3YXZle3Rve3RyYW5zZm9ybTp0cmFu',
'c2xhdGVYKC04MHB4KX19Ci5hbmltIC5maWxse2FuaW1hdGlvbjpmaWxsIDEuM3MgY3ViaWMtYmV6',
'aWVyKC4yLC44LC4yLDEpIGJvdGh9QGtleWZyYW1lcyBmaWxse2Zyb217dHJhbnNmb3JtOnRyYW5z',
'bGF0ZVkoMTIwcHgpfX0KLmFuaW0gLmJhcnthbmltYXRpb246Z3JvdyAuOXMgY3ViaWMtYmV6aWVy',
'KC4yLC44LC4yLDEpIGJvdGg7dHJhbnNmb3JtLW9yaWdpbjpyaWdodH1Aa2V5ZnJhbWVzIGdyb3d7',
'ZnJvbXt0cmFuc2Zvcm06c2NhbGVYKDApfX0KLmFuaW0gLnNlZ3thbmltYXRpb246c2VnIDEuMXMg',
'ZWFzZSBib3RofUBrZXlmcmFtZXMgc2Vne2Zyb217c3Ryb2tlLWRhc2hhcnJheTowIDQwMH19Ci5h',
'bmltIC5kcmF3e3N0cm9rZS1kYXNoYXJyYXk6MTthbmltYXRpb246ZHJhdyAxLjZzIGVhc2UgYm90',
'aH1Aa2V5ZnJhbWVzIGRyYXd7ZnJvbXtzdHJva2UtZGFzaG9mZnNldDoxfX0KLmJyb3d7ZGlzcGxh',
'eTpncmlkO2dyaWQtdGVtcGxhdGUtY29sdW1uczoxMTBweCBtaW5tYXgoMCwxZnIpO2dhcDo4cHg7',
'YWxpZ24taXRlbXM6Y2VudGVyO21hcmdpbi1ib3R0b206OHB4fQouYnJvdz5zcGFue292ZXJmbG93',
'OmhpZGRlbjt0ZXh0LW92ZXJmbG93OmVsbGlwc2lzO3doaXRlLXNwYWNlOm5vd3JhcH0KLmJhcnMg',
'ZGl2e2hlaWdodDo5cHg7ZGlzcGxheTpmbGV4O2FsaWduLWl0ZW1zOmNlbnRlcjtnYXA6NnB4O21h',
'cmdpbjoycHggMDtmb250LXNpemU6MTFweDtjb2xvcjp2YXIoLS1tdXQpfQouYmFye2hlaWdodDox',
'MDAlO2JvcmRlci1yYWRpdXM6NHB4O2Rpc3BsYXk6aW5saW5lLWJsb2NrO21pbi13aWR0aDoycHh9',
'Ci5sZWdlbmR7ZGlzcGxheTpmbGV4O2dhcDoxNHB4O2ZsZXgtd3JhcDp3cmFwO2NvbG9yOnZhcigt',
'LW11dCk7Zm9udC1zaXplOjEycHg7bWFyZ2luLXRvcDo4cHh9Ci5sZWdlbmQgaXtkaXNwbGF5Omlu',
'bGluZS1ibG9jazt3aWR0aDoxMHB4O2hlaWdodDoxMHB4O2JvcmRlci1yYWRpdXM6M3B4O21hcmdp',
'bi1pbmxpbmUtZW5kOjVweH0KLnNjcm9sbHtvdmVyZmxvdy14OmF1dG99dGFibGV7Ym9yZGVyLWNv',
'bGxhcHNlOmNvbGxhcHNlO3dpZHRoOjEwMCU7d2hpdGUtc3BhY2U6bm93cmFwfQp0aCx0ZHt0ZXh0',
'LWFsaWduOnN0YXJ0O3BhZGRpbmc6OXB4IDEwcHg7Ym9yZGVyLWJvdHRvbToxcHggc29saWQgdmFy',
'KC0tbGluZSl9dGh7Y29sb3I6dmFyKC0tbXV0KTtmb250LXNpemU6MTJweH0KdGJvZHkgdHI6aG92',
'ZXJ7YmFja2dyb3VuZDp2YXIoLS1zb2Z0KX10ZHtmb250LXZhcmlhbnQtbnVtZXJpYzp0YWJ1bGFy',
'LW51bXN9Ci5waWxse2ZvbnQtc2l6ZToxMnB4O2ZvbnQtd2VpZ2h0OjcwMDtib3JkZXItcmFkaXVz',
'Ojk5cHg7cGFkZGluZzoxcHggMTBweDtiYWNrZ3JvdW5kOnZhcigtLXNvZnQpfQoucGlsbC5sb3d7',
'Y29sb3I6dmFyKC0tYmFkKX0ucGlsbC5va3tjb2xvcjp2YXIoLS1vayl9Ci5saXN0e2xpc3Qtc3R5',
'bGU6bm9uZTttYXJnaW46MDtwYWRkaW5nOjB9Lmxpc3QgbGl7ZGlzcGxheTpmbGV4O2p1c3RpZnkt',
'Y29udGVudDpzcGFjZS1iZXR3ZWVuO2dhcDoxMHB4O3BhZGRpbmc6N3B4IDA7Ym9yZGVyLWJvdHRv',
'bToxcHggc29saWQgdmFyKC0tbGluZSl9Ci5tdXR7Y29sb3I6dmFyKC0tbXV0KX0KLnNjYW5ib3h7',
'cG9zaXRpb246cmVsYXRpdmU7Ym9yZGVyLXJhZGl1czoxNHB4O292ZXJmbG93OmhpZGRlbjtiYWNr',
'Z3JvdW5kOiMwYTBlMTk7bWluLWhlaWdodDoyMjBweDtkaXNwbGF5OmdyaWQ7cGxhY2UtaXRlbXM6',
'Y2VudGVyO2NvbG9yOiNhZWI4ZDA7dGV4dC1hbGlnbjpjZW50ZXI7cGFkZGluZzoxNnB4fQouc2Nh',
'bmJveCB2aWRlb3ttYXgtd2lkdGg6MTAwJTttYXgtaGVpZ2h0OjMyMHB4fQouc2NhbmJveDo6YWZ0',
'ZXJ7Y29udGVudDoiIjtwb3NpdGlvbjphYnNvbHV0ZTtpbnNldC1pbmxpbmU6MTIlO2hlaWdodDoy',
'cHg7YmFja2dyb3VuZDp2YXIoLS1hY2MpO2JveC1zaGFkb3c6MCAwIDE0cHggdmFyKC0tYWNjKTth',
'bmltYXRpb246c2NhbiAyLjJzIGVhc2UtaW4tb3V0IGluZmluaXRlIGFsdGVybmF0ZX0KQGtleWZy',
'YW1lcyBzY2Fue2Zyb217dG9wOjEyJX10b3t0b3A6ODglfX0KLmxhYmVsc3tkaXNwbGF5OmdyaWQ7',
'Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVhdChhdXRvLWZpbGwsbWlubWF4KDE1MHB4LDFmcikp',
'O2dhcDoxMnB4fQoucXJ7YmFja2dyb3VuZDojZmZmO2NvbG9yOiMxMTE7Ym9yZGVyOjFweCBzb2xp',
'ZCB2YXIoLS1saW5lKTtib3JkZXItcmFkaXVzOjEycHg7cGFkZGluZzoxMHB4O3RleHQtYWxpZ246',
'Y2VudGVyfQoucXIgY2FudmFze3dpZHRoOjExMHB4O2hlaWdodDoxMTBweDtpbWFnZS1yZW5kZXJp',
'bmc6cGl4ZWxhdGVkfQpkaWFsb2d7Ym9yZGVyOjFweCBzb2xpZCB2YXIoLS1saW5lKTtib3JkZXIt',
'cmFkaXVzOjE2cHg7YmFja2dyb3VuZDp2YXIoLS1jYXJkKTtjb2xvcjp2YXIoLS1mZyk7d2lkdGg6',
'bWluKDQ0MHB4LDk0dncpO3BhZGRpbmc6MThweDtkaXJlY3Rpb246cnRsfQpkaWFsb2c6OmJhY2tk',
'cm9we2JhY2tncm91bmQ6IzAwMDh9CiN0b2FzdHtwb3NpdGlvbjpmaXhlZDtib3R0b206Y2FsYygx',
'NnB4ICsgZW52KHNhZmUtYXJlYS1pbnNldC1ib3R0b20sMHB4KSk7bGVmdDoxNnB4O2JhY2tncm91',
'bmQ6dmFyKC0tZmcpO2NvbG9yOnZhcigtLWNhcmQpO3BhZGRpbmc6MTBweCAxNnB4O2JvcmRlci1y',
'YWRpdXM6MTBweDtmb250LXdlaWdodDo3MDA7ei1pbmRleDoyMDttYXgtd2lkdGg6ODB2d30KQG1l',
'ZGlhKG1heC13aWR0aDo5MDBweCl7Lmc0e2dyaWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoMixt',
'aW5tYXgoMCwxZnIpKX0uZzJ7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOm1pbm1heCgwLDFmcil9fQpA',
'bWVkaWEobWF4LXdpZHRoOjcwMHB4KXsuYXBwe2Rpc3BsYXk6YmxvY2t9bmF2e2ZsZXgtZGlyZWN0',
'aW9uOnJvdztoZWlnaHQ6YXV0bztvdmVyZmxvdy14OmF1dG87cGFkZGluZzo4cHg7ei1pbmRleDo1',
'fS5sb2dvLC5zdGF0dXN7ZGlzcGxheTpub25lfW5hdiBidXR0b257ZmxleC1kaXJlY3Rpb246Y29s',
'dW1uO2dhcDowO2ZvbnQtc2l6ZToxMXB4O3BhZGRpbmc6NnB4IDEwcHh9bWFpbntwYWRkaW5nLWxl',
'ZnQ6bWF4KDE2cHgsZW52KHNhZmUtYXJlYS1pbnNldC1sZWZ0LDBweCkpO3BhZGRpbmctcmlnaHQ6',
'bWF4KDE2cHgsZW52KHNhZmUtYXJlYS1pbnNldC1yaWdodCwwcHgpKX19CkBtZWRpYShwcmVmZXJz',
'LXJlZHVjZWQtbW90aW9uOnJlZHVjZSl7KiwqOjphZnRlcnthbmltYXRpb246bm9uZSFpbXBvcnRh',
'bnR9fQoudGFuayBzdmd7aGVpZ2h0OjE1MHB4fS5nNXtncmlkLXRlbXBsYXRlLWNvbHVtbnM6cmVw',
'ZWF0KDUsbWlubWF4KDAsMWZyKSl9Ci5tb250aHN7ZGlzcGxheTpncmlkO2dyaWQtdGVtcGxhdGUt',
'Y29sdW1uczpyZXBlYXQoMTIsbWlubWF4KDAsMWZyKSk7Z2FwOjRweDthbGlnbi1pdGVtczplbmQ7',
'aGVpZ2h0OjE5MHB4O2RpcmVjdGlvbjpsdHJ9Ci5tb250aHM+ZGl2e2Rpc3BsYXk6ZmxleDtmbGV4',
'LWRpcmVjdGlvbjpjb2x1bW47anVzdGlmeS1jb250ZW50OmVuZDthbGlnbi1pdGVtczpjZW50ZXI7',
'aGVpZ2h0OjEwMCU7Zm9udC1zaXplOjEwcHg7Y29sb3I6dmFyKC0tbXV0KX0KLm1vbnRocy5kZW5z',
'ZSBpe3dpZHRoOjNweH0ubW9udGhzLmRlbnNlIHB7Z2FwOjFweH0ucGZiYXIgbGFiZWx7Zm9udC1z',
'aXplOjEzcHh9Ci5tb250aHMgcHtkaXNwbGF5OmZsZXg7Z2FwOjJweDthbGlnbi1pdGVtczplbmQ7',
'bWFyZ2luOjA7aGVpZ2h0OjE2NXB4fS5tb250aHMgaXt3aWR0aDo4cHg7Ym9yZGVyLXJhZGl1czoz',
'cHggM3B4IDAgMDtkaXNwbGF5OmJsb2NrfQouYW5pbSAubW9udGhzIGl7YW5pbWF0aW9uOnVwIDFz',
'IGN1YmljLWJlemllciguMiwuOCwuMiwxKSBib3RoO3RyYW5zZm9ybS1vcmlnaW46Ym90dG9tfUBr',
'ZXlmcmFtZXMgdXB7ZnJvbXt0cmFuc2Zvcm06c2NhbGVZKDApfX0KLnBpbGwud2Fybntjb2xvcjoj',
'Yjc3OTFmfXRkLndyYXB7d2hpdGUtc3BhY2U6bm9ybWFsO21pbi13aWR0aDoxOTBweH10ZCBidXR0',
'b24uYnRue3BhZGRpbmc6MnB4IDEwcHh9Ci5mb3Jte2Rpc3BsYXk6Z3JpZDtncmlkLXRlbXBsYXRl',
'LWNvbHVtbnM6cmVwZWF0KGF1dG8tZml0LG1pbm1heCgxOTBweCwxZnIpKTtnYXA6MTBweH0KQG1l',
'ZGlhKG1heC13aWR0aDo5MDBweCl7Lmc1e2dyaWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoMixt',
'aW5tYXgoMCwxZnIpKX19Cmh0bWxbZGlyPSJsdHIiXSBib2R5LGh0bWxbZGlyPSJsdHIiXSAuYXBw',
'LGh0bWxbZGlyPSJsdHIiXSBkaWFsb2d7ZGlyZWN0aW9uOmx0cn0KdGgsdGR7dGV4dC1hbGlnbjpz',
'dGFydH1odG1sW2Rpcj0ibHRyIl0gLmFuaW0gLmJhcnt0cmFuc2Zvcm0tb3JpZ2luOmxlZnR9Ci5s',
'b2dvIGltZ3t3aWR0aDo0MHB4O2hlaWdodDo0MHB4O29iamVjdC1maXQ6Y29udGFpbjtiYWNrZ3Jv',
'dW5kOiNmZmY7Ym9yZGVyLXJhZGl1czo5cHg7cGFkZGluZzozcHg7ZmxleDpub25lfS5sb2dvIHNw',
'YW57Zm9udC1zaXplOjE2cHg7bGluZS1oZWlnaHQ6MS4zfQoucGFwZXJ7YmFja2dyb3VuZDojZmZm',
'O2NvbG9yOiMxMTE7Ym9yZGVyLXJhZGl1czoxMnB4O3BhZGRpbmc6MTZweDtib3JkZXI6MXB4IHNv',
'bGlkIHZhcigtLWxpbmUpO292ZXJmbG93LXg6YXV0b30KLnBhcGVyIC5waHtkaXNwbGF5OmZsZXg7',
'anVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW47YWxpZ24taXRlbXM6Y2VudGVyO2dhcDoxMnB4',
'O2JvcmRlci1ib3R0b206MnB4IHNvbGlkICMxMTE7cGFkZGluZy1ib3R0b206OHB4fS5wYXBlciAu',
'cGggaW1ne21heC1oZWlnaHQ6NjBweDttYXgtd2lkdGg6MTYwcHh9Ci5wYXBlciBoM3ttYXJnaW46',
'MTRweCAwIDZweDtmb250LXNpemU6MTRweH0ucGFwZXIgdGFibGV7d2hpdGUtc3BhY2U6bm9ybWFs',
'O2ZvbnQtc2l6ZToxMnB4fS5wYXBlciB0aCwucGFwZXIgdGR7Ym9yZGVyOjFweCBzb2xpZCAjOTk5',
'O3BhZGRpbmc6NHB4IDZweDtjb2xvcjojMTExfS5wYXBlciB0aHtiYWNrZ3JvdW5kOiNlZWV9Ci5w',
'YXBlciB0Ym9keSB0cjpob3ZlcntiYWNrZ3JvdW5kOm5vbmV9LnBhcGVyIC5zaWdue2Rpc3BsYXk6',
'ZmxleDtqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2VlbjtnYXA6MTZweDttYXJnaW4tdG9wOjMw',
'cHg7ZmxleC13cmFwOndyYXB9LnBhcGVyIC5zaWduIGRpdntmbGV4OjE7bWluLXdpZHRoOjE1MHB4',
'O2JvcmRlci10b3A6MXB4IHNvbGlkICMxMTE7cGFkZGluZy10b3A6NHB4fQojcHJpbnR7ZGlzcGxh',
'eTpub25lfQpAbWVkaWEgcHJpbnR7QHBhZ2V7c2l6ZTpBNCBsYW5kc2NhcGU7bWFyZ2luOjEwbW19',
'aHRtbCxib2R5e2JhY2tncm91bmQ6I2ZmZiFpbXBvcnRhbnR9LmFwcCxkaWFsb2csI3RvYXN0e2Rp',
'c3BsYXk6bm9uZSFpbXBvcnRhbnR9I3ByaW50e2Rpc3BsYXk6YmxvY2t9I3ByaW50IC5wYXBlcnti',
'b3JkZXI6MDtwYWRkaW5nOjA7b3ZlcmZsb3c6dmlzaWJsZX0jcHJpbnQgdHJ7YnJlYWstaW5zaWRl',
'OmF2b2lkfSNwcmludCB0aGVhZHtkaXNwbGF5OnRhYmxlLWhlYWRlci1ncm91cH19CmRpYWxvZy53',
'aWRle3dpZHRoOm1pbig5NjBweCw5NnZ3KTttYXgtaGVpZ2h0Ojkydmg7b3ZlcmZsb3c6YXV0b30u',
'cGFwZXIgLmNpe21heC13aWR0aDoxMTBweDttYXgtaGVpZ2h0Ojg0cHg7Ym9yZGVyLXJhZGl1czo0',
'cHh9LnBhcGVyIC5zaWdue21hcmdpbi10b3A6NTZweH0KCi8qIHNvbGFyLWZhcm0gYmFja2dyb3Vu',
'ZDogc3VuIHJpc2VzIGFuZCBzZXRzIG9uIGEgbG9vcCAqLwojc2t5e3Bvc2l0aW9uOmZpeGVkO2lu',
'c2V0OjA7ei1pbmRleDotMTtwb2ludGVyLWV2ZW50czpub25lO292ZXJmbG93OmhpZGRlbjtiYWNr',
'Z3JvdW5kOiMwYTEzMzB9CiNza3kgc3Zne3dpZHRoOjEwMCU7aGVpZ2h0OjEwMCU7ZGlzcGxheTpi',
'bG9ja30KI3NreTo6YWZ0ZXJ7Y29udGVudDoiIjtwb3NpdGlvbjphYnNvbHV0ZTtpbnNldDowO2Jh',
'Y2tncm91bmQ6bGluZWFyLWdyYWRpZW50KDE4MGRlZyxjb2xvci1taXgoaW4gc3JnYix2YXIoLS1i',
'ZykgdmFyKC0tdjEsOCUpLHRyYW5zcGFyZW50KSxjb2xvci1taXgoaW4gc3JnYix2YXIoLS1iZykg',
'dmFyKC0tdjIsMzAlKSx0cmFuc3BhcmVudCkpfQpib2R5Om5vdCguc2t5KSAjc2t5e2Rpc3BsYXk6',
'bm9uZX0KYm9keS5za3kgLmNhcmR7YmFja2dyb3VuZDpjb2xvci1taXgoaW4gc3JnYix2YXIoLS1j',
'YXJkKSB2YXIoLS1jbyw4NCUpLHRyYW5zcGFyZW50KTstd2Via2l0LWJhY2tkcm9wLWZpbHRlcjpi',
'bHVyKDZweCk7YmFja2Ryb3AtZmlsdGVyOmJsdXIoNnB4KX0KYm9keS5za3kgbWFpbj4jdmlldz5o',
'ZWFkZXJ7YmFja2dyb3VuZDpjb2xvci1taXgoaW4gc3JnYix2YXIoLS1jYXJkKSA3OCUsdHJhbnNw',
'YXJlbnQpOy13ZWJraXQtYmFja2Ryb3AtZmlsdGVyOmJsdXIoOHB4KTtiYWNrZHJvcC1maWx0ZXI6',
'Ymx1cig4cHgpO3BhZGRpbmc6OHB4IDE0cHg7Ym9yZGVyLXJhZGl1czoxNHB4O2JvcmRlcjoxcHgg',
'c29saWQgdmFyKC0tbGluZSl9CiNza3kgLmwtZGF5e29wYWNpdHk6MTthbmltYXRpb246c2t5RGF5',
'IDkwcyBsaW5lYXIgaW5maW5pdGV9I3NreSAubC13YXJte29wYWNpdHk6MDthbmltYXRpb246c2t5',
'V2FybSA5MHMgbGluZWFyIGluZmluaXRlfSNza3kgLnN0YXJze29wYWNpdHk6MDthbmltYXRpb246',
'c2t5U3RhcnMgOTBzIGxpbmVhciBpbmZpbml0ZX0KI3NreSAuc3Vue3RyYW5zZm9ybTp0cmFuc2xh',
'dGUoNTAwcHgsMTEwcHgpO2FuaW1hdGlvbjpzdW5Nb3ZlIDkwcyBsaW5lYXIgaW5maW5pdGV9I3Nr',
'eSAuc3Vud3tvcGFjaXR5OjA7YW5pbWF0aW9uOnN1bldhcm0gOTBzIGxpbmVhciBpbmZpbml0ZX0j',
'c2t5IC5tb29ue3RyYW5zZm9ybTp0cmFuc2xhdGUoNTAwcHgsODYwcHgpO2FuaW1hdGlvbjptb29u',
'TW92ZSA5MHMgbGluZWFyIGluZmluaXRlfQojc2t5IC5wYW5lbHN7ZmlsdGVyOmJyaWdodG5lc3Mo',
'MS4xNSk7YW5pbWF0aW9uOnBhbmVsVG9uZSA5MHMgbGluZWFyIGluZmluaXRlfSNza3kgLmhnbG93',
'e29wYWNpdHk6MDthbmltYXRpb246c2t5V2FybSA5MHMgbGluZWFyIGluZmluaXRlfSNza3kgLmNs',
'b3Vkc3tvcGFjaXR5Oi41NTthbmltYXRpb246Y2xvdWRUb25lIDkwcyBsaW5lYXIgaW5maW5pdGV9',
'CiNza3kgLmNse2FuaW1hdGlvbjpkcmlmdCAxNDBzIGxpbmVhciBpbmZpbml0ZX0jc2t5IC5jbDJ7',
'YW5pbWF0aW9uLWR1cmF0aW9uOjIwMHM7YW5pbWF0aW9uLWRlbGF5Oi05MHN9I3NreSAuY2wze2Fu',
'aW1hdGlvbi1kdXJhdGlvbjoxNzBzO2FuaW1hdGlvbi1kZWxheTotNDBzfUBrZXlmcmFtZXMgZHJp',
'ZnR7ZnJvbXt0cmFuc2Zvcm06dHJhbnNsYXRlWCgtMzAwcHgpfXRve3RyYW5zZm9ybTp0cmFuc2xh',
'dGVYKDEzMDBweCl9fQojc2t5IC50d3thbmltYXRpb246dHcgM3MgZWFzZS1pbi1vdXQgaW5maW5p',
'dGUgYWx0ZXJuYXRlfUBrZXlmcmFtZXMgdHd7ZnJvbXtvcGFjaXR5Oi4zNX10b3tvcGFjaXR5OjF9',
'fQpAa2V5ZnJhbWVzIHN1bk1vdmV7MC4wMCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgxMTBweCwyODFw',
'eCl9Mi4wOCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgxMzdweCwyNDNweCl9NC4xNyV7dHJhbnNmb3Jt',
'OnRyYW5zbGF0ZSgxNzFweCwyMDhweCl9Ni4yNSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgyMDlweCwx',
'NzdweCl9OC4zMyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgyNTNweCwxNTBweCl9MTAuNDIle3RyYW5z',
'Zm9ybTp0cmFuc2xhdGUoMzAxcHgsMTI3cHgpfTEyLjUwJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDM1',
'M3B4LDExMHB4KX0xNC41OCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg0MDdweCw5OHB4KX0xNi42NyV7',
'dHJhbnNmb3JtOnRyYW5zbGF0ZSg0NjNweCw5MXB4KX0xOC43NSV7dHJhbnNmb3JtOnRyYW5zbGF0',
'ZSg1MTlweCw5MHB4KX0yMC44MyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg1NzVweCw5NXB4KX0yMi45',
'MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg2MjlweCwxMDVweCl9MjUuMDAle3RyYW5zZm9ybTp0cmFu',
'c2xhdGUoNjgycHgsMTIxcHgpfTI3LjA4JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDczMXB4LDE0MnB4',
'KX0yOS4xNyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg3NzZweCwxNjdweCl9MzEuMjUle3RyYW5zZm9y',
'bTp0cmFuc2xhdGUoODE3cHgsMTk3cHgpfTMzLjMzJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDg1MnB4',
'LDIzMXB4KX0zNS40MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4ODFweCwyNjhweCl9MzcuNTAle3Ry',
'YW5zZm9ybTp0cmFuc2xhdGUoOTA0cHgsMzA3cHgpfTM5LjU4JXt0cmFuc2Zvcm06dHJhbnNsYXRl',
'KDkyMHB4LDM0OXB4KX00MS42NyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MjhweCwzOTFweCl9NDMu',
'NzUle3RyYW5zZm9ybTp0cmFuc2xhdGUoOTMwcHgsNDM0cHgpfTQ1LjgzJXt0cmFuc2Zvcm06dHJh',
'bnNsYXRlKDkyM3B4LDQ3N3B4KX00Ny45MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MTBweCw1MTlw',
'eCl9NTAuMDAle3RyYW5zZm9ybTp0cmFuc2xhdGUoODkwcHgsNTU5cHgpfTUyLjA4JXt0cmFuc2Zv',
'cm06dHJhbnNsYXRlKDg2M3B4LDU5N3B4KX01NC4xNyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4Mjlw',
'eCw2MzJweCl9NTYuMjUle3RyYW5zZm9ybTp0cmFuc2xhdGUoNzkxcHgsNjYzcHgpfTU4LjMzJXt0',
'cmFuc2Zvcm06dHJhbnNsYXRlKDc0N3B4LDY5MHB4KX02MC40MiV7dHJhbnNmb3JtOnRyYW5zbGF0',
'ZSg2OTlweCw3MTNweCl9NjIuNTAle3RyYW5zZm9ybTp0cmFuc2xhdGUoNjQ3cHgsNzMwcHgpfTY0',
'LjU4JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDU5M3B4LDc0MnB4KX02Ni42NyV7dHJhbnNmb3JtOnRy',
'YW5zbGF0ZSg1MzdweCw3NDlweCl9NjguNzUle3RyYW5zZm9ybTp0cmFuc2xhdGUoNDgxcHgsNzUw',
'cHgpfTcwLjgzJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDQyNXB4LDc0NXB4KX03Mi45MiV7dHJhbnNm',
'b3JtOnRyYW5zbGF0ZSgzNzFweCw3MzVweCl9NzUuMDAle3RyYW5zZm9ybTp0cmFuc2xhdGUoMzE4',
'cHgsNzE5cHgpfTc3LjA4JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDI2OXB4LDY5OHB4KX03OS4xNyV7',
'dHJhbnNmb3JtOnRyYW5zbGF0ZSgyMjRweCw2NzNweCl9ODEuMjUle3RyYW5zZm9ybTp0cmFuc2xh',
'dGUoMTgzcHgsNjQzcHgpfTgzLjMzJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDE0OHB4LDYwOXB4KX04',
'NS40MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgxMTlweCw1NzJweCl9ODcuNTAle3RyYW5zZm9ybTp0',
'cmFuc2xhdGUoOTZweCw1MzNweCl9ODkuNTgle3RyYW5zZm9ybTp0cmFuc2xhdGUoODBweCw0OTFw',
'eCl9OTEuNjcle3RyYW5zZm9ybTp0cmFuc2xhdGUoNzJweCw0NDlweCl9OTMuNzUle3RyYW5zZm9y',
'bTp0cmFuc2xhdGUoNzBweCw0MDZweCl9OTUuODMle3RyYW5zZm9ybTp0cmFuc2xhdGUoNzdweCwz',
'NjNweCl9OTcuOTIle3RyYW5zZm9ybTp0cmFuc2xhdGUoOTBweCwzMjFweCl9MTAwLjAwJXt0cmFu',
'c2Zvcm06dHJhbnNsYXRlKDExMHB4LDI4MXB4KX19QGtleWZyYW1lcyBtb29uTW92ZXswLjAwJXt0',
'cmFuc2Zvcm06dHJhbnNsYXRlKDg5MHB4LDU1OXB4KX0yLjA4JXt0cmFuc2Zvcm06dHJhbnNsYXRl',
'KDg2M3B4LDU5N3B4KX00LjE3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDgyOXB4LDYzMnB4KX02LjI1',
'JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDc5MXB4LDY2M3B4KX04LjMzJXt0cmFuc2Zvcm06dHJhbnNs',
'YXRlKDc0N3B4LDY5MHB4KX0xMC40MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg2OTlweCw3MTNweCl9',
'MTIuNTAle3RyYW5zZm9ybTp0cmFuc2xhdGUoNjQ3cHgsNzMwcHgpfTE0LjU4JXt0cmFuc2Zvcm06',
'dHJhbnNsYXRlKDU5M3B4LDc0MnB4KX0xNi42NyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg1MzdweCw3',
'NDlweCl9MTguNzUle3RyYW5zZm9ybTp0cmFuc2xhdGUoNDgxcHgsNzUwcHgpfTIwLjgzJXt0cmFu',
'c2Zvcm06dHJhbnNsYXRlKDQyNXB4LDc0NXB4KX0yMi45MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgz',
'NzFweCw3MzVweCl9MjUuMDAle3RyYW5zZm9ybTp0cmFuc2xhdGUoMzE4cHgsNzE5cHgpfTI3LjA4',
'JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDI2OXB4LDY5OHB4KX0yOS4xNyV7dHJhbnNmb3JtOnRyYW5z',
'bGF0ZSgyMjRweCw2NzNweCl9MzEuMjUle3RyYW5zZm9ybTp0cmFuc2xhdGUoMTgzcHgsNjQzcHgp',
'fTMzLjMzJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDE0OHB4LDYwOXB4KX0zNS40MiV7dHJhbnNmb3Jt',
'OnRyYW5zbGF0ZSgxMTlweCw1NzJweCl9MzcuNTAle3RyYW5zZm9ybTp0cmFuc2xhdGUoOTZweCw1',
'MzNweCl9MzkuNTgle3RyYW5zZm9ybTp0cmFuc2xhdGUoODBweCw0OTFweCl9NDEuNjcle3RyYW5z',
'Zm9ybTp0cmFuc2xhdGUoNzJweCw0NDlweCl9NDMuNzUle3RyYW5zZm9ybTp0cmFuc2xhdGUoNzBw',
'eCw0MDZweCl9NDUuODMle3RyYW5zZm9ybTp0cmFuc2xhdGUoNzdweCwzNjNweCl9NDcuOTIle3Ry',
'YW5zZm9ybTp0cmFuc2xhdGUoOTBweCwzMjFweCl9NTAuMDAle3RyYW5zZm9ybTp0cmFuc2xhdGUo',
'MTEwcHgsMjgxcHgpfTUyLjA4JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDEzN3B4LDI0M3B4KX01NC4x',
'NyV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgxNzFweCwyMDhweCl9NTYuMjUle3RyYW5zZm9ybTp0cmFu',
'c2xhdGUoMjA5cHgsMTc3cHgpfTU4LjMzJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDI1M3B4LDE1MHB4',
'KX02MC40MiV7dHJhbnNmb3JtOnRyYW5zbGF0ZSgzMDFweCwxMjdweCl9NjIuNTAle3RyYW5zZm9y',
'bTp0cmFuc2xhdGUoMzUzcHgsMTEwcHgpfTY0LjU4JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDQwN3B4',
'LDk4cHgpfTY2LjY3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDQ2M3B4LDkxcHgpfTY4Ljc1JXt0cmFu',
'c2Zvcm06dHJhbnNsYXRlKDUxOXB4LDkwcHgpfTcwLjgzJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDU3',
'NXB4LDk1cHgpfTcyLjkyJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDYyOXB4LDEwNXB4KX03NS4wMCV7',
'dHJhbnNmb3JtOnRyYW5zbGF0ZSg2ODJweCwxMjFweCl9NzcuMDgle3RyYW5zZm9ybTp0cmFuc2xh',
'dGUoNzMxcHgsMTQycHgpfTc5LjE3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDc3NnB4LDE2N3B4KX04',
'MS4yNSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg4MTdweCwxOTdweCl9ODMuMzMle3RyYW5zZm9ybTp0',
'cmFuc2xhdGUoODUycHgsMjMxcHgpfTg1LjQyJXt0cmFuc2Zvcm06dHJhbnNsYXRlKDg4MXB4LDI2',
'OHB4KX04Ny41MCV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MDRweCwzMDdweCl9ODkuNTgle3RyYW5z',
'Zm9ybTp0cmFuc2xhdGUoOTIwcHgsMzQ5cHgpfTkxLjY3JXt0cmFuc2Zvcm06dHJhbnNsYXRlKDky',
'OHB4LDM5MXB4KX05My43NSV7dHJhbnNmb3JtOnRyYW5zbGF0ZSg5MzBweCw0MzRweCl9OTUuODMl',
'e3RyYW5zZm9ybTp0cmFuc2xhdGUoOTIzcHgsNDc3cHgpfTk3LjkyJXt0cmFuc2Zvcm06dHJhbnNs',
'YXRlKDkxMHB4LDUxOXB4KX0xMDAuMDAle3RyYW5zZm9ybTp0cmFuc2xhdGUoODkwcHgsNTU5cHgp',
'fX1Aa2V5ZnJhbWVzIHNreURheXswLjAwJXtvcGFjaXR5OjEuMDB9Mi4wOCV7b3BhY2l0eToxLjAw',
'fTQuMTcle29wYWNpdHk6MS4wMH02LjI1JXtvcGFjaXR5OjEuMDB9OC4zMyV7b3BhY2l0eToxLjAw',
'fTEwLjQyJXtvcGFjaXR5OjEuMDB9MTIuNTAle29wYWNpdHk6MS4wMH0xNC41OCV7b3BhY2l0eTox',
'LjAwfTE2LjY3JXtvcGFjaXR5OjEuMDB9MTguNzUle29wYWNpdHk6MS4wMH0yMC44MyV7b3BhY2l0',
'eToxLjAwfTIyLjkyJXtvcGFjaXR5OjEuMDB9MjUuMDAle29wYWNpdHk6MS4wMH0yNy4wOCV7b3Bh',
'Y2l0eToxLjAwfTI5LjE3JXtvcGFjaXR5OjEuMDB9MzEuMjUle29wYWNpdHk6MS4wMH0zMy4zMyV7',
'b3BhY2l0eToxLjAwfTM1LjQyJXtvcGFjaXR5OjEuMDB9MzcuNTAle29wYWNpdHk6MS4wMH0zOS41',
'OCV7b3BhY2l0eTowLjgxfTQxLjY3JXtvcGFjaXR5OjAuNDN9NDMuNzUle29wYWNpdHk6MC4wNX00',
'NS44MyV7b3BhY2l0eTowLjAwfTQ3LjkyJXtvcGFjaXR5OjAuMDB9NTAuMDAle29wYWNpdHk6MC4w',
'MH01Mi4wOCV7b3BhY2l0eTowLjAwfTU0LjE3JXtvcGFjaXR5OjAuMDB9NTYuMjUle29wYWNpdHk6',
'MC4wMH01OC4zMyV7b3BhY2l0eTowLjAwfTYwLjQyJXtvcGFjaXR5OjAuMDB9NjIuNTAle29wYWNp',
'dHk6MC4wMH02NC41OCV7b3BhY2l0eTowLjAwfTY2LjY3JXtvcGFjaXR5OjAuMDB9NjguNzUle29w',
'YWNpdHk6MC4wMH03MC44MyV7b3BhY2l0eTowLjAwfTcyLjkyJXtvcGFjaXR5OjAuMDB9NzUuMDAl',
'e29wYWNpdHk6MC4wMH03Ny4wOCV7b3BhY2l0eTowLjAwfTc5LjE3JXtvcGFjaXR5OjAuMDB9ODEu',
'MjUle29wYWNpdHk6MC4wMH04My4zMyV7b3BhY2l0eTowLjAwfTg1LjQyJXtvcGFjaXR5OjAuMDB9',
'ODcuNTAle29wYWNpdHk6MC4wMH04OS41OCV7b3BhY2l0eTowLjAwfTkxLjY3JXtvcGFjaXR5OjAu',
'MDB9OTMuNzUle29wYWNpdHk6MC4zMH05NS44MyV7b3BhY2l0eTowLjY5fTk3LjkyJXtvcGFjaXR5',
'OjEuMDB9MTAwLjAwJXtvcGFjaXR5OjEuMDB9fUBrZXlmcmFtZXMgc2t5V2FybXswLjAwJXtvcGFj',
'aXR5OjAuMDB9Mi4wOCV7b3BhY2l0eTowLjAwfTQuMTcle29wYWNpdHk6MC4wMH02LjI1JXtvcGFj',
'aXR5OjAuMDB9OC4zMyV7b3BhY2l0eTowLjAwfTEwLjQyJXtvcGFjaXR5OjAuMDB9MTIuNTAle29w',
'YWNpdHk6MC4wMH0xNC41OCV7b3BhY2l0eTowLjAwfTE2LjY3JXtvcGFjaXR5OjAuMDB9MTguNzUl',
'e29wYWNpdHk6MC4wMH0yMC44MyV7b3BhY2l0eTowLjAwfTIyLjkyJXtvcGFjaXR5OjAuMDB9MjUu',
'MDAle29wYWNpdHk6MC4wMH0yNy4wOCV7b3BhY2l0eTowLjAwfTI5LjE3JXtvcGFjaXR5OjAuMDB9',
'MzEuMjUle29wYWNpdHk6MC4wMH0zMy4zMyV7b3BhY2l0eTowLjAwfTM1LjQyJXtvcGFjaXR5OjAu',
'MDB9MzcuNTAle29wYWNpdHk6MC4wMH0zOS41OCV7b3BhY2l0eTowLjIwfTQxLjY3JXtvcGFjaXR5',
'OjAuNjF9NDMuNzUle29wYWNpdHk6MC44OH00NS44MyV7b3BhY2l0eTowLjQ2fTQ3LjkyJXtvcGFj',
'aXR5OjAuMDZ9NTAuMDAle29wYWNpdHk6MC4wMH01Mi4wOCV7b3BhY2l0eTowLjAwfTU0LjE3JXtv',
'cGFjaXR5OjAuMDB9NTYuMjUle29wYWNpdHk6MC4wMH01OC4zMyV7b3BhY2l0eTowLjAwfTYwLjQy',
'JXtvcGFjaXR5OjAuMDB9NjIuNTAle29wYWNpdHk6MC4wMH02NC41OCV7b3BhY2l0eTowLjAwfTY2',
'LjY3JXtvcGFjaXR5OjAuMDB9NjguNzUle29wYWNpdHk6MC4wMH03MC44MyV7b3BhY2l0eTowLjAw',
'fTcyLjkyJXtvcGFjaXR5OjAuMDB9NzUuMDAle29wYWNpdHk6MC4wMH03Ny4wOCV7b3BhY2l0eTow',
'LjAwfTc5LjE3JXtvcGFjaXR5OjAuMDB9ODEuMjUle29wYWNpdHk6MC4wMH04My4zMyV7b3BhY2l0',
'eTowLjAwfTg1LjQyJXtvcGFjaXR5OjAuMDB9ODcuNTAle29wYWNpdHk6MC4wMH04OS41OCV7b3Bh',
'Y2l0eTowLjMzfTkxLjY3JXtvcGFjaXR5OjAuNzR9OTMuNzUle29wYWNpdHk6MC43NX05NS44MyV7',
'b3BhY2l0eTowLjM0fTk3LjkyJXtvcGFjaXR5OjAuMDB9MTAwLjAwJXtvcGFjaXR5OjAuMDB9fUBr',
'ZXlmcmFtZXMgc3VuV2FybXswLjAwJXtvcGFjaXR5OjAuMjN9Mi4wOCV7b3BhY2l0eTowLjAyfTQu',
'MTcle29wYWNpdHk6MC4wMH02LjI1JXtvcGFjaXR5OjAuMDB9OC4zMyV7b3BhY2l0eTowLjAwfTEw',
'LjQyJXtvcGFjaXR5OjAuMDB9MTIuNTAle29wYWNpdHk6MC4wMH0xNC41OCV7b3BhY2l0eTowLjAw',
'fTE2LjY3JXtvcGFjaXR5OjAuMDB9MTguNzUle29wYWNpdHk6MC4wMH0yMC44MyV7b3BhY2l0eTow',
'LjAwfTIyLjkyJXtvcGFjaXR5OjAuMDB9MjUuMDAle29wYWNpdHk6MC4wMH0yNy4wOCV7b3BhY2l0',
'eTowLjAwfTI5LjE3JXtvcGFjaXR5OjAuMDB9MzEuMjUle29wYWNpdHk6MC4wMH0zMy4zMyV7b3Bh',
'Y2l0eTowLjAwfTM1LjQyJXtvcGFjaXR5OjAuMTZ9MzcuNTAle29wYWNpdHk6MC4zOH0zOS41OCV7',
'b3BhY2l0eTowLjYxfTQxLjY3JXtvcGFjaXR5OjAuODR9NDMuNzUle29wYWNpdHk6MS4wMH00NS44',
'MyV7b3BhY2l0eToxLjAwfTQ3LjkyJXtvcGFjaXR5OjEuMDB9NTAuMDAle29wYWNpdHk6MS4wMH01',
'Mi4wOCV7b3BhY2l0eToxLjAwfTU0LjE3JXtvcGFjaXR5OjEuMDB9NTYuMjUle29wYWNpdHk6MS4w',
'MH01OC4zMyV7b3BhY2l0eToxLjAwfTYwLjQyJXtvcGFjaXR5OjEuMDB9NjIuNTAle29wYWNpdHk6',
'MS4wMH02NC41OCV7b3BhY2l0eToxLjAwfTY2LjY3JXtvcGFjaXR5OjEuMDB9NjguNzUle29wYWNp',
'dHk6MS4wMH03MC44MyV7b3BhY2l0eToxLjAwfTcyLjkyJXtvcGFjaXR5OjEuMDB9NzUuMDAle29w',
'YWNpdHk6MS4wMH03Ny4wOCV7b3BhY2l0eToxLjAwfTc5LjE3JXtvcGFjaXR5OjEuMDB9ODEuMjUl',
'e29wYWNpdHk6MS4wMH04My4zMyV7b3BhY2l0eToxLjAwfTg1LjQyJXtvcGFjaXR5OjEuMDB9ODcu',
'NTAle29wYWNpdHk6MS4wMH04OS41OCV7b3BhY2l0eToxLjAwfTkxLjY3JXtvcGFjaXR5OjEuMDB9',
'OTMuNzUle29wYWNpdHk6MC45Mn05NS44MyV7b3BhY2l0eTowLjY4fTk3LjkyJXtvcGFjaXR5OjAu',
'NDV9MTAwLjAwJXtvcGFjaXR5OjAuMjN9fUBrZXlmcmFtZXMgc2t5U3RhcnN7MC4wMCV7b3BhY2l0',
'eTowLjAwfTIuMDgle29wYWNpdHk6MC4wMH00LjE3JXtvcGFjaXR5OjAuMDB9Ni4yNSV7b3BhY2l0',
'eTowLjAwfTguMzMle29wYWNpdHk6MC4wMH0xMC40MiV7b3BhY2l0eTowLjAwfTEyLjUwJXtvcGFj',
'aXR5OjAuMDB9MTQuNTgle29wYWNpdHk6MC4wMH0xNi42NyV7b3BhY2l0eTowLjAwfTE4Ljc1JXtv',
'cGFjaXR5OjAuMDB9MjAuODMle29wYWNpdHk6MC4wMH0yMi45MiV7b3BhY2l0eTowLjAwfTI1LjAw',
'JXtvcGFjaXR5OjAuMDB9MjcuMDgle29wYWNpdHk6MC4wMH0yOS4xNyV7b3BhY2l0eTowLjAwfTMx',
'LjI1JXtvcGFjaXR5OjAuMDB9MzMuMzMle29wYWNpdHk6MC4wMH0zNS40MiV7b3BhY2l0eTowLjAw',
'fTM3LjUwJXtvcGFjaXR5OjAuMDB9MzkuNTgle29wYWNpdHk6MC4wMH00MS42NyV7b3BhY2l0eTow',
'LjAwfTQzLjc1JXtvcGFjaXR5OjAuMDB9NDUuODMle29wYWNpdHk6MC40MX00Ny45MiV7b3BhY2l0',
'eTowLjg0fTUwLjAwJXtvcGFjaXR5OjEuMDB9NTIuMDgle29wYWNpdHk6MS4wMH01NC4xNyV7b3Bh',
'Y2l0eToxLjAwfTU2LjI1JXtvcGFjaXR5OjEuMDB9NTguMzMle29wYWNpdHk6MS4wMH02MC40MiV7',
'b3BhY2l0eToxLjAwfTYyLjUwJXtvcGFjaXR5OjEuMDB9NjQuNTgle29wYWNpdHk6MS4wMH02Ni42',
'NyV7b3BhY2l0eToxLjAwfTY4Ljc1JXtvcGFjaXR5OjEuMDB9NzAuODMle29wYWNpdHk6MS4wMH03',
'Mi45MiV7b3BhY2l0eToxLjAwfTc1LjAwJXtvcGFjaXR5OjEuMDB9NzcuMDgle29wYWNpdHk6MS4w',
'MH03OS4xNyV7b3BhY2l0eToxLjAwfTgxLjI1JXtvcGFjaXR5OjEuMDB9ODMuMzMle29wYWNpdHk6',
'MS4wMH04NS40MiV7b3BhY2l0eToxLjAwfTg3LjUwJXtvcGFjaXR5OjAuOTd9ODkuNTgle29wYWNp',
'dHk6MC41NX05MS42NyV7b3BhY2l0eTowLjEyfTkzLjc1JXtvcGFjaXR5OjAuMDB9OTUuODMle29w',
'YWNpdHk6MC4wMH05Ny45MiV7b3BhY2l0eTowLjAwfTEwMC4wMCV7b3BhY2l0eTowLjAwfX1Aa2V5',
'ZnJhbWVzIHBhbmVsVG9uZXswLjAwJXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX0yLjA4JXtmaWx0',
'ZXI6YnJpZ2h0bmVzcygxLjIwKX00LjE3JXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX02LjI1JXtm',
'aWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX04LjMzJXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX0xMC40',
'MiV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9MTIuNTAle2ZpbHRlcjpicmlnaHRuZXNzKDEuMjAp',
'fTE0LjU4JXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX0xNi42NyV7ZmlsdGVyOmJyaWdodG5lc3Mo',
'MS4yMCl9MTguNzUle2ZpbHRlcjpicmlnaHRuZXNzKDEuMjApfTIwLjgzJXtmaWx0ZXI6YnJpZ2h0',
'bmVzcygxLjIwKX0yMi45MiV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9MjUuMDAle2ZpbHRlcjpi',
'cmlnaHRuZXNzKDEuMjApfTI3LjA4JXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX0yOS4xNyV7Zmls',
'dGVyOmJyaWdodG5lc3MoMS4yMCl9MzEuMjUle2ZpbHRlcjpicmlnaHRuZXNzKDEuMjApfTMzLjMz',
'JXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX0zNS40MiV7ZmlsdGVyOmJyaWdodG5lc3MoMS4yMCl9',
'MzcuNTAle2ZpbHRlcjpicmlnaHRuZXNzKDEuMTkpfTM5LjU4JXtmaWx0ZXI6YnJpZ2h0bmVzcygw',
'Ljk3KX00MS42NyV7ZmlsdGVyOmJyaWdodG5lc3MoMC43NCl9NDMuNzUle2ZpbHRlcjpicmlnaHRu',
'ZXNzKDAuNTIpfTQ1LjgzJXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX00Ny45MiV7ZmlsdGVyOmJy',
'aWdodG5lc3MoMC40Mil9NTAuMDAle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTUyLjA4JXtmaWx0',
'ZXI6YnJpZ2h0bmVzcygwLjQyKX01NC4xNyV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9NTYuMjUl',
'e2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTU4LjMzJXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX02',
'MC40MiV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9NjIuNTAle2ZpbHRlcjpicmlnaHRuZXNzKDAu',
'NDIpfTY0LjU4JXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX02Ni42NyV7ZmlsdGVyOmJyaWdodG5l',
'c3MoMC40Mil9NjguNzUle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTcwLjgzJXtmaWx0ZXI6YnJp',
'Z2h0bmVzcygwLjQyKX03Mi45MiV7ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9NzUuMDAle2ZpbHRl',
'cjpicmlnaHRuZXNzKDAuNDIpfTc3LjA4JXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX03OS4xNyV7',
'ZmlsdGVyOmJyaWdodG5lc3MoMC40Mil9ODEuMjUle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTgz',
'LjMzJXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjQyKX04NS40MiV7ZmlsdGVyOmJyaWdodG5lc3MoMC40',
'Mil9ODcuNTAle2ZpbHRlcjpicmlnaHRuZXNzKDAuNDIpfTg5LjU4JXtmaWx0ZXI6YnJpZ2h0bmVz',
'cygwLjQyKX05MS42NyV7ZmlsdGVyOmJyaWdodG5lc3MoMC40NCl9OTMuNzUle2ZpbHRlcjpicmln',
'aHRuZXNzKDAuNjcpfTk1LjgzJXtmaWx0ZXI6YnJpZ2h0bmVzcygwLjg5KX05Ny45MiV7ZmlsdGVy',
'OmJyaWdodG5lc3MoMS4xMSl9MTAwLjAwJXtmaWx0ZXI6YnJpZ2h0bmVzcygxLjIwKX19QGtleWZy',
'YW1lcyBjbG91ZFRvbmV7MC4wMCV7b3BhY2l0eTowLjYwfTIuMDgle29wYWNpdHk6MC42MH00LjE3',
'JXtvcGFjaXR5OjAuNjB9Ni4yNSV7b3BhY2l0eTowLjYwfTguMzMle29wYWNpdHk6MC42MH0xMC40',
'MiV7b3BhY2l0eTowLjYwfTEyLjUwJXtvcGFjaXR5OjAuNjB9MTQuNTgle29wYWNpdHk6MC42MH0x',
'Ni42NyV7b3BhY2l0eTowLjYwfTE4Ljc1JXtvcGFjaXR5OjAuNjB9MjAuODMle29wYWNpdHk6MC42',
'MH0yMi45MiV7b3BhY2l0eTowLjYwfTI1LjAwJXtvcGFjaXR5OjAuNjB9MjcuMDgle29wYWNpdHk6',
'MC42MH0yOS4xNyV7b3BhY2l0eTowLjYwfTMxLjI1JXtvcGFjaXR5OjAuNjB9MzMuMzMle29wYWNp',
'dHk6MC42MH0zNS40MiV7b3BhY2l0eTowLjYwfTM3LjUwJXtvcGFjaXR5OjAuNTl9MzkuNTgle29w',
'YWNpdHk6MC40N300MS42NyV7b3BhY2l0eTowLjM0fTQzLjc1JXtvcGFjaXR5OjAuMjF9NDUuODMl',
'e29wYWNpdHk6MC4xMH00Ny45MiV7b3BhY2l0eTowLjEwfTUwLjAwJXtvcGFjaXR5OjAuMTB9NTIu',
'MDgle29wYWNpdHk6MC4xMH01NC4xNyV7b3BhY2l0eTowLjEwfTU2LjI1JXtvcGFjaXR5OjAuMTB9',
'NTguMzMle29wYWNpdHk6MC4xMH02MC40MiV7b3BhY2l0eTowLjEwfTYyLjUwJXtvcGFjaXR5OjAu',
'MTB9NjQuNTgle29wYWNpdHk6MC4xMH02Ni42NyV7b3BhY2l0eTowLjEwfTY4Ljc1JXtvcGFjaXR5',
'OjAuMTB9NzAuODMle29wYWNpdHk6MC4xMH03Mi45MiV7b3BhY2l0eTowLjEwfTc1LjAwJXtvcGFj',
'aXR5OjAuMTB9NzcuMDgle29wYWNpdHk6MC4xMH03OS4xNyV7b3BhY2l0eTowLjEwfTgxLjI1JXtv',
'cGFjaXR5OjAuMTB9ODMuMzMle29wYWNpdHk6MC4xMH04NS40MiV7b3BhY2l0eTowLjEwfTg3LjUw',
'JXtvcGFjaXR5OjAuMTB9ODkuNTgle29wYWNpdHk6MC4xMH05MS42NyV7b3BhY2l0eTowLjE2fTkz',
'Ljc1JXtvcGFjaXR5OjAuMjl9OTUuODMle29wYWNpdHk6MC40Mn05Ny45MiV7b3BhY2l0eTowLjU1',
'fTEwMC4wMCV7b3BhY2l0eTowLjYwfX1AbWVkaWEocHJlZmVycy1yZWR1Y2VkLW1vdGlvbjpyZWR1',
'Y2UpeyNza3kgKnthbmltYXRpb246bm9uZSFpbXBvcnRhbnR9fQpAbWVkaWEgcHJpbnR7I3NreXtk',
'aXNwbGF5Om5vbmUhaW1wb3J0YW50fX0KYm9keS5iZ3Bob3RvICNza3kgc3Zne2Rpc3BsYXk6bm9u',
'ZX0jc2t5IC5waHtwb3NpdGlvbjphYnNvbHV0ZTtpbnNldDowO2JhY2tncm91bmQ6Y2VudGVyL2Nv',
'dmVyIG5vLXJlcGVhdDtvcGFjaXR5OjA7dHJhbnNpdGlvbjpvcGFjaXR5IDNzIGVhc2V9I3NreSAu',
'cGgub257b3BhY2l0eToxfQouYmJ1LWdhdGV7cG9zaXRpb246Zml4ZWQ7aW5zZXQ6MDt6LWluZGV4',
'OjEwMDAwMDtiYWNrZ3JvdW5kOnZhcigtLXJhaWwpO2Rpc3BsYXk6Z3JpZDtwbGFjZS1pdGVtczpj',
'ZW50ZXI7cGFkZGluZzoxNnB4O2RpcmVjdGlvbjpydGx9LmJidS1vdntiYWNrZ3JvdW5kOiMwMDBh',
'fS5iYnUtYm94e2JhY2tncm91bmQ6dmFyKC0tY2FyZCk7Y29sb3I6dmFyKC0tZmcpO2JvcmRlci1y',
'YWRpdXM6MTZweDtwYWRkaW5nOjIwcHg7d2lkdGg6bWluKDM4MHB4LDEwMCUpO2Rpc3BsYXk6Z3Jp',
'ZDtnYXA6MTJweH1AbWVkaWEgcHJpbnR7LmJidS1nYXRle2Rpc3BsYXk6bm9uZSFpbXBvcnRhbnR9',
'fQpAbWVkaWEobWluLXdpZHRoOjcwMXB4KXtuYXZ7b3ZlcmZsb3cteTphdXRvO3Njcm9sbGJhci13',
'aWR0aDp0aGlufW5hdiAuc3RhdHVze21hcmdpbi10b3A6MTJweH19CnRleHRhcmVhe2ZvbnQ6aW5o',
'ZXJpdDtiYWNrZ3JvdW5kOnZhcigtLXNvZnQpO2NvbG9yOnZhcigtLWZnKTtib3JkZXI6MXB4IHNv',
'bGlkIHZhcigtLWxpbmUpO2JvcmRlci1yYWRpdXM6MTBweDtwYWRkaW5nOjhweCAxMHB4O3dpZHRo',
'OjEwMCU7bWluLXdpZHRoOjA7cmVzaXplOnZlcnRpY2FsfXRyLmdycCB0ZHtiYWNrZ3JvdW5kOnZh',
'cigtLXNvZnQpO2ZvbnQtc2l6ZToxM3B4fQo8L3N0eWxlPgoKPHNjcmlwdD4KKGZ1bmN0aW9uKCl7',
'CmNvbnN0IFVSTF9LRVk9J3dwLXdlYmFwcC11cmwnLCBTRVNTSU9OX0tFWT0nd3Atc2Vzc2lvbics',
'IFVTRVJfS0VZPSd3cC11c2VyJzsKZnVuY3Rpb24gcmVhZChrZXksc3RvcmUpe3RyeXtyZXR1cm4g',
'c3RvcmUuZ2V0SXRlbShrZXkpfHwnJ31jYXRjaChlKXtyZXR1cm4gJyd9fQpmdW5jdGlvbiB0b2tl',
'bigpe3JldHVybiByZWFkKFNFU1NJT05fS0VZLHNlc3Npb25TdG9yYWdlKXx8cmVhZChTRVNTSU9O',
'X0tFWSxsb2NhbFN0b3JhZ2UpfQpmdW5jdGlvbiB1c2VyKCl7dHJ5e3JldHVybiBKU09OLnBhcnNl',
'KHJlYWQoVVNFUl9LRVksc2Vzc2lvblN0b3JhZ2UpfHxyZWFkKFVTRVJfS0VZLGxvY2FsU3RvcmFn',
'ZSl8fCdudWxsJyl9Y2F0Y2goZSl7cmV0dXJuIG51bGx9fQpmdW5jdGlvbiB1cmwoKXtjb25zdCBz',
'YXZlZD1yZWFkKFVSTF9LRVksbG9jYWxTdG9yYWdlKTtpZihzYXZlZClyZXR1cm4gc2F2ZWQ7aWYo',
'd2luZG93LldQX0FQSV9FTkRQT0lOVClyZXR1cm4gU3RyaW5nKHdpbmRvdy5XUF9BUElfRU5EUE9J',
'TlQpO2NvbnN0IHA9bG9jYXRpb24ucGF0aG5hbWV8fCcnO2lmKGxvY2F0aW9uLmhvc3RuYW1lPT09',
'J3NjcmlwdC5nb29nbGUuY29tJyYmcC5zdGFydHNXaXRoKCcvbWFjcm9zL3MvJykmJnAuZW5kc1dp',
'dGgoJy9leGVjJykpcmV0dXJuIGxvY2F0aW9uLm9yaWdpbitwO3JldHVybiAnJ30KZnVuY3Rpb24g',
'Y2xlYXJBdXRoKCl7dHJ5e3Nlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oU0VTU0lPTl9LRVkpO3Nl',
'c3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oVVNFUl9LRVkpO2xvY2FsU3RvcmFnZS5yZW1vdmVJdGVt',
'KFNFU1NJT05fS0VZKTtsb2NhbFN0b3JhZ2UucmVtb3ZlSXRlbShVU0VSX0tFWSl9Y2F0Y2goZSl7',
'fX0KZnVuY3Rpb24gc3RvcmVBdXRoKGRhdGEscmVtZW1iZXIpe2NsZWFyQXV0aCgpO2NvbnN0IHN0',
'b3JlPXJlbWVtYmVyP2xvY2FsU3RvcmFnZTpzZXNzaW9uU3RvcmFnZTtzdG9yZS5zZXRJdGVtKFNF',
'U1NJT05fS0VZLGRhdGEudG9rZW4pO3N0b3JlLnNldEl0ZW0oVVNFUl9LRVksSlNPTi5zdHJpbmdp',
'ZnkoZGF0YS51c2VyfHx7fSkpfQphc3luYyBmdW5jdGlvbiBwb3N0KHBheWxvYWQpewogIGNvbnN0',
'IGVuZHBvaW50PXVybCgpO2lmKCFlbmRwb2ludCl0aHJvdyBuZXcgRXJyb3IoJ9ij2K/YrtmEINix',
'2KfYqNi3IEdvb2dsZSBBcHBzIFNjcmlwdCBXZWIgQXBwINij2YjZhNin2YsnKTsKICBjb25zdCBy',
'ZXNwb25zZT1hd2FpdCBmZXRjaChlbmRwb2ludCx7bWV0aG9kOidQT1NUJyxoZWFkZXJzOnsnQ29u',
'dGVudC1UeXBlJzondGV4dC9wbGFpbjtjaGFyc2V0PXV0Zi04J30sYm9keTpKU09OLnN0cmluZ2lm',
'eShwYXlsb2FkKSxyZWRpcmVjdDonZm9sbG93J30pOwogIGxldCByZXN1bHQ7dHJ5e3Jlc3VsdD1h',
'd2FpdCByZXNwb25zZS5qc29uKCl9Y2F0Y2goZSl7dGhyb3cgbmV3IEVycm9yKCfYsdivINi62YrY',
'sSDYtdin2YTYrSDZhdmGIEdvb2dsZSBBcHBzIFNjcmlwdC4g2LHYp9is2Lkg2LHYp9io2Lcg2KfZ',
'hNmG2LTYsScpfTsKICBpZighcmVzdWx0fHxyZXN1bHQub2shPT10cnVlKXRocm93IG5ldyBFcnJv',
'cihyZXN1bHQmJnJlc3VsdC5lcnJvcj9yZXN1bHQuZXJyb3I6J9iq2LnYsNixINiq2YbZgdmK2LAg',
'2KfZhNi32YTYqCcpOwogIHJldHVybiByZXN1bHQuZGF0YTsKfQphc3luYyBmdW5jdGlvbiBjYWxs',
'KGZuLGFyZ3MpewogIGNvbnN0IHQ9dG9rZW4oKTtpZighdCl0aHJvdyBuZXcgRXJyb3IoJ0FVVEg6',
'INiz2KzZkdmEINin2YTYr9iu2YjZhCDYo9mI2YTYp9mLJyk7CiAgdHJ5e3JldHVybiBhd2FpdCBw',
'b3N0KHtmbjpTdHJpbmcoZm4pLHRva2VuOnQsYXJnczpBcnJheS5pc0FycmF5KGFyZ3MpP2FyZ3M6',
'W119KX0KICBjYXRjaChlKXtpZigvXkFVVEg6Ly50ZXN0KFN0cmluZyhlJiZlLm1lc3NhZ2V8fGUp',
'KSl7Y2xlYXJBdXRoKCk7c2V0VGltZW91dCgoKT0+bG9jYXRpb24ucmVsb2FkKCksMzAwKX10aHJv',
'dyBlfQp9CmFzeW5jIGZ1bmN0aW9uIGxvZ2luKHVpZCxwaW4scmVtZW1iZXIpe2NvbnN0IGRhdGE9',
'YXdhaXQgcG9zdCh7Zm46J2xvZ2luJyxhcmdzOlt1aWQscGluXX0pO3N0b3JlQXV0aChkYXRhLCEh',
'cmVtZW1iZXIpO3JldHVybiBkYXRhfQphc3luYyBmdW5jdGlvbiBib290c3RyYXAoKXtyZXR1cm4g',
'cG9zdCh7Zm46J2Jvb3RzdHJhcCd9KX0KbGV0IHJlc29sdmVBdXRoO2NvbnN0IGF1dGhSZWFkeT1u',
'ZXcgUHJvbWlzZShyZXNvbHZlPT57cmVzb2x2ZUF1dGg9cmVzb2x2ZX0pOwp3aW5kb3cuV1BBcGk9',
'e3VybCxjb25maWd1cmUodmFsdWUpe2xvY2FsU3RvcmFnZS5zZXRJdGVtKFVSTF9LRVksU3RyaW5n',
'KHZhbHVlfHwnJykudHJpbSgpKX0sYXV0aGVudGljYXRlZCgpe3JldHVybiAhIXRva2VuKCl9LHRv',
'a2VuLHVzZXIsY2xlYXJBdXRoLGxvZ2luLGJvb3RzdHJhcCxjYWxsLHJlc29sdmUoKXtyZXNvbHZl',
'QXV0aCh0cnVlKX19Owp3aW5kb3cuV1BBdXRoUmVhZHk9YXV0aFJlYWR5OwpmdW5jdGlvbiBtYWtl',
'UnVuKG9rLG5vKXtyZXR1cm4gbmV3IFByb3h5KHt9LHtnZXQ6KHRhcmdldCxmbik9PntpZihmbj09',
'PSd3aXRoU3VjY2Vzc0hhbmRsZXInKXJldHVybiBoPT5tYWtlUnVuKGgsbm8pO2lmKGZuPT09J3dp',
'dGhGYWlsdXJlSGFuZGxlcicpcmV0dXJuIGg9Pm1ha2VSdW4ob2ssaCk7cmV0dXJuKC4uLmFyZ3Mp',
'PT57d2luZG93LldQQXBpLmNhbGwoU3RyaW5nKGZuKSxhcmdzKS50aGVuKG9rfHwoKCk9Pnt9KSxu',
'b3x8KCgpPT57fSkpfX19KX0Kd2luZG93Lmdvb2dsZT13aW5kb3cuZ29vZ2xlfHx7fTt3aW5kb3cu',
'Z29vZ2xlLnNjcmlwdD13aW5kb3cuZ29vZ2xlLnNjcmlwdHx8e307d2luZG93Lmdvb2dsZS5zY3Jp',
'cHQucnVuPW1ha2VSdW4oKTsKd2luZG93LmFkZEV2ZW50TGlzdGVuZXIoJ0RPTUNvbnRlbnRMb2Fk',
'ZWQnLCgpPT57CiAgY29uc3Qgc3RhbmRhbG9uZT1tYXRjaE1lZGlhKCcoZGlzcGxheS1tb2RlOiBz',
'dGFuZGFsb25lKScpLm1hdGNoZXN8fG5hdmlnYXRvci5zdGFuZGFsb25lOwogIGxldCBldj1udWxs',
'LGJhcj1udWxsLHNraXA9ZmFsc2U7dHJ5e3NraXA9RGF0ZS5ub3coKS0oK2xvY2FsU3RvcmFnZS5n',
'ZXRJdGVtKCd3cC1ub2luc3QnKXx8MCk8Nyo4NjRlNX1jYXRjaChlKXt9CiAgY29uc3Qgc2hvdz0o',
'aHRtbCxhY3Rpb24pPT57aWYoYmFyKWJhci5yZW1vdmUoKTtiYXI9ZG9jdW1lbnQuY3JlYXRlRWxl',
'bWVudCgnZGl2Jyk7YmFyLnN0eWxlLmNzc1RleHQ9J3Bvc2l0aW9uOmZpeGVkO2JvdHRvbToxNHB4',
'O2xlZnQ6NTAlO3RyYW5zZm9ybTp0cmFuc2xhdGVYKC01MCUpO3otaW5kZXg6OTk5OTA7YmFja2dy',
'b3VuZDojMGY2YjVjO2NvbG9yOiNmZmY7cGFkZGluZzoxMHB4IDE0cHg7Ym9yZGVyLXJhZGl1czox',
'NHB4O2ZvbnQ6NjAwIDE0cHggc3lzdGVtLXVpLHNhbnMtc2VyaWY7ZGlzcGxheTpmbGV4O2dhcDox',
'MHB4O2FsaWduLWl0ZW1zOmNlbnRlcjtib3gtc2hhZG93OjAgNnB4IDI0cHggIzAwMDY7bWF4LXdp',
'ZHRoOjkydnc7ZGlyZWN0aW9uOnJ0bCc7YmFyLmlubmVySFRNTD1odG1sKyc8YnV0dG9uIHN0eWxl',
'PSJhbGw6dW5zZXQ7Y3Vyc29yOnBvaW50ZXI7b3BhY2l0eTouODtwYWRkaW5nOjAgNnB4Ij7inJU8',
'L2J1dHRvbj4nO2Jhci5sYXN0Q2hpbGQub25jbGljaz0oKT0+e2Jhci5yZW1vdmUoKTt0cnl7bG9j',
'YWxTdG9yYWdlLnNldEl0ZW0oJ3dwLW5vaW5zdCcsU3RyaW5nKERhdGUubm93KCkpKX1jYXRjaChl',
'KXt9fTtpZihhY3Rpb24pYmFyLmZpcnN0Q2hpbGQub25jbGljaz1hY3Rpb247ZG9jdW1lbnQuYm9k',
'eS5hcHBlbmRDaGlsZChiYXIpfTsKICB3aW5kb3cuYWRkRXZlbnRMaXN0ZW5lcignYmVmb3JlaW5z',
'dGFsbHByb21wdCcsZT0+e2UucHJldmVudERlZmF1bHQoKTtldj1lO2lmKHN0YW5kYWxvbmV8fHNr',
'aXApcmV0dXJuO3Nob3coJzxidXR0b24gc3R5bGU9ImFsbDp1bnNldDtjdXJzb3I6cG9pbnRlciI+',
'8J+TsiDYqtir2KjZitiqINin2YTYqti32KjZitmCINi52YTZiSDYrNmH2KfYstmDPC9idXR0b24+',
'Jyxhc3luYygpPT57YmFyLnJlbW92ZSgpO2V2LnByb21wdCgpO2F3YWl0IGV2LnVzZXJDaG9pY2Uu',
'Y2F0Y2goKCk9Pnt9KTtldj1udWxsfSl9KTsKICB3aW5kb3cuYWRkRXZlbnRMaXN0ZW5lcignYXBw',
'aW5zdGFsbGVkJywoKT0+YmFyJiZiYXIucmVtb3ZlKCkpOwogIGlmKCFzdGFuZGFsb25lJiYhc2tp',
'cCYmL2lwaG9uZXxpcGFkfGlwb2QvaS50ZXN0KG5hdmlnYXRvci51c2VyQWdlbnQpJiYhL2NyaW9z',
'fGZ4aW9zL2kudGVzdChuYXZpZ2F0b3IudXNlckFnZW50KSlzaG93KCc8c3Bhbj7ZhNmE2KrYq9io',
'2YrYqiDYudmE2Ykg2KfZhNij2YrZgdmI2YY6INiy2LEg2KfZhNmF2LTYp9ix2YPYqSDYq9mFIMKr',
'2KXYttin2YHYqSDYpdmE2Ykg2KfZhNi02KfYtNipINin2YTYsdim2YrYs9mK2KnCuzwvc3Bhbj4n',
'KTsKfSk7CmlmKCdzZXJ2aWNlV29ya2VyJyBpbiBuYXZpZ2F0b3ImJihsb2NhdGlvbi5wcm90b2Nv',
'bD09PSdodHRwczonfHxsb2NhdGlvbi5ob3N0bmFtZT09PSdsb2NhbGhvc3QnKSYmbG9jYXRpb24u',
'aG9zdG5hbWUhPT0nc2NyaXB0Lmdvb2dsZS5jb20nJiZsb2NhdGlvbi5ob3N0bmFtZSE9PSdzY3Jp',
'cHQuZ29vZ2xldXNlcmNvbnRlbnQuY29tJyl3aW5kb3cuYWRkRXZlbnRMaXN0ZW5lcignbG9hZCcs',
'KCk9Pm5hdmlnYXRvci5zZXJ2aWNlV29ya2VyLnJlZ2lzdGVyKCdzdy5qcycse3Njb3BlOicuLyd9',
'KSk7Cn0pKCk7Cjwvc2NyaXB0PgoKPHNjcmlwdD5pZih3aW5kb3cuQkJfRk9SQ0VfTE9HSU49PT11',
'bmRlZmluZWQpd2luZG93LkJCX0ZPUkNFX0xPR0lOPXRydWU8L3NjcmlwdD48L2hlYWQ+Cjxib2R5',
'Pgo8ZGl2IGNsYXNzPSJhcHAiPjxuYXYgaWQ9Im5hdiI+PC9uYXY+PG1haW4+PGRpdiBpZD0idmll',
'dyI+PC9kaXY+PC9tYWluPjwvZGl2Pgo8ZGlhbG9nIGlkPSJkbGciPjwvZGlhbG9nPjxkaXYgaWQ9',
'InRvYXN0IiByb2xlPSJzdGF0dXMiIGhpZGRlbj48L2Rpdj4KPHNjcmlwdCBzcmM9Imh0dHBzOi8v',
'Y2RuLmpzZGVsaXZyLm5ldC9ucG0vanNxckAxLjQuMC9kaXN0L2pzUVIuanMiPjwvc2NyaXB0Pgo8',
'c2NyaXB0IHNyYz0iaHR0cHM6Ly9jZG5qcy5jbG91ZGZsYXJlLmNvbS9hamF4L2xpYnMvcXJjb2Rl',
'LWdlbmVyYXRvci8xLjQuNC9xcmNvZGUubWluLmpzIj48L3NjcmlwdD4KPHNjcmlwdCB0eXBlPSJh',
'cHBsaWNhdGlvbi9qc29uIiBpZD0iYmFzZSI+eyJpdGVtcyI6W10sImhpc3QiOltdLCJ0eCI6W10s',
'InBlb3BsZSI6W119PC9zY3JpcHQ+CjxzY3JpcHQ+CigoKT0+ewpjb25zdCBEPXsi2K7ZhNmB2YrY',
'qSDYp9mE2LTZhdizIjogIlN1biBiYWNrZ3JvdW5kIiwgIti12LHZgSI6ICJJc3N1ZSIsICLYp9iz',
'2KrZhNin2YUg2KjYttin2LnYqSI6ICJHb29kcyByZWNlaXB0IiwgItin2LPYqtmE2KfZhSDYtNit',
'2YbYqSI6ICJTaGlwbWVudCByZWNlaXB0IiwgItiq2K3ZiNmK2YQg2KjZitmGINin2YTZhdiu2LLZ',
'htmK2YYiOiAiVHJhbnNmZXIgYmV0d2VlbiB3YXJlaG91c2VzIiwgItiq2K3ZiNmK2YQg2LXYp9iv',
'2LEiOiAiVHJhbnNmZXIgb3V0IiwgItiq2K3ZiNmK2YQg2YjYp9ix2K8iOiAiVHJhbnNmZXIgaW4i',
'LCAi2KXYsdis2KfYuSDYs9mE2YrZhSDZhNmE2YXYrtiy2YYiOiAiUmV0dXJuIHRvIHN0b2NrIiwg',
'Itil2LHYrNin2Lkg2KrYp9mE2YEiOiAiRGFtYWdlZCByZXR1cm4iLCAi2KXYsdis2KfYuSDZhNmE',
'2YHYrdi1IjogIlJldHVybiBmb3IgaW5zcGVjdGlvbiIsICLYrtix2YjYrCDZhdmGINin2YTZgdit',
'2LUiOiAiUmVsZWFzZSBmcm9tIGluc3BlY3Rpb24iLCAi2KXYsdis2KfYuSDZhNmE2KXYtdmE2KfY',
'rSI6ICJSZXR1cm4gZm9yIHJlcGFpciIsICLYudmI2K/YqSDZhdmGINin2YTYpdi12YTYp9itIjog',
'IlJldHVybiBmcm9tIHJlcGFpciIsICLYpdi52K/Yp9mFIC8g2KrYr9mI2YrYsSDYqtin2YTZgSI6',
'ICJEYW1hZ2VkIGRpc3Bvc2FsIiwgItiq2LPZiNmK2Kkg2KzYsdivINio2KfZhNiy2YrYp9iv2Kki',
'OiAiU3RvY2sgYWRqdXN0bWVudCAoKykiLCAi2KrYs9mI2YrYqSDYrNix2K8g2KjYp9mE2LnYrNiy',
'IjogIlN0b2NrIGFkanVzdG1lbnQgKC0pIiwgItio2KfZhNiz2KfZhNioIjogIk5lZ2F0aXZlIiwg',
'Itix2LXZitivINi12YHYsSI6ICJPdXQgb2Ygc3RvY2siLCAi2YXZhtiu2YHYtiI6ICJMb3ciLCAi',
'2YXYqtmI2YHYsSI6ICJJbiBzdG9jayIsICLYsdmC2YUg2LXZhtmBINi62YrYsSDZhdi52LHZiNmB',
'IjogIlVua25vd24gaXRlbSBJRCIsICLYp9mE2YXYrtiy2YYg2YbYp9mC2LUiOiAiV2FyZWhvdXNl',
'IG1pc3NpbmciLCAi2LHZgtmFINin2YTYpdiw2YYg2YbYp9mC2LUiOiAiUmVmIE5vLiBtaXNzaW5n',
'IiwgItin2YTZhdiz2KrZhNmFINmG2KfZgti1IjogIlJlY2VpdmVyIG1pc3NpbmciLCAi2KfZhNmF',
'2Y/Ys9mE2ZDZkdmFINmG2KfZgti1IjogIklzc3VlciBtaXNzaW5nIiwgItiq2K3ZiNmK2YQg2LrZ',
'itixINmF2KrZiNin2LLZhiI6ICJVbmJhbGFuY2VkIHRyYW5zZmVyIiwgItio2KfZhtiq2LjYp9ix',
'INin2YTYqtmI2YLZiti5IjogIkF3YWl0aW5nIHNpZ25hdHVyZSIsICLZhdiz2KfYrdipINin2YTZ',
'hdiq2LXZgditINmF2YXYqtmE2KbYqdiMINin2YTYqti62YrZitixINmE2YUg2YrZj9it2YHYuCI6',
'ICJCcm93c2VyIHN0b3JhZ2UgaXMgZnVsbCwgdGhlIGNoYW5nZSB3YXMgbm90IHNhdmVkIiwgItmE',
'2YUg2YrYqtmFINin2YTYrdmB2Lgg2KPZiCDYp9mE2YLYsdin2KHYqSI6ICJDb3VsZCBub3Qgc2F2',
'ZSBvciByZWFkIiwgItmC2KfYudiv2Kkg2KfZhNio2YrYp9mG2KfYqiDYp9mF2KrZhNij2KoiOiAi',
'RGF0YWJhc2UgaXMgZnVsbCIsICLYp9mE2K3Zgdi4INmE2YUg2YrYqtmFLiDYqtij2YPYryDZhdmG',
'INin2YTYp9iq2LXYp9mEINmI2YXZhiDYtdmE2KfYrdmK2Kkg2KfZhNiq2LnYr9mK2YQiOiAiTm90',
'IHNhdmVkLiBDaGVjayB5b3VyIGNvbm5lY3Rpb24gYW5kIGVkaXQgcGVybWlzc2lvbiIsICLZhNin',
'IjogIk5vIiwgItiq2LnYsNixINmC2LHYp9ih2Kkg2KfZhNio2YrYp9mG2KfYqi4g2KfZhNij2LHY',
'tdiv2Kkg2KfZhNmF2LnYsdmI2LbYqSDZgtivINmE2Kcg2KrZg9mI2YYg2YXYrdiv2KvYqSI6ICJD',
'b3VsZCBub3QgcmVhZCB0aGUgZGF0YS4gQmFsYW5jZXMgc2hvd24gbWF5IGJlIG91dCBvZiBkYXRl',
'IiwgItiq2KzYp9mI2LLYqiAxMDAwINit2LHZg9ipINmB2Yog2LTZh9ixIjogIk1vcmUgdGhhbiAx',
'MDAwIG1vdmVtZW50cyBpbiBtb250aCIsICLYp9mE2KPYsdi12K/YqSDZgtivINiq2YPZiNmGINmG',
'2KfZgti12KkiOiAiYmFsYW5jZXMgbWF5IGJlIGluY29tcGxldGUiLCAi2YTZhSDZhti12YQg2YTZ',
'gtin2LnYr9ipINin2YTYqNmK2KfZhtin2Kog2KjYudivIjogIlRoZSBkYXRhYmFzZSBoYXMgbm90',
'IHJlc3BvbmRlZCB5ZXQiLCAi2YTZiNit2Kkg2KfZhNiq2K3Zg9mFIjogIkRhc2hib2FyZCIsICLY',
'p9mE2KPYtdmG2KfZgSI6ICJJdGVtcyIsICLYrdix2YPYqSDYrNiv2YrYr9ipIjogIk5ldyBtb3Zl',
'bWVudCIsICLZhdiz2K0g2YjYrNix2K8iOiAiU2NhbiAmIGNvdW50IiwgItit2KfZhNipINin2YTZ',
'hdiu2LLZiNmGIjogIlN0b2NrIHN0YXR1cyIsICLYp9mE2LPYrNmEIjogIkhpc3RvcnkiLCAi2KrZ',
'gtix2YrYsSDYp9mE2KfYs9iq2YfZhNin2YMiOiAiQ29uc3VtcHRpb24gcmVwb3J0IiwgIti52YfY',
'r9ipINin2YTYo9iv2YjYp9iqIjogIlRvb2wgY3VzdG9keSIsICLZhdmE2LXZgtin2KoiOiAiTGFi',
'ZWxzIiwgItioIjogIkIiLCAi2YXYrtin2LLZhiDYqNmG2KjYp9mGIjogIkJlbmJhbiBTdG9yZXMi',
'LCAi2YXYqti12YQg2KjYp9mE2LTZitiqIjogIkNvbm5lY3RlZCB0byB0aGUgc2hlZXQiLCAi2YXY',
'qti12YTYjCDYp9mE2K3YsdmD2KfYqiDZhdit2YHZiNi42KkiOiAiQ29ubmVjdGVkLCBtb3ZlbWVu',
'dHMgc2F2ZWQiLCAi2YbYs9iu2Kkg2LnZhNmJINmH2LDYpyDYp9mE2KzZh9in2LIiOiAiQ29weSBv',
'biB0aGlzIGRldmljZSIsICLYrNin2LHZiiDYqtit2YXZitmEINin2YTYrdix2YPYp9iqIjogIkxv',
'YWRpbmcgbW92ZW1lbnRzIiwgItmE2Kcg2KrZiNis2K8g2KjZitin2YbYp9iqIjogIk5vIGRhdGEi',
'LCAi2KfZhNmF2K7YstmG2YrZhiI6ICJCb3RoIHdhcmVob3VzZXMiLCAi2YXYrtiy2YYiOiAiV2Fy',
'ZWhvdXNlIiwgItmI2K3Yr9ipIjogInVuaXRzIiwgIti12YbZgSDZgdmI2YIg2KfZhNit2K8iOiAi',
'aXRlbXMgYWJvdmUgbWluaW11bSIsICLYqtin2YTZgSDYsdin2KzYuSI6ICJEYW1hZ2VkIHJldHVy',
'bmVkIiwgItiz2YTZitmFINix2KfYrNi5IjogIlNlcnZpY2VhYmxlIHJldHVybmVkIiwgIti52K/Y',
'ryDYp9mE2KPYtdmG2KfZgSI6ICJJdGVtIGNvdW50IiwgItmI2K3Yr9in2Kog2YXYqtin2K3YqSI6',
'ICJBdmFpbGFibGUgdW5pdHMiLCAi2KfZhNmF2LXYsdmI2YEiOiAiSXNzdWVkIiwgItiq2KfZhNmB',
'INmF2YjYrNmI2K8iOiAiRGFtYWdlZCBvbiBoYW5kIiwgItmF2YbYrtmB2LYg2KPZiCDYtdmB2LEi',
'OiAiTG93IG9yIHplcm8iLCAi2LXYrdipINin2YTZhdiu2LLZiNmGOiDZhtiz2KjYqSDYp9mE2KPY',
'tdmG2KfZgSDZgdmI2YIg2KfZhNit2K8g2KfZhNij2K/ZhtmJIjogIlN0b2NrIGhlYWx0aDogc2hh',
'cmUgb2YgaXRlbXMgYWJvdmUgbWluaW11bSBsZXZlbCIsICLYp9i22LrYtyDYudmE2Ykg2YXYrtiy',
'2YYg2YTYqti12YHZitipINin2YTZhNmI2K3YqSI6ICJDbGljayBhIHdhcmVob3VzZSB0byBmaWx0',
'ZXIgdGhlIGRhc2hib2FyZCIsICLYrdin2YTYqSDYp9mE2KPYtdmG2KfZgSI6ICJJdGVtIHN0YXR1',
'cyIsICLZgdmKIjogImluIiwgItin2YTYrdix2YPYqSDYp9mE2LTZh9ix2YrYqSI6ICJNb250aGx5',
'IG1vdmVtZW50IiwgItij2YPYq9ixINin2YTYo9i12YbYp9mBINi12LHZgdmL2KciOiAiTW9zdCBp',
'c3N1ZWQgaXRlbXMiLCAi2KPYtdmG2KfZgSDZhdiz2KrZh9mE2YPYqSDZiNix2LXZitiv2YfYpyDZ',
'htin2YLYtSI6ICJDb25zdW1lZCBpdGVtcyBydW5uaW5nIGxvdyIsICLZhNinINiq2YjYrNivINij',
'2LXZhtin2YEg2YbYp9mC2LXYqSDZhdmGINin2YTZhdiz2KrZh9mE2YPYqSI6ICJObyBjb25zdW1l',
'ZCBpdGVtcyBhcmUgcnVubmluZyBsb3ciLCAi2K3YsdmD2KfYqiDYqtit2KrYp9isINmF2LHYp9is',
'2LnYqSI6ICJNb3ZlbWVudHMgdG8gcmV2aWV3IiwgItil2LDZhiI6ICJSZWYiLCAi2KfZhNiz2KfY',
'qNmCIjogIlByZXZpb3VzIiwgIti12YHYrdipIjogIlBhZ2UiLCAi2YXZhiI6ICJvZiIsICLZhtiq',
'2YrYrNipIjogInJlc3VsdHMiLCAi2KfZhNiq2KfZhNmKIjogIk5leHQiLCAi2KfZhNmD2YjYryI6',
'ICJDb2RlIiwgItin2YTZiNi12YEiOiAiRGVzY3JpcHRpb24iLCAi2KfZhNmI2K3Yr9ipIjogIlVu',
'aXQiLCAi2KfZhNil2KzZhdin2YTZiiI6ICJUb3RhbCIsICLYp9mE2YXZiNmC2LkiOiAiTG9jYXRp',
'b24iLCAi2KfZhNit2KfZhNipIjogIlN0YXR1cyIsICLZhNinINiq2YjYrNivINij2LXZhtin2YEg',
'2YXYt9in2KjZgtipIjogIk5vIG1hdGNoaW5nIGl0ZW1zIiwgItio2K3YqyDYqNin2YTZg9mI2K8g',
'2KPZiCDYp9mE2YjYtdmBINij2Ygg2KfZhNmF2YjZgti5IjogIlNlYXJjaCBieSBjb2RlLCBkZXNj',
'cmlwdGlvbiBvciBsb2NhdGlvbiIsICLYp9mE2YPZhCI6ICJBbGwiLCAi2LXZhtmBINis2K/Zitiv',
'IjogIk5ldyBpdGVtIiwgItiq2LXYr9mK2LEg2KfZhNij2LHYtdiv2KkiOiAiRXhwb3J0IGJhbGFu',
'Y2VzIiwgItin2YTZhdiu2LLZhiI6ICJXYXJlaG91c2UiLCAi2YXYqtin2K0iOiAiQXZhaWxhYmxl',
'IiwgItmB2K3YtSI6ICJJbnNwZWN0aW9uIiwgItil2LXZhNin2K0iOiAiUmVwYWlyIiwgItiq2KfZ',
'hNmBIjogIkRhbWFnZWQiLCAi2KrYs9is2YrZhCDYrdix2YPYqSI6ICJSZWNvcmQgbW92ZW1lbnQi',
'LCAi2KrYudiv2YrZhCDYp9mE2LXZhtmBIjogIkVkaXQgaXRlbSIsICLYpdi62YTYp9mCIjogIkNs',
'b3NlIiwgItii2K7YsSDYp9mE2K3YsdmD2KfYqiI6ICJSZWNlbnQgbW92ZW1lbnRzIiwgItin2YTY',
'qtin2LHZitiuIjogIkRhdGUiLCAi2KfZhNit2LHZg9ipIjogIk1vdmVtZW50IiwgItin2YTZg9mF',
'2YrYqSI6ICJRdHkiLCAi2KfZhNiz2YrYsdmK2KfZhCI6ICJTZXJpYWwgTm8uIiwgItmE2Kcg2KrZ',
'iNis2K8g2K3YsdmD2KfYqiDZhNmH2LDYpyDYp9mE2LXZhtmBIjogIk5vIG1vdmVtZW50cyBmb3Ig',
'dGhpcyBpdGVtIiwgItiq2LnYr9mK2YQg2LXZhtmBIjogIkVkaXQgaXRlbSIsICLZg9mI2K8g2KfZ',
'hNi12YbZgSI6ICJJdGVtIGNvZGUiLCAi2KfZhNit2K8g2KfZhNij2K/ZhtmJICjZgdin2LHYuiI6',
'ICJNaW5pbXVtIGxldmVsIChlbXB0eSIsICLYp9mE2YXZiNmC2Lkg2YHZiiI6ICJMb2NhdGlvbiBp',
'biIsICLYsdi12YrYryI6ICJCYWxhbmNlIiwgItit2YHYuCI6ICJTYXZlIiwgItil2YTYutin2KEi',
'OiAiQ2FuY2VsIiwgItin2K7YqtixIjogIlNlbGVjdCIsICLYp9mE2YXYqtin2K0iOiAiQXZhaWxh',
'YmxlIiwgItmE2Kcg2YrZiNis2K8g2LXZhtmBINio2YfYsNinINin2YTYsdmC2YUg2KPZiCDYp9mE',
'2YPZiNivIjogIk5vIGl0ZW0gd2l0aCB0aGlzIElEIG9yIGNvZGUiLCAi2KfZg9iq2Kgg2LHZgtmF',
'INin2YTYtdmG2YEg2KPZiCDYp9mE2YPZiNivINij2Ygg2KzYstihINmF2YYg2KfZhNmI2LXZgSDZ',
'iNin2K7YqtixIjogIlR5cGUgdGhlIGl0ZW0gSUQsIGNvZGUgb3IgcGFydCBvZiB0aGUgZGVzY3Jp',
'cHRpb24gYW5kIHBpY2sgaXQiLCAi2KPZhtmI2KfYuSDYo9iu2LHZiSI6ICJPdGhlciB0eXBlcyIs',
'ICLYp9mE2LXZhtmBIjogIkl0ZW0iLCAi2YXZhiDZhdiu2LLZhiI6ICJGcm9tIHdhcmVob3VzZSIs',
'ICLYsdmC2YUg2KXYsNmGINin2YTYtdix2YEiOiAiSXNzdWUgdm91Y2hlciBOby4iLCAi2KfZhNmF',
'2LPYqtmE2YUiOiAiUmVjZWl2ZWQgYnkiLCAi2KfZhNmF2Y/Ys9mE2ZDZkdmFIjogIkhhbmRlZCBv',
'dmVyIGJ5IiwgItit2KfZhNipINin2YTYtdmG2YEiOiAiQ29uZGl0aW9uIiwgItin2YTYsdmC2YUg',
'2KfZhNiq2LPZhNiz2YTZiiI6ICJTZXJpYWwgbnVtYmVyIiwgItin2YTZhdmI2YLYuSAvINin2YTZ',
'iNis2YfYqSI6ICJMb2NhdGlvbiAvIGRlc3RpbmF0aW9uIiwgItmF2YTYp9it2LjYp9iqIjogIk5v',
'dGVzIiwgItiq2YjZgtmK2Lkg2YHYsdmK2YIg2KfZhNmF2LPYqtmI2K/YuSI6ICJXYXJlaG91c2Ug',
'dGVhbSBzaWduZWQiLCAi2KrZiNmC2YrYuSDYp9mE2YPZh9ix2KjYp9ihIjogIkVsZWN0cmljYWwg',
'dGVhbSBzaWduZWQiLCAi2KrYs9is2YrZhCDYp9mE2K3YsdmD2KkiOiAiU2F2ZSBtb3ZlbWVudCIs',
'ICLYtdmI2ZHYsSDZhdmE2LXZgiI6ICJQaG90b2dyYXBoIHRoZSIsICLYp9mE2K7Yp9i1INio2KfZ',
'hNi12YbZgSI6ICJsYWJlbCBvZiB0aGUgaXRlbSIsICLYtdmI2ZHYsSDZg9mI2K8iOiAiU2NhbiIs',
'ICLZg9in2YXZitix2Kcg2YXYqNin2LTYsdipIjogIkxpdmUgY2FtZXJhIiwgItij2Ygg2KfZg9iq',
'2Kgg2KfZhNix2YLZhSAvINin2YTZg9mI2K/YjCDYo9mIINin2LPYqtiu2K/ZhSDZgtin2LHYpiDY',
'p9mE2KjYp9ix2YPZiNivIjogIk9yIHR5cGUgdGhlIElEIC8gY29kZSwgb3IgdXNlIGEgYmFyY29k',
'ZSByZWFkZXIiLCAi2KjYrdirIjogIlNlYXJjaCIsICLYutmK2LEg2YXYs9is2YQiOiAiTm90IHJl',
'Y29yZGVkIiwgItix2LXZitivINin2YTZhti42KfZhSDZgdmKIjogIlN5c3RlbSBiYWxhbmNlIGlu',
'IiwgItin2YTYudiv2K8g2KfZhNmB2LnZhNmKIjogIkFjdHVhbCBjb3VudCIsICLYp9mE2YLYp9im',
'2YUg2KjYp9mE2KzYsdivIjogIkNvdW50ZWQgYnkiLCAi2KfYudiq2YXYp9ivINin2YTYrNix2K8i',
'OiAiQ29uZmlybSBjb3VudCIsICLYtdix2YEg2KPZiCDYp9iz2KrZhNin2YUg2YfYsNinINin2YTY',
'tdmG2YEiOiAiSXNzdWUgb3IgcmVjZWl2ZSB0aGlzIGl0ZW0iLCAi2KrZgdin2LXZitmE2YciOiAi',
'RGV0YWlscyIsICLYp9mE2LXZhtmBINin2YTZhdmF2LPZiNitIjogIlNjYW5uZWQgaXRlbSIsICLY',
'p9mF2LPYrSDZg9mI2K8g2KfZhNi12YbZgSDZhNmK2LjZh9ixINix2LXZitiv2Ycg2YjZhdmI2YLY',
'udmH2Iwg2KvZhSDYs9is2ZHZhCDYp9mE2LnYr9ivINin2YTZgdi52YTZiiI6ICJTY2FuIGFuIGl0',
'ZW0gY29kZSB0byBzZWUgaXRzIGJhbGFuY2UgYW5kIGxvY2F0aW9uLCB0aGVuIGVudGVyIHRoZSBh',
'Y3R1YWwgY291bnQiLCAi2KzZhNiz2Kkg2KfZhNis2LHYryI6ICJDb3VudCBzZXNzaW9uIiwgItio',
'2K/YoSDYrNmE2LPYqSDYrNiv2YrYr9ipIjogIlN0YXJ0IG5ldyBzZXNzaW9uIiwgItin2YTZhti4',
'2KfZhSI6ICJTeXN0ZW0iLCAi2KfZhNmB2LnZhNmKIjogIkFjdHVhbCIsICLYp9mE2YHYsdmCIjog',
'IkRpZmZlcmVuY2UiLCAi2YTZhSDZitiq2YUg2KzYsdivINij2Yog2LXZhtmBINio2LnYryI6ICJO',
'byBpdGVtcyBjb3VudGVkIHlldCIsICLZhNinINmK2YjYrNivINi12YbZgSDYqNin2YTZg9mI2K8i',
'OiAiTm8gaXRlbSB3aXRoIGNvZGUiLCAi2KfZhNmD2KfZhdmK2LHYpyDYp9mE2YXYqNin2LTYsdip',
'INi62YrYsSDZhdiq2KfYrdipINmH2YbYpy4g2KfYs9iq2K7Yr9mFINiy2LEgwqvYtdmI2ZHYsSDZ',
'g9mI2K8iOiAiTGl2ZSBjYW1lcmEgaXMgbm90IGF2YWlsYWJsZSBoZXJlLiBVc2UgdGhlIGJ1dHRv',
'biBcIlNjYW4iLCAiwrsiOiAiXCIiLCAi2YTZhSDYo9iq2LnYsdmBINi52YTZiSDYp9mE2YPZiNiv',
'LiDZgtix2ZHYqCDYp9mE2YPYp9mF2YrYsdinINmI2LXZiNmR2LEg2YHZiiDYpdi22KfYodipINij',
'2YjYttitIjogIkNvZGUgbm90IHJlY29nbmlzZWQuIE1vdmUgY2xvc2VyIGFuZCB0YWtlIHRoZSBw',
'aG90byBpbiBiZXR0ZXIgbGlnaHQiLCAi2KrYudiw2LEg2YHYqtitINin2YTYtdmI2LHYqSI6ICJD',
'b3VsZCBub3Qgb3BlbiB0aGUgaW1hZ2UiLCAi2KrYrdiqINin2YTZgdit2LUiOiAiVW5kZXIgaW5z',
'cGVjdGlvbiIsICLYqtit2Kog2KfZhNil2LXZhNin2K0iOiAiVW5kZXIgcmVwYWlyIiwgItil2KzZ',
'hdin2YTZiiDZgdi52YTZiiI6ICJUb3RhbCBwaHlzaWNhbCIsICLYsdmC2YUg2KfZhNil2LDZhiI6',
'ICJSZWYgTm8uIiwgItin2YTYqtit2YLZgiI6ICJDaGVjayIsICLYs9is2YQiOiAiTG9nIiwgItiz',
'2YTZitmFIjogIk9LIiwgItmF2YYg2KfZhNi02YrYqiI6ICJGcm9tIHRoZSBzaGVldCIsICLYqtmF',
'INin2YTYqtmI2YLZiti5IjogIk1hcmsgc2lnbmVkIiwgItio2K3YqyDYqNin2YTYtdmG2YEg2KPZ',
'iCDYsdmC2YUg2KfZhNil2LDZhiDYo9mIINin2YTZhdiz2KrZhNmFINij2Ygg2KfZhNmF2YjZgti5',
'INij2Ygg2KfZhNiz2YrYsdmK2KfZhCI6ICJTZWFyY2ggYnkgaXRlbSwgcmVmIE5vLiwgcmVjZWl2',
'ZXIsIGxvY2F0aW9uIG9yIHNlcmlhbCIsICLYqti12K/ZitixINin2YTYs9is2YQiOiAiRXhwb3J0',
'IGxvZyIsICLYp9i32YTYqCDZgdmI2LHZi9inIjogIk9yZGVyIG5vdyIsICLYp9i32YTYqCDZgtix',
'2YrYqNmL2KciOiAiT3JkZXIgc29vbiIsICLYp9mE2LTZh9ixIjogIk1vbnRoIiwgItiq2LXYr9mK',
'2LEg2KfZhNiq2YLYsdmK2LEiOiAiRXhwb3J0IHJlcG9ydCIsICLYpdis2YXYp9mE2Yog2KfZhNi1',
'2LHZgSI6ICJUb3RhbCBpc3N1ZWQiLCAi2YXYsdiq2KzYudin2Kog2LXYp9mE2K3YqSI6ICJVc2Fi',
'bGUgcmV0dXJucyIsICLYtdin2YHZiiDZhdmG2LAg2KjYr9in2YrYqSDYp9mE2LPZhtipIjogIk5l',
'dCBzaW5jZSBKYW51YXJ5IiwgItij2LXZhtin2YEg2KrYrdiq2KfYrCDYt9mE2KgiOiAiSXRlbXMg',
'dG8gcmVvcmRlciIsICLYtdix2YEg2KfZhNi02YfYsSI6ICJJc3N1ZWQgdGhpcyBtb250aCIsICLZ',
'hdix2KrYrNi5IjogIlJldHVybmVkIiwgIti12KfZgdmKIjogIk5ldCIsICLZhdmG2LAg2KjYr9in',
'2YrYqSDYp9mE2LPZhtipIjogIlllYXIgdG8gZGF0ZSIsICLYp9mE2YXYqtmI2LPYtyDYp9mE2LTZ',
'h9ix2YoiOiAiTW9udGhseSBhdmVyYWdlIiwgItin2YTYsdi12YrYryI6ICJCYWxhbmNlIiwgIti0',
'2YfZiNixINin2YTYqti62LfZitipIjogIk1vbnRocyBvZiBjb3ZlciIsICLYqtmG2KjZitmHINin',
'2YTYt9mE2KgiOiAiUmVvcmRlciBhbGVydCIsICLZhNinINmK2YjYrNivINi12LHZgSDYo9mIINin',
'2LHYqtis2KfYuSDZgdmKINmH2LDZhyDYp9mE2YHYqtix2KkiOiAiTm8gaXNzdWVzIG9yIHJldHVy',
'bnMgaW4gdGhpcyBwZXJpb2QiLCAi2LXYp9mB2Yog2KfZhNin2LPYqtmH2YTYp9mDIjogIk5ldCBj',
'b25zdW1wdGlvbiIsICLYp9mE2LXYsdmBIOKIkiDYp9mE2YXYsdiq2KzYuSDYp9mE2LXYp9mE2K0u',
'IMKr2KfYt9mE2Kgg2YLYsdmK2KjZi9inwrsg2LnZhtiv2YXYpyDYqti62LfZiiDYp9mE2YPZhdmK',
'2Kkg2KPZgtmEINmF2YYiOiAiSXNzdWUg4oiSIHVzYWJsZSByZXR1cm5zLiBcIk9yZGVyIHNvb25c',
'IiB3aGVuIHRoZSBzdG9jayBjb3ZlcnMgbGVzcyB0aGFuIiwgIti02YfYsSAo2YXYr9ipINin2YTY',
'qtmI2LHZitivINin2YTZhdmB2KrYsdi22Kkg2YHZiiDYp9mE2LTZitiqIjogIm1vbnRoKHMpIChs',
'ZWFkIHRpbWUgYXNzdW1lZCBpbiB0aGUgc2hlZXQiLCAi2KrYs9mE2YrZhSDYudmH2K/YqSI6ICJI',
'YW5kIG91dCBhIHRvb2wiLCAi2YPZiNivINin2YTYo9iv2KfYqSI6ICJUb29sIGNvZGUiLCAi2KfZ',
'hNij2K/Yp9ipIC8g2KfZhNis2YfYp9iyIjogIlRvb2wgLyBpbnN0cnVtZW50IiwgItiq2KfYsdmK',
'2K4g2KfZhNi12LHZgSI6ICJJc3N1ZSBkYXRlIiwgItmF2YjYudivINin2YTYpdix2KzYp9i5INin',
'2YTZhdiq2YjZgti5IjogIkV4cGVjdGVkIHJldHVybiBkYXRlIiwgItiq2LPYrNmK2YQg2KfZhNi5',
'2YfYr9ipIjogIlNhdmUgY3VzdG9keSIsICLYp9mE2KPYr9in2KkiOiAiVG9vbCIsICLYp9mE2YXY',
'r9ipINio2KfZhNij2YrYp9mFIjogIkRheXMiLCAi2LHYrNi52KoiOiAiUmV0dXJuZWQgb24iLCAi',
'2YXYqtij2K7YsdipIjogIk92ZXJkdWUiLCAi2YHZiiDYp9mE2LnZh9iv2KkiOiAiSW4gY3VzdG9k',
'eSIsICLYp9iz2KrZhNin2YUiOiAiUmVjZWl2ZSBiYWNrIiwgItmE2Kcg2KrZiNis2K8g2LnZh9iv',
'INmF2LPYrNmE2Kkg2KjYudivIjogIk5vIGN1c3RvZHkgcmVjb3JkcyB5ZXQiLCAi2K3Zgdi4INmF',
'2YTYtdmC2KfYqiDYp9mE2LXZgdit2Kkg2YPYtdmI2LHYqSI6ICJTYXZlIHRoaXMgcGFnZSdzIGxh',
'YmVscyBhcyBhbiBpbWFnZSIsICLYp9mE2YXZhNi12YLYp9iqINio2YbZgdizINi12YrYutipINin',
'2YTYtNmK2KrYjCDZgdin2YTZhdmE2LXZgtin2Kog2KfZhNmF2LfYqNmI2LnYqSDZgtio2YQg2YPY',
'r9mHINiq2LTYqti62YQiOiAiTGFiZWxzIHVzZSB0aGUgc2FtZSBmb3JtYXQgYXMgdGhlIHNoZWV0',
'LCBzbyBsYWJlbHMgYWxyZWFkeSBwcmludGVkIGtlZXAgd29ya2luZyIsICLYqti52LDYsSDYp9mE',
'2K3Zgdi4INmH2YbYpyI6ICJDb3VsZCBub3Qgc2F2ZSBoZXJlIiwgItin2YTYrdmB2Lgg2LrZitix',
'INmF2KrYp9itINmB2Yog2YfYsNinINin2YTYudix2LYiOiAiU2F2aW5nIGlzIG5vdCBhdmFpbGFi',
'bGUgaW4gdGhpcyB2aWV3IiwgItmG2LnZhSI6ICJZZXMiLCAi2KrYo9mD2YrYryDYp9mE2KXZhNi6',
'2KfYoSI6ICJDb25maXJtIGNhbmNlbCIsICLYp9iu2KrYsSDYp9mE2YLYp9im2YUg2KjYp9mE2KzY',
'sdivIjogIlNlbGVjdCB3aG8gY291bnRlZCIsICLYrNix2K8iOiAiQ291bnQiLCAi2KfZhNix2LXZ',
'itivINmF2LfYp9io2YIiOiAiQmFsYW5jZSBtYXRjaGVzIiwgItiq2YUg2KrYs9is2YrZhCDYqtiz',
'2YjZitipINin2YTYrNix2K8iOiAiQ291bnQgYWRqdXN0bWVudCBzYXZlZCIsICLYp9iu2KrYsSDY',
'tdmG2YHZi9inINi12K3Zitit2YvYpyI6ICJTZWxlY3QgYSB2YWxpZCBpdGVtIiwgItin2YTZg9mF',
'2YrYqSDZitis2Kgg2KPZhiDYqtiy2YrYryDYudmGINi12YHYsSI6ICJRdWFudGl0eSBtdXN0IGJl',
'IG1vcmUgdGhhbiB6ZXJvIiwgItin2K7YqtixINin2YTZhdiz2KrZhNmFINmI2KfZhNmF2Y/Ys9mE',
'2ZDZkdmFIjogIlNlbGVjdCByZWNlaXZlciBhbmQgaXNzdWVyIiwgItin2YTZg9mF2YrYqSDYo9mD',
'2KjYsSDZhdmGINin2YTZhdiq2KfYrSI6ICJRdWFudGl0eSBpcyBtb3JlIHRoYW4gYXZhaWxhYmxl',
'IiwgItiq2YUg2KrYs9is2YrZhCI6ICJTYXZlZDoiLCAi2YfYsNinINin2YTZg9mI2K8g2YXYs9iq',
'2K7Yr9mFINmF2YYg2YLYqNmEIjogIlRoaXMgY29kZSBpcyBhbHJlYWR5IHVzZWQiLCAi2KrZhSDY',
'p9mE2K3Zgdi4IjogIlNhdmVkIiwgItin2K7YqtixINin2YTZhdiz2KrZhNmFIjogIlNlbGVjdCB0',
'aGUgcmVjZWl2ZXIiLCAi2KrZhSDYqtiz2KzZitmEINin2YTYudmH2K/YqSI6ICJDdXN0b2R5IHNh',
'dmVkIiwgItmF2LPYrSDZiNis2LHYryBRUiI6ICJRUiBzY2FuICYgY291bnQiLCAi2YXZhNi12YLY',
'p9iqIFFSIjogIlFSIGxhYmVscyIsICLYqti52K/ZitmEIjogIkVkaXQiLCAi2KrYs9is2YrZhCI6',
'ICJTYXZlIiwgIti12YbZgSI6ICJpdGVtIiwgItis2LHYryBRUiI6ICJRUiBjb3VudCJ9OwpPYmpl',
'Y3QuYXNzaWduKEQseyLYp9mE2KPYsdi12K/YqSI6IkJhbGFuY2VzIiwi2KfZhNiz2YbYqSI6Illl',
'YXIiLCLYp9mE2LTZh9ixIjoiTW9udGgiLCLZg9mEINin2YTYs9mG2YjYp9iqIjoiQWxsIHllYXJz',
'Iiwi2YPZhCDYp9mE2LTZh9mI2LEiOiJBbGwgbW9udGhzIiwi2YXZhiDZitmI2YUiOiJGcm9tIiwi',
'2KXZhNmJINmK2YjZhSI6IlRvIiwi2KfZhNi52LHYtiDYqNmAIjoiVmlldyBieSIsItiq2YTZgtin',
'2KbZiiI6IkF1dG8iLCLZitmI2YUiOiJEYXkiLCLYs9mG2KkiOiJZZWFyIiwi2KfZhNmK2YjZhSI6',
'IlRvZGF5Iiwi2YfYsNinINin2YTYtNmH2LEiOiJUaGlzIG1vbnRoIiwi2YfYsNmHINin2YTYs9mG',
'2KkiOiJUaGlzIHllYXIiLCLYp9mE2YHYqtix2Kkg2KfZhNmF2LnYsdmI2LbYqSI6IlBlcmlvZCBz',
'aG93biIsItix2LXZitivINij2YjZhCDYp9mE2YHYqtix2KkiOiJPcGVuaW5nIGJhbGFuY2UiLCLY',
'pdis2YXYp9mE2Yog2KfZhNmI2KfYsdivIjoiVG90YWwgaW4iLCLYpdis2YXYp9mE2Yog2KfZhNi1',
'2KfYr9ixIjoiVG90YWwgb3V0Iiwi2LHYtdmK2K8g2KLYrtixINin2YTZgdiq2LHYqSI6IkNsb3Np',
'bmcgYmFsYW5jZSIsItmI2K3Yr9in2Kog2YXYqtin2K3YqSAo2KLYrtixINin2YTZgdiq2LHYqSki',
'OiJBdmFpbGFibGUgdW5pdHMgKHBlcmlvZCBlbmQpIiwi2YHYrdmI2LXYp9iqINin2YTZhdi32KfY',
'qNmC2KkiOiJSZWNvbmNpbGlhdGlvbiBjaGVja3MiLCLYqtmC2K/Zitix2YoiOiJFc3RpbWF0ZWQi',
'LCLZgdi52YTZiiI6IkFjdHVhbCIsItiq2YHYtdmK2YQg2KfZhNij2LXZhtin2YEiOiJJdGVtIGRl',
'dGFpbCIsItiq2LXYr9mK2LEgRXhjZWwvQ1NWIjoiRXhwb3J0IEV4Y2VsL0NTViIsItin2YTZgdiq',
'2LHYqSI6IlBlcmlvZCIsItmI2KfYsdivIjoiSW4iLCLZhdix2KrYrNi5INiz2YTZitmFIjoiUmV0',
'dXJuZWQgT0siLCLYtdix2YEiOiJJc3N1ZSIsItii2K7YsSDYp9mE2YHYqtix2KkiOiJDbG9zaW5n',
'Iiwi2KPZiNmEINin2YTZgdiq2LHYqSI6Ik9wZW5pbmciLCLYp9iz2KrZhNin2YUiOiJSZWNlaXB0',
'Iiwi2KrYrdmI2YrZhCDZiNin2LHYryI6IlRyYW5zZmVyIGluIiwi2KrYrdmI2YrZhCDYtdin2K/Y',
'sSI6IlRyYW5zZmVyIG91dCIsItiq2LPZiNmK2KkgKOKIkikiOiJBZGp1c3QgKOKIkikiLCLYqtin',
'2YTZgSDYsdin2KzYuSI6IkRhbWFnZWQgcmV0dXJuZWQiLCLYpdi42YfYp9ixINin2YTYo9i12YbY',
'p9mBINio2K/ZiNmGINit2LHZg9ipIjoiU2hvdyBpdGVtcyB3aXRoIG5vIG1vdmVtZW50Iiwi2KXZ',
'hti02KfYoSDYrdiz2KfYqCDYp9mE2YXYr9mK2LEiOiJDcmVhdGUgYWRtaW4gYWNjb3VudCIsItiq',
'2LPYrNmK2YQg2KfZhNiv2K7ZiNmEIjoiU2lnbiBpbiJ9KTsKT2JqZWN0LmFzc2lnbihELHsi2LPZ',
'htiv2KfYqiDYp9mE2LnZh9iv2KkiOiAiQ3VzdG9keSBmb3JtcyIsICLYs9mG2K8g2LnZh9iv2Kkg',
'2KzYr9mK2K8iOiAiTmV3IGN1c3RvZHkgZm9ybSIsICLYs9mG2K8g2YjYp9it2K8g2YXZhdmD2YYg',
'2YrYttmFINij2LXZhtin2YEg2YPYqtmK2LHYjCDZhNmD2YQg2LXZhtmBINi12YjYsdip2Iwg2YjZ',
'itiq2LfYqNi5INmE2YTYqtmI2YLZiti5IjogIk9uZSBmb3JtIGNhbiBob2xkIG1hbnkgaXRlbXMs',
'IGVhY2ggd2l0aCBhIHBob3RvLCBhbmQgaXMgcHJpbnRlZCBmb3Igc2lnbmF0dXJlcyIsICLYsdmC',
'2YUg2KfZhNiz2YbYryI6ICJGb3JtIE5vLiIsICLYudiv2K8g2KfZhNio2YbZiNivIjogIkl0ZW1z',
'IiwgItmB2Yog2KfZhNi52YfYr9ipIjogIkluIGN1c3RvZHkiLCAi2LHYrNi5INis2LLYoSI6ICJQ',
'YXJ0bHkgcmV0dXJuZWQiLCAi2LHYrNi52Kog2YPZhNmH2KciOiAiQWxsIHJldHVybmVkIiwgIti5',
'2LHYtiDZiNi32KjYp9i52KkiOiAiVmlldyAmIHByaW50IiwgItmE2Kcg2KrZiNis2K8g2LPZhtiv',
'2KfYqiDYudmH2K/YqSDYqNi52K8iOiAiTm8gY3VzdG9keSBmb3JtcyB5ZXQiLCAi2KfZhNij2K/Y',
'p9ipIC8g2KfZhNi12YbZgSI6ICJUb29sIC8gaXRlbSIsICLZhNinINiq2YjYrNivINi12YjYsdip',
'IjogIk5vIHBob3RvIiwgItiq2LrZitmK2LEg2KfZhNi12YjYsdipIjogIkNoYW5nZSBwaG90byIs',
'ICLYtdmI2ZHYsSDYo9mIINin2K7YqtixINi12YjYsdipIjogIlRha2Ugb3IgY2hvb3NlIGEgcGhv',
'dG8iLCAi2K3YsNmBINin2YTYqNmG2K8iOiAiUmVtb3ZlIGl0ZW0iLCAi2KXYttin2YHYqSDYqNmG',
'2K8iOiAiQWRkIGl0ZW0iLCAi2K3Zgdi4INin2YTYs9mG2K8iOiAiU2F2ZSBmb3JtIiwgItin2YTZ',
'hdiz2KrZhNmFIjogIlJlY2VpdmVyIiwgIti32KjYp9i52Kkg2YTZhNiq2YjZgtmK2LkiOiAiUHJp',
'bnQgZm9yIHNpZ25hdHVyZXMiLCAi2KrYs9is2YrZhCDYp9mE2KXYsdis2KfYuSI6ICJSZWNvcmQg',
'cmV0dXJuIiwgItix2KzYuSI6ICJSZXR1cm5lZCIsICLYrdiw2YEg2KfZhNiz2YbYryI6ICJEZWxl',
'dGUgZm9ybSIsICLYqtij2YPZitivINit2LDZgSDYp9mE2LPZhtivIjogIkNvbmZpcm0gZGVsZXRl',
'IiwgItin2YTYqNmG2K8iOiAiSXRlbSIsICLYs9mG2K8g2KrYs9mE2YrZhSDYudmH2K/YqSDYtNiu',
'2LXZitipIjogIlBlcnNvbmFsIGN1c3RvZHkgaGFuZG92ZXIgZm9ybSIsICLYqNmK2KfZhtin2Kog',
'2KfZhNiz2YbYryI6ICJGb3JtIGRldGFpbHMiLCAi2KjZhtmI2K8g2KfZhNi52YfYr9ipIjogIkN1',
'c3RvZHkgaXRlbXMiLCAi2KfZhNi12YjYsdipIjogIlBob3RvIiwgItin2YTYqtmI2YLZiti5Ijog',
'IlNpZ25hdHVyZSIsICLYo9mC2LEg2KPZhtinIjogIkksIiwgItio2KfYs9iq2YTYp9mFINin2YTY',
'o9iv2YjYp9iqINmI2KfZhNmF2LnYr9in2Kog2KfZhNmF2KjZitmG2Kkg2KPYudmE2KfZhyDZiNi1',
'2YjYsdmH2Kcg2KfZhNmF2LHZgdmC2Kkg2KjYrdin2YTYqtmH2Kcg2KfZhNmF2YjYttit2KnYjCDZ',
'iNij2KrYudmH2K8g2KjYp9mE2YXYrdin2YHYuNipINi52YTZitmH2Kcg2YjYpdi52KfYr9iq2YfY',
'pyDYudmG2K8g2KfZhNi32YTYqCDYo9mIINi52YbYryDYp9mG2KrZh9in2KEg2KfZhNi52YXZhNiM',
'INmI2KPYqtit2YXZhCDZhdiz2KTZiNmE2YrYqSDZgdmC2K/Zh9inINij2Ygg2KrZhNmB2YfYpyI6',
'ICJhY2tub3dsZWRnZSByZWNlaXZpbmcgdGhlIHRvb2xzIGFuZCBlcXVpcG1lbnQgbGlzdGVkIGFi',
'b3ZlIGFuZCBzaG93biBpbiB0aGUgYXR0YWNoZWQgcGhvdG9zLCBpbiB0aGUgY29uZGl0aW9uIHN0',
'YXRlZCwgYW5kIHVuZGVydGFrZSB0byB0YWtlIGNhcmUgb2YgdGhlbSBhbmQgcmV0dXJuIHRoZW0g',
'b24gcmVxdWVzdCBvciBhdCB0aGUgZW5kIG9mIHdvcmssIGFuZCBhY2NlcHQgcmVzcG9uc2liaWxp',
'dHkgZm9yIHRoZWlyIGxvc3Mgb3IgZGFtYWdlIiwgItin2YPYqtioINin2LPZhSDYp9mE2YXYs9iq',
'2YTZhSI6ICJFbnRlciB0aGUgcmVjZWl2ZXIncyBuYW1lIiwgItin2K7YqtixINin2YTZhdmP2LPZ',
'hNmQ2ZHZhSI6ICJTZWxlY3QgdGhlIGlzc3VlciIsICLYp9mD2KrYqCDYp9iz2YUg2YPZhCDYqNmG',
'2K8iOiAiRW50ZXIgYSBuYW1lIGZvciBldmVyeSBpdGVtIiwgItmE2KfYstmFINi12YjYsdipINmE',
'2YPZhCDYqNmG2K8iOiAiRXZlcnkgaXRlbSBuZWVkcyBhIHBob3RvIiwgItiq2YUg2K3Zgdi4INin',
'2YTYs9mG2K8iOiAiRm9ybSBzYXZlZCIsICLYqti52LDYsSDYqtis2YfZitiyINin2YTYtdmI2LHY',
'qSI6ICJDb3VsZCBub3QgcHJlcGFyZSB0aGUgcGhvdG8iLCAi2LHZgdi5INin2YTYtdmI2LHYqSDZ',
'hNmFINmK2KrZhS4g2KrYo9mD2K8g2YXZhiDYp9mE2KfYqti12KfZhCDZiNmF2YYg2LXZhNin2K3Z',
'itipINin2YTYqti52K/ZitmEIjogIlBob3RvIHVwbG9hZCBmYWlsZWQuIENoZWNrIHlvdXIgY29u',
'bmVjdGlvbiBhbmQgZWRpdCBwZXJtaXNzaW9uIiwgItmF2LPYp9it2Kkg2KfZhNmF2KrYtdmB2K0g',
'2YXZhdiq2YTYptip2Iwg2KfZhNi12YjYsdipINmE2YUg2KrZj9it2YHYuCI6ICJCcm93c2VyIHN0',
'b3JhZ2UgaXMgZnVsbCwgdGhlIHBob3RvIHdhcyBub3Qgc2F2ZWQifSk7Ck9iamVjdC5hc3NpZ24o',
'RCx7Itis2LHYryDYtNmH2LHZiiDZg9in2YXZhDog2KfZgdiq2KrYp9it2Yog2YjZiNin2LHYryDZ',
'iNi12KfYr9ixINmI2K7Yqtin2YXZiiDZiNiq2KfZhNmBIjogIkZ1bGwgbW9udGhseSBzdG9ja3Rh',
'a2U6IG9wZW5pbmcsIGluLCBvdXQsIGNsb3NpbmcsIGRhbWFnZWQiLCAi2KrZgtix2YrYsSDYrdix',
'2YPYp9iqINin2YTYtNmH2LEiOiAiTW9udGhseSBtb3ZlbWVudHMgcmVwb3J0IiwgItmF2YTYrti1',
'INin2YTYtNmH2LEiOiAiTW9udGggc3VtbWFyeSIsICLYp9iz2KrZhdin2LHYqSDYudmH2K/YqSDY',
'tNiu2LXZitipIjogIlBlcnNvbmFsIGN1c3RvZHkgZm9ybSIsICLYp9mE2KzYsdivINin2YTYtNmH',
'2LHZiiDYp9mE2YPYp9mF2YQg2YrYqNiv2KMg2YXZhiDYr9mK2LPZhdio2LEgMjAyNiAo2LHYtdmK',
'2K8g2KPZiNmEINin2YTZhdiv2KkgMzAg2YbZiNmB2YXYqNixKS4g2KfYrtiq2LEg2K/Zitiz2YXY',
'qNixINij2Ygg2KjYudiv2YciOiAiRnVsbCBtb250aGx5IHN0b2NrdGFrZSBzdGFydHMgaW4gRGVj',
'ZW1iZXIgMjAyNiAob3BlbmluZyBiYWxhbmNlIDMwIE5vdmVtYmVyKS4gUGljayBEZWNlbWJlciBv',
'ciBsYXRlciIsICLYp9mE2LHYtdmK2K8g2KfZhNin2YHYqtiq2KfYrdmKICjYqNiv2YjZhiDYp9mE',
'2KrYp9mE2YEpIjogIk9wZW5pbmcgYmFsYW5jZSAoZXhjbHVkaW5nIGRhbWFnZWQpIiwgItin2YTY',
'sdi12YrYryDYp9mE2KfZgdiq2KrYp9it2YoiOiAiT3BlbmluZyBiYWxhbmNlIiwgItmI2KfYsdiv',
'IjogIkluIiwgIti12KfYr9ixIjogIk91dCIsICLYp9mE2LHYtdmK2K8g2KfZhNiu2KrYp9mF2Yoi',
'OiAiQ2xvc2luZyBiYWxhbmNlIiwgItiq2KfZhNmBINin2YTYtNmH2LEiOiAiRGFtYWdlZCB0aGlz',
'IG1vbnRoIiwgItil2KzZhdin2YTZiiDYp9mE2KrYp9mE2YEg2KLYrtixINin2YTYtNmH2LEiOiAi',
'VG90YWwgZGFtYWdlZCBhdCBtb250aCBlbmQiLCAi2KfZhNil2KzZhdin2YTZiiI6ICJUb3RhbCIs',
'ICLYqNmG2K8iOiAibGluZXMiLCAi2KfZhNis2LHYryDYp9mE2YPYp9mF2YQiOiAiRnVsbCBzdG9j',
'a3Rha2UiLCAi2KfZhNix2LXZitivINin2YTYp9mB2KrYqtin2K3ZiiDZiNin2YTYrtiq2KfZhdmK',
'INmH2Ygg2KfZhNmF2KrYp9itINmB2YLYtyAo2KjYr9mI2YYg2KfZhNiq2KfZhNmBKSI6ICJvcGVu',
'aW5nIGFuZCBjbG9zaW5nIGFyZSBhdmFpbGFibGUgc3RvY2sgb25seSAoZXhjbHVkaW5nIGRhbWFn',
'ZWQpIiwgItin2YTYudmG2KfYtdixINin2YTYqtin2YTZgdipINiu2YTYp9mEINin2YTYtNmH2LEi',
'OiAiRGFtYWdlZCBpdGVtcyBkdXJpbmcgdGhlIG1vbnRoIiwgItmE2Kcg2KrZiNis2K8g2LnZh9iv',
'INmF2YHYqtmI2K3YqSI6ICJObyBvcGVuIGN1c3RvZHkiLCAi2KfZhNi52YfYr9ipINin2YTYtNiu',
'2LXZitipIjogIlBlcnNvbmFsIGN1c3RvZHkiLCAi2YPZiNivINin2YTYo9iv2KfYqSI6ICJUb29s',
'IGNvZGUiLCAi2KrYp9ix2YrYriDYp9mE2LXYsdmBIjogIklzc3VlIGRhdGUiLCAi2YXZiNi52K8g',
'2KfZhNil2LHYrNin2LkiOiAiUmV0dXJuIGR1ZSIsICLYo9mC2LEg2KPZhtinIjogIkksIiwgItio',
'2KfYs9iq2YTYp9mFINin2YTYo9iv2YjYp9iqINmI2KfZhNmF2LnYr9in2Kog2KfZhNmF2KjZitmG',
'2Kkg2KPYudmE2KfZhyDYqNit2KfZhNipINiz2YTZitmF2KnYjCDZiNij2KrYudmH2K8g2KjYp9mE',
'2YXYrdin2YHYuNipINi52YTZitmH2Kcg2YjYpdi52KfYr9iq2YfYpyDYudmG2K8g2KfZhNi32YTY',
'qCDYo9mIINi52YbYryDYp9mG2KrZh9in2KEg2KfZhNi52YXZhNiMINmI2KPYqtit2YXZhCDZhdiz',
'2KTZiNmE2YrYqSDZgdmC2K/Zh9inINij2Ygg2KrZhNmB2YfYpyI6ICJhY2tub3dsZWRnZSByZWNl',
'aXZpbmcgdGhlIHRvb2xzIGFuZCBlcXVpcG1lbnQgbGlzdGVkIGFib3ZlIGluIGdvb2QgY29uZGl0',
'aW9uLCBhbmQgdW5kZXJ0YWtlIHRvIHRha2UgY2FyZSBvZiB0aGVtIGFuZCByZXR1cm4gdGhlbSBv',
'biByZXF1ZXN0IG9yIGF0IHRoZSBlbmQgb2Ygd29yaywgYW5kIGFjY2VwdCByZXNwb25zaWJpbGl0',
'eSBmb3IgdGhlaXIgbG9zcyBvciBkYW1hZ2UiLCAi2KfZhNmF2LPYqtmE2YUiOiAiUmVjZWl2ZXIi',
'LCAi2KfZhNi02K7YtSI6ICJQZXJzb24iLCAi2YPZhCDYo9i12K3Yp9ioINin2YTYudmH2K/YqSI6',
'ICJBbGwgY3VzdG9keSBob2xkZXJzIiwgItin2YTYo9i12YbYp9mBINin2YTZhNmKINmE2YfYpyDY',
'sdi12YrYryDYo9mIINit2LHZg9ipINmB2YLYtyI6ICJPbmx5IGl0ZW1zIHdpdGggYmFsYW5jZSBv',
'ciBtb3ZlbWVudCIsICLZhtiz2K4g2YTZhNi12YLZhyDZgdmKIFdvcmQiOiAiQ29weSB0byBwYXN0',
'ZSBpbnRvIFdvcmQiLCAi2KrZhSDYp9mE2YbYs9iuLiDYp9mE2LXZgtmHINmB2YogV29yZCI6ICJD',
'b3BpZWQuIFBhc3RlIGl0IGludG8gV29yZCIsICLYqti52LDYsSDYp9mE2YbYs9iuLiDYrdiv2K8g',
'2KfZhNis2K/ZiNmEINmI2KfZhtiz2K7ZhyDZitiv2YjZitmL2KciOiAiQ291bGQgbm90IGNvcHku',
'IFNlbGVjdCB0aGUgdGFibGUgYW5kIGNvcHkgaXQgbWFudWFsbHkiLCAi2KfZhNiz2YbZiNin2Kog',
'2KfZhNiz2KfYqNmC2KkiOiAiUHJldmlvdXMgeWVhcnMiLCAi2LPZhtipIDIwMjYg2YXYr9mF2KzY',
'qS4g2KrZgtiv2LEg2KrYttmK2YEg2LPZhtmI2KfYqiDZgtio2YTZh9inINmE2KrYuNmH2LEg2YHZ',
'iiDYp9mE2YTZiNit2Kkg2YjYqtmC2LHZitixINin2YTYp9iz2KrZh9mE2KfZgyDZiNin2YTYs9is',
'2YQg2YjYqtmC2KfYsdmK2LEg2KfZhNit2LHZg9in2KoiOiAiMjAyNiBpcyBidWlsdCBpbi4gWW91',
'IGNhbiBhZGQgZWFybGllciB5ZWFycyB0byBzaG93IGluIHRoZSBkYXNoYm9hcmQsIGNvbnN1bXB0',
'aW9uIHJlcG9ydCwgbG9nIGFuZCBtb3ZlbWVudCByZXBvcnRzIiwgItmB2Yog2YjYtti5INin2YTY',
'tNmK2Ko6INij2LbZgSDYqtin2KggSGlzdG9yeV8yMDI1INio2YbZgdizINiq2LHYqtmK2Kgg2KPY',
'udmF2K/YqSBIaXN0b3J5XzIwMjYiOiAiSW4gc2hlZXQgbW9kZTogYWRkIGEgSGlzdG9yeV8yMDI1',
'IHRhYiB3aXRoIHRoZSBzYW1lIGNvbHVtbnMgYXMgSGlzdG9yeV8yMDI2IiwgItit2LHZg9ipIjog',
'Im1vdmVtZW50cyIsICLZhNinINiq2YjYrNivINiz2YbZiNin2Kog2LPYp9io2YLYqSDYqNi52K8i',
'OiAiTm8gcHJldmlvdXMgeWVhcnMgeWV0IiwgItit2LDZgSI6ICJEZWxldGUiLCAi2KfYs9iq2YrY',
'sdin2K8g2LPZhtipINmF2YYg2YXZhNmBIENTViI6ICJJbXBvcnQgYSB5ZWFyIGZyb20gYSBDU1Yg',
'ZmlsZSIsICLYp9mE2KPYudmF2K/YqSDYp9mE2YXYt9mE2YjYqNipIjogIlJlcXVpcmVkIGNvbHVt',
'bnMiLCAi2KPZiCI6ICJvciIsICLZiNin2K7YqtmK2KfYsdmKIjogIm9wdGlvbmFsIiwgItin2YTY',
's9mG2YjYp9iqINin2YTYs9in2KjZgtipINmE2YTZhdi52YTZiNmF2KfYqiDZiNin2YTYqtmC2KfY',
'sdmK2LEg2YHZgti3INmI2YTYpyDYqti62YrYsSDYp9mE2KPYsdi12K/YqSI6ICJQcmV2aW91cyB5',
'ZWFycyBhcmUgZm9yIGluZm9ybWF0aW9uIGFuZCByZXBvcnRzIG9ubHkgYW5kIGRvIG5vdCBjaGFu',
'Z2UgYmFsYW5jZXMiLCAi2YHZiiDZiNi22Lkg2KfZhNi02YrYqjog2KPYttmBINiq2KfYqCI6ICJJ',
'biBzaGVldCBtb2RlOiBhZGQgYSB0YWIiLCAi2KjZhtmB2LMg2KrYsdiq2YrYqCDYo9i52YXYr9ip',
'IjogIndpdGggdGhlIHNhbWUgY29sdW1ucyBhcyIsICLZiNmH2YrYuNmH2LEg2KrZhNmC2KfYptmK',
'2YvYpyI6ICJhbmQgaXQgd2lsbCBhcHBlYXIgYXV0b21hdGljYWxseSIsICLYp9mE2YXZhNmBINmB',
'2KfYttmKIjogIlRoZSBmaWxlIGlzIGVtcHR5IiwgItin2YTZhdmE2YEg2YTYp9iy2YUg2YrYrdiq',
'2YjZiiDYo9i52YXYr9ipOiDYp9mE2KrYp9ix2YrYriDZiNin2YTYrdix2YPYqSDZiNin2YTYtdmG',
'2YEg2YjYp9mE2YPZhdmK2KkiOiAiVGhlIGZpbGUgbXVzdCBjb250YWluIGNvbHVtbnM6IGRhdGUs',
'IGV2ZW50LCBpdGVtIGFuZCBxdWFudGl0eSIsICLZhdinINmB2YrYtCDYtdmB2YjZgSDYtdin2YTY',
'rdipLiDYp9mE2KrZiNin2LHZitiuINmE2KfYstmFINiq2YPZiNmGINmC2KjZhCAyMDI2IjogIk5v',
'IHZhbGlkIHJvd3MuIERhdGVzIG11c3QgYmUgYmVmb3JlIDIwMjYiLCAi2KfYqtis2KfZh9mEIjog',
'Imlnbm9yZWQiLCAi2LXZgSDYutmK2LEg2LXYp9mE2K0iOiAiaW52YWxpZCByb3dzIiwgItiq2YUg',
'2KfYs9iq2YrYsdin2K8iOiAiSW1wb3J0ZWQiLCAi2YXYs9in2K3YqSDYp9mE2YXYqti12YHYrSDZ',
'hdmF2KrZhNim2KnYjCDYp9mE2LPZhtipINmE2YUg2KrZj9it2YHYuCI6ICJCcm93c2VyIHN0b3Jh',
'Z2UgaXMgZnVsbCwgdGhlIHllYXIgd2FzIG5vdCBzYXZlZCIsICLYp9mE2K3YsNmBINmE2YUg2YrY',
'qtmFIjogIkRlbGV0ZSBmYWlsZWQifSk7Ck9iamVjdC5hc3NpZ24oRCx7Iti32KjYp9i52Kkg2YhX',
'b3JkIjogIlByaW50ICYgV29yZCIsICLYp9mE2KXYudiv2KfYr9in2KoiOiAiU2V0dGluZ3MiLCAi',
'2KfZhNiq2YLYsdmK2LEg2KfZhNi02YfYsdmKIjogIk1vbnRobHkgcmVwb3J0IiwgItit2LHZg9ip',
'INin2YTZhdiu2LLZhiDYrtmE2KfZhCDYp9mE2LTZh9ixIjogIldhcmVob3VzZSBtb3ZlbWVudHMg',
'aW4gdGhlIG1vbnRoIiwgItmI2LHZgtipINis2LHYryDZhNmE2KrYudio2KbYqSI6ICJCbGFuayBz',
'dG9ja3Rha2Ugc2hlZXQiLCAi2YbYqtmK2KzYqSDYrNmE2LPYqSDYp9mE2KzYsdivIjogIkNvdW50',
'IHNlc3Npb24gcmVzdWx0IiwgItmB2LHZiNmC2KfYqiDYp9mE2KzYsdivINiu2YTYp9mEINin2YTY',
'tNmH2LEiOiAiQ291bnQgZGlmZmVyZW5jZXMgaW4gdGhlIG1vbnRoIiwgItij2LHYtdiv2Kkg2KLY',
'rtixINin2YTYtNmH2LEiOiAiTW9udGgtZW5kIGJhbGFuY2VzIiwgItij2YXZitmGINin2YTZhdiu',
'2LLZhiI6ICJTdG9yZWtlZXBlciIsICLYp9mE2YXZh9mG2K/YsyDYp9mE2YXYs9ik2YjZhCI6ICJS',
'ZXNwb25zaWJsZSBlbmdpbmVlciIsICLZhdiv2YrYsSDYp9mE2YXYrtin2LLZhiI6ICJXYXJlaG91',
'c2UgbWFuYWdlciIsICLYp9mE2YLYp9im2YUg2KjYp9mE2KzYsdivIjogIkNvdW50ZWQgYnkiLCAi',
'2LTZh9ixIjogIk1vbnRoIiwgItiq2KfYsdmK2K4iOiAiRGF0ZSIsICLZhdiu2LLZhiI6ICJXYXJl',
'aG91c2UiLCAi2KfZhNit2LHZg9in2KoiOiAiTW92ZW1lbnRzIiwgItiq2LPZiNmK2KfYqiDYp9mE',
'2KzYsdivIjogIkNvdW50IGFkanVzdG1lbnRzIiwgItin2YTYo9i12YbYp9mBIjogIkl0ZW1zIiwg',
'ItmFIjogIiMiLCAi2LHYtdmK2K8g2KfZhNmG2LjYp9mFIjogIlN5c3RlbSBiYWxhbmNlIiwgItin',
'2YTYudiv2K8g2KfZhNmB2LnZhNmKIjogIkFjdHVhbCBjb3VudCIsICLZhdmE2KfYrdi42KfYqiI6',
'ICJOb3RlcyIsICLZhdi32KfYqNmCIjogIk1hdGNoZWQiLCAi2LLZitin2K/YqSI6ICJTdXJwbHVz',
'IiwgIti52KzYsiI6ICJTaG9ydGFnZSIsICLYp9mE2KPYtdmG2KfZgSDYp9mE2KrZiiDYqtmFINis',
'2LHYr9mH2KciOiAiSXRlbXMgY291bnRlZCIsICLYp9mE2YbYqtmK2KzYqSI6ICJSZXN1bHQiLCAi',
'2KfZhNij2LHYtdiv2KkiOiAiQmFsYW5jZXMiLCAi2KfZhNij2LHYtdiv2Kkg2KrYqNiv2KMg2YXZ',
'hiDYr9mK2LPZhdio2LEgMjAyNiAo2LHYtdmK2K8g2KPZiNmEINin2YTZhdiv2KkgMzAg2YbZiNmB',
'2YXYqNixKS4g2KfYrtiq2KfYsSDYtNmH2LEg2YXZhiDYr9mK2LPZhdio2LEg2KPZiCDYqNi52K/Z',
'hyI6ICJCYWxhbmNlcyBzdGFydCBpbiBEZWNlbWJlciAyMDI2IChvcGVuaW5nIGJhbGFuY2UgMzAg',
'Tm92ZW1iZXIpLiBQaWNrIERlY2VtYmVyIG9yIGxhdGVyIiwgItin2YTYtdix2YEiOiAiSXNzdWVz',
'IiwgItmF2YTYrti1INin2YTYtNmH2LEgKNmD2YXZitin2KopIjogIk1vbnRoIHN1bW1hcnkgKHF1',
'YW50aXRpZXMpIiwgItin2YTYqNmK2KfZhiI6ICJMaW5lIiwgItin2YTZhdi12LHZiNmBIjogIklz',
'c3VlZCIsICLYp9mE2LHYtdmK2K8g2KfZhNit2KfZhNmKIjogIkN1cnJlbnQgYmFsYW5jZSIsICLY',
'p9mE2K3Yp9mE2Kkg2KfZhNit2KfZhNmK2KkiOiAiQ3VycmVudCBzdGF0dXMiLCAi2KPYtdmG2KfZ',
'gSDYtdmP2LHZgdiqINiu2YTYp9mEINin2YTYtNmH2LEg2YjYsdi12YrYr9mH2Kcg2KfZhNit2KfZ',
'hNmKINmG2KfZgti1IjogIkl0ZW1zIGlzc3VlZCB0aGlzIG1vbnRoIHRoYXQgYXJlIG5vdyBsb3ci',
'LCAi2KfZhNit2K8g2KfZhNij2K/ZhtmJIjogIk1pbmltdW0gbGV2ZWwiLCAi2KfZhNmF2YTYp9it',
'2LjYqSI6ICJJc3N1ZSIsICLYudmH2K8g2KfZhNij2K/ZiNin2Kog2KfZhNmF2YHYqtmI2K3YqSDY',
'rdin2YTZitmL2KciOiAiVG9vbHMgY3VycmVudGx5IGluIGN1c3RvZHkiLCAi2YXZiNi52K8g2KfZ',
'hNil2LHYrNin2LkiOiAiUmV0dXJuIGR1ZSIsICLYp9mE2YXYs9iq2YTZhSI6ICJSZWNlaXZlciIs',
'ICLZhtmI2Lkg2KfZhNmI2LHZgtipIjogIlJlcG9ydCB0eXBlIiwgItiq2LXZgdmK2Kkg2KjYp9mE',
'2YXZiNmC2LkiOiAiRmlsdGVyIGJ5IGxvY2F0aW9uIiwgItis2LHYryDYo9i52YXZiSAo2YXZhiDY',
'utmK2LEg2YXYpyDZiti42YfYsSDYsdi12YrYryDYp9mE2YbYuNin2YUpIjogIkJsaW5kIGNvdW50',
'IChoaWRlIHN5c3RlbSBiYWxhbmNlKSIsICLYt9io2KfYudipIC8g2K3Zgdi4IFBERiI6ICJQcmlu',
'dCAvIHNhdmUgYXMgUERGIiwgItiq2YbYstmK2YQgV29yZCI6ICJEb3dubG9hZCBXb3JkIiwgItiq',
'2YbYstmK2YQgRXhjZWwgKENTVikiOiAiRG93bmxvYWQgRXhjZWwgKENTVikiLCAi2KfYs9mFINin',
'2YTYtNix2YPYqSI6ICJDb21wYW55IG5hbWUiLCAi2KfYs9mFINin2YTYqNix2YbYp9mF2KwiOiAi',
'QXBwIG5hbWUiLCAi2YTZiNis2Ygg2KfZhNi02LHZg9ipIjogIkNvbXBhbnkgbG9nbyIsICLZhNmF',
'INmK2KrZhSDYsdmB2Lkg2YTZiNis2Ygg2KjYudivIjogIk5vIGxvZ28gdXBsb2FkZWQgeWV0Iiwg',
'Itin2K7YqtmK2KfYsSDYtdmI2LHYqSDYp9mE2YTZiNis2YgiOiAiQ2hvb3NlIGxvZ28gaW1hZ2Ui',
'LCAi2K3YsNmBINin2YTZhNmI2KzZiCI6ICJSZW1vdmUgbG9nbyIsICLYqNmK2LjZh9ixINmB2Yog',
'2KfZhNmC2KfYptmF2Kkg2YjZgdmKINin2YTYqtmC2KfYsdmK2LEg2KfZhNmF2LfYqNmI2LnYqSDZ',
'iNmF2YTZgSBXb3JkIjogIlNob3duIGluIHRoZSBtZW51LCBwcmludGVkIHJlcG9ydHMgYW5kIHRo',
'ZSBXb3JkIGZpbGUiLCAi2KrZhSDYrdmB2Lgg2KfZhNmE2YjYrNmIIjogIkxvZ28gc2F2ZWQiLCAi',
'2YTYpyDZitmF2YPZhiDYp9mE2KXZhNi62KfYoTog2KfZhNmD2YXZitipINiv2Yog2KfYqti12LHZ',
'gdiqINio2LnYryDZg9iv2Ycg2YjYp9mE2LHYtdmK2K8g2YfZitio2YLZiSDYqNin2YTYs9in2YTY',
'qCI6ICJDYW5ub3QgY2FuY2VsOiB0aGlzIHF1YW50aXR5IHdhcyB1c2VkIHNpbmNlLCBhbmQgdGhl',
'IGJhbGFuY2Ugd291bGQgZ28gbmVnYXRpdmUifSk7Ck9iamVjdC5hc3NpZ24oRCx7Itiq2K7YtdmK',
'2LUg2KfZhNmI2KfYrNmH2KkiOiAiQ3VzdG9taXplIGludGVyZmFjZSIsICLYo9mKINiq2LrZitmK',
'2LEg2KjZitiq2LfYqNmCINmB2YjYsdmL2Kcg2YjYqNmK2KrYrdmB2Lgg2YXYuSDYpdi52K/Yp9iv',
'2KfYqtmDLiDYp9mE2LXZiNixINio2KrYqtit2YHYuCDYudmE2Ykg2KfZhNis2YfYp9iyINiv2Ycg',
'2KjYsy4iOiAiQ2hhbmdlcyBhcHBseSBpbnN0YW50bHkgYW5kIGFyZSBzYXZlZCB3aXRoIHlvdXIg',
'c2V0dGluZ3MuIFBob3RvcyBhcmUga2VwdCBvbiB0aGlzIGRldmljZSBvbmx5LiIsICLYp9mE2YXY',
'uNmH2LEiOiAiQXBwZWFyYW5jZSIsICLYqtmE2YLYp9im2YoiOiAiQXV0byIsICLZgdin2KrYrSI6',
'ICJMaWdodCIsICLYr9in2YPZhiI6ICJEYXJrIiwgItmF2LHZititIjogIkNvbWZvcnRhYmxlIiwg',
'ItmF2LbYutmI2LciOiAiQ29tcGFjdCIsICLZhNmI2YYg2KfZhNiq2YXZitmK2LIg2YjYp9mE2KPY',
'stix2KfYsSI6ICJBY2NlbnQgYW5kIGJ1dHRvbnMgY29sb3IiLCAi2YTZiNmGINin2YTZhdiu2LLZ',
'hiDYp9mE2KPZiNmEIjogIldhcmVob3VzZSAxIGNvbG9yIiwgItmE2YjZhiDYp9mE2YXYrtiy2YYg',
'2KfZhNiq2KfZhtmKIjogIldhcmVob3VzZSAyIGNvbG9yIiwgItmE2YjZhiDYp9mE2YLYp9mK2YXY',
'qSDYp9mE2KzYp9mG2KjZitipIjogIlNpZGViYXIgY29sb3IiLCAi2KfZhNij2YTZiNin2YYg2KfZ',
'hNij2LXZhNmK2KkiOiAiRGVmYXVsdCBjb2xvcnMiLCAi2K3YrNmFINin2YTYrti3INmI2KfZhNi5',
'2YbYp9i12LEiOiAiRm9udCBhbmQgZWxlbWVudCBzaXplIiwgItin2LPYqtiv2KfYsdipINin2YTY',
'stmI2KfZitinIjogIkNvcm5lciByb3VuZG5lc3MiLCAi2KfZhNiu2YTZgdmK2KkiOiAiQmFja2dy',
'b3VuZCIsICLYsdiz2YUg2YXYqtit2LHZgyAo2LTZhdizINiq2LTYsdmCINmI2KrYutix2KgpIjog',
'IkFuaW1hdGVkIHNjZW5lIChzdW5yaXNlIGFuZCBzdW5zZXQpIiwgIti12YjYsSDYrdmC2YrZgtmK',
'2KkiOiAiUmVhbCBwaG90b3MiLCAi2KjYr9mI2YYg2K7ZhNmB2YrYqSI6ICJObyBiYWNrZ3JvdW5k',
'IiwgItiq2LrYt9mK2Kkg2KfZhNiu2YTZgdmK2KkgKNmE2YTZiNi22YjYrSkiOiAiQmFja2dyb3Vu',
'ZCB2ZWlsIChmb3IgY2xhcml0eSkiLCAi2LnYqtin2YXYqSDYp9mE2YPYsdmI2KoiOiAiQ2FyZCBv',
'cGFjaXR5IiwgIti12KjYp9itICg1IOKAkyA4KSI6ICJNb3JuaW5nICg1IOKAkyA4KSIsICLZhtmH',
'2KfYsSAoOCDigJMgNDozMCkiOiAiRGF5ICg4IOKAkyA0OjMwKSIsICLYutix2YjYqCAoNDozMCDi',
'gJMgNykiOiAiU3Vuc2V0ICg0OjMwIOKAkyA3KSIsICLZhNmK2YQgKDcg4oCTIDUpIjogIk5pZ2h0',
'ICg3IOKAkyA1KSIsICLZhNinINiq2YjYrNivINi12YjYsdipIjogIk5vIHBob3RvIiwgItiq2LrZ',
'itmK2LEiOiAiQ2hhbmdlIiwgItix2YHYuSDYtdmI2LHYqSI6ICJVcGxvYWQgcGhvdG8iLCAi2KfZ',
'hNmC2KfZitmF2Kkg2KfZhNis2KfZhtio2YrYqSI6ICJTaWRlYmFyIiwgIti52YbYp9i12LEg2YTZ',
'iNit2Kkg2KfZhNiq2K3Zg9mFIjogIkRhc2hib2FyZCB3aWRnZXRzIiwgItij2LHZgtin2YUg2KfZ',
'hNmF2YTYrti1INin2YTYrtmF2LPYqSI6ICJGaXZlIHN1bW1hcnkgbnVtYmVycyIsICLYtdit2Kkg',
'2KfZhNmF2K7YstmI2YYgKNin2YTYrtiy2KfZhtin2KopIjogIlN0b2NrIGhlYWx0aCAodGFua3Mp',
'IiwgItit2KfZhNipINin2YTYo9i12YbYp9mBICjYp9mE2K/Yp9im2LHYqSkiOiAiSXRlbSBzdGF0',
'dXMgKGRvbnV0KSIsICLYp9mE2K3YsdmD2Kkg2KfZhNi02YfYsdmK2KkiOiAiTW9udGhseSBtb3Zl',
'bWVudCIsICLYqti52K/ZitmEINij2Yog2YPZhNmF2Kkg2YHZiiDYp9mE2KjYsdmG2KfZhdisIjog',
'IkVkaXQgYW55IHRleHQgaW4gdGhlIGFwcCIsICLZiNi22Lkg2KrYudiv2YrZhCDYp9mE2YbYtdmI',
'2LUiOiAiVGV4dCBlZGl0IG1vZGUiLCAi2YTYpyDYqtmI2KzYryDYqti52K/ZitmE2KfYqiDYudmE',
'2Ykg2KfZhNmG2LXZiNi1IjogIk5vIHRleHQgZWRpdHMiLCAi2KfYs9iq2LHYrNin2LkiOiAiUmVz',
'dG9yZSIsICLYpdi52KfYr9ipINi22KjYtyDZg9mEINin2YTYqtiu2LXZiti1IjogIlJlc2V0IGFs',
'bCBjdXN0b21pemF0aW9uIiwgItin2LbYuti32Yog2KrYp9mG2Yog2YTZhNiq2KPZg9mK2K8iOiAi',
'UHJlc3MgYWdhaW4gdG8gY29uZmlybSIsICLYrtmE2YHZitipINin2YTYtNmF2LMiOiAiU3VuIGJh',
'Y2tncm91bmQifSk7Ck9iamVjdC5hc3NpZ24oRCx7Itin2YTZhdiz2KrYrtiv2YXZiNmGINmI2KfZ',
'hNi12YTYp9it2YrYp9iqIjogIlVzZXJzIGFuZCBwZXJtaXNzaW9ucyIsICLYqtiz2KzZitmEINin',
'2YTYr9iu2YjZhCI6ICJTaWduIGluIiwgItin2YTZhdiz2KrYrtiv2YUiOiAiVXNlciIsICLYp9mE',
'2LHZgtmFINin2YTYs9ix2YoiOiAiUElOIiwgItiv2K7ZiNmEIjogIlNpZ24gaW4iLCAi2KrYs9is',
'2YrZhCDYrtix2YjYrCI6ICJTaWduIG91dCIsICLYqti62YrZitixINin2YTYsdmC2YUg2KfZhNiz',
'2LHZiiI6ICJDaGFuZ2UgUElOIiwgItmF2K/ZitixIjogIkFkbWluIiwgItij2YXZitmGINmF2K7Y',
'stmGIjogIlN0b3Jla2VlcGVyIiwgItmF2LTYp9mH2K/YqSDZgdmC2LciOiAiVmlldyBvbmx5Iiwg',
'Itin2YTYtdmE2KfYrdmK2KkiOiAiUm9sZSIsICLYpdi22KfZgdipIjogIkFkZCIsICLYpdmG2LTY',
'p9ihINit2LPYp9ioINin2YTZhdiv2YrYsSI6ICJDcmVhdGUgYWRtaW4gYWNjb3VudCIsICLYsdmC',
'2YUg2LPYsdmKINis2K/ZitivIjogIk5ldyBQSU4iLCAi2KzYp9ix2Yog2KfZhNiq2K3ZhdmK2YTi',
'gKYiOiAiTG9hZGluZ+KApiIsICLYp9mE2LHZgtmFINin2YTYs9ix2Yog2LrZhNi3IjogIldyb25n',
'IFBJTiIsICLYo9mG2KoiOiAiWW91IiwgItil2LrZhNin2YIiOiAiQ2xvc2UiLCAi2KXZhNi62KfY',
'oSI6ICJDYW5jZWwifSk7Ck9iamVjdC5hc3NpZ24oRCx7Itis2LHYryDYp9mE2LnYr9ipIjogIlRv',
'b2xzIGludmVudG9yeSIsICLYqNit2Ksg2KjYp9mE2YPZiNivINij2Ygg2KfZhNi12YbZgSDYo9mI',
'INin2YTZhtmI2Lkg2KPZiCDYp9mE2YXZiNmC2LkiOiAiU2VhcmNoIGJ5IGNvZGUsIGl0ZW0sIG1v',
'ZGVsIG9yIGxvY2F0aW9uIiwgItin2LPYqtmK2LHYp9ivINmC2KfYptmF2KkiOiAiSW1wb3J0IGxp',
'c3QiLCAiKyDYt9mC2YUgLyDZgti32LnYqSI6ICIrIFNldCAvIHBpZWNlIiwgIti32KjYp9i52Kkg',
'2YXZhNi12YLYp9iqIFFSIjogIlByaW50IFFSIGxhYmVscyIsICLYt9io2KfYudipINmI2LHZgtip',
'INin2YTYrNix2K8iOiAiUHJpbnQgY291bnQgc2hlZXQiLCAi2YXZhNi12YLYp9iqIFFSIChXb3Jk',
'KSI6ICJRUiBsYWJlbHMgKFdvcmQpIiwgItmI2LHZgtipINin2YTYrNix2K8gKFdvcmQpIjogIkNv',
'dW50IHNoZWV0IChXb3JkKSIsICLYt9mC2YUgLyDZiNit2K/YqSI6ICJzZXQgLyB1bml0IiwgItmC',
'2LfYudipIjogInBpZWNlcyIsICLZgdmKINin2YTYudmH2K/YqSI6ICJpbiBjdXN0b2R5IiwgItin',
'2YTYt9mC2YUgLyDYp9mE2YbZiNi5IjogIlNldCAvIG1vZGVsIiwgIti52K/YryDYp9mE2YLYt9i5',
'IjogIlBpZWNlcyIsICLZhdiq2KfYrSI6ICJBdmFpbGFibGUiLCAi2KfZhNiq2YjZgdixIjogIkF2',
'YWlsYWJpbGl0eSIsICLYqtiz2YTZitmFINi52YfYr9ipIjogIkhhbmQgb3ZlciIsICLYqti52K/Z',
'itmEIjogIkVkaXQiLCAi2K3Zgdi4INi12YjYsdipIFFSIjogIlNhdmUgUVIgaW1hZ2UiLCAi2LfY',
'qNin2LnYqSDYp9mE2YXZhNi12YIiOiAiUHJpbnQgbGFiZWwiLCAi2K3YsNmBIjogIkRlbGV0ZSIs',
'ICLYudiv2K8g2KfZhNmC2LfYuSDZgdmKINin2YTYt9mC2YUiOiAiUGllY2VzIGluIHNldCIsICLY',
'udiv2K8g2KfZhNij2LfZgtmFINin2YTZhdiq2LfYp9io2YLYqSI6ICJJZGVudGljYWwgc2V0cyIs',
'ICLZhdit2KrZiNmK2KfYqiDYp9mE2LfZgtmFOiI6ICJTZXQgY29udGVudHM6IiwgIti32YLZhSAv',
'INmC2LfYudipINis2K/Zitiv2KkiOiAiTmV3IHNldCAvIHBpZWNlIiwgItin2YTZhtmI2LkgLyDY',
'p9mE2YXZiNiv2YrZhCAvINix2YLZhSDYp9mE2LfZgtmFIjogIlR5cGUgLyBtb2RlbCAvIHNldCBu',
'by4iLCAi2YXYrdiq2YjZitin2Kog2KfZhNi32YLZhSAo2KfZhNmF2YLYp9iz2KfYqiDYo9mIINin',
'2YTYqNmG2YjYrykiOiAiU2V0IGNvbnRlbnRzIChzaXplcyBvciBpdGVtcykiLCAi2KfYs9iq2YrY',
'sdin2K8g2YLYp9im2YXYqSDYp9mE2LnYr9ipIjogIkltcG9ydCB0b29scyBsaXN0IiwgItin2K7Y',
'qtmK2KfYsSDZhdmE2YEgQ1NWIjogIkNob29zZSBDU1YgZmlsZSIsICLYqtit2YXZitmEINmG2YXZ',
'iNiw2Kwg2KzYp9mH2LIiOiAiRG93bmxvYWQgdGVtcGxhdGUiLCAi2YXYudin2YrZhtipIjogIlBy',
'ZXZpZXciLCAi2KfYs9iq2YrYsdin2K8g2KfZhNii2YYiOiAiSW1wb3J0IG5vdyIsICLZhdmE2LXZ',
'gtin2KogUVIg2YTZhNi52K/YqSI6ICJUb29sIFFSIGxhYmVscyIsICLZgtin2KbZhdipINin2YTY',
'rNix2K8iOiAiSW52ZW50b3J5IGxpc3QiLCAi2KfZhNi52K/YryDYp9mE2YHYudmE2YoiOiAiQWN0',
'dWFsIGNvdW50IiwgItmF2YTYp9it2LjYp9iqINin2YTYrNix2K8iOiAiQ291bnQgbm90ZXMiLCAi',
'2YTYpyDYqtmI2KzYryDYudiv2Kkg2KjYudivLiDYp9iz2KrZiNix2K/ZiiDYp9mE2YLYp9im2YXY',
'qSDYo9mIINij2LbZitmB2Yog2LfZgtmFIjogIk5vIHRvb2xzIHlldC4gSW1wb3J0IGEgbGlzdCBv',
'ciBhZGQgYSBzZXQifSk7CmNvbnN0IEFSPSdbXFx1MDYyMS1cXHUwNjUyXScscmU9bmV3IFJlZ0V4',
'cCgnKD88IScrQVIrJykoJytPYmplY3Qua2V5cyhEKS5zb3J0KChhLGIpPT5iLmxlbmd0aC1hLmxl',
'bmd0aCkubWFwKGs9PmsucmVwbGFjZSgvWy4qKz9eJHt9KCl8W1xdXFxdL2csJ1xcJCYnKSkuam9p',
'bignfCcpKycpKD8hJytBUisnKScsJ2cnKTsKbGV0IGxhbmc9J2FyJzt0cnl7bGFuZz1sb2NhbFN0',
'b3JhZ2UuZ2V0SXRlbSgnYmItbGFuZycpfHwnYXInfWNhdGNoKGUpe30KY29uc3QgVD1zPT5sYW5n',
'PT09J2VuJz9TdHJpbmcocykucmVwbGFjZShyZSxtPT5EW21dKS5yZXBsYWNlKC/YjC9nLCcsJyku',
'cmVwbGFjZSgvwqsvZywnIicpLnJlcGxhY2UoL8K7L2csJyInKTpzOwpmdW5jdGlvbiB0cihuKXsK',
'ICBpZihuLm5vZGVUeXBlPT09Myl7Y29uc3QgdD1UKG4ubm9kZVZhbHVlKTtpZih0IT09bi5ub2Rl',
'VmFsdWUpbi5ub2RlVmFsdWU9dDtyZXR1cm59CiAgaWYobi5ub2RlVHlwZSE9PTF8fG4udGFnTmFt',
'ZT09PSdTQ1JJUFQnfHxuLnRhZ05hbWU9PT0nU1RZTEUnfHxuLnRhZ05hbWU9PT0nVEVYVEFSRUEn',
'KXJldHVybjsKICBmb3IoY29uc3QgYSBvZiBbJ3BsYWNlaG9sZGVyJywndGl0bGUnLCdhcmlhLWxh',
'YmVsJ10paWYobi5oYXNBdHRyaWJ1dGUoYSkpe2NvbnN0IHY9bi5nZXRBdHRyaWJ1dGUoYSksdD1U',
'KHYpO2lmKHQhPT12KW4uc2V0QXR0cmlidXRlKGEsdCl9CiAgbi5jaGlsZE5vZGVzLmZvckVhY2go',
'dHIpOwp9CmNvbnN0IGRpcj0oKT0+e2RvY3VtZW50LmRvY3VtZW50RWxlbWVudC5kaXI9bGFuZz09',
'PSdlbic/J2x0cic6J3J0bCc7ZG9jdW1lbnQuZG9jdW1lbnRFbGVtZW50Lmxhbmc9bGFuZ307Cm5l',
'dyBNdXRhdGlvbk9ic2VydmVyKGxpc3Q9PntpZihsYW5nIT09J2VuJylyZXR1cm47Zm9yKGNvbnN0',
'IG0gb2YgbGlzdCl7aWYobS50eXBlPT09J2NoYXJhY3RlckRhdGEnKXRyKG0udGFyZ2V0KTtlbHNl',
'IG0uYWRkZWROb2Rlcy5mb3JFYWNoKHRyKX19KS5vYnNlcnZlKGRvY3VtZW50LmJvZHkse2NoaWxk',
'TGlzdDp0cnVlLHN1YnRyZWU6dHJ1ZSxjaGFyYWN0ZXJEYXRhOnRydWV9KTsKd2luZG93LkJCTD17',
'dDpULGdldCBsYW5nKCl7cmV0dXJuIGxhbmd9LHRvZ2dsZSgpe2xhbmc9bGFuZz09PSdlbic/J2Fy',
'JzonZW4nO3RyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbSgnYmItbGFuZycsbGFuZyl9Y2F0Y2goZSl7',
'fWRpcigpfX07CmRpcigpOwp9KSgpOwo8L3NjcmlwdD4KPHNjcmlwdD4KKCgpPT57CmNvbnN0ICQ9',
'KHMscj1kb2N1bWVudCk9PnIucXVlcnlTZWxlY3RvcihzKSwkJD0ocyxyPWRvY3VtZW50KT0+Wy4u',
'LnIucXVlcnlTZWxlY3RvckFsbChzKV07CmNvbnN0IGVzYz12PT5TdHJpbmcodj8/JycpLnJlcGxh',
'Y2UoL1smPD4iJ10vZyxjPT4oeycmJzonJmFtcDsnLCc8JzonJmx0OycsJz4nOicmZ3Q7JywnIic6',
'JyZxdW90OycsIiciOicmIzM5Oyd9W2NdKSk7CmNvbnN0IG51bT12PT5OdW1iZXIodil8fDAsZm10',
'PXY9Pm51bSh2KS50b0xvY2FsZVN0cmluZygnZW4tVVMnLHttYXhpbXVtRnJhY3Rpb25EaWdpdHM6',
'Mn0pOwpjb25zdCBCQVNFPUpTT04ucGFyc2UoJCgnI2Jhc2UnKS50ZXh0Q29udGVudCksR1M9d2lu',
'ZG93Lmdvb2dsZT8uc2NyaXB0Py5ydW4sV0g9WydBQkVTTycsJ0FFU08nXSxMRUFEPTI7CmNvbnN0',
'IFRZUEVTPXsnSXNzdWUnOlsn2LXYsdmBJywtMV0sJ1JlY2VpcHQnOlsn2KfYs9iq2YTYp9mFINio',
'2LbYp9i52KknLDFdLCdTaGlwbWVudCBSZWNlaXB0JzpbJ9in2LPYqtmE2KfZhSDYtNit2YbYqScs',
'MV0sJ1RyYW5zZmVyJzpbJ9iq2K3ZiNmK2YQg2KjZitmGINin2YTZhdiu2LLZhtmK2YYnLDBdLCdU',
'cmFuc2ZlciBPdXQnOlsn2KrYrdmI2YrZhCDYtdin2K/YsScsLTFdLCdUcmFuc2ZlciBJbic6WyfY',
'qtit2YjZitmEINmI2KfYsdivJywxXSwnUmV0dXJuIHRvIFN0b2NrJzpbJ9il2LHYrNin2Lkg2LPZ',
'hNmK2YUg2YTZhNmF2K7YstmGJywxXSwnRGFtYWdlZCBSZXR1cm4nOlsn2KXYsdis2KfYuSDYqtin',
'2YTZgScsMF0sJ1JldHVybiBmb3IgSW5zcGVjdGlvbic6WyfYpdix2KzYp9i5INmE2YTZgdit2LUn',
'LDBdLCdSZWxlYXNlIGZyb20gSW5zcGVjdGlvbic6WyfYrtix2YjYrCDZhdmGINin2YTZgdit2LUn',
'LDFdLCdSZXR1cm4gZm9yIFJlcGFpcic6WyfYpdix2KzYp9i5INmE2YTYpdi12YTYp9itJywwXSwn',
'UmV0dXJuIGZyb20gUmVwYWlyJzpbJ9i52YjYr9ipINmF2YYg2KfZhNil2LXZhNin2K0nLDFdLCdE',
'YW1hZ2VkIERpc3Bvc2FsJzpbJ9il2LnYr9in2YUgLyDYqtiv2YjZitixINiq2KfZhNmBJywwXSwn',
'U3RvY2sgQWRqdXN0bWVudCAoKyknOlsn2KrYs9mI2YrYqSDYrNix2K8g2KjYp9mE2LLZitin2K/Y',
'qScsMV0sJ1N0b2NrIEFkanVzdG1lbnQgKC0pJzpbJ9iq2LPZiNmK2Kkg2KzYsdivINio2KfZhNi5',
'2KzYsicsLTFdfTsKY29uc3QgdG5hbWU9dD0+VFlQRVNbdF0/LlswXXx8U3RyaW5nKHQ/PycnKS5y',
'ZXBsYWNlKC9bPD4mIiddL2csJycpOwpjb25zdCBDT05EUz1bJ05ldyAvIFVudXNlZCcsJ1VzZWQg',
'JiBXb3JraW5nJywnVW5kZXIgSW5zcGVjdGlvbicsJ1VuZGVyIFJlcGFpcicsJ0RhbWFnZWQnXTsK',
'Y29uc3QgdG9kYXk9KCk9Pntjb25zdCBkPW5ldyBEYXRlKCk7cmV0dXJuIGQuZ2V0RnVsbFllYXIo',
'KSsnLScrU3RyaW5nKGQuZ2V0TW9udGgoKSsxKS5wYWRTdGFydCgyLCcwJykrJy0nK1N0cmluZyhk',
'LmdldERhdGUoKSkucGFkU3RhcnQoMiwnMCcpfTsKbGV0IGJhc2VJdGVtcz1CQVNFLml0ZW1zLm1h',
'cCgoW2lkLGNvZGUsbmFtZSx1bml0LG51LGxvY0EsbG9jQixtaW4sb3BlbkEsb3BlbkJdKT0+KHtp',
'ZCxjb2RlLG5hbWUsdW5pdCxudSxsb2NBLGxvY0IsbWluLG9wZW5BLG9wZW5CfSkpOwpsZXQgYmFz',
'ZVR4PUJBU0UudHgubWFwKCh0LGspPT4oey4uLnQsaWQ6J3NoZWV0JytrLHNoZWV0OnRydWUsYXQ6',
'a30pKTsKY29uc3QgcGFkMj1uPT5TdHJpbmcobikucGFkU3RhcnQoMiwnMCcpLGxhc3REYXk9KHks',
'bSk9Pm5ldyBEYXRlKERhdGUuVVRDKHksbSwwKSkuZ2V0VVRDRGF0ZSgpOwpjb25zdCBPRDA9QkFT',
'RS5vcGVuRGF0ZXx8JzIwMjYtMTEtMzAnOwovLyBhbiBhcmNoaXZlZCBsaW5lIGRhdGVkIGFmdGVy',
'IHRoZSBvcGVuaW5nIGNvdW50IGlzIGEgZGF5L21vbnRoIHR5cG8gKGUuZy4gMjAyNi0xMi0wOCA9',
'IDEyIEF1Zyk6IHN3YXAgdGhlbSBiYWNrIHdoZW4gdGhhdCBnaXZlcyBhIHZhbGlkIGVhcmxpZXIg',
'ZGF0ZQpjb25zdCBoZD0oZGF0ZSxtb250aCk9PntpZigvXlxkezR9LVxkezJ9LVxkezJ9JC8udGVz',
'dChkYXRlKSl7aWYoZGF0ZT5PRDAmJitkYXRlLnNsaWNlKDgsMTApPD0xMil7Y29uc3QgeT0rZGF0',
'ZS5zbGljZSgwLDQpLHN3PXkrJy0nK2RhdGUuc2xpY2UoOCwxMCkrJy0nK2RhdGUuc2xpY2UoNSw3',
'KTtpZihzdzw9T0QwJiYrc3cuc2xpY2UoNSw3KT49MSlyZXR1cm4gc3d9cmV0dXJuIGRhdGV9cmV0',
'dXJuIG1vbnRoPjAmJm1vbnRoPD0xMj8nMjAyNi0nK3BhZDIobW9udGgpOicnfTsKY29uc3QgaGR4',
'PWg9Pntjb25zdCBuPWhkKGguZGF0ZSxoLm1vbnRoKTtyZXR1cm4gey4uLmgsZGF0ZTpuLGZpeDpu',
'IT09aC5kYXRlJiYvXlxkezR9LVxkezJ9LVxkezJ9JC8udGVzdChoLmRhdGUpP2guZGF0ZTonJ319',
'OwpsZXQgaGlzdD1CQVNFLmhpc3QubWFwKChbd2gsbW9udGgsZGF0ZSx0eXBlLGl0ZW0scXR5LHNl',
'cmlhbCxsb2MscmVmXSk9Pih7Li4uaGR4KHt3aCxtb250aCxkYXRlfSksdHlwZSxpdGVtLHF0eSxz',
'ZXJpYWwsbG9jLHJlZixoaXN0OnRydWV9KSk7CmxldCBkYj1udWxsLGRsPW51bGwsb25saW5lPWZh',
'bHNlLHJlYWR5PWZhbHNlLGZpcnN0PXRydWUsdmlldz0nZGFzaCcsZmlsdGVyPScnLHN0cmVhbT1u',
'dWxsOwpjb25zdCBERUZCUkFORD17Y29tcGFueTonVG90YWxFbmVyZ2llcyAtIEJlbmJhbicsdGl0',
'bGU6J1dhcmVob3VzZSBQcm8nLGxvZ286Jyd9OwpsZXQgYnJhbmQ9ey4uLkRFRkJSQU5EfSxkaXJ0',
'eT1mYWxzZTsKY29uc3QgbG9nb09rPWw9Pi9eZGF0YTppbWFnZVwvcG5nO2Jhc2U2NCxbQS1aYS16',
'MC05K1wvPV0rJC8udGVzdChsfHwnJyk/bDonJzsKY29uc3Qgc2V0QnJhbmQ9ZD0+e2NvbnN0IHNh',
'dmVkVGl0bGU9U3RyaW5nKGQ/LnRpdGxlfHwnJykudHJpbSgpLHRpdGxlPSghc2F2ZWRUaXRsZXx8',
'c2F2ZWRUaXRsZT09PSfZhdiu2KfYstmGINio2YbYqNin2YYnfHxzYXZlZFRpdGxlPT09J0JlbmJh',
'biBXTVMnKT9ERUZCUkFORC50aXRsZTpzYXZlZFRpdGxlO2JyYW5kPXtjb21wYW55OmQ/LmNvbXBh',
'bnl8fERFRkJSQU5ELmNvbXBhbnksdGl0bGUsbG9nbzpsb2dvT2soZD8ubG9nbykscHJlZnM6dHlw',
'ZW9mIGQ/LnByZWZzPT09J3N0cmluZyc/ZC5wcmVmczonJyx1c2Vyczp0eXBlb2YgZD8udXNlcnM9',
'PT0nc3RyaW5nJz9kLnVzZXJzOicnfTtkb2N1bWVudC50aXRsZT1icmFuZC50aXRsZTt3aW5kb3cu',
'X19wcmVmcz1icmFuZC5wcmVmczt3aW5kb3cuX191c2Vycz1icmFuZC51c2Vyczt3aW5kb3cuQkJQ',
'JiZCQlAubG9hZCgpO3dpbmRvdy5CQlUmJkJCVS5sb2FkKCl9OwpsZXQgcGFzdERvY3M9W10sUEFT',
'VD1bXSxwYXN0U2hlZXQ9W107CmxldCBERUZNSU49QkFTRS5kZWZtaW4/PzUsT1BFTj1CQVNFLm9w',
'ZW5pbmd8fHt9LGV4dHJhPXt0eDpbXSxwYXJ0czpbXSx0b29sczpbXSxjdXN0OltdLHRjYXQ6W119',
'LElURU1TPVtdLEJZPXt9LFRYPVtdLFNUPXt9Owpjb25zdCB1aT17cTonJyxzdGF0dXM6JycscGFn',
'ZTowLHR4VHlwZTonSXNzdWUnLHR4SXRlbTonJyx0eFdoOidBQkVTTycsaGlzdFE6JycsbW9udGg6',
'dG9kYXkoKS5zbGljZSgwLDcpLHJlcFdoOicnLGN3aDonQUJFU08nLGN1cjpudWxsLGRvbmU6e30s',
'd2hvOicnLGxxOicnLHRxOicnLHllYXI6dG9kYXkoKS5zbGljZSgwLDQpLHBUeXBlOidpbnYnLHBQ',
'ZXJzb246JycscEFjdGl2ZTp0cnVlLHBNb250aDp0b2RheSgpLnNsaWNlKDAsNykscFdoOicnLHBM',
'b2M6JycsYmxpbmQ6ZmFsc2V9Owp0cnl7T2JqZWN0LmFzc2lnbih1aSxKU09OLnBhcnNlKGxvY2Fs',
'U3RvcmFnZS5nZXRJdGVtKCdiYi11aScpfHwne30nKSl9Y2F0Y2goZSl7fQpjb25zdCBrZWVwPSgp',
'PT57dHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi11aScsSlNPTi5zdHJpbmdpZnkoe2N3aDp1',
'aS5jd2gsZG9uZTp1aS5kb25lLHdobzp1aS53aG99KSl9Y2F0Y2goZSl7fX07CgovKiAtLS0tLS0t',
'LS0tIHN0b2NrIHJ1bGVzIChzYW1lIGFzIHRoZSB3b3JrYm9vaykgLS0tLS0tLS0tLSAqLwpmdW5j',
'dGlvbiBjb21wdXRlKCl7CiAgY29uc3QgbT1uZXcgTWFwKGJhc2VJdGVtcy5tYXAoaT0+W2kuaWQs',
'aV0pKTsKICBmb3IoY29uc3QgcCBvZiBleHRyYS5wYXJ0cyl7Y29uc3QgYj1tLmdldChwLmlkKXx8',
'e29wZW5BOjAsb3BlbkI6MH07bS5zZXQocC5pZCx7Li4uYiwuLi5wfSl9CiAgSVRFTVM9Wy4uLm0u',
'dmFsdWVzKCldO0JZPU9iamVjdC5mcm9tRW50cmllcyhJVEVNUy5tYXAoaT0+W2kuaWQsaV0pKTsK',
'ICBUWD1bLi4uYmFzZVR4LC4uLmV4dHJhLnR4XS5zb3J0KChhLGIpPT5TdHJpbmcoYi5kYXRlKS5s',
'b2NhbGVDb21wYXJlKGEuZGF0ZSl8fGIuYXQtYS5hdCk7CiAgUEFTVD1bLi4ucGFzdFNoZWV0LC4u',
'LnBhc3REb2NzLmZsYXRNYXAoZD0+ZC5yb3dzLm1hcChyPT4oe3doOnJbMF0sZGF0ZTpyWzFdLHR5',
'cGU6clsyXSxpdGVtOnJbM10scXR5OnJbNF0scmVmOnJbNV0sbG9jOnJbNl0sc2VyaWFsOnJbN10s',
'aGlzdDp0cnVlLHBhc3Q6dHJ1ZX0pKSldOwogIFNUPXt9OwogIGZvcihjb25zdCBpIG9mIElURU1T',
'KWZvcihjb25zdCB3IG9mIFdIKVNUW2kuaWQrJ3wnK3ddPXthdjpudW0odz09PSdBQkVTTyc/aS5v',
'cGVuQTppLm9wZW5CKSxpbnNwOjAscmVwOjAsZGFtOjB9OwogIGZvcihjb25zdCBoIG9mIGhpc3Qp',
'e2NvbnN0IHM9U1RbaC5pdGVtKyd8JytoLndoXTtpZihzJiZoLnR5cGU9PT0nRGFtYWdlZCBSZXR1',
'cm4nKXMuZGFtKz1oLnF0eX0KICBmb3IoY29uc3QgayBpbiBPUEVOKXtjb25zdCBzPVNUW2tdO2lm',
'KHMpW3MuaW5zcCxzLnJlcCxzLmRhbV09T1BFTltrXX0KICBmb3IoY29uc3QgdCBvZiBUWCl7Y29u',
'c3Qgcz1TVFt0Lml0ZW0rJ3wnK3Qud2hdO2lmKCFzKWNvbnRpbnVlO2NvbnN0IHE9bnVtKHQucXR5',
'KTsKICAgIHMuYXYrPShUWVBFU1t0LnR5cGVdPy5bMV18fDApKnE7CiAgICBpZih0LnR5cGU9PT0n',
'UmV0dXJuIGZvciBJbnNwZWN0aW9uJylzLmluc3ArPXE7aWYodC50eXBlPT09J1JlbGVhc2UgZnJv',
'bSBJbnNwZWN0aW9uJylzLmluc3AtPXE7CiAgICBpZih0LnR5cGU9PT0nUmV0dXJuIGZvciBSZXBh',
'aXInKXMucmVwKz1xO2lmKHQudHlwZT09PSdSZXR1cm4gZnJvbSBSZXBhaXInKXMucmVwLT1xOwog',
'ICAgaWYodC50eXBlPT09J0RhbWFnZWQgUmV0dXJuJylzLmRhbSs9cTtpZih0LnR5cGU9PT0nRGFt',
'YWdlZCBEaXNwb3NhbCcpcy5kYW0tPXE7fQp9CmNvbnN0IGF2PShpZCx3KT0+dz9TVFtpZCsnfCcr',
'd10/LmF2fHwwOmF2KGlkLCdBQkVTTycpK2F2KGlkLCdBRVNPJyk7CmNvbnN0IG1pbk9mPWk9Pmku',
'bWluPT1udWxsfHxpLm1pbj09PScnP0RFRk1JTjpudW0oaS5taW4pOwpjb25zdCBzdGF0dXM9KGks',
'dyk9Pntjb25zdCBxPWF2KGkuaWQsdyk7cmV0dXJuIHE8MD8nTkVHQVRJVkUnOnE9PT0wPydaZXJv',
'JzpxPD1taW5PZihpKT8nTG93JzonT0snfTsKY29uc3QgU05BTUU9e05FR0FUSVZFOifYqNin2YTY',
's9in2YTYqCcsWmVybzon2LHYtdmK2K8g2LXZgdixJyxMb3c6J9mF2YbYrtmB2LYnLE9LOifZhdiq',
'2YjZgdixJ30sU0NMUz17TkVHQVRJVkU6J2xvdycsWmVybzonbG93JyxMb3c6J3dhcm4nLE9LOidv',
'ayd9Owpjb25zdCBwaWxsPXM9PmA8c3BhbiBjbGFzcz0icGlsbCAke1NDTFNbc119Ij4ke1NOQU1F',
'W3NdfTwvc3Bhbj5gOwpjb25zdCBtb3Zlcz0oKT0+Wy4uLlRYLC4uLmhpc3QsLi4uUEFTVF07CmNv',
'bnN0IG5lZWRTaWduPXQ9PnQudHlwZT09PSdJc3N1ZSd8fHQudHlwZT09PSdUcmFuc2ZlciBPdXQn',
'OwpmdW5jdGlvbiBjaGVjayh0KXsKICBpZighQllbdC5pdGVtXSlyZXR1cm4gJ9ix2YLZhSDYtdmG',
'2YEg2LrZitixINmF2LnYsdmI2YEnOwogIGlmKCFXSC5pbmNsdWRlcyh0LndoKSlyZXR1cm4gJ9in',
'2YTZhdiu2LLZhiDZhtin2YLYtSc7CiAgaWYoKHQudHlwZT09PSdJc3N1ZSd8fHQudHlwZT09PSdU',
'cmFuc2ZlciBPdXQnKSYmIXQucmVmKXJldHVybiAn2LHZgtmFINin2YTYpdiw2YYg2YbYp9mC2LUn',
'OwogIGlmKCF0LnJlY3YpcmV0dXJuICfYp9mE2YXYs9iq2YTZhSDZhtin2YLYtSc7aWYoIXQuaGFu',
'ZClyZXR1cm4gJ9in2YTZhdmP2LPZhNmQ2ZHZhSDZhtin2YLYtSc7CiAgaWYodC54cmVmKXtjb25z',
'dCBzdW09az0+VFguZmlsdGVyKHg9PngueHJlZj09PXQueHJlZiYmeC5pdGVtPT09dC5pdGVtJiZ4',
'LnR5cGU9PT1rKS5yZWR1Y2UoKGEseCk9PmErbnVtKHgucXR5KSwwKTtpZihzdW0oJ1RyYW5zZmVy',
'IE91dCcpIT09c3VtKCdUcmFuc2ZlciBJbicpKXJldHVybiAn2KrYrdmI2YrZhCDYutmK2LEg2YXY',
'qtmI2KfYstmGJ30KICBpZihuZWVkU2lnbih0KSYmKCFTdHJpbmcodC53c2lnKS5zdGFydHNXaXRo',
'KCdZZXMnKXx8IVN0cmluZyh0LmVzaWcpLnN0YXJ0c1dpdGgoJ1llcycpKSlyZXR1cm4gJ9io2KfZ',
'htiq2LjYp9ixINin2YTYqtmI2YLZiti5JzsKICByZXR1cm4gJyc7Cn0KCmZ1bmN0aW9uIHRvYXN0',
'KHQpe2NvbnN0IGU9JCgnI3RvYXN0Jyk7ZS50ZXh0Q29udGVudD10O2UuaGlkZGVuPWZhbHNlO2Ns',
'ZWFyVGltZW91dCh0b2FzdC50KTt0b2FzdC50PXNldFRpbWVvdXQoKCk9PmUuaGlkZGVuPXRydWUs',
'NDAwMCl9Ci8qIC0tLS0tLS0tLS0gc3RvcmFnZSAtLS0tLS0tLS0tICovCmNvbnN0IHBlcnNpc3Q9',
'KCk9Pnt0cnl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oJ2JiLWRhdGEnLEpTT04uc3RyaW5naWZ5KGV4',
'dHJhKSk7cmV0dXJuIHRydWV9Y2F0Y2goZSl7dG9hc3QoJ9mF2LPYp9it2Kkg2KfZhNmF2KrYtdmB',
'2K0g2YXZhdiq2YTYptip2Iwg2KfZhNiq2LrZitmK2LEg2YTZhSDZitmP2K3Zgdi4Jyk7cmV0dXJu',
'IGZhbHNlfX07CmxldCBjaGFpbj1Qcm9taXNlLnJlc29sdmUoKTsKY29uc3QgY2FsbD0oZm4sYXJn',
'cz1bXSk9Pm5ldyBQcm9taXNlKChvayxubyk9Pmdvb2dsZS5zY3JpcHQucnVuLndpdGhTdWNjZXNz',
'SGFuZGxlcihvaykud2l0aEZhaWx1cmVIYW5kbGVyKG5vKVtmbl0oLi4uYXJncykpOwpmdW5jdGlv',
'biBhcHBseShkKXtzZXRCcmFuZChkLmJyYW5kKTtPUEVOPWQub3BlbmluZztERUZNSU49ZC5kZWZt',
'aW47YmFzZUl0ZW1zPWQuaXRlbXM7YmFzZVR4PVtdO09QRU5fREFURT1kLm9wZW5EYXRlfHxPUEVO',
'X0RBVEU7aGlzdD1kLmhpc3QubWFwKGg9Pih7Li4uaGR4KGgpLGhpc3Q6dHJ1ZX0pKTtwYXN0U2hl',
'ZXQ9KGQucGFzdHx8W10pLm1hcChoPT4oey4uLmgsaGlzdDp0cnVlLHBhc3Q6dHJ1ZX0pKTtCQVNF',
'LnBlb3BsZT1kLnBlb3BsZTtleHRyYT17dHg6ZC50eCxwYXJ0czpbXSx0b29sczpkLnRvb2xzLGN1',
'c3Q6ZC5jdXN0fHxbXSx0Y2F0OmQudGNhdHx8W119O2NvbXB1dGUoKX0KY29uc3QgZmFpbD1lPT57',
'dG9hc3QoJ9mE2YUg2YrYqtmFINin2YTYrdmB2Lgg2KPZiCDYp9mE2YLYsdin2KHYqTogJytTdHJp',
'bmcoZT8ubWVzc2FnZXx8ZSkuc2xpY2UoMCwxNTApKTtyZXR1cm4gZmFsc2V9OwpmdW5jdGlvbiBz',
'aGVldE9wKGZuLGFyZ3Mpe2NvbnN0IHJvbGU9d2luZG93LkJCVT9CQlUudXNlcigpPy5yb2xlOicn',
'O2NvbnN0IGFsbG93ZWQ9Zm49PT0nc2F2ZUJyYW5kJ3x8Zm49PT0nc2F2ZUl0ZW0nfHxmbj09PSd2',
'b2lkVHgnfHxmbj09PSd2b2lkQ3VzdCd8fGZuPT09J3ZvaWRUY2F0J3x8Zm49PT0ncmVzZXRVc2Vy',
'UGluJ3x8Zm49PT0nc2F2ZVVzZXInfHxmbj09PSdzZXRVc2VyQWN0aXZlJz9yb2xlPT09J2FkbWlu',
'Jzpmbj09PSdzaWduRWxlY3RyaWNhbCc/cm9sZT09PSdlbGVjdHJpY2FsJzpmbj09PSdzaWduV2Fy',
'ZWhvdXNlJ3x8Zm49PT0nc2lnbkVsZWN0cmljYWxCeVBpbic/QkJVLmNhbignd3JpdGUnKTpCQlUu',
'Y2FuKCd3cml0ZScpO2lmKHdpbmRvdy5CQlUmJiFhbGxvd2VkKXt0b2FzdCgn2LXZhNin2K3Zitiq',
'2YMg2YTYpyDYqtiz2YXYrSDYqNin2YTYqti52K/ZitmEJyk7cmV0dXJuIFByb21pc2UucmVzb2x2',
'ZShmYWxzZSl9Y29uc3QgcD1jaGFpbi50aGVuKCgpPT5jYWxsKGZuLGFyZ3MpKS50aGVuKGQ9Pnth',
'cHBseShkKTtyZXR1cm4gdHJ1ZX0sZmFpbCk7Y2hhaW49cC5jYXRjaCgoKT0+e30pO3JldHVybiBw',
'fQpmdW5jdGlvbiB3cml0ZShjb2wsaWQsZG9jKXsKICBpZih3aW5kb3cuQkJVJiYhQkJVLmNhbign',
'd3JpdGUnKSl7dG9hc3QoJ9i12YTYp9it2YrYqtmDINmE2Kcg2KrYs9mF2K0g2KjYp9mE2KrYudiv',
'2YrZhCcpO3JldHVybiBQcm9taXNlLnJlc29sdmUoZmFsc2UpfQogIGlmKEdTKXtpZihkb2M9PT1u',
'dWxsKXtjb25zdCB3aHk9cHJvbXB0KCfYp9mD2KrYqCDYs9io2Kgg2KfZhNil2YTYutin2KEg2KfZ',
'hNil2KzYqNin2LHZiicpO2lmKCF3aHl8fHdoeS50cmltKCkubGVuZ3RoPDMpcmV0dXJuIFByb21p',
'c2UucmVzb2x2ZShmYWxzZSk7aWYoY29sPT09J3RjYXQnKXJldHVybiBzaGVldE9wKCd2b2lkVGNh',
'dCcsW2lkLHdoeV0pO2lmKGNvbD09PSdjdXN0JylyZXR1cm4gc2hlZXRPcCgndm9pZEN1c3QnLFtp',
'ZCx3aHldKTtpZihjb2w9PT0ndHgnKXJldHVybiBzaGVldE9wKCd2b2lkVHgnLFtpZCx3aHldKTty',
'ZXR1cm4gUHJvbWlzZS5yZXNvbHZlKGZhbHNlKX1pZihjb2w9PT0ndGNhdCcpcmV0dXJuIHNoZWV0',
'T3AoJ3NhdmVUY2F0JyxbW3suLi5kb2MsaWR9XV0pO2lmKGNvbD09PSdjdXN0JylyZXR1cm4gc2hl',
'ZXRPcCgnc2F2ZUN1c3QnLFt7Li4uZG9jLGlkfV0pO2lmKGNvbD09PSd0eCcpcmV0dXJuIHNoZWV0',
'T3AoJ3NhdmVUeCcsW1t7Li4uZG9jLGlkfV1dKTtyZXR1cm4gc2hlZXRPcChjb2w9PT0ncGFydHMn',
'PydzYXZlSXRlbSc6J3NhdmVUb29sJyxbey4uLmRvYyxpZH1dKX0KICBpZighb25saW5lKXtjb25z',
'dCBhPWV4dHJhW2NvbF0saz1hLmZpbmRJbmRleCh4PT54LmlkPT09aWQpO2lmKGRvYz09PW51bGwp',
'e2lmKGs+PTApYS5zcGxpY2UoaywxKX1lbHNlIGs8MD9hLnB1c2goey4uLmRvYyxpZH0pOmFba109',
'ey4uLmRvYyxpZH07Y29uc3Qgb2s9cGVyc2lzdCgpO2NvbXB1dGUoKTtyZXR1cm4gUHJvbWlzZS5y',
'ZXNvbHZlKG9rKX0KICBjb25zdCBwPWNoYWluLnRoZW4oKCk9Pntjb25zdCByPWRiLmRvYygoY29s',
'PT09J2N1c3QnPydjdXN0b2R5Jzpjb2wpKycvJytpZCk7aWYoZG9jPT09bnVsbClyZXR1cm4gci5k',
'ZWxldGUoKTtjb25zdCBjPXsuLi5kb2N9O2RlbGV0ZSBjLmlkO3JldHVybiByLnNldChjKX0pLnRo',
'ZW4oKCk9Pntjb25zdCBhPWV4dHJhW2NvbF0saz1hLmZpbmRJbmRleCh4PT54LmlkPT09aWQpO2lm',
'KGRvYz09PW51bGwpe2lmKGs+PTApYS5zcGxpY2UoaywxKX1lbHNlIGs8MD9hLnB1c2goey4uLmRv',
'YyxpZH0pOmFba109ey4uLmRvYyxpZH07Y29tcHV0ZSgpO3JldHVybiB0cnVlfSxlPT57dG9hc3Qo',
'ZS5jb2RlPT09J3F1b3RhX2V4Y2VlZGVkJz8n2YLYp9i52K/YqSDYp9mE2KjZitin2YbYp9iqINin',
'2YXYqtmE2KPYqic6J9in2YTYrdmB2Lgg2YTZhSDZitiq2YUuINiq2KPZg9ivINmF2YYg2KfZhNin',
'2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE2KrYudiv2YrZhCcpO3JldHVybiBmYWxz',
'ZX0pOwogIGNoYWluPXA7cmV0dXJuIHA7Cn0KY29uc3QgdWlkPXA9PnArRGF0ZS5ub3coKS50b1N0',
'cmluZygzNikrTWF0aC5yYW5kb20oKS50b1N0cmluZygzNikuc2xpY2UoMiw2KTsKY29uc3QgZnVs',
'bD10PT4oe2RhdGU6dG9kYXkoKSx5bToodC5kYXRlfHx0b2RheSgpKS5zbGljZSgwLDcpLHNlcmlh',
'bDonJyxsb2M6JycseHJlZjonJyxub3RlczonJyxjb25kOicnLHJlZjonJyxyZWN2OicnLGhhbmQ6',
'Jycsd3NpZzonTm8gLSDZhNinJyxlc2lnOidObyAtINmE2KcnLGJ5Oih3aW5kb3cuQkJVJiZCQlUu',
'dXNlcigpPy5uYW1lKXx8JycsLi4udCxhdDpEYXRlLm5vdygpfSk7CmNvbnN0IGFkZFR4PXQ9Pndy',
'aXRlKCd0eCcsdWlkKCd0JyksZnVsbCh0KSk7CgpmdW5jdGlvbiByZWZyZXNoKCl7Y29uc3QgcD1j',
'aGFpbi50aGVuKCgpPT5jYWxsKCdnZXREYXRhJykpLnRoZW4oZD0+e2FwcGx5KGQpO3JlYWR5PXRy',
'dWU7Y2hhbmdlZCgpfSxmYWlsKTtjaGFpbj1wLmNhdGNoKCgpPT57fSk7cmV0dXJuIHB9CmFzeW5j',
'IGZ1bmN0aW9uIGJvb3QoKXsKICBpZihHUyl7b25saW5lPXRydWU7cmVhZHk9ZmFsc2U7cmVuZGVy',
'KCk7aWYod2luZG93LldQQXV0aFJlYWR5KWF3YWl0IHdpbmRvdy5XUEF1dGhSZWFkeTtpZighd2lu',
'ZG93LldQQXBpPy5hdXRoZW50aWNhdGVkKCkpcmV0dXJuO2lmKHdpbmRvdy5XUF9JTklUSUFMX0RB',
'VEEpe2FwcGx5KHdpbmRvdy5XUF9JTklUSUFMX0RBVEEpO3dpbmRvdy5XUF9JTklUSUFMX0RBVEE9',
'bnVsbDtyZWFkeT10cnVlO2NoYW5nZWQoKX1lbHNlIGF3YWl0IHJlZnJlc2goKTtzZXRJbnRlcnZh',
'bCgoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4mJiEkKCcjZGxnJykub3BlbilyZWZyZXNoKCl9LDYw',
'MDAwKTtyZXR1cm59CiAgdHJ5e2lmKHdpbmRvdy5jbGF1ZGUpe2RiPWF3YWl0IGNsYXVkZS51c2Uo',
'J2RiJyk7ZGw9YXdhaXQgY2xhdWRlLnVzZSgnZG93bmxvYWRzJyl9fWNhdGNoKGUpe30KICBpZigh',
'ZGIpe3RyeXtwYXN0RG9jcz1KU09OLnBhcnNlKGxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi1wYXN0',
'Jyl8fCdbXScpfWNhdGNoKGUpe310cnl7c2V0QnJhbmQoSlNPTi5wYXJzZShsb2NhbFN0b3JhZ2Uu',
'Z2V0SXRlbSgnYmItYnJhbmQnKSkpfWNhdGNoKGUpe310cnl7T2JqZWN0LmFzc2lnbihleHRyYSxK',
'U09OLnBhcnNlKGxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi1kYXRhJyl8fCd7fScpKX1jYXRjaChl',
'KXt9Y29tcHV0ZSgpO3JlYWR5PXRydWU7cmVuZGVyKHRydWUpO3JldHVybn0KICBvbmxpbmU9dHJ1',
'ZTtjb21wdXRlKCk7cmVuZGVyKCk7CiAgZGIuZG9jKCdzZXR0aW5ncy9icmFuZCcpLm9uU25hcHNo',
'b3QoZD0+e3NldEJyYW5kKGQuZGF0YSgpKTtjaGFuZ2VkKCl9LCgpPT57fSk7CiAgY29uc3QgZ290',
'PXt9OwogIGNvbnN0IG1vbnRocz1bXTtmb3IobGV0IGQ9bmV3IERhdGUoMjAyNiwxMSwxKTtkPD1u',
'ZXcgRGF0ZSgpO2Quc2V0TW9udGgoZC5nZXRNb250aCgpKzEpKW1vbnRocy5wdXNoKGQuZ2V0RnVs',
'bFllYXIoKSsnLScrU3RyaW5nKGQuZ2V0TW9udGgoKSsxKS5wYWRTdGFydCgyLCcwJykpOwogIGlm',
'KCFtb250aHMubGVuZ3RoKW1vbnRocy5wdXNoKCcyMDI2LTEyJyk7CiAgY29uc3QgbmVlZD1tb250',
'aHMubGVuZ3RoKzUsZmFpbD0oKT0+dG9hc3QoJ9iq2LnYsNixINmC2LHYp9ih2Kkg2KfZhNio2YrY',
'p9mG2KfYqi4g2KfZhNij2LHYtdiv2Kkg2KfZhNmF2LnYsdmI2LbYqSDZgtivINmE2Kcg2KrZg9mI',
'2YYg2YXYrdiv2KvYqScpOwogIGNvbnN0IGRvbmU9az0+e2dvdFtrXT0xO2NvbXB1dGUoKTtyZWFk',
'eT1PYmplY3Qua2V5cyhnb3QpLmxlbmd0aD09PW5lZWQ7Y2hhbmdlZCgpfTsKICBkYi5jb2xsZWN0',
'aW9uKCdjdXN0b2R5JykubGltaXQoMTAwMCkub25TbmFwc2hvdChxPT57ZXh0cmEuY3VzdD1xLmRv',
'Y3MubWFwKGQ9Pih7Li4uZC5kYXRhKCksaWQ6ZC5pZH0pKTtkb25lKCdjdXN0b2R5Jyl9LGZhaWwp',
'OwogIGRiLmNvbGxlY3Rpb24oJ3Bhc3QnKS5saW1pdCgzMDApLm9uU25hcHNob3QocT0+e3Bhc3RE',
'b2NzPXEuZG9jcy5tYXAoZD0+KHsuLi5kLmRhdGEoKSxpZDpkLmlkfSkpO2RvbmUoJ3Bhc3QnKX0s',
'ZmFpbCk7CiAgZm9yKGNvbnN0IGNvbCBvZiBbJ3BhcnRzJywndG9vbHMnLCd0Y2F0J10pZGIuY29s',
'bGVjdGlvbihjb2wpLmxpbWl0KDEwMDApLm9uU25hcHNob3QocT0+e2V4dHJhW2NvbF09cS5kb2Nz',
'Lm1hcChkPT4oey4uLmQuZGF0YSgpLGlkOmQuaWR9KSk7ZG9uZShjb2wpfSxmYWlsKTsKICBmb3Io',
'Y29uc3QgeW0gb2YgbW9udGhzKWRiLmNvbGxlY3Rpb24oJ3R4Jykud2hlcmUoJ3ltJywnPT0nLHlt',
'KS5saW1pdCgxMDAwKS5vblNuYXBzaG90KHE9PntleHRyYS50eD1leHRyYS50eC5maWx0ZXIodD0+',
'dC55bSE9PXltKS5jb25jYXQocS5kb2NzLm1hcChkPT4oey4uLmQuZGF0YSgpLGlkOmQuaWR9KSkp',
'O2lmKHEuc2l6ZT49MTAwMCl0b2FzdCgn2KrYrNin2YjYstiqIDEwMDAg2K3YsdmD2Kkg2YHZiiDY',
'tNmH2LEgJyt5bSsn2Iwg2KfZhNij2LHYtdiv2Kkg2YLYryDYqtmD2YjZhiDZhtin2YLYtdipJyk7',
'ZG9uZSh5bSl9LGZhaWwpOwogIHNldFRpbWVvdXQoKCk9PntpZighcmVhZHkpdG9hc3QoJ9mE2YUg',
'2YbYtdmEINmE2YLYp9i52K/YqSDYp9mE2KjZitin2YbYp9iqINio2LnYrycpfSwxMDAwMCk7Cn0K',
'ZnVuY3Rpb24gY2hhbmdlZCgpewogIGlmKCFyZWFkeSlyZXR1cm47Y29uc3QgYT1kb2N1bWVudC5h',
'Y3RpdmVFbGVtZW50OwogIGlmKCQoJyN2aWV3JykuY29udGFpbnMoYSkmJi9JTlBVVHxTRUxFQ1R8',
'VEVYVEFSRUEvLnRlc3QoYS50YWdOYW1lKSl7YS5hZGRFdmVudExpc3RlbmVyKCdibHVyJywoKT0+',
'c2V0VGltZW91dChjaGFuZ2VkLDIwMCkse29uY2U6dHJ1ZX0pO3JldHVybn0KICBpZihkaXJ0eSYm',
'Wydtb3ZlJywndG9vbHMnLCdjb3VudCcsJ3NldHRpbmdzJ10uaW5jbHVkZXModmlldykpe2lmKHZp',
'ZXc9PT0nbW92ZScpaGludCgpO3JldHVybn0KICByZW5kZXIoZmlyc3QpO2ZpcnN0PWZhbHNlOwp9',
'CgovKiAtLS0tLS0tLS0tIG5hdmlnYXRpb24gLS0tLS0tLS0tLSAqLwpjb25zdCBJQ09OPXt0Y2F0',
'OidNNCA0aDZ2Nkg0ek0xNCA0aDZ2NmgtNnpNNCAxNGg2djZINHpNMTQgMTRoMnYyaC0yek0xOCAx',
'OGgydjJoLTJ6TTE0IDE4aDJ2MmgtMnpNMTggMTRoMnYyaC0yeicsY3VzdDonTTkgM2g2bDEgMmgz',
'djE2SDVWNWgzek04IDExaDhNOCAxNWg4JyxwcmludDonTTcgOFYzaDEwdjVNNyAxN0g0di03aDE2',
'djdoLTNNNyAxNGgxMHY3SDd6JyxzZXR0aW5nczonTTQgN2gxME0xOCA3aDJNNCAxN2gyTTEwIDE3',
'aDEwTTE0IDV2NE04IDE1djQnLGRhc2g6J000IDEzaDZWNEg0ek0xNCAyMGg2di05aC02ek00IDIw',
'aDZ2LTRINHpNMTQgOGg2VjRoLTZ6JyxpdGVtczonTTMgOGw5LTUgOSA1djhsLTkgNS05LTV6TTMg',
'OGw5IDUgOS01TTEyIDEzdjgnLGNvdW50OidNNCA4VjRoNE0xNiA0aDR2NE0yMCAxNnY0aC00TTgg',
'MjBINHYtNE03IDEyaDEwJyxtb3ZlOidNNyA3aDEzTTE2IDNsNCA0LTQgNE0xNyAxN0g0TTggMTNs',
'LTQgNCA0IDQnLGxhYmVsczonTTQgNGg2djZINHpNMTQgNGg2djZoLTZ6TTQgMTRoNnY2SDR6TTE0',
'IDE0aDJ2MmgtMnpNMTggMThoMnYyaC0yeicsbG9nOidNOCA2aDEyTTggMTJoMTJNOCAxOGgxMk00',
'IDZoLjAxTTQgMTJoLjAxTTQgMThoLjAxJyxyZXA6J000IDIwVjRNNCAyMGgxNk04IDE2di01TTEz',
'IDE2VjdNMTggMTZ2LTgnLHN0b2NrOidNMTIgM2w4IDN2NmMwIDUtNCA4LTggOS00LTEtOC00LTgt',
'OVY2eicsdG9vbHM6J00xNCA2YTQgNCAwIDAgMC01IDVsLTUgNSA0IDQgNS01YTQgNCAwIDAgMCA1',
'LTVsLTMgMy0zLTN6J307CmNvbnN0IFBBR0VTPVtbJ2Rhc2gnLCfZhNmI2K3YqSDYp9mE2KrYrdmD',
'2YUnXSxbJ2l0ZW1zJywn2KfZhNij2LXZhtin2YEnXSxbJ21vdmUnLCfYrdix2YPYqSDYrNiv2YrY',
'r9ipJ10sWydjb3VudCcsJ9mF2LPYrSDZiNis2LHYryBRUiddLFsnc3RvY2snLCfYrdin2YTYqSDY',
'p9mE2YXYrtiy2YjZhiddLFsnYmFsJywn2KfZhNij2LHYtdiv2KknXSxbJ2xvZycsJ9in2YTYs9is',
'2YQnXSxbJ3JlcCcsJ9iq2YLYsdmK2LEg2KfZhNin2LPYqtmH2YTYp9mDJ10sWyd0b29scycsJ9i5',
'2YfYr9ipINin2YTYo9iv2YjYp9iqJ10sWyd0Y2F0Jywn2KzYsdivINin2YTYudiv2KknXSxbJ2N1',
'c3QnLCfYs9mG2K/Yp9iqINin2YTYudmH2K/YqSddLFsnbGFiZWxzJywn2YXZhNi12YLYp9iqIFFS',
'J10sWydwcmludCcsJ9i32KjYp9i52Kkg2YhXb3JkJ10sWydzZXR0aW5ncycsJ9in2YTYpdi52K/Y',
'p9iv2KfYqiddXTsKZnVuY3Rpb24gcmVuZGVyKGFuaW1hdGUpewogICQoJyNuYXYnKS5pbm5lckhU',
'TUw9YDxkaXYgY2xhc3M9ImxvZ28iPiR7YnJhbmQubG9nbz9gPGltZyBzcmM9IiR7YnJhbmQubG9n',
'b30iIGFsdD0iIj5gOmA8aT4ke2VzYyhicmFuZC50aXRsZS50cmltKClbMF18fCfZhScpfTwvaT5g',
'fTxzcGFuPiR7ZXNjKGJyYW5kLnRpdGxlKX08L3NwYW4+PC9kaXY+YCsod2luZG93LkJCUD9CQlAu',
'cGFnZXMoUEFHRVMpOlBBR0VTKS5tYXAoKFtrLHRdKT0+YDxidXR0b24gZGF0YS1nbz0iJHtrfSIg',
'JHtrPT09dmlldz8nYXJpYS1jdXJyZW50PSJwYWdlIic6Jyd9Pjxzdmcgdmlld0JveD0iMCAwIDI0',
'IDI0Ij48cGF0aCBkPSIke0lDT05ba119Ii8+PC9zdmc+JHt0fTwvYnV0dG9uPmApLmpvaW4oJycp',
'K2Ake3dpbmRvdy5CQlU/QkJVLm5hdkh0bWwoKTonJ308YnV0dG9uIGRhdGEtc2t5PSIxIj48c3Zn',
'IHZpZXdCb3g9IjAgMCAyNCAyNCI+PGNpcmNsZSBjeD0iMTIiIGN5PSIxMiIgcj0iNCIvPjxwYXRo',
'IGQ9Ik0xMiAydjJNMTIgMjB2Mk00LjkgNC45bDEuNCAxLjRNMTcuNyAxNy43bDEuNCAxLjRNMiAx',
'MmgyTTIwIDEyaDJNNC45IDE5LjFsMS40LTEuNE0xNy43IDYuM2wxLjQtMS40Ii8+PC9zdmc+2K7Z',
'hNmB2YrYqSDYp9mE2LTZhdizPC9idXR0b24+PGJ1dHRvbiBkYXRhLWxhbmc9IjEiPjxzdmcgdmll',
'd0JveD0iMCAwIDI0IDI0Ij48cGF0aCBkPSJNMTIgM2E5IDkgMCAxIDAgMCAxOCA5IDkgMCAwIDAg',
'MC0xOE0zIDEyaDE4TTEyIDNjMyAzIDMgMTUgMCAxOE0xMiAzYy0zIDMtMyAxNSAwIDE4Ii8+PC9z',
'dmc+JHtCQkwubGFuZz09PSdlbic/J1x1MDYzOVx1MDYzMVx1MDYyOFx1MDY0YSc6J0VuZ2xpc2gn',
'fTwvYnV0dG9uPjxkaXYgY2xhc3M9InN0YXR1cyI+PHNwYW4gY2xhc3M9ImRvdCI+PC9zcGFuPiR7',
'R1M/J9mF2KrYtdmEINio2KfZhNi02YrYqic6b25saW5lPyfZhdiq2LXZhNiMINin2YTYrdix2YPY',
'p9iqINmF2K3ZgdmI2LjYqSc6J9mG2LPYrtipINi52YTZiSDZh9iw2Kcg2KfZhNis2YfYp9iyJ308',
'L2Rpdj5gOwogIGNvbnN0IHY9JCgnI3ZpZXcnKTt2LmNsYXNzTmFtZT1hbmltYXRlPydhbmltJzon',
'JzsKICBpZighcmVhZHkpe3YuaW5uZXJIVE1MPSc8ZGl2IGNsYXNzPSJjYXJkIj7YrNin2LHZiiDY',
'qtit2YXZitmEINin2YTYrdix2YPYp9iq4oCmPC9kaXY+JztyZXR1cm59CiAgdi5pbm5lckhUTUw9',
'YDxoZWFkZXI+PGgxPiR7UEFHRVMuZmluZChwPT5wWzBdPT09dmlldylbMV19PC9oMT48c3BhbiBj',
'bGFzcz0ibXV0Ij4ke2VzYyhicmFuZC5jb21wYW55KX0gwrcgJHtuZXcgRGF0ZSgpLnRvTG9jYWxl',
'RGF0ZVN0cmluZyhCQkwubGFuZz09PSdlbic/J2VuLUdCJzonYXItRUcnLHt3ZWVrZGF5Oidsb25n',
'JyxkYXk6J251bWVyaWMnLG1vbnRoOidsb25nJ30pfTwvc3Bhbj48L2hlYWRlcj5gK1ZJRVdTW3Zp',
'ZXddKCk7CiAgQUZURVJbdmlld10/LihhbmltYXRlKTsKfQpmdW5jdGlvbiBnbyhrKXtpZihrIT09',
'J3Rvb2xzJyl1aS50cHJlPW51bGw7aWYod2luZG93LkJCVSYmIUJCVS5wYWdlKGspKWs9J2Rhc2gn',
'O2RpcnR5PWZhbHNlO3N0b3BDYW0oKTt2aWV3PWs7dWkuY3VyPW51bGw7dWkucGFnZT0wO3JlbmRl',
'cih0cnVlKTtzY3JvbGxUbygwLDApfQpjb25zdCBWSUVXUz17fSxBRlRFUj17fTsKY29uc3QgdGFi',
'bGU9KGhlYWRzLHJvd3MsZW1wdHkpPT5gPGRpdiBjbGFzcz0ic2Nyb2xsIj48dGFibGU+PHRoZWFk',
'Pjx0cj4ke2hlYWRzLm1hcChoPT5gPHRoPiR7aH08L3RoPmApLmpvaW4oJycpfTwvdHI+PC90aGVh',
'ZD48dGJvZHk+JHtyb3dzfHxgPHRyPjx0ZCBjb2xzcGFuPSIke2hlYWRzLmxlbmd0aH0iPiR7ZW1w',
'dHl8fCfZhNinINiq2YjYrNivINio2YrYp9mG2KfYqid9PC90ZD48L3RyPmB9PC90Ym9keT48L3Rh',
'YmxlPjwvZGl2PmA7CmNvbnN0IHdoU2VsPShpZCxzZWwsYWxsKT0+YDxzZWxlY3QgaWQ9IiR7aWR9',
'IiBuYW1lPSIke2lkfSI+JHthbGw/JzxvcHRpb24gdmFsdWU9IiI+2KfZhNmF2K7YstmG2YrZhjwv',
'b3B0aW9uPic6Jyd9JHtXSC5tYXAodz0+YDxvcHRpb24gJHtzZWw9PT13PydzZWxlY3RlZCc6Jyd9',
'PiR7d308L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD5gOwpjb25zdCBpdGVtTGluaz1pZD0+',
'YDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1pdGVtPSIke2VzYyhpZCl9IiBkaXI9Imx0ciI+JHtl',
'c2MoQllbaWRdPy5jb2RlfHxpZCl9PC9idXR0b24+YDsKCi8qIC0tLS0tLS0tLS0gZGFzaGJvYXJk',
'IC0tLS0tLS0tLS0gKi8KZnVuY3Rpb24gdGFuayh3LG4pewogIGNvbnN0IGluU3RvY2s9SVRFTVMu',
'ZmlsdGVyKGk9PmF2KGkuaWQsdyk+bWluT2YoaSkpLmxlbmd0aCxwPUlURU1TLmxlbmd0aD9pblN0',
'b2NrL0lURU1TLmxlbmd0aDowLHk9MTMwLXAqMTIwLHVuaXRzPUlURU1TLnJlZHVjZSgocyxpKT0+',
'cythdihpLmlkLHcpLDApOwogIGxldCBkPSdNMCAwJztmb3IobGV0IHg9MDt4PDI4MDt4Kz00MClk',
'Kz0ncTEwIC03IDIwIDB0MjAgMCc7ZCs9J1YxNDBIMFonOwogIHJldHVybiBgPGJ1dHRvbiBjbGFz',
'cz0idGFuayAke2ZpbHRlcj09PXc/J3NlbCc6Jyd9IiBkYXRhLWZpbHRlcj0iJHt3fSIgYXJpYS1w',
'cmVzc2VkPSIke2ZpbHRlcj09PXd9Ij48c3ZnIHZpZXdCb3g9IjAgMCAxNjAgMTQwIiBhcmlhLWhp',
'ZGRlbj0idHJ1ZSI+PGRlZnM+PGNsaXBQYXRoIGlkPSJjJHtufSI+PHJlY3QgeD0iMTUiIHk9IjEw',
'IiB3aWR0aD0iMTMwIiBoZWlnaHQ9IjEyMCIgcng9IjEyIi8+PC9jbGlwUGF0aD48L2RlZnM+PHJl',
'Y3QgeD0iMTUiIHk9IjEwIiB3aWR0aD0iMTMwIiBoZWlnaHQ9IjEyMCIgcng9IjEyIiBmaWxsPSJ2',
'YXIoLS1zb2Z0KSIvPjxnIGNsaXAtcGF0aD0idXJsKCNjJHtufSkiPjxnIGNsYXNzPSJmaWxsIj48',
'ZyB0cmFuc2Zvcm09InRyYW5zbGF0ZSgwICR7eX0pIj48cGF0aCBjbGFzcz0id2F2ZSIgZD0iJHtk',
'fSIgZmlsbD0idmFyKC0tdyR7bn0pIi8+PC9nPjwvZz48L2c+PHJlY3QgeD0iMTUiIHk9IjEwIiB3',
'aWR0aD0iMTMwIiBoZWlnaHQ9IjEyMCIgcng9IjEyIiBmaWxsPSJub25lIiBzdHJva2U9InZhcigt',
'LWxpbmUpIiBzdHJva2Utd2lkdGg9IjMiLz48dGV4dCB4PSI4MCIgeT0iNzgiIHRleHQtYW5jaG9y',
'PSJtaWRkbGUiIGZvbnQtc2l6ZT0iMjgiIGZvbnQtd2VpZ2h0PSI5MDAiIGZpbGw9InZhcigtLWZn',
'KSIgc3Ryb2tlPSJ2YXIoLS1jYXJkKSIgc3Ryb2tlLXdpZHRoPSI0IiBzdHlsZT0icGFpbnQtb3Jk',
'ZXI6c3Ryb2tlIj4ke01hdGgucm91bmQocCoxMDApfSU8L3RleHQ+PC9zdmc+PGRpdj48Yj7Zhdiu',
'2LLZhiAke3d9PC9iPjwvZGl2PjxkaXYgY2xhc3M9Im11dCI+JHtmbXQodW5pdHMpfSDZiNit2K/Y',
'qSDCtyAke2luU3RvY2t9INi12YbZgSDZgdmI2YIg2KfZhNit2K88L2Rpdj48L2J1dHRvbj5gOwp9',
'CmNvbnN0IGhiYXJzPShyb3dzLGNvbG9yKT0+e2NvbnN0IG14PU1hdGgubWF4KDEsLi4ucm93cy5t',
'YXAocj0+clsxXSkpO3JldHVybiByb3dzLm1hcCgoW24sdixpZF0pPT5gPGRpdiBjbGFzcz0iYnJv',
'dyIgc3R5bGU9ImdyaWQtdGVtcGxhdGUtY29sdW1uczptaW5tYXgoMCwxNzBweCkgbWlubWF4KDAs',
'MWZyKSI+PHNwYW4gdGl0bGU9IiR7ZXNjKG4pfSIgZGlyPSJhdXRvIj4ke2VzYyhuKX08L3NwYW4+',
'PGRpdiBjbGFzcz0iYmFycyI+PGRpdiBzdHlsZT0iaGVpZ2h0OjE0cHgiPjxzcGFuIGNsYXNzPSJi',
'YXIiIHN0eWxlPSJ3aWR0aDoke3YvbXgqODJ9JTtiYWNrZ3JvdW5kOiR7Y29sb3J9Ij48L3NwYW4+',
'JHtmbXQodil9PC9kaXY+PC9kaXY+PC9kaXY+YCkuam9pbignJyl8fCc8cCBjbGFzcz0ibXV0Ij7Z',
'hNinINiq2YjYrNivINio2YrYp9mG2KfYqjwvcD4nfTsKVklFV1MuZGFzaD0oKT0+ewogIGNvbnN0',
'IFI9cGZSYW5nZSgpLGluUj1tPT57Y29uc3QgZD1lZmZEYXRlKG0uZGF0ZSk7cmV0dXJuIGQmJmQ+',
'PVIuZnJvbSYmZDw9Ui50b30sbXM9YWxsRXZlbnRzKCkuZmlsdGVyKGU9PighZmlsdGVyfHxlLndo',
'PT09ZmlsdGVyKSYmaW5GbG93KGUsUi5mcm9tLFIudG8pKS5tYXAoZT0+KHt0eXBlOmUudCxpdGVt',
'OmUuaWQscXR5OmUucSx3aDplLndoLGRhdGU6ZS5kfSkpLHllYXI9Ui5sYWJlbCxQQz1jYWxjKFIu',
'ZnJvbSxSLnRvLGZpbHRlciksU0c9ZWZmR3JhbihSKSxTUz1zZXJpZXMoUi5mcm9tLFIudG8sZmls',
'dGVyLFNHKTsKICBjb25zdCBjPXtPSzowLExvdzowLFplcm86MCxORUdBVElWRTowfTtJVEVNUy5m',
'b3JFYWNoKGk9PmNbc3RhdHVzKGksZmlsdGVyKV0rKyk7CiAgY29uc3QgdW5pdHM9UEMuVC5jbG9z',
'ZSxpc3N1ZWQ9bXMuZmlsdGVyKG09Pm0udHlwZT09PSdJc3N1ZScpLnJlZHVjZSgocyxtKT0+cytu',
'dW0obS5xdHkpLDApOwogIGNvbnN0IGRhbT1JVEVNUy5yZWR1Y2UoKHMsaSk9PnMrKGZpbHRlcj9b',
'ZmlsdGVyXTpXSCkucmVkdWNlKChhLHcpPT5hK1NUW2kuaWQrJ3wnK3ddLmRhbSwwKSwwKTsKICBj',
'b25zdCBBPVNTLkIubWFwKGI9PmIuaXNzKSxCPVNTLkIubWFwKGI9PmIuZG1nKSxDPVNTLkIubWFw',
'KGI9PmIucmV0KSxteD1NYXRoLm1heCgxLC4uLkEsLi4uQiwuLi5DKTsKICBjb25zdCBjc2VyPVtb',
'QSwndmFyKC0tdzEpJywn2LXYsdmBJ10sW0IsJ3ZhcigtLWJhZCknLCfYqtin2YTZgSDYsdin2KzY',
'uSddLFtDLCd2YXIoLS1vayknLCfYs9mE2YrZhSDYsdin2KzYuSddXTsKICBjb25zdCB1c2VkPXt9',
'O21zLmZvckVhY2gobT0+e2lmKG0udHlwZT09PSdJc3N1ZScpdXNlZFttLml0ZW1dPSh1c2VkW20u',
'aXRlbV18fDApK251bShtLnF0eSl9KTsKICBjb25zdCB0b3A9T2JqZWN0LmVudHJpZXModXNlZCku',
'c29ydCgoYSxiKT0+YlsxXS1hWzFdKS5zbGljZSgwLDgpLm1hcCgoW2lkLHZdKT0+W0JZW2lkXT8u',
'bmFtZXx8aWQsdl0pOwogIGNvbnN0IHBhcnRzPVtbJ09LJywnIzFiYWE3YSddLFsnTG93JywnI2Vk',
'YTEwMCddLFsnWmVybycsJyNjYzMzNDAnXSxbJ05FR0FUSVZFJywnIzhhNjNkMiddXTtsZXQgb2Zm',
'PTA7CiAgY29uc3Qgc2Vncz1wYXJ0cy5tYXAoKFtrLGNvbF0pPT57Y29uc3QgbD1jW2tdLyhJVEVN',
'Uy5sZW5ndGh8fDEpKjEwMCxzPWw/YDxjaXJjbGUgY2xhc3M9InNlZyIgcj0iMTUuOTE1IiBjeD0i',
'MjEiIGN5PSIyMSIgZmlsbD0ibm9uZSIgc3Ryb2tlPSIke2NvbH0iIHN0cm9rZS13aWR0aD0iNiIg',
'c3Ryb2tlLWRhc2hhcnJheT0iJHtNYXRoLm1heCguMixsLS42KX0gJHsxMDAtTWF0aC5tYXgoLjIs',
'bC0uNil9IiBzdHJva2UtZGFzaG9mZnNldD0iJHsyNS1vZmZ9Ii8+YDonJztvZmYrPWw7cmV0dXJu',
'IHN9KS5qb2luKCcnKTsKICBjb25zdCBjcml0PUlURU1TLmZpbHRlcihpPT51c2VkW2kuaWRdJiZz',
'dGF0dXMoaSxmaWx0ZXIpIT09J09LJykuc29ydCgoYSxiKT0+dXNlZFtiLmlkXS11c2VkW2EuaWRd',
'KS5zbGljZSgwLDgpOwogIGNvbnN0IHBlbmRpbmc9VFguZmlsdGVyKHQ9PighZmlsdGVyfHx0Lndo',
'PT09ZmlsdGVyfHwhdC53aCkmJmNoZWNrKHQpKTsKICBjb25zdCBrcGk9KGwsdixjb2wpPT5gPGRp',
'diBjbGFzcz0iY2FyZCBrcGkiPjxzcGFuPiR7bH08L3NwYW4+PGIgZGF0YS1uPSIke3Z9IiAke2Nv',
'bD9gc3R5bGU9ImNvbG9yOiR7Y29sfSJgOicnfT4ke2ZtdCh2KX08L2I+PC9kaXY+YDsKICByZXR1',
'cm4gcGZCYXIoZmFsc2UpK2A8ZGl2IGNsYXNzPSJncmlkIGc0IiBkYXRhLXc9ImtwaTIiIHN0eWxl',
'PSJtYXJnaW4tYm90dG9tOjEycHgiPiR7a3BpKCfYsdi12YrYryDYo9mI2YQg2KfZhNmB2KrYsdip',
'JyxQQy5ULm9wZW4pfSR7a3BpKCfYpdis2YXYp9mE2Yog2KfZhNmI2KfYsdivJyxQQy5ULmluLCd2',
'YXIoLS1vayknKX0ke2twaSgn2KXYrNmF2KfZhNmKINin2YTYtdin2K/YsScsUEMuVC5vdXQsJ3Zh',
'cigtLXcxKScpfSR7a3BpKCfYsdi12YrYryDYotiu2LEg2KfZhNmB2KrYsdipJyxQQy5ULmNsb3Nl',
'KX08L2Rpdj48ZGl2IGNsYXNzPSJncmlkIGc1IiBkYXRhLXc9ImtwaSI+JHtrcGkoJ9i52K/YryDY',
'p9mE2KPYtdmG2KfZgScsSVRFTVMubGVuZ3RoKX0ke2twaSgn2YjYrdiv2KfYqiDZhdiq2KfYrdip',
'ICjYotiu2LEg2KfZhNmB2KrYsdipKScsdW5pdHMpfSR7a3BpKCfYp9mE2YXYtdix2YjZgSAnK3ll',
'YXIsaXNzdWVkKX0ke2twaSgn2KrYp9mE2YEg2YXZiNis2YjYrycsZGFtLCd2YXIoLS13MiknKX0k',
'e2twaSgn2YXZhtiu2YHYtiDYo9mIINi12YHYsScsYy5Mb3crYy5aZXJvK2MuTkVHQVRJVkUsJ3Zh',
'cigtLWJhZCknKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJncmlkIGcyIj48ZGl2IGNsYXNzPSJjYXJk',
'IiBkYXRhLXc9InRhbmtzIj48aDI+2LXYrdipINin2YTZhdiu2LLZiNmGOiDZhtiz2KjYqSDYp9mE',
'2KPYtdmG2KfZgSDZgdmI2YIg2KfZhNit2K8g2KfZhNij2K/ZhtmJPC9oMj48ZGl2IGNsYXNzPSJ0',
'YW5rcyI+JHt0YW5rKCdBQkVTTycsMSl9JHt0YW5rKCdBRVNPJywyKX08L2Rpdj48ZGl2IGNsYXNz',
'PSJtdXQiPtin2LbYuti3INi52YTZiSDZhdiu2LLZhiDZhNiq2LXZgdmK2Kkg2KfZhNmE2YjYrdip',
'LjwvZGl2PjwvZGl2PgogIDxkaXYgY2xhc3M9ImNhcmQiIGRhdGEtdz0iZG9udXQiPjxoMj7Yrdin',
'2YTYqSDYp9mE2KPYtdmG2KfZgSAke2ZpbHRlcj8n2YHZiiAnK2ZpbHRlcjonJ308L2gyPjxkaXYg',
'Y2xhc3M9InJvdyIgc3R5bGU9ImFsaWduLWl0ZW1zOmNlbnRlciI+PHN2ZyB2aWV3Qm94PSIwIDAg',
'NDIgNDIiIHN0eWxlPSJ3aWR0aDoxNzBweDtmbGV4Om5vbmUiPiR7c2Vnc308L3N2Zz48dWwgY2xh',
'c3M9Imxpc3QiIHN0eWxlPSJmbGV4OjEgMSAxNTBweCI+JHtwYXJ0cy5tYXAoKFtrLGNvbF0pPT5g',
'PGxpPjxzcGFuPjxpIHN0eWxlPSJkaXNwbGF5OmlubGluZS1ibG9jazt3aWR0aDoxMHB4O2hlaWdo',
'dDoxMHB4O2JvcmRlci1yYWRpdXM6M3B4O2JhY2tncm91bmQ6JHtjb2x9O21hcmdpbi1pbmxpbmUt',
'ZW5kOjZweCI+PC9pPiR7U05BTUVba119PC9zcGFuPjxiPiR7Y1trXX08L2I+PC9saT5gKS5qb2lu',
'KCcnKX08L3VsPjwvZGl2PjwvZGl2PjwvZGl2PgogIDxkaXYgY2xhc3M9ImNhcmQgZ3JpZCIgZGF0',
'YS13PSJtb250aGx5Ij48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRlbnQ6c3Bh',
'Y2UtYmV0d2VlbiI+PGgyPtin2YTYrdix2YPYqSAke1NHPT09J2RheSc/J9in2YTZitmI2YXZitip',
'JzpTRz09PSdtb250aCc/J9in2YTYtNmH2LHZitipJzon2KfZhNiz2YbZiNmK2KknfSA8c3BhbiBj',
'bGFzcz0ibXV0IiBkaXI9Imx0ciI+JHtlc2MoeWVhcil9PC9zcGFuPjwvaDI+PC9kaXY+PGRpdiBj',
'bGFzcz0ibW9udGhzICR7U1MuQi5sZW5ndGg+MTQ/J2RlbnNlJzonJ30iIHN0eWxlPSJncmlkLXRl',
'bXBsYXRlLWNvbHVtbnM6cmVwZWF0KCR7U1MuQi5sZW5ndGh8fDF9LG1pbm1heCgwLDFmcikpIj4k',
'e1NTLkIubWFwKChiayxrKT0+YDxkaXY+PHA+JHtjc2VyLm1hcCgoW2EsY29sLG5dKT0+YDxpIHRp',
'dGxlPSIke2JrLmx9IMK3ICR7bn06ICR7Zm10KGFba10pfSIgc3R5bGU9ImhlaWdodDoke2Fba10v',
'bXgqMTAwfSU7YmFja2dyb3VuZDoke2NvbH0iPjwvaT5gKS5qb2luKCcnKX08L3A+JHtTUy5CLmxl',
'bmd0aD4zMT8oayVNYXRoLmNlaWwoU1MuQi5sZW5ndGgvMTYpPycnOmVzYyhiay5sLnNsaWNlKC01',
'KSkpOmVzYyhiay5sLnNsaWNlKC0yKSl9PC9kaXY+YCkuam9pbignJyl9PC9kaXY+PGRpdiBjbGFz',
'cz0ibGVnZW5kIj4ke2NzZXIubWFwKHM9PmA8c3Bhbj48aSBzdHlsZT0iYmFja2dyb3VuZDoke3Nb',
'MV19Ij48L2k+JHtzWzJdfTwvc3Bhbj5gKS5qb2luKCcnKX08L2Rpdj48L2Rpdj4KICA8ZGl2IGNs',
'YXNzPSJncmlkIGcyIj48ZGl2IGNsYXNzPSJjYXJkIiBkYXRhLXc9InRvcCI+PGgyPtij2YPYq9ix',
'INin2YTYo9i12YbYp9mBINi12LHZgdmL2Kc8L2gyPiR7aGJhcnModG9wLCd2YXIoLS13MSknKX08',
'L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIiBkYXRhLXc9ImNyaXQiPjxoMj7Yo9i12YbYp9mBINmF',
'2LPYqtmH2YTZg9ipINmI2LHYtdmK2K/Zh9inINmG2KfZgti1PC9oMj48dWwgY2xhc3M9Imxpc3Qi',
'PiR7Y3JpdC5tYXAoaT0+YDxsaT48c3BhbiBzdHlsZT0ibWluLXdpZHRoOjAiPiR7aXRlbUxpbmso',
'aS5pZCl9IDxiZGk+JHtlc2MoaS5uYW1lKX08L2JkaT48L3NwYW4+PHNwYW4gc3R5bGU9IndoaXRl',
'LXNwYWNlOm5vd3JhcCI+JHtmbXQoYXYoaS5pZCxmaWx0ZXIpKX0gJHtwaWxsKHN0YXR1cyhpLGZp',
'bHRlcikpfTwvc3Bhbj48L2xpPmApLmpvaW4oJycpfHwnPGxpPtmE2Kcg2KrZiNis2K8g2KPYtdmG',
'2KfZgSDZhtin2YLYtdipINmF2YYg2KfZhNmF2LPYqtmH2YTZg9ipPC9saT4nfTwvdWw+PC9kaXY+',
'PC9kaXY+CiAgJHtwZW5kaW5nLmxlbmd0aD9gPGRpdiBjbGFzcz0iY2FyZCIgZGF0YS13PSJwZW5k',
'aW5nIj48aDI+2K3YsdmD2KfYqiDYqtit2KrYp9isINmF2LHYp9is2LnYqSAoJHtwZW5kaW5nLmxl',
'bmd0aH0pPC9oMj48dWwgY2xhc3M9Imxpc3QiPiR7cGVuZGluZy5zbGljZSgwLDgpLm1hcCh0PT5g',
'PGxpIGRhdGEtZml4PSIke2VzYyh0LmlkKX0iIHJvbGU9ImJ1dHRvbiIgdGFiaW5kZXg9IjAiIHN0',
'eWxlPSJjdXJzb3I6cG9pbnRlciI+PHNwYW4+JHt0bmFtZSh0LnR5cGUpfSDCtyA8YmRpPiR7ZXNj',
'KEJZW3QuaXRlbV0/Lm5hbWV8fHQuaXRlbSl9PC9iZGk+IMK3INil2LDZhiAke2VzYyh0LnJlZnx8',
'J+KAlCcpfTwvc3Bhbj48c3BhbiBjbGFzcz0icGlsbCB3YXJuIj4ke2NoZWNrKHQpfSDil4Ig2KrY',
'udiv2YrZhDwvc3Bhbj48L2xpPmApLmpvaW4oJycpfTwvdWw+JHtwZW5kaW5nLmxlbmd0aD44P2A8',
'cCBjbGFzcz0ibXV0Ij7ZiNmB2YrZhyAke3BlbmRpbmcubGVuZ3RoLTh9INit2LHZg9ipINiq2KfZ',
'htmK2KnYjCDYp9mB2KrYrdmKINin2YTYs9is2YQuPC9wPmA6Jyd9PC9kaXY+YDonJ31gOwp9OwpB',
'RlRFUi5kYXNoPWFuaW1hdGU9PnsKICBpZighYW5pbWF0ZXx8bWF0Y2hNZWRpYSgnKHByZWZlcnMt',
'cmVkdWNlZC1tb3Rpb246cmVkdWNlKScpLm1hdGNoZXMpcmV0dXJuOwogICQkKCdbZGF0YS1uXScp',
'LmZvckVhY2goZWw9Pntjb25zdCBuPStlbC5kYXRhc2V0Lm4sdDA9cGVyZm9ybWFuY2Uubm93KCk7',
'Y29uc3QgZj10PT57Y29uc3QgcD1NYXRoLm1heCgwLE1hdGgubWluKDEsKHQtdDApLzExMDApKTtl',
'bC50ZXh0Q29udGVudD1mbXQoTWF0aC5yb3VuZChuKigxLSgxLXApKiozKSkpO2lmKHA8MSlyZXF1',
'ZXN0QW5pbWF0aW9uRnJhbWUoZik7ZWxzZSBlbC50ZXh0Q29udGVudD1mbXQobil9O3JlcXVlc3RB',
'bmltYXRpb25GcmFtZShmKX0pOwp9OwoKLyogLS0tLS0tLS0tLSBpdGVtcyAtLS0tLS0tLS0tICov',
'CmNvbnN0IG1hdGNoPShpLHEpPT4oaS5pZCsnICcraS5jb2RlKycgJytpLm5hbWUrJyAnK2kubG9j',
'QSsnICcraS5sb2NCKS50b0xvd2VyQ2FzZSgpLmluY2x1ZGVzKHEudG9Mb3dlckNhc2UoKSk7CmZ1',
'bmN0aW9uIHBhZ2VyKG4sc2l6ZSl7Y29uc3QgcGFnZXM9TWF0aC5tYXgoMSxNYXRoLmNlaWwobi9z',
'aXplKSk7dWkucGFnZT1NYXRoLm1pbih1aS5wYWdlLHBhZ2VzLTEpO3JldHVybiBgPGRpdiBjbGFz',
'cz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDoxMHB4O2FsaWduLWl0ZW1zOmNlbnRlciI+PGJ1dHRv',
'biBjbGFzcz0iYnRuIiBkYXRhLXBhZ2U9Ii0xIiAke3VpLnBhZ2U/Jyc6J2Rpc2FibGVkJ30+2KfZ',
'hNiz2KfYqNmCPC9idXR0b24+PHNwYW4gY2xhc3M9Im11dCI+2LXZgdit2KkgJHt1aS5wYWdlKzF9',
'INmF2YYgJHtwYWdlc30gwrcgJHtufSDZhtiq2YrYrNipPC9zcGFuPjxidXR0b24gY2xhc3M9ImJ0',
'biIgZGF0YS1wYWdlPSIxIiAke3VpLnBhZ2U8cGFnZXMtMT8nJzonZGlzYWJsZWQnfT7Yp9mE2KrY',
'p9mE2Yo8L2J1dHRvbj48L2Rpdj5gfQpmdW5jdGlvbiBpdGVtc1RhYmxlKCl7CiAgY29uc3QgTD1J',
'VEVNUy5maWx0ZXIoaT0+bWF0Y2goaSx1aS5xKSYmKCF1aS5zdGF0dXN8fHN0YXR1cyhpKT09PXVp',
'LnN0YXR1cykpLHBnPXBhZ2VyKEwubGVuZ3RoLDMwKTsKICByZXR1cm4gdGFibGUoWyfYp9mE2YPZ',
'iNivJywn2KfZhNmI2LXZgScsJ9in2YTZiNit2K/YqScsJ0FCRVNPJywnQUVTTycsJ9in2YTYpdis',
'2YXYp9mE2YonLCfYp9mE2YXZiNmC2LkgQUJFU08gLyBBRVNPJywn2KfZhNit2KfZhNipJ10sTC5z',
'bGljZSh1aS5wYWdlKjMwLHVpLnBhZ2UqMzArMzApLm1hcChpPT5gPHRyPjx0ZD4ke2l0ZW1MaW5r',
'KGkuaWQpfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC90',
'ZD48dGQ+JHtlc2MoaS51bml0KX08L3RkPjx0ZD4ke2ZtdChhdihpLmlkLCdBQkVTTycpKX08L3Rk',
'Pjx0ZD4ke2ZtdChhdihpLmlkLCdBRVNPJykpfTwvdGQ+PHRkPjxiPiR7Zm10KGF2KGkuaWQpKX08',
'L2I+PC90ZD48dGQ+PGJkaT4ke2VzYyhpLmxvY0F8fCfigJQnKX08L2JkaT4gLyA8YmRpPiR7ZXNj',
'KGkubG9jQnx8J+KAlCcpfTwvYmRpPjwvdGQ+PHRkPiR7cGlsbChzdGF0dXMoaSkpfTwvdGQ+PC90',
'cj5gKS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDYo9i12YbYp9mBINmF2LfYp9io2YLYqScpK3Bn',
'Owp9ClZJRVdTLml0ZW1zPSgpPT5gPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBjbGFzcz0icm93IiBz',
'dHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij48bGFiZWw+2KjYrdirINio2KfZhNmD2YjYryDYo9mI',
'INin2YTZiNi12YEg2KPZiCDYp9mE2YXZiNmC2Lk8aW5wdXQgaWQ9InEiIHZhbHVlPSIke2VzYyh1',
'aS5xKX0iPjwvbGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxNzBweCI+2KfZhNit2KfZhNip',
'PHNlbGVjdCBpZD0ic3RhdHVzIj48b3B0aW9uIHZhbHVlPSIiPtin2YTZg9mEPC9vcHRpb24+JHtP',
'YmplY3QuZW50cmllcyhTTkFNRSkubWFwKChbayx2XSk9PmA8b3B0aW9uIHZhbHVlPSIke2t9IiAk',
'e3VpLnN0YXR1cz09PWs/J3NlbGVjdGVkJzonJ30+JHt2fTwvb3B0aW9uPmApLmpvaW4oJycpfTwv',
'c2VsZWN0PjwvbGFiZWw+JHtHUz8nJzonPGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIgZGF0YS1hY3Q9',
'Im5ld2l0ZW0iPisg2LXZhtmBINis2K/ZitivPC9idXR0b24+J308YnV0dG9uIGNsYXNzPSJidG4i',
'IGRhdGEtYWN0PSJjc3ZTdG9jayI+2KrYtdiv2YrYsSDYp9mE2KPYsdi12K/YqTwvYnV0dG9uPjwv',
'ZGl2PjxkaXYgaWQ9Imxpc3QiPiR7aXRlbXNUYWJsZSgpfTwvZGl2PjwvZGl2PmA7CmZ1bmN0aW9u',
'IHNob3dJdGVtKGlkKXsKICBjb25zdCBpPUJZW2lkXTtpZighaSlyZXR1cm47Y29uc3QgaD1tb3Zl',
'cygpLmZpbHRlcihtPT5tLml0ZW09PT1pZCkuc29ydCgoYSxiKT0+Yi5kYXRlLmxvY2FsZUNvbXBh',
'cmUoYS5kYXRlKSkuc2xpY2UoMCwzMCk7CiAgJCgnI2RsZycpLmlubmVySFRNTD1gPGgyPjxiZGk+',
'JHtlc2MoaS5uYW1lKX08L2JkaT48L2gyPjxwIGNsYXNzPSJtdXQiIGRpcj0ibHRyIj4ke2VzYyhp',
'LmlkKX0gwrcgJHtlc2MoaS5jb2RlKX0gwrcgJHtlc2MoaS51bml0KX08L3A+JHt0YWJsZShbJ9in',
'2YTZhdiu2LLZhicsJ9mF2KrYp9itJywn2YHYrdi1Jywn2KXYtdmE2KfYrScsJ9iq2KfZhNmBJywn',
'2KfZhNmF2YjZgti5J10sV0gubWFwKHc9Pntjb25zdCBzPVNUW2lkKyd8Jyt3XTtyZXR1cm4gYDx0',
'cj48dGQ+JHt3fTwvdGQ+PHRkPjxiPiR7Zm10KHMuYXYpfTwvYj48L3RkPjx0ZD4ke2ZtdChzLmlu',
'c3ApfTwvdGQ+PHRkPiR7Zm10KHMucmVwKX08L3RkPjx0ZD4ke2ZtdChzLmRhbSl9PC90ZD48dGQ+',
'PGJkaT4ke2VzYyh3PT09J0FCRVNPJz9pLmxvY0E6aS5sb2NCKX08L2JkaT48L3RkPjwvdHI+YH0p',
'LmpvaW4oJycpKX08ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW46MTBweCAwIj48YnV0dG9u',
'IGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idHhmb3IiIGRhdGEtaWQ9IiR7ZXNjKGlkKX0iPtiq',
'2LPYrNmK2YQg2K3YsdmD2Kk8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJl',
'ZGl0aXRlbSIgZGF0YS1pZD0iJHtlc2MoaWQpfSI+2KrYudiv2YrZhCDYp9mE2LXZhtmBPC9idXR0',
'b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2LrZhNin2YI8L2J1dHRv',
'bj48L2Rpdj48aDI+2KLYrtixINin2YTYrdix2YPYp9iqPC9oMj4ke3RhYmxlKFsn2KfZhNiq2KfY',
'sdmK2K4nLCfYp9mE2K3YsdmD2KknLCfYp9mE2YXYrtiy2YYnLCfYp9mE2YPZhdmK2KknLCfYp9mE',
'2YXZiNmC2LknLCfYp9mE2LPZitix2YrYp9mEJ10saC5tYXAobT0+YDx0cj48dGQ+JHtlc2MobS5k',
'YXRlKX08L3RkPjx0ZD4ke3RuYW1lKG0udHlwZSl9PC90ZD48dGQ+JHtlc2MobS53aCl9PC90ZD48',
'dGQ+JHtmbXQobS5xdHkpfTwvdGQ+PHRkPiR7ZXNjKG0ubG9jKX08L3RkPjx0ZD4ke2VzYyhtLnNl',
'cmlhbCl9PC90ZD48L3RyPmApLmpvaW4oJycpLCfZhNinINiq2YjYrNivINit2LHZg9in2Kog2YTZ',
'h9iw2Kcg2KfZhNi12YbZgScpfWA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93',
'TW9kYWwoKTsKfQpjb25zdCBmaWVsZD0oayxsLHYsdHlwZT0ndGV4dCcsZXh0cmE9JycpPT5gPGxh',
'YmVsPiR7bH08aW5wdXQgbmFtZT0iJHtrfSIgdHlwZT0iJHt0eXBlfSIgdmFsdWU9IiR7ZXNjKHY/',
'PycnKX0iICR7ZXh0cmF9PjwvbGFiZWw+YDsKZnVuY3Rpb24gaXRlbUZvcm0oaSl7CiAgY29uc3Qg',
'aWQ9aT8uaWR8fFN0cmluZyhNYXRoLm1heCgwLC4uLklURU1TLm1hcCh4PT5wYXJzZUludCh4Lmlk',
'KXx8MCkpKzEpLnBhZFN0YXJ0KDUsJzAnKTsKICAkKCcjZGxnJykuaW5uZXJIVE1MPWA8Zm9ybSBp',
'ZD0iaXRlbUZvcm0iIGRhdGEtaWQ9IiR7ZXNjKGlkKX0iIGRhdGEtbmV3PSIke2k/Jyc6MX0iPjxo',
'Mj4ke2k/J9iq2LnYr9mK2YQg2LXZhtmBJzon2LXZhtmBINis2K/ZitivJ30gPHNwYW4gY2xhc3M9',
'InBpbGwiIGRpcj0ibHRyIj4ke2VzYyhpZCl9PC9zcGFuPjwvaDI+PGRpdiBjbGFzcz0iZm9ybSI+',
'JHtmaWVsZCgnY29kZScsJ9mD2YjYryDYp9mE2LXZhtmBJyxpPy5jb2RlLCd0ZXh0JywncmVxdWly',
'ZWQgZGlyPSJsdHIiJyl9JHtmaWVsZCgnbmFtZScsJ9in2YTZiNi12YEnLGk/Lm5hbWUsJ3RleHQn',
'LCdyZXF1aXJlZCcpfSR7ZmllbGQoJ3VuaXQnLCfYp9mE2YjYrdiv2KknLGk/LnVuaXQ/PydQQycp',
'fSR7ZmllbGQoJ21pbicsJ9in2YTYrdivINin2YTYo9iv2YbZiSAo2YHYp9ix2LogPSA1KScsaT8u',
'bWluLCdudW1iZXInLCdtaW49IjAiIHN0ZXA9ImFueSInKX0ke2ZpZWxkKCdsb2NBJywn2KfZhNmF',
'2YjZgti5INmB2YogQUJFU08nLGk/LmxvY0EpfSR7ZmllbGQoJ2xvY0InLCfYp9mE2YXZiNmC2Lkg',
'2YHZiiBBRVNPJyxpPy5sb2NCKX0ke2k/Jyc6ZmllbGQoJ29wZW5BJywn2LHYtdmK2K8gQUJFU08n',
'LDAsJ251bWJlcicsJ21pbj0iMCIgc3RlcD0iYW55IicpK2ZpZWxkKCdvcGVuQicsJ9ix2LXZitiv',
'IEFFU08nLDAsJ251bWJlcicsJ21pbj0iMCIgc3RlcD0iYW55IicpfTwvZGl2PjxkaXYgY2xhc3M9',
'InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6MTJweCI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Z',
'gdi4PC9idXR0b24+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJj',
'bG9zZSI+2KXZhNi62KfYoTwvYnV0dG9uPjwvZGl2PjwvZm9ybT5gOwogIGlmKCEkKCcjZGxnJyku',
'b3BlbikkKCcjZGxnJykuc2hvd01vZGFsKCk7Cn0KCi8qIC0tLS0tLS0tLS0gbmV3IHRyYW5zYWN0',
'aW9uIC0tLS0tLS0tLS0gKi8KY29uc3QgcGVyc29uPShrLGwsdGVhbSxzZWwpPT5gPGxhYmVsPiR7',
'bH08c2VsZWN0IG5hbWU9IiR7a30iPjxvcHRpb24gdmFsdWU9IiI+2KfYrtiq2LE8L29wdGlvbj4k',
'e0JBU0UucGVvcGxlLmZpbHRlcihwPT5wWzNdPT09dGVhbSkubWFwKHA9PmA8b3B0aW9uICR7c2Vs',
'PT09cFsxXT8nc2VsZWN0ZWQnOicnfT4ke2VzYyhwWzFdKX08L29wdGlvbj5gKS5qb2luKCcnKX08',
'L3NlbGVjdD48L2xhYmVsPmA7CmNvbnN0IGl0ZW1MaXN0PSgpPT5gPGRhdGFsaXN0IGlkPSJhbGxJ',
'dGVtcyI+JHtJVEVNUy5tYXAoaT0+YDxvcHRpb24gdmFsdWU9IiR7ZXNjKGkuaWQpfSI+JHtlc2Mo',
'aS5jb2RlKX0gfCAke2VzYyhpLm5hbWUpfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvZGF0YWxpc3Q+',
'YDsKZnVuY3Rpb24gZmluZEl0ZW0odCl7Y29uc3Qgcz1TdHJpbmcodCkudHJpbSgpO2lmKCFzKXJl',
'dHVybiBudWxsO2NvbnN0IHA9cy5zcGxpdCgnfCcpO2NvbnN0IGs9KC9eQkVOQkFOXHwvaS50ZXN0',
'KHMpP3BbcC5sZW5ndGgtMV06cFswXSkudHJpbSgpLnRvTG93ZXJDYXNlKCk7cmV0dXJuIEJZW2td',
'fHxCWVtrLnBhZFN0YXJ0KDUsJzAnKV18fElURU1TLmZpbmQoaT0+aS5jb2RlLnRvTG93ZXJDYXNl',
'KCk9PT1rKXx8bnVsbH0KZnVuY3Rpb24gaGludCgpe2NvbnN0IGY9JCgnI3R4Rm9ybScpO2lmKCFm',
'KXJldHVybjtjb25zdCBpPWZpbmRJdGVtKGYuZWxlbWVudHMuc2t1LnZhbHVlKTt1aS50eEl0ZW09',
'Zi5lbGVtZW50cy5za3UudmFsdWU7JCgnI2hpbnQnKS5pbm5lckhUTUw9aT9gPGI+PGJkaT4ke2Vz',
'YyhpLm5hbWUpfTwvYmRpPjwvYj4gwrcg2KfZhNmF2KrYp9itOiBBQkVTTyA8Yj4ke2ZtdChhdihp',
'LmlkLCdBQkVTTycpKX08L2I+IMK3IEFFU08gPGI+JHtmbXQoYXYoaS5pZCwnQUVTTycpKX08L2I+',
'ICR7ZXNjKGkudW5pdCl9YDooZi5lbGVtZW50cy5za3UudmFsdWU/J9mE2Kcg2YrZiNis2K8g2LXZ',
'htmBINio2YfYsNinINin2YTYsdmC2YUg2KPZiCDYp9mE2YPZiNivJzon2KfZg9iq2Kgg2LHZgtmF',
'INin2YTYtdmG2YEg2KPZiCDYp9mE2YPZiNivINij2Ygg2KzYstihINmF2YYg2KfZhNmI2LXZgSDZ',
'iNin2K7YqtixJyl9ClZJRVdTLm1vdmU9KCk9PnsKICBjb25zdCB0PXVpLnR4VHlwZSx4PXQ9PT0n',
'VHJhbnNmZXInOwogIHJldHVybiBgPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBjbGFzcz0icm93IiBz',
'dHlsZT0ibWFyZ2luLWJvdHRvbToxMnB4Ij4ke1snSXNzdWUnLCdSZWNlaXB0JywnVHJhbnNmZXIn',
'LCdSZXR1cm4gdG8gU3RvY2snLCdEYW1hZ2VkIFJldHVybiddLm1hcChrPT5gPGJ1dHRvbiBjbGFz',
'cz0iYnRuICR7dD09PWs/J29uJzonJ30iIGRhdGEtdHQ9IiR7a30iPiR7dG5hbWUoayl9PC9idXR0',
'b24+YCkuam9pbignJyl9PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAyMTBweCI+2KPZhtmI2KfYuSDY',
'o9iu2LHZiTxzZWxlY3QgaWQ9Im1vcmVUeXBlIj48b3B0aW9uIHZhbHVlPSIiPtin2K7YqtixPC9v',
'cHRpb24+JHtPYmplY3Qua2V5cyhUWVBFUykuZmlsdGVyKGs9PiFbJ0lzc3VlJywnUmVjZWlwdCcs',
'J1RyYW5zZmVyJywnUmV0dXJuIHRvIFN0b2NrJywnRGFtYWdlZCBSZXR1cm4nLCdUcmFuc2ZlciBP',
'dXQnLCdUcmFuc2ZlciBJbiddLmluY2x1ZGVzKGspKS5tYXAoaz0+YDxvcHRpb24gdmFsdWU9IiR7',
'a30iICR7dD09PWs/J3NlbGVjdGVkJzonJ30+JHt0bmFtZShrKX08L29wdGlvbj5gKS5qb2luKCcn',
'KX08L3NlbGVjdD48L2xhYmVsPjwvZGl2PgogIDxmb3JtIGlkPSJ0eEZvcm0iPjxoMj4ke3RuYW1l',
'KHQpfTwvaDI+PGRpdiBjbGFzcz0iZm9ybSI+PGxhYmVsPtin2YTYtdmG2YE8aW5wdXQgbmFtZT0i',
'c2t1IiBsaXN0PSJhbGxJdGVtcyIgdmFsdWU9IiR7ZXNjKHVpLnR4SXRlbSl9IiByZXF1aXJlZCBh',
'dXRvY29tcGxldGU9Im9mZiI+PC9sYWJlbD48bGFiZWw+JHt4PyfZhdmGINmF2K7YstmGJzon2KfZ',
'hNmF2K7YstmGJ30ke3doU2VsKCd3aCcsdWkudHhXaCl9PC9sYWJlbD4ke2ZpZWxkKCdxdHknLCfY',
'p9mE2YPZhdmK2KknLCcnLCdudW1iZXInLCdtaW49IjAuMDEiIHN0ZXA9ImFueSIgcmVxdWlyZWQn',
'KX0ke2ZpZWxkKCdkYXRlJywn2KfZhNiq2KfYsdmK2K4nLHRvZGF5KCksJ2RhdGUnLCdyZXF1aXJl',
'ZCBtaW49IjIwMjYtMTItMDEiIG1heD0iJyt0b2RheSgpKyciJyl9JHtmaWVsZCgncmVmJywn2LHZ',
'gtmFINil2LDZhiDYp9mE2LXYsdmBJywnJywndGV4dCcsdD09PSdJc3N1ZSd8fHg/J3JlcXVpcmVk',
'JzonJyl9JHtwZXJzb24oJ3JlY3YnLCfYp9mE2YXYs9iq2YTZhScsJ0VsZWN0cmljYWwgVGVhbScp',
'fSR7cGVyc29uKCdoYW5kJywn2KfZhNmF2Y/Ys9mE2ZDZkdmFJywnV2FyZWhvdXNlIFRlYW0nLHVp',
'Lndobyl9PGxhYmVsPtit2KfZhNipINin2YTYtdmG2YE8c2VsZWN0IG5hbWU9ImNvbmQiPjxvcHRp',
'b24gdmFsdWU9IiI+2KfYrtiq2LE8L29wdGlvbj4ke0NPTkRTLm1hcChjPT5gPG9wdGlvbj4ke2N9',
'PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD4ke2ZpZWxkKCdzZXJpYWwnLCfY',
'p9mE2LHZgtmFINin2YTYqtiz2YTYs9mE2YonLCcnKX0ke2ZpZWxkKCdsb2MnLCfYp9mE2YXZiNmC',
'2LkgLyDYp9mE2YjYrNmH2KknLCcnKX0ke2ZpZWxkKCdub3RlcycsJ9mF2YTYp9it2LjYp9iqJywn',
'Jyl9PC9kaXY+CiAgPHAgY2xhc3M9Im11dCIgc3R5bGU9Im1hcmdpbjoxMnB4IDAiPtio2LnYryDY',
'qtiz2KzZitmEINin2YTYrdix2YPYqdiMINmK2LnYqtmF2K/Zh9inINij2YXZitmGINin2YTZhdiu',
'2LLZhiDYq9mFINmF2LPYqtmE2YUg2KfZhNmD2YfYsdio2KfYoSDZg9mE2Ywg2KjYrdiz2KfYqNmH',
'INij2Ygg2KjYsdmC2YUgUElOINin2YTYrtin2LUg2KjZhy4g2YTYpyDYqtmP2LPYrNmR2Y7ZhCDY',
'p9mE2KrZiNmC2YrYudin2Kog2LnZhtivINil2YbYtNin2KEg2KfZhNit2LHZg9ipLjwvcD48cCBp',
'ZD0iaGludCIgY2xhc3M9Im11dCI+PC9wPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtiq2LPYrNmK',
'2YQg2KfZhNit2LHZg9ipPC9idXR0b24+PC9mb3JtPiR7aXRlbUxpc3QoKX08L2Rpdj5gOwp9OwpB',
'RlRFUi5tb3ZlPWhpbnQ7CgovKiAtLS0tLS0tLS0tIHNjYW4gJiBjb3VudCAtLS0tLS0tLS0tICov',
'ClZJRVdTLmNvdW50PSgpPT57CiAgY29uc3QgaT11aS5jdXImJkJZW3VpLmN1cl0scm93cz1PYmpl',
'Y3QuZW50cmllcyh1aS5kb25lKS5tYXAoKFtrLGRdKT0+YDx0cj48dGQ+JHtpdGVtTGluayhrLnNw',
'bGl0KCd8JylbMF0pfTwvdGQ+PHRkPiR7ay5zcGxpdCgnfCcpWzFdfTwvdGQ+PHRkPiR7Zm10KGQu',
'c3lzKX08L3RkPjx0ZD4ke2ZtdChkLmFjdCl9PC90ZD48dGQ+PHNwYW4gY2xhc3M9InBpbGwgJHtk',
'LmFjdC1kLnN5cz8nbG93Jzonb2snfSIgZGlyPSJsdHIiPiR7ZC5hY3Q+ZC5zeXM/JysnOicnfSR7',
'Zm10KGQuYWN0LWQuc3lzKX08L3NwYW4+PC90ZD48L3RyPmApLmpvaW4oJycpOwogIHJldHVybiBg',
'PGRpdiBjbGFzcz0iZ3JpZCBnMiI+PGRpdiBjbGFzcz0iY2FyZCI+PGxhYmVsPtin2YTZhdiu2LLZ',
'hiR7d2hTZWwoJ2N3aCcsdWkuY3doKX08L2xhYmVsPgogIDxkaXYgY2xhc3M9InNjYW5ib3giIHN0',
'eWxlPSJtYXJnaW46MTBweCAwIj48dmlkZW8gaWQ9InZpZGVvIiBwbGF5c2lubGluZSBtdXRlZCBo',
'aWRkZW4+PC92aWRlbz48ZGl2IGlkPSJjYW1Nc2ciPti12YjZkdixINmF2YTYtdmCIFFSINin2YTY',
'rtin2LUg2KjYp9mE2LXZhtmBPC9kaXY+PC9kaXY+CiAgPGRpdiBjbGFzcz0icm93Ij48bGFiZWwg',
'Y2xhc3M9ImJ0biBwcmkiIHN0eWxlPSJmbGV4OjE7dGV4dC1hbGlnbjpjZW50ZXI7Zm9udC1zaXpl',
'OjE0cHg7Y29sb3I6dmFyKC0tYWNjZmcpIj7wn5O3INi12YjZkdixINmD2YjYryBRUjxpbnB1dCBp',
'ZD0ic2hvdCIgdHlwZT0iZmlsZSIgYWNjZXB0PSJpbWFnZS8qIiBjYXB0dXJlPSJlbnZpcm9ubWVu',
'dCIgaGlkZGVuPjwvbGFiZWw+JHtvbmxpbmU/Jyc6JzxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1h',
'Y3Q9ImNhbSI+2YPYp9mF2YrYsdinINmF2KjYp9i02LHYqTwvYnV0dG9uPid9PC9kaXY+CiAgPGZv',
'cm0gaWQ9ImNvZGVGb3JtIiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPjxsYWJl',
'bD7Yo9mIINin2YPYqtioINin2YTYsdmC2YUgLyDYp9mE2YPZiNiv2Iwg2KPZiCDYp9iz2KrYrtiv',
'2YUg2YLYp9ix2KYg2KfZhNio2KfYsdmD2YjYrzxpbnB1dCBpZD0iY29kZSIgbGlzdD0iYWxsSXRl',
'bXMiIGF1dG9jb21wbGV0ZT0ib2ZmIj48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biI+2KjYrdir',
'PC9idXR0b24+PC9mb3JtPiR7aXRlbUxpc3QoKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJjYXJkIj4k',
'e2k/YDxoMj48YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC9oMj48cCBjbGFzcz0ibXV0IiBkaXI9',
'Imx0ciI+JHtlc2MoaS5pZCl9IMK3ICR7ZXNjKGkuY29kZSl9PC9wPjxwPtin2YTZhdmI2YLYuTog',
'PGJkaT4ke2VzYygodWkuY3doPT09J0FCRVNPJz9pLmxvY0E6aS5sb2NCKXx8J9i62YrYsSDZhdiz',
'2KzZhCcpfTwvYmRpPjxicj7Ysdi12YrYryDYp9mE2YbYuNin2YUg2YHZiiAke3VpLmN3aH06IDxi',
'IHN0eWxlPSJmb250LXNpemU6MjZweCI+JHtmbXQoYXYoaS5pZCx1aS5jd2gpKX08L2I+ICR7ZXNj',
'KGkudW5pdCl9PC9wPjxmb3JtIGlkPSJjb3VudEZvcm0iIGNsYXNzPSJmb3JtIiBkYXRhLXN5cz0i',
'JHthdihpLmlkLHVpLmN3aCl9Ij4ke2ZpZWxkKCdhY3R1YWwnLCfYp9mE2LnYr9ivINin2YTZgdi5',
'2YTZiicsJycsJ251bWJlcicsJ21pbj0iMCIgc3RlcD0iYW55IiByZXF1aXJlZCBpbnB1dG1vZGU9',
'ImRlY2ltYWwiJyl9JHtwZXJzb24oJ3dobycsJ9in2YTZgtin2KbZhSDYqNin2YTYrNix2K8nLCdX',
'YXJlaG91c2UgVGVhbScsdWkud2hvKX08YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7Yp9i52KrZhdin',
'2K8g2KfZhNis2LHYrzwvYnV0dG9uPjwvZm9ybT48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJn',
'aW4tdG9wOjEwcHgiPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InR4Zm9yIiBkYXRhLWlk',
'PSIke2VzYyhpLmlkKX0iPti12LHZgSDYo9mIINin2LPYqtmE2KfZhSDZh9iw2Kcg2KfZhNi12YbZ',
'gTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1pdGVtPSIke2VzYyhpLmlkKX0iPtiq',
'2YHYp9i12YrZhNmHPC9idXR0b24+PC9kaXY+YDonPGgyPtin2YTYtdmG2YEg2KfZhNmF2YXYs9mI',
'2K08L2gyPjxwIGNsYXNzPSJtdXQiPtin2YXYs9itINmD2YjYryDYp9mE2LXZhtmBINmE2YrYuNmH',
'2LEg2LHYtdmK2K/ZhyDZiNmF2YjZgti52YfYjCDYq9mFINiz2KzZkdmEINin2YTYudiv2K8g2KfZ',
'hNmB2LnZhNmKLjwvcD4nfTwvZGl2PjwvZGl2PgogIDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xh',
'c3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+2KzZhNiz',
'2Kkg2KfZhNis2LHYryAoJHtPYmplY3Qua2V5cyh1aS5kb25lKS5sZW5ndGh9KTwvaDI+PGJ1dHRv',
'biBjbGFzcz0iYnRuIiBkYXRhLWFjdD0icmVzZXQiPtio2K/YoSDYrNmE2LPYqSDYrNiv2YrYr9ip',
'PC9idXR0b24+PC9kaXY+JHt0YWJsZShbJ9in2YTYtdmG2YEnLCfYp9mE2YXYrtiy2YYnLCfYp9mE',
'2YbYuNin2YUnLCfYp9mE2YHYudmE2YonLCfYp9mE2YHYsdmCJ10scm93cywn2YTZhSDZitiq2YUg',
'2KzYsdivINij2Yog2LXZhtmBINio2LnYrycpfTwvZGl2PmA7Cn07CmZ1bmN0aW9uIGZvdW5kKHQp',
'e2RpcnR5PWZhbHNlO2lmKC9eQkVOQkFOXHxUT09MXHwvaS50ZXN0KFN0cmluZyh0KS50cmltKCkp',
'fHwoL15ULVxkKyQvaS50ZXN0KFN0cmluZyh0KS50cmltKCkpJiZleHRyYS50Y2F0LnNvbWUodT0+',
'dS5uby50b0xvd2VyQ2FzZSgpPT09U3RyaW5nKHQpLnRyaW0oKS50b0xvd2VyQ2FzZSgpKSkpe3Rj',
'Rm91bmQodCk7cmV0dXJufWNvbnN0IGk9ZmluZEl0ZW0odCk7aWYoIWkpe3RvYXN0KCfZhNinINmK',
'2YjYrNivINi12YbZgSDYqNin2YTZg9mI2K8gJytTdHJpbmcodCkuc2xpY2UoMCw0MCkpO3JldHVy',
'bn1zdG9wQ2FtKCk7dWkuY3VyPWkuaWQ7bmF2aWdhdG9yLnZpYnJhdGU/Lig4MCk7cmVuZGVyKCk7',
'JCgnI2FjdHVhbCxbbmFtZT1hY3R1YWxdJyk/LmZvY3VzKCl9CmZ1bmN0aW9uIHN0b3BDYW0oKXtz',
'dHJlYW0/LmdldFRyYWNrcygpLmZvckVhY2godD0+dC5zdG9wKCkpO3N0cmVhbT1udWxsfQpjb25z',
'dCBjdj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMnKSxjeD1jdi5nZXRDb250ZXh0KCcy',
'ZCcse3dpbGxSZWFkRnJlcXVlbnRseTp0cnVlfSk7CmZ1bmN0aW9uIGRlY29kZShzcmMsdyxoLG1h',
'eCl7Y29uc3Qgaz1NYXRoLm1pbigxLG1heC9NYXRoLm1heCh3LGgpKTtjdi53aWR0aD13Kmt8MDtj',
'di5oZWlnaHQ9aCprfDA7Y3guZHJhd0ltYWdlKHNyYywwLDAsY3Yud2lkdGgsY3YuaGVpZ2h0KTtj',
'b25zdCBkPWN4LmdldEltYWdlRGF0YSgwLDAsY3Yud2lkdGgsY3YuaGVpZ2h0KTtyZXR1cm4gd2lu',
'ZG93LmpzUVI/anNRUihkLmRhdGEsZC53aWR0aCxkLmhlaWdodCk/LmRhdGE6bnVsbH0KYXN5bmMg',
'ZnVuY3Rpb24gc3RhcnRDYW0oKXsKICB0cnl7c3RyZWFtPWF3YWl0IG5hdmlnYXRvci5tZWRpYURl',
'dmljZXMuZ2V0VXNlck1lZGlhKHt2aWRlbzp7ZmFjaW5nTW9kZTonZW52aXJvbm1lbnQnfX0pO2Nv',
'bnN0IHY9JCgnI3ZpZGVvJyk7di5zcmNPYmplY3Q9c3RyZWFtO3YuaGlkZGVuPWZhbHNlOyQoJyNj',
'YW1Nc2cnKS5oaWRkZW49dHJ1ZTthd2FpdCB2LnBsYXkoKTsKICAgIGNvbnN0IHRpY2s9KCk9Pntp',
'Zighc3RyZWFtfHwhdi5pc0Nvbm5lY3RlZClyZXR1cm4gc3RvcENhbSgpO2lmKHYudmlkZW9XaWR0',
'aCl7Y29uc3QgdD1kZWNvZGUodix2LnZpZGVvV2lkdGgsdi52aWRlb0hlaWdodCw4MDApO2lmKHQp',
'cmV0dXJuIGZvdW5kKHQpfXJlcXVlc3RBbmltYXRpb25GcmFtZSh0aWNrKX07dGljaygpOwogIH1j',
'YXRjaChlKXtjb25zdCBtPSQoJyNjYW1Nc2cnKTtpZihtKW0udGV4dENvbnRlbnQ9J9in2YTZg9in',
'2YXZitix2Kcg2KfZhNmF2KjYp9i02LHYqSDYutmK2LEg2YXYqtin2K3YqSDZh9mG2KcuINin2LPY',
'qtiu2K/ZhSDYstixIMKr2LXZiNmR2LEg2YPZiNivIFFSwrsuJ30KfQpmdW5jdGlvbiBzaG90KGZp',
'bGUpe2NvbnN0IGltZz1uZXcgSW1hZ2UoKSx1cmw9VVJMLmNyZWF0ZU9iamVjdFVSTChmaWxlKTtp',
'bWcub25sb2FkPSgpPT57Y29uc3QgdD1kZWNvZGUoaW1nLGltZy53aWR0aCxpbWcuaGVpZ2h0LDE0',
'MDApfHxkZWNvZGUoaW1nLGltZy53aWR0aCxpbWcuaGVpZ2h0LDcwMCk7VVJMLnJldm9rZU9iamVj',
'dFVSTCh1cmwpO3Q/Zm91bmQodCk6dG9hc3QoJ9mE2YUg2KPYqti52LHZgSDYudmE2Ykg2KfZhNmD',
'2YjYry4g2YLYsdmR2Kgg2KfZhNmD2KfZhdmK2LHYpyDZiNi12YjZkdixINmB2Yog2KXYttin2KHY',
'qSDYo9mI2LbYrScpfTtpbWcub25lcnJvcj0oKT0+dG9hc3QoJ9iq2LnYsNixINmB2KrYrSDYp9mE',
'2LXZiNix2KknKTtpbWcuc3JjPXVybH0KCi8qIC0tLS0tLS0tLS0gc3RvY2sgc3RhdHVzLCBsb2cs',
'IHJlcG9ydCwgdG9vbHMgLS0tLS0tLS0tLSAqLwpmdW5jdGlvbiBzdG9ja1RhYmxlKCl7CiAgY29u',
'c3QgTD1bXTtmb3IoY29uc3QgaSBvZiBJVEVNUylpZihtYXRjaChpLHVpLnEpKWZvcihjb25zdCB3',
'IG9mIFdIKXtpZihmaWx0ZXImJnchPT1maWx0ZXIpY29udGludWU7Y29uc3Qgcz1TVFtpLmlkKyd8',
'Jyt3XTtpZih1aS5zdGF0dXM/c3RhdHVzKGksdyk9PT11aS5zdGF0dXM6dHJ1ZSlMLnB1c2goW2ks',
'dyxzXSl9CiAgY29uc3QgcGc9cGFnZXIoTC5sZW5ndGgsNDApOwogIHJldHVybiB0YWJsZShbJ9in',
'2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2K7YstmGJywn2YXYqtin2K0nLCfYqtit2Kog',
'2KfZhNmB2K3YtScsJ9iq2K3YqiDYp9mE2KXYtdmE2KfYrScsJ9iq2KfZhNmBJywn2KXYrNmF2KfZ',
'hNmKINmB2LnZhNmKJywn2KfZhNit2KfZhNipJ10sTC5zbGljZSh1aS5wYWdlKjQwLHVpLnBhZ2Uq',
'NDArNDApLm1hcCgoW2ksdyxzXSk9PmA8dHI+PHRkPiR7aXRlbUxpbmsoaS5pZCl9PC90ZD48dGQg',
'Y2xhc3M9IndyYXAiPjxiZGk+JHtlc2MoaS5uYW1lKX08L2JkaT48L3RkPjx0ZD4ke3d9PC90ZD48',
'dGQ+PGI+JHtmbXQocy5hdil9PC9iPjwvdGQ+PHRkPiR7Zm10KHMuaW5zcCl9PC90ZD48dGQ+JHtm',
'bXQocy5yZXApfTwvdGQ+PHRkPiR7Zm10KHMuZGFtKX08L3RkPjx0ZD4ke2ZtdChzLmF2K3MuaW5z',
'cCtzLnJlcCtzLmRhbSl9PC90ZD48dGQ+JHtwaWxsKHN0YXR1cyhpLHcpKX08L3RkPjwvdHI+YCku',
'am9pbignJykpK3BnOwp9ClZJRVdTLnN0b2NrPSgpPT5gPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBj',
'bGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij48bGFiZWw+2KjYrdirPGlucHV0',
'IGlkPSJxIiB2YWx1ZT0iJHtlc2ModWkucSl9Ij48L2xhYmVsPjxsYWJlbCBzdHlsZT0iZmxleDow',
'IDEgMTUwcHgiPtin2YTZhdiu2LLZhiR7d2hTZWwoJ2ZpbHRlcicsZmlsdGVyLHRydWUpfTwvbGFi',
'ZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxNTBweCI+2KfZhNit2KfZhNipPHNlbGVjdCBpZD0i',
'c3RhdHVzIj48b3B0aW9uIHZhbHVlPSIiPtin2YTZg9mEPC9vcHRpb24+JHtPYmplY3QuZW50cmll',
'cyhTTkFNRSkubWFwKChbayx2XSk9PmA8b3B0aW9uIHZhbHVlPSIke2t9IiAke3VpLnN0YXR1cz09',
'PWs/J3NlbGVjdGVkJzonJ30+JHt2fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFi',
'ZWw+PC9kaXY+PGRpdiBpZD0ibGlzdCI+JHtzdG9ja1RhYmxlKCl9PC9kaXY+PC9kaXY+YDsKZnVu',
'Y3Rpb24gbG9nVGFibGUoKXsKICBjb25zdCBxPXVpLmhpc3RRLnRvTG93ZXJDYXNlKCksTD1bLi4u',
'VFgsLi4uaGlzdC5zbGljZSgpLnJldmVyc2UoKSwuLi5QQVNULnNsaWNlKCkucmV2ZXJzZSgpXS5m',
'aWx0ZXIobT0+IXF8fFttLmRhdGUsdG5hbWUobS50eXBlKSxtLnR5cGUsbS53aCxtLml0ZW0sQllb',
'bS5pdGVtXT8uY29kZSxCWVttLml0ZW1dPy5uYW1lLG0ucmVmLG0ucmVjdixtLmxvYyxtLnNlcmlh',
'bF0uam9pbignICcpLnRvTG93ZXJDYXNlKCkuaW5jbHVkZXMocSkpLHBnPXBhZ2VyKEwubGVuZ3Ro',
'LDQwKTsKICByZXR1cm4gdGFibGUoWyfYp9mE2KrYp9ix2YrYricsJ9in2YTYrdix2YPYqScsJ9in',
'2YTZhdiu2LLZhicsJ9in2YTYtdmG2YEnLCfYp9mE2YjYtdmBJywn2KfZhNmD2YXZitipJywn2LHZ',
'gtmFINin2YTYpdiw2YYnLCfYp9mE2YXYs9iq2YTZhScsJ9in2YTZhdmI2YLYuScsJ9in2YTYs9mK',
'2LHZitin2YQnLCfYs9is2ZHZhNmH2KcnLCfYp9mE2KrYrdmC2YInXSxMLnNsaWNlKHVpLnBhZ2Uq',
'NDAsdWkucGFnZSo0MCs0MCkubWFwKG09Pntjb25zdCBjPW0uaGlzdD8nJzpjaGVjayhtKSxzaWdu',
'ZWQ9U3RyaW5nKG0ud3NpZykuc3RhcnRzV2l0aCgnWWVzJykmJlN0cmluZyhtLmVzaWcpLnN0YXJ0',
'c1dpdGgoJ1llcycpLGNhblNpZ249WydhZG1pbicsJ2tlZXBlcicsJ2VsZWN0cmljYWwnXS5pbmNs',
'dWRlcyhCQlUudXNlcigpPy5yb2xlKSxjYW5FZGl0PUJCVS5jYW4oJ3dyaXRlJykmJighbmVlZFNp',
'Z24obSl8fCFzaWduZWQpO3JldHVybiBgPHRyPjx0ZD4ke2VzYyhtLmRhdGUpfTwvdGQ+PHRkPiR7',
'dG5hbWUobS50eXBlKX08L3RkPjx0ZD4ke2VzYyhtLndofHwn4oCUJyl9PC90ZD48dGQ+JHtpdGVt',
'TGluayhtLml0ZW0pfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKEJZW20uaXRlbV0/',
'Lm5hbWUpfTwvYmRpPjwvdGQ+PHRkPiR7Zm10KG0ucXR5KX08L3RkPjx0ZD4ke2VzYyhtLnJlZil9',
'PC90ZD48dGQ+JHtlc2MobS5yZWN2fHwnJyl9PC90ZD48dGQ+JHtlc2MobS5sb2MpfTwvdGQ+PHRk',
'PiR7ZXNjKG0uc2VyaWFsKX08L3RkPjx0ZD4ke20uYnk/YDxiZGk+JHtlc2MobS5ieSl9PC9iZGk+',
'JHttLnRzP2A8ZGl2IGNsYXNzPSJtdXQiIHN0eWxlPSJmb250LXNpemU6MTFweCI+JHtlc2MobS50',
'cyl9PC9kaXY+YDonJ31gOic8c3BhbiBjbGFzcz0ibXV0Ij7igJQ8L3NwYW4+J308L3RkPjx0ZD4k',
'e20uaGlzdD8nPHNwYW4gY2xhc3M9Im11dCI+2LPYrNmEIDIwMjY8L3NwYW4+JzpgJHtjP2A8YnV0',
'dG9uIGNsYXNzPSJwaWxsIHdhcm4iIHN0eWxlPSJib3JkZXI6MDtjdXJzb3I6cG9pbnRlciIgZGF0',
'YS1maXg9IiR7ZXNjKG0uaWQpfSI+JHtjfTwvYnV0dG9uPmA6JzxzcGFuIGNsYXNzPSJwaWxsIG9r',
'Ij7Ys9mE2YrZhTwvc3Bhbj4nfSR7bS5zaGVldD8oR1M/KGNhbkVkaXQ/YCA8YnV0dG9uIGNsYXNz',
'PSJidG4iIGRhdGEtZml4PSIke2VzYyhtLmlkKX0iPtiq2LnYr9mK2YQ8L2J1dHRvbj5gOicnKTon',
'IDxzcGFuIGNsYXNzPSJtdXQiPtmF2YYg2KfZhNi02YrYqjwvc3Bhbj4nKTpgJHtjYW5FZGl0P2A8',
'YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtZml4PSIke2VzYyhtLmlkKX0iPtiq2LnYr9mK2YQ8L2J1',
'dHRvbj5gOicnfSAke3NpZ25lZHx8IW5lZWRTaWduKG0pfHwhY2FuU2lnbj8nJzpgIDxidXR0b24g',
'Y2xhc3M9ImJ0biIgZGF0YS1zaWduPSIke2VzYyhtLmlkKX0iPiR7QkJVLnVzZXIoKT8ucm9sZT09',
'PSdlbGVjdHJpY2FsJz8n2KfYudiq2YXYp9ivINin2YTZg9mH2LHYqNin2KEnOifYp9iz2KrZg9mF',
'2KfZhCDYp9mE2KrZiNmC2YrYuSd9PC9idXR0b24+YH0gJHtCQlUudXNlcigpPy5yb2xlPT09J2Fk',
'bWluJz9gPGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0YS12b2lkPSIke2VzYyhtLmlkKX0iPtil',
'2YTYutin2KE8L2J1dHRvbj5gOicnfWB9YH08L3RkPjwvdHI+YH0pLmpvaW4oJycpKStwZzsKfQpW',
'SUVXUy5sb2c9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJt',
'YXJnaW4tYm90dG9tOjEwcHgiPjxsYWJlbD7YqNit2Ksg2KjYp9mE2LXZhtmBINij2Ygg2LHZgtmF',
'INin2YTYpdiw2YYg2KPZiCDYp9mE2YXYs9iq2YTZhSDYo9mIINin2YTZhdmI2YLYuSDYo9mIINin',
'2YTYs9mK2LHZitin2YQ8aW5wdXQgaWQ9Imhpc3RRIiB2YWx1ZT0iJHtlc2ModWkuaGlzdFEpfSI+',
'PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjc3ZMb2ciPtiq2LXYr9mK2LEg',
'2KfZhNiz2KzZhDwvYnV0dG9uPjwvZGl2PjxkaXYgaWQ9Imxpc3QiPiR7bG9nVGFibGUoKX08L2Rp',
'dj48L2Rpdj5gOwpmdW5jdGlvbiByZXBvcnQoKXsKICBjb25zdCB5PXVpLm1vbnRoLnNsaWNlKDAs',
'NCksbW89K3VpLm1vbnRoLnNsaWNlKDUpLGFnZz17fTsKICBmb3IoY29uc3QgbSBvZiBtb3Zlcygp',
'KXtpZih1aS5yZXBXaCYmbS53aCE9PXVpLnJlcFdoKWNvbnRpbnVlO2lmKG0udHlwZSE9PSdJc3N1',
'ZScmJm0udHlwZSE9PSdSZXR1cm4gdG8gU3RvY2snKWNvbnRpbnVlO2lmKCFtLmRhdGUuc3RhcnRz',
'V2l0aCh5KXx8bS5kYXRlLnNsaWNlKDAsNyk+dWkubW9udGgpY29udGludWU7Y29uc3QgYT1hZ2db',
'bS5pdGVtXXx8KGFnZ1ttLml0ZW1dPXtpc3M6MCxyZXQ6MCx5dGQ6MH0pLHE9bnVtKG0ucXR5KTth',
'Lnl0ZCs9bS50eXBlPT09J0lzc3VlJz9xOi1xO2lmKG0uZGF0ZS5zdGFydHNXaXRoKHVpLm1vbnRo',
'KSltLnR5cGU9PT0nSXNzdWUnP2EuaXNzKz1xOmEucmV0Kz1xfQogIHJldHVybiBPYmplY3QuZW50',
'cmllcyhhZ2cpLmZpbHRlcigoW2lkXSk9PkJZW2lkXSkubWFwKChbaWQsYV0pPT57Y29uc3QgaT1C',
'WVtpZF0sYXZnPWEueXRkL21vLHN0PWF2KGlkLHVpLnJlcFdoKSxjb3Zlcj1hdmc+MD9zdC9hdmc6',
'bnVsbDtyZXR1cm57aSwuLi5hLG5ldDphLmlzcy1hLnJldCxhdmcsc3QsY292ZXIsZmxhZzphdmc8',
'PTA/Jyc6c3Q8PTA/J9in2LfZhNioINmB2YjYsdmL2KcnOmNvdmVyPExFQUQ/J9in2LfZhNioINmC',
'2LHZitio2YvYpyc6Jyd9fSkuc29ydCgoYSxiKT0+Yi5uZXQtYS5uZXR8fGIueXRkLWEueXRkKTsK',
'fQpWSUVXUy5yZXA9KCk9PnsKICBjb25zdCBSPXJlcG9ydCgpLHN1bT1rPT5SLnJlZHVjZSgocyxy',
'KT0+cytyW2tdLDApLHJlPVIuZmlsdGVyKHI9PnIuZmxhZykubGVuZ3RoLHBnPXBhZ2VyKFIubGVu',
'Z3RoLDMwKTsKICByZXR1cm4gYDxkaXYgY2xhc3M9ImNhcmQgZ3JpZCI+PGRpdiBjbGFzcz0icm93',
'Ij48bGFiZWw+2KfZhNi02YfYsTxpbnB1dCB0eXBlPSJtb250aCIgaWQ9Im1vbnRoIiB2YWx1ZT0i',
'JHtlc2ModWkubW9udGgpfSI+PC9sYWJlbD48bGFiZWw+2KfZhNmF2K7YstmGJHt3aFNlbCgncmVw',
'V2gnLHVpLnJlcFdoLHRydWUpfTwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0i',
'Y3N2UmVwIj7Yqti12K/ZitixINin2YTYqtmC2LHZitixPC9idXR0b24+PC9kaXY+PC9kaXY+CiAg',
'PGRpdiBjbGFzcz0iZ3JpZCBnNCI+JHtbWyfYpdis2YXYp9mE2Yog2KfZhNi12LHZgScsc3VtKCdp',
'c3MnKV0sWyfZhdix2KrYrNi52KfYqiDYtdin2YTYrdipJyxzdW0oJ3JldCcpXSxbJ9i12KfZgdmK',
'INmF2YbYsCDYqNiv2KfZitipINin2YTYs9mG2KknLHN1bSgneXRkJyldLFsn2KPYtdmG2KfZgSDY',
'qtit2KrYp9isINi32YTYqCcscmVdXS5tYXAoKFtsLHZdKT0+YDxkaXYgY2xhc3M9ImNhcmQga3Bp',
'Ij48c3Bhbj4ke2x9PC9zcGFuPjxiPiR7Zm10KHYpfTwvYj48L2Rpdj5gKS5qb2luKCcnKX08L2Rp',
'dj4KICA8ZGl2IGNsYXNzPSJjYXJkIj4ke3RhYmxlKFsn2KfZhNmD2YjYrycsJ9in2YTZiNi12YEn',
'LCfYtdix2YEg2KfZhNi02YfYsScsJ9mF2LHYqtis2LknLCfYtdin2YHZiicsJ9mF2YbYsCDYqNiv',
'2KfZitipINin2YTYs9mG2KknLCfYp9mE2YXYqtmI2LPYtyDYp9mE2LTZh9ix2YonLCfYp9mE2LHY',
'tdmK2K8nLCfYtNmH2YjYsSDYp9mE2KrYuti32YrYqScsJ9iq2YbYqNmK2Ycg2KfZhNi32YTYqCdd',
'LFIuc2xpY2UodWkucGFnZSozMCx1aS5wYWdlKjMwKzMwKS5tYXAocj0+YDx0cj48dGQ+JHtpdGVt',
'TGluayhyLmkuaWQpfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKHIuaS5uYW1lKX08',
'L2JkaT48L3RkPjx0ZD4ke2ZtdChyLmlzcyl9PC90ZD48dGQ+JHtmbXQoci5yZXQpfTwvdGQ+PHRk',
'PjxiPiR7Zm10KHIubmV0KX08L2I+PC90ZD48dGQ+JHtmbXQoci55dGQpfTwvdGQ+PHRkPiR7Zm10',
'KHIuYXZnKX08L3RkPjx0ZD4ke2ZtdChyLnN0KX08L3RkPjx0ZD4ke3IuY292ZXI9PW51bGw/J+KA',
'lCc6Zm10KE1hdGgucm91bmQoci5jb3ZlcioxMCkvMTApfTwvdGQ+PHRkPiR7ci5mbGFnP2A8c3Bh',
'biBjbGFzcz0icGlsbCBsb3ciPiR7ci5mbGFnfTwvc3Bhbj5gOicnfTwvdGQ+PC90cj5gKS5qb2lu',
'KCcnKSwn2YTYpyDZitmI2KzYryDYtdix2YEg2KPZiCDYp9ix2KrYrNin2Lkg2YHZiiDZh9iw2Ycg',
'2KfZhNmB2KrYsdipJyl9JHtwZ308cCBjbGFzcz0ibXV0Ij7Ytdin2YHZiiDYp9mE2KfYs9iq2YfZ',
'hNin2YMgPSDYp9mE2LXYsdmBIOKIkiDYp9mE2YXYsdiq2KzYuSDYp9mE2LXYp9mE2K0uIMKr2KfY',
't9mE2Kgg2YLYsdmK2KjZi9inwrsg2LnZhtiv2YXYpyDYqti62LfZiiDYp9mE2YPZhdmK2Kkg2KPZ',
'gtmEINmF2YYgJHtMRUFEfSDYtNmH2LEgKNmF2K/YqSDYp9mE2KrZiNix2YrYryDYp9mE2YXZgdiq',
'2LHYttipINmB2Yog2KfZhNi02YrYqikuPC9wPjwvZGl2PmA7Cn07ClZJRVdTLnRvb2xzPSgpPT5g',
'PGRpdiBjbGFzcz0iY2FyZCBncmlkIj48aDI+2KrYs9mE2YrZhSDYudmH2K/YqTwvaDI+PGZvcm0g',
'aWQ9InRvb2xGb3JtIiBjbGFzcz0iZm9ybSI+JHtmaWVsZCgnY29kZScsJ9mD2YjYryDYp9mE2KPY',
'r9in2KknLHVpLnRwcmU/LmNvZGV8fCcnLCd0ZXh0JywnbGlzdD0idGNvZGVzIicpfSR7dGNEYXRh',
'bGlzdCgpfSR7ZmllbGQoJ25hbWUnLCfYp9mE2KPYr9in2KkgLyDYp9mE2KzZh9in2LInLHVpLnRw',
'cmU/Lm5hbWV8fCcnLCd0ZXh0JywncmVxdWlyZWQnKX0ke2ZpZWxkKCdzZXJpYWwnLCfYp9mE2LHZ',
'gtmFINin2YTYqtiz2YTYs9mE2YonLCcnKX0ke3BlcnNvbignd2hvJywn2KfZhNmF2LPYqtmE2YUn',
'LCdFbGVjdHJpY2FsIFRlYW0nKX08bGFiZWw+2KfZhNmF2K7YstmGJHt3aFNlbCgnd2gnLCdBQkVT',
'TycpfTwvbGFiZWw+JHtmaWVsZCgnZGF0ZScsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScsdG9kYXko',
'KSwnZGF0ZScsJ3JlcXVpcmVkJyl9JHtmaWVsZCgnZHVlJywn2YXZiNi52K8g2KfZhNil2LHYrNin',
'2Lkg2KfZhNmF2KrZiNmC2LknLCcnLCdkYXRlJyl9JHtmaWVsZCgncmVmJywn2LHZgtmFINin2YTY',
'pdiw2YYnLCcnKX08YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7Yqtiz2KzZitmEINin2YTYudmH2K/Y',
'qTwvYnV0dG9uPjwvZm9ybT48L2Rpdj4KPGRpdiBjbGFzcz0iY2FyZCI+JHt0YWJsZShbJ9in2YTY',
'o9iv2KfYqScsJ9in2YTYs9mK2LHZitin2YQnLCfYp9mE2YXYs9iq2YTZhScsJ9in2YTZhdiu2LLZ',
'hicsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScsJ9in2YTZhdiv2Kkg2KjYp9mE2KPZitin2YUnLCfY',
'p9mE2K3Yp9mE2KknLCcnXSxbLi4uZXh0cmEudG9vbHNdLnNvcnQoKGEsYik9PmIuZGF0ZS5sb2Nh',
'bGVDb21wYXJlKGEuZGF0ZSkpLm1hcCh0PT57Y29uc3QgZGF5cz1NYXRoLnJvdW5kKChuZXcgRGF0',
'ZSh0LmJhY2t8fHRvZGF5KCkpLW5ldyBEYXRlKHQuZGF0ZSkpLzg2NGU1KSxsYXRlPSF0LmJhY2sm',
'JnQuZHVlJiZ0LmR1ZTx0b2RheSgpO3JldHVybiBgPHRyPjx0ZD48YmRpPiR7ZXNjKHQubmFtZSl9',
'PC9iZGk+IDxzcGFuIGNsYXNzPSJtdXQiPiR7ZXNjKHQuY29kZSl9PC9zcGFuPjwvdGQ+PHRkPiR7',
'ZXNjKHQuc2VyaWFsKX08L3RkPjx0ZD4ke2VzYyh0Lndobyl9PC90ZD48dGQ+JHtlc2ModC53aCl9',
'PC90ZD48dGQ+JHtlc2ModC5kYXRlKX08L3RkPjx0ZD4ke2RheXN9PC90ZD48dGQ+PHNwYW4gY2xh',
'c3M9InBpbGwgJHt0LmJhY2s/J29rJzpsYXRlPydsb3cnOid3YXJuJ30iPiR7dC5iYWNrPyfYsdis',
'2LnYqiAnK2VzYyh0LmJhY2spOmxhdGU/J9mF2KrYo9iu2LHYqSc6J9mB2Yog2KfZhNi52YfYr9ip',
'J308L3NwYW4+PC90ZD48dGQ+JHt0LmJhY2s/Jyc6YDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1i',
'YWNrPSIke2VzYyh0LmlkKX0iPtin2LPYqtmE2KfZhTwvYnV0dG9uPmB9PC90ZD48L3RyPmB9KS5q',
'b2luKCcnKSwn2YTYpyDYqtmI2KzYryDYudmH2K8g2YXYs9is2YTYqSDYqNi52K8nKX08L2Rpdj5g',
'OwoKLyogLS0tLS0tLS0tLSB0b29scyBjYXRhbG9nICjYrNix2K8g2KfZhNi52K/YqSkgLS0tLS0t',
'LS0tLSAqLwpjb25zdCB0Y05vPSgpPT4nVC0nK1N0cmluZyhNYXRoLm1heCgwLC4uLmV4dHJhLnRj',
'YXQubWFwKHU9PnBhcnNlSW50KFN0cmluZyh1Lm5vKS5yZXBsYWNlKC9cRC9nLCcnKSl8fDApKSsx',
'KS5wYWRTdGFydCg0LCcwJyk7CmNvbnN0IHRjUGF5PXU9PidCRU5CQU58VE9PTHwnK3Uubm87CmNv',
'bnN0IHRjT3V0PXU9PmV4dHJhLnRvb2xzLmZpbmQodD0+dC5jb2RlPT09dS5ubyYmIXQuYmFjayk7',
'CmNvbnN0IHRjVW5pdHM9KCk9PmV4dHJhLnRjYXQuc2xpY2UoKS5zb3J0KChhLGIpPT5TdHJpbmco',
'YS5pdGVtKS5sb2NhbGVDb21wYXJlKFN0cmluZyhiLml0ZW0pLCdhcicpfHxTdHJpbmcoYS5ubyku',
'bG9jYWxlQ29tcGFyZShTdHJpbmcoYi5ubykpKTsKY29uc3QgdGNNYXRjaD0odSxxKT0+IXF8fFt1',
'Lm5vLHUuaXRlbSx1Lm1vZGVsLHUubG9jLHUuY29udGVudHMsdS5ub3Rlcyx1LmNvbmRdLmpvaW4o',
'JyAnKS50b0xvd2VyQ2FzZSgpLmluY2x1ZGVzKFN0cmluZyhxKS50b0xvd2VyQ2FzZSgpKTsKY29u',
'c3QgdGNQaWVjZXM9dT0+KG51bSh1LnBpZWNlcyl8fDEpKihudW0odS5xdHkpfHwxKTsKZnVuY3Rp',
'b24gdGNUYWJsZSgpewogIGNvbnN0IGFsbD10Y1VuaXRzKCksTD1hbGwuZmlsdGVyKHU9PnRjTWF0',
'Y2godSx1aS50cSkpLHBnPXBhZ2VyKEwubGVuZ3RoLDMwKTsKICBjb25zdCBUPXtpdGVtczpuZXcg',
'U2V0KEwubWFwKHU9PnUuaXRlbSkpLnNpemUsdW5pdHM6TC5sZW5ndGgscGllY2VzOkwucmVkdWNl',
'KChzLHUpPT5zK3RjUGllY2VzKHUpLDApLG91dDpMLmZpbHRlcih0Y091dCkubGVuZ3RofTsKICBs',
'ZXQgbGFzdD1udWxsOwogIGNvbnN0IGJvZHk9TC5zbGljZSh1aS5wYWdlKjMwLHVpLnBhZ2UqMzAr',
'MzApLm1hcCh1PT57CiAgICBsZXQgaD0nJztpZih1Lml0ZW0hPT1sYXN0KXtsYXN0PXUuaXRlbTtj',
'b25zdCBnPWFsbC5maWx0ZXIoeD0+eC5pdGVtPT09dS5pdGVtKTtoPWA8dHIgY2xhc3M9ImdycCI+',
'PHRkIGNvbHNwYW49IjciPjxiPjxiZGk+JHtlc2ModS5pdGVtKX08L2JkaT48L2I+IDxzcGFuIGNs',
'YXNzPSJtdXQiPsK3ICR7Zy5sZW5ndGh9INi32YLZhSAvINmI2K3Yr9ipIMK3ICR7Zy5yZWR1Y2Uo',
'KHMseCk9PnMrdGNQaWVjZXMoeCksMCl9INmC2LfYudipPC9zcGFuPjwvdGQ+PC90cj5gfQogICAg',
'Y29uc3Qgbz10Y091dCh1KTsKICAgIHJldHVybiBoK2A8dHI+PHRkIGRpcj0ibHRyIj48YnV0dG9u',
'IGNsYXNzPSJidG4iIGRhdGEtdGN2aWV3PSIke2VzYyh1LmlkKX0iPiR7ZXNjKHUubm8pfTwvYnV0',
'dG9uPjwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKHUubW9kZWx8fCfigJQnKX08L2Jk',
'aT48L3RkPjx0ZD4ke2VzYyh1LnBpZWNlcyl9PC90ZD48dGQ+JHtlc2ModS5xdHkpfTwvdGQ+PHRk',
'PjxiZGk+JHtlc2ModS5sb2MpfTwvYmRpPjwvdGQ+PHRkPiR7ZXNjKHUuY29uZCl9PC90ZD48dGQ+',
'PHNwYW4gY2xhc3M9InBpbGwgJHtvPyd3YXJuJzonb2snfSI+JHtvPyfZhdi5ICcrZXNjKG8ud2hv',
'KTon2YXYqtin2K0nfTwvc3Bhbj48L3RkPjwvdHI+YH0pLmpvaW4oJycpOwogIHJldHVybiBgPGRp',
'diBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbTo4cHgiPjxzcGFuIGNsYXNzPSJwaWxs',
'Ij4ke1QuaXRlbXN9INi12YbZgTwvc3Bhbj48c3BhbiBjbGFzcz0icGlsbCI+JHtULnVuaXRzfSDY',
't9mC2YUgLyDZiNit2K/YqTwvc3Bhbj48c3BhbiBjbGFzcz0icGlsbCI+JHtULnBpZWNlc30g2YLY',
't9i52Kk8L3NwYW4+PHNwYW4gY2xhc3M9InBpbGwgd2FybiI+JHtULm91dH0g2YHZiiDYp9mE2LnZ',
'h9iv2Kk8L3NwYW4+PC9kaXY+YCt0YWJsZShbJ9in2YTZg9mI2K8nLCfYp9mE2LfZgtmFIC8g2KfZ',
'hNmG2YjYuScsJ9i52K/YryDYp9mE2YLYt9i5Jywn2KfZhNi52K/YrycsJ9in2YTZhdmI2YLYuScs',
'J9in2YTYrdin2YTYqScsJ9in2YTYqtmI2YHYsSddLGJvZHksJ9mE2Kcg2KrZiNis2K8g2LnYr9ip',
'INio2LnYry4g2KfYs9iq2YjYsdiv2Yog2KfZhNmC2KfYptmF2Kkg2KPZiCDYo9i22YrZgdmKINi3',
'2YLZhScpK3BnOwp9ClZJRVdTLnRjYXQ9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNz',
'PSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEwcHgiPjxsYWJlbCBzdHlsZT0iZmxleDoyIDEg',
'MjIwcHgiPtio2K3YqyDYqNin2YTZg9mI2K8g2KPZiCDYp9mE2LXZhtmBINij2Ygg2KfZhNmG2YjY',
'uSDYo9mIINin2YTZhdmI2YLYuTxpbnB1dCBpZD0idHEiIHZhbHVlPSIke2VzYyh1aS50cSl9Ij48',
'L2xhYmVsPjxsYWJlbCBjbGFzcz0iYnRuIHByaSIgc3R5bGU9ImZsZXg6MCAwIGF1dG87Zm9udC1z',
'aXplOjE0cHg7Y29sb3I6dmFyKC0tYWNjZmcpIj7wn5O3INi12YjZkdixIFFSPGlucHV0IGlkPSJz',
'aG90IiB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGNhcHR1cmU9ImVudmlyb25tZW50IiBo',
'aWRkZW4+PC9sYWJlbD48L2Rpdj4KPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRv',
'bToxMHB4Ij48YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idGNpbXAiPtin2LPYqtmK',
'2LHYp9ivINmC2KfYptmF2Kk8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJ0',
'Y25ldyI+KyDYt9mC2YUgLyDZgti32LnYqTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0',
'YS1hY3Q9InRjY3N2Ij7Yqti12K/ZitixIENTVjwvYnV0dG9uPiR7d2luZG93LmNsYXVkZT8nJzon',
'PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGNscHJpbnQiPti32KjYp9i52Kkg2YXZhNi1',
'2YLYp9iqIFFSPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGNjcHJpbnQi',
'Pti32KjYp9i52Kkg2YjYsdmC2Kkg2KfZhNis2LHYrzwvYnV0dG9uPid9PGJ1dHRvbiBjbGFzcz0i',
'YnRuIiBkYXRhLWFjdD0idGNsd29yZCI+2YXZhNi12YLYp9iqIFFSIChXb3JkKTwvYnV0dG9uPjxi',
'dXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRjY3dvcmQiPtmI2LHZgtipINin2YTYrNix2K8g',
'KFdvcmQpPC9idXR0b24+PC9kaXY+PGRpdiBpZD0ibGlzdCI+JHt0Y1RhYmxlKCl9PC9kaXY+PC9k',
'aXY+YDsKY29uc3QgdGNEYXRhbGlzdD0oKT0+YDxkYXRhbGlzdCBpZD0idGNvZGVzIj4ke2V4dHJh',
'LnRjYXQubWFwKHU9PmA8b3B0aW9uIHZhbHVlPSIke2VzYyh1Lm5vKX0iPiR7ZXNjKHUuaXRlbSsn',
'ICcrdS5tb2RlbCl9PC9vcHRpb24+YCkuam9pbignJyl9PC9kYXRhbGlzdD5gOwpmdW5jdGlvbiB0',
'Y1ZpZXcoaWQpewogIGNvbnN0IHU9ZXh0cmEudGNhdC5maW5kKHg9PnguaWQ9PT1pZCk7aWYoIXUp',
'cmV0dXJuO2NvbnN0IG89dGNPdXQodSk7CiAgJCgnI2RsZycpLmNsYXNzTmFtZT0nJzsKICAkKCcj',
'ZGxnJykuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRlbnQ6',
'c3BhY2UtYmV0d2VlbiI+PGgyIGRpcj0ibHRyIj4ke2VzYyh1Lm5vKX08L2gyPjxidXR0b24gY2xh',
'c3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7Ypdi62YTYp9mCPC9idXR0b24+PC9kaXY+PGRpdiBz',
'dHlsZT0idGV4dC1hbGlnbjpjZW50ZXIiIGlkPSJ0Y1FyIj48L2Rpdj4KPHA+PGI+PGJkaT4ke2Vz',
'Yyh1Lml0ZW0pfTwvYmRpPjwvYj48YnI+PGJkaT4ke2VzYyh1Lm1vZGVsKX08L2JkaT48L3A+PHVs',
'IGNsYXNzPSJsaXN0Ij48bGk+PHNwYW4+2LnYr9ivINin2YTZgti32Lkg2YHZiiDYp9mE2LfZgtmF',
'PC9zcGFuPjxiPiR7ZXNjKHUucGllY2VzKX08L2I+PC9saT48bGk+PHNwYW4+2LnYr9ivINin2YTY',
'o9i32YLZhSDYp9mE2YXYqti32KfYqNmC2Kk8L3NwYW4+PGI+JHtlc2ModS5xdHkpfTwvYj48L2xp',
'PjxsaT48c3Bhbj7Yp9mE2YXZiNmC2Lk8L3NwYW4+PGI+PGJkaT4ke2VzYyh1LmxvY3x8J+KAlCcp',
'fTwvYmRpPjwvYj48L2xpPjxsaT48c3Bhbj7Yp9mE2K3Yp9mE2Kk8L3NwYW4+PGI+JHtlc2ModS5j',
'b25kKX08L2I+PC9saT48bGk+PHNwYW4+2KfZhNiq2YjZgdixPC9zcGFuPjxiPiR7bz8n2YXYuSAn',
'K2VzYyhvLndobykrJyDZhdmG2LAgJytlc2Moby5kYXRlKTon2YXYqtin2K0nfTwvYj48L2xpPjwv',
'dWw+CiR7dS5jb250ZW50cz9gPHA+PGI+2YXYrdiq2YjZitin2Kog2KfZhNi32YLZhTo8L2I+PGJy',
'PjxiZGkgc3R5bGU9IndoaXRlLXNwYWNlOnByZS13cmFwIj4ke2VzYyh1LmNvbnRlbnRzKX08L2Jk',
'aT48L3A+YDonJ30ke3Uubm90ZXM/YDxwIGNsYXNzPSJtdXQiPjxiZGk+JHtlc2ModS5ub3Rlcyl9',
'PC9iZGk+PC9wPmA6Jyd9CjxkaXYgY2xhc3M9InJvdyI+JHtvPycnOmA8YnV0dG9uIGNsYXNzPSJi',
'dG4gcHJpIiBkYXRhLXRjcGFzcz0iJHtlc2MoaWQpfSI+2KrYs9mE2YrZhSDYudmH2K/YqTwvYnV0',
'dG9uPmB9PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXRjZWRpdD0iJHtlc2MoaWQpfSI+2KrYudiv',
'2YrZhDwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS10Y3BuZz0iJHtlc2MoaWQpfSI+',
'2K3Zgdi4INi12YjYsdipIFFSPC9idXR0b24+JHt3aW5kb3cuY2xhdWRlPycnOmA8YnV0dG9uIGNs',
'YXNzPSJidG4iIGRhdGEtdGNwcm49IiR7ZXNjKGlkKX0iPti32KjYp9i52Kkg2KfZhNmF2YTYtdmC',
'PC9idXR0b24+YH08YnV0dG9uIGNsYXNzPSJidG4gYmFkIiBkYXRhLXRjZGVsPSIke2VzYyhpZCl9',
'Ij7Yrdiw2YE8L2J1dHRvbj48L2Rpdj5gOwogICQoJyN0Y1FyJykuYXBwZW5kKHFyQ2FudmFzKHRj',
'UGF5KHUpLDIyMCkpOwogIGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFsKCk7',
'Cn0KZnVuY3Rpb24gdGNFZGl0KGlkKXsKICBjb25zdCB1PWlkP2V4dHJhLnRjYXQuZmluZCh4PT54',
'LmlkPT09aWQpOm51bGwsZD11fHx7aXRlbTonJyxtb2RlbDonJyxwaWVjZXM6MSxxdHk6MSxsb2M6',
'JycsY29uZDpDT05EU1swXSxjb250ZW50czonJyxub3RlczonJ307CiAgY29uc3QgY29uZHM9Q09O',
'RFMuaW5jbHVkZXMoZC5jb25kKT9DT05EUzpbZC5jb25kLC4uLkNPTkRTXTsKICAkKCcjZGxnJyku',
'Y2xhc3NOYW1lPScnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxoMj4ke3U/J9iq2LnYr9mK2YQg',
'Jytlc2ModS5ubyk6J9i32YLZhSAvINmC2LfYudipINis2K/Zitiv2KknfTwvaDI+PGZvcm0gaWQ9',
'InRjRm9ybSIgZGF0YS1pZD0iJHt1P2VzYyh1LmlkKTonJ30iIGNsYXNzPSJmb3JtIj4ke2ZpZWxk',
'KCdpdGVtJywn2KfZhNi12YbZgSAo2YXYq9in2YQ6INmF2YHYp9iq2YrYrSDYqNmE2K/ZiiknLGQu',
'aXRlbSwndGV4dCcsJ3JlcXVpcmVkIGxpc3Q9InRjaXRlbXMiIG1heGxlbmd0aD0iMTIwIicpfTxk',
'YXRhbGlzdCBpZD0idGNpdGVtcyI+JHtbLi4ubmV3IFNldChleHRyYS50Y2F0Lm1hcCh4PT54Lml0',
'ZW0pKV0ubWFwKHg9PmA8b3B0aW9uIHZhbHVlPSIke2VzYyh4KX0iPmApLmpvaW4oJycpfTwvZGF0',
'YWxpc3Q+JHtmaWVsZCgnbW9kZWwnLCfYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK2YQgLyDYsdmC',
'2YUg2KfZhNi32YLZhScsZC5tb2RlbCwndGV4dCcsJ21heGxlbmd0aD0iMTIwIicpfSR7ZmllbGQo',
'J3BpZWNlcycsJ9i52K/YryDYp9mE2YLYt9i5INmB2Yog2KfZhNi32YLZhScsZC5waWVjZXMsJ251',
'bWJlcicsJ21pbj0iMSIgcmVxdWlyZWQnKX0ke2ZpZWxkKCdxdHknLCfYudiv2K8g2KfZhNij2LfZ',
'gtmFINin2YTZhdiq2LfYp9io2YLYqScsZC5xdHksJ251bWJlcicsJ21pbj0iMSIgcmVxdWlyZWQn',
'KX0ke2ZpZWxkKCdsb2MnLCfYp9mE2YXZiNmC2LknLGQubG9jLCd0ZXh0JywnbWF4bGVuZ3RoPSIx',
'MjAiJyl9PGxhYmVsPtin2YTYrdin2YTYqTxzZWxlY3QgbmFtZT0iY29uZCI+JHtjb25kcy5tYXAo',
'Yz0+YDxvcHRpb24gJHtjPT09ZC5jb25kPydzZWxlY3RlZCc6Jyd9PiR7ZXNjKGMpfTwvb3B0aW9u',
'PmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsIHN0eWxlPSJncmlkLWNvbHVtbjox',
'Ly0xIj7Zhdit2KrZiNmK2KfYqiDYp9mE2LfZgtmFICjYp9mE2YXZgtin2LPYp9iqINij2Ygg2KfZ',
'hNio2YbZiNivKTx0ZXh0YXJlYSBuYW1lPSJjb250ZW50cyIgcm93cz0iMyIgbWF4bGVuZ3RoPSIx',
'NTAwIj4ke2VzYyhkLmNvbnRlbnRzKX08L3RleHRhcmVhPjwvbGFiZWw+JHtmaWVsZCgnbm90ZXMn',
'LCfZhdmE2KfYrdi42KfYqicsZC5ub3RlcywndGV4dCcsJ21heGxlbmd0aD0iMzAwIicpfTxkaXYg',
'Y2xhc3M9InJvdyIgc3R5bGU9ImdyaWQtY29sdW1uOjEvLTEiPjxidXR0b24gY2xhc3M9ImJ0biBw',
'cmkiPtit2YHYuDwvYnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRh',
'LWFjdD0iY2xvc2UiPtil2YTYutin2KE8L2J1dHRvbj48L2Rpdj48L2Zvcm0+YDsKICBpZighJCgn',
'I2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dNb2RhbCgpOwp9CmRvY3VtZW50LmFkZEV2ZW50TGlz',
'dGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZT0+e2NvbnN0IGY9ZS50YXJnZXQ7aWYoZi5pZCE9PSd0Y0Zv',
'cm0nKXJldHVybjtlLnByZXZlbnREZWZhdWx0KCk7Y29uc3QgYnRuPWYucXVlcnlTZWxlY3Rvcign',
'YnV0dG9uLnByaScpO2lmKGJ0bi5kaXNhYmxlZClyZXR1cm47CiAgY29uc3Qgdj1PYmplY3QuZnJv',
'bUVudHJpZXMobmV3IEZvcm1EYXRhKGYpKSxvbGQ9Zi5kYXRhc2V0LmlkP2V4dHJhLnRjYXQuZmlu',
'ZCh4PT54LmlkPT09Zi5kYXRhc2V0LmlkKTpudWxsOwogIGNvbnN0IGRvYz17bm86b2xkPy5ub3x8',
'dGNObygpLGl0ZW06di5pdGVtLnRyaW0oKSxtb2RlbDp2Lm1vZGVsLnRyaW0oKSxwaWVjZXM6TWF0',
'aC5tYXgoMSxudW0odi5waWVjZXMpfHwxKSxxdHk6TWF0aC5tYXgoMSxudW0odi5xdHkpfHwxKSxs',
'b2M6di5sb2MudHJpbSgpLGNvbmQ6di5jb25kLGNvbnRlbnRzOnYuY29udGVudHMudHJpbSgpLG5v',
'dGVzOnYubm90ZXMudHJpbSgpfTsKICBpZighZG9jLml0ZW0pcmV0dXJuIHRvYXN0KCfYp9mD2KrY',
'qNmKINin2LPZhSDYp9mE2LXZhtmBJyk7YnRuLmRpc2FibGVkPXRydWU7CiAgaWYoYXdhaXQgd3Jp',
'dGUoJ3RjYXQnLG9sZD8uaWR8fHVpZCgndGMnKSxkb2MpKXskKCcjZGxnJykuY2xvc2UoKTtyZW5k',
'ZXIoKTt0b2FzdCgn2KrZhSDYp9mE2K3Zgdi4ICcrZG9jLm5vKX1lbHNlIGJ0bi5kaXNhYmxlZD1m',
'YWxzZX0pOwovKiAtLS0tIGltcG9ydCAtLS0tICovCmNvbnN0IFRDSD17aXRlbTpbJ9in2YTYtdmG',
'2YEnLCfYp9mE2KPYr9in2KknLCfYp9mE2KfYs9mFJywn2KfZhNmI2LXZgScsJ9in2LPZhSDYp9mE',
'2LXZhtmBJywnaXRlbScsJ25hbWUnLCd0b29sJywnZGVzY3JpcHRpb24nXSxtb2RlbDpbJ9in2YTZ',
'htmI2LknLCfYp9mE2YXZiNiv2YrZhCcsJ9in2YTYt9mC2YUnLCfYp9mE2YbZiNi5IC8g2KfZhNmF',
'2YjYr9mK2YQnLCdtb2RlbCcsJ3R5cGUnLCdzZXQnXSxwaWVjZXM6WyfYudiv2K8g2KfZhNmC2LfY',
'uScsJ9in2YTZgti32LknLCfYudiv2K8g2KfZhNmF2YHYp9iq2YrYrScsJ3BpZWNlcycsJ3BhcnRz',
'J10scXR5Olsn2KfZhNi52K/YrycsJ9in2YTZg9mF2YrYqScsJ9i52K/YryDYp9mE2KPYt9mC2YUn',
'LCdxdHknLCdxdWFudGl0eScsJ2NvdW50J10sbG9jOlsn2KfZhNmF2YjZgti5Jywn2KfZhNmF2YPY',
'p9mGJywn2YXZg9in2YYg2KfZhNiq2K7YstmK2YYnLCdsb2MnLCdsb2NhdGlvbiddLGNvbmQ6WyfY',
'p9mE2K3Yp9mE2KknLCdjb25kJywnY29uZGl0aW9uJ10sY29udGVudHM6WyfYp9mE2YXYrdiq2YjZ',
'itin2KonLCfYp9mE2YXZgtin2LPYp9iqJywn2KfZhNiq2YHYp9i12YrZhCcsJ2NvbnRlbnRzJywn',
'c2l6ZXMnLCdkZXRhaWxzJ10sbm90ZXM6WyfZhdmE2KfYrdi42KfYqicsJ25vdGVzJywncmVtYXJr',
'cyddLG5vOlsn2KfZhNmD2YjYrycsJ9mD2YjYryDYp9mE2KPYr9in2KknLCdjb2RlJywnbm8nLCdp',
'ZCddfTsKY29uc3QgVENPUkQ9WydpdGVtJywnbW9kZWwnLCdwaWVjZXMnLCdxdHknLCdsb2MnLCdj',
'b25kJywnY29udGVudHMnLCdub3RlcyddOwpmdW5jdGlvbiBwYXJzZVJvd3ModGV4dCl7CiAgdGV4',
'dD1TdHJpbmcodGV4dCkucmVwbGFjZSgvXlx1RkVGRi8sJycpO2NvbnN0IGZpcnN0PXRleHQuc3Bs',
'aXQoL1xyP1xuLyw2KS5zb3J0KChhLGMpPT5jLnNwbGl0KCdcdCcpLmxlbmd0aC1hLnNwbGl0KCdc',
'dCcpLmxlbmd0aClbMF0sY250PWM9PmZpcnN0LnNwbGl0KGMpLmxlbmd0aC0xLGRlbD1jbnQoJ1x0',
'Jyk+PTE/J1x0JzpjbnQoJzsnKT5jbnQoJywnKT8nOyc6JywnOwogIGNvbnN0IHJvd3M9W107bGV0',
'IHI9W10sZj0nJyxxPWZhbHNlOwogIGZvcihsZXQgaT0wO2k8dGV4dC5sZW5ndGg7aSsrKXtjb25z',
'dCBjPXRleHRbaV07CiAgICBpZihxKXtpZihjPT09JyInKXtpZih0ZXh0W2krMV09PT0nIicpe2Yr',
'PSciJztpKyt9ZWxzZSBxPWZhbHNlfWVsc2UgZis9Y30KICAgIGVsc2UgaWYoYz09PSciJyYmZj09',
'PScnKXE9dHJ1ZTsKICAgIGVsc2UgaWYoYz09PWRlbCl7ci5wdXNoKGYpO2Y9Jyd9CiAgICBlbHNl',
'IGlmKGM9PT0nXG4nfHxjPT09J1xyJyl7aWYoYz09PSdccicmJnRleHRbaSsxXT09PSdcbicpaSsr',
'O3IucHVzaChmKTtmPScnO2lmKHIuc29tZSh4PT54LnRyaW0oKSkpcm93cy5wdXNoKHIpO3I9W119',
'CiAgICBlbHNlIGYrPWN9CiAgci5wdXNoKGYpO2lmKHIuc29tZSh4PT54LnRyaW0oKSkpcm93cy5w',
'dXNoKHIpO3JldHVybiByb3dzfQpsZXQgdGNJbXA9bnVsbCx0Y1Jvd3M9bnVsbDsKZnVuY3Rpb24g',
'dGNCdWlsZCh0ZXh0LHNwbGl0KXsKICBjb25zdCByb3dzPXRjUm93cyYmdGV4dD09PXRjVHN2KHRj',
'Um93cyk/dGNSb3dzLm1hcChyPT5yLnNsaWNlKCkpOnBhcnNlUm93cyh0ZXh0KTtpZighcm93cy5s',
'ZW5ndGgpcmV0dXJue3VuaXRzOltdLHNraXBwZWQ6MCxkdXA6MH07CiAgY29uc3Qgbm9ybT1zPT5T',
'dHJpbmcocykudHJpbSgpLnRvTG93ZXJDYXNlKCkucmVwbGFjZSgvXHMrL2csJyAnKTsKICBjb25z',
'dCBoaT1yb3dzLnNsaWNlKDAsMTApLmZpbmRJbmRleChyPT5yLnNvbWUoYz0+VENILml0ZW0uc29t',
'ZShhPT5ub3JtKGEpPT09bm9ybShjKSkpKTtpZihoaT4wKXJvd3Muc3BsaWNlKDAsaGkpOwogIGNv',
'bnN0IGhlYWRzPXJvd3NbMF0ubWFwKG5vcm0pLGNvbD17fTsKICBmb3IoY29uc3QgayBvZiBPYmpl',
'Y3Qua2V5cyhUQ0gpKXtjb25zdCBpPWhlYWRzLmZpbmRJbmRleChoPT5UQ0hba10uc29tZShhPT5u',
'b3JtKGEpPT09aCkpO2lmKGk+PTApY29sW2tdPWl9CiAgbGV0IGRhdGE9cm93cy5zbGljZSgxKTtp',
'Zihjb2wuaXRlbT09PXVuZGVmaW5lZCl7VENPUkQuZm9yRWFjaCgoayxpKT0+Y29sW2tdPWkpO2Rh',
'dGE9cm93c30KICBjb25zdCBnPShyLGspPT5jb2xba109PT11bmRlZmluZWQ/Jyc6U3RyaW5nKHJb',
'Y29sW2tdXT8/JycpLnRyaW0oKTsKICBjb25zdCBoYXZlPW5ldyBTZXQoZXh0cmEudGNhdC5tYXAo',
'dT0+dS5uby50b0xvd2VyQ2FzZSgpKSksdXNlZD1uZXcgU2V0KGhhdmUpO2xldCBuPU1hdGgubWF4',
'KDAsLi4uZXh0cmEudGNhdC5tYXAodT0+cGFyc2VJbnQoU3RyaW5nKHUubm8pLnJlcGxhY2UoL1xE',
'L2csJycpKXx8MCkpOwogIGNvbnN0IG5leHRObz0oKT0+e2xldCBjO2Rve24rKztjPSdULScrU3Ry',
'aW5nKG4pLnBhZFN0YXJ0KDQsJzAnKX13aGlsZSh1c2VkLmhhcyhjLnRvTG93ZXJDYXNlKCkpKTt1',
'c2VkLmFkZChjLnRvTG93ZXJDYXNlKCkpO3JldHVybiBjfTsKICBjb25zdCB1bml0cz1bXTtsZXQg',
'c2tpcHBlZD0wLGR1cD0wOwogIGZvcihjb25zdCByIG9mIGRhdGEpe2NvbnN0IGl0ZW09ZyhyLCdp',
'dGVtJyk7aWYoIWl0ZW0pe3NraXBwZWQrKztjb250aW51ZX0KICAgIGNvbnN0IGJhc2U9e2l0ZW06',
'aXRlbS5zbGljZSgwLDEyMCksbW9kZWw6ZyhyLCdtb2RlbCcpLnNsaWNlKDAsMTIwKSxwaWVjZXM6',
'TWF0aC5tYXgoMSxudW0oZyhyLCdwaWVjZXMnKSl8fDEpLGxvYzpnKHIsJ2xvYycpLnNsaWNlKDAs',
'MTIwKSxjb25kOmcociwnY29uZCcpfHxDT05EU1swXSxjb250ZW50czpnKHIsJ2NvbnRlbnRzJyku',
'c2xpY2UoMCwxNTAwKSxub3RlczpnKHIsJ25vdGVzJykuc2xpY2UoMCwzMDApfTsKICAgIGNvbnN0',
'IHF0eT1NYXRoLm1heCgxLE1hdGgucm91bmQobnVtKGcociwncXR5JykpfHwxKSksZ2l2ZW49Zyhy',
'LCdubycpOwogICAgaWYoZ2l2ZW4mJmhhdmUuaGFzKGdpdmVuLnRvTG93ZXJDYXNlKCkpKXtkdXAr',
'Kztjb250aW51ZX0KICAgIGNvbnN0IGs9c3BsaXQmJnF0eT4xP3F0eToxOwogICAgZm9yKGxldCBp',
'PTA7aTxrO2krKyl7bGV0IG5vO2lmKGdpdmVuJiZpPT09MCYmIXVzZWQuaGFzKGdpdmVuLnRvTG93',
'ZXJDYXNlKCkpKXtubz1naXZlbjt1c2VkLmFkZChnaXZlbi50b0xvd2VyQ2FzZSgpKX1lbHNlIG5v',
'PW5leHRObygpO3VuaXRzLnB1c2goey4uLmJhc2UscXR5OnNwbGl0PzE6cXR5LG5vLGlkOnVpZCgn',
'dGMnKX0pfX0KICByZXR1cm57dW5pdHMsc2tpcHBlZCxkdXB9fQpmdW5jdGlvbiB0Y0ltcERsZygp',
'ewogICQoJyNkbGcnKS5jbGFzc05hbWU9J3dpZGUnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxk',
'aXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+',
'2KfYs9iq2YrYsdin2K8g2YLYp9im2YXYqSDYp9mE2LnYr9ipPC9oMj48YnV0dG9uIGNsYXNzPSJi',
'dG4iIGRhdGEtYWN0PSJjbG9zZSI+2KXYutmE2KfZgjwvYnV0dG9uPjwvZGl2Pgo8cCBjbGFzcz0i',
'bXV0Ij7Yo9iz2YfZhCDYt9ix2YrZgtipOiDYp9mB2KrYrdmKINmC2KfYptmF2KrZgyDZgdmKIEV4',
'Y2Vs2Iwg2K3Yr9mR2K/ZiiDYp9mE2KzYr9mI2YQg2YPZhNmHICjZhdi5INi12YEg2KfZhNi52YbY',
'p9mI2YrZhikg2YjYp9i52YXZhNmK2Ycg2YbYs9iu2Iwg2YjYp9mE2LXZgtmK2Ycg2YHZiiDYp9mE',
'2YXYsdio2Lkg2KrYrdiqLiDYo9mIINin2K7Yqtin2LHZiiDZhdmE2YEgQ1NWLiDYp9mE2KPYudmF',
'2K/YqSDYp9mE2YXYudix2YjZgdipOiA8Yj7Yp9mE2LXZhtmB2Iwg2KfZhNmG2YjYuSAvINin2YTZ',
'hdmI2K/ZitmE2Iwg2LnYr9ivINin2YTZgti32LnYjCDYp9mE2LnYr9iv2Iwg2KfZhNmF2YjZgti5',
'2Iwg2KfZhNit2KfZhNip2Iwg2KfZhNmF2K3YqtmI2YrYp9iq2Iwg2YXZhNin2K3YuNin2Ko8L2I+',
'2Iwg2YjYp9mE2YPZiNivINin2K7YqtmK2KfYsdmKLiDZg9mEINi12YEgPSDYt9mC2YUg2KPZiCDZ',
'iNit2K/YqSDZiNin2K3Yr9ipINio2YPZiNivIFFSINmI2KfYrdivLiDYo9i32YLZhSDYqNmG2YHY',
'syDYp9mE2LXZhtmBINmI2YbZiNi5INmF2K7YqtmE2YEg2KrYqtmD2KrYqCDZgdmKINi12YHZiNmB',
'INmF2YbZgdi12YTYqSDZiNiq2KrYrNmF2Lkg2KrYrdiqINmG2YHYsyDYp9mE2LXZhtmBLjwvcD4K',
'PGRpdiBjbGFzcz0icm93Ij48c3BhbiBpZD0idGNTaGVldEJveCI+PC9zcGFuPjxsYWJlbCBjbGFz',
'cz0iYnRuIiBzdHlsZT0iZmxleDowIDAgYXV0byI+2KfYrtiq2YrYp9ixINmF2YTZgSBFeGNlbCDY',
'o9mIIENTVjxpbnB1dCBpZD0idGNGaWxlIiB0eXBlPSJmaWxlIiBhY2NlcHQ9Ii54bHN4LC5jc3Ys',
'LnRzdiwudHh0LHRleHQvY3N2LHRleHQvcGxhaW4sYXBwbGljYXRpb24vdm5kLm9wZW54bWxmb3Jt',
'YXRzLW9mZmljZWRvY3VtZW50LnNwcmVhZHNoZWV0bWwuc2hlZXQiIGhpZGRlbj48L2xhYmVsPjxi',
'dXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRjdG1wbCI+2KrYrdmF2YrZhCDZhtmF2YjYsNis',
'INis2KfZh9iyPC9idXR0b24+PC9kaXY+CjxsYWJlbCBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPtij',
'2Ygg2KfZhNi12YLZiiDYp9mE2YLYp9im2YXYqSDZh9mG2Kc8dGV4dGFyZWEgaWQ9InRjVGV4dCIg',
'cm93cz0iNyIgcGxhY2Vob2xkZXI9Itin2YTYtdmG2YFcdNin2YTZhtmI2LkgLyDYp9mE2YXZiNiv',
'2YrZhFx02LnYr9ivINin2YTZgti32LlcdNin2YTYudiv2K9cdNin2YTZhdmI2YLYuSI+PC90ZXh0',
'YXJlYT48L2xhYmVsPgo8bGFiZWwgY2xhc3M9ImNoayIgc3R5bGU9ImRpc3BsYXk6ZmxleDtnYXA6',
'OHB4O2FsaWduLWl0ZW1zOmNlbnRlcjttYXJnaW46OHB4IDA7Zm9udC13ZWlnaHQ6NjAwIj48aW5w',
'dXQgdHlwZT0iY2hlY2tib3giIGlkPSJ0Y1NwbGl0IiBzdHlsZT0id2lkdGg6YXV0byI+INmE2Ygg',
'2KfZhNi52K/YryDYo9mD2KrYsSDZhdmGIDHYjCDYp9i52YXZhNmKINmE2YPZhCDZiNin2K3Yr9ip',
'INmD2YjYryBRUiDZhdiz2KrZgtmEPC9sYWJlbD4KPGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIGNs',
'YXNzPSJidG4gcHJpIiBkYXRhLWFjdD0idGNwYXJzZSI+2YXYudin2YrZhtipPC9idXR0b24+PC9k',
'aXY+PGRpdiBpZD0idGNQcmV2IiBzdHlsZT0ibWFyZ2luLXRvcDoxMHB4Ij48L2Rpdj5gOwogIHRj',
'SW1wPW51bGw7aWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsKfQpmdW5j',
'dGlvbiB0Y1ByZXZpZXcoKXsKICBjb25zdCB0ZXh0PSQoJyN0Y1RleHQnKS52YWx1ZTtpZighdGV4',
'dC50cmltKCkpcmV0dXJuIHRvYXN0KCfYp9mE2LXZgtmKINin2YTZgtin2KbZhdipINij2Ygg2KfY',
'rtiq2KfYsdmKINmF2YTZgScpOwogIGNvbnN0IHI9dGNCdWlsZCh0ZXh0LCQoJyN0Y1NwbGl0Jyku',
'Y2hlY2tlZCk7dGNJbXA9ci51bml0czsKICAkKCcjdGNQcmV2JykuaW5uZXJIVE1MPXIudW5pdHMu',
'bGVuZ3RoP2A8ZGl2IGNsYXNzPSJyb3ciPjxzcGFuIGNsYXNzPSJwaWxsIG9rIj4ke3IudW5pdHMu',
'bGVuZ3RofSDZiNit2K/YqSDYrNiv2YrYr9ipINmH2KrYqti22KfZgTwvc3Bhbj48c3BhbiBjbGFz',
'cz0icGlsbCI+JHtuZXcgU2V0KHIudW5pdHMubWFwKHU9PnUuaXRlbSkpLnNpemV9INi12YbZgTwv',
'c3Bhbj4ke3IuZHVwP2A8c3BhbiBjbGFzcz0icGlsbCB3YXJuIj4ke3IuZHVwfSDZhdmI2KzZiNiv',
'INmC2KjZhCDZg9iv2YcgKNin2KrYrti32YkpPC9zcGFuPmA6Jyd9JHtyLnNraXBwZWQ/YDxzcGFu',
'IGNsYXNzPSJwaWxsIHdhcm4iPiR7ci5za2lwcGVkfSDYtdmBINio2K/ZiNmGINin2LPZhSAo2KfY',
'qtiu2LfZiSk8L3NwYW4+YDonJ308L2Rpdj4ke3RhYmxlKFsn2KfZhNmD2YjYrycsJ9in2YTYtdmG',
'2YEnLCfYp9mE2YbZiNi5Jywn2KfZhNmC2LfYuScsJ9in2YTYudiv2K8nLCfYp9mE2YXZiNmC2Lkn',
'XSxyLnVuaXRzLnNsaWNlKDAsOCkubWFwKHU9PmA8dHI+PHRkIGRpcj0ibHRyIj4ke2VzYyh1Lm5v',
'KX08L3RkPjx0ZD48YmRpPiR7ZXNjKHUuaXRlbSl9PC9iZGk+PC90ZD48dGQ+PGJkaT4ke2VzYyh1',
'Lm1vZGVsKX08L2JkaT48L3RkPjx0ZD4ke3UucGllY2VzfTwvdGQ+PHRkPiR7dS5xdHl9PC90ZD48',
'dGQ+PGJkaT4ke2VzYyh1LmxvYyl9PC9iZGk+PC90ZD48L3RyPmApLmpvaW4oJycpKX0ke3IudW5p',
'dHMubGVuZ3RoPjg/YDxwIGNsYXNzPSJtdXQiPuKAptmIJHtyLnVuaXRzLmxlbmd0aC04fSDZg9mF',
'2KfZhjwvcD5gOicnfTxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJ0Y2dvIj7Yp9iz',
'2KrZitix2KfYryAke3IudW5pdHMubGVuZ3RofSDZiNit2K/YqTwvYnV0dG9uPmA6JzxwIHN0eWxl',
'PSJjb2xvcjp2YXIoLS1iYWQpO2ZvbnQtd2VpZ2h0OjcwMCI+2YXZgdmK2LQg2LXZgdmI2YEg2LXY',
'p9mE2K3YqSDZhNmE2KfYs9iq2YrYsdin2K8uINin2KrYo9mD2K/ZiiDYpdmGINmB2YrZhyDYudmF',
'2YjYryAi2KfZhNi12YbZgSIuPC9wPic7Cn0KYXN5bmMgZnVuY3Rpb24gd3JpdGVCdWxrKGNvbCxk',
'b2NzKXsKICBpZih3aW5kb3cuQkJVJiYhQkJVLmNhbignd3JpdGUnKSl7dG9hc3QoJ9i12YTYp9it',
'2YrYqtmDINmE2Kcg2KrYs9mF2K0g2KjYp9mE2KrYudiv2YrZhCcpO3JldHVybiBmYWxzZX0KICBp',
'ZihHUylyZXR1cm4gc2hlZXRPcCgnc2F2ZVRjYXQnLFtkb2NzXSk7CiAgaWYoIW9ubGluZSl7Zm9y',
'KGNvbnN0IGQgb2YgZG9jcylleHRyYVtjb2xdLnB1c2goZCk7Y29uc3Qgb2s9cGVyc2lzdCgpO2Nv',
'bXB1dGUoKTtyZXR1cm4gb2t9CiAgdHJ5e2ZvcihsZXQgaT0wO2k8ZG9jcy5sZW5ndGg7aSs9MTUp',
'YXdhaXQgUHJvbWlzZS5hbGwoZG9jcy5zbGljZShpLGkrMTUpLm1hcChkPT57Y29uc3QgYz17Li4u',
'ZH07ZGVsZXRlIGMuaWQ7cmV0dXJuIGRiLmRvYyhjb2wrJy8nK2QuaWQpLnNldChjKX0pKTtmb3Io',
'Y29uc3QgZCBvZiBkb2NzKWV4dHJhW2NvbF0ucHVzaChkKTtjb21wdXRlKCk7cmV0dXJuIHRydWV9',
'CiAgY2F0Y2goZSl7dG9hc3QoJ9in2YTYp9iz2KrZitix2KfYryDYqtmI2YLZgSDZgdmKINin2YTZ',
'hti1LiDYsdin2KzYudmKINin2YTZgtin2KbZhdipINmI2KPYudmK2K/ZiiDYp9iz2KrZitix2KfY',
'ryDYp9mE2KjYp9mC2YonKTtyZXR1cm4gZmFsc2V9fQovKiAtLS0tIHhsc3ggcmVhZGVyIChubyBs',
'aWJyYXJpZXMpOiB6aXAgKyBzaGFyZWRTdHJpbmdzICsgc2hlZXQgeG1sIC0tLS0gKi8KYXN5bmMg',
'ZnVuY3Rpb24gdW56aXAoYnVmKXsKICBjb25zdCB1OD1uZXcgVWludDhBcnJheShidWYpLGR2PW5l',
'dyBEYXRhVmlldyhidWYpO2xldCBlPXU4Lmxlbmd0aC0yMjt3aGlsZShlPj0wJiZkdi5nZXRVaW50',
'MzIoZSx0cnVlKSE9PTB4MDYwNTRiNTApZS0tO2lmKGU8MCl0aHJvdyBuZXcgRXJyb3IoJ3ppcCcp',
'OwogIGNvbnN0IG49ZHYuZ2V0VWludDE2KGUrMTAsdHJ1ZSk7bGV0IHA9ZHYuZ2V0VWludDMyKGUr',
'MTYsdHJ1ZSk7Y29uc3Qgb3V0PXt9OwogIGZvcihsZXQgaT0wO2k8bjtpKyspe2lmKGR2LmdldFVp',
'bnQzMihwLHRydWUpIT09MHgwMjAxNGI1MClicmVhaztjb25zdCBtZXRob2Q9ZHYuZ2V0VWludDE2',
'KHArMTAsdHJ1ZSksY3N6PWR2LmdldFVpbnQzMihwKzIwLHRydWUpLG5sPWR2LmdldFVpbnQxNihw',
'KzI4LHRydWUpLHhsPWR2LmdldFVpbnQxNihwKzMwLHRydWUpLGNsPWR2LmdldFVpbnQxNihwKzMy',
'LHRydWUpLG9mZj1kdi5nZXRVaW50MzIocCs0Mix0cnVlKSxuYW1lPW5ldyBUZXh0RGVjb2Rlcigp',
'LmRlY29kZSh1OC5zdWJhcnJheShwKzQ2LHArNDYrbmwpKTtwKz00NitubCt4bCtjbDsKICAgIGlm',
'KCEvXnhsXC8od29ya2Jvb2tcLnhtbHxfcmVsc1wvd29ya2Jvb2tcLnhtbFwucmVsc3xzaGFyZWRT',
'dHJpbmdzXC54bWx8d29ya3NoZWV0c1wvW14vXStcLnhtbCkkLy50ZXN0KG5hbWUpKWNvbnRpbnVl',
'OwogICAgY29uc3QgZHM9b2ZmKzMwK2R2LmdldFVpbnQxNihvZmYrMjYsdHJ1ZSkrZHYuZ2V0VWlu',
'dDE2KG9mZisyOCx0cnVlKSxyYXc9dTguc3ViYXJyYXkoZHMsZHMrY3N6KTsKICAgIG91dFtuYW1l',
'XT1tZXRob2Q9PT0wP25ldyBUZXh0RGVjb2RlcigpLmRlY29kZShyYXcpOmF3YWl0IG5ldyBSZXNw',
'b25zZShuZXcgQmxvYihbcmF3XSkuc3RyZWFtKCkucGlwZVRocm91Z2gobmV3IERlY29tcHJlc3Np',
'b25TdHJlYW0oJ2RlZmxhdGUtcmF3JykpKS50ZXh0KCl9CiAgcmV0dXJuIG91dH0KZnVuY3Rpb24g',
'eGxzeFNoZWV0cyhmaWxlcyl7CiAgY29uc3QgWD1zPT5uZXcgRE9NUGFyc2VyKCkucGFyc2VGcm9t',
'U3RyaW5nKHMsJ2FwcGxpY2F0aW9uL3htbCcpLHNzPVtdOwogIGlmKGZpbGVzWyd4bC9zaGFyZWRT',
'dHJpbmdzLnhtbCddKWZvcihjb25zdCBzaSBvZiBYKGZpbGVzWyd4bC9zaGFyZWRTdHJpbmdzLnht',
'bCddKS5nZXRFbGVtZW50c0J5VGFnTmFtZSgnc2knKSlzcy5wdXNoKFsuLi5zaS5nZXRFbGVtZW50',
'c0J5VGFnTmFtZSgndCcpXS5tYXAodD0+dC50ZXh0Q29udGVudCkuam9pbignJykpOwogIGNvbnN0',
'IHJlbD17fTtmb3IoY29uc3QgciBvZiBYKGZpbGVzWyd4bC9fcmVscy93b3JrYm9vay54bWwucmVs',
'cyddfHwnPHgvPicpLmdldEVsZW1lbnRzQnlUYWdOYW1lKCdSZWxhdGlvbnNoaXAnKSlyZWxbci5n',
'ZXRBdHRyaWJ1dGUoJ0lkJyldPXIuZ2V0QXR0cmlidXRlKCdUYXJnZXQnKTsKICBjb25zdCBjb2w9',
'cz0+e2xldCBuPTA7Zm9yKGNvbnN0IGNoIG9mIHMucmVwbGFjZSgvXGQvZywnJykpbj1uKjI2K2No',
'LmNoYXJDb2RlQXQoMCktNjQ7cmV0dXJuIG4tMX07CiAgY29uc3QgcmVzPVtdOwogIGZvcihjb25z',
'dCBzIG9mIFgoZmlsZXNbJ3hsL3dvcmtib29rLnhtbCddfHwnPHgvPicpLmdldEVsZW1lbnRzQnlU',
'YWdOYW1lKCdzaGVldCcpKXsKICAgIGNvbnN0IHJpZD1zLmdldEF0dHJpYnV0ZSgncjppZCcpfHxz',
'LmdldEF0dHJpYnV0ZU5TKCdodHRwOi8vc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNl',
'RG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNoaXBzJywnaWQnKSx0PShyZWxbcmlkXXx8JycpLnJlcGxh',
'Y2UoL15cLz8oeGxcLyk/LywnJykseG1sPWZpbGVzWyd4bC8nK3RdO2lmKCF4bWwpY29udGludWU7',
'CiAgICBjb25zdCByb3dzPVtdO2Zvcihjb25zdCByb3cgb2YgWCh4bWwpLmdldEVsZW1lbnRzQnlU',
'YWdOYW1lKCdyb3cnKSl7Y29uc3Qgcj1bXTtmb3IoY29uc3QgYyBvZiByb3cuZ2V0RWxlbWVudHNC',
'eVRhZ05hbWUoJ2MnKSl7Y29uc3QgdHk9Yy5nZXRBdHRyaWJ1dGUoJ3QnKSx2PWMuZ2V0RWxlbWVu',
'dHNCeVRhZ05hbWUoJ3YnKVswXT8udGV4dENvbnRlbnQ/PycnO2xldCB2YWw9dHk9PT0ncyc/c3Nb',
'K3ZdPz8nJzp0eT09PSdpbmxpbmVTdHInP1suLi5jLmdldEVsZW1lbnRzQnlUYWdOYW1lKCd0Jyld',
'Lm1hcCh4PT54LnRleHRDb250ZW50KS5qb2luKCcnKTp2O3JbY29sKGMuZ2V0QXR0cmlidXRlKCdy',
'Jyl8fCdBMScpXT12YWx9CiAgICAgIGZvcihsZXQgaT0wO2k8ci5sZW5ndGg7aSsrKWlmKHJbaV09',
'PT11bmRlZmluZWQpcltpXT0nJztpZihyLnNvbWUoeD0+U3RyaW5nKHgpLnRyaW0oKSkpcm93cy5w',
'dXNoKHIpfQogICAgcmVzLnB1c2goe25hbWU6cy5nZXRBdHRyaWJ1dGUoJ25hbWUnKSxyb3dzfSl9',
'CiAgcmV0dXJuIHJlcy5maWx0ZXIocz0+cy5yb3dzLmxlbmd0aCl9CmNvbnN0IHRjVHN2PXJvd3M9',
'PnJvd3MubWFwKHI9PnIubWFwKGM9PlN0cmluZyhjPz8nJykucmVwbGFjZSgvW1x0XHJcbl0rL2cs',
'JyAnKSkuam9pbignXHQnKSkuam9pbignXG4nKTsKbGV0IHRjU2hlZXRzPW51bGw7Ci8qINi02YrY',
'qiDYrNix2K8g2KjYqtmG2LPZitmCICJJRCZDb2xvciAvIEl0ZW0gLyBNb2RlbCAvIFF0eS5wZXIg',
'bW9kZWwiICjZg9mEINi12YbZgSDZhNmHINi12YHZiNmBINit2LPYqCDYp9mE2YXZiNiv2YrZhCkg',
'Ki8KZnVuY3Rpb24gdGNHcm91cGVkKHJvd3MsbmFtZSl7CiAgY29uc3Qgbj1jPT5TdHJpbmcoYz8/',
'JycpLnRyaW0oKS50b0xvd2VyQ2FzZSgpLnJlcGxhY2UoL1xzKy9nLCcgJyk7CiAgY29uc3QgaD1y',
'b3dzLnNsaWNlKDAsMTIpLmZpbmRJbmRleChyPT5yLnNvbWUoYz0+bihjKT09PSdpZCZjb2xvcicp',
'JiZyLnNvbWUoYz0+bihjKT09PSdtb2RlbCcpKTtpZihoPDApcmV0dXJuIG51bGw7CiAgY29uc3Qg',
'SD1yb3dzW2hdLm1hcChuKSxpeD1rPT5ILmZpbmRJbmRleCh4PT5rLnNvbWUoYT0+eC5zdGFydHNX',
'aXRoKGEpKSk7CiAgY29uc3QgQz17aWQ6aXgoWydpZCZjb2xvciddKSxpdDppeChbJ2l0ZW0vZGVz',
'Y3JpcHRpb24nXSksbW9kZWw6aXgoWydtb2RlbCddKSxxOml4KFsncXR5LnBlciBtb2RlbCcsJ3F0',
'eSBwZXIgbW9kZWwnXSksZ29vZDppeChbJ2dvb2QnXSksZGFtOml4KFsnZGFtYWdlZCddKSxtaXM6',
'aXgoWydtaXNzaW5nJ10pLHdoOml4KFsnd2FyZWhvdXNlIHN0b2NrJ10pLGZpbjppeChbJ2ZpbmFs',
'IHN0b2NrJ10pLG50Oml4KFsnbm90ZXMnXSl9OwogIGlmKEMuaXQ8MHx8Qy5xPDApcmV0dXJuIG51',
'bGw7CiAgY29uc3QgbG9jPVN0cmluZyhuYW1lfHwnJykudHJpbSgpLnNwbGl0KC9ccysvKVswXSxv',
'dXQ9W1sn2KfZhNi12YbZgScsJ9in2YTZhtmI2LkgLyDYp9mE2YXZiNiv2YrZhCcsJ9i52K/YryDY',
'p9mE2YLYt9i5Jywn2KfZhNi52K/YrycsJ9in2YTZhdmI2YLYuScsJ9in2YTYrdin2YTYqScsJ9in',
'2YTZhdit2KrZiNmK2KfYqicsJ9mF2YTYp9it2LjYp9iqJ11dOwogIGxldCBjdXI9bnVsbCx6ZXJv',
'PTA7Y29uc3QgZz0ocixrKT0+azwwPycnOlN0cmluZyhyW2tdPz8nJykudHJpbSgpOwogIGZvcihj',
'b25zdCByIG9mIHJvd3Muc2xpY2UoaCsxKSl7CiAgICBjb25zdCBpZD1nKHIsQy5pZCk7aWYoaWQp',
'Y3VyPXtpZCxlbjpnKHIsQy5pdCksYXI6U3RyaW5nKHJbQy5pdCsxXT8/JycpLnRyaW0oKX07CiAg',
'ICBjb25zdCBxPXBhcnNlRmxvYXQoZyhyLEMucSkpLG1vZGVsPWcocixDLm1vZGVsKTsKICAgIGlm',
'KCFjdXJ8fCghaWQmJiFtb2RlbCYmIShxPj0wKSkpY29udGludWU7CiAgICBpZighKHE+MCkpe2lm',
'KGlkfHxtb2RlbCl6ZXJvKys7Y29udGludWV9CiAgICBjb25zdCBudD1bXTtmb3IoY29uc3Rbayxs',
'XW9mW1snZ29vZCcsJ9iz2YTZitmFJ10sWydkYW0nLCfYqtin2YTZgSddLFsnbWlzJywn2YXZgdmC',
'2YjYryddXSl7Y29uc3Qgdj1nKHIsQ1trXSk7aWYodiYmcGFyc2VGbG9hdCh2KT4wKW50LnB1c2go',
'bCsnICcrdil9CiAgICBjb25zdCB4PWcocixDLm50KTtpZih4KW50LnB1c2goeC5yZXBsYWNlKC9c',
'cypcblxzKi9nLCcgLyAnKSk7CiAgICBvdXQucHVzaChbKGN1ci5lbnx8Y3VyLmFyKT9jdXIuZW4r',
'KGN1ci5hcj8oY3VyLmVuPycgLSAnOicnKStjdXIuYXI6JycpOico2KjYr9mI2YYg2KfYs9mFINmB',
'2Yog2KfZhNmF2YTZgSkgJytjdXIuaWQsbW9kZWw9PT0nTi9BJz8nJzptb2RlbCwnMScsU3RyaW5n',
'KHEpLGxvYywnJywn2YPZiNivINin2YTYrNix2K8gJytjdXIuaWQsbnQuam9pbignIMK3ICcpXSl9',
'CiAgb3V0Lnplcm89emVybztyZXR1cm4gb3V0fQpmdW5jdGlvbiB0Y1BpY2tTaGVldChpKXt0Y1Jv',
'd3M9dGNTaGVldHNbaV0ucm93cztjb25zdCBncj10Y0dyb3VwZWQodGNSb3dzLHRjU2hlZXRzW2ld',
'Lm5hbWUpO2lmKGdyKXt0Y1Jvd3M9Z3I7dG9hc3QoJ9iq2YbYs9mK2YIg2KzYsdivINmF2YHZh9mI',
'2YU6ICcrKGdyLmxlbmd0aC0xKSsnINio2YbYrycrKGdyLnplcm8/J9iMINmI2KrYrti32ZHZitiq',
'ICcrZ3IuemVybysnINio2YbYryDYsdi12YrYr9mHINi12YHYsSc6JycpKX0kKCcjdGNUZXh0Jyku',
'dmFsdWU9dGNUc3YodGNSb3dzKTt0Y1ByZXZpZXcoKX0KYXN5bmMgZnVuY3Rpb24gdGNGaWxlKGZp',
'bGUpewogIHRjU2hlZXRzPW51bGw7dGNSb3dzPW51bGw7JCgnI3RjU2hlZXRCb3gnKS5pbm5lckhU',
'TUw9Jyc7CiAgY29uc3QgYnVmPWF3YWl0IGZpbGUuYXJyYXlCdWZmZXIoKTsKICBpZigvXC54bHN4',
'JC9pLnRlc3QoZmlsZS5uYW1lKXx8bmV3IFVpbnQ4QXJyYXkoYnVmLnNsaWNlKDAsMikpLmpvaW4o',
'KT09PSc4MCw3NScpewogICAgdHJ5e3RjU2hlZXRzPXhsc3hTaGVldHMoYXdhaXQgdW56aXAoYnVm',
'KSl9Y2F0Y2goZSl7dG9hc3QoJ9iq2LnYsNixINmC2LHYp9ih2Kkg2YXZhNmBIEV4Y2VsLiDYp9mG',
'2LPYrtmKINin2YTYrNiv2YjZhCDZiNin2YTYtdmC2YrZh9iMINij2Ygg2KfYrdmB2LjZitmHIENT',
'VicpO3JldHVybn0KICAgIGlmKCF0Y1NoZWV0cy5sZW5ndGgpe3RvYXN0KCfYp9mE2YXZhNmBINmF',
'2YHZitmH2YjYtCDYqNmK2KfZhtin2KonKTtyZXR1cm59CiAgICBpZih0Y1NoZWV0cy5sZW5ndGg+',
'MSl7JCgnI3RjU2hlZXRCb3gnKS5pbm5lckhUTUw9YDxzZWxlY3QgaWQ9InRjU2hlZXRTZWwiIHN0',
'eWxlPSJ3aWR0aDphdXRvIj4ke3RjU2hlZXRzLm1hcCgocyxpKT0+YDxvcHRpb24gdmFsdWU9IiR7',
'aX0iPiR7ZXNjKHMubmFtZSl9ICgke3Mucm93cy5sZW5ndGh9INi12YEpPC9vcHRpb24+YCkuam9p',
'bignJyl9PC9zZWxlY3Q+YDtjb25zdCBiZXN0PXRjU2hlZXRzLmZpbmRJbmRleChzPT5zLnJvd3Mu',
'c2xpY2UoMCwxMikuc29tZShyPT5yLnNvbWUoYz0+WydpZCZjb2xvcicsLi4uVENILml0ZW1dLmlu',
'Y2x1ZGVzKFN0cmluZyhjKS50cmltKCkudG9Mb3dlckNhc2UoKSkpKSk7aWYoYmVzdD49MCkkKCcj',
'dGNTaGVldFNlbCcpLnZhbHVlPWJlc3Q7dGNQaWNrU2hlZXQoKyQoJyN0Y1NoZWV0U2VsJykudmFs',
'dWUpfQogICAgZWxzZSB0Y1BpY2tTaGVldCgwKTtyZXR1cm59CiAgbGV0IHQ7dHJ5e3Q9bmV3IFRl',
'eHREZWNvZGVyKCd1dGYtOCcse2ZhdGFsOnRydWV9KS5kZWNvZGUoYnVmKX1jYXRjaChlKXt0PW5l',
'dyBUZXh0RGVjb2Rlcignd2luZG93cy0xMjU2JykuZGVjb2RlKGJ1Zil9CiAgJCgnI3RjVGV4dCcp',
'LnZhbHVlPXQ7dGNQcmV2aWV3KCl9Ci8qIC0tLS0gcmVwb3J0cyAtLS0tICovCmNvbnN0IHRjSnBn',
'PXU9PnFyQ2FudmFzKHRjUGF5KHUpLDIyMCkudG9EYXRhVVJMKCdpbWFnZS9qcGVnJywuOTIpOwpj',
'b25zdCB0Y0xpc3Q9KCk9PnRjVW5pdHMoKS5maWx0ZXIodT0+dGNNYXRjaCh1LHVpLnRxKSk7CmZ1',
'bmN0aW9uIHRjUmVwb3J0KGtpbmQsbGlzdCl7CiAgY29uc3QgTD1saXN0fHx0Y0xpc3QoKTsKICBp',
'ZihraW5kPT09J2xhYmVscycpcmV0dXJue3RpdGxlOifZhdmE2LXZgtin2KogUVIg2YTZhNi52K/Y',
'qScsc3ViOnRvZGF5KCkrJyDCtyAnK0wubGVuZ3RoKycg2YXZhNi12YInLHNlY3Rpb25zOlt7aDon',
'2YXZhNi12YLYp9iqJyxoZWFkczpbJ1FSJywn2KfZhNmD2YjYrycsJ9in2YTYtdmG2YEnLCfYp9mE',
'2LfZgtmFIC8g2KfZhNmG2YjYuScsJ9i52K/YryDYp9mE2YLYt9i5J10scm93czpMLm1hcCh1PT5b',
'e2ltZzp0Y0pwZyh1KX0sdS5ubyx1Lml0ZW0sdS5tb2RlbCx1LnBpZWNlc10pfV0sc2lnbjpbXX07',
'CiAgcmV0dXJue3RpdGxlOifYrNix2K8g2KfZhNi52K/YqScsc3ViOnRvZGF5KCkrJyDCtyAnK0wu',
'bGVuZ3RoKycg2YjYrdiv2KknLHNlY3Rpb25zOlt7aDon2YLYp9im2YXYqSDYp9mE2KzYsdivJyxo',
'ZWFkczpbJ9mFJywn2KfZhNmD2YjYrycsJ9in2YTYtdmG2YEnLCfYp9mE2LfZgtmFIC8g2KfZhNmG',
'2YjYuScsJ9in2YTZgti32LknLCfYp9mE2LnYr9ivJywn2KfZhNmF2YjZgti5Jywn2KfZhNiq2YjZ',
'gdixJywn2KfZhNi52K/YryDYp9mE2YHYudmE2YonLCfZhdmE2KfYrdi42KfYqiDYp9mE2KzYsdiv',
'J10scm93czpMLm1hcCgodSxpKT0+W2krMSx1Lm5vLHUuaXRlbSx1Lm1vZGVsLHUucGllY2VzLHUu',
'cXR5LHUubG9jLHRjT3V0KHUpPyfZhdi5ICcrdGNPdXQodSkud2hvOifZhdiq2KfYrScsJycsJydd',
'KX1dLHNpZ246WyfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfYp9mE2YXYsdin2KzYuSddfTsKfQpm',
'dW5jdGlvbiB0Y0ZvdW5kKHQpe2NvbnN0IG5vPVN0cmluZyh0KS50cmltKCkuc3BsaXQoJ3wnKS5w',
'b3AoKS50cmltKCkudG9Mb3dlckNhc2UoKSx1PWV4dHJhLnRjYXQuZmluZCh4PT5TdHJpbmcoeC5u',
'bykudG9Mb3dlckNhc2UoKT09PW5vKTtpZighdSl7dG9hc3QoJ9mE2Kcg2KrZiNis2K8g2LnYr9ip',
'INio2KfZhNmD2YjYryAnK25vLnNsaWNlKDAsMzApKTtyZXR1cm59c3RvcENhbSgpO25hdmlnYXRv',
'ci52aWJyYXRlPy4oODApO2lmKHZpZXchPT0ndGNhdCcpe3ZpZXc9J3RjYXQnO3JlbmRlcigpfXRj',
'Vmlldyh1LmlkKX0KCi8qIC0tLS0tLS0tLS0gbGFiZWxzICYgZXhwb3J0IC0tLS0tLS0tLS0gKi8K',
'ZnVuY3Rpb24gcXJDYW52YXModGV4dCxweCl7Y29uc3QgcT1xcmNvZGUoMCwnTScpO3EuYWRkRGF0',
'YSh0ZXh0KTtxLm1ha2UoKTtjb25zdCBuPXEuZ2V0TW9kdWxlQ291bnQoKSxtPW4rOCxzPU1hdGgu',
'bWF4KDEsTWF0aC5mbG9vcihweC9tKSksYz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMn',
'KTtjLndpZHRoPWMuaGVpZ2h0PW0qcztjb25zdCBnPWMuZ2V0Q29udGV4dCgnMmQnKTtnLmZpbGxT',
'dHlsZT0nI2ZmZic7Zy5maWxsUmVjdCgwLDAsYy53aWR0aCxjLmhlaWdodCk7Zy5maWxsU3R5bGU9',
'JyMwMDAnO2ZvcihsZXQgcj0wO3I8bjtyKyspZm9yKGxldCBrPTA7azxuO2srKylpZihxLmlzRGFy',
'ayhyLGspKWcuZmlsbFJlY3QoKGsrNCkqcywocis0KSpzLHMscyk7cmV0dXJuIGN9CmNvbnN0IHBh',
'eWxvYWQ9aT0+J0JFTkJBTnxJVEVNfCcraS5pZDsKY29uc3QgbGFiZWxMaXN0PSgpPT5JVEVNUy5m',
'aWx0ZXIoaT0+bWF0Y2goaSx1aS5scSkpOwpmdW5jdGlvbiBsYWJlbEdyaWQoKXtjb25zdCBMPWxh',
'YmVsTGlzdCgpLHBnPXBhZ2VyKEwubGVuZ3RoLDI0KTtyZXR1cm4gYDxkaXYgY2xhc3M9ImxhYmVs',
'cyI+JHtMLnNsaWNlKHVpLnBhZ2UqMjQsdWkucGFnZSoyNCsyNCkubWFwKGk9PmA8ZGl2IGNsYXNz',
'PSJxciIgZGF0YS1pZD0iJHtlc2MoaS5pZCl9Ij48ZGl2IGRpcj0ibHRyIj48Yj4ke2VzYyhpLmNv',
'ZGUpfTwvYj48L2Rpdj48ZGl2IGRpcj0ibHRyIiBzdHlsZT0iZm9udC1zaXplOjExcHgiPiR7ZXNj',
'KGkubmFtZSl9PC9kaXY+PGRpdiBkaXI9Imx0ciI+JHtlc2MoaS5pZCl9PC9kaXY+PC9kaXY+YCku',
'am9pbignJyl8fCfZhNinINiq2YjYrNivINij2LXZhtin2YEg2YXYt9in2KjZgtipJ308L2Rpdj4k',
'e3BnfWB9CmNvbnN0IGRyYXdRUj0oKT0+JCQoJy5xcicpLmZvckVhY2goZT0+ZS5wcmVwZW5kKHFy',
'Q2FudmFzKHBheWxvYWQoQllbZS5kYXRhc2V0LmlkXSksMjIwKSkpOwpWSUVXUy5sYWJlbHM9KCk9',
'PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9t',
'OjEycHgiPjxsYWJlbD7YqNit2Ksg2KjYp9mE2YPZiNivINij2Ygg2KfZhNmI2LXZgSDYo9mIINin',
'2YTZhdmI2YLYuTxpbnB1dCBpZD0ibHEiIHZhbHVlPSIke2VzYyh1aS5scSl9Ij48L2xhYmVsPjxi',
'dXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJzaGVldCI+2K3Zgdi4INmF2YTYtdmC2KfY',
'qiDYp9mE2LXZgdit2Kkg2YPYtdmI2LHYqTwvYnV0dG9uPjwvZGl2PjxwIGNsYXNzPSJtdXQiPtin',
'2YTZhdmE2LXZgtin2Kog2KjZhtmB2LMg2LXZiti62Kkg2KfZhNi02YrYqtiMINmB2KfZhNmF2YTY',
'tdmC2KfYqiDYp9mE2YXYt9io2YjYudipINmC2KjZhCDZg9iv2Ycg2KrYtNiq2LrZhC48L3A+PGRp',
'diBpZD0ibGlzdCI+JHtsYWJlbEdyaWQoKX08L2Rpdj48L2Rpdj5gOwpBRlRFUi5sYWJlbHM9ZHJh',
'd1FSOwphc3luYyBmdW5jdGlvbiBzYXZlKGZpbGVuYW1lLGRhdGEpewogIGlmKGRsKXt0cnl7YXdh',
'aXQgZGwuc2F2ZSh7ZmlsZW5hbWUsZGF0YX0pfWNhdGNoKGUpe2lmKGUuY29kZSE9PSdkZWNsaW5l',
'ZCcpdG9hc3QoJ9iq2LnYsNixINin2YTYrdmB2Lgg2YfZhtinJyl9cmV0dXJufQogIGlmKHdpbmRv',
'dy5jbGF1ZGUpe3RvYXN0KCfYp9mE2K3Zgdi4INi62YrYsSDZhdiq2KfYrSDZgdmKINmH2LDYpyDY',
'p9mE2LnYsdi2Jyk7cmV0dXJufQogIGNvbnN0IGE9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnYScp',
'O2EuaHJlZj1VUkwuY3JlYXRlT2JqZWN0VVJMKGRhdGEpO2EuZG93bmxvYWQ9ZmlsZW5hbWU7YS5j',
'bGljaygpOwp9CmZ1bmN0aW9uIHNoZWV0KCl7CiAgY29uc3QgTD1sYWJlbExpc3QoKS5zbGljZSh1',
'aS5wYWdlKjI0LHVpLnBhZ2UqMjQrMjQpO2lmKCFMLmxlbmd0aClyZXR1cm47CiAgY29uc3QgY29s',
'cz00LHc9MzAwLGg9MzYwLGM9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnY2FudmFzJyk7Yy53aWR0',
'aD1jb2xzKnc7Yy5oZWlnaHQ9TWF0aC5jZWlsKEwubGVuZ3RoL2NvbHMpKmg7Y29uc3QgZz1jLmdl',
'dENvbnRleHQoJzJkJyk7Zy5maWxsU3R5bGU9JyNmZmYnO2cuZmlsbFJlY3QoMCwwLGMud2lkdGgs',
'Yy5oZWlnaHQpO2cudGV4dEFsaWduPSdjZW50ZXInO2cuZGlyZWN0aW9uPSdsdHInOwogIEwuZm9y',
'RWFjaCgoaSxrKT0+e2NvbnN0IHg9ayVjb2xzKncseT1NYXRoLmZsb29yKGsvY29scykqaCxxPXFy',
'Q2FudmFzKHBheWxvYWQoaSksMjUwKTtnLmRyYXdJbWFnZShxLHgrKHctcS53aWR0aCkvMix5Kzgp',
'O2cuZmlsbFN0eWxlPScjMDAwJztnLmZvbnQ9J2JvbGQgMjJweCBzYW5zLXNlcmlmJztnLmZpbGxU',
'ZXh0KGkuY29kZSx4K3cvMix5KzI4NSx3LTE2KTtnLmZvbnQ9JzE3cHggc2Fucy1zZXJpZic7Zy5m',
'aWxsVGV4dChpLm5hbWUseCt3LzIseSszMTIsdy0xNik7Zy5maWxsVGV4dChpLmlkLHgrdy8yLHkr',
'MzM4KTtnLnN0cm9rZVN0eWxlPScjYmJiJztnLnN0cm9rZVJlY3QoeCs0LHkrNCx3LTgsaC04KX0p',
'OwogIGMudG9CbG9iKGI9PnNhdmUoJ3FyLWxhYmVscy0nKyh1aS5wYWdlKzEpKycucG5nJyxiKSk7',
'Cn0KZnVuY3Rpb24gY3N2KG5hbWUscm93cyl7Y29uc3QgcT12PT57bGV0IHM9U3RyaW5nKHY/Pycn',
'KTtpZih0eXBlb2YgdiE9PSdudW1iZXInJiYvXls9K1wtQF0vLnRlc3Qocykpcz0iJyIrcztyZXR1',
'cm4gJyInK3MucmVwbGFjZSgvIi9nLCciIicpKyciJ307c2F2ZShuYW1lLG5ldyBCbG9iKFsn77u/',
'Jytyb3dzLm1hcChyPT5yLm1hcChxKS5qb2luKCcsJykpLmpvaW4oJ1xyXG4nKV0se3R5cGU6J3Rl',
'eHQvY3N2J30pKX0KCi8qIC0tLS0tLS0tLS0gcHJpbnRhYmxlIHJlcG9ydHMgLS0tLS0tLS0tLSAq',
'Lwpjb25zdCBQVFlQRVM9e2ludjon2KzYsdivINi02YfYsdmKINmD2KfZhdmEOiDYp9mB2KrYqtin',
'2K3ZiiDZiNmI2KfYsdivINmI2LXYp9iv2LEg2YjYrtiq2KfZhdmKINmI2KrYp9mE2YEnLG1vdmVz',
'OifYqtmC2LHZitixINit2LHZg9in2Kog2KfZhNi02YfYsScsbW9udGhseTon2YXZhNiu2LUg2KfZ',
'hNi02YfYsScsY3VzdG9keTon2KfYs9iq2YXYp9ix2Kkg2LnZh9iv2Kkg2LTYrti12YrYqScsc2hl',
'ZXQ6J9mI2LHZgtipINis2LHYryDZhNmE2KrYudio2KbYqScsc2Vzc2lvbjon2YbYqtmK2KzYqSDY',
'rNmE2LPYqSDYp9mE2KzYsdivJyxkaWZmOifZgdix2YjZgtin2Kog2KfZhNis2LHYryDYrtmE2KfZ',
'hCDYp9mE2LTZh9ixJ307CmNvbnN0IERBVEVEPVsnaW52JywnbW9udGhseScsJ21vdmVzJywnZGlm',
'ZiddOwpjb25zdCBtb250aE5hbWU9eW09Pm5ldyBEYXRlKHltKyctMDFUMTI6MDAnKS50b0xvY2Fs',
'ZURhdGVTdHJpbmcoQkJMLmxhbmc9PT0nZW4nPydlbi1HQic6J2FyLUVHJyx7bW9udGg6J2xvbmcn',
'LHllYXI6J251bWVyaWMnfSk7CmNvbnN0IG1vbnRoTGlzdD0oKT0+Wy4uLm5ldyBTZXQobW92ZXMo',
'KS5tYXAobT0+U3RyaW5nKG0uZGF0ZSkuc2xpY2UoMCw3KSkuY29uY2F0KHRvZGF5KCkuc2xpY2Uo',
'MCw3KSx1aS5wTW9udGgpKV0uZmlsdGVyKHg9Pi9eXGR7NH0tXGR7Mn0kLy50ZXN0KHgpKS5zb3J0',
'KCkucmV2ZXJzZSgpOwpjb25zdCBtdj0oKT0+bW92ZXMoKS5maWx0ZXIobT0+U3RyaW5nKG0uZGF0',
'ZSkuc3RhcnRzV2l0aCh1aS5wTW9udGgpJiYoIXVpLnBXaHx8bS53aD09PXVpLnBXaCkpLnNvcnQo',
'KGEsYik9PmEuZGF0ZS5sb2NhbGVDb21wYXJlKGIuZGF0ZSkpOwpjb25zdCBubT1pZD0+QllbaWRd',
'Py5uYW1lfHxpZCxjZD1pZD0+QllbaWRdPy5jb2RlfHxpZDsKY29uc3QgYmFsQXQ9KGlkLHcseW0p',
'PT5UWC5yZWR1Y2UoKHMsdCk9PnQuaXRlbT09PWlkJiZ0LndoPT09dyYmU3RyaW5nKHQuZGF0ZSku',
'c2xpY2UoMCw3KT55bT9zLShUWVBFU1t0LnR5cGVdPy5bMV18fDApKm51bSh0LnF0eSk6cyxhdihp',
'ZCx3KSk7CmNvbnN0IE1IRUFEPVsn2KfZhNiq2KfYsdmK2K4nLCfYp9mE2K3YsdmD2KknLCfYp9mE',
'2YXYrtiy2YYnLCfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9in2YTZg9mF2YrYqScsJ9ix2YLZ',
'hSDYp9mE2KXYsNmGJywn2KfZhNmF2LPYqtmE2YUnLCfYp9mE2YXZiNmC2LknXTsKY29uc3QgbXJv',
'dz1tPT5bbS5kYXRlLHRuYW1lKG0udHlwZSksbS53aHx8J+KAlCcsY2QobS5pdGVtKSxubShtLml0',
'ZW0pLGZtdChtLnF0eSksbS5yZWZ8fCcnLG0ucmVjdnx8JycsbS5sb2N8fCcnXTsKZnVuY3Rpb24g',
'YnVpbGRSZXBvcnQoKXsKICBjb25zdCB0PXVpLnBUeXBlLHdocz11aS5wV2g/W3VpLnBXaF06V0gs',
'Uj17dGl0bGU6UFRZUEVTW3RdLHN1YjonJyxzZWN0aW9uczpbXSxzaWduOlsn2KPZhdmK2YYg2KfZ',
'hNmF2K7YstmGJywn2KfZhNmF2YfZhtiv2LMg2KfZhNmF2LPYpNmI2YQnLCfZhdiv2YrYsSDYp9mE',
'2YXYrtin2LLZhiddfTsKICBjb25zdCBkYXRlZD1EQVRFRC5pbmNsdWRlcyh0KTsKICBSLnN1Yj0o',
'ZGF0ZWQ/J9i02YfYsSAnK21vbnRoTmFtZSh1aS5wTW9udGgpOifYqtin2LHZitiuICcrdG9kYXko',
'KSkrJyDCtyAnKyh1aS5wV2g/J9mF2K7YstmGICcrdWkucFdoOifYp9mE2YXYrtiy2YbZitmGJyk7',
'CiAgY29uc3QgaXRlbXM9SVRFTVMuZmlsdGVyKGk9PiEodD09PSdzaGVldCcmJnVpLnBMb2MpfHx3',
'aHMuc29tZSh3PT5TdHJpbmcodz09PSdBQkVTTyc/aS5sb2NBOmkubG9jQikudG9Mb3dlckNhc2Uo',
'KS5pbmNsdWRlcyh1aS5wTG9jLnRvTG93ZXJDYXNlKCkpKSk7CiAgaWYodD09PSdtb3ZlcycpUi5z',
'ZWN0aW9ucy5wdXNoKHtoOifYp9mE2K3YsdmD2KfYqiAoJyttdigpLmxlbmd0aCsnKScsaGVhZHM6',
'TUhFQUQscm93czptdigpLm1hcChtcm93KX0pOwogIGlmKHQ9PT0nZGlmZicpUi5zZWN0aW9ucy5w',
'dXNoKHtoOifYqtiz2YjZitin2Kog2KfZhNis2LHYrycsaGVhZHM6TUhFQUQscm93czptdigpLmZp',
'bHRlcihtPT5TdHJpbmcobS50eXBlKS5zdGFydHNXaXRoKCdTdG9jayBBZGp1c3RtZW50JykpLm1h',
'cChtcm93KX0pOwogIGlmKHQ9PT0nc2hlZXQnKXtjb25zdCByb3dzPVtdO2Zvcihjb25zdCB3IG9m',
'IHdocylmb3IoY29uc3QgaSBvZiBpdGVtcylyb3dzLnB1c2goW3Jvd3MubGVuZ3RoKzEsdyxjZChp',
'LmlkKSxpLm5hbWUsKHc9PT0nQUJFU08nP2kubG9jQTppLmxvY0IpfHwnJyxpLnVuaXQsLi4uKHVp',
'LmJsaW5kP1tdOltmbXQoYXYoaS5pZCx3KSldKSwnJywnJywnJ10pOwogICAgUi5zZWN0aW9ucy5w',
'dXNoKHtoOifYp9mE2KPYtdmG2KfZgSAoJytyb3dzLmxlbmd0aCsnKScsaGVhZHM6WyfZhScsJ9in',
'2YTZhdiu2LLZhicsJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2YjZgti5Jywn2KfZ',
'hNmI2K3Yr9ipJywuLi4odWkuYmxpbmQ/W106WyfYsdi12YrYryDYp9mE2YbYuNin2YUnXSksJ9in',
'2YTYudiv2K8g2KfZhNmB2LnZhNmKJywn2KfZhNmB2LHZgicsJ9mF2YTYp9it2LjYp9iqJ10scm93',
'c30pO1Iuc2lnbj1bJ9in2YTZgtin2KbZhSDYqNin2YTYrNix2K8nLCfYo9mF2YrZhiDYp9mE2YXY',
'rtiy2YYnLCfZhdiv2YrYsSDYp9mE2YXYrtin2LLZhiddfQogIGlmKHQ9PT0nc2Vzc2lvbicpe2Nv',
'bnN0IHJvd3M9T2JqZWN0LmVudHJpZXModWkuZG9uZSkubWFwKChbayxkXSk9Pntjb25zdFtpZCx3',
'XT1rLnNwbGl0KCd8Jyk7cmV0dXJuW3csY2QoaWQpLG5tKGlkKSxmbXQoZC5zeXMpLGZtdChkLmFj',
'dCksZm10KGQuYWN0LWQuc3lzKSxkLmFjdD09PWQuc3lzPyfZhdi32KfYqNmCJzpkLmFjdD5kLnN5',
'cz8n2LLZitin2K/YqSc6J9i52KzYsiddfSkuZmlsdGVyKHI9PiF1aS5wV2h8fHJbMF09PT11aS5w',
'V2gpOwogICAgUi5zdWI9J9iq2KfYsdmK2K4gJyt0b2RheSgpO1Iuc2VjdGlvbnMucHVzaCh7aDon',
'2KfZhNij2LXZhtin2YEg2KfZhNiq2Yog2KrZhSDYrNix2K/Zh9inICgnK3Jvd3MubGVuZ3RoKycp',
'JyxoZWFkczpbJ9in2YTZhdiu2LLZhicsJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmG',
'2LjYp9mFJywn2KfZhNmB2LnZhNmKJywn2KfZhNmB2LHZgicsJ9in2YTZhtiq2YrYrNipJ10scm93',
'c30pO1Iuc2lnbj1bJ9in2YTZgtin2KbZhSDYqNin2YTYrNix2K8nLCfYo9mF2YrZhiDYp9mE2YXY',
'rtiy2YYnLCfZhdiv2YrYsSDYp9mE2YXYrtin2LLZhiddfQogIGlmKHQ9PT0naW52Jyl7CiAgICBj',
'b25zdCB5bT11aS5wTW9udGg7CiAgICBpZih5bTwnMjAyNi0xMicpUi5zZWN0aW9ucy5wdXNoKHto',
'OifYp9mE2KzYsdivINin2YTYtNmH2LHZiiDYp9mE2YPYp9mF2YQg2YrYqNiv2KMg2YXZhiDYr9mK',
'2LPZhdio2LEgMjAyNiAo2LHYtdmK2K8g2KPZiNmEINin2YTZhdiv2KkgMzAg2YbZiNmB2YXYqNix',
'KS4g2KfYrtiq2LEg2K/Zitiz2YXYqNixINij2Ygg2KjYudiv2YcnLGhlYWRzOlsn4oCUJ10scm93',
'czpbXX0pOwogICAgZWxzZXsKICAgICAgY29uc3QgQT17fSxnPWs9PkFba118fChBW2tdPXtpbm46',
'MCxvdXQ6MCxsYXRlcjowLGRtOjAsbGQ6MH0pOwogICAgICBmb3IoY29uc3QgeCBvZiBUWCl7Y29u',
'c3QgbW89U3RyaW5nKHguZGF0ZSkuc2xpY2UoMCw3KSxhPWcoeC5pdGVtKyd8Jyt4LndoKSxlPShU',
'WVBFU1t4LnR5cGVdPy5bMV18fDApKm51bSh4LnF0eSkscT1udW0oeC5xdHkpOwogICAgICAgIGlm',
'KG1vPnltKXthLmxhdGVyKz1lO2lmKHgudHlwZT09PSdEYW1hZ2VkIFJldHVybicpYS5sZCs9cTtp',
'Zih4LnR5cGU9PT0nRGFtYWdlZCBEaXNwb3NhbCcpYS5sZC09cX0KICAgICAgICBlbHNlIGlmKG1v',
'PT09eW0pe2U+MD9hLmlubis9ZTphLm91dC09ZTtpZih4LnR5cGU9PT0nRGFtYWdlZCBSZXR1cm4n',
'KWEuZG0rPXF9fQogICAgICBjb25zdCByb3dzPVtdLHRvdD1bMCwwLDAsMCwwLDBdOwogICAgICBm',
'b3IoY29uc3QgaSBvZiBpdGVtcylmb3IoY29uc3QgdyBvZiB3aHMpe2NvbnN0IHM9U1RbaS5pZCsn',
'fCcrd10sYT1nKGkuaWQrJ3wnK3cpLGNsb3NlPXMuYXYtYS5sYXRlcixvcGVuPWNsb3NlLWEuaW5u',
'K2Eub3V0LGRFbmQ9cy5kYW0tYS5sZCx2PVtvcGVuLGEuaW5uLGEub3V0LGNsb3NlLGEuZG0sZEVu',
'ZF07CiAgICAgICAgaWYodWkucEFjdGl2ZSYmIXYuc29tZSh4PT54KSljb250aW51ZTt2LmZvckVh',
'Y2goKHgsayk9PnRvdFtrXSs9eCk7cm93cy5wdXNoKFtpLmNvZGUsaS5uYW1lLGkudW5pdCx3LC4u',
'LnYubWFwKGZtdCldKX0KICAgICAgcm93cy5wdXNoKFsnJywn2KfZhNil2KzZhdin2YTZiicsJycs',
'JycsLi4udG90Lm1hcChmbXQpXSk7CiAgICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2KfZhNis2LHY',
'ryDYp9mE2YPYp9mF2YQgKCcrKHJvd3MubGVuZ3RoLTEpKycg2KjZhtivKSDigJQg2KfZhNix2LXZ',
'itivINin2YTYp9mB2KrYqtin2K3ZiiDZiNin2YTYrtiq2KfZhdmKINmH2Ygg2KfZhNmF2KrYp9it',
'INmB2YLYtyAo2KjYr9mI2YYg2KfZhNiq2KfZhNmBKScsaGVhZHM6WyfYp9mE2YPZiNivJywn2KfZ',
'hNmI2LXZgScsJ9in2YTZiNit2K/YqScsJ9in2YTZhdiu2LLZhicsJ9in2YTYsdi12YrYryDYp9mE',
'2KfZgdiq2KrYp9it2YogKNio2K/ZiNmGINin2YTYqtin2YTZgSknLCfZiNin2LHYrycsJ9i12KfY',
'r9ixJywn2KfZhNix2LXZitivINin2YTYrtiq2KfZhdmKJywn2KrYp9mE2YEg2KfZhNi02YfYsScs',
'J9il2KzZhdin2YTZiiDYp9mE2KrYp9mE2YEg2KLYrtixINin2YTYtNmH2LEnXSxyb3dzfSk7CiAg',
'ICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2KfZhNi52YbYp9i12LEg2KfZhNiq2KfZhNmB2Kkg2K7Z',
'hNin2YQg2KfZhNi02YfYsScsaGVhZHM6WyfYp9mE2KrYp9ix2YrYricsJ9in2YTZg9mI2K8nLCfY',
'p9mE2YjYtdmBJywn2KfZhNmF2K7YstmGJywn2KfZhNmD2YXZitipJywn2KfZhNiz2YrYsdmK2KfZ',
'hCcsJ9ix2YLZhSDYp9mE2KXYsNmGJywn2KfZhNmF2YjZgti5J10scm93czptdigpLmZpbHRlciht',
'PT5tLnR5cGU9PT0nRGFtYWdlZCBSZXR1cm4nKS5tYXAobT0+W20uZGF0ZSxjZChtLml0ZW0pLG5t',
'KG0uaXRlbSksbS53aHx8J+KAlCcsZm10KG0ucXR5KSxtLnNlcmlhbHx8JycsbS5yZWZ8fCcnLG0u',
'bG9jfHwnJ10pfSk7CiAgICB9CiAgICBSLnNpZ249WyfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfY',
'p9mE2YXZh9mG2K/YsyDYp9mE2YXYs9ik2YjZhCcsJ9mF2K/ZitixINin2YTZhdiu2KfYstmGJ107',
'CiAgfQogIGlmKHQ9PT0nY3VzdG9keScpewogICAgY29uc3Qgb3Blbj1leHRyYS50b29scy5maWx0',
'ZXIoeD0+IXguYmFjayYmKCF1aS5wV2h8fHgud2g9PT11aS5wV2gpJiYoIXVpLnBQZXJzb258fHgu',
'd2hvPT09dWkucFBlcnNvbikpLHBlb3BsZT1bLi4ubmV3IFNldChvcGVuLm1hcCh4PT54Lndobykp',
'XS5zb3J0KCk7CiAgICBSLnN1Yj0n2KrYp9ix2YrYriAnK3RvZGF5KCk7Ui5zaWduPVtdOwogICAg',
'Zm9yKGNvbnN0IHAgb2YgcGVvcGxlKVIuc2VjdGlvbnMucHVzaCh7aDon2KfZhNi52YfYr9ipINin',
'2YTYtNiu2LXZitipOiAnK3AscGI6dHJ1ZSxoZWFkczpbJ9mFJywn2YPZiNivINin2YTYo9iv2KfY',
'qScsJ9in2YTYo9iv2KfYqSAvINin2YTYrNmH2KfYsicsJ9in2YTYsdmC2YUg2KfZhNiq2LPZhNiz',
'2YTZiicsJ9in2YTZhdiu2LLZhicsJ9iq2KfYsdmK2K4g2KfZhNi12LHZgScsJ9mF2YjYudivINin',
'2YTYpdix2KzYp9i5Jywn2LHZgtmFINin2YTYpdiw2YYnXSxyb3dzOm9wZW4uZmlsdGVyKHg9Pngu',
'd2hvPT09cCkubWFwKCh4LGspPT5baysxLHguY29kZSx4Lm5hbWUseC5zZXJpYWwseC53aCx4LmRh',
'dGUseC5kdWV8fCcnLHgucmVmfHwnJ10pLHBsZWRnZTon2KPZgtixINij2YbYpyAnK3ArJyDYqNin',
'2LPYqtmE2KfZhSDYp9mE2KPYr9mI2KfYqiDZiNin2YTZhdi52K/Yp9iqINin2YTZhdio2YrZhtip',
'INij2LnZhNin2Ycg2KjYrdin2YTYqSDYs9mE2YrZhdip2Iwg2YjYo9iq2LnZh9ivINio2KfZhNmF',
'2K3Yp9mB2LjYqSDYudmE2YrZh9inINmI2KXYudin2K/YqtmH2Kcg2LnZhtivINin2YTYt9mE2Kgg',
'2KPZiCDYudmG2K8g2KfZhtiq2YfYp9ihINin2YTYudmF2YTYjCDZiNij2KrYrdmF2YQg2YXYs9ik',
'2YjZhNmK2Kkg2YHZgtiv2YfYpyDYo9mIINiq2YTZgdmH2KcuJyxzaWduOlsn2KfZhNmF2LPYqtmE',
'2YU6ICcrcCwn2KPZhdmK2YYg2KfZhNmF2K7YstmGJywn2KfZhNmF2YfZhtiv2LMg2KfZhNmF2LPY',
'pNmI2YQnXX0pOwogICAgaWYoIXBlb3BsZS5sZW5ndGgpUi5zZWN0aW9ucy5wdXNoKHtoOifZhNin',
'INiq2YjYrNivINi52YfYryDZhdmB2KrZiNit2KknLGhlYWRzOlsn4oCUJ10scm93czpbXX0pOwog',
'IH0KICBpZih0PT09J21vbnRobHknKXsKICAgIGNvbnN0IE09bXYoKSxzdW09KHcsdHlwZXMpPT5N',
'LmZpbHRlcihtPT5tLndoPT09dyYmdHlwZXMuaW5jbHVkZXMobS50eXBlKSkucmVkdWNlKChzLG0p',
'PT5zK251bShtLnF0eSksMCk7CiAgICBjb25zdCBsaW5lcz1bWyfYp9mE2LXYsdmBJyxbJ0lzc3Vl',
'J11dLFsn2KfYs9iq2YTYp9mFINio2LbYp9i52KknLFsnUmVjZWlwdCcsJ1NoaXBtZW50IFJlY2Vp',
'cHQnXV0sWyfYqtit2YjZitmEINi12KfYr9ixJyxbJ1RyYW5zZmVyIE91dCddXSxbJ9iq2K3ZiNmK',
'2YQg2YjYp9ix2K8nLFsnVHJhbnNmZXIgSW4nXV0sWyfYpdix2KzYp9i5INiz2YTZitmFINmE2YTZ',
'hdiu2LLZhicsWydSZXR1cm4gdG8gU3RvY2snXV0sWyfYpdix2KzYp9i5INiq2KfZhNmBJyxbJ0Rh',
'bWFnZWQgUmV0dXJuJ11dLFsn2KrYs9mI2YrYqSDYrNix2K8g2KjYp9mE2LLZitin2K/YqScsWydT',
'dG9jayBBZGp1c3RtZW50ICgrKSddXSxbJ9iq2LPZiNmK2Kkg2KzYsdivINio2KfZhNi52KzYsics',
'WydTdG9jayBBZGp1c3RtZW50ICgtKSddXV07CiAgICBSLnNlY3Rpb25zLnB1c2goe2g6J9mF2YTY',
'rti1INin2YTYtNmH2LEgKNmD2YXZitin2KopJyxoZWFkczpbJ9in2YTYqNmK2KfZhicsLi4ud2hz',
'LCfYp9mE2KXYrNmF2KfZhNmKJ10scm93czpsaW5lcy5tYXAoKFtsLHR5XSk9Pntjb25zdCBxPXdo',
'cy5tYXAodz0+c3VtKHcsdHkpKTtyZXR1cm5bbCwuLi5xLm1hcChmbXQpLGZtdChxLnJlZHVjZSgo',
'YSxjKT0+YStjLDApKV19KX0pOwogICAgY29uc3QgdXNlZD17fTtNLmZpbHRlcihtPT5tLnR5cGU9',
'PT0nSXNzdWUnKS5mb3JFYWNoKG09PnVzZWRbbS5pdGVtXT0odXNlZFttLml0ZW1dfHwwKStudW0o',
'bS5xdHkpKTsKICAgIGNvbnN0IHRvcD1PYmplY3QuZW50cmllcyh1c2VkKS5zb3J0KChhLGIpPT5i',
'WzFdLWFbMV0pOwogICAgUi5zZWN0aW9ucy5wdXNoKHtoOifYo9mD2KvYsSDYp9mE2KPYtdmG2KfZ',
'gSDYtdix2YHZi9inJyxoZWFkczpbJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmF2LXY',
'sdmI2YEnLCfYp9mE2LHYtdmK2K8g2KfZhNit2KfZhNmKJywn2KfZhNit2KfZhNipINin2YTYrdin',
'2YTZitipJ10scm93czp0b3Auc2xpY2UoMCwxNSkubWFwKChbaWQscV0pPT57Y29uc3QgaT1CWVtp',
'ZF07cmV0dXJuW2NkKGlkKSxubShpZCksZm10KHEpLGk/Zm10KGF2KGlkLHVpLnBXaCkpOicnLGk/',
'U05BTUVbc3RhdHVzKGksdWkucFdoKV06JyddfSl9KTsKICAgIFIuc2VjdGlvbnMucHVzaCh7aDon',
'2KPYtdmG2KfZgSDYtdmP2LHZgdiqINiu2YTYp9mEINin2YTYtNmH2LEg2YjYsdi12YrYr9mH2Kcg',
'2KfZhNit2KfZhNmKINmG2KfZgti1JyxoZWFkczpbJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn',
'2KfZhNix2LXZitivINin2YTYrdin2YTZiicsJ9in2YTYrdivINin2YTYo9iv2YbZiSddLHJvd3M6',
'dG9wLmZpbHRlcigoW2lkXSk9PkJZW2lkXSYmc3RhdHVzKEJZW2lkXSx1aS5wV2gpIT09J09LJyku',
'bWFwKChbaWRdKT0+W2NkKGlkKSxubShpZCksZm10KGF2KGlkLHVpLnBXaCkpLGZtdChtaW5PZihC',
'WVtpZF0pKV0pfSk7CiAgICBjb25zdCBwZW5kPVRYLmZpbHRlcih4PT5TdHJpbmcoeC5kYXRlKS5z',
'dGFydHNXaXRoKHVpLnBNb250aCkmJighdWkucFdofHx4LndoPT09dWkucFdoKSYmY2hlY2soeCkp',
'OwogICAgUi5zZWN0aW9ucy5wdXNoKHtoOifYrdix2YPYp9iqINiq2K3Yqtin2Kwg2YXYsdin2KzY',
'udipJyxoZWFkczpbJ9in2YTYqtin2LHZitiuJywn2KfZhNit2LHZg9ipJywn2KfZhNmI2LXZgScs',
'J9ix2YLZhSDYp9mE2KXYsNmGJywn2KfZhNmF2YTYp9it2LjYqSddLHJvd3M6cGVuZC5tYXAoeD0+',
'W3guZGF0ZSx0bmFtZSh4LnR5cGUpLG5tKHguaXRlbSkseC5yZWZ8fCcnLGNoZWNrKHgpXSl9KTsK',
'ICAgIFIuc2VjdGlvbnMucHVzaCh7aDon2LnZh9ivINin2YTYo9iv2YjYp9iqINin2YTZhdmB2KrZ',
'iNit2Kkg2K3Yp9mE2YrZi9inJyxoZWFkczpbJ9in2YTYo9iv2KfYqScsJ9in2YTZhdiz2KrZhNmF',
'Jywn2KfZhNmF2K7YstmGJywn2KrYp9ix2YrYriDYp9mE2LXYsdmBJywn2YXZiNi52K8g2KfZhNil',
'2LHYrNin2LknXSxyb3dzOmV4dHJhLnRvb2xzLmZpbHRlcih4PT4heC5iYWNrJiYoIXVpLnBXaHx8',
'eC53aD09PXVpLnBXaCkpLm1hcCh4PT5beC5uYW1lLHgud2hvLHgud2gseC5kYXRlLHguZHVlfHwn',
'J10pfSk7CiAgfQogIHJldHVybiBSOwp9CmNvbnN0IHRibD0oaGVhZHMscm93cyk9PmA8dGFibGU+',
'PHRoZWFkPjx0cj4ke2hlYWRzLm1hcChoPT5gPHRoPiR7ZXNjKGgpfTwvdGg+YCkuam9pbignJyl9',
'PC90cj48L3RoZWFkPjx0Ym9keT4ke3Jvd3MubWFwKHI9PmA8dHI+JHtyLm1hcChjPT5gPHRkPiR7',
'YyYmdHlwZW9mIGM9PT0nb2JqZWN0Jz8oUEhSRS50ZXN0KGMuaW1nKT9gPGltZyBjbGFzcz0iY2ki',
'IHNyYz0iJHtjLmltZ30iIGFsdD0iIj5gOicnKTpgPGJkaT4ke2VzYyhjKX08L2JkaT5gfTwvdGQ+',
'YCkuam9pbignJyl9PC90cj5gKS5qb2luKCcnKXx8YDx0cj48dGQgY29sc3Bhbj0iJHtoZWFkcy5s',
'ZW5ndGh9Ij7ZhNinINiq2YjYrNivINio2YrYp9mG2KfYqjwvdGQ+PC90cj5gfTwvdGJvZHk+PC90',
'YWJsZT5gOwpjb25zdCBwYXBlcj1SPT5gPGRpdiBjbGFzcz0icGFwZXIiPjxkaXYgY2xhc3M9InBo',
'Ij48ZGl2PjxiIHN0eWxlPSJmb250LXNpemU6MThweCI+JHtlc2MoYnJhbmQuY29tcGFueSl9PC9i',
'PjxkaXYgc3R5bGU9ImZvbnQtc2l6ZToxNnB4Ij4ke2VzYyhSLnRpdGxlKX08L2Rpdj48ZGl2PiR7',
'ZXNjKFIuc3ViKX08L2Rpdj48L2Rpdj4ke2JyYW5kLmxvZ28/YDxpbWcgc3JjPSIke2JyYW5kLmxv',
'Z299IiBhbHQ9IiI+YDonJ308L2Rpdj4ke1Iuc2VjdGlvbnMubWFwKHM9PmA8ZGl2IGNsYXNzPSJz',
'ZWMgJHtzLnBiPydwYic6Jyd9Ij48aDM+JHtlc2Mocy5oKX08L2gzPiR7dGJsKHMuaGVhZHMscy5y',
'b3dzKX0ke3MucGxlZGdlP2A8cD4ke2VzYyhzLnBsZWRnZSl9PC9wPmA6Jyd9JHtzLnNpZ24/YDxk',
'aXYgY2xhc3M9InNpZ24iPiR7cy5zaWduLm1hcCh4PT5gPGRpdj4ke2VzYyh4KX08L2Rpdj5gKS5q',
'b2luKCcnKX08L2Rpdj5gOicnfTwvZGl2PmApLmpvaW4oJycpfSR7Ui5zaWduLmxlbmd0aD9gPGRp',
'diBjbGFzcz0ic2lnbiI+JHtSLnNpZ24ubWFwKHM9PmA8ZGl2PiR7ZXNjKHMpfTwvZGl2PmApLmpv',
'aW4oJycpfTwvZGl2PmA6Jyd9PC9kaXY+YDsKVklFV1MucHJpbnQ9KCk9PnsKICBjb25zdCB0PXVp',
'LnBUeXBlLGRhdGVkPURBVEVELmluY2x1ZGVzKHQpLGxvYz10PT09J3NoZWV0JyxwZW9wbGU9Wy4u',
'Lm5ldyBTZXQoZXh0cmEudG9vbHMuZmlsdGVyKHg9PiF4LmJhY2spLm1hcCh4PT54LndobykpXS5z',
'b3J0KCk7CiAgcmV0dXJuIGA8ZGl2IGNsYXNzPSJjYXJkIGdyaWQiPjxkaXYgY2xhc3M9ImZvcm0i',
'PjxsYWJlbD7ZhtmI2Lkg2KfZhNmI2LHZgtipPHNlbGVjdCBpZD0icFR5cGUiPiR7T2JqZWN0LmVu',
'dHJpZXMoUFRZUEVTKS5tYXAoKFtrLHZdKT0+YDxvcHRpb24gdmFsdWU9IiR7a30iICR7dD09PWs/',
'J3NlbGVjdGVkJzonJ30+JHt2fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+',
'JHtkYXRlZD9gPGxhYmVsPtin2YTYtNmH2LE8c2VsZWN0IGlkPSJwTW9udGgiPiR7bW9udGhMaXN0',
'KCkubWFwKG09PmA8b3B0aW9uIHZhbHVlPSIke219IiAke209PT11aS5wTW9udGg/J3NlbGVjdGVk',
'JzonJ30+JHttb250aE5hbWUobSl9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJl',
'bD5gOicnfTxsYWJlbD7Yp9mE2YXYrtiy2YYke3doU2VsKCdwV2gnLHVpLnBXaCx0cnVlKX08L2xh',
'YmVsPiR7bG9jP2A8bGFiZWw+2KrYtdmB2YrYqSDYqNin2YTZhdmI2YLYuTxpbnB1dCBpZD0icExv',
'YyIgdmFsdWU9IiR7ZXNjKHVpLnBMb2MpfSIgcGxhY2Vob2xkZXI9IlNlY3Rpb24oRikiPjwvbGFi',
'ZWw+YDonJ30ke3Q9PT0nY3VzdG9keSc/YDxsYWJlbD7Yp9mE2LTYrti1PHNlbGVjdCBpZD0icFBl',
'cnNvbiI+PG9wdGlvbiB2YWx1ZT0iIj7Zg9mEINij2LXYrdin2Kgg2KfZhNi52YfYr9ipPC9vcHRp',
'b24+JHtwZW9wbGUubWFwKHA9PmA8b3B0aW9uICR7cD09PXVpLnBQZXJzb24/J3NlbGVjdGVkJzon',
'J30+JHtlc2MocCl9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD5gOicnfTwv',
'ZGl2PgogICR7dD09PSdpbnYnP2A8bGFiZWwgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48aW5wdXQg',
'dHlwZT0iY2hlY2tib3giIGlkPSJwQWN0aXZlIiBzdHlsZT0id2lkdGg6YXV0byIgJHt1aS5wQWN0',
'aXZlPydjaGVja2VkJzonJ30+INin2YTYo9i12YbYp9mBINin2YTZhNmKINmE2YfYpyDYsdi12YrY',
'ryDYo9mIINit2LHZg9ipINmB2YLYtzwvbGFiZWw+YDonJ30KICAke3Q9PT0nc2hlZXQnP2A8bGFi',
'ZWwgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij48aW5wdXQgdHlwZT0iY2hlY2tib3giIGlkPSJibGlu',
'ZCIgc3R5bGU9IndpZHRoOmF1dG8iICR7dWkuYmxpbmQ/J2NoZWNrZWQnOicnfT4g2KzYsdivINij',
'2LnZhdmJICjZhdmGINi62YrYsSDZhdinINmK2LjZh9ixINix2LXZitivINin2YTZhti42KfZhSk8',
'L2xhYmVsPmA6Jyd9CiAgPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDoxMnB4Ij4k',
'e3dpbmRvdy5jbGF1ZGU/Jyc6JzxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJwcmlu',
'dCI+2LfYqNin2LnYqSAvINit2YHYuCBQREY8L2J1dHRvbj4nfTxidXR0b24gY2xhc3M9ImJ0biAk',
'e3dpbmRvdy5jbGF1ZGU/J3ByaSc6Jyd9IiBkYXRhLWFjdD0id29yZCI+2KrZhtiy2YrZhCBXb3Jk',
'PC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY29weSI+2YbYs9iuINmE2YTY',
'tdmC2Ycg2YHZiiBXb3JkPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0ieGxz',
'Ij7YqtmG2LLZitmEIEV4Y2VsIChDU1YpPC9idXR0b24+PC9kaXY+PC9kaXY+JHtwYXBlcihidWls',
'ZFJlcG9ydCgpKX1gOwp9OwpmdW5jdGlvbiBjb3B5UmVwb3J0KCl7Y29uc3QgZWw9JCgnI2RsZ1tv',
'cGVuXSAucGFwZXInKXx8JCgnLnBhcGVyJykscj1kb2N1bWVudC5jcmVhdGVSYW5nZSgpO3Iuc2Vs',
'ZWN0Tm9kZUNvbnRlbnRzKGVsKTtjb25zdCBzPWdldFNlbGVjdGlvbigpO3MucmVtb3ZlQWxsUmFu',
'Z2VzKCk7cy5hZGRSYW5nZShyKTtsZXQgb2s9ZmFsc2U7dHJ5e29rPWRvY3VtZW50LmV4ZWNDb21t',
'YW5kKCdjb3B5Jyl9Y2F0Y2goZSl7fXMucmVtb3ZlQWxsUmFuZ2VzKCk7dG9hc3Qob2s/J9iq2YUg',
'2KfZhNmG2LPYri4g2KfZhNi12YLZhyDZgdmKIFdvcmQnOifYqti52LDYsSDYp9mE2YbYs9iuLiDY',
'rdiv2K8g2KfZhNis2K/ZiNmEINmI2KfZhtiz2K7ZhyDZitiv2YjZitmL2KcnKX0KZnVuY3Rpb24g',
'ZG9QcmludChSKXtsZXQgcD0kKCcjcHJpbnQnKTtpZighcCl7cD1kb2N1bWVudC5jcmVhdGVFbGVt',
'ZW50KCdkaXYnKTtwLmlkPSdwcmludCc7ZG9jdW1lbnQuYm9keS5hcHBlbmRDaGlsZChwKX1wLmlu',
'bmVySFRNTD1wYXBlcihSfHxidWlsZFJlcG9ydCgpKTtzZXRUaW1lb3V0KCgpPT53aW5kb3cucHJp',
'bnQoKSwxNTApfQpmdW5jdGlvbiBkb0Nzdigpe2NvbnN0IFI9YnVpbGRSZXBvcnQoKSxyb3dzPVtb',
'YnJhbmQuY29tcGFueV0sW1IudGl0bGUsUi5zdWJdXTtmb3IoY29uc3QgcyBvZiBSLnNlY3Rpb25z',
'KXJvd3MucHVzaChbXSxbcy5oXSxzLmhlYWRzLC4uLnMucm93cyk7Y3N2KHVpLnBUeXBlKyctJyt1',
'aS5wTW9udGgrJy5jc3YnLHJvd3MubWFwKHI9PnIubWFwKGM9PnR5cGVvZiBjIT09J3N0cmluZyc/',
'YzovXi0/KFsxLTldXGR7MCwyfSgsXGR7M30pK3xbMS05XVxkKnwwKShcLlxkKyk/JC8udGVzdChj',
'KT9OdW1iZXIoYy5yZXBsYWNlKC8sL2csJycpKTpCQkwudChjKSkpKX0KCi8qIGEgc21hbGwgLmRv',
'Y3ggd3JpdGVyOiBhIFpJUCB3aXRoIHN0b3JlZCBlbnRyaWVzICovCmNvbnN0IENSQz1BcnJheS5m',
'cm9tKHtsZW5ndGg6MjU2fSwoXyxuKT0+e2xldCBjPW47Zm9yKGxldCBrPTA7azw4O2srKyljPWMm',
'MT8weEVEQjg4MzIwXihjPj4+MSk6Yz4+PjE7cmV0dXJuIGM+Pj4wfSk7CmZ1bmN0aW9uIHppcChm',
'aWxlcyl7CiAgY29uc3QgZW5jPW5ldyBUZXh0RW5jb2RlcigpLHBhcnRzPVtdLGRpcj1bXTtsZXQg',
'b2ZmPTA7CiAgY29uc3QgdT0obixsZW4pPT5BcnJheS5mcm9tKHtsZW5ndGg6bGVufSwoXyxpKT0+',
'KG4+Pj4oOCppKSkmMjU1KTsKICBmb3IoY29uc3RbbmFtZSxjb250ZW50XW9mIGZpbGVzKXsKICAg',
'IGNvbnN0IG5iPWVuYy5lbmNvZGUobmFtZSksZGF0YT10eXBlb2YgY29udGVudD09PSdzdHJpbmcn',
'P2VuYy5lbmNvZGUoY29udGVudCk6Y29udGVudDtsZXQgYz1+MDtmb3IoY29uc3QgeCBvZiBkYXRh',
'KWM9Q1JDWyhjXngpJjI1NV1eKGM+Pj44KTtjPX5jPj4+MDsKICAgIGNvbnN0IGNvbW1vbj1bLi4u',
'dSgyMCwyKSwuLi51KDB4ODAwLDIpLC4uLnUoMCwyKSwuLi51KDAsMiksLi4udSgweDVCOTEsMiks',
'Li4udShjLDQpLC4uLnUoZGF0YS5sZW5ndGgsNCksLi4udShkYXRhLmxlbmd0aCw0KSwuLi51KG5i',
'Lmxlbmd0aCwyKSwuLi51KDAsMildOwogICAgY29uc3QgbG9jYWw9bmV3IFVpbnQ4QXJyYXkoWy4u',
'LnUoMHgwNDAzNGI1MCw0KSwuLi5jb21tb25dKTtwYXJ0cy5wdXNoKGxvY2FsLG5iLGRhdGEpOwog',
'ICAgZGlyLnB1c2gobmV3IFVpbnQ4QXJyYXkoWy4uLnUoMHgwMjAxNGI1MCw0KSwuLi51KDIwLDIp',
'LC4uLmNvbW1vbiwuLi51KDAsMiksLi4udSgwLDIpLC4uLnUoMCwyKSwuLi51KDAsNCksLi4udShv',
'ZmYsNCldKSxuYik7CiAgICBvZmYrPWxvY2FsLmxlbmd0aCtuYi5sZW5ndGgrZGF0YS5sZW5ndGg7',
'CiAgfQogIGNvbnN0IHNpemU9ZGlyLnJlZHVjZSgocyxhKT0+cythLmxlbmd0aCwwKTsKICByZXR1',
'cm4gbmV3IEJsb2IoWy4uLnBhcnRzLC4uLmRpcixuZXcgVWludDhBcnJheShbLi4udSgweDA2MDU0',
'YjUwLDQpLC4uLnUoMCw0KSwuLi51KGZpbGVzLmxlbmd0aCwyKSwuLi51KGZpbGVzLmxlbmd0aCwy',
'KSwuLi51KHNpemUsNCksLi4udShvZmYsNCksLi4udSgwLDIpXSldLHt0eXBlOidhcHBsaWNhdGlv',
'bi92bmQub3BlbnhtbGZvcm1hdHMtb2ZmaWNlZG9jdW1lbnQud29yZHByb2Nlc3NpbmdtbC5kb2N1',
'bWVudCd9KTsKfQpjb25zdCB4bWw9cz0+ZXNjKFN0cmluZyhzPz8nJykucmVwbGFjZSgvW1x4MDAt',
'XHgwOFx4MEJceDBDXHgwRS1ceDFGXS9nLCcnKSk7CmFzeW5jIGZ1bmN0aW9uIGRvV29yZChSMCxm',
'bmFtZSl7CiAgY29uc3QgUj1SMHx8YnVpbGRSZXBvcnQoKSxlbj1CQkwubGFuZz09PSdlbicsYmlk',
'aT1lbj8nJzonPHc6YmlkaS8+JzsKICBjb25zdCBydW49KHQsc3osYm9sZCk9Pnt0PUJCTC50KFN0',
'cmluZyh0Pz8nJykpO2NvbnN0IGFyPS9bXHUwNjAwLVx1MDZGRl0vLnRlc3QodCk7cmV0dXJuIGA8',
'dzpyPjx3OnJQcj48dzpyRm9udHMgdzphc2NpaT0iQ2FsaWJyaSIgdzpoQW5zaT0iQ2FsaWJyaSIg',
'dzpjcz0iQXJpYWwiLz4ke2JvbGQ/Jzx3OmIvPjx3OmJDcy8+JzonJ308dzpzeiB3OnZhbD0iJHtz',
'en0iLz48dzpzekNzIHc6dmFsPSIke3N6fSIvPiR7YXI/Jzx3OnJ0bC8+JzonJ308L3c6clByPjx3',
'OnQgeG1sOnNwYWNlPSJwcmVzZXJ2ZSI+JHt4bWwodCl9PC93OnQ+PC93OnI+YH07CiAgY29uc3Qg',
'cGFyYT0odCxzej0yMCxib2xkPWZhbHNlKT0+YDx3OnA+PHc6cFByPiR7YmlkaX08dzpzcGFjaW5n',
'IHc6YWZ0ZXI9IjYwIi8+PC93OnBQcj4ke3J1bih0LHN6LGJvbGQpfTwvdzpwPmA7CiAgY29uc3Qg',
'Ym9yZGVyPVsndG9wJywnbGVmdCcsJ2JvdHRvbScsJ3JpZ2h0JywnaW5zaWRlSCcsJ2luc2lkZVYn',
'XS5tYXAocz0+YDx3OiR7c30gdzp2YWw9InNpbmdsZSIgdzpzej0iNCIgdzpjb2xvcj0iODA4MDgw',
'Ii8+YCkuam9pbignJyk7CiAgY29uc3QgSD0naHR0cDonKycvJysnL3NjaGVtYXMub3BlbnhtbGZv',
'cm1hdHMub3JnL2RyYXdpbmdtbC8yMDA2Lyc7CiAgY29uc3QgaW1ncz1bXTtmb3IoY29uc3QgcyBv',
'ZiBSLnNlY3Rpb25zKWZvcihjb25zdCByIG9mIHMucm93cylmb3IoY29uc3QgYyBvZiByKWlmKGMm',
'JnR5cGVvZiBjPT09J29iamVjdCcmJlBIUkUudGVzdChjLmltZykpe2NvbnN0IGltPW5ldyBJbWFn',
'ZSgpO2ltLnNyYz1jLmltZzthd2FpdCBpbS5kZWNvZGUoKTtjLms9J3JJbWcnK2ltZ3MubGVuZ3Ro',
'O2Mudz1pbS53aWR0aDtjLmg9aW0uaGVpZ2h0O2MuYnl0ZXM9VWludDhBcnJheS5mcm9tKGF0b2Io',
'Yy5pbWcuc3BsaXQoJywnKVsxXSkseD0+eC5jaGFyQ29kZUF0KDApKTtpbWdzLnB1c2goYyl9CiAg',
'Y29uc3QgcGljPWM9PntsZXQgY3k9OTAwMDAwLGN4PU1hdGgucm91bmQoY3kqYy53L2MuaCk7aWYo',
'Y3g+MTUwMDAwMCl7Y3g9MTUwMDAwMDtjeT1NYXRoLnJvdW5kKGN4KmMuaC9jLncpfWNvbnN0IG49',
'aW1ncy5pbmRleE9mKGMpO3JldHVybiBgPHc6cD48dzpyPjx3OmRyYXdpbmc+PHdwOmlubGluZT48',
'd3A6ZXh0ZW50IGN4PSIke2N4fSIgY3k9IiR7Y3l9Ii8+PHdwOmRvY1ByIGlkPSIke24rMTB9IiBu',
'YW1lPSJwJHtufSIvPjxhOmdyYXBoaWM+PGE6Z3JhcGhpY0RhdGEgdXJpPSIke0h9cGljdHVyZSI+',
'PHBpYzpwaWM+PHBpYzpudlBpY1ByPjxwaWM6Y052UHIgaWQ9IiR7bisxMH0iIG5hbWU9InAke259',
'LmpwZyIvPjxwaWM6Y052UGljUHIvPjwvcGljOm52UGljUHI+PHBpYzpibGlwRmlsbD48YTpibGlw',
'IHI6ZW1iZWQ9IiR7Yy5rfSIvPjxhOnN0cmV0Y2g+PGE6ZmlsbFJlY3QvPjwvYTpzdHJldGNoPjwv',
'cGljOmJsaXBGaWxsPjxwaWM6c3BQcj48YTp4ZnJtPjxhOm9mZiB4PSIwIiB5PSIwIi8+PGE6ZXh0',
'IGN4PSIke2N4fSIgY3k9IiR7Y3l9Ii8+PC9hOnhmcm0+PGE6cHJzdEdlb20gcHJzdD0icmVjdCIv',
'PjwvcGljOnNwUHI+PC9waWM6cGljPjwvYTpncmFwaGljRGF0YT48L2E6Z3JhcGhpYz48L3dwOmlu',
'bGluZT48L3c6ZHJhd2luZz48L3c6cj48L3c6cD5gfTsKICBjb25zdCB0YWJsZT0oaGVhZHMscm93',
'cyx0YWxsKT0+YDx3OnRibD48dzp0YmxQcj4ke2VuPycnOic8dzpiaWRpVmlzdWFsLz4nfTx3OnRi',
'bFcgdzp3PSI1MDAwIiB3OnR5cGU9InBjdCIvPjx3OnRibEJvcmRlcnM+JHtib3JkZXJ9PC93OnRi',
'bEJvcmRlcnM+PC93OnRibFByPjx3OnRibEdyaWQ+JHtoZWFkcy5tYXAoKCk9PmA8dzpncmlkQ29s',
'IHc6dz0iJHtNYXRoLmZsb29yKDE1MDAwL2hlYWRzLmxlbmd0aCl9Ii8+YCkuam9pbignJyl9PC93',
'OnRibEdyaWQ+JHtbaGVhZHMsLi4uKHJvd3MubGVuZ3RoP3Jvd3M6W2hlYWRzLm1hcCgoXyxpKT0+',
'aT8nJzon2YTYpyDYqtmI2KzYryDYqNmK2KfZhtin2KonKV0pXS5tYXAoKHIsaSk9PmA8dzp0cj4k',
'e2k/KHRhbGw/Jzx3OnRyUHI+PHc6dHJIZWlnaHQgdzp2YWw9IjExMDAiIHc6aFJ1bGU9ImF0TGVh',
'c3QiLz48L3c6dHJQcj4nOicnKTonPHc6dHJQcj48dzp0YmxIZWFkZXIvPjwvdzp0clByPid9JHty',
'Lm1hcChjPT5gPHc6dGM+PHc6dGNQcj4ke2k/Jyc6Jzx3OnNoZCB3OnZhbD0iY2xlYXIiIHc6Zmls',
'bD0iRTdFOUVFIi8+J308L3c6dGNQcj4ke2MmJnR5cGVvZiBjPT09J29iamVjdCc/KGMuaz9waWMo',
'Yyk6Jzx3OnAvPicpOmA8dzpwPjx3OnBQcj4ke2JpZGl9PC93OnBQcj4ke3J1bihjLDE2LCFpKX08',
'L3c6cD5gfTwvdzp0Yz5gKS5qb2luKCcnKX08L3c6dHI+YCkuam9pbignJyl9PC93OnRibD5gOwog',
'IGxldCBsb2dvPScnLGZpbGVzPVtdOwogIGlmKGJyYW5kLmxvZ28pewogICAgY29uc3QgaW1nPW5l',
'dyBJbWFnZSgpO2ltZy5zcmM9YnJhbmQubG9nbzthd2FpdCBpbWcuZGVjb2RlKCk7CiAgICBjb25z',
'dCBjeT02NDAwMDAsY3g9TWF0aC5taW4oMjQwMDAwMCxNYXRoLnJvdW5kKGN5KmltZy53aWR0aC9p',
'bWcuaGVpZ2h0KSk7CiAgICBmaWxlcy5wdXNoKFsnd29yZC9tZWRpYS9sb2dvLnBuZycsVWludDhB',
'cnJheS5mcm9tKGF0b2IoYnJhbmQubG9nby5zcGxpdCgnLCcpWzFdKSxjPT5jLmNoYXJDb2RlQXQo',
'MCkpXSk7CiAgICBsb2dvPWA8dzpwPjx3OnI+PHc6ZHJhd2luZz48d3A6aW5saW5lPjx3cDpleHRl',
'bnQgY3g9IiR7Y3h9IiBjeT0iJHtjeX0iLz48d3A6ZG9jUHIgaWQ9IjEiIG5hbWU9ImxvZ28iLz48',
'YTpncmFwaGljPjxhOmdyYXBoaWNEYXRhIHVyaT0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9y',
'bWF0cy5vcmcvZHJhd2luZ21sLzIwMDYvcGljdHVyZSI+PHBpYzpwaWM+PHBpYzpudlBpY1ByPjxw',
'aWM6Y052UHIgaWQ9IjEiIG5hbWU9ImxvZ28ucG5nIi8+PHBpYzpjTnZQaWNQci8+PC9waWM6bnZQ',
'aWNQcj48cGljOmJsaXBGaWxsPjxhOmJsaXAgcjplbWJlZD0ickxvZ28iLz48YTpzdHJldGNoPjxh',
'OmZpbGxSZWN0Lz48L2E6c3RyZXRjaD48L3BpYzpibGlwRmlsbD48cGljOnNwUHI+PGE6eGZybT48',
'YTpvZmYgeD0iMCIgeT0iMCIvPjxhOmV4dCBjeD0iJHtjeH0iIGN5PSIke2N5fSIvPjwvYTp4ZnJt',
'PjxhOnByc3RHZW9tIHByc3Q9InJlY3QiLz48L3BpYzpzcFByPjwvcGljOnBpYz48L2E6Z3JhcGhp',
'Y0RhdGE+PC9hOmdyYXBoaWM+PC93cDppbmxpbmU+PC93OmRyYXdpbmc+PC93OnI+PC93OnA+YDsK',
'ICB9CiAgY29uc3QgYm9keT1sb2dvK3BhcmEoYnJhbmQuY29tcGFueSwzMix0cnVlKStwYXJhKFIu',
'dGl0bGUsMjgsdHJ1ZSkrcGFyYShSLnN1YikrUi5zZWN0aW9ucy5tYXAoKHMsaSk9PihzLnBiJiZp',
'Pyc8dzpwPjx3OnI+PHc6YnIgdzp0eXBlPSJwYWdlIi8+PC93OnI+PC93OnA+JzonJykrcGFyYShz',
'LmgsMjIsdHJ1ZSkrdGFibGUocy5oZWFkcyxzLnJvd3MpKyhzLnBsZWRnZT9wYXJhKHMucGxlZGdl',
'KTonJykrKHMuc2lnbj9wYXJhKCcnKStwYXJhKCcnKSt0YWJsZShzLnNpZ24sW3Muc2lnbi5tYXAo',
'KCk9PicgJyldLDEpOicnKSkuam9pbignJykrKFIuc2lnbi5sZW5ndGg/cGFyYSgnJykrcGFyYSgn',
'JykrdGFibGUoUi5zaWduLFtSLnNpZ24ubWFwKCgpPT4nICcpXSwxKTonJyk7CiAgY29uc3QgcmVs',
'cz0obGlzdCk9PmA8P3htbCB2ZXJzaW9uPSIxLjAiIGVuY29kaW5nPSJVVEYtOCIgc3RhbmRhbG9u',
'ZT0ieWVzIj8+PFJlbGF0aW9uc2hpcHMgeG1sbnM9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZv',
'cm1hdHMub3JnL3BhY2thZ2UvMjAwNi9yZWxhdGlvbnNoaXBzIj4ke2xpc3R9PC9SZWxhdGlvbnNo',
'aXBzPmA7CiAgaW1ncy5mb3JFYWNoKGM9PmZpbGVzLnB1c2goWyd3b3JkL21lZGlhLycrYy5rKycu',
'anBnJyxjLmJ5dGVzXSkpOwogIGZpbGVzLnVuc2hpZnQoWydbQ29udGVudF9UeXBlc10ueG1sJywn',
'PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/PjxU',
'eXBlcyB4bWxucz0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvcGFja2FnZS8y',
'MDA2L2NvbnRlbnQtdHlwZXMiPjxEZWZhdWx0IEV4dGVuc2lvbj0icmVscyIgQ29udGVudFR5cGU9',
'ImFwcGxpY2F0aW9uL3ZuZC5vcGVueG1sZm9ybWF0cy1wYWNrYWdlLnJlbGF0aW9uc2hpcHMreG1s',
'Ii8+PERlZmF1bHQgRXh0ZW5zaW9uPSJ4bWwiIENvbnRlbnRUeXBlPSJhcHBsaWNhdGlvbi94bWwi',
'Lz48RGVmYXVsdCBFeHRlbnNpb249InBuZyIgQ29udGVudFR5cGU9ImltYWdlL3BuZyIvPjxEZWZh',
'dWx0IEV4dGVuc2lvbj0ianBnIiBDb250ZW50VHlwZT0iaW1hZ2UvanBlZyIvPjxPdmVycmlkZSBQ',
'YXJ0TmFtZT0iL3dvcmQvZG9jdW1lbnQueG1sIiBDb250ZW50VHlwZT0iYXBwbGljYXRpb24vdm5k',
'Lm9wZW54bWxmb3JtYXRzLW9mZmljZWRvY3VtZW50LndvcmRwcm9jZXNzaW5nbWwuZG9jdW1lbnQu',
'bWFpbit4bWwiLz48L1R5cGVzPiddLAogICAgWydfcmVscy8ucmVscycscmVscygnPFJlbGF0aW9u',
'c2hpcCBJZD0icklkMSIgVHlwZT0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcv',
'b2ZmaWNlRG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNoaXBzL29mZmljZURvY3VtZW50IiBUYXJnZXQ9',
'IndvcmQvZG9jdW1lbnQueG1sIi8+JyldLAogICAgWyd3b3JkL19yZWxzL2RvY3VtZW50LnhtbC5y',
'ZWxzJyxyZWxzKGltZ3MubWFwKGM9PmA8UmVsYXRpb25zaGlwIElkPSIke2Mua30iIFR5cGU9IiR7',
'SH0uLi9vZmZpY2VEb2N1bWVudC8yMDA2L3JlbGF0aW9uc2hpcHMvaW1hZ2UiIFRhcmdldD0ibWVk',
'aWEvJHtjLmt9LmpwZyIvPmApLmpvaW4oJycpKyhicmFuZC5sb2dvPyc8UmVsYXRpb25zaGlwIElk',
'PSJyTG9nbyIgVHlwZT0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvb2ZmaWNl',
'RG9jdW1lbnQvMjAwNi9yZWxhdGlvbnNoaXBzL2ltYWdlIiBUYXJnZXQ9Im1lZGlhL2xvZ28ucG5n',
'Ii8+JzonJykpIF0sCiAgICBbJ3dvcmQvZG9jdW1lbnQueG1sJyxgPD94bWwgdmVyc2lvbj0iMS4w',
'IiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyI/Pjx3OmRvY3VtZW50IHhtbG5zOnc9',
'Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL3dvcmRwcm9jZXNzaW5nbWwvMjAw',
'Ni9tYWluIiB4bWxuczpyPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9vZmZp',
'Y2VEb2N1bWVudC8yMDA2L3JlbGF0aW9uc2hpcHMiIHhtbG5zOndwPSJodHRwOlwvXC9zY2hlbWFz',
'Lm9wZW54bWxmb3JtYXRzLm9yZy9kcmF3aW5nbWwvMjAwNi93b3JkcHJvY2Vzc2luZ0RyYXdpbmci',
'IHhtbG5zOmE9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL2RyYXdpbmdtbC8y',
'MDA2L21haW4iIHhtbG5zOnBpYz0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcv',
'ZHJhd2luZ21sLzIwMDYvcGljdHVyZSI+PHc6Ym9keT4ke2JvZHl9PHc6c2VjdFByPjx3OnBnU3og',
'dzp3PSIxNjgzOCIgdzpoPSIxMTkwNiIgdzpvcmllbnQ9ImxhbmRzY2FwZSIvPjx3OnBnTWFyIHc6',
'dG9wPSI3MjAiIHc6cmlnaHQ9IjcyMCIgdzpib3R0b209IjcyMCIgdzpsZWZ0PSI3MjAiIHc6aGVh',
'ZGVyPSIzNjAiIHc6Zm9vdGVyPSIzNjAiIHc6Z3V0dGVyPSIwIi8+JHtiaWRpfTwvdzpzZWN0UHI+',
'PC93OmJvZHk+PC93OmRvY3VtZW50PmBdKTsKICBzYXZlKGZuYW1lfHx1aS5wVHlwZSsnLScrKERB',
'VEVELmluY2x1ZGVzKHVpLnBUeXBlKT91aS5wTW9udGg6dG9kYXkoKSkrJy5kb2N4Jyx6aXAoZmls',
'ZXMpKTsKfQoKLyogLS0tLS0tLS0tLSBjdXN0b2R5IGZvcm1zIChtdWx0aS1pdGVtLCB3aXRoIHBo',
'b3RvcyBhbmQgc2lnbmF0dXJlcykgLS0tLS0tLS0tLSAqLwpjb25zdCBQSD17fSxQSFJFPS9eZGF0',
'YTppbWFnZVwvanBlZztiYXNlNjQsW0EtWmEtejAtOStcLz1dKyQvOwphc3luYyBmdW5jdGlvbiBw',
'dXRQaG90byhpZCxkYXRhKXsKICBQSFtpZF09ZGF0YTsKICBpZihHUylyZXR1cm4gY2FsbCgnc2F2',
'ZVBob3RvJyxbaWQsZGF0YV0pLnRoZW4oKCk9PnRydWUsZmFpbCk7CiAgaWYob25saW5lKXt0cnl7',
'YXdhaXQgZGIuZG9jKCdjcGhvdG9zLycraWQpLnNldCh7ZDpkYXRhfSk7cmV0dXJuIHRydWV9Y2F0',
'Y2goZSl7dG9hc3QoJ9ix2YHYuSDYp9mE2LXZiNix2Kkg2YTZhSDZitiq2YUuINiq2KPZg9ivINmF',
'2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE2KrYudiv2YrZhCcpO3Jl',
'dHVybiBmYWxzZX19CiAgdHJ5e2NvbnN0IG09SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRl',
'bSgnYmItY3BoJyl8fCd7fScpO21baWRdPWRhdGE7bG9jYWxTdG9yYWdlLnNldEl0ZW0oJ2JiLWNw',
'aCcsSlNPTi5zdHJpbmdpZnkobSkpO3JldHVybiB0cnVlfWNhdGNoKGUpe3RvYXN0KCfZhdiz2KfY',
'rdipINin2YTZhdiq2LXZgditINmF2YXYqtmE2KbYqdiMINin2YTYtdmI2LHYqSDZhNmFINiq2Y/Y',
'rdmB2LgnKTtyZXR1cm4gZmFsc2V9Cn0KYXN5bmMgZnVuY3Rpb24gZ2V0UGhvdG8oaWQpewogIGlm',
'KCFpZClyZXR1cm4nJztpZihQSFtpZF0pcmV0dXJuIFBIW2lkXTtsZXQgZD0nJzsKICB0cnl7aWYo',
'R1MpZD0oKGF3YWl0IGNhbGwoJ2dldFBob3RvcycsW1tpZF1dKSl8fHt9KVtpZF18fCcnO2Vsc2Ug',
'aWYob25saW5lKWQ9KGF3YWl0IGRiLmRvYygnY3Bob3Rvcy8nK2lkKS5nZXQoKSkuZGF0YSgpPy5k',
'fHwnJztlbHNlIGQ9SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItY3BoJyl8fCd7',
'fScpW2lkXXx8Jyd9Y2F0Y2goZSl7fQogIGlmKFBIUkUudGVzdChkKSYmZC5sZW5ndGg8PTYwMDAw',
'KVBIW2lkXT1kO3JldHVybiBQSFtpZF18fCcnOwp9CmNvbnN0IHBob3RvU21hbGw9ZmlsZT0+bmV3',
'IFByb21pc2UoKG9rLG5vKT0+e2NvbnN0IGltZz1uZXcgSW1hZ2UoKSx1cmw9VVJMLmNyZWF0ZU9i',
'amVjdFVSTChmaWxlKTsKICBpbWcub25sb2FkPSgpPT57bGV0IG1heD01MjAscT0uNzIsb3V0PScn',
'O2ZvcihsZXQgbj0wO248ODtuKyspe2NvbnN0IGs9TWF0aC5taW4oMSxtYXgvTWF0aC5tYXgoaW1n',
'LndpZHRoLGltZy5oZWlnaHQpKSxjPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2NhbnZhcycpO2Mu',
'd2lkdGg9TWF0aC5tYXgoMSxpbWcud2lkdGgqa3wwKTtjLmhlaWdodD1NYXRoLm1heCgxLGltZy5o',
'ZWlnaHQqa3wwKTtjb25zdCBnPWMuZ2V0Q29udGV4dCgnMmQnKTtnLmZpbGxTdHlsZT0nI2ZmZic7',
'Zy5maWxsUmVjdCgwLDAsYy53aWR0aCxjLmhlaWdodCk7Zy5kcmF3SW1hZ2UoaW1nLDAsMCxjLndp',
'ZHRoLGMuaGVpZ2h0KTtvdXQ9Yy50b0RhdGFVUkwoJ2ltYWdlL2pwZWcnLHEpO2lmKG91dC5sZW5n',
'dGg8PTQ0MDAwKWJyZWFrO21heD1tYXgqLjg1fDA7cT1NYXRoLm1heCguNCxxLS4wNil9VVJMLnJl',
'dm9rZU9iamVjdFVSTCh1cmwpO291dC5sZW5ndGg8PTQ4MDAwP29rKG91dCk6bm8oKX07CiAgaW1n',
'Lm9uZXJyb3I9KCk9PntVUkwucmV2b2tlT2JqZWN0VVJMKHVybCk7bm8oKX07aW1nLnNyYz11cmx9',
'KTsKbGV0IGNmPW51bGw7CmNvbnN0IGN1c3RObz0oKT0+J0NVLScrU3RyaW5nKE1hdGgubWF4KDAs',
'Li4uZXh0cmEuY3VzdC5tYXAoYz0+cGFyc2VJbnQoU3RyaW5nKGMubm8pLnJlcGxhY2UoL1xEL2cs',
'JycpKXx8MCkpKzEpLnBhZFN0YXJ0KDQsJzAnKTsKY29uc3QgY3VzdFN0YXRlPWM9Pntjb25zdCBu',
'PWMubGluZXMuZmlsdGVyKGw9PmwuYmFjaykubGVuZ3RoO3JldHVybiBuPT09MD8nb3Blbic6bj09',
'PWMubGluZXMubGVuZ3RoPydiYWNrJzoncGFydCd9Owpjb25zdCBDU1Q9e29wZW46WyfZgdmKINin',
'2YTYudmH2K/YqScsJ3dhcm4nXSxwYXJ0Olsn2LHYrNi5INis2LLYoScsJ3dhcm4nXSxiYWNrOlsn',
'2LHYrNi52Kog2YPZhNmH2KcnLCdvayddfTsKVklFV1MuY3VzdD0oKT0+YDxkaXYgY2xhc3M9ImNh',
'cmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206MTBweDtqdXN0aWZ5LWNv',
'bnRlbnQ6c3BhY2UtYmV0d2VlbiI+PHNwYW4gY2xhc3M9Im11dCI+2LPZhtivINmI2KfYrdivINmF',
'2YXZg9mGINmK2LbZhSDYo9i12YbYp9mBINmD2KrZitix2Iwg2YTZg9mEINi12YbZgSDYtdmI2LHY',
'qdiMINmI2YrYqti32KjYuSDZhNmE2KrZiNmC2YrYuS48L3NwYW4+PGJ1dHRvbiBjbGFzcz0iYnRu',
'IHByaSIgZGF0YS1hY3Q9Im5ld2N1c3QiPisg2LPZhtivINi52YfYr9ipINis2K/ZitivPC9idXR0',
'b24+PC9kaXY+JHt0YWJsZShbJ9ix2YLZhSDYp9mE2LPZhtivJywn2KfZhNiq2KfYsdmK2K4nLCfY',
'p9mE2YXYs9iq2YTZhScsJ9in2YTZhdmP2LPZhNmQ2ZHZhScsJ9i52K/YryDYp9mE2KjZhtmI2K8n',
'LCfYp9mE2K3Yp9mE2KknLCcnXSxbLi4uZXh0cmEuY3VzdF0uc29ydCgoYSxiKT0+U3RyaW5nKGIu',
'ZGF0ZSkubG9jYWxlQ29tcGFyZShhLmRhdGUpfHxTdHJpbmcoYi5ubykubG9jYWxlQ29tcGFyZShh',
'Lm5vKSkubWFwKGM9Pntjb25zdCBzPWN1c3RTdGF0ZShjKTtyZXR1cm4gYDx0cj48dGQ+JHtlc2Mo',
'Yy5ubyl9PC90ZD48dGQ+JHtlc2MoYy5kYXRlKX08L3RkPjx0ZD4ke2VzYyhjLndobyl9PC90ZD48',
'dGQ+JHtlc2MoYy5oYW5kKX08L3RkPjx0ZD4ke2MubGluZXMubGVuZ3RofTwvdGQ+PHRkPjxzcGFu',
'IGNsYXNzPSJwaWxsICR7Q1NUW3NdWzFdfSI+JHtDU1Rbc11bMF19PC9zcGFuPjwvdGQ+PHRkPjxi',
'dXR0b24gY2xhc3M9ImJ0biIgZGF0YS1jdmlldz0iJHtlc2MoYy5pZCl9Ij7Yudix2LYg2YjYt9io',
'2KfYudipPC9idXR0b24+PC90ZD48L3RyPmB9KS5qb2luKCcnKSwn2YTYpyDYqtmI2KzYryDYs9mG',
'2K/Yp9iqINi52YfYr9ipINio2LnYrycpfTwvZGl2PmA7CmNvbnN0IGxpbmVIdG1sPShsLGkpPT5g',
'PGRpdiBjbGFzcz0iY2FyZCIgc3R5bGU9Im1hcmdpbjoxMHB4IDA7cGFkZGluZzoxMnB4Ij48ZGl2',
'IGNsYXNzPSJmb3JtIj4ke2ZpZWxkKCduYW1lJywn2KfZhNij2K/Yp9ipIC8g2KfZhNi12YbZgScs',
'bC5uYW1lLCd0ZXh0JyxgcmVxdWlyZWQgZGF0YS1mPSJuYW1lIiBkYXRhLWk9IiR7aX0iYCl9JHtm',
'aWVsZCgnY29kZScsJ9in2YTZg9mI2K8nLGwuY29kZSwndGV4dCcsYGRhdGEtZj0iY29kZSIgZGF0',
'YS1pPSIke2l9ImApfSR7ZmllbGQoJ3NlcmlhbCcsJ9in2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZ',
'iicsbC5zZXJpYWwsJ3RleHQnLGBkYXRhLWY9InNlcmlhbCIgZGF0YS1pPSIke2l9ImApfSR7Zmll',
'bGQoJ3F0eScsJ9in2YTZg9mF2YrYqScsbC5xdHksJ251bWJlcicsYG1pbj0iMC4wMSIgc3RlcD0i',
'YW55IiBkYXRhLWY9InF0eSIgZGF0YS1pPSIke2l9ImApfTxsYWJlbD7Yp9mE2K3Yp9mE2Kk8c2Vs',
'ZWN0IGRhdGEtZj0iY29uZCIgZGF0YS1pPSIke2l9Ij4ke0NPTkRTLm1hcChjPT5gPG9wdGlvbiAk',
'e2wuY29uZD09PWM/J3NlbGVjdGVkJzonJ30+JHtjfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2Vs',
'ZWN0PjwvbGFiZWw+PC9kaXY+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHg7',
'YWxpZ24taXRlbXM6Y2VudGVyIj4ke1BIW2wucGhvdG9dP2A8aW1nIHNyYz0iJHtQSFtsLnBob3Rv',
'XX0iIGFsdD0iIiBzdHlsZT0iaGVpZ2h0OjY0cHg7Ym9yZGVyLXJhZGl1czo4cHg7Ym9yZGVyOjFw',
'eCBzb2xpZCB2YXIoLS1saW5lKSI+YDonPHNwYW4gY2xhc3M9Im11dCI+2YTYpyDYqtmI2KzYryDY',
'tdmI2LHYqTwvc3Bhbj4nfTxsYWJlbCBjbGFzcz0iYnRuICR7UEhbbC5waG90b10/Jyc6J3ByaSd9',
'IiBzdHlsZT0iZmxleDowIDAgYXV0bztmb250LXNpemU6MTNweCI+8J+TtyAke1BIW2wucGhvdG9d',
'PyfYqti62YrZitixINin2YTYtdmI2LHYqSc6J9i12YjZkdixINij2Ygg2KfYrtiq2LEg2LXZiNix',
'2KknfTxpbnB1dCB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGNhcHR1cmU9ImVudmlyb25t',
'ZW50IiBoaWRkZW4gZGF0YS1waG90bz0iJHtpfSI+PC9sYWJlbD4ke2NmLmxpbmVzLmxlbmd0aD4x',
'P2A8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBiYWQiIGRhdGEtcm1saW5lPSIke2l9',
'Ij7Yrdiw2YEg2KfZhNio2YbYrzwvYnV0dG9uPmA6Jyd9PC9kaXY+PC9kaXY+YDsKZnVuY3Rpb24g',
'ZHJhd0NGKCl7CiAgY29uc3QgZWw9ZG9jdW1lbnQuYWN0aXZlRWxlbWVudDsKICAkKCcjZGxnJyku',
'Y2xhc3NOYW1lPSd3aWRlJzsKICAkKCcjZGxnJykuaW5uZXJIVE1MPWA8Zm9ybSBpZD0iY3VzdEZv',
'cm0iPjxoMj7Ys9mG2K8g2LnZh9iv2Kkg2KzYr9mK2K88L2gyPjxkaXYgY2xhc3M9ImZvcm0iPjxs',
'YWJlbD7Yp9mE2YXYs9iq2YTZhTxpbnB1dCBkYXRhLWY9IndobyIgbGlzdD0icmN2IiB2YWx1ZT0i',
'JHtlc2MoY2Yud2hvKX0iIHJlcXVpcmVkIGF1dG9jb21wbGV0ZT0ib2ZmIj48L2xhYmVsPjxkYXRh',
'bGlzdCBpZD0icmN2Ij4ke1suLi5uZXcgU2V0KFsuLi5CQVNFLnBlb3BsZS5maWx0ZXIocD0+cFsz',
'XT09PSdFbGVjdHJpY2FsIFRlYW0nKS5tYXAocD0+cFsxXSksLi4uZXh0cmEuY3VzdC5tYXAoYz0+',
'Yy53aG8pXSldLm1hcChuPT5gPG9wdGlvbiB2YWx1ZT0iJHtlc2Mobil9Ij5gKS5qb2luKCcnKX08',
'L2RhdGFsaXN0PiR7cGVyc29uKCdoYW5kJywn2KfZhNmF2Y/Ys9mE2ZDZkdmFJywnV2FyZWhvdXNl',
'IFRlYW0nLGNmLmhhbmQpLnJlcGxhY2UoJzxzZWxlY3QgbmFtZT0iaGFuZCI+JywnPHNlbGVjdCBu',
'YW1lPSJoYW5kIiBkYXRhLWY9ImhhbmQiPicpfSR7ZmllbGQoJ2RhdGUnLCfYp9mE2KrYp9ix2YrY',
'ricsY2YuZGF0ZSwnZGF0ZScsJ3JlcXVpcmVkIGRhdGEtZj0iZGF0ZSInKX0ke2ZpZWxkKCdub3Rl',
'cycsJ9mF2YTYp9it2LjYp9iqJyxjZi5ub3RlcywndGV4dCcsJ2RhdGEtZj0ibm90ZXMiJyl9PC9k',
'aXY+JHtjZi5saW5lcy5tYXAobGluZUh0bWwpLmpvaW4oJycpfTxkaXYgY2xhc3M9InJvdyI+PGJ1',
'dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJhZGRsaW5lIj4rINil2LbY',
'p9mB2Kkg2KjZhtivPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4INin2YTY',
's9mG2K88L2J1dHRvbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS1hY3Q9',
'ImNsb3NlIj7YpdmE2LrYp9ihPC9idXR0b24+PC9kaXY+PC9mb3JtPmA7CiAgaWYoISQoJyNkbGcn',
'KS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsKfQphc3luYyBmdW5jdGlvbiB2aWV3Q3VzdChp',
'ZCl7CiAgY29uc3QgYz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWlkKTtpZighYylyZXR1cm47',
'CiAgYXdhaXQgUHJvbWlzZS5hbGwoYy5saW5lcy5tYXAobD0+Z2V0UGhvdG8obC5waG90bykpKTsK',
'ICBjb25zdCBzPWN1c3RTdGF0ZShjKTsKICAkKCcjZGxnJykuY2xhc3NOYW1lPSd3aWRlJzsKICAk',
'KCcjZGxnJykuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRl',
'bnQ6c3BhY2UtYmV0d2VlbjttYXJnaW4tYm90dG9tOjhweCI+PGgyPiR7ZXNjKGMubm8pfSA8c3Bh',
'biBjbGFzcz0icGlsbCAke0NTVFtzXVsxXX0iPiR7Q1NUW3NdWzBdfTwvc3Bhbj48L2gyPjxidXR0',
'b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7Ypdi62YTYp9mCPC9idXR0b24+PC9kaXY+',
'PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4Ij4ke3dpbmRvdy5jbGF1',
'ZGU/Jyc6YDxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtY3ByaW50PSIke2VzYyhpZCl9Ij7Y',
't9io2KfYudipINmE2YTYqtmI2YLZiti5PC9idXR0b24+YH08YnV0dG9uIGNsYXNzPSJidG4gJHt3',
'aW5kb3cuY2xhdWRlPydwcmknOicnfSIgZGF0YS1jd29yZD0iJHtlc2MoaWQpfSI+2KrZhtiy2YrZ',
'hCBXb3JkPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWNjb3B5PSIxIj7Zhtiz2K4g',
'2YTZhNi12YLZhyDZgdmKIFdvcmQ8L2J1dHRvbj48L2Rpdj4ke3BhcGVyKGN1c3RSZXBvcnQoYykp',
'fTxoMz7Yqtiz2KzZitmEINin2YTYpdix2KzYp9i5PC9oMz4ke3RhYmxlKFsn2KfZhNio2YbYrycs',
'J9in2YTYrdin2YTYqScsJyddLGMubGluZXMubWFwKChsLGkpPT5gPHRyPjx0ZD48YmRpPiR7ZXNj',
'KGwubmFtZSl9PC9iZGk+IDxzcGFuIGNsYXNzPSJtdXQiPiR7ZXNjKGwuc2VyaWFsKX08L3NwYW4+',
'PC90ZD48dGQ+JHtsLmJhY2s/J9ix2KzYuSAnK2VzYyhsLmJhY2spOifZgdmKINin2YTYudmH2K/Y',
'qSd9PC90ZD48dGQ+JHtsLmJhY2s/Jyc6YDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1jYmFjaz0i',
'JHtlc2MoaWQpfXwke2l9Ij7Yqtiz2KzZitmEINin2YTYpdix2KzYp9i5PC9idXR0b24+YH08L3Rk',
'PjwvdHI+YCkuam9pbignJykpfTxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6MTBw',
'eCI+PGJ1dHRvbiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1jZGVsPSIke2VzYyhpZCl9Ij7Yrdiw2YEg',
'2KfZhNiz2YbYrzwvYnV0dG9uPjwvZGl2PmA7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcn',
'KS5zaG93TW9kYWwoKTsKfQpjb25zdCBjdXN0UmVwb3J0PWM9Pih7dGl0bGU6J9iz2YbYryDYqtiz',
'2YTZitmFINi52YfYr9ipINi02K7YtdmK2KknLHN1Yjon2LHZgtmFICcrYy5ubysnIMK3ICcrYy5k',
'YXRlLHNlY3Rpb25zOlsKICB7aDon2KjZitin2YbYp9iqINin2YTYs9mG2K8nLGhlYWRzOlsn2KfZ',
'hNmF2LPYqtmE2YUnLCfYp9mE2YXZj9iz2YTZkNmR2YUnLCfYp9mE2KrYp9ix2YrYricsJ9ix2YLZ',
'hSDYp9mE2LPZhtivJywn2YXZhNin2K3YuNin2KonXSxyb3dzOltbYy53aG8sYy5oYW5kLGMuZGF0',
'ZSxjLm5vLGMubm90ZXN8fCcnXV19LAogIHtoOifYqNmG2YjYryDYp9mE2LnZh9iv2KknLGhlYWRz',
'Olsn2YUnLCfYp9mE2KPYr9in2KkgLyDYp9mE2LXZhtmBJywn2KfZhNmD2YjYrycsJ9in2YTYsdmC',
'2YUg2KfZhNiq2LPZhNiz2YTZiicsJ9in2YTZg9mF2YrYqScsJ9in2YTYrdin2YTYqScsJ9in2YTY',
'tdmI2LHYqSddLHJvd3M6Yy5saW5lcy5tYXAoKGwsaSk9PltpKzEsbC5uYW1lLGwuY29kZSxsLnNl',
'cmlhbCxsLnF0eSxsLmNvbmQse2ltZzpQSFtsLnBob3RvXXx8Jyd9XSksCiAgIHBsZWRnZTon2KPZ',
'gtixINij2YbYpyAnK2Mud2hvKycg2KjYp9iz2KrZhNin2YUg2KfZhNij2K/ZiNin2Kog2YjYp9mE',
'2YXYudiv2KfYqiDYp9mE2YXYqNmK2YbYqSDYo9i52YTYp9mHINmI2LXZiNix2YfYpyDYp9mE2YXY',
'sdmB2YLYqSDYqNit2KfZhNiq2YfYpyDYp9mE2YXZiNi22K3YqdiMINmI2KPYqti52YfYryDYqNin',
'2YTZhdit2KfZgdi42Kkg2LnZhNmK2YfYpyDZiNil2LnYp9iv2KrZh9inINi52YbYryDYp9mE2LfZ',
'hNioINij2Ygg2LnZhtivINin2YbYqtmH2KfYoSDYp9mE2LnZhdmE2Iwg2YjYo9iq2K3ZhdmEINmF',
'2LPYpNmI2YTZitipINmB2YLYr9mH2Kcg2KPZiCDYqtmE2YHZh9inLicsCiAgIHNpZ246WyfYp9mE',
'2YXYs9iq2YTZhTogJytjLndobysnIOKAlCDYp9mE2KrZiNmC2YrYuScsJ9in2YTZhdmP2LPZhNmQ',
'2ZHZhTogJytjLmhhbmQrJyDigJQg2KfZhNiq2YjZgtmK2LknLCfYo9mF2YrZhiDYp9mE2YXYrtiy',
'2YYnXX1dLHNpZ246W119KTsKYXN5bmMgZnVuY3Rpb24gc2F2ZUNGKGYsYnRuKXsKICBjb25zdCBM',
'PWNmLmxpbmVzLm1hcChsPT4oey4uLmwsbmFtZTpsLm5hbWUudHJpbSgpLHF0eTpudW0obC5xdHkp',
'fHwxfSkpOwogIGlmKCFjZi53aG8udHJpbSgpKXJldHVybiB0b2FzdCgn2KfZg9iq2Kgg2KfYs9mF',
'INin2YTZhdiz2KrZhNmFJyk7aWYoIWNmLmhhbmQpcmV0dXJuIHRvYXN0KCfYp9iu2KrYsSDYp9mE',
'2YXZj9iz2YTZkNmR2YUnKTsKICBpZihMLnNvbWUobD0+IWwubmFtZSkpcmV0dXJuIHRvYXN0KCfY',
'p9mD2KrYqCDYp9iz2YUg2YPZhCDYqNmG2K8nKTsKICBpZihMLnNvbWUobD0+IWwucGhvdG8pKXJl',
'dHVybiB0b2FzdCgn2YTYp9iy2YUg2LXZiNix2Kkg2YTZg9mEINio2YbYrycpOwogIGJ0bi5kaXNh',
'YmxlZD10cnVlO3VpLndobz1jZi5oYW5kO2tlZXAoKTsKICBmb3IoY29uc3QgbCBvZiBMKWlmKGwu',
'aXNuZXcmJiFhd2FpdCBwdXRQaG90byhsLnBob3RvLFBIW2wucGhvdG9dKSl7YnRuLmRpc2FibGVk',
'PWZhbHNlO3JldHVybn0KICBjb25zdCBkb2M9e25vOmN1c3RObygpLGRhdGU6Y2YuZGF0ZSx3aG86',
'Y2Yud2hvLnRyaW0oKSxoYW5kOmNmLmhhbmQsbm90ZXM6Y2Yubm90ZXMudHJpbSgpLGxpbmVzOkwu',
'bWFwKGw9Pih7bmFtZTpsLm5hbWUsY29kZTpsLmNvZGUudHJpbSgpLHNlcmlhbDpsLnNlcmlhbC50',
'cmltKCkscXR5OmwucXR5LGNvbmQ6bC5jb25kLHBob3RvOmwucGhvdG8sYmFjazonJ30pKSxhdDpE',
'YXRlLm5vdygpfTsKICBpZihhd2FpdCB3cml0ZSgnY3VzdCcsdWlkKCdjJyksZG9jKSl7JCgnI2Rs',
'ZycpLmNsb3NlKCk7Y2Y9bnVsbDtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYrdmB2Lgg2KfZhNiz2YbY',
'ryAnK2RvYy5ubyl9ZWxzZSBidG4uZGlzYWJsZWQ9ZmFsc2U7Cn0KCi8qIC0tLS0tLS0tLS0gcHJl',
'dmlvdXMgeWVhcnMgLS0tLS0tLS0tLSAqLwpmdW5jdGlvbiBwYXJzZUNTVih0KXtjb25zdCByb3dz',
'PVtdO2xldCByPVtdLGM9JycscT1mYWxzZTt0PXQucmVwbGFjZSgvXlx1ZmVmZi8sJycpO2Zvcihs',
'ZXQgaT0wO2k8dC5sZW5ndGg7aSsrKXtjb25zdCBjaD10W2ldO2lmKHEpe2lmKGNoPT09JyInKXtp',
'Zih0W2krMV09PT0nIicpe2MrPSciJztpKyt9ZWxzZSBxPWZhbHNlfWVsc2UgYys9Y2h9ZWxzZSBp',
'ZihjaD09PSciJylxPXRydWU7ZWxzZSBpZihjaD09PScsJ3x8Y2g9PT0nOyd8fGNoPT09J1x0Jyl7',
'ci5wdXNoKGMpO2M9Jyd9ZWxzZSBpZihjaD09PSdcbid8fGNoPT09J1xyJyl7aWYoY2g9PT0nXHIn',
'JiZ0W2krMV09PT0nXG4nKWkrKztyLnB1c2goYyk7Yz0nJztpZihyLnNvbWUoeD0+eCE9PScnKSly',
'b3dzLnB1c2gocik7cj1bXX1lbHNlIGMrPWNofXIucHVzaChjKTtpZihyLnNvbWUoeD0+eCE9PScn',
'KSlyb3dzLnB1c2gocik7cmV0dXJuIHJvd3N9CmNvbnN0IHBkYXRlPXY9Pnt2PVN0cmluZyh2Pz8n',
'JykudHJpbSgpO2xldCBtO2lmKC9eXGR7NH0tXGR7Mn0tXGR7Mn0vLnRlc3QodikpcmV0dXJuIHYu',
'c2xpY2UoMCwxMCk7aWYobT12Lm1hdGNoKC9eKFxkezEsMn0pW1wvXC0uXShcZHsxLDJ9KVtcL1wt',
'Ll0oXGR7NH0pLykpcmV0dXJuIG1bM10rJy0nK21bMl0ucGFkU3RhcnQoMiwnMCcpKyctJyttWzFd',
'LnBhZFN0YXJ0KDIsJzAnKTtpZigvXlxkezV9JC8udGVzdCh2KSlyZXR1cm4gbmV3IERhdGUoRGF0',
'ZS5VVEMoMTg5OSwxMSwzMCkrdio4NjRlNSkudG9JU09TdHJpbmcoKS5zbGljZSgwLDEwKTtyZXR1',
'cm4nJ307CmFzeW5jIGZ1bmN0aW9uIHBlcnNpc3RQYXN0KCl7CiAgaWYoIW9ubGluZSl7dHJ5e2xv',
'Y2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1wYXN0JyxKU09OLnN0cmluZ2lmeShwYXN0RG9jcykpO3Jl',
'dHVybiB0cnVlfWNhdGNoKGUpe3RvYXN0KCfZhdiz2KfYrdipINin2YTZhdiq2LXZgditINmF2YXY',
'qtmE2KbYqdiMINin2YTYs9mG2Kkg2YTZhSDYqtmP2K3Zgdi4Jyk7cmV0dXJuIGZhbHNlfX1yZXR1',
'cm4gdHJ1ZX0KYXN5bmMgZnVuY3Rpb24gaW1wb3J0UGFzdChmaWxlKXsKICBpZihHUylyZXR1cm4g',
'dG9hc3QoJ9mB2Yog2YjYtti5INin2YTYtNmK2Ko6INij2LbZgSDYqtin2KggSGlzdG9yeV8yMDI1',
'INio2YbZgdizINiq2LHYqtmK2Kgg2KPYudmF2K/YqSBIaXN0b3J5XzIwMjYg2YjZh9mK2LjZh9ix',
'INiq2YTZgtin2KbZitmL2KcnKTsKICBjb25zdCByb3dzPXBhcnNlQ1NWKGF3YWl0IGZpbGUudGV4',
'dCgpKTtpZihyb3dzLmxlbmd0aDwyKXJldHVybiB0b2FzdCgn2KfZhNmF2YTZgSDZgdin2LbZiicp',
'OwogIGNvbnN0IEg9cm93c1swXS5tYXAoeD0+eC50b0xvd2VyQ2FzZSgpLnRyaW0oKSksaXg9cmU9',
'PkguZmluZEluZGV4KGg9PnJlLnRlc3QoaCkpOwogIGNvbnN0IGM9e3doOml4KC93YXJlaG91c2V8',
'2KfZhNmF2K7YstmGLyksZGF0ZTppeCgvZGF0ZXzYp9mE2KrYp9ix2YrYri8pLHR5cGU6aXgoL2V2',
'ZW50fHR5cGV82KfZhNit2LHZg9ipfNmG2YjYuS8pLGl0ZW06aXgoL2l0ZW0gaWR82LHZgtmFINin',
'2YTYqti52LHZitmBLyk+PTA/aXgoL2l0ZW0gaWR82LHZgtmFINin2YTYqti52LHZitmBLyk6aXgo',
'L2l0ZW0gY29kZXzZg9mI2K98XmlkJHzYp9mE2LXZhtmBLykscXR5Oml4KC9xdHl8cXVhbnRpdHl8',
'2KfZhNmD2YXZitipLykscmVmOml4KC9yZWZ82KfZhNil2LDZhi8pLGxvYzppeCgvbG9jYXRpb258',
'2KfZhNmF2YjZgti5Lyksc2VyaWFsOml4KC9zZXJpYWx82KfZhNiz2YrYsdmK2KfZhHzYp9mE2KrY',
's9mE2LPZhNmKLyl9OwogIGlmKGMuZGF0ZTwwfHxjLml0ZW08MHx8Yy5xdHk8MHx8Yy50eXBlPDAp',
'cmV0dXJuIHRvYXN0KCfYp9mE2YXZhNmBINmE2KfYstmFINmK2K3YqtmI2Yog2KPYudmF2K/YqTog',
'2KfZhNiq2KfYsdmK2K4g2YjYp9mE2K3YsdmD2Kkg2YjYp9mE2LXZhtmBINmI2KfZhNmD2YXZitip',
'Jyk7CiAgY29uc3QgYnk9e307bGV0IHNraXBwZWQ9MDsKICBmb3IoY29uc3QgciBvZiByb3dzLnNs',
'aWNlKDEpKXtjb25zdCBkPXBkYXRlKHJbYy5kYXRlXSkscmF3PVN0cmluZyhyW2MuaXRlbV0/Pycn',
'KS50cmltKCkscT1udW0ocltjLnF0eV0pO2lmKCFkfHwhcmF3fHwhcSl7c2tpcHBlZCsrO2NvbnRp',
'bnVlfQogICAgY29uc3QgeT1kLnNsaWNlKDAsNCk7aWYoeT49JzIwMjYnKXtza2lwcGVkKys7Y29u',
'dGludWV9CiAgICBjb25zdCBpdD1maW5kSXRlbShyYXcpLHRwPVN0cmluZyhyW2MudHlwZV0/Pycn',
'KS50cmltKCksa2V5PU9iamVjdC5rZXlzKFRZUEVTKS5maW5kKGs9PmsudG9Mb3dlckNhc2UoKT09',
'PXRwLnRvTG93ZXJDYXNlKCkpfHx0cCxnPWs9PmNba10+PTA/U3RyaW5nKHJbY1trXV0/PycnKS50',
'cmltKCk6Jyc7CiAgICAoYnlbeV18fChieVt5XT1bXSkpLnB1c2goW2coJ3doJykudG9VcHBlckNh',
'c2UoKSxkLGtleSxpdD9pdC5pZDpyYXcscSxnKCdyZWYnKSxnKCdsb2MnKSxnKCdzZXJpYWwnKV0p',
'fQogIGNvbnN0IHllYXJzPU9iamVjdC5rZXlzKGJ5KTtpZigheWVhcnMubGVuZ3RoKXJldHVybiB0',
'b2FzdCgn2YXYpyDZgdmK2LQg2LXZgdmI2YEg2LXYp9mE2K3YqS4g2KfZhNiq2YjYp9ix2YrYriDZ',
'hNin2LLZhSDYqtmD2YjZhiDZgtio2YQgMjAyNicrKHNraXBwZWQ/JyAo2KfYqtis2KfZh9mEICcr',
'c2tpcHBlZCsnINi12YEpJzonJykpOwogIGNvbnN0IG9sZD1wYXN0RG9jcy5maWx0ZXIoZD0+eWVh',
'cnMuaW5jbHVkZXMoU3RyaW5nKGQueWVhcikpKSxuZXU9W107CiAgZm9yKGNvbnN0IHkgb2YgeWVh',
'cnMpZm9yKGxldCBrPTA7ayozMDA8YnlbeV0ubGVuZ3RoO2srKyluZXUucHVzaCh7aWQ6J3AnK3kr',
'J18nK2sseWVhcjoreSxyb3dzOmJ5W3ldLnNsaWNlKGsqMzAwLGsqMzAwKzMwMCl9KTsKICBpZihv',
'bmxpbmUpe3RyeXtmb3IoY29uc3QgZCBvZiBvbGQpYXdhaXQgZGIuZG9jKCdwYXN0LycrZC5pZCku',
'ZGVsZXRlKCk7Zm9yKGNvbnN0IGQgb2YgbmV1KXtjb25zdCB4PXsuLi5kfTtkZWxldGUgeC5pZDth',
'd2FpdCBkYi5kb2MoJ3Bhc3QvJytkLmlkKS5zZXQoeCl9fWNhdGNoKGUpe3JldHVybiB0b2FzdCgn',
'2KfZhNit2YHYuCDZhNmFINmK2KrZhS4g2KrYo9mD2K8g2YXZhiDYp9mE2KfYqti12KfZhCDZiNmF',
'2YYg2LXZhNin2K3ZitipINin2YTYqti52K/ZitmEJyl9fQogIHBhc3REb2NzPVsuLi5wYXN0RG9j',
'cy5maWx0ZXIoZD0+IW9sZC5pbmNsdWRlcyhkKSksLi4ubmV1XTsKICBpZighYXdhaXQgcGVyc2lz',
'dFBhc3QoKSlyZXR1cm47CiAgY29tcHV0ZSgpO3JlbmRlcigpO3RvYXN0KCfYqtmFINin2LPYqtmK',
'2LHYp9ivICcreWVhcnMuam9pbign2IwgJykrKHNraXBwZWQ/JyAo2KfYqtis2KfZh9mEICcrc2tp',
'cHBlZCsnINi12YEg2LrZitixINi12KfZhNitKSc6JycpKTsKfQphc3luYyBmdW5jdGlvbiBkZWxQ',
'YXN0KHkpewogIGNvbnN0IGRlbD1wYXN0RG9jcy5maWx0ZXIoZD0+U3RyaW5nKGQueWVhcik9PT1T',
'dHJpbmcoeSkpOwogIGlmKG9ubGluZSl7dHJ5e2Zvcihjb25zdCBkIG9mIGRlbClhd2FpdCBkYi5k',
'b2MoJ3Bhc3QvJytkLmlkKS5kZWxldGUoKX1jYXRjaChlKXtyZXR1cm4gdG9hc3QoJ9in2YTYrdiw',
'2YEg2YTZhSDZitiq2YUnKX19CiAgcGFzdERvY3M9cGFzdERvY3MuZmlsdGVyKGQ9PiFkZWwuaW5j',
'bHVkZXMoZCkpO2F3YWl0IHBlcnNpc3RQYXN0KCk7Y29tcHV0ZSgpO3JlbmRlcigpOwp9CmNvbnN0',
'IHBhc3RZZWFycz0oKT0+e2NvbnN0IG09e307UEFTVC5mb3JFYWNoKHg9Pntjb25zdCB5PVN0cmlu',
'Zyh4LmRhdGUpLnNsaWNlKDAsNCk7bVt5XT0obVt5XXx8MCkrMX0pO3JldHVybiBtfTsKCi8qIC0t',
'LS0tLS0tLS0gY29tcGFueSBzZXR0aW5ncyAtLS0tLS0tLS0tICovCmFzeW5jIGZ1bmN0aW9uIHNh',
'dmVCcmFuZChkKXsKICBpZih3aW5kb3cuQkJVJiYhQkJVLmNhbignYWRtaW4nKSYmdHlwZW9mIGQu',
'dXNlcnM9PT0nc3RyaW5nJyYmIUJCVS5zZWxmUGluKGQudXNlcnMpKXJldHVybiBmYWxzZTsKICBj',
'b25zdCBkb2M9e2NvbXBhbnk6ZC5jb21wYW55fHxERUZCUkFORC5jb21wYW55LHRpdGxlOmQudGl0',
'bGV8fERFRkJSQU5ELnRpdGxlLGxvZ286bG9nb09rKGQubG9nbykscHJlZnM6dHlwZW9mIGQucHJl',
'ZnM9PT0nc3RyaW5nJz9kLnByZWZzLnNsaWNlKDAsNDUwMDApOmJyYW5kLnByZWZzLHVzZXJzOnR5',
'cGVvZiBkLnVzZXJzPT09J3N0cmluZyc/ZC51c2Vycy5zbGljZSgwLDQwMDAwKTpicmFuZC51c2Vy',
'c307CiAgaWYoR1Mpe2NvbnN0IGc9ey4uLmRvY307aWYodHlwZW9mIGQudXNlcnMhPT0nc3RyaW5n',
'JylkZWxldGUgZy51c2VycztpZih0eXBlb2YgZC5wcmVmcyE9PSdzdHJpbmcnKWRlbGV0ZSBnLnBy',
'ZWZzO3JldHVybiBzaGVldE9wKCdzYXZlQnJhbmQnLFtnXSl9CiAgaWYob25saW5lKXt0cnl7YXdh',
'aXQgZGIuZG9jKCdzZXR0aW5ncy9icmFuZCcpLnNldChkb2MpO3NldEJyYW5kKGRvYyk7cmV0dXJu',
'IHRydWV9Y2F0Y2goZSl7dG9hc3QoJ9in2YTYrdmB2Lgg2YTZhSDZitiq2YUuINiq2KPZg9ivINmF',
'2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE2KrYudiv2YrZhCcpO3Jl',
'dHVybiBmYWxzZX19CiAgdHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKCdiYi1icmFuZCcsSlNPTi5z',
'dHJpbmdpZnkoZG9jKSl9Y2F0Y2goZSl7dG9hc3QoJ9mF2LPYp9it2Kkg2KfZhNmF2KrYtdmB2K0g',
'2YXZhdiq2YTYptip2Iwg2KfZhNiq2LrZitmK2LEg2YTZhSDZitmP2K3Zgdi4Jyk7cmV0dXJuIGZh',
'bHNlfQogIHNldEJyYW5kKGRvYyk7cmV0dXJuIHRydWU7Cn0KZnVuY3Rpb24gbG9hZExvZ28oZmls',
'ZSl7CiAgY29uc3QgaW1nPW5ldyBJbWFnZSgpLHVybD1VUkwuY3JlYXRlT2JqZWN0VVJMKGZpbGUp',
'OwogIGltZy5vbmxvYWQ9YXN5bmMoKT0+e2xldCBtYXg9MzIwLG91dD0nJztkb3tjb25zdCBrPU1h',
'dGgubWluKDEsbWF4L01hdGgubWF4KGltZy53aWR0aHx8bWF4LGltZy5oZWlnaHR8fG1heCkpLGM9',
'ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnY2FudmFzJyk7Yy53aWR0aD1NYXRoLm1heCgxLChpbWcu',
'd2lkdGh8fG1heCkqa3wwKTtjLmhlaWdodD1NYXRoLm1heCgxLChpbWcuaGVpZ2h0fHxtYXgpKmt8',
'MCk7Yy5nZXRDb250ZXh0KCcyZCcpLmRyYXdJbWFnZShpbWcsMCwwLGMud2lkdGgsYy5oZWlnaHQp',
'O291dD1jLnRvRGF0YVVSTCgnaW1hZ2UvcG5nJyk7bWF4PW1heCouNzV8MH13aGlsZShvdXQubGVu',
'Z3RoPjQ1MDAwJiZtYXg+NDApO1VSTC5yZXZva2VPYmplY3RVUkwodXJsKTsKICAgIGNvbnN0IGY9',
'JCgnI2JyYW5kRm9ybScpLHY9Zj9PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGYpKTpi',
'cmFuZDsKICAgIGlmKGF3YWl0IHNhdmVCcmFuZCh7Y29tcGFueTp2LmNvbXBhbnksdGl0bGU6di50',
'aXRsZSxsb2dvOm91dH0pKXtkaXJ0eT1mYWxzZTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYrdmB2Lgg',
'2KfZhNmE2YjYrNmIJyl9fTsKICBpbWcub25lcnJvcj0oKT0+dG9hc3QoJ9iq2LnYsNixINmB2KrY',
'rSDYp9mE2LXZiNix2KknKTtpbWcuc3JjPXVybDsKfQpWSUVXUy5zZXR0aW5ncz0oKT0+YCR7d2lu',
'ZG93LkJCVT9CQlUuaHRtbCgpOicnfSR7d2luZG93LkJCUD9CQlAuaHRtbCgpOicnfTxkaXYgY2xh',
'c3M9ImNhcmQiIHN0eWxlPSJtYXgtd2lkdGg6NjQwcHg7bWFyZ2luLWJvdHRvbToxNHB4Ij48aDI+',
'2KfZhNiz2YbZiNin2Kog2KfZhNiz2KfYqNmC2Kk8L2gyPjxwIGNsYXNzPSJtdXQiPtiz2YbYqSAy',
'MDI2INmF2K/Zhdis2KkuINiq2YLYr9ixINiq2LbZitmBINiz2YbZiNin2Kog2YLYqNmE2YfYpyDZ',
'hNiq2LjZh9ixINmB2Yog2KfZhNmE2YjYrdipINmI2KrZgtix2YrYsSDYp9mE2KfYs9iq2YfZhNin',
'2YMg2YjYp9mE2LPYrNmEINmI2KrZgtin2LHZitixINin2YTYrdix2YPYp9iqLiR7R1M/JyDZgdmK',
'INmI2LbYuSDYp9mE2LTZitiqOiDYo9i22YEg2KrYp9ioIEhpc3RvcnlfMjAyNSDYqNmG2YHYsyDY',
'qtix2KrZitioINij2LnZhdiv2KkgSGlzdG9yeV8yMDI2Lic6Jyd9PC9wPjx1bCBjbGFzcz0ibGlz',
'dCI+JHtPYmplY3QuZW50cmllcyhwYXN0WWVhcnMoKSkuc29ydCgpLm1hcCgoW3ksbl0pPT5gPGxp',
'PjxzcGFuPiR7eX06ICR7bn0g2K3YsdmD2Kk8L3NwYW4+JHtHUz8nJzpgPGJ1dHRvbiBjbGFzcz0i',
'YnRuIGJhZCIgZGF0YS1kZWx5ZWFyPSIke3l9Ij7Yrdiw2YE8L2J1dHRvbj5gfTwvbGk+YCkuam9p',
'bignJyl8fCc8bGkgY2xhc3M9Im11dCI+2YTYpyDYqtmI2KzYryDYs9mG2YjYp9iqINiz2KfYqNmC',
'2Kkg2KjYudivPC9saT4nfTwvdWw+JHtHUz8nJzonPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFy',
'Z2luLXRvcDo4cHgiPjxsYWJlbCBjbGFzcz0iYnRuIHByaSIgc3R5bGU9ImZsZXg6MCAwIGF1dG87',
'Y29sb3I6dmFyKC0tYWNjZmcpO2ZvbnQtc2l6ZToxNHB4Ij7Yp9iz2KrZitix2KfYryDYs9mG2Kkg',
'2YXZhiDZhdmE2YEgQ1NWPGlucHV0IGlkPSJwYXN0RmlsZSIgdHlwZT0iZmlsZSIgYWNjZXB0PSIu',
'Y3N2LHRleHQvY3N2IiBoaWRkZW4+PC9sYWJlbD48L2Rpdj48cCBjbGFzcz0ibXV0Ij7Yp9mE2KPY',
'udmF2K/YqSDYp9mE2YXYt9mE2YjYqNipOiBEYXRlINij2Ygg2KfZhNiq2KfYsdmK2K7YjCBFdmVu',
'dCDYo9mIIFR5cGXYjCBJdGVtIElEINij2YggSXRlbSBDb2Rl2IwgUXR5LiDZiNin2K7YqtmK2KfY',
'sdmKOiBXYXJlaG91c2Ug2YhSZWYg2YhMb2NhdGlvbiDZiFNlcmlhbC4g2KfZhNiz2YbZiNin2Kog',
'2KfZhNiz2KfYqNmC2Kkg2YTZhNmF2LnZhNmI2YXYp9iqINmI2KfZhNiq2YLYp9ix2YrYsSDZgdmC',
'2Lcg2YjZhNinINiq2LrZitixINin2YTYo9ix2LXYr9ipLjwvcD4nfTwvZGl2Pgo8ZGl2IGNsYXNz',
'PSJjYXJkIiBzdHlsZT0ibWF4LXdpZHRoOjY0MHB4Ij48Zm9ybSBpZD0iYnJhbmRGb3JtIiBjbGFz',
'cz0iZm9ybSI+JHtmaWVsZCgnY29tcGFueScsJ9in2LPZhSDYp9mE2LTYsdmD2KknLGJyYW5kLmNv',
'bXBhbnksJ3RleHQnLCdyZXF1aXJlZCBtYXhsZW5ndGg9IjgwIicpfSR7ZmllbGQoJ3RpdGxlJywn',
'2KfYs9mFINin2YTYqNix2YbYp9mF2KwnLGJyYW5kLnRpdGxlLCd0ZXh0JywncmVxdWlyZWQgbWF4',
'bGVuZ3RoPSI0MCInKX08YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7YrdmB2Lg8L2J1dHRvbj48L2Zv',
'cm0+PC9kaXY+CjxkaXYgY2xhc3M9ImNhcmQiIHN0eWxlPSJtYXgtd2lkdGg6NjQwcHg7bWFyZ2lu',
'LXRvcDoxNHB4Ij48aDI+2YTZiNis2Ygg2KfZhNi02LHZg9ipPC9oMj4ke2JyYW5kLmxvZ28/YDxw',
'PjxpbWcgc3JjPSIke2JyYW5kLmxvZ299IiBhbHQ9ImxvZ28iIHN0eWxlPSJtYXgtaGVpZ2h0OjEx',
'MHB4O2JhY2tncm91bmQ6I2ZmZjtwYWRkaW5nOjhweDtib3JkZXItcmFkaXVzOjEwcHgiPjwvcD5g',
'Oic8cCBjbGFzcz0ibXV0Ij7ZhNmFINmK2KrZhSDYsdmB2Lkg2YTZiNis2Ygg2KjYudivLjwvcD4n',
'fTxkaXYgY2xhc3M9InJvdyI+PGxhYmVsIGNsYXNzPSJidG4gcHJpIiBzdHlsZT0iZmxleDowIDAg',
'YXV0bztjb2xvcjp2YXIoLS1hY2NmZyk7Zm9udC1zaXplOjE0cHgiPtin2K7YqtmK2KfYsSDYtdmI',
'2LHYqSDYp9mE2YTZiNis2Yg8aW5wdXQgaWQ9ImxvZ29GaWxlIiB0eXBlPSJmaWxlIiBhY2NlcHQ9',
'ImltYWdlLyoiIGhpZGRlbj48L2xhYmVsPiR7YnJhbmQubG9nbz8nPGJ1dHRvbiBjbGFzcz0iYnRu',
'IGJhZCIgZGF0YS1hY3Q9Im5vbG9nbyI+2K3YsNmBINin2YTZhNmI2KzZiDwvYnV0dG9uPic6Jyd9',
'PC9kaXY+PHAgY2xhc3M9Im11dCI+2KjZiti42YfYsSDZgdmKINin2YTZgtin2KbZhdipINmI2YHZ',
'iiDYp9mE2KrZgtin2LHZitixINin2YTZhdi32KjZiNi52Kkg2YjZhdmE2YEgV29yZC48L3A+PC9k',
'aXY+YDsKCi8qIC0tLS0tLS0tLS0gcGVyaW9kIGJhbGFuY2VzLCBmaWx0ZXJzIGFuZCByZWNvbmNp',
'bGlhdGlvbiAtLS0tLS0tLS0tICovCmxldCBPUEVOX0RBVEU9QkFTRS5vcGVuRGF0ZXx8JzIwMjYt',
'MTEtMzAnOwpjb25zdCBhZGREYXlzPShkLG4pPT57Y29uc3QgeD1uZXcgRGF0ZShkKydUMTI6MDA6',
'MDBaJyk7eC5zZXRVVENEYXRlKHguZ2V0VVRDRGF0ZSgpK24pO3JldHVybiB4LnRvSVNPU3RyaW5n',
'KCkuc2xpY2UoMCwxMCl9Owpjb25zdCBlZmZEYXRlPWQ9PntkPVN0cmluZyhkfHwnJyk7cmV0dXJu',
'IC9eXGR7NH0tXGR7Mn0tXGR7Mn0vLnRlc3QoZCk/ZC5zbGljZSgwLDEwKTovXlxkezR9LVxkezJ9',
'JC8udGVzdChkKT9kKyctMDEnOicnfTsKY29uc3QgU0lHTj10PT5UWVBFU1t0XT8uWzFdfHwwOwpj',
'b25zdCBJTl9UPXsnUmVjZWlwdCc6J3JlYycsJ1NoaXBtZW50IFJlY2VpcHQnOidyZWMnLCdSZWxl',
'YXNlIGZyb20gSW5zcGVjdGlvbic6J3JlYycsJ1JldHVybiBmcm9tIFJlcGFpcic6J3JlYycsJ1N0',
'b2NrIEFkanVzdG1lbnQgKCspJzoncmVjJywnUmV0dXJuIHRvIFN0b2NrJzoncmV0JywnVHJhbnNm',
'ZXIgSW4nOid4aW4nfTsKY29uc3QgT1VUX1Q9eydJc3N1ZSc6J2lzcycsJ1RyYW5zZmVyIE91dCc6',
'J3hvdXQnLCdTdG9jayBBZGp1c3RtZW50ICgtKSc6J2Fkaid9Owpjb25zdCBJTkZPX1Q9eydEYW1h',
'Z2VkIFJldHVybic6J2RtZycsJ1JldHVybiBmb3IgSW5zcGVjdGlvbic6J2luc3AnLCdSZXR1cm4g',
'Zm9yIFJlcGFpcic6J3JwcicsJ0RhbWFnZWQgRGlzcG9zYWwnOidkaXNwJ307CmxldCBza2lwcGVk',
'RXY9W107CmZ1bmN0aW9uIGFsbEV2ZW50cygpe2NvbnN0IG89W107c2tpcHBlZEV2PVtdO2NvbnN0',
'IGFkZD0obSxzcmMpPT57Y29uc3Qgaz1tLml0ZW0rJ3wnK20ud2g7aWYoIVNUW2tdKXtza2lwcGVk',
'RXYucHVzaChtKTtyZXR1cm59by5wdXNoKHtrLGlkOm0uaXRlbSx3aDptLndoLGQ6ZWZmRGF0ZSht',
'LmRhdGUpfHwoc3JjPT09J3R4Jz9hZGREYXlzKE9QRU5fREFURSwxKTonJyksdW5kYXRlZDpzcmM9',
'PT0ndHgnJiYhZWZmRGF0ZShtLmRhdGUpLHQ6bS50eXBlLHE6bnVtKG0ucXR5KSxzcmN9KX07VFgu',
'Zm9yRWFjaChtPT5hZGQobSwndHgnKSk7aGlzdC5mb3JFYWNoKG09PmFkZChtLCdoaXN0JykpO1BB',
'U1QuZm9yRWFjaChtPT5hZGQobSwncGFzdCcpKTtyZXR1cm4gb30KLyogZWZmZWN0IG9mIG9uZSBl',
'dmVudCBvbiB0aGUgYXZhaWxhYmxlIGJhbGFuY2UgYXQgdGhlIGVuZCBvZiBkYXkgZC4KICAgQmFs',
'YW5jZSA9IHRoZSBwaHlzaWNhbCBjb3VudCBvbiBPUEVOX0RBVEUgKyBtb3ZlbWVudHMgZW50ZXJl',
'ZCBhZnRlciBpdDsgZWFybGllciBkYXRlcyBhcmUgZGVyaXZlZCBieSB1bmRvaW5nIGFyY2hpdmVk',
'IG1vdmVtZW50cy4gKi8KY29uc3QgZWZmZWN0PShlLGQpPT57Y29uc3Qgcz1TSUdOKGUudCk7aWYo',
'IXMpcmV0dXJuIDA7CiAgaWYoZS5zcmM9PT0ndHgnKXJldHVybiAoZS5kP2UuZDw9ZDpkPj1PUEVO',
'X0RBVEUpP3MqZS5xOjA7CiAgaWYoIWUuZHx8ZS5kPk9QRU5fREFURSlyZXR1cm4gMDtyZXR1cm4g',
'ZDxPUEVOX0RBVEUmJmUuZD5kPy1zKmUucTowfTsKY29uc3QgaW5GbG93PShlLGZyb20sdG8pPT5l',
'LmQmJmUuZD49ZnJvbSYmZS5kPD10byYmKGUuc3JjPT09J3R4J3x8ZS5kPD1PUEVOX0RBVEUpOwpj',
'b25zdCBvcGVuT2Y9KGlkLHcpPT57Y29uc3QgaXQ9QllbaWRdO3JldHVybiBudW0odz09PSdBQkVT',
'Tyc/aXQub3BlbkE6aXQub3BlbkIpfTsKZnVuY3Rpb24gY2FsYyhmcm9tLHRvLHdoZixFKXsKICBF',
'PUV8fGFsbEV2ZW50cygpO2NvbnN0IHA9YWRkRGF5cyhmcm9tLC0xKSxSPW5ldyBNYXAoKTsKICBm',
'b3IoY29uc3QgayBpbiBTVCl7aWYod2hmJiYhay5lbmRzV2l0aCgnfCcrd2hmKSljb250aW51ZTtj',
'b25zdCBbaWQsd109ay5zcGxpdCgnfCcpLE89b3Blbk9mKGlkLHcpO1Iuc2V0KGsse2ssaWQsd2g6',
'dyxPLG9wZW46TyxjbG9zZTpPLHJlYzowLHJldDowLHhpbjowLGlzczowLHhvdXQ6MCxhZGo6MCxk',
'bWc6MCxpbnNwOjAscnByOjAsZGlzcDowfSl9CiAgZm9yKGNvbnN0IGUgb2YgRSl7Y29uc3Qgcj1S',
'LmdldChlLmspO2lmKCFyKWNvbnRpbnVlO3Iub3Blbis9ZWZmZWN0KGUscCk7ci5jbG9zZSs9ZWZm',
'ZWN0KGUsdG8pOwogICAgaWYoaW5GbG93KGUsZnJvbSx0bykpe2NvbnN0IGM9SU5fVFtlLnRdfHxP',
'VVRfVFtlLnRdfHxJTkZPX1RbZS50XTtpZihjKXJbY10rPWUucX19CiAgY29uc3Qgcm93cz1bLi4u',
'Ui52YWx1ZXMoKV0sVD17b3BlbjowLGNsb3NlOjAscmVjOjAscmV0OjAseGluOjAsaXNzOjAseG91',
'dDowLGFkajowLGRtZzowLGluc3A6MCxycHI6MCxkaXNwOjB9OwogIGZvcihjb25zdCByIG9mIHJv',
'd3Mpe3IuaW49ci5yZWMrci5yZXQrci54aW47ci5vdXQ9ci5pc3Mrci54b3V0K3IuYWRqO3IuYmFk',
'PU1hdGguYWJzKHIub3BlbityLmluLXIub3V0LXIuY2xvc2UpPjFlLTY7Zm9yKGNvbnN0IGsgaW4g',
'VClUW2tdKz1yW2tdfQogIFQuaW49VC5yZWMrVC5yZXQrVC54aW47VC5vdXQ9VC5pc3MrVC54b3V0',
'K1QuYWRqO3JldHVybiB7cm93cyxULGZyb20sdG99Cn0KZnVuY3Rpb24gYnVja2V0cyhmcm9tLHRv',
'LGdyYW4pe2NvbnN0IGI9W107CiAgaWYoZ3Jhbj09PSdkYXknKXtmb3IobGV0IGQ9ZnJvbTtkPD10',
'byYmYi5sZW5ndGg8NDAwO2Q9YWRkRGF5cyhkLDEpKWIucHVzaCh7ZjpkLHQ6ZCxsOmQuc2xpY2Uo',
'OCl9KX0KICBlbHNlIGlmKGdyYW49PT0nbW9udGgnKXtsZXQgeT0rZnJvbS5zbGljZSgwLDQpLG09',
'K2Zyb20uc2xpY2UoNSw3KTtmb3IoO2IubGVuZ3RoPDQwMDspe2NvbnN0IGY9eSsnLScrcGFkMiht',
'KSsnLTAxJyx0PXkrJy0nK3BhZDIobSkrJy0nK3BhZDIobGFzdERheSh5LG0pKTtpZihmPnRvKWJy',
'ZWFrO2IucHVzaCh7ZjpmPGZyb20/ZnJvbTpmLHQ6dD50bz90bzp0LGw6eSsnLScrcGFkMihtKX0p',
'O2lmKCsrbT4xMil7bT0xO3krK319fQogIGVsc2V7Zm9yKGxldCB5PStmcm9tLnNsaWNlKDAsNCk7',
'eTw9K3RvLnNsaWNlKDAsNCkmJmIubGVuZ3RoPDQwMDt5Kyspe2NvbnN0IGY9eSsnLTAxLTAxJyx0',
'PXkrJy0xMi0zMSc7Yi5wdXNoKHtmOmY8ZnJvbT9mcm9tOmYsdDp0PnRvP3RvOnQsbDpTdHJpbmco',
'eSl9KX19CiAgcmV0dXJuIGJ9CmZ1bmN0aW9uIHNlcmllcyhmcm9tLHRvLHdoZixncmFuLEUpewog',
'IEU9RXx8YWxsRXZlbnRzKCk7RT1FLmZpbHRlcihlPT4hd2hmfHxlLndoPT09d2hmKTtjb25zdCBC',
'PWJ1Y2tldHMoZnJvbSx0byxncmFuKTsKICBsZXQgYmFzZT0wO2Zvcihjb25zdCBrIGluIFNUKXtp',
'Zih3aGYmJiFrLmVuZHNXaXRoKCd8Jyt3aGYpKWNvbnRpbnVlO2NvbnN0IFtpZCx3XT1rLnNwbGl0',
'KCd8Jyk7YmFzZSs9b3Blbk9mKGlkLHcpfQogIGNvbnN0IHA9YWRkRGF5cyhmcm9tLC0xKTtsZXQg',
'b3Blbj1iYXNlO2Zvcihjb25zdCBlIG9mIEUpb3Blbis9ZWZmZWN0KGUscCk7CiAgY29uc3QgaW5p',
'dD0oKT0+KHtyZWM6MCxyZXQ6MCx4aW46MCxpc3M6MCx4b3V0OjAsYWRqOjAsZG1nOjAsaW5zcDow',
'LHJwcjowLGRpc3A6MH0pO0IuZm9yRWFjaChiPT5PYmplY3QuYXNzaWduKGIsaW5pdCgpKSk7CiAg',
'Y29uc3QgaWR4PWQ9PmdyYW49PT0nZGF5Jz9NYXRoLnJvdW5kKChEYXRlLnBhcnNlKGQpLURhdGUu',
'cGFyc2UoZnJvbSkpLzg2NGU1KTpncmFuPT09J21vbnRoJz8oK2Quc2xpY2UoMCw0KS0rZnJvbS5z',
'bGljZSgwLDQpKSoxMisoK2Quc2xpY2UoNSw3KS0rZnJvbS5zbGljZSg1LDcpKTorZC5zbGljZSgw',
'LDQpLStmcm9tLnNsaWNlKDAsNCk7CiAgZm9yKGNvbnN0IGUgb2YgRSl7aWYoIWluRmxvdyhlLGZy',
'b20sdG8pKWNvbnRpbnVlO2NvbnN0IGI9QltpZHgoZS5kKV07aWYoIWIpY29udGludWU7Y29uc3Qg',
'Yz1JTl9UW2UudF18fE9VVF9UW2UudF18fElORk9fVFtlLnRdO2lmKGMpYltjXSs9ZS5xfQogIGxl',
'dCBjdXI9b3Blbjtmb3IoY29uc3QgYiBvZiBCKXtiLm9wZW49Y3VyO2IuaW49Yi5yZWMrYi5yZXQr',
'Yi54aW47Yi5vdXQ9Yi5pc3MrYi54b3V0K2IuYWRqO2IuY2xvc2U9Y3VyK2IuaW4tYi5vdXQ7Y3Vy',
'PWIuY2xvc2U7Yi5lc3Q9YWRkRGF5cyhiLmYsLTEpPE9QRU5fREFURX0KICBsZXQgZGlyZWN0PWJh',
'c2U7Zm9yKGNvbnN0IGUgb2YgRSlkaXJlY3QrPWVmZmVjdChlLHRvKTsKICByZXR1cm4ge0Isb3Bl',
'bixjbG9zZTpjdXIsZGlyZWN0fQp9Ci8qIC0tLS0gZmlsdGVyIHN0YXRlIC0tLS0gKi8KdWkucGY9',
'dWkucGZ8fHt5OnRvZGF5KCkuc2xpY2UoMCw0KSxtOicnLGZyb206JycsdG86JycsZ3JhbjonYXV0',
'bycsYWxsOmZhbHNlfTsKY29uc3QgeWVhcnNMaXN0PSgpPT5bLi4ubmV3IFNldChhbGxFdmVudHMo',
'KS5tYXAoZT0+ZS5kLnNsaWNlKDAsNCkpLmNvbmNhdCh0b2RheSgpLnNsaWNlKDAsNCkpKV0uZmls',
'dGVyKEJvb2xlYW4pLnNvcnQoKS5yZXZlcnNlKCk7CmZ1bmN0aW9uIHBmUmFuZ2UoKXtjb25zdCBm',
'PXVpLnBmOwogIGlmKGYuZnJvbSYmZi50byYmZi5mcm9tPD1mLnRvKXJldHVybiB7ZnJvbTpmLmZy',
'b20sdG86Zi50byxsYWJlbDpmLmZyb20rJyDihpIgJytmLnRvfTsKICBpZihmLnkmJmYubSl7Y29u',
'c3QgeT0rZi55LG09K2YubTtyZXR1cm4ge2Zyb206eSsnLScrcGFkMihtKSsnLTAxJyx0bzp5Kyct',
'JytwYWQyKG0pKyctJytwYWQyKGxhc3REYXkoeSxtKSksbGFiZWw6eSsnLScrcGFkMihtKX19CiAg',
'aWYoZi55KXJldHVybiB7ZnJvbTpmLnkrJy0wMS0wMScsdG86Zi55KyctMTItMzEnLGxhYmVsOmYu',
'eX07CiAgY29uc3QgZHM9YWxsRXZlbnRzKCkubWFwKGU9PmUuZCkuZmlsdGVyKEJvb2xlYW4pLnNv',
'cnQoKTtyZXR1cm4ge2Zyb206ZHNbMF18fHRvZGF5KCksdG86W2RzW2RzLmxlbmd0aC0xXXx8dG9k',
'YXkoKSx0b2RheSgpXS5zb3J0KCkucG9wKCksbGFiZWw6J9mD2YQg2KfZhNiz2YbZiNin2KonfX0K',
'Y29uc3QgZWZmR3Jhbj1yPT57Y29uc3QgZz11aS5wZi5ncmFuO2NvbnN0IGRheXM9KERhdGUucGFy',
'c2Uoci50byktRGF0ZS5wYXJzZShyLmZyb20pKS84NjRlNSsxO2lmKGc9PT0nZGF5JylyZXR1cm4g',
'ZGF5cz4xMjA/J21vbnRoJzonZGF5JztpZihnPT09J21vbnRoJ3x8Zz09PSd5ZWFyJylyZXR1cm4g',
'ZztyZXR1cm4gZGF5czw9NjI/J2RheSc6ZGF5czw9MTEwMD8nbW9udGgnOid5ZWFyJ307CmZ1bmN0',
'aW9uIHBmQmFyKHdpdGhHcmFuKXtjb25zdCByPXBmUmFuZ2UoKSxmPXVpLnBmOwogIHJldHVybiBg',
'PGRpdiBjbGFzcz0iY2FyZCBwZmJhciI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0iYWxpZ24taXRl',
'bXM6ZW5kIj48bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDEyMHB4Ij7Yp9mE2LPZhtipPHNlbGVjdCBk',
'YXRhLXBmPSJ5Ij48b3B0aW9uIHZhbHVlPSIiPtmD2YQg2KfZhNiz2YbZiNin2Ko8L29wdGlvbj4k',
'e3llYXJzTGlzdCgpLm1hcCh5PT5gPG9wdGlvbiAke2YueT09PXkmJiFmLmZyb20/J3NlbGVjdGVk',
'JzonJ30+JHt5fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsIHN0',
'eWxlPSJmbGV4OjAgMSAxMzBweCI+2KfZhNi02YfYsTxzZWxlY3QgZGF0YS1wZj0ibSIgJHtmLnkm',
'JiFmLmZyb20/Jyc6J2Rpc2FibGVkJ30+PG9wdGlvbiB2YWx1ZT0iIj7Zg9mEINin2YTYtNmH2YjY',
'sTwvb3B0aW9uPiR7Wy4uLkFycmF5KDEyKV0ubWFwKChfLGspPT5gPG9wdGlvbiB2YWx1ZT0iJHtr',
'KzF9IiAkeytmLm09PT1rKzEmJiFmLmZyb20/J3NlbGVjdGVkJzonJ30+JHtrKzF9PC9vcHRpb24+',
'YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD48bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDE2MHB4',
'Ij7ZhdmGINmK2YjZhTxpbnB1dCB0eXBlPSJkYXRlIiBkYXRhLXBmPSJmcm9tIiB2YWx1ZT0iJHty',
'LmZyb219Ij48L2xhYmVsPjxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTYwcHgiPtil2YTZiSDZitmI',
'2YU8aW5wdXQgdHlwZT0iZGF0ZSIgZGF0YS1wZj0idG8iIHZhbHVlPSIke3IudG99Ij48L2xhYmVs',
'PiR7d2l0aEdyYW4/YDxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTMwcHgiPtin2YTYudix2LYg2KjZ',
'gDxzZWxlY3QgZGF0YS1wZj0iZ3JhbiI+JHtbWydhdXRvJywn2KrZhNmC2KfYptmKJ10sWydkYXkn',
'LCfZitmI2YUnXSxbJ21vbnRoJywn2LTZh9ixJ10sWyd5ZWFyJywn2LPZhtipJ11dLm1hcCgoW2ss',
'dl0pPT5gPG9wdGlvbiB2YWx1ZT0iJHtrfSIgJHtmLmdyYW49PT1rPydzZWxlY3RlZCc6Jyd9PiR7',
'dn08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPmA6Jyd9PGxhYmVsIHN0eWxl',
'PSJmbGV4OjAgMSAxNDBweCI+2KfZhNmF2K7YstmGPHNlbGVjdCBkYXRhLXBmPSJ3aCI+PG9wdGlv',
'biB2YWx1ZT0iIj7Yp9mE2YXYrtiy2YbZitmGPC9vcHRpb24+JHtXSC5tYXAodz0+YDxvcHRpb24g',
'JHtmaWx0ZXI9PT13PydzZWxlY3RlZCc6Jyd9PiR7d308L29wdGlvbj5gKS5qb2luKCcnKX08L3Nl',
'bGVjdD48L2xhYmVsPjwvZGl2PjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6OHB4',
'Ij48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtcGZxPSJ0b2RheSI+2KfZhNmK2YjZhTwvYnV0dG9u',
'PjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1wZnE9Im1vbnRoIj7Zh9iw2Kcg2KfZhNi02YfYsTwv',
'YnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1wZnE9InllYXIiPtmH2LDZhyDYp9mE2LPZ',
'htipPC9idXR0b24+PHNwYW4gY2xhc3M9Im11dCI+2KfZhNmB2KrYsdipINin2YTZhdi52LHZiNi2',
'2Kk6IDxiIGRpcj0ibHRyIj4ke2VzYyhyLmxhYmVsKX08L2I+PC9zcGFuPjwvZGl2PjwvZGl2PmB9',
'CmZ1bmN0aW9uIHBmU2V0KGssdil7Y29uc3QgZj11aS5wZjsKICBpZihrPT09J3knKXtmLnk9djtm',
'Lm09Jyc7Zi5mcm9tPWYudG89Jyd9CiAgZWxzZSBpZihrPT09J20nKXtmLm09djtmLmZyb209Zi50',
'bz0nJ30KICBlbHNlIGlmKGs9PT0nZnJvbSd8fGs9PT0ndG8nKXtjb25zdCBvPWs9PT0nZnJvbSc/',
'e2Zyb206dix0bzpmLnRvfHxwZlJhbmdlKCkudG99Ontmcm9tOmYuZnJvbXx8cGZSYW5nZSgpLmZy',
'b20sdG86dn07aWYoIW8uZnJvbXx8IW8udG8pcmV0dXJuO2lmKG8uZnJvbT5vLnRvKXt0b2FzdCgn',
'2KrYp9ix2YrYriDYp9mE2KjYr9in2YrYqSDYqNi52K8g2KrYp9ix2YrYriDYp9mE2YbZh9in2YrY',
'qScpO3JldHVybn1mLmZyb209by5mcm9tO2YudG89by50b30KICBlbHNlIGlmKGs9PT0nZ3Jhbicp',
'Zi5ncmFuPXY7CiAgZWxzZSBpZihrPT09J3doJylmaWx0ZXI9djsKICB1aS5wYWdlPTA7cmVuZGVy',
'KCl9CmZ1bmN0aW9uIHBmUXVpY2soayl7Y29uc3QgdD10b2RheSgpLGY9dWkucGY7Zi5mcm9tPWYu',
'dG89Jyc7Zi55PXQuc2xpY2UoMCw0KTtmLm09az09PSdtb250aCc/U3RyaW5nKCt0LnNsaWNlKDUs',
'NykpOicnO2lmKGs9PT0ndG9kYXknKXtmLmZyb209Zi50bz10fXVpLnBhZ2U9MDtyZW5kZXIoKX0K',
'LyogLS0tLSByZWNvbmNpbGlhdGlvbiAtLS0tICovCmZ1bmN0aW9uIGNoZWNrcyhmcm9tLHRvLHdo',
'Zil7CiAgY29uc3QgRT1hbGxFdmVudHMoKSxvdXQ9W10sQz1jYWxjKGZyb20sdG8sd2hmLEUpLEFM',
'TD1jYWxjKCcwMDAwLTAxLTAxJywnOTk5OS0xMi0zMScsd2hmLEUpOwogIGNvbnN0IG9rPSh0LGQp',
'PT5vdXQucHVzaCh7czonb2snLHQsZH0pLGJhZD0odCxkKT0+b3V0LnB1c2goe3M6J2JhZCcsdCxk',
'fSksd2Fybj0odCxkKT0+b3V0LnB1c2goe3M6J3dhcm4nLHQsZH0pOwogIGNvbnN0IHN0Tm93PU9i',
'amVjdC5lbnRyaWVzKFNUKS5maWx0ZXIoKFtrXSk9PiF3aGZ8fGsuZW5kc1dpdGgoJ3wnK3doZikp',
'LnJlZHVjZSgocyxbLHZdKT0+cyt2LmF2LDApOwogIGNvbnN0IG1pc209QUxMLnJvd3MuZmlsdGVy',
'KHI9Pk1hdGguYWJzKHIuY2xvc2UtU1Rbci5rXS5hdik+MWUtNik7CiAgKG1pc20ubGVuZ3RofHxN',
'YXRoLmFicyhBTEwuVC5jbG9zZS1zdE5vdyk+MWUtNj9iYWQ6b2spKCfYp9mE2LHYtdmK2K8g2KfZ',
'hNit2KfZhNmKINin2YTZhdit2LPZiNioINmF2YYg2KfZhNit2LHZg9in2KogPSDYsdi12YrYryDY',
'p9mE2YbYuNin2YUgKNit2KfZhNipINin2YTZhdiu2LLZiNmGINmI2KfZhNij2LXZhtin2YEpJywn',
'2KXYrNmF2KfZhNmKICcrZm10KEFMTC5ULmNsb3NlKSsnINmF2YLYp9io2YQgJytmbXQoc3ROb3cp',
'KyhtaXNtLmxlbmd0aD8nIMK3ICcrbWlzbS5sZW5ndGgrJyDYtdmG2YEg2YXYrtiq2YTZgSc6Jycp',
'KTsKICBjb25zdCBpZG49Qy5yb3dzLmZpbHRlcihyPT5yLmJhZCkubGVuZ3RoOyhpZG4/YmFkOm9r',
'KSgn2YTZg9mEINi12YbZgTog2KPZiNmEINin2YTZgdiq2LHYqSArINin2YTZiNin2LHYryDiiJIg',
'2KfZhNi12KfYr9ixID0g2KLYrtixINin2YTZgdiq2LHYqScsaWRuP2lkbisnINi12YbZgSDZhNin',
'INmK2KrYt9in2KjZgic6J9mD2YQg2KfZhNij2LXZhtin2YEgKCcrQy5yb3dzLmxlbmd0aCsnKSDZ',
'hdiq2LfYp9io2YLYqScpOwogIGNvbnN0IGlzcz1tb3ZlcygpLmZpbHRlcihtPT5tLnR5cGU9PT0n',
'SXNzdWUnJiYoIXdoZnx8bS53aD09PXdoZikmJlNUW20uaXRlbSsnfCcrbS53aF0pLmZpbHRlciht',
'PT57Y29uc3QgZD1lZmZEYXRlKG0uZGF0ZSk7cmV0dXJuIGQmJmQ+PWZyb20mJmQ8PXRvJiYoIW0u',
'cGFzdCYmIW0uaGlzdHx8ZDw9T1BFTl9EQVRFKX0pLnJlZHVjZSgocyxtKT0+cytudW0obS5xdHkp',
'LDApOwogIChNYXRoLmFicyhpc3MtQy5ULmlzcyk+MWUtNj9iYWQ6b2spKCfYpdis2YXYp9mE2Yog',
'2KfZhNi12LHZgSDZgdmKINmH2LDZhyDYp9mE2YHYqtix2KkgPSDYpdis2YXYp9mE2Yog2KfZhNi1',
'2LHZgSDZgdmKINiz2KzZhCDYp9mE2K3YsdmD2KfYqicsZm10KEMuVC5pc3MpKycg2YXZgtin2KjZ',
'hCAnK2ZtdChpc3MpKTsKICBjb25zdCBTPXNlcmllcyhmcm9tLHRvLHdoZixlZmZHcmFuKHtmcm9t',
'LHRvfSksRSk7KE1hdGguYWJzKFMuY2xvc2UtUy5kaXJlY3QpPjFlLTZ8fE1hdGguYWJzKFMuY2xv',
'c2UtQy5ULmNsb3NlKT4xZS02P2JhZDpvaykoJ9is2K/ZiNmEINin2YTZgdiq2LHYp9iqICjZitmI',
'2YUv2LTZh9ixL9iz2YbYqSkg2YrYt9mE2Lkg2YbZgdizINin2YTYsdi12YrYryDYp9mE2K7Yqtin',
'2YXZiiDZhNmE2KPYtdmG2KfZgScsZm10KFMuY2xvc2UpKycgLyAnK2ZtdChTLmRpcmVjdCkrJyAv',
'ICcrZm10KEMuVC5jbG9zZSkpOwogIGNvbnN0IE9EPWNhbGMoT1BFTl9EQVRFLE9QRU5fREFURSx3',
'aGYsRSksY250PU9iamVjdC5lbnRyaWVzKFNUKS5maWx0ZXIoKFtrXSk9PiF3aGZ8fGsuZW5kc1dp',
'dGgoJ3wnK3doZikpLnJlZHVjZSgocyxba10pPT5zK29wZW5PZiguLi5rLnNwbGl0KCd8JykpLDAp',
'OwogIChNYXRoLmFicyhPRC5ULmNsb3NlLWNudCk+MWUtNj93YXJuOm9rKSgn2LHYtdmK2K8gJytP',
'UEVOX0RBVEUrJyDYp9mE2YXYrdiz2YjYqCA9INin2YTYrNix2K8g2KfZhNin2YHYqtiq2KfYrdmK',
'INmB2Yog2KfZhNi02YrYqicsTWF0aC5hYnMoT0QuVC5jbG9zZS1jbnQpPjFlLTY/J9mF2K7YqtmE',
'2YE6ICcrZm10KE9ELlQuY2xvc2UpKycg2YXZgtin2KjZhCAnK2ZtdChjbnQpKycgKNmB2YrZhyDY',
'rdix2YPYp9iqINmF2LPYrNmE2Kkg2KjYqtin2LHZitiuINmC2KjZhCDYp9mE2KzYsdivKSc6Zm10',
'KGNudCkpOwogIGNvbnN0IHVuZDA9RS5maWx0ZXIoZT0+ZS51bmRhdGVkKS5sZW5ndGg7aWYodW5k',
'MCliYWQoJ9it2LHZg9in2Kog2K3Yp9mE2YrYqSDYqNiv2YjZhiDYqtin2LHZitiuINi12KfZhNit',
'ICjZhdit2LPZiNio2Kkg2YHZiiDYo9mI2YQg2YrZiNmFINio2LnYryDYp9mE2KzYsdivKScsdW5k',
'MCsnINit2LHZg9ip2Iwg2KfZg9iq2KjZiiDZhNmH2Kcg2KrYp9ix2YrYriDZgdmKINin2YTYtNmK',
'2KonKTsKICBjb25zdCBlYXJseT1UWC5maWx0ZXIodD0+ZWZmRGF0ZSh0LmRhdGUpJiZlZmZEYXRl',
'KHQuZGF0ZSk8PU9QRU5fREFURSkubGVuZ3RoO2lmKGVhcmx5KXdhcm4oJ9it2LHZg9in2Kog2YXY',
's9is2YTYqSDYqNiq2KfYsdmK2K4g2YrYs9in2YjZiiDYo9mIINmC2KjZhCDYqtin2LHZitiuINin',
'2YTYrNix2K8nLGVhcmx5Kycg2K3YsdmD2Kkg2YXYrdiz2YjYqNipINmB2YjZgiDYp9mE2KzYsdiv',
'2Iwg2LHYp9is2LnZitmH2KcnKTsKICBjb25zdCB1bmQ9Wy4uLmhpc3QsLi4uUEFTVF0uZmlsdGVy',
'KG09PiFlZmZEYXRlKG0uZGF0ZSkpLmxlbmd0aDtpZih1bmQpd2Fybign2K3YsdmD2KfYqiDYo9ix',
'2LTZitmBINio2K/ZiNmGINij2Yog2KrYp9ix2YrYriAo2YXYtCDYr9in2K7ZhNipINmB2Yog2KPZ',
'iiDZgdiq2LHYqSknLHVuZCsnINit2LHZg9ipJyk7CiAgY29uc3QgbW89Wy4uLmhpc3QsLi4uUEFT',
'VF0uZmlsdGVyKG09Pi9eXGR7NH0tXGR7Mn0kLy50ZXN0KFN0cmluZyhtLmRhdGUpKSkubGVuZ3Ro',
'O2lmKG1vKXdhcm4oJ9it2LHZg9in2Kog2KPYsdi02YrZgSDZhdi52LHZiNmBINi02YfYsdmH2Kcg',
'2KjYsyAo2YXYrdiz2YjYqNipINmB2Yog2KPZiNmEINin2YTYtNmH2LEpJyxtbysnINit2LHZg9ip',
'Jyk7CiAgY29uc3QgZng9aGlzdC5maWx0ZXIobT0+bS5maXgpO2lmKGZ4Lmxlbmd0aCl3YXJuKCfY',
'qtmI2KfYsdmK2K4g2KfYqti12YTYrdiqICjZitmI2YUg2YjYtNmH2LEg2YXZgtmE2YjYqNmK2YYg',
'2KjYudivINiq2KfYsdmK2K4g2KfZhNis2LHYryknLGZ4Lmxlbmd0aCsnINit2LHZg9ipICjZhdir',
'2KfZhDogJytmeFswXS5maXgrJyDihpAgJytmeFswXS5kYXRlKycpJyk7CiAgY29uc3QgbGF0ZT1b',
'Li4uaGlzdCwuLi5QQVNUXS5maWx0ZXIobT0+ZWZmRGF0ZShtLmRhdGUpPk9QRU5fREFURSkubGVu',
'Z3RoO2lmKGxhdGUpd2Fybign2K3YsdmD2KfYqiDYo9ix2LTZitmBINio2KrYp9ix2YrYriDYqNi5',
'2K8g2KfZhNis2LHYryDYp9mE2KfZgdiq2KrYp9it2YogKNmF2LQg2YXYrdiz2YjYqNipKScsbGF0',
'ZSsnINit2LHZg9ipJyk7CiAgaWYoc2tpcHBlZEV2Lmxlbmd0aCl7Y29uc3QgZWZmPXNraXBwZWRF',
'di5maWx0ZXIobT0+U0lHTihtLnR5cGUpKS5sZW5ndGgsZXg9c2tpcHBlZEV2WzBdOyhlZmY/YmFk',
'Ondhcm4pKCfYrdix2YPYp9iqINi12YbZgdmH2Kcg2KPZiCDZhdiu2LLZhtmH2Kcg2LrZitixINmF',
'2LnYsdmI2YEgKNmF2LQg2YXYrdiz2YjYqNipINmB2Yog2KfZhNij2LHYtdiv2KkpJyxza2lwcGVk',
'RXYubGVuZ3RoKycg2K3YsdmD2KknKyhlZmY/JyDZhdmG2YfYpyAnK2VmZisnINio2KrYo9ir2LEg',
'2LnZhNmJINin2YTYsdi12YrYryc6JyAo2YbZiNi52YfYpyDZhdio2YrYo9ir2LHYtCDYudmE2Ykg',
'2KfZhNmF2KrYp9itKScpKycgwrcg2YXYq9in2YQ6ICcrdG5hbWUoZXgudHlwZSkrJyDYtdmG2YEg',
'JytleC5pdGVtKycg2KjYqtin2LHZitiuICcrZXguZGF0ZSsnINil2LDZhiAnKyhleC5yZWZ8fCfi',
'gJQnKSsnIMK3INmE2KfYstmFINmK2KrYrdiv2K8g2KfZhNmF2K7YstmGINij2Ygg2KfZhNi12YbZ',
'gSDZhdmGINin2YTYtNmK2KonKX1lbHNlIG9rKCfZg9mEINin2YTYrdix2YPYp9iqINmF2LHYqNmI',
'2LfYqSDYqNi12YbZgSDZiNmF2K7YstmGINmF2LnYsdmI2YHZitmGJywnJyk7CiAgY29uc3QgZmly',
'c3Q9YWxsRXZlbnRzKCkuZmlsdGVyKGU9PmUuc3JjIT09J3R4JyYmZS5kKS5tYXAoZT0+ZS5kKS5z',
'b3J0KClbMF07CiAgaWYoZmlyc3Qpe2NvbnN0IHo9Y2FsYyhmaXJzdCxmaXJzdCwnJyxFKSxuZWc9',
'ei5yb3dzLmZpbHRlcihyPT5yLm9wZW48MCkubGVuZ3RoO2lmKG5lZyl3YXJuKCfYo9ix2LXYr9ip',
'INiq2YLYr9mK2LHZitipINmC2KjZhCDYp9mE2KzYsdivOiDYo9i12YbYp9mBINix2LXZitiv2YfY',
'pyDYp9mE2YXYtNiq2YIg2YHZiiDYo9mI2YQg2KfZhNiz2KzZhCDYs9in2YTYqCcsbmVnKycg2LXZ',
'htmBL9mF2K7YstmG2Iwg2YrYudmG2Yog2YHZitmHINin2LPYqtmE2KfZhdin2Kog2YXYtCDZhdiz',
'2KzZhNipINmB2Yog2KfZhNiz2KzZhC4g2KfZhNij2LHYtdiv2Kkg2YLYqNmEICcrT1BFTl9EQVRF',
'Kycg2KrZgtiv2YrYsdmK2KkuJyk7ZWxzZSBvaygn2KfZhNij2LHYtdiv2Kkg2KfZhNmF2LTYqtmC',
'2Kkg2YLYqNmEINin2YTYrNix2K8g2YPZhNmH2Kcg2YXZiNis2KjYqScsJycpfQogIGNvbnN0IHBl',
'bmQ9VFguZmlsdGVyKHQ9PmNoZWNrKHQpKS5sZW5ndGg7aWYocGVuZCl3YXJuKCfYrdix2YPYp9iq',
'INiq2K3Yqtin2Kwg2YXYsdin2KzYudipINij2Ygg2KrZiNmC2YrYuScscGVuZCsnINit2LHZg9ip',
'Jyk7CiAgcmV0dXJuIG91dH0KLyogLS0tLSBiYWxhbmNlcyBwYWdlIC0tLS0gKi8KY29uc3QgQkFM',
'X0g9WyfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9ij2YjZhCDYp9mE2YHYqtix2KknLCfYp9iz',
'2KrZhNin2YUnLCfZhdix2KrYrNi5INiz2YTZitmFJywn2KrYrdmI2YrZhCDZiNin2LHYrycsJ9i1',
'2LHZgScsJ9iq2K3ZiNmK2YQg2LXYp9iv2LEnLCfYqtiz2YjZitipICjiiJIpJywn2KLYrtixINin',
'2YTZgdiq2LHYqScsJ9iq2KfZhNmBINix2KfYrNi5J107CmZ1bmN0aW9uIGJhbFJvd3MoQyl7Y29u',
'c3QgbT1uZXcgTWFwKCk7Zm9yKGNvbnN0IHIgb2YgQy5yb3dzKXtjb25zdCBrPWZpbHRlcj9yLms6',
'ci5pZDtsZXQgeD1tLmdldChrKTtpZigheCl7eD17aWQ6ci5pZCxvcGVuOjAscmVjOjAscmV0OjAs',
'eGluOjAsaXNzOjAseG91dDowLGFkajowLGNsb3NlOjAsZG1nOjB9O20uc2V0KGsseCl9Zm9yKGNv',
'bnN0IGYgb2YgWydvcGVuJywncmVjJywncmV0JywneGluJywnaXNzJywneG91dCcsJ2FkaicsJ2Ns',
'b3NlJywnZG1nJ10peFtmXSs9cltmXX0KICBsZXQgTD1bLi4ubS52YWx1ZXMoKV0uZmlsdGVyKHg9',
'Pm1hdGNoKEJZW3guaWRdLHVpLmJxfHwnJykpO2lmKCF1aS5wZi5hbGwpTD1MLmZpbHRlcih4PT54',
'Lm9wZW58fHguY2xvc2V8fHgucmVjfHx4LnJldHx8eC54aW58fHguaXNzfHx4LnhvdXR8fHguYWRq',
'fHx4LmRtZyk7cmV0dXJuIEwuc29ydCgoYSxiKT0+KEJZW2EuaWRdLmNvZGUpLmxvY2FsZUNvbXBh',
'cmUoQllbYi5pZF0uY29kZSkpfQpmdW5jdGlvbiBiYWxUYWJsZSgpe2NvbnN0IHI9cGZSYW5nZSgp',
'LEM9Y2FsYyhyLmZyb20sci50byxmaWx0ZXIpLEw9YmFsUm93cyhDKSxwZz1wYWdlcihMLmxlbmd0',
'aCw0MCksVD1DLlQ7CiAgY29uc3QgdG90PWA8dHIgc3R5bGU9ImZvbnQtd2VpZ2h0OjcwMDtiYWNr',
'Z3JvdW5kOnZhcigtLXNvZnQpIj48dGQgY29sc3Bhbj0iMiI+2KfZhNil2KzZhdin2YTZiiAoJHtD',
'LnJvd3MubGVuZ3RoPyfZg9mEINin2YTYo9i12YbYp9mBJzonJ30pPC90ZD48dGQ+JHtmbXQoVC5v',
'cGVuKX08L3RkPjx0ZD4ke2ZtdChULnJlYyl9PC90ZD48dGQ+JHtmbXQoVC5yZXQpfTwvdGQ+PHRk',
'PiR7Zm10KFQueGluKX08L3RkPjx0ZD4ke2ZtdChULmlzcyl9PC90ZD48dGQ+JHtmbXQoVC54b3V0',
'KX08L3RkPjx0ZD4ke2ZtdChULmFkail9PC90ZD48dGQ+JHtmbXQoVC5jbG9zZSl9PC90ZD48dGQ+',
'JHtmbXQoVC5kbWcpfTwvdGQ+PC90cj5gOwogIHJldHVybiB0YWJsZShCQUxfSCx0b3QrTC5zbGlj',
'ZSh1aS5wYWdlKjQwLHVpLnBhZ2UqNDArNDApLm1hcCh4PT5gPHRyPjx0ZD4ke2l0ZW1MaW5rKHgu',
'aWQpfTwvdGQ+PHRkIGNsYXNzPSJ3cmFwIj48YmRpPiR7ZXNjKEJZW3guaWRdLm5hbWUpfTwvYmRp',
'PjwvdGQ+PHRkPiR7Zm10KHgub3Blbil9PC90ZD48dGQ+JHtmbXQoeC5yZWMpfTwvdGQ+PHRkPiR7',
'Zm10KHgucmV0KX08L3RkPjx0ZD4ke2ZtdCh4Lnhpbil9PC90ZD48dGQ+JHtmbXQoeC5pc3MpfTwv',
'dGQ+PHRkPiR7Zm10KHgueG91dCl9PC90ZD48dGQ+JHtmbXQoeC5hZGopfTwvdGQ+PHRkPjxiPiR7',
'Zm10KHguY2xvc2UpfTwvYj48L3RkPjx0ZD4ke2ZtdCh4LmRtZyl9PC90ZD48L3RyPmApLmpvaW4o',
'JycpLCfZhNinINiq2YjYrNivINij2LXZhtin2YEg2KjYrdix2YPYqSDYo9mIINix2LXZitivINmB',
'2Yog2YfYsNmHINin2YTZgdiq2LHYqScpK3BnfQpWSUVXUy5iYWw9KCk9Pntjb25zdCByPXBmUmFu',
'Z2UoKSxnPWVmZkdyYW4ociksUz1zZXJpZXMoci5mcm9tLHIudG8sZmlsdGVyLGcpLEM9Y2FsYyhy',
'LmZyb20sci50byxmaWx0ZXIpLGNrPWNoZWNrcyhyLmZyb20sci50byxmaWx0ZXIpLG5iPWNrLmZp',
'bHRlcih4PT54LnM9PT0nYmFkJykubGVuZ3RoLG53PWNrLmZpbHRlcih4PT54LnM9PT0nd2Fybicp',
'Lmxlbmd0aDsKICBjb25zdCBlc3Q9ci5mcm9tPD1PUEVOX0RBVEU7CiAgcmV0dXJuIHBmQmFyKHRy',
'dWUpK2A8ZGl2IGNsYXNzPSJncmlkIGc0Ij4ke1tbJ9ix2LXZitivINij2YjZhCDYp9mE2YHYqtix',
'2KknLEMuVC5vcGVuXSxbJ9il2KzZhdin2YTZiiDYp9mE2YjYp9ix2K8nLEMuVC5pbl0sWyfYpdis',
'2YXYp9mE2Yog2KfZhNi12KfYr9ixJyxDLlQub3V0XSxbJ9ix2LXZitivINii2K7YsSDYp9mE2YHY',
'qtix2KknLEMuVC5jbG9zZV1dLm1hcCgoW2wsdl0pPT5gPGRpdiBjbGFzcz0iY2FyZCBrcGkiPjxz',
'cGFuPiR7bH08L3NwYW4+PGI+JHtmbXQodil9PC9iPjwvZGl2PmApLmpvaW4oJycpfTwvZGl2Pgog',
'ICR7ZXN0P2A8ZGl2IGNsYXNzPSJjYXJkIiBzdHlsZT0iYm9yZGVyLWNvbG9yOnZhcigtLXcyKSI+',
'PGI+2KrZhtio2YrZhzo8L2I+INin2YTZgdiq2LHYqSDZgdmK2YfYpyDYo9mK2KfZhSDZgtio2YQg',
'2KfZhNis2LHYryDYp9mE2KfZgdiq2KrYp9it2YogKCR7ZXNjKE9QRU5fREFURSl9KS4g2KfZhNij',
'2LHYtdiv2Kkg2YLYqNmEINin2YTYqtin2LHZitiuINiv2YcgPGI+2KrZgtiv2YrYsdmK2Kk8L2I+',
'OiDYqNiq2KrYrdiz2Kgg2KjYp9mE2LHYrNmI2Lkg2YXZhiDYp9mE2KzYsdivINmI2LnZg9izINit',
'2LHZg9in2Kog2KfZhNiz2KzZhNiMINmI2YXZgdmK2LQg2KzYsdivINmB2LnZhNmKINmE2YfYpy48',
'L2Rpdj5gOicnfQogIDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1',
'c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+2KfZhNij2LHYtdiv2Kkg2K3Ys9ioICR7',
'Zz09PSdkYXknPyfYp9mE2YrZiNmFJzpnPT09J21vbnRoJz8n2KfZhNi02YfYsSc6J9in2YTYs9mG',
'2KknfTwvaDI+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY3N2QmFsIj7Yqti12K/Zitix',
'IEV4Y2VsL0NTVjwvYnV0dG9uPjwvZGl2PiR7dGFibGUoWyfYp9mE2YHYqtix2KknLCfYo9mI2YQg',
'2KfZhNmB2KrYsdipJywn2YjYp9ix2K8nLCfZhdix2KrYrNi5INiz2YTZitmFJywn2LXYsdmBJywn',
'2LXYp9iv2LEg2KLYrtixJywn2KLYrtixINin2YTZgdiq2LHYqScsJ9iq2KfZhNmBINix2KfYrNi5',
'JywnJ10sUy5CLm1hcChiPT5gPHRyPjx0ZCBkaXI9Imx0ciI+JHtlc2MoYi5sKX08L3RkPjx0ZD4k',
'e2ZtdChiLm9wZW4pfTwvdGQ+PHRkPiR7Zm10KGIucmVjK2IueGluKX08L3RkPjx0ZD4ke2ZtdChi',
'LnJldCl9PC90ZD48dGQ+JHtmbXQoYi5pc3MpfTwvdGQ+PHRkPiR7Zm10KGIueG91dCtiLmFkail9',
'PC90ZD48dGQ+PGI+JHtmbXQoYi5jbG9zZSl9PC9iPjwvdGQ+PHRkPiR7Zm10KGIuZG1nKX08L3Rk',
'Pjx0ZD4ke2IuZXN0Pyc8c3BhbiBjbGFzcz0icGlsbCB3YXJuIj7YqtmC2K/Zitix2Yo8L3NwYW4+',
'JzonPHNwYW4gY2xhc3M9InBpbGwgb2siPtmB2LnZhNmKPC9zcGFuPid9PC90ZD48L3RyPmApLmpv',
'aW4oJycpK2A8dHIgc3R5bGU9ImZvbnQtd2VpZ2h0OjcwMDtiYWNrZ3JvdW5kOnZhcigtLXNvZnQp',
'Ij48dGQ+2KfZhNil2KzZhdin2YTZijwvdGQ+PHRkPiR7Zm10KFMub3Blbil9PC90ZD48dGQ+JHtm',
'bXQoQy5ULnJlYytDLlQueGluKX08L3RkPjx0ZD4ke2ZtdChDLlQucmV0KX08L3RkPjx0ZD4ke2Zt',
'dChDLlQuaXNzKX08L3RkPjx0ZD4ke2ZtdChDLlQueG91dCtDLlQuYWRqKX08L3RkPjx0ZD4ke2Zt',
'dChTLmNsb3NlKX08L3RkPjx0ZD4ke2ZtdChDLlQuZG1nKX08L3RkPjx0ZD48L3RkPjwvdHI+YCl9',
'PHAgY2xhc3M9Im11dCI+wqvZiNin2LHYr8K7ID0g2KfYs9iq2YTYp9mFICsg2KrYrdmI2YrZhCDZ',
'iNin2LHYryArINiu2LHZiNisINmF2YYg2KfZhNmB2K3YtS/YudmI2K/YqSDZhdmGINin2YTYpdi1',
'2YTYp9itICsg2KrYs9mI2YrYqSDYqNin2YTYstmK2KfYr9ipLiDCq9i12KfYr9ixINii2K7YscK7',
'ID0g2KrYrdmI2YrZhCDYtdin2K/YsSArINiq2LPZiNmK2Kkg2KjYp9mE2LnYrNiyLjwvcD48L2Rp',
'dj4KICA8ZGl2IGNsYXNzPSJjYXJkIj48aDI+2KrZgdi12YrZhCDYp9mE2KPYtdmG2KfZgTwvaDI+',
'PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbTo4cHgiPjxsYWJlbD7YqNit2Ks8',
'aW5wdXQgaWQ9ImJxIiB2YWx1ZT0iJHtlc2ModWkuYnF8fCcnKX0iPjwvbGFiZWw+PGxhYmVsIHN0',
'eWxlPSJmbGV4OjAgMCBhdXRvO2FsaWduLXNlbGY6ZW5kIj48aW5wdXQgdHlwZT0iY2hlY2tib3gi',
'IGRhdGEtcGY9ImFsbCIgJHt1aS5wZi5hbGw/J2NoZWNrZWQnOicnfSBzdHlsZT0id2lkdGg6YXV0',
'byI+INil2LjZh9in2LEg2KfZhNij2LXZhtin2YEg2KjYr9mI2YYg2K3YsdmD2Kk8L2xhYmVsPjwv',
'ZGl2PjxkaXYgaWQ9Imxpc3QiPiR7YmFsVGFibGUoKX08L2Rpdj48L2Rpdj4KICA8ZGl2IGNsYXNz',
'PSJjYXJkIj48aDI+2YHYrdmI2LXYp9iqINin2YTZhdi32KfYqNmC2KkgPHNwYW4gY2xhc3M9InBp',
'bGwgJHtuYj8nbG93Jzpudz8nd2Fybic6J29rJ30iPiR7bmI/bmIrJyDYrti32KMnOm53P253Kycg',
'2YXZhNin2K3YuNipJzon2LPZhNmK2YUnfTwvc3Bhbj48L2gyPjx1bCBjbGFzcz0ibGlzdCI+JHtj',
'ay5tYXAoeD0+YDxsaT48c3Bhbj4ke3gucz09PSdvayc/J+KchSc6eC5zPT09J2JhZCc/J+KdjCc6',
'J+KaoO+4jyd9ICR7ZXNjKHgudCl9PC9zcGFuPjxzcGFuIGNsYXNzPSJtdXQiIHN0eWxlPSJ0ZXh0',
'LWFsaWduOmVuZCI+JHtlc2MoeC5kKX08L3NwYW4+PC9saT5gKS5qb2luKCcnKX08L3VsPjwvZGl2',
'PmB9OwpmdW5jdGlvbiBjc3ZCYWwoKXtjb25zdCByPXBmUmFuZ2UoKSxDPWNhbGMoci5mcm9tLHIu',
'dG8sZmlsdGVyKSxTPXNlcmllcyhyLmZyb20sci50byxmaWx0ZXIsZWZmR3JhbihyKSk7CiAgY3N2',
'KCdiYWxhbmNlcy0nK3IuZnJvbSsnXycrci50bysnLmNzdicsW1snUGVyaW9kJywnT3BlbmluZycs',
'J1JlY2VpcHQnLCdSZXR1cm5lZCBPSycsJ1RyYW5zZmVyIGluJywnSXNzdWUnLCdUcmFuc2ZlciBv',
'dXQnLCdBZGp1c3QgKC0pJywnQ2xvc2luZycsJ0RhbWFnZWQgcmV0dXJuZWQnLCdCYXNpcyddLC4u',
'LlMuQi5tYXAoYj0+W2IubCxiLm9wZW4sYi5yZWMsYi5yZXQsYi54aW4sYi5pc3MsYi54b3V0LGIu',
'YWRqLGIuY2xvc2UsYi5kbWcsYi5lc3Q/J2VzdGltYXRlZCc6J2FjdHVhbCddKSxbXSxbJ0l0ZW0g',
'SUQnLCdJdGVtIENvZGUnLCdEZXNjcmlwdGlvbicsJ09wZW5pbmcnLCdSZWNlaXB0JywnUmV0dXJu',
'ZWQgT0snLCdUcmFuc2ZlciBpbicsJ0lzc3VlJywnVHJhbnNmZXIgb3V0JywnQWRqdXN0ICgtKScs',
'J0Nsb3NpbmcnLCdEYW1hZ2VkIHJldHVybmVkJ10sLi4uYmFsUm93cyhDKS5tYXAoeD0+W3guaWQs',
'QllbeC5pZF0uY29kZSxCWVt4LmlkXS5uYW1lLHgub3Blbix4LnJlYyx4LnJldCx4Lnhpbix4Lmlz',
'cyx4LnhvdXQseC5hZGoseC5jbG9zZSx4LmRtZ10pLFsnVE9UQUwnLCcnLCcnLEMuVC5vcGVuLEMu',
'VC5yZWMsQy5ULnJldCxDLlQueGluLEMuVC5pc3MsQy5ULnhvdXQsQy5ULmFkaixDLlQuY2xvc2Us',
'Qy5ULmRtZ11dKX0Kd2luZG93Ll9fYmI9e2NhbGMsc2VyaWVzLGNoZWNrcyxhbGxFdmVudHMscGZS',
'YW5nZSxlZmZEYXRlLGdldCBPUEVOX0RBVEUoKXtyZXR1cm4gT1BFTl9EQVRFfX07CgovKiAtLS0t',
'LS0tLS0tIGZpeCBhIGZsYWdnZWQgbW92ZW1lbnQgc3RyYWlnaHQgZnJvbSB0aGUgYWxlcnQgLS0t',
'LS0tLS0tLSAqLwpjb25zdCBGSVhGPXsn2KfZhNmF2K7YstmGINmG2KfZgti1Jzond2gnLCfYsdmC',
'2YUg2KfZhNil2LDZhiDZhtin2YLYtSc6J3JlZicsJ9in2YTZhdiz2KrZhNmFINmG2KfZgti1Jzon',
'cmVjdicsJ9in2YTZhdmP2LPZhNmQ2ZHZhSDZhtin2YLYtSc6J2hhbmQnLCfYqNin2YbYqti42KfY',
'sSDYp9mE2KrZiNmC2YrYuSc6J3dzaWcnfTsKZnVuY3Rpb24gZml4VHgoaWQpewogIGNvbnN0IHQ9',
'VFguZmluZCh4PT54LmlkPT09aWQpO2lmKCF0KXJldHVybiB0b2FzdCgn2KfZhNit2LHZg9ipINiv',
'2Yog2YXYtCDZhdmI2KzZiNiv2KknKTsKICBjb25zdCBjPWNoZWNrKHQpLGY9RklYRltjXXx8Jycs',
'aGVhZD1gPGgyPiR7dG5hbWUodC50eXBlKX0gwrcgPGJkaT4ke2VzYyhCWVt0Lml0ZW1dPy5uYW1l',
'fHx0Lml0ZW0pfTwvYmRpPjwvaDI+PHAgY2xhc3M9Im11dCI+JHtlc2ModC5kYXRlKX0gwrcg2KfZ',
'hNmD2YXZitipICR7Zm10KHQucXR5KX0ke3Qud2g/JyDCtyAnK2VzYyh0LndoKTonJ30gwrcg2KXY',
'sNmGICR7ZXNjKHQucmVmfHwn4oCUJyl9PC9wPmA7CiAgY29uc3QgY2xvc2U9JzxidXR0b24gdHlw',
'ZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2LrZhNin2YI8L2J1dHRv',
'bj4nOwogIGlmKCFjKXskKCcjZGxnJykuaW5uZXJIVE1MPWhlYWQrJzxwPtin2YTYrdix2YPYqSDY',
'r9mKINiz2YTZitmF2Kkg2YjZhdmB2YrYtCDYudmE2YrZh9inINmF2YTYp9it2LjYp9iqLjwvcD48',
'ZGl2IGNsYXNzPSJyb3ciPicrY2xvc2UrJzwvZGl2Pic7aWYoISQoJyNkbGcnKS5vcGVuKSQoJyNk',
'bGcnKS5zaG93TW9kYWwoKTtyZXR1cm59CiAgaWYoYz09PSfYsdmC2YUg2LXZhtmBINi62YrYsSDZ',
'hdi52LHZiNmBJ3x8Yz09PSfYqtit2YjZitmEINi62YrYsSDZhdiq2YjYp9iy2YYnfHwoIUdTJiZ0',
'LnNoZWV0KSl7CiAgICBjb25zdCB3aHk9Yz09PSfYqtit2YjZitmEINi62YrYsSDZhdiq2YjYp9iy',
'2YYnPyfYp9mE2KrYrdmI2YrZhCDYr9mHINmD2YXZitmR2KrYpyDYp9mE2LXYp9iv2LEg2YjYp9mE',
'2YjYp9ix2K8g2YHZitmHINmF2LQg2YXYqtiz2KfZiNmK2KrZitmGLiDYtNmI2YHZiiDYp9mE2K3Y',
'sdmD2KrZitmGINmB2Yog2KfZhNiz2KzZhNiMINmI2KPZhNi62Yog2KfZhNi62YTYtyDZiNiz2KzZ',
'kdmE2YrZhyDZhdmGINis2K/ZitivLic6Yz09PSfYsdmC2YUg2LXZhtmBINi62YrYsSDZhdi52LHZ',
'iNmBJz8n2LHZgtmFINin2YTYtdmG2YEg2YXYtCDZhdmI2KzZiNivINmB2Yog2YLYp9im2YXYqSDY',
'p9mE2KPYtdmG2KfZgS4g2KPZhNi62Yog2KfZhNit2LHZg9ipINmI2LPYrNmR2YTZitmH2Kcg2KjY',
'p9mE2LXZhtmBINin2YTYtditLic6J9in2YTYrdix2YPYqSDYr9mKINis2KfZitipINmF2YYg2KfZ',
'hNi02YrYqiDYp9mE2KPYtdmE2Yog2YjZhdiq2KrYudiv2YTYtCDZhdmGINmH2YbYpy4g2LnYr9mR',
'2YTZitmH2Kcg2YXZhiDYqtin2KggQXBwX1RyYW5zYWN0aW9ucyDZgdmKINin2YTYtNmK2KouJzsK',
'ICAgICQoJyNkbGcnKS5pbm5lckhUTUw9aGVhZCtgPHA+PHNwYW4gY2xhc3M9InBpbGwgd2FybiI+',
'JHtlc2MoYyl9PC9zcGFuPjwvcD48cD4ke3doeX08L3A+PGRpdiBjbGFzcz0icm93Ij48YnV0dG9u',
'IHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJ0b2xvZyIgZGF0YS1xPSIk',
'e2VzYyh0LnhyZWZ8fHQucmVmfHx0Lml0ZW0pfSI+2KfZgdiq2K3ZiiDYp9mE2LPYrNmEINi52YTZ',
'iSDYp9mE2K3YsdmD2Kkg2K/ZijwvYnV0dG9uPiR7Y2xvc2V9PC9kaXY+YDtpZighJCgnI2RsZycp',
'Lm9wZW4pJCgnI2RsZycpLnNob3dNb2RhbCgpO3JldHVybn0KICBjb25zdCBsZWdzPXQueHJlZj9U',
'WC5maWx0ZXIoeD0+eC54cmVmPT09dC54cmVmJiZ4Lml0ZW09PT10Lml0ZW0pOlt0XSxwZW9wbGU9',
'Wy4uLm5ldyBTZXQoQkFTRS5wZW9wbGUubWFwKHA9PnBbMV0pLmZpbHRlcihCb29sZWFuKSldOwog',
'IGNvbnN0IG5lZWQ9az0+Zj09PWs/JyBzdHlsZT0ib3V0bGluZTozcHggc29saWQgdmFyKC0tYmFk',
'KTtib3JkZXItcmFkaXVzOjhweCInOicnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxmb3JtIGlk',
'PSJmaXhGb3JtIiBkYXRhLWlkPSIke2VzYyh0LmlkKX0iPiR7aGVhZH08cD48c3BhbiBjbGFzcz0i',
'cGlsbCB3YXJuIj4ke2VzYyhjKX08L3NwYW4+ICR7bGVncy5sZW5ndGg+MT8nPHNwYW4gY2xhc3M9',
'Im11dCI+KNin2YTYqti52K/ZitmEINio2YrYqti32KjZgiDYudmE2Ykg2LfYsdmB2Yog2KfZhNiq',
'2K3ZiNmK2YQpPC9zcGFuPic6Jyd9PC9wPjxkaXYgY2xhc3M9ImZvcm0iPgogIDxsYWJlbD7Yp9mE',
'2KrYp9ix2YrYrjxpbnB1dCBuYW1lPSJkYXRlIiB0eXBlPSJkYXRlIiB2YWx1ZT0iJHtlc2MoU3Ry',
'aW5nKHQuZGF0ZSkuc2xpY2UoMCwxMCkpfSI+PC9sYWJlbD4KICA8bGFiZWwke25lZWQoJ3doJyl9',
'Ptin2YTZhdiu2LLZhjxzZWxlY3QgbmFtZT0id2giICR7V0guaW5jbHVkZXModC53aCk/J2Rpc2Fi',
'bGVkJzonJ30+PG9wdGlvbiB2YWx1ZT0iIj7Yp9iu2KrYp9ix2Yo8L29wdGlvbj4ke1dILm1hcCh3',
'PT5gPG9wdGlvbiAke3Qud2g9PT13PydzZWxlY3RlZCc6Jyd9PiR7d308L29wdGlvbj5gKS5qb2lu',
'KCcnKX08L3NlbGVjdD48L2xhYmVsPgogIDxsYWJlbCR7bmVlZCgncmVmJyl9Ptix2YLZhSDYp9mE',
'2KXYsNmGPGlucHV0IG5hbWU9InJlZiIgdmFsdWU9IiR7ZXNjKHQucmVmKX0iIGF1dG9jb21wbGV0',
'ZT0ib2ZmIj48L2xhYmVsPgogIDxsYWJlbCR7bmVlZCgncmVjdicpfT7Yp9mE2YXYs9iq2YTZhTxp',
'bnB1dCBuYW1lPSJyZWN2IiBsaXN0PSJmeHAiIHZhbHVlPSIke2VzYyh0LnJlY3YpfSIgYXV0b2Nv',
'bXBsZXRlPSJvZmYiPjwvbGFiZWw+CiAgPGxhYmVsJHtuZWVkKCdoYW5kJyl9Ptin2YTZhdmP2LPZ',
'hNmQ2ZHZhTxpbnB1dCBuYW1lPSJoYW5kIiBsaXN0PSJmeHAiIHZhbHVlPSIke2VzYyh0LmhhbmQp',
'fSIgYXV0b2NvbXBsZXRlPSJvZmYiPjwvbGFiZWw+PGRhdGFsaXN0IGlkPSJmeHAiPiR7cGVvcGxl',
'Lm1hcChwPT5gPG9wdGlvbiB2YWx1ZT0iJHtlc2MocCl9Ij5gKS5qb2luKCcnKX08L2RhdGFsaXN0',
'PgogIDxsYWJlbD7Yp9mE2LPZitix2YrYp9mEPGlucHV0IG5hbWU9InNlcmlhbCIgdmFsdWU9IiR7',
'ZXNjKHQuc2VyaWFsKX0iPjwvbGFiZWw+PGxhYmVsPtin2YTZhdmI2YLYuTxpbnB1dCBuYW1lPSJs',
'b2MiIHZhbHVlPSIke2VzYyh0LmxvYyl9Ij48L2xhYmVsPjxsYWJlbD7ZhdmE2KfYrdi42KfYqjxp',
'bnB1dCBuYW1lPSJub3RlcyIgdmFsdWU9IiR7ZXNjKHQubm90ZXMpfSI+PC9sYWJlbD48L2Rpdj4K',
'ICAke25lZWRTaWduKHQpP2A8cCBjbGFzcz0ibXV0Ij7Yrdin2YTYqSDYp9mE2KfYudiq2YXYp9iv',
'OiDYp9mE2YXYrtiy2YYgJHtTdHJpbmcodC53c2lnKS5zdGFydHNXaXRoKCdZZXMnKT8n2YXZiNmC',
'2ZHYuSc6J9io2KfZhtiq2LjYp9ixINin2YTYqtmI2YLZiti5J30gwrcg2KfZhNmD2YfYsdio2KfY',
'oSAke1N0cmluZyh0LmVzaWcpLnN0YXJ0c1dpdGgoJ1llcycpPyfZhdmI2YLZkdi5Jzon2KjYp9mG',
'2KrYuNin2LEg2KfZhNiq2YjZgtmK2LknfTwvcD5gOicnfQogIDxkaXYgaWQ9ImZpeEVyciIgc3R5',
'bGU9ImNvbG9yOnZhcigtLWJhZCk7Zm9udC13ZWlnaHQ6NzAwO21pbi1oZWlnaHQ6MS40ZW0iPjwv',
'ZGl2PjxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4INin2YTY',
'qti52K/ZitmEPC9idXR0b24+JHtjbG9zZX08L2Rpdj48L2Zvcm0+YDsKICBpZighJCgnI2RsZycp',
'Lm9wZW4pJCgnI2RsZycpLnNob3dNb2RhbCgpO2NvbnN0IGVsPSQoJyNmaXhGb3JtJylbZj09PSd3',
'c2lnJz8nd3NpZyc6Znx8J3JlZiddO2VsPy5mb2N1cz8uKCl9CmFzeW5jIGZ1bmN0aW9uIGZpeFNh',
'dmUoZm9ybSl7CiAgY29uc3QgaWQ9Zm9ybS5kYXRhc2V0LmlkLHQ9VFguZmluZCh4PT54LmlkPT09',
'aWQpLGVycj0kKCcjZml4RXJyJyk7aWYoIXQpcmV0dXJuOwogIGNvbnN0IGxlZ3M9dC54cmVmP1RY',
'LmZpbHRlcih4PT54LnhyZWY9PT10LnhyZWYmJnguaXRlbT09PXQuaXRlbSk6W3RdLHY9az0+Zm9y',
'bVtrXT9mb3JtW2tdLnZhbHVlLnRyaW0oKTonJzsKICBjb25zdCBwPXtkYXRlOnYoJ2RhdGUnKXx8',
'dC5kYXRlLHJlZjp2KCdyZWYnKSxyZWN2OnYoJ3JlY3YnKSxoYW5kOnYoJ2hhbmQnKSxzZXJpYWw6',
'dignc2VyaWFsJyksbG9jOnYoJ2xvYycpLG5vdGVzOnYoJ25vdGVzJyl9OwogIGlmKCFXSC5pbmNs',
'dWRlcyh0LndoKSlwLndoPXYoJ3doJyk7CiAgaWYoIVdILmluY2x1ZGVzKHQud2gpJiYhcC53aCly',
'ZXR1cm4gZXJyLnRleHRDb250ZW50PSfYp9iu2KrYp9ix2Yog2KfZhNmF2K7YstmGJzsKICBjb25z',
'dCBpZHM9W3QuaWQsLi4ubGVncy5maWx0ZXIoeD0+eC5pZCE9PXQuaWQpLm1hcCh4PT54LmlkKV07',
'bGV0IG9rPXRydWU7CiAgaWYoR1Mpb2s9YXdhaXQgc2hlZXRPcCgndXBkYXRlVHgnLFtpZHMscF0p',
'O2Vsc2UgZm9yKGNvbnN0IHggb2YgbGVncyl7Y29uc3QgcT17Li4ueCwuLi5wfTtpZih4LmlkIT09',
'dC5pZClxLndoPXgud2g7b2s9YXdhaXQgd3JpdGUoJ3R4Jyx4LmlkLHEpO2lmKCFvaylicmVha30K',
'ICBpZighb2spe2Vyci50ZXh0Q29udGVudD0n2KfZhNit2YHYuCDZhNmFINmK2KrZhS4g2KfYqtij',
'2YPYr9mKINmF2YYg2KfZhNin2KrYtdin2YQnO3JldHVybn0KICAkKCcjZGxnJykuY2xvc2UoKTt0',
'b2FzdCgn2KrZhSDYqti52K/ZitmEINin2YTYrdix2YPYqScpO3JlbmRlcigpfQovKiAtLS0tLS0t',
'LS0tIGV2ZW50cyAtLS0tLS0tLS0tICovCmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNr',
'JyxlPT57Y29uc3QgcT1lLnRhcmdldC5jbG9zZXN0Py4oJ1tkYXRhLXBmcV0nKTtpZihxKXBmUXVp',
'Y2socS5kYXRhc2V0LnBmcSk7Y29uc3QgeD1lLnRhcmdldC5jbG9zZXN0Py4oJ1tkYXRhLWZpeF0n',
'KTtpZih4KXtlLnByZXZlbnREZWZhdWx0KCk7Zml4VHgoeC5kYXRhc2V0LmZpeCl9fSk7CmRvY3Vt',
'ZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsZT0+e2lmKGUudGFyZ2V0LmlkPT09J2ZpeEZv',
'cm0nKXtlLnByZXZlbnREZWZhdWx0KCk7Zml4U2F2ZShlLnRhcmdldCl9fSk7CmNvbnN0IExJU1RT',
'PXtiYWw6YmFsVGFibGUsaXRlbXM6aXRlbXNUYWJsZSxzdG9jazpzdG9ja1RhYmxlLGxvZzpsb2dU',
'YWJsZSxsYWJlbHM6bGFiZWxHcmlkLHRjYXQ6dGNUYWJsZX07CmNvbnN0IHJlbGlzdD0oKT0+eyQo',
'JyNsaXN0JykuaW5uZXJIVE1MPUxJU1RTW3ZpZXddKCk7aWYodmlldz09PSdsYWJlbHMnKWRyYXdR',
'UigpfTsKd2luZG93LkJCSD17c2F2ZUJyYW5kOnA9PndpbmRvdy5CQlUmJiFCQlUuY2FuKCdhZG1p',
'bicpP1Byb21pc2UucmVzb2x2ZShmYWxzZSk6c2F2ZUJyYW5kKHtjb21wYW55OmJyYW5kLmNvbXBh',
'bnksdGl0bGU6YnJhbmQudGl0bGUsbG9nbzpicmFuZC5sb2dvLHByZWZzOnB9KSxnbzprPT5nbyhr',
'KSxzYXZlVXNlcnM6dT0+c2F2ZUJyYW5kKHtjb21wYW55OmJyYW5kLmNvbXBhbnksdGl0bGU6YnJh',
'bmQudGl0bGUsbG9nbzpicmFuZC5sb2dvLHVzZXJzOnV9KSx0b2FzdDptPT50b2FzdChtKSxwYWdl',
'czooKT0+UEFHRVN9Owpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdiYnAnLCgpPT57aWYod2lu',
'ZG93LkJCVSYmIUJCVS5wYWdlKHZpZXcpKXZpZXc9J2Rhc2gnO3JlbmRlcigpfSk7ZG9jdW1lbnQu',
'YWRkRXZlbnRMaXN0ZW5lcignYmJwLWxvZ2luJywoKT0+e3ZpZXc9J2Rhc2gnO3JlbmRlcih0cnVl',
'KX0pO2RvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2JicC1zb2Z0JywoKT0+cmVuZGVyKCkpOwpj',
'b25zdCBhcm09KGIsdCk9PntpZihiLmRhdGFzZXQuYXJtZWQpcmV0dXJuIHRydWU7Yi5kYXRhc2V0',
'LmFybWVkPTE7Yi50ZXh0Q29udGVudD10O3JldHVybiBmYWxzZX07CmRvY3VtZW50LmFkZEV2ZW50',
'TGlzdGVuZXIoJ2NsaWNrJyxhc3luYyBlPT57CiAgY29uc3QgYj1lLnRhcmdldC5jbG9zZXN0KCdi',
'dXR0b24nKTtpZighYilyZXR1cm47Y29uc3QgZD1iLmRhdGFzZXQ7CiAgaWYoZC5tZSlCQlUubWUo',
'KTtlbHNlIGlmKGQuc2t5KXRvZ2dsZVNreSgpO2Vsc2UgaWYoZC5sYW5nKXtCQkwudG9nZ2xlKCk7',
'JCgnI2RsZycpLmNsb3NlKCk7cmVuZGVyKCl9CiAgZWxzZSBpZihkLmdvKWdvKGQuZ28pOwogIGVs',
'c2UgaWYoZC5maWx0ZXIpe2ZpbHRlcj1maWx0ZXI9PT1kLmZpbHRlcj8nJzpkLmZpbHRlcjtyZW5k',
'ZXIodHJ1ZSl9CiAgZWxzZSBpZihkLml0ZW0pc2hvd0l0ZW0oZC5pdGVtKTsKICBlbHNlIGlmKGQu',
'cGFnZSl7dWkucGFnZSs9K2QucGFnZTtMSVNUU1t2aWV3XT9yZWxpc3QoKTpyZW5kZXIoKX0KICBl',
'bHNlIGlmKGQudHQpe2RpcnR5PWZhbHNlO3VpLnR4VHlwZT1kLnR0O3JlbmRlcigpfQogIGVsc2Ug',
'aWYoZC5hY3Q9PT0nY2xvc2UnKSQoJyNkbGcnKS5jbG9zZSgpOwogIGVsc2UgaWYoZC5hY3Q9PT0n',
'bmV3aXRlbScpaXRlbUZvcm0oKTsKICBlbHNlIGlmKGQuYWN0PT09J2VkaXRpdGVtJylpdGVtRm9y',
'bShCWVtkLmlkXSk7CiAgZWxzZSBpZihkLmFjdD09PSd0eGZvcicpe3VpLnR4SXRlbT1kLmlkO3Vp',
'LnR4V2g9dmlldz09PSdjb3VudCc/dWkuY3doOnVpLnR4V2g7JCgnI2RsZycpLmNsb3NlKCk7Z28o',
'J21vdmUnKX0KICBlbHNlIGlmKGQuYWN0PT09J2NhbScpc3RhcnRDYW0oKTsKICBlbHNlIGlmKGQu',
'YWN0PT09J3Jlc2V0Jyl7dWkuZG9uZT17fTt1aS5jdXI9bnVsbDtrZWVwKCk7cmVuZGVyKCl9CiAg',
'ZWxzZSBpZihkLmFjdD09PSdzaGVldCcpc2hlZXQoKTsKICBlbHNlIGlmKGQuYWN0PT09J3ByaW50',
'Jylkb1ByaW50KCk7CiAgZWxzZSBpZihkLmFjdD09PSduZXdjdXN0Jyl7Y2Y9e3dobzonJyxoYW5k',
'OnVpLndob3x8JycsZGF0ZTp0b2RheSgpLG5vdGVzOicnLGxpbmVzOlt7bmFtZTonJyxjb2RlOicn',
'LHNlcmlhbDonJyxxdHk6MSxjb25kOkNPTkRTWzBdLHBob3RvOicnfV19O2RyYXdDRigpfQogIGVs',
'c2UgaWYoZC5hY3Q9PT0nYWRkbGluZScpe2NmLmxpbmVzLnB1c2goe25hbWU6JycsY29kZTonJyxz',
'ZXJpYWw6JycscXR5OjEsY29uZDpDT05EU1swXSxwaG90bzonJ30pO2RyYXdDRigpfQogIGVsc2Ug',
'aWYoZC5ybWxpbmUhPT11bmRlZmluZWQpe2NmLmxpbmVzLnNwbGljZSgrZC5ybWxpbmUsMSk7ZHJh',
'd0NGKCl9CiAgZWxzZSBpZihkLmFjdD09PSd0Y25ldycpdGNFZGl0KG51bGwpOwogIGVsc2UgaWYo',
'ZC5hY3Q9PT0ndGNpbXAnKXRjSW1wRGxnKCk7CiAgZWxzZSBpZihkLmFjdD09PSd0Y3BhcnNlJyl0',
'Y1ByZXZpZXcoKTsKICBlbHNlIGlmKGQuYWN0PT09J3RjdG1wbCcpY3N2KCd0b29scy10ZW1wbGF0',
'ZS5jc3YnLFtbJ9in2YTYtdmG2YEnLCfYp9mE2YbZiNi5IC8g2KfZhNmF2YjYr9mK2YQnLCfYudiv',
'2K8g2KfZhNmC2LfYuScsJ9in2YTYudiv2K8nLCfYp9mE2YXZiNmC2LknLCfYp9mE2K3Yp9mE2Kkn',
'LCfYp9mE2YXYrdiq2YjZitin2KonLCfZhdmE2KfYrdi42KfYqiddLFsn2YXZgdin2KrZititINio',
'2YTYr9mKJywn2LfZgtmFIDEgLSDZhdmI2K/ZitmEIEEnLCcxMicsJzEnLCfYr9mI2YTYp9ioIDMn',
'LCdVc2VkICYgV29ya2luZycsJ9mF2YYgNiDYpdmE2YkgMzIg2YXZhNmFJywnJ10sWyfZhdmB2KfY',
'qtmK2K0g2KjZhNiv2YonLCfYt9mC2YUgMiAtINmF2YjYr9mK2YQgQicsJzknLCcxJywn2K/ZiNmE',
'2KfYqCAzJywnVXNlZCAmIFdvcmtpbmcnLCcnLCcnXSxbJ9mF2YHZgycsJ9i52KfYr9mKIDYg2YXZ',
'hNmFJywnMScsJzUnLCfYsdmBIDInLCdOZXcgLyBVbnVzZWQnLCcnLCcnXV0pCiAgZWxzZSBpZihk',
'LmFjdD09PSd0Y2dvJyl7aWYoIXRjSW1wPy5sZW5ndGgpcmV0dXJuO2IuZGlzYWJsZWQ9dHJ1ZTtp',
'Zihhd2FpdCB3cml0ZUJ1bGsoJ3RjYXQnLHRjSW1wKSl7dGNJbXA9bnVsbDskKCcjZGxnJykuY2xv',
'c2UoKTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYp9iz2KrZitix2KfYryDYp9mE2YLYp9im2YXYqScp',
'fWVsc2UgYi5kaXNhYmxlZD1mYWxzZX0KICBlbHNlIGlmKGQuYWN0PT09J3RjY3N2Jyljc3YoJ3Rv',
'b2xzLWNhdGFsb2cuY3N2JyxbWydDb2RlJywnSXRlbScsJ01vZGVsJywnUGllY2VzJywnUXR5Jywn',
'TG9jYXRpb24nLCdDb25kaXRpb24nLCdDb250ZW50cycsJ05vdGVzJywnT3V0IHdpdGgnXSwuLi50',
'Y1VuaXRzKCkubWFwKHU9Plt1Lm5vLHUuaXRlbSx1Lm1vZGVsLHUucGllY2VzLHUucXR5LHUubG9j',
'LHUuY29uZCx1LmNvbnRlbnRzLHUubm90ZXMsdGNPdXQodSk/Lndob3x8JyddKV0pCiAgZWxzZSBp',
'ZihkLmFjdD09PSd0Y2xwcmludCcpZG9QcmludCh0Y1JlcG9ydCgnbGFiZWxzJykpOwogIGVsc2Ug',
'aWYoZC5hY3Q9PT0ndGNjcHJpbnQnKWRvUHJpbnQodGNSZXBvcnQoJ2NvdW50JykpOwogIGVsc2Ug',
'aWYoZC5hY3Q9PT0ndGNsd29yZCcpZG9Xb3JkKHRjUmVwb3J0KCdsYWJlbHMnKSwndG9vbHMtbGFi',
'ZWxzLmRvY3gnKTsKICBlbHNlIGlmKGQuYWN0PT09J3RjY3dvcmQnKWRvV29yZCh0Y1JlcG9ydCgn',
'Y291bnQnKSwndG9vbHMtY291bnQtc2hlZXQuZG9jeCcpOwogIGVsc2UgaWYoZC50Y3ZpZXcpdGNW',
'aWV3KGQudGN2aWV3KTsKICBlbHNlIGlmKGQudGNlZGl0KXRjRWRpdChkLnRjZWRpdCk7CiAgZWxz',
'ZSBpZihkLnRjZGVsKXtpZighYXJtKGIsJ9iq2KPZg9mK2K8g2KfZhNit2LDZgScpKXJldHVybjtp',
'Zihhd2FpdCB3cml0ZSgndGNhdCcsZC50Y2RlbCxudWxsKSl7JCgnI2RsZycpLmNsb3NlKCk7cmVu',
'ZGVyKCl9fQogIGVsc2UgaWYoZC50Y3Bhc3Mpe2NvbnN0IHU9ZXh0cmEudGNhdC5maW5kKHg9Pngu',
'aWQ9PT1kLnRjcGFzcyk7aWYodSl7dWkudHByZT17Y29kZTp1Lm5vLG5hbWU6dS5pdGVtKyh1Lm1v',
'ZGVsPycgLSAnK3UubW9kZWw6JycpfTskKCcjZGxnJykuY2xvc2UoKTtnbygndG9vbHMnKX19CiAg',
'ZWxzZSBpZihkLnRjcG5nKXtjb25zdCB1PWV4dHJhLnRjYXQuZmluZCh4PT54LmlkPT09ZC50Y3Bu',
'Zyk7aWYodSlxckNhbnZhcyh0Y1BheSh1KSw2MDApLnRvQmxvYihibD0+c2F2ZSgnUVItJyt1Lm5v',
'KycucG5nJyxibCkpfQogIGVsc2UgaWYoZC50Y3Bybil7Y29uc3QgdT1leHRyYS50Y2F0LmZpbmQo',
'eD0+eC5pZD09PWQudGNwcm4pO2lmKHUpZG9QcmludCh0Y1JlcG9ydCgnbGFiZWxzJyxbdV0pKX0K',
'ICBlbHNlIGlmKGQuY3ZpZXcpdmlld0N1c3QoZC5jdmlldyk7CiAgZWxzZSBpZihkLmNwcmludCl7',
'Y29uc3QgYz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWQuY3ByaW50KTtpZihjKWRvUHJpbnQo',
'Y3VzdFJlcG9ydChjKSl9CiAgZWxzZSBpZihkLmN3b3JkKXtjb25zdCBjPWV4dHJhLmN1c3QuZmlu',
'ZCh4PT54LmlkPT09ZC5jd29yZCk7aWYoYylkb1dvcmQoY3VzdFJlcG9ydChjKSwnY3VzdG9keS0n',
'K2Mubm8rJy5kb2N4Jyl9CiAgZWxzZSBpZihkLmNjb3B5KWNvcHlSZXBvcnQoKTsKICBlbHNlIGlm',
'KGQuY2JhY2spe2NvbnN0W2lkLGtdPWQuY2JhY2suc3BsaXQoJ3wnKSxjPWV4dHJhLmN1c3QuZmlu',
'ZCh4PT54LmlkPT09aWQpO2lmKGMpe2IuZGlzYWJsZWQ9dHJ1ZTtjb25zdCBsaW5lcz1jLmxpbmVz',
'Lm1hcCgobCxpKT0+aT09PStrP3suLi5sLGJhY2s6dG9kYXkoKX06bCk7aWYoYXdhaXQgd3JpdGUo',
'J2N1c3QnLGlkLHsuLi5jLGxpbmVzfSkpe3JlbmRlcigpO3ZpZXdDdXN0KGlkKX19fQogIGVsc2Ug',
'aWYoZC5jZGVsKXtpZighYXJtKGIsJ9iq2KPZg9mK2K8g2K3YsNmBINin2YTYs9mG2K8nKSlyZXR1',
'cm47Y29uc3QgYz1leHRyYS5jdXN0LmZpbmQoeD0+eC5pZD09PWQuY2RlbCk7aWYoYyYmYXdhaXQg',
'd3JpdGUoJ2N1c3QnLGMuaWQsbnVsbCkpeyQoJyNkbGcnKS5jbG9zZSgpO3JlbmRlcigpfX0KICBl',
'bHNlIGlmKGQuYWN0PT09J2NvcHknKWNvcHlSZXBvcnQoKTsKICBlbHNlIGlmKGQuZGVseWVhcilk',
'ZWxQYXN0KGQuZGVseWVhcik7CiAgZWxzZSBpZihkLmFjdD09PSd3b3JkJylkb1dvcmQoKTsKICBl',
'bHNlIGlmKGQuYWN0PT09J3hscycpZG9Dc3YoKTsKICBlbHNlIGlmKGQuYWN0PT09J25vbG9nbycp',
'e2IuZGlzYWJsZWQ9dHJ1ZTthd2FpdCBzYXZlQnJhbmQoey4uLmJyYW5kLGxvZ286Jyd9KTtyZW5k',
'ZXIoKX0KICBlbHNlIGlmKGQuYWN0PT09J2NzdlN0b2NrJyljc3YoJ3N0b2NrLmNzdicsW1snSUQn',
'LCdJdGVtIENvZGUnLCdEZXNjcmlwdGlvbicsJ1VuaXQnLCdBQkVTTycsJ0FFU08nLCdUb3RhbCcs',
'J1N0YXR1cyddLC4uLklURU1TLm1hcChpPT5baS5pZCxpLmNvZGUsaS5uYW1lLGkudW5pdCxhdihp',
'LmlkLCdBQkVTTycpLGF2KGkuaWQsJ0FFU08nKSxhdihpLmlkKSxzdGF0dXMoaSldKV0pOwogIGVs',
'c2UgaWYoZC5hY3Q9PT0nY3N2TG9nJyljc3YoJ3RyYW5zYWN0aW9ucy5jc3YnLFtbJ0RhdGUnLCdU',
'eXBlJywnSXRlbSBJRCcsJ0l0ZW0gQ29kZScsJ1dhcmVob3VzZScsJ1F0eScsJ1JlZiBOLicsJ1Jl',
'Y2VpdmVkIEJ5JywnSGFuZGVkIE92ZXIgQnknLCdDb25kaXRpb24nLCdTZXJpYWwnLCdMb2NhdGlv',
'bicsJ1RyYW5zZmVyIFJlZicsJ1JlbWFya3MnLCdFbnRlcmVkIEJ5JywnRW50ZXJlZCBBdCddLC4u',
'LlsuLi5UWCwuLi5oaXN0LC4uLlBBU1RdLm1hcCh0PT5bdC5kYXRlLHQudHlwZSx0Lml0ZW0sQllb',
'dC5pdGVtXT8uY29kZSx0LndoLHQucXR5LHQucmVmLHQucmVjdix0LmhhbmQsdC5jb25kLHQuc2Vy',
'aWFsLHQubG9jLHQueHJlZix0Lm5vdGVzLHQuYnl8fCcnLHQudHN8fCcnXSldKTsKICBlbHNlIGlm',
'KGQuYWN0PT09J2NzdkJhbCcpY3N2QmFsKCk7CiAgZWxzZSBpZihkLmFjdD09PSd0b2xvZycpeyQo',
'JyNkbGcnKS5jbG9zZSgpO3VpLmhpc3RRPWQucXx8Jyc7dWkucGFnZT0wO2dvKCdsb2cnKX0KICBl',
'bHNlIGlmKGQuYWN0PT09J2NzdlJlcCcpY3N2KCdjb25zdW1wdGlvbi0nK3VpLm1vbnRoKycuY3N2',
'JyxbWydJdGVtIElEJywnSXRlbSBDb2RlJywnRGVzY3JpcHRpb24nLCdJc3N1ZWQnLCdSZXR1cm5l',
'ZCcsJ05ldCcsJ1lURCcsJ01vbnRobHkgYXZnJywnU3RvY2snLCdNb250aHMgb2YgY292ZXInXSwu',
'Li5yZXBvcnQoKS5tYXAocj0+W3IuaS5pZCxyLmkuY29kZSxyLmkubmFtZSxyLmlzcyxyLnJldCxy',
'Lm5ldCxyLnl0ZCwrci5hdmcudG9GaXhlZCgyKSxyLnN0LHIuY292ZXI9PW51bGw/Jyc6K3IuY292',
'ZXIudG9GaXhlZCgxKV0pXSk7CiAgZWxzZSBpZihkLnNpZ24pe2NvbnN0IHQ9ZXh0cmEudHguZmlu',
'ZCh4PT54LmlkPT09ZC5zaWduKTtpZih0KXtiLmRpc2FibGVkPXRydWU7Y29uc3QgbGVncz10Lnhy',
'ZWY/ZXh0cmEudHguZmlsdGVyKHg9PngueHJlZj09PXQueHJlZiYmeC5pdGVtPT09dC5pdGVtKTpb',
'dF0saWRzPWxlZ3MubWFwKHg9PnguaWQpLHJvbGU9QkJVLnVzZXIoKT8ucm9sZTtsZXQgb2s9ZmFs',
'c2U7CiAgICBpZihyb2xlPT09J2VsZWN0cmljYWwnKW9rPWF3YWl0IHNoZWV0T3AoJ3NpZ25FbGVj',
'dHJpY2FsJyxbaWRzXSk7CiAgICBlbHNlIGlmKHJvbGU9PT0na2VlcGVyJ3x8cm9sZT09PSdhZG1p',
'bicpe2lmKCFTdHJpbmcodC53c2lnKS5zdGFydHNXaXRoKCdZZXMnKSlvaz1hd2FpdCBzaGVldE9w',
'KCdzaWduV2FyZWhvdXNlJyxbaWRzXSk7ZWxzZXtjb25zdCB1aWQ9cHJvbXB0KCfYp9iz2YUg2YXY',
's9iq2K7Yr9mFINmF2LPYqtmE2YUg2KfZhNmD2YfYsdio2KfYoScpLHBpbj11aWQ/cHJvbXB0KCdQ',
'SU4g2YXYs9iq2YTZhSDYp9mE2YPZh9ix2KjYp9ihJyk6bnVsbDtpZih1aWQmJnBpbilvaz1hd2Fp',
'dCBzaGVldE9wKCdzaWduRWxlY3RyaWNhbEJ5UGluJyxbaWRzLHVpZCxwaW5dKX19CiAgICBlbHNl',
'IHRvYXN0KCfYtdmE2KfYrdmK2KrZgyDZhNinINiq2LPZhditINio2KfZhNiq2YjZgtmK2LknKTti',
'LmRpc2FibGVkPWZhbHNlO2lmKG9rKXJlbGlzdCgpfX0KICBlbHNlIGlmKGQudm9pZCl7aWYoIWFy',
'bShiLCfYqtij2YPZitivINin2YTYpdmE2LrYp9ihJykpcmV0dXJuO2NvbnN0IHJlYXNvbj1wcm9t',
'cHQoJ9in2YPYqtioINiz2KjYqCDYp9mE2KXZhNi62KfYoSAoMyDYo9it2LHZgSDYudmE2Ykg2KfZ',
'hNij2YLZhCknKTtpZighcmVhc29ufHxyZWFzb24udHJpbSgpLmxlbmd0aDwzKXtiLmRpc2FibGVk',
'PWZhbHNlO3JldHVybiB0b2FzdCgn2LPYqNioINin2YTYpdmE2LrYp9ihINmF2LfZhNmI2KgnKX1i',
'LmRpc2FibGVkPXRydWU7Y29uc3Qgb2s9YXdhaXQgc2hlZXRPcCgndm9pZFR4JyxbZC52b2lkLHJl',
'YXNvbi50cmltKCldKTtiLmRpc2FibGVkPWZhbHNlO2lmKG9rKXJlbGlzdCgpfQogIGVsc2UgaWYo',
'ZC5iYWNrKXtjb25zdCB0PWV4dHJhLnRvb2xzLmZpbmQoeD0+eC5pZD09PWQuYmFjayk7aWYodCl7',
'Yi5kaXNhYmxlZD10cnVlO2F3YWl0IHdyaXRlKCd0b29scycsdC5pZCx7Li4udCxiYWNrOnRvZGF5',
'KCl9KTtyZW5kZXIoKX19Cn0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZT0+',
'e2NvbnN0IHQ9ZS50YXJnZXQ7CiAgaWYoY2YmJnQuY2xvc2VzdCgnI2N1c3RGb3JtJykmJnQuZGF0',
'YXNldC5mKXtpZih0LmRhdGFzZXQuaSE9PXVuZGVmaW5lZCljZi5saW5lc1srdC5kYXRhc2V0Lmld',
'W3QuZGF0YXNldC5mXT10LnZhbHVlO2Vsc2UgY2ZbdC5kYXRhc2V0LmZdPXQudmFsdWV9CiAgaWYo',
'dC5jbG9zZXN0KCcjdHhGb3JtLCN0b29sRm9ybSwjY291bnRGb3JtLCNicmFuZEZvcm0nKSlkaXJ0',
'eT10cnVlOwogIGlmKFsncScsJ2hpc3RRJywnbHEnLCd0cScsJ2JxJ10uaW5jbHVkZXModC5pZCkp',
'e3VpW3QuaWRdPXQudmFsdWU7dWkucGFnZT0wO3JlbGlzdCgpfQogIGlmKHQubmFtZT09PSdza3Un',
'KWhpbnQoKTsKfSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsYXN5bmMgZT0+',
'e2NvbnN0IHQ9ZS50YXJnZXQ7CiAgaWYoY2YmJnQuY2xvc2VzdCgnI2N1c3RGb3JtJykmJnQuZGF0',
'YXNldC5mJiZ0LnRhZ05hbWU9PT0nU0VMRUNUJyl7aWYodC5kYXRhc2V0LmkhPT11bmRlZmluZWQp',
'Y2YubGluZXNbK3QuZGF0YXNldC5pXVt0LmRhdGFzZXQuZl09dC52YWx1ZTtlbHNlIGNmW3QuZGF0',
'YXNldC5mXT10LnZhbHVlfQogIGlmKGNmJiZ0LmRhdGFzZXQucGhvdG8hPT11bmRlZmluZWQmJnQu',
'ZmlsZXNbMF0pe3RyeXtjb25zdCBkPWF3YWl0IHBob3RvU21hbGwodC5maWxlc1swXSksaWQ9dWlk',
'KCdwaCcpO1BIW2lkXT1kO2NvbnN0IGw9Y2YubGluZXNbK3QuZGF0YXNldC5waG90b107bC5waG90',
'bz1pZDtsLmlzbmV3PXRydWU7ZHJhd0NGKCl9Y2F0Y2goeCl7dG9hc3QoJ9iq2LnYsNixINiq2KzZ',
'h9mK2LIg2KfZhNi12YjYsdipJyl9cmV0dXJufQogIGlmKHQuY2xvc2VzdCgnI3R4Rm9ybSwjdG9v',
'bEZvcm0sI2NvdW50Rm9ybSwjYnJhbmRGb3JtJykpZGlydHk9dHJ1ZTsKICBpZih0LmlkPT09J3Rj',
'U2hlZXRTZWwnKXRjUGlja1NoZWV0KCt0LnZhbHVlKTsKICBlbHNlIGlmKHQuaWQ9PT0ndGNGaWxl',
'JyYmdC5maWxlc1swXSl0Y0ZpbGUodC5maWxlc1swXSk7CiAgZWxzZSBpZih0LmlkPT09J3Nob3Qn',
'JiZ0LmZpbGVzWzBdKXNob3QodC5maWxlc1swXSk7CiAgZWxzZSBpZih0LmlkPT09J2N3aCcpe3Vp',
'LmN3aD10LnZhbHVlO2tlZXAoKTt0LmJsdXIoKTtyZW5kZXIoKX0KICBlbHNlIGlmKHQuaWQ9PT0n',
'c3RhdHVzJyl7dWkuc3RhdHVzPXQudmFsdWU7dWkucGFnZT0wO3JlbGlzdCgpfQogIGVsc2UgaWYo',
'dC5pZD09PSdmaWx0ZXInKXtmaWx0ZXI9dC52YWx1ZTt1aS5wYWdlPTA7cmVsaXN0KCl9CiAgZWxz',
'ZSBpZih0LmlkPT09J21vbnRoJyYmdC52YWx1ZSl7dWkubW9udGg9dC52YWx1ZTt1aS5wYWdlPTA7',
'dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZih0LmlkPT09J3JlcFdoJyl7dWkucmVwV2g9dC52',
'YWx1ZTt1aS5wYWdlPTA7dC5ibHVyKCk7cmVuZGVyKCl9CiAgZWxzZSBpZihbJ3BUeXBlJywncE1v',
'bnRoJywncFdoJywncExvYycsJ2JsaW5kJywncFBlcnNvbicsJ3BBY3RpdmUnXS5pbmNsdWRlcyh0',
'LmlkKSl7dWlbdC5pZF09dC50eXBlPT09J2NoZWNrYm94Jz90LmNoZWNrZWQ6dC52YWx1ZTt0LmJs',
'dXIoKTtyZW5kZXIoKX0KICBlbHNlIGlmKHQuaWQ9PT0nbG9nb0ZpbGUnJiZ0LmZpbGVzWzBdKWxv',
'YWRMb2dvKHQuZmlsZXNbMF0pOwogIGVsc2UgaWYodC5pZD09PSdwYXN0RmlsZScmJnQuZmlsZXNb',
'MF0pe2ltcG9ydFBhc3QodC5maWxlc1swXSk7dC52YWx1ZT0nJ30KICBlbHNlIGlmKHQuaWQ9PT0n',
'eWVhcicpe3VpLnllYXI9dC52YWx1ZTt0LmJsdXIoKTtyZW5kZXIoKX0KICBlbHNlIGlmKHQuZGF0',
'YXNldD8ucGYpe2lmKHQuZGF0YXNldC5wZj09PSdhbGwnKXt1aS5wZi5hbGw9dC5jaGVja2VkO3Vp',
'LnBhZ2U9MDtyZW5kZXIoKX1lbHNle3BmU2V0KHQuZGF0YXNldC5wZix0LnZhbHVlKX19CiAgZWxz',
'ZSBpZih0LmlkPT09J21vcmVUeXBlJyYmdC52YWx1ZSl7dWkudHhUeXBlPXQudmFsdWU7dC5ibHVy',
'KCk7cmVuZGVyKCl9CiAgZWxzZSBpZih0LmZvcm0/LmlkPT09J3R4Rm9ybScmJnQubmFtZT09PSd3',
'aCcpdWkudHhXaD10LnZhbHVlOwp9KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0',
'Jyxhc3luYyBlPT57CiAgZS5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IGY9ZS50YXJnZXQsdj1PYmpl',
'Y3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGYpKSxidG49Zi5xdWVyeVNlbGVjdG9yKCdidXR0',
'b246bm90KFt0eXBlPWJ1dHRvbl0pJyk7CiAgaWYoYnRuPy5kaXNhYmxlZClyZXR1cm47CiAgaWYo',
'Zi5pZD09PSdjdXN0Rm9ybScpe2F3YWl0IHNhdmVDRihmLGJ0bik7cmV0dXJufQogIGlmKGYuaWQ9',
'PT0nYnJhbmRGb3JtJyl7YnRuLmRpc2FibGVkPXRydWU7ZG9jdW1lbnQuYWN0aXZlRWxlbWVudC5i',
'bHVyKCk7aWYoYXdhaXQgc2F2ZUJyYW5kKHtjb21wYW55OnYuY29tcGFueS50cmltKCksdGl0bGU6',
'di50aXRsZS50cmltKCksbG9nbzpicmFuZC5sb2dvfSkpe2RpcnR5PWZhbHNlO3JlbmRlcigpO3Rv',
'YXN0KCfYqtmFINin2YTYrdmB2LgnKX1lbHNlIGJ0bi5kaXNhYmxlZD1mYWxzZTtyZXR1cm59CiAg',
'aWYoZi5pZD09PSdjb2RlRm9ybScpe2NvbnN0IGM9JCgnI2NvZGUnKS52YWx1ZTtpZihjKWZvdW5k',
'KGMpO3JldHVybn0KICBpZihmLmlkPT09J2NvdW50Rm9ybScpewogICAgY29uc3QgaWQ9dWkuY3Vy',
'LHc9dWkuY3doLHN5cz1hdihpZCx3KSxhY3Q9bnVtKHYuYWN0dWFsKTtpZighdi53aG8pcmV0dXJu',
'IHRvYXN0KCfYp9iu2KrYsSDYp9mE2YLYp9im2YUg2KjYp9mE2KzYsdivJyk7CiAgICBpZihHUylh',
'd2FpdCByZWZyZXNoKCk7CiAgICBpZihhdihpZCx3KSE9PW51bShmLmRhdGFzZXQuc3lzKSl7ZGly',
'dHk9ZmFsc2U7cmVuZGVyKCk7cmV0dXJuIHRvYXN0KCfYp9mE2LHYtdmK2K8g2KfYqti62YrYsSDZ',
'iNij2YbYqiDYqNiq2KzYsdivLiDYsdin2KzYuSDYp9mE2LHYtdmK2K8g2KfZhNis2K/ZitivINmI',
'2KPYudivINin2YTYudivJyl9CiAgICBidG4uZGlzYWJsZWQ9dHJ1ZTt1aS53aG89di53aG87ZG9j',
'dW1lbnQuYWN0aXZlRWxlbWVudC5ibHVyKCk7CiAgICBjb25zdCBhZGo9e3R5cGU6YWN0PnN5cz8n',
'U3RvY2sgQWRqdXN0bWVudCAoKyknOidTdG9jayBBZGp1c3RtZW50ICgtKScsaXRlbTppZCx3aDp3',
'LHF0eTpNYXRoLmFicyhhY3Qtc3lzKSxyZWN2OnYud2hvLGhhbmQ6di53aG8sd3NpZzonWWVzIC0g',
'2YbYudmFJyxlc2lnOidZZXMgLSDZhti52YUnLG5vdGVzOifYrNix2K8gUVInfTsKICAgIGlmKGFj',
'dCE9PXN5cyYmIShHUz9hd2FpdCBzaGVldE9wKCdzYXZlVHgnLFtbey4uLmZ1bGwoYWRqKSxpZDp1',
'aWQoJ3QnKX1dLHtpdGVtOmlkLHdoOncsc3lzfV0pOmF3YWl0IGFkZFR4KGFkaikpKXtidG4uZGlz',
'YWJsZWQ9ZmFsc2U7cmV0dXJufQogICAgZGlydHk9ZmFsc2U7dWkuZG9uZVtpZCsnfCcrd109e3N5',
'cyxhY3R9O3VpLmN1cj1udWxsO2tlZXAoKTtyZW5kZXIoKTt0b2FzdChhY3Q9PT1zeXM/J9in2YTY',
'sdi12YrYryDZhdi32KfYqNmCJzon2KrZhSDYqtiz2KzZitmEINiq2LPZiNmK2Kkg2KfZhNis2LHY',
'rycpOwogIH0KICBpZihmLmlkPT09J3R4Rm9ybScpewogICAgY29uc3QgaT1maW5kSXRlbSh2LnNr',
'dSkscT1udW0odi5xdHkpLHQ9dWkudHhUeXBlLHc9di53aDsKICAgIGlmKCFpKXJldHVybiB0b2Fz',
'dCgn2KfYrtiq2LEg2LXZhtmB2YvYpyDYtdit2YrYrdmL2KcnKTtpZihxPD0wKXJldHVybiB0b2Fz',
'dCgn2KfZhNmD2YXZitipINmK2KzYqCDYo9mGINiq2LLZitivINi52YYg2LXZgdixJyk7CiAgICBp',
'Zighdi5yZWN2fHwhdi5oYW5kKXJldHVybiB0b2FzdCgn2KfYrtiq2LEg2KfZhNmF2LPYqtmE2YUg',
'2YjYp9mE2YXZj9iz2YTZkNmR2YUnKTsKICAgIGNvbnN0IHM9U1RbaS5pZCsnfCcrd10saGF2ZT10',
'PT09J1JlbGVhc2UgZnJvbSBJbnNwZWN0aW9uJz9zLmluc3A6dD09PSdSZXR1cm4gZnJvbSBSZXBh',
'aXInP3MucmVwOnQ9PT0nRGFtYWdlZCBEaXNwb3NhbCc/cy5kYW06KFRZUEVTW3RdWzFdPDB8fHQ9',
'PT0nVHJhbnNmZXInKT9zLmF2OkluZmluaXR5OwogICAgaWYocT5oYXZlKXJldHVybiB0b2FzdCgn',
'2KfZhNmD2YXZitipINij2YPYqNixINmF2YYg2KfZhNmF2KrYp9itICgnK2ZtdChoYXZlKSsnKScp',
'OwogICAgYnRuLmRpc2FibGVkPXRydWU7dWkud2hvPXYuaGFuZDtrZWVwKCk7ZG9jdW1lbnQuYWN0',
'aXZlRWxlbWVudC5ibHVyKCk7CiAgICBjb25zdCBkb2M9e2l0ZW06aS5pZCx3aDp3LHF0eTpxLGRh',
'dGU6di5kYXRlLHJlZjp2LnJlZi50cmltKCkscmVjdjp2LnJlY3YsaGFuZDp2LmhhbmQsY29uZDp2',
'LmNvbmQsc2VyaWFsOnYuc2VyaWFsLnRyaW0oKSxsb2M6di5sb2MudHJpbSgpLG5vdGVzOnYubm90',
'ZXMudHJpbSgpLHdzaWc6di53c2lnPydZZXMgLSDZhti52YUnOidObyAtINmE2KcnLGVzaWc6di5l',
'c2lnPydZZXMgLSDZhti52YUnOidObyAtINmE2KcnfTsKICAgIGxldCBvazsKICAgIGlmKHQ9PT0n',
'VHJhbnNmZXInKXtjb25zdCB4cmVmPXVpZCgnVFItJykudG9VcHBlckNhc2UoKTtjb25zdCBvdXQ9',
'ey4uLmRvYyx0eXBlOidUcmFuc2ZlciBPdXQnLHhyZWZ9LGlubj17Li4uZG9jLHR5cGU6J1RyYW5z',
'ZmVyIEluJyx3aDpXSC5maW5kKHg9PnghPT13KSx4cmVmfTtpZihHUylvaz1hd2FpdCBzaGVldE9w',
'KCdzYXZlVHgnLFtbey4uLmZ1bGwob3V0KSxpZDp1aWQoJ3QnKX0sey4uLmZ1bGwoaW5uKSxpZDp1',
'aWQoJ3QnKX1dXSk7ZWxzZXtjb25zdCBmaXJzdD11aWQoJ3QnKTtvaz1hd2FpdCB3cml0ZSgndHgn',
'LGZpcnN0LGZ1bGwob3V0KSk7aWYob2smJiFhd2FpdCBhZGRUeChpbm4pKXthd2FpdCB3cml0ZSgn',
'dHgnLGZpcnN0LG51bGwpO29rPWZhbHNlfX19CiAgICBlbHNlIG9rPWF3YWl0IGFkZFR4KHsuLi5k',
'b2MsdHlwZTp0fSk7CiAgICBpZihvayl7ZGlydHk9ZmFsc2U7dWkudHhJdGVtPScnO3JlbmRlcigp',
'O3RvYXN0KCfYqtmFINiq2LPYrNmK2YQgJyt0bmFtZSh0KSl9ZWxzZSBidG4uZGlzYWJsZWQ9ZmFs',
'c2U7CiAgfQogIGlmKGYuaWQ9PT0naXRlbUZvcm0nKXsKICAgIGNvbnN0IGlkPWYuZGF0YXNldC5p',
'ZCxvbGQ9QllbaWRdO2lmKElURU1TLnNvbWUoeD0+eC5pZCE9PWlkJiZ4LmNvZGUudG9Mb3dlckNh',
'c2UoKT09PXYuY29kZS50cmltKCkudG9Mb3dlckNhc2UoKSkmJihmLmRhdGFzZXQubmV3fHxvbGQu',
'Y29kZSE9PXYuY29kZS50cmltKCkpKXJldHVybiB0b2FzdCgn2YfYsNinINin2YTZg9mI2K8g2YXY',
's9iq2K7Yr9mFINmF2YYg2YLYqNmEJyk7CiAgICBjb25zdCBwPXsuLi4ob2xkfHx7bnU6J04nLG9w',
'ZW5BOm51bSh2Lm9wZW5BKSxvcGVuQjpudW0odi5vcGVuQil9KSxpZCxjb2RlOnYuY29kZS50cmlt',
'KCksbmFtZTp2Lm5hbWUudHJpbSgpLHVuaXQ6di51bml0LnRyaW0oKSxsb2NBOnYubG9jQS50cmlt',
'KCksbG9jQjp2LmxvY0IudHJpbSgpLG1pbjp2Lm1pbj09PScnP251bGw6bnVtKHYubWluKX07CiAg',
'ICBidG4uZGlzYWJsZWQ9dHJ1ZTtpZihhd2FpdCB3cml0ZSgncGFydHMnLGlkLHApKXskKCcjZGxn',
'JykuY2xvc2UoKTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYp9mE2K3Zgdi4Jyl9ZWxzZSBidG4uZGlz',
'YWJsZWQ9ZmFsc2U7CiAgfQogIGlmKGYuaWQ9PT0ndG9vbEZvcm0nKXsKICAgIGlmKCF2Lndobyly',
'ZXR1cm4gdG9hc3QoJ9in2K7YqtixINin2YTZhdiz2KrZhNmFJyk7YnRuLmRpc2FibGVkPXRydWU7',
'ZG9jdW1lbnQuYWN0aXZlRWxlbWVudC5ibHVyKCk7CiAgICBpZihhd2FpdCB3cml0ZSgndG9vbHMn',
'LHVpZCgnYycpLHsuLi52LGJhY2s6Jyd9KSl7ZGlydHk9ZmFsc2U7cmVuZGVyKCk7dG9hc3QoJ9iq',
'2YUg2KrYs9is2YrZhCDYp9mE2LnZh9iv2KknKX1lbHNlIGJ0bi5kaXNhYmxlZD1mYWxzZTsKICB9',
'Cn0pOwokKCcjZGxnJykuYWRkRXZlbnRMaXN0ZW5lcignY2xvc2UnLCgpPT57JCgnI2RsZycpLmNs',
'YXNzTmFtZT0nJztjZj1udWxsfSk7CmNvbXB1dGUoKTtyZW5kZXIoKTtib290KCk7Cn0pKCk7Cjwv',
'c2NyaXB0Pgo8c2NyaXB0PgovKiBzb2xhciBmYXJtIHNjZW5lICovCihmdW5jdGlvbigpewogIGNv',
'bnN0IGVsPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2RpdicpO2VsLmlkPSdza3knO2VsLnNldEF0',
'dHJpYnV0ZSgnYXJpYS1oaWRkZW4nLCd0cnVlJyk7CiAgbGV0IFA9Jyc7CiAgZm9yKGxldCByPTA7',
'cjw3O3IrKyl7Y29uc3QgZD1yLzYseT00MjgrZCpkKjE2NSxoPTUrZCpkKjYyLHc9MTYrZCpkKjky',
'LGc9MytkKmQqMTAseDA9LSgociozNyklTWF0aC5yb3VuZCh3K2cpKTsKICAgIGZvcihsZXQgeD14',
'MDt4PDEwMTA7eCs9dytnKVArPWA8cmVjdCB4PSIke3gudG9GaXhlZCgxKX0iIHk9IiR7eS50b0Zp',
'eGVkKDEpfSIgd2lkdGg9IiR7dy50b0ZpeGVkKDEpfSIgaGVpZ2h0PSIke2gudG9GaXhlZCgxKX0i',
'IHJ4PSIxLjUiLz5gOwogICAgUCs9YDxyZWN0IHg9IjAiIHk9IiR7KHkraCkudG9GaXhlZCgxKX0i',
'IHdpZHRoPSIxMDAwIiBoZWlnaHQ9IiR7KDErZCozKS50b0ZpeGVkKDEpfSIgZmlsbD0iIzBiMTUy',
'NCIgb3BhY2l0eT0iLjciLz5gfQogIGxldCBTdD0nJztmb3IobGV0IGk9MDtpPDQ2O2krKyl7Y29u',
'c3QgYT0oaSo5MzAxKzQ5Mjk3KSUyMzMyODAvMjMzMjgwLGI9KGkqNzkxOSsxMyklMjMzMjgwLzIz',
'MzI4MDtTdCs9YDxjaXJjbGUgY2xhc3M9InR3IiBjeD0iJHsoYSoxMDAwKS50b0ZpeGVkKDApfSIg',
'Y3k9IiR7KGIqMzMwKzEwKS50b0ZpeGVkKDApfSIgcj0iJHsoLjgrKGklMykqLjUpLnRvRml4ZWQo',
'MSl9IiBmaWxsPSIjZmZmIiBzdHlsZT0iYW5pbWF0aW9uLWRlbGF5Oi0keyhpJTcpKi40fXMiLz5g',
'fQogIGVsLmlubmVySFRNTD1gPHN2ZyB2aWV3Qm94PSIwIDAgMTAwMCA2MDAiIHByZXNlcnZlQXNw',
'ZWN0UmF0aW89InhNaWRZTWF4IHNsaWNlIiB4bWxucz0iaHR0cDpcL1wvd3d3LnczLm9yZy8yMDAw',
'L3N2ZyI+CjxkZWZzPjxsaW5lYXJHcmFkaWVudCBpZD0ic2tOIiB4MT0iMCIgeTE9IjAiIHgyPSIw',
'IiB5Mj0iMSI+PHN0b3Agb2Zmc2V0PSIwIiBzdG9wLWNvbG9yPSIjMDUwYjFmIi8+PHN0b3Agb2Zm',
'c2V0PSIxIiBzdG9wLWNvbG9yPSIjMTUyYTU1Ii8+PC9saW5lYXJHcmFkaWVudD4KPGxpbmVhckdy',
'YWRpZW50IGlkPSJza0QiIHgxPSIwIiB5MT0iMCIgeDI9IjAiIHkyPSIxIj48c3RvcCBvZmZzZXQ9',
'IjAiIHN0b3AtY29sb3I9IiMyZjdmZDgiLz48c3RvcCBvZmZzZXQ9IjEiIHN0b3AtY29sb3I9IiNi',
'ZmUzZmYiLz48L2xpbmVhckdyYWRpZW50Pgo8bGluZWFyR3JhZGllbnQgaWQ9InNrVyIgeDE9IjAi',
'IHkxPSIwIiB4Mj0iMCIgeTI9IjEiPjxzdG9wIG9mZnNldD0iLjI1IiBzdG9wLWNvbG9yPSIjM2Ez',
'YTg1IiBzdG9wLW9wYWNpdHk9IjAiLz48c3RvcCBvZmZzZXQ9Ii43IiBzdG9wLWNvbG9yPSIjZTg3',
'MjVhIiBzdG9wLW9wYWNpdHk9Ii44NSIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iI2Zm',
'YzI1NSIvPjwvbGluZWFyR3JhZGllbnQ+CjxyYWRpYWxHcmFkaWVudCBpZD0ic3VuRyI+PHN0b3Ag',
'b2Zmc2V0PSIwIiBzdG9wLWNvbG9yPSIjZmZmNmM4Ii8+PHN0b3Agb2Zmc2V0PSIuMjUiIHN0b3At',
'Y29sb3I9IiNmZmQ4NGEiIHN0b3Atb3BhY2l0eT0iLjk1Ii8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9w',
'LWNvbG9yPSIjZmZiMDAwIiBzdG9wLW9wYWNpdHk9IjAiLz48L3JhZGlhbEdyYWRpZW50Pgo8cmFk',
'aWFsR3JhZGllbnQgaWQ9ImhnbCI+PHN0b3Agb2Zmc2V0PSIwIiBzdG9wLWNvbG9yPSIjZmZiMzQ3',
'IiBzdG9wLW9wYWNpdHk9Ii45Ii8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjZmY3YTNj',
'IiBzdG9wLW9wYWNpdHk9IjAiLz48L3JhZGlhbEdyYWRpZW50Pgo8bGluZWFyR3JhZGllbnQgaWQ9',
'ImdyIiB4MT0iMCIgeTE9IjAiIHgyPSIwIiB5Mj0iMSI+PHN0b3Agb2Zmc2V0PSIwIiBzdG9wLWNv',
'bG9yPSIjMmQ0YTJhIi8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjMTYyNTEyIi8+PC9s',
'aW5lYXJHcmFkaWVudD4KPGxpbmVhckdyYWRpZW50IGlkPSJwbiIgeDE9IjAiIHkxPSIwIiB4Mj0i',
'MSIgeTI9IjEiPjxzdG9wIG9mZnNldD0iMCIgc3RvcC1jb2xvcj0iIzJhNWZhOCIvPjxzdG9wIG9m',
'ZnNldD0iMSIgc3RvcC1jb2xvcj0iIzExMmE1NSIvPjwvbGluZWFyR3JhZGllbnQ+PGZpbHRlciBp',
'ZD0iYmwiPjxmZUdhdXNzaWFuQmx1ciBzdGREZXZpYXRpb249IjkiLz48L2ZpbHRlcj48L2RlZnM+',
'CjxyZWN0IHdpZHRoPSIxMDAwIiBoZWlnaHQ9IjYwMCIgZmlsbD0idXJsKCNza04pIi8+CjxnIGNs',
'YXNzPSJzdGFycyI+JHtTdH08L2c+CjxyZWN0IGNsYXNzPSJsLWRheSIgd2lkdGg9IjEwMDAiIGhl',
'aWdodD0iNjAwIiBmaWxsPSJ1cmwoI3NrRCkiLz4KPGcgY2xhc3M9Im1vb24iPjxjaXJjbGUgcj0i',
'MjYiIGZpbGw9IiNlZWYyZmYiLz48Y2lyY2xlIGN4PSI5IiBjeT0iLTYiIHI9IjIyIiBmaWxsPSIj',
'ZDhkZWY1IiBvcGFjaXR5PSIuNSIvPjwvZz4KPGcgY2xhc3M9InN1biI+PGNpcmNsZSByPSIxMjAi',
'IGZpbGw9InVybCgjc3VuRykiLz48Y2lyY2xlIHI9IjM0IiBmaWxsPSIjZmZmM2IwIi8+PGNpcmNs',
'ZSBjbGFzcz0ic3VudyIgcj0iMzQiIGZpbGw9IiNmZjhhM2QiLz48L2c+CjxyZWN0IGNsYXNzPSJs',
'LXdhcm0iIHdpZHRoPSIxMDAwIiBoZWlnaHQ9IjYwMCIgZmlsbD0idXJsKCNza1cpIi8+CjxnIGNs',
'YXNzPSJjbG91ZHMiIGZpbGw9IiNmZmYiIGZpbHRlcj0idXJsKCNibCkiPjxnIGNsYXNzPSJjbCI+',
'PGVsbGlwc2UgY3g9IjIwMCIgY3k9IjEyMCIgcng9IjkwIiByeT0iMjAiLz48ZWxsaXBzZSBjeD0i',
'MjUwIiBjeT0iMTA2IiByeD0iNjAiIHJ5PSIxOCIvPjwvZz48ZyBjbGFzcz0iY2wgY2wyIj48ZWxs',
'aXBzZSBjeD0iNTAwIiBjeT0iMjAwIiByeD0iMTEwIiByeT0iMjIiLz48ZWxsaXBzZSBjeD0iNDQw',
'IiBjeT0iMTkwIiByeD0iNjAiIHJ5PSIxNiIvPjwvZz48ZyBjbGFzcz0iY2wgY2wzIj48ZWxsaXBz',
'ZSBjeD0iNzAwIiBjeT0iNzAiIHJ4PSI4MCIgcnk9IjE2Ii8+PC9nPjwvZz4KPHBhdGggZD0iTTAg',
'NDIwIEwwIDM5MiBROTAgMzYyIDE4MCAzODYgVDM2MCAzODAgVDU2MCAzOTAgVDc2MCAzNzQgVDEw',
'MDAgMzg4IEwxMDAwIDQyMFoiIGZpbGw9IiMxYzJmM2QiIG9wYWNpdHk9Ii44NSIvPgo8ZWxsaXBz',
'ZSBjbGFzcz0iaGdsb3ciIGN4PSI1MDAiIGN5PSI0MjIiIHJ4PSI1MjAiIHJ5PSI4MCIgZmlsbD0i',
'dXJsKCNoZ2wpIi8+CjxyZWN0IHk9IjQyMCIgd2lkdGg9IjEwMDAiIGhlaWdodD0iMTgwIiBmaWxs',
'PSJ1cmwoI2dyKSIvPgo8ZyBjbGFzcz0icGFuZWxzIiBmaWxsPSJ1cmwoI3BuKSI+JHtQfTwvZz4K',
'PC9zdmc+YDsKICBkb2N1bWVudC5ib2R5LnByZXBlbmQoZWwpOwogIHdpbmRvdy5fX3NreT1lbDsK',
'fSkoKTsKPC9zY3JpcHQ+CjxzY3JpcHQ+Ci8qID09PT09IFVJIGN1c3RvbWl6YXRpb24gKHNldHRp',
'bmdzIGNvbnRyb2wgdGhlIHdob2xlIGludGVyZmFjZSkgPT09PT0gKi8KKGZ1bmN0aW9uKCl7CmNv',
'bnN0IFI9ZG9jdW1lbnQuZG9jdW1lbnRFbGVtZW50LCQ9KHMscj1kb2N1bWVudCk9PnIucXVlcnlT',
'ZWxlY3RvcihzKTsKY29uc3QgREVGPXttb2RlOidhdXRvJyxhY2M6JyNmNWI4MWYnLHcxOicjMmE3',
'OGQ2Jyx3MjonI2ViNjgzNCcscmFpbDonIzEyMWEyZScsZm9udDoxMDAscmFkaXVzOjE0LGRlbnNl',
'OmZhbHNlLGJnOidzY2VuZScsYmdQcmV2OidzY2VuZScsdmVpbDozMCxjbzo4NCxoaWRlUGc6W10s',
'b3JkZXI6W10saGlkZVc6W10sdGV4dHM6e319Owpjb25zdCBXSURHPVtbJ2twaScsJ9ij2LHZgtin',
'2YUg2KfZhNmF2YTYrti1INin2YTYrtmF2LPYqSddLFsndGFua3MnLCfYtdit2Kkg2KfZhNmF2K7Y',
'stmI2YYgKNin2YTYrtiy2KfZhtin2KopJ10sWydkb251dCcsJ9it2KfZhNipINin2YTYo9i12YbY',
'p9mBICjYp9mE2K/Yp9im2LHYqSknXSxbJ21vbnRobHknLCfYp9mE2K3YsdmD2Kkg2KfZhNi02YfY',
'sdmK2KknXSxbJ3RvcCcsJ9ij2YPYq9ixINin2YTYo9i12YbYp9mBINi12LHZgdmL2KcnXSxbJ2Ny',
'aXQnLCfYo9i12YbYp9mBINmF2LPYqtmH2YTZg9ipINmI2LHYtdmK2K/Zh9inINmG2KfZgti1J10s',
'WydwZW5kaW5nJywn2K3YsdmD2KfYqiDYqtit2KrYp9isINmF2LHYp9is2LnYqSddXTsKY29uc3Qg',
'U0xPVFM9W1snZGF3bicsJ9i12KjYp9itICg1IOKAkyA4KSddLFsnZGF5Jywn2YbZh9in2LEgKDgg',
'4oCTIDQ6MzApJ10sWydkdXNrJywn2LrYsdmI2KggKDQ6MzAg4oCTIDcpJ10sWyduaWdodCcsJ9mE',
'2YrZhCAoNyDigJMgNSknXV07CmNvbnN0IGVzYz12PT5TdHJpbmcodj8/JycpLnJlcGxhY2UoL1sm',
'PD4iJ10vZyxjPT4oeycmJzonJmFtcDsnLCc8JzonJmx0OycsJz4nOicmZ3Q7JywnIic6JyZxdW90',
'OycsIiciOicmIzM5Oyd9W2NdKSk7CmxldCBQPUpTT04ucGFyc2UoSlNPTi5zdHJpbmdpZnkoREVG',
'KSkscGVuZD1mYWxzZSx0aW1lcj0wLGVkaXQ9ZmFsc2U7CmNvbnN0IHBob3Rvcz17fSx1cmxzPXt9',
'Owpjb25zdCBjbGVhbj1vPT57Y29uc3QgcD1KU09OLnBhcnNlKEpTT04uc3RyaW5naWZ5KERFRikp',
'O2lmKG8mJnR5cGVvZiBvPT09J29iamVjdCcpe2Zvcihjb25zdCBrIG9mIE9iamVjdC5rZXlzKERF',
'RikpaWYob1trXSE9PXVuZGVmaW5lZCYmdHlwZW9mIG9ba109PT10eXBlb2YgREVGW2tdKXBba109',
'b1trXTsKICBjb25zdCBjb2w9L14jWzAtOWEtZl17Nn0kL2k7Zm9yKGNvbnN0IGsgb2YgWydhY2Mn',
'LCd3MScsJ3cyJywncmFpbCddKWlmKCFjb2wudGVzdChwW2tdKSlwW2tdPURFRltrXTsKICBwLmZv',
'bnQ9TWF0aC5tYXgoODAsTWF0aC5taW4oMTMwLCtwLmZvbnR8fDEwMCkpO3AucmFkaXVzPU1hdGgu',
'bWF4KDAsTWF0aC5taW4oMjYsK3AucmFkaXVzfHwwKSk7cC52ZWlsPU1hdGgubWF4KDAsTWF0aC5t',
'aW4oNzAsK3AudmVpbHx8MCkpO3AuY289TWF0aC5tYXgoNTUsTWF0aC5taW4oMTAwLCtwLmNvfHw4',
'NCkpOwogIGlmKCFbJ2F1dG8nLCdsaWdodCcsJ2RhcmsnXS5pbmNsdWRlcyhwLm1vZGUpKXAubW9k',
'ZT0nYXV0byc7aWYoIVsnc2NlbmUnLCdwaG90bycsJ25vbmUnXS5pbmNsdWRlcyhwLmJnKSlwLmJn',
'PSdzY2VuZSc7aWYoIVsnc2NlbmUnLCdwaG90byddLmluY2x1ZGVzKHAuYmdQcmV2KSlwLmJnUHJl',
'dj0nc2NlbmUnOwogIHAuaGlkZVBnPShwLmhpZGVQZ3x8W10pLmZpbHRlcih4PT50eXBlb2YgeD09',
'PSdzdHJpbmcnJiZ4IT09J3NldHRpbmdzJyk7cC5vcmRlcj0ocC5vcmRlcnx8W10pLmZpbHRlcih4',
'PT50eXBlb2YgeD09PSdzdHJpbmcnKTtwLmhpZGVXPShwLmhpZGVXfHxbXSkuZmlsdGVyKHg9PnR5',
'cGVvZiB4PT09J3N0cmluZycpOwogIGNvbnN0IHQ9e307aWYocC50ZXh0cyYmdHlwZW9mIHAudGV4',
'dHM9PT0nb2JqZWN0Jylmb3IoY29uc3QgW2ssdl0gb2YgT2JqZWN0LmVudHJpZXMocC50ZXh0cykp',
'aWYodHlwZW9mIHY9PT0nc3RyaW5nJyYmayYmdil0W2suc2xpY2UoMCwyMDApXT12LnNsaWNlKDAs',
'MjAwKTtwLnRleHRzPXR9CiAgcmV0dXJuIHB9Owpjb25zdCBsdW09aD0+e2NvbnN0IG49cGFyc2VJ',
'bnQoaC5zbGljZSgxKSwxNikscj1uPj4xNiYyNTUsZz1uPj44JjI1NSxiPW4mMjU1O3JldHVybigu',
'MjEyNipyKy43MTUyKmcrLjA3MjIqYikvMjU1fTsKbGV0IHN0PWRvY3VtZW50LmNyZWF0ZUVsZW1l',
'bnQoJ3N0eWxlJyk7c3QuaWQ9J2JicC1jc3MnO2RvY3VtZW50LmhlYWQuYXBwZW5kQ2hpbGQoc3Qp',
'OwpmdW5jdGlvbiBhcHBseUNzcygpewogIFIuc3R5bGUuc2V0UHJvcGVydHkoJy0tYWNjJyxQLmFj',
'Yyk7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS1hY2NmZycsbHVtKFAuYWNjKT4uNTU/JyMyNDFhMDAn',
'OicjZmZmZmZmJyk7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS13MScsUC53MSk7Ui5zdHlsZS5zZXRQ',
'cm9wZXJ0eSgnLS13MicsUC53Mik7Ui5zdHlsZS5zZXRQcm9wZXJ0eSgnLS1yYWlsJyxQLnJhaWwp',
'OwogIFIuc3R5bGUuc2V0UHJvcGVydHkoJy0tY28nLFAuY28rJyUnKTtSLnN0eWxlLnNldFByb3Bl',
'cnR5KCctLXYxJywoUC52ZWlsKi4zKS50b0ZpeGVkKDApKyclJyk7Ui5zdHlsZS5zZXRQcm9wZXJ0',
'eSgnLS12MicsUC52ZWlsKyclJyk7CiAgaWYoUC5tb2RlPT09J2F1dG8nKVIucmVtb3ZlQXR0cmli',
'dXRlKCdkYXRhLXRoZW1lJyk7ZWxzZSBSLnNldEF0dHJpYnV0ZSgnZGF0YS10aGVtZScsUC5tb2Rl',
'KTsKICBsZXQgYz0nLmFwcCxkaWFsb2d7em9vbTonKyhQLmZvbnQvMTAwKSsnfS5jYXJkLC5idG4s',
'aW5wdXQsc2VsZWN0LC5wYXBlcixkaWFsb2d7Ym9yZGVyLXJhZGl1czonK1AucmFkaXVzKydweH1u',
'YXYgYnV0dG9ue2JvcmRlci1yYWRpdXM6JytNYXRoLm1heCg0LFAucmFkaXVzLTQpKydweH0nOwog',
'IGlmKFAuZGVuc2UpYys9J3RoLHRke3BhZGRpbmc6NHB4IDhweH0uY2FyZHtwYWRkaW5nOjExcHh9',
'LmdyaWR7Z2FwOjlweDttYXJnaW4tYm90dG9tOjlweH1tYWlue3BhZGRpbmctdG9wOjEycHh9JzsK',
'ICBmb3IoY29uc3QgdyBvZiBQLmhpZGVXKWMrPSdbZGF0YS13PSInK3cucmVwbGFjZSgvW15hLXpd',
'L2csJycpKyciXXtkaXNwbGF5Om5vbmUhaW1wb3J0YW50fSc7CiAgYys9J2JvZHkuYmJwLWVkaXQg',
'bmF2ICo6aG92ZXIsYm9keS5iYnAtZWRpdCAjdmlldyAqOmhvdmVye291dGxpbmU6MXB4IGRhc2hl',
'ZCB2YXIoLS1hY2MpO291dGxpbmUtb2Zmc2V0OjFweDtjdXJzb3I6dGV4dH0uYmJwLW92e3Bvc2l0',
'aW9uOmZpeGVkO2luc2V0OjA7ei1pbmRleDo5OTk5ODtiYWNrZ3JvdW5kOiMwMDA3O2Rpc3BsYXk6',
'Z3JpZDtwbGFjZS1pdGVtczpjZW50ZXI7cGFkZGluZzoxNnB4fS5iYnAtb3YgZm9ybXtiYWNrZ3Jv',
'dW5kOnZhcigtLWNhcmQpO2NvbG9yOnZhcigtLWZnKTtib3JkZXItcmFkaXVzOjE0cHg7cGFkZGlu',
'ZzoxNnB4O3dpZHRoOm1pbig0MjBweCwxMDAlKTtkaXNwbGF5OmdyaWQ7Z2FwOjEwcHh9LmJicC1i',
'YXJ7cG9zaXRpb246Zml4ZWQ7dG9wOjhweDtsZWZ0OjUwJTt0cmFuc2Zvcm06dHJhbnNsYXRlWCgt',
'NTAlKTt6LWluZGV4Ojk5OTk3O2JhY2tncm91bmQ6dmFyKC0tYWNjKTtjb2xvcjp2YXIoLS1hY2Nm',
'Zyk7cGFkZGluZzo4cHggMTRweDtib3JkZXItcmFkaXVzOjEycHg7Zm9udC13ZWlnaHQ6NzAwO2Rp',
'c3BsYXk6ZmxleDtnYXA6MTBweDthbGlnbi1pdGVtczpjZW50ZXI7Ym94LXNoYWRvdzowIDRweCAx',
'OHB4ICMwMDA1fSc7CiAgYys9JyNwcmVmcyBoM3ttYXJnaW46MTZweCAwIDZweDtmb250LXNpemU6',
'MTRweH0jcHJlZnMgLnN3e2Rpc3BsYXk6ZmxleDtnYXA6MTBweDtmbGV4LXdyYXA6d3JhcDthbGln',
'bi1pdGVtczplbmR9I3ByZWZzIGlucHV0W3R5cGU9Y29sb3Jde3BhZGRpbmc6MnB4O2hlaWdodDoz',
'OHB4O3dpZHRoOjY0cHh9I3ByZWZzIGlucHV0W3R5cGU9cmFuZ2Vde3BhZGRpbmc6MH0jcHJlZnMg',
'LnBoNHtkaXNwbGF5OmdyaWQ7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVhdChhdXRvLWZpbGws',
'bWlubWF4KDE1MHB4LDFmcikpO2dhcDoxMHB4fSNwcmVmcyAucGg0PmRpdntiYWNrZ3JvdW5kOnZh',
'cigtLXNvZnQpO2JvcmRlci1yYWRpdXM6MTBweDtwYWRkaW5nOjhweDtkaXNwbGF5OmdyaWQ7Z2Fw',
'OjZweH0jcHJlZnMgLnBoNCBpbWd7d2lkdGg6MTAwJTtoZWlnaHQ6ODBweDtvYmplY3QtZml0OmNv',
'dmVyO2JvcmRlci1yYWRpdXM6NnB4fSNwcmVmcyAucGg0IC5ub3toZWlnaHQ6ODBweDtkaXNwbGF5',
'OmdyaWQ7cGxhY2UtaXRlbXM6Y2VudGVyO2NvbG9yOnZhcigtLW11dCk7Ym9yZGVyOjFweCBkYXNo',
'ZWQgdmFyKC0tbGluZSk7Ym9yZGVyLXJhZGl1czo2cHh9I3ByZWZzIC5wZ2wgbGl7YWxpZ24taXRl',
'bXM6Y2VudGVyfSNwcmVmcyAuY2hre2Rpc3BsYXk6ZmxleDtnYXA6OHB4O2FsaWduLWl0ZW1zOmNl',
'bnRlcjtmb250LXdlaWdodDo2MDA7Y29sb3I6dmFyKC0tZmcpO2ZvbnQtc2l6ZToxM3B4fSNwcmVm',
'cyAuY2hrIGlucHV0e3dpZHRoOmF1dG99JzsKICBzdC50ZXh0Q29udGVudD1jOwogIGNvbnN0IGhh',
'c1BoPU9iamVjdC5rZXlzKHBob3RvcykubGVuZ3RoPjA7CiAgZG9jdW1lbnQuYm9keS5jbGFzc0xp',
'c3QudG9nZ2xlKCdza3knLFAuYmchPT0nbm9uZScpO2RvY3VtZW50LmJvZHkuY2xhc3NMaXN0LnRv',
'Z2dsZSgnYmdwaG90bycsUC5iZz09PSdwaG90bycmJmhhc1BoKTsKICBwaWNrUGhvdG8oKTsKfQov',
'KiAtLS0tIHRleHQgb3ZlcnJpZGVzIC0tLS0gKi8KY29uc3Qgc2tpcD1uPT57Zm9yKGxldCBlPW4u',
'cGFyZW50RWxlbWVudDtlO2U9ZS5wYXJlbnRFbGVtZW50KXtjb25zdCB0PWUudGFnTmFtZTtpZih0',
'PT09J1NDUklQVCd8fHQ9PT0nU1RZTEUnfHx0PT09J1RFWFRBUkVBJ3x8ZS5pZD09PSdza3knfHxl',
'LmNsYXNzTGlzdD8uY29udGFpbnMoJ2JicC1vdicpfHxlLmNsYXNzTGlzdD8uY29udGFpbnMoJ2Ji',
'cC1iYXInKSlyZXR1cm4gdHJ1ZX1yZXR1cm4gZmFsc2V9OwpmdW5jdGlvbiBvdk5vZGUobil7aWYo',
'bi5ub2RlVHlwZT09PTMpe2NvbnN0IHY9bi5ub2RlVmFsdWUsdD12LnRyaW0oKTtpZih0JiZQLnRl',
'eHRzW3RdIT09dW5kZWZpbmVkJiYhc2tpcChuKSl7Y29uc3QgbnY9di5yZXBsYWNlKHQsKCk9PlAu',
'dGV4dHNbdF0pO2lmKG52IT09diluLm5vZGVWYWx1ZT1udn1yZXR1cm59CiAgaWYobi5ub2RlVHlw',
'ZSE9PTF8fG4udGFnTmFtZT09PSdTQ1JJUFQnfHxuLnRhZ05hbWU9PT0nU1RZTEUnfHxuLnRhZ05h',
'bWU9PT0nVEVYVEFSRUEnfHxuLmlkPT09J3NreScpcmV0dXJuO24uY2hpbGROb2Rlcy5mb3JFYWNo',
'KG92Tm9kZSl9CmZ1bmN0aW9uIG92QWxsKCl7aWYoT2JqZWN0LmtleXMoUC50ZXh0cykubGVuZ3Ro',
'KW92Tm9kZShkb2N1bWVudC5ib2R5KX0KbmV3IE11dGF0aW9uT2JzZXJ2ZXIobD0+e2lmKCFPYmpl',
'Y3Qua2V5cyhQLnRleHRzKS5sZW5ndGgpcmV0dXJuO2Zvcihjb25zdCBtIG9mIGwpe2lmKG0udHlw',
'ZT09PSdjaGFyYWN0ZXJEYXRhJylvdk5vZGUobS50YXJnZXQpO2Vsc2UgbS5hZGRlZE5vZGVzLmZv',
'ckVhY2gob3ZOb2RlKX19KS5vYnNlcnZlKGRvY3VtZW50LmJvZHkse2NoaWxkTGlzdDp0cnVlLHN1',
'YnRyZWU6dHJ1ZSxjaGFyYWN0ZXJEYXRhOnRydWV9KTsKLyogLS0tLSBzdG9yYWdlIC0tLS0gKi8K',
'ZnVuY3Rpb24gbG9jYWwoKXt0cnl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oJ2JiLXByZWZzJyxKU09O',
'LnN0cmluZ2lmeShQKSl9Y2F0Y2goZSl7fX0KZnVuY3Rpb24gc2F2ZSgpe2xvY2FsKCk7cGVuZD10',
'cnVlO2NsZWFyVGltZW91dCh0aW1lcik7dGltZXI9c2V0VGltZW91dChhc3luYygpPT57dHJ5e2F3',
'YWl0IHdpbmRvdy5CQkg/LnNhdmVCcmFuZChKU09OLnN0cmluZ2lmeShQKSl9Y2F0Y2goZSl7fXBl',
'bmQ9ZmFsc2V9LDcwMCl9CmZ1bmN0aW9uIGxvYWQoKXtpZihwZW5kKXJldHVybjtsZXQgbz1udWxs',
'O2NvbnN0IHM9d2luZG93Ll9fcHJlZnM7aWYocyl7dHJ5e289SlNPTi5wYXJzZShzKX1jYXRjaChl',
'KXt9fWVsc2V7dHJ5e289SlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmItcHJlZnMn',
'KXx8J251bGwnKX1jYXRjaChlKXt9fQogIGlmKCFvKXJldHVybjtjb25zdCBuPUpTT04uc3RyaW5n',
'aWZ5KGNsZWFuKG8pKTtpZihuPT09SlNPTi5zdHJpbmdpZnkoUCkpcmV0dXJuO1A9Y2xlYW4obyk7',
'bG9jYWwoKTthcHBseUNzcygpO2RvY3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAt',
'c29mdCcpKX0KLyogLS0tLSBwaG90b3MgKHBlciBkZXZpY2UsIEluZGV4ZWREQikgLS0tLSAqLwpj',
'b25zdCBpZGI9KCk9Pm5ldyBQcm9taXNlKChvayxubyk9Pnt0cnl7Y29uc3Qgcj1pbmRleGVkREIu',
'b3BlbignYmItYmcnLDEpO3Iub251cGdyYWRlbmVlZGVkPSgpPT5yLnJlc3VsdC5jcmVhdGVPYmpl',
'Y3RTdG9yZSgncCcpO3Iub25zdWNjZXNzPSgpPT5vayhyLnJlc3VsdCk7ci5vbmVycm9yPSgpPT5u',
'byhyLmVycm9yKX1jYXRjaChlKXtubyhlKX19KTsKY29uc3QgaWRiT3A9YXN5bmMobSxrLHYpPT57',
'Y29uc3QgZD1hd2FpdCBpZGIoKTtyZXR1cm4gbmV3IFByb21pc2UoKG9rLG5vKT0+e2NvbnN0IHQ9',
'ZC50cmFuc2FjdGlvbigncCcsbT09PSdnZXQnPydyZWFkb25seSc6J3JlYWR3cml0ZScpLHM9dC5v',
'YmplY3RTdG9yZSgncCcpLHE9bT09PSdnZXQnP3MuZ2V0KGspOm09PT0ncHV0Jz9zLnB1dCh2LGsp',
'OnMuZGVsZXRlKGspO3Eub25zdWNjZXNzPSgpPT5vayhxLnJlc3VsdCk7dC5vbmVycm9yPSgpPT5u',
'byh0LmVycm9yKX0pfTsKYXN5bmMgZnVuY3Rpb24gbG9hZFBob3Rvcygpe2Zvcihjb25zdCBba10g',
'b2YgU0xPVFMpe3RyeXtjb25zdCBiPWF3YWl0IGlkYk9wKCdnZXQnLGspO2lmKGIpe3Bob3Rvc1tr',
'XT1iO3VybHNba109VVJMLmNyZWF0ZU9iamVjdFVSTChiKX19Y2F0Y2goZSl7fX1tb3VudFBoKCk7',
'YXBwbHlDc3MoKX0KZnVuY3Rpb24gbW91bnRQaCgpe2NvbnN0IHNreT13aW5kb3cuX19za3k7aWYo',
'IXNreSlyZXR1cm47Zm9yKGNvbnN0IFtrXSBvZiBTTE9UUyl7bGV0IGQ9c2t5LnF1ZXJ5U2VsZWN0',
'b3IoJy5waFtkYXRhLXM9IicraysnIl0nKTtpZihwaG90b3Nba10pe2lmKCFkKXtkPWRvY3VtZW50',
'LmNyZWF0ZUVsZW1lbnQoJ2RpdicpO2QuY2xhc3NOYW1lPSdwaCc7ZC5kYXRhc2V0LnM9aztza3ku',
'aW5zZXJ0QmVmb3JlKGQsc2t5LmZpcnN0Q2hpbGQubmV4dFNpYmxpbmcpfWQuc3R5bGUuYmFja2dy',
'b3VuZEltYWdlPSd1cmwoJyt1cmxzW2tdKycpJ31lbHNlIGlmKGQpZC5yZW1vdmUoKX19CmZ1bmN0',
'aW9uIHNsb3ROb3coKXtjb25zdCB0PW5ldyBEYXRlKCksaD10LmdldEhvdXJzKCkrdC5nZXRNaW51',
'dGVzKCkvNjA7cmV0dXJuIGg+PTUmJmg8OD8nZGF3bic6aD49OCYmaDwxNi41PydkYXknOmg+PTE2',
'LjUmJmg8MTk/J2R1c2snOiduaWdodCd9CmNvbnN0IFBSRUY9e2Rhd246WydkYXduJywnZGF5Jywn',
'ZHVzaycsJ25pZ2h0J10sZGF5OlsnZGF5JywnZGF3bicsJ2R1c2snLCduaWdodCddLGR1c2s6Wydk',
'dXNrJywnZGF5JywnZGF3bicsJ25pZ2h0J10sbmlnaHQ6WyduaWdodCcsJ2R1c2snLCdkYXduJywn',
'ZGF5J119OwpmdW5jdGlvbiBwaWNrUGhvdG8oKXtjb25zdCBza3k9d2luZG93Ll9fc2t5O2lmKCFz',
'a3kpcmV0dXJuO2NvbnN0IHVzZT1QUkVGW3Nsb3ROb3coKV0uZmluZChrPT5waG90b3Nba10pO3Nr',
'eS5xdWVyeVNlbGVjdG9yQWxsKCcucGgnKS5mb3JFYWNoKGQ9PmQuY2xhc3NMaXN0LnRvZ2dsZSgn',
'b24nLGQuZGF0YXNldC5zPT09dXNlJiZQLmJnPT09J3Bob3RvJykpfQpzZXRJbnRlcnZhbChwaWNr',
'UGhvdG8sNjAwMDApOwpmdW5jdGlvbiBzaHJpbmsoZmlsZSl7cmV0dXJuIG5ldyBQcm9taXNlKChv',
'ayxubyk9Pntjb25zdCB1PVVSTC5jcmVhdGVPYmplY3RVUkwoZmlsZSksaT1uZXcgSW1hZ2UoKTtp',
'Lm9ubG9hZD0oKT0+e2NvbnN0IGs9TWF0aC5taW4oMSwxOTIwL01hdGgubWF4KGkud2lkdGgsaS5o',
'ZWlnaHQpKSxjPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2NhbnZhcycpO2Mud2lkdGg9TWF0aC5y',
'b3VuZChpLndpZHRoKmspO2MuaGVpZ2h0PU1hdGgucm91bmQoaS5oZWlnaHQqayk7Yy5nZXRDb250',
'ZXh0KCcyZCcpLmRyYXdJbWFnZShpLDAsMCxjLndpZHRoLGMuaGVpZ2h0KTtVUkwucmV2b2tlT2Jq',
'ZWN0VVJMKHUpO2MudG9CbG9iKGI9PmI/b2soYik6bm8oKSwnaW1hZ2UvanBlZycsLjgyKX07aS5v',
'bmVycm9yPSgpPT57VVJMLnJldm9rZU9iamVjdFVSTCh1KTtubygpfTtpLnNyYz11fSl9Ci8qIC0t',
'LS0gcGFnZXMgLS0tLSAqLwp3aW5kb3cuQkJQPXtsb2FkLAogIHBhZ2VzKGFsbCl7bGV0IGw9YWxs',
'LnNsaWNlKCk7aWYoUC5vcmRlci5sZW5ndGgpbC5zb3J0KChhLGIpPT57Y29uc3QgeD1QLm9yZGVy',
'LmluZGV4T2YoYVswXSkseT1QLm9yZGVyLmluZGV4T2YoYlswXSk7cmV0dXJuKHg8MD85OTp4KS0o',
'eTwwPzk5OnkpfSk7bD1sLmZpbHRlcihwPT5wWzBdPT09J3NldHRpbmdzJ3x8IVAuaGlkZVBnLmlu',
'Y2x1ZGVzKHBbMF0pKTtyZXR1cm4gd2luZG93LkJCVT9CQlUucGFnZXMobCk6bH0sCiAgaHRtbCgp',
'e3JldHVybiAnPGRpdiBjbGFzcz0iY2FyZCIgaWQ9InByZWZzIiBzdHlsZT0ibWF4LXdpZHRoOjg2',
'MHB4O21hcmdpbi1ib3R0b206MTRweCI+Jytpbm5lcigpKyc8L2Rpdj4nfX07CndpbmRvdy50b2dn',
'bGVTa3k9KCk9PntpZihQLmJnPT09J25vbmUnKXtQLmJnPVAuYmdQcmV2fHwnc2NlbmUnfWVsc2V7',
'UC5iZ1ByZXY9UC5iZztQLmJnPSdub25lJ31hcHBseUNzcygpO3NhdmUoKTtyZWRyYXcoKX07CmZ1',
'bmN0aW9uIHBhZ2VzQWxsKCl7cmV0dXJuIHdpbmRvdy5CQkg/QkJILnBhZ2VzKCk6W119CmZ1bmN0',
'aW9uIGlubmVyKCl7CiAgY29uc3QgQj0oYSx2LHQsY3VyKT0+YDxidXR0b24gdHlwZT0iYnV0dG9u',
'IiBjbGFzcz0iYnRuICR7Y3VyPT09dj8nb24nOicnfSIgZGF0YS1wYT0iJHthfSIgZGF0YS12PSIk',
'e3Z9Ij4ke3R9PC9idXR0b24+YDsKICBjb25zdCBjb2w9KGssdCk9PmA8bGFiZWw+JHt0fTxpbnB1',
'dCB0eXBlPSJjb2xvciIgZGF0YS1wPSIke2t9IiB2YWx1ZT0iJHtQW2tdfSI+PC9sYWJlbD5gOwog',
'IGNvbnN0IHJuZz0oayx0LG1uLG14LHUpPT5gPGxhYmVsPiR7dH06IDxiIGlkPSJwdi0ke2t9Ij4k',
'e1Bba119JHt1fTwvYj48aW5wdXQgdHlwZT0icmFuZ2UiIGRhdGEtcD0iJHtrfSIgbWluPSIke21u',
'fSIgbWF4PSIke214fSIgdmFsdWU9IiR7UFtrXX0iPjwvbGFiZWw+YDsKICBjb25zdCBwZz1wYWdl',
'c0FsbCgpLG9yZD1wZy5zbGljZSgpLnNvcnQoKGEsYik9Pntjb25zdCB4PVAub3JkZXIuaW5kZXhP',
'ZihhWzBdKSx5PVAub3JkZXIuaW5kZXhPZihiWzBdKTtyZXR1cm4oeDwwPzk5OngpLSh5PDA/OTk6',
'eSl9KTsKICBjb25zdCBoYXNQPU9iamVjdC5rZXlzKHBob3RvcykubGVuZ3RoPjA7CiAgcmV0dXJu',
'IGA8aDI+2KrYrti12YrYtSDYp9mE2YjYp9is2YfYqTwvaDI+PHAgY2xhc3M9Im11dCI+2KPZiiDY',
'qti62YrZitixINio2YrYqti32KjZgiDZgdmI2LHZi9inINmI2KjZitiq2K3Zgdi4INmF2Lkg2KXY',
'udiv2KfYr9in2KrZgy4g2KfZhNi12YjYsSDYqNiq2KrYrdmB2Lgg2LnZhNmJINin2YTYrNmH2KfY',
'siDYr9mHINio2LMuPC9wPgo8aDM+2KfZhNmF2LjZh9ixPC9oMz48ZGl2IGNsYXNzPSJzdyI+JHtC',
'KCdtb2RlJywnYXV0bycsJ9iq2YTZgtin2KbZiicsUC5tb2RlKX0ke0IoJ21vZGUnLCdsaWdodCcs',
'J9mB2KfYqtitJyxQLm1vZGUpfSR7QignbW9kZScsJ2RhcmsnLCfYr9in2YPZhicsUC5tb2RlKX08',
'c3BhbiBzdHlsZT0iZmxleDoxIj48L3NwYW4+JHtCKCdkZW5zZScsJzAnLCfZhdix2YrYrScsUC5k',
'ZW5zZT8nMSc6JzAnKX0ke0IoJ2RlbnNlJywnMScsJ9mF2LbYutmI2LcnLFAuZGVuc2U/JzEnOicw',
'Jyl9PC9kaXY+CjxkaXYgY2xhc3M9InN3IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPiR7Y29sKCdh',
'Y2MnLCfZhNmI2YYg2KfZhNiq2YXZitmK2LIg2YjYp9mE2KPYstix2KfYsScpfSR7Y29sKCd3MScs',
'J9mE2YjZhiDYp9mE2YXYrtiy2YYg2KfZhNij2YjZhCcpfSR7Y29sKCd3MicsJ9mE2YjZhiDYp9mE',
'2YXYrtiy2YYg2KfZhNiq2KfZhtmKJyl9JHtjb2woJ3JhaWwnLCfZhNmI2YYg2KfZhNmC2KfZitmF',
'2Kkg2KfZhNis2KfZhtio2YrYqScpfTxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBk',
'YXRhLXBhPSJjb2xvcnMiPtin2YTYo9mE2YjYp9mGINin2YTYo9i12YTZitipPC9idXR0b24+PC9k',
'aXY+CjxkaXYgY2xhc3M9ImZvcm0iIHN0eWxlPSJtYXJnaW4tdG9wOjhweCI+JHtybmcoJ2ZvbnQn',
'LCfYrdis2YUg2KfZhNiu2Lcg2YjYp9mE2LnZhtin2LXYsScsODAsMTMwLCclJyl9JHtybmcoJ3Jh',
'ZGl1cycsJ9in2LPYqtiv2KfYsdipINin2YTYstmI2KfZitinJywwLDI2LCdweCcpfTwvZGl2Pgo8',
'aDM+2KfZhNiu2YTZgdmK2Kk8L2gzPjxkaXYgY2xhc3M9InN3Ij4ke0IoJ2JnJywnc2NlbmUnLCfY',
'sdiz2YUg2YXYqtit2LHZgyAo2LTZhdizINiq2LTYsdmCINmI2KrYutix2KgpJyxQLmJnKX0ke0Io',
'J2JnJywncGhvdG8nLCfYtdmI2LEg2K3ZgtmK2YLZitipJyxQLmJnKX0ke0IoJ2JnJywnbm9uZScs',
'J9io2K/ZiNmGINiu2YTZgdmK2KknLFAuYmcpfTwvZGl2Pgo8ZGl2IGNsYXNzPSJmb3JtIiBzdHls',
'ZT0ibWFyZ2luLXRvcDo4cHgiPiR7cm5nKCd2ZWlsJywn2KrYuti32YrYqSDYp9mE2K7ZhNmB2YrY',
'qSAo2YTZhNmI2LbZiNitKScsMCw3MCwnJScpfSR7cm5nKCdjbycsJ9i52KrYp9mF2Kkg2KfZhNmD',
'2LHZiNiqJyw1NSwxMDAsJyUnKX08L2Rpdj4KPHAgY2xhc3M9Im11dCIgc3R5bGU9Im1hcmdpbjo4',
'cHggMCA0cHgiPti12YjYsSDYrdmC2YrZgtmK2Kkg2YTZhdit2LfYqtmDOiDYp9mE2LXZiNixINio',
'2KrYqtio2K/ZhCDZhNmI2K3Yr9mH2Kcg2K3Ys9ioINiz2KfYudipINin2YTYrNmH2KfYsi4g2YTZ',
'iCDYsdmB2LnYqtmKINi12YjYsdipINmI2KfYrdiv2Kkg2KjYsyDZh9iq2YHYttmEINir2KfYqNiq',
'2KkuICR7UC5iZz09PSdwaG90bycmJiFoYXNQPyc8YiBzdHlsZT0iY29sb3I6dmFyKC0tYmFkKSI+',
'2KfYsdmB2LnZiiDYtdmI2LHYqSDZiNin2K3Yr9ipINi52YTZiSDYp9mE2KPZgtmEINi52LTYp9mG',
'INiq2LjZh9ixLjwvYj4nOicnfTwvcD4KPGRpdiBjbGFzcz0icGg0Ij4ke1NMT1RTLm1hcCgoW2ss',
'dF0pPT5gPGRpdj48Yj4ke3R9PC9iPiR7cGhvdG9zW2tdP2A8aW1nIHNyYz0iJHt1cmxzW2tdfSIg',
'YWx0PSIiPmA6JzxkaXYgY2xhc3M9Im5vIj7ZhNinINiq2YjYrNivINi12YjYsdipPC9kaXY+J308',
'bGFiZWwgY2xhc3M9ImJ0biIgc3R5bGU9InRleHQtYWxpZ246Y2VudGVyIj4ke3Bob3Rvc1trXT8n',
'2KrYutmK2YrYsSc6J9ix2YHYuSDYtdmI2LHYqSd9PGlucHV0IHR5cGU9ImZpbGUiIGFjY2VwdD0i',
'aW1hZ2UvKiIgZGF0YS1zbG90PSIke2t9IiBoaWRkZW4+PC9sYWJlbD4ke3Bob3Rvc1trXT9gPGJ1',
'dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4gYmFkIiBkYXRhLXBhPSJkZWxwaCIgZGF0YS12',
'PSIke2t9Ij7Yrdiw2YE8L2J1dHRvbj5gOicnfTwvZGl2PmApLmpvaW4oJycpfTwvZGl2Pgo8aDM+',
'2KfZhNmC2KfZitmF2Kkg2KfZhNis2KfZhtio2YrYqTwvaDM+PHVsIGNsYXNzPSJsaXN0IHBnbCI+',
'JHtvcmQubWFwKChbayx0XSxpKT0+YDxsaT48bGFiZWwgY2xhc3M9ImNoayI+PGlucHV0IHR5cGU9',
'ImNoZWNrYm94IiBkYXRhLXBnPSIke2t9IiAke1AuaGlkZVBnLmluY2x1ZGVzKGspPycnOidjaGVj',
'a2VkJ30gJHtrPT09J3NldHRpbmdzJz8nZGlzYWJsZWQnOicnfT4gJHt0fTwvbGFiZWw+PHNwYW4+',
'PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtcGE9InVwIiBkYXRhLXY9IiR7',
'a30iICR7aT8nJzonZGlzYWJsZWQnfT7ilrI8L2J1dHRvbj4gPGJ1dHRvbiB0eXBlPSJidXR0b24i',
'IGNsYXNzPSJidG4iIGRhdGEtcGE9ImRuIiBkYXRhLXY9IiR7a30iICR7aTxvcmQubGVuZ3RoLTE/',
'Jyc6J2Rpc2FibGVkJ30+4pa8PC9idXR0b24+PC9zcGFuPjwvbGk+YCkuam9pbignJyl9PC91bD4K',
'PGgzPti52YbYp9i12LEg2YTZiNit2Kkg2KfZhNiq2K3Zg9mFPC9oMz48ZGl2IGNsYXNzPSJzdyI+',
'JHtXSURHLm1hcCgoW2ssdF0pPT5gPGxhYmVsIGNsYXNzPSJjaGsiPjxpbnB1dCB0eXBlPSJjaGVj',
'a2JveCIgZGF0YS13PSIke2t9IiAke1AuaGlkZVcuaW5jbHVkZXMoayk/Jyc6J2NoZWNrZWQnfT4g',
'JHt0fTwvbGFiZWw+YCkuam9pbignJyl9PC9kaXY+CjxoMz7Yqti52K/ZitmEINij2Yog2YPZhNmF',
'2Kkg2YHZiiDYp9mE2KjYsdmG2KfZhdisPC9oMz48cCBjbGFzcz0ibXV0IiBzdHlsZT0ibWFyZ2lu',
'OjAgMCA2cHgiPtin2LbYuti32YogItmI2LbYuSDYqti52K/ZitmEINin2YTZhti12YjYtSIg2YjY',
'qNi52K/ZitmGINin2LbYuti32Yog2LnZhNmJINij2Yog2YPZhNmF2Kkg2KPZiCDYudmG2YjYp9mG',
'INij2Ygg2LLYsdin2LEg2YjYutmK2ZHYsdmK2YcuINin2YTYqti62YrZitixINio2YrYuNmH2LEg',
'2YHZiiDYp9mE2LTYp9i02Kkg2YPZhNmH2KcuPC9wPgo8ZGl2IGNsYXNzPSJzdyI+PGJ1dHRvbiB0',
'eXBlPSJidXR0b24iIGNsYXNzPSJidG4gcHJpIiBkYXRhLXBhPSJlZGl0Ij7ZiNi22Lkg2KrYudiv',
'2YrZhCDYp9mE2YbYtdmI2LU8L2J1dHRvbj48L2Rpdj4KPHVsIGNsYXNzPSJsaXN0IiBzdHlsZT0i',
'bWFyZ2luLXRvcDo4cHgiPiR7T2JqZWN0LmVudHJpZXMoUC50ZXh0cykubWFwKChbayx2XSk9PmA8',
'bGk+PHNwYW4+PGJkaT4ke2VzYyhrKX08L2JkaT4g4oaQIDxiPjxiZGk+JHtlc2Modil9PC9iZGk+',
'PC9iPjwvc3Bhbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBiYWQiIGRhdGEtcGE9',
'ImRlbHR4dCIgZGF0YS12PSIke2VzYyhrKX0iPtin2LPYqtix2KzYp9i5PC9idXR0b24+PC9saT5g',
'KS5qb2luKCcnKXx8JzxsaSBjbGFzcz0ibXV0Ij7ZhNinINiq2YjYrNivINiq2LnYr9mK2YTYp9iq',
'INi52YTZiSDYp9mE2YbYtdmI2LU8L2xpPid9PC91bD4KPGRpdiBjbGFzcz0ic3ciIHN0eWxlPSJt',
'YXJnaW4tdG9wOjEycHgiPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIGJhZCIgZGF0',
'YS1wYT0icmVzZXRhbGwiPtil2LnYp9iv2Kkg2LbYqNi3INmD2YQg2KfZhNiq2K7YtdmK2LU8L2J1',
'dHRvbj48L2Rpdj5gfQpmdW5jdGlvbiByZWRyYXcoKXtjb25zdCBlPWRvY3VtZW50LmdldEVsZW1l',
'bnRCeUlkKCdwcmVmcycpO2lmKGUpZS5pbm5lckhUTUw9aW5uZXIoKX0KZnVuY3Rpb24gY2hhbmdl',
'ZFN0cnVjdCgpe2FwcGx5Q3NzKCk7c2F2ZSgpO2RvY3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2',
'ZW50KCdiYnAnKSl9CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxlPT57Y29uc3Qg',
'dD1lLnRhcmdldDtpZighdC5jbG9zZXN0Py4oJyNwcmVmcycpfHwhdC5kYXRhc2V0LnApcmV0dXJu',
'O2NvbnN0IGs9dC5kYXRhc2V0LnA7UFtrXT10LnR5cGU9PT0ncmFuZ2UnPyt0LnZhbHVlOnQudmFs',
'dWU7Y29uc3Qgbz1kb2N1bWVudC5nZXRFbGVtZW50QnlJZCgncHYtJytrKTtpZihvKW8udGV4dENv',
'bnRlbnQ9UFtrXSsoaz09PSdmb250Jz8nJSc6az09PSdyYWRpdXMnPydweCc6JyUnKTthcHBseUNz',
'cygpO3NhdmUoKX0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLGFzeW5jIGU9',
'Pntjb25zdCB0PWUudGFyZ2V0O2lmKCF0LmNsb3Nlc3Q/LignI3ByZWZzJykpcmV0dXJuOwogIGlm',
'KHQuZGF0YXNldC5wZyl7Y29uc3Qgaz10LmRhdGFzZXQucGc7UC5oaWRlUGc9UC5oaWRlUGcuZmls',
'dGVyKHg9PnghPT1rKTtpZighdC5jaGVja2VkKVAuaGlkZVBnLnB1c2goayk7Y2hhbmdlZFN0cnVj',
'dCgpO3JldHVybn0KICBpZih0LmRhdGFzZXQudyl7Y29uc3Qgaz10LmRhdGFzZXQudztQLmhpZGVX',
'PVAuaGlkZVcuZmlsdGVyKHg9PnghPT1rKTtpZighdC5jaGVja2VkKVAuaGlkZVcucHVzaChrKTth',
'cHBseUNzcygpO3NhdmUoKTtyZXR1cm59CiAgaWYodC5kYXRhc2V0LnNsb3QmJnQuZmlsZXNbMF0p',
'e2NvbnN0IGs9dC5kYXRhc2V0LnNsb3Q7dHJ5e2NvbnN0IGI9YXdhaXQgc2hyaW5rKHQuZmlsZXNb',
'MF0pO2F3YWl0IGlkYk9wKCdwdXQnLGssYik7cGhvdG9zW2tdPWI7aWYodXJsc1trXSlVUkwucmV2',
'b2tlT2JqZWN0VVJMKHVybHNba10pO3VybHNba109VVJMLmNyZWF0ZU9iamVjdFVSTChiKTttb3Vu',
'dFBoKCk7aWYoUC5iZyE9PSdwaG90bycpe1AuYmc9J3Bob3RvJztzYXZlKCl9YXBwbHlDc3MoKTty',
'ZWRyYXcoKX1jYXRjaCh4KXt3aW5kb3cuQkJIPy50b2FzdCgn2KrYudiw2LEg2K3Zgdi4INin2YTY',
'tdmI2LHYqdiMINis2LHZkdio2Yog2LXZiNix2Kkg2KrYp9mG2YrYqScpfX19KTsKZG9jdW1lbnQu',
'YWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jIGU9PnsKICBpZihlZGl0JiYhZS50YXJnZXQu',
'Y2xvc2VzdCgnLmJicC1vdiwuYmJwLWJhcicpKXtlLnByZXZlbnREZWZhdWx0KCk7ZS5zdG9wUHJv',
'cGFnYXRpb24oKTtlLnN0b3BJbW1lZGlhdGVQcm9wYWdhdGlvbigpO3JldHVybiBlZGl0QXQoZS5j',
'bGllbnRYLGUuY2xpZW50WSl9CiAgY29uc3QgYj1lLnRhcmdldC5jbG9zZXN0Py4oJyNwcmVmcyBb',
'ZGF0YS1wYV0nKTtpZighYilyZXR1cm47Y29uc3QgYT1iLmRhdGFzZXQucGEsdj1iLmRhdGFzZXQu',
'djsKICBpZihhPT09J21vZGUnKXtQLm1vZGU9djthcHBseUNzcygpO3NhdmUoKTtyZWRyYXcoKX0K',
'ICBlbHNlIGlmKGE9PT0nZGVuc2UnKXtQLmRlbnNlPXY9PT0nMSc7YXBwbHlDc3MoKTtzYXZlKCk7',
'cmVkcmF3KCl9CiAgZWxzZSBpZihhPT09J2JnJyl7UC5iZz12O2lmKHYhPT0nbm9uZScpUC5iZ1By',
'ZXY9djthcHBseUNzcygpO3NhdmUoKTtyZWRyYXcoKX0KICBlbHNlIGlmKGE9PT0nY29sb3JzJyl7',
'T2JqZWN0LmFzc2lnbihQLHthY2M6REVGLmFjYyx3MTpERUYudzEsdzI6REVGLncyLHJhaWw6REVG',
'LnJhaWx9KTthcHBseUNzcygpO3NhdmUoKTtyZWRyYXcoKX0KICBlbHNlIGlmKGE9PT0nZGVscGgn',
'KXt0cnl7YXdhaXQgaWRiT3AoJ2RlbCcsdil9Y2F0Y2goeCl7fWRlbGV0ZSBwaG90b3Nbdl07aWYo',
'dXJsc1t2XSl7VVJMLnJldm9rZU9iamVjdFVSTCh1cmxzW3ZdKTtkZWxldGUgdXJsc1t2XX1tb3Vu',
'dFBoKCk7YXBwbHlDc3MoKTtyZWRyYXcoKX0KICBlbHNlIGlmKGE9PT0ndXAnfHxhPT09J2RuJyl7',
'Y29uc3QgaWRzPXBhZ2VzQWxsKCkubWFwKHA9PnBbMF0pLnNvcnQoKHgseSk9Pntjb25zdCBpPVAu',
'b3JkZXIuaW5kZXhPZih4KSxqPVAub3JkZXIuaW5kZXhPZih5KTtyZXR1cm4oaTwwPzk5OmkpLShq',
'PDA/OTk6ail9KSxpPWlkcy5pbmRleE9mKHYpLGo9YT09PSd1cCc/aS0xOmkrMTtpZihqPj0wJiZq',
'PGlkcy5sZW5ndGgpe1tpZHNbaV0saWRzW2pdXT1baWRzW2pdLGlkc1tpXV07UC5vcmRlcj1pZHM7',
'Y2hhbmdlZFN0cnVjdCgpfX0KICBlbHNlIGlmKGE9PT0nZWRpdCcpe3NldEVkaXQodHJ1ZSl9CiAg',
'ZWxzZSBpZihhPT09J2RlbHR4dCcpe2RlbGV0ZSBQLnRleHRzW3ZdO3NhdmUoKTtkb2N1bWVudC5k',
'aXNwYXRjaEV2ZW50KG5ldyBFdmVudCgnYmJwJykpfQogIGVsc2UgaWYoYT09PSdyZXNldGFsbCcp',
'e2lmKCFiLmRhdGFzZXQuYXJtZWQpe2IuZGF0YXNldC5hcm1lZD0xO2IudGV4dENvbnRlbnQ9J9in',
'2LbYuti32Yog2KrYp9mG2Yog2YTZhNiq2KPZg9mK2K8nO3JldHVybn1jb25zdCBiZz1QLmJnO1A9',
'Y2xlYW4obnVsbCk7YXBwbHlDc3MoKTtzYXZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcg',
'RXZlbnQoJ2JicCcpKX0KfSx0cnVlKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignYmJwJywo',
'KT0+c2V0VGltZW91dCgoKT0+e292QWxsKCk7cmVkcmF3KCl9LDApKTsKZG9jdW1lbnQuYWRkRXZl',
'bnRMaXN0ZW5lcignYmJwLXNvZnQnLCgpPT5zZXRUaW1lb3V0KCgpPT57b3ZBbGwoKTtyZWRyYXco',
'KX0sMCkpOwovKiAtLS0tIGNsaWNrLXRvLWVkaXQgdGV4dCAtLS0tICovCmZ1bmN0aW9uIHNldEVk',
'aXQob24pe2VkaXQ9b247ZG9jdW1lbnQuYm9keS5jbGFzc0xpc3QudG9nZ2xlKCdiYnAtZWRpdCcs',
'b24pO2RvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJy5iYnAtYmFyJyk/LnJlbW92ZSgpOwogIGlmKG9u',
'KXtjb25zdCBkPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2RpdicpO2QuY2xhc3NOYW1lPSdiYnAt',
'YmFyJztkLmlubmVySFRNTD0nPHNwYW4+2YjYtti5INin2YTYqti52K/ZitmEOiDYp9i22LrYt9mK',
'INi52YTZiSDYo9mKINmG2LUg2YTYqti62YrZitix2Yc8L3NwYW4+PGJ1dHRvbiBjbGFzcz0iYnRu',
'IiB0eXBlPSJidXR0b24iPtil2YbZh9in2KE8L2J1dHRvbj4nO2QucXVlcnlTZWxlY3RvcignYnV0',
'dG9uJykub25jbGljaz1lPT57ZS5zdG9wUHJvcGFnYXRpb24oKTtzZXRFZGl0KGZhbHNlKTtyZWRy',
'YXcoKX07ZG9jdW1lbnQuYm9keS5hcHBlbmRDaGlsZChkKX19CmZ1bmN0aW9uIHRleHRBdCh4LHkp',
'e2xldCBuPW51bGwsbz0wO2lmKGRvY3VtZW50LmNhcmV0UG9zaXRpb25Gcm9tUG9pbnQpe2NvbnN0',
'IHA9ZG9jdW1lbnQuY2FyZXRQb3NpdGlvbkZyb21Qb2ludCh4LHkpO2lmKHApe249cC5vZmZzZXRO',
'b2RlO289cC5vZmZzZXR9fWVsc2UgaWYoZG9jdW1lbnQuY2FyZXRSYW5nZUZyb21Qb2ludCl7Y29u',
'c3Qgcj1kb2N1bWVudC5jYXJldFJhbmdlRnJvbVBvaW50KHgseSk7aWYocil7bj1yLnN0YXJ0Q29u',
'dGFpbmVyO289ci5zdGFydE9mZnNldH19CiAgaWYobiYmbi5ub2RlVHlwZT09PTMmJm4ubm9kZVZh',
'bHVlLnRyaW0oKSl7Y29uc3Qgcj1kb2N1bWVudC5jcmVhdGVSYW5nZSgpO3Iuc2VsZWN0Tm9kZUNv',
'bnRlbnRzKG4pO2NvbnN0IHJzPVsuLi5yLmdldENsaWVudFJlY3RzKCldO2lmKHJzLnNvbWUocT0+',
'eD49cS5sZWZ0LTQmJng8PXEucmlnaHQrNCYmeT49cS50b3AtNCYmeTw9cS5ib3R0b20rNCkpcmV0',
'dXJuIG59CiAgbGV0IGVsPWRvY3VtZW50LmVsZW1lbnRGcm9tUG9pbnQoeCx5KTtmb3IobGV0IGs9',
'MDtlbCYmazw0JiZlbCE9PWRvY3VtZW50LmJvZHk7aysrLGVsPWVsLnBhcmVudEVsZW1lbnQpe2Nv',
'bnN0IHc9ZG9jdW1lbnQuY3JlYXRlVHJlZVdhbGtlcihlbCxOb2RlRmlsdGVyLlNIT1dfVEVYVCk7',
'bGV0IG07d2hpbGUobT13Lm5leHROb2RlKCkpaWYobS5ub2RlVmFsdWUudHJpbSgpJiYhc2tpcCht',
'KSlyZXR1cm4gbX1yZXR1cm4gbnVsbH0KZnVuY3Rpb24gZWRpdEF0KHgseSl7Y29uc3Qgbj10ZXh0',
'QXQoeCx5KTtpZighbnx8c2tpcChuKSlyZXR1cm4gd2luZG93LkJCSD8udG9hc3QoJ9mF2YHZiti0',
'INmG2LUg2YfZhtinJyk7Y29uc3QgY3VyPW4ubm9kZVZhbHVlLnRyaW0oKTsKICBpZigvXltcZFxz',
'Liw6JS8rXC3igJPCtygpXSskLy50ZXN0KGN1cikpcmV0dXJuIHdpbmRvdy5CQkg/LnRvYXN0KCfY',
'p9mE2KPYsdmC2KfZhSDYrNin2YrYqSDZhdmGINin2YTYqNmK2KfZhtin2Kog2YjZhdi0INio2KrY',
'qti62YrYsSDZhdmGINmH2YbYpycpOwogIGNvbnN0IG9yaWc9T2JqZWN0LmtleXMoUC50ZXh0cyku',
'ZmluZChrPT5QLnRleHRzW2tdPT09Y3VyKXx8Y3VyOwogIGNvbnN0IG89ZG9jdW1lbnQuY3JlYXRl',
'RWxlbWVudCgnZGl2Jyk7by5jbGFzc05hbWU9J2JicC1vdic7by5pbm5lckhUTUw9Jzxmb3JtPjxi',
'Ptiq2LnYr9mK2YQg2KfZhNmG2LU8L2I+PHNwYW4gY2xhc3M9Im11dCI+2KfZhNij2LXZhNmKOiA8',
'YmRpPjwvYmRpPjwvc3Bhbj48aW5wdXQgbmFtZT0idiIgbWF4bGVuZ3RoPSIyMDAiIHJlcXVpcmVk',
'PjxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4PC9idXR0b24+',
'PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtYz0iMSI+2KXZhNi62KfYoTwv',
'YnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1yPSIxIj7Y',
'p9iz2KrYsdis2KfYuSDYp9mE2KPYtdmE2Yo8L2J1dHRvbj48L2Rpdj48L2Zvcm0+JzsKICBvLnF1',
'ZXJ5U2VsZWN0b3IoJ2JkaScpLnRleHRDb250ZW50PW9yaWc7Y29uc3QgZj1vLnF1ZXJ5U2VsZWN0',
'b3IoJ2Zvcm0nKTtmLnYudmFsdWU9Y3VyO2RvY3VtZW50LmJvZHkuYXBwZW5kQ2hpbGQobyk7Zi52',
'LmZvY3VzKCk7Zi52LnNlbGVjdCgpOwogIG8uYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2PT57',
'ZXYuc3RvcFByb3BhZ2F0aW9uKCk7aWYoZXYudGFyZ2V0PT09b3x8ZXYudGFyZ2V0LmRhdGFzZXQu',
'YylvLnJlbW92ZSgpO2Vsc2UgaWYoZXYudGFyZ2V0LmRhdGFzZXQucil7ZGVsZXRlIFAudGV4dHNb',
'b3JpZ107by5yZW1vdmUoKTtzYXZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQo',
'J2JicCcpKX19KTsKICBmLm9uc3VibWl0PWV2PT57ZXYucHJldmVudERlZmF1bHQoKTtjb25zdCB2',
'PWYudi52YWx1ZS50cmltKCk7aWYodiYmdiE9PW9yaWcpUC50ZXh0c1tvcmlnXT12O2Vsc2UgZGVs',
'ZXRlIFAudGV4dHNbb3JpZ107by5yZW1vdmUoKTtzYXZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVu',
'dChuZXcgRXZlbnQoJ2JicCcpKX19Ci8qIC0tLS0gaW5pdCAtLS0tICovCnRyeXtQPWNsZWFuKEpT',
'T04ucGFyc2UobG9jYWxTdG9yYWdlLmdldEl0ZW0oJ2JiLXByZWZzJyl8fCdudWxsJykpfWNhdGNo',
'KGUpe30KYXBwbHlDc3MoKTtsb2FkUGhvdG9zKCk7bG9hZCgpO3NldFRpbWVvdXQob3ZBbGwsMCk7',
'Cn0pKCk7Cjwvc2NyaXB0Pgo8c2NyaXB0PgovKiA9PT09PSBzZXJ2ZXItYmFja2VkIHVzZXJzLCBy',
'b2xlcyBhbmQgbG9naW4gPT09PT0gKi8KKGZ1bmN0aW9uKCl7CmNvbnN0ICQ9KHMscj1kb2N1bWVu',
'dCk9PnIucXVlcnlTZWxlY3RvcihzKTsKY29uc3QgZXNjPXY9PlN0cmluZyh2Pz8nJykucmVwbGFj',
'ZSgvWyY8PiInXS9nLGM9Pih7JyYnOicmYW1wOycsJzwnOicmbHQ7JywnPic6JyZndDsnLCciJzon',
'JnF1b3Q7JywiJyI6JyYjMzk7J31bY10pKTsKY29uc3QgUk9MRT17YWRtaW46J9mF2K/ZitixJyxr',
'ZWVwZXI6J9ij2YXZitmGINmF2K7YstmGJyxlbGVjdHJpY2FsOifZhdiz2KrZhNmFINmD2YfYsdio',
'2KfYoScsdmlld2VyOifZhdi02KfZh9iv2Kkg2YHZgti3J307CmNvbnN0IFZJRVdfUEc9WydkYXNo',
'JywnaXRlbXMnLCdzdG9jaycsJ2JhbCcsJ2xvZycsJ3JlcCcsJ3RjYXQnLCdsYWJlbHMnLCdwcmlu',
'dCddOwpsZXQgbWU9d2luZG93LldQQXBpLnVzZXIoKSxnYXRlRWw9bnVsbCxzdGFydGVkPWZhbHNl',
'OwpmdW5jdGlvbiBvdmVybGF5KGh0bWwpe2lmKCFnYXRlRWwpe2dhdGVFbD1kb2N1bWVudC5jcmVh',
'dGVFbGVtZW50KCdkaXYnKTtnYXRlRWwuY2xhc3NOYW1lPSdiYnUtZ2F0ZSc7ZG9jdW1lbnQuYm9k',
'eS5hcHBlbmRDaGlsZChnYXRlRWwpfWdhdGVFbC5pbm5lckhUTUw9JzxkaXYgY2xhc3M9ImJidS1i',
'b3giPicraHRtbCsnPC9kaXY+JztyZXR1cm4gZ2F0ZUVsfQpmdW5jdGlvbiBzaG93Q29uZmlnKGVy',
'cm9yKXsKICBjb25zdCBlbD1vdmVybGF5KCc8aDIgc3R5bGU9Im1hcmdpbjowIj7Ysdio2LcgV2Fy',
'ZWhvdXNlIFBybyDYqNin2YTYtNmK2Ko8L2gyPjxwIGNsYXNzPSJtdXQiPtij2K/YrtmEINix2KfY',
'qNi3IEdvb2dsZSBBcHBzIFNjcmlwdCDYp9mE2YXZhti02YjYsSDZg9mAIFdlYiBBcHAg2YjZitmG',
'2KrZh9mKINio2YAgPGJkaT4vZXhlYzwvYmRpPi4g2YTYpyDZitmI2KzYryDZhdmB2KrYp9itINmF',
'2LTYqtix2YMuPC9wPjxmb3JtIGlkPSJ3cENvbmZpZyI+PGxhYmVsPtix2KfYqNi3IFdlYiBBcHA8',
'aW5wdXQgbmFtZT0idXJsIiB0eXBlPSJ1cmwiIHJlcXVpcmVkIHBsYWNlaG9sZGVyPSJodHRwczov',
'L3NjcmlwdC5nb29nbGUuY29tL21hY3Jvcy9zLy4uLi9leGVjIiB2YWx1ZT0iJytlc2MoV1BBcGku',
'dXJsKCkpKyciIHN0eWxlPSJkaXJlY3Rpb246bHRyIj48L2xhYmVsPjxkaXYgaWQ9IndwRXJyIiBz',
'dHlsZT0iY29sb3I6dmFyKC0tYmFkKTttaW4taGVpZ2h0OjEuNGVtIj4nK2VzYyhlcnJvcnx8Jycp',
'Kyc8L2Rpdj48YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7YrdmB2Lgg2YjYp9mE2KrYrdmC2YI8L2J1',
'dHRvbj48L2Zvcm0+Jyk7CiAgZWwucXVlcnlTZWxlY3RvcignI3dwQ29uZmlnJykub25zdWJtaXQ9',
'YXN5bmMgZT0+e2UucHJldmVudERlZmF1bHQoKTtjb25zdCB1cmw9ZS50YXJnZXQudXJsLnZhbHVl',
'LnRyaW0oKSxlcnI9ZWwucXVlcnlTZWxlY3RvcignI3dwRXJyJyk7aWYoIS9eaHR0cHM6XC9cL3Nj',
'cmlwdFwuZ29vZ2xlXC5jb21cL21hY3Jvc1wvc1wvW14vXStcL2V4ZWMkLy50ZXN0KHVybCkpe2Vy',
'ci50ZXh0Q29udGVudD0n2KfZhNix2KfYqNi3INi62YrYsSDYtdit2YrYrS4g2KfYs9iq2K7Yr9mF',
'INix2KfYqNi3IFdlYiBBcHAg2KfZhNmF2YbYqtmH2Yog2KjZgCAvZXhlYyc7cmV0dXJufVdQQXBp',
'LmNvbmZpZ3VyZSh1cmwpO2Vyci50ZXh0Q29udGVudD0n2KzYp9ix2Yog2KfZhNiq2K3ZgtmCINmF',
'2YYg2KfZhNin2KrYtdin2YTigKYnO2F3YWl0IHN0YXJ0KHRydWUpfTsKfQpmdW5jdGlvbiBzaG93',
'U2V0dXAoZGF0YSl7CiAgY29uc3QgZWw9b3ZlcmxheSgnPGgyIHN0eWxlPSJtYXJnaW46MCI+2KXY',
'udiv2KfYryDYp9mE2YXYr9mK2LEg2KfZhNij2YjZhCDZhdi32YTZiNioPC9oMj48cD7ZhNmFINmK',
'2KrZhSDYpdmG2LTYp9ihINit2LPYp9ioINin2YTZhdiv2YrYsSDYp9mE2LHYptmK2LPZiiDYqNi5',
'2K8uINmF2YYgR29vZ2xlIFNoZWV0INin2YHYqtitINmC2KfYptmF2KkgPGI+V2FyZWhvdXNlIFBy',
'bzwvYj4g2KvZhSDYp9iu2KrYsSA8Yj7YpdmG2LTYp9ihINin2YTZhdiv2YrYsSDYp9mE2KPZiNmE',
'ICjZhdix2Kkg2YjYp9it2K/YqSk8L2I+LiDYqNi52K8g2KXZhti02KfYoSDYp9mE2K3Ys9in2Kgg',
'2KfYsdis2Lkg2YfZhtinINmI2LPYrNmR2YQg2KfZhNiv2K7ZiNmELjwvcD48cCBjbGFzcz0ibXV0',
'Ij7ZhNmIINin2YTZgtin2KbZhdipINi62YrYsSDYuNin2YfYsdip2Iwg2KPYudivINiq2K3ZhdmK',
'2YQg2YXZhNmBIEdvb2dsZSBTaGVldCDYo9mIINin2YHYqtitINmF2K3YsdixIEFwcHMgU2NyaXB0',
'INmI2LTYutmR2YQg2KXYrNix2KfYoSDYp9mE2KXYudiv2KfYryDYp9mE2YXYrti12LUg2YXZhiDZ',
'gtin2KbZhdipINin2YTYqNix2YbYp9mF2KwuPC9wPjxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiBj',
'bGFzcz0iYnRuIHByaSIgaWQ9IndwUmV0cnkiPtil2LnYp9iv2Kkg2KfZhNiq2K3ZgtmCPC9idXR0',
'b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBpZD0id3BVcmwiPtiq2LrZitmK2LEg2LHYp9io2Lcg2KfZ',
'hNix2KjYtzwvYnV0dG9uPjwvZGl2PicpOwogIGVsLnF1ZXJ5U2VsZWN0b3IoJyN3cFJldHJ5Jyku',
'b25jbGljaz0oKT0+c3RhcnQodHJ1ZSk7ZWwucXVlcnlTZWxlY3RvcignI3dwVXJsJykub25jbGlj',
'az0oKT0+c2hvd0NvbmZpZygnJyk7Cn0KZnVuY3Rpb24gc2hvd0xvZ2luKGVycm9yKXsKICBjb25z',
'dCBlbD1vdmVybGF5KCc8aDIgc3R5bGU9Im1hcmdpbjowIj7Yqtiz2KzZitmEINin2YTYr9iu2YjZ',
'hDwvaDI+PHAgY2xhc3M9Im11dCI+2KfYs9iq2K7Yr9mFINin2LPZhSDYp9mE2YXYs9iq2K7Yr9mF',
'INmI2KfZhNix2YLZhSDYp9mE2LPYsdmKINin2YTYsNmKINij2YbYtNij2Ycg2YXYr9mK2LEg2KfZ',
'hNmG2LjYp9mFLjwvcD48Zm9ybSBpZD0id3BMb2dpbiIgY2xhc3M9ImZvcm0iPjxsYWJlbD7Yp9iz',
'2YUg2KfZhNmF2LPYqtiu2K/ZhTxpbnB1dCBuYW1lPSJ1aWQiIGF1dG9jb21wbGV0ZT0idXNlcm5h',
'bWUiIHJlcXVpcmVkIG1heGxlbmd0aD0iMzAiIHN0eWxlPSJkaXJlY3Rpb246bHRyIj48L2xhYmVs',
'PjxsYWJlbD7Yp9mE2LHZgtmFINin2YTYs9ix2Yo8aW5wdXQgbmFtZT0icGluIiB0eXBlPSJwYXNz',
'd29yZCIgaW5wdXRtb2RlPSJudW1lcmljIiBhdXRvY29tcGxldGU9ImN1cnJlbnQtcGFzc3dvcmQi',
'IHJlcXVpcmVkIG1pbmxlbmd0aD0iNiIgbWF4bGVuZ3RoPSIxMiI+PC9sYWJlbD48bGFiZWwgY2xh',
'c3M9ImNoayIgc3R5bGU9ImRpc3BsYXk6ZmxleDtnYXA6OHB4O2FsaWduLWl0ZW1zOmNlbnRlciI+',
'PGlucHV0IHR5cGU9ImNoZWNrYm94IiBuYW1lPSJyZW1lbWJlciIgc3R5bGU9IndpZHRoOmF1dG8i',
'PiDYqtiw2YPYsdmG2Yog2LnZhNmJINmH2LDYpyDYp9mE2KzZh9in2LI8L2xhYmVsPjxkaXYgaWQ9',
'IndwRXJyIiBzdHlsZT0iY29sb3I6dmFyKC0tYmFkKTtmb250LXdlaWdodDo3MDA7bWluLWhlaWdo',
'dDoxLjRlbSI+Jytlc2MoZXJyb3J8fCcnKSsnPC9kaXY+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+',
'2K/YrtmI2YQ8L2J1dHRvbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgaWQ9Indw',
'Q2hhbmdlVXJsIj7Yqti62YrZitixINix2KfYqNi3INin2YTYsdio2Lc8L2J1dHRvbj48L2Zvcm0+',
'Jyk7CiAgY29uc3QgZm9ybT1lbC5xdWVyeVNlbGVjdG9yKCcjd3BMb2dpbicpO2Zvcm0udWlkLmZv',
'Y3VzKCk7Zm9ybS5vbnN1Ym1pdD1hc3luYyBlPT57ZS5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IGVy',
'cj1lbC5xdWVyeVNlbGVjdG9yKCcjd3BFcnInKSxidG49Zm9ybS5xdWVyeVNlbGVjdG9yKCdidXR0',
'b25bdHlwZT0ic3VibWl0Il0sYnV0dG9uOm5vdChbdHlwZV0pJyk7ZXJyLnRleHRDb250ZW50PScn',
'O2J0bi5kaXNhYmxlZD10cnVlO3RyeXtjb25zdCByZXN1bHQ9YXdhaXQgV1BBcGkubG9naW4oZm9y',
'bS51aWQudmFsdWUudHJpbSgpLGZvcm0ucGluLnZhbHVlLGZvcm0ucmVtZW1iZXIuY2hlY2tlZCk7',
'bWU9cmVzdWx0LnVzZXI7d2luZG93LldQX0lOSVRJQUxfREFUQT1hd2FpdCBXUEFwaS5jYWxsKCdn',
'ZXREYXRhJyxbXSk7Z2F0ZUVsPy5yZW1vdmUoKTtnYXRlRWw9bnVsbDtXUEFwaS5yZXNvbHZlKCk7',
'ZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQoJ2JicC1sb2dpbicpKX1jYXRjaCh4KXtl',
'cnIudGV4dENvbnRlbnQ9U3RyaW5nKHg/Lm1lc3NhZ2V8fHgpO2J0bi5kaXNhYmxlZD1mYWxzZX19',
'OwogIGVsLnF1ZXJ5U2VsZWN0b3IoJyN3cENoYW5nZVVybCcpLm9uY2xpY2s9KCk9PnNob3dDb25m',
'aWcoJycpOwp9CmFzeW5jIGZ1bmN0aW9uIHN0YXJ0KHJldHJ5KXsKICBpZihzdGFydGVkJiYhcmV0',
'cnkpcmV0dXJuO3N0YXJ0ZWQ9dHJ1ZTsKICBpZighV1BBcGkudXJsKCkpe3Nob3dDb25maWcoJycp',
'O3JldHVybn0KICB0cnl7CiAgICBjb25zdCBpbmZvPWF3YWl0IFdQQXBpLmJvb3RzdHJhcCgpOwog',
'ICAgaWYoaW5mby5uZWVkc1NldHVwKXtzaG93U2V0dXAoaW5mbyk7cmV0dXJufQogICAgaWYoV1BB',
'cGkuYXV0aGVudGljYXRlZCgpKXsKICAgICAgdHJ5e3dpbmRvdy5XUF9JTklUSUFMX0RBVEE9YXdh',
'aXQgV1BBcGkuY2FsbCgnZ2V0RGF0YScsW10pO21lPVdQQXBpLnVzZXIoKTtnYXRlRWw/LnJlbW92',
'ZSgpO2dhdGVFbD1udWxsO1dQQXBpLnJlc29sdmUoKTtyZXR1cm59CiAgICAgIGNhdGNoKGUpe1dQ',
'QXBpLmNsZWFyQXV0aCgpfQogICAgfQogICAgc2hvd0xvZ2luKCcnKTsKICB9Y2F0Y2goZSl7c2hv',
'd0NvbmZpZyhlPy5tZXNzYWdlfHwn2KrYudiw2LEg2KfZhNin2KrYtdin2YQnKX0KfQpmdW5jdGlv',
'biByZWZyZXNoVXNlcnMoKXsKICBjb25zdCBsaXN0PSQoJyN3cFVzZXJMaXN0Jyk7aWYoIWxpc3R8',
'fCFtZXx8bWUucm9sZSE9PSdhZG1pbicpcmV0dXJuOwogIFdQQXBpLmNhbGwoJ2xpc3RVc2Vycycs',
'W10pLnRoZW4odXNlcnM9PnsKICAgIGNvbnN0IHRhcmdldD0kKCcjd3BVc2VyTGlzdCcpO2lmKCF0',
'YXJnZXQpcmV0dXJuOwogICAgdGFyZ2V0LmlubmVySFRNTD0odXNlcnN8fFtdKS5tYXAodT0+Jzxk',
'aXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuO2JvcmRl',
'ci1ib3R0b206MXB4IHNvbGlkIHZhcigtLWxpbmUpO3BhZGRpbmc6OHB4IDAiPjxkaXY+PGI+Jytl',
'c2ModS5uYW1lKSsnPC9iPjxkaXYgY2xhc3M9Im11dCI+Jytlc2ModS51aWQpKycgwrcgJytlc2Mo',
'Uk9MRVt1LnJvbGVdfHx1LnJvbGUpKycgwrcgJysodS5hY3RpdmU/J9mG2LTYtyc6J9mF2YjZgtmI',
'2YEnKSsodS5yZWN2TmFtZT8nIMK3ICcrZXNjKHUucmVjdk5hbWUpOicnKSsnPC9kaXY+PC9kaXY+',
'PGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS13',
'cC1yZXNldD0iJytlc2ModS51aWQpKyciPtiq2LrZitmK2LEgUElOPC9idXR0b24+PGJ1dHRvbiB0',
'eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtd3AtYWN0aXZlPSInK2VzYyh1LnVpZCkrJyIg',
'ZGF0YS1hY3RpdmU9IicrKHUuYWN0aXZlPycwJzonMScpKyciPicrKHUuYWN0aXZlPyfYpdmK2YLY',
'p9mBJzon2KrZgdi52YrZhCcpKyc8L2J1dHRvbj48L2Rpdj48L2Rpdj4nKS5qb2luKCcnKXx8Jzxw',
'IGNsYXNzPSJtdXQiPtmE2Kcg2YrZiNis2K8g2YXYs9iq2K7Yr9mF2YjZhi48L3A+JzsKICB9KS5j',
'YXRjaChlPT57Y29uc3QgdGFyZ2V0PSQoJyN3cFVzZXJMaXN0Jyk7aWYodGFyZ2V0KXRhcmdldC50',
'ZXh0Q29udGVudD0n2KrYudiw2LEg2KrYrdmF2YrZhCDYp9mE2YXYs9iq2K7Yr9mF2YrZhjogJytl',
'Lm1lc3NhZ2V9KTsKfQpjb25zdCBCPXsKICBsb2FkKCl7bWU9V1BBcGkudXNlcigpfHxtZX0sCiAg',
'Y2FuKGEpe2NvbnN0IHI9KG1lfHxXUEFwaS51c2VyKCkpPy5yb2xlO2lmKGE9PT0nYWRtaW4nKXJl',
'dHVybiByPT09J2FkbWluJztyZXR1cm4gcj09PSdhZG1pbid8fHI9PT0na2VlcGVyJ30sCiAgcGFn',
'ZShrKXtjb25zdCByPShtZXx8V1BBcGkudXNlcigpKT8ucm9sZTtpZihyPT09J2FkbWluJylyZXR1',
'cm4gdHJ1ZTtpZihyPT09J2tlZXBlcicpcmV0dXJuIGshPT0nc2V0dGluZ3MnO3JldHVybiBWSUVX',
'X1BHLmluY2x1ZGVzKGspfSwKICBwYWdlcyhsKXtyZXR1cm4gbC5maWx0ZXIocD0+Qi5wYWdlKHBb',
'MF0pKX0sCiAgdXNlcigpe3JldHVybiBtZXx8V1BBcGkudXNlcigpfSwKICBzZWxmUGluKCl7cmV0',
'dXJuIGZhbHNlfSwKICBuYXZIdG1sKCl7Y29uc3QgdT1CLnVzZXIoKTtyZXR1cm4gdT8nPGJ1dHRv',
'biBkYXRhLW1lPSIxIj48c3ZnIHZpZXdCb3g9IjAgMCAyNCAyNCI+PGNpcmNsZSBjeD0iMTIiIGN5',
'PSI4IiByPSI0Ii8+PHBhdGggZD0iTTQgMjFjMC00IDQtNiA4LTZzOCAyIDggNiIvPjwvc3ZnPicr',
'ZXNjKHUubmFtZSkrJyDCtyAnK2VzYyhST0xFW3Uucm9sZV18fHUucm9sZSkrJzwvYnV0dG9uPic6',
'Jyd9LAogIGh0bWwoKXtpZighQi5jYW4oJ2FkbWluJykpcmV0dXJuICcnO3NldFRpbWVvdXQocmVm',
'cmVzaFVzZXJzLDApO3JldHVybiAnPGRpdiBjbGFzcz0iY2FyZCIgaWQ9IndwVXNlcnMiIHN0eWxl',
'PSJtYXgtd2lkdGg6ODYwcHg7bWFyZ2luLWJvdHRvbToxNHB4Ij48aDI+2KfZhNmF2LPYqtiu2K/Z',
'hdmI2YYg2YjYp9mE2LXZhNin2K3Zitin2Ko8L2gyPjxwIGNsYXNzPSJtdXQiPtil2YbYtNin2KEg',
'2KfZhNit2LPYp9io2KfYqiDZiNil2YrZgtin2YHZh9inINmI2KXYudin2K/YqSDYqti52YrZitmG',
'IFBJTi4g2YXYs9iq2YTZhSDYp9mE2YPZh9ix2KjYp9ihINmK2K3Yqtin2Kwg2KfYs9mFINin2LPY',
'qtmE2KfZhSDZhdi32KfYqNmC2YvYpyDZhNmE2KfYs9mFINin2YTZhdiz2KzZhCDZgdmKINin2YTY',
'rdix2YPYqS48L3A+PGZvcm0gaWQ9IndwVXNlckZvcm0iIGNsYXNzPSJmb3JtIj48bGFiZWw+2KfY',
's9mFINin2YTZhdiz2KrYrtiv2YU8aW5wdXQgbmFtZT0idWlkIiByZXF1aXJlZCBtaW5sZW5ndGg9',
'IjMiIG1heGxlbmd0aD0iMzAiIHBhdHRlcm49IltBLVphLXowLTkuXy1dKyIgc3R5bGU9ImRpcmVj',
'dGlvbjpsdHIiPjwvbGFiZWw+PGxhYmVsPtin2YTYp9iz2YUg2KfZhNi42KfZh9ixPGlucHV0IG5h',
'bWU9Im5hbWUiIHJlcXVpcmVkIG1heGxlbmd0aD0iNjAiPjwvbGFiZWw+PGxhYmVsPtin2YTYtdmE',
'2KfYrdmK2Kk8c2VsZWN0IG5hbWU9InJvbGUiPjxvcHRpb24gdmFsdWU9ImtlZXBlciI+2KPZhdmK',
'2YYg2YXYrtiy2YY8L29wdGlvbj48b3B0aW9uIHZhbHVlPSJlbGVjdHJpY2FsIj7Zhdiz2KrZhNmF',
'INmD2YfYsdio2KfYoTwvb3B0aW9uPjxvcHRpb24gdmFsdWU9InZpZXdlciI+2YXYtNin2YfYr9ip',
'INmB2YLYtzwvb3B0aW9uPjxvcHRpb24gdmFsdWU9ImFkbWluIj7Zhdiv2YrYsTwvb3B0aW9uPjwv',
'c2VsZWN0PjwvbGFiZWw+PGxhYmVsPtin2LPZhSDYp9mE2KfYs9iq2YTYp9mFICjZhNmE2YPZh9ix',
'2KjYp9ihKTxpbnB1dCBuYW1lPSJyZWN2TmFtZSIgbWF4bGVuZ3RoPSI4MCI+PC9sYWJlbD48bGFi',
'ZWw+UElOINmF2YYgNiDYpdmE2YkgMTIg2LHZgtmF2YvYpzxpbnB1dCBuYW1lPSJwaW4iIHR5cGU9',
'InBhc3N3b3JkIiBpbnB1dG1vZGU9Im51bWVyaWMiIG1pbmxlbmd0aD0iNiIgbWF4bGVuZ3RoPSIx',
'MiIgcGxhY2Vob2xkZXI9ItmF2LfZhNmI2Kgg2YTZhNmF2LPYqtiu2K/ZhSDYp9mE2KzYr9mK2K8g',
'2YHZgti3Ij48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtit2YHYuCDYp9mE2YXYs9iq',
'2K7Yr9mFPC9idXR0b24+PC9mb3JtPjxkaXYgaWQ9IndwVXNlckVyciIgY2xhc3M9Im11dCI+PC9k',
'aXY+PGRpdiBpZD0id3BVc2VyTGlzdCIgc3R5bGU9Im1hcmdpbi10b3A6MTJweCI+2KzYp9ix2Yog',
'2KrYrdmF2YrZhCDYp9mE2YXYs9iq2K7Yr9mF2YrZhuKApjwvZGl2PjwvZGl2Pid9LAogIG1lKCl7',
'CiAgICBjb25zdCB1PUIudXNlcigpO2lmKCF1KXJldHVybjsKICAgIGNvbnN0IG9sZD1wcm9tcHQo',
'J9ij2K/YrtmEIFBJTiDYp9mE2K3Yp9mE2Yog2YTYqti62YrZitix2YcnKTtpZihvbGQ9PT1udWxs',
'KXJldHVybjsKICAgIGNvbnN0IG5leHQ9cHJvbXB0KCfYo9iv2K7ZhCBQSU4g2KfZhNis2K/Zitiv',
'ICg2INil2YTZiSAxMiDYsdmC2YXZi9inKScpO2lmKG5leHQ9PT1udWxsKXJldHVybjsKICAgIFdQ',
'QXBpLmNhbGwoJ2NoYW5nZU93blBpbicsW29sZCxuZXh0XSkudGhlbigoKT0+e2FsZXJ0KCfYqtmF',
'INiq2LrZitmK2LEgUElOLiDYs9is2ZHZhCDYp9mE2K/YrtmI2YQg2YXYsdipINij2K7YsdmJLicp',
'O1dQQXBpLmNsZWFyQXV0aCgpO2xvY2F0aW9uLnJlbG9hZCgpfSkuY2F0Y2goZT0+YWxlcnQoZS5t',
'ZXNzYWdlKSk7CiAgfQp9Owp3aW5kb3cuQkJVPUI7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIo',
'J3N1Ym1pdCcsYXN5bmMgZT0+ewogIGlmKGUudGFyZ2V0LmlkIT09J3dwVXNlckZvcm0nKXJldHVy',
'bjtlLnByZXZlbnREZWZhdWx0KCk7CiAgY29uc3QgZm9ybT1lLnRhcmdldCx2PU9iamVjdC5mcm9t',
'RW50cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpLG1zZz0kKCcjd3BVc2VyRXJyJyk7CiAgbXNnLnRl',
'eHRDb250ZW50PSfYrNin2LHZiiDYp9mE2K3Zgdi44oCmJzsKICB0cnl7YXdhaXQgV1BBcGkuY2Fs',
'bCgnc2F2ZVVzZXInLFt7dWlkOnYudWlkLnRyaW0oKSxuYW1lOnYubmFtZS50cmltKCkscm9sZTp2',
'LnJvbGUscmVjdk5hbWU6di5yZWN2TmFtZS50cmltKCkscGluOnYucGlufV0pO21zZy50ZXh0Q29u',
'dGVudD0n2KrZhSDYrdmB2Lgg2KfZhNmF2LPYqtiu2K/ZhSc7Zm9ybS5yZXNldCgpO3JlZnJlc2hV',
'c2VycygpfQogIGNhdGNoKHgpe21zZy50ZXh0Q29udGVudD14Py5tZXNzYWdlfHwn2KrYudiw2LEg',
'2K3Zgdi4INin2YTZhdiz2KrYrtiv2YUnfQp9KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcign',
'Y2xpY2snLGFzeW5jIGU9PnsKICBjb25zdCBhPWUudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLXdwLWFj',
'dGl2ZV0nKTtpZihhKXthLmRpc2FibGVkPXRydWU7dHJ5e2F3YWl0IFdQQXBpLmNhbGwoJ3NldFVz',
'ZXJBY3RpdmUnLFthLmRhdGFzZXQud3BBY3RpdmUsYS5kYXRhc2V0LmFjdGl2ZT09PScxJ10pO3Jl',
'ZnJlc2hVc2VycygpfWNhdGNoKHgpe2FsZXJ0KHgubWVzc2FnZSk7YS5kaXNhYmxlZD1mYWxzZX1y',
'ZXR1cm59CiAgY29uc3Qgcj1lLnRhcmdldC5jbG9zZXN0KCdbZGF0YS13cC1yZXNldF0nKTtpZihy',
'KXtjb25zdCBwaW49cHJvbXB0KCdQSU4g2KfZhNis2K/ZitivICg2INil2YTZiSAxMiDYsdmC2YXZ',
'i9inKScpO2lmKHBpbj09PW51bGwpcmV0dXJuO3RyeXthd2FpdCBXUEFwaS5jYWxsKCdyZXNldFVz',
'ZXJQaW4nLFtyLmRhdGFzZXQud3BSZXNldCxwaW5dKTthbGVydCgn2KrZhSDYqti62YrZitixIFBJ',
'TiDZiNil2KjYt9in2YQg2KfZhNis2YTYs9in2Kog2KfZhNmC2K/ZitmF2KknKTtyZWZyZXNoVXNl',
'cnMoKX1jYXRjaCh4KXthbGVydCh4Lm1lc3NhZ2UpfXJldHVybn0KfSk7CmRvY3VtZW50LmFkZEV2',
'ZW50TGlzdGVuZXIoJ0RPTUNvbnRlbnRMb2FkZWQnLCgpPT5zdGFydChmYWxzZSkse29uY2U6dHJ1',
'ZX0pOwppZihkb2N1bWVudC5yZWFkeVN0YXRlIT09J2xvYWRpbmcnKXN0YXJ0KGZhbHNlKTsKfSko',
'KTsKCjwvc2NyaXB0Pgo8L2JvZHk+CjwvaHRtbD4K'
];
