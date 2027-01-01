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
    .setTitle('Warehouse Pro')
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
  // Apps Script's byte-array HMAC overload accepts (valueBytes, keyBytes) only;
  // the Charset overload is for string inputs. Convert the PIN to signed UTF-8 bytes.
  var key = utf8Bytes_(String(pin)).map(function (b) { return b > 127 ? b - 256 : b; });
  var salt = hexBytes_(saltHex); salt.push(0, 0, 0, 1);
  var u = Utilities.computeHmacSha256Signature(salt, key), t = u.slice();
  for (var i = 1; i < iterations; i++) {
    u = Utilities.computeHmacSha256Signature(u, key);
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
  if (safeEqual_(hashV2_(pin, u.salt, 3000), u.h)) return true;
  var h = legacySha_(u.salt + ':' + pin);
  for (var i = 0; i < 3000; i++) h = legacySha_(h + u.salt + pin);
  return safeEqual_(h, u.h);
}
function failKey_(uid) { return 'BB_F_' + uid; }
function lockedOut_(uid) {
  var v = CacheService.getScriptCache().get(failKey_(uid));
  return (+v || 0) >= LOCK_MAX_;
}
function noteFail_(uid) {
  var c = CacheService.getScriptCache(), k = failKey_(uid), n = (+c.get(k) || 0) + 1;
  c.put(k, String(n), LOCK_SECS_);
  return n;
}
// يتحقق من رقم سري لمستخدم مع قفل المحاولات (يُستخدم في الدخول وفي اعتماد الكهرباء بالرقم السري)
function sameCred_(a, b) {
  return !!a && !!b && a.uid === b.uid &&
    (a.authVersion || 1) === (b.authVersion || 1) &&
    a.scheme === b.scheme && a.salt === b.salt && a.h === b.h &&
    Number(a.iter || 0) === Number(b.iter || 0);
}
// لا نمسك قفل المستند أثناء PBKDF2؛ القفل القصير يحمي عداد المحاولات وقراءة/تحديث الحساب فقط.
function checkCred_(uid, pin) {
  uid = String(uid || '').trim().toLowerCase();
  pin = normPin_(pin);
  var snap = locked_(function () {
    if (lockedOut_(uid)) throw new Error('اسم المستخدم أو الرقم السري غلط');
    return /^[a-z0-9._-]{3,30}$/.test(uid) ? getUser_(uid) : null;
  });
  var pinShape = /^[0-9]{4,12}$/.test(pin);
  var ok = !!snap && snap.active !== false && pinShape && verifyPin_(snap, pin);
  var upgraded = ok && snap.scheme !== 'pbkdf2-sha256' ? newCred_(pin) : null;
  return locked_(function () {
    if (lockedOut_(uid)) throw new Error('اسم المستخدم أو الرقم السري غلط');
    if (!ok) { var failures = noteFail_(uid); if (failures === LOCK_MAX_ && /^[a-z0-9._-]{3,30}$/.test(uid)) audit_(null, 'authFailure', uid, 'temporary-lockout', '', { attempts: failures, windowSeconds: LOCK_SECS_ }, ''); throw new Error('اسم المستخدم أو الرقم السري غلط'); }
    var current = getUser_(snap.uid);
    if (!current || current.active === false || !sameCred_(current, snap)) {
      noteFail_(uid);
      throw new Error('اسم المستخدم أو الرقم السري غلط');
    }
    CacheService.getScriptCache().remove(failKey_(uid));
    if (upgraded) {
      current.scheme = upgraded.scheme; current.salt = upgraded.salt;
      current.iter = upgraded.iter; current.h = upgraded.h;
      putUser_(current);
    }
    return current;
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
function createFirstAdmin_(name, uid, pin) {
  uid = String(uid || '').toLowerCase(); pin = normPin_(pin);
  if (!/^[a-z0-9._-]{3,30}$/.test(uid)) throw new Error('اسم المستخدم: حروف إنجليزية وأرقام فقط (3 إلى 30)');
  checkNewPin_(pin); need_(name, 'الاسم', 60);
  var c = newCred_(pin);
  return locked_(function () { return createFirstAdminCore_(name, uid, pin, c); });
}
function createFirstAdminCore_(name, uid, pin, c) {
  var p = props_();
  if (p.getProperty('BB_ADMIN_SETUP') || uidList_().length) throw new Error('تم إنشاء المدير الأول من قبل. التأسيس مقفول.');
  if (!c || c.scheme !== 'pbkdf2-sha256') throw new Error('بيانات اعتماد غير صالحة');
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
function resetAdminCore_(uid, pin) {
  uid = String(uid || '').toLowerCase(); pin = normPin_(pin); checkNewPin_(pin);
  var snapshot = locked_(function () {
    var u = getUser_(uid);
    if (!u || u.role !== 'admin') throw new Error('مفيش مدير بالاسم ده');
    return u;
  });
  var c = newCred_(pin);
  return locked_(function () { return resetAdminCore2_(uid, pin, c, snapshot); });
}
function resetAdminCore2_(uid, pin, c, snapshot) {
  var u = getUser_(uid);
  if (!u || u.role !== 'admin' || !sameCred_(u, snapshot)) throw new Error('بيانات المدير اتغيرت. أعد المحاولة');
  checkNewPin_(pin);
  if (!c || c.scheme !== 'pbkdf2-sha256') throw new Error('بيانات اعتماد غير صالحة');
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
  var prepared = null;
  if (!getUser_(uid)) {
    var pin = normPin_(d.pin); checkNewPin_(pin);
    prepared = newCred_(pin);
  }
  return locked_(function () {
    var u = getUser_(uid), before = u ? pubUser_(u) : '';
    if (!u) {
      if (!prepared) throw new Error('بيانات المستخدم اتغيرت. أعد المحاولة');
      u = { uid: uid, scheme: prepared.scheme, salt: prepared.salt, iter: prepared.iter, h: prepared.h, created: now_(), createdBy: ctx.uid };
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
  uid = String(uid || '').toLowerCase();
  var pin = normPin_(newPin); checkNewPin_(pin);
  var snapshot = locked_(function () {
    var u = getUser_(uid);
    if (!u) throw new Error('المستخدم مش موجود');
    return u;
  });
  var c = newCred_(pin);
  return locked_(function () {
    var u = getUser_(uid);
    if (!u || !sameCred_(u, snapshot)) throw new Error('بيانات المستخدم اتغيرت. أعد المحاولة');
    u.scheme = c.scheme; u.salt = c.salt; u.iter = c.iter; u.h = c.h;
    u.authVersion = (u.authVersion || 1) + 1; putUser_(u);
    CacheService.getScriptCache().remove(failKey_(u.uid));
    audit_(ctx, 'resetUserPin', u.uid, 'reset-pin', '', '', '');
    return true;
  });
}
function changeOwnPin_(ctx, oldPin, newPin) {
  var snapshot = checkCred_(ctx.uid, oldPin);
  var pin = normPin_(newPin); checkNewPin_(pin);
  var c = newCred_(pin);
  return locked_(function () {
    var f = getUser_(ctx.uid);
    if (!f || f.active === false || !sameCred_(f, snapshot)) throw new Error('بيانات الحساب اتغيرت. سجّل الدخول من جديد');
    f.scheme = c.scheme; f.salt = c.salt; f.iter = c.iter; f.h = c.h;
    f.authVersion = (f.authVersion || 1) + 1; putUser_(f);
    audit_(ctx, 'changeOwnPin', snapshot.uid, 'change-pin', '', '', '');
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
var TX_TYPES_ = ['Issue', 'Receipt', 'Shipment Receipt', 'Transfer Out', 'Transfer In', 'Return to Stock', 'Damaged Return', 'Return for Inspection', 'Release from Inspection', 'Return for Repair', 'Return from Repair', 'Damaged Disposal', 'Stock Adjustment (+)', 'Stock Adjustment (-)'];
var NEED_REF_ = { 'Issue': 1, 'Transfer Out': 1, 'Transfer In': 1 };
var NEED_SIGN_ = { 'Issue': 1, 'Transfer Out': 1 };
function validateTx_(t, items) {
  if (!t || typeof t !== 'object') throw new Error('بيانات الحركة غير صالحة');
  if (!ID_RE_.test(str_(t.id))) throw new Error('رقم الحركة غير صالح');
  if (!(num_(t.qty) > 0) || num_(t.qty) > 1000000) throw new Error('الكمية لازم تكون أكبر من صفر');
  if (typeof t.type !== 'string' || TX_TYPES_.indexOf(t.type) < 0) throw new Error('نوع الحركة غير مسموح');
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
function validPhoto_(data) {
  data = String(data || '');
  if (data.length > 49000 || !PHOTO_RE.test(data)) return false;
  try {
    var b = Utilities.base64Decode(data.slice('data:image/jpeg;base64,'.length));
    return b.length >= 4 && b[0] === -1 && b[1] === -40 && b[2] === -1 && b[b.length - 2] === -1 && b[b.length - 1] === -39;
  } catch (e) { return false; }
}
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
  if (!ID_RE_.test(str_(id)) || !validPhoto_(data)) throw new Error('صورة غير صالحة');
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
    if (ids.indexOf(String(r[0])) >= 0 && (!allowed || allowed[String(r[0])]) && validPhoto_(String(r[1]))) out[r[0]] = r[1];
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
'fQovLyBLZWVwIEFwcHMgU2NyaXB0J3MgbmF0aXZlIGJyaWRnZSBiZWZvcmUgaW5zdGFsbGluZyB0aGUgUFdBIGNvbXBhdGliaWxpdHkgcHJveHkuCmNvbnN0',
'IG5hdGl2ZVNjcmlwdFJ1bj13aW5kb3cuZ29vZ2xlJiZ3aW5kb3cuZ29vZ2xlLnNjcmlwdCYmd2luZG93Lmdvb2dsZS5zY3JpcHQucnVuOwpmdW5jdGlvbiBu',
'YXRpdmVDYWxsKG5hbWUsYXJncyl7CiAgcmV0dXJuIG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVjdCk9PnsKICAgIGlmKCFuYXRpdmVTY3JpcHRSdW4pe3Jl',
'amVjdChuZXcgRXJyb3IoJ9in2KrYtdin2YQgR29vZ2xlIEFwcHMgU2NyaXB0INi62YrYsSDZhdiq2KfYrScpKTtyZXR1cm59CiAgICBjb25zdCBydW5uZXI9',
'bmF0aXZlU2NyaXB0UnVuLndpdGhTdWNjZXNzSGFuZGxlcihyZXNvbHZlKS53aXRoRmFpbHVyZUhhbmRsZXIoZXJyPT5yZWplY3QobmV3IEVycm9yKGVyciYm',
'ZXJyLm1lc3NhZ2V8fFN0cmluZyhlcnIpKSkpOwogICAgcnVubmVyW25hbWVdLmFwcGx5KHJ1bm5lcixhcmdzfHxbXSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rp',
'b24gcG9zdChwYXlsb2FkKXsKICAvLyBXaGVuIHRoZSBhcHAgaXMgb3BlbmVkIGZyb20gaXRzIEFwcHMgU2NyaXB0IFdlYiBBcHAgVVJMLCB1c2UgdGhlIG5h',
'dGl2ZQogIC8vIGdvb2dsZS5zY3JpcHQucnVuIGJyaWRnZS4gVGhpcyBhdm9pZHMgY3Jvc3Mtb3JpZ2luIGZldGNoL3JlZGlyZWN0IGZhaWx1cmVzLgogIGlm',
'KG5hdGl2ZVNjcmlwdFJ1bil7CiAgICBjb25zdCBmbj1TdHJpbmcocGF5bG9hZC5mbnx8JycpOwogICAgaWYoZm49PT0nYm9vdHN0cmFwJylyZXR1cm4gbmF0',
'aXZlQ2FsbCgnYm9vdHN0cmFwJyxbXSk7CiAgICBpZihmbj09PSdsb2dpbicpcmV0dXJuIG5hdGl2ZUNhbGwoJ2xvZ2luJyxwYXlsb2FkLmFyZ3N8fFtdKTsK',
'ICAgIHJldHVybiBuYXRpdmVDYWxsKCdhcGknLFtwYXlsb2FkLnRva2VuLGZuLHBheWxvYWQuYXJnc3x8W11dKTsKICB9CiAgY29uc3QgZW5kcG9pbnQ9dXJs',
'KCk7aWYoIWVuZHBvaW50KXRocm93IG5ldyBFcnJvcign2KPYr9iu2YQg2LHYp9io2LcgR29vZ2xlIEFwcHMgU2NyaXB0IFdlYiBBcHAg2KPZiNmE2KfZiycp',
'OwogIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGZldGNoKGVuZHBvaW50LHttZXRob2Q6J1BPU1QnLGhlYWRlcnM6eydDb250ZW50LVR5cGUnOid0ZXh0L3BsYWlu',
'O2NoYXJzZXQ9dXRmLTgnfSxib2R5OkpTT04uc3RyaW5naWZ5KHBheWxvYWQpLHJlZGlyZWN0Oidmb2xsb3cnfSk7CiAgbGV0IHJlc3VsdDt0cnl7cmVzdWx0',
'PWF3YWl0IHJlc3BvbnNlLmpzb24oKX1jYXRjaChlKXt0aHJvdyBuZXcgRXJyb3IoJ9ix2K8g2LrZitixINi12KfZhNitINmF2YYgR29vZ2xlIEFwcHMgU2Ny',
'aXB0LiDYsdin2KzYuSDYsdin2KjYtyDYp9mE2YbYtNixJyl9OwogIGlmKCFyZXN1bHR8fHJlc3VsdC5vayE9PXRydWUpdGhyb3cgbmV3IEVycm9yKHJlc3Vs',
'dCYmcmVzdWx0LmVycm9yP3Jlc3VsdC5lcnJvcjon2KrYudiw2LEg2KrZhtmB2YrYsCDYp9mE2LfZhNioJyk7CiAgcmV0dXJuIHJlc3VsdC5kYXRhOwp9CmFz',
'eW5jIGZ1bmN0aW9uIGNhbGwoZm4sYXJncyl7CiAgY29uc3QgdD10b2tlbigpO2lmKCF0KXRocm93IG5ldyBFcnJvcignQVVUSDog2LPYrNmR2YQg2KfZhNiv',
'2K7ZiNmEINij2YjZhNin2YsnKTsKICB0cnl7cmV0dXJuIGF3YWl0IHBvc3Qoe2ZuOlN0cmluZyhmbiksdG9rZW46dCxhcmdzOkFycmF5LmlzQXJyYXkoYXJn',
'cyk/YXJnczpbXX0pfQogIGNhdGNoKGUpe2lmKC9eQVVUSDovLnRlc3QoU3RyaW5nKGUmJmUubWVzc2FnZXx8ZSkpKXtjbGVhckF1dGgoKTtzZXRUaW1lb3V0',
'KCgpPT5sb2NhdGlvbi5yZWxvYWQoKSwzMDApfXRocm93IGV9Cn0KYXN5bmMgZnVuY3Rpb24gbG9naW4odWlkLHBpbixyZW1lbWJlcil7Y29uc3QgZGF0YT1h',
'd2FpdCBwb3N0KHtmbjonbG9naW4nLGFyZ3M6W3VpZCxwaW5dfSk7c3RvcmVBdXRoKGRhdGEsISFyZW1lbWJlcik7cmV0dXJuIGRhdGF9CmFzeW5jIGZ1bmN0',
'aW9uIGJvb3RzdHJhcCgpe3JldHVybiBwb3N0KHtmbjonYm9vdHN0cmFwJ30pfQpsZXQgcmVzb2x2ZUF1dGg7Y29uc3QgYXV0aFJlYWR5PW5ldyBQcm9taXNl',
'KHJlc29sdmU9PntyZXNvbHZlQXV0aD1yZXNvbHZlfSk7CndpbmRvdy5XUEFwaT17dXJsLGNvbmZpZ3VyZSh2YWx1ZSl7bG9jYWxTdG9yYWdlLnNldEl0ZW0o',
'VVJMX0tFWSxTdHJpbmcodmFsdWV8fCcnKS50cmltKCkpfSxhdXRoZW50aWNhdGVkKCl7cmV0dXJuICEhdG9rZW4oKX0sdG9rZW4sdXNlcixjbGVhckF1dGgs',
'bG9naW4sYm9vdHN0cmFwLGNhbGwscmVzb2x2ZSgpe3Jlc29sdmVBdXRoKHRydWUpfX07CndpbmRvdy5XUEF1dGhSZWFkeT1hdXRoUmVhZHk7CmZ1bmN0aW9u',
'IG1ha2VSdW4ob2ssbm8pe3JldHVybiBuZXcgUHJveHkoe30se2dldDoodGFyZ2V0LGZuKT0+e2lmKGZuPT09J3dpdGhTdWNjZXNzSGFuZGxlcicpcmV0dXJu',
'IGg9Pm1ha2VSdW4oaCxubyk7aWYoZm49PT0nd2l0aEZhaWx1cmVIYW5kbGVyJylyZXR1cm4gaD0+bWFrZVJ1bihvayxoKTtyZXR1cm4oLi4uYXJncyk9Pnt3',
'aW5kb3cuV1BBcGkuY2FsbChTdHJpbmcoZm4pLGFyZ3MpLnRoZW4ob2t8fCgoKT0+e30pLG5vfHwoKCk9Pnt9KSl9fX0pfQp3aW5kb3cuZ29vZ2xlPXdpbmRv',
'dy5nb29nbGV8fHt9O3dpbmRvdy5nb29nbGUuc2NyaXB0PXdpbmRvdy5nb29nbGUuc2NyaXB0fHx7fTt3aW5kb3cuZ29vZ2xlLnNjcmlwdC5ydW49bWFrZVJ1',
'bigpOwp3aW5kb3cuYWRkRXZlbnRMaXN0ZW5lcignRE9NQ29udGVudExvYWRlZCcsKCk9PnsKICBjb25zdCBzdGFuZGFsb25lPW1hdGNoTWVkaWEoJyhkaXNw',
'bGF5LW1vZGU6IHN0YW5kYWxvbmUpJykubWF0Y2hlc3x8bmF2aWdhdG9yLnN0YW5kYWxvbmU7CiAgbGV0IGV2PW51bGwsYmFyPW51bGwsc2tpcD1mYWxzZTt0',
'cnl7c2tpcD1EYXRlLm5vdygpLSgrbG9jYWxTdG9yYWdlLmdldEl0ZW0oJ3dwLW5vaW5zdCcpfHwwKTw3Kjg2NGU1fWNhdGNoKGUpe30KICBjb25zdCBzaG93',
'PShodG1sLGFjdGlvbik9PntpZihiYXIpYmFyLnJlbW92ZSgpO2Jhcj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdkaXYnKTtiYXIuc3R5bGUuY3NzVGV4dD0n',
'cG9zaXRpb246Zml4ZWQ7Ym90dG9tOjE0cHg7bGVmdDo1MCU7dHJhbnNmb3JtOnRyYW5zbGF0ZVgoLTUwJSk7ei1pbmRleDo5OTk5MDtiYWNrZ3JvdW5kOiMw',
'ZjZiNWM7Y29sb3I6I2ZmZjtwYWRkaW5nOjEwcHggMTRweDtib3JkZXItcmFkaXVzOjE0cHg7Zm9udDo2MDAgMTRweCBzeXN0ZW0tdWksc2Fucy1zZXJpZjtk',
'aXNwbGF5OmZsZXg7Z2FwOjEwcHg7YWxpZ24taXRlbXM6Y2VudGVyO2JveC1zaGFkb3c6MCA2cHggMjRweCAjMDAwNjttYXgtd2lkdGg6OTJ2dztkaXJlY3Rp',
'b246cnRsJztiYXIuaW5uZXJIVE1MPWh0bWwrJzxidXR0b24gc3R5bGU9ImFsbDp1bnNldDtjdXJzb3I6cG9pbnRlcjtvcGFjaXR5Oi44O3BhZGRpbmc6MCA2',
'cHgiPuKclTwvYnV0dG9uPic7YmFyLmxhc3RDaGlsZC5vbmNsaWNrPSgpPT57YmFyLnJlbW92ZSgpO3RyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbSgnd3Atbm9p',
'bnN0JyxTdHJpbmcoRGF0ZS5ub3coKSkpfWNhdGNoKGUpe319O2lmKGFjdGlvbiliYXIuZmlyc3RDaGlsZC5vbmNsaWNrPWFjdGlvbjtkb2N1bWVudC5ib2R5',
'LmFwcGVuZENoaWxkKGJhcil9OwogIHdpbmRvdy5hZGRFdmVudExpc3RlbmVyKCdiZWZvcmVpbnN0YWxscHJvbXB0JyxlPT57ZS5wcmV2ZW50RGVmYXVsdCgp',
'O2V2PWU7aWYoc3RhbmRhbG9uZXx8c2tpcClyZXR1cm47c2hvdygnPGJ1dHRvbiBzdHlsZT0iYWxsOnVuc2V0O2N1cnNvcjpwb2ludGVyIj7wn5OyINiq2KvY',
'qNmK2Kog2KfZhNiq2LfYqNmK2YIg2LnZhNmJINis2YfYp9iy2YM8L2J1dHRvbj4nLGFzeW5jKCk9PntiYXIucmVtb3ZlKCk7ZXYucHJvbXB0KCk7YXdhaXQg',
'ZXYudXNlckNob2ljZS5jYXRjaCgoKT0+e30pO2V2PW51bGx9KX0pOwogIHdpbmRvdy5hZGRFdmVudExpc3RlbmVyKCdhcHBpbnN0YWxsZWQnLCgpPT5iYXIm',
'JmJhci5yZW1vdmUoKSk7CiAgaWYoIXN0YW5kYWxvbmUmJiFza2lwJiYvaXBob25lfGlwYWR8aXBvZC9pLnRlc3QobmF2aWdhdG9yLnVzZXJBZ2VudCkmJiEv',
'Y3Jpb3N8Znhpb3MvaS50ZXN0KG5hdmlnYXRvci51c2VyQWdlbnQpKXNob3coJzxzcGFuPtmE2YTYqtir2KjZitiqINi52YTZiSDYp9mE2KPZitmB2YjZhjog',
'2LLYsSDYp9mE2YXYtNin2LHZg9ipINir2YUgwqvYpdi22KfZgdipINil2YTZiSDYp9mE2LTYp9i02Kkg2KfZhNix2KbZitiz2YrYqcK7PC9zcGFuPicpOwp9',
'KTsKaWYoJ3NlcnZpY2VXb3JrZXInIGluIG5hdmlnYXRvciYmKGxvY2F0aW9uLnByb3RvY29sPT09J2h0dHBzOid8fGxvY2F0aW9uLmhvc3RuYW1lPT09J2xv',
'Y2FsaG9zdCcpJiZsb2NhdGlvbi5ob3N0bmFtZSE9PSdzY3JpcHQuZ29vZ2xlLmNvbScmJmxvY2F0aW9uLmhvc3RuYW1lIT09J3NjcmlwdC5nb29nbGV1c2Vy',
'Y29udGVudC5jb20nKXdpbmRvdy5hZGRFdmVudExpc3RlbmVyKCdsb2FkJywoKT0+bmF2aWdhdG9yLnNlcnZpY2VXb3JrZXIucmVnaXN0ZXIoJ3N3LmpzJyx7',
'c2NvcGU6Jy4vJ30pKTsKfSkoKTsKPC9zY3JpcHQ+Cgo8c2NyaXB0PmlmKHdpbmRvdy5CQl9GT1JDRV9MT0dJTj09PXVuZGVmaW5lZCl3aW5kb3cuQkJfRk9S',
'Q0VfTE9HSU49dHJ1ZTwvc2NyaXB0PjwvaGVhZD4KPGJvZHk+CjxkaXYgY2xhc3M9ImFwcCI+PG5hdiBpZD0ibmF2Ij48L25hdj48bWFpbj48ZGl2IGlkPSJ2',
'aWV3Ij48L2Rpdj48L21haW4+PC9kaXY+CjxkaWFsb2cgaWQ9ImRsZyI+PC9kaWFsb2c+PGRpdiBpZD0idG9hc3QiIHJvbGU9InN0YXR1cyIgaGlkZGVuPjwv',
'ZGl2Pgo8c2NyaXB0IHNyYz0iaHR0cHM6Ly9jZG4uanNkZWxpdnIubmV0L25wbS9qc3FyQDEuNC4wL2Rpc3QvanNRUi5qcyI+PC9zY3JpcHQ+CjxzY3JpcHQg',
'c3JjPSJodHRwczovL2NkbmpzLmNsb3VkZmxhcmUuY29tL2FqYXgvbGlicy9xcmNvZGUtZ2VuZXJhdG9yLzEuNC40L3FyY29kZS5taW4uanMiPjwvc2NyaXB0',
'Pgo8c2NyaXB0IHR5cGU9ImFwcGxpY2F0aW9uL2pzb24iIGlkPSJiYXNlIj57Iml0ZW1zIjpbXSwiaGlzdCI6W10sInR4IjpbXSwicGVvcGxlIjpbXX08L3Nj',
'cmlwdD4KPHNjcmlwdD4KKCgpPT57CmNvbnN0IEQ9eyLYrtmE2YHZitipINin2YTYtNmF2LMiOiAiU3VuIGJhY2tncm91bmQiLCAi2LXYsdmBIjogIklzc3Vl',
'IiwgItin2LPYqtmE2KfZhSDYqNi22KfYudipIjogIkdvb2RzIHJlY2VpcHQiLCAi2KfYs9iq2YTYp9mFINi02K3ZhtipIjogIlNoaXBtZW50IHJlY2VpcHQi',
'LCAi2KrYrdmI2YrZhCDYqNmK2YYg2KfZhNmF2K7YstmG2YrZhiI6ICJUcmFuc2ZlciBiZXR3ZWVuIHdhcmVob3VzZXMiLCAi2KrYrdmI2YrZhCDYtdin2K/Y',
'sSI6ICJUcmFuc2ZlciBvdXQiLCAi2KrYrdmI2YrZhCDZiNin2LHYryI6ICJUcmFuc2ZlciBpbiIsICLYpdix2KzYp9i5INiz2YTZitmFINmE2YTZhdiu2LLZ',
'hiI6ICJSZXR1cm4gdG8gc3RvY2siLCAi2KXYsdis2KfYuSDYqtin2YTZgSI6ICJEYW1hZ2VkIHJldHVybiIsICLYpdix2KzYp9i5INmE2YTZgdit2LUiOiAi',
'UmV0dXJuIGZvciBpbnNwZWN0aW9uIiwgItiu2LHZiNisINmF2YYg2KfZhNmB2K3YtSI6ICJSZWxlYXNlIGZyb20gaW5zcGVjdGlvbiIsICLYpdix2KzYp9i5',
'INmE2YTYpdi12YTYp9itIjogIlJldHVybiBmb3IgcmVwYWlyIiwgIti52YjYr9ipINmF2YYg2KfZhNil2LXZhNin2K0iOiAiUmV0dXJuIGZyb20gcmVwYWly',
'IiwgItil2LnYr9in2YUgLyDYqtiv2YjZitixINiq2KfZhNmBIjogIkRhbWFnZWQgZGlzcG9zYWwiLCAi2KrYs9mI2YrYqSDYrNix2K8g2KjYp9mE2LLZitin',
'2K/YqSI6ICJTdG9jayBhZGp1c3RtZW50ICgrKSIsICLYqtiz2YjZitipINis2LHYryDYqNin2YTYudis2LIiOiAiU3RvY2sgYWRqdXN0bWVudCAoLSkiLCAi',
'2KjYp9mE2LPYp9mE2KgiOiAiTmVnYXRpdmUiLCAi2LHYtdmK2K8g2LXZgdixIjogIk91dCBvZiBzdG9jayIsICLZhdmG2K7Zgdi2IjogIkxvdyIsICLZhdiq',
'2YjZgdixIjogIkluIHN0b2NrIiwgItix2YLZhSDYtdmG2YEg2LrZitixINmF2LnYsdmI2YEiOiAiVW5rbm93biBpdGVtIElEIiwgItin2YTZhdiu2LLZhiDZ',
'htin2YLYtSI6ICJXYXJlaG91c2UgbWlzc2luZyIsICLYsdmC2YUg2KfZhNil2LDZhiDZhtin2YLYtSI6ICJSZWYgTm8uIG1pc3NpbmciLCAi2KfZhNmF2LPY',
'qtmE2YUg2YbYp9mC2LUiOiAiUmVjZWl2ZXIgbWlzc2luZyIsICLYp9mE2YXZj9iz2YTZkNmR2YUg2YbYp9mC2LUiOiAiSXNzdWVyIG1pc3NpbmciLCAi2KrY',
'rdmI2YrZhCDYutmK2LEg2YXYqtmI2KfYstmGIjogIlVuYmFsYW5jZWQgdHJhbnNmZXIiLCAi2KjYp9mG2KrYuNin2LEg2KfZhNiq2YjZgtmK2LkiOiAiQXdh',
'aXRpbmcgc2lnbmF0dXJlIiwgItmF2LPYp9it2Kkg2KfZhNmF2KrYtdmB2K0g2YXZhdiq2YTYptip2Iwg2KfZhNiq2LrZitmK2LEg2YTZhSDZitmP2K3Zgdi4',
'IjogIkJyb3dzZXIgc3RvcmFnZSBpcyBmdWxsLCB0aGUgY2hhbmdlIHdhcyBub3Qgc2F2ZWQiLCAi2YTZhSDZitiq2YUg2KfZhNit2YHYuCDYo9mIINin2YTZ',
'gtix2KfYodipIjogIkNvdWxkIG5vdCBzYXZlIG9yIHJlYWQiLCAi2YLYp9i52K/YqSDYp9mE2KjZitin2YbYp9iqINin2YXYqtmE2KPYqiI6ICJEYXRhYmFz',
'ZSBpcyBmdWxsIiwgItin2YTYrdmB2Lgg2YTZhSDZitiq2YUuINiq2KPZg9ivINmF2YYg2KfZhNin2KrYtdin2YQg2YjZhdmGINi12YTYp9it2YrYqSDYp9mE',
'2KrYudiv2YrZhCI6ICJOb3Qgc2F2ZWQuIENoZWNrIHlvdXIgY29ubmVjdGlvbiBhbmQgZWRpdCBwZXJtaXNzaW9uIiwgItmE2KciOiAiTm8iLCAi2KrYudiw',
'2LEg2YLYsdin2KHYqSDYp9mE2KjZitin2YbYp9iqLiDYp9mE2KPYsdi12K/YqSDYp9mE2YXYudix2YjYttipINmC2K8g2YTYpyDYqtmD2YjZhiDZhdit2K/Y',
'q9ipIjogIkNvdWxkIG5vdCByZWFkIHRoZSBkYXRhLiBCYWxhbmNlcyBzaG93biBtYXkgYmUgb3V0IG9mIGRhdGUiLCAi2KrYrNin2YjYstiqIDEwMDAg2K3Y',
'sdmD2Kkg2YHZiiDYtNmH2LEiOiAiTW9yZSB0aGFuIDEwMDAgbW92ZW1lbnRzIGluIG1vbnRoIiwgItin2YTYo9ix2LXYr9ipINmC2K8g2KrZg9mI2YYg2YbY',
'p9mC2LXYqSI6ICJiYWxhbmNlcyBtYXkgYmUgaW5jb21wbGV0ZSIsICLZhNmFINmG2LXZhCDZhNmC2KfYudiv2Kkg2KfZhNio2YrYp9mG2KfYqiDYqNi52K8i',
'OiAiVGhlIGRhdGFiYXNlIGhhcyBub3QgcmVzcG9uZGVkIHlldCIsICLZhNmI2K3YqSDYp9mE2KrYrdmD2YUiOiAiRGFzaGJvYXJkIiwgItin2YTYo9i12YbY',
'p9mBIjogIkl0ZW1zIiwgItit2LHZg9ipINis2K/Zitiv2KkiOiAiTmV3IG1vdmVtZW50IiwgItmF2LPYrSDZiNis2LHYryI6ICJTY2FuICYgY291bnQiLCAi',
'2K3Yp9mE2Kkg2KfZhNmF2K7YstmI2YYiOiAiU3RvY2sgc3RhdHVzIiwgItin2YTYs9is2YQiOiAiSGlzdG9yeSIsICLYqtmC2LHZitixINin2YTYp9iz2KrZ',
'h9mE2KfZgyI6ICJDb25zdW1wdGlvbiByZXBvcnQiLCAi2LnZh9iv2Kkg2KfZhNij2K/ZiNin2KoiOiAiVG9vbCBjdXN0b2R5IiwgItmF2YTYtdmC2KfYqiI6',
'ICJMYWJlbHMiLCAi2KgiOiAiQiIsICLZhdiu2KfYstmGINio2YbYqNin2YYiOiAiQmVuYmFuIFN0b3JlcyIsICLZhdiq2LXZhCDYqNin2YTYtNmK2KoiOiAi',
'Q29ubmVjdGVkIHRvIHRoZSBzaGVldCIsICLZhdiq2LXZhNiMINin2YTYrdix2YPYp9iqINmF2K3ZgdmI2LjYqSI6ICJDb25uZWN0ZWQsIG1vdmVtZW50cyBz',
'YXZlZCIsICLZhtiz2K7YqSDYudmE2Ykg2YfYsNinINin2YTYrNmH2KfYsiI6ICJDb3B5IG9uIHRoaXMgZGV2aWNlIiwgItis2KfYsdmKINiq2K3ZhdmK2YQg',
'2KfZhNit2LHZg9in2KoiOiAiTG9hZGluZyBtb3ZlbWVudHMiLCAi2YTYpyDYqtmI2KzYryDYqNmK2KfZhtin2KoiOiAiTm8gZGF0YSIsICLYp9mE2YXYrtiy',
'2YbZitmGIjogIkJvdGggd2FyZWhvdXNlcyIsICLZhdiu2LLZhiI6ICJXYXJlaG91c2UiLCAi2YjYrdiv2KkiOiAidW5pdHMiLCAi2LXZhtmBINmB2YjZgiDY',
'p9mE2K3YryI6ICJpdGVtcyBhYm92ZSBtaW5pbXVtIiwgItiq2KfZhNmBINix2KfYrNi5IjogIkRhbWFnZWQgcmV0dXJuZWQiLCAi2LPZhNmK2YUg2LHYp9is',
'2LkiOiAiU2VydmljZWFibGUgcmV0dXJuZWQiLCAi2LnYr9ivINin2YTYo9i12YbYp9mBIjogIkl0ZW0gY291bnQiLCAi2YjYrdiv2KfYqiDZhdiq2KfYrdip',
'IjogIkF2YWlsYWJsZSB1bml0cyIsICLYp9mE2YXYtdix2YjZgSI6ICJJc3N1ZWQiLCAi2KrYp9mE2YEg2YXZiNis2YjYryI6ICJEYW1hZ2VkIG9uIGhhbmQi',
'LCAi2YXZhtiu2YHYtiDYo9mIINi12YHYsSI6ICJMb3cgb3IgemVybyIsICLYtdit2Kkg2KfZhNmF2K7YstmI2YY6INmG2LPYqNipINin2YTYo9i12YbYp9mB',
'INmB2YjZgiDYp9mE2K3YryDYp9mE2KPYr9mG2YkiOiAiU3RvY2sgaGVhbHRoOiBzaGFyZSBvZiBpdGVtcyBhYm92ZSBtaW5pbXVtIGxldmVsIiwgItin2LbY',
'uti3INi52YTZiSDZhdiu2LLZhiDZhNiq2LXZgdmK2Kkg2KfZhNmE2YjYrdipIjogIkNsaWNrIGEgd2FyZWhvdXNlIHRvIGZpbHRlciB0aGUgZGFzaGJvYXJk',
'IiwgItit2KfZhNipINin2YTYo9i12YbYp9mBIjogIkl0ZW0gc3RhdHVzIiwgItmB2YoiOiAiaW4iLCAi2KfZhNit2LHZg9ipINin2YTYtNmH2LHZitipIjog',
'Ik1vbnRobHkgbW92ZW1lbnQiLCAi2KPZg9ir2LEg2KfZhNij2LXZhtin2YEg2LXYsdmB2YvYpyI6ICJNb3N0IGlzc3VlZCBpdGVtcyIsICLYo9i12YbYp9mB',
'INmF2LPYqtmH2YTZg9ipINmI2LHYtdmK2K/Zh9inINmG2KfZgti1IjogIkNvbnN1bWVkIGl0ZW1zIHJ1bm5pbmcgbG93IiwgItmE2Kcg2KrZiNis2K8g2KPY',
'tdmG2KfZgSDZhtin2YLYtdipINmF2YYg2KfZhNmF2LPYqtmH2YTZg9ipIjogIk5vIGNvbnN1bWVkIGl0ZW1zIGFyZSBydW5uaW5nIGxvdyIsICLYrdix2YPY',
'p9iqINiq2K3Yqtin2Kwg2YXYsdin2KzYudipIjogIk1vdmVtZW50cyB0byByZXZpZXciLCAi2KXYsNmGIjogIlJlZiIsICLYp9mE2LPYp9io2YIiOiAiUHJl',
'dmlvdXMiLCAi2LXZgdit2KkiOiAiUGFnZSIsICLZhdmGIjogIm9mIiwgItmG2KrZitis2KkiOiAicmVzdWx0cyIsICLYp9mE2KrYp9mE2YoiOiAiTmV4dCIs',
'ICLYp9mE2YPZiNivIjogIkNvZGUiLCAi2KfZhNmI2LXZgSI6ICJEZXNjcmlwdGlvbiIsICLYp9mE2YjYrdiv2KkiOiAiVW5pdCIsICLYp9mE2KXYrNmF2KfZ',
'hNmKIjogIlRvdGFsIiwgItin2YTZhdmI2YLYuSI6ICJMb2NhdGlvbiIsICLYp9mE2K3Yp9mE2KkiOiAiU3RhdHVzIiwgItmE2Kcg2KrZiNis2K8g2KPYtdmG',
'2KfZgSDZhdi32KfYqNmC2KkiOiAiTm8gbWF0Y2hpbmcgaXRlbXMiLCAi2KjYrdirINio2KfZhNmD2YjYryDYo9mIINin2YTZiNi12YEg2KPZiCDYp9mE2YXZ',
'iNmC2LkiOiAiU2VhcmNoIGJ5IGNvZGUsIGRlc2NyaXB0aW9uIG9yIGxvY2F0aW9uIiwgItin2YTZg9mEIjogIkFsbCIsICLYtdmG2YEg2KzYr9mK2K8iOiAi',
'TmV3IGl0ZW0iLCAi2KrYtdiv2YrYsSDYp9mE2KPYsdi12K/YqSI6ICJFeHBvcnQgYmFsYW5jZXMiLCAi2KfZhNmF2K7YstmGIjogIldhcmVob3VzZSIsICLZ',
'hdiq2KfYrSI6ICJBdmFpbGFibGUiLCAi2YHYrdi1IjogIkluc3BlY3Rpb24iLCAi2KXYtdmE2KfYrSI6ICJSZXBhaXIiLCAi2KrYp9mE2YEiOiAiRGFtYWdl',
'ZCIsICLYqtiz2KzZitmEINit2LHZg9ipIjogIlJlY29yZCBtb3ZlbWVudCIsICLYqti52K/ZitmEINin2YTYtdmG2YEiOiAiRWRpdCBpdGVtIiwgItil2LrZ',
'hNin2YIiOiAiQ2xvc2UiLCAi2KLYrtixINin2YTYrdix2YPYp9iqIjogIlJlY2VudCBtb3ZlbWVudHMiLCAi2KfZhNiq2KfYsdmK2K4iOiAiRGF0ZSIsICLY',
'p9mE2K3YsdmD2KkiOiAiTW92ZW1lbnQiLCAi2KfZhNmD2YXZitipIjogIlF0eSIsICLYp9mE2LPZitix2YrYp9mEIjogIlNlcmlhbCBOby4iLCAi2YTYpyDY',
'qtmI2KzYryDYrdix2YPYp9iqINmE2YfYsNinINin2YTYtdmG2YEiOiAiTm8gbW92ZW1lbnRzIGZvciB0aGlzIGl0ZW0iLCAi2KrYudiv2YrZhCDYtdmG2YEi',
'OiAiRWRpdCBpdGVtIiwgItmD2YjYryDYp9mE2LXZhtmBIjogIkl0ZW0gY29kZSIsICLYp9mE2K3YryDYp9mE2KPYr9mG2YkgKNmB2KfYsdi6IjogIk1pbmlt',
'dW0gbGV2ZWwgKGVtcHR5IiwgItin2YTZhdmI2YLYuSDZgdmKIjogIkxvY2F0aW9uIGluIiwgItix2LXZitivIjogIkJhbGFuY2UiLCAi2K3Zgdi4IjogIlNh',
'dmUiLCAi2KXZhNi62KfYoSI6ICJDYW5jZWwiLCAi2KfYrtiq2LEiOiAiU2VsZWN0IiwgItin2YTZhdiq2KfYrSI6ICJBdmFpbGFibGUiLCAi2YTYpyDZitmI',
'2KzYryDYtdmG2YEg2KjZh9iw2Kcg2KfZhNix2YLZhSDYo9mIINin2YTZg9mI2K8iOiAiTm8gaXRlbSB3aXRoIHRoaXMgSUQgb3IgY29kZSIsICLYp9mD2KrY',
'qCDYsdmC2YUg2KfZhNi12YbZgSDYo9mIINin2YTZg9mI2K8g2KPZiCDYrNiy2KEg2YXZhiDYp9mE2YjYtdmBINmI2KfYrtiq2LEiOiAiVHlwZSB0aGUgaXRl',
'bSBJRCwgY29kZSBvciBwYXJ0IG9mIHRoZSBkZXNjcmlwdGlvbiBhbmQgcGljayBpdCIsICLYo9mG2YjYp9i5INij2K7YsdmJIjogIk90aGVyIHR5cGVzIiwg',
'Itin2YTYtdmG2YEiOiAiSXRlbSIsICLZhdmGINmF2K7YstmGIjogIkZyb20gd2FyZWhvdXNlIiwgItix2YLZhSDYpdiw2YYg2KfZhNi12LHZgSI6ICJJc3N1',
'ZSB2b3VjaGVyIE5vLiIsICLYp9mE2YXYs9iq2YTZhSI6ICJSZWNlaXZlZCBieSIsICLYp9mE2YXZj9iz2YTZkNmR2YUiOiAiSGFuZGVkIG92ZXIgYnkiLCAi',
'2K3Yp9mE2Kkg2KfZhNi12YbZgSI6ICJDb25kaXRpb24iLCAi2KfZhNix2YLZhSDYp9mE2KrYs9mE2LPZhNmKIjogIlNlcmlhbCBudW1iZXIiLCAi2KfZhNmF',
'2YjZgti5IC8g2KfZhNmI2KzZh9ipIjogIkxvY2F0aW9uIC8gZGVzdGluYXRpb24iLCAi2YXZhNin2K3YuNin2KoiOiAiTm90ZXMiLCAi2KrZiNmC2YrYuSDZ',
'gdix2YrZgiDYp9mE2YXYs9iq2YjYr9i5IjogIldhcmVob3VzZSB0ZWFtIHNpZ25lZCIsICLYqtmI2YLZiti5INin2YTZg9mH2LHYqNin2KEiOiAiRWxlY3Ry',
'aWNhbCB0ZWFtIHNpZ25lZCIsICLYqtiz2KzZitmEINin2YTYrdix2YPYqSI6ICJTYXZlIG1vdmVtZW50IiwgIti12YjZkdixINmF2YTYtdmCIjogIlBob3Rv',
'Z3JhcGggdGhlIiwgItin2YTYrtin2LUg2KjYp9mE2LXZhtmBIjogImxhYmVsIG9mIHRoZSBpdGVtIiwgIti12YjZkdixINmD2YjYryI6ICJTY2FuIiwgItmD',
'2KfZhdmK2LHYpyDZhdio2KfYtNix2KkiOiAiTGl2ZSBjYW1lcmEiLCAi2KPZiCDYp9mD2KrYqCDYp9mE2LHZgtmFIC8g2KfZhNmD2YjYr9iMINij2Ygg2KfY',
's9iq2K7Yr9mFINmC2KfYsdimINin2YTYqNin2LHZg9mI2K8iOiAiT3IgdHlwZSB0aGUgSUQgLyBjb2RlLCBvciB1c2UgYSBiYXJjb2RlIHJlYWRlciIsICLY',
'qNit2KsiOiAiU2VhcmNoIiwgIti62YrYsSDZhdiz2KzZhCI6ICJOb3QgcmVjb3JkZWQiLCAi2LHYtdmK2K8g2KfZhNmG2LjYp9mFINmB2YoiOiAiU3lzdGVt',
'IGJhbGFuY2UgaW4iLCAi2KfZhNi52K/YryDYp9mE2YHYudmE2YoiOiAiQWN0dWFsIGNvdW50IiwgItin2YTZgtin2KbZhSDYqNin2YTYrNix2K8iOiAiQ291',
'bnRlZCBieSIsICLYp9i52KrZhdin2K8g2KfZhNis2LHYryI6ICJDb25maXJtIGNvdW50IiwgIti12LHZgSDYo9mIINin2LPYqtmE2KfZhSDZh9iw2Kcg2KfZ',
'hNi12YbZgSI6ICJJc3N1ZSBvciByZWNlaXZlIHRoaXMgaXRlbSIsICLYqtmB2KfYtdmK2YTZhyI6ICJEZXRhaWxzIiwgItin2YTYtdmG2YEg2KfZhNmF2YXY',
's9mI2K0iOiAiU2Nhbm5lZCBpdGVtIiwgItin2YXYs9itINmD2YjYryDYp9mE2LXZhtmBINmE2YrYuNmH2LEg2LHYtdmK2K/ZhyDZiNmF2YjZgti52YfYjCDY',
'q9mFINiz2KzZkdmEINin2YTYudiv2K8g2KfZhNmB2LnZhNmKIjogIlNjYW4gYW4gaXRlbSBjb2RlIHRvIHNlZSBpdHMgYmFsYW5jZSBhbmQgbG9jYXRpb24s',
'IHRoZW4gZW50ZXIgdGhlIGFjdHVhbCBjb3VudCIsICLYrNmE2LPYqSDYp9mE2KzYsdivIjogIkNvdW50IHNlc3Npb24iLCAi2KjYr9ihINis2YTYs9ipINis',
'2K/Zitiv2KkiOiAiU3RhcnQgbmV3IHNlc3Npb24iLCAi2KfZhNmG2LjYp9mFIjogIlN5c3RlbSIsICLYp9mE2YHYudmE2YoiOiAiQWN0dWFsIiwgItin2YTZ',
'gdix2YIiOiAiRGlmZmVyZW5jZSIsICLZhNmFINmK2KrZhSDYrNix2K8g2KPZiiDYtdmG2YEg2KjYudivIjogIk5vIGl0ZW1zIGNvdW50ZWQgeWV0IiwgItmE',
'2Kcg2YrZiNis2K8g2LXZhtmBINio2KfZhNmD2YjYryI6ICJObyBpdGVtIHdpdGggY29kZSIsICLYp9mE2YPYp9mF2YrYsdinINin2YTZhdio2KfYtNix2Kkg',
'2LrZitixINmF2KrYp9it2Kkg2YfZhtinLiDYp9iz2KrYrtiv2YUg2LLYsSDCq9i12YjZkdixINmD2YjYryI6ICJMaXZlIGNhbWVyYSBpcyBub3QgYXZhaWxh',
'YmxlIGhlcmUuIFVzZSB0aGUgYnV0dG9uIFwiU2NhbiIsICLCuyI6ICJcIiIsICLZhNmFINij2KrYudix2YEg2LnZhNmJINin2YTZg9mI2K8uINmC2LHZkdio',
'INin2YTZg9in2YXZitix2Kcg2YjYtdmI2ZHYsSDZgdmKINil2LbYp9ih2Kkg2KPZiNi22K0iOiAiQ29kZSBub3QgcmVjb2duaXNlZC4gTW92ZSBjbG9zZXIg',
'YW5kIHRha2UgdGhlIHBob3RvIGluIGJldHRlciBsaWdodCIsICLYqti52LDYsSDZgdiq2K0g2KfZhNi12YjYsdipIjogIkNvdWxkIG5vdCBvcGVuIHRoZSBp',
'bWFnZSIsICLYqtit2Kog2KfZhNmB2K3YtSI6ICJVbmRlciBpbnNwZWN0aW9uIiwgItiq2K3YqiDYp9mE2KXYtdmE2KfYrSI6ICJVbmRlciByZXBhaXIiLCAi',
'2KXYrNmF2KfZhNmKINmB2LnZhNmKIjogIlRvdGFsIHBoeXNpY2FsIiwgItix2YLZhSDYp9mE2KXYsNmGIjogIlJlZiBOby4iLCAi2KfZhNiq2K3ZgtmCIjog',
'IkNoZWNrIiwgItiz2KzZhCI6ICJMb2ciLCAi2LPZhNmK2YUiOiAiT0siLCAi2YXZhiDYp9mE2LTZitiqIjogIkZyb20gdGhlIHNoZWV0IiwgItiq2YUg2KfZ',
'hNiq2YjZgtmK2LkiOiAiTWFyayBzaWduZWQiLCAi2KjYrdirINio2KfZhNi12YbZgSDYo9mIINix2YLZhSDYp9mE2KXYsNmGINij2Ygg2KfZhNmF2LPYqtmE',
'2YUg2KPZiCDYp9mE2YXZiNmC2Lkg2KPZiCDYp9mE2LPZitix2YrYp9mEIjogIlNlYXJjaCBieSBpdGVtLCByZWYgTm8uLCByZWNlaXZlciwgbG9jYXRpb24g',
'b3Igc2VyaWFsIiwgItiq2LXYr9mK2LEg2KfZhNiz2KzZhCI6ICJFeHBvcnQgbG9nIiwgItin2LfZhNioINmB2YjYsdmL2KciOiAiT3JkZXIgbm93IiwgItin',
'2LfZhNioINmC2LHZitio2YvYpyI6ICJPcmRlciBzb29uIiwgItin2YTYtNmH2LEiOiAiTW9udGgiLCAi2KrYtdiv2YrYsSDYp9mE2KrZgtix2YrYsSI6ICJF',
'eHBvcnQgcmVwb3J0IiwgItil2KzZhdin2YTZiiDYp9mE2LXYsdmBIjogIlRvdGFsIGlzc3VlZCIsICLZhdix2KrYrNi52KfYqiDYtdin2YTYrdipIjogIlVz',
'YWJsZSByZXR1cm5zIiwgIti12KfZgdmKINmF2YbYsCDYqNiv2KfZitipINin2YTYs9mG2KkiOiAiTmV0IHNpbmNlIEphbnVhcnkiLCAi2KPYtdmG2KfZgSDY',
'qtit2KrYp9isINi32YTYqCI6ICJJdGVtcyB0byByZW9yZGVyIiwgIti12LHZgSDYp9mE2LTZh9ixIjogIklzc3VlZCB0aGlzIG1vbnRoIiwgItmF2LHYqtis',
'2LkiOiAiUmV0dXJuZWQiLCAi2LXYp9mB2YoiOiAiTmV0IiwgItmF2YbYsCDYqNiv2KfZitipINin2YTYs9mG2KkiOiAiWWVhciB0byBkYXRlIiwgItin2YTZ',
'hdiq2YjYs9i3INin2YTYtNmH2LHZiiI6ICJNb250aGx5IGF2ZXJhZ2UiLCAi2KfZhNix2LXZitivIjogIkJhbGFuY2UiLCAi2LTZh9mI2LEg2KfZhNiq2LrY',
't9mK2KkiOiAiTW9udGhzIG9mIGNvdmVyIiwgItiq2YbYqNmK2Ycg2KfZhNi32YTYqCI6ICJSZW9yZGVyIGFsZXJ0IiwgItmE2Kcg2YrZiNis2K8g2LXYsdmB',
'INij2Ygg2KfYsdiq2KzYp9i5INmB2Yog2YfYsNmHINin2YTZgdiq2LHYqSI6ICJObyBpc3N1ZXMgb3IgcmV0dXJucyBpbiB0aGlzIHBlcmlvZCIsICLYtdin',
'2YHZiiDYp9mE2KfYs9iq2YfZhNin2YMiOiAiTmV0IGNvbnN1bXB0aW9uIiwgItin2YTYtdix2YEg4oiSINin2YTZhdix2KrYrNi5INin2YTYtdin2YTYrS4g',
'wqvYp9i32YTYqCDZgtix2YrYqNmL2KfCuyDYudmG2K/ZhdinINiq2LrYt9mKINin2YTZg9mF2YrYqSDYo9mC2YQg2YXZhiI6ICJJc3N1ZSDiiJIgdXNhYmxl',
'IHJldHVybnMuIFwiT3JkZXIgc29vblwiIHdoZW4gdGhlIHN0b2NrIGNvdmVycyBsZXNzIHRoYW4iLCAi2LTZh9ixICjZhdiv2Kkg2KfZhNiq2YjYsdmK2K8g',
'2KfZhNmF2YHYqtix2LbYqSDZgdmKINin2YTYtNmK2KoiOiAibW9udGgocykgKGxlYWQgdGltZSBhc3N1bWVkIGluIHRoZSBzaGVldCIsICLYqtiz2YTZitmF',
'INi52YfYr9ipIjogIkhhbmQgb3V0IGEgdG9vbCIsICLZg9mI2K8g2KfZhNij2K/Yp9ipIjogIlRvb2wgY29kZSIsICLYp9mE2KPYr9in2KkgLyDYp9mE2KzZ',
'h9in2LIiOiAiVG9vbCAvIGluc3RydW1lbnQiLCAi2KrYp9ix2YrYriDYp9mE2LXYsdmBIjogIklzc3VlIGRhdGUiLCAi2YXZiNi52K8g2KfZhNil2LHYrNin',
'2Lkg2KfZhNmF2KrZiNmC2LkiOiAiRXhwZWN0ZWQgcmV0dXJuIGRhdGUiLCAi2KrYs9is2YrZhCDYp9mE2LnZh9iv2KkiOiAiU2F2ZSBjdXN0b2R5IiwgItin',
'2YTYo9iv2KfYqSI6ICJUb29sIiwgItin2YTZhdiv2Kkg2KjYp9mE2KPZitin2YUiOiAiRGF5cyIsICLYsdis2LnYqiI6ICJSZXR1cm5lZCBvbiIsICLZhdiq',
'2KPYrtix2KkiOiAiT3ZlcmR1ZSIsICLZgdmKINin2YTYudmH2K/YqSI6ICJJbiBjdXN0b2R5IiwgItin2LPYqtmE2KfZhSI6ICJSZWNlaXZlIGJhY2siLCAi',
'2YTYpyDYqtmI2KzYryDYudmH2K8g2YXYs9is2YTYqSDYqNi52K8iOiAiTm8gY3VzdG9keSByZWNvcmRzIHlldCIsICLYrdmB2Lgg2YXZhNi12YLYp9iqINin',
'2YTYtdmB2K3YqSDZg9i12YjYsdipIjogIlNhdmUgdGhpcyBwYWdlJ3MgbGFiZWxzIGFzIGFuIGltYWdlIiwgItin2YTZhdmE2LXZgtin2Kog2KjZhtmB2LMg',
'2LXZiti62Kkg2KfZhNi02YrYqtiMINmB2KfZhNmF2YTYtdmC2KfYqiDYp9mE2YXYt9io2YjYudipINmC2KjZhCDZg9iv2Ycg2KrYtNiq2LrZhCI6ICJMYWJl',
'bHMgdXNlIHRoZSBzYW1lIGZvcm1hdCBhcyB0aGUgc2hlZXQsIHNvIGxhYmVscyBhbHJlYWR5IHByaW50ZWQga2VlcCB3b3JraW5nIiwgItiq2LnYsNixINin',
'2YTYrdmB2Lgg2YfZhtinIjogIkNvdWxkIG5vdCBzYXZlIGhlcmUiLCAi2KfZhNit2YHYuCDYutmK2LEg2YXYqtin2K0g2YHZiiDZh9iw2Kcg2KfZhNi52LHY',
'tiI6ICJTYXZpbmcgaXMgbm90IGF2YWlsYWJsZSBpbiB0aGlzIHZpZXciLCAi2YbYudmFIjogIlllcyIsICLYqtij2YPZitivINin2YTYpdmE2LrYp9ihIjog',
'IkNvbmZpcm0gY2FuY2VsIiwgItin2K7YqtixINin2YTZgtin2KbZhSDYqNin2YTYrNix2K8iOiAiU2VsZWN0IHdobyBjb3VudGVkIiwgItis2LHYryI6ICJD',
'b3VudCIsICLYp9mE2LHYtdmK2K8g2YXYt9in2KjZgiI6ICJCYWxhbmNlIG1hdGNoZXMiLCAi2KrZhSDYqtiz2KzZitmEINiq2LPZiNmK2Kkg2KfZhNis2LHY',
'ryI6ICJDb3VudCBhZGp1c3RtZW50IHNhdmVkIiwgItin2K7YqtixINi12YbZgdmL2Kcg2LXYrdmK2K3Zi9inIjogIlNlbGVjdCBhIHZhbGlkIGl0ZW0iLCAi',
'2KfZhNmD2YXZitipINmK2KzYqCDYo9mGINiq2LLZitivINi52YYg2LXZgdixIjogIlF1YW50aXR5IG11c3QgYmUgbW9yZSB0aGFuIHplcm8iLCAi2KfYrtiq',
'2LEg2KfZhNmF2LPYqtmE2YUg2YjYp9mE2YXZj9iz2YTZkNmR2YUiOiAiU2VsZWN0IHJlY2VpdmVyIGFuZCBpc3N1ZXIiLCAi2KfZhNmD2YXZitipINij2YPY',
'qNixINmF2YYg2KfZhNmF2KrYp9itIjogIlF1YW50aXR5IGlzIG1vcmUgdGhhbiBhdmFpbGFibGUiLCAi2KrZhSDYqtiz2KzZitmEIjogIlNhdmVkOiIsICLZ',
'h9iw2Kcg2KfZhNmD2YjYryDZhdiz2KrYrtiv2YUg2YXZhiDZgtio2YQiOiAiVGhpcyBjb2RlIGlzIGFscmVhZHkgdXNlZCIsICLYqtmFINin2YTYrdmB2Lgi',
'OiAiU2F2ZWQiLCAi2KfYrtiq2LEg2KfZhNmF2LPYqtmE2YUiOiAiU2VsZWN0IHRoZSByZWNlaXZlciIsICLYqtmFINiq2LPYrNmK2YQg2KfZhNi52YfYr9ip',
'IjogIkN1c3RvZHkgc2F2ZWQiLCAi2YXYs9itINmI2KzYsdivIFFSIjogIlFSIHNjYW4gJiBjb3VudCIsICLZhdmE2LXZgtin2KogUVIiOiAiUVIgbGFiZWxz',
'IiwgItiq2LnYr9mK2YQiOiAiRWRpdCIsICLYqtiz2KzZitmEIjogIlNhdmUiLCAi2LXZhtmBIjogIml0ZW0iLCAi2KzYsdivIFFSIjogIlFSIGNvdW50In07',
'Ck9iamVjdC5hc3NpZ24oRCx7Itin2YTYo9ix2LXYr9ipIjoiQmFsYW5jZXMiLCLYp9mE2LPZhtipIjoiWWVhciIsItin2YTYtNmH2LEiOiJNb250aCIsItmD',
'2YQg2KfZhNiz2YbZiNin2KoiOiJBbGwgeWVhcnMiLCLZg9mEINin2YTYtNmH2YjYsSI6IkFsbCBtb250aHMiLCLZhdmGINmK2YjZhSI6IkZyb20iLCLYpdmE',
'2Ykg2YrZiNmFIjoiVG8iLCLYp9mE2LnYsdi2INio2YAiOiJWaWV3IGJ5Iiwi2KrZhNmC2KfYptmKIjoiQXV0byIsItmK2YjZhSI6IkRheSIsItiz2YbYqSI6',
'IlllYXIiLCLYp9mE2YrZiNmFIjoiVG9kYXkiLCLZh9iw2Kcg2KfZhNi02YfYsSI6IlRoaXMgbW9udGgiLCLZh9iw2Ycg2KfZhNiz2YbYqSI6IlRoaXMgeWVh',
'ciIsItin2YTZgdiq2LHYqSDYp9mE2YXYudix2YjYttipIjoiUGVyaW9kIHNob3duIiwi2LHYtdmK2K8g2KPZiNmEINin2YTZgdiq2LHYqSI6Ik9wZW5pbmcg',
'YmFsYW5jZSIsItil2KzZhdin2YTZiiDYp9mE2YjYp9ix2K8iOiJUb3RhbCBpbiIsItil2KzZhdin2YTZiiDYp9mE2LXYp9iv2LEiOiJUb3RhbCBvdXQiLCLY',
'sdi12YrYryDYotiu2LEg2KfZhNmB2KrYsdipIjoiQ2xvc2luZyBiYWxhbmNlIiwi2YjYrdiv2KfYqiDZhdiq2KfYrdipICjYotiu2LEg2KfZhNmB2KrYsdip',
'KSI6IkF2YWlsYWJsZSB1bml0cyAocGVyaW9kIGVuZCkiLCLZgdit2YjYtdin2Kog2KfZhNmF2LfYp9io2YLYqSI6IlJlY29uY2lsaWF0aW9uIGNoZWNrcyIs',
'Itiq2YLYr9mK2LHZiiI6IkVzdGltYXRlZCIsItmB2LnZhNmKIjoiQWN0dWFsIiwi2KrZgdi12YrZhCDYp9mE2KPYtdmG2KfZgSI6Ikl0ZW0gZGV0YWlsIiwi',
'2KrYtdiv2YrYsSBFeGNlbC9DU1YiOiJFeHBvcnQgRXhjZWwvQ1NWIiwi2KfZhNmB2KrYsdipIjoiUGVyaW9kIiwi2YjYp9ix2K8iOiJJbiIsItmF2LHYqtis',
'2Lkg2LPZhNmK2YUiOiJSZXR1cm5lZCBPSyIsIti12LHZgSI6Iklzc3VlIiwi2KLYrtixINin2YTZgdiq2LHYqSI6IkNsb3NpbmciLCLYo9mI2YQg2KfZhNmB',
'2KrYsdipIjoiT3BlbmluZyIsItin2LPYqtmE2KfZhSI6IlJlY2VpcHQiLCLYqtit2YjZitmEINmI2KfYsdivIjoiVHJhbnNmZXIgaW4iLCLYqtit2YjZitmE',
'INi12KfYr9ixIjoiVHJhbnNmZXIgb3V0Iiwi2KrYs9mI2YrYqSAo4oiSKSI6IkFkanVzdCAo4oiSKSIsItiq2KfZhNmBINix2KfYrNi5IjoiRGFtYWdlZCBy',
'ZXR1cm5lZCIsItil2LjZh9in2LEg2KfZhNij2LXZhtin2YEg2KjYr9mI2YYg2K3YsdmD2KkiOiJTaG93IGl0ZW1zIHdpdGggbm8gbW92ZW1lbnQiLCLYpdmG',
'2LTYp9ihINit2LPYp9ioINin2YTZhdiv2YrYsSI6IkNyZWF0ZSBhZG1pbiBhY2NvdW50Iiwi2KrYs9is2YrZhCDYp9mE2K/YrtmI2YQiOiJTaWduIGluIn0p',
'OwpPYmplY3QuYXNzaWduKEQseyLYs9mG2K/Yp9iqINin2YTYudmH2K/YqSI6ICJDdXN0b2R5IGZvcm1zIiwgItiz2YbYryDYudmH2K/YqSDYrNiv2YrYryI6',
'ICJOZXcgY3VzdG9keSBmb3JtIiwgItiz2YbYryDZiNin2K3YryDZhdmF2YPZhiDZiti22YUg2KPYtdmG2KfZgSDZg9iq2YrYsdiMINmE2YPZhCDYtdmG2YEg',
'2LXZiNix2KnYjCDZiNmK2KrYt9io2Lkg2YTZhNiq2YjZgtmK2LkiOiAiT25lIGZvcm0gY2FuIGhvbGQgbWFueSBpdGVtcywgZWFjaCB3aXRoIGEgcGhvdG8s',
'IGFuZCBpcyBwcmludGVkIGZvciBzaWduYXR1cmVzIiwgItix2YLZhSDYp9mE2LPZhtivIjogIkZvcm0gTm8uIiwgIti52K/YryDYp9mE2KjZhtmI2K8iOiAi',
'SXRlbXMiLCAi2YHZiiDYp9mE2LnZh9iv2KkiOiAiSW4gY3VzdG9keSIsICLYsdis2Lkg2KzYstihIjogIlBhcnRseSByZXR1cm5lZCIsICLYsdis2LnYqiDZ',
'g9mE2YfYpyI6ICJBbGwgcmV0dXJuZWQiLCAi2LnYsdi2INmI2LfYqNin2LnYqSI6ICJWaWV3ICYgcHJpbnQiLCAi2YTYpyDYqtmI2KzYryDYs9mG2K/Yp9iq',
'INi52YfYr9ipINio2LnYryI6ICJObyBjdXN0b2R5IGZvcm1zIHlldCIsICLYp9mE2KPYr9in2KkgLyDYp9mE2LXZhtmBIjogIlRvb2wgLyBpdGVtIiwgItmE',
'2Kcg2KrZiNis2K8g2LXZiNix2KkiOiAiTm8gcGhvdG8iLCAi2KrYutmK2YrYsSDYp9mE2LXZiNix2KkiOiAiQ2hhbmdlIHBob3RvIiwgIti12YjZkdixINij',
'2Ygg2KfYrtiq2LEg2LXZiNix2KkiOiAiVGFrZSBvciBjaG9vc2UgYSBwaG90byIsICLYrdiw2YEg2KfZhNio2YbYryI6ICJSZW1vdmUgaXRlbSIsICLYpdi2',
'2KfZgdipINio2YbYryI6ICJBZGQgaXRlbSIsICLYrdmB2Lgg2KfZhNiz2YbYryI6ICJTYXZlIGZvcm0iLCAi2KfZhNmF2LPYqtmE2YUiOiAiUmVjZWl2ZXIi',
'LCAi2LfYqNin2LnYqSDZhNmE2KrZiNmC2YrYuSI6ICJQcmludCBmb3Igc2lnbmF0dXJlcyIsICLYqtiz2KzZitmEINin2YTYpdix2KzYp9i5IjogIlJlY29y',
'ZCByZXR1cm4iLCAi2LHYrNi5IjogIlJldHVybmVkIiwgItit2LDZgSDYp9mE2LPZhtivIjogIkRlbGV0ZSBmb3JtIiwgItiq2KPZg9mK2K8g2K3YsNmBINin',
'2YTYs9mG2K8iOiAiQ29uZmlybSBkZWxldGUiLCAi2KfZhNio2YbYryI6ICJJdGVtIiwgItiz2YbYryDYqtiz2YTZitmFINi52YfYr9ipINi02K7YtdmK2Kki',
'OiAiUGVyc29uYWwgY3VzdG9keSBoYW5kb3ZlciBmb3JtIiwgItio2YrYp9mG2KfYqiDYp9mE2LPZhtivIjogIkZvcm0gZGV0YWlscyIsICLYqNmG2YjYryDY',
'p9mE2LnZh9iv2KkiOiAiQ3VzdG9keSBpdGVtcyIsICLYp9mE2LXZiNix2KkiOiAiUGhvdG8iLCAi2KfZhNiq2YjZgtmK2LkiOiAiU2lnbmF0dXJlIiwgItij',
'2YLYsSDYo9mG2KciOiAiSSwiLCAi2KjYp9iz2KrZhNin2YUg2KfZhNij2K/ZiNin2Kog2YjYp9mE2YXYudiv2KfYqiDYp9mE2YXYqNmK2YbYqSDYo9i52YTY',
'p9mHINmI2LXZiNix2YfYpyDYp9mE2YXYsdmB2YLYqSDYqNit2KfZhNiq2YfYpyDYp9mE2YXZiNi22K3YqdiMINmI2KPYqti52YfYryDYqNin2YTZhdit2KfZ',
'gdi42Kkg2LnZhNmK2YfYpyDZiNil2LnYp9iv2KrZh9inINi52YbYryDYp9mE2LfZhNioINij2Ygg2LnZhtivINin2YbYqtmH2KfYoSDYp9mE2LnZhdmE2Iwg',
'2YjYo9iq2K3ZhdmEINmF2LPYpNmI2YTZitipINmB2YLYr9mH2Kcg2KPZiCDYqtmE2YHZh9inIjogImFja25vd2xlZGdlIHJlY2VpdmluZyB0aGUgdG9vbHMg',
'YW5kIGVxdWlwbWVudCBsaXN0ZWQgYWJvdmUgYW5kIHNob3duIGluIHRoZSBhdHRhY2hlZCBwaG90b3MsIGluIHRoZSBjb25kaXRpb24gc3RhdGVkLCBhbmQg',
'dW5kZXJ0YWtlIHRvIHRha2UgY2FyZSBvZiB0aGVtIGFuZCByZXR1cm4gdGhlbSBvbiByZXF1ZXN0IG9yIGF0IHRoZSBlbmQgb2Ygd29yaywgYW5kIGFjY2Vw',
'dCByZXNwb25zaWJpbGl0eSBmb3IgdGhlaXIgbG9zcyBvciBkYW1hZ2UiLCAi2KfZg9iq2Kgg2KfYs9mFINin2YTZhdiz2KrZhNmFIjogIkVudGVyIHRoZSBy',
'ZWNlaXZlcidzIG5hbWUiLCAi2KfYrtiq2LEg2KfZhNmF2Y/Ys9mE2ZDZkdmFIjogIlNlbGVjdCB0aGUgaXNzdWVyIiwgItin2YPYqtioINin2LPZhSDZg9mE',
'INio2YbYryI6ICJFbnRlciBhIG5hbWUgZm9yIGV2ZXJ5IGl0ZW0iLCAi2YTYp9iy2YUg2LXZiNix2Kkg2YTZg9mEINio2YbYryI6ICJFdmVyeSBpdGVtIG5l',
'ZWRzIGEgcGhvdG8iLCAi2KrZhSDYrdmB2Lgg2KfZhNiz2YbYryI6ICJGb3JtIHNhdmVkIiwgItiq2LnYsNixINiq2KzZh9mK2LIg2KfZhNi12YjYsdipIjog',
'IkNvdWxkIG5vdCBwcmVwYXJlIHRoZSBwaG90byIsICLYsdmB2Lkg2KfZhNi12YjYsdipINmE2YUg2YrYqtmFLiDYqtij2YPYryDZhdmGINin2YTYp9iq2LXY',
'p9mEINmI2YXZhiDYtdmE2KfYrdmK2Kkg2KfZhNiq2LnYr9mK2YQiOiAiUGhvdG8gdXBsb2FkIGZhaWxlZC4gQ2hlY2sgeW91ciBjb25uZWN0aW9uIGFuZCBl',
'ZGl0IHBlcm1pc3Npb24iLCAi2YXYs9in2K3YqSDYp9mE2YXYqti12YHYrSDZhdmF2KrZhNim2KnYjCDYp9mE2LXZiNix2Kkg2YTZhSDYqtmP2K3Zgdi4Ijog',
'IkJyb3dzZXIgc3RvcmFnZSBpcyBmdWxsLCB0aGUgcGhvdG8gd2FzIG5vdCBzYXZlZCJ9KTsKT2JqZWN0LmFzc2lnbihELHsi2KzYsdivINi02YfYsdmKINmD',
'2KfZhdmEOiDYp9mB2KrYqtin2K3ZiiDZiNmI2KfYsdivINmI2LXYp9iv2LEg2YjYrtiq2KfZhdmKINmI2KrYp9mE2YEiOiAiRnVsbCBtb250aGx5IHN0b2Nr',
'dGFrZTogb3BlbmluZywgaW4sIG91dCwgY2xvc2luZywgZGFtYWdlZCIsICLYqtmC2LHZitixINit2LHZg9in2Kog2KfZhNi02YfYsSI6ICJNb250aGx5IG1v',
'dmVtZW50cyByZXBvcnQiLCAi2YXZhNiu2LUg2KfZhNi02YfYsSI6ICJNb250aCBzdW1tYXJ5IiwgItin2LPYqtmF2KfYsdipINi52YfYr9ipINi02K7YtdmK',
'2KkiOiAiUGVyc29uYWwgY3VzdG9keSBmb3JtIiwgItin2YTYrNix2K8g2KfZhNi02YfYsdmKINin2YTZg9in2YXZhCDZitio2K/YoyDZhdmGINiv2YrYs9mF',
'2KjYsSAyMDI2ICjYsdi12YrYryDYo9mI2YQg2KfZhNmF2K/YqSAzMCDZhtmI2YHZhdio2LEpLiDYp9iu2KrYsSDYr9mK2LPZhdio2LEg2KPZiCDYqNi52K/Z',
'hyI6ICJGdWxsIG1vbnRobHkgc3RvY2t0YWtlIHN0YXJ0cyBpbiBEZWNlbWJlciAyMDI2IChvcGVuaW5nIGJhbGFuY2UgMzAgTm92ZW1iZXIpLiBQaWNrIERl',
'Y2VtYmVyIG9yIGxhdGVyIiwgItin2YTYsdi12YrYryDYp9mE2KfZgdiq2KrYp9it2YogKNio2K/ZiNmGINin2YTYqtin2YTZgSkiOiAiT3BlbmluZyBiYWxh',
'bmNlIChleGNsdWRpbmcgZGFtYWdlZCkiLCAi2KfZhNix2LXZitivINin2YTYp9mB2KrYqtin2K3ZiiI6ICJPcGVuaW5nIGJhbGFuY2UiLCAi2YjYp9ix2K8i',
'OiAiSW4iLCAi2LXYp9iv2LEiOiAiT3V0IiwgItin2YTYsdi12YrYryDYp9mE2K7Yqtin2YXZiiI6ICJDbG9zaW5nIGJhbGFuY2UiLCAi2KrYp9mE2YEg2KfZ',
'hNi02YfYsSI6ICJEYW1hZ2VkIHRoaXMgbW9udGgiLCAi2KXYrNmF2KfZhNmKINin2YTYqtin2YTZgSDYotiu2LEg2KfZhNi02YfYsSI6ICJUb3RhbCBkYW1h',
'Z2VkIGF0IG1vbnRoIGVuZCIsICLYp9mE2KXYrNmF2KfZhNmKIjogIlRvdGFsIiwgItio2YbYryI6ICJsaW5lcyIsICLYp9mE2KzYsdivINin2YTZg9in2YXZ',
'hCI6ICJGdWxsIHN0b2NrdGFrZSIsICLYp9mE2LHYtdmK2K8g2KfZhNin2YHYqtiq2KfYrdmKINmI2KfZhNiu2KrYp9mF2Yog2YfZiCDYp9mE2YXYqtin2K0g',
'2YHZgti3ICjYqNiv2YjZhiDYp9mE2KrYp9mE2YEpIjogIm9wZW5pbmcgYW5kIGNsb3NpbmcgYXJlIGF2YWlsYWJsZSBzdG9jayBvbmx5IChleGNsdWRpbmcg',
'ZGFtYWdlZCkiLCAi2KfZhNi52YbYp9i12LEg2KfZhNiq2KfZhNmB2Kkg2K7ZhNin2YQg2KfZhNi02YfYsSI6ICJEYW1hZ2VkIGl0ZW1zIGR1cmluZyB0aGUg',
'bW9udGgiLCAi2YTYpyDYqtmI2KzYryDYudmH2K8g2YXZgdiq2YjYrdipIjogIk5vIG9wZW4gY3VzdG9keSIsICLYp9mE2LnZh9iv2Kkg2KfZhNi02K7YtdmK',
'2KkiOiAiUGVyc29uYWwgY3VzdG9keSIsICLZg9mI2K8g2KfZhNij2K/Yp9ipIjogIlRvb2wgY29kZSIsICLYqtin2LHZitiuINin2YTYtdix2YEiOiAiSXNz',
'dWUgZGF0ZSIsICLZhdmI2LnYryDYp9mE2KXYsdis2KfYuSI6ICJSZXR1cm4gZHVlIiwgItij2YLYsSDYo9mG2KciOiAiSSwiLCAi2KjYp9iz2KrZhNin2YUg',
'2KfZhNij2K/ZiNin2Kog2YjYp9mE2YXYudiv2KfYqiDYp9mE2YXYqNmK2YbYqSDYo9i52YTYp9mHINio2K3Yp9mE2Kkg2LPZhNmK2YXYqdiMINmI2KPYqti5',
'2YfYryDYqNin2YTZhdit2KfZgdi42Kkg2LnZhNmK2YfYpyDZiNil2LnYp9iv2KrZh9inINi52YbYryDYp9mE2LfZhNioINij2Ygg2LnZhtivINin2YbYqtmH',
'2KfYoSDYp9mE2LnZhdmE2Iwg2YjYo9iq2K3ZhdmEINmF2LPYpNmI2YTZitipINmB2YLYr9mH2Kcg2KPZiCDYqtmE2YHZh9inIjogImFja25vd2xlZGdlIHJl',
'Y2VpdmluZyB0aGUgdG9vbHMgYW5kIGVxdWlwbWVudCBsaXN0ZWQgYWJvdmUgaW4gZ29vZCBjb25kaXRpb24sIGFuZCB1bmRlcnRha2UgdG8gdGFrZSBjYXJl',
'IG9mIHRoZW0gYW5kIHJldHVybiB0aGVtIG9uIHJlcXVlc3Qgb3IgYXQgdGhlIGVuZCBvZiB3b3JrLCBhbmQgYWNjZXB0IHJlc3BvbnNpYmlsaXR5IGZvciB0',
'aGVpciBsb3NzIG9yIGRhbWFnZSIsICLYp9mE2YXYs9iq2YTZhSI6ICJSZWNlaXZlciIsICLYp9mE2LTYrti1IjogIlBlcnNvbiIsICLZg9mEINij2LXYrdin',
'2Kgg2KfZhNi52YfYr9ipIjogIkFsbCBjdXN0b2R5IGhvbGRlcnMiLCAi2KfZhNij2LXZhtin2YEg2KfZhNmE2Yog2YTZh9inINix2LXZitivINij2Ygg2K3Y',
'sdmD2Kkg2YHZgti3IjogIk9ubHkgaXRlbXMgd2l0aCBiYWxhbmNlIG9yIG1vdmVtZW50IiwgItmG2LPYriDZhNmE2LXZgtmHINmB2YogV29yZCI6ICJDb3B5',
'IHRvIHBhc3RlIGludG8gV29yZCIsICLYqtmFINin2YTZhtiz2K4uINin2YTYtdmC2Ycg2YHZiiBXb3JkIjogIkNvcGllZC4gUGFzdGUgaXQgaW50byBXb3Jk',
'IiwgItiq2LnYsNixINin2YTZhtiz2K4uINit2K/YryDYp9mE2KzYr9mI2YQg2YjYp9mG2LPYrtmHINmK2K/ZiNmK2YvYpyI6ICJDb3VsZCBub3QgY29weS4g',
'U2VsZWN0IHRoZSB0YWJsZSBhbmQgY29weSBpdCBtYW51YWxseSIsICLYp9mE2LPZhtmI2KfYqiDYp9mE2LPYp9io2YLYqSI6ICJQcmV2aW91cyB5ZWFycyIs',
'ICLYs9mG2KkgMjAyNiDZhdiv2YXYrNipLiDYqtmC2K/YsSDYqti22YrZgSDYs9mG2YjYp9iqINmC2KjZhNmH2Kcg2YTYqti42YfYsSDZgdmKINin2YTZhNmI',
'2K3YqSDZiNiq2YLYsdmK2LEg2KfZhNin2LPYqtmH2YTYp9mDINmI2KfZhNiz2KzZhCDZiNiq2YLYp9ix2YrYsSDYp9mE2K3YsdmD2KfYqiI6ICIyMDI2IGlz',
'IGJ1aWx0IGluLiBZb3UgY2FuIGFkZCBlYXJsaWVyIHllYXJzIHRvIHNob3cgaW4gdGhlIGRhc2hib2FyZCwgY29uc3VtcHRpb24gcmVwb3J0LCBsb2cgYW5k',
'IG1vdmVtZW50IHJlcG9ydHMiLCAi2YHZiiDZiNi22Lkg2KfZhNi02YrYqjog2KPYttmBINiq2KfYqCBIaXN0b3J5XzIwMjUg2KjZhtmB2LMg2KrYsdiq2YrY',
'qCDYo9i52YXYr9ipIEhpc3RvcnlfMjAyNiI6ICJJbiBzaGVldCBtb2RlOiBhZGQgYSBIaXN0b3J5XzIwMjUgdGFiIHdpdGggdGhlIHNhbWUgY29sdW1ucyBh',
'cyBIaXN0b3J5XzIwMjYiLCAi2K3YsdmD2KkiOiAibW92ZW1lbnRzIiwgItmE2Kcg2KrZiNis2K8g2LPZhtmI2KfYqiDYs9in2KjZgtipINio2LnYryI6ICJO',
'byBwcmV2aW91cyB5ZWFycyB5ZXQiLCAi2K3YsNmBIjogIkRlbGV0ZSIsICLYp9iz2KrZitix2KfYryDYs9mG2Kkg2YXZhiDZhdmE2YEgQ1NWIjogIkltcG9y',
'dCBhIHllYXIgZnJvbSBhIENTViBmaWxlIiwgItin2YTYo9i52YXYr9ipINin2YTZhdi32YTZiNio2KkiOiAiUmVxdWlyZWQgY29sdW1ucyIsICLYo9mIIjog',
'Im9yIiwgItmI2KfYrtiq2YrYp9ix2YoiOiAib3B0aW9uYWwiLCAi2KfZhNiz2YbZiNin2Kog2KfZhNiz2KfYqNmC2Kkg2YTZhNmF2LnZhNmI2YXYp9iqINmI',
'2KfZhNiq2YLYp9ix2YrYsSDZgdmC2Lcg2YjZhNinINiq2LrZitixINin2YTYo9ix2LXYr9ipIjogIlByZXZpb3VzIHllYXJzIGFyZSBmb3IgaW5mb3JtYXRp',
'b24gYW5kIHJlcG9ydHMgb25seSBhbmQgZG8gbm90IGNoYW5nZSBiYWxhbmNlcyIsICLZgdmKINmI2LbYuSDYp9mE2LTZitiqOiDYo9i22YEg2KrYp9ioIjog',
'IkluIHNoZWV0IG1vZGU6IGFkZCBhIHRhYiIsICLYqNmG2YHYsyDYqtix2KrZitioINij2LnZhdiv2KkiOiAid2l0aCB0aGUgc2FtZSBjb2x1bW5zIGFzIiwg',
'ItmI2YfZiti42YfYsSDYqtmE2YLYp9im2YrZi9inIjogImFuZCBpdCB3aWxsIGFwcGVhciBhdXRvbWF0aWNhbGx5IiwgItin2YTZhdmE2YEg2YHYp9i22Yoi',
'OiAiVGhlIGZpbGUgaXMgZW1wdHkiLCAi2KfZhNmF2YTZgSDZhNin2LLZhSDZitit2KrZiNmKINij2LnZhdiv2Kk6INin2YTYqtin2LHZitiuINmI2KfZhNit',
'2LHZg9ipINmI2KfZhNi12YbZgSDZiNin2YTZg9mF2YrYqSI6ICJUaGUgZmlsZSBtdXN0IGNvbnRhaW4gY29sdW1uczogZGF0ZSwgZXZlbnQsIGl0ZW0gYW5k',
'IHF1YW50aXR5IiwgItmF2Kcg2YHZiti0INi12YHZiNmBINi12KfZhNit2KkuINin2YTYqtmI2KfYsdmK2K4g2YTYp9iy2YUg2KrZg9mI2YYg2YLYqNmEIDIw',
'MjYiOiAiTm8gdmFsaWQgcm93cy4gRGF0ZXMgbXVzdCBiZSBiZWZvcmUgMjAyNiIsICLYp9iq2KzYp9mH2YQiOiAiaWdub3JlZCIsICLYtdmBINi62YrYsSDY',
'tdin2YTYrSI6ICJpbnZhbGlkIHJvd3MiLCAi2KrZhSDYp9iz2KrZitix2KfYryI6ICJJbXBvcnRlZCIsICLZhdiz2KfYrdipINin2YTZhdiq2LXZgditINmF',
'2YXYqtmE2KbYqdiMINin2YTYs9mG2Kkg2YTZhSDYqtmP2K3Zgdi4IjogIkJyb3dzZXIgc3RvcmFnZSBpcyBmdWxsLCB0aGUgeWVhciB3YXMgbm90IHNhdmVk',
'IiwgItin2YTYrdiw2YEg2YTZhSDZitiq2YUiOiAiRGVsZXRlIGZhaWxlZCJ9KTsKT2JqZWN0LmFzc2lnbihELHsi2LfYqNin2LnYqSDZiFdvcmQiOiAiUHJp',
'bnQgJiBXb3JkIiwgItin2YTYpdi52K/Yp9iv2KfYqiI6ICJTZXR0aW5ncyIsICLYp9mE2KrZgtix2YrYsSDYp9mE2LTZh9ix2YoiOiAiTW9udGhseSByZXBv',
'cnQiLCAi2K3YsdmD2Kkg2KfZhNmF2K7YstmGINiu2YTYp9mEINin2YTYtNmH2LEiOiAiV2FyZWhvdXNlIG1vdmVtZW50cyBpbiB0aGUgbW9udGgiLCAi2YjY',
'sdmC2Kkg2KzYsdivINmE2YTYqti52KjYptipIjogIkJsYW5rIHN0b2NrdGFrZSBzaGVldCIsICLZhtiq2YrYrNipINis2YTYs9ipINin2YTYrNix2K8iOiAi',
'Q291bnQgc2Vzc2lvbiByZXN1bHQiLCAi2YHYsdmI2YLYp9iqINin2YTYrNix2K8g2K7ZhNin2YQg2KfZhNi02YfYsSI6ICJDb3VudCBkaWZmZXJlbmNlcyBp',
'biB0aGUgbW9udGgiLCAi2KPYsdi12K/YqSDYotiu2LEg2KfZhNi02YfYsSI6ICJNb250aC1lbmQgYmFsYW5jZXMiLCAi2KPZhdmK2YYg2KfZhNmF2K7YstmG',
'IjogIlN0b3Jla2VlcGVyIiwgItin2YTZhdmH2YbYr9izINin2YTZhdiz2KTZiNmEIjogIlJlc3BvbnNpYmxlIGVuZ2luZWVyIiwgItmF2K/ZitixINin2YTZ',
'hdiu2KfYstmGIjogIldhcmVob3VzZSBtYW5hZ2VyIiwgItin2YTZgtin2KbZhSDYqNin2YTYrNix2K8iOiAiQ291bnRlZCBieSIsICLYtNmH2LEiOiAiTW9u',
'dGgiLCAi2KrYp9ix2YrYriI6ICJEYXRlIiwgItmF2K7YstmGIjogIldhcmVob3VzZSIsICLYp9mE2K3YsdmD2KfYqiI6ICJNb3ZlbWVudHMiLCAi2KrYs9mI',
'2YrYp9iqINin2YTYrNix2K8iOiAiQ291bnQgYWRqdXN0bWVudHMiLCAi2KfZhNij2LXZhtin2YEiOiAiSXRlbXMiLCAi2YUiOiAiIyIsICLYsdi12YrYryDY',
'p9mE2YbYuNin2YUiOiAiU3lzdGVtIGJhbGFuY2UiLCAi2KfZhNi52K/YryDYp9mE2YHYudmE2YoiOiAiQWN0dWFsIGNvdW50IiwgItmF2YTYp9it2LjYp9iq',
'IjogIk5vdGVzIiwgItmF2LfYp9io2YIiOiAiTWF0Y2hlZCIsICLYstmK2KfYr9ipIjogIlN1cnBsdXMiLCAi2LnYrNiyIjogIlNob3J0YWdlIiwgItin2YTY',
'o9i12YbYp9mBINin2YTYqtmKINiq2YUg2KzYsdiv2YfYpyI6ICJJdGVtcyBjb3VudGVkIiwgItin2YTZhtiq2YrYrNipIjogIlJlc3VsdCIsICLYp9mE2KPY',
'sdi12K/YqSI6ICJCYWxhbmNlcyIsICLYp9mE2KPYsdi12K/YqSDYqtio2K/YoyDZhdmGINiv2YrYs9mF2KjYsSAyMDI2ICjYsdi12YrYryDYo9mI2YQg2KfZ',
'hNmF2K/YqSAzMCDZhtmI2YHZhdio2LEpLiDYp9iu2KrYp9ixINi02YfYsSDZhdmGINiv2YrYs9mF2KjYsSDYo9mIINio2LnYr9mHIjogIkJhbGFuY2VzIHN0',
'YXJ0IGluIERlY2VtYmVyIDIwMjYgKG9wZW5pbmcgYmFsYW5jZSAzMCBOb3ZlbWJlcikuIFBpY2sgRGVjZW1iZXIgb3IgbGF0ZXIiLCAi2KfZhNi12LHZgSI6',
'ICJJc3N1ZXMiLCAi2YXZhNiu2LUg2KfZhNi02YfYsSAo2YPZhdmK2KfYqikiOiAiTW9udGggc3VtbWFyeSAocXVhbnRpdGllcykiLCAi2KfZhNio2YrYp9mG',
'IjogIkxpbmUiLCAi2KfZhNmF2LXYsdmI2YEiOiAiSXNzdWVkIiwgItin2YTYsdi12YrYryDYp9mE2K3Yp9mE2YoiOiAiQ3VycmVudCBiYWxhbmNlIiwgItin',
'2YTYrdin2YTYqSDYp9mE2K3Yp9mE2YrYqSI6ICJDdXJyZW50IHN0YXR1cyIsICLYo9i12YbYp9mBINi12Y/YsdmB2Kog2K7ZhNin2YQg2KfZhNi02YfYsSDZ',
'iNix2LXZitiv2YfYpyDYp9mE2K3Yp9mE2Yog2YbYp9mC2LUiOiAiSXRlbXMgaXNzdWVkIHRoaXMgbW9udGggdGhhdCBhcmUgbm93IGxvdyIsICLYp9mE2K3Y',
'ryDYp9mE2KPYr9mG2YkiOiAiTWluaW11bSBsZXZlbCIsICLYp9mE2YXZhNin2K3YuNipIjogIklzc3VlIiwgIti52YfYryDYp9mE2KPYr9mI2KfYqiDYp9mE',
'2YXZgdiq2YjYrdipINit2KfZhNmK2YvYpyI6ICJUb29scyBjdXJyZW50bHkgaW4gY3VzdG9keSIsICLZhdmI2LnYryDYp9mE2KXYsdis2KfYuSI6ICJSZXR1',
'cm4gZHVlIiwgItin2YTZhdiz2KrZhNmFIjogIlJlY2VpdmVyIiwgItmG2YjYuSDYp9mE2YjYsdmC2KkiOiAiUmVwb3J0IHR5cGUiLCAi2KrYtdmB2YrYqSDY',
'qNin2YTZhdmI2YLYuSI6ICJGaWx0ZXIgYnkgbG9jYXRpb24iLCAi2KzYsdivINij2LnZhdmJICjZhdmGINi62YrYsSDZhdinINmK2LjZh9ixINix2LXZitiv',
'INin2YTZhti42KfZhSkiOiAiQmxpbmQgY291bnQgKGhpZGUgc3lzdGVtIGJhbGFuY2UpIiwgIti32KjYp9i52KkgLyDYrdmB2LggUERGIjogIlByaW50IC8g',
'c2F2ZSBhcyBQREYiLCAi2KrZhtiy2YrZhCBXb3JkIjogIkRvd25sb2FkIFdvcmQiLCAi2KrZhtiy2YrZhCBFeGNlbCAoQ1NWKSI6ICJEb3dubG9hZCBFeGNl',
'bCAoQ1NWKSIsICLYp9iz2YUg2KfZhNi02LHZg9ipIjogIkNvbXBhbnkgbmFtZSIsICLYp9iz2YUg2KfZhNio2LHZhtin2YXYrCI6ICJBcHAgbmFtZSIsICLZ',
'hNmI2KzZiCDYp9mE2LTYsdmD2KkiOiAiQ29tcGFueSBsb2dvIiwgItmE2YUg2YrYqtmFINix2YHYuSDZhNmI2KzZiCDYqNi52K8iOiAiTm8gbG9nbyB1cGxv',
'YWRlZCB5ZXQiLCAi2KfYrtiq2YrYp9ixINi12YjYsdipINin2YTZhNmI2KzZiCI6ICJDaG9vc2UgbG9nbyBpbWFnZSIsICLYrdiw2YEg2KfZhNmE2YjYrNmI',
'IjogIlJlbW92ZSBsb2dvIiwgItio2YrYuNmH2LEg2YHZiiDYp9mE2YLYp9im2YXYqSDZiNmB2Yog2KfZhNiq2YLYp9ix2YrYsSDYp9mE2YXYt9io2YjYudip',
'INmI2YXZhNmBIFdvcmQiOiAiU2hvd24gaW4gdGhlIG1lbnUsIHByaW50ZWQgcmVwb3J0cyBhbmQgdGhlIFdvcmQgZmlsZSIsICLYqtmFINit2YHYuCDYp9mE',
'2YTZiNis2YgiOiAiTG9nbyBzYXZlZCIsICLZhNinINmK2YXZg9mGINin2YTYpdmE2LrYp9ihOiDYp9mE2YPZhdmK2Kkg2K/ZiiDYp9iq2LXYsdmB2Kog2KjY',
'udivINmD2K/ZhyDZiNin2YTYsdi12YrYryDZh9mK2KjZgtmJINio2KfZhNiz2KfZhNioIjogIkNhbm5vdCBjYW5jZWw6IHRoaXMgcXVhbnRpdHkgd2FzIHVz',
'ZWQgc2luY2UsIGFuZCB0aGUgYmFsYW5jZSB3b3VsZCBnbyBuZWdhdGl2ZSJ9KTsKT2JqZWN0LmFzc2lnbihELHsi2KrYrti12YrYtSDYp9mE2YjYp9is2YfY',
'qSI6ICJDdXN0b21pemUgaW50ZXJmYWNlIiwgItij2Yog2KrYutmK2YrYsSDYqNmK2KrYt9io2YIg2YHZiNix2YvYpyDZiNio2YrYqtit2YHYuCDZhdi5INil',
'2LnYr9in2K/Yp9iq2YMuINin2YTYtdmI2LEg2KjYqtiq2K3Zgdi4INi52YTZiSDYp9mE2KzZh9in2LIg2K/ZhyDYqNizLiI6ICJDaGFuZ2VzIGFwcGx5IGlu',
'c3RhbnRseSBhbmQgYXJlIHNhdmVkIHdpdGggeW91ciBzZXR0aW5ncy4gUGhvdG9zIGFyZSBrZXB0IG9uIHRoaXMgZGV2aWNlIG9ubHkuIiwgItin2YTZhdi4',
'2YfYsSI6ICJBcHBlYXJhbmNlIiwgItiq2YTZgtin2KbZiiI6ICJBdXRvIiwgItmB2KfYqtitIjogIkxpZ2h0IiwgItiv2KfZg9mGIjogIkRhcmsiLCAi2YXY',
'sdmK2K0iOiAiQ29tZm9ydGFibGUiLCAi2YXYtti62YjYtyI6ICJDb21wYWN0IiwgItmE2YjZhiDYp9mE2KrZhdmK2YrYsiDZiNin2YTYo9iy2LHYp9ixIjog',
'IkFjY2VudCBhbmQgYnV0dG9ucyBjb2xvciIsICLZhNmI2YYg2KfZhNmF2K7YstmGINin2YTYo9mI2YQiOiAiV2FyZWhvdXNlIDEgY29sb3IiLCAi2YTZiNmG',
'INin2YTZhdiu2LLZhiDYp9mE2KrYp9mG2YoiOiAiV2FyZWhvdXNlIDIgY29sb3IiLCAi2YTZiNmGINin2YTZgtin2YrZhdipINin2YTYrNin2YbYqNmK2Kki',
'OiAiU2lkZWJhciBjb2xvciIsICLYp9mE2KPZhNmI2KfZhiDYp9mE2KPYtdmE2YrYqSI6ICJEZWZhdWx0IGNvbG9ycyIsICLYrdis2YUg2KfZhNiu2Lcg2YjY',
'p9mE2LnZhtin2LXYsSI6ICJGb250IGFuZCBlbGVtZW50IHNpemUiLCAi2KfYs9iq2K/Yp9ix2Kkg2KfZhNiy2YjYp9mK2KciOiAiQ29ybmVyIHJvdW5kbmVz',
'cyIsICLYp9mE2K7ZhNmB2YrYqSI6ICJCYWNrZ3JvdW5kIiwgItix2LPZhSDZhdiq2K3YsdmDICjYtNmF2LMg2KrYtNix2YIg2YjYqti62LHYqCkiOiAiQW5p',
'bWF0ZWQgc2NlbmUgKHN1bnJpc2UgYW5kIHN1bnNldCkiLCAi2LXZiNixINit2YLZitmC2YrYqSI6ICJSZWFsIHBob3RvcyIsICLYqNiv2YjZhiDYrtmE2YHZ',
'itipIjogIk5vIGJhY2tncm91bmQiLCAi2KrYuti32YrYqSDYp9mE2K7ZhNmB2YrYqSAo2YTZhNmI2LbZiNitKSI6ICJCYWNrZ3JvdW5kIHZlaWwgKGZvciBj',
'bGFyaXR5KSIsICLYudiq2KfZhdipINin2YTZg9ix2YjYqiI6ICJDYXJkIG9wYWNpdHkiLCAi2LXYqNin2K0gKDUg4oCTIDgpIjogIk1vcm5pbmcgKDUg4oCT',
'IDgpIiwgItmG2YfYp9ixICg4IOKAkyA0OjMwKSI6ICJEYXkgKDgg4oCTIDQ6MzApIiwgIti62LHZiNioICg0OjMwIOKAkyA3KSI6ICJTdW5zZXQgKDQ6MzAg',
'4oCTIDcpIiwgItmE2YrZhCAoNyDigJMgNSkiOiAiTmlnaHQgKDcg4oCTIDUpIiwgItmE2Kcg2KrZiNis2K8g2LXZiNix2KkiOiAiTm8gcGhvdG8iLCAi2KrY',
'utmK2YrYsSI6ICJDaGFuZ2UiLCAi2LHZgdi5INi12YjYsdipIjogIlVwbG9hZCBwaG90byIsICLYp9mE2YLYp9mK2YXYqSDYp9mE2KzYp9mG2KjZitipIjog',
'IlNpZGViYXIiLCAi2LnZhtin2LXYsSDZhNmI2K3YqSDYp9mE2KrYrdmD2YUiOiAiRGFzaGJvYXJkIHdpZGdldHMiLCAi2KPYsdmC2KfZhSDYp9mE2YXZhNiu',
'2LUg2KfZhNiu2YXYs9ipIjogIkZpdmUgc3VtbWFyeSBudW1iZXJzIiwgIti12K3YqSDYp9mE2YXYrtiy2YjZhiAo2KfZhNiu2LLYp9mG2KfYqikiOiAiU3Rv',
'Y2sgaGVhbHRoICh0YW5rcykiLCAi2K3Yp9mE2Kkg2KfZhNij2LXZhtin2YEgKNin2YTYr9in2KbYsdipKSI6ICJJdGVtIHN0YXR1cyAoZG9udXQpIiwgItin',
'2YTYrdix2YPYqSDYp9mE2LTZh9ix2YrYqSI6ICJNb250aGx5IG1vdmVtZW50IiwgItiq2LnYr9mK2YQg2KPZiiDZg9mE2YXYqSDZgdmKINin2YTYqNix2YbY',
'p9mF2KwiOiAiRWRpdCBhbnkgdGV4dCBpbiB0aGUgYXBwIiwgItmI2LbYuSDYqti52K/ZitmEINin2YTZhti12YjYtSI6ICJUZXh0IGVkaXQgbW9kZSIsICLZ',
'hNinINiq2YjYrNivINiq2LnYr9mK2YTYp9iqINi52YTZiSDYp9mE2YbYtdmI2LUiOiAiTm8gdGV4dCBlZGl0cyIsICLYp9iz2KrYsdis2KfYuSI6ICJSZXN0',
'b3JlIiwgItil2LnYp9iv2Kkg2LbYqNi3INmD2YQg2KfZhNiq2K7YtdmK2LUiOiAiUmVzZXQgYWxsIGN1c3RvbWl6YXRpb24iLCAi2KfYtti62LfZiiDYqtin',
'2YbZiiDZhNmE2KrYo9mD2YrYryI6ICJQcmVzcyBhZ2FpbiB0byBjb25maXJtIiwgItiu2YTZgdmK2Kkg2KfZhNi02YXYsyI6ICJTdW4gYmFja2dyb3VuZCJ9',
'KTsKT2JqZWN0LmFzc2lnbihELHsi2KfZhNmF2LPYqtiu2K/ZhdmI2YYg2YjYp9mE2LXZhNin2K3Zitin2KoiOiAiVXNlcnMgYW5kIHBlcm1pc3Npb25zIiwg',
'Itiq2LPYrNmK2YQg2KfZhNiv2K7ZiNmEIjogIlNpZ24gaW4iLCAi2KfZhNmF2LPYqtiu2K/ZhSI6ICJVc2VyIiwgItin2YTYsdmC2YUg2KfZhNiz2LHZiiI6',
'ICJQSU4iLCAi2K/YrtmI2YQiOiAiU2lnbiBpbiIsICLYqtiz2KzZitmEINiu2LHZiNisIjogIlNpZ24gb3V0IiwgItiq2LrZitmK2LEg2KfZhNix2YLZhSDY',
'p9mE2LPYsdmKIjogIkNoYW5nZSBQSU4iLCAi2YXYr9mK2LEiOiAiQWRtaW4iLCAi2KPZhdmK2YYg2YXYrtiy2YYiOiAiU3RvcmVrZWVwZXIiLCAi2YXYtNin',
'2YfYr9ipINmB2YLYtyI6ICJWaWV3IG9ubHkiLCAi2KfZhNi12YTYp9it2YrYqSI6ICJSb2xlIiwgItil2LbYp9mB2KkiOiAiQWRkIiwgItil2YbYtNin2KEg',
'2K3Ys9in2Kgg2KfZhNmF2K/ZitixIjogIkNyZWF0ZSBhZG1pbiBhY2NvdW50IiwgItix2YLZhSDYs9ix2Yog2KzYr9mK2K8iOiAiTmV3IFBJTiIsICLYrNin',
'2LHZiiDYp9mE2KrYrdmF2YrZhOKApiI6ICJMb2FkaW5n4oCmIiwgItin2YTYsdmC2YUg2KfZhNiz2LHZiiDYutmE2LciOiAiV3JvbmcgUElOIiwgItij2YbY',
'qiI6ICJZb3UiLCAi2KXYutmE2KfZgiI6ICJDbG9zZSIsICLYpdmE2LrYp9ihIjogIkNhbmNlbCJ9KTsKT2JqZWN0LmFzc2lnbihELHsi2KzYsdivINin2YTY',
'udiv2KkiOiAiVG9vbHMgaW52ZW50b3J5IiwgItio2K3YqyDYqNin2YTZg9mI2K8g2KPZiCDYp9mE2LXZhtmBINij2Ygg2KfZhNmG2YjYuSDYo9mIINin2YTZ',
'hdmI2YLYuSI6ICJTZWFyY2ggYnkgY29kZSwgaXRlbSwgbW9kZWwgb3IgbG9jYXRpb24iLCAi2KfYs9iq2YrYsdin2K8g2YLYp9im2YXYqSI6ICJJbXBvcnQg',
'bGlzdCIsICIrINi32YLZhSAvINmC2LfYudipIjogIisgU2V0IC8gcGllY2UiLCAi2LfYqNin2LnYqSDZhdmE2LXZgtin2KogUVIiOiAiUHJpbnQgUVIgbGFi',
'ZWxzIiwgIti32KjYp9i52Kkg2YjYsdmC2Kkg2KfZhNis2LHYryI6ICJQcmludCBjb3VudCBzaGVldCIsICLZhdmE2LXZgtin2KogUVIgKFdvcmQpIjogIlFS',
'IGxhYmVscyAoV29yZCkiLCAi2YjYsdmC2Kkg2KfZhNis2LHYryAoV29yZCkiOiAiQ291bnQgc2hlZXQgKFdvcmQpIiwgIti32YLZhSAvINmI2K3Yr9ipIjog',
'InNldCAvIHVuaXQiLCAi2YLYt9i52KkiOiAicGllY2VzIiwgItmB2Yog2KfZhNi52YfYr9ipIjogImluIGN1c3RvZHkiLCAi2KfZhNi32YLZhSAvINin2YTZ',
'htmI2LkiOiAiU2V0IC8gbW9kZWwiLCAi2LnYr9ivINin2YTZgti32LkiOiAiUGllY2VzIiwgItmF2KrYp9itIjogIkF2YWlsYWJsZSIsICLYp9mE2KrZiNmB',
'2LEiOiAiQXZhaWxhYmlsaXR5IiwgItiq2LPZhNmK2YUg2LnZh9iv2KkiOiAiSGFuZCBvdmVyIiwgItiq2LnYr9mK2YQiOiAiRWRpdCIsICLYrdmB2Lgg2LXZ',
'iNix2KkgUVIiOiAiU2F2ZSBRUiBpbWFnZSIsICLYt9io2KfYudipINin2YTZhdmE2LXZgiI6ICJQcmludCBsYWJlbCIsICLYrdiw2YEiOiAiRGVsZXRlIiwg',
'Iti52K/YryDYp9mE2YLYt9i5INmB2Yog2KfZhNi32YLZhSI6ICJQaWVjZXMgaW4gc2V0IiwgIti52K/YryDYp9mE2KPYt9mC2YUg2KfZhNmF2KrYt9in2KjZ',
'gtipIjogIklkZW50aWNhbCBzZXRzIiwgItmF2K3YqtmI2YrYp9iqINin2YTYt9mC2YU6IjogIlNldCBjb250ZW50czoiLCAi2LfZgtmFIC8g2YLYt9i52Kkg',
'2KzYr9mK2K/YqSI6ICJOZXcgc2V0IC8gcGllY2UiLCAi2KfZhNmG2YjYuSAvINin2YTZhdmI2K/ZitmEIC8g2LHZgtmFINin2YTYt9mC2YUiOiAiVHlwZSAv',
'IG1vZGVsIC8gc2V0IG5vLiIsICLZhdit2KrZiNmK2KfYqiDYp9mE2LfZgtmFICjYp9mE2YXZgtin2LPYp9iqINij2Ygg2KfZhNio2YbZiNivKSI6ICJTZXQg',
'Y29udGVudHMgKHNpemVzIG9yIGl0ZW1zKSIsICLYp9iz2KrZitix2KfYryDZgtin2KbZhdipINin2YTYudiv2KkiOiAiSW1wb3J0IHRvb2xzIGxpc3QiLCAi',
'2KfYrtiq2YrYp9ixINmF2YTZgSBDU1YiOiAiQ2hvb3NlIENTViBmaWxlIiwgItiq2K3ZhdmK2YQg2YbZhdmI2LDYrCDYrNin2YfYsiI6ICJEb3dubG9hZCB0',
'ZW1wbGF0ZSIsICLZhdi52KfZitmG2KkiOiAiUHJldmlldyIsICLYp9iz2KrZitix2KfYryDYp9mE2KLZhiI6ICJJbXBvcnQgbm93IiwgItmF2YTYtdmC2KfY',
'qiBRUiDZhNmE2LnYr9ipIjogIlRvb2wgUVIgbGFiZWxzIiwgItmC2KfYptmF2Kkg2KfZhNis2LHYryI6ICJJbnZlbnRvcnkgbGlzdCIsICLYp9mE2LnYr9iv',
'INin2YTZgdi52YTZiiI6ICJBY3R1YWwgY291bnQiLCAi2YXZhNin2K3YuNin2Kog2KfZhNis2LHYryI6ICJDb3VudCBub3RlcyIsICLZhNinINiq2YjYrNiv',
'INi52K/YqSDYqNi52K8uINin2LPYqtmI2LHYr9mKINin2YTZgtin2KbZhdipINij2Ygg2KPYttmK2YHZiiDYt9mC2YUiOiAiTm8gdG9vbHMgeWV0LiBJbXBv',
'cnQgYSBsaXN0IG9yIGFkZCBhIHNldCJ9KTsKY29uc3QgQVI9J1tcXHUwNjIxLVxcdTA2NTJdJyxyZT1uZXcgUmVnRXhwKCcoPzwhJytBUisnKSgnK09iamVj',
'dC5rZXlzKEQpLnNvcnQoKGEsYik9PmIubGVuZ3RoLWEubGVuZ3RoKS5tYXAoaz0+ay5yZXBsYWNlKC9bLiorP14ke30oKXxbXF1cXF0vZywnXFwkJicpKS5q',
'b2luKCd8JykrJykoPyEnK0FSKycpJywnZycpOwpsZXQgbGFuZz0nYXInO3RyeXtsYW5nPWxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi1sYW5nJyl8fCdhcid9',
'Y2F0Y2goZSl7fQpjb25zdCBUPXM9Pmxhbmc9PT0nZW4nP1N0cmluZyhzKS5yZXBsYWNlKHJlLG09PkRbbV0pLnJlcGxhY2UoL9iML2csJywnKS5yZXBsYWNl',
'KC/Cqy9nLCciJykucmVwbGFjZSgvwrsvZywnIicpOnM7CmZ1bmN0aW9uIHRyKG4pewogIGlmKG4ubm9kZVR5cGU9PT0zKXtjb25zdCB0PVQobi5ub2RlVmFs',
'dWUpO2lmKHQhPT1uLm5vZGVWYWx1ZSluLm5vZGVWYWx1ZT10O3JldHVybn0KICBpZihuLm5vZGVUeXBlIT09MXx8bi50YWdOYW1lPT09J1NDUklQVCd8fG4u',
'dGFnTmFtZT09PSdTVFlMRSd8fG4udGFnTmFtZT09PSdURVhUQVJFQScpcmV0dXJuOwogIGZvcihjb25zdCBhIG9mIFsncGxhY2Vob2xkZXInLCd0aXRsZScs',
'J2FyaWEtbGFiZWwnXSlpZihuLmhhc0F0dHJpYnV0ZShhKSl7Y29uc3Qgdj1uLmdldEF0dHJpYnV0ZShhKSx0PVQodik7aWYodCE9PXYpbi5zZXRBdHRyaWJ1',
'dGUoYSx0KX0KICBuLmNoaWxkTm9kZXMuZm9yRWFjaCh0cik7Cn0KY29uc3QgZGlyPSgpPT57ZG9jdW1lbnQuZG9jdW1lbnRFbGVtZW50LmRpcj1sYW5nPT09',
'J2VuJz8nbHRyJzoncnRsJztkb2N1bWVudC5kb2N1bWVudEVsZW1lbnQubGFuZz1sYW5nfTsKbmV3IE11dGF0aW9uT2JzZXJ2ZXIobGlzdD0+e2lmKGxhbmch',
'PT0nZW4nKXJldHVybjtmb3IoY29uc3QgbSBvZiBsaXN0KXtpZihtLnR5cGU9PT0nY2hhcmFjdGVyRGF0YScpdHIobS50YXJnZXQpO2Vsc2UgbS5hZGRlZE5v',
'ZGVzLmZvckVhY2godHIpfX0pLm9ic2VydmUoZG9jdW1lbnQuYm9keSx7Y2hpbGRMaXN0OnRydWUsc3VidHJlZTp0cnVlLGNoYXJhY3RlckRhdGE6dHJ1ZX0p',
'Owp3aW5kb3cuQkJMPXt0OlQsZ2V0IGxhbmcoKXtyZXR1cm4gbGFuZ30sdG9nZ2xlKCl7bGFuZz1sYW5nPT09J2VuJz8nYXInOidlbic7dHJ5e2xvY2FsU3Rv',
'cmFnZS5zZXRJdGVtKCdiYi1sYW5nJyxsYW5nKX1jYXRjaChlKXt9ZGlyKCl9fTsKZGlyKCk7Cn0pKCk7Cjwvc2NyaXB0Pgo8c2NyaXB0PgooKCk9PnsKY29u',
'c3QgJD0ocyxyPWRvY3VtZW50KT0+ci5xdWVyeVNlbGVjdG9yKHMpLCQkPShzLHI9ZG9jdW1lbnQpPT5bLi4uci5xdWVyeVNlbGVjdG9yQWxsKHMpXTsKY29u',
'c3QgZXNjPXY9PlN0cmluZyh2Pz8nJykucmVwbGFjZSgvWyY8PiInXS9nLGM9Pih7JyYnOicmYW1wOycsJzwnOicmbHQ7JywnPic6JyZndDsnLCciJzonJnF1',
'b3Q7JywiJyI6JyYjMzk7J31bY10pKTsKY29uc3QgbnVtPXY9Pk51bWJlcih2KXx8MCxmbXQ9dj0+bnVtKHYpLnRvTG9jYWxlU3RyaW5nKCdlbi1VUycse21h',
'eGltdW1GcmFjdGlvbkRpZ2l0czoyfSk7CmNvbnN0IEJBU0U9SlNPTi5wYXJzZSgkKCcjYmFzZScpLnRleHRDb250ZW50KSxHUz13aW5kb3cuZ29vZ2xlPy5z',
'Y3JpcHQ/LnJ1bixXSD1bJ0FCRVNPJywnQUVTTyddLExFQUQ9MjsKY29uc3QgVFlQRVM9eydJc3N1ZSc6WyfYtdix2YEnLC0xXSwnUmVjZWlwdCc6WyfYp9iz',
'2KrZhNin2YUg2KjYttin2LnYqScsMV0sJ1NoaXBtZW50IFJlY2VpcHQnOlsn2KfYs9iq2YTYp9mFINi02K3ZhtipJywxXSwnVHJhbnNmZXInOlsn2KrYrdmI',
'2YrZhCDYqNmK2YYg2KfZhNmF2K7YstmG2YrZhicsMF0sJ1RyYW5zZmVyIE91dCc6WyfYqtit2YjZitmEINi12KfYr9ixJywtMV0sJ1RyYW5zZmVyIEluJzpb',
'J9iq2K3ZiNmK2YQg2YjYp9ix2K8nLDFdLCdSZXR1cm4gdG8gU3RvY2snOlsn2KXYsdis2KfYuSDYs9mE2YrZhSDZhNmE2YXYrtiy2YYnLDFdLCdEYW1hZ2Vk',
'IFJldHVybic6WyfYpdix2KzYp9i5INiq2KfZhNmBJywwXSwnUmV0dXJuIGZvciBJbnNwZWN0aW9uJzpbJ9il2LHYrNin2Lkg2YTZhNmB2K3YtScsMF0sJ1Jl',
'bGVhc2UgZnJvbSBJbnNwZWN0aW9uJzpbJ9iu2LHZiNisINmF2YYg2KfZhNmB2K3YtScsMV0sJ1JldHVybiBmb3IgUmVwYWlyJzpbJ9il2LHYrNin2Lkg2YTZ',
'hNil2LXZhNin2K0nLDBdLCdSZXR1cm4gZnJvbSBSZXBhaXInOlsn2LnZiNiv2Kkg2YXZhiDYp9mE2KXYtdmE2KfYrScsMV0sJ0RhbWFnZWQgRGlzcG9zYWwn',
'Olsn2KXYudiv2KfZhSAvINiq2K/ZiNmK2LEg2KrYp9mE2YEnLDBdLCdTdG9jayBBZGp1c3RtZW50ICgrKSc6WyfYqtiz2YjZitipINis2LHYryDYqNin2YTY',
'stmK2KfYr9ipJywxXSwnU3RvY2sgQWRqdXN0bWVudCAoLSknOlsn2KrYs9mI2YrYqSDYrNix2K8g2KjYp9mE2LnYrNiyJywtMV19Owpjb25zdCB0bmFtZT10',
'PT5UWVBFU1t0XT8uWzBdfHxTdHJpbmcodD8/JycpLnJlcGxhY2UoL1s8PiYiJ10vZywnJyk7CmNvbnN0IENPTkRTPVsnTmV3IC8gVW51c2VkJywnVXNlZCAm',
'IFdvcmtpbmcnLCdVbmRlciBJbnNwZWN0aW9uJywnVW5kZXIgUmVwYWlyJywnRGFtYWdlZCddOwpjb25zdCB0b2RheT0oKT0+e2NvbnN0IGQ9bmV3IERhdGUo',
'KTtyZXR1cm4gZC5nZXRGdWxsWWVhcigpKyctJytTdHJpbmcoZC5nZXRNb250aCgpKzEpLnBhZFN0YXJ0KDIsJzAnKSsnLScrU3RyaW5nKGQuZ2V0RGF0ZSgp',
'KS5wYWRTdGFydCgyLCcwJyl9OwpsZXQgYmFzZUl0ZW1zPUJBU0UuaXRlbXMubWFwKChbaWQsY29kZSxuYW1lLHVuaXQsbnUsbG9jQSxsb2NCLG1pbixvcGVu',
'QSxvcGVuQl0pPT4oe2lkLGNvZGUsbmFtZSx1bml0LG51LGxvY0EsbG9jQixtaW4sb3BlbkEsb3BlbkJ9KSk7CmxldCBiYXNlVHg9QkFTRS50eC5tYXAoKHQs',
'ayk9Pih7Li4udCxpZDonc2hlZXQnK2ssc2hlZXQ6dHJ1ZSxhdDprfSkpOwpjb25zdCBwYWQyPW49PlN0cmluZyhuKS5wYWRTdGFydCgyLCcwJyksbGFzdERh',
'eT0oeSxtKT0+bmV3IERhdGUoRGF0ZS5VVEMoeSxtLDApKS5nZXRVVENEYXRlKCk7CmNvbnN0IE9EMD1CQVNFLm9wZW5EYXRlfHwnMjAyNi0xMS0zMCc7Ci8v',
'IGFuIGFyY2hpdmVkIGxpbmUgZGF0ZWQgYWZ0ZXIgdGhlIG9wZW5pbmcgY291bnQgaXMgYSBkYXkvbW9udGggdHlwbyAoZS5nLiAyMDI2LTEyLTA4ID0gMTIg',
'QXVnKTogc3dhcCB0aGVtIGJhY2sgd2hlbiB0aGF0IGdpdmVzIGEgdmFsaWQgZWFybGllciBkYXRlCmNvbnN0IGhkPShkYXRlLG1vbnRoKT0+e2lmKC9eXGR7',
'NH0tXGR7Mn0tXGR7Mn0kLy50ZXN0KGRhdGUpKXtpZihkYXRlPk9EMCYmK2RhdGUuc2xpY2UoOCwxMCk8PTEyKXtjb25zdCB5PStkYXRlLnNsaWNlKDAsNCks',
'c3c9eSsnLScrZGF0ZS5zbGljZSg4LDEwKSsnLScrZGF0ZS5zbGljZSg1LDcpO2lmKHN3PD1PRDAmJitzdy5zbGljZSg1LDcpPj0xKXJldHVybiBzd31yZXR1',
'cm4gZGF0ZX1yZXR1cm4gbW9udGg+MCYmbW9udGg8PTEyPycyMDI2LScrcGFkMihtb250aCk6Jyd9Owpjb25zdCBoZHg9aD0+e2NvbnN0IG49aGQoaC5kYXRl',
'LGgubW9udGgpO3JldHVybiB7Li4uaCxkYXRlOm4sZml4Om4hPT1oLmRhdGUmJi9eXGR7NH0tXGR7Mn0tXGR7Mn0kLy50ZXN0KGguZGF0ZSk/aC5kYXRlOicn',
'fX07CmxldCBoaXN0PUJBU0UuaGlzdC5tYXAoKFt3aCxtb250aCxkYXRlLHR5cGUsaXRlbSxxdHksc2VyaWFsLGxvYyxyZWZdKT0+KHsuLi5oZHgoe3doLG1v',
'bnRoLGRhdGV9KSx0eXBlLGl0ZW0scXR5LHNlcmlhbCxsb2MscmVmLGhpc3Q6dHJ1ZX0pKTsKbGV0IGRiPW51bGwsZGw9bnVsbCxvbmxpbmU9ZmFsc2UscmVh',
'ZHk9ZmFsc2UsZmlyc3Q9dHJ1ZSx2aWV3PSdkYXNoJyxmaWx0ZXI9Jycsc3RyZWFtPW51bGw7CmNvbnN0IERFRkJSQU5EPXtjb21wYW55OidUb3RhbEVuZXJn',
'aWVzIC0gQmVuYmFuJyx0aXRsZTonV2FyZWhvdXNlIFBybycsbG9nbzonJ307CmxldCBicmFuZD17Li4uREVGQlJBTkR9LGRpcnR5PWZhbHNlOwpjb25zdCBs',
'b2dvT2s9bD0+L15kYXRhOmltYWdlXC9wbmc7YmFzZTY0LFtBLVphLXowLTkrXC89XSskLy50ZXN0KGx8fCcnKT9sOicnOwpjb25zdCBzZXRCcmFuZD1kPT57',
'Y29uc3Qgc2F2ZWRUaXRsZT1TdHJpbmcoZD8udGl0bGV8fCcnKS50cmltKCksdGl0bGU9KCFzYXZlZFRpdGxlfHxzYXZlZFRpdGxlPT09J9mF2K7Yp9iy2YYg',
'2KjZhtio2KfZhid8fHNhdmVkVGl0bGU9PT0nQmVuYmFuIFdNUycpP0RFRkJSQU5ELnRpdGxlOnNhdmVkVGl0bGU7YnJhbmQ9e2NvbXBhbnk6ZD8uY29tcGFu',
'eXx8REVGQlJBTkQuY29tcGFueSx0aXRsZSxsb2dvOmxvZ29PayhkPy5sb2dvKSxwcmVmczp0eXBlb2YgZD8ucHJlZnM9PT0nc3RyaW5nJz9kLnByZWZzOicn',
'LHVzZXJzOnR5cGVvZiBkPy51c2Vycz09PSdzdHJpbmcnP2QudXNlcnM6Jyd9O2RvY3VtZW50LnRpdGxlPWJyYW5kLnRpdGxlO3dpbmRvdy5fX3ByZWZzPWJy',
'YW5kLnByZWZzO3dpbmRvdy5fX3VzZXJzPWJyYW5kLnVzZXJzO3dpbmRvdy5CQlAmJkJCUC5sb2FkKCk7d2luZG93LkJCVSYmQkJVLmxvYWQoKX07CmxldCBw',
'YXN0RG9jcz1bXSxQQVNUPVtdLHBhc3RTaGVldD1bXTsKbGV0IERFRk1JTj1CQVNFLmRlZm1pbj8/NSxPUEVOPUJBU0Uub3BlbmluZ3x8e30sZXh0cmE9e3R4',
'OltdLHBhcnRzOltdLHRvb2xzOltdLGN1c3Q6W10sdGNhdDpbXX0sSVRFTVM9W10sQlk9e30sVFg9W10sU1Q9e307CmNvbnN0IHVpPXtxOicnLHN0YXR1czon',
'JyxwYWdlOjAsdHhUeXBlOidJc3N1ZScsdHhJdGVtOicnLHR4V2g6J0FCRVNPJyxoaXN0UTonJyxtb250aDp0b2RheSgpLnNsaWNlKDAsNykscmVwV2g6Jycs',
'Y3doOidBQkVTTycsY3VyOm51bGwsZG9uZTp7fSx3aG86JycsbHE6JycsdHE6JycseWVhcjp0b2RheSgpLnNsaWNlKDAsNCkscFR5cGU6J2ludicscFBlcnNv',
'bjonJyxwQWN0aXZlOnRydWUscE1vbnRoOnRvZGF5KCkuc2xpY2UoMCw3KSxwV2g6JycscExvYzonJyxibGluZDpmYWxzZX07CnRyeXtPYmplY3QuYXNzaWdu',
'KHVpLEpTT04ucGFyc2UobG9jYWxTdG9yYWdlLmdldEl0ZW0oJ2JiLXVpJyl8fCd7fScpKX1jYXRjaChlKXt9CmNvbnN0IGtlZXA9KCk9Pnt0cnl7bG9jYWxT',
'dG9yYWdlLnNldEl0ZW0oJ2JiLXVpJyxKU09OLnN0cmluZ2lmeSh7Y3doOnVpLmN3aCxkb25lOnVpLmRvbmUsd2hvOnVpLndob30pKX1jYXRjaChlKXt9fTsK',
'Ci8qIC0tLS0tLS0tLS0gc3RvY2sgcnVsZXMgKHNhbWUgYXMgdGhlIHdvcmtib29rKSAtLS0tLS0tLS0tICovCmZ1bmN0aW9uIGNvbXB1dGUoKXsKICBjb25z',
'dCBtPW5ldyBNYXAoYmFzZUl0ZW1zLm1hcChpPT5baS5pZCxpXSkpOwogIGZvcihjb25zdCBwIG9mIGV4dHJhLnBhcnRzKXtjb25zdCBiPW0uZ2V0KHAuaWQp',
'fHx7b3BlbkE6MCxvcGVuQjowfTttLnNldChwLmlkLHsuLi5iLC4uLnB9KX0KICBJVEVNUz1bLi4ubS52YWx1ZXMoKV07Qlk9T2JqZWN0LmZyb21FbnRyaWVz',
'KElURU1TLm1hcChpPT5baS5pZCxpXSkpOwogIFRYPVsuLi5iYXNlVHgsLi4uZXh0cmEudHhdLnNvcnQoKGEsYik9PlN0cmluZyhiLmRhdGUpLmxvY2FsZUNv',
'bXBhcmUoYS5kYXRlKXx8Yi5hdC1hLmF0KTsKICBQQVNUPVsuLi5wYXN0U2hlZXQsLi4ucGFzdERvY3MuZmxhdE1hcChkPT5kLnJvd3MubWFwKHI9Pih7d2g6',
'clswXSxkYXRlOnJbMV0sdHlwZTpyWzJdLGl0ZW06clszXSxxdHk6cls0XSxyZWY6cls1XSxsb2M6cls2XSxzZXJpYWw6cls3XSxoaXN0OnRydWUscGFzdDp0',
'cnVlfSkpKV07CiAgU1Q9e307CiAgZm9yKGNvbnN0IGkgb2YgSVRFTVMpZm9yKGNvbnN0IHcgb2YgV0gpU1RbaS5pZCsnfCcrd109e2F2Om51bSh3PT09J0FC',
'RVNPJz9pLm9wZW5BOmkub3BlbkIpLGluc3A6MCxyZXA6MCxkYW06MH07CiAgZm9yKGNvbnN0IGggb2YgaGlzdCl7Y29uc3Qgcz1TVFtoLml0ZW0rJ3wnK2gu',
'd2hdO2lmKHMmJmgudHlwZT09PSdEYW1hZ2VkIFJldHVybicpcy5kYW0rPWgucXR5fQogIGZvcihjb25zdCBrIGluIE9QRU4pe2NvbnN0IHM9U1Rba107aWYo',
'cylbcy5pbnNwLHMucmVwLHMuZGFtXT1PUEVOW2tdfQogIGZvcihjb25zdCB0IG9mIFRYKXtjb25zdCBzPVNUW3QuaXRlbSsnfCcrdC53aF07aWYoIXMpY29u',
'dGludWU7Y29uc3QgcT1udW0odC5xdHkpOwogICAgcy5hdis9KFRZUEVTW3QudHlwZV0/LlsxXXx8MCkqcTsKICAgIGlmKHQudHlwZT09PSdSZXR1cm4gZm9y',
'IEluc3BlY3Rpb24nKXMuaW5zcCs9cTtpZih0LnR5cGU9PT0nUmVsZWFzZSBmcm9tIEluc3BlY3Rpb24nKXMuaW5zcC09cTsKICAgIGlmKHQudHlwZT09PSdS',
'ZXR1cm4gZm9yIFJlcGFpcicpcy5yZXArPXE7aWYodC50eXBlPT09J1JldHVybiBmcm9tIFJlcGFpcicpcy5yZXAtPXE7CiAgICBpZih0LnR5cGU9PT0nRGFt',
'YWdlZCBSZXR1cm4nKXMuZGFtKz1xO2lmKHQudHlwZT09PSdEYW1hZ2VkIERpc3Bvc2FsJylzLmRhbS09cTt9Cn0KY29uc3QgYXY9KGlkLHcpPT53P1NUW2lk',
'Kyd8Jyt3XT8uYXZ8fDA6YXYoaWQsJ0FCRVNPJykrYXYoaWQsJ0FFU08nKTsKY29uc3QgbWluT2Y9aT0+aS5taW49PW51bGx8fGkubWluPT09Jyc/REVGTUlO',
'Om51bShpLm1pbik7CmNvbnN0IHN0YXR1cz0oaSx3KT0+e2NvbnN0IHE9YXYoaS5pZCx3KTtyZXR1cm4gcTwwPydORUdBVElWRSc6cT09PTA/J1plcm8nOnE8',
'PW1pbk9mKGkpPydMb3cnOidPSyd9Owpjb25zdCBTTkFNRT17TkVHQVRJVkU6J9io2KfZhNiz2KfZhNioJyxaZXJvOifYsdi12YrYryDYtdmB2LEnLExvdzon',
'2YXZhtiu2YHYticsT0s6J9mF2KrZiNmB2LEnfSxTQ0xTPXtORUdBVElWRTonbG93JyxaZXJvOidsb3cnLExvdzond2FybicsT0s6J29rJ307CmNvbnN0IHBp',
'bGw9cz0+YDxzcGFuIGNsYXNzPSJwaWxsICR7U0NMU1tzXX0iPiR7U05BTUVbc119PC9zcGFuPmA7CmNvbnN0IG1vdmVzPSgpPT5bLi4uVFgsLi4uaGlzdCwu',
'Li5QQVNUXTsKY29uc3QgbmVlZFNpZ249dD0+dC50eXBlPT09J0lzc3VlJ3x8dC50eXBlPT09J1RyYW5zZmVyIE91dCc7CmZ1bmN0aW9uIGNoZWNrKHQpewog',
'IGlmKCFCWVt0Lml0ZW1dKXJldHVybiAn2LHZgtmFINi12YbZgSDYutmK2LEg2YXYudix2YjZgSc7CiAgaWYoIVdILmluY2x1ZGVzKHQud2gpKXJldHVybiAn',
'2KfZhNmF2K7YstmGINmG2KfZgti1JzsKICBpZigodC50eXBlPT09J0lzc3VlJ3x8dC50eXBlPT09J1RyYW5zZmVyIE91dCcpJiYhdC5yZWYpcmV0dXJuICfY',
'sdmC2YUg2KfZhNil2LDZhiDZhtin2YLYtSc7CiAgaWYoIXQucmVjdilyZXR1cm4gJ9in2YTZhdiz2KrZhNmFINmG2KfZgti1JztpZighdC5oYW5kKXJldHVy',
'biAn2KfZhNmF2Y/Ys9mE2ZDZkdmFINmG2KfZgti1JzsKICBpZih0LnhyZWYpe2NvbnN0IHN1bT1rPT5UWC5maWx0ZXIoeD0+eC54cmVmPT09dC54cmVmJiZ4',
'Lml0ZW09PT10Lml0ZW0mJngudHlwZT09PWspLnJlZHVjZSgoYSx4KT0+YStudW0oeC5xdHkpLDApO2lmKHN1bSgnVHJhbnNmZXIgT3V0JykhPT1zdW0oJ1Ry',
'YW5zZmVyIEluJykpcmV0dXJuICfYqtit2YjZitmEINi62YrYsSDZhdiq2YjYp9iy2YYnfQogIGlmKG5lZWRTaWduKHQpJiYoIVN0cmluZyh0LndzaWcpLnN0',
'YXJ0c1dpdGgoJ1llcycpfHwhU3RyaW5nKHQuZXNpZykuc3RhcnRzV2l0aCgnWWVzJykpKXJldHVybiAn2KjYp9mG2KrYuNin2LEg2KfZhNiq2YjZgtmK2Lkn',
'OwogIHJldHVybiAnJzsKfQoKZnVuY3Rpb24gdG9hc3QodCl7Y29uc3QgZT0kKCcjdG9hc3QnKTtlLnRleHRDb250ZW50PXQ7ZS5oaWRkZW49ZmFsc2U7Y2xl',
'YXJUaW1lb3V0KHRvYXN0LnQpO3RvYXN0LnQ9c2V0VGltZW91dCgoKT0+ZS5oaWRkZW49dHJ1ZSw0MDAwKX0KLyogLS0tLS0tLS0tLSBzdG9yYWdlIC0tLS0t',
'LS0tLS0gKi8KY29uc3QgcGVyc2lzdD0oKT0+e3RyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbSgnYmItZGF0YScsSlNPTi5zdHJpbmdpZnkoZXh0cmEpKTtyZXR1',
'cm4gdHJ1ZX1jYXRjaChlKXt0b2FzdCgn2YXYs9in2K3YqSDYp9mE2YXYqti12YHYrSDZhdmF2KrZhNim2KnYjCDYp9mE2KrYutmK2YrYsSDZhNmFINmK2Y/Y',
'rdmB2LgnKTtyZXR1cm4gZmFsc2V9fTsKbGV0IGNoYWluPVByb21pc2UucmVzb2x2ZSgpOwpjb25zdCBjYWxsPShmbixhcmdzPVtdKT0+bmV3IFByb21pc2Uo',
'KG9rLG5vKT0+Z29vZ2xlLnNjcmlwdC5ydW4ud2l0aFN1Y2Nlc3NIYW5kbGVyKG9rKS53aXRoRmFpbHVyZUhhbmRsZXIobm8pW2ZuXSguLi5hcmdzKSk7CmZ1',
'bmN0aW9uIGFwcGx5KGQpe3NldEJyYW5kKGQuYnJhbmQpO09QRU49ZC5vcGVuaW5nO0RFRk1JTj1kLmRlZm1pbjtiYXNlSXRlbXM9ZC5pdGVtcztiYXNlVHg9',
'W107T1BFTl9EQVRFPWQub3BlbkRhdGV8fE9QRU5fREFURTtoaXN0PWQuaGlzdC5tYXAoaD0+KHsuLi5oZHgoaCksaGlzdDp0cnVlfSkpO3Bhc3RTaGVldD0o',
'ZC5wYXN0fHxbXSkubWFwKGg9Pih7Li4uaCxoaXN0OnRydWUscGFzdDp0cnVlfSkpO0JBU0UucGVvcGxlPWQucGVvcGxlO2V4dHJhPXt0eDpkLnR4LHBhcnRz',
'OltdLHRvb2xzOmQudG9vbHMsY3VzdDpkLmN1c3R8fFtdLHRjYXQ6ZC50Y2F0fHxbXX07Y29tcHV0ZSgpfQpjb25zdCBmYWlsPWU9Pnt0b2FzdCgn2YTZhSDZ',
'itiq2YUg2KfZhNit2YHYuCDYo9mIINin2YTZgtix2KfYodipOiAnK1N0cmluZyhlPy5tZXNzYWdlfHxlKS5zbGljZSgwLDE1MCkpO3JldHVybiBmYWxzZX07',
'CmZ1bmN0aW9uIHNoZWV0T3AoZm4sYXJncyl7Y29uc3Qgcm9sZT13aW5kb3cuQkJVP0JCVS51c2VyKCk/LnJvbGU6Jyc7Y29uc3QgYWxsb3dlZD1mbj09PSdz',
'YXZlQnJhbmQnfHxmbj09PSdzYXZlSXRlbSd8fGZuPT09J3ZvaWRUeCd8fGZuPT09J3ZvaWRDdXN0J3x8Zm49PT0ndm9pZFRjYXQnfHxmbj09PSdyZXNldFVz',
'ZXJQaW4nfHxmbj09PSdzYXZlVXNlcid8fGZuPT09J3NldFVzZXJBY3RpdmUnP3JvbGU9PT0nYWRtaW4nOmZuPT09J3NpZ25FbGVjdHJpY2FsJz9yb2xlPT09',
'J2VsZWN0cmljYWwnOmZuPT09J3NpZ25XYXJlaG91c2UnfHxmbj09PSdzaWduRWxlY3RyaWNhbEJ5UGluJz9CQlUuY2FuKCd3cml0ZScpOkJCVS5jYW4oJ3dy',
'aXRlJyk7aWYod2luZG93LkJCVSYmIWFsbG93ZWQpe3RvYXN0KCfYtdmE2KfYrdmK2KrZgyDZhNinINiq2LPZhditINio2KfZhNiq2LnYr9mK2YQnKTtyZXR1',
'cm4gUHJvbWlzZS5yZXNvbHZlKGZhbHNlKX1jb25zdCBwPWNoYWluLnRoZW4oKCk9PmNhbGwoZm4sYXJncykpLnRoZW4oZD0+e2FwcGx5KGQpO3JldHVybiB0',
'cnVlfSxmYWlsKTtjaGFpbj1wLmNhdGNoKCgpPT57fSk7cmV0dXJuIHB9CmZ1bmN0aW9uIHdyaXRlKGNvbCxpZCxkb2MpewogIGlmKHdpbmRvdy5CQlUmJiFC',
'QlUuY2FuKCd3cml0ZScpKXt0b2FzdCgn2LXZhNin2K3Zitiq2YMg2YTYpyDYqtiz2YXYrSDYqNin2YTYqti52K/ZitmEJyk7cmV0dXJuIFByb21pc2UucmVz',
'b2x2ZShmYWxzZSl9CiAgaWYoR1Mpe2lmKGRvYz09PW51bGwpe2NvbnN0IHdoeT1wcm9tcHQoJ9in2YPYqtioINiz2KjYqCDYp9mE2KXZhNi62KfYoSDYp9mE',
'2KXYrNio2KfYsdmKJyk7aWYoIXdoeXx8d2h5LnRyaW0oKS5sZW5ndGg8MylyZXR1cm4gUHJvbWlzZS5yZXNvbHZlKGZhbHNlKTtpZihjb2w9PT0ndGNhdCcp',
'cmV0dXJuIHNoZWV0T3AoJ3ZvaWRUY2F0JyxbaWQsd2h5XSk7aWYoY29sPT09J2N1c3QnKXJldHVybiBzaGVldE9wKCd2b2lkQ3VzdCcsW2lkLHdoeV0pO2lm',
'KGNvbD09PSd0eCcpcmV0dXJuIHNoZWV0T3AoJ3ZvaWRUeCcsW2lkLHdoeV0pO3JldHVybiBQcm9taXNlLnJlc29sdmUoZmFsc2UpfWlmKGNvbD09PSd0Y2F0',
'JylyZXR1cm4gc2hlZXRPcCgnc2F2ZVRjYXQnLFtbey4uLmRvYyxpZH1dXSk7aWYoY29sPT09J2N1c3QnKXJldHVybiBzaGVldE9wKCdzYXZlQ3VzdCcsW3su',
'Li5kb2MsaWR9XSk7aWYoY29sPT09J3R4JylyZXR1cm4gc2hlZXRPcCgnc2F2ZVR4JyxbW3suLi5kb2MsaWR9XV0pO3JldHVybiBzaGVldE9wKGNvbD09PSdw',
'YXJ0cyc/J3NhdmVJdGVtJzonc2F2ZVRvb2wnLFt7Li4uZG9jLGlkfV0pfQogIGlmKCFvbmxpbmUpe2NvbnN0IGE9ZXh0cmFbY29sXSxrPWEuZmluZEluZGV4',
'KHg9PnguaWQ9PT1pZCk7aWYoZG9jPT09bnVsbCl7aWYoaz49MClhLnNwbGljZShrLDEpfWVsc2UgazwwP2EucHVzaCh7Li4uZG9jLGlkfSk6YVtrXT17Li4u',
'ZG9jLGlkfTtjb25zdCBvaz1wZXJzaXN0KCk7Y29tcHV0ZSgpO3JldHVybiBQcm9taXNlLnJlc29sdmUob2spfQogIGNvbnN0IHA9Y2hhaW4udGhlbigoKT0+',
'e2NvbnN0IHI9ZGIuZG9jKChjb2w9PT0nY3VzdCc/J2N1c3RvZHknOmNvbCkrJy8nK2lkKTtpZihkb2M9PT1udWxsKXJldHVybiByLmRlbGV0ZSgpO2NvbnN0',
'IGM9ey4uLmRvY307ZGVsZXRlIGMuaWQ7cmV0dXJuIHIuc2V0KGMpfSkudGhlbigoKT0+e2NvbnN0IGE9ZXh0cmFbY29sXSxrPWEuZmluZEluZGV4KHg9Pngu',
'aWQ9PT1pZCk7aWYoZG9jPT09bnVsbCl7aWYoaz49MClhLnNwbGljZShrLDEpfWVsc2UgazwwP2EucHVzaCh7Li4uZG9jLGlkfSk6YVtrXT17Li4uZG9jLGlk',
'fTtjb21wdXRlKCk7cmV0dXJuIHRydWV9LGU9Pnt0b2FzdChlLmNvZGU9PT0ncXVvdGFfZXhjZWVkZWQnPyfZgtin2LnYr9ipINin2YTYqNmK2KfZhtin2Kog',
'2KfZhdiq2YTYo9iqJzon2KfZhNit2YHYuCDZhNmFINmK2KrZhS4g2KrYo9mD2K8g2YXZhiDYp9mE2KfYqti12KfZhCDZiNmF2YYg2LXZhNin2K3ZitipINin',
'2YTYqti52K/ZitmEJyk7cmV0dXJuIGZhbHNlfSk7CiAgY2hhaW49cDtyZXR1cm4gcDsKfQpjb25zdCB1aWQ9cD0+cCtEYXRlLm5vdygpLnRvU3RyaW5nKDM2',
'KStNYXRoLnJhbmRvbSgpLnRvU3RyaW5nKDM2KS5zbGljZSgyLDYpOwpjb25zdCBmdWxsPXQ9Pih7ZGF0ZTp0b2RheSgpLHltOih0LmRhdGV8fHRvZGF5KCkp',
'LnNsaWNlKDAsNyksc2VyaWFsOicnLGxvYzonJyx4cmVmOicnLG5vdGVzOicnLGNvbmQ6JycscmVmOicnLHJlY3Y6JycsaGFuZDonJyx3c2lnOidObyAtINmE',
'2KcnLGVzaWc6J05vIC0g2YTYpycsYnk6KHdpbmRvdy5CQlUmJkJCVS51c2VyKCk/Lm5hbWUpfHwnJywuLi50LGF0OkRhdGUubm93KCl9KTsKY29uc3QgYWRk',
'VHg9dD0+d3JpdGUoJ3R4Jyx1aWQoJ3QnKSxmdWxsKHQpKTsKCmZ1bmN0aW9uIHJlZnJlc2goKXtjb25zdCBwPWNoYWluLnRoZW4oKCk9PmNhbGwoJ2dldERh',
'dGEnKSkudGhlbihkPT57YXBwbHkoZCk7cmVhZHk9dHJ1ZTtjaGFuZ2VkKCl9LGZhaWwpO2NoYWluPXAuY2F0Y2goKCk9Pnt9KTtyZXR1cm4gcH0KYXN5bmMg',
'ZnVuY3Rpb24gYm9vdCgpewogIGlmKEdTKXtvbmxpbmU9dHJ1ZTtyZWFkeT1mYWxzZTtyZW5kZXIoKTtpZih3aW5kb3cuV1BBdXRoUmVhZHkpYXdhaXQgd2lu',
'ZG93LldQQXV0aFJlYWR5O2lmKCF3aW5kb3cuV1BBcGk/LmF1dGhlbnRpY2F0ZWQoKSlyZXR1cm47YXdhaXQgcmVmcmVzaCgpO3NldEludGVydmFsKCgpPT57',
'aWYoIWRvY3VtZW50LmhpZGRlbiYmISQoJyNkbGcnKS5vcGVuKXJlZnJlc2goKX0sNjAwMDApO3JldHVybn0KICB0cnl7aWYod2luZG93LmNsYXVkZSl7ZGI9',
'YXdhaXQgY2xhdWRlLnVzZSgnZGInKTtkbD1hd2FpdCBjbGF1ZGUudXNlKCdkb3dubG9hZHMnKX19Y2F0Y2goZSl7fQogIGlmKCFkYil7dHJ5e3Bhc3REb2Nz',
'PUpTT04ucGFyc2UobG9jYWxTdG9yYWdlLmdldEl0ZW0oJ2JiLXBhc3QnKXx8J1tdJyl9Y2F0Y2goZSl7fXRyeXtzZXRCcmFuZChKU09OLnBhcnNlKGxvY2Fs',
'U3RvcmFnZS5nZXRJdGVtKCdiYi1icmFuZCcpKSl9Y2F0Y2goZSl7fXRyeXtPYmplY3QuYXNzaWduKGV4dHJhLEpTT04ucGFyc2UobG9jYWxTdG9yYWdlLmdl',
'dEl0ZW0oJ2JiLWRhdGEnKXx8J3t9JykpfWNhdGNoKGUpe31jb21wdXRlKCk7cmVhZHk9dHJ1ZTtyZW5kZXIodHJ1ZSk7cmV0dXJufQogIG9ubGluZT10cnVl',
'O2NvbXB1dGUoKTtyZW5kZXIoKTsKICBkYi5kb2MoJ3NldHRpbmdzL2JyYW5kJykub25TbmFwc2hvdChkPT57c2V0QnJhbmQoZC5kYXRhKCkpO2NoYW5nZWQo',
'KX0sKCk9Pnt9KTsKICBjb25zdCBnb3Q9e307CiAgY29uc3QgbW9udGhzPVtdO2ZvcihsZXQgZD1uZXcgRGF0ZSgyMDI2LDExLDEpO2Q8PW5ldyBEYXRlKCk7',
'ZC5zZXRNb250aChkLmdldE1vbnRoKCkrMSkpbW9udGhzLnB1c2goZC5nZXRGdWxsWWVhcigpKyctJytTdHJpbmcoZC5nZXRNb250aCgpKzEpLnBhZFN0YXJ0',
'KDIsJzAnKSk7CiAgaWYoIW1vbnRocy5sZW5ndGgpbW9udGhzLnB1c2goJzIwMjYtMTInKTsKICBjb25zdCBuZWVkPW1vbnRocy5sZW5ndGgrNSxmYWlsPSgp',
'PT50b2FzdCgn2KrYudiw2LEg2YLYsdin2KHYqSDYp9mE2KjZitin2YbYp9iqLiDYp9mE2KPYsdi12K/YqSDYp9mE2YXYudix2YjYttipINmC2K8g2YTYpyDY',
'qtmD2YjZhiDZhdit2K/Yq9ipJyk7CiAgY29uc3QgZG9uZT1rPT57Z290W2tdPTE7Y29tcHV0ZSgpO3JlYWR5PU9iamVjdC5rZXlzKGdvdCkubGVuZ3RoPT09',
'bmVlZDtjaGFuZ2VkKCl9OwogIGRiLmNvbGxlY3Rpb24oJ2N1c3RvZHknKS5saW1pdCgxMDAwKS5vblNuYXBzaG90KHE9PntleHRyYS5jdXN0PXEuZG9jcy5t',
'YXAoZD0+KHsuLi5kLmRhdGEoKSxpZDpkLmlkfSkpO2RvbmUoJ2N1c3RvZHknKX0sZmFpbCk7CiAgZGIuY29sbGVjdGlvbigncGFzdCcpLmxpbWl0KDMwMCku',
'b25TbmFwc2hvdChxPT57cGFzdERvY3M9cS5kb2NzLm1hcChkPT4oey4uLmQuZGF0YSgpLGlkOmQuaWR9KSk7ZG9uZSgncGFzdCcpfSxmYWlsKTsKICBmb3Io',
'Y29uc3QgY29sIG9mIFsncGFydHMnLCd0b29scycsJ3RjYXQnXSlkYi5jb2xsZWN0aW9uKGNvbCkubGltaXQoMTAwMCkub25TbmFwc2hvdChxPT57ZXh0cmFb',
'Y29sXT1xLmRvY3MubWFwKGQ9Pih7Li4uZC5kYXRhKCksaWQ6ZC5pZH0pKTtkb25lKGNvbCl9LGZhaWwpOwogIGZvcihjb25zdCB5bSBvZiBtb250aHMpZGIu',
'Y29sbGVjdGlvbigndHgnKS53aGVyZSgneW0nLCc9PScseW0pLmxpbWl0KDEwMDApLm9uU25hcHNob3QocT0+e2V4dHJhLnR4PWV4dHJhLnR4LmZpbHRlcih0',
'PT50LnltIT09eW0pLmNvbmNhdChxLmRvY3MubWFwKGQ9Pih7Li4uZC5kYXRhKCksaWQ6ZC5pZH0pKSk7aWYocS5zaXplPj0xMDAwKXRvYXN0KCfYqtis2KfZ',
'iNiy2KogMTAwMCDYrdix2YPYqSDZgdmKINi02YfYsSAnK3ltKyfYjCDYp9mE2KPYsdi12K/YqSDZgtivINiq2YPZiNmGINmG2KfZgti12KknKTtkb25lKHlt',
'KX0sZmFpbCk7CiAgc2V0VGltZW91dCgoKT0+e2lmKCFyZWFkeSl0b2FzdCgn2YTZhSDZhti12YQg2YTZgtin2LnYr9ipINin2YTYqNmK2KfZhtin2Kog2KjY',
'udivJyl9LDEwMDAwKTsKfQpmdW5jdGlvbiBjaGFuZ2VkKCl7CiAgaWYoIXJlYWR5KXJldHVybjtjb25zdCBhPWRvY3VtZW50LmFjdGl2ZUVsZW1lbnQ7CiAg',
'aWYoJCgnI3ZpZXcnKS5jb250YWlucyhhKSYmL0lOUFVUfFNFTEVDVHxURVhUQVJFQS8udGVzdChhLnRhZ05hbWUpKXthLmFkZEV2ZW50TGlzdGVuZXIoJ2Js',
'dXInLCgpPT5zZXRUaW1lb3V0KGNoYW5nZWQsMjAwKSx7b25jZTp0cnVlfSk7cmV0dXJufQogIGlmKGRpcnR5JiZbJ21vdmUnLCd0b29scycsJ2NvdW50Jywn',
'c2V0dGluZ3MnXS5pbmNsdWRlcyh2aWV3KSl7aWYodmlldz09PSdtb3ZlJyloaW50KCk7cmV0dXJufQogIHJlbmRlcihmaXJzdCk7Zmlyc3Q9ZmFsc2U7Cn0K',
'Ci8qIC0tLS0tLS0tLS0gbmF2aWdhdGlvbiAtLS0tLS0tLS0tICovCmNvbnN0IElDT049e3RjYXQ6J000IDRoNnY2SDR6TTE0IDRoNnY2aC02ek00IDE0aDZ2',
'Nkg0ek0xNCAxNGgydjJoLTJ6TTE4IDE4aDJ2MmgtMnpNMTQgMThoMnYyaC0yek0xOCAxNGgydjJoLTJ6JyxjdXN0OidNOSAzaDZsMSAyaDN2MTZINVY1aDN6',
'TTggMTFoOE04IDE1aDgnLHByaW50OidNNyA4VjNoMTB2NU03IDE3SDR2LTdoMTZ2N2gtM003IDE0aDEwdjdIN3onLHNldHRpbmdzOidNNCA3aDEwTTE4IDdo',
'Mk00IDE3aDJNMTAgMTdoMTBNMTQgNXY0TTggMTV2NCcsZGFzaDonTTQgMTNoNlY0SDR6TTE0IDIwaDZ2LTloLTZ6TTQgMjBoNnYtNEg0ek0xNCA4aDZWNGgt',
'NnonLGl0ZW1zOidNMyA4bDktNSA5IDV2OGwtOSA1LTktNXpNMyA4bDkgNSA5LTVNMTIgMTN2OCcsY291bnQ6J000IDhWNGg0TTE2IDRoNHY0TTIwIDE2djRo',
'LTRNOCAyMEg0di00TTcgMTJoMTAnLG1vdmU6J003IDdoMTNNMTYgM2w0IDQtNCA0TTE3IDE3SDRNOCAxM2wtNCA0IDQgNCcsbGFiZWxzOidNNCA0aDZ2Nkg0',
'ek0xNCA0aDZ2NmgtNnpNNCAxNGg2djZINHpNMTQgMTRoMnYyaC0yek0xOCAxOGgydjJoLTJ6Jyxsb2c6J004IDZoMTJNOCAxMmgxMk04IDE4aDEyTTQgNmgu',
'MDFNNCAxMmguMDFNNCAxOGguMDEnLHJlcDonTTQgMjBWNE00IDIwaDE2TTggMTZ2LTVNMTMgMTZWN00xOCAxNnYtOCcsc3RvY2s6J00xMiAzbDggM3Y2YzAg',
'NS00IDgtOCA5LTQtMS04LTQtOC05VjZ6Jyx0b29sczonTTE0IDZhNCA0IDAgMCAwLTUgNWwtNSA1IDQgNCA1LTVhNCA0IDAgMCAwIDUtNWwtMyAzLTMtM3on',
'fTsKY29uc3QgUEFHRVM9W1snZGFzaCcsJ9mE2YjYrdipINin2YTYqtit2YPZhSddLFsnaXRlbXMnLCfYp9mE2KPYtdmG2KfZgSddLFsnbW92ZScsJ9it2LHZ',
'g9ipINis2K/Zitiv2KknXSxbJ2NvdW50Jywn2YXYs9itINmI2KzYsdivIFFSJ10sWydzdG9jaycsJ9it2KfZhNipINin2YTZhdiu2LLZiNmGJ10sWydiYWwn',
'LCfYp9mE2KPYsdi12K/YqSddLFsnbG9nJywn2KfZhNiz2KzZhCddLFsncmVwJywn2KrZgtix2YrYsSDYp9mE2KfYs9iq2YfZhNin2YMnXSxbJ3Rvb2xzJywn',
'2LnZh9iv2Kkg2KfZhNij2K/ZiNin2KonXSxbJ3RjYXQnLCfYrNix2K8g2KfZhNi52K/YqSddLFsnY3VzdCcsJ9iz2YbYr9in2Kog2KfZhNi52YfYr9ipJ10s',
'WydsYWJlbHMnLCfZhdmE2LXZgtin2KogUVInXSxbJ3ByaW50Jywn2LfYqNin2LnYqSDZiFdvcmQnXSxbJ3NldHRpbmdzJywn2KfZhNil2LnYr9in2K/Yp9iq',
'J11dOwpmdW5jdGlvbiByZW5kZXIoYW5pbWF0ZSl7CiAgJCgnI25hdicpLmlubmVySFRNTD1gPGRpdiBjbGFzcz0ibG9nbyI+JHticmFuZC5sb2dvP2A8aW1n',
'IHNyYz0iJHticmFuZC5sb2dvfSIgYWx0PSIiPmA6YDxpPiR7ZXNjKGJyYW5kLnRpdGxlLnRyaW0oKVswXXx8J9mFJyl9PC9pPmB9PHNwYW4+JHtlc2MoYnJh',
'bmQudGl0bGUpfTwvc3Bhbj48L2Rpdj5gKyh3aW5kb3cuQkJQP0JCUC5wYWdlcyhQQUdFUyk6UEFHRVMpLm1hcCgoW2ssdF0pPT5gPGJ1dHRvbiBkYXRhLWdv',
'PSIke2t9IiAke2s9PT12aWV3PydhcmlhLWN1cnJlbnQ9InBhZ2UiJzonJ30+PHN2ZyB2aWV3Qm94PSIwIDAgMjQgMjQiPjxwYXRoIGQ9IiR7SUNPTltrXX0i',
'Lz48L3N2Zz4ke3R9PC9idXR0b24+YCkuam9pbignJykrYCR7d2luZG93LkJCVT9CQlUubmF2SHRtbCgpOicnfTxidXR0b24gZGF0YS1za3k9IjEiPjxzdmcg',
'dmlld0JveD0iMCAwIDI0IDI0Ij48Y2lyY2xlIGN4PSIxMiIgY3k9IjEyIiByPSI0Ii8+PHBhdGggZD0iTTEyIDJ2Mk0xMiAyMHYyTTQuOSA0LjlsMS40IDEu',
'NE0xNy43IDE3LjdsMS40IDEuNE0yIDEyaDJNMjAgMTJoMk00LjkgMTkuMWwxLjQtMS40TTE3LjcgNi4zbDEuNC0xLjQiLz48L3N2Zz7YrtmE2YHZitipINin',
'2YTYtNmF2LM8L2J1dHRvbj48YnV0dG9uIGRhdGEtbGFuZz0iMSI+PHN2ZyB2aWV3Qm94PSIwIDAgMjQgMjQiPjxwYXRoIGQ9Ik0xMiAzYTkgOSAwIDEgMCAw',
'IDE4IDkgOSAwIDAgMCAwLTE4TTMgMTJoMThNMTIgM2MzIDMgMyAxNSAwIDE4TTEyIDNjLTMgMy0zIDE1IDAgMTgiLz48L3N2Zz4ke0JCTC5sYW5nPT09J2Vu',
'Jz8nXHUwNjM5XHUwNjMxXHUwNjI4XHUwNjRhJzonRW5nbGlzaCd9PC9idXR0b24+PGRpdiBjbGFzcz0ic3RhdHVzIj48c3BhbiBjbGFzcz0iZG90Ij48L3Nw',
'YW4+JHtHUz8n2YXYqti12YQg2KjYp9mE2LTZitiqJzpvbmxpbmU/J9mF2KrYtdmE2Iwg2KfZhNit2LHZg9in2Kog2YXYrdmB2YjYuNipJzon2YbYs9iu2Kkg',
'2LnZhNmJINmH2LDYpyDYp9mE2KzZh9in2LInfTwvZGl2PmA7CiAgY29uc3Qgdj0kKCcjdmlldycpO3YuY2xhc3NOYW1lPWFuaW1hdGU/J2FuaW0nOicnOwog',
'IGlmKCFyZWFkeSl7di5pbm5lckhUTUw9JzxkaXYgY2xhc3M9ImNhcmQiPtis2KfYsdmKINiq2K3ZhdmK2YQg2KfZhNit2LHZg9in2KrigKY8L2Rpdj4nO3Jl',
'dHVybn0KICB2LmlubmVySFRNTD1gPGhlYWRlcj48aDE+JHtQQUdFUy5maW5kKHA9PnBbMF09PT12aWV3KVsxXX08L2gxPjxzcGFuIGNsYXNzPSJtdXQiPiR7',
'ZXNjKGJyYW5kLmNvbXBhbnkpfSDCtyAke25ldyBEYXRlKCkudG9Mb2NhbGVEYXRlU3RyaW5nKEJCTC5sYW5nPT09J2VuJz8nZW4tR0InOidhci1FRycse3dl',
'ZWtkYXk6J2xvbmcnLGRheTonbnVtZXJpYycsbW9udGg6J2xvbmcnfSl9PC9zcGFuPjwvaGVhZGVyPmArVklFV1Nbdmlld10oKTsKICBBRlRFUlt2aWV3XT8u',
'KGFuaW1hdGUpOwp9CmZ1bmN0aW9uIGdvKGspe2lmKGshPT0ndG9vbHMnKXVpLnRwcmU9bnVsbDtpZih3aW5kb3cuQkJVJiYhQkJVLnBhZ2Uoaykpaz0nZGFz',
'aCc7ZGlydHk9ZmFsc2U7c3RvcENhbSgpO3ZpZXc9azt1aS5jdXI9bnVsbDt1aS5wYWdlPTA7cmVuZGVyKHRydWUpO3Njcm9sbFRvKDAsMCl9CmNvbnN0IFZJ',
'RVdTPXt9LEFGVEVSPXt9Owpjb25zdCB0YWJsZT0oaGVhZHMscm93cyxlbXB0eSk9PmA8ZGl2IGNsYXNzPSJzY3JvbGwiPjx0YWJsZT48dGhlYWQ+PHRyPiR7',
'aGVhZHMubWFwKGg9PmA8dGg+JHtofTwvdGg+YCkuam9pbignJyl9PC90cj48L3RoZWFkPjx0Ym9keT4ke3Jvd3N8fGA8dHI+PHRkIGNvbHNwYW49IiR7aGVh',
'ZHMubGVuZ3RofSI+JHtlbXB0eXx8J9mE2Kcg2KrZiNis2K8g2KjZitin2YbYp9iqJ308L3RkPjwvdHI+YH08L3Rib2R5PjwvdGFibGU+PC9kaXY+YDsKY29u',
'c3Qgd2hTZWw9KGlkLHNlbCxhbGwpPT5gPHNlbGVjdCBpZD0iJHtpZH0iIG5hbWU9IiR7aWR9Ij4ke2FsbD8nPG9wdGlvbiB2YWx1ZT0iIj7Yp9mE2YXYrtiy',
'2YbZitmGPC9vcHRpb24+JzonJ30ke1dILm1hcCh3PT5gPG9wdGlvbiAke3NlbD09PXc/J3NlbGVjdGVkJzonJ30+JHt3fTwvb3B0aW9uPmApLmpvaW4oJycp',
'fTwvc2VsZWN0PmA7CmNvbnN0IGl0ZW1MaW5rPWlkPT5gPGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWl0ZW09IiR7ZXNjKGlkKX0iIGRpcj0ibHRyIj4ke2Vz',
'YyhCWVtpZF0/LmNvZGV8fGlkKX08L2J1dHRvbj5gOwoKLyogLS0tLS0tLS0tLSBkYXNoYm9hcmQgLS0tLS0tLS0tLSAqLwpmdW5jdGlvbiB0YW5rKHcsbil7',
'CiAgY29uc3QgaW5TdG9jaz1JVEVNUy5maWx0ZXIoaT0+YXYoaS5pZCx3KT5taW5PZihpKSkubGVuZ3RoLHA9SVRFTVMubGVuZ3RoP2luU3RvY2svSVRFTVMu',
'bGVuZ3RoOjAseT0xMzAtcCoxMjAsdW5pdHM9SVRFTVMucmVkdWNlKChzLGkpPT5zK2F2KGkuaWQsdyksMCk7CiAgbGV0IGQ9J00wIDAnO2ZvcihsZXQgeD0w',
'O3g8MjgwO3grPTQwKWQrPSdxMTAgLTcgMjAgMHQyMCAwJztkKz0nVjE0MEgwWic7CiAgcmV0dXJuIGA8YnV0dG9uIGNsYXNzPSJ0YW5rICR7ZmlsdGVyPT09',
'dz8nc2VsJzonJ30iIGRhdGEtZmlsdGVyPSIke3d9IiBhcmlhLXByZXNzZWQ9IiR7ZmlsdGVyPT09d30iPjxzdmcgdmlld0JveD0iMCAwIDE2MCAxNDAiIGFy',
'aWEtaGlkZGVuPSJ0cnVlIj48ZGVmcz48Y2xpcFBhdGggaWQ9ImMke259Ij48cmVjdCB4PSIxNSIgeT0iMTAiIHdpZHRoPSIxMzAiIGhlaWdodD0iMTIwIiBy',
'eD0iMTIiLz48L2NsaXBQYXRoPjwvZGVmcz48cmVjdCB4PSIxNSIgeT0iMTAiIHdpZHRoPSIxMzAiIGhlaWdodD0iMTIwIiByeD0iMTIiIGZpbGw9InZhcigt',
'LXNvZnQpIi8+PGcgY2xpcC1wYXRoPSJ1cmwoI2Mke259KSI+PGcgY2xhc3M9ImZpbGwiPjxnIHRyYW5zZm9ybT0idHJhbnNsYXRlKDAgJHt5fSkiPjxwYXRo',
'IGNsYXNzPSJ3YXZlIiBkPSIke2R9IiBmaWxsPSJ2YXIoLS13JHtufSkiLz48L2c+PC9nPjwvZz48cmVjdCB4PSIxNSIgeT0iMTAiIHdpZHRoPSIxMzAiIGhl',
'aWdodD0iMTIwIiByeD0iMTIiIGZpbGw9Im5vbmUiIHN0cm9rZT0idmFyKC0tbGluZSkiIHN0cm9rZS13aWR0aD0iMyIvPjx0ZXh0IHg9IjgwIiB5PSI3OCIg',
'dGV4dC1hbmNob3I9Im1pZGRsZSIgZm9udC1zaXplPSIyOCIgZm9udC13ZWlnaHQ9IjkwMCIgZmlsbD0idmFyKC0tZmcpIiBzdHJva2U9InZhcigtLWNhcmQp',
'IiBzdHJva2Utd2lkdGg9IjQiIHN0eWxlPSJwYWludC1vcmRlcjpzdHJva2UiPiR7TWF0aC5yb3VuZChwKjEwMCl9JTwvdGV4dD48L3N2Zz48ZGl2PjxiPtmF',
'2K7YstmGICR7d308L2I+PC9kaXY+PGRpdiBjbGFzcz0ibXV0Ij4ke2ZtdCh1bml0cyl9INmI2K3Yr9ipIMK3ICR7aW5TdG9ja30g2LXZhtmBINmB2YjZgiDY',
'p9mE2K3YrzwvZGl2PjwvYnV0dG9uPmA7Cn0KY29uc3QgaGJhcnM9KHJvd3MsY29sb3IpPT57Y29uc3QgbXg9TWF0aC5tYXgoMSwuLi5yb3dzLm1hcChyPT5y',
'WzFdKSk7cmV0dXJuIHJvd3MubWFwKChbbix2LGlkXSk9PmA8ZGl2IGNsYXNzPSJicm93IiBzdHlsZT0iZ3JpZC10ZW1wbGF0ZS1jb2x1bW5zOm1pbm1heCgw',
'LDE3MHB4KSBtaW5tYXgoMCwxZnIpIj48c3BhbiB0aXRsZT0iJHtlc2Mobil9IiBkaXI9ImF1dG8iPiR7ZXNjKG4pfTwvc3Bhbj48ZGl2IGNsYXNzPSJiYXJz',
'Ij48ZGl2IHN0eWxlPSJoZWlnaHQ6MTRweCI+PHNwYW4gY2xhc3M9ImJhciIgc3R5bGU9IndpZHRoOiR7di9teCo4Mn0lO2JhY2tncm91bmQ6JHtjb2xvcn0i',
'Pjwvc3Bhbj4ke2ZtdCh2KX08L2Rpdj48L2Rpdj48L2Rpdj5gKS5qb2luKCcnKXx8JzxwIGNsYXNzPSJtdXQiPtmE2Kcg2KrZiNis2K8g2KjZitin2YbYp9iq',
'PC9wPid9OwpWSUVXUy5kYXNoPSgpPT57CiAgY29uc3QgUj1wZlJhbmdlKCksaW5SPW09Pntjb25zdCBkPWVmZkRhdGUobS5kYXRlKTtyZXR1cm4gZCYmZD49',
'Ui5mcm9tJiZkPD1SLnRvfSxtcz1hbGxFdmVudHMoKS5maWx0ZXIoZT0+KCFmaWx0ZXJ8fGUud2g9PT1maWx0ZXIpJiZpbkZsb3coZSxSLmZyb20sUi50bykp',
'Lm1hcChlPT4oe3R5cGU6ZS50LGl0ZW06ZS5pZCxxdHk6ZS5xLHdoOmUud2gsZGF0ZTplLmR9KSkseWVhcj1SLmxhYmVsLFBDPWNhbGMoUi5mcm9tLFIudG8s',
'ZmlsdGVyKSxTRz1lZmZHcmFuKFIpLFNTPXNlcmllcyhSLmZyb20sUi50byxmaWx0ZXIsU0cpOwogIGNvbnN0IGM9e09LOjAsTG93OjAsWmVybzowLE5FR0FU',
'SVZFOjB9O0lURU1TLmZvckVhY2goaT0+Y1tzdGF0dXMoaSxmaWx0ZXIpXSsrKTsKICBjb25zdCB1bml0cz1QQy5ULmNsb3NlLGlzc3VlZD1tcy5maWx0ZXIo',
'bT0+bS50eXBlPT09J0lzc3VlJykucmVkdWNlKChzLG0pPT5zK251bShtLnF0eSksMCk7CiAgY29uc3QgZGFtPUlURU1TLnJlZHVjZSgocyxpKT0+cysoZmls',
'dGVyP1tmaWx0ZXJdOldIKS5yZWR1Y2UoKGEsdyk9PmErU1RbaS5pZCsnfCcrd10uZGFtLDApLDApOwogIGNvbnN0IEE9U1MuQi5tYXAoYj0+Yi5pc3MpLEI9',
'U1MuQi5tYXAoYj0+Yi5kbWcpLEM9U1MuQi5tYXAoYj0+Yi5yZXQpLG14PU1hdGgubWF4KDEsLi4uQSwuLi5CLC4uLkMpOwogIGNvbnN0IGNzZXI9W1tBLCd2',
'YXIoLS13MSknLCfYtdix2YEnXSxbQiwndmFyKC0tYmFkKScsJ9iq2KfZhNmBINix2KfYrNi5J10sW0MsJ3ZhcigtLW9rKScsJ9iz2YTZitmFINix2KfYrNi5',
'J11dOwogIGNvbnN0IHVzZWQ9e307bXMuZm9yRWFjaChtPT57aWYobS50eXBlPT09J0lzc3VlJyl1c2VkW20uaXRlbV09KHVzZWRbbS5pdGVtXXx8MCkrbnVt',
'KG0ucXR5KX0pOwogIGNvbnN0IHRvcD1PYmplY3QuZW50cmllcyh1c2VkKS5zb3J0KChhLGIpPT5iWzFdLWFbMV0pLnNsaWNlKDAsOCkubWFwKChbaWQsdl0p',
'PT5bQllbaWRdPy5uYW1lfHxpZCx2XSk7CiAgY29uc3QgcGFydHM9W1snT0snLCcjMWJhYTdhJ10sWydMb3cnLCcjZWRhMTAwJ10sWydaZXJvJywnI2NjMzM0',
'MCddLFsnTkVHQVRJVkUnLCcjOGE2M2QyJ11dO2xldCBvZmY9MDsKICBjb25zdCBzZWdzPXBhcnRzLm1hcCgoW2ssY29sXSk9Pntjb25zdCBsPWNba10vKElU',
'RU1TLmxlbmd0aHx8MSkqMTAwLHM9bD9gPGNpcmNsZSBjbGFzcz0ic2VnIiByPSIxNS45MTUiIGN4PSIyMSIgY3k9IjIxIiBmaWxsPSJub25lIiBzdHJva2U9',
'IiR7Y29sfSIgc3Ryb2tlLXdpZHRoPSI2IiBzdHJva2UtZGFzaGFycmF5PSIke01hdGgubWF4KC4yLGwtLjYpfSAkezEwMC1NYXRoLm1heCguMixsLS42KX0i',
'IHN0cm9rZS1kYXNob2Zmc2V0PSIkezI1LW9mZn0iLz5gOicnO29mZis9bDtyZXR1cm4gc30pLmpvaW4oJycpOwogIGNvbnN0IGNyaXQ9SVRFTVMuZmlsdGVy',
'KGk9PnVzZWRbaS5pZF0mJnN0YXR1cyhpLGZpbHRlcikhPT0nT0snKS5zb3J0KChhLGIpPT51c2VkW2IuaWRdLXVzZWRbYS5pZF0pLnNsaWNlKDAsOCk7CiAg',
'Y29uc3QgcGVuZGluZz1UWC5maWx0ZXIodD0+KCFmaWx0ZXJ8fHQud2g9PT1maWx0ZXJ8fCF0LndoKSYmY2hlY2sodCkpOwogIGNvbnN0IGtwaT0obCx2LGNv',
'bCk9PmA8ZGl2IGNsYXNzPSJjYXJkIGtwaSI+PHNwYW4+JHtsfTwvc3Bhbj48YiBkYXRhLW49IiR7dn0iICR7Y29sP2BzdHlsZT0iY29sb3I6JHtjb2x9ImA6',
'Jyd9PiR7Zm10KHYpfTwvYj48L2Rpdj5gOwogIHJldHVybiBwZkJhcihmYWxzZSkrYDxkaXYgY2xhc3M9ImdyaWQgZzQiIGRhdGEtdz0ia3BpMiIgc3R5bGU9',
'Im1hcmdpbi1ib3R0b206MTJweCI+JHtrcGkoJ9ix2LXZitivINij2YjZhCDYp9mE2YHYqtix2KknLFBDLlQub3Blbil9JHtrcGkoJ9il2KzZhdin2YTZiiDY',
'p9mE2YjYp9ix2K8nLFBDLlQuaW4sJ3ZhcigtLW9rKScpfSR7a3BpKCfYpdis2YXYp9mE2Yog2KfZhNi12KfYr9ixJyxQQy5ULm91dCwndmFyKC0tdzEpJyl9',
'JHtrcGkoJ9ix2LXZitivINii2K7YsSDYp9mE2YHYqtix2KknLFBDLlQuY2xvc2UpfTwvZGl2PjxkaXYgY2xhc3M9ImdyaWQgZzUiIGRhdGEtdz0ia3BpIj4k',
'e2twaSgn2LnYr9ivINin2YTYo9i12YbYp9mBJyxJVEVNUy5sZW5ndGgpfSR7a3BpKCfZiNit2K/Yp9iqINmF2KrYp9it2KkgKNii2K7YsSDYp9mE2YHYqtix',
'2KkpJyx1bml0cyl9JHtrcGkoJ9in2YTZhdi12LHZiNmBICcreWVhcixpc3N1ZWQpfSR7a3BpKCfYqtin2YTZgSDZhdmI2KzZiNivJyxkYW0sJ3ZhcigtLXcy',
'KScpfSR7a3BpKCfZhdmG2K7Zgdi2INij2Ygg2LXZgdixJyxjLkxvdytjLlplcm8rYy5ORUdBVElWRSwndmFyKC0tYmFkKScpfTwvZGl2PgogIDxkaXYgY2xh',
'c3M9ImdyaWQgZzIiPjxkaXYgY2xhc3M9ImNhcmQiIGRhdGEtdz0idGFua3MiPjxoMj7Ytdit2Kkg2KfZhNmF2K7YstmI2YY6INmG2LPYqNipINin2YTYo9i1',
'2YbYp9mBINmB2YjZgiDYp9mE2K3YryDYp9mE2KPYr9mG2Yk8L2gyPjxkaXYgY2xhc3M9InRhbmtzIj4ke3RhbmsoJ0FCRVNPJywxKX0ke3RhbmsoJ0FFU08n',
'LDIpfTwvZGl2PjxkaXYgY2xhc3M9Im11dCI+2KfYtti62Lcg2LnZhNmJINmF2K7YstmGINmE2KrYtdmB2YrYqSDYp9mE2YTZiNit2KkuPC9kaXY+PC9kaXY+',
'CiAgPGRpdiBjbGFzcz0iY2FyZCIgZGF0YS13PSJkb251dCI+PGgyPtit2KfZhNipINin2YTYo9i12YbYp9mBICR7ZmlsdGVyPyfZgdmKICcrZmlsdGVyOicn',
'fTwvaDI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0iYWxpZ24taXRlbXM6Y2VudGVyIj48c3ZnIHZpZXdCb3g9IjAgMCA0MiA0MiIgc3R5bGU9IndpZHRoOjE3',
'MHB4O2ZsZXg6bm9uZSI+JHtzZWdzfTwvc3ZnPjx1bCBjbGFzcz0ibGlzdCIgc3R5bGU9ImZsZXg6MSAxIDE1MHB4Ij4ke3BhcnRzLm1hcCgoW2ssY29sXSk9',
'PmA8bGk+PHNwYW4+PGkgc3R5bGU9ImRpc3BsYXk6aW5saW5lLWJsb2NrO3dpZHRoOjEwcHg7aGVpZ2h0OjEwcHg7Ym9yZGVyLXJhZGl1czozcHg7YmFja2dy',
'b3VuZDoke2NvbH07bWFyZ2luLWlubGluZS1lbmQ6NnB4Ij48L2k+JHtTTkFNRVtrXX08L3NwYW4+PGI+JHtjW2tdfTwvYj48L2xpPmApLmpvaW4oJycpfTwv',
'dWw+PC9kaXY+PC9kaXY+PC9kaXY+CiAgPGRpdiBjbGFzcz0iY2FyZCBncmlkIiBkYXRhLXc9Im1vbnRobHkiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1',
'c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48aDI+2KfZhNit2LHZg9ipICR7U0c9PT0nZGF5Jz8n2KfZhNmK2YjZhdmK2KknOlNHPT09J21vbnRoJz8n',
'2KfZhNi02YfYsdmK2KknOifYp9mE2LPZhtmI2YrYqSd9IDxzcGFuIGNsYXNzPSJtdXQiIGRpcj0ibHRyIj4ke2VzYyh5ZWFyKX08L3NwYW4+PC9oMj48L2Rp',
'dj48ZGl2IGNsYXNzPSJtb250aHMgJHtTUy5CLmxlbmd0aD4xND8nZGVuc2UnOicnfSIgc3R5bGU9ImdyaWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoJHtT',
'Uy5CLmxlbmd0aHx8MX0sbWlubWF4KDAsMWZyKSkiPiR7U1MuQi5tYXAoKGJrLGspPT5gPGRpdj48cD4ke2NzZXIubWFwKChbYSxjb2wsbl0pPT5gPGkgdGl0',
'bGU9IiR7YmsubH0gwrcgJHtufTogJHtmbXQoYVtrXSl9IiBzdHlsZT0iaGVpZ2h0OiR7YVtrXS9teCoxMDB9JTtiYWNrZ3JvdW5kOiR7Y29sfSI+PC9pPmAp',
'LmpvaW4oJycpfTwvcD4ke1NTLkIubGVuZ3RoPjMxPyhrJU1hdGguY2VpbChTUy5CLmxlbmd0aC8xNik/Jyc6ZXNjKGJrLmwuc2xpY2UoLTUpKSk6ZXNjKGJr',
'Lmwuc2xpY2UoLTIpKX08L2Rpdj5gKS5qb2luKCcnKX08L2Rpdj48ZGl2IGNsYXNzPSJsZWdlbmQiPiR7Y3Nlci5tYXAocz0+YDxzcGFuPjxpIHN0eWxlPSJi',
'YWNrZ3JvdW5kOiR7c1sxXX0iPjwvaT4ke3NbMl19PC9zcGFuPmApLmpvaW4oJycpfTwvZGl2PjwvZGl2PgogIDxkaXYgY2xhc3M9ImdyaWQgZzIiPjxkaXYg',
'Y2xhc3M9ImNhcmQiIGRhdGEtdz0idG9wIj48aDI+2KPZg9ir2LEg2KfZhNij2LXZhtin2YEg2LXYsdmB2YvYpzwvaDI+JHtoYmFycyh0b3AsJ3ZhcigtLXcx',
'KScpfTwvZGl2PgogIDxkaXYgY2xhc3M9ImNhcmQiIGRhdGEtdz0iY3JpdCI+PGgyPtij2LXZhtin2YEg2YXYs9iq2YfZhNmD2Kkg2YjYsdi12YrYr9mH2Kcg',
'2YbYp9mC2LU8L2gyPjx1bCBjbGFzcz0ibGlzdCI+JHtjcml0Lm1hcChpPT5gPGxpPjxzcGFuIHN0eWxlPSJtaW4td2lkdGg6MCI+JHtpdGVtTGluayhpLmlk',
'KX0gPGJkaT4ke2VzYyhpLm5hbWUpfTwvYmRpPjwvc3Bhbj48c3BhbiBzdHlsZT0id2hpdGUtc3BhY2U6bm93cmFwIj4ke2ZtdChhdihpLmlkLGZpbHRlcikp',
'fSAke3BpbGwoc3RhdHVzKGksZmlsdGVyKSl9PC9zcGFuPjwvbGk+YCkuam9pbignJyl8fCc8bGk+2YTYpyDYqtmI2KzYryDYo9i12YbYp9mBINmG2KfZgti1',
'2Kkg2YXZhiDYp9mE2YXYs9iq2YfZhNmD2Kk8L2xpPid9PC91bD48L2Rpdj48L2Rpdj4KICAke3BlbmRpbmcubGVuZ3RoP2A8ZGl2IGNsYXNzPSJjYXJkIiBk',
'YXRhLXc9InBlbmRpbmciPjxoMj7Yrdix2YPYp9iqINiq2K3Yqtin2Kwg2YXYsdin2KzYudipICgke3BlbmRpbmcubGVuZ3RofSk8L2gyPjx1bCBjbGFzcz0i',
'bGlzdCI+JHtwZW5kaW5nLnNsaWNlKDAsOCkubWFwKHQ9PmA8bGkgZGF0YS1maXg9IiR7ZXNjKHQuaWQpfSIgcm9sZT0iYnV0dG9uIiB0YWJpbmRleD0iMCIg',
'c3R5bGU9ImN1cnNvcjpwb2ludGVyIj48c3Bhbj4ke3RuYW1lKHQudHlwZSl9IMK3IDxiZGk+JHtlc2MoQllbdC5pdGVtXT8ubmFtZXx8dC5pdGVtKX08L2Jk',
'aT4gwrcg2KXYsNmGICR7ZXNjKHQucmVmfHwn4oCUJyl9PC9zcGFuPjxzcGFuIGNsYXNzPSJwaWxsIHdhcm4iPiR7Y2hlY2sodCl9IOKXgiDYqti52K/ZitmE',
'PC9zcGFuPjwvbGk+YCkuam9pbignJyl9PC91bD4ke3BlbmRpbmcubGVuZ3RoPjg/YDxwIGNsYXNzPSJtdXQiPtmI2YHZitmHICR7cGVuZGluZy5sZW5ndGgt',
'OH0g2K3YsdmD2Kkg2KrYp9mG2YrYqdiMINin2YHYqtit2Yog2KfZhNiz2KzZhC48L3A+YDonJ308L2Rpdj5gOicnfWA7Cn07CkFGVEVSLmRhc2g9YW5pbWF0',
'ZT0+ewogIGlmKCFhbmltYXRlfHxtYXRjaE1lZGlhKCcocHJlZmVycy1yZWR1Y2VkLW1vdGlvbjpyZWR1Y2UpJykubWF0Y2hlcylyZXR1cm47CiAgJCQoJ1tk',
'YXRhLW5dJykuZm9yRWFjaChlbD0+e2NvbnN0IG49K2VsLmRhdGFzZXQubix0MD1wZXJmb3JtYW5jZS5ub3coKTtjb25zdCBmPXQ9Pntjb25zdCBwPU1hdGgu',
'bWF4KDAsTWF0aC5taW4oMSwodC10MCkvMTEwMCkpO2VsLnRleHRDb250ZW50PWZtdChNYXRoLnJvdW5kKG4qKDEtKDEtcCkqKjMpKSk7aWYocDwxKXJlcXVl',
'c3RBbmltYXRpb25GcmFtZShmKTtlbHNlIGVsLnRleHRDb250ZW50PWZtdChuKX07cmVxdWVzdEFuaW1hdGlvbkZyYW1lKGYpfSk7Cn07CgovKiAtLS0tLS0t',
'LS0tIGl0ZW1zIC0tLS0tLS0tLS0gKi8KY29uc3QgbWF0Y2g9KGkscSk9PihpLmlkKycgJytpLmNvZGUrJyAnK2kubmFtZSsnICcraS5sb2NBKycgJytpLmxv',
'Y0IpLnRvTG93ZXJDYXNlKCkuaW5jbHVkZXMocS50b0xvd2VyQ2FzZSgpKTsKZnVuY3Rpb24gcGFnZXIobixzaXplKXtjb25zdCBwYWdlcz1NYXRoLm1heCgx',
'LE1hdGguY2VpbChuL3NpemUpKTt1aS5wYWdlPU1hdGgubWluKHVpLnBhZ2UscGFnZXMtMSk7cmV0dXJuIGA8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJn',
'aW4tdG9wOjEwcHg7YWxpZ24taXRlbXM6Y2VudGVyIj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtcGFnZT0iLTEiICR7dWkucGFnZT8nJzonZGlzYWJsZWQn',
'fT7Yp9mE2LPYp9io2YI8L2J1dHRvbj48c3BhbiBjbGFzcz0ibXV0Ij7YtdmB2K3YqSAke3VpLnBhZ2UrMX0g2YXZhiAke3BhZ2VzfSDCtyAke259INmG2KrZ',
'itis2Kk8L3NwYW4+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXBhZ2U9IjEiICR7dWkucGFnZTxwYWdlcy0xPycnOidkaXNhYmxlZCd9Ptin2YTYqtin2YTZ',
'ijwvYnV0dG9uPjwvZGl2PmB9CmZ1bmN0aW9uIGl0ZW1zVGFibGUoKXsKICBjb25zdCBMPUlURU1TLmZpbHRlcihpPT5tYXRjaChpLHVpLnEpJiYoIXVpLnN0',
'YXR1c3x8c3RhdHVzKGkpPT09dWkuc3RhdHVzKSkscGc9cGFnZXIoTC5sZW5ndGgsMzApOwogIHJldHVybiB0YWJsZShbJ9in2YTZg9mI2K8nLCfYp9mE2YjY',
'tdmBJywn2KfZhNmI2K3Yr9ipJywnQUJFU08nLCdBRVNPJywn2KfZhNil2KzZhdin2YTZiicsJ9in2YTZhdmI2YLYuSBBQkVTTyAvIEFFU08nLCfYp9mE2K3Y',
'p9mE2KknXSxMLnNsaWNlKHVpLnBhZ2UqMzAsdWkucGFnZSozMCszMCkubWFwKGk9PmA8dHI+PHRkPiR7aXRlbUxpbmsoaS5pZCl9PC90ZD48dGQgY2xhc3M9',
'IndyYXAiPjxiZGk+JHtlc2MoaS5uYW1lKX08L2JkaT48L3RkPjx0ZD4ke2VzYyhpLnVuaXQpfTwvdGQ+PHRkPiR7Zm10KGF2KGkuaWQsJ0FCRVNPJykpfTwv',
'dGQ+PHRkPiR7Zm10KGF2KGkuaWQsJ0FFU08nKSl9PC90ZD48dGQ+PGI+JHtmbXQoYXYoaS5pZCkpfTwvYj48L3RkPjx0ZD48YmRpPiR7ZXNjKGkubG9jQXx8',
'J+KAlCcpfTwvYmRpPiAvIDxiZGk+JHtlc2MoaS5sb2NCfHwn4oCUJyl9PC9iZGk+PC90ZD48dGQ+JHtwaWxsKHN0YXR1cyhpKSl9PC90ZD48L3RyPmApLmpv',
'aW4oJycpLCfZhNinINiq2YjYrNivINij2LXZhtin2YEg2YXYt9in2KjZgtipJykrcGc7Cn0KVklFV1MuaXRlbXM9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48',
'ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEwcHgiPjxsYWJlbD7YqNit2Ksg2KjYp9mE2YPZiNivINij2Ygg2KfZhNmI2LXZgSDYo9mI',
'INin2YTZhdmI2YLYuTxpbnB1dCBpZD0icSIgdmFsdWU9IiR7ZXNjKHVpLnEpfSI+PC9sYWJlbD48bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDE3MHB4Ij7Yp9mE',
'2K3Yp9mE2Kk8c2VsZWN0IGlkPSJzdGF0dXMiPjxvcHRpb24gdmFsdWU9IiI+2KfZhNmD2YQ8L29wdGlvbj4ke09iamVjdC5lbnRyaWVzKFNOQU1FKS5tYXAo',
'KFtrLHZdKT0+YDxvcHRpb24gdmFsdWU9IiR7a30iICR7dWkuc3RhdHVzPT09az8nc2VsZWN0ZWQnOicnfT4ke3Z9PC9vcHRpb24+YCkuam9pbignJyl9PC9z',
'ZWxlY3Q+PC9sYWJlbD4ke0dTPycnOic8YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBkYXRhLWFjdD0ibmV3aXRlbSI+KyDYtdmG2YEg2KzYr9mK2K88L2J1dHRv',
'bj4nfTxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNzdlN0b2NrIj7Yqti12K/ZitixINin2YTYo9ix2LXYr9ipPC9idXR0b24+PC9kaXY+PGRpdiBp',
'ZD0ibGlzdCI+JHtpdGVtc1RhYmxlKCl9PC9kaXY+PC9kaXY+YDsKZnVuY3Rpb24gc2hvd0l0ZW0oaWQpewogIGNvbnN0IGk9QllbaWRdO2lmKCFpKXJldHVy',
'bjtjb25zdCBoPW1vdmVzKCkuZmlsdGVyKG09Pm0uaXRlbT09PWlkKS5zb3J0KChhLGIpPT5iLmRhdGUubG9jYWxlQ29tcGFyZShhLmRhdGUpKS5zbGljZSgw',
'LDMwKTsKICAkKCcjZGxnJykuaW5uZXJIVE1MPWA8aDI+PGJkaT4ke2VzYyhpLm5hbWUpfTwvYmRpPjwvaDI+PHAgY2xhc3M9Im11dCIgZGlyPSJsdHIiPiR7',
'ZXNjKGkuaWQpfSDCtyAke2VzYyhpLmNvZGUpfSDCtyAke2VzYyhpLnVuaXQpfTwvcD4ke3RhYmxlKFsn2KfZhNmF2K7YstmGJywn2YXYqtin2K0nLCfZgdit',
'2LUnLCfYpdi12YTYp9itJywn2KrYp9mE2YEnLCfYp9mE2YXZiNmC2LknXSxXSC5tYXAodz0+e2NvbnN0IHM9U1RbaWQrJ3wnK3ddO3JldHVybiBgPHRyPjx0',
'ZD4ke3d9PC90ZD48dGQ+PGI+JHtmbXQocy5hdil9PC9iPjwvdGQ+PHRkPiR7Zm10KHMuaW5zcCl9PC90ZD48dGQ+JHtmbXQocy5yZXApfTwvdGQ+PHRkPiR7',
'Zm10KHMuZGFtKX08L3RkPjx0ZD48YmRpPiR7ZXNjKHc9PT0nQUJFU08nP2kubG9jQTppLmxvY0IpfTwvYmRpPjwvdGQ+PC90cj5gfSkuam9pbignJykpfTxk',
'aXYgY2xhc3M9InJvdyIgc3R5bGU9Im1hcmdpbjoxMHB4IDAiPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJ0eGZvciIgZGF0YS1pZD0iJHtl',
'c2MoaWQpfSI+2KrYs9is2YrZhCDYrdix2YPYqTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImVkaXRpdGVtIiBkYXRhLWlkPSIke2Vz',
'YyhpZCl9Ij7Yqti52K/ZitmEINin2YTYtdmG2YE8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjbG9zZSI+2KXYutmE2KfZgjwvYnV0',
'dG9uPjwvZGl2PjxoMj7Yotiu2LEg2KfZhNit2LHZg9in2Ko8L2gyPiR7dGFibGUoWyfYp9mE2KrYp9ix2YrYricsJ9in2YTYrdix2YPYqScsJ9in2YTZhdiu',
'2LLZhicsJ9in2YTZg9mF2YrYqScsJ9in2YTZhdmI2YLYuScsJ9in2YTYs9mK2LHZitin2YQnXSxoLm1hcChtPT5gPHRyPjx0ZD4ke2VzYyhtLmRhdGUpfTwv',
'dGQ+PHRkPiR7dG5hbWUobS50eXBlKX08L3RkPjx0ZD4ke2VzYyhtLndoKX08L3RkPjx0ZD4ke2ZtdChtLnF0eSl9PC90ZD48dGQ+JHtlc2MobS5sb2MpfTwv',
'dGQ+PHRkPiR7ZXNjKG0uc2VyaWFsKX08L3RkPjwvdHI+YCkuam9pbignJyksJ9mE2Kcg2KrZiNis2K8g2K3YsdmD2KfYqiDZhNmH2LDYpyDYp9mE2LXZhtmB',
'Jyl9YDsKICBpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dNb2RhbCgpOwp9CmNvbnN0IGZpZWxkPShrLGwsdix0eXBlPSd0ZXh0JyxleHRyYT0n',
'Jyk9PmA8bGFiZWw+JHtsfTxpbnB1dCBuYW1lPSIke2t9IiB0eXBlPSIke3R5cGV9IiB2YWx1ZT0iJHtlc2Modj8/JycpfSIgJHtleHRyYX0+PC9sYWJlbD5g',
'OwpmdW5jdGlvbiBpdGVtRm9ybShpKXsKICBjb25zdCBpZD1pPy5pZHx8U3RyaW5nKE1hdGgubWF4KDAsLi4uSVRFTVMubWFwKHg9PnBhcnNlSW50KHguaWQp',
'fHwwKSkrMSkucGFkU3RhcnQoNSwnMCcpOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxmb3JtIGlkPSJpdGVtRm9ybSIgZGF0YS1pZD0iJHtlc2MoaWQpfSIg',
'ZGF0YS1uZXc9IiR7aT8nJzoxfSI+PGgyPiR7aT8n2KrYudiv2YrZhCDYtdmG2YEnOifYtdmG2YEg2KzYr9mK2K8nfSA8c3BhbiBjbGFzcz0icGlsbCIgZGly',
'PSJsdHIiPiR7ZXNjKGlkKX08L3NwYW4+PC9oMj48ZGl2IGNsYXNzPSJmb3JtIj4ke2ZpZWxkKCdjb2RlJywn2YPZiNivINin2YTYtdmG2YEnLGk/LmNvZGUs',
'J3RleHQnLCdyZXF1aXJlZCBkaXI9Imx0ciInKX0ke2ZpZWxkKCduYW1lJywn2KfZhNmI2LXZgScsaT8ubmFtZSwndGV4dCcsJ3JlcXVpcmVkJyl9JHtmaWVs',
'ZCgndW5pdCcsJ9in2YTZiNit2K/YqScsaT8udW5pdD8/J1BDJyl9JHtmaWVsZCgnbWluJywn2KfZhNit2K8g2KfZhNij2K/ZhtmJICjZgdin2LHYuiA9IDUp',
'JyxpPy5taW4sJ251bWJlcicsJ21pbj0iMCIgc3RlcD0iYW55IicpfSR7ZmllbGQoJ2xvY0EnLCfYp9mE2YXZiNmC2Lkg2YHZiiBBQkVTTycsaT8ubG9jQSl9',
'JHtmaWVsZCgnbG9jQicsJ9in2YTZhdmI2YLYuSDZgdmKIEFFU08nLGk/LmxvY0IpfSR7aT8nJzpmaWVsZCgnb3BlbkEnLCfYsdi12YrYryBBQkVTTycsMCwn',
'bnVtYmVyJywnbWluPSIwIiBzdGVwPSJhbnkiJykrZmllbGQoJ29wZW5CJywn2LHYtdmK2K8gQUVTTycsMCwnbnVtYmVyJywnbWluPSIwIiBzdGVwPSJhbnki',
'Jyl9PC9kaXY+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDoxMnB4Ij48YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7YrdmB2Lg8L2J1dHRvbj48',
'YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7YpdmE2LrYp9ihPC9idXR0b24+PC9kaXY+PC9mb3JtPmA7CiAgaWYo',
'ISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsKfQoKLyogLS0tLS0tLS0tLSBuZXcgdHJhbnNhY3Rpb24gLS0tLS0tLS0tLSAqLwpjb25z',
'dCBwZXJzb249KGssbCx0ZWFtLHNlbCk9PmA8bGFiZWw+JHtsfTxzZWxlY3QgbmFtZT0iJHtrfSI+PG9wdGlvbiB2YWx1ZT0iIj7Yp9iu2KrYsTwvb3B0aW9u',
'PiR7QkFTRS5wZW9wbGUuZmlsdGVyKHA9PnBbM109PT10ZWFtKS5tYXAocD0+YDxvcHRpb24gJHtzZWw9PT1wWzFdPydzZWxlY3RlZCc6Jyd9PiR7ZXNjKHBb',
'MV0pfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+YDsKY29uc3QgaXRlbUxpc3Q9KCk9PmA8ZGF0YWxpc3QgaWQ9ImFsbEl0ZW1zIj4k',
'e0lURU1TLm1hcChpPT5gPG9wdGlvbiB2YWx1ZT0iJHtlc2MoaS5pZCl9Ij4ke2VzYyhpLmNvZGUpfSB8ICR7ZXNjKGkubmFtZSl9PC9vcHRpb24+YCkuam9p',
'bignJyl9PC9kYXRhbGlzdD5gOwpmdW5jdGlvbiBmaW5kSXRlbSh0KXtjb25zdCBzPVN0cmluZyh0KS50cmltKCk7aWYoIXMpcmV0dXJuIG51bGw7Y29uc3Qg',
'cD1zLnNwbGl0KCd8Jyk7Y29uc3Qgaz0oL15CRU5CQU5cfC9pLnRlc3Qocyk/cFtwLmxlbmd0aC0xXTpwWzBdKS50cmltKCkudG9Mb3dlckNhc2UoKTtyZXR1',
'cm4gQllba118fEJZW2sucGFkU3RhcnQoNSwnMCcpXXx8SVRFTVMuZmluZChpPT5pLmNvZGUudG9Mb3dlckNhc2UoKT09PWspfHxudWxsfQpmdW5jdGlvbiBo',
'aW50KCl7Y29uc3QgZj0kKCcjdHhGb3JtJyk7aWYoIWYpcmV0dXJuO2NvbnN0IGk9ZmluZEl0ZW0oZi5lbGVtZW50cy5za3UudmFsdWUpO3VpLnR4SXRlbT1m',
'LmVsZW1lbnRzLnNrdS52YWx1ZTskKCcjaGludCcpLmlubmVySFRNTD1pP2A8Yj48YmRpPiR7ZXNjKGkubmFtZSl9PC9iZGk+PC9iPiDCtyDYp9mE2YXYqtin',
'2K06IEFCRVNPIDxiPiR7Zm10KGF2KGkuaWQsJ0FCRVNPJykpfTwvYj4gwrcgQUVTTyA8Yj4ke2ZtdChhdihpLmlkLCdBRVNPJykpfTwvYj4gJHtlc2MoaS51',
'bml0KX1gOihmLmVsZW1lbnRzLnNrdS52YWx1ZT8n2YTYpyDZitmI2KzYryDYtdmG2YEg2KjZh9iw2Kcg2KfZhNix2YLZhSDYo9mIINin2YTZg9mI2K8nOifY',
'p9mD2KrYqCDYsdmC2YUg2KfZhNi12YbZgSDYo9mIINin2YTZg9mI2K8g2KPZiCDYrNiy2KEg2YXZhiDYp9mE2YjYtdmBINmI2KfYrtiq2LEnKX0KVklFV1Mu',
'bW92ZT0oKT0+ewogIGNvbnN0IHQ9dWkudHhUeXBlLHg9dD09PSdUcmFuc2Zlcic7CiAgcmV0dXJuIGA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNzPSJy',
'b3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEycHgiPiR7WydJc3N1ZScsJ1JlY2VpcHQnLCdUcmFuc2ZlcicsJ1JldHVybiB0byBTdG9jaycsJ0RhbWFnZWQg',
'UmV0dXJuJ10ubWFwKGs9PmA8YnV0dG9uIGNsYXNzPSJidG4gJHt0PT09az8nb24nOicnfSIgZGF0YS10dD0iJHtrfSI+JHt0bmFtZShrKX08L2J1dHRvbj5g',
'KS5qb2luKCcnKX08bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDIxMHB4Ij7Yo9mG2YjYp9i5INij2K7YsdmJPHNlbGVjdCBpZD0ibW9yZVR5cGUiPjxvcHRpb24g',
'dmFsdWU9IiI+2KfYrtiq2LE8L29wdGlvbj4ke09iamVjdC5rZXlzKFRZUEVTKS5maWx0ZXIoaz0+IVsnSXNzdWUnLCdSZWNlaXB0JywnVHJhbnNmZXInLCdS',
'ZXR1cm4gdG8gU3RvY2snLCdEYW1hZ2VkIFJldHVybicsJ1RyYW5zZmVyIE91dCcsJ1RyYW5zZmVyIEluJ10uaW5jbHVkZXMoaykpLm1hcChrPT5gPG9wdGlv',
'biB2YWx1ZT0iJHtrfSIgJHt0PT09az8nc2VsZWN0ZWQnOicnfT4ke3RuYW1lKGspfTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PC9k',
'aXY+CiAgPGZvcm0gaWQ9InR4Rm9ybSI+PGgyPiR7dG5hbWUodCl9PC9oMj48ZGl2IGNsYXNzPSJmb3JtIj48bGFiZWw+2KfZhNi12YbZgTxpbnB1dCBuYW1l',
'PSJza3UiIGxpc3Q9ImFsbEl0ZW1zIiB2YWx1ZT0iJHtlc2ModWkudHhJdGVtKX0iIHJlcXVpcmVkIGF1dG9jb21wbGV0ZT0ib2ZmIj48L2xhYmVsPjxsYWJl',
'bD4ke3g/J9mF2YYg2YXYrtiy2YYnOifYp9mE2YXYrtiy2YYnfSR7d2hTZWwoJ3doJyx1aS50eFdoKX08L2xhYmVsPiR7ZmllbGQoJ3F0eScsJ9in2YTZg9mF',
'2YrYqScsJycsJ251bWJlcicsJ21pbj0iMC4wMSIgc3RlcD0iYW55IiByZXF1aXJlZCcpfSR7ZmllbGQoJ2RhdGUnLCfYp9mE2KrYp9ix2YrYricsdG9kYXko',
'KSwnZGF0ZScsJ3JlcXVpcmVkIG1pbj0iMjAyNi0xMi0wMSIgbWF4PSInK3RvZGF5KCkrJyInKX0ke2ZpZWxkKCdyZWYnLCfYsdmC2YUg2KXYsNmGINin2YTY',
'tdix2YEnLCcnLCd0ZXh0Jyx0PT09J0lzc3VlJ3x8eD8ncmVxdWlyZWQnOicnKX0ke3BlcnNvbigncmVjdicsJ9in2YTZhdiz2KrZhNmFJywnRWxlY3RyaWNh',
'bCBUZWFtJyl9JHtwZXJzb24oJ2hhbmQnLCfYp9mE2YXZj9iz2YTZkNmR2YUnLCdXYXJlaG91c2UgVGVhbScsdWkud2hvKX08bGFiZWw+2K3Yp9mE2Kkg2KfZ',
'hNi12YbZgTxzZWxlY3QgbmFtZT0iY29uZCI+PG9wdGlvbiB2YWx1ZT0iIj7Yp9iu2KrYsTwvb3B0aW9uPiR7Q09ORFMubWFwKGM9PmA8b3B0aW9uPiR7Y308',
'L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPiR7ZmllbGQoJ3NlcmlhbCcsJ9in2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZiicsJycpfSR7',
'ZmllbGQoJ2xvYycsJ9in2YTZhdmI2YLYuSAvINin2YTZiNis2YfYqScsJycpfSR7ZmllbGQoJ25vdGVzJywn2YXZhNin2K3YuNin2KonLCcnKX08L2Rpdj4K',
'ICA8cCBjbGFzcz0ibXV0IiBzdHlsZT0ibWFyZ2luOjEycHggMCI+2KjYudivINiq2LPYrNmK2YQg2KfZhNit2LHZg9ip2Iwg2YrYudiq2YXYr9mH2Kcg2KPZ',
'hdmK2YYg2KfZhNmF2K7YstmGINir2YUg2YXYs9iq2YTZhSDYp9mE2YPZh9ix2KjYp9ihINmD2YTZjCDYqNit2LPYp9io2Ycg2KPZiCDYqNix2YLZhSBQSU4g',
'2KfZhNiu2KfYtSDYqNmHLiDZhNinINiq2Y/Ys9is2ZHZjtmEINin2YTYqtmI2YLZiti52KfYqiDYudmG2K8g2KXZhti02KfYoSDYp9mE2K3YsdmD2KkuPC9w',
'PjxwIGlkPSJoaW50IiBjbGFzcz0ibXV0Ij48L3A+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2KrYs9is2YrZhCDYp9mE2K3YsdmD2Kk8L2J1dHRvbj48L2Zv',
'cm0+JHtpdGVtTGlzdCgpfTwvZGl2PmA7Cn07CkFGVEVSLm1vdmU9aGludDsKCi8qIC0tLS0tLS0tLS0gc2NhbiAmIGNvdW50IC0tLS0tLS0tLS0gKi8KVklF',
'V1MuY291bnQ9KCk9PnsKICBjb25zdCBpPXVpLmN1ciYmQllbdWkuY3VyXSxyb3dzPU9iamVjdC5lbnRyaWVzKHVpLmRvbmUpLm1hcCgoW2ssZF0pPT5gPHRy',
'Pjx0ZD4ke2l0ZW1MaW5rKGsuc3BsaXQoJ3wnKVswXSl9PC90ZD48dGQ+JHtrLnNwbGl0KCd8JylbMV19PC90ZD48dGQ+JHtmbXQoZC5zeXMpfTwvdGQ+PHRk',
'PiR7Zm10KGQuYWN0KX08L3RkPjx0ZD48c3BhbiBjbGFzcz0icGlsbCAke2QuYWN0LWQuc3lzPydsb3cnOidvayd9IiBkaXI9Imx0ciI+JHtkLmFjdD5kLnN5',
'cz8nKyc6Jyd9JHtmbXQoZC5hY3QtZC5zeXMpfTwvc3Bhbj48L3RkPjwvdHI+YCkuam9pbignJyk7CiAgcmV0dXJuIGA8ZGl2IGNsYXNzPSJncmlkIGcyIj48',
'ZGl2IGNsYXNzPSJjYXJkIj48bGFiZWw+2KfZhNmF2K7YstmGJHt3aFNlbCgnY3doJyx1aS5jd2gpfTwvbGFiZWw+CiAgPGRpdiBjbGFzcz0ic2NhbmJveCIg',
'c3R5bGU9Im1hcmdpbjoxMHB4IDAiPjx2aWRlbyBpZD0idmlkZW8iIHBsYXlzaW5saW5lIG11dGVkIGhpZGRlbj48L3ZpZGVvPjxkaXYgaWQ9ImNhbU1zZyI+',
'2LXZiNmR2LEg2YXZhNi12YIgUVIg2KfZhNiu2KfYtSDYqNin2YTYtdmG2YE8L2Rpdj48L2Rpdj4KICA8ZGl2IGNsYXNzPSJyb3ciPjxsYWJlbCBjbGFzcz0i',
'YnRuIHByaSIgc3R5bGU9ImZsZXg6MTt0ZXh0LWFsaWduOmNlbnRlcjtmb250LXNpemU6MTRweDtjb2xvcjp2YXIoLS1hY2NmZykiPvCfk7cg2LXZiNmR2LEg',
'2YPZiNivIFFSPGlucHV0IGlkPSJzaG90IiB0eXBlPSJmaWxlIiBhY2NlcHQ9ImltYWdlLyoiIGNhcHR1cmU9ImVudmlyb25tZW50IiBoaWRkZW4+PC9sYWJl',
'bD4ke29ubGluZT8nJzonPGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2FtIj7Zg9in2YXZitix2Kcg2YXYqNin2LTYsdipPC9idXR0b24+J308L2Rp',
'dj4KICA8Zm9ybSBpZD0iY29kZUZvcm0iIGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tdG9wOjhweCI+PGxhYmVsPtij2Ygg2KfZg9iq2Kgg2KfZhNix2YLZ',
'hSAvINin2YTZg9mI2K/YjCDYo9mIINin2LPYqtiu2K/ZhSDZgtin2LHYpiDYp9mE2KjYp9ix2YPZiNivPGlucHV0IGlkPSJjb2RlIiBsaXN0PSJhbGxJdGVt',
'cyIgYXV0b2NvbXBsZXRlPSJvZmYiPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0iYnRuIj7YqNit2Ks8L2J1dHRvbj48L2Zvcm0+JHtpdGVtTGlzdCgpfTwvZGl2',
'PgogIDxkaXYgY2xhc3M9ImNhcmQiPiR7aT9gPGgyPjxiZGk+JHtlc2MoaS5uYW1lKX08L2JkaT48L2gyPjxwIGNsYXNzPSJtdXQiIGRpcj0ibHRyIj4ke2Vz',
'YyhpLmlkKX0gwrcgJHtlc2MoaS5jb2RlKX08L3A+PHA+2KfZhNmF2YjZgti5OiA8YmRpPiR7ZXNjKCh1aS5jd2g9PT0nQUJFU08nP2kubG9jQTppLmxvY0Ip',
'fHwn2LrZitixINmF2LPYrNmEJyl9PC9iZGk+PGJyPtix2LXZitivINin2YTZhti42KfZhSDZgdmKICR7dWkuY3dofTogPGIgc3R5bGU9ImZvbnQtc2l6ZToy',
'NnB4Ij4ke2ZtdChhdihpLmlkLHVpLmN3aCkpfTwvYj4gJHtlc2MoaS51bml0KX08L3A+PGZvcm0gaWQ9ImNvdW50Rm9ybSIgY2xhc3M9ImZvcm0iIGRhdGEt',
'c3lzPSIke2F2KGkuaWQsdWkuY3doKX0iPiR7ZmllbGQoJ2FjdHVhbCcsJ9in2YTYudiv2K8g2KfZhNmB2LnZhNmKJywnJywnbnVtYmVyJywnbWluPSIwIiBz',
'dGVwPSJhbnkiIHJlcXVpcmVkIGlucHV0bW9kZT0iZGVjaW1hbCInKX0ke3BlcnNvbignd2hvJywn2KfZhNmC2KfYptmFINio2KfZhNis2LHYrycsJ1dhcmVo',
'b3VzZSBUZWFtJyx1aS53aG8pfTxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtin2LnYqtmF2KfYryDYp9mE2KzYsdivPC9idXR0b24+PC9mb3JtPjxkaXYgY2xh',
'c3M9InJvdyIgc3R5bGU9Im1hcmdpbi10b3A6MTBweCI+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idHhmb3IiIGRhdGEtaWQ9IiR7ZXNjKGkuaWQp',
'fSI+2LXYsdmBINij2Ygg2KfYs9iq2YTYp9mFINmH2LDYpyDYp9mE2LXZhtmBPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWl0ZW09IiR7ZXNj',
'KGkuaWQpfSI+2KrZgdin2LXZitmE2Yc8L2J1dHRvbj48L2Rpdj5gOic8aDI+2KfZhNi12YbZgSDYp9mE2YXZhdiz2YjYrTwvaDI+PHAgY2xhc3M9Im11dCI+',
'2KfZhdiz2K0g2YPZiNivINin2YTYtdmG2YEg2YTZiti42YfYsSDYsdi12YrYr9mHINmI2YXZiNmC2LnZh9iMINir2YUg2LPYrNmR2YQg2KfZhNi52K/YryDY',
'p9mE2YHYudmE2YouPC9wPid9PC9kaXY+PC9kaXY+CiAgPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ianVzdGlmeS1jb250ZW50',
'OnNwYWNlLWJldHdlZW4iPjxoMj7YrNmE2LPYqSDYp9mE2KzYsdivICgke09iamVjdC5rZXlzKHVpLmRvbmUpLmxlbmd0aH0pPC9oMj48YnV0dG9uIGNsYXNz',
'PSJidG4iIGRhdGEtYWN0PSJyZXNldCI+2KjYr9ihINis2YTYs9ipINis2K/Zitiv2Kk8L2J1dHRvbj48L2Rpdj4ke3RhYmxlKFsn2KfZhNi12YbZgScsJ9in',
'2YTZhdiu2LLZhicsJ9in2YTZhti42KfZhScsJ9in2YTZgdi52YTZiicsJ9in2YTZgdix2YInXSxyb3dzLCfZhNmFINmK2KrZhSDYrNix2K8g2KPZiiDYtdmG',
'2YEg2KjYudivJyl9PC9kaXY+YDsKfTsKZnVuY3Rpb24gZm91bmQodCl7ZGlydHk9ZmFsc2U7aWYoL15CRU5CQU5cfFRPT0xcfC9pLnRlc3QoU3RyaW5nKHQp',
'LnRyaW0oKSl8fCgvXlQtXGQrJC9pLnRlc3QoU3RyaW5nKHQpLnRyaW0oKSkmJmV4dHJhLnRjYXQuc29tZSh1PT51Lm5vLnRvTG93ZXJDYXNlKCk9PT1TdHJp',
'bmcodCkudHJpbSgpLnRvTG93ZXJDYXNlKCkpKSl7dGNGb3VuZCh0KTtyZXR1cm59Y29uc3QgaT1maW5kSXRlbSh0KTtpZighaSl7dG9hc3QoJ9mE2Kcg2YrZ',
'iNis2K8g2LXZhtmBINio2KfZhNmD2YjYryAnK1N0cmluZyh0KS5zbGljZSgwLDQwKSk7cmV0dXJufXN0b3BDYW0oKTt1aS5jdXI9aS5pZDtuYXZpZ2F0b3Iu',
'dmlicmF0ZT8uKDgwKTtyZW5kZXIoKTskKCcjYWN0dWFsLFtuYW1lPWFjdHVhbF0nKT8uZm9jdXMoKX0KZnVuY3Rpb24gc3RvcENhbSgpe3N0cmVhbT8uZ2V0',
'VHJhY2tzKCkuZm9yRWFjaCh0PT50LnN0b3AoKSk7c3RyZWFtPW51bGx9CmNvbnN0IGN2PWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2NhbnZhcycpLGN4PWN2',
'LmdldENvbnRleHQoJzJkJyx7d2lsbFJlYWRGcmVxdWVudGx5OnRydWV9KTsKZnVuY3Rpb24gZGVjb2RlKHNyYyx3LGgsbWF4KXtjb25zdCBrPU1hdGgubWlu',
'KDEsbWF4L01hdGgubWF4KHcsaCkpO2N2LndpZHRoPXcqa3wwO2N2LmhlaWdodD1oKmt8MDtjeC5kcmF3SW1hZ2Uoc3JjLDAsMCxjdi53aWR0aCxjdi5oZWln',
'aHQpO2NvbnN0IGQ9Y3guZ2V0SW1hZ2VEYXRhKDAsMCxjdi53aWR0aCxjdi5oZWlnaHQpO3JldHVybiB3aW5kb3cuanNRUj9qc1FSKGQuZGF0YSxkLndpZHRo',
'LGQuaGVpZ2h0KT8uZGF0YTpudWxsfQphc3luYyBmdW5jdGlvbiBzdGFydENhbSgpewogIHRyeXtzdHJlYW09YXdhaXQgbmF2aWdhdG9yLm1lZGlhRGV2aWNl',
'cy5nZXRVc2VyTWVkaWEoe3ZpZGVvOntmYWNpbmdNb2RlOidlbnZpcm9ubWVudCd9fSk7Y29uc3Qgdj0kKCcjdmlkZW8nKTt2LnNyY09iamVjdD1zdHJlYW07',
'di5oaWRkZW49ZmFsc2U7JCgnI2NhbU1zZycpLmhpZGRlbj10cnVlO2F3YWl0IHYucGxheSgpOwogICAgY29uc3QgdGljaz0oKT0+e2lmKCFzdHJlYW18fCF2',
'LmlzQ29ubmVjdGVkKXJldHVybiBzdG9wQ2FtKCk7aWYodi52aWRlb1dpZHRoKXtjb25zdCB0PWRlY29kZSh2LHYudmlkZW9XaWR0aCx2LnZpZGVvSGVpZ2h0',
'LDgwMCk7aWYodClyZXR1cm4gZm91bmQodCl9cmVxdWVzdEFuaW1hdGlvbkZyYW1lKHRpY2spfTt0aWNrKCk7CiAgfWNhdGNoKGUpe2NvbnN0IG09JCgnI2Nh',
'bU1zZycpO2lmKG0pbS50ZXh0Q29udGVudD0n2KfZhNmD2KfZhdmK2LHYpyDYp9mE2YXYqNin2LTYsdipINi62YrYsSDZhdiq2KfYrdipINmH2YbYpy4g2KfY',
's9iq2K7Yr9mFINiy2LEgwqvYtdmI2ZHYsSDZg9mI2K8gUVLCuy4nfQp9CmZ1bmN0aW9uIHNob3QoZmlsZSl7Y29uc3QgaW1nPW5ldyBJbWFnZSgpLHVybD1V',
'UkwuY3JlYXRlT2JqZWN0VVJMKGZpbGUpO2ltZy5vbmxvYWQ9KCk9Pntjb25zdCB0PWRlY29kZShpbWcsaW1nLndpZHRoLGltZy5oZWlnaHQsMTQwMCl8fGRl',
'Y29kZShpbWcsaW1nLndpZHRoLGltZy5oZWlnaHQsNzAwKTtVUkwucmV2b2tlT2JqZWN0VVJMKHVybCk7dD9mb3VuZCh0KTp0b2FzdCgn2YTZhSDYo9iq2LnY',
'sdmBINi52YTZiSDYp9mE2YPZiNivLiDZgtix2ZHYqCDYp9mE2YPYp9mF2YrYsdinINmI2LXZiNmR2LEg2YHZiiDYpdi22KfYodipINij2YjYttitJyl9O2lt',
'Zy5vbmVycm9yPSgpPT50b2FzdCgn2KrYudiw2LEg2YHYqtitINin2YTYtdmI2LHYqScpO2ltZy5zcmM9dXJsfQoKLyogLS0tLS0tLS0tLSBzdG9jayBzdGF0',
'dXMsIGxvZywgcmVwb3J0LCB0b29scyAtLS0tLS0tLS0tICovCmZ1bmN0aW9uIHN0b2NrVGFibGUoKXsKICBjb25zdCBMPVtdO2Zvcihjb25zdCBpIG9mIElU',
'RU1TKWlmKG1hdGNoKGksdWkucSkpZm9yKGNvbnN0IHcgb2YgV0gpe2lmKGZpbHRlciYmdyE9PWZpbHRlciljb250aW51ZTtjb25zdCBzPVNUW2kuaWQrJ3wn',
'K3ddO2lmKHVpLnN0YXR1cz9zdGF0dXMoaSx3KT09PXVpLnN0YXR1czp0cnVlKUwucHVzaChbaSx3LHNdKX0KICBjb25zdCBwZz1wYWdlcihMLmxlbmd0aCw0',
'MCk7CiAgcmV0dXJuIHRhYmxlKFsn2KfZhNmD2YjYrycsJ9in2YTZiNi12YEnLCfYp9mE2YXYrtiy2YYnLCfZhdiq2KfYrScsJ9iq2K3YqiDYp9mE2YHYrdi1',
'Jywn2KrYrdiqINin2YTYpdi12YTYp9itJywn2KrYp9mE2YEnLCfYpdis2YXYp9mE2Yog2YHYudmE2YonLCfYp9mE2K3Yp9mE2KknXSxMLnNsaWNlKHVpLnBh',
'Z2UqNDAsdWkucGFnZSo0MCs0MCkubWFwKChbaSx3LHNdKT0+YDx0cj48dGQ+JHtpdGVtTGluayhpLmlkKX08L3RkPjx0ZCBjbGFzcz0id3JhcCI+PGJkaT4k',
'e2VzYyhpLm5hbWUpfTwvYmRpPjwvdGQ+PHRkPiR7d308L3RkPjx0ZD48Yj4ke2ZtdChzLmF2KX08L2I+PC90ZD48dGQ+JHtmbXQocy5pbnNwKX08L3RkPjx0',
'ZD4ke2ZtdChzLnJlcCl9PC90ZD48dGQ+JHtmbXQocy5kYW0pfTwvdGQ+PHRkPiR7Zm10KHMuYXYrcy5pbnNwK3MucmVwK3MuZGFtKX08L3RkPjx0ZD4ke3Bp',
'bGwoc3RhdHVzKGksdykpfTwvdGQ+PC90cj5gKS5qb2luKCcnKSkrcGc7Cn0KVklFV1Muc3RvY2s9KCk9PmA8ZGl2IGNsYXNzPSJjYXJkIj48ZGl2IGNsYXNz',
'PSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEwcHgiPjxsYWJlbD7YqNit2Ks8aW5wdXQgaWQ9InEiIHZhbHVlPSIke2VzYyh1aS5xKX0iPjwvbGFiZWw+',
'PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxNTBweCI+2KfZhNmF2K7YstmGJHt3aFNlbCgnZmlsdGVyJyxmaWx0ZXIsdHJ1ZSl9PC9sYWJlbD48bGFiZWwgc3R5',
'bGU9ImZsZXg6MCAxIDE1MHB4Ij7Yp9mE2K3Yp9mE2Kk8c2VsZWN0IGlkPSJzdGF0dXMiPjxvcHRpb24gdmFsdWU9IiI+2KfZhNmD2YQ8L29wdGlvbj4ke09i',
'amVjdC5lbnRyaWVzKFNOQU1FKS5tYXAoKFtrLHZdKT0+YDxvcHRpb24gdmFsdWU9IiR7a30iICR7dWkuc3RhdHVzPT09az8nc2VsZWN0ZWQnOicnfT4ke3Z9',
'PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD48L2Rpdj48ZGl2IGlkPSJsaXN0Ij4ke3N0b2NrVGFibGUoKX08L2Rpdj48L2Rpdj5gOwpm',
'dW5jdGlvbiBsb2dUYWJsZSgpewogIGNvbnN0IHE9dWkuaGlzdFEudG9Mb3dlckNhc2UoKSxMPVsuLi5UWCwuLi5oaXN0LnNsaWNlKCkucmV2ZXJzZSgpLC4u',
'LlBBU1Quc2xpY2UoKS5yZXZlcnNlKCldLmZpbHRlcihtPT4hcXx8W20uZGF0ZSx0bmFtZShtLnR5cGUpLG0udHlwZSxtLndoLG0uaXRlbSxCWVttLml0ZW1d',
'Py5jb2RlLEJZW20uaXRlbV0/Lm5hbWUsbS5yZWYsbS5yZWN2LG0ubG9jLG0uc2VyaWFsXS5qb2luKCcgJykudG9Mb3dlckNhc2UoKS5pbmNsdWRlcyhxKSks',
'cGc9cGFnZXIoTC5sZW5ndGgsNDApOwogIHJldHVybiB0YWJsZShbJ9in2YTYqtin2LHZitiuJywn2KfZhNit2LHZg9ipJywn2KfZhNmF2K7YstmGJywn2KfZ',
'hNi12YbZgScsJ9in2YTZiNi12YEnLCfYp9mE2YPZhdmK2KknLCfYsdmC2YUg2KfZhNil2LDZhicsJ9in2YTZhdiz2KrZhNmFJywn2KfZhNmF2YjZgti5Jywn',
'2KfZhNiz2YrYsdmK2KfZhCcsJ9iz2KzZkdmE2YfYpycsJ9in2YTYqtit2YLZgiddLEwuc2xpY2UodWkucGFnZSo0MCx1aS5wYWdlKjQwKzQwKS5tYXAobT0+',
'e2NvbnN0IGM9bS5oaXN0PycnOmNoZWNrKG0pLHNpZ25lZD1TdHJpbmcobS53c2lnKS5zdGFydHNXaXRoKCdZZXMnKSYmU3RyaW5nKG0uZXNpZykuc3RhcnRz',
'V2l0aCgnWWVzJyksY2FuU2lnbj1bJ2FkbWluJywna2VlcGVyJywnZWxlY3RyaWNhbCddLmluY2x1ZGVzKEJCVS51c2VyKCk/LnJvbGUpLGNhbkVkaXQ9QkJV',
'LmNhbignd3JpdGUnKSYmKCFuZWVkU2lnbihtKXx8IXNpZ25lZCk7cmV0dXJuIGA8dHI+PHRkPiR7ZXNjKG0uZGF0ZSl9PC90ZD48dGQ+JHt0bmFtZShtLnR5',
'cGUpfTwvdGQ+PHRkPiR7ZXNjKG0ud2h8fCfigJQnKX08L3RkPjx0ZD4ke2l0ZW1MaW5rKG0uaXRlbSl9PC90ZD48dGQgY2xhc3M9IndyYXAiPjxiZGk+JHtl',
'c2MoQllbbS5pdGVtXT8ubmFtZSl9PC9iZGk+PC90ZD48dGQ+JHtmbXQobS5xdHkpfTwvdGQ+PHRkPiR7ZXNjKG0ucmVmKX08L3RkPjx0ZD4ke2VzYyhtLnJl',
'Y3Z8fCcnKX08L3RkPjx0ZD4ke2VzYyhtLmxvYyl9PC90ZD48dGQ+JHtlc2MobS5zZXJpYWwpfTwvdGQ+PHRkPiR7bS5ieT9gPGJkaT4ke2VzYyhtLmJ5KX08',
'L2JkaT4ke20udHM/YDxkaXYgY2xhc3M9Im11dCIgc3R5bGU9ImZvbnQtc2l6ZToxMXB4Ij4ke2VzYyhtLnRzKX08L2Rpdj5gOicnfWA6JzxzcGFuIGNsYXNz',
'PSJtdXQiPuKAlDwvc3Bhbj4nfTwvdGQ+PHRkPiR7bS5oaXN0Pyc8c3BhbiBjbGFzcz0ibXV0Ij7Ys9is2YQgMjAyNjwvc3Bhbj4nOmAke2M/YDxidXR0b24g',
'Y2xhc3M9InBpbGwgd2FybiIgc3R5bGU9ImJvcmRlcjowO2N1cnNvcjpwb2ludGVyIiBkYXRhLWZpeD0iJHtlc2MobS5pZCl9Ij4ke2N9PC9idXR0b24+YDon',
'PHNwYW4gY2xhc3M9InBpbGwgb2siPtiz2YTZitmFPC9zcGFuPid9JHttLnNoZWV0PyhHUz8oY2FuRWRpdD9gIDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1m',
'aXg9IiR7ZXNjKG0uaWQpfSI+2KrYudiv2YrZhDwvYnV0dG9uPmA6JycpOicgPHNwYW4gY2xhc3M9Im11dCI+2YXZhiDYp9mE2LTZitiqPC9zcGFuPicpOmAk',
'e2NhbkVkaXQ/YDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1maXg9IiR7ZXNjKG0uaWQpfSI+2KrYudiv2YrZhDwvYnV0dG9uPmA6Jyd9ICR7c2lnbmVkfHwh',
'bmVlZFNpZ24obSl8fCFjYW5TaWduPycnOmAgPGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXNpZ249IiR7ZXNjKG0uaWQpfSI+JHtCQlUudXNlcigpPy5yb2xl',
'PT09J2VsZWN0cmljYWwnPyfYp9i52KrZhdin2K8g2KfZhNmD2YfYsdio2KfYoSc6J9in2LPYqtmD2YXYp9mEINin2YTYqtmI2YLZiti5J308L2J1dHRvbj5g',
'fSAke0JCVS51c2VyKCk/LnJvbGU9PT0nYWRtaW4nP2A8YnV0dG9uIGNsYXNzPSJidG4gYmFkIiBkYXRhLXZvaWQ9IiR7ZXNjKG0uaWQpfSI+2KXZhNi62KfY',
'oTwvYnV0dG9uPmA6Jyd9YH1gfTwvdGQ+PC90cj5gfSkuam9pbignJykpK3BnOwp9ClZJRVdTLmxvZz0oKT0+YDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xh',
'c3M9InJvdyIgc3R5bGU9Im1hcmdpbi1ib3R0b206MTBweCI+PGxhYmVsPtio2K3YqyDYqNin2YTYtdmG2YEg2KPZiCDYsdmC2YUg2KfZhNil2LDZhiDYo9mI',
'INin2YTZhdiz2KrZhNmFINij2Ygg2KfZhNmF2YjZgti5INij2Ygg2KfZhNiz2YrYsdmK2KfZhDxpbnB1dCBpZD0iaGlzdFEiIHZhbHVlPSIke2VzYyh1aS5o',
'aXN0USl9Ij48L2xhYmVsPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNzdkxvZyI+2KrYtdiv2YrYsSDYp9mE2LPYrNmEPC9idXR0b24+PC9kaXY+',
'PGRpdiBpZD0ibGlzdCI+JHtsb2dUYWJsZSgpfTwvZGl2PjwvZGl2PmA7CmZ1bmN0aW9uIHJlcG9ydCgpewogIGNvbnN0IHk9dWkubW9udGguc2xpY2UoMCw0',
'KSxtbz0rdWkubW9udGguc2xpY2UoNSksYWdnPXt9OwogIGZvcihjb25zdCBtIG9mIG1vdmVzKCkpe2lmKHVpLnJlcFdoJiZtLndoIT09dWkucmVwV2gpY29u',
'dGludWU7aWYobS50eXBlIT09J0lzc3VlJyYmbS50eXBlIT09J1JldHVybiB0byBTdG9jaycpY29udGludWU7aWYoIW0uZGF0ZS5zdGFydHNXaXRoKHkpfHxt',
'LmRhdGUuc2xpY2UoMCw3KT51aS5tb250aCljb250aW51ZTtjb25zdCBhPWFnZ1ttLml0ZW1dfHwoYWdnW20uaXRlbV09e2lzczowLHJldDowLHl0ZDowfSks',
'cT1udW0obS5xdHkpO2EueXRkKz1tLnR5cGU9PT0nSXNzdWUnP3E6LXE7aWYobS5kYXRlLnN0YXJ0c1dpdGgodWkubW9udGgpKW0udHlwZT09PSdJc3N1ZSc/',
'YS5pc3MrPXE6YS5yZXQrPXF9CiAgcmV0dXJuIE9iamVjdC5lbnRyaWVzKGFnZykuZmlsdGVyKChbaWRdKT0+QllbaWRdKS5tYXAoKFtpZCxhXSk9Pntjb25z',
'dCBpPUJZW2lkXSxhdmc9YS55dGQvbW8sc3Q9YXYoaWQsdWkucmVwV2gpLGNvdmVyPWF2Zz4wP3N0L2F2ZzpudWxsO3JldHVybntpLC4uLmEsbmV0OmEuaXNz',
'LWEucmV0LGF2ZyxzdCxjb3ZlcixmbGFnOmF2Zzw9MD8nJzpzdDw9MD8n2KfYt9mE2Kgg2YHZiNix2YvYpyc6Y292ZXI8TEVBRD8n2KfYt9mE2Kgg2YLYsdmK',
'2KjZi9inJzonJ319KS5zb3J0KChhLGIpPT5iLm5ldC1hLm5ldHx8Yi55dGQtYS55dGQpOwp9ClZJRVdTLnJlcD0oKT0+ewogIGNvbnN0IFI9cmVwb3J0KCks',
'c3VtPWs9PlIucmVkdWNlKChzLHIpPT5zK3Jba10sMCkscmU9Ui5maWx0ZXIocj0+ci5mbGFnKS5sZW5ndGgscGc9cGFnZXIoUi5sZW5ndGgsMzApOwogIHJl',
'dHVybiBgPGRpdiBjbGFzcz0iY2FyZCBncmlkIj48ZGl2IGNsYXNzPSJyb3ciPjxsYWJlbD7Yp9mE2LTZh9ixPGlucHV0IHR5cGU9Im1vbnRoIiBpZD0ibW9u',
'dGgiIHZhbHVlPSIke2VzYyh1aS5tb250aCl9Ij48L2xhYmVsPjxsYWJlbD7Yp9mE2YXYrtiy2YYke3doU2VsKCdyZXBXaCcsdWkucmVwV2gsdHJ1ZSl9PC9s',
'YWJlbD48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjc3ZSZXAiPtiq2LXYr9mK2LEg2KfZhNiq2YLYsdmK2LE8L2J1dHRvbj48L2Rpdj48L2Rpdj4K',
'ICA8ZGl2IGNsYXNzPSJncmlkIGc0Ij4ke1tbJ9il2KzZhdin2YTZiiDYp9mE2LXYsdmBJyxzdW0oJ2lzcycpXSxbJ9mF2LHYqtis2LnYp9iqINi12KfZhNit',
'2KknLHN1bSgncmV0JyldLFsn2LXYp9mB2Yog2YXZhtiwINio2K/Yp9mK2Kkg2KfZhNiz2YbYqScsc3VtKCd5dGQnKV0sWyfYo9i12YbYp9mBINiq2K3Yqtin',
'2Kwg2LfZhNioJyxyZV1dLm1hcCgoW2wsdl0pPT5gPGRpdiBjbGFzcz0iY2FyZCBrcGkiPjxzcGFuPiR7bH08L3NwYW4+PGI+JHtmbXQodil9PC9iPjwvZGl2',
'PmApLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9ImNhcmQiPiR7dGFibGUoWyfYp9mE2YPZiNivJywn2KfZhNmI2LXZgScsJ9i12LHZgSDYp9mE2LTZ',
'h9ixJywn2YXYsdiq2KzYuScsJ9i12KfZgdmKJywn2YXZhtiwINio2K/Yp9mK2Kkg2KfZhNiz2YbYqScsJ9in2YTZhdiq2YjYs9i3INin2YTYtNmH2LHZiics',
'J9in2YTYsdi12YrYrycsJ9i02YfZiNixINin2YTYqti62LfZitipJywn2KrZhtio2YrZhyDYp9mE2LfZhNioJ10sUi5zbGljZSh1aS5wYWdlKjMwLHVpLnBh',
'Z2UqMzArMzApLm1hcChyPT5gPHRyPjx0ZD4ke2l0ZW1MaW5rKHIuaS5pZCl9PC90ZD48dGQgY2xhc3M9IndyYXAiPjxiZGk+JHtlc2Moci5pLm5hbWUpfTwv',
'YmRpPjwvdGQ+PHRkPiR7Zm10KHIuaXNzKX08L3RkPjx0ZD4ke2ZtdChyLnJldCl9PC90ZD48dGQ+PGI+JHtmbXQoci5uZXQpfTwvYj48L3RkPjx0ZD4ke2Zt',
'dChyLnl0ZCl9PC90ZD48dGQ+JHtmbXQoci5hdmcpfTwvdGQ+PHRkPiR7Zm10KHIuc3QpfTwvdGQ+PHRkPiR7ci5jb3Zlcj09bnVsbD8n4oCUJzpmbXQoTWF0',
'aC5yb3VuZChyLmNvdmVyKjEwKS8xMCl9PC90ZD48dGQ+JHtyLmZsYWc/YDxzcGFuIGNsYXNzPSJwaWxsIGxvdyI+JHtyLmZsYWd9PC9zcGFuPmA6Jyd9PC90',
'ZD48L3RyPmApLmpvaW4oJycpLCfZhNinINmK2YjYrNivINi12LHZgSDYo9mIINin2LHYqtis2KfYuSDZgdmKINmH2LDZhyDYp9mE2YHYqtix2KknKX0ke3Bn',
'fTxwIGNsYXNzPSJtdXQiPti12KfZgdmKINin2YTYp9iz2KrZh9mE2KfZgyA9INin2YTYtdix2YEg4oiSINin2YTZhdix2KrYrNi5INin2YTYtdin2YTYrS4g',
'wqvYp9i32YTYqCDZgtix2YrYqNmL2KfCuyDYudmG2K/ZhdinINiq2LrYt9mKINin2YTZg9mF2YrYqSDYo9mC2YQg2YXZhiAke0xFQUR9INi02YfYsSAo2YXY',
'r9ipINin2YTYqtmI2LHZitivINin2YTZhdmB2KrYsdi22Kkg2YHZiiDYp9mE2LTZitiqKS48L3A+PC9kaXY+YDsKfTsKVklFV1MudG9vbHM9KCk9PmA8ZGl2',
'IGNsYXNzPSJjYXJkIGdyaWQiPjxoMj7Yqtiz2YTZitmFINi52YfYr9ipPC9oMj48Zm9ybSBpZD0idG9vbEZvcm0iIGNsYXNzPSJmb3JtIj4ke2ZpZWxkKCdj',
'b2RlJywn2YPZiNivINin2YTYo9iv2KfYqScsdWkudHByZT8uY29kZXx8JycsJ3RleHQnLCdsaXN0PSJ0Y29kZXMiJyl9JHt0Y0RhdGFsaXN0KCl9JHtmaWVs',
'ZCgnbmFtZScsJ9in2YTYo9iv2KfYqSAvINin2YTYrNmH2KfYsicsdWkudHByZT8ubmFtZXx8JycsJ3RleHQnLCdyZXF1aXJlZCcpfSR7ZmllbGQoJ3Nlcmlh',
'bCcsJ9in2YTYsdmC2YUg2KfZhNiq2LPZhNiz2YTZiicsJycpfSR7cGVyc29uKCd3aG8nLCfYp9mE2YXYs9iq2YTZhScsJ0VsZWN0cmljYWwgVGVhbScpfTxs',
'YWJlbD7Yp9mE2YXYrtiy2YYke3doU2VsKCd3aCcsJ0FCRVNPJyl9PC9sYWJlbD4ke2ZpZWxkKCdkYXRlJywn2KrYp9ix2YrYriDYp9mE2LXYsdmBJyx0b2Rh',
'eSgpLCdkYXRlJywncmVxdWlyZWQnKX0ke2ZpZWxkKCdkdWUnLCfZhdmI2LnYryDYp9mE2KXYsdis2KfYuSDYp9mE2YXYqtmI2YLYuScsJycsJ2RhdGUnKX0k',
'e2ZpZWxkKCdyZWYnLCfYsdmC2YUg2KfZhNil2LDZhicsJycpfTxidXR0b24gY2xhc3M9ImJ0biBwcmkiPtiq2LPYrNmK2YQg2KfZhNi52YfYr9ipPC9idXR0',
'b24+PC9mb3JtPjwvZGl2Pgo8ZGl2IGNsYXNzPSJjYXJkIj4ke3RhYmxlKFsn2KfZhNij2K/Yp9ipJywn2KfZhNiz2YrYsdmK2KfZhCcsJ9in2YTZhdiz2KrZ',
'hNmFJywn2KfZhNmF2K7YstmGJywn2KrYp9ix2YrYriDYp9mE2LXYsdmBJywn2KfZhNmF2K/YqSDYqNin2YTYo9mK2KfZhScsJ9in2YTYrdin2YTYqScsJydd',
'LFsuLi5leHRyYS50b29sc10uc29ydCgoYSxiKT0+Yi5kYXRlLmxvY2FsZUNvbXBhcmUoYS5kYXRlKSkubWFwKHQ9Pntjb25zdCBkYXlzPU1hdGgucm91bmQo',
'KG5ldyBEYXRlKHQuYmFja3x8dG9kYXkoKSktbmV3IERhdGUodC5kYXRlKSkvODY0ZTUpLGxhdGU9IXQuYmFjayYmdC5kdWUmJnQuZHVlPHRvZGF5KCk7cmV0',
'dXJuIGA8dHI+PHRkPjxiZGk+JHtlc2ModC5uYW1lKX08L2JkaT4gPHNwYW4gY2xhc3M9Im11dCI+JHtlc2ModC5jb2RlKX08L3NwYW4+PC90ZD48dGQ+JHtl',
'c2ModC5zZXJpYWwpfTwvdGQ+PHRkPiR7ZXNjKHQud2hvKX08L3RkPjx0ZD4ke2VzYyh0LndoKX08L3RkPjx0ZD4ke2VzYyh0LmRhdGUpfTwvdGQ+PHRkPiR7',
'ZGF5c308L3RkPjx0ZD48c3BhbiBjbGFzcz0icGlsbCAke3QuYmFjaz8nb2snOmxhdGU/J2xvdyc6J3dhcm4nfSI+JHt0LmJhY2s/J9ix2KzYudiqICcrZXNj',
'KHQuYmFjayk6bGF0ZT8n2YXYqtij2K7YsdipJzon2YHZiiDYp9mE2LnZh9iv2KknfTwvc3Bhbj48L3RkPjx0ZD4ke3QuYmFjaz8nJzpgPGJ1dHRvbiBjbGFz',
'cz0iYnRuIiBkYXRhLWJhY2s9IiR7ZXNjKHQuaWQpfSI+2KfYs9iq2YTYp9mFPC9idXR0b24+YH08L3RkPjwvdHI+YH0pLmpvaW4oJycpLCfZhNinINiq2YjY',
'rNivINi52YfYryDZhdiz2KzZhNipINio2LnYrycpfTwvZGl2PmA7CgovKiAtLS0tLS0tLS0tIHRvb2xzIGNhdGFsb2cgKNis2LHYryDYp9mE2LnYr9ipKSAt',
'LS0tLS0tLS0tICovCmNvbnN0IHRjTm89KCk9PidULScrU3RyaW5nKE1hdGgubWF4KDAsLi4uZXh0cmEudGNhdC5tYXAodT0+cGFyc2VJbnQoU3RyaW5nKHUu',
'bm8pLnJlcGxhY2UoL1xEL2csJycpKXx8MCkpKzEpLnBhZFN0YXJ0KDQsJzAnKTsKY29uc3QgdGNQYXk9dT0+J0JFTkJBTnxUT09MfCcrdS5ubzsKY29uc3Qg',
'dGNPdXQ9dT0+ZXh0cmEudG9vbHMuZmluZCh0PT50LmNvZGU9PT11Lm5vJiYhdC5iYWNrKTsKY29uc3QgdGNVbml0cz0oKT0+ZXh0cmEudGNhdC5zbGljZSgp',
'LnNvcnQoKGEsYik9PlN0cmluZyhhLml0ZW0pLmxvY2FsZUNvbXBhcmUoU3RyaW5nKGIuaXRlbSksJ2FyJyl8fFN0cmluZyhhLm5vKS5sb2NhbGVDb21wYXJl',
'KFN0cmluZyhiLm5vKSkpOwpjb25zdCB0Y01hdGNoPSh1LHEpPT4hcXx8W3Uubm8sdS5pdGVtLHUubW9kZWwsdS5sb2MsdS5jb250ZW50cyx1Lm5vdGVzLHUu',
'Y29uZF0uam9pbignICcpLnRvTG93ZXJDYXNlKCkuaW5jbHVkZXMoU3RyaW5nKHEpLnRvTG93ZXJDYXNlKCkpOwpjb25zdCB0Y1BpZWNlcz11PT4obnVtKHUu',
'cGllY2VzKXx8MSkqKG51bSh1LnF0eSl8fDEpOwpmdW5jdGlvbiB0Y1RhYmxlKCl7CiAgY29uc3QgYWxsPXRjVW5pdHMoKSxMPWFsbC5maWx0ZXIodT0+dGNN',
'YXRjaCh1LHVpLnRxKSkscGc9cGFnZXIoTC5sZW5ndGgsMzApOwogIGNvbnN0IFQ9e2l0ZW1zOm5ldyBTZXQoTC5tYXAodT0+dS5pdGVtKSkuc2l6ZSx1bml0',
'czpMLmxlbmd0aCxwaWVjZXM6TC5yZWR1Y2UoKHMsdSk9PnMrdGNQaWVjZXModSksMCksb3V0OkwuZmlsdGVyKHRjT3V0KS5sZW5ndGh9OwogIGxldCBsYXN0',
'PW51bGw7CiAgY29uc3QgYm9keT1MLnNsaWNlKHVpLnBhZ2UqMzAsdWkucGFnZSozMCszMCkubWFwKHU9PnsKICAgIGxldCBoPScnO2lmKHUuaXRlbSE9PWxh',
'c3Qpe2xhc3Q9dS5pdGVtO2NvbnN0IGc9YWxsLmZpbHRlcih4PT54Lml0ZW09PT11Lml0ZW0pO2g9YDx0ciBjbGFzcz0iZ3JwIj48dGQgY29sc3Bhbj0iNyI+',
'PGI+PGJkaT4ke2VzYyh1Lml0ZW0pfTwvYmRpPjwvYj4gPHNwYW4gY2xhc3M9Im11dCI+wrcgJHtnLmxlbmd0aH0g2LfZgtmFIC8g2YjYrdiv2KkgwrcgJHtn',
'LnJlZHVjZSgocyx4KT0+cyt0Y1BpZWNlcyh4KSwwKX0g2YLYt9i52Kk8L3NwYW4+PC90ZD48L3RyPmB9CiAgICBjb25zdCBvPXRjT3V0KHUpOwogICAgcmV0',
'dXJuIGgrYDx0cj48dGQgZGlyPSJsdHIiPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS10Y3ZpZXc9IiR7ZXNjKHUuaWQpfSI+JHtlc2ModS5ubyl9PC9idXR0',
'b24+PC90ZD48dGQgY2xhc3M9IndyYXAiPjxiZGk+JHtlc2ModS5tb2RlbHx8J+KAlCcpfTwvYmRpPjwvdGQ+PHRkPiR7ZXNjKHUucGllY2VzKX08L3RkPjx0',
'ZD4ke2VzYyh1LnF0eSl9PC90ZD48dGQ+PGJkaT4ke2VzYyh1LmxvYyl9PC9iZGk+PC90ZD48dGQ+JHtlc2ModS5jb25kKX08L3RkPjx0ZD48c3BhbiBjbGFz',
'cz0icGlsbCAke28/J3dhcm4nOidvayd9Ij4ke28/J9mF2LkgJytlc2Moby53aG8pOifZhdiq2KfYrSd9PC9zcGFuPjwvdGQ+PC90cj5gfSkuam9pbignJyk7',
'CiAgcmV0dXJuIGA8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjhweCI+PHNwYW4gY2xhc3M9InBpbGwiPiR7VC5pdGVtc30g2LXZhtmB',
'PC9zcGFuPjxzcGFuIGNsYXNzPSJwaWxsIj4ke1QudW5pdHN9INi32YLZhSAvINmI2K3Yr9ipPC9zcGFuPjxzcGFuIGNsYXNzPSJwaWxsIj4ke1QucGllY2Vz',
'fSDZgti32LnYqTwvc3Bhbj48c3BhbiBjbGFzcz0icGlsbCB3YXJuIj4ke1Qub3V0fSDZgdmKINin2YTYudmH2K/YqTwvc3Bhbj48L2Rpdj5gK3RhYmxlKFsn',
'2KfZhNmD2YjYrycsJ9in2YTYt9mC2YUgLyDYp9mE2YbZiNi5Jywn2LnYr9ivINin2YTZgti32LknLCfYp9mE2LnYr9ivJywn2KfZhNmF2YjZgti5Jywn2KfZ',
'hNit2KfZhNipJywn2KfZhNiq2YjZgdixJ10sYm9keSwn2YTYpyDYqtmI2KzYryDYudiv2Kkg2KjYudivLiDYp9iz2KrZiNix2K/ZiiDYp9mE2YLYp9im2YXY',
'qSDYo9mIINij2LbZitmB2Yog2LfZgtmFJykrcGc7Cn0KVklFV1MudGNhdD0oKT0+YDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJvdyIgc3R5bGU9',
'Im1hcmdpbi1ib3R0b206MTBweCI+PGxhYmVsIHN0eWxlPSJmbGV4OjIgMSAyMjBweCI+2KjYrdirINio2KfZhNmD2YjYryDYo9mIINin2YTYtdmG2YEg2KPZ',
'iCDYp9mE2YbZiNi5INij2Ygg2KfZhNmF2YjZgti5PGlucHV0IGlkPSJ0cSIgdmFsdWU9IiR7ZXNjKHVpLnRxKX0iPjwvbGFiZWw+PGxhYmVsIGNsYXNzPSJi',
'dG4gcHJpIiBzdHlsZT0iZmxleDowIDAgYXV0bztmb250LXNpemU6MTRweDtjb2xvcjp2YXIoLS1hY2NmZykiPvCfk7cg2LXZiNmR2LEgUVI8aW5wdXQgaWQ9',
'InNob3QiIHR5cGU9ImZpbGUiIGFjY2VwdD0iaW1hZ2UvKiIgY2FwdHVyZT0iZW52aXJvbm1lbnQiIGhpZGRlbj48L2xhYmVsPjwvZGl2Pgo8ZGl2IGNsYXNz',
'PSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEwcHgiPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJ0Y2ltcCI+2KfYs9iq2YrYsdin2K8g',
'2YLYp9im2YXYqTwvYnV0dG9uPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9InRjbmV3Ij4rINi32YLZhSAvINmC2LfYudipPC9idXR0b24+PGJ1dHRv',
'biBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGNjc3YiPtiq2LXYr9mK2LEgQ1NWPC9idXR0b24+JHt3aW5kb3cuY2xhdWRlPycnOic8YnV0dG9uIGNsYXNzPSJi',
'dG4iIGRhdGEtYWN0PSJ0Y2xwcmludCI+2LfYqNin2LnYqSDZhdmE2LXZgtin2KogUVI8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJ0',
'Y2NwcmludCI+2LfYqNin2LnYqSDZiNix2YLYqSDYp9mE2KzYsdivPC9idXR0b24+J308YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJ0Y2x3b3JkIj7Z',
'hdmE2LXZgtin2KogUVIgKFdvcmQpPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGNjd29yZCI+2YjYsdmC2Kkg2KfZhNis2LHYryAo',
'V29yZCk8L2J1dHRvbj48L2Rpdj48ZGl2IGlkPSJsaXN0Ij4ke3RjVGFibGUoKX08L2Rpdj48L2Rpdj5gOwpjb25zdCB0Y0RhdGFsaXN0PSgpPT5gPGRhdGFs',
'aXN0IGlkPSJ0Y29kZXMiPiR7ZXh0cmEudGNhdC5tYXAodT0+YDxvcHRpb24gdmFsdWU9IiR7ZXNjKHUubm8pfSI+JHtlc2ModS5pdGVtKycgJyt1Lm1vZGVs',
'KX08L29wdGlvbj5gKS5qb2luKCcnKX08L2RhdGFsaXN0PmA7CmZ1bmN0aW9uIHRjVmlldyhpZCl7CiAgY29uc3QgdT1leHRyYS50Y2F0LmZpbmQoeD0+eC5p',
'ZD09PWlkKTtpZighdSlyZXR1cm47Y29uc3Qgbz10Y091dCh1KTsKICAkKCcjZGxnJykuY2xhc3NOYW1lPScnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9YDxk',
'aXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48aDIgZGlyPSJsdHIiPiR7ZXNjKHUubm8pfTwvaDI+PGJ1dHRv',
'biBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2LrZhNin2YI8L2J1dHRvbj48L2Rpdj48ZGl2IHN0eWxlPSJ0ZXh0LWFsaWduOmNlbnRlciIgaWQ9',
'InRjUXIiPjwvZGl2Pgo8cD48Yj48YmRpPiR7ZXNjKHUuaXRlbSl9PC9iZGk+PC9iPjxicj48YmRpPiR7ZXNjKHUubW9kZWwpfTwvYmRpPjwvcD48dWwgY2xh',
'c3M9Imxpc3QiPjxsaT48c3Bhbj7Yudiv2K8g2KfZhNmC2LfYuSDZgdmKINin2YTYt9mC2YU8L3NwYW4+PGI+JHtlc2ModS5waWVjZXMpfTwvYj48L2xpPjxs',
'aT48c3Bhbj7Yudiv2K8g2KfZhNij2LfZgtmFINin2YTZhdiq2LfYp9io2YLYqTwvc3Bhbj48Yj4ke2VzYyh1LnF0eSl9PC9iPjwvbGk+PGxpPjxzcGFuPtin',
'2YTZhdmI2YLYuTwvc3Bhbj48Yj48YmRpPiR7ZXNjKHUubG9jfHwn4oCUJyl9PC9iZGk+PC9iPjwvbGk+PGxpPjxzcGFuPtin2YTYrdin2YTYqTwvc3Bhbj48',
'Yj4ke2VzYyh1LmNvbmQpfTwvYj48L2xpPjxsaT48c3Bhbj7Yp9mE2KrZiNmB2LE8L3NwYW4+PGI+JHtvPyfZhdi5ICcrZXNjKG8ud2hvKSsnINmF2YbYsCAn',
'K2VzYyhvLmRhdGUpOifZhdiq2KfYrSd9PC9iPjwvbGk+PC91bD4KJHt1LmNvbnRlbnRzP2A8cD48Yj7Zhdit2KrZiNmK2KfYqiDYp9mE2LfZgtmFOjwvYj48',
'YnI+PGJkaSBzdHlsZT0id2hpdGUtc3BhY2U6cHJlLXdyYXAiPiR7ZXNjKHUuY29udGVudHMpfTwvYmRpPjwvcD5gOicnfSR7dS5ub3Rlcz9gPHAgY2xhc3M9',
'Im11dCI+PGJkaT4ke2VzYyh1Lm5vdGVzKX08L2JkaT48L3A+YDonJ30KPGRpdiBjbGFzcz0icm93Ij4ke28/Jyc6YDxidXR0b24gY2xhc3M9ImJ0biBwcmki',
'IGRhdGEtdGNwYXNzPSIke2VzYyhpZCl9Ij7Yqtiz2YTZitmFINi52YfYr9ipPC9idXR0b24+YH08YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtdGNlZGl0PSIk',
'e2VzYyhpZCl9Ij7Yqti52K/ZitmEPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXRjcG5nPSIke2VzYyhpZCl9Ij7YrdmB2Lgg2LXZiNix2Kkg',
'UVI8L2J1dHRvbj4ke3dpbmRvdy5jbGF1ZGU/Jyc6YDxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS10Y3Bybj0iJHtlc2MoaWQpfSI+2LfYqNin2LnYqSDYp9mE',
'2YXZhNi12YI8L2J1dHRvbj5gfTxidXR0b24gY2xhc3M9ImJ0biBiYWQiIGRhdGEtdGNkZWw9IiR7ZXNjKGlkKX0iPtit2LDZgTwvYnV0dG9uPjwvZGl2PmA7',
'CiAgJCgnI3RjUXInKS5hcHBlbmQocXJDYW52YXModGNQYXkodSksMjIwKSk7CiAgaWYoISQoJyNkbGcnKS5vcGVuKSQoJyNkbGcnKS5zaG93TW9kYWwoKTsK',
'fQpmdW5jdGlvbiB0Y0VkaXQoaWQpewogIGNvbnN0IHU9aWQ/ZXh0cmEudGNhdC5maW5kKHg9PnguaWQ9PT1pZCk6bnVsbCxkPXV8fHtpdGVtOicnLG1vZGVs',
'OicnLHBpZWNlczoxLHF0eToxLGxvYzonJyxjb25kOkNPTkRTWzBdLGNvbnRlbnRzOicnLG5vdGVzOicnfTsKICBjb25zdCBjb25kcz1DT05EUy5pbmNsdWRl',
'cyhkLmNvbmQpP0NPTkRTOltkLmNvbmQsLi4uQ09ORFNdOwogICQoJyNkbGcnKS5jbGFzc05hbWU9Jyc7CiAgJCgnI2RsZycpLmlubmVySFRNTD1gPGgyPiR7',
'dT8n2KrYudiv2YrZhCAnK2VzYyh1Lm5vKTon2LfZgtmFIC8g2YLYt9i52Kkg2KzYr9mK2K/YqSd9PC9oMj48Zm9ybSBpZD0idGNGb3JtIiBkYXRhLWlkPSIk',
'e3U/ZXNjKHUuaWQpOicnfSIgY2xhc3M9ImZvcm0iPiR7ZmllbGQoJ2l0ZW0nLCfYp9mE2LXZhtmBICjZhdir2KfZhDog2YXZgdin2KrZititINio2YTYr9mK',
'KScsZC5pdGVtLCd0ZXh0JywncmVxdWlyZWQgbGlzdD0idGNpdGVtcyIgbWF4bGVuZ3RoPSIxMjAiJyl9PGRhdGFsaXN0IGlkPSJ0Y2l0ZW1zIj4ke1suLi5u',
'ZXcgU2V0KGV4dHJhLnRjYXQubWFwKHg9PnguaXRlbSkpXS5tYXAoeD0+YDxvcHRpb24gdmFsdWU9IiR7ZXNjKHgpfSI+YCkuam9pbignJyl9PC9kYXRhbGlz',
'dD4ke2ZpZWxkKCdtb2RlbCcsJ9in2YTZhtmI2LkgLyDYp9mE2YXZiNiv2YrZhCAvINix2YLZhSDYp9mE2LfZgtmFJyxkLm1vZGVsLCd0ZXh0JywnbWF4bGVu',
'Z3RoPSIxMjAiJyl9JHtmaWVsZCgncGllY2VzJywn2LnYr9ivINin2YTZgti32Lkg2YHZiiDYp9mE2LfZgtmFJyxkLnBpZWNlcywnbnVtYmVyJywnbWluPSIx',
'IiByZXF1aXJlZCcpfSR7ZmllbGQoJ3F0eScsJ9i52K/YryDYp9mE2KPYt9mC2YUg2KfZhNmF2KrYt9in2KjZgtipJyxkLnF0eSwnbnVtYmVyJywnbWluPSIx',
'IiByZXF1aXJlZCcpfSR7ZmllbGQoJ2xvYycsJ9in2YTZhdmI2YLYuScsZC5sb2MsJ3RleHQnLCdtYXhsZW5ndGg9IjEyMCInKX08bGFiZWw+2KfZhNit2KfZ',
'hNipPHNlbGVjdCBuYW1lPSJjb25kIj4ke2NvbmRzLm1hcChjPT5gPG9wdGlvbiAke2M9PT1kLmNvbmQ/J3NlbGVjdGVkJzonJ30+JHtlc2MoYyl9PC9vcHRp',
'b24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD48bGFiZWwgc3R5bGU9ImdyaWQtY29sdW1uOjEvLTEiPtmF2K3YqtmI2YrYp9iqINin2YTYt9mC2YUg',
'KNin2YTZhdmC2KfYs9in2Kog2KPZiCDYp9mE2KjZhtmI2K8pPHRleHRhcmVhIG5hbWU9ImNvbnRlbnRzIiByb3dzPSIzIiBtYXhsZW5ndGg9IjE1MDAiPiR7',
'ZXNjKGQuY29udGVudHMpfTwvdGV4dGFyZWE+PC9sYWJlbD4ke2ZpZWxkKCdub3RlcycsJ9mF2YTYp9it2LjYp9iqJyxkLm5vdGVzLCd0ZXh0JywnbWF4bGVu',
'Z3RoPSIzMDAiJyl9PGRpdiBjbGFzcz0icm93IiBzdHlsZT0iZ3JpZC1jb2x1bW46MS8tMSI+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSI+2K3Zgdi4PC9idXR0',
'b24+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjbG9zZSI+2KXZhNi62KfYoTwvYnV0dG9uPjwvZGl2PjwvZm9ybT5gOwog',
'IGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFsKCk7Cn0KZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBlPT57',
'Y29uc3QgZj1lLnRhcmdldDtpZihmLmlkIT09J3RjRm9ybScpcmV0dXJuO2UucHJldmVudERlZmF1bHQoKTtjb25zdCBidG49Zi5xdWVyeVNlbGVjdG9yKCdi',
'dXR0b24ucHJpJyk7aWYoYnRuLmRpc2FibGVkKXJldHVybjsKICBjb25zdCB2PU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZikpLG9sZD1mLmRh',
'dGFzZXQuaWQ/ZXh0cmEudGNhdC5maW5kKHg9PnguaWQ9PT1mLmRhdGFzZXQuaWQpOm51bGw7CiAgY29uc3QgZG9jPXtubzpvbGQ/Lm5vfHx0Y05vKCksaXRl',
'bTp2Lml0ZW0udHJpbSgpLG1vZGVsOnYubW9kZWwudHJpbSgpLHBpZWNlczpNYXRoLm1heCgxLG51bSh2LnBpZWNlcyl8fDEpLHF0eTpNYXRoLm1heCgxLG51',
'bSh2LnF0eSl8fDEpLGxvYzp2LmxvYy50cmltKCksY29uZDp2LmNvbmQsY29udGVudHM6di5jb250ZW50cy50cmltKCksbm90ZXM6di5ub3Rlcy50cmltKCl9',
'OwogIGlmKCFkb2MuaXRlbSlyZXR1cm4gdG9hc3QoJ9in2YPYqtio2Yog2KfYs9mFINin2YTYtdmG2YEnKTtidG4uZGlzYWJsZWQ9dHJ1ZTsKICBpZihhd2Fp',
'dCB3cml0ZSgndGNhdCcsb2xkPy5pZHx8dWlkKCd0YycpLGRvYykpeyQoJyNkbGcnKS5jbG9zZSgpO3JlbmRlcigpO3RvYXN0KCfYqtmFINin2YTYrdmB2Lgg',
'Jytkb2Mubm8pfWVsc2UgYnRuLmRpc2FibGVkPWZhbHNlfSk7Ci8qIC0tLS0gaW1wb3J0IC0tLS0gKi8KY29uc3QgVENIPXtpdGVtOlsn2KfZhNi12YbZgScs',
'J9in2YTYo9iv2KfYqScsJ9in2YTYp9iz2YUnLCfYp9mE2YjYtdmBJywn2KfYs9mFINin2YTYtdmG2YEnLCdpdGVtJywnbmFtZScsJ3Rvb2wnLCdkZXNjcmlw',
'dGlvbiddLG1vZGVsOlsn2KfZhNmG2YjYuScsJ9in2YTZhdmI2K/ZitmEJywn2KfZhNi32YLZhScsJ9in2YTZhtmI2LkgLyDYp9mE2YXZiNiv2YrZhCcsJ21v',
'ZGVsJywndHlwZScsJ3NldCddLHBpZWNlczpbJ9i52K/YryDYp9mE2YLYt9i5Jywn2KfZhNmC2LfYuScsJ9i52K/YryDYp9mE2YXZgdin2KrZititJywncGll',
'Y2VzJywncGFydHMnXSxxdHk6WyfYp9mE2LnYr9ivJywn2KfZhNmD2YXZitipJywn2LnYr9ivINin2YTYo9i32YLZhScsJ3F0eScsJ3F1YW50aXR5JywnY291',
'bnQnXSxsb2M6WyfYp9mE2YXZiNmC2LknLCfYp9mE2YXZg9in2YYnLCfZhdmD2KfZhiDYp9mE2KrYrtiy2YrZhicsJ2xvYycsJ2xvY2F0aW9uJ10sY29uZDpb',
'J9in2YTYrdin2YTYqScsJ2NvbmQnLCdjb25kaXRpb24nXSxjb250ZW50czpbJ9in2YTZhdit2KrZiNmK2KfYqicsJ9in2YTZhdmC2KfYs9in2KonLCfYp9mE',
'2KrZgdin2LXZitmEJywnY29udGVudHMnLCdzaXplcycsJ2RldGFpbHMnXSxub3RlczpbJ9mF2YTYp9it2LjYp9iqJywnbm90ZXMnLCdyZW1hcmtzJ10sbm86',
'WyfYp9mE2YPZiNivJywn2YPZiNivINin2YTYo9iv2KfYqScsJ2NvZGUnLCdubycsJ2lkJ119Owpjb25zdCBUQ09SRD1bJ2l0ZW0nLCdtb2RlbCcsJ3BpZWNl',
'cycsJ3F0eScsJ2xvYycsJ2NvbmQnLCdjb250ZW50cycsJ25vdGVzJ107CmZ1bmN0aW9uIHBhcnNlUm93cyh0ZXh0KXsKICB0ZXh0PVN0cmluZyh0ZXh0KS5y',
'ZXBsYWNlKC9eXHVGRUZGLywnJyk7Y29uc3QgZmlyc3Q9dGV4dC5zcGxpdCgvXHI/XG4vLDYpLnNvcnQoKGEsYyk9PmMuc3BsaXQoJ1x0JykubGVuZ3RoLWEu',
'c3BsaXQoJ1x0JykubGVuZ3RoKVswXSxjbnQ9Yz0+Zmlyc3Quc3BsaXQoYykubGVuZ3RoLTEsZGVsPWNudCgnXHQnKT49MT8nXHQnOmNudCgnOycpPmNudCgn',
'LCcpPyc7JzonLCc7CiAgY29uc3Qgcm93cz1bXTtsZXQgcj1bXSxmPScnLHE9ZmFsc2U7CiAgZm9yKGxldCBpPTA7aTx0ZXh0Lmxlbmd0aDtpKyspe2NvbnN0',
'IGM9dGV4dFtpXTsKICAgIGlmKHEpe2lmKGM9PT0nIicpe2lmKHRleHRbaSsxXT09PSciJyl7Zis9JyInO2krK31lbHNlIHE9ZmFsc2V9ZWxzZSBmKz1jfQog',
'ICAgZWxzZSBpZihjPT09JyInJiZmPT09JycpcT10cnVlOwogICAgZWxzZSBpZihjPT09ZGVsKXtyLnB1c2goZik7Zj0nJ30KICAgIGVsc2UgaWYoYz09PSdc',
'bid8fGM9PT0nXHInKXtpZihjPT09J1xyJyYmdGV4dFtpKzFdPT09J1xuJylpKys7ci5wdXNoKGYpO2Y9Jyc7aWYoci5zb21lKHg9PngudHJpbSgpKSlyb3dz',
'LnB1c2gocik7cj1bXX0KICAgIGVsc2UgZis9Y30KICByLnB1c2goZik7aWYoci5zb21lKHg9PngudHJpbSgpKSlyb3dzLnB1c2gocik7cmV0dXJuIHJvd3N9',
'CmxldCB0Y0ltcD1udWxsLHRjUm93cz1udWxsOwpmdW5jdGlvbiB0Y0J1aWxkKHRleHQsc3BsaXQpewogIGNvbnN0IHJvd3M9dGNSb3dzJiZ0ZXh0PT09dGNU',
'c3YodGNSb3dzKT90Y1Jvd3MubWFwKHI9PnIuc2xpY2UoKSk6cGFyc2VSb3dzKHRleHQpO2lmKCFyb3dzLmxlbmd0aClyZXR1cm57dW5pdHM6W10sc2tpcHBl',
'ZDowLGR1cDowfTsKICBjb25zdCBub3JtPXM9PlN0cmluZyhzKS50cmltKCkudG9Mb3dlckNhc2UoKS5yZXBsYWNlKC9ccysvZywnICcpOwogIGNvbnN0IGhp',
'PXJvd3Muc2xpY2UoMCwxMCkuZmluZEluZGV4KHI9PnIuc29tZShjPT5UQ0guaXRlbS5zb21lKGE9Pm5vcm0oYSk9PT1ub3JtKGMpKSkpO2lmKGhpPjApcm93',
'cy5zcGxpY2UoMCxoaSk7CiAgY29uc3QgaGVhZHM9cm93c1swXS5tYXAobm9ybSksY29sPXt9OwogIGZvcihjb25zdCBrIG9mIE9iamVjdC5rZXlzKFRDSCkp',
'e2NvbnN0IGk9aGVhZHMuZmluZEluZGV4KGg9PlRDSFtrXS5zb21lKGE9Pm5vcm0oYSk9PT1oKSk7aWYoaT49MCljb2xba109aX0KICBsZXQgZGF0YT1yb3dz',
'LnNsaWNlKDEpO2lmKGNvbC5pdGVtPT09dW5kZWZpbmVkKXtUQ09SRC5mb3JFYWNoKChrLGkpPT5jb2xba109aSk7ZGF0YT1yb3dzfQogIGNvbnN0IGc9KHIs',
'ayk9PmNvbFtrXT09PXVuZGVmaW5lZD8nJzpTdHJpbmcocltjb2xba11dPz8nJykudHJpbSgpOwogIGNvbnN0IGhhdmU9bmV3IFNldChleHRyYS50Y2F0Lm1h',
'cCh1PT51Lm5vLnRvTG93ZXJDYXNlKCkpKSx1c2VkPW5ldyBTZXQoaGF2ZSk7bGV0IG49TWF0aC5tYXgoMCwuLi5leHRyYS50Y2F0Lm1hcCh1PT5wYXJzZUlu',
'dChTdHJpbmcodS5ubykucmVwbGFjZSgvXEQvZywnJykpfHwwKSk7CiAgY29uc3QgbmV4dE5vPSgpPT57bGV0IGM7ZG97bisrO2M9J1QtJytTdHJpbmcobiku',
'cGFkU3RhcnQoNCwnMCcpfXdoaWxlKHVzZWQuaGFzKGMudG9Mb3dlckNhc2UoKSkpO3VzZWQuYWRkKGMudG9Mb3dlckNhc2UoKSk7cmV0dXJuIGN9OwogIGNv',
'bnN0IHVuaXRzPVtdO2xldCBza2lwcGVkPTAsZHVwPTA7CiAgZm9yKGNvbnN0IHIgb2YgZGF0YSl7Y29uc3QgaXRlbT1nKHIsJ2l0ZW0nKTtpZighaXRlbSl7',
'c2tpcHBlZCsrO2NvbnRpbnVlfQogICAgY29uc3QgYmFzZT17aXRlbTppdGVtLnNsaWNlKDAsMTIwKSxtb2RlbDpnKHIsJ21vZGVsJykuc2xpY2UoMCwxMjAp',
'LHBpZWNlczpNYXRoLm1heCgxLG51bShnKHIsJ3BpZWNlcycpKXx8MSksbG9jOmcociwnbG9jJykuc2xpY2UoMCwxMjApLGNvbmQ6ZyhyLCdjb25kJyl8fENP',
'TkRTWzBdLGNvbnRlbnRzOmcociwnY29udGVudHMnKS5zbGljZSgwLDE1MDApLG5vdGVzOmcociwnbm90ZXMnKS5zbGljZSgwLDMwMCl9OwogICAgY29uc3Qg',
'cXR5PU1hdGgubWF4KDEsTWF0aC5yb3VuZChudW0oZyhyLCdxdHknKSl8fDEpKSxnaXZlbj1nKHIsJ25vJyk7CiAgICBpZihnaXZlbiYmaGF2ZS5oYXMoZ2l2',
'ZW4udG9Mb3dlckNhc2UoKSkpe2R1cCsrO2NvbnRpbnVlfQogICAgY29uc3Qgaz1zcGxpdCYmcXR5PjE/cXR5OjE7CiAgICBmb3IobGV0IGk9MDtpPGs7aSsr',
'KXtsZXQgbm87aWYoZ2l2ZW4mJmk9PT0wJiYhdXNlZC5oYXMoZ2l2ZW4udG9Mb3dlckNhc2UoKSkpe25vPWdpdmVuO3VzZWQuYWRkKGdpdmVuLnRvTG93ZXJD',
'YXNlKCkpfWVsc2Ugbm89bmV4dE5vKCk7dW5pdHMucHVzaCh7Li4uYmFzZSxxdHk6c3BsaXQ/MTpxdHksbm8saWQ6dWlkKCd0YycpfSl9fQogIHJldHVybnt1',
'bml0cyxza2lwcGVkLGR1cH19CmZ1bmN0aW9uIHRjSW1wRGxnKCl7CiAgJCgnI2RsZycpLmNsYXNzTmFtZT0nd2lkZSc7CiAgJCgnI2RsZycpLmlubmVySFRN',
'TD1gPGRpdiBjbGFzcz0icm93IiBzdHlsZT0ianVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW4iPjxoMj7Yp9iz2KrZitix2KfYryDZgtin2KbZhdipINin',
'2YTYudiv2Kk8L2gyPjxidXR0b24gY2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImNsb3NlIj7Ypdi62YTYp9mCPC9idXR0b24+PC9kaXY+CjxwIGNsYXNzPSJtdXQi',
'Ptij2LPZh9mEINi32LHZitmC2Kk6INin2YHYqtit2Yog2YLYp9im2YXYqtmDINmB2YogRXhjZWzYjCDYrdiv2ZHYr9mKINin2YTYrNiv2YjZhCDZg9mE2Ycg',
'KNmF2Lkg2LXZgSDYp9mE2LnZhtin2YjZitmGKSDZiNin2LnZhdmE2YrZhyDZhtiz2K7YjCDZiNin2YTYtdmC2YrZhyDZgdmKINin2YTZhdix2KjYuSDYqtit',
'2KouINij2Ygg2KfYrtiq2KfYsdmKINmF2YTZgSBDU1YuINin2YTYo9i52YXYr9ipINin2YTZhdi52LHZiNmB2Kk6IDxiPtin2YTYtdmG2YHYjCDYp9mE2YbZ',
'iNi5IC8g2KfZhNmF2YjYr9mK2YTYjCDYudiv2K8g2KfZhNmC2LfYudiMINin2YTYudiv2K/YjCDYp9mE2YXZiNmC2LnYjCDYp9mE2K3Yp9mE2KnYjCDYp9mE',
'2YXYrdiq2YjZitin2KrYjCDZhdmE2KfYrdi42KfYqjwvYj7YjCDZiNin2YTZg9mI2K8g2KfYrtiq2YrYp9ix2YouINmD2YQg2LXZgSA9INi32YLZhSDYo9mI',
'INmI2K3Yr9ipINmI2KfYrdiv2Kkg2KjZg9mI2K8gUVIg2YjYp9it2K8uINij2LfZgtmFINio2YbZgdizINin2YTYtdmG2YEg2YjZhtmI2Lkg2YXYrtiq2YTZ',
'gSDYqtiq2YPYqtioINmB2Yog2LXZgdmI2YEg2YXZhtmB2LXZhNipINmI2KrYqtis2YXYuSDYqtit2Kog2YbZgdizINin2YTYtdmG2YEuPC9wPgo8ZGl2IGNs',
'YXNzPSJyb3ciPjxzcGFuIGlkPSJ0Y1NoZWV0Qm94Ij48L3NwYW4+PGxhYmVsIGNsYXNzPSJidG4iIHN0eWxlPSJmbGV4OjAgMCBhdXRvIj7Yp9iu2KrZitin',
'2LEg2YXZhNmBIEV4Y2VsINij2YggQ1NWPGlucHV0IGlkPSJ0Y0ZpbGUiIHR5cGU9ImZpbGUiIGFjY2VwdD0iLnhsc3gsLmNzdiwudHN2LC50eHQsdGV4dC9j',
'c3YsdGV4dC9wbGFpbixhcHBsaWNhdGlvbi92bmQub3BlbnhtbGZvcm1hdHMtb2ZmaWNlZG9jdW1lbnQuc3ByZWFkc2hlZXRtbC5zaGVldCIgaGlkZGVuPjwv',
'bGFiZWw+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0idGN0bXBsIj7Yqtit2YXZitmEINmG2YXZiNiw2Kwg2KzYp9mH2LI8L2J1dHRvbj48L2Rpdj4K',
'PGxhYmVsIHN0eWxlPSJtYXJnaW4tdG9wOjhweCI+2KPZiCDYp9mE2LXZgtmKINin2YTZgtin2KbZhdipINmH2YbYpzx0ZXh0YXJlYSBpZD0idGNUZXh0IiBy',
'b3dzPSI3IiBwbGFjZWhvbGRlcj0i2KfZhNi12YbZgVx02KfZhNmG2YjYuSAvINin2YTZhdmI2K/ZitmEXHTYudiv2K8g2KfZhNmC2LfYuVx02KfZhNi52K/Y',
'r1x02KfZhNmF2YjZgti5Ij48L3RleHRhcmVhPjwvbGFiZWw+CjxsYWJlbCBjbGFzcz0iY2hrIiBzdHlsZT0iZGlzcGxheTpmbGV4O2dhcDo4cHg7YWxpZ24t',
'aXRlbXM6Y2VudGVyO21hcmdpbjo4cHggMDtmb250LXdlaWdodDo2MDAiPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgaWQ9InRjU3BsaXQiIHN0eWxlPSJ3aWR0',
'aDphdXRvIj4g2YTZiCDYp9mE2LnYr9ivINij2YPYqtixINmF2YYgMdiMINin2LnZhdmE2Yog2YTZg9mEINmI2KfYrdiv2Kkg2YPZiNivIFFSINmF2LPYqtmC',
'2YQ8L2xhYmVsPgo8ZGl2IGNsYXNzPSJyb3ciPjxidXR0b24gY2xhc3M9ImJ0biBwcmkiIGRhdGEtYWN0PSJ0Y3BhcnNlIj7Zhdi52KfZitmG2Kk8L2J1dHRv',
'bj48L2Rpdj48ZGl2IGlkPSJ0Y1ByZXYiIHN0eWxlPSJtYXJnaW4tdG9wOjEwcHgiPjwvZGl2PmA7CiAgdGNJbXA9bnVsbDtpZighJCgnI2RsZycpLm9wZW4p',
'JCgnI2RsZycpLnNob3dNb2RhbCgpOwp9CmZ1bmN0aW9uIHRjUHJldmlldygpewogIGNvbnN0IHRleHQ9JCgnI3RjVGV4dCcpLnZhbHVlO2lmKCF0ZXh0LnRy',
'aW0oKSlyZXR1cm4gdG9hc3QoJ9in2YTYtdmC2Yog2KfZhNmC2KfYptmF2Kkg2KPZiCDYp9iu2KrYp9ix2Yog2YXZhNmBJyk7CiAgY29uc3Qgcj10Y0J1aWxk',
'KHRleHQsJCgnI3RjU3BsaXQnKS5jaGVja2VkKTt0Y0ltcD1yLnVuaXRzOwogICQoJyN0Y1ByZXYnKS5pbm5lckhUTUw9ci51bml0cy5sZW5ndGg/YDxkaXYg',
'Y2xhc3M9InJvdyI+PHNwYW4gY2xhc3M9InBpbGwgb2siPiR7ci51bml0cy5sZW5ndGh9INmI2K3Yr9ipINis2K/Zitiv2Kkg2YfYqtiq2LbYp9mBPC9zcGFu',
'PjxzcGFuIGNsYXNzPSJwaWxsIj4ke25ldyBTZXQoci51bml0cy5tYXAodT0+dS5pdGVtKSkuc2l6ZX0g2LXZhtmBPC9zcGFuPiR7ci5kdXA/YDxzcGFuIGNs',
'YXNzPSJwaWxsIHdhcm4iPiR7ci5kdXB9INmF2YjYrNmI2K8g2YLYqNmEINmD2K/ZhyAo2KfYqtiu2LfZiSk8L3NwYW4+YDonJ30ke3Iuc2tpcHBlZD9gPHNw',
'YW4gY2xhc3M9InBpbGwgd2FybiI+JHtyLnNraXBwZWR9INi12YEg2KjYr9mI2YYg2KfYs9mFICjYp9iq2K7Yt9mJKTwvc3Bhbj5gOicnfTwvZGl2PiR7dGFi',
'bGUoWyfYp9mE2YPZiNivJywn2KfZhNi12YbZgScsJ9in2YTZhtmI2LknLCfYp9mE2YLYt9i5Jywn2KfZhNi52K/YrycsJ9in2YTZhdmI2YLYuSddLHIudW5p',
'dHMuc2xpY2UoMCw4KS5tYXAodT0+YDx0cj48dGQgZGlyPSJsdHIiPiR7ZXNjKHUubm8pfTwvdGQ+PHRkPjxiZGk+JHtlc2ModS5pdGVtKX08L2JkaT48L3Rk',
'Pjx0ZD48YmRpPiR7ZXNjKHUubW9kZWwpfTwvYmRpPjwvdGQ+PHRkPiR7dS5waWVjZXN9PC90ZD48dGQ+JHt1LnF0eX08L3RkPjx0ZD48YmRpPiR7ZXNjKHUu',
'bG9jKX08L2JkaT48L3RkPjwvdHI+YCkuam9pbignJykpfSR7ci51bml0cy5sZW5ndGg+OD9gPHAgY2xhc3M9Im11dCI+4oCm2Ygke3IudW5pdHMubGVuZ3Ro',
'LTh9INmD2YXYp9mGPC9wPmA6Jyd9PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIgZGF0YS1hY3Q9InRjZ28iPtin2LPYqtmK2LHYp9ivICR7ci51bml0cy5sZW5n',
'dGh9INmI2K3Yr9ipPC9idXR0b24+YDonPHAgc3R5bGU9ImNvbG9yOnZhcigtLWJhZCk7Zm9udC13ZWlnaHQ6NzAwIj7ZhdmB2YrYtCDYtdmB2YjZgSDYtdin',
'2YTYrdipINmE2YTYp9iz2KrZitix2KfYry4g2KfYqtij2YPYr9mKINil2YYg2YHZitmHINi52YXZiNivICLYp9mE2LXZhtmBIi48L3A+JzsKfQphc3luYyBm',
'dW5jdGlvbiB3cml0ZUJ1bGsoY29sLGRvY3MpewogIGlmKHdpbmRvdy5CQlUmJiFCQlUuY2FuKCd3cml0ZScpKXt0b2FzdCgn2LXZhNin2K3Zitiq2YMg2YTY',
'pyDYqtiz2YXYrSDYqNin2YTYqti52K/ZitmEJyk7cmV0dXJuIGZhbHNlfQogIGlmKEdTKXJldHVybiBzaGVldE9wKCdzYXZlVGNhdCcsW2RvY3NdKTsKICBp',
'Zighb25saW5lKXtmb3IoY29uc3QgZCBvZiBkb2NzKWV4dHJhW2NvbF0ucHVzaChkKTtjb25zdCBvaz1wZXJzaXN0KCk7Y29tcHV0ZSgpO3JldHVybiBva30K',
'ICB0cnl7Zm9yKGxldCBpPTA7aTxkb2NzLmxlbmd0aDtpKz0xNSlhd2FpdCBQcm9taXNlLmFsbChkb2NzLnNsaWNlKGksaSsxNSkubWFwKGQ9Pntjb25zdCBj',
'PXsuLi5kfTtkZWxldGUgYy5pZDtyZXR1cm4gZGIuZG9jKGNvbCsnLycrZC5pZCkuc2V0KGMpfSkpO2Zvcihjb25zdCBkIG9mIGRvY3MpZXh0cmFbY29sXS5w',
'dXNoKGQpO2NvbXB1dGUoKTtyZXR1cm4gdHJ1ZX0KICBjYXRjaChlKXt0b2FzdCgn2KfZhNin2LPYqtmK2LHYp9ivINiq2YjZgtmBINmB2Yog2KfZhNmG2LUu',
'INix2KfYrNi52Yog2KfZhNmC2KfYptmF2Kkg2YjYo9i52YrYr9mKINin2LPYqtmK2LHYp9ivINin2YTYqNin2YLZiicpO3JldHVybiBmYWxzZX19Ci8qIC0t',
'LS0geGxzeCByZWFkZXIgKG5vIGxpYnJhcmllcyk6IHppcCArIHNoYXJlZFN0cmluZ3MgKyBzaGVldCB4bWwgLS0tLSAqLwphc3luYyBmdW5jdGlvbiB1bnpp',
'cChidWYpewogIGNvbnN0IHU4PW5ldyBVaW50OEFycmF5KGJ1ZiksZHY9bmV3IERhdGFWaWV3KGJ1Zik7bGV0IGU9dTgubGVuZ3RoLTIyO3doaWxlKGU+PTAm',
'JmR2LmdldFVpbnQzMihlLHRydWUpIT09MHgwNjA1NGI1MCllLS07aWYoZTwwKXRocm93IG5ldyBFcnJvcignemlwJyk7CiAgY29uc3Qgbj1kdi5nZXRVaW50',
'MTYoZSsxMCx0cnVlKTtsZXQgcD1kdi5nZXRVaW50MzIoZSsxNix0cnVlKTtjb25zdCBvdXQ9e307CiAgZm9yKGxldCBpPTA7aTxuO2krKyl7aWYoZHYuZ2V0',
'VWludDMyKHAsdHJ1ZSkhPT0weDAyMDE0YjUwKWJyZWFrO2NvbnN0IG1ldGhvZD1kdi5nZXRVaW50MTYocCsxMCx0cnVlKSxjc3o9ZHYuZ2V0VWludDMyKHAr',
'MjAsdHJ1ZSksbmw9ZHYuZ2V0VWludDE2KHArMjgsdHJ1ZSkseGw9ZHYuZ2V0VWludDE2KHArMzAsdHJ1ZSksY2w9ZHYuZ2V0VWludDE2KHArMzIsdHJ1ZSks',
'b2ZmPWR2LmdldFVpbnQzMihwKzQyLHRydWUpLG5hbWU9bmV3IFRleHREZWNvZGVyKCkuZGVjb2RlKHU4LnN1YmFycmF5KHArNDYscCs0NitubCkpO3ArPTQ2',
'K25sK3hsK2NsOwogICAgaWYoIS9eeGxcLyh3b3JrYm9va1wueG1sfF9yZWxzXC93b3JrYm9va1wueG1sXC5yZWxzfHNoYXJlZFN0cmluZ3NcLnhtbHx3b3Jr',
'c2hlZXRzXC9bXi9dK1wueG1sKSQvLnRlc3QobmFtZSkpY29udGludWU7CiAgICBjb25zdCBkcz1vZmYrMzArZHYuZ2V0VWludDE2KG9mZisyNix0cnVlKStk',
'di5nZXRVaW50MTYob2ZmKzI4LHRydWUpLHJhdz11OC5zdWJhcnJheShkcyxkcytjc3opOwogICAgb3V0W25hbWVdPW1ldGhvZD09PTA/bmV3IFRleHREZWNv',
'ZGVyKCkuZGVjb2RlKHJhdyk6YXdhaXQgbmV3IFJlc3BvbnNlKG5ldyBCbG9iKFtyYXddKS5zdHJlYW0oKS5waXBlVGhyb3VnaChuZXcgRGVjb21wcmVzc2lv',
'blN0cmVhbSgnZGVmbGF0ZS1yYXcnKSkpLnRleHQoKX0KICByZXR1cm4gb3V0fQpmdW5jdGlvbiB4bHN4U2hlZXRzKGZpbGVzKXsKICBjb25zdCBYPXM9Pm5l',
'dyBET01QYXJzZXIoKS5wYXJzZUZyb21TdHJpbmcocywnYXBwbGljYXRpb24veG1sJyksc3M9W107CiAgaWYoZmlsZXNbJ3hsL3NoYXJlZFN0cmluZ3MueG1s',
'J10pZm9yKGNvbnN0IHNpIG9mIFgoZmlsZXNbJ3hsL3NoYXJlZFN0cmluZ3MueG1sJ10pLmdldEVsZW1lbnRzQnlUYWdOYW1lKCdzaScpKXNzLnB1c2goWy4u',
'LnNpLmdldEVsZW1lbnRzQnlUYWdOYW1lKCd0JyldLm1hcCh0PT50LnRleHRDb250ZW50KS5qb2luKCcnKSk7CiAgY29uc3QgcmVsPXt9O2Zvcihjb25zdCBy',
'IG9mIFgoZmlsZXNbJ3hsL19yZWxzL3dvcmtib29rLnhtbC5yZWxzJ118fCc8eC8+JykuZ2V0RWxlbWVudHNCeVRhZ05hbWUoJ1JlbGF0aW9uc2hpcCcpKXJl',
'bFtyLmdldEF0dHJpYnV0ZSgnSWQnKV09ci5nZXRBdHRyaWJ1dGUoJ1RhcmdldCcpOwogIGNvbnN0IGNvbD1zPT57bGV0IG49MDtmb3IoY29uc3QgY2ggb2Yg',
'cy5yZXBsYWNlKC9cZC9nLCcnKSluPW4qMjYrY2guY2hhckNvZGVBdCgwKS02NDtyZXR1cm4gbi0xfTsKICBjb25zdCByZXM9W107CiAgZm9yKGNvbnN0IHMg',
'b2YgWChmaWxlc1sneGwvd29ya2Jvb2sueG1sJ118fCc8eC8+JykuZ2V0RWxlbWVudHNCeVRhZ05hbWUoJ3NoZWV0JykpewogICAgY29uc3QgcmlkPXMuZ2V0',
'QXR0cmlidXRlKCdyOmlkJyl8fHMuZ2V0QXR0cmlidXRlTlMoJ2h0dHA6Ly9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9vZmZpY2VEb2N1bWVudC8yMDA2',
'L3JlbGF0aW9uc2hpcHMnLCdpZCcpLHQ9KHJlbFtyaWRdfHwnJykucmVwbGFjZSgvXlwvPyh4bFwvKT8vLCcnKSx4bWw9ZmlsZXNbJ3hsLycrdF07aWYoIXht',
'bCljb250aW51ZTsKICAgIGNvbnN0IHJvd3M9W107Zm9yKGNvbnN0IHJvdyBvZiBYKHhtbCkuZ2V0RWxlbWVudHNCeVRhZ05hbWUoJ3JvdycpKXtjb25zdCBy',
'PVtdO2Zvcihjb25zdCBjIG9mIHJvdy5nZXRFbGVtZW50c0J5VGFnTmFtZSgnYycpKXtjb25zdCB0eT1jLmdldEF0dHJpYnV0ZSgndCcpLHY9Yy5nZXRFbGVt',
'ZW50c0J5VGFnTmFtZSgndicpWzBdPy50ZXh0Q29udGVudD8/Jyc7bGV0IHZhbD10eT09PSdzJz9zc1srdl0/PycnOnR5PT09J2lubGluZVN0cic/Wy4uLmMu',
'Z2V0RWxlbWVudHNCeVRhZ05hbWUoJ3QnKV0ubWFwKHg9PngudGV4dENvbnRlbnQpLmpvaW4oJycpOnY7cltjb2woYy5nZXRBdHRyaWJ1dGUoJ3InKXx8J0Ex',
'JyldPXZhbH0KICAgICAgZm9yKGxldCBpPTA7aTxyLmxlbmd0aDtpKyspaWYocltpXT09PXVuZGVmaW5lZClyW2ldPScnO2lmKHIuc29tZSh4PT5TdHJpbmco',
'eCkudHJpbSgpKSlyb3dzLnB1c2gocil9CiAgICByZXMucHVzaCh7bmFtZTpzLmdldEF0dHJpYnV0ZSgnbmFtZScpLHJvd3N9KX0KICByZXR1cm4gcmVzLmZp',
'bHRlcihzPT5zLnJvd3MubGVuZ3RoKX0KY29uc3QgdGNUc3Y9cm93cz0+cm93cy5tYXAocj0+ci5tYXAoYz0+U3RyaW5nKGM/PycnKS5yZXBsYWNlKC9bXHRc',
'clxuXSsvZywnICcpKS5qb2luKCdcdCcpKS5qb2luKCdcbicpOwpsZXQgdGNTaGVldHM9bnVsbDsKLyog2LTZitiqINis2LHYryDYqNiq2YbYs9mK2YIgIklE',
'JkNvbG9yIC8gSXRlbSAvIE1vZGVsIC8gUXR5LnBlciBtb2RlbCIgKNmD2YQg2LXZhtmBINmE2Ycg2LXZgdmI2YEg2K3Ys9ioINin2YTZhdmI2K/ZitmEKSAq',
'LwpmdW5jdGlvbiB0Y0dyb3VwZWQocm93cyxuYW1lKXsKICBjb25zdCBuPWM9PlN0cmluZyhjPz8nJykudHJpbSgpLnRvTG93ZXJDYXNlKCkucmVwbGFjZSgv',
'XHMrL2csJyAnKTsKICBjb25zdCBoPXJvd3Muc2xpY2UoMCwxMikuZmluZEluZGV4KHI9PnIuc29tZShjPT5uKGMpPT09J2lkJmNvbG9yJykmJnIuc29tZShj',
'PT5uKGMpPT09J21vZGVsJykpO2lmKGg8MClyZXR1cm4gbnVsbDsKICBjb25zdCBIPXJvd3NbaF0ubWFwKG4pLGl4PWs9PkguZmluZEluZGV4KHg9Pmsuc29t',
'ZShhPT54LnN0YXJ0c1dpdGgoYSkpKTsKICBjb25zdCBDPXtpZDppeChbJ2lkJmNvbG9yJ10pLGl0Oml4KFsnaXRlbS9kZXNjcmlwdGlvbiddKSxtb2RlbDpp',
'eChbJ21vZGVsJ10pLHE6aXgoWydxdHkucGVyIG1vZGVsJywncXR5IHBlciBtb2RlbCddKSxnb29kOml4KFsnZ29vZCddKSxkYW06aXgoWydkYW1hZ2VkJ10p',
'LG1pczppeChbJ21pc3NpbmcnXSksd2g6aXgoWyd3YXJlaG91c2Ugc3RvY2snXSksZmluOml4KFsnZmluYWwgc3RvY2snXSksbnQ6aXgoWydub3RlcyddKX07',
'CiAgaWYoQy5pdDwwfHxDLnE8MClyZXR1cm4gbnVsbDsKICBjb25zdCBsb2M9U3RyaW5nKG5hbWV8fCcnKS50cmltKCkuc3BsaXQoL1xzKy8pWzBdLG91dD1b',
'WyfYp9mE2LXZhtmBJywn2KfZhNmG2YjYuSAvINin2YTZhdmI2K/ZitmEJywn2LnYr9ivINin2YTZgti32LknLCfYp9mE2LnYr9ivJywn2KfZhNmF2YjZgti5',
'Jywn2KfZhNit2KfZhNipJywn2KfZhNmF2K3YqtmI2YrYp9iqJywn2YXZhNin2K3YuNin2KonXV07CiAgbGV0IGN1cj1udWxsLHplcm89MDtjb25zdCBnPShy',
'LGspPT5rPDA/Jyc6U3RyaW5nKHJba10/PycnKS50cmltKCk7CiAgZm9yKGNvbnN0IHIgb2Ygcm93cy5zbGljZShoKzEpKXsKICAgIGNvbnN0IGlkPWcocixD',
'LmlkKTtpZihpZCljdXI9e2lkLGVuOmcocixDLml0KSxhcjpTdHJpbmcocltDLml0KzFdPz8nJykudHJpbSgpfTsKICAgIGNvbnN0IHE9cGFyc2VGbG9hdChn',
'KHIsQy5xKSksbW9kZWw9ZyhyLEMubW9kZWwpOwogICAgaWYoIWN1cnx8KCFpZCYmIW1vZGVsJiYhKHE+PTApKSljb250aW51ZTsKICAgIGlmKCEocT4wKSl7',
'aWYoaWR8fG1vZGVsKXplcm8rKztjb250aW51ZX0KICAgIGNvbnN0IG50PVtdO2Zvcihjb25zdFtrLGxdb2ZbWydnb29kJywn2LPZhNmK2YUnXSxbJ2RhbScs',
'J9iq2KfZhNmBJ10sWydtaXMnLCfZhdmB2YLZiNivJ11dKXtjb25zdCB2PWcocixDW2tdKTtpZih2JiZwYXJzZUZsb2F0KHYpPjApbnQucHVzaChsKycgJyt2',
'KX0KICAgIGNvbnN0IHg9ZyhyLEMubnQpO2lmKHgpbnQucHVzaCh4LnJlcGxhY2UoL1xzKlxuXHMqL2csJyAvICcpKTsKICAgIG91dC5wdXNoKFsoY3VyLmVu',
'fHxjdXIuYXIpP2N1ci5lbisoY3VyLmFyPyhjdXIuZW4/JyAtICc6JycpK2N1ci5hcjonJyk6JyjYqNiv2YjZhiDYp9iz2YUg2YHZiiDYp9mE2YXZhNmBKSAn',
'K2N1ci5pZCxtb2RlbD09PSdOL0EnPycnOm1vZGVsLCcxJyxTdHJpbmcocSksbG9jLCcnLCfZg9mI2K8g2KfZhNis2LHYryAnK2N1ci5pZCxudC5qb2luKCcg',
'wrcgJyldKX0KICBvdXQuemVybz16ZXJvO3JldHVybiBvdXR9CmZ1bmN0aW9uIHRjUGlja1NoZWV0KGkpe3RjUm93cz10Y1NoZWV0c1tpXS5yb3dzO2NvbnN0',
'IGdyPXRjR3JvdXBlZCh0Y1Jvd3MsdGNTaGVldHNbaV0ubmFtZSk7aWYoZ3Ipe3RjUm93cz1ncjt0b2FzdCgn2KrZhtiz2YrZgiDYrNix2K8g2YXZgdmH2YjZ',
'hTogJysoZ3IubGVuZ3RoLTEpKycg2KjZhtivJysoZ3IuemVybz8n2Iwg2YjYqtiu2LfZkdmK2KogJytnci56ZXJvKycg2KjZhtivINix2LXZitiv2Ycg2LXZ',
'gdixJzonJykpfSQoJyN0Y1RleHQnKS52YWx1ZT10Y1Rzdih0Y1Jvd3MpO3RjUHJldmlldygpfQphc3luYyBmdW5jdGlvbiB0Y0ZpbGUoZmlsZSl7CiAgdGNT',
'aGVldHM9bnVsbDt0Y1Jvd3M9bnVsbDskKCcjdGNTaGVldEJveCcpLmlubmVySFRNTD0nJzsKICBjb25zdCBidWY9YXdhaXQgZmlsZS5hcnJheUJ1ZmZlcigp',
'OwogIGlmKC9cLnhsc3gkL2kudGVzdChmaWxlLm5hbWUpfHxuZXcgVWludDhBcnJheShidWYuc2xpY2UoMCwyKSkuam9pbigpPT09JzgwLDc1Jyl7CiAgICB0',
'cnl7dGNTaGVldHM9eGxzeFNoZWV0cyhhd2FpdCB1bnppcChidWYpKX1jYXRjaChlKXt0b2FzdCgn2KrYudiw2LEg2YLYsdin2KHYqSDZhdmE2YEgRXhjZWwu',
'INin2YbYs9iu2Yog2KfZhNis2K/ZiNmEINmI2KfZhNi12YLZitmH2Iwg2KPZiCDYp9it2YHYuNmK2YcgQ1NWJyk7cmV0dXJufQogICAgaWYoIXRjU2hlZXRz',
'Lmxlbmd0aCl7dG9hc3QoJ9in2YTZhdmE2YEg2YXZgdmK2YfZiNi0INio2YrYp9mG2KfYqicpO3JldHVybn0KICAgIGlmKHRjU2hlZXRzLmxlbmd0aD4xKXsk',
'KCcjdGNTaGVldEJveCcpLmlubmVySFRNTD1gPHNlbGVjdCBpZD0idGNTaGVldFNlbCIgc3R5bGU9IndpZHRoOmF1dG8iPiR7dGNTaGVldHMubWFwKChzLGkp',
'PT5gPG9wdGlvbiB2YWx1ZT0iJHtpfSI+JHtlc2Mocy5uYW1lKX0gKCR7cy5yb3dzLmxlbmd0aH0g2LXZgSk8L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVj',
'dD5gO2NvbnN0IGJlc3Q9dGNTaGVldHMuZmluZEluZGV4KHM9PnMucm93cy5zbGljZSgwLDEyKS5zb21lKHI9PnIuc29tZShjPT5bJ2lkJmNvbG9yJywuLi5U',
'Q0guaXRlbV0uaW5jbHVkZXMoU3RyaW5nKGMpLnRyaW0oKS50b0xvd2VyQ2FzZSgpKSkpKTtpZihiZXN0Pj0wKSQoJyN0Y1NoZWV0U2VsJykudmFsdWU9YmVz',
'dDt0Y1BpY2tTaGVldCgrJCgnI3RjU2hlZXRTZWwnKS52YWx1ZSl9CiAgICBlbHNlIHRjUGlja1NoZWV0KDApO3JldHVybn0KICBsZXQgdDt0cnl7dD1uZXcg',
'VGV4dERlY29kZXIoJ3V0Zi04Jyx7ZmF0YWw6dHJ1ZX0pLmRlY29kZShidWYpfWNhdGNoKGUpe3Q9bmV3IFRleHREZWNvZGVyKCd3aW5kb3dzLTEyNTYnKS5k',
'ZWNvZGUoYnVmKX0KICAkKCcjdGNUZXh0JykudmFsdWU9dDt0Y1ByZXZpZXcoKX0KLyogLS0tLSByZXBvcnRzIC0tLS0gKi8KY29uc3QgdGNKcGc9dT0+cXJD',
'YW52YXModGNQYXkodSksMjIwKS50b0RhdGFVUkwoJ2ltYWdlL2pwZWcnLC45Mik7CmNvbnN0IHRjTGlzdD0oKT0+dGNVbml0cygpLmZpbHRlcih1PT50Y01h',
'dGNoKHUsdWkudHEpKTsKZnVuY3Rpb24gdGNSZXBvcnQoa2luZCxsaXN0KXsKICBjb25zdCBMPWxpc3R8fHRjTGlzdCgpOwogIGlmKGtpbmQ9PT0nbGFiZWxz',
'JylyZXR1cm57dGl0bGU6J9mF2YTYtdmC2KfYqiBRUiDZhNmE2LnYr9ipJyxzdWI6dG9kYXkoKSsnIMK3ICcrTC5sZW5ndGgrJyDZhdmE2LXZgicsc2VjdGlv',
'bnM6W3toOifZhdmE2LXZgtin2KonLGhlYWRzOlsnUVInLCfYp9mE2YPZiNivJywn2KfZhNi12YbZgScsJ9in2YTYt9mC2YUgLyDYp9mE2YbZiNi5Jywn2LnY',
'r9ivINin2YTZgti32LknXSxyb3dzOkwubWFwKHU9Plt7aW1nOnRjSnBnKHUpfSx1Lm5vLHUuaXRlbSx1Lm1vZGVsLHUucGllY2VzXSl9XSxzaWduOltdfTsK',
'ICByZXR1cm57dGl0bGU6J9is2LHYryDYp9mE2LnYr9ipJyxzdWI6dG9kYXkoKSsnIMK3ICcrTC5sZW5ndGgrJyDZiNit2K/YqScsc2VjdGlvbnM6W3toOifZ',
'gtin2KbZhdipINin2YTYrNix2K8nLGhlYWRzOlsn2YUnLCfYp9mE2YPZiNivJywn2KfZhNi12YbZgScsJ9in2YTYt9mC2YUgLyDYp9mE2YbZiNi5Jywn2KfZ',
'hNmC2LfYuScsJ9in2YTYudiv2K8nLCfYp9mE2YXZiNmC2LknLCfYp9mE2KrZiNmB2LEnLCfYp9mE2LnYr9ivINin2YTZgdi52YTZiicsJ9mF2YTYp9it2LjY',
'p9iqINin2YTYrNix2K8nXSxyb3dzOkwubWFwKCh1LGkpPT5baSsxLHUubm8sdS5pdGVtLHUubW9kZWwsdS5waWVjZXMsdS5xdHksdS5sb2MsdGNPdXQodSk/',
'J9mF2LkgJyt0Y091dCh1KS53aG86J9mF2KrYp9itJywnJywnJ10pfV0sc2lnbjpbJ9ij2YXZitmGINin2YTZhdiu2LLZhicsJ9in2YTZhdix2KfYrNi5J119',
'Owp9CmZ1bmN0aW9uIHRjRm91bmQodCl7Y29uc3Qgbm89U3RyaW5nKHQpLnRyaW0oKS5zcGxpdCgnfCcpLnBvcCgpLnRyaW0oKS50b0xvd2VyQ2FzZSgpLHU9',
'ZXh0cmEudGNhdC5maW5kKHg9PlN0cmluZyh4Lm5vKS50b0xvd2VyQ2FzZSgpPT09bm8pO2lmKCF1KXt0b2FzdCgn2YTYpyDYqtmI2KzYryDYudiv2Kkg2KjY',
'p9mE2YPZiNivICcrbm8uc2xpY2UoMCwzMCkpO3JldHVybn1zdG9wQ2FtKCk7bmF2aWdhdG9yLnZpYnJhdGU/Lig4MCk7aWYodmlldyE9PSd0Y2F0Jyl7dmll',
'dz0ndGNhdCc7cmVuZGVyKCl9dGNWaWV3KHUuaWQpfQoKLyogLS0tLS0tLS0tLSBsYWJlbHMgJiBleHBvcnQgLS0tLS0tLS0tLSAqLwpmdW5jdGlvbiBxckNh',
'bnZhcyh0ZXh0LHB4KXtjb25zdCBxPXFyY29kZSgwLCdNJyk7cS5hZGREYXRhKHRleHQpO3EubWFrZSgpO2NvbnN0IG49cS5nZXRNb2R1bGVDb3VudCgpLG09',
'bis4LHM9TWF0aC5tYXgoMSxNYXRoLmZsb29yKHB4L20pKSxjPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2NhbnZhcycpO2Mud2lkdGg9Yy5oZWlnaHQ9bSpz',
'O2NvbnN0IGc9Yy5nZXRDb250ZXh0KCcyZCcpO2cuZmlsbFN0eWxlPScjZmZmJztnLmZpbGxSZWN0KDAsMCxjLndpZHRoLGMuaGVpZ2h0KTtnLmZpbGxTdHls',
'ZT0nIzAwMCc7Zm9yKGxldCByPTA7cjxuO3IrKylmb3IobGV0IGs9MDtrPG47aysrKWlmKHEuaXNEYXJrKHIsaykpZy5maWxsUmVjdCgoays0KSpzLChyKzQp',
'KnMscyxzKTtyZXR1cm4gY30KY29uc3QgcGF5bG9hZD1pPT4nQkVOQkFOfElURU18JytpLmlkOwpjb25zdCBsYWJlbExpc3Q9KCk9PklURU1TLmZpbHRlcihp',
'PT5tYXRjaChpLHVpLmxxKSk7CmZ1bmN0aW9uIGxhYmVsR3JpZCgpe2NvbnN0IEw9bGFiZWxMaXN0KCkscGc9cGFnZXIoTC5sZW5ndGgsMjQpO3JldHVybiBg',
'PGRpdiBjbGFzcz0ibGFiZWxzIj4ke0wuc2xpY2UodWkucGFnZSoyNCx1aS5wYWdlKjI0KzI0KS5tYXAoaT0+YDxkaXYgY2xhc3M9InFyIiBkYXRhLWlkPSIk',
'e2VzYyhpLmlkKX0iPjxkaXYgZGlyPSJsdHIiPjxiPiR7ZXNjKGkuY29kZSl9PC9iPjwvZGl2PjxkaXYgZGlyPSJsdHIiIHN0eWxlPSJmb250LXNpemU6MTFw',
'eCI+JHtlc2MoaS5uYW1lKX08L2Rpdj48ZGl2IGRpcj0ibHRyIj4ke2VzYyhpLmlkKX08L2Rpdj48L2Rpdj5gKS5qb2luKCcnKXx8J9mE2Kcg2KrZiNis2K8g',
'2KPYtdmG2KfZgSDZhdi32KfYqNmC2KknfTwvZGl2PiR7cGd9YH0KY29uc3QgZHJhd1FSPSgpPT4kJCgnLnFyJykuZm9yRWFjaChlPT5lLnByZXBlbmQocXJD',
'YW52YXMocGF5bG9hZChCWVtlLmRhdGFzZXQuaWRdKSwyMjApKSk7ClZJRVdTLmxhYmVscz0oKT0+YDxkaXYgY2xhc3M9ImNhcmQiPjxkaXYgY2xhc3M9InJv',
'dyIgc3R5bGU9Im1hcmdpbi1ib3R0b206MTJweCI+PGxhYmVsPtio2K3YqyDYqNin2YTZg9mI2K8g2KPZiCDYp9mE2YjYtdmBINij2Ygg2KfZhNmF2YjZgti5',
'PGlucHV0IGlkPSJscSIgdmFsdWU9IiR7ZXNjKHVpLmxxKX0iPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIgZGF0YS1hY3Q9InNoZWV0Ij7YrdmB',
'2Lgg2YXZhNi12YLYp9iqINin2YTYtdmB2K3YqSDZg9i12YjYsdipPC9idXR0b24+PC9kaXY+PHAgY2xhc3M9Im11dCI+2KfZhNmF2YTYtdmC2KfYqiDYqNmG',
'2YHYsyDYtdmK2LrYqSDYp9mE2LTZitiq2Iwg2YHYp9mE2YXZhNi12YLYp9iqINin2YTZhdi32KjZiNi52Kkg2YLYqNmEINmD2K/ZhyDYqti02KrYutmELjwv',
'cD48ZGl2IGlkPSJsaXN0Ij4ke2xhYmVsR3JpZCgpfTwvZGl2PjwvZGl2PmA7CkFGVEVSLmxhYmVscz1kcmF3UVI7CmFzeW5jIGZ1bmN0aW9uIHNhdmUoZmls',
'ZW5hbWUsZGF0YSl7CiAgaWYoZGwpe3RyeXthd2FpdCBkbC5zYXZlKHtmaWxlbmFtZSxkYXRhfSl9Y2F0Y2goZSl7aWYoZS5jb2RlIT09J2RlY2xpbmVkJyl0',
'b2FzdCgn2KrYudiw2LEg2KfZhNit2YHYuCDZh9mG2KcnKX1yZXR1cm59CiAgaWYod2luZG93LmNsYXVkZSl7dG9hc3QoJ9in2YTYrdmB2Lgg2LrZitixINmF',
'2KrYp9itINmB2Yog2YfYsNinINin2YTYudix2LYnKTtyZXR1cm59CiAgY29uc3QgYT1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdhJyk7YS5ocmVmPVVSTC5j',
'cmVhdGVPYmplY3RVUkwoZGF0YSk7YS5kb3dubG9hZD1maWxlbmFtZTthLmNsaWNrKCk7Cn0KZnVuY3Rpb24gc2hlZXQoKXsKICBjb25zdCBMPWxhYmVsTGlz',
'dCgpLnNsaWNlKHVpLnBhZ2UqMjQsdWkucGFnZSoyNCsyNCk7aWYoIUwubGVuZ3RoKXJldHVybjsKICBjb25zdCBjb2xzPTQsdz0zMDAsaD0zNjAsYz1kb2N1',
'bWVudC5jcmVhdGVFbGVtZW50KCdjYW52YXMnKTtjLndpZHRoPWNvbHMqdztjLmhlaWdodD1NYXRoLmNlaWwoTC5sZW5ndGgvY29scykqaDtjb25zdCBnPWMu',
'Z2V0Q29udGV4dCgnMmQnKTtnLmZpbGxTdHlsZT0nI2ZmZic7Zy5maWxsUmVjdCgwLDAsYy53aWR0aCxjLmhlaWdodCk7Zy50ZXh0QWxpZ249J2NlbnRlcic7',
'Zy5kaXJlY3Rpb249J2x0cic7CiAgTC5mb3JFYWNoKChpLGspPT57Y29uc3QgeD1rJWNvbHMqdyx5PU1hdGguZmxvb3Ioay9jb2xzKSpoLHE9cXJDYW52YXMo',
'cGF5bG9hZChpKSwyNTApO2cuZHJhd0ltYWdlKHEseCsody1xLndpZHRoKS8yLHkrOCk7Zy5maWxsU3R5bGU9JyMwMDAnO2cuZm9udD0nYm9sZCAyMnB4IHNh',
'bnMtc2VyaWYnO2cuZmlsbFRleHQoaS5jb2RlLHgrdy8yLHkrMjg1LHctMTYpO2cuZm9udD0nMTdweCBzYW5zLXNlcmlmJztnLmZpbGxUZXh0KGkubmFtZSx4',
'K3cvMix5KzMxMix3LTE2KTtnLmZpbGxUZXh0KGkuaWQseCt3LzIseSszMzgpO2cuc3Ryb2tlU3R5bGU9JyNiYmInO2cuc3Ryb2tlUmVjdCh4KzQseSs0LHct',
'OCxoLTgpfSk7CiAgYy50b0Jsb2IoYj0+c2F2ZSgncXItbGFiZWxzLScrKHVpLnBhZ2UrMSkrJy5wbmcnLGIpKTsKfQpmdW5jdGlvbiBjc3YobmFtZSxyb3dz',
'KXtjb25zdCBxPXY9PntsZXQgcz1TdHJpbmcodj8/JycpO2lmKHR5cGVvZiB2IT09J251bWJlcicmJi9eWz0rXC1AXS8udGVzdChzKSlzPSInIitzO3JldHVy',
'biAnIicrcy5yZXBsYWNlKC8iL2csJyIiJykrJyInfTtzYXZlKG5hbWUsbmV3IEJsb2IoWyfvu78nK3Jvd3MubWFwKHI9PnIubWFwKHEpLmpvaW4oJywnKSku',
'am9pbignXHJcbicpXSx7dHlwZTondGV4dC9jc3YnfSkpfQoKLyogLS0tLS0tLS0tLSBwcmludGFibGUgcmVwb3J0cyAtLS0tLS0tLS0tICovCmNvbnN0IFBU',
'WVBFUz17aW52OifYrNix2K8g2LTZh9ix2Yog2YPYp9mF2YQ6INin2YHYqtiq2KfYrdmKINmI2YjYp9ix2K8g2YjYtdin2K/YsSDZiNiu2KrYp9mF2Yog2YjY',
'qtin2YTZgScsbW92ZXM6J9iq2YLYsdmK2LEg2K3YsdmD2KfYqiDYp9mE2LTZh9ixJyxtb250aGx5OifZhdmE2K7YtSDYp9mE2LTZh9ixJyxjdXN0b2R5OifY',
'p9iz2KrZhdin2LHYqSDYudmH2K/YqSDYtNiu2LXZitipJyxzaGVldDon2YjYsdmC2Kkg2KzYsdivINmE2YTYqti52KjYptipJyxzZXNzaW9uOifZhtiq2YrY',
'rNipINis2YTYs9ipINin2YTYrNix2K8nLGRpZmY6J9mB2LHZiNmC2KfYqiDYp9mE2KzYsdivINiu2YTYp9mEINin2YTYtNmH2LEnfTsKY29uc3QgREFURUQ9',
'WydpbnYnLCdtb250aGx5JywnbW92ZXMnLCdkaWZmJ107CmNvbnN0IG1vbnRoTmFtZT15bT0+bmV3IERhdGUoeW0rJy0wMVQxMjowMCcpLnRvTG9jYWxlRGF0',
'ZVN0cmluZyhCQkwubGFuZz09PSdlbic/J2VuLUdCJzonYXItRUcnLHttb250aDonbG9uZycseWVhcjonbnVtZXJpYyd9KTsKY29uc3QgbW9udGhMaXN0PSgp',
'PT5bLi4ubmV3IFNldChtb3ZlcygpLm1hcChtPT5TdHJpbmcobS5kYXRlKS5zbGljZSgwLDcpKS5jb25jYXQodG9kYXkoKS5zbGljZSgwLDcpLHVpLnBNb250',
'aCkpXS5maWx0ZXIoeD0+L15cZHs0fS1cZHsyfSQvLnRlc3QoeCkpLnNvcnQoKS5yZXZlcnNlKCk7CmNvbnN0IG12PSgpPT5tb3ZlcygpLmZpbHRlcihtPT5T',
'dHJpbmcobS5kYXRlKS5zdGFydHNXaXRoKHVpLnBNb250aCkmJighdWkucFdofHxtLndoPT09dWkucFdoKSkuc29ydCgoYSxiKT0+YS5kYXRlLmxvY2FsZUNv',
'bXBhcmUoYi5kYXRlKSk7CmNvbnN0IG5tPWlkPT5CWVtpZF0/Lm5hbWV8fGlkLGNkPWlkPT5CWVtpZF0/LmNvZGV8fGlkOwpjb25zdCBiYWxBdD0oaWQsdyx5',
'bSk9PlRYLnJlZHVjZSgocyx0KT0+dC5pdGVtPT09aWQmJnQud2g9PT13JiZTdHJpbmcodC5kYXRlKS5zbGljZSgwLDcpPnltP3MtKFRZUEVTW3QudHlwZV0/',
'LlsxXXx8MCkqbnVtKHQucXR5KTpzLGF2KGlkLHcpKTsKY29uc3QgTUhFQUQ9WyfYp9mE2KrYp9ix2YrYricsJ9in2YTYrdix2YPYqScsJ9in2YTZhdiu2LLZ',
'hicsJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmD2YXZitipJywn2LHZgtmFINin2YTYpdiw2YYnLCfYp9mE2YXYs9iq2YTZhScsJ9in2YTZhdmI',
'2YLYuSddOwpjb25zdCBtcm93PW09PlttLmRhdGUsdG5hbWUobS50eXBlKSxtLndofHwn4oCUJyxjZChtLml0ZW0pLG5tKG0uaXRlbSksZm10KG0ucXR5KSxt',
'LnJlZnx8JycsbS5yZWN2fHwnJyxtLmxvY3x8JyddOwpmdW5jdGlvbiBidWlsZFJlcG9ydCgpewogIGNvbnN0IHQ9dWkucFR5cGUsd2hzPXVpLnBXaD9bdWku',
'cFdoXTpXSCxSPXt0aXRsZTpQVFlQRVNbdF0sc3ViOicnLHNlY3Rpb25zOltdLHNpZ246WyfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfYp9mE2YXZh9mG2K/Y',
'syDYp9mE2YXYs9ik2YjZhCcsJ9mF2K/ZitixINin2YTZhdiu2KfYstmGJ119OwogIGNvbnN0IGRhdGVkPURBVEVELmluY2x1ZGVzKHQpOwogIFIuc3ViPShk',
'YXRlZD8n2LTZh9ixICcrbW9udGhOYW1lKHVpLnBNb250aCk6J9iq2KfYsdmK2K4gJyt0b2RheSgpKSsnIMK3ICcrKHVpLnBXaD8n2YXYrtiy2YYgJyt1aS5w',
'V2g6J9in2YTZhdiu2LLZhtmK2YYnKTsKICBjb25zdCBpdGVtcz1JVEVNUy5maWx0ZXIoaT0+ISh0PT09J3NoZWV0JyYmdWkucExvYyl8fHdocy5zb21lKHc9',
'PlN0cmluZyh3PT09J0FCRVNPJz9pLmxvY0E6aS5sb2NCKS50b0xvd2VyQ2FzZSgpLmluY2x1ZGVzKHVpLnBMb2MudG9Mb3dlckNhc2UoKSkpKTsKICBpZih0',
'PT09J21vdmVzJylSLnNlY3Rpb25zLnB1c2goe2g6J9in2YTYrdix2YPYp9iqICgnK212KCkubGVuZ3RoKycpJyxoZWFkczpNSEVBRCxyb3dzOm12KCkubWFw',
'KG1yb3cpfSk7CiAgaWYodD09PSdkaWZmJylSLnNlY3Rpb25zLnB1c2goe2g6J9iq2LPZiNmK2KfYqiDYp9mE2KzYsdivJyxoZWFkczpNSEVBRCxyb3dzOm12',
'KCkuZmlsdGVyKG09PlN0cmluZyhtLnR5cGUpLnN0YXJ0c1dpdGgoJ1N0b2NrIEFkanVzdG1lbnQnKSkubWFwKG1yb3cpfSk7CiAgaWYodD09PSdzaGVldCcp',
'e2NvbnN0IHJvd3M9W107Zm9yKGNvbnN0IHcgb2Ygd2hzKWZvcihjb25zdCBpIG9mIGl0ZW1zKXJvd3MucHVzaChbcm93cy5sZW5ndGgrMSx3LGNkKGkuaWQp',
'LGkubmFtZSwodz09PSdBQkVTTyc/aS5sb2NBOmkubG9jQil8fCcnLGkudW5pdCwuLi4odWkuYmxpbmQ/W106W2ZtdChhdihpLmlkLHcpKV0pLCcnLCcnLCcn',
'XSk7CiAgICBSLnNlY3Rpb25zLnB1c2goe2g6J9in2YTYo9i12YbYp9mBICgnK3Jvd3MubGVuZ3RoKycpJyxoZWFkczpbJ9mFJywn2KfZhNmF2K7YstmGJywn',
'2KfZhNmD2YjYrycsJ9in2YTZiNi12YEnLCfYp9mE2YXZiNmC2LknLCfYp9mE2YjYrdiv2KknLC4uLih1aS5ibGluZD9bXTpbJ9ix2LXZitivINin2YTZhti4',
'2KfZhSddKSwn2KfZhNi52K/YryDYp9mE2YHYudmE2YonLCfYp9mE2YHYsdmCJywn2YXZhNin2K3YuNin2KonXSxyb3dzfSk7Ui5zaWduPVsn2KfZhNmC2KfY',
'ptmFINio2KfZhNis2LHYrycsJ9ij2YXZitmGINin2YTZhdiu2LLZhicsJ9mF2K/ZitixINin2YTZhdiu2KfYstmGJ119CiAgaWYodD09PSdzZXNzaW9uJyl7',
'Y29uc3Qgcm93cz1PYmplY3QuZW50cmllcyh1aS5kb25lKS5tYXAoKFtrLGRdKT0+e2NvbnN0W2lkLHddPWsuc3BsaXQoJ3wnKTtyZXR1cm5bdyxjZChpZCks',
'bm0oaWQpLGZtdChkLnN5cyksZm10KGQuYWN0KSxmbXQoZC5hY3QtZC5zeXMpLGQuYWN0PT09ZC5zeXM/J9mF2LfYp9io2YInOmQuYWN0PmQuc3lzPyfYstmK',
'2KfYr9ipJzon2LnYrNiyJ119KS5maWx0ZXIocj0+IXVpLnBXaHx8clswXT09PXVpLnBXaCk7CiAgICBSLnN1Yj0n2KrYp9ix2YrYriAnK3RvZGF5KCk7Ui5z',
'ZWN0aW9ucy5wdXNoKHtoOifYp9mE2KPYtdmG2KfZgSDYp9mE2KrZiiDYqtmFINis2LHYr9mH2KcgKCcrcm93cy5sZW5ndGgrJyknLGhlYWRzOlsn2KfZhNmF',
'2K7YstmGJywn2KfZhNmD2YjYrycsJ9in2YTZiNi12YEnLCfYp9mE2YbYuNin2YUnLCfYp9mE2YHYudmE2YonLCfYp9mE2YHYsdmCJywn2KfZhNmG2KrZitis',
'2KknXSxyb3dzfSk7Ui5zaWduPVsn2KfZhNmC2KfYptmFINio2KfZhNis2LHYrycsJ9ij2YXZitmGINin2YTZhdiu2LLZhicsJ9mF2K/ZitixINin2YTZhdiu',
'2KfYstmGJ119CiAgaWYodD09PSdpbnYnKXsKICAgIGNvbnN0IHltPXVpLnBNb250aDsKICAgIGlmKHltPCcyMDI2LTEyJylSLnNlY3Rpb25zLnB1c2goe2g6',
'J9in2YTYrNix2K8g2KfZhNi02YfYsdmKINin2YTZg9in2YXZhCDZitio2K/YoyDZhdmGINiv2YrYs9mF2KjYsSAyMDI2ICjYsdi12YrYryDYo9mI2YQg2KfZ',
'hNmF2K/YqSAzMCDZhtmI2YHZhdio2LEpLiDYp9iu2KrYsSDYr9mK2LPZhdio2LEg2KPZiCDYqNi52K/ZhycsaGVhZHM6WyfigJQnXSxyb3dzOltdfSk7CiAg',
'ICBlbHNlewogICAgICBjb25zdCBBPXt9LGc9az0+QVtrXXx8KEFba109e2lubjowLG91dDowLGxhdGVyOjAsZG06MCxsZDowfSk7CiAgICAgIGZvcihjb25z',
'dCB4IG9mIFRYKXtjb25zdCBtbz1TdHJpbmcoeC5kYXRlKS5zbGljZSgwLDcpLGE9Zyh4Lml0ZW0rJ3wnK3gud2gpLGU9KFRZUEVTW3gudHlwZV0/LlsxXXx8',
'MCkqbnVtKHgucXR5KSxxPW51bSh4LnF0eSk7CiAgICAgICAgaWYobW8+eW0pe2EubGF0ZXIrPWU7aWYoeC50eXBlPT09J0RhbWFnZWQgUmV0dXJuJylhLmxk',
'Kz1xO2lmKHgudHlwZT09PSdEYW1hZ2VkIERpc3Bvc2FsJylhLmxkLT1xfQogICAgICAgIGVsc2UgaWYobW89PT15bSl7ZT4wP2EuaW5uKz1lOmEub3V0LT1l',
'O2lmKHgudHlwZT09PSdEYW1hZ2VkIFJldHVybicpYS5kbSs9cX19CiAgICAgIGNvbnN0IHJvd3M9W10sdG90PVswLDAsMCwwLDAsMF07CiAgICAgIGZvcihj',
'b25zdCBpIG9mIGl0ZW1zKWZvcihjb25zdCB3IG9mIHdocyl7Y29uc3Qgcz1TVFtpLmlkKyd8Jyt3XSxhPWcoaS5pZCsnfCcrdyksY2xvc2U9cy5hdi1hLmxh',
'dGVyLG9wZW49Y2xvc2UtYS5pbm4rYS5vdXQsZEVuZD1zLmRhbS1hLmxkLHY9W29wZW4sYS5pbm4sYS5vdXQsY2xvc2UsYS5kbSxkRW5kXTsKICAgICAgICBp',
'Zih1aS5wQWN0aXZlJiYhdi5zb21lKHg9PngpKWNvbnRpbnVlO3YuZm9yRWFjaCgoeCxrKT0+dG90W2tdKz14KTtyb3dzLnB1c2goW2kuY29kZSxpLm5hbWUs',
'aS51bml0LHcsLi4udi5tYXAoZm10KV0pfQogICAgICByb3dzLnB1c2goWycnLCfYp9mE2KXYrNmF2KfZhNmKJywnJywnJywuLi50b3QubWFwKGZtdCldKTsK',
'ICAgICAgUi5zZWN0aW9ucy5wdXNoKHtoOifYp9mE2KzYsdivINin2YTZg9in2YXZhCAoJysocm93cy5sZW5ndGgtMSkrJyDYqNmG2K8pIOKAlCDYp9mE2LHY',
'tdmK2K8g2KfZhNin2YHYqtiq2KfYrdmKINmI2KfZhNiu2KrYp9mF2Yog2YfZiCDYp9mE2YXYqtin2K0g2YHZgti3ICjYqNiv2YjZhiDYp9mE2KrYp9mE2YEp',
'JyxoZWFkczpbJ9in2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KfZhNmI2K3Yr9ipJywn2KfZhNmF2K7YstmGJywn2KfZhNix2LXZitivINin2YTYp9mB2KrY',
'qtin2K3ZiiAo2KjYr9mI2YYg2KfZhNiq2KfZhNmBKScsJ9mI2KfYsdivJywn2LXYp9iv2LEnLCfYp9mE2LHYtdmK2K8g2KfZhNiu2KrYp9mF2YonLCfYqtin',
'2YTZgSDYp9mE2LTZh9ixJywn2KXYrNmF2KfZhNmKINin2YTYqtin2YTZgSDYotiu2LEg2KfZhNi02YfYsSddLHJvd3N9KTsKICAgICAgUi5zZWN0aW9ucy5w',
'dXNoKHtoOifYp9mE2LnZhtin2LXYsSDYp9mE2KrYp9mE2YHYqSDYrtmE2KfZhCDYp9mE2LTZh9ixJyxoZWFkczpbJ9in2YTYqtin2LHZitiuJywn2KfZhNmD',
'2YjYrycsJ9in2YTZiNi12YEnLCfYp9mE2YXYrtiy2YYnLCfYp9mE2YPZhdmK2KknLCfYp9mE2LPZitix2YrYp9mEJywn2LHZgtmFINin2YTYpdiw2YYnLCfY',
'p9mE2YXZiNmC2LknXSxyb3dzOm12KCkuZmlsdGVyKG09Pm0udHlwZT09PSdEYW1hZ2VkIFJldHVybicpLm1hcChtPT5bbS5kYXRlLGNkKG0uaXRlbSksbm0o',
'bS5pdGVtKSxtLndofHwn4oCUJyxmbXQobS5xdHkpLG0uc2VyaWFsfHwnJyxtLnJlZnx8JycsbS5sb2N8fCcnXSl9KTsKICAgIH0KICAgIFIuc2lnbj1bJ9ij',
'2YXZitmGINin2YTZhdiu2LLZhicsJ9in2YTZhdmH2YbYr9izINin2YTZhdiz2KTZiNmEJywn2YXYr9mK2LEg2KfZhNmF2K7Yp9iy2YYnXTsKICB9CiAgaWYo',
'dD09PSdjdXN0b2R5Jyl7CiAgICBjb25zdCBvcGVuPWV4dHJhLnRvb2xzLmZpbHRlcih4PT4heC5iYWNrJiYoIXVpLnBXaHx8eC53aD09PXVpLnBXaCkmJigh',
'dWkucFBlcnNvbnx8eC53aG89PT11aS5wUGVyc29uKSkscGVvcGxlPVsuLi5uZXcgU2V0KG9wZW4ubWFwKHg9Pngud2hvKSldLnNvcnQoKTsKICAgIFIuc3Vi',
'PSfYqtin2LHZitiuICcrdG9kYXkoKTtSLnNpZ249W107CiAgICBmb3IoY29uc3QgcCBvZiBwZW9wbGUpUi5zZWN0aW9ucy5wdXNoKHtoOifYp9mE2LnZh9iv',
'2Kkg2KfZhNi02K7YtdmK2Kk6ICcrcCxwYjp0cnVlLGhlYWRzOlsn2YUnLCfZg9mI2K8g2KfZhNij2K/Yp9ipJywn2KfZhNij2K/Yp9ipIC8g2KfZhNis2YfY',
'p9iyJywn2KfZhNix2YLZhSDYp9mE2KrYs9mE2LPZhNmKJywn2KfZhNmF2K7YstmGJywn2KrYp9ix2YrYriDYp9mE2LXYsdmBJywn2YXZiNi52K8g2KfZhNil',
'2LHYrNin2LknLCfYsdmC2YUg2KfZhNil2LDZhiddLHJvd3M6b3Blbi5maWx0ZXIoeD0+eC53aG89PT1wKS5tYXAoKHgsayk9PltrKzEseC5jb2RlLHgubmFt',
'ZSx4LnNlcmlhbCx4LndoLHguZGF0ZSx4LmR1ZXx8JycseC5yZWZ8fCcnXSkscGxlZGdlOifYo9mC2LEg2KPZhtinICcrcCsnINio2KfYs9iq2YTYp9mFINin',
'2YTYo9iv2YjYp9iqINmI2KfZhNmF2LnYr9in2Kog2KfZhNmF2KjZitmG2Kkg2KPYudmE2KfZhyDYqNit2KfZhNipINiz2YTZitmF2KnYjCDZiNij2KrYudmH',
'2K8g2KjYp9mE2YXYrdin2YHYuNipINi52YTZitmH2Kcg2YjYpdi52KfYr9iq2YfYpyDYudmG2K8g2KfZhNi32YTYqCDYo9mIINi52YbYryDYp9mG2KrZh9in',
'2KEg2KfZhNi52YXZhNiMINmI2KPYqtit2YXZhCDZhdiz2KTZiNmE2YrYqSDZgdmC2K/Zh9inINij2Ygg2KrZhNmB2YfYpy4nLHNpZ246WyfYp9mE2YXYs9iq',
'2YTZhTogJytwLCfYo9mF2YrZhiDYp9mE2YXYrtiy2YYnLCfYp9mE2YXZh9mG2K/YsyDYp9mE2YXYs9ik2YjZhCddfSk7CiAgICBpZighcGVvcGxlLmxlbmd0',
'aClSLnNlY3Rpb25zLnB1c2goe2g6J9mE2Kcg2KrZiNis2K8g2LnZh9ivINmF2YHYqtmI2K3YqScsaGVhZHM6WyfigJQnXSxyb3dzOltdfSk7CiAgfQogIGlm',
'KHQ9PT0nbW9udGhseScpewogICAgY29uc3QgTT1tdigpLHN1bT0odyx0eXBlcyk9Pk0uZmlsdGVyKG09Pm0ud2g9PT13JiZ0eXBlcy5pbmNsdWRlcyhtLnR5',
'cGUpKS5yZWR1Y2UoKHMsbSk9PnMrbnVtKG0ucXR5KSwwKTsKICAgIGNvbnN0IGxpbmVzPVtbJ9in2YTYtdix2YEnLFsnSXNzdWUnXV0sWyfYp9iz2KrZhNin',
'2YUg2KjYttin2LnYqScsWydSZWNlaXB0JywnU2hpcG1lbnQgUmVjZWlwdCddXSxbJ9iq2K3ZiNmK2YQg2LXYp9iv2LEnLFsnVHJhbnNmZXIgT3V0J11dLFsn',
'2KrYrdmI2YrZhCDZiNin2LHYrycsWydUcmFuc2ZlciBJbiddXSxbJ9il2LHYrNin2Lkg2LPZhNmK2YUg2YTZhNmF2K7YstmGJyxbJ1JldHVybiB0byBTdG9j',
'ayddXSxbJ9il2LHYrNin2Lkg2KrYp9mE2YEnLFsnRGFtYWdlZCBSZXR1cm4nXV0sWyfYqtiz2YjZitipINis2LHYryDYqNin2YTYstmK2KfYr9ipJyxbJ1N0',
'b2NrIEFkanVzdG1lbnQgKCspJ11dLFsn2KrYs9mI2YrYqSDYrNix2K8g2KjYp9mE2LnYrNiyJyxbJ1N0b2NrIEFkanVzdG1lbnQgKC0pJ11dXTsKICAgIFIu',
'c2VjdGlvbnMucHVzaCh7aDon2YXZhNiu2LUg2KfZhNi02YfYsSAo2YPZhdmK2KfYqiknLGhlYWRzOlsn2KfZhNio2YrYp9mGJywuLi53aHMsJ9in2YTYpdis',
'2YXYp9mE2YonXSxyb3dzOmxpbmVzLm1hcCgoW2wsdHldKT0+e2NvbnN0IHE9d2hzLm1hcCh3PT5zdW0odyx0eSkpO3JldHVybltsLC4uLnEubWFwKGZtdCks',
'Zm10KHEucmVkdWNlKChhLGMpPT5hK2MsMCkpXX0pfSk7CiAgICBjb25zdCB1c2VkPXt9O00uZmlsdGVyKG09Pm0udHlwZT09PSdJc3N1ZScpLmZvckVhY2go',
'bT0+dXNlZFttLml0ZW1dPSh1c2VkW20uaXRlbV18fDApK251bShtLnF0eSkpOwogICAgY29uc3QgdG9wPU9iamVjdC5lbnRyaWVzKHVzZWQpLnNvcnQoKGEs',
'Yik9PmJbMV0tYVsxXSk7CiAgICBSLnNlY3Rpb25zLnB1c2goe2g6J9ij2YPYq9ixINin2YTYo9i12YbYp9mBINi12LHZgdmL2KcnLGhlYWRzOlsn2KfZhNmD',
'2YjYrycsJ9in2YTZiNi12YEnLCfYp9mE2YXYtdix2YjZgScsJ9in2YTYsdi12YrYryDYp9mE2K3Yp9mE2YonLCfYp9mE2K3Yp9mE2Kkg2KfZhNit2KfZhNmK',
'2KknXSxyb3dzOnRvcC5zbGljZSgwLDE1KS5tYXAoKFtpZCxxXSk9Pntjb25zdCBpPUJZW2lkXTtyZXR1cm5bY2QoaWQpLG5tKGlkKSxmbXQocSksaT9mbXQo',
'YXYoaWQsdWkucFdoKSk6JycsaT9TTkFNRVtzdGF0dXMoaSx1aS5wV2gpXTonJ119KX0pOwogICAgUi5zZWN0aW9ucy5wdXNoKHtoOifYo9i12YbYp9mBINi1',
'2Y/YsdmB2Kog2K7ZhNin2YQg2KfZhNi02YfYsSDZiNix2LXZitiv2YfYpyDYp9mE2K3Yp9mE2Yog2YbYp9mC2LUnLGhlYWRzOlsn2KfZhNmD2YjYrycsJ9in',
'2YTZiNi12YEnLCfYp9mE2LHYtdmK2K8g2KfZhNit2KfZhNmKJywn2KfZhNit2K8g2KfZhNij2K/ZhtmJJ10scm93czp0b3AuZmlsdGVyKChbaWRdKT0+Qllb',
'aWRdJiZzdGF0dXMoQllbaWRdLHVpLnBXaCkhPT0nT0snKS5tYXAoKFtpZF0pPT5bY2QoaWQpLG5tKGlkKSxmbXQoYXYoaWQsdWkucFdoKSksZm10KG1pbk9m',
'KEJZW2lkXSkpXSl9KTsKICAgIGNvbnN0IHBlbmQ9VFguZmlsdGVyKHg9PlN0cmluZyh4LmRhdGUpLnN0YXJ0c1dpdGgodWkucE1vbnRoKSYmKCF1aS5wV2h8',
'fHgud2g9PT11aS5wV2gpJiZjaGVjayh4KSk7CiAgICBSLnNlY3Rpb25zLnB1c2goe2g6J9it2LHZg9in2Kog2KrYrdiq2KfYrCDZhdix2KfYrNi52KknLGhl',
'YWRzOlsn2KfZhNiq2KfYsdmK2K4nLCfYp9mE2K3YsdmD2KknLCfYp9mE2YjYtdmBJywn2LHZgtmFINin2YTYpdiw2YYnLCfYp9mE2YXZhNin2K3YuNipJ10s',
'cm93czpwZW5kLm1hcCh4PT5beC5kYXRlLHRuYW1lKHgudHlwZSksbm0oeC5pdGVtKSx4LnJlZnx8JycsY2hlY2soeCldKX0pOwogICAgUi5zZWN0aW9ucy5w',
'dXNoKHtoOifYudmH2K8g2KfZhNij2K/ZiNin2Kog2KfZhNmF2YHYqtmI2K3YqSDYrdin2YTZitmL2KcnLGhlYWRzOlsn2KfZhNij2K/Yp9ipJywn2KfZhNmF',
'2LPYqtmE2YUnLCfYp9mE2YXYrtiy2YYnLCfYqtin2LHZitiuINin2YTYtdix2YEnLCfZhdmI2LnYryDYp9mE2KXYsdis2KfYuSddLHJvd3M6ZXh0cmEudG9v',
'bHMuZmlsdGVyKHg9PiF4LmJhY2smJighdWkucFdofHx4LndoPT09dWkucFdoKSkubWFwKHg9Plt4Lm5hbWUseC53aG8seC53aCx4LmRhdGUseC5kdWV8fCcn',
'XSl9KTsKICB9CiAgcmV0dXJuIFI7Cn0KY29uc3QgdGJsPShoZWFkcyxyb3dzKT0+YDx0YWJsZT48dGhlYWQ+PHRyPiR7aGVhZHMubWFwKGg9PmA8dGg+JHtl',
'c2MoaCl9PC90aD5gKS5qb2luKCcnKX08L3RyPjwvdGhlYWQ+PHRib2R5PiR7cm93cy5tYXAocj0+YDx0cj4ke3IubWFwKGM9PmA8dGQ+JHtjJiZ0eXBlb2Yg',
'Yz09PSdvYmplY3QnPyhQSFJFLnRlc3QoYy5pbWcpP2A8aW1nIGNsYXNzPSJjaSIgc3JjPSIke2MuaW1nfSIgYWx0PSIiPmA6JycpOmA8YmRpPiR7ZXNjKGMp',
'fTwvYmRpPmB9PC90ZD5gKS5qb2luKCcnKX08L3RyPmApLmpvaW4oJycpfHxgPHRyPjx0ZCBjb2xzcGFuPSIke2hlYWRzLmxlbmd0aH0iPtmE2Kcg2KrZiNis',
'2K8g2KjZitin2YbYp9iqPC90ZD48L3RyPmB9PC90Ym9keT48L3RhYmxlPmA7CmNvbnN0IHBhcGVyPVI9PmA8ZGl2IGNsYXNzPSJwYXBlciI+PGRpdiBjbGFz',
'cz0icGgiPjxkaXY+PGIgc3R5bGU9ImZvbnQtc2l6ZToxOHB4Ij4ke2VzYyhicmFuZC5jb21wYW55KX08L2I+PGRpdiBzdHlsZT0iZm9udC1zaXplOjE2cHgi',
'PiR7ZXNjKFIudGl0bGUpfTwvZGl2PjxkaXY+JHtlc2MoUi5zdWIpfTwvZGl2PjwvZGl2PiR7YnJhbmQubG9nbz9gPGltZyBzcmM9IiR7YnJhbmQubG9nb30i',
'IGFsdD0iIj5gOicnfTwvZGl2PiR7Ui5zZWN0aW9ucy5tYXAocz0+YDxkaXYgY2xhc3M9InNlYyAke3MucGI/J3BiJzonJ30iPjxoMz4ke2VzYyhzLmgpfTwv',
'aDM+JHt0Ymwocy5oZWFkcyxzLnJvd3MpfSR7cy5wbGVkZ2U/YDxwPiR7ZXNjKHMucGxlZGdlKX08L3A+YDonJ30ke3Muc2lnbj9gPGRpdiBjbGFzcz0ic2ln',
'biI+JHtzLnNpZ24ubWFwKHg9PmA8ZGl2PiR7ZXNjKHgpfTwvZGl2PmApLmpvaW4oJycpfTwvZGl2PmA6Jyd9PC9kaXY+YCkuam9pbignJyl9JHtSLnNpZ24u',
'bGVuZ3RoP2A8ZGl2IGNsYXNzPSJzaWduIj4ke1Iuc2lnbi5tYXAocz0+YDxkaXY+JHtlc2Mocyl9PC9kaXY+YCkuam9pbignJyl9PC9kaXY+YDonJ308L2Rp',
'dj5gOwpWSUVXUy5wcmludD0oKT0+ewogIGNvbnN0IHQ9dWkucFR5cGUsZGF0ZWQ9REFURUQuaW5jbHVkZXModCksbG9jPXQ9PT0nc2hlZXQnLHBlb3BsZT1b',
'Li4ubmV3IFNldChleHRyYS50b29scy5maWx0ZXIoeD0+IXguYmFjaykubWFwKHg9Pngud2hvKSldLnNvcnQoKTsKICByZXR1cm4gYDxkaXYgY2xhc3M9ImNh',
'cmQgZ3JpZCI+PGRpdiBjbGFzcz0iZm9ybSI+PGxhYmVsPtmG2YjYuSDYp9mE2YjYsdmC2Kk8c2VsZWN0IGlkPSJwVHlwZSI+JHtPYmplY3QuZW50cmllcyhQ',
'VFlQRVMpLm1hcCgoW2ssdl0pPT5gPG9wdGlvbiB2YWx1ZT0iJHtrfSIgJHt0PT09az8nc2VsZWN0ZWQnOicnfT4ke3Z9PC9vcHRpb24+YCkuam9pbignJyl9',
'PC9zZWxlY3Q+PC9sYWJlbD4ke2RhdGVkP2A8bGFiZWw+2KfZhNi02YfYsTxzZWxlY3QgaWQ9InBNb250aCI+JHttb250aExpc3QoKS5tYXAobT0+YDxvcHRp',
'b24gdmFsdWU9IiR7bX0iICR7bT09PXVpLnBNb250aD8nc2VsZWN0ZWQnOicnfT4ke21vbnRoTmFtZShtKX08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVj',
'dD48L2xhYmVsPmA6Jyd9PGxhYmVsPtin2YTZhdiu2LLZhiR7d2hTZWwoJ3BXaCcsdWkucFdoLHRydWUpfTwvbGFiZWw+JHtsb2M/YDxsYWJlbD7Yqti12YHZ',
'itipINio2KfZhNmF2YjZgti5PGlucHV0IGlkPSJwTG9jIiB2YWx1ZT0iJHtlc2ModWkucExvYyl9IiBwbGFjZWhvbGRlcj0iU2VjdGlvbihGKSI+PC9sYWJl',
'bD5gOicnfSR7dD09PSdjdXN0b2R5Jz9gPGxhYmVsPtin2YTYtNiu2LU8c2VsZWN0IGlkPSJwUGVyc29uIj48b3B0aW9uIHZhbHVlPSIiPtmD2YQg2KPYtdit',
'2KfYqCDYp9mE2LnZh9iv2Kk8L29wdGlvbj4ke3Blb3BsZS5tYXAocD0+YDxvcHRpb24gJHtwPT09dWkucFBlcnNvbj8nc2VsZWN0ZWQnOicnfT4ke2VzYyhw',
'KX08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPmA6Jyd9PC9kaXY+CiAgJHt0PT09J2ludic/YDxsYWJlbCBzdHlsZT0ibWFyZ2luLXRv',
'cDo4cHgiPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgaWQ9InBBY3RpdmUiIHN0eWxlPSJ3aWR0aDphdXRvIiAke3VpLnBBY3RpdmU/J2NoZWNrZWQnOicnfT4g',
'2KfZhNij2LXZhtin2YEg2KfZhNmE2Yog2YTZh9inINix2LXZitivINij2Ygg2K3YsdmD2Kkg2YHZgti3PC9sYWJlbD5gOicnfQogICR7dD09PSdzaGVldCc/',
'YDxsYWJlbCBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgaWQ9ImJsaW5kIiBzdHlsZT0id2lkdGg6YXV0byIgJHt1aS5i',
'bGluZD8nY2hlY2tlZCc6Jyd9PiDYrNix2K8g2KPYudmF2YkgKNmF2YYg2LrZitixINmF2Kcg2YrYuNmH2LEg2LHYtdmK2K8g2KfZhNmG2LjYp9mFKTwvbGFi',
'ZWw+YDonJ30KICA8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tdG9wOjEycHgiPiR7d2luZG93LmNsYXVkZT8nJzonPGJ1dHRvbiBjbGFzcz0iYnRu',
'IHByaSIgZGF0YS1hY3Q9InByaW50Ij7Yt9io2KfYudipIC8g2K3Zgdi4IFBERjwvYnV0dG9uPid9PGJ1dHRvbiBjbGFzcz0iYnRuICR7d2luZG93LmNsYXVk',
'ZT8ncHJpJzonJ30iIGRhdGEtYWN0PSJ3b3JkIj7YqtmG2LLZitmEIFdvcmQ8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjb3B5Ij7Z',
'htiz2K4g2YTZhNi12YLZhyDZgdmKIFdvcmQ8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJ4bHMiPtiq2YbYstmK2YQgRXhjZWwgKENT',
'Vik8L2J1dHRvbj48L2Rpdj48L2Rpdj4ke3BhcGVyKGJ1aWxkUmVwb3J0KCkpfWA7Cn07CmZ1bmN0aW9uIGNvcHlSZXBvcnQoKXtjb25zdCBlbD0kKCcjZGxn',
'W29wZW5dIC5wYXBlcicpfHwkKCcucGFwZXInKSxyPWRvY3VtZW50LmNyZWF0ZVJhbmdlKCk7ci5zZWxlY3ROb2RlQ29udGVudHMoZWwpO2NvbnN0IHM9Z2V0',
'U2VsZWN0aW9uKCk7cy5yZW1vdmVBbGxSYW5nZXMoKTtzLmFkZFJhbmdlKHIpO2xldCBvaz1mYWxzZTt0cnl7b2s9ZG9jdW1lbnQuZXhlY0NvbW1hbmQoJ2Nv',
'cHknKX1jYXRjaChlKXt9cy5yZW1vdmVBbGxSYW5nZXMoKTt0b2FzdChvaz8n2KrZhSDYp9mE2YbYs9iuLiDYp9mE2LXZgtmHINmB2YogV29yZCc6J9iq2LnY',
'sNixINin2YTZhtiz2K4uINit2K/YryDYp9mE2KzYr9mI2YQg2YjYp9mG2LPYrtmHINmK2K/ZiNmK2YvYpycpfQpmdW5jdGlvbiBkb1ByaW50KFIpe2xldCBw',
'PSQoJyNwcmludCcpO2lmKCFwKXtwPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2RpdicpO3AuaWQ9J3ByaW50Jztkb2N1bWVudC5ib2R5LmFwcGVuZENoaWxk',
'KHApfXAuaW5uZXJIVE1MPXBhcGVyKFJ8fGJ1aWxkUmVwb3J0KCkpO3NldFRpbWVvdXQoKCk9PndpbmRvdy5wcmludCgpLDE1MCl9CmZ1bmN0aW9uIGRvQ3N2',
'KCl7Y29uc3QgUj1idWlsZFJlcG9ydCgpLHJvd3M9W1ticmFuZC5jb21wYW55XSxbUi50aXRsZSxSLnN1Yl1dO2Zvcihjb25zdCBzIG9mIFIuc2VjdGlvbnMp',
'cm93cy5wdXNoKFtdLFtzLmhdLHMuaGVhZHMsLi4ucy5yb3dzKTtjc3YodWkucFR5cGUrJy0nK3VpLnBNb250aCsnLmNzdicscm93cy5tYXAocj0+ci5tYXAo',
'Yz0+dHlwZW9mIGMhPT0nc3RyaW5nJz9jOi9eLT8oWzEtOV1cZHswLDJ9KCxcZHszfSkrfFsxLTldXGQqfDApKFwuXGQrKT8kLy50ZXN0KGMpP051bWJlcihj',
'LnJlcGxhY2UoLywvZywnJykpOkJCTC50KGMpKSkpfQoKLyogYSBzbWFsbCAuZG9jeCB3cml0ZXI6IGEgWklQIHdpdGggc3RvcmVkIGVudHJpZXMgKi8KY29u',
'c3QgQ1JDPUFycmF5LmZyb20oe2xlbmd0aDoyNTZ9LChfLG4pPT57bGV0IGM9bjtmb3IobGV0IGs9MDtrPDg7aysrKWM9YyYxPzB4RURCODgzMjBeKGM+Pj4x',
'KTpjPj4+MTtyZXR1cm4gYz4+PjB9KTsKZnVuY3Rpb24gemlwKGZpbGVzKXsKICBjb25zdCBlbmM9bmV3IFRleHRFbmNvZGVyKCkscGFydHM9W10sZGlyPVtd',
'O2xldCBvZmY9MDsKICBjb25zdCB1PShuLGxlbik9PkFycmF5LmZyb20oe2xlbmd0aDpsZW59LChfLGkpPT4obj4+Pig4KmkpKSYyNTUpOwogIGZvcihjb25z',
'dFtuYW1lLGNvbnRlbnRdb2YgZmlsZXMpewogICAgY29uc3QgbmI9ZW5jLmVuY29kZShuYW1lKSxkYXRhPXR5cGVvZiBjb250ZW50PT09J3N0cmluZyc/ZW5j',
'LmVuY29kZShjb250ZW50KTpjb250ZW50O2xldCBjPX4wO2Zvcihjb25zdCB4IG9mIGRhdGEpYz1DUkNbKGNeeCkmMjU1XV4oYz4+PjgpO2M9fmM+Pj4wOwog',
'ICAgY29uc3QgY29tbW9uPVsuLi51KDIwLDIpLC4uLnUoMHg4MDAsMiksLi4udSgwLDIpLC4uLnUoMCwyKSwuLi51KDB4NUI5MSwyKSwuLi51KGMsNCksLi4u',
'dShkYXRhLmxlbmd0aCw0KSwuLi51KGRhdGEubGVuZ3RoLDQpLC4uLnUobmIubGVuZ3RoLDIpLC4uLnUoMCwyKV07CiAgICBjb25zdCBsb2NhbD1uZXcgVWlu',
'dDhBcnJheShbLi4udSgweDA0MDM0YjUwLDQpLC4uLmNvbW1vbl0pO3BhcnRzLnB1c2gobG9jYWwsbmIsZGF0YSk7CiAgICBkaXIucHVzaChuZXcgVWludDhB',
'cnJheShbLi4udSgweDAyMDE0YjUwLDQpLC4uLnUoMjAsMiksLi4uY29tbW9uLC4uLnUoMCwyKSwuLi51KDAsMiksLi4udSgwLDIpLC4uLnUoMCw0KSwuLi51',
'KG9mZiw0KV0pLG5iKTsKICAgIG9mZis9bG9jYWwubGVuZ3RoK25iLmxlbmd0aCtkYXRhLmxlbmd0aDsKICB9CiAgY29uc3Qgc2l6ZT1kaXIucmVkdWNlKChz',
'LGEpPT5zK2EubGVuZ3RoLDApOwogIHJldHVybiBuZXcgQmxvYihbLi4ucGFydHMsLi4uZGlyLG5ldyBVaW50OEFycmF5KFsuLi51KDB4MDYwNTRiNTAsNCks',
'Li4udSgwLDQpLC4uLnUoZmlsZXMubGVuZ3RoLDIpLC4uLnUoZmlsZXMubGVuZ3RoLDIpLC4uLnUoc2l6ZSw0KSwuLi51KG9mZiw0KSwuLi51KDAsMildKV0s',
'e3R5cGU6J2FwcGxpY2F0aW9uL3ZuZC5vcGVueG1sZm9ybWF0cy1vZmZpY2Vkb2N1bWVudC53b3JkcHJvY2Vzc2luZ21sLmRvY3VtZW50J30pOwp9CmNvbnN0',
'IHhtbD1zPT5lc2MoU3RyaW5nKHM/PycnKS5yZXBsYWNlKC9bXHgwMC1ceDA4XHgwQlx4MENceDBFLVx4MUZdL2csJycpKTsKYXN5bmMgZnVuY3Rpb24gZG9X',
'b3JkKFIwLGZuYW1lKXsKICBjb25zdCBSPVIwfHxidWlsZFJlcG9ydCgpLGVuPUJCTC5sYW5nPT09J2VuJyxiaWRpPWVuPycnOic8dzpiaWRpLz4nOwogIGNv',
'bnN0IHJ1bj0odCxzeixib2xkKT0+e3Q9QkJMLnQoU3RyaW5nKHQ/PycnKSk7Y29uc3QgYXI9L1tcdTA2MDAtXHUwNkZGXS8udGVzdCh0KTtyZXR1cm4gYDx3',
'OnI+PHc6clByPjx3OnJGb250cyB3OmFzY2lpPSJDYWxpYnJpIiB3OmhBbnNpPSJDYWxpYnJpIiB3OmNzPSJBcmlhbCIvPiR7Ym9sZD8nPHc6Yi8+PHc6YkNz',
'Lz4nOicnfTx3OnN6IHc6dmFsPSIke3N6fSIvPjx3OnN6Q3Mgdzp2YWw9IiR7c3p9Ii8+JHthcj8nPHc6cnRsLz4nOicnfTwvdzpyUHI+PHc6dCB4bWw6c3Bh',
'Y2U9InByZXNlcnZlIj4ke3htbCh0KX08L3c6dD48L3c6cj5gfTsKICBjb25zdCBwYXJhPSh0LHN6PTIwLGJvbGQ9ZmFsc2UpPT5gPHc6cD48dzpwUHI+JHti',
'aWRpfTx3OnNwYWNpbmcgdzphZnRlcj0iNjAiLz48L3c6cFByPiR7cnVuKHQsc3osYm9sZCl9PC93OnA+YDsKICBjb25zdCBib3JkZXI9Wyd0b3AnLCdsZWZ0',
'JywnYm90dG9tJywncmlnaHQnLCdpbnNpZGVIJywnaW5zaWRlViddLm1hcChzPT5gPHc6JHtzfSB3OnZhbD0ic2luZ2xlIiB3OnN6PSI0IiB3OmNvbG9yPSI4',
'MDgwODAiLz5gKS5qb2luKCcnKTsKICBjb25zdCBIPSdodHRwOicrJy8nKycvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvZHJhd2luZ21sLzIwMDYvJzsK',
'ICBjb25zdCBpbWdzPVtdO2Zvcihjb25zdCBzIG9mIFIuc2VjdGlvbnMpZm9yKGNvbnN0IHIgb2Ygcy5yb3dzKWZvcihjb25zdCBjIG9mIHIpaWYoYyYmdHlw',
'ZW9mIGM9PT0nb2JqZWN0JyYmUEhSRS50ZXN0KGMuaW1nKSl7Y29uc3QgaW09bmV3IEltYWdlKCk7aW0uc3JjPWMuaW1nO2F3YWl0IGltLmRlY29kZSgpO2Mu',
'az0nckltZycraW1ncy5sZW5ndGg7Yy53PWltLndpZHRoO2MuaD1pbS5oZWlnaHQ7Yy5ieXRlcz1VaW50OEFycmF5LmZyb20oYXRvYihjLmltZy5zcGxpdCgn',
'LCcpWzFdKSx4PT54LmNoYXJDb2RlQXQoMCkpO2ltZ3MucHVzaChjKX0KICBjb25zdCBwaWM9Yz0+e2xldCBjeT05MDAwMDAsY3g9TWF0aC5yb3VuZChjeSpj',
'LncvYy5oKTtpZihjeD4xNTAwMDAwKXtjeD0xNTAwMDAwO2N5PU1hdGgucm91bmQoY3gqYy5oL2Mudyl9Y29uc3Qgbj1pbWdzLmluZGV4T2YoYyk7cmV0dXJu',
'IGA8dzpwPjx3OnI+PHc6ZHJhd2luZz48d3A6aW5saW5lPjx3cDpleHRlbnQgY3g9IiR7Y3h9IiBjeT0iJHtjeX0iLz48d3A6ZG9jUHIgaWQ9IiR7bisxMH0i',
'IG5hbWU9InAke259Ii8+PGE6Z3JhcGhpYz48YTpncmFwaGljRGF0YSB1cmk9IiR7SH1waWN0dXJlIj48cGljOnBpYz48cGljOm52UGljUHI+PHBpYzpjTnZQ',
'ciBpZD0iJHtuKzEwfSIgbmFtZT0icCR7bn0uanBnIi8+PHBpYzpjTnZQaWNQci8+PC9waWM6bnZQaWNQcj48cGljOmJsaXBGaWxsPjxhOmJsaXAgcjplbWJl',
'ZD0iJHtjLmt9Ii8+PGE6c3RyZXRjaD48YTpmaWxsUmVjdC8+PC9hOnN0cmV0Y2g+PC9waWM6YmxpcEZpbGw+PHBpYzpzcFByPjxhOnhmcm0+PGE6b2ZmIHg9',
'IjAiIHk9IjAiLz48YTpleHQgY3g9IiR7Y3h9IiBjeT0iJHtjeX0iLz48L2E6eGZybT48YTpwcnN0R2VvbSBwcnN0PSJyZWN0Ii8+PC9waWM6c3BQcj48L3Bp',
'YzpwaWM+PC9hOmdyYXBoaWNEYXRhPjwvYTpncmFwaGljPjwvd3A6aW5saW5lPjwvdzpkcmF3aW5nPjwvdzpyPjwvdzpwPmB9OwogIGNvbnN0IHRhYmxlPSho',
'ZWFkcyxyb3dzLHRhbGwpPT5gPHc6dGJsPjx3OnRibFByPiR7ZW4/Jyc6Jzx3OmJpZGlWaXN1YWwvPid9PHc6dGJsVyB3Onc9IjUwMDAiIHc6dHlwZT0icGN0',
'Ii8+PHc6dGJsQm9yZGVycz4ke2JvcmRlcn08L3c6dGJsQm9yZGVycz48L3c6dGJsUHI+PHc6dGJsR3JpZD4ke2hlYWRzLm1hcCgoKT0+YDx3OmdyaWRDb2wg',
'dzp3PSIke01hdGguZmxvb3IoMTUwMDAvaGVhZHMubGVuZ3RoKX0iLz5gKS5qb2luKCcnKX08L3c6dGJsR3JpZD4ke1toZWFkcywuLi4ocm93cy5sZW5ndGg/',
'cm93czpbaGVhZHMubWFwKChfLGkpPT5pPycnOifZhNinINiq2YjYrNivINio2YrYp9mG2KfYqicpXSldLm1hcCgocixpKT0+YDx3OnRyPiR7aT8odGFsbD8n',
'PHc6dHJQcj48dzp0ckhlaWdodCB3OnZhbD0iMTEwMCIgdzpoUnVsZT0iYXRMZWFzdCIvPjwvdzp0clByPic6JycpOic8dzp0clByPjx3OnRibEhlYWRlci8+',
'PC93OnRyUHI+J30ke3IubWFwKGM9PmA8dzp0Yz48dzp0Y1ByPiR7aT8nJzonPHc6c2hkIHc6dmFsPSJjbGVhciIgdzpmaWxsPSJFN0U5RUUiLz4nfTwvdzp0',
'Y1ByPiR7YyYmdHlwZW9mIGM9PT0nb2JqZWN0Jz8oYy5rP3BpYyhjKTonPHc6cC8+Jyk6YDx3OnA+PHc6cFByPiR7YmlkaX08L3c6cFByPiR7cnVuKGMsMTYs',
'IWkpfTwvdzpwPmB9PC93OnRjPmApLmpvaW4oJycpfTwvdzp0cj5gKS5qb2luKCcnKX08L3c6dGJsPmA7CiAgbGV0IGxvZ289JycsZmlsZXM9W107CiAgaWYo',
'YnJhbmQubG9nbyl7CiAgICBjb25zdCBpbWc9bmV3IEltYWdlKCk7aW1nLnNyYz1icmFuZC5sb2dvO2F3YWl0IGltZy5kZWNvZGUoKTsKICAgIGNvbnN0IGN5',
'PTY0MDAwMCxjeD1NYXRoLm1pbigyNDAwMDAwLE1hdGgucm91bmQoY3kqaW1nLndpZHRoL2ltZy5oZWlnaHQpKTsKICAgIGZpbGVzLnB1c2goWyd3b3JkL21l',
'ZGlhL2xvZ28ucG5nJyxVaW50OEFycmF5LmZyb20oYXRvYihicmFuZC5sb2dvLnNwbGl0KCcsJylbMV0pLGM9PmMuY2hhckNvZGVBdCgwKSldKTsKICAgIGxv',
'Z289YDx3OnA+PHc6cj48dzpkcmF3aW5nPjx3cDppbmxpbmU+PHdwOmV4dGVudCBjeD0iJHtjeH0iIGN5PSIke2N5fSIvPjx3cDpkb2NQciBpZD0iMSIgbmFt',
'ZT0ibG9nbyIvPjxhOmdyYXBoaWM+PGE6Z3JhcGhpY0RhdGEgdXJpPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9kcmF3aW5nbWwvMjAw',
'Ni9waWN0dXJlIj48cGljOnBpYz48cGljOm52UGljUHI+PHBpYzpjTnZQciBpZD0iMSIgbmFtZT0ibG9nby5wbmciLz48cGljOmNOdlBpY1ByLz48L3BpYzpu',
'dlBpY1ByPjxwaWM6YmxpcEZpbGw+PGE6YmxpcCByOmVtYmVkPSJyTG9nbyIvPjxhOnN0cmV0Y2g+PGE6ZmlsbFJlY3QvPjwvYTpzdHJldGNoPjwvcGljOmJs',
'aXBGaWxsPjxwaWM6c3BQcj48YTp4ZnJtPjxhOm9mZiB4PSIwIiB5PSIwIi8+PGE6ZXh0IGN4PSIke2N4fSIgY3k9IiR7Y3l9Ii8+PC9hOnhmcm0+PGE6cHJz',
'dEdlb20gcHJzdD0icmVjdCIvPjwvcGljOnNwUHI+PC9waWM6cGljPjwvYTpncmFwaGljRGF0YT48L2E6Z3JhcGhpYz48L3dwOmlubGluZT48L3c6ZHJhd2lu',
'Zz48L3c6cj48L3c6cD5gOwogIH0KICBjb25zdCBib2R5PWxvZ28rcGFyYShicmFuZC5jb21wYW55LDMyLHRydWUpK3BhcmEoUi50aXRsZSwyOCx0cnVlKStw',
'YXJhKFIuc3ViKStSLnNlY3Rpb25zLm1hcCgocyxpKT0+KHMucGImJmk/Jzx3OnA+PHc6cj48dzpiciB3OnR5cGU9InBhZ2UiLz48L3c6cj48L3c6cD4nOicn',
'KStwYXJhKHMuaCwyMix0cnVlKSt0YWJsZShzLmhlYWRzLHMucm93cykrKHMucGxlZGdlP3BhcmEocy5wbGVkZ2UpOicnKSsocy5zaWduP3BhcmEoJycpK3Bh',
'cmEoJycpK3RhYmxlKHMuc2lnbixbcy5zaWduLm1hcCgoKT0+JyAnKV0sMSk6JycpKS5qb2luKCcnKSsoUi5zaWduLmxlbmd0aD9wYXJhKCcnKStwYXJhKCcn',
'KSt0YWJsZShSLnNpZ24sW1Iuc2lnbi5tYXAoKCk9PicgJyldLDEpOicnKTsKICBjb25zdCByZWxzPShsaXN0KT0+YDw/eG1sIHZlcnNpb249IjEuMCIgZW5j',
'b2Rpbmc9IlVURi04IiBzdGFuZGFsb25lPSJ5ZXMiPz48UmVsYXRpb25zaGlwcyB4bWxucz0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcv',
'cGFja2FnZS8yMDA2L3JlbGF0aW9uc2hpcHMiPiR7bGlzdH08L1JlbGF0aW9uc2hpcHM+YDsKICBpbWdzLmZvckVhY2goYz0+ZmlsZXMucHVzaChbJ3dvcmQv',
'bWVkaWEvJytjLmsrJy5qcGcnLGMuYnl0ZXNdKSk7CiAgZmlsZXMudW5zaGlmdChbJ1tDb250ZW50X1R5cGVzXS54bWwnLCc8P3htbCB2ZXJzaW9uPSIxLjAi',
'IGVuY29kaW5nPSJVVEYtOCIgc3RhbmRhbG9uZT0ieWVzIj8+PFR5cGVzIHhtbG5zPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9wYWNr',
'YWdlLzIwMDYvY29udGVudC10eXBlcyI+PERlZmF1bHQgRXh0ZW5zaW9uPSJyZWxzIiBDb250ZW50VHlwZT0iYXBwbGljYXRpb24vdm5kLm9wZW54bWxmb3Jt',
'YXRzLXBhY2thZ2UucmVsYXRpb25zaGlwcyt4bWwiLz48RGVmYXVsdCBFeHRlbnNpb249InhtbCIgQ29udGVudFR5cGU9ImFwcGxpY2F0aW9uL3htbCIvPjxE',
'ZWZhdWx0IEV4dGVuc2lvbj0icG5nIiBDb250ZW50VHlwZT0iaW1hZ2UvcG5nIi8+PERlZmF1bHQgRXh0ZW5zaW9uPSJqcGciIENvbnRlbnRUeXBlPSJpbWFn',
'ZS9qcGVnIi8+PE92ZXJyaWRlIFBhcnROYW1lPSIvd29yZC9kb2N1bWVudC54bWwiIENvbnRlbnRUeXBlPSJhcHBsaWNhdGlvbi92bmQub3BlbnhtbGZvcm1h',
'dHMtb2ZmaWNlZG9jdW1lbnQud29yZHByb2Nlc3NpbmdtbC5kb2N1bWVudC5tYWluK3htbCIvPjwvVHlwZXM+J10sCiAgICBbJ19yZWxzLy5yZWxzJyxyZWxz',
'KCc8UmVsYXRpb25zaGlwIElkPSJySWQxIiBUeXBlPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9vZmZpY2VEb2N1bWVudC8yMDA2L3Jl',
'bGF0aW9uc2hpcHMvb2ZmaWNlRG9jdW1lbnQiIFRhcmdldD0id29yZC9kb2N1bWVudC54bWwiLz4nKV0sCiAgICBbJ3dvcmQvX3JlbHMvZG9jdW1lbnQueG1s',
'LnJlbHMnLHJlbHMoaW1ncy5tYXAoYz0+YDxSZWxhdGlvbnNoaXAgSWQ9IiR7Yy5rfSIgVHlwZT0iJHtIfS4uL29mZmljZURvY3VtZW50LzIwMDYvcmVsYXRp',
'b25zaGlwcy9pbWFnZSIgVGFyZ2V0PSJtZWRpYS8ke2Mua30uanBnIi8+YCkuam9pbignJykrKGJyYW5kLmxvZ28/JzxSZWxhdGlvbnNoaXAgSWQ9InJMb2dv',
'IiBUeXBlPSJodHRwOlwvXC9zY2hlbWFzLm9wZW54bWxmb3JtYXRzLm9yZy9vZmZpY2VEb2N1bWVudC8yMDA2L3JlbGF0aW9uc2hpcHMvaW1hZ2UiIFRhcmdl',
'dD0ibWVkaWEvbG9nby5wbmciLz4nOicnKSkgXSwKICAgIFsnd29yZC9kb2N1bWVudC54bWwnLGA8P3htbCB2ZXJzaW9uPSIxLjAiIGVuY29kaW5nPSJVVEYt',
'OCIgc3RhbmRhbG9uZT0ieWVzIj8+PHc6ZG9jdW1lbnQgeG1sbnM6dz0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvd29yZHByb2Nlc3Np',
'bmdtbC8yMDA2L21haW4iIHhtbG5zOnI9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL29mZmljZURvY3VtZW50LzIwMDYvcmVsYXRpb25z',
'aGlwcyIgeG1sbnM6d3A9Imh0dHA6XC9cL3NjaGVtYXMub3BlbnhtbGZvcm1hdHMub3JnL2RyYXdpbmdtbC8yMDA2L3dvcmRwcm9jZXNzaW5nRHJhd2luZyIg',
'eG1sbnM6YT0iaHR0cDpcL1wvc2NoZW1hcy5vcGVueG1sZm9ybWF0cy5vcmcvZHJhd2luZ21sLzIwMDYvbWFpbiIgeG1sbnM6cGljPSJodHRwOlwvXC9zY2hl',
'bWFzLm9wZW54bWxmb3JtYXRzLm9yZy9kcmF3aW5nbWwvMjAwNi9waWN0dXJlIj48dzpib2R5PiR7Ym9keX08dzpzZWN0UHI+PHc6cGdTeiB3Onc9IjE2ODM4',
'IiB3Omg9IjExOTA2IiB3Om9yaWVudD0ibGFuZHNjYXBlIi8+PHc6cGdNYXIgdzp0b3A9IjcyMCIgdzpyaWdodD0iNzIwIiB3OmJvdHRvbT0iNzIwIiB3Omxl',
'ZnQ9IjcyMCIgdzpoZWFkZXI9IjM2MCIgdzpmb290ZXI9IjM2MCIgdzpndXR0ZXI9IjAiLz4ke2JpZGl9PC93OnNlY3RQcj48L3c6Ym9keT48L3c6ZG9jdW1l',
'bnQ+YF0pOwogIHNhdmUoZm5hbWV8fHVpLnBUeXBlKyctJysoREFURUQuaW5jbHVkZXModWkucFR5cGUpP3VpLnBNb250aDp0b2RheSgpKSsnLmRvY3gnLHpp',
'cChmaWxlcykpOwp9CgovKiAtLS0tLS0tLS0tIGN1c3RvZHkgZm9ybXMgKG11bHRpLWl0ZW0sIHdpdGggcGhvdG9zIGFuZCBzaWduYXR1cmVzKSAtLS0tLS0t',
'LS0tICovCmNvbnN0IFBIPXt9LFBIUkU9L15kYXRhOmltYWdlXC9qcGVnO2Jhc2U2NCxbQS1aYS16MC05K1wvPV0rJC87CmFzeW5jIGZ1bmN0aW9uIHB1dFBo',
'b3RvKGlkLGRhdGEpewogIFBIW2lkXT1kYXRhOwogIGlmKEdTKXJldHVybiBjYWxsKCdzYXZlUGhvdG8nLFtpZCxkYXRhXSkudGhlbigoKT0+dHJ1ZSxmYWls',
'KTsKICBpZihvbmxpbmUpe3RyeXthd2FpdCBkYi5kb2MoJ2NwaG90b3MvJytpZCkuc2V0KHtkOmRhdGF9KTtyZXR1cm4gdHJ1ZX1jYXRjaChlKXt0b2FzdCgn',
'2LHZgdi5INin2YTYtdmI2LHYqSDZhNmFINmK2KrZhS4g2KrYo9mD2K8g2YXZhiDYp9mE2KfYqti12KfZhCDZiNmF2YYg2LXZhNin2K3ZitipINin2YTYqti5',
'2K/ZitmEJyk7cmV0dXJuIGZhbHNlfX0KICB0cnl7Y29uc3QgbT1KU09OLnBhcnNlKGxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi1jcGgnKXx8J3t9Jyk7bVtp',
'ZF09ZGF0YTtsb2NhbFN0b3JhZ2Uuc2V0SXRlbSgnYmItY3BoJyxKU09OLnN0cmluZ2lmeShtKSk7cmV0dXJuIHRydWV9Y2F0Y2goZSl7dG9hc3QoJ9mF2LPY',
'p9it2Kkg2KfZhNmF2KrYtdmB2K0g2YXZhdiq2YTYptip2Iwg2KfZhNi12YjYsdipINmE2YUg2KrZj9it2YHYuCcpO3JldHVybiBmYWxzZX0KfQphc3luYyBm',
'dW5jdGlvbiBnZXRQaG90byhpZCl7CiAgaWYoIWlkKXJldHVybicnO2lmKFBIW2lkXSlyZXR1cm4gUEhbaWRdO2xldCBkPScnOwogIHRyeXtpZihHUylkPSgo',
'YXdhaXQgY2FsbCgnZ2V0UGhvdG9zJyxbW2lkXV0pKXx8e30pW2lkXXx8Jyc7ZWxzZSBpZihvbmxpbmUpZD0oYXdhaXQgZGIuZG9jKCdjcGhvdG9zLycraWQp',
'LmdldCgpKS5kYXRhKCk/LmR8fCcnO2Vsc2UgZD1KU09OLnBhcnNlKGxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi1jcGgnKXx8J3t9JylbaWRdfHwnJ31jYXRj',
'aChlKXt9CiAgaWYoUEhSRS50ZXN0KGQpJiZkLmxlbmd0aDw9NjAwMDApUEhbaWRdPWQ7cmV0dXJuIFBIW2lkXXx8Jyc7Cn0KY29uc3QgcGhvdG9TbWFsbD1m',
'aWxlPT5uZXcgUHJvbWlzZSgob2ssbm8pPT57Y29uc3QgaW1nPW5ldyBJbWFnZSgpLHVybD1VUkwuY3JlYXRlT2JqZWN0VVJMKGZpbGUpOwogIGltZy5vbmxv',
'YWQ9KCk9PntsZXQgbWF4PTUyMCxxPS43MixvdXQ9Jyc7Zm9yKGxldCBuPTA7bjw4O24rKyl7Y29uc3Qgaz1NYXRoLm1pbigxLG1heC9NYXRoLm1heChpbWcu',
'd2lkdGgsaW1nLmhlaWdodCkpLGM9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnY2FudmFzJyk7Yy53aWR0aD1NYXRoLm1heCgxLGltZy53aWR0aCprfDApO2Mu',
'aGVpZ2h0PU1hdGgubWF4KDEsaW1nLmhlaWdodCprfDApO2NvbnN0IGc9Yy5nZXRDb250ZXh0KCcyZCcpO2cuZmlsbFN0eWxlPScjZmZmJztnLmZpbGxSZWN0',
'KDAsMCxjLndpZHRoLGMuaGVpZ2h0KTtnLmRyYXdJbWFnZShpbWcsMCwwLGMud2lkdGgsYy5oZWlnaHQpO291dD1jLnRvRGF0YVVSTCgnaW1hZ2UvanBlZycs',
'cSk7aWYob3V0Lmxlbmd0aDw9NDQwMDApYnJlYWs7bWF4PW1heCouODV8MDtxPU1hdGgubWF4KC40LHEtLjA2KX1VUkwucmV2b2tlT2JqZWN0VVJMKHVybCk7',
'b3V0Lmxlbmd0aDw9NDgwMDA/b2sob3V0KTpubygpfTsKICBpbWcub25lcnJvcj0oKT0+e1VSTC5yZXZva2VPYmplY3RVUkwodXJsKTtubygpfTtpbWcuc3Jj',
'PXVybH0pOwpsZXQgY2Y9bnVsbDsKY29uc3QgY3VzdE5vPSgpPT4nQ1UtJytTdHJpbmcoTWF0aC5tYXgoMCwuLi5leHRyYS5jdXN0Lm1hcChjPT5wYXJzZUlu',
'dChTdHJpbmcoYy5ubykucmVwbGFjZSgvXEQvZywnJykpfHwwKSkrMSkucGFkU3RhcnQoNCwnMCcpOwpjb25zdCBjdXN0U3RhdGU9Yz0+e2NvbnN0IG49Yy5s',
'aW5lcy5maWx0ZXIobD0+bC5iYWNrKS5sZW5ndGg7cmV0dXJuIG49PT0wPydvcGVuJzpuPT09Yy5saW5lcy5sZW5ndGg/J2JhY2snOidwYXJ0J307CmNvbnN0',
'IENTVD17b3BlbjpbJ9mB2Yog2KfZhNi52YfYr9ipJywnd2FybiddLHBhcnQ6WyfYsdis2Lkg2KzYstihJywnd2FybiddLGJhY2s6WyfYsdis2LnYqiDZg9mE',
'2YfYpycsJ29rJ119OwpWSUVXUy5jdXN0PSgpPT5gPGRpdiBjbGFzcz0iY2FyZCI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLWJvdHRvbToxMHB4',
'O2p1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuIj48c3BhbiBjbGFzcz0ibXV0Ij7Ys9mG2K8g2YjYp9it2K8g2YXZhdmD2YYg2YrYttmFINij2LXZhtin',
'2YEg2YPYqtmK2LHYjCDZhNmD2YQg2LXZhtmBINi12YjYsdip2Iwg2YjZitiq2LfYqNi5INmE2YTYqtmI2YLZiti5Ljwvc3Bhbj48YnV0dG9uIGNsYXNzPSJi',
'dG4gcHJpIiBkYXRhLWFjdD0ibmV3Y3VzdCI+KyDYs9mG2K8g2LnZh9iv2Kkg2KzYr9mK2K88L2J1dHRvbj48L2Rpdj4ke3RhYmxlKFsn2LHZgtmFINin2YTY',
's9mG2K8nLCfYp9mE2KrYp9ix2YrYricsJ9in2YTZhdiz2KrZhNmFJywn2KfZhNmF2Y/Ys9mE2ZDZkdmFJywn2LnYr9ivINin2YTYqNmG2YjYrycsJ9in2YTY',
'rdin2YTYqScsJyddLFsuLi5leHRyYS5jdXN0XS5zb3J0KChhLGIpPT5TdHJpbmcoYi5kYXRlKS5sb2NhbGVDb21wYXJlKGEuZGF0ZSl8fFN0cmluZyhiLm5v',
'KS5sb2NhbGVDb21wYXJlKGEubm8pKS5tYXAoYz0+e2NvbnN0IHM9Y3VzdFN0YXRlKGMpO3JldHVybiBgPHRyPjx0ZD4ke2VzYyhjLm5vKX08L3RkPjx0ZD4k',
'e2VzYyhjLmRhdGUpfTwvdGQ+PHRkPiR7ZXNjKGMud2hvKX08L3RkPjx0ZD4ke2VzYyhjLmhhbmQpfTwvdGQ+PHRkPiR7Yy5saW5lcy5sZW5ndGh9PC90ZD48',
'dGQ+PHNwYW4gY2xhc3M9InBpbGwgJHtDU1Rbc11bMV19Ij4ke0NTVFtzXVswXX08L3NwYW4+PC90ZD48dGQ+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWN2',
'aWV3PSIke2VzYyhjLmlkKX0iPti52LHYtiDZiNi32KjYp9i52Kk8L2J1dHRvbj48L3RkPjwvdHI+YH0pLmpvaW4oJycpLCfZhNinINiq2YjYrNivINiz2YbY',
'r9in2Kog2LnZh9iv2Kkg2KjYudivJyl9PC9kaXY+YDsKY29uc3QgbGluZUh0bWw9KGwsaSk9PmA8ZGl2IGNsYXNzPSJjYXJkIiBzdHlsZT0ibWFyZ2luOjEw',
'cHggMDtwYWRkaW5nOjEycHgiPjxkaXYgY2xhc3M9ImZvcm0iPiR7ZmllbGQoJ25hbWUnLCfYp9mE2KPYr9in2KkgLyDYp9mE2LXZhtmBJyxsLm5hbWUsJ3Rl',
'eHQnLGByZXF1aXJlZCBkYXRhLWY9Im5hbWUiIGRhdGEtaT0iJHtpfSJgKX0ke2ZpZWxkKCdjb2RlJywn2KfZhNmD2YjYrycsbC5jb2RlLCd0ZXh0JyxgZGF0',
'YS1mPSJjb2RlIiBkYXRhLWk9IiR7aX0iYCl9JHtmaWVsZCgnc2VyaWFsJywn2KfZhNix2YLZhSDYp9mE2KrYs9mE2LPZhNmKJyxsLnNlcmlhbCwndGV4dCcs',
'YGRhdGEtZj0ic2VyaWFsIiBkYXRhLWk9IiR7aX0iYCl9JHtmaWVsZCgncXR5Jywn2KfZhNmD2YXZitipJyxsLnF0eSwnbnVtYmVyJyxgbWluPSIwLjAxIiBz',
'dGVwPSJhbnkiIGRhdGEtZj0icXR5IiBkYXRhLWk9IiR7aX0iYCl9PGxhYmVsPtin2YTYrdin2YTYqTxzZWxlY3QgZGF0YS1mPSJjb25kIiBkYXRhLWk9IiR7',
'aX0iPiR7Q09ORFMubWFwKGM9PmA8b3B0aW9uICR7bC5jb25kPT09Yz8nc2VsZWN0ZWQnOicnfT4ke2N9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+',
'PC9sYWJlbD48L2Rpdj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tdG9wOjhweDthbGlnbi1pdGVtczpjZW50ZXIiPiR7UEhbbC5waG90b10/YDxp',
'bWcgc3JjPSIke1BIW2wucGhvdG9dfSIgYWx0PSIiIHN0eWxlPSJoZWlnaHQ6NjRweDtib3JkZXItcmFkaXVzOjhweDtib3JkZXI6MXB4IHNvbGlkIHZhcigt',
'LWxpbmUpIj5gOic8c3BhbiBjbGFzcz0ibXV0Ij7ZhNinINiq2YjYrNivINi12YjYsdipPC9zcGFuPid9PGxhYmVsIGNsYXNzPSJidG4gJHtQSFtsLnBob3Rv',
'XT8nJzoncHJpJ30iIHN0eWxlPSJmbGV4OjAgMCBhdXRvO2ZvbnQtc2l6ZToxM3B4Ij7wn5O3ICR7UEhbbC5waG90b10/J9iq2LrZitmK2LEg2KfZhNi12YjY',
'sdipJzon2LXZiNmR2LEg2KPZiCDYp9iu2KrYsSDYtdmI2LHYqSd9PGlucHV0IHR5cGU9ImZpbGUiIGFjY2VwdD0iaW1hZ2UvKiIgY2FwdHVyZT0iZW52aXJv',
'bm1lbnQiIGhpZGRlbiBkYXRhLXBob3RvPSIke2l9Ij48L2xhYmVsPiR7Y2YubGluZXMubGVuZ3RoPjE/YDxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0i',
'YnRuIGJhZCIgZGF0YS1ybWxpbmU9IiR7aX0iPtit2LDZgSDYp9mE2KjZhtivPC9idXR0b24+YDonJ308L2Rpdj48L2Rpdj5gOwpmdW5jdGlvbiBkcmF3Q0Yo',
'KXsKICBjb25zdCBlbD1kb2N1bWVudC5hY3RpdmVFbGVtZW50OwogICQoJyNkbGcnKS5jbGFzc05hbWU9J3dpZGUnOwogICQoJyNkbGcnKS5pbm5lckhUTUw9',
'YDxmb3JtIGlkPSJjdXN0Rm9ybSI+PGgyPtiz2YbYryDYudmH2K/YqSDYrNiv2YrYrzwvaDI+PGRpdiBjbGFzcz0iZm9ybSI+PGxhYmVsPtin2YTZhdiz2KrZ',
'hNmFPGlucHV0IGRhdGEtZj0id2hvIiBsaXN0PSJyY3YiIHZhbHVlPSIke2VzYyhjZi53aG8pfSIgcmVxdWlyZWQgYXV0b2NvbXBsZXRlPSJvZmYiPjwvbGFi',
'ZWw+PGRhdGFsaXN0IGlkPSJyY3YiPiR7Wy4uLm5ldyBTZXQoWy4uLkJBU0UucGVvcGxlLmZpbHRlcihwPT5wWzNdPT09J0VsZWN0cmljYWwgVGVhbScpLm1h',
'cChwPT5wWzFdKSwuLi5leHRyYS5jdXN0Lm1hcChjPT5jLndobyldKV0ubWFwKG49PmA8b3B0aW9uIHZhbHVlPSIke2VzYyhuKX0iPmApLmpvaW4oJycpfTwv',
'ZGF0YWxpc3Q+JHtwZXJzb24oJ2hhbmQnLCfYp9mE2YXZj9iz2YTZkNmR2YUnLCdXYXJlaG91c2UgVGVhbScsY2YuaGFuZCkucmVwbGFjZSgnPHNlbGVjdCBu',
'YW1lPSJoYW5kIj4nLCc8c2VsZWN0IG5hbWU9ImhhbmQiIGRhdGEtZj0iaGFuZCI+Jyl9JHtmaWVsZCgnZGF0ZScsJ9in2YTYqtin2LHZitiuJyxjZi5kYXRl',
'LCdkYXRlJywncmVxdWlyZWQgZGF0YS1mPSJkYXRlIicpfSR7ZmllbGQoJ25vdGVzJywn2YXZhNin2K3YuNin2KonLGNmLm5vdGVzLCd0ZXh0JywnZGF0YS1m',
'PSJub3RlcyInKX08L2Rpdj4ke2NmLmxpbmVzLm1hcChsaW5lSHRtbCkuam9pbignJyl9PGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIHR5cGU9ImJ1dHRvbiIg',
'Y2xhc3M9ImJ0biIgZGF0YS1hY3Q9ImFkZGxpbmUiPisg2KXYttin2YHYqSDYqNmG2K88L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7YrdmB2Lgg',
'2KfZhNiz2YbYrzwvYnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIiBkYXRhLWFjdD0iY2xvc2UiPtil2YTYutin2KE8L2J1dHRvbj48',
'L2Rpdj48L2Zvcm0+YDsKICBpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dNb2RhbCgpOwp9CmFzeW5jIGZ1bmN0aW9uIHZpZXdDdXN0KGlkKXsK',
'ICBjb25zdCBjPWV4dHJhLmN1c3QuZmluZCh4PT54LmlkPT09aWQpO2lmKCFjKXJldHVybjsKICBhd2FpdCBQcm9taXNlLmFsbChjLmxpbmVzLm1hcChsPT5n',
'ZXRQaG90byhsLnBob3RvKSkpOwogIGNvbnN0IHM9Y3VzdFN0YXRlKGMpOwogICQoJyNkbGcnKS5jbGFzc05hbWU9J3dpZGUnOwogICQoJyNkbGcnKS5pbm5l',
'ckhUTUw9YDxkaXYgY2xhc3M9InJvdyIgc3R5bGU9Imp1c3RpZnktY29udGVudDpzcGFjZS1iZXR3ZWVuO21hcmdpbi1ib3R0b206OHB4Ij48aDI+JHtlc2Mo',
'Yy5ubyl9IDxzcGFuIGNsYXNzPSJwaWxsICR7Q1NUW3NdWzFdfSI+JHtDU1Rbc11bMF19PC9zcGFuPjwvaDI+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWFj',
'dD0iY2xvc2UiPtil2LrZhNin2YI8L2J1dHRvbj48L2Rpdj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjEwcHgiPiR7d2luZG93LmNs',
'YXVkZT8nJzpgPGJ1dHRvbiBjbGFzcz0iYnRuIHByaSIgZGF0YS1jcHJpbnQ9IiR7ZXNjKGlkKX0iPti32KjYp9i52Kkg2YTZhNiq2YjZgtmK2Lk8L2J1dHRv',
'bj5gfTxidXR0b24gY2xhc3M9ImJ0biAke3dpbmRvdy5jbGF1ZGU/J3ByaSc6Jyd9IiBkYXRhLWN3b3JkPSIke2VzYyhpZCl9Ij7YqtmG2LLZitmEIFdvcmQ8',
'L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGRhdGEtY2NvcHk9IjEiPtmG2LPYriDZhNmE2LXZgtmHINmB2YogV29yZDwvYnV0dG9uPjwvZGl2PiR7cGFw',
'ZXIoY3VzdFJlcG9ydChjKSl9PGgzPtiq2LPYrNmK2YQg2KfZhNil2LHYrNin2Lk8L2gzPiR7dGFibGUoWyfYp9mE2KjZhtivJywn2KfZhNit2KfZhNipJywn',
'J10sYy5saW5lcy5tYXAoKGwsaSk9PmA8dHI+PHRkPjxiZGk+JHtlc2MobC5uYW1lKX08L2JkaT4gPHNwYW4gY2xhc3M9Im11dCI+JHtlc2MobC5zZXJpYWwp',
'fTwvc3Bhbj48L3RkPjx0ZD4ke2wuYmFjaz8n2LHYrNi5ICcrZXNjKGwuYmFjayk6J9mB2Yog2KfZhNi52YfYr9ipJ308L3RkPjx0ZD4ke2wuYmFjaz8nJzpg',
'PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLWNiYWNrPSIke2VzYyhpZCl9fCR7aX0iPtiq2LPYrNmK2YQg2KfZhNil2LHYrNin2Lk8L2J1dHRvbj5gfTwvdGQ+',
'PC90cj5gKS5qb2luKCcnKSl9PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDoxMHB4Ij48YnV0dG9uIGNsYXNzPSJidG4gYmFkIiBkYXRhLWNk',
'ZWw9IiR7ZXNjKGlkKX0iPtit2LDZgSDYp9mE2LPZhtivPC9idXR0b24+PC9kaXY+YDsKICBpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycpLnNob3dNb2Rh',
'bCgpOwp9CmNvbnN0IGN1c3RSZXBvcnQ9Yz0+KHt0aXRsZTon2LPZhtivINiq2LPZhNmK2YUg2LnZh9iv2Kkg2LTYrti12YrYqScsc3ViOifYsdmC2YUgJytj',
'Lm5vKycgwrcgJytjLmRhdGUsc2VjdGlvbnM6WwogIHtoOifYqNmK2KfZhtin2Kog2KfZhNiz2YbYrycsaGVhZHM6WyfYp9mE2YXYs9iq2YTZhScsJ9in2YTZ',
'hdmP2LPZhNmQ2ZHZhScsJ9in2YTYqtin2LHZitiuJywn2LHZgtmFINin2YTYs9mG2K8nLCfZhdmE2KfYrdi42KfYqiddLHJvd3M6W1tjLndobyxjLmhhbmQs',
'Yy5kYXRlLGMubm8sYy5ub3Rlc3x8JyddXX0sCiAge2g6J9io2YbZiNivINin2YTYudmH2K/YqScsaGVhZHM6WyfZhScsJ9in2YTYo9iv2KfYqSAvINin2YTY',
'tdmG2YEnLCfYp9mE2YPZiNivJywn2KfZhNix2YLZhSDYp9mE2KrYs9mE2LPZhNmKJywn2KfZhNmD2YXZitipJywn2KfZhNit2KfZhNipJywn2KfZhNi12YjY',
'sdipJ10scm93czpjLmxpbmVzLm1hcCgobCxpKT0+W2krMSxsLm5hbWUsbC5jb2RlLGwuc2VyaWFsLGwucXR5LGwuY29uZCx7aW1nOlBIW2wucGhvdG9dfHwn',
'J31dKSwKICAgcGxlZGdlOifYo9mC2LEg2KPZhtinICcrYy53aG8rJyDYqNin2LPYqtmE2KfZhSDYp9mE2KPYr9mI2KfYqiDZiNin2YTZhdi52K/Yp9iqINin',
'2YTZhdio2YrZhtipINij2LnZhNin2Ycg2YjYtdmI2LHZh9inINin2YTZhdix2YHZgtipINio2K3Yp9mE2KrZh9inINin2YTZhdmI2LbYrdip2Iwg2YjYo9iq',
'2LnZh9ivINio2KfZhNmF2K3Yp9mB2LjYqSDYudmE2YrZh9inINmI2KXYudin2K/YqtmH2Kcg2LnZhtivINin2YTYt9mE2Kgg2KPZiCDYudmG2K8g2KfZhtiq',
'2YfYp9ihINin2YTYudmF2YTYjCDZiNij2KrYrdmF2YQg2YXYs9ik2YjZhNmK2Kkg2YHZgtiv2YfYpyDYo9mIINiq2YTZgdmH2KcuJywKICAgc2lnbjpbJ9in',
'2YTZhdiz2KrZhNmFOiAnK2Mud2hvKycg4oCUINin2YTYqtmI2YLZiti5Jywn2KfZhNmF2Y/Ys9mE2ZDZkdmFOiAnK2MuaGFuZCsnIOKAlCDYp9mE2KrZiNmC',
'2YrYuScsJ9ij2YXZitmGINin2YTZhdiu2LLZhiddfV0sc2lnbjpbXX0pOwphc3luYyBmdW5jdGlvbiBzYXZlQ0YoZixidG4pewogIGNvbnN0IEw9Y2YubGlu',
'ZXMubWFwKGw9Pih7Li4ubCxuYW1lOmwubmFtZS50cmltKCkscXR5Om51bShsLnF0eSl8fDF9KSk7CiAgaWYoIWNmLndoby50cmltKCkpcmV0dXJuIHRvYXN0',
'KCfYp9mD2KrYqCDYp9iz2YUg2KfZhNmF2LPYqtmE2YUnKTtpZighY2YuaGFuZClyZXR1cm4gdG9hc3QoJ9in2K7YqtixINin2YTZhdmP2LPZhNmQ2ZHZhScp',
'OwogIGlmKEwuc29tZShsPT4hbC5uYW1lKSlyZXR1cm4gdG9hc3QoJ9in2YPYqtioINin2LPZhSDZg9mEINio2YbYrycpOwogIGlmKEwuc29tZShsPT4hbC5w',
'aG90bykpcmV0dXJuIHRvYXN0KCfZhNin2LLZhSDYtdmI2LHYqSDZhNmD2YQg2KjZhtivJyk7CiAgYnRuLmRpc2FibGVkPXRydWU7dWkud2hvPWNmLmhhbmQ7',
'a2VlcCgpOwogIGZvcihjb25zdCBsIG9mIEwpaWYobC5pc25ldyYmIWF3YWl0IHB1dFBob3RvKGwucGhvdG8sUEhbbC5waG90b10pKXtidG4uZGlzYWJsZWQ9',
'ZmFsc2U7cmV0dXJufQogIGNvbnN0IGRvYz17bm86Y3VzdE5vKCksZGF0ZTpjZi5kYXRlLHdobzpjZi53aG8udHJpbSgpLGhhbmQ6Y2YuaGFuZCxub3Rlczpj',
'Zi5ub3Rlcy50cmltKCksbGluZXM6TC5tYXAobD0+KHtuYW1lOmwubmFtZSxjb2RlOmwuY29kZS50cmltKCksc2VyaWFsOmwuc2VyaWFsLnRyaW0oKSxxdHk6',
'bC5xdHksY29uZDpsLmNvbmQscGhvdG86bC5waG90byxiYWNrOicnfSkpLGF0OkRhdGUubm93KCl9OwogIGlmKGF3YWl0IHdyaXRlKCdjdXN0Jyx1aWQoJ2Mn',
'KSxkb2MpKXskKCcjZGxnJykuY2xvc2UoKTtjZj1udWxsO3JlbmRlcigpO3RvYXN0KCfYqtmFINit2YHYuCDYp9mE2LPZhtivICcrZG9jLm5vKX1lbHNlIGJ0',
'bi5kaXNhYmxlZD1mYWxzZTsKfQoKLyogLS0tLS0tLS0tLSBwcmV2aW91cyB5ZWFycyAtLS0tLS0tLS0tICovCmZ1bmN0aW9uIHBhcnNlQ1NWKHQpe2NvbnN0',
'IHJvd3M9W107bGV0IHI9W10sYz0nJyxxPWZhbHNlO3Q9dC5yZXBsYWNlKC9eXHVmZWZmLywnJyk7Zm9yKGxldCBpPTA7aTx0Lmxlbmd0aDtpKyspe2NvbnN0',
'IGNoPXRbaV07aWYocSl7aWYoY2g9PT0nIicpe2lmKHRbaSsxXT09PSciJyl7Yys9JyInO2krK31lbHNlIHE9ZmFsc2V9ZWxzZSBjKz1jaH1lbHNlIGlmKGNo',
'PT09JyInKXE9dHJ1ZTtlbHNlIGlmKGNoPT09JywnfHxjaD09PSc7J3x8Y2g9PT0nXHQnKXtyLnB1c2goYyk7Yz0nJ31lbHNlIGlmKGNoPT09J1xuJ3x8Y2g9',
'PT0nXHInKXtpZihjaD09PSdccicmJnRbaSsxXT09PSdcbicpaSsrO3IucHVzaChjKTtjPScnO2lmKHIuc29tZSh4PT54IT09JycpKXJvd3MucHVzaChyKTty',
'PVtdfWVsc2UgYys9Y2h9ci5wdXNoKGMpO2lmKHIuc29tZSh4PT54IT09JycpKXJvd3MucHVzaChyKTtyZXR1cm4gcm93c30KY29uc3QgcGRhdGU9dj0+e3Y9',
'U3RyaW5nKHY/PycnKS50cmltKCk7bGV0IG07aWYoL15cZHs0fS1cZHsyfS1cZHsyfS8udGVzdCh2KSlyZXR1cm4gdi5zbGljZSgwLDEwKTtpZihtPXYubWF0',
'Y2goL14oXGR7MSwyfSlbXC9cLS5dKFxkezEsMn0pW1wvXC0uXShcZHs0fSkvKSlyZXR1cm4gbVszXSsnLScrbVsyXS5wYWRTdGFydCgyLCcwJykrJy0nK21b',
'MV0ucGFkU3RhcnQoMiwnMCcpO2lmKC9eXGR7NX0kLy50ZXN0KHYpKXJldHVybiBuZXcgRGF0ZShEYXRlLlVUQygxODk5LDExLDMwKSt2Kjg2NGU1KS50b0lT',
'T1N0cmluZygpLnNsaWNlKDAsMTApO3JldHVybicnfTsKYXN5bmMgZnVuY3Rpb24gcGVyc2lzdFBhc3QoKXsKICBpZighb25saW5lKXt0cnl7bG9jYWxTdG9y',
'YWdlLnNldEl0ZW0oJ2JiLXBhc3QnLEpTT04uc3RyaW5naWZ5KHBhc3REb2NzKSk7cmV0dXJuIHRydWV9Y2F0Y2goZSl7dG9hc3QoJ9mF2LPYp9it2Kkg2KfZ',
'hNmF2KrYtdmB2K0g2YXZhdiq2YTYptip2Iwg2KfZhNiz2YbYqSDZhNmFINiq2Y/YrdmB2LgnKTtyZXR1cm4gZmFsc2V9fXJldHVybiB0cnVlfQphc3luYyBm',
'dW5jdGlvbiBpbXBvcnRQYXN0KGZpbGUpewogIGlmKEdTKXJldHVybiB0b2FzdCgn2YHZiiDZiNi22Lkg2KfZhNi02YrYqjog2KPYttmBINiq2KfYqCBIaXN0',
'b3J5XzIwMjUg2KjZhtmB2LMg2KrYsdiq2YrYqCDYo9i52YXYr9ipIEhpc3RvcnlfMjAyNiDZiNmH2YrYuNmH2LEg2KrZhNmC2KfYptmK2YvYpycpOwogIGNv',
'bnN0IHJvd3M9cGFyc2VDU1YoYXdhaXQgZmlsZS50ZXh0KCkpO2lmKHJvd3MubGVuZ3RoPDIpcmV0dXJuIHRvYXN0KCfYp9mE2YXZhNmBINmB2KfYttmKJyk7',
'CiAgY29uc3QgSD1yb3dzWzBdLm1hcCh4PT54LnRvTG93ZXJDYXNlKCkudHJpbSgpKSxpeD1yZT0+SC5maW5kSW5kZXgoaD0+cmUudGVzdChoKSk7CiAgY29u',
'c3QgYz17d2g6aXgoL3dhcmVob3VzZXzYp9mE2YXYrtiy2YYvKSxkYXRlOml4KC9kYXRlfNin2YTYqtin2LHZitiuLyksdHlwZTppeCgvZXZlbnR8dHlwZXzY',
'p9mE2K3YsdmD2Kl82YbZiNi5LyksaXRlbTppeCgvaXRlbSBpZHzYsdmC2YUg2KfZhNiq2LnYsdmK2YEvKT49MD9peCgvaXRlbSBpZHzYsdmC2YUg2KfZhNiq',
'2LnYsdmK2YEvKTppeCgvaXRlbSBjb2RlfNmD2YjYr3xeaWQkfNin2YTYtdmG2YEvKSxxdHk6aXgoL3F0eXxxdWFudGl0eXzYp9mE2YPZhdmK2KkvKSxyZWY6',
'aXgoL3JlZnzYp9mE2KXYsNmGLyksbG9jOml4KC9sb2NhdGlvbnzYp9mE2YXZiNmC2LkvKSxzZXJpYWw6aXgoL3NlcmlhbHzYp9mE2LPZitix2YrYp9mEfNin',
'2YTYqtiz2YTYs9mE2YovKX07CiAgaWYoYy5kYXRlPDB8fGMuaXRlbTwwfHxjLnF0eTwwfHxjLnR5cGU8MClyZXR1cm4gdG9hc3QoJ9in2YTZhdmE2YEg2YTY',
'p9iy2YUg2YrYrdiq2YjZiiDYo9i52YXYr9ipOiDYp9mE2KrYp9ix2YrYriDZiNin2YTYrdix2YPYqSDZiNin2YTYtdmG2YEg2YjYp9mE2YPZhdmK2KknKTsK',
'ICBjb25zdCBieT17fTtsZXQgc2tpcHBlZD0wOwogIGZvcihjb25zdCByIG9mIHJvd3Muc2xpY2UoMSkpe2NvbnN0IGQ9cGRhdGUocltjLmRhdGVdKSxyYXc9',
'U3RyaW5nKHJbYy5pdGVtXT8/JycpLnRyaW0oKSxxPW51bShyW2MucXR5XSk7aWYoIWR8fCFyYXd8fCFxKXtza2lwcGVkKys7Y29udGludWV9CiAgICBjb25z',
'dCB5PWQuc2xpY2UoMCw0KTtpZih5Pj0nMjAyNicpe3NraXBwZWQrKztjb250aW51ZX0KICAgIGNvbnN0IGl0PWZpbmRJdGVtKHJhdyksdHA9U3RyaW5nKHJb',
'Yy50eXBlXT8/JycpLnRyaW0oKSxrZXk9T2JqZWN0LmtleXMoVFlQRVMpLmZpbmQoaz0+ay50b0xvd2VyQ2FzZSgpPT09dHAudG9Mb3dlckNhc2UoKSl8fHRw',
'LGc9az0+Y1trXT49MD9TdHJpbmcocltjW2tdXT8/JycpLnRyaW0oKTonJzsKICAgIChieVt5XXx8KGJ5W3ldPVtdKSkucHVzaChbZygnd2gnKS50b1VwcGVy',
'Q2FzZSgpLGQsa2V5LGl0P2l0LmlkOnJhdyxxLGcoJ3JlZicpLGcoJ2xvYycpLGcoJ3NlcmlhbCcpXSl9CiAgY29uc3QgeWVhcnM9T2JqZWN0LmtleXMoYnkp',
'O2lmKCF5ZWFycy5sZW5ndGgpcmV0dXJuIHRvYXN0KCfZhdinINmB2YrYtCDYtdmB2YjZgSDYtdin2YTYrdipLiDYp9mE2KrZiNin2LHZitiuINmE2KfYstmF',
'INiq2YPZiNmGINmC2KjZhCAyMDI2Jysoc2tpcHBlZD8nICjYp9iq2KzYp9mH2YQgJytza2lwcGVkKycg2LXZgSknOicnKSk7CiAgY29uc3Qgb2xkPXBhc3RE',
'b2NzLmZpbHRlcihkPT55ZWFycy5pbmNsdWRlcyhTdHJpbmcoZC55ZWFyKSkpLG5ldT1bXTsKICBmb3IoY29uc3QgeSBvZiB5ZWFycylmb3IobGV0IGs9MDtr',
'KjMwMDxieVt5XS5sZW5ndGg7aysrKW5ldS5wdXNoKHtpZDoncCcreSsnXycrayx5ZWFyOit5LHJvd3M6YnlbeV0uc2xpY2UoayozMDAsayozMDArMzAwKX0p',
'OwogIGlmKG9ubGluZSl7dHJ5e2Zvcihjb25zdCBkIG9mIG9sZClhd2FpdCBkYi5kb2MoJ3Bhc3QvJytkLmlkKS5kZWxldGUoKTtmb3IoY29uc3QgZCBvZiBu',
'ZXUpe2NvbnN0IHg9ey4uLmR9O2RlbGV0ZSB4LmlkO2F3YWl0IGRiLmRvYygncGFzdC8nK2QuaWQpLnNldCh4KX19Y2F0Y2goZSl7cmV0dXJuIHRvYXN0KCfY',
'p9mE2K3Zgdi4INmE2YUg2YrYqtmFLiDYqtij2YPYryDZhdmGINin2YTYp9iq2LXYp9mEINmI2YXZhiDYtdmE2KfYrdmK2Kkg2KfZhNiq2LnYr9mK2YQnKX19',
'CiAgcGFzdERvY3M9Wy4uLnBhc3REb2NzLmZpbHRlcihkPT4hb2xkLmluY2x1ZGVzKGQpKSwuLi5uZXVdOwogIGlmKCFhd2FpdCBwZXJzaXN0UGFzdCgpKXJl',
'dHVybjsKICBjb21wdXRlKCk7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg2KfYs9iq2YrYsdin2K8gJyt5ZWFycy5qb2luKCfYjCAnKSsoc2tpcHBlZD8nICjYp9iq',
'2KzYp9mH2YQgJytza2lwcGVkKycg2LXZgSDYutmK2LEg2LXYp9mE2K0pJzonJykpOwp9CmFzeW5jIGZ1bmN0aW9uIGRlbFBhc3QoeSl7CiAgY29uc3QgZGVs',
'PXBhc3REb2NzLmZpbHRlcihkPT5TdHJpbmcoZC55ZWFyKT09PVN0cmluZyh5KSk7CiAgaWYob25saW5lKXt0cnl7Zm9yKGNvbnN0IGQgb2YgZGVsKWF3YWl0',
'IGRiLmRvYygncGFzdC8nK2QuaWQpLmRlbGV0ZSgpfWNhdGNoKGUpe3JldHVybiB0b2FzdCgn2KfZhNit2LDZgSDZhNmFINmK2KrZhScpfX0KICBwYXN0RG9j',
'cz1wYXN0RG9jcy5maWx0ZXIoZD0+IWRlbC5pbmNsdWRlcyhkKSk7YXdhaXQgcGVyc2lzdFBhc3QoKTtjb21wdXRlKCk7cmVuZGVyKCk7Cn0KY29uc3QgcGFz',
'dFllYXJzPSgpPT57Y29uc3QgbT17fTtQQVNULmZvckVhY2goeD0+e2NvbnN0IHk9U3RyaW5nKHguZGF0ZSkuc2xpY2UoMCw0KTttW3ldPShtW3ldfHwwKSsx',
'fSk7cmV0dXJuIG19OwoKLyogLS0tLS0tLS0tLSBjb21wYW55IHNldHRpbmdzIC0tLS0tLS0tLS0gKi8KYXN5bmMgZnVuY3Rpb24gc2F2ZUJyYW5kKGQpewog',
'IGlmKHdpbmRvdy5CQlUmJiFCQlUuY2FuKCdhZG1pbicpJiZ0eXBlb2YgZC51c2Vycz09PSdzdHJpbmcnJiYhQkJVLnNlbGZQaW4oZC51c2VycykpcmV0dXJu',
'IGZhbHNlOwogIGNvbnN0IGRvYz17Y29tcGFueTpkLmNvbXBhbnl8fERFRkJSQU5ELmNvbXBhbnksdGl0bGU6ZC50aXRsZXx8REVGQlJBTkQudGl0bGUsbG9n',
'bzpsb2dvT2soZC5sb2dvKSxwcmVmczp0eXBlb2YgZC5wcmVmcz09PSdzdHJpbmcnP2QucHJlZnMuc2xpY2UoMCw0NTAwMCk6YnJhbmQucHJlZnMsdXNlcnM6',
'dHlwZW9mIGQudXNlcnM9PT0nc3RyaW5nJz9kLnVzZXJzLnNsaWNlKDAsNDAwMDApOmJyYW5kLnVzZXJzfTsKICBpZihHUyl7Y29uc3QgZz17Li4uZG9jfTtp',
'Zih0eXBlb2YgZC51c2VycyE9PSdzdHJpbmcnKWRlbGV0ZSBnLnVzZXJzO2lmKHR5cGVvZiBkLnByZWZzIT09J3N0cmluZycpZGVsZXRlIGcucHJlZnM7cmV0',
'dXJuIHNoZWV0T3AoJ3NhdmVCcmFuZCcsW2ddKX0KICBpZihvbmxpbmUpe3RyeXthd2FpdCBkYi5kb2MoJ3NldHRpbmdzL2JyYW5kJykuc2V0KGRvYyk7c2V0',
'QnJhbmQoZG9jKTtyZXR1cm4gdHJ1ZX1jYXRjaChlKXt0b2FzdCgn2KfZhNit2YHYuCDZhNmFINmK2KrZhS4g2KrYo9mD2K8g2YXZhiDYp9mE2KfYqti12KfZ',
'hCDZiNmF2YYg2LXZhNin2K3ZitipINin2YTYqti52K/ZitmEJyk7cmV0dXJuIGZhbHNlfX0KICB0cnl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oJ2JiLWJyYW5k',
'JyxKU09OLnN0cmluZ2lmeShkb2MpKX1jYXRjaChlKXt0b2FzdCgn2YXYs9in2K3YqSDYp9mE2YXYqti12YHYrSDZhdmF2KrZhNim2KnYjCDYp9mE2KrYutmK',
'2YrYsSDZhNmFINmK2Y/YrdmB2LgnKTtyZXR1cm4gZmFsc2V9CiAgc2V0QnJhbmQoZG9jKTtyZXR1cm4gdHJ1ZTsKfQpmdW5jdGlvbiBsb2FkTG9nbyhmaWxl',
'KXsKICBjb25zdCBpbWc9bmV3IEltYWdlKCksdXJsPVVSTC5jcmVhdGVPYmplY3RVUkwoZmlsZSk7CiAgaW1nLm9ubG9hZD1hc3luYygpPT57bGV0IG1heD0z',
'MjAsb3V0PScnO2Rve2NvbnN0IGs9TWF0aC5taW4oMSxtYXgvTWF0aC5tYXgoaW1nLndpZHRofHxtYXgsaW1nLmhlaWdodHx8bWF4KSksYz1kb2N1bWVudC5j',
'cmVhdGVFbGVtZW50KCdjYW52YXMnKTtjLndpZHRoPU1hdGgubWF4KDEsKGltZy53aWR0aHx8bWF4KSprfDApO2MuaGVpZ2h0PU1hdGgubWF4KDEsKGltZy5o',
'ZWlnaHR8fG1heCkqa3wwKTtjLmdldENvbnRleHQoJzJkJykuZHJhd0ltYWdlKGltZywwLDAsYy53aWR0aCxjLmhlaWdodCk7b3V0PWMudG9EYXRhVVJMKCdp',
'bWFnZS9wbmcnKTttYXg9bWF4Ki43NXwwfXdoaWxlKG91dC5sZW5ndGg+NDUwMDAmJm1heD40MCk7VVJMLnJldm9rZU9iamVjdFVSTCh1cmwpOwogICAgY29u',
'c3QgZj0kKCcjYnJhbmRGb3JtJyksdj1mP09iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZikpOmJyYW5kOwogICAgaWYoYXdhaXQgc2F2ZUJyYW5k',
'KHtjb21wYW55OnYuY29tcGFueSx0aXRsZTp2LnRpdGxlLGxvZ286b3V0fSkpe2RpcnR5PWZhbHNlO3JlbmRlcigpO3RvYXN0KCfYqtmFINit2YHYuCDYp9mE',
'2YTZiNis2YgnKX19OwogIGltZy5vbmVycm9yPSgpPT50b2FzdCgn2KrYudiw2LEg2YHYqtitINin2YTYtdmI2LHYqScpO2ltZy5zcmM9dXJsOwp9ClZJRVdT',
'LnNldHRpbmdzPSgpPT5gJHt3aW5kb3cuQkJVP0JCVS5odG1sKCk6Jyd9JHt3aW5kb3cuQkJQP0JCUC5odG1sKCk6Jyd9PGRpdiBjbGFzcz0iY2FyZCIgc3R5',
'bGU9Im1heC13aWR0aDo2NDBweDttYXJnaW4tYm90dG9tOjE0cHgiPjxoMj7Yp9mE2LPZhtmI2KfYqiDYp9mE2LPYp9io2YLYqTwvaDI+PHAgY2xhc3M9Im11',
'dCI+2LPZhtipIDIwMjYg2YXYr9mF2KzYqS4g2KrZgtiv2LEg2KrYttmK2YEg2LPZhtmI2KfYqiDZgtio2YTZh9inINmE2KrYuNmH2LEg2YHZiiDYp9mE2YTZ',
'iNit2Kkg2YjYqtmC2LHZitixINin2YTYp9iz2KrZh9mE2KfZgyDZiNin2YTYs9is2YQg2YjYqtmC2KfYsdmK2LEg2KfZhNit2LHZg9in2KouJHtHUz8nINmB',
'2Yog2YjYtti5INin2YTYtNmK2Ko6INij2LbZgSDYqtin2KggSGlzdG9yeV8yMDI1INio2YbZgdizINiq2LHYqtmK2Kgg2KPYudmF2K/YqSBIaXN0b3J5XzIw',
'MjYuJzonJ308L3A+PHVsIGNsYXNzPSJsaXN0Ij4ke09iamVjdC5lbnRyaWVzKHBhc3RZZWFycygpKS5zb3J0KCkubWFwKChbeSxuXSk9PmA8bGk+PHNwYW4+',
'JHt5fTogJHtufSDYrdix2YPYqTwvc3Bhbj4ke0dTPycnOmA8YnV0dG9uIGNsYXNzPSJidG4gYmFkIiBkYXRhLWRlbHllYXI9IiR7eX0iPtit2LDZgTwvYnV0',
'dG9uPmB9PC9saT5gKS5qb2luKCcnKXx8JzxsaSBjbGFzcz0ibXV0Ij7ZhNinINiq2YjYrNivINiz2YbZiNin2Kog2LPYp9io2YLYqSDYqNi52K88L2xpPid9',
'PC91bD4ke0dTPycnOic8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tdG9wOjhweCI+PGxhYmVsIGNsYXNzPSJidG4gcHJpIiBzdHlsZT0iZmxleDow',
'IDAgYXV0bztjb2xvcjp2YXIoLS1hY2NmZyk7Zm9udC1zaXplOjE0cHgiPtin2LPYqtmK2LHYp9ivINiz2YbYqSDZhdmGINmF2YTZgSBDU1Y8aW5wdXQgaWQ9',
'InBhc3RGaWxlIiB0eXBlPSJmaWxlIiBhY2NlcHQ9Ii5jc3YsdGV4dC9jc3YiIGhpZGRlbj48L2xhYmVsPjwvZGl2PjxwIGNsYXNzPSJtdXQiPtin2YTYo9i5',
'2YXYr9ipINin2YTZhdi32YTZiNio2Kk6IERhdGUg2KPZiCDYp9mE2KrYp9ix2YrYrtiMIEV2ZW50INij2YggVHlwZdiMIEl0ZW0gSUQg2KPZiCBJdGVtIENv',
'ZGXYjCBRdHkuINmI2KfYrtiq2YrYp9ix2Yo6IFdhcmVob3VzZSDZiFJlZiDZiExvY2F0aW9uINmIU2VyaWFsLiDYp9mE2LPZhtmI2KfYqiDYp9mE2LPYp9io',
'2YLYqSDZhNmE2YXYudmE2YjZhdin2Kog2YjYp9mE2KrZgtin2LHZitixINmB2YLYtyDZiNmE2Kcg2KrYutmK2LEg2KfZhNij2LHYtdiv2KkuPC9wPid9PC9k',
'aXY+CjxkaXYgY2xhc3M9ImNhcmQiIHN0eWxlPSJtYXgtd2lkdGg6NjQwcHgiPjxmb3JtIGlkPSJicmFuZEZvcm0iIGNsYXNzPSJmb3JtIj4ke2ZpZWxkKCdj',
'b21wYW55Jywn2KfYs9mFINin2YTYtNix2YPYqScsYnJhbmQuY29tcGFueSwndGV4dCcsJ3JlcXVpcmVkIG1heGxlbmd0aD0iODAiJyl9JHtmaWVsZCgndGl0',
'bGUnLCfYp9iz2YUg2KfZhNio2LHZhtin2YXYrCcsYnJhbmQudGl0bGUsJ3RleHQnLCdyZXF1aXJlZCBtYXhsZW5ndGg9IjQwIicpfTxidXR0b24gY2xhc3M9',
'ImJ0biBwcmkiPtit2YHYuDwvYnV0dG9uPjwvZm9ybT48L2Rpdj4KPGRpdiBjbGFzcz0iY2FyZCIgc3R5bGU9Im1heC13aWR0aDo2NDBweDttYXJnaW4tdG9w',
'OjE0cHgiPjxoMj7ZhNmI2KzZiCDYp9mE2LTYsdmD2Kk8L2gyPiR7YnJhbmQubG9nbz9gPHA+PGltZyBzcmM9IiR7YnJhbmQubG9nb30iIGFsdD0ibG9nbyIg',
'c3R5bGU9Im1heC1oZWlnaHQ6MTEwcHg7YmFja2dyb3VuZDojZmZmO3BhZGRpbmc6OHB4O2JvcmRlci1yYWRpdXM6MTBweCI+PC9wPmA6JzxwIGNsYXNzPSJt',
'dXQiPtmE2YUg2YrYqtmFINix2YHYuSDZhNmI2KzZiCDYqNi52K8uPC9wPid9PGRpdiBjbGFzcz0icm93Ij48bGFiZWwgY2xhc3M9ImJ0biBwcmkiIHN0eWxl',
'PSJmbGV4OjAgMCBhdXRvO2NvbG9yOnZhcigtLWFjY2ZnKTtmb250LXNpemU6MTRweCI+2KfYrtiq2YrYp9ixINi12YjYsdipINin2YTZhNmI2KzZiDxpbnB1',
'dCBpZD0ibG9nb0ZpbGUiIHR5cGU9ImZpbGUiIGFjY2VwdD0iaW1hZ2UvKiIgaGlkZGVuPjwvbGFiZWw+JHticmFuZC5sb2dvPyc8YnV0dG9uIGNsYXNzPSJi',
'dG4gYmFkIiBkYXRhLWFjdD0ibm9sb2dvIj7Yrdiw2YEg2KfZhNmE2YjYrNmIPC9idXR0b24+JzonJ308L2Rpdj48cCBjbGFzcz0ibXV0Ij7YqNmK2LjZh9ix',
'INmB2Yog2KfZhNmC2KfYptmF2Kkg2YjZgdmKINin2YTYqtmC2KfYsdmK2LEg2KfZhNmF2LfYqNmI2LnYqSDZiNmF2YTZgSBXb3JkLjwvcD48L2Rpdj5gOwoK',
'LyogLS0tLS0tLS0tLSBwZXJpb2QgYmFsYW5jZXMsIGZpbHRlcnMgYW5kIHJlY29uY2lsaWF0aW9uIC0tLS0tLS0tLS0gKi8KbGV0IE9QRU5fREFURT1CQVNF',
'Lm9wZW5EYXRlfHwnMjAyNi0xMS0zMCc7CmNvbnN0IGFkZERheXM9KGQsbik9Pntjb25zdCB4PW5ldyBEYXRlKGQrJ1QxMjowMDowMFonKTt4LnNldFVUQ0Rh',
'dGUoeC5nZXRVVENEYXRlKCkrbik7cmV0dXJuIHgudG9JU09TdHJpbmcoKS5zbGljZSgwLDEwKX07CmNvbnN0IGVmZkRhdGU9ZD0+e2Q9U3RyaW5nKGR8fCcn',
'KTtyZXR1cm4gL15cZHs0fS1cZHsyfS1cZHsyfS8udGVzdChkKT9kLnNsaWNlKDAsMTApOi9eXGR7NH0tXGR7Mn0kLy50ZXN0KGQpP2QrJy0wMSc6Jyd9Owpj',
'b25zdCBTSUdOPXQ9PlRZUEVTW3RdPy5bMV18fDA7CmNvbnN0IElOX1Q9eydSZWNlaXB0JzoncmVjJywnU2hpcG1lbnQgUmVjZWlwdCc6J3JlYycsJ1JlbGVh',
'c2UgZnJvbSBJbnNwZWN0aW9uJzoncmVjJywnUmV0dXJuIGZyb20gUmVwYWlyJzoncmVjJywnU3RvY2sgQWRqdXN0bWVudCAoKyknOidyZWMnLCdSZXR1cm4g',
'dG8gU3RvY2snOidyZXQnLCdUcmFuc2ZlciBJbic6J3hpbid9Owpjb25zdCBPVVRfVD17J0lzc3VlJzonaXNzJywnVHJhbnNmZXIgT3V0JzoneG91dCcsJ1N0',
'b2NrIEFkanVzdG1lbnQgKC0pJzonYWRqJ307CmNvbnN0IElORk9fVD17J0RhbWFnZWQgUmV0dXJuJzonZG1nJywnUmV0dXJuIGZvciBJbnNwZWN0aW9uJzon',
'aW5zcCcsJ1JldHVybiBmb3IgUmVwYWlyJzoncnByJywnRGFtYWdlZCBEaXNwb3NhbCc6J2Rpc3AnfTsKbGV0IHNraXBwZWRFdj1bXTsKZnVuY3Rpb24gYWxs',
'RXZlbnRzKCl7Y29uc3Qgbz1bXTtza2lwcGVkRXY9W107Y29uc3QgYWRkPShtLHNyYyk9Pntjb25zdCBrPW0uaXRlbSsnfCcrbS53aDtpZighU1Rba10pe3Nr',
'aXBwZWRFdi5wdXNoKG0pO3JldHVybn1vLnB1c2goe2ssaWQ6bS5pdGVtLHdoOm0ud2gsZDplZmZEYXRlKG0uZGF0ZSl8fChzcmM9PT0ndHgnP2FkZERheXMo',
'T1BFTl9EQVRFLDEpOicnKSx1bmRhdGVkOnNyYz09PSd0eCcmJiFlZmZEYXRlKG0uZGF0ZSksdDptLnR5cGUscTpudW0obS5xdHkpLHNyY30pfTtUWC5mb3JF',
'YWNoKG09PmFkZChtLCd0eCcpKTtoaXN0LmZvckVhY2gobT0+YWRkKG0sJ2hpc3QnKSk7UEFTVC5mb3JFYWNoKG09PmFkZChtLCdwYXN0JykpO3JldHVybiBv',
'fQovKiBlZmZlY3Qgb2Ygb25lIGV2ZW50IG9uIHRoZSBhdmFpbGFibGUgYmFsYW5jZSBhdCB0aGUgZW5kIG9mIGRheSBkLgogICBCYWxhbmNlID0gdGhlIHBo',
'eXNpY2FsIGNvdW50IG9uIE9QRU5fREFURSArIG1vdmVtZW50cyBlbnRlcmVkIGFmdGVyIGl0OyBlYXJsaWVyIGRhdGVzIGFyZSBkZXJpdmVkIGJ5IHVuZG9p',
'bmcgYXJjaGl2ZWQgbW92ZW1lbnRzLiAqLwpjb25zdCBlZmZlY3Q9KGUsZCk9Pntjb25zdCBzPVNJR04oZS50KTtpZighcylyZXR1cm4gMDsKICBpZihlLnNy',
'Yz09PSd0eCcpcmV0dXJuIChlLmQ/ZS5kPD1kOmQ+PU9QRU5fREFURSk/cyplLnE6MDsKICBpZighZS5kfHxlLmQ+T1BFTl9EQVRFKXJldHVybiAwO3JldHVy',
'biBkPE9QRU5fREFURSYmZS5kPmQ/LXMqZS5xOjB9Owpjb25zdCBpbkZsb3c9KGUsZnJvbSx0byk9PmUuZCYmZS5kPj1mcm9tJiZlLmQ8PXRvJiYoZS5zcmM9',
'PT0ndHgnfHxlLmQ8PU9QRU5fREFURSk7CmNvbnN0IG9wZW5PZj0oaWQsdyk9Pntjb25zdCBpdD1CWVtpZF07cmV0dXJuIG51bSh3PT09J0FCRVNPJz9pdC5v',
'cGVuQTppdC5vcGVuQil9OwpmdW5jdGlvbiBjYWxjKGZyb20sdG8sd2hmLEUpewogIEU9RXx8YWxsRXZlbnRzKCk7Y29uc3QgcD1hZGREYXlzKGZyb20sLTEp',
'LFI9bmV3IE1hcCgpOwogIGZvcihjb25zdCBrIGluIFNUKXtpZih3aGYmJiFrLmVuZHNXaXRoKCd8Jyt3aGYpKWNvbnRpbnVlO2NvbnN0IFtpZCx3XT1rLnNw',
'bGl0KCd8JyksTz1vcGVuT2YoaWQsdyk7Ui5zZXQoayx7ayxpZCx3aDp3LE8sb3BlbjpPLGNsb3NlOk8scmVjOjAscmV0OjAseGluOjAsaXNzOjAseG91dDow',
'LGFkajowLGRtZzowLGluc3A6MCxycHI6MCxkaXNwOjB9KX0KICBmb3IoY29uc3QgZSBvZiBFKXtjb25zdCByPVIuZ2V0KGUuayk7aWYoIXIpY29udGludWU7',
'ci5vcGVuKz1lZmZlY3QoZSxwKTtyLmNsb3NlKz1lZmZlY3QoZSx0byk7CiAgICBpZihpbkZsb3coZSxmcm9tLHRvKSl7Y29uc3QgYz1JTl9UW2UudF18fE9V',
'VF9UW2UudF18fElORk9fVFtlLnRdO2lmKGMpcltjXSs9ZS5xfX0KICBjb25zdCByb3dzPVsuLi5SLnZhbHVlcygpXSxUPXtvcGVuOjAsY2xvc2U6MCxyZWM6',
'MCxyZXQ6MCx4aW46MCxpc3M6MCx4b3V0OjAsYWRqOjAsZG1nOjAsaW5zcDowLHJwcjowLGRpc3A6MH07CiAgZm9yKGNvbnN0IHIgb2Ygcm93cyl7ci5pbj1y',
'LnJlYytyLnJldCtyLnhpbjtyLm91dD1yLmlzcytyLnhvdXQrci5hZGo7ci5iYWQ9TWF0aC5hYnMoci5vcGVuK3IuaW4tci5vdXQtci5jbG9zZSk+MWUtNjtm',
'b3IoY29uc3QgayBpbiBUKVRba10rPXJba119CiAgVC5pbj1ULnJlYytULnJldCtULnhpbjtULm91dD1ULmlzcytULnhvdXQrVC5hZGo7cmV0dXJuIHtyb3dz',
'LFQsZnJvbSx0b30KfQpmdW5jdGlvbiBidWNrZXRzKGZyb20sdG8sZ3Jhbil7Y29uc3QgYj1bXTsKICBpZihncmFuPT09J2RheScpe2ZvcihsZXQgZD1mcm9t',
'O2Q8PXRvJiZiLmxlbmd0aDw0MDA7ZD1hZGREYXlzKGQsMSkpYi5wdXNoKHtmOmQsdDpkLGw6ZC5zbGljZSg4KX0pfQogIGVsc2UgaWYoZ3Jhbj09PSdtb250',
'aCcpe2xldCB5PStmcm9tLnNsaWNlKDAsNCksbT0rZnJvbS5zbGljZSg1LDcpO2Zvcig7Yi5sZW5ndGg8NDAwOyl7Y29uc3QgZj15KyctJytwYWQyKG0pKyct',
'MDEnLHQ9eSsnLScrcGFkMihtKSsnLScrcGFkMihsYXN0RGF5KHksbSkpO2lmKGY+dG8pYnJlYWs7Yi5wdXNoKHtmOmY8ZnJvbT9mcm9tOmYsdDp0PnRvP3Rv',
'OnQsbDp5KyctJytwYWQyKG0pfSk7aWYoKyttPjEyKXttPTE7eSsrfX19CiAgZWxzZXtmb3IobGV0IHk9K2Zyb20uc2xpY2UoMCw0KTt5PD0rdG8uc2xpY2Uo',
'MCw0KSYmYi5sZW5ndGg8NDAwO3krKyl7Y29uc3QgZj15KyctMDEtMDEnLHQ9eSsnLTEyLTMxJztiLnB1c2goe2Y6Zjxmcm9tP2Zyb206Zix0OnQ+dG8/dG86',
'dCxsOlN0cmluZyh5KX0pfX0KICByZXR1cm4gYn0KZnVuY3Rpb24gc2VyaWVzKGZyb20sdG8sd2hmLGdyYW4sRSl7CiAgRT1FfHxhbGxFdmVudHMoKTtFPUUu',
'ZmlsdGVyKGU9PiF3aGZ8fGUud2g9PT13aGYpO2NvbnN0IEI9YnVja2V0cyhmcm9tLHRvLGdyYW4pOwogIGxldCBiYXNlPTA7Zm9yKGNvbnN0IGsgaW4gU1Qp',
'e2lmKHdoZiYmIWsuZW5kc1dpdGgoJ3wnK3doZikpY29udGludWU7Y29uc3QgW2lkLHddPWsuc3BsaXQoJ3wnKTtiYXNlKz1vcGVuT2YoaWQsdyl9CiAgY29u',
'c3QgcD1hZGREYXlzKGZyb20sLTEpO2xldCBvcGVuPWJhc2U7Zm9yKGNvbnN0IGUgb2YgRSlvcGVuKz1lZmZlY3QoZSxwKTsKICBjb25zdCBpbml0PSgpPT4o',
'e3JlYzowLHJldDowLHhpbjowLGlzczowLHhvdXQ6MCxhZGo6MCxkbWc6MCxpbnNwOjAscnByOjAsZGlzcDowfSk7Qi5mb3JFYWNoKGI9Pk9iamVjdC5hc3Np',
'Z24oYixpbml0KCkpKTsKICBjb25zdCBpZHg9ZD0+Z3Jhbj09PSdkYXknP01hdGgucm91bmQoKERhdGUucGFyc2UoZCktRGF0ZS5wYXJzZShmcm9tKSkvODY0',
'ZTUpOmdyYW49PT0nbW9udGgnPygrZC5zbGljZSgwLDQpLStmcm9tLnNsaWNlKDAsNCkpKjEyKygrZC5zbGljZSg1LDcpLStmcm9tLnNsaWNlKDUsNykpOitk',
'LnNsaWNlKDAsNCktK2Zyb20uc2xpY2UoMCw0KTsKICBmb3IoY29uc3QgZSBvZiBFKXtpZighaW5GbG93KGUsZnJvbSx0bykpY29udGludWU7Y29uc3QgYj1C',
'W2lkeChlLmQpXTtpZighYiljb250aW51ZTtjb25zdCBjPUlOX1RbZS50XXx8T1VUX1RbZS50XXx8SU5GT19UW2UudF07aWYoYyliW2NdKz1lLnF9CiAgbGV0',
'IGN1cj1vcGVuO2Zvcihjb25zdCBiIG9mIEIpe2Iub3Blbj1jdXI7Yi5pbj1iLnJlYytiLnJldCtiLnhpbjtiLm91dD1iLmlzcytiLnhvdXQrYi5hZGo7Yi5j',
'bG9zZT1jdXIrYi5pbi1iLm91dDtjdXI9Yi5jbG9zZTtiLmVzdD1hZGREYXlzKGIuZiwtMSk8T1BFTl9EQVRFfQogIGxldCBkaXJlY3Q9YmFzZTtmb3IoY29u',
'c3QgZSBvZiBFKWRpcmVjdCs9ZWZmZWN0KGUsdG8pOwogIHJldHVybiB7QixvcGVuLGNsb3NlOmN1cixkaXJlY3R9Cn0KLyogLS0tLSBmaWx0ZXIgc3RhdGUg',
'LS0tLSAqLwp1aS5wZj11aS5wZnx8e3k6dG9kYXkoKS5zbGljZSgwLDQpLG06JycsZnJvbTonJyx0bzonJyxncmFuOidhdXRvJyxhbGw6ZmFsc2V9Owpjb25z',
'dCB5ZWFyc0xpc3Q9KCk9PlsuLi5uZXcgU2V0KGFsbEV2ZW50cygpLm1hcChlPT5lLmQuc2xpY2UoMCw0KSkuY29uY2F0KHRvZGF5KCkuc2xpY2UoMCw0KSkp',
'XS5maWx0ZXIoQm9vbGVhbikuc29ydCgpLnJldmVyc2UoKTsKZnVuY3Rpb24gcGZSYW5nZSgpe2NvbnN0IGY9dWkucGY7CiAgaWYoZi5mcm9tJiZmLnRvJiZm',
'LmZyb208PWYudG8pcmV0dXJuIHtmcm9tOmYuZnJvbSx0bzpmLnRvLGxhYmVsOmYuZnJvbSsnIOKGkiAnK2YudG99OwogIGlmKGYueSYmZi5tKXtjb25zdCB5',
'PStmLnksbT0rZi5tO3JldHVybiB7ZnJvbTp5KyctJytwYWQyKG0pKyctMDEnLHRvOnkrJy0nK3BhZDIobSkrJy0nK3BhZDIobGFzdERheSh5LG0pKSxsYWJl',
'bDp5KyctJytwYWQyKG0pfX0KICBpZihmLnkpcmV0dXJuIHtmcm9tOmYueSsnLTAxLTAxJyx0bzpmLnkrJy0xMi0zMScsbGFiZWw6Zi55fTsKICBjb25zdCBk',
'cz1hbGxFdmVudHMoKS5tYXAoZT0+ZS5kKS5maWx0ZXIoQm9vbGVhbikuc29ydCgpO3JldHVybiB7ZnJvbTpkc1swXXx8dG9kYXkoKSx0bzpbZHNbZHMubGVu',
'Z3RoLTFdfHx0b2RheSgpLHRvZGF5KCldLnNvcnQoKS5wb3AoKSxsYWJlbDon2YPZhCDYp9mE2LPZhtmI2KfYqid9fQpjb25zdCBlZmZHcmFuPXI9Pntjb25z',
'dCBnPXVpLnBmLmdyYW47Y29uc3QgZGF5cz0oRGF0ZS5wYXJzZShyLnRvKS1EYXRlLnBhcnNlKHIuZnJvbSkpLzg2NGU1KzE7aWYoZz09PSdkYXknKXJldHVy',
'biBkYXlzPjEyMD8nbW9udGgnOidkYXknO2lmKGc9PT0nbW9udGgnfHxnPT09J3llYXInKXJldHVybiBnO3JldHVybiBkYXlzPD02Mj8nZGF5JzpkYXlzPD0x',
'MTAwPydtb250aCc6J3llYXInfTsKZnVuY3Rpb24gcGZCYXIod2l0aEdyYW4pe2NvbnN0IHI9cGZSYW5nZSgpLGY9dWkucGY7CiAgcmV0dXJuIGA8ZGl2IGNs',
'YXNzPSJjYXJkIHBmYmFyIj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJhbGlnbi1pdGVtczplbmQiPjxsYWJlbCBzdHlsZT0iZmxleDowIDEgMTIwcHgiPtin',
'2YTYs9mG2Kk8c2VsZWN0IGRhdGEtcGY9InkiPjxvcHRpb24gdmFsdWU9IiI+2YPZhCDYp9mE2LPZhtmI2KfYqjwvb3B0aW9uPiR7eWVhcnNMaXN0KCkubWFw',
'KHk9PmA8b3B0aW9uICR7Zi55PT09eSYmIWYuZnJvbT8nc2VsZWN0ZWQnOicnfT4ke3l9PC9vcHRpb24+YCkuam9pbignJyl9PC9zZWxlY3Q+PC9sYWJlbD48',
'bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDEzMHB4Ij7Yp9mE2LTZh9ixPHNlbGVjdCBkYXRhLXBmPSJtIiAke2YueSYmIWYuZnJvbT8nJzonZGlzYWJsZWQnfT48',
'b3B0aW9uIHZhbHVlPSIiPtmD2YQg2KfZhNi02YfZiNixPC9vcHRpb24+JHtbLi4uQXJyYXkoMTIpXS5tYXAoKF8sayk9PmA8b3B0aW9uIHZhbHVlPSIke2sr',
'MX0iICR7K2YubT09PWsrMSYmIWYuZnJvbT8nc2VsZWN0ZWQnOicnfT4ke2srMX08L29wdGlvbj5gKS5qb2luKCcnKX08L3NlbGVjdD48L2xhYmVsPjxsYWJl',
'bCBzdHlsZT0iZmxleDowIDEgMTYwcHgiPtmF2YYg2YrZiNmFPGlucHV0IHR5cGU9ImRhdGUiIGRhdGEtcGY9ImZyb20iIHZhbHVlPSIke3IuZnJvbX0iPjwv',
'bGFiZWw+PGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxNjBweCI+2KXZhNmJINmK2YjZhTxpbnB1dCB0eXBlPSJkYXRlIiBkYXRhLXBmPSJ0byIgdmFsdWU9IiR7',
'ci50b30iPjwvbGFiZWw+JHt3aXRoR3Jhbj9gPGxhYmVsIHN0eWxlPSJmbGV4OjAgMSAxMzBweCI+2KfZhNi52LHYtiDYqNmAPHNlbGVjdCBkYXRhLXBmPSJn',
'cmFuIj4ke1tbJ2F1dG8nLCfYqtmE2YLYp9im2YonXSxbJ2RheScsJ9mK2YjZhSddLFsnbW9udGgnLCfYtNmH2LEnXSxbJ3llYXInLCfYs9mG2KknXV0ubWFw',
'KChbayx2XSk9PmA8b3B0aW9uIHZhbHVlPSIke2t9IiAke2YuZ3Jhbj09PWs/J3NlbGVjdGVkJzonJ30+JHt2fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2Vs',
'ZWN0PjwvbGFiZWw+YDonJ308bGFiZWwgc3R5bGU9ImZsZXg6MCAxIDE0MHB4Ij7Yp9mE2YXYrtiy2YY8c2VsZWN0IGRhdGEtcGY9IndoIj48b3B0aW9uIHZh',
'bHVlPSIiPtin2YTZhdiu2LLZhtmK2YY8L29wdGlvbj4ke1dILm1hcCh3PT5gPG9wdGlvbiAke2ZpbHRlcj09PXc/J3NlbGVjdGVkJzonJ30+JHt3fTwvb3B0',
'aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+PC9kaXY+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ibWFyZ2luLXRvcDo4cHgiPjxidXR0b24gY2xh',
'c3M9ImJ0biIgZGF0YS1wZnE9InRvZGF5Ij7Yp9mE2YrZiNmFPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXBmcT0ibW9udGgiPtmH2LDYpyDY',
'p9mE2LTZh9ixPC9idXR0b24+PGJ1dHRvbiBjbGFzcz0iYnRuIiBkYXRhLXBmcT0ieWVhciI+2YfYsNmHINin2YTYs9mG2Kk8L2J1dHRvbj48c3BhbiBjbGFz',
'cz0ibXV0Ij7Yp9mE2YHYqtix2Kkg2KfZhNmF2LnYsdmI2LbYqTogPGIgZGlyPSJsdHIiPiR7ZXNjKHIubGFiZWwpfTwvYj48L3NwYW4+PC9kaXY+PC9kaXY+',
'YH0KZnVuY3Rpb24gcGZTZXQoayx2KXtjb25zdCBmPXVpLnBmOwogIGlmKGs9PT0neScpe2YueT12O2YubT0nJztmLmZyb209Zi50bz0nJ30KICBlbHNlIGlm',
'KGs9PT0nbScpe2YubT12O2YuZnJvbT1mLnRvPScnfQogIGVsc2UgaWYoaz09PSdmcm9tJ3x8az09PSd0bycpe2NvbnN0IG89az09PSdmcm9tJz97ZnJvbTp2',
'LHRvOmYudG98fHBmUmFuZ2UoKS50b306e2Zyb206Zi5mcm9tfHxwZlJhbmdlKCkuZnJvbSx0bzp2fTtpZighby5mcm9tfHwhby50bylyZXR1cm47aWYoby5m',
'cm9tPm8udG8pe3RvYXN0KCfYqtin2LHZitiuINin2YTYqNiv2KfZitipINio2LnYryDYqtin2LHZitiuINin2YTZhtmH2KfZitipJyk7cmV0dXJufWYuZnJv',
'bT1vLmZyb207Zi50bz1vLnRvfQogIGVsc2UgaWYoaz09PSdncmFuJylmLmdyYW49djsKICBlbHNlIGlmKGs9PT0nd2gnKWZpbHRlcj12OwogIHVpLnBhZ2U9',
'MDtyZW5kZXIoKX0KZnVuY3Rpb24gcGZRdWljayhrKXtjb25zdCB0PXRvZGF5KCksZj11aS5wZjtmLmZyb209Zi50bz0nJztmLnk9dC5zbGljZSgwLDQpO2Yu',
'bT1rPT09J21vbnRoJz9TdHJpbmcoK3Quc2xpY2UoNSw3KSk6Jyc7aWYoaz09PSd0b2RheScpe2YuZnJvbT1mLnRvPXR9dWkucGFnZT0wO3JlbmRlcigpfQov',
'KiAtLS0tIHJlY29uY2lsaWF0aW9uIC0tLS0gKi8KZnVuY3Rpb24gY2hlY2tzKGZyb20sdG8sd2hmKXsKICBjb25zdCBFPWFsbEV2ZW50cygpLG91dD1bXSxD',
'PWNhbGMoZnJvbSx0byx3aGYsRSksQUxMPWNhbGMoJzAwMDAtMDEtMDEnLCc5OTk5LTEyLTMxJyx3aGYsRSk7CiAgY29uc3Qgb2s9KHQsZCk9Pm91dC5wdXNo',
'KHtzOidvaycsdCxkfSksYmFkPSh0LGQpPT5vdXQucHVzaCh7czonYmFkJyx0LGR9KSx3YXJuPSh0LGQpPT5vdXQucHVzaCh7czond2FybicsdCxkfSk7CiAg',
'Y29uc3Qgc3ROb3c9T2JqZWN0LmVudHJpZXMoU1QpLmZpbHRlcigoW2tdKT0+IXdoZnx8ay5lbmRzV2l0aCgnfCcrd2hmKSkucmVkdWNlKChzLFssdl0pPT5z',
'K3YuYXYsMCk7CiAgY29uc3QgbWlzbT1BTEwucm93cy5maWx0ZXIocj0+TWF0aC5hYnMoci5jbG9zZS1TVFtyLmtdLmF2KT4xZS02KTsKICAobWlzbS5sZW5n',
'dGh8fE1hdGguYWJzKEFMTC5ULmNsb3NlLXN0Tm93KT4xZS02P2JhZDpvaykoJ9in2YTYsdi12YrYryDYp9mE2K3Yp9mE2Yog2KfZhNmF2K3Ys9mI2Kgg2YXZ',
'hiDYp9mE2K3YsdmD2KfYqiA9INix2LXZitivINin2YTZhti42KfZhSAo2K3Yp9mE2Kkg2KfZhNmF2K7YstmI2YYg2YjYp9mE2KPYtdmG2KfZgSknLCfYpdis',
'2YXYp9mE2YogJytmbXQoQUxMLlQuY2xvc2UpKycg2YXZgtin2KjZhCAnK2ZtdChzdE5vdykrKG1pc20ubGVuZ3RoPycgwrcgJyttaXNtLmxlbmd0aCsnINi1',
'2YbZgSDZhdiu2KrZhNmBJzonJykpOwogIGNvbnN0IGlkbj1DLnJvd3MuZmlsdGVyKHI9PnIuYmFkKS5sZW5ndGg7KGlkbj9iYWQ6b2spKCfZhNmD2YQg2LXZ',
'htmBOiDYo9mI2YQg2KfZhNmB2KrYsdipICsg2KfZhNmI2KfYsdivIOKIkiDYp9mE2LXYp9iv2LEgPSDYotiu2LEg2KfZhNmB2KrYsdipJyxpZG4/aWRuKycg',
'2LXZhtmBINmE2Kcg2YrYqti32KfYqNmCJzon2YPZhCDYp9mE2KPYtdmG2KfZgSAoJytDLnJvd3MubGVuZ3RoKycpINmF2KrYt9in2KjZgtipJyk7CiAgY29u',
'c3QgaXNzPW1vdmVzKCkuZmlsdGVyKG09Pm0udHlwZT09PSdJc3N1ZScmJighd2hmfHxtLndoPT09d2hmKSYmU1RbbS5pdGVtKyd8JyttLndoXSkuZmlsdGVy',
'KG09Pntjb25zdCBkPWVmZkRhdGUobS5kYXRlKTtyZXR1cm4gZCYmZD49ZnJvbSYmZDw9dG8mJighbS5wYXN0JiYhbS5oaXN0fHxkPD1PUEVOX0RBVEUpfSku',
'cmVkdWNlKChzLG0pPT5zK251bShtLnF0eSksMCk7CiAgKE1hdGguYWJzKGlzcy1DLlQuaXNzKT4xZS02P2JhZDpvaykoJ9il2KzZhdin2YTZiiDYp9mE2LXY',
'sdmBINmB2Yog2YfYsNmHINin2YTZgdiq2LHYqSA9INil2KzZhdin2YTZiiDYp9mE2LXYsdmBINmB2Yog2LPYrNmEINin2YTYrdix2YPYp9iqJyxmbXQoQy5U',
'LmlzcykrJyDZhdmC2KfYqNmEICcrZm10KGlzcykpOwogIGNvbnN0IFM9c2VyaWVzKGZyb20sdG8sd2hmLGVmZkdyYW4oe2Zyb20sdG99KSxFKTsoTWF0aC5h',
'YnMoUy5jbG9zZS1TLmRpcmVjdCk+MWUtNnx8TWF0aC5hYnMoUy5jbG9zZS1DLlQuY2xvc2UpPjFlLTY/YmFkOm9rKSgn2KzYr9mI2YQg2KfZhNmB2KrYsdin',
'2KogKNmK2YjZhS/YtNmH2LEv2LPZhtipKSDZiti32YTYuSDZhtmB2LMg2KfZhNix2LXZitivINin2YTYrtiq2KfZhdmKINmE2YTYo9i12YbYp9mBJyxmbXQo',
'Uy5jbG9zZSkrJyAvICcrZm10KFMuZGlyZWN0KSsnIC8gJytmbXQoQy5ULmNsb3NlKSk7CiAgY29uc3QgT0Q9Y2FsYyhPUEVOX0RBVEUsT1BFTl9EQVRFLHdo',
'ZixFKSxjbnQ9T2JqZWN0LmVudHJpZXMoU1QpLmZpbHRlcigoW2tdKT0+IXdoZnx8ay5lbmRzV2l0aCgnfCcrd2hmKSkucmVkdWNlKChzLFtrXSk9PnMrb3Bl',
'bk9mKC4uLmsuc3BsaXQoJ3wnKSksMCk7CiAgKE1hdGguYWJzKE9ELlQuY2xvc2UtY250KT4xZS02P3dhcm46b2spKCfYsdi12YrYryAnK09QRU5fREFURSsn',
'INin2YTZhdit2LPZiNioID0g2KfZhNis2LHYryDYp9mE2KfZgdiq2KrYp9it2Yog2YHZiiDYp9mE2LTZitiqJyxNYXRoLmFicyhPRC5ULmNsb3NlLWNudCk+',
'MWUtNj8n2YXYrtiq2YTZgTogJytmbXQoT0QuVC5jbG9zZSkrJyDZhdmC2KfYqNmEICcrZm10KGNudCkrJyAo2YHZitmHINit2LHZg9in2Kog2YXYs9is2YTY',
'qSDYqNiq2KfYsdmK2K4g2YLYqNmEINin2YTYrNix2K8pJzpmbXQoY250KSk7CiAgY29uc3QgdW5kMD1FLmZpbHRlcihlPT5lLnVuZGF0ZWQpLmxlbmd0aDtp',
'Zih1bmQwKWJhZCgn2K3YsdmD2KfYqiDYrdin2YTZitipINio2K/ZiNmGINiq2KfYsdmK2K4g2LXYp9mE2K0gKNmF2K3Ys9mI2KjYqSDZgdmKINij2YjZhCDZ',
'itmI2YUg2KjYudivINin2YTYrNix2K8pJyx1bmQwKycg2K3YsdmD2KnYjCDYp9mD2KrYqNmKINmE2YfYpyDYqtin2LHZitiuINmB2Yog2KfZhNi02YrYqicp',
'OwogIGNvbnN0IGVhcmx5PVRYLmZpbHRlcih0PT5lZmZEYXRlKHQuZGF0ZSkmJmVmZkRhdGUodC5kYXRlKTw9T1BFTl9EQVRFKS5sZW5ndGg7aWYoZWFybHkp',
'd2Fybign2K3YsdmD2KfYqiDZhdiz2KzZhNipINio2KrYp9ix2YrYriDZitiz2KfZiNmKINij2Ygg2YLYqNmEINiq2KfYsdmK2K4g2KfZhNis2LHYrycsZWFy',
'bHkrJyDYrdix2YPYqSDZhdit2LPZiNio2Kkg2YHZiNmCINin2YTYrNix2K/YjCDYsdin2KzYudmK2YfYpycpOwogIGNvbnN0IHVuZD1bLi4uaGlzdCwuLi5Q',
'QVNUXS5maWx0ZXIobT0+IWVmZkRhdGUobS5kYXRlKSkubGVuZ3RoO2lmKHVuZCl3YXJuKCfYrdix2YPYp9iqINij2LHYtNmK2YEg2KjYr9mI2YYg2KPZiiDY',
'qtin2LHZitiuICjZhdi0INiv2KfYrtmE2Kkg2YHZiiDYo9mKINmB2KrYsdipKScsdW5kKycg2K3YsdmD2KknKTsKICBjb25zdCBtbz1bLi4uaGlzdCwuLi5Q',
'QVNUXS5maWx0ZXIobT0+L15cZHs0fS1cZHsyfSQvLnRlc3QoU3RyaW5nKG0uZGF0ZSkpKS5sZW5ndGg7aWYobW8pd2Fybign2K3YsdmD2KfYqiDYo9ix2LTZ',
'itmBINmF2LnYsdmI2YEg2LTZh9ix2YfYpyDYqNizICjZhdit2LPZiNio2Kkg2YHZiiDYo9mI2YQg2KfZhNi02YfYsSknLG1vKycg2K3YsdmD2KknKTsKICBj',
'b25zdCBmeD1oaXN0LmZpbHRlcihtPT5tLmZpeCk7aWYoZngubGVuZ3RoKXdhcm4oJ9iq2YjYp9ix2YrYriDYp9iq2LXZhNit2KogKNmK2YjZhSDZiNi02YfY',
'sSDZhdmC2YTZiNio2YrZhiDYqNi52K8g2KrYp9ix2YrYriDYp9mE2KzYsdivKScsZngubGVuZ3RoKycg2K3YsdmD2KkgKNmF2KvYp9mEOiAnK2Z4WzBdLmZp',
'eCsnIOKGkCAnK2Z4WzBdLmRhdGUrJyknKTsKICBjb25zdCBsYXRlPVsuLi5oaXN0LC4uLlBBU1RdLmZpbHRlcihtPT5lZmZEYXRlKG0uZGF0ZSk+T1BFTl9E',
'QVRFKS5sZW5ndGg7aWYobGF0ZSl3YXJuKCfYrdix2YPYp9iqINij2LHYtNmK2YEg2KjYqtin2LHZitiuINio2LnYryDYp9mE2KzYsdivINin2YTYp9mB2KrY',
'qtin2K3ZiiAo2YXYtCDZhdit2LPZiNio2KkpJyxsYXRlKycg2K3YsdmD2KknKTsKICBpZihza2lwcGVkRXYubGVuZ3RoKXtjb25zdCBlZmY9c2tpcHBlZEV2',
'LmZpbHRlcihtPT5TSUdOKG0udHlwZSkpLmxlbmd0aCxleD1za2lwcGVkRXZbMF07KGVmZj9iYWQ6d2FybikoJ9it2LHZg9in2Kog2LXZhtmB2YfYpyDYo9mI',
'INmF2K7YstmG2YfYpyDYutmK2LEg2YXYudix2YjZgSAo2YXYtCDZhdit2LPZiNio2Kkg2YHZiiDYp9mE2KPYsdi12K/YqSknLHNraXBwZWRFdi5sZW5ndGgr',
'JyDYrdix2YPYqScrKGVmZj8nINmF2YbZh9inICcrZWZmKycg2KjYqtij2KvYsSDYudmE2Ykg2KfZhNix2LXZitivJzonICjZhtmI2LnZh9inINmF2KjZitij',
'2KvYsdi0INi52YTZiSDYp9mE2YXYqtin2K0pJykrJyDCtyDZhdir2KfZhDogJyt0bmFtZShleC50eXBlKSsnINi12YbZgSAnK2V4Lml0ZW0rJyDYqNiq2KfY',
'sdmK2K4gJytleC5kYXRlKycg2KXYsNmGICcrKGV4LnJlZnx8J+KAlCcpKycgwrcg2YTYp9iy2YUg2YrYqtit2K/YryDYp9mE2YXYrtiy2YYg2KPZiCDYp9mE',
'2LXZhtmBINmF2YYg2KfZhNi02YrYqicpfWVsc2Ugb2soJ9mD2YQg2KfZhNit2LHZg9in2Kog2YXYsdio2YjYt9ipINio2LXZhtmBINmI2YXYrtiy2YYg2YXY',
'udix2YjZgdmK2YYnLCcnKTsKICBjb25zdCBmaXJzdD1hbGxFdmVudHMoKS5maWx0ZXIoZT0+ZS5zcmMhPT0ndHgnJiZlLmQpLm1hcChlPT5lLmQpLnNvcnQo',
'KVswXTsKICBpZihmaXJzdCl7Y29uc3Qgej1jYWxjKGZpcnN0LGZpcnN0LCcnLEUpLG5lZz16LnJvd3MuZmlsdGVyKHI9PnIub3BlbjwwKS5sZW5ndGg7aWYo',
'bmVnKXdhcm4oJ9ij2LHYtdiv2Kkg2KrZgtiv2YrYsdmK2Kkg2YLYqNmEINin2YTYrNix2K86INij2LXZhtin2YEg2LHYtdmK2K/Zh9inINin2YTZhdi02KrZ',
'giDZgdmKINij2YjZhCDYp9mE2LPYrNmEINiz2KfZhNioJyxuZWcrJyDYtdmG2YEv2YXYrtiy2YbYjCDZiti52YbZiiDZgdmK2Ycg2KfYs9iq2YTYp9mF2KfY',
'qiDZhdi0INmF2LPYrNmE2Kkg2YHZiiDYp9mE2LPYrNmELiDYp9mE2KPYsdi12K/YqSDZgtio2YQgJytPUEVOX0RBVEUrJyDYqtmC2K/Zitix2YrYqS4nKTtl',
'bHNlIG9rKCfYp9mE2KPYsdi12K/YqSDYp9mE2YXYtNiq2YLYqSDZgtio2YQg2KfZhNis2LHYryDZg9mE2YfYpyDZhdmI2KzYqNipJywnJyl9CiAgY29uc3Qg',
'cGVuZD1UWC5maWx0ZXIodD0+Y2hlY2sodCkpLmxlbmd0aDtpZihwZW5kKXdhcm4oJ9it2LHZg9in2Kog2KrYrdiq2KfYrCDZhdix2KfYrNi52Kkg2KPZiCDY',
'qtmI2YLZiti5JyxwZW5kKycg2K3YsdmD2KknKTsKICByZXR1cm4gb3V0fQovKiAtLS0tIGJhbGFuY2VzIHBhZ2UgLS0tLSAqLwpjb25zdCBCQUxfSD1bJ9in',
'2YTZg9mI2K8nLCfYp9mE2YjYtdmBJywn2KPZiNmEINin2YTZgdiq2LHYqScsJ9in2LPYqtmE2KfZhScsJ9mF2LHYqtis2Lkg2LPZhNmK2YUnLCfYqtit2YjZ',
'itmEINmI2KfYsdivJywn2LXYsdmBJywn2KrYrdmI2YrZhCDYtdin2K/YsScsJ9iq2LPZiNmK2KkgKOKIkiknLCfYotiu2LEg2KfZhNmB2KrYsdipJywn2KrY',
'p9mE2YEg2LHYp9is2LknXTsKZnVuY3Rpb24gYmFsUm93cyhDKXtjb25zdCBtPW5ldyBNYXAoKTtmb3IoY29uc3QgciBvZiBDLnJvd3Mpe2NvbnN0IGs9Zmls',
'dGVyP3IuazpyLmlkO2xldCB4PW0uZ2V0KGspO2lmKCF4KXt4PXtpZDpyLmlkLG9wZW46MCxyZWM6MCxyZXQ6MCx4aW46MCxpc3M6MCx4b3V0OjAsYWRqOjAs',
'Y2xvc2U6MCxkbWc6MH07bS5zZXQoayx4KX1mb3IoY29uc3QgZiBvZiBbJ29wZW4nLCdyZWMnLCdyZXQnLCd4aW4nLCdpc3MnLCd4b3V0JywnYWRqJywnY2xv',
'c2UnLCdkbWcnXSl4W2ZdKz1yW2ZdfQogIGxldCBMPVsuLi5tLnZhbHVlcygpXS5maWx0ZXIoeD0+bWF0Y2goQllbeC5pZF0sdWkuYnF8fCcnKSk7aWYoIXVp',
'LnBmLmFsbClMPUwuZmlsdGVyKHg9Pngub3Blbnx8eC5jbG9zZXx8eC5yZWN8fHgucmV0fHx4Lnhpbnx8eC5pc3N8fHgueG91dHx8eC5hZGp8fHguZG1nKTty',
'ZXR1cm4gTC5zb3J0KChhLGIpPT4oQllbYS5pZF0uY29kZSkubG9jYWxlQ29tcGFyZShCWVtiLmlkXS5jb2RlKSl9CmZ1bmN0aW9uIGJhbFRhYmxlKCl7Y29u',
'c3Qgcj1wZlJhbmdlKCksQz1jYWxjKHIuZnJvbSxyLnRvLGZpbHRlciksTD1iYWxSb3dzKEMpLHBnPXBhZ2VyKEwubGVuZ3RoLDQwKSxUPUMuVDsKICBjb25z',
'dCB0b3Q9YDx0ciBzdHlsZT0iZm9udC13ZWlnaHQ6NzAwO2JhY2tncm91bmQ6dmFyKC0tc29mdCkiPjx0ZCBjb2xzcGFuPSIyIj7Yp9mE2KXYrNmF2KfZhNmK',
'ICgke0Mucm93cy5sZW5ndGg/J9mD2YQg2KfZhNij2LXZhtin2YEnOicnfSk8L3RkPjx0ZD4ke2ZtdChULm9wZW4pfTwvdGQ+PHRkPiR7Zm10KFQucmVjKX08',
'L3RkPjx0ZD4ke2ZtdChULnJldCl9PC90ZD48dGQ+JHtmbXQoVC54aW4pfTwvdGQ+PHRkPiR7Zm10KFQuaXNzKX08L3RkPjx0ZD4ke2ZtdChULnhvdXQpfTwv',
'dGQ+PHRkPiR7Zm10KFQuYWRqKX08L3RkPjx0ZD4ke2ZtdChULmNsb3NlKX08L3RkPjx0ZD4ke2ZtdChULmRtZyl9PC90ZD48L3RyPmA7CiAgcmV0dXJuIHRh',
'YmxlKEJBTF9ILHRvdCtMLnNsaWNlKHVpLnBhZ2UqNDAsdWkucGFnZSo0MCs0MCkubWFwKHg9PmA8dHI+PHRkPiR7aXRlbUxpbmsoeC5pZCl9PC90ZD48dGQg',
'Y2xhc3M9IndyYXAiPjxiZGk+JHtlc2MoQllbeC5pZF0ubmFtZSl9PC9iZGk+PC90ZD48dGQ+JHtmbXQoeC5vcGVuKX08L3RkPjx0ZD4ke2ZtdCh4LnJlYyl9',
'PC90ZD48dGQ+JHtmbXQoeC5yZXQpfTwvdGQ+PHRkPiR7Zm10KHgueGluKX08L3RkPjx0ZD4ke2ZtdCh4Lmlzcyl9PC90ZD48dGQ+JHtmbXQoeC54b3V0KX08',
'L3RkPjx0ZD4ke2ZtdCh4LmFkail9PC90ZD48dGQ+PGI+JHtmbXQoeC5jbG9zZSl9PC9iPjwvdGQ+PHRkPiR7Zm10KHguZG1nKX08L3RkPjwvdHI+YCkuam9p',
'bignJyksJ9mE2Kcg2KrZiNis2K8g2KPYtdmG2KfZgSDYqNit2LHZg9ipINij2Ygg2LHYtdmK2K8g2YHZiiDZh9iw2Ycg2KfZhNmB2KrYsdipJykrcGd9ClZJ',
'RVdTLmJhbD0oKT0+e2NvbnN0IHI9cGZSYW5nZSgpLGc9ZWZmR3JhbihyKSxTPXNlcmllcyhyLmZyb20sci50byxmaWx0ZXIsZyksQz1jYWxjKHIuZnJvbSxy',
'LnRvLGZpbHRlciksY2s9Y2hlY2tzKHIuZnJvbSxyLnRvLGZpbHRlciksbmI9Y2suZmlsdGVyKHg9Pngucz09PSdiYWQnKS5sZW5ndGgsbnc9Y2suZmlsdGVy',
'KHg9Pngucz09PSd3YXJuJykubGVuZ3RoOwogIGNvbnN0IGVzdD1yLmZyb208PU9QRU5fREFURTsKICByZXR1cm4gcGZCYXIodHJ1ZSkrYDxkaXYgY2xhc3M9',
'ImdyaWQgZzQiPiR7W1sn2LHYtdmK2K8g2KPZiNmEINin2YTZgdiq2LHYqScsQy5ULm9wZW5dLFsn2KXYrNmF2KfZhNmKINin2YTZiNin2LHYrycsQy5ULmlu',
'XSxbJ9il2KzZhdin2YTZiiDYp9mE2LXYp9iv2LEnLEMuVC5vdXRdLFsn2LHYtdmK2K8g2KLYrtixINin2YTZgdiq2LHYqScsQy5ULmNsb3NlXV0ubWFwKChb',
'bCx2XSk9PmA8ZGl2IGNsYXNzPSJjYXJkIGtwaSI+PHNwYW4+JHtsfTwvc3Bhbj48Yj4ke2ZtdCh2KX08L2I+PC9kaXY+YCkuam9pbignJyl9PC9kaXY+CiAg',
'JHtlc3Q/YDxkaXYgY2xhc3M9ImNhcmQiIHN0eWxlPSJib3JkZXItY29sb3I6dmFyKC0tdzIpIj48Yj7YqtmG2KjZitmHOjwvYj4g2KfZhNmB2KrYsdipINmB',
'2YrZh9inINij2YrYp9mFINmC2KjZhCDYp9mE2KzYsdivINin2YTYp9mB2KrYqtin2K3ZiiAoJHtlc2MoT1BFTl9EQVRFKX0pLiDYp9mE2KPYsdi12K/YqSDZ',
'gtio2YQg2KfZhNiq2KfYsdmK2K4g2K/ZhyA8Yj7YqtmC2K/Zitix2YrYqTwvYj46INio2KrYqtit2LPYqCDYqNin2YTYsdis2YjYuSDZhdmGINin2YTYrNix',
'2K8g2YjYudmD2LMg2K3YsdmD2KfYqiDYp9mE2LPYrNmE2Iwg2YjZhdmB2YrYtCDYrNix2K8g2YHYudmE2Yog2YTZh9inLjwvZGl2PmA6Jyd9CiAgPGRpdiBj',
'bGFzcz0iY2FyZCI+PGRpdiBjbGFzcz0icm93IiBzdHlsZT0ianVzdGlmeS1jb250ZW50OnNwYWNlLWJldHdlZW4iPjxoMj7Yp9mE2KPYsdi12K/YqSDYrdiz',
'2KggJHtnPT09J2RheSc/J9in2YTZitmI2YUnOmc9PT0nbW9udGgnPyfYp9mE2LTZh9ixJzon2KfZhNiz2YbYqSd9PC9oMj48YnV0dG9uIGNsYXNzPSJidG4i',
'IGRhdGEtYWN0PSJjc3ZCYWwiPtiq2LXYr9mK2LEgRXhjZWwvQ1NWPC9idXR0b24+PC9kaXY+JHt0YWJsZShbJ9in2YTZgdiq2LHYqScsJ9ij2YjZhCDYp9mE',
'2YHYqtix2KknLCfZiNin2LHYrycsJ9mF2LHYqtis2Lkg2LPZhNmK2YUnLCfYtdix2YEnLCfYtdin2K/YsSDYotiu2LEnLCfYotiu2LEg2KfZhNmB2KrYsdip',
'Jywn2KrYp9mE2YEg2LHYp9is2LknLCcnXSxTLkIubWFwKGI9PmA8dHI+PHRkIGRpcj0ibHRyIj4ke2VzYyhiLmwpfTwvdGQ+PHRkPiR7Zm10KGIub3Blbil9',
'PC90ZD48dGQ+JHtmbXQoYi5yZWMrYi54aW4pfTwvdGQ+PHRkPiR7Zm10KGIucmV0KX08L3RkPjx0ZD4ke2ZtdChiLmlzcyl9PC90ZD48dGQ+JHtmbXQoYi54',
'b3V0K2IuYWRqKX08L3RkPjx0ZD48Yj4ke2ZtdChiLmNsb3NlKX08L2I+PC90ZD48dGQ+JHtmbXQoYi5kbWcpfTwvdGQ+PHRkPiR7Yi5lc3Q/JzxzcGFuIGNs',
'YXNzPSJwaWxsIHdhcm4iPtiq2YLYr9mK2LHZijwvc3Bhbj4nOic8c3BhbiBjbGFzcz0icGlsbCBvayI+2YHYudmE2Yo8L3NwYW4+J308L3RkPjwvdHI+YCku',
'am9pbignJykrYDx0ciBzdHlsZT0iZm9udC13ZWlnaHQ6NzAwO2JhY2tncm91bmQ6dmFyKC0tc29mdCkiPjx0ZD7Yp9mE2KXYrNmF2KfZhNmKPC90ZD48dGQ+',
'JHtmbXQoUy5vcGVuKX08L3RkPjx0ZD4ke2ZtdChDLlQucmVjK0MuVC54aW4pfTwvdGQ+PHRkPiR7Zm10KEMuVC5yZXQpfTwvdGQ+PHRkPiR7Zm10KEMuVC5p',
'c3MpfTwvdGQ+PHRkPiR7Zm10KEMuVC54b3V0K0MuVC5hZGopfTwvdGQ+PHRkPiR7Zm10KFMuY2xvc2UpfTwvdGQ+PHRkPiR7Zm10KEMuVC5kbWcpfTwvdGQ+',
'PHRkPjwvdGQ+PC90cj5gKX08cCBjbGFzcz0ibXV0Ij7Cq9mI2KfYsdivwrsgPSDYp9iz2KrZhNin2YUgKyDYqtit2YjZitmEINmI2KfYsdivICsg2K7YsdmI',
'2Kwg2YXZhiDYp9mE2YHYrdi1L9i52YjYr9ipINmF2YYg2KfZhNil2LXZhNin2K0gKyDYqtiz2YjZitipINio2KfZhNiy2YrYp9iv2KkuIMKr2LXYp9iv2LEg',
'2KLYrtixwrsgPSDYqtit2YjZitmEINi12KfYr9ixICsg2KrYs9mI2YrYqSDYqNin2YTYudis2LIuPC9wPjwvZGl2PgogIDxkaXYgY2xhc3M9ImNhcmQiPjxo',
'Mj7YqtmB2LXZitmEINin2YTYo9i12YbYp9mBPC9oMj48ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJtYXJnaW4tYm90dG9tOjhweCI+PGxhYmVsPtio2K3Yqzxp',
'bnB1dCBpZD0iYnEiIHZhbHVlPSIke2VzYyh1aS5icXx8JycpfSI+PC9sYWJlbD48bGFiZWwgc3R5bGU9ImZsZXg6MCAwIGF1dG87YWxpZ24tc2VsZjplbmQi',
'PjxpbnB1dCB0eXBlPSJjaGVja2JveCIgZGF0YS1wZj0iYWxsIiAke3VpLnBmLmFsbD8nY2hlY2tlZCc6Jyd9IHN0eWxlPSJ3aWR0aDphdXRvIj4g2KXYuNmH',
'2KfYsSDYp9mE2KPYtdmG2KfZgSDYqNiv2YjZhiDYrdix2YPYqTwvbGFiZWw+PC9kaXY+PGRpdiBpZD0ibGlzdCI+JHtiYWxUYWJsZSgpfTwvZGl2PjwvZGl2',
'PgogIDxkaXYgY2xhc3M9ImNhcmQiPjxoMj7Zgdit2YjYtdin2Kog2KfZhNmF2LfYp9io2YLYqSA8c3BhbiBjbGFzcz0icGlsbCAke25iPydsb3cnOm53Pyd3',
'YXJuJzonb2snfSI+JHtuYj9uYisnINiu2LfYoyc6bnc/bncrJyDZhdmE2KfYrdi42KknOifYs9mE2YrZhSd9PC9zcGFuPjwvaDI+PHVsIGNsYXNzPSJsaXN0',
'Ij4ke2NrLm1hcCh4PT5gPGxpPjxzcGFuPiR7eC5zPT09J29rJz8n4pyFJzp4LnM9PT0nYmFkJz8n4p2MJzon4pqg77iPJ30gJHtlc2MoeC50KX08L3NwYW4+',
'PHNwYW4gY2xhc3M9Im11dCIgc3R5bGU9InRleHQtYWxpZ246ZW5kIj4ke2VzYyh4LmQpfTwvc3Bhbj48L2xpPmApLmpvaW4oJycpfTwvdWw+PC9kaXY+YH07',
'CmZ1bmN0aW9uIGNzdkJhbCgpe2NvbnN0IHI9cGZSYW5nZSgpLEM9Y2FsYyhyLmZyb20sci50byxmaWx0ZXIpLFM9c2VyaWVzKHIuZnJvbSxyLnRvLGZpbHRl',
'cixlZmZHcmFuKHIpKTsKICBjc3YoJ2JhbGFuY2VzLScrci5mcm9tKydfJytyLnRvKycuY3N2JyxbWydQZXJpb2QnLCdPcGVuaW5nJywnUmVjZWlwdCcsJ1Jl',
'dHVybmVkIE9LJywnVHJhbnNmZXIgaW4nLCdJc3N1ZScsJ1RyYW5zZmVyIG91dCcsJ0FkanVzdCAoLSknLCdDbG9zaW5nJywnRGFtYWdlZCByZXR1cm5lZCcs',
'J0Jhc2lzJ10sLi4uUy5CLm1hcChiPT5bYi5sLGIub3BlbixiLnJlYyxiLnJldCxiLnhpbixiLmlzcyxiLnhvdXQsYi5hZGosYi5jbG9zZSxiLmRtZyxiLmVz',
'dD8nZXN0aW1hdGVkJzonYWN0dWFsJ10pLFtdLFsnSXRlbSBJRCcsJ0l0ZW0gQ29kZScsJ0Rlc2NyaXB0aW9uJywnT3BlbmluZycsJ1JlY2VpcHQnLCdSZXR1',
'cm5lZCBPSycsJ1RyYW5zZmVyIGluJywnSXNzdWUnLCdUcmFuc2ZlciBvdXQnLCdBZGp1c3QgKC0pJywnQ2xvc2luZycsJ0RhbWFnZWQgcmV0dXJuZWQnXSwu',
'Li5iYWxSb3dzKEMpLm1hcCh4PT5beC5pZCxCWVt4LmlkXS5jb2RlLEJZW3guaWRdLm5hbWUseC5vcGVuLHgucmVjLHgucmV0LHgueGluLHguaXNzLHgueG91',
'dCx4LmFkaix4LmNsb3NlLHguZG1nXSksWydUT1RBTCcsJycsJycsQy5ULm9wZW4sQy5ULnJlYyxDLlQucmV0LEMuVC54aW4sQy5ULmlzcyxDLlQueG91dCxD',
'LlQuYWRqLEMuVC5jbG9zZSxDLlQuZG1nXV0pfQp3aW5kb3cuX19iYj17Y2FsYyxzZXJpZXMsY2hlY2tzLGFsbEV2ZW50cyxwZlJhbmdlLGVmZkRhdGUsZ2V0',
'IE9QRU5fREFURSgpe3JldHVybiBPUEVOX0RBVEV9fTsKCi8qIC0tLS0tLS0tLS0gZml4IGEgZmxhZ2dlZCBtb3ZlbWVudCBzdHJhaWdodCBmcm9tIHRoZSBh',
'bGVydCAtLS0tLS0tLS0tICovCmNvbnN0IEZJWEY9eyfYp9mE2YXYrtiy2YYg2YbYp9mC2LUnOid3aCcsJ9ix2YLZhSDYp9mE2KXYsNmGINmG2KfZgti1Jzon',
'cmVmJywn2KfZhNmF2LPYqtmE2YUg2YbYp9mC2LUnOidyZWN2Jywn2KfZhNmF2Y/Ys9mE2ZDZkdmFINmG2KfZgti1JzonaGFuZCcsJ9io2KfZhtiq2LjYp9ix',
'INin2YTYqtmI2YLZiti5Jzond3NpZyd9OwpmdW5jdGlvbiBmaXhUeChpZCl7CiAgY29uc3QgdD1UWC5maW5kKHg9PnguaWQ9PT1pZCk7aWYoIXQpcmV0dXJu',
'IHRvYXN0KCfYp9mE2K3YsdmD2Kkg2K/ZiiDZhdi0INmF2YjYrNmI2K/YqScpOwogIGNvbnN0IGM9Y2hlY2sodCksZj1GSVhGW2NdfHwnJyxoZWFkPWA8aDI+',
'JHt0bmFtZSh0LnR5cGUpfSDCtyA8YmRpPiR7ZXNjKEJZW3QuaXRlbV0/Lm5hbWV8fHQuaXRlbSl9PC9iZGk+PC9oMj48cCBjbGFzcz0ibXV0Ij4ke2VzYyh0',
'LmRhdGUpfSDCtyDYp9mE2YPZhdmK2KkgJHtmbXQodC5xdHkpfSR7dC53aD8nIMK3ICcrZXNjKHQud2gpOicnfSDCtyDYpdiw2YYgJHtlc2ModC5yZWZ8fCfi',
'gJQnKX08L3A+YDsKICBjb25zdCBjbG9zZT0nPGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtYWN0PSJjbG9zZSI+2KXYutmE2KfZgjwv',
'YnV0dG9uPic7CiAgaWYoIWMpeyQoJyNkbGcnKS5pbm5lckhUTUw9aGVhZCsnPHA+2KfZhNit2LHZg9ipINiv2Yog2LPZhNmK2YXYqSDZiNmF2YHZiti0INi5',
'2YTZitmH2Kcg2YXZhNin2K3YuNin2KouPC9wPjxkaXYgY2xhc3M9InJvdyI+JytjbG9zZSsnPC9kaXY+JztpZighJCgnI2RsZycpLm9wZW4pJCgnI2RsZycp',
'LnNob3dNb2RhbCgpO3JldHVybn0KICBpZihjPT09J9ix2YLZhSDYtdmG2YEg2LrZitixINmF2LnYsdmI2YEnfHxjPT09J9iq2K3ZiNmK2YQg2LrZitixINmF',
'2KrZiNin2LLZhid8fCghR1MmJnQuc2hlZXQpKXsKICAgIGNvbnN0IHdoeT1jPT09J9iq2K3ZiNmK2YQg2LrZitixINmF2KrZiNin2LLZhic/J9in2YTYqtit',
'2YjZitmEINiv2Ycg2YPZhdmK2ZHYqtinINin2YTYtdin2K/YsSDZiNin2YTZiNin2LHYryDZgdmK2Ycg2YXYtCDZhdiq2LPYp9mI2YrYqtmK2YYuINi02YjZ',
'gdmKINin2YTYrdix2YPYqtmK2YYg2YHZiiDYp9mE2LPYrNmE2Iwg2YjYo9mE2LrZiiDYp9mE2LrZhNi3INmI2LPYrNmR2YTZitmHINmF2YYg2KzYr9mK2K8u',
'JzpjPT09J9ix2YLZhSDYtdmG2YEg2LrZitixINmF2LnYsdmI2YEnPyfYsdmC2YUg2KfZhNi12YbZgSDZhdi0INmF2YjYrNmI2K8g2YHZiiDZgtin2KbZhdip',
'INin2YTYo9i12YbYp9mBLiDYo9mE2LrZiiDYp9mE2K3YsdmD2Kkg2YjYs9is2ZHZhNmK2YfYpyDYqNin2YTYtdmG2YEg2KfZhNi12K0uJzon2KfZhNit2LHZ',
'g9ipINiv2Yog2KzYp9mK2Kkg2YXZhiDYp9mE2LTZitiqINin2YTYo9i12YTZiiDZiNmF2KrYqti52K/ZhNi0INmF2YYg2YfZhtinLiDYudiv2ZHZhNmK2YfY',
'pyDZhdmGINiq2KfYqCBBcHBfVHJhbnNhY3Rpb25zINmB2Yog2KfZhNi02YrYqi4nOwogICAgJCgnI2RsZycpLmlubmVySFRNTD1oZWFkK2A8cD48c3BhbiBj',
'bGFzcz0icGlsbCB3YXJuIj4ke2VzYyhjKX08L3NwYW4+PC9wPjxwPiR7d2h5fTwvcD48ZGl2IGNsYXNzPSJyb3ciPjxidXR0b24gdHlwZT0iYnV0dG9uIiBj',
'bGFzcz0iYnRuIHByaSIgZGF0YS1hY3Q9InRvbG9nIiBkYXRhLXE9IiR7ZXNjKHQueHJlZnx8dC5yZWZ8fHQuaXRlbSl9Ij7Yp9mB2KrYrdmKINin2YTYs9is',
'2YQg2LnZhNmJINin2YTYrdix2YPYqSDYr9mKPC9idXR0b24+JHtjbG9zZX08L2Rpdj5gO2lmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFs',
'KCk7cmV0dXJufQogIGNvbnN0IGxlZ3M9dC54cmVmP1RYLmZpbHRlcih4PT54LnhyZWY9PT10LnhyZWYmJnguaXRlbT09PXQuaXRlbSk6W3RdLHBlb3BsZT1b',
'Li4ubmV3IFNldChCQVNFLnBlb3BsZS5tYXAocD0+cFsxXSkuZmlsdGVyKEJvb2xlYW4pKV07CiAgY29uc3QgbmVlZD1rPT5mPT09az8nIHN0eWxlPSJvdXRs',
'aW5lOjNweCBzb2xpZCB2YXIoLS1iYWQpO2JvcmRlci1yYWRpdXM6OHB4Iic6Jyc7CiAgJCgnI2RsZycpLmlubmVySFRNTD1gPGZvcm0gaWQ9ImZpeEZvcm0i',
'IGRhdGEtaWQ9IiR7ZXNjKHQuaWQpfSI+JHtoZWFkfTxwPjxzcGFuIGNsYXNzPSJwaWxsIHdhcm4iPiR7ZXNjKGMpfTwvc3Bhbj4gJHtsZWdzLmxlbmd0aD4x',
'Pyc8c3BhbiBjbGFzcz0ibXV0Ij4o2KfZhNiq2LnYr9mK2YQg2KjZitiq2LfYqNmCINi52YTZiSDYt9ix2YHZiiDYp9mE2KrYrdmI2YrZhCk8L3NwYW4+Jzon',
'J308L3A+PGRpdiBjbGFzcz0iZm9ybSI+CiAgPGxhYmVsPtin2YTYqtin2LHZitiuPGlucHV0IG5hbWU9ImRhdGUiIHR5cGU9ImRhdGUiIHZhbHVlPSIke2Vz',
'YyhTdHJpbmcodC5kYXRlKS5zbGljZSgwLDEwKSl9Ij48L2xhYmVsPgogIDxsYWJlbCR7bmVlZCgnd2gnKX0+2KfZhNmF2K7YstmGPHNlbGVjdCBuYW1lPSJ3',
'aCIgJHtXSC5pbmNsdWRlcyh0LndoKT8nZGlzYWJsZWQnOicnfT48b3B0aW9uIHZhbHVlPSIiPtin2K7Yqtin2LHZijwvb3B0aW9uPiR7V0gubWFwKHc9PmA8',
'b3B0aW9uICR7dC53aD09PXc/J3NlbGVjdGVkJzonJ30+JHt3fTwvb3B0aW9uPmApLmpvaW4oJycpfTwvc2VsZWN0PjwvbGFiZWw+CiAgPGxhYmVsJHtuZWVk',
'KCdyZWYnKX0+2LHZgtmFINin2YTYpdiw2YY8aW5wdXQgbmFtZT0icmVmIiB2YWx1ZT0iJHtlc2ModC5yZWYpfSIgYXV0b2NvbXBsZXRlPSJvZmYiPjwvbGFi',
'ZWw+CiAgPGxhYmVsJHtuZWVkKCdyZWN2Jyl9Ptin2YTZhdiz2KrZhNmFPGlucHV0IG5hbWU9InJlY3YiIGxpc3Q9ImZ4cCIgdmFsdWU9IiR7ZXNjKHQucmVj',
'dil9IiBhdXRvY29tcGxldGU9Im9mZiI+PC9sYWJlbD4KICA8bGFiZWwke25lZWQoJ2hhbmQnKX0+2KfZhNmF2Y/Ys9mE2ZDZkdmFPGlucHV0IG5hbWU9Imhh',
'bmQiIGxpc3Q9ImZ4cCIgdmFsdWU9IiR7ZXNjKHQuaGFuZCl9IiBhdXRvY29tcGxldGU9Im9mZiI+PC9sYWJlbD48ZGF0YWxpc3QgaWQ9ImZ4cCI+JHtwZW9w',
'bGUubWFwKHA9PmA8b3B0aW9uIHZhbHVlPSIke2VzYyhwKX0iPmApLmpvaW4oJycpfTwvZGF0YWxpc3Q+CiAgPGxhYmVsPtin2YTYs9mK2LHZitin2YQ8aW5w',
'dXQgbmFtZT0ic2VyaWFsIiB2YWx1ZT0iJHtlc2ModC5zZXJpYWwpfSI+PC9sYWJlbD48bGFiZWw+2KfZhNmF2YjZgti5PGlucHV0IG5hbWU9ImxvYyIgdmFs',
'dWU9IiR7ZXNjKHQubG9jKX0iPjwvbGFiZWw+PGxhYmVsPtmF2YTYp9it2LjYp9iqPGlucHV0IG5hbWU9Im5vdGVzIiB2YWx1ZT0iJHtlc2ModC5ub3Rlcyl9',
'Ij48L2xhYmVsPjwvZGl2PgogICR7bmVlZFNpZ24odCk/YDxwIGNsYXNzPSJtdXQiPtit2KfZhNipINin2YTYp9i52KrZhdin2K86INin2YTZhdiu2LLZhiAk',
'e1N0cmluZyh0LndzaWcpLnN0YXJ0c1dpdGgoJ1llcycpPyfZhdmI2YLZkdi5Jzon2KjYp9mG2KrYuNin2LEg2KfZhNiq2YjZgtmK2LknfSDCtyDYp9mE2YPZ',
'h9ix2KjYp9ihICR7U3RyaW5nKHQuZXNpZykuc3RhcnRzV2l0aCgnWWVzJyk/J9mF2YjZgtmR2LknOifYqNin2YbYqti42KfYsSDYp9mE2KrZiNmC2YrYuSd9',
'PC9wPmA6Jyd9CiAgPGRpdiBpZD0iZml4RXJyIiBzdHlsZT0iY29sb3I6dmFyKC0tYmFkKTtmb250LXdlaWdodDo3MDA7bWluLWhlaWdodDoxLjRlbSI+PC9k',
'aXY+PGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7YrdmB2Lgg2KfZhNiq2LnYr9mK2YQ8L2J1dHRvbj4ke2Nsb3NlfTwvZGl2Pjwv',
'Zm9ybT5gOwogIGlmKCEkKCcjZGxnJykub3BlbikkKCcjZGxnJykuc2hvd01vZGFsKCk7Y29uc3QgZWw9JCgnI2ZpeEZvcm0nKVtmPT09J3dzaWcnPyd3c2ln',
'JzpmfHwncmVmJ107ZWw/LmZvY3VzPy4oKX0KYXN5bmMgZnVuY3Rpb24gZml4U2F2ZShmb3JtKXsKICBjb25zdCBpZD1mb3JtLmRhdGFzZXQuaWQsdD1UWC5m',
'aW5kKHg9PnguaWQ9PT1pZCksZXJyPSQoJyNmaXhFcnInKTtpZighdClyZXR1cm47CiAgY29uc3QgbGVncz10LnhyZWY/VFguZmlsdGVyKHg9PngueHJlZj09',
'PXQueHJlZiYmeC5pdGVtPT09dC5pdGVtKTpbdF0sdj1rPT5mb3JtW2tdP2Zvcm1ba10udmFsdWUudHJpbSgpOicnOwogIGNvbnN0IHA9e2RhdGU6dignZGF0',
'ZScpfHx0LmRhdGUscmVmOnYoJ3JlZicpLHJlY3Y6digncmVjdicpLGhhbmQ6dignaGFuZCcpLHNlcmlhbDp2KCdzZXJpYWwnKSxsb2M6dignbG9jJyksbm90',
'ZXM6dignbm90ZXMnKX07CiAgaWYoIVdILmluY2x1ZGVzKHQud2gpKXAud2g9dignd2gnKTsKICBpZighV0guaW5jbHVkZXModC53aCkmJiFwLndoKXJldHVy',
'biBlcnIudGV4dENvbnRlbnQ9J9in2K7Yqtin2LHZiiDYp9mE2YXYrtiy2YYnOwogIGNvbnN0IGlkcz1bdC5pZCwuLi5sZWdzLmZpbHRlcih4PT54LmlkIT09',
'dC5pZCkubWFwKHg9PnguaWQpXTtsZXQgb2s9dHJ1ZTsKICBpZihHUylvaz1hd2FpdCBzaGVldE9wKCd1cGRhdGVUeCcsW2lkcyxwXSk7ZWxzZSBmb3IoY29u',
'c3QgeCBvZiBsZWdzKXtjb25zdCBxPXsuLi54LC4uLnB9O2lmKHguaWQhPT10LmlkKXEud2g9eC53aDtvaz1hd2FpdCB3cml0ZSgndHgnLHguaWQscSk7aWYo',
'IW9rKWJyZWFrfQogIGlmKCFvayl7ZXJyLnRleHRDb250ZW50PSfYp9mE2K3Zgdi4INmE2YUg2YrYqtmFLiDYp9iq2KPZg9iv2Yog2YXZhiDYp9mE2KfYqti1',
'2KfZhCc7cmV0dXJufQogICQoJyNkbGcnKS5jbG9zZSgpO3RvYXN0KCfYqtmFINiq2LnYr9mK2YQg2KfZhNit2LHZg9ipJyk7cmVuZGVyKCl9Ci8qIC0tLS0t',
'LS0tLS0gZXZlbnRzIC0tLS0tLS0tLS0gKi8KZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGU9Pntjb25zdCBxPWUudGFyZ2V0LmNsb3Nlc3Q/',
'LignW2RhdGEtcGZxXScpO2lmKHEpcGZRdWljayhxLmRhdGFzZXQucGZxKTtjb25zdCB4PWUudGFyZ2V0LmNsb3Nlc3Q/LignW2RhdGEtZml4XScpO2lmKHgp',
'e2UucHJldmVudERlZmF1bHQoKTtmaXhUeCh4LmRhdGFzZXQuZml4KX19KTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0JyxlPT57aWYoZS50',
'YXJnZXQuaWQ9PT0nZml4Rm9ybScpe2UucHJldmVudERlZmF1bHQoKTtmaXhTYXZlKGUudGFyZ2V0KX19KTsKY29uc3QgTElTVFM9e2JhbDpiYWxUYWJsZSxp',
'dGVtczppdGVtc1RhYmxlLHN0b2NrOnN0b2NrVGFibGUsbG9nOmxvZ1RhYmxlLGxhYmVsczpsYWJlbEdyaWQsdGNhdDp0Y1RhYmxlfTsKY29uc3QgcmVsaXN0',
'PSgpPT57JCgnI2xpc3QnKS5pbm5lckhUTUw9TElTVFNbdmlld10oKTtpZih2aWV3PT09J2xhYmVscycpZHJhd1FSKCl9Owp3aW5kb3cuQkJIPXtzYXZlQnJh',
'bmQ6cD0+d2luZG93LkJCVSYmIUJCVS5jYW4oJ2FkbWluJyk/UHJvbWlzZS5yZXNvbHZlKGZhbHNlKTpzYXZlQnJhbmQoe2NvbXBhbnk6YnJhbmQuY29tcGFu',
'eSx0aXRsZTpicmFuZC50aXRsZSxsb2dvOmJyYW5kLmxvZ28scHJlZnM6cH0pLGdvOms9PmdvKGspLHNhdmVVc2Vyczp1PT5zYXZlQnJhbmQoe2NvbXBhbnk6',
'YnJhbmQuY29tcGFueSx0aXRsZTpicmFuZC50aXRsZSxsb2dvOmJyYW5kLmxvZ28sdXNlcnM6dX0pLHRvYXN0Om09PnRvYXN0KG0pLHBhZ2VzOigpPT5QQUdF',
'U307CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2JicCcsKCk9PntpZih3aW5kb3cuQkJVJiYhQkJVLnBhZ2Uodmlldykpdmlldz0nZGFzaCc7cmVuZGVy',
'KCl9KTtkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdiYnAtbG9naW4nLCgpPT57dmlldz0nZGFzaCc7cmVuZGVyKHRydWUpfSk7ZG9jdW1lbnQuYWRkRXZl',
'bnRMaXN0ZW5lcignYmJwLXNvZnQnLCgpPT5yZW5kZXIoKSk7CmNvbnN0IGFybT0oYix0KT0+e2lmKGIuZGF0YXNldC5hcm1lZClyZXR1cm4gdHJ1ZTtiLmRh',
'dGFzZXQuYXJtZWQ9MTtiLnRleHRDb250ZW50PXQ7cmV0dXJuIGZhbHNlfTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jIGU9PnsK',
'ICBjb25zdCBiPWUudGFyZ2V0LmNsb3Nlc3QoJ2J1dHRvbicpO2lmKCFiKXJldHVybjtjb25zdCBkPWIuZGF0YXNldDsKICBpZihkLm1lKUJCVS5tZSgpO2Vs',
'c2UgaWYoZC5za3kpdG9nZ2xlU2t5KCk7ZWxzZSBpZihkLmxhbmcpe0JCTC50b2dnbGUoKTskKCcjZGxnJykuY2xvc2UoKTtyZW5kZXIoKX0KICBlbHNlIGlm',
'KGQuZ28pZ28oZC5nbyk7CiAgZWxzZSBpZihkLmZpbHRlcil7ZmlsdGVyPWZpbHRlcj09PWQuZmlsdGVyPycnOmQuZmlsdGVyO3JlbmRlcih0cnVlKX0KICBl',
'bHNlIGlmKGQuaXRlbSlzaG93SXRlbShkLml0ZW0pOwogIGVsc2UgaWYoZC5wYWdlKXt1aS5wYWdlKz0rZC5wYWdlO0xJU1RTW3ZpZXddP3JlbGlzdCgpOnJl',
'bmRlcigpfQogIGVsc2UgaWYoZC50dCl7ZGlydHk9ZmFsc2U7dWkudHhUeXBlPWQudHQ7cmVuZGVyKCl9CiAgZWxzZSBpZihkLmFjdD09PSdjbG9zZScpJCgn',
'I2RsZycpLmNsb3NlKCk7CiAgZWxzZSBpZihkLmFjdD09PSduZXdpdGVtJylpdGVtRm9ybSgpOwogIGVsc2UgaWYoZC5hY3Q9PT0nZWRpdGl0ZW0nKWl0ZW1G',
'b3JtKEJZW2QuaWRdKTsKICBlbHNlIGlmKGQuYWN0PT09J3R4Zm9yJyl7dWkudHhJdGVtPWQuaWQ7dWkudHhXaD12aWV3PT09J2NvdW50Jz91aS5jd2g6dWku',
'dHhXaDskKCcjZGxnJykuY2xvc2UoKTtnbygnbW92ZScpfQogIGVsc2UgaWYoZC5hY3Q9PT0nY2FtJylzdGFydENhbSgpOwogIGVsc2UgaWYoZC5hY3Q9PT0n',
'cmVzZXQnKXt1aS5kb25lPXt9O3VpLmN1cj1udWxsO2tlZXAoKTtyZW5kZXIoKX0KICBlbHNlIGlmKGQuYWN0PT09J3NoZWV0JylzaGVldCgpOwogIGVsc2Ug',
'aWYoZC5hY3Q9PT0ncHJpbnQnKWRvUHJpbnQoKTsKICBlbHNlIGlmKGQuYWN0PT09J25ld2N1c3QnKXtjZj17d2hvOicnLGhhbmQ6dWkud2hvfHwnJyxkYXRl',
'OnRvZGF5KCksbm90ZXM6JycsbGluZXM6W3tuYW1lOicnLGNvZGU6Jycsc2VyaWFsOicnLHF0eToxLGNvbmQ6Q09ORFNbMF0scGhvdG86Jyd9XX07ZHJhd0NG',
'KCl9CiAgZWxzZSBpZihkLmFjdD09PSdhZGRsaW5lJyl7Y2YubGluZXMucHVzaCh7bmFtZTonJyxjb2RlOicnLHNlcmlhbDonJyxxdHk6MSxjb25kOkNPTkRT',
'WzBdLHBob3RvOicnfSk7ZHJhd0NGKCl9CiAgZWxzZSBpZihkLnJtbGluZSE9PXVuZGVmaW5lZCl7Y2YubGluZXMuc3BsaWNlKCtkLnJtbGluZSwxKTtkcmF3',
'Q0YoKX0KICBlbHNlIGlmKGQuYWN0PT09J3RjbmV3Jyl0Y0VkaXQobnVsbCk7CiAgZWxzZSBpZihkLmFjdD09PSd0Y2ltcCcpdGNJbXBEbGcoKTsKICBlbHNl',
'IGlmKGQuYWN0PT09J3RjcGFyc2UnKXRjUHJldmlldygpOwogIGVsc2UgaWYoZC5hY3Q9PT0ndGN0bXBsJyljc3YoJ3Rvb2xzLXRlbXBsYXRlLmNzdicsW1sn',
'2KfZhNi12YbZgScsJ9in2YTZhtmI2LkgLyDYp9mE2YXZiNiv2YrZhCcsJ9i52K/YryDYp9mE2YLYt9i5Jywn2KfZhNi52K/YrycsJ9in2YTZhdmI2YLYuScs',
'J9in2YTYrdin2YTYqScsJ9in2YTZhdit2KrZiNmK2KfYqicsJ9mF2YTYp9it2LjYp9iqJ10sWyfZhdmB2KfYqtmK2K0g2KjZhNiv2YonLCfYt9mC2YUgMSAt',
'INmF2YjYr9mK2YQgQScsJzEyJywnMScsJ9iv2YjZhNin2KggMycsJ1VzZWQgJiBXb3JraW5nJywn2YXZhiA2INil2YTZiSAzMiDZhdmE2YUnLCcnXSxbJ9mF',
'2YHYp9iq2YrYrSDYqNmE2K/ZiicsJ9i32YLZhSAyIC0g2YXZiNiv2YrZhCBCJywnOScsJzEnLCfYr9mI2YTYp9ioIDMnLCdVc2VkICYgV29ya2luZycsJycs',
'JyddLFsn2YXZgdmDJywn2LnYp9iv2YogNiDZhdmE2YUnLCcxJywnNScsJ9ix2YEgMicsJ05ldyAvIFVudXNlZCcsJycsJyddXSkKICBlbHNlIGlmKGQuYWN0',
'PT09J3RjZ28nKXtpZighdGNJbXA/Lmxlbmd0aClyZXR1cm47Yi5kaXNhYmxlZD10cnVlO2lmKGF3YWl0IHdyaXRlQnVsaygndGNhdCcsdGNJbXApKXt0Y0lt',
'cD1udWxsOyQoJyNkbGcnKS5jbG9zZSgpO3JlbmRlcigpO3RvYXN0KCfYqtmFINin2LPYqtmK2LHYp9ivINin2YTZgtin2KbZhdipJyl9ZWxzZSBiLmRpc2Fi',
'bGVkPWZhbHNlfQogIGVsc2UgaWYoZC5hY3Q9PT0ndGNjc3YnKWNzdigndG9vbHMtY2F0YWxvZy5jc3YnLFtbJ0NvZGUnLCdJdGVtJywnTW9kZWwnLCdQaWVj',
'ZXMnLCdRdHknLCdMb2NhdGlvbicsJ0NvbmRpdGlvbicsJ0NvbnRlbnRzJywnTm90ZXMnLCdPdXQgd2l0aCddLC4uLnRjVW5pdHMoKS5tYXAodT0+W3Uubm8s',
'dS5pdGVtLHUubW9kZWwsdS5waWVjZXMsdS5xdHksdS5sb2MsdS5jb25kLHUuY29udGVudHMsdS5ub3Rlcyx0Y091dCh1KT8ud2hvfHwnJ10pXSkKICBlbHNl',
'IGlmKGQuYWN0PT09J3RjbHByaW50Jylkb1ByaW50KHRjUmVwb3J0KCdsYWJlbHMnKSk7CiAgZWxzZSBpZihkLmFjdD09PSd0Y2NwcmludCcpZG9QcmludCh0',
'Y1JlcG9ydCgnY291bnQnKSk7CiAgZWxzZSBpZihkLmFjdD09PSd0Y2x3b3JkJylkb1dvcmQodGNSZXBvcnQoJ2xhYmVscycpLCd0b29scy1sYWJlbHMuZG9j',
'eCcpOwogIGVsc2UgaWYoZC5hY3Q9PT0ndGNjd29yZCcpZG9Xb3JkKHRjUmVwb3J0KCdjb3VudCcpLCd0b29scy1jb3VudC1zaGVldC5kb2N4Jyk7CiAgZWxz',
'ZSBpZihkLnRjdmlldyl0Y1ZpZXcoZC50Y3ZpZXcpOwogIGVsc2UgaWYoZC50Y2VkaXQpdGNFZGl0KGQudGNlZGl0KTsKICBlbHNlIGlmKGQudGNkZWwpe2lm',
'KCFhcm0oYiwn2KrYo9mD2YrYryDYp9mE2K3YsNmBJykpcmV0dXJuO2lmKGF3YWl0IHdyaXRlKCd0Y2F0JyxkLnRjZGVsLG51bGwpKXskKCcjZGxnJykuY2xv',
'c2UoKTtyZW5kZXIoKX19CiAgZWxzZSBpZihkLnRjcGFzcyl7Y29uc3QgdT1leHRyYS50Y2F0LmZpbmQoeD0+eC5pZD09PWQudGNwYXNzKTtpZih1KXt1aS50',
'cHJlPXtjb2RlOnUubm8sbmFtZTp1Lml0ZW0rKHUubW9kZWw/JyAtICcrdS5tb2RlbDonJyl9OyQoJyNkbGcnKS5jbG9zZSgpO2dvKCd0b29scycpfX0KICBl',
'bHNlIGlmKGQudGNwbmcpe2NvbnN0IHU9ZXh0cmEudGNhdC5maW5kKHg9PnguaWQ9PT1kLnRjcG5nKTtpZih1KXFyQ2FudmFzKHRjUGF5KHUpLDYwMCkudG9C',
'bG9iKGJsPT5zYXZlKCdRUi0nK3Uubm8rJy5wbmcnLGJsKSl9CiAgZWxzZSBpZihkLnRjcHJuKXtjb25zdCB1PWV4dHJhLnRjYXQuZmluZCh4PT54LmlkPT09',
'ZC50Y3Bybik7aWYodSlkb1ByaW50KHRjUmVwb3J0KCdsYWJlbHMnLFt1XSkpfQogIGVsc2UgaWYoZC5jdmlldyl2aWV3Q3VzdChkLmN2aWV3KTsKICBlbHNl',
'IGlmKGQuY3ByaW50KXtjb25zdCBjPWV4dHJhLmN1c3QuZmluZCh4PT54LmlkPT09ZC5jcHJpbnQpO2lmKGMpZG9QcmludChjdXN0UmVwb3J0KGMpKX0KICBl',
'bHNlIGlmKGQuY3dvcmQpe2NvbnN0IGM9ZXh0cmEuY3VzdC5maW5kKHg9PnguaWQ9PT1kLmN3b3JkKTtpZihjKWRvV29yZChjdXN0UmVwb3J0KGMpLCdjdXN0',
'b2R5LScrYy5ubysnLmRvY3gnKX0KICBlbHNlIGlmKGQuY2NvcHkpY29weVJlcG9ydCgpOwogIGVsc2UgaWYoZC5jYmFjayl7Y29uc3RbaWQsa109ZC5jYmFj',
'ay5zcGxpdCgnfCcpLGM9ZXh0cmEuY3VzdC5maW5kKHg9PnguaWQ9PT1pZCk7aWYoYyl7Yi5kaXNhYmxlZD10cnVlO2NvbnN0IGxpbmVzPWMubGluZXMubWFw',
'KChsLGkpPT5pPT09K2s/ey4uLmwsYmFjazp0b2RheSgpfTpsKTtpZihhd2FpdCB3cml0ZSgnY3VzdCcsaWQsey4uLmMsbGluZXN9KSl7cmVuZGVyKCk7dmll',
'd0N1c3QoaWQpfX19CiAgZWxzZSBpZihkLmNkZWwpe2lmKCFhcm0oYiwn2KrYo9mD2YrYryDYrdiw2YEg2KfZhNiz2YbYrycpKXJldHVybjtjb25zdCBjPWV4',
'dHJhLmN1c3QuZmluZCh4PT54LmlkPT09ZC5jZGVsKTtpZihjJiZhd2FpdCB3cml0ZSgnY3VzdCcsYy5pZCxudWxsKSl7JCgnI2RsZycpLmNsb3NlKCk7cmVu',
'ZGVyKCl9fQogIGVsc2UgaWYoZC5hY3Q9PT0nY29weScpY29weVJlcG9ydCgpOwogIGVsc2UgaWYoZC5kZWx5ZWFyKWRlbFBhc3QoZC5kZWx5ZWFyKTsKICBl',
'bHNlIGlmKGQuYWN0PT09J3dvcmQnKWRvV29yZCgpOwogIGVsc2UgaWYoZC5hY3Q9PT0neGxzJylkb0NzdigpOwogIGVsc2UgaWYoZC5hY3Q9PT0nbm9sb2dv',
'Jyl7Yi5kaXNhYmxlZD10cnVlO2F3YWl0IHNhdmVCcmFuZCh7Li4uYnJhbmQsbG9nbzonJ30pO3JlbmRlcigpfQogIGVsc2UgaWYoZC5hY3Q9PT0nY3N2U3Rv',
'Y2snKWNzdignc3RvY2suY3N2JyxbWydJRCcsJ0l0ZW0gQ29kZScsJ0Rlc2NyaXB0aW9uJywnVW5pdCcsJ0FCRVNPJywnQUVTTycsJ1RvdGFsJywnU3RhdHVz',
'J10sLi4uSVRFTVMubWFwKGk9PltpLmlkLGkuY29kZSxpLm5hbWUsaS51bml0LGF2KGkuaWQsJ0FCRVNPJyksYXYoaS5pZCwnQUVTTycpLGF2KGkuaWQpLHN0',
'YXR1cyhpKV0pXSk7CiAgZWxzZSBpZihkLmFjdD09PSdjc3ZMb2cnKWNzdigndHJhbnNhY3Rpb25zLmNzdicsW1snRGF0ZScsJ1R5cGUnLCdJdGVtIElEJywn',
'SXRlbSBDb2RlJywnV2FyZWhvdXNlJywnUXR5JywnUmVmIE4uJywnUmVjZWl2ZWQgQnknLCdIYW5kZWQgT3ZlciBCeScsJ0NvbmRpdGlvbicsJ1NlcmlhbCcs',
'J0xvY2F0aW9uJywnVHJhbnNmZXIgUmVmJywnUmVtYXJrcycsJ0VudGVyZWQgQnknLCdFbnRlcmVkIEF0J10sLi4uWy4uLlRYLC4uLmhpc3QsLi4uUEFTVF0u',
'bWFwKHQ9Plt0LmRhdGUsdC50eXBlLHQuaXRlbSxCWVt0Lml0ZW1dPy5jb2RlLHQud2gsdC5xdHksdC5yZWYsdC5yZWN2LHQuaGFuZCx0LmNvbmQsdC5zZXJp',
'YWwsdC5sb2MsdC54cmVmLHQubm90ZXMsdC5ieXx8JycsdC50c3x8JyddKV0pOwogIGVsc2UgaWYoZC5hY3Q9PT0nY3N2QmFsJyljc3ZCYWwoKTsKICBlbHNl',
'IGlmKGQuYWN0PT09J3RvbG9nJyl7JCgnI2RsZycpLmNsb3NlKCk7dWkuaGlzdFE9ZC5xfHwnJzt1aS5wYWdlPTA7Z28oJ2xvZycpfQogIGVsc2UgaWYoZC5h',
'Y3Q9PT0nY3N2UmVwJyljc3YoJ2NvbnN1bXB0aW9uLScrdWkubW9udGgrJy5jc3YnLFtbJ0l0ZW0gSUQnLCdJdGVtIENvZGUnLCdEZXNjcmlwdGlvbicsJ0lz',
'c3VlZCcsJ1JldHVybmVkJywnTmV0JywnWVREJywnTW9udGhseSBhdmcnLCdTdG9jaycsJ01vbnRocyBvZiBjb3ZlciddLC4uLnJlcG9ydCgpLm1hcChyPT5b',
'ci5pLmlkLHIuaS5jb2RlLHIuaS5uYW1lLHIuaXNzLHIucmV0LHIubmV0LHIueXRkLCtyLmF2Zy50b0ZpeGVkKDIpLHIuc3Qsci5jb3Zlcj09bnVsbD8nJzor',
'ci5jb3Zlci50b0ZpeGVkKDEpXSldKTsKICBlbHNlIGlmKGQuc2lnbil7Y29uc3QgdD1leHRyYS50eC5maW5kKHg9PnguaWQ9PT1kLnNpZ24pO2lmKHQpe2Iu',
'ZGlzYWJsZWQ9dHJ1ZTtjb25zdCBsZWdzPXQueHJlZj9leHRyYS50eC5maWx0ZXIoeD0+eC54cmVmPT09dC54cmVmJiZ4Lml0ZW09PT10Lml0ZW0pOlt0XSxp',
'ZHM9bGVncy5tYXAoeD0+eC5pZCkscm9sZT1CQlUudXNlcigpPy5yb2xlO2xldCBvaz1mYWxzZTsKICAgIGlmKHJvbGU9PT0nZWxlY3RyaWNhbCcpb2s9YXdh',
'aXQgc2hlZXRPcCgnc2lnbkVsZWN0cmljYWwnLFtpZHNdKTsKICAgIGVsc2UgaWYocm9sZT09PSdrZWVwZXInfHxyb2xlPT09J2FkbWluJyl7aWYoIVN0cmlu',
'Zyh0LndzaWcpLnN0YXJ0c1dpdGgoJ1llcycpKW9rPWF3YWl0IHNoZWV0T3AoJ3NpZ25XYXJlaG91c2UnLFtpZHNdKTtlbHNle2NvbnN0IHVpZD1wcm9tcHQo',
'J9in2LPZhSDZhdiz2KrYrtiv2YUg2YXYs9iq2YTZhSDYp9mE2YPZh9ix2KjYp9ihJykscGluPXVpZD9wcm9tcHQoJ1BJTiDZhdiz2KrZhNmFINin2YTZg9mH',
'2LHYqNin2KEnKTpudWxsO2lmKHVpZCYmcGluKW9rPWF3YWl0IHNoZWV0T3AoJ3NpZ25FbGVjdHJpY2FsQnlQaW4nLFtpZHMsdWlkLHBpbl0pfX0KICAgIGVs',
'c2UgdG9hc3QoJ9i12YTYp9it2YrYqtmDINmE2Kcg2KrYs9mF2K0g2KjYp9mE2KrZiNmC2YrYuScpO2IuZGlzYWJsZWQ9ZmFsc2U7aWYob2spcmVsaXN0KCl9',
'fQogIGVsc2UgaWYoZC52b2lkKXtpZighYXJtKGIsJ9iq2KPZg9mK2K8g2KfZhNil2YTYutin2KEnKSlyZXR1cm47Y29uc3QgcmVhc29uPXByb21wdCgn2KfZ',
'g9iq2Kgg2LPYqNioINin2YTYpdmE2LrYp9ihICgzINij2K3YsdmBINi52YTZiSDYp9mE2KPZgtmEKScpO2lmKCFyZWFzb258fHJlYXNvbi50cmltKCkubGVu',
'Z3RoPDMpe2IuZGlzYWJsZWQ9ZmFsc2U7cmV0dXJuIHRvYXN0KCfYs9io2Kgg2KfZhNil2YTYutin2KEg2YXYt9mE2YjYqCcpfWIuZGlzYWJsZWQ9dHJ1ZTtj',
'b25zdCBvaz1hd2FpdCBzaGVldE9wKCd2b2lkVHgnLFtkLnZvaWQscmVhc29uLnRyaW0oKV0pO2IuZGlzYWJsZWQ9ZmFsc2U7aWYob2spcmVsaXN0KCl9CiAg',
'ZWxzZSBpZihkLmJhY2spe2NvbnN0IHQ9ZXh0cmEudG9vbHMuZmluZCh4PT54LmlkPT09ZC5iYWNrKTtpZih0KXtiLmRpc2FibGVkPXRydWU7YXdhaXQgd3Jp',
'dGUoJ3Rvb2xzJyx0LmlkLHsuLi50LGJhY2s6dG9kYXkoKX0pO3JlbmRlcigpfX0KfSk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxlPT57',
'Y29uc3QgdD1lLnRhcmdldDsKICBpZihjZiYmdC5jbG9zZXN0KCcjY3VzdEZvcm0nKSYmdC5kYXRhc2V0LmYpe2lmKHQuZGF0YXNldC5pIT09dW5kZWZpbmVk',
'KWNmLmxpbmVzWyt0LmRhdGFzZXQuaV1bdC5kYXRhc2V0LmZdPXQudmFsdWU7ZWxzZSBjZlt0LmRhdGFzZXQuZl09dC52YWx1ZX0KICBpZih0LmNsb3Nlc3Qo',
'JyN0eEZvcm0sI3Rvb2xGb3JtLCNjb3VudEZvcm0sI2JyYW5kRm9ybScpKWRpcnR5PXRydWU7CiAgaWYoWydxJywnaGlzdFEnLCdscScsJ3RxJywnYnEnXS5p',
'bmNsdWRlcyh0LmlkKSl7dWlbdC5pZF09dC52YWx1ZTt1aS5wYWdlPTA7cmVsaXN0KCl9CiAgaWYodC5uYW1lPT09J3NrdScpaGludCgpOwp9KTsKZG9jdW1l',
'bnQuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxhc3luYyBlPT57Y29uc3QgdD1lLnRhcmdldDsKICBpZihjZiYmdC5jbG9zZXN0KCcjY3VzdEZvcm0nKSYm',
'dC5kYXRhc2V0LmYmJnQudGFnTmFtZT09PSdTRUxFQ1QnKXtpZih0LmRhdGFzZXQuaSE9PXVuZGVmaW5lZCljZi5saW5lc1srdC5kYXRhc2V0LmldW3QuZGF0',
'YXNldC5mXT10LnZhbHVlO2Vsc2UgY2ZbdC5kYXRhc2V0LmZdPXQudmFsdWV9CiAgaWYoY2YmJnQuZGF0YXNldC5waG90byE9PXVuZGVmaW5lZCYmdC5maWxl',
'c1swXSl7dHJ5e2NvbnN0IGQ9YXdhaXQgcGhvdG9TbWFsbCh0LmZpbGVzWzBdKSxpZD11aWQoJ3BoJyk7UEhbaWRdPWQ7Y29uc3QgbD1jZi5saW5lc1srdC5k',
'YXRhc2V0LnBob3RvXTtsLnBob3RvPWlkO2wuaXNuZXc9dHJ1ZTtkcmF3Q0YoKX1jYXRjaCh4KXt0b2FzdCgn2KrYudiw2LEg2KrYrNmH2YrYsiDYp9mE2LXZ',
'iNix2KknKX1yZXR1cm59CiAgaWYodC5jbG9zZXN0KCcjdHhGb3JtLCN0b29sRm9ybSwjY291bnRGb3JtLCNicmFuZEZvcm0nKSlkaXJ0eT10cnVlOwogIGlm',
'KHQuaWQ9PT0ndGNTaGVldFNlbCcpdGNQaWNrU2hlZXQoK3QudmFsdWUpOwogIGVsc2UgaWYodC5pZD09PSd0Y0ZpbGUnJiZ0LmZpbGVzWzBdKXRjRmlsZSh0',
'LmZpbGVzWzBdKTsKICBlbHNlIGlmKHQuaWQ9PT0nc2hvdCcmJnQuZmlsZXNbMF0pc2hvdCh0LmZpbGVzWzBdKTsKICBlbHNlIGlmKHQuaWQ9PT0nY3doJyl7',
'dWkuY3doPXQudmFsdWU7a2VlcCgpO3QuYmx1cigpO3JlbmRlcigpfQogIGVsc2UgaWYodC5pZD09PSdzdGF0dXMnKXt1aS5zdGF0dXM9dC52YWx1ZTt1aS5w',
'YWdlPTA7cmVsaXN0KCl9CiAgZWxzZSBpZih0LmlkPT09J2ZpbHRlcicpe2ZpbHRlcj10LnZhbHVlO3VpLnBhZ2U9MDtyZWxpc3QoKX0KICBlbHNlIGlmKHQu',
'aWQ9PT0nbW9udGgnJiZ0LnZhbHVlKXt1aS5tb250aD10LnZhbHVlO3VpLnBhZ2U9MDt0LmJsdXIoKTtyZW5kZXIoKX0KICBlbHNlIGlmKHQuaWQ9PT0ncmVw',
'V2gnKXt1aS5yZXBXaD10LnZhbHVlO3VpLnBhZ2U9MDt0LmJsdXIoKTtyZW5kZXIoKX0KICBlbHNlIGlmKFsncFR5cGUnLCdwTW9udGgnLCdwV2gnLCdwTG9j',
'JywnYmxpbmQnLCdwUGVyc29uJywncEFjdGl2ZSddLmluY2x1ZGVzKHQuaWQpKXt1aVt0LmlkXT10LnR5cGU9PT0nY2hlY2tib3gnP3QuY2hlY2tlZDp0LnZh',
'bHVlO3QuYmx1cigpO3JlbmRlcigpfQogIGVsc2UgaWYodC5pZD09PSdsb2dvRmlsZScmJnQuZmlsZXNbMF0pbG9hZExvZ28odC5maWxlc1swXSk7CiAgZWxz',
'ZSBpZih0LmlkPT09J3Bhc3RGaWxlJyYmdC5maWxlc1swXSl7aW1wb3J0UGFzdCh0LmZpbGVzWzBdKTt0LnZhbHVlPScnfQogIGVsc2UgaWYodC5pZD09PSd5',
'ZWFyJyl7dWkueWVhcj10LnZhbHVlO3QuYmx1cigpO3JlbmRlcigpfQogIGVsc2UgaWYodC5kYXRhc2V0Py5wZil7aWYodC5kYXRhc2V0LnBmPT09J2FsbCcp',
'e3VpLnBmLmFsbD10LmNoZWNrZWQ7dWkucGFnZT0wO3JlbmRlcigpfWVsc2V7cGZTZXQodC5kYXRhc2V0LnBmLHQudmFsdWUpfX0KICBlbHNlIGlmKHQuaWQ9',
'PT0nbW9yZVR5cGUnJiZ0LnZhbHVlKXt1aS50eFR5cGU9dC52YWx1ZTt0LmJsdXIoKTtyZW5kZXIoKX0KICBlbHNlIGlmKHQuZm9ybT8uaWQ9PT0ndHhGb3Jt',
'JyYmdC5uYW1lPT09J3doJyl1aS50eFdoPXQudmFsdWU7Cn0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdzdWJtaXQnLGFzeW5jIGU9PnsKICBlLnBy',
'ZXZlbnREZWZhdWx0KCk7Y29uc3QgZj1lLnRhcmdldCx2PU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZikpLGJ0bj1mLnF1ZXJ5U2VsZWN0b3Io',
'J2J1dHRvbjpub3QoW3R5cGU9YnV0dG9uXSknKTsKICBpZihidG4/LmRpc2FibGVkKXJldHVybjsKICBpZihmLmlkPT09J2N1c3RGb3JtJyl7YXdhaXQgc2F2',
'ZUNGKGYsYnRuKTtyZXR1cm59CiAgaWYoZi5pZD09PSdicmFuZEZvcm0nKXtidG4uZGlzYWJsZWQ9dHJ1ZTtkb2N1bWVudC5hY3RpdmVFbGVtZW50LmJsdXIo',
'KTtpZihhd2FpdCBzYXZlQnJhbmQoe2NvbXBhbnk6di5jb21wYW55LnRyaW0oKSx0aXRsZTp2LnRpdGxlLnRyaW0oKSxsb2dvOmJyYW5kLmxvZ299KSl7ZGly',
'dHk9ZmFsc2U7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg2KfZhNit2YHYuCcpfWVsc2UgYnRuLmRpc2FibGVkPWZhbHNlO3JldHVybn0KICBpZihmLmlkPT09J2Nv',
'ZGVGb3JtJyl7Y29uc3QgYz0kKCcjY29kZScpLnZhbHVlO2lmKGMpZm91bmQoYyk7cmV0dXJufQogIGlmKGYuaWQ9PT0nY291bnRGb3JtJyl7CiAgICBjb25z',
'dCBpZD11aS5jdXIsdz11aS5jd2gsc3lzPWF2KGlkLHcpLGFjdD1udW0odi5hY3R1YWwpO2lmKCF2LndobylyZXR1cm4gdG9hc3QoJ9in2K7YqtixINin2YTZ',
'gtin2KbZhSDYqNin2YTYrNix2K8nKTsKICAgIGlmKEdTKWF3YWl0IHJlZnJlc2goKTsKICAgIGlmKGF2KGlkLHcpIT09bnVtKGYuZGF0YXNldC5zeXMpKXtk',
'aXJ0eT1mYWxzZTtyZW5kZXIoKTtyZXR1cm4gdG9hc3QoJ9in2YTYsdi12YrYryDYp9iq2LrZitixINmI2KPZhtiqINio2KrYrNix2K8uINix2KfYrNi5INin',
'2YTYsdi12YrYryDYp9mE2KzYr9mK2K8g2YjYo9i52K8g2KfZhNi52K8nKX0KICAgIGJ0bi5kaXNhYmxlZD10cnVlO3VpLndobz12Lndobztkb2N1bWVudC5h',
'Y3RpdmVFbGVtZW50LmJsdXIoKTsKICAgIGNvbnN0IGFkaj17dHlwZTphY3Q+c3lzPydTdG9jayBBZGp1c3RtZW50ICgrKSc6J1N0b2NrIEFkanVzdG1lbnQg',
'KC0pJyxpdGVtOmlkLHdoOncscXR5Ok1hdGguYWJzKGFjdC1zeXMpLHJlY3Y6di53aG8saGFuZDp2Lndobyx3c2lnOidZZXMgLSDZhti52YUnLGVzaWc6J1ll',
'cyAtINmG2LnZhScsbm90ZXM6J9is2LHYryBRUid9OwogICAgaWYoYWN0IT09c3lzJiYhKEdTP2F3YWl0IHNoZWV0T3AoJ3NhdmVUeCcsW1t7Li4uZnVsbChh',
'ZGopLGlkOnVpZCgndCcpfV0se2l0ZW06aWQsd2g6dyxzeXN9XSk6YXdhaXQgYWRkVHgoYWRqKSkpe2J0bi5kaXNhYmxlZD1mYWxzZTtyZXR1cm59CiAgICBk',
'aXJ0eT1mYWxzZTt1aS5kb25lW2lkKyd8Jyt3XT17c3lzLGFjdH07dWkuY3VyPW51bGw7a2VlcCgpO3JlbmRlcigpO3RvYXN0KGFjdD09PXN5cz8n2KfZhNix',
'2LXZitivINmF2LfYp9io2YInOifYqtmFINiq2LPYrNmK2YQg2KrYs9mI2YrYqSDYp9mE2KzYsdivJyk7CiAgfQogIGlmKGYuaWQ9PT0ndHhGb3JtJyl7CiAg',
'ICBjb25zdCBpPWZpbmRJdGVtKHYuc2t1KSxxPW51bSh2LnF0eSksdD11aS50eFR5cGUsdz12LndoOwogICAgaWYoIWkpcmV0dXJuIHRvYXN0KCfYp9iu2KrY',
'sSDYtdmG2YHZi9inINi12K3Zitit2YvYpycpO2lmKHE8PTApcmV0dXJuIHRvYXN0KCfYp9mE2YPZhdmK2Kkg2YrYrNioINij2YYg2KrYstmK2K8g2LnZhiDY',
'tdmB2LEnKTsKICAgIGlmKCF2LnJlY3Z8fCF2LmhhbmQpcmV0dXJuIHRvYXN0KCfYp9iu2KrYsSDYp9mE2YXYs9iq2YTZhSDZiNin2YTZhdmP2LPZhNmQ2ZHZ',
'hScpOwogICAgY29uc3Qgcz1TVFtpLmlkKyd8Jyt3XSxoYXZlPXQ9PT0nUmVsZWFzZSBmcm9tIEluc3BlY3Rpb24nP3MuaW5zcDp0PT09J1JldHVybiBmcm9t',
'IFJlcGFpcic/cy5yZXA6dD09PSdEYW1hZ2VkIERpc3Bvc2FsJz9zLmRhbTooVFlQRVNbdF1bMV08MHx8dD09PSdUcmFuc2ZlcicpP3MuYXY6SW5maW5pdHk7',
'CiAgICBpZihxPmhhdmUpcmV0dXJuIHRvYXN0KCfYp9mE2YPZhdmK2Kkg2KPZg9io2LEg2YXZhiDYp9mE2YXYqtin2K0gKCcrZm10KGhhdmUpKycpJyk7CiAg',
'ICBidG4uZGlzYWJsZWQ9dHJ1ZTt1aS53aG89di5oYW5kO2tlZXAoKTtkb2N1bWVudC5hY3RpdmVFbGVtZW50LmJsdXIoKTsKICAgIGNvbnN0IGRvYz17aXRl',
'bTppLmlkLHdoOncscXR5OnEsZGF0ZTp2LmRhdGUscmVmOnYucmVmLnRyaW0oKSxyZWN2OnYucmVjdixoYW5kOnYuaGFuZCxjb25kOnYuY29uZCxzZXJpYWw6',
'di5zZXJpYWwudHJpbSgpLGxvYzp2LmxvYy50cmltKCksbm90ZXM6di5ub3Rlcy50cmltKCksd3NpZzp2LndzaWc/J1llcyAtINmG2LnZhSc6J05vIC0g2YTY',
'pycsZXNpZzp2LmVzaWc/J1llcyAtINmG2LnZhSc6J05vIC0g2YTYpyd9OwogICAgbGV0IG9rOwogICAgaWYodD09PSdUcmFuc2Zlcicpe2NvbnN0IHhyZWY9',
'dWlkKCdUUi0nKS50b1VwcGVyQ2FzZSgpO2NvbnN0IG91dD17Li4uZG9jLHR5cGU6J1RyYW5zZmVyIE91dCcseHJlZn0saW5uPXsuLi5kb2MsdHlwZTonVHJh',
'bnNmZXIgSW4nLHdoOldILmZpbmQoeD0+eCE9PXcpLHhyZWZ9O2lmKEdTKW9rPWF3YWl0IHNoZWV0T3AoJ3NhdmVUeCcsW1t7Li4uZnVsbChvdXQpLGlkOnVp',
'ZCgndCcpfSx7Li4uZnVsbChpbm4pLGlkOnVpZCgndCcpfV1dKTtlbHNle2NvbnN0IGZpcnN0PXVpZCgndCcpO29rPWF3YWl0IHdyaXRlKCd0eCcsZmlyc3Qs',
'ZnVsbChvdXQpKTtpZihvayYmIWF3YWl0IGFkZFR4KGlubikpe2F3YWl0IHdyaXRlKCd0eCcsZmlyc3QsbnVsbCk7b2s9ZmFsc2V9fX0KICAgIGVsc2Ugb2s9',
'YXdhaXQgYWRkVHgoey4uLmRvYyx0eXBlOnR9KTsKICAgIGlmKG9rKXtkaXJ0eT1mYWxzZTt1aS50eEl0ZW09Jyc7cmVuZGVyKCk7dG9hc3QoJ9iq2YUg2KrY',
's9is2YrZhCAnK3RuYW1lKHQpKX1lbHNlIGJ0bi5kaXNhYmxlZD1mYWxzZTsKICB9CiAgaWYoZi5pZD09PSdpdGVtRm9ybScpewogICAgY29uc3QgaWQ9Zi5k',
'YXRhc2V0LmlkLG9sZD1CWVtpZF07aWYoSVRFTVMuc29tZSh4PT54LmlkIT09aWQmJnguY29kZS50b0xvd2VyQ2FzZSgpPT09di5jb2RlLnRyaW0oKS50b0xv',
'd2VyQ2FzZSgpKSYmKGYuZGF0YXNldC5uZXd8fG9sZC5jb2RlIT09di5jb2RlLnRyaW0oKSkpcmV0dXJuIHRvYXN0KCfZh9iw2Kcg2KfZhNmD2YjYryDZhdiz',
'2KrYrtiv2YUg2YXZhiDZgtio2YQnKTsKICAgIGNvbnN0IHA9ey4uLihvbGR8fHtudTonTicsb3BlbkE6bnVtKHYub3BlbkEpLG9wZW5COm51bSh2Lm9wZW5C',
'KX0pLGlkLGNvZGU6di5jb2RlLnRyaW0oKSxuYW1lOnYubmFtZS50cmltKCksdW5pdDp2LnVuaXQudHJpbSgpLGxvY0E6di5sb2NBLnRyaW0oKSxsb2NCOnYu',
'bG9jQi50cmltKCksbWluOnYubWluPT09Jyc/bnVsbDpudW0odi5taW4pfTsKICAgIGJ0bi5kaXNhYmxlZD10cnVlO2lmKGF3YWl0IHdyaXRlKCdwYXJ0cycs',
'aWQscCkpeyQoJyNkbGcnKS5jbG9zZSgpO3JlbmRlcigpO3RvYXN0KCfYqtmFINin2YTYrdmB2LgnKX1lbHNlIGJ0bi5kaXNhYmxlZD1mYWxzZTsKICB9CiAg',
'aWYoZi5pZD09PSd0b29sRm9ybScpewogICAgaWYoIXYud2hvKXJldHVybiB0b2FzdCgn2KfYrtiq2LEg2KfZhNmF2LPYqtmE2YUnKTtidG4uZGlzYWJsZWQ9',
'dHJ1ZTtkb2N1bWVudC5hY3RpdmVFbGVtZW50LmJsdXIoKTsKICAgIGlmKGF3YWl0IHdyaXRlKCd0b29scycsdWlkKCdjJyksey4uLnYsYmFjazonJ30pKXtk',
'aXJ0eT1mYWxzZTtyZW5kZXIoKTt0b2FzdCgn2KrZhSDYqtiz2KzZitmEINin2YTYudmH2K/YqScpfWVsc2UgYnRuLmRpc2FibGVkPWZhbHNlOwogIH0KfSk7',
'CiQoJyNkbGcnKS5hZGRFdmVudExpc3RlbmVyKCdjbG9zZScsKCk9PnskKCcjZGxnJykuY2xhc3NOYW1lPScnO2NmPW51bGx9KTsKY29tcHV0ZSgpO3JlbmRl',
'cigpO2Jvb3QoKTsKfSkoKTsKPC9zY3JpcHQ+CjxzY3JpcHQ+Ci8qIHNvbGFyIGZhcm0gc2NlbmUgKi8KKGZ1bmN0aW9uKCl7CiAgY29uc3QgZWw9ZG9jdW1l',
'bnQuY3JlYXRlRWxlbWVudCgnZGl2Jyk7ZWwuaWQ9J3NreSc7ZWwuc2V0QXR0cmlidXRlKCdhcmlhLWhpZGRlbicsJ3RydWUnKTsKICBsZXQgUD0nJzsKICBm',
'b3IobGV0IHI9MDtyPDc7cisrKXtjb25zdCBkPXIvNix5PTQyOCtkKmQqMTY1LGg9NStkKmQqNjIsdz0xNitkKmQqOTIsZz0zK2QqZCoxMCx4MD0tKChyKjM3',
'KSVNYXRoLnJvdW5kKHcrZykpOwogICAgZm9yKGxldCB4PXgwO3g8MTAxMDt4Kz13K2cpUCs9YDxyZWN0IHg9IiR7eC50b0ZpeGVkKDEpfSIgeT0iJHt5LnRv',
'Rml4ZWQoMSl9IiB3aWR0aD0iJHt3LnRvRml4ZWQoMSl9IiBoZWlnaHQ9IiR7aC50b0ZpeGVkKDEpfSIgcng9IjEuNSIvPmA7CiAgICBQKz1gPHJlY3QgeD0i',
'MCIgeT0iJHsoeStoKS50b0ZpeGVkKDEpfSIgd2lkdGg9IjEwMDAiIGhlaWdodD0iJHsoMStkKjMpLnRvRml4ZWQoMSl9IiBmaWxsPSIjMGIxNTI0IiBvcGFj',
'aXR5PSIuNyIvPmB9CiAgbGV0IFN0PScnO2ZvcihsZXQgaT0wO2k8NDY7aSsrKXtjb25zdCBhPShpKjkzMDErNDkyOTcpJTIzMzI4MC8yMzMyODAsYj0oaSo3',
'OTE5KzEzKSUyMzMyODAvMjMzMjgwO1N0Kz1gPGNpcmNsZSBjbGFzcz0idHciIGN4PSIkeyhhKjEwMDApLnRvRml4ZWQoMCl9IiBjeT0iJHsoYiozMzArMTAp',
'LnRvRml4ZWQoMCl9IiByPSIkeyguOCsoaSUzKSouNSkudG9GaXhlZCgxKX0iIGZpbGw9IiNmZmYiIHN0eWxlPSJhbmltYXRpb24tZGVsYXk6LSR7KGklNykq',
'LjR9cyIvPmB9CiAgZWwuaW5uZXJIVE1MPWA8c3ZnIHZpZXdCb3g9IjAgMCAxMDAwIDYwMCIgcHJlc2VydmVBc3BlY3RSYXRpbz0ieE1pZFlNYXggc2xpY2Ui',
'IHhtbG5zPSJodHRwOlwvXC93d3cudzMub3JnLzIwMDAvc3ZnIj4KPGRlZnM+PGxpbmVhckdyYWRpZW50IGlkPSJza04iIHgxPSIwIiB5MT0iMCIgeDI9IjAi',
'IHkyPSIxIj48c3RvcCBvZmZzZXQ9IjAiIHN0b3AtY29sb3I9IiMwNTBiMWYiLz48c3RvcCBvZmZzZXQ9IjEiIHN0b3AtY29sb3I9IiMxNTJhNTUiLz48L2xp',
'bmVhckdyYWRpZW50Pgo8bGluZWFyR3JhZGllbnQgaWQ9InNrRCIgeDE9IjAiIHkxPSIwIiB4Mj0iMCIgeTI9IjEiPjxzdG9wIG9mZnNldD0iMCIgc3RvcC1j',
'b2xvcj0iIzJmN2ZkOCIvPjxzdG9wIG9mZnNldD0iMSIgc3RvcC1jb2xvcj0iI2JmZTNmZiIvPjwvbGluZWFyR3JhZGllbnQ+CjxsaW5lYXJHcmFkaWVudCBp',
'ZD0ic2tXIiB4MT0iMCIgeTE9IjAiIHgyPSIwIiB5Mj0iMSI+PHN0b3Agb2Zmc2V0PSIuMjUiIHN0b3AtY29sb3I9IiMzYTNhODUiIHN0b3Atb3BhY2l0eT0i',
'MCIvPjxzdG9wIG9mZnNldD0iLjciIHN0b3AtY29sb3I9IiNlODcyNWEiIHN0b3Atb3BhY2l0eT0iLjg1Ii8+PHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9y',
'PSIjZmZjMjU1Ii8+PC9saW5lYXJHcmFkaWVudD4KPHJhZGlhbEdyYWRpZW50IGlkPSJzdW5HIj48c3RvcCBvZmZzZXQ9IjAiIHN0b3AtY29sb3I9IiNmZmY2',
'YzgiLz48c3RvcCBvZmZzZXQ9Ii4yNSIgc3RvcC1jb2xvcj0iI2ZmZDg0YSIgc3RvcC1vcGFjaXR5PSIuOTUiLz48c3RvcCBvZmZzZXQ9IjEiIHN0b3AtY29s',
'b3I9IiNmZmIwMDAiIHN0b3Atb3BhY2l0eT0iMCIvPjwvcmFkaWFsR3JhZGllbnQ+CjxyYWRpYWxHcmFkaWVudCBpZD0iaGdsIj48c3RvcCBvZmZzZXQ9IjAi',
'IHN0b3AtY29sb3I9IiNmZmIzNDciIHN0b3Atb3BhY2l0eT0iLjkiLz48c3RvcCBvZmZzZXQ9IjEiIHN0b3AtY29sb3I9IiNmZjdhM2MiIHN0b3Atb3BhY2l0',
'eT0iMCIvPjwvcmFkaWFsR3JhZGllbnQ+CjxsaW5lYXJHcmFkaWVudCBpZD0iZ3IiIHgxPSIwIiB5MT0iMCIgeDI9IjAiIHkyPSIxIj48c3RvcCBvZmZzZXQ9',
'IjAiIHN0b3AtY29sb3I9IiMyZDRhMmEiLz48c3RvcCBvZmZzZXQ9IjEiIHN0b3AtY29sb3I9IiMxNjI1MTIiLz48L2xpbmVhckdyYWRpZW50Pgo8bGluZWFy',
'R3JhZGllbnQgaWQ9InBuIiB4MT0iMCIgeTE9IjAiIHgyPSIxIiB5Mj0iMSI+PHN0b3Agb2Zmc2V0PSIwIiBzdG9wLWNvbG9yPSIjMmE1ZmE4Ii8+PHN0b3Ag',
'b2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjMTEyYTU1Ii8+PC9saW5lYXJHcmFkaWVudD48ZmlsdGVyIGlkPSJibCI+PGZlR2F1c3NpYW5CbHVyIHN0ZERldmlh',
'dGlvbj0iOSIvPjwvZmlsdGVyPjwvZGVmcz4KPHJlY3Qgd2lkdGg9IjEwMDAiIGhlaWdodD0iNjAwIiBmaWxsPSJ1cmwoI3NrTikiLz4KPGcgY2xhc3M9InN0',
'YXJzIj4ke1N0fTwvZz4KPHJlY3QgY2xhc3M9ImwtZGF5IiB3aWR0aD0iMTAwMCIgaGVpZ2h0PSI2MDAiIGZpbGw9InVybCgjc2tEKSIvPgo8ZyBjbGFzcz0i',
'bW9vbiI+PGNpcmNsZSByPSIyNiIgZmlsbD0iI2VlZjJmZiIvPjxjaXJjbGUgY3g9IjkiIGN5PSItNiIgcj0iMjIiIGZpbGw9IiNkOGRlZjUiIG9wYWNpdHk9',
'Ii41Ii8+PC9nPgo8ZyBjbGFzcz0ic3VuIj48Y2lyY2xlIHI9IjEyMCIgZmlsbD0idXJsKCNzdW5HKSIvPjxjaXJjbGUgcj0iMzQiIGZpbGw9IiNmZmYzYjAi',
'Lz48Y2lyY2xlIGNsYXNzPSJzdW53IiByPSIzNCIgZmlsbD0iI2ZmOGEzZCIvPjwvZz4KPHJlY3QgY2xhc3M9Imwtd2FybSIgd2lkdGg9IjEwMDAiIGhlaWdo',
'dD0iNjAwIiBmaWxsPSJ1cmwoI3NrVykiLz4KPGcgY2xhc3M9ImNsb3VkcyIgZmlsbD0iI2ZmZiIgZmlsdGVyPSJ1cmwoI2JsKSI+PGcgY2xhc3M9ImNsIj48',
'ZWxsaXBzZSBjeD0iMjAwIiBjeT0iMTIwIiByeD0iOTAiIHJ5PSIyMCIvPjxlbGxpcHNlIGN4PSIyNTAiIGN5PSIxMDYiIHJ4PSI2MCIgcnk9IjE4Ii8+PC9n',
'PjxnIGNsYXNzPSJjbCBjbDIiPjxlbGxpcHNlIGN4PSI1MDAiIGN5PSIyMDAiIHJ4PSIxMTAiIHJ5PSIyMiIvPjxlbGxpcHNlIGN4PSI0NDAiIGN5PSIxOTAi',
'IHJ4PSI2MCIgcnk9IjE2Ii8+PC9nPjxnIGNsYXNzPSJjbCBjbDMiPjxlbGxpcHNlIGN4PSI3MDAiIGN5PSI3MCIgcng9IjgwIiByeT0iMTYiLz48L2c+PC9n',
'Pgo8cGF0aCBkPSJNMCA0MjAgTDAgMzkyIFE5MCAzNjIgMTgwIDM4NiBUMzYwIDM4MCBUNTYwIDM5MCBUNzYwIDM3NCBUMTAwMCAzODggTDEwMDAgNDIwWiIg',
'ZmlsbD0iIzFjMmYzZCIgb3BhY2l0eT0iLjg1Ii8+CjxlbGxpcHNlIGNsYXNzPSJoZ2xvdyIgY3g9IjUwMCIgY3k9IjQyMiIgcng9IjUyMCIgcnk9IjgwIiBm',
'aWxsPSJ1cmwoI2hnbCkiLz4KPHJlY3QgeT0iNDIwIiB3aWR0aD0iMTAwMCIgaGVpZ2h0PSIxODAiIGZpbGw9InVybCgjZ3IpIi8+CjxnIGNsYXNzPSJwYW5l',
'bHMiIGZpbGw9InVybCgjcG4pIj4ke1B9PC9nPgo8L3N2Zz5gOwogIGRvY3VtZW50LmJvZHkucHJlcGVuZChlbCk7CiAgd2luZG93Ll9fc2t5PWVsOwp9KSgp',
'Owo8L3NjcmlwdD4KPHNjcmlwdD4KLyogPT09PT0gVUkgY3VzdG9taXphdGlvbiAoc2V0dGluZ3MgY29udHJvbCB0aGUgd2hvbGUgaW50ZXJmYWNlKSA9PT09',
'PSAqLwooZnVuY3Rpb24oKXsKY29uc3QgUj1kb2N1bWVudC5kb2N1bWVudEVsZW1lbnQsJD0ocyxyPWRvY3VtZW50KT0+ci5xdWVyeVNlbGVjdG9yKHMpOwpj',
'b25zdCBERUY9e21vZGU6J2F1dG8nLGFjYzonI2Y1YjgxZicsdzE6JyMyYTc4ZDYnLHcyOicjZWI2ODM0JyxyYWlsOicjMTIxYTJlJyxmb250OjEwMCxyYWRp',
'dXM6MTQsZGVuc2U6ZmFsc2UsYmc6J3NjZW5lJyxiZ1ByZXY6J3NjZW5lJyx2ZWlsOjMwLGNvOjg0LGhpZGVQZzpbXSxvcmRlcjpbXSxoaWRlVzpbXSx0ZXh0',
'czp7fX07CmNvbnN0IFdJREc9W1sna3BpJywn2KPYsdmC2KfZhSDYp9mE2YXZhNiu2LUg2KfZhNiu2YXYs9ipJ10sWyd0YW5rcycsJ9i12K3YqSDYp9mE2YXY',
'rtiy2YjZhiAo2KfZhNiu2LLYp9mG2KfYqiknXSxbJ2RvbnV0Jywn2K3Yp9mE2Kkg2KfZhNij2LXZhtin2YEgKNin2YTYr9in2KbYsdipKSddLFsnbW9udGhs',
'eScsJ9in2YTYrdix2YPYqSDYp9mE2LTZh9ix2YrYqSddLFsndG9wJywn2KPZg9ir2LEg2KfZhNij2LXZhtin2YEg2LXYsdmB2YvYpyddLFsnY3JpdCcsJ9ij',
'2LXZhtin2YEg2YXYs9iq2YfZhNmD2Kkg2YjYsdi12YrYr9mH2Kcg2YbYp9mC2LUnXSxbJ3BlbmRpbmcnLCfYrdix2YPYp9iqINiq2K3Yqtin2Kwg2YXYsdin',
'2KzYudipJ11dOwpjb25zdCBTTE9UUz1bWydkYXduJywn2LXYqNin2K0gKDUg4oCTIDgpJ10sWydkYXknLCfZhtmH2KfYsSAoOCDigJMgNDozMCknXSxbJ2R1',
'c2snLCfYutix2YjYqCAoNDozMCDigJMgNyknXSxbJ25pZ2h0Jywn2YTZitmEICg3IOKAkyA1KSddXTsKY29uc3QgZXNjPXY9PlN0cmluZyh2Pz8nJykucmVw',
'bGFjZSgvWyY8PiInXS9nLGM9Pih7JyYnOicmYW1wOycsJzwnOicmbHQ7JywnPic6JyZndDsnLCciJzonJnF1b3Q7JywiJyI6JyYjMzk7J31bY10pKTsKbGV0',
'IFA9SlNPTi5wYXJzZShKU09OLnN0cmluZ2lmeShERUYpKSxwZW5kPWZhbHNlLHRpbWVyPTAsZWRpdD1mYWxzZTsKY29uc3QgcGhvdG9zPXt9LHVybHM9e307',
'CmNvbnN0IGNsZWFuPW89Pntjb25zdCBwPUpTT04ucGFyc2UoSlNPTi5zdHJpbmdpZnkoREVGKSk7aWYobyYmdHlwZW9mIG89PT0nb2JqZWN0Jyl7Zm9yKGNv',
'bnN0IGsgb2YgT2JqZWN0LmtleXMoREVGKSlpZihvW2tdIT09dW5kZWZpbmVkJiZ0eXBlb2Ygb1trXT09PXR5cGVvZiBERUZba10pcFtrXT1vW2tdOwogIGNv',
'bnN0IGNvbD0vXiNbMC05YS1mXXs2fSQvaTtmb3IoY29uc3QgayBvZiBbJ2FjYycsJ3cxJywndzInLCdyYWlsJ10paWYoIWNvbC50ZXN0KHBba10pKXBba109',
'REVGW2tdOwogIHAuZm9udD1NYXRoLm1heCg4MCxNYXRoLm1pbigxMzAsK3AuZm9udHx8MTAwKSk7cC5yYWRpdXM9TWF0aC5tYXgoMCxNYXRoLm1pbigyNiwr',
'cC5yYWRpdXN8fDApKTtwLnZlaWw9TWF0aC5tYXgoMCxNYXRoLm1pbig3MCwrcC52ZWlsfHwwKSk7cC5jbz1NYXRoLm1heCg1NSxNYXRoLm1pbigxMDAsK3Au',
'Y298fDg0KSk7CiAgaWYoIVsnYXV0bycsJ2xpZ2h0JywnZGFyayddLmluY2x1ZGVzKHAubW9kZSkpcC5tb2RlPSdhdXRvJztpZighWydzY2VuZScsJ3Bob3Rv',
'Jywnbm9uZSddLmluY2x1ZGVzKHAuYmcpKXAuYmc9J3NjZW5lJztpZighWydzY2VuZScsJ3Bob3RvJ10uaW5jbHVkZXMocC5iZ1ByZXYpKXAuYmdQcmV2PSdz',
'Y2VuZSc7CiAgcC5oaWRlUGc9KHAuaGlkZVBnfHxbXSkuZmlsdGVyKHg9PnR5cGVvZiB4PT09J3N0cmluZycmJnghPT0nc2V0dGluZ3MnKTtwLm9yZGVyPShw',
'Lm9yZGVyfHxbXSkuZmlsdGVyKHg9PnR5cGVvZiB4PT09J3N0cmluZycpO3AuaGlkZVc9KHAuaGlkZVd8fFtdKS5maWx0ZXIoeD0+dHlwZW9mIHg9PT0nc3Ry',
'aW5nJyk7CiAgY29uc3QgdD17fTtpZihwLnRleHRzJiZ0eXBlb2YgcC50ZXh0cz09PSdvYmplY3QnKWZvcihjb25zdCBbayx2XSBvZiBPYmplY3QuZW50cmll',
'cyhwLnRleHRzKSlpZih0eXBlb2Ygdj09PSdzdHJpbmcnJiZrJiZ2KXRbay5zbGljZSgwLDIwMCldPXYuc2xpY2UoMCwyMDApO3AudGV4dHM9dH0KICByZXR1',
'cm4gcH07CmNvbnN0IGx1bT1oPT57Y29uc3Qgbj1wYXJzZUludChoLnNsaWNlKDEpLDE2KSxyPW4+PjE2JjI1NSxnPW4+PjgmMjU1LGI9biYyNTU7cmV0dXJu',
'KC4yMTI2KnIrLjcxNTIqZysuMDcyMipiKS8yNTV9OwpsZXQgc3Q9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnc3R5bGUnKTtzdC5pZD0nYmJwLWNzcyc7ZG9j',
'dW1lbnQuaGVhZC5hcHBlbmRDaGlsZChzdCk7CmZ1bmN0aW9uIGFwcGx5Q3NzKCl7CiAgUi5zdHlsZS5zZXRQcm9wZXJ0eSgnLS1hY2MnLFAuYWNjKTtSLnN0',
'eWxlLnNldFByb3BlcnR5KCctLWFjY2ZnJyxsdW0oUC5hY2MpPi41NT8nIzI0MWEwMCc6JyNmZmZmZmYnKTtSLnN0eWxlLnNldFByb3BlcnR5KCctLXcxJyxQ',
'LncxKTtSLnN0eWxlLnNldFByb3BlcnR5KCctLXcyJyxQLncyKTtSLnN0eWxlLnNldFByb3BlcnR5KCctLXJhaWwnLFAucmFpbCk7CiAgUi5zdHlsZS5zZXRQ',
'cm9wZXJ0eSgnLS1jbycsUC5jbysnJScpO1Iuc3R5bGUuc2V0UHJvcGVydHkoJy0tdjEnLChQLnZlaWwqLjMpLnRvRml4ZWQoMCkrJyUnKTtSLnN0eWxlLnNl',
'dFByb3BlcnR5KCctLXYyJyxQLnZlaWwrJyUnKTsKICBpZihQLm1vZGU9PT0nYXV0bycpUi5yZW1vdmVBdHRyaWJ1dGUoJ2RhdGEtdGhlbWUnKTtlbHNlIFIu',
'c2V0QXR0cmlidXRlKCdkYXRhLXRoZW1lJyxQLm1vZGUpOwogIGxldCBjPScuYXBwLGRpYWxvZ3t6b29tOicrKFAuZm9udC8xMDApKyd9LmNhcmQsLmJ0bixp',
'bnB1dCxzZWxlY3QsLnBhcGVyLGRpYWxvZ3tib3JkZXItcmFkaXVzOicrUC5yYWRpdXMrJ3B4fW5hdiBidXR0b257Ym9yZGVyLXJhZGl1czonK01hdGgubWF4',
'KDQsUC5yYWRpdXMtNCkrJ3B4fSc7CiAgaWYoUC5kZW5zZSljKz0ndGgsdGR7cGFkZGluZzo0cHggOHB4fS5jYXJke3BhZGRpbmc6MTFweH0uZ3JpZHtnYXA6',
'OXB4O21hcmdpbi1ib3R0b206OXB4fW1haW57cGFkZGluZy10b3A6MTJweH0nOwogIGZvcihjb25zdCB3IG9mIFAuaGlkZVcpYys9J1tkYXRhLXc9Iicrdy5y',
'ZXBsYWNlKC9bXmEtel0vZywnJykrJyJde2Rpc3BsYXk6bm9uZSFpbXBvcnRhbnR9JzsKICBjKz0nYm9keS5iYnAtZWRpdCBuYXYgKjpob3Zlcixib2R5LmJi',
'cC1lZGl0ICN2aWV3ICo6aG92ZXJ7b3V0bGluZToxcHggZGFzaGVkIHZhcigtLWFjYyk7b3V0bGluZS1vZmZzZXQ6MXB4O2N1cnNvcjp0ZXh0fS5iYnAtb3Z7',
'cG9zaXRpb246Zml4ZWQ7aW5zZXQ6MDt6LWluZGV4Ojk5OTk4O2JhY2tncm91bmQ6IzAwMDc7ZGlzcGxheTpncmlkO3BsYWNlLWl0ZW1zOmNlbnRlcjtwYWRk',
'aW5nOjE2cHh9LmJicC1vdiBmb3Jte2JhY2tncm91bmQ6dmFyKC0tY2FyZCk7Y29sb3I6dmFyKC0tZmcpO2JvcmRlci1yYWRpdXM6MTRweDtwYWRkaW5nOjE2',
'cHg7d2lkdGg6bWluKDQyMHB4LDEwMCUpO2Rpc3BsYXk6Z3JpZDtnYXA6MTBweH0uYmJwLWJhcntwb3NpdGlvbjpmaXhlZDt0b3A6OHB4O2xlZnQ6NTAlO3Ry',
'YW5zZm9ybTp0cmFuc2xhdGVYKC01MCUpO3otaW5kZXg6OTk5OTc7YmFja2dyb3VuZDp2YXIoLS1hY2MpO2NvbG9yOnZhcigtLWFjY2ZnKTtwYWRkaW5nOjhw',
'eCAxNHB4O2JvcmRlci1yYWRpdXM6MTJweDtmb250LXdlaWdodDo3MDA7ZGlzcGxheTpmbGV4O2dhcDoxMHB4O2FsaWduLWl0ZW1zOmNlbnRlcjtib3gtc2hh',
'ZG93OjAgNHB4IDE4cHggIzAwMDV9JzsKICBjKz0nI3ByZWZzIGgze21hcmdpbjoxNnB4IDAgNnB4O2ZvbnQtc2l6ZToxNHB4fSNwcmVmcyAuc3d7ZGlzcGxh',
'eTpmbGV4O2dhcDoxMHB4O2ZsZXgtd3JhcDp3cmFwO2FsaWduLWl0ZW1zOmVuZH0jcHJlZnMgaW5wdXRbdHlwZT1jb2xvcl17cGFkZGluZzoycHg7aGVpZ2h0',
'OjM4cHg7d2lkdGg6NjRweH0jcHJlZnMgaW5wdXRbdHlwZT1yYW5nZV17cGFkZGluZzowfSNwcmVmcyAucGg0e2Rpc3BsYXk6Z3JpZDtncmlkLXRlbXBsYXRl',
'LWNvbHVtbnM6cmVwZWF0KGF1dG8tZmlsbCxtaW5tYXgoMTUwcHgsMWZyKSk7Z2FwOjEwcHh9I3ByZWZzIC5waDQ+ZGl2e2JhY2tncm91bmQ6dmFyKC0tc29m',
'dCk7Ym9yZGVyLXJhZGl1czoxMHB4O3BhZGRpbmc6OHB4O2Rpc3BsYXk6Z3JpZDtnYXA6NnB4fSNwcmVmcyAucGg0IGltZ3t3aWR0aDoxMDAlO2hlaWdodDo4',
'MHB4O29iamVjdC1maXQ6Y292ZXI7Ym9yZGVyLXJhZGl1czo2cHh9I3ByZWZzIC5waDQgLm5ve2hlaWdodDo4MHB4O2Rpc3BsYXk6Z3JpZDtwbGFjZS1pdGVt',
'czpjZW50ZXI7Y29sb3I6dmFyKC0tbXV0KTtib3JkZXI6MXB4IGRhc2hlZCB2YXIoLS1saW5lKTtib3JkZXItcmFkaXVzOjZweH0jcHJlZnMgLnBnbCBsaXth',
'bGlnbi1pdGVtczpjZW50ZXJ9I3ByZWZzIC5jaGt7ZGlzcGxheTpmbGV4O2dhcDo4cHg7YWxpZ24taXRlbXM6Y2VudGVyO2ZvbnQtd2VpZ2h0OjYwMDtjb2xv',
'cjp2YXIoLS1mZyk7Zm9udC1zaXplOjEzcHh9I3ByZWZzIC5jaGsgaW5wdXR7d2lkdGg6YXV0b30nOwogIHN0LnRleHRDb250ZW50PWM7CiAgY29uc3QgaGFz',
'UGg9T2JqZWN0LmtleXMocGhvdG9zKS5sZW5ndGg+MDsKICBkb2N1bWVudC5ib2R5LmNsYXNzTGlzdC50b2dnbGUoJ3NreScsUC5iZyE9PSdub25lJyk7ZG9j',
'dW1lbnQuYm9keS5jbGFzc0xpc3QudG9nZ2xlKCdiZ3Bob3RvJyxQLmJnPT09J3Bob3RvJyYmaGFzUGgpOwogIHBpY2tQaG90bygpOwp9Ci8qIC0tLS0gdGV4',
'dCBvdmVycmlkZXMgLS0tLSAqLwpjb25zdCBza2lwPW49Pntmb3IobGV0IGU9bi5wYXJlbnRFbGVtZW50O2U7ZT1lLnBhcmVudEVsZW1lbnQpe2NvbnN0IHQ9',
'ZS50YWdOYW1lO2lmKHQ9PT0nU0NSSVBUJ3x8dD09PSdTVFlMRSd8fHQ9PT0nVEVYVEFSRUEnfHxlLmlkPT09J3NreSd8fGUuY2xhc3NMaXN0Py5jb250YWlu',
'cygnYmJwLW92Jyl8fGUuY2xhc3NMaXN0Py5jb250YWlucygnYmJwLWJhcicpKXJldHVybiB0cnVlfXJldHVybiBmYWxzZX07CmZ1bmN0aW9uIG92Tm9kZShu',
'KXtpZihuLm5vZGVUeXBlPT09Myl7Y29uc3Qgdj1uLm5vZGVWYWx1ZSx0PXYudHJpbSgpO2lmKHQmJlAudGV4dHNbdF0hPT11bmRlZmluZWQmJiFza2lwKG4p',
'KXtjb25zdCBudj12LnJlcGxhY2UodCwoKT0+UC50ZXh0c1t0XSk7aWYobnYhPT12KW4ubm9kZVZhbHVlPW52fXJldHVybn0KICBpZihuLm5vZGVUeXBlIT09',
'MXx8bi50YWdOYW1lPT09J1NDUklQVCd8fG4udGFnTmFtZT09PSdTVFlMRSd8fG4udGFnTmFtZT09PSdURVhUQVJFQSd8fG4uaWQ9PT0nc2t5JylyZXR1cm47',
'bi5jaGlsZE5vZGVzLmZvckVhY2gob3ZOb2RlKX0KZnVuY3Rpb24gb3ZBbGwoKXtpZihPYmplY3Qua2V5cyhQLnRleHRzKS5sZW5ndGgpb3ZOb2RlKGRvY3Vt',
'ZW50LmJvZHkpfQpuZXcgTXV0YXRpb25PYnNlcnZlcihsPT57aWYoIU9iamVjdC5rZXlzKFAudGV4dHMpLmxlbmd0aClyZXR1cm47Zm9yKGNvbnN0IG0gb2Yg',
'bCl7aWYobS50eXBlPT09J2NoYXJhY3RlckRhdGEnKW92Tm9kZShtLnRhcmdldCk7ZWxzZSBtLmFkZGVkTm9kZXMuZm9yRWFjaChvdk5vZGUpfX0pLm9ic2Vy',
'dmUoZG9jdW1lbnQuYm9keSx7Y2hpbGRMaXN0OnRydWUsc3VidHJlZTp0cnVlLGNoYXJhY3RlckRhdGE6dHJ1ZX0pOwovKiAtLS0tIHN0b3JhZ2UgLS0tLSAq',
'LwpmdW5jdGlvbiBsb2NhbCgpe3RyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbSgnYmItcHJlZnMnLEpTT04uc3RyaW5naWZ5KFApKX1jYXRjaChlKXt9fQpmdW5j',
'dGlvbiBzYXZlKCl7bG9jYWwoKTtwZW5kPXRydWU7Y2xlYXJUaW1lb3V0KHRpbWVyKTt0aW1lcj1zZXRUaW1lb3V0KGFzeW5jKCk9Pnt0cnl7YXdhaXQgd2lu',
'ZG93LkJCSD8uc2F2ZUJyYW5kKEpTT04uc3RyaW5naWZ5KFApKX1jYXRjaChlKXt9cGVuZD1mYWxzZX0sNzAwKX0KZnVuY3Rpb24gbG9hZCgpe2lmKHBlbmQp',
'cmV0dXJuO2xldCBvPW51bGw7Y29uc3Qgcz13aW5kb3cuX19wcmVmcztpZihzKXt0cnl7bz1KU09OLnBhcnNlKHMpfWNhdGNoKGUpe319ZWxzZXt0cnl7bz1K',
'U09OLnBhcnNlKGxvY2FsU3RvcmFnZS5nZXRJdGVtKCdiYi1wcmVmcycpfHwnbnVsbCcpfWNhdGNoKGUpe319CiAgaWYoIW8pcmV0dXJuO2NvbnN0IG49SlNP',
'Ti5zdHJpbmdpZnkoY2xlYW4obykpO2lmKG49PT1KU09OLnN0cmluZ2lmeShQKSlyZXR1cm47UD1jbGVhbihvKTtsb2NhbCgpO2FwcGx5Q3NzKCk7ZG9jdW1l',
'bnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQoJ2JicC1zb2Z0JykpfQovKiAtLS0tIHBob3RvcyAocGVyIGRldmljZSwgSW5kZXhlZERCKSAtLS0tICovCmNv',
'bnN0IGlkYj0oKT0+bmV3IFByb21pc2UoKG9rLG5vKT0+e3RyeXtjb25zdCByPWluZGV4ZWREQi5vcGVuKCdiYi1iZycsMSk7ci5vbnVwZ3JhZGVuZWVkZWQ9',
'KCk9PnIucmVzdWx0LmNyZWF0ZU9iamVjdFN0b3JlKCdwJyk7ci5vbnN1Y2Nlc3M9KCk9Pm9rKHIucmVzdWx0KTtyLm9uZXJyb3I9KCk9Pm5vKHIuZXJyb3Ip',
'fWNhdGNoKGUpe25vKGUpfX0pOwpjb25zdCBpZGJPcD1hc3luYyhtLGssdik9Pntjb25zdCBkPWF3YWl0IGlkYigpO3JldHVybiBuZXcgUHJvbWlzZSgob2ss',
'bm8pPT57Y29uc3QgdD1kLnRyYW5zYWN0aW9uKCdwJyxtPT09J2dldCc/J3JlYWRvbmx5JzoncmVhZHdyaXRlJykscz10Lm9iamVjdFN0b3JlKCdwJykscT1t',
'PT09J2dldCc/cy5nZXQoayk6bT09PSdwdXQnP3MucHV0KHYsayk6cy5kZWxldGUoayk7cS5vbnN1Y2Nlc3M9KCk9Pm9rKHEucmVzdWx0KTt0Lm9uZXJyb3I9',
'KCk9Pm5vKHQuZXJyb3IpfSl9Owphc3luYyBmdW5jdGlvbiBsb2FkUGhvdG9zKCl7Zm9yKGNvbnN0IFtrXSBvZiBTTE9UUyl7dHJ5e2NvbnN0IGI9YXdhaXQg',
'aWRiT3AoJ2dldCcsayk7aWYoYil7cGhvdG9zW2tdPWI7dXJsc1trXT1VUkwuY3JlYXRlT2JqZWN0VVJMKGIpfX1jYXRjaChlKXt9fW1vdW50UGgoKTthcHBs',
'eUNzcygpfQpmdW5jdGlvbiBtb3VudFBoKCl7Y29uc3Qgc2t5PXdpbmRvdy5fX3NreTtpZighc2t5KXJldHVybjtmb3IoY29uc3QgW2tdIG9mIFNMT1RTKXts',
'ZXQgZD1za3kucXVlcnlTZWxlY3RvcignLnBoW2RhdGEtcz0iJytrKyciXScpO2lmKHBob3Rvc1trXSl7aWYoIWQpe2Q9ZG9jdW1lbnQuY3JlYXRlRWxlbWVu',
'dCgnZGl2Jyk7ZC5jbGFzc05hbWU9J3BoJztkLmRhdGFzZXQucz1rO3NreS5pbnNlcnRCZWZvcmUoZCxza3kuZmlyc3RDaGlsZC5uZXh0U2libGluZyl9ZC5z',
'dHlsZS5iYWNrZ3JvdW5kSW1hZ2U9J3VybCgnK3VybHNba10rJyknfWVsc2UgaWYoZClkLnJlbW92ZSgpfX0KZnVuY3Rpb24gc2xvdE5vdygpe2NvbnN0IHQ9',
'bmV3IERhdGUoKSxoPXQuZ2V0SG91cnMoKSt0LmdldE1pbnV0ZXMoKS82MDtyZXR1cm4gaD49NSYmaDw4PydkYXduJzpoPj04JiZoPDE2LjU/J2RheSc6aD49',
'MTYuNSYmaDwxOT8nZHVzayc6J25pZ2h0J30KY29uc3QgUFJFRj17ZGF3bjpbJ2Rhd24nLCdkYXknLCdkdXNrJywnbmlnaHQnXSxkYXk6WydkYXknLCdkYXdu',
'JywnZHVzaycsJ25pZ2h0J10sZHVzazpbJ2R1c2snLCdkYXknLCdkYXduJywnbmlnaHQnXSxuaWdodDpbJ25pZ2h0JywnZHVzaycsJ2Rhd24nLCdkYXknXX07',
'CmZ1bmN0aW9uIHBpY2tQaG90bygpe2NvbnN0IHNreT13aW5kb3cuX19za3k7aWYoIXNreSlyZXR1cm47Y29uc3QgdXNlPVBSRUZbc2xvdE5vdygpXS5maW5k',
'KGs9PnBob3Rvc1trXSk7c2t5LnF1ZXJ5U2VsZWN0b3JBbGwoJy5waCcpLmZvckVhY2goZD0+ZC5jbGFzc0xpc3QudG9nZ2xlKCdvbicsZC5kYXRhc2V0LnM9',
'PT11c2UmJlAuYmc9PT0ncGhvdG8nKSl9CnNldEludGVydmFsKHBpY2tQaG90byw2MDAwMCk7CmZ1bmN0aW9uIHNocmluayhmaWxlKXtyZXR1cm4gbmV3IFBy',
'b21pc2UoKG9rLG5vKT0+e2NvbnN0IHU9VVJMLmNyZWF0ZU9iamVjdFVSTChmaWxlKSxpPW5ldyBJbWFnZSgpO2kub25sb2FkPSgpPT57Y29uc3Qgaz1NYXRo',
'Lm1pbigxLDE5MjAvTWF0aC5tYXgoaS53aWR0aCxpLmhlaWdodCkpLGM9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnY2FudmFzJyk7Yy53aWR0aD1NYXRoLnJv',
'dW5kKGkud2lkdGgqayk7Yy5oZWlnaHQ9TWF0aC5yb3VuZChpLmhlaWdodCprKTtjLmdldENvbnRleHQoJzJkJykuZHJhd0ltYWdlKGksMCwwLGMud2lkdGgs',
'Yy5oZWlnaHQpO1VSTC5yZXZva2VPYmplY3RVUkwodSk7Yy50b0Jsb2IoYj0+Yj9vayhiKTpubygpLCdpbWFnZS9qcGVnJywuODIpfTtpLm9uZXJyb3I9KCk9',
'PntVUkwucmV2b2tlT2JqZWN0VVJMKHUpO25vKCl9O2kuc3JjPXV9KX0KLyogLS0tLSBwYWdlcyAtLS0tICovCndpbmRvdy5CQlA9e2xvYWQsCiAgcGFnZXMo',
'YWxsKXtsZXQgbD1hbGwuc2xpY2UoKTtpZihQLm9yZGVyLmxlbmd0aClsLnNvcnQoKGEsYik9Pntjb25zdCB4PVAub3JkZXIuaW5kZXhPZihhWzBdKSx5PVAu',
'b3JkZXIuaW5kZXhPZihiWzBdKTtyZXR1cm4oeDwwPzk5OngpLSh5PDA/OTk6eSl9KTtsPWwuZmlsdGVyKHA9PnBbMF09PT0nc2V0dGluZ3MnfHwhUC5oaWRl',
'UGcuaW5jbHVkZXMocFswXSkpO3JldHVybiB3aW5kb3cuQkJVP0JCVS5wYWdlcyhsKTpsfSwKICBodG1sKCl7cmV0dXJuICc8ZGl2IGNsYXNzPSJjYXJkIiBp',
'ZD0icHJlZnMiIHN0eWxlPSJtYXgtd2lkdGg6ODYwcHg7bWFyZ2luLWJvdHRvbToxNHB4Ij4nK2lubmVyKCkrJzwvZGl2Pid9fTsKd2luZG93LnRvZ2dsZVNr',
'eT0oKT0+e2lmKFAuYmc9PT0nbm9uZScpe1AuYmc9UC5iZ1ByZXZ8fCdzY2VuZSd9ZWxzZXtQLmJnUHJldj1QLmJnO1AuYmc9J25vbmUnfWFwcGx5Q3NzKCk7',
'c2F2ZSgpO3JlZHJhdygpfTsKZnVuY3Rpb24gcGFnZXNBbGwoKXtyZXR1cm4gd2luZG93LkJCSD9CQkgucGFnZXMoKTpbXX0KZnVuY3Rpb24gaW5uZXIoKXsK',
'ICBjb25zdCBCPShhLHYsdCxjdXIpPT5gPGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4gJHtjdXI9PT12Pydvbic6Jyd9IiBkYXRhLXBhPSIke2F9',
'IiBkYXRhLXY9IiR7dn0iPiR7dH08L2J1dHRvbj5gOwogIGNvbnN0IGNvbD0oayx0KT0+YDxsYWJlbD4ke3R9PGlucHV0IHR5cGU9ImNvbG9yIiBkYXRhLXA9',
'IiR7a30iIHZhbHVlPSIke1Bba119Ij48L2xhYmVsPmA7CiAgY29uc3Qgcm5nPShrLHQsbW4sbXgsdSk9PmA8bGFiZWw+JHt0fTogPGIgaWQ9InB2LSR7a30i',
'PiR7UFtrXX0ke3V9PC9iPjxpbnB1dCB0eXBlPSJyYW5nZSIgZGF0YS1wPSIke2t9IiBtaW49IiR7bW59IiBtYXg9IiR7bXh9IiB2YWx1ZT0iJHtQW2tdfSI+',
'PC9sYWJlbD5gOwogIGNvbnN0IHBnPXBhZ2VzQWxsKCksb3JkPXBnLnNsaWNlKCkuc29ydCgoYSxiKT0+e2NvbnN0IHg9UC5vcmRlci5pbmRleE9mKGFbMF0p',
'LHk9UC5vcmRlci5pbmRleE9mKGJbMF0pO3JldHVybih4PDA/OTk6eCktKHk8MD85OTp5KX0pOwogIGNvbnN0IGhhc1A9T2JqZWN0LmtleXMocGhvdG9zKS5s',
'ZW5ndGg+MDsKICByZXR1cm4gYDxoMj7Yqtiu2LXZiti1INin2YTZiNin2KzZh9ipPC9oMj48cCBjbGFzcz0ibXV0Ij7Yo9mKINiq2LrZitmK2LEg2KjZitiq',
'2LfYqNmCINmB2YjYsdmL2Kcg2YjYqNmK2KrYrdmB2Lgg2YXYuSDYpdi52K/Yp9iv2KfYqtmDLiDYp9mE2LXZiNixINio2KrYqtit2YHYuCDYudmE2Ykg2KfZ',
'hNis2YfYp9iyINiv2Ycg2KjYsy48L3A+CjxoMz7Yp9mE2YXYuNmH2LE8L2gzPjxkaXYgY2xhc3M9InN3Ij4ke0IoJ21vZGUnLCdhdXRvJywn2KrZhNmC2KfY',
'ptmKJyxQLm1vZGUpfSR7QignbW9kZScsJ2xpZ2h0Jywn2YHYp9iq2K0nLFAubW9kZSl9JHtCKCdtb2RlJywnZGFyaycsJ9iv2KfZg9mGJyxQLm1vZGUpfTxz',
'cGFuIHN0eWxlPSJmbGV4OjEiPjwvc3Bhbj4ke0IoJ2RlbnNlJywnMCcsJ9mF2LHZititJyxQLmRlbnNlPycxJzonMCcpfSR7QignZGVuc2UnLCcxJywn2YXY',
'tti62YjYtycsUC5kZW5zZT8nMSc6JzAnKX08L2Rpdj4KPGRpdiBjbGFzcz0ic3ciIHN0eWxlPSJtYXJnaW4tdG9wOjhweCI+JHtjb2woJ2FjYycsJ9mE2YjZ',
'hiDYp9mE2KrZhdmK2YrYsiDZiNin2YTYo9iy2LHYp9ixJyl9JHtjb2woJ3cxJywn2YTZiNmGINin2YTZhdiu2LLZhiDYp9mE2KPZiNmEJyl9JHtjb2woJ3cy',
'Jywn2YTZiNmGINin2YTZhdiu2LLZhiDYp9mE2KrYp9mG2YonKX0ke2NvbCgncmFpbCcsJ9mE2YjZhiDYp9mE2YLYp9mK2YXYqSDYp9mE2KzYp9mG2KjZitip',
'Jyl9PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4iIGRhdGEtcGE9ImNvbG9ycyI+2KfZhNij2YTZiNin2YYg2KfZhNij2LXZhNmK2Kk8L2J1dHRv',
'bj48L2Rpdj4KPGRpdiBjbGFzcz0iZm9ybSIgc3R5bGU9Im1hcmdpbi10b3A6OHB4Ij4ke3JuZygnZm9udCcsJ9it2KzZhSDYp9mE2K7YtyDZiNin2YTYudmG',
'2KfYtdixJyw4MCwxMzAsJyUnKX0ke3JuZygncmFkaXVzJywn2KfYs9iq2K/Yp9ix2Kkg2KfZhNiy2YjYp9mK2KcnLDAsMjYsJ3B4Jyl9PC9kaXY+CjxoMz7Y',
'p9mE2K7ZhNmB2YrYqTwvaDM+PGRpdiBjbGFzcz0ic3ciPiR7QignYmcnLCdzY2VuZScsJ9ix2LPZhSDZhdiq2K3YsdmDICjYtNmF2LMg2KrYtNix2YIg2YjY',
'qti62LHYqCknLFAuYmcpfSR7QignYmcnLCdwaG90bycsJ9i12YjYsSDYrdmC2YrZgtmK2KknLFAuYmcpfSR7QignYmcnLCdub25lJywn2KjYr9mI2YYg2K7Z',
'hNmB2YrYqScsUC5iZyl9PC9kaXY+CjxkaXYgY2xhc3M9ImZvcm0iIHN0eWxlPSJtYXJnaW4tdG9wOjhweCI+JHtybmcoJ3ZlaWwnLCfYqti62LfZitipINin',
'2YTYrtmE2YHZitipICjZhNmE2YjYttmI2K0pJywwLDcwLCclJyl9JHtybmcoJ2NvJywn2LnYqtin2YXYqSDYp9mE2YPYsdmI2KonLDU1LDEwMCwnJScpfTwv',
'ZGl2Pgo8cCBjbGFzcz0ibXV0IiBzdHlsZT0ibWFyZ2luOjhweCAwIDRweCI+2LXZiNixINit2YLZitmC2YrYqSDZhNmF2K3Yt9iq2YM6INin2YTYtdmI2LEg',
'2KjYqtiq2KjYr9mEINmE2YjYrdiv2YfYpyDYrdiz2Kgg2LPYp9i52Kkg2KfZhNis2YfYp9iyLiDZhNmIINix2YHYudiq2Yog2LXZiNix2Kkg2YjYp9it2K/Y',
'qSDYqNizINmH2KrZgdi22YQg2KvYp9io2KrYqS4gJHtQLmJnPT09J3Bob3RvJyYmIWhhc1A/JzxiIHN0eWxlPSJjb2xvcjp2YXIoLS1iYWQpIj7Yp9ix2YHY',
'udmKINi12YjYsdipINmI2KfYrdiv2Kkg2LnZhNmJINin2YTYo9mC2YQg2LnYtNin2YYg2KrYuNmH2LEuPC9iPic6Jyd9PC9wPgo8ZGl2IGNsYXNzPSJwaDQi',
'PiR7U0xPVFMubWFwKChbayx0XSk9PmA8ZGl2PjxiPiR7dH08L2I+JHtwaG90b3Nba10/YDxpbWcgc3JjPSIke3VybHNba119IiBhbHQ9IiI+YDonPGRpdiBj',
'bGFzcz0ibm8iPtmE2Kcg2KrZiNis2K8g2LXZiNix2Kk8L2Rpdj4nfTxsYWJlbCBjbGFzcz0iYnRuIiBzdHlsZT0idGV4dC1hbGlnbjpjZW50ZXIiPiR7cGhv',
'dG9zW2tdPyfYqti62YrZitixJzon2LHZgdi5INi12YjYsdipJ308aW5wdXQgdHlwZT0iZmlsZSIgYWNjZXB0PSJpbWFnZS8qIiBkYXRhLXNsb3Q9IiR7a30i',
'IGhpZGRlbj48L2xhYmVsPiR7cGhvdG9zW2tdP2A8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBiYWQiIGRhdGEtcGE9ImRlbHBoIiBkYXRhLXY9',
'IiR7a30iPtit2LDZgTwvYnV0dG9uPmA6Jyd9PC9kaXY+YCkuam9pbignJyl9PC9kaXY+CjxoMz7Yp9mE2YLYp9mK2YXYqSDYp9mE2KzYp9mG2KjZitipPC9o',
'Mz48dWwgY2xhc3M9Imxpc3QgcGdsIj4ke29yZC5tYXAoKFtrLHRdLGkpPT5gPGxpPjxsYWJlbCBjbGFzcz0iY2hrIj48aW5wdXQgdHlwZT0iY2hlY2tib3gi',
'IGRhdGEtcGc9IiR7a30iICR7UC5oaWRlUGcuaW5jbHVkZXMoayk/Jyc6J2NoZWNrZWQnfSAke2s9PT0nc2V0dGluZ3MnPydkaXNhYmxlZCc6Jyd9PiAke3R9',
'PC9sYWJlbD48c3Bhbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS1wYT0idXAiIGRhdGEtdj0iJHtrfSIgJHtpPycnOidkaXNhYmxl',
'ZCd9PuKWsjwvYnV0dG9uPiA8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS1wYT0iZG4iIGRhdGEtdj0iJHtrfSIgJHtpPG9yZC5sZW5n',
'dGgtMT8nJzonZGlzYWJsZWQnfT7ilrw8L2J1dHRvbj48L3NwYW4+PC9saT5gKS5qb2luKCcnKX08L3VsPgo8aDM+2LnZhtin2LXYsSDZhNmI2K3YqSDYp9mE',
'2KrYrdmD2YU8L2gzPjxkaXYgY2xhc3M9InN3Ij4ke1dJREcubWFwKChbayx0XSk9PmA8bGFiZWwgY2xhc3M9ImNoayI+PGlucHV0IHR5cGU9ImNoZWNrYm94',
'IiBkYXRhLXc9IiR7a30iICR7UC5oaWRlVy5pbmNsdWRlcyhrKT8nJzonY2hlY2tlZCd9PiAke3R9PC9sYWJlbD5gKS5qb2luKCcnKX08L2Rpdj4KPGgzPtiq',
'2LnYr9mK2YQg2KPZiiDZg9mE2YXYqSDZgdmKINin2YTYqNix2YbYp9mF2Kw8L2gzPjxwIGNsYXNzPSJtdXQiIHN0eWxlPSJtYXJnaW46MCAwIDZweCI+2KfY',
'tti62LfZiiAi2YjYtti5INiq2LnYr9mK2YQg2KfZhNmG2LXZiNi1IiDZiNio2LnYr9mK2YYg2KfYtti62LfZiiDYudmE2Ykg2KPZiiDZg9mE2YXYqSDYo9mI',
'INi52YbZiNin2YYg2KPZiCDYstix2KfYsSDZiNi62YrZkdix2YrZhy4g2KfZhNiq2LrZitmK2LEg2KjZiti42YfYsSDZgdmKINin2YTYtNin2LTYqSDZg9mE',
'2YfYpy48L3A+CjxkaXYgY2xhc3M9InN3Ij48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biBwcmkiIGRhdGEtcGE9ImVkaXQiPtmI2LbYuSDYqti5',
'2K/ZitmEINin2YTZhti12YjYtTwvYnV0dG9uPjwvZGl2Pgo8dWwgY2xhc3M9Imxpc3QiIHN0eWxlPSJtYXJnaW4tdG9wOjhweCI+JHtPYmplY3QuZW50cmll',
'cyhQLnRleHRzKS5tYXAoKFtrLHZdKT0+YDxsaT48c3Bhbj48YmRpPiR7ZXNjKGspfTwvYmRpPiDihpAgPGI+PGJkaT4ke2VzYyh2KX08L2JkaT48L2I+PC9z',
'cGFuPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iYnRuIGJhZCIgZGF0YS1wYT0iZGVsdHh0IiBkYXRhLXY9IiR7ZXNjKGspfSI+2KfYs9iq2LHYrNin',
'2Lk8L2J1dHRvbj48L2xpPmApLmpvaW4oJycpfHwnPGxpIGNsYXNzPSJtdXQiPtmE2Kcg2KrZiNis2K8g2KrYudiv2YrZhNin2Kog2LnZhNmJINin2YTZhti1',
'2YjYtTwvbGk+J308L3VsPgo8ZGl2IGNsYXNzPSJzdyIgc3R5bGU9Im1hcmdpbi10b3A6MTJweCI+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4g',
'YmFkIiBkYXRhLXBhPSJyZXNldGFsbCI+2KXYudin2K/YqSDYttio2Lcg2YPZhCDYp9mE2KrYrti12YrYtTwvYnV0dG9uPjwvZGl2PmB9CmZ1bmN0aW9uIHJl',
'ZHJhdygpe2NvbnN0IGU9ZG9jdW1lbnQuZ2V0RWxlbWVudEJ5SWQoJ3ByZWZzJyk7aWYoZSllLmlubmVySFRNTD1pbm5lcigpfQpmdW5jdGlvbiBjaGFuZ2Vk',
'U3RydWN0KCl7YXBwbHlDc3MoKTtzYXZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQoJ2JicCcpKX0KZG9jdW1lbnQuYWRkRXZlbnRMaXN0',
'ZW5lcignaW5wdXQnLGU9Pntjb25zdCB0PWUudGFyZ2V0O2lmKCF0LmNsb3Nlc3Q/LignI3ByZWZzJyl8fCF0LmRhdGFzZXQucClyZXR1cm47Y29uc3Qgaz10',
'LmRhdGFzZXQucDtQW2tdPXQudHlwZT09PSdyYW5nZSc/K3QudmFsdWU6dC52YWx1ZTtjb25zdCBvPWRvY3VtZW50LmdldEVsZW1lbnRCeUlkKCdwdi0nK2sp',
'O2lmKG8pby50ZXh0Q29udGVudD1QW2tdKyhrPT09J2ZvbnQnPyclJzprPT09J3JhZGl1cyc/J3B4JzonJScpO2FwcGx5Q3NzKCk7c2F2ZSgpfSk7CmRvY3Vt',
'ZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsYXN5bmMgZT0+e2NvbnN0IHQ9ZS50YXJnZXQ7aWYoIXQuY2xvc2VzdD8uKCcjcHJlZnMnKSlyZXR1cm47',
'CiAgaWYodC5kYXRhc2V0LnBnKXtjb25zdCBrPXQuZGF0YXNldC5wZztQLmhpZGVQZz1QLmhpZGVQZy5maWx0ZXIoeD0+eCE9PWspO2lmKCF0LmNoZWNrZWQp',
'UC5oaWRlUGcucHVzaChrKTtjaGFuZ2VkU3RydWN0KCk7cmV0dXJufQogIGlmKHQuZGF0YXNldC53KXtjb25zdCBrPXQuZGF0YXNldC53O1AuaGlkZVc9UC5o',
'aWRlVy5maWx0ZXIoeD0+eCE9PWspO2lmKCF0LmNoZWNrZWQpUC5oaWRlVy5wdXNoKGspO2FwcGx5Q3NzKCk7c2F2ZSgpO3JldHVybn0KICBpZih0LmRhdGFz',
'ZXQuc2xvdCYmdC5maWxlc1swXSl7Y29uc3Qgaz10LmRhdGFzZXQuc2xvdDt0cnl7Y29uc3QgYj1hd2FpdCBzaHJpbmsodC5maWxlc1swXSk7YXdhaXQgaWRi',
'T3AoJ3B1dCcsayxiKTtwaG90b3Nba109YjtpZih1cmxzW2tdKVVSTC5yZXZva2VPYmplY3RVUkwodXJsc1trXSk7dXJsc1trXT1VUkwuY3JlYXRlT2JqZWN0',
'VVJMKGIpO21vdW50UGgoKTtpZihQLmJnIT09J3Bob3RvJyl7UC5iZz0ncGhvdG8nO3NhdmUoKX1hcHBseUNzcygpO3JlZHJhdygpfWNhdGNoKHgpe3dpbmRv',
'dy5CQkg/LnRvYXN0KCfYqti52LDYsSDYrdmB2Lgg2KfZhNi12YjYsdip2Iwg2KzYsdmR2KjZiiDYtdmI2LHYqSDYqtin2YbZitipJyl9fX0pOwpkb2N1bWVu',
'dC5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsYXN5bmMgZT0+ewogIGlmKGVkaXQmJiFlLnRhcmdldC5jbG9zZXN0KCcuYmJwLW92LC5iYnAtYmFyJykpe2Uu',
'cHJldmVudERlZmF1bHQoKTtlLnN0b3BQcm9wYWdhdGlvbigpO2Uuc3RvcEltbWVkaWF0ZVByb3BhZ2F0aW9uKCk7cmV0dXJuIGVkaXRBdChlLmNsaWVudFgs',
'ZS5jbGllbnRZKX0KICBjb25zdCBiPWUudGFyZ2V0LmNsb3Nlc3Q/LignI3ByZWZzIFtkYXRhLXBhXScpO2lmKCFiKXJldHVybjtjb25zdCBhPWIuZGF0YXNl',
'dC5wYSx2PWIuZGF0YXNldC52OwogIGlmKGE9PT0nbW9kZScpe1AubW9kZT12O2FwcGx5Q3NzKCk7c2F2ZSgpO3JlZHJhdygpfQogIGVsc2UgaWYoYT09PSdk',
'ZW5zZScpe1AuZGVuc2U9dj09PScxJzthcHBseUNzcygpO3NhdmUoKTtyZWRyYXcoKX0KICBlbHNlIGlmKGE9PT0nYmcnKXtQLmJnPXY7aWYodiE9PSdub25l',
'JylQLmJnUHJldj12O2FwcGx5Q3NzKCk7c2F2ZSgpO3JlZHJhdygpfQogIGVsc2UgaWYoYT09PSdjb2xvcnMnKXtPYmplY3QuYXNzaWduKFAse2FjYzpERUYu',
'YWNjLHcxOkRFRi53MSx3MjpERUYudzIscmFpbDpERUYucmFpbH0pO2FwcGx5Q3NzKCk7c2F2ZSgpO3JlZHJhdygpfQogIGVsc2UgaWYoYT09PSdkZWxwaCcp',
'e3RyeXthd2FpdCBpZGJPcCgnZGVsJyx2KX1jYXRjaCh4KXt9ZGVsZXRlIHBob3Rvc1t2XTtpZih1cmxzW3ZdKXtVUkwucmV2b2tlT2JqZWN0VVJMKHVybHNb',
'dl0pO2RlbGV0ZSB1cmxzW3ZdfW1vdW50UGgoKTthcHBseUNzcygpO3JlZHJhdygpfQogIGVsc2UgaWYoYT09PSd1cCd8fGE9PT0nZG4nKXtjb25zdCBpZHM9',
'cGFnZXNBbGwoKS5tYXAocD0+cFswXSkuc29ydCgoeCx5KT0+e2NvbnN0IGk9UC5vcmRlci5pbmRleE9mKHgpLGo9UC5vcmRlci5pbmRleE9mKHkpO3JldHVy',
'bihpPDA/OTk6aSktKGo8MD85OTpqKX0pLGk9aWRzLmluZGV4T2Yodiksaj1hPT09J3VwJz9pLTE6aSsxO2lmKGo+PTAmJmo8aWRzLmxlbmd0aCl7W2lkc1tp',
'XSxpZHNbal1dPVtpZHNbal0saWRzW2ldXTtQLm9yZGVyPWlkcztjaGFuZ2VkU3RydWN0KCl9fQogIGVsc2UgaWYoYT09PSdlZGl0Jyl7c2V0RWRpdCh0cnVl',
'KX0KICBlbHNlIGlmKGE9PT0nZGVsdHh0Jyl7ZGVsZXRlIFAudGV4dHNbdl07c2F2ZSgpO2RvY3VtZW50LmRpc3BhdGNoRXZlbnQobmV3IEV2ZW50KCdiYnAn',
'KSl9CiAgZWxzZSBpZihhPT09J3Jlc2V0YWxsJyl7aWYoIWIuZGF0YXNldC5hcm1lZCl7Yi5kYXRhc2V0LmFybWVkPTE7Yi50ZXh0Q29udGVudD0n2KfYtti6',
'2LfZiiDYqtin2YbZiiDZhNmE2KrYo9mD2YrYryc7cmV0dXJufWNvbnN0IGJnPVAuYmc7UD1jbGVhbihudWxsKTthcHBseUNzcygpO3NhdmUoKTtkb2N1bWVu',
'dC5kaXNwYXRjaEV2ZW50KG5ldyBFdmVudCgnYmJwJykpfQp9LHRydWUpOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdiYnAnLCgpPT5zZXRUaW1lb3V0',
'KCgpPT57b3ZBbGwoKTtyZWRyYXcoKX0sMCkpOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdiYnAtc29mdCcsKCk9PnNldFRpbWVvdXQoKCk9PntvdkFs',
'bCgpO3JlZHJhdygpfSwwKSk7Ci8qIC0tLS0gY2xpY2stdG8tZWRpdCB0ZXh0IC0tLS0gKi8KZnVuY3Rpb24gc2V0RWRpdChvbil7ZWRpdD1vbjtkb2N1bWVu',
'dC5ib2R5LmNsYXNzTGlzdC50b2dnbGUoJ2JicC1lZGl0Jyxvbik7ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignLmJicC1iYXInKT8ucmVtb3ZlKCk7CiAgaWYo',
'b24pe2NvbnN0IGQ9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnZGl2Jyk7ZC5jbGFzc05hbWU9J2JicC1iYXInO2QuaW5uZXJIVE1MPSc8c3Bhbj7ZiNi22Lkg',
'2KfZhNiq2LnYr9mK2YQ6INin2LbYuti32Yog2LnZhNmJINij2Yog2YbYtSDZhNiq2LrZitmK2LHZhzwvc3Bhbj48YnV0dG9uIGNsYXNzPSJidG4iIHR5cGU9',
'ImJ1dHRvbiI+2KXZhtmH2KfYoTwvYnV0dG9uPic7ZC5xdWVyeVNlbGVjdG9yKCdidXR0b24nKS5vbmNsaWNrPWU9PntlLnN0b3BQcm9wYWdhdGlvbigpO3Nl',
'dEVkaXQoZmFsc2UpO3JlZHJhdygpfTtkb2N1bWVudC5ib2R5LmFwcGVuZENoaWxkKGQpfX0KZnVuY3Rpb24gdGV4dEF0KHgseSl7bGV0IG49bnVsbCxvPTA7',
'aWYoZG9jdW1lbnQuY2FyZXRQb3NpdGlvbkZyb21Qb2ludCl7Y29uc3QgcD1kb2N1bWVudC5jYXJldFBvc2l0aW9uRnJvbVBvaW50KHgseSk7aWYocCl7bj1w',
'Lm9mZnNldE5vZGU7bz1wLm9mZnNldH19ZWxzZSBpZihkb2N1bWVudC5jYXJldFJhbmdlRnJvbVBvaW50KXtjb25zdCByPWRvY3VtZW50LmNhcmV0UmFuZ2VG',
'cm9tUG9pbnQoeCx5KTtpZihyKXtuPXIuc3RhcnRDb250YWluZXI7bz1yLnN0YXJ0T2Zmc2V0fX0KICBpZihuJiZuLm5vZGVUeXBlPT09MyYmbi5ub2RlVmFs',
'dWUudHJpbSgpKXtjb25zdCByPWRvY3VtZW50LmNyZWF0ZVJhbmdlKCk7ci5zZWxlY3ROb2RlQ29udGVudHMobik7Y29uc3QgcnM9Wy4uLnIuZ2V0Q2xpZW50',
'UmVjdHMoKV07aWYocnMuc29tZShxPT54Pj1xLmxlZnQtNCYmeDw9cS5yaWdodCs0JiZ5Pj1xLnRvcC00JiZ5PD1xLmJvdHRvbSs0KSlyZXR1cm4gbn0KICBs',
'ZXQgZWw9ZG9jdW1lbnQuZWxlbWVudEZyb21Qb2ludCh4LHkpO2ZvcihsZXQgaz0wO2VsJiZrPDQmJmVsIT09ZG9jdW1lbnQuYm9keTtrKyssZWw9ZWwucGFy',
'ZW50RWxlbWVudCl7Y29uc3Qgdz1kb2N1bWVudC5jcmVhdGVUcmVlV2Fsa2VyKGVsLE5vZGVGaWx0ZXIuU0hPV19URVhUKTtsZXQgbTt3aGlsZShtPXcubmV4',
'dE5vZGUoKSlpZihtLm5vZGVWYWx1ZS50cmltKCkmJiFza2lwKG0pKXJldHVybiBtfXJldHVybiBudWxsfQpmdW5jdGlvbiBlZGl0QXQoeCx5KXtjb25zdCBu',
'PXRleHRBdCh4LHkpO2lmKCFufHxza2lwKG4pKXJldHVybiB3aW5kb3cuQkJIPy50b2FzdCgn2YXZgdmK2LQg2YbYtSDZh9mG2KcnKTtjb25zdCBjdXI9bi5u',
'b2RlVmFsdWUudHJpbSgpOwogIGlmKC9eW1xkXHMuLDolLytcLeKAk8K3KCldKyQvLnRlc3QoY3VyKSlyZXR1cm4gd2luZG93LkJCSD8udG9hc3QoJ9in2YTY',
'o9ix2YLYp9mFINis2KfZitipINmF2YYg2KfZhNio2YrYp9mG2KfYqiDZiNmF2LQg2KjYqtiq2LrZitixINmF2YYg2YfZhtinJyk7CiAgY29uc3Qgb3JpZz1P',
'YmplY3Qua2V5cyhQLnRleHRzKS5maW5kKGs9PlAudGV4dHNba109PT1jdXIpfHxjdXI7CiAgY29uc3Qgbz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdkaXYn',
'KTtvLmNsYXNzTmFtZT0nYmJwLW92JztvLmlubmVySFRNTD0nPGZvcm0+PGI+2KrYudiv2YrZhCDYp9mE2YbYtTwvYj48c3BhbiBjbGFzcz0ibXV0Ij7Yp9mE',
'2KPYtdmE2Yo6IDxiZGk+PC9iZGk+PC9zcGFuPjxpbnB1dCBuYW1lPSJ2IiBtYXhsZW5ndGg9IjIwMCIgcmVxdWlyZWQ+PGRpdiBjbGFzcz0icm93Ij48YnV0',
'dG9uIGNsYXNzPSJidG4gcHJpIj7YrdmB2Lg8L2J1dHRvbj48YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImJ0biIgZGF0YS1jPSIxIj7YpdmE2LrYp9ih',
'PC9idXR0b24+PGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJidG4gYmFkIiBkYXRhLXI9IjEiPtin2LPYqtix2KzYp9i5INin2YTYo9i12YTZijwvYnV0',
'dG9uPjwvZGl2PjwvZm9ybT4nOwogIG8ucXVlcnlTZWxlY3RvcignYmRpJykudGV4dENvbnRlbnQ9b3JpZztjb25zdCBmPW8ucXVlcnlTZWxlY3RvcignZm9y',
'bScpO2Yudi52YWx1ZT1jdXI7ZG9jdW1lbnQuYm9keS5hcHBlbmRDaGlsZChvKTtmLnYuZm9jdXMoKTtmLnYuc2VsZWN0KCk7CiAgby5hZGRFdmVudExpc3Rl',
'bmVyKCdjbGljaycsZXY9Pntldi5zdG9wUHJvcGFnYXRpb24oKTtpZihldi50YXJnZXQ9PT1vfHxldi50YXJnZXQuZGF0YXNldC5jKW8ucmVtb3ZlKCk7ZWxz',
'ZSBpZihldi50YXJnZXQuZGF0YXNldC5yKXtkZWxldGUgUC50ZXh0c1tvcmlnXTtvLnJlbW92ZSgpO3NhdmUoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50KG5l',
'dyBFdmVudCgnYmJwJykpfX0pOwogIGYub25zdWJtaXQ9ZXY9Pntldi5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IHY9Zi52LnZhbHVlLnRyaW0oKTtpZih2JiZ2',
'IT09b3JpZylQLnRleHRzW29yaWddPXY7ZWxzZSBkZWxldGUgUC50ZXh0c1tvcmlnXTtvLnJlbW92ZSgpO3NhdmUoKTtkb2N1bWVudC5kaXNwYXRjaEV2ZW50',
'KG5ldyBFdmVudCgnYmJwJykpfX0KLyogLS0tLSBpbml0IC0tLS0gKi8KdHJ5e1A9Y2xlYW4oSlNPTi5wYXJzZShsb2NhbFN0b3JhZ2UuZ2V0SXRlbSgnYmIt',
'cHJlZnMnKXx8J251bGwnKSl9Y2F0Y2goZSl7fQphcHBseUNzcygpO2xvYWRQaG90b3MoKTtsb2FkKCk7c2V0VGltZW91dChvdkFsbCwwKTsKfSkoKTsKPC9z',
'Y3JpcHQ+CjxzY3JpcHQ+Ci8qID09PT09IHNlcnZlci1iYWNrZWQgdXNlcnMsIHJvbGVzIGFuZCBsb2dpbiA9PT09PSAqLwooZnVuY3Rpb24oKXsKY29uc3Qg',
'JD0ocyxyPWRvY3VtZW50KT0+ci5xdWVyeVNlbGVjdG9yKHMpOwpjb25zdCBlc2M9dj0+U3RyaW5nKHY/PycnKS5yZXBsYWNlKC9bJjw+IiddL2csYz0+KHsn',
'Jic6JyZhbXA7JywnPCc6JyZsdDsnLCc+JzonJmd0OycsJyInOicmcXVvdDsnLCInIjonJiMzOTsnfVtjXSkpOwpjb25zdCBST0xFPXthZG1pbjon2YXYr9mK',
'2LEnLGtlZXBlcjon2KPZhdmK2YYg2YXYrtiy2YYnLGVsZWN0cmljYWw6J9mF2LPYqtmE2YUg2YPZh9ix2KjYp9ihJyx2aWV3ZXI6J9mF2LTYp9mH2K/YqSDZ',
'gdmC2LcnfTsKY29uc3QgVklFV19QRz1bJ2Rhc2gnLCdpdGVtcycsJ3N0b2NrJywnYmFsJywnbG9nJywncmVwJywndGNhdCcsJ2xhYmVscycsJ3ByaW50J107',
'CmxldCBtZT13aW5kb3cuV1BBcGkudXNlcigpLGdhdGVFbD1udWxsLHN0YXJ0ZWQ9ZmFsc2U7CmZ1bmN0aW9uIG92ZXJsYXkoaHRtbCl7aWYoIWdhdGVFbCl7',
'Z2F0ZUVsPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2RpdicpO2dhdGVFbC5jbGFzc05hbWU9J2JidS1nYXRlJztkb2N1bWVudC5ib2R5LmFwcGVuZENoaWxk',
'KGdhdGVFbCl9Z2F0ZUVsLmlubmVySFRNTD0nPGRpdiBjbGFzcz0iYmJ1LWJveCI+JytodG1sKyc8L2Rpdj4nO3JldHVybiBnYXRlRWx9CmZ1bmN0aW9uIHNo',
'b3dDb25maWcoZXJyb3IpewogIGNvbnN0IGVsPW92ZXJsYXkoJzxoMiBzdHlsZT0ibWFyZ2luOjAiPtix2KjYtyBXYXJlaG91c2UgUHJvINio2KfZhNi02YrY',
'qjwvaDI+PHAgY2xhc3M9Im11dCI+2KPYr9iu2YQg2LHYp9io2LcgR29vZ2xlIEFwcHMgU2NyaXB0INin2YTZhdmG2LTZiNixINmD2YAgV2ViIEFwcCDZiNmK',
'2YbYqtmH2Yog2KjZgCA8YmRpPi9leGVjPC9iZGk+LiDZhNinINmK2YjYrNivINmF2YHYqtin2K0g2YXYtNiq2LHZgy48L3A+PGZvcm0gaWQ9IndwQ29uZmln',
'Ij48bGFiZWw+2LHYp9io2LcgV2ViIEFwcDxpbnB1dCBuYW1lPSJ1cmwiIHR5cGU9InVybCIgcmVxdWlyZWQgcGxhY2Vob2xkZXI9Imh0dHBzOi8vc2NyaXB0',
'Lmdvb2dsZS5jb20vbWFjcm9zL3MvLi4uL2V4ZWMiIHZhbHVlPSInK2VzYyhXUEFwaS51cmwoKSkrJyIgc3R5bGU9ImRpcmVjdGlvbjpsdHIiPjwvbGFiZWw+',
'PGRpdiBpZD0id3BFcnIiIHN0eWxlPSJjb2xvcjp2YXIoLS1iYWQpO21pbi1oZWlnaHQ6MS40ZW0iPicrZXNjKGVycm9yfHwnJykrJzwvZGl2PjxidXR0b24g',
'Y2xhc3M9ImJ0biBwcmkiPtit2YHYuCDZiNin2YTYqtit2YLZgjwvYnV0dG9uPjwvZm9ybT4nKTsKICBlbC5xdWVyeVNlbGVjdG9yKCcjd3BDb25maWcnKS5v',
'bnN1Ym1pdD1hc3luYyBlPT57ZS5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IHVybD1lLnRhcmdldC51cmwudmFsdWUudHJpbSgpLGVycj1lbC5xdWVyeVNlbGVj',
'dG9yKCcjd3BFcnInKTtpZighL15odHRwczpcL1wvc2NyaXB0XC5nb29nbGVcLmNvbVwvbWFjcm9zXC9zXC9bXi9dK1wvZXhlYyQvLnRlc3QodXJsKSl7ZXJy',
'LnRleHRDb250ZW50PSfYp9mE2LHYp9io2Lcg2LrZitixINi12K3ZititLiDYp9iz2KrYrtiv2YUg2LHYp9io2LcgV2ViIEFwcCDYp9mE2YXZhtiq2YfZiiDY',
'qNmAIC9leGVjJztyZXR1cm59V1BBcGkuY29uZmlndXJlKHVybCk7ZXJyLnRleHRDb250ZW50PSfYrNin2LHZiiDYp9mE2KrYrdmC2YIg2YXZhiDYp9mE2KfY',
'qti12KfZhOKApic7YXdhaXQgc3RhcnQodHJ1ZSl9Owp9CmZ1bmN0aW9uIHNob3dTZXR1cChkYXRhKXsKICBjb25zdCBlbD1vdmVybGF5KCc8aDIgc3R5bGU9',
'Im1hcmdpbjowIj7Ypdi52K/Yp9ivINin2YTZhdiv2YrYsSDYp9mE2KPZiNmEINmF2LfZhNmI2Kg8L2gyPjxwPtmE2YUg2YrYqtmFINil2YbYtNin2KEg2K3Y',
's9in2Kgg2KfZhNmF2K/ZitixINin2YTYsdim2YrYs9mKINio2LnYry4g2YXZhiBHb29nbGUgU2hlZXQg2KfZgdiq2K0g2YLYp9im2YXYqSA8Yj5XYXJlaG91',
'c2UgUHJvPC9iPiDYq9mFINin2K7YqtixIDxiPtil2YbYtNin2KEg2KfZhNmF2K/ZitixINin2YTYo9mI2YQgKNmF2LHYqSDZiNin2K3Yr9ipKTwvYj4uINio',
'2LnYryDYpdmG2LTYp9ihINin2YTYrdiz2KfYqCDYp9ix2KzYuSDZh9mG2Kcg2YjYs9is2ZHZhCDYp9mE2K/YrtmI2YQuPC9wPjxwIGNsYXNzPSJtdXQiPtmE',
'2Ygg2KfZhNmC2KfYptmF2Kkg2LrZitixINi42KfZh9ix2KnYjCDYo9i52K8g2KrYrdmF2YrZhCDZhdmE2YEgR29vZ2xlIFNoZWV0INij2Ygg2KfZgdiq2K0g',
'2YXYrdix2LEgQXBwcyBTY3JpcHQg2YjYtNi62ZHZhCDYpdis2LHYp9ihINin2YTYpdi52K/Yp9ivINin2YTZhdiu2LXYtSDZhdmGINmC2KfYptmF2Kkg2KfZ',
'hNio2LHZhtin2YXYrC48L3A+PGRpdiBjbGFzcz0icm93Ij48YnV0dG9uIGNsYXNzPSJidG4gcHJpIiBpZD0id3BSZXRyeSI+2KXYudin2K/YqSDYp9mE2KrY',
'rdmC2YI8L2J1dHRvbj48YnV0dG9uIGNsYXNzPSJidG4iIGlkPSJ3cFVybCI+2KrYutmK2YrYsSDYsdin2KjYtyDYp9mE2LHYqNi3PC9idXR0b24+PC9kaXY+',
'Jyk7CiAgZWwucXVlcnlTZWxlY3RvcignI3dwUmV0cnknKS5vbmNsaWNrPSgpPT5zdGFydCh0cnVlKTtlbC5xdWVyeVNlbGVjdG9yKCcjd3BVcmwnKS5vbmNs',
'aWNrPSgpPT5zaG93Q29uZmlnKCcnKTsKfQpmdW5jdGlvbiBzaG93TG9naW4oZXJyb3IpewogIGNvbnN0IGVsPW92ZXJsYXkoJzxoMiBzdHlsZT0ibWFyZ2lu',
'OjAiPtiq2LPYrNmK2YQg2KfZhNiv2K7ZiNmEPC9oMj48cCBjbGFzcz0ibXV0Ij7Yp9iz2KrYrtiv2YUg2KfYs9mFINin2YTZhdiz2KrYrtiv2YUg2YjYp9mE',
'2LHZgtmFINin2YTYs9ix2Yog2KfZhNiw2Yog2KPZhti02KPZhyDZhdiv2YrYsSDYp9mE2YbYuNin2YUuPC9wPjxmb3JtIGlkPSJ3cExvZ2luIiBjbGFzcz0i',
'Zm9ybSI+PGxhYmVsPtin2LPZhSDYp9mE2YXYs9iq2K7Yr9mFPGlucHV0IG5hbWU9InVpZCIgYXV0b2NvbXBsZXRlPSJ1c2VybmFtZSIgcmVxdWlyZWQgbWF4',
'bGVuZ3RoPSIzMCIgc3R5bGU9ImRpcmVjdGlvbjpsdHIiPjwvbGFiZWw+PGxhYmVsPtin2YTYsdmC2YUg2KfZhNiz2LHZijxpbnB1dCBuYW1lPSJwaW4iIHR5',
'cGU9InBhc3N3b3JkIiBpbnB1dG1vZGU9Im51bWVyaWMiIGF1dG9jb21wbGV0ZT0iY3VycmVudC1wYXNzd29yZCIgcmVxdWlyZWQgbWlubGVuZ3RoPSI0IiBt',
'YXhsZW5ndGg9IjEyIj48L2xhYmVsPjxsYWJlbCBjbGFzcz0iY2hrIiBzdHlsZT0iZGlzcGxheTpmbGV4O2dhcDo4cHg7YWxpZ24taXRlbXM6Y2VudGVyIj48',
'aW5wdXQgdHlwZT0iY2hlY2tib3giIG5hbWU9InJlbWVtYmVyIiBzdHlsZT0id2lkdGg6YXV0byI+INiq2LDZg9ix2YbZiiDYudmE2Ykg2YfYsNinINin2YTY',
'rNmH2KfYsjwvbGFiZWw+PGRpdiBpZD0id3BFcnIiIHN0eWxlPSJjb2xvcjp2YXIoLS1iYWQpO2ZvbnQtd2VpZ2h0OjcwMDttaW4taGVpZ2h0OjEuNGVtIj4n',
'K2VzYyhlcnJvcnx8JycpKyc8L2Rpdj48YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7Yr9iu2YjZhDwvYnV0dG9uPjxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFz',
'cz0iYnRuIiBpZD0id3BDaGFuZ2VVcmwiPtiq2LrZitmK2LEg2LHYp9io2Lcg2KfZhNix2KjYtzwvYnV0dG9uPjwvZm9ybT4nKTsKICBjb25zdCBmb3JtPWVs',
'LnF1ZXJ5U2VsZWN0b3IoJyN3cExvZ2luJyk7Zm9ybS51aWQuZm9jdXMoKTtmb3JtLm9uc3VibWl0PWFzeW5jIGU9PntlLnByZXZlbnREZWZhdWx0KCk7Y29u',
'c3QgZXJyPWVsLnF1ZXJ5U2VsZWN0b3IoJyN3cEVycicpLGJ0bj1mb3JtLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvblt0eXBlPSJzdWJtaXQiXSxidXR0b246bm90',
'KFt0eXBlXSknKTtlcnIudGV4dENvbnRlbnQ9Jyc7YnRuLmRpc2FibGVkPXRydWU7dHJ5e2NvbnN0IHJlc3VsdD1hd2FpdCBXUEFwaS5sb2dpbihmb3JtLnVp',
'ZC52YWx1ZS50cmltKCksZm9ybS5waW4udmFsdWUsZm9ybS5yZW1lbWJlci5jaGVja2VkKTttZT1yZXN1bHQudXNlcjthd2FpdCBXUEFwaS5jYWxsKCdnZXRE',
'YXRhJyxbXSk7Z2F0ZUVsPy5yZW1vdmUoKTtnYXRlRWw9bnVsbDtXUEFwaS5yZXNvbHZlKCk7ZG9jdW1lbnQuZGlzcGF0Y2hFdmVudChuZXcgRXZlbnQoJ2Ji',
'cC1sb2dpbicpKX1jYXRjaCh4KXtlcnIudGV4dENvbnRlbnQ9U3RyaW5nKHg/Lm1lc3NhZ2V8fHgpO2J0bi5kaXNhYmxlZD1mYWxzZX19OwogIGVsLnF1ZXJ5',
'U2VsZWN0b3IoJyN3cENoYW5nZVVybCcpLm9uY2xpY2s9KCk9PnNob3dDb25maWcoJycpOwp9CmFzeW5jIGZ1bmN0aW9uIHN0YXJ0KHJldHJ5KXsKICBpZihz',
'dGFydGVkJiYhcmV0cnkpcmV0dXJuO3N0YXJ0ZWQ9dHJ1ZTsKICBpZighV1BBcGkudXJsKCkpe3Nob3dDb25maWcoJycpO3JldHVybn0KICB0cnl7CiAgICBj',
'b25zdCBpbmZvPWF3YWl0IFdQQXBpLmJvb3RzdHJhcCgpOwogICAgaWYoaW5mby5uZWVkc1NldHVwKXtzaG93U2V0dXAoaW5mbyk7cmV0dXJufQogICAgaWYo',
'V1BBcGkuYXV0aGVudGljYXRlZCgpKXsKICAgICAgdHJ5e2F3YWl0IFdQQXBpLmNhbGwoJ2dldERhdGEnLFtdKTttZT1XUEFwaS51c2VyKCk7Z2F0ZUVsPy5y',
'ZW1vdmUoKTtnYXRlRWw9bnVsbDtXUEFwaS5yZXNvbHZlKCk7cmV0dXJufQogICAgICBjYXRjaChlKXtXUEFwaS5jbGVhckF1dGgoKX0KICAgIH0KICAgIHNo',
'b3dMb2dpbignJyk7CiAgfWNhdGNoKGUpe3Nob3dDb25maWcoZT8ubWVzc2FnZXx8J9iq2LnYsNixINin2YTYp9iq2LXYp9mEJyl9Cn0KZnVuY3Rpb24gcmVm',
'cmVzaFVzZXJzKCl7CiAgY29uc3QgbGlzdD0kKCcjd3BVc2VyTGlzdCcpO2lmKCFsaXN0fHwhbWV8fG1lLnJvbGUhPT0nYWRtaW4nKXJldHVybjsKICBXUEFw',
'aS5jYWxsKCdsaXN0VXNlcnMnLFtdKS50aGVuKHVzZXJzPT57CiAgICBjb25zdCB0YXJnZXQ9JCgnI3dwVXNlckxpc3QnKTtpZighdGFyZ2V0KXJldHVybjsK',
'ICAgIHRhcmdldC5pbm5lckhUTUw9KHVzZXJzfHxbXSkubWFwKHU9Pic8ZGl2IGNsYXNzPSJyb3ciIHN0eWxlPSJqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0',
'd2Vlbjtib3JkZXItYm90dG9tOjFweCBzb2xpZCB2YXIoLS1saW5lKTtwYWRkaW5nOjhweCAwIj48ZGl2PjxiPicrZXNjKHUubmFtZSkrJzwvYj48ZGl2IGNs',
'YXNzPSJtdXQiPicrZXNjKHUudWlkKSsnIMK3ICcrZXNjKFJPTEVbdS5yb2xlXXx8dS5yb2xlKSsnIMK3ICcrKHUuYWN0aXZlPyfZhti02LcnOifZhdmI2YLZ',
'iNmBJykrKHUucmVjdk5hbWU/JyDCtyAnK2VzYyh1LnJlY3ZOYW1lKTonJykrJzwvZGl2PjwvZGl2PjxkaXYgY2xhc3M9InJvdyI+PGJ1dHRvbiB0eXBlPSJi',
'dXR0b24iIGNsYXNzPSJidG4iIGRhdGEtd3AtcmVzZXQ9IicrZXNjKHUudWlkKSsnIj7Yqti62YrZitixIFBJTjwvYnV0dG9uPjxidXR0b24gdHlwZT0iYnV0',
'dG9uIiBjbGFzcz0iYnRuIiBkYXRhLXdwLWFjdGl2ZT0iJytlc2ModS51aWQpKyciIGRhdGEtYWN0aXZlPSInKyh1LmFjdGl2ZT8nMCc6JzEnKSsnIj4nKyh1',
'LmFjdGl2ZT8n2KXZitmC2KfZgSc6J9iq2YHYudmK2YQnKSsnPC9idXR0b24+PC9kaXY+PC9kaXY+Jykuam9pbignJyl8fCc8cCBjbGFzcz0ibXV0Ij7ZhNin',
'INmK2YjYrNivINmF2LPYqtiu2K/ZhdmI2YYuPC9wPic7CiAgfSkuY2F0Y2goZT0+e2NvbnN0IHRhcmdldD0kKCcjd3BVc2VyTGlzdCcpO2lmKHRhcmdldCl0',
'YXJnZXQudGV4dENvbnRlbnQ9J9iq2LnYsNixINiq2K3ZhdmK2YQg2KfZhNmF2LPYqtiu2K/ZhdmK2YY6ICcrZS5tZXNzYWdlfSk7Cn0KY29uc3QgQj17CiAg',
'bG9hZCgpe21lPVdQQXBpLnVzZXIoKXx8bWV9LAogIGNhbihhKXtjb25zdCByPShtZXx8V1BBcGkudXNlcigpKT8ucm9sZTtpZihhPT09J2FkbWluJylyZXR1',
'cm4gcj09PSdhZG1pbic7cmV0dXJuIHI9PT0nYWRtaW4nfHxyPT09J2tlZXBlcid9LAogIHBhZ2Uoayl7Y29uc3Qgcj0obWV8fFdQQXBpLnVzZXIoKSk/LnJv',
'bGU7aWYocj09PSdhZG1pbicpcmV0dXJuIHRydWU7aWYocj09PSdrZWVwZXInKXJldHVybiBrIT09J3NldHRpbmdzJztyZXR1cm4gVklFV19QRy5pbmNsdWRl',
'cyhrKX0sCiAgcGFnZXMobCl7cmV0dXJuIGwuZmlsdGVyKHA9PkIucGFnZShwWzBdKSl9LAogIHVzZXIoKXtyZXR1cm4gbWV8fFdQQXBpLnVzZXIoKX0sCiAg',
'c2VsZlBpbigpe3JldHVybiBmYWxzZX0sCiAgbmF2SHRtbCgpe2NvbnN0IHU9Qi51c2VyKCk7cmV0dXJuIHU/JzxidXR0b24gZGF0YS1tZT0iMSI+PHN2ZyB2',
'aWV3Qm94PSIwIDAgMjQgMjQiPjxjaXJjbGUgY3g9IjEyIiBjeT0iOCIgcj0iNCIvPjxwYXRoIGQ9Ik00IDIxYzAtNCA0LTYgOC02czggMiA4IDYiLz48L3N2',
'Zz4nK2VzYyh1Lm5hbWUpKycgwrcgJytlc2MoUk9MRVt1LnJvbGVdfHx1LnJvbGUpKyc8L2J1dHRvbj4nOicnfSwKICBodG1sKCl7aWYoIUIuY2FuKCdhZG1p',
'bicpKXJldHVybiAnJztzZXRUaW1lb3V0KHJlZnJlc2hVc2VycywwKTtyZXR1cm4gJzxkaXYgY2xhc3M9ImNhcmQiIGlkPSJ3cFVzZXJzIiBzdHlsZT0ibWF4',
'LXdpZHRoOjg2MHB4O21hcmdpbi1ib3R0b206MTRweCI+PGgyPtin2YTZhdiz2KrYrtiv2YXZiNmGINmI2KfZhNi12YTYp9it2YrYp9iqPC9oMj48cCBjbGFz',
'cz0ibXV0Ij7YpdmG2LTYp9ihINin2YTYrdiz2KfYqNin2Kog2YjYpdmK2YLYp9mB2YfYpyDZiNil2LnYp9iv2Kkg2KrYudmK2YrZhiBQSU4uINmF2LPYqtmE',
'2YUg2KfZhNmD2YfYsdio2KfYoSDZitit2KrYp9isINin2LPZhSDYp9iz2KrZhNin2YUg2YXYt9in2KjZgtmL2Kcg2YTZhNin2LPZhSDYp9mE2YXYs9is2YQg',
'2YHZiiDYp9mE2K3YsdmD2KkuPC9wPjxmb3JtIGlkPSJ3cFVzZXJGb3JtIiBjbGFzcz0iZm9ybSI+PGxhYmVsPtin2LPZhSDYp9mE2YXYs9iq2K7Yr9mFPGlu',
'cHV0IG5hbWU9InVpZCIgcmVxdWlyZWQgbWlubGVuZ3RoPSIzIiBtYXhsZW5ndGg9IjMwIiBwYXR0ZXJuPSJbQS1aYS16MC05Ll8tXSsiIHN0eWxlPSJkaXJl',
'Y3Rpb246bHRyIj48L2xhYmVsPjxsYWJlbD7Yp9mE2KfYs9mFINin2YTYuNin2YfYsTxpbnB1dCBuYW1lPSJuYW1lIiByZXF1aXJlZCBtYXhsZW5ndGg9IjYw',
'Ij48L2xhYmVsPjxsYWJlbD7Yp9mE2LXZhNin2K3ZitipPHNlbGVjdCBuYW1lPSJyb2xlIj48b3B0aW9uIHZhbHVlPSJrZWVwZXIiPtij2YXZitmGINmF2K7Y',
'stmGPC9vcHRpb24+PG9wdGlvbiB2YWx1ZT0iZWxlY3RyaWNhbCI+2YXYs9iq2YTZhSDZg9mH2LHYqNin2KE8L29wdGlvbj48b3B0aW9uIHZhbHVlPSJ2aWV3',
'ZXIiPtmF2LTYp9mH2K/YqSDZgdmC2Lc8L29wdGlvbj48b3B0aW9uIHZhbHVlPSJhZG1pbiI+2YXYr9mK2LE8L29wdGlvbj48L3NlbGVjdD48L2xhYmVsPjxs',
'YWJlbD7Yp9iz2YUg2KfZhNin2LPYqtmE2KfZhSAo2YTZhNmD2YfYsdio2KfYoSk8aW5wdXQgbmFtZT0icmVjdk5hbWUiIG1heGxlbmd0aD0iODAiPjwvbGFi',
'ZWw+PGxhYmVsPlBJTiDZhdmGIDYg2KXZhNmJIDEyINix2YLZhdmL2Kc8aW5wdXQgbmFtZT0icGluIiB0eXBlPSJwYXNzd29yZCIgaW5wdXRtb2RlPSJudW1l',
'cmljIiBtaW5sZW5ndGg9IjYiIG1heGxlbmd0aD0iMTIiIHBsYWNlaG9sZGVyPSLZhdi32YTZiNioINmE2YTZhdiz2KrYrtiv2YUg2KfZhNis2K/ZitivINmB',
'2YLYtyI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJidG4gcHJpIj7YrdmB2Lgg2KfZhNmF2LPYqtiu2K/ZhTwvYnV0dG9uPjwvZm9ybT48ZGl2IGlkPSJ3cFVz',
'ZXJFcnIiIGNsYXNzPSJtdXQiPjwvZGl2PjxkaXYgaWQ9IndwVXNlckxpc3QiIHN0eWxlPSJtYXJnaW4tdG9wOjEycHgiPtis2KfYsdmKINiq2K3ZhdmK2YQg',
'2KfZhNmF2LPYqtiu2K/ZhdmK2YbigKY8L2Rpdj48L2Rpdj4nfSwKICBtZSgpewogICAgY29uc3QgdT1CLnVzZXIoKTtpZighdSlyZXR1cm47CiAgICBjb25z',
'dCBvbGQ9cHJvbXB0KCfYo9iv2K7ZhCBQSU4g2KfZhNit2KfZhNmKINmE2KrYutmK2YrYsdmHJyk7aWYob2xkPT09bnVsbClyZXR1cm47CiAgICBjb25zdCBu',
'ZXh0PXByb21wdCgn2KPYr9iu2YQgUElOINin2YTYrNiv2YrYryAoNiDYpdmE2YkgMTIg2LHZgtmF2YvYpyknKTtpZihuZXh0PT09bnVsbClyZXR1cm47CiAg',
'ICBXUEFwaS5jYWxsKCdjaGFuZ2VPd25QaW4nLFtvbGQsbmV4dF0pLnRoZW4oKCk9PnthbGVydCgn2KrZhSDYqti62YrZitixIFBJTi4g2LPYrNmR2YQg2KfZ',
'hNiv2K7ZiNmEINmF2LHYqSDYo9iu2LHZiS4nKTtXUEFwaS5jbGVhckF1dGgoKTtsb2NhdGlvbi5yZWxvYWQoKX0pLmNhdGNoKGU9PmFsZXJ0KGUubWVzc2Fn',
'ZSkpOwogIH0KfTsKd2luZG93LkJCVT1COwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdzdWJtaXQnLGFzeW5jIGU9PnsKICBpZihlLnRhcmdldC5pZCE9',
'PSd3cFVzZXJGb3JtJylyZXR1cm47ZS5wcmV2ZW50RGVmYXVsdCgpOwogIGNvbnN0IGZvcm09ZS50YXJnZXQsdj1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZv',
'cm1EYXRhKGZvcm0pKSxtc2c9JCgnI3dwVXNlckVycicpOwogIG1zZy50ZXh0Q29udGVudD0n2KzYp9ix2Yog2KfZhNit2YHYuOKApic7CiAgdHJ5e2F3YWl0',
'IFdQQXBpLmNhbGwoJ3NhdmVVc2VyJyxbe3VpZDp2LnVpZC50cmltKCksbmFtZTp2Lm5hbWUudHJpbSgpLHJvbGU6di5yb2xlLHJlY3ZOYW1lOnYucmVjdk5h',
'bWUudHJpbSgpLHBpbjp2LnBpbn1dKTttc2cudGV4dENvbnRlbnQ9J9iq2YUg2K3Zgdi4INin2YTZhdiz2KrYrtiv2YUnO2Zvcm0ucmVzZXQoKTtyZWZyZXNo',
'VXNlcnMoKX0KICBjYXRjaCh4KXttc2cudGV4dENvbnRlbnQ9eD8ubWVzc2FnZXx8J9iq2LnYsNixINit2YHYuCDYp9mE2YXYs9iq2K7Yr9mFJ30KfSk7CmRv',
'Y3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxhc3luYyBlPT57CiAgY29uc3QgYT1lLnRhcmdldC5jbG9zZXN0KCdbZGF0YS13cC1hY3RpdmVdJyk7',
'aWYoYSl7YS5kaXNhYmxlZD10cnVlO3RyeXthd2FpdCBXUEFwaS5jYWxsKCdzZXRVc2VyQWN0aXZlJyxbYS5kYXRhc2V0LndwQWN0aXZlLGEuZGF0YXNldC5h',
'Y3RpdmU9PT0nMSddKTtyZWZyZXNoVXNlcnMoKX1jYXRjaCh4KXthbGVydCh4Lm1lc3NhZ2UpO2EuZGlzYWJsZWQ9ZmFsc2V9cmV0dXJufQogIGNvbnN0IHI9',
'ZS50YXJnZXQuY2xvc2VzdCgnW2RhdGEtd3AtcmVzZXRdJyk7aWYocil7Y29uc3QgcGluPXByb21wdCgnUElOINin2YTYrNiv2YrYryAoNiDYpdmE2YkgMTIg',
'2LHZgtmF2YvYpyknKTtpZihwaW49PT1udWxsKXJldHVybjt0cnl7YXdhaXQgV1BBcGkuY2FsbCgncmVzZXRVc2VyUGluJyxbci5kYXRhc2V0LndwUmVzZXQs',
'cGluXSk7YWxlcnQoJ9iq2YUg2KrYutmK2YrYsSBQSU4g2YjYpdio2LfYp9mEINin2YTYrNmE2LPYp9iqINin2YTZgtiv2YrZhdipJyk7cmVmcmVzaFVzZXJz',
'KCl9Y2F0Y2goeCl7YWxlcnQoeC5tZXNzYWdlKX1yZXR1cm59Cn0pOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCdET01Db250ZW50TG9hZGVkJywoKT0+',
'c3RhcnQoZmFsc2UpLHtvbmNlOnRydWV9KTsKaWYoZG9jdW1lbnQucmVhZHlTdGF0ZSE9PSdsb2FkaW5nJylzdGFydChmYWxzZSk7Cn0pKCk7Cgo8L3Njcmlw',
'dD4KPC9ib2R5Pgo8L2h0bWw+Cg=='
];
