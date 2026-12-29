<script>
(function(){
const URL_KEY='wp-webapp-url', SESSION_KEY='wp-session', USER_KEY='wp-user';
function read(key,store){try{return store.getItem(key)||''}catch(e){return ''}}
function token(){return read(SESSION_KEY,sessionStorage)||read(SESSION_KEY,localStorage)}
function user(){try{return JSON.parse(read(USER_KEY,sessionStorage)||read(USER_KEY,localStorage)||'null')}catch(e){return null}}
function url(){const saved=read(URL_KEY,localStorage);if(saved)return saved;const p=location.pathname||'';if(location.hostname==='script.google.com'&&p.startsWith('/macros/s/')&&p.endsWith('/exec'))return location.origin+p;return ''}
function clearAuth(){try{sessionStorage.removeItem(SESSION_KEY);sessionStorage.removeItem(USER_KEY);localStorage.removeItem(SESSION_KEY);localStorage.removeItem(USER_KEY)}catch(e){}}
function storeAuth(data,remember){clearAuth();const store=remember?localStorage:sessionStorage;store.setItem(SESSION_KEY,data.token);store.setItem(USER_KEY,JSON.stringify(data.user||{}))}
// Keep Apps Script's native bridge before installing the PWA compatibility proxy.
const nativeScriptRun=window.google&&window.google.script&&window.google.script.run;
function nativeCall(name,args){
  return new Promise((resolve,reject)=>{
    if(!nativeScriptRun){reject(new Error('اتصال Google Apps Script غير متاح'));return}
    const runner=nativeScriptRun.withSuccessHandler(resolve).withFailureHandler(err=>reject(new Error(err&&err.message||String(err))));
    runner[name].apply(runner,args||[]);
  });
}
async function post(payload){
  // When the app is opened from its Apps Script Web App URL, use the native
  // google.script.run bridge. This avoids cross-origin fetch/redirect failures.
  if(nativeScriptRun){
    const fn=String(payload.fn||'');
    if(fn==='bootstrap')return nativeCall('bootstrap',[]);
    if(fn==='login')return nativeCall('login',payload.args||[]);
    return nativeCall('api',[payload.token,fn,payload.args||[]]);
  }
  const endpoint=url();if(!endpoint)throw new Error('أدخل رابط Google Apps Script Web App أولاً');
  const response=await fetch(endpoint,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify(payload),redirect:'follow'});
  let result;try{result=await response.json()}catch(e){throw new Error('رد غير صالح من Google Apps Script. راجع رابط النشر')};
  if(!result||result.ok!==true)throw new Error(result&&result.error?result.error:'تعذر تنفيذ الطلب');
  return result.data;
}
async function call(fn,args){
  const t=token();if(!t)throw new Error('AUTH: سجّل الدخول أولاً');
  try{return await post({fn:String(fn),token:t,args:Array.isArray(args)?args:[]})}
  catch(e){if(/^AUTH:/.test(String(e&&e.message||e))){clearAuth();setTimeout(()=>location.reload(),300)}throw e}
}
async function login(uid,pin,remember){const data=await post({fn:'login',args:[uid,pin]});storeAuth(data,!!remember);return data}
async function bootstrap(){return post({fn:'bootstrap'})}
let resolveAuth;const authReady=new Promise(resolve=>{resolveAuth=resolve});
window.WPApi={url,configure(value){localStorage.setItem(URL_KEY,String(value||'').trim())},authenticated(){return !!token()},token,user,clearAuth,login,bootstrap,call,resolve(){resolveAuth(true)}};
window.WPAuthReady=authReady;
function makeRun(ok,no){return new Proxy({},{get:(target,fn)=>{if(fn==='withSuccessHandler')return h=>makeRun(h,no);if(fn==='withFailureHandler')return h=>makeRun(ok,h);return(...args)=>{window.WPApi.call(String(fn),args).then(ok||(()=>{}),no||(()=>{}))}}})}
window.google=window.google||{};window.google.script=window.google.script||{};window.google.script.run=makeRun();
window.addEventListener('DOMContentLoaded',()=>{
  const standalone=matchMedia('(display-mode: standalone)').matches||navigator.standalone;
  let ev=null,bar=null,skip=false;try{skip=Date.now()-(+localStorage.getItem('wp-noinst')||0)<7*864e5}catch(e){}
  const show=(html,action)=>{if(bar)bar.remove();bar=document.createElement('div');bar.style.cssText='position:fixed;bottom:14px;left:50%;transform:translateX(-50%);z-index:99990;background:#0f6b5c;color:#fff;padding:10px 14px;border-radius:14px;font:600 14px system-ui,sans-serif;display:flex;gap:10px;align-items:center;box-shadow:0 6px 24px #0006;max-width:92vw;direction:rtl';bar.innerHTML=html+'<button style="all:unset;cursor:pointer;opacity:.8;padding:0 6px">✕</button>';bar.lastChild.onclick=()=>{bar.remove();try{localStorage.setItem('wp-noinst',String(Date.now()))}catch(e){}};if(action)bar.firstChild.onclick=action;document.body.appendChild(bar)};
  window.addEventListener('beforeinstallprompt',e=>{e.preventDefault();ev=e;if(standalone||skip)return;show('<button style="all:unset;cursor:pointer">📲 تثبيت التطبيق على جهازك</button>',async()=>{bar.remove();ev.prompt();await ev.userChoice.catch(()=>{});ev=null})});
  window.addEventListener('appinstalled',()=>bar&&bar.remove());
  if(!standalone&&!skip&&/iphone|ipad|ipod/i.test(navigator.userAgent)&&!/crios|fxios/i.test(navigator.userAgent))show('<span>للتثبيت على الأيفون: زر المشاركة ثم «إضافة إلى الشاشة الرئيسية»</span>');
});
if('serviceWorker' in navigator&&(location.protocol==='https:'||location.hostname==='localhost')&&location.hostname!=='script.google.com'&&location.hostname!=='script.googleusercontent.com')window.addEventListener('load',()=>navigator.serviceWorker.register('sw.js',{scope:'./'}));
})();
</script>
