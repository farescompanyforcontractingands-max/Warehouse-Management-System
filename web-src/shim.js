<script>
(function(){
const K='bb-api';let cfg={};try{cfg=JSON.parse(localStorage.getItem(K)||'{}')}catch(e){}
function setup(msg){
  const o=document.createElement('div');o.style.cssText='position:fixed;inset:0;z-index:100001;background:#0f6b5c;display:flex;align-items:center;justify-content:center;padding:16px;font-family:system-ui,sans-serif;direction:rtl';
  o.innerHTML='<form style="background:#fff;color:#111;border-radius:14px;padding:20px;max-width:420px;width:100%;display:grid;gap:10px"><h2 style="margin:0">ربط التطبيق بالشيت</h2><p style="margin:0;color:#555;font-size:14px">'+(msg||'الصقي رابط الـ Web App (ينتهي بـ /exec) والمفتاح السري اللي طلع من makeKey')+'</p><input name=u placeholder="رابط Web App" style="padding:10px;font-size:16px;direction:ltr" required><input name=k placeholder="المفتاح السري" style="padding:10px;font-size:16px;direction:ltr" required><button style="padding:12px;font-size:16px;background:#0f6b5c;color:#fff;border:0;border-radius:8px">حفظ وفتح</button></form>';
  document.body.appendChild(o);const f=o.firstChild;f.u.value=cfg.u||'';f.k.value=cfg.k||'';
  f.onsubmit=e=>{e.preventDefault();localStorage.setItem(K,JSON.stringify({u:f.u.value.trim(),k:f.k.value.trim()}));localStorage.removeItem('bb-cache');location.hash='';location.reload()}}
if(!cfg.u||!cfg.k||location.hash==='#setup'){window.addEventListener('DOMContentLoaded',()=>setup())}
async function api(fn,args){
  let r;try{r=await fetch(cfg.u,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({key:cfg.k,fn,args}),redirect:'follow'})}catch(e){
    if(fn==='getData'){try{const c=localStorage.getItem('bb-cache');if(c)return JSON.parse(c)}catch(_){}}
    throw new Error('لا يوجد اتصال بالإنترنت. الحفظ يحتاج اتصال');}
  let j;try{j=await r.json()}catch(e){throw new Error('رد غير صالح من الشيت. تأكد من رابط النشر')}
  if(!j.ok){if(/مفتاح/.test(j.error||''))setTimeout(()=>setup('المفتاح غير صحيح، أعيدي إدخاله'),0);throw new Error(j.error||'خطأ')}
  if(fn==='getData'){try{localStorage.setItem('bb-cache',JSON.stringify(j.data))}catch(e){}}
  return j.data}
function mk(ok,no){return new Proxy({},{get:(t,fn)=>{
  if(fn==='withSuccessHandler')return h=>mk(h,no);if(fn==='withFailureHandler')return h=>mk(ok,h);
  return (...a)=>{api(fn,a).then(ok||(()=>{}),no||(()=>{}))}}})}
window.google={script:{run:mk()}};

window.addEventListener('DOMContentLoaded',()=>{
  const standalone=matchMedia('(display-mode: standalone)').matches||navigator.standalone;
  let ev=null,bar=null;const mk=(html,onclick)=>{if(bar)bar.remove();bar=document.createElement('div');bar.style.cssText='position:fixed;bottom:14px;left:50%;transform:translateX(-50%);z-index:99990;background:#0f6b5c;color:#fff;padding:10px 14px;border-radius:14px;font:600 14px system-ui,sans-serif;display:flex;gap:10px;align-items:center;box-shadow:0 6px 24px #0006;max-width:92vw;direction:rtl';bar.innerHTML=html+'<button style="all:unset;cursor:pointer;opacity:.8;padding:0 6px">✕</button>';bar.lastChild.onclick=()=>{bar.remove();try{localStorage.setItem('bb-noinst',String(Date.now()))}catch(e){}};if(onclick)bar.firstChild.onclick=onclick;document.body.appendChild(bar)};
  let skip=false;try{skip=Date.now()-(+localStorage.getItem('bb-noinst')||0)<7*864e5}catch(e){}
  window.addEventListener('beforeinstallprompt',e=>{e.preventDefault();ev=e;if(standalone||skip)return;mk('<button style="all:unset;cursor:pointer">📲 تثبيت التطبيق على جهازك</button>',async()=>{bar.remove();ev.prompt();await ev.userChoice.catch(()=>{});ev=null})});
  window.addEventListener('appinstalled',()=>{bar&&bar.remove()});
  if(!standalone&&!skip&&/iphone|ipad|ipod/i.test(navigator.userAgent)&&!/crios|fxios/i.test(navigator.userAgent))mk('<span>للتثبيت على الأيفون: اضغطي زر المشاركة ثم "إضافة إلى الشاشة الرئيسية"</span>');
  const k=new URLSearchParams(location.search).get('go');if(k)setTimeout(function t(n){if(window.BBH&&window.BBH.go&&!document.querySelector('.bbu-gate'))window.BBH.go(k);else if(n<40)setTimeout(()=>t(n+1),500)},800,0);
});
if('serviceWorker' in navigator&&(location.protocol==='https:'||location.hostname==='localhost'))window.addEventListener('load',()=>navigator.serviceWorker.register('sw.js',{scope:'./'}));
})();
</script>
