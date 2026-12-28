# APK بنسخة v14 (debug)
- الفرع: `build/android-apk-v14` — الـ workflow: `.github/workflows/android-apk-v14.yml` (يعمل عند الـ push على هذا الفرع أو يدوياً).
- يبني من `web/` (واجهة v14 الفارغة من البيانات) بدل `index.html` القديم في الجذر. الخط (pipeline) الأصلي لـ `build/android-apk` لم يُغيَّر.
- خطوات الـ workflow: فحص ثابت (`scripts/verify-web.mjs`) → تجهيز `www/` → `cap add android` → **إضافة إذن CAMERA** (يفشل البناء إن لم يُضف) → أيقونات → `assembleDebug` → SHA256 → رفع الـ artifact `Warehouse-Pro-v14-Android-APK`.
- النتيجة APK **debug غير موقّع** للتجربة فقط. لا keystore ولا release.

## بعد التنزيل: تجربة على موبايل حقيقي (لم تُجرَ بعد)
1. ثبّتي الـ APK (السماح بالتثبيت من مصدر غير معروف).
2. أول شاشة: الصقي رابط الـ Web App (/exec) والمفتاح (API_KEY من Script Properties). لازم النشر "Who has access: Anyone" لأن الـ APK يتصل بوضع POST.
3. أنشئي المدير الأول، ثم جرّبي: حركة صرف، مسح QR بالكاميرا، شاشة الأرصدة.

## قيود معروفة (مش محلولة)
- تنزيل الملفات/التقارير (`<a download>` / Blob) داخل WebView قد لا يعمل — يحتاج Capacitor Filesystem/Share. غير مُنفَّذ.
- الطباعة من داخل الـ APK غير مجرّبة.
- لا يوجد دخول Google داخل WebView (لذلك وضع POST + API_KEY هو الوحيد المدعوم).
- الـ API_KEY محفوظ في localStorage على الجهاز.
