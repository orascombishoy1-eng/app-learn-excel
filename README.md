# أكاديمية إكسل بالمصري

أكاديمية تعليمية تفاعلية تعمل بالكامل بدون إنترنت (PWA وAndroid APK) لشرح وتجربة 97 معادلة من معادلات Microsoft Excel بالعامية المصرية، مع محرك حسابات فعلي ومجلدات منظمة ونسخ احتياطي وتصدير إلى Excel وGoogle Drive.

## تحويل المشروع وتحميله كتطبيق أندرويد على الموبايل

### الطريقة 1: تحميل ملف APK مباشر عبر GitHub Actions (بدون برامج على الكمبيوتر)
1. ارفع المشروع إلى مستودع GitHub باستخدام زر **GitHub** في AI Studio.
2. افتح تبويب **Actions** داخل المستودع على GitHub.
3. اختر **Build Android APK (Capacitor)** ثم اضغط **Run workflow**.
4. بعد انتهاء البناء (حوالي 3–5 دقائق) ستجد ملف **`excel-academy-eg.apk`** جاهزاً للتحميل مباشرة من صفحة **Releases** (لتثبيته فوراً من متصفح الموبايل بدون فك ضغط)، وأيضاً داخل **Artifacts**.
5. على موبايل أندرويد افتح الملف الذي تم تحميله واسمح بـ **تثبيت من مصادر غير معروفة** لمرة واحدة ثم اضغط **تثبيت**.

> يتضمن البناء التلقائي أيقونة التطبيق الرسمية (`fx` الخضراء) وشاشة البداية (Splash Screen) والاتجاه العربي `RTL` ويعمل بالكامل أوفلاين.

### الطريقة 2: تثبيت سريع كتطبيق ويب (PWA) عبر GitHub Pages
1. من إعدادات المستودع على GitHub افتح: **Settings → Pages**.
2. اختر **Source: GitHub Actions**.
3. بعد نشر الرابط، افتحه على Chrome في الموبايل واضغط **تثبيت التطبيق** (Add to Home screen) ليعمل كأيقونة مستقلة أوفلاين 100%.

### الطريقة 3: تجهيز نسخة لمتجر Google Play عبر PWABuilder
بعد تفعيل GitHub Pages، ضع رابط التطبيق في [PWABuilder](https://www.pwabuilder.com/) لتحصل على حزمة `.aab` أو `.apk` موقّعة وجاهزة للنشر.

## ملاحظة حول التصدير إلى Google Drive
- يعمل التصدير إلى Google Drive مباشرة داخل متصفح Chrome أو التطبيق المثبت عبر PWA.
- بعد نشر التطبيق على رابط GitHub Pages جديد، أضف النطاق (مثل `username.github.io`) إلى **Authorized Domains** في إعدادات **Firebase Authentication**.
- داخل تطبيق APK (WebView) قد تحظر Google نوافذ تسجيل الدخول المنبثقة (OAuth popup)؛ لذلك إذا احتجت لتصدير ملفاتك إلى Google Drive من الموبايل استخدم نسخة PWA عبر Chrome أو صدّر الملف مباشرة كـ Excel / JSON.

## التشغيل والبناء محلياً
```bash
npm install
npm run dev          # تشغيل محلي مع خادم الحفظ
npm test             # تشغيل اختبارات الوحدة (18 اختبار)
npm run lint         # فحص TypeScript
npm run build:pages  # بناء نسخة ثابتة لـ GitHub Pages
npm run build:mobile # بناء نسخة ثابتة لتطبيق Android / Capacitor
```
