# أكاديمية إكسل بالمصري

أكاديمية تعليمية تفاعلية تعمل بدون إنترنت (PWA) لشرح وتجربة معادلات Microsoft Excel بالعامية المصرية، مع محرك حسابات فعلي ومجلدات منظمة ونسخ احتياطي وتصدير إلى Excel وGoogle Drive.

## المزايا الأساسية
- شرح 97 معادلة مع بنك أمثلة تفاعلية وتطبيق فوري في معمل المعادلات أوفلاين.
- إنشاء وإدارة المجلدات وربط المعادلات دفعة واحدة مع وضع إخفاء/إظهار المعادلات.
- تصدير الملفات إلى Excel وJSON وGoogle Drive.
- دعم كامل للتثبيت كتطبيق أوفلاين (PWA) أو التحويل إلى تطبيق Android (APK) عبر GitHub Actions.

## التشغيل محلياً
```bash
npm install
npm run dev
```

## الاختبارات والبناء
```bash
npm test          # تشغيل اختبارات الوحدة
npm run lint      # فحص TypeScript
npm run build     # بناء النسخة الكاملة
npm run build:pages   # بناء نسخة ثابتة لـ GitHub Pages
npm run build:mobile  # بناء نسخة ثابتة لتطبيق Android / Capacitor
```

## تحويل المشروع إلى تطبيق من خلال GitHub

### 1) نشر كتطبيق ويب قابل للتثبيت (PWA) عبر GitHub Pages
1. ارفع المشروع إلى مستودع GitHub (باستخدام زر **GitHub**).
2. من إعدادات المستودع على GitHub افتح: **Settings → Pages**.
3. اختر **Source: GitHub Actions**.
4. سيعمل ملف `.github/workflows/deploy-pages.yml` تلقائياً عند كل `push` على `main` لاختبار المشروع وبنائه ونشره كـ HTTPS PWA يمكنك تثبيته مباشرة على الموبايل أو الكمبيوتر (أو تحويله عبر PWABuilder).

### 2) استخراج ملف تطبيق أندرويد (APK) جاهز
1. افتح تبويب **Actions** داخل مستودع GitHub.
2. اختر **Build Android APK (Capacitor)** ثم اضغط **Run workflow**.
3. بعد انتهاء البناء ستجد ملف `excel-academy-android-apk` جاهزاً للتحميل من قسم **Artifacts**.

## ملاحظة حول التصدير إلى Google Drive
ملف `firebase-applet-config.json` يحتوي على إعدادات Firebase Web العامة اللازمة لتسجيل الدخول بـ Google. بعد نشر التطبيق على نطاق جديد (مثل `username.github.io`)، أضف النطاق إلى **Authorized Domains** داخل إعدادات **Firebase Authentication** حتى يعمل تسجيل الدخول وتصدير الملفات إلى Google Drive بسلاسة.
