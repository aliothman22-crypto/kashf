# كشف المديونية - النسخة السحابية (Firebase)

المشروع: `kasf-b98a2`

## 1) إعداد Firebase (مرة واحدة)
1. **Authentication** ← Get started ← Sign-in method ← فعّل **Email/Password**.
2. **Authentication ← Users ← Add user**: أنشئ حسابك بالبريد وكلمة المرور.
   انسخ المعرّف **UID** للمستخدم.
3. **Firestore Database**: تأكد من إنشائها (وضع Production).
4. **Project settings ← Your apps ← Web**: سجّل تطبيق ويب، وانسخ `apiKey` و`appId` و`messagingSenderId`
   وضعها في `js/app.js` مكان `REPLACE_WITH_...`.
5. في `firestore.rules` استبدل `YOUR_OWNER_UID` بالمعرّف من الخطوة 2.

## 2) النشر (Hosting + القواعد)
**الأسهل (ويندوز):** ثبّت Node.js من nodejs.org، ثم انقر مرتين على `deploy.bat` في مجلد المشروع واتبع النوافذ.

أو يدوياً:
```bash
npm install -g firebase-tools
firebase login
firebase use kasf-b98a2
firebase deploy --only firestore:rules,hosting
```
ثم افتح الرابط الذي يعطيه الأمر (مثل `https://kasf-b98a2.web.app`).

## 3) الاستخدام
- سجّل الدخول.
- اختر ملف المديونية (Excel بالقالب)، واختر ملفات التسديد (Excel)، ثم **استيراد وحفظ**.
- الاستيراد لا يكرر التسديدات (تُحسب بمفتاح ثابت لكل تسديد).
- **تصدير الملخص** ينزّل ملف Excel.

## ملاحظات
- النسخة السحابية الأولى تقرأ **Excel للتسديدات فقط**. قراءة PDF ستضاف لاحقاً.
- الاستيراد يكتب دفعة واحدة (حد Firestore 500 عملية)، وهذا كافٍ لكشف شهري عادي.
- البيانات الموجودة في Firestore مرتبطة بحسابك فقط عبر القواعد.
