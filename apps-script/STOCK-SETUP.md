# تشغيل المخزن في الأبلكيشن

1. افتح شيت **Bosta Control**، ومن القائمة اختار **Extensions → Apps Script**.
2. دوس **+** جنب Files، واختار **Script**، وسمّيه `Stock`، والصق فيه محتوى `Stock.gs` كله.
3. في `Code.gs`:
   - **أول سطر جوه `function doPost(e) {`** الصق السطر ده:
     ```js
     if (e && e.parameter && e.parameter.api === 'stock') return json_(stockPost_(e));
     ```
   - **جوه `doGet`**، بعد السطر اللي بيعرّف `key`، وقبل سطر `api === '1'`، الصق السطر ده:
     ```js
     if (e && e.parameter && e.parameter.api === 'stock') { try { return json_(stockData_(key)); } catch (err) { return json_({ error: String(err.message || err) }); } }
     ```
4. دوس Save، وبعدين **Deploy → Manage deployments**، ودوس ✏️ واختار **Version: New version**، وبعدين **Deploy**. الرابط مش هيتغير.
5. أول مرة هيطلب منك تسمح للسكريبت يفتح شيت المخزن. وافق.

لو شيت المخزن اتغير، حط الـ ID بتاعه في تاب **الإعدادات** في Bosta Control تحت مفتاح اسمه `STOCK_FILE_ID`.

الصلاحيات بتيجي من تاب **المستخدمين**: **مدير** يسجل وارد وصادر وجرد ويضيف أكواد ويغير حد التنبيه، و**مخزن** و**خدمة عملاء** يشوفوا الكميات بس.
