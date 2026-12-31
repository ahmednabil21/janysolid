# نظام إدارة اشتراكات تحويلات Mastercard

## المتطلبات
- Python 3.10 أو أحدث.
- MySQL 8 أو أحدث يعمل محلياً.
- Tesseract OCR مثبت على الجهاز.
- حزمتا لغة Tesseract: `eng` و `ara`.

## تثبيت Tesseract
### Windows
1. ثبت Tesseract OCR من مثبت Windows موثوق.
2. أثناء التثبيت تأكد من تثبيت English و Arabic language data.
3. إذا لم تتم إضافته إلى PATH، افتح `app.py` وأزل التعليق عن سطر `tesseract_cmd` وعدّل المسار.

### Ubuntu / Debian
```bash
sudo apt update
sudo apt install tesseract-ocr tesseract-ocr-eng tesseract-ocr-ara
```

### macOS
```bash
brew install tesseract tesseract-lang
```

## إعداد قاعدة بيانات MySQL
أنشئ قاعدة البيانات والمستخدم ثم طبّق المخطط:

```bash
mysql -u root -p < schema.sql
```

انسخ ملف الإعدادات وعدّل كلمة المرور:

```bash
cp .env.example .env
```

## تشغيل المشروع
افتح Terminal داخل مجلد المشروع ثم نفذ:

```bash
python -m venv .venv
```

Windows:
```bash
.venv\Scripts\activate
```

Linux / macOS:
```bash
source .venv/bin/activate
```

ثم:
```bash
pip install -r requirements.txt
uvicorn app:app --reload
```

افتح:
http://127.0.0.1:8000

## ملاحظات مهمة
- النظام يحفظ بيانات الاشتراكات في جدول `subscriptions` والصرفيات في جدول `expenses` داخل MySQL، والصور في مجلد `uploads`.
- صفحة الصرف تطرح المبلغ المسجّل من إجمالي الاشتراكات.
- إعدادات الاتصال موجودة في ملف `.env`.
- بعد رفع الصورة راجع الحقول المستخرجة وعدّلها قبل الضغط على الحفظ.
- OCR ليس وسيلة للتحقق من صحة التحويل؛ هو يقرأ النص الظاهر فقط. يجب مطابقة التحويل مع حساب التاجر أو كشف الحساب قبل اعتماد الاشتراك.
- لا تعرض التطبيق مباشرة على الإنترنت دون إضافة تسجيل دخول HTTPS وصلاحيات ونسخ احتياطي وحماية للصور والبيانات.
- قواعد استخراج أسماء الأطراف وأرقام الحركة تعتمد على الكلمات الظاهرة في الوصل؛ قد تحتاج إلى تخصيصها حسب نموذج وصل Mastercard/المصرف الذي تستخدمه.
# janysolid
