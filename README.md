# 📄 بوت تليجرام لتحويل الملفات

بوت تليجرام يحوّل الملفات بين أشهر الصيغ بدقة عالية، بدعم كامل لكل لغات العالم
مع عناية خاصة **بالعربية (اتجاه RTL وتشكيل صحيح)** و**الإنجليزية**،
وOCR تلقائي للملفات الممسوحة ضوئياً.

CI: يعمل تلقائياً على كل push عبر GitHub Actions
(راجع تبويب Actions في هذا المستودع).

## ✨ الميزات

- تحويل تفاعلي: أرسل الملف ثم اختر الصيغة الهدف من أزرار داخل المحادثة.
- الحفاظ على النص بكل اللغات وتنسيقه قدر الإمكان (خطوط Noto + Amiri مثبتة).
- OCR تلقائي بالعربية والإنجليزية (قابل للتوسعة لأي لغة) للـ PDF الممسوح.
- PDF إلى PowerPoint: كل صفحة شريحة عالية الدقة بمظهر مطابق.
- حمايات: حد حجم، طوابير متزامنة محدودة، مهلة زمنية، تنظيف تلقائي للملفات المؤقتة.
- ملفات PDF الممسوحة الكبيرة: OCR صفحة بصفحة، مع تحرير الذاكرة وإظهار تقدم التحويل؛ الحد الافتراضي 1000 صفحة.

## 🔄 الصيغ المدعومة

| من | إلى |
|---|---|
| PDF | Word (DOCX)، PowerPoint (PPTX)، نص، HTML، صور PNG (zip) |
| DOCX / DOC | PDF، نص، HTML، ODT، RTF، DOCX |
| PPTX / PPT | PDF، PPTX، صور PNG (zip) |
| XLSX / XLS / ODS | PDF، CSV، HTML، XLSX |
| CSV | XLSX، PDF |
| TXT | PDF، DOCX |
| ODT / ODP / RTF / HTML | PDF، DOCX، TXT، PPTX |
| JPG / PNG / WEBP / BMP | PDF، DOCX |

## 🚀 التشغيل

### 1) إنشاء البوت في تليجرام

1. افتح BotFather على تليجرام وأرسل /newbot
2. اختر اسماً ومعرفاً للبوت، وانسخ التوكن

### 2) التشغيل المحلي (VPS)

    sudo apt install -y libreoffice tesseract-ocr tesseract-ocr-ara \
      fonts-noto-core fonts-noto-naskh-arabic fonts-amiri

    pip install -r requirements.txt
    export BOT_TOKEN="ضع_التوكن_هنا"
    python bot.py

### 3) التشغيل بـ Docker (الأسهل والأشمل)

الصورة تشمل LibreOffice + كل لغات Tesseract (tesseract-ocr-all) + خطوط Noto لكل لغات العالم:

    docker build -t file-converter-bot .
    docker run -d --name converter-bot --restart unless-stopped \
      -e BOT_TOKEN="ضع_التوكن_هنا" \
      file-converter-bot

### 4) النشر على Railway / Render / Fly.io

أنشئ مشروعاً جديداً من هذا المستودع، وسيكتشف المنصة ملف Dockerfile تلقائياً.
أضف متغير البيئة BOT_TOKEN في إعدادات المشروع فقط.

## ⚙️ متغيرات البيئة

| المتغير | الافتراضي | الوصف |
|---|---|---|
| BOT_TOKEN | (إلزامي) | توكن البوت من BotFather |
| MAX_FILE_MB | 19 | أقصى حجم لملف يدخل (حد تليجرام 20MB) |
| OCR_LANGS | ara+eng | لغات OCR مفصولة بـ + |
| MAX_PAGES | 300 | أقصى عدد صفحات لتحويلات الصور/الشرائح وPDF إلى شرائح/صور |
| MAX_OCR_PAGES | 1000 | أقصى عدد صفحات PDF الممسوح ضوئياً إلى Word |
| OCR_BATCH_PAGES | 20 | حجم دفعة OCR؛ يقلل ضغط الذاكرة أثناء الملفات الكبيرة |

## 🌐 دعم اللغات

- النصوص القابلة للتحديد: تُنقل بحروفها الأصلية بأي لغة (Unicode كامل)،
  والتحويلات عبر LibreOffice تطبّق التشكيل والاتجاه RTL بشكل صحيح.
- الخطوط: الصورة تشمل عائلات Noto لكل لغات العالم + Amiri للعربية.
- OCR: الافتراضي ara+eng. لإضافة لغة (مثال الفرنسية):
  ثبّت tesseract-ocr-fra واضبط OCR_LANGS="ara+eng+fra".
  داخل البوت، الأمر /languages يعرض اللغات المثبتة.

## 📏 الحدود المعروفة

- 20 ميجابايت حد تليجرام لتنزيل ملفات البوت (Bot API)، وحوالي 50 ميجابايت للإرسال.
- PDF إلى Word يعتمد على بنية الملف: التخطيط يُحافظ عليه بنسبة عالية جداً،
  لكن الملفات الممسوحة تعتمد على جودة المسح ودقة OCR.
- التحويل عبر PDF إلى PPTX يُنتج شرائح صور عالية الدقة (مظهر مطابق، غير قابلة لتحرير النص).

## 🧪 الاختبارات

    pip install -r requirements.txt -r requirements-dev.txt
    pytest -v

تعمل تلقائياً على كل push عبر GitHub Actions (ملف .github/workflows/ci.yml).

## 📄 الترخيص

MIT
