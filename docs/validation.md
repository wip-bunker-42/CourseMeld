# التحقق من الإصدار 2.2.2

- `skills-ref validate ./coursemeld` يفحص بنية Agent Skills والبيانات الوصفية.
- `python -m unittest discover -s tests -v` يفحص سلامة الحزم ومراجع الصور، وإعداد Arial والتضمين الكامل عند سماح ملف الخط، ولوحة Word الأكاديمية، واتجاه الجداول، وخلفيات PowerPoint البيضاء.
- `python tools/validate_package.py --archive coursemeld-skill.zip` يتحقق من الروابط، ومسارات البرومبتات والسكربت، وتطابق الرخصة، وتطابق بايتات جميع ملفات حزمة التثبيت مع مجلد المهارة.
- تتحقق GitHub Actions من هذه الخطوات عند رفع التعديلات. [حالات قبول الوكلاء](acceptance.md) ينفذها المالك داخل بيئات التشغيل.
