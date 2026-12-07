# التحقق من الإصدار 2.2.0

- `skills-ref validate ./coursemeld` يفحص بنية Agent Skills والبيانات الوصفية.
- `python -m unittest discover -s tests -v` يتحقق من سلامة حزم Office ومراجع الصور، وتضمين خطوط IBM Plex، ومحاذاة العربية واتجاه الجداول دون تغيير ترتيب الخلايا، وتطبيق خلفيات PowerPoint البيضاء حتى في مرحلة المسودة.
- `python tools/validate_package.py --archive coursemeld-skill.zip` يتحقق من الروابط، ومسارات البرومبتات والسكربت، وتطابق الرخصة، وتطابق بايتات جميع ملفات حزمة التثبيت مع مجلد المهارة.
- تتحقق GitHub Actions من هذه الخطوات عند رفع التعديلات. [حالات قبول الوكلاء](acceptance.md) ينفذها المالك داخل بيئات التشغيل.
