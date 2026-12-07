# التحقق من الإصدار 2.1.1

- `skills-ref validate ./coursemeld` يفحص بنية Agent Skills والبيانات الوصفية.
- `python -m unittest discover -s tests -v` يتحقق من سلامة تجميع مخرجات Office ويرفض مراجع صور مكسورة داخل الشرائح حتى لو كان ملف الصورة ما زال موجودًا. يتحقق أيضًا من محاذاة RTL والملفات الكاملة لخطوط IBM Plex في Word وPowerPoint.
- `python tools/validate_package.py --archive coursemeld-skill.zip` يتحقق من الروابط، ومسارات البرومبتات والسكربت، وتطابق الرخصة، وتطابق بايتات جميع ملفات حزمة التثبيت مع مجلد المهارة.
- تتحقق GitHub Actions من هذه الخطوات عند رفع التعديلات. [حالات قبول الوكلاء](acceptance.md) ينفذها المالك داخل بيئات التشغيل.
