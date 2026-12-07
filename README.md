# CourseMeld — AI Training Course Generator

مهارة Agent Skills عربية لإنتاج الدورات العلمية عبر وكلاء مستقلين. توزّع التأليف على وحدات الدورة، وتجمع Word وPowerPoint من المحتوى المقبول، مع قاموس ومراجع وملاحظات عند الحاجة. مراحل التشغيل: المحتوى، التصميم، التوقيت.

## الاستخدام

ثبّت مجلد `coursemeld/` أو حمّل [حزمة التثبيت من الإصدار](https://github.com/wip-bunker-42/CourseMeld/releases/latest) في بيئة تدعم التفويض الحقيقي وتبادل الملفات. أرفق نموذج الدورة والمواد المتاحة أو حدد العمل المطلوب.

- **PowerPoint تدريبي بلا Word** يبدأ تلقائيًا تأليف كتاب Word أكاديمي من العرض، مع تحسين الشرائح القائمة وحفظ محتواها.
- **«نسّق»** يبدأ تحرير الملفات المقدمة وفحصها فنيًا ضمن المطلوب.
- **تنسيق القراءة** يستخدم Arial في Word وPowerPoint. Word بالأسود وتظليل `#F2F2F2`، والإضافات التعليمية باللون `#F79646`. تُفحص ملفات كل مرحلة وتُسلّم في ZIP واحد.
- **كتاب الطالب والعرض** يتبعان هيكل البرنامج والوحدات والمحاضرات عند غياب هيكل محدد. مدد التسجيل تُضاف إلى فواصل PowerPoint وحدها بعد اعتماد التصميم.

- [مدخل المهارة](coursemeld/SKILL.md)
- [التصميم الهندسي وأساس العينات](docs/design.md)
- [خطة البناء](docs/implementation-plan.md)
- [حالات القبول اليدوية](docs/acceptance.md)
- [نتائج التحقق](docs/validation.md)

## التحقق

```bash
python -m pip install 'git+https://github.com/agentskills/agentskills.git#subdirectory=skills-ref' PyYAML lxml fonttools
skills-ref validate ./coursemeld
python -m unittest discover -s tests -v
git archive --format=zip --output=coursemeld-skill.zip HEAD coursemeld
python tools/validate_package.py --archive coursemeld-skill.zip
```

يوفر المضيف أدوات الوكلاء وفتح ملفات Office. يعمل فحص البنية وحزم التسليم بواسطة Python. يستخدم سكربت التجهيز `lxml` و`fonttools`، ووظيفة التضمين تستعمل Arial المثبت محليًا أو نسخة مرخّصة من المضيف. حالات القبول اليدوية مخصصة لتجربة المالك في بيئته.

## المؤلف والرخصة

Abdullah Mansour · https://aimansour.com/ · abdullahmansour.marketing@gmail.com

الإصدار 2.2.2 — `wip-bunker-42/CourseMeld`.

[Proprietary Skill End-User License Agreement (EULA)](LICENSE). الرخصة الأصلية مرفقة أيضًا داخل حزمة المهارة.

يستخدم تضمين Arial في المستندات ملفات الخط المثبتة أو المرخّصة للتضمين. [مرجع Microsoft لتضمين الخطوط](https://learn.microsoft.com/en-us/typography/fonts/font-faq)
