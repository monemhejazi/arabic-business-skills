<div dir="rtl">

# مهارات الأعمال بالعربية

خمس مهارات مجانية ومفتوحة المصدر تُضاف إلى Claude، مكتوبة بالعربية لأصحاب الأعمال وصنّاع المحتوى. تبدأ كل مهارة بإعداد قصير تعطيها فيه معلومات عملك وهدفك وأسلوبك، ثم تعمل على أساسها. وإن ثبّتّ أكثر من واحدة، فكلها تقرأ ملف عملك نفسه.

اضغط «نزّل ZIP» بجانب المهارة التي تريدها، ثم اتبع خطوات التثبيت تحت الجدول.

| المهارة | التحميل | ماذا تفعل | جملة البداية |
|---|---|---|---|
| **التسويق الحديث** | [نزّل ZIP](https://github.com/monemhejazi/arabic-business-skills/releases/latest/download/modern-marketing-ar.zip) | تشخّص أين يتعطل التسويق، وتكتب العرض والرسالة، وتحسب ربح الإعلان، وتبني خطة 90 يومًا | جهّز مهارة التسويق على عملي |
| **صناعة المحتوى** | [نزّل ZIP](https://github.com/monemhejazi/arabic-business-skills/releases/latest/download/content-maker-ar.zip) | تتعلّم أسلوبك من نصوصك، ثم تكتب المنشورات والكاروسيل وسكربتات الريلز والمقالات | جهّز مهارة المحتوى وتعلّم أسلوبي |
| **المبيعات** | [نزّل ZIP](https://github.com/monemhejazi/arabic-business-skills/releases/latest/download/sales-ar.zip) | تحلّل محادثة العميل وتكتب الرد، وتعالج الاعتراضات، وترتّب المتابعة وعروض الأسعار | جهّز مهارة المبيعات |
| **الأنظمة والمشاريع** | [نزّل ZIP](https://github.com/monemhejazi/arabic-business-skills/releases/latest/download/systems-projects-ar.zip) | تحوّل شرحك إلى إجراء عمل مكتوب، وتوزّع الأدوار، وتخطط المشاريع، وتحدد ما يستحق الأتمتة | جهّز مهارة الأنظمة |
| **الخطة التسويقية** | [نزّل ZIP](https://github.com/monemhejazi/arabic-business-skills/releases/latest/download/marketing-plan-ar.zip) | تكتب الخطة السنوية في ملف Word، وتبني الموازنة في Excel بمعادلات حية، وتراجع الميزانية قبل اعتمادها | جهّز مهارة الخطة التسويقية على عملي |

⭐ إن أفادتك المهارات، فاضغط **Star** أعلى الصفحة حتى يصل إليها غيرك.

## التثبيت

**في موقع Claude وتطبيقه** (متاح في الخطة المجانية أيضًا):

1. نزّل ملف المهارة من الجدول، ولا تفك الضغط.
2. افتح [صفحة المهارات في Claude](https://claude.ai/customize/skills).
3. اختر الإضافة، ثم الرفع، وارفع الملف. قد تختلف أسماء الأزرار بحسب نسختك.
4. فعّل المهارة، وافتح محادثة جديدة.

إن لم تعمل، فتأكد أن تنفيذ الكود وإنشاء الملفات مفعّل في الإعدادات. والتفاصيل في [مركز مساعدة Claude](https://support.claude.com/en/articles/12512180-use-skills-in-claude).

**في Claude Code:** انسخ مجلد المهارة من `skills/` إلى `~/.claude/skills/`.

## الإعداد الأول، نحو خمس دقائق

اكتب جملة البداية من الجدول. تسألك المهارة عن عملك وعميلك وهدفك وأسلوبك، ثم تكتب لك ملفًا اسمه `business-profile.md`. أضفه إلى ملفات مشروع (Project) في Claude، أو أرفقه في بداية المحادثة. وإن تغيّر هدفك أو عرضك، فقل: «عدّل ملف عملي».

لا تضع في الملف كلمات مرور أو أرقام بطاقات أو بيانات عملائك.

## ما داخل المهارات

أربع منها ملفات نصية فقط، بلا برامج. أما مهارة الخطة التسويقية ففيها ثلاثة برامج Python قصيرة في مجلد `scripts/`: واحد يبني ملف الموازنة، وواحد يبني مستند Word، وواحد يفحص ميزانية موجودة دون أن يغيّرها. لا تتصل هذه البرامج بالإنترنت، ولا تكتب إلا الملف الذي تطلبه.

تستعمل البرامج مكتبات `xlsxwriter` و`python-docx` و`openpyxl`. إن لم تكن إحداها مثبتة على جهازك، فستظهر لك رسالة فيها أمر تثبيتها.

تستطيع أن تقرأ كل سطر قبل التثبيت، وأن تعدّله ليناسب عملك. وفي مجلد `evals/` من كل مهارة حالات اختبار يمكن تشغيلها.

المهارات تساعدك على القرار ولا تضمن نتيجة. راجع الأرقام والنصوص قبل استعمالها.

## الرخصة

مفتوحة برخصة [MIT](LICENSE): استعملها وعدّلها وانشرها، مع الإبقاء على ذكر المصدر.

إعداد عبد المنعم حجازي · [monemhejazi.com](https://www.monemhejazi.com/store)

</div>

---

**English:** five free, open-source Arabic skills for Claude, covering marketing, content, sales, operations, and marketing plans with budgets. Each one starts with a short setup that stores your business, goals and voice in one shared profile file. Four are text only. The marketing plan skill includes three short Python scripts that build and check Word and Excel files offline.
