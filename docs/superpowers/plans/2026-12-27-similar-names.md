# Similar Names Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** «Find similar names» يكتب الاسم والنسبة بفاصل، أو الاسم وحده، مسطحًا أو في قائمة منسدلة، بسبع خوارزميات.

**Architecture:** سكربت `tools/similar_names.py` يطبق التعديلات على نسخة من `Advanced Copy.xlam` داخل `build/`، باستبدال مقاطع نصية محددة لا وحدات كاملة. المطابقة في `svcLookup.FuzzyMatch`، وتستخدم `svcSearch` المنسوخة من `Search.xlam`، والتراجع عن القوائم في `coreUndo`.

**Tech Stack:** VBA، وExcel 16 لويندوز، وPython مع pywin32 عبر `uv`.

**Spec:** `docs/superpowers/specs/2026-12-27-similar-names-design.md`

## Global Constraints

- الفاصل الافتراضي `;` للنتيجة المسطحة و`|` للقائمة المنسدلة.
- القوائم في الخلية فقط، ولا تُضاف ورقة إلى ملف المستخدم.
- حد القائمة 253 حرفًا، وكل `"` بحرفين. تُربط العناصر بـ `Application.International(xlListSeparator)`.
- لا يدخل القائمة عنصر يحوي `,` أو فاصل القوائم أو سطرًا جديدًا، ولا عنصر يبدأ بـ `=`. يُحسب مع المتروك.
- مع خوارزميات Search: الحد الأدنى يُهمل، والنسبة للترتيب فقط.
- لا تتغير التواقيع الحالية في `coreUndo` و`coreRange`. لا تتغير `svcSearch`.
- الواجهة وREADME بالإنجليزية. سطر فارغ بين العبارات وحول الكتل وقبل `return`.
- الإجراءات العامة تعيد رسالة ولا ترفع خطأ. كل سكربت يفتح Excel خاصًا به بـ `excel()` من `tools/build.py`.
- **جلسات أخرى تعدّل `addins/Advanced Copy.xlam` الآن، وGit لا يدمج هذا الملف.** لا يُكتب فيه قبل المهمة 4، ولا تُلمس تعديلات الآخرين غير المودعة.

## Review Focus

1. اسم يبدأ بـ `!` في التحديد: لا يصبح استثناءً يطابق القائمة كلها (المهمة 1).
2. اسم فيه سطر جديد (Alt+Enter): لا يكسر القائمة، ويُحسب متروكًا (المهمة 2).
3. إعادة التشغيل فوق قوائم سابقة: تحل القوائم الجديدة محلها، والصف بلا نتائج تُزال قائمته (المهمة 2).
4. ورقة محمية: رسالة، ولا تتغير قيمة ولا قائمة (المهمة 2).
5. قيد سابق بمرجع نسبي مثل `=D1`، والخلية النشطة في مكان آخر: يعيده Ctrl+Z كما كان (المهمة 2).

## الملفات

| الملف | العمل |
|---|---|
| `tools/similar_names.py` | جديد: يبني `build/Advanced Copy.xlam`، ومع `--publish` ينسخه إلى `addins/` |
| `tools/check.py` | تعديل: `advanced-copy` يفحص نسخة `build/` إن وُجدت، وإلا المنشورة |
| `tests/advanced-copy/similar_names.py` | جديد |
| `README.md` | تعديل: قسم قصير |

العمل في worktree مستقل على فرع `feat/similar-names` من `HEAD` الحالي، مع نقل ملفي التصميم والخطة إليه.

---

### Task 1: الخوارزميات والنص المسطح

**Interfaces:**
- Produces: `similar_names.py`: القائمة `CHANGES` من `(module, old, new)`. كل `old` يجب أن يوجد مرة واحدة بالضبط، وإلا يتوقف السكربت ويسمي الوحدة والمقطع دون كتابة ملف.
- Produces: `svcLookup.ALGO_SIMILARITY = -1`، والقيم 0–5 هي ثوابت `svcSearch`.
- Produces:

```vb
Public Function FuzzyMatch(ByVal selected As Range, ByVal names As Range, ByVal threshold As Double, _
                           ByVal bestCount As Long, ByVal useSettingsList As Boolean, ByVal everyLetter As Boolean, _
                           Optional ByVal algorithmIndex As Long = ALGO_SIMILARITY, _
                           Optional ByVal showScore As Boolean = True, _
                           Optional ByVal separator As String = ";", _
                           Optional ByVal inOneCell As Boolean = False) As String
```

- [ ] **Step 1:** أنشئ الفرع، واكتب السكربت بـ `CHANGES` فارغة واستيراد `svcSearch`، وعدّل `check.py`.
- [ ] **Step 2: الاختبارات.** الأسماء: `Ahmad Khaled`، `Khaled Ahmad`، `Ahmad`، `Ahmed Khaled`، `Sami`. القيم المتوقعة للنسب تُؤخذ من تشغيل النسخة المنشورة قبل التعديل، لا من الكود الجديد.

| الاختبار | المتوقع |
|---|---|
| `similar/as before` | Similarity بحد 80% وBest 3: الأسماء والنسب والترتيب نفسها كما قبل، بشكل `name;NN%` |
| `similar/name only` | `showScore=False`: الاسم وحده |
| `similar/separator` | ` - ` يعطي `Ahmad Khaled - 100%`، والفارغ يعيد `Type a separator.` ولا يكتب |
| `similar/keywords` | `Khaled Ahmad` يطابق الاسمين الأولين فقط، والأعلى نسبة أولًا |
| `similar/in order` و`straight` | `Khaled Ahmad` يطابق `Khaled Ahmad` فقط |
| `similar/whole words` | `Ahma` لا يطابق شيئًا، ومع Keywords يطابق ثلاثة |
| `similar/fuzzy` | `Ahmad Khaled` يطابق أيضًا `Ahmed Khaled` |
| `similar/exact` | `ahmad` يطابق `Ahmad` فقط |
| `similar/minimum ignored` | Keywords بحد 100%: `Ahmad` يجد `Ahmad Khaled` |
| `similar/exclamation` | `!Ahmad` مع Keywords يعطي نتائج `Ahmad` نفسها |

- [ ] **Step 3:** شغّل `uv run --with pywin32 python tools/similar_names.py` ثم `uv run --with pywin32 python tools/check.py advanced-copy similar`. المتوقع: فشل الحالات.
- [ ] **Step 4: التنفيذ.** يبقى طريق Similarity كما هو. لغيره: `svcSearch.FoldedTexts` مرة واحدة لأسماء القائمة بعد Settings list، ثم `svcSearch.MatchingRows` لكل اسم محدد بعد حذف `!`، ثم حساب النسبة للمطابق فقط بحد 0 و`KeepBest`. النتيجة ذات النسبة 0 تبقى. لا يُستخدم مختصر `exactKeys` إلا مع Similarity.
- [ ] **Step 5:** أعد الأمرين. المتوقع: `WRONG: 0`.
- [ ] **Step 6:** قِس Fuzzy على 1,000 اسم مقابل 1,000 واذكر الزمن في التقرير.
- [ ] **Step 7:** أودِع: `Match similar names with the search algorithms`.

### Task 2: القائمة المنسدلة والتراجع

**Interfaces:**
- Consumes: `FuzzyMatch` من المهمة 1.
- Produces: `Public Sub KeepDropdowns(ByVal block As Range)` في `coreUndo`. تُستدعى بعد `WriteChanged` وقبل تغيير القيود، ويعيدها `UndoLast`، ويمسحها `Forget`.

- [ ] **Step 1: الاختبارات**

| الاختبار | المتوقع |
|---|---|
| `dropdown/list` | الخلية `Ahmad Khaled\|100%`، والقائمة النتائج مرتبة بفاصل Excel، و`ShowError=False`، ولا كتابة في العمود التالي |
| `dropdown/name only` | العناصر أسماء فقط، ولا يُفحص الفاصل |
| `dropdown/separator refused` | `;` و`,` وفاصل Excel: `The separator of a dropdown can't hold a comma or Excel's list separator (;).` ولا يُكتب شيء |
| `dropdown/253` | قائمة 253 حرفًا تُقبل كاملة. عند 254 يُترك العنصر الأخير وتقول الرسالة `1 match did not fit in 1 dropdown.` |
| `dropdown/quotes` | كل `"` بحرفين في الحد |
| `dropdown/bad items` | أسماء فيها `,` أو `;` أو سطر جديد أو تبدأ بـ `=`: ليست في القائمة، وتُحسب، والأفضل منها يُكتب في الخلية |
| `dropdown/saved` | حفظ وفتح `.xlsx` و`.xlsb`: عدد العناصر ونصوصها كما هي |
| `dropdown/run again` | قوائم جديدة محل القديمة، وصف بلا نتائج خليته فارغة بلا قائمة |
| `dropdown/protected` | رسالة تبدأ بـ `Stopped:`، والقيم والقوائم كما كانت |
| `dropdown/undo` | تعود القيم، وتعود القيود السابقة: قائمة، وعدد بين قيمتين برسالته، ومرجع نسبي والخلية النشطة في مكان آخر. الخلية بلا قيد تعود بلا قيد |
| `dropdown/flat leaves` | النتيجة المسطحة لا تغير قائمة موجودة |

- [ ] **Step 2:** شغّلها. المتوقع: فشل.
- [ ] **Step 3: التنفيذ.** يُجرَّب كل عنصر بالترتيب: يدخل إن اتسع، وإلا يُترك ويُجرَّب ما بعده. رسالة الجمع: `N matches did not fit in M dropdowns.`
- [ ] **Step 4:** أعد البناء وشغّل `check.py advanced-copy`. المتوقع: `WRONG: 0`.
- [ ] **Step 5:** أودِع: `Write similar names into a dropdown`.

### Task 3: النموذج

**Interfaces:**
- Consumes: `FuzzyMatch` كاملة.
- Produces على `pgLookups`: `cboFuzzyAlgorithm`، `chkFuzzyShowScore`، `txtFuzzySeparator`، `chkFuzzyDropdown`.

- [ ] **Step 1: الاختبارات** بطريقة `tests/reconciler/form.py`: نسخة من الإضافة يُستبدل فيها ما يفتح نافذة.

| الاختبار | المتوقع |
|---|---|
| `form/defaults` | Similarity، وShow % مفعّل، و`;`، والقائمة مطفأة، وسبعة عناصر |
| `form/disabled` | غير Similarity يعطل `txtFuzzyScore` و`chkFuzzyEveryLetter`. إطفاء Show % يعطل الفاصل |
| `form/dropdown` | التفعيل: `;`←`\|` و1←5. الإطفاء: `\|`←`;`. فاصل آخر أو Best آخر لا يتغير |
| `form/passes` | الضغط يمرر القيم الأربع إلى `FuzzyMatch` كما اختيرت |
| `form/layout` | لا أداة فوق أخرى في `pgLookups`، وكلها داخل الصفحة |

- [ ] **Step 2:** شغّلها. المتوقع: فشل.
- [ ] **Step 3: التنفيذ.** سطر جديد تحت أدوات `btnFuzzy`. ينزل كل ما كان تحت `sepIndex` بمقدار واحد، محسوبًا من المواضع الحالية لا من أرقام ثابتة، لأن جلسات أخرى قد تنقل الأدوات. تلميح كل خوارزمية من `svcSearch.AlgorithmHelp`.
- [ ] **Step 4:** أعد البناء وشغّل `check.py advanced-copy`. المتوقع: `WRONG: 0`. التقط صورة للصفحة وافحصها.
- [ ] **Step 5:** أودِع: `Add the similar names options to the form`.

### Task 4: النشر

- [ ] **Step 1:** تأكد أن الجلسات الأخرى أودعت تعديلاتها على `addins/Advanced Copy.xlam`. إن لم تفعل، توقف واسأل صاحب المشروع.
- [ ] **Step 2:** ادمج آخر نسخة في الفرع، وأعد تشغيل `similar_names.py` عليها. إن توقف بسبب مقطع تغير، حدّث المقطع ولا تستبدل الوحدة.
- [ ] **Step 3:** شغّل كل اختبارات `advanced-copy`، ومنها اختبارات الجلسات الأخرى. المتوقع: `WRONG: 0`.
- [ ] **Step 4:** أضف قسم «Find similar names» إلى README: الخيارات الأربعة، ومعنى النسبة مع خوارزميات Search، وما يُترك من القوائم.
- [ ] **Step 5:** شغّل السكربت مع `--publish` وأودِع: `Publish the similar names options`.
