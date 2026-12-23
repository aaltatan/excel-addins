# Reconciler Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** إضافة `Reconciler.xlam` تطابق جدولين بالمبالغ وتكتب تقريرًا قابلًا للمراجعة، مع أداة البناء والفحص التي ستستخدمها Recipes أيضًا.

**Architecture:** المحرك `svcReconcile` يعمل من مصفوفات إلى مصفوفات. وحدة تقرأ النطاقات، وأخرى تكتب التقرير وتطبق القرارات. تبني `tools/build.py` ملف `.xlam` عبر Excel، وتأخذ وحدات `core*` من `addins/Advanced Copy.xlam` المنشور.

**Tech Stack:** VBA، وExcel لويندوز، وPython 3.13 مع pywin32 عبر `uv`.

**Spec:** `docs/superpowers/specs/2026-12-23-reconciler-design.md`

## Global Constraints

- الجدولان الأصليان لا يتغيران أبدًا، ولا تُثبَّت أي إضافة في Excel المستخدم أثناء العمل.
- لا يُحسم التعادل تلقائيًا، ومجموعات واحد لعدة مقترحة دائمًا.
- الافتراضيات: سماحية المبلغ 0، والتاريخ 3 أيام، وأكبر مجموعة 5، والإشارة متماثلة.
- المبالغ من نوع `Currency`.
- واجهة الإضافة وREADME بالإنجليزية كالحالي. أي نص عربي في وحدات VBA الجديدة يُكتب بـ `ChrW`.
- كود VBA وPython: سطر فارغ بين العبارات، وقبل `return` وحول الكتل، كما في الوحدات الحالية. ولكل وحدة تعليق رأس قصير و`Option Explicit`، وللوحدات القياسية غير `uiAddin` أيضًا `Option Private Module`.
- الإجراءات التي تستدعيها الاختبارات **تعيد رسالة ولا ترفع خطأ**: الخطأ تحت `Application.Run` يفتح نافذة ولا يعود. لذلك يغلف كل إجراء عام في `svc*` عمله بـ `On Error GoTo Failed`.
- كل سكربت يفتح Excel خاصًا به بـ `DispatchEx` ويغلقه في `finally`، ولا يمس نسخة Excel المفتوحة لدى المستخدم.
- التواريخ من pywin32 تُمرر أرقامًا تسلسلية، لا `datetime`، لأن المنطقة الزمنية تزيحها.

## Review Focus

1. بيان أو مرجع يبدأ بـ `=` أو `+`: يظهر نصًا في التقرير ولا يصبح صيغة (المهمة 4).
2. مرجع واحد بمبلغين مختلفين: يبقى غير مطابق مع ملاحظة تشرح السبب (المهمة 2).
3. جدول فيه تاريخ فارغ في بعض الصفوف: لا يُؤكد بالمبلغ وحده (المهمة 2).
4. صفوف يخفيها فلتر: تدخل في المطابقة (المهمة 4).
5. فرز ورقة Suggested أو تصفيتها قبل تطبيق القرارات: لا يتغير الناتج (المهمة 5).

## قرارات حُسمت هنا

- **المصدر:** تُصدَّر الوحدات المشتركة من `Advanced Copy.xlam` عند كل بناء، فلا نسخة ثانية منها في المستودع. جُرّب ذلك: المشروع غير محمي، و`coreRange` و`svcDates` عادتا مطابقتين بعد التصدير والاستيراد.
- **الفحص يعمل على الجهاز نفسه** لأن التصدير يستخدم ترميز النظام (العربية فيه سليمة هنا).
- **العدّ المتحفظ:** المرشح ذو المرجع المختلف يُحسب عند تحديد «مرشح وحيد»، فيمنع التأكيد.
- **حد المحاولات:** 20,000 لكل صف و5,000,000 للتشغيل كله، حتى لا تطول مرحلة المجموعات.

## الملفات

| الملف | المسؤولية |
|---|---|
| `tools/build.py` | بناء `.xlam` من المصدر |
| `tools/check.py` | تشغيل ملفات الحالات داخل نسخة مؤقتة |
| `src/reconciler/svcReconcile.bas` | محرك المطابقة وفحص حفظ الصفوف |
| `src/reconciler/svcReconcileInput.bas` | من نطاق إلى مصفوفة |
| `src/reconciler/svcReconcileReport.bas` | التقرير وتطبيق القرارات |
| `src/reconciler/frmReconciler.vba` و`frmReconciler.json` | كود النموذج وتصميمه |
| `src/reconciler/uiAddin.bas` و`ThisWorkbook.vba` | الماكرو والاختصار |
| `tests/reconciler/*.py` | الحالات |

---

### Task 1: أداة البناء والفحص

**Files:**
- Create: `tools/build.py`, `tools/check.py`, `src/reconciler/uiAddin.bas`, `src/reconciler/ThisWorkbook.vba`, `tests/reconciler/core.py`
- Modify: `.gitignore` (إضافة `build/` و`__pycache__/`)

**Interfaces:**
- Produces:
  - `uv run --no-project -p 3.13 --with pywin32 python tools/build.py <name>` ينتج `build/<Title>.xlam`، ومع `--publish` ينسخه إلى `addins/`.
  - `ADDINS` في `build.py`: قاموس `name -> {"title", "section", "shared": [...], "references": [...]}`.
  - `uv run --no-project -p 3.13 --with pywin32 python tools/check.py <name> [prefix ...]` يطبع `WRONG: n` ويخرج بالرمز 1 إن كان n أكبر من 0.
  - ملف الحالات يعرّف `CASES = {"name": function(t)}`، حيث `t.ws` ورقة جديدة، و`t.app`، و`t.run("svcX.Proc", *args)`، و`t.put(address, rows)`، و`t.same(got, expected, label)`، و`t.tmp` مجلد مؤقت.

- [ ] **Step 1: اكتب الحالة الفاشلة** في `tests/reconciler/core.py`

```python
def shared_modules_work(t):
    t.put("A1", [["x"], ["'007"]])

    t.same(t.run("coreRange.ValuesOf", t.ws.Range("A1:A2")), (("x",), ("007",)), "values")


CASES = {"core/shared": shared_modules_work}
```

- [ ] **Step 2: اكتب `tools/check.py`** بالواجهة أعلاه. يفتح `build/<Title>.xlam` للقراءة فقط، والأحداث متوقفة، ولكل حالة ورقة في مصنف جديد لا يُحفظ.

- [ ] **Step 3: شغّله وتأكد من الفشل**

Run: `uv run --no-project -p 3.13 --with pywin32 python tools/check.py reconciler`
Expected: خروج بخطأ يذكر أن `build/Reconciler.xlam` غير موجود.

- [ ] **Step 4: اكتب `tools/build.py`** بهذا الترتيب:
  1. ينسخ `addins/Advanced Copy.xlam` إلى `build/` ويفتح النسخة، ويصدّر وحدات `shared` إلى مجلد مؤقت.
  2. ينشئ مصنفًا جديدًا ويستوردها مع كل `.bas` و`.cls` من `src/<name>/`. ملفات المصدر UTF-8، فتُحوَّل إلى ترميز النظام قبل الاستيراد، ويتوقف البناء إن وُجد حرف لا يمثله.
  3. يستبدل في `coreMemory` قيمة `SECTION_NAME` بقيمة `section`، ويتوقف إن لم يجد السطر مرة واحدة بالضبط.
  4. لكل `frmX.json` ينشئ UserForm ويضيف عناصره، ثم يضع كود `frmX.vba`. الصيغة: `{"caption", "width", "height", "controls": [{"type", "name", "caption", "left", "top", "width", "height", "tip", "group", "default"}]}`.
  5. يضيف `references` بالـ GUID، ويضع كود `ThisWorkbook.vba`، ويضبط `Title` للمصنف، ويحفظ بالصيغة 55 (`xlOpenXMLAddIn`).

  `ADDINS["reconciler"]`: العنوان `Reconciler`، والقسم `Reconciler`، والمشترك `coreAppState, coreErrors, coreMemory, coreRange, coreText, coreUndo`، والمراجع فارغة.

- [ ] **Step 5: اكتب `ThisWorkbook.vba` و`uiAddin.bas`** بنمط Advanced Copy: `OnKey "^+m"` يشغّل `show_rc`، ويُلغى عند الإغلاق. يعرض `show_rc` مؤقتًا رسالة باسم الإضافة، وتستبدلها المهمة 6.

- [ ] **Step 6: ابنِ وافحص**

Run: `uv run --no-project -p 3.13 --with pywin32 python tools/build.py reconciler` ثم أمر `check.py`
Expected: `WRONG: 0`

- [ ] **Step 7: Commit** — `git commit -m "Add build and check tools"`

### Task 2: المطابقة المؤكدة والمقترحات واحدًا لواحد

**Files:**
- Create: `src/reconciler/svcReconcile.bas`, `tests/reconciler/match.py`

**Interfaces:**
- Consumes: `coreText.LetterSimilarity(ByRef Byte(), ByRef Byte(), Double) As Double`
- Produces:

```vba
' rowsA / rowsB: 1-based (n, 5) = source row, amount, date serial or Empty, reference, description; Empty when no rows
' settings: 0-based (0..5) = amount tolerance, date tolerance, group limit, opposite signs,
'           tries per row, tries in all
' Result: 1-based (m, 6) = category, id, side, row index in rowsA/rowsB, rule, note
Public Function Reconcile(ByVal rowsA As Variant, ByVal rowsB As Variant, ByVal settings As Variant) As Variant
Public Function ConservationError(ByVal rowsA As Variant, ByVal rowsB As Variant, ByVal results As Variant) As String
```

  - الفئات: `Matched` و`Suggested` و`Unmatched` و`Warning`، وعند الخطأ صف واحد `Error` ورسالته في note.
  - القواعد: `Reference`، و`Amount and date`، و`Several candidates`، و`Different references`، و`No date`، و`One to many`، و`Many to one`.
  - صف نتيجة لكل صف من A أو B، فالمطابقة الواحدة صفان بالرقم `id` نفسه.

- [ ] **Step 1: اكتب الحالات الفاشلة.** اكتب في الملف مساعدًا `found(t, a, b, **settings)` يمرر الصفوف ويعيد مجموعة `(category, rule, أرقام A, أرقام B)`، ويتحقق في كل حالة أن `ConservationError` تعيد `""`.

| الحالة | A (مبلغ، تاريخ، مرجع) | B | المتوقع |
|---|---|---|---|
| reference | 100, 46000, "R1" | 100, 46030, "R1 " | Matched / Reference |
| reference amount differs | 100, 46000, "R1" | 90, 46000, "R1" | الاثنان Unmatched، وnote = `Same reference, different amount` |
| amount and date | 100, 46000, "" | 100, 46003, "" | Matched / Amount and date |
| date limit | 100, 46000, "" | 100, 46004, "" | الاثنان Unmatched |
| tie | 100, 46000, "" | صفان: 100, 46000, "" | اقتراحان Several candidates، لا Matched |
| references differ | 100, 46000, "R1" | 100, 46000, "R2" | Suggested / Different references |
| blank date | 100, فارغ, "" | 100, 46000, "" | Suggested / No date |
| tolerance | 100, 46000, "" مع سماحية 0.05 | 100.05 ثم 100.06 | الأول Matched والثاني Unmatched |
| cents | 0.1 + 0.2 | 0.3 | Matched |
| opposite signs | 100 مع الإشارة معكوسة | -100 | Matched |
| empty side | 100 | لا صفوف | A Unmatched |
| top three | 100 | خمسة صفوف متعادلة | 3 اقتراحات لصف A، والباقي من B في Unmatched |
| closest first | 100, 46000 | 46002 ثم 46001 | الاقتراح الأول للتاريخ 46001 |
| description breaks tie order | البيان `Water bill` | `Rent` ثم `Water bil` | الاقتراح الأول `Water bil` |

- [ ] **Step 2: شغّل وتأكد من الفشل** (`Cannot run the macro`).
- [ ] **Step 3: نفّذ `Reconcile` للمراحل 1–3 و5، و`ConservationError`.** المراجع في قاموس، والمبالغ في فهرس مرتب مع بحث ثنائي، فلا تُقارن كل الأزواج. الترتيب: فرق المبلغ، ثم الأيام، ثم تشابه البيان، ثم رقم الصف. `ConservationError` تتحقق أن كل صف في فئة واحدة وأن مجموع مبالغ الفئات يساوي مجموع الجدول، مع عدّ الصف المقترح مرة واحدة.
- [ ] **Step 4: أضف حالة `conservation catches a lost row`:** احذف صفًا من النتائج، والمتوقع رسالة تذكر الجهة ورقم الصف.
- [ ] **Step 5: ابنِ وافحص.** Expected: `WRONG: 0`
- [ ] **Step 6: Commit** — `git commit -m "Add reconciliation engine"`

### Task 3: واحد لعدة وعدة لواحد

**Files:**
- Modify: `src/reconciler/svcReconcile.bas`
- Create: `tests/reconciler/groups.py`

**Interfaces:**
- Produces: القاعدتان `One to many` و`Many to one` في `Reconcile` نفسها. وصف `Warning` لكل صف لم يكتمل بحثه، وفيه الجهة ورقم الصف.

- [ ] **Step 1: اكتب الحالات الفاشلة**

| الحالة | المدخل | المتوقع |
|---|---|---|
| one to many | A 100؛ B 60، 40 | Suggested / One to many |
| many to one | A 60، 40؛ B 100 | Suggested / Many to one |
| with a fee | A 95؛ B 100، -5 | Suggested / One to many |
| group limit | A 6؛ B ستة صفوف بمبلغ 1، والحد 5 | الكل Unmatched |
| outside dates | A 100 في 46000؛ B 60 في 46000 و40 في 46010 | الكل Unmatched |
| no dates | المدخل الأول دون تواريخ | الكل Unmatched |
| three solutions | A 10؛ B 5، 5، 5، 5 | 3 اقتراحات بالضبط |
| confirmed stay out | A 100 مرجع R1، وA 60؛ B 100 مرجع R1، و40، و20 | R1 Matched، ومجموعة من 40 و20 فقط |
| tries run out | 25 صفًا في B لا يبلغ أي مجموع منها الهدف، وtries per row = 10 | صف Warning واحد |

- [ ] **Step 2: شغّل وتأكد من الفشل.**
- [ ] **Step 3: نفّذ المرحلة 4** على الصفوف التي ليس لها مطابقة ولا اقتراح. انقل فكرة البحث من `svcNumbers.WriteSumCombinations` (الأكبر أولًا، وتقليم بأدنى وأعلى مجموع ممكن) مع قصرها على 2 إلى حد المجموعة من الصفوف.
- [ ] **Step 4: ابنِ وافحص.** Expected: `WRONG: 0`
- [ ] **Step 5: قِس السرعة.** أضف حالة `speed/10000`: 10,000 صف في كل جهة ببذرة عشوائية ثابتة، 80% منها بمراجع متطابقة، و10% بمبالغ مكررة، و10% بلا مقابل. Expected: أقل من 60 ثانية. إن تجاوزتها، سجّل الزمن الحقيقي وأبلغ المستخدم، ولا تغيّر الهدف.
- [ ] **Step 6: Commit** — `git commit -m "Suggest one-to-many groups"`

### Task 4: قراءة النطاقات وكتابة التقرير

**Files:**
- Create: `src/reconciler/svcReconcileInput.bas`, `src/reconciler/svcReconcileReport.bas`, `tests/reconciler/report.py`

**Interfaces:**
- Consumes: `Reconcile` و`ConservationError`
- Produces:

```vba
' columns: 0-based (0..5) = amount, debit, credit, date, reference, description; 0 = not given
' Result: Array(message, rows (n, 5), skipped (k, 3) = source row, value, reason)
Public Function ReadTable(ByVal source As Range, ByVal columns As Variant) As Variant          ' svcReconcileInput

' "" when done (the report is the new active workbook), else the reason
Public Function ReconcileRanges(ByVal rangeA As Range, ByVal columnsA As Variant, ByVal rangeB As Range, _
                                ByVal columnsB As Variant, ByVal settings As Variant) As String  ' svcReconcileReport
```

أعمدة الأوراق، بهذا الترتيب:

- **Matched:** Match, Rule, Side, Row, Date, Amount, Reference, Description, Amount difference, Days difference
- **Suggested:** Accept, Suggestion, Reason, ثم من Side إلى Days difference
- **Unmatched:** Side, Row, Date, Amount, Reference, Description, Note
- **Skipped:** Side, Row, Value, Reason
- **Summary:** جدول الفئات بالعدد والمجموع لكل جهة، ثم الإعدادات، ثم التحذيرات

- [ ] **Step 1: اكتب الحالات الفاشلة**
  - `read/debit credit`: مدين 100 ثم دائن 40 ← المبلغان 100 و-40.
  - `read/skipped`: مبالغ فارغ، و0، و"abc"، و`=NA()` ← أربعة صفوف في skipped بالأسباب `Empty` و`Zero` و`Not a number` و`Error`.
  - `read/filtered`: فلتر يخفي صفين ← كل الصفوف مقروءة.
  - `read/whole column`: النطاق `A:F` ← يتوقف عند آخر صف مستخدم.
  - `read/no rows`: عناوين فقط ← الرسالة `The table holds no rows under its header.`
  - `report/sheets`: أسماء الأوراق `["Summary", "Matched", "Suggested", "Unmatched", "Skipped"]`.
  - `report/text stays text`: بيان `=1+1` ومرجع `007` ← النص نفسه و`HasFormula` تساوي False.
  - `report/source untouched`: صيغ الجدولين قبل التشغيل وبعده متساوية.
  - `report/totals`: مجاميع Summary لكل جهة تساوي مجموع عمودها.
- [ ] **Step 2: شغّل وتأكد من الفشل.**
- [ ] **Step 3: نفّذ الإجراءين.** يُستدعى `ConservationError` قبل إنشاء المصنف، ورسالته تلغي التقرير. عمودا Reference وDescription بتنسيق `@` قبل الكتابة، وكل ورقة تُكتب دفعة واحدة. لعمود Accept قائمة `Yes`. يحمل التقرير خاصية مخصصة `ReconcilerReport` قيمتها 1.
- [ ] **Step 4: ابنِ وافحص.** Expected: `WRONG: 0`
- [ ] **Step 5: Commit** — `git commit -m "Write the reconciliation report"`

### Task 5: تطبيق القرارات

**Files:**
- Modify: `src/reconciler/svcReconcileReport.bas`
- Create: `tests/reconciler/decisions.py`

**Interfaces:**
- Produces:

```vba
Public Function IsReport(ByVal book As Workbook) As Boolean
Public Function ApplyDecisions(ByVal report As Workbook) As String   ' "" or why nothing changed
```

- [ ] **Step 1: اكتب الحالات الفاشلة**
  - `accept/moves`: ‏Yes على أحد صفوف الاقتراح يكفي ← ينتقل كله إلى Matched بقاعدة `Accepted by user`.
  - `accept/rivals`: قبول واحد من اقتراحين لصف A ← يُحذف الآخر، ويظهر صف B المتروك في Unmatched.
  - `accept/conflict`: قبول الاثنين ← رسالة، ومحتوى الأوراق كما كان، وصفوفهما ملونة بـ `coreRange.HIGHLIGHT_COLOR`.
  - `accept/sorted`: فرز Suggested حسب Amount وتصفيتها قبل التطبيق ← نتيجة `accept/rivals` نفسها.
  - `accept/none`: لا Yes ← `Type Yes in the Accept column first.`
  - `accept/reopened`: حفظ التقرير `.xlsx` في `t.tmp` وإغلاقه وفتحه ← `IsReport` تساوي True والتطبيق يعمل.
  - `accept/totals`: مجاميع Summary صحيحة بعد التطبيق.
- [ ] **Step 2: شغّل وتأكد من الفشل.**
- [ ] **Step 3: نفّذ.** اقرأ الأوراق إلى مصفوفات، واحسب الحالة الجديدة وتحقق من المجاميع، ثم اكتب. لا تُمس الخلايا قبل نجاح الفحص.
- [ ] **Step 4: ابنِ وافحص.** Expected: `WRONG: 0`
- [ ] **Step 5: Commit** — `git commit -m "Apply accepted suggestions"`

### Task 6: النموذج والنشر

**Files:**
- Create: `src/reconciler/frmReconciler.json`, `src/reconciler/frmReconciler.vba`, `addins/Reconciler.xlam`
- Modify: `src/reconciler/uiAddin.bas`, `README.md`

**Interfaces:**
- Consumes: `ReconcileRanges` و`IsReport` و`ApplyDecisions` و`coreMemory`

- [ ] **Step 1: صمّم النموذج.** جزآن متماثلان A وB: زر `Pick a range`، وقوائم Amount وDebit وCredit وDate وReference وDescription تُملأ من العناوين وأولها `(none)`. ثم Signs والسماحيتان وأكبر مجموعة، وزر Reconcile. اختيار Amount يعطّل Debit وCredit.
- [ ] **Step 2: اكتب كود النموذج.** يتحقق أن الأرقام غير سالبة وأن لكل جهة مبلغًا، ويحفظ الاختيارات بـ `coreMemory`. استخدم أسلوب `AskRange` في Advanced Copy لاختيار النطاق، وأخفِ النموذج قبل أي رسالة ثم أغلقه (`Unload Me` أولًا يجعل الرسالة لا تظهر).
- [ ] **Step 3: أكمل `show_rc`:** إن كان المصنف النشط تقريرًا، يسأل `Apply the accepted suggestions?`، وإلا يفتح النموذج. الخطأ إلى `coreErrors.HandleFailure`.
- [ ] **Step 4: افحص الاختصار Ctrl+Shift+M** في قائمة اختصارات Excel الرسمية من Microsoft. إن كان مستخدمًا فاذكر ما يحل محله في README، كما يفعل الآن مع Ctrl+Shift+G.
- [ ] **Step 5: جرّب يدويًا** في Excel منفصل على ملف نموذجي مصنوع: اختيار النطاقين، والتشغيل، وقبول اقتراح، والتطبيق، والإلغاء من نافذة النطاق. Debug › Compile بلا أخطاء.
- [ ] **Step 6: حدّث README:** صف في الجدول، والعدد في المقدمة وعنوان الخيار الأول.
- [ ] **Step 7: ابنِ بـ `--publish` وشغّل كل الحالات.** Expected: `WRONG: 0`، و`git status` لا يظهر تغيرًا في الإضافات الثماني.
- [ ] **Step 8: Commit** — `git commit -m "Add Reconciler add-in"`
