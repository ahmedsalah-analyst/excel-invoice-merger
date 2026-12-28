<div dir="rtl">

# دمج فواتير Excel

**أداة Python بتجمع مئات شيتات المستخلصات المتفرّقة في جدول واحد نضيف، وداشبورد بيحلّله.**

في شركات المقاولات، كل مقاول باطن ليه ملف Excel، وكل مستخلص بيتعمل في شيت جديد جوّه الملف، وكل مشروع
ليه فولدر. ولما الإدارة تسأل «اتصرف كام لكل مقاول؟» أو «الأعمال الإضافية وصلت كام؟»، حد لازم يفتح عشرات
الملفات وينقل منها بإيده.

الأداة دي بتعمل ده لوحدها: **5,388 بند من 219 مستخلص في 41 ملف و3 مشاريع، في حوالي 5 ثواني.**
ولأن **شكل الملفات بيتوصف في ملف إعدادات**، نفس الأداة بتشتغل على أي شكل تاني — فواتير مبيعات، أوامر شراء،
كشوف… من غير ما تلمس الكود. **وملف الإعدادات ده مش لازم تكتبه بإيدك:** ارفع ملفاتك، واختار منها شيت واحد
نموذج، وعلّم على اللي محتاجه — والأداة بتكتب ملف الإعدادات من العلامات.

<p align="center"><img src="docs/images/tool.png" width="90%" alt="صفحة الأداة"></p>

## بتعمل إيه

```
المستخلصات/
├── 24-01 - مشروع أ/          ← فولدر لكل مشروع
│   ├── مستخلص مقاول - (…).xlsx  ← ملف لكل مقاول
│   │     ├── Invoice.01       ← شيت لكل مستخلص
│   │     └── Invoice.02 …
│   └── …
└── …                    ──►  جدول واحد (41 عمود) + تقرير جودة البيانات
```

- **بتقرا بالاسم مش بالمكان:**
  - بتدوّر على «أسم المشروع»، و«رقم المستخلص»، و«بيان الأعمال»… بمطابقة تقريبية (`rapidfuzz`).
  - فلو الشيت اتزق صف أو عمود، أو اتكتبت «اسم» بدل «أسم» أو «قيمه» بدل «قيمة»، القراءة مش بتبوظ.
- **بتفهم الشيت:**
  - الرأس: المشروع، والمقاول، والتاريخ، والعقد.
  - الأقسام: أعمال تعاقدية، وأعمال إضافية، وخصومات.
  - عناوين «العنصر — النطاق»، وسطور الإجمالي، والذيل: الضرايب وملاحظاتها.
- **بتلاقي القيمة جنب الكلمة في أي شكل:** على يمينها، أو تحتها (صف كلمات وتحته صف قيم)، أو في نفس الخانة
  («رقم الأمر: 5012»).
- **بتنضّف:**
  - الأرقام العربي (١٢٥٫٥).
  - الأرقام المكتوبة كنص (12,500.5)، أو جنبها عملة («1,250 ج.م»، «EGP 1,250»، «$1,250»)، والسالب بين قوسين («(1,250)»).
  - التواريخ المكتوبة كنص أو كرقم (13/08/2025، 45882)، أو باسم الشهر («9 فبراير 2026»، «9 شباط 2026»)، أو بسنة برقمين (09-02-26).
  - المسافات الزيادة.
  - والكود زي «ITM-401» بيفضل كود (مش بيتقري رقم).
- **بتربط بملف المقاولين بكود المقاول.** ولو الكود مش مكتوب، بتجيبه من الاسم.
- **مش بتسكت على المشاكل:**
  - كل شيت اتخطّى، وكل قيمة اتصلّحت، وكل حاجة محتاجة مراجعة، متسجّلة في تقرير بمكانها بالظبط.
  - القيمة اللي مش مفهومة (زي «حوالي عشرة» في عمود أرقام) مش بتتخمّن: بتطلع «محتاج مراجعة» باسم العمود ورقم الصف.
  - **فحص اختياري:** رقم المستند المتكرر في أي ملف، والإجمالي المكتوب اللي مش بيساوي مجموع البنود (+ الضريبة).
  - وكل سطر في الناتج فيه «مكان الملف»: المشروع › الملف › الشيت (صف).
- **بتحترم البيانات الشخصية:** الرقم القومي للمقاول بيتقرا عشان يتعرّف، بس مش بيطلع في الناتج.

## شكل جديد؟ علّم على شيت نموذج

في صفحة العرض اختار **«من ملف نموذج (علّم على شيت من ملفاتك)»**:

1. ارفع ملف **zip** فيه ملفاتك (ومعاه الملف المرجعي لو عايز الربط بالكود).
2. اختار **ملف وشيت** منهم يبقى النموذج.
3. الأداة بتطلّع منه لوحدها كل «كلمة ← قيمة» فوق الجدول وتحته، وأعمدة الجدول، ونوع كل قيمة.
   انت تعلّم ✔ على اللي محتاجه، وتغيّر اسم العمود في الناتج لو عايز، وتعلّم «لازم تكون موجودة» (رقم المستند والتاريخ
   متعلّم عليهم من الأول — كده شيتات الملخص والملاحظات بتتخطّى)، وتضيف «كلمات تانية» لو ملفات تانية كاتبة نفس
   الكلمة بشكل مختلف.
4. حاجة مش في اللستة؟ **اضغط على خانتها في الشيت** وضيفها.
5. اختياري: **الفحص** (رقم المستند / الإجمالي / عمود قيمة الصنف / الضريبة)، و**الربط بملف مرجعي**.
6. **«جرّب على النموذج»** يوريك سطور الشيت النموذج قبل ما تجمع، و**«تحميل الإعدادات»** بيحفظ العلامات في ملف
   `.toml` — وترفعه المرة الجاية في «عندي إعدادات محفوظة» والعلامات ترجع زي ما هي.

باقي الملفات بتتقري **بالكلمة** (في أي مكان جنبها)، ولو الكلمة مش موجودة خالص في شيت، القيمة بتتقري **من
مكانها في النموذج** — وده بيتكتب في تقرير الجودة.

<p align="center"><img src="docs/images/model.png" width="80%" alt="العلامات على شيت نموذج"></p>

## ملف الإعدادات

العلامات بتتحفظ في ملف `.toml` بيقول للأداة تدوّر على إيه. وفيه ملفين جاهزين في فولدر [`profiles/`](profiles):
[المستخلصات](profiles/مستخلصات.toml) و[فواتير المبيعات](profiles/فواتير_مبيعات.toml) (شكل مختلف خالص،
وليه بيانات وهمية برضه). وممكن تكتب الملف بإيدك كمان — مثلاً أوامر شراء:

</div>

```toml
name = "أوامر شراء"

[header]                       # خانات رأس الشيت: الكلمة اللي جنبها ← اسم العمود في الناتج
po       = { labels = ["رقم أمر الشراء"], type = "int", required = true, column = "رقم الأمر" }
date     = { labels = ["التاريخ"], type = "date", column = "التاريخ" }
supplier = { labels = ["المورد", "اسم المورد"], column = "المورد" }

[table]
anchor = ["البند"]             # صف عناوين الجدول
end    = ["الإجمالي"]          # الجدول بيخلص هنا

[table.columns]
item  = { labels = ["البند", "الصنف"], column = "البند" }
qty   = { labels = ["الكمية"], type = "number", column = "الكمية" }
price = { labels = ["السعر", "سعر الوحدة"], type = "number", column = "السعر" }

[footer]                       # خانات تحت الجدول (اختياري)
total = { labels = ["الإجمالي"], type = "number", column = "إجمالي الأمر" }

[checks]                       # فحص (اختياري): رقم الأمر المتكرر في أي ملف
doc_no = "po"
```

<div dir="rtl">

- **الأنواع:** `text` · `number` · `int` · `date` · `percent` — والتنضيف (أرقام عربي، تواريخ نصية…) بيتعمل حسب النوع.
- **`required = true`** على خانة أو أكتر: كده الأداة بتميّز شيت الشكل ده من أي شيت تاني في الملف وبتتخطّاه.
- **`cell = "C4"`** (اختياري): مكان القيمة في النموذج، لو الكلمة مش موجودة في شيت (بيتستخدم بس لو الشيت اتعرف بالكلمات).
- **`[checks]`**: `doc_no` (رقم المستند)، و`total` + `line_total` (الإجمالي وعمود قيمة الصنف)، و`plus` (زي الضريبة).
- **اختياري:** `[[sections]]` لأقسام جوّه الجدول، و`[groups]` لسطور عناوين جوّه القسم، و`[table.triples]` لأعمدة
  تحتها سابقة/حالية/إجمالية، و`[link]` للربط بملف مرجعي (بالكود، ولو ناقص بالاسم)، و`folder_column` عشان اسم
  الفولدر يطلع في الناتج.
- الكلمات بتتقارن **تقريبياً**: «فاتوره» = «فاتورة»، «الاجمالى» = «الإجمالي»، «وحده» = «الوحدة»، والنقطتين والمسافات مش فارقة.
  ولو ملف الإعدادات فيه غلط، الأداة بتقول فين بالظبط.
- في صفحة العرض: اختار شكل جاهز من القائمة، أو «من ملف نموذج». والداشبورد للأشكال التانية بيبقى
  تحليل عام: تختار القياس والتقسيم من أعمدة الملف.

### قبل وبعد

<p align="center"><img src="docs/images/before-after.png" width="90%" alt="شيت مستخلص والسطور اللي طلعت منه"></p>

### الداشبورد وجودة البيانات

<p align="center">
  <img src="docs/images/dashboard.png" width="62%" alt="الداشبورد">
  <img src="docs/images/phone.png" width="24%" alt="على الموبايل">
</p>
<p align="center"><img src="docs/images/quality.png" width="80%" alt="جودة البيانات"></p>

## التشغيل

</div>

```bash
python -m venv .venv
.venv\Scripts\pip install -r requirements-dev.txt

# صفحة العرض (الأداة + الداشبورد + جودة البيانات)
.venv\Scripts\streamlit run streamlit_app.py

# أو من سطر الأوامر (-p = ملف الإعدادات، -r = الملف المرجعي)
.venv\Scripts\python -m invoice_merger sample_data\المستخلصات -p مستخلصات -r sample_data\المقاولين.xlsx ^
    -o "output\جدول مقاولات الباطن.xlsx" --issues "output\تقرير المشاكل.xlsx"
.venv\Scripts\python -m invoice_merger sample_data\فواتير_مبيعات -p فواتير_مبيعات -r sample_data\العملاء.xlsx -o output\الفواتير.xlsx
.venv\Scripts\python -m invoice_merger --profiles       # ملفات الإعدادات الجاهزة

# الاختبارات (87)
.venv\Scripts\python -m pytest
```

<div dir="rtl">

## البيانات

**كل البيانات اللي في المستودع وهمية.**
- `tools/make_sample_data.py` بيعمل مستخلصات بنفس شكل وحجم مستخلصات حقيقية: 3 مشاريع، و23 مقاول، و219 مستخلص، و~5,400 بند.
- نسب الأقسام زي الحقيقية: 76% تعاقدية، و19% إضافية، و5% خصومات.
- الأسماء والمبالغ والأرقام القومية مخترعة.
- كام ملف فيهم **لخبطة مقصودة**: صفوف متزقّة، وإملاء مختلف، وأرقام عربي، وتواريخ نصية، وشيت فاضي، وكود مقاول ناقص أو غلط. والهدف إن التنضيف يبان.

وكمان `tools/make_invoices_sample.py` بيعمل فواتير مبيعات وهمية (4 فروع، 32 عميل، 173 فاتورة، 1,274 سطر)
بشكل مختلف خالص — عشان يثبت إن ملف الإعدادات كفاية لأي شكل.

```
.venv\Scripts\python tools\make_sample_data.py sample_data          # مستخلصات بلخبطة (--clean من غيرها)
.venv\Scripts\python tools\make_invoices_sample.py sample_data      # فواتير مبيعات
```

## الاختبارات

- **كل قيمة الأداة بتطلّعها بتتقارن بالقيمة الصح** اللي المولّد كتبها.
- **الملفات المتلخبطة لازم تطلّع نفس النتيجة بالظبط** زي النضيفة.
- **نفس الكلام لفواتير المبيعات** بملف إعداداتها، و**شكل جديد خالص (أوامر شراء) بملف إعدادات بس** من غير أي كود.
- **ملف نموذج:** أشكال الرأس التلاتة (يمين / تحت / نفس الخانة) بتتعرف، والأنواع بتتخمّن صح، والعلامات بتتحفظ
  وترجع زي ما هي، والضغط على خانة بيجيب الكلمة اللي جنبها. وفواتير المبيعات من شيت نموذج واحد **من غير ولا
  علامة** بتطلّع نفس نتيجة ملف الإعدادات الجاهز (173 شيت، 1,274 سطر).
- **الفحص:** الرقم المتكرر والإجمالي الغلط بيتلقوا، وفرق تقريب القروش مش بيتحسب غلط.
- وكمان:
  - غلطات ملف الإعدادات بتتشرح (الخانة ناقصة، نوع مش معروف، صيغة TOML…).
  - كل أشكال اللخبطة متسجّلة في تقرير الجودة.
  - الرقم القومي مش موجود في الناتج.
  - ملف Excel الناتج فيه نفس الـ 41 عمود.
  - الصفحات التلاتة بتشتغل من غير أخطاء، و«من ملف نموذج» من الرفع لحد الدمج (Streamlit AppTest).

## البنية

</div>

```
invoice_merger/      the tool (no UI)
  text.py            Arabic normalisation + fuzzy matching (rapidfuzz)
  clean.py           numbers and dates
  profile.py         loads and checks a profile (TOML): what to look for in a layout
  schema.py          the certificates' 41 output columns, units and taxes
  sheet.py           reads one sheet as the profile describes
  learn.py           builds a profile from a marked sample sheet (detect → marks → TOML → restore)
  merge.py           walks folders → files → sheets, links contractors, writes Excel
  __main__.py        command line
profiles/            one .toml per layout (certificates, sales invoices)
app_pages/           Streamlit pages: tool, dashboard (+ explore for any layout), quality; model_ui.py = sample marking
streamlit_app.py     the demo entry point
tools/               fake data generators (certificates, sales invoices)
sample_data/         the generated demo data
tests/               pytest
```

<div dir="rtl">

## الحدود

- الأداة بتفترض الشكل الشائع: **رأس فيه خانات، وتحته جدول بصف عناوين واحد** (أو صفين للأعمدة الثلاثية)، وذيل اختياري.
- شيت فيه أكتر من جدول، أو بيانات في أعمدة بعد العمود 30، محتاج تطوير في الكود.
- «من ملف نموذج» بيتعلّم من **شيت واحد**: لو ملفات تانية كاتبة الكلمة بشكل بعيد خالص («السادة» بدل «المورد»)،
  لازم تضيفها في «كلمات تانية». وصف عناوين الجدول لازم يبقى فيه 3 عناوين أو أكتر وتحته سطور فيها أرقام.
- حسابات المستخلصات الخاصة (الضرايب، كود المشروع، الوحدات) في الكود (`postprocess = "certificates"`)؛
  الأشكال التانية بتطلّع الأعمدة زي ما هي في ملف الإعدادات.

## النشر

ممكن الصفحة تتنشر ببلاش على **Streamlit Community Cloud**:
1. ارفع المستودع على GitHub.
2. من [share.streamlit.io](https://share.streamlit.io) اختار **New app**، وبعدين المستودع، والملف `streamlit_app.py`.
3. حط الرابط على الكارت في البورتفوليو.

</div>

---

## English

**A Python tool that merges hundreds of scattered Excel certificate sheets into one clean table, with a dashboard on top.**

Construction companies keep one Excel file per subcontractor and one sheet per payment certificate, with one folder per project. This tool walks those folders, reads every sheet and writes **one 41-column table** plus a data-quality report. On the demo data it reads 5,388 line items from 219 sheets in 41 files in about 5 seconds.

- **Works on any layout through a profile.** A small TOML file names the header fields, table columns, sections and footer to look for. Two ship with it: certificates and sales invoices. A new layout (for example purchase orders) needs a profile only, no code.
- **Learns a layout from a sample sheet.** Upload your files, pick one sheet, tick what you need (or click a cell), and the tool writes the profile. Saved settings load back with all marks. Values are found to the right of, below, or inside the label cell, with the sample cell as a fallback.
- **Reads by label, not by cell position.** Fuzzy matching (`rapidfuzz`) finds each field, so shifted rows and spelling variants still parse.
- **Understands the sheet:** header, contractual / additional / deduction sections, element–scope group rows, subtotals and the tax footer.
- **Cleans** Arabic-Indic digits, numbers stored as text or with a currency (`1,250 ج.م`, `EGP 1,250`), and text, serial or month-name dates (`9 فبراير 2026`).
- **Checks** (optional): duplicate document numbers and totals that do not match the sum of the lines (plus tax). Values it cannot read are flagged for review, not guessed.
- **Links contractors** by code. A missing code is recovered from the name.
- **Reports** every skipped sheet, fixed value and item to review with its exact location. Every output row records its source file, sheet and row.
- **Drops the contractor national ID** from the output.
- **Demo:** a Streamlit app in Arabic (RTL) with three pages: the tool, a Plotly dashboard and data quality.
- **Fake data only:** a generator makes data with the same shape and size as the real records, including deliberate mess.
- **87 tests.** Every extracted value is checked against the generators' ground truth (certificates and invoices). Messy files must give exactly the same result as clean ones, and a layout written from scratch must parse with a profile only. A profile learned from one unmarked sample sheet gives the same result as the built-in one.

Run it: `pip install -r requirements-dev.txt`, then `streamlit run streamlit_app.py`.

**License:** MIT.
