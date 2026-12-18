<div dir="rtl">

# دمج فواتير Excel

**أداة Python بتجمع مئات شيتات المستخلصات المتفرّقة في جدول واحد نضيف، وداشبورد بيحلّله.**

في شركات المقاولات، كل مقاول باطن ليه ملف Excel، وكل مستخلص بيتعمل في شيت جديد جوّه الملف، وكل مشروع
ليه فولدر. ولما الإدارة تسأل «اتصرف كام لكل مقاول؟» أو «الأعمال الإضافية وصلت كام؟»، حد لازم يفتح عشرات
الملفات وينقل منها بإيده.

الأداة دي بتعمل ده لوحدها: **5,388 بند من 219 مستخلص في 41 ملف و3 مشاريع، في حوالي 5 ثواني.**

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
- **بتنضّف:**
  - الأرقام العربي (١٢٥٫٥).
  - الأرقام المكتوبة كنص (12,500.5).
  - التواريخ المكتوبة كنص أو كرقم (13/08/2025، 45882).
  - المسافات الزيادة.
- **بتربط بملف المقاولين بكود المقاول.** ولو الكود مش مكتوب، بتجيبه من الاسم.
- **مش بتسكت على المشاكل:**
  - كل شيت اتخطّى، وكل قيمة اتصلّحت، وكل حاجة محتاجة مراجعة، متسجّلة في تقرير بمكانها بالظبط.
  - وكل سطر في الناتج فيه «مكان الملف»: المشروع › الملف › الشيت (صف).
- **بتحترم البيانات الشخصية:** الرقم القومي للمقاول بيتقرا عشان يتعرّف، بس مش بيطلع في الناتج.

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

# أو من سطر الأوامر
.venv\Scripts\python -m invoice_merger sample_data\المستخلصات -c sample_data\المقاولين.xlsx ^
    -o "output\جدول مقاولات الباطن.xlsx" --issues "output\تقرير المشاكل.xlsx"

# الاختبارات (29)
.venv\Scripts\python -m pytest
```

<div dir="rtl">

## البيانات

**كل البيانات اللي في المستودع وهمية.**
- `tools/make_sample_data.py` بيعمل مستخلصات بنفس شكل وحجم مستخلصات حقيقية: 3 مشاريع، و23 مقاول، و219 مستخلص، و~5,400 بند.
- نسب الأقسام زي الحقيقية: 76% تعاقدية، و19% إضافية، و5% خصومات.
- الأسماء والمبالغ والأرقام القومية مخترعة.
- كام ملف فيهم **لخبطة مقصودة**: صفوف متزقّة، وإملاء مختلف، وأرقام عربي، وتواريخ نصية، وشيت فاضي، وكود مقاول ناقص أو غلط. والهدف إن التنضيف يبان.

```
.venv\Scripts\python tools\make_sample_data.py sample_data          # بلخبطة
.venv\Scripts\python tools\make_sample_data.py sample_data --clean  # من غيرها
```

## الاختبارات

- **كل قيمة الأداة بتطلّعها بتتقارن بالقيمة الصح** اللي المولّد كتبها.
- **الملفات المتلخبطة لازم تطلّع نفس النتيجة بالظبط** زي النضيفة.
- وكمان:
  - كل أشكال اللخبطة متسجّلة في تقرير الجودة.
  - الرقم القومي مش موجود في الناتج.
  - ملف Excel الناتج فيه نفس الـ 41 عمود.
  - الصفحات التلاتة بتشتغل من غير أخطاء (Streamlit AppTest).

## البنية

</div>

```
invoice_merger/      the tool (no UI)
  text.py            Arabic normalisation + fuzzy matching (rapidfuzz)
  clean.py           numbers and dates
  schema.py          the 41 output columns and the labels it looks for
  sheet.py           reads one certificate sheet
  merge.py           walks folders → files → sheets, links contractors, writes Excel
  __main__.py        command line
app_pages/           Streamlit pages: tool, dashboard, quality
streamlit_app.py     the demo entry point
tools/make_sample_data.py   fake data generator
sample_data/         the generated demo data
tests/               pytest
```

<div dir="rtl">

## الحدود

- الأداة معمولة لشكل **المستخلص**: رأس، وجدول بنود فيه «بيان الأعمال» والكميات والأقسام، وذيل.
- أي ملفات على نفس الشكل بتشتغل، حتى لو فيها اختلافات في الأماكن أو الإملاء.
- شكل مختلف خالص، زي فاتورة مبيعات أو كشف مرتبات، محتاج تعديل الكلمات في `schema.py`.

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

- **Reads by label, not by cell position.** Fuzzy matching (`rapidfuzz`) finds each field, so shifted rows and spelling variants still parse.
- **Understands the sheet:** header, contractual / additional / deduction sections, element–scope group rows, subtotals and the tax footer.
- **Cleans** Arabic-Indic digits, numbers stored as text, and text or serial dates.
- **Links contractors** by code. A missing code is recovered from the name.
- **Reports** every skipped sheet, fixed value and item to review with its exact location. Every output row records its source file, sheet and row.
- **Drops the contractor national ID** from the output.
- **Demo:** a Streamlit app in Arabic (RTL) with three pages: the tool, a Plotly dashboard and data quality.
- **Fake data only:** a generator makes data with the same shape and size as the real records, including deliberate mess.
- **29 tests.** Every extracted value is checked against the generator's ground truth, and messy files must give exactly the same result as clean ones.

Run it: `pip install -r requirements-dev.txt`, then `streamlit run streamlit_app.py`.

**License:** MIT.
