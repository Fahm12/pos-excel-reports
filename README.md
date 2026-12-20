# pos-excel-reports

Turn a POS (cashier) sales export into a formatted Excel report: sales per item, purchases, stock balances, a monthly summary, and a check that the numbers tie back to the totals row in the original file.

It replaces the manual work of opening the export, deleting the title and totals rows, and rebuilding the same pivot tables every month.

---

## The problem

The accounting system at a distribution company exports sales invoices as a spreadsheet that no one can use directly:

- a title block above the header (company name, report name, date range)
- the header row repeats every page break, in the middle of the data
- the last row is a totals row (`الإجمالي`) sitting in the same columns as real data
- dates arrive as `dd/mm/yyyy` text, some numbers with Arabic-Indic digits (`١٢٣٤`)

So every report is copy, paste, filter, delete rows, rebuild a pivot table, and then hope the total matches the original. This tool does that in one command and proves the result matches.

## What you get

One `.xlsx` file with seven sheets:

| Sheet | Contents |
| --- | --- |
| `ملخص` | Headline numbers and a verification block: total in the source file vs. total recomputed from the lines, with the difference |
| `مبيعات الأصناف` | Sales per item: quantity, value, average unit price, share, invoice count, customer count, last sale |
| `مبيعات العملاء` | Sales per customer with their rep |
| `المشتريات` | Purchases per item, from a separate purchases export |
| `الأرصدة` | Balance from the items file next to sold/purchased movement, with a note on any item that does not add up |
| `ملخص شهري` | Sales, purchases and net per month |
| `بيانات منظفة` | Every cleaned line, with the row number it came from in the original file |

All sheets are right-to-left with Arabic headers, frozen header rows, autofilter, number formats with thousands separators, and print setup (landscape, fit to width).

![The summary sheet](docs/summary.png)

Add `--arabic-digits` to also get an eighth sheet, `نسخة عربية`: the same summary with Arabic-Indic digits (`١٢٣`) written as text, for printing or sharing on WhatsApp.

## Quick start

```bash
pip install -r requirements.txt

# 1. run the bundled demo data (no arguments needed)
python run.py

# 2. run your own exports
python run.py --sales "sales_export.xls" --items "items.xlsx" --purchases "purchases.xls" --out "reports/november.xlsx"

# 3. tests
python -m unittest discover -s tests -v
```

`python run.py` writes `reports/pos_report.xlsx` and prints the summary to the terminal:

```
  سطور المبيعات      :         49
  الفواتير           :         18
  العملاء            :          6
  الأصناف            :         10
  الكمية المباعة     :         429.00
  إجمالي المبيعات    :      26,871.50
  إجمالي المشتريات   :      20,894.00
  الصافي             :       5,977.50
--------------------------------------------------------------
  التحقق من الأرقام
  [OK  ] إجمالي المبيعات: الملف 26,871.50 | المحسوب 26,871.50 | الفرق 0.00
  [OK  ] إجمالي الكمية: الملف 429.00 | المحسوب 429.00 | الفرق 0.00
  [OK  ] إجمالي المشتريات: الملف 20,894.00 | المحسوب 20,894.00 | الفرق 0.00
```

Use `--strict` to make the command exit with an error when the computed total does not match the totals row (useful in a monthly routine or CI).

## Before / after

**Before** — `data/sales_export_sample.xls`, exactly as the system exports it:

```
شركة الدولية للتوزيع
تقرير فواتير البيع - من 01/11/2026 إلى 07/12/2026
الخط: كفر الشيخ
التاريخ     رقم الفاتورة  العميل        المندوب      كود الصنف  الصنف            الكمية  السعر    الإجمالي
01/11/2026  5001          كافيه النيل   أحمد سمير    1001       زيت ذرة 5 لتر    4       320.00   1280.00
01/11/2026  5001          كافيه النيل   أحمد سمير    1002       سكر 1 كجم        10      38.00    380.00
...
التاريخ     رقم الفاتورة  العميل        المندوب      كود الصنف  الصنف            الكمية  السعر    الإجمالي   <- header repeats
...
الإجمالي                                                                         ٤٢٩             ٢٦٬٨٧١٫٥٠   <- totals row, Arabic digits
```

**After** — `reports/pos_report.xlsx`:

| Sheet | First rows |
| --- | --- |
| `ملخص` | 49 lines · 18 invoices · 6 customers · 10 items · sales 26,871.50 · purchases 20,894.00 · net 5,977.50 · average invoice 1,492.86 |
| `مبيعات الأصناف` | سكر 1 كجم 6,042.00 (159 units) · زيت ذرة 5 لتر 5,760.00 (18) · دقيق فاخر 10 كجم 3,335.00 (23) · أرز مصري 1 كجم 2,892.50 (89) · عسل نحل 500 جم 2,310.00 (11) |
| `ملخص شهري` | نوفمبر 2026: 13 invoices, 18,244.50 sales, 12,984.00 purchases · ديسمبر 2026: 5 invoices, 8,627.00 sales, 7,910.00 purchases |
| `الأرصدة` | سكر 1 كجم: balance 260, sold 159, purchased 140, net -19, estimated value 9,880.00 |

## The numbers that are verified

Every number below comes from the committed sample files, and the tests assert it:

| Check | Value |
| --- | --- |
| Sum of cleaned sales lines | 26,871.50 |
| Totals row in `data/sales_export_sample.xls` | 26,871.50 |
| Sum of `مبيعات الأصناف` column | 26,871.50 |
| Sum of `مبيعات العملاء` column | 26,871.50 |
| Sum of `ملخص شهري` column | 26,871.50 |
| Quantity: lines vs. totals row | 429 = 429 |
| Invoices / customers / items | 18 / 6 / 10 |
| Purchases: lines vs. totals row | 20,894.00 = 20,894.00 |

`python -m unittest discover -s tests -v` runs 24 tests covering number parsing (Arabic-Indic digits, `50-`, `(50)`), row cleaning (totals row, repeated header, title block), the four aggregations above, the purchases total, reading the same export as HTML, xlsx and TSV, the `--strict` guard failing on a wrong totals row, and a full workbook build.

## Adapting it to your export

Column names are matched through alias lists in `pos_reports/reader.py` (`COLUMN_ALIASES`), compared after normalising hamza/alef/ya/ta-marbuta and diacritics. If your export uses a different spelling, add it to the list — no other change needed.

- Dates are read day-first (`07/12/2026` = 7 December). Pass `--month-first` if your system writes month first.
- Files may be `.xlsx`, real `.xls`, an HTML table saved as `.xls`, or `.csv`/`.tsv`. The reader sniffs the content, because many systems label an HTML table `.xls`.
- `--purchases` is optional. Without it the `المشتريات` sheet says so instead of showing zeros.
- Items file needs a code or name plus a balance column; the unit price is used only for the estimated balance value.

## What it does not do

It reads the export layouts it knows: a title block, a header row, the lines, a totals row. If your POS writes different column names, they go into the alias list in `pos_reports/reader.py`. It does not guess a column it has never seen.

The verification block compares the recomputed total against the totals row in the same file. It does not tell you whether the export itself is complete, or whether the invoices behind it were entered correctly.

It stops at the workbook. Nothing is posted to an accounting system or a database.

The sample data is one distributor's exports. The tests assert the numbers above on those files, not on every POS in the market.

## Arabic-Indic digits

Cell numbers stay real numbers so they can be summed. Whether Excel draws them as `123` or `١٢٣` is a Windows/Excel setting ("Use native digits"), not a property of the file, so no number format can force it. That is why `--arabic-digits` writes a separate text-only print copy instead of changing the data sheets.

## Layout

```
pos_reports/
  numbers.py   Arabic-Indic digits, separators, dates, header normalisation
  reader.py    container sniffing (.xls/.xlsx/html/tsv), header detection, cleaning
  report.py    aggregation, balances, verification checks
  excel.py     workbook writing, styling, RTL, number formats
  cli.py       one command
data/          small sample exports + the script that generates them
tests/         totals must match the source totals row
```

---

# بالعربي

أداة بتحوّل تصدير الكاشير (فواتير البيع) لملف إكسل جاهز: مبيعات لكل صنف، مشتريات، أرصدة، وملخص شهري — بدل الشغل اليدوي، ومع تحقق إن الإجمالي مطابق لصف الإجمالي في الملف الأصلي.

## المشكلة

تصدير السيستم مش جدول نضيف:

- عنوان الشركة واسم التقرير والفترة فوق الجدول
- صف العناوين بيتكرر في نص الملف مع كل صفحة
- آخر صف هو صف الإجمالي، بنفس الأعمدة، فبيتلخبط مع البيانات
- التواريخ نص `يوم/شهر/سنة`، وبعض الأرقام بالأرقام العربية `١٢٣٤`

يعني كل تقرير: قص ولزق، فلترة، مسح صفوف، بناء Pivot، وفي الآخر مش متأكد إن المجموع زي الأصل. الأداة بتعمل ده كله بأمر واحد وبتثبتلك إن الرقم مطابق.

## اللي بتطلعه

ملف إكسل واحد فيه سبع شيتات:

| الشيت | المحتوى |
| --- | --- |
| `ملخص` | الأرقام الأساسية + جدول تحقق: الإجمالي في الملف الأصلي مقابل المحسوب من السطور والفرق |
| `مبيعات الأصناف` | كل صنف: الكمية، القيمة، متوسط سعر الوحدة، نسبته، عدد الفواتير، عدد العملاء، آخر بيع |
| `مبيعات العملاء` | كل عميل مع مندوبه |
| `المشتريات` | المشتريات لكل صنف من ملف المشتريات |
| `الأرصدة` | رصيد ملف الأصناف جنب حركة البيع والشراء، وملاحظة على أي صنف مش مظبوط |
| `ملخص شهري` | مبيعات ومشتريات وصافي لكل شهر |
| `بيانات منظفة` | كل سطر بعد التنظيف، ومعاه رقم السطر اللي جه منه في الملف الأصلي |

كل الشيتات من اليمين للشمال، عناوين عربية، صف العناوين مثبت، فلتر جاهز، فواصل آلاف، وإعداد طباعة (أفقي، على عرض الصفحة).

لو ضفت `--arabic-digits` بيطلع شيت تامن `نسخة عربية` فيه نفس الملخص بالأرقام العربية `١٢٣` كنص، للطباعة أو المشاركة على واتساب.

## التشغيل

```bash
pip install -r requirements.txt

# ١. تجربة على البيانات التجريبية الموجودة في الريبو
python run.py

# ٢. على ملفاتك
python run.py --sales "sales_export.xls" --items "items.xlsx" --purchases "purchases.xls" --out "reports/november.xlsx"

# ٣. الاختبارات
python -m unittest discover -s tests -v
```

`python run.py` لوحده بيكتب `reports/pos_report.xlsx` ويطبع الملخص في التيرمنال، فيه سطر التحقق:

```
[OK  ] إجمالي المبيعات: الملف 26,871.50 | المحسوب 26,871.50 | الفرق 0.00
```

لو عايز الأمر يفشل (كود خطأ) لما الأرقام مش مطابقة، ضيف `--strict`.

## قبل / بعد

**قبل** — `data/sales_export_sample.xls` زي ما السيستم بيطلعه: عنوان الشركة، صف عناوين بيتكرر، وصف إجمالي في الآخر بالأرقام العربية.

**بعد** — `reports/pos_report.xlsx`:

- `ملخص`: ٤٩ سطر، ١٨ فاتورة، ٦ عملاء، ١٠ أصناف، مبيعات 26,871.50، مشتريات 20,894.00، صافي 5,977.50، متوسط الفاتورة 1,492.86
- `مبيعات الأصناف`: سكر 1 كجم 6,042.00 (159 وحدة)، زيت ذرة 5 لتر 5,760.00، دقيق فاخر 10 كجم 3,335.00
- `ملخص شهري`: نوفمبر 2026 مبيعات 18,244.50 ومشتريات 12,984.00 — ديسمبر 2026 مبيعات 8,627.00 ومشتريات 7,910.00

## الأرقام اللي بتتحقق

| التحقق | القيمة |
| --- | --- |
| مجموع سطور المبيعات بعد التنظيف | 26,871.50 |
| صف الإجمالي في الملف الأصلي | 26,871.50 |
| مجموع عمود `مبيعات الأصناف` | 26,871.50 |
| مجموع عمود `مبيعات العملاء` | 26,871.50 |
| مجموع عمود `ملخص شهري` | 26,871.50 |
| الكمية: السطور مقابل صف الإجمالي | 429 = 429 |
| المشتريات: السطور مقابل صف الإجمالي | 20,894.00 = 20,894.00 |

الاختبارات (٢٤ اختبار) بتتأكد من ده كله، ومن قراءة الأرقام العربية والتواريخ، وإن صف الإجمالي وصف العناوين المكرر بيتشالوا، وإن نفس الملف بيتقرأ صح سواء HTML أو xlsx أو TSV، وإن `--strict` بيفشل لما صف الإجمالي يكون غلط.

## تخصيصه لتصديرك

أسماء الأعمدة بتتقرأ من قوايم بدائل في `pos_reports/reader.py` (`COLUMN_ALIASES`)، والمقارنة بعد توحيد الهمزات والألف والياء والتاء المربوطة والتشكيل. لو تصديرك بيسمي العمود باسم تاني، ضيفه في القايمة وخلاص.

- التواريخ بتتقرأ يوم/شهر/سنة. لو سيستمك شهر/يوم/سنة استخدم `--month-first`.
- الملف ممكن يكون `.xlsx` أو `.xls` حقيقي أو جدول HTML باسم `.xls` أو `.csv`/`.tsv` — القارئ بيشم المحتوى، لأن سيستيمات كتير بتصدّر جدول HTML باسم `.xls`.
- `--purchases` اختياري. من غيره شيت `المشتريات` بيقول كده بدل ما يعرض أصفار.
- ملف الأصناف محتاج كود أو اسم + عمود رصيد، وسعر البيع بيستخدم في القيمة التقديرية للرصيد بس.

## الأرقام العربية

الأرقام في الخلايا بتفضل أرقام حقيقية عشان تقدر تجمع عليها. شكل الرقم (123 أو ١٢٣) إعداد في ويندوز/إكسل ("Use native digits") مش خاصية في الملف، فمفيش تنسيق خلية بيفرضه. عشان كده `--arabic-digits` بيطلع شيت طباعة منفصل بالأرقام العربية بدل ما يغيّر شيتات الأرقام.
