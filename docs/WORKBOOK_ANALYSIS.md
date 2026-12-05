# Workbook analysis — دراسة الجدوى المالية

Source: the 14-sheet Excel workbook supplied for this project. The workbook itself is **not** stored in this
repository. `tools/extract.py` converts it into `app/model.json` (layout, styles, constants and formula
templates). That file holds only the empty template: labels, row numbers, rates and formulas, with no business
records.

## Totals

| Item | Count |
|---|---|
| Worksheets | 14 (all right-to-left) |
| Formula cells | 136,249 |
| Distinct formulas (relative R1C1 templates) | 1,694 |
| Functions used | `IF`, `SUM`, `SUMIF`, `AVERAGE`, `IRR`, `MIN`, `AND` |
| Operators used | `+ - * / ^ &`, unary minus, `%`, comparisons `= <> < > <= >=` |
| Cross-sheet references | yes, from 13 of the 14 sheets |
| Error values Excel stored in the empty template | 593 (`#DIV/0!` 525, `#REF!` 39, `#NUM!` 27, `#VALUE!` 2) |
| Circular references | none |
| Macros / VBA / external links / pivot tables | none |

The `#REF!` values are part of the workbook as delivered: they come from formulas that referenced deleted cells.
They are reproduced exactly, not "fixed".

## Sheets

| # | Sheet | Used range | Formula cells | Distinct formulas | Functions | Reads from | Merges | CF rules | Validations | AutoFilter | Print area | Paper / scale | Error cells (template) |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| 1 | الدراسة الفنية1 | 2951×82 | 95241 | 511 | IF, SUM, SUMIF, MIN | الدراسـة المالية (ثابت)3، ملخص جدول  الاهلاك، ملخص جدول التمويل | 475 | 18 | 5 | A11:BT2940 | C1:BR2939 | A4 landscape 23% | 23 |
| 2 | جدول الطاقة التشغيلية6 | 214×23 | 2633 | 23 | IF, SUM | الدراسـة المالية (ثابت)3، الدراسة الفنية1 | 3 | 7 | 0 | — | — | A4 portrait 100% | 0 |
| 3 | الدراسـة المالية (ثابت)3 | 235×33 | 2023 | 354 | IF, SUM, AVERAGE, AND, MIN | الدراسة الفنية1، جدول التمويل 7، ملخص جدول  الاهلاك، صفحة  2القوائم المالية، التدفقات الداخلة والخارجة، مسودة التسليم | 105 | 96 | 1 | — | A1:L162 | A4 landscape 35% | 51 |
| 4 | مسودة التسليم | 3870×56 | 32077 | 349 | SUM, IF | الدراسة الفنية1، الدراسـة المالية (ثابت)3، ملخص جدول  الاهلاك، ملخص جدول التمويل، صفحه (4)النسب والمؤشرات، جدول الطاقة التشغيلية6، التدفقات الداخلة والخارجة، صفحة  2القوائم المالية | 57 | 51 | 0 | A4:AB3931 | C1:Q3803 | A3 landscape 72% | 234 |
| 5 | التدفقات الداخلة والخارجة | 127×38 | 1462 | 86 | IRR, SUM, AVERAGE, IF, MIN | الدراسـة المالية (ثابت)3، الدراسة الفنية1 | 200 | 53 | 0 | — | A1:I125 | A4 portrait 62% | 55 |
| 6 | صفحة  2القوائم المالية | 159×13 | 887 | 91 | SUM, IF | الدراسة الفنية1، الدراسـة المالية (ثابت)3، ملخص جدول  الاهلاك، ملخص جدول التمويل | 0 | 6 | 0 | — | A1:K131 | A3 portrait, fit to page | 20 |
| 7 | ملخص جدول التمويل | 18×26 | 201 | 41 | IF, SUM | الدراسة الفنية1، جدول التمويل 7 | 0 | 2 | 0 | — | — | A3 landscape, fit to page | 0 |
| 8 | ملخص جدول  الاهلاك | 65×24 | 702 | 37 | IF, SUM | الدراسة الفنية1 | 5 | 7 | 0 | — | A1:T62 | A3 landscape, fit to page | 20 |
| 9 | صفحه (4)النسب والمؤشرات | 94×19 | 588 | 92 | SUM, IF, AVERAGE | الدراسة الفنية1، جدول التمويل 7، الدراسـة المالية (ثابت)3، صفحة  2القوائم المالية، التدفقات الداخلة والخارجة | 1 | 32 | 0 | — | A1:S89 | A3 landscape, fit to page | 173 |
| 10 | جدول التمويل 7 | 30×23 | 144 | 58 | IF, SUM | الدراسـة المالية (ثابت)3، الدراسة الفنية1، ملخص جدول التمويل، صفحه (4)النسب والمؤشرات، التدفقات الداخلة والخارجة | 6 | 31 | 0 | — | A1:V30 | Letter portrait 12% | 12 |
| 11 | قائمة المركز المالي | 66×21 | 105 | 48 | SUM | مسودة التسليم | 318 | 1 | 0 | — | B2:U67 | A4 portrait 75% | 0 |
| 12 | قائمة الدخل | 39×21 | 86 | 45 | SUM | مسودة التسليم | 133 | 0 | 0 | — | B2:U39 | A4 portrait 93% | 0 |
| 13 | قائمة التدفقات النقدية | 99×20 | 95 | 63 | SUM | مسودة التسليم | 286 | 0 | 0 | — | B2:T94 | A4 portrait 75% | 0 |
| 14 | المعدلات والافتراضات | 40×19 | 5 | 5 | — | قائمة الدخل، قائمة المركز المالي | 104 | 0 | 0 | — | B2:S41 | A4 portrait 97% | 5 |

## Data flow

1. **Inputs** are entered mainly on `الدراسة الفنية1` (technical study: pre-operating costs, bank accounts, land,
   buildings, equipment, staff with the nationality list, revenue lines, operating costs). A few more are on
   `الدراسـة المالية (ثابت)3`, `جدول الطاقة التشغيلية6`, `التدفقات الداخلة والخارجة` and `ملخص جدول  الاهلاك`.
2. `الدراسـة المالية (ثابت)3`, `ملخص جدول التمويل`, `جدول التمويل 7` and `ملخص جدول  الاهلاك` build the financing
   and depreciation schedules.
3. `التدفقات الداخلة والخارجة` computes the discounted cash flows, `(1+r)^n` and `IRR`.
4. `صفحة  2القوائم المالية` and `صفحه (4)النسب والمؤشرات` produce the financial statements and ratios.
5. `مسودة التسليم` (delivery draft) gathers everything. The four presentation sheets (balance sheet, income
   statement, cash-flow statement, rates and assumptions) read only from it.

## Features reproduced besides formulas

- **Number formats**, including accounting, percent, thousands, negatives in brackets or red, the Hijri/Gregorian
  date tag `[$-1010000]`, literal text and `;;;`.
- **Fonts, fills and borders**: cell-level, plus row-level and column-level default formats for cells that have no
  record.
- Merged cells, row heights, column widths, hidden rows and columns, gridlines on/off, sheet zoom, frozen panes.
- **Conditional formatting**: `cellIs`, `containsText`, `containsErrors`, `duplicateValues`, `expression`.
- **Data validation**: the nationality list (`$E$1643:$E$1647`), and whole/decimal number rules.
- **AutoFilter** on `الدراسة الفنية1` and `مسودة التسليم`. The file stores no saved criteria; users typically hide
  zero rows.
- **Two clustered bar charts** and the divider image (`image1.png`).
- **Page setup**: print area, A4/A3/Letter, orientation, scale or fit-to-page, margins, centring, manual row and
  column breaks, footer codes `&P` `&N` `&A` `&D` `&T`, down-then-over order.
- **Repeated table headers** in `مسودة التسليم`, driven by the hidden column C markers "راس جدول" and
  "نهاية جدول".

## Intentionally excluded

- The Saudi Central Bank (SAMA) logo image (`image2.png`). It is a third-party trademark, so it is not published.
- Excel UI features the workbook does not depend on: sorting, inserting/deleting rows, and editing formulas.
  Formula cells are protected, so users enter values only in input cells, as in the template.
