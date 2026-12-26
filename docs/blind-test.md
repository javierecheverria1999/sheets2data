# Blind test on four new companies

Sheets2Data found **12 of 51** planted mistakes, and 176 of its 204 findings were false alarms.

The coffee company in `demo/company` scores 13 of 13, but its mistakes were planted alongside the checks. This test asks what
happens on files the checks have never seen.

## How it was done

1. We invented four companies: a restaurant group, a design agency, a building contractor and a software startup. 31 workbooks,
   2,926 formulas.
2. We planted 51 mistakes, drawn from [EuSpRIG's list of real spreadsheet errors](https://eusprig.org/research-info/horror-stories/)
   and from ordinary office habits. The author had read the README but not Sheets2Data's code, tests or existing answers.
3. We added 23 things that look odd but are fine, most with a note in the file saying why.
4. The answers (`demo/industries.json`) were committed before Sheets2Data was run. The git history shows the order.
5. We ran `./sheets2data explore`, the checks done by code. **No AI was used.** Claude reads the files and may notice more, or less.
   That has not been measured here.

## Result

| Company | Planted | Found | Missed | Findings | False alarms | Harmless remarks | Odd but fine, wrongly flagged |
|---|---|---|---|---|---|---|---|
| Restaurant group | 13 | 4 | 9 | 152 | 144 | 3 | 1 of 5 |
| Agency | 13 | 3 | 10 | 7 | 2 | 1 | 0 of 6 |
| Construction | 12 | 3 | 9 | 21 | 17 | 1 | 0 of 7 |
| Startup | 13 | 2 | 11 | 24 | 13 | 0 | 0 of 5 |
| **Total** | **51** | **12** | **39** | **204** | **176** | **5** | **1 of 23** |

The other 23 findings are the 12 found mistakes, some reported more than once. "Found" means a finding points at the right cell for
the right reason. Scored by one person, the author of the files.

Before running it, the author expected 23 to be found, 18 to be possible and 10 to be missed. It found 9, 3 and 0 of them.

**Found:** a total that stops a row short (R1, R9, S4), a month total that counts everything twice (R2), a misspelled supplier or
person (R7, A2), a formula typed over (A7, C2), a formula unlike the rest of its column (A12, C5, C8), a label missing from the
budget list (S13).

## Recalculation

| | Match | Differ | Not translated |
|---|---|---|---|
| Each company's folder together | 2,785 of 2,926 | 122 | 19 |
| Each file on its own | 2,926 of 2,926 | 0 | 0 |

In all 122 differences the workbook is right and Sheets2Data is wrong. When it groups monthly files, it uses one month's formulas for
the others. Months differ in length, so the rows do not line up. In the startup, August's planted mistake was even applied to July,
which was correct.

The saved results were worked out in Python. A second program, the `formulas` package, agreed on all but 6 of the 2,926. Those 6
follow from a number stored as text, which that package cannot add and Excel can.

## What to fix first

1. **Monthly files with different numbers of rows.** This causes 130 of the 176 false alarms and all 122 differences. Match rows by
   their label, not their position, and keep each month's own formulas.
2. **A normal total row switches a check off.** "Formula differs from its neighbours" copes with one exception in a block. A total
   directly under the column, or one deliberate exception, uses that up. We confirmed this with small test files. It fits six
   misses: R10, A5, C4, S1, S6, S12.
3. **"Same name, different numbers"** gave 33 false alarms and no true ones. It compares two building jobs, a person's shares with
   their salary, and one month with a whole year.
4. **"Missing from the master list"** gave 6 false alarms, mostly headings and totals read as names.
5. **Simple checks on what people type**, listed below. Code could do all of these.

## Everything it missed

| | Mistake | Where |
|---|---|---|
| **Typing** | | |
| R3 | number stored as text, left out of the total | till takings Oct, Foundry D31 |
| R4 | takings ten times too high | Till Takings NOV, Quayfold D29 |
| A3 | 75 hours instead of 7.5 | Timesheets 07, Entries |
| C11 | 18.5 (thousands) in a sheet of whole pounds | Cash flow Nov, G10 |
| C10 | VAT payment typed as plus | Cash flow Nov, F18 |
| S8 | cost typed as minus | actuals sep, GL |
| R6 | day and month swapped | Supplier invoices, A36 |
| C7 | hire ends before it starts, negative cost | Plant hire, E19 |
| S5 | start date is text, so the person never costs anything | Headcount plan, D10 |
| A4 | "Yes" where the total counts "Y" | Timesheets 09, Entries |
| C1 | cost code that is not in the summary | Job costing J2417, ledger B14 |
| R5 | same invoice entered twice, number written differently | Supplier invoices, row 46 |
| **Formulas** | | |
| R10 | old pay rate typed over a lookup | Rota 10 Nov, K8 |
| R11 | lookup without FALSE returns someone else's rate | Rota 10 Nov, K17 |
| A5 | uses the chance from the row above | pipeline, G12 |
| C4 | 3% typed into the formula, the rate is 5% | Subcontractor applications, H11 |
| S1 | old 10% growth typed into one month | model, Revenue G5 |
| S12 | October shows November's revenue | model, P&L K4 |
| S6 | one share divided by a different total | Cap table, G11 |
| A1 | totals by person stop 21 rows early | Timesheets 08, Summary B4:C12 |
| A11 | average leaves out the last two people | Utilisation Q3, N16 |
| S11 | payroll lines and their subtotal both added | Actuals Aug, P&L B22:C22 |
| C9 | January's opening balance is not December's closing | Cash flow Nov, E5 |
| C12 | hidden row still in the total | Job costing J2421, row 16 |
| **Between files or months** | | |
| R8 | bottles priced at the cost of a case, unlike last month | STOCK 30 NOV, Bar G5 |
| R12 | last week's labour cost left in this week's report | Flash report wk46, E7 |
| A9 | an invoice never added to the tracker | Project Tracker, Projects J5 |
| A13 | two projects' hours swapped | Project Tracker, Hours D7:D8 |
| C3 | a pending variation counted as approved | Job costing J2417, Summary C19 |
| C6 | "previous" taken from two applications back, so work is paid twice | Subcontractor applications, F21 |
| S9 | year to date copied before a late entry | actuals sep, P&L E4 |
| **Needs someone to read the labels and notes** | | |
| R13 | average of percentages instead of total over total | both flash reports, H9 |
| A6 | lost deal still in the forecast | pipeline, D7 |
| A8 | pounds added up as euros | Invoice log, E17 |
| A10 | part-time person still counted as full time | Utilisation Q3, People D6:E6 |
| S2 | "September" figure uses August | Investor update, B14 |
| S3 | yearly cost charged every month | model, P&L row 5 |
| S7 | granted options counted twice | Cap table, E10 |
| S10 | runway in quarters, labelled months | Investor update, B16 |

## Read this with care

- Four invented companies by one author. Real files will differ, and real mistakes are not spread this evenly.
- After the first run we fixed one slip of our own: last week's sales in `Flash report w45.xlsx` covered two days, not seven. No
  planted mistake or answer changed, and the score stayed the same.
- This was a blind test once. When Sheets2Data is improved using this list, a better score here will not be blind. That needs new files.

To repeat it: `python demo/make_industries.py` (needs `xlsxwriter`), then `./sheets2data explore demo/restaurant -o results/restaurant`, and
the same for `agency`, `construction` and `startup`.
