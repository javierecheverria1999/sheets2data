# From Excel files to a database

Point it at a folder of everyday Excel files. You get a small relational database: tables with names, types, keys and links, and a
data dictionary you can read. The Excel files are only read, never changed. Code does all of this. No AI is involved, and nothing leaves
your computer.

```python
from finsheet.structure import build

result = build("my-files")            # or build("my-files", "model.json")
result.write("results/data")          # the files listed below
result.summary()                      # the same as plain JSON, for a page
```

## What you get

| File | For |
|---|---|
| `data.sqlite` | Everything in one file. Opens in DB Browser for SQLite, Python, R and most reporting tools |
| `csv/` and `datapackage.json` | One CSV per table, described by the [Data Package](https://datapackage.org) standard, version 2 |
| `schema.sql` and `load.sql` | The same database in PostgreSQL: run `schema.sql`, then `load.sql` with `psql` |
| `data-dictionary.md` | Every table, column, link and calculation in words, with a diagram |
| `model.json` | Where you change names and approve decisions |
| `summary.json` | What a page or script needs to know about the result |

In Excel, open a CSV with Data > From Text/CSV, so that accents come out right. Text that could start a formula has an apostrophe before
it in the CSV files. In `data.sqlite` it is as it was.

## How a sheet is read

1. **Lists** keep their columns. Titles, notes, blank rows and repeated headers are recognised and kept out.
2. **Reports across months** or scenarios are turned: each month's figure becomes a row with a `month` column. When such a list also has
   columns that are not months, the figures go to a second table that points back to the first.
3. **A label with one figure beside it**, such as a VAT rate, goes to the table `assumptions`.
4. **The same report for several months** becomes one table with a `period` column. Columns are matched by name, so their order may change.
   A small change in a name is accepted and reported. A larger one gives a new column.
5. **Totals** are recognised, kept out of the data and used as a check.
6. **Calculated columns** are definitions, not data. The view `<table>_full` shows them beside the typed columns. SQL is only used when it
   gives the figure Excel saved on every row. Otherwise the view shows Excel's own figure and says why.
7. **Reports that add up a list by name** become views, again only when every figure equals Excel's.

When a sheet cannot be understood it is left as it is, and the reason is in `about_sheets`.

## Types, keys and links

- A column is text, whole number, decimal, money, percentage, date, date and time, or yes/no. A value that does not fit is never dropped
  in silence: it is in `about_misfits`.
- The key is the shortest natural one that names every row once, such as an invoice number, or month and name. When there is none, the
  key is the place on the sheet.
- A link comes from a formula, such as a lookup, or from the names themselves. It always has its match rate, and the names without a match.
  A link that holds for every row becomes a foreign key. The others are only described.
- When several tables use the same names, such as sites or staff, and no list of them exists, one is made.
- Names spelled differently are never merged without you. They are listed as proposals.

## Where does this figure come from?

Every row has `source_file`, `source_sheet` and `source_row`, and `about_columns` gives the Excel column. Where one Excel row became several,
`source_cell` gives the cell.

These tables describe the data itself:

| Table | What it holds |
|---|---|
| `about_files`, `about_sheets` | Each file and sheet, and how much of it is in the tables |
| `about_columns` | The Excel column behind each column |
| `about_left_out` | Every cell that is not in the tables, with its value and the reason |
| `about_calculations` | Each formula in words |
| `about_links` | Each link, how it was found and its match rate |
| `about_misfits`, `about_drift` | Values that do not fit, and what differs between months |
| `about_merged_names` | Names changed because you approved it |
| `about_changes` | What changed in earlier months since the last run |

## How it is checked

Each run does this again, from the finished database:

1. **Every figure once.** Each number and date on the sheets must be in the tables once, or in `about_left_out` with a reason. The figures are
   also counted straight from the Excel file, without the code that read the sheets.
2. **Totals.** The figures are read back from the database, and Excel's own formulas are run on them. The results must equal what Excel saved.

`proof` in `summary.json` has the counts. If `complete` is false, do not rely on the data before you know why.

**What this does not check.** It shows that no figure is lost, repeated or changed. It cannot show that a column has the best name, or that
two tables should have been one. Read the data dictionary once before you build on it.

## Next month

Put the new files in the folder and run it again with the same output folder. New files add a period. If a figure in an earlier month is
different, it is in `about_changes`, with the value before and after. Rows from files you have moved away are kept. The database from the time
before stays as `data.previous.sqlite`.

## Your decisions: model.json

The run writes a `model.json` with every name it chose. Change it, by hand or with Claude, and build again with it:

```json
{
  "tables": {
    "supplier_list": {
      "name": "suppliers",
      "description": "Who we buy from",
      "columns": {"supplier": {"name": "supplier_name"}}
    }
  },
  "merge_names": [{"keep": "Nordic Freight", "also": ["Nordik Freight"], "columns": ["purchase_orders.supplier"]}],
  "reject_links": ["staff.team -> teams.team"],
  "periods": {"Stock count.xlsx": "2025-11"}
}
```

- The keys on the left are the names chosen by code. They stay the same when you rename something.
- To approve a merge, move it from `proposals` to `merge_names`. The spelling in the file stays in `about_merged_names`.
- A name that SQL cannot use, or two tables with one name, stops the run with a message. A decision that fits nothing in this month's
  files is listed under the warnings.

## Tried on real workbooks

545 public workbooks: 150 finance files from [Finch](https://huggingface.co/datasets/FinWorkBench/Finch) and 395 forum questions from
[SpreadsheetBench](https://huggingface.co/datasets/KAKA22/SpreadsheetBench). A hash of the file name put each in one of two halves. The code
was developed on one half (276 files). Then it was frozen and run once on the other (269 files), each file by itself.

**The accounting holds. Reading the layout is much harder.**

| Held-out half, run once | Finch | SpreadsheetBench |
|---|---:|---:|
| Files finished, of all | 71 of 71 | 198 of 198 |
| Figures and dates on the sheets | 981,788 | 86,947 |
| Lost, repeated or changed | 0 | 0 |
| Totals and other formulas worked out from the database, equal to Excel | 906,749 of 906,749 | 5,235 of 5,235 |
| Formulas with a result that is not known, so not compared | 1,782 | 481 |
| Time per file, median and longest | 0.3 s, 40 s | 0.1 s, 7 s |

Then we looked at a random sample of the sheets with figures in them, and judged each strictly:

| Held-out sample | Finch | SpreadsheetBench |
|---|---:|---:|
| Sheets judged | 30 | 20 |
| Sensible tables | 12 | 10 |
| Rows right, but a column is missing or has a poor name | 6 | 3 |
| Wrong | 7 | 4 |
| Left as it is, or all calculated | 5 | 3 |

**The verdicts are an AI's.** Claude, which also wrote the code, looked at the cells. No person has checked them.

The wrong ones were mostly lists without a header, where the first person or product was taken for one, or where each row became an
assumption. Others were subtotals of subtotals kept as data, and empty columns between every column. We changed the code for these kinds
afterwards, using only the development half. **The held-out half was not run again, so the table above is about the version before those
changes, and there is no independent figure for the version after them.**

So look at the tables before you use them. In the five example companies every sheet with figures was read. On old
and free-form workbooks expect to correct or drop a good part.

## Limits

- Formulas in `.csv` and old `.xls` files cannot be seen, so every figure in them counts as typed.
- `.xlsb`, `.ods` and `.numbers` files are not read.
- A sheet is read as tables. Forms, dashboards and free layouts mostly end up in `assumptions` or `about_left_out`.
- Two tables that touch, with no empty row or column and no header between them, are read as one.
- Differences between dates, lookups that take the nearest match and formulas that read the row above are not turned into SQL. The view shows
  Excel's figure for them.
- Files are matched by their names. If a name does not show which report or month it is, set `periods`.
