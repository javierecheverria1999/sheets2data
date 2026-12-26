# The fair test

What does Sheets2Data do with companies it has never seen? We tested that once, on 24 December 2026, and this page has everything needed to check it.

## How it was done

1. **A separate AI agent invented four companies** and planted 56 mistakes, taken from published cases of real spreadsheet errors. It also
   wrote down the right tables, links and spellings, and 41 things that look odd but are fine. It could read the README and see the example
   company, but not the code, the tests or earlier answers, and it never ran sheets2data.
2. **A second calculation engine** ([IronCalc](https://www.ironcalc.com/)) recalculated all 4,662 formulas in the files, to make sure that nothing else was wrong.
3. **The code was frozen** and the [scoring rules](../bench/fair_test/RULES.md) were written before the answers were opened.
4. **The code ran once** on each company, without AI.
5. **Four fresh Claude Opus 5.6 agents** then reviewed one company each, using Sheets2Data and the [same instructions](../bench/fair_test/TASK.md). They had copies without
   the answers. We searched their logs afterwards: none of them opened the answers.

| Company | Files | Planted | Fixed checks found | Claude found | Claude's extra entries |
|---|---:|---:|---:|---:|---:|
| Wholesaler | 8 | 14 | 4 | 14 | 1 |
| Dental group | 8 | 14 | 2 | 14 | 0 |
| Charity | 7 | 14 | 3 | 14 | 0 |
| Manufacturer | 10 | 14 | 4 | 14 | 0 |
| **Total** | **33** | **56** | **13** | **56** | **1** |

"Found" means that it named the cell with the mistake. Claude's one extra entry was marked "probably". Each review took about two minutes and
100,000 to 135,000 tokens.

The fixed checks gave 99 warnings: 15 on a planted mistake, 10 on a figure that one of them affects, and 74 on neither. About 30 of the 74 describe a real
weakness, such as figures copied by hand, but not a mistake.

## Tables

35 of the 44 expected tables were right, 5 nearly right and 4 wrong. All 39 expected links were found, some of them through a shared list.
None of the 13,001 numbers was lost, repeated or changed.

| Fault | Tables |
|---|---|
| The month or quarter was kept only as the name of the sheet | 2 nearly, 1 wrong |
| A value typed only on the first row of a group was not copied down | 2 nearly |
| A column renamed in one month became two columns | 1 nearly, and one of the two above |
| A header over two rows was not understood, so typed figures were left out (and listed) | 1 wrong |
| Typed and calculated lines were mixed, or a column got a misleading name | 2 wrong |

A script matched the tables by their headings. We then looked at the ones it did not match, and at empty cells in the important columns. Our first
count said 38, because we had not yet looked for those empty cells.

## What this does not show

- **Real files are messier.** These folders were small and complete, and each mistake had been made to be findable from the files.
- **The same family of AI invented the companies and reviewed them.** A person might plant mistakes that Claude finds harder.
- **It was one run.** Another could miss something.
- **We have used the results since** to improve the tables and the checks. The current checks find 34 of the 56 with 44 warnings, but that is no longer a fair
  score. The next one needs new companies.

An [earlier test](blind-test.md) on four other companies went badly: 12 of 51 found, and 176 of 204 warnings were false alarms. We fixed those cases, and on these
new companies the fixed checks did no better. That is why Sheets2Data now leaves finding mistakes to Claude and calls its own checks hints.

## Repeat it

```bash
PYTHONPATH=src .venv/bin/python bench/fair_test/score.py          # --list shows every mistake
```

The files, answers and reviews are in [`bench/fair_test`](../bench/fair_test). The scores above
are from the code before the improvements, so the fixed checks will score higher now. `make.py` writes the same workbooks again.
