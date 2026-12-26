# How many of the problems it finds are genuine?

The fixed checks are hints. They miss mistakes and they raise false alarms, so let Claude read the files as well.

| Test | Result |
|---|---|
| Four invented companies that the checks had never seen, 56 planted mistakes | The checks named 13. Claude, reading the files with Sheets2Data, named 56 |
| The same test: how many warnings pointed at nothing planted | 74 of 99 |
| Real workbooks, held-out half, read one at a time: genuine findings | 32 of 59, or 54% (95% interval 42% to 66%) |
| The same: harmless, false alarm, cannot tell | 15, 10 and 2 |

The first two rows are about the version **before** the changes described below. The last two rows are about the version after them,
apart from the last few changes, which are named further down.

**The verdicts on real workbooks are an AI's.** Claude, the model that also wrote the checks, looked at the cells and judged each finding.
No person has checked them, and the owners of the files were not asked. Claude knew which version of the checks each finding came from.

## What changed after the fair test

Most of the 74 came from comparing files. A pasted block was matched by its place, so a price list was compared with the wrong rows.

- Pasted figures are now matched by the name on their row, in one direction, and not across months. A paste in another order is
  reported as that.
- Two figures are only compared when they measure the same thing.
- Lists marked as old are not used as a master list. Headings and totals are not taken for missing names.
- The same remark on several sheets is one finding.
- New checks: a typed number among formulas, lookups that stop short or read another column, rows entered twice, prices that differ from
  the price list, negative durations, wrong years, and periods listed twice.
- A correction is only suggested when it is certain.

| Same four invented companies | Before | After |
|---|---:|---:|
| Findings | 99 | 44 |
| Findings that touch no planted mistake or its effects | 74 | 4 |
| Planted mistakes named, of 56 | 13 | 34 |

**The "After" column is not a score on unseen files.** The checks were changed after reading these companies and their answers. Only
new files can show how well the checks do now.

One more look at files from elsewhere: 59 real finance workbooks (from the VEnron2 collection), put in one folder although they mostly have
nothing to do with each other. Any figure "copied" between them is likely a coincidence. Before, there were 245 warnings about copied
figures. Now there are none. These files hold saved figures only, no formulas, so this shows less than a normal folder would.

## What was measured

545 public workbooks: 150 finance files from [Finch](https://huggingface.co/datasets/FinWorkBench/Finch) and 395 forum questions from
[SpreadsheetBench](https://huggingface.co/datasets/KAKA22/SpreadsheetBench). People post on a forum because something is broken, so those
files hold more errors than usual.

1. Versions of the same workbook were put in one group: 460 groups. A hash of the file name put each group in one of two halves:
   development (294 files) and held-out (251).
2. The checks were improved using the development half, four invented companies and the coffee company.
3. The checks were frozen. Then they ran once on the held-out half. This was done twice, for the first version and for this one.
4. A fixed seed drew the findings to judge. It takes the kinds in turn, with at most two from any group. A problem repeated in several
   versions counts once. We aimed for 60 or more, but that limit left 54 to 59 in the held-out half.
5. Each was judged strictly. If raising it with the owner of the file would be embarrassing, it is not genuine.

| Verdict | Meaning |
|---|---|
| Genuine | Worth raising with the owner |
| Harmless | True, but it does not matter or the file explains it |
| False alarm | The finding is wrong, or it is about something normal |
| Cannot tell | It depends on something the file does not say |

## Real workbooks, version by version

| Half | Version | Found | Judged | Genuine | Harmless | False alarm | Cannot tell | Genuine, 95% interval |
|---|---|---:|---:|---:|---:|---:|---:|---:|
| Held-out | first | 85 | 54 | 27 | 20 | 6 | 1 | 50% (37% to 63%) |
| Held-out | second | 81 | 54 | 32 | 12 | 9 | 1 | 59% (46% to 71%) |
| **Held-out** | **third** | 75 | 59 | **32** | 15 | 10 | 2 | **54% (42% to 66%)** |
| Development | first | 124 | 63 | 29 | 20 | 13 | 1 | 46% (34% to 58%) |
| Development | second | 68 | 54 | 31 | 21 | 1 | 1 | 57% (44% to 70%) |
| Development | third | 73 | 57 | 34 | 22 | 1 | 0 | 60% (47% to 71%) |

The intervals overlap, so **these files do not show that the third version is better on single workbooks**. The share of false alarms in
the held-out half stayed at 17%. The changes were mostly about several files together, and here each workbook is read alone.

The new check for a wrong year was wrong all 3 times it spoke in the held-out half, and the new check for one odd sign was wrong the one
time it spoke. In the development half the first was right once and the second never spoke, so the development half did not warn us.

After the held-out half was judged, those two checks were made stricter, and so were typed totals and dates stored as text. The figures
above are from before that. **No unseen file has tested the stricter version.**

## By kind, held-out half, third version

| Kind | Found | Judged | Genuine | Harmless | False alarm | Cannot tell | Genuine, 95% interval |
|---|---:|---:|---:|---:|---:|---:|---:|
| Cell shows an error | 25 | 20 | 12 | 8 | 0 | 0 | 60% (39% to 78%) |
| Formula has lost what it pointed at | 14 | 8 | 8 | 0 | 0 | 0 | 100% (68% to 100%) |
| Formula differs from its neighbours | 9 | 6 | 4 | 2 | 0 | 0 | 67% (30% to 90%) |
| Fixed number buried in a formula | 6 | 5 | 4 | 0 | 1 | 0 | 80% (38% to 96%) |
| Typed total does not equal its parts | 4 | 3 | 1 | 0 | 2 | 0 | 33% (6% to 79%) |
| Date out of order | 3 | 3 | 0 | 0 | 3 | 0 | 0% (0% to 56%) |
| Date stored as text | 3 | 3 | 2 | 0 | 1 | 0 | 67% (21% to 94%) |
| Formula replaced by a typed number | 2 | 2 | 1 | 0 | 0 | 1 | 50% (9% to 91%) |
| Same thing, spelled differently | 2 | 2 | 0 | 2 | 0 | 0 | 0% (0% to 66%) |
| Row that no line of the summary picks up | 2 | 2 | 0 | 1 | 1 | 0 | 0% (0% to 66%) |
| Extra amount typed onto a formula | 1 | 1 | 0 | 1 | 0 | 0 | 0% (0% to 79%) |
| Total includes a hidden row | 1 | 1 | 0 | 1 | 0 | 0 | 0% (0% to 79%) |
| Missing from the master list | 1 | 1 | 0 | 0 | 1 | 0 | 0% (0% to 79%) |
| Same row entered more than once | 1 | 1 | 0 | 0 | 0 | 1 | 0% (0% to 79%) |
| Plus and minus mixed up | 1 | 1 | 0 | 0 | 1 | 0 | 0% (0% to 79%) |

Most rows are too small to say much. By source, 15 of 27 were genuine in the finance files and 17 of 32 in the forum files.
Errors and lost links were 20 of the 32 genuine findings. Excel shows most of those itself.

## What this cannot show

- **What it misses in real files.** Nobody has a list of every mistake in them.
- **Checks between files or between months.** Each real workbook was judged alone, so these were tested only on invented companies.
- **Checks that never fired on real files**, in either half: totals that miss a row, short ranges, lookups that read another column, prices
  that differ from the list, figures on the wrong rows, negative durations, periods listed twice, text numbers, approximate lookups,
  opening balances. They have been tried only on invented data.
- **Your files.** These are finance files and forum questions, not a sample of all companies.

The held-out half was not completely unseen. It has now been used for three versions. The changes after the second time used what was
learned there, and earlier work used both halves to find bugs in reading and calculating. A new set of files is needed for the next version.

The first development sample came from code whose order of spelling findings changed from run to run. That sample may not come out exactly
the same again. The order is now fixed.

Tried and dropped, because nothing they found in the development half was genuine: numbers 1,000 times out along a row, and hidden sheets
that feed totals.

## Do it yourself

```bash
python bench/accuracy.py sample FINCH_FOLDER SPREADSHEETBENCH_FOLDER --half held-out -n 70 --seed 2025 -o PRIVATE_FOLDER
python bench/accuracy.py score bench/labels/held_out.csv
```

Keep the sample out of any repository, because it quotes real people's workbooks. The files in `bench/labels` hold only file ids, kinds,
cells and verdicts. **We would welcome verdicts from people**, most of all where they disagree with these.
