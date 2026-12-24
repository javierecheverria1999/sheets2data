# How many of the problems it finds are genuine?

**On real workbooks not used to tune the checks, 32 of 54 findings we judged were genuine: 59%** (95% interval 46% to 71%).
Another 12 were true but harmless, 9 were false alarms, and 1 could not be told from the file.

**The verdicts are an AI's.** Claude, the model that also wrote the checks, looked at the cells and judged each finding. No person has
checked them, and the owners of the files were not asked. Claude knew which version of the checks each finding came from.

So expect to dismiss about two findings in five. On these files we cannot say how many problems were missed.

## What was measured

545 public workbooks: 150 finance files from [Finch](https://huggingface.co/datasets/FinWorkBench/Finch) and 395 forum questions from
[SpreadsheetBench](https://huggingface.co/datasets/KAKA22/SpreadsheetBench). People post on a forum because something is broken, so those
files hold more errors than usual.

1. Versions of the same workbook were put in one group: 460 groups. A hash of the file name put each group in one of two halves:
   development (294 files) and held-out (251).
2. The checks were improved using the development half, four invented companies and the coffee company.
3. The checks were frozen. Then they ran once on the held-out half.
4. A fixed seed drew the findings to judge. It takes the kinds in turn, with at most two from any group. A problem repeated in several
   versions counts once. We aimed for 60 or more, but that limit left 54 in the held-out half.
5. Each was judged strictly. If raising it with the owner of the file would be embarrassing, it is not genuine.

| Verdict | Meaning |
|---|---|
| Genuine | Worth raising with the owner |
| Harmless | True, but it does not matter or the file explains it |
| False alarm | The finding is wrong, or it is about something normal |
| Cannot tell | It depends on something the file does not say |

## Before and after

| Real workbooks | Version | Found | Judged | Genuine | Harmless | False alarm | Cannot tell | Genuine, 95% interval |
|---|---|---:|---:|---:|---:|---:|---:|---:|
| Held-out half | before | 85 | 54 | 27 | 20 | 6 | 1 | 50% (37% to 63%) |
| **Held-out half** | **after** | 81 | 54 | **32** | 12 | 9 | 1 | **59% (46% to 71%)** |
| Development half | before | 124 | 63 | 29 | 20 | 13 | 1 | 46% (34% to 58%) |
| Development half | after | 68 | 54 | 31 | 21 | 1 | 1 | 57% (44% to 70%) |

The intervals overlap. The held-out half does not prove that the new checks are better. Harmless findings fell, but false alarms rose from
6 to 9. Four of the 9 came from one new check, typed totals that do not add up. The development half hid this: that check never fired there.

| Invented companies | Version | Planted problems found | Findings | Findings that touch no planted problem |
|---|---|---:|---:|---:|
| Four industries, 51 planted | before | 12 | 204 | 181 |
| Four industries, 51 planted | after | 39 | 43 | 3 |
| Coffee company, 13 planted | before | 13 | 13 | 0 |
| Coffee company, 13 planted | after | 13 | 13 | 0 |

**The "after" row for the four industries is not a test.** The checks were written after reading those files and their answers. Only new
files can show how well the checks do on mistakes they have not seen. The published blind test counted 176 false alarms where this table
has 181. It was scored by hand, and this table only compares cells. Two of the 3 left over are about a planted problem but point at
another cell.

## By kind, held-out half

| Kind | Found | Judged | Genuine | Harmless | False alarm | Cannot tell | Genuine, 95% interval |
|---|---:|---:|---:|---:|---:|---:|---:|
| Cell shows an error | 25 | 20 | 12 | 8 | 0 | 0 | 60% (39% to 78%) |
| Formula has lost what it pointed at | 14 | 7 | 7 | 0 | 0 | 0 | 100% (65% to 100%) |
| Fixed number buried in a formula | 7 | 6 | 5 | 0 | 1 | 0 | 83% (44% to 97%) |
| Typed total does not equal its parts | 7 | 5 | 1 | 0 | 4 | 0 | 20% (4% to 62%) |
| Formula differs from its neighbours | 10 | 4 | 3 | 1 | 0 | 0 | 75% (30% to 95%) |
| Date stored as text | 3 | 3 | 2 | 0 | 1 | 0 | 67% (21% to 94%) |
| Same thing, spelled differently | 2 | 2 | 1 | 1 | 0 | 0 | 50% (9% to 91%) |
| Row that no line of the summary picks up | 2 | 2 | 0 | 1 | 1 | 0 | 0% (0% to 66%) |
| Formula replaced by a typed number | 2 | 2 | 1 | 0 | 0 | 1 | 50% (9% to 91%) |
| Extra amount typed onto a formula | 1 | 1 | 0 | 1 | 0 | 0 | 0% (0% to 79%) |
| Missing from the master list | 1 | 1 | 0 | 0 | 1 | 0 | 0% (0% to 79%) |
| Number 10, 100 or 1,000 times too big | 7 | 1 | 0 | 0 | 1 | 0 | 0% (0% to 79%) |

Most rows are too small to say much. By source, 14 of 23 were genuine in the finance files and 18 of 31 in the forum files.
Errors and lost links were 19 of the 32 genuine findings. Excel shows most of those itself.

## What this cannot show

- **What it misses in real files.** Nobody has a list of every mistake in them.
- **Checks between files or between months.** Each real workbook was read alone, so these were tested only on invented companies.
- **Checks that never fired on real files**, in either half: totals that miss a row, short ranges, subtotals counted twice, text numbers, approximate lookups,
  repeated rows, flipped signs, dates out of order, opening balances. They have been tried only on invented data.
- **Hidden rows in a total.** The check is written, but finsheet does not read which rows are hidden yet, so it never speaks up.
- **Your files.** These are finance files and forum questions, not a sample of all companies.

The held-out half was not completely unseen. Earlier work used both sets to find bugs in reading and calculating, and a few held-out
findings were seen in an old log before the freeze.

Two checks were changed after the held-out half was judged. Typed totals now allow for blank rows and skip percentages. Balances are no
longer taken for typing slips. The figures above are from before those changes, and no unseen file has tested them.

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
