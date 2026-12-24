Written before anyone working on the tool opened the sealed answers. Code under test: the commit in COMMIT.txt. Run once.

Mistakes (code checks only, no AI)
- Found: a finding names the cell of the planted mistake (file, sheet, cell). For a mistake between two files, either of the two cells.
- Also counted, separately: a finding names only a cell the mistake affects ("seen, but not where").
- False alarm: a finding that names no planted cell and no cell affected by one. Findings on the listed deliberate oddities count as
  false alarms, and are also shown on their own.
- Findings that describe a true weakness but not a mistake (buried numbers, names spelled two ways, pasted blocks) are listed apart.

Tables
- Each expected table is matched to the output table that holds most of its rows' source sheet.
- Right: same number of rows, key columns present, and every expected column present, whatever its name.
- Nearly: rows within 2%, or one expected column missing.
- Wrong: anything else, or missing.
- Links: share of expected links between columns that are in the output, and the number of links in the output that are not expected.
- Numbers: lost or repeated, from the tool's own account, checked against the workbooks.
