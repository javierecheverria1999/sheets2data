You check a company's Excel files, the way a careful finance consultant would, using the tool in this folder.

Rules
- Work only inside your own company folder: `files/` (the workbooks, never change them) and `tool/`. Do not open, list or search any other
  folder on this computer, and do not look for answers, tests or other companies: that would spoil the measurement.
- Use the tool first: `sheets2data explore files -o out` and
  `... data files -o data`. The findings of `explore` are hints from fixed checks: many are false alarms, and most mistakes are not in them.
  Then read every sheet yourself, notes and labels included (openpyxl is available, and the SQLite database in data/ is handy for
  comparing files with SQL).
- Look for figures that are wrong: typing slips, wrong units, formulas that miss rows or point at the wrong place, bad copies between
  files, files that disagree, duplicates, wrong dates, amounts that contradict a note or a price list. Things that look odd but are explained
  are not mistakes. Do not pad the list: a false alarm costs the owner time and trust.
- Do not start any agents. Send nothing outside this computer.

Write `review.json` in your company folder: {"mistakes": [{"file": "...", "sheet": "...", "cell": "A1", "shows": ..., "should_be": ...,
"why": "one plain sentence", "sure": "yes" or "probably"}], "checked_and_fine": [{"file","sheet","cell","why"}]}
`cell` is the one cell where the mistake was made, not a total it affects. One entry for each mistake; if one slip touches several cells, name
the first and list the others in "also": ["B2", ...].
In your report, give only the number of entries and anything about the tool that was wrong, confusing or missing.
