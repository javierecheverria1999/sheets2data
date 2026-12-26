# Changes

What is different for someone using Sheets2Data. The newest version is first.

## 0.3.0

**A new page.** Everything used to be on one long page. Now each part has its own screen, with a menu that shows how much is waiting for you.

- **Suggestions, Data, Questions, Mistakes, Connections and Completeness** are one click away, and Download is always in the corner.
- **Your data** opens as a table you can scroll, with a list of the tables beside it and an explanation of every column.
- **One thing to decide at a time.** Open a line to read it. After your answer the next one opens.
- **Ask Claude** opens beside whatever you are looking at, and shows when there is a new answer.
- The browser version, the reports, dark mode and phones have the same new look.
- Fixed: when files changed while the page was reading them, a message stayed on the page until it was reloaded.

## 0.2.0

finsheet is now **Sheets2Data**. Drop in the files a company uses, and get clean, connected data with advice on how to keep it AI-friendly and future-proof.

- **Suggestions first.** The page opens with what to change in the way you keep your files, each one with what was seen and what to do. Claude's own suggestions take their
  place once it has read the files.
- **A guide for AI** in the download, so that any assistant can use the data. The browser version also has a text to paste into the AI you use. It holds no rows.
- **A database from your files:** tables found, months joined, links between tables, and every number either in the data or on a list with the reason.
- **A version that runs in the browser,** with nothing to install and nothing uploaded.
- **Claude reviews every sheet** instead of relying on the fixed checks. On four companies the tool had not seen, it found 56 of 56 planted mistakes; the checks
  alone found 13.
- **Nothing is changed without your approval.** Before, a change that did not come from a finding was not checked against your approvals. Every delivery now comes with a dated record.
- About 190 Excel functions, array formulas, tables, named ranges and links between files in the folder. `.csv` files too, and `.xls` with an extra package.
- Files that try to do harm are refused or made harmless.
- Works on Mac, Windows and Linux, tested on each.

## 0.1.1

- **Security: everyone using 0.1.0 should update.** A workbook made for the purpose could run code on the computer that opened it.

## 0.1.0

The first version.

- Reads a folder of `.xlsx` and `.xlsm` files, shows how they fit together and what looks wrong, and recalculates their formulas.
- With Claude Code: proposes improvements on a local page, and makes the approved ones in copies, with a list of every figure that moved.
- Installs as a Claude Code plugin, so that "check my Excel files" works in any folder. Opening a clone in Claude Code works as before.
- Starts from Bash, PowerShell and the Command Prompt.
- The two libraries it uses are fixed to exact versions, with checksums.
