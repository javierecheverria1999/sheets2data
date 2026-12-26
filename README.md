# Sheets2Data

**Drop in the Excel files your company runs on. Get back clean, connected data, and advice on how to keep it AI-friendly and future-proof.**

Give it a folder of reports, ledgers, rotas, price lists and trackers. It finds the real tables inside them, joins the months
together and connects them, so that people, programs and AI can use them. Every number leads back to its cell. Then it tells you what to
change in the way you keep your files. With Claude, it works like a careful consultant: advice for your business, the mistakes in your files, and
corrected copies once you agree.

![The page: suggestions from your own files, with your data, questions and mistakes one click away](docs/page.png)

*The company in the picture is invented.*

**[Try it in your browser](https://javierecheverria1999.github.io/sheets2data/).** Nothing to install, no account, and your files stay on
your computer. There is an example company if you just want to look.

## Start with Claude

You need [Claude Code](https://claude.com/claude-code) with a Claude plan or API key, and Python 3.9 or newer. In Claude Code, type:

```
/plugin install sheets2data --marketplace javierecheverria1999/sheets2data
```

Then open Claude Code in the folder with your files and say **"make my Excel files ready for AI"**. A page opens on your own computer, and
you decide everything there.

<details><summary>Other ways to start</summary>

**From a download,** if you prefer to keep everything in one folder. Put copies of your files in `my-files`.

```bash
git clone https://github.com/javierecheverria1999/sheets2data
cd sheets2data
claude
```

**Without any AI.** Nothing is sent anywhere. After the first-time setup it works without internet.

```bash
./sheets2data data my-files -o my-data          # the database
./sheets2data explore my-files -o my-report     # how the files connect, and basic hints about mistakes
```

On Windows, write `.\sheets2data` in PowerShell or `sheets2data` in the Command Prompt.

**With another assistant.** `./sheets2data serve my-files` offers the read-only tools to any assistant that supports MCP.
</details>

## What you get

| | |
|---|---|
| **A database** | One SQLite file, plus the same tables as CSV and as SQL that loads in PostgreSQL |
| **Suggestions** | What to change so your files stay easy to use, for people and for AI. Each one says what was seen in your files and what to do |
| **A guide for AI** | Give the downloaded folder to any AI. The guide explains the tables, the rules and what is not certain |
| **An explanation** | What each table and column means, what identifies a row, and how the tables connect |
| **A trail** | The file, sheet and cell every value came from, and a list of what was left out and why |
| **A list of mistakes** (with Claude) | In plain words, with the figures before and after |
| **Corrected copies** (with Claude) | Only what you approved, with every figure that moved. Your originals are never changed |

Next month, add the new files and run it again: the new period is added, and changes to past months are reported.

## How well it works

A separate AI agent that had not seen the code invented four companies: a wholesaler, a dental group, a charity and a manufacturer. It
made 33 files, planted 56 mistakes and wrote down what the right tables would be. We froze the code and ran it **once**.

**Turning files into data**

| | |
|---|---|
| Tables | 35 of 44 right, 5 nearly, 4 wrong |
| Connections between tables | 39 of 39 found |
| Numbers lost or repeated | 0 of 13,001 |
| Formulas recalculated | 4,662 of 4,662 give Excel's result |

We have since worked on the faults behind the 9 tables that were not right. That has not been tested on new companies yet.

**Finding mistakes**

| | Found | Not a planted mistake |
|---|---|---|
| Claude Opus 5.6 with this tool | **56 of 56** | 1 of 57, marked "probably" |
| The built-in checks alone, no AI | 13 of 56 | 84 of 99 |

So use Claude to look for mistakes. The built-in checks are only hints, and in the browser version they are all there is.

**Read this before you trust it**

- **Do not expect 56 of 56 on your files.** These companies were small, tidy folders, invented and reviewed by the same kind of AI, and
  tested once. Real files are messier.
- **On 545 public workbooks, no number was lost and no calculated formula differed from Excel,** but we used those files to fix the tool, so
  they are not a fair test. On a sample of 50 untidy sheets, before the latest fixes, 22 gave a table we would call sensible.
- **Nobody outside the project has used it on their own company yet.** If you do, [tell us how it went](../../issues).
- A clean result does not prove that a file is right. This is not an audit or financial advice.

How we measured: [the fair test](docs/fair-test.md), [findings on real files](docs/accuracy.md), [an earlier test that went badly](docs/blind-test.md).

## What leaves your computer

| How you use it | What is sent |
|---|---|
| In the browser, or `data` and `explore` | Nothing. Your files are read on your computer |
| With Claude | The parts of your files that Claude reads go to Anthropic, as in any Claude conversation. Which rules apply depends on your Claude account, so check that you are allowed to share them |

The page runs on your own computer only. How we guard against hostile files is in [SECURITY.md](SECURITY.md).

## What keeps it honest

- **Code does the sums, not the AI.** Every formula it can read is recalculated and compared with Excel's own result.
- **Every number is accounted for:** in the data, or on a list with the reason it was left out.
- **Nothing is guessed quietly.** Names spelled two ways, renamed columns and unclear tables are shown to you to decide.
- **Nothing is changed without your approval,** and the changes are made in copies, with a dated record.
- **Claude's figures are checked.** A plan or a reply on the page is sent back if it holds a figure of 1,000 or more, or with decimals, that no tool
  returned.

## Is this the right tool?

| If you need | Use |
|---|---|
| A quick check while you type | Excel's own error checking |
| Help building or editing one open workbook | Copilot in Excel or Claude for Excel |
| Expert review of one large financial model | PerfectXL or Operis OAK |
| A signed opinion for a bank or an investor | An accountancy or model audit firm |
| **A folder of everyday files that belong together, turned into data you can use, with its mistakes found and fixed** | **Sheets2Data** |

**It does not handle well:** forms and free layouts, two tables that touch, macros, pivot tables, Power Query and `LINEST`. Old `.xls` files
need an extra package (`xlrd`) and give figures only. Charts, pictures and shapes are lost in corrected copies; the record names what was lost.

## Inside

[How the data is built](docs/data-model.md) · [Add a check or an Excel function](CONTRIBUTING.md) · [Report a security problem](SECURITY.md) · [What changed](CHANGELOG.md)

MIT licence. Not affiliated with Microsoft or Anthropic.
