# Security

## Report a problem

Report it privately through [GitHub's security advisories](https://github.com/javierecheverria1999/sheets2data/security/advisories/new), not in
an issue. Describe what an attacker could do and how to see it happen, with invented files. This is a small project with no fixed response
time. Fixes go into the newest version only.

## What it does on your computer

| | |
|---|---|
| **Reads** | the `.xlsx`, `.xlsm`, `.csv` and `.xls` files in the folder you choose. Macros are never run |
| **Writes** | a `results` folder where you started it, or the folder you name with `-o`. Its two libraries go in `.venv` inside a clone, otherwise in `.cache/sheets2data` in your home folder. Changes are made in copies of your workbooks |
| **Listens** | on `127.0.0.1`, a random port, for the page. Only this computer can reach it, and every request for data needs a key that is new each time |
| **Connects to** | pypi.org once, to install `openpyxl` and `rapidfuzz`. The exact versions and checksums are in `requirements.txt` |
| **Sends** | nothing by itself. When you use it with Claude, the cells Claude reads go to Anthropic under your own Claude account and terms. `sheets2data data` and `sheets2data explore` use no AI |

`results` holds figures from your files, the conversation and, while it runs, the key to the page. Protect it like the files themselves.

## What it is meant to withstand

Version 0.1.0 did not withstand the first one: a workbook made for the purpose could run code. It was fixed in 0.1.1.

- **A workbook that tries to do harm:** by running code, by writing outside `results`, or by putting a script into the page or the report.
- **A web page or another person on the network** trying to reach the local page or its data.
- **Text in a cell that gives Claude orders.** Claude is told to treat it as data and to make only the changes you approve, and changes are only
  made in copies. An AI can still be misled about what a file means, so read a proposal before you approve it.
- **Code planted in the folder being checked,** such as a file named `json.py`.

If you find a way through any of these, please report it.

## What it does not protect against

- Someone who already uses your account on this computer. They can read your files, and `results`, without Sheets2Data.
- A workbook that takes very long to work out. The worst cases are refused, but there is no overall time limit. Stop it with `sheets2data stop`.
- An assistant that has full access to your computer. The page asks you to approve changes, and Claude Code asks before it runs other commands, but
  an assistant you allow to do anything could answer for you.
- Wrong conclusions. A wrong number is a [bug](https://github.com/javierecheverria1999/sheets2data/issues/new?template=1-wrong-number.yml), not a
  security problem.

## For companies

- **To install without the internet or from your own package server,** set pip's usual options, such as `PIP_INDEX_URL`. The checksums are still
  checked. `SHEETS2DATA_HOME` chooses another folder for the libraries.
- **To read before you install:** the plugin adds one skill (`.claude/skills/check-my-files/SKILL.md`) and one command (`bin/`). It has no hooks,
  no background services and no MCP servers. Claude Code does not update it by itself unless you turn that on. To stay on one
  release, add the marketplace with its tag, such as `javierecheverria1999/sheets2data#v0.3.0`.
- **To limit what may be sent to Claude,** use the settings and agreement of your Claude plan. Sheets2Data has no such control of its own.
