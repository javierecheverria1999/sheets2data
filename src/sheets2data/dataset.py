"""The data made from the files, as the page and the assistant use it: what to ask the person, questions in SQL, and what to download.

An assistant may name and describe tables. Merging names, joining columns, dropping a link and setting a month change what the
data says, so those are only proposed here. A person approves them on the page.
"""
from __future__ import annotations

import hashlib
import io
import json
import re
import sqlite3
import sys
import time
import zipfile
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.packaging.relationship import get_dependents, get_rels_path
from openpyxl.comments.comment_sheet import CommentSheet
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.xml.functions import fromstring

from . import advice
from .structure import ModelError, _checked, build

ROWS, SECONDS, LETTERS = 200, 5, 40_000  # the most one question may return, and take
UNUSED = "model.json was not used here: "
# Functions that only work on the values they are given.
FUNCTIONS = set("""abs avg cast ceil ceiling char coalesce concat concat_ws count cume_dist current_date date datetime dense_rank exp first_value floor
    glob group_concat hex ifnull iif instr julianday lag last_value lead length like ln log lower ltrim max min mod nth_value ntile nullif percent_rank
    pow power quote rank replace round row_number rtrim sign sqrt strftime string_agg substr substring sum time timediff total trim trunc typeof unicode
    unixepoch upper""".split())


def plain(name):
    """A column or table name as a person would write it: invoice_no -> Invoice no."""
    text = name.replace("_", " ").strip()
    return text[:1].upper() + text[1:]


def _list(words):
    words = [f"“{w}”" for w in words]
    return " and ".join(filter(None, [", ".join(words[:-1]), words[-1]]))


# ---- what a person has to approve ----

def _ask(kind, entry, why, by, seen=None):
    """One question for the person. Its key comes from everything that would be done, so an approval never covers anything else."""
    e = entry
    if kind == "merge_names":
        title = f"Is {_list(e['also'])} the same as “{e['keep']}”?"
        places = e.get("columns") or []
        detail = f"Write “{e['keep']}” instead of {_list(e['also'])} in " + (", ".join(places) if places else "every table") + "."
    elif kind == "join_columns":
        title = f"Is the column “{e['also']}” the same as “{e['keep']}”?"
        detail = f"Put both in one column, in the table {e['table']}."
    elif kind == "reject_links":
        title, detail = "Is this connection wrong?", f"Remove the connection {e['link']}."
    else:
        title, detail = f"Is “{e['file']}” about {e['period']}?", f"Use {e['period']} as the period of every row from this file."
    tag = hashlib.sha256(json.dumps([kind, e], sort_keys=True, ensure_ascii=False).encode()).hexdigest()[:12]
    return {"key": f"data: {tag}", "kind": kind, "entry": e, "title": title, "detail": detail, "why": why, "by": by, "used": seen}


def _merge(m):
    return {"keep": m["keep"], "also": sorted(set(m["also"])), **({"columns": sorted(set(m["columns"]))} if m.get("columns") else {})}


def _join(x):
    return {k: x[k] for k in ("table", "keep", "also")}


def _in_proposal(model):
    """The questions in an assistant's model.json."""
    return ([_ask("merge_names", _merge(m), str(m.get("why", "")), "assistant") for m in model.get("merge_names", [])]
            + [_ask("join_columns", _join(x), str(x.get("why", "")), "assistant") for x in model.get("join_columns", [])]
            + [_ask("reject_links", {"link": x}, "", "assistant") for x in model.get("reject_links", [])]
            + [_ask("periods", {"file": f, "period": p}, "", "assistant") for f, p in model.get("periods", {}).items()])


def _model(proposal, asks, apart=()):
    """What to build with: names and descriptions from the proposal, and these answers only."""
    out = {"tables": proposal.get("tables", {})}
    for a in asks:
        if a["kind"] == "reject_links":
            out.setdefault("reject_links", []).append(a["entry"]["link"])
        elif a["kind"] == "periods":
            out.setdefault("periods", {})[a["entry"]["file"]] = a["entry"]["period"]
        else:
            out.setdefault(a["kind"], []).append(a["entry"])
    out["keep_apart"] = [a["entry"] for a in apart if a["kind"] == "join_columns"]
    return out


def answers(decisions, choice):
    """The data questions a person answered this way. Their words are made again from what would be done, and must be the words they saw."""
    out = []
    for key, d in decisions.items():
        if d.get("choice") == choice and isinstance(d.get("entry"), dict) and key.startswith("data: "):
            try:
                a = _ask(d.get("kind"), d["entry"], str(d.get("why", "")), d.get("by"), d.get("used"))
            except (KeyError, TypeError):
                continue
            if a["key"] == key and a["detail"] == d.get("detail"):
                out.append(a)
    return out


def check(folder, proposal, decisions):
    """What is wrong with an assistant's model.json. Everything it proposes is tried on a build that nobody sees."""
    try:
        asks = _in_proposal(_checked(proposal))
        put = {a["key"] for a in asks}
        old = [a for a in answers(decisions, "yes") if a["key"] not in put]
        res = build(folder, _model(proposal, old + asks, [a for a in answers(decisions, "fine") if a["key"] not in put]), prove=False)
    except ModelError as e:
        return [str(e)]
    return [w[len(UNUSED):] for w in res.warnings() if w.startswith(UNUSED)] + [
        f'Add "why" to this entry, in a few words for the person: {a["title"]}'
        for a in asks if a["kind"] in ("merge_names", "join_columns") and not a["why"].strip()]


def _settled(a, by, choice):
    """Does this answer also answer that question? A no is about the names. A yes is about the columns too."""
    names = lambda x: {x["entry"]["keep"], *([x["entry"]["also"]] if isinstance(x["entry"]["also"], str) else x["entry"]["also"])}  # noqa: E731
    if a["kind"] != by["kind"]:
        return False
    if a["kind"] not in ("merge_names", "join_columns"):
        return a["key"] == by["key"]
    if a["entry"].get("table") != by["entry"].get("table") or names(a) != names(by):
        return False
    return choice != "yes" or a["kind"] == "join_columns" or "columns" not in by["entry"] or set(a["entry"].get("columns", ["*"])) <= set(by["entry"]["columns"])


# ---- building ----

class Dataset:
    """The tables, written to a folder."""

    def __init__(self, folder, out, proposal=None, decisions=None):
        self.out, proposal, decisions = Path(out), proposal or {}, decisions or {}
        yes, no = answers(decisions, "yes"), answers(decisions, "fine")
        self.note = ""
        try:
            res = build(folder, _model(proposal, yes, no))
        except ModelError as e:  # the files changed since these names were proposed
            self.note = f"The names your assistant gave do not fit these files any more, so they were not used. {e}"
            res = build(folder, _model({}, yes, no))
        self.summary = s = res.write(self.out)
        self.ids = res.model()["tables"]
        found = [_ask("merge_names", _merge(x), x["why"], "code", x["used"]) for x in s["same_name_proposals"]]
        found += [_ask("join_columns", _join(x), f"{x['why']} ({x['file']})", "code") for x in s["same_column_proposals"]]
        self.asks = [*yes, *no]
        for a in [*_in_proposal(proposal), *found]:
            if twin := next((x for x in self.asks[len(yes) + len(no):] if _settled(a, x, "")), None):  # the assistant and the code both noticed
                twin["used"] = twin["used"] or a["used"]
            elif not any(_settled(a, x, "yes") for x in yes) and not any(_settled(a, x, "fine") for x in no):
                self.asks.append(a)
        self.warnings = [self._say(w) for w in s["warnings"] if "model.json" not in w or w.startswith(UNUSED)]
        full = {v["name"] for v in s["views"]}
        self.shown = {t["name"]: f"{t['name']}_full" if f"{t['name']}_full" in full else t["name"] for t in s["tables"]}
        self.rows = {t: self._run(f'SELECT count(*) FROM "{t}"')[1][0][0] for t in self.shown}
        self.advice = advice.suggest(s, [(a["entry"]["keep"], a["entry"]["also"]) for a in yes if a["kind"] == "merge_names"])

    def _say(self, w):
        return "A name or answer from before does not fit these files, so it was not used: " + w[len(UNUSED):] if w.startswith(UNUSED) else w

    def _open(self):
        # Path.as_uri writes ? # and % so that they stay part of the file name.
        return sqlite3.connect((self.out.resolve() / "data.sqlite").as_uri() + "?mode=ro", uri=True)

    def _run(self, query, args=()):
        db = self._open()
        try:
            c = db.execute(query, args)
            return [d[0] for d in c.description], c.fetchall()
        finally:
            db.close()

    def view(self):
        """What the page shows, without the rows."""
        s, p = self.summary, self.summary["proof"]
        kinds = {"reference": 1, "assumptions": 2}
        return {
            "tables": [{**{k: t[k] for k in ("id", "name", "kind", "description", "files", "key")}, "rows": self.rows[t["name"]],
                        "columns": [{**c, "calculated": False} for c in t["columns"]]
                        + [{"name": c["name"], "header": c["header"], "type": "", "currency": None, "key": False, "description": c["note"] or "",
                            "calculated": True} for c in t["calculated"]]}
                       for t in sorted(s["tables"], key=lambda t: kinds.get(t["kind"], 0))],
            "links": s["links"], "views": [v for v in s["views"] if v["name"] not in self.shown.values()],
            "asks": self.asks, "warnings": [self.note] * bool(self.note) + self.warnings,
            "files": sum(bool(f["used"]) for f in s["files"]), "skipped": [[x["file"], x["why"]] for x in s["skipped"]],
            "left_out": p["left_out_reasons"], "sheets": [x for x in s["sheets"] if x["status"] not in ("understood", "calculated report")],
            "proof": {k: p[k] for k in ("figures_on_sheets", "in_data", "in_headers", "left_out", "lost", "counted_twice", "changed", "complete", "means",
                                        "totals", "other_formulas")},
            "since": s.get("since_last_time") or {},
            "advice": self.advice, "fine": advice.fine(self.advice), "ask_ai": advice.question(s, self.advice),
        }

    def preview(self, table, start=0, count=5):
        if table not in self.shown:
            raise KeyError(table)
        names, rows = self._run(f'SELECT * FROM "{self.shown[table]}" LIMIT ? OFFSET ?', (min(int(count), 100), max(int(start), 0)))
        return {"columns": names, "rows": [[_tidy(v) for v in r] for r in rows], "total": self.rows[table]}

    # ---- questions ----

    def sql(self, query):
        """Answer one SELECT. The database is opened for reading only, and nothing but tables and plain functions can be used."""
        db, end, touched = self._open(), time.monotonic() + SECONDS, []
        allowed = {sqlite3.SQLITE_SELECT, sqlite3.SQLITE_READ, sqlite3.SQLITE_FUNCTION}
        if sys.version_info >= (3, 11):
            db.setlimit(sqlite3.SQLITE_LIMIT_LENGTH, 1_000_000)
            allowed.add(33)  # WITH RECURSIVE, which can build very long text, so only where that has a limit

        def allow(action, a, b, *_):
            if action == sqlite3.SQLITE_READ:
                touched.append(a)
            return sqlite3.SQLITE_OK if action in allowed and (action != sqlite3.SQLITE_FUNCTION or str(b).lower() in FUNCTIONS) else sqlite3.SQLITE_DENY
        try:
            if not re.match(r"\s*(select|with)\b", query, re.I):
                raise ValueError("Only SELECT on the tables and views is allowed. Start with SELECT or WITH")
            db.set_authorizer(allow)
            db.set_progress_handler(lambda: time.monotonic() > end, 5000)
            c = db.execute(query)
            if c.description is None or not touched:
                raise ValueError("Ask with a SELECT that reads a table")
            return [d[0] for d in c.description], [[_tidy(v) for v in r] for r in c.fetchmany(ROWS + 1)]
        except (sqlite3.Error, sqlite3.Warning, OverflowError) as e:
            why = str(e)
            if "interrupted" in why:
                why = f"That took longer than {SECONDS} seconds. Ask for less, or add a WHERE"
            elif "authorized" in why or "prohibited" in why:
                why = "Only SELECT on the tables and views is allowed, with ordinary functions"
            elif "one statement" in why:
                why = "Ask one question at a time"
            raise ValueError(why) from None
        finally:
            db.close()

    # ---- files to take away ----

    def workbook(self):
        """One tidy Excel file with a sheet for each table. Text stays text: it can never become a formula."""
        wb, bold, head = Workbook(write_only=True), Font(bold=True), PatternFill("solid", fgColor="E6F1ED")

        def text(ws, v, **style):
            v = ILLEGAL_CHARACTERS_RE.sub("", str(v))[:32_767]
            c = WriteOnlyCell(ws, v)
            c.data_type = "s"
            if v[:1] in ("=", "+", "-", "@"):
                c.quotePrefix = True  # also when someone edits the cell in Excel
            for k, x in style.items():
                setattr(c, k, x)
            return c

        tables, names = self.view()["tables"], {"about this file"}
        sheets = {}
        for t in tables:
            base = name = plain(t["name"])[:31]
            n = 2
            while name.lower() in names:
                name, n = f"{base[:28]} {n}", n + 1
            names.add(name.lower())
            sheets[t["name"]] = name
        about = wb.create_sheet("About this file")
        about.column_dimensions["A"].width, about.column_dimensions["B"].width, about.column_dimensions["C"].width = 34, 12, 110
        wrap = Alignment(wrap_text=True, vertical="top")
        about.append([text(about, "Your data, one table on each sheet", font=Font(bold=True, size=14))])
        about.append([text(about, "Made from your Excel files, which were not changed. The last columns of each sheet say which file, sheet and row a line came from. "
                                  "Calculated columns are figures here, not formulas.")])
        about.append([])
        about.append([text(about, x, font=bold, fill=head) for x in ("Sheet", "Rows", "What it holds")])
        for t in tables:
            about.append([text(about, sheets[t["name"]], alignment=wrap), self.rows[t["name"]], text(about, t["description"], alignment=wrap)])
        if self.warnings:
            about.append([])
            about.append([text(about, "Check these", font=bold)])
            for w in self.warnings:
                about.append([text(about, w)])
        for t in tables:
            ws = wb.create_sheet(sheets[t["name"]])
            cols, rows = self._run(f'SELECT * FROM "{self.shown[t["name"]]}"')
            dates = {c["name"] for c in t["columns"] if c["type"].startswith("date")}
            yes_no = {c["name"] for c in t["columns"] if c["type"] == "yes/no"}
            ws.freeze_panes = "A2"
            for i, c in enumerate(cols):
                longest = max((len(str(_tidy(r[i]))) for r in rows[:200] if r[i] is not None), default=0)
                ws.column_dimensions[get_column_letter(i + 1)].width = min(max(longest, len(c) + 2, 8) + 2, 48)
            ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{min(len(rows), 1_048_574) + 1}"
            ws.append([text(ws, plain(c), font=bold, fill=head) for c in cols])
            for r in rows[:1_048_575]:
                ws.append([(c in dates and _day(v)) or text(ws, v) if isinstance(v, str) else bool(v) if c in yes_no and v is not None else _tidy(v)
                           for c, v in zip(cols, r)])
            if len(rows) > 1_048_575:
                about.append([text(about, f"{sheets[t['name']]} is too long for Excel. The rest is in the CSV file.")])
        out = io.BytesIO()
        wb.save(out)
        return out.getvalue()

    def package(self):
        """Everything in one zip."""
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("Your data.xlsx", self.workbook())
            z.writestr("Guide for AI.md", advice.guide(self.summary, self.warnings, self.advice))
            for name in ("data.sqlite", "data-dictionary.md", "datapackage.json", "schema.sql", "load.sql", "model.json"):
                z.write(self.out / name, name)
            for f in sorted((self.out / "csv").glob("*.csv")):
                z.write(f, f"csv/{f.name}")
        return out.getvalue()


def _tidy(v):
    """7.550000000000001 is 7.55 to everyone but a computer, and 2e-13 is 0."""
    return v if not isinstance(v, float) else 0 if abs(v) < 1e-9 else float(f"{v:.12g}")


def _day(v):
    """2025-03-01 as a date that Excel can sort, or None if it is not one Excel has."""
    for kind in (date, datetime):
        try:
            d = kind.fromisoformat(v)
            return d if d.year >= 1900 else None
        except ValueError:
            pass
    return None


# ---- what people wrote ----

_NOTE = re.compile(r"\b(notes?|comments?|remarks?|reasons?|explanations?|memo)\b", re.I)
_THREAD = re.compile(r"^\[Threaded comment\].*?Comment:\s*", re.S)


def comments(path):
    """[(sheet, cell, text)] for the comments and notes attached to cells."""
    from .xlsx import _Skeleton
    out, reader = [], _Skeleton(path, read_only=True)
    try:
        reader.read()
        for ws in reader.wb.worksheets:
            rels = get_rels_path(ws._worksheet_path)
            if rels not in reader.archive.namelist():
                continue
            for rel in get_dependents(reader.archive, rels):
                if rel.Type.endswith("/comments"):
                    sheet = CommentSheet.from_tree(fromstring(reader.archive.read(rel.target)))
                    out += [(ws.title, ref, _THREAD.sub("", c.text or "")) for ref, c in sheet.comments]
    finally:
        reader.archive.close()
    return out


def notes(folder):
    """Every comment, note and remark: [(how, text, [places])]. The same text in many places is listed once."""
    found, unread = {}, []

    def add(how, b, sheet, cell, text):
        text = " ".join(str(text).split())
        if text:
            found.setdefault((how, text), []).append(f"{b.name} › {sheet}!{cell}")
    for b in folder.books:
        if b.path.suffix.lower() in (".xlsx", ".xlsm"):
            try:
                for sheet, cell, text in comments(b.path):
                    add("comment", b, sheet, cell, text)
            except Exception as e:  # a strange comment must not hide the rest
                unread.append(f"{b.name}: its comments could not be read ({type(e).__name__})")
        for name, sh in b.sheets.items():
            headed, long = set(), {}
            for (r, c), v in sorted(sh.values.items()):
                if not isinstance(v, str) or (r, c) in sh.formulas:
                    continue
                at = f"{get_column_letter(c)}{r}"
                if len(v) <= 30 and len(v.split()) <= 4 and _NOTE.search(v):
                    headed.add(c)
                elif c in headed:
                    add("note column", b, name, at, v)
                elif len(v.split()) >= 4:
                    long.setdefault(c, []).append((at, v))
            for c, cells in long.items():
                for at, v in cells:
                    add("text on the sheet", b, name, at, v)
    order = {"comment": 0, "note column": 1, "text on the sheet": 2}
    return [(how, text, places) for (how, text), places in sorted(found.items(), key=lambda x: order[x[0][0]])], unread
