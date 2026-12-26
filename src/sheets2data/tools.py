"""What an agent may do with the workbooks. Everything here only reads.

One registry serves every way of running the agents: Claude, a local model, or any MCP client.
"""
from __future__ import annotations

import json
import re
import tempfile
from functools import cached_property

from openpyxl.utils import range_boundaries

from .books import Folder
from .connections import connections
from .dataset import LETTERS, ROWS, SECONDS, Dataset, notes as written
from .findings import WRONG, analyse
from .formula import Unsupported, a1, parse, refs, to_python
from .pipeline import generate, impact, load_rules, prove
from .runtime import ExcelError, Run, clean
from .safe import check_pipeline, compile_formula

MAX_CELLS = 800
MAX_TEXT = 300  # letters shown from one cell
_CELL = re.compile(r"^(?P<file>.+?\.xls[xm])\s*(?:›|>|/|!)\s*(?P<rest>.+)$", re.I)


class ToolError(Exception):
    """Shown to the agent so it can correct itself."""


class Workspace:
    """A folder with everything code can work out about it, computed once."""

    def __init__(self, path):
        self.path = path
        self.folder = Folder(path)
        if not self.folder.books:
            if self.folder.skipped:
                raise SystemExit("None of the files could be read. " + "; ".join(f"{n}: {why}" for n, why in self.folder.skipped[:5]))
            raise SystemExit(f"No .xlsx files found in {path}")

    @cached_property
    def _analysis(self):
        return analyse(self.folder)

    @property
    def findings(self):
        return self._analysis[0]

    @property
    def handoffs(self):
        return self._analysis[1]

    @cached_property
    def links(self):
        return connections(self.folder, self.handoffs)

    @cached_property
    def data(self):
        """The tables made from the files. The app puts its own here, with what the person approved."""
        self._made = tempfile.TemporaryDirectory(prefix="sheets2data-")
        return Dataset(self.path, self._made.name)

    @cached_property
    def pipeline(self):
        """(source, untranslated cells, rules)"""
        source, skipped = generate(self.folder, self.handoffs)
        check_pipeline(source)
        return source, skipped, load_rules(source)

    @cached_property
    def proof(self):
        return prove(self.folder, self.pipeline[2])

    def impact(self, finding):
        return impact(self.folder, self.pipeline[2], finding.fixes) if finding.fixes else []

    def finding(self, fid):
        return next((f for f in self.findings if f.id == fid.strip().upper()), None)

    def where(self, file, sheet=None):
        b = self.folder.book(file)
        if b is None:
            raise ToolError(f"No file {file!r}. Files: {', '.join(x.name for x in self.folder.books)}")
        if sheet is None:
            return b, None
        sh = next((s for n, s in b.sheets.items() if n.lower() == sheet.lower()), None)
        if sh is None:
            raise ToolError(f"No sheet {sheet!r} in {file}. Sheets: {', '.join(b.sheets)}")
        return b, sh

    def has_cell(self, ref):
        """Does 'file.xlsx › Sheet!B4' (or a range) point at something that exists?"""
        m = _CELL.match(ref.strip())
        if not m or "!" not in m["rest"]:
            return False
        sheet, area = m["rest"].rsplit("!", 1)
        try:
            _, sh = self.where(m["file"], sheet.strip().strip("'"))
            c1, r1, c2, r2 = range_boundaries(area.replace("$", "").strip())
        except (ToolError, ValueError, TypeError):
            return False
        return None not in (c1, r1, c2, r2) and any(r1 <= r <= r2 and c1 <= c <= c2 for r, c in sh.values)


def _show(v):
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m-%d")
    return f"{v:,.4f}".rstrip("0").rstrip(".") if isinstance(v, float) else f"{v:,}" if isinstance(v, int) and not isinstance(v, bool) else str(v)


def _say(v, most=MAX_TEXT):
    """A value for the assistant, on one line: a cell must not be able to look like something the tool said."""
    t = " ".join(_show(v).split())
    return t if len(t) <= most else f"{t[:most]}… ({len(t):,} letters)"


def show_figure(v):
    """Two decimals for money, four for small numbers such as margins and rates."""
    return _show(round(v, 2 if abs(v) >= 10 else 4)) if isinstance(v, float) else "empty" if v is None else _show(v)


def overview(ws):
    out = []
    for series, versions in ws.folder.series.items():
        latest = list(versions.values())[-1]
        out.append(f"REPORT {series!r}: {len(versions)} file(s), {', '.join(b.name for b in versions.values())}")
        for name, sh in latest.sheets.items():
            out.append(f"  sheet {name!r}{'' if sh.visible else ' (hidden)'}: {sh.rows} rows x {sh.cols} columns, "
                       f"{len(sh.formulas)} formulas{', a list with headers' if sh.is_list else ''}")
    out.append("\nCONNECTIONS")
    out += ["  " + _say(f"[{x.kind}, {x.basis}] {x.a} -> {x.b}: {x.why}", 2000) for x in ws.links] or ["  none found"]
    out += [f"\nNOT READ: {n}: {why}" for n, why in ws.folder.skipped]
    out += [f"\nWARNING {b.name}: {p}" for b in ws.folder.books for p in b.problems]
    return "\n".join(out)


def read(ws, file, sheet, area="A1:J40"):
    _, sh = ws.where(file, sheet)
    try:
        c1, r1, c2, r2 = range_boundaries(area.replace("$", ""))
    except (ValueError, TypeError):
        raise ToolError(f"{area!r} is not a range such as A1:F20") from None
    if None in (c1, r1, c2, r2):
        raise ToolError("Give a range with rows, such as A1:F20")
    r2, c2 = min(r2, sh.rows), min(c2, sh.cols)
    wide, more = c2 - c1 + 1, ""
    if wide > MAX_CELLS:
        raise ToolError(f"That is over {MAX_CELLS} cells in one row. Ask for fewer columns")
    if (r2 - r1 + 1) * wide > MAX_CELLS:
        last, r2 = r2, r1 + MAX_CELLS // wide - 1
        more = f"\nNot finished: {MAX_CELLS} cells at a time. The rest is {a1(r2 + 1, c1)}:{a1(last, c2)}"
    out = []
    for r in range(r1, r2 + 1):
        cells = []
        for c in range(c1, c2 + 1):
            if (v := sh.values.get((r, c))) is not None or (r, c) in sh.formulas:
                f = sh.formulas.get((r, c))
                cells.append(f"{a1(r, c)}: {_say(v)}" + (f"  {{{_say(f, 2000)}}}" if f else ""))
        if cells:
            out.append(" | ".join(cells))
    return ("\n".join(out) or "Those cells are empty") + more


def trace(ws, file, cell, sheet):
    b, sh = ws.where(file, sheet)
    try:
        c, r, *_ = range_boundaries(cell.replace("$", ""))
    except (ValueError, TypeError):
        raise ToolError(f"{cell!r} is not a cell such as B12") from None
    if (r, c) not in sh.values and (r, c) not in sh.formulas:
        raise ToolError(f"{sheet}!{cell} is empty")
    out = [f"{b.cell(sh.name, r, c)} = {_say(sh.values.get((r, c)))}  ({_say(sh.label(r, c))})"]
    if (r, c) in sh.formulas:
        out += [f"formula: {_say(sh.formulas[r, c], 9000)}", f"in words: {_say(ws.folder.words(b, sh.name, r, c), 9000)}", "uses:"]
        tree = ws.folder.tree(sh.formulas[r, c], b)
        for t in refs(tree) if tree else ():
            if t[0] == "ref" and not t[1]:
                other = b.sheets.get(t[2] or sh.name)
                if other:
                    out.append(f"  {other.name}!{a1(*t[3][:2])} = {_say(other.values.get(t[3][:2]))}  ({_say(other.label(*t[3][:2]))})")
    else:
        out.append("typed or pasted, not calculated")
    users = []
    for name, s in b.sheets.items():
        for key, text in s.formulas.items():
            tree = ws.folder.tree(text, b)
            for t in refs(tree) if tree else ():
                if t[1] or (t[2] or name).lower() != sh.name.lower():
                    continue
                (r1, c1, *_), (r2, c2, *_) = t[3], t[4] if t[0] == "range" else t[3]
                if r1 <= r <= (r2 or 10**7) and c1 <= c <= c2:
                    users.append(f"  {name}!{a1(*key)} ({_say(s.label(*key))})")
                    break
    out += ["used by:"] + (users[:20] + ([f"  and {len(users) - 20} more"] if len(users) > 20 else []) or ["  nothing in this file"])
    return "\n".join(out)


def search(ws, text):
    out = []
    for b in ws.folder.books:
        for name, sh in b.sheets.items():
            for (r, c), v in sh.values.items():
                if isinstance(v, str) and text.lower() in v.lower():
                    out.append(f"{b.cell(name, r, c)}: {_say(v)}")
    return "\n".join(out[:40]) + (f"\nand {len(out) - 40} more" if len(out) > 40 else "") or f"{text!r} was not found"


def problems(ws):
    if not ws.findings:
        return "No problems found by the checks"
    return "\n".join(f"{f.id} [{'can make figures wrong' if f.kind in WRONG else 'process or risk'}] {f.title}: {_say(f.detail, 2000)}\n"
                     f"    cells: {'; '.join(f.cells[:6])}" for f in ws.findings)


def effect(ws, finding):
    f = ws.finding(finding)
    if f is None:
        raise ToolError(f"No finding {finding!r}. Use an id from problems, such as F1")
    if not f.fixes:
        return f"{f.id} has no automatic correction, so there is no before and after"
    changes = ws.impact(f)
    return "\n".join([f"Correcting {f.id} changes {len(changes)} calculated cells:"] + [
        f"  {cell} ({_say(label)}): {_say(a)} -> {_say(z)}" for _, cell, label, a, z in changes[:40]])


def calc(ws, file, sheet, formula):
    """Work out an Excel formula over the saved values, for one file or for every period of a report."""
    versions = ws.folder.series.get(file.lower())
    books = list(versions.values()) if versions else [ws.where(file, sheet)[0]]
    formula, out = "=" + formula.strip().lstrip("="), []
    for b in books:
        sh = next((x for n, x in b.sheets.items() if n.lower() == sheet.lower()), None)
        if sh is None:
            out.append(f"{b.name}: no sheet {sheet!r}. Sheets: {', '.join(b.sheets)}")
            continue
        home = (b.series, sh.name, 1_000_000, 1)  # an empty cell well below the data
        try:
            names = {n.lower() for n in b.sheets}
            tree = parse(formula, b.names)
            if lost := [t[2] for t in refs(tree) if t[0] in {"ref", "range"} and t[2] and t[2].lower() not in names]:
                raise ToolError(f"No sheet {lost[0]!r} in {b.name}. A formula can only use sheets of one file")
            fn = compile_formula(to_python(tree, *home[2:], lambda name: name))
        except Unsupported as e:
            raise ToolError(f"Cannot calculate that: {e}") from None
        run = Run({(b.series, n): x.values for n, x in b.sheets.items()}, [])
        run.logic[home] = fn
        v = run.value(*home)
        out.append(f"{b.name}: {v.code if isinstance(v, ExcelError) else _say(v)}")
    return f"{formula} on {sheet}\n" + "\n".join(out)


def compare(ws, report, sheet):
    versions = ws.folder.series.get(report.lower())
    if versions is None:
        raise ToolError(f"No report {report!r}. Reports: {', '.join(ws.folder.series)}")
    books = [b for b in versions.values() if sheet in b.sheets]
    if len(books) < 2:
        raise ToolError(f"{sheet!r} is not in two or more versions of {report!r}")
    out, keys = [], sorted(set().union(*(b.sheets[sheet].values for b in books)))
    for k in keys:
        vals = [b.sheets[sheet].values.get(k) for b in books]
        typed = [k not in b.sheets[sheet].formulas for b in books]
        if len({str(clean(v)) for v in vals}) > 1 and any(typed):
            out.append(f"{a1(*k)} ({_say(books[-1].sheets[sheet].label(*k))}): " + " | ".join(
                f"{b.period} {_say(v)}{'' if t else ' (calculated)'}" for b, v, t in zip(books, vals, typed)))
    if len(out) > 60:
        return f"{len(out)} typed cells change every period; this sheet is mostly new data. First 15:\n" + "\n".join(out[:15])
    return "Typed or pasted cells that change between periods:\n" + "\n".join(out or ["  none"])


def data(ws):
    d = ws.data
    v, out = d.view(), []
    for t in v["tables"]:
        code = {w["name"]: c for c, w in d.ids[t["id"]]["columns"].items()} if t["id"] in d.ids else {}
        out.append(f"TABLE {t['name']}" + (f" (id {t['id']})" if t["id"] != t["name"] else "") + f": {t['rows']:,} rows. {_say(t['description'], 600)}")
        for c in t["columns"]:
            about = [c["type"], c["currency"], "part of the key" if c["key"] else "", f"calculated, in {d.shown[t['name']]}" if c["calculated"] else "",
                     f"id {code[c['name']]}" if code.get(c["name"], c["name"]) != c["name"] else ""]
            head = f" “{_say(c['header'])}”" if c["header"] and c["header"] != c["name"] else ""
            out.append(f"  {c['name']}{head}: {', '.join(filter(None, about))}" + (f". {_say(c['description'])}" if c["description"] else ""))
    out.append("Every row also has source_file, source_sheet and source_row or source_cell")
    out += ["", "VIEWS, for sql"] + [f"  {n}: {t} with its calculated columns" for t, n in d.shown.items() if n != t]
    out += [f"  {x['name']}: {_say(x['description'], 600)}" for x in v["views"]]
    out += ["", "LINKS"] + ([f"  {x['id']}: {_say(x['why'], 600)}" + (f". Not found there: {_say(', '.join(map(str, x['not_found'][:8])), 600)}" if x["not_found"] else "")
                             for x in v["links"]] or ["  none found"])
    out += ["", "TO APPROVE, by the person on the page"] + (
        [f"  {_say(a['title'], 600)} {_say(a['detail'], 600)} Why: {_say(a['why'], 600)}" for a in v["asks"]] or ["  nothing"])
    out += ["", "WARNINGS. Look at each one"] + ([f"  {_say(w, 1000)}" for w in v["warnings"]] or ["  none"])
    out += [f"  sheet not used: {x['file']}, {x['sheet']}: {x['status']}" + (f", {_say(x['note'])}" if x["note"] else "") for x in v["sheets"]]
    out += ["", "HOW THEY KEEP THEIR FILES. Hints from fixed checks, for your own suggestions"] + [
        f"  {_say(x['title'])}: {_say(x['why'], 1000)}" for x in v["advice"]] + [f"  nothing to change found: {x}" for x in v["fine"]]
    p = v["proof"]
    out += ["", f"PROOF: {p['figures_on_sheets']:,} figures on the sheets, {p['in_data']:,} in the tables, {p['left_out']:,} left out on purpose, {p['lost']:,} lost, "
                f"{p['counted_twice']:,} counted twice. {p['totals']['equal']:,} of {p['totals']['all']:,} totals come out the same. {p['means']}"]
    return "\n".join(out)


def sql(ws, query):
    try:
        names, rows = ws.data.sql(query)
    except ValueError as e:
        raise ToolError(str(e)) from None
    out, size = [" | ".join(names)], 0
    for r in rows[:ROWS]:
        out.append(" | ".join("" if v is None else _say(v) for v in r))
        size += len(out[-1])
        if size > LETTERS:
            return "\n".join(out) + "\nThe answer was cut here because it is very long. Ask for fewer columns or rows"
    return "\n".join(out) + (f"\nOnly the first {ROWS} rows are shown. Use GROUP BY, WHERE or LIMIT" if len(rows) > ROWS else "\nNo rows" if not rows else "")


def notes(ws):
    found, unread = written(ws.folder)
    out, size, last = [], 0, ""
    for n, (how, text, places) in enumerate(found):
        if how != last:
            out.append(how.upper())
            last = how
        out.append(f"  {places[0]}" + (f" and {len(places) - 1} more like it" if len(places) > 1 else "") + f": {_say(text, 600)}")
        size += len(out[-1])
        if size > LETTERS:
            out.append(f"{len(found) - n - 1} more are not shown. Use search for a word, or read a sheet")
            break
    return "\n".join((out or ["No notes, comments or remarks were found"]) + unread + ["Text boxes and pictures are not read"])


def _schema(**props):
    return {"type": "object", "properties": {k: {"type": "string", "description": d} for k, d in props.items()},
            "required": [k for k in props if k != "area"], "additionalProperties": False}


TOOLS = {
    "overview": (overview, "List every report, its files and sheets, and how the files connect. Start here.", _schema()),
    "problems": (problems, "List the problems the code found, each with an id and exact cells.", _schema()),
    "effect": (effect, "Show which figures change, before and after, if a finding is corrected.",
               _schema(finding="Finding id, such as F1")),
    "read": (read, "Read cells with their formulas. At most 400 cells at a time.",
             _schema(file="File name, such as costs_2025-01.xlsx", sheet="Sheet name", area="Range such as A1:F20; default A1:J40")),
    "trace": (trace, "Explain one cell: its formula in words, what it uses and what uses it.",
              _schema(file="File name", sheet="Sheet name", cell="Cell such as B12")),
    "calc": (calc, "Do any sum: work out an Excel formula over the files. Use this for every figure you need that no cell holds.",
             _schema(file="File name, or a report name such as costs to get every period", sheet="Sheet name",
                     formula='Excel formula, such as =SUMIF(C:C,"Nordic Freight",E:E). Other sheets of the same file are allowed')),
    "search": (search, "Find text in any file.", _schema(text="Text to look for")),
    "data": (data, "The tables made from the files: columns, links, what is uncertain, and what the person must approve.", _schema()),
    "sql": (sql, f"Ask the data anything with one read-only SQLite SELECT, across files and months. At most {ROWS} rows and {SECONDS} seconds.",
            _schema(query="SELECT ... on the tables and views that data lists")),
    "notes": (notes, "Every comment, note and remark that people wrote in the files, with its place.", _schema()),
    "compare": (compare, "Show which typed cells change between versions of a report. These are the manual inputs.",
                _schema(report="Report name from overview, such as costs", sheet="Sheet name")),
}


DATA_TOOLS = {"data", "sql"}


def call(ws, name, args):
    """Run a tool. Returns (text, is_error)."""
    if name not in TOOLS:
        return f"No tool {name!r}", True
    fn, _, schema = TOOLS[name]
    args = args if isinstance(args, dict) else {}
    missing = [k for k in schema["required"] if not isinstance(args.get(k), str)]
    if missing:
        return f"Missing: {', '.join(missing)}", True
    try:
        return fn(ws, **{k: str(v) for k, v in args.items() if k in schema["properties"]}), False
    except ToolError as e:
        return str(e), True
    except (RecursionError, MemoryError, OverflowError, ValueError, IndexError, SyntaxError):
        return "That is too large or too unusual to work out here", True


# ---- the agents' final answer, and the checks it must pass ----

PLAN_SCHEMA = {
    "type": "object", "additionalProperties": False,
    "required": ["summary", "reports", "improvements", "questions"],
    "properties": {
        "summary": {"type": "string", "description": "What these files do for the business and the main point for the owner. Three sentences at most."},
        "reports": {"type": "array", "items": {
            "type": "object", "additionalProperties": False, "required": ["name", "purpose", "monthly_steps"],
            "properties": {"name": {"type": "string", "description": "Report name from overview"},
                           "purpose": {"type": "string"},
                           "monthly_steps": {"type": "array", "items": {"type": "string"}, "description": "What a person does by hand each time"}}}},
        "improvements": {"type": "array", "description": "Most valuable first", "items": {
            "type": "object", "additionalProperties": False, "required": ["title", "why", "how", "kind", "effort", "findings", "evidence"],
            "properties": {"title": {"type": "string"}, "why": {"type": "string", "description": "What goes wrong today, with real figures"},
                           "how": {"type": "string", "description": "The change, concretely"},
                           "kind": {"type": "string", "enum": ["correct", "automate", "standardise", "simplify"]},
                           "effort": {"type": "string", "enum": ["minutes", "hours", "days"]},
                           "findings": {"type": "array", "items": {"type": "string"}, "description": "Ids such as F1"},
                           "evidence": {"type": "array", "items": {"type": "string"}, "description": "Cells written as file.xlsx › Sheet!B4"}}}},
        "questions": {"type": "array", "items": {"type": "string"}, "description": "What only the people who use the files can answer"},
    },
}


def _numbers(text):
    return {float(n.replace(",", "")) for n in re.findall(r"(?<![\w.])\d[\d,]*(?:\.\d+)?", text) if n.strip(",")}


def unknown_figures(texts, seen_text):
    """Figures of 1,000 or more, or with decimals, that no tool returned."""
    known, bad = _numbers(seen_text), []
    for t in texts:
        for n in sorted(_numbers(t)):
            places = 0 if n == int(n) else len(str(n).split(".")[1])
            # A bare year is not a figure.
            if (n >= 1000 or places) and not any(round(k, places) == n for k in known) and not re.search(rf"(?<![\d,.]){int(n)}(?![\d,.]*\d)", t if 1990 <= n <= 2100 else ""):
                bad.append(f"The figure {n:,.10g} in {t[:60]!r} did not come from any tool. Use figures the tools gave you, and calc for sums")
    return bad


_KINDS = {"object": dict, "array": list, "string": str}


def _shape(value, schema, at="The plan"):
    """The first thing that does not follow the format, or "". The page needs lists to be lists and text to be text."""
    if not isinstance(value, _KINDS[schema["type"]]):
        return f"{at} must be {'a list' if schema['type'] == 'array' else 'text' if schema['type'] == 'string' else 'an object'}"
    if schema["type"] == "object":
        if missing := [k for k in schema["required"] if k not in value]:
            return f"{at} needs: {', '.join(missing)}"
        return next((w for k, s in schema["properties"].items() if (w := _shape(value[k], s, k))), "")
    if schema["type"] == "array":
        return next((w for v in value if (w := _shape(v, schema["items"], f"Each item of {at}"))), "")
    return f"{at} must be one of: {', '.join(schema['enum'])}" if value not in schema.get("enum", [value]) else ""


def check_plan(ws, plan, seen_text):
    """Reasons to send a plan back: made-up cells, findings, reports or figures. Empty means it passes."""
    bad = []
    if why := _shape(plan, PLAN_SCHEMA):
        return [why]
    for r in plan["reports"]:
        if r["name"].lower() not in ws.folder.series:
            bad.append(f"There is no report called {r['name']!r}")
    used, titles = set(), set()
    for i in plan["improvements"]:
        if not i["evidence"]:
            bad.append(f"{i['title']!r} cites no cells")
        bad += [f"{i['title']!r} cites {e!r}, which is not a filled cell in these files" for e in i["evidence"] if not ws.has_cell(e)]
        bad += [f"{i['title']!r} cites {f!r}, which is not a finding" for f in i["findings"] if f not in {x.id for x in ws.findings}]
        # One button decides one improvement, so nothing may sit under two of them.
        bad += [f"{f} is in more than one improvement. Keep it in one" for f in i["findings"] if f in used]
        bad += [f"Two improvements are called {i['title']!r}. Give each its own title"] * (i["title"] in titles)
        used |= set(i["findings"])
        titles.add(i["title"])
    return bad + unknown_figures(
        [plan["summary"], *plan["questions"], *(t for r in plan["reports"] for t in (r["purpose"], *r["monthly_steps"])),
         *(t for i in plan["improvements"] for t in (i["title"], i["why"], i["how"]))], seen_text)


def plan_text(plan):
    return json.dumps(plan, indent=2, ensure_ascii=False)
