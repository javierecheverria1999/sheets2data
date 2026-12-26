"""Make approved changes in copies of the workbooks, then recalculate everything and list what moved.

Every change names the approved item it carries out. What was edited is read back from the finished files and compared with
the originals, so the record does not depend on what the assistant says it did.

The assistant describes the changes as a list of simple steps. It cannot run code on the files, and the originals are
never written to. Every formula in the changed copies is worked out again and compared with the original figures.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import math
import re
import shutil
import zipfile
from collections import Counter
from html import escape as e
from html import unescape
from pathlib import Path

from openpyxl.formula.translate import Translator
from openpyxl.styles import Font
from openpyxl.utils.exceptions import IllegalCharacterError
from openpyxl.utils import range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation

from . import runtime
from .books import Folder, same, split_name
from .corrections import open_copy, put, write_copies
from .formula import a1, refs
from .runtime import ExcelError, Run
from .safe import Unsafe, compile_formula, new_formula
from .tools import ToolError, show_figure, unknown_figures

STEPS = {  # what each step needs
    "correct": {"finding"}, "set": {"file", "sheet", "cell", "value"}, "fill": {"file", "sheet", "range", "formula"},
    "replace": {"file", "sheet", "range", "find", "with"}, "add_sheet": {"file", "sheet", "rows"},
    "copy": {"file", "sheet", "range", "to_file", "to_sheet", "to_cell"}, "dropdown": {"file", "sheet", "range", "source"},
    "new_file": {"file", "from"},
}


def _area(text):
    try:
        c1, r1, c2, r2 = range_boundaries(str(text).replace("$", ""))
    except (ValueError, TypeError):
        raise ToolError(f"{text!r} is not a cell or range such as B4 or B4:B11") from None
    if None in (c1, r1, c2, r2):
        raise ToolError(f"{text!r} needs row numbers, such as B4:B11")
    if (r2 - r1 + 1) * (c2 - c1 + 1) > 200_000:
        raise ToolError(f"{text!r} is too large")
    return r1, c1, r2, c2


class _Copies:
    """The open copies. Files are only opened when a step touches them."""

    def __init__(self, ws, out):
        self.ws, self.out, self.open, self.change = ws, out, {}, 0
        self.touched = {}   # (file, sheet, row, col) -> number of the change that wrote it
        self.changed = {}   # file -> numbers of the changes that touched it
        self.extra = []     # (file, where, what) for edits that are not a cell's content
        self.source = {}    # new file -> the file it is a copy of

    def files(self, name):
        """A file name, or a report name for every period of it."""
        if (self.out / name).is_file() and Path(name).name == name:
            return [name]
        versions = self.ws.folder.series.get(name.lower())
        if not versions:
            raise ToolError(f"No file or report {name!r}")
        return [b.name for b in versions.values()]

    def book(self, name):
        if name not in self.open:
            self.open[name] = open_copy(self.out / name, self.ws.folder.book(self.source.get(name, name)))
        return self.open[name]

    def sheet(self, name, sheet):
        wb = self.book(name)
        found = next((s for s in wb.sheetnames if s.lower() == str(sheet).lower()), None)
        if found is None:
            raise ToolError(f"No sheet {sheet!r} in {name}. Sheets: {', '.join(wb.sheetnames)}")
        return wb[found]

    def mark(self, name):
        self.changed.setdefault(name, set()).add(self.change)

    def formula(self, name, text):
        wb = self.book(name)
        return new_formula(text, wb.sheetnames, len(getattr(wb, "_external_links", [])))

    def write(self, name, sh, r, c, value, note="", text=False):
        cell = sh.cell(r, c)
        old = cell.value
        if type(cell).__name__ in {"MergedCell", "Covered"}:
            raise ToolError(f"{sh.title}!{a1(r, c)} in {name} is inside a merged cell. Use its top left cell")
        if getattr(old, "ref", a1(r, c)) != a1(r, c):
            raise ToolError(f"{sh.title}!{a1(r, c)} in {name} holds a formula that fills {old.ref}. It cannot be changed here")
        if value is not None and not isinstance(value, (str, int, float)) or isinstance(value, float) and not math.isfinite(value):
            raise ToolError(f"{sh.title}!{a1(r, c)} in {name} needs text, a number or a formula")
        if isinstance(value, str) and value.startswith("=") and not text:
            value = self.formula(name, value)
        if old == value and type(old) is type(value):
            return
        put(cell, value, note, text)
        self.touched[name, sh.title, r, c] = self.change
        self.mark(name)

    def save(self):
        for name, wb in self.open.items():
            wb.save(self.out / name)
        self.open.clear()


def _step(copies, step, note):
    do = step["do"]
    if do == "new_file":
        name = step["file"]
        if Path(name).name != name or not re.fullmatch(r"[^/\\:*?\"<>|\x00-\x1f~.][^/\\:*?\"<>|\x00-\x1f]*\.xls[xm]", name, re.I) or (copies.out / name).exists():
            raise ToolError(f"{name!r} must be a new .xlsx file name")
        source, = copies.files(step["from"])[-1:]
        if Path(source).suffix.lower() != Path(name).suffix.lower():
            raise ToolError(f"{name!r} must end like {source!r}")
        copies.save()
        shutil.copyfile(copies.out / source, copies.out / name)
        copies.source[name] = copies.source.get(source, source)
        copies.mark(name)
        copies.extra.append((name, "", f"New file, a copy of {source}"))
        # What was already changed in the source came along.
        copies.touched.update({(name, *k[1:]): n for k, n in copies.touched.items() if k[0] == source})
        return
    for name in copies.files(step["file"]):
        if do == "add_sheet":
            wb = copies.book(name)
            if step["sheet"].lower() in {s.lower() for s in wb.sheetnames}:
                raise ToolError(f"{name} already has a sheet {step['sheet']!r}")
            if len(step["sheet"]) > 31 or re.search(r"[\x00-\x1f]|^'|'$", step["sheet"]) or not step["sheet"].strip():
                raise ToolError(f"{step['sheet']!r} cannot be a sheet name. Use 1 to 31 letters")
            sh = wb.create_sheet(step["sheet"])
            copies.mark(name)
            copies.extra.append((name, sh.title, "New sheet"))
            for r, row in enumerate(step["rows"], 1):
                for c, v in enumerate(row, 1):
                    if v is not None:
                        copies.write(name, sh, r, c, v)
                        if r == 1:
                            sh.cell(r, c).font = Font(bold=True)
            for c in range(1, max(map(len, step["rows"]), default=1) + 1):
                sh.column_dimensions[a1(1, c)[:-1]].width = 24
            continue
        sh = copies.sheet(name, step["sheet"])
        r1, c1, r2, c2 = _area(step["cell"] if do == "set" else step["range"])
        cells = [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        if do == "set":
            copies.write(name, sh, r1, c1, step["value"], note)
        elif do == "fill":
            formula = "=" + str(step["formula"]).lstrip("=")
            for r, c in cells:
                copies.write(name, sh, r, c, Translator(formula, origin=a1(r1, c1)).translate_formula(a1(r, c)), note if (r, c) == cells[0] else "")
        elif do == "replace":
            find, new, hits = str(step["find"]), str(step["with"]), 0
            if not find:
                raise ToolError("Say which text to find")
            # 1.08 must not match inside 11.08 or 1.085, nor Nordic inside Nordics.
            edge = lambda ch: r"(?<![\w.])" if ch else r"(?![\w]|\.\d)"  # noqa: E731
            pattern = (edge(1) if re.match(r"\w", find) else "") + re.escape(find) + (edge(0) if re.search(r"\w$", find) else "")
            for r, c in cells:
                v = sh.cell(r, c).value if r <= sh.max_row else None
                v = str(v) if isinstance(v, (str, list)) else None  # a list is text with several fonts
                if v and re.search(pattern, v):
                    hits += 1
                    copies.write(name, sh, r, c, re.sub(pattern, lambda _: new, v), note if hits == 1 else "", text=sh.cell(r, c).data_type != "f")
            if not hits and len(copies.files(step["file"])) == 1:
                raise ToolError(f"{find!r} is not in {sh.title}!{step['range']} of {name}")
        elif do == "dropdown":
            source = copies.formula(name, "=" + str(step["source"]).lstrip("="))
            rule = DataValidation(type="list", formula1=source, allow_blank=True, showErrorMessage=True,
                                  errorTitle="Not on the list", error="Choose a name from the list, or add it to the list first.")
            rule.add(step["range"])
            sh.add_data_validation(rule)
            copies.mark(name)
            copies.extra.append((name, f"{sh.title}!{step['range']}", f"Only accepts names from {source[1:]}"))


def calculate(folder, original):
    """Work out every cell of a folder. Returns ({(file, sheet, r, c): value}, {cells that could not be worked out}).

    Those keep the result Excel saved in the original, if their formula is still the same.
    """
    values, unknown, compiled = {}, set(), {}

    def saved(b, name, r, c):
        o = original.book(b.name)
        o = o.sheets.get(name) if o else None
        return o.values.get((r, c)) if o and o.formulas.get((r, c)) == b.sheets[name].formulas.get((r, c)) else None

    def missing_file(b, period, text):
        """Does it need a workbook that is not in this folder? Then only Excel's saved result can be used."""
        tree = folder.tree(text, b) if "[" in text else None
        return tree and any(folder.at(split_name(Path(b.links.get(t[1], t[1])).stem)[0], period) is None for t in refs(tree) if t[1])

    for period in folder.periods:
        run, here = Run({k: dict(cells) for k, cells in folder.saved_sheets(period).items()}, []), []
        for series in folder.series:
            b = folder.at(series, period)
            if b is None:
                continue
            count = b.period == period or period == folder.periods[0]
            for name, sh in b.sheets.items():
                for (r, c), text in sh.formulas.items():
                    src, _ = folder.python(b, name, r, c)
                    if src is not None and src not in compiled:
                        try:
                            compiled[src] = compile_formula(src)
                        except (Unsafe, SyntaxError):
                            compiled[src] = None  # never run
                    if src is None or compiled[src] is None or missing_file(b, period, text):
                        run.sheets[series, name][r, c] = saved(b, name, r, c)
                        if count:
                            unknown.add((b.name, name, r, c))
                        continue
                    run.logic[series, name, r, c] = compiled[src]
                if count:
                    here.append((b, name, sh))
        for b, name, sh in here:
            for r, c in sh.values.keys() | sh.formulas.keys():
                v = run.value(b.series, name, r, c)
                if isinstance(v, ExcelError) and v.code not in runtime.ERRORS:  # our own way of saying "cannot tell"
                    unknown.add((b.name, name, r, c))
                    v = saved(b, name, r, c)
                values[b.name, name, r, c] = v.code if isinstance(v, ExcelError) else v
    return values, unknown


# What the library that writes the copies can drop: in the plural, with where it lives in the file.
_PARTS = {"charts": r"charts/chart(ex)?\d*\.xml$", "pivot tables": r"pivotTables/pivotTable", "slicers": r"slicers/", "timelines": r"timelines/",
          "buttons and form controls": r"(ctrlProps/|activeX/activeX\d*\.xml$)", "embedded documents": r"embeddings/",
          "replies in comments": r"threadedComments/", "macros": r"vbaProject\.bin$", "links to databases or queries": r"(xl/connections\.xml$|queryTables/)",
          "the data model": r"xl/model/"}
_TAGS = {"pictures": ("drawings/drawing", r"pic\b"), "shapes and text boxes": ("drawings/drawing", r"(?:sp|cxnSp)\b"),
         "small charts inside cells": ("worksheets/", r"sparkline\b"), "some colour rules": ("worksheets/", r"cfRule\b"),
         "some headers or footers": ("worksheets/", r"(?:odd|even|first)(?:Header|Footer)(?: [^>]*)?>[^<]"),
         "some drop-down lists or entry rules": ("worksheets/", r"dataValidation\b"), "pictures in headers or footers": ("worksheets/", r"legacyDrawingHF\b")}


def _features(path):
    found = Counter()
    with zipfile.ZipFile(path) as z:
        # With chart sheets in the file, print settings are written against the wrong sheet. Count those that name their own.
        book = z.read("xl/workbook.xml").decode("utf-8", "replace") if "xl/workbook.xml" in z.namelist() else ""
        tabs = [unescape(n) for n in re.findall(r"<(?:\w+:)?sheet [^>]*?\bname=\"([^\"]*)", book)]
        for i, where in re.findall(r"<(?:\w+:)?definedName [^>]*_xlnm\.Print_[^>]*localSheetId=\"(\d+)\"[^>]*>([^<]*)", book):
            own = tabs[int(i)] if int(i) < len(tabs) else None
            found["print areas or repeated title rows"] += unescape(where).rsplit("!", 1)[0].split(",")[0].strip("'").replace("''", "'") == own
        for name in z.namelist():
            if name.endswith("/"):
                continue
            found.update(k for k, where in _PARTS.items() if re.search(where, name))
            tags = {k: tag for k, (where, tag) in _TAGS.items() if where in name and name.endswith(".xml")}
            if tags:
                xml = re.sub(rb"&amp;[LCR]", b"", z.read(name))  # a header with only these is empty
                found.update({k: len(re.findall(rb"<(?:\w+:)?(?:%s)" % tag.encode(), xml)) for k, tag in tags.items()})
                found["formulas that fill neighbouring cells by themselves"] += len(re.findall(rb"<(?:\w+:)?c [^>]*\bcm=", xml))
    return found


def _losses(before, after):
    """(what is missing or fewer in the copy, what is there but was rebuilt)."""
    a, b = _features(before), _features(after)
    return [k for k in a if b[k] < a[k]], [k for k in ("charts", "pivot tables") if a[k] and b[k] >= a[k]]


def _contents(sheet, r, c):
    return sheet.formulas.get((r, c), sheet.values.get((r, c)))


def _edits(folder, old, new, touched):
    """[where, before, after] for every cell that differs, read from the two files. Cells below each other with the same edit are one line."""
    out = []
    for name, sh in new.sheets.items():
        was, last = old.sheets.get(name), None
        cells = sh.values.keys() | sh.formulas.keys() | (was.values.keys() | was.formulas.keys() if was else set())
        for r, c in sorted(cells, key=lambda k: (k[1], k[0])):
            x, y = _contents(was, r, c) if was else None, _contents(sh, r, c)
            if type(x) is type(y) and x == y or isinstance(x, (int, float)) and isinstance(y, (int, float)) and same(x, y):
                continue
            if (new.name, name, r, c) not in touched:
                if x in (None, "") and y in (None, "") or isinstance(x, str) and isinstance(y, str) and x.split() == y.split():
                    continue  # empty text, and spaces at the ends of text, are not kept reliably in the file
                raise ToolError(f"Not delivered, because {name}!{a1(r, c)} in {new.name} would have changed without being asked for")
            shape = [folder.python(b, name, r, c)[0] or b.sheets[name].formulas[r, c] if b and name in b.sheets and (r, c) in b.sheets[name].formulas
                     else v for b, v in ((old, x), (new, y))]
            if last and last[3:] == [r - 1, c, shape]:
                last[0][2], last[3] = r, r
            else:
                last = [[name, r, r, c], x, y, r, c, shape]
                out.append(last)
    if gone := old.sheets.keys() - new.sheets.keys():
        raise ToolError(f"Not delivered, because {new.name} would have lost the sheet {', '.join(sorted(gone))}")
    show = lambda v: v if isinstance(v, str) else show_figure(v)  # noqa: E731
    return [[f"{new.name} › {n}!{a1(r1, c)}" + (f":{a1(r2, c)}" if r2 > r1 else ""), show(x), show(y)] for (n, r1, r2, c), x, y, *_ in out]


def _hash(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def version():
    here = [*Path(__file__).parents][:3][-1] / "pyproject.toml"
    if here.is_file() and (m := re.search(r'^version = "([^"]+)"', here.read_text("utf-8"), re.M)):
        return m[1]
    from importlib import metadata
    try:
        return metadata.version("sheets2data")
    except metadata.PackageNotFoundError:
        return "unknown"


def _check_approval(plan, approved):
    """Every change must carry out something the person said yes to. Returns [{ids}] in the order of the changes."""
    out, said = [], "; ".join(f"{i} ({a['title']})" if i != "idea: " + a["title"] else i for i, a in approved.items()) or "nothing yet"
    for ch in plan["changes"]:
        ids = ch.get("for", [])
        ids = [ids] if isinstance(ids, str) else ids
        if not isinstance(ids, list) or not all(isinstance(i, str) for i in ids):
            raise ToolError(f'"for" in {ch["title"]!r} must be a list, such as ["F1"]')
        ids = [i if i in approved or f"idea: {i}" not in approved else f"idea: {i}" for i in ids]
        ids += [f for s in ch["steps"] if s["do"] == "correct" and (f := str(s["finding"]).strip().upper()) not in ids]
        if not ids:
            raise ToolError(f'Say which approved item {ch["title"]!r} carries out, such as "for": ["F1"]. Approved: {said}')
        if bad := [i for i in ids if i not in approved]:
            raise ToolError(f"{', '.join(bad)} is not approved. Only make the changes the person said yes to. Approved: {said}. "
                            "For anything else, add it to the plan and submit it, so they can decide")
        out.append(ids)
    return out


def deliver(ws, plan, out, known, approved=None):
    """Carry out the steps. Returns the record for the page.

    `plan` is {"changes": [{"title", "for": [ids], "steps": [...]}], "handover": [...]}. `approved` is what the person said yes to:
    {id: {"title", "detail", "at", "files"}}. Without it, as when called from your own code, approval is not checked.
    """
    if not isinstance(plan, dict) or not isinstance(plan.get("changes"), list) or not plan["changes"]:
        raise ToolError('Give {"changes": [{"title": "...", "steps": [...]}], "handover": ["..."]}')
    texts = [str(t) for t in plan.get("handover", [])]
    for ch in plan["changes"]:
        if not isinstance(ch, dict) or not ch.get("title") or not isinstance(ch.get("steps"), list):
            raise ToolError("Each change needs a title and a list of steps")
        texts.append(str(ch["title"]))
        for s in ch["steps"]:
            do = s.get("do") if isinstance(s, dict) else None
            if do not in STEPS:
                raise ToolError(f"Unknown step {do!r}. Steps: {', '.join(STEPS)}")
            if missing := STEPS[do] - s.keys():
                raise ToolError(f"The step {do!r} in {ch['title']!r} needs: {', '.join(sorted(missing))}")
            texts += [str(s[k]) for k in ("value", "formula", "with", "rows") if k in s]
    if bad := unknown_figures(texts, known):
        raise ToolError("\n- ".join(["Some figures are not from the files:", *bad]))

    carries = [[] for _ in plan["changes"]] if approved is None else _check_approval(plan, approved)

    out, draft = Path(out), Path(out).with_name("draft")
    if out.exists():
        raise ToolError(f"{out} already exists. Deliveries are kept, not replaced")
    shutil.rmtree(draft, ignore_errors=True)
    draft.mkdir(parents=True)
    try:
        for b in ws.folder.books:
            shutil.copyfile(b.path, draft / b.name)
        originals = {b.name: _hash(draft / b.name) for b in ws.folder.books}
        copies, steps = _Copies(ws, draft), [(n, ch["title"], s) for n, ch in enumerate(plan["changes"]) for s in ch["steps"]]
        ids = {str(s["finding"]): n for n, _, s in steps if s["do"] == "correct"}
        if ids:
            write_copies(ws, list(ids), draft)
            for i, copies.change in ids.items():
                for series, period, sheet, r, c, _ in ws.finding(i).fixes:
                    copies.touched[ws.folder.series[series][period].name, sheet, r, c] = copies.change
                    copies.mark(ws.folder.series[series][period].name)
        for copies.change, title, s in steps:
            if s["do"] not in {"correct", "copy"}:
                try:
                    _step(copies, s, title)
                except Unsafe as x:
                    raise ToolError(f"{title}: {x}") from None
                except (KeyError, TypeError, ValueError, AttributeError, IllegalCharacterError) as x:
                    raise ToolError(f"The step {s['do']!r} in {title!r} did not work: {type(x).__name__}: {x}") from None
        copies.save()

        # Copied figures come last, from the recalculated files. Repeat until nothing moves, as one copy can feed another.
        pastes = [x for x in steps if x[2]["do"] == "copy"]
        values, unknown = calculate(Folder(draft), ws.folder)
        for _ in range(4 if pastes else 0):
            moved = False
            for copies.change, title, s in pastes:
                source, target = copies.files(s["file"]), copies.files(s["to_file"])
                if len(source) != 1 or len(target) != 1:
                    # Report names: pair the files of the same period.
                    by = {split_name(Path(f).stem)[1]: f for f in source}
                    pairs = [(by[p], f) for f in target if (p := split_name(Path(f).stem)[1]) in by]
                else:
                    pairs = [(source[0], target[0])]
                if not pairs:
                    raise ToolError(f"No files of the same month to copy between in {title!r}")
                r1, c1, r2, c2 = _area(s["range"])
                tr, tc, *_ = _area(s["to_cell"])
                for a, b in pairs:
                    from_sheet = copies.sheet(a, s["sheet"]).title
                    to = copies.sheet(b, s["to_sheet"])
                    for r in range(r1, r2 + 1):
                        for c in range(c1, c2 + 1):
                            v, k = values.get((a, from_sheet, r, c)), (b, to.title, tr + r - r1, tc + c - c1)
                            if (a, from_sheet, r, c) in unknown or isinstance(v, str) and v in runtime.ERRORS:
                                raise ToolError(f"{from_sheet}!{a1(r, c)} in {a} has no usable result to copy")
                            if v is not None and not same(v, values.get(k)):
                                copies.write(b, to, *k[2:], str(v) if isinstance(v, str) else v, title if (r, c) == (r1, c1) else "", text=True)
                                moved = True
            copies.save()
            if not moved:
                break
            values, unknown = calculate(Folder(draft), ws.folder)

        # Compare with the same calculation on the originals, so a difference is the change's doing and not ours.
        if not hasattr(ws, "baseline"):
            ws.baseline = calculate(ws.folder, ws.folder)
        before, no_before = ws.baseline
        changed, errors, unsure, kept, new_folder = [], [], [], 0, Folder(draft)
        for key, v in sorted(values.items(), key=lambda x: str(x[0])):
            file, sheet, r, c = key
            was = (copies.source.get(file, file), sheet, r, c)
            if key in unknown or was in no_before:
                continue
            x, place = before.get(was), f"{file} › {sheet}!{a1(r, c)}"
            if isinstance(v, str) and v in runtime.ERRORS and not (isinstance(x, str) and x in runtime.ERRORS):
                errors.append(f"{place} now shows {v}")
            o = ws.folder.book(file)
            o = o.sheets.get(sheet) if o else None
            if o is None:
                continue
            old, calculated = o.values.get((r, c)), (r, c) in o.formulas
            if same(x, v):
                kept += calculated or isinstance(old, (int, float))
            elif calculated and old is not None and not same(x, old):
                unsure.append(place)  # Excel's own result differs from ours before the change, so ours after it proves nothing
            else:
                # The original's label: the copy has no saved results, so it cannot tell which columns hold figures.
                changed.append([o.label(r, c), place, show_figure(x if old is None else old), show_figure(v), calculated])
        if errors:
            raise ToolError("Not delivered, because these cells would show errors:\n- " + "\n- ".join(errors[:20]))
        used = sorted(copies.changed)
        if not used:
            raise ToolError("These steps change nothing")
        edits, losses, rebuilt = [], [], []
        for name in used:
            old, new = ws.folder.book(copies.source.get(name, name)), new_folder.book(name)
            if new is None:
                raise ToolError(f"{name} could not be read back: {dict(new_folder.skipped).get(name, 'unknown reason')}")
            edits += [[f"{f} › {where}" if where else f, "", what] for f, where, what in copies.extra if f == name]
            edits += _edits(new_folder, old, new, copies.touched)
            for into, what in zip((losses, rebuilt), _losses(old.path, draft / name)):
                into += [f"{name}: {', '.join(what)}"] * bool(what)
        # Say so when a change reaches a report that the approved item never mentioned.
        outside = [f"“{ch['title']}” also changed {f}, which the approved item did not mention" for n, ch in enumerate(plan["changes"]) if approved is not None
                   for f in used if n in copies.changed[f] and f not in copies.source
                   and split_name(Path(f).stem)[0] not in {split_name(Path(p).stem)[0] for i in carries[n] for p in approved[i]["files"]}]
        for p in draft.iterdir():
            if p.name not in used:
                p.unlink()
        record = {"changes": [c["title"] for c in plan["changes"]], "handover": [str(t) for t in plan.get("handover", [])],
                  "files": used, "figures": changed, "kept": kept, "edited": len(copies.touched),
                  "unchecked": [f"{f} › {s}!{a1(r, c)}" for f, s, r, c in sorted(unknown & copies.touched.keys())] + unsure,
                  "unknown": sum(k[0] in used and k not in copies.touched for k in unknown),
                  "losses": losses, "rebuilt": rebuilt, "edits": edits, "outside": outside,
                  "when": dt.datetime.now().astimezone().isoformat(sep=" ", timespec="seconds"), "version": version(),
                  "approvals": [{"id": i, **{k: approved[i].get(k, "") for k in ("title", "detail", "at")}} for i in dict.fromkeys(i for x in carries for i in x)],
                  "hashes": [[f, copies.source.get(f, f), originals[copies.source.get(f, f)], _hash(draft / f)] for f in used]}
        if isinstance(plan.get("name"), str) and plan["name"].strip():
            record["name"] = plan["name"].strip()
        (draft / "What changed.html").write_text(summary(record), "utf-8")
        draft.replace(out)
        return record
    except OSError as x:
        raise ToolError(f"The files could not be copied ({x.strerror or type(x).__name__}). Close them in Excel and try again") from None
    finally:
        shutil.rmtree(draft, ignore_errors=True)


def summary(rec):
    """The change record: one page to read, print or file."""
    from .report import CSS, HEAD, _table
    items = lambda xs: "<ul>" + "".join(f"<li>{e(x)}</li>" for x in xs) + "</ul>"  # noqa: E731
    most = 5_000
    more = lambda xs: f"<p>And {len(xs) - most:,} more.</p>" if len(xs) > most else ""  # noqa: E731
    out = [f"{HEAD}<title>What changed</title><style>{CSS}</style></head><body><main>",
           "<h1>What changed in your Excel files</h1>", f"<p class=soft>{e(rec['when'])}. {len(rec['figures']):,} figures changed. {rec['kept']:,} were recalculated or compared and are exactly as before.</p>",
           "<h2>Changes made</h2>", items(rec["changes"])]
    if rec["approvals"]:
        out += ["<h2>What was approved</h2>", _table(["Approved", "What it said", "When"], [(e(a["title"]), e(a["detail"]), e(a["at"])) for a in rec["approvals"]])]
    if rec["outside"]:
        out += ["<h2>Check that you wanted this</h2>", items(rec["outside"])]
    if rec["handover"]:
        out += ["<h2>What to do from now on</h2>", items(rec["handover"])]
    if rec["figures"]:
        out += ["<h2>Every figure that changed</h2>", _table(["Figure", "Where", "Before", "After"],
                [(e(a), f"<code>{e(b)}</code>", e(x), e(y)) for a, b, x, y, _ in rec["figures"][:most]], (2, 3)), more(rec["figures"])]
    out += ["<h2>Every edit</h2><p>Worked out by comparing the new files with the originals. Cells next to each other with the same edit are on one line.</p>",
            _table(["Where", "Before", "After"], [(f"<code>{e(a)}</code>", e(x), e(y)) for a, x, y in rec["edits"][:most]]), more(rec["edits"])]
    if rec["unchecked"]:
        out += ["<h2>Check these yourself</h2><p>These formulas use something that could not be recalculated here.</p>", items(rec["unchecked"])]
    if rec["unknown"]:
        out.append(f"<p>{rec['unknown']:,} other formulas in these files could not be recalculated here. Excel works them out when you open the files.</p>")
    if rec["losses"]:
        out += ["<h2>Not carried over</h2><p>These are missing from the changed copies. Copy them across from your originals.</p>", items(rec["losses"])]
    if rec["rebuilt"]:
        out += ["<h2>Check how these look</h2><p>These are in the changed copies, but their styling may differ from the original.</p>", items(rec["rebuilt"])]
    out += ["<h2>Record</h2>", _table(["", ""], [("Made", e(rec["when"])), *([("Name given", e(rec["name"]))] if "name" in rec else []), ("Made with", f"Sheets2Data {e(rec['version'])}")]),
            "<p>The codes below are SHA-256 fingerprints. A file with the same fingerprint is exactly the file used or made here. "
            "Saving a new file in Excel changes its fingerprint, so keep an unopened copy with this record.</p>",
            _table(["New file", "Fingerprint", "Made from", "Fingerprint of the original"],
                   [(e(f), f"<code>{new}</code>", e(source), f"<code>{old}</code>") for f, source, old, new in rec["hashes"]])]
    out.append("<p class=soft>Changed cells are yellow. Open each file in Excel and save it once so it stores the new results. Your original files were not touched.</p></main></body></html>")
    return "\n".join(out)
