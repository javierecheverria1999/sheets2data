"""A folder of recurring workbooks: which files are the same report, and which month each one is."""
from __future__ import annotations

import csv
import datetime as dt
import io
import re
from collections import defaultdict
from dataclasses import dataclass, field
from functools import cached_property
from pathlib import Path
from urllib.parse import unquote

from . import xlsx
from .formula import Unsupported, a1, in_words, needs_open, parse, to_python
from .periods import Partial, Period, parse_period
from .runtime import ERRORS, Cells, Run, clean
from .safe import Unsafe, check_file, compile_formula


@dataclass
class Sheet:
    name: str
    values: dict    # (row, col) -> value as saved by Excel
    formulas: dict  # (row, col) -> formula text
    visible: bool = True
    arrays: dict = field(default_factory=dict)  # (row, col) -> (first row, first col, last row, last col, spills) of its array formula
    groups: dict = field(default_factory=dict)  # (row, col) -> number shared by cells holding copies of one formula
    values_only: bool = False  # formulas cannot be seen in this kind of file

    @cached_property
    def rows(self):
        return max((r for r, _ in self.values), default=0)

    @cached_property
    def cols(self):
        return max((c for _, c in self.values), default=0)

    @property
    def hidden_rows(self):
        """Rows someone hid. Rows a filter leaves out for now do not count."""
        return frozenset() if getattr(self.values, "filtered", False) else getattr(self.values, "hidden", frozenset())

    def typed(self, r, c):
        """A number someone typed or pasted here, or None."""
        if self.values_only:
            return None  # it may just as well have been calculated
        v = self.values.get((r, c))
        return v if (r, c) not in self.formulas and isinstance(v, (int, float)) and not isinstance(v, bool) else None

    @cached_property
    def is_list(self):
        """A long table with a header row, such as an export, rather than a report."""
        return self.rows > 25 and self.header_row is not None

    @cached_property
    def header_row(self):
        for r in range(1, min(self.rows, 12) + 1):
            row = [self.values.get((r, c)) for c in range(1, self.cols + 1)]
            if sum(isinstance(v, str) and v != "" for v in row) >= max(2, 0.7 * self.cols):
                return r
        return None

    def header(self, r, c):
        top = self.header_row
        if top and top < r and self.values.get((top, c)) not in (None, ""):
            return str(self.values[top, c]).strip()
        for up in range(r - 1, 0, -1):
            v = self.values.get((up, c))
            if (up, c) not in self.formulas and v not in (None, "") and not isinstance(v, (int, float)):
                return v.strftime("%b %Y") if hasattr(v, "strftime") else str(v).strip()
        return ""

    def row_label(self, r, c):
        for left in range(1, c):
            v = self.values.get((r, left))
            if isinstance(v, str) and v.strip() and v not in ERRORS:
                return v.strip()
        return ""

    def label(self, r, c):
        """What a person would call this cell."""
        if self.is_list:
            return self.header(r, c) or a1(r, c)
        own = self.values.get((r, c))
        if isinstance(own, str) and (r, c) not in self.formulas and own.strip():
            return own.strip()
        row, head = self.row_label(r, c), self.header(r, c)
        numeric = [k for k in range(1, self.cols + 1) if isinstance(self.values.get((r, k)), (int, float))]
        if row and head and head != row and len(numeric) > 1:
            return f"{row} [{head}]"
        return row or head or a1(r, c)


@dataclass
class Book:
    path: Path
    series: str
    period: str
    sheets: dict
    links: dict = field(default_factory=dict)  # "1" -> file name, for [1]Sheet!A1
    names: dict = field(default_factory=dict)  # named range -> address or formula; names.tables holds Excel tables
    problems: list = field(default_factory=list)
    copies: dict = field(default_factory=dict)  # "1" -> {sheet: values}: what Excel remembers of a linked file
    from_1904: bool = False  # days are counted from 1904, as old Macs did

    @property
    def name(self):
        return self.path.name

    def cell(self, sheet, r, c):
        return f"{self.name} › {sheet}!{a1(r, c)}"


_DATE = re.compile(
    r"(?<![a-z\d])(?:(?:19|20)\d\d[-_. ]?(?:0[1-9]|1[0-2]|q[1-4])(?:[-_. ]?[0-3]\d)?|q[1-4][-_. ]?(?:20)?\d\d"
    r"|(?:0?[1-9]|1[0-2])[-_. ](?:19|20)\d\d"
    r"|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec|january|february|march|april|june|july|august|september"
    r"|october|november|december)(?:[-_. ]?(?:20)?\d\d)?)(?![a-z\d])", re.I)


_MONTH_NAMES = re.compile(r'\bTEXT\(.*"[^"]*(?:mmm|ddd)', re.I | re.S)
_BOOK = re.compile(r"(?<![\w\]])\[([^\[\]]+\.xls[xmb]?)\](?=[^\[\],+*/()]*!)", re.I)  # a file name written out in a formula
_ENGLISH = re.compile("jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|mon|tue|wed|thu|fri|sat|sun", re.I)


def _months_between(a, b):
    """How many months period a is before period b, or 0 when that is not clear."""
    if not all(re.fullmatch(r"\d{4}-\d\d", p) for p in (a, b)):
        return 0
    (y1, m1), (y2, m2) = (map(int, p.split("-")) for p in (a, b))
    return max((y2 - y1) * 12 + m2 - m1, 0)


def split_name(stem):
    """'Sales report 2025-03' -> ('sales report', '2025-03')."""
    m = _DATE.search(stem)
    if not m:
        return re.sub(r"[-_. ]+", " ", stem).strip().lower(), ""
    raw = re.sub(r"[_. ]+", "-", m.group())
    raw = re.sub(r"^(\d{4})(\d\d)$", r"\1-\2", raw)
    p = parse_period(raw)
    period = str(p) if isinstance(p, Period) else f"--{p.n:02d}" if isinstance(p, Partial) else m.group()
    rest = stem[:m.start()] + " " + stem[m.end():]
    return re.sub(r"[-_. ]+", " ", rest).strip().lower() or "report", period


def load_book(path) -> Book:
    path = Path(path)
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        check_file(path)
    book = Book(path, *split_name(path.stem), {})
    if path.suffix.lower() == ".csv":
        book.sheets[path.stem] = Sheet(path.stem, _read_csv(path), {}, values_only=True)
        return book
    if path.suffix.lower() == ".xls":
        book.sheets = {n: Sheet(n, v, {}, seen, values_only=True) for n, v, seen in _read_xls(path)}
        book.problems.append("This old .xls file was read for its figures only. Its formulas could not be seen. "
                             "Save it as .xlsx in Excel to have them checked")
        return book
    sheets, book.names, links, book.from_1904 = xlsx.read(path)
    for title, visible, values, formulas, arrays, groups in sheets:
        if not title.isprintable():
            raise Unsafe("a sheet name has hidden characters in it. Rename the sheet in Excel")
        book.sheets[title] = Sheet(title, values, formulas, visible, arrays, groups)
    for i, (target, copies) in links.items():
        book.links[i], book.copies[i] = Path(unquote(target).replace("\\", "/")).name, copies
    if any(s.formulas for s in book.sheets.values()) and all(s.values[k] is None for s in book.sheets.values() for k in s.formulas):
        book.problems.append("Formulas have no saved results. Open and save the file in Excel first")
    return book


def _csv_value(text, comma):
    """A CSV entry as Excel would read it, but codes such as 00123 stay text."""
    t = text.strip()
    if comma and re.fullmatch(r"-?\d+(\.\d{3})*,\d+", t):
        t = t.replace(".", "").replace(",", ".")
    if re.fullmatch(r"-?(0|[1-9]\d{0,14})", t):
        return int(t)
    if re.fullmatch(r"-?(0|[1-9]\d*|[1-9]\d{0,2}(,\d{3})+)\.\d+|-?[1-9]\d{0,2}(,\d{3})+", t):
        return float(t.replace(",", ""))
    if m := re.fullmatch(r"(\d{4})-(\d\d)-(\d\d)", t):
        try:
            return dt.datetime(*map(int, m.groups()))
        except ValueError:
            pass
    return text


def _read_csv(path):
    data = path.read_bytes()
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = data.decode("cp1252", "replace")
    top = [line for line in text.splitlines()[:20] if line.strip()]
    mark = max(",;\t|", key=lambda m: min((line.count(m) for line in top), default=0))
    rows = csv.reader(text.splitlines(keepends=True), delimiter=mark)
    return Cells({(r, c): _csv_value(v, mark == ";") for r, row in enumerate(rows, 1) for c, v in enumerate(row, 1) if v != ""})


def _read_xls(path):
    """Figures from an old Excel file. Needs the small extra package xlrd."""
    import xlrd
    with xlrd.open_workbook(str(path), on_demand=True, logfile=io.StringIO()) as wb:
        for sh in wb.sheets():
            values = Cells()
            for r in range(sh.nrows):
                for c in range(sh.ncols):
                    kind, v = sh.cell_type(r, c), sh.cell_value(r, c)
                    if kind == xlrd.XL_CELL_DATE:
                        try:
                            v = xlrd.xldate_as_datetime(v, wb.datemode)
                        except (xlrd.XLDateError, OverflowError):
                            pass
                    elif kind == xlrd.XL_CELL_ERROR:
                        v = xlrd.error_text_from_code.get(v, "#VALUE!")
                    elif kind == xlrd.XL_CELL_NUMBER:
                        v = int(v) if v == int(v) else v
                    elif kind == xlrd.XL_CELL_BOOLEAN:
                        v = bool(v)
                    if kind not in {xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK}:
                        values[r + 1, c + 1] = v
            yield sh.name, values, sh.visibility == 0


def unreadable(path):
    """Why a workbook cannot be opened, in words a person can act on. "" if it looks fine."""
    data = Path(path).read_bytes()
    if not data:
        return "this file is empty"
    if data[:4] == b"\xd0\xcf\x11\xe0":  # the container of old Excel files, and of protected new ones
        if "EncryptedPackage".encode("utf-16-le") in data:
            return "this file has a password. Open it in Excel, remove the password, save a copy and use that"
        return "this is an old Excel file with a new name. Open it in Excel and save it as Excel Workbook (.xlsx)"
    return "" if data[:2] == b"PK" else "this is not an Excel workbook, although its name says so"


def files_in(folder, *endings):
    """Files in a folder and below, without the copies sheets2data made itself: their folder holds a file called .sheets2data."""
    folder = Path(folder)
    made = {p.parent for p in folder.rglob(".sheets2data")} - {folder}
    return sorted(f for f in folder.rglob("*") if f.suffix.lower() in endings and not f.name.startswith("~$") and not made & set(f.parents))


class Folder:
    """All workbooks, grouped into series and ordered by period."""

    def __init__(self, path):
        self.path = Path(path)
        self.series, self.skipped = defaultdict(dict), []
        for f in files_in(self.path, ".xlsb", ".numbers"):
            self.skipped.append((f.name, "this format is not supported yet. Open it in Excel and save it as .xlsx"))
        for f in [x for e in (".xlsx", ".xlsm", ".csv", ".xls") for x in files_in(self.path, e)]:
            if self.path.resolve() not in f.resolve().parents:
                self.skipped.append((f.name, "this is a shortcut to a file outside the folder. Put a copy in the folder instead"))
                continue
            if not f.name.isprintable():
                self.skipped.append((repr(f.name), "its name has hidden characters in it. Rename the file"))
                continue
            try:
                b = load_book(f)
            except ImportError:
                self.skipped.append((f.name, "this is an old Excel file. Open it in Excel and save it as .xlsx"))
                continue
            except Exception as e:
                self.skipped.append((f.name, unreadable(f) or isinstance(e, Unsafe) and str(e) or "this file could not be opened. It may be damaged. "
                                     "Open it in Excel, save a copy and use that"))
                continue
            if b.period in self.series[b.series]:
                self.skipped.append((f.name, f"same report and period as {self.series[b.series][b.period].name}"))
                continue
            self.series[b.series][b.period] = b
        self.series = {k: dict(sorted(v.items())) for k, v in sorted(self.series.items()) if v}
        self._ready()

    @classmethod
    def of(cls, book):
        """A folder holding one workbook."""
        self = cls.__new__(cls)
        self.path, self.series, self.skipped = book.path.parent, {book.series: {book.period: book}}, []
        self._ready()
        return self

    def _ready(self):
        self._trees, self._sources, self._compiled, self._targets, self._languages, self._open = {}, {}, {}, {}, {}, set()

    @property
    def books(self):
        return [b for versions in self.series.values() for b in versions.values()]

    @property
    def periods(self):
        """Dated periods. A file with no date in its name, such as a running tracker, belongs to all of them."""
        return sorted({b.period for b in self.books} - {""}) or [""]

    def at(self, series, period):
        versions = self.series.get(series, {})
        return versions.get(period) or (versions.get("") if period in self.periods else None)

    def book(self, file):
        return next((b for b in self.books if b.name == file), None)

    def tree(self, text, book=None):
        return self._cached(text, book)[0]

    def _cached(self, text, book=None):
        names = book.names if book else None
        key = text, id(book) if names or getattr(names, "tables", None) else 0
        if key not in self._trees:
            try:
                self._trees[key] = parse(text, names), ""
            except Unsupported as e:
                self._trees[key] = None, str(e)
            except (RecursionError, ValueError, IndexError):
                self._trees[key] = None, "not a formula Excel would write"
        return self._trees[key]

    def python(self, book, sheet, r, c):
        """(source, reason it could not be translated) for one formula cell."""
        sh = book.sheets[sheet]
        if (r, c) in sh.arrays:
            r1, c1, r2, c2, spills = sh.arrays[r, c]
            if (r, c) != (r1, c1):
                src, why = self.python(book, sheet, r1, c1)
                return (f"x.part({r1}, {c1}, r, c)", "") if src else (None, why)
            src, why = self._translate(book, sh.formulas[r, c], r, c, True)
            return (f"x.array({(r1, c1, r2, c2)}, {src}{', grows=True' if spills else ''})", "") if src else (None, why)
        # Copies of one formula all translate to the same text, so one of them is enough.
        group = sh.groups.get((r, c))
        if group is None or "[" in sh.formulas[r, c]:  # a table row depends on where the formula stands
            return self._translate(book, sh.formulas[r, c], r, c)
        key = id(book), sheet, group
        if key not in self._sources:
            self._sources[key] = self._translate(book, sh.formulas[r, c], r, c)
        return self._sources[key]

    def _translate(self, book, text, r, c, array=False):
        tree, why = self._cached(text, book)
        if tree is None:
            return None, why
        if book.from_1904 and re.search(r"DATE|YEAR|MONTH|DAY|TEXT|VALUE", text, re.I):
            return None, "dates counted from 1904"
        if _MONTH_NAMES.search(text) and not self._english(book):
            return None, "month names in another language"
        if "[" in text and any(self.linked(book, ref)[1] is None for ref in needs_open(tree)):
            return None, "a condition over a file that is not here"
        try:
            return to_python(tree, r, c, lambda b: self.linked(book, b)[0], array), ""
        except Unsupported as e:
            return None, str(e)
        except (RecursionError, ValueError, IndexError):
            return None, "not a formula Excel would write"

    def _english(self, book):
        """TEXT(A1, "mmmm") gives January or enero, depending on the computer. The saved results tell which."""
        if id(book) not in self._languages:
            shown = [sh.values[k] for sh in book.sheets.values() for k, f in sh.formulas.items()
                     if _MONTH_NAMES.search(f) and f.upper().startswith("=TEXT(")]
            self._languages[id(book)] = all(_ENGLISH.search(v) or v in ERRORS for v in shown if v and isinstance(v, str))
        return self._languages[id(book)]

    def linked(self, book, ref):
        """(name used in calculations, workbook in this folder or None) for a link such as [1] or [Costs.xlsx].

        A file of the same month goes by its report name. An earlier month's file is not the same as this month's, so it gets
        a name of its own, and so does a file that is not here.
        """
        if (book.name, ref) not in self._targets:
            file = book.links.get(ref, ref)
            series, period = split_name(Path(file).stem)
            target = self.series.get(series, {}).get(period)
            if target is None:
                found = f"{file} (not in this folder)"
            elif self.at(series, book.period) is target:
                found = series
            else:
                n = _months_between(period, book.period)
                found = f"{series}, {n} month{'s' if n > 1 else ''} earlier" if n else f"{series} {period}"
            self._targets[book.name, ref] = found, target
        return self._targets[book.name, ref]

    def words(self, book, sheet, r, c):
        """The formula in plain labels."""
        tree = self.tree(book.sheets[sheet].formulas[r, c], book)
        if tree is None:
            return book.sheets[sheet].formulas[r, c]

        def label(t):
            if t[0] == "row":
                return next((n for n in [book.sheets[t[1][2]].header(t[1][3][0], t[1][3][1])] if n), "this row")
            sh = book.sheets.get(t[2] or sheet) if t[1] is None else None
            prefix = f"{t[2]}: " if t[2] else ""
            if sh is None:
                return f"{prefix}{a1(*t[3][:2])}"
            if t[0] == "ref":
                return prefix + sh.label(*t[3][:2])
            (r1, c1, *_), (r2, c2, *_) = t[3], t[4]
            if r2 is None or sh.is_list:
                return prefix + (sh.header(sh.rows + 1 if r2 is None else r1, c1) or "column")
            return f"{prefix}{sh.label(r1, c1)} … {sh.label(r2, c2)}"
        return in_words(tree, label)

    def saved_sheets(self, period):
        """Every cell of one period, as {(series, sheet): {(row, col): value}}, and of the other files its formulas read."""
        books = [b for s in self.series if (b := self.at(s, period))]
        out = {(b.series, name): sh.values for b in books for name, sh in b.sheets.items()}
        for b in books:
            written = {ref for sh in b.sheets.values() for f in sh.formulas.values() if "[" in f for ref in _BOOK.findall(f)}
            for ref in sorted(set(b.links) | written):
                name, target = self.linked(b, ref)
                if name in self.series:
                    continue
                for sheet, values in (self._results(target) if target else b.copies.get(ref, {})).items():
                    old = out.setdefault((name, sheet), values)
                    if old is not values and old != values:  # two files remember the same linked file differently
                        both = {k: (old.get(k, values.get(k)), values.get(k, old.get(k))) for k in {**old, **values}}
                        out[name, sheet] = Cells({k: v if v == w else None for k, (v, w) in both.items()})
        return out

    def _results(self, book):
        """The values of a workbook of another period. Results Excel has not saved yet are worked out."""
        if book.name in self._open or all(v is not None for sh in book.sheets.values() for v in sh.values.values()):
            return {name: sh.values for name, sh in book.sheets.items()}
        self._open.add(book.name)
        try:
            run = self.run(book.period)
            return {name: Cells({k: run.value(book.series, name, *k) if v is None else v for k, v in sh.values.items()})
                    for name, sh in book.sheets.items()}
        finally:
            self._open.discard(book.name)

    def run(self, period, original=None):
        """One period, ready to calculate, every file with its own formulas.

        `run.unknown` lists the (series, sheet, row, column) of formulas that could not be translated. They keep the result
        saved by Excel: from this folder, or from `original` for formulas that are the same there.
        """
        run = Run(self.saved_sheets(period), [])
        run.unknown = []
        for series in self.series:
            b = self.at(series, period)
            if b is None:
                continue
            old = original.book(b.name) if original else None
            for name, sh in b.sheets.items():
                kept = {}
                for (r, c), text in sh.formulas.items():
                    src, _ = self.python(b, name, r, c)
                    if src is not None and src not in self._compiled:
                        try:
                            self._compiled[src] = compile_formula(src)
                        except (Unsafe, SyntaxError):
                            self._compiled[src] = None  # never run, and the other formulas are still worked out
                    if src is not None and self._compiled[src]:
                        run.logic[series, name, r, c] = self._compiled[src]
                        continue
                    run.unknown.append((series, name, r, c))
                    if old and name in old.sheets and old.sheets[name].formulas.get((r, c)) == text:
                        kept[r, c] = old.sheets[name].values.get((r, c))
                if kept:
                    run.sheets[series, name] = {**run.sheets[series, name], **kept}
        return run


def same(a, b, rel=1e-9):
    """Do a calculated value and Excel's saved value agree?"""
    a, b = clean(a), clean(b)
    if isinstance(a, str) or isinstance(b, str):
        # Spaces at the ends of saved text are not kept reliably in the file.
        return str(a if a != 0 or isinstance(a, str) else "").strip() == str(b if b != 0 or isinstance(b, str) else "").strip()
    return abs(a - b) <= max(1e-6, rel * max(abs(a), abs(b)))
