"""Turn a folder of everyday Excel files into a small relational database. Code only, no AI.

    from sheets2data.structure import build
    result = build("my-files")
    result.write("results/data")
    result.summary()          # plain JSON for a page

`structure_find` finds the tables on each sheet, `structure_link` gives columns types, keys and links, this file joins the
months together, and `structure_sql` makes the database, checks it against Excel and writes everything out.
"""
from __future__ import annotations

import json
import re
import statistics
from collections import Counter, defaultdict
from pathlib import Path

from rapidfuzz import fuzz

from . import structure_link as links
from .books import files_in, split_name, unreadable
from .formula import Unsupported, a1, in_words
from .periods import find_year, fold, parse_period
from .safe import Unsafe
from .structure_find import MONTH, cells_in, column_key, find, is_total, kind, pattern, read
from .structure_link import Calc, Data, Field, Row, Source, snake, unique

_VERSION = re.compile(r"\(?\b(final|draft|copy|copia|updated?|latest|new|rev\.? ?\d*|v(ersion)?\.? ?\d+(\.\d+)?)\b\)?|\(\d+\)", re.I)
_PLAIN_SHEET = re.compile(r"(sheet|hoja|tabelle|feuil|blad|table|data|entries|log|list|export|lines|records|main|report|summary)? ?\d*", re.I)
LEFT = {
    "total": "a total. Not stored, used as a check",
    "calculated": "calculated by a formula. The formula is kept, not the figure",
    "version": "from another version of the same file, so that nothing is counted twice",
    "outside": "not part of any table",
    "unclear": "on a part of the sheet that could not be understood",
    "misfit": "does not fit the type of its column",
    "typed total": "typed on a total line",
    "error": "an Excel error, such as #REF!",
    "words": "a title, heading or note",
}


class ModelError(ValueError):
    """The names or decisions in model.json do not fit these files. The message says which."""


def _series(stem, year=None):
    """'Till Takings NOV (final) v2' -> ('till takings', '2025-11'): the report and the period of a file."""
    text = re.sub(r"[_]+", " ", stem)
    clean = re.sub(r"\s+", " ", _VERSION.sub(" ", text)).strip(" -_") or text

    def rest(m):
        left = re.sub(r"\b(wc|w/c|week|wk|commencing|ending|as at|to)\b", " ", clean[:m.start()] + " " + clean[m.end():], flags=re.I)
        return re.sub(r"[-_., ]+", " ", left).strip().lower() or "report"

    if m := re.search(r"\b(?:w|wk|week)[ -]?(\d{1,2})\b(?:[ -]+(20\d\d))?", clean, re.I):
        return rest(m), f"{m[2] or year or 'year unknown'}-W{int(m[1]):02d}"
    if m := re.search(rf"\b(\d{{1,2}})[ -.]?({MONTH})[a-z]*\b[ -.]*(20\d\d|\d\d)?\b", clean, re.I):
        y = m[3] and (int(m[3]) if len(m[3]) == 4 else 2000 + int(m[3])) or year
        p = parse_period(f"{m[2]} {y or 2000}")
        if p and int(m[1]) <= 31:
            weekly = re.search(r"\b(wc|w/c|week|wk)\b", clean, re.I)
            p = str(p) if y else f"year unknown-{p.n:02d}"
            return rest(m), p if int(m[1]) >= 28 and not weekly else f"{p}-{int(m[1]):02d}"
    if m := re.search(r"\bq([1-4])\b(?![ -]?\d)", clean, re.I):
        around = re.search(r"\b(20\d\d)\b", clean)
        rest_, y = rest(m), around[1] if around else year
        return re.sub(r"\b20\d\d\b", "", rest_).strip() or "report", f"{y or 'year unknown'}-Q{m[1]}"
    name, period = split_name(clean)
    if period.startswith("--"):
        return name, f"{year or 'year unknown'}-{period[2:]}"
    if not period and (m := re.search(r"\b(?:fy ?(\d\d(?:\d\d)?)|(20\d\d))\b", clean, re.I)):
        y = m[2] or m[1]
        return rest(m), y if len(y) == 4 else "20" + y
    return name, period


_FINE = re.compile(r"\d{4}-(\d\d(-\d\d)?|W\d\d)")  # a file for one month, week or day


def _sheet_months(name):
    """'Q1 Apr-Jun' -> ('', 1, [4, 6], None): what is left of a sheet's name, its quarter, its months and its year."""
    text = re.sub(r"[_]+", " ", fold(name))
    if (p := parse_period(text)) and getattr(p, "year", None) and p.kind in "MQ":  # 2025-07
        return "", p.n if p.kind == "Q" else None, [p.n] if p.kind == "M" else [], p.year
    year = re.search(r"\b(20\d\d)\b", text) or re.search(rf"\b{MONTH}\b\.?[ '-]?(\d\d)$", text)
    text = text.replace(year[1], " ", 1) if year else text
    quarter = re.search(r"\b(?:q([1-4])|quarter ([1-4])|([1-4])(?:st|nd|rd|th) quarter)\b", text)
    text = text.replace(quarter[0], " ", 1) if quarter else text
    months = [parse_period(m).n for m in re.findall(rf"\b{MONTH}\b", text)]
    rest = re.sub(r"[-–&/.,'() ]+", " ", re.sub(rf"\b{MONTH}\b|\bto\b", " ", text)).strip()
    if len(months) > 2 or re.search(r"\d", rest) or not months and not quarter:
        return None
    return rest, int(next(x for x in quarter.groups() if x)) if quarter else None, months, year and int(year[1] if len(year[1]) == 4 else "20" + year[1])


def _sheet_periods(book):
    """{sheet: period} for a file with a sheet for each month or quarter. The sheet says more than the file, whose name has only the year."""
    if _FINE.fullmatch(book.period):
        return {}
    marks = {g.sheet: m for g in book.grids if g.values and (m := _sheet_months(g.sheet))}
    years = sorted({m[3] for m in marks.values() if m[3]})
    if any(b - a > 1 for a, b in zip(years, years[1:])) and not all(re.search(r"20\d\d", n) for n, m in marks.items() if m[3]):
        return {}  # "Sep 24", "Sep 17", "Sep 10" are days, not years
    alike = Counter(m[0] for m in marks.values())
    marks = {n: m for n, m in marks.items() if not m[0] or alike[m[0]] >= 2}
    span = re.search(r"\b20(\d\d) ?[-/_ ] ?(?:20)?(\d\d)\b", book.path.stem)
    span = 2000 + int(span[1]) if span and int(span[2]) == int(span[1]) + 1 else None
    start = next((m[2][0] for g in book.grids if (m := marks.get(g.sheet)) and m[2]), 1)
    out = {}
    for g in book.grids:
        if g.sheet not in marks:
            continue
        _, quarter, months, year = marks[g.sheet]
        if not year:  # the title, then the dates on the sheet, then the name of the file
            titles = [str(v) for r in g.order[:3] for v in g.rows[r].values() if kind(v) == "t" and not re.search(r"20\d\d ?[-/] ?\d\d\b", str(v))]
            year = next((y for t in titles if (y := find_year(t)) and (not months or re.search(rf"\b{MONTH}\b", fold(t)))), None)
        if not year and months:
            inside = {(months[0] + i - 1) % 12 + 1 for i in range((months[-1] - months[0]) % 12 + 1)}
            years = Counter(v.year for v in g.values.values() if hasattr(v, "month") and v.month in inside)
            year = years.most_common(1)[0][0] if years else None
        if not year and span and months:
            year = span + (months[0] < start)
        year = year or span or (int(book.period[:4]) if book.period[:4].isdigit() else book.year) or "year unknown"
        if len(months) == 2:
            last = year + (months[1] < months[0]) if isinstance(year, int) else year
            out[g.sheet] = f"{year}-{months[0]:02d} to {last}-{months[1]:02d}"
        else:
            out[g.sheet] = f"{year}-{months[0]:02d}" if months else f"{year}-Q{quarter}"
    return out


def _year_of(book):
    """The year a file is about: from its titles, or from the dates in it when they agree."""
    titles = [str(v) for g in book.grids for r in g.order[:3] for v in g.rows[r].values() if kind(v) == "t"]
    if y := next((y for y in map(find_year, titles) if y), None):
        return y
    years = Counter(v.year for g in book.grids for v in g.values.values() if hasattr(v, "year") and v.year > 1990)
    if years and years.most_common(1)[0][1] >= 0.6 * sum(years.values()):
        return years.most_common(1)[0][0]
    return book.modified.year if book.modified and not years and hasattr(book.modified, "year") and book.modified.year < 2000 else None


class _Found:
    """One table on one sheet, with what is needed to join it to others."""

    def __init__(self, book, grid, table):
        self.book, self.grid, self.table = book, grid, table
        self.series, self.period = book.series, book.sheet_periods.get(grid.sheet) or book.period
        sheet = re.sub(rf"\b{MONTH}\b|\b20\d\d\b|\bq[1-4]\b|[-_.]+", " ", fold(grid.sheet))
        self.sheet = "" if grid.sheet == book.path.stem else re.sub(r"\s+", " ", sheet).strip()  # a .csv file has no sheets
        self.keys, seen = {}, set()
        grouped = any(c.group and not c.dims for c in table.columns)
        for c in table.columns:
            if c.dims:
                continue
            title = f"{c.group}: {c.head}" if grouped and c.group and c.group != c.head else c.head
            k = column_key(title) or f"unnamed {c.c - table.left}"
            while k in seen:
                k += " again"
            seen.add(k)
            self.keys[c.c] = (k, re.sub(r"\s+", " ", re.sub(rf"\b{MONTH}\b", "month", title, flags=re.I))
                              if title and "month" in k.split() and _FINE.fullmatch(book.period) and not parse_period(title) and "month" not in fold(title) else title)
        self.sig = {k for k, _ in self.keys.values()} | {"dim " + d for c in table.columns for d in c.dims} | {
            "figure " + column_key(c.measure) for c in table.columns if c.dims and c.measure}
        figures = [(r, c.c) for r in table.rows for c in table.columns if c.c not in table.labels and (r, c.c) in grid.values
                   and (kind(grid.values[r, c.c]) != "t" or (r, c.c) in grid.formulas)]
        self.typed = sum(grid.typed(r, c) for r, c in figures)
        self.report = bool(figures) and not self.typed and len(table.labels) <= 1

    def like(self, other):
        return len(self.sig & other.sig) / len(self.sig | other.sig)


def _groups(found):
    """Tables that are the same thing in another month, on another sheet or in a sister file."""
    groups = []
    for f in sorted(found, key=lambda x: (x.series, x.period)):
        best = max(((f.like(g[0]) + (0.2 if g[0].sheet == f.sheet else 0), -i) for i, g in enumerate(groups)
                    if g[0].series == f.series and g[0].report == f.report and all(x.grid is not f.grid for x in g)
                    and (g[0].sheet == f.sheet or len(g[0].sig) >= 3 and f.like(g[0]) >= 0.8)
                    and (all(x.book is not f.book for x in g) or len(f.sig) >= 3 and f.like(g[0]) >= 0.8)), default=(0, 0))
        if best[0] >= 0.6:
            groups[-best[1]].append(f)
        else:
            groups.append([f])
    out = []
    for g in groups:  # files with sister names: a name inside the other, or only a code or place that differs
        words = set(g[0].series.split())
        for h in out:
            other = set(h[0].series.split())
            same = len(words & other)
            kin = same and (words <= other or other <= words) and not ({x.period for x in g} & {x.period for x in h}) \
                or same >= 2 and words != other and same >= 0.5 * max(len(words), len(other)) \
                and all(re.search(r"\d", w) or len(w) > 3 for w in words ^ other)
            if kin and g[0].series != h[0].series and g[0].sheet == h[0].sheet and g[0].report == h[0].report \
                    and len(g[0].sig) >= 3 and g[0].like(h[0]) >= 0.8:
                h.extend(g)
                break
        else:
            out.append(list(g))
    return out


def _worked_out_from(these, those):
    """Do formulas on these sheets read those sheets? Then equal figures are a calculation, not a copy."""
    names = {(g.file, g.sheet) for g in those}
    for g in these:
        for text in g.formulas.values():
            if "!" in text and any(file == g.file and (f"{sheet}!" in text or f"{sheet.replace(chr(39), chr(39) * 2)}'!" in text) for file, sheet in names):
                return True
    return False


class _Builder:
    def __init__(self, folder, model):
        self.path, self.model = Path(folder), model or {}
        self.books, self.skipped, self.drift, self.problems = [], [], [], []
        self.misfits, self.merged, self.filled, self.unsure = [], [], [], []
        self.joins, self.used_joins = [], set()  # columns that may be the same under another name
        self.taken = {"assumptions"}
        self.stated, self.tables, self.links, self.proposals = {}, [], [], []
        self.doubts, self.pairs, self.left = {}, [], {}

    # ------------------------------------------------------------ files

    def load(self):
        inside = self.path.is_dir()
        for f in files_in(self.path, ".xlsb", ".numbers", ".ods") if inside else ():
            self.skipped.append((f.name, "this format is not supported yet. Open it in Excel and save it as .xlsx"))
        for f in files_in(self.path, ".xlsx", ".xlsm", ".csv", ".xls") if inside else [self.path]:
            if inside and self.path.resolve() not in f.resolve().parents:
                self.skipped.append((f.name, "this is a shortcut to a file outside the folder. Put a copy in the folder instead"))
                continue
            if not f.relative_to(self.path).as_posix().isprintable():
                self.skipped.append((repr(f.name), "its name has hidden characters in it. Rename the file"))
                continue
            try:
                b = read(f)
            except ImportError:
                self.skipped.append((f.name, "this is an old Excel file. Open it in Excel and save it as .xlsx"))
                continue
            except Exception as e:
                self.skipped.append((f.name, unreadable(f) or isinstance(e, Unsafe) and str(e) or "this file could not be opened. It may be damaged. "
                                     "Open it in Excel, save a copy and use that"))
                continue
            b.file = f.relative_to(self.path).as_posix() if self.path.is_dir() else f.name
            for g in b.grids:
                g.file = b.file
            b.year = _year_of(b)
            self.problems += [f"{b.file}: {p}" for p in b.problems]
            self.books.append(b)
        years = {b.year for b in self.books if b.year} | {int(p[:4]) for b in self.books if (p := _series(b.path.stem, None)[1])[:4].isdigit()}
        for b in self.books:
            b.series, b.period = _series(b.path.stem, b.year)
            if b.period.startswith("year unknown") and len(years) == 1:  # say so, because it is an assumption
                b.year = next(iter(years))
                b.series, b.period = _series(b.path.stem, b.year)
                self.drift.append({"kind": "assumed year", "file": b.file, "text": f"{b.file} does not say its year. {b.year} was assumed, "
                                   "as in the other files"})
        for file, period in (self.model.get("periods") or {}).items():
            b = next((b for b in self.books if b.file == file), None)
            if b is None:
                self._unused(f'periods, "{file}": there is no such file')
                continue
            b.period = period
            self.drift = [d for d in self.drift if d["file"] != file]
        self.known = {Path(b.file).name.lower() for b in self.books}

    def sheets(self):
        """Find the tables on every sheet. Another version of the same file is set aside, not added up."""
        by_id = defaultdict(list)
        for b in self.books:
            b.found, b.sheet_periods = [], _sheet_periods(b)
            for g in b.grids:
                year = int(b.period[:4]) if b.period[:4].isdigit() else b.year
                tables, pairs, doubts = find(g, year)
                self.doubts[b.file, g.sheet] = doubts
                b.found += [_Found(b, g, t) for t in tables]
                self.pairs += [(b, p) for p in pairs if not any(d[0] <= p.r <= d[2] for d in doubts)]
            by_id[b.series, b.period].append(b)
        self.versions = {}
        for same in by_id.values():
            def rank(b):
                m = re.search(r"\bv(?:ersion)?[ _.]?(\d+)", b.path.stem, re.I)
                return (int(m[1]) if m else 0, "final" in b.path.stem.lower(), str(b.modified or ""), b.file)
            same.sort(key=rank)
            keep = same[-1]
            for b in same[:-1]:
                alike = [f for f in b.found if any(f.sheet == k.sheet and f.like(k) >= 0.6 for k in keep.found)]
                if alike and len(alike) >= 0.5 * len(b.found):
                    self.versions[b.file] = keep.file
                    self.drift.append({"kind": "version", "file": b.file, "text": f"{b.file} and {keep.file} are the same report for the "
                                       f"same period. Only {keep.file} was used. Remove one of them if that is wrong"})
                else:
                    b.series = f"{b.series} {Path(b.file).parent.name}".strip() if "/" in b.file else f"{b.series} {b.path.stem}".lower()
                    for f in b.found:
                        f.series = b.series
        self.pairs = [(b, p) for b, p in self.pairs if b.file not in self.versions]

    # ------------------------------------------------------------ join

    def join(self):
        found = [f for b in self.books if b.file not in self.versions for f in b.found]
        self._names = defaultdict(set)  # header -> the words under it, used to name columns that have no header
        for f in found:
            for c, (k, title) in f.keys.items():
                vals = {fold(v) for r in f.table.rows if isinstance(v := f.grid.values.get((r, c)), str)}
                if title and vals:
                    self._names[title].update(vals)
        groups = _groups(found)
        self.reports = []
        groups.sort(key=lambda g: g[0].report)  # data tables choose their names first
        names = self._table_names(groups)
        for g, name in zip(groups, names):
            if g[0].report:
                self.reports.append((name, g))
            else:
                self.tables += self._table(name, g)
        self._assumptions()
        for what in ("join_columns", "keep_apart"):
            for x in self.model.get(what, []):
                if (what, x["table"], fold(x["keep"]), fold(x["also"])) not in self.used_joins:
                    self._unused(f'{what}: {x["table"]} has no columns "{x["keep"]}" and "{x["also"]}" in different files')

    def _table_names(self, groups):
        def words(text):
            return [w for w in snake(text, "").split("_") if w]

        firsts, out = [], []
        for g in groups:
            f = max(g, key=lambda x: len(x.series))
            common = [w for w in words(f.series) if all(w in words(x.series) for x in g)] or words(f.series)
            if len({x.series for x in g}) > 1 and any(set(words(x.series)) < set(words(f.series)) for x in g):
                common = words(f.series)
            sheets = {x.sheet for x in g}
            plain_name = _PLAIN_SHEET.fullmatch(f.sheet) and not self._crowded(f) and not (f.report and re.search("[a-z]{4}", f.sheet))
            sheet = [] if len(sheets) > 1 or plain_name else words(f.grid.sheet if f.report and not f.sheet else f.sheet)
            known = {links.singular(w) for w in common}
            extra = sheet if sheet[:1] == ["by"] else [w for w in sheet if links.singular(w) not in known]
            firsts.append((common, extra, sheet, g))
        def join(ws):
            while len(ws) > 1 and ws[0][0].isdigit():  # a file number in front says nothing about the table
                ws = ws[1:]
            return snake(" ".join(ws), "table")
        plain = Counter(join(c + e) for c, e, _, g in firsts if not g[0].report)
        every = Counter(join(c + e) for c, e, _, _ in firsts)
        for common, extra, sheet, g in firsts:
            name = join(common + extra)
            if (every if g[0].report else plain)[name] > 1:
                here = [x for x in g[0].book.found if x.grid is g[0].grid]
                first = next((t for _, t in g[0].keys.values() if t), "") if len(here) > 1 else ""
                if first and len(here) > 1:
                    name = join(common + extra + ["by", *words(first)])
                elif sheet and not extra and join(sheet) not in plain and join(sheet) not in self.taken:
                    same = [x for x in firsts if x is not None and join(x[0] + x[1]) == name]
                    if same[0][3] is not g:
                        name = join(sheet)
            out.append(unique(name, self.taken))
        return out

    def _crowded(self, f):
        """Is there another table in this file that would get the same name?"""
        return sum(1 for x in f.book.found if not x.report and _PLAIN_SHEET.fullmatch(x.sheet)) > 1

    def _named_by_values(self, values, fallback):
        want = {fold(v) for v in values}
        hits = [t for t, have in self._names.items() if len(want) >= 2 and want <= have and column_key(t) not in links.GENERIC]
        return min(hits, key=lambda t: (len(self._names[t]), t)) if hits else fallback

    def _table(self, name, g):
        """One data table from the same table in several files, and a second one when figures were spread over columns."""
        files = {f.book.file for f in g}
        sources = [Source(f.grid, f.table) for f in g]
        fields = {}
        parts = []
        if any(f.period for f in g):
            parts.append(Field("period", "Period", "partition", "period", description="The period the file is for, from its name."
                               if not any(f.grid.sheet in f.book.sheet_periods for f in g) else "The period the sheet is for, from its name."))
            for f, s in zip(g, sources):
                s.partition["period"] = f.period or None
        if len({f.series for f in g}) > 1 and len({(f.period, f.sheet) for f in g}) < len(g):
            tokens = [set(f.series.split()) for f in g]
            shared = set.intersection(*tokens)
            own = [" ".join(w for w in f.series.split() if w not in shared) for f in g]
            title, vals = "Workbook", own
            for t, have in self._names.items():
                pick = [next((w for w in o.split() if w in have), None) for o in own]
                if all(pick) and len(set(pick)) == len(set(own)) and column_key(t) not in links.GENERIC:
                    title, vals = t, [next(v for v in _spelled(self, t) if fold(v) == w) for w in pick]
                    break
            parts.append(Field("workbook", title, "partition", snake(title), description="Taken from the file name."))
            for s, v in zip(sources, vals):
                s.partition["workbook"] = v
        if len({f.sheet for f in g}) > 1:
            names = sorted({f.grid.sheet for f in g})
            title = self._named_by_values(names, "Sheet")
            parts.append(Field("sheet", title, "partition", snake(title), description="Taken from the sheet name."))
            for f, s in zip(g, sources):
                s.partition["sheet"] = f.grid.sheet
        if any(f.table.sections for f in g):
            title = self._named_by_values({v for f in g for v in f.table.sections.values()}, "Section")
            parts.append(Field("section", title, "section", snake(title), description="The heading above the rows."))

        # Match columns by name. A small difference is accepted and reported, anything else becomes its own column.
        maps, first_seen = [], {}
        for i, f in enumerate(g):
            here, map_ = {k for k, _ in f.keys.values()}, {}
            for c, (k, title) in f.keys.items():
                role = "label" if c in f.table.labels else "value"
                if k not in fields and i:
                    near = [(fuzz.ratio(k, o), o) for o in fields if o not in here and len(k) >= 5
                            and re.sub(r"\D", "", o) == re.sub(r"\D", "", k)]
                    score, o = max(near, default=(0, ""))
                    sure = score >= 88 and sorted(near)[-2:-1] != [(score, o)]
                    why = "the names are nearly the same"
                    if not sure:
                        sure, o, why = self._renamed(name, g, i, c, k, fields, map_)
                    if sure:
                        self.drift.append({"kind": "renamed column", "file": f.book.file, "text":
                                           f'{f.book.file}, sheet {f.grid.sheet}: "{title}" was matched to the column "{fields[o].title}", because {why}'})
                        k = o
                    elif len(files) > 1:
                        self.drift.append({"kind": "new column", "file": f.book.file, "text":
                                           f'{f.book.file}, sheet {f.grid.sheet}: the column "{title or a1(1, c)[:-1]}" is new. '
                                           "Files without it have it empty"})
                if k not in fields:
                    fields[k] = Field(k, title, role)
                fields[k].at[i] = c
                if role == "value":
                    fields[k].role = "value" if fields[k].role != "label" or not i else "label"
                map_[c] = k
            maps.append(map_)
            order = [map_[c] for c in sorted(map_)]
            shared = [k for k in order if k in first_seen]
            if i and [k for k in first_seen if k in shared] != shared:
                self.drift.append({"kind": "column order", "file": f.book.file, "text":
                                   f"{f.book.file}, sheet {f.grid.sheet}: the columns are in another order. They were matched by name"})
            if i and len(files) > 1:
                for k in fields:
                    if k in first_seen and i not in fields[k].at and k not in here and g[i - 1].book is not f.book and i - 1 in fields[k].at:
                        self.drift.append({"kind": "missing column", "file": f.book.file, "text":
                                           f'{f.book.file}, sheet {f.grid.sheet}: the column "{fields[k].title}" is not there. It is left empty'})
            first_seen.update({k: 1 for k in order})

        # Name the columns.
        used = {"source_file", "source_sheet", "source_row", "source_cell"}
        for p in parts:
            p.name = unique(p.name, used)
        first_label = next((f for f in fields.values() if f.role == "label"), None)
        wide = any(t.table.pivots for t in g)
        for f in fields.values():
            vals = [s.grid.values.get((r, f.at[i])) for i, s in enumerate(sources) if i in f.at for r in s.table.rows[:40]]
            texts = [v for v in vals if isinstance(v, str)]
            if f is first_label and (not f.title or links.currency_of(f.title) and len(f.title) <= 4):
                f.name = "line" if wide or f.title else "item"
            elif not f.title:
                f.name = "note" if len(texts) >= 0.5 * max(1, sum(v is not None for v in vals)) else f"column_{a1(1, next(iter(f.at.values())))[:-1].lower()}"
            else:
                f.name = "amount" if links.currency_of(f.title) and not re.search(r"[^\W\d_]", re.sub(r"\b(eur|gbp|usd|us)\b", "", fold(f.title))) else snake(f.title)
            f.name = unique(f.name, used)

        # Split typed columns from calculated ones.
        calcs, values = [], []
        for f in fields.values():
            if f.role == "label":
                continue
            typed = formulas = 0
            for i, c in f.at.items():
                s = sources[i]
                for r in s.table.rows:
                    if (r, c) in s.grid.values:
                        ok = s.grid.typed(r, c) or self._from_missing_file(s.grid, r, c)
                        typed, formulas = typed + ok, formulas + (not ok)
            if formulas and formulas >= typed:
                calcs.append(Calc(f.key, f.title or f.name, dict(f.at), f.name))
                if typed:
                    f.entered = True
                    calc_name = f.name
                    f.name = unique(f.name + "_entered", used)
                    f.description = f"Only the {calc_name} figures that were typed over the formula."
                    values.append(f)
            elif typed or formulas:
                if formulas:
                    f.description = f"{formulas} of {typed + formulas} figures came from a formula."
                values.append(f)
        labels = [f for f in fields.values() if f.role == "label"]
        rows, down = [], self._fill_down(name, labels + values, sources)
        for i, s in enumerate(sources):
            heading, marks = None, dict(s.table.sections)
            below = sorted(marks)
            for r in s.table.rows:
                while below and below[0] < r:
                    heading = marks[below.pop(0)]
                row = Row(i, r, {k: v for k, v in s.partition.items()})
                if s.table.sections:
                    row.values["section"] = heading
                for f in labels + values:
                    c = f.at.get(i)
                    v = s.grid.values.get((down.get((i, r, c), r), c)) if c else None
                    if v is None or kind(v) == "e" or f.entered and not s.grid.typed(r, c):
                        continue
                    row.values[f.key] = v
                rows.append(row)
        titles = {f.table.title for f in g}
        data = Data(name, titles.pop() if len(titles) == 1 else "", parts + labels + values, rows, sources, name, calcs=calcs)
        data.files = _files({(f.period, f.book.file) for f in g})
        data.found = g
        for (i, r, c), top in down.items():
            f, s = next(f for f in labels + values if f.at.get(i) == c), sources[i].grid
            self.filled.append({"table": data, "field": f, "file": s.file, "sheet": s.sheet, "at": (r, c), "from": (top, c), "value": s.values[top, c]})
        self._settle(data)
        if not wide:
            data.primary = links.find_key(data)
            return [data]
        return self._unpivot(data, g, maps, used)

    def _renamed(self, name, g, i, c, k, fields, map_):
        """(sure, key, why): the column of the other months that this one replaces. Without enough evidence it is only proposed."""
        f, title = g[i], g[i].keys[c][1]
        here = {x for x, _ in f.keys.values()}
        told = {what: {(fold(x["keep"]), fold(x["also"])) for x in self.model.get(what, []) if x["table"] == name} for what in ("join_columns", "keep_apart")}
        hits = []
        for o, old in fields.items():
            if o in here or o in map_.values() or not old.title or not title or any({k, o} <= {x for x, _ in h.keys.values()} for h in g):
                continue
            pair = (fold(old.title), fold(title))
            if pair in told["keep_apart"]:
                self.used_joins.add(("keep_apart", name, *pair))
                continue
            if pair in told["join_columns"]:
                self.used_joins.add(("join_columns", name, *pair))
                return True, o, "model.json says so"
            j = max(old.at)
            name_, beside, same, sums = _evidence(g[j], old.at[j], f, c, fields)
            if name_ and (beside or sums) and (same or sums) or name_ and same == "values":
                hits.append((2, o, f"{name_}, and " + _and(filter(None, [
                    "it stands beside the same columns" if beside else "", {"values": "it holds the same values", "size": "its figures are of the same size"}.get(same),
                    "the same calculations use it" if sums else ""]))))
            elif same and (beside == 2 or same == "values" and beside or sums) or name_ and (beside or same):
                hits.append((1, o, _and(filter(None, [name_, "it stands in the same place" if beside else "", {
                    "values": "it holds the same values", "size": "its figures are of the same size"}.get(same), "the same calculations use it" if sums else ""]))))
        best = [h for h in hits if h[0] == max(hits)[0]]
        if len(best) != 1:
            return False, "", ""
        level, o, why = best[0]
        if level == 1:
            self.joins.append({"table": name, "keep": fields[o].title, "also": title, "file": f.book.file, "why": why})
        return level == 2, o, why

    def _fill_down(self, name, fields, sources):
        """{(source, row, column): row above} for values typed only on the first row of a group, such as the date in a log."""
        out = {}
        for f in fields:
            if f.entered:
                continue
            shapes = {i: _groups_down(sources[i].grid, sources[i].table, c) for i, c in f.at.items()}
            shapes = {i: x for i, x in shapes.items() if x}  # the sheets where some cells are empty
            if not shapes or not all(x["fits"] for x in shapes.values()):
                continue
            where = " and ".join(sorted({f"{sources[i].grid.file}, sheet {sources[i].grid.sheet}" for i in shapes})[:3])
            if any(x["why"] for x in shapes.values()):
                for i, x in shapes.items():
                    out.update({(i, r, f.at[i]): top for r, top in x["fill"].items()})
                n = sum(len(x["fill"]) for x in shapes.values())
                self.drift.append({"kind": "filled down", "file": sources[min(shapes)].grid.file, "text":
                                   f'{where}: "{f.title or f.key}" is typed only on the first row of each group ({next(x["why"] for x in shapes.values() if x["why"])}). '
                                   f"Empty cells that took the value above them: {n}. They are listed in about_filled"})
            elif any(x["share"] >= 0.3 for x in shapes.values()):
                self.unsure.append(f'{where}: "{f.title or f.key}" in {name} is empty on {sum(len(x["fill"]) for x in shapes.values())} rows. It may be typed only on the '
                                   "first row of each group, but that is not certain, so the cells were left empty")
        return out

    def _from_missing_file(self, grid, r, c):
        """A formula that reads a workbook which is not in the folder: Excel's figure is all there is."""
        out = grid.outside(r, c)
        return bool(out) and all(n.lower() not in self.known for n in out)

    def _unpivot(self, data, g, maps, used):
        """Figures spread over months or categories become rows."""
        dims, measures = {}, {}
        for i, f in enumerate(g):
            context = links.currency_of(f.table.title) or _currency_near(f)
            for c in f.table.pivots:
                for d in c.dims:
                    dims.setdefault(d, set()).add(c.dims[d])
                k = "figure " + column_key(c.measure)
                measures.setdefault(k, c.measure or next(filter(None, map(self._total_name, g)), "") or _measure(f, context, dims))
        extras = [f for f in data.fields if f.role == "value" and any(v is not None for v in data.values(f.key))]
        data.fields = [f for f in data.fields if f.role != "value" or f in extras]
        data.primary = links.find_key(data) if extras else []
        labels = [f for f in data.fields if f.role != "value" or f.key in data.primary]
        keep = [f for f in labels if not extras or not data.primary or f.key in data.primary or f.role == "partition"]
        names = {f.name for f in keep} | {"source_file", "source_sheet", "source_row", "source_cell"}
        out = []
        for d in dims:
            title = self._named_by_values(dims[d], "Category") if d == "category" else d.replace("_", " ").capitalize()
            out.append(Field(d, title, "dim", unique(snake(title), names), description="Was a column header."))
        figures = [Field(k, t, "value", unique(snake(t), names)) for k, t in measures.items()]
        child = Data(data.id, data.title, [_copy(f) for f in keep] + out + figures, [], data.sources, data.name, files=data.files)
        for f in child.fields[:len(keep)]:
            f.role = "label" if f.role == "value" else f.role  # a staff number that names the row
        child.found = g
        child.map = {}
        counts = Counter()
        for row in data.rows:
            s = data.sources[row.src]
            lines = defaultdict(dict)
            for c in s.table.pivots:
                lines[tuple(sorted(c.dims.items()))]["figure " + column_key(c.measure)] = c.c
            for k in measures:
                cells = [(row.r, at[k]) for at in lines.values() if k in at and (row.r, at[k]) in s.grid.values]
                ok = [s.grid.typed(*x) or self._from_missing_file(s.grid, *x) for x in cells]
                counts[k, "typed"] += sum(ok)
                counts[k, "formula"] += len(ok) - sum(ok)
                if sum(ok) <= 0.5 * len(ok):  # a calculated line: only what was typed over it is a fact
                    for x, fine in zip(cells, ok):
                        if not fine:
                            for at in lines.values():
                                if at.get(k) == x[1]:
                                    at[k] = -x[1]
            for key, at in lines.items():
                got = {k: c for k, c in at.items() if c > 0 and (row.r, c) in s.grid.values and kind(s.grid.values[row.r, c]) != "e"}
                if got:
                    values = {f.key: row.values.get(f.key) for f in keep}
                    values.update(dict(key))
                    values.update({k: s.grid.values[row.r, c] for k, c in got.items()})
                    child.rows.append(Row(row.src, row.r, values, got))
        for k in [k for k in measures if not counts[k, "typed"]]:
            child.fields = [f for f in child.fields if f.key != k]
        self._settle(child, only={f.key for f in out + figures})
        child.primary = links.find_key(child)
        if not child.rows:
            data.primary = data.primary or links.find_key(data)
            return [data] if extras or len([f for f in labels if f.role == "label"]) > 1 else []
        if not extras:
            child.calcs = []
            child.wide = data
            return [child]
        child.kind, child.parent = "details", data
        suffix = figures[0].name if len(figures) == 1 and measures[figures[0].key] and any(c.measure for f in g for c in f.table.pivots) \
            else "by_" + out[0].name
        child.id = child.name = unique(f"{data.id}_{suffix}", self.taken)
        return [data, child]

    def _total_name(self, f):
        """The header of the column that adds the spread columns up often says what they are: Hours = Week 1 + Week 2."""
        spread = {c.c for c in f.table.pivots}
        for c in f.table.columns:
            r = next((r for r in f.table.rows if (r, c.c) in f.grid.formulas), None)
            if c.c in spread or r is None or not c.head or is_total(c.head) or parse_period(c.head) or re.search(
                    rf"\d|\b(year|annual|quarter|month|fy|ytd|sum|all|balance|closing|opening|end|left|remaining|result|net|{MONTH})\b", fold(c.head)):
                continue
            text = f.grid.formulas[r, c.c]
            refs_ = cells_in(text)
            if re.match(r"=\s*SUM\([^()]*\)$", text) and len(refs_) == 1 and refs_[0][1] == refs_[0][3] == r \
                    and (inside := set(range(refs_[0][2], refs_[0][4] + 1))) <= spread and len(inside) >= 0.6 * len(spread):
                return c.head
        return ""

    def copies(self):
        """Columns of figures that were pasted from somewhere else in the folder: the same name and period, the same figure."""
        places = []
        for d in self.tables:
            for key in [f.key for f in d.fields if f.role == "value" and f.type in links.NUMBERS] + [x.key for x in d.calcs]:
                if d.primary and not d.long and d.field(d.primary[-1]).type == "text":
                    places.append((d, key, key in [x.key for x in d.calcs], self._by_name(d.sources, d.field(d.primary[-1]).at, d, key)))
        for name, g in self.reports:
            if len(g[0].table.labels) == 1:
                srcs = [Source(f.grid, f.table, {"period": f.period or None}) for f in g]
                at = {i: f.table.labels[0] for i, f in enumerate(g)}
                for key in {k for f in g for c, (k, _) in f.keys.items() if c not in f.table.labels}:
                    cols = {i: next((c for c, (k, _) in f.keys.items() if k == key), None) for i, f in enumerate(g)}
                    places.append((name, key, True, self._by_name(srcs, at, None, key, cols)))
        grids = {name: [f.grid for f in g] for name, g in self.reports}
        grids.update({d.id: [s.grid for s in d.sources] for d in self.tables})
        out = []
        for d, key, made, mine in places:
            if made or len(mine) < 3 or len({v for v in mine.values() if v}) < 3:
                continue
            for d2, key2, made2, theirs in places:
                shared = mine.keys() & theirs.keys()
                near = {d.id, d2.id if isinstance(d2, Data) else d2}
                if d2 is d or any({a[0], b[0]} == near for a, b in self.stated) or len(shared) < 0.9 * len(mine) or not made2:
                    continue
                equal = sum(abs(mine[k] - theirs[k]) <= max(0.01, 1e-9 * abs(theirs[k])) for k in shared)
                if equal >= 0.7 * len(mine) and not _worked_out_from(grids[d2.id if isinstance(d2, Data) else d2], grids[d.id]):
                    old = [f"{' '.join(str(x) for x in k if x)}: {mine[k]:,.2f} here, {theirs[k]:,.2f} there" for k in sorted(shared, key=str)
                           if abs(mine[k] - theirs[k]) > max(0.01, 1e-9 * abs(theirs[k]))]
                    out.append({"table": d, "column": d.field(key), "of": d2, "of_column": key2, "equal": equal, "all": len(mine), "differ": old})
                    break
        return out

    def _by_name(self, sources, at, d, key, cols=None):
        out = {}
        cols = cols or (d.field(key) or next(x for x in d.calcs if x.key == key)).at
        for i, s in enumerate(sources):
            for r in s.table.rows if cols.get(i) else ():
                name, v = s.grid.values.get((r, at.get(i))), s.grid.values.get((r, cols[i]))
                if isinstance(name, str) and kind(v) == "n":
                    out[s.partition.get("period"), fold(name)] = v
        return out

    def _settle(self, data, only=None):
        for f in data.fields:
            if only and f.key not in only:
                continue
            formats, context = [], ""
            for i, s in enumerate(data.sources):
                context = context or links.currency_of(s.table.title) or _currency_near(data.found[i])
            for row in data.rows[:400]:
                c = row.at.get(f.key) or f.at.get(row.src)
                if c and (row.r, c) in data.sources[row.src].grid.formats:
                    formats.append(data.sources[row.src].grid.formats[row.r, c])
            links.settle(data, f, formats, context, lambda row, fld, v, why, kept=False: self._misfit(data, row, fld, v, why, kept))

    def _misfit(self, data, row, f, v, why, kept):
        g = data.sources[row.src].grid
        c = row.at.get(f.key) or f.at.get(row.src)
        self.misfits.append({"table": data, "field": f, "file": g.file, "sheet": g.sheet, "cell": a1(row.r, c) if c else "",
                             "value": v, "why": why, "kept": kept, "at": (row.r, c)})

    def _assumptions(self):
        """Labels with one typed value beside them, from every file, in one table."""
        rows, sources = [], []
        when = lambda b, p: b.sheet_periods.get(p.grid.sheet) or b.period or None
        dated = any(when(b, p) for b, p in self.pairs)
        for b, p in self.pairs:
            v = p.grid.values[p.r, p.c]
            if not p.grid.typed(p.r, p.c) or kind(v) not in "nd" or not re.search(r"[^\W\d_]", p.label):
                continue
            if not sources or sources[-1].grid is not p.grid:
                sources.append(Source(p.grid, None, {"period": when(b, p)}))
            fmt = p.grid.formats.get((p.r, p.c), "")
            unit = "percentage" if "%" in fmt else links.currency_of(fmt) or None
            col = "value" if kind(v) == "n" else "date_value" if hasattr(v, "year") else "time_value"
            row = {"name": p.label, col: str(v) if col == "time_value" else v, "unit": unit, "note": p.note or None}
            if dated:
                row["period"] = when(b, p)
            at = {col: p.c, "name": p.label_c}
            rows.append(Row(len(sources) - 1, p.r, row, {**at, "note": p.note_c} if p.note else at))
        if not rows:
            return
        fields = [Field("period", "Period", "partition", "period")] if dated else []
        fields += [Field("name", "Name", "label", "name", description="The words beside the figure."),
                   Field("value", "Value", "value", "value", "decimal", has_blanks=True)]
        if any(r.values.get("date_value") for r in rows):
            fields.append(Field("date_value", "Date", "value", "date_value", "date", has_blanks=True))
        if any(r.values.get("time_value") for r in rows):
            fields.append(Field("time_value", "Time", "value", "time_value", has_blanks=True))
        fields += [Field("unit", "Unit", "value", "unit", has_blanks=True)] if any(r.values["unit"] for r in rows) else []
        fields += [Field("note", "Note", "value", "note", has_blanks=True)] if any(r.values["note"] for r in rows) else []
        d = Data("assumptions", "Rates and other single figures", fields, rows, sources, "assumptions", kind="assumptions",
                 description="Single figures with a label beside them, such as a VAT rate. Formulas on the sheets use them.")
        d.files = _files({(b.period, b.file) for b, p in self.pairs if any(s.grid is p.grid for s in sources)})
        self.tables.append(d)

    # ------------------------------------------------------------ formulas between tables

    def place(self):
        """Which table and column a cell of a sheet belongs to."""
        self.boxes = defaultdict(list)
        for d in self.tables:
            for i, s in enumerate(d.sources):
                if s.table is not None and d.kind != "details":
                    self.boxes[s.grid.file, s.grid.sheet.lower()].append((s.table, d, i))
        for name, g in self.reports:
            for f in g:
                self.boxes[f.grid.file, f.grid.sheet.lower()].append((f.table, name, f))
        self.grids = {(g.file, g.sheet.lower()): g for b in self.books for g in b.grids}

    def at(self, file, sheet, c, r=None):
        """(data table or report name, source, column key) for a column, on a row or anywhere on the sheet."""
        for t, d, i in self.boxes.get((file, sheet.lower()), []):
            if t.left <= c <= t.right and (r is None or t.top <= r <= t.last):
                if isinstance(d, Data):
                    f = next((f.key for f in d.fields if f.at.get(i) == c), None) or next((x.key for x in d.calcs if x.at.get(i) == c), None)
                    return d, i, f
                return d, i, i.keys.get(c, ("",))[0]
        return None

    def money(self):
        """What is added to money, or taken from it, is money too, whatever its number format says."""
        for d, i, table, grid in self._every():
            if not isinstance(d, Data):
                continue
            for c in {c for x in d.calcs for k, c in x.at.items() if k == i}:
                r = next((r for r in table.rows if (r, c) in grid.formulas), 0)
                try:
                    tree = grid.tree(r, c) if r else ("none",)
                except Unsupported:
                    continue
                parts, todo = [], [tree]
                while todo:
                    t = todo.pop()
                    if t[0] == "bin" and t[1] in "+-":
                        todo += t[2:]
                    elif t[0] in ("paren", "neg"):
                        todo.append(t[1])
                    elif t[0] == "ref" and t[1] is None and t[2] in (None, grid.sheet) and t[3][0] == r:
                        parts += [f for f in d.fields if f.at.get(i) == t[3][1] and f.type in links.NUMBERS]
                known = [f for f in parts if f.type == "money"]
                parts += [f for f in d.fields if f.entered and f.at.get(i) == c and f.type in links.NUMBERS]
                for f in parts if known else ():
                    if f.type in ("whole number", "decimal"):
                        f.type, f.currency = "money", known[0].currency

    def read_links(self):
        """Links that formulas state: a lookup of this column in that list, or a sum by this column's names."""
        for d, i, table, grid in self._every():
            seen = set()
            for r in table.rows:
                for c in range(table.left, table.right + 1):
                    f = grid.formulas.get((r, c))
                    if not f or "(" not in f or (p := pattern(f, r, c)) in seen:
                        continue
                    seen.add(p)
                    if len(seen) > 200:
                        break
                    try:
                        tree = grid.tree(r, c)
                    except Unsupported:
                        continue
                    for a, b, how in _lookups(tree, r):
                        mine = self.at(grid.file, grid.sheet, a[1], a[0]) if a[0] == r else None
                        there = self.at(grid.file, b[0] or grid.sheet, b[1])
                        if mine and there and isinstance(mine[0], Data) and isinstance(there[0], Data) and mine[2] and there[2] \
                                and mine[0] is not there[0]:
                            why = f"{how} in {grid.file}, sheet {grid.sheet}, {a1(r, c)}"
                            self.stated.setdefault(((mine[0].id, mine[2]), (there[0].id, there[2])), why)

    def _every(self):
        for d in self.tables:
            for i, s in enumerate(d.sources):
                if s.table is not None and d.kind != "details":
                    yield d, i, s.table, s.grid
        for name, g in self.reports:
            for f in g:
                yield name, f, f.table, f.grid

    def words(self, grid, r, c):
        """A formula with the names of columns and rows in place of cell addresses."""
        f = grid.formulas[r, c]
        try:
            tree = grid.tree(r, c)
        except Unsupported:
            return f

        def label(t):
            book, sheet, first = t[1], t[2], t[3]
            if book:
                return f"{sheet} in {grid.links.get(book, 'another file')}, {a1(*first[:2])}"
            g = self.grids.get((grid.file, (sheet or grid.sheet).lower()))
            prefix = f"{sheet}: " if sheet and sheet != grid.sheet else ""
            if g is None:
                return prefix + a1(*first[:2])
            whole = t[0] == "range"
            last = t[4] if whole else first
            hit = next((x for x, _, _ in self.boxes.get((g.file, g.sheet.lower()), []) if x.left <= first[1] <= x.right
                        and (last[0] is None or x.top <= last[0] and first[0] <= x.last)), None)
            if hit is None:
                name = next((g.values[first[0], k] for k in range(first[1] - 1, 0, -1) if isinstance(g.values.get((first[0], k)), str)), None)
                return prefix + (str(name).strip() if name and not whole else a1(*first[:2]))
            if not whole and first[0] <= hit.head_end and first[:2] in g.values:
                return f'{prefix}"{_plain(g.values[first[:2]])}"'
            head = next((x.head for x in hit.columns if x.c == first[1]), "") or a1(1, first[1])[:-1]
            if whole and last[1] != first[1]:
                head += " to " + (next((x.head for x in hit.columns if x.c == last[1]), "") or a1(1, last[1])[:-1])
            if not whole and first[0] == r and g is grid or whole and first[0] == r == last[0]:
                return prefix + head
            if whole and (last[0] is None or last[0] - first[0] >= 0.8 * len(hit.rows)):
                return prefix + head
            line = next((g.values[first[0], k] for k in hit.labels if isinstance(g.values.get((first[0], k)), str)), a1(*first[:2]))
            if whole:
                end = next((g.values[last[0], k] for k in hit.labels if isinstance(g.values.get((last[0], k)), str)), a1(*last[:2]))
                return f"{prefix}{line} to {end}"
            return f"{prefix}{line}" + ("" if first[1] == c else f" [{head}]")
        return in_words(tree, label)

    def definitions(self):
        """Every calculated column and line once, in words."""
        out = []
        for d, i, t, g in self._every():
            if isinstance(d, Data) and i != len(d.sources) - 1 or not isinstance(d, Data) and i is not self._last(d):
                continue
            groups, name, known = {}, d.id if isinstance(d, Data) else d, {}
            for r in sorted({*t.rows, *t.totals}):
                for c in range(t.left, t.right + 1):
                    if (r, c) in g.formulas:
                        groups.setdefault(pattern(g.formulas[r, c], r, c), []).append((r, c))
            for cells in groups.values():
                r, c = cells[0]
                col = t.column(c)
                line = next((_plain(g.values[r, k]) for k in t.labels if (r, k) in g.values), "")
                cols, lines = {x[1] for x in cells}, {x[0] for x in cells}
                what = (col.head if col else "") if len(lines) > 1 else line if len(cols) > 1 or not col else f"{line} [{col.head}]"
                words, total = self.words(g, r, c), all(t.totals.get(x) == "total" for x in lines)
                if same := known.get((words, total, c)):  # the same thing in words, such as a rate from the row's own block
                    same["what"], same["cells"] = (col.head if col else "") or same["what"], same["cells"] + len(cells)
                    continue
                out.append({"table": name, "what": what or line, "formula": g.formulas[r, c], "words": words,
                            "cells": len(cells), "example": f"{g.file} › {g.sheet}!{a1(r, c)}", "how": "words",
                            "total": total, "at": (g, r, c)})
                known[words, total, c] = out[-1]
        for d in self.tables:  # a formula that only earlier files have
            for x in d.calcs if d.kind == "table" else ():
                if any(q["table"] == d.id and q["at"][2] in x.at.values() and not q["total"] for q in out):
                    continue
                for i, c in sorted(x.at.items(), reverse=True):
                    s = d.sources[i]
                    if cells := [r for r in s.table.rows if (r, c) in s.grid.formulas]:
                        r, g = cells[0], s.grid
                        out.append({"table": d.id, "what": x.title or x.name, "formula": g.formulas[r, c], "words": self.words(g, r, c), "cells": len(cells),
                                    "example": f"{g.file} › {g.sheet}!{a1(r, c)}", "how": "words", "total": False, "at": (g, r, c)})
                        break
        return out

    def _last(self, name):
        return next(g for n, g in self.reports if n == name)[-1]

    # ------------------------------------------------------------ decisions from model.json

    def _unused(self, what):
        """A decision that fits nothing in these files, because of a slip or because this month's files are different."""
        self.problems.append(f"model.json was not used here: {what}")

    def approve_names(self):
        """Merge names only when model.json says so. The spelling in the file is kept in about_merged_names."""
        for n, m in enumerate(self.model.get("merge_names", []), 1):
            keep, also, wanted = m["keep"], m["also"], m.get("columns")
            cols = [(d, f) for d in self.tables for f in d.fields if f.type == "text"]
            if wanted:
                for w in wanted:
                    if not any(f"{d.id}.{f.name}" == w for d, f in cols):
                        self._unused(f"merge_names, number {n}: there is no text column {w}")
                cols = [(d, f) for d, f in cols if f"{d.id}.{f.name}" in wanted]
            hits = 0
            for d, f in cols:
                for row in d.rows:
                    v = row.values.get(f.key)
                    if v in also:
                        hits += 1
                        row.values[f.key] = keep
                        s = d.sources[row.src]
                        c = f.at.get(row.src) or row.at.get(f.key)
                        if c and (row.r, c) not in s.grid.values:
                            continue  # filled from above
                        self.merged.append((d, f, s.grid.file, s.grid.sheet, a1(row.r, c) if c else "", v, keep, (row.r, c)))
            if not hits:
                self._unused(f"merge_names, number {n}: none of {', '.join(map(repr, also))} is in the data")

    def repeated_ids(self):
        """A record number, such as an invoice, that is in the files of two months."""
        out = []
        for d in self.tables:
            if d.kind != "table" or len({s.grid.file for s in d.sources}) < 2:
                continue
            for f in d.fields:
                if f.role not in ("label", "value") or f.type not in ("text", "whole number") or f.type == "whole number" and not links.is_id(f.title):
                    continue
                where = defaultdict(set)
                for row in d.rows:
                    if (v := row.values.get(f.key)) is not None and f.at.get(row.src):
                        g = d.sources[row.src].grid
                        where[v].add((g.file, f"{g.file} › {g.sheet}!{a1(row.r, f.at[row.src])}"))
                coded = links.is_id(f.title) or sum(bool(re.search(r"\d", str(v))) for v in where) >= 0.9 * len(where)
                if len(where) < 10 or not coded or len(where) < 0.9 * len(d.rows):
                    continue
                twice = {v: x for v, x in where.items() if len({file for file, _ in x}) > 1}
                if twice and len(twice) <= 0.1 * len(where):
                    out.append(f"{len(twice)} {f.name} in {d.name} {'is' if len(twice) == 1 else 'are'} in more than one file, so {'it' if len(twice) == 1 else 'they'} may be "
                               "counted twice: " + "; ".join(f"{v} ({' and '.join(sorted(c for _, c in x))})" for v, x in list(twice.items())[:5]))
        return out

    def rename(self):
        """Apply names, descriptions and rejected links from model.json."""
        known = {d.id: d for d in self.tables}
        for id_, want in (self.model.get("tables") or {}).items():
            d = known.get(id_)
            if d is None:
                self._unused(f'there is no table "{id_}". The tables are {", ".join(sorted(known))}')
                continue
            if "name" in want:
                d.name = _good_name(want["name"], f"tables, {id_}")
            d.told = want.get("description", "")
            fields = {f.code: f for f in [*d.fields, *d.calcs]}
            for old, w in (want.get("columns") or {}).items():
                f = fields.get(old)
                if f is None:
                    self._unused(f'{id_} has no column "{old}". The columns are {", ".join(fields)}')
                    continue
                if "name" in w:
                    f.name = _good_name(w["name"], f"tables, {id_}, {old}")
                f.told = w.get("description", "")
            names = [f.name for f in d.fields] + [c.name for c in d.calcs] + ["source_file", "source_sheet", "source_row", "source_cell"]
            if twice := [n for n, k in Counter(names).items() if k > 1]:
                raise ModelError(f"tables, {id_}: two columns would be called {twice[0]}")
        views = [name for name, _ in self.reports] + [f"{d.name}_full" for d in self.tables if d.calcs]
        if twice := [n for n, k in Counter([d.name for d in self.tables] + views).items() if k > 1]:
            raise ModelError(f"tables: two tables or views would be called {twice[0]}")
        for want in self.model.get("reject_links", []):
            left = [x for x in self.links if x.id != want]
            if len(left) == len(self.links):
                self._unused(f'there is no link "{want}"')
            self.links = left
        used = {id(x.parent) for x in self.links}
        self.tables = [d for d in self.tables if d.kind != "reference" or id(d) in used]


def _checked(model):
    """The decisions of a person or of Claude, or ModelError with what is wrong with how they are written."""
    if isinstance(model, (str, Path)):
        try:
            model = json.loads(Path(model).read_text("utf-8"))
        except ValueError as e:
            raise ModelError(f"model.json is not valid JSON: {e}") from None

    def need(ok, what):
        if not ok:
            raise ModelError(f"model.json: {what}")
    texts = lambda x: isinstance(x, list) and all(isinstance(y, str) for y in x)
    need(isinstance(model, dict), "this must be an object with tables, merge_names and reject_links")
    extra = set(model) - {"tables", "merge_names", "reject_links", "periods", "version", "proposals", "links", "about", "join_columns", "keep_apart", "column_proposals"}
    need(not extra, f"unknown part {min(extra, default='')!r}")
    need(isinstance(model.get("tables", {}), dict), "tables must be an object with an entry for each table")
    for t, want in model.get("tables", {}).items():
        need(isinstance(want, dict) and set(want) <= {"name", "description", "columns"}, f"tables, {t}: use name, description and columns")
        need(isinstance(want.get("columns", {}), dict), f"tables, {t}: columns must be an object with an entry for each column")
        for c, w in want.get("columns", {}).items():
            need(isinstance(w, dict) and set(w) <= {"name", "description"}, f"tables, {t}, {c}: use name and description")
        need(all(isinstance(w.get("description", ""), str) for w in [want, *want.get("columns", {}).values()]), f"tables, {t}: a description must be text")
    need(isinstance(model.get("merge_names", []), list), "merge_names must be a list")
    for n, m in enumerate(model.get("merge_names", []), 1):
        need(isinstance(m, dict) and isinstance(m.get("keep"), str) and texts(m.get("also")) and m["also"] and texts(m.get("columns", [])),
             f'merge_names, number {n}: needs "keep" (a name) and "also" (a list of names). "columns" is a list too')
    for what in ("join_columns", "keep_apart"):
        need(isinstance(model.get(what, []), list) and all(isinstance(x, dict) and all(isinstance(x.get(k), str) for k in ("table", "keep", "also"))
                                                           for x in model.get(what, [])), f'{what} must be a list with "table", "keep" and "also" in each entry')
    need(texts(model.get("reject_links", [])), "reject_links must be a list of link names")
    need(isinstance(model.get("periods", {}), dict) and texts(list(model.get("periods", {}).values())), 'periods must give text such as "2025-11" for a file')
    return model


def _good_name(name, where):
    if not isinstance(name, str) or not re.fullmatch(r"[^\W\d][\w]{0,54}", name) or name != name.lower() or snake(name) != name:
        raise ModelError(f'{where}: "{name}" cannot be a name. Use small letters, digits and _, start with a letter, and avoid SQL words')
    if name.startswith(("about_", "sqlite_", "pg_")):
        raise ModelError(f'{where}: names cannot start with {name.split("_")[0]}_')
    return name


def _copy(f):
    return Field(f.key, f.title, f.role, f.name, f.type, f.currency, f.description, dict(f.at), f.words, f.entered, f.has_blanks)


def _and(words):
    words = list(words)
    return " and ".join(filter(None, [", ".join(words[:-1]), words[-1] if words else ""]))


def _evidence(old, oc, new, nc, fields):
    """Do two columns in different months hold the same thing? (what the names share, neighbours in common, 'values' or 'size', same formulas)"""
    def column(f, c):
        return [v for r in f.table.rows if (v := f.grid.values.get((r, c))) is not None and kind(v) != "e"]

    def made(f, c):
        return sum((r, c) in f.grid.formulas for r in f.table.rows) > 0.5 * len(f.table.rows)

    a, b = column(old, oc), column(new, nc)
    if not a or not b or made(old, oc) != made(new, nc):
        return "", 0, "", False
    top = Counter(map(kind, a)).most_common(1)[0][0]
    if top != Counter(map(kind, b)).most_common(1)[0][0]:
        return "", 0, "", False
    words = [{links.singular(w) for w in snake(f.keys[c][1]).split("_")} for f, c in ((old, oc), (new, nc))]
    name = "the names have the same words" if words[0] == words[1] else "one name is part of the other" if words[0] < words[1] or words[1] < words[0] else ""

    def beside(f, c):
        cols = sorted(f.keys)
        i = cols.index(c)
        return [f.keys[cols[i - 1]][0] if i else "", f.keys[cols[i + 1]][0] if i + 1 < len(cols) else ""]
    near = sum(x == y for x, y in zip(beside(old, oc), beside(new, nc)))

    x, y = ({fold(v) if isinstance(v, str) else v for v in vals} for vals in (a, b))
    same = ""
    if len(x & y) >= 4 and len(x & y) >= 0.5 * min(len(x), len(y)):
        same = "values"
    elif top == "n":
        m, n = sorted(abs(statistics.median(vals)) for vals in ([v for v in a if kind(v) == "n"], [v for v in b if kind(v) == "n"]))
        whole = all(float(v).is_integer() for v in x if kind(v) == "n") == all(float(v).is_integer() for v in y if kind(v) == "n")
        same = "size" if whole and n and m >= 0.5 * n else ""

    def uses(f, c):
        """The calculated columns that read this one, with the place it has in their formulas."""
        out = set()
        r = next((r for r in f.table.rows if any((r, k) in f.grid.formulas for k in f.keys)), None)
        for k in f.keys if r is not None else ():
            if f_ := f.grid.formulas.get((r, k)):
                refs = [c1 for s, r1, c1, r2, c2 in cells_in(f_) if not s and r1 == r2 == r and c1 == c2]
                out |= {(f.keys[k][0], i, len(refs)) for i, x in enumerate(refs) if x == c}
        return out
    return name, near, same, bool(uses(old, oc)) and uses(old, oc) == uses(new, nc)


def _groups_down(grid, t, c):
    """How the empty cells of a column look: None when there are none, else {fits, why, fill, share}.

    `fits` means that they can be a group whose value is typed once: a value first, empty cells only below it, no value typed twice in a row.
    `why` is what makes it certain."""
    empty = [r for r in t.rows if (r, c) not in grid.values]
    if not empty or len(empty) == len(t.rows):
        return None
    no = {"fits": False, "why": "", "fill": {}, "share": 0}
    figures = [x.c for x in t.columns if x.c not in t.labels and sum(kind(v) in "n" for r in t.rows if (v := grid.values.get((r, x.c))) is not None)
               > 0.5 * sum((r, x.c) in grid.values for r in t.rows)]
    head = fold(t.column(c).head if t.column(c) else "")
    filled = [(r, grid.values[r, c]) for r in t.rows if (r, c) in grid.values]
    if any((r, c) in grid.formulas for r, _ in filled) or c > min(figures, default=10 ** 6) \
            or kind(filled[0][1]) not in "td" and not (kind(filled[0][1]) == "n" and links.is_id(head)) \
            or re.search(r"\b(notes?|comments?|remarks?|description|details)\b", head) or len({kind(v) for _, v in filled}) > 1 \
            or statistics.mean(len(str(v)) for _, v in filled) > 40:
        return no
    merged = {r: r1 for r1, c1, r2, c2 in grid.merged if c1 <= c <= c2 and r2 > r1 and (r1, c) in grid.values for r in range(r1 + 1, r2 + 1)}
    if all(r in merged for r in empty):
        return {"fits": True, "why": "the cells are merged", "fill": {r: merged[r] for r in empty}, "share": len(empty) / len(t.rows)}
    stops = sorted({*t.totals, *t.sections})
    fill, blocks, top, before = {}, [], None, None
    for r in t.rows:
        between = before is not None and any(before < x < r for x in stops)
        gap = before is not None and any(x not in grid.rows for x in range(before + 1, r))
        if top is None or between:
            blocks.append(0)
        if (r, c) in grid.values:
            if top is not None and not between and grid.values[r, c] == grid.values[top, c]:
                return no  # typed again right below itself, so an empty cell means that it is empty
            top = r
            blocks[-1] += 1
        elif top is None or between or gap:
            return no
        else:
            fill[r] = top
        before = r
    for x in t.columns:  # each row already has a name of its own on the left
        vals = [grid.values.get((r, x.c)) for r in t.rows]
        if x.c < c and None not in vals and len(set(vals)) == len(vals):
            return no
    runs = Counter(fill.values())
    sizes = [runs.get(r, 0) for r, _ in filled]
    if len(filled) < 2 or sizes[-1] > 2 * max(sizes[:-1]) + 2:
        return no
    values, why = [v for _, v in filled], ""
    if all(hasattr(v, "year") for v in values) and len(set(values)) >= 3 and all(a <= b for a, b in zip(values, values[1:])):
        why = "the dates follow each other"
    elif len(blocks) >= 2 and set(blocks) == {1}:
        why = "a total closes each group"
    elif len(empty) >= 0.5 * len(t.rows) and len(set(values)) == len(values):
        whole = {r: grid.values[fill.get(r, r), c] for r in t.rows}
        for x in t.columns:
            mine = [grid.values.get((r, x.c)) for r in t.rows]
            if x.c > c and x.c not in figures and None not in mine and len(set(mine)) < len(mine) \
                    and len({(whole[r], v) for r, v in zip(t.rows, mine)}) == len(mine):
                why = f'without it the rows cannot be told apart by "{x.head}"'
                break
    return {"fits": True, "why": why, "fill": fill, "share": len(empty) / len(t.rows)}


def _spelled(b, title):
    return [v for d in b.books for f in d.found for c, (_, t) in f.keys.items() if t == title
            for r in f.table.rows if isinstance(v := f.grid.values.get((r, c)), str)]


def _plain(v):
    """A cell as short text."""
    return v.strftime("%Y-%m-%d") if hasattr(v, "year") else str(v).strip()


def _files(found):
    """The files something comes from, in words. `found` is [(period, file)]."""
    files = list(dict.fromkeys(f for _, f in sorted(found)))
    return " and ".join(files) if len(files) < 3 else f"{len(files)} files, {files[0]} to {files[-1]}"


def _currency_near(f):
    """The currency a sheet states in its first lines, if it states one."""
    texts = [str(v) for r in f.grid.order[:f.grid.position(f.table.top - 1)] for v in f.grid.rows[r].values() if kind(v) == "t"]
    found = {c for t in texts if len(t) < 120 and (c := links.currency_of(t))}
    return found.pop() if len(found) == 1 else ""


def _measure(f, currency, dims):
    """What to call a figure that has no name of its own."""
    text = fold(f"{f.table.title} {f.grid.sheet}")
    for word in ("hours", "units", "headcount", "quantity"):
        if re.search(rf"\b{word}\b", text):
            return word.capitalize()
    return "Amount" if currency or "scenario" in dims or re.search(r"cash|sales|cost|budget|profit|p&l|revenue|forecast|account", text) else "Value"


def _lookups(tree, r):
    """[(cell looked up, (sheet, column) it is looked up in, how)] inside one formula."""
    out = []

    def cell(t):
        return t[3][:2] if t[0] == "ref" and t[1] is None else None

    def column(t):
        return (t[2], t[3][1]) if t[0] == "range" and t[1] is None else None

    def go(t):
        if t[0] == "fn":
            name, a = t[1], t[2]
            if name in ("VLOOKUP", "XLOOKUP", "MATCH") and len(a) >= 2 and cell(a[0]) and column(a[1]):
                out.append((cell(a[0]), column(a[1]), "a lookup"))
            pairs = []
            if name in ("SUMIFS", "AVERAGEIFS"):
                pairs = list(zip(a[1::2], a[2::2]))
            elif name in ("COUNTIFS",):
                pairs = list(zip(a[0::2], a[1::2]))
            elif name in ("SUMIF", "COUNTIF", "AVERAGEIF") and len(a) >= 2:
                pairs = [(a[0], a[1])]
            out.extend((cell(y), column(x), "a sum by name" if "SUM" in name else "a count by name") for x, y in pairs if column(x) and cell(y))
            for x in a:
                go(x)
        else:
            for x in t[1:]:
                if isinstance(x, tuple) and x and isinstance(x[0], str) and x[0] in ("bin", "fn", "neg", "pct", "paren"):
                    go(x)
    go(tree)
    return out


def build(folder, model=None, prove=True):
    """Read a folder of workbooks (or one file) and return a Result. `model` is the path of a model.json, or its content."""
    from . import structure_sql as sql
    model = _checked(model) if model is not None else None
    b = _Builder(folder, model)
    b.load()
    b.sheets()
    b.join()
    b.approve_names()
    for d in b.tables if b.merged else ():
        d.primary = links.find_key(d) if d.kind != "assumptions" else []
    b.place()
    b.money()
    b.read_links()
    for d in b.tables:
        for f in [*d.fields, *d.calcs]:
            f.code = f.name
    b.links, made, b.proposals = links.link(b.tables, b.stated, b.taken)
    b.tables += made
    for d in b.tables:
        if d.parent is not None:
            keys = d.parent.primary
            b.links.append(links.Link(d, keys, d.parent, keys, "layout", "rows of the same table, turned from columns into rows"))
    b.pasted, b.repeated = b.copies(), b.repeated_ids()
    b.rename()
    return sql.Result(b, prove)
