"""Find the tables on a sheet: lists, reports across months, and labels with one value beside them. No AI here.

Nothing is guessed silently. A cell is either part of a table or keeps a reason why it is not.
"""
from __future__ import annotations

import bisect
import datetime as dt
import re
import statistics
from dataclasses import dataclass, field
from functools import cached_property, lru_cache
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string

from .books import load_book
from .formula import Unsupported, parse, refs
from .periods import Partial, Period, find_year, fold, parse_period, scenario_of
from .runtime import ERRORS

_REF = re.compile(r"((?:'(?:[^']|'')+'|[\w.\[\]]+)!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\w(])")
_TOTAL = re.compile(r"(sub|grand )?-?\s?totals?\b.{0,40}|.{1,40}\b(sub-?)?totals?|(all|whole) \w+|sum|gesamt|summe|suma", re.I)
_DAYS = "mon tue wed thu fri sat sun monday tuesday wednesday thursday friday saturday sunday tues weds thur thurs".split()
_SCENARIO = re.compile(r"(actuals?|budget|plan(ned)?|forecast|target|prior year|last year|estimate|real|presupuesto)", re.I)
MONTH = (r"(?:jan|feb|mar|apr|may|jun|jul|aug|sept?|oct|nov|dec|january|february|march|april|june|july|august|september|october"
          r"|november|december|enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre)")


def kind(v):
    """n number, d date, b yes/no, e error, t text."""
    if isinstance(v, bool):
        return "b"
    if isinstance(v, (int, float)):
        return "n"
    if isinstance(v, (dt.date, dt.time, dt.timedelta)):
        return "d"
    return "e" if v in ERRORS else "t"


@lru_cache(maxsize=None)
def _col(letters):
    return column_index_from_string(letters)


def cells_in(formula, r=0, c=0):
    """[(sheet or "", row1, col1, row2, col2)] a formula points at, by position."""
    text = re.sub(r'"[^"]*"', '""', formula)
    return [((m[1] or "").rstrip("!"), int(m[3]), _col(m[2]), int(m[5] or m[3]), _col(m[4] or m[2]))
            for m in _REF.finditer(text)]


def pattern(formula, r, c):
    """The formula with positions relative to its cell, so that a copied formula gives the same text."""
    def swap(m):
        out = m[1] or ""
        for col, row in ((m[2], m[3]), (m[4], m[5])):
            if col:
                out += f"<{_col(col) - c},{int(row) - r}>"
        return out
    return _REF.sub(swap, formula)


@dataclass
class Grid:
    """One sheet as saved by Excel."""
    file: str
    sheet: str
    values: dict
    formulas: dict
    formats: dict
    merged: list      # (row1, col1, row2, col2)
    visible: bool = True
    names: dict = field(default_factory=dict)
    links: dict = field(default_factory=dict)
    arrays: dict = field(default_factory=dict)
    trees: dict = field(default_factory=dict)
    known: dict = field(default_factory=dict)  # what `typed` has already worked out

    @cached_property
    def rows(self):
        out = {}
        for (r, c) in sorted(self.values):
            out.setdefault(r, {})[c] = self.values[r, c]
        return out

    @cached_property
    def order(self):
        return list(self.rows)

    @cached_property
    def width(self):
        """How many columns a merged cell covers, by its first cell."""
        return {(r1, c1): c2 - c1 + 1 for r1, c1, r2, c2 in self.merged}

    def after(self, r, n, c1=1, c2=16384):
        """The next n rows with something in these columns."""
        out, i = [], self.position(r)
        for q in self.order[i:i + 12]:
            row = {c: v for c, v in self.rows[q].items() if c1 <= c <= c2}
            if row:
                out.append((q, row))
                if len(out) == n:
                    break
        return out

    def position(self, r):
        """Index in `order` of the first row below r."""
        return bisect.bisect_right(self.order, r)

    def tree(self, r, c):
        """The formula in a cell, parsed. Raises Unsupported when it cannot be read."""
        f = self.formulas[r, c]
        if f not in self.trees:
            try:
                self.trees[f] = parse(f, self.names)
            except (Unsupported, RecursionError, ValueError, IndexError) as e:
                self.trees[f] = str(e) or "a formula that cannot be read"
        got = self.trees[f]
        if isinstance(got, str):
            raise Unsupported(got)
        return _on_row(got, r) if "[" in f else got

    def outside(self, r, c):
        """Names of the other files a formula reads."""
        f = self.formulas.get((r, c), "")
        if "[" not in f:
            return set()
        try:
            found = {t[1] for t in refs(self.tree(r, c)) if t[1]}
        except Unsupported:
            found = set(re.findall(r"\[([^\[\]]+)\][^\[\],+*/()]*!", f))
        return {self.links.get(x, x) for x in found}

    def typed(self, r, c):
        """Did a person type this? A formula made only of numbers, such as =1200*12, also counts."""
        if (r, c) not in self.formulas:
            return True
        if (r, c) not in self.known:
            self.known[r, c] = self._constant(self.formulas[r, c])
        return self.known[r, c]

    @staticmethod
    def _constant(f):
        if cells_in(f) or "{" in f or "!" in f:
            return False
        return not re.search(r"[A-Za-z_]{2,}(?!\()|\b(TODAY|NOW|RAND\w*|ROW|COLUMN|CELL|OFFSET|INDIRECT)\(",
                             re.sub(r'"[^"]*"', "", f))


def _on_row(tree, r):
    """Table1[@Amount] as the cell on row r."""
    if tree[0] == "row":
        _, book, sheet, (_, c1, *_), (_, c2, *_) = tree[1]
        first, last = (r, c1, False, True), (r, c2, False, True)
        return ("ref", book, sheet, first) if c1 == c2 else ("range", book, sheet, first, last)
    return tuple(_on_row(x, r) if isinstance(x, tuple) and x and isinstance(x[0], str) else
                 [_on_row(y, r) for y in x] if isinstance(x, list) else x for x in tree)


@dataclass
class Workbook:
    file: str
    path: Path
    grids: list
    book: object      # the same file as the rest of sheets2data sees it
    modified: object = None
    problems: list = field(default_factory=list)


def read(path) -> Workbook:
    """Open one file. Values and formulas come from `books`, which also turns hostile files away. The formats come from openpyxl."""
    path = Path(path)
    book = load_book(path)
    out, looks = Workbook(path.name, path, [], book, problems=list(book.problems)), None
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        looks = openpyxl.load_workbook(path)
        out.modified = looks.properties.modified
    for name, sh in book.sheets.items():
        ws = looks[name] if looks and name in looks.sheetnames else None
        styled = ws._cells if ws is not None else {}
        values = {at: v for at, v in sh.values.items() if v is not None and not (isinstance(v, str) and not v.strip())}
        formats = {at: styled[at].number_format or "" for at, v in values.items() if at in styled and not isinstance(v, str)}
        merged = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges] if ws is not None else []
        out.grids.append(Grid(path.name, name, values, sh.formulas, formats, merged, sh.visible, book.names, book.links, sh.arrays))
    return out


@dataclass
class Column:
    c: int
    head: str                                  # as written, "" when there is no header
    group: str = ""                            # a wider header above it
    dims: dict = field(default_factory=dict)   # {"month": "2025-01"}: this column becomes rows
    measure: str = ""                          # what the figure is, once the column has become rows


@dataclass
class Table:
    grid: Grid
    top: int                                   # first header row
    head_end: int
    columns: list
    rows: list = field(default_factory=list)   # data rows
    totals: dict = field(default_factory=dict)  # row -> why it is not data
    sections: dict = field(default_factory=dict)  # row -> heading above it
    notes: list = field(default_factory=list)
    title: str = ""
    labels: list = field(default_factory=list)  # columns that say what a row is
    last: int = 0

    @property
    def left(self):
        return min(c.c for c in self.columns)

    @property
    def right(self):
        return max(c.c for c in self.columns)

    @property
    def pivots(self):
        return [c for c in self.columns if c.dims]

    def column(self, c):
        return next((x for x in self.columns if x.c == c), None)


@dataclass
class Pair:
    """A label with one value beside it, such as a rate."""
    grid: Grid
    r: int
    label_c: int
    c: int
    label: str
    note: str = ""
    note_c: int = 0


# ---------------------------------------------------------------- headers


def _sequence(vals):
    """Numbers that work as headers: years, or 1, 2, 3."""
    return len(vals) >= 2 and all(isinstance(v, int) or float(v).is_integer() for v in vals) and (
        all(1900 <= v <= 2100 for v in vals) and (all(0 <= b - a <= 1 for a, b in zip(vals, vals[1:]))
                                                 or all(b - a == -1 for a, b in zip(vals, vals[1:])))
        or len(vals) >= 3 and vals[0] in (0, 1) and all(b - a == 1 for a, b in zip(vals, vals[1:])))


def _headish(grid, r, cols):
    row = grid.rows[r]
    numbers = [row[c] for c in cols if kind(row[c]) == "n"]
    if numbers and not _sequence(numbers):
        return False
    dates = [row[c] for c in cols if kind(row[c]) == "d"]
    if any(isinstance(d, (dt.time, dt.timedelta)) for d in dates):
        return False
    longest = 250 if len(cols) >= 5 else 90  # a wide list sometimes has a sentence as a header
    return all(kind(row[c]) != "e" and kind(row[c]) != "b" and (kind(row[c]) != "t" or len(row[c]) <= longest) for c in cols)


_SLASHED = re.compile(r"\s*(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d\d)\s*")


def _period(v):
    """parse_period, and also years before 1990 and years such as 1993/94, which stay as written."""
    if isinstance(v, int) and not isinstance(v, bool) and 1900 <= v < 1990 or isinstance(v, str) and re.fullmatch(r"\s*19[0-8]\d\s*", v):
        return Period(int(v), "Y")
    if isinstance(v, str) and (m := re.fullmatch(r"\s*([1-4])(?:st|nd|rd|th)\s+q(?:uarter|tr)\.?\s*", v, re.I)):
        return Partial("Q", int(m[1]))
    if isinstance(v, str) and (m := re.fullmatch(r"\s*((?:19|20)\d\d)[/-](\d\d|\d{4})\s*", v)) and int(m[2][-2:]) == (int(m[1]) + 1) % 100:
        return v.strip()
    return parse_period(v)


def _periods(grid, r, cols):
    """The header cells that are a time. Two days of one month are two times."""
    row, out = grid.rows[r], {}
    for c in cols:
        if p := _period(row[c]):
            out[c] = str(row[c]).strip() if hasattr(row[c], "day") or isinstance(row[c], str) and _SLASHED.fullmatch(row[c]) else p
    return out


def _pieces(grid, r):
    """Groups of header cells that belong together. An empty column with nothing under it separates two tables,
    unless the right side has no labels of its own."""
    cols = sorted(grid.rows[r])
    under = grid.after(r, 5)
    out = [[cols[0]]] if cols else []
    for a, b in zip(cols, cols[1:]):
        wide = a + grid.width.get((r, a), 1) - 1
        empty = [g for g in range(wide + 1, b) if not any(g in row for _, row in under)]
        again = kind(grid.rows[r][b]) == "t" and len(out[-1]) >= 2 and fold(grid.rows[r][b]) == fold(grid.rows[r][out[-1][0]]) \
            and out[-1][-1] - out[-1][0] == len(out[-1]) - 1
        if empty and (again or len(empty) >= 8 and len(out[-1]) >= 2 or _own_labels(under, b, cols)):
            out.append([b])
        else:
            out[-1].append(b)
    if [len(p) for p in out[:2]] == [1, 1]:  # empty columns between single columns are only for looks, if the same rows are filled
        n = next((i for i, p in enumerate(out) if len(p) > 1), len(out) - 1)
        together = [q for _, q in under if out[0][0] in q or out[n][0] in q]
        if all(b[0] - a[0] <= 4 for a, b in zip(out[:n], out[1:n + 1])) and sum(
                all(p[0] in q for p in out[:n + 1]) for q in together) >= 0.6 * len(together):
            out[:n + 1] = [[c for p in out[:n + 1] for c in p]]
    return out


def _own_labels(under, start, cols):
    first = [row[start] for _, row in under if start in row]
    rest = [row[c] for _, row in under for c in cols if c > start and c in row]
    return bool(first) and sum(kind(v) in "td" for v in first) > len(first) / 2 and any(kind(v) in "nd" for v in rest) \
        and any(c > start for c in cols)


def _is_header(grid, r, cols, left=1, right=16384):
    if not _headish(grid, r, cols):
        return False
    row = grid.rows[r]
    texts = [str(row[c]) for c in cols]
    span = (min(cols), max(cols))
    if len(cols) >= 3 and len(set(texts)) < 0.3 * len(texts):  # the same few names again and again need a wider header above them
        if sum(span[0] <= c <= span[1] and kind(v) in "td" for c, v in grid.rows.get(r - 1, {}).items()) < 2:
            return False
    under = grid.after(r, 5, left, right)
    if not under or under[0][0] - r > 3:
        return False
    if len(cols) >= 2:  # headings such as ASSETS and Current assets may come before the first figure
        lines = [(q, x) for q, x in grid.after(r, 12, left, right) if len(x) > 1 or kind(next(iter(x.values()))) != "t" or min(x) > cols[0]]
        under = lines[:5] if lines and lines[0][0] - r <= 8 else under
    periods = _periods(grid, r, cols)
    if len(set(periods.values())) >= 2 and len(periods) >= 0.5 * len(cols):
        return any(kind(v) == "n" for _, q in grid.after(r, 10, left, right) for c, v in q.items() if c in periods)
    if odd := [c for c in cols if kind(row[c]) != "t"]:
        # One date or number among names is a header only at the top of a list that is well filled.
        filled = [q for _, q in under if sum(c in q for c in cols) >= 0.8 * len(cols)]
        if len(odd) >= 2 and len(cols) >= 4 and _sequence([row[c] for c in odd if kind(row[c]) == "n"]):  # Funds, Agency, 2000, 1999
            return any(kind(q.get(c, "")) == "n" for _, q in under[:3] for c in odd)
        return len(odd) == 1 and len(cols) >= 4 and len(set(texts)) == len(texts) and len(filled) >= 4 and under[0][0] == r + 1 \
            and not any(min(cols) <= c <= max(cols) for c in grid.rows.get(r - 1, {}))
    figures = {c for c in cols if any(kind(q.get(c, "")) in "ndb" and c in q for _, q in under)}
    named = len(cols) >= 2 or any(c < cols[0] and kind(v) in "td" for _, q in under for c, v in q.items())
    if figures and named:
        # In the row below the figures must have started, or be only one more line of header away.
        if any(c in figures and kind(v) in "ndb" for _, q in under[:3] for c, v in q.items()):
            return True
    # A list of words only: every row filled, and a clear start.
    above = grid.rows.get(r - 1, {})
    full = [q for _, q in under if sum(c in q for c in cols) >= 0.6 * len(cols)]
    return (len(cols) >= 2 and len(full) >= 3 and under[0][0] <= r + 2 and len([c for c in above if span[0] <= c <= span[1]]) <= 1
            and statistics.median(map(len, texts)) <= 40 and len(set(texts)) == len(texts))


def _split_below(grid, r, cols, left, right):
    """[(first column, last column)] when the next line shows that a wide header stands over several tables side by side."""
    if r + 1 not in grid.rows or len(cols) < 2:
        return []
    parts = [p for p in _pieces(grid, r + 1) if len(p) >= 2 and left <= p[0] and p[-1] <= right and _is_header(grid, r + 1, p, p[0], p[-1])]
    return [(p[0], (parts[i + 1][0] if i + 1 < len(parts) else right + 1) - 1) for i, p in enumerate(parts)]


def _header(grid, r, cols, left, right):
    """(first row, last row, {column: text}, {column: wider header}) for a header that starts in row r."""
    first = last = r
    heads = {c: grid.rows[r][c] for c in cols}
    groups = {}

    def lift(q, taken):
        """A row above or first row whose cells each cover several columns."""
        row, out = grid.rows[q], {}
        marks = sorted(c for c in row if taken[0] <= c <= taken[1])
        for a, b in zip(marks, marks[1:] + [taken[1] + 1]):
            wide = grid.width.get((q, a))
            for c in range(a, a + wide if wide and wide > 1 else b):
                out[c] = row[a]
        return out

    def once(q, groups):
        """A wider header ends where the names under it start again. The next block then takes what stands one row higher, or nothing."""
        start, seen, higher = 0, set(), grid.rows.get(q - 1, {})
        for c in sorted(set(groups) & set(heads)):
            if c in grid.rows[q]:
                start, seen = c, set()
            if (name := fold(str(heads[c]))) in seen:
                start, seen = c, set()
            seen.add(name)
            if start not in grid.rows[q] and not any(grid.width.get((q, k), 1) > 1 and k <= c < k + grid.width[q, k] for k in grid.rows[q]):
                groups[c] = higher.get(start, "") if kind(higher.get(start, "")) in "tn" else ""
        return groups

    # The next row may be the real header, with this one grouping its columns, or a second line of the same header.
    def below(q):
        """The cells of row q that make a header under this one."""
        inside = [c for p in _pieces(grid, q) if p[0] <= max(heads) and p[-1] >= min(heads) for c in p if left <= c <= right][:200]
        return inside if len(inside) >= 2 and _is_header(grid, q, inside, left, right) else []

    while last - first < 3 and (down := grid.after(last, 2, left, right)) and down[0][0] == last + 1:
        (q, row), upper = down[0], grid.rows[last]
        inside = below(q)
        if not inside and len(down) == 2 and down[1][0] == q + 1 and all(kind(v) == "t" for v in row.values()) and len(row) <= len(heads):
            (q, row), inside = down[1], below(q + 1)  # a line between them with only a word or two
        if not inside:
            break
        if all(_day(row[c]) for c in inside) and len(_periods(grid, last, [c for c in heads if c in upper])) >= 2:
            last = q  # the days of the week under their dates say nothing new
            continue
        texts, before = [str(row[c]) for c in inside], len(heads)
        if before < len(inside) or any(grid.width.get((last, c), 1) > 1 for c in heads) or len(set(texts)) < len(texts):
            spread = lift(last, (min(heads), max(max(inside), max(heads))))
            alone = {c: v for c, v in heads.items() if c not in inside}  # written only in the first line, such as Name beside two-line months
            heads = {**{c: row[c] for c in inside}, **{c: v for c, v in alone.items() if c in upper}}
            groups = once(last, {c: spread[c] for c in inside if c in spread})
        elif sum(c in inside for c in heads) >= 2 and all(kind(v) == "t" for v in row.values()):
            heads = {c: f"{heads.get(c, '')} {row.get(c, '')}".strip() for c in sorted({*heads, *inside})}
        else:
            break
        last = q
    if first == last:
        # A grouping row may sit up to three rows higher, for example above a row of working days.
        for q in range(r - 1, max(0, r - 4), -1):
            row = {c: v for c, v in grid.rows.get(q, {}).items() if min(heads) <= c <= max(heads)}
            if not row and q == r - 1:
                continue
            if not row:
                break
            wide = [c for c in row if grid.width.get((q, c), 1) > 1 and grid.width[q, c] < 0.95 * (max(heads) - min(heads) + 1)]
            if q + 1 in grid.rows and (wide and (len(row) > 1 or min(row) > min(heads)) and _headish(grid, q, sorted(row))) or (
                    q + 1 in grid.rows and 2 <= len(row) < len(heads) and len(set(_periods(grid, q, row).values())) >= 2):
                groups, first = lift(q, (min(heads), max(heads))), q
                break
            texts = [fold(str(h)) for _, h in sorted(heads.items())]
            if len(row) >= 2 and len(set(texts)) < len(texts) and set(row) <= set(heads) and all(
                    kind(v) == "t" or isinstance(v, int) for v in row.values()) and len({fold(str(heads[c])) for c in row}) == 1:
                groups, first = once(q, lift(q, (min(row), max(heads)))), q  # one name above each Measured, Scheduled
                break
    return first, last, heads, groups


# ---------------------------------------------------------------- body


def is_total(text):
    return isinstance(text, str) and bool(_TOTAL.fullmatch(text.strip().rstrip(":")))


def _adds_up(grid, r, c, top):
    """Is this formula built only from cells above or below it in its own column?"""
    f = grid.formulas.get((r, c))
    if not f:
        return False
    refs = cells_in(f)
    return bool(refs) and all(not s and c1 == c2 == c and not (r1 <= r <= r2) and r1 > top for s, r1, c1, r2, c2 in refs)


_NO_FIGURE = re.compile(r"[-–—?.x*]+|off|closed|shut|open|sick|ill|holiday|hols?|leave|annual leave|a/?l|absent|away|training|none|nil|nothing|n/?a|not (known|available|applicable|yet|open|in)"
                        r"|unknown|missing|pending|awaited|to follow|tb[acd]|free|void|cancelled|canceled|left|no data|no show|bank holiday|day off"
                        r"|libre|cerrado|baja|vacaciones|frei|krank|urlaub|geschlossen|repos|ferm[eé]|cong[eé]|malade|chiuso|ferie", re.I)


def _no_figure(grid, r, cols):
    """Do the words in this row stand where a figure is missing? "off" among hours is not a header."""
    return all(_NO_FIGURE.fullmatch(str(grid.rows[r][c]).strip()) for c in cols)


def _body(grid, t, free):
    """Walk down from the header and sort every row into data, heading, total or note. `free(r, c)` is False in other tables."""
    left, right = t.left, t.right
    heads = {c.c: c.head for c in t.columns}
    names, across = {fold(h) for h in heads.values() if h}, bool(_wide_periods(t))
    numeric, fills, pending, last, after_total, singles = {}, [], [], t.head_end, False, []
    i = grid.position(t.head_end)
    for r in grid.order[i:]:
        row = {c: v for c, v in grid.rows[r].items() if left <= c <= right}
        if not row:
            continue
        gap = r - last - 1
        after_gap = bool(gap)
        if not all(free(r, c) for c in row):
            break
        words = {c: v for c, v in row.items() if kind(v) == "t"}
        figures = {c: v for c, v in row.items() if kind(v) in "nbe"}
        if len(row) >= 2 and all(str(heads.get(c, "")).strip() == str(v).strip() for c, v in row.items()):
            t.totals[r] = "header"  # the header printed again on a new page
            last = r
            continue
        typical = statistics.median(fills) if fills else 2
        label = next((v for c, v in sorted(words.items())), None)
        closing = gap <= 3 and label is not None and is_total(label) and bool(figures)
        if len(row) == 1 and words and fills:  # a heading, if the rows after it look like the ones before
            below = grid.after(r, 1, left, right)
            closing = gap <= 3 and bool(below) and below[0][0] - r <= 2 and len(below[0][1]) >= max(2, 0.5 * typical) \
                and any(kind(v) in "nd" for v in below[0][1].values())
        if closing:
            after_gap = False
        if gap > (12 if across else 3) and (not across or not figures):
            break
        if len(row) >= 2 and fills and not figures:
            swapped = [c for c in row if numeric.get(c, 0) > 0.5 * len(fills)]
            if (len(swapped) >= max(1, 0.5 * len(row) - 1) or gap) and not (swapped and not gap and _no_figure(grid, r, swapped)) \
                    and _is_header(grid, r, sorted(row), left, right):
                break
        elif len(row) >= 2 and gap and across and len(set(_periods(grid, r, sorted(row)).values())) >= 2 \
                and _is_header(grid, r, sorted(row), left, right):
            break
        if fills and len(row) >= 2 and words and sum(fold(v) in names for v in words.values()) >= 0.5 * len(words) \
                and _is_header(grid, r, sorted(row), left, right):
            break  # the next table starts, with some of the same headers
        if after_gap and after_total and not across and len(row) < max(2, 0.5 * typical):
            break
        if after_gap and fills and not across and len(row) < max(2, 0.4 * typical) and len(row) != 1:
            break
        if len(row) == 1:
            c, v = next(iter(row.items()))
            if kind(v) == "t" and after_gap and after_total and not across:
                break
            pending.append((r, c, v))
            singles.append(r)
            last = r
            continue
        for p in pending:
            _heading(t, *p)
        pending = []
        formulas = [c for c in figures if _adds_up(grid, r, c, t.head_end)]
        t.rows.append(r)
        if label and is_total(label) and (figures or not fills):
            t.totals[r] = "total"
        elif formulas:
            t.totals[r] = "maybe"
        fills.append(len(row))
        for c, v in row.items():
            if kind(v) in "nd" and c not in numeric:
                numeric[c] = 0
            if kind(v) in "nd":
                numeric[c] += 1
        after_total = r in t.totals
        last = r
    t.last = last
    lonely = {r for r, _, _ in pending}
    for r, c, v in pending:
        t.notes.append((r, c))
    if pending:
        t.last = max([t.head_end, *t.rows, *t.sections, *t.totals])
        t.notes = [n for n in t.notes if n[0] not in lonely]
    _settle_totals(grid, t)


def _heading(t, r, c, v):
    if kind(v) == "t" and c <= t.left + 1:
        t.sections[r] = str(v).strip()
    elif kind(v) in "nd" or c > t.left + 1:
        t.rows.append(r)


def _settle_totals(grid, t):
    """Decide which rows with formulas over their own column are totals, and which belong to a running column."""
    data = [r for r in t.rows if t.totals.get(r) != "total"]
    running = set()
    for c in range(t.left, t.right + 1):
        seen = {}
        for r in data:
            if _adds_up(grid, r, c, t.head_end):
                p = pattern(grid.formulas[r, c], r, c)
                seen[p] = seen.get(p, 0) + 1
        if seen and max(seen.values()) > max(2, 0.4 * len(data)):
            running.add(c)
    for r in list(t.rows):
        why = t.totals.get(r)
        figures = [c for c, v in grid.rows[r].items() if t.left <= c <= t.right and kind(v) in "ne"]
        own = [c for c in figures if c not in running and _adds_up(grid, r, c, t.head_end)]
        if why == "maybe":
            typed = [c for c in figures if grid.typed(r, c)]
            if own and len(own) >= len(typed):
                t.totals[r] = "total"
            else:
                del t.totals[r]
        elif why == "total" and not own and figures and not any((r, c) in grid.formulas for c in figures):
            if not _sums(grid, t, r, figures):  # called a total, but it is a name or does not add up
                if not re.match(r"\s*(sub-?\s?|grand )?totals?\s*:?\s*$", str(next(iter(grid.rows[r].values()))), re.I):
                    del t.totals[r]
    if t.sections and len(t.sections) > 0.4 * len(t.rows) + 1:  # so many that they are just rows with little in them
        t.rows = sorted({*t.rows, *t.sections})
        t.sections = {}
    t.rows = [r for r in t.rows if r not in t.totals]


def _sums(grid, t, r, figures):
    """Do these figures add up the rows above, back to some earlier row? Subtotals on the way are passed over."""
    sums, fits = dict.fromkeys(figures, 0), lambda c: abs(sums[c] - grid.values[r, c]) <= max(0.011, 1e-6 * abs(sums[c]))
    figures, passed = [c for c in figures if kind(grid.values[r, c]) == "n"], False
    for q in reversed(t.rows[:t.rows.index(r)]):
        if t.totals.get(q) == "total":
            if not passed and any(sums[c] and fits(c) for c in figures):
                return True
            passed = True
            continue
        for c in figures:
            if kind(v := grid.values.get((q, c), "")) == "n":
                sums[c] += v
        if any(sums.values()) and all(map(fits, figures)):
            return True
    return not passed and any(sums[c] and fits(c) for c in figures)


# ---------------------------------------------------------------- columns that should be rows


def _wide_periods(t):
    return {c.c: p for c in t.columns if (p := parse_period(c.head))}


def _day(v):
    return isinstance(v, str) and fold(v).strip(". ") in _DAYS


def _numbered(v):
    return re.fullmatch(r"(week|wk|w|day|q|month|period|year|yr)[ _-]?\d{1,2}", fold(v))


def _slashed_dates(items):
    """Headers such as 12/6/2001 as dates when one of them shows whether the day or the month comes first. Otherwise as written."""
    marks = [m for _, _, raw in items if isinstance(raw, str) and (m := _SLASHED.fullmatch(raw))]
    day_first, month_first = any(int(m[1]) > 12 for m in marks), any(int(m[2]) > 12 for m in marks)
    if day_first == month_first:
        return items

    def date(raw):
        m = _SLASHED.fullmatch(raw) if isinstance(raw, str) else None
        if not m:
            return raw
        d, mo = (int(m[1]), int(m[2])) if day_first else (int(m[2]), int(m[1]))
        try:
            return dt.datetime(int(m[3]) if len(m[3]) == 4 else 2000 + int(m[3]), mo, d)
        except ValueError:
            return raw
    out = [(c, p, date(raw)) for c, p, raw in items]
    return [(c, parse_period(raw) or p, raw) for c, p, raw in out]


def _when(p, raw, year):
    """(name of the new column, value) for a period header."""
    if isinstance(p, str):
        return "year", p
    if isinstance(p, Partial):
        if year is None:
            return {"M": "month", "Q": "quarter"}[p.kind], str(raw).strip()
        p = Period(year, p.kind, p.n)
    return {"M": "month", "Q": "quarter", "Y": "year"}[p.kind], str(p)


def _year_near(grid, t, fallback):
    for r in range(t.top, t.top - 4, -1):  # 2003 by itself, above its quarters
        years = {v for c, v in grid.rows.get(r, {}).items() if t.left <= c <= t.right and isinstance(v, int) and 1900 <= v <= 2100}
        if len(years) == 1:
            return years.pop()
    texts = [v for r in grid.order[:grid.position(t.top) + 1] for v in grid.rows[r].values() if kind(v) == "t"]
    return next((y for y in map(find_year, texts + [grid.sheet]) if y), None) or fallback


def _pivot(grid, t, year):
    """Mark the columns that are one figure spread over months, scenarios, days or categories."""
    _spread(grid, t, year)
    seen = set()
    for c in t.pivots:  # two columns for the same month and figure cannot become one row, so the second stays a column
        name = (tuple(sorted(c.dims.items())), column_key(c.measure))
        if name in seen:
            c.dims, c.measure = {}, ""
        seen.add(name)


def column_key(head):
    """How a header is matched between months: 'To Jul' and 'To Aug' are the same column."""
    t = fold(head)
    if not parse_period(head):
        t = re.sub(rf"\b{MONTH}\b\.?(?:[ -]?(?:20)?\d\d\b)?|\b20\d\d\b", "month", t)
    return re.sub(r"\s+", " ", re.sub(r"[^\w%#]+", " ", t)).strip()


def _spread(grid, t, year):
    first = min(t.labels, default=t.left - 1)
    cols = [c for c in t.columns if c.c not in t.labels and c.c > first]
    if len(cols) < 2:
        return
    year = _year_near(grid, t, year)

    def spread(items, name=None):
        """items: [(column, period, raw)]"""
        items = _slashed_dates(items)
        dates = [raw for _, _, raw in items if hasattr(raw, "day") or isinstance(raw, str) and _SLASHED.fullmatch(raw)]
        daily = len(dates) == len(items) and len({str(p) for _, p, _ in items}) < len(set(map(str, dates)))
        running, before = year, None
        for c, p, raw in items:
            over = _period(c.group) if c.group else None
            if isinstance(p, Partial) and isinstance(over, Period) and over.kind == "Y":  # 1st quarter, under a wide 2002
                p, running = Period(over.year, p.kind, p.n), over.year
            elif isinstance(p, Partial):  # Nov, Dec, Jan: the year moves on
                if before and p.n < before and running:
                    running += 1
                before = p.n
            key, value = ("date", raw.strftime("%Y-%m-%d") if hasattr(raw, "strftime") else str(raw).strip()) if daily else _when(p, raw, running)
            c.dims[key] = value
        kinds = {k for c, _, _ in items for k in c.dims}
        if len(kinds) > 1:  # months and years side by side
            for c, _, _ in items:
                c.dims = {"column_period": next(iter(c.dims.values()))}

    raw = {c.c: grid.values.get((t.head_end, c.c), c.head) for c in cols}
    own = [(c, p, raw[c.c]) for c in cols if (p := _period(raw[c.c]) or _period(c.head))]
    over = [(c, p, c.group) for c in cols if c.group and (p := _period(c.group))]
    if len({p for _, p, _ in own}) >= 2 and len(own) >= 0.4 * len(cols):
        spread(own)
        for c, _, _ in own:
            s = scenario_of(c.head) or scenario_of(str(c.group))
            if s and s != "variance":
                c.dims["scenario"] = s
            c.measure = "" if s or not c.group or parse_period(c.group) else str(c.group)
        if any("scenario" in c.dims for c in t.columns):
            for c, _, _ in own:
                c.dims.setdefault("scenario", "actual")
    elif len({p for _, p, _ in over}) >= 2:
        heads = {}
        for c, p, _ in over:
            heads.setdefault(fold(c.head), set()).add(p)
        repeated = [x for x in over if len(heads[fold(x[0].head)]) >= 2]
        if repeated:
            spread(repeated)
            for c, _, _ in repeated:
                c.measure = c.head
    elif len(sc := [c for c in cols if _SCENARIO.fullmatch(c.head.strip())]) >= 2 and len({fold(c.head) for c in sc}) >= 2:
        if len({fold(c.head) for c in sc}) < len(sc):
            return  # Budget and Actual under This quarter, and again under Year so far: every column has its own name
        for c in sc:
            c.dims["scenario"] = scenario_of(c.head) if scenario_of(c.head) not in (None, "variance") else fold(c.head)
    elif len(days := [c for c in cols if _day(c.head)]) >= 3:
        for c in days:
            c.dims["day"] = c.head.strip()
    elif len(weeks := [c for c in cols if _numbered(c.head)]) >= 3:
        for c in weeks:
            word = re.match(r"[a-z]+", fold(c.head))[0]
            name = {"wk": "week", "w": "week", "q": "quarter", "yr": "year"}.get(word, word)
            c.dims[name if name != "period" else "period_number"] = c.head.strip()
    elif group := _summed_across(grid, t, cols):
        for c in group:
            c.dims["category"] = c.head.strip()
            c.measure = str(c.group or "")


def _summed_across(grid, t, cols):
    """Three or more columns that most rows add up with one SUM hold the same kind of figure."""
    count = {}
    for r in t.rows:
        for c in cols:
            f = grid.formulas.get((r, c.c))
            if f and (m := re.fullmatch(r"=\s*SUM\(\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)\)", f)) \
                    and int(m[2]) == int(m[4]) == r and _col(m[3]) - _col(m[1]) >= 2:
                key = (_col(m[1]), _col(m[3]))
                count[key] = count.get(key, 0) + 1
    if not count:
        return []
    (a, b), n = max(count.items(), key=lambda x: x[1])
    inside = [c for c in cols if a <= c.c <= b]
    typed = sum(grid.typed(r, c.c) for r in t.rows for c in inside if (r, c.c) in grid.values)
    if any(re.search(r"\b(balance|opening|closing|brought|carried|b/?f|c/?f|start|end)\b", fold(c.head)) for c in inside):
        return []  # an opening balance and what happened to it: every column is a different thing
    ok = n >= 0.6 * len(t.rows) and len(inside) == b - a + 1 and all(c.head for c in inside) and typed
    return inside if ok else []


# ---------------------------------------------------------------- whole sheet


def _labels(grid, t):
    """The columns on the left that say what a row is."""
    out = []
    for col in t.columns:
        vals = [grid.values[r, col.c] for r in t.rows if (r, col.c) in grid.values]
        if vals and (_day(col.head) or _numbered(col.head) or parse_period(col.head) and sum(kind(v) == "n" for v in vals) > len(vals) / 2):
            break
        if not vals:
            if col.head and out:
                break
            continue
        words = sum(kind(v) in "td" for v in vals)
        typed = all(grid.typed(r, col.c) for r in t.rows[:5] if (r, col.c) in grid.values)
        codes = not out and all(kind(v) == "n" and float(v).is_integer() for v in vals) and len(set(vals)) == len(vals) and len(vals) >= 3 and typed
        if not out and not codes and typed and sum(kind(v) in "nt" for v in vals) == len(vals) >= 3 and len(set(vals)) >= 0.9 * len(vals):
            # Account numbers such as 706.1, with their names beside them, perhaps set in by a column or two.
            codes = sum(any(kind(grid.values.get((r, col.c + i), 0)) == "t" for i in (1, 2, 3)) for r in t.rows if (r, col.c) in grid.values) >= 0.8 * len(vals)
        if words <= 0.5 * len(vals) and not codes:
            break
        out.append(col.c)
    return out


def _drop_worked_out(grid, t):
    """Rows below a list that only sum it up another way, such as a block by team."""
    def own(r):
        return sum((r, c.c) in grid.values and grid.typed(r, c.c) for c in t.columns)

    counts = {r: own(r) for r in t.rows}
    if not counts or statistics.median(counts.values()) < 3 or not t.totals:
        return
    floor = max(t.totals)
    for r, n in counts.items():
        if r > floor and n <= 1 and any((r, c.c) in grid.formulas for c in t.columns):
            t.totals[r] = "calculated"
    t.rows = [r for r in t.rows if r not in t.totals]
    t.sections = {r: v for r, v in t.sections.items() if any(q > r for q in t.rows)}


def _doubt(grid, t):
    """Why this should not be treated as a table, or ""."""
    if not t.rows:
        return "a header with no rows under it"
    named = [c for c in t.columns if c.head]
    if len(named) < 0.5 * len(t.columns):
        return "most columns have no header"
    values = {c.c: [v for r in t.rows if (v := grid.values.get((r, c.c))) is not None] for c in t.columns}
    figures = [c for c in t.columns if values[c.c] and sum(kind(v) in "nb" for v in values[c.c]) > 0.5 * len(values[c.c])]
    if figures and not any(c.head for c in figures):
        return "the figures have no header"
    typed = [c for c in t.columns if any((r, c.c) in grid.values and grid.typed(r, c.c) for r in t.rows)]
    if sum(bool(c.head) for c in typed) <= 0.5 * len(typed) and len(typed) >= 4 and sum(bool(c.head) for c in figures) < 2:
        return "most columns have no header"
    if sum(kind(v) == "t" and fold(v) == fold(c.head) for c in named if kind(grid.values.get((t.head_end, c.c), 0)) == "t" for v in values[c.c]) >= 2:
        return "the first row is not a header, because its words come back in the rows below"
    mixed = seen = 0
    for c in t.columns:
        kinds = [kind(v) for r in t.rows if (v := grid.values.get((r, c.c))) is not None]
        if len(kinds) >= 4 and c.c not in t.labels:
            seen += 1
            mixed += max(kinds.count(k) for k in "ndtb") < 0.6 * len(kinds)
    if seen >= 2 and mixed > 0.5 * seen:
        return "columns mix words, dates and figures"
    if len(t.rows) == 1 and len(t.columns) <= 2 or not t.labels and not t.pivots and len(t.rows) < 3:
        return "too few rows and no labels"
    return ""


def find(grid: Grid, year=None):
    """(tables, pairs, reasons): reasons maps a row range that looked like a table to why it was not taken."""
    tables, boxes, doubts = [], [], []

    def free(r, c):
        return not any(r1 <= r <= r2 and c1 <= c <= c2 for r1, c1, r2, c2 in boxes)

    for r in grid.order:
        if len(grid.rows[r]) == 0 or not any(kind(v) in "tdn" for v in grid.rows[r].values()):
            continue
        todo = [(p, 0, 0) for p in _pieces(grid, r)]
        while todo:
            cols, low, high = todo.pop(0)
            cols = [c for c in cols if free(r, c)]
            if not cols:
                continue
            others = [c for c in grid.rows[r] if c not in cols]
            left = max([c for c in others if c < cols[0]] + [b[3] for b in boxes if b[0] <= r + 1 <= b[2] and b[3] < cols[0]],
                       default=0) + 1
            right = min([c for c in others if c > cols[-1]], default=cols[-1] + 40) - 1
            if high:
                left, right = max(left, low), min(right, high)
            elif len(split := _split_below(grid, r, cols, left, right)) > 1:
                todo = [([c for c in cols if a <= c <= b], a, b) for a, b in split if any(a <= c <= b for c in cols)] + todo
                continue
            if not _is_header(grid, r, cols, left, right):
                # Beside a wide header there may be a single label with a figure, such as Report date: 30 June.
                odd = next((i for i, c in enumerate(cols) if kind(grid.rows[r][c]) != "t"), 0)
                if odd < 6 or not _is_header(grid, r, cols[:odd - 1], left, cols[odd - 1] - 1):
                    continue
                cols, right = cols[:odd - 1], cols[odd - 1] - 1
            if len(cols) == 1 and any(len(p) > 2 and p[0] <= cols[0] <= p[-1] and _is_header(grid, q, p, left, right)
                                      for q, _ in grid.after(r, 3) if q - r <= 3 for p in _pieces(grid, q)):
                continue  # a remark above the real header
            first, last, heads, groups = _header(grid, r, cols, left, right)
            under = grid.after(last, 10, left, right)
            lead = []
            for c in range(left, min(heads)):
                vals = [q[c] for _, q in under if c in q]
                if sum(kind(v) in "td" for v in vals) >= 0.3 * len(under):
                    lead.append(c)
                elif len(vals) >= 3 and all(isinstance(v, int) for v in vals) and (lead or all(b - a == 1 for a, b in zip(vals, vals[1:]))):
                    lead.append(c)  # days 1, 2, 3 or account numbers, without a header
            trail = []
            for c in range(max(heads) + 1, right + 1):
                if not any(c in q for _, q in grid.after(last, 12, left, right)):
                    break
                trail.append(c)
            if len(trail) > 2:  # something else stands there, without a header of its own
                trail = []
            inner = [c for c in range(min(heads), max(heads)) if c not in heads and any(c in q for _, q in under)]
            run = next((c for c in inner if {c, c + 1, c + 2} <= set(inner)), None)
            if run and sum(h < run for h in heads) >= 2:  # three columns without a name: the table ends before them
                rest = [c for c in cols if c > run]
                todo += [(rest, 0, 0)] if rest and first == last else []
                heads, inner, trail = {c: h for c, h in heads.items() if c < run}, [c for c in inner if c < run], []
            t = Table(grid, first, last, [])
            for c in sorted({*lead, *heads, *inner, *trail}):
                head = heads.get(c, "")
                shown = head.strftime("%Y-%m-%d") if hasattr(head, "strftime") else str(head).strip()
                g = groups.get(c, "")
                t.columns.append(Column(c, re.sub(r"\s+", " ", shown),
                                        g.strftime("%Y-%m-%d") if hasattr(g, "strftime") else str(g).strip()))
            _body(grid, t, free)
            t.labels = _labels(grid, t)
            _drop_worked_out(grid, t)
            _pivot(grid, t, year)
            why = _doubt(grid, t)
            if why:
                if t.rows:
                    doubts.append((t.top, t.left, t.last, t.right, why))
                continue
            t.title = _title(grid, t, boxes)
            boxes.append((t.top, t.left, t.last, t.right))
            tables.append(t)
    doubts = [d for d in doubts if not any(b[0] <= d[2] and d[0] <= b[2] and b[1] <= d[3] and d[1] <= b[3] for b in boxes)]
    pairs, long = _pairs(grid, free), {}
    for p in pairs:
        long.setdefault((p.label_c, p.c), []).append(p)
    twice = {}
    for (a, b), run in long.items():
        for p in run:
            twice.setdefault(p.r, []).append((a, b))
    for (a, b), run in long.items():
        beside = sum(len(twice[p.r]) > 1 for p in run)
        again = len({fold(p.label) for p in run}) < 0.7 * len(run)
        if len(run) > 40 or len(run) >= 3 and (again or beside >= 3 and beside > 0.5 * len(run)):  # not rates with a name, but a list without a header
            pairs = [p for p in pairs if (p.label_c, p.c) != (a, b)]
            doubts.append((run[0].r, a, run[-1].r, b, "a list without a header"))
    return tables, pairs, doubts


def _title(grid, t, boxes):
    floor = max([b[2] for b in boxes if b[1] <= t.right and b[3] >= t.left], default=0)
    for r in reversed(grid.order[:grid.position(t.top - 1)]):
        if r <= floor or t.top - r > 6:
            break
        row = grid.rows[r]
        c = min(row)
        beside = next((v for k, v in sorted(row.items()) if k > c), "")
        if kind(row[c]) == "t" and kind(beside) == "t" and c <= t.right and len(row[c]) <= 90 and (c >= t.left - 1) and sum(
                kind(v) == "t" for v in row.values()) <= 2:
            title = row[c].strip()
            first = grid.rows.get(1, {}).get(c)
            return first.strip() if r == 2 and isinstance(first, str) else title
    return ""


def _pairs(grid, free):
    out = []
    for r in grid.order:
        row = {c: v for c, v in grid.rows[r].items() if free(r, c)}
        cols = sorted(row)
        used = -1
        for i, c in enumerate(cols):
            if i == 0 or kind(row[c]) not in "ndb":
                continue
            a = cols[i - 1]
            if a <= used or kind(row[a]) != "t" or len(row[a]) > 90 or c - a > 4:
                continue
            after = cols[i + 1] if i + 1 < len(cols) else None
            if after is not None and kind(row[after]) in "ndb":  # a row of figures is not a pair
                break
            note = row[after].strip() if after is not None and i + 2 == len(cols) and kind(row[after]) == "t" else ""
            out.append(Pair(grid, r, a, c, re.sub(r"\s+", " ", row[a]).strip().rstrip(":"), note, after if note else 0))
            used = c
    return out
