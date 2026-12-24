"""What a generated pipeline needs to run: sheets, the rules that fill them in, and Excel's functions."""
from __future__ import annotations

import bisect
import sys

from . import dates as _dates, functions as _functions, lookups as _lookups, words as _words
from .dates import *  # noqa: F403
from .functions import *  # noqa: F403
from .functions import hold, when  # noqa: F401
from .lookups import *  # noqa: F403
from .values import (BLANK, ERRORS, LAST_COL, LAST_ROW, ExcelError, Range, Text, Unsure, clean, compare, div, fail, finite,  # noqa: F401
                     join, kept, num, one, power, text, truth, unsure, whole)
from .words import *  # noqa: F403

sys.setrecursionlimit(max(sys.getrecursionlimit(), 6_000))

FUNCTIONS = {n for m in (_functions, _lookups, _words, _dates) for n, f in vars(m).items()
             if n.isupper() and n[0] != "_" and callable(f) and getattr(f, "__module__", "") == m.__name__}

_DEEPEST = 150  # cells waiting for one another before a calculation starts again from the innermost


class _TooDeep(Exception):
    """A calculation chain got long: finish this cell first, then start again from the top."""

    def __init__(self, place):
        super().__init__(place)
        self.place = place


RULES = []


def rule(book, sheet, area, grows=False):
    """Mark a function as the logic for an area: (first row, first col, last row, last col).

    With grows=True the area runs down as far as the sheet has data.
    """
    def keep(fn):
        RULES.append((book, sheet, area, grows, fn))
        return fn
    return keep


_TODO = object()  # a cell with logic that has not been worked out yet


class _Column:
    """One column, by row number from 1. `left` counts the cells still to work out.

    `odd` lists the rows without a number in the stretch of rows that has been looked at, `seen`.
    """
    __slots__ = ("vals", "left", "odd", "seen")

    def __init__(self, size, cells, logic):
        self.vals, self.odd, self.seen = [BLANK] * (size + 1), [], (0, 0)
        for r, v in cells:
            self.vals[r] = _start(v)
        self.left = 0
        for r in logic:
            if r <= size:
                self.vals[r] = _TODO
                self.left += 1


def _start(v):
    if isinstance(v, ExcelError):
        return v
    v = clean(v)
    if isinstance(v, str) and v in ERRORS:
        return ExcelError(str(v))
    return v


class Cells(dict):
    """The values of a sheet, {(row, col): value}, with what SUBTOTAL needs to know about it.

    A key whose value is None is a formula that has no saved result.
    """
    hidden = frozenset()  # hidden rows
    filtered = False      # a filter is switched on
    subtotals = {}        # (row, col) -> "pure", or "mixed" when the subtotal is part of a longer formula


class _Tab:
    """One sheet while it is being worked out."""

    def __init__(self, run, book, name, cells, logic):
        self.run, self.book, self.name, self.logic = run, book, name, logic
        self.hidden, self.filtered = getattr(cells, "hidden", ()), getattr(cells, "filtered", False)
        self.subtotals = getattr(cells, "subtotals", {})
        self.size, self.width = max((r for r, _ in cells), default=0), max((c for _, c in cells), default=0)
        self.raw, self.cols, self.far, self.arrays = {}, {}, {}, {}
        for (r, c), v in cells.items():
            if r > 0 and c > 0:
                self.raw.setdefault(c, []).append((r, v if v is not None else Unsure("a formula without a saved result")))
        self.view = _View(self)

    def column(self, c):
        col = self.cols.get(c)
        if col is None:
            col = self.cols[c] = _Column(self.size, self.raw.pop(c, ()), self.logic.get(c, ()))
        return col

    def value(self, r, c):
        """The value of a cell, worked out once. Errors are returned as ExcelError objects."""
        if r < 1 or c < 1 or r > LAST_ROW or c > LAST_COL:
            return ExcelError("#REF!")
        if r > self.size:
            v = self.far.get((r, c), _TODO if r in self.logic.get(c, ()) else BLANK)
        else:
            col = self.cols.get(c) or self.column(c)
            v = col.vals[r]
        return self.run.work_out(self, r, c) if v is _TODO else v

    def store(self, r, c, v, done=False):
        if r > self.size:
            self.far[r, c] = v
        else:
            col = self.column(c)
            col.vals[r] = v
            col.left -= done

    def read(self, r1, c1, h, w, tall):
        """The values of a block, column by column."""
        if h * w > 10_000_000:
            raise Unsure("a range of many millions of cells")
        out = []
        for c in range(c1, c1 + w):
            if (c > self.width and c not in self.logic) or r1 < 1 or c < 1:
                out.append([BLANK] * h if r1 > 0 and c > 0 else [ExcelError("#REF!")] * h)
                continue
            col = self.column(c)
            part = col.vals[r1:min(r1 + h, self.size + 1)]
            if col.left:
                for i, v in enumerate(part):
                    if v is _TODO:
                        part[i] = self.value(r1 + i, c)
            if len(part) < h:
                rows = range(r1 + len(part), r1 + h)
                part += [BLANK] * len(rows) if tall or c not in self.logic else [self.value(r, c) for r in rows]
            out.append(part)
        return out

    def plain(self, r1, c, h, tall):
        """The numbers in part of a column, or None when it cannot be answered quickly.

        Running totals and minimums over long lists read the same cells thousands of times, so the few cells that are not
        numbers are remembered and the rest is copied in one go.
        """
        if tall or r1 < 1 or r1 + h - 1 > self.size and c in self.logic:
            return None
        col, end, out = self.column(c), min(r1 + h, self.size + 1), []
        if end <= r1:
            return []
        if r1 < col.seen[0] or end > col.seen[1]:
            if col.left:
                for r in range(r1, end):
                    if col.vals[r] is _TODO:
                        self.value(r, c)
            first, last = col.seen  # only now, as working out those cells may have read this column too
            if end < first or r1 > last:
                first, last, col.odd = r1, r1, []
            low, high = ([r for r in part if type(col.vals[r]) is not float and type(col.vals[r]) is not int]
                         for part in (range(r1, first), range(last, end)))
            for r in low + high:
                if isinstance(col.vals[r], Unsure):  # perhaps only for now: it may be waiting for this very sum
                    col.seen, col.odd = (0, 0), []
                    raise col.vals[r].again()
            col.odd, col.seen = low + col.odd + high, (min(r1, first), max(end, last))
        for r in col.odd[bisect.bisect_left(col.odd, r1):bisect.bisect_left(col.odd, end)]:
            if isinstance(col.vals[r], ExcelError):
                raise col.vals[r].again()
            if r > r1:
                out += col.vals[r1:r]
            r1 = r + 1
        return out + col.vals[r1:end] if out else col.vals[r1:end]

    def block(self, r1, c1, r2, c2):
        """A range. r2=None, or the last row of a sheet, means as far down as there is data."""
        if c2 >= LAST_COL:
            c2 = max(self.width, c1)
        if r2 is None or r2 >= LAST_ROW:
            return Range(tab=self, at=(r1, c1), size=(max(self.size - r1 + 2, 1), c2 - c1 + 1), tall=True)
        return Range(tab=self, at=(r1, c1), size=(r2 - r1 + 1, c2 - c1 + 1))

    def subtotal_at(self, r, c):
        kind = self.subtotals.get((r, c))
        fn = None if kind else self.logic.get(c, {}).get(r)
        return kind or ("mixed" if fn and _names(fn.__code__) & {"SUBTOTAL", "AGGREGATE"} else None)


def _names(code):
    """Every name used in a piece of code, small functions inside it included."""
    return set(code.co_names).union(*(_names(k) for k in code.co_consts if hasattr(k, "co_names")))


class _View:
    """How a rule sees the workbooks: x(row, col), x.range(...)."""

    def __init__(self, tab):
        self.tab, self.run = tab, tab.run

    def _tab(self, sheet, book):
        return self.tab if sheet is None and book is None else self.run.tab(book or self.tab.book, sheet or self.tab.name)

    def __call__(self, r, c, sheet=None, book=None):
        v = (self.tab if sheet is None else self._tab(sheet, book)).value(r, c)
        if isinstance(v, ExcelError):
            raise v.again()
        return v

    def cell(self, r, c, sheet=None, book=None):
        """A cell as a range of one: SUM passes over text in a cell, but not over text typed in the formula."""
        return self._tab(sheet, book).block(r, c, r, c)

    def range(self, r1, c1, r2, c2, sheet=None, book=None):
        tab = self._tab(sheet, book)
        if r2 is not None and r2 < r1:
            r1, r2 = r2, r1
        if c2 < c1:
            c1, c2 = c2, c1
        key, kept = (tab, r1, c1, r2, c2), self.run.ranges
        got = kept.get(key)
        if got is None:
            # A range is kept once it is asked for twice, so a running total does not keep thousands of them.
            got = tab.block(r1, c1, r2, c2)
            if len(kept) > 2_000:
                kept.clear()
            kept[key] = got if key in kept else None
        return got

    def cross(self, r, c, r1, c1, r2, c2, sheet=None, book=None):
        """The cell of a range on the same row or column as the formula, which is what a range means where one value is needed."""
        return one(_crossing(self._tab(sheet, book).block(r1, c1, r2, c2), r, c))

    def block(self, r, c, down, right, height=1, width=1, sheet=None, book=None):
        r, c, height, width = r + whole(down), c + whole(right), whole(height), whole(width)
        if height == 0 or width == 0:
            fail("#REF!")
        if height < 0:  # Excel counts upwards
            r, height = r + height + 1, -height
        if width < 0:
            c, width = c + width + 1, -width
        if r < 1 or c < 1 or r + height - 1 > LAST_ROW or c + width - 1 > LAST_COL:
            fail("#REF!")
        return self._tab(sheet, book).block(r, c, r + height - 1, c + width - 1)

    def offset(self, *a, **where):
        got = self.block(*a, **where)
        return one(got.at(1, 1)) if got.h == got.w == 1 else got

    def indirect(self, address, area=False):
        """A reference written as text."""
        from .formula import Unsupported, parse
        try:
            tree = parse(text(address))
        except Unsupported:
            tree = ("",)
        if tree[0] not in {"ref", "range"}:
            unsure("a reference made of text that is not a cell address")
        _, book, sheet, (r1, c1, *_), (r2, c2, *_) = (*tree, tree[3])[:5]
        if book:
            unsure("a reference to another file made of text")
        got = self._tab(sheet, None).block(r1, c1, r2, c2)
        return one(got.at(1, 1)) if got.h == got.w == 1 and not area else got

    def array(self, area, value, grows=False):
        """An array formula: keep the whole result for the cells it fills and hand back the first value.

        `grows` marks the newer kind, which spills over as many cells as it needs.
        """
        r1, c1, r2, c2 = area
        got = value if isinstance(value, Range) else Range(cols=[[value]])
        if got.tall and (r1, c1) != (r2, c2) or grows and (got.h > r2 - r1 + 1 or got.w > c2 - c1 + 1):
            unsure("an array that needs more cells than it had when the file was saved")
        self.tab.arrays[r1, c1] = got, grows
        return one(got.at(1, 1))

    def part(self, r1, c1, r, c):
        """A cell filled by the array formula in (r1, c1)."""
        first = self.tab.value(r1, c1)
        if (r1, c1) not in self.tab.arrays:
            one(first)
            unsure("part of an array formula")
        got, grows = self.tab.arrays[r1, c1]
        i, j = r - r1 + 1, c - c1 + 1
        if not grows:  # the older kind repeats a single row or column, and shows #N/A beyond the result
            i, j = 1 if got.h == 1 else i, 1 if got.w == 1 else j
        if i > got.h or j > got.w:
            return "" if grows else fail("#N/A")
        return one(got.at(i, j))

    def spilled(self, r, c, sheet=None, book=None):
        """A1#: everything the array formula in A1 gives."""
        tab = self._tab(sheet, book)
        one(tab.value(r, c))
        return tab.arrays[r, c][0] if (r, c) in tab.arrays else unsure("the size of an array")


def _crossing(rng, r, c):
    if rng.h == rng.w == 1:
        return rng.at(1, 1)
    if rng.w == 1 and rng.r1 <= r and (rng.tall or r < rng.r1 + rng.h):
        return rng.at(r - rng.r1 + 1, 1)
    if rng.h == 1 and rng.c1 <= c < rng.c1 + rng.w:
        return rng.at(1, c - rng.c1 + 1)
    return ExcelError("#VALUE!")


def _finish(v, r, c):
    """A formula's result as a cell keeps it."""
    if type(v) is Range:
        v = one(_crossing(v, r, c) if v.tab else v.at(1, 1))
    if type(v) is float:
        return finite(v) + 0.0  # no minus zero
    if v is BLANK:
        return 0
    if isinstance(v, str):
        return Text(v) if len(v) <= 32_767 else fail("#VALUE!")
    return float(v) if type(v) is int and abs(v) > 2**53 else v


class Run:
    """Calculate one period. `sheets` is {(book, sheet): {(row, col): value}}, inputs included.

    Sheets and `logic` can be changed until the first value is asked for.
    """

    def __init__(self, sheets, rules):
        self.sheets, self.logic, self.ranges, self.depth, self.tabs = sheets, {}, {}, 0, None
        for book, sheet, (r1, c1, r2, c2), grows, fn in rules:
            cells = sheets.get((book, sheet))
            if cells is None:
                continue
            if grows:
                r2 = max((r for r, c in cells if not c1 <= c <= c2 and cells[r, c] not in (None, "")), default=0)
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    self.logic[book, sheet, r, c] = fn

    def tab(self, book, sheet):
        if self.tabs is None:
            logic = {}
            for (b, s, r, c), fn in self.logic.items():
                logic.setdefault((b, s), {}).setdefault(c, {})[r] = fn
            self.tabs = {(b, s.lower()): (b, s, cells, logic.get((b, s), {})) for (b, s), cells in self.sheets.items()}
            self.books = {b for b, _ in self.sheets}
        got = self.tabs.get((book, sheet.lower()))
        if got is None:
            fail("#REF!") if book in self.books else unsure("a file that is not here")
        if type(got) is tuple:
            got = self.tabs[book, sheet.lower()] = _Tab(self, *got)
        return got

    def value(self, book, sheet, r, c):
        """The value of a cell. Errors are returned as ExcelError objects."""
        try:
            return self.tab(book, sheet).value(r, c)
        except ExcelError as e:
            return e.again()

    def work_out(self, tab, r, c):
        if self.depth:
            return self._calculate(tab, r, c)
        waiting = [(tab, r, c)]
        while waiting:
            try:
                got = self._calculate(*waiting[-1])
                waiting.pop()
            except _TooDeep as e:
                if e.place in waiting:
                    e.place[0].store(*e.place[1:], Unsure("a formula that depends on itself"), done=True)
                else:
                    waiting.append(e.place)
        return got

    def _calculate(self, tab, r, c):
        known = tab.far.get((r, c), _TODO) if r > tab.size else tab.column(c).vals[r]
        if known is not _TODO:
            return known
        if self.depth >= _DEEPEST:
            raise _TooDeep((tab, r, c))
        tab.store(r, c, Unsure("a formula that depends on itself"))
        self.depth += 1
        try:
            v = _finish(tab.logic[c][r](tab.view, r, c), r, c)
        except ExcelError as e:
            v = e.again()
        except _TooDeep:
            tab.store(r, c, _TODO)
            raise
        except OverflowError:
            v = ExcelError("#NUM!")
        except Exception as e:  # our mistake or a formula Excel would refuse: no figure rather than a wrong one
            v = Unsure(f"{type(e).__name__}: {e}")
        finally:
            self.depth -= 1
        tab.store(r, c, v, done=True)
        return v
