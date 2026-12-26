"""Values as Excel sees them: blanks, text, errors, ranges, and how they combine."""
from __future__ import annotations

import datetime as dt
import functools
import itertools
import math
import re

LAST_ROW, LAST_COL = 1_048_576, 16_384
ERRORS = {"#DIV/0!", "#N/A", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"}


class ExcelError(Exception):
    """An Excel error value such as #DIV/0!."""

    def __init__(self, code):
        super().__init__(code)
        self.code = code

    def again(self):
        """A fresh copy to raise or store: one object raised twice would keep every past call in memory."""
        return ExcelError(self.code)


class Unsure(ExcelError):
    """We cannot tell what Excel would give here, so no figure is given. Nothing hides it, not even IFERROR."""

    def __init__(self, why):
        super().__init__("not known")
        self.why = why

    def again(self):
        return Unsure(self.why)


class _Blank(float):
    """An empty cell: 0 in sums, "" in text, equal to both."""

    def __eq__(self, other):
        return other == "" if isinstance(other, str) else float(self) == other

    def __ne__(self, other):
        return not self == other

    __hash__ = float.__hash__


class Text(str):
    """Text in a calculation. In arithmetic Excel reads it as a number or fails; Python would repeat or join it."""

    __hash__ = str.__hash__
    def __add__(self, o): return num(self) + num(o)
    def __radd__(self, o): return num(o) + num(self)
    def __sub__(self, o): return num(self) - num(o)
    def __rsub__(self, o): return num(o) - num(self)
    def __mul__(self, o): return num(self) * num(o)
    __rmul__ = __mul__
    def __neg__(self): return -num(self)


BLANK = _Blank(0.0)
EPOCH = dt.datetime(1899, 12, 30)


def clean(v):
    """A cell value as Excel's own calculation would see it. Dates become serial numbers."""
    if v is None:
        return BLANK
    if type(v) is float or type(v) is int:
        return v
    if isinstance(v, str):
        return Text(v)
    if isinstance(v, dt.datetime):
        serial = (v - EPOCH).total_seconds() / 86400
        return serial - 1 if 1 < serial < 61 else serial  # Excel believes 1900 was a leap year
    if isinstance(v, dt.timedelta):
        return v.total_seconds() / 86400
    if isinstance(v, dt.date):
        return float((dt.datetime(v.year, v.month, v.day) - EPOCH).days)
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400
    return v


def fail(code):
    raise ExcelError(code)


def unsure(why):
    raise Unsure(why)


def is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and v is not BLANK


# ---- text that is really a number or a date ----

_NUMBER = re.compile(r"\s*([-+]?(?:\d+|\d{1,3}(?:,\d{3})+)?(?:\.\d*)?(?:[eE][-+]?\d+)?)\s*(%?)\s*")
_MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split()
_MONTH = (r"(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)(?:(?<=jan)uary|(?<=feb)ruary|(?<=mar)ch|(?<=apr)il|(?<=jun)e"
          r"|(?<=jul)y|(?<=aug)ust|(?<=sep)tember|(?<=oct)ober|(?<=nov)ember|(?<=dec)ember)?")
_MONTH_LIKE = r"(?<![a-z])(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*(?![a-z])"
_TIME = re.compile(r"(?:^|(?<=\s))(\d{1,2}):(\d\d)(?::(\d\d(?:\.\d+)?))?\s*(am|pm)?$", re.I)


def text_number(s):
    """'1,200', '5%', '2025-03-01' or '12:30' as a number; None for plain text. Unsure when it depends on the country."""
    if not any(ch.isdigit() for ch in s):
        return None
    m = _NUMBER.fullmatch(s)
    if m:
        return float(m[1].replace(",", "")) / (100 if m[2] else 1)
    if re.search(r"[A-Za-z]", re.sub(rf"{_MONTH_LIKE}|\b(?:am|pm|a|p)\b", "", s, flags=re.I)):
        return None
    day, clock, t = s.strip(), 0, _TIME.search(s.strip())
    if t:
        h, minute, sec = int(t[1]), int(t[2]), float(t[3] or 0)
        if t[4]:
            h = h % 12 + (12 if t[4].lower() == "pm" else 0) if 1 <= h <= 12 else 99
        if h > 23 or minute > 59 or sec >= 60:
            raise Unsure(f"{s!r} as a time")
        clock, day = (h * 3600 + minute * 60 + sec) / 86400, day[:t.start()].strip()
        if not day:
            return clock
    y = mo = d = None
    if m := re.fullmatch(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", day):
        y, mo, d = map(int, m.groups())
    elif m := re.fullmatch(rf"(\d{{1,2}})[- ]?{_MONTH}[-, ]*(\d{{4}}|\d\d)", day, re.I):
        d, mo, y = int(m[1]), _MONTHS.index(m[2].lower()) + 1, int(m[3])
        y += 0 if len(m[3]) == 4 else 2000 if y < 30 else 1900
    elif m := re.fullmatch(rf"{_MONTH} (\d{{1,2}}), ?(\d{{4}})", day, re.I):
        mo, d, y = _MONTHS.index(m[1].lower()) + 1, int(m[2]), int(m[3])
    elif (m := re.fullmatch(r"(\d{1,2})[-/](\d{1,2})[-/](\d{4})", day)) and m[1] == m[2]:
        d, mo, y = map(int, m.groups())
    try:
        return clean(dt.datetime(y, mo, d)) + clock
    except (TypeError, ValueError):
        raise Unsure(f"{s!r} may be a number or a date, depending on the country") from None


def num(v):
    kind = type(v)
    if kind is float or kind is int:
        return v
    if isinstance(v, str):
        n = text_number(v)
        return fail("#VALUE!") if n is None else n
    return spread(num, v) if kind is Range else v


def text(v):
    if v is BLANK:
        return ""
    if isinstance(v, bool):
        return str(v).upper()
    if isinstance(v, (int, float)):
        if v and not 1e-4 <= abs(v) < 1e15:
            raise Unsure("how a very large or small number is written as text")
        return f"{v or 0:.15g}"
    return str(v)


def truth(v):
    if isinstance(v, str):
        return {"TRUE": True, "FALSE": False}.get(v.upper()) if v.upper() in {"TRUE", "FALSE"} else fail("#VALUE!")
    return bool(v.single() if isinstance(v, Range) else v)


# ---- arithmetic and comparison ----

def div(a, b):
    if type(a) is Range or type(b) is Range:
        return spread(div, a, b)
    a, b = num(a), num(b)
    return fail("#DIV/0!") if b == 0 else a / b


def power(a, b):
    if type(a) is Range or type(b) is Range:
        return spread(power, a, b)
    a, b = num(a), num(b)
    if a == 0 and b <= 0:
        fail("#DIV/0!" if b else "#NUM!")
    if a < 0 and b != int(b):
        raise Unsure("a fractional power of a negative number")
    try:
        return float(a) ** b
    except OverflowError:
        fail("#NUM!")


def join(a, b):
    if type(a) is Range or type(b) is Range:
        return spread(join, a, b)
    out = Text(text(a) + text(b))
    return out if len(out) <= 32767 else fail("#VALUE!")  # as Excel. Text that doubles itself would fill the memory


# Excel sorts signs before digits before letters, in this order, and passes over hyphens and apostrophes.
_ORDER = {ch: i for i, ch in enumerate(" _,;:!?.\"()[]{}@*/\\&#%`^+<=>|~$0123456789abcdefghijklmnopqrstuvwxyz")}


def text_key(s):
    """Sorting key for text. Compare two keys with `before`."""
    return [_ORDER.get(ch, 99 + ord(ch)) for ch in s.lower() if ch not in "-'"]


def _below(a, b):
    """Is text a before text b? They are known to differ."""
    ka, kb = text_key(a), text_key(b)
    if ka == kb or max(ka + kb, default=0) > 99:
        i = next((i for i, (p, q) in enumerate(zip(ka, kb)) if p != q), None)
        if i is None and len(ka) == len(kb) or i is not None and max(ka[i], kb[i]) > 99:
            raise Unsure("the order of names with accents or hyphens")
    return ka < kb


def rank(v):
    return 2 if isinstance(v, bool) else 1 if isinstance(v, str) else 0


def order(a, b):
    """-1, 0 or 1. Numbers come before text, text before TRUE and FALSE."""
    ra, rb = rank(a), rank(b)
    if ra != rb:
        return -1 if ra < rb else 1
    if ra == 1:
        a, b = a.lower(), b.lower()
        return 0 if a == b else -1 if _below(a, b) else 1
    if a == b or abs(a - b) < 1e-14 * abs(a) and f"{a:.15g}" == f"{b:.15g}":  # Excel compares 15 digits
        return 0
    return -1 if a < b else 1


TESTS = {"=": lambda o: o == 0, "<>": lambda o: o != 0, "<": lambda o: o < 0, ">": lambda o: o > 0,
          "<=": lambda o: o <= 0, ">=": lambda o: o >= 0}


def compare(a, op, b):
    if type(a) is Range or type(b) is Range:
        return spread(lambda p, q: compare(p, op, q), a, b)
    if a is BLANK:
        a = "" if isinstance(b, str) else False if isinstance(b, bool) else a
    if b is BLANK:
        b = "" if isinstance(a, str) else False if isinstance(a, bool) else b
    if op == "=" and rank(a) == rank(b) == 1:
        return a.lower() == b.lower()
    if op == "<>" and rank(a) == rank(b) == 1:
        return a.lower() != b.lower()
    return TESTS[op](order(a, b))


# ---- ranges ----

class Range:
    """A block of values, read from the sheet only when something needs them.

    A whole column is `tall`: its last row stands for every row below the data.
    """
    __slots__ = ("h", "w", "tab", "r1", "c1", "tall", "_cols", "memo")

    def __init__(self, rows=None, cols=None, tab=None, at=None, size=None, tall=False):
        if rows is not None:
            cols = [list(c) for c in zip(*rows)]
        self._cols, self.tab, self.tall, self.memo = cols, tab, tall, {}
        self.r1, self.c1 = at or (None, None)
        self.h, self.w = size or (len(cols[0]), len(cols))

    @property
    def cols(self):
        if self._cols is None:
            self._cols = self.tab.read(self.r1, self.c1, self.h, self.w, self.tall)
        return self._cols

    @property
    def rows(self):
        return list(zip(*self.cols))

    @property
    def flat(self):
        """Every value, row by row."""
        if "flat" not in self.memo:
            c = self.cols
            self.memo["flat"] = c[0] if self.w == 1 else [x[0] for x in c] if self.h == 1 else list(itertools.chain(*zip(*c)))
        return self.memo["flat"]

    def cells(self):
        """Every value, row by row. An error inside is raised when it is reached."""
        for v in self.flat:
            if isinstance(v, ExcelError):
                raise v.again()
            yield v

    def at(self, i, j):
        """The value in row i, column j, counted from 1. Reads only that cell."""
        if self.tall and i >= self.h:
            i = self.h
        if self._cols is None and not (self.tall and i == self.h):
            return self.tab.value(self.r1 + i - 1, self.c1 + j - 1)
        return self.cols[j - 1][i - 1]

    def part(self, i, j, h, w):
        """A smaller block: h rows and w columns from row i, column j."""
        at = (self.r1 + i - 1, self.c1 + j - 1) if self.tab else None
        whole = self.tall and i + h - 1 == self.h
        cols = None if self._cols is None else [c[i - 1:i - 1 + h] for c in self._cols[j - 1:j - 1 + w]]
        return Range(cols=cols, tab=self.tab, at=at, size=(h, w), tall=whole)

    def column(self, j):
        if j not in self.memo:
            self.memo[j] = self if self.w == 1 else self.part(1, j, self.h, 1)
        return self.memo[j]

    def row(self, i):
        return self if self.h == 1 else self.part(i, 1, 1, self.w)

    @property
    def below(self):
        """How many rows of the sheet a tall block stands for but does not hold."""
        return LAST_ROW - (self.r1 or 1) + 1 - self.h if self.tall else 0

    def single(self):
        if self.h != 1 or self.w != 1:
            raise Unsure("a block of cells where one value is needed")
        return one(self.at(1, 1))

    def numbers(self, zeros=False):
        """The numbers in it, as SUM sees them: no text, no TRUE or FALSE, no blanks."""
        if "numbers" not in self.memo:
            quick = self.tab.plain(self.r1, self.c1, self.h, self.tall) if self._cols is None and self.w == 1 and self.tab else None
            if quick is not None:
                self.memo["numbers"] = quick
            else:
                out = []
                for v in self.flat:
                    if type(v) is float or type(v) is int:
                        out.append(v)
                    elif isinstance(v, ExcelError):
                        raise v.again()
                self.memo["numbers"] = out
        if self.tall and any(is_number(c[-1]) and not (zeros and c[-1] == 0) for c in self.cols):
            raise Unsure("a sum over every row of a sheet")
        return self.memo["numbers"]

    def __add__(self, o): return spread(lambda a, b: num(a) + num(b), self, o)
    def __radd__(self, o): return spread(lambda a, b: num(a) + num(b), o, self)
    def __sub__(self, o): return spread(lambda a, b: num(a) - num(b), self, o)
    def __rsub__(self, o): return spread(lambda a, b: num(a) - num(b), o, self)
    def __mul__(self, o): return spread(lambda a, b: num(a) * num(b), self, o)
    def __rmul__(self, o): return spread(lambda a, b: num(a) * num(b), o, self)
    def __neg__(self): return spread(lambda a: -num(a), self)


def takes(*spots):
    """Mark the positions that take one value, for functions that do not work cell by cell."""
    def wrap(fn):
        fn.single = lambda i: i in spots
        return fn
    return wrap


NO_MATCH = ExcelError("#N/A")


def one(v):
    """A value read from a cell: an error is raised."""
    if isinstance(v, ExcelError):
        raise v.again()
    return v


def _lane(a, j, h, tall):
    """Column j of a value stretched to h rows, as Excel lines up arrays of different sizes."""
    if type(a) is not Range:
        return itertools.repeat(a, h)
    if a.w > 1 and j >= a.w:
        return itertools.repeat(NO_MATCH, h)
    col = a.cols[0 if a.w == 1 else j]
    if a.h == 1:
        return itertools.repeat(col[0], h)
    if len(col) < h:
        if tall and not a.tall:
            raise Unsure("a whole column combined with a shorter range")
        extra = h - len(col)
        col = col + ([col[-1] + k for k in range(1, extra + 1)] if "counts" in a.memo else [col[-1] if a.tall else NO_MATCH] * extra)
    return col


def spread(fn, *args, errors=False):
    """Apply fn cell by cell across ranges and single values. With errors=True, fn is handed error values too."""
    blocks = [a for a in args if type(a) is Range]
    h, w, tall = max(a.h for a in blocks), max(a.w for a in blocks), any(a.tall for a in blocks)

    def cell(*vs):
        for v in vs:
            if isinstance(v, ExcelError):
                if isinstance(v, Unsure):
                    raise v.again()
                if not errors:
                    return v
        try:
            return fn(*vs)
        except Unsure:
            raise
        except ExcelError as e:
            return e.again()

    cols = [list(map(cell, *(_lane(a, j, h, tall) for a in args))) for j in range(w)]
    home = next((a for a in blocks if a.tab and (a.h, a.w) == (h, w)), None)
    return Range(cols=cols, tab=home and home.tab, at=home and (home.r1, home.c1), tall=tall)


def each(*spots, errors=False):
    """Mark a function as working on single values, at every position or only at `spots`. Given a range there, it is
    applied cell by cell. `spots` may also be one function: position -> True or False. With errors=True it is
    handed error values too.
    """
    single = spots[0] if spots and callable(spots[0]) else (lambda i: i in spots) if spots else (lambda i: True)

    def wrap(fn):
        @functools.wraps(fn)
        def run(*args, **more):
            for a in args:
                if type(a) is Range:
                    at = [i for i, x in enumerate(args) if type(x) is Range and single(i)]
                    if at:
                        def go(*vs):
                            full = list(args)
                            for i, v in zip(at, vs):
                                full[i] = v
                            return one_cell(run(*full, **more))
                        return spread(go, *(args[i] for i in at), errors=errors)
                    break
            v = fn(*args, **more)
            return Text(v) if type(v) is str else v
        run.single = single
        return run
    return wrap


def kept(part):
    """The value of part(), an Excel error included."""
    try:
        return part()
    except Unsure:
        raise
    except ExcelError as e:
        return e.again()


def one_cell(v):
    """An array inside an array: Excel keeps the first value."""
    return one(v.at(1, 1)) if type(v) is Range else v


def finite(v):
    return fail("#NUM!") if isinstance(v, float) and not math.isfinite(v) else v


def area(v):
    """A single value where a range is expected counts as a range of one."""
    return v if isinstance(v, Range) else Range(cols=[[v]])


def whole(v):
    return math.trunc(num(v))


def close(n):
    """A number to 15 digits, which hides binary dust as Excel does."""
    return float(f"{n:.15g}")
