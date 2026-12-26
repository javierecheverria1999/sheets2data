"""Excel's functions that find things: adding up by condition, lookups, and arrays that spill."""
from __future__ import annotations

import math
import re
from functools import cmp_to_key

from .functions import AVERAGE, MAX, MIN, SUM, numbers, same_shape
from .values import (BLANK, ERRORS, LAST_COL, LAST_ROW, TESTS, ExcelError, Range, Unsure, area, close, each, fail,
                     is_number, num, one, order, rank, takes, text, text_number, truth, unsure, whole)


# ---- conditions such as ">=10" or "North*" ----

def wild(s):
    """A pattern for text with * ? or ~, or None when it holds none of them."""
    if not re.search(r"[*?~]", s):
        return None
    parts = [""]
    for plain, star, one_letter, other in re.findall(r"~([*?~])|(\*)|(\?)|(.)", s, flags=re.S):
        if star:
            parts.append("")
        else:
            parts[-1] += "." if one_letter else re.escape(plain or other)
    # Each part is looked for once, after the one before it. Trying every combination of many stars could take for ever.
    first, middle, last = parts[0], parts[1:-1], parts[1:][-1:]
    out = first + "".join(f"(?=(?P<p{i}>.*?{p}))(?P=p{i})" for i, p in enumerate(middle)) + "".join(".*" + p for p in last)
    return re.compile(out, re.I | re.S)


def _index(rng):
    """Where each value sits, so that thousands of lookups do not each read the whole column."""
    if "index" not in rng.memo:
        found = {}
        for i, v in enumerate(rng.flat):
            if isinstance(v, str):
                k = "text", v.lower()
            elif isinstance(v, ExcelError):
                k = "error", (one(v) if isinstance(v, Unsure) else v.code)
            elif v is BLANK:
                k = "blank", None
            else:
                k = ("bool", v) if isinstance(v, bool) else ("number", close(v))
            found.setdefault(k, []).append(i)
        rng.memo["index"] = found
    return rng.memo["index"]


def _typed_numbers(rng):
    """Text that reads as a number, as COUNTIF and SUMIF treat "5" and 5 alike; and text that may be a date or a number."""
    if "typed" not in rng.memo:
        found, unclear = rng.memo["typed"] = [], []
        for (kind, s), at in _index(rng).items():
            if kind == "text" and s.strip()[:1] in set("0123456789+-."):
                try:
                    found.append((at, text_number(s)))
                except Unsure:
                    unclear.append(s)
    return rng.memo["typed"]


def _loose(s):
    """3/01/21 and 3-1-21 are the same day."""
    return re.sub(r"[-/. ]+0*", "-", s.lower())


def _equal(rng, want):
    """Positions in a range equal to a condition."""
    at = _index(rng)
    if isinstance(want, bool):
        return set(at.get(("bool", want), ()))
    same, target = set(), want
    if isinstance(want, str):
        if want in ERRORS:
            return set(at.get(("error", want), ()))
        same = set(at.get(("text", want.lower()), ()))
        if want.upper() in {"TRUE", "FALSE"}:
            return unsure("TRUE as text") if same else set(at.get(("bool", want.upper() == "TRUE"), ()))
        pattern = wild(want)
        if pattern:
            return {i for i, v in enumerate(rng.flat) if isinstance(v, str) and pattern.fullmatch(v)}
        try:
            target = text_number(want)
        except Unsure:
            if any(kind == "number" for kind, _ in at) or any(_loose(s) == _loose(want) and s != want.lower() for s in _typed_numbers(rng)[1]):
                raise
            return same
        if target is None:
            return same
    typed, unclear = _typed_numbers(rng)
    # Dates are large numbers and times are below 1, so "3-1-21" cannot be 5 but it may be 44256.
    if doubt := [s for s in unclear if s != want and (target >= 3_000 or ":" in s)]:
        unsure(f"{doubt[0]!r} may be the date or number looked for")
    same.update(at.get(("number", close(target)), ()))
    return same.union(*(p for p, n in typed if n == target))


def _hits(rng, crit):
    """Positions in a range that meet a condition such as "x", 5 or ">=10"."""
    if isinstance(crit, Range):
        crit = crit.single()
    if isinstance(crit, ExcelError):
        crit = one(crit) if isinstance(crit, Unsure) else crit.code
    key = "hits", type(crit).__name__, crit is BLANK, crit
    if key in rng.memo:
        return rng.memo[key]
    op, want = re.fullmatch(r"(<=|>=|<>|<|>|=)?(.*)", crit, re.S).groups() if isinstance(crit, str) else ("=", 0 if crit is BLANK else crit)
    everything = range(len(rng.flat))
    if isinstance(want, str) and want == "":
        if op not in {None, "=", "<>"}:
            unsure(f"the condition {crit!r}")
        out = set(_index(rng).get(("blank", None), ()))
        out = out.union(_index(rng).get(("text", ""), ())) if op is None else out if op == "=" else set(everything) - out
    elif op in {None, "=", "<>"}:
        out = _equal(rng, want)
        out = set(everything) - out if op == "<>" else out
    else:
        _index(rng)  # notices values that are not known
        target, test = text_number(want), TESTS[op]
        if target is None:
            out = {i for i, v in enumerate(rng.flat) if isinstance(v, str) and v and test(order(v, want))}
        else:
            out = {i for i, v in enumerate(rng.flat) if (type(v) is float or type(v) is int) and test(order(v, target))}
    rng.memo[key] = out
    return out


def _select(pairs, target=None):
    """(positions that meet every condition, how many more empty rows below the data do too)."""
    tests = [area(p) for p in pairs[::2]]
    blocks = same_shape(tests + ([target] if target else []))
    met = [_hits(r, c) for r, c in zip(tests, pairs[1::2])]
    if not blocks[0].tall:
        return sorted(set.intersection(*met)), 0
    # Whole columns: the last row of each stands for every empty row below it.
    w, longest = blocks[0].w, max(b.h for b in blocks)
    for n, b in enumerate(tests):
        for j in range(w):
            if b.h < longest and (b.h - 1) * w + j in met[n]:
                met[n] = met[n] | {i * w + j for i in range(b.h, longest)}
    hits = set.intersection(*met)
    below = {i for i in hits if i >= (longest - 1) * w}
    return sorted(hits - below), len(below) * (max(b.below for b in blocks if b.h == longest) + 1)


def _picked(target, pairs):
    target = area(target)
    hits, _ = _select(pairs, target)
    flat = target.flat
    return Range(cols=[[flat[i] for i in hits if i < len(flat)] or [BLANK]])


@each(lambda i: i % 2 == 1, errors=True)
def COUNTIFS(*pairs):
    hits, below = _select(pairs)
    return len(hits) + below


def _conditions(i): return i > 0 and i % 2 == 0
@each(1, errors=True)
def COUNTIF(rng, crit): return COUNTIFS(rng, crit)
@each(_conditions, errors=True)
def SUMIFS(target, *pairs): return SUM(_picked(target, pairs))
@each(_conditions, errors=True)
def AVERAGEIFS(target, *pairs): return AVERAGE(_picked(target, pairs))
@each(_conditions, errors=True)
def MAXIFS(target, *pairs): return MAX(_picked(target, pairs))
@each(_conditions, errors=True)
def MINIFS(target, *pairs): return MIN(_picked(target, pairs))


def _beside(rng, target):
    """SUMIF adds the block that starts at the target's first cell and has the shape of the tested one."""
    rng = area(rng)
    if target is None or target is BLANK:
        return rng
    target = area(target)
    if (target.h, target.w, target.tall) == (rng.h, rng.w, rng.tall):
        return target
    if target.tab is None:
        unsure("SUMIF over blocks of different sizes")
    return target.tab.block(target.r1, target.c1, None if rng.tall else target.r1 + rng.h - 1, target.c1 + rng.w - 1)


@each(1, errors=True)
def SUMIF(rng, crit, target=None): return SUMIFS(_beside(rng, target), rng, crit)
@each(1, errors=True)
def AVERAGEIF(rng, crit, target=None): return AVERAGEIFS(_beside(rng, target), rng, crit)


# ---- lookups ----

def _line(rng):
    rng = area(rng)
    return rng if rng.h == 1 or rng.w == 1 else fail("#N/A")


def _exact(what, rng, patterns):
    """Positions of a value. Unlike COUNTIF, "5" and 5 are different here."""
    if isinstance(what, str):
        pattern = wild(what) if patterns else None
        if pattern:
            return [i for i, v in enumerate(rng.flat) if isinstance(v, str) and pattern.fullmatch(v)]
        return _index(rng).get(("text", what.lower()), [])
    return _index(rng).get(("bool", what) if isinstance(what, bool) else ("number", close(what)), [])


def _sorted(vals, way):
    return all(order(a, b) != way for a, b in zip(vals, vals[1:]))


def _alike(rng, what):
    """(positions, values, whether they rise all the way) of the values of the same kind as `what`."""
    key = "alike", rank(what)
    if key not in rng.memo:
        _index(rng)
        at = [i for i, v in enumerate(rng.flat) if v is not BLANK and not isinstance(v, ExcelError) and rank(v) == key[1]]
        vals = [rng.flat[i] for i in at]
        rng.memo[key] = at, vals, _sorted(vals, 1)
    return rng.memo[key]


def _nearest(what, rng):
    """Excel's approximate match: the last value not above `what` in a sorted list."""
    what = 0 if what is BLANK else what
    at, vals, rising = _alike(rng, what)
    if not at:
        fail("#N/A")
    ends = {_halving(vals, what, up) for up in ((0,) if rising else (0, 1))}
    if len(ends) > 1:
        unsure("an approximate lookup in a list that is not sorted")
    end = ends.pop()
    return at[end - 1] if end else fail("#N/A")


def _halving(vals, what, up):
    """How many values lie below the place where a search by halving ends.

    Excel searches this way even when the list is not sorted. Which of two middle values it takes is not documented, so an
    answer counts only when both choices lead to it.
    """
    low, high = 0, len(vals)
    while low < high:
        mid = min((low + high - 1 + up) // 2, high - 1)
        low, high = (mid + 1, high) if order(vals[mid], what) <= 0 else (low, mid)
    return low


@each(0, 2)
def MATCH(what, rng, kind=1):
    rng, kind, what = _line(rng), num(kind), 0 if what is BLANK else what
    if kind == 0:
        return (_exact(what, rng, True) or fail("#N/A"))[0] + 1
    if kind > 0:
        return _nearest(what, rng) + 1
    at, vals, _ = _alike(rng, what)
    if not _sorted(vals, -1):
        unsure("an approximate lookup in a list that is not sorted")
    return ([i for i, v in zip(at, vals) if order(v, what) >= 0] or fail("#N/A"))[-1] + 1


@each(0, 2, 3)
def XMATCH(what, rng, mode=0, search=1):
    rng, mode, search = _line(rng), whole(mode), whole(search)
    if mode not in {0, -1, 1, 2} or search not in {1, -1, 2, -2}:
        fail("#VALUE!")
    if what is BLANK:
        unsure("looking for an empty cell")
    if abs(search) == 2:
        _, vals, _ = _alike(rng, what)
        if len({str(v).lower() for v in vals}) < len(vals) or not _sorted(vals, 1 if search == 2 else -1):
            unsure("a fast lookup in a list that is not sorted")
    hits = _exact(what, rng, mode == 2)
    if not hits and mode in {-1, 1}:
        at, vals, _ = _alike(rng, what)
        near, best = [(v, i) for v, i in zip(vals, at) if order(v, what) == mode], None
        for v, _ in near:
            best = v if best is None or order(v, best) == -mode else best
        hits = [i for v, i in near if order(v, best) == 0]
    return hits[0 if search > 0 else -1] + 1 if hits else fail("#N/A")


@each(0, 3, 4, 5)
def XLOOKUP(what, look, ret, missing=None, mode=0, search=1, area_=False):
    look, ret = _line(look), area(ret)
    if (look.tall != ret.tall or not look.tall and look.h != ret.h) if look.w == 1 else look.w != ret.w:
        fail("#VALUE!")
    try:
        i = XMATCH(what, look, mode, search)
    except Unsure:
        raise
    except ExcelError:
        if missing is None or missing is BLANK:
            raise
        return missing
    return INDEX(ret, i, 0, area_=area_) if look.w == 1 else INDEX(ret, 0, i, area_=area_)


@each(1, 2)
def INDEX(rng, row, col=None, area_=False):
    """With area_=True a single cell comes back as an area of one, so that COUNTA can see it is empty."""
    rng, row = area(rng), whole(row)
    if col is None:
        row, col = (1, row) if rng.h == 1 and rng.w > 1 else (row, 0)
    col = whole(col)
    if row < 0 or col < 0:
        fail("#VALUE!")
    if row > (LAST_ROW if rng.tall else rng.h) or col > rng.w:
        fail("#REF!")
    if (row or rng.h == 1) and (col or rng.w == 1):
        return rng.part(row or 1, col or 1, 1, 1) if area_ else one(rng.at(row or 1, col or 1))
    return rng.row(min(row, rng.h)) if row else rng.column(col) if col else rng


@each(0, 2, 3)
def VLOOKUP(what, table, col, approx=True):
    table, col = area(table), whole(col)
    if not 1 <= col <= table.w:
        fail("#VALUE!" if col < 1 else "#REF!")
    return one(table.at(MATCH(what, table.column(1), 1 if truth(approx) else 0), col))


@each(0, 2, 3)
def HLOOKUP(what, table, row, approx=True):
    table, row = area(table), whole(row)
    if not 1 <= row <= table.h:
        fail("#VALUE!" if row < 1 else "#REF!")
    return one(table.at(row, MATCH(what, table.row(1), 1 if truth(approx) else 0)))


@each(0)
def LOOKUP(what, look, ret=None):
    look = area(look)
    if ret is None and look.h > 1 and look.w > 1:
        look, ret = (look.row(1), look.row(look.h)) if look.w > look.h else (look.column(1), look.column(look.w))
    i, ret = _nearest(what, _line(look)), look if ret is None else _line(ret)
    if i >= len(ret.flat):
        unsure("LOOKUP with lists of different lengths")
    return one(ret.flat[i])


@each()
def ADDRESS(row, col, kind=1, a1=True, sheet=None):
    from openpyxl.utils import get_column_letter
    row, col, kind = whole(row), whole(col), whole(kind)
    if not (1 <= row <= LAST_ROW and 1 <= col <= LAST_COL and 1 <= kind <= 4):
        fail("#VALUE!")
    if not truth(a1) or sheet is not None:
        unsure("this kind of ADDRESS")
    return f"{'$' if kind in {1, 3} else ''}{get_column_letter(col)}{'$' if kind in {1, 2} else ''}{row}"


def ROWS(rng): return LAST_ROW if area(rng).tall else area(rng).h
def COLUMNS(rng): return area(rng).w


def ROW(rng):
    if not isinstance(rng, Range) or rng.tab is None:
        unsure("the row of a calculated value")
    if rng.h == 1:
        return rng.r1
    out = Range(cols=[[rng.r1 + i for i in range(rng.h)]], tall=rng.tall)
    out.memo["counts"] = True  # stretched further, it goes on counting
    return out


def COLUMN(rng):
    if not isinstance(rng, Range) or rng.tab is None:
        unsure("the column of a calculated value")
    return rng.c1 if rng.w == 1 else Range(rows=[[rng.c1 + i for i in range(rng.w)]])


# ---- arrays that spill ----

def _fixed(rng):
    rng = area(rng)
    return rng.part(1, 1, rng.h - 1, rng.w) if rng.tall and rng.h > 1 else rng


def TRANSPOSE(rng): return Range(rows=_fixed(rng).cols)


@takes(1, 2)
def UNIQUE(rng, across=False, once=False):
    rng = area(rng)
    if truth(across):
        unsure("UNIQUE by column")
    seen, first = {}, []
    for row in rng.rows:
        k = tuple(None if v is BLANK else (rank(one(v)), v.lower() if isinstance(v, str) else v) for v in row)
        if k not in seen:
            first.append((k, row))
        seen[k] = seen.get(k, 0) + 1
    rows = [row for k, row in first if not truth(once) or seen[k] == 1]
    return Range(rows=rows) if rows else fail("#CALC!")


@takes(2)
def FILTER(rng, keep, none=None):
    rng, keep = area(rng), area(keep)
    rows = keep.w == 1 and (keep.h == rng.h or keep.tall and rng.tall)
    if not rows and not (keep.h == 1 and keep.w == rng.w):
        fail("#VALUE!")
    lines, chosen = rng.rows if rows else rng.cols, [bool(num(one(v))) for v in keep.flat]
    if rows and keep.tall and chosen[-1]:
        unsure("FILTER over whole columns")
    got = [line for line, yes in zip(lines, chosen) if yes]
    if not got:
        return fail("#CALC!") if none is None else none
    return Range(rows=got) if rows else Range(cols=[list(c) for c in got])


def _arrange(rows, keys, ways):
    """Rows put in order by columns of keys."""
    ranks = [[2 if isinstance(v, ExcelError) else 1 for v in k] for k in keys]  # errors come after everything else
    if any(isinstance(v, Unsure) for k in keys for v in k):
        unsure("the order of values that are not known")
    if len(rows) > 1 and any(v is BLANK for k in keys for v in k):
        unsure("the place of empty cells in a sorted list")  # saved results of real files do not agree
    def by(a, b):
        for k, rank_, way in zip(keys, ranks, ways):
            o = (rank_[a] - rank_[b] if 2 in (rank_[a], rank_[b]) else order(k[a], k[b])) * way
            if o:
                return o
        return 0
    return Range(rows=[rows[i] for i in sorted(range(len(rows)), key=cmp_to_key(by))])


def _way(v):
    v = 1 if v is BLANK else whole(v)
    return v if v in {1, -1} else fail("#VALUE!")


@takes(1, 2, 3)
def SORT(rng, by=1, way=1, across=False):
    rng = _fixed(rng)
    if truth(across) or isinstance(by, Range) or isinstance(way, Range):
        unsure("SORT by several columns")
    by = 1 if by is BLANK else whole(by)
    return _arrange(rng.rows, [rng.cols[by - 1]], [_way(way)]) if 1 <= by <= rng.w else fail("#VALUE!")


def SORTBY(rng, *by):
    rng, keys = _fixed(rng), [_fixed(k) for k in by[::2]]
    if any(k.w != 1 or k.h != rng.h for k in keys):
        fail("#VALUE!")
    return _arrange(rng.rows, [k.flat for k in keys], [_way(w) for w in by[1::2]] + [1])


@takes(0, 1, 2, 3)
def SEQUENCE(rows, cols=1, start=1, step=1):
    h, w = whole(rows), 1 if cols is BLANK else whole(cols)
    start, step = 1 if start is BLANK else num(start), 1 if step is BLANK else num(step)
    if h < 1 or w < 1:
        fail("#CALC!" if h == 0 or w == 0 else "#VALUE!")
    if h * w > LAST_ROW:
        unsure("a very long SEQUENCE")
    return Range(rows=[[start + step * (i * w + j) for j in range(w)] for i in range(h)])


def _end(rng, rows, cols, take):
    rng = _fixed(rng)

    def cut(n, size):
        if n is None or n is BLANK:
            return 0, size
        n = whole(n)
        a, z = ((0, n) if n >= 0 else (size + n, size)) if take else ((n, size) if n >= 0 else (0, size + n))
        a, z = max(a, 0), min(z, size)
        return (a, z) if a < z else fail("#CALC!")
    (a, z), (p, q) = cut(rows, rng.h), cut(cols, rng.w)
    return Range(cols=[c[a:z] for c in rng.cols[p:q]])


@takes(1, 2)
def TAKE(rng, rows, cols=None): return _end(rng, rows, cols, True)
@takes(1, 2)
def DROP(rng, rows, cols=None): return _end(rng, rows, cols, False)


def _pick(n, size):
    n = whole(n)
    return n - 1 if 1 <= n <= size else size + n if -size <= n < 0 else fail("#VALUE!")


def CHOOSECOLS(rng, *which): return Range(cols=[_fixed(rng).cols[_pick(k, rng.w)] for k in numbers(which)])
def CHOOSEROWS(rng, *which): return Range(rows=[_fixed(rng).rows[_pick(k, _fixed(rng).h)] for k in numbers(which)])


def VSTACK(*blocks):
    blocks = [_fixed(b) for b in blocks]
    w = max(b.w for b in blocks)
    return Range(rows=[list(r) + [ExcelError("#N/A")] * (w - b.w) for b in blocks for r in b.rows])


def HSTACK(*blocks):
    blocks = [_fixed(b) for b in blocks]
    h = max(b.h for b in blocks)
    return Range(cols=[list(c) + [ExcelError("#N/A")] * (h - b.h) for b in blocks for c in b.cols])


def MMULT(a, b):
    a, b = area(a), area(b)
    if a.w != b.h or not all(is_number(v) for v in a.flat + b.flat):
        fail("#VALUE!")
    return Range(rows=[[math.fsum(x * y for x, y in zip(r, c)) for c in b.cols] for r in a.rows])
