"""Excel's functions in plain Python, by their Excel names: conditions, totals and arithmetic.

`@each(...)` marks the positions that take one value; given a range there, Excel and this file work cell by cell.
The other positions take ranges as they are. A function that cannot be sure of Excel's answer calls `unsure`.
"""
from __future__ import annotations

import bisect
import math

from .values import (BLANK, ExcelError, Range, Unsure, area, close, compare, div, each, fail, is_number, num, one, power,
                     spread, takes, text_number, truth, unsure, whole)


def numbers(args, zeros=False):
    """The numbers in a list of arguments. Text inside a range is passed over; text typed as an argument must be a number."""
    out = []
    for a in args:
        if isinstance(a, Range):
            out += a.numbers(zeros)
        elif a is not BLANK:
            out.append(num(a))
    return out


def _some(args, count):
    v = numbers(args)
    return v if len(v) >= count else fail("#DIV/0!")


# ---- conditions ----

def when(test, yes, no):
    """IF over an array: both answers are worked out and picked cell by cell."""
    if type(test) is not Range:
        return yes() if truth(test) else no()

    def answer(fn):
        try:
            return fn()
        except Unsure:
            raise
        except ExcelError as e:
            return e.again()
    return spread(lambda t, p, q: fail(t.code) if isinstance(t, ExcelError) else p if truth(t) else q, test, answer(yes), answer(no), errors=True)


def _instead(value, other, hides):
    try:
        v = value()
    except Unsure:
        raise
    except ExcelError as e:
        if not hides(e):
            raise
        return other()
    if type(v) is Range and any(isinstance(x, ExcelError) for x in v.flat):
        return spread(lambda p, q: q if isinstance(p, ExcelError) and hides(p) else p, v, other(), errors=True)
    return v


def IFERROR(value, other): return _instead(value, other, lambda e: True)
def IFNA(value, other): return _instead(value, other, lambda e: e.code == "#N/A")


def CHOOSE(which, *options):
    if type(which) is Range:  # CHOOSE({1,2}, one column, another) puts columns side by side
        return spread(lambda i, *vs: vs[whole(i) - 1] if 1 <= whole(i) <= len(vs) else fail("#VALUE!"), which, *(o() for o in options))
    i = whole(which)
    return options[i - 1]() if 1 <= i <= len(options) else fail("#VALUE!")


def SWITCH(value, *rest):
    for i in range(0, len(rest) - 1, 2):
        if truth(compare(value, "=", rest[i]())):
            return rest[i + 1]()
    return rest[-1]() if len(rest) % 2 else fail("#N/A")


def hold(value):
    """A LET name: worked out when first used, then remembered."""
    kept = []

    def get():
        if not kept:
            kept.append(value())
        return kept[0]
    return get


def _logical(args):
    out = []
    for v in args:
        out += [truth(w) for w in v.cells() if not isinstance(w, str) and w is not BLANK] if isinstance(v, Range) else [truth(v)]
    return out or fail("#VALUE!")


def AND(*a): return all(_logical(a))
def OR(*a): return any(_logical(a))
def XOR(*a): return sum(_logical(a)) % 2 == 1
@each()
def NOT(v): return not truth(v)
def NA(): return fail("#N/A")
def TRUE(): return True
def FALSE(): return False


# ---- questions about a value. These are handed a function, so that they can look at an error ----

def _ask(value, test):
    try:
        v = value()
    except Unsure:
        raise
    except ExcelError as e:
        v = e
    return spread(test, v, errors=True) if type(v) is Range else test(v)


def ISBLANK(value): return _ask(value, lambda v: v is BLANK)
def ISNUMBER(value): return _ask(value, is_number)
def ISTEXT(value): return _ask(value, lambda v: isinstance(v, str))
def ISNONTEXT(value): return _ask(value, lambda v: not isinstance(v, str))
def ISLOGICAL(value): return _ask(value, lambda v: isinstance(v, bool))
def ISERROR(value): return _ask(value, lambda v: isinstance(v, ExcelError))
def ISNA(value): return _ask(value, lambda v: isinstance(v, ExcelError) and v.code == "#N/A")
def ISERR(value): return _ask(value, lambda v: isinstance(v, ExcelError) and v.code != "#N/A")
@each()
def ISEVEN(v): return whole(v) % 2 == 0
@each()
def ISODD(v): return whole(v) % 2 == 1
@each()
def N(v): return 0 if isinstance(v, str) else v
@each()
def T(v): return v if isinstance(v, str) else ""


# ---- totals ----

def _filled(args, kind):
    """The values COUNT and COUNTA look at. They pass over errors, but not over values that are not known."""
    for a in args:
        if isinstance(a, Range):
            if a.tall and any(kind(c[-1]) for c in a.cols):
                unsure("a count over every row of a sheet")
            for v in a.flat:
                yield one(v) if isinstance(v, Unsure) else v


def SUM(*a): return math.fsum(numbers(a, True))
def MIN(*a): return min(numbers(a, True), default=0)
def MAX(*a): return max(numbers(a, True), default=0)
def SUMSQ(*a): return math.fsum(v * v for v in numbers(a, True))


def COUNT(*a):
    typed = [v for v in a if not isinstance(v, Range) and v is not BLANK]
    return sum(map(is_number, _filled(a, is_number))) + sum(1 for v in typed if not isinstance(v, str) or text_number(v) is not None)


def COUNTA(*a):
    return sum(v is not BLANK for v in _filled(a, lambda v: v is not BLANK)) + sum(not isinstance(v, Range) for v in a)


def COUNTBLANK(rng):
    rng = area(rng)
    return rng.below * rng.w + sum(1 for v in _filled([rng], lambda v: False) if v is BLANK or isinstance(v, str) and v == "")


def PRODUCT(*a):
    v = numbers(a)
    return math.prod(map(float, v)) if v else 0


def AVERAGE(*a):
    v = _some(a, 1)
    return math.fsum(v) / len(v)


def same_shape(blocks):
    return blocks if len({(0 if b.tall else b.h, b.w) for b in blocks}) == 1 else fail("#VALUE!")


def SUMPRODUCT(*a):
    blocks = same_shape([area(x) for x in a])
    if len(blocks) == 1:
        return math.fsum(blocks[0].numbers(True))
    return math.fsum(spread(lambda *vs: math.prod(v if is_number(v) else 0 for v in vs), *blocks).numbers(True))


def SUMXMY2(a, b): return SUMSQ(a - b)


def _variance(v, less):
    mean = math.fsum(v) / len(v)
    return math.fsum((x - mean) ** 2 for x in v) / (len(v) - less)


def VAR(*a): return _variance(_some(a, 2), 1)
def VARP(*a): return _variance(_some(a, 1), 0)
def STDEV(*a): return math.sqrt(VAR(*a))
def STDEVP(*a): return math.sqrt(VARP(*a))


def MEDIAN(*a):
    v = sorted(numbers(a)) or fail("#NUM!")
    return (v[(len(v) - 1) // 2] + v[len(v) // 2]) / 2


def MODE(*a):
    v, seen = numbers(a), {}
    for x in v:
        seen[x] = seen.get(x, 0) + 1
    best = max(seen.values(), default=0)
    return next(x for x in v if seen[x] == best) if best > 1 else fail("#N/A")


def GEOMEAN(*a):
    v = numbers(a)
    return math.exp(math.fsum(map(math.log, v)) / len(v)) if v and min(v) > 0 else fail("#NUM!")


def AVEDEV(*a):
    v = numbers(a) or fail("#NUM!")
    mean = math.fsum(v) / len(v)
    return math.fsum(abs(x - mean) for x in v) / len(v)


@each(0, 2)
def RANK(v, rng, up=0):
    vals, v = area(rng).numbers(), num(v)
    return 1 + sum(1 for w in vals if (w < v if truth(up) else w > v)) if v in vals else fail("#N/A")


def _nth(rng, k, down):
    rng, k = area(rng), math.ceil(num(k))
    if ("sorted", down) not in rng.memo:
        rng.memo["sorted", down] = sorted(rng.numbers(), reverse=down)
    vals = rng.memo["sorted", down]
    return vals[k - 1] if 1 <= k <= len(vals) else fail("#NUM!")


@each(1)
def LARGE(rng, k): return _nth(rng, k, True)
@each(1)
def SMALL(rng, k): return _nth(rng, k, False)


@each(1)
def PERCENTILE(rng, k):
    v, k = sorted(area(rng).numbers()), num(k)
    if not v or not 0 <= k <= 1:
        fail("#NUM!")
    at = k * (len(v) - 1)
    low = math.floor(at)
    return v[low] + (at - low) * (v[min(low + 1, len(v) - 1)] - v[low])


@each(1)
def QUARTILE(rng, q): return PERCENTILE(rng, whole(q) / 4)


def _pairs(a, b):
    a, b = area(a), area(b)
    if a.tall or b.tall:
        unsure("statistics over whole columns")
    if a.h * a.w != b.h * b.w:
        fail("#N/A")
    pairs = [(x, y) for x, y in zip(a.cells(), b.cells()) if is_number(x) and is_number(y)] or fail("#DIV/0!")
    mx, my = (math.fsum(p[i] for p in pairs) / len(pairs) for i in (0, 1))
    sxy = math.fsum((x - mx) * (y - my) for x, y in pairs)
    sxx, syy = math.fsum((x - mx) ** 2 for x, _ in pairs), math.fsum((y - my) ** 2 for _, y in pairs)
    return mx, my, sxy, sxx, syy, len(pairs)


def CORREL(a, b):
    _, _, sxy, sxx, syy, _ = _pairs(a, b)
    return div(sxy, math.sqrt(sxx * syy))


def SLOPE(ys, xs):
    _, _, sxy, sxx, _, _ = _pairs(xs, ys)
    return div(sxy, sxx)


def INTERCEPT(ys, xs):
    mx, my, sxy, sxx, _, _ = _pairs(xs, ys)
    return my - div(sxy, sxx) * mx


@each(0)
def FORECAST(x, ys, xs): return INTERCEPT(ys, xs) + SLOPE(ys, xs) * num(x)
def RSQ(ys, xs): return CORREL(ys, xs) ** 2


def COVAR(a, b):
    _, _, sxy, _, _, n = _pairs(a, b)
    return sxy / n


def FREQUENCY(data, bins):
    data, edges = numbers([data]), numbers([bins])
    if edges != sorted(set(edges)):
        unsure("FREQUENCY with unsorted groups")
    counts = [0] * (len(edges) + 1)
    for v in data:
        counts[bisect.bisect_left(edges, v)] += 1
    return Range(cols=[counts])


_TOTALS = {1: AVERAGE, 2: COUNT, 3: COUNTA, 4: MAX, 5: MIN, 6: PRODUCT, 7: STDEV, 8: STDEVP, 9: SUM, 10: VAR, 11: VARP, 12: MEDIAN, 13: MODE}
_KTH = {14: LARGE, 15: SMALL, 16: PERCENTILE, 17: QUARTILE}


def _showing(blocks, nested, skip_hidden, skip_errors):
    """The values left once other subtotals, hidden rows or errors are passed over."""
    out = []
    for b in blocks:
        if b.tab is None:
            unsure("a subtotal of calculated values")
        for i in range(b.h):
            row = b.r1 + i
            if row in b.tab.hidden:
                if skip_hidden:
                    continue
                if b.tab.filtered:
                    unsure("a subtotal over rows that a filter may be hiding")
            for j in range(b.w):
                kind = b.tab.subtotal_at(row, b.c1 + j) if nested else None
                if kind == "mixed":
                    unsure("a subtotal inside a longer formula")
                v = BLANK if kind else b.at(i + 1, j + 1)
                if not (skip_errors and isinstance(v, ExcelError) and not isinstance(v, Unsure)):
                    out.append(v)
    return Range(cols=[out or [BLANK]])


@takes(0)
def SUBTOTAL(code, *blocks):
    code = whole(code)
    if code not in range(1, 12) and code not in range(101, 112):
        fail("#VALUE!")
    return _TOTALS[code % 100](_showing(map(area, blocks), True, code > 100, False))


@takes(0, 1)
def AGGREGATE(code, option, *blocks):
    code, option = whole(code), whole(option)
    if not 1 <= code <= 19 or not 0 <= option <= 7:
        fail("#VALUE!")
    if code > 17:
        unsure("this kind of AGGREGATE")
    k = blocks[1:] if code in _KTH else ()
    blocks = [area(b) for b in (blocks[:1] if code in _KTH else blocks)]
    skip_errors = option in {2, 3, 6, 7}
    if code in _KTH and blocks[0].tab is None:  # a calculated array has no rows to hide
        shown = Range(cols=[[v for v in blocks[0].flat if not skip_errors or not isinstance(v, ExcelError) or isinstance(v, Unsure)] or [BLANK]])
    else:
        shown = _showing(blocks, option < 4, option in {1, 3, 5, 7}, skip_errors)
    return (_KTH.get(code) or _TOTALS[code])(shown, *k)


# ---- arithmetic ----

@each()
def ABS(v): return abs(num(v))
@each()
def INT(v): return math.floor(num(v))
@each()
def SIGN(v): return (num(v) > 0) - (num(v) < 0)
@each()
def SQRT(v): return fail("#NUM!") if num(v) < 0 else math.sqrt(num(v))
@each()
def EXP(v): return math.exp(num(v))
@each()
def LN(v): return fail("#NUM!") if num(v) <= 0 else math.log(num(v))
@each()
def LOG10(v): return fail("#NUM!") if num(v) <= 0 else math.log10(num(v))
@each()
def POWER(a, b): return power(a, b)
def PI(): return math.pi
@each()
def SIN(v): return math.sin(num(v))
@each()
def COS(v): return math.cos(num(v))
@each()
def TAN(v): return math.tan(num(v))
@each()
def ASIN(v): return math.asin(num(v)) if abs(num(v)) <= 1 else fail("#NUM!")
@each()
def ACOS(v): return math.acos(num(v)) if abs(num(v)) <= 1 else fail("#NUM!")
@each()
def ATAN(v): return math.atan(num(v))
@each()
def ATAN2(x, y): return math.atan2(num(y), num(x)) if num(x) or num(y) else fail("#DIV/0!")
@each()
def RADIANS(v): return math.radians(num(v))
@each()
def DEGREES(v): return math.degrees(num(v))
@each()
def QUOTIENT(a, b): return math.trunc(div(a, b))
@each()
def FACT(v): return math.factorial(whole(v)) if 0 <= num(v) <= 170 else fail("#NUM!")
@each()
def COMBIN(n, k): return math.comb(whole(n), whole(k)) if 0 <= whole(k) <= whole(n) and min(whole(k), whole(n) - whole(k)) < 1030 else fail("#NUM!")


@each()
def LOG(v, base=10):
    v, base = num(v), num(base)
    if v <= 0 or base <= 0:
        fail("#NUM!")
    return math.log10(v) if base == 10 else div(math.log(v), math.log(base))


@each()
def MOD(a, b):
    a, b = num(a), num(b)
    return fail("#DIV/0!") if b == 0 else a - b * math.floor(a / b)


def _round(v, digits, how):
    v, digits = num(v), whole(digits)
    if abs(digits) > 300:
        unsure("rounding to hundreds of digits")
    f = 10 ** abs(digits)
    out = how(close(abs(v) * f)) / f if digits >= 0 else how(close(abs(v) / f)) * f
    return math.copysign(out, v) if out else 0


@each()
def ROUND(v, digits=0): return _round(v, digits, lambda s: math.floor(s + 0.5) if s < 1e15 else s)
@each()
def ROUNDUP(v, digits=0): return _round(v, digits, math.ceil)
@each()
def ROUNDDOWN(v, digits=0): return _round(v, digits, math.floor)


@each()
def MROUND(v, step):
    v, step = num(v), num(step)
    if step == 0 or v == 0:
        return 0
    return fail("#NUM!") if (v < 0) != (step < 0) else step * math.floor(close(v / step) + 0.5)


@each()
def CEILING(v, step=1):
    v, step = num(v), num(step)
    if step == 0 or v == 0:
        return 0
    return fail("#NUM!") if v > 0 > step else math.ceil(close(v / step)) * step


@each()
def FLOOR(v, step=1):
    v, step = num(v), num(step)
    if v == 0:
        return 0
    if step == 0 or v > 0 > step:
        fail("#DIV/0!" if step == 0 else "#NUM!")
    return math.floor(close(v / step)) * step


@each()
def CEILING_MATH(v, step=1, away=0):
    v, step = num(v), abs(num(step))
    return 0 if step == 0 else (math.floor if v < 0 and truth(away) else math.ceil)(close(v / step)) * step


@each()
def FLOOR_MATH(v, step=1, toward=0):
    v, step = num(v), abs(num(step))
    return 0 if step == 0 else (math.ceil if v < 0 and truth(toward) else math.floor)(close(v / step)) * step


@each()
def EVEN(v): return int(math.copysign(2 * math.ceil(abs(num(v)) / 2), num(v)))
@each()
def ODD(v): return int(math.copysign(2 * math.ceil(max(abs(num(v)) - 1, 0) / 2) + 1, num(v)))
