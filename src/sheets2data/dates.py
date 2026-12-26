"""Excel's date functions, and the finance functions that count in periods."""
from __future__ import annotations

import calendar
import datetime as dt
import math

from .functions import numbers
from .values import (BLANK, EPOCH, area, clean, each, fail, num, takes, truth, unsure, whole)

_LAST_DAY = 2_958_465  # 31 December 9999


def split_day(n):
    """(year, month, day) of a day number. Excel has a day 0 and a 29 February 1900."""
    if not 0 <= n <= _LAST_DAY:
        fail("#NUM!")
    if n in {0, 60}:
        return (1900, 1, 0) if n == 0 else (1900, 2, 29)
    d = EPOCH + dt.timedelta(days=n + (n < 60))
    return d.year, d.month, d.day


def _day(v):
    return math.floor(num(v))


@each()
def YEAR(v): return split_day(_day(v))[0]
@each()
def MONTH(v): return split_day(_day(v))[1]
@each()
def DAY(v): return split_day(_day(v))[2]


@each()
def DATE(y, m, d):
    y, m, d = whole(y), whole(m), whole(d)
    y += 1900 if 0 <= y < 1900 else 0
    y, m = y + (m - 1) // 12, (m - 1) % 12 + 1
    if not 1900 <= y <= 9999:
        fail("#NUM!")
    n = int(clean(dt.datetime(y, m, 1))) + d - 1
    return n if 0 <= n <= _LAST_DAY else fail("#NUM!")


def _month_end(y, m):
    return DATE(y, m + 1, 1) - 1


@each()
def EDATE(v, months):
    y, m, d = split_day(_day(v))
    m += whole(months)
    return min(DATE(y, m, 1) + d - 1, _month_end(y, m))


@each()
def EOMONTH(v, months):
    y, m, _ = split_day(_day(v))
    return _month_end(y, m + whole(months))


@each()
def WEEKDAY(v, kind=1):
    n, kind = (_day(v) - 1) % 7, whole(kind)  # n: 0 is Sunday, as Excel numbers days
    if num(v) < 0:
        fail("#NUM!")
    if 11 <= kind <= 17:  # 11 starts the week on Monday, 12 on Tuesday, ...
        return (n - (kind - 10)) % 7 + 1
    return {1: n + 1, 2: (n - 1) % 7 + 1, 3: (n - 1) % 7}[kind] if kind in {1, 2, 3} else fail("#NUM!")


@each()
def ISOWEEKNUM(v):
    y, m, d = split_day(_day(v))
    return dt.date(y, m, d).isocalendar()[1]


@each()
def WEEKNUM(v, kind=1):
    kind = whole(kind)
    if kind == 21:
        return ISOWEEKNUM(v)
    first = {1: 1, 2: 2, **{k: k - 9 for k in range(11, 17)}, 17: 1}.get(kind) or fail("#NUM!")  # 1 is Sunday
    start = DATE(YEAR(v), 1, 1)
    return (_day(v) - start + (WEEKDAY(start) - first) % 7) // 7 + 1


@each()
def DAYS(end, start): return _day(end) - _day(start)


@each()
def TIME(h, m, s):
    total = whole(h) * 3600 + whole(m) * 60 + whole(s)
    return total % 86400 / 86400 if total >= 0 else fail("#NUM!")


def _clock(v, size, turn):
    v = num(v)
    if v < 0:
        fail("#NUM!")
    seconds = v % 1 * 86400
    low, high = math.floor(seconds + 1e-3), math.floor(seconds + 0.5)
    if low // size != high // size:
        unsure("a time with parts of a second")
    return low // size % turn


@each()
def HOUR(v): return _clock(v, 3600, 24)
@each()
def MINUTE(v): return _clock(v, 60, 60)
@each()
def SECOND(v): return _clock(v, 1, 60)
@each()
def DATEVALUE(v): return math.floor(num(v)) if isinstance(v, str) else fail("#VALUE!")
@each()
def TIMEVALUE(v): return num(v) % 1 if isinstance(v, str) else fail("#VALUE!")


@each()
def DATEDIF(start, end, unit):
    a, b, unit = _day(start), _day(end), str(unit).upper()
    if a > b or unit not in {"Y", "M", "D", "MD", "YM", "YD"}:
        fail("#NUM!")
    (y1, m1, d1), (y2, m2, d2) = split_day(a), split_day(b)
    months = (y2 - y1) * 12 + m2 - m1 - (d2 < d1)
    if unit in {"Y", "M", "YM"}:
        return {"Y": months // 12, "M": months, "YM": months % 12}[unit]
    if unit == "MD":
        return d2 - d1 if d2 >= d1 else unsure('DATEDIF with "MD", which Excel itself warns about')
    if unit == "YD":
        turn = (m2, d2) < (m1, d1)
        ways = {DATE(y + turn, m2, d2) - DATE(y, m1, d1) for y in (y1, y2 - turn)}
        return ways.pop() if len(ways) == 1 else unsure("DATEDIF across a leap year")
    return b - a


def _holidays(v):
    return {math.floor(x) for x in numbers([v])} if v is not None else set()


def _days_off(weekend):
    """The weekend as weekday numbers, 0 for Monday."""
    if isinstance(weekend, str):
        if len(weekend) != 7 or set(weekend) - {"0", "1"} or weekend == "1111111":
            fail("#VALUE!")
        return {i for i, x in enumerate(weekend) if x == "1"}
    k = 1 if weekend is BLANK else whole(weekend)
    return {(k + 4) % 7, (k + 5) % 7} if 1 <= k <= 7 else {(k - 12) % 7} if 11 <= k <= 17 else fail("#NUM!")


@each(0, 1, 2)
def NETWORKDAYS_INTL(start, end, weekend=1, holidays=None):
    a, b = _day(start), _day(end)
    way, off, free = 1 if a <= b else -1, _days_off(weekend), _holidays(holidays)
    return way * sum(1 for n in range(min(a, b), max(a, b) + 1) if (n - 2) % 7 not in off and n not in free)


@each(0, 1, 2)
def WORKDAY_INTL(start, days, weekend=1, holidays=None):
    n, left = _day(start), whole(days)
    off, free, way = _days_off(weekend), _holidays(holidays), 1 if left > 0 else -1
    while left:
        n += way
        if n < 0 or n > _LAST_DAY:
            fail("#NUM!")
        if (n - 2) % 7 not in off and n not in free:
            left -= way
    return n


@each(0, 1)
def NETWORKDAYS(start, end, holidays=None): return NETWORKDAYS_INTL(start, end, 1, holidays)
@each(0, 1)
def WORKDAY(start, days, holidays=None): return WORKDAY_INTL(start, days, 1, holidays)


def _is_month_end(y, m, d):
    return d == calendar.monthrange(y, m)[1]


@each()
def DAYS360(start, end, europe=False):
    (y1, m1, d1), (y2, m2, d2) = split_day(_day(start)), split_day(_day(end))
    if truth(europe):
        d1, d2 = min(d1, 30), min(d2, 30)
    else:
        if (m1 == 2 and _is_month_end(y1, m1, d1)) or (m2 == 2 and _is_month_end(y2, m2, d2)):
            unsure("DAYS360 at the end of February")
        d1 = min(d1, 30)
        d2 = 30 if d2 == 31 and d1 == 30 else d2
    return (y2 - y1) * 360 + (m2 - m1) * 30 + d2 - d1


@each()
def YEARFRAC(start, end, basis=0):
    a, b, basis = _day(start), _day(end), whole(basis)
    a, b = min(a, b), max(a, b)
    (y1, m1, d1), (y2, m2, d2) = split_day(a), split_day(b)
    if basis in {2, 3}:
        return (b - a) / (360 if basis == 2 else 365)
    if basis == 4:
        return ((y2 - y1) * 360 + (m2 - m1) * 30 + min(d2, 30) - min(d1, 30)) / 360
    if basis == 0:
        feb1, feb2 = m1 == 2 and _is_month_end(y1, m1, d1), m2 == 2 and _is_month_end(y2, m2, d2)
        d2 = 30 if feb1 and feb2 or d2 == 31 and (d1 >= 30 or feb1) else d2
        d1 = 30 if feb1 or d1 == 31 else d1
        return ((y2 - y1) * 360 + (m2 - m1) * 30 + d2 - d1) / 360
    if basis != 1:
        fail("#NUM!")
    if y1 == y2:
        return (b - a) / (366 if calendar.isleap(y1) else 365)
    if y2 == y1 + 1 and (m2, d2) <= (m1, d1):
        leap = calendar.isleap(y1) and (m1, d1) <= (2, 29) or calendar.isleap(y2) and (m2, d2) >= (2, 29)
        return (b - a) / (366 if leap else 365)
    return (b - a) / ((DATE(y2 + 1, 1, 1) - DATE(y1, 1, 1)) / (y2 - y1 + 1))


# ---- loans and returns ----

def _growth(rate, n):
    try:
        return float(1 + rate) ** n  # float: 2 ** 999999999 as a whole number would never finish
    except (OverflowError, ZeroDivisionError):
        fail("#NUM!")


def _worth(rate, n, pmt, pv, due):
    """Money at the end of n periods, before its sign is turned round."""
    if rate == 0:
        return pv + pmt * n
    g = _growth(rate, n)
    return pv * g + pmt * (1 + rate * due) * (g - 1) / rate


def _args(*a):
    return [num(v) for v in a[:-1]] + [1 if truth(a[-1]) else 0]


@each()
def FV(rate, n, pmt, pv=0, due=0):
    rate, n, pmt, pv, due = _args(rate, n, pmt, pv, due)
    return -_worth(rate, n, pmt, pv, due)


@each()
def PV(rate, n, pmt, fv=0, due=0):
    rate, n, pmt, fv, due = _args(rate, n, pmt, fv, due)
    return -(fv + _worth(rate, n, pmt, 0, due)) / _growth(rate, n)


@each()
def PMT(rate, n, pv, fv=0, due=0):
    rate, n, pv, fv, due = _args(rate, n, pv, fv, due)
    if n == 0:
        fail("#NUM!")
    if rate == 0:
        return -(pv + fv) / n
    g = _growth(rate, n)
    return -(pv * g + fv) * rate / ((g - 1) * (1 + rate * due))


@each()
def NPER(rate, pmt, pv, fv=0, due=0):
    rate, pmt, pv, fv, due = _args(rate, pmt, pv, fv, due)
    if rate == 0:
        return -(pv + fv) / pmt if pmt else fail("#NUM!")
    k = pmt * (1 + rate * due) / rate
    ratio = (k - fv) / (pv + k) if pv + k else 0
    return math.log(ratio) / math.log(1 + rate) if ratio > 0 and rate > -1 else fail("#NUM!")


@each()
def IPMT(rate, per, n, pv, fv=0, due=0):
    pmt = PMT(rate, n, pv, fv, due)
    rate, per, n, pv, due = _args(rate, per, n, pv, due)
    if not 1 <= per < n + 1:
        fail("#NUM!")
    if due:
        return 0 if per == 1 else -(_worth(rate, per - 2, pmt, pv, 1) + pmt) * rate
    return -_worth(rate, per - 1, pmt, pv, 0) * rate


@each()
def PPMT(rate, per, n, pv, fv=0, due=0): return PMT(rate, n, pv, fv, due) - IPMT(rate, per, n, pv, fv, due)


@each()
def CUMIPMT(rate, n, pv, first, last, due):
    if not 1 <= num(first) <= num(last) <= num(n) or num(rate) <= 0 or num(pv) <= 0:
        fail("#NUM!")
    if num(last) - num(first) > 100_000:
        unsure("interest over very many periods")
    return math.fsum(IPMT(rate, k, n, pv, 0, due) for k in range(math.ceil(num(first)), whole(last) + 1))


@each()
def CUMPRINC(rate, n, pv, first, last, due):
    interest = CUMIPMT(rate, n, pv, first, last, due)
    return PMT(rate, n, pv, 0, due) * (whole(last) - math.ceil(num(first)) + 1) - interest


def _root(f, guess):
    """Where f is zero, for an interest rate. Unsure when there is more than one answer, as Excel's then depends on its guess."""
    grid = [-0.99, -0.9, -0.75, -0.5, -0.25, -0.1, -0.05, -0.01, -0.001, 0.0005, 0.005, 0.01, 0.02, 0.05, 0.1, 0.15, 0.2, 0.3, 0.5, 0.75,
            1, 1.5, 2, 3, 5, 10, 100, 1000]
    values = [f(r) for r in grid]
    spans = [(a, b) for a, b, p, q in zip(grid, grid[1:], values, values[1:]) if p == 0 or (p < 0) != (q < 0)]
    if len(spans) != 1:
        unsure("a rate of return with several answers, or none that is reasonable")
    a, b = spans[0]
    low = f(a) < 0
    for _ in range(200):
        mid = (a + b) / 2
        if (f(mid) < 0) == low:
            a = mid
        else:
            b = mid
    return (a + b) / 2


@each()
def RATE(n, pmt, pv, fv=0, due=0, guess=0.1):
    n, pmt, pv, fv, due = _args(n, pmt, pv, fv, due)
    return _root(lambda r: _worth(r, n, pmt, pv, due) + fv, guess)


@each(0)
def NPV(rate, *a):
    rate = num(rate)
    return math.fsum(v / (1 + rate) ** i for i, v in enumerate(numbers(a), 1)) if rate != -1 else fail("#DIV/0!")


def _both_ways(flows):
    return flows if flows and min(flows) < 0 < max(flows) else fail("#NUM!")


@takes(1)
def IRR(flows, guess=0.1):
    flows = _both_ways(numbers([flows]))
    return _root(lambda r: math.fsum(v / (1 + r) ** i for i, v in enumerate(flows)), guess)


@takes(1, 2)
def MIRR(flows, borrow, reinvest):
    flows, borrow, reinvest = numbers([flows]), num(borrow), num(reinvest)
    if not flows or min(flows) >= 0 or max(flows) <= 0:
        fail("#DIV/0!")
    n = len(flows) - 1
    gains = math.fsum(v * (1 + reinvest) ** (n - i) for i, v in enumerate(flows) if v > 0)
    costs = math.fsum(v / (1 + borrow) ** i for i, v in enumerate(flows) if v < 0)
    return (gains / -costs) ** (1 / n) - 1


def _dated(flows, dates):
    flows, dates = area(flows), area(dates)
    if len(flows.flat) != len(dates.flat):
        fail("#NUM!")
    pairs = [(num(v), math.floor(num(d))) for v, d in zip(flows.cells(), dates.cells())]
    if any(d < pairs[0][1] for _, d in pairs):
        fail("#NUM!")
    return [v for v, _ in pairs], [(d - pairs[0][1]) / 365 for _, d in pairs]


@each(0)
def XNPV(rate, flows, dates):
    flows, years = _dated(flows, dates)
    rate = num(rate)
    return math.fsum(v / (1 + rate) ** t for v, t in zip(flows, years)) if rate > -1 else fail("#NUM!")


@takes(2)
def XIRR(flows, dates, guess=0.1):
    flows, years = _dated(flows, dates)
    _both_ways(flows)
    return _root(lambda r: math.fsum(v / (1 + r) ** t for v, t in zip(flows, years)), guess)


@each()
def SLN(cost, salvage, life): return (num(cost) - num(salvage)) / num(life) if num(life) else fail("#DIV/0!")
@each()
def SYD(cost, salvage, life, per): return (num(cost) - num(salvage)) * (num(life) - num(per) + 1) * 2 / (num(life) * (num(life) + 1))


@each()
def DDB(cost, salvage, life, per, factor=2):
    cost, salvage, life, per, factor = (num(v) for v in (cost, salvage, life, per, factor))
    if min(cost, salvage) < 0 or life <= 0 or factor <= 0 or not 1 <= per <= life:
        fail("#NUM!")
    if per != int(per) or per > 100_000:
        unsure("DDB for part of a period, or for very many")
    left = cost
    for _ in range(int(per)):
        used = min(left * factor / life, max(left - salvage, 0))
        left -= used
    return used


@each()
def EFFECT(rate, n): return (1 + num(rate) / whole(n)) ** whole(n) - 1 if num(rate) > 0 and whole(n) >= 1 else fail("#NUM!")
@each()
def NOMINAL(rate, n): return whole(n) * ((1 + num(rate)) ** (1 / whole(n)) - 1) if num(rate) > 0 and whole(n) >= 1 else fail("#NUM!")
