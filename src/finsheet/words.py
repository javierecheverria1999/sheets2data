"""Excel's text functions, and TEXT with its number and date formats."""
from __future__ import annotations

import calendar
import math
import re
from decimal import ROUND_HALF_UP, Decimal

from .lookups import wild
from .values import (BLANK, ExcelError, Range, Text, Unsure, each, fail, join, num, one, takes, text, truth, unsure, whole)


def _short(s):
    return s if s.isascii() or all(ord(ch) < 0x10000 for ch in s) else unsure("the length of text with emoji")


def _count(n):
    n = whole(n)
    return n if n >= 0 else fail("#VALUE!")


@each()
def LEN(v): return len(_short(text(v)))
@each()
def LEFT(v, n=1): return _short(text(v))[:_count(n)]
@each()
def RIGHT(v, n=1): return _short(text(v))[-_count(n):] if _count(n) else ""


@each()
def MID(v, start, n):
    start, n = whole(start), _count(n)
    return _short(text(v))[start - 1:start - 1 + n] if start >= 1 else fail("#VALUE!")


@each()
def TRIM(v): return " ".join(p for p in text(v).split(" ") if p)
@each()
def CLEAN(v): return "".join(ch for ch in text(v) if ord(ch) > 31)
@each()
def UPPER(v): return text(v).upper()
@each()
def LOWER(v): return text(v).lower()
@each()
def PROPER(v): return re.sub(r"[^\W\d_]+", lambda m: m[0][0].upper() + m[0][1:].lower(), text(v))
@each()
def EXACT(a, b): return text(a) == text(b)
@each()
def REPT(v, n): return text(v) * _count(n) if len(text(v)) * _count(n) <= 32767 else fail("#VALUE!")
@each()
def CHAR(n): return bytes([whole(n)]).decode("cp1252", "replace") if 1 <= whole(n) <= 255 else fail("#VALUE!")
@each()
def UNICHAR(n): return chr(whole(n)) if 0 < whole(n) < 0xD800 else fail("#VALUE!")
@each()
def CODE(v): return (text(v) or fail("#VALUE!"))[0].encode("cp1252", "replace")[0]
@each()
def VALUE(v): return fail("#VALUE!") if isinstance(v, bool) else num(v) + 0


@each()
def REPLACE(v, start, n, new):
    v, start, n = _short(text(v)), whole(start), _count(n)
    return v[:start - 1] + text(new) + v[start - 1 + n:] if start >= 1 else fail("#VALUE!")


@each()
def SUBSTITUTE(v, old, new, nth=None):
    v, old, new = text(v), text(old), text(new)
    if nth is None or not old:
        return v if not old else _fits(v.replace(old, new)) if v.count(old) * len(new) <= 100_000 else fail("#VALUE!")
    parts, n = v.split(old), whole(nth)
    if n < 1:
        fail("#VALUE!")
    return v if n >= len(parts) else old.join(parts[:n]) + new + old.join(parts[n:])


@each()
def FIND(what, v, start=1):
    v, start = _short(text(v)), whole(start)
    return (v.find(text(what), start - 1) + 1 if 1 <= start <= len(v) + 1 else 0) or fail("#VALUE!")


@each()
def SEARCH(what, v, start=1):
    v, start, what = _short(text(v)).lower(), whole(start), text(what).lower()
    if not 1 <= start <= len(v) + 1:
        fail("#VALUE!")
    pattern = wild(what)
    if pattern:
        m = pattern.search(v, start - 1)
        return m.start() + 1 if m else fail("#VALUE!")
    return v.find(what, start - 1) + 1 or fail("#VALUE!")


@each()
def CONCATENATE(*a): return _fits("".join(map(text, a)))


def _words(a):
    for x in a:
        if isinstance(x, Range):
            if x.tall and any(text(c[-1]) for c in x.cols):
                unsure("text over every row of a sheet")
            yield from map(text, x.cells())
        else:
            yield text(x)


def _fits(s):
    return Text(s) if len(s) <= 32767 else fail("#VALUE!")


def CONCAT(*a): return _fits("".join(_words(a)))


@takes(0, 1)
def TEXTJOIN(gap, skip, *a):
    if isinstance(gap, Range):
        unsure("TEXTJOIN with several separators")
    skip = truth(skip)
    if not skip and any(isinstance(x, Range) and x.tall for x in a):
        fail("#VALUE!")
    return _fits(text(gap).join(w for w in _words(a) if w or not skip))


def _cut(v, mark, nth, mode, end, missing, after):
    v, mark, nth = text(v), text(mark), whole(nth)
    if not mark or nth == 0 or mode or end:
        unsure("these options of TEXTBEFORE or TEXTAFTER")
    at = [m.start() for m in re.finditer(re.escape(mark), v)]
    if abs(nth) > len(at):
        return fail("#N/A") if missing is None else missing
    i = at[nth - 1 if nth > 0 else nth]
    return v[i + len(mark):] if after else v[:i]


@each()
def TEXTBEFORE(v, mark, nth=1, mode=0, end=0, missing=None): return _cut(v, mark, nth, mode, end, missing, False)
@each()
def TEXTAFTER(v, mark, nth=1, mode=0, end=0, missing=None): return _cut(v, mark, nth, mode, end, missing, True)


# ---- TEXT(value, format) ----

_CODE = re.compile(r'"[^"]*"|\\.|\[[^\]]*\]|[Aa][Mm]/[Pp][Mm]|[Aa]/[Pp](?![Mm])|yy(?:yy)?|m{1,5}|d{1,4}|h{1,2}|s{1,2}|[^"\\\[]', re.I)
_PLACES = {"0", "#"}


def _literal(code):
    """The text that a piece of a format shows as it is, or None if it is an instruction."""
    if code[0] in '"\\':
        return code[1:-1] if code[0] == '"' else code[1:]
    if code[0] == "[":
        m = re.fullmatch(r"\[\$([^\-\]]*)(?:-[\da-fA-F]+)?\]", code)
        return m[1] if m else "" if re.fullmatch(r"\[(black|blue|cyan|green|magenta|red|white|yellow|color ?\d+)\]", code, re.I) else None
    return code if code in " -+/():!^&'~{}<>=$€£¥" or len(code) == 1 and ord(code) > 591 else None  # Å may be a code for the year


def _strange(fmt):
    return unsure(f"the format {fmt!r}")


def _parts(fmt):
    """A format cut at its semicolons, each part a list of pieces."""
    parts, pos = [[]], 0
    while pos < len(fmt):
        m = _CODE.match(fmt, pos) or _strange(fmt)
        pos = m.end()
        if m[0] == ";":
            parts.append([])
        else:
            parts[-1].append(m[0])
    return parts if len(parts) <= 4 else _strange(fmt)


@each()
def TEXT(v, fmt):
    fmt = text(fmt)
    if fmt == "" or isinstance(v, bool):
        return "" if fmt == "" else text(v)
    if fmt.lower() == "general":
        return text(0 if v is BLANK else v)
    parts = _parts(fmt)
    if isinstance(v, str):
        try:
            v = num(v)
        except Unsure:
            raise
        except ExcelError:
            part = parts[3] if len(parts) == 4 else parts[0] if "@" in parts[0] else ["@"]
            return "".join(v if p == "@" else _literal(p) if _literal(p) is not None else _strange(fmt) for p in part)
    v, part, minus = num(v), parts[0], ""
    if "@" in part:
        return "".join(text(v) if p == "@" else _literal(p) if _literal(p) is not None else _strange(fmt) for p in part)
    if v < 0:
        part, minus = (parts[1], "") if len(parts) > 1 else (part, "-")
    elif v == 0 and len(parts) > 2:
        part = parts[2]
    if any(_literal(p) is None and p[0].lower() in "ymdhsa[" for p in part):
        return _date_text(v, part, fmt)
    return minus + _number_text(abs(v), part, fmt, v < 0)


def _number_text(v, part, fmt, below):
    if any(_literal(p) is None and p not in {"0", "#", ".", ",", "%"} for p in part) or part.count(".") > 1:
        _strange(fmt)
    marks = [i for i, p in enumerate(part) if p in _PLACES]
    if not marks:
        return "".join(map(_literal, part)) if not {".", ",", "%"} & set(part) else _strange(fmt)
    point = part.index(".") if "." in part else len(part)
    before, after = [i for i in marks if i < point], [i for i in marks if i > point]
    if not before:
        _strange(fmt)
    commas = [i for i, p in enumerate(part) if p == ","]
    scale = tail = 0
    while before[-1] + 1 + scale in commas:
        scale += 1
    grouped = any(before[0] < i < before[-1] for i in commas)
    while after and after[-1] + 1 + tail in commas:
        tail += 1
    scale += tail
    if len(commas) > scale + sum(before[0] < i < before[-1] for i in commas):
        _strange(fmt)
    d = Decimal(f"{v:.15g}") * 100 ** part.count("%") / 1000 ** scale
    d = d.quantize(Decimal(1).scaleb(-len(after)), ROUND_HALF_UP)
    if below and d == 0:
        unsure("a negative number shown as zero")
    digits, _, frac = f"{d:f}".partition(".")
    zeros = [n for n, i in enumerate(before) if part[i] == "0"]
    digits = ("" if digits == "0" else digits).rjust(len(before) - zeros[0] if zeros else 0, "0")
    signs = [i for i in range(before[0], before[-1]) if part[i] != "," and i not in before]
    if grouped:
        if signs:
            _strange(fmt)
        digits = re.sub(r"(?<=\d)(?=(\d{3})+$)", ",", digits)
    # Digits fill the places from the right; the first place takes all that are left.
    out, left = [], digits
    for i in range(len(part) - 1, -1, -1):
        p = part[i]
        if i in after:
            n = after.index(i)
            out.append(frac[n] if p == "0" or frac[n:].strip("0") else "")
        elif i in before:
            take = len(left) if i == before[0] or grouped else 1
            left, shown = (left[:-take], left[-take:]) if left else ("", "")
            out.append(shown)
        elif p in {".", "%"}:
            out.append(p)
        elif p != ",":
            if i in signs and not left and digits:
                _strange(fmt)  # a separator with no digits before it
            out.append(_literal(p))
    return "".join(reversed(out))


def _date_text(v, part, fmt):
    from .dates import split_day
    if v < 0:
        fail("#VALUE!")
    codes = []  # (piece, kind): text, or one of y m d h s, minute, half, or total such as [h]
    for p in part:
        shown, low = _literal(p), p.lower()
        if shown is not None or p in {",", "."}:
            codes.append([shown if shown is not None else p, "text"])
        elif re.fullmatch(r"\[(h+|m+|s+)\]", low):
            codes.append([low[1:-1], "total"])
        elif low in {"am/pm", "a/p"}:
            codes.append([low, "half"])
        else:
            codes.append([low, low[0]] if low[0] in "ymdhs" else _strange(fmt))
    real = [c for c in codes if c[1] != "text"]
    for before, c, after in zip([["", ""], *real], real, [*real[1:], ["", ""]]):
        if c[1] == "m" and len(c[0]) <= 2 and (before[0][:1] == "h" or after[0][:1] == "s"):
            c[1] = "minute"
    kinds = {k for _, k in codes}
    seconds, exact = v * 86400, abs(v * 86400 - round(v * 86400)) <= 0.001
    if not exact and any(c[0][0] == "s" for c in real):
        unsure("a time with parts of a second")
    total = round(seconds) if exact else math.floor(seconds)
    days, rest = divmod(total, 86400)
    (y, mo, d), h = split_day(days), rest // 3600
    if "half" in kinds:
        half, h = "AM" if h < 12 else "PM", h % 12 or 12
    name = calendar.day_name[(days - 2) % 7]
    show = {
        "y": lambda c: f"{y % 100:02d}" if len(c) <= 2 else f"{y:04d}",
        "m": lambda c: [str(mo), f"{mo:02d}", calendar.month_abbr[mo], calendar.month_name[mo], calendar.month_name[mo][0]][len(c) - 1],
        "d": lambda c: [str(d), f"{d:02d}", name[:3], name][len(c) - 1],
        "h": lambda c: f"{h:0{len(c)}d}",
        "minute": lambda c: f"{rest // 60 % 60:0{len(c)}d}",
        "s": lambda c: f"{rest % 60:0{len(c)}d}",
        "total": lambda c: f"{total // {'h': 3600, 'm': 60, 's': 1}[c[0]]:0{len(c)}d}",
        "half": lambda c: half if c == "am/pm" else half[0],
        "text": lambda c: c,
    }
    return "".join(show[k](c) for c, k in codes)


@each()
def FIXED(v, places=2, plain=False):
    places = whole(places)
    if places < 0:
        unsure("FIXED with negative places")
    if places > 127:
        fail("#VALUE!")
    return TEXT(num(v), ("0" if truth(plain) else "#,##0") + ("." + "0" * places if places else ""))
