"""Translate Excel formulas into Python expressions.

`=B6-B7` in B8 becomes `x(r-2, c) - x(r-1, c)`: positions are relative to the cell, so a formula
copied across a row gives the same text every time. That text doubles as the formula's identity.
"""
from __future__ import annotations

import re

from openpyxl.utils import column_index_from_string, get_column_letter

from . import runtime


class Unsupported(Exception):
    """The formula uses something we cannot translate faithfully."""


_IN_BRACKETS = r"\[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*\])*\]"
_TOKEN = re.compile(rf"""
    (?P<ws>\s+)
  | (?P<num>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?(?![A-Za-z_(!:$]))
  | (?P<str>"(?:[^"]|"")*")
  | (?P<err>(?:(?:'(?:[^']|'')+'|(?:\[[^\]]+\])?[\w.]+)!)?\#(?:DIV/0!|N/A|VALUE!|REF!|NAME\?|NUM!|NULL!|SPILL!|CALC!))
  | (?P<ref>(?:(?:'(?:[^']|'')+'|(?:\[[^\]]+\])?[\w.]+)!)?
        (?:\$?[A-Za-z]{{1,3}}\$?\d+(?::\$?[A-Za-z]{{1,3}}\$?\d+)?|\$?[A-Za-z]{{1,3}}:\$?[A-Za-z]{{1,3}}|\$?\d+:\$?\d+)(?![\w(.!\[]))
  | (?P<fn>[A-Za-z_][\w.]*\()
  | (?P<table>[A-Za-z_\\][\w.]*{_IN_BRACKETS})
  | (?P<name>(?:(?:'(?:[^']|'')+'|(?:\[[^\]]+\])?[\w.]+)!)?[A-Za-z_\\][\w.]*)
  | (?P<op><=|>=|<>|[-+*/^&=<>%(),;{{}}])
""", re.X)

_BINARY = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}
_CHANGES = {"TODAY": "today's date, so its result changes every day", "NOW": "the time now, so its result changes every time",
            "RAND": "random numbers", "RANDBETWEEN": "random numbers", "RANDARRAY": "random numbers"}
_NAMES = {"RANK.EQ": "RANK", "STDEV.S": "STDEV", "STDEV.P": "STDEVP", "VAR.S": "VAR", "VAR.P": "VARP", "TRUNC": "ROUNDDOWN",
          "CEILING.MATH": "CEILING_MATH", "CEILING.PRECISE": "CEILING_MATH", "ISO.CEILING": "CEILING_MATH", "FLOOR.MATH": "FLOOR_MATH",
          "FLOOR.PRECISE": "FLOOR_MATH", "PERCENTILE.INC": "PERCENTILE", "QUARTILE.INC": "QUARTILE", "MODE.SNGL": "MODE",
          "NETWORKDAYS.INTL": "NETWORKDAYS_INTL", "WORKDAY.INTL": "WORKDAY_INTL", "COVARIANCE.P": "COVAR", "FORECAST.LINEAR": "FORECAST"}
_LAZY = {"IF", "IFS", "IFERROR", "IFNA", "CHOOSE", "SWITCH", "LET"}  # these may hand back plain text
_CONDITIONS = {"COUNTIF", "COUNTIFS", "SUMIF", "SUMIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS"}
_SEES_ERRORS = {"ISBLANK", "ISNUMBER", "ISTEXT", "ISNONTEXT", "ISLOGICAL", "ISERROR", "ISNA", "ISERR"}
# Arguments that Excel works out as arrays even in an ordinary formula.
_ARRAYS = {"SUMPRODUCT", "LOOKUP", "MMULT", "SUMXMY2", "FILTER", "UNIQUE", "SORT", "SORTBY", "XLOOKUP", "XMATCH", "TEXTJOIN", "CONCAT",
           "AGGREGATE", "TAKE", "DROP", "VSTACK", "HSTACK", "CHOOSECOLS", "CHOOSEROWS"}
_WHOLE_ROWS = {"SUM", "MATCH", "INDEX", "HLOOKUP", "COUNT", "COUNTA", "MAX", "MIN", "AVERAGE", "ROW", "ROWS", "SUMIF", "LOOKUP"}
_LAST_COL = 16_384


def tokens(text, keep_space=False):
    pos, out = 0, []
    for m in _TOKEN.finditer(text):
        if m.start() != pos:
            break
        if keep_space or m.lastgroup != "ws":
            out.append((m.lastgroup, m.group()))
        pos = m.end()
    if pos != len(text):
        raise Unsupported(f"cannot read {text[pos:pos + 12]!r}")
    return out


# Without limits, a strange file could use up the memory for calls and stop the program. Excel allows 64 brackets and functions inside each
# other. In 952 real workbooks the longest row of steps was under 50.
NESTED, STEPS = 100, 400


def parse(formula: str, names=None, depth=0):
    """Formula text to a nested tuple. `names` maps a named range, in lower case, to its text; names.tables holds tables."""
    toks, i, deep = tokens(formula.lstrip("=").strip()) + [("end", "")], 0, 0

    def peek():
        return toks[i]

    def take(value=None):
        nonlocal i
        tok = toks[i]
        if value is not None and tok[1] != value:
            raise Unsupported(f"expected {value!r}, found {tok[1]!r}")
        i += 1
        return tok

    def expr(level=0):
        left = unary()
        while peek()[0] == "op" and _BINARY.get(peek()[1], 0) > level:
            op = take()[1]
            left = ("bin", op, left, expr(_BINARY[op]))
        return left

    def unary():
        """One value with its signs. Every bracket and function passes here, so this is where nesting is counted."""
        nonlocal deep
        deep += 1
        if deep > NESTED:
            raise Unsupported("a formula nested deeper than Excel allows")
        try:
            return signed()
        finally:
            deep -= 1

    def signed():
        if peek()[0] == "op" and peek()[1] in "+-":
            op = take()[1]
            inner = unary()
            return ("neg", inner) if op == "-" else inner
        node = atom()
        while peek() == ("op", "%"):
            take()
            node = ("pct", node)
        return node

    def atom():
        kind, text = take()
        if kind == "num":
            value = float(text)
            if value == float("inf"):
                raise Unsupported("a number Excel cannot hold")
            return ("num", value if re.search(r"[.eE]", text) or value > 2**53 else int(text))
        if kind == "str":
            return ("str", text[1:-1].replace('""', '"'))
        if kind == "err":
            return ("err", text[text.rindex("#"):])
        if kind == "ref":
            return _ref(text)
        if kind == "fn":
            args = []
            if peek()[1] != ")":
                while True:
                    args.append(("none",) if peek()[1] in {",", ")"} else expr())
                    if peek()[1] != ",":
                        break
                    take()
            take(")")
            return ("fn", re.sub(r"^_xlfn\.(_xlws\.)?", "", text[:-1], flags=re.I).upper(), args)
        if text == "(":
            node = expr()
            take(")")
            return ("paren", node)
        if text == "{":
            return ("array", tuple(constant_rows()))
        if kind == "table":
            return _table(text, getattr(names, "tables", {}))
        if kind == "name":
            if text.upper() in {"TRUE", "FALSE"}:
                return ("bool", text.upper() == "TRUE")
            if text.lower().startswith("_xlpm."):
                return ("var", text.lower())
            return named(text)
        raise Unsupported(f"unexpected {text!r}")

    def constant_rows():
        rows = [[]]
        while True:
            node = unary()
            value = -node[1][1] if node[0] == "neg" and node[1][0] == "num" else node[1] if node[0] in {"num", "str", "bool"} else None
            if value is None:
                raise Unsupported("this array constant")
            rows[-1].append(value)
            sep = take()[1]
            if sep == ";":
                rows.append([])
            elif sep != ",":
                break
        if sep != "}" or len({len(r) for r in rows}) > 1:
            raise Unsupported("this array constant")
        return map(tuple, rows)

    def named(text):
        meaning = (names or {}).get(text.replace("'", "").lower()) or (names or {}).get(text.lower())
        if text.lower() in getattr(names, "tables", {}):
            return _table(text + "[]", names.tables)
        if not meaning or depth > 5:
            raise Unsupported(f"named range or syntax {text!r}")
        tree = parse(meaning, names, depth + 1)
        for t in refs(tree):
            if not all(p[2] and p[3] for p in t[3:]):
                raise Unsupported(f"the name {text!r}, which moves with the cell that uses it")
        return tree if tree[0] in {"ref", "range", "num", "str", "bool", "err", "row"} else ("paren", tree)

    tree = expr()
    if peek()[0] != "end":
        raise Unsupported(f"unexpected {peek()[1]!r}")
    if len(toks) > STEPS and _steps(tree) > STEPS:
        raise Unsupported(f"a calculation with more than {STEPS} steps inside each other")
    return tree


def _steps(tree):
    """How many steps lie inside each other. 1+1+1 is two."""
    most, todo = 0, [(tree, 0)]
    while todo:
        node, n = todo.pop()
        most = max(most, n)
        todo += [(x, n + isinstance(x, tuple)) for x in node if isinstance(x, (tuple, list))]
    return most


def point(text):
    m = re.fullmatch(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)", text)
    return int(m[4]), column_index_from_string(m[2].upper()), bool(m[3]), bool(m[1])


def _where(text):
    """'[1]Costs 2025' as (book, sheet)."""
    text = text[1:-1].replace("''", "'") if text.startswith("'") else text
    m = re.fullmatch(r"(?:.*[\\/])?\[([^\]]+)\](.+)", text)
    if not m and ":" in text:
        raise Unsupported("a reference across several sheets")
    return (m[1], m[2]) if m else (None, text)


def _ref(text):
    book = sheet = None
    if "!" in text:
        where, text = text.rsplit("!", 1)
        book, sheet = _where(where)
    if ":" not in text:
        return ("ref", book, sheet, point(text))
    a, b = text.split(":")
    if re.fullmatch(r"\$?[A-Za-z]+", a):  # whole columns
        ca, cb = ((column_index_from_string(p.strip("$").upper()), p[0] == "$") for p in (a, b))
        ca, cb = sorted((ca, cb))
        return ("range", book, sheet, (1, ca[0], True, ca[1]), (None, cb[0], True, cb[1]))
    if re.fullmatch(r"\$?\d+", a):  # whole rows
        ra, rb = sorted((int(p.strip("$")), p[0] == "$") for p in (a, b))
        return ("range", book, sheet, (ra[0], 1, ra[1], True), (rb[0], _LAST_COL, rb[1], True))
    (r1, c1, ar1, ac1), (r2, c2, ar2, ac2) = point(a), point(b)
    (r1, ar1), (r2, ar2) = sorted(((r1, ar1), (r2, ar2)))
    (c1, ac1), (c2, ac2) = sorted(((c1, ac1), (c2, ac2)))
    return ("range", book, sheet, (r1, c1, ar1, ac1), (r2, c2, ar2, ac2))


def _table(text, tables):
    """Table1[Amount], Table1[[#Totals],[Amount]] or Table1[@Amount] as an address."""
    name, inside = text.split("[", 1)
    t = tables.get(name.lower())
    if t is None:
        raise Unsupported(f"the table {name!r}")
    inside = inside[:-1].strip()
    this_row = inside.startswith("@")
    inside = inside[1:].strip() if this_row else inside
    parts = re.findall(r"\[((?:[^\[\]']|'.)*)\]|([:,])", inside) if inside.startswith("[") else [(inside, "")] if inside else []
    areas = {p.lower() for p, _ in parts if p.startswith("#")}
    this_row |= "#this row" in areas
    cols = [re.sub(r"'(.)", r"\1", p) for p, _ in parts if p and not p.startswith("#")]
    if len(cols) > 2 or len(cols) == 2 and (":" not in [s for _, s in parts]) or not areas <= {"#this row", "#all", "#data", "#headers", "#totals"}:
        raise Unsupported(f"the table reference {text!r}")
    try:
        found = [t["columns"][re.sub(r"\s+", " ", c).lower()] for c in cols] or [t["area"][1], t["area"][3]]
    except KeyError:
        raise Unsupported(f"the table column {text!r}") from None
    top, _, bottom, _ = t["area"]
    head, foot = top + t["head"], bottom - t["totals"]  # first and last row of data
    spans = [{"#all": (top, bottom), "#data": (head, foot), "#headers": (top, head - 1), "#totals": (foot + 1, bottom)}[a] for a in areas - {"#this row"}]
    first, last = (min(a for a, _ in spans), max(b for _, b in spans)) if spans else (head, foot)
    if first > last or this_row and spans:
        raise Unsupported(f"the table reference {text!r}")
    c1, c2 = min(found), max(found)
    node = ("range", None, t["sheet"], (first, c1, True, True), (last, c2, True, True))
    return ("row", node) if this_row else ("ref", None, t["sheet"], node[3]) if first == last and c1 == c2 else node


def refs(tree):
    """Every reference in a parsed formula."""
    if tree[0] in {"ref", "range"}:
        yield tree
    for part in tree[1:]:
        if isinstance(part, tuple) and part and isinstance(part[0], str):
            yield from refs(part)
        elif isinstance(part, list):
            for p in part:
                yield from refs(p)


def constants(tree):
    """Rates and factors typed inside the formula: numbers it multiplies or divides by."""
    if tree[0] == "bin":
        for side in tree[2:]:
            core = side[1] if side[0] in {"paren", "pct", "neg"} else side
            if tree[1] in "*/" and core[0] == "num":
                yield core[1] / 100 if side[0] == "pct" else core[1]
            else:
                yield from constants(side)
    elif tree[0] in {"paren", "neg", "pct"}:
        yield from constants(tree[1])
    elif tree[0] == "fn" and tree[1] in {"IF", "IFERROR", "ROUND", "SUM", "MIN", "MAX", "ABS"}:
        for a in tree[2]:
            yield from constants(a)


def to_python(tree, row, col, book_name=lambda b: b, array=False):
    """Python source for the formula as seen from (row, col). `array` marks a formula entered as an array formula.

    Each part is asked for as one value or as an area. A range where one value is expected means, in an ordinary formula,
    the cell of that range on the same row or column; in an array formula, one answer for every cell.
    """
    book_name = book_name if callable(book_name) else lambda b, name=book_name: name
    names = {}

    def at(value, base, name, absolute):
        if value is None:
            return "None"
        if absolute:
            return str(value)
        d = value - base
        return name if d == 0 else f"{name}{d:+d}"

    def where(book, sheet):
        return (f", {sheet!r}" if sheet else "") + (f", {book_name(book)!r}" if book else "")

    def corner(p):
        return f"{at(p[0], row, 'r', p[2])}, {at(p[1], col, 'c', p[3])}"

    def go(t, want="one", mode="array" if array else "cross"):
        """mode: array, cross (the same row or column), forced (array inside an ordinary formula) or refuse."""
        kind, inner = t[0], "refuse" if mode == "cross" and want == "area" else mode
        if kind in {"num", "str", "bool"}:
            return repr(t[1])
        if kind == "err":
            return f"fail({t[1]!r})"
        if kind == "none":
            return "BLANK"
        if kind == "ref":
            return f"x{'.cell' if want == 'area' else ''}({corner(t[3])}{where(t[1], t[2])})"
        if kind == "range":
            place = f"{corner(t[3])}, {corner(t[4])}"
            if want == "one" and mode == "cross":
                return f"x.cross(r, c, {place}{where(t[1], t[2])})"
            if want == "one" and mode == "refuse":
                raise Unsupported("array arithmetic")
            return f"x.range({place}{where(t[1], t[2])})"
        if kind == "row":
            _, book, sheet, a, b = t[1]
            if not a[0] <= row <= b[0]:  # the formula does not stand beside the table
                return "fail('#VALUE!')" if want == "one" else refuse("a table row beside no table")
            here, end = (row, a[1], False, True), (row, b[1], False, True)
            return go(("ref", book, sheet, here) if a[1] == b[1] else ("range", book, sheet, here, end), want, mode)
        if kind == "array":
            return f"Range({[list(r) for r in t[1]]!r})"
        if kind == "var":
            return f"{names[t[1]]}()" if t[1] in names else refuse("LAMBDA")
        if kind == "paren":
            return f"({go(t[1], want, mode)})"
        if kind == "neg":
            return f"-{number(t[1], inner)}"
        if kind == "pct":
            return f"div({go(t[1], 'one', inner)}, 100)"
        if kind == "bin":
            if t[1] in {"+", "-", "*"}:
                a = number(t[2], inner)
                if t[1] != "*" and t[2][0] == "bin" and t[2][1] in {"+", "-"}:
                    a = a[1:-1]  # A1+A2+A3+... would nest deeper than Python allows
                out = f"{a} {t[1]} {number(t[3], inner)}"
                return out if t[1] == "*" else f"({out})"
            a, b = go(t[2], "one", inner), go(t[3], "one", inner)
            return {"/": f"div({a}, {b})", "^": f"power({a}, {b})", "&": f"join({a}, {b})"}.get(t[1], f"compare({a}, {t[1]!r}, {b})")
        return call(t[1], t[2], want, mode, inner)

    def number(t, mode):
        src = go(t, "one", mode)
        return f"num({src})" if t[0] == "str" or t[0] == "fn" and t[1] in _LAZY else src

    def refuse(why):
        raise Unsupported(why)

    def call(name, args, want, mode, inner):
        n = len(args)
        if name in _CHANGES:
            refuse(_CHANGES[name])
        calm = "refuse" if mode == "forced" else mode  # these need Ctrl+Shift+Enter even inside SUMPRODUCT
        if name == "IF" and n in {2, 3}:
            test, yes = go(args[0], "one", "refuse" if mode == "forced" else inner), go(args[1], want, calm)
            no = go(args[2], want, calm) if n == 3 else "False"
            if mode == "array" or _holds(args[0], {"array", "var"}):
                return f"when({test}, lambda: {yes}, lambda: {no})"
            return f"({yes} if truth({test}) else {no})"
        if name == "IFS" and n and n % 2 == 0:
            tree = ("err", "#N/A")
            for i in range(n - 2, -1, -2):
                tree = ("fn", "IF", [args[i], args[i + 1], tree])
            return go(tree, want, mode)
        if name in {"IFERROR", "IFNA"} and n == 2:
            return f"{name}(lambda: {go(args[0], want, calm)}, lambda: {go(args[1], want, calm)})"
        if name in {"CHOOSE", "SWITCH"} and n > 1:
            rest = "".join(f", lambda: {go(a, want, calm)}" for a in args[1:])
            return f"{name}({go(args[0], 'one', 'refuse' if mode == 'forced' else inner)}{rest})"
        if name == "LET" and n % 2 and all(a[0] == "var" for a in args[:-1:2]):
            bound = []
            for var, value in zip(args[:-1:2], args[1::2]):
                source = go(value, "area", mode)
                names[var[1]] = f"v{len(names)}"
                bound.append((names[var[1]], source))
            out = go(args[-1], want, mode)
            for var, source in reversed(bound):
                out = f"(lambda {var}: {out})(hold(lambda: {source}))"
            return out
        if name in _SEES_ERRORS and n == 1:
            return f"{name}(lambda: {go(args[0], 'one', inner)})"
        if name == "HYPERLINK" and n in {1, 2}:
            return go(args[-1], want, mode)
        if name == "SINGLE" and n == 1:
            return go(args[0], "one", "cross")
        if name in {"ROW", "COLUMN"} and n < 2:
            if not args:
                return "r" if name == "ROW" else "c"
            if args[0][0] == "ref" or args[0][0] == "range" and mode == "cross" and want == "one":
                line, column, fixed_r, fixed_c = args[0][3]
                return f"({at(line, row, 'r', fixed_r) if name == 'ROW' else at(column, col, 'c', fixed_c)})"
        if name == "OFFSET" and 3 <= n <= 5 and args[0][0] in {"ref", "range"}:
            if args[0][1]:
                refuse("OFFSET into another file, which works only while that file is open")
            a, b = args[0][3], args[0][4] if args[0][0] == "range" else args[0][3]
            size = [str(b[0] - a[0] + 1), str(b[1] - a[1] + 1)] if args[0][0] == "range" and b[0] else refuse("OFFSET of whole columns") if b[0] is None else ["1", "1"]
            moves = [go(v, "one", inner) for v in args[1:3]]
            size = [go(v, "one", inner) if v[0] != "none" else s for v, s in zip(args[3:], size)] + size[n - 3:]
            named = "".join(f", {k}={v!r}" for k, v in (("sheet", args[0][2]), ("book", args[0][1] and book_name(args[0][1]))) if v)
            size = "" if size == ["1", "1"] else ", " + ", ".join(size)
            return f"x.{'block' if want == 'area' else 'offset'}({corner(a)}, {', '.join(moves)}{size}{named})"
        if name == "INDIRECT" and n == 1:
            return f"x.indirect({go(args[0], 'one', inner)}{', area=True' if want == 'area' else ''})"
        if name == "ANCHORARRAY" and n == 1 and args[0][0] == "ref":
            return f"x.spilled({corner(args[0][3])}{where(*args[0][1:3])})"
        known = _NAMES.get(name, name)
        if known not in runtime.FUNCTIONS or "_" in name or known in _LAZY | {"INDIRECT", "OFFSET"} | _SEES_ERRORS:
            refuse(f"function {name}")
        if name not in _WHOLE_ROWS and any(a[0] == "range" and a[4][1] == _LAST_COL for a in args):
            refuse(f"whole rows in {name}")
        single = getattr(getattr(runtime, known), "single", lambda i: False)
        out = []
        for i, a in enumerate(args):
            if a[0] == "none" and name == "TEXTJOIN" and i == 1:
                out.append("True")  # left out, it means: pass over empty text
            elif single(i):
                value = go(a, "one", inner)
                # A condition that is an error is no failure: it matches cells with that error.
                keeps = name in _CONDITIONS and a[0] not in {"num", "str"}
                out.append(f"kept(lambda: {value})" if keeps else value)
            else:
                force = mode in {"cross", "refuse"} and (name in _ARRAYS or name == "INDEX")
                out.append(go(a, "area", "forced" if force else inner if mode != "cross" else "cross"))
        if name in {"INDEX", "XLOOKUP"} and want == "area":
            out.append("area_=True")
        return f"{known}({', '.join(out)})"

    out = go(tree)
    if len(out) > 60_000 or _depth(out) > 90:
        raise Unsupported("too many levels")
    return out[1:-1] if out.startswith("(") and _wraps(out) else out


def _depth(s):
    """How deep the brackets go. Python stops at 200, and older versions at about 90."""
    deep = most = 0
    for ch in s:
        deep += (ch == "(") - (ch == ")")
        most = max(most, deep)
    return most


def _holds(tree, kinds):
    """Does the formula contain a part of one of these kinds?"""
    parts = [p for x in tree[1:] for p in (x if isinstance(x, list) else [x]) if isinstance(p, tuple) and p and isinstance(p[0], str)]
    return tree[0] in kinds or any(_holds(p, kinds) for p in parts)


def needs_open(tree):
    """The other files whose cells are used by functions that Excel works out only while those files are open."""
    parts = [p for x in tree[1:] for p in (x if isinstance(x, list) else [x]) if isinstance(p, tuple) and p and isinstance(p[0], str)]
    own = {p[1] for p in parts if p[0] in {"ref", "range"} and p[1]} if tree[0] == "fn" and tree[1] in _CONDITIONS | {"COUNTBLANK"} else set()
    return own.union(*map(needs_open, parts))


def _wraps(s):
    """Do the first and last bracket belong together?"""
    depth, quote, i = 0, "", 0
    while i < len(s):
        ch = s[i]
        if quote:
            i += ch == "\\"
            quote = "" if ch == quote else quote
        elif ch in "'\"":
            quote = ch
        else:
            depth += (ch == "(") - (ch == ")")
            if depth == 0:
                return i == len(s) - 1
        i += 1
    return False


def in_words(tree, label):
    """The formula with cell addresses replaced by what the cells are called."""
    def go(t):
        k = t[0]
        if k == "num":
            return f"{t[1]:,}" if t[1] == int(t[1]) else str(t[1])
        if k in {"str", "bool", "err"}:
            return f'"{t[1]}"' if k == "str" else str(t[1])
        if k == "none":
            return ""
        if k in {"ref", "range", "row"}:
            return label(t)
        if k == "array":
            return "{" + "; ".join(", ".join(map(str, r)) for r in t[1]) + "}"
        if k == "var":
            return t[1][6:]
        if k == "paren":
            return f"({go(t[1])})"
        if k == "neg":
            return "-" + go(t[1])
        if k == "pct":
            return go(t[1]) + "%"
        if k == "bin":
            return f"{go(t[2])} {t[1]} {go(t[3])}"
        return f"{t[1]}({', '.join(go(a) for a in t[2])})"
    return go(tree)


def a1(r, c):
    return f"{get_column_letter(c)}{r}"
