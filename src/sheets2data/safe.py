"""Guards against files that are hostile or simply strange.

Three promises: text in a workbook can never become code that runs here, a small file can never fill the memory,
and a formula we write can never send anything out of the workbook.
"""
from __future__ import annotations

import ast
import re
import zipfile
from html import unescape

from . import runtime

MAX_BYTES = 120_000_000   # a workbook unpacked: about 4 GB of memory. The largest of 545 real ones we measured is 28 MB
MAX_JOINED = 2_000_000    # cells inside merged areas and links


class Unsafe(ValueError):
    """Shown to the person."""


# ---- code made from formulas ----

_VIEW = {n for n, v in vars(runtime._View).items() if callable(v) and not n.startswith("_")}  # what x offers: x.range, x.offset
_WORDS = {n for n, v in vars(runtime).items() if callable(v) and not isinstance(v, type) and n != "rule"
          and str(getattr(v, "__module__", "")).startswith("sheets2data.")} | {"BLANK", "Range", "x", "r", "c"}
_SHAPES = (ast.Expression, ast.BinOp, ast.UnaryOp, ast.BoolOp, ast.Compare, ast.IfExp, ast.Call, ast.Lambda, ast.arguments, ast.arg,
           ast.keyword, ast.Constant, ast.Tuple, ast.List, ast.Load, ast.boolop, ast.unaryop, ast.cmpop, ast.Add, ast.Sub, ast.Mult, ast.Div)


def _formula(tree):
    """Only cells, numbers, text and Excel's functions: no imports, no attributes, no Python built-ins."""
    own = {a.arg for n in ast.walk(tree) if isinstance(n, ast.arguments) for a in n.args}
    for n in ast.walk(tree):
        ok = (n.id in _WORDS or n.id in own if isinstance(n, ast.Name) else
              isinstance(n.value, ast.Name) and n.value.id == "x" and n.attr in _VIEW if isinstance(n, ast.Attribute) else
              isinstance(n, _SHAPES))
        if not ok:
            raise Unsafe("A formula in these files could not be turned into safe code, so nothing was run")


def compile_formula(source):
    """The function (x, r, c) for one translated formula, after checking it can only calculate."""
    tree = ast.parse(f"lambda x, r, c: {source}", mode="eval")
    if not isinstance(tree.body, ast.Lambda):
        raise Unsafe("A formula in these files could not be turned into safe code, so nothing was run")
    _formula(tree)
    return eval(compile(tree, "formula", "eval"), vars(runtime))  # a formula cannot assign anything, so all can share this


def check_pipeline(source):
    """Raise unless a generated pipeline is only rules, @rule(...) def name(x, r, c): return a formula, and where named lines belong."""
    for n in ast.parse(source).body:
        if isinstance(n, ast.FunctionDef) and len(n.decorator_list) == 1 and ast.unparse(n.args) == "x, r, c" and not n.returns:
            d, body = n.decorator_list[0], n.body[isinstance(n.body[0], ast.Expr) and isinstance(n.body[0].value, ast.Constant):]
            if isinstance(d, ast.Call) and isinstance(d.func, ast.Name) and d.func.id == "rule" and len(body) == 1 \
                    and isinstance(body[0], ast.Return) and body[0].value:
                for v in [*d.args, *(k.value for k in d.keywords)]:
                    ast.literal_eval(v)
                _formula(body[0].value)
                continue
        elif isinstance(n, ast.Expr) and isinstance(n.value, ast.Constant) or isinstance(n, ast.ImportFrom) and n.module == "sheets2data.runtime":
            continue
        elif isinstance(n, ast.Assign) and re.match(r"LAYOUT( = \{\}$|\[)", ast.unparse(n)):
            target = n.targets[0]
            if len(n.targets) == 1 and isinstance(target, ast.Name):
                continue
            if len(n.targets) == 1 and isinstance(target, ast.Subscript) and isinstance(target.value, ast.Name):
                ast.literal_eval(target.slice if not hasattr(ast, "Index") or not isinstance(target.slice, ast.Index) else target.slice.value)
                ast.literal_eval(n.value)
                continue
        elif ast.unparse(n) == "if __name__ == '__main__':\n    from sheets2data.pipeline import main\n    main(__file__)":
            continue
        raise Unsafe("Text in these files could not be turned into safe code, so nothing was run")


# ---- files ----

_AREA = re.compile(rb"<(?:\w+:)?(?:mergeCell|hyperlink)\s[^>]*?\bref\s*=\s*[\"']([^\"'>]+)[^>]*>")
_ENCODING = re.compile(rb"<\?xml[^>]*?encoding\s*=\s*[\"']([^\"']*)")


def _cells(ref):
    from openpyxl.utils import range_boundaries
    try:
        c1, r1, c2, r2 = range_boundaries(unescape(ref.decode("utf-8", "replace")).replace("$", ""))
        return ((r2 or 1_048_576) - (r1 or 1) + 1) * ((c2 or 16_384) - (c1 or 1) + 1)
    except (ValueError, TypeError):
        return 0


def check_file(path):
    """Raise Unsafe, with a reason a person understands, unless this can be opened without trouble."""
    with open(path, "rb") as f:
        start = f.read(8)
    if start == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise Unsafe("it has a password or is in the old Excel format. Open it in Excel, remove the password and save it as .xlsx")
    if not start.startswith(b"PK"):
        raise Unsafe("it is not an Excel workbook, or it is damaged")
    joined = 0
    with zipfile.ZipFile(path) as z:
        parts = z.infolist()
        if sum(i.file_size for i in parts) > MAX_BYTES or len(parts) > 20_000:
            raise Unsafe("it is too large to open safely. If you trust it, split it or delete unused sheets, then save it again")
        for i in parts:
            with z.open(i) as f:
                chunk, text = f.read(1 << 20), b""
                if chunk.lstrip(b"\xff\xfe\xef\xbb\xbf\0 \t\r\n")[:1] != b"<":
                    continue  # a picture or other data, whatever it is called
                coded = _ENCODING.match(chunk[:500].replace(b"\0", b"").lstrip(b"\xff\xfe\xef\xbb\xbf"))
                if coded and not re.fullmatch(rb"utf-?(8|16)|(us-)?ascii|iso-8859-\d+|windows-\d+", coded[1], re.I):
                    raise Unsafe("part of it is not written the way Excel writes files, so it was left alone")
                while chunk:
                    text += chunk.replace(b"\0", b"")
                    joined += sum(map(_cells, _AREA.findall(text)))
                    if joined > MAX_JOINED:
                        raise Unsafe("it merges or links an enormous area of empty cells. Unmerge it in Excel and save it again")
                    cut = text.rfind(b"<")
                    rest = text[cut:] if cut >= 0 and b">" not in text[cut:] else b""
                    # An entity can unfold into gigabytes. Excel never writes one.
                    if b"<!ENTITY" in text or len(rest) > 1 << 20:
                        raise Unsafe("part of it is not written the way Excel writes files, so it was left alone")
                    text, chunk = rest, f.read(1 << 20)


# ---- formulas we write ----

_REACHES_OUT = {"WEBSERVICE", "HYPERLINK", "IMAGE", "RTD", "CALL", "REGISTER", "REGISTER.ID", "EXEC", "COPILOT", "PY", "TRANSLATE",
                "DETECTLANGUAGE", "STOCKHISTORY", "SQL.REQUEST"}
_MANY_CELLS = set("""FILTER UNIQUE SORT SORTBY SEQUENCE RANDARRAY VSTACK HSTACK TAKE DROP EXPAND CHOOSECOLS CHOOSEROWS TOCOL TOROW WRAPCOLS
    WRAPROWS TEXTSPLIT LET LAMBDA MAP REDUCE SCAN BYROW BYCOL MAKEARRAY GROUPBY PIVOTBY TRIMRANGE""".split())
_NEWER = set("""AGGREGATE CEILING.MATH CONCAT COVARIANCE.P COVARIANCE.S DAYS FLOOR.MATH FORECAST.LINEAR FORMULATEXT IFNA IFS ISFORMULA ISOWEEKNUM
    MAXIFS MINIFS MODE.SNGL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.INC QUARTILE.EXC
    QUARTILE.INC RANK.AVG RANK.EQ SHEET SHEETS STDEV.P STDEV.S SWITCH TEXTAFTER TEXTBEFORE TEXTJOIN UNICHAR UNICODE VAR.P VAR.S XLOOKUP
    XMATCH XOR""".split())  # Excel only knows these in a file as _xlfn.NAME
_QUOTED = re.compile(r"""("(?:[^"]|"")*")|'((?:[^']|'')+)'!?""")  # text, or a sheet name. One pass, so neither can hide in the other


def new_formula(text, sheets, links=0):
    """The formula as Excel stores it. Raises Unsafe if Excel could not open it or it reaches outside the workbook."""
    names = [m[2] for m in _QUOTED.finditer(text) if m[2]]
    bare = _QUOTED.sub(lambda m: "" if m[2] else "#T" if m[0].startswith('"#') else "T", text)  # what is left when both are taken out
    known = {s.lower() for s in sheets}
    for name in names:
        plain = re.sub(r"^\[(\d+)\]", lambda m: "" if 1 <= int(m[1]) <= links else m[0], name.replace("''", "'"))
        if plain.lower() not in known and re.search(r"[\[\]/\\|]", plain):
            raise Unsafe(f"{text[:80]!r} points at another file or program, which is not allowed in a changed file")
    outside = [n for n in re.findall(r"\[([^\[\]]*)\][\w.]+!", bare) if not (n.isdigit() and 1 <= int(n) <= links)]
    names = {n.upper().replace("_XLFN.", "").replace("_XLWS.", "") for n in re.findall(r"([A-Za-z_][\w.]*)\s*\(", bare)}
    if re.search(r"HYPERLINK\s*\(\s*#T", bare, re.I) and len(re.findall(r"HYPERLINK\s*\(", bare, re.I)) == 1:
        names.discard("HYPERLINK")  # a link to a place in the same file
    if outside or "|" in bare or "\\\\" in bare or names & _REACHES_OUT or any(n.startswith("IMPORT") for n in names):
        raise Unsafe(f"{text[:80]!r} can open or send something outside the workbook, which is not allowed in a changed file")
    if many := names & _MANY_CELLS:
        raise Unsafe(f"{', '.join(sorted(many))} cannot be written here, because Excel needs to enter it itself")
    deep = 0
    for ch in bare:
        deep += (ch == "(") - (ch == ")")
        if deep < 0:
            break
    if deep or re.search(r"[\"'\x00-\x08]", bare) or len(text) > 8000 or not bare.strip("= "):
        raise Unsafe(f"{text[:80]!r} is not a complete formula")
    out, at = [], 0
    for m in [*_QUOTED.finditer(text), None]:  # leave text and sheet names alone
        part = text[at:m.start() if m else len(text)]
        out += [re.sub(r"(?<![\w.])([A-Za-z][\w.]*)(?=\()", lambda k: "_xlfn." + k[1].upper() if k[1].upper() in _NEWER else k[1], part),
                m[0] if m else ""]
        at = m.end() if m else at
    return "".join(out)
