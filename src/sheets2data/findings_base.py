"""What the checks share: the findings themselves, and small questions about a cell, a row or a formula."""
from __future__ import annotations

import datetime as dt
import re
from collections import defaultdict
from dataclasses import dataclass, field

from .formula import Unsupported, a1, refs, to_python
from .runtime import ExcelError, Run
from .safe import Unsafe, compile_formula
from .values import Unsure

TITLES = {
    "typed_over": "Formula replaced by a typed number",
    "odd_formula": "Formula differs from its neighbours",
    "short_total": "Total misses a row",
    "counted_twice": "Total counts some rows twice",
    "short_range": "Formula stops before the end of the list",
    "wrong_total": "Typed total does not equal its parts",
    "failed_check": "Check does not come to zero",
    "text_number": "Number stored as text, so totals skip it",
    "loose_lookup": "Lookup can return the wrong row",
    "added_number": "Extra amount typed onto a formula",
    "wrong_rows": "Pasted figures are on the wrong rows",
    "stale_copy": "Pasted figure no longer matches its source",
    "manual_copy": "Figures copied by hand between files",
    "two_definitions": "Same name, different numbers",
    "name_mismatch": "Same thing, spelled differently",
    "not_in_list": "Missing from the master list",
    "buried_number": "Fixed number buried in a formula",
    "error_cell": "Cell shows an error",
    "broken_link": "Formula has lost what it pointed at",
    "repeated_row": "Same row entered more than once",
    "text_date": "Date stored as text",
    "odd_date": "Date out of order",
    "turned_date": "Excel turned this into a date",
    "negative_time": "Ends before it starts",
    "repeated_period": "One period twice, another missing",
    "list_differs": "Differs from the reference list",
    "size_slip": "Number far too big or too small",
    "sign_slip": "Plus and minus mixed up",
    "opening_gap": "Does not start where the last one ended",
    "not_counted": "Row that no line of the summary picks up",
    "big_jump": "Figure far from last time",
    "not_updated": "Figure not changed since last time",
    "files_disagree": "Two files give different figures",
    "hidden_row": "Total includes a hidden row",
    "unused_sheet": "Sheet nothing uses",
}
WRONG = {"typed_over", "odd_formula", "short_total", "counted_twice", "short_range", "wrong_total", "failed_check", "text_number", "loose_lookup",
         "added_number", "wrong_rows", "stale_copy", "error_cell", "broken_link", "repeated_row", "text_date",
         "odd_date", "turned_date", "negative_time", "repeated_period", "list_differs", "size_slip", "sign_slip", "opening_gap", "not_counted", "big_jump", "not_updated", "files_disagree", "hidden_row"}  # these can make a figure wrong


@dataclass
class Finding:
    kind: str
    cells: list          # "file › Sheet!A1"
    detail: str
    fixes: list = field(default_factory=list)  # (series, period, sheet, row, col, formula text or ("copy", ...))
    id: str = ""

    @property
    def title(self):
        return TITLES[self.kind]


@dataclass
class Handoff:
    """A block pasted every period from one file into another."""
    src: tuple  # (series, sheet, row, col) of the first cell
    dst: tuple
    size: int   # rows


def _translate(folder, book, sheet, src, dst):
    """The formula at src, moved to dst as Excel's copy and paste would. None if that runs off the sheet, or for an array formula, which cannot be
    copied cell by cell."""
    from openpyxl.formula.translate import Translator, TranslatorError
    if src in book.sheets[sheet].arrays:
        return None
    try:
        return Translator(book.sheets[sheet].formulas[src], origin=a1(*src)).translate_formula(a1(*dst))
    except TranslatorError:
        return None


def _fmt(v):
    if hasattr(v, "strftime"):
        return f"{v.day} {v.strftime('%b %Y')}"
    if not _number(v):
        return str(v)
    return f"{v:.3g}" if 0 < abs(v) < 0.1 else f"{v:,.2f}".rstrip("0").rstrip(".")


def _sheets(folder):
    for series, versions in folder.series.items():
        for period, b in versions.items():
            for name, sh in b.sheets.items():
                yield series, period, b, name, sh


def _number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _count(n, one, many=None):
    return f"{n:,} {one if n == 1 else many or one + 's'}"


def _walk(tree):
    """Every part of a parsed formula."""
    yield tree
    for part in tree[1:]:
        for t in part if isinstance(part, list) else [part] if isinstance(part, tuple) and part and isinstance(part[0], str) else []:
            yield from _walk(t)


def _value(b, name, r, c, tree):
    """What this formula gives in this cell, from the figures saved in the file. None if it cannot be worked out."""
    try:
        if tree is None or any(t[1] for t in refs(tree)):
            return None
        fn = compile_formula(to_python(tree, r, c))
    except (Unsupported, SyntaxError, Unsafe):
        return None
    run = Run({(b.series, s): sh.values for s, sh in b.sheets.items()}, [])  # every cell as saved, so only this formula is worked out
    run.logic[b.series, name, r, c] = fn
    v = run.value(b.series, name, r, c)
    return None if isinstance(v, (ExcelError, Unsure)) else v


def _source(folder, b, name, r, c):
    """The formula written relative to its cell, so that copies of one formula look the same. None if it cannot be read."""
    if not hasattr(folder, "sources_"):
        folder.sources_ = {}
    at = (b.name, name, r, c)
    if at not in folder.sources_:
        folder.sources_[at] = folder.python(b, name, r, c)[0]
    return folder.sources_[at]


def _would_be(folder, b, name, src, cell):
    """What the formula at src would give if it were copied to this cell."""
    moved = _translate(folder, b, name, src, cell)
    return _value(b, name, *cell, folder.tree(moved, b)) if moved else None


def _split_added(tree):
    """A sum taken apart: (the formula without the plain numbers added to it, those numbers)."""
    if tree[0] == "num":
        return None, [tree[1]]
    if tree[0] != "bin" or tree[1] not in "+-":
        return tree, []
    left, a = _split_added(tree[2])
    right, b = _split_added(tree[3])
    b = [-k for k in b] if tree[1] == "-" else b
    if left is None or right is None:
        return left or (("neg", right) if right and tree[1] == "-" else right), a + b
    return ("bin", tree[1], left, right), a + b


def _by_book(kind, hits):
    """One finding per workbook: the same list is often copied to several sheets."""
    out = []
    for group in hits.values():
        cells = [c for g in group for c in g[1]]
        out.append(Finding(kind, cells, group[0][2] + (f". The same on {', '.join(g[0] for g in group[1:6])}" if len(group) > 1 else ""),
                           [f for g in group for f in (g[3] if len(g) > 3 else ())]))
    return out


def _sheet(b, name):
    return next((sh for n, sh in b.sheets.items() if n.lower() == name.lower()), None)


_TOTAL = re.compile(r"\s*(grand |sub-?)?totals?\b", re.I)


def _reads(tree, sheet):
    """The cells of this workbook a formula reads, leaving out very long ranges."""
    for t in refs(tree):
        if t[0] == "ref" and not t[1]:
            yield (t[2] or sheet, *t[3][:2])
        elif t[0] == "range" and not t[1] and t[4][0] and (t[4][0] - t[3][0] + 1) * (t[4][1] - t[3][1] + 1) <= 500:
            yield from ((t[2] or sheet, r, c) for r in range(t[3][0], t[4][0] + 1) for c in range(t[3][1], t[4][1] + 1))


_BASIS = re.compile(r"ytd|year|annual|quarter|\bq[1-4]\b|week|budget|plan|forecast|target|prior|previous|last|cumulative|to date|per |average|avg|%|percent|variance|difference|change", re.I)


def _basis(sh, r, c):
    """What a figure is measured on, from the words of its heading: a month, a year to date, a budget, a percentage."""
    return {w.lower().strip() for w in _BASIS.findall(f"{sh.header(r, c)} {sh.row_label(r, c)}")}


_NOTE = re.compile(r"\b(notes?|comments?|remarks?|reasons?|explanation)\b", re.I)
_SUMMARY = re.compile(r"\s*(grand |sub-?)?(totals?|sum|average|mean|balance|net|month|year)\b", re.I)


def _note(sh, r, c):
    """What the owner wrote on this row to the right of the cell, if anything."""
    for k in range(c + 1, sh.cols + 1):
        v = sh.values.get((r, k))
        if isinstance(v, str) and (r, k) not in sh.formulas and len(v.strip()) > 3 and (_NOTE.search(_head(sh, r, k)) or len(v) >= 25 and " " in v.strip()):
            return v.strip()
    return ""


def _head(sh, r, c):
    v = _head_value(sh, r, c)
    return v if isinstance(v, str) else ""


def _head_value(sh, r, c):
    """The nearest text or date above a cell, in the file's own words."""
    if not hasattr(sh, "heads"):
        sh.heads = defaultdict(list)
        for (q, k), v in sorted(sh.values.items()):
            if (q, k) not in sh.formulas and (isinstance(v, str) and v.strip() or isinstance(v, (dt.date, dt.datetime))):
                sh.heads[k].append((q, v))
    top = sh.header_row
    if top and top < r and sh.values.get((top, c)) is not None:
        return sh.values[top, c]
    above = [v for q, v in sh.heads.get(c, ()) if q < r]
    return above[-1] if above else ""


def _tables(sh):
    """The tables of a sheet from top to bottom, as (heading row, last row). A new one starts at a row of headings below an empty row."""
    if not hasattr(sh, "tables_"):
        rows = defaultdict(list)
        for (r, c), v in sh.values.items():
            if v not in (None, ""):
                rows[r].append((c, v))

        def heads(r):
            return len(rows[r]) >= 2 and all((r, c) not in sh.formulas and (isinstance(v, (str, dt.date)) or v in range(1990, 2100)) for c, v in rows[r]) \
                and any(isinstance(v, str) for _, v in rows[r])
        first = sh.header_row or next((r for r in sorted(rows) if heads(r)), None)
        tops = [first] if first else []
        for r in sorted(rows):
            above = r - 2 if r - 1 in rows and len(rows[r - 1]) == 1 else r - 1  # a title may stand between the empty row and the headings
            if first and r > first + 1 and above not in rows and heads(r) and r + 1 in rows and not heads(r + 1):
                tops.append(r)
        sh.tables_ = [(top, (tops[i + 1] if i + 1 < len(tops) else sh.rows + 1) - 1) for i, top in enumerate(tops)]
    return sh.tables_


def _heading(sh, r, c):
    """The heading of a cell in its own table."""
    top = next((t for t, end in _tables(sh) if t < r <= end), None)
    v = sh.values.get((top, c)) if top else None
    return v.strftime("%b %Y") if hasattr(v, "strftime") else str(v).strip() if v not in (None, "") else sh.header(r, c)


_MONTH = re.compile(r"(?<![a-z])(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)(?:uary|ruary|ch|il|e|y|ust|t|tember|ober|ember)?(?![a-z])|\b20\d\d-(\d\d)\b", re.I)
_MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split()


def _months(*texts):
    """The months these words name: {3} for 'Stock Mar'."""
    return {int(m[2]) if m[2] else _MONTHS.index(m[1].lower()) + 1 for t in texts for m in _MONTH.finditer(str(t))}


def _typed_columns(sh):
    """{column: [(row, number)]} for the numbers typed below the headings, leaving out totals."""
    if not hasattr(sh, "typed_cols"):
        sh.typed_cols = defaultdict(list)
        for (r, c) in sorted(sh.values):
            v = sh.typed(r, c)
            if v is not None and r > (sh.header_row or 0) and not _SUMMARY.match(sh.row_label(r, c)):
                sh.typed_cols[c].append((r, v))
    return sh.typed_cols


def _digits(v):
    return len(f"{abs(v):.10g}".replace(".", "").strip("0"))


def _calls(tree):
    return [t for t in _walk(tree) if t[0] == "fn" and t[1] in {"SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS"}] if tree else []


def _code(v):
    return str(int(v)) if isinstance(v, float) and v.is_integer() else str(v).strip().casefold()


def _cell(b, name, t):
    if t[0] != "ref" or t[1]:
        return None
    sh = next((sh for n, sh in b.sheets.items() if n.lower() == (t[2] or name).lower()), None)
    return sh.values.get(t[3][:2]) if sh else None


def _keys(sh, r1, r2, c):
    store = sh.__dict__.setdefault("lookup_keys", {})
    if (r1, r2, c) not in store:
        store[r1, r2, c] = {v.strip().casefold(): v for r in range(r1, (r2 or sh.rows) + 1) if isinstance(v := sh.values.get((r, c)), str)}
    return store[r1, r2, c]


_GIVEN_BACK = re.compile(r"credit|refund|revers|return|correct|adjust|omit|discount|rebate|write.?off|cancel|recharge|transfer|less\b|cn\b", re.I)
_DOCUMENT = re.compile(r"\b(invoice|inv|order|po|transaction|trans|receipt|ref|reference|document|doc|voucher|cheque|bill|payment)\b", re.I)


def _date(v):
    return v if isinstance(v, dt.datetime) else dt.datetime(v.year, v.month, v.day) if isinstance(v, dt.date) else None


def _same_kind(sh, r, q, c):
    """Do two rows share a repeated text, such as an account or a supplier?"""
    return any(isinstance(v := sh.values.get((r, k)), str) and len(v) > 2 and sh.values.get((q, k)) == v for k in range(1, sh.cols + 1) if k != c)
