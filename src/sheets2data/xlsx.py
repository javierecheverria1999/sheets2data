"""Read an .xlsx file: every cell's saved value and formula in one pass.

openpyxl finds the sheets, styles, names and links. The cells are read here, because openpyxl has to load a workbook twice to
give both values and formulas, builds an object for each cell, and leaves out where arrays spill and which rows are hidden.
"""
from __future__ import annotations

import re
import warnings
from xml.etree.ElementTree import iterparse

from openpyxl.packaging.relationship import get_dependents, get_rels_path
from openpyxl.reader.excel import ExcelReader
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.utils.datetime import WINDOWS_EPOCH, from_excel, from_ISO8601
from openpyxl.xml.functions import fromstring

from .formula import Unsupported, parse, point, tokens
from .runtime import LAST_ROW, Cells

_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_ROW, _FORMULA, _VALUE, _INLINE, _TEXT, _RUN = (_MAIN + t for t in ("row", "f", "v", "is", "t", "r"))
_SUBTOTAL = re.compile(r"\b(?:SUBTOTAL|AGGREGATE)\(", re.I)
_COLS = {get_column_letter(i): i for i in range(1, 16_385)}
_LETTERS = {i: s for s, i in _COLS.items()}


def _string(node):
    """Plain or formatted text, without phonetic hints."""
    return "".join(t.text or "" for part in node if part.tag in {_TEXT, _RUN}
                   for t in ([part] if part.tag == _TEXT else part.findall(_TEXT)))


def _area(ref):
    """The corners of a formula that fills several cells."""
    c1, r1, c2, r2 = range_boundaries(ref)
    if (r2 - r1 + 1) * (c2 - c1 + 1) > 2_000_000:
        raise ValueError("a formula that fills millions of cells")
    return c1, r1, c2, r2


class _Skeleton(ExcelReader):
    """The parts of a workbook around the cells."""

    def read_strings(self):
        part = self.package.find("application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml")
        if part is not None:
            with self.archive.open(part.PartName[1:]) as src:
                for _, node in iterparse(src):
                    if node.tag == _MAIN + "si":
                        self.shared_strings.append(_string(node).replace("x005F_", ""))
                        node.clear()

    def read_properties(self): pass
    def read_custom(self): pass
    def read_theme(self): pass


def shifter(text, row, col):
    """A function (row, col) -> the formula in (row, col), as if copied there by Excel."""
    pieces = []
    for kind, tok in tokens(text, keep_space=True):
        if kind != "ref":
            pieces.append(tok)
            continue
        where, at = tok.rsplit("!", 1) if "!" in tok else ("", tok)
        pieces.append(where + "!" if where else "")
        for i, p in enumerate(at.split(":")):
            if i:
                pieces.append(":")
            if p.strip("$").isdigit():
                pieces.append((int(p.strip("$")), None, p[0] == "$", True))
            elif p.strip("$").isalpha():
                pieces.append((None, column_index_from_string(p.strip("$").upper()), True, p[0] == "$"))
            else:
                pieces.append(point(p))
    fixed = []
    for p in pieces:  # join the text between references once, not for every cell
        if isinstance(p, str) and fixed and isinstance(fixed[-1], str):
            fixed[-1] += p
        else:
            fixed.append(p)

    def moved(r, c):
        dr, dc, out = r - row, c - col, []
        for p in fixed:
            if type(p) is str:
                out.append(p)
                continue
            r2, c2, stay_r, stay_c = p
            if c2 is not None:
                name = _LETTERS.get(c2 if stay_c else c2 + dc)
                if name is None:
                    out.append("#REF!")
                    continue
                out.append("$" + name if stay_c else name)
            if r2 is not None:
                n = r2 if stay_r else r2 + dr
                out.append(f"${n}" if stay_r else str(n) if n > 0 else "#REF!")
        return "=" + "".join(out)
    return moved


def _cells(src, strings, dates, spans, epoch):
    """(values, formulas, arrays, groups) of one sheet."""
    values, formulas, arrays, shared, groups, seen = Cells(), {}, {}, {}, {}, {}
    hidden, subtotals, filtered, row = set(), {}, False, 0
    for _, node in iterparse(src):
        tag = node.tag
        if tag != _ROW:
            if tag == _MAIN + "filterColumn":
                filtered = True
            continue
        row = int(float(node.get("r", row + 1)))
        if not 0 < row <= LAST_ROW:
            raise ValueError("a row Excel does not have")
        if node.get("hidden") in {"1", "true"}:
            hidden.add(row)
        col = 0
        for cell in node:
            ref = cell.get("r")
            col = _COLS[ref.rstrip("0123456789")] if ref else col + 1
            kind, v, f = cell.get("t", "n"), None, None
            for part in cell:
                if part.tag == _VALUE:
                    v = part.text
                elif part.tag == _FORMULA:
                    f = part
                elif part.tag == _INLINE:
                    v = _string(part)
            if v is not None and v != "":
                if kind == "n":
                    v = float(v) if "." in v or "E" in v or "e" in v else int(v)
                    style = cell.get("s")
                    if style in dates:
                        key = v, style in spans
                        if key not in seen:
                            try:
                                seen[key] = from_excel(v, epoch, timedelta=key[1])
                            except (OverflowError, ValueError):
                                seen[key] = "#VALUE!"  # Excel shows ##### for a date before 1900
                        v = seen[key]
                elif kind == "s":
                    v = strings[int(v)]
                elif kind == "b":
                    v = v != "0"
                elif kind == "d":
                    v = from_ISO8601(v)
            elif f is None or kind != "str":
                v = None  # for a formula that gives text, no value means empty text
            else:
                v = ""
            at = row, col
            if f is not None:
                how, text = f.get("t"), f.text or ""
                if how == "shared":
                    group = f.get("si")
                    if text:
                        try:
                            shared[group] = shifter(text, row, col)
                        except Unsupported:
                            shared[group] = None
                        formulas[at] = "=" + text
                    elif group in shared:
                        formulas[at] = shared[group](row, col) if shared[group] else "=(a copy of a formula that cannot be read)"
                    if shared.get(group):
                        groups[at] = group
                elif how == "dataTable":
                    c1, r1, c2, r2 = _area(f.get("ref"))
                    for r in range(r1, r2 + 1):
                        for c in range(c1, c2 + 1):
                            formulas[r, c] = "={what-if table}"
                elif text:
                    formulas[at] = "=" + text
                    if how == "array":
                        c1, r1, c2, r2 = _area(f.get("ref") or ref)
                        for r in range(r1, r2 + 1):
                            for c in range(c1, c2 + 1):
                                arrays[r, c] = (r1, c1, r2, c2, cell.get("cm") is not None)
                                formulas[r, c] = "=" + text
                if at in formulas:
                    values[at] = v
                    if _SUBTOTAL.search(formulas[at]):
                        subtotals[at] = _whole_subtotal(formulas[at])
            if v is not None:
                values[at] = v
        node.clear()
    if len({c for _, c in values}) * max((r for r, _ in values), default=0) > 100_000_000:
        raise ValueError("cells scattered over an enormous area")
    for at in formulas.keys() - values.keys():
        values[at] = None
    values.hidden, values.subtotals, values.filtered = frozenset(hidden), subtotals, filtered
    return values, formulas, arrays, groups


def _whole_subtotal(text):
    """"pure" when the formula is one subtotal and nothing else. Excel's treatment of longer ones is not documented."""
    try:
        tree = parse(text)
    except Unsupported:
        return "mixed"
    return "pure" if tree[0] == "fn" and tree[1] in {"SUBTOTAL", "AGGREGATE"} else "mixed"


class Names(dict):
    """Named ranges, lower case, to the text they stand for. A name of one sheet only is also there as "sheet!name"."""

    def __init__(self):
        super().__init__()
        self.tables = {}


def _names(wb):
    out, unclear = Names(), set()
    for name, d in wb.defined_names.items():
        out[name.lower()] = d.attr_text
    for ws in wb.worksheets:
        for name, d in ws.defined_names.items():
            low = name.lower()
            unclear |= {low} if low in out and out[low] != d.attr_text else set()
            out.setdefault(low, d.attr_text)
            out[f"{ws.title}!{name}".lower()] = d.attr_text
    for low in unclear:  # it means something else depending on the sheet
        del out[low]
    return out


def _tables(reader, ws):
    path = get_rels_path(ws._worksheet_path)
    if path not in reader.valid_files:
        return
    for rel in get_dependents(reader.archive, path):
        if rel.Type.endswith("/table") and rel.target in reader.valid_files:
            t = fromstring(reader.archive.read(rel.target))
            c1, r1, c2, r2 = range_boundaries(t.get("ref"))
            names = [re.sub(r"_x([\da-fA-F]{4})_", lambda m: chr(int(m[1], 16)), c.get("name")) for c in t.iter(_MAIN + "tableColumn")]
            yield (t.get("displayName") or t.get("name")).lower(), {
                "sheet": ws.title, "area": (r1, c1, r2, c2), "head": int(t.get("headerRowCount", 1)), "totals": int(t.get("totalsRowCount", 0)),
                "columns": {re.sub(r"\s+", " ", n).strip().lower(): c1 + i for i, n in enumerate(names)},
                "filtered": any(True for _ in t.iter(_MAIN + "filterColumn"))}


def _saved_links(wb):
    """What each linked file held when Excel last looked: {"1": (file name, {sheet: Cells})}."""
    out = {}
    for i, link in enumerate(getattr(wb, "_external_links", []), 1):
        sheets, book = {}, link.externalBook
        titles = [getattr(s, "val", s) for s in book.sheetNames.sheetName] if book and book.sheetNames else []
        for data in book.sheetDataSet.sheetData if book and book.sheetDataSet else []:
            if data.sheetId >= len(titles) or data.refreshError:
                continue
            cells = sheets[titles[data.sheetId]] = Cells()
            for row in data.row:
                for c in row.cell:
                    if c.v is None:
                        continue
                    v = {"b": lambda x: x != "0", "str": str, "e": str}.get(c.t, float)(c.v)
                    letters = c.r.rstrip("0123456789")
                    cells[int(c.r[len(letters):]), _COLS[letters]] = v
        out[str(i)] = (str(link.file_link.Target), sheets)
    return out


def read(path):
    """(sheets, names, links, counts from 1904): sheets are (title, visible, values, formulas, arrays, groups)."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        reader = _Skeleton(path, read_only=True)
        reader.read()
        wb = reader.wb
        try:
            names, sheets = _names(wb), []
            dates, spans = {str(i) for i in wb._date_formats}, {str(i) for i in wb._timedelta_formats}
            for ws in wb.worksheets:
                with reader.archive.open(ws._worksheet_path) as src:
                    values, *rest = _cells(src, reader.shared_strings, dates, spans, wb.epoch)
                for name, table in _tables(reader, ws):
                    names.tables[name] = table
                    values.filtered |= table["filtered"]
                sheets.append((ws.title, ws.sheet_state == "visible", values, *rest))
            return sheets, names, _saved_links(wb), wb.epoch != WINDOWS_EPOCH
        finally:
            reader.archive.close()
