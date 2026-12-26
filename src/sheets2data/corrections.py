"""Write corrected copies of workbooks. The originals are never changed."""
from __future__ import annotations

from pathlib import Path

import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE, Cell
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill

from .tools import ToolError

YELLOW = PatternFill("solid", fgColor="FFF2CC")


class Covered(Cell):
    """A cell with content that lies under a merged cell, where nobody sees it but formulas can still read it."""


def open_copy(path, book):
    """The workbook, open for changes. `book` is what we read from the original: openpyxl gets two kinds of cell wrong."""
    wb = openpyxl.load_workbook(path, keep_vba=Path(path).suffix.lower() == ".xlsm", rich_text=True)
    for ws in wb.worksheets:
        for column in ws.column_dimensions.values():
            if column.width == 0:  # hidden by making it narrow. Without this it would come back into view
                column.hidden = True
        sheet = book.sheets.get(ws.title)
        if sheet is None:
            continue
        for (r, c), cell in list(ws._cells.items()):
            had = sheet.formulas.get((r, c), sheet.values.get((r, c)))
            if had is None and cell.hyperlink:
                cell.value = None  # openpyxl writes the address of the link into the empty cell
            elif had is not None and type(cell).__name__ == "MergedCell" and (r, c) not in getattr(sheet, "arrays", ()):
                ws._cells[r, c] = under = Covered(ws, r, c, style_array=cell._style)
                under.value = had
                if under.data_type == "f" and (r, c) not in sheet.formulas:
                    under.data_type = "s"
    return wb


def put(cell, value, note="", text=False):
    """Write one cell and mark it yellow. The note keeps the old value and any comment that was there.

    With text=True a value starting with = stays text, so words from one file cannot become a formula in another.
    """
    old = cell.value
    cell.value = value
    if text and cell.data_type == "f":
        cell.data_type, cell.quotePrefix = "s", True
    cell.fill = YELLOW
    if note:
        was = "empty" if old is None else str(getattr(old, "text", None) or old)[:1000]
        earlier = f"\n\nEarlier comment: {cell.comment.text}" if cell.comment else ""
        cell.comment = Comment(ILLEGAL_CHARACTERS_RE.sub("", f"{note}. Was: {was}{earlier}"), "sheets2data")


def write_copies(ws, ids, out):
    """Apply the fixes of these findings to copies in `out`. Returns the files written."""
    chosen = [ws.finding(i) for i in ids]
    if unknown := [i for i, f in zip(ids, chosen) if f is None]:
        raise ToolError(f"No finding {', '.join(unknown)}")
    if none := [f.id for f in chosen if not f.fixes]:
        raise ToolError(f"{', '.join(none)} needs a decision or a process change; there is no cell to correct")
    out = Path(out).resolve()
    if out in {Path(ws.path).resolve(), *(b.path.resolve().parent for b in ws.folder.books)}:
        raise ToolError("Choose an output folder that does not hold any of the originals")
    books = {}
    for f in chosen:
        for series, period, sheet, r, c, new in f.fixes:
            book = ws.folder.series[series][period]
            if book.path not in books:
                books[book.path] = open_copy(book.path, book)
            copied = isinstance(new, tuple)
            if copied:
                _, s2, n2, r2, c2 = new
                new = ws.folder.at(s2, period).sheets[n2].values[r2, c2]
            put(books[book.path][sheet].cell(r, c), new, f.title, text=copied)
    out.mkdir(parents=True, exist_ok=True)
    files = []
    for path, wb in books.items():
        wb.save(out / path.name)
        files.append(out / path.name)
    return files
