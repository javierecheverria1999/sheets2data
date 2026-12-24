"""Write four invented companies' Excel folders into bench/fair_test, with an answer sheet for a blind test.

    python bench/fair_test/make.py

SEALED: do not read this file, the workbooks or answers.json while working on the tool, or the test stops being fair.

How it works. Each company is a function that writes its workbooks from invented data. A mistake is a place in that code
that asks `on("Q03")`. Building with no mistakes gives the right workbooks; building with one gives everything that this one
mistake changes; building with all of them gives the files that are saved. So the answer sheet is calculated, not typed.
Formula results are worked out by the small calculator below. Needs xlsxwriter. The same run always gives the same files.
"""
import datetime as dt
import json
import random
import re
import shutil
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import xlsxwriter

OUT = Path(__file__).parent
ON = set()  # the mistakes switched on in this build
MISTAKES, ODDITIES, MODEL = {}, {}, {}


def on(key):
    return key in ON


# ---------------------------------------------------------------- calculator

TOKEN = re.compile(r"""\s*(?:
    (?P<ref>(?:(?:'[^']+'|[A-Za-z_]\w*)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?(?![\w(]))
  | (?P<cols>(?:(?:'[^']+'|[A-Za-z_]\w*)!)?\$?[A-Z]{1,3}:\$?[A-Z]{1,3}(?!\w))
  | (?P<num>\d+(?:\.\d+)?)
  | (?P<text>"(?:[^"]|"")*")
  | (?P<fn>[A-Z][A-Z0-9]*)\(
  | (?P<bool>TRUE|FALSE)
  | (?P<op><>|<=|>=|[-+*/&=<>(),]))""", re.X)


class CellError(Exception):
    pass


def letter(col):
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


def number(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def serial(value):
    """What Excel stores for a date or a time."""
    if isinstance(value, dt.time):
        return (value.hour * 60 + value.minute) / 1440
    if isinstance(value, dt.date):
        return (value - dt.date(1899, 12, 30)).days
    return value


def xlround(x, places=0):
    step = Decimal(1).scaleb(-int(places))
    return float(Decimal("%.15g" % x).quantize(step, ROUND_HALF_UP))


def num(x):
    if x is None or x == "":
        if x == "":
            raise CellError("#VALUE!")
        return 0.0
    if isinstance(x, str):
        try:
            return float(x.replace(",", ""))
        except ValueError:
            raise CellError("#VALUE!")
    return float(x)


def matches(value, criterion):
    """The test SUMIFS and COUNTIFS apply to one cell."""
    op, target = "=", criterion
    if isinstance(criterion, str):
        op, target = re.match(r"(<>|<=|>=|<|>|=)?(.*)", criterion, re.S).groups()
        op = op or "="
        try:
            target = float(target)
        except ValueError:
            pass
    if isinstance(target, str):
        same = isinstance(value, str) and value.lower() == target.lower() or value is None and target == ""
        return same if op == "=" else not same
    if isinstance(value, str) and op == "=":  # Excel lets a number typed as text match here
        try:
            value = float(value)
        except ValueError:
            return False
    if not isinstance(value, (int, float)):
        return op == "<>"
    return {"=": value == target, "<>": value != target, "<": value < target, ">": value > target,
            "<=": value <= target, ">=": value >= target}[op]


class Range:
    def __init__(self, book, sheet, r1, c1, r2, c2):
        self.book, self.sheet, self.box = book, sheet, (r1, c1, r2, c2)

    def cells(self):
        r1, c1, r2, c2 = self.box
        return [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

    def values(self):
        return [self.book.value(self.sheet, r, c) for r, c in self.cells()]

    def numbers(self):
        return [v for v in self.values() if isinstance(v, (int, float)) and not isinstance(v, bool)]


class Formula:
    """Reads a formula left to right and works it out as it goes. IF and IFERROR only work out the part they need."""

    def __init__(self, book, sheet, text):
        self.book, self.sheet, self.tokens, self.i = book, sheet, [], 0
        pos = 1
        while pos < len(text):
            m = TOKEN.match(text, pos)
            if not m:
                raise ValueError("cannot read %s at %s" % (text, text[pos:]))
            self.tokens.append((m.lastgroup, m.group(m.lastgroup)))
            pos = m.end()

    def result(self):
        out = self.compare()()
        assert self.i == len(self.tokens), self.tokens
        out = self.single(out)
        return 0.0 if out is None else out

    def single(self, x):
        if isinstance(x, Range):
            values = x.values()
            assert len(values) == 1, x.box
            return values[0]
        return x

    def peek(self):
        return self.tokens[self.i][1] if self.i < len(self.tokens) and self.tokens[self.i][0] == "op" else None

    def chain(self, ops, below, work):
        left = below()
        while self.peek() in ops:
            op = self.peek()
            self.i += 1
            left = (lambda a, b, o: lambda: work(o, self.single(a()), self.single(b())))(left, below(), op)
        return left

    def compare(self):
        def work(op, a, b):
            if a is None:
                a = "" if isinstance(b, str) else 0
            if b is None:
                b = "" if isinstance(a, str) else 0
            if isinstance(a, str) != isinstance(b, str):  # text counts as larger than any number
                a, b = isinstance(a, str), isinstance(b, str)
            elif isinstance(a, str):
                a, b = a.lower(), b.lower()
            return {"=": a == b, "<>": a != b, "<": a < b, ">": a > b, "<=": a <= b, ">=": a >= b}[op]
        return self.chain(("=", "<>", "<", ">", "<=", ">="), self.join, work)

    def join(self):
        def text(x):
            return "" if x is None else "%.15g" % x if isinstance(x, (int, float)) else x
        return self.chain(("&",), self.add, lambda op, a, b: text(a) + text(b))

    def add(self):
        return self.chain(("+", "-"), self.multiply, lambda op, a, b: num(a) + num(b) if op == "+" else num(a) - num(b))

    def multiply(self):
        def work(op, a, b):
            if op == "/" and num(b) == 0:
                raise CellError("#DIV/0!")
            return num(a) * num(b) if op == "*" else num(a) / num(b)
        return self.chain(("*", "/"), self.unary, work)

    def unary(self):
        if self.peek() == "-":
            self.i += 1
            inner = self.unary()
            return lambda: -num(self.single(inner()))
        return self.atom()

    def atom(self):
        kind, text = self.tokens[self.i]
        self.i += 1
        if kind == "num":
            return lambda: float(text)
        if kind == "text":
            return lambda: text[1:-1].replace('""', '"')
        if kind == "bool":
            return lambda: text == "TRUE"
        if kind in ("ref", "cols"):
            sheet, _, cells = text.rpartition("!")
            sheet = self.book.sheets[sheet.strip("'")] if sheet else self.sheet
            first, _, last = cells.replace("$", "").partition(":")
            if kind == "cols":
                box = (1, number(first), sheet.last_row(), number(last))
            else:
                (a, b), (c, d) = (re.match(r"([A-Z]+)(\d+)", x).groups() for x in (first, last or first))
                box = (int(b), number(a), int(d), number(c))
            return lambda: Range(self.book, sheet, *box)
        if kind == "fn":
            args = []
            while self.peek() != ")":
                args.append(self.compare())
                if self.peek() == ",":
                    self.i += 1
            self.i += 1
            return lambda: getattr(self, "f_" + text.lower())(*args)
        assert text == "(", self.tokens
        inner = self.compare()
        assert self.peek() == ")", self.tokens
        self.i += 1
        return inner

    def numbers(self, args):
        out = []
        for a in args:
            x = a()
            out += x.numbers() if isinstance(x, Range) else [num(x)]
        return out

    def f_sum(self, *args):
        return sum(self.numbers(args))

    def f_subtotal(self, kind, cells):  # leaves out other subtotals, as Excel does
        area = cells()
        return sum(num(area.book.value(area.sheet, r, c)) for r, c in area.cells()
                   if "SUBTOTAL" not in str(area.sheet.raw(r, c))
                   and isinstance(area.book.value(area.sheet, r, c), (int, float)))

    def f_average(self, *args):
        values = self.numbers(args)
        if not values:
            raise CellError("#DIV/0!")
        return sum(values) / len(values)

    def f_max(self, *args):
        return max(self.numbers(args) or [0])

    def f_min(self, *args):
        return min(self.numbers(args) or [0])

    def f_abs(self, a):
        return abs(num(self.single(a())))

    def f_round(self, a, places):
        return xlround(num(self.single(a())), self.single(places()))

    def f_if(self, test, yes, no):
        return self.single((yes if self.single(test()) else no)())

    def f_and(self, *args):
        return all(self.single(a()) for a in args)

    def f_iferror(self, a, other):
        try:
            return self.single(a())
        except CellError:
            return self.single(other())

    def f_date(self, y, m, d):
        return serial(dt.date(int(self.single(y())), int(self.single(m())), int(self.single(d()))))

    def hits(self, args):
        columns = [args[i]().values() for i in range(0, len(args), 2)]
        tests = [self.single(args[i]()) for i in range(1, len(args), 2)]
        tests = [0 if t is None else t for t in tests]
        return [all(matches(v, t) for v, t in zip(row, tests)) for row in zip(*columns)]

    def f_sumifs(self, area, *args):
        return sum(v for v, hit in zip(area().values(), self.hits(args)) if hit and isinstance(v, (int, float)))

    def f_countifs(self, *args):
        return sum(self.hits(args))

    def f_sumproduct(self, a, b):
        return sum(x * y for x, y in zip(a().values(), b().values()) if isinstance(x, (int, float)) and isinstance(y, (int, float)))

    def f_vlookup(self, what, area, col, near):
        assert self.single(near()) is False
        area, wanted = area(), self.single(what())
        r1, c1, r2, _ = area.box
        for r in range(r1, r2 + 1):
            v = area.book.value(area.sheet, r, c1)
            if v is not None and (v.lower() == wanted.lower() if isinstance(v, str) and isinstance(wanted, str) else v == wanted):
                return area.book.value(area.sheet, r, c1 + int(self.single(col())) - 1)
        raise CellError("#N/A")


# ---------------------------------------------------------------- workbooks

class Table:
    """One table that should come out of the folder. Columns are (name, heading in the sheet, type, format)."""

    def __init__(self, name, meaning, key, columns, refs=None, note="", wide=None):
        self.name, self.meaning, self.key, self.refs, self.note = name, meaning, key, refs or {}, note
        self.wide = wide  # columns that are really one column repeated, such as months across
        self.columns = {c[0]: c for c in columns}


class Sheet:
    def __init__(self, book, name):
        self.book, self.name, self.r = book, name, 1
        self.cells, self.kinds, self.widths, self.merged = {}, [], {}, []
        self.extra, self.missing, self.freeze = [], [], None

    def raw(self, r, c):
        return self.cells.get((r, c), (None, None))[0]

    def last_row(self):
        return max(r for r, _ in self.cells)

    def logical(self, r):
        """The row number this row would have without the rows a mistake added. None for an added row."""
        return None if r in self.extra else r - sum(1 for x in self.extra if x < r)

    def put(self, r, c, value, fmt=""):
        assert (r, c) not in self.cells, (self.book.file, self.name, r, letter(c))
        self.cells[r, c] = (value, fmt)

    def line(self, kind, values, fmts="", row=None, col=1):
        """Writes one row that is not source data: a title, note, header, section, total or report line."""
        r = row or self.r
        if row is None:
            self.r += 1
        last = col
        for i, v in enumerate(values):
            f = fmts if isinstance(fmts, str) else fmts[i]
            if v is not None:
                last = col + i
                self.put(r, col + i, v, (kind + " " + f).strip())
        self.kinds.append(dict(kind=kind, row=r, first=col, last=last, table=None))
        return r

    def blank(self, n=1):
        self.r += n

    def merge(self, r, c1, c2, text, fmt="header"):
        self.put(r, c1, text, fmt)
        self.merged.append((r, c1, c2, text, fmt))

    def table(self, table, order=None, col=1, row=None, headings=None, implied=None, header=True, fill_down=(), copy=False):
        block = Block(self, table, order or list(table.columns), col, row, headings or {}, implied or {}, header, fill_down)
        block.copy = copy
        return block


class Block:
    """A table being written on a sheet. In formulas, {qty} means the cell of column qty in the same row."""

    def __init__(self, sheet, table, order, col, row, headings, implied, header, fill_down):
        self.sheet, self.table, self.order, self.col = sheet, table, order, col
        self.implied, self.fill_down, self.rows, self.side = implied, fill_down, [], row is not None
        self.next = row
        self.cols = {f: letter(col + i) for i, f in enumerate(order)}
        self.headings = {f: headings.get(f, table.columns[f][1]) for f in order}
        self.header_row = None
        self.first = None
        if header:
            r = self.take()
            self.header_row = sheet.line("header", [self.headings[f] for f in order], row=r, col=col)

    def take(self):
        if self.side:
            self.next += 1
            return self.next - 1
        self.sheet.r += 1
        return self.sheet.r - 1

    def add(self, values, extra=False, style=""):
        s, r = self.sheet, self.take()
        if extra:
            s.extra.append(r)
        self.first = self.first or r
        unknown = set(values) - set(self.order)
        assert not unknown, unknown
        for f in self.order:
            v = values.get(f)
            if v is None:
                continue
            if isinstance(v, str) and v.startswith("="):
                v = v.format(r=r, **{k: c + str(r) for k, c in self.cols.items()})
            fmt = self.table.columns[f][3]
            if "|" + f + ":" in style:
                fmt = style.split("|" + f + ":")[1].split("|")[0]
            s.put(r, number(self.cols[f]), v, fmt)
        s.kinds.append(dict(kind="data", row=r, first=self.col, last=self.col + len(self.order) - 1, table=self.table.name))
        self.rows.append(r)
        if self not in s.book.blocks:
            s.book.blocks.append(self)
        return r

    def at(self, field, row=None):
        return self.cols[field] + str(row or self.rows[-1])

    def span(self, field, skip_last=0):
        return "%s%d:%s%d" % (self.cols[field], self.first, self.cols[field], self.rows[-1] - skip_last)


class Book:
    def __init__(self, company, file, look):
        self.company, self.file, self.look = company, file, look
        self.sheets, self.blocks, self.memo = {}, [], {}

    def sheet(self, name):
        self.sheets[name] = Sheet(self, name)
        return self.sheets[name]

    def value(self, sheet, r, c):
        v = sheet.raw(r, c)
        if isinstance(v, str) and v.startswith("="):
            key = (sheet.name, r, c)
            if key not in self.memo:
                self.memo[key] = Formula(self, sheet, v).result()
            return self.memo[key]
        return serial(v)

    def get(self, sheet, ref):
        c, r = re.match(r"([A-Z]+)(\d+)", ref).groups()
        return self.value(self.sheets[sheet], int(r), number(c))

    def save(self):
        path = OUT / self.company / self.file
        path.parent.mkdir(parents=True, exist_ok=True)
        wb = xlsxwriter.Workbook(str(path))
        wb.set_properties({"author": "", "created": dt.datetime(2025, 1, 1)})
        formats = {}

        def fmt(spec):
            if spec not in formats:
                props = {"font_name": self.look.get("font", "Calibri"), "font_size": self.look.get("size", 11)}
                for word in spec.split():
                    props.update(self.look.get(word, {}))
                formats[spec] = wb.add_format(props)
            return formats[spec]

        for sheet in self.sheets.values():
            ws = wb.add_worksheet(sheet.name)
            for r, c1, c2, text, f in sheet.merged:
                ws.merge_range(r - 1, c1 - 1, r - 1, c2 - 1, text, fmt(f))
            starts = {(r, c1) for r, c1, *_ in sheet.merged}
            longest = {}
            for (r, c), (v, f) in sorted(sheet.cells.items()):
                if (r, c) in starts:
                    continue
                if isinstance(v, str) and v.startswith("="):
                    ws.write_formula(r - 1, c - 1, v, fmt(f), self.value(sheet, r, c))
                elif isinstance(v, (dt.date, dt.time)):
                    ws.write_datetime(r - 1, c - 1, v, fmt(f))
                elif isinstance(v, str):
                    ws.write_string(r - 1, c - 1, v, fmt(f))
                else:
                    ws.write_number(r - 1, c - 1, v, fmt(f))
                if f.split()[0:1] not in (["title"], ["note"]):
                    longest[c] = max(longest.get(c, 0), 10 if not isinstance(v, str) or v.startswith("=") else len(v))
            for c, n in longest.items():
                ws.set_column(c - 1, c - 1, min(max(n + 2, 9), 46))
            if sheet.freeze:
                ws.freeze_panes(*sheet.freeze)
        wb.close()


# ---------------------------------------------------------------- answer sheet

def mistake(key, kind, what, found_by, why, based_on):
    """Describes a mistake. Where it is gets recorded by here() while the files are written."""
    MISTAKES[key] = dict(id=key, kind=kind, what=what, found_by=found_by, why_found_that_way=why, based_on=based_on)


PLACES, ODD_PLACES = {}, {}


def here(key, sheet, cells):
    """The cell or cells where a mistake sits, noted in every build so the right value can be looked up."""
    PLACES[key] = (sheet.book.file, sheet.name, cells if isinstance(cells, list) else [cells])


def odd(key, sheet, cell, what):
    ODD_PLACES[key] = dict(id=key, file=sheet.book.file, sheet=sheet.name, cell=cell, looks_wrong_but_is_fine=what)


def money(x):
    return round(x + 0.0, 2)


def weekday(day):
    """The day itself, or the Monday after if it falls on a weekend."""
    return day + dt.timedelta({5: 2, 6: 1}.get(day.weekday(), 0))


HOLIDAYS = tuple(dt.date(*d) for d in ((2024, 4, 1), (2024, 5, 6), (2024, 5, 27), (2024, 8, 26), (2024, 12, 25), (2024, 12, 26), (2025, 1, 1)))


def workdays(y, m, closed=HOLIDAYS):
    day, out = dt.date(y, m, 1), []
    while day.month == m:
        if day.weekday() < 5 and day not in closed:
            out.append(day)
        day += dt.timedelta(1)
    return out


def look(accent, font="Calibri", size=11, date="dd/mm/yyyy", cash="#,##0.00", filled=True, **more):
    head = {"bold": True, "bg_color": accent, "font_color": "#FFFFFF"} if filled else {"bold": True, "bottom": 2}
    base = dict(font=font, size=size, header=dict(head, text_wrap=True, valign="top"), title={"bold": True, "font_size": size + 4},
                note={"italic": True, "font_color": "#7F7F7F"}, section={"bold": True, "font_color": accent},
                total={"bold": True, "top": 1}, cash={"num_format": cash}, whole={"num_format": "#,##0"},
                pct={"num_format": "0.0%"}, date={"num_format": date}, time={"num_format": "hh:mm"},
                one={"num_format": "0.0"}, two={"num_format": "0.00"}, three={"num_format": "0.000"})
    base.update(more)
    return base


# ================================================================ 1. wholesale distributor

Q_SALES = Table("sales_line", "One product on one sales invoice", ["invoice", "product"], [
    ("date", "Date", "date", "date"), ("invoice", "Invoice", "text", ""), ("rep", "Rep", "text", ""),
    ("customer", "Customer", "text", ""), ("product", "Code", "text", ""), ("qty", "Qty", "whole number", "whole"),
    ("list_price", "List price", "money", "cash"), ("discount", "Disc %", "percent", "pct"),
    ("net", "Net", "money", "cash"), ("vat", "VAT 20%", "money", "cash"), ("gross", "Gross", "money", "cash"),
    ("note", "Note", "text", "")], {"customer": "customer.name", "product": "product.code"},
    note="One table from three monthly files. March has an extra Rep column and Disc % sits after Net. February dates are typed as text, day first.")
Q_PRODUCT = Table("product", "What we sell, with cost and list price per case", ["code"], [
    ("code", "Code", "text", ""), ("description", "Description", "text", ""), ("pack", "Case", "text", ""),
    ("supplier", "Supplier", "text", ""), ("cost", "Cost / case", "money", "cash"), ("list_price", "List / case", "money", "cash"),
    ("margin", "Margin", "percent", "pct"), ("note", "Note", "text", "")], {"supplier": "supplier.name"},
    note="The bold lines between groups are the product group and belong in a column of their own.")
Q_CUSTOMER = Table("customer", "Who we sell to, with terms and discount band", ["name"], [
    ("name", "Customer", "text", ""), ("rep", "Rep", "text", ""), ("terms", "Terms (days)", "whole number", "whole"),
    ("band", "Band", "text", ""), ("since", "Since", "text", "")], {"band": "discount_band.band"})
Q_BAND = Table("discount_band", "Discount for each customer band", ["band"], [
    ("band", "Band", "text", ""), ("discount", "Discount", "percent", "pct")])
Q_OLD = Table("old_price", "Last year's list prices, kept for reference and used by nothing", ["code"], [
    ("code", "Code", "text", ""), ("description", "Description", "text", ""), ("list_price", "List 2024", "money", "cash")],
    {"code": "product.code"})
Q_PO = Table("purchase_order_line", "One product on one purchase order", ["po", "product"], [
    ("po", "PO no", "text", ""), ("ordered", "Ordered", "date", "date"), ("supplier", "Supplier", "text", ""),
    ("product", "Code", "text", ""), ("description", "Description", "text", ""), ("qty", "Qty (cases)", "whole number", "whole"),
    ("cost", "Cost per case", "money", "cash"), ("order_value", "Order value", "money", "cash"), ("due", "Due", "date", "date"),
    ("received", "Rec'd", "date", "date"), ("received_qty", "Qty rec'd", "whole number", "whole"),
    ("received_value", "Rec'd value", "money", "cash"), ("status", "Status", "text", ""), ("note", "Notes", "text", "")],
    {"supplier": "supplier.name", "product": "product.code"})
Q_SUPPLIER = Table("supplier", "Who we buy from", ["name"], [
    ("name", "Supplier", "text", ""), ("contact", "Contact", "text", ""), ("lead_days", "Lead time (days)", "whole number", "whole"),
    ("account", "Our a/c", "text", "")])
Q_STOCK = Table("stock_month", "Stock of one product over one month, in cases", ["month", "product"], [
    ("product", "Code", "text", ""), ("description", "Description", "text", ""), ("opening", "Opening", "whole number", "whole"),
    ("received", "Received", "whole number", "whole"), ("sold", "Despatched", "whole number", "whole"),
    ("adjusted", "Adj.", "whole number", "whole"), ("closing", "Closing", "whole number", "whole"),
    ("cost", "Cost", "money", "cash"), ("value", "Value", "money", "cash")], {"product": "product.code"},
    note="The month is only in the sheet name and title.")
Q_ADJUST = Table("stock_adjustment", "A correction to stock, with the reason", ["date", "product"], [
    ("date", "Date", "date", "date"), ("product", "Code", "text", ""), ("qty", "Cases +/-", "whole number", "whole"),
    ("reason", "Reason", "text", ""), ("by", "Who", "text", "")], {"product": "product.code"})
Q_DEBT = Table("open_invoice", "One invoice or credit note not fully paid at the end of March", ["invoice"], [
    ("customer", "Customer", "text", ""), ("invoice", "Invoice", "text", ""), ("date", "Inv. date", "date", "date"),
    ("terms", "Terms", "whole number", "whole"), ("due", "Due date", "date", "date"), ("amount", "Amount inc VAT", "money", "cash"),
    ("paid", "Paid so far", "money", "cash"), ("open", "Outstanding", "money", "cash"), ("days", "Days overdue", "whole number", "whole"),
    ("b0", "Not due", "money", "cash"), ("b1", "1-30", "money", "cash"), ("b2", "31-60", "money", "cash"),
    ("b3", "Over 60", "money", "cash"), ("note", "Comments", "text", "")],
    {"customer": "customer.name"}, note="invoice points to sales_line.invoice for 2025 invoices only; older ones are not in the folder.")
Q_LIMIT = Table("credit_limit", "Agreed credit limit for each customer", ["customer"], [
    ("customer", "Customer", "text", ""), ("open", "Outstanding", "money", "cash"), ("limit", "Credit limit", "money", "cash"),
    ("headroom", "Headroom", "money", "cash")], {"customer": "customer.name"})
Q_OVERHEAD = Table("overhead", "Running costs by month", ["line"], [
    ("line", "GBP", "text", ""), ("jan", "January", "money", "whole"), ("feb", "February", "money", "whole"),
    ("mar", "March", "money", "whole"), ("total", "Quarter 1", "money", "whole"), ("source", "Where it comes from", "text", "")],
    note="Months run across. The tidy form has one row for each line and month.",
    wide=dict(columns=["jan", "feb", "mar"], become=["month", "amount"], identifies_a_row=["line", "month"], rows=15))

mistake("Q01", "formula", "The net amount is a typed number instead of the formula every other line has; it was not updated when the quantity changed.",
        "rules", "The only typed number in a column of formulas, and it does not equal quantity x price less discount.",
        "Typing over a formula: Powell, Baker and Lawson 2009, numbers placed in formulas; EuSpRIG POB1905")
mistake("Q02", "formula", "The total stops one row short and leaves out the customer added at the bottom in February.",
        "rules", "The sum range ends one row above the last filled row.", "Range too short: EuSpRIG POB1302 Reinhart-Rogoff, FH1218 West Baraboo")
mistake("Q03", "typing", "The quantity was typed as 144 cases; 14 were sold and despatched.",
        "rules", "Ten times the size of other orders and it disagrees with the cases despatched on the stock sheet.",
        "Keystroke error: EuSpRIG FH1204 London 2012 tickets")
mistake("Q04", "typing", "Two digits of the list price are swapped, so the customer line is below the price list with no note saying why.",
        "rules", "The price differs from the price list for the same code.", "Transposed digits: Panko and Halverson, mechanical errors")
mistake("Q05", "formula", "February's opening stock points at January's opening column instead of January's closing column.",
        "rules", "One formula in the column points at a different column from its neighbours.", "Wrong cell reference: EuSpRIG MPC01 Utah education")
mistake("Q06", "copy and paste", "The received column was pasted straight from a list in a different order: from the new product down, every quantity sits one row too high and the last row holds the new product's.",
        "rules", "The values disagree with the received list for each code, but only if rows are matched by code.",
        "Misaligned paste: EuSpRIG POB1903 NYCLU, POB2305 Virginia ABC")
mistake("Q07", "copy and paste", "The same purchase order line is entered twice.",
        "rules", "Order number, product, quantity and dates all repeat.", "Duplicated rows: EuSpRIG POB1704, FH1229")
mistake("Q08", "typing", "The cost typed is for one bottle, but the column is cost per case of 12.",
        "understanding", "The figure alone looks like a cheap product; the heading, the pack size and the note show it is the wrong unit.",
        "Wrong unit: EuSpRIG POB1906, unit and currency mix-ups")
mistake("Q09", "typing", "Day and month are swapped in the invoice date, so the invoice looks a month newer than it is.",
        "rules", "The date disagrees with the sales file for the same invoice number.", "Dates read the wrong way round: EuSpRIG POB2401 (wrong date), POB2308 (automatic date conversion)")
mistake("Q10", "files disagree", "The invoice is given 30 days, but this customer's agreed terms are 60 days.",
        "rules", "The terms differ from the customer list.", "Files that disagree: EuSpRIG POB2309 ANRO")
mistake("Q11", "typing", "A credit note is entered as a positive amount, so it adds to what the customer owes instead of reducing it.",
        "understanding", "Only the CN number and the comment say this is a credit.", "Wrong sign: EuSpRIG POB2106 Standard Chartered")
mistake("Q12", "files disagree", "March net sales is the total including VAT; the line and the other two months are without VAT.",
        "understanding", "The number does exist in the sales file, so the label has to be read to see it is the wrong total.",
        "Wrong column carried over: EuSpRIG FH1222, NS01 C&C Group")
mistake("Q13", "files disagree", "February closing stock was pasted before the water damage was written off and does not match the stock sheet.",
        "rules", "The pasted figure no longer equals the total in the stock file.", "Old pasted value: EuSpRIG POB2104, FH1205")
mistake("Q14", "typing", "The customer's name is misspelled, so the line is missing from sales by customer.",
        "rules", "The name is not in the customer list and is one letter away from one that is.", "Spelling mismatch: EuSpRIG POB1903 NYCLU")

MODEL["quellmere_trade_supplies"] = dict(
    company="Quellmere Trade Supplies Ltd (invented)", about="Catering and cleaning supplies wholesaler, January to March 2025, GBP",
    same_thing=[
        dict(means="Fennick & Daughters", spellings=["Fennick & Daughters", "Fennick and Daughters"], where="open_invoice, credit_limit"),
        dict(means="St Orrin's Hospice", spellings=["St Orrin's Hospice", "St Orrins Hospice"], where="open_invoice, credit_limit"),
        dict(means="Norvane Paper", spellings=["Norvane Paper", "Norvane Paper Co."], where="purchase_order_line"),
        dict(means="Tamsin", spellings=["Tamsin", "TQ"], where="stock_adjustment.by")],
    links_between_files=[
        "Stock 2025 'Received' is pasted from Purchase orders 2025 'Received'",
        "Stock 2025 'Despatched' equals the quantities in the monthly sales files, by code",
        "Q1 summary takes net sales from the sales files, purchases from Purchase orders 2025 and stock value from Stock 2025",
        "Aged debtors amounts equal the gross total of the same invoice in the sales files"])

Q_PRODUCTS = [  # group, code, description, case, supplier, cost, list
    ("PAPER & HYGIENE", "PH-101", "Centrefeed roll blue 2ply", "6 rolls", 0, 7.85, 11.95), ("", "PH-102", "Toilet roll jumbo", "6 rolls", 0, 9.40, 14.25),
    ("", "PH-103", "Hand towel C-fold green", "2688 sheets", 0, 11.20, 16.80), ("", "PH-104", "Napkin 33cm white 2ply", "2000", 0, 13.65, 20.95),
    ("", "PH-105", "Couch roll 20in", "9 rolls", 0, 15.90, 23.50), ("", "PH-106", "Hand soap pink 5L", "2 x 5L", 1, 8.10, 12.75),
    ("CLEANING", "CL-201", "Washing up liquid 5L", "2 x 5L", 1, 6.95, 10.90), ("", "CL-202", "Degreaser spray 750ml", "12 x 750ml", 1, 21.60, 33.48),
    ("", "CL-203", "Bleach thin 5L", "4 x 5L", 1, 7.40, 12.20), ("", "CL-204", "Descaler 1L", "12 x 1L", 1, 26.40, 39.90),
    ("", "CL-205", "Floor cleaner lemon 5L", "2 x 5L", 1, 9.75, 15.30), ("", "CL-206", "Scourer green", "10 x 10", 2, 5.20, 8.95),
    ("", "CL-207", "Mop head kentucky 16oz", "10", 2, 12.30, 19.40), ("DISPOSABLES", "DS-301", "Coffee cup 12oz double wall", "500", 3, 28.75, 42.60),
    ("", "DS-302", "Lid 12oz sip white", "1000", 3, 19.20, 28.45), ("", "DS-303", "Box kraft no.3", "200", 3, 24.10, 36.75),
    ("", "DS-304", "Wooden fork", "1000", 3, 14.85, 22.90), ("", "DS-305", "Film cling 45cm x 300m", "6", 4, 22.50, 33.95),
    ("", "DS-306", "Foil cater 45cm x 75m", "6", 4, 25.80, 38.40), ("TABLEWARE", "TW-401", "Plate wide rim 27cm", "12", 5, 31.50, 48.60),
    ("", "TW-408", "Plate coupe 27cm", "12", 5, 34.20, 52.90), ("", "TW-402", "Bowl pasta 30cm", "6", 5, 23.75, 37.20),
    ("", "TW-403", "Mug stacking 10oz", "24", 5, 29.90, 45.85), ("", "TW-404", "Tumbler hiball 12oz", "48", 5, 33.60, 51.30),
    ("", "TW-405", "Fork kings", "12", 5, 6.45, 10.75), ("", "TW-406", "Tea spoon plain", "12", 5, 3.90, 6.85)]
Q_NEW = "TW-408"
Q_SUPPLIERS = [("Norvane Paper", "Ines", 7, "QTS01"), ("Clearwell Chemical", "Rob (mob)", 5, "44120"), ("Hessle Brushware", "orders@ inbox", 10, "Q-77"),
               ("Pakkado Disposables", "Yusuf", 6, "QUE004"), ("Lintorn Wraps", "Shona", 4, "9921"), ("Averley Tableware", "Marek", 12, "QTS-1")]
Q_CUSTOMERS = [("Alder & Finch Catering", "Tamsin", 30, "B"), ("Brackenhill Cafe", "Tamsin", 30, "A"), ("Copperpot Kitchens", "Jools", 60, "C"),
               ("Dovedale Primary Academy", "Jools", 30, "A"), ("Fennick & Daughters", "Tamsin", 30, "B"), ("Glasswing Hotels", "Priya", 60, "C"),
               ("Hobb Lane Bakery", "Tamsin", 14, "A"), ("Marlpit Social Club", "Jools", 14, "A"), ("Oxbow Events", "Priya", 30, "B"),
               ("Redmarsh Care Homes", "Priya", 60, "C"), ("St Orrin's Hospice", "Priya", 30, "B"), ("The Tin Lantern", "Tamsin", 14, "A"),
               ("Wharfside Canteen", "Jools", 30, "B"), ("Yarrow Street Deli", "Tamsin", 30, "A")]
Q_BANDS = {"A": 0, "B": 0.05, "C": 0.1}


def quellmere():
    rng, co = random.Random("quellmere"), "quellmere_trade_supplies"
    style = look("#1F4E78", date="dd/mm/yyyy")
    products = [dict(zip(("group", "code", "description", "pack", "supplier", "cost", "list"), p)) for p in Q_PRODUCTS]
    by_code = {p["code"]: p for p in products}
    terms = {c[0]: c for c in Q_CUSTOMERS}
    books = []

    # what really happened: invoices, purchases, stock
    invoices, no = {1: [], 2: [], 3: []}, 4101
    for m in invoices:
        days = sorted(rng.choice(workdays(2025, m)) for _ in range(29))
        for i, day in enumerate(days):
            names = [c[0] for c in Q_CUSTOMERS if m > 1 or c[0] != "Yarrow Street Deli"]
            customer = names[i] if i < len(names) else rng.choice(names)
            codes = rng.sample([p["code"] for p in products if m == 3 or p["code"] != Q_NEW], rng.choice([1, 1, 2, 2, 3]))
            lines = [dict(product=c, qty=rng.choice([2, 3, 4, 5, 6, 8, 10, 12, 14]), price=by_code[c]["list"], note=None) for c in codes]
            invoices[m].append(dict(no="Q-%d" % no, date=day, customer=customer, lines=lines))
            no += 1
    for m in invoices:
        order = [inv["customer"] for inv in invoices[m]]
        rng.shuffle(order)
        for inv, customer in zip(invoices[m], order):
            inv["customer"] = customer
    jan, feb, mar = invoices[1], invoices[2], invoices[3]
    # a few invoices we need to be a certain way
    sat = next(i for i in jan if i["date"] >= dt.date(2025, 1, 17))
    sat["date"], sat["lines"][0]["note"] = dt.date(2025, 1, 18), "Sat trade counter day"
    jan.sort(key=lambda i: i["date"])
    feb[0].update(date=dt.date(2025, 2, 3), customer="Oxbow Events")
    feb[11].update(customer="Glasswing Hotels")
    feb[4]["lines"].append(dict(product="PH-105" if all(x["product"] != "PH-105" for x in feb[4]["lines"]) else "PH-104", qty=1, price=0, note="FOC sample"))
    for k, where in ((14, "Dock St"), (15, "Mill Lane")):
        feb[k].update(date=feb[14]["date"], customer="Redmarsh Care Homes",
                      lines=[dict(product="CL-203", qty=8, price=12.20, note="Standing order, " + where)])
    clear = next(x for i in mar[8:] for x in i["lines"] if x["product"].startswith("DS"))
    clear.update(price=money(by_code[clear["product"]]["cost"] * 0.8), note="End of line, clearance price agreed TQ")
    mar[20]["lines"][0].update(qty=-3, note="Returned, damaged in transit")
    big = mar[6]["lines"][0]
    big.update(qty=14, note=None)
    mar[17].update(customer="Fennick & Daughters")
    if all(x["product"] != Q_NEW for i in mar for x in i["lines"]):
        mar[9]["lines"].append(dict(product=Q_NEW, qty=5, price=by_code[Q_NEW]["list"], note="First order of new plate"))
    new_customer = next(i for i in feb if i["customer"] == "Yarrow Street Deli")
    sold = {m: {p["code"]: sum(x["qty"] for i in invoices[m] for x in i["lines"] if x["product"] == p["code"]) for p in products} for m in invoices}

    pos, po_no = [], 880
    for m in (1, 2, 3):
        for s, supplier in enumerate(Q_SUPPLIERS):
            mine = [p for p in products if p["supplier"] == s and (m == 3 or p["code"] != Q_NEW)]
            chosen = [p for p in mine if rng.random() < 0.6 or (m == 3 and s == 5)] or mine[:1]
            day = rng.choice([d for d in workdays(2025, m) if d.day <= 12])
            late = m == 3 and s in (1, 3)
            for p in chosen:
                qty = rng.choice([12, 16, 20, 24, 30, 36, 40]) if p["code"] != Q_NEW else 32
                got = None if late else weekday(day + dt.timedelta(supplier[2] + rng.choice([0, 1, 2])))
                pos.append(dict(po="PO-0%d" % po_no, ordered=day, supplier=supplier[0], p=p, qty=qty, cost=p["cost"], due=weekday(day + dt.timedelta(supplier[2])),
                                received=got, got=qty if got else None, note=None))
            po_no += 1
    dear = next(x for x in pos if x["p"]["code"].startswith("DS") and x["received"] and x["received"].month == 2)
    dear.update(cost=money(dear["cost"] * 1.12), note="Small batch surcharge agreed, one-off")
    part = next(x for x in pos if x["received"] and x["received"].month == 2 and x["p"]["code"].startswith("PH"))
    part.update(got=part["qty"] - 4, note="4 short, credited by supplier")
    unit = next((x for x in pos if x["p"]["code"] == "CL-204" and x["received"]), None) or next(x for x in pos if x["p"]["code"] == "CL-202" and x["received"])
    bottle = unit["p"]
    unit["note"] = "Priced each on their quote, 12 to a case"
    twice = next(x for x in pos if x["ordered"].month == 2 and x["supplier"] == "Hessle Brushware")
    got = {m: {p["code"]: sum(x["got"] for x in pos if x["p"] is p and x["received"] and x["received"].month == m) for p in products} for m in (1, 2, 3)}
    adjust = {1: [(dt.date(2025, 1, 22), "TW-403", -2, "Broken in warehouse", "Tamsin"), (dt.date(2025, 1, 30), "CL-206", 3, "Found at stock count", "Dev")],
              2: [(dt.date(2025, 2, 12), "PH-102", -30, "Water damage, roof leak. Insurance claim open", "Tamsin"), (dt.date(2025, 2, 19), "TW-405", -1, "Broken in warehouse", "Dev"),
                  (dt.date(2025, 2, 27), "DS-304", 2, "Found at stock count", "TQ")],
              3: [(dt.date(2025, 3, 14), "TW-404", -4, "Broken in warehouse", "Dev"), (dt.date(2025, 3, 28), "PH-106", -1, "Leaking, thrown away", "TQ")]}
    moved = {m: {p["code"]: sum(a[2] for a in adjust[m] if a[1] == p["code"]) for p in products} for m in adjust}
    opening = {}
    for p in products:
        c, level, low = p["code"], 0, 0
        for m in (1, 2, 3):
            level += got[m][c] - sold[m][c] + moved[m][c]
            low = min(low, level, level - got[m][c])
        opening[c] = -low + rng.randint(4, 22) if c != Q_NEW else 0
    opening["PH-102"] += 30

    # price list
    b = Book(co, "Price list 2025.xlsx", style)
    s = b.sheet("Price list")
    s.line("title", ["Quellmere Trade Supplies - price list 2025"])
    s.line("note", ["All prices per case and ex VAT. Valid from 1 January 2025. Ask Tamsin before giving anything below list."])
    s.blank()
    t = s.table(Q_PRODUCT)
    for p in products:
        if p["group"]:
            s.line("section", [p["group"]])
        t.add(dict(code=p["code"], description=p["description"], pack=p["pack"], supplier=Q_SUPPLIERS[p["supplier"]][0], cost=p["cost"],
                   list_price=p["list"], margin="=({list_price}-{cost})/{list_price}", note="New from 1 March" if p["code"] == Q_NEW else None))
    s = b.sheet("Customers")
    t = s.table(Q_CUSTOMER)
    for name, rep, days, band in Q_CUSTOMERS:
        t.add(dict(name=name, rep=rep, terms=days, band=band, since="Feb 2025" if name.startswith("Yarrow") else str(rng.randint(2009, 2023))))
    t = s.table(Q_BAND, col=8, row=1)
    for band, d in Q_BANDS.items():
        t.add(dict(band=band, discount=d))
    s.line("note", ["Discount is off list, not off clearance"], row=6, col=8)
    s = b.sheet("2024 list OLD")
    s.line("note", ["Old prices, do not use"])
    t = s.table(Q_OLD)
    odd("QO1", s, "A1", "A leftover sheet that nothing refers to; it is labelled as old.")
    for p in products:
        if p["code"] != Q_NEW:
            t.add(dict(code=p["code"], description=p["description"], list_price=money(p["list"] / 1.04)))
    books.append(b)

    # sales, one file a month
    files = {1: ("Sales Jan 25.xlsx", "January 2025"), 2: ("Sales Feb 25.xlsx", "February 2025"), 3: ("Sales March 2025.xlsx", "March 2025")}
    totals = {}
    typed_over = jan[7]["lines"][0]
    swapped = next(x for i in feb[5:] for x in i["lines"] if x["product"] in ("PH-103", "DS-303", "CL-207", "DS-301", "PH-102", "TW-402", "TW-404") and not x["note"])
    for m, (file, title) in files.items():
        b = Book(co, file, style)
        s = b.sheet("Sales")
        s.line("title", ["Sales " + title])
        order = ["date", "invoice", "customer", "product", "qty", "list_price", "discount", "net", "vat", "gross", "note"]
        if m == 3:
            order = ["date", "invoice", "rep", "customer", "product", "qty", "list_price", "net", "discount", "vat", "gross", "note"]
            top = s.r
            s.r += 2
        else:
            s.line("note", ["Weeks run Monday to Friday. Prices ex VAT."])
            s.blank()
        t = s.table(Q_SALES, order, headings={"list_price": "Price"} if m == 3 else {})
        week_first, week_rows, week = s.r, [], None

        def close_week():
            r = s.r
            s.line("total", ["Week total", None, None, None] + ["=SUM(%s%d:%s%d)" % (c, week_first, c, r - 1) if c in "EHIJ" else None for c in "EFGHIJ"],
                   ["", "", "", "", "whole", "", "", "cash", "cash", "cash"])
            week_rows.append(r)

        for inv in invoices[m]:
            if m < 3:
                w = inv["date"].isocalendar()[1]
                if week not in (None, w):
                    close_week()
                    week_first = s.r
                week = w
            for x in inv["lines"]:
                name, price, qty = inv["customer"], x["price"], x["qty"]
                row = s.r
                if x is swapped:
                    text = "%.2f" % price
                    if on("Q04"):
                        price = float(text[1] + text[0] + text[2:])
                    here("Q04", s, t.cols["list_price"] + str(row))
                if x is big:
                    if on("Q03"):
                        qty = 144
                    here("Q03", s, t.cols["qty"] + str(row))
                if inv is mar[17] and x is inv["lines"][0]:
                    if on("Q14"):
                        name = "Fennik & Daughters"
                    here("Q14", s, t.cols["customer"] + str(row))
                net = "=ROUND({qty}*{list_price}*(1-{discount}),2)"
                if x is typed_over:
                    if on("Q01"):
                        net = xlround((qty + 4) * price * (1 - Q_BANDS[terms[name][3]]), 2)
                    here("Q01", s, t.cols["net"] + str(row))
                cust = terms[inv["customer"]]
                values = dict(date=inv["date"].strftime("%d.%m.%Y") if m == 2 else inv["date"], invoice=inv["no"], customer=name, product=x["product"], qty=qty,
                              list_price=price, discount=Q_BANDS[cust[3]], net=net, vat="=ROUND({net}*0.2,2)", gross="={net}+{vat}", note=x["note"])
                if m == 3:
                    values["rep"] = cust[1]
                t.add(values)
                if x["note"] == "FOC sample":
                    odd("QO2", s, t.at("list_price"), "A price of zero on a free sample; the note says so.")
                if x["note"] and x["note"].startswith("Standing"):
                    odd("QO3", s, t.at("invoice"), "Two invoices alike on the same day are two sites on a standing order, not a duplicate.")
                if x["note"] and x["note"].startswith("Sat"):
                    odd("QO4", s, t.at("date"), "A Saturday sale; the trade counter opened that day.")
                if x is clear:
                    odd("QO5", s, t.at("list_price"), "Sold below cost and below the price list on purpose; the note says who agreed the clearance price.")
                if qty < 0:
                    odd("QO6", s, t.at("qty"), "A negative quantity is a return.")
        if m < 3:
            close_week()
            s.blank()
            r = s.line("total", ["TOTAL " + title.split()[0].upper(), None, None, None] + ["=" + "+".join(c + str(x) for x in week_rows) if c in "EHIJ" else None for c in "EFGHIJ"],
                       ["", "", "", "", "whole", "", "", "cash", "cash", "cash"])
            totals[m] = dict(net="H%d" % r, gross="J%d" % r)
        else:
            end = s.r - 1
            s.line("total", ["Month to date", None, None, None, None] + ["=SUM(%s%d:%s%d)" % (c, t.first, c, end) if c in "FHJK" else None for c in "FGHIJK"],
                   ["", "", "", "", "", "whole", "", "cash", "", "cash", "cash"], row=top)
            totals[m] = dict(net="H%d" % top, gross="K%d" % top)
        c = b.sheet("By customer")
        c.line("title", ["Sales by customer, " + title])
        c.blank()
        c.line("header", ["Customer", "Rep", "Lines", "Net sales", "Share"])
        names = [x for x in Q_CUSTOMERS if m > 1 or not x[0].startswith("Yarrow")]
        first, last = c.r, c.r + len(names) - 1
        cust_col, net_col = ("D", "H") if m == 3 else ("C", "H")
        for name, rep, _, _ in names:
            r = c.r
            c.line("report", [name, rep, "=COUNTIFS(Sales!%s:%s,A%d)" % (cust_col, cust_col, r), "=SUMIFS(Sales!%s:%s,Sales!%s:%s,A%d)" % (net_col, net_col, cust_col, cust_col, r),
                              "=D%d/D$%d" % (r, last + 1)], ["", "", "whole", "cash", "pct"])
        end = last
        if m == 2:
            if on("Q02"):
                end = last - 1
            here("Q02", c, "D%d" % (last + 1))
        c.line("total", ["Total", None, "=SUM(C%d:C%d)" % (first, last), "=SUM(D%d:D%d)" % (first, end)], ["", "", "whole", "cash"])
        totals[m]["by_customer"] = "D%d" % (last + 1)
        c.line("header", ["Rep", "Net sales"], row=3, col=7)
        for k, rep in enumerate(("Jools", "Priya", "Tamsin")):
            c.line("report", [rep, "=SUMIFS(D%d:D%d,B%d:B%d,G%d)" % (first, last, first, last, 4 + k)], ["", "cash"], row=4 + k, col=7)
        books.append(b)
    sales_books = {m: books[m] for m in (1, 2, 3)}

    # purchase orders
    b = pob = Book(co, "Purchase orders 2025.xlsx", style)
    s = b.sheet("POs")
    s.line("title", ["Purchase orders 2025"])
    top = s.r
    s.r += 1
    s.line("note", ["One line per product. Fill in Rec'd and Qty rec'd when it arrives, not when it is invoiced."])
    s.blank()
    t = s.table(Q_PO)
    again = None
    count = 0

    def po_row(x, extra=False):
        row, cost = s.r, x["cost"]
        if x is unit:
            if on("Q08"):
                cost = money(cost / 12)
            here("Q08", s, "G%d" % row)
        supplier = x["supplier"]
        if supplier == "Norvane Paper" and x["ordered"].month == 2:
            supplier = "Norvane Paper Co."
        status = "Open" if not x["received"] else "Part" if x["got"] < x["qty"] else "Received"
        t.add(dict(po=x["po"], ordered=x["ordered"], supplier=supplier, product=x["p"]["code"], description=x["p"]["description"], qty=x["qty"], cost=cost,
                   order_value="={qty}*{cost}", due=x["due"], received=x["received"], received_qty=x["got"], received_value="={received_qty}*{cost}",
                   status=status, note=x["note"]), extra=extra)
        if x is dear:
            odd("QO7", s, "G%d" % row, "Dearer than the price list; the note says a one-off surcharge was agreed.")
        if x is part:
            odd("QO8", s, "K%d" % row, "Fewer received than ordered; the note says the supplier credited the shortage.")

    for x in pos:
        po_row(x)
        if again is not None:
            count += 1
            if count == 3:
                if on("Q07"):
                    po_row(twice, extra=True)
                    here("Q07", s, "A%d:M%d" % (s.r - 1, s.r - 1))
                else:
                    here("Q07", s, "A%d:M%d" % (s.r, s.r))
        if x is twice:
            again = x
    s.line("total", ["Still to come", '=SUMIFS(H%d:H%d,M%d:M%d,"Open")' % (t.first, t.rows[-1], t.first, t.rows[-1])], ["", "cash"], row=top)
    s = b.sheet("Received")
    s.line("title", ["Cases received by month"])
    s.blank()
    s.line("header", ["Code", "Jan", "Feb", "Mar"])
    listed = [p for p in products if p["code"] != Q_NEW] + [by_code[Q_NEW]]
    month = lambda m, c: 'POs!J:J,">="&DATE(2025,%d,1),POs!J:J,"<"&DATE(2025,%d,1)' % (m, m + 1)
    first = s.r
    for p in listed:
        s.line("report", [p["code"]] + ["=SUMIFS(POs!K:K,POs!D:D,$A%d,%s)" % (s.r, month(m, 0)) for m in (1, 2, 3)], ["", "whole", "whole", "whole"])
    last = s.r - 1
    s.line("total", ["Cases"] + ["=SUM(%s%d:%s%d)" % (c, first, c, last) for c in "BCD"], ["", "whole", "whole", "whole"])
    value_row = s.line("total", ["Value GBP"] + ["=SUMIFS(POs!L:L,%s)" % month(m, 0) for m in (1, 2, 3)], ["", "cash", "cash", "cash"])
    pasted = {m: {p["code"]: b.get("Received", "BCD"[m - 1] + str(first + i)) for i, p in enumerate(listed)} for m in (1, 2, 3)}
    s = b.sheet("Suppliers")
    t = s.table(Q_SUPPLIER)
    for name, contact, lead, account in Q_SUPPLIERS:
        t.add(dict(name=name, contact=contact, lead_days=lead, account=account))
    books.append(b)

    # stock, one sheet a month
    b = stock = Book(co, "Stock 2025.xlsx", style)
    row_of, stock_total = {}, {}
    for m, name in ((1, "Jan"), (2, "Feb"), (3, "Mar")):
        s = b.sheet(name)
        s.line("title", ["Stock sheet " + dt.date(2025, m, 1).strftime("%B %Y") + " (cases)"])
        s.line("note", ["Received: paste from the purchase order file. Despatched: from the warehouse sheets."])
        t = s.table(Q_STOCK, implied={"month": "2025-%02d" % m})
        items = [p for p in products if m == 3 or p["code"] != Q_NEW]
        end = s.r + len(items) - 1
        a1, a2 = end + 5, end + 4 + len(adjust[m])
        slide = [p["code"] for p in listed] if m == 3 and on("Q06") else [p["code"] for p in items]
        for i, p in enumerate(items):
            c, r = p["code"], s.r
            if m == 1:
                start = opening[c]
            elif c == Q_NEW:
                start = 0
            else:
                start = "=%s!G%d" % (("Jan", "Feb")[m - 2], row_of[c])
                if m == 2 and c == "DS-302":
                    if on("Q05"):
                        start = "=Jan!C%d" % row_of[c]
                    here("Q05", s, "C%d" % r)
            t.add(dict(product=c, description=p["description"], opening=start, received=int(pasted[m][slide[i]]), sold=sold[m][c],
                       adjusted="=SUMIFS($C$%d:$C$%d,$B$%d:$B$%d,{product})" % (a1, a2, a1, a2), closing="={opening}+{received}-{sold}+{adjusted}",
                       cost=p["cost"], value="={closing}*{cost}"))
            if m == 3 and c == Q_NEW:
                here("Q06", s, "D%d:D%d" % (r, end))
                odd("QO10", s, "C%d:C%d" % (r, end), "The new product opens at a typed zero and the formulas below it point one row up in February's sheet, because its row was added in March.")
        row_of = {p["code"]: t.rows[i] for i, p in enumerate(items)}
        stock_total[m] = "I%d" % s.line("total", ["Stock value", None, None, None, None, None, None, None, "=SUM(I%d:I%d)" % (t.first, end)], "cash")
        s.blank()
        s.line("section", ["Adjustments this month"])
        t2 = s.table(Q_ADJUST)
        for a in adjust[m]:
            t2.add(dict(date=a[0], product=a[1], qty=a[2], reason=a[3], by=a[4]))
            if a[2] == -30:
                odd("QO9", s, t2.at("qty"), "A large write-off, explained by the roof leak.")
        assert (t2.first, t2.rows[-1]) == (a1, a2)
    books.append(b)

    # debtors at 31 March
    b = Book(co, "Aged debtors 31 Mar 2025.xlsx", style)
    s = b.sheet("Debtors")
    s.line("title", ["Aged debtors"])
    s.line("note", ["As at", dt.date(2025, 3, 31)], ["", "date"])
    s.blank()
    t = s.table(Q_DEBT)
    avoid = {inv["no"] for m in invoices for inv in invoices[m] for x in inv["lines"] if x in (typed_over, swapped, big, clear) or x["qty"] < 0}
    picks = [i for i in jan[3::7] if i["no"] not in avoid] + [i for i in feb[1::4] if i["no"] not in avoid] + [i for i in mar[2::2] if i["no"] not in avoid]
    for must in (feb[0], feb[11]):
        if must not in picks:
            picks.append(must)
    open_items = []
    for inv in picks:
        gross = 0
        for x in inv["lines"]:
            net = xlround(x["qty"] * x["price"] * (1 - Q_BANDS[terms[inv["customer"]][3]]), 2)
            gross += net + xlround(net * 0.2, 2)
        open_items.append(dict(customer=inv["customer"], no=inv["no"], date=inv["date"], amount=money(gross), paid=0, note=None, inv=inv))
    for customer, no, day, amount, paid, note in (
            ("Marlpit Social Club", "Q-3988", dt.date(2024, 11, 21), 214.56, 0, "Chased 3 times, promised end April"),
            ("Oxbow Events", "Q-4012", dt.date(2024, 12, 5), 902.40, 600, "Paying off monthly"),
            ("St Orrin's Hospice", "Q-4077", dt.date(2024, 12, 19), 331.20, 0, "In dispute, short delivery"),
            ("Glasswing Hotels", "CN-018", dt.date(2025, 3, 11), -186.48, 0, "Credit note, broken mugs")):
        open_items.append(dict(customer=customer, no=no, date=day, amount=amount, paid=paid, note=note, inv=None))
    open_items.sort(key=lambda x: (x["customer"], x["date"], x["no"]))
    spelled = {"Fennick & Daughters": "Fennick and Daughters", "St Orrin's Hospice": "St Orrins Hospice"}
    first_row, names = s.r, []
    for customer in dict.fromkeys(x["customer"] for x in open_items):
        shown, first = spelled.get(customer, customer), s.r
        names.append((customer, shown))
        for x in [x for x in open_items if x["customer"] == customer]:
            r, day, days, amount = s.r, x["date"], terms[customer][2], x["amount"]
            if x["inv"] is feb[0]:
                if on("Q09"):
                    day = dt.date(day.year, day.day, day.month)
                here("Q09", s, "C%d" % r)
            if x["inv"] is feb[11]:
                if on("Q10"):
                    days = 30
                here("Q10", s, "D%d" % r)
            if x["no"] == "CN-018":
                if on("Q11"):
                    amount = -amount
                here("Q11", s, "F%d" % r)
            t.add(dict(customer=shown, invoice=x["no"], date=day, terms=days, due="={date}+{terms}", amount=amount, paid=x["paid"] or None,
                       open="={amount}-{paid}", days="=MAX(0,$B$2-{due})", b0="=IF({days}=0,{open},0)", b1="=IF(AND({days}>0,{days}<=30),{open},0)",
                       b2="=IF(AND({days}>30,{days}<=60),{open},0)", b3="=IF({days}>60,{open},0)", note=x["note"]))
        sub = lambda a, z: [None if c in "BCDEI" else "=SUBTOTAL(9,%s%d:%s%d)" % (c, a, c, z) for c in "BCDEFGHIJKLM"]
        s.line("total", [shown + " total"] + sub(first, s.r - 1), "cash")
    last_row = s.r - 1
    s.blank()
    s.line("total", ["ALL CUSTOMERS"] + sub(first_row, last_row), "cash")
    s = b.sheet("Limits")
    t = s.table(Q_LIMIT)
    for customer, shown in names:
        t.add(dict(customer=shown, open="=SUMIFS(Debtors!H:H,Debtors!A:A,{customer})", limit=rng.choice([1000, 1500, 2500, 4000]) if terms[customer][3] != "C" else 6000,
                   headroom="={limit}-{open}"))
    s.line("total", ["Total", "=SUM(%s)" % t.span("open")], ["", "cash"])
    books.append(b)

    # quarter summary
    b = Book(co, "Q1 summary.xlsx", style)
    s = b.sheet("Summary")
    s.line("title", ["Quellmere - quarter 1 summary 2025"])
    s.line("note", ["Figures in black are pasted from the other files. Sales and costs ex VAT."])
    s.blank()
    s.line("header", ["GBP", "January", "February", "March", "Quarter 1", "Where it comes from"])
    w = ["", "whole", "whole", "whole", "whole", ""]
    sales = [sales_books[m].get("By customer", totals[m]["by_customer"]) for m in (1, 2, 3)]
    if on("Q12"):
        sales[2] = sales_books[3].get("Sales", totals[3]["gross"])
    r = s.line("report", ["Net sales"] + [money(x) for x in sales] + ["=SUM(B5:D5)", "Sales files, By customer total"], w)
    here("Q12", s, "D%d" % r)
    closing = [stock.get(n, stock_total[m]) for m, n in ((1, "Jan"), (2, "Feb"), (3, "Mar"))]
    if on("Q13"):
        closing[1] += 30 * by_code["PH-102"]["cost"]
    start_value = money(sum(opening[p["code"]] * p["cost"] for p in products))
    s.line("report", ["Opening stock", start_value, "=B8", "=C8", "=B6", "December stock take, then last month's closing"], w)
    s.line("report", ["Purchases received"] + [money(pob.get("Received", c + str(value_row))) for c in "BCD"] + ["=SUM(B7:D7)", "Purchase orders, Received value"], w)
    r = s.line("report", ["Closing stock"] + [money(x) for x in closing] + ["=D8", "Stock file, bottom of each sheet"], w)
    here("Q13", s, "C%d" % r)
    s.line("report", ["Cost of sales"] + ["=%s6+%s7-%s8" % (c, c, c) for c in "BCDE"], w)
    s.line("total", ["Gross profit"] + ["=%s5-%s9" % (c, c) for c in "BCDE"], w)
    s.line("report", ["Gross profit %"] + ["=%s10/%s5" % (c, c) for c in "BCDE"], ["", "pct", "pct", "pct", "pct"])
    s.blank()
    t = s.table(Q_OVERHEAD, header=False)
    for line, a, step, source in (("Wages", 1880, 0, "Payroll bureau"), ("Storage unit rent", 540, 0, "Fixed"), ("Van and fuel", 212, 17, "Card statement"),
                                  ("Insurance", 88, 0, "Fixed"), ("Other", 105, -12, "Bank")):
        t.add(dict(line=line, jan=a, feb=a + step, mar=a + 2 * step + (180 if line == "Van and fuel" else 0), total="=SUM({jan}:{mar})", source=source))
    s.line("total", ["Overheads"] + ["=SUM(%s13:%s17)" % (c, c) for c in "BCDE"], w)
    s.line("total", ["Operating profit"] + ["=%s10-%s18" % (c, c) for c in "BCDE"], w)
    books.append(b)
    return books


# ================================================================ 2. dental group (the tidy one)

V_APPT = Table("appointment", "One booked appointment", ["appointment_id"], [
    ("appointment_id", "appointment_id", "text", ""), ("date", "date", "date", "date"), ("clinic", "clinic", "text", ""),
    ("practitioner_id", "practitioner_id", "text", ""), ("patient_ref", "patient_ref", "text", ""), ("procedure", "procedure", "text", ""),
    ("minutes", "minutes", "whole number", ""), ("status", "status", "text", ""), ("fee_usd", "fee_usd", "money", "cash"), ("payer", "payer", "text", "")],
    {"clinic": "clinic.clinic", "practitioner_id": "practitioner.practitioner_id", "procedure": "procedure.procedure", "payer": "insurer.insurer"},
    note="One table from three monthly files. payer is 'Self-pay' when there is no insurer.")
V_CLINIC = Table("clinic", "A dental clinic of the group", ["clinic"], [
    ("clinic", "clinic", "text", ""), ("name", "name", "text", ""), ("chairs", "chairs", "whole number", ""), ("opened", "opened", "date", "date"), ("note", "note", "text", "")])
V_PRACT = Table("practitioner", "A dentist, hygienist or locum", ["practitioner_id"], [
    ("practitioner_id", "practitioner_id", "text", ""), ("name", "name", "text", ""), ("role", "role", "text", ""), ("rate_usd", "hourly_rate_1_jul", "money", "cash"),
    ("note", "note", "text", "")])
V_PROC = Table("procedure", "A treatment with its standard length and fee", ["procedure"], [
    ("procedure", "procedure", "text", ""), ("name", "name", "text", ""), ("standard_minutes", "standard_minutes", "whole number", ""), ("fee_usd", "fee_usd", "money", "cash")])
V_INSURER = Table("insurer", "An insurer and the share of the fee it covers", ["insurer"], [
    ("insurer", "insurer", "text", ""), ("cover", "cover", "percent", "pct"), ("pays_in_days", "pays_in_days", "whole number", "")])
V_HOURS = Table("practitioner_hours", "Hours and pay of one practitioner at one clinic in one month", ["month", "practitioner_id", "clinic"], [
    ("practitioner_id", "practitioner_id", "text", ""), ("name", "name", "text", ""), ("clinic", "clinic", "text", ""),
    ("w1", "week_1", "number", "one"), ("w2", "week_2", "number", "one"), ("w3", "week_3", "number", "one"), ("w4", "week_4", "number", "one"), ("w5", "week_5", "number", "one"),
    ("hours", "hours", "number", "one"), ("rate_usd", "rate_usd", "money", "cash"), ("pay_usd", "pay_usd", "money", "cash"), ("note", "note", "text", "")],
    {"practitioner_id": "practitioner.practitioner_id", "clinic": "clinic.clinic"},
    note="The month is only in the sheet name. July and September have four pay weeks, August five.",
    wide=dict(columns=["w1", "w2", "w3", "w4", "w5"], become=["week", "week_hours"], identifies_a_row=["month", "practitioner_id", "clinic", "week"], rows=118))
V_ORDER = Table("consumable_order", "One item ordered for one clinic", ["date", "clinic", "item"], [
    ("date", "Date", "date", "iso"), ("clinic", "Clinic", "text", ""), ("item", "Item", "text", ""), ("qty", "Qty", "whole number", "whole"),
    ("unit_price", "Unit price", "money", "cash"), ("total", "Total", "money", "cash"), ("supplier", "Supplier", "text", ""), ("note", "Note", "text", "")],
    {"clinic": "clinic.clinic", "item": "consumable_item.item"})
V_ITEM = Table("consumable_item", "A consumable we keep in stock", ["item"], [
    ("item", "Item", "text", ""), ("unit", "Unit", "text", ""), ("price", "Agreed price", "money", "cash"), ("ordered", "Units ordered so far", "whole number", "whole")])
V_CLAIM = Table("insurer_claim", "One claim sent to an insurer for one appointment", ["claim_id"], [
    ("claim_id", "claim_id", "text", ""), ("appointment_id", "appointment_id", "text", ""), ("insurer", "insurer", "text", ""), ("sent", "sent", "date", "date"),
    ("billed", "billed_usd", "money", "cash"), ("cover", "cover", "percent", "pct"), ("expected", "expected_usd", "money", "cash"), ("paid_on", "paid_on", "date", "date"),
    ("paid", "paid_usd", "money", "cash"), ("shortfall", "shortfall_usd", "money", "cash"), ("status", "status", "text", ""), ("note", "note", "text", "")],
    {"appointment_id": "appointment.appointment_id", "insurer": "insurer.insurer"})
V_INPUT = Table("clinic_month", "Pasted monthly figures of one clinic", ["month", "clinic"], [
    ("month", "month", "text", ""), ("clinic", "clinic", "text", ""), ("fees", "fees", "money", "cash"), ("pay", "practitioner_pay", "money", "cash"),
    ("consumables", "consumables", "money", "cash"), ("hours", "clinical_hours", "number", "one"), ("rent", "rent", "money", "cash"), ("admin", "admin_and_other", "money", "cash")],
    {"clinic": "clinic.clinic"}, note="fees, practitioner_pay, consumables and clinical_hours are copies of figures calculated in the other files.")

mistake("V01", "typing", "The fee has an extra zero: ten times the fee on the price list for this procedure.", "rules",
        "It differs from the fee of the same procedure everywhere else.", "Extra digit: EuSpRIG FH1204, FH1209 ISTA (bills tenfold)")
mistake("V02", "copy and paste", "Three August appointments were pasted again at the bottom of the September file.", "rules",
        "The appointment numbers repeat and the dates are outside the month.", "Same data in two periods: EuSpRIG FH1229 Federal Reserve")
mistake("V03", "typing", "A cancelled appointment still carries a fee, which is counted in the clinic's income.", "understanding",
        "The note on the summary says cancelled and missed visits carry no fee; a program would have to learn that from the other rows.", "Data input error: Powell, Baker and Lawson 2009")
mistake("V04", "formula", "The group's no-show rate is the average of the three clinics' rates instead of all no-shows divided by all bookings.", "understanding",
        "The formula works and looks sensible; you need to know that the clinics differ in size, or compare with July and August.", "Wrong average: EuSpRIG POB1301 JPMorgan, POB1904 Stroudsburg")
mistake("V05", "formula", "The hours total was copied from July and adds four weeks; August has five.", "rules",
        "The sum leaves out the filled column right next to it.", "Range too short: EuSpRIG POB1302, POB2102 (one week instead of two)")
mistake("V06", "typing", "The decimal point is missing: 185 hours in one week instead of 18.5.", "rules", "There are only 168 hours in a week.",
        "Slipped decimal: EuSpRIG FH1209, Panko mechanical errors")
mistake("V07", "files disagree", "The old hourly rate is still used in September; the reference file says it went up on 1 September.", "understanding",
        "The new rate is only written in a sentence in the note column.", "Update not carried over: EuSpRIG POB1705 SLO County pay rises")
mistake("V08", "typing", "Quantity and unit price are typed in each other's column. The line total is right, the units ordered are not.", "rules",
        "The unit price differs from the agreed price and the quantity is not a whole number.", "Fields swapped: EuSpRIG FH1231 Waterschap Veluwe, FH1208")
mistake("V09", "formula", "The July column stops before 31 July, so orders on the last day are in no month.", "rules",
        "The end date differs from the pattern in the other columns, and the months do not add up to the order list.", "Wrong period: EuSpRIG POB2401, POB2102")
mistake("V10", "formula", "The lookup range was not extended when the last insurer was added; the error is hidden as 0% cover.", "rules",
        "The range ends one row above the last insurer and IFERROR turns the failure into zero.", "Lookup errors: EuSpRIG POB2309 ANRO")
mistake("V11", "typing", "The amount paid is stored as text, so the summary does not add it.", "rules", "A number stored as text in a column of numbers.",
        "Numbers read as text: EuSpRIG FH1215, POB2309")
mistake("V12", "files disagree", "The claim quotes the wrong appointment number: that appointment was missed and belongs to another patient.", "rules",
        "Looking up the number shows a no-show with no fee and a different insurer or amount.", "Transcription error: EuSpRIG FH1219 Oxford HAT")
mistake("V13", "copy and paste", "The September fees of two clinics are pasted the wrong way round.", "rules",
        "Each figure equals the other clinic's total in the appointments file. The group total still looks right.", "Swapped rows: EuSpRIG POB1903, POB2305")
mistake("V14", "typing", "Refunds are typed as a negative in a line that is already subtracted, so they are added to income.", "understanding",
        "The label says 'Less'; the other months are positive.", "Wrong sign: EuSpRIG POB2106")

MODEL["vellbrook_dental_group"] = dict(
    company="Vellbrook Dental Group (invented)", about="Three dental clinics, July to September 2025, USD. The tidy company: exports with one header row",
    same_thing=[dict(means="Dr Mina Okonjo-Reyes", spellings=["Dr Mina Okonjo-Reyes", "Okonjo-Reyes, M."], where="practitioner_hours.name, practitioner.name"),
                dict(means="Harbor (HB)", spellings=["HB", "Harbor", "Harbor Street"], where="clinic codes in the data, names in reports"),
                dict(means="Millrace (MR)", spellings=["MR", "Millrace"], where="clinic codes in the data, names in reports"),
                dict(means="Juniper (JN)", spellings=["JN", "Juniper", "Juniper Park"], where="clinic codes in the data, names in reports")],
    links_between_files=["insurer_claims points to the appointments files by appointment_id",
                         "monthly_results 'inputs' takes fees from appointments summary, pay and hours from practitioner_hours, consumables from consumables By month",
                         "reference.xlsx holds the lists every other file uses"])

V_CLINICS = [("HB", "Harbor Street", 4, dt.date(2011, 3, 1), None), ("MR", "Millrace", 3, dt.date(2016, 9, 12), None),
             ("JN", "Juniper Park", 2, dt.date(2025, 8, 4), "Opened 4 August 2025")]
V_PEOPLE = [("DR01", "Dr Mina Okonjo-Reyes", "Dentist", 118, None), ("DR02", "Dr Caspar Lindqvall", "Dentist", 112, None),
            ("DR03", "Dr Ilse Barrowmane", "Dentist", 109, "Rate goes to 116.00 from 1 September 2025, letter signed 14 August"), ("DR04", "Dr Tobin Achterra", "Dentist", 105, "On parental leave from 1 August"),
            ("DR05", "Dr Sunniva Pell", "Dentist", 107, "Starts 4 August"), ("LC01", "Dr Remy Vasko (locum)", "Dentist", 165, "Agency rate, covers DR04"),
            ("HY01", "Odile Farran", "Hygienist", 52, None), ("HY02", "Bram Tesfell", "Hygienist", 49.5, None), ("HY03", "Neve Calloran", "Hygienist", 51, "Works at two clinics")]
V_PROCS = [("EX10", "Check-up", 30, 95), ("HY20", "Cleaning", 45, 125), ("XR05", "X-ray set", 15, 78), ("FL30", "Filling, one surface", 40, 210), ("FL32", "Filling, two surfaces", 55, 285),
           ("RC40", "Root canal", 90, 980), ("CR50", "Crown", 75, 1240), ("IM60", "Implant", 180, 2950), ("ET70", "Extraction", 35, 265), ("PO00", "Post-op check", 15, 0)]
V_INSURERS = [("Bluecove Dental", 0.8, 21), ("Harrowline Mutual", 0.7, 30), ("Pinebank Health", 0.75, 28), ("Statewide Smile", 0.6, 45), ("Tessaro Benefits", 0.65, 30)]
V_NAMES = {"HB": "Harbor", "MR": "Millrace", "JN": "Juniper"}


def vellbrook():
    rng, co = random.Random("vellbrook"), "vellbrook_dental_group"
    style = look("#2F6F6B", font="Arial", size=10, date="m/d/yyyy", iso={"num_format": "yyyy-mm-dd"}, filled=False)
    fees = {p[0]: p[3] for p in V_PROCS}
    mins = {p[0]: p[2] for p in V_PROCS}
    cover = {i[0]: i[1] for i in V_INSURERS}
    books, months = [], {7: "July", 8: "August", 9: "September"}
    closed = (dt.date(2025, 7, 4), dt.date(2025, 9, 1))
    staff = {7: {"HB": ["DR01", "DR02", "HY01", "HY03"], "MR": ["DR03", "DR04", "HY02", "HY03"]},
             8: {"HB": ["DR01", "DR02", "HY01", "HY03"], "MR": ["DR03", "LC01", "HY02"], "JN": ["DR05", "HY03"]},
             9: {"HB": ["DR01", "DR02", "HY01"], "MR": ["DR03", "LC01", "HY02"], "JN": ["DR05", "HY03"]}}
    payer_of, appts, no = {}, {7: [], 8: [], 9: []}, 70211
    for m in appts:
        for day in workdays(2025, m, closed):
            for clinic, people in staff[m].items():
                if clinic == "JN" and day < dt.date(2025, 8, 4):
                    continue
                for _ in range({"HB": 6, "MR": 5, "JN": 3}[clinic] + rng.choice([-1, 0, 0, 1])):
                    who = rng.choice(people)
                    proc = rng.choice(["HY20", "HY20", "XR05", "EX10"]) if who.startswith("HY") else rng.choice(["EX10", "EX10", "XR05", "FL30", "FL30", "FL32", "RC40", "CR50", "ET70", "PO00"])
                    patient = "P-%d" % rng.randint(20100, 20899)
                    payer = payer_of.setdefault(patient, rng.choice([i[0] for i in V_INSURERS] + ["Self-pay", "Self-pay"]))
                    status = rng.choices(["Completed", "No show", "Cancelled"], [86, {"HB": 5, "MR": 8, "JN": 16}[clinic], 7])[0]
                    appts[m].append(dict(id="A%d" % no, date=day, clinic=clinic, who=who, patient=patient, proc=proc, minutes=mins[proc] + rng.choice([0, 0, 0, 5, 10]),
                                         status=status, payer=payer))
                    no += 1
    implant = next(a for a in appts[8][20:] if a["who"] == "DR01" and a["status"] == "Completed")
    implant.update(proc="IM60", minutes=180)
    ten = next(a for a in appts[8][30:] if a["proc"] == "HY20" and a["status"] == "Completed" and a["payer"] == "Self-pay")
    kept_fee = next(a for a in appts[7][25:] if a["status"] == "Cancelled" and fees[a["proc"]] >= 200)
    copied = appts[8][-14:-11]

    b = Book(co, "reference.xlsx", style)
    for name, table, rows in (("clinics", V_CLINIC, V_CLINICS), ("practitioners", V_PRACT, V_PEOPLE), ("procedures", V_PROC, V_PROCS), ("insurers", V_INSURER, V_INSURERS)):
        s = b.sheet(name)
        s.freeze = (1, 0)
        t = s.table(table)
        for row in rows:
            t.add(dict(zip(table.columns, row)))
            if row[0] == "LC01":
                odd("VO1", s, t.at("rate_usd"), "A much higher rate because it is an agency locum; the note says so.")
            if row[0] == "PO00":
                odd("VO2", s, t.at("fee_usd"), "Post-op checks are free, so a fee of zero is right.")
    books.append(b)

    summary = {}
    for m, name in months.items():
        b = Book(co, "appointments_2025-%02d.xlsx" % m, style)
        s = b.sheet("appointments")
        s.freeze = (1, 0)
        t = s.table(V_APPT)

        def add(a, extra=False):
            fee = fees[a["proc"]] if a["status"] == "Completed" else 0
            if a is ten and not extra:
                if on("V01"):
                    fee *= 10
                here("V01", s, t.cols["fee_usd"] + str(s.r))
            if a is kept_fee:
                if on("V03"):
                    fee = fees[a["proc"]]
                here("V03", s, t.cols["fee_usd"] + str(s.r))
            t.add(dict(appointment_id=a["id"], date=a["date"], clinic=a["clinic"], practitioner_id=a["who"], patient_ref=a["patient"], procedure=a["proc"],
                       minutes=a["minutes"], status=a["status"], fee_usd=fee, payer=a["payer"]), extra=extra)
            if a is implant:
                odd("VO3", s, t.at("minutes"), "Three hours is the standard length of an implant, and it is the only one.")

        for a in appts[m]:
            add(a)
        if m == 9:
            r = s.r
            if on("V02"):
                for a in copied:
                    add(a, extra=True)
            here("V02", s, "A%d:J%d" % (r, r + 2))
        c = b.sheet("summary")
        c.line("title", ["%s 2025 by clinic" % name])
        c.line("note", ["Cancelled and missed visits carry no fee."])
        c.blank()
        c.line("header", ["clinic", "booked", "completed", "no_shows", "no_show_rate", "minutes_completed", "fees_usd"])
        clinics = list(staff[m])
        A = "appointments!"
        for clinic in clinics:
            r = c.r
            c.line("report", [clinic, "=COUNTIFS(%sC:C,A%d)" % (A, r), '=COUNTIFS(%sC:C,A%d,%sH:H,"Completed")' % (A, r, A), '=COUNTIFS(%sC:C,A%d,%sH:H,"No show")' % (A, r, A),
                              "=D%d/B%d" % (r, r), '=SUMIFS(%sG:G,%sC:C,A%d,%sH:H,"Completed")' % (A, A, r, A), "=SUMIFS(%sI:I,%sC:C,A%d)" % (A, A, r)],
                   ["", "whole", "whole", "whole", "pct", "whole", "cash"])
        r, last = c.r, c.r - 1
        if m == 7:
            odd("VO7", c, "A5:A6", "Only two clinics in July; the third opened on 4 August.")
        rate = "=D%d/B%d" % (r, r)
        if m == 9:
            if on("V04"):
                rate = "=AVERAGE(E5:E%d)" % last
            here("V04", c, "E%d" % r)
        c.line("total", ["group"] + ["=SUM(%s5:%s%d)" % (x, x, last) for x in "BCD"] + [rate] + ["=SUM(%s5:%s%d)" % (x, x, last) for x in "FG"],
               ["", "whole", "whole", "whole", "pct", "whole", "cash"])
        summary[m] = dict(fees={x: b.get("summary", "G%d" % (5 + i)) for i, x in enumerate(clinics)}, rate=b.get("summary", "E%d" % r))
        books.append(b)

    # hours
    b = Book(co, "practitioner_hours_2025-Q3.xlsx", style)
    people = {p[0]: p for p in V_PEOPLE}
    paid = {}
    for m, name in months.items():
        s = b.sheet(name)
        weeks = ["w1", "w2", "w3", "w4"] + (["w5"] if m == 8 else [])
        s.freeze = (1, 0)
        t = s.table(V_HOURS, ["practitioner_id", "name", "clinic"] + weeks + ["hours", "rate_usd", "pay_usd", "note"], implied={"month": "2025-%02d" % m})
        rows = [(who, clinic) for clinic, who_list in staff[m].items() for who in who_list]
        if m > 7:
            rows.insert(4, ("DR04", "MR"))
        short = []
        for who, clinic in rows:
            r, rate = s.r, people[who][3]
            note = None
            if who == "DR04" and m > 7:
                hours = [0] * len(weeks)
                note = "Parental leave"
                if m == 8:
                    odd("VO4", s, "D%d:H%d" % (r, r), "No hours for the whole month because of parental leave.")
            else:
                low, high = (6, 8) if who == "HY03" and m < 9 else (13, 18)
                hours = [rng.randint(low * 2, high * 2) / 2 for _ in weeks]
            if who == "DR01":
                note = "Includes Saturday clinic 12 July" if m == 7 else None
            if who == "HY02" and m == 7:
                hours[2] = 185 if on("V06") else 18.5
                here("V06", s, "F%d" % r)
            if who == "DR03" and m == 9:
                rate = 109 if on("V07") else 116
                here("V07", s, "I%d" % r)
            last_col = t.cols[weeks[-1]]
            if m == 8:
                short.append(r)
                if on("V05"):
                    last_col = "G"
            row = dict(practitioner_id=who, name="Okonjo-Reyes, M." if who == "DR01" and m == 9 else people[who][1], clinic=clinic, rate_usd=rate,
                       hours="=SUM(D{r}:%s{r})" % last_col, pay_usd="={hours}*{rate_usd}", note=note)
            row.update(zip(weeks, hours))
            t.add(row)
            if who == "HY03" and clinic == "MR" and m == 7:
                odd("VO5", s, "A%d" % r, "The same hygienist appears twice because they work at two clinics.")
        if m == 8:
            here("V05", s, "I%d:I%d" % (short[0], short[-1]))
        h, p = t.cols["hours"], t.cols["pay_usd"]
        s.line("total", ["total"] + [None] * (number(h) - 2) + ["=SUM(%s)" % t.span("hours"), None, "=SUM(%s)" % t.span("pay_usd")], [""] * (number(h) - 1) + ["one", "", "cash"])
        s.blank()
        s.line("header", ["clinic", "hours", "pay_usd"])
        paid[m] = {}
        for clinic in staff[m]:
            r = s.line("report", [clinic] + ["=SUMIFS(%s$%d:%s$%d,C$%d:C$%d,A%d)" % (x, t.first, x, t.rows[-1], t.first, t.rows[-1], s.r) for x in (h, p)], ["", "one", "cash"])
            paid[m][clinic] = (b.get(name, "B%d" % r), b.get(name, "C%d" % r))
    books.append(b)

    # consumables
    items = [("Nitrile gloves M", "box of 100", 8.9), ("Nitrile gloves S", "box of 100", 8.9), ("Bibs", "pack of 500", 21.5), ("Anesthetic cartridges", "box of 50", 46), ("Composite A2", "syringe", 38.75),
             ("Suction tips", "bag of 100", 6.4), ("Sterilization pouches", "box of 200", 14.2), ("Impression material", "cartridge", 29.6), ("Masks", "box of 50", 7.25), ("Fluoride varnish", "box of 50", 62)]
    price = {i[0]: i[2] for i in items}
    orders = set()
    while len(orders) < 74:
        m = rng.choice([7, 8, 9])
        day, clinic = rng.choice(workdays(2025, m, closed)), rng.choice(list(staff[m]))
        if clinic == "JN" and day < dt.date(2025, 8, 4) or day == dt.date(2025, 7, 31):
            continue
        orders.add((day, clinic, rng.choice(items)[0]))
    orders |= {(dt.date(2025, 7, 31), "HB", "Composite A2"), (dt.date(2025, 7, 31), "MR", "Anesthetic cartridges"), (dt.date(2025, 7, 31), "HB", "Bibs")}
    orders = sorted(orders)
    b = Book(co, "consumables_2025.xlsx", style)
    s = b.sheet("Orders")
    s.freeze = (1, 0)
    t = s.table(V_ORDER)
    swapped_done = False
    returned = 0
    for k, (day, clinic, item) in enumerate(orders):
        qty, each, note = rng.choice([2, 3, 4, 5, 6, 8, 10, 12]), price[item], None
        if k > 40 and not swapped_done and item in ("Masks", "Suction tips", "Nitrile gloves M", "Sterilization pouches"):
            swapped_done = True
            qty = 12
            if on("V08"):
                qty, each = each, qty
            here("V08", s, "D%d:E%d" % (s.r, s.r))
        elif k > 55 and not returned and item != "Bibs":
            qty, note, returned = -2, "Returned, wrong size sent, credit received", 1
        t.add(dict(date=day, clinic=clinic, item=item, qty=qty, unit_price=each, total="={qty}*{unit_price}", supplier=rng.choice(["Dentaro Supply", "Dentaro Supply", "Mollivane Medical"]), note=note))
        if note:
            odd("VO6", s, t.at("qty"), "A negative order is a return with a credit.")
    s = b.sheet("Items")
    t = s.table(V_ITEM)
    for item, unit, each in items:
        t.add(dict(item=item, unit=unit, price=each, ordered="=SUMIFS(Orders!D:D,Orders!C:C,{item})"))
    s = b.sheet("By month")
    s.line("title", ["Consumables by clinic, USD"])
    s.blank()
    s.line("header", ["Clinic", "July", "August", "September", "Quarter"])
    for clinic in V_NAMES:
        cells = []
        for m in months:
            end = "DATE(2025,%d,1)" % (m + 1)
            if m == 7 and on("V09"):
                end = "DATE(2025,7,31)"
            cells.append('=SUMIFS(Orders!$F:$F,Orders!$B:$B,$A%d,Orders!$A:$A,">="&DATE(2025,%d,1),Orders!$A:$A,"<"&%s)' % (s.r, m, end))
        s.line("report", [clinic] + cells + ["=SUM(B%d:D%d)" % (s.r, s.r)], ["", "cash", "cash", "cash", "cash"])
    here("V09", s, "B4:B6")
    s.line("total", ["Group"] + ["=SUM(%s4:%s6)" % (c, c) for c in "BCDE"], ["", "cash", "cash", "cash", "cash"])
    used = {m: {c: b.get("By month", "BCD"[m - 7] + str(4 + i)) for i, c in enumerate(V_NAMES)} for m in months}
    books.append(b)

    # claims
    b = Book(co, "insurer_claims_2025-Q3.xlsx", style)
    s = b.sheet("claims")
    s.freeze = (1, 0)
    t = s.table(V_CLAIM)
    insured = [a for m in months for a in appts[m] if a["status"] == "Completed" and a["payer"] != "Self-pay" and fees[a["proc"]] > 0 and a is not ten]
    chosen = sorted(insured, key=lambda a: a["id"])
    last_insurer = 5 if on("V10") else 6
    text_at = next(k for k, a in enumerate(chosen) if k > 30 and a["date"].month == 7 and a["payer"] == "Harrowline Mutual")
    wrong_at = next(k for k, a in enumerate(chosen) if k > 60 and a["date"].month == 8 and k != text_at)
    missed = next(a for a in appts[8] if a["status"] == "No show" and a["payer"] != chosen[wrong_at]["payer"] and a["patient"] != chosen[wrong_at]["patient"])
    capped = 0
    for k, a in enumerate(chosen):
        r, due = s.r, xlround(fees[a["proc"]] * cover[a["payer"]], 2)
        days = dict((i[0], i[2]) for i in V_INSURERS)[a["payer"]] + rng.randint(-4, 9)
        sent = a["date"] + dt.timedelta(rng.choice([1, 2, 3]))
        done = sent + dt.timedelta(days)
        status, note, amount = "Paid", None, due
        if done > dt.date(2025, 9, 30):
            done, status, amount = None, "Pending", None
        elif k != text_at and rng.random() < 0.05:
            status, amount, note = "Rejected", 0, "Patient's yearly limit reached"
        elif k != text_at and a["proc"] == "CR50" and capped < 3:
            capped, amount, note = capped + 1, 700, "Insurer caps crowns at 700"
        elif k > 20 and "VO8" not in ODD_PLACES and k != text_at:
            amount, note = money(due + 60), "Includes 60.00 for an older claim they had underpaid"
            odd("VO8", s, "I%d" % r, "Paid more than expected; the note explains the extra.")
        ident = a["id"]
        if k == wrong_at:
            if on("V12"):
                ident = missed["id"]
            here("V12", s, "B%d" % r)
        if k == text_at:
            if on("V11"):
                amount = "%.2f" % amount
            here("V11", s, "I%d" % r)
        t.add(dict(claim_id="C-%d" % (3301 + k), appointment_id=ident, insurer=a["payer"], sent=sent, billed=fees[a["proc"]],
                   cover="=IFERROR(VLOOKUP({insurer},insurers!$A$2:$B$%d,2,FALSE),0)" % last_insurer, expected="=ROUND({billed}*{cover},2)", paid_on=done, paid=amount,
                   shortfall='=IF({status}="Pending",0,{expected}-{paid})', status=status, note=note))
    here("V10", s, "F2:F%d" % t.rows[-1])
    s = b.sheet("insurers")
    t = s.table(V_INSURER, copy=True)
    for row in V_INSURERS:
        t.add(dict(zip(V_INSURER.columns, row)))
    s = b.sheet("by_insurer")
    s.line("header", ["insurer", "claims", "billed_usd", "expected_usd", "paid_usd", "pending_usd"])
    C = "claims!"
    for name, _, _ in V_INSURERS:
        r = s.r
        s.line("report", [name, "=COUNTIFS(claims!C:C,A%d)" % r] + ["=SUMIFS(claims!%s:%s,claims!C:C,A%d)" % (x, x, r) for x in "EGI"] +
               ['=SUMIFS(claims!G:G,claims!C:C,A%d,claims!K:K,"Pending")' % r], ["", "whole", "cash", "cash", "cash", "cash"])
    s.line("total", ["total"] + ["=SUM(%s2:%s6)" % (c, c) for c in "BCDEF"], ["", "whole", "cash", "cash", "cash", "cash"])
    books.append(b)

    # results
    b = Book(co, "monthly_results_2025-Q3.xlsx", style)
    s = b.sheet("results")
    s.line("title", ["Vellbrook Dental Group - results by clinic, Q3 2025"])
    s.line("note", ["USD. Every figure comes from the inputs sheet except refunds, which are typed here."])
    s.blank()
    cols, col = [], 2
    for m, name in months.items():
        n = len(staff[m]) + 1
        s.merge(s.r, col, col + n - 1, name)
        cols += [(m, c, col + i) for i, c in enumerate(list(staff[m]) + ["Group"])]
        col += n
    s.put(s.r, col, "Q3", "header")
    s.kinds.append(dict(kind="header", row=s.r, first=2, last=col, table=None))
    s.r += 1
    s.line("header", [None] + [V_NAMES.get(c, c) for _, c, _ in cols] + ["Group"])
    row = {k: s.r + i for i, k in enumerate(("fees", "refunds", "net", "pay", "consumables", "rent", "admin", "costs", "result", "margin", "hours", "per_hour"))}
    input_row, k = {}, 2
    for m in months:
        for c in staff[m]:
            input_row[m, c], k = k, k + 1
    refunds = {(7, "HB"): 190, (7, "MR"): 0, (8, "HB"): 420, (8, "MR"): 95, (8, "JN"): 0, (9, "HB"): 265, (9, "MR"): 125, (9, "JN"): 78}
    labels = dict(fees="Fees", refunds="Less: refunds to patients", net="Net fees", pay="Practitioner pay", consumables="Consumables", rent="Rent", admin="Admin and other", costs="Total costs",
                  result="Clinic result", margin="Result as % of net fees", hours="Clinical hours", per_hour="Net fees per clinical hour")
    source = dict(fees="C", pay="D", consumables="E", hours="F", rent="G", admin="H")
    groups = [x for _, c, x in cols if c == "Group"]
    for key, label in labels.items():
        cells = []
        for m, c, x in cols + [(0, "Q3", col)]:
            L = letter(x)
            if key == "net":
                f = "=%s%d-%s%d" % (L, row["fees"], L, row["refunds"])
            elif key == "costs":
                f = "=SUM(%s%d:%s%d)" % (L, row["pay"], L, row["admin"])
            elif key == "result":
                f = "=%s%d-%s%d" % (L, row["net"], L, row["costs"])
            elif key == "margin":
                f = "=%s%d/%s%d" % (L, row["result"], L, row["net"])
            elif key == "per_hour":
                f = "=%s%d/%s%d" % (L, row["net"], L, row["hours"])
            elif c == "Q3":
                f = "=" + "+".join(letter(g) + str(row[key]) for g in groups)
            elif c == "Group":
                f = "=SUM(%s%d:%s%d)" % (letter(x - len(staff[m])), row[key], letter(x - 1), row[key])
            elif key == "refunds":
                f = refunds[m, c]
                if (m, c) == (8, "HB"):
                    f = -f if on("V14") else f
                    here("V14", s, L + str(row[key]))
            else:
                f = "=inputs!%s%d" % (source[key], input_row[m, c])
            cells.append(f)
        s.line("total" if key in ("net", "costs", "result") else "report", [label] + cells, [""] + [{"margin": "pct", "hours": "one"}.get(key, "cash")] * len(cells))
    odd("VO9", s, letter(next(x for m, c, x in cols if m == 8 and c == "JN")) + str(row["result"]), "Juniper loses money in its first month; it had just opened.")
    s.blank()
    s.line("header", ["Group no-show rate", "July", "August", "September"])
    s.line("report", ["From the appointments summaries"] + [round(summary[m]["rate"], 4) for m in months], ["", "pct", "pct", "pct"])
    s = b.sheet("inputs")
    t = s.table(V_INPUT)
    for (m, c), r in input_row.items():
        fee = summary[m]["fees"][c]
        if m == 9 and c != "HB":
            if on("V13"):
                fee = summary[m]["fees"]["JN" if c == "MR" else "MR"]
        t.add(dict(month="2025-%02d" % m, clinic=c, fees=money(fee), pay=money(paid[m][c][1]), consumables=money(used[m][c]), hours=paid[m][c][0],
                   rent={"HB": 3400, "MR": 2600, "JN": 2900}[c], admin={"HB": 1520, "MR": 1280, "JN": 1150}[c] + 15 * (m - 7)))
    first_month = letter(next(x for m, c, x in cols if m == 8 and c == "JN")) + str(row["result"])
    assert b.get("results", first_month) < 0  # the oddity noted above
    here("V13", s, "C%d:C%d" % (input_row[9, "MR"], input_row[9, "JN"]))
    books.append(b)
    return books


# ================================================================ 3. charity

T_LEDGER = Table("payment", "One payment made by the charity", ["ref"], [
    ("date", "Date", "date", "date"), ("ref", "Ref", "text", ""), ("payee", "Paid to", "text", ""), ("details", "Details", "text", ""),
    ("programme", "Programme", "text", ""), ("line", "Budget line", "text", ""), ("amount", "£", "money", "cash")],
    {"programme": "programme.programme", "line": "budget_line.line"}, note="Payments sit under a heading for each month, with a total under each month. Core is the general fund, not one of the programmes.")
T_DONATION = Table("donation", "One gift from a donor", ["quarter", "date", "donor", "type"], [
    ("date", "Date", "date", "date"), ("donor", "Donor", "text", ""), ("type", "Type", "text", ""), ("fund", "Fund", "text", ""), ("amount", "Amount £", "money", "cash"),
    ("gift_aid", "Gift Aid?", "yes/no", ""), ("reclaim", "Reclaim £", "money", "cash"), ("note", "Notes", "text", "")],
    {"fund": "fund.fund"}, note="One table from four quarterly sheets. In Q3 the Gift Aid column was moved in front of the amount.")
T_GRANT = Table("grant", "A grant awarded to the charity", ["ref"], [
    ("ref", "Ref", "text", ""), ("funder", "Funder", "text", ""), ("purpose", "What for", "text", ""), ("fund", "Fund", "text", ""), ("award", "Award £", "money", "whole"),
    ("start", "From", "date", "date"), ("end", "To", "date", "date"), ("received", "Received to date £", "money", "whole"), ("to_come", "Still to come £", "money", "whole"),
    ("note", "Conditions / notes", "text", "")], {"fund": "fund.fund"}, note="Open and finished grants are two groups under a heading; the group belongs in a status column.")
T_INSTALMENT = Table("grant_instalment", "One payment of a grant, due or received", ["ref", "due"], [
    ("ref", "Grant ref", "text", ""), ("funder", "Funder", "text", ""), ("due", "Due", "date", "date"), ("amount_due", "Due £", "money", "whole"), ("received_on", "Received", "date", "date"),
    ("received", "Received £", "money", "whole"), ("fund", "Fund", "text", ""), ("note", "Remittance says", "text", "")], {"ref": "grant.ref"})
T_FUND = Table("fund", "A fund and its movements over the year", ["fund"], [
    ("fund", "Fund", "text", ""), ("opening", "Balance 1 April 2024", "money", "whole"), ("grants", "Grants", "money", "whole"), ("donations", "Donations and Gift Aid", "money", "whole"),
    ("spent", "Spent", "money", "whole"), ("transfers", "Transfers", "money", "whole"), ("closing", "Balance 31 March 2025", "money", "whole"), ("note", "Notes", "text", "")])
T_SIGNED = Table("signed_balance", "Fund balances in last year's signed accounts", ["fund"], [
    ("fund", "Fund", "text", ""), ("closing", "31 March 2024", "money", "whole")], {"fund": "fund.fund"})
T_BUDGET = Table("budget_line", "Budget and actual for one line in one quarter", ["quarter", "line"], [
    ("line", "£", "text", ""), ("budget", "Budget", "money", "whole"), ("actual", "Actual", "money", "whole"), ("variance", "Variance", "money", "whole"),
    ("ytd_budget", "Budget", "money", "whole"), ("ytd_actual", "Actual", "money", "whole"), ("ytd_variance", "Variance", "money", "whole"), ("note", "Comment", "text", "")],
    note="Two merged headings sit above the columns: this quarter, and the year so far.")
T_BF = Table("brought_forward", "Year-so-far figures at the end of the quarter before, pasted from that report", ["quarter", "line"], [
    ("line", "Line", "text", ""), ("budget", "Budget to date", "money", "whole"), ("actual", "Actual to date", "money", "whole")], {"line": "budget_line.line"})
T_SESSION = Table("session", "One session run by a programme", ["date", "programme"], [
    ("date", "Date", "date", "date"), ("programme", "Programme", "text", ""), ("venue", "Venue", "text", ""), ("ages", "Age group", "text", ""), ("attended", "Attended", "whole number", ""),
    ("volunteers", "Volunteers", "whole number", ""), ("hours", "Volunteer hours", "number", "one"), ("comment", "Comment", "text", "")], {"programme": "programme.programme"})
T_PROGRAMME = Table("programme", "A programme with its yearly attendance target", ["programme"], [
    ("programme", "Programme", "text", ""), ("target", "Target attendances", "whole number", "whole"), ("actual", "Attendances so far", "whole number", "whole"),
    ("done", "% of target", "percent", "pct"), ("hours", "Volunteer hours", "number", "one"), ("lead", "Lead", "text", "")])

mistake("T01", "typing", "Two digits of the award are swapped: 45,000 instead of 54,000.", "understanding",
        "The note gives the award as four payments of 13,500; the instalments also add up to more than the award.", "Transposed digits: Panko and Halverson, mechanical errors")
mistake("T02", "typing", "The instalment is booked to the funder's other grant.", "understanding",
        "Both grants are from the same funder; only the remittance text says which one was paid.", "Money entered against the wrong heading: EuSpRIG FH1208 Flintshire")
mistake("T03", "typing", "Gift Aid is claimed on a gift from a company, which is not allowed.", "understanding",
        "You have to see that the donor is a company and know the Gift Aid rule, which is in the note on the sheet.", "Data input and rule error: Powell, Baker and Lawson 2009")
mistake("T04", "typing", "The year is wrong: 2023 instead of 2024.", "rules", "The date is outside the quarter of the sheet and out of order.", "Wrong date: EuSpRIG POB2401 Norges Bank")
mistake("T05", "formula", "The totals stop one row short and miss the last gift, added after the total was written.", "rules",
        "The sum ranges end one row above the last filled row.", "Row left out: EuSpRIG FH1226 Morgantown, FH1218")
mistake("T06", "formula", "The Q2 figure for community events reads the Q1 sheet.", "rules", "One formula in the column points at another sheet from its neighbours.",
        "Wrong cell reference: EuSpRIG MPC01 Utah education")
mistake("T07", "copy and paste", "The same gift is entered twice.", "rules", "Date, donor, type and amount repeat in the next rows.", "Counted twice: EuSpRIG POB1505 Fort Saskatchewan, FH1211 Denbighshire")
mistake("T08", "files disagree", "The opening balance does not match the closing balance in last year's signed accounts, listed lower on the same sheet.", "rules",
        "The two tables name the same fund with different amounts; the other funds agree.", "Transcription error: EuSpRIG FH1219, POB1801")
mistake("T09", "typing", "The transfer into the fund is ten times too small: 150 instead of 1,500, so transfers do not cancel out.", "rules",
        "Transfers between funds must add up to zero, and the note states the amount.", "Dropped digit: Panko mechanical errors")
mistake("T10", "formula", "The variance is taken the wrong way round for this cost line, so an overspend shows as a saving.", "rules",
        "The formula is actual minus budget while every other cost line is budget minus actual.", "Wrong sign: EuSpRIG POB2106")
mistake("T11", "copy and paste", "The actual was entered in thousands in a report that is in pounds.", "rules",
        "It is a thousand times smaller than the budget and than the ledger for the same line.", "Wrong scale: Panko mechanical errors; EuSpRIG FH1209")
mistake("T12", "formula", "Total spending adds the subtotals as well as the lines, so direct costs and support costs are counted twice.", "rules",
        "The sum range includes cells that are already sums.", "Subtotals counted twice: EuSpRIG FH1235 NAMB")
mistake("T13", "typing", "The age group 5-11 was turned into a date, 5 November.", "rules", "A date in a column of text.", "Automatic date conversion: EuSpRIG POB2308, POB1605 gene names")
mistake("T14", "files disagree", "The target is the old one; the funder's note in the grants register raised it.", "understanding",
        "The new target is only written in a sentence in another file.", "Update not carried over: EuSpRIG POB1705, FH1205")

MODEL["thornwick_bridge_trust"] = dict(
    company="Thornwick Bridge Trust (invented)", about="Community charity, financial year April 2024 to March 2025, GBP",
    same_thing=[dict(means="Mend & Make", spellings=["Mend & Make", "Mend and Make", "M&M"], where="fund, programme, notes"),
                dict(means="Holloway Lark Foundation", spellings=["Holloway Lark Foundation", "Holloway Lark Fdn"], where="grant, grant_instalment"),
                dict(means="General fund", spellings=["General", "Core", "Unrestricted"], where="fund, payment.programme, grant.fund"),
                dict(means="Mrs E Garrowby", spellings=["Mrs E Garrowby", "E. Garrowby"], where="donation.donor")],
    links_between_files=["Budget v actual takes grants from Grants register 'By quarter', donations and Gift Aid from Donations 'Summary', costs from Ledger 'Summary'",
                         "Budget v actual Q4 brings forward the year-so-far columns of Budget v actual Q3",
                         "Restricted funds takes grants by fund, donations by fund and spending by programme from the same files",
                         "Programme targets come from the conditions in the Grants register"])

T_FUNDS = ["General", "Youth Kitchen", "Warm Rooms", "Mend & Make", "Befriending"]
T_COSTS = ["Staff costs", "Venue hire", "Food and materials", "Volunteer expenses", "Travel", "Office and phones", "Insurance", "Fundraising costs"]
T_QUARTERS = [("Q1 Apr-Jun", (2024, 4), (2024, 7)), ("Q2 Jul-Sep", (2024, 7), (2024, 10)), ("Q3 Oct-Dec", (2024, 10), (2025, 1)), ("Q4 Jan-Mar", (2025, 1), (2025, 4))]


def between(col, a, b):
    return '%s,">="&DATE(%d,%d,1),%s,"<"&DATE(%d,%d,1)' % (col, a[0], a[1], col, b[0], b[1])


def thornwick():
    rng, co = random.Random("thornwick-2"), "thornwick_bridge_trust"
    style = look("#7A3E65", font="Verdana", size=9, date="d mmm yy")
    books = []
    fy = [(2024 + (m > 12), (m - 1) % 12 + 1) for m in range(4, 16)]

    # ledger
    b = ledger = Book(co, "Ledger 2024-25.xlsx", style)
    s = b.sheet("Payments")
    s.line("title", ["Thornwick Bridge Trust: payments 2024-25"])
    s.line("note", ["Core = general fund. Refunds go in as minus."])
    s.blank()
    t = s.table(T_LEDGER)
    pay = {"Youth Kitchen": 1450, "Warm Rooms": 1180, "Mend & Make": 760, "Befriending": 690, "Core": 2350}
    n, sums = 1, []
    for y, m in fy:
        days, lines = workdays(y, m), []
        for p, wage in pay.items():
            lines.append((days[-3], "Payroll", "Salary " + dt.date(y, m, 1).strftime("%b"), p, "Staff costs", money(wage * (1.03 if (y, m) >= (2024, 10) else 1))))
        lines += [(days[2], "St Osyth's Hall", "Hall hire", "Youth Kitchen", "Venue hire", 240.0), (days[2], "Old Fire Station CIC", "Room hire", "Warm Rooms", "Venue hire", 310.0),
                  (days[3], "Unit 6 Landlord", "Workshop rent", "Mend & Make", "Venue hire", 285.0), (days[4], "Tellwise", "Phones and broadband", "Core", "Office and phones", 64.8)]
        for _ in range(2):
            lines.append((rng.choice(days), rng.choice(["Bulk Barn", "Greengrocer", "Bulk Barn"]), "Ingredients", "Youth Kitchen", "Food and materials", money(rng.uniform(60, 145))))
        lines.append((rng.choice(days), "Bulk Barn", "Soup, tea, bread", "Warm Rooms", "Food and materials", money(rng.uniform(80, 190))))
        lines.append((rng.choice(days), rng.choice(["Toolshed Direct", "Haberdash Ltd"]), "Workshop materials", "Mend & Make", "Food and materials", money(rng.uniform(40, 160))))
        lines.append((rng.choice(days), "Volunteers, petty cash", "Bus fares and lunches", rng.choice(T_FUNDS[1:]), "Volunteer expenses", money(rng.uniform(25, 95))))
        lines.append((rng.choice(days), "D. Marchetti", "Mileage, home visits", "Befriending", "Travel", money(rng.uniform(35, 88))))
        if m == 4:
            lines.append((days[7], "Wyvern Mutual", "Annual insurance", "Core", "Insurance", 1284.0))
        if m in (6, 11):
            lines.append((days[9], "Print Nook", "Flyers and banners", "Core", "Fundraising costs", money(rng.uniform(180, 320))))
        if (y, m) == (2024, 9):
            lines.append((days[12], "St Osyth's Hall", "Refund, hall closed 2 weeks", "Youth Kitchen", "Venue hire", -120.0))
        if (y, m) == (2025, 2):
            lines.append((days[10], "Hollin Boilers", "Heater for the workshop, urgent", "Mend & Make", "Food and materials", 1140.0))
        lines.sort(key=lambda x: x[0])
        s.line("section", [dt.date(y, m, 1).strftime("%B %Y")])
        first = s.r
        for day, payee, details, programme, line, amount in lines:
            t.add(dict(date=day, ref="P%04d" % n, payee=payee, details=details, programme=programme, line=line, amount=amount))
            n += 1
            if amount < 0:
                odd("TO1", s, t.at("amount"), "A negative payment is a refund; the details say so.")
        sums.append(s.line("total", [dt.date(y, m, 1).strftime("%B") + " total"] + [None] * 5 + ["=SUM(G%d:G%d)" % (first, s.r - 1)], "cash"))
    s.blank()
    s.line("total", ["Year total"] + [None] * 5 + ["=" + "+".join("G%d" % r for r in sums)], "cash")
    c = b.sheet("Summary")
    c.line("title", ["Spending by budget line and quarter"])
    c.blank()
    c.line("header", ["Budget line"] + [q[0] for q in T_QUARTERS] + ["Year"])
    for line in T_COSTS:
        c.line("report", [line] + ["=SUMIFS(Payments!$G:$G,Payments!$F:$F,$A%d,%s)" % (c.r, between("Payments!$A:$A", q[1], q[2])) for q in T_QUARTERS] + ["=SUM(B%d:E%d)" % (c.r, c.r)],
               ["", "cash", "cash", "cash", "cash", "cash"])
    c.line("total", ["Total"] + ["=SUM(%s4:%s11)" % (x, x) for x in "BCDEF"], ["", "cash", "cash", "cash", "cash", "cash"])
    c.blank(2)
    c.line("section", ["Spending by programme, whole year"])
    spent_row = {}
    for p in ["Core"] + T_FUNDS[1:]:
        spent_row[p] = c.line("report", [p, "=SUMIFS(Payments!G:G,Payments!E:E,A%d)" % c.r], ["", "cash"])
    books.append(b)

    # donations
    b = donations = Book(co, "Donations 2024-25.xlsx", style)
    regular = [("Mrs E Garrowby", 25, "Y"), ("T Ashdown-Lee", 40, "Y"), ("Anonymous (standing order)", 50, "N"), ("Rev. P Quillan", 15, "Y"), ("J & M Sorrell", 30, "Y")]
    people = ["K Wetherall", "Dr A Dunmore", "S Pickersgill", "Miss O Tranter", "L Boatwright", "N Farzan", "G Kestle", "H Umber", "C Rowntree-Bligh", "V Sandiford", "I Mossop", "B Everleigh"]
    rows, taken = {}, set()
    for qi, (name, a, z) in enumerate(T_QUARTERS):
        out = []
        for k in range(3):
            y, m = fy[qi * 3 + k]
            for donor, amount, aid in regular:
                out.append(dict(date=dt.date(y, m, 1), donor="E. Garrowby" if donor.startswith("Mrs E") and qi == 3 else donor, type="Regular", fund="General", amount=amount, gift_aid=aid))
            for _ in range(rng.choice([4, 5, 6])):
                day = rng.choice(workdays(y, m)[2:])
                donor = rng.choice([p for p in people if (p, day) not in taken])
                taken.add((donor, day))
                out.append(dict(date=day, donor=donor, type="One-off", fund=rng.choice(["General", "General"] + T_FUNDS[1:]), amount=rng.choice([10, 20, 25, 50, 75, 100, 150, 250]), gift_aid=rng.choice("YYN")))
            day = [d for d in workdays(y, m) if d.weekday() == 4][-1]
            out.append(dict(date=day, donor="Collection: " + rng.choice(["soup night", "quiz", "repair day", "cake stall"]), type="Community event", fund="General", amount=money(rng.uniform(60, 420)), gift_aid="N"))
        out.sort(key=lambda x: (x["date"], x["type"] != "Regular"))
        rows[qi] = out
    rows[0].insert(9, dict(date=rows[0][8]["date"], donor="Web page test", type="One-off", fund="General", amount=1, gift_aid="N", note="£1 test of the new online page"))
    legacy = dict(date=dt.date(2024, 8, 14), donor="Estate of the late W Tarrant", type="Legacy", fund="General", amount=25000, gift_aid="N", note="Solicitor's letter 9 August, one-off")
    rows[1].append(legacy)
    firm = dict(date=dt.date(2024, 9, 11), donor="Pellworth Joinery Ltd", type="One-off", fund="Mend & Make", amount=750, gift_aid="N")
    rows[1].append(firm)
    rows[2].append(dict(date=dt.date(2024, 12, 10), donor="Tamarisk Dental Ltd", type="One-off", fund="Warm Rooms", amount=300, gift_aid="N"))
    for qi in (1, 2):
        rows[qi].sort(key=lambda x: x["date"])
    wrong_year = [x for x in rows[2] if x["type"] == "One-off" and x["date"].month == 11][1]
    double = next(x for x in rows[3][20:] if x["type"] == "One-off" and x["amount"] >= 100)
    late_gift = dict(date=dt.date(2024, 6, 28), donor="Miss O Tranter", type="One-off", fund="Youth Kitchen", amount=250, gift_aid="Y", note="Came in after the sheet was totalled")
    rows[0].append(late_gift)
    places = {}
    for qi, (name, _, _) in enumerate(T_QUARTERS):
        s = b.sheet(name)
        s.line("title", ["Donations " + name + (" 2024" if qi < 3 else " 2025")])
        s.line("note", ["Gift Aid: only for people who pay UK tax and signed the form. Never for companies, collections or legacies. We reclaim 25p for each £1."])
        s.blank()
        order = ["date", "donor", "type", "fund", "amount", "gift_aid", "reclaim", "note"]
        if qi == 2:
            order = ["date", "donor", "type", "fund", "gift_aid", "amount", "reclaim", "note"]
        t = s.table(T_DONATION, order, implied={"quarter": name[:2]})
        wait = 0
        for x in rows[qi]:
            v = dict(x, reclaim='=IF({gift_aid}="Y",{amount}*0.25,0)')
            if x is firm:
                v["gift_aid"] = "Y" if on("T03") else "N"
                here("T03", s, t.cols["gift_aid"] + str(s.r))
            if x is wrong_year:
                v["date"] = x["date"].replace(year=2023) if on("T04") else x["date"]
                here("T04", s, "A%d" % s.r)
            t.add(v)
            if x is legacy:
                odd("TO2", s, t.at("amount"), "A gift a hundred times larger than the others; it is a legacy with a solicitor's letter.")
            if x["donor"] == "Web page test":
                odd("TO3", s, t.at("amount"), "A gift of 1 pound was a real test of the online page.")
            if x is double:
                again, wait = v, 2
            elif wait:
                wait -= 1
                if not wait:
                    here("T07", s, "A%d:H%d" % (s.r, s.r))
                    if on("T07"):
                        t.add(again, extra=True)
        A, G = t.cols["amount"], t.cols["reclaim"]
        cut = 0
        if qi == 0:
            cut = 1 if on("T05") else 0
            here("T05", s, [A + str(s.r), G + str(s.r)])
        cells = [None] * 7
        cells[number(A) - 1], cells[number(G) - 1] = "=SUM(%s)" % t.span("amount", cut), "=SUM(%s)" % t.span("reclaim", cut)
        r = s.line("total", ["Total " + name[:2]] + cells[1:], "cash")
        places[qi] = dict(amount=A, reclaim=G, total=r, sheet="'%s'!" % name, first=t.first, last=t.rows[-1])
    c = b.sheet("Summary")
    c.line("title", ["Donations by type and by fund"])
    c.blank()
    c.line("header", ["Type"] + [q[0] for q in T_QUARTERS] + ["Year"])
    cash5 = ["", "cash", "cash", "cash", "cash", "cash"]
    for kind in ("Regular", "One-off", "Community event", "Legacy"):
        cells = []
        for qi, p in places.items():
            src = p
            if kind == "Community event" and qi == 1:
                src = places[0] if on("T06") else p
                here("T06", c, "C%d" % c.r)
            cells.append("=SUMIFS(%s%s:%s,%sC:C,$A%d)" % (src["sheet"], src["amount"], src["amount"], src["sheet"], c.r))
        c.line("report", [kind] + cells + ["=SUM(B%d:E%d)" % (c.r, c.r)], cash5)
    c.line("total", ["All donations"] + ["=SUM(%s4:%s7)" % (x, x) for x in "BCDEF"], cash5)
    c.line("report", ["Gift Aid to reclaim"] + ["=%s%s%d" % (p["sheet"], p["reclaim"], p["total"]) for p in places.values()] + ["=SUM(B9:E9)"], cash5)
    c.blank()
    c.line("header", ["Fund"] + [q[0] for q in T_QUARTERS] + ["Year, with Gift Aid"])
    given = {}
    for f in T_FUNDS:
        cells = ["=" + "+".join("SUMIFS(%s%s%d:%s%d,%sD%d:D%d,$A%d)" % (p["sheet"], p[x], p["first"], p[x], p["last"], p["sheet"], p["first"], p["last"], c.r) for x in ("amount", "reclaim")) for p in places.values()]
        given[f] = c.line("report", [f] + cells + ["=SUM(B%d:E%d)" % (c.r, c.r)], cash5)
    c.line("total", ["All funds"] + ["=SUM(%s12:%s16)" % (x, x) for x in "BCDEF"], cash5)
    books.append(b)

    # grants
    d = dt.date
    grants = [("G-07", "Holloway Lark Foundation", "Youth Kitchen running costs", "Youth Kitchen", 54000, d(2023, 7, 1), d(2025, 6, 30), "4 payments of 13,500, see award letter"),
              ("G-08", "Holloway Lark Foundation", "Warm Rooms, two winters", "Warm Rooms", 36000, d(2023, 10, 1), d(2025, 9, 30), "Target raised to 1,200 attendances a year, email 3 Sept 2024"),
              ("G-10", "Eskmere Council", "Repair workshops", "Mend & Make", 15600, d(2024, 4, 1), d(2025, 3, 31), "Quarterly. Report each July and January"),
              ("G-11", "Tidewell Community Fund", "Befriending visits", "Befriending", 16000, d(2024, 7, 1), d(2025, 6, 30), "Paid in arrears after each report"),
              ("G-12", "The Orrery Trust", "Core costs, no restriction", "Unrestricted", 24000, d(2024, 4, 1), d(2026, 3, 31), "Yearly, any purpose")]
    done = [("G-03", "Eskmere Council", "Winter hardship", "Warm Rooms", 8000, d(2022, 11, 1), d(2023, 3, 31), "Finished, report accepted"),
            ("G-05", "Pinder Family Trust", "Kitchen equipment", "Youth Kitchen", 4500, d(2023, 2, 1), d(2023, 8, 31), "Finished")]
    inst = [("G-05", d(2023, 2, 15), 4500, d(2023, 2, 17), "Kitchen equipment"), ("G-07", d(2023, 7, 15), 13500, d(2023, 7, 18), "Youth Kitchen 1 of 4"), ("G-08", d(2023, 10, 15), 9000, d(2023, 10, 16), "Warm Rooms 1 of 4"),
            ("G-07", d(2024, 1, 15), 13500, d(2024, 1, 15), "Youth Kitchen 2 of 4"), ("G-10", d(2024, 4, 10), 3900, d(2024, 4, 12), "Repair workshops Q1"), ("G-12", d(2024, 4, 30), 12000, d(2024, 5, 2), "Core grant year 1"),
            ("G-08", d(2024, 6, 15), 9000, d(2024, 6, 18), "Warm Rooms 2 of 4"), ("G-10", d(2024, 7, 10), 3900, d(2024, 7, 11), "Repair workshops Q2"), ("G-07", d(2024, 9, 15), 13500, d(2024, 9, 17), "Youth Kitchen 3 of 4"),
            ("G-10", d(2024, 10, 10), 3900, d(2024, 10, 15), "Repair workshops Q3"), ("G-11", d(2024, 10, 31), 4000, d(2024, 11, 12), "Befriending report 1"), ("G-08", d(2024, 11, 15), 9000, d(2024, 11, 19), "Warm Rooms 3 of 4"),
            ("G-10", d(2025, 1, 10), 3900, d(2025, 1, 13), "Repair workshops Q4"), ("G-11", d(2025, 1, 31), 4000, d(2025, 2, 14), "Befriending report 2"), ("G-07", d(2025, 3, 14), 13500, d(2025, 3, 18), "Youth Kitchen 4 of 4"),
            ("G-11", d(2025, 4, 30), 4000, None, None), ("G-11", d(2025, 7, 31), 4000, None, None), ("G-12", d(2025, 4, 30), 12000, None, None), ("G-08", d(2025, 6, 15), 9000, None, None)]
    b = register = Book(co, "Grants register.xlsx", style)
    s = b.sheet("Grants")
    s.line("title", ["Grants register"])
    s.line("note", ["Restricted unless it says otherwise. Received comes from the Instalments sheet."])
    s.blank()
    t = s.table(T_GRANT)
    for heading, group in (("OPEN", grants), ("FINISHED", done)):
        s.line("section", [heading])
        first = s.r
        for ref, funder, what, fund, award, start, end, note in group:
            if ref == "G-07":
                award = 45000 if on("T01") else award
                here("T01", s, "E%d" % s.r)
            got = "=SUMIFS(Instalments!F:F,Instalments!A:A,{ref})"
            if ref == "G-03":
                got = 8000
                note = "Finished, report accepted. Before we kept the instalments sheet"
            t.add(dict(ref=ref, funder=funder, purpose=what, fund=fund, award=award, start=start, end=end, received=got, to_come="={award}-{received}", note=note))
            if ref == "G-03":
                odd("TO4", s, t.at("received"), "A typed amount among formulas; the note says this grant is older than the instalments sheet.")
        if heading == "OPEN":
            s.line("total", ["Open grants", None, None, None] + ["=SUM(E%d:E%d)" % (first, s.r - 1), None, None] + ["=SUM(%s%d:%s%d)" % (x, first, x, s.r - 1) for x in "HI"], "whole")
            s.blank()
    grant_rows = {ref: r for ref, r in zip([g[0] for g in grants + done], t.rows)}
    s = b.sheet("Instalments")
    s.line("title", ["Grant instalments"])
    s.blank()
    t = s.table(T_INSTALMENT)
    funder = {g[0]: g[1] for g in grants + done}
    for ref, due, amount, on_day, note in inst:
        code = ref
        if note == "Warm Rooms 3 of 4":
            code = "G-07" if on("T02") else ref
            here("T02", s, "A%d" % s.r)
        t.add(dict(ref=code, funder="Holloway Lark Fdn" if funder[ref].startswith("Holl") and due > d(2024, 8, 1) else funder[ref], due=due, amount_due=amount, received_on=on_day,
                   received=amount if on_day else None, fund="=VLOOKUP({ref},Grants!$A$5:$D$%d,4,FALSE)" % max(grant_rows.values()), note=note))
        if ref == "G-08" and not on_day:
            odd("TO5", s, t.at("received"), "Empty because the money is not due yet.")
    s.line("header", ["By quarter 2024-25", "Received £"], row=3, col=11)
    for k, q in enumerate(T_QUARTERS):
        s.line("report", [q[0], "=SUMIFS(F:F,%s)" % between("E:E", q[1], q[2])], ["", "whole"], row=4 + k, col=11)
    s.line("total", ["Year", "=SUM(L4:L7)"], ["", "whole"], row=8, col=11)
    s.line("header", ["By fund 2024-25", "Received £"], row=11, col=11)
    granted = {}
    for k, f in enumerate(["Unrestricted"] + T_FUNDS[1:]):
        granted[T_FUNDS[k]] = s.line("report", [f, "=SUMIFS(F:F,G:G,K%d,%s)" % (12 + k, between("E:E", (2024, 4), (2025, 4)))], ["", "whole"], row=12 + k, col=11)
    books.append(b)

    # restricted funds
    b = Book(co, "Restricted funds 2024-25.xlsx", style)
    s = b.sheet("Funds")
    s.line("title", ["Fund movements 2024-25"])
    s.line("note", ["£. Grants, donations and spending pasted at year end from the register, the donations file and the ledger."])
    s.blank()
    signed = {"General": 18240, "Youth Kitchen": 9310, "Warm Rooms": 4620, "Mend & Make": 1875, "Befriending": 640}
    t = s.table(T_FUND)
    for f in T_FUNDS:
        start, move, note = signed[f], None, None
        r = s.r
        if f == "Warm Rooms":
            start = 6420 if on("T08") else start
            here("T08", s, "B%d" % r)
        if f == "General":
            move = -1500
        if f == "Mend & Make":
            move = 150 if on("T09") else 1500
            here("T09", s, "F%d" % r)
        if f == "Befriending":
            note = "Funder pays after each report, next 4,000 due 30 April"
        t.add(dict(fund=f, opening=start, grants=register.get("Instalments", "L%d" % granted[f]), donations=money(donations.get("Summary", "F%d" % given[f])),
                   spent=money(-ledger.get("Summary", "B%d" % spent_row["Core" if f == "General" else f])), transfers=move, closing="=SUM({opening}:{transfers})", note=note))
        if f == "Befriending":
            odd("TO6", s, t.at("closing"), "The fund is overdrawn because this funder pays in arrears; the note says so.")
    s.line("total", ["Total"] + ["=SUM(%s%d:%s%d)" % (x, t.first, x, t.rows[-1]) for x in "BCDEFG"], [""] + ["whole"] * 6)
    s.line("note", ["Transfer: trustees agreed on 12 November to move £1,500 from General to M&M for the new sewing machines."])
    s.blank(2)
    s.line("section", ["Closing balances in the signed accounts, 31 March 2024"])
    t = s.table(T_SIGNED)
    for f, x in signed.items():
        t.add(dict(fund="Mend and Make" if f.startswith("Mend") else f, closing=x))
    s.line("total", ["Total", "=SUM(%s)" % t.span("closing")], ["", "whole"])
    books.append(b)

    # budget against actual, Q3 and Q4
    income = ["Grants", "Donations", "Gift Aid"]
    budget = {"Grants": (19000, 18000, 17000, 21500), "Donations": (2600, 2600, 3200, 2800), "Gift Aid": (300, 300, 360, 320), "Staff costs": (19290, 19290, 19870, 19870), "Venue hire": (2505,) * 4,
              "Food and materials": (1350, 1350, 1500, 1500), "Volunteer expenses": (180,) * 4, "Travel": (195,) * 4, "Office and phones": (195,) * 4, "Insurance": (1300, 0, 0, 0), "Fundraising costs": (250, 0, 250, 0)}
    direct, support = T_COSTS[:5], T_COSTS[5:]

    def actual(line, qi):
        x = "BCDE"[qi]
        if line == "Grants":
            return register.get("Instalments", "L%d" % (4 + qi))
        if line in income:
            return money(donations.get("Summary", x + ("8" if line == "Donations" else "9")))
        return money(ledger.get("Summary", x + str(4 + T_COSTS.index(line))))

    before = {line: (sum(budget[line][:2]), money(actual(line, 0) + actual(line, 1))) for line in budget}
    for qi in (2, 3):
        name = T_QUARTERS[qi][0]
        b = Book(co, "Budget v actual %s.xlsx" % name[:2], style)
        s = b.sheet("Report")
        f = b.sheet("Brought fwd")
        f.line("note", ["Year so far at the end of Q%d, pasted from %s" % (qi, "the ledger and registers" if qi == 2 else "the Q3 report")])
        f.blank()
        ft = f.table(T_BF, implied={"quarter": name[:2]})
        for line in budget:
            ft.add(dict(line=line, budget=before[line][0], actual=before[line][1]))
        bf = dict(zip(budget, ft.rows))
        s.line("title", ["Budget against actual, %s 2024-25" % name])
        s.line("note", ["£. A minus variance is always bad news: less income or more spending than planned."])
        s.blank()
        s.merge(s.r, 2, 4, "This quarter")
        s.merge(s.r, 5, 7, "Year so far")
        s.kinds.append(dict(kind="header", row=s.r, first=2, last=7, table=None))
        s.r += 1
        t = s.table(T_BUDGET, implied={"quarter": name[:2]})
        where = {}

        def block(heading, lines, cost):
            s.line("section", [heading])
            first = s.r
            for line in lines:
                r, got, note = s.r, actual(line, qi), None
                v1, v2 = ("={budget}-{actual}", "={ytd_budget}-{ytd_actual}") if cost else ("={actual}-{budget}", "={ytd_actual}-{ytd_budget}")
                if line == "Staff costs" and qi == 3:
                    got = round(got / 1000, 1) if on("T11") else got
                    here("T11", s, "C%d" % r)
                if line == "Food and materials" and qi == 3:
                    v1 = "={actual}-{budget}" if on("T10") else v1
                    here("T10", s, "D%d" % r)
                    note = "Heater bought in February, trustees told"
                if line == "Fundraising costs" and qi == 2:
                    note = "Winter appeal flyers"
                if line == "Donations" and qi == 2:
                    note = "Year so far includes the Tarrant legacy, 25,000, not in the budget"
                    odd("TO7", s, "G%d" % r, "Far above budget because of one legacy; the comment says so.")
                t.add(dict(line=line, budget=budget[line][qi], actual=got, variance=v1, ytd_budget="='Brought fwd'!B%d+{budget}" % bf[line], ytd_actual="='Brought fwd'!C%d+{actual}" % bf[line],
                           ytd_variance=v2, note=note))
                where[line] = r
            return first, s.r - 1

        def total(label, formula):
            return s.line("total", [label] + [formula(x) for x in "BCDEFG"], [""] + ["whole"] * 6)

        a, z = block("Income", income, False)
        in_row = total("Total income", lambda x: "=SUM(%s%d:%s%d)" % (x, a, x, z))
        s.blank()
        a1, z1 = block("Direct costs", direct, True)
        sub1 = total("Direct costs", lambda x: "=SUM(%s%d:%s%d)" % (x, a1, x, z1))
        a2, z2 = block("Support costs", support, True)
        sub2 = total("Support costs", lambda x: "=SUM(%s%d:%s%d)" % (x, a2, x, z2))
        whole = lambda x: "=%s%d+%s%d" % (x, sub1, x, sub2)
        if qi == 2:
            if on("T12"):
                whole = lambda x: "=SUM(%s%d:%s%d)" % (x, a1, x, sub2)
            here("T12", s, "B%d:G%d" % (s.r, s.r))
        cost_row = total("Total spending", whole)
        s.blank()
        total("Surplus / (deficit)", lambda x: "=%s%d-%s%d" % (x, in_row, x, cost_row) if x in "BCEF" else "=%s%d+%s%d" % (x, in_row, x, cost_row))
        odd("TO8" if qi == 2 else "TO9", s, "D%d" % (s.r - 1), "The variance column adds the two totals where the columns beside it subtract; a minus variance is always bad news here, so adding is right.")
        before = {line: (b.get("Report", "E%d" % r), money(b.get("Report", "F%d" % r))) for line, r in where.items()}
        books.append(b)

    # sessions
    b = Book(co, "Programme tracker 24-25.xlsx", style)
    s = b.sheet("Sessions")
    s.line("title", ["Sessions held"])
    s.line("note", ["Fill in the same day please! Attended = people through the door, not counting volunteers."])
    s.blank()
    t = s.table(T_SESSION)
    sessions = []
    for i, (y, m) in enumerate(fy):
        days = workdays(y, m)
        for p, venue, ages, low, high, how_many in (("Youth Kitchen", "St Osyth's Hall", ("5-11", "11-16"), 12, 26, 2), ("Warm Rooms", "Old Fire Station", ("All ages",), 24, 58, 3 if i in (0, 6, 7, 8, 9, 10, 11) else 1),
                                                    ("Mend & Make", "Unit 6", ("Adults",), 7, 19, 2), ("Befriending", "Home visits", ("65+",), 8, 14, 1)):
            for day in sorted(rng.sample(days, how_many)):
                v = rng.randint(2, 6)
                sessions.append(dict(date=day, programme=p, venue=venue, ages=rng.choice(ages), attended=rng.randint(low, high), volunteers=v, hours=v * rng.choice([2, 2.5, 3, 3.5]), comment=None))
    sessions.sort(key=lambda x: (x["date"], x["programme"]))
    snow = next(x for x in sessions if x["programme"] == "Warm Rooms" and x["date"] >= d(2025, 1, 6))
    snow.update(attended=0, volunteers=0, hours=0, comment="Closed, snow")
    kids = [x for x in sessions if x["ages"] == "5-11"]
    party = next(x for x in sessions if x["programme"] == "Mend & Make" and x["date"] >= d(2024, 11, 25))
    party.update(attended=64, comment="Open day with the library, counted at the door")
    for x in sessions:
        v = dict(x)
        if x is kids[len(kids) // 2]:
            v["ages"] = d(x["date"].year, 11, 5) if on("T13") else "5-11"
            here("T13", s, "D%d" % s.r)
        t.add(v, style="|ages:date|" if isinstance(v["ages"], d) else "")
        if x is snow:
            odd("TO10", s, t.at("attended"), "Zero people because the session was closed for snow.")
        if x is party:
            odd("TO11", s, t.at("attended"), "Several times the usual number; it was an open day.")
    s = b.sheet("Targets")
    s.line("title", ["Yearly targets"])
    s.blank()
    t = s.table(T_PROGRAMME)
    for p, target, lead in (("Youth Kitchen", 460, "Amara"), ("Warm Rooms", 1200, "Joss"), ("Mend & Make", 300, "Amara"), ("Befriending", 140, "Dario")):
        if p == "Warm Rooms":
            target = 900 if on("T14") else target
            here("T14", s, "B%d" % s.r)
        t.add(dict(programme=p, target=target, actual="=SUMIFS(Sessions!E:E,Sessions!B:B,{programme})", done="={actual}/{target}", hours="=SUMIFS(Sessions!G:G,Sessions!B:B,{programme})", lead=lead))
    s.line("total", ["All programmes", "=SUM(B4:B7)", "=SUM(C4:C7)", "=C8/B8", "=SUM(E4:E7)"], ["", "whole", "whole", "pct", "one"])
    books.append(b)
    return books


# ================================================================ 4. light manufacturer

K_RUN = Table("production_run", "One run of one product on one machine in one shift", ["date", "shift", "machine", "order"], [
    ("week", "Week", "text", ""), ("date", "Date", "date", "date"), ("shift", "Shift", "text", ""), ("machine", "Machine", "text", ""), ("order", "Works order", "text", ""),
    ("product", "Product", "text", ""), ("planned", "Planned", "whole number", "whole"), ("good", "Good", "whole number", "whole"), ("scrap", "Scrap", "whole number", "whole"),
    ("hours", "Run hours", "number", "two"), ("per_hour", "Good / hour", "number", "one"), ("operator", "Operator", "text", ""), ("remark", "Remarks", "text", "")],
    {"machine": "machine.machine", "product": "product.product"},
    note="One table from three monthly files. Date is typed only on the first run of each day and applies to the rows below. In June Scrap and Good changed places and Operator moved forward.")
K_MATERIAL = Table("material", "A raw material or bought-in part", ["material"], [
    ("material", "Material", "text", ""), ("description", "Description", "text", ""), ("unit", "Unit", "text", ""), ("price", "Price per unit €", "money", "cash"),
    ("min_order", "Min. order", "whole number", "whole"), ("supplier", "Supplier", "text", "")])
K_BOM = Table("bom_line", "How much of one material goes into one product", ["product", "material"], [
    ("product", "Product", "text", ""), ("material", "Material", "text", ""), ("description", "Description", "text", ""), ("unit", "Unit", "text", ""), ("qty", "Qty per piece", "number", "three"),
    ("price", "Price €", "money", "cash"), ("cost", "Cost €", "money", "three"), ("remark", "Remark", "text", "")],
    {"product": "product.product", "material": "material.material"}, note="Product is typed only on the first line of each group and applies to the lines below, up to the subtotal.")
K_PRODUCT = Table("product", "A product with its standard cost and price", ["product"], [
    ("product", "Product", "text", ""), ("name", "Name", "text", ""), ("material", "Material €", "money", "cash"), ("labour_min", "Labour min", "number", "two"), ("labour", "Labour €", "money", "cash"),
    ("machine_min", "Machine min", "number", "two"), ("machine", "Machine €", "money", "cash"), ("overhead", "Overhead €", "money", "cash"), ("cost", "Unit cost €", "money", "cash"),
    ("price", "Sell price €", "money", "cash"), ("margin", "Margin €", "money", "cash"), ("margin_pct", "Margin % of sell price", "percent", "pct"), ("remark", "Remark", "text", "")])
K_RATE = Table("cost_rate", "Rates used in every costing", ["rate"], [
    ("rate", "Rate", "text", ""), ("value", "Value", "number", "cash"), ("unit", "Unit", "text", ""), ("remark", "Remark", "text", "")])
K_STOP = Table("downtime_event", "One stop of one machine", ["date", "machine", "start"], [
    ("date", "Date", "date", "date"), ("machine", "Machine", "text", ""), ("start", "From", "time", "time"), ("end", "To", "time", "time"), ("minutes", "Minutes", "whole number", "whole"),
    ("reason", "Reason", "text", ""), ("remark", "Remarks", "text", "")], {"machine": "machine.machine"})
K_MACHINE = Table("machine", "A machine on the shop floor", ["machine"], [
    ("machine", "Machine", "text", ""), ("bought", "Bought", "whole number", ""), ("maker", "Maker", "text", "")])
K_CHECK = Table("quality_check", "One sample check of one batch", ["batch"], [
    ("date", "Date", "date", "date"), ("product", "Product", "text", ""), ("batch", "Batch", "text", ""), ("sample", "Sample", "whole number", ""), ("defects", "Defects", "whole number", ""),
    ("rate", "Defect rate", "percent", "pct"), ("limit", "Limit", "percent", "pct"), ("result", "Result", "text", ""), ("checked_by", "By", "text", "")], {"product": "product.product"})
K_LIMIT = Table("quality_limit", "The highest defect rate allowed for each product", ["product"], [
    ("product", "Product", "text", ""), ("limit", "Max defects", "percent", "pct")], {"product": "product.product"})
K_COMPLAINT = Table("complaint", "One customer complaint", ["date", "customer"], [
    ("date", "Date", "date", "date"), ("customer", "Customer", "text", ""), ("product", "Product", "text", ""), ("returned", "Pieces returned", "whole number", "whole"),
    ("credit", "Credit given €", "money", "cash"), ("cause", "Cause", "text", "")], {"product": "product.product"})
K_KPI = Table("pack_input", "Monthly figures typed or pasted into the pack", ["month", "figure"], [
    ("figure", "Figure", "text", ""), ("month_value", "This month", "number", "whole"), ("last", "Last month", "number", "whole"), ("ytd_last", "Year so far, end of last month", "number", "whole"), ("source", "Source", "text", "")],
    note="Copies of figures from the other files. The business year starts on 1 April.")
K_OUTPUT = Table("pack_product_output", "Good pieces, cost and price of each product in the month", ["month", "product"], [
    ("product", "Product", "text", ""), ("good", "Good pieces", "whole number", "whole"), ("cost", "Unit cost €", "money", "cash"), ("price", "Sell price €", "money", "cash")], {"product": "product.product"})

mistake("K01", "typing", "The quantity is in pieces (4) but this material is priced per 100 pieces, so it should be 0.04.", "understanding",
        "The unit column says '100 pcs'; other products use 0.04 to 0.08 of such parts.", "Wrong unit: EuSpRIG POB1906, FH1221")
mistake("K02", "formula", "The subtotal leaves out the first material of the product.", "rules", "The sum range starts one row below the first line of the group.", "Range too short: EuSpRIG POB1302, FH1226")
mistake("K03", "formula", "The price lookup returns the minimum order quantity instead of the price.", "rules", "The column number in the lookup is 5 where every other line has 4.",
        "Lookup errors: EuSpRIG POB2309 ANRO; reference error in Powell, Baker and Lawson 2009")
mistake("K04", "formula", "The labour cost has the old hourly rate typed into the formula instead of pointing at the rate in the table above.", "rules",
        "One formula contains a typed 28.5 where the others point at the rate cell.", "Numbers placed in formulas: Powell, Baker and Lawson 2009; EuSpRIG POB1905")
mistake("K05", "files disagree", "The material cost is an old one and does not match the bill of materials.", "rules", "The pasted figure differs from the subtotal for the same product in the other file.",
        "Old pasted value: EuSpRIG POB2104, FH1205")
mistake("K06", "formula", "The column says margin as a share of the sell price, but every row divides by the unit cost, which makes margins look higher.", "understanding",
        "All rows agree with each other; only the heading shows the formula is wrong.", "Logic error: EuSpRIG POB1301 JPMorgan (wrong divisor)")
mistake("K07", "typing", "An extra zero: ten times the good pieces that were made.", "rules", "Good pieces are far above the planned quantity and the pieces per hour of other runs.", "Extra digit: EuSpRIG FH1204, FH1209")
mistake("K08", "typing", "Run time was typed in minutes in a column of hours.", "rules", "A shift is eight hours; the figure is 60 times too large.", "Wrong unit: EuSpRIG POB1906; Panko mechanical errors")
mistake("K09", "copy and paste", "Week 24 is listed twice and week 25 is missing, so one week is counted twice and another not at all.", "rules",
        "The label repeats, and the weeks no longer add up to the log.", "Same period twice: EuSpRIG FH1229 Federal Reserve")
mistake("K10", "formula", "The stop ran past midnight, so end minus start is negative.", "rules", "A negative number of minutes.", "Logic error with times: Powell, Baker and Lawson 2009")
mistake("K11", "typing", "The machine name is typed differently, so this stop is missing from the summary by machine.", "rules", "The name is not in the machine list and is nearly the same as one that is.", "Spelling mismatch: EuSpRIG POB1903 NYCLU")
mistake("K12", "typing", "The limit is typed as 1.5 instead of 1.5 percent, so every batch of this product passes.", "rules", "It shows as 150% beside limits of 1 to 3%.", "Wrong scale: Panko mechanical errors; EuSpRIG FH1228 Norges Bank")
mistake("K13", "copy and paste", "May's own month was pasted where the year so far at the end of May belongs, so April is missing from the June year so far.", "rules",
        "The column repeats the 'last month' column beside it and does not match the year so far in May's pack.", "Months mixed up with running totals: EuSpRIG POB1904 Stroudsburg")
mistake("K14", "files disagree", "Downtime was pasted in minutes; the line is in hours.", "understanding", "The number exists in the downtime file; the label shows it is the wrong unit.", "Wrong unit between files: EuSpRIG POB1906, NS01")

MODEL["kestrava_metal_products"] = dict(
    company="Kestrava Metal Products (invented)", about="Small maker of metal brackets and racks, April to June 2025, EUR",
    same_thing=[dict(means="Laser A", spellings=["Laser A", "laser A"], where="downtime_event.machine"),
                dict(means="E / L / N", spellings=["E", "Early", "L", "Late", "N", "Night"], where="production_run.shift"),
                dict(means="M. Oduya", spellings=["M. Oduya", "Oduya"], where="production_run.operator, quality_check.checked_by")],
    links_between_files=["Costings material cost is pasted from the subtotals in BOM.xlsx", "Monthly pack takes pieces from the production log 'Weekly' sheet, downtime from Machine downtime 'By machine', checks from Quality 'By month'",
                         "Monthly pack takes unit cost and sell price from Costings", "Each pack takes last month and year so far from the pack before it"])

K_MACHINES = [("Press 1", 2009, "Holtgrave"), ("Press 2", 2017, "Holtgrave"), ("Laser A", 2021, "Lumatek"), ("Bender 3", 2014, "Fabbro"), ("Weld cell", 2019, "Arcadis Nord")]
K_ITEMS = [  # code, name, machine, labour min, machine min, sell price, limit, materials
    ("KB-10", "Shelf bracket 100", "Press 1", 1.2, 0.9, 3.95, 0.02, [("ST-15", 0.32), ("PC-RAL", 0.02), ("SC-M5", 0.04)]),
    ("KB-20", "Shelf bracket 200", "Press 1", 1.4, 1.1, 5.6, 0.02, [("ST-15", 0.61), ("PC-RAL", 0.035), ("SC-M5", 0.04)]),
    ("KB-35", "Heavy bracket", "Press 2", 2.1, 1.6, 9.8, 0.015, [("ST-30", 1.42), ("PC-RAL", 0.05), ("SC-M8", 0.06)]),
    ("KC-01", "Cable tray 1 m", "Bender 3", 2.6, 2.2, 13.9, 0.025, [("SG-10", 2.1), ("SC-M5", 0.08)]), ("KC-02", "Cable tray 2 m", "Bender 3", 3.4, 2.9, 23.5, 0.025, [("SG-10", 4.15), ("SC-M5", 0.08)]),
    ("KP-50", "Cover plate", "Laser A", 0.8, 0.7, 4.35, 0.01, [("AL-20", 0.38), ("FO-01", 0.05)]), ("KP-60", "Front panel", "Laser A", 1.9, 1.5, 11.2, 0.015, [("AL-20", 0.92), ("FO-01", 0.12), ("SC-M5", 0.04)]),
    ("KR-80", "Wall rack", "Weld cell", 9.5, 7.0, 38.5, 0.03, [("ST-30", 3.85), ("TU-25", 1.6), ("PC-RAL", 0.14), ("SC-M8", 0.08)]),
    ("KR-85", "Wheel for rack, set", "Weld cell", 4.0, 0.0, 12.9, 0.03, [("WH-40", 4), ("SC-M8", 0.08)]), ("KX-01", "Sample stand (prototype)", "Weld cell", 22.0, 15.0, 30.0, 0.03, [("TU-25", 2.4), ("PC-RAL", 0.2)])]
K_MATERIALS = [("ST-15", "Steel strip 1.5 mm", "kg", 1.42, 500, "Varnholt Steel"), ("ST-30", "Steel strip 3 mm", "kg", 1.36, 500, "Varnholt Steel"), ("SG-10", "Galvanised sheet 1 mm", "kg", 1.78, 250, "Varnholt Steel"),
               ("AL-20", "Aluminium sheet 2 mm", "kg", 4.65, 100, "Alunor"), ("TU-25", "Square tube 25 mm", "m", 2.95, 60, "Varnholt Steel"), ("PC-RAL", "Powder coat grey", "kg", 7.8, 20, "Coloris"),
               ("SC-M5", "Screw M5 zinc", "100 pcs", 3.2, 10, "Schraubex"), ("SC-M8", "Bolt M8 zinc", "100 pcs", 8.6, 10, "Schraubex"), ("FO-01", "Protective film", "m2", 0.95, 50, "Coloris"),
               ("WH-40", "Castor 40 mm", "pc", 1.15, 48, "Rollex Nord"), ("ST-08", "Steel strip 0.8 mm", "kg", 1.51, 500, "Varnholt Steel")]


def kestrava():
    rng, co = random.Random("kestrava"), "kestrava_metal_products"
    style = look("#C55A11", size=10, date="yyyy-mm-dd", filled=False, header={"bold": True, "bottom": 1, "bg_color": "#FBE4D5", "text_wrap": True, "align": "center"})
    books, months = [], {4: "April", 5: "May", 6: "June"}
    closed = (dt.date(2025, 4, 18), dt.date(2025, 4, 21), dt.date(2025, 5, 1), dt.date(2025, 6, 9))
    item = {i[0]: i for i in K_ITEMS}

    # bill of materials
    b = bom = Book(co, "BOM.xlsx", style)
    s = b.sheet("BOM")
    s.line("title", ["Bill of materials, per finished piece"])
    s.line("note", ["Quantities are in the unit shown. Prices come from the Materials sheet."])
    s.blank()
    t = s.table(K_BOM, fill_down=["product"])
    subtotal = {}
    for code, name, _, _, _, _, _, parts in K_ITEMS + [("KB-05", "Old bracket", "", 0, 0, 0, 0, [("ST-08", 0.21), ("SC-M5", 0.04)])]:
        first = s.r
        for i, (mat, qty) in enumerate(parts):
            col, r = 4, s.r
            if (code, mat) == ("KP-60", "SC-M5"):
                qty = 4 if on("K01") else qty
                here("K01", s, "E%d" % r)
            if (code, mat) == ("KB-35", "PC-RAL"):
                col = 5 if on("K03") else 4
                here("K03", s, "F%d" % r)
            t.add(dict(product=code if i == 0 else None, material=mat, description="=VLOOKUP({material},Materials!$A$4:$F$14,2,FALSE)", unit="=VLOOKUP({material},Materials!$A$4:$F$14,3,FALSE)", qty=qty,
                       price="=VLOOKUP({material},Materials!$A$4:$F$14,%d,FALSE)" % col, cost="={qty}*{price}", remark="No longer made, kept for spare parts" if code == "KB-05" and i == 0 else None))
            if mat == "WH-40":
                odd("KO1", s, t.at("qty"), "A quantity of 4 is right here: these castors are priced per piece, not per 100.")
            if code == "KB-05" and i == 0:
                odd("KO2", s, t.at("product"), "A product that is in no other file; the remark says it is no longer made.")
        if code == "KC-02":
            first += 1 if on("K02") else 0
            here("K02", s, "G%d" % s.r)
        subtotal[code] = s.line("total", ["Material " + code, None, None, None, None, None, "=SUM(G%d:G%d)" % (first, s.r - 1)], "cash")
        s.blank()
    s = b.sheet("Materials")
    s.line("title", ["Materials and bought-in parts"])
    s.line("note", ["Prices from 1 April 2025"])
    t = s.table(K_MATERIAL)
    for row in K_MATERIALS:
        t.add(dict(zip(K_MATERIAL.columns, row)))
    books.append(b)

    # costings
    b = costings = Book(co, "Costings.xlsx", style)
    s = b.sheet("Costings")
    s.line("title", ["Standard costings 2025"])
    s.blank()
    t = s.table(K_RATE)
    for row in (("Labour", 32.0, "€ per hour", "From 1 January 2025, was 28.50"), ("Machine", 45.0, "€ per hour", None), ("Overhead", 0.15, "of labour + machine", None)):
        t.add(dict(zip(K_RATE.columns, row)), style="|value:pct|" if row[0] == "Overhead" else "")
    s.blank()
    s.line("note", ["Material: paste the subtotals from the BOM file. Labour and machine minutes are per piece."])
    t = s.table(K_PRODUCT)
    for code, name, _, lab, mach, price, _, _ in K_ITEMS:
        r, material = s.r, round(bom.get("BOM", "G%d" % subtotal[code]), 4)
        rate, over, remark = "$B$4", "$B$6", None
        if code == "KR-80":
            rate = "28.5" if on("K04") else rate
            here("K04", s, "E%d" % r)
        if code == "KC-01":
            material = 3.51 if on("K05") else material
            here("K05", s, "C%d" % r)
        if code == "KR-85":
            over, remark = "0.05", "Bought-in wheels, packing only: 5% overhead agreed"
        if code == "KX-01":
            remark = "Prototype for one customer, sold below cost on purpose"
        t.add(dict(product=code, name=name, material=material, labour_min=lab, labour="={labour_min}/60*%s" % rate, machine_min=mach, machine="={machine_min}/60*$B$5", overhead="=({labour}+{machine})*%s" % over,
                   cost="={material}+{labour}+{machine}+{overhead}", price=price, margin="={price}-{cost}", margin_pct="={margin}/{cost}" if on("K06") else "={margin}/{price}", remark=remark))
        if code == "KR-85":
            odd("KO3", s, t.at("overhead"), "A typed 5% in the formula where the others point at 15%; the remark says it was agreed.")
        if code == "KX-01":
            odd("KO4", s, t.at("margin"), "Sold at a loss on purpose; it is a prototype.")
    here("K06", s, "L%d:L%d" % (t.first, t.rows[-1]))
    unit_cost = {code: (b.get("Costings", "I%d" % r), b.get("Costings", "J%d" % r)) for code, r in zip(item, t.rows)}
    books.append(b)

    # production log
    crew = {"E": ["M. Oduya", "S. Brandl"], "L": ["K. Wieczor", "T. Amsel"], "N": ["J. Pohl"]}
    output, runs, order_no = {}, {}, 25110
    regular = [i for i in K_ITEMS if i[0] != "KX-01"]
    for m in months:
        runs[m] = []
        for day in workdays(2025, m, closed) + ([dt.date(2025, 4, 26)] if m == 4 else []):
            used = set()
            for k in range(rng.choice([3, 3, 4])):
                shift = "E" if k < 2 else "L" if k == 2 else "N"
                it = rng.choice([i for i in regular if (i[2], shift) not in used and not (m == 5 and day.isocalendar()[1] == 21 and i[2] == "Press 2")])
                used.add((it[2], shift))
                planned = rng.choice([200, 250, 300, 400, 500] if it[2] != "Weld cell" else [40, 50, 60, 80])
                scrap = rng.choice([0, 0, 1, 2, 3, 4, 6, 8]) if planned > 100 else rng.choice([0, 0, 1, 2])
                good = planned - scrap - rng.choice([0, 0, 0, 5, 12])
                hours = round(planned / {"Press 1": 62, "Press 2": 55, "Bender 3": 48, "Laser A": 70, "Weld cell": 9}[it[2]] * rng.uniform(0.9, 1.15) * 4) / 4
                runs[m].append(dict(date=day, shift=shift, machine=it[2], order="W%d" % order_no, product=it[0], planned=planned, good=good, scrap=scrap, hours=min(max(hours, 1.0), 8.0),
                                    operator=rng.choice(crew[shift]), remark="Saturday shift, rush order" if day.weekday() == 5 else None))
                order_no += 1
        runs[m].sort(key=lambda x: (x["date"], x["shift"]))
    extra0 = next(x for x in runs[4][20:] if x["planned"] == 400 and x["scrap"] > 0)
    minutes = next(x for x in runs[5][25:] if x["hours"] in (7.5, 7.0, 6.5, 7.25, 6.75, 7.75, 6.25, 6.0))
    ruined = next(x for x in runs[5][10:] if x["planned"] == 200 and x is not minutes)
    ruined.update(good=0, scrap=200, remark="Whole batch scrapped, wrong tool fitted. See quality file")
    trial = dict(runs[6][30], planned=0, good=12, scrap=3, order="TEST-3", product="KX-01", machine="Weld cell", shift="N", operator="J. Pohl", hours=5.5, remark="Prototype, no plan")
    runs[6].insert(31, trial)
    runs[6].sort(key=lambda x: (x["date"], x["shift"]))
    for m, name in months.items():
        b = Book(co, "Production log 2025-%02d.xlsx" % m, style)
        s = b.sheet("Log")
        s.line("title", ["Production log " + name + " 2025"])
        s.line("note", ["E = early, L = late, N = night. One line per run. Pieces, not boxes."])
        s.blank()
        order = list(K_RUN.columns)
        if m == 6:
            order = ["week", "date", "shift", "operator", "machine", "order", "product", "planned", "scrap", "good", "hours", "per_hour", "remark"]
        p = order.index("planned") + 1
        s.merge(s.r, p, p + 2, "Pieces")
        s.kinds.append(dict(kind="header", row=s.r, first=p, last=p + 2, table=None))
        s.r += 1
        t = s.table(K_RUN, order, fill_down=["date"], headings={"hours": "Hours run"} if m == 6 else {})
        day = None
        for x in runs[m]:
            if day and x["date"].isocalendar()[1] != day.isocalendar()[1]:
                s.blank()
            r, good, hours = s.r, x["good"], x["hours"]
            if x is extra0:
                good = good * 10 if on("K07") else good
                here("K07", s, t.cols["good"] + str(r))
            if x is minutes:
                hours = hours * 60 if on("K08") else hours
                here("K08", s, t.cols["hours"] + str(r))
            t.add(dict(x, week="W%d" % x["date"].isocalendar()[1], date=None if x["date"] == day else x["date"], good=good, hours=hours, per_hour="=IF({hours}>0,{good}/{hours},0)"))
            day = x["date"]
            if x is ruined:
                odd("KO5", s, t.at("scrap"), "Every piece scrapped; the remark explains that the wrong tool was fitted.")
            if x is trial:
                odd("KO6", s, t.at("planned"), "Planned is zero because this was a prototype run without a plan.")
            if x["remark"] and x["remark"].startswith("Saturday"):
                odd("KO7", s, t.at("remark"), "A Saturday shift; the remark says it was a rush order.")
        L = {k: "Log!%s:%s" % (v, v) for k, v in t.cols.items()}
        c = b.sheet("Weekly")
        c.line("title", ["%s 2025 by week" % name])
        c.blank()
        c.line("header", ["Week", "Good", "Scrap", "Hours", "Scrap %"])
        weeks = sorted({"W%d" % x["date"].isocalendar()[1] for x in runs[m]})
        first = c.r
        for w in weeks:
            if m == 6 and w == "W25":
                here("K09", c, "A%d" % c.r)
                w = "W24" if on("K09") else w
            c.line("report", [w] + ["=SUMIFS(%s,%s,$A%d)" % (L[k], L["week"], c.r) for k in ("good", "scrap", "hours")] + ["=C%d/(B%d+C%d)" % (c.r, c.r, c.r)], ["", "whole", "whole", "two", "pct"])
        r = c.line("total", [name] + ["=SUM(%s%d:%s%d)" % (x, first, x, c.r - 1) for x in "BCD"] + ["=C%d/(B%d+C%d)" % (c.r, c.r, c.r)], ["", "whole", "whole", "two", "pct"])
        c.line("header", ["Product", "Good", "Scrap"], row=3, col=8)
        for k, code in enumerate(item):
            c.line("report", [code, "=SUMIFS(%s,%s,$H%d)" % (L["good"], L["product"], 4 + k), "=SUMIFS(%s,%s,$H%d)" % (L["scrap"], L["product"], 4 + k)], ["", "whole", "whole"], row=4 + k, col=8)
        output[m] = dict(good=b.get("Weekly", "B%d" % r), scrap=b.get("Weekly", "C%d" % r), hours=b.get("Weekly", "D%d" % r), product={code: b.get("Weekly", "I%d" % (4 + k)) for k, code in enumerate(item)})
        books.append(b)

    # downtime
    b = downtime = Book(co, "Machine downtime.xlsx", style)
    s = b.sheet("Stops")
    s.line("title", ["Machine stops 2025"])
    s.line("note", ["Write every stop longer than 5 minutes. Reason: Tool change / Breakdown / No material / Cleaning / Planned service"])
    s.blank()
    t = s.table(K_STOP)
    stops, seen = [], set()
    for m in months:
        for _ in range(19):
            day, machine = rng.choice(workdays(2025, m, closed)), rng.choice(K_MACHINES)[0]
            if (day, machine) in seen or machine == "Press 2" and day.isocalendar()[1] == 21:
                continue
            seen.add((day, machine))
            begin = rng.randrange(6 * 60, 21 * 60, 5)
            stops.append([day, machine, begin, begin + rng.choice([10, 15, 20, 25, 30, 40, 45, 60, 90, 120]), rng.choice(["Tool change", "Tool change", "Breakdown", "No material", "Cleaning"]), None])
    night1 = [dt.date(2025, 5, 14), "Laser A", 23 * 60 + 25, 24 * 60 + 40, "Breakdown", "Lens, night shift"]
    night2 = [dt.date(2025, 4, 24), "Press 1", 23 * 60 + 40, 24 * 60 + 20, "Tool change", "Finished after midnight"]
    service = [dt.date(2025, 5, 19), "Press 2", 6 * 60, 22 * 60, "Planned service", "Off all week for yearly service, no runs"]
    stops = sorted([x for x in stops if (x[0], x[1]) not in {(n[0], n[1]) for n in (night1, night2, service)}] + [night1, night2, service], key=lambda x: (x[0], x[2]))
    other_name = next(x for x in stops if x[0].month == 6 and x[1] == "Press 2" and x[3] - x[2] >= 30)
    clock = lambda n: dt.time(n // 60 % 24, n % 60)
    for x in stops:
        day, machine, a, z, reason, remark = x
        f = "=({end}-{start})*1440"
        if x is night1:
            f = f if on("K10") else "=({end}-{start}+1)*1440"
            here("K10", s, "E%d" % s.r)
        if x is night2:
            f = "=({end}-{start}+1)*1440"
            odd("KO8", s, "E%d" % s.r, "The formula differs from its neighbours because this stop ran past midnight; adding one day is right.")
        if x is other_name:
            machine = "Press2" if on("K11") else machine
            here("K11", s, "B%d" % s.r)
        if x[1] == "Laser A" and day.month == 4 and "laser A" not in [s.raw(r, 2) for r in t.rows]:
            machine = "laser A"
        t.add(dict(date=day, machine=machine, start=clock(a), end=clock(z), minutes=f, reason=reason, remark=remark))
        if x is service:
            odd("KO9", s, t.at("minutes"), "A sixteen-hour stop is the yearly service; the press has no runs that week.")
    c = b.sheet("By machine")
    c.line("title", ["Downtime by machine, minutes"])
    c.blank()
    c.line("header", ["Machine", "April", "May", "June", "Total"])
    for machine, _, _ in K_MACHINES:
        c.line("report", [machine] + ["=SUMIFS(Stops!$E:$E,Stops!$B:$B,$A%d,%s)" % (c.r, between("Stops!$A:$A", (2025, m), (2025, m + 1))) for m in months] + ["=SUM(B%d:D%d)" % (c.r, c.r)], ["", "whole", "whole", "whole", "whole"])
    c.line("total", ["All, minutes"] + ["=SUM(%s4:%s8)" % (x, x) for x in "BCDE"], ["", "whole", "whole", "whole", "whole"])
    c.line("total", ["All, hours"] + ["=%s9/60" % x for x in "BCDE"], ["", "two", "two", "two", "two"])
    s = b.sheet("Machines")
    t = s.table(K_MACHINE)
    for row in K_MACHINES:
        t.add(dict(zip(K_MACHINE.columns, row)))
    books.append(b)

    # quality
    b = quality = Book(co, "Quality.xlsx", style)
    s = b.sheet("Checks")
    s.line("title", ["Sample checks"])
    s.line("note", ["Pass if the defect rate is at or below the limit for the product (table on the right)."])
    s.blank()
    t = s.table(K_CHECK)
    n = 1
    for m in months:
        for x in sorted(rng.sample([x for x in runs[m] if x not in (ruined, trial) and x["date"].weekday() < 5], 15) + ([ruined] if m == 5 else []), key=lambda x: x["date"]):
            sample = 50 if x["planned"] < 100 else rng.choice([80, 100, 125])
            bad = rng.choices([0, 1, 2, 3, 5], [50, 25, 12, 8, 5])[0]
            if x is ruined:
                bad = sample
            t.add(dict(date=x["date"], product=x["product"], batch="B%03d" % n, sample=sample, defects=bad, rate="={defects}/{sample}", limit="=VLOOKUP({product},$L$5:$M$14,2,FALSE)",
                       result='=IF({rate}<={limit},"Pass","Fail")', checked_by=rng.choice(["Oduya", "H. Lenk"])))
            n += 1
    t2 = s.table(K_LIMIT, col=12, row=4)
    loose = "KB-35"
    for it in K_ITEMS:
        limit = it[6]
        if it[0] == loose:
            limit = 1.5 if on("K12") else limit
            here("K12", s, "M%d" % t2.next)
        t2.add(dict(product=it[0], limit=limit))
    c = b.sheet("By month")
    c.line("header", ["Month", "Checks", "Failed", "Fail %"])
    for m, name in months.items():
        d = between("Checks!A:A", (2025, m), (2025, m + 1))
        c.line("report", [name, "=COUNTIFS(%s)" % d, '=COUNTIFS(%s,Checks!H:H,"Fail")' % d, "=C%d/B%d" % (c.r, c.r)], ["", "whole", "whole", "pct"])
    c.line("total", ["Quarter", "=SUM(B2:B4)", "=SUM(C2:C4)", "=C5/B5"], ["", "whole", "whole", "pct"])
    s = b.sheet("Complaints")
    t = s.table(K_COMPLAINT)
    for row in ((dt.date(2025, 4, 9), "Norrland Fittings", "KB-20", 40, 224.0, "Holes 2 mm off"), (dt.date(2025, 5, 6), "Bauhof Lindner", "KC-01", 6, 83.4, "Sharp edge"),
                (dt.date(2025, 5, 27), "Norrland Fittings", "KP-60", 15, 168.0, "Scratched, film missing"), (dt.date(2025, 6, 17), "Studio Ferrante", "KR-80", 2, 0, "Customer's mistake, no credit")):
        t.add(dict(zip(K_COMPLAINT.columns, row)))
    odd("KO10", s, t.at("credit"), "No credit was given because it was the customer's mistake.")
    s.line("total", ["Total", None, None, "=SUM(%s)" % t.span("returned"), "=SUM(%s)" % t.span("credit")], ["", "", "", "whole", "cash"])
    books.append(b)

    # monthly packs
    before = None
    for m, name in months.items():
        b = Book(co, "Monthly pack 2025-%02d.xlsx" % m, style)
        s, x = b.sheet("Pack"), "BCD"[m - 4]
        f = b.sheet("Data")
        f.line("title", ["Data for the pack, %s 2025" % name])
        f.line("note", ["Paste values only. Year so far starts on 1 April."])
        f.blank()
        t = f.table(K_KPI, implied={"month": "2025-%02d" % m})
        stopped = downtime.get("By machine", x + "10")
        if m == 5:
            stopped = downtime.get("By machine", x + "9") if on("K14") else stopped
        now = [("Good pieces", output[m]["good"], "Production log, Weekly"), ("Scrap pieces", output[m]["scrap"], "Production log, Weekly"), ("Run hours", output[m]["hours"], "Production log, Weekly"),
               ("Downtime hours", round(stopped, 2), "Machine downtime, By machine"), ("Quality checks", quality.get("By month", "B%d" % (m - 2)), "Quality, By month"), ("Checks failed", quality.get("By month", "C%d" % (m - 2)), "Quality, By month")]
        for k, (figure, value, src) in enumerate(now):
            last, ytd = before[k] if before else (0, 0)
            if m == 6 and on("K13"):
                ytd = last
            if m == 5 and k == 3:
                here("K14", f, "B%d" % f.r)
            two = "|month_value:two|last:two|ytd_last:two|" if "hours" in figure else ""
            t.add(dict(figure=figure, month_value=value, last=last, ytd_last=ytd, source=src), style=two)
        if m == 4:
            odd("KO11", f, "C5:D10", "Zeros because April is the first month of the business year.")
        if m == 6:
            here("K13", f, "D5:D10")
        f.blank()
        t = f.table(K_OUTPUT, implied={"month": "2025-%02d" % m})
        for code, pieces in output[m]["product"].items():
            t.add(dict(product=code, good=pieces, cost=money(xlround(unit_cost[code][0], 2)), price=unit_cost[code][1]))
        f.line("total", ["Total", "=SUM(%s)" % t.span("good")], ["", "whole"])
        s.line("title", ["Kestrava Metal Products"])
        s.line("title", ["Monthly pack " + name + " 2025"])
        s.blank()
        s.line("header", [None, "This month", "Last month", "Change", "Year so far"])
        rows = {}
        for k, (figure, _, _) in enumerate(now):
            r, d = s.r, 5 + k
            w = "two" if "hours" in figure else "whole"
            rows[figure] = s.line("report", [figure, "=Data!B%d" % d, "=Data!C%d" % d, "=B%d-C%d" % (r, r), "=Data!D%d+B%d" % (d, r)], ["", w, w, w, w])
        g, c, h, d = (rows[k] for k in ("Good pieces", "Scrap pieces", "Run hours", "Downtime hours"))
        s.blank()
        for label, top, bottom in (("Scrap %", c, g), ("Availability %", h, d)):
            s.line("report", [label] + ["=IF(%s%d+%s%d=0,0,%s%d/(%s%d+%s%d))" % (q, top, q, bottom, q, top, q, top, q, bottom) for q in "BC"] + ["=B%d-C%d" % (s.r, s.r), "=E%d/(E%d+E%d)" % (top, top, bottom)], ["", "pct", "pct", "pct", "pct"])
        s.blank()
        s.line("report", ["Output at sell price €", "=SUMPRODUCT(Data!B%d:B%d,Data!D%d:D%d)" % (t.first, t.rows[-1], t.first, t.rows[-1])], ["", "whole"])
        s.line("report", ["Output at standard cost €", "=SUMPRODUCT(Data!B%d:B%d,Data!C%d:C%d)" % (t.first, t.rows[-1], t.first, t.rows[-1])], ["", "whole"])
        s.line("total", ["Standard margin €", "=B%d-B%d" % (s.r - 2, s.r - 1)], ["", "whole"])
        before = [(b.get("Pack", "B%d" % r), b.get("Pack", "E%d" % r)) for r in rows.values()]
        books.append(b)
    return books


# ================================================================ building and answering

COMPANIES = {"Q": quellmere, "V": vellbrook, "T": thornwick, "K": kestrava}


def build(company, keys=()):
    ON.clear()
    ON.update(keys)
    PLACES.clear()
    ODD_PLACES.clear()
    books = COMPANIES[company]()
    return {b.file: b for b in books}, dict(PLACES), dict(ODD_PLACES)


def cells_in(ref):
    a, _, z = ref.partition(":")
    (c1, r1), (c2, r2) = (re.match(r"([A-Z]+)(\d+)", x).groups() for x in (a, z or a))
    return [(r, c) for r in range(int(r1), int(r2) + 1) for c in range(number(c1), number(c2) + 1)]


def by_logical(books):
    """Every cell under a name that does not move when a mistake adds a row."""
    out = {}
    for b in books.values():
        for s in b.sheets.values():
            for (r, c) in s.cells:
                if s.logical(r) is not None:
                    out[b.file, s.name, s.logical(r), c] = (b, s, r, c)
    return out


def shown(b, s, r, c):
    """A cell's value the way a person reads it."""
    raw, v = s.raw(r, c), b.value(s, r, c)
    if isinstance(raw, (dt.date, dt.time)):
        return raw.isoformat()
    if isinstance(raw, str) and raw.startswith("=") and "date" in s.cells[r, c][1].split():
        return (dt.date(1899, 12, 30) + dt.timedelta(int(v))).isoformat()
    return float("%.10g" % v) if isinstance(v, float) else v


def same(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 1e-6
    return a == b


def ranges(refs):
    """Shortens A2, A3, A4 to A2:A4, column by column."""
    out, run = [], []
    for c, r in sorted(set(refs)) + [(0, 0)]:
        if run and (c, r) != (run[0][0], run[-1][1] + 1):
            a = letter(run[0][0])
            out.append("%s%d" % (a, run[0][1]) if len(run) == 1 else "%s%d:%s%d" % (a, run[0][1], a, run[-1][1]))
            run = []
        run.append((c, r))
    return out


def row_list(rows):
    out, run = [], []
    for r in sorted(set(rows)) + [0]:
        if run and r != run[-1] + 1:
            out.append(str(run[0]) if len(run) == 1 else "%d-%d" % (run[0], run[-1]))
            run = []
        run.append(r)
    return ", ".join(out)


def model(books, clean):
    tables, sheets = {}, []
    for b in books.values():
        for block in b.blocks:
            t, s = block.table, block.sheet
            entry = tables.setdefault(t.name, dict(name=t.name, meaning=t.meaning, identifies_a_row=t.key, columns=None, points_to=t.refs, rows_in_files=0, rows_once_corrected=0, note=t.note, where=[], _t=t, _calc=set(), _head={}))
            calc = {f for f in block.order for r in block.rows if str(s.raw(r, number(block.cols[f]))).startswith("=")}
            entry["_calc"] |= calc
            for f in block.order:
                entry["_head"].setdefault(f, []).append(block.headings[f])
            entry["rows_in_files"] += 0 if block.copy else len(block.rows)
            place = dict(file=b.file, sheet=s.name, header_row=block.header_row, columns=block.cols, data_rows=row_list(block.rows), rows=len(block.rows))
            if block.copy:
                place["second_copy_of_the_same_rows"] = True
            if block.implied:
                place["only_in_file_or_sheet_name"] = block.implied
            if block.fill_down:
                place["blank_means_same_as_above"] = list(block.fill_down)
            entry["where"].append(place)
        for s in b.sheets.values():
            kinds = {}
            for k in s.kinds:
                if k["kind"] != "data":
                    kinds.setdefault(k["kind"], []).append(k["row"])
            in_tables = {(r, number(c)) for bl in b.blocks if bl.sheet is s for r in bl.rows for c in bl.cols.values()}
            formulas = [(c, r) for (r, c), (v, _) in s.cells.items() if isinstance(v, str) and v.startswith("=") and (r, c) not in in_tables]
            sheets.append(dict(file=b.file, sheet=s.name, not_data={k: row_list(v) for k, v in sorted(kinds.items())}, calculated_cells_outside_tables=ranges(formulas)))
    for b in clean.values():
        for block in b.blocks:
            tables[block.table.name]["rows_once_corrected"] += 0 if block.copy else len(block.rows)
    for e in tables.values():
        t, calc, heads = e.pop("_t"), e.pop("_calc"), e.pop("_head")
        e["columns"] = [dict(name=f, type=c[2], calculated=f in calc, headings=sorted(set(heads[f]))) for f, c in t.columns.items() if f in heads]
        implied = {k for w in e["where"] for k in w.get("only_in_file_or_sheet_name", {})}
        e["columns"] += [dict(name=k, type="text", calculated=False, headings=[], from_file_or_sheet_name=True) for k in sorted(implied)]
        if t.wide:
            e["tidy_form"] = t.wide
        if not e["note"]:
            del e["note"]
    return dict(tables=list(tables.values()), sheets=sheets)


def answers(company):
    keys = [k for k in MISTAKES if k[0] == company]
    clean, clean_places, clean_odd = build(company)
    final, places, odds = build(company, keys)
    clean_cells, final_cells = by_logical(clean), by_logical(final)
    assert set(places) == set(keys) == set(clean_places), set(keys) ^ set(places)
    assert set(odds) == set(clean_odd)
    items = []
    for key in keys:
        alone, alone_places, _ = build(company, [key])
        file, sheet, refs = places[key]
        s = final[file].sheets[sheet]
        spot = [x for ref in refs for x in cells_in(ref)]
        logical = {(file, sheet, s.logical(r), c) for r, c in spot}
        wrong, unaffected = [], 0
        for r, c in spot:
            twin = clean_cells.get((file, sheet, s.logical(r), c)) if s.logical(r) else None
            if (r, c) not in s.cells:
                continue
            value = shown(final[file], s, r, c)
            if twin is None:
                wrong.append(dict(cell=letter(c) + str(r), shows=value, true="this row should not be there"))
                continue
            right = shown(*twin)
            raw, right_raw = s.raw(r, c), twin[1].raw(*twin[2:])
            if raw == right_raw and same(value, right):
                continue
            entry = dict(cell=letter(c) + str(r), shows=value, true=right)
            if str(raw).startswith("=") or str(right_raw).startswith("="):
                if same(value, right):
                    unaffected += 1
                    continue
                entry["formula"] = raw if str(raw).startswith("=") else None
                if s.extra == twin[1].extra:
                    entry["true_formula"] = right_raw if str(right_raw).startswith("=") else None
            wrong.append(entry)
        assert wrong, key
        affected = []
        for place, cell in by_logical(alone).items():
            if place in logical or place not in clean_cells:
                continue
            before, after = shown(*clean_cells[place]), shown(*cell)
            if not same(before, after):
                b, s2, r, c = final_cells[place]
                affected.append(dict(file=place[0], sheet=place[1], cell=letter(c) + str(r), with_only_this_mistake=after, true=before))
        m = MISTAKES[key]
        item = dict(id=key, file=file, sheet=sheet, cell=", ".join(refs), kind=m["kind"], what=m["what"], cells=wrong, same_faulty_formula_but_right_value=unaffected, found_by=m["found_by"], why_found_that_way=m["why_found_that_way"],
                          affected_count=len(affected), affected=affected, based_on=m["based_on"])
        if not unaffected:
            del item["same_faulty_formula_but_right_value"]
        items.append(item)
    about = dict(MODEL[next(b.company for b in final.values())])
    folder = next(b.company for b in final.values())
    return folder, final, dict(company=about["company"], about=about["about"], files=len(final), mistakes=items, looks_wrong_but_is_fine=list(odds.values()),
                               same_thing_different_spelling=about["same_thing"], links_between_files=about["links_between_files"], data_model=model(final, clean))


def lines(x, depth=0):
    """JSON with short things on one line, so the file can be read and compared."""
    flat = json.dumps(x, ensure_ascii=False)
    if len(flat) < 170 or not isinstance(x, (dict, list)):
        return flat
    pad = " " * (depth + 1)
    if isinstance(x, dict):
        body = ",\n".join(pad + json.dumps(k, ensure_ascii=False) + ": " + lines(v, depth + 1) for k, v in x.items())
        return "{\n" + body + "\n" + " " * depth + "}"
    return "[\n" + ",\n".join(pad + lines(v, depth + 1) for v in x) + "\n" + " " * depth + "]"


def main():
    if OUT.exists():
        for name in MODEL:
            shutil.rmtree(OUT / name, ignore_errors=True)
    result = dict(readme="Answers for a blind test. Do not read while working on the tool. 'found_by' is 'rules' when comparing cells, formulas and files is enough, "
                         "and 'understanding' when a label, a note or knowledge of the business is needed. 'shows' is what the file has; 'affected' lists every other cell that this mistake alone changes.", companies={})
    for company in COMPANIES:
        folder, books, result["companies"][folder] = answers(company)
        for b in books.values():
            b.save()
    (OUT / "answers.json").write_text(lines(result) + "\n", encoding="utf-8")
    for folder, a in result["companies"].items():
        print("%s: %d files, %d mistakes, %d oddities, %d tables" % (folder, a["files"], len(a["mistakes"]), len(a["looks_wrong_but_is_fine"]), len(a["data_model"]["tables"])))


if __name__ == "__main__":
    main()
