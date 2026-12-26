"""Create four invented companies with the everyday Excel files each would really use, and the mistakes people really make.

    python demo/make_industries.py

Writes demo/restaurant, demo/agency, demo/construction, demo/startup and the answers, demo/industries.json.

Every formula is written with its result, worked out here in Python and not by sheets2data. Each planted mistake can be
switched off: the workbooks are worked out again without it, and the difference is the list of figures it affects.
Same seed, same files. Every company, person and supplier is invented.
"""

import datetime as dt
import json
import random
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_cell_to_rowcol, xl_col_to_name, xl_rowcol_to_cell

HERE = Path(__file__).parent
D = dt.date
FORMATS = {
    "title": {"bold": True, "font_size": 14}, "h": {"bold": True, "bg_color": "#D9E1F2", "bottom": 1, "text_wrap": True},
    "band": {"bold": True, "bg_color": "#FCE4D6", "align": "center"}, "b": {"bold": True}, "note": {"italic": True, "font_color": "#7F7F7F"},
    "m": {"num_format": "#,##0.00"}, "m0": {"num_format": "#,##0"}, "p": {"num_format": "0.0%"},
    "gbp": {"num_format": "[$£-809]#,##0.00"}, "tm": {"num_format": "#,##0.00", "bold": True, "top": 1},
    "tm0": {"num_format": "#,##0", "bold": True, "top": 1}, "tp": {"num_format": "0.0%", "bold": True, "top": 1},
    "d": {"num_format": "dd/mm/yyyy"}, "d1": {"num_format": "ddd d mmm"}, "d2": {"num_format": "d-mmm-yy"},
    "mon": {"num_format": "mmm-yy", "bold": True, "bg_color": "#D9E1F2"}, "yellow": {"bg_color": "#FFF2CC"},
}


class Sheet:
    """One worksheet. Remembers every value written, so that later sums can use them."""

    def __init__(self, book, name, widths):
        self.book, self.name, self.values, self.formulas = book, name, {}, {}
        self.ws = book.wb.add_worksheet(name)
        for i, width in enumerate(widths):
            self.ws.set_column(i, i, width)

    def __getitem__(self, cell):
        return self.values.get(cell)

    def num(self, cell):
        value = self.values.get(cell)
        return value if isinstance(value, (int, float)) else 0

    def put(self, cell, value, fmt=None):
        """A typed value."""
        fmt = self.book.fmt(fmt)
        if value is None:
            return self.ws.write_blank(cell, None, fmt)
        self.values[cell] = value
        if isinstance(value, str):
            self.ws.write_string(cell, value, fmt)
        elif isinstance(value, D):
            self.ws.write_datetime(cell, dt.datetime(value.year, value.month, value.day), fmt)
        else:
            self.ws.write_number(cell, value, fmt)

    def f(self, cell, formula, value, fmt=None):
        """A formula and its result."""
        self.values[cell], self.formulas[cell] = value, formula
        result = (value - D(1899, 12, 30)).days if isinstance(value, D) else value  # Excel keeps dates as day numbers
        self.ws.write_formula(cell, formula, self.book.fmt(fmt), result)

    def row(self, start, values, fmt=None):
        r, c = xl_cell_to_rowcol(start)
        for i, value in enumerate(values):
            if value is not None:
                self.put(xl_rowcol_to_cell(r, c + i), value, fmt[i] if isinstance(fmt, (list, tuple)) else fmt)

    def cells(self, area):
        first, last = (area + ":" + area).split(":")[:2]
        (r1, c1), (r2, c2) = xl_cell_to_rowcol(first), xl_cell_to_rowcol(last)
        return [xl_rowcol_to_cell(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

    def add(self, *areas):
        """What SUM gives: numbers are added, text and blanks are ignored."""
        return sum(self.num(cell) for area in areas for cell in self.cells(area))

    def mean(self, area):
        numbers = [self[c] for c in self.cells(area) if isinstance(self[c], (int, float))]
        return sum(numbers) / len(numbers)

    def where(self, total, rows, **tests):
        """What SUMIFS gives: add column `total` over the rows where each column equals (or passes) its test."""
        def ok(value, test):
            return test(value) if callable(test) else str(value or "").lower() == str(test).lower()
        return sum(self.num(f"{total}{r}") for r in rows if all(ok(self[f"{c}{r}"], t) for c, t in tests.items()))


class Book:
    def __init__(self, company, name):
        self.company, self.name, self.sheets, self.made = company, name, {}, {}
        company.books[name] = self
        path = company.folder / name if company.folder else "unused.xlsx"
        self.wb = xlsxwriter.Workbook(str(path), {"in_memory": True})
        self.wb.set_properties({"created": dt.datetime(2025, 12, 1), "author": ""})

    def fmt(self, name):
        if name and name not in self.made:
            self.made[name] = self.wb.add_format(FORMATS[name])
        return self.made.get(name)

    def sheet(self, name, widths=()):
        self.sheets[name] = Sheet(self, name, widths)
        return self.sheets[name]


class Company:
    """A folder of workbooks. `off` names one planted mistake to leave out."""

    def __init__(self, key, folder=None, off=None):
        self.key, self.folder, self.off, self.books, self.planted, self.fine = key, folder, off, {}, {}, []

    def rng(self, name):
        return random.Random(f"2025-{self.key}-{name}")

    def bad(self, plant, wrong, right):
        return right if self.off == plant else wrong

    def plant(self, plant, where, what, guess):
        """where: list of (file, sheet, cell). guess: made before running sheets2data, will it be found?"""
        self.planted[plant] = {"where": where, "what": what, "guess": guess}

    def odd(self, file, sheet, cell, why):
        self.fine.append({"id": f"{self.key[0].upper()}-ok{len(self.fine) + 1}", "file": file, "sheet": sheet, "cell": cell, "why_it_is_fine": why})

    def close(self):
        for book in self.books.values():
            if self.folder:
                book.wb.close()
            else:
                book.wb.fileclosed = True
        return self

    def every_cell(self):
        return {(b.name, s.name, c): (v, s.formulas.get(c)) for b in self.books.values() for s in b.sheets.values() for c, v in s.values.items()}


def month_end(year, month):
    return D(year + month // 12, month % 12 + 1, 1) - dt.timedelta(1)


def next_month(day):
    return month_end(day.year, day.month) + dt.timedelta(1)


# ---------------------------------------------------------------- restaurant group

SITES = {"Quayfold": (92, 15.2, 8.1), "Millbeck": (64, 13.4, 6.2), "Foundry": (78, 14.1, 11.3)}
STAFF = {  # sorted by name in the rates list, as a person would keep it
    "Quayfold": [("Ansel Pryce", "Chef", 17.2), ("Cato Winfield", "KP", 12.6), ("Edda Marsh", "Floor", 12.9), ("Hollis Tarn", "Floor", 12.6), ("Mabel Orrin", "Manager", 18.4)],
    "Millbeck": [("Corin Slate", "Chef", 16.8), ("Fenna Rudd", "Floor", 12.6), ("Lowri Penn", "Manager", 17.9), ("Osric Bly", "KP", 12.6)],
    "Foundry": [("Dilys Harke", "Chef", 17.5), ("Ivo Sandle", "Bar", 13.2), ("Juno Keld", "Bar", 13.2), ("Perrin Oake", "Manager", 18.1), ("Wren Astley", "Floor", 12.6)],
}


def restaurant(co):
    tills = {}
    for name, month in (("Till takings Sept.xlsx", 9), ("till takings Oct.xlsx", 10), ("Till Takings NOV (final) v2.xlsx", 11)):
        tills[month] = till_file(co, name, month)
    supplier_file(co)
    stock = stock_file(co, "Stock count 31 Oct.xlsx", 10, None)
    stock_file(co, "STOCK 30 NOV.xlsx", 11, stock)
    rota45, sales = rota_file(co, "Rota wc 03 Nov.xlsx", D(2025, 11, 3)), tills[11]
    rota46 = rota_file(co, "Rota wc 10 Nov.xlsx", D(2025, 11, 10))
    flash_file(co, "Flash report w45.xlsx", 45, {s: (sales[s, 45], tills[10][s, 44] + sales[s, 44], rota45[s]) for s in SITES})  # week 44 runs over the month end
    labour = {**rota46, "Millbeck": co.bad("R12", rota45["Millbeck"], rota46["Millbeck"])}
    flash_file(co, "Flash report wk46.xlsx", 46, {s: (sales[s, 46], sales[s, 45], labour[s]) for s in SITES})
    co.plant("R12", [("Flash report wk46.xlsx", "Flash", "E7")], "Millbeck labour cost was not updated: it is still week 45's figure from the rota", "maybe")
    co.plant("R13", [("Flash report w45.xlsx", "Flash", "H9"), ("Flash report wk46.xlsx", "Flash", "H9")],
             "The group food cost % is a plain average of the three sites' percentages. It should be group food cost divided by group sales, as the labour % beside it is", "missed")


def till_file(co, name, month):
    rng, book, weekly = co.rng(name), Book(co, name), {}
    top = book.sheet("Summary", [16, 10, 13, 13, 13, 12, 12])
    ends = {}
    for site, (covers, food, drink) in SITES.items():
        s = book.sheet(site, [12, 6, 8, 11, 11, 11, 11, 11, 9, 38])
        s.ws.merge_range("A1:I1", "")
        s.put("A1", f"Tansy & Thrum Kitchens - {site}", "title")
        s.put("A2", f"Daily till takings, {D(2025, month, 1):%B %Y}. Type covers, food, drink, card and cash.", "note")
        s.row("A4", ["Date", "Day", "Covers", "Food", "Drink", "Total", "Card", "Cash", "Diff", "Notes"], "h")
        r, first, totals, day = 5, 5, [], D(2025, month, 1)
        while day.month == month:
            busy = [0.7, 0.75, 0.85, 1.0, 1.5, 1.7, 1.2][day.weekday()] * rng.uniform(0.88, 1.12)
            n = round(covers * busy)
            f, d = round(n * food * rng.uniform(.93, 1.07), 2), round(n * drink * rng.uniform(.9, 1.1), 2)
            note, shut = None, False
            if (site, month, day.day) == ("Quayfold", 9, 20):
                n, f, d, note = 164, 9850.0, 4120.5, "whole venue hired - wedding party, set menu"
                co.odd(name, site, f"D{r}", "Food takings four times a normal Saturday. The whole venue was hired for a wedding, as the note says; card and cash agree")
            if site == "Foundry" and month == 10 and 13 <= day.day <= 16:
                shut = True
            s.put(f"A{r}", day, "d1")
            s.put(f"B{r}", f"{day:%a}")
            real = round(f + d, 2)
            if shut:
                s.put(f"C{r}", "closed")
                s.put(f"J{r}", "closed - new kitchen extraction going in", "note")
                if day.day == 13:
                    co.odd(name, site, f"C{r}:H{r + 3}", "Four days with no takings and the word 'closed' in a number column. The site really was shut")
                f = d = real = 0
            else:
                s.put(f"C{r}", n)
                typed = f
                if (site, month, day.day) == ("Quayfold", 11, 22):
                    f = typed = co.bad("R4", round(f * 10, 1), f)
                    co.plant("R4", [(name, site, f"D{r}")], "Food takings typed with the decimal point one place out, ten times too high. Card and cash show the real figure", "found")
                if (site, month, day.day) == ("Foundry", 10, 24):
                    typed = co.bad("R3", f"{f:,.2f}", f)
                    co.plant("R3", [(name, site, f"D{r}")], "Food takings stored as text, so the week total leaves them out. The day's own total still works, because adding with + turns text into a number", "found")
                s.put(f"D{r}", typed, "m")
                s.put(f"E{r}", d, "m")
                cash = round(real * rng.uniform(.05, .14), 2)
                s.put(f"G{r}", round(real - cash, 2), "m")
                s.put(f"H{r}", round(cash - rng.choice([0, 0, 0, 0, 0, 5, .5]), 2), "m")
                if note:
                    s.put(f"J{r}", note, "note")
            s.f(f"F{r}", f"=D{r}+E{r}", round(f + d, 2), "m")
            s.f(f"I{r}", f"=G{r}+H{r}-F{r}", s.num(f"G{r}") + s.num(f"H{r}") - s[f"F{r}"], "m")
            day += dt.timedelta(1)
            r += 1
            if day.weekday() == 0 or day.month != month:
                week = (day - dt.timedelta(1)).isocalendar()[1]
                s.put(f"A{r}", f"Week {week}", "b")
                for c in "CDEFGHI":
                    area = f"{c}{first}:{c}{r - 1}"
                    if (site, month, week, c) == ("Millbeck", 10, 42, "D"):
                        area = co.bad("R1", f"{c}{first}:{c}{r - 2}", area)
                        co.plant("R1", [(name, site, f"{c}{r}")], "The week total for food stops at Saturday and leaves out Sunday", "found")
                    s.f(f"{c}{r}", f"=SUM({area})", s.add(area), "tm0" if c == "C" else "tm")
                weekly[site, week] = s[f"F{r}"]
                totals.append(r)
                first, r = r + 1, r + 1
        r += 1
        s.put(f"A{r}", "MONTH", "b")
        for c in "CDEFGHI":
            formula, value = "=" + "+".join(f"{c}{t}" for t in totals), s.add(*[f"{c}{t}" for t in totals])
            if (site, month, c) == ("Foundry", 11, "E"):
                area = f"E5:E{r - 2}"
                formula, value = co.bad("R2", (f"=SUM({area})", s.add(area)), (formula, value))
                co.plant("R2", [(name, site, f"E{r}")], "The month total for drink adds the days and the week totals together, so every sale is counted twice", "maybe")
            s.f(f"{c}{r}", formula, value, "tm0" if c == "C" else "tm")
        ends[site] = r
    top.put("A1", f"Takings by site - {D(2025, month, 1):%B %Y}", "title")
    top.row("A3", ["Site", "Covers", "Food", "Drink", "Total", "Spend per cover", "Share of group"], "h")
    for i, site in enumerate(SITES):
        r, end, s = 4 + i, ends[site], book.sheets[site]
        top.put(f"A{r}", site)
        for c, source, fmt in (("B", "C", "m0"), ("C", "D", "m"), ("D", "E", "m")):
            top.f(f"{c}{r}", f"={site}!{source}{end}", s[f"{source}{end}"], fmt)
        top.f(f"E{r}", f"=C{r}+D{r}", top[f"C{r}"] + top[f"D{r}"], "m")
        top.f(f"F{r}", f"=E{r}/B{r}", top[f"E{r}"] / top[f"B{r}"], "m")
    for c, fmt in (("B", "tm0"), ("C", "tm"), ("D", "tm"), ("E", "tm")):
        top.f(f"{c}7", f"=SUM({c}4:{c}6)", top.add(f"{c}4:{c}6"), fmt)
    top.put("A7", "Group", "b")
    top.f("F7", "=E7/B7", top["E7"] / top["B7"], "tm")
    for r in (4, 5, 6):
        top.f(f"G{r}", f"=E{r}/E$7", top[f"E{r}"] / top["E7"], "p")
    top.put("A9", "Service charge is not included here, it goes straight to payroll", "note")
    return weekly


SUPPLIERS = [("Vorley Veg", "Food", 160, 420), ("Hexcombe Meats", "Food", 380, 900), ("Saltmarrow Fish", "Food", 250, 700), ("Drayle Dairy", "Food", 90, 260),
             ("Obbard Wines", "Drink", 400, 1200), ("Nettlewick Brewing", "Drink", 300, 800), ("Quillon Linen", "Other", 70, 150), ("Brasswick Gas & Power", "Other", 500, 1100)]


def supplier_file(co):
    name = "Supplier invoices 2025.xlsx"
    rng, book = co.rng(name), Book(co, name)
    s = book.sheet("Invoices", [12, 24, 14, 12, 10, 12, 11, 12, 12, 40])
    s.put("A1", "Supplier invoices from September - all sites", "title")
    s.row("A4", ["Date", "Supplier", "Invoice no", "Site", "Category", "Net", "VAT", "Gross", "Paid", "Notes"], "h")
    lines = []
    for supplier, category, low, high in SUPPLIERS:
        number, day = rng.randrange(2000, 9000), D(2025, 9, rng.randint(1, 5))
        while day < D(2025, 12, 1):
            number += rng.randint(3, 40)
            lines.append([day, supplier, f"{''.join(w[0] for w in supplier.replace('& ', '').split())}-{number}", rng.choice(list(SITES)), category, round(rng.uniform(low, high), 2), None])
            day += dt.timedelta(rng.randint(5, 9) if category == "Food" else rng.randint(12, 24))
    lines.sort(key=lambda x: (x[0], x[1]))
    lines.insert(47, [lines[46][0], "Vorley Veg", "VV-CN118", "Quayfold", "Food", -184.0, "credit note - spoiled salad delivery"])
    fish = next(x for x in lines if x[1] == "Saltmarrow Fish" and x[0] > D(2025, 10, 10))
    at = next(i for i, x in enumerate(lines) if x[0] > fish[0] + dt.timedelta(8))
    lines.insert(at, [lines[at][0], "Saltmarrow Fish", fish[2].split("-")[1], fish[3], "Food", fish[5], "from statement"])
    last = 4 + len(lines)
    swapped = 0
    for r, (day, supplier, number, site, category, net, note) in enumerate(lines, 5):
        shown = day
        if number.isdigit():
            net = co.bad("R5", net, None)
            first = 5 + next(i for i, x in enumerate(lines) if x is fish)
            co.plant("R5", [(name, "Invoices", f"A{r}:I{r}")], f"The same Saltmarrow Fish invoice is entered twice, from the invoice (row {first}, {fish[2]}) and again from the statement (without the prefix)", "maybe")
        if not swapped and day.month == 10 and day.day in (9, 11):
            swapped = r
            shown = co.bad("R6", D(day.year, day.day, day.month), day)
            co.plant("R6", [(name, "Invoices", f"A{r}")], f"Day and month swapped: this invoice is from {day:%-d %B}, as the rows around it show. By month puts it in the wrong month", "maybe")
        if supplier == "Hexcombe Meats" and day.month == 11 and day.day < 16:
            supplier = co.bad("R7", "Hexcombe Meat", supplier)
            old = co.planted.get("R7", {"where": []})["where"]
            co.plant("R7", old + [(name, "Invoices", f"B{r}")], "Supplier typed as 'Hexcombe Meat', so By supplier leaves these invoices out", "found")
        s.put(f"A{r}", shown, "d")
        s.row(f"B{r}", [supplier, number, site, category])
        s.put(f"F{r}", net, "m")
        if category == "Food":
            s.put(f"G{r}", 0, "m")
        else:
            s.f(f"G{r}", f"=ROUND(F{r}*0.2,2)", round(net * .2 + 1e-9, 2), "m")
        s.f(f"H{r}", f"=F{r}+G{r}", s.num(f"F{r}") + s[f"G{r}"], "m")
        if day < D(2025, 11, 3) and net is not None:
            s.put(f"I{r}", day + dt.timedelta(28), "d")
        if note:
            s.put(f"J{r}", note, "note")
        if number == "VV-CN118":
            co.odd(name, "Invoices", f"F{r}", "A negative invoice. It is a credit note, as its number and note say")
    first_food = next(i for i, x in enumerate(lines, 5) if x[4] == "Food")
    co.odd(name, "Invoices", f"G{first_food}", "VAT typed as 0 on every food invoice while drink and other carry 20%. Unprepared food carries no VAT")
    s.put("E2", "Total so far", "b")
    for c in "FGH":
        s.f(f"{c}2", f"=SUM({c}5:{c}{last + 60})", s.add(f"{c}5:{c}{last}"), "tm")
    rows = range(5, last + 1)
    m = book.sheet("By month", [12, 12, 12, 12, 13])
    m.put("A1", "Net purchases by month", "title")
    m.row("A3", ["Month", "Food", "Drink", "Other", "Total"], "h")
    for r, month in enumerate((9, 10, 11), 4):
        start = D(2025, month, 1)
        m.put(f"A{r}", start, "mon")
        for c in "BCD":
            m.f(f"{c}{r}", f'=SUMIFS(Invoices!$F$5:$F$400,Invoices!$A$5:$A$400,">="&$A{r},Invoices!$A$5:$A$400,"<"&EDATE($A{r},1),Invoices!$E$5:$E$400,{c}$3)',
                s.where("F", rows, A=lambda d, start=start: start <= d < next_month(start), E=m[f"{c}3"]), "m")
        m.f(f"E{r}", f"=SUM(B{r}:D{r})", m.add(f"B{r}:D{r}"), "m")
    m.put("A7", "Total", "b")
    for c in "BCDE":
        m.f(f"{c}7", f"=SUM({c}4:{c}6)", m.add(f"{c}4:{c}6"), "tm")
    b = book.sheet("By supplier", [26, 13, 10])
    b.put("A1", "Spend by supplier (net)", "title")
    b.row("A3", ["Supplier", "Net", "Share"], "h")
    end = 3 + len(SUPPLIERS)
    for r, (supplier, *_) in enumerate(SUPPLIERS, 4):
        b.put(f"A{r}", supplier)
        b.f(f"B{r}", f"=SUMIF(Invoices!B:B,A{r},Invoices!F:F)", s.where("F", rows, B=supplier), "m")
    b.put(f"A{end + 1}", "Total", "b")
    b.f(f"B{end + 1}", f"=SUM(B4:B{end})", b.add(f"B4:B{end}"), "tm")
    for r in range(4, end + 1):
        b.f(f"C{r}", f"=B{r}/B${end + 1}", b[f"B{r}"] / b[f"B{end + 1}"], "p")


KITCHEN = [("Flour 16kg", "sack", 14.2), ("Olive oil 5L", "tin", 31.5), ("Tinned tomatoes 2.5kg", "tin", 4.1), ("Rice 10kg", "sack", 17.8), ("Sea salt 1.5kg", "box", 6.4),
           ("Butter 250g", "each", 2.05), ("Cream 2L", "each", 7.3), ("Eggs (tray of 30)", "tray", 6.9), ("Parmesan", "kg", 17.6), ("Beef shin", "kg", 9.8), ("Pork shoulder", "kg", 6.2), ("Hake fillets", "kg", 14.9), ("Frozen chips 2.5kg", "bag", 3.7)]
BAR = [("House red 75cl", "bottle", 5.95), ("House white 75cl", "bottle", 5.7), ("Sparkling 75cl", "bottle", 9.4), ("Pale ale keg 30L", "keg", 98.0), ("Lager keg 50L", "keg", 124.0),
       ("Gin 70cl", "bottle", 17.5), ("Vodka 70cl", "bottle", 14.8), ("Tonic 200ml (case 24)", "case", 13.2), ("Cola 330ml (case 24)", "case", 15.6)]


def stock_file(co, name, month, before):
    rng, book, totals = co.rng(name), Book(co, name), {}
    for tab, items in (("Kitchen", KITCHEN), ("Bar", BAR)):
        s = book.sheet(tab, [26, 9, 11, 11, 11, 10, 11, 12, 28])
        s.put("A1", f"{tab} stock - counted {month_end(2025, month):%d %B}", "title")
        s.ws.merge_range("C3:E3", "")
        s.put("C3", "Counted", "band")
        s.row("A4", ["Item", "Unit", *SITES, "Total", "Unit cost", "Value", "Notes"], "h")
        items = list(items) + ([("Truffle oil 250ml", "bottle", 21.0)] if tab == "Kitchen" and month == 11 else [])
        for r, (item, unit, cost) in enumerate(items, 5):
            s.row(f"A{r}", [item, unit])
            for c in "CDE":
                s.put(f"{c}{r}", rng.randint(2, 9) if cost > 20 else rng.randint(5, 40))
            if month == 11 and item == "House red 75cl":
                cost = co.bad("R8", 35.7, cost)
                co.plant("R8", [(name, tab, f"G{r}")], "House red is counted in bottles but priced at the cost of a case of six, so its value is six times too high. October's count has the bottle price", "maybe")
            s.f(f"F{r}", f"=SUM(C{r}:E{r})", s.add(f"C{r}:E{r}"))
            s.put(f"G{r}", cost, "m")
            s.f(f"H{r}", f"=F{r}*G{r}", s[f"F{r}"] * cost, "m")
        last = 4 + len(items)
        area = f"H5:H{last}"
        if tab == "Kitchen" and month == 11:
            s.put(f"I{last}", "new line from November", "note")
            area = co.bad("R9", f"H5:H{last - 1}", area)
            co.plant("R9", [(name, tab, f"H{last + 1}")], "Truffle oil was added at the bottom of the list and the total was not stretched to include it", "found")
        s.put(f"A{last + 1}", f"Total {tab.lower()}", "b")
        s.f(f"H{last + 1}", f"=SUM({area})", s.add(area), "tm")
        totals[tab] = (f"={tab}!H{last + 1}", s[f"H{last + 1}"])
    t = book.sheet("Total", [18, 13, 13, 13])
    t.put("A1", "Stock value for the accountant", "title")
    t.row("A3", ["", "This month", "Last month", "Movement"], "h")
    for r, tab in enumerate(("Kitchen", "Bar"), 4):
        t.put(f"A{r}", tab)
        t.f(f"B{r}", *totals[tab], "m")
        t.put(f"C{r}", round(before[tab], 2) if before else {"Kitchen": 2684.3, "Bar": 2951.15}[tab], "m")
        t.f(f"D{r}", f"=B{r}-C{r}", t[f"B{r}"] - t[f"C{r}"], "m")
    t.put("A6", "Total", "b")
    for c in "BCD":
        t.f(f"{c}6", f"=SUM({c}4:{c}5)", t.add(f"{c}4:{c}5"), "tm")
    return {tab: value for tab, (_, value) in totals.items()}


def rota_file(co, name, monday):
    rng, book, cost = co.rng(name), Book(co, name), {}
    s = book.sheet("Rota", [18, 10, 6, 6, 6, 6, 6, 6, 6, 8, 8, 11, 34])
    rates = book.sheet("Rates", [18, 10, 9])
    rates.put("A1", "Hourly rates from 1 November", "title")
    rates.row("A3", ["Name", "Role", "Rate"], "h")
    people = sorted((p for team in STAFF.values() for p in team), key=lambda p: p[0])
    second = monday.day == 10
    if second:
        people.append(("Bram Lorne", "Floor", 12.6))
    for r, (who, role, rate) in enumerate(people, 4):
        rates.row(f"A{r}", [who, role])
        rates.put(f"C{r}", rate, "m")
    known, last = {p[0]: p[2] for p in people}, 3 + len(people)
    s.put("A1", f"Rota week commencing {monday:%d/%m/%Y}", "title")
    s.row("A3", ["Name", "Role", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun", "Hours", "Rate", "Cost", "Notes"], "h")
    r, totals = 4, []
    for site, team in STAFF.items():
        s.ws.merge_range(f"A{r}:L{r}", "")
        s.put(f"A{r}", site.upper(), "band")
        first = r = r + 1
        team = team + ([("Bram Lorne", "Floor", 12.6)] if second and site == "Millbeck" else [])
        for who, role, rate in team:
            s.row(f"A{r}", [who, role])
            off = rng.sample(range(7), 2)
            for i, c in enumerate("CDEFGHI"):
                s.put(f"{c}{r}", "off" if i in off else rng.choice([6, 7, 7.5, 8, 8, 9]))
            s.f(f"J{r}", f"=SUM(C{r}:I{r})", s.add(f"C{r}:I{r}"))
            formula = f"=VLOOKUP(A{r},Rates!$A$4:$C${last},3,FALSE)"
            if second and who == "Hollis Tarn":
                wrong = co.bad("R10", 11.9, None)
                co.plant("R10", [(name, "Rota", f"K{r}")], "Hourly rate typed over the lookup. 11.90 is the rate before the November rise; the Rates sheet says 12.60", "found")
                s.put(f"K{r}", wrong, "m") if wrong else s.f(f"K{r}", formula, rate, "m")
            elif second and who == "Ivo Sandle":
                s.put(f"K{r}", 15.5, "m")
                s.put(f"M{r}", "acting supervisor this week, agreed 15.50", "note")
                co.odd(name, "Rota", f"K{r}", "Rate typed over the lookup on purpose: acting supervisor for one week, as the note says")
            elif who == "Bram Lorne":
                near = max(p for p in known if p < who and p != who)  # sorted list with the new name at the end
                s.put(f"M{r}", "started Monday", "note")
                s.f(f"K{r}", *co.bad("R11", (f"=VLOOKUP(A{r},Rates!$A$4:$C${last},3)", known[near]), (formula, rate)), "m")
                co.plant("R11", [(name, "Rota", f"K{r}")], f"The lookup is missing FALSE, so Excel takes the nearest name instead of the exact one and pays Bram Lorne at {near}'s rate", "maybe")
            else:
                s.f(f"K{r}", formula, rate, "m")
            s.f(f"L{r}", f"=J{r}*K{r}", s[f"J{r}"] * s[f"K{r}"], "m")
            r += 1
        s.put(f"A{r}", f"Total {site}", "b")
        for c, fmt in (("J", "tm0"), ("L", "tm")):
            s.f(f"{c}{r}", f"=SUM({c}{first}:{c}{r - 1})", s.add(f"{c}{first}:{c}{r - 1}"), fmt)
        cost[site] = round(s[f"L{r}"], 2)
        totals.append(r)
        r += 2
    s.put(f"A{r}", "ALL SITES", "b")
    for c, fmt in (("J", "tm0"), ("L", "tm")):
        s.f(f"{c}{r}", "=" + "+".join(f"{c}{t}" for t in totals), s.add(*[f"{c}{t}" for t in totals]), fmt)
    return cost


def flash_file(co, name, week, figures):
    rng, book = co.rng(name), Book(co, name)
    s = book.sheet("Flash", [16, 13, 13, 10, 13, 10, 13, 11])
    s.put("A1", "TANSY & THRUM - WEEKLY FLASH", "title")
    s.put("A2", f"Week {week} 2025. Sales from the till files, labour from the rota, food cost from the chefs. All typed in Monday morning.", "note")
    s.ws.merge_range("B4:D4", "")
    s.ws.merge_range("E4:H4", "")
    s.put("B4", "Sales", "band")
    s.put("E4", "Costs", "band")
    s.row("A5", ["Site", "This week", "Last week", "Change", "Labour", "Labour %", "Food cost", "Food cost %"], "h")
    for r, (site, (sales, previous, labour)) in enumerate(figures.items(), 6):
        s.put(f"A{r}", site)
        s.put(f"B{r}", round(sales, 2), "m")
        s.put(f"C{r}", round(previous, 2), "m")
        s.put(f"E{r}", labour, "m")
        s.put(f"G{r}", round(sales * {"Quayfold": .17, "Millbeck": .27, "Foundry": .2}[site] * rng.uniform(.95, 1.05), 2), "m")
    s.put("A9", "Group", "b")
    for c in "BCEG":
        s.f(f"{c}9", f"=SUM({c}6:{c}8)", s.add(f"{c}6:{c}8"), "tm")
    for r in range(6, 10):
        fmt = "tp" if r == 9 else "p"
        s.f(f"D{r}", f"=B{r}/C{r}-1", s[f"B{r}"] / s[f"C{r}"] - 1, fmt)
        s.f(f"F{r}", f"=E{r}/B{r}", s[f"E{r}"] / s[f"B{r}"], fmt)
        right = (f"=G{r}/B{r}", s[f"G{r}"] / s[f"B{r}"])
        s.f(f"H{r}", *(co.bad("R13", ("=AVERAGE(H6:H8)", s.mean("H6:H8")), right) if r == 9 else right), fmt)
    s.put("A11", "Target labour 20%, target food cost 21%", "note")


# ---------------------------------------------------------------- professional services agency

PEOPLE = [("Lena Aldous", "Director", 95), ("Pim Harrow", "Lead", 72), ("Rosa Tewkes", "Senior", 60), ("Thomas Aske", "Senior", 60), ("Imke Vool", "Designer", 48),
          ("Bastian Crewe", "Designer", 48), ("Oona Lisk", "Developer", 55), ("Wim Dagger", "Developer", 55), ("Saskia Thorn", "Producer", 50)]
PROJECTS = [("P-101", "Wexmoor Trust", "Annual report site", "Pim Harrow", 88000, 950), ("P-104", "Haverlock Dairy", "Brand refresh", "Saskia Thorn", 71000, 760),
            ("P-107", "Nordvane Ferries", "Booking flow redesign", "Pim Harrow", 128000, 1400), ("P-109", "Brindle & Co", "Campaign autumn", "Saskia Thorn", 27500, 260),
            ("P-112", "Stad Ellerveen", "Accessibility audit", "Rosa Tewkes", 41000, 430), ("P-114", "Kestrel Optics", "Product launch site", "Pim Harrow", 94000, 1000),
            ("P-115", "Lumenaar", "Design system", "Thomas Aske", 103500, 1100), ("P-118", "Haverlock Dairy", "Packaging copy", "Saskia Thorn", 22400, 240), ("P-900", "Corvane", "Internal", "Lena Aldous", 0, 0)]


def agency(co):
    sheets = {m: timesheet_file(co, f"Timesheets_2025-{m:02d}.xlsx", m) for m in (7, 8, 9)}
    invoiced = invoice_file(co, "Invoice log FY25.xlsx")
    tracker_file(co, "Project Tracker.xlsx", sheets, invoiced)
    utilisation_file(co, "Utilisation Q3.xlsx", sheets)
    pipeline_file(co, "pipeline - Sept update.xlsx")


def timesheet_file(co, name, month):
    rng, book = co.rng(name), Book(co, name)
    s = book.sheet("Entries", [12, 18, 10, 9, 10, 40])
    s.put("A1", f"Corvane Studio timesheets - {D(2025, month, 1):%B %Y}", "title")
    s.put("A2", "One line per person, project and week. Hours, not days. Billable: Y or N.", "note")
    s.row("A4", ["Week ending", "Person", "Project", "Hours", "Billable", "Note"], "h")
    fridays = [D(2025, month, d) for d in range(1, 32) if d <= month_end(2025, month).day and D(2025, month, d).weekday() == 4]
    lines = []
    for week in fridays:
        for who, *_ in PEOPLE:
            if who == "Imke Vool" and month == 9:
                continue
            left = 20 if who == "Rosa Tewkes" and month > 7 else 40
            mine = sorted(PROJECTS[:8], key=lambda p: -rng.random() ** (400 / p[5]))[:3]  # bigger projects come up more often
            for project, *_ in mine:
                hours = min(left, rng.choice([5, 6, 7.5, 8, 10, 12, 15]))
                if hours > 0:
                    lines.append([week, who, project, hours, "Y", None])
                    left -= hours
            if left > 0:
                lines.append([week, who, "P-900", min(left, rng.choice([2, 3, 4, 6])), "N", None])
    if month == 8:
        lines.insert(30, [lines[29][0], "Oona Lisk", "P-107", -4, "Y", "moved out - booked here in July by mistake"])
        co.odd(name, "Entries", "D35", "Negative hours. A correction of an earlier month, as the note says")
    decimal, last = False, 4 + len(lines)
    nick = yes = 0
    for r, (week, who, project, hours, billable, note) in enumerate(lines, 5):
        if month == 7 and not decimal and hours == 7.5 and r > 40:
            decimal, hours = True, co.bad("A3", 75, 7.5)
            co.plant("A3", [(name, "Entries", f"D{r}")], "75 hours in one week on one project. The decimal point was missed, it should be 7.5", "found")
        if month == 9 and who == "Thomas Aske" and week.day > 15 and nick < 4:
            nick += 1
            who = co.bad("A2", "Tom Aske", who)
            co.plant("A2", co.planted.get("A2", {"where": []})["where"] + [(name, "Entries", f"B{r}")], "Thomas Aske is entered as Tom Aske, so the summary by person leaves these hours out", "maybe")
        if month == 9 and who == "Wim Dagger" and billable == "Y" and week.day < 13 and yes < 5:
            yes += 1
            billable = co.bad("A4", "Yes", "Y")
            co.plant("A4", co.planted.get("A4", {"where": []})["where"] + [(name, "Entries", f"E{r}")], "Billable typed as Yes instead of Y, so these hours count as not billable", "maybe")
        s.put(f"A{r}", week, "d2")
        s.row(f"B{r}", [who, project, hours, billable, note])
    t = book.sheet("Summary", [18, 11, 11, 11, 4, 10, 11])
    t.put("A1", f"Hours by person and project - {D(2025, month, 1):%b %Y}", "title")
    t.row("A3", ["Person", "Hours", "Billable", "Billable %"], "h")
    t.row("F3", ["Project", "Hours"], "h")
    stop = last
    if month == 8:
        stop = co.bad("A1", last - 21, last)
        co.plant("A1", [(name, "Summary", f"B4:C{3 + len(PEOPLE)}")], f"The totals by person stop at row {last - 21} but the entries go on to row {last}, so the last 21 lines are left out. The table by project covers every row", "found")
    for r, (who, *_) in enumerate(PEOPLE, 4):
        t.put(f"A{r}", who)
        t.f(f"B{r}", f"=SUMIFS(Entries!$D$5:$D${stop},Entries!$B$5:$B${stop},A{r})", s.where("D", range(5, stop + 1), B=who))
        t.f(f"C{r}", f'=SUMIFS(Entries!$D$5:$D${stop},Entries!$B$5:$B${stop},A{r},Entries!$E$5:$E${stop},"Y")', s.where("D", range(5, stop + 1), B=who, E="Y"))
        t.f(f"D{r}", f'=IF(B{r}=0,"-",C{r}/B{r})', t[f"C{r}"] / t[f"B{r}"] if t[f"B{r}"] else "-", "p")
    end = 3 + len(PEOPLE)
    t.put(f"A{end + 1}", "Total", "b")
    for c in "BC":
        t.f(f"{c}{end + 1}", f"=SUM({c}4:{c}{end})", t.add(f"{c}4:{c}{end}"), "tm0")
    t.f(f"D{end + 1}", f"=C{end + 1}/B{end + 1}", t[f"C{end + 1}"] / t[f"B{end + 1}"], "tp")
    for r, (code, *_) in enumerate(PROJECTS, 4):
        t.put(f"F{r}", code)
        t.f(f"G{r}", f"=SUMIFS(Entries!$D$5:$D${last},Entries!$C$5:$C${last},F{r})", s.where("D", range(5, last + 1), C=code))
    t.put(f"F{end + 1}", "Total", "b")
    t.f(f"G{end + 1}", f"=SUM(G4:G{end})", t.add(f"G4:G{end}"), "tm0")
    if month == 9:
        co.odd(name, "Summary", "B8:D8", "Imke Vool has no hours and a dash for the percentage. On parental leave from September (noted in the utilisation file)")
    return {"person": {p[0]: t[f"C{r}"] for r, p in enumerate(PEOPLE, 4)}, "project": {p[0]: t[f"G{r}"] for r, p in enumerate(PROJECTS, 4)}}


def invoice_file(co, name):
    rng, book = co.rng(name), Book(co, name)
    s = book.sheet("Log", [11, 12, 20, 9, 13, 12, 13, 12, 12, 42])
    s.put("A1", "Corvane Studio - sales invoices 2025 (EUR)", "title")
    s.put("H2", "VAT rate", "b")
    s.put("I2", 0.21, "p")
    s.row("A4", ["Invoice", "Date", "Client", "Project", "Net", "VAT", "Gross", "Due", "Paid on", "Note"], "h")
    lines = []
    for code, client, _, _, fee, _ in PROJECTS[:-1]:
        parts = rng.randint(3, 5)
        for k in range(parts):
            share = rng.choice([.1, .15, .2]) if parts == 5 else rng.choice([.15, .2, .2, .25])
            lines.append([D(2025, 1 + (k * 9 // parts) + rng.randint(0, 9 // parts - 1), rng.choice([5, 12, 19, 26])), client, code, round(fee * share, -1)])
    lines.sort(key=lambda x: (x[0], x[2]))
    last, invoiced = 4 + len(lines), {}
    sterling = max(i for i, x in enumerate(lines) if x[1] == "Wexmoor Trust" and x[0] < D(2025, 8, 1))
    typed = next(i for i, x in enumerate(lines) if x[0] > D(2025, 6, 1) and x[1] == "Lumenaar")
    noted = False
    for i, (day, client, code, net) in enumerate(lines):
        r, note, fmt = 5 + i, None, "m"
        s.put(f"A{r}", f"CS-{231 + i}")
        s.put(f"B{r}", day, "d2")
        s.row(f"C{r}", [client, code])
        if i == sterling:
            pounds = round(net / 1.152, -1)
            net, fmt = co.bad("A8", (pounds, "gbp"), (round(pounds * 1.152, 2), "m"))
            note = "invoiced in GBP, 1.1520 on the day"
            co.plant("A8", [(name, "Log", f"E{r}")], "This invoice is in pounds but is added to the euro totals as if it were euros", "missed")
        s.put(f"E{r}", net, fmt)
        if client in ("Wexmoor Trust", "Nordvane Ferries"):
            s.put(f"F{r}", 0, "m")
            note = note or "no VAT - customer outside NL, reverse charge"
            if not noted:
                noted = True
                co.odd(name, "Log", f"F{r}", "VAT typed as 0 where other rows calculate 21%. The customer is abroad and accounts for the VAT, as the note says")
        else:
            s.f(f"F{r}", f"=E{r}*$I$2", net * .21, "m")
        right = net + s[f"F{r}"]
        if i == typed:
            wrong = co.bad("A7", round((net + 1200) * 1.21, 2), None)
            co.plant("A7", [(name, "Log", f"G{r}")], "Gross typed over the formula, and it no longer equals net plus VAT. The net was reduced by 1,200 afterwards", "found")
            s.put(f"G{r}", wrong, "m") if wrong else s.f(f"G{r}", f"=E{r}+F{r}", right, "m")
        else:
            s.f(f"G{r}", f"=E{r}+F{r}", right, "m")
        s.f(f"H{r}", f"=B{r}+30", day + dt.timedelta(30), "d2")
        if day < D(2025, 8, 1) and i % 9 != 4:
            s.put(f"I{r}", day + dt.timedelta(rng.randint(18, 52)), "d2")
        if note:
            s.put(f"J{r}", note, "note")
        invoiced[code] = invoiced.get(code, 0) + net
        latest = code, net, day
    s.put(f"A{last + 2}", "Total", "b")
    for c in "EFG":
        s.f(f"{c}{last + 2}", f"=SUM({c}5:{c}{last})", s.add(f"{c}5:{c}{last}"), "tm")
    t, rows = book.sheet("Clients", [20, 13, 13, 13, 13]), range(5, last + 1)
    t.put("A1", "By client", "title")
    t.row("A3", ["Client", "Net", "Gross", "Paid", "Still owed"], "h")
    clients = sorted({x[1] for x in lines})
    for r, client in enumerate(clients, 4):
        t.put(f"A{r}", client)
        t.f(f"B{r}", f"=SUMIFS(Log!E:E,Log!C:C,A{r})", s.where("E", rows, C=client), "m")
        t.f(f"C{r}", f"=SUMIFS(Log!G:G,Log!C:C,A{r})", s.where("G", rows, C=client), "m")
        t.f(f"D{r}", f'=SUMIFS(Log!G:G,Log!C:C,A{r},Log!I:I,">0")', s.where("G", rows, C=client, I=lambda d: d is not None), "m")
        t.f(f"E{r}", f"=C{r}-D{r}", t[f"C{r}"] - t[f"D{r}"], "m")
    end = 3 + len(clients)
    t.put(f"A{end + 1}", "Total", "b")
    for c in "BCDE":
        t.f(f"{c}{end + 1}", f"=SUM({c}4:{c}{end})", t.add(f"{c}4:{c}{end}"), "tm")
    return invoiced, latest


def tracker_file(co, name, sheets, invoices):
    rng, book = co.rng(name), Book(co, name)
    invoiced, (late, amount, day) = invoices
    p = book.sheet("Projects", [9, 18, 24, 15, 12, 10, 10, 9, 12, 12, 13, 13, 44])
    h = book.sheet("Hours", [10, 13, 9, 9, 9, 10])
    h.put("A1", "Hours by project, pasted from each month's timesheet file", "title")
    h.row("A3", ["Project", "Before July", "Jul", "Aug", "Sep", "Total"], "h")
    swap = {"P-109": "P-112", "P-112": "P-109"}
    for r, (code, _, _, _, _, budget) in enumerate(PROJECTS, 4):
        h.put(f"A{r}", code)
        h.put(f"B{r}", round(budget * rng.uniform(.05, .25)) if budget else 212)
        for c, m in zip("CDE", (7, 8, 9)):
            source = co.bad("A13", swap.get(code, code), code) if m == 8 else code
            h.put(f"{c}{r}", sheets[m]["project"][source])
        h.f(f"F{r}", f"=SUM(B{r}:E{r})", h.add(f"B{r}:E{r}"))
    co.plant("A13", [(name, "Hours", "D7:D8")], "August hours for P-109 and P-112 are swapped. The August timesheet file has them the other way round. The totals still agree", "maybe")
    end = 3 + len(PROJECTS)
    p.put("A1", "Project tracker", "title")
    p.put("A2", "Updated 30 Sept. Amounts in EUR, net of VAT", "note")
    p.put("I2", "Cost per hour", "b")
    p.put("J2", 58, "m")
    p.row("A4", ["Code", "Client", "Project", "PM", "Fee", "Hours budget", "Hours used", "% used", "Cost to date", "Invoiced", "Left to invoice", "Margin so far", "Status"], "h")
    status = {"P-109": "Over on hours. Client agreed the extra as time and materials, invoice in October", "P-112": "Report delivered 19/9, final invoice in October", "P-900": "Not billable"}
    for r, (code, client, title, pm, fee, budget) in enumerate(PROJECTS, 5):
        p.row(f"A{r}", [code, client, title, pm])
        p.put(f"E{r}", fee, "m0")
        p.put(f"F{r}", budget)
        p.f(f"G{r}", f"=VLOOKUP(A{r},Hours!A:F,6,FALSE)", h[f"F{r - 1}"])
        if budget:
            p.f(f"H{r}", f"=G{r}/F{r}", p[f"G{r}"] / budget, "p")
        else:
            p.put(f"H{r}", "n/a")
        p.f(f"I{r}", f"=G{r}*$J$2", p[f"G{r}"] * 58, "m0")
        bill = invoiced.get(code, 0)
        if code == late:
            bill = co.bad("A9", bill - amount, bill)
            co.plant("A9", [(name, "Projects", f"J{r}")], f"The invoice of {day:%-d %B} for {code} is in the invoice log but was never added here", "missed")
        p.put(f"J{r}", bill, "m0")
        left = (f"=E{r}-J{r}", fee - bill)
        if code == "P-115":
            left = co.bad("A12", (f"=J{r}-E{r}", bill - fee), left)
            co.plant("A12", [(name, "Projects", f"K{r}")], "The subtraction is the wrong way round on this row, so the amount left to invoice shows as negative and lowers the total", "found")
        p.f(f"K{r}", *left, "m0")
        p.f(f"L{r}", f"=J{r}-I{r}", bill - p[f"I{r}"], "m0")
        p.put(f"M{r}", status.get(code, "On track"), "note")
    end += 1
    p.put(f"A{end + 2}", "Total", "b")
    for c in "EFGIJKL":
        p.f(f"{c}{end + 2}", f"=SUM({c}5:{c}{end})", p.add(f"{c}5:{c}{end}"), "tm0")
    co.odd(name, "Projects", "H8", "Far over its hours budget. Agreed with the client, as the status says")
    co.odd(name, "Projects", f"E{end}:H{end}", "The internal project has no fee, no budget and 'n/a' for % used. It is not a client project")


def utilisation_file(co, name, sheets):
    rng, book = co.rng(name), Book(co, name)
    s = book.sheet("Q3", [18, 11, *[10, 10, 9] * 4])
    p = book.sheet("People", [18, 11, 9, 9, 9, 46])
    v = book.sheet("Leave", [18, 9, 9, 9])
    p.put("A1", "Contract (1 = full time)", "title")
    p.row("A3", ["Person", "Grade", "Jul", "Aug", "Sep", "Notes"], "h")
    v.put("A1", "Leave and sickness, hours", "title")
    v.row("A3", ["Person", "Jul", "Aug", "Sep"], "h")
    s.put("A1", "Utilisation Q3 2025", "title")
    s.put("A2", "Weeks end on Friday, so July has 4, August 5, September 4. Available = working days x 8 x contract, less leave. Billable hours typed from the timesheet summaries.", "note")
    s.row("A4", ["Working days"], "b")
    for c, m, days in (("C", "July", 20), ("F", "August", 25), ("I", "September", 20)):
        i = ord(c)
        s.ws.merge_range(f"{c}3:{chr(i + 2)}3", "")
        s.put(f"{c}3", m, "band")
        s.put(f"{c}4", days)
        s.row(f"{c}5", ["Available", "Billable", "Util."], "h")
    s.ws.merge_range("L3:N3", "")
    s.put("L3", "Quarter", "band")
    s.row("L5", ["Available", "Billable", "Util."], "h")
    s.row("A5", ["Person", "Grade"], "h")
    for r, (who, grade, _) in enumerate(PEOPLE, 6):
        n = r - 2
        contract = [1, 1, 1]
        if who == "Rosa Tewkes":
            contract = co.bad("A10", contract, [1, .6, .6])
            p.put(f"F{n}", "3 days a week from 1 August (agreed with Lena 14/7)", "note")
            co.plant("A10", [(name, "People", f"D{n}:E{n}")], "Rosa Tewkes went to three days a week in August, as the note beside says, but the contract column still says full time", "missed")
        if who == "Imke Vool":
            contract = [1, 1, 0]
            p.put(f"F{n}", "parental leave from 1 September", "note")
        p.row(f"A{n}", [who, grade, *contract])
        v.row(f"A{n}", [who, *[0 if who == "Imke Vool" and m == 2 else rng.choice([0, 0, 8, 8, 16]) for m in range(3)]])
        s.row(f"A{r}", [who, grade])
        for k, (c, m) in enumerate((("C", 7), ("F", 8), ("I", 9))):
            col = "BCD"[k]
            s.f(f"{c}{r}", f"={c}$4*8*People!{'CDE'[k]}{n}-Leave!{col}{n}", s[f"{c}4"] * 8 * contract[k] - v[f"{col}{n}"])
            b, u = chr(ord(c) + 1), chr(ord(c) + 2)
            s.put(f"{b}{r}", sheets[m]["person"][who])
            s.f(f"{u}{r}", f'=IF({c}{r}=0,"-",{b}{r}/{c}{r})', s[f"{b}{r}"] / s[f"{c}{r}"] if s[f"{c}{r}"] else "-", "p")
        s.f(f"L{r}", f"=C{r}+F{r}+I{r}", s[f"C{r}"] + s[f"F{r}"] + s[f"I{r}"])
        s.f(f"M{r}", f"=D{r}+G{r}+J{r}", s[f"D{r}"] + s[f"G{r}"] + s[f"J{r}"])
        s.f(f"N{r}", f"=M{r}/L{r}", s[f"M{r}"] / s[f"L{r}"], "p")
    end = 5 + len(PEOPLE)
    s.put(f"A{end + 1}", "Studio", "b")
    s.put(f"A{end + 2}", "Average per person", "b")
    for c in "CDFGILMJ":
        s.f(f"{c}{end + 1}", f"=SUM({c}6:{c}{end})", s.add(f"{c}6:{c}{end}"), "tm0")
    for c in "EHKN":
        a, b = chr(ord(c) - 2), chr(ord(c) - 1)
        s.f(f"{c}{end + 1}", f"={b}{end + 1}/{a}{end + 1}", s[f"{b}{end + 1}"] / s[f"{a}{end + 1}"], "tp")
        area = f"{c}6:{c}{end}"
        if c == "N":
            area = co.bad("A11", f"{c}6:{c}{end - 2}", area)
            co.plant("A11", [(name, "Q3", f"N{end + 2}")], "The average for the quarter leaves out the last two people. The monthly averages beside it include everyone", "found")
        s.f(f"{c}{end + 2}", f"=AVERAGE({area})", s.mean(area), "p")
    s.put(f"A{end + 4}", "Target 70%. Directors 40%.", "note")


def pipeline_file(co, name):
    rng, book = co.rng(name), Book(co, name)
    s = book.sheet("Pipeline", [24, 20, 15, 16, 12, 9, 13, 10, 52])
    g = book.sheet("Stages", [18, 9])
    g.row("A1", ["Stage", "Chance"], "h")
    stages = {"Lead": .1, "Meeting held": .25, "Proposal sent": .5, "Verbal yes": .8, "Signed": 1, "Lost": 0}
    for r, (stage, chance) in enumerate(stages.items(), 2):
        g.put(f"A{r}", stage)
        g.put(f"B{r}", chance, "p")
    deals = [("Museum audio guide", "Museum Oosterling", "Verbal yes", 38000), ("Loyalty app concept", "Haverlock Dairy", "Meeting held", 52000), ("Intranet refresh", "Zorgkring Veldt", "Proposal sent", 71000),
             ("Rebrand", "Maple Quay", "Lead", 45000), ("Service design framework", "Provincie Ravenmark", "Proposal sent", 480000), ("Shop templates", "Kestrel Optics", "Signed", 26500),
             ("Tone of voice guide", "Lumenaar", "Verbal yes", 14000), ("Route planner", "Nordvane Ferries", "Proposal sent", 88000), ("Annual report 2026", "Wexmoor Trust", "Verbal yes", 61000),
             ("Pitch deck", "Fennick Labs", "Meeting held", 9500), ("Onboarding emails", "Tidewell Bank", "Proposal sent", 33000), ("Motion toolkit", "Brindle & Co", "Lead", 21000), ("Signage", "Stad Ellerveen", "Meeting held", 40500)]
    months = [D(2025, 10, 1), D(2025, 11, 1), D(2025, 12, 1), D(2026, 1, 1)]
    s.put("A1", "New business pipeline", "title")
    s.put("A2", "Weighted = value x chance for the stage. Change the stage and the rest follows.", "note")
    s.row("A4", ["Opportunity", "Client", "Owner", "Stage", "Value", "Chance", "Weighted", "Starts", "Comment"], "h")
    for r, (title, client, stage, value) in enumerate(deals, 5):
        if title == "Intranet refresh":
            stage = co.bad("A6", stage, "Lost")
        s.row(f"A{r}", [title, client, rng.choice(["Lena Aldous", "Pim Harrow", "Saskia Thorn"]), stage])
        s.put(f"E{r}", value, "m0")
        chance = stages[stage]
        if title == "Intranet refresh":
            s.put(f"I{r}", "12/9 - they chose another agency. Ask again next year", "note")
            co.plant("A6", [(name, "Pipeline", f"D{r}")], "Lost on 12 September according to the comment, but still at the stage Proposal sent, so half its value is in the forecast", "missed")
        if title == "Service design framework":
            s.put(f"I{r}", "three year framework, value confirmed by their procurement team", "note")
            co.odd(name, "Pipeline", f"E{r}", "Five times bigger than any other deal. It is a three year framework, as the comment says")
        s.f(f"F{r}", f"=VLOOKUP(D{r},Stages!$A$2:$B$7,2,FALSE)", chance, "p")
        weighted = (f"=E{r}*F{r}", value * chance)
        if title == "Route planner":
            weighted = co.bad("A5", (f"=E{r}*F{r - 1}", value * s[f"F{r - 1}"]), weighted)
            co.plant("A5", [(name, "Pipeline", f"G{r}")], "Uses the chance of the row above (80%) instead of its own (50%)", "found")
        s.f(f"G{r}", *weighted, "m0")
        s.put(f"H{r}", rng.choice(months), "mon")
    end = 4 + len(deals)
    s.put(f"A{end + 1}", "Total", "b")
    for c in "EG":
        s.f(f"{c}{end + 1}", f"=SUM({c}5:{c}{end})", s.add(f"{c}5:{c}{end}"), "tm0")
    t = book.sheet("Forecast", [12, 14, 14])
    t.put("A1", "Weighted by start month", "title")
    t.row("A3", ["Month", "Value", "Weighted"], "h")
    for r, month in enumerate(months, 4):
        t.put(f"A{r}", month, "mon")
        for c, source in (("B", "E"), ("C", "G")):
            t.f(f"{c}{r}", f"=SUMIFS(Pipeline!{source}$5:{source}${end},Pipeline!$H$5:$H${end},$A{r})", s.where(source, range(5, end + 1), H=month), "m0")
    t.put("A8", "Total", "b")
    for c in "BC":
        t.f(f"{c}8", f"=SUM({c}4:{c}7)", t.add(f"{c}4:{c}7"), "tm0")


# ---------------------------------------------------------------- construction contractor

CODES = [("1000", "Preliminaries"), ("2100", "Groundworks"), ("2200", "Concrete frame"), ("3100", "Brickwork"), ("3200", "Roofing"), ("4100", "Windows and doors"),
         ("5100", "Electrical"), ("5200", "Plumbing and heating"), ("6100", "Plastering"), ("6200", "Decorating"), ("7000", "External works")]
JOBS = {"J2417": ("Ferrybank School extension", 1180000, 1.0), "J2421": ("Tollgate Lane units 1-4", 640000, .55)}
SUBBIES = [("Greaves Holt Groundworks", "2100"), ("Pell & Sons Brickwork", "3100"), ("Tamsin Roofing", "3200"), ("Volterra Electrical", "5100"), ("Corrie Plumbing", "5200"), ("Whitlow Interiors", "6100")]


def construction(co):
    orders = variation_file(co, "Variations log.xlsx")
    for job in JOBS:
        job_file(co, f"Job costing {job} {JOBS[job][0].split()[0]}.xlsx", job, orders[job])
    subcontract_file(co, "Subcontractor applications 2025.xlsx")
    cash_file(co, "Cash flow forecast Oct-25.xlsx", D(2025, 10, 1), 212400)
    cash_file(co, "Cash flow forecast Nov-25.xlsx", D(2025, 11, 1), 187650)
    plant_file(co, "Plant hire log 2025.xlsx")


def variation_file(co, name):
    rng, book = co.rng(name), Book(co, name)
    s = book.sheet("VOs", [8, 9, 44, 12, 12, 12, 12, 34])
    s.put("A1", "Variation orders - all jobs", "title")
    s.row("A3", ["VO", "Job", "Description", "Raised", "Status", "Value", "Cost", "Notes"], "h")
    work = [("J2417", "3100", "Extra brick pier at entrance", "Approved", 8400), ("J2417", "2100", "Deeper foundations, soft ground", "Approved", 21750), ("J2417", "5100", "Upgrade to LED lighting", "Approved", 12900),
            ("J2421", "7000", "Additional parking bays", "Approved", 14600), ("J2417", "4100", "Change of window supplier", "Rejected", 9800), ("J2421", "3200", "Insulated roof panels", "Approved", 11250),
            ("J2417", "7000", "Canopy over play area", "Pending", 16300), ("J2421", "5200", "Second water meter", "Pending", 3900), ("J2417", "6200", "Colour change, corridor", "Approved", 2150),
            ("J2421", "4100", "Omit two rooflights", "Approved", -6200), ("J2421", "2100", "Remove buried tank", "Approved", 9400), ("J2417", "5200", "Accessible WC refit", "Approved", 7650)]
    out, day = {j: {"codes": {}, "approved": 0, "pending": 0} for j in JOBS}, D(2025, 3, 10)
    for r, (job, code, title, status, value) in enumerate(work, 4):
        day += dt.timedelta(rng.randint(8, 21))
        s.row(f"A{r}", [f"VO-{r - 3:02d}", job, title])
        s.put(f"D{r}", day, "d")
        s.put(f"E{r}", status)
        s.put(f"F{r}", value, "m")
        s.put(f"G{r}", round(value * rng.uniform(.72, .85), -1), "m")
        if value < 0:
            s.put(f"H{r}", "saving given back to the client", "note")
            co.odd(name, "VOs", f"F{r}", "A negative variation. Work was left out and the saving goes to the client")
        if status == "Approved":
            out[job]["codes"][code] = out[job]["codes"].get(code, 0) + value
            out[job]["approved"] += value
        if status == "Pending":
            out[job]["pending"] += value
    end = 3 + len(work)
    s.row(f"D{end + 2}", ["Job", "Approved", "Pending"], "h")
    for r, job in enumerate(JOBS, end + 3):
        s.put(f"D{r}", job)
        for c, status in (("E", "Approved"), ("F", "Pending")):
            s.f(f"{c}{r}", f"=SUMIFS($F$4:$F${end},$B$4:$B${end},$D{r},$E$4:$E${end},{c}${end + 2})", s.where("F", range(4, end + 1), B=job, E=status), "m")
    return out


def job_file(co, name, job, orders):
    title, contract, size = JOBS[job]
    rng, book = co.rng(name), Book(co, name)
    s = book.sheet("Summary", [8, 24, 13, 12, 13, 13, 13, 14, 13, 44])
    g = book.sheet("Cost ledger", [12, 8, 26, 16, 12, 36])
    g.put("A1", f"{job} cost ledger, to 31 October 2025", "title")
    g.row("A3", ["Date", "Code", "Supplier", "Reference", "Amount", "Note"], "h")
    names = {"1000": ["Site cabins", "Skip Hire Depot", "Temporary fencing"], "4100": ["Ashgrove Windows"], "2200": ["Readymix Depot", "Steel Stockist"], "6200": ["Decorators"], "7000": ["Paving Yard", "Kerb supplies"]}
    names.update({code: [who, "Builders merchant"] for who, code in SUBBIES})
    budgets = dict(zip([c for c, _ in CODES], [round(size * x, -2) for x in (118000, 96000, 142000, 88000, 74000, 61000, 97000, 83000, 46000, 19000, 57000)]))
    lines = []
    for i, (code, _) in enumerate(CODES):
        n = rng.randint(4, 8)
        for k in range(n):
            lines.append([D(2025, 3 + min(7, i // 2 + rng.randint(0, 4)), rng.randint(1, 28)), code, rng.choice(names[code]), f"INV{rng.randint(10000, 99999)}", round(budgets[code] * rng.uniform(.6, .95) / n, 2), None])
    lines.sort(key=lambda x: (x[0], x[1]))
    if job == "J2417":
        lines.insert(33, [lines[32][0], "2200", "Steel Stockist", "CR0412", -2860.0, "contra charge - wrong bar sizes returned"])
    codes = [c for c, _ in CODES]
    for r, (day, code, who, ref, amount, note) in enumerate(lines, 4):
        if job == "J2417" and code == "3200" and "C1" not in co.planted:
            code = co.bad("C1", "3300", code)
            co.plant("C1", [(name, "Cost ledger", f"B{r}")], "Coded to 3300, which is not a code on this job (roofing is 3200). The cost is in the ledger but in no line of the summary", "maybe")
        g.put(f"A{r}", day, "d")
        g.row(f"B{r}", [code, who, ref])
        g.put(f"E{r}", amount, "m")
        if note:
            g.put(f"F{r}", note, "note")
            co.odd(name, "Cost ledger", f"E{r}", "A negative cost. The supplier credited returned steel, as the note says")
    last = 3 + len(lines)
    g.put(f"D{last + 2}", "Total", "b")
    g.f(f"E{last + 2}", f"=SUM(E4:E{last})", g.add(f"E4:E{last}"), "tm")
    s.ws.merge_range("A1:I1", "")
    s.put("A1", f"{job} - {title}", "title")
    s.put("A2", "Cost report at 31 October 2025. 'Still to spend' is the quantity surveyor's estimate.", "note")
    s.row("A4", ["Code", "Element", "Budget", "Variations", "Revised budget", "Cost to date", "Still to spend", "Forecast final", "Over / (under)", "Comment"], "h")
    r = 5
    for code, element in CODES:
        s.row(f"A{r}", [code, element])
        s.put(f"C{r}", budgets[code], "m0")
        s.put(f"D{r}", orders["codes"].get(code, 0), "m0")
        s.f(f"E{r}", f"=C{r}+D{r}", s[f"C{r}"] + s[f"D{r}"], "m0")
        s.f(f"F{r}", f"=SUMIF('Cost ledger'!B:B,A{r},'Cost ledger'!E:E)", g.where("E", range(4, last + 1), B=code), "m0")
        true = sum(x[4] for x in lines if x[1] == code)
        s.put(f"G{r}", round(max(0, s[f"E{r}"] * rng.uniform(.96, 1.04) - true), -2) + {("J2417", "6100"): 24000, ("J2421", "5100"): 7800}.get((job, code), 0), "m0")
        final = (f"=F{r}+G{r}", s[f"F{r}"] + s[f"G{r}"])
        if (job, code) == ("J2421", "5100"):
            wrong = co.bad("C2", s[f"C{r}"], None)
            co.plant("C2", [(name, "Summary", f"H{r}")], "The forecast is typed over with the budget figure, so the line shows on budget whatever is spent", "found")
            s.put(f"H{r}", wrong, "m0") if wrong else s.f(f"H{r}", *final, "m0")
        else:
            s.f(f"H{r}", *final, "m0")
        s.f(f"I{r}", f"=H{r}-E{r}", s[f"H{r}"] - s[f"E{r}"], "m0")
        if (job, code) == ("J2417", "6100"):
            s.put(f"J{r}", "over: school asked for evening working, being recharged in December", "note")
            co.odd(name, "Summary", f"I{r}", "Plastering is forecast more than half over budget. The reason is given in the comment and it will be recharged")
        r += 1
    if job == "J2421":
        s.row(f"A{r}", ["8000", "Contingency - released"])
        s.put(f"C{r}", co.bad("C12", 25000, 0), "m0")
        s.put(f"D{r}", 0, "m0")
        s.f(f"E{r}", f"=C{r}+D{r}", s[f"C{r}"], "m0")
        s.f(f"F{r}", f"=SUMIF('Cost ledger'!B:B,A{r},'Cost ledger'!E:E)", 0, "m0")
        s.put(f"G{r}", 0, "m0")
        s.f(f"H{r}", f"=F{r}+G{r}", 0, "m0")
        s.f(f"I{r}", f"=H{r}-E{r}", -s[f"E{r}"], "m0")
        s.ws.set_row(r - 1, None, None, {"hidden": True})
        co.plant("C12", [(name, "Summary", f"C{r}")], "A hidden row still holds a 25,000 contingency that was released. The total budget includes it and nobody can see why the lines do not add up", "missed")
        r += 1
    s.put(f"B{r}", "Total", "b")
    for c in "CDEFGHI":
        s.f(f"{c}{r}", f"=SUM({c}5:{c}{r - 1})", s.add(f"{c}5:{c}{r - 1}"), "tm0")
    approved = orders["approved"]
    if job == "J2417":
        approved = co.bad("C3", approved + orders["pending"], approved)
        co.plant("C3", [(name, "Summary", f"C{r + 3}")], f"Approved variations includes VO-07 (16,300), which is still pending in the variations log. The Variations column above has the right total", "maybe")
    s.put(f"B{r + 2}", "Contract sum")
    s.put(f"C{r + 2}", contract, "m0")
    s.put(f"B{r + 3}", "Approved variations")
    s.put(f"C{r + 3}", approved, "m0")
    s.put(f"B{r + 4}", "Final account", "b")
    s.f(f"C{r + 4}", f"=C{r + 2}+C{r + 3}", contract + approved, "tm0")
    s.put(f"B{r + 5}", "Forecast cost")
    s.f(f"C{r + 5}", f"=H{r}", s[f"H{r}"], "m0")
    s.put(f"B{r + 6}", "Forecast profit", "b")
    s.f(f"C{r + 6}", f"=C{r + 4}-C{r + 5}", s[f"C{r + 4}"] - s[f"C{r + 5}"], "tm0")
    s.put(f"B{r + 7}", "Profit %")
    s.f(f"C{r + 7}", f"=C{r + 6}/C{r + 4}", s[f"C{r + 6}"] / s[f"C{r + 4}"], "p")


def subcontract_file(co, name):
    rng, book = co.rng(name), Book(co, name)
    s = book.sheet("Register", [12, 26, 8, 6, 13, 13, 13, 12, 12, 13, 12, 34])
    s.put("A1", "Subcontractor applications for payment", "title")
    s.put("A2", "Gross to date comes from their application. Previous is the gross on the application before.", "note")
    s.put("J1", "Retention", "b")
    s.put("K1", .05, "p")
    s.put("J2", "CIS tax", "b")
    s.put("K2", .2, "p")
    s.row("A4", ["Date", "Subcontractor", "Job", "App", "Gross to date", "Previous", "This time", "Retention", "CIS", "To pay", "Paid", "Notes"], "h")
    r = 5
    for who, code in SUBBIES:
        gross, before, older = 0, 0, 0
        for app in range(1, rng.randint(4, 5) + 1):
            older, before = before, gross
            gross = round(gross + rng.uniform(6000, 19000), 2)
            half = who == "Greaves Holt Groundworks" and app == 4
            s.put(f"A{r}", D(2025, 4 + app + SUBBIES.index((who, code)) % 3, 25), "d")
            s.row(f"B{r}", [who, "J2417", app])
            s.put(f"E{r}", gross, "m")
            previous = before
            if who == "Volterra Electrical" and app == 4:
                previous = co.bad("C6", older, before)
                co.plant("C6", [(name, "Register", f"F{r}")], "Previous is the figure from application 2, not application 3, so the work in application 3 is paid a second time", "maybe")
            s.put(f"F{r}", previous, "m")
            s.f(f"G{r}", f"=E{r}-F{r}", gross - previous, "m")
            rate = (f"=G{r}*$K$1", s[f"G{r}"] * .05)
            if half:
                rate = (f"=G{r}*0.025", s[f"G{r}"] * .025)
                s.put(f"L{r}", "practical completion certified, retention halved to 2.5%", "note")
                co.odd(name, "Register", f"H{r}", "2.5% written into the formula where others use 5%. Retention is halved after practical completion, as the note says")
            if who == "Pell & Sons Brickwork" and app == 3:
                rate = co.bad("C4", (f"=G{r}*0.03", s[f"G{r}"] * .03), rate)
                co.plant("C4", [(name, "Register", f"H{r}")], "Retention at 3% written into the formula. The rate is 5% and there is no note", "found")
            s.f(f"H{r}", *rate, "m")
            tax = (f"=(G{r}-H{r})*$K$2", (s[f"G{r}"] - s[f"H{r}"]) * .2)
            if who == "Corrie Plumbing" and app == 2:
                tax = co.bad("C5", (f"=(G{r}-H{r})*K3", 0), tax)
                co.plant("C5", [(name, "Register", f"I{r}")], "The tax rate reference slipped down to the empty cell K3, so no tax is taken off", "found")
            s.f(f"I{r}", *tax, "m")
            s.f(f"J{r}", f"=G{r}-H{r}-I{r}", s[f"G{r}"] - s[f"H{r}"] - s[f"I{r}"], "m")
            if s[f"A{r}"] < D(2025, 10, 1):
                s.put(f"K{r}", s[f"A{r}"] + dt.timedelta(30), "d")
            r += 1
    last = r - 1
    s.put(f"B{r + 1}", "Total", "b")
    for c in "GHIJ":
        s.f(f"{c}{r + 1}", f"=SUM({c}5:{c}{last})", s.add(f"{c}5:{c}{last}"), "tm")
    t = book.sheet("Retentions", [28, 13, 13, 13, 30])
    t.put("A1", "Retention held", "title")
    t.row("A3", ["Subcontractor", "Held", "Released", "Balance", "Notes"], "h")
    for r, (who, _) in enumerate(SUBBIES, 4):
        t.put(f"A{r}", who)
        t.f(f"B{r}", f"=SUMIF(Register!$B$5:$B${last},A{r},Register!$H$5:$H${last})", s.where("H", range(5, last + 1), B=who), "m")
        t.put(f"C{r}", 1000 if r == 4 else 0, "m")
        t.f(f"D{r}", f"=B{r}-C{r}", t[f"B{r}"] - t[f"C{r}"], "m")
    t.put("E4", "part release on completion", "note")
    end = 3 + len(SUBBIES)
    t.put(f"A{end + 1}", "Total", "b")
    for c in "BCD":
        t.f(f"{c}{end + 1}", f"=SUM({c}4:{c}{end})", t.add(f"{c}4:{c}{end}"), "tm")


def cash_file(co, name, start, opening):
    book, months, cols, late = Book(co, name), [start], "CDEFGH", start.month == 11
    while len(months) < 6:
        months.append(next_month(months[-1]))
    s = book.sheet("Cash flow", [5, 30, *[12] * 6, 40])
    s.put("A1", "Dunmarrow Construction - cash flow forecast", "title")
    s.put("A2", f"Prepared {start:%B %Y}. Money out is typed as minus. Whole pounds.", "note")
    for c, month in zip(cols, months):
        s.put(f"{c}4", month, "mon")
    def by(values):
        return [values[(m.year, m.month)] for m in months]
    keys = [(2025, 10), (2025, 11), (2025, 12), (2026, 1), (2026, 2), (2026, 3), (2026, 4)]
    plan = {"J2417 valuations": [112000, 126500, 118000, 0, 131000, 96000, 74000], "J2421 valuations": [58000, 61000, 66000, 0, 57500, 49000, 41000], "Small works": [14200, 12800, 9500, 4000, 11800, 13400, 14000],
            "Retention release": [0, 0, 0, 0, 0, 18500, 0], "Wages": [-41800, -42300, -58900, -40200, -42300, -42300, -43100], "Subcontractors": [-72500, -81000, -69000, -22000, -78500, -61000, -47000],
            "Materials": [-38600, -36400, -31000, -9500, -35200, -29800, -24500], "Plant hire": [-8200, -7900, -6100, -2400, -7600, -7100, -5900], "Overheads": [-15400, -15400, -15400, -15400, -15400, -15900, -15900],
            "VAT payment": [0, -21600, 0, 0, -19800, 0, 0], "Loan repayment": [-3250] * 7}
    s.put("B5", "Opening bank balance", "b")
    s.put("A6", "Money in", "band")
    s.put("A12", "Money out", "band")
    r = 7
    for line, values in plan.items():
        if line == "Wages":
            r = 13
        s.put(f"B{r}", line)
        for c, value, month in zip(cols, by(dict(zip(keys, values))), months):
            if late and line == "VAT payment" and month.month == 2:
                value = co.bad("C10", -value, value)
                co.plant("C10", [(name, "Cash flow", f"{c}{r}")], "The February VAT payment is typed as a plus, so it raises the bank balance instead of lowering it. October's forecast has it as minus", "found")
            if late and line == "Retention release" and value:
                value = co.bad("C11", value / 1000, value)
                co.plant("C11", [(name, "Cash flow", f"{c}{r}")], "Typed in thousands (18.5) in a sheet of whole pounds. October's forecast has 18,500", "maybe")
            s.put(f"{c}{r}", value, "m0")
        r += 1
    s.put("I7", "January: site shut, no valuation", "note")
    s.put("I13", "December: two pay runs before the break", "note")
    for label, row in (("Total in", 11), ("Total out", 20), ("Net movement", 21), ("Closing bank balance", 22)):
        s.put(f"B{row}", label, "b")
    for i, c in enumerate(cols):
        if i == 0:
            s.put("C5", opening, "m0")
        else:
            before = cols[i - 1]
            right = s[f"{before}22"]
            wrong = 171350 if late and months[i].month == 1 else None
            if wrong:
                co.plant("C9", [(name, "Cash flow", f"{c}5")], "January's opening balance is typed in, left over from an earlier version. It should be December's closing balance", "found")
                wrong = co.bad("C9", wrong, None)
            s.put(f"{c}5", wrong, "m0") if wrong else s.f(f"{c}5", f"={before}22", right, "m0")
        s.f(f"{c}11", f"=SUM({c}7:{c}10)", s.add(f"{c}7:{c}10"), "tm0")
        s.f(f"{c}20", f"=SUM({c}13:{c}19)", s.add(f"{c}13:{c}19"), "tm0")
        s.f(f"{c}21", f"={c}11+{c}20", s[f"{c}11"] + s[f"{c}20"], "m0")
        s.f(f"{c}22", f"={c}5+{c}21", s[f"{c}5"] + s[f"{c}21"], "tm0")
    if late:
        co.odd(name, "Cash flow", "E7:E8", "No income from either job in January. The sites are shut over the break, as the note says")
        co.odd(name, "Cash flow", "D13", "December wages 40% higher than other months. Two pay runs fall in December, as the note says")


def plant_file(co, name):
    rng, book = co.rng(name), Book(co, name)
    s = book.sheet("Hires", [22, 18, 8, 12, 12, 7, 12, 12, 34])
    s.put("A1", "Plant on hire 2025", "title")
    s.put("A2", "Weekly rates. Cost = days / 7 x weekly rate", "note")
    s.row("A4", ["Item", "Hire company", "Job", "On hire", "Off hire", "Days", "Weekly rate", "Cost", "Notes"], "h")
    items = [("13t excavator", 685), ("Telehandler", 540), ("Dumper 3t", 195), ("Scaffold tower", 88), ("Roller", 210), ("Diesel generator", 165), ("Cherry picker", 420), ("Water pump", 62), ("Floor saw", 145), ("Lighting tower", 110)]
    day = D(2025, 3, 3)
    for r in range(5, 31):
        item, rate = items[(r * 3) % 10]
        day += dt.timedelta(rng.randint(3, 13))
        off, note = day + dt.timedelta(rng.randint(4, 45)), None
        if r == 11:
            rate, note, item = 0, "our own machine, no hire charge", "Telehandler (ours)"
            co.odd(name, "Hires", f"G{r}", "A weekly rate of zero. It is the company's own machine, as the note says")
        s.row(f"A{r}", [item, rng.choice(["Hartlow Plant", "Severn Lift Hire", "Quarry Lane Tools"]) if rate else "-", rng.choice(list(JOBS))])
        if r == 19:
            day, off = D(2025, 8, 21), D(2025, 9, 5)
            off = co.bad("C7", D(2025, 5, 9), off)
            co.plant("C7", [(name, "Hires", f"E{r}")], "Off hire date typed month first: 9 May instead of 5 September, before the hire began. Days and cost come out negative", "found")
        s.put(f"D{r}", day, "d")
        s.put(f"E{r}", off, "d")
        s.f(f"F{r}", f"=E{r}-D{r}", (off - day).days)
        s.put(f"G{r}", rate, "m")
        cost = (f"=F{r}/7*G{r}", s[f"F{r}"] / 7 * rate)
        if r == 24:
            cost = co.bad("C8", (f"=F{r}*G{r}", s[f"F{r}"] * rate), cost)
            co.plant("C8", [(name, "Hires", f"H{r}")], "The weekly rate is charged for every day, so the cost is seven times too high", "found")
        s.f(f"H{r}", *cost, "m")
        if note:
            s.put(f"I{r}", note, "note")
    s.put("A32", "Total", "b")
    s.f("H32", "=SUM(H5:H30)", s.add("H5:H30"), "tm")
    t = book.sheet("By job", [10, 13])
    t.row("A1", ["Job", "Plant cost"], "h")
    for r, job in enumerate(JOBS, 2):
        t.put(f"A{r}", job)
        t.f(f"B{r}", f"=SUMIF(Hires!C:C,A{r},Hires!H:H)", s.where("H", range(5, 31), C=job), "m")
    t.put("A4", "Total", "b")
    t.f("B4", "=SUM(B2:B3)", t.add("B2:B3"), "tm")


# ---------------------------------------------------------------- early-stage software startup

TEAM = [("Adaeze Quill", "Founders", "CEO", D(2025, 1, 1), 0), ("Marek Osten", "Founders", "CTO", D(2025, 1, 1), 96000), ("Tilde Rask", "Engineering", "Backend", D(2025, 2, 1), 148000),
        ("Jory Penhale", "Engineering", "Frontend", D(2025, 4, 1), 139000), ("Suri Vantage", "Engineering", "Data", D(2025, 9, 1), 152000), ("Open role", "Engineering", "Platform engineer", "Mar 2026", 158000),
        ("Open role", "Engineering", "Mobile engineer", D(2026, 5, 1), 144000), ("Colm Abery", "Sales", "Account executive", D(2025, 6, 1), 92000), ("Open role", "Sales", "Account executive", D(2026, 2, 1), 92000),
        ("Nadira Holt", "Marketing", "Growth lead", D(2025, 8, 1), 118000), ("Open role", "Marketing", "Content", D(2026, 6, 1), 81000), ("Bexley Orr", "Operations", "Office and people", D(2025, 5, 1), 74000),
        ("Open role", "Sales", "Customer success", D(2026, 4, 1), 78000)]
DEPARTMENTS = ["Founders", "Engineering", "Sales", "Marketing", "Operations"]
YEAR = "BCDEFGHIJKLM"


def startup(co):
    payroll = headcount_file(co, "Headcount plan 2026.xlsx")
    model_file(co, "Tessaloop model v7 FINAL (2).xlsx", payroll)
    ytd, results = None, {}
    for name, month in (("Actuals Jul-25.xlsx", 7), ("Actuals Aug-25.xlsx", 8), ("actuals_sep25_v2.xlsx", 9)):
        ytd, results[month] = actuals_file(co, name, month, ytd)
    cap_file(co, "Cap table post-seed.xlsx")
    investor_file(co, "Investor update Q3 metrics.xlsx", results)


def headcount_file(co, name):
    s = Book(co, name).sheet("Plan", [16, 13, 20, 11, 11, *[10] * 12, 11, 34])
    cols = [xl_col_to_name(i) for i in range(5, 17)]
    s.put("A1", "Headcount plan 2026", "title")
    s.put("A2", "On-cost (tax, benefits)", "b")
    s.put("D2", .18, "p")
    s.row("A4", ["Name", "Team", "Role", "Start", "Salary"], "h")
    months = [D(2026, m, 1) for m in range(1, 13)]
    for c, m in zip(cols, months):
        s.put(f"{c}4", m, "mon")
    s.put("R4", "Year", "h")
    s.put("S4", "Notes", "h")
    for r, (who, team, role, start, salary) in enumerate(TEAM, 5):
        s.row(f"A{r}", [who, team, role])
        if isinstance(start, str):
            start = co.bad("S5", start, D(2026, 3, 1))
            co.plant("S5", [(name, "Plan", f"D{r}")], "The start date is text, not a date. Excel treats text as later than any date, so this engineer never starts and costs nothing all year", "maybe")
        s.put(f"D{r}", start, "d2")
        s.put(f"E{r}", salary, "m0")
        if salary == 0:
            s.put(f"S{r}", "no salary until the next round", "note")
            co.odd(name, "Plan", f"E{r}", "A salary of zero. The founder is unpaid until the next round, as the note says")
        for c, m in zip(cols, months):
            cost = salary / 12 * 1.18 if isinstance(start, D) and start <= m else 0
            s.f(f"{c}{r}", f"=IF($D{r}<={c}$4,$E{r}/12*(1+$D$2),0)", cost, "m0")
        s.f(f"R{r}", f"=SUM(F{r}:Q{r})", s.add(f"F{r}:Q{r}"), "m0")
    last = 4 + len(TEAM)
    s.put(f"S{last}", "added after board call", "note")
    s.put(f"A{last + 1}", "Total payroll", "b")
    for c in cols + ["R"]:
        area = co.bad("S4", f"{c}5:{c}{last - 1}", f"{c}5:{c}{last}")
        s.f(f"{c}{last + 1}", f"=SUM({area})", s.add(area), "tm0")
    co.plant("S4", [(name, "Plan", f"F{last + 1}:R{last + 1}")], "The last hire was added under the list and the total row was not stretched to include it. The table by team does include it", "found")
    top = last + 4
    s.put(f"A{top - 1}", "By team (goes into the model)", "b")
    out = {}
    for r, team in enumerate(DEPARTMENTS, top):
        s.put(f"A{r}", team)
        for c in cols:
            s.f(f"{c}{r}", f"=SUMIF($B$5:$B${last},$A{r},{c}$5:{c}${last})", s.where(c, range(5, last + 1), B=team), "m0")
        out[team] = [round(s[f"{c}{r}"]) for c in cols]
    return out


def model_file(co, name, payroll):
    book = Book(co, name)
    a = book.sheet("Assumptions", [36, 13, 60])
    a.put("A1", "Tessaloop - operating model 2026 (USD)", "title")
    a.put("A2", "Yellow cells are inputs. Change them here and nowhere else.", "note")
    a.row("A3", ["Assumption", "Value", "Basis"], "h")
    inputs = [("Customers at 31 December 2025", 186, "m0", "billing system"), ("New customers in January", 14, "m0", "average of Q4"), ("Growth in new customers, per month", .06, "p", "was 10% in v6, lowered after the board meeting"),
              ("Customers lost per month", .018, "p", "last six months"), ("Price per customer per month", 240, "m0", "current list"), ("Price rise from July", .05, "p", "agreed, announced to customers in April"),
              ("Hosting cost per customer", 84, "m0", "per year, from the cloud bill"), ("Payment fees, % of revenue", .029, "p", ""), ("Marketing spend per new customer", 900, "m0", "Q3 actual"),
              ("Office and admin per month", 9500, "m0", ""), ("Cash at 31 December 2025", 2150000, "m0", "forecast"), ("Equipment per month", 1800, "m0", "")]
    for r, (label, value, fmt, basis) in enumerate(inputs, 4):
        a.row(f"A{r}", [label, value, basis], [None, fmt, "note"])
    grow, lost, price, rise, hosting, fees, cac, admin, cash, kit = (a[f"B{r}"] for r in range(6, 16))
    v = book.sheet("Revenue", [26, *[11] * 12])
    p = book.sheet("P&L", [26, *[11] * 13])
    k = book.sheet("Cash", [26, *[11] * 12])
    for sheet, title in ((v, "Customers and revenue"), (p, "Profit and loss"), (k, "Cash")):
        sheet.put("A1", title, "title")
        for i, c in enumerate(YEAR):
            sheet.put(f"{c}3", D(2026, i + 1, 1), "mon")
    for r, label in enumerate(["Customers at start", "New", "Lost", "Customers at end", "Price", "Revenue"], 4):
        v.put(f"A{r}", label)
    for i, c in enumerate(YEAR):
        b = YEAR[i - 1]
        if i == 0:
            v.f("B4", "=Assumptions!B4", a["B4"], "m0")
            v.f("B5", "=Assumptions!B5", a["B5"], "m0")
            v.f("B8", "=Assumptions!B8", price, "m")
        else:
            v.f(f"{c}4", f"={b}7", v[f"{b}7"], "m0")
            new = (f"={b}5*(1+Assumptions!$B$6)", v[f"{b}5"] * (1 + grow))
            if i == 5:
                new = co.bad("S1", (f"={b}5*1.1", v[f"{b}5"] * 1.1), new)
                co.plant("S1", [(name, "Revenue", f"{c}5")], "June growth is written into the formula as 10%, the rate from the old version. The assumption is now 6%", "found")
            v.f(f"{c}5", *new, "m0")
            if i == 6:
                v.f(f"{c}8", f"={b}8*(1+Assumptions!$B$9)", v[f"{b}8"] * (1 + rise), "m")
                co.odd(name, "Revenue", f"{c}8", "July's price formula differs from its neighbours. The agreed price rise starts that month")
            else:
                v.f(f"{c}8", f"={b}8", v[f"{b}8"], "m")
        v.f(f"{c}6", f"={c}4*Assumptions!$B$7", v[f"{c}4"] * lost, "m0")
        v.f(f"{c}7", f"={c}4+{c}5-{c}6", v[f"{c}4"] + v[f"{c}5"] - v[f"{c}6"], "m0")
        v.f(f"{c}9", f"={c}7*{c}8", v[f"{c}7"] * v[f"{c}8"], "tm0")
    labels = {4: "Revenue", 5: "Hosting", 6: "Payment fees", 7: "Gross profit", 8: "Gross margin", 10: "Payroll (from headcount plan)", 11: "Founders", 12: "Engineering", 13: "Sales", 14: "Marketing", 15: "Operations",
              16: "Marketing spend", 17: "Office and admin", 18: "Total running costs", 20: "EBITDA"}
    for r, label in labels.items():
        p.put(f"A{r}", label, "b" if r in (7, 10, 18, 20) else None)
    p.put("N3", "Year", "h")
    for i, c in enumerate(YEAR):
        revenue = (f"=Revenue!{c}9", v[f"{c}9"])
        if i == 9:
            after = YEAR[i + 1]
            revenue = co.bad("S12", (f"=Revenue!{after}9", v[f"{after}9"]), revenue)
            co.plant("S12", [(name, "P&L", f"{c}4")], "October picks up November's revenue. The link is one column out", "found")
        p.f(f"{c}4", *revenue, "m0")
        year, monthly = (f"=Revenue!{c}7*Assumptions!$B$10", v[f"{c}7"] * hosting), (f"=Revenue!{c}7*Assumptions!$B$10/12", v[f"{c}7"] * hosting / 12)
        p.f(f"{c}5", *co.bad("S3", year, monthly), "m0")
        p.f(f"{c}6", f"={c}4*Assumptions!$B$11", p[f"{c}4"] * fees, "m0")
        p.f(f"{c}7", f"={c}4-{c}5-{c}6", p[f"{c}4"] - p[f"{c}5"] - p[f"{c}6"], "tm0")
        p.f(f"{c}8", f"={c}7/{c}4", p[f"{c}7"] / p[f"{c}4"], "p")
        for r, team in enumerate(DEPARTMENTS, 11):
            p.put(f"{c}{r}", payroll[team][i], "m0")
        p.f(f"{c}16", f"=Revenue!{c}5*Assumptions!$B$12", v[f"{c}5"] * cac, "m0")
        p.f(f"{c}17", "=Assumptions!$B$13", admin, "m0")
        p.f(f"{c}18", f"=SUM({c}11:{c}17)", p.add(f"{c}11:{c}17"), "tm0")
        p.f(f"{c}20", f"={c}7-{c}18", p[f"{c}7"] - p[f"{c}18"], "tm0")
        k.f(f"{c}4", *(("=Assumptions!B14", cash) if i == 0 else (f"={YEAR[i - 1]}7", k[f"{YEAR[i - 1]}7"])), "m0")
        k.f(f"{c}5", f"='P&L'!{c}20", p[f"{c}20"], "m0")
        k.f(f"{c}6", "=-Assumptions!$B$15", -kit, "m0")
        k.f(f"{c}7", f"=SUM({c}4:{c}6)", k.add(f"{c}4:{c}6"), "tm0")
    co.plant("S3", [(name, "P&L", "B5:M5")], "Hosting cost per customer is per year, as the Basis column says, but the model charges the full amount every month. Every month is wrong in the same way, so nothing looks out of line", "missed")
    for r in (4, 5, 6, 7, *range(11, 19), 20):
        p.f(f"N{r}", f"=SUM(B{r}:M{r})", p.add(f"B{r}:M{r}"), "tm0")
    for r, label in enumerate(["Opening", "EBITDA", "Equipment", "Closing"], 4):
        k.put(f"A{r}", label)
    k.put("A9", "Lowest balance in the year", "b")
    k.f("B9", "=MIN(B7:M7)", min(k[f"{c}7"] for c in YEAR), "tm0")


BUDGET = {"Subscriptions": 40500, "Services": 4000, "Hosting": 1200, "Payment fees": 1250, "Engineering payroll": 52500, "Sales payroll": 9100, "Admin payroll": 15200,
          "Marketing": 13000, "Software and tools": 4200, "Rent": 6200, "Legal and accounting": 3500, "Travel": 1800}


def actuals_file(co, name, month, before):
    rng, book = co.rng(name), Book(co, name)
    s = book.sheet("P&L", [26, 12, 12, 12, 13, 13, 30])
    g = book.sheet("GL", [12, 22, 42, 12])
    b = book.sheet("Budget", [24, 12])
    b.row("A1", ["Account", "Monthly"], "h")
    for r, (account, value) in enumerate(BUDGET.items(), 2):
        b.put(f"A{r}", account)
        b.put(f"B{r}", value, "m0")
    lines, end = [], month_end(2025, month)
    actual = {**BUDGET, "Subscriptions": {7: 38640, 8: 40320, 9: 42480}[month]}
    tools = co.bad("S13", "Software & tools", "Software and tools") if month == 9 else "Software and tools"
    words = {"Subscriptions": "customer billing batch", "Services": "onboarding fee", "Hosting": "cloud invoice", "Payment fees": "card fees", "Marketing": "ads", "Software and tools": "licences", "Rent": "office",
             "Legal and accounting": "bookkeeper", "Travel": "expenses"}
    for account, value in actual.items():
        n = {"Subscriptions": 4, "Marketing": 5, "Software and tools": 6, "Travel": 3, "Services": 2, "Hosting": 2}.get(account, 1)
        value = value if account == "Subscriptions" or "payroll" in account or account == "Rent" else value * rng.uniform(.85, 1.2)
        for i in range(n):
            lines.append([D(2025, month, rng.randint(1, end.day)), tools if account == "Software and tools" else account, f"{words.get(account, 'monthly payroll')} {i + 1 if n > 1 else ''}".strip(), round(value / n, 2)])
    if month == 8:
        lines.append([D(2025, 8, 14), "Hosting", "credit for the outage on 2 August", -180.0])
        lines.append([D(2025, 8, 29), "Subscriptions", "annual plan paid up front, one customer", 11520.0])
    lines.sort(key=lambda x: (x[0], x[1], x[2]))
    g.put("A1", f"Ledger export {D(2025, month, 1):%b %Y}. Money in and costs are both positive.", "note")
    g.row("A3", ["Date", "Account", "Description", "Amount"], "h")
    for r, (day, account, text, amount) in enumerate(lines, 4):
        if month == 9 and account == "Hosting" and "S8" not in co.planted:
            amount = co.bad("S8", -amount, amount)
            co.plant("S8", [(name, "GL", f"D{r}")], "A normal cloud invoice entered as a minus, so it lowers hosting cost instead of raising it", "maybe")
        if amount < 0 and "outage" in text:
            co.odd(name, "GL", f"D{r}", "A negative hosting cost. It is a credit from the supplier, as the description says")
        if "annual" in text:
            co.odd(name, "GL", f"D{r}", "Lifts August subscriptions well above July and September. One customer paid a year up front, as the description says")
        g.put(f"A{r}", day, "d")
        g.row(f"B{r}", [account, text])
        g.put(f"D{r}", amount, "m")
    last = 3 + len(lines)
    s.put("A1", f"Tessaloop - actuals {D(2025, month, 1):%B %Y}", "title")
    s.row("A3", ["USD", "Actual", "Budget", "Difference", f"To {D(2025, month - 1, 1):%b}", f"Year to {D(2025, month, 1):%b}", "Notes"], "h")
    layout = [(4, "Subscriptions"), (5, "Services"), (6, "=4:5", "Revenue"), (8, "Hosting"), (9, "Payment fees"), (10, "=8:9", "Cost of sales"), (11, "=6-10", "Gross profit"),
              (13, "Engineering payroll"), (14, "Sales payroll"), (15, "Admin payroll"), (16, "=13:15", "Payroll"), (17, "Marketing"), (18, tools), (19, "Rent"), (20, "Legal and accounting"), (21, "Travel"),
              (22, "=16:21", "Running costs"), (24, "=11-22", "EBITDA")]
    ytd = {}
    for r, label, *total in layout:
        s.put(f"A{r}", total[0] if total else label, "b" if total else None)
        for c in "BCEF":
            if c == "F":
                s.f(f"F{r}", f"=E{r}+B{r}", s[f"E{r}"] + s[f"B{r}"], "tm0" if total else "m0")
            elif total and ":" in label:
                x, y = label[1:].split(":")
                if r == 22 and month == 8 and c in "BC":
                    x = co.bad("S11", "13", "16")
                    co.plant("S11", [(name, "P&L", "B22:C22")], "Running costs add the three payroll lines and the payroll subtotal, so payroll is counted twice", "maybe")
                s.f(f"{c}{r}", f"=SUM({c}{x}:{c}{y})", s.add(f"{c}{x}:{c}{y}"), "tm0")
            elif total:
                x, y = label[1:].split("-")
                s.f(f"{c}{r}", f"={c}{x}-{c}{y}", s[f"{c}{x}"] - s[f"{c}{y}"], "tm0")
            elif c == "B":
                s.f(f"B{r}", f"=SUMIF(GL!$B$4:$B$80,A{r},GL!$D$4:$D$80)", g.where("D", range(4, last + 1), B=label), "m0")
            elif c == "C":
                s.f(f"C{r}", f"=IFERROR(VLOOKUP(A{r},Budget!$A$2:$B$13,2,FALSE),0)", BUDGET.get(label, 0), "m0")
            else:
                key = "Software and tools" if label == tools else label
                value = round(before[key], 2) if before else round(BUDGET[key] * 6 * rng.uniform(.8, .97), 2)
                if month == 9 and label == "Subscriptions":
                    value = co.bad("S9", round(value - 11520, 2), value)
                    co.plant("S9", [(name, "P&L", "E4")], "The year to August was copied before the 11,520 annual plan was booked. August's own file shows the higher figure", "maybe")
                s.put(f"E{r}", value, "m0")
        s.f(f"D{r}", f"=B{r}-C{r}", s[f"B{r}"] - s[f"C{r}"], "tm0" if total else "m0")
        if not total:
            ytd["Software and tools" if label == tools else label] = s[f"F{r}"]
        if label == tools and month == 9:
            co.plant("S13", [(name, "P&L", "A18")], "The label changed to 'Software & tools' but the budget sheet still says 'Software and tools'. IFERROR hides the failed lookup and shows a budget of 0", "maybe")
    return ytd, {"mrr": s["B4"] - (11520 if month == 8 else 0), "burn": -s["B24"]}


def cap_file(co, name):
    s = Book(co, name).sheet("Cap table", [40, 14, 13, 13, 12, 13, 11, 14, 44])
    s.put("A1", "Tessaloop, Inc. - ownership after the seed round", "title")
    s.put("A2", "Seed price per share", "b")
    s.put("B2", 1.25, "m")
    s.row("A4", ["Holder", "Class", "Common", "Preferred", "Options", "Total", "Ownership", "Paid in", "Notes"], "h")
    rows = [("Adaeze Quill", "Founder", 4200000, 0, 0), ("Marek Osten", "Founder", 3600000, 0, 0), ("Tilde Rask", "Option holder", 0, 0, 180000), ("Jory Penhale", "Option holder", 0, 0, 120000),
            ("Colm Abery", "Option holder", 0, 0, 60000), ("Option pool", "Pool", 0, 0, None), ("Greyfinch Ventures", "Seed", 0, 1400000, 0), ("Harrow Lane Angels", "Seed", 0, 360000, 0), ("SAFE holders", "SAFE", 0, 0, 0)]
    end = 4 + len(rows)
    for r, (who, kind, common, preferred, options) in enumerate(rows, 5):
        if options is None:
            options = co.bad("S7", 1200000, 840000)
            s.put(f"I{r}", "1,200,000 approved in total, of which 360,000 granted to the people above", "note")
            co.plant("S7", [(name, "Cap table", f"E{r}")], "The pool row has the full approved pool, but 360,000 of it is already listed as options held by the people above. Those options are counted twice", "missed")
        s.row(f"A{r}", [who, kind])
        for c, value in zip("CDE", (common, preferred, options)):
            s.put(f"{c}{r}", value, "m0")
        s.f(f"F{r}", f"=SUM(C{r}:E{r})", s.add(f"C{r}:E{r}"), "m0")
        s.f(f"H{r}", f"=D{r}*$B$2", preferred * 1.25, "m0")
    s.put(f"I{end}", "nothing yet, converts at the next priced round", "note")
    co.odd(name, "Cap table", f"C{end}:G{end}", "A holder with no shares. The SAFEs have not converted yet, as the note says")
    s.put(f"A{end + 1}", "Total", "b")
    for c in "CDEFH":
        s.f(f"{c}{end + 1}", f"=SUM({c}5:{c}{end})", s.add(f"{c}5:{c}{end}"), "tm0")
    t = end + 1
    for r, (who, *_) in enumerate(rows, 5):
        share = (f"=F{r}/$F${t}", s[f"F{r}"] / s[f"F{t}"])
        if who == "Greyfinch Ventures":
            share = co.bad("S6", (f"=F{r}/($C${t}+$D${t})", s[f"F{r}"] / (s[f"C{t}"] + s[f"D{t}"])), share)
            co.plant("S6", [(name, "Cap table", f"G{r}")], "This holder's share is divided by issued shares only, while every other row divides by all shares including options. The column adds up to more than 100%", "found")
        s.f(f"G{r}", *share, "p")
    s.f(f"G{t}", f"=SUM(G5:G{end})", s.add(f"G5:G{end}"), "tp")
    s.put(f"A{t + 2}", "Value of the company after the round", "b")
    s.f(f"F{t + 2}", f"=F{t}*B2", s[f"F{t}"] * 1.25, "m0")


def investor_file(co, name, results):
    s = Book(co, name).sheet("Metrics", [34, 13, 13, 13, 44])
    s.put("A1", "Investor update - third quarter 2025", "title")
    s.put("A2", "Numbers typed from the monthly actuals and the billing system", "note")
    for c, m in zip("BCD", (7, 8, 9)):
        s.put(f"{c}4", D(2025, m, 1), "mon")
        s.put(f"{c}5", results[m]["mrr"], "m0")
        s.put(f"{c}10", round(results[m]["burn"]), "m0")
    s.put("A5", "Monthly recurring revenue")
    s.put("C16", None)
    s.put("E5", "August leaves out the 11,520 paid up front", "note")
    s.put("A6", "Customers at start")
    s.put("A7", "New")
    s.put("A8", "Lost")
    s.put("A9", "Customers at end")
    start = 157
    for c, new, lost in (("B", 9, 5), ("C", 11, 4), ("D", 12, 3)):
        if c == "B":
            s.put("B6", start)
        else:
            s.f(f"{c}6", f"={chr(ord(c) - 1)}9", start)
        s.put(f"{c}7", new)
        s.put(f"{c}8", lost)
        start += new - lost
        s.f(f"{c}9", f"={c}6+{c}7-{c}8", start)
    s.put("A10", "Net burn")
    s.put("A11", "Cash at month end")
    cash = 2520000
    for c in "BCD":
        cash -= s[f"{c}10"]
        s.put(f"{c}11", cash, "m0")
    s.put("A13", "Headlines", "b")
    s.put("A14", "Annual recurring revenue (September)")
    s.f("B14", *co.bad("S2", ("=C5*12", s["C5"] * 12), ("=D5*12", s["D5"] * 12)), "m0")
    co.plant("S2", [(name, "Metrics", "B14")], "Labelled September but points at August's revenue", "missed")
    s.put("A15", "Growth over the quarter")
    s.f("B15", "=D5/B5-1", s["D5"] / s["B5"] - 1, "p")
    s.put("A16", "Runway, months")
    total = s.add("B10:D10")
    s.f("B16", *co.bad("S10", ("=D11/SUM(B10:D10)", s["D11"] / total), ("=D11/AVERAGE(B10:D10)", s["D11"] / total * 3)), "m")
    co.plant("S10", [(name, "Metrics", "B16")], "Cash is divided by the burn of the whole quarter, not by the average month. The answer is in quarters but is labelled months, so runway looks three times too short", "missed")
    s.put("A17", "Revenue per customer (September)")
    s.f("B17", "=D5/D9", s["D5"] / s["D9"], "m")


# ---------------------------------------------------------------- answers

COMPANIES = {"restaurant": restaurant, "agency": agency, "construction": construction, "startup": startup}


def plain(value):
    return value.isoformat() if isinstance(value, D) else round(value, 4) if isinstance(value, float) else value


def differs(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) > 1e-6 * max(1, abs(a), abs(b))
    return a != b


def in_place(key, where):
    """Is this cell one of the planted ones?"""
    for file, sheet, area in where:
        if key[:2] == (file, sheet):
            (r1, c1), (r2, c2) = (xl_cell_to_rowcol(x) for x in (area + ":" + area).split(":")[:2])
            r, c = xl_cell_to_rowcol(key[2])
            if r1 <= r <= r2 and c1 <= c <= c2:
                return True
    return False


def answers(key, build, company):
    """Switch each mistake off in turn. Whatever changes is what the mistake affects."""
    shown, problems = company.every_cell(), []
    for plant, info in company.planted.items():
        fixed = Company(key, off=plant)
        build(fixed)
        true = fixed.close().every_cell()
        cells, affects = [], []
        for cell in {**shown, **true}:
            (now, formula), (then, better) = shown.get(cell, (None, None)), true.get(cell, (None, None))
            if in_place(cell, info["where"]):
                if differs(now, then) or formula != better:
                    entry = {"cell": cell[2], "shows": plain(now), "true_value": plain(then)}
                    if formula != better:
                        entry.update(formula=formula, true_formula=better)
                    cells.append(entry)
            elif differs(now, then):
                affects.append(f"{cell[0]} | {cell[1]}!{cell[2]}: shows {plain(now)}, true {plain(then)}")
        assert cells, f"{plant} changes nothing"
        problems.append({"id": plant, "what_is_wrong": info["what"], "where": [dict(zip(("file", "sheet", "cell"), w)) for w in info["where"]],
                         "cells": cells, "affects": affects, "guess_before_running": info["guess"]})
    return problems


def make():
    out = {"note": "Written by make_industries.py before sheets2data was run on these files. 'affects' lists every other figure that would change if the mistake had never been made, "
                   "including figures people copied from one file to another. guess_before_running is what the author expected sheets2data to do: found, maybe or missed.", "companies": {}}
    for key, build in COMPANIES.items():
        folder = HERE / key
        folder.mkdir(exist_ok=True)
        company = Company(key, folder)
        build(company)
        company.close()
        out["companies"][key] = {"files": list(company.books), "problems": answers(key, build, company), "looks_odd_but_is_fine": company.fine}
        print(f"{key}: {len(company.books)} files, {len(company.planted)} problems, {len(company.fine)} deliberate oddities")
    (HERE / "industries.json").write_text(json.dumps(out, indent=1, ensure_ascii=False) + "\n")


if __name__ == "__main__":
    make()
