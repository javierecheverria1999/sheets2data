"""Each check on a small sheet: it speaks up when something is wrong and stays quiet when it is not."""
import datetime as dt
import re
import sys
from collections import Counter
from pathlib import Path

import pytest
from openpyxl.utils import column_index_from_string

from finsheet import books
from finsheet.books import Book, Sheet
from finsheet.findings import TITLES, WRONG, analyse

sys.path.insert(0, str(Path(__file__).parent.parent / "bench"))
import accuracy  # noqa: E402


def cell(ref):
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    return int(m[2]), column_index_from_string(m[1])


def book(sheets, period="x", series="book"):
    """A workbook in memory. A cell is a value, or (formula, saved value)."""
    b = Book(Path(f"{series}_{period}.xlsx" if period != "x" else f"{series}.xlsx"), series, period, {})
    for name, cells in sheets.items():
        cells = {cell(k): v for k, v in cells.items()}
        b.sheets[name] = Sheet(name, {k: v[1] if isinstance(v, tuple) else v for k, v in cells.items()},
                               {k: v[0] for k, v in cells.items() if isinstance(v, tuple)})
    return b


def found(sheets, kind=None):
    """Findings for one workbook, or for a list of workbooks."""
    folder = books.Folder.__new__(books.Folder)
    folder.series, folder.skipped, folder.path = {}, [], Path(".")
    folder._ready()
    for b in [book(sheets)] if isinstance(sheets, dict) else sheets:
        folder.series.setdefault(b.series, {})[b.period] = b
    got = analyse(folder)[0]
    return [f for f in got if f.kind == kind] if kind else got


def table(head, rows, top=1):
    return {f"{'ABCDEFGHIJ'[c]}{r}": v for r, row in enumerate([head, *rows], top) for c, v in enumerate(row) if v is not None}


def where(f):
    return [c.split("!")[1] for c in f.cells]


def ledger(n=30, **change):
    rows = [[f"INV-{i:03d}", dt.datetime(2025, 1, 1 + i % 28), ["Alta", "Bravo", "Coral"][i % 3], 100.5 + i] for i in range(n)]
    return {**table(["Invoice", "Date", "Supplier", "Amount"], rows), **change}


def test_every_kind_has_a_title():
    assert WRONG <= set(TITLES)


def test_a_clean_ledger_is_left_alone():
    assert found({"Ledger": ledger(), "Summary": {"A1": "Total", "B1": ("=SUM(Ledger!D2:D31)", 3450)}}) == []


def test_number_stored_as_text():
    f, = found({"Ledger": ledger(D7="1,250.00"), "Summary": {"A1": "Spend", "B1": ("=SUM(Ledger!D:D)", 1)}}, "text_number")
    assert where(f) == ["D7"] and "1,250 as text" in f.detail and f.fixes[0][5] == "=1250"
    assert not found({"Ledger": ledger(A7="00617", D7="n/a"), "Summary": {"B1": ("=SUM(Ledger!A2:D31)", 1)}}, "text_number")


def test_list_longer_than_the_formula():
    def total(last):
        return {"Ledger": ledger(), "Summary": {"A1": "Spend", "B1": (f"=SUM(Ledger!D2:D{last})", 1), "A2": "Alta", "B2": (f"=SUMIF(Ledger!C2:C{last},A2,Ledger!D2:D{last})", 1)}}
    f, = found(total(28), "short_range")
    assert "3 rows are left out" in f.detail and set(where(f)) <= {"B1", "B2"}
    assert not found(total(31), "short_range") and not found(total(500), "short_range")
    assert not found(total(12), "short_range")  # reads a part of the list on purpose


def test_running_totals_are_not_short():
    rows = {f"E{r}": (f"=SUM($D$2:D{r})", 1.0) for r in range(2, 32)}
    assert not found({"Ledger": {**ledger(), "E1": "Running", **rows}}, "short_range")


def test_typed_total_that_does_not_add_up():
    rows = [["North", 10, 20, 30, 40], ["South", 1, 2, 3, 4], ["Total", 11, 22, 33, 44]]
    head = ["Region", "Q1", "Q2", "Q3", "Q4"]
    assert not found({"S": table(head, rows, 3)}, "wrong_total")
    rows[2][3] = 35
    f, = found({"S": table(head, rows, 3)}, "wrong_total")
    assert where(f) == ["D6"] and "add up to 33" in f.detail and not f.fixes


def test_typed_totals_with_blank_rows_and_percentages():
    rows = [["Rent", 5, 6, 7, 10], ["Power", 1, 1, 1, 20], [None], ["Tax", 2, 2, 2, 30], ["Total", 8, 9, 10, 12]]
    assert not found({"S": table(["Item", "North", "South", "West", "Change in %"], rows, 3)}, "wrong_total")
    rows[-1][2] = 19
    f, = found({"S": table(["Item", "North", "South", "West", "Change in %"], rows, 3)}, "wrong_total")
    assert where(f) == ["C8"]


def test_check_row():
    def sheet(*values):
        return {"S": {"A5": "Check", **{f"{'BCDEFG'[i]}5": (f"={'BCDEFG'[i]}3-{'BCDEFG'[i]}4", v) for i, v in enumerate(values)}}}
    f, = found(sheet(0, 0, 0, 250, 0), "failed_check")
    assert where(f) == ["E5"]
    assert not found(sheet(0, 0, 0, 0, 0), "failed_check") and not found(sheet(5, 9, 7, 8), "failed_check")


def test_lookup_without_exact_match():
    def look(keys, formula):
        return {"Prices": table(["Code", "Price"], [[k, i] for i, k in enumerate(keys)]), "S": {"A1": "Bolt", "B1": (formula, 1)}}
    f, = found(look(["Nut", "Bolt", "Washer"], "=VLOOKUP(A1,Prices!A2:B4,2)"), "loose_lookup")
    assert where(f) == ["B1"]
    assert not found(look(["Bolt", "Nut", "Washer"], "=VLOOKUP(A1,Prices!A2:B4,2)"), "loose_lookup")
    for exact in ("FALSE", "0", ""):
        assert not found(look(["Nut", "Bolt", "Washer"], f"=VLOOKUP(A1,Prices!A2:B4,2,{exact})"), "loose_lookup")


def test_amount_typed_onto_a_formula():
    line = {f"{c}4": (f"=SUM({c}1:{c}3)", 6) for c in "BCDE"}
    f, = found({"S": {"A4": "Costs", **line, "D4": ("=SUM(D1:D3)+500", 506)}}, "added_number")
    assert where(f) == ["D4"] and "500 added to its formula by hand" in f.detail
    assert not found({"S": {"A4": "Costs", **line, **{f"{c}5": (f"={c}4+1", 7) for c in "BCDE"}}}, "added_number")
    counter = {"A1": 1, **{f"A{r}": (f"=A{r - 1}+1", r) for r in range(2, 9)}}
    assert not found({"S": counter})


def test_same_row_twice():
    rows = ledger()
    copy = {f"{c}32": rows[f"{c}9"] for c in "ABCD"}
    f, = found({"Ledger": {**rows, **copy}}, "repeated_row")
    assert where(f) == ["A9", "A32"] and "INV-007" in f.detail


def test_date_stored_as_text():
    f, = found({"Ledger": ledger(B9="13/01/2025")}, "text_date")
    assert where(f) == ["B9"]
    assert not found({"Ledger": ledger(B9="to be agreed")}, "text_date")


def test_name_typed_two_ways_in_one_list():
    rows = [[f"INV-{i:03d}", ["Papel Verde", "Harbour Haulage", "Alta Foods", "Coral Print"][i % 4], i + 0.5] for i in range(80)]
    rows[13][1] = "Harbuor Haulage"
    f, = found({"Ledger": table(["Invoice", "Supplier", "Amount"], rows)}, "name_mismatch")
    assert where(f) == ["B15"]


@pytest.mark.parametrize("kind", ["Remarks:", "Money-In:"])
def test_headings_that_differ_by_punctuation_are_not_reported(kind):
    lines = ["Revenue", "Salaries", "Rent", "Freight"]
    one = {f"A{i}": v for i, v in enumerate([*lines, kind], 1)}
    two = {f"A{i}": v for i, v in enumerate([*lines, kind.rstrip(":").replace("-", " ")], 1)}
    assert not found({"One": one, "Two": two}, "name_mismatch")


def test_errors_are_told_where_they_begin():
    got = found({"In": {"A1": "Rate", "B1": ("=10/B9", "#DIV/0!")}, "Out": {"A1": "Cost", "B1": ("=In!B1*2", "#DIV/0!")}}, "error_cell")
    assert [f.cells for f in got] == [["book.xlsx › In!B1"]] and "spreads to Out" in got[0].detail
    assert not found({"S": {"A1": "Share", "C1": ("=B1/B2", "#DIV/0!")}}, "error_cell")  # nothing to divide yet


def test_formula_that_lost_its_source():
    f, = found({"S": {"A1": "Rate", "B1": ("=IFERROR(#REF!*2,0)", 0)}})
    assert f.kind == "broken_link" and "nobody would notice" in f.detail


def test_typed_over_says_what_the_formula_gives():
    rows = {**{f"A{r}": r for r in range(2, 14)}, **{f"B{r}": (f"=A{r}*2", r * 2) for r in range(2, 14)}, "B1": "Double"}
    f, = found({"S": {**rows, "B7": 99}}, "typed_over")
    assert where(f) == ["B7"] and "would give 14" in f.detail
    assert not found({"S": {**rows, "B7": 14}}, "typed_over")
    price = {"A1": 39, **{f"{c}1": (f"={p}1", 39) for p, c in zip("ABCDEFGHI", "BCDEFGHIJ")}}
    assert not found({"S": {**price, "F1": 40}}, "typed_over")


def test_odd_formula_that_follows_its_own_column():
    grid = {f"{c}{r}": (f"={chr(ord(c) + 7)}{r}*$H$1", 1) for c in "BCDEFG" for r in range(2, 5)}
    odd = {"D3": ("=K3-L3", 9)}
    assert found({"S": {**grid, **odd}}, "odd_formula")
    assert not found({"S": {**grid, **odd, "D2": ("=K2-L2", 9), "D4": ("=K4-L4", 9)}}, "odd_formula")


def test_one_buried_number_finding_per_sheet():
    rows = {f"C{r}": (f"=A{r}*1.08+B{r}*0.35", 1) for r in range(2, 10)}
    f, = found({"S": rows}, "buried_number")
    assert "0.35" in f.detail and "1.08" in f.detail
    assert not found({"S": {f"C{r}": (f"=A{r}*24*60", 1) for r in range(2, 10)}}, "buried_number")


def report(lines, period, top=3, **change):
    """Two columns: a label and a figure. A line's figure may be (formula, value)."""
    return book({"P&L": {"A1": "Item", "B1": "Actual", **{f"A{r}": k for r, (k, _) in enumerate(lines, top)},
                         **{f"B{r}": v for r, (_, v) in enumerate(lines, top)}, **change}}, period, "report")


def months(new, old=None):
    old = old or [("Sales", ("=Data!B2", 900)), ("Rent", 120), ("Wages", ("=Data!B4", 300)), ("Power", 40)]
    return [report(old, "2025-01"), report(old, "2025-02"), report(new, "2025-03")]


def test_a_row_added_this_month_is_not_a_typed_over_formula():
    moved = [("Sales", ("=Data!B2", 950)), ("Freight", 75), ("Rent", 120), ("Wages", ("=Data!B4", 310)), ("Power", 42)]
    assert not found(months(moved), "typed_over")
    moved[3] = ("Wages", 310)  # the same line, now typed, on another row
    f, = found(months(moved), "typed_over")
    assert where(f) == ["B6"] and not f.fixes  # its formula reads other rows, so it cannot simply be brought over


def test_two_formulas_out_of_line():
    grid = {f"C{r}": (f"=A{r}*$F$1", r * 2.0) for r in range(2, 22)}
    grid.update({f"A{r}": float(r) for r in range(2, 22)})
    odd = {"C7": ("=A7*0.03", 0.21), "C15": ("=A15*$F$2", 0)}
    got = found({"S": {**grid, "F1": 2, **odd, "C22": ("=SUM(C2:C21)", 1)}}, "odd_formula")
    assert sorted(where(f)[0] for f in got) == ["C15", "C7"]
    noted = {"D1": "Notes", "D7": "agreed with the owner in March"}
    assert [where(f) for f in found({"S": {**grid, "F1": 2, **odd, **noted}}, "odd_formula")] == [["C15"]]


def test_shares_set_by_hand_and_running_totals_are_left_alone():
    share = {f"C{r}": ("=0.17/9*$B$1", 1) for r in range(2, 14)}
    assert not found({"S": {"B1": 500, **share, "C5": ("=0.25*$B$1", 9), "C6": ("=0.08*$B$1", 4)}}, "odd_formula")
    row = {f"{c}3": (f"={chr(ord(c) - 1)}1+{chr(ord(c) - 1)}2", 5) for c in "BCDFGH"}
    assert not found({"S": {**row, "E3": ("=D3", 5), "E4": ("=E3+D4", 9)}}, "odd_formula")


def test_average_that_stops_before_the_others():
    rows = {f"{c}{r}": r + ord(c) for c in "BCDE" for r in range(2, 9)}
    row = {f"{c}10": (f"=AVERAGE({c}2:{c}8)", 1) for c in "BCDE"}
    assert not found({"S": {"A10": "Mean", **rows, **row}}, "short_total")
    f, = found({"S": {"A10": "Mean", **rows, **row, "E10": ("=AVERAGE(E2:E6)", 1)}}, "short_total")
    assert where(f) == ["E10"] and "2 figures are left out" in f.detail and f.fixes[0][5] == "=AVERAGE(E2:E8)"


def test_figure_left_over_from_last_time():
    def flash(period, *figures):
        return book({"Flash": table(["Site", "Sales", "Labour"], [["North", figures[0], figures[1]], ["South", figures[2], figures[3]], ["West", figures[4], figures[5]]])}, period, "flash")
    old = flash("2025-01", 16703.2, 2853.85, 9821.73, 2320.95, 15158.4, 2777.5)
    assert not found([old, flash("2025-02", 16761.6, 2643.95, 10208.2, 2415.15, 15091.6, 2897.2)], "not_updated")
    f, = found([old, flash("2025-02", 16761.6, 2643.95, 10208.2, 2320.95, 15091.6, 2897.2)], "not_updated")
    assert where(f)[0] == "C3"


def test_subtotal_counted_twice():
    rows = {"A2": "Pay A", "A3": "Pay B", "A4": "Payroll", "A5": "Rent", "A6": "Costs", "B2": 10, "B3": 20, "B4": ("=SUM(B2:B3)", 30), "B5": 5}
    f, = found({"S": {**rows, "B6": ("=SUM(B2:B5)", 65)}}, "counted_twice")
    assert where(f) == ["B6"] and '"Payroll" (30)' in f.detail
    assert not found({"S": {**rows, "B6": ("=SUM(B4:B5)", 35)}}, "counted_twice")


def test_decimal_point_in_the_wrong_place():
    rows = [[f"Shift {i}", dt.datetime(2025, 1, 1 + i % 28), [5, 6, 7.5, 8, 7.5][i % 5]] for i in range(40)]
    assert not found({"S": table(["Shift", "Date", "Hours"], rows)}, "size_slip")
    rows[9][2] = 75
    f, = found({"S": table(["Shift", "Date", "Hours"], rows)}, "size_slip")
    assert where(f) == ["C11"] and "7.5 would fit" in f.detail
    wide = [[f"Deal {i}", dt.datetime(2025, 1, 1 + i % 28), 100 * 1.4 ** i] for i in range(20)]
    assert not found({"S": table(["Deal", "Date", "Value"], wide)}, "size_slip")  # figures of every size


def test_one_minus_among_the_same_kind():
    rows = [[f"R{i}", ["Hosting", "Travel", "Post"][i % 3], 50.25 + i % 6] for i in range(30)]
    rows[12][2] = -rows[18][2]
    f, = found({"S": table(["Line", "Account", "Amount"], rows)}, "sign_slip")
    assert where(f) == ["C14"]
    rows[12][1] = "Hosting refund"
    assert not found({"S": table(["Line", "Account", "Amount"], rows)}, "sign_slip")


def test_day_and_month_swapped_and_end_before_start():
    days = [dt.datetime(2025, 9, 1) + dt.timedelta(days=3 * i) for i in range(30)]
    rows = [[f"Hire {i}", d, d + dt.timedelta(days=5), 100 + i] for i, d in enumerate(days)]
    head = ["Hire", "On", "Off", "Cost"]
    assert not found({"S": table(head, rows)}, "odd_date")
    i = next(i for i, d in enumerate(days) if d.day <= 12 and d.day != d.month and i > 2)
    rows[i][1] = days[i].replace(day=days[i].month, month=days[i].day)
    assert any(where(f)[0] == f"B{i + 2}" for f in found({"S": table(head, rows)}, "odd_date"))
    rows[i][1], rows[4][2] = days[i], days[4] - dt.timedelta(days=90)
    f, = found({"S": table(head, rows)}, "odd_date")
    assert where(f) == ["C6", "B6"]


def test_opening_balance_that_does_not_follow():
    line = {f"{c}2": (f"={p}5", v) for p, c, v in zip("BCDEF", "CDEFG", (110, 120, 130, 140, 150))}
    close = {f"{c}5": (f"={c}2+{c}3", v) for c, v in zip("BCDEFG", (110, 120, 130, 140, 150, 160))}
    sheet = {"A2": "Opening", "A3": "In", "A5": "Closing", "B2": 100, **{f"{c}3": 10 for c in "BCDEFG"}, **line, **close}
    assert not found({"S": sheet}, "opening_gap")
    f, = found({"S": {**sheet, "E2": 95}}, "opening_gap")
    assert where(f) == ["E2", "D5"] and f.fixes[0][5] == "=D5"


def test_rows_no_line_of_the_summary_picks_up():
    rows = [[f"INV-{i}", ["3100", "3200", "3300", "3400"][i % 4], 10.5 + i] for i in range(100, 140)]
    summary = {f"A{r}": code for r, code in enumerate(("3100", "3200", "3300", "3400"), 2)}
    summary = {**summary, **{f"B{r}": (f"=SUMIF(L!B:B,A{r},L!C:C)", 1) for r in range(2, 6)}}
    assert not found({"L": table(["Invoice", "Code", "Amount"], rows), "Sum": summary}, "not_counted")
    rows[8][1] = "3900"
    f, = found({"L": table(["Invoice", "Code", "Amount"], rows), "Sum": summary}, "not_counted")
    assert where(f) == ["B10"] and "3900" in f.detail


def test_total_over_a_hidden_row():
    b = book({"S": {**{f"A{r}": f"Line {r}" for r in range(2, 8)}, **{f"B{r}": r * 10 for r in range(2, 8)}, "A8": "Total", "B8": ("=SUM(B2:B7)", 270)}})
    assert not found([b], "hidden_row")
    b.sheets["S"].values = books.Cells(b.sheets["S"].values)
    b.sheets["S"].values.hidden = frozenset({4})
    f, = found([b], "hidden_row")
    assert where(f) == ["B8", "B4"] and "Line 4" in f.detail


def test_two_files_that_disagree():
    names = ["Ash lane", "Birch road", "Cedar yard", "Dogwood", "Elm court", "Fir hill", "Gorse end", "Hazel way"]
    one = table(["Project", "Hours"], [[n, 10.5 * i + 3] for i, n in enumerate(names)])
    two = {f"{c}{r}": v for r, (n, v) in enumerate(reversed([(n, 10.5 * i + 3) for i, n in enumerate(names)]), 6) for c, v in (("B", n), ("D", v))}
    def pair(change):
        return [book({"Tracker": {**one, **change}}, series="tracker"), book({"Times": {"B5": "Job", "D5": "Total", "A1": "Hours by job", **two}}, series="times")]
    assert not found(pair({}), "files_disagree")
    f, = found(pair({"B5": 99}), "files_disagree")
    assert '"Dogwood" is 99' in f.detail


def test_headings_and_totals_are_not_names_missing_from_a_list():
    staff = ["Ana Ruiz", "Ben Cole", "Cem Oral", "Dee Marsh", "Eli Stone", "Fay Wynn"]
    master = book({"People": table(["Name", "Team"], [[n, "Bar"] for n in staff])}, series="people")
    rota = {**table(["Name", "Mon", "Tue"], [["RIVERSIDE", None, None]] + [[n, 8, 7] for n in staff]), "A9": "Everyone", "B9": ("=SUM(B3:B8)", 48), "C9": ("=SUM(C3:C8)", 42)}
    assert not found([master, book({"Rota": rota}, series="rota")], "not_in_list")
    f, = found([master, book({"Rota": {**rota, "A10": "Gil Frost", "B10": 8, "C10": 8}}, series="rota")], "not_in_list")
    assert "Gil Frost" in f.detail and "RIVERSIDE" not in f.detail


def test_bench_split_and_draw():
    texts = {"finch/1": set(range(20)), "finch/2": set(range(5, 25)), "finch/3": set(range(50, 70))}
    group = accuracy.groups(texts)
    assert group["finch/1"] == group["finch/2"] != group["finch/3"]
    many = [{"kind": k, "group": g, "file": g, "cells": [f"{i}"], "detail": f"{i}"} for k in "ab" for g in "xyz" for i in range(9)]
    first, again = accuracy.draw(many, 50, 7), accuracy.draw(many, 50, 7)
    assert first == again and max(Counter(f["group"] for f in first).values()) == 2
    low, high = accuracy.wilson(5, 10)
    assert low == pytest.approx(0.237, abs=0.001) and high == pytest.approx(0.763, abs=0.001)
