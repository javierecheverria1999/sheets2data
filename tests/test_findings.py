"""Each check on a small sheet: it speaks up when something is wrong and stays quiet when it is not."""
import datetime as dt
import re
import sys
from collections import Counter
from pathlib import Path

import pytest
from openpyxl.utils import column_index_from_string

from sheets2data import books
from sheets2data.books import Book, Sheet
from sheets2data.findings import TITLES, WRONG, analyse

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


def test_typed_total_of_the_last_block_only():
    rows = [["Sales", 50, 60, 70, 80], ["Corporate:", None, None, None, 0], ["Allocated", 5, 6, 7, 8], ["Direct", 1, 2, 3, 4], ["Total corporate", 6, 8, 10, 12]]
    assert not found({"S": table(["Item", "North", "South", "West", "East"], rows, 3)}, "wrong_total")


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
    assert not found({"Ledger": ledger(B9="summer 2002")}, "text_date")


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
    assert where(f) == ["C11"] and "decimal point" in f.detail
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


# ---- figures pasted between files ----

NAMES = ["Alta", "Bravo", "Coral", "Delta", "Ember", "Fjord", "Grove", "Haven"]


def pair(pasted, names=NAMES, source=None, head="Received", source_head="Received", sheet="Data"):
    """A workbook that calculates eight figures by name, and one where the figures are typed."""
    amounts = source or [120.5, 64, 87.25, 240, 33.5, 51, 402, 18.75]
    made = book({"Summary": table(["Name", "Lines", source_head], [[n, i + 1, (f"=SUMIFS(X:X,Y:Y,A{i + 2})", v)] for i, (n, v) in enumerate(zip(NAMES, amounts))])}, series="orders")
    return [made, book({sheet: table(["Name", head], [[n, v] for n, v in zip(names, pasted)])}, series="stock")]


RIGHT = dict(zip(NAMES, [120.5, 64, 87.25, 240, 33.5, 51, 402, 18.75]))


def test_paste_in_another_order_is_fine_when_each_name_has_its_figure():
    names = NAMES[::-1]
    got = found(pair([RIGHT[n] for n in names], names))
    assert [f.kind for f in got] == ["manual_copy"]


def test_paste_with_one_other_figure():
    right = list(RIGHT.values())
    f, = found(pair([*right[:3], 204, *right[4:]]), "stale_copy")
    assert where(f) == ["B5", "C5"] and f.fixes[0][-1] == ("copy", "orders", "Summary", 5, 3)


def test_paste_that_ignores_the_order_of_the_names():
    names = [*NAMES[:4], "Haven", *NAMES[4:7]]  # the figures were pasted in the order of the source
    f, = found(pair(list(RIGHT.values()), names), "wrong_rows")
    assert where(f)[:4] == ["B6", "B7", "B8", "B9"]
    assert {fix[3]: fix[-1][3] for fix in f.fixes} == {6: 9, 7: 6, 8: 7, 9: 8}  # each name gets the figure of its own row
    assert not found(pair(list(RIGHT.values()), names), "stale_copy")


def test_two_figures_that_changed_places():
    right = list(RIGHT.values())
    f, = found(pair([right[1], right[0], *right[2:]]), "wrong_rows")
    assert where(f)[:2] == ["B2", "B3"]


def test_equal_figures_beside_other_names_are_a_coincidence():
    assert not found(pair(list(RIGHT.values()), [f"Machine {n}" for n in "ABCDEFGH"]))


def test_figures_of_another_month_are_not_the_source():
    assert found(pair(list(RIGHT.values()), head="Mar", source_head="Mar"), "manual_copy")
    assert not found(pair(list(RIGHT.values()), head="Mar", source_head="Feb"), "manual_copy")
    assert not found(pair(list(RIGHT.values()), source_head="Feb", sheet="Mar"), "manual_copy")


def test_rounded_paste_is_the_same_figure():
    exact = [120.5012, 64.0031, 87.2484, 240.0001, 33.5, 51, 402, 18.7512]
    assert [f.kind for f in found(pair(list(RIGHT.values()), source=exact))] == ["manual_copy"]


# ---- the same thing? ----

def test_a_balance_and_a_count_beside_one_name():
    def files(head, formula, value):
        return [book({"By customer": table(["Customer", "Outstanding"], [[n, (f"=SUMIFS(L!H:H,L!A:A,A{i})", 50.5 + i)] for i, n in enumerate(NAMES, 2)])}, "2025-03", "debtors"),
                book({"Customers": table(["Customer", head], [[n, (formula.format(i), value + i)] for i, n in enumerate(NAMES, 2)])}, "2025-03", "sales")]
    assert not found(files("Lines", "=COUNTIFS(S!A:A,A{})", 1), "two_definitions")
    assert not found(files("Net sales", "=SUMIFS(S!C:C,S!A:A,A{})", 900), "two_definitions")
    f, = found(files("Outstanding", "=SUMIFS(S!C:C,S!A:A,A{})", 900), "two_definitions")  # one finding for the eight names
    assert len(f.cells) == 16


def stock(*extra):
    rows = [[f"{NAMES[i % 8]} Ltd", i + 0.5] for i in range(30)]
    return book({"Orders": table(["Supplier", "Amount"], [*rows, *extra])}, series="orders")


@pytest.mark.parametrize("sheet, title", [("Suppliers old", None), ("Suppliers", "Do not use, see the new list")])
def test_a_list_marked_as_old_is_not_the_master(sheet, title):
    rows = [[f"{n} Ltd", "Net 30"] for n in NAMES]
    now = book({"Suppliers": table(["Supplier", "Terms"], rows)}, series="suppliers")
    assert found([stock(["Zenith Paper", 5]), now], "not_in_list")
    old = book({sheet: {**table(["Supplier", "Terms"], rows, 3), **({"A1": title} if title else {})}}, series="suppliers")
    assert not found([stock(["Zenith Paper", 5]), old], "not_in_list")


def test_totals_headings_and_other_spellings_are_not_missing_names():
    master = book({"Suppliers": table(["Supplier", "Terms"], [*([f"{n} Ltd", "Net 30"] for n in NAMES), ["Dr Mina Okonjo", "Net 30"]])}, series="suppliers")
    rows = [[f"{n} Ltd", 4.5] for n in NAMES] + [["All, hours", ("=B9/60", 1)], [None], ["Date", "Reason"], ["Recount", 3]]
    assert not found([book({"By supplier": table(["Supplier", "Amount"], rows)}, series="report"), master], "not_in_list")
    assert not found([stock(["Okonjo, M.", 5]), master], "not_in_list")


def test_the_same_number_buried_on_four_sheets_is_one_remark():
    sheet = {f"C{r}": (f"=A{r}*0.35", 1) for r in range(2, 10)}
    f, = found({f"Q{i}": sheet for i in range(1, 5)}, "buried_number")
    assert len(f.cells) == 4 and "Q2, Q3, Q4" in f.detail


def test_month_heading_between_dates_is_not_a_date_as_text():
    rows = [[dt.datetime(2025, 1 + i // 15, 1 + i % 15), f"Payment {i}", 10.5 + i] for i in range(30)]
    rows.insert(15, ["February 2025", None, None])
    assert not found({"S": table(["Date", "Details", "Amount"], rows)}, "text_date")


def test_figure_to_date_that_stands_still():
    def file(period, bump, head):
        return book({"P&L": table(["Item", head, "Now"], [[n, 1234.5 + i + (0 if n == "Ember" else bump), 2345.5 + i + bump] for i, n in enumerate(NAMES)])}, period, "report")
    assert found([file("2025-01", 0, "Actual"), file("2025-02", 7, "Actual")], "not_updated")
    assert not found([file("2025-01", 0, "Actual to date"), file("2025-02", 7, "Actual to date")], "not_updated")


def test_a_count_cannot_have_a_decimal_point():
    rows = [[f"Batch {i}", dt.datetime(2025, 1, 1 + i), [1, 2, 3, 5][i % 4]] for i in range(24)]
    rows[9][2] = 125
    assert not found({"S": table(["Batch", "Date", "Defects"], rows)}, "size_slip")


def test_two_cells_on_a_line_with_the_same_other_formula():
    cells = {f"{c}9": (f"={c}3-{c}7", 1) for c in "BCEFHI"} | {f"{c}9": (f"={c}3+{c}7", 1) for c in "DG"}
    assert not found({"S": {"A9": "Surplus", **cells}}, "odd_formula")


def test_average_among_sums_gets_no_correction():
    rows = {f"{c}{r}": 0.5 + r for c in "BCDEFG" for r in range(2, 7)}
    sums = {f"{c}7": (f"=SUM({c}2:{c}6)", 1) for c in "BCEFG"}
    f, = found({"S": {"A7": "Group", **rows, **sums, "D7": ("=AVERAGE(D2:D6)", 1)}}, "odd_formula")
    assert not f.fixes


# ---- lists ----

def invoice_lines(n=24, price=None):
    prices = {"Alta": 12.5, "Bravo": 8, "Coral": 31.25, "Delta": 4.75}
    rows = []
    for i in range(n):
        code, qty = NAMES[i % 4], 2 + i % 5
        each = (price or {}).get(i, prices[code])
        rows.append([dt.datetime(2025, 3, 1 + i), code, qty, each, (f"=C{i + 2}*D{i + 2}", qty * each)])
    return rows, book({"Prices": table(["Code", "Price"], [[c, p] for c, p in prices.items()])}, series="price list")


LINES = ["Date", "Code", "Qty", "Price", "Net"]


def test_typed_number_between_calculated_rows():
    rows, _ = invoice_lines()
    rows.insert(12, [None])  # a gap, as weekly blocks have
    assert not found({"S": table(LINES, rows)}, "typed_over")
    rows[6][4] = 999
    f, = found({"S": table(LINES, rows)}, "typed_over")
    assert where(f) == ["E8"] and f.fixes[0][-1] == "=C8*D8"


def test_price_that_is_not_the_one_on_the_list():
    rows, prices = invoice_lines()
    assert not found([book({"S": table(LINES, rows)}), prices], "list_differs")
    rows, prices = invoice_lines(price={5: 80})
    f, = found([book({"S": table(LINES, rows)}), prices], "list_differs")
    assert where(f) == ["D7", "B3"] and not f.fixes
    noted = {**table(LINES, rows), "F1": "Remarks", "F7": "Surcharge agreed"}
    assert not found([book({"S": noted}), prices], "list_differs")


def test_lookup_that_takes_another_column():
    cells = {f"D{r}": (f"=VLOOKUP(A{r},Items!$A$2:$F$9,4,FALSE)", 5) for r in range(2, 12)}
    items = table(["Item", "Name", "Unit", "Price", "Minimum"], [[f"I{i}", n, "kg", 2.5 + i, 20] for i, n in enumerate(NAMES)])
    base = {**{f"A{r}": f"I{r % 8}" for r in range(2, 12)}, "A1": "Item", "D1": "Price"}
    assert not found({"S": {**base, **cells}, "Items": items}, "odd_formula")
    f, = found({"S": {**base, **cells, "D6": ("=VLOOKUP(A6,Items!$A$2:$F$9,5,FALSE)", 20)}, "Items": items}, "odd_formula")
    assert where(f) == ["D6"] and f.fixes[0][-1] == "=VLOOKUP(A6,Items!$A$2:$F$9,4,FALSE)"


def test_summary_cell_that_reads_the_sheet_of_another_column():
    def sheets(wrong):
        cells = {f"{c}{r}": (f"=SUMIFS({q}!E:E,{q}!C:C,$A{r})", 1) for c, q in zip("BCDE", ["Qa", "Qb", "Qc", "Qd"]) for r in range(2, 6)}
        return {"Summary": {**table(["Type", "Qa", "Qb", "Qc", "Qd"], [[n] for n in NAMES[:4]]), **cells, **wrong}, **{q: {"A1": "x"} for q in ("Qa", "Qb", "Qc", "Qd")}}
    assert not found(sheets({}), "odd_formula")
    f, = found(sheets({"C4": ("=SUMIFS(Qa!E:E,Qa!C:C,$A4)", 1)}), "odd_formula")
    assert where(f) == ["C4"] and "Qb" in f.fixes[0][-1]


def test_total_that_misses_the_fifth_week():
    rows = [[n, 8, 7, 8, 6, 5, (f"=SUM(B{i}:E{i})", 29)] for i, n in enumerate(NAMES, 2)]
    f, = found({"S": table(["Name", "week_1", "week_2", "week_3", "week_4", "week_5", "hours"], rows)}, "short_total")
    assert len(f.cells) == 8 and f.fixes[0][-1] == "=SUM(B2:F2)"
    assert not found({"S": table(["Name", "week_1", "week_2", "week_3", "week_4", "rate", "hours"], rows)}, "short_total")


def blocks(late=None):
    cells, r = {"A1": "Item", "B1": "Material", "C1": "Cost"}, 3
    for i in range(5):
        cells |= {f"B{r + k}": NAMES[k] for k in range(3)} | {f"C{r + k}": 2.5 + i + k for k in range(3)}
        cells |= {f"A{r + 3}": f"Material {i}", f"C{r + 3}": (f"=SUM(C{r + (i == late)}:C{r + 2})", 1)}
        r += 5
    return {"S": cells}


def test_subtotal_that_starts_a_row_too_late():
    assert not found(blocks(), "short_total")
    f, = found(blocks(late=2), "short_total")
    assert where(f) == ["C16"] and f.fixes[0][-1] == "=SUM(C13:C15)"


def test_lookup_range_that_stops_above_the_name():
    def sheets(end):
        rows = [[f"C{i}", NAMES[i % 8], (f"=IFERROR(VLOOKUP(B{i + 2},Rates!$A$2:$B${end},2,FALSE),0)", 0)] for i in range(16)]
        return {"Claims": table(["Claim", "Insurer", "Cover"], rows), "Rates": table(["Insurer", "Cover"], [[n, 0.5 + i / 100] for i, n in enumerate(NAMES)])}
    assert not found(sheets(9), "short_range")
    f, = found(sheets(8), "short_range")
    assert where(f) == ["C9", "C17"] and "row 9" in f.detail


def test_day_that_no_period_counts():
    def sheets(last):
        orders = table(["Date", "Item", "Qty"], [[dt.datetime(2025, 7, 1) + dt.timedelta(2 * i), "Gloves", 3] for i in range(40)])
        ask = '=SUMIFS(Orders!$C:$C,Orders!$A:$A,">="&DATE(2025,{},1),Orders!$A:$A,"<"&DATE(2025,{},{}))'
        return {"Orders": orders, "By month": {"A2": "All", "B1": "July", "C1": "August", "B2": (ask.format(7, *last), 1), "C2": (ask.format(8, 9, 1), 1)}}
    assert not found(sheets((8, 1)), "short_range")
    f, = found(sheets((7, 31)), "short_range")
    assert where(f) == ["B2"] and "31 Jul 2025" not in f.detail.split("and the next")[0]


def test_list_without_numbers_holds_a_row_twice():
    rows = [[dt.datetime(2025, 2, 1 + i), NAMES[i % 8], "One-off", 20 + 5 * i] for i in range(20)]
    assert not found({"S": table(["Date", "Donor", "Type", "Amount"], rows)}, "repeated_row")
    f, = found({"S": table(["Date", "Donor", "Type", "Amount"], [*rows, rows[7]])}, "repeated_row")
    assert where(f) == ["A9", "A22"]
    split = [[d, n, t, a + 1] for d, n, t, a in rows[:3]]  # the same gift in two parts, so equal parts are normal here
    assert not found({"S": table(["Date", "Donor", "Type", "Amount"], [*rows, *split, rows[7]])}, "repeated_row")


def test_entry_in_the_lists_of_two_months():
    def month(m, first, *extra):
        rows = [[f"A{first + i}", dt.datetime(2025, m, 1 + i), NAMES[i % 8], 20 + i] for i in range(24)]
        return book({"Visits": table(["visit_id", "Date", "Name", "Fee"], [*rows, *extra])}, f"2025-0{m}", "visits")
    assert not found([month(1, 100), month(2, 200)], "repeated_row")
    f, = found([month(1, 100), month(2, 200, ["A107", dt.datetime(2025, 1, 8), "Haven", 27])], "repeated_row")
    assert where(f) == ["A26", "A9"]
    regulars = [month(1, 100), month(2, 100)]  # the same clients every month
    assert not found(regulars, "repeated_row")


def test_stop_that_runs_past_midnight():
    def rows(late):
        spans = [(dt.time(8, i), dt.time(9, i)) for i in range(20)]
        spans[4] = (dt.time(23, 30), dt.time(0, 15)) if late else spans[4]
        return [[dt.datetime(2025, 5, 1 + i), a, z, (f"=(C{i + 2}-B{i + 2})*1440", (z.hour - a.hour) * 60 + z.minute - a.minute)] for i, (a, z) in enumerate(spans)]
    assert not found({"S": table(["Date", "From", "To", "Minutes"], rows(False))}, "negative_time")
    f, = found({"S": table(["Date", "From", "To", "Minutes"], rows(True))}, "negative_time")
    assert where(f)[0] == "D6" and "midnight" in f.detail


def test_date_with_the_year_of_last_time():
    rows = [[dt.datetime(2024, 10, 1) + dt.timedelta(3 * i), NAMES[i % 8], 9.5 + i] for i in range(28)]
    assert not found({"S": table(["Date", "Donor", "Amount"], rows)}, "odd_date")
    rows[12][0] = rows[12][0].replace(year=2023)
    f, = found({"S": table(["Date", "Donor", "Amount"], rows)}, "odd_date")
    assert where(f) == ["A14"]
    leases = [[f"Unit {i}", dt.datetime(2001, 1 + i % 6, 8)] for i in range(20)]  # in no order, so an outlier may well be right
    leases[7][1] = dt.datetime(2002, 5, 8)
    assert not found({"S": table(["Unit", "Ends"], leases)}, "odd_date")


def test_age_group_turned_into_a_date():
    rows = [[f"Session {i}", ["12-16", "16-25", "5-11", "60-75"][i % 4], 4 + i] for i in range(16)]
    assert not found({"S": table(["Session", "Age group", "People"], rows)}, "turned_date")
    rows[6][1] = dt.datetime(2024, 11, 5)
    f, = found({"S": table(["Session", "Age group", "People"], rows)}, "turned_date")
    assert where(f) == ["B8"]


@pytest.mark.parametrize("label, odd", [("Refunds", True), ("Net change", False), ("Total non-operating income (expenses)", False)])
def test_one_sign_against_the_line(label, odd):
    months_ = ["January", "February", "March", "April", "May", "June", "July"]
    got = found({"S": table(["Line", *months_], [["Sales", *[900.5 + i for i in range(7)]], [label, 190, 210, -420, 95, 125, 265, 180]])}, "sign_slip")
    assert [where(f) for f in got] == ([["D3"]] if odd else [])


@pytest.mark.parametrize("weeks, odd", [(["W23", "W24", "W24", "W26", "W27"], True), (["W23", "W24", "W25", "W26"], False), (["W23", "W23", "W24", "W24"], False)])
def test_week_listed_twice(weeks, odd):
    got = found({"S": table(["Week", "Good"], [[w, 10 + i] for i, w in enumerate(weeks)])}, "repeated_period")
    assert [where(f) for f in got] == ([["A4", "A3"]] if odd else [])


def test_text_number_that_can_be_read_two_ways_gets_no_correction():
    f, = found({"Ledger": ledger(D9="1,250", E40=("=SUM(D2:D31)", 1))}, "text_number")
    assert not f.fixes
    f, = found({"Ledger": ledger(D9="1,250.50", E40=("=SUM(D2:D31)", 1))}, "text_number")
    assert f.fixes[0][-1] == "=1250.5"
