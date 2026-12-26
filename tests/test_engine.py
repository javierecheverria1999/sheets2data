"""The formula engine: values checked against Excel's documentation or results Excel saved."""
import re

import openpyxl
import pytest

from sheets2data import runtime
from sheets2data.books import Folder
from sheets2data.findings import analyse
from sheets2data.formula import parse, to_python
from sheets2data.pipeline import _load, apply_rules, generate, impact, prove
from sheets2data.runtime import ExcelError, Run


def calc(formula, cells=None, at=(40, 20)):
    """Work out one formula over a small sheet given as {"A1": value}."""
    cells = {(int(re.sub(r"\D", "", k)), ord(k[0]) - 64): v for k, v in (cells or {}).items()}
    run = Run({("b", "S"): cells}, [])
    run.logic["b", "S", at[0], at[1]] = eval(f"lambda x, r, c: {to_python(parse(formula), *at)}", dict(vars(runtime)))
    v = run.value("b", "S", *at)
    return v.code if isinstance(v, ExcelError) else v


def test_correl():
    # The example in Microsoft's documentation of CORREL.
    cells = {f"{c}{i}": v for c, vs in (("A", (3, 2, 4, 5, 6)), ("B", (9, 7, 12, 15, 17))) for i, v in enumerate(vs, 1)}
    assert calc("=CORREL(A1:A5,B1:B5)", cells) == pytest.approx(0.997054486)
    assert calc("=CORREL(A1:A5,C1:C5)", cells) == "#DIV/0!"


# ---- months whose lines have moved ----

COSTS = {"Rent": 1000, "Power": 200, "Phones": 50}


def _month(path, lines, typed=None):
    """A costs sheet with a total and a share per line. Saved results are put in by hand, as Excel would."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Costs"
    ws.append(["Line", "Cost", "Share"])
    last = len(lines) + 1
    for i, (name, cost) in enumerate(lines.items(), 2):
        ws.append([name, cost, f"=B{i}/B${last + 1}"])
    ws.append(["Total", typed or f"=SUM(B2:B{last})"])
    ws.append(["With tax", f"=B{last + 1}*1.2"])
    wb.save(path)
    total = typed or sum(lines.values())
    return {**{(i, 3): cost / total for i, cost in enumerate(lines.values(), 2)}, (last + 1, 2): total, (last + 2, 2): total * 1.2}


@pytest.fixture
def moved_rows(tmp_path):
    saved = {"2025-01": _month(tmp_path / "costs_2025-01.xlsx", COSTS),
             "2025-02": _month(tmp_path / "costs_2025-02.xlsx", {"Rent": 1100, "Insurance": 70, "Power": 210, "Phones": 40}),
             "2025-03": _month(tmp_path / "costs_2025-03.xlsx", {"Rent": 1200, "Insurance": 75, "Power": 220, "Phones": 45})}
    folder = Folder(tmp_path)
    for period, values in saved.items():
        folder.series["costs"][period].sheets["Costs"].values.update(values)
    return folder, saved


def test_every_file_is_checked_with_its_own_formulas(moved_rows):
    folder, _ = moved_rows
    proof = prove(folder)
    assert [(p.period, p.cells, p.matched, p.wrong) for p in proof] == [("2025-01", 5, 5, []), ("2025-02", 6, 6, []), ("2025-03", 6, 6, [])]


def test_a_correction_follows_the_files_own_lines(moved_rows):
    folder, _ = moved_rows
    changes = impact(folder, [], [("costs", "2025-01", "Costs", 2, 2, "=2000")])
    assert [(cell.split("!")[1], after) for _, cell, _, _, after in changes if "!B" in cell] == [("B2", 2000), ("B5", 2250), ("B6", 2700)]


def test_the_pipeline_says_which_files_are_laid_out_differently(moved_rows):
    folder, saved = moved_rows
    source, _ = generate(folder, analyse(folder)[1])
    assert "Some are different in: costs_2025-01.xlsx." in source
    rules, layout = _load(source)
    for period, values in saved.items():
        run, notes = apply_rules(folder, period, rules, layout)
        assert {k: run.value("costs", "Costs", *k) for k in values} == pytest.approx(values)
        assert bool(notes) == (period == "2025-01")
    assert "is not where it was" in apply_rules(folder, "2025-01", rules, layout)[1][0]


def test_the_pipeline_still_restores_a_typed_over_formula(tmp_path):
    for m, typed in (("01", None), ("02", None), ("03", 999)):
        _month(tmp_path / f"costs_2025-{m}.xlsx", COSTS, typed)
    folder = Folder(tmp_path)
    source, _ = generate(folder, [])
    run, notes = apply_rules(folder, "2025-03", *_load(source))
    assert run.value("costs", "Costs", 5, 2) == 1250 and notes == []


def test_labels_that_are_python_words_do_not_break_the_pipeline(tmp_path):
    _month(tmp_path / "costs.xlsx", {"From": 1, "class": 2, "Compare": 3, "Rent": 4, "Rent 2": 5})
    wb = openpyxl.load_workbook(tmp_path / "costs.xlsx")
    for r, label in enumerate(("From", "Sum", "Compare", "Rent", "Rent", "Rent 2"), 20):
        wb["Costs"].append({1: label, 2: f"=B{r - 18}*{r}"})
    wb.save(tmp_path / "costs.xlsx")
    source, _ = generate(Folder(tmp_path), [])
    names = re.findall(r"^def (\w+)", source, re.M)
    assert len(set(names)) == len(names) >= 8 and "compare" not in names
    assert len(_load(source)[0]) == len(names)


# ---- which files are read, and why not ----

def test_files_that_cannot_be_read_say_why(tmp_path):
    _month(tmp_path / "COSTS.XLSX", COSTS)
    (tmp_path / "empty.xlsx").write_bytes(b"")
    (tmp_path / "notes.xlsx").write_text("hello")
    (tmp_path / "locked.xlsx").write_bytes(b"\xd0\xcf\x11\xe0" + "EncryptedPackage".encode("utf-16-le"))
    (tmp_path / "broken.xlsx").write_bytes(b"PK then nothing useful")
    folder = Folder(tmp_path)
    assert [b.name for b in folder.books] == ["COSTS.XLSX"]
    why = dict(folder.skipped)
    assert "empty" in why["empty.xlsx"] and "not an Excel workbook" in why["notes.xlsx"]
    assert "password" in why["locked.xlsx"] and "damaged" in why["broken.xlsx"]


# ---- functions, with the examples and results in Microsoft's documentation where there are any ----

NUMS = {"A1": 10, "A2": 20, "A3": 30, "A4": 40, "B1": "x", "B2": "y", "B3": "x", "B4": "z", "C1": 1, "C2": 2, "C3": 3, "C4": 4}


@pytest.mark.parametrize("formula, want", [
    # arithmetic inside arrays
    ("=SUMPRODUCT((B1:B4=\"x\")*A1:A4)", 40), ("=SUMPRODUCT(--(A1:A4>15),C1:C4)", 9), ("=SUMPRODUCT(A1:A4*C1:C4)", 300),
    ("=SUMPRODUCT((MOD(ROW(A1:A4),2)=0)*A1:A4)", 60), ("=SUM({1,2,3})", 6), ("=LOOKUP(2,1/(B1:B4=\"x\"),A1:A4)", 30),
    # conditions
    ("=SUMIF(B1:B4,\"x\",A1:A4)", 40), ("=SUMIF(A1:A4,\">15\")", 90), ("=SUMIFS(A1:A4,B1:B4,\"x\",C1:C4,\">1\")", 30),
    ("=COUNTIF(B1:B4,\"?\")", 4), ("=COUNTIF(B:B,\"\")", 1_048_572), ("=COUNTIF(A1:A4,\"<>20\")", 3), ("=AVERAGEIF(B1:B4,\"x\",A1:A4)", 20),
    ("=AVERAGEIFS(A1:A4,C1:C4,\">=3\")", 35), ("=MAXIFS(A1:A4,B1:B4,\"x\")", 30), ("=MINIFS(A1:A4,C1:C4,\">1\")", 20),
    ("=SUMIF(A1:A4,NA())", 0), ("=SUM(B:B)", 0), ("=SUM(A:A)", 100),
    # lookups
    ("=VLOOKUP(\"y\",B1:C4,2,FALSE)", 2), ("=INDEX(A1:A4,MATCH(\"z\",B1:B4,0))", 40), ("=MATCH(25,A1:A4)", 2), ("=MATCH(25,A1:A4,0)", "#N/A"),
    ("=XLOOKUP(\"y\",B1:B4,A1:A4)", 20), ("=XLOOKUP(\"q\",B1:B4,A1:A4,\"none\")", "none"), ("=XLOOKUP(25,A1:A4,C1:C4,,-1)", 2),
    ("=XLOOKUP(25,A1:A4,C1:C4,,1)", 3), ("=XLOOKUP(\"x\",B1:B4,A1:A4,,0,-1)", 30), ("=XMATCH(\"x\",B1:B4,0,-1)", 3),
    ("=SUM(OFFSET(A1,1,0,2,1))", 50), ("=OFFSET(A1,ROW(B3)-1,0)", 30), ("=100-ROW(A5)*2", 90), ("=20-ROW(X30)", -10), ("=INDIRECT(\"A\"&2)", 20),
    ("=ADDRESS(2,3)", "$C$2"), ("=SUM(UNIQUE({1;1;2}))", 3), ("=SUM(FILTER(A1:A4,B1:B4=\"x\"))", 40), ("=INDEX(SORT(A1:A4,1,-1),1)", 40),
    # choices
    ("=IFS(A1>50,\"big\",A1>5,\"small\")", "small"), ("=SWITCH(2,1,\"a\",2,\"b\",\"c\")", "b"), ("=IFERROR(1/0,7)", 7), ("=IFNA(NA(),3)", 3),
    ("=_xlfn.LET(_xlpm.a,A1,_xlpm.b,_xlpm.a*2,_xlpm.a+_xlpm.b)", 30), ("=CHOOSE(2,\"a\",\"b\")", "b"),
    # text
    ("=SEARCH(\"e\",\"Statements\",6)", 7), ("=SEARCH(\"margin\",\"Profit Margin\")", 8), ("=FIND(\"M\",\"Miriam McGovern\",3)", 8),
    ("=SUBSTITUTE(\"Quarter 1, 2008\",\"1\",\"2\",1)", "Quarter 2, 2008"), ("=REPLACE(\"abcdefghijk\",6,5,\"*\")", "abcde*k"),
    ("=PROPER(\"2-way street\")", "2-Way Street"), ("=TRIM(\" a  b \")", "a b"), ("=TEXTJOIN(\", \",TRUE,B1:B4)", "x, y, x, z"),
    ("=TEXT(1234.567,\"$#,##0.00\")", "$1,234.57"), ("=TEXT(0.285,\"0.0%\")", "28.5%"), ("=TEXT(12200000,\"0.0,,\")", "12.2"),
    ("=TEXT(1234,\"0000000\")", "0001234"), ("=TEXT(41000,\"yyyy-mm-dd\")", "2012-04-01"), ("=TEXT(41000.5,\"d mmm yyyy h:mm AM/PM\")", "1 Apr 2012 12:00 PM"),
    ("=\"5\"+1", 6), ("=1&\"\"", "1"), ("=0.1+0.2=0.3", True),
    # dates and time
    ("=DATEDIF(DATE(2001,6,1),DATE(2002,8,15),\"D\")", 440), ("=DATEDIF(DATE(2001,1,1),DATE(2003,1,1),\"Y\")", 2),
    ("=EDATE(DATE(2011,1,15),1)", 40589), ("=EOMONTH(DATE(2011,1,1),1)", 40602), ("=EOMONTH(DATE(2011,1,1),-3)", 40482),
    ("=NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1))", 110), ("=NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1),DATE(2012,11,22))", 109),
    ("=WORKDAY(DATE(2008,10,1),151)", 39933), ("=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))", 22),
    ("=WEEKDAY(DATE(2008,2,14))", 5), ("=WEEKNUM(DATE(2012,3,9))", 10), ("=WEEKNUM(DATE(2012,3,9),2)", 11),
    ("=TIME(12,0,0)", 0.5), ("=HOUR(0.75)", 18), ("=MINUTE(TIME(12,45,0))", 45), ("=SECOND(TIME(4,48,18))", 18), ("=DAYS360(DATE(2011,1,30),DATE(2011,2,1))", 1),
    ("=DATE(1900,2,29)", 60),
    # rounding
    ("=CEILING(2.5,1)", 3), ("=CEILING(-2.5,-2)", -4), ("=CEILING(-2.5,2)", -2), ("=CEILING(1.5,0.1)", 1.5), ("=FLOOR(3.7,2)", 2), ("=FLOOR(-2.5,-2)", -2),
    ("=FLOOR(2.5,-2)", "#NUM!"), ("=CEILING.MATH(24.3,5)", 25), ("=CEILING.MATH(-8.1,2)", -8), ("=CEILING.MATH(-5.5,2,-1)", -6),
    ("=FLOOR.MATH(24.3,5)", 20), ("=FLOOR.MATH(-8.1,2)", -10), ("=FLOOR.MATH(-5.5,2,-1)", -4), ("=MROUND(10,3)", 9), ("=ROUND(2.5,0)", 3),
    ("=ROUND(-1.475,2)", -1.48), ("=ROUNDUP(-3.14159,1)", -3.2), ("=TRUNC(-8.9)", -8), ("=MOD(-3,2)", 1), ("=MOD(3,-2)", -1),
    # statistics
    ("=MEDIAN(A1:A4)", 25), ("=LARGE(A1:A4,2)", 30), ("=RANK(20,A1:A4)", 3), ("=PERCENTILE({1,2,3,4},0.3)", 1.9), ("=QUARTILE({1,2,4,7,8,9,10,12},1)", 3.5),
    ("=SUBTOTAL(9,A1:A4)", 100), ("=SUBTOTAL(109,A1:A4)", 100), ("=SUBTOTAL(3,B1:B4)", 4),
])
def test_function(formula, want):
    got = calc(formula, NUMS)
    assert got == (want if isinstance(want, (str, bool)) else pytest.approx(want, abs=1e-9)) and type(got) is not type(None)


@pytest.mark.parametrize("formula, want", [
    ("=PMT(0.08/12,10,10000)", -1037.03), ("=PMT(0.08/12,10,10000,0,1)", -1030.16), ("=PMT(0.06/12,18*12,0,50000)", -129.08),
    ("=IPMT(0.1/12,1,3*12,8000)", -66.67), ("=PPMT(0.1/12,1,2*12,2000)", -75.62), ("=FV(0.06/12,10,-200,-500,1)", 2581.40),
    ("=PV(0.08/12,12*20,500)", -59777.15), ("=NPER(0.12/12,-100,-1000,10000,1)", 59.67), ("=NPV(0.1,-10000,3000,4200,6800)", 1188.44),
    ("=IRR({-70000,12000,15000,18000,21000})*100", -2.12), ("=IRR({-70000,12000,15000,18000,21000,26000})*100", 8.66),
    ("=MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.12)*100", 12.61), ("=SLN(30000,7500,10)", 2250), ("=SYD(30000,7500,10,1)", 4090.91),
    ("=XNPV(0.09,{-10000;2750;4250;3250;2750},{39448;39508;39751;39859;39904})", 2086.65),
    ("=XIRR({-10000;2750;4250;3250;2750},{39448;39508;39751;39859;39904},0.1)*100", 37.34),
])
def test_money(formula, want):
    assert round(calc(formula), 2) == want


def test_not_known_is_never_hidden():
    """A result we are not sure of is not an Excel error, so IFERROR must not turn it into a figure."""
    run = Run({("b", "S"): {(1, 1): None, (2, 1): 5}}, [])
    env = dict(vars(runtime))
    for i, f in enumerate(("=IFERROR(A1,0)", "=SUM(A1:A2)", "=COUNTIF(A1:A2,5)", "=ISERROR(A1)", "=IF(A2=5,1,A1)"), 1):
        run.logic["b", "S", i, 3] = eval(f"lambda x, r, c: {to_python(parse(f), i, 3)}", env)
    got = [run.value("b", "S", i, 3) for i in range(1, 6)]
    assert all(isinstance(v, runtime.Unsure) for v in got[:4]) and got[4] == 1


@pytest.mark.parametrize("formula", ["=SUM((A1:A3>1)*1)", "=TODAY()", "=RAND()", "=UNKNOWNFN(1)", "=Sheet1:Sheet3!A1", "=SUMPRODUCT(IF(A1:A3>1,1,0))"])
def test_refused(formula):
    from sheets2data.formula import Unsupported
    with pytest.raises(Unsupported):
        to_python(parse(formula), 5, 5)


# ---- whole workbooks ----

def _folder(tmp_path, build, name="costs_2025-01.xlsx"):
    wb = openpyxl.Workbook()
    build(wb)
    wb.save(tmp_path / name)
    folder = Folder(tmp_path)
    return folder, next(b for b in folder.books if b.name == name)


def _values(folder, book):
    run = folder.run(book.period)
    out = {}
    for name, sh in book.sheets.items():
        for k in sh.formulas:
            v = run.value(book.series, name, *k)
            out[(name, *k)] = "not known" if isinstance(v, runtime.Unsure) else v.code if isinstance(v, ExcelError) else v
    return out, run


def test_tables_names_and_arrays(tmp_path):
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.formula import ArrayFormula
    from openpyxl.worksheet.table import Table

    def build(wb):
        ws = wb.active
        ws.title = "Sales"
        for row in (["Item", "Units", "Net price"], ["Tea", 3, 2.5], ["Coffee", 4, 3], ["Cake", 2, 4]):
            ws.append(row)
        ws.add_table(Table(displayName="Orders", ref="A1:C4"))
        wb.defined_names["VatRate"] = DefinedName("VatRate", attr_text="0.2")
        wb.defined_names["Units"] = DefinedName("Units", attr_text="Sales!$B$2:$B$4")
        wb.defined_names["Moving"] = DefinedName("Moving", attr_text="Sales!B2")
        ws["E1"], ws["E2"] = "=SUM(Orders[Units])", "=SUM(Units)*(1+VatRate)"
        ws["D2"], ws["D3"] = "=Orders[[#This Row],[Units]]*Orders[[#This Row],[Net price]]", "=ROWS(Orders[#All])"
        ws["F1"] = ArrayFormula("F1:F3", "=B2:B4*C2:C4")
        ws["G1"] = ArrayFormula("G1", "=SUM(IF(B2:B4>2,C2:C4,0))")
        ws["H1"] = "=Moving*2"
        ws["E6"] = "=Orders[[#This Row],[Units]]"  # below the table
        ws["H2"] = "=SUMPRODUCT(Orders[Units],Orders[Net price])"
    got, run = _values(*_folder(tmp_path, build))
    assert got == {("Sales", 1, 5): 9, ("Sales", 2, 5): pytest.approx(10.8), ("Sales", 2, 4): 7.5, ("Sales", 3, 4): 4,
                   ("Sales", 1, 6): 7.5, ("Sales", 2, 6): 12, ("Sales", 3, 6): 8, ("Sales", 1, 7): 5.5, ("Sales", 2, 8): 27.5, ("Sales", 1, 8): "not known",
                   ("Sales", 6, 5): "#VALUE!"}
    assert run.unknown == [("costs", "Sales", 1, 8)]


def test_subtotals(tmp_path):
    def build(wb):
        ws = wb.active
        for row in ([1], [2], ["=SUBTOTAL(9,A1:A2)"], [5], ["=SUBTOTAL(9,A1:A4)"], ["=SUBTOTAL(109,A1:A4)"], ["=SUM(A1:A4)"]):
            ws.append(row)
        ws.row_dimensions[2].hidden = True
    got, _ = _values(*_folder(tmp_path, build))
    # Subtotals pass over other subtotals; 109 leaves out rows hidden by hand and 9 does not.
    assert [got["Sheet", r, 1] for r in (3, 5, 6, 7)] == [3, 8, 6, 11]


def test_empty_cells_found_by_a_lookup_stay_empty():
    cells = {"A1": "a", "A2": "b", "B1": 5, "C1": "text"}
    assert calc("=COUNTA(INDEX(A1:B2,2,2))", cells) == 0 and calc("=COUNTA(INDEX(A1:B2,1,2))", cells) == 1
    assert calc("=COUNTA(XLOOKUP(\"b\",A1:A2,B1:B2))", cells) == 0 and calc("=INDEX(A1:B2,2,2)", cells) == 0
    assert calc("=SUM(INDEX(A1:C2,1,3),B1)", cells) == 5  # text in a cell is passed over


@pytest.mark.parametrize("formula, want", [
    ("=1&\"Jan\"&2016", "1Jan2016"), ("=DAY(EOMONTH(1&\"Feb\"&2016,0))", 29), ("=\"1Oct 21\"+0", 44470), ("=\"15 March 2025\"+0", 45731),
    ("=\"3 Marketing 2021\"+0", "not known"), ("=\"Oct 21\"+0", "not known"), ("=\"3/4/2021\"+0", "not known"), ("=\"3 Tea\"+0", "#VALUE!"),
    ("=SUMIF(A1:A3,44256,B1:B3)", "not known"), ("=SUMIF(A1:A3,5,B1:B3)", 2), ("=TEXTJOIN(\"-\",,A3:A5)", "5"),
])
def test_text_that_may_be_a_date(formula, want):
    got = calc(formula, {"A1": "3-1-21", "A2": "Oct 21", "A3": "5", "B1": 7, "B2": 9, "B3": 2})
    assert got == want or want == "not known" and got is None


def test_errors_in_a_sorted_list():
    assert calc("=INDEX(SORT(A1:A3),3)", {"A1": "#N/A", "A2": 2, "A3": 1}) == "#N/A"
    assert calc("=INDEX(SORTBY(A1:A3,B1:B3,-1),2)", {"A1": 7, "A2": 8, "A3": 9, "B1": "#N/A", "B2": 1, "B3": 3}) == 9


def test_time_before_the_first_day():
    """Fifteen minutes past midnight less half an hour. Excel saves the negative time and shows #####."""
    import datetime as dt
    assert calc("=A1", {"A1": dt.datetime(1899, 12, 29, 23, 45)}) == pytest.approx(-0.25 / 24)


def test_filtered_subtotal_is_not_guessed(tmp_path):
    def build(wb):
        ws = wb.active
        for row in (["Cost"], [1], [2], ["=SUBTOTAL(9,A2:A3)"]):
            ws.append(row)
        ws.row_dimensions[2].hidden = True
        ws.auto_filter.ref = "A1:A3"
        ws.auto_filter.add_filter_column(0, ["2"])
    got, _ = _values(*_folder(tmp_path, build))
    assert got["Sheet", 4, 1] in {2, "not known"}  # never 3


def test_links_to_files_in_the_folder(tmp_path):
    def rates(value):
        def build(wb):
            wb.active.title = "Rates"
            wb.active["A1"] = value
        return build
    _folder(tmp_path, rates(3), "rates_2025-01.xlsx")
    _folder(tmp_path, rates(4), "rates_2025-02.xlsx")

    def build(wb):
        for i, f in enumerate(("[rates_2025-02.xlsx]Rates", "[rates_2025-01.xlsx]Rates", "[gone.xlsx]Rates"), 1):
            wb.active.cell(i, 1, f"='{f}'!A1*10" if "gone" not in f else f"={f}!A1*10")
    got, _ = _values(*_folder(tmp_path, build, "costs_2025-02.xlsx"))
    assert [got["Sheet", i, 1] for i in (1, 2, 3)] == [40, 30, "not known"]


def test_csv(tmp_path):
    (tmp_path / "bank_2025-01.csv").write_text("Date;Code;Amount\n2025-01-03;00123;1.234,50\n2025-01-04;7;-20,00\n", encoding="utf-8")
    (tmp_path / "till_2025-01.csv").write_text('Day,Sales\n1,"1,200.50"\n2,80\n', encoding="utf-8")
    folder = Folder(tmp_path)
    assert not folder.skipped
    bank, till = (folder.series[s]["2025-01"].sheets[f"{s}_2025-01"] for s in ("bank", "till"))
    assert bank.values[2, 2] == "00123" and bank.values[2, 3] == 1234.5 and bank.values[3, 3] == -20
    assert till.values[2, 2] == 1200.5 and till.typed(2, 2) is None


def test_old_xls(tmp_path):
    (tmp_path / "old_2025-01.xls").write_bytes(b"not really a workbook")
    folder = Folder(tmp_path)
    assert not folder.books and len(folder.skipped) == 1


def test_running_totals_read_formulas_still_to_be_worked_out(tmp_path):
    def build(wb):
        ws = wb.active
        for r in range(1, 41):
            ws.append([r if r % 7 else "note", f"=SUM(A1:A{r})", f"=MIN(B{r}:B40)+0*SUM(C{r + 1}:C41)"])
    got, _ = _values(*_folder(tmp_path, build))
    want = [sum(i for i in range(1, r + 1) if i % 7) for r in range(1, 41)]
    assert [got["Sheet", r, 2] for r in range(1, 41)] == want == [got["Sheet", r, 3] for r in range(1, 41)]


def test_approximate_lookup_in_a_list_out_of_order():
    names = {"A1": "Ann", "A2": "Cal", "A3": "Dee", "A4": "Eve", "A5": "Bob", "B1": 1, "B2": 2, "B3": 3, "B4": 4, "B5": 5}
    assert calc("=VLOOKUP(\"Bob\",A1:B5,2)", names) == 1  # as Excel gives, although Bob is there
    assert calc("=VLOOKUP(\"Zoe\",A1:B5,2)", names) == 5


def test_circular_formulas_have_no_figure(tmp_path):
    got, _ = _values(*_folder(tmp_path, lambda wb: [wb.active.append(r) for r in (["=B1+1", "=SUM(A1:A1)"], ["=SUM(A1:A2)", 3])]))
    assert set(got.values()) == {"not known"}


def test_a_list_typed_in_a_formula_is_allowed_to_run():
    from sheets2data.formula import parse, to_python
    from sheets2data.safe import compile_formula
    for text in ("=SUMPRODUCT(A1:A3,{1;2;3})", "=VLOOKUP(A1,{1,\"a\";2,\"b\"},2,FALSE)", "=SUM(SUMIFS(B1:B9,A1:A9,{\"x\",\"y\"}))"):
        assert callable(compile_formula(to_python(parse(text), 9, 9)))


def test_a_formula_that_is_refused_does_not_stop_the_others(tmp_path, monkeypatch):
    import openpyxl
    from sheets2data import books
    from sheets2data.safe import Unsafe, compile_formula
    wb = openpyxl.Workbook()
    for row in ([1], ["=A1+1"], ["=A1*7"]):
        wb.active.append(row)
    wb.save(tmp_path / "a.xlsx")

    def picky(src):
        if "7" in src:
            raise Unsafe("no")
        return compile_formula(src)
    monkeypatch.setattr(books, "compile_formula", picky)
    run = books.Folder(tmp_path).run("")
    assert run.value("a", "Sheet", 2, 1) == 2 and [u[2:] for u in run.unknown] == [(3, 1)]
