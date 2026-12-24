"""Excel files to a database: what becomes a table, what is left out, and whether every figure is accounted for."""
import csv
import datetime as dt
import json
import re
import shutil
import sqlite3
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.utils import get_column_letter

from finsheet.structure import ModelError, build

DEMO = Path(__file__).parent.parent / "demo"
COMPANIES = ["company", "restaurant", "agency", "construction", "startup"]


class F(str):
    """A formula with the result Excel would have saved: F("=B2*2", 10)."""
    def __new__(cls, text, saved):
        self = str.__new__(cls, text)
        self.saved = saved
        return self


def book(path, **sheets):
    """Write a workbook, saved results included, which openpyxl alone cannot do."""
    wb, saved = openpyxl.Workbook(), {}
    wb.remove(wb.active)
    for n, (name, rows) in enumerate(sheets.items(), 1):
        ws = wb.create_sheet(name)
        for r, row in enumerate(rows, 1):
            for c, v in enumerate(row, 1):
                if v is not None:
                    ws.cell(r, c, str(v) if isinstance(v, F) else v)
                if isinstance(v, F):
                    saved[f"xl/worksheets/sheet{n}.xml", f"{get_column_letter(c)}{r}"] = v.saved
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        parts = {i: z.read(i) for i in z.namelist()}
    for (part, at), v in saved.items():
        text, n = re.subn(rf'(<c r="{at}"[^>]*>)(<f>.*?</f>)<v\s*/?>(</v>)?', lambda m: f"{m[1]}{m[2]}<v>{v}</v>", parts[part].decode())
        assert n == 1
        parts[part] = text.encode()
    with zipfile.ZipFile(path, "w") as z:
        for i, data in parts.items():
            z.writestr(i, data)


def table(result, name):
    return next(t for t in result.summary(1000)["tables"] if t["name"] == name)


def names(t):
    return [c["name"] for c in t["columns"]]


def rows(result, sql):
    return result.db.execute(sql).fetchall()


SALES = [["Order", "Date", "Client", "Net", "VAT"]] + [
    [f"SO-{i}", dt.datetime(2025, 1, i), c, n, F(f"=D{i + 1}*0.2", n * 0.2)] for i, (c, n) in enumerate(
        [("Oak Ltd", 100), ("Pine Ltd", 250), ("Oak Ltd", 40), ("Elm Ltd", 75.5)], 1)]


# ---------------------------------------------------------------- the example companies


@pytest.mark.parametrize("name", COMPANIES)
def test_every_figure_is_accounted_for(name):
    p = build(DEMO / name).proof
    assert p["complete"] and p["figures_on_sheets"] == p["figures_in_excel_files"] == p["in_data"] + p["left_out"]
    assert (p["lost"], p["counted_twice"], p["changed"], p["words_lost"]) == (0, 0, 0, 0)
    for what in ("totals", "other_formulas"):
        assert p[what]["all"] == p[what]["checked"] == p[what]["equal"] > 0
    assert p["typed_in_data"] == p["typed"]


def test_company_tables_and_links():
    r = build(DEMO / "company")
    s = r.summary()
    kinds = {t["name"]: t["kind"] for t in s["tables"]}
    assert kinds["supplier_list"] == "table" and kinds["regions"] == "reference"
    assert table(r, "sales_orders")["key"] == ["order_no"] and table(r, "sales_orders")["rows"] == 570
    links = {x["id"]: x for x in s["links"]}
    assert links["purchase_orders.supplier -> supplier_list.supplier"]["not_found"] == ["Nordik Freight", "Quickprint Signs"]
    assert not links["purchase_orders.supplier -> supplier_list.supplier"]["enforced"]
    assert links["staff_rota.period+name -> staff.period+name"]["basis"] == "stated by a formula"
    assert [(p["keep"], p["also"]) for p in s["same_name_proposals"]] == [("Nordic Freight", ["Nordik Freight"])]
    assert ("Nordik Freight",) in rows(r, "SELECT DISTINCT supplier FROM purchase_orders")  # proposed, not merged


def test_a_report_becomes_a_view_and_is_not_stored():
    r = build(DEMO / "company")
    assert "costs_by_category" in r.views and "costs_by_category" not in [t["name"] for t in r.summary()["tables"]]
    assert rows(r, "SELECT COUNT(*) FROM costs_by_category") == [(24,)]


# ---------------------------------------------------------------- finding tables


def test_a_list_with_title_notes_and_total(tmp_path):
    body = SALES[1:]
    book(tmp_path / "Sales.xlsx", Orders=[["Sales orders"], ["Prepared by finance"], [], SALES[0]]
         + [[*r[:4], F(f"=D{i}*0.2", r[3] * 0.2)] for i, r in enumerate(body, 5)]
         + [["Total", None, None, F("=SUM(D5:D8)", 465.5), F("=SUM(E5:E8)", 93.1)], [], ["Figures are not audited"]])
    r = build(tmp_path)
    t = table(r, "sales_orders")
    assert t["rows"] == 4 and t["key"] == ["order_no"] and t["calculated"][0]["name"] == "vat"
    assert {c["name"]: c["type"] for c in t["columns"]}["date"] == "date"
    assert r.proof["complete"] and r.proof["totals"] == {"all": 2, "checked": 2, "equal": 2, "not_known": 0}
    assert rows(r, "SELECT SUM(vat) FROM sales_orders_full")[0][0] == pytest.approx(93.1)
    left = dict(rows(r, "SELECT cell, reason FROM about_left_out"))
    assert left["D9"].startswith("a total") and left["E5"].startswith("calculated") and left["A11"].startswith("a title")


def test_months_across_become_rows(tmp_path):
    book(tmp_path / "Budget 2025.xlsx", Budget=[
        ["Budget 2025, USD"], [], [None, "Jan", "Feb", "Mar", "Total"],
        ["Income"],
        ["Sales", 100, 110, 120, F("=SUM(B5:D5)", 330)], ["Grants", 5, 5, 6, F("=SUM(B6:D6)", 16)],
        ["Total income", F("=SUM(B5:B6)", 105), F("=SUM(C5:C6)", 115), F("=SUM(D5:D6)", 126), F("=SUM(E5:E6)", 346)]])
    r = build(tmp_path)
    t = next(t for t in r.summary()["tables"] if "month" in names(t))
    assert t["rows"] == 6 and {"section", "month", "amount"} <= set(names(t))
    assert rows(r, f"SELECT SUM(amount) FROM {t['name']} WHERE month = '2025-02'") == [(115,)]
    assert r.proof["complete"] and r.proof["totals"]["equal"] == r.proof["totals"]["all"] == 6


def test_two_tables_side_by_side_and_a_rate(tmp_path):
    book(tmp_path / "Rota.xlsx", Rota=[
        ["VAT rate", 0.2], [],
        ["Name", "Hours", None, "Site", "Rent"], ["Ann", 10, None, "North", 500], ["Bob", 12, None, "South", 650], ["Cy", 9, None, "East", 700]])
    r = build(tmp_path)
    assert sorted(t["rows"] for t in r.summary()["tables"]) == [1, 3, 3]
    assert rows(r, "SELECT name, value FROM assumptions") == [("VAT rate", 0.2)]


def test_two_header_lines(tmp_path):
    book(tmp_path / "Meters.xlsx", Meters=[
        [None, "North", None, "South", None], ["Day", "Measured", "Planned", "Measured", "Planned"],
        *[[dt.datetime(2025, 1, d), d * 10, 100, d * 7, 90] for d in range(1, 9)]])
    t = build(tmp_path).summary()["tables"][0]
    assert t["rows"] == 8 and {"north_measured", "south_planned"} <= set(names(t))


def test_a_list_without_a_header_is_left_as_it_is(tmp_path):
    # No row here is a header: Clerk comes back below, and nobody would call a column Ann or 4000.
    staff = [["Accounting"], []] + [[n, job, pay] for n, job, pay in [
        ("Ann", "Clerk", None), ("Bob", "Clerk", 4000), ("Cy", "Manager", 9000), ("Di", "Clerk", 4100), ("Ed", "Clerk", 4200)]]
    book(tmp_path / "Staff.xlsx", Staff=staff)
    r = build(tmp_path)
    assert r.summary()["tables"] == [] and r.summary()["sheets"][0]["note"] and r.proof["left_out"] == 4


def test_empty_columns_between_every_column(tmp_path):
    book(tmp_path / "Deals.xlsx", Deals=[["Owner", None, "Product", None, "Team", None, "Total"],
                                         *[[n, None, "Gas", None, t, None, v] for n, t, v in [("Ann", "A", 5), ("Bob", "B", 7), ("Cy", "A", 9)]]])
    t = build(tmp_path).summary()["tables"][0]
    assert names(t) == ["owner", "product", "team", "total"]


def test_names_over_repeated_headers(tmp_path):
    book(tmp_path / "Flow.xlsx", Flow=[
        [None, 50024, None, 50026, None, 50059, None], [None, "North", None, "South", None, None, None], ["Day", "In", "Out", "In", "Out", "In", "Out"],
        *[[d, d * 9, d * 8, d * 7, d * 6, d * 5, d * 4] for d in range(1, 8)]])
    t = build(tmp_path).summary()["tables"][0]
    assert names(t) == ["day", "north_in", "north_out", "south_in", "south_out", "n_50059_in", "n_50059_out"]  # the last block is not South


def test_quarters_take_the_year_above_them(tmp_path):
    book(tmp_path / "Ratios.xlsx", Ratios=[["Ratios"], [None, 2003], ["Line", "1st Quarter", "2nd Quarter"], ["Debt", 0.6, 0.5], ["Yield", 2.5, 2.25]])
    r = build(tmp_path)
    t = next(t for t in r.summary()["tables"] if "quarter" in names(t))
    assert {q for q, in rows(r, f"SELECT quarter FROM {t['name']}")} == {"2003-Q1", "2003-Q2"}


def test_subtotals_of_subtotals_are_not_data(tmp_path):
    book(tmp_path / "Pivot.xlsx", Pivot=[
        ["Region", "Product", "Sales"], ["North", "Gas", 10], [None, "Power", 5], ["North Total", None, 15], ["South", "Gas", 7], [None, "Power", 1],
        ["South Total", None, 8], ["Grand Total", None, 23]])
    r = build(tmp_path)
    assert rows(r, "SELECT SUM(sales) FROM pivot") == [(23,)] and r.proof["left_out"] == 3


def test_a_sheet_that_is_not_a_table_is_left_as_it_is(tmp_path):
    book(tmp_path / "Odd.xlsx", Odd=[[3, None, 7], [None, 12], [1, 2, None, 9], [None, None, 4]])
    r = build(tmp_path)
    assert r.summary()["tables"] == [] and r.summary()["sheets"][0]["status"] == "left as it is"
    assert r.proof["complete"] and r.proof["left_out"] == 7


def test_values_that_do_not_fit_are_reported(tmp_path):
    book(tmp_path / "Stock.xlsx", Stock=[["Item", "Units"], *[[f"Item {i}", i] for i in range(1, 9)], ["Item 9", "12"], ["Item 10", "ask Tom"]])
    r = build(tmp_path)
    got = {m["value"]: m["kept"] for m in r.summary()["misfits"]}
    assert got == {"12": True, "ask Tom": False}
    assert rows(r, "SELECT units FROM stock WHERE item IN ('Item 9', 'Item 10') ORDER BY item") == [(None,), (12,)]
    assert rows(r, "SELECT cell, text FROM about_left_out WHERE text = 'ask Tom'") == [("B11", "ask Tom")]


def test_csv_files_are_read_too(tmp_path):
    (tmp_path / "Payments 2025-01.csv").write_text("Ref,Payee,Amount\nP1,Oak,10.5\nP2,Elm,20\nP3,Ash,30\n", "utf-8")
    r = build(tmp_path)
    assert r.proof["complete"] and rows(r, "SELECT SUM(amount) FROM payments") == [(60.5,)]


# ---------------------------------------------------------------- months


def _month(folder, month, clients, order=("Ref", "Client", "Amount")):
    data = [{"Ref": f"{month}-{i}", "Client": c, "Client name": c, "Amount": a} for i, (c, a) in enumerate(clients, 1)]
    book(folder / f"Invoices 2025-{month}.xlsx", Invoices=[list(order), *[[d[k] for k in order] for d in data]])


def test_months_join_and_drift_is_reported(tmp_path):
    _month(tmp_path, "01", [("Oak", 10), ("Elm", 20), ("Ash", 5)])
    _month(tmp_path, "02", [("Oak", 11), ("Elm", 21), ("Ash", 6)], ("Client", "Ref", "Amount"))
    r = build(tmp_path)
    assert rows(r, "SELECT period, SUM(amount) FROM invoices GROUP BY period") == [("2025-01", 35), ("2025-02", 38)]
    assert rows(r, "SELECT source_file, source_sheet, source_row FROM invoices WHERE ref = '02-3'") == [("Invoices 2025-02.xlsx", "Invoices", 4)]


def test_running_again_next_month(tmp_path):
    files, out = tmp_path / "in", tmp_path / "out"
    _month(files, "01", [("Oak", 10), ("Elm", 20), ("Ash", 5)])
    assert build(files).write(out)["since_last_time"]["first_time"]
    _month(files, "02", [("Oak", 11), ("Elm", 21), ("Ash", 6)])
    news = build(files).write(out)["since_last_time"]
    assert news["new_files"] == ["Invoices 2025-02.xlsx"] and not (news["changed"] or news["rows_gone"] or news["rows_added"])
    _month(files, "01", [("Oak", 10), ("Elm", 99), ("Ash", 5)])
    news = build(files).write(out)["since_last_time"]
    assert [(c["row"], c["column"], c["before"], c["after"]) for c in news["changed"]] == [("01-2", "amount", 20, 99)]
    (files / "Invoices 2025-01.xlsx").unlink()  # last year's files are often moved away: the rows stay
    assert build(files).write(out)["since_last_time"]["kept_files"] == ["Invoices 2025-01.xlsx"]
    db = sqlite3.connect(out / "data.sqlite")
    assert db.execute("SELECT period, SUM(amount) FROM invoices GROUP BY period").fetchall() == [("2025-01", 114), ("2025-02", 38)]
    db.close()


# ---------------------------------------------------------------- model.json


def test_model_renames_merges_and_rejects():
    model = json.loads(json.dumps(build(DEMO / "company").model()))
    assert model["proposals"][0]["also"] == ["Nordik Freight"]
    model["tables"]["supplier_list"] = {"name": "suppliers", "description": "Who we buy from",
                                        "columns": {"supplier": {"name": "supplier_name"}}}
    model["merge_names"], model["reject_links"] = model["proposals"][:1], ["staff.team -> teams.team"]
    r = build(DEMO / "company", model)
    t = table(r, "suppliers")
    assert t["description"] == "Who we buy from" and "supplier_name" in names(t)
    assert not any("staff.team ->" in x["id"] for x in r.summary()["links"])
    assert rows(r, "SELECT COUNT(*) FROM purchase_orders WHERE supplier = 'Nordik Freight'") == [(0,)]
    assert {x[5] for x in rows(r, "SELECT * FROM about_merged_names")} == {"Nordik Freight"}
    assert r.proof["complete"] and r.proof["totals"]["equal"] == r.proof["totals"]["all"]


@pytest.mark.parametrize("model, says", [
    ({"tables": {"staff": {"name": "select"}}}, "cannot be a name"), ({"tables": {"staff": {"name": 'x"; DROP TABLE y'}}}, "cannot be a name"),
    ({"tables": {"staff": {"name": "teams"}}}, "would be called teams"), ({"tables": {"staff": "x"}}, "use name, description and columns"),
    ({"merge_names": [{"keep": "A"}]}, "number 1"), ({"links_wrong": []}, "unknown part"), ([], "must be an object")])
def test_a_wrong_model_is_refused(model, says):
    with pytest.raises(ModelError, match=re.escape(says)):
        build(DEMO / "company", model)


def test_a_decision_that_fits_nothing_is_mentioned():
    r = build(DEMO / "company", {"reject_links": ["a -> b"]})
    assert any("a -> b" in w for w in r.summary()["warnings"])


# ---------------------------------------------------------------- what is written


def test_files_that_are_written(tmp_path):
    r = build(DEMO / "company")
    s = r.write(tmp_path)
    assert json.loads((tmp_path / "summary.json").read_text("utf-8"))["proof"] == s["proof"]
    db = sqlite3.connect(":memory:")
    db.executescript((tmp_path / "schema.sql").read_text("utf-8"))  # plain SQL, and the views read back the same
    db.execute("PRAGMA foreign_keys = ON")
    package = json.loads((tmp_path / "datapackage.json").read_text("utf-8"))
    for x in package["resources"]:
        with open(tmp_path / x["path"], encoding="utf-8", newline="") as f:
            head, *body = csv.reader(f)
        assert head == [c["name"] for c in x["schema"]["fields"]]
        assert len(body) == r.db.execute(f"SELECT COUNT(*) FROM {x['name']}").fetchone()[0]
        db.executemany(f"INSERT INTO {x['name']} VALUES ({','.join('?' * len(head))})", [[v if v != "" else None for v in b] for b in body])
    for v in r.views:
        assert db.execute(f"SELECT COUNT(*) FROM {v}").fetchone() == r.db.execute(f"SELECT COUNT(*) FROM {v}").fetchone()
    assert "```mermaid\nerDiagram" in (tmp_path / "data-dictionary.md").read_text("utf-8")


def test_text_from_a_file_stays_text(tmp_path):
    evil = "x'); DROP TABLE a;--"
    rows_ = [['Select', 'Amount"; DROP TABLE y;--', "<img src=x>", "Note"]] + [[f"T{i}", i, "[a](http://x)|b", "\t=1+1"] for i in range(5)]
    book(tmp_path / "in" / "a'; DROP TABLE b;-- 2025-01.xlsx", **{evil: rows_})
    r = build(tmp_path / "in")
    r.write(tmp_path / "out")
    t = r.summary()["tables"][0]
    assert all(re.fullmatch(r"[a-z]\w*", n) for n in [t["name"], *names(t)]) and "select" not in names(t)
    text = (tmp_path / "out" / "data-dictionary.md").read_text("utf-8")
    assert "<img" not in text and "&lt;img" in text
    with open(tmp_path / "out" / "csv" / f"{t['name']}.csv", encoding="utf-8", newline="") as f:
        cells = [v for row in csv.reader(f) for v in row]
    assert not any(v[:1] in "=+@\t\r" and v for v in cells)
    sqlite3.connect(":memory:").executescript((tmp_path / "out" / "schema.sql").read_text("utf-8"))


def test_the_excel_files_are_not_changed(tmp_path):
    shutil.copytree(DEMO / "agency", tmp_path / "in")
    before = {p: p.read_bytes() for p in (tmp_path / "in").rglob("*") if p.is_file()}
    build(tmp_path / "in").write(tmp_path / "out")
    assert before == {p: p.read_bytes() for p in (tmp_path / "in").rglob("*") if p.is_file()}


def test_a_damaged_file_is_named_and_the_rest_goes_on(tmp_path):
    _month(tmp_path, "01", [("Oak", 10), ("Elm", 20), ("Ash", 5)])
    (tmp_path / "broken.xlsx").write_bytes(b"not a workbook")
    s = build(tmp_path).summary()
    assert [x["file"] for x in s["skipped"]] == ["broken.xlsx"] and s["tables"][0]["rows"] == 3


def test_the_command_writes_a_database(tmp_path, capsys):
    from finsheet.cli import main
    folder = Path(__file__).parent.parent / "demo" / "company"
    assert main(["data", str(folder), "-o", str(tmp_path / "out")]) == 0
    assert (tmp_path / "out" / "data.sqlite").exists() and "tables" in capsys.readouterr().out
    assert main(["data", str(tmp_path), "-o", str(tmp_path)]) == 1
