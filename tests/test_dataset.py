import io
import json
import shutil
import sqlite3
import sys
import time
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.comments import Comment

sys.path.insert(0, str(Path(__file__).parent.parent / "demo"))
from make_company import make  # noqa: E402

from sheets2data import app as appmod
from sheets2data import cli
from sheets2data.dataset import Dataset, answers
from sheets2data.tools import TOOLS, ToolError, Workspace, call

MERGE = {"keep": "Nordic Freight", "also": ["Nordik Freight"], "columns": ["purchase_orders.supplier"], "why": "One letter apart"}


@pytest.fixture(scope="module")
def company(tmp_path_factory):
    d = tmp_path_factory.mktemp("c") / "company"
    make(d)
    return d


@pytest.fixture(scope="module")
def ws(company):
    return Workspace(company)


def start(folder, results):
    a = appmod.App(folder, results)
    a.refresh()
    a.made()
    return a


@pytest.fixture
def app(company, tmp_path):
    shutil.copytree(company, tmp_path / "files")
    return start(tmp_path / "files", tmp_path / "r")


def ask(ws, query):
    text, error = call(ws, "sql", {"query": query})
    return text if not error else "REFUSED " + text


def names(app):
    return ask(type("W", (), {"data": app.made()}), "SELECT DISTINCT supplier FROM purchase_orders WHERE supplier LIKE 'Nordi%' ORDER BY 1").split("\n")[1:]


# ---- questions in SQL ----

def test_sql_answers_across_files(ws):
    assert ask(ws, "SELECT count(*) AS n FROM costs_ledger") == "n\n156"
    assert "2025-03" in ask(ws, "SELECT period, round(sum(amount_usd), 2) FROM costs_ledger_full GROUP BY period")
    assert ask(ws, "SELECT * FROM staff WHERE name = 'nobody'").endswith("No rows")
    long = ask(ws, "SELECT * FROM sales_orders")
    assert long.count("\n") == 201 and "first 200 rows" in long


@pytest.mark.parametrize("query", [
    "DELETE FROM staff", "UPDATE staff SET name = 'x'", "DROP TABLE staff", "CREATE TABLE x (a)", "PRAGMA table_info(staff)", "ATTACH '/tmp/x.db' AS x",
    "SELECT * FROM pragma_table_info('staff')", "VACUUM INTO '/tmp/copy.db'", "SELECT load_extension('x')", "SELECT hex(randomblob(99)) FROM staff",
    "SELECT zeroblob(900000000) FROM staff", "SELECT 1; SELECT 2", "SELECT 48213.55", "SELECT nothing FROM staff", "BEGIN", "", "SELECT name FROM staff; DROP TABLE staff",
    "EXPLAIN SELECT * FROM staff", "INSERT INTO staff SELECT * FROM staff"])
def test_sql_can_only_read_the_tables(ws, query):
    before = (ws.data.out / "data.sqlite").read_bytes()
    assert ask(ws, query).startswith("REFUSED")
    assert (ws.data.out / "data.sqlite").read_bytes() == before


def test_sql_that_never_ends_is_stopped(ws, monkeypatch):
    monkeypatch.setattr("sheets2data.dataset.SECONDS", 0.3)
    began = time.time()
    assert "longer than" in ask(ws, "SELECT count(*) FROM sales_orders a, sales_orders b, sales_orders c, sales_orders d")
    assert time.time() - began < 5


def test_the_tools_say_what_is_there(ws):
    text = call(ws, "data", {})[0]
    assert "TABLE costs_ledger: 156 rows" in text and "costs_ledger_full" in text and "Nordik Freight" in text.split("TO APPROVE")[1] and "0 lost" in text
    assert all(not s["required"] for n, (_, _, s) in TOOLS.items() if n in ("data", "notes")) and TOOLS["sql"][2]["required"] == ["query"]


def test_notes_finds_comments_note_columns_and_text(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Jobs"
    for r in [["Job", "Cost", "Notes"], ["Roof", 1200, "Agreed 1,250 on the phone"], ["Door", 80, None], [], ["Prices do not include any VAT"]]:
        ws.append(r)
    ws["B3"].comment = Comment("Should be 85", "Ann")
    for month in ("01", "02"):
        wb.save(tmp_path / f"jobs_2025-{month}.xlsx")
    text = call(Workspace(tmp_path), "notes", {})[0]
    assert "jobs_2025-01.xlsx › Jobs!B3 and 1 more like it: " in text and "Should be 85" in text
    assert "Jobs!C2" in text and "Agreed 1,250" in text and "do not include any VAT" in text and text.index("Should be 85") < text.index("Agreed")


# ---- what an assistant proposes, and what a person approves ----

def test_names_are_used_and_merges_wait_for_the_person(app):
    text, error = app.model({"tables": {"purchase_orders": {"name": "orders", "description": "One line for each order"}}, "merge_names": [MERGE]})
    assert not error and "1 for the person to approve" in text
    view = app.made().view()
    assert [t["description"] for t in view["tables"] if t["name"] == "orders"] == ["One line for each order"]
    a, = [x for x in view["asks"] if x["kind"] == "merge_names"]  # the code noticed it too, and it is asked once
    assert a["by"] == "assistant" and a["why"] == "One letter apart" and a["used"]["Nordik Freight"] == 2
    count = "SELECT count(*) FROM orders WHERE supplier = 'Nordik Freight'"
    assert app.tool("sql", {"query": count})[0].endswith("\n2")
    app.decide({a["key"]}, "yes")
    assert app.tool("sql", {"query": count})[0].endswith("\n0")
    assert "APPROVED and done in the data" in app.decided()
    kept = json.loads((app.out / "data" / "model.json").read_text("utf-8"))
    assert kept["merge_names"][0]["also"] == ["Nordik Freight"] and kept["tables"]["purchase_orders"]["name"] == "orders"
    again = start(app.folder, app.out.parent)  # the next day
    assert again.tool("sql", {"query": count})[0].endswith("\n0")
    again.decide({a["key"]}, None)
    assert again.tool("sql", {"query": count})[0].endswith("\n2")


def test_a_no_is_remembered_and_not_asked_again(app):
    a, = app.made().asks
    app.decide({a["key"]}, "fine")
    assert names(app) == ["Nordic Freight", "Nordik Freight"] and [x["key"] for x in app.made().asks] == [a["key"]]
    assert not app.model({"merge_names": [MERGE]})[1]
    assert [x["key"] for x in app.made().asks] == [a["key"]] and names(app) == ["Nordic Freight", "Nordik Freight"]


def test_an_approval_covers_only_what_was_shown(app):
    a, = app.made().asks
    app.decide({a["key"]}, "yes")
    assert len(answers(app.decisions, "yes")) == 1
    for change in ({"entry": {**a["entry"], "also": ["Finca Clara Export"]}}, {"detail": "Something else"}, {"kind": "periods"}, {"entry": "x"}):
        assert answers({a["key"]: {**app.decisions[a["key"]], **change}}, "yes") == []
    # The model.json that is written is a copy to read. Changing it approves nothing.
    app.decide({a["key"]}, None)
    app.made()
    path = app.out / "data" / "model.json"
    path.write_text(json.dumps({**json.loads(path.read_text("utf-8")), "merge_names": [MERGE]}), "utf-8")
    app.remake()
    assert names(app) == ["Nordic Freight", "Nordik Freight"]


def test_everything_that_changes_the_data_is_only_a_question(app):
    before = app.made().rows
    _, error = app.model({"reject_links": ["staff.team -> teams.team"], "periods": {"purchase_orders.xlsx": "2024"}, "merge_names": [MERGE]})
    assert not error
    d = app.made()
    assert {a["kind"] for a in d.asks} == {"merge_names", "reject_links", "periods"} and d.rows == before
    assert "staff.team -> teams.team" in [x["id"] for x in d.summary["links"]]
    app.decide({a["key"] for a in d.asks if a["kind"] == "reject_links"}, "yes")
    assert "staff.team -> teams.team" not in [x["id"] for x in app.made().summary["links"]]


@pytest.mark.parametrize("model,why", [
    ([], "must be an object"), ({"tables": {"nope": {"name": "x"}}}, "no table"), ({"tables": {"staff": {"name": "Select"}}}, "cannot be a name"),
    ({"merge_names": [{k: v for k, v in MERGE.items() if k != "why"}]}, "why"), ({"merge_names": [{**MERGE, "also": ["Nobody"]}]}, "Nobody"),
    ({"merge_names": "x"}, "must be a list"), ({"run": 1}, "unknown part"), ({"tables": {"staff": {"description": "They earn 48,213.55"}}}, "did not come from any tool"),
])
def test_a_bad_model_is_sent_back_and_changes_nothing(app, model, why):
    before = app.made().view()["tables"]
    text, error = app.model(model)
    assert error and why in text and app.made().view()["tables"] == before


def test_names_that_stop_fitting_are_dropped_not_fatal(app, tmp_path):
    d = Dataset(app.folder, tmp_path / "d", {"tables": {"staff": {"name": "purchase_orders"}}})
    assert "do not fit" in d.view()["warnings"][0] and "staff" in d.rows


# ---- the page ----

def test_a_failed_build_leaves_the_rest_of_the_page(company, tmp_path, monkeypatch):
    monkeypatch.setattr(appmod, "Dataset", lambda *a: 1 / 0)
    a = appmod.App(company, tmp_path)
    a.refresh()
    with pytest.raises(ToolError, match="could not be made"):
        a.made()
    s = a.state()
    assert s["stage"] == "ready" and len(s["findings"]) == 13 and s["data"]["error"] and not s["data"]["ready"]
    assert not a.tool("problems", {})[1]


def test_building_does_not_hold_up_the_page(company, tmp_path, monkeypatch):
    real = Dataset
    monkeypatch.setattr(appmod, "Dataset", lambda *a: time.sleep(1.5) or real(*a))
    a = appmod.App(company, tmp_path)
    a.refresh()
    began = time.time()
    s = a.state()
    assert s["data"]["building"] and not s["data"]["ready"] and a.effect("F1") and time.time() - began < 1
    assert a.made().rows["staff"] == 24
    for _ in range(4):  # several answers in a row are one or two builds, and the last one counts
        a.decide({x["key"] for x in a.data.asks}, "yes")
        a.decide({x["key"] for x in a.data.asks}, None)
    assert a.made() and names(a) == ["Nordic Freight", "Nordik Freight"]


def test_new_files_are_added_and_reported(app, company):
    assert app.made().view()["since"] == {"first_time": True}
    wb = openpyxl.load_workbook(app.folder / "supplier_list.xlsx")
    wb.active.append(["New supplier", "Freight", 30, "x"])
    wb.save(app.folder / "supplier_list.xlsx")
    app.refresh()
    d = app.made()
    assert d.rows["supplier_list"] == 14 and d.view()["since"]["first_time"] is False


def test_the_excel_file_has_a_sheet_for_each_table_and_no_formulas(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Date", "Item", "Amount"])
    for i in range(12):
        ws.append([f"2025-01-{i + 1:02}", ["Tea", "=cmd|'/c calc'!A1", "+1", "@x", "-2 off"][i % 5], i + 0.5])
        ws.cell(i + 2, 2).data_type = "s"
    (tmp_path / "in").mkdir()
    wb.save(tmp_path / "in" / "log.xlsx")
    d = Dataset(tmp_path / "in", tmp_path / "out")
    data = d.workbook()
    out = openpyxl.load_workbook(io.BytesIO(data))
    assert len(out.sheetnames) == len(d.rows) + 1 and out.sheetnames[0] == "About this file"
    texts = [c for s in out for row in s.iter_rows() for c in row if isinstance(c.value, str)]
    assert any(c.value.startswith("=cmd") for c in texts) and not [c for c in texts if c.data_type == "f"]
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        assert not any(b"<f>" in z.read(n) for n in z.namelist() if "worksheets" in n)


def test_the_zip_has_everything_and_the_numbers_agree(ws, tmp_path):
    z = zipfile.ZipFile(io.BytesIO(ws.data.package()))
    assert {"Your data.xlsx", "data.sqlite", "data-dictionary.md", "csv/costs_ledger.csv", "model.json", "schema.sql"} <= set(z.namelist())
    db = sqlite3.connect(z.extract("data.sqlite", tmp_path))
    total = db.execute("SELECT sum(amount_usd) FROM costs_ledger_full").fetchone()[0]
    db.close()
    rows = list(openpyxl.load_workbook(io.BytesIO(z.read("Your data.xlsx")))["Costs ledger"].iter_rows(values_only=True))
    assert len(rows) == 157 and sum(r[rows[0].index("Amount usd")] for r in rows[1:]) == pytest.approx(total)
    assert hasattr(rows[1][rows[0].index("Date")], "year")


def test_both_forms_of_the_data_command(company, tmp_path, monkeypatch, capsys):
    assert cli.main(["data", str(company), "-o", str(tmp_path / "out")]) == 0
    assert (tmp_path / "out" / "data.sqlite").exists() and "costs_ledger: 156 rows" in capsys.readouterr().out
    monkeypatch.chdir(tmp_path)
    assert cli.main(["data"]) == 1 and "not running" in capsys.readouterr().err
    assert cli.main(["model", "missing.json"]) == 1 and "could not be read" in capsys.readouterr().err
