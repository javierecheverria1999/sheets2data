import base64
import hashlib
import io
import json
import re
import shutil
import sys
import zipfile
from pathlib import Path

import openpyxl
import pytest
from rapidfuzz import fuzz, fuzz_py

ROOT = Path(__file__).parent.parent
sys.path[:0] = [str(ROOT / "demo"), str(ROOT / "web")]
import build  # noqa: E402
from make_company import make  # noqa: E402

from finsheet.findings import Finding  # noqa: E402
from finsheet.web import WebApp, handle  # noqa: E402


@pytest.fixture(scope="module")
def company(tmp_path_factory):
    d = tmp_path_factory.mktemp("c") / "company"
    make(d)
    return d


def call(app, path, **body):
    out = handle(app, path, json.dumps(body))
    return out if isinstance(out, bytes) else json.loads(out)


def approve(app, *kinds):
    ids = [f["id"] for f in call(app, "/api/state")["findings"] if f["kind"] in kinds]
    call(app, "/api/decide", ids=ids, choice="yes")


def test_the_whole_visit(company, tmp_path):
    stages, before = [], {p.name: p.read_bytes() for p in company.iterdir()}
    app = WebApp(company, tmp_path, stages.append)
    assert stages == ["Starting", "Reading your files", "Looking for problems", "Checking the sums", "ready"]
    s = call(app, "/api/state")
    assert len(s["findings"]) == 13 and s["proof"] == {"cells": 972, "matched": 972, "untranslated": 0} and s["plan"] is None
    assert "Approve at least one" in call(app, "/api/correct")["error"] and "Nothing has been" in call(app, "/api/package")["error"]
    approve(app, "typed_over", "short_total", "stale_copy", "error_cell")  # an error cell has no ready-made correction
    assert call(app, "/api/correct") is None
    d = call(app, "/api/state")["delivery"]
    assert len(d["changes"]) == 4 and any("2 other places" in c for c in d["changes"])
    assert ["40,710.43"] == [f[3] for f in d["figures"] if f[1] == "management_report_2025-03.xlsx › Report!B17"]
    z = zipfile.ZipFile(io.BytesIO(call(app, "/api/package")))
    assert "What changed.html" in z.namelist() and len(z.namelist()) == 7
    book = openpyxl.load_workbook(io.BytesIO(z.read("costs_2025-02.xlsx")))
    assert book["By category"]["B12"].value == "=SUM(B4:B11)" and book["By category"]["B12"].fill.fgColor.rgb.endswith("FFF2CC")
    assert before == {p.name: p.read_bytes() for p in company.iterdir()}


def test_says_when_a_pasted_copy_is_now_out_of_date(company, tmp_path):
    app = WebApp(company, tmp_path)
    upstream = Finding("typed_over", [], "", [("sales", "2025-03", "Summary", 5, 2, "=1")])  # its result is pasted into the report
    assert app._paste_again([upstream]) == ["Figures in “Summary” (sales) moved. They are pasted by hand into “Sales data” (management report), so paste them again."]
    assert app._paste_again([f for f in app.ws.findings if f.kind == "typed_over"]) == []


def test_files_it_cannot_read_are_explained(company, tmp_path):
    d = tmp_path / "files"
    d.mkdir()
    old = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 600
    (d / "secret.xlsx").write_bytes(old + "EncryptedPackage".encode("utf-16-le"))
    (d / "renamed.xlsx").write_bytes(old)
    (d / "web page.xlsx").write_text("<html>")
    s = call(WebApp(d, tmp_path / "r"), "/api/state")
    assert s["stage"] == "error" and "password" in s["error"] and "old Excel file" in s["error"] and "not an Excel workbook" in s["error"]
    shutil.copy(company / "supplier_list.xlsx", d)
    with zipfile.ZipFile(d / "broken.xlsx", "w") as z:
        z.writestr("a.txt", "x")
    s = call(WebApp(d, tmp_path / "r2"), "/api/state")
    why = dict(s["skipped"])
    assert s["stage"] == "ready" and "password" in why["secret.xlsx"] and "damaged" in why["broken.xlsx"]


def test_a_fault_is_reported_not_raised(company, tmp_path, monkeypatch):
    app = WebApp(company, tmp_path)
    monkeypatch.setattr(app, "correct", lambda: 1 / 0)
    assert "did not work" in call(app, "/api/correct")["error"] and call(app, "/api/nope")["error"] == "Not found"


def test_plain_python_name_matching_gives_the_same_scores(company):
    names = [str(r[0].value) for r in openpyxl.load_workbook(company / "supplier_list.xlsx")["Suppliers"].iter_rows()] + ["Nordik Freight", "x"]
    assert all(fuzz.ratio(a, b) == pytest.approx(fuzz_py.ratio(a, b)) for a in names for b in names)


def test_the_page_can_only_contact_its_own_site_and_pyodide():
    html = build.page({"ENGINE": "engine.zip", "WORKER": "worker.js", "EXAMPLE": "example.zip", "ENGINE_BYTES": "1"})
    policy = re.search(r'Content-Security-Policy" content="([^"]+)"', html)[1]
    assert "{{" not in html and html.index(policy) < html.index("<script>") and "unsafe-eval'" not in policy.replace("'wasm-unsafe-eval'", "")
    assert f"connect-src 'self' {build.PYODIDE};" in policy and re.search(r"/v\d+\.\d+\.\d+/", build.PYODIDE)
    scripts = re.findall(r"<script>(.*?)</script>", html, re.S)
    assert len(scripts) == html.count("<script") == 2
    assert all(base64.b64encode(hashlib.sha256(s.encode()).digest()).decode() in policy for s in scripts)
    assert set(re.findall(r"https?://[^/\"' ]+", html)) == {"https://cdn.jsdelivr.net", "https://github.com", "http://www.w3.org"}


def test_the_local_page_has_nothing_from_the_website():
    html = (ROOT / "src/finsheet/data/app.html").read_text("utf-8")
    assert "jsdelivr" not in html and "https://" not in html and "<link" not in html


def test_the_sample_on_the_first_screen_is_real(company, tmp_path):
    app, html = WebApp(company, tmp_path), (ROOT / "web/start.html").read_text("utf-8")
    row = next(r for r in call(app, "/api/effect?id=F1") if r[0].startswith("Operating profit [Actual]"))
    assert row[2] in html and row[3] in html
    assert f"{len(list(company.iterdir()))} files of an invented" in html
