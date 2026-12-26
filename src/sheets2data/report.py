"""The report a manager reads, as one self-contained HTML page."""
from __future__ import annotations

from html import escape as e

from .findings import WRONG
from .tools import _show

HEAD = ("<!DOCTYPE html><html lang=en><head><meta charset=utf-8><meta name=viewport content='width=device-width,initial-scale=1'>"
        "<meta http-equiv=Content-Security-Policy content=\"default-src 'none'; style-src 'unsafe-inline'\">")  # no scripts, no network
CSS = """
:root{color-scheme:light dark;--ink:#16201d;--soft:#596560;--line:#e2e7e5;--bg:#fff;--accent:#0b6b57;--bad:#a5301d}
@media(prefers-color-scheme:dark){:root{--ink:#e6ebe9;--soft:#9da9a4;--line:#29312e;--bg:#151a18;--accent:#69c8b0;--bad:#f29a87}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif}
main{max-width:900px;margin:0 auto;padding:48px 24px 96px}h1{font-size:1.625rem;line-height:1.25;letter-spacing:-.018em;font-weight:650;margin:0 0 8px}
h2{font-size:1.125rem;letter-spacing:-.008em;font-weight:650;margin:44px 0 10px}h3{font-size:.9375rem;font-weight:600;margin:0 0 4px}p{margin:0 0 8px;overflow-wrap:anywhere}
.soft{color:var(--soft)}section>ol,section>ul{padding-left:20px}li{margin:0 0 4px}
.card{border-top:1px solid var(--line);padding:16px 0 12px}.card:last-child{border-bottom:1px solid var(--line)}
.wrong h3{color:var(--bad)}code{font:.86em ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;overflow-wrap:anywhere}
.scroll{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:.875rem}
th,td{text-align:left;padding:8px 16px 8px 0;border-bottom:1px solid var(--line);vertical-align:top}thead th{color:var(--soft);font-weight:500;font-size:.8125rem}
td.n,th.n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
summary{cursor:pointer;color:var(--accent);font-weight:500}details{margin-top:8px}
"""


def _table(head, rows, right=()):
    cell = lambda t, i, tag: f"<{tag}{' class=n' if i in right else ''}>{t}</{tag}>"  # noqa: E731
    return ("<div class=scroll><table><thead><tr>" + "".join(cell(h, i, "th") for i, h in enumerate(head)) + "</tr></thead><tbody>"
            + "".join("<tr>" + "".join(cell(c, i, "td") for i, c in enumerate(r)) + "</tr>" for r in rows) + "</tbody></table></div>")


def _cells(cells, limit=4):
    more = f" and {len(cells) - limit} more" if len(cells) > limit else ""
    return ", ".join(f"<code>{e(c)}</code>" for c in cells[:limit]) + more


def _effect(ws, f, limit=6):
    rows = ws.impact(f)
    if not rows:
        return ""
    # Lead with the headline figures of the latest period: furthest down the sheet, variances last.
    last = rows[-1][0]
    top = [r for r in rows if r[0] == last and "ariance" not in r[2]] or [r for r in rows if r[0] == last]
    return (f"<details><summary>What changes if this is corrected ({len(rows)} calculated cells)</summary>"
            + _table(["Figure", "Now", "Corrected"], [(e(f"{lab}, {p}") if p else e(lab), e(_show(round(a, 2) if isinstance(a, float) else a)),
                     e(_show(round(z, 2) if isinstance(z, float) else z))) for p, _, lab, a, z in top[-limit:]], (1, 2)) + "</details>")


def build(ws, plan=None, author=""):
    f, proof = ws.folder, ws.proof
    cells, matched, untranslated = (sum(getattr(p, k) for p in proof) for k in ("cells", "matched", "untranslated"))
    wrong = [x for x in ws.findings if x.kind in WRONG]
    rest = [x for x in ws.findings if x.kind not in WRONG]
    out = [f"{HEAD}<title>What your Excel files do</title><style>{CSS}</style></head><body><main>",
           "<h1>What your Excel files do, and what to fix</h1>",
           f"<p class=soft>{len(f.books)} files in {len(f.series)} reports. {cells:,} formulas read."
           f" {len(wrong)} problem{'s' * (len(wrong) != 1)} that can make a figure wrong, {len(rest)} process issue{'s' * (len(rest) != 1)}.</p>"]
    if plan:
        out.append(f"<p>{e(plan['summary'])}</p><section><h2>Improvements, most valuable first</h2>")
        for n, i in enumerate(plan["improvements"], 1):
            linked = [x for x in map(ws.finding, i["findings"]) if x]
            out.append(f"<div class=card><h3>{n}. {e(i['title'])}</h3><p>{e(i['why'])}</p><p><b>Change:</b> {e(i['how'])}</p>"
                       f"<p class=soft>Effort: {e(i['effort'])}. See {_cells(i['evidence'])}</p>"
                       + "".join(_effect(ws, x) for x in linked if x.fixes) + "</div>")
        out.append("</section><section><h2>How the files are used</h2>")
        for r in plan["reports"]:
            out.append(f"<div class=card><h3>{e(r['name'])}</h3><p>{e(r['purpose'])}</p>"
                       + ("<ol>" + "".join(f"<li>{e(s)}</li>" for s in r["monthly_steps"]) + "</ol>" if r["monthly_steps"] else "") + "</div>")
        out.append("</section>")
        if plan["questions"]:
            out.append("<section><h2>Questions for the people who use them</h2><ul>" + "".join(f"<li>{e(q)}</li>" for q in plan["questions"]) + "</ul></section>")
    out.append("<section><h2>How the files connect</h2><p class=soft>Stated: a formula says so. Inferred: we matched figures or names, so check it.</p>"
               + (_table(["From", "To", "Basis"], [(e(x.a), e(x.b), f"{x.basis.capitalize()}: {e(x.why)}") for x in ws.links]) if ws.links else "<p>No connections found.</p>")
               + "</section>")
    for title, group, cls in (("Problems that can make a figure wrong", wrong, "wrong"), ("Manual work and risks", rest, "")):
        if group:
            out.append(f"<section><h2>{title}</h2>" + "".join(
                f"<div class='card {cls}'><h3>{x.id}. {e(x.title)}</h3><p>{e(x.detail)}</p><p class=soft>{_cells(x.cells)}</p>{_effect(ws, x)}</div>"
                for x in group) + "</section>")
    out.append("<section><h2>Can the replacement be trusted?</h2>"
               f"<p>Sheets2Data rewrote the formulas as a Python pipeline and recalculated every one. {matched:,} of {cells:,} match the result Excel saved"
               + (f"; {untranslated:,} use something it cannot translate yet, so Excel's own result was kept" if untranslated else "") + ".</p>"
               + _table(["Period", "Formulas", "Match", "Differ", "Not translated"],
                        [(e(p.period or "all"), f"{p.cells:,}", f"{p.matched:,}", f"{len(p.wrong):,}", f"{p.untranslated:,}") for p in proof], (1, 2, 3, 4)))
    bad = [w for p in proof for w in p.wrong]
    if bad:
        out.append("<details><summary>Cells that differ</summary>" + _table(["Cell", "Pipeline", "Excel"],
                   [(f"<code>{e(c)}</code>", e(_show(a)), e(_show(z))) for c, a, z in bad[:50]], (1, 2)) + "</details>")
    out.append("</section>")
    if f.skipped or any(b.problems for b in f.books):
        out.append("<section><h2>Not read</h2><ul>" + "".join(f"<li><code>{e(n)}</code>: {e(w)}</li>" for n, w in
                   [*f.skipped, *((b.name, p) for b in f.books for p in b.problems)]) + "</ul></section>")
    how = f"The improvements and descriptions were written by AI agents ({e(author)}). " if plan else "No AI was used in this report. "
    out.append(f"<p class=soft style='margin-top:44px'>{how}Problems, connections, before-and-after figures and the match were worked out by code.</p></main></body></html>")
    return "\n".join(out)
