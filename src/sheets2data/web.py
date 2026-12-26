"""The app inside a web page: the same tables, checks, decisions and corrections as app.py, with no server and no assistant.

Pyodide runs this in the visitor's browser. The folders are in the memory of the browser tab, so the files never leave the
computer. The page calls `handle` where the local app would send a request.
"""
from __future__ import annotations

import json
import re
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from .app import App
from .books import unreadable
from .tools import ToolError

DONE = {"typed_over": "Put the formula back in", "odd_formula": "Used the same formula as the cells next to it in",
        "short_total": "Added the missing rows to", "wrong_rows": "Moved the pasted figures to the right rows in", "stale_copy": "Updated the pasted figure"}


class WebApp(App):
    """Browsers give Python no threads. So work waits in line until the page asks for it: first the tables, then the checks."""

    def __init__(self, folder, results, tell=lambda stage: None):
        self.tell, self.line = tell, []
        super().__init__(folder, results)
        self.remake()

    def later(self, work):
        self.line.append(work)

    def new_files(self):
        pass  # the tables were made first, and the files in a browser do not change

    def work(self, job):
        """Do this now, if it is waiting."""
        if job in self.line:
            self.line.remove(job)
            job()
        return self.state()

    def _make(self):
        self.tell("Making your tables")
        super()._make()

    def state(self):
        return {**super().state(), "unchecked": self.refresh in self.line}

    @property
    def stage(self):
        return self._stage

    @stage.setter
    def stage(self, text):
        self._stage = text
        self.tell(text)

    def refresh(self):
        super().refresh()
        why = {p.name: w for p in sorted(self.folder.rglob("*.xls[xm]")) if (w := unreadable(p))}
        if self.stage == "error" and why:
            self.error = "None of these files could be read. " + " ".join(f"{n}: {w}." for n, w in list(why.items())[:5])
        elif self.stage == "error" and self.view:
            self.error = "The files were read, but the sums could not be checked, so corrections may not work for these files."
        for row in self.view.get("skipped", []):
            if row[0] in why:
                row[1] = why[row[0]]
            elif re.match(r"\w+: ", row[1]):  # the name of a Python error
                row[1] = "this file could not be opened. It may be damaged. Open it in Excel, save a copy and use that"

    def correct(self):
        """Make the approved ready-made corrections in copies. Anything wider needs an assistant."""
        keys = {f["id"]: f["key"] for f in self.view.get("findings", [])}
        yes = [f for f in self.ready().findings if f.fixes and self.decisions.get(keys[f.id], {}).get("choice") == "yes"]
        if not yes:
            raise ToolError("Approve at least one correction first")
        plan = {"changes": [{"title": self._title(f), "steps": [{"do": "correct", "finding": f.id}]} for f in yes],
                "handover": ["Start next month from the corrected copies, so the same mistakes do not come back.", *self._paste_again(yes)]}
        self.seen = [json.dumps(plan, ensure_ascii=False)]  # code wrote these words from the files
        self.deliver(plan)

    def _title(self, f):
        series, period, sheet, r, c, _ = f.fixes[-1]
        book, more = self.ws.folder.series[series][period], len(f.fixes) - 1
        return (f"{DONE.get(f.kind, 'Corrected')} “{book.sheets[sheet].label(r, c)}”, {book.name}"
                + (f" and {more} other place{'s' if more > 1 else ''}" if more else ""))

    def _paste_again(self, chosen):
        """A correction can move figures that people paste into another file. Those pasted copies are now out of date."""
        moved, out = {cell for f in chosen for _, cell, *_ in self.ws.impact(f)}, []
        for h in self.ws.handoffs:
            (s, n, r, c), (to, sheet, *_) = h.src, h.dst
            if moved & {b.cell(n, r + i, c) for b in self.ws.folder.series[s].values() for i in range(h.size)}:
                out.append(f"Figures in “{n}” ({s}) moved. They are pasted by hand into “{sheet}” ({to}), so paste them again.")
        return list(dict.fromkeys(out))


def handle(app, path, body=None):
    """Answer one call from the page. Returns bytes for a file, JSON text for anything else."""
    url, a = urlparse(path), json.loads(body or "{}")
    try:
        if url.path == "/api/state":
            out = app.state()
        elif url.path == "/api/tables":
            out = app.work(app._make)
        elif url.path == "/api/check":
            out = app.work(app.refresh)
        elif url.path == "/api/data":
            out = app.made(0).view()
        elif url.path == "/api/rows":
            q = parse_qs(url.query)
            out = app.rows(q.get("table", [""])[0], q.get("start", ["0"])[0])
        elif url.path in ("/api/data/workbook", "/api/data/package"):
            return app.take(url.path.split("/")[-1])
        elif url.path == "/api/effect":
            out = app.effect(parse_qs(url.query).get("id", [""])[0])
        elif url.path == "/api/decide":
            out = app.decide(set(a["ids"]), a.get("choice"))
        elif url.path == "/api/correct":
            out = app.correct()
        elif url.path == "/api/package":
            return app.package()
        else:
            raise ToolError("Not found")
    except ToolError as e:
        out = {"error": str(e)}
    except Exception as e:  # a fault in one calculation should not end the visit
        out = {"error": f"That did not work for these files ({type(e).__name__}). Nothing was changed."}
    return json.dumps(out, ensure_ascii=False)
