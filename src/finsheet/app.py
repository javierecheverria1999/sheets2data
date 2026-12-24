"""The local app: one small server that keeps the files in memory, shows a page, and passes work to an assistant.

It listens on this computer only. The page and the command line both need the key in results/.server.json, so other
websites and programs that do not have it cannot use the server.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import hmac
import io
import json
import os
import re
import secrets
import shutil
import sys
import threading
import time
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from socketserver import TCPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from .books import files_in, split_name
from .delivery import deliver
from .findings import WRONG
from .report import build
from .safe import Unsafe
from .tools import ToolError, Workspace, call, check_plan, show_figure, unknown_figures

PAGE = Path(__file__).parent / "data" / "app.html"
IDLE_HOURS = 12
CHECK_SECONDS = 15
CHOICES = {"yes", "fine", "unsure"}


_ONCE = set("""typed_over stale_copy error_cell wrong_total failed_check text_number broken_link repeated_row text_date odd_date size_slip
    sign_slip opening_gap not_counted big_jump not_updated files_disagree""".split())


def finding_key(f):
    """A name for a finding that survives new months and new rows, so 'meant to be like that' is remembered."""
    if f.kind in {"name_mismatch", "not_in_list"}:
        place = f.detail
    else:
        file, _, rest = f.cells[0].partition(" › ")
        series, period = split_name(Path(file).stem)
        if f.kind == "buried_number":  # the cell moves as the list grows
            rest = re.sub(r"\d+$", "", rest)
        once = f.kind in _ONCE  # last month's answer says nothing about this month
        place = f"{series}{f' {period}' if once else ''} › {rest}"
    return f"{f.kind}: {place}"


def activity_text(name, a):
    """What the assistant is doing, in plain words."""
    return {"overview": "Listing the files and how they connect", "problems": "Going through the problems found",
            "effect": f"Working out what changes if {a.get('finding')} is corrected",
            "read": f"Reading {a.get('sheet')} in {a.get('file')}",
            "trace": f"Following {a.get('sheet')} {a.get('cell')} in {a.get('file')}",
            "calc": f"Calculating from {a.get('sheet')} in {a.get('file')}",
            "search": f"Looking for “{a.get('text')}”",
            "compare": f"Comparing the months of {a.get('report')}"}.get(name, name)


class App:
    def __init__(self, folder, results):
        self.folder = Path(folder).resolve()
        tag = hashlib.sha256(str(self.folder).encode()).hexdigest()[:6]
        self.out = Path(results).resolve() / f"{re.sub(r'[^A-Za-z0-9_-]+', '-', self.folder.name) or 'files'}-{tag}"
        self.out.mkdir(parents=True, exist_ok=True)
        (self.out / ".finsheet").touch()  # so the copies made here are not read as if they were the person's files
        self.lock, self.news = threading.RLock(), threading.Condition()
        self.ws, self.stage, self.error, self.signature = None, "Starting", "", None
        self.activity, self.listening, self.used = [], 0, time.time()
        saved = self._load("session.json")
        kept = lambda k, kind: v if isinstance(v := saved.get(k), kind) else kind()  # noqa: E731
        self.decisions = {k: d for k, d in kept("decisions", dict).items() if isinstance(d, dict) and d.get("choice") in CHOICES}
        self.chat = [m for m in kept("chat", list) if isinstance(m, dict) and {"who", "text", "sent"} <= m.keys()]
        self.seen = [t for t in kept("seen", list) if isinstance(t, str)]
        self.view = {}
        self.plan = self.done = None
        self.later(self.refresh)

    def later(self, work):
        """Do this without making the page wait."""
        threading.Thread(target=work, daemon=True).start()

    # ---- files on disk ----

    def _load(self, name):
        """A saved file, or {}. A damaged one is set aside, not overwritten."""
        path = self.out / name
        try:
            data = json.loads(path.read_text("utf-8"))
            if isinstance(data, dict):
                return data
        except FileNotFoundError:
            return {}
        except (OSError, ValueError, RecursionError):
            pass
        try:
            path.replace(path.with_suffix(".damaged.json"))
        except OSError:
            pass
        return {}

    def _save(self, name, data):
        with self.news:  # two tabs can save at once
            tmp = self.out / (name + ".tmp")
            tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), "utf-8")
            for wait in (0.05, 0.2, 0.5, None):
                try:
                    return tmp.replace(self.out / name)
                except PermissionError:  # Windows, while a virus scanner or backup reads the file
                    if wait is None:
                        raise
                    time.sleep(wait)

    def save(self):
        with self.news:
            self._save("session.json", {"decisions": self.decisions, "chat": self.chat, "seen": self.seen[-400:]})

    def _signature(self):
        out = []
        for f in files_in(self.folder, ".xlsx", ".xlsm"):
            try:
                st = f.stat()
                out.append([str(f.relative_to(self.folder)), st.st_mtime_ns, st.st_size])
            except OSError:
                pass  # removed while we looked
        return out

    def refresh(self):
        """Read the folder, and read it again whenever a file changes."""
        with self.lock:
            now = self._signature()
            if now == self.signature:
                return
            changed, self.signature, self.error, self.ws, self.view = self.signature is not None, now, "", None, {}
            self.plan = self.done = None
            if changed:
                self.seen, self.activity = [], []
            try:
                self.stage = "Reading your files"
                ws = Workspace(self.folder)
                self.stage = "Looking for problems"
                view = self._describe(ws)
                self.ws, self.view = ws, view
                old, made = self._load("plan.json"), self._load("delivery.json")
                self.plan = old["plan"] if old.get("signature") == now and not [
                    b for b in check_plan(ws, old.get("plan"), "") if not b.startswith("The figure")] else None
                self.done = made["record"] if made.get("signature") == now and self._folder(made.get("record")) else None
                self._forget_outdated()
                self.stage = "Checking the sums"
                view["proof"] = {"cells": sum(p.cells for p in ws.proof), "matched": sum(p.matched for p in ws.proof),
                                 "untranslated": sum(p.untranslated for p in ws.proof)}
                (self.out / "pipeline.py").write_text(ws.pipeline[0], "utf-8")
                self.stage = "ready"
            except SystemExit as e:
                self.stage, self.error = "error", str(e) if str(e).startswith("None of") else (
                    "There are no .xlsx files in this folder yet. Put some in and this page will read them.")
            except Unsafe as e:
                self.stage, self.error = "error", f"{e}."
            except Exception as e:
                self.stage, self.error = "error", f"Something went wrong while reading the files ({type(e).__name__}: {e})"

    def _describe(self, ws):
        reports = [{"name": s, "files": [b.name for b in v.values()]} for s, v in ws.folder.series.items()]
        return {
            "reports": reports,
            "links": [vars(x) for x in ws.links],
            "findings": [{"id": f.id, "key": finding_key(f), "kind": f.kind, "title": f.title, "detail": f.detail, "cells": f.cells[:12],
                          "wrong": f.kind in WRONG, "fixable": bool(f.fixes)} for f in ws.findings],
            "skipped": [list(x) for x in ws.folder.skipped] + [[b.name, p] for b in ws.folder.books for p in b.problems],
        }

    # ---- the page ----

    def state(self):
        if self.stage in {"ready", "error"} and self._signature() != self.signature and self.lock.acquire(blocking=False):
            self.lock.release()
            self.later(self.refresh)
        return {"folder": self.folder.name, "stage": self.stage, "error": self.error, **self.view, "plan": self.plan, "delivery": self.done,
                "approved": sorted({a["key"] for a in self.approved().values()}),
                "decisions": self.decisions, "chat": self.chat[-60:], "activity": self.activity[-8:],
                "listening": self.listening > 0, "busy": bool(self.activity) and time.time() - self.activity[-1]["at"] < 45}

    def effect(self, fid):
        with self.lock:
            f = self.ready().finding(fid)
            if f is None:
                raise ToolError("That finding is no longer there")
            return [[f"{lab} ({p})" if p else lab, cell, show_figure(a), show_figure(z)] for p, cell, lab, a, z in self.ws.impact(f)]

    def items(self):
        """Everything a person can decide on, by id: findings, as the plan words them, and plan ideas that have none."""
        out = {f["id"]: {"key": f["key"], "title": f["title"], "detail": f["detail"], "own": f["detail"], "files": {c.split(" › ")[0] for c in f["cells"]}}
               for f in self.view.get("findings", [])}
        for i in (self.plan or {}).get("improvements", []):
            said = {"title": i["title"], "detail": i["how"]}
            files = {f for c in i["evidence"] if (f := re.split(r"\s*[›>/!]", c)[0].strip())}
            if not i["findings"]:
                out["idea: " + i["title"]] = {"key": "idea: " + i["title"], "own": i["how"], "files": files, **said}
            for f in out.keys() & set(i["findings"]):
                out[f] = {**out[f], **said, "files": out[f]["files"] | files}
        return out

    def approved(self):
        """What the person said yes to, in the words they saw. A yes to other words does not count."""
        out = {}
        for i, item in self.items().items():
            d = self.decisions.get(item["key"], {})
            if d.get("choice") == "yes" and d.get("detail") in {item["detail"], item["own"]}:
                out[i] = {**item, "at": d.get("at", "")}
        return out

    def _forget_outdated(self):
        """Ask again when a proposal changed after it was approved. Returns the titles."""
        ok, gone = self.approved(), []
        with self.news:
            for i, item in self.items().items():
                if i not in ok and self.decisions.get(item["key"], {}).get("choice") == "yes":
                    del self.decisions[item["key"]]
                    gone.append(item["title"])
            if gone:
                self.save()
        return list(dict.fromkeys(gone))

    def _folder(self, record):
        """Where a delivery is kept, if it still is."""
        name = record.get("folder") if isinstance(record, dict) else None
        return path if isinstance(name, str) and Path(name).name == name and (path := self.out / "deliveries" / name).is_dir() else None

    def decide(self, ids, choice):
        if choice and choice not in CHOICES:
            raise ToolError("Unknown choice")
        now = dt.datetime.now().astimezone().isoformat(sep=" ", timespec="seconds")
        with self.news:
            for i, item in self.items().items():
                if i in ids:
                    if choice:
                        self.decisions[item["key"]] = {"choice": choice, "title": item["title"], "detail": item["detail"], "at": now}
                    else:
                        self.decisions.pop(item["key"], None)
            self.save()

    def deliver(self, plan):
        self.refresh()
        with self.lock:
            ws, approved = self.ready(), self.approved()
            # Every delivery is kept in its own folder, named by the time it was made.
            name, n = (stamp := dt.datetime.now().strftime("%Y-%m-%d %H.%M.%S")), 1
            while (self.out / "deliveries" / name).exists():
                name, n = f"{stamp} ({n})", n + 1
            record = deliver(ws, plan, self.out / "deliveries" / name, self.known(), approved)
            if self._signature() != self.signature:
                shutil.rmtree(self.out / "deliveries" / name, ignore_errors=True)
                raise ToolError("The original files changed while this was being made. Run the same command again")
            self.done = {**record, "folder": name, "approved": sorted({a["key"] for a in approved.values()})}
            self._save("delivery.json", {"signature": self.signature, "record": self.done, "plan": plan})
            self.activity, d = [], self.done
        calculated = [f for f in d["figures"] if f[4]]
        lines = [f"Delivered on the page: {', '.join(d['files'])}", f"{d['edited']} cells edited. {len(calculated)} calculated figures changed, "
                 f"{d['kept']} figures are exactly as before.", "Check that every change below is intended. If not, correct the steps and deliver again:"]
        lines += [f"  {b} ({a}): {x} -> {y}" for a, b, x, y, _ in calculated[:80]]
        lines += [f"  and {len(calculated) - 80} more"] * (len(calculated) > 80)
        lines += [f"Could not be recalculated here: {u}" for u in d["unchecked"][:20]] + [f"Not carried over: {x}" for x in d["losses"]]
        lines += [f"{d['unknown']:,} other formulas in these files could not be recalculated here"] * bool(d["unknown"])
        lines += [f"Kept, but may look different: {x}" for x in d["rebuilt"]] + [f"Tell the person: {x}" for x in d["outside"]]
        self.seen.append("\n".join(lines))
        self.save()
        return "\n".join(lines)

    def package(self):
        """The delivered files as one zip."""
        folder = self._folder(self.done)
        if not folder:
            raise ToolError("Nothing has been delivered yet")
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for f in sorted(folder.iterdir()):
                z.write(f, f.name)
        return buf.getvalue()

    def say(self, who, text):
        with self.news:
            self.chat.append({"who": who, "text": text, "sent": who != "you"})
            self.save()
            self.news.notify_all()

    # ---- the assistant ----

    def ready(self):
        if self.ws is None:
            raise ToolError(self.error or f"{self.stage}. Try again in a moment")
        return self.ws

    def tool(self, name, args):
        self.refresh()
        with self.lock:
            text, error = call(self.ready(), name, args)
            if not error:
                self.activity = [*self.activity[-60:], {"text": activity_text(name, args), "at": time.time()}]
                if text not in self.seen:
                    self.seen.append(text)
                    self.save()
            return text, error

    def known(self):
        return "\n".join([*self.seen, *(m["text"] for m in self.chat if m["who"] == "you")])

    def submit(self, plan):
        self.refresh()
        with self.lock:
            bad = check_plan(self.ready(), plan, self.known())
            if bad:
                return "Not accepted. Correct these and submit again:\n- " + "\n- ".join(bad), True
            self.plan, self.activity = plan, []
            again = self._forget_outdated()
            self._save("plan.json", {"signature": self.signature, "plan": plan})
            (self.out / "report.html").write_text(build(self.ws, plan, "your assistant"), "utf-8")
            return f"Accepted. The page now shows the plan. A copy is in {self.out / 'report.html'}" + (
                f"\nThese changed after they were approved, so they must decide again: {'; '.join(again)}" if again else ""), False

    def reply(self, text):
        if bad := unknown_figures([text], self.known()):
            return "Not sent. Correct these and reply again:\n- " + "\n- ".join(bad), True
        self.activity = []
        self.say("assistant", text)
        return "Sent. The page shows it", False

    def decided(self):
        names = {"yes": "APPROVED, make this change", "fine": "leave it, it is meant to be like that", "unsure": "not sure yet, do not change it"}
        rows = [f"{i}: {names[d['choice']]} ({item['title']})" for i, item in self.items().items() if (d := self.decisions.get(item["key"]))]
        return "\n".join(rows) or "nothing decided yet"

    def wait(self, seconds):
        """Hold until the person sends something. Returns "" if they have not."""
        end = time.time() + seconds
        with self.news:
            self.listening += 1
            try:
                while True:
                    new = [m for m in self.chat if m["who"] == "you" and not m["sent"]]
                    if new:
                        for m in new:
                            m["sent"] = True
                        self.save()
                        return "The person wrote on the page:\n" + "\n---\n".join(m["text"] for m in new) + \
                            f"\n\nTheir decisions so far:\n{self.decided()}"
                    if (left := end - time.time()) <= 0:
                        return ""
                    self.news.wait(left)
            finally:
                self.listening -= 1


class Handler(BaseHTTPRequestHandler):
    app: App
    key: str
    protocol_version = "HTTP/1.1"
    timeout = 60  # a connection that says nothing for this long is closed

    def log_message(self, *a):
        pass

    def _send(self, code, body, kind="application/json"):
        data = body if isinstance(body, bytes) else (body if isinstance(body, str) else json.dumps(body, ensure_ascii=False)).encode()
        self.send_response(code)
        for k, v in {"Content-Type": kind + ("; charset=utf-8" if "zip" not in kind else ""), "Content-Length": str(len(data)),
                     "Cache-Control": "no-store", "X-Content-Type-Options": "nosniff", "X-Frame-Options": "DENY", "Referrer-Policy": "no-referrer",
                     "Content-Security-Policy": "default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; connect-src 'self'; "
                                                "img-src data:; base-uri 'none'; form-action 'none'; frame-ancestors 'none'"}.items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def _refused(self, needs_key=True):
        port = self.server.server_address[1]
        if self.headers.get("Host") not in {f"127.0.0.1:{port}", f"localhost:{port}"}:
            return "Wrong address"
        if needs_key and not hmac.compare_digest(self.headers.get("X-Finsheet", "").encode(), self.key.encode()):
            return "Open the page again from the link your assistant gave you"
        return ""

    def do_GET(self):
        url = urlparse(self.path)
        if url.path == "/":
            why = self._refused(needs_key=False)
            return self._send(403, why, "text/plain") if why else self._send(200, PAGE.read_bytes(), "text/html")
        if why := self._refused():
            return self._send(403, {"error": why})
        self.app.used = time.time()
        try:
            if url.path == "/api/state":
                return self._send(200, self.app.state())
            if url.path == "/api/effect":
                return self._send(200, self.app.effect(parse_qs(url.query).get("id", [""])[0]))
        except ToolError as e:
            return self._send(400, {"error": str(e)})
        except Exception as e:
            return self._send(500, {"error": f"{type(e).__name__}: {e}"})
        self._send(404, {"error": "Not found"})

    def do_POST(self):
        try:
            size = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            size = -1
        why = self._refused() or ("" if 0 <= size <= 5_000_000 else "Too large")
        if why:
            self.close_connection = True
            return self._send(403, {"error": why})
        app, app.used = self.app, time.time()
        try:
            a = json.loads(self.rfile.read(size) or b"{}")
            text = lambda k: str(a.get(k) or "").strip()  # noqa: E731
            if self.path == "/api/decide":
                app.decide(set(a["ids"]), a.get("choice"))
                return self._send(200, {})
            if self.path == "/api/message":
                if text("text"):
                    app.say("you", text("text")[:20_000])
                return self._send(200, {})
            if self.path == "/api/package":
                return self._send(200, app.package(), "application/zip")
            if self.path in {"/cli/tool", "/cli/submit", "/cli/reply"}:
                out, error = (app.tool(a["name"], a["args"]) if self.path == "/cli/tool" else
                              app.submit(a["plan"]) if self.path == "/cli/submit" else app.reply(text("text")))
                return self._send(200, {"text": out, "error": error})
            if self.path == "/cli/deliver":
                return self._send(200, {"text": app.deliver(a["plan"]), "error": False})
            if self.path == "/cli/wait":
                return self._send(200, {"text": app.wait(min(float(a.get("seconds", 20)), 60))})
            if self.path == "/cli/decided":
                return self._send(200, {"text": app.decided()})
            if self.path == "/cli/stop":
                self._send(200, {})
                threading.Thread(target=self.server.shutdown, daemon=True).start()
                return None
        except ToolError as e:
            return self._send(400, {"error": str(e)})
        except (ValueError, KeyError, TypeError) as e:
            return self._send(400, {"error": f"Bad request: {e}"})
        except Exception as e:
            return self._send(500, {"error": f"{type(e).__name__}: {e}"})
        self._send(404, {"error": "Not found"})


class Server(ThreadingHTTPServer):
    def server_bind(self):
        """Python's own version also looks up the computer's name, which nothing here uses and which took 35 seconds on one Mac."""
        TCPServer.server_bind(self)
        self.server_name, self.server_port = self.server_address[:2]


def run(folder, results, port=0):
    """Serve until stopped, replaced or left alone. Writes the address and key to results/.server.json."""
    results = Path(results).resolve()
    results.mkdir(parents=True, exist_ok=True)
    try:
        results.chmod(0o700)  # other users of this computer cannot look inside
    except OSError:
        pass  # a shared drive decides this itself
    app, key = App(folder, results), secrets.token_urlsafe(24)
    handler = type("LocalHandler", (Handler,), {"app": app, "key": key})
    server = Server(("127.0.0.1", port), handler)
    server.daemon_threads = True
    info, tmp = results / ".server.json", results / ".server.tmp"
    tmp.unlink(missing_ok=True)
    fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    with os.fdopen(fd, "w") as f:
        json.dump({"port": server.server_address[1], "key": key, "folder": str(app.folder), "pid": os.getpid()}, f)
    tmp.replace(info)

    def idle():
        while time.time() - app.used < IDLE_HOURS * 3600:
            time.sleep(CHECK_SECONDS)
            try:
                if json.loads(info.read_text("utf-8"))["key"] != key:
                    break  # a newer app has taken over
            except FileNotFoundError:
                break
            except (OSError, ValueError, KeyError, TypeError):
                pass
        server.shutdown()
    threading.Thread(target=idle, daemon=True).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        try:
            if json.loads(info.read_text())["key"] == key:
                info.unlink()
        except (OSError, ValueError, KeyError):
            pass


if __name__ == "__main__":
    run(sys.argv[1], sys.argv[2])
