"""Test the formula engine on real workbooks: recalculate every formula and compare with Excel's saved result.

    python bench/real_files.py FOLDER [--pattern "*.xlsx"] [--half development|held-out] [--limit SECONDS] [--jobs N]

Each file is taken on its own. Links to other files use what Excel remembered of them when the file was saved.
`--half` splits the files by a hash of their names, so that changes can be worked on with one half and tested once on the other.
"""
from __future__ import annotations

import argparse
import hashlib
import multiprocessing as mp
import time
import traceback
import warnings
from collections import Counter
from pathlib import Path

from sheets2data.books import Folder, load_book, same
from sheets2data.findings import analyse
from sheets2data.formula import a1
from sheets2data.runtime import ExcelError, Unsure


def one(path, q):
    warnings.simplefilter("ignore")
    n, why, wrong, took, start = Counter(), Counter(), [], {}, time.time()

    def lap(step):
        nonlocal start
        took[step], start = time.time() - start, time.time()
    try:
        b = load_book(path)
    except Exception as e:
        return q.put(("unreadable", {f"{type(e).__name__}: {str(e)[:80]}": 1}, [], [], took))
    lap("load")
    try:
        f = Folder.of(b)
        run = f.run(b.period)
        lap("translate")
        for name, sh in b.sheets.items():
            for (r, c), formula in sh.formulas.items():
                n["formulas"] += 1
                if (b.series, name, r, c) not in run.logic:
                    n["untranslated"] += 1
                    why[f.python(b, name, r, c)[1][:60]] += 1
                    continue
                saved, ours = sh.values.get((r, c)), run.value(b.series, name, r, c)
                if isinstance(ours, Unsure):
                    n["not sure"] += 1
                    why["not sure: " + ours.why[:60]] += 1
                    continue
                if saved is None:
                    n["no saved result"] += 1
                    continue
                ours = ours.code if isinstance(ours, ExcelError) else ours
                ok = same(ours, saved, 1e-7)
                n["matched" if ok else "different"] += 1
                if not ok and len(wrong) < 6:
                    wrong.append((Path(path).name, f"{name}!{a1(r, c)}", formula[:110], str(ours)[:24], str(saved)[:24]))
        lap("calculate")
        found, _ = analyse(f)
        lap("findings")
        q.put((n, why, wrong, [(x.kind, x.cells[0], x.detail[:230]) for x in found], took))
    except Exception as e:
        at = traceback.extract_tb(e.__traceback__)[-1]
        q.put(("crash", {f"{type(e).__name__}: {str(e)[:60]} at {at.name}:{at.lineno} in {Path(path).name}": 1}, [], [], took))


def half(path):
    return "development" if hashlib.sha256(path.name.encode()).digest()[0] % 2 == 0 else "held-out"


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("folder")
    ap.add_argument("--pattern", default="*.xlsx")
    ap.add_argument("--half", choices=["development", "held-out"])
    ap.add_argument("--limit", type=float, default=90, help="seconds for one file")
    ap.add_argument("--jobs", type=int, default=6)
    ap.add_argument("--quiet", action="store_true", help="totals only, nothing from the files themselves")
    a = ap.parse_args()
    files = [f for f in sorted(Path(a.folder).rglob(a.pattern)) if a.half in {None, half(f)}]
    tot, why, bad, status, kinds, slow, took = Counter(), Counter(), [], Counter(), Counter(), [], Counter()
    perfect = with_formulas = 0
    samples, longest = {}, []
    ctx = mp.get_context("spawn")
    todo, live = list(files), []
    while todo or live:
        while todo and len(live) < a.jobs:
            q = ctx.Queue()
            p = ctx.Process(target=one, args=(str(todo[0]), q), name=todo.pop(0).name)
            p.start()
            live.append((p, q, time.time()))
        for item in list(live):
            p, q, t = item
            res = None
            try:
                res = q.get(timeout=0.02)
            except Exception:
                if time.time() - t > a.limit:
                    p.kill()
                    status["too slow"] += 1
                    slow.append(p.name)
                elif p.is_alive():
                    continue
                else:
                    status["process died"] += 1
            live.remove(item)
            if res is None:
                continue
            n, w, wrong, found, steps = res
            took.update(steps)
            longest.append((round(sum(steps.values()), 1), p.name))
            if isinstance(n, str):
                status[n] += 1
                status.update({f"  {k}": v for k, v in w.items()})
                continue
            status["read"] += 1
            tot += n
            why += w
            bad += wrong
            with_formulas += n["formulas"] > 0
            perfect += n["formulas"] > 0 and n["matched"] == n["formulas"]
            for k, cell, d in found:
                kinds[k] += 1
                samples.setdefault(k, []).append((cell, d))
    print(f"{len(files)} files: {dict(status)}" + (f", too slow: {slow}" if slow else ""))
    print("seconds of work:", {k: round(v, 1) for k, v in took.items()}, "slowest:", sorted(longest)[:-4:-1])
    compared = tot["matched"] + tot["different"]
    print(f"{with_formulas} files have formulas, {tot['formulas']:,} in all: {dict(tot)}")
    if compared:
        print(f"worked out {1 - (tot['untranslated'] + tot['not sure']) / tot['formulas']:.2%}; "
              f"of {compared:,} compared, {tot['matched'] / compared:.3%} match Excel")
        print(f"files where every formula matches: {perfect}/{with_formulas}")
    print("findings:", dict(kinds))
    if a.quiet:
        return
    print("not worked out:", why.most_common(40))
    for b in bad[:60]:
        print("  DIFF", b)
    for k, v in samples.items():
        for s in v[:: max(1, len(v) // 4)][:4]:
            print("  FOUND", k, s)


if __name__ == "__main__":
    main()
