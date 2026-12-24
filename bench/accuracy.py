"""How many of the problems found in real workbooks are genuine? Draw a fixed sample to judge, then score the judgements.

    python bench/accuracy.py sample FINCH_FOLDER SPREADSHEETBENCH_FOLDER --half held-out -n 70 -o PRIVATE_FOLDER
    python bench/accuracy.py score bench/labels/held_out.csv

`sample` splits the workbooks in two by a hash of the file name, keeping versions of the same workbook together, and
draws from one half. Its output quotes the workbooks, so keep it out of the repo. A labels file holds only file ids,
cell addresses, kinds and verdicts.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import math
import multiprocessing as mp
import random
import re
import time
import warnings
from collections import Counter, defaultdict
from pathlib import Path

from finsheet import books
from finsheet.findings import WRONG, analyse

VERDICTS = ("genuine", "harmless", "false alarm", "cannot tell")
LIMIT = 600  # seconds per file


def file_id(path):
    """'finch/104_src_0' or 'sb/48982': enough to find the public file again, and nothing about what is in it."""
    path = Path(path)
    return f"sb/{path.parent.name}" if path.stem.endswith("_init") else f"finch/{path.stem}"


def alone(book):
    """A folder holding just this workbook."""
    f = books.Folder.__new__(books.Folder)
    book.period = "x"
    f.series, f.skipped, f._python, f.path = {book.series: {"x": book}}, [], {}, book.path.parent
    return f


def words(book):
    """The distinct texts in a workbook, as hashes. Versions of one workbook share most of them."""
    return {hash_(v.strip().lower()) for sh in book.sheets.values() for v in sh.values.values()
            if isinstance(v, str) and len(v.strip()) > 2}


def hash_(text):
    return int(hashlib.sha256(text.encode()).hexdigest()[:12], 16)


def _one(path, q):
    warnings.simplefilter("ignore")
    try:
        book = books.load_book(path)
        q.put((words(book), None))
        q.put((None, [(f.kind, f.cells, f.detail) for f in analyse(alone(book))[0]]))
    except Exception as e:
        q.put((None, f"{type(e).__name__}: {e}"))


def read_all(paths, workers=6):
    """{file id: (words, findings or the reason there are none)}"""
    ctx, todo, live, out = mp.get_context("spawn"), list(paths), [], {}
    while todo or live:
        while todo and len(live) < workers:
            path, q = todo.pop(0), ctx.Queue()
            p = ctx.Process(target=_one, args=(str(path), q))
            p.start()
            live.append([p, q, path, time.time(), set()])
        time.sleep(0.02)
        for item in list(live):
            p, q, path, start, seen = item
            alive = p.is_alive()  # asked first, so that a last message is never missed
            result = None
            while not q.empty():
                got, found = q.get()
                item[4] = seen = seen if got is None else got
                result = found if got is None else result
            if result is None and alive and time.time() - start < LIMIT:
                continue
            if alive and result is None:
                p.kill()
            out[file_id(path)] = (seen, result if result is not None else "too slow" if alive else "process died")
            live.remove(item)
    return out


def groups(texts):
    """{file id: first id of its group}. Two workbooks sharing most of their texts are versions of one."""
    parent = {k: k for k in texts}

    def root(k):
        while parent[k] != k:
            k = parent[k]
        return k
    ids = sorted(texts)
    for i, a in enumerate(ids):
        for b in ids[i + 1:]:
            small = min(len(texts[a]), len(texts[b]))
            if small >= 5 and len(texts[a] & texts[b]) >= 0.5 * small:
                x, y = sorted((root(a), root(b)))
                parent[y] = x
    return {k: root(k) for k in ids}


def half(group):
    return "development" if hash_(group) % 2 else "held-out"


def once(findings):
    """A problem repeated in several versions of one workbook counts once."""
    out = {}
    for f in findings:
        out.setdefault((f["group"], f["kind"], re.sub(r"\d+[ _]src[ _]\d+(\.xlsx)?", "", f["detail"])), f)
    return list(out.values())


def draw(findings, n, seed):
    """Take kinds in turn, so rare ones are represented, with at most two findings from any workbook and its versions."""
    rng, by_kind, used, out = random.Random(seed), defaultdict(list), Counter(), []
    for f in sorted(findings, key=lambda f: (f["kind"], f["file"], sorted(f["cells"]))):
        by_kind[f["kind"]].append(f)
    for pool in by_kind.values():
        rng.shuffle(pool)
    while len(out) < n and any(by_kind.values()):
        for kind in sorted(by_kind):
            pool = by_kind[kind]
            while pool and used[pool[-1]["group"]] >= 2:
                pool.pop()
            if pool and len(out) < n:
                out.append(pool.pop())
                used[out[-1]["group"]] += 1
    return out


def sample(args):
    paths = sorted(p for folder in args.folders for p in Path(folder).rglob("*.xlsx")
                   if "_init" in p.stem or "_src_" in p.stem)
    read = read_all(paths)
    group = groups({k: w for k, (w, _) in read.items()})
    mine = sorted(k for k in read if half(group[k]) == args.half)
    failed = {k: read[k][1] for k in mine if isinstance(read[k][1], str)}
    found = [{"file": k, "group": group[k], "kind": kind, "cells": cells, "detail": detail}
             for k in mine if k not in failed for kind, cells, detail in read[k][1]]
    unique = once(found)
    chosen = draw(unique, args.n, args.seed)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    (out / "sample.json").write_text(json.dumps(chosen, indent=1, ensure_ascii=False), "utf-8")
    (out / "all.json").write_text(json.dumps(found, indent=1, ensure_ascii=False), "utf-8")
    counts = Counter(f["kind"] for f in unique)
    with open(out / "labels.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["file", "kind", "cell", "found in half", "verdict"])
        for f in chosen:
            w.writerow([f["file"], f["kind"], f["cells"][0].rsplit("!", 1)[-1], counts[f["kind"]], ""])
    print(f"{len(read)} workbooks, {len(set(group.values()))} after grouping versions; {len(mine)} in the {args.half} half, "
          f"{len(mine) - len(failed)} of them read. Not read: {failed}")
    print(f"{len(found)} findings in {len({f['file'] for f in found})} workbooks: {len(unique)} after counting a problem "
          f"once per group of versions: {dict(counts.most_common())}")
    print(f"{len(chosen)} drawn from {len({f['file'] for f in chosen})} workbooks into {out}")


def wilson(k, n, z=1.96):
    """95% interval for a share, which behaves well for small samples."""
    if not n:
        return 0.0, 1.0
    p, d = k / n, 1 + z * z / n
    mid, wide = (p + z * z / (2 * n)) / d, z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n)) / d
    return max(0.0, mid - wide), min(1.0, mid + wide)


def score(args):
    rows = list(csv.DictReader(open(args.labels, encoding="utf-8")))
    bad = [r for r in rows if r["verdict"] not in VERDICTS]
    if bad:
        raise SystemExit(f"{len(bad)} rows have no verdict from {VERDICTS}: {bad[0]}")
    line = "| {} | {} | {} | {} | {} | {} | {} | {} |".format
    print(line("Kind", "Found", "Judged", *(v.capitalize() for v in VERDICTS), "Genuine, 95% interval"))
    print("|---|" + "---:|" * 7)
    kinds, weighted, total = defaultdict(list), 0.0, 0
    for r in rows:
        kinds[r["kind"]].append(r)

    def show(name, found, rs):
        n = Counter(r["verdict"] for r in rs)
        low, high = wilson(n["genuine"], len(rs))
        print(line(name, found, len(rs), *(n[v] for v in VERDICTS), f"{n['genuine'] / len(rs):.0%} ({low:.0%} to {high:.0%})"))
        return n["genuine"] / len(rs)
    for kind in sorted(kinds, key=lambda k: -len(kinds[k])):
        found = int(kinds[kind][0]["found in half"])
        weighted += show(kind, found, kinds[kind]) * found
        total += found
    show("**All**", total, rows)
    for name, rs in (("can make a figure wrong", [r for r in rows if r["kind"] in WRONG]),
                     ("risk or process", [r for r in rows if r["kind"] not in WRONG]),
                     ("company files (Finch)", [r for r in rows if r["file"].startswith("finch")]),
                     ("forum questions (SpreadsheetBench)", [r for r in rows if r["file"].startswith("sb")])):
        if rs:
            show(name, "", rs)
    print(f"\nWeighted by how often each kind was found: {weighted / total:.0%} genuine. "
          f"{len({r['file'] for r in rows})} workbooks in the sample.")


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = p.add_subparsers(dest="do", required=True)
    s = sub.add_parser("sample")
    s.add_argument("folders", nargs="+")
    s.add_argument("--half", choices=("development", "held-out"), required=True)
    s.add_argument("-n", type=int, default=70)
    s.add_argument("--seed", type=int, default=2025)
    s.add_argument("-o", "--out", required=True)
    s.set_defaults(run=sample)
    s = sub.add_parser("score")
    s.add_argument("labels")
    s.set_defaults(run=score)
    args = p.parse_args()
    args.run(args)


if __name__ == "__main__":
    main()
