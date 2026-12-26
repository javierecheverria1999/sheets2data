"""Write the workbooks' logic as a Python pipeline, and prove it gives Excel's numbers."""
from __future__ import annotations

import ast
import builtins
import keyword
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field

from . import runtime
from .books import Folder, same
from .findings import Handoff
from .formula import a1, parse, to_python
from .runtime import ExcelError, Run, Unsure
from .safe import compile_formula


@dataclass
class Block:
    """Neighbouring cells that share one formula."""
    book: str
    sheet: str
    area: tuple
    source: str
    words: str
    name: str
    grows: bool = False


@dataclass
class Proof:
    period: str
    cells: int = 0      # formula cells in the Excel files
    matched: int = 0
    untranslated: int = 0
    wrong: list = field(default_factory=list)  # (cell, ours, Excel's)


def _marks(sheet, blocks):
    """Where the lines and columns with formulas are: {"row" or "col": {label: (first, last)}}. Only names that appear once."""
    out = {"row": {}, "col": {}}
    for kind, spans, label in (("row", {(b[0], b[2]) for b in blocks}, _row_name), ("col", {(b[1], b[3]) for b in blocks}, _col_name)):
        names = {i: label(sheet, i) for a, z in spans for i in range(a, z + 1)}
        everywhere = Counter(label(sheet, i) for i in range(1, (sheet.rows if kind == "row" else sheet.cols) + 1))
        for a, z in spans:
            if not (sheet.is_list and kind == "row" and z > a):  # the lines of a list are different every month
                out[kind].update({names[i]: (a, z) for i in range(a, z + 1) if names[i] and everywhere[names[i]] == 1})
    return out


def _typed_text(sheet, r, c):
    v = sheet.values.get((r, c))
    return v.strip().lower() if isinstance(v, str) and (r, c) not in sheet.formulas else ""


def _row_name(sheet, r):
    return next((t for c in range(1, min(sheet.cols, 8) + 1) if (t := _typed_text(sheet, r, c))), "")


def _col_name(sheet, c):
    return next((t for r in range(1, min(sheet.rows, 12) + 1) if (t := _typed_text(sheet, r, c))), "")


def moved(marks, sheet):
    """The first named line or column that sits somewhere else in this sheet, or None when the layout matches."""
    for kind, size, label in (("row", sheet.rows, _row_name), ("col", sheet.cols, _col_name)):
        where = defaultdict(list)
        for i in range(1, size + 1):
            where[label(sheet, i)].append(i)
        for name, (a, z) in marks[kind].items():
            if name in where and not any(a <= i <= z for i in where[name]):
                return name
    return None


def _blocks(folder, series):
    """The logic of the latest file, plus {sheet: marks} and {sheet: note about files that differ}."""
    versions = folder.series[series]
    latest = list(versions.values())[-1]
    out, skipped, layout, apart = [], [], {}, {}
    for name, sheet in latest.sheets.items():
        layout[name] = _marks(sheet, [(r, c, r, c) for r, c in sheet.formulas])
        apart[name] = [b.name for b in folder.series[series].values() if name in b.sheets and moved(layout[name], b.sheets[name])]
        versions = {p: b for p, b in folder.series[series].items() if b.name not in apart[name]}
        others = [b.sheets[name] for b in versions.values() if name in b.sheets]
        # The usual formula for each cell across periods, so one month's typed-over cell does not lose the logic.
        usual = {}
        cells = {k for s in others for k in s.formulas if k in s.formulas and (k in sheet.values or k in sheet.formulas)}
        for k in cells:
            votes = Counter(src for b in versions.values() if name in b.sheets and k in b.sheets[name].formulas
                            and (b is latest or b.sheets[name].label(*k) == sheet.label(*k))
                            for src in [folder.python(b, name, *k)[0]])
            if not votes:
                continue
            src = folder.python(latest, name, *k)[0] if k in sheet.formulas else votes.most_common(1)[0][0]
            if src is None:
                skipped.append((latest.cell(name, *k), folder.python(latest, name, *k)[1] if k in sheet.formulas else ""))
            else:
                usual[k] = src
        for b in versions.values():
            if name in b.sheets and any(k in usual and folder.python(b, name, *k)[0] != usual[k] for k in b.sheets[name].formulas):
                apart[name].append(b.name)
        left = set(usual)
        for (r, c) in sorted(usual):
            if (r, c) not in left:
                continue
            src, c2, r2 = usual[r, c], c, r
            while usual.get((r, c2 + 1)) == src and (r, c2 + 1) in left:
                c2 += 1
            while all(usual.get((r2 + 1, k)) == src and (r2 + 1, k) in left for k in range(c, c2 + 1)):
                r2 += 1
            left -= {(i, j) for i in range(r, r2 + 1) for j in range(c, c2 + 1)}
            home = next(b for b in reversed(list(versions.values())) if name in b.sheets and (r, c) in b.sheets[name].formulas)
            ends = [max((q for q, k in s.formulas if k == c and q >= r), default=0) for s in others]
            grows = sheet.is_list and r2 > r + 5 and all(e == s.rows for e, s in zip(ends, others))
            label = home.sheets[name].header(r, c) if r2 > r and c2 == c and home.sheets[name].header(r, c) else home.sheets[name].label(r, c)
            out.append(Block(series, name, (r, c, r2, c2), src, folder.words(home, name, r, c), label, grows))
        layout[name] = _marks(sheet, [b.area for b in out if b.sheet == name])
    return out, skipped, layout, apart


def _plain(text):
    """Words from a file for a comment or a docstring: one line, and nothing that could end it."""
    return " ".join(re.sub(r"[\x00-\x1f\x7f-\x9f\u2028\u2029\ud800-\udfff]", " ", text).replace("\\", "/").replace('""', "''").split())


def _cell(v):
    """Text for a CSV file, which Excel must not take for a formula."""
    return "'" + v if isinstance(v, str) and v[:1] in {"=", "+", "-", "@", "\t", "\r"} else v


def generate(folder: Folder, links: list[Handoff]):
    """Return (Python source, cells that could not be translated)."""
    blocks, skipped, layout, apart = [], [], {}, {}
    for s in folder.series:
        b, sk, marks, other = _blocks(folder, s)
        blocks += b
        skipped += sk
        layout.update({(s, name): m for name, m in marks.items() if m["row"] or m["col"]})
        apart.update({(s, name): files for name, files in other.items() if files})
    lines = ['"""Generated by sheets2data from the Excel files. Each function is one block of matching formulas.',
             "",
             "Run it on a folder with a period's files:  python pipeline.py FOLDER [PERIOD]",
             "In a rule, x(r, c) reads a cell and r-1 means the row above. A file whose own formula differs keeps its own.",
             '"""',
             "from sheets2data.runtime import *  # noqa: F403  Excel's functions",
             "from sheets2data.runtime import compare, div, fail, join, num, power, rule, truth", "",
             "LAYOUT = {}  # where each named line and column belongs, so that moved lines are noticed", ""]
    used = {*keyword.kwlist, *vars(runtime), *dir(builtins)}  # names that would break the generated code

    def name_for(text):
        base = re.sub(r"[^a-z0-9]+", "_", re.sub(r"\[.*?\]", lambda m: "_" + m[0][1:-1], text).lower()).strip("_")[:48] or "value"
        base = f"_{base}" if base[0].isdigit() else base
        name, n = base, 1
        while name in used:
            n += 1
            name = f"{base}_{n}"
        used.add(name)
        return name

    if links:
        lines += ["", "# ---- figures that used to be copied by hand ----", ""]
    kept = []
    for h in links:
        (s2, n2, r2, c2), (s, n, r, c) = h.src, h.dst
        if any(k.dst[:2] == h.src[:2] and k.src[:2] == h.dst[:2] for k in kept):
            continue  # the same figures seen from the other side: following both would go round in a circle
        kept.append(h)
        dr, dc = r2 - r, c2 - c
        lines += [f"@rule({s!r}, {n!r}, {(r, c, r + h.size - 1, c)})",
                  f"def {name_for(f'copy {s2} to {s}')}(x, r, c):",
                  f'    """{_plain(f"{s} › {n} takes these from {s2} › {n2}")}."""',
                  f"    return x({f'r{dr:+d}' if dr else 'r'}, {f'c{dc:+d}' if dc else 'c'}, {n2!r}, {s2!r})", "", ""]
    place = None
    for b in blocks:
        if (b.book, b.sheet) != place:
            place = (b.book, b.sheet)
            lines += ["", f"# ---- {_plain(f'{b.book} › {b.sheet}')} ----", ""]
            if place in apart:
                lines[-1:] = [f"# These are the formulas of the latest file. Some are different in: {_plain(', '.join(apart[place]))}.", ""]
            if place in layout:
                lines += [f"LAYOUT[{place!r}] = {layout[place]!r}", ""]
        r1, c1, r2, c2 = b.area
        doc = _plain(f"{b.name} = {b.words}")
        doc = doc + " " if doc.endswith('"') else doc
        lines += [f"@rule({b.book!r}, {b.sheet!r}, {b.area}{', grows=True' if b.grows else ''})  # {a1(r1, c1)}"
                  + (f":{a1(r2, c2)}" if (r1, c1) != (r2, c2) else "") + (" and down" if b.grows else ""),
                  f"def {name_for(b.name)}(x, r, c):", f'    """{doc}"""', f"    return {b.source}", "", ""]
    lines += ['if __name__ == "__main__":', "    from sheets2data.pipeline import main", "    main(__file__)", ""]
    return "\n".join(lines), skipped


def _load(source, filename="pipeline.py"):
    space = {"__name__": "sheets2data_pipeline"}
    runtime.RULES.clear()
    exec(compile(source, filename, "exec"), space)
    rules = list(runtime.RULES)
    runtime.RULES.clear()
    logic = {f.name: ast.dump(f.body[-1].value) for f in ast.parse(source).body if isinstance(f, ast.FunctionDef)}
    for *_, fn in rules:
        fn.logic = logic.get(fn.__name__)
    return rules, space.get("LAYOUT", {})


def load_rules(source, filename="pipeline.py"):
    return _load(source, filename)[0]


def apply_rules(folder: Folder, period, rules, layout):
    """A period calculated with a pipeline: (run, notes for the person).

    The rules fill in what the files hold as typed numbers. Where a file has a formula of its own that differs, or its
    lines have moved, the file's own formulas are used and a note says so.
    """
    run, own, notes, same_logic = Run(folder.saved_sheets(period), rules), folder.run(period), [], {}
    away = {place: line for place, marks in layout.items() if (b := folder.at(place[0], period)) and place[1] in b.sheets
            and (line := moved(marks, b.sheets[place[1]]))}
    for (s, name), line in away.items():
        run.logic = {k: fn for k, fn in run.logic.items() if k[:2] != (s, name)}
        notes.append(f"{folder.at(s, period).name}: {line!r} on {name} is not where it was. This sheet uses its own formulas")
    differ = Counter()
    for k, fn in own.logic.items():
        rule = run.logic.get(k)
        src = folder.python(folder.at(k[0], period), k[1], *k[2:])[0]
        if rule and (src, rule) not in same_logic:
            same_logic[src, rule] = ast.dump(ast.parse(src, mode="eval").body) == rule.logic
        if not rule or not same_logic[src, rule]:
            run.logic[k] = fn
            differ[k[:2]] += k[:2] not in away
    notes += [f"{folder.at(s, period).name}: {n} formula{'s' if n > 1 else ''} on {name} differ{'' if n > 1 else 's'} from the pipeline. "
              "The file's own were used" for (s, name), n in differ.items() if n]
    return run, notes


def prove(folder: Folder, rules=None) -> list[Proof]:
    """Recalculate every formula of every file from the inputs and compare with Excel's saved result.

    Each file is worked out with its own formulas, because lines can move from one month to the next.
    """
    out = []
    for period in folder.periods:
        p, run = Proof(period), folder.run(period)
        for series in folder.series:
            b = folder.at(series, period)
            if b is None or b.period != period and period != folder.periods[0]:
                continue  # an undated file is counted once
            for name, sh in b.sheets.items():
                for (r, c) in sh.formulas:
                    p.cells += 1
                    if (series, name, r, c) not in run.logic:
                        p.untranslated += 1
                        continue
                    ours, theirs = run.value(series, name, r, c), sh.values.get((r, c))
                    if isinstance(ours, Unsure):
                        p.untranslated += 1
                        continue
                    ours = ours.code if isinstance(ours, ExcelError) else ours
                    if same(ours, theirs):
                        p.matched += 1
                    else:
                        p.wrong.append((b.cell(name, r, c), ours, theirs))
        out.append(p)
    return out


def _edit(folder, run, fix):
    series, period, sheet, r, c, new = fix
    if isinstance(new, tuple):
        _, s2, n2, r2, c2 = new
        run.logic[series, sheet, r, c] = lambda x, _r, _c: x(r2, c2, n2, s2)
    else:
        src = to_python(parse(new), r, c)
        run.logic[series, sheet, r, c] = compile_formula(src)


def impact(folder: Folder, rules, fixes):
    """What changes downstream when these cells are corrected: [(period, cell, label, before, after)].

    `rules` is no longer needed: every file is worked out with its own formulas.
    """
    by_period = defaultdict(list)
    for f in fixes:
        by_period[f[1] or folder.periods[-1]].append(f)
    out = []
    for period, fs in sorted(by_period.items()):
        before, after = folder.run(period), folder.run(period)
        for f in fs:
            _edit(folder, after, f)
        for key in sorted(after.logic, key=str):
            s, name, r, c = key
            a, z = before.value(*key), after.value(*key)
            if isinstance(a, ExcelError) or isinstance(z, ExcelError) or same(a, z):
                continue
            book = folder.at(s, period)
            out.append((period, book.cell(name, r, c), book.sheets[name].label(r, c), a, z))
    return out


def main(script):
    """Run a generated pipeline on a folder and write every calculated figure to CSV."""
    import csv
    import sys
    from pathlib import Path
    if len(sys.argv) < 2:
        sys.exit("usage: python pipeline.py FOLDER [PERIOD]")
    folder = Folder(sys.argv[1])
    if not folder.periods:
        sys.exit(f"no .xlsx files in {sys.argv[1]}")
    period = sys.argv[2] if len(sys.argv) > 2 else folder.periods[-1]
    rules, layout = _load(Path(script).read_text("utf-8"), script)
    missing = {b for b, *_ in rules} - {s for s in folder.series if folder.at(s, period)}
    if missing:
        sys.exit(f"{period}: missing files for {', '.join(sorted(missing))}. Nothing was written")
    run, notes = apply_rules(folder, period, rules, layout)
    print(*notes, sep="\n", end="\n" if notes else "")
    out = Path(script).with_name(f"results_{period}.csv")
    errors = 0
    with open(out, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["report", "sheet", "cell", "name", "value"])
        for (s, name, r, c) in sorted(run.logic):
            sh = folder.at(s, period).sheets[name]
            if sh.is_list:
                continue
            v = run.value(s, name, r, c)
            errors += isinstance(v, ExcelError)
            label = sh.label(r, c)
            w.writerow([_cell(s), _cell(name), a1(r, c), _cell(label), v.code if isinstance(v, ExcelError) else _cell(v)])
    print(f"{period}: wrote {out}" + (f" ({errors} cells show errors)" if errors else ""))
