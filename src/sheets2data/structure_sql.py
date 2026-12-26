"""Make the database, prove it against Excel, and write it out: SQLite, CSV, schema.sql and a data dictionary."""
from __future__ import annotations

import csv
import datetime as dt
import io
import json
import re
import shutil
import sqlite3
import time
import zipfile
from collections import Counter, defaultdict
from dataclasses import replace
from pathlib import Path

from .books import Folder, same
from .formula import Unsupported, a1
from .periods import fold
from .safe import Unsafe, compile_formula
from .runtime import ERRORS, Cells, ExcelError, Unsure
from .structure import LEFT
from .structure_find import _col, kind, pattern
from .structure_link import NUMBERS, Data, Field, snake

SOURCE = [("source_file", "TEXT"), ("source_sheet", "TEXT"), ("source_row", "INTEGER")]
ABOUT = {
    "about_files": ("Every file, the report and period it was taken for, and whether it was used.",
                    "file TEXT, report TEXT, period TEXT, used BOOLEAN, note TEXT", "file"),
    "about_sheets": ("Every sheet, how many figures it has and where they went.",
                     "file TEXT, sheet TEXT, figures INTEGER, in_data INTEGER, in_headers INTEGER, left_out INTEGER, status TEXT, note TEXT", "file, sheet"),
    "about_columns": ("Where each column comes from on each sheet.",
                      "table_name TEXT, column_name TEXT, header TEXT, source_file TEXT, source_sheet TEXT, excel_column TEXT", ""),
    "about_left_out": ("Every cell that is not in the data tables and is not a header, with its value and the reason.",
                       "source_file TEXT, source_sheet TEXT, cell TEXT, value NUMERIC, text TEXT, reason TEXT, table_name TEXT, line TEXT, "
                       "column_header TEXT, formula TEXT", "source_file, source_sheet, cell"),
    "about_headers": ("The header cells. They became the names of columns, or values such as a month.",
                      "source_file TEXT, source_sheet TEXT, cell TEXT, value NUMERIC, text TEXT, table_name TEXT", "source_file, source_sheet, cell"),
    "about_filled": ("Cells that are empty in Excel and took the value above them, because it is typed only on the first row of each group.",
                     "table_name TEXT, column_name TEXT, source_file TEXT, source_sheet TEXT, cell TEXT, value TEXT, taken_from TEXT", ""),
    "about_calculations": ("How the calculated figures are made, in words.",
                           "table_name TEXT, what TEXT, in_words TEXT, formula TEXT, cells INTEGER, example TEXT, available_as TEXT", ""),
    "about_links": ("How the tables connect, and how sure that is.",
                    "from_table TEXT, from_columns TEXT, to_table TEXT, to_columns TEXT, basis TEXT, why TEXT, match_rate NUMERIC, "
                    "enforced BOOLEAN, not_found TEXT", ""),
    "about_misfits": ("Values that do not fit the type of their column.",
                      "table_name TEXT, column_name TEXT, source_file TEXT, source_sheet TEXT, cell TEXT, value TEXT, why TEXT, kept BOOLEAN", ""),
    "about_drift": ("What differs between the monthly versions of a file.", "kind TEXT, file TEXT, what TEXT", ""),
    "about_merged_names": ("Names changed because model.json says they are the same.",
                           "table_name TEXT, column_name TEXT, source_file TEXT, source_sheet TEXT, cell TEXT, before TEXT, after TEXT", ""),
    "about_changes": ("What changed in earlier periods since the last time.",
                      "table_name TEXT, source_file TEXT, row_key TEXT, column_name TEXT, before TEXT, after TEXT", ""),
}


MEANS = ("This shows that no figure was lost, repeated or changed on the way, and that Excel's formulas give the same results from the tables. "
         "It does not show that the figures are right, or that a table was understood as its owner meant it.")


def quote(text):
    return "'" + str(text).replace("'", "''") + "'"


def _store(v):
    """A value as SQLite keeps it."""
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S") if v.hour or v.minute or v.second else v.strftime("%Y-%m-%d")
    if isinstance(v, (dt.date, dt.time, dt.timedelta)):
        return str(v)
    if isinstance(v, int) and abs(v) >= 2 ** 63:
        return float(v)
    return v


def _long(d):
    return d.long


class _Together(Folder):
    """All files at once, each under its own name, so that every formula can be worked out from the figures in the database."""

    def __init__(self, books):
        self.path, self.skipped = Path("."), []
        self.series = {x.file: {"": replace(x.book, series=x.file, period="")} for x in books}
        self._names = {Path(f).name.lower(): f for f in self.series}
        self._ready()

    def python(self, book, sheet, r, c):
        """A formula that is turned away as unsafe counts as not translated. The rest of the files can still be checked."""
        src, why = super().python(book, sheet, r, c)
        if src is not None and src not in self._compiled:
            try:
                self._compiled[src] = compile_formula(src)
            except Unsafe as e:
                self._compiled[src] = str(e)
        if src is not None and isinstance(self._compiled[src], str):
            return None, self._compiled[src]
        return src, why

    def linked(self, book, ref):
        file = book.links.get(ref, ref)
        here = self._names.get(file.lower())
        return (here, self.series[here][""]) if here else (f"{file} (not in this folder)", None)


class Result:
    """The structured data, in memory, with its proof. `write` puts it on disk."""

    def __init__(self, b, prove=True):
        self.b = b
        self.tables = _in_order(b.tables, b.links)
        self.db = sqlite3.connect(":memory:")
        self.enforced = {x.id: self._can_enforce(x) for x in b.links}
        self.views, self.view_notes = {}, {}
        for d in self.tables:
            self.db.execute(self.table_sql(d))
            self._fill(d)
        for name, (_, cols, key) in ABOUT.items():
            self.db.execute(_about_sql(name, cols, key))
        self._left_out()
        self._views()
        self._about()
        self.db.commit()
        self.proof = self._prove(prove)

    # ------------------------------------------------------------ tables

    def _can_enforce(self, x):
        if x.child is x.parent or self.tables.index(x.parent) > self.tables.index(x.child):
            return False
        if not x.parent_keys:
            return True
        types = all(x.child.field(a) and x.parent.field(b) and x.child.field(a).type == x.parent.field(b).type
                    for a, b in zip(x.child_keys, x.parent_keys))
        return x.rate == 1.0 and set(x.parent_keys) == set(x.parent.primary) and types

    def key(self, d):
        if d.primary:
            return [d.field(k).name for k in d.primary]
        return ["source_file", "source_sheet", "source_row"] + (["source_cell"] if _long(d) else [])

    def columns(self, d):
        """[(name, SQL type, required)]"""
        out = [(f.name, f.sql, f.key in d.primary) for f in d.fields]
        if d.kind != "reference":
            out += [(n, t, True) for n, t in SOURCE] + ([("source_cell", "TEXT", True)] if _long(d) else [])
        return out

    def table_sql(self, d):
        lines = [f"  {n} {t}{' NOT NULL' if need else ''}" for n, t, need in self.columns(d)]
        lines.append(f"  PRIMARY KEY ({', '.join(self.key(d))})")
        parents = {id(x.parent) for x in self.b.links if x.basis == "layout" and not x.parent_keys}
        if id(d) in parents and d.primary:
            lines.append("  UNIQUE (source_file, source_sheet, source_row)")
        for x in self.b.links:
            if x.child is d and self.enforced[x.id]:
                mine = [d.field(k).name for k in x.child_keys] or [n for n, _ in SOURCE]
                theirs = [x.parent.field(k).name for k in x.parent_keys] or [n for n, _ in SOURCE]
                lines.append(f"  FOREIGN KEY ({', '.join(mine)}) REFERENCES {x.parent.name} ({', '.join(theirs)})")
        return f"CREATE TABLE {d.name} (\n" + ",\n".join(lines) + "\n)"

    def _fill(self, d):
        cols = self.columns(d)
        rows = []
        for row in d.rows:
            vals = [_store(row.values.get(f.key)) for f in d.fields]
            if d.kind != "reference":
                g = d.sources[row.src].grid
                vals += [g.file, g.sheet, row.r]
                if _long(d):
                    vals.append(", ".join(a1(row.r, c) for k, c in row.at.items() if k not in ("name", "note")))
            rows.append(vals)
        self.db.executemany(f"INSERT INTO {d.name} VALUES ({', '.join('?' * len(cols))})", rows)

    # ------------------------------------------------------------ what is not in the tables

    def _left_out(self):
        """Give every cell that is not in a table its reason."""
        b = self.b
        self.placed = defaultdict(dict)  # (file, sheet) -> {(row, col): (table, field)}
        for d in self.tables:
            for row in d.rows:
                if row.src < 0:
                    continue
                g = d.sources[row.src].grid
                spot = self.placed[g.file, g.sheet]
                for f in d.fields:
                    if row.values.get(f.key) is not None:
                        c = row.at.get(f.key) or f.at.get(row.src)
                        if c:
                            spot.setdefault((row.r, c), (d, f))
        misfit = {(m["file"], m["sheet"], m["at"]) for m in b.misfits if not m["kept"]}
        self.reasons, rows, heads = Counter(), [], []
        for book in b.books:
            for g in book.grids:
                spot = self.placed[g.file, g.sheet]
                boxes = b.boxes.get((g.file, g.sheet.lower()), [])
                doubts = b.doubts.get((g.file, g.sheet), [])
                for (r, c), v in g.values.items():
                    if (r, c) in spot:
                        continue
                    k = kind(v)
                    formula = g.formulas.get((r, c), "")
                    box = next(((t, d) for t, d, _ in boxes if t.top <= r <= t.last and t.left <= c <= t.right), None)
                    line = head = name = ""
                    if box:
                        t, d = box
                        name = d.name if isinstance(d, Data) else d
                        line = next((str(g.values[r, x]) for x in t.labels if (r, x) in g.values), "")
                        col = t.column(c)
                        head = (f"{col.group}: " if col and col.group else "") + (col.head if col else "")
                    if book.file in b.versions:
                        why = "version"
                    elif (g.file, g.sheet, (r, c)) in misfit:
                        why = "misfit"
                    elif k == "e":
                        why = "error"
                    elif box and (r <= box[0].head_end and _names_a_column(box[0], c, v) or box[0].totals.get(r) == "header"):
                        heads.append((g.file, g.sheet, a1(r, c), _store(v) if k in "nb" else None, None if k in "nb" else str(_store(v)), name))
                        continue
                    elif formula and not g.typed(r, c):
                        why = "total" if box and box[0].totals.get(r) == "total" else "calculated"
                    elif k == "t":
                        why = "words"
                    elif box and r in box[0].totals:
                        why = "typed total"
                    elif any(x[0] <= r <= x[2] and x[1] <= c <= x[3] for x in doubts):
                        why = "unclear"
                    else:
                        why = "outside"
                    if k in "nd":
                        self.reasons[why] += 1
                    rows.append((g.file, g.sheet, a1(r, c), _store(v) if k in "nb" else None, None if k in "nb" else str(_store(v)), LEFT[why],
                                 name or None, line or None, head or None, formula or None))
        self._put("about_left_out", rows)
        self._put("about_headers", heads)

    # ------------------------------------------------------------ views

    def _views(self):
        """Calculated columns as SQL. A translation is only used when it gives Excel's saved figure on every row."""
        for d in self.tables:
            self._full_view(d)
        for name, g in self.b.reports:
            self._report_view(name, g)

    def _full_view(self, d):
        """A table with its calculated columns beside the typed ones."""
        name = f"{d.name}_full"
        if not d.calcs or d.kind != "table" or not d.rows or name in self.views:
            return
        for x in d.calcs:
            self._translate(d, x, [])
        for x in d.calcs:
            if not x.sql:
                x.how, x.sql = "saved", self._saved(d, x)
        pos = lambda at: at.get(len(d.sources) - 1, max(at.values(), default=0))
        cols = [(-1, f"t.{f.name}") for f in d.fields if f.role in ("partition", "section")]
        cols += [(pos(f.at), f"t.{f.name}") for f in d.fields if f.role not in ("partition", "section") and not f.entered]
        cols += [(pos(x.at), f"{x.sql} AS {x.name}") for x in d.calcs]
        cols = [c for _, c in sorted(cols, key=lambda x: x[0])] + [f"t.{n}" for n, _ in SOURCE]
        text = f"CREATE VIEW {name} AS\nSELECT\n  " + ",\n  ".join(cols) + f"\nFROM {d.name} t"
        self.db.execute(text)
        self.views[name] = text
        exact, n = sum(x.how == "sql" for x in d.calcs), len(d.calcs)
        self.view_notes[name] = f"{d.name} with its calculated column{'s' if n > 1 else ''} {', '.join(x.name for x in d.calcs)}. " + (
            "Worked out in SQL." if exact == n else f"{exact} of {n} worked out in SQL, the rest with the figure Excel saved.")

    def _saved(self, d, x):
        """The figure as Excel saved it."""
        kinds = Counter(kind(v) for i, c in x.at.items() for r in d.sources[i].table.rows[:200]
                        if (r, c) in d.sources[i].grid.formulas and (v := d.sources[i].grid.values.get((r, c))) is not None)
        col = "value" if kinds["n"] >= max(1, kinds["t"], kinds["d"]) else "text"
        x.kind = "n" if col == "value" else "t"
        letters = {i: a1(1, c)[:-1] for i, c in x.at.items()}
        if len(set(letters.values())) == 1:
            where = f"{quote(next(iter(letters.values())))} || t.source_row"
        else:
            where = "CASE t.source_file " + " ".join(f"WHEN {quote(d.sources[i].grid.file)} THEN {quote(v)}" for i, v in letters.items()) \
                + " END || t.source_row"
        inner = (f"(SELECT o.{col} FROM about_left_out o WHERE o.source_file = t.source_file AND o.source_sheet = t.source_sheet "
                 f"AND o.cell = {where})")
        typed = d.field(x.key)
        fits = typed and (typed.type in NUMBERS) == (col == "value")
        return f"COALESCE(t.{typed.name}, {inner})" if fits and typed.type != "date" else inner

    def _translate(self, d, x, busy):
        """Set x.sql when the same formula runs down the whole column and SQL gives the same figures as Excel."""
        if x.how or x in busy:
            return
        x.how = "words"
        seen = {}
        for i, c in x.at.items():
            s = d.sources[i]
            for r in s.table.rows:
                if (r, c) in s.grid.formulas and not s.grid.typed(r, c):
                    seen.setdefault(re.sub(r"\$(?=<)", "", pattern(s.grid.formulas[r, c], r, c)), (i, r, c))
        # Fixed cells such as $I$2 move with the row in a pattern, so compare what the SQL says instead.
        texts = set()
        tried = 0
        for i, r, c in seen.values():
            tried += 1
            if tried > 40 and len(texts) > 1:
                break
            g = d.sources[i].grid
            try:
                if (r, c) in g.arrays:
                    raise Unsupported("an array formula")
                sql, k = _Sql(self, d, i, r, busy + [x]).go(g.tree(r, c))
            except (Unsupported, RecursionError, KeyError) as e:
                x.note = f"no certain translation to SQL: {e}, in {g.file}, sheet {g.sheet}, {a1(r, c)}"
                return
            texts.add((sql, k))
            if len(texts) > 1:
                x.note = f"the rows do not all use the same formula. See {g.file}, sheet {g.sheet}, {a1(r, c)}"
                return
        if not texts:
            return
        (sql, k), = texts
        typed = d.field(x.key)
        if typed:
            if (typed.type in NUMBERS) != (k == "n"):
                return
            sql = f"COALESCE(t.{typed.name}, {sql})"
        try:
            got = {(f, s, r): v for f, s, r, v in self.db.execute(f"SELECT source_file, source_sheet, source_row, {sql} FROM {d.name} t")}
        except sqlite3.Error:
            return
        wrong = n = 0
        for i, c in x.at.items():
            s = d.sources[i]
            for r in s.table.rows:
                saved = s.grid.values.get((r, c))
                if (r, c) not in s.grid.formulas and not typed or saved is None:
                    continue
                n += 1
                ours = got.get((s.grid.file, s.grid.sheet, r))
                wrong += not (ours is None if saved in ERRORS and isinstance(saved, str) else ours is not None and same(ours, saved))
        if wrong or not n:
            x.note = f"SQL would differ from Excel on {wrong} of {n} rows"
            return
        x.sql, x.how, x.kind = sql, "sql", k

    def _report_view(self, name, g):
        """A report that only adds up a list by name can be a view, if it gives Excel's figures."""
        f = g[-1]
        t, grid = f.table, f.grid
        if len(t.labels) != 1 or not t.rows:
            return
        cols, src, by, notes = [], None, None, []
        made = {}
        for col in t.columns:
            if col.c in t.labels:
                continue
            r = next((q for q in t.rows if (q, col.c) in grid.formulas), None)
            if r is None:
                if any((q, col.c) in grid.values for q in t.rows):
                    return
                continue
            try:
                tree = grid.tree(r, col.c)
                sql, s, y = self._sum_by_name(tree, f, r, made)
            except (Unsupported, RecursionError):
                notes.append(col.head)
                continue
            if s is not None:
                if src is not None and (s is not src or y is not by):
                    return
                src, by = s, y
            made[col.c] = sql
            cols.append((col.c, snake(col.head or "value"), sql))
        if src is None or not cols:
            return
        d, sheet, key = src, *by
        parts = [p for p in d.fields if p.role == "partition"]
        label = snake(t.column(t.labels[0]).head or d.field(key).name)
        used = {p.name for p in parts} | {label}
        out = []
        for c, n, sql in cols:
            while n in used:
                n += "_total"
            used.add(n)
            out.append((c, n, sql))
        base = f"{d.name}_full" if f"{d.name}_full" in self.views else d.name
        one_sheet = len({s.grid.sheet for s in d.sources}) > 1
        head = [f"x.{p.name}" for p in parts]
        text = ("SELECT\n  " + ",\n  ".join(head + [f"x.{d.field(key).name} AS {label}"] + [f"{sql} AS {n}" for _, n, sql in out])
                + f"\nFROM {base} x\nWHERE x.{d.field(key).name} IS NOT NULL" + (f" AND x.source_sheet = {quote(sheet)}" if one_sheet else "")
                + f"\nGROUP BY {', '.join(head + [f'x.{d.field(key).name}'])}")
        try:
            got = {tuple(row[:len(parts) + 1]): row[len(parts) + 1:] for row in self.db.execute(text)}
        except sqlite3.Error:
            return
        wrong, n, listed = 0, 0, defaultdict(set)
        for s in g:
            i = next((i for i, q in enumerate(d.sources) if q.grid.file == s.grid.file and (not one_sheet or q.grid.sheet == sheet)), None)
            if i is None:
                return
            part = tuple(d.sources[i].partition.get(p.key) for p in parts)
            at = {title: c for c, (_, title) in s.keys.items()}
            for r in s.table.rows:
                name_ = s.grid.values.get((r, s.table.labels[0]))
                listed[part].add(name_)
                row = got.get(part + (_store(name_),))
                for j, (c, _, _) in enumerate(out):
                    saved = s.grid.values.get((r, at.get(f.keys[c][1], c)))
                    if saved is None:
                        continue
                    n += 1
                    ours = row[j] if row else 0
                    wrong += not (ours is None and saved in ("-", "", "n/a") or isinstance(saved, str) and saved in ERRORS and ours is None
                                  or ours is not None and same(ours, saved))
        if wrong or not n:
            merged = any(m[0] is d for m in self.b.merged)
            self.view_notes[f"~{name}"] = f"{name} adds up {d.name} by {d.field(key).name}, but SQL would differ from Excel on {wrong} of {n} figures. " + (
                "Names were merged, which the sheet does not know about" if merged else "Check the ranges of its formulas")
            return
        extra = sorted({str(k[-1]) for k in got if k[-1] not in listed.get(k[:-1], {k[-1]})})
        text = f"CREATE VIEW {name} AS\n{text}"
        self.db.execute(text)
        self.views[name] = text
        self.view_notes[name] = f"The report on sheet {grid.sheet}, worked out again from {d.name}. All {n} figures equal Excel's." + (
            f" It also shows what the sheet leaves out: {', '.join(extra[:5])}." if extra else "") + (
            f" Not included: {', '.join(notes)}." if notes else "")

    def _sum_by_name(self, tree, f, r, made):
        """(sql, table, (sheet, key)) for SUMIF and its relatives; sums of columns already made are allowed too."""
        grid, b = f.grid, self.b

        def where(rng):
            if rng[0] != "range" or rng[1] is not None or rng[3][1] != rng[4][1]:
                raise Unsupported("range")
            hit = b.at(grid.file, rng[2] or grid.sheet, rng[3][1])
            if not hit or not isinstance(hit[0], Data) or not hit[2]:
                raise Unsupported("outside the tables")
            return hit

        def number(d, key):
            fld, calc = d.field(key), next((x for x in d.calcs if x.key == key), None)
            if calc:
                return f"x.{calc.name}"
            if fld and fld.type in NUMBERS:
                return f"x.{fld.name}"
            raise Unsupported("not a figure")

        def go(t):
            if t[0] == "num":
                return repr(t[1]), None, None
            if t[0] == "paren":
                s, d, y = go(t[1])
                return f"({s})", d, y
            if t[0] == "ref" and t[1] is None and t[2] in (None, grid.sheet) and t[3][0] == r and t[3][1] in made:
                return f"({made[t[3][1]]})", None, None
            if t[0] == "bin" and t[1] in "+-*/":
                (a, d1, y1), (c, d2, y2) = go(t[2]), go(t[3])
                if d1 is not None and d2 is not None and (d1 is not d2 or y1 != y2):
                    raise Unsupported("two lists")
                s = f"CAST({a} AS DOUBLE PRECISION) / NULLIF({c}, 0)" if t[1] == "/" else f"({a} {t[1]} {c})"
                return s, d1 or d2, y1 or y2
            if t[0] == "fn" and t[1] == "IF" and len(t[2]) == 3 and t[2][0][0] == "bin" and t[2][0][1] == "=" \
                    and t[2][0][3] == ("num", 0) and t[2][1][0] == "str":  # IF(B4=0,"-",C4/B4)
                return go(t[2][2])
            if t[0] != "fn" or t[1] not in ("SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS"):
                raise Unsupported("not a sum by name")
            name, a = t[1], t[2]
            target = a[2] if name == "SUMIF" and len(a) == 3 else a[0] if name == "SUMIFS" else a[0] if name == "SUMIF" else None
            pairs = [(a[0], a[1])] if name in ("SUMIF", "COUNTIF") else list(zip(a[1::2], a[2::2])) if name == "SUMIFS" else list(zip(a[::2], a[1::2]))
            d = by = None
            tests = []
            for rng, crit in pairs:
                hit = where(rng)
                d = d or hit[0]
                if hit[0] is not d:
                    raise Unsupported("two lists")
                fld = d.field(hit[2])
                if crit[0] == "ref" and crit[1] is None and crit[2] in (None, grid.sheet) and f.table.top <= crit[3][0] <= f.table.head_end \
                        and isinstance(grid.values.get(crit[3][:2]), str):
                    crit = ("str", grid.values[crit[3][:2]])  # the name of a column, such as Approved
                if crit[0] == "ref" and crit[1] is None and crit[2] in (None, grid.sheet) and crit[3][:2] == (r, f.table.labels[0]):
                    if by or fld is None or fld.type not in ("text", "whole number"):
                        raise Unsupported("two names")
                    by = (d.sources[hit[1]].grid.sheet, hit[2])
                elif crit[0] == "str" and fld is not None:
                    v = crit[1]
                    if fld.type == "yes/no" and fld.words and fold(v) in map(fold, fld.words):
                        tests.append(f"x.{fld.name}" if fold(v) == fold(fld.words[0]) else f"NOT x.{fld.name}")
                    elif fld.type == "text" and not re.search(r"^[<>=]|[*?~]", v) and v:
                        tests.append(f"x.{fld.name} = {quote(v)}")
                    elif fld.type == "date" and v == ">0" or v == "<>":
                        tests.append(f"x.{fld.name} IS NOT NULL")
                    elif fld.type in NUMBERS and (m := re.fullmatch(r"(<=|>=|<>|<|>|=)(-?\d+(?:\.\d+)?)", v)):
                        tests.append(f"x.{fld.name} {m[1]} {m[2]}")
                    else:
                        raise Unsupported("criterion")
                else:
                    raise Unsupported("criterion")
            if by is None:
                raise Unsupported("no name")
            if target is None:
                s = f"SUM(CASE WHEN {' AND '.join(tests)} THEN 1 ELSE 0 END)" if tests else "COUNT(*)"
            else:
                hit = where(target)
                if hit[0] is not d:
                    raise Unsupported("two lists")
                col = number(d, hit[2])
                s = f"SUM(CASE WHEN {' AND '.join(tests)} THEN {col} ELSE 0 END)" if tests else f"SUM({col})"
            return s, d, by
        return go(tree)

    # ------------------------------------------------------------ the tables about the data

    def _about(self):
        b, put = self.b, self._put
        put("about_files", [(x.file, x.series, x.period or None, x.file not in b.versions,
                             f"{b.versions[x.file]} was used" if x.file in b.versions else "; ".join(x.problems) or None) for x in b.books]
            + [(n, None, None, False, w) for n, w in b.skipped if n not in {x.file for x in b.books}])
        rows = []
        for d in self.tables:
            for f in list(d.fields) + (d.calcs if d.kind != "details" else []):
                name = f.name if not hasattr(f, "sql") or f in d.fields else f.name
                for i, c in f.at.items():
                    rows.append((d.name if f in d.fields else f"{d.name}_full", name, f.title or None, d.sources[i].grid.file,
                                 d.sources[i].grid.sheet, a1(1, c)[:-1]))
            if d.kind == "details":
                for i, s in enumerate(d.sources):
                    for c in s.table.pivots:
                        k = next((f for f in d.fields if f.role == "value"), None)
                        rows.append((d.name, k.name if k else None, c.head, s.grid.file, s.grid.sheet, a1(1, c.c)[:-1]))
        put("about_columns", rows)
        self.definitions = b.definitions()
        calc = {}
        for d in self.tables:
            for x in d.calcs:
                for i, c in x.at.items():
                    calc[d.sources[i].grid.file, d.sources[i].grid.sheet, c] = (d, x)
        for q in self.definitions:
            g, r, c = q["at"]
            hit = calc.get((g.file, g.sheet, c))
            if q["table"] in self.views:
                q["how"] = f"view {q['table']}"
            elif hit and not q["total"]:
                q["how"] = f"{hit[0].name}_full.{hit[1].name}, " + ("in SQL" if hit[1].how == "sql" else "as saved by Excel")
            names = {d.id: d.name for d in self.tables}
            q["table"] = names.get(q["table"], q["table"])
        put("about_calculations", [(q["table"], q["what"], q["words"], q["formula"], q["cells"], q["example"],
                                    "a total, used as a check" if q["total"] and q["how"] == "words" else
                                    "described here only" if q["how"] == "words" else q["how"]) for q in self.definitions])
        put("about_links", [(x.child.name, ", ".join(x.child.field(k).name for k in x.child_keys) or "source_file, source_sheet, source_row",
                             x.parent.name, ", ".join(x.parent.field(k).name for k in x.parent_keys) or "source_file, source_sheet, source_row",
                             BASIS[x.basis], x.why, round(x.rate, 4), self.enforced[x.id], ", ".join(x.missing[:20]) or None) for x in b.links])
        put("about_misfits", [(m["table"].name, m["field"].name, m["file"], m["sheet"], m["cell"], str(_store(m["value"])), m["why"], m["kept"])
                              for m in b.misfits])
        put("about_drift", [(x["kind"], x["file"], x["text"]) for x in b.drift])
        put("about_filled", [(m["table"].name, m["field"].name, m["file"], m["sheet"], a1(*m["at"]), str(_store(m["value"])), a1(*m["from"])) for m in b.filled])
        put("about_merged_names", [(d.name, f.name, file, sheet, cell, old, new) for d, f, file, sheet, cell, old, new, _ in b.merged])

    def _put(self, name, rows, db=None):
        n = ABOUT[name][1].count(",") + 1
        (db or self.db).executemany(f"INSERT INTO {name} VALUES ({','.join('?' * n)})", rows)

    # ------------------------------------------------------------ proof

    def _read_back(self):
        """{(file, sheet): {(row, col): value}} for every cell, read from the database and from nowhere else."""
        out, twice = defaultdict(dict), 0
        undo = {(f, s, at, d.id): old for d, _, f, s, _, old, _, at in self.b.merged}
        filled = {(m["file"], m["sheet"], m["at"]) for m in self.b.filled}  # nothing is typed there in Excel
        for d in self.tables:
            if d.kind == "reference":
                continue
            maps = {}
            for i, s in enumerate(d.sources):
                maps[s.grid.file, s.grid.sheet] = maps.get((s.grid.file, s.grid.sheet), []) + [i]
            names = [n for n, _, _ in self.columns(d)]
            at = {n: j for j, n in enumerate(names)}
            figures = [f for f in d.fields if d.long and (f.role == "value" and not f.at or d.kind == "assumptions" and f.key in ("value", "date_value", "time_value"))]
            plain = [f for f in d.fields if f.at]
            lines = {(d.sources[x.src].grid.file, d.sources[x.src].grid.sheet, x.r, a1(x.r, c)): x.at
                     for x in d.rows for k, c in x.at.items() if k not in ("name", "note")} if d.kind == "assumptions" else {}
            for row in self.db.execute(f"SELECT * FROM {d.name}"):
                file, sheet, r = row[at["source_file"]], row[at["source_sheet"]], row[at["source_row"]]
                cells = []
                for i in maps[file, sheet]:
                    t = d.sources[i].table
                    if t is None or t.top <= r <= t.last:
                        cells += [((r, f.at[i]), f) for f in plain if i in f.at]
                        break
                if d.long:
                    spots = [x for x in row[at["source_cell"]].split(", ") if x]
                    for f, x in zip([f for f in figures if row[at[f.name]] is not None or len(figures) == len(spots)], spots):
                        m = re.fullmatch(r"([A-Z]+)(\d+)", x)
                        cells.append(((int(m[2]), _col(m[1])), f))
                        words = lines.get((file, sheet, r, x), {})
                        cells += [((r, words[k]), d.field(k)) for k in ("name", "note") if k in words]
                spot = out[file, sheet]
                for where, f in cells:
                    v = row[at[f.name]]
                    if v is None or (file, sheet, where) in filled:
                        continue
                    if f.type == "yes/no":
                        v = (f.words[0] if v else f.words[1]) if f.words else bool(v)
                    elif f.type in ("date", "date and time"):
                        v = dt.datetime.fromisoformat(v)
                    v = undo.get((file, sheet, where, d.id), v)
                    if where in spot:
                        twice += spot[where][1] == "figure" and f.role == "value"
                    else:
                        spot[where] = (v, "figure" if f.role == "value" else "label")
        return out, twice

    def _prove(self, everything):
        """Count every figure twice, once on the sheets and once in the database, and recalculate Excel's totals from the data."""
        b, p = self.b, {}
        back, twice = self._read_back()
        left, heads = defaultdict(dict), defaultdict(dict)
        for name, found in (("about_left_out", left), ("about_headers", heads)):
            for file, sheet, cell, value, text in self.db.execute(f"SELECT source_file, source_sheet, cell, value, text FROM {name}"):
                m = re.fullmatch(r"([A-Z]+)(\d+)", cell)
                found[file, sheet][int(m[2]), _col(m[1])] = value if value is not None else text
        n, wrong, sheets, unseen = Counter(), [], [], []
        structure, self.report_sheets = defaultdict(set), set()  # names of rows and columns that are figures, such as years
        for key, boxes in b.boxes.items():
            for t, d, _ in boxes:
                key = (t.grid.file, t.grid.sheet)
                structure[key] |= {(r, c) for r in range(t.top, t.head_end + 1) for c in range(t.left, t.right + 1)}
                if not isinstance(d, Data):
                    self.report_sheets.add(key)
                    structure[key] |= {(r, c) for r in t.rows for c in t.labels}
        for book in b.books:
            raw = _raw_counts(book.path)
            for g in book.grids:
                key, c = (g.file, g.sheet), Counter()
                for at, v in g.values.items():
                    k = kind(v)
                    if k not in "nd":
                        if at not in back[key] and at not in left[key] and at not in heads[key]:
                            unseen.append(f"{g.file} › {g.sheet}!{a1(*at)}")
                        continue
                    c["figures"] += 1
                    c["dates"] += k == "d"
                    if at in back[key]:
                        c["in_data"] += 1
                        ours = back[key][at][0]
                        if isinstance(ours, str) and k == "n":
                            try:
                                ours = float(ours)
                            except ValueError:
                                pass
                        if not (same(ours, v) if k == "n" else str(_store(ours)) == str(_store(v))):
                            wrong.append(f"{g.file} › {g.sheet}!{a1(*at)}")
                    if at in left[key]:
                        c["left_out"] += 1
                    places = (at in back[key]) + (at in left[key]) + (at in heads[key])
                    c["in_headers"] += at in heads[key]
                    c["lost"] += not places
                    c["both"] += places > 1
                    if g.typed(*at) and at not in structure[key]:
                        c["typed"] += 1
                        c["typed_in"] += at in back[key]
                if raw is not None and raw.get(g.sheet) is not None and raw[g.sheet] != c["figures"]:
                    c["hidden"] = raw[g.sheet] - c["figures"]
                n += c
                n["raw"] += (raw or {}).get(g.sheet) or c["figures"]
                doubts = b.doubts.get(key, [])
                status = ("another version" if g.file in b.versions else "empty" if not g.values else "no figures" if not c["figures"] else
                          "calculated report" if not c["typed"] and key in self.report_sheets else
                          "all calculated" if not c["typed"] and not c["in_data"] else
                          "understood" if c["typed_in"] >= 0.9 * c["typed"] and not doubts else "partly understood" if c["typed_in"] >= 0.3 * c["typed"] else
                          "left as it is")
                note = "; ".join(sorted({d[4] for d in doubts})) or None
                sheets.append((g.file, g.sheet, c["figures"], c["in_data"], c["in_headers"], c["left_out"], status, note))
        self._put("about_sheets", sheets)
        self.db.commit()
        self.sheet_status = sheets
        stored = sum(1 for cells in back.values() for v, _ in cells.values()
                     if isinstance(v, (int, float, dt.datetime)) and not isinstance(v, bool))
        p["figures_on_sheets"] = n["figures"]
        p["figures_in_excel_files"] = n["raw"]
        p["in_data"], p["in_headers"], p["left_out"] = n["in_data"], n["in_headers"], n["left_out"]
        p["left_out_reasons"] = [{"reason": LEFT[k], "count": c} for k, c in self.reasons.most_common()]
        p["lost"], p["counted_twice"], p["changed"] = n["lost"], n["both"] + twice, len(wrong)
        p["changed_cells"] = wrong[:20]
        p["words_lost"], p["words_lost_cells"] = len(unseen), unseen[:20]
        p["hidden_by_merged_cells"] = n["hidden"]
        p["figures_stored"] = stored
        p["typed"], p["typed_in_data"] = n["typed"], n["typed_in"]
        p["complete"] = not (unseen or n["lost"] or n["both"] or twice or wrong) and n["in_data"] + n["in_headers"] + n["left_out"] == n["figures"] and not n["hidden"]
        p["means"] = MEANS
        p.update(self._recalculate(back, {k: {**heads[k], **left[k]} for k in {*heads, *left}}, everything))
        return p

    def _recalculate(self, back, left, limit):
        """Run Excel's formulas on the figures read back from the database. Totals first."""
        b, totals, rest = self.b, [], []
        as_text = {(m["file"], m["sheet"], m["at"]): m["value"] for m in b.misfits if m["kept"]}  # Excel leaves these out of its sums
        books = [x for x in b.books if x.file not in b.versions]
        run = _Together(books).run("")
        for g in [g for x in books for g in x.grids]:
            key = (g.file, g.sheet)
            now = {**left.get(key, {}), **{at: v for at, (v, _) in back[key].items()}}
            for at, v in now.items():
                v = as_text.get((*key, at), v)
                k = kind(g.values.get(at, ""))
                if isinstance(v, str) and k == "n":
                    v = float(v)
                elif isinstance(v, str) and k == "d" and re.match(r"\d{4}-\d\d-\d\d", v):
                    v = dt.datetime.fromisoformat(v)
                elif isinstance(v, str) and k == "d" and (m := re.fullmatch(r"(?:(-?\d+) days?, )?(\d+):(\d\d):(\d\d(?:\.\d+)?)", v)):
                    v = dt.timedelta(days=int(m[1] or 0), hours=int(m[2]), minutes=int(m[3]), seconds=float(m[4]))
                now[at] = v
            was = run.sheets[key]
            run.sheets[key] = cells = Cells({**{at: None for at, v in was.items() if v is None}, **now})
            cells.hidden, cells.filtered, cells.subtotals = was.hidden, was.filtered, was.subtotals
            boxes = b.boxes.get((g.file, g.sheet.lower()), [])
            for (r, c), f in g.formulas.items():
                if (r, c) in g.values and not g.typed(r, c) and (g.file, g.sheet, r, c) in run.logic:
                    total = any(t.totals.get(r) == "total" and t.left <= c <= t.right for t, _, _ in boxes) \
                        or re.match(r"=\s*(SUM|SUBTOTAL)\(", f, re.I)
                    (totals if total else rest).append((g, r, c))
        out, started, wrong = {}, time.time(), []
        budget = {True: 60, False: 0}.get(limit, limit)
        for what, todo in (("totals", totals), ("other_formulas", rest)):
            ok = done = unsure = 0
            for g, r, c in todo:
                if time.time() - started > budget:
                    break
                ours = run.value(g.file, g.sheet, r, c)
                if isinstance(ours, Unsure):
                    unsure += 1
                    continue
                ours = ours.code if isinstance(ours, ExcelError) else ours
                done += 1
                if same(ours, g.values[r, c], 1e-7):
                    ok += 1
                elif len(wrong) < 50:
                    wrong.append({"cell": f"{g.file} › {g.sheet}!{a1(r, c)}", "from_data": str(ours), "in_excel": str(g.values[r, c])})
            out[what] = {"all": len(todo), "checked": done, "equal": ok, "not_known": unsure}
        out["figures_typed_as_text"] = [f"{f} › {s}!{a1(*at)}: {v}" for (f, s, at), v in list(as_text.items())[:50]]
        out["formulas_not_translated"] = len(run.unknown)
        out["differences"] = wrong
        return out

    # ------------------------------------------------------------ for people and pages

    def describe(self, d):
        """One line on what a table holds."""
        if d.told or d.description:
            return d.told or d.description
        key = [d.field(k) for k in d.primary] or [f for f in d.fields if f.role in ("label", "dim")][:4]
        what = " and ".join(filter(None, [", ".join(f.name for f in key[:-1]), key[-1].name if key else ""])) if key else "row on the sheet"
        text = f"One row for each {what}. " if d.primary else "One row for each line on the sheet. "
        text += (f"“{d.title}”. " if d.title else "") + f"From {d.files}."
        for x in self.b.pasted:
            if x["table"] is d:
                text += " " + self.pasted(x)
        return text

    def pasted(self, x):
        """What a pasted column repeats, in words."""
        of = f"{x['of'].name}_full" if isinstance(x["of"], Data) else x["of"]
        text = f"{x['column'].name} looks pasted from {of}: {x['equal']} of {x['all']} figures are equal."
        return text + (f" Different: {'; '.join(x['differ'][:3])}." if x["differ"] else "")

    def summary(self, sample=3):
        """Everything a page needs, as plain JSON."""
        b, tables = self.b, []
        for d in self.tables:
            cols = [{"name": f.name, "header": f.title, "type": f.type, "currency": f.currency or None, "key": f.key in d.primary,
                     "description": f.told or f.description or None} for f in d.fields]
            cur = self.db.execute(f"SELECT {', '.join(f.name for f in d.fields)} FROM {d.name} LIMIT {int(sample)}")
            tables.append({"id": d.id, "name": d.name, "kind": d.kind, "description": self.describe(d), "rows": len(d.rows), "columns": cols,
                           "calculated": [{"name": x.name, "header": x.title, "how": x.how, "note": x.note or None} for x in d.calcs],
                           "key": self.key(d), "files": sorted({s.grid.file for s in d.sources}), "sample": [list(r) for r in cur]})
        return {
            "tables": tables,
            "views": [{"name": n, "description": self.view_notes.get(n, "")} for n in self.views],
            "links": [{"id": x.id, "from": x.child.name, "from_columns": [x.child.field(k).name for k in x.child_keys] or [n for n, _ in SOURCE],
                       "to": x.parent.name, "to_columns": [x.parent.field(k).name for k in x.parent_keys] or [n for n, _ in SOURCE],
                       "basis": BASIS[x.basis], "why": x.why, "match_rate": round(x.rate, 4), "enforced": self.enforced[x.id],
                       "not_found": x.missing[:20]} for x in b.links],
            "same_name_proposals": b.proposals,
            "same_column_proposals": b.joins,
            "filled": [{"table": t.name, "column": f.name, "cells": n} for t, f, n in self._filled()],
            "calculations": [{k: v for k, v in q.items() if k != "at"} for q in self.definitions[:1000]],
            "diagram": diagram(self),
            "pasted": [{"table": x["table"].name, "column": x["column"].name, "text": self.pasted(x)} for x in b.pasted],
            "drift": b.drift,
            "misfits": [{"table": m["table"].name, "column": m["field"].name, "cell": f"{m['file']} › {m['sheet']}!{m['cell']}",
                         "value": str(_store(m["value"])), "why": m["why"], "kept": m["kept"]} for m in b.misfits],
            "files": [{"file": x.file, "report": x.series, "period": x.period or None, "used": x.file not in b.versions} for x in b.books],
            "sheets": [dict(zip(("file", "sheet", "figures", "in_data", "in_headers", "left_out", "status", "note"), s)) for s in self.sheet_status],
            "skipped": [{"file": n, "why": w} for n, w in b.skipped],
            "warnings": self.warnings(),
            "proof": self.proof,
        }

    def _filled(self):
        """[(table, column, how many cells took the value above them)]"""
        count = {}
        for m in self.b.filled:
            key = id(m["table"]), m["field"].key
            count[key] = (m["table"], m["field"], count.get(key, (0, 0, 0))[2] + 1)
        return list(count.values())

    def warnings(self):
        """What a person should look at, in plain words. Typed figures that are not in the tables come first."""
        b, out, typed = self.b, [], defaultdict(list)
        for file, sheet, cell, reason, value, text, line, head in self.db.execute(
                "SELECT source_file, source_sheet, cell, reason, value, text, line, column_header FROM about_left_out WHERE formula IS NULL ORDER BY rowid"):
            if reason not in (LEFT["words"], LEFT["version"], LEFT["error"], LEFT["misfit"]) and (value is not None or re.match(r"\d{4}-\d\d-\d\d", text or "")):
                typed[file, sheet, reason].append(f"{cell} ({', '.join(filter(None, [line, head]))})" if line or head else cell)
        sheets = sorted(typed.items(), key=lambda x: -len(x[1]))
        for (file, sheet, reason), cells in sheets[:20]:
            out.append(f"{file}, sheet {sheet}: {_some(len(cells), 'typed figure')} not in the tables, {reason}: {_first(cells)}")
        if len(sheets) > 20:
            out.append(f"{_some(sum(len(c) for _, c in sheets[20:]), 'more typed figure')} not in the tables, on other sheets. They are in about_left_out")
        for kept in (False, True):
            odd = defaultdict(list)
            for m in b.misfits:
                if m["kept"] == kept:
                    odd[m["table"].name, m["field"].name, m["why"]].append(f"{m['file']} › {m['sheet']}!{m['cell']} ({str(_store(m['value']))[:40]})")
            lines = [f"{t}.{f}: {_some(len(c), 'value')} {'' if kept else 'left out, '}{why}: {_first(c)}" for (t, f, why), c in odd.items()]
            if kept:
                late = lines
            else:
                out += lines
        out += b.problems + b.unsure + b.repeated
        out += [f"{x['table']}: \"{x['also']}\" in {x['file']} may be the same column as \"{x['keep']}\", because {x['why']}. "
                "They were not joined. To join them, move the entry from column_proposals to join_columns in model.json" for x in b.joins]
        out += [x["text"] for x in b.drift if x["kind"] == "renamed column"]
        gone = defaultdict(dict)
        for x in b.links:
            if x.parent.kind == "table" and x.basis != "layout":
                for name in x.missing:
                    gone[x.parent.name, x.parent.field(x.parent_keys[-1]).name].setdefault(name, []).append(x.child.name)
        for (table, column), names in gone.items():
            out.append(f"Not in the list {table}.{column}, but used elsewhere: " + _first([f"{n} (in {', '.join(sorted(set(t)))})" for n, t in names.items()]))
        return out + late + [v for k, v in self.view_notes.items() if k.startswith("~")]

    def model(self):
        """What model.json can change, filled in with the names chosen by code."""
        return {"version": 1,
                "about": "Change names, add descriptions, move an entry from proposals to merge_names or from column_proposals to join_columns to approve it, "
                         "or add the id of a wrong link to reject_links. Then build again with this file.",
                "tables": {d.id: {"name": d.name, "description": d.told, "columns": {
                    f.code: {"name": f.name, "description": f.told}
                    for f in list(d.fields) + d.calcs}} for d in self.tables},
                "merge_names": self.b.model.get("merge_names", []), "reject_links": self.b.model.get("reject_links", []),
                "periods": self.b.model.get("periods", {}),
                "join_columns": self.b.model.get("join_columns", []), "keep_apart": self.b.model.get("keep_apart", []),
                "column_proposals": [{k: x[k] for k in ("table", "keep", "also", "file", "why")} for x in self.b.joins],
                "proposals": [{"keep": x["keep"], "also": x["also"], "columns": x["columns"], "why": x["why"]} for x in self.b.proposals],
                "links": [x.id for x in self.b.links]}

    def schema_sql(self):
        """The whole schema in plain SQL. It loads in SQLite and PostgreSQL."""
        out = ["-- Made by sheets2data from Excel files. Loads in SQLite and PostgreSQL.",
               "-- In PostgreSQL, fill the tables afterwards with load.sql.", ""]
        for d in self.tables:
            out += [f"-- {_one_line(self.describe(d))}", self.table_sql(d) + ";", ""]
        for name, (text, cols, key) in ABOUT.items():
            out += [f"-- {text}", _about_sql(name, cols, key) + ";", ""]
        for name, text in self.views.items():
            out += [f"-- {_one_line(self.view_notes.get(name, ''))}", text + ";", ""]
        return "\n".join(out)

    def write(self, out):
        """Write everything to a folder. Rows from files that are gone are kept, and changes to earlier rows are listed."""
        out = Path(out)
        (out / "csv").mkdir(parents=True, exist_ok=True)
        (out / ".sheets2data").touch()  # so that these files are not read as if they were the person's
        target, before = out / "data.sqlite", out / "data.previous.sqlite"
        db = sqlite3.connect(":memory:")
        self.db.backup(db)
        news = {"first_time": True}
        if target.exists():
            shutil.copyfile(target, before)
            news = _since(self, before, db)
        db.commit()
        self.news = news
        fresh = out / "data.sqlite.part"
        fresh.unlink(missing_ok=True)
        disk = sqlite3.connect(fresh)
        db.backup(disk)
        disk.close()
        fresh.replace(target)
        names = [d.name for d in self.tables] + list(ABOUT)
        for old in (out / "csv").glob("*.csv"):
            if old.stem not in names:
                old.unlink()
        for name in names:
            _csv(db, name, out / "csv" / f"{name}.csv")
        _text(out / "schema.sql", self.schema_sql())
        _text(out / "load.sql", "-- Run with psql after schema.sql, from this folder.\n" + "".join(
            f"\\copy {n} FROM 'csv/{n}.csv' WITH (FORMAT csv, HEADER true)\n" for n in names))
        _text(out / "datapackage.json", json.dumps(self.package(), indent=2, ensure_ascii=False))
        model, text = out / "model.json", json.dumps(self.model(), indent=2, ensure_ascii=False)
        if model.exists() and model.read_text("utf-8") != text:
            shutil.copyfile(model, out / "model.previous.json")  # someone may have worked on it
        _text(model, text)
        _text(out / "data-dictionary.md", dictionary(self, db))
        summary = {**self.summary(), "since_last_time": news}
        _text(out / "summary.json", json.dumps(summary, indent=2, ensure_ascii=False))
        db.close()
        return summary

    def package(self):
        """A Data Package (version 2) descriptor for the CSV files."""
        kinds = {"TEXT": "string", "BIGINT": "integer", "INTEGER": "integer", "NUMERIC": "number", "DATE": "date", "TIMESTAMP": "datetime",
                 "TIME": "time", "BOOLEAN": "boolean"}

        def resource(name, title, fields, key, foreign=()):
            schema = {"fields": fields}
            if key:
                schema["primaryKey"] = key
            if foreign:
                schema["foreignKeys"] = list(foreign)
            return {"name": name, "type": "table", "path": f"csv/{name}.csv", "description": title, "format": "csv",
                    "mediatype": "text/csv", "encoding": "utf-8", "schema": schema}

        out = []
        for d in self.tables:
            info = {f.name: f for f in d.fields}
            fields = []
            for n, t, need in self.columns(d):
                f = info.get(n)
                x = {"name": n, "type": kinds[t]}
                if t == "TIMESTAMP":
                    x["format"] = "%Y-%m-%d %H:%M:%S"
                if f is not None:
                    if f.title:
                        x["title"] = f.title
                    text = " ".join(filter(None, [f.told or f.description, f"Currency: {f.currency}." if f.currency else "",
                                                  "A share: 0.1 is 10%." if f.type == "percentage" else ""]))
                    if text:
                        x["description"] = text
                if need:
                    x["constraints"] = {"required": True}
                fields.append(x)
            foreign = []
            for x in self.b.links:
                if x.child is d and self.enforced[x.id]:
                    foreign.append({"fields": [d.field(k).name for k in x.child_keys] or [n for n, _ in SOURCE], "reference": {
                        "resource": x.parent.name, "fields": [x.parent.field(k).name for k in x.parent_keys] or [n for n, _ in SOURCE]}})
            out.append(resource(d.name, self.describe(d), fields, self.key(d), foreign))
        for name, (text, cols, key) in ABOUT.items():
            fields = [{"name": c.split()[0], "type": kinds[c.split()[1]]} for c in cols.split(", ")]
            out.append(resource(name, text, fields, key.split(", ") if key else None))
        return {"$schema": "https://datapackage.org/profiles/2.0/datapackage.json", "name": "excel-data", "title": "Data from Excel files",
                "description": "Made by sheets2data. Text that starts with =, +, - or @ has an apostrophe before it in the CSV files, "
                               "so that Excel does not run it as a formula. data.sqlite has the text as it was.",
                "resources": out}


BASIS = {"formula": "stated by a formula", "values": "the same names appear in both", "layout": "the same rows of one sheet"}


def _some(n, what):
    return f"{n:,} {what}{' is' if n == 1 else 's are'}"


def _first(items, n=5):
    return "; ".join(items[:n]) + (f"; and {len(items) - n:,} more" if len(items) > n else "")


def _names_a_column(t, c, v):
    """Is this cell in the header rows part of the name of a column? If not, it is something else that stands there."""
    text = fold(str(_store(v)))
    here = [x for x in t.columns if x.c == c or kind(v) == "t" or fold(x.group) == text]
    return any(text and text in fold(f"{x.group} {x.head}") for x in here)


def _one_line(text):
    return re.sub(r"\s+", " ", text)


def _about_sql(name, cols, key):
    lines = [f"  {c}{' NOT NULL' if c.split()[0] in key.split(', ') else ''}" for c in cols.split(", ")]
    return f"CREATE TABLE {name} (\n" + ",\n".join(lines + ([f"  PRIMARY KEY ({key})"] if key else [])) + "\n)"


def _in_order(tables, links):
    """Tables that others point at come first."""
    need = defaultdict(set)
    for x in links:
        if x.rate == 1.0 and x.child is not x.parent:
            need[id(x.child)].add(id(x.parent))
    out, done, todo = [], set(), sorted(tables, key=lambda d: (d.kind == "assumptions", d.kind != "reference", d.id))
    while todo:
        ready = [d for d in todo if need[id(d)] <= done] or todo[:1]
        out.append(ready[0])
        done.add(id(ready[0]))
        todo.remove(ready[0])
    return out


class _Sql:
    """One row's formula as SQL, or Unsupported. Returns (sql, kind) with kind n, t or b."""

    def __init__(self, result, d, i, r, busy):
        self.res, self.d, self.i, self.r, self.busy = result, d, i, r, busy
        self.grid = d.sources[i].grid
        self.table = d.sources[i].table

    def cell(self, t):
        book, sheet, (r, c, fixed_r, fixed_c) = t[1], t[2], t[3]
        if book:
            raise Unsupported("another file")
        here = sheet is None or sheet.lower() == self.grid.sheet.lower()
        if here and r == self.r and self.table.left <= c <= self.table.right and not fixed_r:
            calc = next((x for x in self.d.calcs if x.at.get(self.i) == c), None)
            if calc:
                self.res._translate(self.d, calc, self.busy)
                if calc in self.busy:
                    raise Unsupported("a circle")
                if calc.how == "words":
                    calc.sql, calc.how = self.res._saved(self.d, calc), "saved"
                return f"({calc.sql})" if not calc.sql.startswith("COALESCE") else calc.sql, calc.kind
            f = next((x for x in self.d.fields if x.at.get(self.i) == c), None)
            if f is None:
                raise Unsupported("an empty column")
            if f.type in NUMBERS:
                return (f"COALESCE(t.{f.name}, 0)" if f.has_blanks else f"t.{f.name}"), "n"
            if f.type == "text":
                return (f"COALESCE(t.{f.name}, '')" if f.has_blanks else f"t.{f.name}"), "t"
            return f"t.{f.name}", "b" if f.type == "yes/no" else "d"
        if fixed_r and fixed_c:
            g = self.grid if here else self.res.b.grids.get((self.grid.file, sheet.lower()))
            a = next((x for x in self.res.tables if x.kind == "assumptions"), None)
            if a is not None and g is not None:
                for row in a.rows:
                    if row.r == r and row.at.get("value") == c and a.sources[row.src].grid is g:
                        name = row.values["name"]
                        if sum(q.values["name"] == name and a.sources[q.src].grid is g for q in a.rows) == 1:
                            return (f"(SELECT a.{a.field('value').name} FROM {a.name} a WHERE a.source_file = t.source_file AND a.source_sheet = "
                                    f"{quote(g.sheet)} AND a.{a.field('name').name} = {quote(name)})"), "n"
        raise Unsupported("another row")

    def go(self, t):
        k = t[0]
        if k == "num":
            return repr(t[1]), "n"
        if k == "str":
            return quote(t[1]), "t"
        if k == "bool":
            return "TRUE" if t[1] else "FALSE", "b"
        if k == "ref":
            return self.cell(t)
        if k == "paren":
            s, x = self.go(t[1])
            return s if s.startswith("(") and s.endswith(")") and "(" not in s[1:-1] else f"({s})", x
        if k == "neg":
            return f"-({self.number(t[1])})", "n"
        if k == "pct":
            return f"({self.number(t[1])} / 100.0)", "n"
        if k == "bin":
            return self.binary(t)
        if k == "fn":
            return self.function(t[1], t[2])
        raise Unsupported(k)

    def number(self, t):
        s, k = self.go(t)
        if k != "n":
            raise Unsupported("a sum with dates, which SQLite and PostgreSQL write differently" if k == "d" else "words in a sum")
        return s

    def binary(self, t):
        op = t[1]
        if op in ("+", "-", "*"):
            s = f"{self.number(t[2])} {op} {self.number(t[3])}"
            return (s if op == "*" else f"({s})"), "n"
        if op == "/":
            return f"CAST({self.number(t[2])} AS DOUBLE PRECISION) / NULLIF({self.number(t[3])}, 0)", "n"
        if op in ("=", "<>", "<", ">", "<=", ">="):
            for x, y in ((t[2], t[3]), (t[3], t[2])):
                if y == ("str", "") and op in ("=", "<>") and x[0] == "ref":
                    self.cell(x)
                    f = next((q for q in self.d.fields if q.at.get(self.i) == x[3][1]), None)
                    if f is not None:
                        return f"t.{f.name} IS {'NOT ' if op == '<>' else ''}NULL", "b"
            (a, ka), (b, kb) = self.go(t[2]), self.go(t[3])
            if ka == "b" and t[3][0] == "str" and op in ("=", "<>"):
                f = next(q for q in self.d.fields if q.at.get(self.i) == t[2][3][1])
                if f.words and fold(t[3][1]) in map(fold, f.words):
                    return f"{a} = {'TRUE' if (fold(t[3][1]) == fold(f.words[0])) == (op == '=') else 'FALSE'}", "b"
            if ka != kb or ka not in "nt":
                raise Unsupported("comparison")
            return f"{a} {op} {b}", "b"
        raise Unsupported(op)

    def function(self, name, a):
        if name == "IF" and len(a) == 3:
            test, k = self.go(a[0])
            (x, kx), (y, ky) = self.go(a[1]), self.go(a[2])
            if k != "b" or kx != ky:
                raise Unsupported("mixed answers")
            return f"CASE WHEN {test} THEN {x} ELSE {y} END", kx
        if name == "ROUND" and len(a) == 2 and a[1][0] == "num":
            return f"ROUND(CAST({self.number(a[0])} AS NUMERIC), {int(a[1][1])})", "n"
        if name == "ABS" and len(a) == 1:
            return f"ABS({self.number(a[0])})", "n"
        if name in ("AND", "OR") and a:
            parts = [self.go(x) for x in a]
            if any(k != "b" for _, k in parts):
                raise Unsupported("condition")
            return "(" + f" {name} ".join(s for s, _ in parts) + ")", "b"
        if name == "NOT" and len(a) == 1:
            s, k = self.go(a[0])
            if k == "b":
                return f"NOT ({s})", "b"
        if name == "IFERROR" and len(a) == 2:
            (x, kx), (y, ky) = self.go(a[0]), self.go(a[1])
            if kx == ky:
                return f"COALESCE({x}, {y})", kx
        if name == "SUM" and len(a) == 1 and a[0][0] == "range":
            return self.across(a[0])
        if name == "VLOOKUP" and len(a) == 4 and a[3] in (("bool", False), ("num", 0)) and a[2][0] == "num" and a[1][0] == "range" and not a[1][1]:
            first = a[1][3][1]
            return self.lookup(a[0], a[1][2], first, first + int(a[2][1]) - 1)
        if name == "XLOOKUP" and len(a) == 3 and a[1][0] == a[2][0] == "range" and not a[1][1] and a[1][2] == a[2][2]:
            return self.lookup(a[0], a[1][2], a[1][3][1], a[2][3][1])
        if name in ("SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS"):
            return self.by_name(name, a)
        raise Unsupported(f"function {name}")

    def by_name(self, name, a):
        """A sum or count of another table's rows that carry a name from this row."""
        target = a[2] if name == "SUMIF" and len(a) == 3 else a[0] if name in ("SUMIFS", "SUMIF") else None
        pairs = [(a[0], a[1])] if name in ("SUMIF", "COUNTIF") else list(zip(a[1::2], a[2::2])) if name == "SUMIFS" else list(zip(a[::2], a[1::2]))
        res, d, src, tests, place = self.res, None, "", [], ""

        def column(rng):
            nonlocal d, src, place
            if rng[0] != "range" or rng[1] is not None or rng[3][1] != rng[4][1]:
                raise Unsupported("a sum over several columns")
            hit = res.b.at(self.grid.file, rng[2] or self.grid.sheet, rng[3][1])
            if not hit or not isinstance(hit[0], Data) or hit[0] is self.d or d is not None and hit[0] is not d:
                raise Unsupported("a sum outside the tables")
            d, place = hit[0], hit[0].sources[hit[1]].grid.sheet
            src = src or d.name
            f = d.field(hit[2])
            calc = next((x for x in d.calcs if x.key == hit[2]), None)
            if calc is not None:
                if any(x in d.calcs for x in self.busy):
                    raise Unsupported("a circle")
                res._full_view(d)
                src = f"{d.name}_full"
                return f"x.{calc.name}", "n" if getattr(calc, "kind", "") == "n" else "?"
            if f is None:
                raise Unsupported("a sum outside the tables")
            return f"x.{f.name}", "n" if f.type in NUMBERS else "t" if f.type == "text" else "?"

        for rng, crit in pairs:
            (left, k1), (right, k2) = column(rng), self.go(crit)
            if k1 != k2 or k1 == "?" or crit[0] == "str" and re.search(r"^[<>=]|[*?~]|^$", crit[1]):
                raise Unsupported("a condition")
            tests.append(f"{left} = {right}")
        what = "COUNT(*)"
        if target is not None:
            col, k = column(target)
            if k != "n":
                raise Unsupported("a sum of words")
            what = f"COALESCE(SUM({col}), 0)"
        if len({s.grid.sheet for s in d.sources}) > 1:
            tests.append(f"x.source_sheet = {quote(place)}")
        return f"(SELECT {what} FROM {src} x WHERE {' AND '.join(tests)} AND x.source_file = t.source_file)", "n"

    def across(self, rng):
        (r1, c1, *_), (r2, c2, *_) = rng[3], rng[4]
        if rng[1] or rng[2] not in (None, self.grid.sheet) or not r1 == r2 == self.r:
            raise Unsupported("a sum over other rows")
        spread = {c.c for c in self.table.pivots}
        child = next((x for x in self.res.tables if x.parent is self.d), None)
        parts = []
        if spread & set(range(c1, c2 + 1)):
            figures = [f for f in child.fields if f.role == "value"] if child is not None else []
            if len(figures) != 1 or not spread <= set(range(c1, c2 + 1)):
                raise Unsupported("part of the columns")
            same_row = " AND ".join(f"x.{n} = t.{n}" for n, _ in SOURCE)
            parts.append(f"(SELECT COALESCE(SUM(x.{figures[0].name}), 0) FROM {child.name} x WHERE {same_row})")
        for c in sorted(set(range(c1, c2 + 1)) - spread):
            s, k = self.cell(("ref", None, None, (self.r, c, False, False)))
            if k != "n":
                raise Unsupported("words in a sum")
            parts.append(s)
        return "(" + " + ".join(parts) + ")" if len(parts) > 1 else parts[0], "n"

    def lookup(self, what, sheet, find, give):
        key, k = self.go(what)
        hit = self.res.b.at(self.grid.file, sheet or self.grid.sheet, find)
        if not hit or not isinstance(hit[0], Data) or hit[0] is self.d:
            raise Unsupported("a lookup outside the tables")
        d, i, name = hit
        a, b = d.field(name), next((f for f in d.fields if f.at.get(i) == give), None)
        source, calc = d.name, next((x for x in d.calcs if x.at.get(i) == give), None)
        if calc is not None and calc not in self.busy and (f"{d.name}_full" in self.res.views or not any(x in d.calcs for x in self.busy)):
            self.res._translate(d, calc, self.busy)
            if calc.how == "sql" and calc.kind == "n":
                self.res._full_view(d)
                source, b = f"{d.name}_full", Field(calc.key, calc.title, "value", calc.name, "decimal")
        if a is None or b is None or a.type not in ("text", "whole number") or (a.type == "text") != (k == "t"):
            raise Unsupported("a lookup in a calculated column")
        seen = [(row.src, row.values.get(a.key)) for row in d.rows if row.values.get(a.key) is not None]
        if len(set(seen)) != len(seen):
            raise Unsupported("a lookup in a list with repeated names")
        place = d.sources[i].grid.sheet
        more = f" AND x.source_sheet = {quote(place)}" if len({s.grid.sheet for s in d.sources}) > 1 else ""
        kind_ = "n" if b.type in NUMBERS else "t" if b.type == "text" else None
        if kind_ is None:
            raise Unsupported("a lookup of a date")
        return f"(SELECT x.{b.name} FROM {source} x WHERE x.{a.name} = {key} AND x.source_file = t.source_file{more})", kind_


def _raw_counts(path):
    """Figures per sheet, counted in the file itself and not through the library that reads it. None if that is not possible."""
    try:
        with zipfile.ZipFile(path) as z:
            links = dict(re.findall(r'<Relationship\b(?=[^>]*\bId="([^"]+)")(?=[^>]*\bTarget="([^"]+)")', z.read("xl/_rels/workbook.xml.rels").decode("utf-8", "replace")))
            out = {}
            book = z.read("xl/workbook.xml").decode("utf-8", "replace")
            for tag in re.findall(r"<sheet\b[^>]*>", book):
                name, rid = re.search(r'\bname="([^"]*)"', tag), re.search(r'\br:id="([^"]*)"', tag)
                if not name or not rid or rid[1] not in links:
                    return None
                part = links[rid[1]].lstrip("/")
                part = part if part.startswith("xl/") else "xl/" + part
                if "worksheets" not in part:
                    continue
                title = name[1]
                for a, b in (("&lt;", "<"), ("&gt;", ">"), ("&quot;", '"'), ("&apos;", "'"), ("&amp;", "&")):
                    title = title.replace(a, b)
                data = z.read(part)
                if b"<c " not in data and b":c " in data:
                    return None
                n = 0
                for m in re.finditer(rb"<c\b([^>]*[^/>])>(.*?)</c>", data, re.S):
                    kind_ = re.search(rb'\bt="(\w+)"', m[1])
                    if (kind_ is None or kind_[1] in (b"n", b"d")) and re.search(rb"<v>[^<]+</v>", m[2]):
                        n += 1
                out[title] = n
            return out
    except (KeyError, zipfile.BadZipFile, OSError):
        return None


# ---------------------------------------------------------------- next month


def _since(res, before, db):
    """Compare with the database written last time. Rows of files that are no longer in the folder are kept."""
    old = sqlite3.connect(before)
    news = {"first_time": False, "new_files": [], "kept_files": [], "changed": [], "rows_gone": [], "rows_added": [], "notes": []}
    have = {n for n, in old.execute("SELECT name FROM sqlite_master WHERE type = 'table'")}
    if "about_files" not in have:
        old.close()
        return {**news, "first_time": True, "notes": ["The earlier database was made by something else. It was kept as data.previous.sqlite"]}
    then = {f for f, in old.execute("SELECT file FROM about_files WHERE used")}
    now = {x.file for x in res.b.books}
    news["new_files"], gone = sorted(now - then), sorted(then - now)
    marks = ",".join("?" * len(gone))
    changes = []

    def cols(c, t):
        return [r[1] for r in c.execute(f"PRAGMA table_info({t})")]

    for d in sorted(res.tables, key=lambda d: d.kind != "reference"):
        if d.name not in have:
            continue
        a, b = cols(old, d.name), cols(db, d.name)
        if d.kind == "reference":
            if gone and a == b:
                db.executemany(f"INSERT OR IGNORE INTO {d.name} VALUES ({','.join('?' * len(b))})", old.execute(f"SELECT * FROM {d.name}").fetchall())
            continue
        shared = [c for c in a if c in b]
        names = ", ".join(shared)
        # Rows are matched by their key when they have one, so that an inserted line does not look like many changes.
        key = [k for k in res.key(d) if k in shared]
        at = [shared.index(k) for k in key]
        plain = [i for i, c in enumerate(shared) if not c.startswith("source_")]
        where = shared.index("source_file")

        def rows(c):
            out = {}
            for r in c.execute(f"SELECT {names} FROM {d.name}"):
                if r[where] in then and r[where] in now:
                    out.setdefault(tuple(r[i] for i in at), r)
            return out
        was, is_ = rows(old), rows(db)
        for k in was:
            if k not in is_:
                news["rows_gone"].append({"table": d.name, "file": was[k][where], "row": _key_text(k)})
                changes.append((d.name, was[k][where], _key_text(k), None, "this row was there", None))
                continue
            for i in plain:
                x, y = was[k][i], is_[k][i]
                if x != y and not (isinstance(x, (int, float)) and isinstance(y, (int, float)) and same(x, y)):
                    news["changed"].append({"table": d.name, "file": is_[k][where], "row": _key_text(k), "column": shared[i], "before": x, "after": y})
                    changes.append((d.name, is_[k][where], _key_text(k), shared[i], None if x is None else str(x), None if y is None else str(y)))
        for k in is_.keys() - was.keys():
            news["rows_added"].append({"table": d.name, "file": is_[k][where], "row": _key_text(k)})
            changes.append((d.name, is_[k][where], _key_text(k), None, None, "this row is new in an earlier file"))
        if gone:
            keep = old.execute(f"SELECT {names} FROM {d.name} WHERE source_file IN ({marks})", gone).fetchall()
            lost = [c for c in a if c not in b]
            if keep and lost and old.execute(f"SELECT COUNT(*) FROM {d.name} WHERE source_file IN ({marks}) AND ({' OR '.join(f'{c} IS NOT NULL' for c in lost)})",
                                             gone).fetchone()[0]:
                news["notes"].append(f"{d.name}: {len(keep)} earlier rows were not carried over, because the column {lost[0]} is gone. "
                                     "They are in data.previous.sqlite")
                continue
            try:
                db.execute("SAVEPOINT keep")
                db.executemany(f"INSERT INTO {d.name} ({names}) VALUES ({','.join('?' * len(shared))})", keep)
                db.execute("RELEASE keep")
                if keep:
                    news["kept_files"] = sorted({*news["kept_files"], *(r[where] for r in keep)})
            except sqlite3.IntegrityError as e:
                db.execute("ROLLBACK TO keep")
                news["notes"].append(f"{d.name}: {len(keep)} earlier rows were not carried over ({e}). They are in data.previous.sqlite")
    names = {d.name for d in res.tables}
    for t in sorted(have - names - set(ABOUT)):
        n = old.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
        news["notes"].append(f"The table {t}, with {n} rows, is not in the new data. It is in data.previous.sqlite")
    if gone:
        for t, col in (("about_files", "file"), ("about_sheets", "file"), ("about_left_out", "source_file"), ("about_headers", "source_file"),
                       ("about_filled", "source_file"), ("about_columns", "source_file")):
            if t in have and cols(old, t) == cols(db, t):
                db.executemany(f"INSERT OR IGNORE INTO {t} VALUES ({','.join('?' * len(cols(db, t)))})",
                               old.execute(f"SELECT * FROM {t} WHERE {col} IN ({marks})", gone).fetchall())
    for x in db.execute("PRAGMA foreign_key_check").fetchall()[:5]:
        news["notes"].append(f"{x[0]}: an earlier row points at a name that is not in {x[2]}")
    db.executemany("INSERT INTO about_changes VALUES (?,?,?,?,?,?)", changes)
    old.close()
    return news


def _key_text(k):
    return ", ".join("" if x is None else str(x) for x in k)


# ---------------------------------------------------------------- files


def _text(path, text):
    path.write_text(text, "utf-8")


def _csv(db, name, path):
    """Text from someone else's file must not become a live formula in ours."""
    info = db.execute(f"PRAGMA table_info({name})").fetchall()
    yes = {i for i, c in enumerate(info) if c[2] == "BOOLEAN"}

    def safe(i, v):
        if i in yes and v is not None:
            return "true" if v else "false"
        if isinstance(v, float):
            return repr(int(v)) if v.is_integer() and abs(v) < 1e15 else repr(v)
        return "'" + v if isinstance(v, str) and v[:1] in "=+-@\t\r" and v else v
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\n")
    w.writerow([c[1] for c in info])
    for row in db.execute(f"SELECT * FROM {name}"):
        w.writerow([safe(i, v) for i, v in enumerate(row)])
    path.write_bytes(buf.getvalue().encode("utf-8"))  # not write_text, which would change the line ends on Windows


def _cell(text):
    """Text from a workbook in a Markdown page, where it must not become a table line, a link, a picture or HTML."""
    text = re.sub(r"([\\`*\[\]|])", r"\\\1", re.sub(r"\s+", " ", str(text)))
    return text.replace("<", "&lt;").replace(">", "&gt;")


def diagram(res):
    """The tables and their links as a Mermaid entity diagram."""
    out = ["erDiagram"]
    for x in res.b.links:
        label = ", ".join(x.child.field(k).name for k in x.child_keys) or "same row"
        out.append(f'    {x.parent.name} {"||--" if res.enforced[x.id] else "||.."}o{{ {x.child.name} : "{label}"')
    for d in res.tables:
        keys = {k for x in res.b.links if x.child is d for k in x.child_keys}
        out.append(f"    {d.name} {{")
        for f in d.fields[:14]:
            mark = ", ".join(m for m, on in (("PK", f.key in d.primary), ("FK", f.key in keys)) if on)
            out.append(f"        {f.type.replace(' ', '_').replace('/', '_')} {f.name}{' ' + mark if mark else ''}")
        out.append("    }")
    return "\n".join(out)


def dictionary(res, db):
    """The data dictionary, for people."""
    p, out = res.proof, ["# What is in this data", ""]
    out += [f"Made from {len(res.b.books)} Excel files. The files were only read, not changed.", "",
            "- `data.sqlite` has everything. Open it with DB Browser for SQLite, Excel (Power Query), Python or any BI tool.",
            "- `csv` has the same tables as CSV files, described by `datapackage.json`.",
            "- `schema.sql` and `load.sql` make the same database in PostgreSQL.",
            "- `model.json` is where you change names, approve merged names or columns, or reject a link.", "", "## How it fits together", "",
            "```mermaid", diagram(res), "```", "",
            "A solid line is a link that holds for every row. A dotted line has rows without a match, listed below.", "", "## Did everything arrive?", "", MEANS, "",
            f"- The sheets hold {p['figures_on_sheets']:,} figures and dates. {p['in_data']:,} are in the tables, {p['in_headers']:,} are headers, such as a "
            f"year, and the other {p['left_out']:,} are in `about_left_out`, each with its reason.",
            f"- Lost: {p['lost']:,}. Counted twice: {p['counted_twice']:,}. Changed: {p['changed']:,}."]
    t, o = p["totals"], p["other_formulas"]
    if t["checked"]:
        out.append(f"- Excel's totals worked out again from the tables: {t['equal']:,} of {t['checked']:,} are equal.")
    if o["checked"]:
        out.append(f"- Excel's other formulas worked out again from the tables: {o['equal']:,} of {o['checked']:,} are equal.")
    for name, x in (("totals", t), ("other formulas", o)):
        if x["checked"] < x["all"]:
            out.append(f"- {x['all'] - x['checked']:,} {name} were not checked, because it would take too long.")
    if p["formulas_not_translated"]:
        out.append(f"- {p['formulas_not_translated']:,} formulas could not be worked out here. Excel's saved figure was used for them.")
    if p["figures_typed_as_text"]:
        out.append(f"- Typed as text, so Excel leaves them out of its sums, but stored as figures here: {_cell('; '.join(p['figures_typed_as_text'][:5]))}.")
    if p["hidden_by_merged_cells"]:
        out.append(f"- {p['hidden_by_merged_cells']:,} figures sit in the file under merged cells or were not readable. They are not in the data.")
    out += ["", "| Why a figure was left out | How many |", "|---|---|"]
    out += [f"| {_cell(x['reason'])} | {x['count']:,} |" for x in p["left_out_reasons"]]
    out += ["", "## Tables", ""]
    for d in res.tables:
        n = db.execute(f"SELECT COUNT(*) FROM {d.name}").fetchone()[0]
        out += [f"### {d.name}", "", f"{_cell(res.describe(d))} {n:,} rows. Key: {', '.join(res.key(d))}.", "",
                "| Column | On the sheet | Type | About |", "|---|---|---|---|"]
        for f in d.fields:
            about = " ".join(filter(None, [f.told or f.description, f"{f.currency}." if f.currency else "",
                                           "0.1 is 10%." if f.type == "percentage" else "", f"Yes is {f.words[0]}." if f.words else ""]))
            out.append(f"| {f.name} | {_cell(f.title)} | {f.type} | {_cell(about)} |")
        for x in d.calcs if d.kind != "details" else ():
            how = list(dict.fromkeys(q["words"] for q in res.definitions if q["at"][2] in x.at.values() and q["table"] == d.name and not q["total"]))
            text = " or ".join(how) if len(how) < 3 else f"{how[0]}, and {len(how) - 1} other ways"
            out.append(f"| {x.name} | {_cell(x.title)} | calculated | In `{d.name}_full`. {_cell(x.told + ' ' + text).strip()} |")
        out.append("")
    if res.views:
        out += ["## Views", "", "Calculated figures are not stored as facts. These views give them.", ""]
        out += [f"- `{n}`: {_cell(res.view_notes.get(n, ''))}" for n in res.views] + [""]
    if res.b.links:
        out += ["## Links", "", "| From | To | How we know | Match |", "|---|---|---|---|"]
        for x in res.b.links:
            a = f"{x.child.name}.{', '.join(x.child.field(k).name for k in x.child_keys) or 'source row'}"
            b = f"{x.parent.name}.{', '.join(x.parent.field(k).name for k in x.parent_keys) or 'source row'}"
            gone = f" Not found: {', '.join(x.missing[:5])}" if x.missing else ""
            out.append(f"| {a} | {b} | {BASIS[x.basis]}: {_cell(x.why)} | {x.rate:.0%}.{_cell(gone)} |")
        out.append("")
    if res.b.proposals:
        out += ["## For you to decide", "", "These names may be the same thing. They were not merged. To merge them, move them to `merge_names` in `model.json`.", ""]
        out += [f"- {_cell(' and '.join(repr(n) for n in [x['keep'], *x['also']]))} ({x['why']}), in {', '.join(x['columns'])}" for x in res.b.proposals] + [""]
    rows = [q for q in res.definitions if not q["how"].startswith("view")]
    if rows:
        out += ["## How calculated figures are made", "", "| Table | Figure | How |", "|---|---|---|"]
        out += [f"| {q['table']} | {_cell(q['what'])} | {_cell(q['words'][:200])} |" for q in rows[:150]] + [""]
        if len(rows) > 150:
            out += [f"{len(rows) - 150} more are in `about_calculations`.", ""]
    if res.b.drift:
        out += ["## Differences between months", ""] + [f"- {_cell(x['text'])}" for x in res.b.drift[:60]] + [""]
    if res.b.misfits:
        out += ["## Values that do not fit their column", "", f"{len(res.b.misfits)} in all, in `about_misfits`. The first ones:", ""]
        out += [f"- {_cell(m['file'])}, sheet {_cell(m['sheet'])}, {m['cell']}: {_cell(m['value'])!r} in {m['table'].name}.{m['field'].name} ({m['why']})"
                for m in res.b.misfits[:20]] + [""]
    bad = [s for s in res.sheet_status if s[5] in ("left as it is", "partly understood")]
    if bad:
        out += ["## Sheets that were not fully understood", ""] + [
            f"- {_cell(f)}, sheet {_cell(s)}: {st}. {i:,} of {n:,} figures are in the tables{'. ' + note if note else ''}" for f, s, n, i, _, st, note in bad[:60]] + [""]
    warn = [f"{n}: {w}" for n, w in res.b.skipped] + res.warnings()
    if warn:
        at = out.index("## Tables")
        out[at:at] = ["## To check", ""] + [f"- {_cell(w)}" for w in warn[:60]] + ([f"- And {len(warn) - 60} more, in `summary.json`"] if len(warn) > 60 else []) + [""]
    return "\n".join(out)
