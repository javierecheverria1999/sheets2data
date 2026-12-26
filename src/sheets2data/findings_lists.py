"""Checks on lists: rows that differ from the others, from a reference list, or from the list of the month before."""
from __future__ import annotations

import datetime as dt
import re
from collections import Counter, defaultdict

from .books import same
from .connections import _RETIRED, _alike, key, siblings
from .findings_base import (_DOCUMENT, _GIVEN_BACK, _MONTHS, _NOTE, _SUMMARY, _cell, _count, _date, _digits, _fmt, _heading, _note, _number, _sheet,
                            _source, _tables, _translate, _walk, _would_be)
from .findings_pasted import _agrees, _named_columns
from .formula import a1, refs


def _all_tables(folder):
    for b in folder.books:
        for name, sh in b.sheets.items():
            for top, end in _tables(sh):
                yield b, name, sh, top, end


def _filled(sh, top, end):
    """{column: {row: value}} for one table."""
    if not hasattr(sh, "by_column_"):
        sh.by_column_ = defaultdict(dict)
        for (r, c), v in sorted(sh.values.items()):
            if v not in (None, ""):
                sh.by_column_[c][r] = v
    return {c: found for c, cells in sorted(sh.by_column_.items()) if (found := {r: v for r, v in cells.items() if top < r <= end})}


# ---- formulas ----

def typed_among_formulas(folder, out):
    """A typed number in a column of a list where every other row is calculated, and the formula would give something else."""
    for b, name, sh, top, end in _all_tables(folder):
        for c, cells in _filled(sh, top, end).items():
            made = {r: _source(folder, b, name, r, c) for r in cells if (r, c) in sh.formulas}
            if len(made) < 8:
                continue
            usual, n = Counter(made.values()).most_common(1)[0]
            typed = [r for r in cells if sh.typed(r, c) is not None and not _SUMMARY.match(sh.row_label(r, c))]
            if usual is None or n < 8 or n < 0.6 * len(made) or not 1 <= len(typed) <= max(1, n // 15):
                continue
            rows = [r for r in made if made[r] == usual]
            model = rows[0]
            if any(t[0] == "ref" and t[2] for t in refs(folder.tree(sh.formulas[model, c], b) or ("num", 0))):
                continue  # it takes a cell by its place on another sheet, which says nothing about a row that is new here
            for r in typed:
                if not model < r < rows[-1]:
                    continue  # the first figure of a list often has nothing to start from
                want = _would_be(folder, b, name, (model, c), (r, c))
                if not _number(want) or not want or _agrees(cells[r], want) or _note(sh, r, c):
                    continue
                text = _translate(folder, b, name, (model, c), (r, c))
                out("typed_over", [b.cell(name, r, c)],
                    f"{_heading(sh, r, c) or a1(r, c)} on row {r} of {name} is typed in as {_fmt(cells[r])}, but {n} other rows of that column are calculated: "
                    f"{folder.words(b, name, model, c)}. The formula would give {_fmt(want)}", [(b.series, b.period, name, r, c, text)] if text else [])


def _lookup_column(tree):
    """A formula with the column number of its lookup taken out: (what is left, the column number)."""
    column = [t[2][2][1] for t in _walk(tree) if t[0] == "fn" and t[1] == "VLOOKUP" and len(t[2]) > 2 and t[2][2][0] == "num"]
    return column[0] if len(column) == 1 else None


def other_lookup_column(folder, out):
    """=VLOOKUP(..., 5, ...) in a column where all the others read column 4."""
    for b, name, sh, top, end in _all_tables(folder):
        for c, cells in _filled(sh, top, end).items():
            by_rest = defaultdict(lambda: defaultdict(list))
            for r in cells:
                if "VLOOKUP" in sh.formulas.get((r, c), "").upper() and (k := _lookup_column(folder.tree(sh.formulas[r, c], b) or ("num", 0))) is not None:
                    rest = re.sub(rf", {k}(?=[,)])", ", #", _source(folder, b, name, r, c) or "", count=1)
                    by_rest[rest][k].append(r)
            for rest, columns in by_rest.items():
                (usual, rows), *others = sorted(columns.items(), key=lambda kv: -len(kv[1]))
                if rest and len(others) == 1 and len(others[0][1]) == 1 and len(rows) >= 6:
                    k, (r,) = others[0]
                    if not _note(sh, r, c):
                        text = _translate(folder, b, name, (rows[0], c), (r, c))
                        out("odd_formula", [b.cell(name, r, c)],
                            f"{_heading(sh, r, c) or a1(r, c)} on row {r} of {name} takes column {k:g} of the table it looks in. The {len(rows)} other formulas there take column {usual:g}",
                            [(b.series, b.period, name, r, c, text)] if text else [])


def other_sheet(folder, out):
    """A summary where each column reads its own sheet, and one cell reads the sheet of another column."""
    for b in folder.books:
        for name, sh in b.sheets.items():
            alike = defaultdict(dict)  # (column, formula without its sheet names) -> {row: sheet}
            for (r, c), text in sh.formulas.items():
                read = {t[2] for t in refs(folder.tree(text, b) or ("num", 0)) if t[2] and not t[1]} if "!" in text else ()
                if len(read) == 1 and (src := _source(folder, b, name, r, c)):
                    sheet, = read
                    alike[c, src.replace(repr(sheet), "#")][r] = sheet
            usual = {}
            for (c, _), rows in alike.items():
                sheet, n = Counter(rows.values()).most_common(1)[0]
                if len(rows) >= 3 and n >= len(rows) - 1:
                    usual[c] = sheet
            for (c, src), rows in alike.items():
                odd = [r for r in rows if c in usual and rows[r] != usual[c]]
                if len(rows) < 3 or len(odd) != 1:
                    continue
                r, = odd
                beside = [k for (k, _), cells in alike.items() if k != c and cells.get(r) and cells[r] == usual.get(k) != usual[c]]
                if len(beside) >= 2 and rows[r] in {usual[k] for k in beside}:
                    model = next(q for q in rows if q != r)
                    text = _translate(folder, b, name, (model, c), (r, c))
                    out("odd_formula", [b.cell(name, r, c)],
                        f'"{sh.label(r, c)}" reads {rows[r]}. The other formulas in that column read {usual[c]}', [(b.series, b.period, name, r, c, text)] if text else [])


def _family(text):
    """week_4 and week_5, or April and May, are headings of one kind."""
    return re.sub(rf"\b({'|'.join(_MONTHS)})[a-z]*\b|\d+", "#", text.lower())


def short_across(folder, out):
    """=SUM(D2:G2) beside week_1 to week_5: the last week is left out."""
    for b, name, sh, top, end in _all_tables(folder):
        for c, cells in _filled(sh, top, end).items():
            hits = []
            for r in cells:
                tree = folder.tree(sh.formulas[r, c], b) if (r, c) in sh.formulas else None
                if not tree or tree[:2] != ("fn", "SUM") or len(tree[2]) != 1 or tree[2][0][0] != "range":
                    continue
                _, book, sheet, (r1, c1, *_), (r2, c2, *_) = tree[2][0]
                if book or sheet or not r1 == r2 == r or not c1 + 1 < c2 + 1 < c or sh.typed(r, c2 + 1) is None:
                    continue
                kind = _family(_heading(sh, r, c2))
                if "#" in kind and _family(_heading(sh, r, c2 + 1)) == kind == _family(_heading(sh, r, c1)) and _heading(sh, r, c2 + 1) != _heading(sh, r, c2):
                    hits.append((r, c1, c2))
            if hits and any(sh.values[r, c2 + 1] for r, _, c2 in hits):
                r, c1, c2 = next(h for h in hits if sh.values[h[0], h[2] + 1])
                out("short_total", [b.cell(name, r, c) for r, *_ in hits],
                    f'"{sh.row_label(r, c)}" adds {_heading(sh, r, c1)} to {_heading(sh, r, c2)} on {name} and leaves out {_heading(sh, r, c2 + 1)} ({_fmt(sh.values[r, c2 + 1])})'
                    + (f". {_count(len(hits) - 1, 'more row does', 'more rows do')} the same" if len(hits) > 1 else ""),
                    [(b.series, b.period, name, r, c, f"=SUM({a1(r, c1)}:{a1(r, c2 + 1)})") for r, c1, c2 in hits])


def misses_first_row(folder, out):
    """Subtotals that each cover the block of rows above them, but for one that starts a row too late."""
    for b in folder.books:
        for name, sh in b.sheets.items():
            sums = defaultdict(list)
            for (r, c), text in sorted(sh.formulas.items()):
                tree = folder.tree(text, b) if "SUM(" in text.upper() else None
                if tree and tree[:2] == ("fn", "SUM") and len(tree[2]) == 1 and tree[2][0][0] == "range":
                    _, book, sheet, (r1, c1, *_), (r2, c2, *_) = tree[2][0]
                    if not book and not sheet and c1 == c2 == c and r2 == r - 1 and r1 > 2:
                        sums[c].append((r, r1))
            for c, spots in sums.items():
                late = [(r, r1) for r, r1 in spots if _number(sh.values.get((r1 - 1, c)))]
                if len(late) != 1 or len(spots) < 4:
                    continue
                (r, r1), = late
                label = sh.row_label(r1 - 1, c)
                if not sh.values[r1 - 1, c] or _number(sh.values.get((r1 - 2, c))) or _SUMMARY.match(label) or re.search(r"opening|brought|b/f|start", label, re.I) or _note(sh, r, c):
                    continue
                out("short_total", [b.cell(name, r, c)],
                    f'"{sh.row_label(r, c) or a1(r, c)}" adds {f"rows {r1} to {r - 1}" if r1 < r - 1 else f"row {r1}"} and leaves out row {r1 - 1} ({_fmt(sh.values[r1 - 1, c])}). '
                    f"The other {len(spots) - 1} subtotals in that column start at the top of their rows", [(b.series, b.period, name, r, c, f"=SUM({a1(r1 - 1, c)}:{a1(r - 1, c)})")])


def lookup_stops_short(folder, out):
    """A lookup that cannot find a name because its range ends above the row the name is on."""
    for b in folder.books:
        hits, keys = defaultdict(list), {}
        for name, sh in b.sheets.items():
            for (r, c), text in sh.formulas.items():
                if not re.search(r"VLOOKUP\(|MATCH\(", text, re.I):
                    continue
                for t in _walk(folder.tree(text, b) or ("num", 0)):
                    if t[0] != "fn" or t[1] not in {"VLOOKUP", "MATCH"} or len(t[2]) < 2 or t[2][1][0] != "range" or t[2][1][1] or not t[2][1][4][0]:
                        continue
                    want, (_, _, sheet, (r1, c1, *_), (r2, *_)) = _cell(b, name, t[2][0]), t[2][1]
                    target = _sheet(b, sheet or name)
                    if target is None or not isinstance(want, (str, int)) or isinstance(want, bool) or want == "" or r2 - r1 < 2:
                        continue
                    spot = target.name, r1, r2, c1
                    if target is sh and t[2][0][0] == "ref" and t[2][0][3][1] == c1:
                        continue  # it looks for an earlier row with the same name
                    if spot not in keys:
                        inside = {_plain(target.values.get((q, c1))) for q in range(r1, r2 + 1)}
                        below, q = {}, r2 + 1
                        while (v := target.values.get((q, c1))) not in (None, ""):
                            if not _SUMMARY.match(str(v)):
                                below.setdefault(_plain(v), q)
                            q += 1
                        keys[spot] = inside, below
                    inside, below = keys[spot]
                    if _plain(want) in below and _plain(want) not in inside:
                        hits[spot].append((name, r, c, want, below[_plain(want)]))
        for (target, r1, r2, _), cells in hits.items():
            n, r, c, want, row = cells[0]
            shown = b.sheets[n].values.get((r, c))
            out("short_range", [b.cell(n, r, c) for n, r, c, *_ in cells],
                f'"{want}" is on row {row} of {target}, but the lookup in {_heading(b.sheets[n], r, c) or a1(r, c)} on {n} stops at row {r2}, so it is not found'
                + (f" and shows {_fmt(shown)}" if shown not in (None, "") else "") + (f". {_count(len(cells) - 1, 'more cell has', 'more cells have')} the same" if len(cells) > 1 else ""))


def _plain(v):
    return str(v).strip().casefold()


def _day(b, name, t):
    """The day a part of a formula stands for: DATE(2025,7,31) or a cell holding a date."""
    if t[0] == "fn" and t[1] == "DATE" and all(a[0] == "num" for a in t[2]):
        y, m, d = (int(a[1]) for a in t[2])
        try:
            return dt.datetime(y, m, d)
        except ValueError:
            return None
    return _date(_cell(b, name, t))


def gaps_between_periods(folder, out):
    """Columns that count one period each, with a day between two of them that is in neither."""
    for b in folder.books:
        for name, sh in b.sheets.items():
            windows = defaultdict(lambda: defaultdict(list))  # date column -> (first day, day after the last) -> cells
            for (r, c), text in sorted(sh.formulas.items()):
                if not re.search(r"IFS\(", text, re.I) or '">' not in text:
                    continue
                for t in _walk(folder.tree(text, b) or ("num", 0)):
                    if t[0] != "fn" or t[1] not in {"SUMIFS", "COUNTIFS", "AVERAGEIFS"}:
                        continue
                    pairs, ends = t[2] if t[1] == "COUNTIFS" else t[2][1:], defaultdict(dict)
                    for area, want in zip(pairs[::2], pairs[1::2]):
                        if area[0] == "range" and not area[1] and want[:2] == ("bin", "&") and want[2][0] == "str" and (day := _day(b, name, want[3])):
                            sign = want[2][1].strip()
                            if sign in {">=", "<", "<="}:
                                ends[area[2] or name, area[3][1]][sign[0]] = day + dt.timedelta(sign == "<=")
                    for column, e in ends.items():
                        if len(e) == 2:
                            windows[column][e[">"], e["<"]].append((r, c))
            for (target, col), found in windows.items():
                order, sheet = sorted(found), _sheet(b, target)
                for (lo, hi), (after, _) in zip(order, order[1:]):
                    if not dt.timedelta(0) < after - hi <= dt.timedelta(3) or (hi - lo).days < 6 or sheet is None:
                        continue
                    lost = [r for (r, c), v in sheet.values.items() if c == col and (d := _date(v)) and hi <= d < after]
                    if lost:
                        r, c = found[lo, hi][0]
                        out("short_range", [b.cell(name, *k) for k in found[lo, hi]],
                            f'"{sh.label(r, c)}" stops at the end of {_fmt(hi - dt.timedelta(1))}, and the next period starts on {_fmt(after)}. '
                            f"{_count(len(lost), 'row', 'rows')} of {target} in between {'is' if len(lost) == 1 else 'are'} in neither")


# ---- rows ----

def _rows(sh, top, end):
    """{row: the typed cells on it}, without notes and calculated cells."""
    out = defaultdict(list)
    for c, cells in _filled(sh, top, end).items():
        if not _NOTE.search(str(sh.values.get((top, c)) or "")):
            for r, v in cells.items():
                if (r, c) not in sh.formulas:
                    out[r].append((c, v))
    return {r: tuple(v) for r, v in out.items()}


def same_row_twice(folder, out):
    """Rows of a list that are the same in every typed cell, where no other rows are."""
    for b, name, sh, top, end in _all_tables(folder):
        rows = {r: v for r, v in _rows(sh, top, end).items() if len(v) >= 4 and any(hasattr(x, "year") for _, x in v) and any(_number(x) and x for _, x in v)}
        if len(rows) < 15:
            continue
        again, named = defaultdict(list), defaultdict(set)
        for r, v in rows.items():
            again[v].append(r)
            named[tuple(x for x in v if not _number(x[1]))].add(v)
        if sum(len(v) > 1 for v in named.values()) > len(rows) // 50:
            continue  # one order over several lines that differ in their figures only, so two lines can well be the same
        pairs = [q for q in again.values() if len(q) > 1]
        if 1 <= len(pairs) <= max(1, len(rows) // 50) and all(len(q) == 2 for q in pairs) and not any(_note(sh, r, 1) for q in pairs for r in q):
            a, z = pairs[0]
            out("repeated_row", [b.cell(name, r, rows[r][0][0]) for q in pairs for r in q],
                f"Rows {a} and {z} of {name} are the same in every cell: {', '.join(_fmt(v) for _, v in rows[a][:5])}. No other row of the {len(rows)} there is repeated"
                if len(pairs) == 1 else f"{len(pairs)} rows of {name} are entered twice, first {a} and {z}: {', '.join(_fmt(v) for _, v in rows[a][:5])}")


def same_row_in_two_files(folder, out):
    """An entry that is in the list of this month and in the one of last month, although each entry has a number of its own."""
    for group in siblings(folder):
        lists = defaultdict(list)  # (sheet, column of numbers) -> [(book, {number: (row, cells)})]
        for b in group:
            for name, sh in b.sheets.items():
                for top, end in _tables(sh)[:1]:
                    c = next((c for c in range(1, min(sh.cols, 6) + 1) if re.search(r"(\b|_)(id|no|number|ref)\b|#", str(sh.values.get((top, c)) or ""), re.I)
                              or _DOCUMENT.search(str(sh.values.get((top, c)) or ""))), None)
                    rows = _rows(sh, top, end) if c else {}
                    ids = {str(sh.values[r, c]): (r, v) for r, v in rows.items() if sh.values.get((r, c)) not in (None, "") and len(v) >= 4 and not hasattr(sh.values[r, c], "year")}
                    if len(ids) >= 20 and len(ids) >= 0.95 * len(rows):
                        lists[name if len(b.sheets) > 1 else "", c].append((b, name, ids))
        for (_, c), files in lists.items():
            for i, (b1, n1, ids1) in enumerate(files):
                for b2, n2, ids2 in files[i + 1:]:
                    both = [k for k in ids2 if k in ids1]
                    if not 1 <= len(both) <= 0.05 * min(len(ids1), len(ids2)) or any(ids1[k][1] != ids2[k][1] for k in both):
                        continue
                    out("repeated_row", [x.cell(n, ids[k][0], c) for k in both for x, n, ids in ((b2, n2, ids2), (b1, n1, ids1))],
                        f"{', '.join(both[:4])}{f' and {len(both) - 4} more' if len(both) > 4 else ''} {'is' if len(both) == 1 else 'are'} in {b1.name} and again in {b2.name}, "
                        f"the same in every cell. The other {len(ids2) - len(both)} entries are in one file only")


def _covers(a, b):
    """Can two files be about the same time? A quarter covers its months, and a file without a date covers all."""
    if not a or not b or a == b:
        return True
    q, m = (a, b) if "Q" in a.upper() else (b, a)
    x, y = re.fullmatch(r"(\d{4})-Q([1-4])", q, re.I), re.fullmatch(r"(\d{4})-(\d\d)", m)
    return bool(x and y and x[1] == y[1] and (int(y[2]) + 2) // 3 == int(x[2]))


def against_the_list(folder, out):
    """A price, rate or term typed on many rows that is the one of the reference list on all of them but one or two."""
    home = {b.name: i for i, group in enumerate(siblings(folder)) for b in group}
    index, masters = defaultdict(list), []
    for b in folder.books:
        for name, sh in b.sheets.items():
            if _RETIRED.search(re.sub("_", " ", f"{name} {b.path.stem} {sh.values.get((1, 1))}")):
                continue
            for (i, k, c), named in _named_columns(sh).items():
                masters.append((b, name, i, c))
                for who, (r, v) in named.items():
                    if v:
                        index[who].append((len(masters) - 1, r, v))
    told = set()
    for b, name, sh, top, end in _all_tables(folder):
        columns = _filled(sh, top, end)
        figures = {c: typed for c, cells in columns.items() if len(typed := {r: v for r in cells if (v := sh.typed(r, c))}) >= 10}
        for k, codes in columns.items():
            who = {r: key(v) for r, v in codes.items() if isinstance(v, str)}
            if len(who) < 10 or not 3 <= len(set(who.values())) <= 0.8 * len(who) or not figures:
                continue  # where each code is there once, this is a list of its own
            for c, typed in figures.items():
                tally = defaultdict(list)
                for r, v in typed.items():
                    for m, r2, v2 in index.get(who.get(r), ())[:60]:
                        tally[m].append((r, v, r2, v2))
                for m, rows in tally.items():
                    mb, mn, _, mc = masters[m]
                    if len(rows) < 10 or (mb is b and mn == name) or mb is not b and home[mb.name] == home[b.name] or not _covers(mb.period, b.period):
                        continue
                    off = [x for x in rows if not _agrees(x[1], x[3])]
                    held = {x[1] for x in rows} - {x[1] for x in off}
                    if not 1 <= len(off) <= min(3, 0.1 * len(rows)) or len({who[x[0]] for x in rows}) < 3:
                        continue
                    ms = mb.sheets[mn]
                    if len(held) < (2 if _alike(_heading(sh, rows[0][0], c), _heading(ms, rows[0][2], mc)) else 3):
                        continue
                    uses = Counter(who[x[0]] for x in rows)
                    bad = Counter(who[x[0]] for x in off)
                    for r, v, r2, v2 in off:
                        if (b.name, name, r, c) in told or _note(sh, r, c) or bad[who[r]] == uses[who[r]] > 1 or _GIVEN_BACK.search(" ".join(str(x.get(r, "")) for x in columns.values())):
                            continue
                        told.add((b.name, name, r, c))
                        out("list_differs", [b.cell(name, r, c), mb.cell(mn, r2, mc)],
                            f'"{codes[r]}" has {_fmt(v)} under {_heading(sh, r, c)} on row {r} of {name}, but {mb.name + " › " if mb is not b else ""}{mn} says {_fmt(v2)}. '
                            f"The other {len(rows) - len(off)} rows agree with it")


def ends_before_it_starts(folder, out):
    """A duration below zero, in a column where the others are not."""
    for b, name, sh, top, end in _all_tables(folder):
        for c, cells in _filled(sh, top, end).items():
            below = [r for r, v in cells.items() if _number(v) and v < 0 and (r, c) in sh.formulas]
            if not 1 <= len(below) <= 3 or sum(_number(v) and v >= 0 for v in cells.values()) < max(6, 8 * len(below)):
                continue
            for r in below:
                spots = [t[3][:2] for t in refs(folder.tree(sh.formulas[r, c], b) or ("num", 0)) if t[0] == "ref" and not t[1] and not t[2]]
                times = [k for k in spots if isinstance(sh.values.get(k), (dt.time, dt.date))]
                if len(times) == 2 and len(spots) == 2 and "-" in sh.formulas[r, c] :
                    a, z = sorted(times, key=lambda k: k[1])
                    night = isinstance(sh.values[a], dt.time)
                    out("negative_time", [b.cell(name, r, c), b.cell(name, *a), b.cell(name, *z)],
                        f"{_heading(sh, r, c) or a1(r, c)} on row {r} of {name} is {_fmt(cells[r])}: from {_time(sh.values[a])} to {_time(sh.values[z])}"
                        + (", so it may have run past midnight. Totals over that column are too low" if night else ". One of the two dates is wrong"))


def _time(v):
    return v.strftime("%H:%M") if isinstance(v, dt.time) else _fmt(v)


def wrong_year(folder, out):
    """One date about a year away in a list that is in order of date, which fits between its neighbours with the year changed."""
    for b, name, sh, top, end in _all_tables(folder):
        for c, cells in _filled(sh, top, end).items():
            days = [(r, d) for r, v in cells.items() if (r, c) not in sh.formulas and (d := _date(v))]
            back = [i for i in range(1, len(days)) if days[i][1] < days[i - 1][1]]
            if len(days) < 12 or len(back) > 0.1 * len(days):
                continue
            for (_, before), (r, d), (_, after) in zip(days, days[1:], days[2:]):
                if before <= after and not before <= d <= after and min(abs((d - before).days), abs((d - after).days)) > 200 \
                        and any((d.day, d.month) != (29, 2) and before <= d.replace(year=d.year + y) <= after for y in (-1, 1)) and not _note(sh, r, c):
                    out("odd_date", [b.cell(name, r, c)], f"Row {r} of {name} is dated {_fmt(d)}, between {_fmt(before)} and {_fmt(after)}, so the year looks wrong")


def turned_into_date(folder, out):
    """'5-11' among age groups or sizes: Excel read it as 5 November."""
    for b, name, sh, top, end in _all_tables(folder):
        for c, cells in _filled(sh, top, end).items():
            dates = [r for r, v in cells.items() if _date(v)]
            ranges = [v for v in cells.values() if isinstance(v, str) and re.fullmatch(r"\s*\d{1,2}\s?[-–/]\s?\d{1,2}\s*", v)]
            if 1 <= len(dates) <= 3 and len(ranges) >= 4 * len(dates):
                r = dates[0]
                d = _date(cells[r])
                out("turned_date", [b.cell(name, r, c) for r in dates],
                    f"{_heading(sh, r, c) or a1(r, c)} on row {r} of {name} is the date {_fmt(d)}, among entries such as {ranges[0].strip()}. "
                    f"Excel turns {d.day}-{d.month} or {d.month}-{d.day} into a date when it is typed")


# ---- lines of a summary ----

_ONE_WAY = re.compile(r"\b(refunds?|costs?|expenses?|rent|salar(y|ies)|wages|pay(roll)?|fees?|sales|revenue|turnover|hours|units|headcount|insurance|materials?|commissions?|licen[cs]es?)\b", re.I)
_EITHER_WAY = re.compile(r"net|change|variance|difference|adjust|balance|profit|loss|margin|result|surplus|transfer|movement|growth|accru|deferred|other|credit|recover|rebate|reversal|vs|%|income|gain|total|\(", re.I)


def odd_sign(folder, out):
    """One typed figure below zero in a line of costs or sales that are all above zero, or the other way round."""
    for b, name, sh in ((b, n, sh) for b in folder.books for n, sh in b.sheets.items() if not sh.is_list):
        lines = defaultdict(list)
        for (r, c) in sorted(sh.values):
            if sh.typed(r, c):
                lines[r].append((c, sh.values[r, c]))
        for r, cells in lines.items():
            label = sh.row_label(r, cells[0][0])
            if len(cells) < 6 or not _ONE_WAY.search(label) or _EITHER_WAY.search(label):
                continue
            up, down = [x for x in cells if x[1] > 0], [x for x in cells if x[1] < 0]
            few, many = sorted((up, down), key=len)
            if len(few) == 1 and len(many) >= 5:
                c, v = few[0]
                size = sorted(abs(x) for _, x in many)
                if size[0] / 5 <= abs(v) <= size[-1] * 5 and _digits(v) >= 2 and not _note(sh, r, c) and not any(_EITHER_WAY.search(_heading(sh, r, k)) for k, _ in cells):
                    out("sign_slip", [b.cell(name, r, c)],
                        f'"{sh.label(r, c)}" is {_fmt(v)}. The other {len(many)} figures on that line are all {"above" if v < 0 else "below"} zero')


def _step(v):
    """A period as a number that goes up by one: 'W24' -> ('w', 24), 'Mar 2025' -> ('month', 24302)."""
    if d := _date(v):
        return ("month", d.year * 12 + d.month) if d.day == 1 else None
    if not isinstance(v, str):
        return None
    t = v.strip().lower()
    if m := re.fullmatch(rf"({'|'.join(_MONTHS)})[a-z]*[-_ .']*(\d{{2,4}})?", t):
        return "month", (int(m[2]) % 100 if m[2] else 0) * 12 + _MONTHS.index(m[1]) + 1
    if m := re.fullmatch(r"(20\d\d)-(\d\d)", t):
        return "month", int(m[1]) * 12 + int(m[2])
    if m := re.fullmatch(r"(w|wk|week|p|period|q|quarter|day|month)[-_ .]*(\d{1,2})", t):
        return m[1], int(m[2])
    return None


def repeated_period(folder, out):
    """W23, W24, W24, W26: one period is listed twice and the next one is missing."""
    for b in folder.books:
        for name, sh in b.sheets.items():
            lines = defaultdict(list)
            for (r, c), v in sorted(sh.values.items()):
                if v not in (None, "") and (r, c) not in sh.formulas and (s := _step(v)):
                    lines["down", c, s[0]].append((r, s[1], (r, c)))
                    lines["across", r, s[0]].append((c, s[1], (r, c)))
            for cells in lines.values():
                steps = [n for _, n, _ in cells]
                if len(cells) < 4 or [p for p, *_ in cells] != list(range(cells[0][0], cells[0][0] + len(cells))):
                    continue
                want = list(range(steps[0], steps[0] + len(steps)))
                off = [i for i in range(len(steps)) if steps[i] != want[i]]
                if len(off) == 1 and steps[off[0]] in (want[off[0]] - 1, want[off[0]] + 1) and 0 < off[0] < len(steps) - 1:
                    i, k = off[0], cells[off[0]][2]
                    twin = next(x[2] for j, x in enumerate(cells) if j != i and steps[j] == steps[i])
                    v = sh.values[k]
                    out("repeated_period", [b.cell(name, *k), b.cell(name, *twin)],
                        f"{_fmt(v) if _date(v) else v} is listed twice on {name}, at {a1(*twin)} and {a1(*k)}, and the period {'after' if steps[i] < want[i] else 'before'} it is missing")


CHECKS = (typed_among_formulas, other_lookup_column, other_sheet, short_across, misses_first_row, lookup_stops_short, gaps_between_periods, same_row_twice,
          same_row_in_two_files, against_the_list, ends_before_it_starts, wrong_year, turned_into_date, odd_sign, repeated_period)
