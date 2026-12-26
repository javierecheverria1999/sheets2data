"""Find problems and manual steps by comparing cells. No AI: every finding is a fact about named cells."""
from __future__ import annotations

import re
from collections import Counter, defaultdict

from .books import Folder, same
from .connections import _alike, key, name_findings_data, shared_lists, siblings, typos
from .findings_base import (_DOCUMENT, _GIVEN_BACK, _NOTE, _SUMMARY, _TOTAL, TITLES, WRONG, Finding, Handoff, _basis, _by_book, _calls, _cell, _code,  # noqa: F401
                            _count, _date, _digits, _fmt, _head, _head_value, _heading, _keys, _note, _number, _reads, _same_kind, _sheet, _sheets, _source,
                            _split_added, _translate, _typed_columns, _value, _walk, _would_be)
from .findings_lists import CHECKS
from .findings_pasted import _SO_FAR, _copies, _files_disagree, handoffs
from .formula import Unsupported, a1, constants, refs, to_python
from .mapper import normalise
from .runtime import ERRORS


def analyse(folder: Folder):
    """All findings, most serious first, plus the hand-offs between files."""
    links = handoffs(folder)
    found = (_typed_over(folder) + _odd_formulas(folder) + _short_totals(folder) + _shorter_than_beside(folder) + _counted_twice(folder) + _copies(folder)
             + name_findings(folder, shared_lists(folder)) + _short_ranges(folder) + _wrong_totals(folder) + _failed_checks(folder)
             + _text_numbers(folder) + _loose_lookups(folder) + _added_numbers(folder) + _errors(folder)
              + _definitions(folder, links) + _buried(folder) + _unused(folder, links))
    def add(*finding):
        found.append(Finding(*finding))
    for check in (_size_slips, _sign_slips, _dates, _repeated_rows, _carried_on, _jumps, _files_disagree, _hidden_rows, *CHECKS):
        check(folder, add)
    _not_counted(folder, add, {c for f in found if f.kind in {"name_mismatch", "not_in_list"} for c in f.cells})
    found = _told_once(found)
    order = list(TITLES)
    found.sort(key=lambda f: (f.kind not in WRONG, order.index(f.kind)))
    for i, f in enumerate(found, 1):
        f.id = f"F{i}"
    return found, links


# Which finding to keep when several are about the same cell: the one that says most about the cause.
_CLEAREST = ["short_total", "counted_twice", "short_range", "text_number", "opening_gap", "typed_over", "wrong_rows", "stale_copy", "list_differs", "size_slip", "sign_slip",
             "name_mismatch", "not_in_list", "not_counted", "odd_formula", "repeated_row", "files_disagree"]


def _told_once(found):
    told, out = set(), [f for f in found if f.kind not in _CLEAREST]
    for f in sorted((f for f in found if f.kind in _CLEAREST), key=lambda f: _CLEAREST.index(f.kind)):
        about = f.cells if f.kind in {"odd_formula", "not_in_list", "not_counted", "name_mismatch", "repeated_row", "files_disagree"} else f.cells[:1]
        if f.kind == "files_disagree" and set(about) & told or f.kind != "name_mismatch" and set(about) <= told:
            continue
        told |= set(about if f.kind != "files_disagree" else f.cells[:1])
        out.append(f)
    return out


def _same_cell(old, new, r, c):
    """Where this cell of one version is in another: by its row label and heading, so that rows may have moved."""
    names = _names(new)
    if (name := names.get((r, c))) and name in (there := _named_cells(old)):
        return there[name]
    if _labels(old) == _labels(new):
        return r, c  # nothing moved
    return None


def _names(sh):
    if not hasattr(sh, "names_"):
        sh.names_ = {k: name for name, k in _named_cells(sh).items()}
    return sh.names_


def _labels(sh):
    if not hasattr(sh, "labels_"):
        sh.labels_ = [sh.row_label(r, sh.cols + 1) for r in range(1, sh.rows + 1)]
    return sh.labels_


def _typed_over(folder):
    out = []
    for series, versions in folder.series.items():
        for period, b in versions.items():
            for name, sh in b.sheets.items():
                others = [(p, o.sheets[name], o) for p, o in versions.items() if p != period and name in o.sheets]
                for (r, c) in sh.values if others else ():
                    v = sh.typed(r, c)
                    if v is None:
                        continue
                    there = [(p, o, k, bk) for p, o, bk in others if (k := _same_cell(o, sh, r, c)) and k in o.values]
                    had = [t for t in there if t[2] in t[1].formulas]
                    if not had or len(had) * 2 <= len(others) or _note(sh, r, c):
                        continue
                    _, old, k, near = had[-1]
                    if old.label(*k) != sh.label(r, c) and k == (r, c) and not _date_label(old, sh, r, c):
                        continue  # this is a different line
                    # A formula from another place is only safe to bring over if it reads its own row.
                    tree = folder.tree(old.formulas[k], near)
                    own = tree and all(not t[1] and not t[2] and t[0] == "ref" and t[3][0] == k[0] for t in refs(tree))
                    text = old.formulas[k] if k == (r, c) else _translate(folder, near, name, k, (r, c)) if own else None
                    out.append(Finding("typed_over", [b.cell(name, r, c)],
                                       f'"{sh.label(r, c)}" is typed in as {_fmt(v)}. In {", ".join(t[0] for t in had)} '
                                       f"it was calculated: {folder.words(near, name, *k)}",
                                       [(series, period, name, r, c, text)] if text else []))
                if len(versions) == 1:
                    out += _typed_in_line(folder, series, period, b, name, sh)
    return out


def _date_label(old, new, r, c):
    """The same line under a heading that is only another month."""
    return old.row_label(r, c) == new.row_label(r, c) != ""


def _typed_in_line(folder, series, period, b, name, sh):
    """A few typed numbers inside a long line of one repeated formula."""
    out, done = [], set()
    for dr, dc in ((0, 1), (1, 0)):
        for start in sorted(sh.formulas):
            src = _source(folder, b, name, *start)
            if src is None or (start, dr) in done:
                continue
            same_, typed, (r, c) = [start], [], start
            while True:
                r, c = r + dr, c + dc
                if (r, c) in sh.formulas and _source(folder, b, name, r, c) == src:
                    same_.append((r, c))
                elif sh.typed(r, c) is not None:
                    typed.append((r, c))
                else:
                    break
            done |= {(k, dr) for k in same_}
            typed = [k for k in typed if start < k < same_[-1] and sh.values[k] != 0]
            if _carries_on(folder.tree(sh.formulas[start], b), start, (dr, dc)):
                continue  # a price or a counter carried from cell to cell is meant to be typed again when it changes
            if len(typed) >= 10 and len({sh.values[k] for k in typed}) == 1:
                continue  # one value used over and over is a rule of the owner's, such as a code for holidays
            if len(same_) < 4 or not typed or len(typed) > max(1, len(same_) // 6):
                continue
            typed = [t for t in typed if not _note(sh, *t)]
            if len(same_) < 6:  # a short line says less, so the figure must be known to be different
                typed = [t for t in typed if _number(_would_be(folder, b, name, same_[0], t))]
            typed = [t for t in typed if (v := _would_be(folder, b, name, same_[0], t)) is None
                     or not same(v, sh.values[t], 1e-6)]
            if not typed:
                continue
            k = typed[0]
            out.append(Finding("typed_over", [b.cell(name, *t) for t in typed],
                               f'"{sh.label(*k)}" is typed in as {_fmt(sh.values[k])}, but the {len(same_)} cells in line with it '
                               f"are calculated: {folder.words(b, name, *same_[0])}"
                               + (f". The formula would give {_fmt(v)}" if (v := _would_be(folder, b, name, same_[0], k)) is not None else "")
                               + (f". {len(typed) - 1} more on this line" if len(typed) > 1 else ""),
                               [(series, period, name, *t, text) for t in typed if (text := _translate(folder, b, name, same_[0], t))]))
    return out


def _carries_on(tree, cell, step):
    """=A1 or =A1+1 written in A2: the cell only repeats or counts on from the one before."""
    core = _split_added(tree)[0] if tree else None
    return core is not None and core[0] == "ref" and not core[1] and not core[2] and core[3][:2] == (cell[0] - step[0], cell[1] - step[1])


def _lines(sh, folder, b, name):
    """Runs of neighbouring formula cells, across and down."""
    for dr, dc in ((0, 1), (1, 0)):
        for (r, c) in sorted(sh.formulas):
            if (r - dr, c - dc) in sh.formulas:
                continue
            run = []
            while (r, c) in sh.formulas:
                run.append((r, c))
                r, c = r + dr, c + dc
            if len(run) >= 4:
                yield run


def _no_rates(src):
    """A formula without the numbers typed in it. The cells it reads, x(row, column), stay."""
    plain = re.sub(r"(x\([^()]*\))|(?<![\w.])\d+(\.\d+)?(?![\w.])", lambda m: m[1] or "#", src)
    return re.sub(r"div\(#, #\)|# \* #", "#", plain)


def _totals_up(tree, cell):
    """Does it add up or average the cells above or beside it?"""
    return any(t[0] == "fn" and t[1] in {"SUM", "AVERAGE", "SUBTOTAL", "COUNT", "MAX", "MIN"} and any(
        a[0] == "range" and not a[1] and not a[2] and (a[3][1] <= cell[1] <= a[4][1] or a[4][0] and a[3][0] <= cell[0] <= a[4][0]) for a in t[2])
        for t in _walk(tree))


def _odd_formulas(folder):
    hits = defaultdict(list)
    for series, period, b, name, sh in _sheets(folder):
        often = Counter(_source(folder, b, name, *k) for k in sh.formulas)
        for run in _lines(sh, folder, b, name):
            src = [_source(folder, b, name, *cell) for cell in run]
            common, n = Counter(src).most_common(1)[0]
            if common is None or n < 4:
                continue
            # The ends of a line are often meant to be different: an opening balance, a total.
            first, last = src.index(common), len(src) - 1 - src[::-1].index(common)
            ends = [i for i in (first - 1, last + 1) if 0 <= i < len(run) and n >= 5]
            odd = [i for i in range(first, last + 1) if src[i] != common]
            tree = folder.tree(sh.formulas[run[first]], b)
            if len(odd) > max(1, (last - first + 1) // 5) or _carries_on(tree, run[first], (run[1][0] - run[0][0], run[1][1] - run[0][1])):
                continue  # a price carried from month to month is meant to change now and then
            model, down = run[first], run[0][1] == run[1][1]
            for i in odd + (ends if not odd else []):
                tree = folder.tree(sh.formulas[run[i]], b)
                if tree is None or "#REF!" in sh.formulas[run[i]] or _split_added(tree)[1] or _note(sh, *run[i]):
                    continue  # an added number is reported as such, and a note explains the rest
                if re.search(r"total|ytd|sum|average", sh.label(*run[i]), re.I) or i in ends and not _one_slip(folder.tree(sh.formulas[model], b), model, tree, run[i]):
                    continue
                if often[src[i]] >= 3 or src.count(src[i]) >= 2:
                    continue  # used in other places too, or twice on this line, so somebody meant it
                if len(odd) > 1 and _no_rates(src[i]) == _no_rates(common):
                    continue  # a share or a rate set by hand for each line
                beside = [(run[i][0], run[i][1] + d) if down else (run[i][0] + d, run[i][1]) for d in (-1, 1)]
                if beside[0] not in sh.formulas and beside[1] in sh.formulas and (None, *run[i]) in set(_reads(folder.tree(sh.formulas[beside[1]], b) or ("num", 0), None)):
                    continue  # the first figure of a running total
                if any(t[1] for t in refs(tree)):
                    continue  # rows of another file seldom come in the same order
                if any(k in sh.formulas and _source(folder, b, name, *k) == src[i] for k in beside):
                    continue  # it follows the line that crosses this one, as a total does
                if _totals_up(tree, run[i]) and not _totals_up(folder.tree(sh.formulas[model], b), model):
                    continue
                if all((v := _would_be(folder, b, name, run[i], k)) is not None
                       and same(v, sh.values.get(k), 1e-6) for k in run[first:last + 1] if src[run.index(k)] == common):
                    continue  # its neighbours would show the same figures with this formula, so it only does more
                hits[series, name, run[i]].append((period, b, model))
    out = []
    for (series, name, cell), seen in hits.items():
        _, b, model = seen[-1]
        sh = b.sheets[name]
        # An average among sums can be right, and the sums wrong for this line. Offer the neighbours' formula only when it is the same kind of formula.
        used = [{t[1] for t in _walk(folder.tree(sh.formulas[k], b)) if t[0] == "fn"} for k in (cell, model)]
        fixes = [(series, p, name, *cell, text) for p, bk, m in seen if (text := _translate(folder, bk, name, m, cell))] if used[0] == used[1] else []
        out.append(Finding("odd_formula", [bk.cell(name, *cell) for _, bk, _ in seen],
                           f'"{sh.label(*cell)}" is calculated as {folder.words(b, name, *cell)}, while the cells next to it '
                           f"use {folder.words(b, name, *model)}", fixes))
    return out


def _one_slip(model, at, odd, cell):
    """The same formula but for one reference that points one row or column off."""
    a, z = list(refs(model)), list(refs(odd))
    if len(a) != len(z) or not a or re.sub(r"\d+", "", _skeleton(model)) != re.sub(r"\d+", "", _skeleton(odd)):
        return False
    off = 0
    for s, t in zip(a, z):
        if s[:3] != t[:3] or s[0] != "ref":
            if s != t:
                return False
            continue
        dr = t[3][0] - s[3][0] - (0 if s[3][2] else cell[0] - at[0])
        dc = t[3][1] - s[3][1] - (0 if s[3][3] else cell[1] - at[1])
        if abs(dr) + abs(dc) > 1:
            return False
        off += bool(dr or dc)
    return off == 1


def _skeleton(tree):
    return str(["fn " + t[1] if t[0] == "fn" else t[0] + (t[1] if t[0] == "bin" else "") for t in _walk(tree)])


def _short_totals(folder):
    hits = defaultdict(list)
    for series, versions in folder.series.items():
        for period, b in versions.items():
            for name, sh in b.sheets.items():
                for (r, c), text in sh.formulas.items():
                    tree = folder.tree(text, b)
                    if not tree or tree[:2] != ("fn", "SUM") or len(tree[2]) != 1 or tree[2][0][0] != "range":
                        continue
                    _, book, sheet, (r1, c1, *_), (r2, c2, *_) = tree[2][0]
                    if book or sheet or c1 != c or c2 != c or r2 is None or not r2 < r - 1:
                        continue
                    missed = [q for q in range(r2 + 1, r) if isinstance(sh.values.get((q, c)), (int, float))]
                    if not 1 <= len(missed) <= 3 or missed != list(range(r2 + 1, r)) or r2 - r1 < 1:
                        continue
                    if not all(sh.row_label(q, c) for q in missed) or not any(sh.values[q, c] for q in missed):
                        continue
                    if any(re.match(r"(sub)?total", sh.row_label(q, c), re.I) for q in missed):
                        continue
                    hits[series, name, r, c].append((period, b, r1, missed))
    rows = defaultdict(list)
    for (series, name, r, c), seen in hits.items():
        rows[series, name, r, tuple(seen[-1][3])].append((c, seen))
    out = []
    for (series, name, r, missed), columns in rows.items():
        c, seen = columns[0]
        b = seen[-1][1]
        sh = b.sheets[name]
        what = ", ".join(f'"{sh.row_label(q, c)}" ({_fmt(sh.values[q, c])})' for q in missed)
        out.append(Finding("short_total", [bk.cell(name, r, k) for k, s in columns for _, bk, _, _ in s],
                           f'"{sh.label(r, c)}" adds {sh.formulas[r, c][5:-1]} and leaves out {what}'
                           + (f". {_count(len(columns) - 1, 'more column does', 'more columns do')} the same" if len(columns) > 1 else ""),
                           [(series, p, name, r, k, f"=SUM({a1(r1, k)}:{a1(m[-1], k)})") for k, s in columns for p, _, r1, m in s]))
    return out


def _shorter_than_beside(folder):
    """=AVERAGE(N6:N12) in a row where the other columns read rows 6 to 14."""
    out = []
    for series, period, b, name, sh in _sheets(folder):
        rows = defaultdict(list)  # (row, function, first row read) -> [(last row read, column)]
        for (r, c), text in sorted(sh.formulas.items()):
            tree = folder.tree(text, b)
            if tree and tree[0] == "fn" and tree[1] in {"SUM", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN"} and len(tree[2]) == 1 and tree[2][0][0] == "range":
                _, book, sheet, (r1, c1, *_), (r2, c2, *_) = tree[2][0]
                if not book and not sheet and c1 == c2 == c and r2 and not r1 <= r <= r2 and r2 - r1 >= 2:
                    rows[r, tree[1], r1].append((r2, c))
        for (r, fn, r1), cells in rows.items():
            end, n = Counter(e for e, _ in cells).most_common(1)[0]
            short = [(e, c) for e, c in cells if e < end]
            if n < 3 or len(short) != 1 or len(cells) != n + 1:
                continue
            e, c = short[0]
            missed = [q for q in range(e + 1, end + 1) if _number(sh.values.get((q, c)))]
            if missed and not _note(sh, r, c):
                out.append(Finding("short_total", [b.cell(name, r, c)],
                                   f'"{sh.label(r, c)}" reads rows {r1} to {e}, while the other {n} columns on that row read down to row {end}. '
                                   f"{_count(len(missed), 'figure is', 'figures are')} left out",
                                   [(series, period, name, r, c, f"={fn}({a1(r1, c)}:{a1(end, c)})")]))
    return out


def _counted_twice(folder):
    """A total over rows where one row is already the total of the others."""
    hits = defaultdict(list)
    for series, period, b, name, sh in _sheets(folder):
        for (r, c), text in sh.formulas.items():
            tree = folder.tree(text, b)
            if not tree or tree[:2] != ("fn", "SUM"):
                continue
            areas = [t for t in tree[2] if t[0] == "range" and not t[1] and not t[2] and t[4][0] and t[3][1] == t[4][1] == c and t[4][0] < r]
            for t in areas:
                top, bottom = t[3][0], t[4][0]
                for q in range(top, bottom + 1):
                    inner = folder.tree(sh.formulas[q, c], b) if (q, c) in sh.formulas else None
                    if not inner or inner[:2] != ("fn", "SUM") or len(inner[2]) != 1 or inner[2][0][0] != "range":
                        continue
                    _, book, sheet, (r1, c1, *_), (r2, c2, *_) = inner[2][0]
                    if not (book or sheet) and c1 == c2 == c and r2 and top <= r1 < r2 < q and r2 >= q - 2 and sh.values.get((q, c)):
                        hits[series, name, r].append((b, c, q, r1, r2))
                        break
    out = []
    for (series, name, r), seen in hits.items():
        b, c, q, r1, r2 = seen[-1]
        sh = b.sheets[name]
        out.append(Finding("counted_twice", list(dict.fromkeys(bk.cell(name, r, k) for bk, k, *_ in seen)),
                           f'"{sh.label(r, c)}" adds "{sh.row_label(q, c) or a1(q, c)}" ({_fmt(sh.values[q, c])}) and also rows {r1} to {r2}, which are already in it'))
    return out


def _short_ranges(folder):
    """A formula that reads a list only down to a row where it once ended."""
    out = []
    for series, versions in folder.series.items():
        for b in versions.values():
            uses = defaultdict(lambda: defaultdict(list))  # list column -> last row read -> cells that read it
            for name, sh in b.sheets.items():
                for (r, c), text in sh.formulas.items():
                    if not re.search(r"SUM|COUNT|AVERAGE|LOOKUP|MATCH|INDEX", text, re.I):
                        continue  # a correlation or a chart helper may well use part of a list
                    for t in refs(folder.tree(text, b) or ("num", 0)):
                        if t[0] == "range" and not t[1] and t[4][0] and t[4][0] - t[3][0] >= 9:
                            uses[t[2] or name, t[3][0], t[3][1], t[4][1]][t[4][0]].append((name, r, c))
            told = set()
            for (target, r1, c1, c2), ends in uses.items():
                sh = _sheet(b, target)
                if sh is None or not sh.is_list or not r1 <= sh.header_row + 2 or len(ends) > 2:
                    continue  # ends that differ from cell to cell are running totals
                end = min(ends)
                if any((n.lower(), c) == (target.lower(), k) for n, _, c in ends[end] for k in range(c1, c2 + 1)):
                    continue
                after = end
                while any(sh.values.get((after + 1, c)) not in (None, "") for c in range(c1, c2 + 1)) \
                        and not any(re.match(r"(grand |sub)?total", str(sh.values.get((after + 1, c)) or ""), re.I) for c in range(1, c2 + 1)):
                    after += 1
                kinds = {type(sh.values.get((q, c1))) for q in (end, end + 1)}
                if not 0 < after - end <= 0.25 * (end - r1 + 1) or sh.values.get((end, c1)) is None or len(kinds) > 1 or (end + 1, c1) in sh.formulas and (end, c1) not in sh.formulas:
                    continue
                if any(k[0].lower() == target.lower() and k[2] <= c2 and k[3] >= c1 and end < k[1] <= after for k in uses):
                    continue  # the rows below have formulas of their own
                if (target, end) in told:
                    continue
                told.add((target, end))
                cells = ends[end]
                out.append(Finding("short_range", [b.cell(n, r, c) for n, r, c in cells],
                                   f'"{b.sheets[cells[0][0]].label(*cells[0][1:])}" reads {target} down to row {end}, but the list goes on to row {after}. '
                                   f"{_count(after - end, 'row is', 'rows are')} left out"
                                   + (f", also in {len(cells) - 1:,} more formulas" if len(cells) > 1 else "")))
    return out


def _wrong_totals(folder):
    """A row of typed totals where most columns add up and one or two do not."""
    out = []
    for _, _, b, name, sh in _sheets(folder):
        for r in range(4, sh.rows + 1):
            label = sh.row_label(r, sh.cols + 1)
            if not _TOTAL.match(label):
                continue
            good, bad = 0, []
            for c in range(2, sh.cols + 1):
                total = sh.typed(r, c)
                if not total or not _TOTAL.match(sh.row_label(r, c)) or re.search(r"%|percent|change|ratio|average|per\b", sh.header(r, c), re.I):
                    continue
                parts, sums, q = [], [], r - 1
                # Headings and blank rows may stand between the parts, so a total is right if it fits any of the blocks above it.
                while q > 0 and not (_TOTAL.match(sh.row_label(q, c)) and _number(sh.values.get((q, c)))):
                    v = sh.values.get((q, c))
                    if _number(v):
                        parts.append(v)
                    if parts:  # the total may add only the last few rows, under a heading that shows a figure of its own
                        sums.append((sum(parts), len(parts)))
                    q -= 1
                sums.append((sum(parts), len(parts)))
                if len(parts) < 2 or not any(parts):
                    continue
                # Allow every part to have been rounded.
                step = 10 ** -max(len(repr(float(v)).split(".")[1].rstrip("0")) if "e" not in repr(float(v)) else 6 for v in [*parts, total])
                if any(abs(total - s) <= step * (n + 1) / 2 + 1e-6 * abs(total) for s, n in sums):
                    good += 1
                elif sum(parts) and 1 / 20 <= total / sum(parts) <= 20:
                    bad.append((c, total, sum(parts)))  # a figure nowhere near the sum, such as an average, was never meant to be one
            if good >= 2 and 1 <= len(bad) <= good // 2:
                c, total, parts = bad[0]
                out.append(Finding("wrong_total", [b.cell(name, r, c) for c, *_ in bad],
                                   f'"{sh.label(r, c)}" is typed in as {_fmt(total)}, but the figures above it add up to {_fmt(parts)}. '
                                   f"The other {good} columns do add up"))
    return out


def _failed_checks(folder):
    """A row the owner added to check the figures, which is zero in some columns and not in others."""
    out = []
    for _, _, b, name, sh in _sheets(folder):
        lines = defaultdict(list)
        for (r, c) in sorted(sh.formulas):
            if _number(sh.values.get((r, c))):
                lines[r].append((r, c))
        for r, cells in lines.items():
            if len(cells) < 3 or not re.match(r"\W*(checks?|check ?(sum|total|figure)|proof|out of balance|should be (zero|0|nil))\b", sh.row_label(r, cells[0][1]), re.I):
                continue
            off = [k for k in cells if abs(sh.values[k]) >= 0.5]
            if off and sum(abs(sh.values[k]) < 0.005 for k in cells) >= max(2, len(off)):
                out.append(Finding("failed_check", [b.cell(name, *k) for k in off],
                                   f'"{sh.label(*off[0])}" is {_fmt(sh.values[off[0]])}. This row is zero in {len(cells) - len(off)} of its {len(cells)} columns'
                                   + (f", but not in {len(off)}" if len(off) > 1 else ", but not here")))
    return out


_ADDS = {"SUM": 0, "AVERAGE": 0, "SUBTOTAL": 1, "SUMIF": 2, "SUMIFS": 0, "AVERAGEIFS": 0, "AVERAGEIF": 2, "MAX": 0, "MIN": 0}


def _plain_number(v):
    """'1,250.00' as a number, or None. Codes such as 00617 and long ids are not numbers."""
    t = v.replace("\xa0", " ").strip()
    m = re.fullmatch(r"([-+]?)[$€£]?\s?(\d{1,3}(?:,\d{3})+|\d{1,11})(\.\d+)?", t)
    return float(m[1] + m[2].replace(",", "") + (m[3] or "")) if m and not re.match(r"[-+]?0\d", t) else None


def _text_numbers(folder):
    hits = defaultdict(list)
    for series, period, b in ((s, p, b) for s, versions in folder.series.items() for p, b in versions.items()):
        found = defaultdict(dict)  # (sheet, column) -> {cell: the total that skips it}
        checked = {}
        for name, sh in b.sheets.items():
            for (r, c), text in sh.formulas.items():
                for t in _walk(folder.tree(text, b) or ("num", 0)):
                    if t[0] != "fn" or t[1] not in _ADDS:
                        continue
                    if t[1] == "SUBTOTAL" and t[2][0] not in {("num", 1), ("num", 9), ("num", 101), ("num", 109)}:
                        continue
                    args = t[2][_ADDS[t[1]]:] if t[1] in {"SUM", "SUBTOTAL"} else t[2][_ADDS[t[1]]:_ADDS[t[1]] + 1]
                    for a in args:
                        if a[0] != "range" or a[1] or (target := _sheet(b, a[2] or name)) is None:
                            continue
                        for col in range(a[3][1], min(a[4][1], target.cols) + 1):
                            area = (target.name, col, a[3][0], a[4][0] or target.rows)
                            if area not in checked:
                                cells = [((q, col), target.values.get((q, col))) for q in range(area[2], min(area[3], target.rows) + 1)]
                                texts = [(k, n) for k, v in cells if isinstance(v, str) and k not in target.formulas and (n := _plain_number(v)) is not None]
                                numbers = sum(_number(v) for _, v in cells)
                                checked[area] = texts if numbers >= 3 and len(texts) <= numbers else []
                            for k, n in checked[area]:
                                found[target.name, col].setdefault(k, (n, name, r, c))
        for (target, _), cells in found.items():
            sh = b.sheets[target]
            k, (n, name, r, c) = next(iter(cells.items()))
            hits[b.name].append((target, [b.cell(target, *k) for k in cells],
                               f'"{sh.label(*k)}" holds {_fmt(n)} as text' + (f", and so do {len(cells) - 1} more cells in that column" if len(cells) > 1 else "")
                               + f'. Excel leaves it out of "{b.sheets[name].label(r, c)}" ({name}!{a1(r, c)})',
                               [(series, period, target, *k, f"={n:.15g}") for k, (n, *_) in cells.items()
                                if not re.search(r"^\D*\d{1,3}[.,]\d{3}\s*$", sh.values[k])]))  # 1,250 is one and a quarter in half of Europe
    return _by_book("text_number", hits)


def _loose_lookups(folder):
    """A lookup that takes the nearest row, over a list that is not in order."""
    out = []
    for b in folder.books:
        hits = defaultdict(list)
        for name, sh in b.sheets.items():
            for (r, c), text in sh.formulas.items():
                for t in _walk(folder.tree(text, b) or ("num", 0)):
                    if t[0] != "fn" or t[1] not in {"VLOOKUP", "MATCH"}:
                        continue
                    last = t[2][3:4] if t[1] == "VLOOKUP" else t[2][2:3]
                    loose = not last or last[0] in {("bool", True), ("num", 1)}
                    area = t[2][1] if len(t[2]) > 1 else ("none",)
                    if loose and area[0] == "range" and not area[1] and (t[1] == "VLOOKUP" or area[3][1] == area[4][1]):
                        hits[area[2] or name, area[3][0], area[4][0], area[3][1]].append((name, r, c))
        for (target, r1, r2, col), cells in hits.items():
            sh = _sheet(b, target)
            keys = [sh.values.get((q, col)) for q in range(r1, (r2 or sh.rows) + 1)] if sh else []
            wrong = None
            for want in (str, (int, float)):
                line = [v.casefold().strip() if isinstance(v, str) else v for v in keys if isinstance(v, want) and not isinstance(v, bool)]
                if len(line) >= 3 and (at := next((i for i in range(1, len(line)) if line[i] < line[i - 1]), None)):
                    wrong = (line[at - 1], line[at])
            if wrong:
                n, r, c = cells[0]
                out.append(Finding("loose_lookup", [b.cell(n, r, c) for n, r, c in cells],
                                   f'"{b.sheets[n].label(r, c)}" looks for the nearest match in {target}, which only works when that list is in order. It is not: '
                                   f'"{wrong[1]}" comes after "{wrong[0]}"' + (f". {len(cells) - 1:,} more formulas do the same" if len(cells) > 1 else "")))
    return out


def _added_numbers(folder):
    """=SUM(A1:A9)+500: a figure typed onto a formula, where nobody will look for it."""
    out = []
    for series, versions in folder.series.items():
        hits = defaultdict(list)
        for period, b in versions.items():
            for name, sh in b.sheets.items():
                for (r, c), text in sorted(sh.formulas.items()):
                    tree = folder.tree(text, b)
                    core, added = _split_added(tree) if tree else (None, [])
                    if not core or core[0] == "neg" or not sum(added) or not any(refs(core)) or hasattr(sh.values.get((r, c)), "year"):
                        continue
                    try:
                        plain = to_python(core, r, c)
                    except Unsupported:
                        continue
                    around = [_source(folder, b, name, *k) for k in ((r, c - 1), (r, c + 1), (r - 1, c), (r + 1, c)) if k in sh.formulas]
                    sums = abs(sum(added)) != 1 and any(t[0] == "fn" and t[1] == "SUM" for t in _walk(core))
                    if _source(folder, b, name, r, c) not in around and (plain in around or sums):
                        hits[name, r, c].append((b, sum(added)))
        if not hits:
            continue
        # One finding a workbook, led by the largest amount.
        (name, r, c), seen = max(hits.items(), key=lambda kv: abs(kv[1][-1][1]))
        b, amount = seen[-1]
        sheets = [n for n in dict.fromkeys(n for n, *_ in hits) if n != name]
        out.append(Finding("added_number", [bk.cell(name, r, c) for bk, _ in seen]
                           + [bk.cell(*k) for k, v in hits.items() if k != (name, r, c) for bk, _ in v],
                           f'"{b.sheets[name].label(r, c)}" on {name} has {_fmt(abs(amount))} {"added to" if amount > 0 else "taken off"} its formula by hand '
                           f"({b.sheets[name].formulas[r, c][:80]})"
                           + (f". {_count(len(hits) - 1, 'more formula has', 'more formulas have')} an amount typed on the same way" if len(hits) > 1 else "")
                           + (f", also on {', '.join(sheets[:5])}" if sheets else "")))
    return out


def name_findings(folder, shared):
    return [Finding(kind, cells, detail) for kind, cells, detail in name_findings_data(folder, shared) + typos(folder)]


_OTHER_FILE = re.compile(r"\[[^\[\]]+\][^\[\]]*!")


def _errors(folder):
    """Errors, told once per sheet where they begin rather than on every sheet they spread to."""
    out = []
    for b in folder.books:
        bad = {(n, *k) for n, sh in b.sheets.items() for k, v in sh.values.items() if isinstance(v, str) and v in ERRORS}
        lost = {(n, *k) for n, sh in b.sheets.items() for k, text in sh.formulas.items() if "#REF!" in text or (n, *k) in bad and _OTHER_FILE.search(text)}
        spread = defaultdict(set)  # sheet -> other sheets it takes errors from
        starts = defaultdict(list)
        for n, r, c in sorted(bad - lost):
            text = b.sheets[n].formulas.get((r, c))
            tree = folder.tree(text, b) if text else None
            source = next((t for t in _reads(tree, n) if t in bad), None) if tree else None
            if source is None:
                empty = tree and tree[:2] == ("bin", "/") and all(_value(b, n, r, c, t) in (0, "") for t in tree[2:])
                if not empty:  # nothing divided by nothing is a column waiting to be filled in
                    starts[n].append((r, c))
            elif source[0] != n:
                spread[source[0]].add(n)
        for n, sh in b.sheets.items():
            mine = sorted(k[1:] for k in lost if k[0] == n)
            if mine:
                hidden = sum((n, *k) not in bad for k in mine)
                why = "a cell or sheet that was deleted" if "#REF!" in sh.formulas[mine[0]] else "another file, and Excel could not read it"
                out.append(Finding("broken_link", [b.cell(n, *k) for k in mine],
                                   f'"{sh.label(*mine[0])}" points at {why}' + (f", and so do {len(mine) - 1:,} more cells on {n}" if len(mine) > 1 else "")
                                   + (f". {_count(hidden, 'of them shows', 'of them show')} no error, so nobody would notice" if hidden else "")))
            if starts[n]:
                r, c = starts[n][0]
                cells = [k for k in sorted(sh.values) if (n, *k) in bad - lost]
                out.append(Finding("error_cell", [b.cell(n, *k) for k in starts[n] + [k for k in cells if k not in set(starts[n])]],
                                   f'"{sh.label(r, c) if (r, c) in sh.formulas else sh.row_label(r, c) or a1(r, c)}" shows {sh.values[r, c]}'
                                   + (f" and {len(cells) - 1:,} more cells on {n} show errors" if len(cells) > 1 else "")
                                   + (f". It spreads to {', '.join(sorted(spread[n])[:4])}" if spread[n] else "")))
    return out


def _definitions(folder, links):
    """The same label calculated in two files, giving different numbers for the same period."""
    pasted = {(h.dst[0], h.dst[1], h.dst[2] + i, h.dst[3]) for h in links for i in range(h.size)}
    where = defaultdict(lambda: defaultdict(dict))
    for series, versions in folder.series.items():
        for period, b in versions.items():
            for name, sh in b.sheets.items():
                if sh.is_list:
                    continue
                for (r, c) in sorted(sh.formulas):
                    v, label = sh.values.get((r, c)), normalise(sh.row_label(r, c))
                    if not period:
                        continue  # a file with no date in its name may be about any month
                    if isinstance(v, (int, float)) and label not in {"", "total", "subtotal", "difference", "check"} \
                            and (series, name, r, c) not in pasted:
                        # The first calculated figure on a line is the headline one.
                        where[label][series, name].setdefault(period, (v, b, r, c))
    home = {b.series: i for i, group in enumerate(siblings(folder)) for b in group}
    out, hits = [], defaultdict(list)
    for label, places in where.items():
        keys = list(places)
        for i, a in enumerate(keys):
            for z in keys[i + 1:]:
                shared = sorted(set(places[a]) & set(places[z]))
                differ = [p for p in shared if not same(places[a][p][0], places[z][p][0], 1e-6)]
                if a[0] == z[0] or home[a[0]] == home[z[0]] or not differ or len(differ) < len(shared):
                    continue
                p = differ[-1]
                (va, ba, ra, ca), (vz, bz, rz, cz) = places[a][p], places[z][p]
                if _basis(ba.sheets[a[1]], ra, ca) != _basis(bz.sheets[z[1]], rz, cz):
                    continue  # a month and a year to date, or a plan and a result, are meant to differ
                if not _same_measure(folder, (ba, a[1], ra, ca), (bz, z[1], rz, cz)):
                    continue
                hits[a, z].append(([ba.cell(a[1], ra, ca), bz.cell(z[1], rz, cz)],
                                   f'"{ba.sheets[a[1]].row_label(ra, ca)}" for {p} is {_fmt(va)} in {ba.name} '
                                   f"({folder.words(ba, a[1], ra, ca)}) but {_fmt(vz)} in {bz.name} "
                                   f"({folder.words(bz, z[1], rz, cz)})"))
    for group in hits.values():
        out.append(Finding("two_definitions", [c for cells, _ in group for c in cells],
                           group[0][1] + (f". {_count(len(group) - 1, 'more name differs', 'more names differ')} between these sheets" if len(group) > 1 else "")))
    return out


def _same_measure(folder, *places):
    """Do two calculated cells measure the same thing? A balance and a number of invoices, both beside one customer's name, do not."""
    counts, heads, named = set(), [], False
    for b, name, r, c in places:
        sh = b.sheets[name]
        tree = folder.tree(sh.formulas[r, c], b) or ("num", 0)
        functions = {t[1] for t in _walk(tree) if t[0] == "fn"}
        counts.add(any(f.startswith("COUNT") for f in functions) and not any(f.startswith(("SUM", "AVERAGE")) for f in functions))
        heads.append(_heading(sh, r, c))
        # A formula that looks up its row's name says that the name is a customer or a product, so the heading says what is measured.
        names = {(r, k) for k in range(1, c) if isinstance(sh.values.get((r, k)), str)}
        named |= any(t[0] == "ref" and not t[1] and not t[2] and t[3][:2] in names for t in refs(tree))
    return len(counts) == 1 and (not named or _alike(*heads))


_NATURAL = {*range(13), 24, 30, 31, 52, 60, 100, 360, 365, 366, 1000, 1440, 3600, 86400, 1_000_000}  # hours, days, percent


def _buried(folder, enough=5):
    """A rate or price typed inside many formulas, so changing it means editing each one."""
    seen = defaultdict(lambda: defaultdict(list))
    for series, period, b, name, sh in _sheets(folder):
        for (r, c), text in sh.formulas.items():
            tree = folder.tree(text, b)
            for k in set(constants(tree)) if tree else ():
                if k not in _NATURAL:
                    # Sums with no cell in them only count together when they are the same sum.
                    seen[series, name][k, "" if any(refs(tree)) else text].append((period, b, r, c))
    out, told = [], {}
    for (series, name), numbers in seen.items():
        often = {k: max(Counter(p for p, *_ in cells).values()) for k, cells in numbers.items()}
        # One finding a sheet: the number used most, then the others. The same number on another sheet is the same remark.
        top = sorted((k for k in often if often[k] >= enough), key=lambda k: -often[k])
        if not top:
            continue
        cells = numbers[top[0]]
        if (series, top[0][0]) in told:
            first, also = told[series, top[0][0]]
            also.append(name)
            first.cells.append(cells[-1][1].cell(name, *cells[-1][2:]))
            continue
        _, b, r, c = cells[-1]
        n, others = len({p for p, *_ in cells}), list(dict.fromkeys(f"{k:g}" for k, _ in top[1:] if k != top[0][0]))
        out.append(Finding("buried_number", [b.cell(name, r, c)],
                           f"{top[0][0]:g} is typed inside {often[top[0]]} formulas on {series} › {name} "
                           f'("{b.sheets[name].label(r, c)}" = {folder.words(b, name, r, c)})'
                           + (f" and has not changed in {n} periods" if n > 1 else "")
                           + (f". Also typed into formulas there: {', '.join(others[:6])}"
                              + (f" and {len(others) - 6} more" if len(others) > 6 else "") if others else "")))
        told[series, top[0][0]] = out[-1], []
    for f, also in told.values():
        f.detail += f". The same on {', '.join(also[:5])}" + (f" and {len(also) - 5} more sheets" if len(also) > 5 else "") if also else ""
    return out


def _unused(folder, links):
    out = []
    for series, versions in folder.series.items():
        used = {h.src[1] for h in links if h.src[0] == series} | {h.dst[1] for h in links if h.dst[0] == series}
        names = set.intersection(*(set(b.sheets) for b in versions.values()))
        for b in versions.values():
            for sh in b.sheets.values():
                for text in sh.formulas.values():
                    tree = folder.tree(text, b)
                    if tree is None:  # might point anywhere
                        used |= {n for n in b.sheets if n in text}
                    else:
                        used |= {t[2] for t in refs(tree) if t[2] and not t[1]}
        used = {u.lower() for u in used}
        for name in sorted(names):
            sheets = [b.sheets[name] for b in versions.values()]
            if name.lower() in used or any(s.formulas for s in sheets) or not sheets[0].values or len(versions) < 2:
                continue
            if all(s.values == sheets[0].values for s in sheets):
                out.append(Finding("unused_sheet", [f"{b.name} › {name}" for b in versions.values()],
                                   f'"{name}" in {series} is the same in all {len(versions)} files and no formula refers to it'))
    return out


def _named_cells(sh, dated=False):
    """{(row label, heading): cell} for cells that can be named without their position, so rows may move between versions."""
    name = f"line_cells{dated}"
    if not hasattr(sh, name):
        seen = defaultdict(list)
        for (r, c), v in sh.values.items():
            if _number(v) and (label := normalise(sh.row_label(r, c))):
                head = _head_value(sh, r, c)
                if not isinstance(head, str):
                    head = str(head)[:10] if dated else f"date {c}"
                elif not dated:
                    head = re.sub(r"[\d_]+|[^\w%]+|\b(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\b", " ", head.lower()).strip() or f"column {c}"
                seen[label, head].append((r, c))
        setattr(sh, name, {k: cells[0] for k, cells in seen.items() if len(cells) == 1})
    return getattr(sh, name)


def _pairs(folder):
    """Each version with the one before it, sheet by sheet."""
    for group in siblings(folder):
        for old, new in zip(group, group[1:]):
            for name, sh in new.sheets.items():
                if name in old.sheets:
                    yield old, new, name, old.sheets[name], sh


# ---- typing slips ----


def _alike_columns(sh):
    """[(column, [(row, figure, column)])]. Columns with one heading but for a number, such as week_1, week_2 and week_3, are taken together."""
    together = defaultdict(list)
    for c, cells in _typed_columns(sh).items():
        head = _heading(sh, cells[0][0], c)
        plain = re.sub(r"\d+", "#", head.lower())
        together[plain if re.search(r"[a-z]", plain) and "#" in plain else c].append((c, cells))
    for group in together.values():
        if len(group) == 1 or len(group) >= 3:
            yield group[0][0], sorted((r, v, c) for c, cells in group for r, v in cells)
        else:
            yield from ((c, [(r, v, c) for r, v in cells]) for c, cells in group)


def _size_slips(folder, out):
    """A number 10, 100 or 1,000 times away from the others like it."""
    done = set()
    for old, new, name, was, now in _pairs(folder):
        before = _named_cells(was, dated=True)
        for k, cell in _named_cells(now, dated=True).items():
            if k not in before or not re.match(r"\d{4}-\d\d-\d\d", k[1]):
                continue
            a, z = was.typed(*before[k]), now.typed(*cell)
            if not a or not z or a == z or _note(now, *cell):
                continue
            power = next((p for p in (10, 100, 1000) if same(a, z * p) or same(z, a * p)), None)
            if power and _digits(z) >= 2:
                done.add((new.name, name, cell))
                out("size_slip", [new.cell(name, *cell), old.cell(name, *before[k])],
                    f'"{now.label(*cell)}" is {_fmt(z)} in {new.name} but {_fmt(a)} in {old.name}: {power:,} times {"less" if abs(z) < abs(a) else "more"}')
    for b in folder.books:
        for name, sh in b.sheets.items():
            hits, width = defaultdict(list), Counter(r for r, _ in sh.values)
            for c, cells in _alike_columns(sh):
                usual = sorted(width[r] for r, _, _ in cells)[len(cells) // 2]
                cells = [(r, v, k) for r, v, k in cells if width[r] >= 0.6 * usual]  # leaving out lone figures under the table
                values = [abs(v) for _, v, _ in cells if v]
                if len(values) < 8 or re.search(r"\b(id|no|number|code|ref|year|date|phone|account)\b|#", _head(sh, cells[0][0], c), re.I):
                    continue
                ranked = sorted(values)
                rest, big = ranked[:-1], ranked[-1]
                low, middle, high = rest[0], rest[len(rest) // 2], rest[-1]
                if len(values) < 12 and not (big >= 30 * high and high <= 4 * low):
                    continue  # a short column must be very even to say anything
                r, c = next((r, k) for r, v, k in cells if abs(v) == big)
                if high > 4 * middle or _digits(big) < 2 or same(big, sum(rest), 1e-3) or _TOTAL.search(sh.row_label(r, c)) or re.search(r"\b(totals?|bal(ance)?|cumulative|opening|brought forward|b/f)\b", sh.row_label(r, c), re.I):
                    continue  # figures of all sizes, so a large one says nothing
                fit = next((p for p in (10, 100, 1000) if big > 3 * high and (
                    Counter(rest)[big / p] >= 3 or big > 5 * high and middle / 2 <= big / p <= middle * 2 and low <= big / p)), None)
                if fit and all(v == int(v) for v in rest) and big / fit != int(big / fit):
                    continue  # nobody counts 1.25 pieces
                if fit:
                    hits[r].append((c, big / fit, high, len(values)))
            for r, slips in hits.items():
                c, _, high, n = slips[0]
                if len(slips) == 1 and (b.name, name, (r, c)) not in done and not _note(sh, r, c):  # a whole row of large figures is another kind of row
                    out("size_slip", [b.cell(name, r, c)],
                        f'"{sh.row_label(r, c) or a1(r, c)}" has {_fmt(sh.values[r, c])} under {sh.header(r, c) or a1(r, c)}. The next largest of {n} is {_fmt(high)}, '
                        "so check the decimal point and the unit")


def _sign_slips(folder, out):
    """One figure with the opposite sign to all the others in its block."""
    for old, new, name, was, now in _pairs(folder):
        before = _named_cells(was, dated=True)
        for k, cell in _named_cells(now, dated=True).items():
            a, z = was.typed(*before[k]) if k in before else None, now.typed(*cell)
            if a and z and same(a, -z) and _digits(z) >= 2 and re.match(r"\d{4}-\d\d-\d\d", k[1]) and not _note(now, *cell):
                out("sign_slip", [new.cell(name, *cell), old.cell(name, *before[k])],
                    f'"{now.label(*cell)}" is {_fmt(z)} in {new.name} but {_fmt(a)} in {old.name}. One of them has the wrong sign')
    for b in folder.books:
        for name, sh in b.sheets.items():
            if not sh.is_list:
                continue
            for c, cells in _typed_columns(sh).items():
                below = [(r, v) for r, v in cells if v < 0]
                if not 1 <= len(below) <= 2 or len(cells) < 15:
                    continue
                for r, v in below:
                    row = " ".join(str(sh.values.get((r, k)) or "") for k in range(1, sh.cols + 1) if not _number(sh.values.get((r, k))))
                    twin = next((q for q, w in cells if w == -v and _same_kind(sh, r, q, c)), None)
                    if twin and not _note(sh, r, c) and not _GIVEN_BACK.search(row):
                        out("sign_slip", [b.cell(name, r, c)], f'"{sh.row_label(r, c) or a1(r, c)}" has {_fmt(v)} on row {r} of {name}, the only kind of figure below zero there. '
                                                               f"Row {twin} is the same thing with {_fmt(-v)}, so they cancel out")


# ---- dates ----
_MONTH_WORD = r"(?:jan|ene|f[eé][bv]|m[aä]r|a[pbv]r|ma[yi]|ju[nli]|a[ugo]|sep|o[ck]t|nov|d[eéi][cz])[a-zéûä]*"
_DATE_TEXT = re.compile(rf"\s*(\d{{4}}[-/.]\d{{1,2}}[-/.]\d{{1,2}}|\d{{1,2}}[-/. ](\d{{1,2}}|{_MONTH_WORD})[-/. ,]+\d{{2,4}}|{_MONTH_WORD}[-/. ]+(\d{{1,2}},? +)?(19|20)\d\d)\s*", re.I)


def _date_columns(sh):
    found = defaultdict(list)
    for (r, c), v in sorted(sh.values.items()):
        if (r, c) not in sh.formulas and (d := _date(v)):
            found[c].append((r, d))
    return {c: cells for c, cells in found.items() if len(cells) >= 5}


_START = re.compile(r"\b(start|from|on|begins?|order(ed)?|issued?|invoice|opened|open|check.?in|received|arrival|out|created|raised|hired?|valid from|date)\b", re.I)
_END = re.compile(r"\b(end(ed|s)?|to|until|finish(ed)?|off|due|returned|return|closed?|complet(ed|ion)|paid|payment|deliver(y|ed)|check.?out|expir(y|es|ed)|departure|leav(er|ing)|back|valid to)\b", re.I)


def _dates(folder, out):
    for b in folder.books:
        hits = []
        for name, sh in b.sheets.items():
            cols = _date_columns(sh)
            for c, cells in cols.items():
                first, last, head = cells[0][0], cells[-1][0], sh.header(cells[0][0], c)
                texts = [r for r in range(first, last + 1) if isinstance(v := sh.values.get((r, c)), str) and (r, c) not in sh.formulas and _DATE_TEXT.fullmatch(v)
                         and sum((r, k) in sh.values for k in range(1, sh.cols + 1)) > 1]  # 'May 2024' alone on a row is a heading
                if texts and len(texts) <= 0.25 * len(cells):
                    hits.append((name, [b.cell(name, r, c) for r in texts],
                                 f'"{sh.values[texts[0], c].strip()}" under {head or "the dates"} on {name} is stored as text, while {len(cells):,} others are real dates'
                                 + (f". {_count(len(texts) - 1, 'more is', 'more are')} the same" if len(texts) > 1 else "") + ". Formulas that compare or sort dates will get it wrong"))
                # A list kept in date order, with one date that fits only when its day and month change places.
                back = [i for i in range(1, len(cells)) if cells[i][1] < cells[i - 1][1]]
                if len(cells) >= 15 and 1 <= len(back) <= 2:
                    for i, (r, d) in enumerate(cells[1:-1], 1):
                        before, after = cells[i - 1][1], cells[i + 1][1]
                        if before <= after and not before <= d <= after and d.day <= 12 and d.day != d.month \
                                and before <= d.replace(day=d.month, month=d.day) <= after:
                            out("odd_date", [b.cell(name, r, c)], f"Row {r} of {name} is dated {_fmt(d)}, between {_fmt(before)} and {_fmt(after)}. "
                                                                  f"With day and month the other way round it is {_fmt(d.replace(day=d.month, month=d.day))}, which fits")
            for c, z in ((c, z) for c in cols for z in cols if c < z <= c + 3):
                start, end = dict(cols[c]), dict(cols[z])
                rows = sorted(start.keys() & end.keys())
                late = [r for r in rows if end[r] < start[r]]
                if not (_START.search(sh.header(cols[c][0][0], c)) and _END.search(sh.header(cols[z][0][0], z))):
                    continue
                if len(rows) >= 12 and 1 <= len(late) <= 0.1 * len(rows) and len(late) <= 2:
                    for r in late:
                        if not _note(sh, r, z):
                            out("odd_date", [b.cell(name, r, z), b.cell(name, r, c)],
                                f'{sh.header(r, z)} ({_fmt(end[r])}) is before {sh.header(r, c)} ({_fmt(start[r])}) for "{sh.row_label(r, c) or f"row {r}"}". '
                                f"In the other {len(rows) - len(late)} rows it comes after")
        for f in _by_book("text_date", {b.name: hits} if hits else {}):
            out(f.kind, f.cells, f.detail)


# ---- lists ----


def _plain_id(v):
    """'SF-8608' -> ('SF', '8608'), so that the prefix can be compared apart."""
    t = re.sub(r"[^A-Z0-9]", "", str(v).upper())
    return re.sub(r"\d", "", t), re.sub(r"\D", "", t)


def _repeated_rows(folder, out):
    """The same document for the same amount, twice in a list where documents are otherwise listed once."""
    for b in folder.books:
        told = []
        for name, sh in b.sheets.items():
            doc = next((c for c in range(1, sh.cols + 1) if sh.is_list and _DOCUMENT.search(_head(sh, sh.header_row + 1, c))), None)
            if doc is None:
                continue
            rows, docs = defaultdict(list), defaultdict(list)
            for r in range(sh.header_row + 1, sh.rows + 1):
                v = sh.values.get((r, doc))
                letters, digits = _plain_id(v) if v not in (None, "") and not hasattr(v, "year") else ("", "")
                amounts = tuple(x for c in range(1, sh.cols + 1) if (x := sh.typed(r, c)) and c != doc)
                if len(digits) >= 3 and amounts:
                    docs[digits].append(r)
                    party = tuple(str(sh.values[r, c]) for c in range(1, sh.cols + 1) if isinstance(sh.values.get((r, c)), str) and c != doc and not _NOTE.search(_head(sh, r, c)))
                    rows[digits, amounts, party].append((r, letters))
            if len(docs) < 12 or sum(len(q) > 1 for q in docs.values()) > max(2, 0.05 * len(docs)):
                continue  # documents here have several lines, so two can well be the same
            for (digits, _, _), hits in rows.items():
                if len(hits) > 1 and len({x for _, x in hits} - {""}) <= 1 and not all(_GIVEN_BACK.search(_note(sh, r, doc)) for r, _ in hits):
                    told.append((name, sh, doc, [r for r, _ in hits]))
        if told:
            name, sh, doc, rows = told[0]
            texts = list(dict.fromkeys(str(sh.values[r, doc]) for r in rows))
            out("repeated_row", [b.cell(n, r, d) for n, _, d, q in told for r in q],
                f'{sh.header(rows[0], doc)} {" and ".join(texts)} {"is" if len(texts) == 1 else "look the same:"} on rows {" and ".join(map(str, rows))} of {name}, '
                f"with the same amount" + (f". {_count(len(told) - 1, 'more is', 'more are')} entered twice" if len(told) > 1 else ""))


def _carried_on(folder, out):
    """A figure that should pick up where the last one ended, such as an opening balance, and does not."""
    for b in folder.books:
        for name, sh in b.sheets.items():
            # Across: =C22 in D5, =D22 in E5, and one of them typed.
            by_row = defaultdict(dict)
            for (r, c), text in sh.formulas.items():
                if m := re.fullmatch(r"=\+?([A-Z]{1,3})(\d+)", text):
                    if a1(1, c - 1)[:-1] == m[1] and int(m[2]) != r if c > 1 else False:
                        by_row[r][c] = int(m[2])
            for r, cells in by_row.items():
                source, n = Counter(cells.values()).most_common(1)[0]
                for c in range(min(cells) + 1, max(cells)) if n >= 3 else ():
                    v, last = sh.typed(r, c), sh.values.get((source, c - 1))
                    if v is not None and _number(last) and not same(v, last, 1e-4) and not _note(sh, r, c):
                        out("opening_gap", [b.cell(name, r, c), b.cell(name, source, c - 1)],
                            f'"{sh.label(r, c)}" is typed in as {_fmt(v)}, but "{sh.label(source, c - 1)}" is {_fmt(last)}. The other {n} columns pick up the last figure',
                            [(b.series, b.period, name, r, c, f"={a1(source, c - 1)}")])
            # Down: 'Previous' on each row of a list repeats 'To date' on the row above.
            if not sh.is_list:
                continue
            cols = {c: dict(cells) for c, cells in _typed_columns(sh).items() if len(cells) >= 8 and c <= 40}
            for y, now in cols.items():
                for x, was in cols.items():
                    rows = [r for r in now if x != y and now[r] and was.get(r - 1)]
                    good = [r for r in rows if same(now[r], was[r - 1], 1e-9)]
                    off = [r for r in rows if r not in set(good)]
                    if len(good) >= 8 and 1 <= len(off) <= 0.1 * len(rows) and len({now[r] for r in good}) >= 6:
                        for r in off[:3]:
                            if not _note(sh, r, y):
                                out("opening_gap", [b.cell(name, r, y), b.cell(name, r - 1, x)],
                                    f"{sh.header(r, y)} on row {r} of {name} is {_fmt(now[r])}, but {sh.header(r, x)} on the row above is {_fmt(was[r - 1])}. "
                                    f"In the other {len(good)} rows they are the same")


def _not_counted(folder, out, named):
    """Rows of a list that a summary by name or code passes over, but for the names already reported."""
    for b in folder.books:
        sheets = {n.lower(): (n, sh) for n, sh in b.sheets.items()}
        asked = defaultdict(lambda: (set(), {}))  # list column -> (values asked for, example cells)
        for name, sh in b.sheets.items():
            for (r, c), text in sh.formulas.items():
                if not re.search(r"(SUM|COUNT|AVERAGE)IFS?\(", text, re.I):
                    continue
                for t in _calls(folder.tree(text, b)):
                    pairs = t[2][:2] if t[1] in {"SUMIF", "COUNTIF", "AVERAGEIF"} else t[2][1:] if t[1] in {"SUMIFS", "AVERAGEIFS"} else t[2]
                    for area, want in zip(pairs[::2], pairs[1::2]):
                        if area[0] != "range" or area[1] or area[3][1] != area[4][1]:
                            continue
                        value = want[1] if want[0] in {"str", "num"} else _cell(b, name, want)
                        target = (area[2] or name).lower()
                        if value in (None, "") or isinstance(value, str) and re.match(r"[<>=*?]", value) or hasattr(value, "year") or target not in sheets:
                            continue
                        values, where = asked[target, area[3][0], area[4][0], area[3][1]]
                        values.add(_code(value))
                        where.setdefault((name, want[0] == "ref"), (r, c))
        for (target, r1, r2, c), (values, where) in asked.items():
            name, sh = sheets[target]
            top = max(r1, (sh.header_row or 0) + 1)
            rows = {r: v for r in range(top, min(r2 or sh.rows, sh.rows) + 1)
                    if (v := sh.values.get((r, c))) not in (None, "") and (r, c) not in sh.formulas and not hasattr(v, "year") and not _SUMMARY.match(str(v)) and not re.search("[,;]", str(v))}
            n = Counter(_code(v) for v in rows.values())
            missed = [r for r, v in rows.items() if _code(v) not in values]
            covered = len(rows) - len(missed)
            if len(rows) < 10 or not missed or not covered:
                continue
            if len(values) >= 3:  # a summary with a line for each: nearly every row should be on one
                if len(missed) > 0.1 * len(rows) or len({_code(rows[r]) for r in missed}) > 3:
                    continue
            else:  # it asks for "Y": a "Yes" in the same column is meant to be the same
                missed = [r for r in missed if n[_code(rows[r])] < 0.5 * max(n[v] for v in values) and any(_short(_code(rows[r]), v) for v in values)]
                if not missed:
                    continue
            known = {_code(rows[r]) for r in missed if b.cell(name, r, c) in named}
            missed = [r for r in missed if _code(rows[r]) not in known]
            if not missed:
                continue
            n2 = next(iter(where))[0]
            left = sorted({str(rows[r]) for r in missed})
            out("not_counted", [b.cell(name, r, c) for r in missed],
                f'{", ".join(map(repr, left[:4]))} under {sh.header(missed[0], c) or a1(1, c)[:-1]} on {name} {"is" if len(left) == 1 else "are"} not in any line of the summary on {n2}, '
                f"so {_count(len(missed), 'row is', 'rows are')} left out of it")
        _hidden_misses(folder, b, out)


def _short(a, b):
    """'yes' and 'y', 'approved' and 'appr'. Numbers and single letters apart from yes and no are not short forms."""
    return a != b and not re.search(r"\d", a + b) and ({a, b} in ({"y", "yes"}, {"n", "no"}) or min(len(a), len(b)) >= 3 and (a.startswith(b) or b.startswith(a)))


def _hidden_misses(folder, b, out):
    """=IFERROR(VLOOKUP(...),0) shows 0 when the name is not found, and nobody sees that it was not."""
    lost, fine = defaultdict(list), Counter()
    for name, sh in b.sheets.items():
        for (r, c), text in sh.formulas.items():
            if not re.search(r"IF(ERROR|NA)\(", text, re.I):
                continue
            tree = folder.tree(text, b)
            for t in _walk(tree) if tree else ():
                if t[0] != "fn" or t[1] != "VLOOKUP" or len(t[2]) < 4 or t[2][1][0] != "range" or t[2][1][1]:
                    continue
                want, area = _cell(b, name, t[2][0]), t[2][1]
                target = next((s for n, s in b.sheets.items() if n.lower() == (area[2] or name).lower()), None)
                if target is None or not isinstance(want, str) or not want.strip():
                    continue
                spot = (name, c, target.name, area[3][0], area[4][0], area[3][1])
                keys = _keys(target, *spot[3:])
                if want.strip().casefold() in keys:
                    fine[spot] += 1
                else:
                    twin = next((k for k in keys.values() if key(k) == key(want)), None)
                    lost[spot].append((r, c, want.strip(), twin))
    for (name, _, target, *_), cells in lost.items():
        for r, c, want, twin in cells:
            if twin:
                out("not_counted", [b.cell(name, r, c)], f'"{want}" on {name} is "{twin}" on {target}, so the lookup does not find it. The formula hides that and shows {_fmt(b.sheets[name].values.get((r, c)))}')


# ---- between versions and files ----


def _jumps(folder, out):
    """Figures that hold steady from one version to the next, but for one; and figures that all move, but for one."""
    for old, new, name, was, now in _pairs(folder):
        before, columns = _named_cells(was), defaultdict(list)
        for k, cell in _named_cells(now).items():
            if k in before and not _SUMMARY.match(k[0]):
                a, z = was.typed(*before[k]), now.typed(*cell)
                if a and z:
                    columns[cell[1]].append((cell, before[k], a, z))
        for c, pairs in columns.items():
            steady = [p for p in pairs if 0.75 <= p[3] / p[2] <= 1.33]
            wild = [p for p in pairs if not 1 / 3 < p[3] / p[2] < 3]
            if len(pairs) >= 8 and len(wild) == 1 and len(steady) == len(pairs) - 1:
                cell, then, a, z = wild[0]
                if not _note(now, *cell):
                    out("big_jump", [new.cell(name, *cell), old.cell(name, *then)],
                        f'"{now.label(*cell)}" went from {_fmt(a)} in {old.name} to {_fmt(z)} in {new.name}. The other {len(steady)} in that column hardly moved')
        # Typed every time and never the same twice, down to the last digit, except here. A figure to date stands still when nothing happened.
        so_far = _SO_FAR.search(f"{name} {now.values.get((1, 1))}")
        pairs = [p for ps in columns.values() for p in ps if _digits(p[2]) >= 4 and not so_far and not _SO_FAR.search(_heading(now, *p[0]))]
        still = [p for p in pairs if p[2] == p[3]]
        if len(pairs) >= 6 and len(still) == 1 and not _note(now, *still[0][0]):
            cell, then, a, _ = still[0]
            if sum(p[0][0] == cell[0] or p[0][1] == cell[1] for p in pairs) >= 4:
                out("not_updated", [new.cell(name, *cell), old.cell(name, *then)],
                    f'"{now.label(*cell)}" is {_fmt(a)} in {new.name}, exactly as in {old.name}. The other {len(pairs) - 1} figures typed there all changed')


def _hidden_rows(folder, out):
    """A total over rows that are hidden, so nobody can see why the lines do not add up."""
    for b in folder.books:
        for name, sh in b.sheets.items():
            hidden = sh.hidden_rows
            totals, under = [], []
            for (r, c), text in sorted(sh.formulas.items()) if hidden else ():
                tree = folder.tree(text, b)
                if r in hidden or not tree or tree[:2] != ("fn", "SUM"):
                    continue
                for t in refs(tree):
                    if t[0] == "range" and not t[1] and not t[2] and t[4][0] and t[3][1] == t[4][1] == c:
                        rows = [q for q in range(t[3][0], t[4][0] + 1) if q in hidden and _number(v := sh.values.get((q, c))) and v]
                        shown = [q for q in range(t[3][0], t[4][0] + 1) if q not in hidden and _number(sh.values.get((q, c)))]
                        if rows and len(rows) <= 3 and len(shown) >= 3:  # whole groups folded away are how some reports work
                            totals.append((r, c, rows))
                            under += [(q, c) for q in rows]
            if totals:
                r, c, rows = max(totals, key=lambda t: abs(sum(sh.values[q, t[1]] for q in t[2])))
                out("hidden_row", [b.cell(name, *k[:2]) for k in totals] + [b.cell(name, *k) for k in under],
                    f'"{sh.label(r, c)}" includes hidden row {", ".join(map(str, rows))} ("{sh.row_label(rows[0], c)}", {_fmt(sh.values[rows[0], c])}). Anyone adding up the lines they can see gets a different figure'
                    + (f". {_count(len(totals) - 1, 'more total does', 'more totals do')} the same" if len(totals) > 1 else ""))
