"""Figures pasted from one file into another. They are matched by the name on their row, never by position alone."""
from __future__ import annotations

import re
from collections import Counter, defaultdict

from .books import Folder, same
from .connections import key, siblings
from .findings_base import _SUMMARY, Finding, Handoff, _count, _fmt, _head_value, _heading, _months, _note, _number, _tables
from .formula import a1


def _named_columns(sh):
    """{(table, label column, column): {name: (row, figure)}} for columns of figures beside a column where each name appears once."""
    if hasattr(sh, "named_columns_"):
        return sh.named_columns_
    out, rows = {}, defaultdict(dict)
    for (r, c), v in sh.values.items():
        if v not in (None, ""):
            rows[r][c] = v
    for i, (top, end) in enumerate(_tables(sh)):
        inside = [r for r in range(top + 1, end + 1) if r in rows]
        labels, figures = defaultdict(lambda: defaultdict(list)), defaultdict(dict)
        for r in inside:
            for c, v in rows[r].items():
                if _number(v):
                    figures[c][r] = v
                if isinstance(v, str) or hasattr(v, "year") or isinstance(v, int) and re.search(r"\b(code|id|no|number|ref|sku|item)\b|#", str(rows[top].get(c, "")), re.I):
                    labels[c][str(v)[:10] if hasattr(v, "year") else key(str(v))].append(r)
        columns = {}
        for k in sorted(labels):
            once = {name: q[0] for name, q in labels[k].items() if len(q) == 1 and name}
            if len(once) >= 3 and len(once) >= 0.7 * len(labels[k]):
                columns[k] = once
        for c, cells in figures.items():
            beside = [k for k in columns if k < c]
            for k, once in columns.items():
                if k in beside[:1] + beside[-2:]:
                    named = {name: (r, cells[r]) for name, r in once.items() if r in cells}
                    if len(named) >= 3:
                        out[i, k, c] = named
    sh.named_columns_ = out
    return out


def _agrees(pasted, source):
    """A pasted figure is often rounded to two decimals."""
    return same(pasted, source, 1e-6) or round(pasted, 2) == pasted and abs(pasted) >= 1 and abs(pasted - source) <= 0.00501


def _pasted_columns(folder):
    """Typed columns that hold the results of a calculated column in another file, name for name.

    Returns [(source place, pasted place, [(period, book, source book, equal, different)])]. A place is (series, sheet, column), and equal and
    different list (name, row, figure, source row, source figure)."""
    if hasattr(folder, "pasted_"):
        return folder.pasted_
    home = {b.series: i for i, group in enumerate(siblings(folder)) for b in group}
    votes, tried = defaultdict(Counter), set()
    for period in folder.periods:
        books = [(s, b) for s in folder.series if (b := folder.at(s, period))]
        index, typed = defaultdict(list), []
        for s, b in books:
            for name, sh in b.sheets.items():
                for spot, cells in _named_columns(sh).items():
                    done = sum((r, spot[2]) in sh.formulas for r, _ in cells.values())
                    if 2 * done >= len(cells):
                        for who, (_, v) in cells.items():
                            if v and not _SUMMARY.match(who):
                                index[who, round(v, 2)].append((s, name, *spot))
                    elif not sh.values_only:
                        typed.append((s, b, name, spot, cells))
        for s, b, name, spot, cells in typed:
            hits = defaultdict(set)
            for who, (_, v) in cells.items():
                for src in index.get((who, round(v, 2)), ())[:40]:
                    if home[src[0]] != home[s] and (b.name, src, folder.at(src[0], period).name) not in tried:
                        hits[src].add(v)
            for src, values in hits.items():
                if len(values) >= 3:
                    votes[(s, name, *spot)][src] += len(values)
                    tried.add((b.name, src, folder.at(src[0], period).name))
    best = {}
    for dst, sources in votes.items():
        for src, _ in sources.most_common(12):
            seen, good, total = [], 0, 0
            for period, b in folder.series[dst[0]].items():
                other = folder.at(src[0], period or folder.periods[-1])
                if not other or dst[1] not in b.sheets or src[1] not in other.sheets:
                    continue
                sh, so = b.sheets[dst[1]], other.sheets[src[1]]
                there, equal, differ = _named_columns(so).get(src[2:], {}), [], []
                for who, (r, v) in _named_columns(sh).get(dst[2:], {}).items():
                    if who in there and (r, dst[4]) not in sh.formulas:
                        (equal if _agrees(v, there[who][1]) else differ).append((who, r, v, *there[who]))
                if not equal and not differ:
                    continue
                rows = (equal or differ)[0]
                here, away = _months(dst[1], _heading(sh, rows[1], dst[4])), _months(src[1], _heading(so, rows[3], src[4]))
                if here and away and not here & away:
                    equal, differ = [], equal + differ  # the figures of another month
                good += len(equal) + (len(_wrong_rows(equal, differ)) if equal else 0)
                total += len(equal) + len(differ)
                seen.append((period, b, other, equal, differ))
            enough = [len({v for who, _, v, *_ in e if v and not _SUMMARY.match(who)}) for *_, e, _ in seen]
            if not seen or good < 0.6 * total or max(enough) < (3 if len(seen) > 1 else 4) or 2 * sum(n >= 3 for n in enough) < len(seen):
                continue
            place, rank = (dst[0], dst[1], dst[2], dst[4]), (good, good - total)
            if place not in best or rank > best[place][0]:
                best[place] = rank, src, dst, seen
    folder.pasted_ = [((s[0], s[1], s[4]), (d[0], d[1], d[4]), seen) for _, s, d, seen in best.values()]
    return folder.pasted_


def handoffs(folder: Folder) -> list[Handoff]:
    """Blocks of rows that are in the same order in both files, for the pipeline to follow."""
    out = []
    for (s2, n2, c2), (s, n, c), seen in _pasted_columns(folder):
        versions = [{r: r2 for _, r, _, r2, _ in equal + differ} for *_, equal, differ in seen]
        rows = sorted(r for r in versions[-1] if all(v.get(r, versions[-1][r]) == versions[-1][r] for v in versions))
        while rows:
            n_, shift = 1, versions[-1][rows[0]] - rows[0]
            while n_ < len(rows) and rows[n_] == rows[0] + n_ and versions[-1][rows[n_]] - rows[n_] == shift:
                n_ += 1
            if n_ >= 3:
                out.append(Handoff((s2, n2, rows[0] + shift, c2), (s, n, rows[0], c), n_))
            rows = rows[n_:]
    return out


def _wrong_rows(equal, differ):
    """The figures that are right for another name: pasted in the order of the source, or two that changed places. {row: the other name}"""
    names, figures = {r2: who for who, _, _, r2, _ in equal + differ}, {r2: v2 for *_, r2, v2 in equal + differ}
    if len(differ) == 2:
        (a, r1, v1, q1, w1), (z, r2, v2, q2, w2) = differ
        return {r1: z, r2: a} if _agrees(v1, w2) and _agrees(v2, w1) else {}
    shifts = defaultdict(dict)
    for _, r, v, q, _ in differ:
        for q2, v2 in figures.items():
            if q2 != q and _agrees(v, v2):
                shifts[q2 - r][r] = names[q2]
    best = max(shifts.values(), key=len, default={})
    held = {v for _, r, v, *_ in differ if r in best and v}
    return best if len(best) >= max(3, 0.75 * len(differ)) and len(held) >= 3 else {}


def _copies(folder):
    out, told = [], defaultdict(list)
    home = {b.series: i for i, group in enumerate(siblings(folder)) for b in group}
    for (s2, n2, c2), (s, n, c), seen in _pasted_columns(folder):
        told[s2, home[s]].append((s, (n2, c2), (n, c), seen))
        for period, b, src, equal, differ in seen:
            sh = b.sheets[n]
            differ = [d for d in differ if not _note(sh, d[1], c)]
            if not equal or not differ:
                continue
            fix = {r: (s, period, n, r, c, ("copy", s2, n2, r2, c2)) for _, r, _, r2, _ in differ}
            cells = {r: [b.cell(n, r, c), src.cell(n2, r2, c2)] for _, r, _, r2, _ in differ}
            what = {r: f'"{sh.row_label(r, c) or who}"' for who, r, *_ in differ}
            moved = _wrong_rows(equal, differ)
            if moved:
                rows = [d for d in differ if d[1] in moved]
                who, r, have, _, want = next(d for d in rows if d[2])
                out.append(Finding("wrong_rows", [cells[d[1]][0] for d in rows] + [cells[d[1]][1] for d in rows],
                                   f"{_count(len(rows), 'figure')} under {_heading(sh, r, c)} on {n} belong{'s' if len(rows) == 1 else ''} to other rows of {src.name} › {n2}: "
                                   f"{what[r]} has {_fmt(have)}, but its source says {_fmt(want)}. They were pasted in another order than the names here",
                                   [fix[d[1]] for d in rows]))
                differ = [d for d in differ if d[1] not in moved]
            if len(differ) <= 2:
                for _, r, have, _, want in differ:
                    out.append(Finding("stale_copy", cells[r], f"{what[r]} is {_fmt(have)} in {b.name}, but its source now says {_fmt(want)}", [fix[r]]))
            else:
                _, r, have, _, want = differ[0]
                out.append(Finding("stale_copy", [k for _, r, *_ in differ for k in cells[r]],
                                   f"{len(differ)} of {len(differ) + len(equal)} figures under {_heading(sh, r, c)} on {n} differ from {src.name} › {n2}, where they come from. "
                                   f"{what[r]} is {_fmt(have)}, but its source now says {_fmt(want)}", [fix[r] for _, r, *_ in differ]))
    for (s2, _), blocks in told.items():
        cells, sheets = [], list(dict.fromkeys(n for *_, (n, _), _ in blocks))
        for *_, (n, c), seen in blocks:
            for _, b, _, equal, differ in seen:
                rows = [d[1] for d in equal + differ]
                cells.append(f"{b.cell(n, min(rows), c)}:{a1(max(rows), c)}")
        s, (n2, c2), (n, c), seen = max(blocks, key=lambda x: sum(len(e) for *_, e, _ in x[3]))
        *_, b, src, equal, differ = seen[-1]
        rows = sorted(equal + differ, key=lambda d: d[1])
        out.append(Finding("manual_copy", cells,
                           f"{'Every period ' if len(seen) > 1 else ''}{len(rows)} figures (\"{b.sheets[n].row_label(rows[0][1], c) or rows[0][0]} [{_heading(b.sheets[n], rows[0][1], c)}]\" and below) are pasted from "
                           f"{s2} › {n2} into {s} › {n}" + (f". {_count(len(blocks) - 1, 'more column is', 'more columns are')} pasted between these files" if len(blocks) > 1 else "")
                           + (f", on {', '.join(sheets[:6])}" if len(sheets) > 1 else "")))
    return out


def _keyed(folder):
    """Columns of figures by name: totals by project, hours by person. Long lists are added up by name first."""
    out = []
    for b in folder.books:
        for name, sh in b.sheets.items():
            names = {}
            for c in range(1, min(sh.cols, 30) + 1):
                cells = {r: v for r in range((sh.header_row or 0) + 1, sh.rows + 1)
                         if isinstance(v := sh.values.get((r, c)), str) and (r, c) not in sh.formulas and 2 <= len(v.strip()) <= 60 and not _SUMMARY.match(v)}
                if len(cells) >= 5:
                    names[c] = cells
            for c in range(2, min(sh.cols, 60) + 1):
                figures = {r: v for r in range((sh.header_row or 0) + 1, sh.rows + 1) if _number(v := sh.values.get((r, c)))}
                if len(figures) < 5:
                    continue
                for k, cells in names.items():
                    if k > c:
                        continue
                    sums, where = defaultdict(float), {}
                    for r, v in cells.items():
                        if r in figures:
                            sums[key(v)] += figures[r]
                            where.setdefault(key(v), (r, c, v.strip()))
                    if len(sums) >= 5 and (len(sums) == len([r for r in cells if r in figures]) or sh.is_list and len(sums) <= 60):
                        out.append((b, name, sh, c, dict(sums), where, len(sums) == len([r for r in cells if r in figures])))
    return out


_SO_FAR = re.compile(r"to date|so far|year to|ytd|cumulative|previous|prior|last|opening|brought f|b/f|\bto [a-z]{3}", re.I)
_SUMMING = re.compile(r"^=\+?(SUM\(|[A-Z]{1,3}\d+[-+][A-Z]{1,3}\d+)", re.I)  # a total or a difference on the same sheet


def _files_disagree(folder, out):
    """The same figures by name in two files, equal for nearly every name and not for one or two."""
    if len(folder.books) < 2:
        return
    cols = _keyed(folder)
    group = {b.name: i for i, g in enumerate(siblings(folder)) for b in g}
    index = defaultdict(set)
    for i, (*_, sums, _, _) in enumerate(cols):
        for k, v in sums.items():
            if v:
                index[k, round(v, 2)].add(i)
    votes = Counter()
    for same_figure in index.values():
        if len(same_figure) <= 40:
            votes.update((i, j) for i in same_figure for j in same_figure if i < j)
    told = set()
    for (i, j), n in votes.most_common():
        (b1, n1, s1, c1, v1, w1, single1), (b2, n2, s2, c2, v2, w2, single2) = cols[i], cols[j]
        if n < 5 or b1 is b2 or not (single1 or single2):
            continue
        h1, h2 = _head_value(s1, s1.rows, c1), _head_value(s2, s2.rows, c2)
        if group[b1.name] == group[b2.name] and (n1 == n2 and c1 == c2 or h1 == h2 or not isinstance(h1, str) or not isinstance(h2, str)):
            continue  # the same column a month later is allowed to change
        if b1.period != b2.period and b1.period and b2.period and not any(_SO_FAR.search(str(h)) for h in (h1, h2)):
            continue
        both = [k for k in v1 if k in v2]
        equal = [k for k in both if same(v1[k], v2[k], 1e-6)]
        # Totals built on a wrong figure are wrong too: tell only the figure itself.
        off = [k for k in both if k not in set(equal) and not (single1 and single2 and w1[k][:2] in s1.formulas and w2[k][:2] in s2.formulas)
               and not any(w[k][:2] in s.formulas and _SUMMING.search(s.formulas[w[k][:2]]) for w, s, one in ((w1, s1, single1), (w2, s2, single2)) if one and (single1 and single2))]
        if len({round(v1[k], 2) for k in equal if v1[k]}) < 5 or not 1 <= len(off) <= 2 or len(equal) < 0.6 * len(both):
            continue
        for k in off:
            # Point at the typed figure: the other one is worked out from the entries.
            sides = [(b1, n1, s1, w1[k], v1[k], single1), (b2, n2, s2, w2[k], v2[k], single2)]
            sides.sort(key=lambda s: (not s[5], s[2].typed(*s[3][:2]) is None))
            (ba, na, sa, (r, c, label), a, _), (bb, nb, sb, (r2, c2_, _), z, _) = sides
            if sa.typed(r, c) is None or (ba.name, na, r, c) in told or _note(sa, r, c):
                continue
            told.add((ba.name, na, r, c))
            out("files_disagree", [ba.cell(na, r, c), bb.cell(nb, r2, c2_)],
                f'"{label}" is {_fmt(a)} in {ba.name} ({na}) but {_fmt(z)} in {bb.name} ({nb}). The other {len(equal)} figures there agree')
