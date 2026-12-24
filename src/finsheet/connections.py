"""How the workbooks connect. Each link says whether the files state it or we inferred it, and why."""
from __future__ import annotations

import re
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path

from rapidfuzz import fuzz
from rapidfuzz.distance import OSA

from .books import Folder, split_name
from .findings_base import _tables
from .formula import a1, refs
from .periods import fold
from .runtime import ERRORS

_COMPANY = re.compile(r"\b(ltd|limited|inc|llc|plc|gmbh|sa de cv|s ?a|co|company|corp|corporation|bv|srl)\b")
_NOT_NAMES = {"yes", "no", "n/a", "na", "tbc", "tbd", "open", "closed", "done", "pending", "total", "none", "null", "unknown", "other", "various"}


@dataclass
class Column:
    """A column of names or codes: suppliers, staff, products, order numbers."""
    series: str
    sheet: str
    header: str
    col: int
    cells: dict  # value -> first cell
    named: bool = False  # the column has a real header, and is not a page title or the first value

    @property
    def place(self):
        return f"{self.series} › {self.sheet} › {self.header}"


@dataclass
class Link:
    kind: str      # formula, pasted or shared names
    basis: str     # stated or inferred
    a: str
    b: str
    why: str


def key(value) -> str:
    """'Oakridge Packaging Ltd.' and 'OAKRIDGE PACKAGING' become the same."""
    t = re.sub(r"[^a-z0-9]+", " ", re.sub(r"(?<=\w)['’`´](?=s\b)", "", fold(value)).replace("&", " and ")).strip()
    return re.sub(r"\s+", " ", _COMPANY.sub(" ", t)).strip() or t


def columns(folder: Folder):
    out = []
    for series, versions in folder.series.items():
        b = list(versions.values())[-1]
        for name, sh in b.sheets.items():
            if not sh.visible:
                continue
            by_col = defaultdict(dict)
            top = sh.header_row or 0
            for (r, c) in sorted(sh.values):
                v = sh.values[r, c]
                if r > top and isinstance(v, str) and (r, c) not in sh.formulas and 2 <= len(v.strip()) <= 60 and v not in ERRORS:
                    by_col[c].setdefault(v.strip(), a1(r, c))
            for c, cells in by_col.items():
                cells = {v: ref for v, ref in cells.items() if fold(v) not in _NOT_NAMES and not re.match(r"(sub)?total\b", v, re.I)}
                if len(cells) >= 4:
                    head = str(sh.values.get((top, c)) or "").strip() if top else ""
                    out.append(Column(series, name, head or "first column" if c == 1 else head or f"column {a1(1, c)[:-1]}", c, cells,
                                      bool(head) and head not in cells))
    return out


# ---- versions: the same workbook for another month, week or job ----

def _layout(b):
    plain = lambda v: re.sub(r"[\d\W_]+", " ", v.lower()).strip()  # noqa: E731
    return {plain(n) or n: {t for (r, c), v in sh.values.items() if r <= 60 and c <= 30 and isinstance(v, str) and (t := plain(v))}
            for n, sh in b.sheets.items()}


def siblings(folder):
    """Workbooks with the same layout, in order: [[January, February, ...], ...]. Names alone do not say it: 'Rota wc 03 Nov'."""
    if hasattr(folder, "siblings_"):
        return folder.siblings_
    shapes = {b.name: _layout(b) for b in folder.books}

    def match(a, b):
        x, y = shapes[a.name], shapes[b.name]
        both = [n for n in x if n in y]
        if len(both) < 0.6 * max(len(x), len(y)):
            return False
        # Long lists hold different names each month, so compare the smaller set.
        small = [(len(x[n] & y[n]), min(len(x[n]), len(y[n]))) for n in both]
        return sum(k for _, k in small) >= 4 and sum(s for s, _ in small) >= 0.6 * sum(k for _, k in small)

    natural = lambda b: (b.period, [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", b.name.lower()) if t.isdigit()], b.name)  # noqa: E731
    groups = []
    for b in folder.books:
        home = next((g for g in groups if g[0].series == b.series or match(g[0], b)), None)
        home.append(b) if home else groups.append([b])
    folder.siblings_ = [sorted(g, key=natural) for g in groups]
    return folder.siblings_


def shared_lists(folder: Folder):
    """Pairs of columns in different places that hold the same names."""
    cols, out = columns(folder), []
    keyed = [{key(v): v for v in c.cells} for c in cols]
    for i, a in enumerate(cols):
        for j in range(i + 1, len(cols)):
            b = cols[j]
            if (a.series, a.sheet) == (b.series, b.sheet):
                continue
            both = keyed[i].keys() & keyed[j].keys()
            if len(both) >= 4 and len(both) >= 0.6 * min(len(keyed[i]), len(keyed[j])):
                out.append((a, b, both))
    return out


def _typo(a, b, swaps=1):
    """One slip of the keyboard apart: 'Nordic' and 'Nordik', but not 'East' and 'West' or 'Fee' and 'Fees'.

    With swaps=0, a different letter in a word of the same length is not enough: 'Brampton' and 'Brompton' are both places."""
    pairs = [(x, y) for x, y in zip(a.split(), b.split()) if x != y]
    return len(a.split()) == len(b.split()) and len(pairs) == 1 and all(
        min(len(x), len(y)) >= 5 and x[0] == y[0] and not re.search(r"\d", x + y) and x.rstrip("s") != y.rstrip("s")
        and OSA.distance(x, y) <= (2 if min(len(x), len(y)) >= 9 else 1)
        and (swaps or len(x) != len(y) or sorted(x) == sorted(y)) for x, y in pairs)


def _alike(a, b):
    """Do two headers name the same thing, such as 'Supplier' and 'Supplier name'?"""
    a, b = key(a), key(b)
    return fuzz.ratio(a, b) >= 80 or bool(set(a.split()) & set(b.split()) - {"name", "code", "number", "no", "id", "type", "date"})


def typos(folder: Folder):
    """A name typed one way many times and another way once or twice, in the same column of a list."""
    out = []
    for c in columns(folder):
        book = list(folder.series[c.series].values())[-1]
        sh = book.sheets[c.sheet]
        if not c.named or not sh.is_list or re.search(r"\b(first|given|fore|middle|initials?)\b|forename", c.header, re.I):
            continue  # Alison and Allison are two people
        n = Counter(sh.values[k].strip() for k in sh.values if k[1] == c.col and isinstance(sh.values[k], str))
        usual, rare = [v for v in c.cells if n[v] >= 5], [v for v in c.cells if n[v] <= 2]
        if len(c.cells) > 0.5 * sum(n[v] for v in c.cells) or len(usual) * len(rare) > 1_000_000:
            continue  # free text, or codes that are all different
        pairs = [(v, u) for v in rare for u in usual if n[u] >= 5 * n[v] and _typo(key(v), key(u), 0)]
        if pairs:
            out.append(("name_mismatch", [f"{book.name} › {c.sheet}!{c.cells[v]}" for v, _ in pairs],
                        "; ".join(f'"{v}" and "{u}"' for v, u in pairs[:5]) + (f" and {len(pairs) - 5} more" if len(pairs) > 5 else "")
                        + f" look like the same thing, typed two ways in {c.place}. Totals by name will split them"))
    return out


_RETIRED = re.compile(r"\b(old|do not use|don.?t use|not in use|superseded|replaced by|archived?|obsolete|outdated|expired|no longer|previous|prior|draft|test|example)\b", re.I)


def _master(folder, c: Column):
    """A plain list where each name appears once, such as a supplier list: no formulas, no month in the file name, and not marked as out of use."""
    versions = folder.series[c.series]
    book = list(versions.values())[-1]
    sh = book.sheets[c.sheet]
    titles = [str(v) for (r, _), v in sh.values.items() if r < (sh.header_row or 1) and isinstance(v, str)]
    if any(_RETIRED.search(re.sub("_", " ", t)) for t in [c.sheet, book.path.stem, *titles]):
        return False
    filled = sum(1 for (r, k), v in sh.values.items() if k == c.col and r > (sh.header_row or 0) and isinstance(v, str))
    return len(versions) == 1 and not sh.formulas and c.col <= 2 and filled == len(c.cells)


_ELSEWHERE = re.compile(r"('[^']+'|[\w.\]\[]+)!\$?[A-Z]+\$?\d*(:\$?[A-Z]+\$?\d*)?")  # cells of another sheet


def _entries(folder, c: Column):
    """The values that name an entry: not headings with nothing beside them, not figures worked out from the rows above, not another table below."""
    sh = list(folder.series[c.series].values())[-1].sheets[c.sheet]
    beside, end = {}, next((end for top, end in _tables(sh) if top == sh.header_row), sh.rows)
    for v, ref in c.cells.items():
        r = int(re.sub(r"\D", "", ref))
        if r > end or re.match(r"(all|value|sum|average|count)\b", v, re.I):
            continue
        row = [k for k in range(1, sh.cols + 1) if k != c.col and sh.values.get((r, k)) not in (None, "")]
        adds = False
        for k in row:  # =SUM(B4:B9) or =B9/60 below the entries, but not =B$2 for a rate that every entry uses
            here, col = _ELSEWHERE.sub("", sh.formulas.get((r, k), "")), a1(1, k)[:-1]
            adds = adds or bool(re.search(rf"(?<![A-Z]){col}(?!{r}\b)\d+|\b{col}\$?\d+:\$?{col}\$?\d+", here))
        beside[v] = 0 if adds else len(row)
    if not beside:
        return set()
    usual = sorted(beside.values())[len(beside) // 2]
    return {v for v, n in beside.items() if n >= usual / 2}


def name_findings_data(folder: Folder, shared):
    """Spelling differences between lists that should match, and names missing from a master list."""
    seen, out = set(), []
    home = {b.series: i for i, group in enumerate(siblings(folder)) for b in group}

    def cell(c, v):
        return f"{list(folder.series[c.series].values())[-1].name} › {c.sheet}!{c.cells[v]}"

    def plain(v):  # Excel's own lookups ignore case
        return " ".join(v.split()).lower() if v == v.strip() else v.lower()

    for a, b, both in shared:
        ka, kb = {key(v): v for v in a.cells}, {key(v): v for v in b.cells}
        # Headings and captions differ by a colon or a dash all the time. It matters where both columns are lists with a header.
        lists = [c.named and list(folder.series[c.series].values())[-1].sheets[c.sheet].is_list for c in (a, b)]
        pairs = [(ka[k], kb[k]) for k in ka if k in both and all(lists) and plain(ka[k]) != plain(kb[k])
                 and plain(ka[k]) not in map(plain, b.cells) and plain(kb[k]) not in map(plain, a.cells)]
        for xs, ys, flip in ((ka, kb, False), (kb, ka, True)):
            for x in xs:
                if not any(lists) or x in both or len(x) < 6 or len(x) > 40 or re.search(r"\d", x):
                    continue
                score, y = max(((fuzz.ratio(x, y), y) for y in ys if len(y.split()) == len(x.split())), default=(0, ""))
                if score >= 85 and _typo(x, y):
                    pairs.append((ys[y], xs[x]) if flip else (xs[x], ys[y]))
        new = [p for p in dict.fromkeys(pairs) if frozenset(p) not in seen and (key(p[0]) == key(p[1]) or frozenset(map(key, p)) not in seen)]
        seen |= {q for p in new for q in (frozenset(p), frozenset(map(key, p)))}
        if new:
            out.append(("name_mismatch", [cell(c, v) for p in new for c, v in zip((a, b), p)],
                        "; ".join(f'"{x}" and "{y}"' for x, y in new[:5]) + (f" and {len(new) - 5} more" if len(new) > 5 else "")
                        + f" look like the same thing, in {a.place} and {b.place}. Lookups and totals by name will miss them"))
        for m, o, km, ko in ((a, b, ka, kb), (b, a, kb, ka)):
            if not _master(folder, m) or _master(folder, o) or not (m.named and o.named and _alike(m.header, o.header)):
                continue
            paired = {v for p in pairs for v in p}
            if home[m.series] == home[o.series] and m.series != o.series:
                continue  # last week's list of the same report is not the master of this week's
            real = _entries(folder, o)
            # 'Okonjo-Reyes, M.' is on the list as 'Dr Mina Okonjo-Reyes': the same person, not a missing one.
            words = Counter(w for k in km for w in set(k.split()) if len(w) >= 5 and not w.isdigit())
            missing = [ko[k] for k in ko if k not in km and ko[k] in real and ko[k] not in paired and (ko[k], m.place) not in seen
                       and not any(words[w] == 1 for w in k.split())]
            if missing and sum(k not in km for k in ko) <= 0.4 * len(ko):
                seen |= {(v, m.place) for v in missing}
                out.append(("not_in_list", [cell(o, v) for v in missing],
                            f"{', '.join(repr(v) for v in missing[:6])} used in {o.place} but not in the list {m.place}"))
    return out


def connections(folder: Folder, handoffs) -> list[Link]:
    out, seen = [], set()
    for series, versions in folder.series.items():
        for b in versions.values():
            for name, sh in b.sheets.items():
                for text in sh.formulas.values():
                    if "[" not in text:
                        continue
                    tree = folder.tree(text, b)
                    for t in refs(tree) if tree else ():
                        if t[1]:
                            file = b.links.get(t[1], t[1])
                            target = split_name(Path(file).stem)[0]
                            if (series, target) not in seen:
                                seen.add((series, target))
                                have = "" if target in folder.series else ". That file is not in the folder"
                                out.append(Link("formula", "stated", f"{target} › {t[2]}", f"{series} › {name}",
                                                f"a formula in {b.name} reads {file}{have}"))
    for h in handoffs:
        (s2, n2, *_), (s, n, *_) = h.src, h.dst
        out.append(Link("pasted", "inferred", f"{s2} › {n2}", f"{s} › {n}",
                        f"the same {h.size} figures appear in both, period after period"))
    # Lists that share names, gathered into one link per kind of thing: suppliers, staff, regions.
    groups = []
    for a, b, both in shared_lists(folder):
        hit = [g for g in groups if a.place in g[0] or b.place in g[0]]
        merged = ({a.place, b.place}.union(*(g[0] for g in hit)), set(both).union(*(g[1] for g in hit)))
        groups = [g for g in groups if g not in hit] + [merged]
    for places, names in groups:
        places, names = sorted(places), sorted(names)
        out.append(Link("shared names", "inferred", places[0], "; ".join(places[1:]),
                        f"{len(names)} names in common, such as {', '.join(names[:3])}"))
    return out
