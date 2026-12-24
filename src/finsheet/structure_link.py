"""What the columns are: names, types, keys, and how one table points at another. No AI here."""
from __future__ import annotations

import datetime as dt
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from itertools import combinations

from rapidfuzz import fuzz

from .connections import key as same_word
from .periods import fold
from .structure_find import Grid, Table, kind

SQL_TYPE = {"text": "TEXT", "whole number": "BIGINT", "decimal": "NUMERIC", "money": "NUMERIC", "percentage": "NUMERIC",
            "date": "DATE", "date and time": "TIMESTAMP", "time": "TIME", "yes/no": "BOOLEAN"}
NUMBERS = {"whole number", "decimal", "money", "percentage"}
_RESERVED = {"order": "order_no", "user": "user_name", "group": "group_name", "end": "end_at", "start": "start_at", "to": "to_value",
             "from": "from_value", "table": "table_name", "column": "column_name", "check": "check_value", "desc": "description",
             "default": "default_value", "limit": "limit_value", "references": "reference", "primary": "is_primary", "all": "all_values",
             "case": "case_no", "when": "when_at", "for": "for_value", "in": "in_value", "out": "out_value", "on": "on_value",
             "and": "and_value", "or": "or_value", "not": "not_value", "select": "selected", "where": "place", "offset": "offset_value",
             "union": "union_name", "unique": "is_unique", "using": "using_value", "with": "with_value", "window": "window_name",
             "values": "all_values", "grant": "grant_name", "left": "left_value", "right": "right_value", "full": "full_value",
             "inner": "inner_value", "outer": "outer_value", "cross": "cross_value", "natural": "natural_value", "is": "is_value",
             "as": "as_value", "by": "by_value", "into": "into_value", "create": "created", "distinct": "is_distinct", "else": "other",
             "then": "then_value", "null": "null_value", "true": "true_value", "false": "false_value", "like": "like_value",
             "index": "index_no", "add": "added", "exists": "exists_value", "having": "having_value", "set": "set_name", "update": "updated",
             "delete": "deleted", "insert": "inserted", "drop": "dropped", "alter": "altered", "between": "between_value", "any": "any_value",
             "some": "some_value", "analyze": "analysis", "array": "array_value", "both": "both_values", "cast": "cast_value",
             "collate": "collation", "constraint": "constraint_name", "do": "do_value", "except": "exception", "fetch": "fetched",
             "foreign": "is_foreign", "initially": "initial", "intersect": "intersection", "lateral": "lateral_value", "leading": "lead",
             "only": "only_value", "placing": "placement", "returning": "returned", "similar": "similar_value", "trailing": "trail",
             "variadic": "variable", "verbose": "detail", "asc": "ascending", "join": "joined", "transaction": "transaction_ref",
             "commit": "committed", "if": "condition", "isnull": "is_null", "notnull": "is_not_null", "freeze": "frozen", "binary": "is_binary",
             "current_date": "current_day", "authorization": "authorisation", "symmetric": "is_symmetric", "tablesample": "sample"}
_ID = re.compile(r"\b(no|nr|num|number|code|id|ref|reference|sku|isin|vat id|iban|key)\b|#")
_MONEY = re.compile(r"\b(amounts?|prices?|costs?|net|gross|fees?|salar(y|ies)|budget|invoiced|paid|payable|spend|revenue|sales|values?|balance|"
                    r"rate|vat|tax|total|cash|income|expenses?|debit|credit|charge|retention|wages?|cogs|ebitda|profit|margin)\b")
_NOT_MONEY = re.compile(r"%|\b(hours?|days?|units?|qty|quantity|count|covers?|headcount|orders|customers|percent|per cent|shares|"
                        r"number|no|vat rate|tax rate|growth|chance|year|age|fte)\b")
_CURRENCY = [("EUR", r"\beur\b|€"), ("GBP", r"\bgbp\b|£"), ("USD", r"\busd\b|us\$"), ("MXN", r"\bmxn\b"), ("CAD", r"\bcad\b|c\$"),
             ("AUD", r"\baud\b|a\$"), ("CHF", r"\bchf\b"), ("JPY", r"\bjpy\b|¥"), ("INR", r"\binr\b|₹"), ("USD", r"(?<![a-z])\$")]
_BLANKS = {"-", "–", "—", "n/a", "na", "n.a.", "tbc", "tbd", "off", "nil", "none", "?", "x", "pending", "."}


@dataclass
class Field:
    key: str                  # how the same column is recognised in another month
    title: str                # the header as written
    role: str                 # partition, section, label, dim, value
    name: str = ""
    type: str = "text"
    currency: str = ""
    description: str = ""
    at: dict = field(default_factory=dict)    # source number -> column on the sheet
    words: tuple = ()         # the two words behind a yes/no column, such as ("Y", "N")
    entered: bool = False     # only the cells typed over a formula
    has_blanks: bool = False
    code: str = ""            # the name chosen by code, which model.json refers to
    told: str = ""            # a description from model.json

    @property
    def sql(self):
        return SQL_TYPE[self.type]


@dataclass
class Source:
    """One table on one sheet that feeds a data table."""
    grid: Grid
    table: Table
    partition: dict = field(default_factory=dict)


@dataclass
class Row:
    src: int
    r: int
    values: dict
    at: dict = field(default_factory=dict)    # for figures that were spread over columns: field key -> column on the sheet


@dataclass
class Calc:
    """A column that Excel calculates, so it is a definition and not a fact."""
    key: str
    title: str
    at: dict
    name: str = ""
    words: str = ""
    sql: str = ""
    how: str = ""             # "sql" or "saved"
    code: str = ""
    note: str = ""            # why there is no SQL for it
    told: str = ""            # a description from model.json


@dataclass
class Data:
    id: str
    title: str
    fields: list
    rows: list
    sources: list
    name: str = ""
    description: str = ""
    kind: str = "table"       # table, details (rows of a wider table), reference, assumptions
    parent: object = None
    primary: list = field(default_factory=list)  # field keys; empty means the source cell is the key
    calcs: list = field(default_factory=list)
    files: str = ""           # which report it comes from, in words
    told: str = ""            # a description from model.json

    def field(self, key):
        return next((f for f in self.fields if f.key == key), None)

    @property
    def long(self):
        return any(f.role == "dim" for f in self.fields) or self.kind == "assumptions"

    def values(self, key):
        return [r.values.get(key) for r in self.rows]


# ---------------------------------------------------------------- names


def snake(text, fallback="column"):
    t = fold(text).replace("%", " percent ").replace("&", " and ").replace("#", " number ")
    t = re.sub(r"'s\b", "s", t)
    t = re.sub(r"_+", "_", re.sub(r"[^\w]+", "_", t)).strip("_")
    t = re.sub(r"^(percent)_(.+)$", r"\2_percent", t)
    if not t:
        t = fallback
    if t[:1].isdigit():
        t = "n_" + t
    while len(t.encode()) > 55:
        t = t[:-1].rstrip("_")
    return _RESERVED.get(t, t)


def unique(name, taken):
    out, n = name, 2
    while out in taken:
        out, n = f"{name}_{n}", n + 1
    taken.add(out)
    return out


def singular(word):
    if re.search(r"(ss|us|is|news|series)$", word) or len(word) < 4:
        return word
    return re.sub(r"ies$", "y", word) if word.endswith("ies") else re.sub(r"(ch|sh|x|ss)es$", r"\1", word) if re.search(
        r"(ch|sh|x|ss)es$", word) else word[:-1] if word.endswith("s") else word


def plural(word):
    last = word.split("_")[-1]
    if singular(last) != last:
        return word
    return word[:-1] + "ies" if re.search(r"[^aeiou]y$", word) else word + "es" if re.search(r"(s|x|ch|sh)$", word) else word + "s"


# ---------------------------------------------------------------- types


def as_number(text):
    """A number typed as text, only when it can be read in one way."""
    t = re.sub(r"[\s$€£\u00a0]", "", text)
    neg = bool(re.fullmatch(r"\(.*\)|-.*", t))
    t = t.strip("()-")
    pct = t.endswith("%")
    t = t.rstrip("%")
    if not re.fullmatch(r"(\d{1,3}(,\d{3})+|[1-9]\d*|0)(\.\d+)?", t):
        return None
    v = float(t.replace(",", "")) * (-1 if neg else 1) / (100 if pct else 1)
    return int(v) if v.is_integer() and not pct else v


def _text_dates(texts):
    """{text: date} when the column itself shows which part is the day, else {}."""
    iso = {t: re.fullmatch(r"(\d{4})-(\d\d)-(\d\d)", t.strip()) for t in texts}
    parts = {t: re.fullmatch(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", t.strip()) for t in texts}
    try:
        if all(iso.values()):
            return {t: dt.datetime(int(m[1]), int(m[2]), int(m[3])) for t, m in iso.items()}
        if not all(parts.values()):
            return {}
        first, second = max(int(m[1]) for m in parts.values()), max(int(m[2]) for m in parts.values())
        if (first > 12) == (second > 12):
            return {}
        return {t: dt.datetime(int(m[3]), int(m[2] if first > 12 else m[1]), int(m[1] if first > 12 else m[2])) for t, m in parts.items()}
    except ValueError:
        return {}


def settle(data, f, formats, context, misfit):
    """Give a column its type and turn every value into it. What does not fit goes to misfit(row, field, value, why)."""
    vals = [(row, v) for row in data.rows if (v := row.values.get(f.key)) is not None]
    f.has_blanks = len(vals) < len(data.rows)
    if not vals:
        return
    count = Counter(kind(v) for _, v in vals)
    words = [v for _, v in vals if kind(v) == "t"]
    n, total = count["n"], len(vals)
    stray = {fold(w) for w in words}
    few = len(words) <= 0.2 * total or stray <= _BLANKS and len(words) <= 0.6 * total or len(stray) <= 2 and len(words) <= 0.35 * total
    if f.role in ("partition", "section", "dim"):
        kind_of = "date" if f.key == "date" else "text"
    elif words and len(words) == total:
        kind_of = "text"
        low = {fold(w) for w in words}
        pair = next((p for p in (("y", "n"), ("yes", "no"), ("true", "false"), ("si", "no"), ("ja", "nein"), ("oui", "non")) if low == set(p)), None)
        if pair and total >= 3:
            f.words = tuple(Counter(w for w in words if fold(w) == p).most_common(1)[0][0] for p in pair)
            kind_of = "yes/no"
        elif dates := _text_dates(set(words)):
            kind_of = "date"
            for row, v in vals:
                row.values[f.key] = dates[v]
            vals = [(row, row.values[f.key]) for row, _ in vals]
        elif all(as_number(w) is not None for w in words) and total >= 3 and not _ID.search(fold(f.title)) and f.role == "value":
            kind_of = "number"
    elif n and count["d"] == 0 and count["b"] == 0:
        kind_of = "number" if few or n == total else "text"
    elif count["d"] and n + count["b"] == 0:
        kind_of = "date" if few or count["d"] == total else "text"
    elif count["b"] == total:
        kind_of = "yes/no"
    else:
        top = max("ndbt", key=lambda k: count[k])
        kind_of = {"n": "number", "d": "date", "b": "yes/no", "t": "text"}[top] if count[top] >= 0.8 * total else "text"

    if kind_of == "number":
        good = []
        for row, v in vals:
            if kind(v) == "t" and (x := as_number(v)) is not None:
                misfit(row, f, v, "a number typed as text. It was read as a number", kept=True)
                row.values[f.key] = v = x
            if kind(v) == "n":
                good.append(v)
            else:
                misfit(row, f, v, "not a number")
                row.values[f.key] = None
                f.has_blanks = True
        f.type = _number_type(f, good, formats, context)
    elif kind_of == "date":
        good = []
        for row, v in vals:
            if kind(v) != "d":
                misfit(row, f, v, "not a date")
                row.values[f.key] = None
                f.has_blanks = True
            else:
                good.append(v)
        if good and all(isinstance(v, (dt.time, dt.timedelta)) for v in good):
            f.type = "text"
            for row, v in vals:
                if row.values[f.key] is not None:
                    row.values[f.key] = str(v)
        elif any(isinstance(v, (dt.time, dt.timedelta)) for v in good):
            f.type = "text"
            _as_text(vals, f)
        else:
            timed = any(isinstance(v, dt.datetime) and (v.hour or v.minute or v.second) for v in good)
            f.type = "date and time" if timed else "date"
    elif kind_of == "yes/no":
        f.type = "yes/no"
        for row, v in vals:
            if isinstance(v, bool):
                continue
            row.values[f.key] = fold(v) == fold(f.words[0]) if f.words else None
            if not f.words:
                misfit(row, f, v, "not yes or no")
    else:
        f.type = "text"
        _as_text(vals, f)


def _as_text(vals, f):
    for row, v in vals:
        if not isinstance(v, str):
            row.values[f.key] = ("TRUE" if v else "FALSE") if isinstance(v, bool) else repr(v) if isinstance(v, float) else \
                v.isoformat(sep=" ").replace(" 00:00:00", "") if isinstance(v, dt.datetime) else str(v)


def currency_of(text):
    t = fold(text)
    return next((code for code, pat in _CURRENCY if re.search(pat, t)), "")


def _number_type(f, vals, formats, context):
    head = fold(f.title)
    fmt = Counter("%" if "%" in x else currency_of(re.sub(r"\[\$([^\]-]*)[^\]]*\]", r"\1", x.replace('"', ""))) for x in formats)
    top = fmt.most_common(1)[0][0] if fmt else ""
    if top == "%" or "%" in head and all(abs(v) <= 20 for v in vals):
        return "percentage"
    if top or currency_of(head):
        f.currency = currency_of(head) or top
        return "money"
    if _MONEY.search(head) and not _NOT_MONEY.search(head) and (context or f.title != "Value" or not f.key.startswith("figure")):
        f.currency = context
        return "money"
    return "whole number" if all(float(v).is_integer() and abs(v) < 9e15 for v in vals) else "decimal"


# ---------------------------------------------------------------- keys


def _distinct(data, keys):
    seen = set()
    for row in data.rows:
        k = tuple(row.values.get(x) for x in keys)
        if None in k or k in seen:
            return False
        seen.add(k)
    return True


def find_key(data):
    """The columns that name a row once and only once. [] when there are none, and then the source cell is the key."""
    if not data.rows:
        return []
    parts = [f.key for f in data.fields if f.role in ("partition", "section") and any(v is not None for v in data.values(f.key))]
    if data.long:
        labels = [f.key for f in data.fields if f.role in ("label", "dim")]
        ok = [k for k in parts if None not in data.values(k)] + labels
        return ok if _distinct(data, ok) else []

    def usable(f):
        if f.entered or f.type not in ("text", "whole number", "date"):
            return False
        vals = [v for v in data.values(f.key) if v is not None]
        return len(vals) == len(data.rows) and (f.type != "text" or sum(map(len, vals)) <= 40 * len(vals))

    ids = [f for f in data.fields if f.role in ("label", "value") and _ID.search(fold(f.title)) and usable(f)]
    labels = [f for f in data.fields if f.role == "label" and f not in ids and usable(f)]
    names = [f for f in labels if f.type != "date"] + [f for f in labels if f.type == "date"]
    first = next((f for f in data.fields if f.role == "label"), None)
    names = [f for f in names if (f.type != "date" or f is first) and not re.search(r"\b(description|details|notes?|comments?)\b", fold(f.title))]
    for f in ids + names:
        if _distinct(data, [f.key]) and (len(data.rows) >= 2 or f is (ids + names)[0]) and f.type != "date":
            return [f.key]
    other, period = [p for p in parts if p != "period"], [p for p in parts if p == "period"]
    for extra in ([p for p in ([other] if other else [])] + ([period] if period else []) + ([period + other] if period and other else [])) or [[]]:
        for f in ids + names:
            if _distinct(data, extra + [f.key]):
                return extra + [f.key]
    for size in (2,):
        for some in combinations((ids + names)[:5], size):
            k = [f.key for f in some]
            if len(data.rows) >= 5 and _distinct(data, k):
                return k
            if len(data.rows) >= 5 and parts and _distinct(data, parts + k):
                return parts + k
    return []


# ---------------------------------------------------------------- links between tables


@dataclass
class Link:
    child: Data
    child_keys: list
    parent: Data
    parent_keys: list
    basis: str               # "formula" or "values"
    why: str
    rate: float = 1.0        # share of filled rows that find their match
    missing: list = field(default_factory=list)

    @property
    def id(self):
        def side(d, keys):
            return f"{d.id}.{'+'.join(d.field(k).code for k in keys) or 'source_row'}"
        return f"{side(self.child, self.child_keys)} -> {side(self.parent, self.parent_keys)}"


def _names_in(data, f):
    return {v for v in data.values(f.key) if v is not None}


def _is_name(data, f):
    """Could this column hold suppliers, staff, products, codes?"""
    if f.role == "dim" or f.key == "period" or f.entered or f.type not in ("text", "whole number"):
        return False
    vals = _names_in(data, f)
    if len(vals) < 2 or f.type == "whole number" and not (_ID.search(fold(f.title)) and f.role == "label"):
        return False
    if f.type == "text":
        return sum(len(v) for v in vals) <= 32 * len(vals) and not re.search(r"\b(notes?|comments?|description|details|basis|remarks?|unit)\b", fold(f.title))
    return True


def _word(f):
    return singular(re.split(r"[ _]", fold(f.title))[-1]) if f.title else ""


def is_id(title):
    return bool(_ID.search(fold(title).replace("_", " ")))


GENERIC = {"name", "", "column", "item", "line", "code", "id", "type", "no", "description", "label", "value", "title"}


def match_columns(tables, stated):
    """Groups of columns that hold the same names. stated: {((table, key), (table, key)): why} from formulas."""
    cols = [(d, f, {fold(v) if isinstance(v, str) else v for v in _names_in(d, f)}) for d in tables if d.kind not in ("assumptions", "details") for f in d.fields if _is_name(d, f)]
    pairs = []
    for (a, fa, va), (b, fb, vb) in combinations(cols, 2):
        if a is b or fa.type != fb.type:
            continue
        why = stated.get(((a.id, fa.key), (b.id, fb.key))) or stated.get(((b.id, fb.key), (a.id, fa.key)))
        both, small = len(va & vb), min(len(va), len(vb))
        alike = _word(fa) == _word(fb) and _word(fa) not in GENERIC
        if why and both or alike and both >= 2 and both >= 0.5 * small or both >= 4 and both >= 0.75 * small:
            pairs.append(((a, fa), (b, fb), why or ""))
    groups = []
    for a, b, why in pairs:
        ids = {(a[0].id, a[1].key), (b[0].id, b[1].key)}
        hit = [g for g in groups if ids & g["ids"]]
        new = {"ids": set(ids), "cols": {(a[0].id, a[1].key): a, (b[0].id, b[1].key): b}, "why": {frozenset(ids): why} if why else {}}
        for g in hit:
            new["ids"] |= g["ids"]
            new["cols"].update(g["cols"])
            new["why"].update(g["why"])
        groups = [g for g in groups if g not in hit] + [new]
    return groups


def link(tables, stated, taken):
    """(links, new reference tables, spelling proposals)"""
    links, made, proposals = [], [], []
    groups = match_columns(tables, stated)
    grouped = {i for g in groups for i in g["ids"]}
    for d in tables:
        for f in d.fields:
            if d.kind not in ("assumptions", "details") and (d.id, f.key) not in grouped and _is_name(d, f) and d.primary != [f.key]:
                names = _names_in(d, f)
                if len(names) <= 0.5 * len(d.rows):  # used again and again, so a second spelling matters
                    proposals += _spellings([(d, f)], names)
    for g in groups:
        cols = sorted(g["cols"].values(), key=lambda x: (x[0].id, x[1].key))
        proposals += _spellings(cols, set().union(*(_names_in(d, f) for d, f in cols)))
        cols = _same_kind(cols)
        if len({d.id for d, _ in cols}) < 2:
            continue
        everything = set().union(*(_names_in(d, f) for d, f in cols))
        uses = {id(c): _names_in(*c) for c in cols}

        def master(d, f):
            """Is this the list of these names? A list named after them may miss some, and those are reported."""
            mine, rows = _names_in(d, f), len(d.rows)
            if d.kind != "table" or d.primary != [f.key] and not (is_id(f.title) and len(mine) < rows and len(mine) >= 0.98 * rows):
                return False
            named = {singular(w) for s in d.sources for w in snake(f"{s.grid.sheet} {d.id}").split("_")}
            return len(mine) >= 0.8 * len(everything) or len(mine) >= 0.5 * len(everything) and bool(({_word(x) for _, x in cols} - GENERIC) & named)

        masters = [c for c in cols if master(*c)]
        read = Counter(there for (_, there), why in stated.items() if "lookup" in why)
        masters.sort(key=lambda x: (-len(_names_in(*x)), -len(x[0].fields), -read[x[0].id, x[1].key], x[0].id))
        if masters:
            parent, pf = masters[0]
        else:
            parent = _reference(cols, everything, taken)
            pf = parent.fields[0]
            made.append(parent)
        for c in cols:
            d, f = c
            if d is parent:
                continue
            filled = [v for v in d.values(f.key) if v is not None]
            gone = uses[id(c)] - _names_in(parent, pf)
            why = next((w for ids, w in g["why"].items() if (d.id, f.key) in ids and (parent.id, pf.key) in ids), "")
            hit = sum(v not in gone for v in filled)
            links.append(Link(d, [f.key], parent, [pf.key], "formula" if why else "values",
                              why or f"{len(uses[id(c)] - gone)} of {len(uses[id(c)])} names are the same",
                              hit / len(filled) if filled else 1.0, sorted(map(str, gone))))
        # A list kept for each month, such as staff and their rates, also ties to the rows of the same month.
        for d, f in cols:
            if len(d.primary) < 2 or d.primary[-1] != f.key or any(d.field(k).role != "partition" for k in d.primary[:-1]):
                continue
            for d2, f2 in cols:
                why = stated.get(((d2.id, f2.key), (d.id, f.key)), "")
                if d2 is d or "lookup" not in why or not all(d2.field(k) for k in d.primary[:-1]):
                    continue
                keys = [k for k in d.primary if k != f.key] + [f2.key]
                have = {tuple(r.values.get(k) for k in d.primary) for r in d.rows}
                mine = [m for r in d2.rows if None not in (m := tuple(r.values.get(k) for k in keys))]
                if mine and all(m in have for m in mine):
                    links.append(Link(d2, keys, d, list(d.primary), "formula", why))
    return links, made, proposals


def _same_kind(cols):
    """Leave out a column that only partly holds these names, such as the lines of a report that include every cost category."""
    out = []
    for c in cols:
        mine = {fold(v) for v in _names_in(*c)}
        others = {fold(v) for x in cols if x is not c for v in _names_in(*x)}
        heads = {_word(x[1]) for x in cols if x is not c} - GENERIC
        if len(mine & others) >= (0.5 if _word(c[1]) in heads else 0.8) * len(mine):
            out.append(c)
    return out


def _people(cols, names):
    """Are these the names of people? Two or three words with capitals, in a list with a role, a team, hours or a rate."""
    heads = {fold(f.title) for _, f in cols}
    beside = {w for d, _ in cols for f in [*d.fields, *d.calcs] for w in fold(f.title).split()}
    texts = [n for n in names if isinstance(n, str)]
    look = sum(bool(re.fullmatch(r"[^\W\d_a-z]\S*( \S+){1,3}", n)) and n[-1] != "." for n in texts)
    return heads & {"name", "person", "employee", "staff", "colleague", "worker"} and beside & {
        "role", "team", "grade", "hours", "rate", "salary", "position", "department"} and look >= 0.8 * len(texts)


def _reference(cols, everything, taken):
    """A shared list made from the names themselves."""
    people = _people(cols, everything)
    lists = [(d, f) for d, f in cols if d.kind == "table" and d.primary and d.primary[-1] == f.key and len(d.primary) > 1
             and all(d.field(k).role == "partition" for k in d.primary[:-1])
             and not re.fullmatch(r"(sheet|table|data|summary|report)?\s*\d*", fold(d.sources[0].grid.sheet))]
    heads = Counter(snake(f.title) for _, f in cols if re.search(r"[^\W\d_]", f.title) and (_word(f) not in GENERIC or len(f.name.split("_")) > 1 and not is_id(f.title))
                    and not fold(f.title).endswith(" by"))
    if people:
        head, name = "name", "people" if "people" not in taken else "people_names"
    elif heads:
        head = singular(heads.most_common(1)[0][0])
        name = plural(head) if plural(head) not in taken else f"{head}_names"
    elif lists:
        d, f = min(lists, key=lambda x: (len(x[0].fields), len(x[0].name)))
        head, name = f.name, f"{singular(snake(d.sources[0].grid.sheet))}_names"
    else:
        head = singular(cols[0][1].name)
        name = plural(head) if plural(head) not in taken else f"{head}_names"
    data = Data("", name, [Field("name", head.replace("_", " "), "label", head, cols[0][1].type, code=head)], [], [], kind="reference")
    data.id = data.name = unique(name, taken)
    data.rows = [Row(-1, 0, {"name": v}) for v in sorted(everything, key=str)]
    data.primary = ["name"]
    data.description = "Every name used in " + ", ".join(sorted({f"{d.id}.{f.name}" for d, f in cols})) + "."
    return data


def _spellings(cols, names):
    """Names that look like one thing written in two ways. Only proposed, never merged here."""
    texts = sorted(n for n in names if isinstance(n, str))
    if len(texts) > 3000:
        return []
    out, by_word = [], defaultdict(list)
    for t in texts:
        by_word[" ".join(w for w in same_word(t).split() if w not in ("and", "y", "und", "et"))].append(t)
    pairs = [(g, "the same apart from capitals, spaces or punctuation") for g in by_word.values() if len(g) > 1]
    rest = [t for t in texts if 6 <= len(t) <= 40 and not re.search(r"\d", t)]
    for a, b in combinations(rest, 2) if len(rest) <= 800 else ():
        if same_word(a) == same_word(b) or len(a.split()) != len(b.split()) or fuzz.ratio(a.lower(), b.lower()) < 90:
            continue
        if all(fuzz.ratio(x, y) >= 80 for x, y in zip(a.lower().split(), b.lower().split())):
            pairs.append(([a, b], "one or two letters apart"))
    for group, why in pairs:
        used = {n: sum(1 for d, f in cols for v in d.values(f.key) if v == n) for n in group}
        best = max(group, key=lambda n: (used[n], n))
        where = {n: sorted({f"{d.id}.{f.name}" for d, f in cols if n in _names_in(d, f)}) for n in group}
        out.append({"keep": best, "also": [n for n in group if n != best], "why": why, "used": used, "where": where,
                    "columns": sorted({f"{d.id}.{f.name}" for d, f in cols})})
    return out
