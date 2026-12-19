"""Dynamic-array functions (FILTER, SORT, SORTBY, UNIQUE, SEQUENCE, RANDARRAY, LET).
They return a table (list of rows); the workbook spills it into the empty cells next to the formula."""
import functools
import random

from .formula import CALC, VALUE, XErr, as_matrix, boolean, compare, fn, num, scalar


def _check(m):
    for row in m:
        for v in row:
            if isinstance(v, XErr):
                raise v
    return m


def _opt(x, default):
    return default if x is None else x


def _int(x, default):
    x = _opt(x, None)
    if x is None:
        return default
    return int(num(scalar(x)))


def _vector(x):
    """a single row or column -> flat list and 'rows' / 'cols'"""
    m = as_matrix(x)
    if len(m) == 1:
        return list(m[0]), "cols" if len(m[0]) > 1 else "one"
    if all(len(r) == 1 for r in m):
        return [r[0] for r in m], "rows"
    raise VALUE


def _cols(m):
    return [list(c) for c in zip(*m)]


@fn("FILTER", "array, include, [if_empty]", "Keeps the rows (or columns) where include is TRUE.", "Lookup")
def f_filter(ctx, array, include, if_empty=None):
    m = as_matrix(array)
    inc, kind = _vector(include)
    keep = []
    for v in inc:
        if isinstance(v, XErr):
            raise v
        keep.append(bool(boolean(v)) if v is not None else False)
    if kind in ("rows", "one") and len(inc) == len(m):
        out = [row for row, k in zip(m, keep) if k]
    elif kind in ("cols", "one") and m and len(inc) == len(m[0]):
        cols = [c for c, k in zip(_cols(m), keep) if k]
        out = _cols(cols) if cols else []
    else:
        raise VALUE
    if not out:
        if if_empty is None:
            raise CALC
        return if_empty
    return out


def _sorted(lines, keys):
    """lines: list of rows to sort; keys: [(index into the row, ascending)]"""
    def cmp(a, b):
        for i, asc in keys:
            x, y = a[i], b[i]
            if x is None and y is None:
                continue
            if x is None or y is None:          # empty cells always last, like the big spreadsheets
                return 1 if x is None else -1
            d = compare(x, y)
            if d:
                return d if asc else -d
        return 0
    return sorted(lines, key=functools.cmp_to_key(cmp))


def _list(x, default):
    if x is None:
        return [default]
    m = as_matrix(x)
    return [v for row in m for v in row]


@fn("SORT", "array, [sort_index], [sort_order], [by_col]", "Sorts a range or table (1 = A to Z, -1 = Z to A).", "Lookup")
def f_sort(ctx, array, sort_index=None, sort_order=None, by_col=None):
    m = _check(as_matrix(array))
    by_col = bool(boolean(scalar(by_col))) if by_col is not None else False
    lines = _cols(m) if by_col else [list(r) for r in m]
    width = len(lines[0]) if lines else 0
    idx = [int(num(v)) for v in _list(sort_index, 1)]
    order = [int(num(v)) for v in _list(sort_order, 1)]
    if len(order) == 1 and len(idx) > 1:
        order *= len(idx)
    if len(order) != len(idx):
        raise VALUE
    keys = []
    for i, o in zip(idx, order):
        if i < 1 or i > width or o not in (1, -1):
            raise VALUE
        keys.append((i - 1, o == 1))
    out = _sorted(lines, keys)
    return _cols(out) if by_col else out


@fn("SORTBY", "array, by_array1, [sort_order1], ...", "Sorts a range by the values of other ranges.", "Lookup")
def f_sortby(ctx, array, *args):
    m = _check(as_matrix(array))
    if not args:
        raise VALUE
    pairs = [(args[i], args[i + 1] if i + 1 < len(args) else None) for i in range(0, len(args), 2)]
    by_col = None
    keys, cols = [], []
    for k, (by, order) in enumerate(pairs):
        v, kind = _vector(by)
        kind = "rows" if kind == "one" else kind
        if by_col is None:
            by_col = kind == "cols"
        if (kind == "cols") != by_col:
            raise VALUE
        n = len(m[0]) if by_col else len(m)
        if len(v) != n:
            raise VALUE
        o = int(num(scalar(order))) if order is not None else 1
        if o not in (1, -1):
            raise VALUE
        cols.append(v)
        keys.append((k, o == 1))
    lines = _cols(m) if by_col else [list(r) for r in m]
    tagged = [tuple(c[i] for c in cols) + (i,) for i in range(len(lines))]
    order = [t[-1] for t in _sorted(tagged, keys)]
    out = [lines[i] for i in order]
    return _cols(out) if by_col else out


def _key(line):
    return tuple(v.lower() if isinstance(v, str) else ("" if v is None else v) for v in line)


@fn("UNIQUE", "array, [by_col], [exactly_once]", "The different rows (or columns) of a range, in their first order.",
    "Lookup")
def f_unique(ctx, array, by_col=None, exactly_once=None):
    m = _check(as_matrix(array))
    by_col = bool(boolean(scalar(by_col))) if by_col is not None else False
    once = bool(boolean(scalar(exactly_once))) if exactly_once is not None else False
    lines = _cols(m) if by_col else [list(r) for r in m]
    count, first = {}, {}
    for line in lines:
        k = _key(line)
        count[k] = count.get(k, 0) + 1
        first.setdefault(k, line)
    out = [first[k] for k in first if not once or count[k] == 1]
    if not out:
        raise CALC
    return _cols(out) if by_col else out


@fn("SEQUENCE", "rows, [columns], [start], [step]", "A table of numbers counting up: SEQUENCE(5) is 1 to 5.", "Math")
def f_sequence(ctx, rows, columns=None, start=None, step=None):
    r, c = _int(rows, 1), _int(columns, 1)
    a = num(scalar(start)) if start is not None else 1.0
    d = num(scalar(step)) if step is not None else 1.0
    if r < 1 or c < 1:
        raise CALC
    if r * c > 1_000_000:
        raise VALUE
    return [[a + (i * c + j) * d for j in range(c)] for i in range(r)]


@fn("RANDARRAY", "[rows], [columns], [min], [max], [integer]", "A table of random numbers.", "Math")
def f_randarray(ctx, rows=None, columns=None, lo=None, hi=None, integer=None):
    r, c = _int(rows, 1), _int(columns, 1)
    a = num(scalar(lo)) if lo is not None else 0.0
    b = num(scalar(hi)) if hi is not None else 1.0
    whole = bool(boolean(scalar(integer))) if integer is not None else False
    if r < 1 or c < 1:
        raise CALC
    if b < a or r * c > 1_000_000:
        raise VALUE
    if whole:
        a, b = int(a), int(b)
        return [[float(random.randint(a, b)) for _ in range(c)] for _ in range(r)]
    return [[a + random.random() * (b - a) for _ in range(c)] for _ in range(r)]


@fn("LET", "name1, value1, [name2, value2, ...], calculation",
    "Gives names to values, then uses them: LET(x, 5, x*2) is 10.", "Logical", lazy=True)
def f_let(ctx, *args):
    if len(args) < 3 or len(args) % 2 == 0:
        raise VALUE
    saved = getattr(ctx, "lets", None)
    lets = dict(saved or {})
    try:
        for i in range(0, len(args) - 1, 2):
            name = getattr(args[i], "let_name", None)
            if not name or name in ("TRUE", "FALSE"):
                raise VALUE
            ctx.lets = lets
            value = args[i + 1](ctx)
            lets = dict(lets)
            lets[name] = value
        ctx.lets = lets
        return args[-1](ctx)
    finally:
        ctx.lets = saved
