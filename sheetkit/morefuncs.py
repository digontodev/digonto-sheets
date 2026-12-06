"""More Excel functions for Digonto Sheets (engineering, statistics, finance, date, text, info).
Loaded at the end of formula.py; uses the same helpers and the same @fn registry."""
import math
import statistics

from .formula import (NA, NUM, VALUE, DIV0, Ref, XErr, deref, elementwise, flat_all, flat_numbers, fn, num, scalar,
                      serial_to_dt, text)
from .numfmt import dt_to_serial


def _n(x, default=0.0):
    return num(scalar(x)) if x is not None else default


def _i(x, default=0):
    return int(_n(x, default))


# ------------------------------------------------------------------ math
@fn("ACOSH", "number", "Inverse hyperbolic cosine.")
def f_acosh(ctx, x):
    return elementwise(lambda v: math.acosh(num(v)), x)


@fn("ASINH", "number", "Inverse hyperbolic sine.")
def f_asinh(ctx, x):
    return elementwise(lambda v: math.asinh(num(v)), x)


@fn("ATANH", "number", "Inverse hyperbolic tangent.")
def f_atanh(ctx, x):
    return elementwise(lambda v: math.atanh(num(v)), x)


@fn("COT", "number", "Cotangent of an angle (radians).")
def f_cot(ctx, x):
    return elementwise(lambda v: 1 / math.tan(num(v)), x)


@fn("CSC", "number", "Cosecant of an angle (radians).")
def f_csc(ctx, x):
    return elementwise(lambda v: 1 / math.sin(num(v)), x)


@fn("SEC", "number", "Secant of an angle (radians).")
def f_sec(ctx, x):
    return elementwise(lambda v: 1 / math.cos(num(v)), x)


@fn("SQRTPI", "number", "Square root of (number × pi).")
def f_sqrtpi(ctx, x):
    return math.sqrt(_n(x) * math.pi)


@fn("CEILING.MATH", "number, [significance], [mode]", "Rounds up to a multiple.")
def f_ceiling_math(ctx, x, s=None, mode=None):
    v, s = _n(x), abs(_n(s, 1.0)) or 1.0
    if v < 0 and _n(mode, 0):
        return -math.ceil(-v / s) * s
    return math.ceil(v / s) * s


@fn("FLOOR.MATH", "number, [significance], [mode]", "Rounds down to a multiple.")
def f_floor_math(ctx, x, s=None, mode=None):
    v, s = _n(x), abs(_n(s, 1.0)) or 1.0
    if v < 0 and _n(mode, 0):
        return -math.floor(-v / s) * s
    return math.floor(v / s) * s


@fn("MULTINOMIAL", "number1, ...", "Multinomial of the numbers.")
def f_multinomial(ctx, *a):
    n = [int(v) for v in flat_numbers(a)]
    r = math.factorial(sum(n))
    for v in n:
        r //= math.factorial(v)
    return float(r)


@fn("FACTDOUBLE", "number", "Double factorial (5!! = 5×3×1).")
def f_factdouble(ctx, x):
    n, r = _i(x), 1
    while n > 1:
        r *= n
        n -= 2
    return float(r)


@fn("SUMX2MY2", "array_x, array_y", "Sum of x² − y².")
def f_sumx2my2(ctx, a, b):
    return sum(x * x - y * y for x, y in zip(flat_numbers([a]), flat_numbers([b])))


@fn("SUMX2PY2", "array_x, array_y", "Sum of x² + y².")
def f_sumx2py2(ctx, a, b):
    return sum(x * x + y * y for x, y in zip(flat_numbers([a]), flat_numbers([b])))


@fn("SUMXMY2", "array_x, array_y", "Sum of (x − y)².")
def f_sumxmy2(ctx, a, b):
    return sum((x - y) ** 2 for x, y in zip(flat_numbers([a]), flat_numbers([b])))


@fn("ROMAN", "number", "Arabic number as Roman numerals.", "Text")
def f_roman(ctx, x):
    n = _i(x)
    if not 0 <= n <= 3999:
        raise VALUE
    out = ""
    for v, s in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
                 (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        while n >= v:
            out += s
            n -= v
    return out


@fn("ARABIC", "text", "Roman numerals as a number.", "Text")
def f_arabic(ctx, t):
    s = text(scalar(t)).upper().strip()
    vals = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
    total, prev = 0, 0
    for ch in reversed(s):
        if ch not in vals:
            raise VALUE
        v = vals[ch]
        total += -v if v < prev else v
        prev = max(prev, v)
    return float(total)


@fn("BASE", "number, radix, [min_length]", "Number as text in another base (2–36).")
def f_base(ctx, x, radix, mn=None):
    n, b = _i(x), _i(radix)
    if n < 0 or not 2 <= b <= 36:
        raise NUM
    digits = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    s = ""
    while n:
        s = digits[n % b] + s
        n //= b
    return (s or "0").rjust(_i(mn, 0), "0")


@fn("DECIMAL", "text, radix", "Text in another base as a number.")
def f_decimal(ctx, t, radix):
    try:
        return float(int(text(scalar(t)), _i(radix)))
    except ValueError:
        raise NUM


def _conv(frm, to):
    def f(ctx, x, places=None):
        try:
            v = int(text(scalar(x)) if frm != 10 else _i(x), frm) if frm != 10 else _i(x)
        except ValueError:
            raise NUM
        s = {2: bin, 8: oct, 16: hex}[to](v)[2:].upper() if to != 10 else None
        if to == 10:
            return float(v)
        return s.rjust(_i(places, 0), "0")
    return f


for _frm, _to, _name in ((10, 2, "DEC2BIN"), (10, 8, "DEC2OCT"), (10, 16, "DEC2HEX")):
    fn(_name, "number, [places]", f"Decimal number as base {_to} text.", "Engineering")(_conv(_frm, _to))
for _frm, _name in ((2, "BIN2DEC"), (8, "OCT2DEC"), (16, "HEX2DEC")):
    fn(_name, "text", f"Base {_frm} text as a decimal number.", "Engineering")(_conv(_frm, 10))


@fn("CONVERT", "number, from_unit, to_unit", "Converts between units (m, km, cm, mm, in, ft, mi, kg, g, lbm, ozm, C, F, K, l, gal).", "Engineering")
def f_convert(ctx, x, a, b):
    v, a, b = _n(x), text(scalar(a)), text(scalar(b))
    if {a, b} <= {"C", "F", "K"}:
        c = v if a == "C" else (v - 32) * 5 / 9 if a == "F" else v - 273.15
        return c if b == "C" else c * 9 / 5 + 32 if b == "F" else c + 273.15
    units = {"m": 1, "km": 1000, "cm": 0.01, "mm": 0.001, "in": 0.0254, "ft": 0.3048, "yd": 0.9144, "mi": 1609.344,
             "kg": 1000, "g": 1, "lbm": 453.59237, "ozm": 28.349523125,
             "l": 1, "ml": 0.001, "gal": 3.785411784, "s": 1, "min": 60, "hr": 3600, "day": 86400}
    groups = [{"m", "km", "cm", "mm", "in", "ft", "yd", "mi"}, {"kg", "g", "lbm", "ozm"}, {"l", "ml", "gal"},
              {"s", "min", "hr", "day"}]
    if a not in units or b not in units or not any(a in g and b in g for g in groups):
        raise NA
    return v * units[a] / units[b]


# ------------------------------------------------------------------ statistics
@fn("GEOMEAN", "number1, ...", "Geometric mean.", "Statistical")
def f_geomean(ctx, *a):
    n = flat_numbers(a)
    if not n or any(v <= 0 for v in n):
        raise NUM
    return math.exp(sum(math.log(v) for v in n) / len(n))


@fn("HARMEAN", "number1, ...", "Harmonic mean.", "Statistical")
def f_harmean(ctx, *a):
    n = flat_numbers(a)
    if not n or any(v <= 0 for v in n):
        raise NUM
    return len(n) / sum(1 / v for v in n)


@fn("AVEDEV", "number1, ...", "Average distance from the mean.", "Statistical")
def f_avedev(ctx, *a):
    n = flat_numbers(a)
    if not n:
        raise NUM
    m = sum(n) / len(n)
    return sum(abs(v - m) for v in n) / len(n)


@fn("DEVSQ", "number1, ...", "Sum of squared distances from the mean.", "Statistical")
def f_devsq(ctx, *a):
    n = flat_numbers(a)
    m = sum(n) / len(n) if n else 0
    return sum((v - m) ** 2 for v in n)


@fn("KURT", "number1, ...", "Kurtosis.", "Statistical")
def f_kurt(ctx, *a):
    n = flat_numbers(a)
    k = len(n)
    if k < 4:
        raise DIV0
    m, s = statistics.mean(n), statistics.stdev(n)
    t = sum(((v - m) / s) ** 4 for v in n)
    return k * (k + 1) / ((k - 1) * (k - 2) * (k - 3)) * t - 3 * (k - 1) ** 2 / ((k - 2) * (k - 3))


@fn("SKEW", "number1, ...", "Skewness.", "Statistical")
def f_skew(ctx, *a):
    n = flat_numbers(a)
    k = len(n)
    if k < 3:
        raise DIV0
    m, s = statistics.mean(n), statistics.stdev(n)
    return k / ((k - 1) * (k - 2)) * sum(((v - m) / s) ** 3 for v in n)


@fn("STANDARDIZE", "x, mean, standard_dev", "Normalized value.", "Statistical")
def f_standardize(ctx, x, m, s):
    return (_n(x) - _n(m)) / _n(s)


@fn("MAXA", "value1, ...", "Largest value, text counts as 0.", "Statistical")
def f_maxa(ctx, *a):
    vals = [1.0 if v is True else 0.0 if (v is False or isinstance(v, str)) else v for v in flat_all(a) if v is not None]
    return max(vals) if vals else 0.0


@fn("MINA", "value1, ...", "Smallest value, text counts as 0.", "Statistical")
def f_mina(ctx, *a):
    vals = [1.0 if v is True else 0.0 if (v is False or isinstance(v, str)) else v for v in flat_all(a) if v is not None]
    return min(vals) if vals else 0.0


@fn("NORM.DIST|NORMDIST", "x, mean, standard_dev, cumulative", "Normal distribution.", "Statistical")
def f_normdist(ctx, x, m, s, cum):
    d = statistics.NormalDist(_n(m), _n(s))
    return d.cdf(_n(x)) if _n(cum) else d.pdf(_n(x))


@fn("NORM.INV|NORMINV", "probability, mean, standard_dev", "Inverse of the normal distribution.", "Statistical")
def f_norminv(ctx, p, m, s):
    return statistics.NormalDist(_n(m), _n(s)).inv_cdf(_n(p))


@fn("NORM.S.DIST|NORMSDIST", "z, [cumulative]", "Standard normal distribution.", "Statistical")
def f_normsdist(ctx, z, cum=None):
    d = statistics.NormalDist()
    return d.cdf(_n(z)) if _n(cum, 1) else d.pdf(_n(z))


@fn("NORM.S.INV|NORMSINV", "probability", "Inverse of the standard normal distribution.", "Statistical")
def f_normsinv(ctx, p):
    return statistics.NormalDist().inv_cdf(_n(p))


@fn("BINOM.DIST|BINOMDIST", "successes, trials, probability, cumulative", "Binomial distribution.", "Statistical")
def f_binom(ctx, k, n, p, cum):
    k, n, p = _i(k), _i(n), _n(p)
    pmf = lambda i: math.comb(n, i) * p ** i * (1 - p) ** (n - i)
    return sum(pmf(i) for i in range(k + 1)) if _n(cum) else pmf(k)


@fn("POISSON.DIST|POISSON", "x, mean, cumulative", "Poisson distribution.", "Statistical")
def f_poisson(ctx, x, m, cum):
    k, lam = _i(x), _n(m)
    pmf = lambda i: math.exp(-lam) * lam ** i / math.factorial(i)
    return sum(pmf(i) for i in range(k + 1)) if _n(cum) else pmf(k)


@fn("EXPON.DIST|EXPONDIST", "x, lambda, cumulative", "Exponential distribution.", "Statistical")
def f_expon(ctx, x, lam, cum):
    x, lam = _n(x), _n(lam)
    return 1 - math.exp(-lam * x) if _n(cum) else lam * math.exp(-lam * x)


@fn("CONFIDENCE.NORM|CONFIDENCE", "alpha, standard_dev, size", "Confidence interval half-width.", "Statistical")
def f_confidence(ctx, a, s, n):
    return statistics.NormalDist().inv_cdf(1 - _n(a) / 2) * _n(s) / math.sqrt(_n(n))


@fn("COVARIANCE.P|COVAR", "array1, array2", "Population covariance.", "Statistical")
def f_covp(ctx, a, b):
    x, y = flat_numbers([a]), flat_numbers([b])
    if len(x) != len(y) or not x:
        raise NA
    mx, my = sum(x) / len(x), sum(y) / len(y)
    return sum((p - mx) * (q - my) for p, q in zip(x, y)) / len(x)


@fn("COVARIANCE.S", "array1, array2", "Sample covariance.", "Statistical")
def f_covs(ctx, a, b):
    x, y = flat_numbers([a]), flat_numbers([b])
    if len(x) != len(y) or len(x) < 2:
        raise DIV0
    mx, my = sum(x) / len(x), sum(y) / len(y)
    return sum((p - mx) * (q - my) for p, q in zip(x, y)) / (len(x) - 1)


@fn("RSQ", "known_y, known_x", "Square of the correlation.", "Statistical")
def f_rsq(ctx, y, x):
    a, b = flat_numbers([x]), flat_numbers([y])
    return statistics.correlation(a, b) ** 2


@fn("PERCENTRANK|PERCENTRANK.INC", "array, x, [significance]", "Rank of a value as a percentage.", "Statistical")
def f_percentrank(ctx, arr, x, sig=None):
    n = sorted(flat_numbers([arr]))
    v = _n(x)
    if not n or v < n[0] or v > n[-1]:
        raise NA
    below = sum(1 for t in n if t < v)
    r = below / (len(n) - 1) if len(n) > 1 else 1.0
    d = _i(sig, 3)
    return math.floor(r * 10 ** d) / 10 ** d


@fn("TRIMMEAN", "array, percent", "Mean without the top and bottom percent.", "Statistical")
def f_trimmean(ctx, arr, p):
    n = sorted(flat_numbers([arr]))
    k = int(len(n) * _n(p) / 2)
    n = n[k:len(n) - k] if k else n
    if not n:
        raise NUM
    return sum(n) / len(n)


def _without_subtotals(refs):
    """like Excel: cells that are themselves SUBTOTAL results are left out (no double counting)"""
    from .formula import CTX, matrix
    out = []
    for a in refs:
        if isinstance(a, Ref):
            wb = CTX[-1].wb
            sh = wb.sheet(a.sheet)
            m = matrix(a)
            for i, row in enumerate(m):
                for j, _v in enumerate(row):
                    cell = sh.cells.get((a.r1 + i, a.c1 + j)) if sh else None
                    if cell and isinstance(cell[0], str) and "SUBTOTAL(" in cell[0].upper():
                        row[j] = None
            out.append(m)
        else:
            out.append(a)
    return out


@fn("SUBTOTAL", "function_num, ref1, ...", "Subtotal: 1 AVERAGE, 2 COUNT, 3 COUNTA, 4 MAX, 5 MIN, 6 PRODUCT, 7 STDEV, 9 SUM ...", "Math")
def f_subtotal(ctx, k, *refs):
    code = _i(k) % 100
    refs = _without_subtotals(refs)
    nums = flat_numbers(refs)
    vals = [v for v in flat_all(refs) if v not in (None, "")]
    if code == 1:
        return sum(nums) / len(nums) if nums else DIV0
    if code == 2:
        return float(len(nums))
    if code == 3:
        return float(len(vals))
    if code == 4:
        return max(nums) if nums else 0.0
    if code == 5:
        return min(nums) if nums else 0.0
    if code == 6:
        return math.prod(nums)
    if code == 7:
        return statistics.stdev(nums)
    if code == 8:
        return statistics.pstdev(nums)
    if code == 9:
        return sum(nums)
    if code == 10:
        return statistics.variance(nums)
    if code == 11:
        return statistics.pvariance(nums)
    raise VALUE


# ------------------------------------------------------------------ logic / info / lookup
@fn("ISNONTEXT", "value", "TRUE if not text.", "Information")
def f_isnontext(ctx, v):
    return not isinstance(scalar(v), str)


@fn("ISREF", "value", "TRUE if a reference.", "Information")
def f_isref(ctx, v):
    return isinstance(v, Ref)


@fn("TYPE", "value", "1 number, 2 text, 4 logical, 16 error, 64 array.", "Information")
def f_type(ctx, v):
    if isinstance(v, Ref):
        v = deref(v)
    if isinstance(v, list):
        return 64.0 if len(v) > 1 or len(v[0]) > 1 else f_type(ctx, v[0][0])
    if isinstance(v, bool):
        return 4.0
    if isinstance(v, XErr):
        return 16.0
    if isinstance(v, str):
        return 2.0
    return 1.0


@fn("ERROR.TYPE", "error", "Number of an error value.", "Information")
def f_errortype(ctx, v):
    v = scalar(v) if not isinstance(v, XErr) else v
    codes = {"#NULL!": 1, "#DIV/0!": 2, "#VALUE!": 3, "#REF!": 4, "#NAME?": 5, "#NUM!": 6, "#N/A": 7}
    if isinstance(v, XErr) and v.code in codes:
        return float(codes[v.code])
    raise NA


@fn("XMATCH", "lookup_value, lookup_array, [match_mode], [search_mode]", "Position of a value (exact by default).", "Lookup")
def f_xmatch(ctx, v, arr, mode=None, search=None):
    v = scalar(v)
    items = flat_all([arr])
    order = range(len(items)) if _n(search, 1) >= 0 else range(len(items) - 1, -1, -1)
    m = _i(mode, 0)
    key = lambda t: t.lower() if isinstance(t, str) else t
    best = None
    for i in order:
        t = items[i]
        if key(t) == key(v):
            return float(i + 1)
        if m in (-1, 1) and t is not None and type(t) is type(v):
            if (m == -1 and t < v and (best is None or t > items[best])) or (m == 1 and t > v and (best is None or t < items[best])):
                best = i
    if best is not None:
        return float(best + 1)
    raise NA


@fn("HYPERLINK", "link, [friendly_name]", "A link (shows the name).", "Lookup")
def f_hyperlink(ctx, link, name=None):
    return text(scalar(name)) if name is not None else text(scalar(link))


# ------------------------------------------------------------------ text
@fn("FIXED", "number, [decimals], [no_commas]", "Number as text with fixed decimals.", "Text")
def f_fixed(ctx, x, d=None, nc=None):
    d = _i(d, 2)
    s = f"{round(_n(x), d):,.{max(0, d)}f}"
    return s.replace(",", "") if _n(nc, 0) else s


@fn("DOLLAR", "number, [decimals]", "Number as currency text.", "Text")
def f_dollar(ctx, x, d=None):
    d = _i(d, 2)
    v = _n(x)
    s = f"{abs(v):,.{max(0, d)}f}"
    return ("-$" if v < 0 else "$") + s


@fn("LEFTB|LENB", "text, [num_bytes]", "Like LEFT / LEN (same here).", "Text")
def f_leftb(ctx, t, n=None):
    s = text(scalar(t))
    return float(len(s)) if n is None else s[:_i(n, 1)]


@fn("CONCATENATEX|JOIN", "delimiter, text1, ...", "Joins texts with a delimiter (alias of TEXTJOIN without skipping).", "Text")
def f_join(ctx, d, *a):
    return text(scalar(d)).join(text(v) for v in flat_all(a) if v is not None)


@fn("TEXTSPLITCOUNT", "text, delimiter", "How many parts a text splits into.", "Text")
def f_splitcount(ctx, t, d):
    return float(len(text(scalar(t)).split(text(scalar(d)))))


# ------------------------------------------------------------------ date
@fn("WORKDAY", "start_date, days", "The working day after a number of working days.", "Date")
def f_workday(ctx, s, n):
    d, k = _i(s), _i(n)
    step = 1 if k >= 0 else -1
    while k:
        d += step
        if serial_to_dt(d).weekday() < 5:
            k -= step
    return float(d)


@fn("ISOWEEKNUM", "date", "ISO week number.", "Date")
def f_isoweeknum(ctx, d):
    return float(serial_to_dt(_n(d)).isocalendar()[1])


@fn("DAYS360", "start_date, end_date, [method]", "Days between two dates in a 360-day year.", "Date")
def f_days360(ctx, a, b, method=None):
    x, y = serial_to_dt(_n(a)), serial_to_dt(_n(b))
    d1, d2 = x.day, y.day
    if _n(method, 0):
        d1, d2 = min(d1, 30), min(d2, 30)
    else:
        d1 = 30 if d1 == 31 else d1
        d2 = 30 if d2 == 31 and d1 >= 30 else d2
    return float((y.year - x.year) * 360 + (y.month - x.month) * 30 + d2 - d1)


@fn("YEARFRAC", "start_date, end_date, [basis]", "Fraction of a year between two dates.", "Date")
def f_yearfrac(ctx, a, b, basis=None):
    bs = _i(basis, 0)
    if bs in (0, 4):
        return abs(f_days360(ctx, a, b, 1.0 if bs == 4 else None)) / 360
    days = abs(_n(b) - _n(a))
    return days / (365 if bs in (1, 3) else 360)


@fn("TIMEVALUE", "time_text", "A time text as a time.", "Date")
def f_timevalue(ctx, t):
    s = text(scalar(t)).strip().lower()
    pm = s.endswith("pm")
    s = s.replace("am", "").replace("pm", "").strip()
    parts = [float(p) for p in s.split(":")]
    h, m, sec = (parts + [0, 0, 0])[:3]
    if pm and h < 12:
        h += 12
    return (h * 3600 + m * 60 + sec) / 86400


# ------------------------------------------------------------------ finance
def _pmt(r, n, pv, fv=0.0, t=0.0):
    if r == 0:
        return -(pv + fv) / n
    k = (1 + r) ** n
    return -(r * (pv * k + fv)) / ((1 + r * t) * (k - 1))


@fn("IPMT", "rate, per, nper, pv, [fv], [type]", "Interest part of a payment.", "Financial")
def f_ipmt(ctx, r, per, n, pv, fv=None, t=None):
    r, per, n, pv, fv, t = _n(r), _n(per), _n(n), _n(pv), _n(fv), _n(t)
    p = _pmt(r, n, pv, fv, t)
    bal = pv
    interest = 0.0
    for i in range(1, int(per) + 1):
        interest = 0.0 if (t and i == 1) else -bal * r
        bal = bal * (1 + r) + p if not t else (bal + p) * (1 + r)
    return interest


@fn("PPMT", "rate, per, nper, pv, [fv], [type]", "Principal part of a payment.", "Financial")
def f_ppmt(ctx, r, per, n, pv, fv=None, t=None):
    return _pmt(_n(r), _n(n), _n(pv), _n(fv), _n(t)) - f_ipmt(ctx, r, per, n, pv, fv, t)


@fn("CUMIPMT", "rate, nper, pv, start_period, end_period, type", "Interest paid between two periods.", "Financial")
def f_cumipmt(ctx, r, n, pv, a, b, t):
    return sum(f_ipmt(ctx, r, float(i), n, pv, 0.0, t) for i in range(_i(a), _i(b) + 1))


@fn("CUMPRINC", "rate, nper, pv, start_period, end_period, type", "Principal paid between two periods.", "Financial")
def f_cumprinc(ctx, r, n, pv, a, b, t):
    return sum(f_ppmt(ctx, r, float(i), n, pv, 0.0, t) for i in range(_i(a), _i(b) + 1))


@fn("SLN", "cost, salvage, life", "Straight-line depreciation.", "Financial")
def f_sln(ctx, c, s, life):
    return (_n(c) - _n(s)) / _n(life)


@fn("SYD", "cost, salvage, life, per", "Sum-of-years' digits depreciation.", "Financial")
def f_syd(ctx, c, s, life, per):
    c, s, n, p = _n(c), _n(s), _n(life), _n(per)
    return (c - s) * (n - p + 1) * 2 / (n * (n + 1))


@fn("DDB", "cost, salvage, life, period, [factor]", "Double-declining balance depreciation.", "Financial")
def f_ddb(ctx, c, s, life, per, factor=None):
    c, s, n, p, f = _n(c), _n(s), _n(life), _n(per), _n(factor, 2.0)
    book, dep = c, 0.0
    for _ in range(int(p)):
        dep = min(book * f / n, max(0.0, book - s))
        book -= dep
    return dep


@fn("DB", "cost, salvage, life, period, [month]", "Fixed-declining balance depreciation.", "Financial")
def f_db(ctx, c, s, life, per, month=None):
    c, s, n, p, m = _n(c), _n(s), _n(life), _i(per), _n(month, 12)
    rate = round(1 - (s / c) ** (1 / n), 3)
    total = 0.0
    dep = c * rate * m / 12
    if p == 1:
        return dep
    total = dep
    for i in range(2, p + 1):
        dep = (c - total) * rate if i <= n else (c - total) * rate * (12 - m) / 12
        total += dep
    return dep


@fn("EFFECT", "nominal_rate, npery", "Effective annual interest rate.", "Financial")
def f_effect(ctx, r, n):
    r, n = _n(r), _i(n)
    return (1 + r / n) ** n - 1


@fn("NOMINAL", "effect_rate, npery", "Nominal annual interest rate.", "Financial")
def f_nominal(ctx, r, n):
    r, n = _n(r), _i(n)
    return n * ((1 + r) ** (1 / n) - 1)


@fn("RRI", "nper, pv, fv", "Interest rate for the growth of an investment.", "Financial")
def f_rri(ctx, n, pv, fv):
    return (_n(fv) / _n(pv)) ** (1 / _n(n)) - 1


@fn("PDURATION", "rate, pv, fv", "Periods needed to reach a value.", "Financial")
def f_pduration(ctx, r, pv, fv):
    return (math.log(_n(fv)) - math.log(_n(pv))) / math.log(1 + _n(r))


@fn("MIRR", "values, finance_rate, reinvest_rate", "Modified internal rate of return.", "Financial")
def f_mirr(ctx, vals, fr, rr):
    v = flat_numbers([vals])
    fr, rr, n = _n(fr), _n(rr), len(v)
    pos = sum(x * (1 + rr) ** (n - 1 - i) for i, x in enumerate(v) if x > 0)
    neg = sum(x / (1 + fr) ** i for i, x in enumerate(v) if x < 0)
    if neg == 0 or pos == 0:
        raise DIV0
    return (-pos / neg) ** (1 / (n - 1)) - 1


@fn("XNPV", "rate, values, dates", "Net present value for irregular dates.", "Financial")
def f_xnpv(ctx, r, vals, dates):
    r, v, d = _n(r), flat_numbers([vals]), flat_numbers([dates])
    return sum(x / (1 + r) ** ((t - d[0]) / 365) for x, t in zip(v, d))


@fn("XIRR", "values, dates, [guess]", "Internal rate of return for irregular dates.", "Financial")
def f_xirr(ctx, vals, dates, guess=None):
    v, d = flat_numbers([vals]), flat_numbers([dates])
    x = _n(guess, 0.1)
    for _ in range(100):
        f = sum(a / (1 + x) ** ((t - d[0]) / 365) for a, t in zip(v, d))
        df = sum(-(t - d[0]) / 365 * a / (1 + x) ** ((t - d[0]) / 365 + 1) for a, t in zip(v, d))
        if df == 0:
            break
        nx = x - f / df
        if abs(nx - x) < 1e-10:
            return nx
        x = nx
    raise NUM


_ = (dt_to_serial, NUM)
